#!/usr/bin/env python3
"""pptflow — one-stop PPT pipeline for ppt-studio.

Commands: init, ingest, plan, source, build, qa, pack, status.

The CLI owns the workspace, state machine, and baseline native renderer. It
does not pretend to be an LLM: brief/fact/storyboard/deck.json are authored by
the operator (or the agent) and then checked here.
"""

from __future__ import annotations

import argparse
import hashlib
import json
import os
import re
import shutil
import subprocess
import sys
import zipfile
from datetime import datetime
from pathlib import Path
from typing import Any

SKILL_HOME = Path(__file__).resolve().parent.parent
SKILLS_ROOT = SKILL_HOME.parent
TEMPLATES = SKILL_HOME / "templates"
SCRIPTS = SKILL_HOME / "scripts"


def _load_local_paths() -> dict[str, str]:
    """Optional machine-local path overrides (never shipped publicly)."""
    if os.environ.get("PPT_STUDIO_NO_LOCAL_PATHS", "").strip() == "1":
        return {}
    fp = SKILL_HOME / "local_paths.json"
    try:
        data = json.loads(fp.read_text(encoding="utf-8"))
        return {str(k): str(v) for k, v in data.items()} if isinstance(data, dict) else {}
    except Exception:
        return {}


LOCAL_PATHS = _load_local_paths()


def _path_cfg(key: str, env_name: str, default: Path) -> Path:
    env = (os.environ.get(env_name) or "").strip()
    if env:
        return Path(env).expanduser()
    local = (LOCAL_PATHS.get(key) or "").strip()
    if local:
        return Path(local).expanduser()
    return default


DIRECTOR_HOME = _path_cfg("ppt_director_home", "PPT_DIRECTOR_HOME", SKILLS_ROOT / "ppt-director")
EFFECT_HOME = _path_cfg("ppt_effect_studio_home", "PPT_EFFECT_STUDIO_HOME", SKILLS_ROOT / "ppt-effect-studio")
MASTER_HOME = _path_cfg("ppt_master_home", "PPT_MASTER_HOME", SKILLS_ROOT / "ppt-master")
DECK_LINT = DIRECTOR_HOME / "scripts" / "deck_lint.py"
DECK_INTAKE = EFFECT_HOME / "scripts" / "deck_intake.py"


STATUS_ORDER = ["initialized", "ingested", "planned", "sourced", "built", "checked", "packed"]
PAGE_RE = re.compile(r"^##\s+(P\d+)\b.*$", re.MULTILINE)
FACT_RE = re.compile(r"^\|\s*(F\d+)\s*\|", re.MULTILINE)
IMAGE_EXTS = {".png", ".jpg", ".jpeg", ".webp", ".gif", ".bmp", ".tif", ".tiff"}


# ---- utilities ------------------------------------------------------------

def now() -> str:
    return datetime.now().astimezone().isoformat(timespec="seconds")


def default_root() -> Path:
    env = (os.environ.get("PPT_STUDIO_HOME") or "").strip()
    if env:
        return Path(env).expanduser()
    local = (LOCAL_PATHS.get("workspaces") or "").strip()
    if local:
        return Path(local).expanduser()
    return Path.cwd() / "workspaces"


def slugify(s: str) -> str:
    s = s.strip().lower()
    s = re.sub(r"[\s_]+", "-", s)
    s = re.sub(r"[^a-z0-9\u4e00-\u9fff-]+", "-", s)
    s = re.sub(r"-{2,}", "-", s).strip("-")
    return s or f"deck-{datetime.now().strftime('%Y%m%d-%H%M%S')}"


def fail(msg: str, code: int = 1) -> "NoReturn":
    print(f"ERROR: {msg}", file=sys.stderr)
    raise SystemExit(code)


def load_json(path: Path) -> Any:
    return json.loads(path.read_text(encoding="utf-8"))


def write_json(path: Path, obj: Any) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(obj, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")


def load_run(ws: Path) -> dict:
    rp = ws / "run.json"
    if not rp.exists():
        fail(f"not a ppt-studio workspace (missing run.json): {ws}")
    return load_json(rp)


def save_run(ws: Path, run: dict, event: str | None = None, **extra) -> None:
    run["updated_at"] = now()
    if extra:
        run.update(extra)
    if event:
        run.setdefault("history", []).append({"at": now(), "event": event})
    write_json(ws / "run.json", run)


def ensure_ws(ws: str | Path) -> Path:
    p = Path(ws).resolve()
    if not (p / "run.json").exists():
        fail(f"workspace not found or missing run.json: {p}")
    return p


def render_md(text: str, mapping: dict[str, Any]) -> str:
    for k, v in mapping.items():
        text = text.replace("{{" + k + "}}", str(v))
    return text


def render_json(obj: Any, mapping: dict[str, Any]) -> Any:
    if isinstance(obj, dict):
        return {k: render_json(v, mapping) for k, v in obj.items()}
    if isinstance(obj, list):
        return [render_json(v, mapping) for v in obj]
    if isinstance(obj, str):
        out = obj
        for k, v in mapping.items():
            out = out.replace("{{" + k + "}}", str(v))
        return out
    return obj


def copy_md_template(name: str, dest: Path, mapping: dict[str, Any]) -> None:
    src = TEMPLATES / name
    dest.write_text(render_md(src.read_text(encoding="utf-8"), mapping), encoding="utf-8")


def copy_json_template(name: str, dest: Path, mapping: dict[str, Any]) -> None:
    src = load_json(TEMPLATES / name)
    write_json(dest, render_json(src, mapping))


def sha256(path: Path) -> str:
    h = hashlib.sha256()
    with path.open("rb") as f:
        for chunk in iter(lambda: f.read(1 << 20), b""):
            h.update(chunk)
    return h.hexdigest()


def run_cmd(cmd: list[str], cwd: Path | None = None) -> tuple[int, str]:
    try:
        p = subprocess.run(cmd, cwd=str(cwd) if cwd else None, text=True,
                           encoding="utf-8", errors="replace", capture_output=True)
        return p.returncode, (p.stdout or "") + (p.stderr or "")
    except FileNotFoundError as exc:
        return 127, str(exc)


# ---- commands -------------------------------------------------------------

def cmd_init(args) -> int:
    root = Path(args.root).resolve() if args.root else default_root()
    slug = args.slug or slugify(args.title)
    ws = root / slug
    if ws.exists() and any(ws.iterdir()) and not args.force:
        fail(f"workspace already exists: {ws} (use --force to overwrite templates)")
    for d in ("source", "assets", "deck", "preview", "deliver"):
        (ws / d).mkdir(parents=True, exist_ok=True)

    page_count = int(args.pages)
    title_parts = re.split(r"[：:]\s*", args.title, maxsplit=1)
    t1 = title_parts[0].strip()
    t2 = title_parts[1].strip() if len(title_parts) > 1 else ""
    mapping = {
        "TITLE": args.title,
        "AUDIENCE": args.audience or "待定",
        "OCCASION": args.occasion or "待定",
        "DURATION": args.duration or "待定",
        "PAGE_COUNT": page_count,
        "MUST_HAVE": args.must_have or "待定",
        "BRAND_ASSETS": args.brand_assets or "无",
        "SOURCES": args.sources or "待补",
        "DEADLINE": args.deadline or "待定",
        "THROUGHLINE": args.throughline or "让受众在场合之后，记住一个结论，并愿意做一个动作。",
        "CLAIM_01": args.title,
        "CLAIM_02": "先把结构想清楚，再动手。",
        "CLAIM_03": "对外一体化，对内分层。",
        "CLAIM_04": "五个动作，跑完一条流水线。",
        "CLAIM_05": "不是更快的生成，是更稳的交付。",
        "CLAIM_06": "把 PPT 当项目跑。",
        "EYEBROW": "PPT STUDIO / 0.1",
        "TITLE_LINE_1": t1,
        "TITLE_LINE_2": t2,
        "SUBTITLE": args.subtitle or "从理解到交付，一条流水线。",
        "META": datetime.now().strftime("%Y.%m / v0.1"),
    }

    copy_md_template("brief.md", ws / "brief.md", mapping)
    copy_md_template("fact-ledger.md", ws / "fact-ledger.md", mapping)
    copy_md_template("storyboard.md", ws / "storyboard.md", mapping)
    copy_md_template("asset-ledger.md", ws / "asset-ledger.md", mapping)
    copy_json_template("deck.json", ws / "deck.json", mapping)

    run = {
        "slug": slug,
        "title": args.title,
        "version": args.version,
        "created_at": now(),
        "updated_at": now(),
        "status": "initialized",
        "engine": args.engine,
        "gates": {"storyboard": False, "sample": False},
        "paths": {
            "source": "source.md",
            "brief": "brief.md",
            "facts": "fact-ledger.md",
            "storyboard": "storyboard.md",
            "assets": "asset-ledger.md",
            "deck_spec": "deck.json",
            "pptx": f"deck/{slug}.pptx",
            "sample_pptx": f"deck/{slug}-sample.pptx",
            "qa": "qa-report.md",
            "deliver": "deliver",
        },
        "history": [{"at": now(), "event": "init"}],
    }
    save_run(ws, run)
    print(str(ws))
    print(f"status=initialized pages={page_count} engine={args.engine}")
    return 0


def _extract_text(path: Path) -> str:
    ext = path.suffix.lower()
    if ext in {".md", ".txt", ".csv", ".json", ".yaml", ".yml"}:
        return path.read_text(encoding="utf-8", errors="replace")
    if ext == ".docx":
        try:
            import docx
        except Exception:
            fail("reading .docx needs python-docx; convert to .md/.txt or install python-docx")
        d = docx.Document(str(path))
        parts = [p.text for p in d.paragraphs if p.text.strip()]
        for table in d.tables:
            for row in table.rows:
                parts.append(" | ".join(c.text.strip() for c in row.cells))
        return "\n\n".join(parts)
    if ext == ".pdf":
        try:
            import fitz
        except Exception:
            fail("reading .pdf needs PyMuPDF (fitz); convert to .md/.txt or install PyMuPDF")
        doc = fitz.open(str(path))
        return "\n\n".join(page.get_text() for page in doc)
    if ext == ".pptx":
        from pptx import Presentation
        prs = Presentation(str(path))
        out = []
        for i, slide in enumerate(prs.slides, 1):
            out.append(f"## Slide {i}")
            for sh in slide.shapes:
                if getattr(sh, "has_text_frame", False) and sh.has_text_frame:
                    t = sh.text_frame.text.strip()
                    if t:
                        out.append(t)
        return "\n\n".join(out)
    fail(f"unsupported source type: {ext}. Use .md/.txt/.docx/.pdf/.pptx")


def cmd_ingest(args) -> int:
    ws = ensure_ws(args.workspace)
    src = Path(args.source).resolve()
    if not src.exists() or not src.is_file():
        fail(f"source not found: {src}")
    run = load_run(ws)
    ext = src.suffix.lower()
    dest = ws / "source" / f"original{ext}"
    shutil.copy2(src, dest)
    text = _extract_text(src)
    if not text.strip():
        fail(f"no text extracted from {src}")
    header = f"<!-- source: {src.name}; ingested: {now()} -->\n\n"
    (ws / "source.md").write_text(header + text, encoding="utf-8")
    meta = {
        "original": src.name,
        "kind": ext,
        "chars": len(text),
        "lines": len(text.splitlines()),
        "extracted_at": now(),
        "original_copy": str(dest.relative_to(ws)),
    }
    write_json(ws / "source" / "meta.json", meta)
    save_run(ws, run, event="ingest", status="ingested", source_meta=meta)
    print(f"source.md chars={len(text)} lines={len(text.splitlines())}")
    return 0


def _parse_storyboard(path: Path) -> tuple[list[dict], set[str]]:
    text = path.read_text(encoding="utf-8", errors="replace")
    matches = list(PAGE_RE.finditer(text))
    pages = []
    for i, m in enumerate(matches):
        block = text[m.end(): matches[i + 1].start() if i + 1 < len(matches) else len(text)]
        pid = m.group(1)
        claim = ""
        evidence = []
        layout = ""
        role = ""
        for line in block.splitlines():
            stripped = line.strip().lstrip("-").strip()
            low = stripped.lower()
            if low.startswith("claim"):
                claim = stripped.split("：", 1)[-1].split(":", 1)[-1].strip()
            elif low.startswith("证据") or low.startswith("evidence"):
                body = stripped.split("：", 1)[-1].split(":", 1)[-1]
                evidence = re.findall(r"F\d+", body)
            elif low.startswith("版式") or low.startswith("layout"):
                layout = stripped.split("：", 1)[-1].split(":", 1)[-1].strip()
            elif low.startswith("页角色") or low.startswith("role"):
                role = stripped.split("：", 1)[-1].split(":", 1)[-1].strip()
        pages.append({"id": pid, "claim": claim, "evidence": evidence,
                      "layout": layout, "role": role})
    facts = set(FACT_RE.findall(path.parent.joinpath("fact-ledger.md").read_text(encoding="utf-8", errors="replace")))
    return pages, facts


def cmd_plan(args) -> int:
    ws = ensure_ws(args.workspace)
    run = load_run(ws)
    for name in ("brief.md", "fact-ledger.md", "storyboard.md"):
        if not (ws / name).exists():
            fail(f"missing {name}; run init or write it first")
    pages, facts = _parse_storyboard(ws / "storyboard.md")
    errors = []
    warnings = []
    if len(pages) < 3:
        errors.append(f"storyboard has {len(pages)} page(s); at least 3 required")
    for p in pages:
        if not p["claim"]:
            errors.append(f"{p['id']}: missing claim")
        if re.search(r"\d", p["claim"]) and p["role"] not in {"cover", "closing", "section", "quote"} and not p["evidence"]:
            errors.append(f"{p['id']}: claim contains a digit but evidence is empty")
        for fid in p["evidence"]:
            if fid not in facts:
                errors.append(f"{p['id']}: evidence {fid} not found in fact-ledger.md")
        if not p["layout"]:
            warnings.append(f"{p['id']}: missing layout")
        if not p["role"]:
            warnings.append(f"{p['id']}: missing role")
    plan = {
        "checked_at": now(),
        "page_count": len(pages),
        "fact_count": len(facts),
        "pages": pages,
        "errors": errors,
        "warnings": warnings,
    }
    write_json(ws / "plan.json", plan)

    lint_result = None
    if (ws / "deck.json").exists() and DECK_LINT.exists():
        code, out = run_cmd([sys.executable, str(DECK_LINT), str(ws / "deck.json"),
                             "--facts", str(ws / "fact-ledger.md"),
                             "--storyboard", str(ws / "storyboard.md"),
                             "--json", str(ws / "lint.json")])
        lint_result = {"ok": code == 0, "output": out.strip()}
        if code != 0:
            errors.append("deck_lint failed; see lint.json")
        plan["deck_lint"] = lint_result
        write_json(ws / "plan.json", plan)

    save_run(ws, run, event="plan", status="planned" if not errors else "ingested",
             plan={"page_count": len(pages), "fact_count": len(facts), "errors": errors})
    print(f"pages={len(pages)} facts={len(facts)} errors={len(errors)} warnings={len(warnings)}")
    for e in errors:
        print(f"ERROR {e}")
    for w in warnings:
        print(f"WARN  {w}")
    return 1 if errors else 0


def cmd_source(args) -> int:
    ws = ensure_ws(args.workspace)
    run = load_run(ws)
    assets_dir = ws / "assets"
    assets_dir.mkdir(exist_ok=True)
    rows = []
    try:
        from PIL import Image
    except Exception:
        Image = None
    for i, p in enumerate(sorted(assets_dir.rglob("*")), 1):
        if not p.is_file() or p.suffix.lower() not in IMAGE_EXTS:
            continue
        dims = "?"
        if Image is not None:
            try:
                with Image.open(p) as im:
                    dims = f"{im.width}×{im.height}"
            except Exception:
                dims = "unreadable"
        rows.append((f"A{i:02d}", p.relative_to(ws), p.suffix.lower().lstrip("."), dims))
    lines = [
        "# Asset Ledger — " + run.get("title", ""),
        "",
        "> 规则：每张进 deck 的图都要有来源/权利说明。没有就留白或用几何图示。",
        "",
        "| ID | 文件 | 类型 | 尺寸 | 用在哪页 | 来源 / 权利 | 采用 |",
        "|---|---|---|---|---|---|---|",
    ]
    for aid, rel, kind, dims in rows:
        lines.append(f"| {aid} | {rel} | {kind} | {dims} | 待定 | 待补 | 是 |")
    if not rows:
        lines.append("| — | — | — | — | — | — | — |")
    lines += ["", "## 未采用", "", "| 文件 | 原因 |", "|---|---|", "| — | — |", "",
              "## 缺口", "", "| 页面 | 需要的视觉锚点 | 替代方案 |", "|---|---|---|",
              "| — | — | 几何图示 / 留白 / 等素材 |"]
    (ws / "asset-ledger.md").write_text("\n".join(lines) + "\n", encoding="utf-8")
    save_run(ws, run, event="source", status="sourced", asset_count=len(rows))
    print(f"assets={len(rows)} -> asset-ledger.md")
    return 0


def cmd_build(args) -> int:
    ws = ensure_ws(args.workspace)
    run = load_run(ws)
    spec = ws / "deck.json"
    if not spec.exists():
        fail("missing deck.json; write it from storyboard first")
    engine = args.engine or run.get("engine", "native")
    slug = run.get("slug", ws.name)
    out = ws / "deck" / (f"{slug}-sample.pptx" if args.sample else f"{slug}.pptx")
    out.parent.mkdir(parents=True, exist_ok=True)

    if engine != "native":
        handoff = ws / f"handoff-{engine}.md"
        handoff.write_text(
            f"# Handoff — {engine}\n\n"
            f"- deck spec: `{spec}`\n- target: `{out}`\n\n"
            "Run the chosen engine (ppt-master / ppt-effect-studio / html) and put the\n"
            "finished artifact at the target path, then run `pptflow qa`.\n",
            encoding="utf-8")
        save_run(ws, run, event=f"handoff_{engine}", status="built", engine=engine,
                 handoff=str(handoff.relative_to(ws)))
        print(f"handoff written: {handoff}")
        print(f"target: {out}")
        return 0

    sys.path.insert(0, str(SCRIPTS))
    try:
        from native_engine import build_deck
        path = build_deck(str(spec), str(out), sample=args.sample)
    except Exception as exc:
        fail(f"build failed: {exc}")
    paths = run.setdefault("paths", {})
    if args.sample:
        paths["sample_pptx"] = str(out.relative_to(ws))
        save_run(ws, run, event="build_sample", status="built", engine="native")
    else:
        paths["pptx"] = str(out.relative_to(ws))
        save_run(ws, run, event="build", status="built", engine="native")
    print(path)
    return 0


def _md_table(errors: list[str], warnings: list[str]) -> tuple[str, str]:
    e = "\n".join(f"- {x}" for x in errors) or "- 无"
    w = "\n".join(f"- {x}" for x in warnings) or "- 无"
    return e, w


def cmd_qa(args) -> int:
    ws = ensure_ws(args.workspace)
    run = load_run(ws)
    pptx = ws / run.get("paths", {}).get("pptx", f"deck/{run.get('slug', ws.name)}.pptx")
    if not pptx.exists():
        fail(f"pptx not found: {pptx}; run build first")
    deck = ws / "deck.json"
    facts = ws / "fact-ledger.md"
    storyboard = ws / "storyboard.md"
    errors: list[str] = []
    warnings: list[str] = []
    lint_txt = "skipped"
    intake_txt = "skipped"
    design_txt = "skipped"

    if DECK_LINT.exists() and deck.exists() and facts.exists():
        code, out = run_cmd([sys.executable, str(DECK_LINT), str(deck), "--facts", str(facts),
                             "--storyboard", str(storyboard), "--json", str(ws / "lint.json")])
        lint_txt = "pass" if code == 0 else "fail"
        if code != 0:
            errors.append("deck_lint failed")
        lint_json = ws / "lint.json"
        parsed = False
        if lint_json.exists():
            try:
                ldata = json.loads(lint_json.read_text(encoding="utf-8"))
                for err in ldata.get("errors", []):
                    errors.append("deck_lint: " + str(err))
                for warn in ldata.get("warnings", []):
                    warnings.append("deck_lint: " + str(warn))
                parsed = True
            except Exception:
                parsed = False
        if not parsed and out.strip():
            warnings.append("deck_lint: " + out.strip().splitlines()[-1][:180])
    else:
        warnings.append("deck_lint skipped (missing script or deck/facts)")

    if DECK_INTAKE.exists():
        code, out = run_cmd([sys.executable, str(DECK_INTAKE), str(pptx),
                             "--json", str(ws / "intake.json"), "--summary"])
        intake_txt = "pass" if code == 0 else f"exit {code}"
        if code != 0:
            warnings.append("deck_intake: " + out.strip()[-240:])
    else:
        warnings.append("deck_intake skipped (script not found)")

    sys.path.insert(0, str(SCRIPTS))
    try:
        from qa_inspect import inspect
        rep = inspect(str(pptx), str(deck))
        errors.extend(rep["errors"])
        warnings.extend(rep["warnings"])
        overflow = "warn" if any("overflow" in item for item in rep["warnings"]) else "ok"
        design_txt = "warn" if any("design:" in item for item in rep["warnings"]) else "ok"
        media_bad = any("empty slide" in e for e in rep["errors"]) or any(
            "image-only" in item for item in rep["warnings"])
        media = "ok" if not media_bad else "check"
        stats = rep["stats"]
    except Exception as exc:
        errors.append(f"qa_inspect failed: {exc}")
        overflow = "unknown"
        design_txt = "unknown"
        media = "unknown"
        stats = {}

    verdict = "FAIL" if errors else ("PASS (warnings)" if warnings else "PASS")
    checked_at = now()
    err_md, warn_md = _md_table(errors, warnings)
    report_tpl = (TEMPLATES / "qa-report.md").read_text(encoding="utf-8")
    report = render_md(report_tpl, {
        "TITLE": run.get("title", ""),
        "PPTX": pptx.name,
        "CHECKED_AT": checked_at,
        "ENGINE": run.get("engine", "native"),
        "PAGE_COUNT": stats.get("slides", "?"),
        "VERDICT": verdict,
        "LINT": lint_txt,
        "INTAKE": intake_txt,
        "OVERFLOW": overflow,
        "DESIGN": design_txt,
        "MEDIA": media,
        "ERRORS": err_md,
        "WARNINGS": warn_md,
        "LIMITS": "native 引擎为基线版式；视觉强度需人眼复核或转 ppt-effect-studio。",
    })
    (ws / "qa-report.md").write_text(report, encoding="utf-8")
    if errors:
        save_run(ws, run, event="qa_failed", status="built",
                 qa={"verdict": verdict, "errors": errors, "warnings": warnings})
        print(f"FAIL errors={len(errors)} warnings={len(warnings)}")
        for e in errors:
            print(f"ERROR {e}")
        return 1
    save_run(ws, run, event="qa", status="checked",
             qa={"verdict": verdict, "errors": errors, "warnings": warnings})
    print(f"{verdict} errors=0 warnings={len(warnings)}")
    for w in warnings:
        print(f"WARN  {w}")
    return 0


def cmd_pack(args) -> int:
    ws = ensure_ws(args.workspace)
    run = load_run(ws)
    if run.get("status") not in {"checked", "packed"}:
        fail(f"status={run.get('status')} ; run `qa` successfully before pack")
    slug = run.get("slug", ws.name)
    pptx = ws / run.get("paths", {}).get("pptx", f"deck/{slug}.pptx")
    if not pptx.exists():
        fail(f"pptx not found: {pptx}")
    deliver = ws / "deliver"
    deliver.mkdir(exist_ok=True)
    final_pptx = deliver / pptx.name
    shutil.copy2(pptx, final_pptx)
    version = str(run.get("version", "0.2.0"))
    zip_path = deliver / f"{slug}-v{version}.zip"
    if zip_path.exists() and not args.force:
        fail(f"zip exists: {zip_path} (use --force)")
    # Mark packed before zipping so the copy of run.json inside the archive
    # reports the delivery state. The digest is written afterwards; keep the
    # in-archive copy free of a stale deliver block.
    run["status"] = "packed"
    run.pop("deliver", None)
    save_run(ws, run)
    files = ["brief.md", "fact-ledger.md", "storyboard.md", "asset-ledger.md",
             "deck.json", "qa-report.md", "design-review.md", "run.json", "plan.json", "lint.json", "intake.json"]
    with zipfile.ZipFile(zip_path, "w", compression=zipfile.ZIP_DEFLATED) as z:
        for name in files:
            p = ws / name
            if p.exists():
                z.write(p, name)
        z.write(final_pptx, f"deck/{final_pptx.name}")
        prev = ws / "preview"
        if prev.exists():
            for p in prev.rglob("*"):
                if p.is_file():
                    z.write(p, str(p.relative_to(ws)))
    bad = zipfile.ZipFile(zip_path).testzip()
    if bad:
        fail(f"zip integrity failed at {bad}")
    digest = sha256(zip_path)
    save_run(ws, run, event="pack", status="packed",
             deliver={"zip": str(zip_path.relative_to(ws)), "sha256": digest,
                      "bytes": zip_path.stat().st_size})
    print(f"{zip_path}")
    print(f"bytes={zip_path.stat().st_size} sha256={digest}")
    return 0


def cmd_status(args) -> int:
    ws = ensure_ws(args.workspace)
    run = load_run(ws)
    if args.json:
        print(json.dumps(run, ensure_ascii=False, indent=2))
        return 0
    print(f"{run.get('title')}  [{run.get('status')}]  v{run.get('version')}")
    print(f"slug={run.get('slug')} engine={run.get('engine')} gates={run.get('gates')}")
    for k, v in run.get("paths", {}).items():
        p = ws / v
        print(f"  {k:12s} {'ok' if p.exists() else 'missing':7s} {v}")
    if run.get("qa"):
        print(f"qa={run['qa'].get('verdict')} errors={len(run['qa'].get('errors', []))} "
              f"warnings={len(run['qa'].get('warnings', []))}")
    return 0


# ---- cli ------------------------------------------------------------------

def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(prog="pptflow", description="One-stop PPT pipeline")
    p.add_argument("--version", action="version", version="ppt-studio 0.2.0")
    sub = p.add_subparsers(dest="cmd", required=True)

    q = sub.add_parser("init", help="create a workspace from templates")
    q.add_argument("--title", required=True)
    q.add_argument("--slug")
    q.add_argument("--root")
    q.add_argument("--pages", type=int, default=6)
    q.add_argument("--version", dest="version", default="0.2.0")
    q.add_argument("--engine", default="native", choices=["native", "ppt-master", "ppt-effect-studio", "html"])
    q.add_argument("--audience")
    q.add_argument("--occasion")
    q.add_argument("--duration")
    q.add_argument("--must-have", dest="must_have")
    q.add_argument("--brand-assets", dest="brand_assets")
    q.add_argument("--sources")
    q.add_argument("--deadline")
    q.add_argument("--throughline")
    q.add_argument("--subtitle")
    q.add_argument("--force", action="store_true")
    q.set_defaults(func=cmd_init)

    q = sub.add_parser("ingest", help="copy a source and extract text to source.md")
    q.add_argument("--workspace", required=True)
    q.add_argument("--source", required=True)
    q.set_defaults(func=cmd_ingest)

    q = sub.add_parser("plan", help="check storyboard/facts and write plan.json")
    q.add_argument("--workspace", required=True)
    q.set_defaults(func=cmd_plan)

    q = sub.add_parser("source", help="scan assets/ and write asset-ledger.md")
    q.add_argument("--workspace", required=True)
    q.set_defaults(func=cmd_source)

    q = sub.add_parser("build", help="render deck.json to PPTX (native) or write handoff")
    q.add_argument("--workspace", required=True)
    q.add_argument("--engine", choices=["native", "ppt-master", "ppt-effect-studio", "html"])
    q.add_argument("--sample", action="store_true", help="only cover + one content page (G2)")
    q.set_defaults(func=cmd_build)

    q = sub.add_parser("qa", help="run lint, intake and overflow inspection")
    q.add_argument("--workspace", required=True)
    q.set_defaults(func=cmd_qa)

    q = sub.add_parser("pack", help="zip a checked deck and supporting files")
    q.add_argument("--workspace", required=True)
    q.add_argument("--force", action="store_true")
    q.set_defaults(func=cmd_pack)

    q = sub.add_parser("status", help="show workspace state")
    q.add_argument("--workspace", required=True)
    q.add_argument("--json", action="store_true")
    q.set_defaults(func=cmd_status)
    return p


def main(argv=None) -> int:
    args = build_parser().parse_args(argv)
    return args.func(args)


if __name__ == "__main__":
    raise SystemExit(main())
