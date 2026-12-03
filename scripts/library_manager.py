#!/usr/bin/env python3
"""Cross-machine template library manager, Design DNA learner, and topic recommender.

Zero hardcoded machine paths: stores local paths in ~/.config/ppt-consultant/config.json
(or $PPT_CONSULTANT_HOME), indexes templates via portable relative paths, extracts
Design DNA (palette, typography, layout archetypes, animations), and combines learned
template metadata with taste memory to recommend the best template for any topic.
"""
from __future__ import annotations

import argparse
from collections import Counter
from datetime import datetime, timezone
import hashlib
import json
import os
from pathlib import Path
import platform
import re
import shutil
import sys
from zipfile import ZipFile, BadZipFile
from lxml import etree as ET
from pptx import Presentation

P = "http://schemas.openxmlformats.org/presentationml/2006/main"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
NS = {"p": P, "a": A}
PARSER = ET.XMLParser(resolve_entities=False, no_network=True)

TOPIC_KEYWORDS = {
    "文献汇报": ["文献", "paper", "journal", "阅读", "精读", "单篇"],
    "组会": ["组会", "汇报", "进展", "周报", "seminar"],
    "基金申报": ["基金", "国自然", "自然科学", "申报", "青年", "长江", "优青", "杰青", "重点研发", "联合基金"],
    "论文答辩": ["答辩", "毕业", "硕士", "博士", "学位"],
    "开题报告": ["开题", "中期", "预答辩"],
    "结题汇报": ["结题", "验收", "总结"],
    "医学临床": ["医学", "临床", "神经", "癫痫", "脑", "肿瘤", "细胞", "生物", "基因", "药", "医院", "队列", "病理"],
    "实验技术": ["实验", "显微镜", "电镜", "材料", "化学", "物理", "算法", "模型", "工程", "太赫兹", "等离子体"],
}

COLOR_TONE_KEYWORDS = {
    "潘通蓝/深蓝": ["蓝", "潘通蓝", "同济蓝", "深蓝", "海蓝", "科技蓝"],
    "高级灰/极简": ["灰", "高级灰", "极简", "白", "素雅"],
    "学术红": ["红", "北大红", "酒红", "复旦红"],
    "科研绿": ["绿", "森林", "青"],
    "学术紫": ["紫"],
}

CLOSING_RE = re.compile(r"谢谢|感谢|致谢|thank\s*you|thanks|q\s*&\s*a", re.IGNORECASE)
TOC_RE = re.compile(r"目录|contents|outline|汇报提纲|大纲", re.IGNORECASE)


def state_home() -> Path:
    env = os.environ.get("PPT_CONSULTANT_HOME")
    if env:
        return Path(env).expanduser().resolve()
    return Path.home() / ".config" / "ppt-consultant"


def config_path() -> Path:
    return state_home() / "config.json"


def dna_path() -> Path:
    return state_home() / "template-dna.json"


def default_typography() -> dict:
    sys_name = platform.system().lower()
    if sys_name == "darwin":
        return {"ea_font": "PingFang SC", "latin_font": "Arial", "os": "macOS"}
    if sys_name == "windows":
        return {"ea_font": "Microsoft YaHei", "latin_font": "Arial", "os": "Windows"}
    return {"ea_font": "Noto Sans CJK SC", "latin_font": "Arial", "os": "Linux"}


def detect_renderer() -> dict:
    helper = Path.home() / ".local/share/ppt-consultant-tools/render_pptx.py"
    if helper.is_file():
        return {"type": "helper_script", "path": str(helper), "available": True}
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if soffice:
        return {"type": "libreoffice_cli", "path": soffice, "available": True}
    candidates = [
        Path("/Applications/LibreOffice.app/Contents/MacOS/soffice"),
        Path("C:/Program Files/LibreOffice/program/soffice.exe"),
        Path("C:/Program Files (x86)/LibreOffice/program/soffice.exe"),
    ]
    for cand in candidates:
        if cand.is_file():
            return {"type": "libreoffice_cli", "path": str(cand), "available": True}
    return {
        "type": "manual_target_app",
        "path": None,
        "available": False,
        "note": "No local LibreOffice detected; open and visually inspect generated PPTX directly in WPS or PowerPoint.",
    }


def load_config() -> dict:
    cfg_file = config_path()
    data = {}
    if cfg_file.is_file():
        try:
            data = json.loads(cfg_file.read_text(encoding="utf-8"))
        except Exception:
            data = {}
    env_dir = os.environ.get("PPT_TEMPLATE_DIR")
    dirs = list(data.get("template_dirs") or [])
    if env_dir:
        resolved = str(Path(env_dir).expanduser().resolve())
        if resolved not in dirs:
            dirs.insert(0, resolved)
    data["template_dirs"] = dirs
    data.setdefault("preferred_template", None)
    data.setdefault("typography", default_typography())
    data["renderer"] = detect_renderer()
    return data


def save_config(data: dict) -> Path:
    cfg_file = config_path()
    cfg_file.parent.mkdir(parents=True, exist_ok=True)
    cfg_file.write_text(json.dumps(data, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    return cfg_file


def sha256_file(path: Path) -> str:
    h = hashlib.sha256()
    with path.open("rb") as f:
        for chunk in iter(lambda: f.read(1024 * 1024), b""):
            h.update(chunk)
    return h.hexdigest()


def _extract_theme_palette(package_zip: ZipFile) -> dict:
    palette = {}
    theme_names = sorted(n for n in package_zip.namelist() if re.match(r"ppt/theme/theme\d+\.xml$", n))
    if not theme_names:
        return palette
    try:
        root = ET.fromstring(package_zip.read(theme_names[0]), PARSER)
        scheme = root.find(".//a:clrScheme", NS)
        if scheme is None:
            return palette
        for key in ("dk1", "lt1", "dk2", "lt2", "accent1", "accent2", "accent3", "accent4"):
            node = scheme.find(f"a:{key}", NS)
            if node is None:
                continue
            srgb = node.find("a:srgbClr", NS)
            sysc = node.find("a:sysClr", NS)
            if srgb is not None and srgb.get("val"):
                palette[key] = "#" + srgb.get("val").upper()
            elif sysc is not None and sysc.get("lastClr"):
                palette[key] = "#" + sysc.get("lastClr").upper()
    except Exception:
        pass
    return palette


def _classify_slide_archetype(index: int, total: int, slide, slide_w: int, slide_h: int) -> dict:
    xml = slide._element
    text_shapes = []
    pic_boxes = []
    tables = 0
    charts = 0
    connectors = len(xml.findall(".//p:cxnSp", NS))
    has_transition = xml.find("p:transition", NS) is not None
    has_timing = xml.find("p:timing", NS) is not None

    full_text_parts = []
    for shape in slide.shapes:
        if shape.has_table:
            tables += 1
        if shape.has_chart:
            charts += 1
        if shape.shape_type == 13:
            area_ratio = (shape.width * shape.height) / max(1, slide_w * slide_h)
            if 0.03 <= area_ratio < 0.85:
                pic_boxes.append((shape.left / slide_w, shape.top / slide_h, shape.width / slide_w, shape.height / slide_h, area_ratio))
        elif shape.has_text_frame:
            t = (shape.text or "").strip()
            if t:
                full_text_parts.append(t)
                text_shapes.append((shape.left / slide_w, shape.top / slide_h, shape.width / slide_w, shape.height / slide_h, len(t)))

    full_text = " ".join(full_text_parts)
    pic_area = round(sum(b[4] for b in pic_boxes), 3)

    if index == 1:
        archetype = "cover"
    elif index == total and CLOSING_RE.search(full_text):
        archetype = "closing"
    elif TOC_RE.search(full_text) and index <= 3:
        archetype = "toc"
    elif tables > 0:
        archetype = "table_data"
    elif charts > 0:
        archetype = "chart_data"
    elif len(pic_boxes) >= 2:
        archetype = "multi_figure"
    elif len(pic_boxes) == 1 and pic_area >= 0.14:
        px, py, pw, ph, _ = pic_boxes[0]
        archetype = "evidence_left_text_right" if (pw < 0.72 and px < 0.35) else (
            "evidence_right_text_left" if (pw < 0.72 and px >= 0.35) else "evidence_top_text_bottom"
        )
    elif connectors >= 2 or len(text_shapes) >= 6:
        archetype = "process_or_grid"
    elif len(text_shapes) <= 2 and len(pic_boxes) == 0 and len(full_text) < 40:
        archetype = "section_divider" if index < total else "closing"
    elif len(text_shapes) <= 4 and len(pic_boxes) == 0:
        archetype = "clean_canvas"
    else:
        archetype = "structured_text"

    return {
        "page": index,
        "archetype": archetype,
        "text_blocks": len(text_shapes),
        "figures": len(pic_boxes),
        "figure_area_ratio": pic_area,
        "tables": tables,
        "charts": charts,
        "has_transition": has_transition,
        "has_timing": has_timing,
    }


def _infer_tags(rel_path: str, sample_text: str) -> tuple[list[str], list[str]]:
    haystack = f"{rel_path} {sample_text}".lower()
    topics = [tag for tag, kws in TOPIC_KEYWORDS.items() if any(k.lower() in haystack for k in kws)]
    tones = [tone for tone, kws in COLOR_TONE_KEYWORDS.items() if any(k.lower() in rel_path.lower() for k in kws)]
    return topics or ["通用学术"], tones


def analyze_template(pptx_path: Path, root_dir: Path) -> dict:
    rel_path = pptx_path.relative_to(root_dir).as_posix()
    file_hash = sha256_file(pptx_path)
    with ZipFile(pptx_path) as zf:
        palette = _extract_theme_palette(zf)
    prs = Presentation(pptx_path)
    w, h = prs.slide_width, prs.slide_height
    aspect = f"{round(w / h, 2)}"
    aspect_label = "16:9" if abs(w / h - 16 / 9) < 0.08 else ("4:3" if abs(w / h - 4 / 3) < 0.08 else aspect)

    ea_fonts, latin_fonts = Counter(), Counter()
    sizes = []
    pages = []
    sample_texts = []
    transition_slides = 0
    timing_slides = 0

    for idx, slide in enumerate(prs.slides, 1):
        pinfo = _classify_slide_archetype(idx, len(prs.slides), slide, w, h)
        pages.append(pinfo)
        if pinfo["has_transition"]:
            transition_slides += 1
        if pinfo["has_timing"]:
            timing_slides += 1
        xml = slide._element
        if idx <= 3:
            sample_texts.append(" ".join((t.text or "") for t in xml.findall(".//a:t", NS))[:160])
        for rpr in xml.findall(".//a:rPr", NS):
            if "sz" in rpr.attrib:
                try:
                    sizes.append(int(rpr.attrib["sz"]) / 100.0)
                except ValueError:
                    pass
            ea = rpr.find("a:ea", NS)
            if ea is not None and ea.get("typeface") and not ea.get("typeface").startswith("+"):
                ea_fonts[ea.get("typeface")] += 1
            lt = rpr.find("a:latin", NS)
            if lt is not None and lt.get("typeface") and not lt.get("typeface").startswith("+"):
                latin_fonts[lt.get("typeface")] += 1

    archetype_counts = Counter(p["archetype"] for p in pages)
    topics, tones = _infer_tags(rel_path, " ".join(sample_texts))
    donor_pages = {}
    for p in pages:
        donor_pages.setdefault(p["archetype"], []).append(p["page"])

    return {
        "rel_path": rel_path,
        "filename": pptx_path.name,
        "root_dir": str(root_dir),
        "sha256": file_hash,
        "size_mb": round(pptx_path.stat().st_size / (1024 * 1024), 2),
        "slide_count": len(prs.slides),
        "aspect_ratio": aspect_label,
        "palette": palette,
        "color_tones": tones,
        "topic_tags": topics,
        "top_ea_fonts": [f for f, _ in ea_fonts.most_common(3)],
        "top_latin_fonts": [f for f, _ in latin_fonts.most_common(3)],
        "font_size_range_pt": [round(min(sizes), 1), round(max(sizes), 1)] if sizes else [],
        "transition_slides": transition_slides,
        "timing_slides": timing_slides,
        "archetype_counts": dict(archetype_counts),
        "donor_pages": {k: v[:5] for k, v in donor_pages.items()},
    }


def learn_library(dirs: list[Path], force: bool = False) -> dict:
    existing_by_key = {}
    if not force and dna_path().is_file():
        try:
            old = json.loads(dna_path().read_text(encoding="utf-8"))
            for item in old.get("templates", []):
                existing_by_key[(item.get("root_dir"), item.get("rel_path"))] = item
        except Exception:
            pass

    templates = []
    errors = []
    reused = 0
    scanned = 0
    for root in dirs:
        if not root.is_dir():
            errors.append(f"Directory not found: {root}")
            continue
        for pptx in sorted(root.rglob("*.pptx")):
            if pptx.name.startswith("~$") or ".ppt-work" in pptx.parts:
                continue
            rel = pptx.relative_to(root).as_posix()
            key = (str(root), rel)
            try:
                cur_hash = sha256_file(pptx)
                cached = existing_by_key.get(key)
                if cached and cached.get("sha256") == cur_hash:
                    templates.append(cached)
                    reused += 1
                    continue
                templates.append(analyze_template(pptx, root))
                scanned += 1
            except (BadZipFile, ET.XMLSyntaxError, Exception) as exc:
                errors.append(f"{rel}: {exc}")

    # Distill library-level aesthetic summary for fast LLM consumption.
    all_accents = Counter(t["palette"].get("accent1") for t in templates if t["palette"].get("accent1"))
    all_topics = Counter(tag for t in templates for tag in t.get("topic_tags", []))
    all_ea = Counter(f for t in templates for f in t.get("top_ea_fonts", [])[:1])
    summary = {
        "updated_at": datetime.now(timezone.utc).isoformat(),
        "machine": platform.node(),
        "os": platform.system(),
        "template_dirs": [str(d) for d in dirs],
        "template_count": len(templates),
        "newly_scanned": scanned,
        "reused_from_cache": reused,
        "top_accent_colors": [c for c, _ in all_accents.most_common(8)],
        "top_ea_fonts": [f for f, _ in all_ea.most_common(5)],
        "topic_distribution": dict(all_topics),
        "templates_with_animations": sum(1 for t in templates if t.get("transition_slides") or t.get("timing_slides")),
        "errors": errors[:20],
        "templates": templates,
    }
    dna_path().parent.mkdir(parents=True, exist_ok=True)
    dna_path().write_text(json.dumps(summary, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    return summary


def resolve_template(query: str, cfg: dict) -> list[str]:
    q_path = Path(query).expanduser()
    if q_path.is_file():
        return [str(q_path.resolve())]
    matches = []
    q_lower = query.lower()
    for d in cfg.get("template_dirs", []):
        root = Path(d).expanduser()
        if not root.is_dir():
            continue
        direct = root / query
        if direct.is_file():
            return [str(direct.resolve())]
        for p in root.rglob("*.pptx"):
            if p.name.startswith("~$"):
                continue
            rel = p.relative_to(root).as_posix()
            if q_lower in rel.lower() or q_lower in p.name.lower():
                matches.append(str(p.resolve()))
    return sorted(set(matches))


def _load_taste_memory(cfg: dict) -> dict:
    mem_file = state_home() / "taste-memory.json"
    if mem_file.is_file():
        try:
            return json.loads(mem_file.read_text(encoding="utf-8"))
        except Exception:
            pass
    for d in cfg.get("template_dirs", []):
        synced = Path(d) / ".ppt-consultant-memory.json"
        if synced.is_file():
            try:
                return json.loads(synced.read_text(encoding="utf-8"))
            except Exception:
                pass
    return {}


def recommend_templates(topic: str, purpose: str | None, top_k: int) -> dict:
    cfg = load_config()
    if not dna_path().is_file():
        raise RuntimeError(f"Template DNA index not found at {dna_path()}. Run `library_manager.py learn` first.")
    dna = json.loads(dna_path().read_text(encoding="utf-8"))
    memory = _load_taste_memory(cfg)
    feedback = memory.get("template_feedback", [])
    preferred = (cfg.get("preferred_template") or "").lower()

    query_text = f"{topic} {purpose or ''}".lower()
    query_tags = {tag for tag, kws in TOPIC_KEYWORDS.items() if any(k.lower() in query_text for k in kws)}
    if purpose == "literature_sharing":
        query_tags.update({"文献汇报", "组会"})
    elif purpose == "defense":
        query_tags.add("论文答辩")
    elif purpose == "grant":
        query_tags.add("基金申报")

    scored = []
    for item in dna.get("templates", []):
        full_path = Path(item["root_dir"]) / item["rel_path"]
        if not full_path.is_file():
            continue
        score = 0.0
        reasons = []
        tags = set(item.get("topic_tags", []))
        overlap = tags & query_tags
        if overlap:
            score += 4.0 * len(overlap)
            reasons.append(f"主题契合({', '.join(sorted(overlap))})")
        if item.get("aspect_ratio") == "16:9":
            score += 1.5
        if item.get("size_mb", 99) <= 10.0:
            score += 1.0
        else:
            score -= 1.0
        archetypes = item.get("archetype_counts", {})
        academic_richness = sum(
            1 for k in ("evidence_left_text_right", "evidence_top_text_bottom", "multi_figure", "table_data", "clean_canvas")
            if archetypes.get(k, 0) > 0
        )
        score += academic_richness * 0.8
        if academic_richness >= 2:
            reasons.append("含多图/表格/干净母版页型")

        # Direct keyword hit in filename
        for token in re.findall(r"[\u4e00-\u9fff]{2,}|[a-z0-9]{3,}", query_text):
            if token in item["rel_path"].lower():
                score += 2.5
                reasons.append(f"名称匹配({token})")

        # Preferred template boost
        if preferred and (preferred in item["rel_path"].lower() or preferred in item["filename"].lower()):
            score += 3.5
            reasons.append("用户当前常用偏好模板")

        # Historical feedback boost/penalty from self-learning memory
        for fb in feedback:
            fb_tpl = (fb.get("template") or "").lower()
            if fb_tpl and (fb_tpl in item["rel_path"].lower() or fb_tpl in item["filename"].lower()):
                rating = fb.get("rating", 3)
                delta = (rating - 3) * 1.5
                score += delta
                if delta > 0:
                    reasons.append(f"历史高评分({rating}/5)")
                elif delta < 0:
                    reasons.append(f"历史反馈不佳({rating}/5)")

        scored.append({
            "score": round(score, 2),
            "filename": item["filename"],
            "rel_path": item["rel_path"],
            "local_path": str(full_path),
            "slide_count": item["slide_count"],
            "size_mb": item["size_mb"],
            "palette": item["palette"],
            "topic_tags": item["topic_tags"],
            "donor_pages": item["donor_pages"],
            "needs_animation_strip": bool(item.get("transition_slides") or item.get("timing_slides")),
            "reasons": sorted(set(reasons)),
        })

    scored.sort(key=lambda x: (-x["score"], x["size_mb"]))
    return {
        "topic": topic,
        "purpose": purpose,
        "inferred_tags": sorted(query_tags),
        "recommendations": scored[:top_k],
    }


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    sub = parser.add_subparsers(dest="cmd", required=True)

    p_status = sub.add_parser("status", help="Show current machine config, detected renderer, fonts, and DNA index status")

    p_set = sub.add_parser("set-dir", help="Register one or more local template directories for this computer")
    p_set.add_argument("dirs", nargs="+", type=Path)
    p_set.add_argument("--replace", action="store_true", help="Replace existing template_dirs instead of appending")
    p_set.add_argument("--preferred", type=str, help="Optional preferred template filename or relative path")

    p_learn = sub.add_parser("learn", help="Scan template directories and extract Design DNA & layout archetypes")
    p_learn.add_argument("--dir", action="append", type=Path, help="Override or add directory for this scan")
    p_learn.add_argument("--force", action="store_true", help="Ignore SHA256 cache and re-parse all templates")

    p_res = sub.add_parser("resolve", help="Resolve a portable template filename/relative path to this computer's local path")
    p_res.add_argument("query", type=str)

    p_rec = sub.add_parser("recommend", help="Recommend best templates for a topic using Design DNA and taste memory")
    p_rec.add_argument("--topic", required=True, type=str)
    p_rec.add_argument("--purpose", choices=("literature_sharing", "defense", "grant", "general"), default="general")
    p_rec.add_argument("--top", type=int, default=5)

    args = parser.parse_args()
    try:
        if args.cmd == "status":
            cfg = load_config()
            idx_exists = dna_path().is_file()
            idx_count = 0
            if idx_exists:
                idx_count = json.loads(dna_path().read_text(encoding="utf-8")).get("template_count", 0)
            print(json.dumps({
                "config_file": str(config_path()),
                "dna_index": str(dna_path()),
                "dna_indexed_templates": idx_count,
                **cfg,
            }, ensure_ascii=False, indent=2))
        elif args.cmd == "set-dir":
            cfg = load_config()
            new_dirs = [] if args.replace else list(cfg.get("template_dirs", []))
            for d in args.dirs:
                resolved = d.expanduser().resolve()
                if not resolved.is_dir():
                    raise ValueError(f"Template directory does not exist: {resolved}")
                if str(resolved) not in new_dirs:
                    new_dirs.append(str(resolved))
            cfg["template_dirs"] = new_dirs
            if args.preferred is not None:
                cfg["preferred_template"] = args.preferred
            saved = save_config(cfg)
            print(json.dumps({"saved": str(saved), "template_dirs": cfg["template_dirs"],
                              "preferred_template": cfg["preferred_template"],
                              "typography": cfg["typography"], "renderer": cfg["renderer"]}, ensure_ascii=False, indent=2))
        elif args.cmd == "learn":
            cfg = load_config()
            dirs = [Path(d).expanduser().resolve() for d in (args.dir or cfg.get("template_dirs", []))]
            if not dirs:
                raise ValueError("No template directories configured. Run `library_manager.py set-dir <path>` first.")
            summary = learn_library(dirs, force=args.force)
            out = {k: v for k, v in summary.items() if k != "templates"}
            out["dna_file"] = str(dna_path())
            print(json.dumps(out, ensure_ascii=False, indent=2))
        elif args.cmd == "resolve":
            cfg = load_config()
            matches = resolve_template(args.query, cfg)
            print(json.dumps({"query": args.query, "matches": matches}, ensure_ascii=False, indent=2))
        elif args.cmd == "recommend":
            res = recommend_templates(args.topic, args.purpose, args.top)
            print(json.dumps(res, ensure_ascii=False, indent=2))
        return 0
    except Exception as exc:
        print(f"Library manager error: {exc}", file=sys.stderr)
        return 2


if __name__ == "__main__":
    sys.exit(main())
