#!/usr/bin/env python3
"""Persistent self-learning taste & layout-recipe memory for ppt-consultant.

Stores distilled user aesthetic rules, high-scoring synthesized layout recipes,
and topic-to-template feedback in ~/.config/ppt-consultant/taste-memory.json
(with optional sync into a shared template directory for multi-machine use).
"""
from __future__ import annotations

import argparse
from datetime import datetime, timezone
import json
import os
from pathlib import Path
import sys


def state_home() -> Path:
    env = os.environ.get("PPT_CONSULTANT_HOME")
    if env:
        return Path(env).expanduser().resolve()
    return Path.home() / ".config" / "ppt-consultant"


def memory_path() -> Path:
    return state_home() / "taste-memory.json"


def default_memory() -> dict:
    return {
        "schema_version": 1,
        "updated_at": datetime.now(timezone.utc).isoformat(),
        "rules": [
            {
                "kind": "avoid",
                "category": "animation",
                "rule": "学术汇报与文献分享默认禁止翻页切换动画和多余元素入场动画",
                "source": "user_baseline",
            },
            {
                "kind": "prefer",
                "category": "structure",
                "rule": "文献分享采用研究总览+逐图讲解，方法语境贴回结果图，结束页前单列作者结论页",
                "source": "user_baseline",
            },
            {
                "kind": "avoid",
                "category": "visual",
                "rule": "禁止机械给整页每段文字套方框，优先用留白、对齐、细线和轻量方法胶囊分层",
                "source": "user_baseline",
            },
        ],
        "learned_layouts": [],
        "template_feedback": [],
    }


def load_memory() -> dict:
    path = memory_path()
    if path.is_file():
        return json.loads(path.read_text(encoding="utf-8"))
    return default_memory()


def save_memory(data: dict) -> Path:
    data["updated_at"] = datetime.now(timezone.utc).isoformat()
    path = memory_path()
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(data, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    return path


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    sub = parser.add_subparsers(dest="cmd", required=True)

    sub.add_parser("show", help="Print current taste memory, learned layouts, and template feedback")

    p_rule = sub.add_parser("add-rule", help="Record a distilled user preference or anti-pattern")
    p_rule.add_argument("--kind", choices=("prefer", "avoid"), required=True)
    p_rule.add_argument("--category", choices=("visual", "structure", "typography", "animation", "delivery"), required=True)
    p_rule.add_argument("--rule", required=True)
    p_rule.add_argument("--source", default="user_feedback")

    p_layout = sub.add_parser("save-layout", help="Save a proven custom synthesized layout recipe")
    p_layout.add_argument("--name", required=True)
    p_layout.add_argument("--archetype", required=True, help="e.g. wide_figure_3col_bottom, gap_3step, paper_identity")
    p_layout.add_argument("--description", required=True)
    p_layout.add_argument("--elements-json", required=True, type=Path, help="JSON array of template_deck add_elements specs")
    p_layout.add_argument("--tags", nargs="*", default=[])

    p_fb = sub.add_parser("record-feedback", help="Record topic-to-template satisfaction feedback")
    p_fb.add_argument("--topic", required=True)
    p_fb.add_argument("--template", required=True, help="Portable template filename or relative path")
    p_fb.add_argument("--rating", type=int, choices=(1, 2, 3, 4, 5), required=True)
    p_fb.add_argument("--purpose", default="general")
    p_fb.add_argument("--notes", default="")

    p_exp = sub.add_parser("sync-export", help="Export taste memory JSON (e.g., into synced template folder)")
    p_exp.add_argument("--out", required=True, type=Path)

    p_imp = sub.add_parser("sync-import", help="Merge taste memory JSON from another computer")
    p_imp.add_argument("--src", required=True, type=Path)

    args = parser.parse_args()
    try:
        mem = load_memory()
        if args.cmd == "show":
            print(json.dumps(mem, ensure_ascii=False, indent=2))
        elif args.cmd == "add-rule":
            entry = {"kind": args.kind, "category": args.category, "rule": args.rule.strip(),
                     "source": args.source, "recorded_at": datetime.now(timezone.utc).isoformat()}
            existing = [r for r in mem["rules"] if r["rule"] == entry["rule"] and r["kind"] == entry["kind"]]
            if not existing:
                mem["rules"].append(entry)
            saved = save_memory(mem)
            print(json.dumps({"saved": str(saved), "rules_count": len(mem["rules"])}, ensure_ascii=False))
        elif args.cmd == "save-layout":
            elements = json.loads(args.elements_json.read_text(encoding="utf-8"))
            if not isinstance(elements, list) or not elements:
                raise ValueError("elements-json must contain a non-empty JSON array")
            recipe = {
                "name": args.name,
                "archetype": args.archetype,
                "description": args.description,
                "tags": args.tags,
                "elements": elements,
                "recorded_at": datetime.now(timezone.utc).isoformat(),
            }
            mem["learned_layouts"] = [l for l in mem["learned_layouts"] if l.get("name") != args.name]
            mem["learned_layouts"].append(recipe)
            saved = save_memory(mem)
            print(json.dumps({"saved": str(saved), "learned_layouts_count": len(mem["learned_layouts"])}, ensure_ascii=False))
        elif args.cmd == "record-feedback":
            mem["template_feedback"].append({
                "topic": args.topic,
                "template": args.template,
                "purpose": args.purpose,
                "rating": args.rating,
                "notes": args.notes,
                "recorded_at": datetime.now(timezone.utc).isoformat(),
            })
            saved = save_memory(mem)
            print(json.dumps({"saved": str(saved), "feedback_count": len(mem["template_feedback"])}, ensure_ascii=False))
        elif args.cmd == "sync-export":
            out = args.out.expanduser().resolve()
            out.parent.mkdir(parents=True, exist_ok=True)
            out.write_text(json.dumps(mem, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
            print(json.dumps({"exported": str(out), "rules": len(mem["rules"]),
                              "layouts": len(mem["learned_layouts"]), "feedback": len(mem["template_feedback"])}, ensure_ascii=False))
        elif args.cmd == "sync-import":
            incoming = json.loads(args.src.expanduser().resolve().read_text(encoding="utf-8"))
            seen_rules = {(r["kind"], r["rule"]) for r in mem["rules"]}
            for r in incoming.get("rules", []):
                if (r.get("kind"), r.get("rule")) not in seen_rules:
                    mem["rules"].append(r)
                    seen_rules.add((r.get("kind"), r.get("rule")))
            by_name = {l["name"]: l for l in mem["learned_layouts"]}
            for l in incoming.get("learned_layouts", []):
                by_name[l["name"]] = l
            mem["learned_layouts"] = list(by_name.values())
            seen_fb = {(f.get("topic"), f.get("template"), f.get("recorded_at")) for f in mem["template_feedback"]}
            for f in incoming.get("template_feedback", []):
                key = (f.get("topic"), f.get("template"), f.get("recorded_at"))
                if key not in seen_fb:
                    mem["template_feedback"].append(f)
                    seen_fb.add(key)
            saved = save_memory(mem)
            print(json.dumps({"merged_into": str(saved), "rules": len(mem["rules"]),
                              "layouts": len(mem["learned_layouts"]), "feedback": len(mem["template_feedback"])}, ensure_ascii=False))
        return 0
    except Exception as exc:
        print(f"Memory store error: {exc}", file=sys.stderr)
        return 2


if __name__ == "__main__":
    sys.exit(main())
