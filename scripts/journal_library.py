#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""主流期刊排版库查询与 format_profile.json 生成脚本。

该脚本只读取技能内置的期刊库并生成保守配置；期刊官方参数仍需在执行排版前
按 references/journal-research.md 重新检索或用官方模板复核。
"""

from __future__ import annotations

import argparse
import copy
import json
import sys
from pathlib import Path
from typing import Any

SCRIPT_DIR = Path(__file__).resolve().parent
SKILL_ROOT = SCRIPT_DIR.parent
LIBRARY_PATH = SKILL_ROOT / "references" / "journals" / "journal_profiles.json"

sys.path.insert(0, str(SCRIPT_DIR))
import paper_format  # noqa: E402


def load_library() -> dict[str, Any]:
    with LIBRARY_PATH.open("r", encoding="utf-8-sig") as f:
        data = json.load(f)
    if not isinstance(data.get("journals"), list):
        raise ValueError("journal_profiles.json 缺少 journals 数组")
    return data


def normalize(text: str) -> str:
    return "".join(str(text).lower().split())


def journal_search_text(journal: dict[str, Any]) -> str:
    fields = [
        journal.get("id", ""),
        journal.get("name", ""),
        journal.get("short_name", ""),
        journal.get("publisher", ""),
        " ".join(journal.get("aliases", [])),
        " ".join(journal.get("disciplines", [])),
        journal.get("region", ""),
        json.dumps(journal.get("requirements", {}), ensure_ascii=False),
    ]
    return normalize(" ".join(fields))


def score_journal(journal: dict[str, Any], query: str) -> int:
    if not query:
        return 0
    q = normalize(query)
    if not q:
        return 0
    score = 0
    direct_fields = [
        journal.get("id", ""),
        journal.get("name", ""),
        journal.get("short_name", ""),
        journal.get("publisher", ""),
        *journal.get("aliases", []),
    ]
    for field in direct_fields:
        nf = normalize(field)
        if q == nf:
            score += 100
        elif q in nf or nf in q:
            score += 40
    searchable = journal_search_text(journal)
    for token in q.replace(",", " ").replace("，", " ").split():
        if token and token in searchable:
            score += 8
    if any(token in searchable for token in ["电力电子", "电气工程", "电子信息", "人工智能", "能源", "自动化"]):
        if any(keyword in q for keyword in ["电力", "电子", "电气", "能源", "自动化", "人工智能", "计算机"]):
            score += 2
    return score


def search_journals(query: str = "", limit: int = 8) -> list[dict[str, Any]]:
    library = load_library()
    journals = library["journals"]
    if query:
        ranked = [(score_journal(j, query), j) for j in journals]
        ranked = [(score, j) for score, j in ranked if score > 0]
        ranked.sort(key=lambda item: (-item[0], item[1].get("name", "")))
        journals = [j for _, j in ranked]
    else:
        journals = sorted(journals, key=lambda j: j.get("name", ""))
    return journals[:max(1, limit)]


def compact_journal(journal: dict[str, Any]) -> dict[str, Any]:
    req = journal.get("requirements", {})
    return {
        "id": journal.get("id"),
        "name": journal.get("name"),
        "short_name": journal.get("short_name"),
        "publisher": journal.get("publisher"),
        "region": journal.get("region"),
        "disciplines": journal.get("disciplines", []),
        "aliases": journal.get("aliases", []),
        "official_guide_url": journal.get("official_guide_url"),
        "template_url": journal.get("template_url"),
        "verification_status": journal.get("verification_status"),
        "summary": req.get("note") or req.get("template") or req.get("initial_submission") or "",
    }


def make_select_options(query: str, limit: int) -> list[dict[str, str]]:
    journals = search_journals(query, limit)
    options = []
    for journal in journals[:4]:
        req = journal.get("requirements", {})
        description_parts = [
            journal.get("publisher", ""),
            journal.get("region", ""),
            req.get("columns") and f"{req['columns']}栏" or "",
            req.get("line_spacing", ""),
            req.get("abstract", ""),
        ]
        description = "；".join(part for part in description_parts if part)
        if len(description) > 190:
            description = description[:187] + "..."
        options.append({
            "label": journal.get("short_name") or journal.get("name") or journal.get("id"),
            "description": description or journal.get("official_guide_url", ""),
            "journal_id": journal.get("id"),
        })
    return options


def find_journal(journal_id: str) -> dict[str, Any]:
    library = load_library()
    for journal in library["journals"]:
        if journal.get("id") == journal_id:
            return journal
    raise KeyError(f"未找到期刊 ID：{journal_id}")


def deep_merge(base: dict[str, Any], override: dict[str, Any]) -> dict[str, Any]:
    for key, value in override.items():
        if isinstance(value, dict) and isinstance(base.get(key), dict):
            deep_merge(base[key], value)
        else:
            base[key] = copy.deepcopy(value)
    return base


def build_profile(journal_id: str, output: Path) -> dict[str, Any]:
    journal = find_journal(journal_id)
    profile = copy.deepcopy(paper_format.DEFAULT_PROFILE)
    profile["schema_version"] = "1.0"
    profile["journal"].update({
        "name": journal.get("name", ""),
        "short_name": journal.get("short_name", ""),
        "publisher": journal.get("publisher", ""),
        "source_urls": journal.get("source_urls", [journal.get("official_guide_url", "")]),
        "template_url": journal.get("template_url", ""),
        "retrieved_at": journal.get("retrieved_at", ""),
        "verification_status": journal.get("verification_status", ""),
        "notes": "由内置期刊库生成；执行排版前应重新核对官方指南/模板。" + (journal.get("requirements", {}).get("note", "") or ""),
    })
    overrides = journal.get("profile_overrides", {})
    deep_merge(profile, overrides)
    profile.setdefault("journal_library", {})
    profile["journal_library"] = {
        "id": journal.get("id"),
        "name": journal.get("name"),
        "official_guide_url": journal.get("official_guide_url"),
        "template_url": journal.get("template_url"),
        "manual_review": journal.get("manual_review", []),
    }
    output.parent.mkdir(parents=True, exist_ok=True)
    paper_format.save_json(output, profile)
    return profile


def cmd_list(args: argparse.Namespace) -> int:
    journals = search_journals(args.query or "", args.limit)
    if args.json:
        print(json.dumps([compact_journal(j) for j in journals], ensure_ascii=False, indent=2))
    else:
        for j in journals:
            print(f"{j.get('id')}\t{j.get('short_name') or j.get('name')}\t{j.get('publisher','')}\t{j.get('verification_status','')}")
    return 0


def cmd_select_options(args: argparse.Namespace) -> int:
    options = make_select_options(args.query or "", args.limit)
    print(json.dumps(options, ensure_ascii=False, indent=2))
    return 0


def cmd_show(args: argparse.Namespace) -> int:
    journal = find_journal(args.journal_id)
    print(json.dumps(journal, ensure_ascii=False, indent=2))
    return 0


def cmd_init_profile(args: argparse.Namespace) -> int:
    profile = build_profile(args.journal_id, Path(args.output))
    print(f"已生成期刊配置：{args.output}")
    print(f"期刊：{profile['journal']['name']}")
    print(f"来源状态：{profile['journal'].get('verification_status','')}")
    return 0


def cmd_validate_library(args: argparse.Namespace) -> int:
    library = load_library()
    errors = []
    required = ["id", "name", "official_guide_url", "source_urls", "retrieved_at", "verification_status", "requirements"]
    seen_ids = set()
    for index, journal in enumerate(library["journals"]):
        for field in required:
            if not journal.get(field):
                errors.append(f"journals[{index}] 缺少字段 {field}")
        jid = journal.get("id")
        if jid in seen_ids:
            errors.append(f"期刊 ID 重复：{jid}")
        seen_ids.add(jid)
        if not str(journal.get("official_guide_url", "")).startswith(("http://", "https://")):
            errors.append(f"{jid}: official_guide_url 必须是 URL")
    if errors:
        print(json.dumps({"ok": False, "errors": errors}, ensure_ascii=False, indent=2))
        return 1
    print(json.dumps({"ok": True, "journal_count": len(library["journals"]), "path": str(LIBRARY_PATH)}, ensure_ascii=False, indent=2))
    return 0


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(description="自动排版技能期刊库工具")
    sub = parser.add_subparsers(dest="command", required=True)

    p = sub.add_parser("list", help="列出或搜索期刊")
    p.add_argument("--query", default="")
    p.add_argument("--limit", type=int, default=8)
    p.add_argument("--json", action="store_true")
    p.set_defaults(func=cmd_list)

    p = sub.add_parser("select-options", help="生成 interaction.ask 可直接使用的候选选项")
    p.add_argument("--query", default="")
    p.add_argument("--limit", type=int, default=4)
    p.set_defaults(func=cmd_select_options)

    p = sub.add_parser("show", help="查看期刊完整条目")
    p.add_argument("--journal-id", required=True)
    p.set_defaults(func=cmd_show)

    p = sub.add_parser("init-profile", help="从期刊库生成 format_profile.json")
    p.add_argument("--journal-id", required=True)
    p.add_argument("--output", required=True)
    p.set_defaults(func=cmd_init_profile)

    p = sub.add_parser("validate-library", help="校验期刊库 JSON 结构")
    p.set_defaults(func=cmd_validate_library)
    return parser


def main() -> int:
    args = build_parser().parse_args()
    return args.func(args)


if __name__ == "__main__":
    raise SystemExit(main())
