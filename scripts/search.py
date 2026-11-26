"""装备图鉴库检索：按关键词、标签、类别、依据等级、稀有度组合筛选。

用法：
    python scripts/search.py --keyword 剑 --tag 圣洁 --category 剑 --grade "D 原创设定" --rarity 传说

各条件为「与」关系；都不传时列出全部条目。只读 xlsx，不修改任何文件。
"""
import argparse
from pathlib import Path

import openpyxl

ROOT = Path(__file__).resolve().parent.parent
DEFAULT_FILE = ROOT / "gear-codex.xlsx"

KEYWORD_FIELDS = ["名称", "视觉锚点", "通用描述词", "备注"]
REQUIRED_HEADERS = ["编号", "名称", "类别/部位", "稀有度", "依据等级", "立绘适配标签", "通用描述词"] + KEYWORD_FIELDS


def main():
    ap = argparse.ArgumentParser(description="检索装备图鉴库")
    ap.add_argument("--keyword", help="关键词，匹配名称、视觉锚点、通用描述词、备注，不区分大小写")
    ap.add_argument("--tag", help="立绘适配标签，需与清单中的单个标签完全一致")
    ap.add_argument("--category", help="类别/部位，需完全一致")
    ap.add_argument("--grade", help="依据等级，需完全一致，例如「D 原创设定」")
    ap.add_argument("--rarity", help="稀有度，需完全一致")
    ap.add_argument("--file", type=Path, default=DEFAULT_FILE, help="图鉴库 xlsx 路径")
    args = ap.parse_args()

    path = args.file.resolve()
    if not path.is_file():
        print(f"文件不存在：{path}")
        return 2

    wb = openpyxl.load_workbook(path, data_only=True)
    if "总表" not in wb.sheetnames:
        print("缺少「总表」工作表")
        return 2
    ws = wb["总表"]
    headers = [c.value for c in ws[1]]
    missing = [name for name in dict.fromkeys(REQUIRED_HEADERS) if name not in headers]
    if missing:
        print(f"总表缺少字段：{missing}")
        return 2
    idx = {name: i for i, name in enumerate(headers)}

    keyword = args.keyword.casefold() if args.keyword else None
    hits = []
    for r in range(2, ws.max_row + 1):
        vals = [ws.cell(r, c).value for c in range(1, len(headers) + 1)]
        if not str(vals[idx["编号"]] or "").strip():
            continue
        if args.category and str(vals[idx["类别/部位"]] or "") != args.category:
            continue
        if args.grade and str(vals[idx["依据等级"]] or "") != args.grade:
            continue
        if args.rarity and str(vals[idx["稀有度"]] or "") != args.rarity:
            continue
        if args.tag:
            tags = [t.strip() for t in str(vals[idx["立绘适配标签"]] or "").split("/")]
            if args.tag not in tags:
                continue
        if keyword is not None:
            text = " ".join(str(vals[idx[f]] or "") for f in KEYWORD_FIELDS).casefold()
            if keyword not in text:
                continue
        hits.append(vals)

    for vals in hits:
        desc = str(vals[idx["通用描述词"]] or "")
        print(
            f"{vals[idx['编号']]} | {vals[idx['名称']]} | {vals[idx['类别/部位']]} | "
            f"{vals[idx['依据等级']]} | {vals[idx['立绘适配标签']]} | {desc[:40]}"
        )
    print(f"命中数：{len(hits)}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
