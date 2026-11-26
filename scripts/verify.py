"""读回校验装备图鉴库。发现问题时以非零退出码结束。

用法：
    python scripts/verify.py --file gear-codex.xlsx
"""
import argparse
import json
import re
from collections import Counter
from pathlib import Path

import openpyxl

ROOT = Path(__file__).resolve().parent.parent
DEFAULT_FILE = ROOT / "gear-codex.xlsx"
TAXONOMY_PATH = ROOT / "config" / "taxonomy.json"


def load_taxonomy():
    """读取 config/taxonomy.json；缺失或格式错误时打印明确错误并以非 0 退出。"""
    try:
        with TAXONOMY_PATH.open(encoding="utf-8") as fh:
            obj = json.load(fh)
    except FileNotFoundError:
        print(f"配置文件缺失：{TAXONOMY_PATH}")
        raise SystemExit(2)
    except (OSError, json.JSONDecodeError) as exc:
        print(f"配置文件读取或解析失败：{TAXONOMY_PATH}：{exc}")
        raise SystemExit(2)
    groups = obj.get("tag_groups") if isinstance(obj, dict) else None
    rarities = obj.get("rarities") if isinstance(obj, dict) else None
    style_words = obj.get("style_words") if isinstance(obj, dict) else None
    bad_groups = (
        not isinstance(groups, dict) or not groups
        or any(not isinstance(v, list) or not v or any(not isinstance(t, str) or not t for t in v)
               for v in groups.values())
    )
    bad_rarities = (
        not isinstance(rarities, list) or not rarities
        or any(not isinstance(r, str) or not r for r in rarities)
    )
    bad_style = (
        not isinstance(style_words, list) or not style_words
        or any(not isinstance(w, str) or not w for w in style_words)
    )
    if bad_groups or bad_rarities or bad_style:
        print(f"配置文件格式错误：{TAXONOMY_PATH}："
              "tag_groups 需为非空分组且各组为非空字符串数组；"
              "rarities 与 style_words 需为非空字符串数组")
        raise SystemExit(2)
    return obj


_TAXONOMY = load_taxonomy()
ALLOWED_TAGS = set(t for group in _TAXONOMY["tag_groups"].values() for t in group)
ALLOWED_CATS = set("刀 剑 斧 匕首 弓箭 法杖 棍棒 法器 枪炮 其他 头部 身体 腿部 靴子 手部 饰品".split())
PREFIX_TO_CAT = {
    "W-SWORD-": "剑", "W-BLADE-": "刀", "W-AXE-": "斧", "W-DAGGER-": "匕首",
    "W-BOW-": "弓箭", "W-STAFF-": "法杖", "W-CLUB-": "棍棒", "W-ARCANE-": "法器",
    "W-GUN-": "枪炮", "W-OTHER-": "其他",
    "A-HEAD-": "头部", "A-BODY-": "身体", "A-LEGS-": "腿部",
    "A-BOOTS-": "靴子", "A-HANDS-": "手部", "AC-": "饰品",
}
STYLE_WORDS = _TAXONOMY["style_words"]
ALLOWED_RARITIES = tuple(_TAXONOMY["rarities"])
ALLOWED_GRADES = {"A 原文可查", "B 模型可见", "C 据名转写", "D 原创设定"}

M_MODEL = "【依据层级：名称＋模型，来源页未逐件描述】"
M_REWRITE = "【依据层级：原文给出能力/来历，形制与配色为据资料转写，非逐件设定】"
M_ORIGINAL = "【依据层级：原创设定，形制与配色由作者设计】"

EXPECTED_HEADERS = [
    "编号", "名称", "原名", "来源游戏", "梯队", "类别/部位", "稀有度", "原游戏评级",
    "视觉锚点", "通用描述词", "AI 生图提示词", "立绘适配标签", "轮廓", "材质", "配色",
    "标识", "适用角色风格", "参考来源", "备注", "依据等级",
]
NOTE_KEYWORDS = [
    "建库目的", "收录范围", "排除规则", "法器收录", "稀有度口径", "通用描述词",
    "AI 生图提示词", "视觉锚点", "外观四项", "适用角色风格", "参考来源",
    "去重规则", "资料整理方式", "依据等级", "编号体系", "数据文件", "当前规模",
]
GROUPS = {
    "武器": {"刀", "剑", "斧", "匕首", "弓箭", "法杖", "棍棒", "法器", "枪炮", "其他"},
    "头部": {"头部"}, "身体": {"身体"}, "腿部": {"腿部"},
    "靴子": {"靴子"}, "手部": {"手部"}, "饰品": {"饰品"},
}


def grade_from_note(note):
    if M_MODEL in note:
        return "B 模型可见"
    if M_REWRITE in note:
        return "C 据名转写"
    if M_ORIGINAL in note:
        return "D 原创设定"
    return "A 原文可查"


def main():
    ap = argparse.ArgumentParser(description="读回校验装备图鉴库")
    ap.add_argument("--file", type=Path, default=DEFAULT_FILE, help="待校验的 xlsx 路径")
    args = ap.parse_args()
    path = args.file.resolve()
    if not path.is_file():
        print(f"文件不存在：{path}")
        return 2

    wb = openpyxl.load_workbook(path, data_only=True)
    print("sheets:", wb.sheetnames)
    if "总表" not in wb.sheetnames:
        print("缺少「总表」工作表")
        return 1
    ws = wb["总表"]
    print("dimensions:", ws.max_row, "rows x", ws.max_column, "cols")
    headers = [c.value for c in ws[1]]
    print("headers:", headers)
    idx = {name: i for i, name in enumerate(headers)}

    issues = []
    if headers != EXPECTED_HEADERS:
        issues.append((0, "总表表头与规范不一致", headers))

    lengths = []
    ids = []
    sources = Counter()
    cats = Counter()
    tiers = Counter()

    for r in range(2, ws.max_row + 1):
        vals = [ws.cell(r, c).value for c in range(1, len(headers) + 1)]
        blank = [headers[i] for i, v in enumerate(vals)
                 if (v is None or str(v).strip() == "") and headers[i] != "原名"]
        if blank:
            issues.append((r, "存在空字段", blank))

        rid = vals[idx["编号"]]
        source_game = vals[idx["来源游戏"]]
        tier = vals[idx["梯队"]]
        cat = vals[idx["类别/部位"]]
        rarity = vals[idx["稀有度"]]
        desc = str(vals[idx["通用描述词"]] or "")
        tags = vals[idx["立绘适配标签"]]
        source = str(vals[idx["参考来源"]] or "")
        note = str(vals[idx["备注"]] or "")
        grade = vals[idx["依据等级"]]
        prompt = vals[idx["AI 生图提示词"]]
        ids.append(rid)
        sources[source_game] += 1
        cats[cat] += 1
        tiers[tier] += 1

        if not str(prompt or "").strip():
            issues.append((r, "AI 生图提示词为空", ""))
        elif desc not in str(prompt):
            issues.append((r, "AI 生图提示词未包含描述词", ""))

        if grade not in ALLOWED_GRADES:
            issues.append((r, "依据等级越界", grade))
        else:
            expect = grade_from_note(note)
            if grade != expect:
                issues.append((r, "依据等级与备注标记不符", f"{grade} / 应为 {expect}"))

        lengths.append(len(desc))
        if not 70 <= len(desc) <= 105:
            issues.append((r, "描述词字数越界", len(desc)))
        if re.search(r"[A-Za-z]", desc):
            issues.append((r, "描述词含英文", ""))
        for word in STYLE_WORDS:
            if word in desc:
                issues.append((r, "描述词含画风词", word))

        tag_list = [t.strip() for t in str(tags or "").split("/")]
        if not 1 <= len(tag_list) <= 3:
            issues.append((r, "标签数量异常", len(tag_list)))
        for tag in tag_list:
            if tag not in ALLOWED_TAGS:
                issues.append((r, "标签不在清单内", tag))

        if cat not in ALLOWED_CATS:
            issues.append((r, "类别越界", cat))
        if rarity not in ALLOWED_RARITIES:
            issues.append((r, "稀有度越界", rarity))
        if grade == "D 原创设定":
            if not source.strip():
                issues.append((r, "原创档参考来源为空", source))
        elif not source.startswith(("http://", "https://")):
            issues.append((r, "参考来源不是URL", source))

        matched = [p for p in PREFIX_TO_CAT if str(rid or "").startswith(p)]
        if not matched:
            issues.append((r, "编号前缀未识别", rid))
        elif PREFIX_TO_CAT[max(matched, key=len)] != cat:
            issues.append((r, "编号前缀与类别不符", f"{rid} / {cat}"))

    dup = [k for k, v in Counter(ids).items() if v > 1]
    if dup:
        issues.append((0, "编号重复", dup))

    print("--- 校验结果 ---")
    print("描述词字数范围:", (min(lengths), max(lengths)) if lengths else "无条目")
    print("梯队列:", dict(tiers))
    print("类别分布:", dict(cats))
    print("来源分布:", dict(sources))
    print("filter:", ws.auto_filter.ref, "| freeze:", ws.freeze_panes)

    print("--- 分类页校验 ---")
    sub_total = 0
    for title, allowed in GROUPS.items():
        if title not in wb.sheetnames:
            issues.append((0, "缺分类页", title))
            continue
        s = wb[title]
        h = [c.value for c in s[1]]
        if h != EXPECTED_HEADERS:
            issues.append((0, "分类页表头不一致", title))
        ci = h.index("类别/部位") + 1 if h == EXPECTED_HEADERS else 6
        bad_cat = [r for r in range(2, s.max_row + 1) if s.cell(r, ci).value not in allowed]
        if bad_cat:
            issues.append((0, "分类页类别越界", (title, bad_cat[:5])))
        sub_total += s.max_row - 1
        print(f"  {title}: {s.max_row - 1} 条 | filter {s.auto_filter.ref} | freeze {s.freeze_panes}")
    if sub_total != len(ids):
        issues.append((0, "分类页合计与总表不符", (sub_total, len(ids))))
    print("分类页合计:", sub_total, "| 总表:", len(ids))

    ws1 = wb["说明"]
    text = " ".join(
        str(ws1.cell(r, c).value or "")
        for r in range(1, ws1.max_row + 1)
        for c in (1, 2)
    )
    missing_notes = [kw for kw in NOTE_KEYWORDS if kw not in text]
    print("说明页缺项:", missing_notes if missing_notes else "none")
    if missing_notes:
        issues.append((0, "说明页缺项", missing_notes))

    print("总条数:", len(ids))
    print("总列数:", len(headers))
    print("工作表数:", len(wb.sheetnames))
    print("issues:", issues if issues else "none")
    return 1 if issues else 0


if __name__ == "__main__":
    raise SystemExit(main())
