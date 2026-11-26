"""通用装备条目预检：在构建表格前拦截不合格 JSON 条目。

用法：
    python scripts/check_data.py --data data

以 0 退出表示全部通过，非 0 表示存在 issues。本脚本不修改任何文件。
"""
import argparse
import json
import re
from collections import Counter
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
DEFAULT_DATA = ROOT / "data"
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
REQUIRED = [
    "编号", "名称", "原名", "来源游戏", "梯队", "类别/部位", "稀有度", "原游戏评级",
    "视觉锚点", "通用描述词", "立绘适配标签", "轮廓", "材质", "配色", "标识",
    "适用角色风格", "参考来源", "备注", "依据等级",
]
ALLOWED_RARITIES = tuple(_TAXONOMY["rarities"])
ALLOWED_GRADES = {"A 原文可查", "B 模型可见", "C 据名转写", "D 原创设定"}

M_MODEL = "【依据层级：名称＋模型，来源页未逐件描述】"
M_REWRITE = "【依据层级：原文给出能力/来历，形制与配色为据资料转写，非逐件设定】"
M_ORIGINAL = "【依据层级：原创设定，形制与配色由作者设计】"


def grade_from_note(note):
    """备注中的统一标记决定依据等级，避免等级与备注脱节。"""
    if M_MODEL in note:
        return "B 模型可见"
    if M_REWRITE in note:
        return "C 据名转写"
    if M_ORIGINAL in note:
        return "D 原创设定"
    return "A 原文可查"


def check_record(rec, filename, idx):
    issues = []
    tag = f"{filename}#{idx}"
    missing = [k for k in REQUIRED if k not in rec or (not str(rec[k] or "").strip() and k != "原名")]
    if missing:
        issues.append((tag, "缺字段", missing))

    rid = str(rec.get("编号", ""))
    cat = rec.get("类别/部位")
    desc = str(rec.get("通用描述词", ""))
    source = str(rec.get("参考来源", ""))
    grade = rec.get("依据等级")

    if not 70 <= len(desc) <= 105:
        issues.append((tag, "描述词字数越界", len(desc)))
    if re.search(r"[A-Za-z]", desc):
        issues.append((tag, "描述词含英文", ""))
    for word in STYLE_WORDS:
        if word in desc:
            issues.append((tag, "描述词含画风词", word))

    tags = [t.strip() for t in str(rec.get("立绘适配标签", "")).split("/")]
    if not 1 <= len(tags) <= 3:
        issues.append((tag, "标签数量异常", len(tags)))
    for t in tags:
        if t not in ALLOWED_TAGS:
            issues.append((tag, "标签不在清单内", t))

    if cat not in ALLOWED_CATS:
        issues.append((tag, "类别越界", cat))
    if rec.get("稀有度") not in ALLOWED_RARITIES:
        issues.append((tag, "稀有度越界", rec.get("稀有度")))

    # A/B/C 必须有可追溯的 URL；D 为作者原创，允许「作者原创」等非 URL 值。
    if grade == "D 原创设定":
        if not source.strip():
            issues.append((tag, "原创档参考来源为空", source))
    elif not source.startswith(("http://", "https://")):
        issues.append((tag, "来源不是URL", source))

    if grade not in ALLOWED_GRADES:
        issues.append((tag, "依据等级越界", grade))
    else:
        expect = grade_from_note(str(rec.get("备注", "")))
        if grade != expect:
            issues.append((tag, "依据等级与备注标记不符", f"{grade} / 应为 {expect}"))

    matched = [p for p in PREFIX_TO_CAT if rid.startswith(p)]
    if not matched:
        issues.append((tag, "编号前缀未识别", rid))
    elif PREFIX_TO_CAT[max(matched, key=len)] != cat:
        issues.append((tag, "编号前缀与类别不符", f"{rid}/{cat}"))
    return issues


def main():
    ap = argparse.ArgumentParser(description="预检装备条目 JSON")
    ap.add_argument("--data", type=Path, default=DEFAULT_DATA, help="条目 JSON 所在目录")
    args = ap.parse_args()
    data_dir = args.data.resolve()
    if not data_dir.is_dir():
        print(f"数据目录不存在：{data_dir}")
        return 2

    all_ids = Counter()
    total = 0
    issues = []
    files = sorted(data_dir.glob("*.json"))
    if not files:
        print(f"数据目录中没有 JSON：{data_dir}")
        return 2

    for path in files:
        try:
            records = json.loads(path.read_text(encoding="utf-8"))
        except Exception as exc:
            issues.append((path.name, "JSON解析失败", str(exc)))
            continue
        if not isinstance(records, list):
            issues.append((path.name, "非数组", ""))
            continue
        cats = Counter()
        for idx, rec in enumerate(records, start=1):
            total += 1
            if not isinstance(rec, dict):
                issues.append((f"{path.name}#{idx}", "元素非对象", ""))
                continue
            issues.extend(check_record(rec, path.name, idx))
            all_ids[rec.get("编号")] += 1
            cats[rec.get("类别/部位")] += 1
        print(f"{path.name}: {len(records)} 条 | {dict(cats)}")

    for rid, n in all_ids.items():
        if n > 1:
            issues.append(("全局", "编号重复", f"{rid} x{n}"))

    print(f"\n合计 {total} 条")
    print("issues:", len(issues))
    for item in issues[:80]:
        print("  ", item)
    if len(issues) > 80:
        print(f"   ...另有 {len(issues) - 80} 条")
    return 1 if issues else 0


if __name__ == "__main__":
    raise SystemExit(main())
