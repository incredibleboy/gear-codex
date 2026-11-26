"""通用装备图鉴库构建器：读取 data/*.json，生成 Excel 工作簿。

用法：
    python scripts/build.py --data data --out gear-codex.xlsx

本文件不硬编码任何条目，也不包含任何项目专属数据源。
"""
import argparse
import json
from pathlib import Path

try:
    import openpyxl
except ImportError:
    import subprocess
    import sys
    subprocess.check_call([sys.executable, "-m", "pip", "install", "--quiet", "openpyxl>=3.1.0"])
    import openpyxl

from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.utils import get_column_letter

ROOT = Path(__file__).resolve().parent.parent
DEFAULT_DATA = ROOT / "data"
DEFAULT_OUT = ROOT / "gear-codex.xlsx"
TAXONOMY_PATH = ROOT / "config" / "taxonomy.json"


def load_taxonomy():
    """读取 config/taxonomy.json；缺失或格式错误时打印明确错误并以非 0 退出。"""
    try:
        with TAXONOMY_PATH.open(encoding="utf-8") as fh:
            obj = json.load(fh)
    except FileNotFoundError:
        raise SystemExit(f"配置文件缺失：{TAXONOMY_PATH}")
    except (OSError, json.JSONDecodeError) as exc:
        raise SystemExit(f"配置文件读取或解析失败：{TAXONOMY_PATH}：{exc}")
    groups = obj.get("tag_groups") if isinstance(obj, dict) else None
    rarities = obj.get("rarities") if isinstance(obj, dict) else None
    if (not isinstance(groups, dict) or not groups
            or any(not isinstance(v, list) or not v for v in groups.values())
            or not isinstance(rarities, list) or not rarities):
        raise SystemExit(f"配置文件格式错误：{TAXONOMY_PATH}："
                         "tag_groups 需为非空分组且各组为非空字符串数组；rarities 需为非空字符串数组")
    return obj


_TAXONOMY = load_taxonomy()


def xl_color(css_hex: str) -> str:
    value = css_hex.removeprefix("#").upper()
    if len(value) != 6:
        raise ValueError(f"Expected #RRGGBB, got: {css_hex}")
    return "FF" + value


XL_HEADER_BG = xl_color("#F2F2F2")
XL_HEADER_FG = xl_color("#1A1A1A")
XL_ACCENT_BG = xl_color("#E0E0E0")
XL_BORDER = xl_color("#BFBFBF")
XL_TITLE_FG = xl_color("#2F5597")
XL_BODY_FG = xl_color("#1A1A1A")

THIN = Side(style="thin", color=XL_BORDER)
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)

HEADERS = [
    "编号", "名称", "原名", "来源游戏", "梯队", "类别/部位", "稀有度", "原游戏评级",
    "视觉锚点", "通用描述词", "立绘适配标签", "轮廓", "材质", "配色", "标识",
    "适用角色风格", "参考来源", "备注", "依据等级",
]

# 唯一派生列插在「通用描述词」之后，原始数据 19 列保持不变。
DERIVED_HEADERS = ["AI 生图提示词"]
SHEET_HEADERS = HEADERS[:10] + DERIVED_HEADERS + HEADERS[10:]
PROMPT_TEMPLATE = "单件物品设定图，主体居中，纯色背景，细节清晰，{描述词}"

CATEGORY_LIST = "刀,剑,斧,匕首,弓箭,法杖,棍棒,法器,枪炮,其他,头部,身体,腿部,靴子,手部,饰品"
GRADE_LIST = "A 原文可查,B 模型可见,C 据名转写,D 原创设定"
RARITY_LIST = ",".join(_TAXONOMY["rarities"])

# 7 个分类工作表：武器类合并为「武器」页，装备按部位各一页。
SHEET_GROUPS = [
    ("武器", {"刀", "剑", "斧", "匕首", "弓箭", "法杖", "棍棒", "法器", "枪炮", "其他"}),
    ("头部", {"头部"}),
    ("身体", {"身体"}),
    ("腿部", {"腿部"}),
    ("靴子", {"靴子"}),
    ("手部", {"手部"}),
    ("饰品", {"饰品"}),
]

TAGS = [
    f"{name}（{len(items)}）：{'、'.join(items)}"
    for name, items in _TAXONOMY["tag_groups"].items()
] + [
    "每条打 1 至 3 个标签，多个标签之间用斜杠分隔。",
    "标签清单见 config/taxonomy.json，可按项目需要自行增删。",
]


def load_rows(data_dir):
    """按文件名顺序合并 data/*.json，保持文件内条目顺序。"""
    files = sorted(Path(data_dir).resolve().glob("*.json"))
    if not files:
        raise SystemExit(f"数据目录为空：{data_dir}")
    rows = []
    seen_ids = set()
    for path in files:
        try:
            records = json.loads(path.read_text(encoding="utf-8"))
        except Exception as exc:
            raise SystemExit(f"数据文件解析失败：{path.name}：{exc}")
        if not isinstance(records, list):
            raise SystemExit(f"数据文件必须是数组：{path.name}")
        for idx, rec in enumerate(records, start=1):
            missing = [h for h in HEADERS if h not in rec]
            if missing:
                raise SystemExit(f"{path.name} 第 {idx} 条缺字段：{missing}")
            rid = rec["编号"]
            if rid in seen_ids:
                raise SystemExit(f"编号重复：{rid}（{path.name} 第 {idx} 条）")
            seen_ids.add(rid)
            rows.append([rec[h] for h in HEADERS])
    return rows, [p.name for p in files]


def enrich_rows(rows):
    """不改动原始数据，仅为每行派生「AI 生图提示词」一列。"""
    desc_idx = HEADERS.index("通用描述词")
    enriched = []
    for row in rows:
        prompt = PROMPT_TEMPLATE.format(描述词=row[desc_idx])
        enriched.append(row[:10] + [prompt] + row[10:])
    return enriched


def write_sheet(wb, title, rows):
    """写一个带表头、筛选、冻结与下拉的数据页。"""
    ws = wb.create_sheet(title)
    center_cols = {1, 5, 6, 7, SHEET_HEADERS.index("依据等级") + 1}
    for col, name in enumerate(SHEET_HEADERS, start=1):
        c = ws.cell(1, col, name)
        c.font = Font(bold=True, color=XL_HEADER_FG)
        c.fill = PatternFill("solid", fgColor=XL_HEADER_BG)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = BORDER

    for r, row in enumerate(rows, start=2):
        for col, val in enumerate(row, start=1):
            c = ws.cell(r, col, val)
            c.font = Font(color=XL_BODY_FG)
            c.alignment = Alignment(vertical="top", wrap_text=True,
                                    horizontal="center" if col in center_cols else "left")
            c.border = BORDER

    widths = [16, 20, 30, 18, 24, 13, 10, 28, 38, 66, 80, 16, 26, 24, 24, 30, 22, 28, 36, 16]
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(SHEET_HEADERS))}{1 + len(rows)}"
    ws.row_dimensions[1].height = 30
    ws.sheet_view.showGridLines = False

    if rows:
        for header, options in (("稀有度", RARITY_LIST), ("类别/部位", CATEGORY_LIST), ("依据等级", GRADE_LIST)):
            col = get_column_letter(SHEET_HEADERS.index(header) + 1)
            dv = DataValidation(type="list", formula1=f'"{options}"', allow_blank=False)
            ws.add_data_validation(dv)
            dv.add(f"{col}2:{col}{1 + len(rows)}")
    return ws


def build_notes(total, source_files):
    return [
        ("建库目的", "把装备设定整理成可检索、可复制出图的中文图鉴库。收录标准是能转化为画面元素：轮廓清楚、辨识度高、造型好看。"),
        ("收录范围", "来源游戏与梯队列由使用者按自己的项目填写，本包示例统一填「原创示例」与「示例」，不代表任何既有作品。"),
        ("排除规则", "不收录无法转化为画面元素的纯文字设定。"),
        ("法器收录", "法器类允许收录。晶球、法环、乐器等非常规兵器，只要造型辨识度高，都可归入「法器」子类。"),
        ("稀有度口径", "只收传说、史诗、精良三档；普通不收。原项目评级原文保留在「原游戏评级」列，无对应评级填「无」。"),
        ("通用描述词", "描述词是不含任何画风词的纯视觉描述，可直接复制进任意画风的生图提示词。顺序：整体形制 → 局部结构 → 材质 → 配色 → 标识。"),
        ("AI 生图提示词", "派生列由描述词在构建时自动拼接生成，复制即用；不写入原始数据文件，描述词改动后重新构建即可同步。"),
        ("视觉锚点", "用一句话说清最该画出来的那个特征，用于快速浏览筛选。"),
        ("外观四项", "轮廓 / 材质 / 配色 / 标识，是描述词的结构化拆解，便于按单一维度检索。"),
        ("适用角色风格", "写角色类型建议，与标签配合：标签用于机器筛选，本列用于人工判断。"),
        ("参考来源", "填写可追溯的来源链接；原创设定档可填「作者原创」。图片版权归原权利人，库内仅作内部对照，成品不得直接描摹。"),
        ("去重规则", "同名不同来源算两条；同一套装备的强化版本合并为一条，变体写入「备注」列。"),
        ("资料整理方式", "有结构化资料的来源优先取数；无结构化资料时按公开资料人工整理，外观特征据配图与文字描述提炼。查不到外观依据的条目不入库，不凭空编造；作者原创条目按原创设定档标注。"),
        ("依据等级", "A 原文可查：来源有逐件外观描述；B 模型可见：形制来自可见模型，可核对但不当作官方设定；C 据名转写：原文给能力或来历，形制配色为推断；D 原创设定：作者原创设计，无作品来源。按此列筛选即可区分。"),
        ("编号体系", "武器 W-（剑/刀/斧/匕首/弓箭/法杖/棍棒/法器/枪炮/其他）；头部 A-HEAD-；身体 A-BODY-；腿部 A-LEGS-；靴子 A-BOOTS-；手部 A-HANDS-；饰品 AC-。编号一经分配不复用。"),
        ("数据文件", "条目数据按需要拆分为 data/*.json，本工作簿由 scripts/build.py 统一生成。不要直接改表格，下次构建会覆盖。当前数据文件：" + "、".join(source_files)),
        ("当前规模", f"共 {total} 条。"),
    ]


def main():
    ap = argparse.ArgumentParser(description="构建装备图鉴库 Excel")
    ap.add_argument("--data", type=Path, default=DEFAULT_DATA, help="条目 JSON 所在目录")
    ap.add_argument("--out", type=Path, default=DEFAULT_OUT, help="输出 xlsx 路径")
    args = ap.parse_args()

    rows, source_files = load_rows(args.data)
    rows = enrich_rows(rows)
    wb = openpyxl.Workbook()
    wb.properties.title = "装备图鉴库"

    # ---------- 说明页 ----------
    ws = wb.active
    ws.title = "说明"
    ws["A1"] = f"装备图鉴库 · 使用说明（共 {len(rows)} 条）"
    ws["A1"].font = Font(bold=True, size=14, color=XL_TITLE_FG)
    ws.merge_cells("A1:B1")
    ws.row_dimensions[1].height = 26

    notes = build_notes(len(rows), source_files)
    for i, (k, v) in enumerate(notes, start=3):
        ws.cell(i, 1, k).font = Font(bold=True, color=XL_BODY_FG)
        ws.cell(i, 1).fill = PatternFill("solid", fgColor=XL_ACCENT_BG)
        ws.cell(i, 1).alignment = Alignment(vertical="top", wrap_text=True)
        ws.cell(i, 2, v).alignment = Alignment(vertical="top", wrap_text=True)
        ws.cell(i, 1).border = BORDER
        ws.cell(i, 2).border = BORDER

    tag_start = 3 + len(notes) + 1
    ws.cell(tag_start, 1, "风格标签体系").font = Font(bold=True, size=12, color=XL_TITLE_FG)
    for j, t in enumerate(TAGS, start=tag_start + 1):
        ws.cell(j, 1, t).alignment = Alignment(vertical="top", wrap_text=True)
        ws.merge_cells(start_row=j, start_column=1, end_row=j, end_column=2)

    ws.column_dimensions["A"].width = 20
    ws.column_dimensions["B"].width = 110
    ws.sheet_view.showGridLines = False

    # ---------- 总表 ----------
    write_sheet(wb, "总表", rows)

    # ---------- 7 个分类页 ----------
    cat_idx = HEADERS.index("类别/部位")
    for title, cats in SHEET_GROUPS:
        sub = [row for row in rows if row[cat_idx] in cats]
        write_sheet(wb, title, sub)

    out = args.out.resolve()
    out.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out)
    print(f"saved: {out} | rows: {len(rows)} | cols: {len(SHEET_HEADERS)} | sources: {len(source_files)}")
    print("sheets:", [s.title for s in wb.worksheets])


if __name__ == "__main__":
    main()
