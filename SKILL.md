---
name: gear-codex
description: 把装备设定整理成可检索、可复制出图的中文图鉴库。用于建装备库、建武器装备图鉴、装备设定库、立绘装备参考、挑武器、生成装备提示词、装备描述词、装备图鉴 Excel、装备数据校验、原创奇幻装备整理等场景；当用户要求把武器或防具设定写成结构化条目、批量生成可复制的生图提示词、或校验并构建装备图鉴工作簿时使用。
---

# Gear Codex · 装备图鉴库

## Goal

产出三样可验证的东西：

1. `data/*.json`：符合 19 列字段规范的装备条目；
2. `gear-codex.xlsx`：含「说明 / 总表 / 武器 / 头部 / 身体 / 腿部 / 靴子 / 手部 / 饰品」共 9 个工作表，总表 20 列（19 原始列 + 1 列 AI 生图提示词）；
3. 校验结论：`check_data.py` 与 `verify.py` 均输出 `issues: 0` 并以退出码 0 结束。

本技能**只产出结构化条目与提示词**。不生成图片、不提供任何游戏素材、不替代画师判断。

## Inputs

**必填**

- 装备条目来源：用户提供的设定文字，或按 `references/字段规范.md` 新写的原创条目。
- 每条必须具备 19 列中的全部字段（`原名` 可为空字符串）。

**可选**

- `--data`：条目 JSON 目录，默认 `data/`。
- `--out`：输出 xlsx 路径，默认 `gear-codex.xlsx`。
- `--file`：待校验 xlsx 路径，默认 `gear-codex.xlsx`。

## Constraints

**不做**

- 不生成图片、不下载图片、不引用任何作品的官方素材。
- 不写入任何作品名、角色名、专有名词到示例条目（示例覆盖 A/B/C/D 四档，均为原创通用奇幻装备）。
- 不使用绝对本机路径；所有路径通过命令行参数传入。
- 不保留任何链接检测或图片白名单类私有增强列，也不依赖额外的附属数据文件。

**质量门槛**

- 描述词 70–105 字（原创示例建议 74–105 字），纯视觉、无英文、无画风词。
- 描述顺序固定：整体形制 → 局部结构 → 材质 → 配色 → 标识。
- 编号前缀与类别一致，全局编号唯一。
- 标签 1–3 个且取自 `config/taxonomy.json` 的标签清单；稀有度取该配置中的清单。
- 依据等级取 A / B / C / D 四档，且必须与备注中的统一标记一致。
- A / B / C 档参考来源必须是 URL；D 原创设定档可填「作者原创」。

## Steps

1. **读规范**：先读 `references/字段规范.md`，并读 `config/taxonomy.json` 确认标签清单与稀有度清单，同时确认字段、描述词写法、编号前缀、依据等级。
2. **写 JSON**：在 `data/` 下写条目数组，每条包含 19 个字段；示例覆盖 A/B/C/D 四档，写法见 `data/examples.json`。新写原创条目依据等级填 `D 原创设定`，备注包含 `作者原创设计，无游戏来源。` 与 `【依据层级：原创设定，形制与配色由作者设计】`。
3. **预检**：`python scripts/check_data.py --data data`。若有 issues，按输出的 `文件名#序号` 定位条目修正后重跑。
4. **构建**：`python scripts/build.py --data data --out gear-codex.xlsx`。生成 9 个工作表与派生提示词列。
5. **读回校验**：`python scripts/verify.py --file gear-codex.xlsx`。确认 `issues: none`、条数与列数正确。

## 检索条目

`scripts/search.py` 读取总表按条件筛选，各条件为「与」关系，都不传时列出全部：

```bash
python scripts/search.py --keyword 剑 --tag 圣洁 --category 剑 --grade "D 原创设定" --rarity 传说
```

- `--keyword`：在名称、视觉锚点、通用描述词、备注中匹配，不区分大小写。
- `--tag` / `--category` / `--grade` / `--rarity`：按单个标签、类别、依据等级、稀有度精确匹配。
- `--file`：默认本仓库的 `gear-codex.xlsx`，支持从任意目录传绝对路径。
- 每条输出一行（编号、名称、类别、依据等级、标签、描述词前 40 字），末尾给出命中数。

## Verification Checklist

- [ ] 已读 `references/字段规范.md`
- [ ] 条目为 19 列完整字段，`原名` 允许空字符串
- [ ] `python scripts/check_data.py --data data` → `issues: 0`，退出码 0
- [ ] `python scripts/build.py --data data --out gear-codex.xlsx` 输出 `saved:` 且列出 9 个工作表
- [ ] `python scripts/verify.py --file gear-codex.xlsx` → `issues: none`，退出码 0
- [ ] 总表条数与 JSON 条目数一致，列数为 20，工作表数为 9
- [ ] 描述词无英文、无画风词、字数达标
- [ ] 未在条目中写入任何作品名、角色名或专有名词
- [ ] 未生成图片，未引入任何游戏素材

## 出错看哪里

| 现象 | 处理位置 |
| --- | --- |
| `缺字段` / `元素非对象` / `JSON解析失败` | `data/*.json`，按报错文件名与序号定位 |
| `描述词字数越界` / `含英文` / `含画风词` | 该条 `通用描述词`，对照 `references/字段规范.md` |
| `编号前缀与类别不符` / `编号重复` | 该条 `编号` 与 `类别/部位` |
| `依据等级与备注标记不符` | 该条 `依据等级` 与 `备注` 中的统一标记 |
| `来源不是URL` | A / B / C 档的 `参考来源`；原创条目改用 D 档 |
| `分类页合计与总表不符` / `缺分类页` | 重新执行 `build.py`，不要手改 xlsx |
| `说明页缺项` | `scripts/build.py` 的 `build_notes()`，勿删说明页键名 |
