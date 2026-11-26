# gear-codex

把装备设定变成可检索、可复制出图的中文图鉴库。

一个干净的技能包：只包含通用化脚本、原创示例条目和字段规范，不含任何作品 IP 数据。输入结构化条目，输出可筛选的 Excel 图鉴与可直接复制的中文生图提示词。

## 安装

```bash
npx skills add incredibleboy/gear-codex --skill gear-codex
```

该命令来自 skills CLI（[vercel-labs/skills](https://github.com/vercel-labs/skills)，需 Node.js 22.20+）。官方文档说明：CLI 会在仓库根目录发现 `SKILL.md`，也支持 `skills/<name>/SKILL.md` 等目录；本包采用根目录 `SKILL.md`，符合规范，`--skill gear-codex` 对应 `SKILL.md` frontmatter 中的 `name`。可先运行 `npx skills add incredibleboy/gear-codex --list` 确认技能可被发现，再执行安装命令。

## 30 秒跑通

三条命令都不传路径参数，脚本自动定位到自身所在仓库（默认值均基于脚本所在目录的父目录）：

```bash
python scripts/check_data.py
python scripts/build.py
python scripts/verify.py
```

从其他目录执行时，用绝对路径传 `--data` / `--out` / `--file`，例如 `python <仓库路径>/scripts/build.py --data <仓库路径>/data --out <仓库路径>/gear-codex.xlsx`。

预期输出（摘要）：

```
examples.json: 24 条 | {'剑': 2, '刀': 2, ...}
合计 24 条
issues: 0
```

```
saved: <仓库目录>/gear-codex.xlsx | rows: 24 | cols: 20 | sources: 1
sheets: ['说明', '总表', '武器', '头部', '身体', '腿部', '靴子', '手部', '饰品']
```

```
sheets: ['说明', '总表', '武器', '头部', '身体', '腿部', '靴子', '手部', '饰品']
描述词字数范围: (89, 102)
分类页合计: 24 | 总表: 24
issues: none
```

三条命令均以退出码 0 结束即表示通过。依赖只有 Python 3.9+ 与 `openpyxl`（缺失时自动安装）。

## 检索条目

用 `scripts/search.py` 筛选总表，各条件可任意组合（同时满足），都不传时列出全部：

```bash
python scripts/search.py --keyword 剑 --tag 圣洁 --category 剑 --grade "D 原创设定" --rarity 传说
```

- `--keyword`：在名称、视觉锚点、通用描述词、备注中匹配，不区分大小写。
- `--tag` / `--category` / `--grade` / `--rarity`：分别按标签、类别、依据等级、稀有度精确筛选。
- `--file`：图鉴库路径，默认指向本仓库的 `gear-codex.xlsx`；从其他目录执行时传绝对路径。
- 每条输出一行：编号、名称、类别、依据等级、标签、描述词前 40 字；末尾给出命中数。

## 字段速览（19 列原始数据）

| # | 字段 | 说明 |
| --- | --- | --- |
| 1 | 编号 | 全局唯一，前缀须与类别对应 |
| 2 | 名称 | 中文名称 |
| 3 | 原名 | 可为空字符串 |
| 4 | 来源游戏 | 条目归属；示例填「原创示例」 |
| 5 | 梯队 | 自定义分组；示例填「示例」 |
| 6 | 类别/部位 | 16 类之一 |
| 7 | 稀有度 | 传说 / 史诗 / 精良 |
| 8 | 原游戏评级 | 无对应评级填「无」 |
| 9 | 视觉锚点 | 一句话指出最该画出的特征 |
| 10 | 通用描述词 | 纯视觉描述，70–105 字，无英文与画风词 |
| 11 | 立绘适配标签 | 1–3 个白名单标签，斜杠分隔 |
| 12 | 轮廓 | 结构化拆解：外形 |
| 13 | 材质 | 结构化拆解：用料 |
| 14 | 配色 | 结构化拆解：颜色 |
| 15 | 标识 | 结构化拆解：识别特征 |
| 16 | 适用角色风格 | 角色类型建议，供人工判断 |
| 17 | 参考来源 | A/B/C 档为 URL，D 档可填「作者原创」 |
| 18 | 备注 | 变体与依据标记 |
| 19 | 依据等级 | A 原文可查 / B 模型可见 / C 据名转写 / D 原创设定 |

构建时自动在描述词后插入第 20 列「AI 生图提示词」，原始数据文件不会被改写。

标签白名单与稀有度清单在 `config/taxonomy.json` 中维护，可按项目需要自行增删；字段写法、禁词表与编号对照见 `references/字段规范.md`。

## 目录

```
gear-codex/
├── SKILL.md
├── README.md
├── LICENSE
├── .gitignore
├── config/
│   └── taxonomy.json
├── scripts/
│   ├── check_data.py
│   ├── build.py
│   ├── verify.py
│   └── search.py
├── data/
│   └── examples.json
└── references/
    └── 字段规范.md
```

## 边界声明

- **不生成图片**：本包只产出结构化条目、Excel 图鉴与文字提示词，图片需由使用者或画师另行制作。
- **不保证任何游戏 IP 授权**：本包不含游戏素材，也不为任何作品的使用授权背书。使用者自行承担来源合规责任。
- **不替代画师判断**：标签与提示词只是筛选与沟通入口，最终造型取舍由创作者决定。
- **示例条目为原创**：`data/examples.json` 中的 24 条均为通用奇幻装备，覆盖 A/B/C/D 四档，由作者编写，不对应任何既有作品；A/B/C 档链接为占位地址，仅用于演示字段格式。

## 更新记录

**v0.1.1**

- 修复：条目只覆盖部分类别时，空分类页会让 `build.py` 中断（`ValueError: 1 must be greater than 2`）。原因是下拉校验的区间按「行数 + 1」计算，空表得到 `X2:X1` 这种非法区间。现改为空表不加下拉校验，9 个工作表照旧保留。只建武器、不建防具的库此前无法构建，属于最常见用法。
- 调整：`AI 生图提示词` 改为「单件物品设定图，主体居中，纯色背景，细节清晰，{描述词}」。「细节清晰」提到描述词之前，避免描述词自带句号时拼出「。，」。

## 许可证

MIT，详见 [LICENSE](LICENSE)。
