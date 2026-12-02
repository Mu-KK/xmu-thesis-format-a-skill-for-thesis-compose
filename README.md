# 厦大本科毕业论文排版 Skill

把任意结构的中文 docx（学位论文 / 社会实践调研报告）一键重排成符合《厦门大学本科毕业论文（设计）规范(2016)》的交付稿：**纸张页边距、四级标题样式与大纲级别、正文与图表字号、三线表、引用上标与顺序编码制重编号、可更新的目录域、分节页码、奇偶页页眉**，并附带 28 项自动校验。

只读源文件，另存目标文件，不改内容、不编造缺失件。

```text
源.docx  ──build_paper.py──▶  目标.docx ──finalize_fields.py──▶ 目标.pdf
                                   │                                  │
                                   └──── verify_layout.py ◀───────────┘
                                          28 项全绿才交付
```

## 为什么不是「套个模板」

论文排版真正难的不是字号，是这三件事，本 skill 都做了处理：

1. **源文件的标题词汇不可靠**。同一份报告的「第一部分」可能用 `Heading 1`，也可能用 `Part Heading`；「一、」可能是一级也可能是二级。脚本先按**文字模式**判层级，再用「有编号的标题」给样式名投票，学出 `样式名 → 层级` 映射，最后处理没有编号的标题（如「方式一：…」）。因此同一套代码能吃下结构完全不同的两份草稿。
2. **手打目录几乎一定存在**，写法可能是「Tab + 01」也可能是「点线 + 页码」。整块丢弃并重建真正的 TOC 域，页码可随正文变化自动更新。
3. **引用重编号容易跳号**。表格里的引用会比正文先出现，摘要也排在正文之前——扫描范围漏一处，编号顺序就乱。脚本按「摘要 + 表题 + 表单元格 + 正文」的文档顺序计算首次出现，未被引用的文献追加到末尾并在日志里点名。

## 安装

把本仓库克隆到 pi 的 skills 目录，目录名即 skill 名：

```bash
git clone git@github.com:Mu-KK/xmu-thesis-format-a-skill-for-thesis-compose.git \
  ~/.pi/agent/skills/xmu-thesis-format
```

依赖：

- Python 3.10+，`python-docx`、`pymupdf`
- **Windows + Microsoft Word**（仅 `finalize_fields.py` 需要，用 COM 更新域并导出 PDF）

```bash
pip install python-docx pymupdf pywin32
```

## 用法

```bash
# 1 重排：只读源，写目标 docx，并生成 目标.docx.manifest.json（记录源文件哈希）
python scripts/build_paper.py 源.docx 目标.docx

# 2 用本机 Word 更新目录/页眉/页码域，并导出 PDF 供校验
python scripts/finalize_fields.py 目标.docx out.pdf

# 3 去掉 settings 里的 updateFields（避免用户打开时弹「是否更新域」）
python scripts/cleanup_settings.py 目标.docx

# 4 逐条校验 28 项，并用 manifest 证明源文件没被改
python scripts/verify_layout.py 目标.docx out.pdf --src 源.docx
```

第 4 步输出 `不通过项：无` 才算通过；任一项不过就回去改脚本，不要手改 docx。

### 开关

| 开关 | 默认 | 说明 |
|---|---|---|
| `--numbering auto` | ✅ | 标题内手打序号：同组连续则保留，不连续（只有 1. 没有 2.3.）则移除 |
| `--numbering strip` | | 一律去掉标题内手打序号 |
| `--numbering keep` | | 一律保留 |
| `--refs-order spec` | ✅ | 参考文献排到附录之前（规范顺序：正文→参考文献→附录） |
| `--refs-order source` | | 保持源文件原始顺序 |

```bash
python scripts/build_paper.py 源.docx 目标.docx --numbering strip --refs-order source
```

## 它具体落实了哪些规范

| 项 | 取值 |
|---|---|
| 纸张 / 边距 | A4；上 2.54cm、下 2.54cm、左 3.00cm、右 3.00cm |
| 章 / 节 / 三级 / 四级标题 | 小三 15pt / 四号 14pt / 小四 12pt / 小四 12pt，黑体加粗，大纲级别 1–4 |
| 正文 | 小四 12pt 宋体，1.5 倍行距，首行缩进 2 字 |
| 表题 / 表格 / 资料来源 | 五号 10.5pt 宋体加粗 / 五号宋体 / 小五 9pt |
| 三线表 | 上下 1 磅、表头下 0.75 磅、无竖线与内横线、表头跨页重复 |
| 引用 | 上标方括号；连续引用合并为 `[3 5]`；按首次出现顺序重编号 |
| 参考文献 | 另起页；`[序号]`+Tab+条目；悬挂缩进与序号后首字符对齐；五号宋体 |
| 目录 | 真正的 TOC 域（`\o "1-4" \h \z \u`），带超链接与点线；条目字体分四级 |
| 页码 | 封面无页码；前置部分罗马数字 I、II…；正文阿拉伯数字从 1 连续 |
| 页眉 | 奇数页 = 当前章名（`STYLEREF` 域）；偶数页 = 论文题目；小五宋体 |

完整指标见 [`references/规范排版清单.md`](references/规范排版清单.md)；
原始规范 PDF 见 [`references/厦门大学本科毕业论文（设计）规范(2016).pdf`](references/厦门大学本科毕业论文（设计）规范(2016).pdf)。

## 校验（28 项）

`verify_layout.py` 逐项实测并输出 Markdown 表：

纸张 / 上下边距 / 左右边距 / 正文 / 章·节·三级·四级标题 / 各类标题字号 / 表题 / 表格内容 / 资料来源 / 参考文献表 / 悬挂缩进 / 页眉 / 页码 / 目录条目字体 / **标题颜色** / **标题斜体** / **标题编号方式** / 引用上标与排序 / 参考文献表 / 三线表 / 目录域 / 页眉内容 / 页码编码 / 章另起页 / 源文件未改动

后三项（颜色/斜体/编号）是踩坑后加进来的：python-docx 默认模板的 `Heading 1–4` 自带蓝色主题色，`Heading 4` 还带斜体；只改字号是清不掉的。

## 目录结构

```text
├── SKILL.md                             # agent 触发规则与四步流程
├── README.md
├── references/
│   ├── 厦门大学本科毕业论文（设计）规范(2016).pdf
│   ├── 规范排版清单.md                   # 抽成可落代码的硬指标表
│   └── 常见坑与根因.md                   # 10 个坑：现象→根因→定位→修法
└── scripts/
    ├── build_paper.py
    ├── finalize_fields.py
    ├── cleanup_settings.py
    └── verify_layout.py
```

## 已知坑（摘要）

| 现象 | 根因一句话 |
|---|---|
| 标题是蓝色、四级还斜体 | 默认模板 `Heading 1–4` 带 `themeColor="accent1"`、`Heading 4` 带 `<w:i/>` |
| 参考文献悬挂缩进失效 | `w:ind` 里同时写了 `firstLine` 和 `hanging`，两者互斥 |
| 页眉整体错位一节 | `add_section` 克隆了 `headerReference`，新引用只是追加，Word 取第一个 |
| Word 2013 凭空多一页 | 奇偶页页眉 + 某节 `pgNumType@start` 的组合会多插页 |
| 引用编号跳号 | 只扫了正文，漏了摘要和表单元格 |
| 手打目录变正文 | 正文锚点落在目录行上；且目录可能是「Tab+页码」而非点线 |
| 问卷题被当标题 | `^\d+[.、]` 太宽，需加长度/冒号/选项/句末标点四重排除 |
| 校验报缺号 | Word 把 `[10]` 拆成 `[10` + `]` 两个 run，逐 run 匹配会漏 |

逐条的现象、根因、定位命令与修法见 [`references/常见坑与根因.md`](references/常见坑与根因.md)。

## 边界

- **不编造内容**：英文摘要、英文目录、致谢、诚信承诺书、封面英文标题——源文件没有就留缺口，脚本不会替你写。
- **不改源文件**：所有写操作指向目标路径，`verify_layout.py` 用 manifest 哈希证明这一点。
- `finalize_fields.py` 依赖 Windows + Word，在 macOS/Linux 上只能跑前三步，目录域会保留占位符，需在 Word 里 `Ctrl+A` → `F9` 手动更新。
- 规范里「参考文献必须是正文引用到的文献」——脚本会把未被引用的文献追加到末尾并在构建日志打印，是否保留由你决定。

## License

脚本与文档采用 MIT License。

`references/厦门大学本科毕业论文（设计）规范(2016).pdf` 的著作权属厦门大学，仅作为排版依据随仓库附带；如需在再分发中移除，删除该文件即可，其余内容仍可独立使用。