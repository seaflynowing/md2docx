---
name: md2docx
description: 把 Markdown 转成中文公文版式 Word（继承 WPS Normal.dotm 的 A4 版心、仿宋_GB2312 三号正文、固定行距 28 磅、页脚"— 页码 —"）。需要交付 .docx 时先写 md 再转，避免每次现写 python-docx 脚本。
whenToUse: 用户要 Word 文档成稿（公文、报告、纪要、方案、总结），或已有 .md 要转 .docx 且要求版式统一；也用于批量出稿。
---

# md2docx：Markdown → 中文公文 Word

## 工作流

1. 把内容写成 `.md`（一次 `write` 调用，这是唯一的创作成本）。
2. 调本脚本转成 `.docx`（一条命令，不再产出代码）。
3. 需要核版面时用 `office_render` 抽查第一页；不需要就直接交付。

## 命令

脚本路径相对本 skill 目录（`skill` 工具会报告 base directory）：

```bash
# 解释器路径由 load_workspace_dependencies 给出，不要硬编码用户名
PY="<load_workspace_dependencies 返回的 python>"
"$PY" "<skill_dir>/scripts/md2docx.py" 稿件.md -o 稿件.docx
```

- 省略 `-o` 时输出同名 `.docx`。
- `--template 其他.docx` 换样式基准（见下）。
- 成功时打印 `段落/标题/列表/表格/代码/引用` 计数，用于核对是否漏块。

## 支持的 Markdown

`#`~`######` 标题、段落（**空行分段**，连续行按软换行合并）、`-`/`*`/`+` 无序列表、
`1.` 有序列表（保留原序号）、`| a | b |` 管道表格（含 `---` 分隔行）、`>` 引用、
` ``` ` 代码块、行内 `**粗体**`、`*斜体*`、`` `代码` ``。

本模板只有 Normal / Heading 1 / Heading 2 三个段落样式，**没有** List Bullet /
Table Grid / Heading 3 / Title，脚本已对列表、表格、三级以下标题手工补格式，
换模板后依然可用。

## 版式参数

字体、字号、缩进、行距、表格总宽都集中在 `scripts/md2docx.py` 顶部的 `CFG` 字典，
需要另一种版式只改常量，不要改逻辑：

| 键 | 默认 | 含义 |
|---|---|---|
| `body_font` / `body_size` | 仿宋_GB2312 / 16 | 正文三号 |
| `h1_font` / `h1_size` | 方正小标宋简体 / 22 | 标题一二号居中 |
| `h2_font` / `h2_size` | 黑体 / 16 | 标题二 |
| `h3_font` / `h3_size` | 楷体_GB2312 / 16 | 三级以下标题（加粗） |
| `table_size` | 10.5 | 表格五号（列宽按此字号自动缩放） |
| `first_line_chars` | 2 | 正文首行缩进字符数 |
| `table_total_cm` | 15.8 | 版心宽，`21.0-2.70-2.50` |

## 换模板

默认 `assets/reference.docx` 由 WPS `Normal.dotm` 转出（A4，上 3.80 / 下 3.60 /
左 2.70 / 右 2.50 cm，页脚自带页码域）。换成本单位的正式模板：

```bash
"$PY" "<skill_dir>/scripts/build_reference.py" "C:/path/Normal.dotm" -o "<skill_dir>/assets/reference.docx"
```

脚本只改 content-type 让 python-docx 能打开，样式表、主题、页脚、字体表全部继承，
并打印版心与关键样式摘要供核对。不要直接 `--template` 指向 `.dotm`（会报 not a Word file）。

## 安装到其他设备

本 skill 是纯文件资产：无编译、无网络、无注册表依赖，整个目录拷过去即可。

1. 解压到目标机 `~/.dsh/skills/md2docx/`（用户级，所有工作区可用）；
   只给单个项目用就放 `<项目根>/.dsh/skills/md2docx/`（项目级优先级更高）。
2. 依赖 Python 3 + python-docx，DSH 自带运行时已包含，**不需要 pip 安装**。
   SKILL.md 里出现的 python 绝对路径只是本机示例，实际以
   `load_workspace_dependencies` 返回的为准。
3. 字体：`reference.docx` 里写的是 仿宋_GB2312 / 方正小标宋简体 / 楷体_GB2312 / 黑体。
   目标机缺字体时版心（字号、行距、页边距）不变，只是字形被替换成回退字体；
   要么装字体，要么用 `build_reference.py` 换成本机模板。
4. 自检：随便转一篇 md，输出打印出「段落/标题/列表/表格」计数即正常。

脚本用 `__file__` 定位 `assets/`，因此装在任意目录都能运行；
`-o`、`--template`、`build_reference.py -o` 的相对路径均相对**当前工作目录**。

## 已知限制

- 不支持：图片、脚注尾注、合并单元格、自动目录、公式、页眉内容、多栏。
- 表格单元格内不支持换行；过长的列头会在单元格里自然折行。
- 字体缺失时（如方正小标宋简体）由 WPS/Word 自行替换，版心不变但字形会变。
- 段落之间必须空行分隔；否则相邻行会按软换行合并成一段。

## 成本

实测同一篇 770 字带表格报告：直写 python-docx 脚本约 850 token，写 md 约 555 token，
转换命令再约 15 token。文档形态越偏"短条目/表格多"，md 省得越多（1.5~2.5 倍）；
长篇纯文本差距缩小到约 1.1 倍。**单篇一次性交付**时不必强行走 md，直接写 docx 也合理。
