# md2docx

把 Markdown 转成**中文公文版式**的 Word 文档。写一次脚本，长期复用，不用每次让模型重新生成 python-docx 代码。

同时这也是一个 [DeepSeek Harness](https://github.com/deepseek-ai) 的 skill：放进 `~/.dsh/skills/` 就能在会话里直接调用。

![效果预览](docs/preview.png)

<sub>由 `examples/report.md` 转换而成，预览图为 PDF 渲染（非 WPS 截图），字形与实际输出略有差异。</sub>

## 输出效果

| 项 | 值 |
|---|---|
| 页面 | A4 21.0 × 29.7 cm |
| 页边距 | 上 3.80 / 下 3.60 / 左 2.70 / 右 2.50 cm |
| 正文 | 仿宋_GB2312 三号（16pt），固定行距 28 磅，首行缩进 2 字符，两端对齐 |
| 标题一 | 方正小标宋简体 二号（22pt），居中 |
| 标题二 | 黑体 三号，首行缩进 2 字符 |
| 标题三及以下 | 楷体_GB2312 三号加粗 |
| 表格 | 网格边框、表头灰底加粗居中、按内容自动分配列宽、五号字 |
| 列表 | `•` 与保留原序号，悬挂缩进 |
| 页脚 | 居中 `— 页码 —`（PAGE 域，非静态文本） |

版式基准 `assets/reference.docx` 派生自 WPS 中文版 `Normal.dotm`，只替换了内容类型以便 python-docx 打开，样式表、主题、页脚、字体表全部原样继承。

## 为什么值得单独做个脚本

同一篇 770 字带表格的报告，实测两种产出方式的模型 token 消耗：

| 方式 | 估算 token | 相对 |
|---|---|---|
| 直接写 python-docx 脚本 | ~850 | 1.53× |
| 写 Markdown + 一条转换命令 | ~570 | 1.00× |

文档形态影响很大：长篇纯文本只差约 1.1 倍，而**短条目、表格密集**的公文/纪要能差到 1.8~2.5 倍。更关键的是——固定脚本消除了「每次生成的样式都不一样」和「生成的脚本报错重试」两类成本。

## 安装

### 作为 DSH skill

```bash
git clone https://github.com/seaflynowing/md2docx.git ~/.dsh/skills/md2docx
```

只给单个项目用则放到 `<项目根>/.dsh/skills/md2docx/`（项目级优先级更高）。

依赖 Python 3 + [`python-docx`](https://github.com/python-openxml/python-docx)；DSH 自带运行时已包含，无需额外安装。

### 独立使用（不需要 DSH）

```bash
pip install python-docx
python scripts/md2docx.py 稿件.md -o 稿件.docx
```

## 用法

```bash
python scripts/md2docx.py 输入.md              # 输出同名 .docx
python scripts/md2docx.py 输入.md -o 输出.docx
python scripts/md2docx.py 输入.md --template 自定义.docx
```

成功后打印各类块的数量，便于确认没有漏块：

```
OK -> 稿件.docx  (17509 bytes)
  段落 2 / 标题 5 / 列表 8 / 表格 1 / 代码 0 / 引用 0
```

支持语法见 [examples/report.md](examples/report.md)：`#`~`######` 标题、段落（空行分段）、`-`/`1.` 列表、
`| a | b |` 管道表格、`>` 引用、` ``` ` 代码块、行内 `**粗体**` / `*斜体*` / `` `代码` ``。

## 换成本单位的模板

```bash
python scripts/build_reference.py "C:/Users/<你>/AppData/Roaming/kingsoft/office6/templates/wps/zh_CN/Normal.dotm"
```

脚本只替换 `[Content_Types].xml` 的主文档类型，保留样式表/主题/页脚，并打印版心与关键样式摘要。
不要直接把 `.dotm` 传给 `--template`（python-docx 会报 `not a Word file`）。

## 自定义版式

字体、字号、缩进、行距、表格总宽集中在 `scripts/md2docx.py` 顶部的 `CFG` 字典：

```python
CFG = {
    "body_font": "仿宋_GB2312", "body_size": 16,
    "h1_font": "方正小标宋简体", "h1_size": 22,
    "table_size": 10.5, "first_line_chars": 2, "table_total_cm": 15.8,
    ...
}
```

表格列宽按 `table_size` 自动缩放，改字号不必再动列宽逻辑。

## 已知限制

- 不支持：图片、脚注尾注、合并单元格、自动目录、公式、页眉内容、多栏
- 单元格内不支持换行；过长的列头会在单元格里自然折行
- 段落之间必须空行分隔，否则相邻行按软换行合并成一段
- 字体缺失时版心不变、字形会被替换，需在目标机安装 仿宋_GB2312 / 方正小标宋简体 / 楷体_GB2312 / 黑体

## License

MIT
