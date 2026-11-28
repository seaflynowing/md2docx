#!/usr/bin/env python3
"""把 Word / WPS 模板转成 md2docx 可用的样式基准 reference.docx。

python-docx 拒绝 .dotm/.dotx（content-type 是 template 类型），这里只替换
[Content_Types].xml 里的主文档类型，其余部件（styles.xml / theme / footer /
fontTable / settings）原样保留，于是版心、页码页脚、样式表全部继承。

用法:
    python build_reference.py "C:/.../Normal.dotm" -o ../assets/reference.docx
"""
from __future__ import annotations

import argparse
import shutil
import zipfile
from pathlib import Path

DOC_MAIN = "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"
TEMPLATE_TYPES = (
    "application/vnd.openxmlformats-officedocument.wordprocessingml.template.main+xml",
    "application/vnd.ms-word.template.macroEnabledTemplate.main+xml",
)


def build(src: Path, dst: Path) -> None:
    dst.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(src) as zin, zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as zout:
        names = zin.namelist()
        for item in zin.infolist():
            if item.filename == "word/vbaProject.bin":
                continue  # 宏二进制对样式无用，去掉以免触发安全提示
            data = zin.read(item.filename)
            if item.filename == "[Content_Types].xml":
                text = data.decode("utf-8")
                changed = False
                for old in TEMPLATE_TYPES:
                    if old in text:
                        text = text.replace(old, DOC_MAIN)
                        changed = True
                if not changed:
                    print("提示: 未发现 template 类型，按普通 docx 复制")
                data = text.encode("utf-8")
            zout.writestr(item, data)
    print(f"wrote {dst} ({dst.stat().st_size} bytes, {len(names)} parts)")


def summarize(path: Path) -> None:
    from docx import Document
    from docx.enum.style import WD_STYLE_TYPE
    from docx.oxml.ns import qn

    doc = Document(path)
    sec = doc.sections[0]
    print("\n版心: {:.1f}x{:.1f}cm  边距 上{:.2f} 下{:.2f} 左{:.2f} 右{:.2f}cm".format(
        sec.page_width.cm, sec.page_height.cm,
        sec.top_margin.cm, sec.bottom_margin.cm, sec.left_margin.cm, sec.right_margin.cm))
    print("页脚独立:", not sec.footer.is_linked_to_previous)

    for name in ["Normal", "Heading 1", "Heading 2", "Heading 3", "List Bullet", "Table Grid"]:
        try:
            st = doc.styles[name]
        except KeyError:
            print(f"  {name}: 缺失（脚本会手工补格式）")
            continue
        ea = None
        if st.element.rPr is not None:
            rfonts = st.element.rPr.find(qn("w:rFonts"))
            if rfonts is not None:
                ea = rfonts.get(qn("w:eastAsia"))
        print(f"  {name}: 中文={ea} 西文={st.font.name} 字号={st.font.size.pt if st.font.size else None}")

    paras = len([s for s in doc.styles if s.type == WD_STYLE_TYPE.PARAGRAPH])
    print(f"段落样式总数: {paras}")


def main(argv=None):
    ap = argparse.ArgumentParser(description="模板 -> md2docx 样式基准")
    ap.add_argument("template", help=".dotm / .dotx / .docx")
    ap.add_argument("-o", "--output", help="输出路径；默认写回 ../assets/reference.docx")
    args = ap.parse_args(argv)
    src = Path(args.template).expanduser()
    if not src.exists():
        raise SystemExit(f"模板不存在: {src}")
    if args.output:
        dst = Path(args.output).expanduser()   # 显式给出时相对当前工作目录
    else:
        dst = Path(__file__).resolve().parent.parent / "assets" / "reference.docx"
    build(src, dst)
    summarize(dst)


if __name__ == "__main__":
    main()
