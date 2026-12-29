"""以配套单位样式新建可编辑 Word 文档。输入为逐段标记稿，见 references/format.md。"""

import argparse
from io import BytesIO
from pathlib import Path
import re
import sys

try:
    from docx import Document
    from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT, WD_ROW_HEIGHT_RULE
    from docx.enum.text import WD_ALIGN_PARAGRAPH as Align
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.shared import Cm, Pt, RGBColor
except ImportError:
    sys.exit("生成 Word 需要 python-docx，请先安装 requirements.txt 中的依赖。")


BODY = "仿宋_GB2312"
TITLE = "方正小标宋_GBK"
ROLES = {"称谓", "附件", "落款", "日期", "副题"}
MANUAL_NUMBER = re.compile(r"^(?:[一二三四五六七八九十百零]+、|[（(][一二三四五六七八九十百零0-9]+[）)]|\d+[、．]|\d+\.(?!\d))")


def cn(n):
    if not 1 <= n <= 99:
        raise ValueError("中文标题层次只支持每组 1 至 99 项，请复核文稿结构。")
    digits = "零一二三四五六七八九"
    tens, units = divmod(n, 10)
    return (digits[tens] if tens > 1 else "") + ("十" if tens else "") + (digits[units] if units else "")


def clean(value):
    # 保留外文、数字与单位之间有意义的分隔，清除排版残留。
    value = re.sub(r"[ \t\u00a0\u3000]+", " ", value.strip())
    return re.sub(r"(?<=[\u3400-\u9fff，。；：、！？）]) (?=[\u3400-\u9fff，。；：、！？（])", "", value)


def parse(text):
    """返回 (类型, 内容) 的序列。先核结构，确定全文最大深度后再编号。"""
    lines = text.splitlines()
    data = []
    level = 0
    i = 0
    while i < len(lines):
        raw = lines[i].strip()
        i += 1
        if not raw:
            continue
        head = re.fullmatch(r"(#{1,4})\s+(.+)", raw)
        if head:
            new = len(head[1])
            if new > level + 1 or (new == 1 and data):
                raise ValueError(f"第{i}行标题跳级、缺少主标题或有多个主标题。")
            value = clean(head[2])
            if new > 1 and MANUAL_NUMBER.match(value):
                raise ValueError(f"第{i}行标题请去掉手写序号，交由程序统一编号。")
            level = new
            data.append((level, value))
        elif not level:
            raise ValueError("请以“# 主标题”开头。")
        elif raw.startswith("#"):
            raise ValueError(f"第{i}行标题标记应为 1 至 4 个 # 后接空格和标题。")
        elif raw.startswith("@"):
            parts = raw[1:].split(None, 1)
            if len(parts) != 2 or parts[0] not in ROLES:
                raise ValueError(f"第{i}行段落标记或内容有误，参见排版说明。")
            role, value = parts
            if role == "附件" and re.match(r"^(?:附件[：:]|\d+[.．、](?!\d))", value):
                raise ValueError(f"第{i}行只需填写附件名称，不加前缀或序号。")
            data.append((role, clean(value)))
        elif raw.startswith("|"):
            table = []
            start = i
            while True:
                if not raw.endswith("|") or len(raw) < 3:
                    raise ValueError(f"第{i}行表格缺少结尾竖线或单元格。")
                cells = [clean(x) for x in raw[1:-1].split("|")]
                if table and len(cells) != len(table[0]):
                    raise ValueError(f"第{i}行表格列数不一致。")
                table.append(cells)
                if i == len(lines) or not lines[i].strip().startswith("|"):
                    break
                raw = lines[i].strip()
                i += 1
            if len(table) < 3 or not all(re.fullmatch(r":?-{3,}:?", s) for s in table[1]):
                raise ValueError(f"第{start}行表格需包含表头、分隔行和数据行。")
            data.append(("表格", [table[0]] + table[2:]))
        else:
            data.append(("正文", clean(raw)))
    if not data:
        raise ValueError("输入为空。")
    return data


def tag(name, **attrs):
    elem = OxmlElement("w:" + name)
    for k, v in attrs.items():
        elem.set(qn("w:" + k), str(v))
    return elem


def set_font(target, face=BODY, size=16, bold=False):
    target.font.name = face
    target.font.size = Pt(size)
    target.font.bold = bold
    target.font.italic = False
    target.font.color.rgb = RGBColor(0, 0, 0)
    fonts = target._element.get_or_add_rPr().rFonts
    for key in list(fonts.attrib):
        if key.lower().endswith("theme"):
            del fonts.attrib[key]
    for script in ("eastAsia", "cs", "ascii", "hAnsi"):
        fonts.set(qn("w:" + script), face)


def paragraph(p, *, align=Align.JUSTIFY, indent=2, left=0, level=9, cell=False, keep=False):
    fmt = p.paragraph_format
    fmt.keep_with_next = keep
    fmt.keep_together = level < 9
    fmt.alignment = align
    fmt.space_before = fmt.space_after = Pt(0)
    fmt.line_spacing = 1.0 if cell else Pt(28)
    fmt.left_indent = Pt(16 * left)
    offset = indent - left
    fmt.first_line_indent = Pt(16 * offset)
    props = p._p.get_or_add_pPr()
    # WPS 处理悬挂缩进时会把 leftChars 当作首行起点。附件用等值磅数。
    if not left:
        props.ind.set(qn("w:firstLineChars"), str(100 * indent))
    idx = props.index(props.spacing)
    props.insert(idx, tag("adjustRightInd", val=0))
    props.insert(idx + 1, tag("snapToGrid", val=0))
    props.append(tag("outlineLvl", val=level))


def add_footer(section, hide):
    section.different_first_page_header_footer = hide
    p = section.footer.paragraphs[0]
    paragraph(p, align=Align.CENTER, indent=0)
    set_font(p.add_run("— "))
    for part in ("begin", "instruction", "separate", "result", "end"):
        r = p.add_run()
        set_font(r)
        if part == "instruction":
            code = tag("instrText")
            code.set(qn("xml:space"), "preserve")
            code.text = " PAGE "
            r._r.append(code)
        elif part == "result":
            r.text = "1"
        else:
            r._r.append(tag("fldChar", fldCharType=part))
    set_font(p.add_run(" —"))


def add_table(doc, rows):
    table = doc.add_table(rows=len(rows), cols=len(rows[0]))
    table.style = "Table Grid"
    table.autofit = False
    for i, row in enumerate(table.rows):
        row.height = Cm(1)
        row.height_rule = WD_ROW_HEIGHT_RULE.EXACTLY
        tr = row._tr.get_or_add_trPr()
        tr.insert(0, tag("cantSplit"))
        if i == 0:
            tr.append(tag("tblHeader"))
        for cell, value in zip(row.cells, rows[i]):
            cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
            p = cell.paragraphs[0]
            paragraph(p, align=Align.CENTER, indent=0, cell=True)
            set_font(p.add_run(value), bold=i == 0)


def build(text, hide=False):
    blocks = parse(text)
    depth = max(k for k, _ in blocks if isinstance(k, int))
    faces = [None, TITLE, "黑体", "楷体" if depth == 4 else BODY, BODY]
    doc = Document()
    doc.core_properties.author = ""
    doc.core_properties.comments = ""
    doc.core_properties.title = blocks[0][1]
    section = doc.sections[0]
    section.page_width, section.page_height = Cm(21), Cm(29.7)
    section.left_margin, section.right_margin = Cm(2.8), Cm(2.6)
    section.top_margin, section.bottom_margin = Cm(3.7), Cm(3.5)
    section.footer_distance = Cm(1.8)
    set_font(doc.styles["Normal"])
    for level in range(1, depth + 1):
        set_font(doc.styles[f"Heading {level}"], faces[level], 22 if level == 1 else 16, True)
    add_footer(section, hide)

    counts = [0] * 5
    attachments = 0
    for kind, value in blocks:
        if kind == "表格":
            add_table(doc, value)
            continue
        if isinstance(kind, int):
            counts[kind] += 1
            counts[kind + 1:] = [0] * (4 - kind)
            n = counts[kind]
            if kind == 2:
                value = cn(n) + "、" + value
            elif kind >= 3:
                number = cn(n) if kind == 3 and depth == 4 else str(n)
                value = f"（{number}）{value}"
            p = doc.add_paragraph(style=f"Heading {kind}")
            paragraph(p, align=Align.CENTER if kind == 1 else Align.JUSTIFY,
                      indent=0 if kind == 1 else 2, level=kind - 1, keep=True)
            set_font(p.add_run(value), faces[kind], 22 if kind == 1 else 16, True)
            continue
        p = doc.add_paragraph()
        if kind == "附件":
            attachments += 1
            first = attachments == 1
            value = ("附件：" if first else "") + f"{attachments}. " + value
            paragraph(p, indent=2 if first else 5, left=5)
        elif kind in ("日期", "落款"):
            paragraph(p, align=Align.RIGHT, indent=0, keep=kind == "落款")
        elif kind in ("称谓", "副题"):
            paragraph(p, align=Align.LEFT if kind == "称谓" else Align.CENTER, indent=0, keep=True)
        else:
            paragraph(p)
        set_font(p.add_run(value))
    return doc


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("source", type=Path, help="UTF-8 的 .md 或 .txt 结构化稿件")
    ap.add_argument("output", type=Path, help="尚不存在的 .docx 文件")
    ap.add_argument("--hide-first-page-number", action="store_true", help="首页不显示页码")
    args = ap.parse_args(argv)
    if args.source.suffix.lower() not in {".md", ".txt"} or args.output.suffix.lower() != ".docx":
        ap.error("请用 .md 或 .txt 输入，用 .docx 输出。")
    try:
        source = args.source.read_text(encoding="utf-8-sig")
        doc = build(source, args.hide_first_page_number)
        buf = BytesIO()
        doc.save(buf)
        with args.output.open("xb") as f:
            f.write(buf.getvalue())
    except FileExistsError:
        ap.error("输出已存在，请另选文件名。原文件未改动。")
    except (OSError, ValueError) as err:
        ap.error(str(err))
    print("已生成可编辑文档。请核查字体、分页、附件续行和表格有无截字。")


if __name__ == "__main__":
    main()
