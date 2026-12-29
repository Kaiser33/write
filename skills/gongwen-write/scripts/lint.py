"""公文初校。只读本地稿件，报告位置与通用建议，不输出原文。"""

import argparse
from datetime import date
import json
from pathlib import Path
import re
import sys
from xml.etree import ElementTree as ET
from zipfile import BadZipFile, ZipFile
import zlib


LIMIT = 24 * 1024 * 1024  # 限制文本或解压后的正文大小
W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
STRICT = "http://purl.oclc.org/ooxml/wordprocessingml/main"
REVISION = {"ins", "del", "moveFrom", "moveTo", "pPrChange", "rPrChange"}


def read_docx(path):
    """按文档顺序读取正文和表格。包含插入或移入内容，跳过删除或移出内容。"""
    with ZipFile(path) as archive, archive.open("word/document.xml") as xml:
        raw = xml.read(LIMIT + 1)
    if len(raw) > LIMIT or b"<!DOCTYPE" in raw.replace(b"\0", b""):
        raise ValueError
    root = ET.fromstring(raw)
    ns = "{" + (STRICT if root.tag == "{" + STRICT + "}document" else W) + "}"
    body = root.find(ns + "body")
    if body is None:
        raise ValueError
    change_tags = {ns + k for k in REVISION}
    revised = any(node.tag in change_tags for node in body.iter())
    # 对文本框、域代码及历史修订不做逐字审校。段号含空段和表格中的段落。
    skip = {ns + k for k in ("del", "moveFrom", "txbxContent")}
    rows = []

    def visit(node, paragraph=None):
        if node.tag in skip:
            return
        if node.tag == ns + "p":
            paragraph = []
            rows.append(paragraph)
        if paragraph is not None:
            if node.tag == ns + "t":
                paragraph.append(node.text or "")
            elif node.tag in {ns + "br", ns + "tab", ns + "cr"}:
                paragraph.append(" ")
        for child in node:
            visit(child, paragraph)

    visit(body)
    return ["".join(row) for row in rows], "段", revised


def read_input(path):
    suffix = path.suffix.lower()
    if suffix == ".docx":
        return read_docx(path)
    if suffix not in {".txt", ".md"} or path.stat().st_size > LIMIT:
        raise ValueError
    text = path.read_text(encoding="utf-8-sig")
    if "\0" in text:
        raise ValueError
    return text.splitlines(), "行", False


RULES = (
    ("占位内容", r"待(?:补充|核实|填写|确认|核对|填报|定稿)|[【\[]待(?:补|核|填)(?:[：:][^】\]\n]{1,100})?[】\]]|[×Ｘ]{2,}|[Xx]{2,}(?=年|月|日|单位|公司|部门|人|市|县|项目)|\b(?:TODO|TBD)\b",
     "核对是否仍有待补信息或脱敏示例。不得猜填。"),
    ("发文字号", r"[\u4e00-\u9fff](?:[\[［【（(]\d{4}[\]］】）)]第?\d+号|〔\d{4}〕(?:第\d+|0\d+)号)",
     "发文年份用六角括号〔〕，顺序号不加“第”、不补前导零。引用旧文时先核原件。"),
    ("层次序号", r"^(?:[（(][一二三四五六七八九十百零\d]+[）)][、.．。]|[0-9]{1,3}、)",
     "如为公文正文层次，带括号的序号后不加点号，阿拉伯数字作第三层序号用下角点。"),
    ("标点重复", r"[，。；：、]{2,}", "检查相邻的点号是否重复或冲突。"),
    ("截止与截至", r"截止(?:目前|今天|今日|昨日|本月底|上月底|今年底|去年底|[12]\d{3}年(?:\d{1,2}月(?:\d{1,2}日)?)?)[，,已共累计我全本各完]",
     "表统计时点通常用“截至”，表示办理期限结束可用“截止”。"),
    ("词语重复", r"根据根据|按照按照|的的(?=[，。])|进行进行|予以予以|关于对于",
     "检查叠词、重复介词及语义，保留必要成分。"),
    ("百分比口径", r"(?:率|占比|比重)(?:同比|环比|较上年|较去年|比上年|比去年)?(?:提高|增长|提升|下降|降低|上升|减少)了?\d+(?:\.\d+)?[%％]",
     "核对基期与本期。两项百分数直接相减用百分点，相对变化才用百分比。"),
    ("附件标点", r"^附件[：:]\s*(?:\d+[.．、])?.{1,150}[。；，、]$",
     "如为附件说明，附件名称末尾通常不加点号。"),
)
PATTERNS = [(rule, re.compile(pattern), hint) for rule, pattern, hint in RULES]
DAY = re.compile(r"(?<![\d年])(?:([12]\d{3})年)?(\d{1,2})月(\d{1,2})日")
REQUEST = re.compile(r"(?<!申)请(?:予以|审议|研究|予|贵单位)?(?:审批|批准|批复|批示|核准)|妥否[，,]请")


def check(path):
    rows, unit, revised = read_input(path)
    if not any(s.strip() for s in rows):
        raise ValueError
    results = []

    def warn(location, rule, suggestion):
        results.append(dict(location=location, rule=rule, suggestion=suggestion))

    if revised:
        warn("正文", "修订痕迹", "按插入和移入后的正文初查，未接受或拒绝修订。请在编辑器中复核版本及显示效果。")
    is_report = False
    leading = 0
    for i, raw in enumerate(rows, 1):
        line = raw.strip()
        if not line:
            continue
        loc = f"第{i}{unit}"
        leading += 1
        title = re.sub(r"^#{1,6}\s+", "", line)
        if leading <= 5 and len(title) <= 120 and not re.search(r"[。！？：]", title):
            if title.endswith(("的报告", "情况报告")) or title == "报告":
                is_report = True
            if re.search(r"(?:通知|请示|报告|通报|批复|复函)的(?:通知|请示|报告|通报|批复|函)$", title) and not re.search(r"印发|转发|批转|转报|报送|呈报", title):
                warn(loc, "文种重叠", "核对标题末尾的文种是否重复，涉及引用或转办时保留必要的原文种。")
        if is_report and REQUEST.search(line):
            warn(loc, "报告夹带请示", "核对是否请求上级作出决定。如有请示事项，按规定另行请示。")
        for rule, pattern, suggestion in PATTERNS:
            if pattern.search(line):
                warn(loc, rule, suggestion)
        for match in DAY.finditer(line):
            try:
                year, month, day = match.groups()
                # 缺少年份时保留可能属于闰年的 2 月 29 日。
                date(int(year or 2000), int(month), int(day))
            except ValueError:
                warn(loc, "日期无效", "年月日组合不成立，请对照原始记录。")
                break
    return results


def main(argv=None):
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("file", type=Path, help="UTF-8 的 .txt、.md 或 .docx 正文")
    parser.add_argument("--json", action="store_true", help="输出 JSON 提示数组")
    args = parser.parse_args(argv)
    try:
        findings = check(args.file)
    except (OSError, ValueError, KeyError, BadZipFile, ET.ParseError, RuntimeError,
            LookupError, EOFError, zlib.error):
        print("读取失败。请检查文件格式、权限、编码和正文是否为空或超过 24 MiB。", file=sys.stderr)
        return 2
    if args.json:
        print(json.dumps(findings, ensure_ascii=False, indent=2))
    elif findings:
        for item in findings:
            print("{location}　{rule}　{suggestion}".format(**item))
    else:
        print("未命中内置规则，仍需核对事实、权限与行文要求。")
    return int(bool(findings))


if __name__ == "__main__":
    sys.exit(main())
