"""Read paragraph geometry and object counts without exporting manuscript text (Python 3.9+)."""
import argparse
import csv
import re
import sys
from functools import lru_cache
from pathlib import Path
from xml.etree import ElementTree as ET
from zipfile import ZipFile

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
M = "{http://schemas.openxmlformats.org/officeDocument/2006/math}"
O = "{urn:schemas-microsoft-com:office:office}"
COLUMNS = "段号 样式ID 表序 行序 单元格序 行距 段前 段后 对齐 左缩进 右缩进 首行或悬挂 与下段同页 段中不分页 段前分页 对齐网格 起始半角空格数 OMML 公式OLE 图片段落内drawing数 REF域数".split()


def child(node, tag):
    return node.find(W + tag) if node is not None else None


def value(node, tag, default=None):
    item = child(node, tag)
    return item.get(W + "val", default) if item is not None else default


def properties(node, base):
    result = {key: attrs.copy() for key, attrs in base.items()}
    if node is not None:
        for x in node:
            key = x.tag.split("}")[-1]
            at = {a.split("}")[-1]: v for a, v in x.attrib.items()}
            if key in ("spacing", "ind"):
                old = result.setdefault(key, {})
                if key == "ind":
                    for left, right in (("firstLine", "hanging"), ("hanging", "firstLine")):
                        if left in at or left+"Chars" in at:
                            old.pop(right, None)
                            old.pop(right+"Chars", None)
                old.update(at)
            else:
                result[key] = at
    return result


def measure(d, name, suffix="Lines", unit="行"):
    if name+suffix in d:
        return f"{int(d[name+suffix])/100:g}{unit}"
    return f"{int(d.get(name, 0))/20:g}磅"


def spacing(d, name):
    if d.get(name+"Autospacing", "0") in ("1", "true", "on"):
        return "自动"
    return measure(d, name)


def pitch(d):
    if "line" not in d:
        return "未显式指定"
    n = int(d["line"])
    rule = d.get("lineRule", "auto")
    if rule == "auto":
        return f"{n/240:g}倍"
    return ("固定" if rule == "exact" else "最小") + f"{n/20:g}磅"


def flag(d, name):
    if name not in d:
        return "未设"
    return "否" if d[name].get("val") in ("0", "false", "off") else "是"


def read_part(z, name):
    info = z.getinfo(name)
    if info.file_size > 128 * 1024**2:
        raise ValueError(f"{name} 超过 128 MiB")
    return ET.fromstring(z.read(info))


def extract(docx):
    with ZipFile(docx) as z:
        root = read_part(z, "word/document.xml")
        st = read_part(z, "word/styles.xml") if "word/styles.xml" in z.namelist() else ET.Element("styles")
    s = {x.get(W+"styleId"): x for x in st.findall(W+"style")}
    default = next((k for k, x in s.items() if x.get(W+"type") == "paragraph"
                    and x.get(W+"default") in ("1", "true", "on")), "")
    defaults = properties(child(child(child(st, "docDefaults"), "pPrDefault"), "pPr"), {})

    @lru_cache(None)
    def inherited(key):
        chain = []
        while key in s:
            if key in chain:
                raise ValueError("样式继承循环")
            chain.append(key)
            key = value(s[key], "basedOn")
        d = defaults
        for k in reversed(chain):
            d = properties(child(s[k], "pPr"), d)
        return d

    positions = {}
    for t, table in enumerate(root.iter(W+"tbl"), 1):
        for r, row in enumerate(table.findall(W+"tr"), 1):
            for c, cell in enumerate(row.findall(W+"tc"), 1):
                for p in cell.findall(W+"p"):
                    positions[p] = (t, r, c)
    for n, p in enumerate(root.iter(W+"p"), 1):
        pr = child(p, "pPr")
        key = value(pr, "pStyle", default)
        d = properties(pr, inherited(key))
        sp, ind = d.get("spacing", {}), d.get("ind", {})
        hanging = "hanging" in ind or "hangingChars" in ind
        def indent(k):
            return measure(ind, k, "Chars", "字符")
        text = "".join(x.text or "" for x in p.iter(W+"t"))
        fields = "".join(x.text or "" for x in p.iter(W+"instrText"))
        fields += " " + " ".join(x.get(W+"instr", "") for x in p.iter(W+"fldSimple"))
        yield [n, key, *positions.get(p, ("", "", "")), pitch(sp), spacing(sp, "before"),
               spacing(sp, "after"), d.get("jc", {}).get("val", "未设"),
               indent("start" if {"start", "startChars"} & ind.keys() else "left"),
               indent("end" if {"end", "endChars"} & ind.keys() else "right"),
               "悬挂"+indent("hanging") if hanging else "首行"+indent("firstLine"),
               *[flag(d, k) for k in ("keepNext", "keepLines", "pageBreakBefore", "snapToGrid")],
               len(text)-len(text.lstrip(" ")), sum(1 for _ in p.iter(M+"oMath")),
               sum(1 for x in p.iter(O+"OLEObject") if re.search("equation|mathtype", x.get("ProgID", ""), re.I)),
               sum(1 for _ in p.iter(W+"drawing")), len(re.findall(r"\bREF\s+", fields, re.I))]


def main():
    cli = argparse.ArgumentParser(description=__doc__)
    cli.add_argument("docx", type=Path)
    cli.add_argument("csv", type=Path, help="新建 CSV 文件，不覆盖已有文件")
    args = cli.parse_args()
    rows = list(extract(args.docx))
    if args.csv.suffix.lower() != ".csv":
        cli.error("输出路径请使用 .csv 后缀")
    with args.csv.open("x", encoding="utf-8-sig", newline="") as fp:
        writer = csv.writer(fp, lineterminator="\n")
        writer.writerow(COLUMNS)
        for row in rows:
            writer.writerow(["'"+x if isinstance(x, str) and x.startswith(("=", "+", "-", "@")) else x for x in row])
    print(f"{len(rows)} paragraphs", file=sys.stderr)


if __name__ == "__main__":
    main()
