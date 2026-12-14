"""Figure adapters. No installation, downloads or edits to the source manuscript."""

import argparse
import csv
import json
import math
import os
import shutil
import subprocess
import sys
from importlib.util import find_spec
from pathlib import Path
from xml.etree import ElementTree as ET

COLORS = ["#0F4D92", "#B64342", "#358263", "#77559B", "#B87917", "#4D4D4D"]
ROUTES = {
    "line": ["matlab", "origin", "python"],
    "compare": ["origin", "matlab", "python"],
    "heatmap": ["matlab", "python"],
    "flow": ["drawio", "visio", "xml"],
    "model": ["visio", "illustrator", "python"],
    "panel": ["powerpoint", "illustrator", "pptx"],
    "table": ["docx"],
}
COM = {
    "word": "Word.Application",
    "powerpoint": "PowerPoint.Application",
    "origin": "Origin.ApplicationSI",
    "illustrator": "Illustrator.Application",
    "visio": "Visio.Application",
}
DEPS = {
    "python": ["numpy", "matplotlib"],
    "pptx": ["pptx", "PIL"],
    "powerpoint": ["pptx", "PIL"],
    "docx": ["docx"],
    "origin": ["originpro"],
    "xml": ["matplotlib", "numpy"],
    "illustrator": ["matplotlib", "PIL", "numpy"],
}


def executable(name):
    for item in [
        os.getenv(name.upper() + "_EXE"),
        shutil.which(name),
        shutil.which("draw.io") if name == "drawio" else None,
    ]:
        if item and Path(item).is_file():
            return str(Path(item).resolve())
    if os.name == "nt":
        root = Path(os.environ["ProgramFiles"])
        choices = (
            sorted(root.glob("MATLAB/R*/bin/matlab.exe"), reverse=True)
            if name == "matlab"
            else [
                root / "draw.io/draw.io.exe",
                Path(os.environ["LOCALAPPDATA"]) / "Programs/draw.io/draw.io.exe",
            ]
        )
        return next((str(p) for p in choices if p.is_file()), None)


def missing(name):
    needs = list(DEPS.get(name, []))
    if name in COM:
        needs.append("win32com")
        if os.name != "nt":
            needs.append("Windows")
        else:
            import winreg

            try:
                with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, COM[name] + r"\CLSID"):
                    pass
            except OSError:
                needs.append(COM[name])
    if name in ("matlab", "drawio") and not executable(name):
        return [name + " executable"]
    return [x for x in needs if x in ("Windows", COM.get(name)) or not find_spec(x)]


def run_native(engine, folder, timeout=150):
    subprocess.run(
        [sys.executable, str(Path(__file__).with_name("figure_native.py")), engine],
        cwd=folder,
        check=True,
        timeout=timeout,
    )


def load(path, kind):
    if kind == "model":
        d = json.loads(path.read_text(encoding="utf-8-sig"))
        if not d.get("shapes"):
            raise ValueError("需要 shapes 数组")
        for mode, x, y, u, v, label in d["shapes"]:
            if (
                mode not in ("box", "ellipse", "line", "arrow")
                or not all(0 <= q <= 100 for q in [x, y, u, v])
                or not isinstance(label, str)
            ):
                raise ValueError("图元类型或坐标不合法")
            if mode in ("box", "ellipse") and (x >= u or y >= v):
                raise ValueError("矩形及椭圆须提供左上、右下坐标")
        return d["shapes"]
    if kind in ("panel", "flow"):
        if kind == "panel":
            return []
        labels = [
            s.strip()
            for s in path.read_text(encoding="utf-8-sig").splitlines()
            if s.strip()
        ]
        if not 2 <= len(labels) <= 12:
            raise ValueError(
                "简单流程需 2–12 个节点，每行一个。复杂结构请用原图或专用绘图技能。"
            )
        return labels
    with path.open(encoding="utf-8-sig", newline="") as f:
        data = list(csv.reader(f))
    if len(data) < 2 or len(data[0]) < 2 or any(len(r) != len(data[0]) for r in data):
        raise ValueError("需要带表头的矩形 CSV，至少两列。")
    if kind != "table":
        if len(data) < 3 or any(
            not math.isfinite(float(v)) for row in data[1:] for v in row
        ):
            raise ValueError("数据图至少两行有限数值，不自动补缺失值。")
        if kind != "heatmap" and len(data[0]) > 7:
            raise ValueError("超过六组曲线，请分图或定制图例。")
    return data


def plot(d, out, kind, ylabel):
    import matplotlib

    matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    from matplotlib.font_manager import fontManager

    matplotlib.rcParams["text.parse_math"] = False
    import numpy as np

    fonts = {f.name for f in fontManager.ttflist}
    font = next(
        (n for n in ["Microsoft YaHei", "Noto Sans CJK SC", "SimHei"] if n in fonts),
        "DejaVu Sans",
    )
    plt.rcParams.update(
        {
            "font.family": font,
            "font.size": 9,
            "axes.linewidth": 0.6,
            "svg.fonttype": "none",
            "pdf.fonttype": 42,
            "axes.unicode_minus": False,
        }
    )
    fig, ax = plt.subplots(figsize=(6.3, 3.75), layout="constrained")
    if kind == "model":
        from matplotlib.patches import Ellipse, Rectangle

        ax.set(xlim=(0, 100), ylim=(100, 0))
        ax.axis("off")
        for mode, x, y, u, v, label in d:
            center = ((x + u) / 2, (y + v) / 2)
            if mode in ("line", "arrow"):
                ax.annotate(
                    "",
                    (u, v),
                    (x, y),
                    arrowprops={
                        "arrowstyle": "->" if mode == "arrow" else "-",
                        "color": COLORS[0],
                        "shrinkA": 0,
                        "shrinkB": 0,
                    },
                )
            else:
                patch = (
                    Rectangle((x, y), u - x, v - y)
                    if mode == "box"
                    else Ellipse(center, u - x, v - y)
                )
                patch.set(facecolor="#EAF2FA", edgecolor=COLORS[0])
                ax.add_patch(patch)
            if label:
                ax.text(
                    *center, label, ha="center", va="center", backgroundcolor="white"
                )
    elif kind == "flow":
        from matplotlib.patches import FancyBboxPatch

        fig.set_size_inches(6.3, 0.75 * len(d))
        ax.set(xlim=(0, 1), ylim=(len(d), 0))
        ax.axis("off")
        for i, label in enumerate(d):
            ax.add_patch(
                FancyBboxPatch(
                    (0.12, i + 0.17),
                    0.76,
                    0.66,
                    boxstyle="round,pad=0.01",
                    fc="#EAF2FA",
                    ec=COLORS[0],
                )
            )
            ax.text(0.5, i + 0.5, label, ha="center", va="center", fontsize=11)
            if i:
                ax.annotate(
                    "",
                    (0.5, i + 0.16),
                    (0.5, i - 0.16),
                    arrowprops={"arrowstyle": "->"},
                )
    elif kind == "panel":
        from PIL import Image

        for i, img in enumerate(sorted(out.glob("panel-*.png"))):
            target = fig.add_axes([0.01 + 0.5 * i, 0.12, 0.48, 0.85])
            target.imshow(Image.open(img))
            target.set_axis_off()
            fig.text(0.25 + 0.5 * i, 0.06, ["(a)", "(b)"][i], ha="center")
        ax.remove()
    else:
        values = np.array(d[1:], float)
        ax.set_ylabel(ylabel, fontsize=10)
        ax.set_xlabel(d[0][0], fontsize=10)
        if kind == "heatmap":
            im = ax.imshow(
                values[:, 1:], origin="lower", aspect="auto", interpolation="nearest"
            )
            ax.set_xticks(range(len(d[0]) - 1), d[0][1:])
            ax.set_yticks(range(len(values)), [row[0] for row in d[1:]])
            fig.colorbar(im, ax=ax)
        else:
            for i, label in enumerate(d[0][1:]):
                ax.plot(
                    values[:, 0],
                    values[:, i + 1],
                    color=COLORS[i],
                    label=label,
                    lw=1.1,
                    linestyle=["-", "--", "-.", ":", "--", "-"][i],
                )
            ax.legend(frameon=False)
            ax.grid(axis="y", alpha=0.2)
    for ext in ("png", "pdf", "svg"):
        fig.savefig(out / ("figure." + ext), dpi=350)
    plt.close(fig)


def flow(labels, out):
    graph = ET.Element(
        "mxGraphModel", pageWidth="600", pageHeight=str(100 * len(labels) + 40)
    )
    root = ET.SubElement(graph, "root")
    ET.SubElement(root, "mxCell", id="0")
    ET.SubElement(root, "mxCell", id="1", parent="0")
    for i, label in enumerate(labels, 2):
        node = ET.SubElement(
            root,
            "mxCell",
            id=str(i),
            parent="1",
            value=label,
            vertex="1",
            style="rounded=1;whiteSpace=wrap;html=0;fillColor=#EAF2FA;strokeColor=#0F4D92;fontSize=16;",
        )
        ET.SubElement(
            node,
            "mxGeometry",
            x="80",
            y=str(30 + (i - 2) * 100),
            width="440",
            height="60",
            attrib={"as": "geometry"},
        )
        if i > 2:
            edge = ET.SubElement(
                root,
                "mxCell",
                id="e" + str(i),
                parent="1",
                source=str(i - 1),
                target=str(i),
                edge="1",
                style="endArrow=block;exitY=1;entryY=0;exitX=0.5;entryX=0.5;",
            )
            ET.SubElement(edge, "mxGeometry", relative="1", attrib={"as": "geometry"})
    ET.ElementTree(graph).write(
        out / "figure.drawio", encoding="utf-8", xml_declaration=True
    )


def panel(path, other, out, build_slides):
    from PIL import Image, ImageOps

    if build_slides:
        from pptx import Presentation
        from pptx.util import Inches, Pt

        prs = Presentation()
        prs.slide_width, prs.slide_height = Inches(10), Inches(5.5)
        slide = prs.slides.add_slide(prs.slide_layouts[6])
    for i, p in enumerate([path, other]):
        dest = out / f"panel-{i}.png"
        with Image.open(p) as src:
            img = ImageOps.exif_transpose(src).convert("RGBA")
            img.save(dest)
        if build_slides:
            w, h = img.size
            scale = min(4.7 / w, 4.7 / h)
            cx = 2.5 + i * 5
            slide.shapes.add_picture(
                str(dest),
                Inches(cx - w * scale / 2),
                Inches(2.5 - h * scale / 2),
                Inches(w * scale),
            )
            para = slide.shapes.add_textbox(
                Inches(cx - 0.5), Inches(4.85), Inches(1), Inches(0.5)
            ).text_frame.paragraphs[0]
            para.text = ["(a)", "(b)"][i]
            para.alignment = 2
            para.font.size = Pt(14)
    if build_slides:
        prs.save(out / "figure.pptx")


def word(a, d, out):
    from docx import Document
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.shared import Mm, Pt

    doc = Document(a.docx) if a.docx else Document()
    if a.docx:
        matches = [p for p in doc.paragraphs if p.text.strip() == a.anchor]
        if len(matches) != 1 or matches[0]._p.xpath(
            ".//w:drawing|.//w:fldChar|.//w:sectPr"
        ):
            raise ValueError("请指定正文中唯一、独立、无其他对象的占位段，原稿未修改。")
        anchor = matches[0]
    else:
        anchor = doc.add_paragraph()

    def paragraph(keep, text=""):
        p = anchor.insert_paragraph_before()
        p.alignment = 1
        fmt = p.paragraph_format
        fmt.keep_with_next = keep
        fmt.first_line_indent = fmt.left_indent = fmt.right_indent = Pt(0)
        fmt.space_before = fmt.space_after = Pt(0)
        fmt.line_spacing = 1.0
        if text:
            p.add_run(text).font.size = Pt(10.5)
        return p

    if a.kind == "table":
        paragraph(True, a.caption)
        table = doc.add_table(rows=len(d), cols=len(d[0]))
        anchor._p.addprevious(table._tbl)
        borders = OxmlElement("w:tblBorders")
        for name in ("top", "bottom", "left", "right", "insideV", "insideH"):
            edge = OxmlElement("w:" + name)
            edge.set(qn("w:val"), "single" if name in ("top", "bottom") else "nil")
            edge.set(qn("w:sz"), "8")
            borders.append(edge)
        table._tbl.tblPr.append(borders)
        for i, row in enumerate(table.rows):
            tr = row._tr.get_or_add_trPr()
            tr.append(OxmlElement("w:cantSplit"))
            if not i:
                tr.append(OxmlElement("w:tblHeader"))
            for cell, value in zip(row.cells, d[i]):
                p = cell.paragraphs[0]
                p.alignment = 1
                p.paragraph_format.keep_with_next = i == 0
                p.paragraph_format.first_line_indent = Pt(0)
                p.add_run(value).font.size = Pt(10.5)
                if i == 0:
                    border = OxmlElement("w:tcBorders")
                    line = OxmlElement("w:bottom")
                    line.set(qn("w:val"), "single")
                    line.set(qn("w:sz"), "4")
                    border.append(line)
                    cell._tc.get_or_add_tcPr().append(border)
    else:
        markers = anchor._p.xpath("following::w:sectPr[1]")
        sec = next(
            (s for s in doc.sections if markers and s._sectPr is markers[0]),
            doc.sections[-1],
        )
        width = sec.page_width - sec.left_margin - sec.right_margin - (sec.gutter or 0)
        shape = (
            paragraph(True)
            .add_run()
            .add_picture(str(out / "figure.png"), width=min(width, Mm(a.width)))
        )
        limit = sec.page_height - sec.top_margin - sec.bottom_margin - Mm(20)
        if shape.height > limit:
            shape.width = int(shape.width * limit / shape.height)
            shape.height = limit
        paragraph(False, a.caption)
    anchor._p.getparent().remove(anchor._p)
    doc.save(out / "revision.docx")


def main():
    p = argparse.ArgumentParser(description=__doc__)
    p.add_argument("kind", choices=[*ROUTES, "check"])
    p.add_argument("source", nargs="?", type=Path)
    p.add_argument("--out", type=Path)
    p.add_argument("--engine", default="auto")
    p.add_argument("--other", type=Path)
    p.add_argument("--ylabel", default="")
    p.add_argument("--caption")
    p.add_argument("--docx", type=Path)
    p.add_argument("--anchor", default="[[FIGURE]]")
    p.add_argument("--width", type=float, default=150)
    p.add_argument("--verify", action="store_true")
    p.add_argument("--plan", action="store_true")
    a = p.parse_args()
    if a.kind == "check":
        for name in sorted({k for names in ROUTES.values() for k in names} | {"word"}):
            print(name, ", ".join(missing(name)) or "detected")
        return
    choices = ROUTES[a.kind]
    if a.engine != "auto" and a.engine not in choices:
        p.error("可用方式 " + ", ".join(choices))
    if a.kind == "table" and not a.caption:
        a.caption = "表 1"
    if (a.docx or a.verify) and not a.caption:
        p.error("插入或验页需要 --caption")
    if a.width <= 0:
        p.error("图宽须为正数")
    engine = choices[0] if a.engine == "auto" else a.engine
    for name in choices if a.engine == "auto" else [engine]:
        miss = missing(name)
        if not miss:
            engine = name
            break
        if a.engine != "auto":
            print(
                f"环境提醒：{name} 缺少 {', '.join(miss)}，无法使用该方式导出。",
                file=sys.stderr,
            )
    else:
        p.error(
            "环境提醒：请配置所需环境。"
            + str({k: missing(k) for k in choices if a.engine in ("auto", k)})
        )
    for name in (["docx"] if a.caption else []) + (
        ["word", "pymupdf"] if a.verify else []
    ):
        miss = (
            missing(name) if name != "pymupdf" else ([] if find_spec(name) else [name])
        )
        if miss:
            p.error("环境提醒：生成文稿或检查分页还需 " + ", ".join(miss))
    if engine == "pptx" and a.caption and missing("python"):
        p.error("环境提醒：双图预览需要 " + ", ".join(missing("python")))
    if engine == "origin":
        print(
            "环境提醒：保存 OPJU 需要已激活的 Origin，请先完成许可设置并关闭启动对话框。",
            file=sys.stderr,
        )
    print("plan", engine, flush=True)
    if a.plan:
        return
    if a.docx and a.docx.suffix.lower() != ".docx":
        p.error("仅接受 .docx 文稿副本")
    if not a.out or not a.source or (a.kind == "panel" and not a.other):
        p.error("需要输入文件和新的 --out 目录，双图还需 --other")
    d = load(a.source, a.kind)
    out = a.out.resolve()
    out.mkdir(parents=True, exist_ok=False)
    (out / "spec.json").write_text(
        json.dumps(
            {
                "kind": a.kind,
                "engine": engine,
                "caption": a.caption,
                "data": d,
                "ylabel": a.ylabel,
                "colors": COLORS,
                "headers": d[0] if engine == "matlab" else [],
                "ticks": [r[0] for r in d[1:]] if engine == "matlab" else [],
            },
            ensure_ascii=False,
        ),
        encoding="utf-8",
    )
    if engine == "matlab":
        with (out / "values.csv").open("w", newline="", encoding="ascii") as f:
            csv.writer(f).writerows([[float(v) for v in row] for row in d[1:]])
    if a.kind == "flow":
        flow(d, out)
    if a.kind == "panel":
        panel(a.source, a.other, out, engine != "illustrator")
    if engine in ("xml", "python", "illustrator"):
        plot(d, out, a.kind, a.ylabel)
    if engine == "drawio":
        for ext in ["pdf", "png"]:
            subprocess.run(
                [
                    executable(engine),
                    "--export",
                    "--format",
                    ext,
                    "--crop",
                    *(["--width", "2200"] if ext == "png" else []),
                    "--output",
                    str(out / ("figure." + ext)),
                    str(out / "figure.drawio"),
                ],
                check=True,
                timeout=120,
            )
    if engine == "matlab":
        shutil.copyfile(
            Path(__file__).with_name("figure_plot.m"), out / "figure_plot.m"
        )
        subprocess.run(
            [executable(engine), "-batch", "figure_plot"],
            cwd=out,
            check=True,
            timeout=240,
        )
    if engine in COM:
        run_native(engine, out)
    if engine == "pptx" and a.caption:
        plot(d, out, a.kind, a.ylabel)
    extensions = {
        "origin": "opju",
        "visio": "vsdx",
        "illustrator": "ai",
        "matlab": "fig",
        "powerpoint": "pptx",
        "pptx": "pptx",
        "xml": "drawio",
        "drawio": "drawio",
        "python": "svg",
    }
    checks = [] if engine == "docx" else [extensions[engine]]
    if engine not in ("docx", "pptx") or (engine == "pptx" and a.caption):
        checks.append("png")
    for ext in checks:
        if (
            not (out / ("figure." + ext)).is_file()
            or not (out / ("figure." + ext)).stat().st_size
        ):
            sys.exit(
                "环境提醒：未生成有效的 "
                + ext
                + " 文件。请检查授权、对话框和导出路径。"
            )
    if a.caption:
        word(a, d, out)
    if a.verify:
        run_native("word", out)
    print("完成", out)


if __name__ == "__main__":
    try:
        main()
    except (ImportError, subprocess.SubprocessError) as error:
        sys.exit(
            "环境提醒：请检查所选程序的安装、授权和导出状态。未完成，请核对上方错误。"
            + str(error)
        )
