"""Invoked by figures.py in a fresh output folder, with local files only."""

import json
import sys
from pathlib import Path


def origin():
    import originpro as op

    try:
        op.set_show(False)
        sheet = op.new_sheet()
        for i, label in enumerate(data[0]):
            sheet.from_list(i, [float(row[i]) for row in data[1:]], lname=label)
        graph = op.new_graph()
        layer = graph[0]
        for i in range(1, len(data[0])):
            line = layer.add_plot(sheet, i, 0, type="l")
            line.color = spec["colors"][i - 1]
        layer.rescale()
        layer.axis("x").title = data[0][0]
        layer.axis("y").title = spec["ylabel"]
        layer.lt_exec("legend -r;")
        graph.save_fig(path("figure.png"), width=2200)
        if not op.save(path("figure.opju")):
            raise RuntimeError(
                "环境提醒：Origin 工程保存失败，请检查许可激活状态或未关闭的对话框。"
            )
    finally:
        op.exit()


def office(name):
    from win32com.client import DispatchEx

    if name == "powerpoint":
        app = DispatchEx("PowerPoint.Application")
        pres = app.Presentations.Open(
            path("figure.pptx"), ReadOnly=True, WithWindow=False
        )
        try:
            pres.Slides(1).Export(path("figure.png"), "PNG", 2400, 1320)
            pres.SaveAs(path("figure.pdf"), 32)
        finally:
            pres.Close()
    if name == "visio":
        app = DispatchEx("Visio.InvisibleApp")
        try:
            doc = app.Documents.Add("")
            page = app.ActivePage
            page.PageSheet.CellsU("PageHeight").ResultIU = len(data) + 1
            previous = None
            if spec["kind"] == "model":
                page.PageSheet.CellsU("PageWidth").ResultIU = 10
                page.PageSheet.CellsU("PageHeight").ResultIU = 6
                for mode, x, y, u, v, label in data:
                    draw = {
                        "box": page.DrawRectangle,
                        "ellipse": page.DrawOval,
                        "arrow": page.DrawLine,
                        "line": page.DrawLine,
                    }[mode]
                    shape = draw(x / 10, 6 - y * 0.06, u / 10, 6 - v * 0.06)
                    if mode == "arrow":
                        shape.CellsU("EndArrow").FormulaU = "4"
                    if label:
                        shape.Text = label
            for i, label in enumerate(data if spec["kind"] == "flow" else []):
                y = len(data) - i
                box = page.DrawRectangle(1, y - 0.3, 7, y + 0.3)
                box.Text = label
                if previous is not None:
                    previous.AutoConnect(box, 2)
                previous = box
            doc.SaveAs(path("figure.vsdx"))
            page.Export(path("figure.png"))
            doc.Close()
        finally:
            app.Quit()
    if name == "illustrator":
        app = DispatchEx("Illustrator.Application")
        doc = app.Open(path("figure.svg"))
        try:
            doc.SaveAs(path("figure.ai"))
        finally:
            doc.Close(2)
    if name == "word":
        import pymupdf

        app = DispatchEx("Word.Application")
        app.Visible = False
        app.DisplayAlerts = 0
        app.AutomationSecurity = 3
        original = app.Options.UpdateLinksAtOpen
        app.Options.UpdateLinksAtOpen = False
        try:
            doc = app.Documents.Open(
                path("revision.docx"), ReadOnly=True, AddToRecentFiles=False
            )
            try:
                doc.Repaginate()
                doc.ExportAsFixedFormat(path("revision.pdf"), 17)
            finally:
                doc.Close(False)
        finally:
            app.Options.UpdateLinksAtOpen = original
            app.Quit()
        with pymupdf.open("revision.pdf") as pdf:
            cap = "".join(spec["caption"].split())
            hits = [p.number + 1 for p in pdf if cap in "".join(p.get_text().split())]
            print("页数", len(pdf), "题注候选页", hits)
            if len(hits) != 1:
                raise ValueError("无法唯一定位题注，请核对 PDF。")
            page = pdf[hits[0] - 1]
            if spec["kind"] == "table":
                if not all(
                    "".join(v.split()) in "".join(page.get_text().split())
                    for v in data[0]
                ):
                    raise ValueError("题注页缺表头")
            elif not page.get_image_info():
                raise ValueError("题注页未检出图片")
            print("题注页存在图像或表头，仍需目视检查目标及相邻页。")


def path(name):
    return str(Path(name).resolve())


if __name__ == "__main__":
    spec = json.loads(Path("spec.json").read_text(encoding="utf-8"))
    data = spec["data"]
    if sys.argv[1] == "origin":
        origin()
    else:
        office(sys.argv[1])
