"""Drawing-layer, comment, link, table, filter, pivot, sparkline, protection, print and rich-text constructs; an inert .xlsm."""
import base64
import hashlib
import struct

import xlsxbuilder as X
from build_core import sample

JPEG = base64.b64decode(
    "/9j/4AAQSkZJRgABAQAAAQABAAD/2wBDAA0JCgsKCA0LCgsODg0PEyAVExISEyccHhcgLikxMC4pLSwzOko+MzZGNywtQFdBRkxOUlNSMj5aYVpQYEpRUk//2wBDAQ4ODhMREyYVFSZPNS01T09PT09PT09P"
    "T09PT09PT09PT09PT09PT09PT09PT09PT09PT09PT09PT09PT09PT09PT09PT0//wAARCAAIAAgDASIAAhEBAxEB/8QAHwAAAQUBAQEBAQEAAAAAAAAAAAECAwQFBgcICQoL/8QAtRAAAgEDAwIEAwUFBAQAAAF9AQID"
    "AAQRBRIhMUEGE1FhByJxFDKBkaEII0KxwRVS0fAkM2JyggkKFhcYGRolJicoKSo0NTY3ODk6Q0RFRkdISUpTVFVWV1hZWmNkZWZnaGlqc3R1dnd4eXqDhIWGh4iJipKTlJWWl5iZmqKjpKWmp6ipqrKztLW2t7i5usLD"
    "xMXGx8jJytLT1NXW19jZ2uHi4+Tl5ufo6erx8vP09fb3+Pn6/8QAHwEAAwEBAQEBAQEBAQAAAAAAAAECAwQFBgcICQoL/8QAtREAAgECBAQDBAcFBAQAAQJ3AAECAxEEBSExBhJBUQdhcRMiMoEIFEKRobHBCSMz"
    "UvAVYnLRChYkNOEl8RcYGRomJygpKjU2Nzg5OkNERUZHSElKU1RVVldYWVpjZGVmZ2hpanN0dXZ3eHl6goOEhYaHiImKkpOUlZaXmJmaoqOkpaanqKmqsrO0tba3uLm6wsPExcbHyMnK0tPU1dbX2Nna4uPk5ebn6Onq"
    "8vP09fb3+Pn6/9oADAMBAAIRAxEAPwDuf+Qf/wBef/oj/wBh/wDQf937pRRXRTpqorsylJxdkf/Z"
)
SVG = b'<svg xmlns="http://www.w3.org/2000/svg" width="16" height="16"><rect width="16" height="16" fill="#1e5ac8"/><circle cx="8" cy="8" r="5" fill="#f0f0f0"/></svg>'
GIF = base64.b64decode("R0lGODlhAQABAIAAAAAAAP///yH5BAEAAAAALAAAAAABAAEAAAIBRAA7")
D = "http://schemas.openxmlformats.org/drawingml/2006/main"
XDR = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
CHART = "http://schemas.openxmlformats.org/drawingml/2006/chart"
TC = "http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments"
EXT = '<extLst><ext uri="{%s}" xmlns:x14="' + X.X14 + '" xmlns:xm="' + X.XM + '">%s</ext></extLst>'


def emf():
    """A header-only EMF (header record plus end-of-file record): a valid, empty, inert metafile."""
    header = struct.pack("<II4i4iIIIIHHIII2i2i", 1, 88, 0, 0, 15, 15, 0, 0, 400, 400, 0x464D4520, 0x10000, 108, 2, 1, 0, 0, 0, 0, 0, 0, 0, 0)
    return header + struct.pack("<IIIII", 14, 20, 0, 16, 20)


def _drawing(book, sh, anchors, rels):
    """Attach a drawing part to a sheet; anchors is the inner XML, rels a Rels for the drawing's relationships."""
    book.add("xl/drawings/drawing1.xml", f'{X.HEAD}<xdr:wsDr xmlns:xdr="{XDR}" xmlns:a="{D}" xmlns:r="{X.R}" xmlns:c="{CHART}">{anchors}</xdr:wsDr>', "drawing")
    book.add("xl/drawings/_rels/drawing1.xml.rels", rels.xml())
    sh.x["drawing"] = f'<drawing r:id="{sh.rels.add("drawing", "../drawings/drawing1.xml")}"/>'


def _from(c, r, to=None):
    m = lambda t, c_, r_: f"<xdr:{t}><xdr:col>{c_}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>{r_}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:{t}>"
    return m("from", c, r) + (m("to", *to) if to else "")


def _pic(i, name, rid, crop="", svg=None):
    blip = f'<a:blip r:embed="{rid}"' + (">" + f'<a:extLst><a:ext uri="{{96DAC541-7B7A-43D3-8B79-37D633B846F1}}"><asvg:svgBlip xmlns:asvg="http://schemas.microsoft.com/office/drawing/2016/SVG/main" r:embed="{svg}"/></a:ext></a:extLst></a:blip>' if svg else "/>")
    return (f'<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="{i + 1}" name="{name}" descr="{name}"/><xdr:cNvPicPr><a:picLocks noChangeAspect="1"/></xdr:cNvPicPr></xdr:nvPicPr>'
            f'<xdr:blipFill>{blip}{crop}<a:stretch><a:fillRect/></a:stretch></xdr:blipFill><xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="609600" cy="609600"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic><xdr:clientData/>')


def images(path):
    b = X.Book(title="Images")
    sh = b.sheet("Images")
    sh.set(1, 1, "Five pictures: one-cell, two-cell (cropped), absolute, SVG with PNG fallback, EMF")
    media = {"image1.png": X.png(24, 24), "image2.jpg": JPEG, "image3.gif": GIF, "image4.png": X.png(16, 16, fg=(200, 90, 30)), "image5.svg": SVG, "image6.emf": emf()}
    for n, d in media.items():
        b.add(f"xl/media/{n}", d)
    rels = X.Rels()
    ids = {n: rels.add("image", f"../media/{n}") for n in media}
    crop = '<a:srcRect l="10000" t="20000" r="10000" b="5000"/>'
    anchors = (f'<xdr:oneCellAnchor>{_from(1, 2)}<xdr:ext cx="609600" cy="609600"/>{_pic(1, "png", ids["image1.png"])}</xdr:oneCellAnchor>'
               f'<xdr:twoCellAnchor editAs="oneCell">{_from(4, 2, (6, 5))}{_pic(2, "jpeg cropped", ids["image2.jpg"], crop)}</xdr:twoCellAnchor>'
               f'<xdr:absoluteAnchor><xdr:pos x="381000" y="1905000"/><xdr:ext cx="609600" cy="609600"/>{_pic(3, "gif", ids["image3.gif"])}</xdr:absoluteAnchor>'
               f'<xdr:oneCellAnchor>{_from(8, 2)}<xdr:ext cx="609600" cy="609600"/>{_pic(4, "svg", ids["image4.png"], svg=ids["image5.svg"])}</xdr:oneCellAnchor>'
               f'<xdr:twoCellAnchor>{_from(1, 12, (3, 15))}{_pic(5, "emf", ids["image6.emf"])}</xdr:twoCellAnchor>')
    _drawing(b, sh, anchors, rels)
    b.write(path)


def _ser(kind, i, cat, val, xcol=None):
    tx = f'<c:tx><c:strRef><c:f>Charts!${"BCDE"[i]}$1</c:f></c:strRef></c:tx>'
    v = f"<c:val><c:numRef><c:f>Charts!${'BCDE'[i]}$2:${'BCDE'[i]}$6</c:f></c:numRef></c:val>"
    c = "<c:cat><c:strRef><c:f>Charts!$A$2:$A$6</c:f></c:strRef></c:cat>"
    if kind == "scatter":
        return f'<c:ser><c:idx val="{i}"/><c:order val="{i}"/>{tx}<c:xVal><c:numRef><c:f>Charts!$B$2:$B$6</c:f></c:numRef></c:xVal><c:yVal><c:numRef><c:f>Charts!$C$2:$C$6</c:f></c:numRef></c:yVal></c:ser>'
    return f'<c:ser><c:idx val="{i}"/><c:order val="{i}"/>{tx}{c}{v}</c:ser>'


def chart_xml(plots):
    axes = '<c:axId val="111"/><c:axId val="222"/>'
    body = ""
    for kind, series in plots:
        s = "".join(_ser(kind, i, 0, 0) for i in series)
        body += {"bar": f'<c:barChart><c:barDir val="col"/><c:grouping val="clustered"/><c:varyColors val="0"/>{s}{axes}</c:barChart>',
                 "line": f'<c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/>{s}<c:marker val="1"/>{axes}</c:lineChart>',
                 "pie": f'<c:pieChart><c:varyColors val="1"/>{s}<c:firstSliceAng val="0"/></c:pieChart>',
                 "scatter": f'<c:scatterChart><c:scatterStyle val="lineMarker"/><c:varyColors val="0"/>{s}{axes}</c:scatterChart>'}[kind]
    if plots[0][0] == "scatter":
        ax = ('<c:valAx><c:axId val="111"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/><c:crossAx val="222"/></c:valAx>'
              '<c:valAx><c:axId val="222"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="l"/><c:crossAx val="111"/></c:valAx>')
    elif plots[0][0] == "pie":
        ax = ""
    else:
        ax = ('<c:catAx><c:axId val="111"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/><c:crossAx val="222"/></c:catAx>'
              '<c:valAx><c:axId val="222"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="l"/><c:crossAx val="111"/></c:valAx>')
    return (f'{X.HEAD}<c:chartSpace xmlns:c="{CHART}" xmlns:a="{D}" xmlns:r="{X.R}"><c:chart><c:autoTitleDeleted val="1"/><c:plotArea><c:layout/>{body}{ax}</c:plotArea>'
            '<c:legend><c:legendPos val="r"/></c:legend><c:plotVisOnly val="1"/></c:chart></c:chartSpace>')


def charts(path):
    b = X.Book(title="Charts")
    sh = b.sheet("Charts")
    sh.row(1, ["Region", "Q1", "Q2", "Q3"])
    for i, r in enumerate([("North", 10, 20, 30), ("South", 5, 15, 25), ("East", 7, 8, 9), ("West", 1, 2, 3), ("Centre", 4, 6, 8)], 2):
        sh.row(i, r)
    kinds = [[("bar", [0, 1])], [("line", [0, 1])], [("pie", [0])], [("scatter", [0])], [("bar", [0]), ("line", [1])]]
    rels = X.Rels()
    anchors = ""
    for n, plots in enumerate(kinds, 1):
        b.add(f"xl/charts/chart{n}.xml", chart_xml(plots), "chart")
        rid = rels.add("chart", f"../charts/chart{n}.xml")
        anchors += (f'<xdr:twoCellAnchor>{_from(5 + (n - 1) % 2 * 8, (n - 1) // 2 * 16, (12 + (n - 1) % 2 * 8, (n - 1) // 2 * 16 + 15))}'
                    f'<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="{n + 1}" name="Chart {n}"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm>'
                    f'<a:graphic><a:graphicData uri="{CHART}"><c:chart r:id="{rid}"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor>')
    _drawing(b, sh, anchors, rels)
    b.write(path)


def _esc(t):
    return t.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")


def cached_chart_xml(kind, title, cats, series, grouping="clustered", legend=True, sheet="Charts"):
    """A chart part shaped like the ones Excel writes (hand-authored to the schema, never saved by Excel): each series with its cell references AND the cached values (`c:strCache`, `c:numCache`) the editor draws read only. series is [(name, [values])]."""
    n = len(cats)

    def ser(i, name, vals):
        col = "BCDEFG"[i]
        tx = f'<c:tx><c:strRef><c:f>{sheet}!${col}$1</c:f><c:strCache><c:ptCount val="1"/><c:pt idx="0"><c:v>{_esc(name)}</c:v></c:pt></c:strCache></c:strRef></c:tx>'
        cat = (f'<c:cat><c:strRef><c:f>{sheet}!$A$2:$A${n + 1}</c:f><c:strCache><c:ptCount val="{n}"/>'
               + "".join(f'<c:pt idx="{k}"><c:v>{_esc(c)}</c:v></c:pt>' for k, c in enumerate(cats)) + "</c:strCache></c:strRef></c:cat>")
        val = (f'<c:val><c:numRef><c:f>{sheet}!${col}$2:${col}${n + 1}</c:f><c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="{len(vals)}"/>'
               + "".join(f'<c:pt idx="{k}"><c:v>{v}</c:v></c:pt>' for k, v in enumerate(vals)) + "</c:numCache></c:numRef></c:val>")
        if kind == "scatter":
            xv = (f'<c:xVal><c:numRef><c:f>{sheet}!$B$2:$B${n + 1}</c:f><c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="{n}"/>'
                  + "".join(f'<c:pt idx="{k}"><c:v>{k + 1}</c:v></c:pt>' for k in range(n)) + "</c:numCache></c:numRef></c:xVal>")
            yv = val.replace("<c:val>", "<c:yVal>").replace("</c:val>", "</c:yVal>")
            return f'<c:ser><c:idx val="{i}"/><c:order val="{i}"/>{tx}{xv}{yv}</c:ser>'
        return f'<c:ser><c:idx val="{i}"/><c:order val="{i}"/>{tx}{cat}{val}</c:ser>'

    sers = "".join(ser(i, name, vals) for i, (name, vals) in enumerate(series))
    axes = '<c:axId val="111"/><c:axId val="222"/>'
    body = {"column": f'<c:barChart><c:barDir val="col"/><c:grouping val="{grouping}"/><c:varyColors val="0"/>{sers}{axes}</c:barChart>',
            "bar": f'<c:barChart><c:barDir val="bar"/><c:grouping val="clustered"/><c:varyColors val="0"/>{sers}{axes}</c:barChart>',
            "line": f'<c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/>{sers}<c:marker val="1"/>{axes}</c:lineChart>',
            "pie": f'<c:pieChart><c:varyColors val="1"/>{sers}<c:firstSliceAng val="0"/></c:pieChart>',
            "scatter": f'<c:scatterChart><c:scatterStyle val="lineMarker"/><c:varyColors val="0"/>{sers}{axes}</c:scatterChart>'}[kind]
    if kind == "pie":
        ax = ""
    elif kind == "scatter":
        ax = ('<c:valAx><c:axId val="111"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/><c:crossAx val="222"/></c:valAx>'
              '<c:valAx><c:axId val="222"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="l"/><c:crossAx val="111"/></c:valAx>')
    else:
        ax = ('<c:catAx><c:axId val="111"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/><c:crossAx val="222"/></c:catAx>'
              '<c:valAx><c:axId val="222"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="l"/><c:crossAx val="111"/></c:valAx>')
    head = (f'<c:title><c:tx><c:rich><a:bodyPr/><a:p><a:r><a:t>{_esc(title)}</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title><c:autoTitleDeleted val="0"/>' if title else '<c:autoTitleDeleted val="1"/>')
    return (f'{X.HEAD}<c:chartSpace xmlns:c="{CHART}" xmlns:a="{D}" xmlns:r="{X.R}"><c:chart>{head}<c:plotArea><c:layout/>{body}{ax}</c:plotArea>'
            + ('<c:legend><c:legendPos val="b"/></c:legend>' if legend else "") + '<c:plotVisOnly val="1"/></c:chart></c:chartSpace>')


def grid_charts(path):
    """Charts drawn read only from their cached values (X11c): a column, a bar, a line and a pie chart hand-authored to the schema, shaped like Excel's (cell references and caches; no chart here was saved by Excel), a column chart whose title and labels are not ASCII (drawn: the text is laid over the picture), a column chart whose cells were changed after it was saved (the chart shows what it was saved with), and the ones that stay placeholders: a scatter chart, a stacked column chart, a column chart of 100 categories and 4 series (over the paint budget) and one with no cached values."""
    b = X.Book(title="Grid charts")
    sh = b.sheet("Charts")
    sh.row(1, ["Quarter", "North", "South"])
    # (the cells of the first chart say 120, 180...: the chart was saved with 12, 18...)
    for i, r in enumerate([("Q1", 120, 80), ("Q2", 180, 95), ("Q3", 90, 60), ("Q4", 140, 110)], 2):
        sh.row(i, r)
    quarters = ["Q1", "Q2", "Q3", "Q4"]
    months = ["Jan", "Feb", "Mar", "Apr", "May", "Jun"]
    many = [f"C{i}" for i in range(1, 101)]
    charts_ = [
        ("Quarterly sales", cached_chart_xml("column", "Quarterly sales", quarters, [("North", [12, 18, 9, 14]), ("South", [8, 9.5, 6, 11])]), "Quarterly sales by region, as saved in the file"),
        ("Revenue by region", cached_chart_xml("bar", "Revenue by region", ["North", "South", "East", "West"], [("Revenue", [40, 25, 32, 18])], legend=False), "Revenue by region"),
        ("Monthly trend", cached_chart_xml("line", "Monthly trend", months, [("Visits", [5, 7, 6, 9, 12, 11]), ("Orders", [1, 2, 2, 3, 5, 4])]), "Monthly visits and orders"),
        ("Market share", cached_chart_xml("pie", "Market share", ["Alpha", "Beta", "Gamma", "Delta"], [("Share", [45, 25, 20, 10])]), "Market share by product"),
        ("Umsaetze", cached_chart_xml("column", "Ums\u00e4tze in \u20ac (\u65e5\u672c)", ["Z\u00fcrich", "Gen\u00e8ve", "K\u00f6ln"], [("\u00dcberschuss", [3, 5, 4])], legend=False), "Chart with labels that are not ASCII"),
        ("Scatter", cached_chart_xml("scatter", "Scatter", quarters, [("Points", [3, 1, 4, 2])], legend=False), "A scatter chart: not drawn"),
        ("Stacked", cached_chart_xml("column", "Stacked", quarters, [("North", [3, 1, 4, 2]), ("South", [1, 2, 3, 4])], grouping="stacked"), "A stacked column chart: not drawn"),
        ("Heavy", cached_chart_xml("column", "Heavy", many, [(f"S{k}", [(i * 7 + k * 3) % 23 + 1 for i in range(100)]) for k in range(4)]), "A chart of 400 points: over the paint budget"),
        ("No cache", chart_xml([("bar", [0, 1])]), "A chart with no cached values"),
    ]
    rels = X.Rels()
    anchors = ""
    for n, (name, xml, descr) in enumerate(charts_, 1):
        b.add(f"xl/charts/chart{n}.xml", xml, "chart")
        rid = rels.add("chart", f"../charts/chart{n}.xml")
        col, row = 4 + (n - 1) % 2 * 6, (n - 1) // 2 * 15
        anchors += (f'<xdr:twoCellAnchor>{_from(col, row, (col + 5, row + 14))}'
                    f'<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="{n + 1}" name="{name}" descr="{descr}"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm>'
                    f'<a:graphic><a:graphicData uri="{CHART}"><c:chart r:id="{rid}"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor>')
    _drawing(b, sh, anchors, rels)
    b.write(path)


SVG_SCRIPT = (b'<svg xmlns="http://www.w3.org/2000/svg" width="24" height="24"><script>window.__spindleSvgScriptRan = true;</script>'
              b'<rect width="24" height="24" fill="#c83c1e"/><circle cx="12" cy="12" r="7" fill="#f0f0f0"/></svg>')


def _shape(i, name, text=None, box=False, prst="rect"):
    body = f'<xdr:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>{text}</a:t></a:r></a:p></xdr:txBody>' if text else ""
    return (f'<xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="{i + 1}" name="{name}" descr="{name} (shape)"/><xdr:cNvSpPr{" txBox=\"1\"" if box else ""}/></xdr:nvSpPr>'
            f'<xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1219200" cy="609600"/></a:xfrm><a:prstGeom prst="{prst}"><a:avLst/></a:prstGeom></xdr:spPr>{body}</xdr:sp><xdr:clientData/>')


def grid_objects(path):
    """One sheet with the objects S16 draws and moves: pictures (PNG one-cell, cropped JPEG two-cell, a PNG with an SVG that holds a script as its svgBlip extension (the form Excel writes), an EMF placeholder, a GIF absolute), a chart, a shape and a text box."""
    b = X.Book(title="Grid objects")
    sh = sample(b.sheet("Grid"))
    sh.set(1, 6, "Objects on the grid: pictures are drawn, the chart, the shape and the text box are placeholders")
    media = {"image1.png": X.png(32, 32), "image2.jpg": JPEG, "image3.svg": SVG_SCRIPT, "image4.emf": emf(), "image5.gif": GIF, "image6.png": X.png(24, 24, fg=(200, 60, 30))}
    for n, d in media.items():
        b.add(f"xl/media/{n}", d)
    # (the chart helper names the sheet of the charts fixture: this sheet is called Grid)
    b.add("xl/charts/chart1.xml", chart_xml([("bar", [0, 1])]).replace("Charts!", "Grid!"), "chart")
    rels = X.Rels()
    ids = {n: rels.add("image", f"../media/{n}") for n in media}
    chart = rels.add("chart", "../charts/chart1.xml")
    crop = '<a:srcRect l="10000" t="20000" r="10000" b="5000"/>'
    frame = (f'<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="20" name="Sales chart" descr="Sales by region"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm>'
             f'<a:graphic><a:graphicData uri="{CHART}"><c:chart r:id="{chart}"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/>')
    anchors = (f'<xdr:oneCellAnchor>{_from(1, 8)}<xdr:ext cx="304800" cy="304800"/>{_pic(1, "Red square", ids["image1.png"])}</xdr:oneCellAnchor>'
               f'<xdr:twoCellAnchor editAs="oneCell">{_from(3, 8, (5, 11))}{_pic(2, "Cropped photo", ids["image2.jpg"], crop)}</xdr:twoCellAnchor>'
               f'<xdr:oneCellAnchor>{_from(6, 8)}<xdr:ext cx="304800" cy="304800"/>{_pic(3, "Hostile SVG", ids["image6.png"], svg=ids["image3.svg"])}</xdr:oneCellAnchor>'
               f'<xdr:twoCellAnchor>{_from(8, 8, (10, 11))}{_pic(4, "Metafile", ids["image4.emf"])}</xdr:twoCellAnchor>'
               f'<xdr:absoluteAnchor><xdr:pos x="3810000" y="3810000"/><xdr:ext cx="304800" cy="304800"/>{_pic(5, "Corner GIF", ids["image5.gif"])}</xdr:absoluteAnchor>'
               f'<xdr:twoCellAnchor>{_from(1, 13, (6, 25))}{frame}</xdr:twoCellAnchor>'
               f'<xdr:twoCellAnchor editAs="absolute">{_from(7, 13, (9, 16))}{_shape(30, "Callout", "Look here", prst="wedgeRectCallout")}</xdr:twoCellAnchor>'
               f'<xdr:twoCellAnchor>{_from(7, 18, (10, 21))}{_shape(31, "Note box", "A text box", box=True)}</xdr:twoCellAnchor>')
    _drawing(b, sh, anchors, rels)
    b.write(path)


def grid_hostile_svg(path):
    """Eight pictures whose primary blip is an SVG (a hostile file can do what Excel never does): one with a script and a nested PNG as a data URL, one that writes `url(data:image/png...)` with character references in the text of a style, two that hide a nested PNG between a comment and a text that hold `xmlns="` (what a pattern that removed namespace declarations once ate), one with a blur filter over a huge box (cost), one that chains 300 clip paths and uses the last in 300 rects (review 6: about 300 x 300 clips, 9 to 19 s in Chrome), one that sets a dash array in a style attribute, and a plain one (drawn)."""
    b = X.Book(title="Hostile SVG")
    sh = b.sheet("Hostile")
    sh.set(1, 1, "Eight pictures whose image is an SVG: the seven that run a script, load a nested image, cost more than their size or are not purely graphical are placeholders, the plain one is drawn")
    nested = base64.b64encode(X.png(8, 8, fg=(200, 20, 20))).decode()
    ns = 'xmlns="http://www.w3.org/2000/svg" width="24" height="24"'
    media = {
        "image1.svg": (f'<svg {ns} xmlns:xlink="http://www.w3.org/1999/xlink"><script>window.__spindleSvgScriptRan = true;</script>'
                       f'<image width="24" height="24" xlink:href="data:image/png;base64,{nested}"/></svg>').encode(),
        "image2.svg": (f'<svg {ns}><style>svg{{background:&#117;rl(&#100;ata:image/png;base64,{nested})}}</style><rect width="24" height="24" fill="#c83c1e"/></svg>').encode(),
        "image3.svg": f'<svg {ns}><rect width="24" height="24" fill="#1e5ac8"/><circle cx="12" cy="12" r="7" fill="#f0f0f0"/></svg>'.encode(),
        "image4.svg": f'<svg {ns}><!-- xmlns=" --><image width="24" height="24" href=\'data:image/png;base64,{nested}\'/><!-- " --></svg>'.encode(),
        "image5.svg": (f'<svg {ns}><desc>xmlns="</desc><style>a{{background:url(data:image/png;base64,{nested})}}</style><desc>"</desc><rect width="24" height="24" fill="#c83c1e"/></svg>').encode(),
        "image6.svg": f'<svg {ns}><filter id="f"><feGaussianBlur stdDeviation="100000"/></filter><rect width="9999999" height="9999999" filter="url(#f)"/></svg>'.encode(),
        # a chain of 300 clip paths (each clipped by the one before) and 300 rects that use the last: the cost is the product (9 to 19 s in Chrome at 46 KB)
        "image7.svg": (f'<svg {ns} viewBox="0 0 3000 3000">'
                       + "".join(f'<clipPath id="c{i}"' + (f' clip-path="url(#c{i - 1})"' if i else "") + f'><circle cx="1500" cy="1500" r="1499.00{i}"/></clipPath>' for i in range(300))
                       + '<rect width="3000" height="3000" clip-path="url(#c299)"/>' * 300 + '</svg>').encode(),
        # the rule "no dash array" written in a style attribute, where it was not checked
        "image8.svg": f'<svg {ns}><path d="M0 12L24 12" style="stroke-dasharray:0.0004;stroke-width:40;stroke-linecap:round" stroke="#c83c1e"/></svg>'.encode(),
    }
    for n, d in media.items():
        b.add(f"xl/media/{n}", d)
    rels = X.Rels()
    ids = {n: rels.add("image", f"../media/{n}") for n in media}
    anchors = "".join(f'<xdr:oneCellAnchor>{_from(1, 3 + 3 * i)}<xdr:ext cx="304800" cy="304800"/>{_pic(i + 1, name, ids[f"image{i + 1}.svg"])}</xdr:oneCellAnchor>'
                      for i, name in enumerate(["Script SVG", "Entity SVG", "Plain SVG", "Comment SVG", "Text SVG", "Filter SVG", "Clip chain SVG", "Style dash SVG"]))
    _drawing(b, sh, anchors, rels)
    b.write(path)


def grid_svg_budget(path):
    """The paint budget of an SVG (S16 review 8) and the objects a file hides: a plain SVG logo (drawn), an SVG of 1,500 shapes that inherit one gradient, anchored at 1200 x 800 px (over the budget of one picture: a placeholder, told as xlsx.images.svgOverBudget once for the part), the same part again at 100 x 100 px (also over: a paint is charged as a quarter of a megapixel at least, 41,148 units of 60), and a picture, a chart and a shape that the file hides (hidden on their properties: kept, hidden, told on import and on export)."""
    b = X.Book(title="SVG paint budget")
    sh = sample(b.sheet("Budget"))
    sh.set(1, 6, "A heavy SVG is a placeholder at a large box and at a small one (a paint is charged as a quarter of a megapixel at least); a plain logo is drawn; a hidden picture, chart and shape are kept")
    logo = b'<svg xmlns="http://www.w3.org/2000/svg" width="24" height="24"><rect width="24" height="24" fill="#1e5ac8"/><circle cx="12" cy="12" r="7" fill="#f0f0f0"/></svg>'
    heavy = ('<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 1000 1000"><defs><linearGradient id="g"><stop offset="0" stop-color="#c83c1e"/><stop offset="1" stop-color="#1e5ac8"/></linearGradient></defs>'
             '<g fill="url(#g)">' + '<rect x="0" y="0" width="1000" height="1000"/>' * 1500 + '</g></svg>').encode()
    media = {"image1.svg": logo, "image2.svg": heavy, "image3.png": X.png(24, 24)}
    for n, d in media.items():
        b.add(f"xl/media/{n}", d)
    b.add("xl/charts/chart1.xml", chart_xml([("bar", [0, 1])]).replace("Charts!", "Budget!"), "chart")
    rels = X.Rels()
    ids = {n: rels.add("image", f"../media/{n}") for n in media}
    chart = rels.add("chart", "../charts/chart1.xml")
    hide = lambda xml: xml.replace("<xdr:cNvPr ", '<xdr:cNvPr hidden="1" ', 1)
    frame = (f'<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr hidden="1" id="20" name="Hidden chart" descr="Hidden chart"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm>'
             f'<a:graphic><a:graphicData uri="{CHART}"><c:chart r:id="{chart}"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/>')
    px = 9525
    anchors = (f'<xdr:oneCellAnchor>{_from(1, 8)}<xdr:ext cx="{24 * px}" cy="{24 * px}"/>{_pic(1, "Plain logo", ids["image1.svg"])}</xdr:oneCellAnchor>'
               f'<xdr:oneCellAnchor>{_from(3, 8)}<xdr:ext cx="{1200 * px}" cy="{800 * px}"/>{_pic(2, "Heavy chart", ids["image2.svg"])}</xdr:oneCellAnchor>'
               f'<xdr:oneCellAnchor>{_from(1, 60)}<xdr:ext cx="{100 * px}" cy="{100 * px}"/>{_pic(3, "Heavy chart, small", ids["image2.svg"])}</xdr:oneCellAnchor>'
               f'<xdr:oneCellAnchor>{_from(6, 60)}<xdr:ext cx="{24 * px}" cy="{24 * px}"/>{hide(_pic(4, "Hidden picture", ids["image3.png"]))}</xdr:oneCellAnchor>'
               f'<xdr:twoCellAnchor>{_from(8, 60, (10, 63))}{frame}</xdr:twoCellAnchor>'
               f'<xdr:twoCellAnchor>{_from(12, 60, (14, 63))}{hide(_shape(30, "Hidden callout", "Not shown"))}</xdr:twoCellAnchor>')
    _drawing(b, sh, anchors, rels)
    b.write(path)


def grid_svg_gradient(path):
    """The gradients the paint budget refuses (S-FIO-36 follow-up): a plain SVG logo with a gradient fill of two stops (drawn), a logo with a gradient of three stops, a logo whose stroke is a gradient, and a logo with a gradient fill and a plain stroke (drawn): the two refused ones are placeholders told as xlsx.images.svgOverBudget once for each part on import and on export, saved back as the file had them."""
    b = X.Book(title="SVG gradients")
    sh = sample(b.sheet("Gradients"))
    sh.set(1, 6, "A gradient fill of two stops is drawn; a gradient of three stops or more, and a gradient for a stroke, are placeholders (kept, not drawn)")
    head = '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 100 100" width="96" height="96"><defs><linearGradient id="g">'
    two = '<stop offset="0" stop-color="#c83c1e"/><stop offset="1" stop-color="#1e5ac8"/>'
    three = '<stop offset="0" stop-color="#c83c1e"/><stop offset="0.5" stop-color="#f0c81e"/><stop offset="1" stop-color="#1e5ac8"/>'
    media = {
        "image1.svg": (head + two + '</linearGradient></defs><rect width="100" height="100" fill="url(#g)"/></svg>').encode(),
        "image2.svg": (head + three + '</linearGradient></defs><rect width="100" height="100" fill="url(#g)"/></svg>').encode(),
        "image3.svg": (head + two + '</linearGradient></defs><rect x="5" y="5" width="90" height="90" fill="none" stroke="url(#g)" stroke-width="8"/></svg>').encode(),
        "image4.svg": (head + two + '</linearGradient></defs><rect x="5" y="5" width="90" height="90" fill="url(#g)" stroke="#000" stroke-width="2"/></svg>').encode(),
    }
    for n, d in media.items():
        b.add(f"xl/media/{n}", d)
    rels = X.Rels()
    ids = {n: rels.add("image", f"../media/{n}") for n in media}
    px = 9525
    names = ["Gradient of two stops", "Gradient of three stops", "Gradient stroke", "Gradient fill, plain stroke"]
    anchors = "".join(f'<xdr:oneCellAnchor>{_from(1 + 3 * i, 8)}<xdr:ext cx="{96 * px}" cy="{96 * px}"/>{_pic(i + 1, names[i], ids[n])}</xdr:oneCellAnchor>' for i, n in enumerate(media))
    _drawing(b, sh, anchors, rels)
    b.write(path)


VML = ('<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel"><o:shapelayout v:ext="edit"><o:idmap v:ext="edit" data="1"/></o:shapelayout>'
       '<v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202" path="m,l,21600r21600,l21600,xe"><v:stroke joinstyle="miter"/><v:path gradientshapeok="t" o:connecttype="rect"/></v:shapetype>%s</xml>')
VSHAPE = ('<v:shape id="_x0000_s%d" type="#_x0000_t202" style="position:absolute;margin-left:80pt;margin-top:%dpt;width:108pt;height:60pt;z-index:%d;visibility:hidden" fillcolor="#ffffe1" o:insetmode="auto">'
          '<v:fill color2="#ffffe1"/><v:shadow on="t" color="black" obscured="t"/><v:path o:connecttype="none"/><v:textbox style="mso-direction-alt:auto"><div style="text-align:left"></div></v:textbox>'
          '<x:ClientData ObjectType="Note"><x:MoveWithCells/><x:SizeWithCells/><x:Anchor>2, 15, %d, 10, 4, 15, %d, 4</x:Anchor><x:AutoFill>False</x:AutoFill><x:Row>%d</x:Row><x:Column>0</x:Column></x:ClientData></v:shape>')


def comments(path):
    b = X.Book(title="Comments")
    sh = sample(b.sheet("Notes"))
    guid = "{5A6A8F52-3C1D-4E0B-9D55-0A1B2C3D4E01}"
    notes = [("A2", "Reviewer One", "Plain note on the first region."), ("B3", "Reviewer Two", "Second note, with <markup> & an ampersand."), ("C4", "tc={5A6A8F52-3C1D-4E0B-9D55-0A1B2C3D4E01}", "[Threaded comment]\n\nYour version of Excel allows you to read this threaded comment; however, any edits to it will get removed if the file is opened in a newer version of Excel.\n\nComment:\n    Please confirm this figure.\nReply:\n    Confirmed.\n")]
    authors = ["Reviewer One", "Reviewer Two", "tc={5A6A8F52-3C1D-4E0B-9D55-0A1B2C3D4E01}"]
    cm = "".join(f'<comment ref="{r}" authorId="{authors.index(a)}"><text><t xml:space="preserve">{X.esc(t)}</t></text></comment>' for r, a, t in notes)
    b.add("xl/comments1.xml", f'{X.HEAD}<comments xmlns="{X.M}"><authors>{"".join(f"<author>{a}</author>" for a in authors)}</authors><commentList>{cm}</commentList></comments>', "comments")
    b.add("xl/drawings/vmlDrawing1.vml", X.HEAD + VML % "".join(VSHAPE % (1025 + i, 10 + 20 * i, i + 1, r_, r_ + 3, r_) for i, r_ in enumerate([1, 2, 3])))
    sh.x["legacyDrawing"] = f'<legacyDrawing r:id="{sh.rels.add("vmlDrawing", "../drawings/vmlDrawing1.vml")}"/>'
    sh.rels.add("comments", "../comments1.xml")
    b.add("xl/threadedComments/threadedComment1.xml",
          f'{X.HEAD}<ThreadedComments xmlns="{TC}"><threadedComment ref="C4" dT="2026-01-15T09:00:00.00" personId="{{00000000-0000-0000-0000-000000000001}}" id="{guid}"><text>Please confirm this figure.</text></threadedComment>'
          f'<threadedComment ref="C4" dT="2026-01-15T09:30:00.00" personId="{{00000000-0000-0000-0000-000000000002}}" id="{{5A6A8F52-3C1D-4E0B-9D55-0A1B2C3D4E02}}" parentId="{guid}"><text>Confirmed.</text></threadedComment></ThreadedComments>',
          "application/vnd.ms-excel.threadedcomments+xml")
    sh.rels.add("http://schemas.microsoft.com/office/2017/10/relationships/threadedComment", "../threadedComments/threadedComment1.xml")
    b.add("xl/persons/person.xml", f'{X.HEAD}<personList xmlns="{TC}" xmlns:x="{X.M}"><person displayName="Reviewer One" id="{{00000000-0000-0000-0000-000000000001}}" userId="reviewer.one" providerId="None"/>'
          '<person displayName="Reviewer Two" id="{00000000-0000-0000-0000-000000000002}" userId="reviewer.two" providerId="None"/></personList>', "application/vnd.ms-excel.person+xml")
    b.wbrels.add("http://schemas.microsoft.com/office/2017/10/relationships/person", "persons/person.xml")
    b.write(path)


def links(path):
    b = X.Book(title="Hyperlinks")
    sh = b.sheet("Links")
    other = b.sheet("Targets")
    other.row(1, ["Target sheet", "Value"])
    other.row(2, ["Total", 42])
    b.names = ['<definedName name="Total">Targets!$B$2</definedName>']
    sh.set(1, 1, "Kind").set(1, 2, "Link")
    hl = []
    n = [1]

    def add(kind, target=None, loc=None, tip="fixture link", ref=None, text=None, merge=None):
        n[0] += 1
        r = n[0]
        sh.set(r, 1, kind).set(r, 2, text if text is not None else f"{kind} link")
        at = ref or f"B{r}"
        attrs = f'ref="{at}"'
        if target is not None:
            attrs += f' r:id="{sh.rels.add("hyperlink", target, external=True)}"'
        if loc is not None:
            attrs += f' location="{X.esc(loc)}"' + ' display="Back to top"'
        if tip:
            attrs += f' tooltip="{tip}"'
        hl.append(f"<hyperlink {attrs}/>")
        return r

    add("https", "https://example.com/spindle-fixture")
    add("mailto", "mailto:someone@example.com?subject=Fixture")
    add("internal", loc="Links!A1")
    add("javascript", "javascript:alert(1)")
    add("tel", "tel:+4930123456", tip=None)
    add("file", "file:///etc/passwd")
    add("relative", "docs/readme.pdf")
    add("leading-space", X.Raw(" javascript:alert(2)"))
    add("tab", X.Raw("java&#9;script:alert(3)"))
    add("mixed-case", "JaVaScRiPt:alert(4)")
    add("percent", "javascript%3Aalert(5)")
    add("data", "data:text/html,<script>alert(6)</script>")
    add("too-long", "https://example.com/" + "a" * 2100)
    r = add("formula", "https://example.com/formula")
    sh.set(r, 2, ("f", 'A%d&" link"' % r, f"formula link", ""))
    add("other-sheet", loc="Targets!B2")
    add("name", loc="Total", tip=None)
    add("missing-sheet", loc="Nowhere!A1")
    add("missing-name", loc="NoSuchName", tip=None)
    r = add("merged", "https://example.com/merged", ref=f"B{n[0] + 1}:C{n[0] + 1}")
    sh.x["mergeCells"] = f'<mergeCells count="1"><mergeCell ref="B{r}:C{r}"/></mergeCells>'
    r = add("range", "https://example.com/range", ref=f"B{n[0] + 1}:B{n[0] + 2}")
    sh.set(r + 1, 2, "range link second cell")
    n[0] += 1
    r = add("duplicate", "https://example.com/first")
    hl.append(f'<hyperlink ref="B{r}" r:id="{sh.rels.add("hyperlink", "https://example.com/second", external=True)}"/>')
    add("tel-spaced", "tel:+49 30 123 456", tip=None)
    sh.x["hyperlinks"] = f"<hyperlinks>{''.join(hl)}</hyperlinks>"
    b.write(path)


def tables(path):
    b = X.Book(title="Tables")
    sh = b.sheet("Tables")
    sh.row(1, ["Region", "Q1", "Q2", "Q3", "Total"])
    for i, r in enumerate([("North", 10, 20, 30), ("South", 5, 15, 25), ("East", 7, 8, 9), ("West", 1, 2, 3)], 2):
        sh.row(i, r)
        sh.set(i, 5, ("f", "Sales[[#This Row],[Q1]]+Sales[[#This Row],[Q2]]+Sales[[#This Row],[Q3]]", sum(r[1:]), ""))
    sh.set(6, 1, "Total")
    for c, v in zip(range(2, 6), (23, 45, 67, 135)):
        sh.set(6, c, ("f", f"SUBTOTAL(109,Sales[{['Q1', 'Q2', 'Q3', 'Total'][c - 2]}])", v, ""))
    sh.set(8, 1, "Sum of Q1").set(8, 2, ("f", "SUM(Sales[Q1])", 23, ""))
    cols = '<tableColumn id="1" name="Region" totalsRowLabel="Total"/>' + "".join(f'<tableColumn id="{i}" name="Q{i - 1}" totalsRowFunction="sum"/>' for i in (2, 3, 4))
    cols += '<tableColumn id="5" name="Total" totalsRowFunction="sum"><calculatedColumnFormula>Sales[[#This Row],[Q1]]+Sales[[#This Row],[Q2]]+Sales[[#This Row],[Q3]]</calculatedColumnFormula></tableColumn>'
    b.add("xl/tables/table1.xml", f'{X.HEAD}<table xmlns="{X.M}" id="1" name="Sales" displayName="Sales" ref="A1:E6" totalsRowCount="1"><autoFilter ref="A1:E5"/><tableColumns count="5">{cols}</tableColumns>'
          '<tableStyleInfo name="TableStyleMedium9" showFirstColumn="0" showLastColumn="0" showRowStripes="1" showColumnStripes="0"/></table>', "table")
    sh.x["tableParts"] = f'<tableParts count="1"><tablePart r:id="{sh.rels.add("table", "../tables/table1.xml")}"/></tableParts>'
    b.write(path)


def filters_sort(path):
    b = X.Book(title="Filters and sort")
    st = b.styles
    date = st.xf(fmt="yyyy-mm-dd")
    sh = b.sheet("Filters")
    sh.row(1, ["Region", "Q1", "Q2", "Q3"])
    for i, r in enumerate([("North", 10, 20, 30), ("East", 7, 8, 9), ("South", 5, 15, 25), ("Centre", 4, 6, 8), ("West", 1, 2, 3)], 2):
        sh.row(i, r)
    for r in (4, 5, 6):
        sh.rowattrs[r] = 'hidden="1"'
    sh.x["autoFilter"] = ('<autoFilter ref="A1:D6"><filterColumn colId="0"><filters><filter val="North"/><filter val="East"/></filters></filterColumn>'
                          '<filterColumn colId="1"><customFilters><customFilter operator="greaterThan" val="4"/></customFilters></filterColumn>'
                          '<sortState ref="A2:D6"><sortCondition descending="1" ref="B2:B6"/></sortState></autoFilter>')
    # the filters the editor evaluates; the file hid the rows they hide, and one row by hand (row 9: it passes both filters)
    rc = b.sheet("Recomputed")
    rc.row(1, ["Name", "Qty", "Note"])
    rows = [("Apple", 5), ("Banana", 2), ("Avocado", 9), ("Cherry", 7), ("apricot", 4), ("Blueberry", 8), ("Almond", 1), ("Apple pie", 6), ("Aloe", 8)]
    for i, (nme, q) in enumerate(rows, 2):
        rc.set(i, 1, nme).set(i, 2, q)
    # (rows 3, 5, 7 and 8 fail "begins with A" or "Qty >= 3 and <= 9"; row 9 is hidden by hand: it passes)
    for r in (3, 5, 7, 8, 9):
        rc.rowattrs[r] = 'hidden="1"'
    rc.x["autoFilter"] = ('<autoFilter ref="A1:C10"><filterColumn colId="0"><customFilters><customFilter val="A*"/></customFilters></filterColumn>'
                          '<filterColumn colId="1"><customFilters and="1"><customFilter operator="greaterThanOrEqual" val="3"/><customFilter operator="lessThanOrEqual" val="9"/></customFilters></filterColumn>'
                          '<sortState ref="A2:C10"><sortCondition ref="B2:B10"/></sortState></autoFilter>')
    # criteria the editor keeps and does not evaluate: top 10, a date group, a dynamic rule, a colour, an icon; with a sort by colour
    ex = b.sheet("Extras")
    ex.row(1, ["Item", "Score", "Day", "Rule", "Colour", "Icon", "Open"])
    for i in range(2, 10):
        ex.set(i, 1, f"item {i}").set(i, 2, i * 3).set(i, 3, 45000 + i, date).set(i, 4, i).set(i, 5, i).set(i, 6, i).set(i, 7, "yes" if i % 2 else "")
    for r in (3, 5, 7):
        ex.rowattrs[r] = 'hidden="1"'
    ex.x["autoFilter"] = ('<autoFilter ref="A1:G9">'
                          '<filterColumn colId="1"><top10 val="5"/></filterColumn>'
                          '<filterColumn colId="2"><filters><dateGroupItem year="2023" month="3" dateTimeGrouping="month"/></filters></filterColumn>'
                          '<filterColumn colId="3"><dynamicFilter type="aboveAverage"/></filterColumn>'
                          '<filterColumn colId="4"><colorFilter dxfId="0"/></filterColumn>'
                          '<filterColumn colId="5"><iconFilter iconSet="3Arrows" iconId="1"/></filterColumn>'
                          '<filterColumn colId="6"><filters blank="1"><filter val="yes"/></filters></filterColumn>'
                          '<sortState ref="A2:G9"><sortCondition ref="B2:B9" sortBy="cellColor" dxfId="0"/></sortState></autoFilter>')
    # a sort the file records with no filter (sheet-level sortState)
    so = b.sheet("Sorted")
    so.row(1, ["Name", "Rank"])
    for i, (nme, q) in enumerate([("c", 3), ("b", 2), ("a", 1)], 2):
        so.set(i, 1, nme).set(i, 2, q)
    so.x["sortState"] = '<sortState ref="A2:B4"><sortCondition descending="1" ref="A2:A4"/></sortState>'
    # value lists name what the cells SHOW (1.50 for 1.5 in 0.00, 25%, a dd/mm/yyyy date, a currency), not the stored number; the file hid the rows they hide
    fm = b.sheet("Formatted")
    fixed, pct, day, cur = st.xf(fmt="0.00"), st.xf(fmt="0%"), st.xf(fmt="dd/mm/yyyy"), st.xf(fmt='"$"#,##0.00')
    fm.row(1, ["Amount", "Share", "Day", "Price"])
    for i, (a, p_, d, c) in enumerate([(1.5, 0.25, 45658, 1234.5), (2, 0.5, 45659, 10), (1.5, 0.25, 45658, 1234.5), (1.5, 0.5, 45658, 1234.5), (1.5, 0.25, 45660, 1234.5)], 2):
        fm.set(i, 1, a, fixed).set(i, 2, p_, pct).set(i, 3, d, day).set(i, 4, c, cur)
    # (rows 3, 5 and 6 fail one of the lists; rows 2 and 4 show 1.50, 25%, 01/01/2025 and $1,234.50)
    for r in (3, 5, 6):
        fm.rowattrs[r] = 'hidden="1"'
    fm.x["autoFilter"] = ('<autoFilter ref="A1:D6"><filterColumn colId="0"><filters><filter val="1.50"/></filters></filterColumn>'
                          '<filterColumn colId="1"><filters><filter val="25%"/></filters></filterColumn>'
                          '<filterColumn colId="2"><filters><filter val="01/01/2025"/></filters></filterColumn>'
                          '<filterColumn colId="3"><filters><filter val="$1,234.50"/></filters></filterColumn></autoFilter>')
    b.names = ['<definedName name="_xlnm._FilterDatabase" localSheetId="0" hidden="1">Filters!$A$1:$D$6</definedName>']
    b.write(path)


def filters_colour(path):
    b = X.Book(title="Filters and sorts by colour")
    st = b.styles
    red, green = st.xf(fill=st.solid("FF0000")), st.xf(fill=st.solid("00B050"))
    blue = st.xf(font='<font><sz val="11"/><color rgb="FF0000FF"/><name val="Calibri"/></font>')
    # the colours the filters and the sorts name are differential formats of the file's styles (a `dxfId` points to one): a fill, and a font colour
    fill_dxf = st.dxf('<fill><patternFill patternType="solid"><fgColor rgb="FFFF0000"/><bgColor rgb="FFFF0000"/></patternFill></fill>')
    font_dxf = st.dxf('<font><color rgb="FF0000FF"/></font>')
    sh = b.sheet("By colour")
    sh.row(1, ["Name", "Status", "Score", "Note"])
    # (rows 3, 5 and 7 are the rows the file hid: not a red fill in Status, or not a blue font in Note)
    for i, (nme, fill, score, note) in enumerate([("North", red, 10, True), ("East", green, 7, True), ("South", red, 5, True), ("Centre", red, 4, False), ("West", red, 1, True), ("Far", green, 9, False)], 2):
        sh.set(i, 1, nme).set(i, 2, "Red" if fill == red else "Green", fill).set(i, 3, score)
        sh.set(i, 4, "note", blue if note else 0)
    for r in (3, 5, 7):
        sh.rowattrs[r] = 'hidden="1"'
    sh.x["autoFilter"] = ('<autoFilter ref="A1:D7">'
                          f'<filterColumn colId="1"><colorFilter dxfId="{fill_dxf}"/></filterColumn>'
                          f'<filterColumn colId="3"><colorFilter cellColor="0" dxfId="{font_dxf}"/></filterColumn>'
                          f'<sortState ref="A2:D7"><sortCondition ref="B2:B7" sortBy="cellColor" dxfId="{fill_dxf}"/>'
                          f'<sortCondition descending="1" ref="D2:D7" sortBy="fontColor" dxfId="{font_dxf}"/></sortState></autoFilter>')
    # a sort with no filter (sheet-level sortState) by an icon and by a custom list, case sensitive
    so = b.sheet("By icon and list")
    so.row(1, ["Level", "Rank"])
    for i, (lvl, q) in enumerate([("Low", 3), ("High", 2), ("Medium", 1)], 2):
        so.set(i, 1, lvl).set(i, 2, q)
    so.x["sortState"] = ('<sortState caseSensitive="1" ref="A2:B4"><sortCondition ref="B2:B4" sortBy="icon" iconSet="3Arrows" iconId="0"/>'
                         '<sortCondition descending="1" ref="A2:A4" customList="High,Medium,Low"/></sortState>')
    b.write(path)


def filters_icons_x14(path):
    b = X.Book(title="Filters by the icon sets of Excel 2010")
    # filters by the icon sets of Excel 2010 (3Stars, 3Triangles, 5Boxes) and NoIcons ("No icon set"; iconId 0 and a record to be ignored: [MS-XLSX] CT_IconFilter, "If iconSet is 'NoIcons', this value MUST be 0 and this record does not specify a filter and MUST be ignored."), in the form [MS-XLSX] 2.2.4 gives: an mc:AlternateContent in the filterColumn, its Choice
    # Requiring the x14 namespace with the x14 iconFilter, its Fallback customFilters. HAND-AUTHORED from that text and the schema (sml-2009-9-main.xsd), NOT saved by Excel
    # (what the Fallback holds is this fixture's choice); beside a base iconFilter by a set of ECMA-376 (3Arrows). The file hid rows 4 and 6.
    ic = b.sheet("Icons 2010")
    ic.row(1, ["Item", "Stars", "Triangles", "Boxes", "Arrows", "No icon"])
    for i in range(2, 8):
        ic.set(i, 1, f"item {i}").set(i, 2, i).set(i, 3, i).set(i, 4, i).set(i, 5, i).set(i, 6, i)
    for r in (4, 6):
        ic.rowattrs[r] = 'hidden="1"'
    MC, X14 = "http://schemas.openxmlformats.org/markup-compatibility/2006", "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"

    def x14_icon(col, name, icon_id):
        return (f'<filterColumn colId="{col}"><mc:AlternateContent xmlns:mc="{MC}" xmlns:x14="{X14}"><mc:Choice Requires="x14"><x14:iconFilter iconSet="{name}" iconId="{icon_id}"/></mc:Choice>'
                '<mc:Fallback><customFilters><customFilter operator="notEqual" val=""/></customFilters></mc:Fallback></mc:AlternateContent></filterColumn>')
    ic.x["autoFilter"] = ('<autoFilter ref="A1:F7">' + x14_icon(1, "3Stars", 2) + x14_icon(2, "3Triangles", 0) + x14_icon(3, "5Boxes", 4)
                          + '<filterColumn colId="4"><iconFilter iconSet="3Arrows" iconId="1"/></filterColumn>' + x14_icon(5, "NoIcons", 0) + '</autoFilter>')
    b.write(path)


def pivots_slicers(path):
    b = X.Book(title="Pivot table and slicer")
    data = b.sheet("Data")
    data.row(1, ["Region", "Product", "Units", "Sales"])
    rows = [("North", "Pen", 3, 30), ("South", "Pen", 2, 20), ("North", "Ink", 1, 15), ("East", "Pen", 9, 90), ("South", "Ink", 4, 60)]
    for i, r in enumerate(rows, 2):
        data.row(i, r)
    pv = b.sheet("Pivot")
    pv.set(1, 1, "Sales by region")
    regions, products = ["East", "North", "South"], ["Ink", "Pen"]
    b.add("xl/pivotCache/pivotCacheDefinition1.xml",
          f'{X.HEAD}<pivotCacheDefinition xmlns="{X.M}" xmlns:r="{X.R}" r:id="rId1" refreshOnLoad="1" refreshedBy="Fixture" refreshedDate="46037" createdVersion="6" refreshedVersion="6" minRefreshableVersion="3" recordCount="5">'
          '<cacheSource type="worksheet"><worksheetSource ref="A1:D6" sheet="Data"/></cacheSource><cacheFields count="4">'
          f'<cacheField name="Region" numFmtId="0"><sharedItems count="3">{"".join(f"<s v=\"{r}\"/>" for r in regions)}</sharedItems></cacheField>'
          f'<cacheField name="Product" numFmtId="0"><sharedItems count="2">{"".join(f"<s v=\"{p}\"/>" for p in products)}</sharedItems></cacheField>'
          '<cacheField name="Units" numFmtId="0"><sharedItems containsSemiMixedTypes="0" containsString="0" containsNumber="1" containsInteger="1" minValue="1" maxValue="9"/></cacheField>'
          '<cacheField name="Sales" numFmtId="0"><sharedItems containsSemiMixedTypes="0" containsString="0" containsNumber="1" containsInteger="1" minValue="15" maxValue="90"/></cacheField></cacheFields></pivotCacheDefinition>',
          X.SS + "pivotCacheDefinition+xml")
    recs = "".join(f'<r><x v="{regions.index(r[0])}"/><x v="{products.index(r[1])}"/><n v="{r[2]}"/><n v="{r[3]}"/></r>' for r in rows)
    b.add("xl/pivotCache/pivotCacheRecords1.xml", f'{X.HEAD}<pivotCacheRecords xmlns="{X.M}" count="5">{recs}</pivotCacheRecords>', X.SS + "pivotCacheRecords+xml")
    cr = X.Rels()
    cr.add("pivotCacheRecords", "pivotCacheRecords1.xml")
    b.add("xl/pivotCache/_rels/pivotCacheDefinition1.xml.rels", cr.xml())
    b.add("xl/pivotTables/pivotTable1.xml",
          f'{X.HEAD}<pivotTableDefinition xmlns="{X.M}" name="PivotTable1" cacheId="1" applyNumberFormats="0" applyBorderFormats="0" applyFontFormats="0" applyPatternFormats="0" applyAlignmentFormats="0" applyWidthHeightFormats="1" dataCaption="Values" updatedVersion="6" minRefreshableVersion="3" useAutoFormatting="1" itemPrintTitles="1" createdVersion="6" indent="0" outline="1" outlineData="1" multipleFieldFilters="0">'
          '<location ref="A3:B7" firstHeaderRow="1" firstDataRow="1" firstDataCol="1"/><pivotFields count="4"><pivotField axis="axisRow" showAll="0"><items count="4"><item x="0"/><item x="1"/><item x="2"/><item t="default"/></items></pivotField>'
          '<pivotField showAll="0"/><pivotField showAll="0"/><pivotField dataField="1" showAll="0"/></pivotFields><rowFields count="1"><field x="0"/></rowFields>'
          '<rowItems count="4"><i><x/></i><i><x v="1"/></i><i><x v="2"/></i><i t="grand"><x/></i></rowItems><colItems count="1"><i/></colItems>'
          '<dataFields count="1"><dataField name="Sum of Sales" fld="3" baseField="0" baseItem="0"/></dataFields><pivotTableStyleInfo name="PivotStyleLight16" showRowHeaders="1" showColHeaders="1" showRowStripes="0" showColStripes="0" showLastColumn="1"/></pivotTableDefinition>',
          X.SS + "pivotTable+xml")
    pr = X.Rels()
    pr.add("pivotCacheDefinition", "../pivotCache/pivotCacheDefinition1.xml")
    b.add("xl/pivotTables/_rels/pivotTable1.xml.rels", pr.xml())
    pv.rels.add("pivotTable", "../pivotTables/pivotTable1.xml")
    cache_rid = b.wbrels.add("pivotCacheDefinition", "pivotCache/pivotCacheDefinition1.xml")
    b.wb["pivotCaches"] = f'<pivotCaches><pivotCache cacheId="1" r:id="{cache_rid}"/></pivotCaches>'
    S = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/slicer"
    b.add("xl/slicerCaches/slicerCache1.xml", f'{X.HEAD}<slicerCacheDefinition xmlns="{S}" name="Slicer_Region" sourceName="Region"><pivotTables><pivotTable tabId="2" name="PivotTable1"/></pivotTables>'
          '<data><tabular pivotCacheId="1"><items count="3"><i x="0" s="1"/><i x="1" s="1"/><i x="2" s="1"/></items></tabular></data></slicerCacheDefinition>', "application/vnd.ms-excel.slicerCache+xml")
    b.add("xl/slicers/slicer1.xml", f'{X.HEAD}<slicers xmlns="{S}"><slicer name="Region" cache="Slicer_Region" caption="Region" rowHeight="241300"/></slicers>', "application/vnd.ms-excel.slicer+xml")
    sc = b.wbrels.add("http://schemas.microsoft.com/office/2007/relationships/slicerCache", "slicerCaches/slicerCache1.xml")
    b.wb["extLst"] = EXT % ("BBE1A952-AA13-448e-AADC-164F8A28A991", f'<x14:slicerCaches xmlns:x14="{X.X14}"><x14:slicerCache r:id="{sc}"/></x14:slicerCaches>')
    b.names = ['<definedName name="Slicer_Region">#N/A</definedName>']
    pv.x["extLst"] = EXT % ("A8765BA9-456A-4dab-B4F3-ACF838C121DE", f'<x14:slicerList><x14:slicer r:id="{pv.rels.add("http://schemas.microsoft.com/office/2007/relationships/slicer", "../slicers/slicer1.xml")}"/></x14:slicerList>')
    b.write(path)


def sparklines(path):
    b = X.Book(title="Sparklines")
    sh = b.sheet("Sparks")
    sh.row(1, ["Region", "Q1", "Q2", "Q3", "Q4", "Trend", "Column"])
    for i, r in enumerate([("North", 10, 20, 15, 30), ("South", 5, -15, 25, 10), ("East", 7, 8, 9, 6)], 2):
        sh.row(i, r)
    def group(kind, col):
        c = "".join(f'<x14:color{n} rgb="FF{v}"/>' for n, v in [("Series", "376092"), ("Negative", "D00000"), ("Axis", "000000"), ("Markers", "D00000"), ("First", "D00000"), ("Last", "D00000"), ("High", "D00000"), ("Low", "D00000")])
        items = "".join(f"<x14:sparkline><xm:f>Sparks!B{r}:E{r}</xm:f><xm:sqref>{col}{r}</xm:sqref></x14:sparkline>" for r in (2, 3, 4))
        return f'<x14:sparklineGroup {kind}displayEmptyCellsAs="gap" markers="1" high="1" low="1">{c}<x14:sparklines>{items}</x14:sparklines></x14:sparklineGroup>'
    sh.x["extLst"] = EXT % ("05C60535-1F16-4fd2-B633-F4F36F0B64E0", "<x14:sparklineGroups>" + group("", "F") + group('type="column" ', "G") + "</x14:sparklineGroups>")
    b.write(path)


def x14_cf(path):
    b = X.Book(title="Conditional formatting x14")
    sh = b.sheet("CFx14")
    sh.row(1, ["Bar", "Icons"])
    for i, v in enumerate([-5, 3, 8, -2, 10], 2):
        sh.set(i, 1, v).set(i, 2, v * 3)
    ids = ("{E1B1C2D3-0001-4A00-8000-000000000001}", "{E1B1C2D3-0002-4A00-8000-000000000002}")
    sh.x["conditionalFormatting"] = (
        f'<conditionalFormatting sqref="A2:A6"><cfRule type="dataBar" priority="1"><dataBar><cfvo type="min"/><cfvo type="max"/><color rgb="FF638EC6"/></dataBar><extLst><ext uri="{{B025F937-C7B1-47D3-B67F-A62EFF666E3E}}" xmlns:x14="{X.X14}"><x14:id>{ids[0]}</x14:id></ext></extLst></cfRule></conditionalFormatting>'
        f'<conditionalFormatting sqref="B2:B6"><cfRule type="iconSet" priority="2"><iconSet iconSet="3Arrows"><cfvo type="percent" val="0"/><cfvo type="percent" val="33"/><cfvo type="percent" val="67"/></iconSet><extLst><ext uri="{{B025F937-C7B1-47D3-B67F-A62EFF666E3E}}" xmlns:x14="{X.X14}"><x14:id>{ids[1]}</x14:id></ext></extLst></cfRule></conditionalFormatting>')
    bar = f'<x14:conditionalFormatting><x14:cfRule type="dataBar" id="{ids[0]}"><x14:dataBar minLength="0" maxLength="100" gradient="0" negativeBarColorSameAsPositive="0"><x14:cfvo type="autoMin"/><x14:cfvo type="autoMax"/><x14:negativeFillColor rgb="FFFF0000"/><x14:axisColor rgb="FF000000"/></x14:dataBar></x14:cfRule><xm:sqref>A2:A6</xm:sqref></x14:conditionalFormatting>'
    icons = (f'<x14:conditionalFormatting><x14:cfRule type="iconSet" priority="2" id="{ids[1]}"><x14:iconSet iconSet="3Arrows" custom="1"><x14:cfvo type="percent"><xm:f>0</xm:f></x14:cfvo><x14:cfvo type="percent"><xm:f>33</xm:f></x14:cfvo><x14:cfvo type="percent"><xm:f>67</xm:f></x14:cfvo>'
             '<x14:cfIcon iconSet="3Flags" iconId="0"/><x14:cfIcon iconSet="3Flags" iconId="1"/><x14:cfIcon iconSet="3Flags" iconId="2"/></x14:iconSet></x14:cfRule><xm:sqref>B2:B6</xm:sqref></x14:conditionalFormatting>')
    sh.x["extLst"] = EXT % ("78C0D931-6437-407d-A8EE-F0AAD7539E65", f"<x14:conditionalFormattings>{bar}{icons}</x14:conditionalFormattings>")
    b.write(path)


def legacy_hash(pw):
    h = 0
    for ch in reversed(pw):
        h = (((h >> 14) & 1) | ((h << 1) & 0x7FFF)) ^ ord(ch)
    h = ((h >> 14) & 1) | ((h << 1) & 0x7FFF)
    return "%04X" % (h ^ len(pw) ^ 0xCE4B)


def sha512_hash(pw, salt, spin=100000):
    h = hashlib.sha512(salt + pw.encode("utf-16-le")).digest()
    for i in range(spin):
        h = hashlib.sha512(h + struct.pack("<I", i)).digest()
    return base64.b64encode(h).decode()


def protection(path):
    b = X.Book(title="Protection")
    unlocked = b.styles.xf(prot='<protection locked="0"/>', fmt="0.00")
    salt = bytes(range(16))
    kinds = [("Legacy hash", f'<sheetProtection password="{legacy_hash("spindle")}" sheet="1" objects="1" scenarios="1" formatCells="0" selectLockedCells="1"/>'),
             ("SHA-512 hash", f'<sheetProtection algorithmName="SHA-512" hashValue="{sha512_hash("spindle", salt)}" saltValue="{base64.b64encode(salt).decode()}" spinCount="100000" sheet="1" objects="1" scenarios="1"/>'),
             ("No password", '<sheetProtection sheet="1" objects="1" scenarios="1" insertRows="0" sort="0"/>')]
    for n, xml in kinds:
        sh = b.sheet(n)
        sh.set(1, 1, "Locked cell").set(2, 1, 5, unlocked).set(2, 2, "unlocked input")
        sh.x["sheetProtection"] = xml
    b.wb["protection"] = '<workbookProtection lockStructure="1"/>'
    b.write(path)


def print_setup(path):
    b = X.Book(title="Print setup")
    sh = sample(b.sheet("Print"))
    sh.x["sheetPr"] = '<sheetPr><pageSetUpPr fitToPage="1"/></sheetPr>'
    sh.x["printOptions"] = '<printOptions horizontalCentered="1" gridLines="1"/>'
    sh.x["pageMargins"] = '<pageMargins left="0.5" right="0.5" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>'
    sh.x["pageSetup"] = '<pageSetup paperSize="9" orientation="landscape" fitToWidth="1" fitToHeight="0"/>'
    sh.x["headerFooter"] = '<headerFooter><oddHeader>&amp;C&amp;"Calibri,Bold"Quarterly figures</oddHeader><oddFooter>&amp;LPage &amp;P of &amp;N&amp;R&amp;D</oddFooter></headerFooter>'
    sh.x["rowBreaks"] = '<rowBreaks count="1" manualBreakCount="1"><brk id="3" max="16383" man="1"/></rowBreaks>'
    sh.x["colBreaks"] = '<colBreaks count="1" manualBreakCount="1"><brk id="2" max="1048575" man="1"/></colBreaks>'
    b.names = ['<definedName name="_xlnm.Print_Area" localSheetId="0">Print!$A$1:$D$6</definedName>', '<definedName name="_xlnm.Print_Titles" localSheetId="0">Print!$1:$1</definedName>']
    b.write(path)


def rich_text(path):
    b = X.Book(title="Rich text")
    sh = b.sheet("Rich")
    runs = ('<si><r><t xml:space="preserve">plain </t></r><r><rPr><b/><sz val="11"/><color rgb="FFFF0000"/><rFont val="Calibri"/><family val="2"/></rPr><t>bold red</t></r>'
            '<r><rPr><i/><u/><sz val="14"/><color theme="1"/><rFont val="Cambria"/><family val="1"/></rPr><t xml:space="preserve"> italic underlined</t></r><r><rPr><vertAlign val="superscript"/><sz val="11"/><rFont val="Calibri"/></rPr><t>2</t></r></si>')
    sh.set(1, 1, runs).set(2, 1, "plain text for contrast")
    sh.set(3, 1, ("raw", '<is><r><rPr><b/><sz val="11"/><rFont val="Calibri"/></rPr><t>inline bold</t></r><r><t xml:space="preserve"> and plain</t></r></is>'), t="inlineStr")
    b.write(path)


def macro_enabled(path):
    b = X.Book(title="Macro-enabled workbook")
    b.ext_ct["workbook"] = "application/vnd.ms-excel.sheet.macroEnabled.main+xml"
    sample(b.sheet("Macros"))
    b.add("xl/vbaProject.bin", b"SPINDLE-FIXTURE-INERT-DUMMY: not an OLE file and not VBA; it only exercises macro-part handling.\n")
    b.wbrels.add("http://schemas.microsoft.com/office/2006/relationships/vbaProject", "vbaProject.bin")
    b.write(path)
