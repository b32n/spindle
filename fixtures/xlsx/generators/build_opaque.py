"""Content the editor keeps as written (S15): custom XML, form controls, an embedded object, ignored errors, custom views; and a file whose kept content is hostile."""
import xlsxbuilder as X
from build_core import sample

VML_NS = 'xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel"'
VML_TYPE = "application/vnd.openxmlformats-officedocument.vmlDrawing"


def _vml(shape_id, kind):
    """A legacy VML drawing with one shape (a button or a picture object): the part that holds the shapes of form controls and OLE objects."""
    return (f'<xml {VML_NS}><o:shapelayout v:ext="edit"><o:idmap v:ext="edit" data="1"/></o:shapelayout>'
            f'<v:shapetype id="_x0000_t201" coordsize="21600,21600" o:spt="201" path="m,l,21600r21600,l21600,xe"><v:stroke joinstyle="miter"/><v:path shadowok="f" o:extrusionok="f" strokeok="f" fillok="f" o:connecttype="rect"/></v:shapetype>'
            f'<v:shape id="_x0000_s{shape_id}" type="#_x0000_t201" style="position:absolute;margin-left:10pt;margin-top:10pt;width:80pt;height:24pt;z-index:1" fillcolor="buttonFace"><x:ClientData ObjectType="{kind}">'
            '<x:Anchor>1, 15, 1, 5, 3, 15, 3, 5</x:Anchor><x:AutoFill>False</x:AutoFill></x:ClientData></v:shape></xml>')


def opaque_extras(path):
    b = X.Book(title="Kept content")
    # a sheet with a form control: the legacy drawing that holds its shape, the controls element and the control's properties
    ctl = sample(b.sheet("Controls"))
    ctl.parts["xl/drawings/vmlDrawing1.vml"] = (_vml(1025, "Button"), VML_TYPE)
    ctl.parts["xl/ctrlProps/ctrlProp1.xml"] = (f'{X.HEAD}<formControlPr xmlns="{X.M}" objectType="Button" lockText="1"/>', "application/vnd.ms-excel.controlproperties+xml")
    ctl.x["legacyDrawing"] = f'<legacyDrawing r:id="{ctl.rels.add("vmlDrawing", "../drawings/vmlDrawing1.vml")}"/>'
    ctl.x["controls"] = f'<controls><control shapeId="1025" r:id="{ctl.rels.add("http://schemas.openxmlformats.org/officeDocument/2006/relationships/ctrlProp", "../ctrlProps/ctrlProp1.xml")}" name="Button 1"/></controls>'
    # a sheet with an embedded object (an inert eight-byte blob, never opened)
    emb = sample(b.sheet("Embedded"))
    emb.parts["xl/drawings/vmlDrawing2.vml"] = (_vml(2049, "Pict"), VML_TYPE)
    emb.parts["xl/embeddings/oleObject1.bin"] = (b"SPINDLE\x00", "application/vnd.openxmlformats-officedocument.oleObject")
    emb.x["legacyDrawing"] = f'<legacyDrawing r:id="{emb.rels.add("vmlDrawing", "../drawings/vmlDrawing2.vml")}"/>'
    emb.x["oleObjects"] = f'<oleObjects><oleObject progId="Package" shapeId="2049" r:id="{emb.rels.add("oleObject", "../embeddings/oleObject1.bin")}"/></oleObjects>'
    # a sheet with ignored errors, a protected range, a phonetic setting and a custom view
    misc = sample(b.sheet("Misc"))
    misc.x["protectedRanges"] = '<protectedRanges><protectedRange sqref="A2:B3" name="Inputs"/></protectedRanges>'
    misc.x["customSheetViews"] = '<customSheetViews><customSheetView guid="{11111111-2222-3333-4444-555555555555}" scale="85"><selection activeCell="B2" sqref="B2"/></customSheetView></customSheetViews>'
    misc.x["phoneticPr"] = '<phoneticPr fontId="0" type="noConversion"/>'
    misc.x["ignoredErrors"] = '<ignoredErrors><ignoredError sqref="A2:B3" numberStoredAsText="1"/><ignoredError sqref="D5 F6:G7" formula="1" unlockedFormula="1"/></ignoredErrors>'
    b.wb["oleSize"] = '<oleSize ref="A1:D6"/>'
    b.wb["customWorkbookViews"] = '<customWorkbookViews><customWorkbookView name="Wide" guid="{11111111-2222-3333-4444-555555555555}" windowWidth="20000" windowHeight="10000" activeSheetId="3"/></customWorkbookViews>'
    # custom XML: an item, its properties part and the relationships between them and from the workbook
    b.add("customXml/item1.xml", f'{X.HEAD}<spindle xmlns="urn:spindle:fixture"><note>custom XML kept as written</note></spindle>', "application/xml")
    b.add("customXml/itemProps1.xml", f'{X.HEAD}<ds:datastoreItem xmlns:ds="http://schemas.openxmlformats.org/officeDocument/2006/customXml" ds:itemID="{{AAAAAAAA-BBBB-CCCC-DDDD-EEEEEEEEEEEE}}"><ds:schemaRefs/></ds:datastoreItem>', "application/vnd.openxmlformats-officedocument.customXmlProperties+xml")
    item_rels = X.Rels()
    item_rels.add("customXmlProps", "itemProps1.xml")
    b.add("customXml/_rels/item1.xml.rels", item_rels.xml())
    b.wbrels.add("customXml", "../customXml/item1.xml")
    b.write(path)


def hostile(path):
    """Kept content that must not be kept: each sheet's element fails in its own way; none of it stops the workbook from opening."""
    b = X.Book(title="Hostile kept content")
    drawing = lambda extra="": f'{X.HEAD}<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:r="{X.R}"/>{extra}'
    # a drawing whose link is a script address
    s1 = sample(b.sheet("Script link"))
    b.add("xl/drawings/drawing1.xml", drawing(), "drawing")
    links = X.Rels()
    links.add("hyperlink", "javascript:alert(1)", True)
    b.add("xl/drawings/_rels/drawing1.xml.rels", links.xml())
    s1.x["drawing"] = f'<drawing r:id="{s1.rels.add("drawing", "../drawings/drawing1.xml")}"/>'
    # a table that needs a data connection (a query table), which is never kept
    s2 = sample(b.sheet("Query table"))
    b.add("xl/tables/table1.xml", f'{X.HEAD}<table xmlns="{X.M}" id="1" name="Q" displayName="Q" ref="A1:B2"><tableColumns count="2"><tableColumn id="1" name="a"/><tableColumn id="2" name="b"/></tableColumns></table>', "table")
    trels = X.Rels()
    trels.add("queryTable", "../queryTables/queryTable1.xml")
    b.add("xl/tables/_rels/table1.xml.rels", trels.xml())
    b.add("xl/queryTables/queryTable1.xml", f'{X.HEAD}<queryTable xmlns="{X.M}" name="Q" connectionId="1"/>', X.SS + "queryTable+xml")
    s2.x["tableParts"] = f'<tableParts count="1"><tablePart r:id="{s2.rels.add("table", "../tables/table1.xml")}"/></tableParts>'
    # one drawing named by two sheets: the first keeps it, the second is told
    for n in ("Shared drawing A", "Shared drawing B"):
        sh = sample(b.sheet(n))
        sh.x["drawing"] = f'<drawing r:id="{sh.rels.add("drawing", "../drawings/shared.xml")}"/>'
    b.add("xl/drawings/shared.xml", drawing(), "drawing")
    # an ActiveX control
    s5 = sample(b.sheet("ActiveX"))
    s5.x["controls"] = f'<controls><control shapeId="1" r:id="{s5.rels.add("http://schemas.openxmlformats.org/officeDocument/2006/relationships/control", "../activeX/activeX1.xml")}" name="Box"/></controls>'
    b.add("xl/activeX/activeX1.xml", f'{X.HEAD}<ocx:ocx xmlns:ocx="http://schemas.microsoft.com/office/2006/activeX"/>', "application/vnd.ms-office.activeX+xml")
    # a pivot table whose cache is not XML, and a chart nothing names
    s6 = sample(b.sheet("Broken pivot"))
    b.add("xl/pivotTables/pivotTable1.xml", f'{X.HEAD}<pivotTableDefinition xmlns="{X.M}" name="P" cacheId="1"/>', X.SS + "pivotTable+xml")
    prels = X.Rels()
    prels.add("pivotCacheDefinition", "../pivotCache/pivotCacheDefinition1.xml")
    b.add("xl/pivotTables/_rels/pivotTable1.xml.rels", prels.xml())
    s6.rels.add("pivotTable", "../pivotTables/pivotTable1.xml")
    b.add("xl/pivotCache/pivotCacheDefinition1.xml", "<pivotCacheDefinition", X.SS + "pivotCacheDefinition+xml")
    b.wb["pivotCaches"] = f'<pivotCaches><pivotCache cacheId="1" r:id="{b.wbrels.add("pivotCacheDefinition", "pivotCache/pivotCacheDefinition1.xml")}"/></pivotCaches>'
    b.add("xl/charts/chart9.xml", f'{X.HEAD}<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"/>', "chart")
    b.write(path)
