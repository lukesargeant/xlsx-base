"""Write .xlsx test fixtures shaped like Excel's own output.

Standard library only. Run from anywhere:

    python3 engine/tests/fixtures/make_fixtures.py

Each formula cell carries a cached value (<v>), as Excel saves them, so tests
can compare xlsx-base's recalculated results with the file's.
"""

import os
import zipfile

HERE = os.path.dirname(os.path.abspath(__file__))
SOURCE = open(os.path.abspath(__file__)).read()
MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG = "http://schemas.openxmlformats.org/package/2006/relationships"

CONTENT_TYPES = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/><Override PartName="/xl/calcChain.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.calcChain+xml"/></Types>"""

ROOT_RELS = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="{PKG}"><Relationship Id="rId1" Type="{REL}/officeDocument" Target="xl/workbook.xml"/></Relationships>"""


def workbook(sheets, defined_names="", active_tab=None):
    entries = "".join(
        f'<sheet name="{name}" sheetId="{i + 1}" r:id="rId{i + 1}"/>' for i, name in enumerate(sheets)
    )
    view = f'<workbookView activeTab="{active_tab}"/>' if active_tab is not None else "<workbookView/>"
    names = f"<definedNames>{defined_names}</definedNames>" if defined_names else ""
    return f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="{MAIN}" xmlns:r="{REL}"><bookViews>{view}</bookViews><sheets>{entries}</sheets>{names}<calcPr calcId="191029"/></workbook>"""


def workbook_rels(sheet_targets, shared_strings_target="sharedStrings.xml"):
    rels = "".join(
        f'<Relationship Id="rId{i + 1}" Type="{REL}/worksheet" Target="{t}"/>' for i, t in enumerate(sheet_targets)
    )
    n = len(sheet_targets)
    rels += f'<Relationship Id="rId{n + 1}" Type="{REL}/sharedStrings" Target="{shared_strings_target}"/>'
    rels += f'<Relationship Id="rId{n + 2}" Type="{REL}/styles" Target="styles.xml"/>'
    rels += f'<Relationship Id="rId{n + 3}" Type="{REL}/calcChain" Target="calcChain.xml"/>'
    return f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="{PKG}">{rels}</Relationships>"""


def sheet(rows_xml):
    return f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="{MAIN}" xmlns:r="{REL}"><sheetViews><sheetView workbookViewId="0"/></sheetViews><sheetFormatPr defaultRowHeight="15"/><sheetData>{rows_xml}</sheetData><pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/></worksheet>"""


# Cell style index -> number format, as Excel stores them. cellStyleXfs comes
# first and must be ignored: cells index into cellXfs only.
STYLES = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="{MAIN}"><numFmts count="2"><numFmt numFmtId="164" formatCode="#,##0.00;[Red]\\(#,##0.00\\)"/><numFmt numFmtId="165" formatCode="&quot;Due &quot;d\\ mmm"/></numFmts><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="1"><fill><patternFill patternType="none"/></fill></fills><borders count="1"><border/></borders><cellStyleXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/><xf numFmtId="9" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="6"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="4" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/><xf numFmtId="14" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/><xf numFmtId="10" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/><xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/><xf numFmtId="165" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/></cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>"""


def write(name, parts):
    path = os.path.join(HERE, name)
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for part, body in parts.items():
            z.writestr(part, body)
    print("wrote", path)


def excel_style():
    strings = [
        "Item", "Cost", "Qty", "Total",          # 0-3
        "Tent", "Lantern", "Stove",               # 4-6
        None,                                      # 7: rich text, written below
        "007",                                     # 8: text that looks like a number
        "  padded",                                # 9: leading spaces kept
        "Total",                                   # 10
    ]
    sis = []
    for s in strings:
        if s is None:
            sis.append('<si><r><rPr><b/></rPr><t xml:space="preserve">Hello </t></r><r><t>world</t></r>'
                       '<rPh sb="0" eb="1"><t>IGNORED</t></rPh></si>')
        elif s != s.strip():
            sis.append(f'<si><t xml:space="preserve">{s}</t></si>')
        else:
            sis.append(f"<si><t>{s}</t></si>")
    shared = f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<sst xmlns="{MAIN}" count="{len(sis)}" uniqueCount="{len(sis)}">{"".join(sis)}</sst>'

    rows = [
        '<row r="1" spans="1:4"><c r="A1" t="s"><v>0</v></c><c r="B1" t="s"><v>1</v></c><c r="C1" t="s"><v>2</v></c><c r="D1" t="s"><v>3</v></c></row>',
        # Shared formula: D2 is the master for D2:D4.
        '<row r="2" spans="1:7"><c r="A2" t="s"><v>4</v></c><c r="B2" s="1"><v>120</v></c><c r="C2"><v>1</v></c><c r="D2"><f t="shared" ref="D2:D4" si="0">B2*C2</f><v>120</v></c>'
        '<c r="E2" s="2"><v>46343</v></c><c r="F2" s="3"><v>0.125</v></c><c r="G2" s="4"><v>-1234.5</v></c><c r="H2" s="5"><f>E2+3</f><v>46346</v></c></row>',
        '<row r="3" spans="1:4"><c r="A3" t="s"><v>5</v></c><c r="B3"><v>24.5</v></c><c r="C3"><v>2</v></c><c r="D3"><f t="shared" si="0"/><v>49</v></c></row>',
        '<row r="4" spans="1:4"><c r="A4" t="s"><v>6</v></c><c r="B4"><v>35</v></c><c r="C4"><v>1</v></c><c r="D4"><f t="shared" si="0"/><v>35</v></c></row>',
        '<row r="5" spans="1:4"><c r="A5" t="s"><v>10</v></c><c r="B5"><f>SUM(B2:B4)</f><v>179.5</v></c><c r="C5" s="1"/><c r="D5"><f>SUM(D2:D4)</f><v>204</v></c></row>',
        '<row r="6"><c r="A6" t="b"><v>1</v></c><c r="B6" t="e"><v>#N/A</v></c><c r="C6" t="e"><f>1/0</f><v>#DIV/0!</v></c></row>',
        '<row r="7"><c r="A7" t="s"><v>7</v></c></row>',
        '<row r="8"><c r="A8" t="inlineStr"><is><t>Inline &amp; escaped</t></is></c></row>',
        '<row r="9"><c r="A9" t="s"><v>8</v></c><c r="B9" t="s"><v>9</v></c></row>',
        '<row r="10"><c r="A10" t="str"><f>A1&amp;"!"</f><v>Item!</v></c><c r="B10" t="str"><f>_xlfn.CONCAT("a","b")</f><v>ab</v></c></row>',
        '<row r="11"><c r="A11"><v>0.1</v></c><c r="B11"><v>1.0000000000000001E-3</v></c><c r="C11"><f>A11+B11</f><v>0.101</v></c></row>',
        # Cells without r: positions follow on from the row and previous cell.
        '<row><c><v>1</v></c><c><v>2</v></c><c><f>A12+B12</f><v>3</v></c></row>',
        '<row r="14"><c r="C14" t="str"><f>IF(B2&gt;100,"big","small")</f><v>big</v></c></row>',
    ]
    write("excel_style.xlsx", {
        "[Content_Types].xml": CONTENT_TYPES,
        "_rels/.rels": ROOT_RELS,
        # A print area scoped to Notes (by index) and a workbook-level name into Budget.
        "xl/workbook.xml": workbook(
            ["Budget", "Notes"],
            defined_names='<definedName name="_xlnm.Print_Area" localSheetId="1">Notes!$A$1:$B$2</definedName>'
            '<definedName name="Rate">Budget!$F$2</definedName>',
            active_tab=1,
        ),
        # One target relative, one absolute, as different producers write them.
        "xl/_rels/workbook.xml.rels": workbook_rels(["worksheets/sheet1.xml", "/xl/worksheets/sheet2.xml"]),
        "xl/worksheets/sheet1.xml": sheet("".join(rows)),
        # Reads a total on the other sheet.
        "xl/worksheets/sheet2.xml": sheet('<row r="1"><c r="A1"><v>42</v></c><c r="B1"><f>Budget!B5*2</f><v>359</v></c></row>'),
        "xl/sharedStrings.xml": shared,
        "xl/styles.xml": STYLES,
        # Excel's cache of formula order; must be dropped when formulas come or go.
        "xl/calcChain.xml": f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<calcChain xmlns="{MAIN}">'
        '<c r="D2" i="1"/><c r="D3"/><c r="D4"/><c r="B5"/><c r="D5"/><c r="C6"/><c r="A10"/><c r="B10"/>'
        '<c r="C11"/><c r="C12"/><c r="C14"/><c r="H2"/><c r="B1" i="2"/></calcChain>',
    })


def rows_20k():
    """20,000 rows x 4 columns with a per-row formula and running totals."""
    rows = []
    for r in range(1, 20_001):
        qty, price = r % 7 + 1, (r % 13) * 1.5
        total = qty * price
        rows.append(
            f'<row r="{r}"><c r="A{r}"><v>{qty}</v></c><c r="B{r}"><v>{price}</v></c>'
            f'<c r="C{r}"><f>A{r}*B{r}</f><v>{total}</v></c>'
            f'<c r="D{r}"><f>C{r}+{"D" + str(r - 1) if r > 1 else "0"}</f></c></row>'
        )
    write("rows_20k.xlsx", {
        "[Content_Types].xml": CONTENT_TYPES,
        "_rels/.rels": ROOT_RELS,
        "xl/workbook.xml": workbook(["Data"]),
        # No styles part at all: some producers omit it.
        "xl/_rels/workbook.xml.rels": workbook_rels(["worksheets/sheet1.xml"])
        .replace(f'<Relationship Id="rId3" Type="{REL}/styles" Target="styles.xml"/>', "")
        .replace(f'<Relationship Id="rId4" Type="{REL}/calcChain" Target="calcChain.xml"/>', ""),
        "xl/worksheets/sheet1.xml": sheet("".join(rows)),
        "xl/sharedStrings.xml": f'<sst xmlns="{MAIN}" count="0" uniqueCount="0"/>',
    })


def layout():
    """Sheet features that name cells outside sheetData: column widths, the
    selection, merged cells, conditional formatting, validation, a link, and
    defined names. Inserting and deleting rows and columns must move them."""
    def inline(r, t):
        return f'<c r="{r}" t="inlineStr"><is><t>{t}</t></is></c>'
    plan = (
        f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<worksheet xmlns="{MAIN}" xmlns:r="{REL}">'
        '<dimension ref="A1:D6"/>'
        '<sheetViews><sheetView workbookViewId="0"><selection activeCell="B4" sqref="B4:C5"/></sheetView></sheetViews>'
        '<sheetFormatPr defaultRowHeight="15"/>'
        '<cols><col min="1" max="1" width="20" customWidth="1"/><col min="3" max="4" width="12" customWidth="1"/></cols>'
        '<sheetData>'
        f'<row r="1" spans="1:4" ht="30" customHeight="1">{inline("A1", "Header")}</row>'
        '<row r="2" spans="1:4"><c r="A2"><v>10</v></c><c r="B2"><v>20</v></c><c r="C2"><f>A2+B2</f><v>30</v></c></row>'
        '<row r="3" spans="1:4"><c r="A3"><v>30</v></c><c r="B3"><v>40</v></c><c r="C3"><f>A3+B3</f><v>70</v></c></row>'
        '<row r="4" spans="1:4" ht="20" customHeight="1"><c r="A4"><f>SUM(A2:A3)</f><v>40</v></c><c r="B4"><f>SUM(B2:B3)</f><v>60</v></c></row>'
        f'<row r="5" spans="1:4">{inline("A5", "link")}</row>'
        '<row r="6" spans="1:4"><c r="D6"><v>5</v></c></row>'
        '</sheetData>'
        '<mergeCells count="2"><mergeCell ref="A1:D1"/><mergeCell ref="A6:B6"/></mergeCells>'
        '<conditionalFormatting sqref="C2:C3"><cfRule type="expression" priority="1"><formula>B2&gt;$D$6</formula></cfRule></conditionalFormatting>'
        '<dataValidations count="1"><dataValidation type="whole" allowBlank="1" showErrorMessage="1" sqref="A2:A3">'
        '<formula1>0</formula1><formula2>$D$6*100</formula2></dataValidation></dataValidations>'
        '<hyperlinks><hyperlink ref="A5" location="Plan!A1" display="link"/></hyperlinks>'
        '<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/></worksheet>'
    )
    write("layout.xlsx", {
        "[Content_Types].xml": CONTENT_TYPES,
        "_rels/.rels": ROOT_RELS,
        "xl/workbook.xml": workbook(
            ["Plan", "Ref"],
            defined_names='<definedName name="_xlnm.Print_Area" localSheetId="0">Plan!$A$1:$D$6</definedName>'
            '<definedName name="Totals">Plan!$C$2:$C$3</definedName>',
        ),
        "xl/_rels/workbook.xml.rels": workbook_rels(["worksheets/sheet1.xml", "worksheets/sheet2.xml"]),
        "xl/worksheets/sheet1.xml": plan,
        "xl/worksheets/sheet2.xml": sheet('<row r="1"><c r="A1"><f>Plan!C3</f><v>70</v></c></row>'
                                          '<row r="2"><c r="A2"><f>SUM(Plan!A2:A3)</f><v>40</v></c></row>'),
        "xl/sharedStrings.xml": f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<sst xmlns="{MAIN}" count="0" uniqueCount="0"/>',
        "xl/styles.xml": STYLES,
        "xl/calcChain.xml": f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<calcChain xmlns="{MAIN}">'
        '<c r="C2" i="1"/><c r="C3"/><c r="A4"/><c r="B4"/><c r="A1" i="2"/><c r="A2"/></calcChain>',
    })

def unsupported():
    """Formulas using a function xlsx-base doesn't have (SUMX2PY2, the sum of
    squares of two ranges) and a defined name, with the results Excel saved
    for them, which xlsx-base shows until a cell they read changes."""
    prices = sheet(
        '<row r="1"><c r="A1"><v>2</v></c><c r="B1"><v>3</v></c><c r="C1"><f>SUMX2PY2(A1:A2,B1:B2)</f><v>54</v></c>'
        '<c r="D1"><f>SUMX2PY2(A1:A2,A1:A2)</f><v>40</v></c><c r="E1"><f>Rate*10</f><v>20</v></c>'
        '<c r="F1"><f>IFERROR(SUMX2PY2(B1:B2,B1:B2),0)</f><v>68</v></c></row>'
        '<row r="2"><c r="A2"><v>4</v></c><c r="B2"><v>5</v></c><c r="C2"><f>C1*2</f><v>108</v></c></row>'
    )
    write("unsupported.xlsx", {
        "[Content_Types].xml": CONTENT_TYPES,
        "_rels/.rels": ROOT_RELS,
        "xl/workbook.xml": workbook(["Prices", "Summary"], defined_names='<definedName name="Rate">Prices!$A$1</definedName>'),
        "xl/_rels/workbook.xml.rels": workbook_rels(["worksheets/sheet1.xml", "worksheets/sheet2.xml"]),
        "xl/worksheets/sheet1.xml": prices,
        "xl/worksheets/sheet2.xml": sheet('<row r="1"><c r="A1"><f>Prices!C1+1</f><v>55</v></c></row>'),
        "xl/sharedStrings.xml": f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<sst xmlns="{MAIN}" count="0" uniqueCount="0"/>',
        "xl/styles.xml": STYLES,
        "xl/calcChain.xml": f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<calcChain xmlns="{MAIN}">'
        '<c r="C1" i="1"/><c r="D1"/><c r="E1"/><c r="F1"/><c r="C2"/><c r="A1" i="2"/></calcChain>',
    })


def views():
    """Merged cells and frozen panes, as Excel writes them: a title merged
    across the top, a merged block holding a stray value in a covered cell
    (Excel keeps it but never shows it), two frozen rows and a frozen column
    with a selection per pane, and a second sheet with only its top row frozen."""
    def inline(r, t):
        return f'<c r="{r}" t="inlineStr"><is><t>{t}</t></is></c>'
    report = (
        f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<worksheet xmlns="{MAIN}" xmlns:r="{REL}">'
        '<dimension ref="A1:D6"/>'
        '<sheetViews><sheetView tabSelected="1" workbookViewId="0">'
        '<pane xSplit="1" ySplit="2" topLeftCell="B3" activePane="bottomRight" state="frozen"/>'
        '<selection pane="topRight" activeCell="B1" sqref="B1"/>'
        '<selection pane="bottomLeft" activeCell="A3" sqref="A3"/>'
        '<selection pane="bottomRight" activeCell="C5" sqref="C5"/>'
        '</sheetView></sheetViews>'
        '<sheetFormatPr defaultRowHeight="15"/>'
        '<sheetData>'
        f'<row r="1" spans="1:4">{inline("A1", "Quarterly report")}</row>'
        f'<row r="2" spans="1:4">{inline("A2", "Region")}{inline("B2", "Q1")}{inline("C2", "Q2")}{inline("D2", "Total")}</row>'
        f'<row r="3" spans="1:4">{inline("A3", "North")}<c r="B3"><v>10</v></c><c r="D3"><f>SUM(B3:C3)</f><v>10</v></c></row>'
        f'<row r="4" spans="1:4">{inline("A4", "South")}{inline("C4", "covered")}<c r="D4"><f>SUM(B4:C4)</f><v>0</v></c></row>'
        f'<row r="5" spans="1:4">{inline("A5", "East")}<c r="B5"><v>5</v></c><c r="C5"><v>7</v></c><c r="D5"><f>SUM(B5:C5)</f><v>12</v></c></row>'
        f'<row r="6" spans="1:4">{inline("A6", "Note")}</row>'
        '</sheetData>'
        '<mergeCells count="3"><mergeCell ref="A1:D1"/><mergeCell ref="B3:C4"/><mergeCell ref="A6:D6"/></mergeCells>'
        '<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/></worksheet>'
    )
    notes = (
        f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<worksheet xmlns="{MAIN}" xmlns:r="{REL}">'
        '<dimension ref="A1:A3"/>'
        '<sheetViews><sheetView workbookViewId="0">'
        '<pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/>'
        '<selection pane="bottomLeft" activeCell="A2" sqref="A2"/>'
        '</sheetView></sheetViews>'
        '<sheetFormatPr defaultRowHeight="15"/>'
        '<sheetData>'
        f'<row r="1">{inline("A1", "Heading")}</row><row r="2"><c r="A2"><v>1</v></c></row><row r="3"><c r="A3"><v>2</v></c></row>'
        '</sheetData>'
        '<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/></worksheet>'
    )
    write("views.xlsx", {
        "[Content_Types].xml": CONTENT_TYPES,
        "_rels/.rels": ROOT_RELS,
        "xl/workbook.xml": workbook(["Report", "Notes"]),
        "xl/_rels/workbook.xml.rels": workbook_rels(["worksheets/sheet1.xml", "worksheets/sheet2.xml"]),
        "xl/worksheets/sheet1.xml": report,
        "xl/worksheets/sheet2.xml": notes,
        "xl/sharedStrings.xml": f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<sst xmlns="{MAIN}" count="0" uniqueCount="0"/>',
        "xl/styles.xml": STYLES,
        "xl/calcChain.xml": f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<calcChain xmlns="{MAIN}">'
        '<c r="D3" i="1"/><c r="D4"/><c r="D5"/></calcChain>',
    })


def styled():
    """Fonts, fills, borders and alignment as Excel writes them: theme colors
    with tints, a legacy indexed color, a diagonal border, an indented cell."""
    theme = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        '<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Office Theme"><a:themeElements>'
        '<a:clrScheme name="Office"><a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1>'
        '<a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1><a:dk2><a:srgbClr val="44546A"/></a:dk2>'
        '<a:lt2><a:srgbClr val="E7E6E6"/></a:lt2><a:accent1><a:srgbClr val="4472C4"/></a:accent1>'
        '<a:accent2><a:srgbClr val="ED7D31"/></a:accent2><a:accent3><a:srgbClr val="A5A5A5"/></a:accent3>'
        '<a:accent4><a:srgbClr val="FFC000"/></a:accent4><a:accent5><a:srgbClr val="5B9BD5"/></a:accent5>'
        '<a:accent6><a:srgbClr val="70AD47"/></a:accent6><a:hlink><a:srgbClr val="0563C1"/></a:hlink>'
        '<a:folHlink><a:srgbClr val="954F72"/></a:folHlink></a:clrScheme>'
        # Excel rejects a theme without font and format schemes, so these are complete if plain.
        '<a:fontScheme name="Office"><a:majorFont><a:latin typeface="Calibri Light"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont>'
        '<a:minorFont><a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont></a:fontScheme>'
        '<a:fmtScheme name="Office"><a:fillStyleLst>' + '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>' * 3 + '</a:fillStyleLst>'
        '<a:lnStyleLst>' + '<a:ln w="6350"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln>' * 3 + '</a:lnStyleLst>'
        '<a:effectStyleLst>' + '<a:effectStyle><a:effectLst/></a:effectStyle>' * 3 + '</a:effectStyleLst>'
        '<a:bgFillStyleLst>' + '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>' * 3 + '</a:bgFillStyleLst></a:fmtScheme>'
        '</a:themeElements><a:objectDefaults/><a:extraClrSchemeLst/></a:theme>'
    )
    styles = (
        f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<styleSheet xmlns="{MAIN}">'
        '<fonts count="4">'
        '<font><sz val="11"/><color theme="1"/><name val="Calibri"/><family val="2"/><scheme val="minor"/></font>'
        '<font><b/><sz val="11"/><color theme="1"/><name val="Calibri"/><family val="2"/><scheme val="minor"/></font>'
        '<font><i/><sz val="14"/><color rgb="FFC00000"/><name val="Arial"/><family val="2"/></font>'
        '<font><u/><sz val="11"/><color theme="4" tint="-0.249977111117893"/><name val="Calibri"/><family val="2"/><scheme val="minor"/></font>'
        '</fonts>'
        '<fills count="4"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>'
        '<fill><patternFill patternType="solid"><fgColor rgb="FFFFFF00"/><bgColor indexed="64"/></patternFill></fill>'
        '<fill><patternFill patternType="solid"><fgColor theme="4" tint="0.79998168889431442"/><bgColor indexed="64"/></patternFill></fill>'
        '</fills>'
        '<borders count="3"><border><left/><right/><top/><bottom/><diagonal/></border>'
        '<border><left/><right/><top/><bottom style="thin"><color indexed="64"/></bottom><diagonal/></border>'
        '<border diagonalUp="1"><left style="medium"><color rgb="FF0000FF"/></left><right/><top/><bottom/><diagonal style="thin"><color indexed="64"/></diagonal></border>'
        '</borders>'
        '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
        '<cellXfs count="7">'
        '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'
        '<xf numFmtId="0" fontId="1" fillId="0" borderId="1" xfId="0" applyFont="1" applyBorder="1"/>'
        '<xf numFmtId="0" fontId="2" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1"/>'
        '<xf numFmtId="0" fontId="3" fillId="3" borderId="0" xfId="0" applyFont="1" applyFill="1"/>'
        '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>'
        '<xf numFmtId="0" fontId="0" fillId="0" borderId="2" xfId="0" applyBorder="1" applyAlignment="1"><alignment horizontal="left" indent="2" wrapText="1"/></xf>'
        '<xf numFmtId="4" fontId="1" fillId="0" borderId="0" xfId="0" applyNumberFormat="1" applyFont="1"/>'
        '</cellXfs>'
        '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>'
        '</styleSheet>'
    )
    rows = (
        '<row r="1"><c r="A1" s="1" t="inlineStr"><is><t>Bold, ruled</t></is></c><c r="B1" s="2" t="inlineStr"><is><t>Red italic Arial</t></is></c></row>'
        '<row r="2"><c r="A2" s="3"><v>12</v></c><c r="B2" s="4" t="inlineStr"><is><t>Centered</t></is></c></row>'
        '<row r="3"><c r="A3" s="5" t="inlineStr"><is><t>Indented wrap</t></is></c><c r="B3" s="6"><v>1234.5</v></c><c r="C3"><v>7</v></c></row>'
    )
    content_types = CONTENT_TYPES.replace(
        '<Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>',
        '<Override PartName="/xl/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>',
    )
    write("styled.xlsx", {
        "[Content_Types].xml": content_types,
        "_rels/.rels": ROOT_RELS,
        "xl/workbook.xml": workbook(["Styled"]),
        "xl/_rels/workbook.xml.rels": workbook_rels(["worksheets/sheet1.xml"]).replace(
            "</Relationships>", f'<Relationship Id="rId9" Type="{REL}/theme" Target="theme/theme1.xml"/></Relationships>'
        ).replace(f'<Relationship Id="rId4" Type="{REL}/calcChain" Target="calcChain.xml"/>', ""),
        "xl/worksheets/sheet1.xml": sheet(rows),
        "xl/theme/theme1.xml": theme,
        "xl/sharedStrings.xml": f'<sst xmlns="{MAIN}" count="0" uniqueCount="0"/>',
        "xl/styles.xml": styles,
    })


def validation():
    """Data validation of every type: typed and range lists (one through a
    sheet-scoped name, one through a workbook name on another sheet, one
    with its arrow hidden), whole, decimal, date, time, text length and
    custom rules, the three error styles, a prompt-only rule with an
    attribute xlsx-base doesn't model, and a cross-sheet list in Excel 2010's
    extension list, as Excel writes those."""
    def inline(r, t):
        return f'<c r="{r}" t="inlineStr"><is><t>{t}</t></is></c>'
    x14 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"
    xm = "http://schemas.microsoft.com/office/excel/2006/main"
    rules = (
        '<dataValidation type="list" allowBlank="1" showInputMessage="1" showErrorMessage="1" promptTitle="Colour" '
        'prompt="Pick a colour&#10;from the list" sqref="B2:B10"><formula1>"Red,Green,Blue"</formula1></dataValidation>'
        '<dataValidation type="list" allowBlank="1" showDropDown="1" showErrorMessage="1" sqref="C2:C10"><formula1>Sizes</formula1></dataValidation>'
        '<dataValidation type="list" errorStyle="warning" allowBlank="1" showErrorMessage="1" errorTitle="Not a fruit" '
        'error="Choose a fruit from the Lists sheet." sqref="D2:D10"><formula1>Fruits</formula1></dataValidation>'
        '<dataValidation type="whole" errorStyle="information" allowBlank="1" showErrorMessage="1" sqref="E2:E10">'
        '<formula1>1</formula1><formula2>10</formula2></dataValidation>'
        '<dataValidation type="decimal" operator="greaterThan" showErrorMessage="1" sqref="F2:F10"><formula1>0.5</formula1></dataValidation>'
        '<dataValidation type="date" allowBlank="1" showErrorMessage="1" sqref="G2:G10"><formula1>46023</formula1><formula2>46387</formula2></dataValidation>'
        '<dataValidation type="time" operator="lessThan" allowBlank="1" showErrorMessage="1" sqref="I2:I10"><formula1>0.5</formula1></dataValidation>'
        '<dataValidation type="textLength" operator="lessThanOrEqual" allowBlank="1" showErrorMessage="1" sqref="J2:J10"><formula1>5</formula1></dataValidation>'
        '<dataValidation type="custom" allowBlank="1" showErrorMessage="1" sqref="K2:K10"><formula1>MOD(K2,2)=0</formula1></dataValidation>'
        '<dataValidation imeMode="off" allowBlank="1" showInputMessage="1" promptTitle="Notes" prompt="Anything goes" sqref="L2:L10"/>'
    )
    entry = (
        f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<worksheet xmlns="{MAIN}" xmlns:r="{REL}">'
        '<dimension ref="A1:M3"/><sheetViews><sheetView workbookViewId="0"/></sheetViews><sheetFormatPr defaultRowHeight="15"/>'
        '<sheetData>'
        f'<row r="1">{inline("A1", "Entry")}{inline("H1", "S")}</row>'
        f'<row r="2">{inline("B2", "Red")}<c r="E2"><v>4</v></c>{inline("H2", "M")}</row>'
        f'<row r="3">{inline("B3", "Purple")}<c r="E3"><v>50</v></c>{inline("H3", "L")}</row>'
        '</sheetData>'
        f'<dataValidations count="10">{rules}</dataValidations>'
        '<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>'
        f'<extLst><ext uri="{{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}}" xmlns:x14="{x14}"><x14:dataValidations count="1" xmlns:xm="{xm}">'
        '<x14:dataValidation type="list" allowBlank="1" showInputMessage="1" showErrorMessage="1">'
        '<x14:formula1><xm:f>Lists!$B$1:$B$3</xm:f></x14:formula1><xm:sqref>M2:M10</xm:sqref></x14:dataValidation>'
        '</x14:dataValidations></ext></extLst></worksheet>'
    )
    lists = sheet(
        f'<row r="1">{inline("A1", "Apple")}<c r="B1"><v>10</v></c></row>'
        f'<row r="2">{inline("A2", "Banana")}<c r="B2"><v>20</v></c></row>'
        f'<row r="3">{inline("A3", "Cherry")}<c r="B3"><v>30</v></c></row>'
        f'<row r="4">{inline("A4", "Damson")}</row>'
    )
    write("validation.xlsx", {
        "[Content_Types].xml": CONTENT_TYPES.replace(
            '<Override PartName="/xl/calcChain.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.calcChain+xml"/>', ""
        ),
        "_rels/.rels": ROOT_RELS,
        "xl/workbook.xml": workbook(
            ["Entry", "Lists"],
            defined_names='<definedName name="Fruits">Lists!$A$1:$A$4</definedName>'
            '<definedName name="Sizes" localSheetId="0">Entry!$H$1:$H$3</definedName>',
        ),
        "xl/_rels/workbook.xml.rels": workbook_rels(["worksheets/sheet1.xml", "worksheets/sheet2.xml"]).replace(
            f'<Relationship Id="rId5" Type="{REL}/calcChain" Target="calcChain.xml"/>', ""
        ),
        "xl/worksheets/sheet1.xml": entry,
        "xl/worksheets/sheet2.xml": lists,
        "xl/sharedStrings.xml": f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<sst xmlns="{MAIN}" count="0" uniqueCount="0"/>',
        "xl/styles.xml": STYLES,
    })


def pivots():
    """Two pivot tables over one cache, as Excel 2016 saves them: a compact
    pivot with a filter (xlsx-base can model it) and one showing values as % of
    total (it can't, so it must survive untouched)."""
    data = [
        ("East", "Apples", 46027, 10),
        ("West", "Apples", 46027, 20),
        ("East", "Pears", 46054, 30),
        ("West", "Pears", 46054, 40),
        ("North", "Apples", 46027, 5),
    ]
    def s(ref, t, style=""):
        return f'<c r="{ref}"{style} t="inlineStr"><is><t>{t}</t></is></c>'
    def n(ref, v, style=""):
        return f'<c r="{ref}"{style}><v>{v}</v></c>'
    rows = '<row r="1">' + s("A1", "Region") + s("B1", "Product") + s("C1", "Date") + s("D1", "Sales") + "</row>"
    for i, (reg, prod, day, sales) in enumerate(data, start=2):
        rows += f'<row r="{i}">' + s(f"A{i}", reg) + s(f"B{i}", prod) + n(f"C{i}", day, ' s="2"') + n(f"D{i}", sales) + "</row>"
    report = (
        '<row r="1">' + s("A1", "Product") + s("B1", "(All)") + "</row>"
        '<row r="3">' + s("A3", "Row Labels") + s("B3", "Sum of Sales") + s("E3", "Row Labels") + s("F3", "Sum of Sales") + "</row>"
        '<row r="4">' + s("A4", "East") + n("B4", 40) + s("E4", "Apples") + n("F4", 0.33333333333333331, ' s="3"') + "</row>"
        '<row r="5">' + s("A5", "North") + n("B5", 5) + s("E5", "Pears") + n("F5", 0.66666666666666663, ' s="3"') + "</row>"
        '<row r="6">' + s("A6", "West") + n("B6", 60) + s("E6", "Grand Total") + n("F6", 1, ' s="3"') + "</row>"
        '<row r="7">' + s("A7", "Grand Total") + n("B7", 105) + "</row>"
    )
    region = '<sharedItems count="3"><s v="East"/><s v="West"/><s v="North"/></sharedItems>'
    product = '<sharedItems count="2"><s v="Apples"/><s v="Pears"/></sharedItems>'
    date = '<sharedItems containsSemiMixedTypes="0" containsNonDate="0" containsDate="1" containsString="0" minDate="2026-01-05T00:00:00" maxDate="2026-02-01T00:00:00"/>'
    sales = '<sharedItems containsSemiMixedTypes="0" containsString="0" containsNumber="1" containsInteger="1" minValue="5" maxValue="40"/>'
    cache = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        f'<pivotCacheDefinition xmlns="{MAIN}" xmlns:r="{REL}" r:id="rId1" refreshedBy="Author" refreshedDate="46348.5" createdVersion="6" refreshedVersion="6" minRefreshableVersion="3" recordCount="5">'
        '<cacheSource type="worksheet"><worksheetSource ref="A1:D6" sheet="Data"/></cacheSource>'
        f'<cacheFields count="4"><cacheField name="Region" numFmtId="0">{region}</cacheField><cacheField name="Product" numFmtId="0">{product}</cacheField>'
        f'<cacheField name="Date" numFmtId="14">{date}</cacheField><cacheField name="Sales" numFmtId="0">{sales}</cacheField></cacheFields>'
        '</pivotCacheDefinition>'
    )
    reg_x = {"East": 0, "West": 1, "North": 2}
    prod_x = {"Apples": 0, "Pears": 1}
    recs = "".join(
        f'<r><x v="{reg_x[r]}"/><x v="{prod_x[p]}"/><d v="2026-{"01-05" if d == 46027 else "02-01"}T00:00:00"/><n v="{v}"/></r>' for r, p, d, v in data
    )
    records = f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<pivotCacheRecords xmlns="{MAIN}" xmlns:r="{REL}" count="5">{recs}</pivotCacheRecords>'
    head = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
            f'<pivotTableDefinition xmlns="{MAIN}" name="{{name}}" cacheId="1" applyNumberFormats="0" applyBorderFormats="0" applyFontFormats="0" applyPatternFormats="0" applyAlignmentFormats="0" applyWidthHeightFormats="1" dataCaption="Values" updatedVersion="6" minRefreshableVersion="3" useAutoFormatting="1" itemPrintTitles="1" createdVersion="6" indent="0" outline="1" outlineData="1" multipleFieldFilters="0">')
    style = '<pivotTableStyleInfo name="PivotStyleLight16" showRowHeaders="1" showColHeaders="1" showRowStripes="0" showColStripes="0" showLastColumn="1"/>'
    table1 = (
        head.replace("{name}", "PivotTable1")
        + '<location ref="A3:B7" firstHeaderRow="1" firstDataRow="1" firstDataCol="1" rowPageCount="1" colPageCount="1"/>'
        '<pivotFields count="4">'
        '<pivotField axis="axisRow" showAll="0"><items count="4"><item x="0"/><item x="2"/><item x="1"/><item t="default"/></items></pivotField>'
        '<pivotField axis="axisPage" showAll="0"><items count="3"><item x="0"/><item x="1"/><item t="default"/></items></pivotField>'
        '<pivotField numFmtId="14" showAll="0"/><pivotField dataField="1" showAll="0"/></pivotFields>'
        '<rowFields count="1"><field x="0"/></rowFields>'
        '<rowItems count="4"><i><x/></i><i><x v="1"/></i><i><x v="2"/></i><i t="grand"><x/></i></rowItems>'
        '<colItems count="1"><i/></colItems>'
        '<pageFields count="1"><pageField fld="1" hier="-1"/></pageFields>'
        '<dataFields count="1"><dataField name="Sum of Sales" fld="3" baseField="0" baseItem="0"/></dataFields>'
        + style + '</pivotTableDefinition>'
    )
    table2 = (
        head.replace("{name}", "PivotTable2")
        + '<location ref="E3:F6" firstHeaderRow="1" firstDataRow="1" firstDataCol="1"/>'
        '<pivotFields count="4"><pivotField showAll="0"/>'
        '<pivotField axis="axisRow" showAll="0"><items count="3"><item x="0"/><item x="1"/><item t="default"/></items></pivotField>'
        '<pivotField numFmtId="14" showAll="0"/><pivotField dataField="1" showAll="0"/></pivotFields>'
        '<rowFields count="1"><field x="1"/></rowFields>'
        '<rowItems count="3"><i><x/></i><i><x v="1"/></i><i t="grand"><x/></i></rowItems>'
        '<colItems count="1"><i/></colItems>'
        '<dataFields count="1"><dataField name="Sum of Sales" fld="3" showDataAs="percentOfTotal" baseField="0" baseItem="0" numFmtId="10"/></dataFields>'
        + style + '</pivotTableDefinition>'
    )
    ct = CONTENT_TYPES.replace("</Types>", (
        '<Override PartName="/xl/pivotTables/pivotTable1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.pivotTable+xml"/>'
        '<Override PartName="/xl/pivotTables/pivotTable2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.pivotTable+xml"/>'
        '<Override PartName="/xl/pivotCache/pivotCacheDefinition1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheDefinition+xml"/>'
        '<Override PartName="/xl/pivotCache/pivotCacheRecords1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheRecords+xml"/>'
        "</Types>")).replace('<Override PartName="/xl/calcChain.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.calcChain+xml"/>', "")
    rel = lambda rid, kind, target: f'<Relationship Id="{rid}" Type="{REL}/{kind}" Target="{target}"/>'
    rels = lambda body: f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="{PKG}">{body}</Relationships>'
    write("pivots.xlsx", {
        "[Content_Types].xml": ct,
        "_rels/.rels": ROOT_RELS,
        "xl/workbook.xml": workbook(["Data", "Report"]).replace("</workbook>", '<pivotCaches><pivotCache cacheId="1" r:id="rId6"/></pivotCaches></workbook>'),
        "xl/_rels/workbook.xml.rels": workbook_rels(["worksheets/sheet1.xml", "worksheets/sheet2.xml"])
        .replace(f'<Relationship Id="rId5" Type="{REL}/calcChain" Target="calcChain.xml"/>', rel("rId6", "pivotCacheDefinition", "pivotCache/pivotCacheDefinition1.xml")),
        "xl/worksheets/sheet1.xml": sheet(rows),
        "xl/worksheets/sheet2.xml": sheet(report),
        "xl/worksheets/_rels/sheet2.xml.rels": rels(rel("rId1", "pivotTable", "../pivotTables/pivotTable1.xml") + rel("rId2", "pivotTable", "../pivotTables/pivotTable2.xml")),
        "xl/pivotTables/pivotTable1.xml": table1,
        "xl/pivotTables/pivotTable2.xml": table2,
        "xl/pivotTables/_rels/pivotTable1.xml.rels": rels(rel("rId1", "pivotCacheDefinition", "../pivotCache/pivotCacheDefinition1.xml")),
        "xl/pivotTables/_rels/pivotTable2.xml.rels": rels(rel("rId1", "pivotCacheDefinition", "../pivotCache/pivotCacheDefinition1.xml")),
        "xl/pivotCache/pivotCacheDefinition1.xml": cache,
        "xl/pivotCache/_rels/pivotCacheDefinition1.xml.rels": rels(rel("rId1", "pivotCacheRecords", "pivotCacheRecords1.xml")),
        "xl/pivotCache/pivotCacheRecords1.xml": records,
        "xl/sharedStrings.xml": f'<sst xmlns="{MAIN}" count="0" uniqueCount="0"/>',
        "xl/styles.xml": STYLES,
    })

C_NS = "http://schemas.openxmlformats.org/drawingml/2006/chart"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
XDR_NS = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"


def theme_xml():
    """The theme from styled(), complete as Excel requires (font and format schemes)."""
    start = SOURCE.index("    theme = (") + len("    theme = (")
    end = SOURCE.index("    )\n", start)
    return eval("(" + SOURCE[start:end] + ")")


def chart_space(chart_xml):
    """A chart part shaped as Excel 2016 saves one: style choice, chart, outer spPr/txPr, print settings."""
    return (
        f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        f'<c:chartSpace xmlns:c="{C_NS}" xmlns:a="{A_NS}" xmlns:r="{REL}" xmlns:c16r2="http://schemas.microsoft.com/office/drawing/2015/06/chart">'
        '<c:date1904 val="0"/><c:lang val="en-US"/><c:roundedCorners val="0"/>'
        '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">'
        '<mc:Choice Requires="c14" xmlns:c14="http://schemas.microsoft.com/office/drawing/2007/8/2/chart"><c14:style val="102"/></mc:Choice>'
        '<mc:Fallback><c:style val="2"/></mc:Fallback></mc:AlternateContent>'
        f'<c:chart>{chart_xml}</c:chart>'
        '<c:spPr><a:solidFill><a:schemeClr val="bg1"/></a:solidFill><a:ln w="9525" cap="flat" cmpd="sng" algn="ctr"><a:solidFill>'
        '<a:schemeClr val="tx1"><a:lumMod val="15000"/><a:lumOff val="85000"/></a:schemeClr></a:solidFill><a:round/></a:ln><a:effectLst/></c:spPr>'
        '<c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr/></a:pPr><a:endParaRPr lang="en-US"/></a:p></c:txPr>'
        '<c:printSettings><c:headerFooter/><c:pageMargins b="0.75" l="0.7" r="0.7" t="0.75" header="0.3" footer="0.3"/><c:pageSetup/></c:printSettings>'
        '</c:chartSpace>'
    )


def str_ref(f, vals):
    pts = "".join(f'<c:pt idx="{i}"><c:v>{v}</c:v></c:pt>' for i, v in enumerate(vals))
    return f'<c:strRef><c:f>{f}</c:f><c:strCache><c:ptCount val="{len(vals)}"/>{pts}</c:strCache></c:strRef>'


def num_ref(f, vals, fmt="General"):
    pts = "".join(f'<c:pt idx="{i}"><c:v>{v}</c:v></c:pt>' for i, v in enumerate(vals))
    return f'<c:numRef><c:f>{f}</c:f><c:numCache><c:formatCode>{fmt}</c:formatCode><c:ptCount val="{len(vals)}"/>{pts}</c:numCache></c:numRef>'


def fill(accent):
    return f'<c:spPr><a:solidFill><a:schemeClr val="{accent}"/></a:solidFill><a:ln><a:noFill/></a:ln><a:effectLst/></c:spPr>'


def rich_title(text, rot=False):
    body = '<a:bodyPr rot="-5400000" vert="horz"/>' if rot else '<a:bodyPr rot="0" spcFirstLastPara="1" vertOverflow="ellipsis" vert="horz" wrap="square" anchor="ctr" anchorCtr="1"/>'
    return (
        f'<c:title><c:tx><c:rich>{body}<a:lstStyle/><a:p><a:pPr><a:defRPr sz="1400" b="0"/></a:pPr><a:r><a:rPr lang="en-US"/><a:t>{text}</a:t></a:r></a:p></c:rich></c:tx>'
        '<c:overlay val="0"/><c:spPr><a:noFill/><a:ln><a:noFill/></a:ln><a:effectLst/></c:spPr></c:title>'
    )


DLBLS = ('<c:dLbls><c:showLegendKey val="0"/><c:showVal val="0"/><c:showCatName val="0"/><c:showSerName val="0"/>'
         '<c:showPercent val="0"/><c:showBubbleSize val="0"/></c:dLbls>')


def axes(cat_title=None, val_title=None, bar=False, between="between", scatter=False):
    cat_pos, val_pos = ("l", "b") if bar else ("b", "l")
    ct = rich_title(cat_title) if cat_title else ""
    vt = rich_title(val_title, rot=not bar) if val_title else ""
    tick = '<c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/>'
    grid = '<c:majorGridlines><c:spPr><a:ln w="9525"><a:solidFill><a:schemeClr val="tx1"><a:lumMod val="15000"/><a:lumOff val="85000"/></a:schemeClr></a:solidFill></a:ln></c:spPr></c:majorGridlines>'
    if scatter:
        first = (f'<c:valAx><c:axId val="10"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/>{ct}'
                 f'<c:numFmt formatCode="General" sourceLinked="1"/>{tick}<c:crossAx val="20"/><c:crosses val="autoZero"/><c:crossBetween val="midCat"/></c:valAx>')
    else:
        first = (f'<c:catAx><c:axId val="10"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="{cat_pos}"/>{ct}'
                 f'<c:numFmt formatCode="General" sourceLinked="1"/>{tick}<c:crossAx val="20"/><c:crosses val="autoZero"/>'
                 '<c:auto val="1"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/><c:noMultiLvlLbl val="0"/></c:catAx>')
    second = (f'<c:valAx><c:axId val="20"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="{val_pos}"/>{grid}{vt}'
              f'<c:numFmt formatCode="General" sourceLinked="1"/>{tick}<c:crossAx val="10"/><c:crosses val="autoZero"/><c:crossBetween val="{between}"/></c:valAx>')
    return first + second


LEGEND = '<c:legend><c:legendPos val="{}"/><c:overlay val="0"/><c:spPr><a:noFill/><a:ln><a:noFill/></a:ln><a:effectLst/></c:spPr></c:legend>'
TAIL = '<c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/>'
AXIDS = '<c:axId val="10"/><c:axId val="20"/>'


def anchor(frm, to, rid, nv_id, name, edit_as=None):
    m = lambda tag, c, r: f"<xdr:{tag}><xdr:col>{c}</xdr:col><xdr:colOff>{0 if tag == 'from' else 304800}</xdr:colOff><xdr:row>{r}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:{tag}>"
    edit = f' editAs="{edit_as}"' if edit_as else ""
    return (f'<xdr:twoCellAnchor{edit}>{m("from", *frm)}{m("to", *to)}<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr>'
            f'<xdr:cNvPr id="{nv_id}" name="{name}"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>'
            '<xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic>'
            f'<a:graphicData uri="{C_NS}"><c:chart xmlns:c="{C_NS}" xmlns:r="{REL}" r:id="{rid}"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor>')


def tiny_png():
    import struct, zlib
    def chunk(kind, data):
        return struct.pack(">I", len(data)) + kind + data + struct.pack(">I", zlib.crc32(kind + data) & 0xffffffff)
    raw = b"\x00\x44\x72\xc4\xff"
    return (b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", struct.pack(">IIBBBBB", 1, 1, 8, 6, 0, 0, 0))
            + chunk(b"IDAT", zlib.compress(raw)) + chunk(b"IEND", b""))


def charts():
    """Charts saved the way Excel saves them: a clustered column chart with
    colours and titles, a line chart with an automatic title, a pie, a
    scatter, a stacked area in a one-cell anchor, a 100% bar chart that moves
    without sizing, a radar chart (which xlsx-base keeps but doesn't draw) and a
    picture on the Data sheet; a doughnut on Summary reading Data."""
    months = ["Jan", "Feb", "Mar", "Apr", "May"]
    sales = [120, 135, 150, 128, 170]
    costs = [80, 90, 95, 85, 100]
    profit = [s - c for s, c in zip(sales, costs)]
    rows = ['<row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" t="s"><v>1</v></c><c r="C1" t="s"><v>2</v></c><c r="D1" t="s"><v>3</v></c></row>']
    for i, m in enumerate(months):
        r = i + 2
        rows.append(f'<row r="{r}"><c r="A{r}" t="s"><v>{4 + i}</v></c><c r="B{r}" s="1"><v>{sales[i]}</v></c><c r="C{r}"><v>{costs[i]}</v></c>'
                    f'<c r="D{r}"><f>B{r}-C{r}</f><v>{profit[i]}</v></c></row>')
    strings = ["Month", "Sales", "Costs", "Profit"] + months
    shared = (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<sst xmlns="{MAIN}" count="{len(strings)}" uniqueCount="{len(strings)}">'
              + "".join(f"<si><t>{s}</t></si>" for s in strings) + "</sst>")
    cats = str_ref("Data!$A$2:$A$6", months)
    ser = lambda i, col, name, vals, extra="", fmt="General": (
        f'<c:ser><c:idx val="{i}"/><c:order val="{i}"/><c:tx>{str_ref(f"Data!${col}$1", [name])}</c:tx>{extra}'
        f'<c:cat>{cats}</c:cat><c:val>{num_ref(f"Data!${col}$2:${col}$6", vals, fmt)}</c:val>')
    money = '"$"#,##0'
    column = (rich_title("Sales and costs") + '<c:autoTitleDeleted val="0"/><c:plotArea><c:layout/><c:barChart><c:barDir val="col"/><c:grouping val="clustered"/><c:varyColors val="0"/>'
              + ser(0, "B", "Sales", sales, fill("accent1") + '<c:invertIfNegative val="0"/>', money) + '</c:ser>'
              + ser(1, "C", "Costs", costs, fill("accent2") + '<c:invertIfNegative val="0"/>') + '</c:ser>'
              + DLBLS + '<c:gapWidth val="219"/><c:overlap val="-27"/>' + AXIDS + '</c:barChart>' + axes("Month", "Dollars") + '</c:plotArea>'
              + LEGEND.format("b") + TAIL)
    line = ('<c:autoTitleDeleted val="0"/><c:plotArea><c:layout/><c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/>'
            + ser(1, "D", "Profit", profit, '<c:spPr><a:ln w="28575" cap="rnd"><a:solidFill><a:schemeClr val="accent6"/></a:solidFill><a:round/></a:ln><a:effectLst/></c:spPr>'
                  '<c:marker><c:symbol val="circle"/><c:size val="5"/></c:marker>') + '<c:smooth val="0"/></c:ser>'
            + DLBLS + '<c:marker val="1"/><c:smooth val="0"/>' + AXIDS + '</c:lineChart>' + axes() + '</c:plotArea>' + LEGEND.format("r") + TAIL)
    pie = (rich_title("Sales by month") + '<c:autoTitleDeleted val="0"/><c:plotArea><c:layout/><c:pieChart><c:varyColors val="1"/>'
           + ser(0, "B", "Sales", sales) + '</c:ser>' + DLBLS + '<c:firstSliceAng val="0"/></c:pieChart></c:plotArea>' + LEGEND.format("r") + TAIL)
    scatter = ('<c:autoTitleDeleted val="1"/><c:plotArea><c:layout/><c:scatterChart><c:scatterStyle val="lineMarker"/><c:varyColors val="0"/>'
               f'<c:ser><c:idx val="0"/><c:order val="0"/><c:tx>{str_ref("Data!$C$1", ["Costs"])}</c:tx>'
               '<c:spPr><a:ln w="19050" cap="rnd"><a:noFill/><a:round/></a:ln><a:effectLst/></c:spPr><c:marker><c:symbol val="circle"/><c:size val="5"/></c:marker>'
               f'<c:xVal>{num_ref("Data!$B$2:$B$6", sales)}</c:xVal><c:yVal>{num_ref("Data!$C$2:$C$6", costs)}</c:yVal><c:smooth val="0"/></c:ser>'
               + DLBLS + AXIDS + '</c:scatterChart>' + axes("Sales", "Costs", scatter=True, between="midCat") + '</c:plotArea>' + TAIL)
    area = (rich_title("Stacked") + '<c:autoTitleDeleted val="0"/><c:plotArea><c:layout/><c:areaChart><c:grouping val="stacked"/><c:varyColors val="0"/>'
            + ser(0, "C", "Costs", costs) + '</c:ser>' + ser(1, "D", "Profit", profit) + '</c:ser>'
            + DLBLS + AXIDS + '</c:areaChart>' + axes(between="midCat") + '</c:plotArea>' + LEGEND.format("t") + TAIL)
    bar = ('<c:autoTitleDeleted val="1"/><c:plotArea><c:layout/><c:barChart><c:barDir val="bar"/><c:grouping val="percentStacked"/><c:varyColors val="0"/>'
           + ser(0, "C", "Costs", costs, '<c:invertIfNegative val="0"/>') + '</c:ser>' + ser(1, "D", "Profit", profit, '<c:invertIfNegative val="0"/>') + '</c:ser>'
           + DLBLS + '<c:gapWidth val="150"/><c:overlap val="100"/>' + AXIDS + '</c:barChart>' + axes(bar=True) + '</c:plotArea>' + LEGEND.format("r") + TAIL)
    radar = ('<c:autoTitleDeleted val="1"/><c:plotArea><c:layout/><c:radarChart><c:radarStyle val="marker"/><c:varyColors val="0"/>'
             + ser(0, "B", "Sales", sales) + '</c:ser>' + DLBLS + AXIDS + '</c:radarChart>' + axes() + '</c:plotArea>' + TAIL)
    doughnut = (rich_title("Costs share") + '<c:autoTitleDeleted val="0"/><c:plotArea><c:layout/><c:doughnutChart><c:varyColors val="1"/>'
                + ser(0, "C", "Costs", costs) + '</c:ser>' + DLBLS + '<c:firstSliceAng val="0"/><c:holeSize val="75"/></c:doughnutChart></c:plotArea>'
                + LEGEND.format("r") + TAIL)
    parts_list = [column, line, pie, scatter, area, bar, radar]
    drawing1 = [
        anchor((5, 1), (12, 15), "rId1", 2, "Chart 1"),
        anchor((13, 1), (20, 15), "rId2", 3, "Chart 2"),
        anchor((5, 16), (12, 30), "rId3", 4, "Chart 3"),
        anchor((13, 16), (20, 30), "rId4", 5, "Chart 4"),
        # One-cell anchor: placed at a cell with a fixed size.
        anchor((5, 31), (12, 45), "rId5", 6, "Chart 5").replace("twoCellAnchor", "oneCellAnchor")
        .replace('<xdr:to><xdr:col>12</xdr:col><xdr:colOff>304800</xdr:colOff><xdr:row>45</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>', '<xdr:ext cx="4572000" cy="2743200"/>'),
        anchor((13, 31), (20, 45), "rId6", 7, "Chart 6", edit_as="oneCell"),
        anchor((5, 46), (12, 60), "rId7", 8, "Chart 7"),
        # A picture: kept, drawn as a placeholder.
        '<xdr:twoCellAnchor editAs="oneCell"><xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>8</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>'
        '<xdr:to><xdr:col>2</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>13</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:pic><xdr:nvPicPr>'
        '<xdr:cNvPr id="9" name="Picture 8"/><xdr:cNvPicPr><a:picLocks noChangeAspect="1"/></xdr:cNvPicPr></xdr:nvPicPr>'
        f'<xdr:blipFill><a:blip xmlns:r="{REL}" r:embed="rId8"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill>'
        '<xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1219200" cy="952500"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic><xdr:clientData/></xdr:twoCellAnchor>',
    ]
    wsdr = lambda anchors: f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<xdr:wsDr xmlns:xdr="{XDR_NS}" xmlns:a="{A_NS}">{"".join(anchors)}</xdr:wsDr>'
    rels = lambda items: f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="{PKG}">{"".join(items)}</Relationships>'
    drawing1_rels = [f'<Relationship Id="rId{i + 1}" Type="{REL}/chart" Target="../charts/chart{i + 1}.xml"/>' for i in range(7)]
    drawing1_rels.append(f'<Relationship Id="rId8" Type="{REL}/image" Target="../media/image1.png"/>')
    content_types = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="png" ContentType="image/png"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
        '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
        '<Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
        '<Override PartName="/xl/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>'
        '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
        '<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>'
        '<Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>'
        '<Override PartName="/xl/drawings/drawing2.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>'
        + "".join(f'<Override PartName="/xl/charts/chart{i}.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>' for i in range(1, 9))
        + '</Types>'
    )
    styles = (
        f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<styleSheet xmlns="{MAIN}"><numFmts count="1"><numFmt numFmtId="164" formatCode="&quot;$&quot;#,##0"/></numFmts>'
        '<fonts count="1"><font><sz val="11"/><color theme="1"/><name val="Calibri"/><family val="2"/><scheme val="minor"/></font></fonts>'
        '<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>'
        '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>'
        '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
        '<cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/></cellXfs>'
        '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>'
    )
    with_drawing = lambda rows_xml: (
        f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<worksheet xmlns="{MAIN}" xmlns:r="{REL}"><sheetViews><sheetView workbookViewId="0"/></sheetViews>'
        f'<sheetFormatPr defaultRowHeight="15"/><sheetData>{rows_xml}</sheetData><pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>'
        '<drawing r:id="rId1"/></worksheet>')
    files = {
        "[Content_Types].xml": content_types,
        "_rels/.rels": ROOT_RELS,
        "xl/workbook.xml": workbook(["Data", "Summary"]),
        "xl/_rels/workbook.xml.rels": rels([
            f'<Relationship Id="rId1" Type="{REL}/worksheet" Target="worksheets/sheet1.xml"/>',
            f'<Relationship Id="rId2" Type="{REL}/worksheet" Target="worksheets/sheet2.xml"/>',
            f'<Relationship Id="rId3" Type="{REL}/theme" Target="theme/theme1.xml"/>',
            f'<Relationship Id="rId4" Type="{REL}/styles" Target="styles.xml"/>',
            f'<Relationship Id="rId5" Type="{REL}/sharedStrings" Target="sharedStrings.xml"/>',
        ]),
        "xl/worksheets/sheet1.xml": with_drawing("".join(rows)),
        "xl/worksheets/sheet2.xml": with_drawing('<row r="1"><c r="A1" t="inlineStr"><is><t>Summary</t></is></c></row>'),
        "xl/worksheets/_rels/sheet1.xml.rels": rels([f'<Relationship Id="rId1" Type="{REL}/drawing" Target="../drawings/drawing1.xml"/>']),
        "xl/worksheets/_rels/sheet2.xml.rels": rels([f'<Relationship Id="rId1" Type="{REL}/drawing" Target="../drawings/drawing2.xml"/>']),
        "xl/drawings/drawing1.xml": wsdr(drawing1),
        "xl/drawings/_rels/drawing1.xml.rels": rels(drawing1_rels),
        "xl/drawings/drawing2.xml": wsdr([anchor((1, 2), (8, 16), "rId1", 2, "Chart 1")]),
        "xl/drawings/_rels/drawing2.xml.rels": rels([f'<Relationship Id="rId1" Type="{REL}/chart" Target="../charts/chart8.xml"/>']),
        "xl/media/image1.png": tiny_png(),
        "xl/theme/theme1.xml": theme_xml(),
        "xl/styles.xml": styles,
        "xl/sharedStrings.xml": shared,
    }
    for i, body in enumerate(parts_list + [doughnut]):
        files[f"xl/charts/chart{i + 1}.xml"] = chart_space(body)
    write("charts.xlsx", files)


def conditional():
    """Conditional formats of every kind Excel writes, in its XML shapes:
    cell value, text, blanks, errors, duplicates, top/bottom, averages, dates,
    a formula, a colour scale, data bars with Excel 2010's extension (negative
    bars), icon sets, and an Excel 2010 rule kept wholly in the sheet's
    extLst. Formats are dxfs in styles.xml: plain and theme colours, a border,
    a number format. Elements are out of priority order on purpose."""
    x14 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"
    xm = "http://schemas.microsoft.com/office/excel/2006/main"
    styles = (
        f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<styleSheet xmlns="{MAIN}">'
        '<numFmts count="1"><numFmt numFmtId="164" formatCode="0.0%"/></numFmts>'
        '<fonts count="1"><font><sz val="11"/><color theme="1"/><name val="Calibri"/><family val="2"/><scheme val="minor"/></font></fonts>'
        '<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>'
        '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>'
        '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
        '<cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'
        '<xf numFmtId="14" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/></cellXfs>'
        '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>'
        '<dxfs count="6">'
        '<dxf><font><color rgb="FF9C0006"/></font><fill><patternFill><bgColor rgb="FFFFC7CE"/></patternFill></fill></dxf>'
        '<dxf><font><color rgb="FF9C5700"/></font><fill><patternFill><bgColor rgb="FFFFEB9C"/></patternFill></fill></dxf>'
        '<dxf><font><color rgb="FF006100"/></font><fill><patternFill><bgColor rgb="FFC6EFCE"/></patternFill></fill></dxf>'
        '<dxf><font><b/><color theme="4"/></font><border><bottom style="thin"><color rgb="FFFF0000"/></bottom></border></dxf>'
        '<dxf><numFmt numFmtId="165" formatCode="0.0&quot;!&quot;"/></dxf>'
        '<dxf><font><i/><strike/></font></dxf>'
        '</dxfs><tableStyles count="0" defaultTableStyle="TableStyleMedium2" defaultPivotStyle="PivotStyleLight16"/></styleSheet>'
    )
    fruit = ["apple", "Banana", "cherry", "apple pie", "date", "", "Grape", "banana", "fig", "kiwi"]
    dups = [1, 2, 2, 3, 4, 4, 4, 5, 6, 7]
    rows = ""
    for i in range(10):
        r = i + 1
        cells = f'<c r="A{r}"><v>{r}</v></c>'
        if fruit[i]:
            cells += f'<c r="B{r}" t="inlineStr"><is><t>{fruit[i]}</t></is></c>'
        cells += f'<c r="C{r}"><v>{dups[i]}</v></c><c r="D{r}"><v>{(i + 1) * 10}</v></c>'
        if r == 2:
            cells += '<c r="E2" t="e"><f>1/0</f><v>#DIV/0!</v></c>'
        elif r % 3 == 0:
            cells += f'<c r="E{r}" t="inlineStr"><is><t>x</t></is></c>'
        if r <= 3:
            # 2026-11-01, 2026-10-15, 2026-11-22
            cells += f'<c r="F{r}" s="1"><v>{[46327, 46310, 46348][i]}</v></c>'
        cells += f'<c r="G{r}"><v>{i - 5}</v></c><c r="H{r}"><v>{r}</v></c><c r="I{r}"><v>{r * 2}</v></c>'
        rows += f'<row r="{r}">{cells}</row>'
    cf = (
        '<conditionalFormatting sqref="D1:D10"><cfRule type="top10" dxfId="2" priority="8" rank="3"/>'
        '<cfRule type="top10" dxfId="0" priority="9" percent="1" bottom="1" rank="20"/>'
        '<cfRule type="aboveAverage" dxfId="5" priority="10"/>'
        '<cfRule type="aboveAverage" dxfId="1" priority="11" aboveAverage="0" stdDev="1"/></conditionalFormatting>'
        '<conditionalFormatting sqref="A1:A10"><cfRule type="cellIs" dxfId="3" priority="1" stopIfTrue="1" operator="equal"><formula>7</formula></cfRule>'
        '<cfRule type="cellIs" dxfId="0" priority="2" operator="greaterThan"><formula>5</formula></cfRule>'
        '<cfRule type="cellIs" dxfId="1" priority="3" operator="between"><formula>2</formula><formula>3</formula></cfRule></conditionalFormatting>'
        '<conditionalFormatting sqref="B1:B10"><cfRule type="containsText" dxfId="2" priority="4" operator="containsText" text="an"><formula>NOT(ISERROR(SEARCH("an",B1)))</formula></cfRule>'
        '<cfRule type="beginsWith" dxfId="3" priority="5" operator="beginsWith" text="a"><formula>LEFT(B1,LEN("a"))="a"</formula></cfRule>'
        '<cfRule type="endsWith" dxfId="5" priority="6" operator="endsWith" text="e"><formula>RIGHT(B1,LEN("e"))="e"</formula></cfRule>'
        '<cfRule type="notContainsText" dxfId="4" priority="7" operator="notContains" text="i"><formula>ISERROR(SEARCH("i",B1))</formula></cfRule></conditionalFormatting>'
        '<conditionalFormatting sqref="C1:C10"><cfRule type="duplicateValues" dxfId="0" priority="12"/><cfRule type="uniqueValues" dxfId="2" priority="13"/></conditionalFormatting>'
        '<conditionalFormatting sqref="E1:E10"><cfRule type="containsErrors" dxfId="0" priority="14"><formula>ISERROR(E1)</formula></cfRule>'
        '<cfRule type="containsBlanks" dxfId="1" priority="15"><formula>LEN(TRIM(E1))=0</formula></cfRule></conditionalFormatting>'
        '<conditionalFormatting sqref="F1:F3"><cfRule type="timePeriod" dxfId="2" priority="16" timePeriod="lastMonth">'
        '<formula>AND(MONTH(F1)=MONTH(EDATE(TODAY(),0-1)),YEAR(F1)=YEAR(EDATE(TODAY(),0-1)))</formula></cfRule>'
        '<cfRule type="timePeriod" dxfId="0" priority="17" timePeriod="today"><formula>FLOOR(F1,1)=TODAY()</formula></cfRule></conditionalFormatting>'
        '<conditionalFormatting sqref="G1:G10"><cfRule type="dataBar" priority="18"><dataBar><cfvo type="min"/><cfvo type="max"/><color rgb="FF638EC6"/></dataBar>'
        f'<extLst><ext uri="{{B025F937-C7B1-47D3-B67F-A62EFF666E3E}}" xmlns:x14="{x14}"><x14:id>{{9C8D4F5E-0A1B-4C2D-8E3F-405162738495}}</x14:id></ext></extLst></cfRule>'
        '<cfRule type="colorScale" priority="19"><colorScale><cfvo type="min"/><cfvo type="percentile" val="50"/><cfvo type="max"/>'
        '<color rgb="FFF8696B"/><color rgb="FFFFEB84"/><color rgb="FF63BE7B"/></colorScale></cfRule></conditionalFormatting>'
        '<conditionalFormatting sqref="H1:H10"><cfRule type="iconSet" priority="20"><iconSet iconSet="3Arrows"><cfvo type="percent" val="0"/>'
        '<cfvo type="percent" val="33"/><cfvo type="percent" val="67"/></iconSet></cfRule></conditionalFormatting>'
        '<conditionalFormatting sqref="I1:I10"><cfRule type="expression" dxfId="5" priority="21"><formula>$A1&gt;8</formula></cfRule></conditionalFormatting>'
    )
    ext = (
        f'<extLst><ext uri="{{78C0D931-6437-407d-A8EE-F0AAD7539E65}}" xmlns:x14="{x14}"><x14:conditionalFormattings>'
        f'<x14:conditionalFormatting xmlns:xm="{xm}"><x14:cfRule type="dataBar" id="{{9C8D4F5E-0A1B-4C2D-8E3F-405162738495}}">'
        '<x14:dataBar minLength="0" maxLength="100" border="1" negativeBarBorderColorSameAsPositive="0"><x14:cfvo type="autoMin"/><x14:cfvo type="autoMax"/>'
        '<x14:borderColor rgb="FF638EC6"/><x14:negativeFillColor rgb="FFFF0000"/><x14:negativeBorderColor rgb="FFFF0000"/><x14:axisColor rgb="FF000000"/></x14:dataBar>'
        '</x14:cfRule><xm:sqref>G1:G10</xm:sqref></x14:conditionalFormatting>'
        f'<x14:conditionalFormatting xmlns:xm="{xm}"><x14:cfRule type="iconSet" priority="22" id="{{1A2B3C4D-5E6F-4A1B-8C2D-3E4F5A6B7C8D}}">'
        '<x14:iconSet iconSet="3Stars"><x14:cfvo type="percent"><xm:f>0</xm:f></x14:cfvo><x14:cfvo type="percent"><xm:f>33</xm:f></x14:cfvo>'
        '<x14:cfvo type="percent"><xm:f>67</xm:f></x14:cfvo></x14:iconSet></x14:cfRule><xm:sqref>I1:I10</xm:sqref></x14:conditionalFormatting>'
        '</x14:conditionalFormattings></ext></extLst>'
    )
    body = sheet(rows).replace("</worksheet>", "")
    body = body.replace('<pageMargins', cf + '<pageMargins') + ext + "</worksheet>"
    content_types = CONTENT_TYPES.replace(
        '<Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>', ""
    ).replace('<Override PartName="/xl/calcChain.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.calcChain+xml"/>', "")
    write("conditional.xlsx", {
        "[Content_Types].xml": content_types,
        "_rels/.rels": ROOT_RELS,
        "xl/workbook.xml": workbook(["Rules"]),
        "xl/_rels/workbook.xml.rels": workbook_rels(["worksheets/sheet1.xml"]).replace(
            f'<Relationship Id="rId4" Type="{REL}/calcChain" Target="calcChain.xml"/>', ""
        ),
        "xl/worksheets/sheet1.xml": body,
        "xl/sharedStrings.xml": f'<sst xmlns="{MAIN}" count="0" uniqueCount="0"/>',
        "xl/styles.xml": styles,
    })


def tables():
    """A table (with a filter and a sort) and two notes, as Excel writes them,
    for inserting and deleting rows and columns: the table's range and
    columns, and the notes' cells and boxes, must follow."""
    def inline(r, t):
        return f'<c r="{r}" t="inlineStr"><is><t>{t}</t></is></c>'
    def n(r, v):
        return f'<c r="{r}"><v>{v}</v></c>'
    rows = (
        '<row r="1">' + inline("A1", "Item") + inline("B1", "Qty") + inline("C1", "Price") + "</row>"
        '<row r="2">' + inline("A2", "Tent") + n("B2", 2) + n("C2", 50) + "</row>"
        '<row r="3">' + inline("A3", "Lamp") + n("B3", 3) + n("C3", 20) + "</row>"
        '<row r="4">' + inline("A4", "Stove") + n("B4", 1) + n("C4", 80) + "</row>"
        '<row r="6">' + inline("E6", "Aside") + "</row>"
    )
    data = (
        f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<worksheet xmlns="{MAIN}" xmlns:r="{REL}">'
        '<dimension ref="A1:E6"/><sheetViews><sheetView workbookViewId="0"/></sheetViews><sheetFormatPr defaultRowHeight="15"/>'
        f'<sheetData>{rows}</sheetData>'
        '<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>'
        '<legacyDrawing r:id="rId2"/><tableParts count="1"><tablePart r:id="rId1"/></tableParts></worksheet>'
    )
    table = (
        f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<table xmlns="{MAIN}" id="1" name="Sales" displayName="Sales" ref="A1:C4" totalsRowShown="0">'
        '<autoFilter ref="A1:C4"><filterColumn colId="2"><customFilters><customFilter operator="greaterThan" val="10"/></customFilters></filterColumn></autoFilter>'
        '<sortState ref="A2:C4"><sortCondition ref="C2:C4"/></sortState>'
        '<tableColumns count="3"><tableColumn id="1" name="Item"/><tableColumn id="2" name="Qty"/><tableColumn id="3" name="Price"/></tableColumns>'
        '<tableStyleInfo name="TableStyleMedium2" showFirstColumn="0" showLastColumn="0" showRowStripes="1" showColumnStripes="0"/></table>'
    )
    comments = (
        f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<comments xmlns="{MAIN}"><authors><author>Author</author></authors><commentList>'
        '<comment ref="B3" authorId="0"><text><r><t>Check stock</t></r></text></comment>'
        '<comment ref="E6" authorId="0"><text><r><t>Not in the table</t></r></text></comment>'
        '</commentList></comments>'
    )
    def note(sid, anchor, row, col):
        return (
            f'<v:shape id="_x0000_s{sid}" type="#_x0000_t202" style="position:absolute;margin-left:59.25pt;margin-top:1.5pt;width:108pt;height:59.25pt;z-index:1;visibility:hidden" fillcolor="#ffffe1" o:insetmode="auto">'
            '<v:fill color2="#ffffe1"/><v:shadow on="t" color="black" obscured="t"/><v:path o:connecttype="none"/>'
            '<v:textbox style="mso-direction-alt:auto"><div style="text-align:left"></div></v:textbox>'
            f'<x:ClientData ObjectType="Note"><x:MoveWithCells/><x:SizeWithCells/><x:Anchor>{anchor}</x:Anchor><x:AutoFill>False</x:AutoFill>'
            f'<x:Row>{row}</x:Row><x:Column>{col}</x:Column></x:ClientData></v:shape>'
        )
    vml = (
        '<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel">'
        '<o:shapelayout v:ext="edit"><o:idmap v:ext="edit" data="1"/></o:shapelayout>'
        '<v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202" path="m,l,21600r21600,l21600,xe"><v:stroke joinstyle="miter"/><v:path gradientshapeok="t" o:connecttype="rect"/></v:shapetype>'
        + note(1025, "2, 15, 1, 10, 4, 15, 5, 4", 2, 1)
        + note(1026, "5, 15, 4, 10, 7, 15, 8, 4", 5, 4)
        + "</xml>"
    )
    types = CONTENT_TYPES.replace(
        '<Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>', ""
    ).replace(
        '<Override PartName="/xl/calcChain.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.calcChain+xml"/>',
        '<Override PartName="/xl/tables/table1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/>'
        '<Override PartName="/xl/comments1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml"/>',
    ).replace(
        '<Default Extension="xml" ContentType="application/xml"/>',
        '<Default Extension="xml" ContentType="application/xml"/><Default Extension="vml" ContentType="application/vnd.openxmlformats-officedocument.vmlDrawing"/>',
    )
    sheet_rels = (
        f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="{PKG}">'
        f'<Relationship Id="rId1" Type="{REL}/table" Target="../tables/table1.xml"/>'
        f'<Relationship Id="rId2" Type="{REL}/vmlDrawing" Target="../drawings/vmlDrawing1.vml"/>'
        f'<Relationship Id="rId3" Type="{REL}/comments" Target="../comments1.xml"/>'
        "</Relationships>"
    )
    write("tables.xlsx", {
        "[Content_Types].xml": types,
        "_rels/.rels": ROOT_RELS,
        "xl/workbook.xml": workbook(["Data"]),
        "xl/_rels/workbook.xml.rels": workbook_rels(["worksheets/sheet1.xml"]).replace(
            f'<Relationship Id="rId4" Type="{REL}/calcChain" Target="calcChain.xml"/>', ""
        ),
        "xl/worksheets/sheet1.xml": data,
        "xl/worksheets/_rels/sheet1.xml.rels": sheet_rels,
        "xl/tables/table1.xml": table,
        "xl/comments1.xml": comments,
        "xl/drawings/vmlDrawing1.vml": vml,
        "xl/sharedStrings.xml": f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<sst xmlns="{MAIN}" count="0" uniqueCount="0"/>',
        "xl/styles.xml": STYLES,
    })


if __name__ == "__main__":
    excel_style()
    rows_20k()
    layout()
    unsupported()
    views()
    styled()
    validation()
    conditional()
    charts()
    pivots()
    tables()
