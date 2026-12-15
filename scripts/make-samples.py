"""Make the sample Word, Excel, PowerPoint and CSV files used for testing LiteOffice.

Needs: pip install python-docx openpyxl python-pptx
Writes into ./samples/
"""
import csv
import datetime as dt
import os
import shutil
import subprocess
import tempfile

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Pt, RGBColor
from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, PieChart, Reference
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from pptx import Presentation
from pptx.chart.data import CategoryChartData, XyChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION
from pptx.dml.color import RGBColor as PRGB
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN
from pptx.util import Emu, Inches, Pt as PPt

OUT = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "samples")
os.makedirs(OUT, exist_ok=True)

TAN = RGBColor(0xB5, 0x75, 0x3C)


def make_docx():
    d = Document()
    d.core_properties.title = "Dog walking service: Quarterly report"
    d.core_properties.author = "LiteOffice samples"
    h = d.add_heading("Dog walking service: Quarterly report", 0)
    p = d.add_paragraph()
    p.add_run("Prepared for the ").italic = True
    r = p.add_run("Pitbull Pack")
    r.bold = True
    r.font.color.rgb = TAN
    p.add_run(" committee, Q4 2026.").italic = True

    d.add_heading("Summary", level=1)
    d.add_paragraph(
        "Walks grew steadily through the quarter. Weekend demand is now higher than weekday "
        "demand, so we added two Saturday slots and a Sunday afternoon slot. Feedback from "
        "owners stayed positive, with most comments about punctuality and photo updates."
    )
    for item in ("Walks booked: 1,284 (up 18%)", "New dogs signed up: 46", "Average rating: 4.8 out of 5"):
        d.add_paragraph(item, style="List Bullet")

    d.add_heading("Walks by month", level=1)
    t = d.add_table(rows=1, cols=4)
    t.style = "Light Grid Accent 2"
    hdr = t.rows[0].cells
    for c, txt in zip(hdr, ("Month", "Weekday", "Weekend", "Total")):
        c.text = txt
    for m, a, b in (("October", 240, 168), ("November", 236, 190), ("December", 228, 222)):
        row = t.add_row().cells
        for c, v in zip(row, (m, a, b, a + b)):
            c.text = str(v)

    d.add_heading("Next steps", level=1)
    for item in ("Hire one more walker for weekends", "Trial a puppy socialisation group", "Send owners a short survey in January"):
        d.add_paragraph(item, style="List Number")
    q = d.add_paragraph("“A tired dog is a happy dog.”")
    q.alignment = WD_ALIGN_PARAGRAPH.CENTER
    q.runs[0].font.size = Pt(14)
    q.runs[0].italic = True
    d.add_page_break()
    d.add_heading("Appendix: routes", level=1)
    for i in range(1, 6):
        d.add_paragraph(f"Route {i}: park loop, {2 + i * 0.5:.1f} km, about {25 + i * 5} minutes.")
    d.save(os.path.join(OUT, "sample.docx"))


def make_xlsx():
    wb = Workbook()
    ws = wb.active
    ws.title = "Budget"
    head_fill = PatternFill("solid", fgColor="B5753C")
    thin = Side(style="thin", color="E2D3BF")
    ws["A1"] = "Household budget 2026"
    ws["A1"].font = Font(name="Calibri", bold=True, size=14, color="2B2523")
    ws.merge_cells("A1:E1")
    headers = ["Item", "Category", "Monthly (R)", "Yearly (R)", "Share"]
    for i, h in enumerate(headers, 1):
        c = ws.cell(row=3, column=i, value=h)
        c.font = Font(name="Calibri", bold=True, color="FFFFFF")
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    rows = [
        ("Rent", "Home", 9500), ("Groceries", "Food", 4200), ("Dog food", "Pets", 850),
        ("Vet plan", "Pets", 420), ("Electricity", "Home", 1350), ("Internet", "Home", 699),
        ("Fuel", "Transport", 2600), ("Gym", "Health", 549), ("Savings", "Savings", 3000),
    ]
    for r, (item, cat, monthly) in enumerate(rows, start=4):
        ws.cell(row=r, column=1, value=item)
        ws.cell(row=r, column=2, value=cat)
        m = ws.cell(row=r, column=3, value=monthly)
        m.number_format = "#,##0.00"
        y = ws.cell(row=r, column=4, value=f"=C{r}*12")
        y.number_format = "#,##0.00"
        s = ws.cell(row=r, column=5, value=f"=C{r}/C{4 + len(rows)}")
        s.number_format = "0.0%"
        for col in range(1, 6):
            ws.cell(row=r, column=col).border = Border(bottom=thin)
    tr = 4 + len(rows)
    ws.cell(row=tr, column=1, value="Total").font = Font(name="Calibri", bold=True)
    t = ws.cell(row=tr, column=3, value=f"=SUM(C4:C{tr - 1})")
    t.number_format = "#,##0.00"
    t.font = Font(name="Calibri", bold=True)
    ty = ws.cell(row=tr, column=4, value=f"=SUM(D4:D{tr - 1})")
    ty.number_format = "#,##0.00"
    ty.font = Font(name="Calibri", bold=True)
    for col, w in zip("ABCDE", (18, 14, 14, 14, 10)):
        ws.column_dimensions[col].width = w
    ws.freeze_panes = "A4"

    ws2 = wb.create_sheet("Walks")
    ws2.append(["Date", "Dog", "Minutes", "Distance (km)", "Notes"])
    for c in ws2[1]:
        c.font = Font(name="Calibri", bold=True)
    start = dt.date(2026, 12, 1)
    dogs = ["Bella", "Max", "Rocky", "Luna", "Zeus"]
    for i in range(30):
        d = start + dt.timedelta(days=i)
        ws2.append([d, dogs[i % 5], 30 + (i * 7) % 35, round(2 + ((i * 3) % 9) * 0.4, 1), "Rain" if i % 9 == 0 else ""])
        ws2.cell(row=i + 2, column=1).number_format = "yyyy-mm-dd"
    ws2.column_dimensions["A"].width = 12
    ws2.column_dimensions["E"].width = 16
    ws2.sheet_properties.tabColor = "2F855A"

    # Charts. openpyxl saves no cached values, so the copy saved before LibreOffice
    # re-saves it (sample-charts-nocache.xlsx) tests reading the values from the cells.
    pie = PieChart()
    pie.title = "Monthly spend"
    pie.add_data(Reference(ws, min_col=3, min_row=3, max_row=tr - 1), titles_from_data=True)
    pie.set_categories(Reference(ws, min_col=1, min_row=4, max_row=tr - 1))
    pie.width, pie.height = 12, 8
    ws.add_chart(pie, "G3")
    bar = BarChart()
    bar.type = "col"
    bar.title = "Minutes walked"
    bar.y_axis.title = None
    bar.add_data(Reference(ws2, min_col=3, min_row=1, max_row=31), titles_from_data=True)
    bar.set_categories(Reference(ws2, min_col=2, min_row=2, max_row=31))
    bar.width, bar.height = 16, 7.5
    ws2.add_chart(bar, "G2")
    line = LineChart()
    line.title = "Distance (km)"
    line.add_data(Reference(ws2, min_col=4, min_row=1, max_row=31), titles_from_data=True)
    line.width, line.height = 16, 7.5
    ws2.add_chart(line, "G18")

    path = os.path.join(OUT, "sample.xlsx")
    wb.save(path)
    shutil.copy(path, os.path.join(OUT, "sample-charts-nocache.xlsx"))
    recalc(path)


def recalc(path):
    """openpyxl saves formulas without results. Excel files normally carry them, so let
    LibreOffice (if installed) open and re-save the file to fill them in."""
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if not soffice:
        print("LibreOffice not found: sample.xlsx formulas will show as uncalculated")
        return
    with tempfile.TemporaryDirectory() as tmp:
        subprocess.run([soffice, "--headless", "--calc", "--convert-to", "xlsx:Calc MS Excel 2007 XML",
                        "--outdir", tmp, path], check=True, capture_output=True, timeout=120)
        shutil.move(os.path.join(tmp, os.path.basename(path)), path)


def make_pptx():
    prs = Presentation()
    prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
    s = prs.slides.add_slide(prs.slide_layouts[0])
    s.shapes.title.text = "Pitbull Pack"
    s.placeholders[1].text = "Dog walking service • Q4 2026 review"

    s = prs.slides.add_slide(prs.slide_layouts[1])
    s.shapes.title.text = "What went well"
    body = s.placeholders[1].text_frame
    body.text = "Walks up 18% on last quarter"
    for t, lvl in (("Weekend slots full most weeks", 1), ("46 new dogs signed up", 0), ("Owner rating 4.8 out of 5", 0), ("Photo updates mentioned most", 1)):
        p = body.add_paragraph()
        p.text = t
        p.level = lvl

    s = prs.slides.add_slide(prs.slide_layouts[5])
    s.shapes.title.text = "Walks by month"
    rows, cols = 4, 4
    tbl = s.shapes.add_table(rows, cols, Inches(1.2), Inches(1.9), Inches(10.9), Inches(2.6)).table
    data = [("Month", "Weekday", "Weekend", "Total"), ("October", "240", "168", "408"), ("November", "236", "190", "426"), ("December", "228", "222", "450")]
    for r in range(rows):
        for c in range(cols):
            tbl.cell(r, c).text = data[r][c]
    box = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(1.2), Inches(5.0), Inches(10.9), Inches(1.2))
    box.fill.solid()
    box.fill.fore_color.rgb = PRGB(0xF1, 0xE6, 0xD6)
    box.line.color.rgb = PRGB(0xB5, 0x75, 0x3C)
    tf = box.text_frame
    tf.text = "Weekend walks overtook weekdays in December."
    tf.paragraphs[0].alignment = PP_ALIGN.CENTER
    tf.paragraphs[0].runs[0].font.size = PPt(22)
    tf.paragraphs[0].runs[0].font.color.rgb = PRGB(0x2B, 0x25, 0x23)

    s = prs.slides.add_slide(prs.slide_layouts[6])
    colours = [(0xB5, 0x75, 0x3C), (0x2E, 0x24, 0x22), (0xD7, 0x9A, 0x5A)]
    labels = ["Hire a weekend walker", "Puppy social group", "Owner survey"]
    for i, (col, label) in enumerate(zip(colours, labels)):
        shp = s.shapes.add_shape(MSO_SHAPE.OVAL if i == 1 else MSO_SHAPE.CHEVRON if i == 2 else MSO_SHAPE.ROUNDED_RECTANGLE,
                                 Inches(0.9 + i * 4.1), Inches(2.6), Inches(3.6), Inches(2.4))
        shp.fill.solid()
        shp.fill.fore_color.rgb = PRGB(*col)
        shp.line.fill.background()
        shp.text_frame.text = label
        shp.text_frame.paragraphs[0].alignment = PP_ALIGN.CENTER
        run = shp.text_frame.paragraphs[0].runs[0]
        run.font.size = PPt(20)
        run.font.bold = True
        run.font.color.rgb = PRGB(0xFF, 0xFF, 0xFF)
    tb = s.shapes.add_textbox(Inches(0.9), Inches(0.8), Inches(11), Inches(1))
    tb.text_frame.text = "Next steps"
    tb.text_frame.paragraphs[0].runs[0].font.size = PPt(40)
    tb.text_frame.paragraphs[0].runs[0].font.bold = True
    s.notes_slide.notes_text_frame.text = "Agree owners and dates for each step before January."

    s = prs.slides.add_slide(prs.slide_layouts[5])
    s.shapes.title.text = "Walks by month"
    cd = CategoryChartData()
    cd.categories = ["October", "November", "December"]
    cd.add_series("Weekday", (240, 236, 228))
    cd.add_series("Weekend", (168, 190, 222))
    ch = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(0.8), Inches(1.7), Inches(6.2), Inches(5.2), cd).chart
    ch.has_legend = True
    ch.legend.position = XL_LEGEND_POSITION.BOTTOM
    ch.legend.include_in_layout = False
    ch.plots[0].has_data_labels = True
    cd2 = CategoryChartData()
    cd2.categories = ["Weekday", "Weekend", "Puppy class"]
    cd2.add_series("Share of walks", (0.54, 0.38, 0.08), number_format="0%")
    pie = s.shapes.add_chart(XL_CHART_TYPE.DOUGHNUT, Inches(7.3), Inches(1.7), Inches(5.3), Inches(5.2), cd2).chart
    pie.has_legend = True
    pie.legend.position = XL_LEGEND_POSITION.RIGHT
    pie.plots[0].has_data_labels = True
    pie.plots[0].data_labels.number_format = "0%"
    pie.plots[0].data_labels.number_format_is_linked = False

    s = prs.slides.add_slide(prs.slide_layouts[5])
    s.shapes.title.text = "Bookings and rating"
    cd3 = CategoryChartData()
    cd3.categories = ["Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]
    cd3.add_series("Bookings", (310, 328, 352, 408, 426, 450))
    cd3.add_series("Cancellations", (22, 19, 25, 17, 14, 12))
    ln = s.shapes.add_chart(XL_CHART_TYPE.LINE_MARKERS, Inches(0.8), Inches(1.7), Inches(6.2), Inches(5.2), cd3).chart
    ln.has_legend = True
    ln.legend.position = XL_LEGEND_POSITION.BOTTOM
    ln.legend.include_in_layout = False
    xy = XyChartData()
    sr = xy.add_series("Walk length vs rating")
    for x, y in ((20, 4.1), (30, 4.4), (35, 4.5), (45, 4.7), (50, 4.8), (60, 4.9), (40, 4.6), (25, 4.2)):
        sr.add_data_point(x, y)
    sc = s.shapes.add_chart(XL_CHART_TYPE.XY_SCATTER, Inches(7.3), Inches(1.7), Inches(5.3), Inches(5.2), xy).chart
    sc.has_legend = False
    prs.save(os.path.join(OUT, "sample.pptx"))


def make_csv():
    with open(os.path.join(OUT, "sample.csv"), "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        w.writerow(["Dog", "Breed", "Age", "Weight (kg)", "Owner"])
        for row in (("Bella", "Pitbull", 3, 24.5, "Thandi"), ("Max", "Staffie", 5, 17.2, "Pieter"),
                    ("Rocky", "Pitbull mix", 2, 27.0, "Aisha"), ("Luna", "Boerboel", 4, 55.3, "Johan"),
                    ("Zeus", "Pitbull", 6, 29.8, "Lerato, \"Lee\"")):
            w.writerow(row)


def make_legacy():
    """The old .doc, .xls and .ppt formats, converted from the samples by LibreOffice."""
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if not soffice:
        print("LibreOffice not found: no .doc, .xls or .ppt samples")
        return
    for src, fmt in (("sample.docx", "doc:MS Word 97"), ("sample.xlsx", "xls:MS Excel 97"), ("sample.pptx", "ppt:MS PowerPoint 97")):
        subprocess.run([soffice, "--headless", "--convert-to", fmt, "--outdir", OUT, os.path.join(OUT, src)],
                       check=True, capture_output=True, timeout=180)


if __name__ == "__main__":
    make_docx(); make_xlsx(); make_pptx(); make_csv(); make_legacy()
    print("Wrote samples to", OUT)
