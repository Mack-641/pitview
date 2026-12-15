#!/usr/bin/env python3
"""Builds hostile test files in ./samples/hostile/ (not shipped, ignored by git).

  zip-bomb.docx      a real Word file with a 1 GB part of zeros packed to ~1 MB
  huge-merge.xlsx    the sample workbook with a merge covering the whole sheet (A1:XFD1048576)
  many-merges.xlsx   50,000 small merges
  wide.xlsx          1,000 columns (past ZZ)
  tall.xlsx          200,000 rows
  big.csv            200,000 rows
  old-binary.xlsx    an old binary (OLE) header with an .xlsx name
  not-office.pptx    plain text with a .pptx name

Run `npm run samples` first, since the first two start from samples/sample.*.
"""
import csv, os, re, shutil, zipfile

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
SRC = os.path.join(ROOT, "samples")
OUT = os.path.join(SRC, "hostile")
os.makedirs(OUT, exist_ok=True)


def copy_zip(src, dst, change=None, extra=None):
    with zipfile.ZipFile(src) as zin, zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if change:
                data = change(item.filename, data)
            zout.writestr(item, data)
        if extra:
            extra(zout)


def zip_bomb():
    def add(z):
        chunk = bytes(16 * 1024 * 1024)
        info = zipfile.ZipInfo("word/bomb.xml")
        info.compress_type = zipfile.ZIP_DEFLATED
        with z.open(info, "w") as f:
            for _ in range(64):  # 64 x 16 MB = 1 GB
                f.write(chunk)
    copy_zip(os.path.join(SRC, "sample.docx"), os.path.join(OUT, "zip-bomb.docx"), extra=add)


def merge_into(xml, cells):
    if "<mergeCells" in xml:
        return re.sub(r"<mergeCells[^>]*>", lambda m: m.group(0) + cells, xml, count=1)
    return xml.replace("</sheetData>", f"</sheetData><mergeCells>{cells}</mergeCells>", 1)


def huge_merge():
    def change(name, data):
        if name == "xl/worksheets/sheet1.xml":
            return merge_into(data.decode(), '<mergeCell ref="A1:XFD1048576"/>').encode()
        return data
    copy_zip(os.path.join(SRC, "sample.xlsx"), os.path.join(OUT, "huge-merge.xlsx"), change)


def write_sheet(path, rows_xml, dim, merges=""):
    files = {
        "[Content_Types].xml": '<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>',
        "_rels/.rels": '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>',
        "xl/workbook.xml": '<?xml version="1.0" encoding="UTF-8"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>',
        "xl/_rels/workbook.xml.rels": '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>',
    }
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for k, v in files.items():
            z.writestr(k, v)
        with z.open("xl/worksheets/sheet1.xml", "w") as f:
            f.write(f'<?xml version="1.0" encoding="UTF-8"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><dimension ref="{dim}"/><sheetData>'.encode())
            for chunk in rows_xml:
                f.write(chunk.encode())
            f.write(b"</sheetData>")
            if merges:
                f.write(f"<mergeCells>{merges}</mergeCells>".encode())
            f.write(b"</worksheet>")


def col_name(n):
    s = ""
    while n:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


def wide():
    cols = 1000
    rows = (
        "<row r=\"%d\">%s</row>" % (r, "".join(f'<c r="{col_name(c)}{r}"><v>{r * c}</v></c>' for c in range(1, cols + 1)))
        for r in range(1, 21)
    )
    write_sheet(os.path.join(OUT, "wide.xlsx"), rows, f"A1:{col_name(cols)}20")


def tall():
    n = 200_000
    rows = (
        f'<row r="{r}"><c r="A{r}"><v>{r}</v></c><c r="B{r}" t="inlineStr"><is><t>Row {r}</t></is></c><c r="C{r}"><v>{r * 1.5}</v></c></row>'
        for r in range(1, n + 1)
    )
    write_sheet(os.path.join(OUT, "tall.xlsx"), rows, f"A1:C{n}")


def many_merges():
    n = 50_000
    rows = (f'<row r="{r}"><c r="A{r}"><v>{r}</v></c></row>' for r in range(1, 2 * n + 1, 2))
    merges = "".join(f'<mergeCell ref="A{2 * i + 1}:B{2 * i + 2}"/>' for i in range(n))
    write_sheet(os.path.join(OUT, "many-merges.xlsx"), rows, f"A1:B{2 * n}", merges)


def big_csv():
    with open(os.path.join(OUT, "big.csv"), "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        w.writerow(["id", "name", "amount", "date", "note"])
        for i in range(200_000):
            w.writerow([i, f"Customer {i}", f"{i * 1.37:.2f}", "2026-12-14", "ok" if i % 7 else 'has "quotes", commas'])


def not_office():
    with open(os.path.join(OUT, "old-binary.xlsx"), "wb") as f:
        f.write(bytes([0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1]) + bytes(4088))
    with open(os.path.join(OUT, "not-office.pptx"), "w") as f:
        f.write("This is just text with a .pptx name.\n")


if __name__ == "__main__":
    for fn in (zip_bomb, huge_merge, wide, tall, many_merges, big_csv, not_office):
        fn()
    for name in sorted(os.listdir(OUT)):
        print(f"{name:20} {os.path.getsize(os.path.join(OUT, name)):>12,} bytes")
