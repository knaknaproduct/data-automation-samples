"""Конвертирует прайс поставщика из PDF (таблица) или XML/YML в единый Excel:
Категория | Артикул | Наименование | Ед. | Цена, руб. | Остаток."""
import re, sys
import xml.etree.ElementTree as ET
from pathlib import Path
import pdfplumber, pandas as pd
from openpyxl.styles import Font, PatternFill

COLS = ["Категория", "Артикул", "Наименование", "Ед.", "Цена, руб.", "Остаток"]

def from_pdf(path):
    rows, cat = [], None
    with pdfplumber.open(path) as pdf:
        for page in pdf.pages:
            for t in page.extract_tables():
                for r in t:
                    r = [(c or "").strip() for c in r]
                    if r[0] == "Код": continue                      # заголовок таблицы
                    if r[0] and not any(r[1:]): cat = r[0]; continue   # строка-группа
                    price = float(re.sub(r"[^\d,]", "", r[3]).replace(",", "."))
                    qty = 0 if "заказ" in r[4] else int(r[4])
                    rows.append([cat, r[0], r[1], r[2], price, qty])
    return rows

def from_xml(path):
    shop = ET.parse(path).getroot().find("shop")
    cats = {c.get("id"): c.text for c in shop.iter("category")}
    return [[cats[o.findtext("categoryId")], o.get("id"), o.findtext("name"), o.find("param[@name='Ед']").text,
             float(o.findtext("price")), int(o.findtext("count"))] for o in shop.iter("offer")]

def save(rows, out):
    df = pd.DataFrame(rows, columns=COLS)
    with pd.ExcelWriter(out, engine="openpyxl") as xw:
        df.to_excel(xw, sheet_name="Прайс", index=False)
        ws = xw.sheets["Прайс"]
        for c in ws[1]: c.font = Font(bold=True, color="FFFFFF"); c.fill = PatternFill("solid", fgColor="1F6E43")
        for r in ws.iter_rows(min_row=2, min_col=5, max_col=5):
            r[0].number_format = '# ##0.00'
        for col, w in zip("ABCDEF", (16, 11, 44, 6, 12, 10)): ws.column_dimensions[col].width = w
        ws.freeze_panes = "A2"; ws.auto_filter.ref = ws.dimensions
    return len(df)

if __name__ == "__main__":
    root = Path(__file__).resolve().parent.parent
    for src in sorted((root / "до" / "прайс").iterdir()):
        conv = {".pdf": from_pdf, ".xml": from_xml}.get(src.suffix.lower())
        if conv:
            out = root / "после" / "прайс" / f"{src.stem}_из_{src.suffix[1:].upper()}.xlsx"
            print(src.name, "->", out.name, save(conv(src), out), "строк")
