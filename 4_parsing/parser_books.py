"""Пример парсера: собирает весь каталог учебного сайта books.toscrape.com
(сайт сделан специально для тренировки парсинга) в Excel.
Обходит все страницы пагинации, заходит в карточку каждого товара, вежливая пауза между запросами."""
import re, time
from pathlib import Path
from urllib.parse import urljoin
import requests, pandas as pd
from bs4 import BeautifulSoup
from openpyxl.styles import Font, PatternFill

BASE = "https://books.toscrape.com/"
RATING = {"One": 1, "Two": 2, "Three": 3, "Four": 4, "Five": 5}
s = requests.Session(); s.headers["User-Agent"] = "Mozilla/5.0 (demo parser)"

def soup(url):
    for attempt in range(3):
        try:
            r = s.get(url, timeout=20); r.raise_for_status(); r.encoding = "utf-8"
            return BeautifulSoup(r.text, "lxml")
        except requests.RequestException:
            time.sleep(2 * (attempt + 1))
    raise RuntimeError(f"не открылась страница {url}")

def card(url):
    d = soup(url)
    t = {r.th.text: r.td.text for r in d.select("table.table tr")}
    return {"Название": d.h1.text,
            "Категория": d.select("ul.breadcrumb li a")[-1].text,
            "Цена, £": float(re.sub(r"[^\d.]", "", t["Price (incl. tax)"])),
            "Рейтинг": RATING[d.select_one("p.star-rating")["class"][1]],
            "В наличии, шт": int(re.search(r"\d+", t["Availability"]).group() or 0),
            "Артикул (UPC)": t["UPC"],
            "Ссылка": url,
            "Фото": urljoin(url, d.select_one("#product_gallery img")["src"])}

rows, page = [], urljoin(BASE, "catalogue/page-1.html")
while page:
    d = soup(page)
    for a in d.select("article.product_pod h3 a"):
        rows.append(card(urljoin(page, a["href"]))); time.sleep(0.2)
    nxt = d.select_one("li.next a"); page = urljoin(page, nxt["href"]) if nxt else None
    print(f"собрано {len(rows)}", flush=True)

out = Path(__file__).with_name("books_toscrape_katalog.xlsx")
with pd.ExcelWriter(out, engine="openpyxl") as xw:
    df = pd.DataFrame(rows); df.to_excel(xw, sheet_name="Каталог", index=False)
    ws = xw.sheets["Каталог"]
    for c in ws[1]: c.font = Font(bold=True, color="FFFFFF"); c.fill = PatternFill("solid", fgColor="1F4E79")
    for col, w in zip("ABCDEFGH", (48, 18, 9, 9, 13, 19, 40, 40)): ws.column_dimensions[col].width = w
    ws.freeze_panes = "A2"; ws.auto_filter.ref = ws.dimensions
print("готово:", len(df), "товаров ->", out.name)
