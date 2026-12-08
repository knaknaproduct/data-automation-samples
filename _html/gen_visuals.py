"""Собирает HTML обложек (660x440) и кейсов (990x660) из реальных результатов примеров и рендерит их Chrome в JPG 1320x880."""
import subprocess, html
from pathlib import Path
import pandas as pd
from PIL import Image

R = Path(__file__).resolve().parent.parent; H = R / "_html"
CHROME = "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome"
FONTS = '<link href="https://fonts.googleapis.com/css2?family=Manrope:wght@500;600;700;800&family=Unbounded:wght@600;700&display=swap" rel="stylesheet">'
BASE = """*{box-sizing:border-box;margin:0;padding:0}body{font-family:Manrope,sans-serif;overflow:hidden}
table{border-collapse:collapse;width:100%;font-size:11px;background:#fff;color:#1d1f23}
th{background:var(--th,#1F6E43);color:#fff;text-align:left;padding:5px 7px;font-weight:700;white-space:nowrap}
td{padding:4px 7px;border-bottom:1px solid #e6e6e6;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;max-width:220px}
tr:nth-child(even) td{background:#f6f8f7}.xl{border-radius:10px;overflow:hidden;box-shadow:0 18px 40px rgba(0,0,0,.25)}
.xlbar{background:#1F6E43;color:#fff;font-size:11px;font-weight:700;padding:6px 10px;display:flex;gap:6px;align-items:center}
.xlbar i{width:8px;height:8px;border-radius:50%;background:rgba(255,255,255,.5)}"""

def esc(v):
    if isinstance(v, float) and not pd.isna(v): return f"{v:,.2f}".replace(",", " ").replace(".", ",")
    return "" if pd.isna(v) else html.escape(str(v))
def table(df, n, th=None):
    st = f' style="--th:{th}"' if th else ""
    return f'<table{st}><tr>{"".join(f"<th>{esc(c)}</th>" for c in df.columns)}</tr>' + "".join(
        "<tr>" + "".join(f"<td>{esc(v)}</td>" for v in r) + "</tr>" for r in df.head(n).itertuples(index=False)) + "</table>"
def xl(name, inner, color="#1F6E43"):
    return f'<div class="xl"><div class="xlbar" style="background:{color}"><i></i><i></i><i></i>&nbsp;{name}</div>{inner}</div>'

def render(name, body, w, h, css, bg):
    p = H / f"{name}.html"
    p.write_text(f"<!doctype html><meta charset=utf-8>{FONTS}<style>{BASE}html,body{{width:{w}px;height:{h}px;background:{bg}}}{css}</style>{body}", encoding="utf-8")
    png = H / f"{name}.png"; scale = 1320 / w
    subprocess.run([CHROME, "--headless", "--disable-gpu", "--hide-scrollbars", f"--force-device-scale-factor={scale}",
                    "--virtual-time-budget=4000", f"--window-size={w},{h}", f"--screenshot={png}", p.as_uri()], capture_output=True)
    out = R / ("covers" if w == 660 else "cases") / f"{name}.jpg"
    Image.open(png).convert("RGB").save(out, quality=90); png.unlink(); print("ok", out.name)

# ---------- обложки ----------
COVER_CSS = """body{color:#fff;position:relative;background:var(--bg)}
.glow{position:absolute;inset:0;background:radial-gradient(420px 300px at 85% 30%,var(--glow),transparent 70%)}
.left{position:absolute;left:32px;top:32px;bottom:28px;width:262px;display:flex;flex-direction:column;z-index:3}
.tag{font-size:11px;font-weight:700;letter-spacing:.14em;text-transform:uppercase;color:var(--acc);margin-bottom:12px}
h1{font-family:Unbounded,sans-serif;font-weight:700;font-size:25px;line-height:1.14}
ul{list-style:none;margin-top:18px;display:flex;flex-direction:column;gap:8px}
li{font-size:13.5px;font-weight:600;display:flex;gap:9px;align-items:center}
li::before{content:"✓";width:17px;height:17px;flex:none;border-radius:50%;background:var(--acc);color:#111;font-size:11px;font-weight:800;display:grid;place-items:center}
.price{margin-top:auto}.price b{font-family:Unbounded,sans-serif;font-size:21px;background:var(--acc);color:#111;padding:8px 14px;border-radius:12px;display:inline-block}
.right{position:absolute;left:318px;top:38px;right:-40px;bottom:-30px;z-index:2}"""
def cover(name, tag, title, items, price, right, bg, glow, acc, extra_css=""):
    body = f"""<div class=glow></div><div class=left><div class=tag>{tag}</div><h1>{title}</h1>
<ul>{"".join(f"<li>{i}</li>" for i in items)}</ul><div class=price><b>{price}</b></div></div><div class=right>{right}</div>"""
    render(name, body, 660, 440, COVER_CSS + f":root{{--bg:{bg};--glow:{glow};--acc:{acc}}}" + extra_css, bg)

base = pd.read_excel(R / "1_excel/после/база_клиентов.xlsx")[["ФИО", "Телефон", "Город"]]
raw = pd.read_csv(R / "1_excel/до/crm_vygruzka.csv", sep=";", encoding="cp1251", dtype=str)[["ФИО", "Телефон", "E-mail"]]
price = pd.read_excel(R / "1_excel/после/прайс/prais_postavshchik_из_PDF.xlsx")
books_p = R / "4_parsing/books_toscrape_katalog.xlsx"
books = pd.read_excel(books_p) if books_p.exists() else None

cover("cover_6_excel", "Excel · CSV · Google Таблицы", "Объединю и&nbsp;очищу базы в&nbsp;Excel",
      ["Десятки файлов в один", "Без дублей и мусора", "Телефоны в одном формате", "Отчёт: что сделано"], "от 500 ₽",
      f'<div style="transform:rotate(-3deg);opacity:.55;margin:0 0 -40px 30px">{xl("было: crm_vygruzka.csv", table(raw, 5), "#7a3b3b")}</div>'
      f'<div style="position:relative">{xl("стало: база_клиентов.xlsx", table(base, 9))}</div>', "#10261b", "rgba(64,190,120,.35)", "#5fe39b")

cover("cover_7_price", "PDF · XML · YML → Excel", "Переведу прайс-лист в&nbsp;удобный Excel",
      ["Из PDF, XML, YML, Word", "Категории, артикулы, цены", "Цены числами, а не текстом", "Скрипт для обновлений"], "от 500 ₽",
      f'<img src="pdf_price.png" style="width:250px;border-radius:6px;transform:rotate(-4deg);opacity:.6;box-shadow:0 10px 30px rgba(0,0,0,.4)">'
      f'<div style="position:absolute;top:120px;left:30px;width:360px">{xl("prais_postavshchik.xlsx", table(price[["Артикул","Наименование","Цена, руб.","Остаток"]], 8))}</div>',
      "#1a1f2e", "rgba(90,140,255,.35)", "#8fb2ff")

if books is not None:
    cover("cover_9_parsing", "Парсинг сайтов → Excel", "Соберу каталог товаров или компаний в&nbsp;Excel",
          ["Все страницы и карточки", "Цены, фото, ссылки", "Повторный сбор по запросу", "Только открытые данные"], "от 1 000 ₽",
          f'<img src="site_books.png" style="width:330px;border-radius:8px;opacity:.55;box-shadow:0 10px 30px rgba(0,0,0,.4)">'
          f'<div style="position:absolute;top:110px;left:20px;width:380px">{xl("katalog.xlsx · " + str(len(books)) + " товаров", table(books[["Название","Цена, £","В наличии, шт"]], 9, "#1F4E79"), "#1F4E79")}</div>',
          "#0f1d2c", "rgba(70,150,255,.35)", "#6cc4ff")

foto = R / "5_foto"
befores = sorted((foto / "до").iterdir()); afters = sorted((foto / "после_WB").iterdir())
cover("cover_10_foto", "Wildberries · Ozon · Авито", "Обработаю сотни фото для маркетплейсов",
      ["Размер 900×1200 (3:4)", "Белый фон, товар по центру", "Сжатие без потери качества", "Переименую по артикулам"], "от 500 ₽",
      '<div style="display:grid;grid-template-columns:repeat(3,112px);gap:10px">' + "".join(
          f'<div style="background:#fff;border-radius:8px;overflow:hidden;box-shadow:0 8px 20px rgba(0,0,0,.3)"><img src="{a.as_uri()}" style="width:100%;display:block"><div style="color:#333;font-size:10px;font-weight:700;padding:4px 6px">{a.name}</div></div>'
          for a in afters[:5]) + '<div style="background:rgba(255,255,255,.08);border-radius:8px;display:grid;place-items:center;color:#fff;font-weight:800;font-size:13px;text-align:center">+ сотни<br>за минуты</div></div>',
      "#2a1630", "rgba(220,90,200,.35)", "#ff8de0")

cover("cover_11_calc", "Tilda · WordPress · HTML", "Сделаю калькулятор стоимости для сайта",
      ["Цена считается сразу", "Расчёт приходит в заявку", "Адаптив под телефон", "Встраивается в любой сайт"], "от 2 000 ₽",
      f'<img src="{(R/"3_kalkulyator/calc_pc.png").as_uri()}" style="width:400px;border-radius:12px;box-shadow:0 20px 40px rgba(0,0,0,.45)">'
      f'<img src="{(R/"3_kalkulyator/calc_mob.png").as_uri()}" style="position:absolute;left:205px;top:150px;width:110px;height:240px;object-fit:cover;object-position:top;border-radius:18px;border:5px solid #111;box-shadow:0 20px 40px rgba(0,0,0,.5)">',
      "#241710", "rgba(232,87,42,.4)", "#ff9a6b")

CHAT = """<div style="width:250px;height:420px;background:#cfd9e4;border-radius:26px;border:6px solid #111;overflow:hidden;font-size:11.5px;color:#111;display:flex;flex-direction:column;box-shadow:0 20px 40px rgba(0,0,0,.5)">
<div style="background:#fff;padding:9px 12px;font-weight:800">Бот записи · бот</div><div style="padding:10px;display:flex;flex-direction:column;gap:6px">
<div style="background:#fff;border-radius:10px;padding:7px 9px">Здравствуйте! Выберите услугу:</div>
<div style="display:grid;grid-template-columns:1fr 1fr;gap:4px">{}</div>
<div style="align-self:flex-end;background:#e2f7cf;border-radius:10px;padding:7px 9px">Стрижка</div>
<div style="background:#fff;border-radius:10px;padding:7px 9px">Когда удобно?</div>
<div style="display:grid;grid-template-columns:1fr 1fr 1fr;gap:4px">{}</div></div></div>"""
btn = lambda t: f'<div style="background:#4a6c8f;color:#fff;border-radius:7px;padding:6px 4px;text-align:center;font-weight:700">{t}</div>'
OWNER = """<div style="position:absolute;left:105px;top:262px;width:205px;background:#fff;color:#111;border-radius:12px;padding:10px 12px;font-size:11.5px;line-height:1.45;box-shadow:0 20px 40px rgba(0,0,0,.45)">
<b>🔔 Новая заявка</b><br>Услуга: Стрижка<br>Дата: пт, 15:00<br>Имя: Анна<br>Тел: +7 900 000-00-00<div style="margin-top:6px;font-size:10px;color:#1F6E43;font-weight:700">✓ добавлено в Google Таблицу</div></div>"""
cover("cover_8_bot", "Telegram-боты", "Создам Telegram-бота для приёма заявок",
      ["Кнопки, анкеты, квизы", "Заявки вам в личку", "Выгрузка в Google Таблицу", "Запуск на сервере"], "от 2 000 ₽",
      CHAT.format("".join(btn(t) for t in ["Стрижка", "Окрашивание", "Маникюр", "Укладка"]), "".join(btn(t) for t in ["Чт", "Пт", "Сб"])) + OWNER,
      "#0f2130", "rgba(42,171,238,.4)", "#5cc8ff")

# ---------- кейсы (990x660) ----------
CASE_CSS = """body{background:#f1efe9;color:#1d1f23;padding:34px 38px}
h2{font-family:Unbounded,sans-serif;font-size:24px;margin-bottom:6px}.sub{color:#666;font-size:14px;margin-bottom:22px}
.cols{display:grid;grid-template-columns:1fr 46px 1.25fr;align-items:start}.arrow{font-size:34px;text-align:center;margin-top:120px;color:#999}
.lbl{font-size:12px;font-weight:800;letter-spacing:.12em;text-transform:uppercase;margin-bottom:8px;color:#999}.lbl.g{color:#1F6E43}
.stats{display:flex;gap:10px;margin-top:16px}.stats div{background:#fff;border-radius:12px;padding:10px 14px;font-size:12px;color:#666}
.stats b{display:block;font-size:22px;color:#1d1f23}.note{position:absolute;bottom:16px;left:38px;font-size:11px;color:#999}"""
def case(name, title, sub, left, right, stats, note="Образец на вымышленных данных"):
    st = "".join(f"<div><b>{a}</b>{b}</div>" for a, b in stats)
    render(name, f'<h2>{title}</h2><p class=sub>{sub}</p><div class=cols><div><div class=lbl>Было</div>{left}</div><div class=arrow>→</div>'
           f'<div><div class="lbl g">Стало</div>{right}<div class=stats>{st}</div></div></div><p class=note>{note}</p>', 990, 660, CASE_CSS, "#f1efe9")

rawm = pd.read_excel(R / "1_excel/до/zayavki_sait.xlsx", dtype=str)
rep = pd.read_excel(R / "1_excel/после/база_клиентов.xlsx", sheet_name="Отчёт").set_index("Файл")["Строк с данными"]
case("case_excel_merge", "Объединение и чистка базы клиентов", "3 файла от разных отделов: CSV в кодировке Windows, Excel с шапкой, имя и фамилия в разных колонках",
     xl("crm_vygruzka.csv", table(raw, 7), "#7a3b3b") + "<div style='height:12px'></div>" + xl("zayavki_sait.xlsx", table(rawm.iloc[:, :3], 6), "#7a3b3b"),
     xl("база_клиентов.xlsx", table(pd.read_excel(R / "1_excel/после/база_клиентов.xlsx")[["ФИО", "Телефон", "E-mail", "Город"]], 15)),
     [(rep["Всего записей на входе"], "записей на входе"), (rep["Склеено дублей"], "дублей склеено"), (rep["Уникальных клиентов в итоге"], "чистых клиентов")])
case("case_excel_price", "Прайс поставщика из PDF и XML в Excel", "Таблица на 2 страницы PDF с группами и ценами текстом «1 161,40 руб.» и такой же прайс в YML",
     '<img src="pdf_price.png" style="width:100%;border-radius:8px;box-shadow:0 10px 30px rgba(0,0,0,.15)">',
     xl("prais_postavshchik.xlsx", table(price, 16)),
     [(len(price), "позиций"), ("2", "формата: PDF и XML"), ("100%", "совпадение результатов")])
if books is not None:
    case("case_parsing", "Парсинг каталога в Excel", "Учебный сайт books.toscrape.com: 50 страниц каталога + заход в карточку каждого товара",
         '<img src="site_books.png" style="width:100%;border-radius:8px;box-shadow:0 10px 30px rgba(0,0,0,.15)">',
         xl("books_toscrape_katalog.xlsx", table(books[["Название", "Категория", "Цена, £", "Рейтинг", "В наличии, шт"]], 13, "#1F4E79"), "#1F4E79"),
         [(len(books), "товаров"), (len(books.columns), "полей у товара"), (books["Категория"].nunique(), "категорий")],
         "books.toscrape.com - сайт, созданный специально для тренировки парсинга")
rep5 = pd.read_excel(foto / "отчёт_обработки.xlsx")
thumb = lambda p, cap: f'<div style="background:#fff;border-radius:8px;padding:6px;box-shadow:0 6px 16px rgba(0,0,0,.08)"><div style="height:120px;display:grid;place-items:center;background:#f7f7f7;overflow:hidden"><img src="{p.as_uri()}" style="max-width:100%;max-height:120px"></div><div style="font-size:10px;margin-top:4px;white-space:nowrap;overflow:hidden;text-overflow:ellipsis">{cap}</div></div>'
grid = lambda items: '<div style="display:grid;grid-template-columns:repeat(3,1fr);gap:8px">' + "".join(items) + "</div>"
case("case_foto", "Пакетная обработка фото для Wildberries", "Разные размеры и форматы, имена файлов как попало. На выходе 900×1200, белый фон, имена по артикулам",
     grid(thumb(p, f"{p.name}<br>{r['Размер было']} · {r['КБ было']} КБ") for p, (_, r) in zip(befores, rep5.sort_values("Было").iterrows())),
     grid([thumb(foto / "после_WB" / r["Стало"], f"<b>{r['Стало']}</b><br>900×1200 · {r['КБ стало']} КБ") for _, r in rep5.sort_values("Было").iterrows()]
          + [thumb(foto / "после_watermark" / rep5.sort_values("Было").iloc[0]["Стало"], "<b>+ копия с водяным</b><br>знаком для сайта")]),
     [(f"{rep5['КБ было'].sum()} → {rep5['КБ стало'].sum()}", "КБ всего"), ("3:4", "под WB и Ozon"), ("1 клик", "на всю папку")], "Фото товаров - образцы")
