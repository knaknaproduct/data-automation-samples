"""Генерирует учебный прайс поставщика (вымышленный) в двух форматах: HTML (для печати в PDF) и YML/XML."""
import random
from pathlib import Path
from xml.sax.saxutils import escape
random.seed(3)
OUT = Path(__file__).resolve().parent.parent / "до" / "прайс"
cats = {"Сухие смеси": ["Штукатурка гипсовая {} кг", "Шпаклёвка финишная {} кг", "Клей плиточный {} кг", "Наливной пол {} кг"],
        "Крепёж": ["Саморез по дереву 3,5×{} мм (1000 шт)", "Дюбель-гвоздь 6×{} мм (100 шт)", "Анкер клиновой 10×{} мм"],
        "Лакокрасочные": ["Краска интерьерная белая {} л", "Грунтовка глубокого проникновения {} л", "Эмаль ПФ-115 {} кг"],
        "Инструмент": ["Шпатель нержавеющий {} мм", "Валик малярный {} мм", "Кельма зубчатая {} мм"]}
items, n = [], 1000
for cat, tpls in cats.items():
    for t in tpls:
        for size in random.sample([5, 10, 20, 25, 30, 50, 100, 150, 250], 3):
            n += 7; items.append((cat, f"СТ-{n}", t.format(size), random.choice(["шт", "уп", "меш"]) if cat != "Лакокрасочные" else "шт",
                                  round(random.uniform(45, 2400), 2), random.choice([0, 3, 12, 40, 120, 500])))
rows, cur = [], None
for c, a, nm, u, p, q in items:
    if c != cur: rows.append(f'<tr class="g"><td colspan="5">{c}</td></tr>'); cur = c
    ps = f"{p:,.2f}".replace(",", " ").replace(".", ",")
    rows.append(f"<tr><td>{a}</td><td>{nm}</td><td>{u}</td><td>{ps} руб.</td><td>{'под заказ' if q == 0 else q}</td></tr>")
(OUT / "prais_postavshchik.html").write_text(f"""<!doctype html><meta charset=utf-8><style>
body{{font:11px Arial;margin:24px}}h1{{font-size:16px}}table{{border-collapse:collapse;width:100%}}td,th{{border:1px solid #999;padding:3px 6px}}
.g td{{background:#ddd;font-weight:bold}}</style><h1>ООО «СтройОбразец» — прайс-лист на 01.11.2026</h1>
<p>Цены с НДС. Образец, данные вымышленные.</p><table><tr><th>Код</th><th>Наименование</th><th>Ед.</th><th>Цена</th><th>Наличие</th></tr>{''.join(rows)}</table>""", encoding="utf-8")
cid = {c: i + 1 for i, c in enumerate(cats)}
offers = "".join(f'<offer id="{a}" available="{"true" if q else "false"}"><name>{escape(nm)}</name><categoryId>{cid[c]}</categoryId>'
                 f'<price>{p}</price><currencyId>RUR</currencyId><param name="Ед">{u}</param><count>{q}</count></offer>'
                 for c, a, nm, u, p, q in items)
(OUT / "prais_postavshchik.xml").write_text(f'<?xml version="1.0" encoding="UTF-8"?><yml_catalog date="2026-11-01"><shop><name>СтройОбразец</name>'
    f'<categories>{"".join(f"<category id=\"{i}\">{c}</category>" for c, i in cid.items())}</categories><offers>{offers}</offers></shop></yml_catalog>', encoding="utf-8")
print(len(items))
