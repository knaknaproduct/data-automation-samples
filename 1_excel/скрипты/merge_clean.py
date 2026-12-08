"""Объединяет все CSV/XLSX из папки «до» в одну чистую базу «после/база_клиентов.xlsx».
Шаги: приводит колонки к одному виду, чистит ФИО/телефоны/почту, убирает мусор и дубли (по телефону),
пишет отчёт о том, что сделано."""
import re
from pathlib import Path
import pandas as pd
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

ROOT = Path(__file__).resolve().parent.parent
SRC, DST = ROOT / "до", ROOT / "после" / "база_клиентов.xlsx"
ALIASES = {"фио": "ФИО", "имя клиента": "ФИО", "телефон": "Телефон", "телефон клиента": "Телефон", "тел.": "Телефон",
           "e-mail": "E-mail", "почта": "E-mail", "город": "Город", "фамилия": "Фамилия", "имя": "Имя",
           "дата заявки": "Дата заявки", "коммент": "Комментарий"}

def read_any(p):
    if p.suffix == ".csv":
        for enc in ("utf-8-sig", "cp1251"):
            try: return pd.read_csv(p, sep=None, engine="python", dtype=str, encoding=enc)
            except UnicodeDecodeError: pass
    raw = pd.read_excel(p, header=None, dtype=str)
    # строка заголовков — первая, где есть «телефон»/«тел»
    hdr = next(i for i, r in raw.iterrows() if r.astype(str).str.lower().str.contains("тел").any())
    df = raw.iloc[hdr + 1:].copy(); df.columns = raw.iloc[hdr]; return df

def norm_phone(s):
    d = re.sub(r"\D", "", str(s or ""))
    if len(d) == 11 and d[0] in "78": d = d[1:]
    return f"+7 ({d[:3]}) {d[3:6]}-{d[6:8]}-{d[8:]}" if len(d) == 10 and d[0] == "9" else None

def norm_name(s): return None if pd.isna(s) else (" ".join(str(s).split()).title() or None)

rows, report, dropped = [], [], []
for p in sorted(SRC.iterdir()):
    if p.suffix.lower() not in (".csv", ".xlsx", ".xls"): continue
    df = read_any(p); df.columns = [ALIASES.get(str(c).strip().lower(), str(c).strip()) for c in df.columns]
    if "Фамилия" in df: df["ФИО"] = df["Фамилия"].fillna("") + " " + df["Имя"].fillna("")
    n_in = 0
    for _, r in df.iterrows():
        if r.isna().all() or not "".join(str(v) for v in r if pd.notna(v)).strip(): continue
        n_in += 1
        rec = {"ФИО": norm_name(r.get("ФИО")), "Телефон": norm_phone(r.get("Телефон")),
               "E-mail": (str(r.get("E-mail")).strip().lower() if pd.notna(r.get("E-mail")) else None),
               "Город": norm_name(r.get("Город")), "Комментарий": (r.get("Комментарий") if pd.notna(r.get("Комментарий")) else None),
               "Источник": p.name}
        if not rec["Телефон"]: dropped.append({**rec, "Причина": "нет корректного телефона", "Телефон": r.get("Телефон")}); continue
        rows.append(rec)
    report.append((p.name, n_in))

all_ = pd.DataFrame(rows)
merged = (all_.groupby("Телефон", sort=False)
          .agg(lambda s: ", ".join(dict.fromkeys(v for v in s.dropna() if v)) or None).reset_index())
merged["ФИО"] = merged["ФИО"].str.split(", ").str[0]
merged = merged[["ФИО", "Телефон", "E-mail", "Город", "Комментарий", "Источник"]].sort_values("ФИО")

DST.parent.mkdir(exist_ok=True)
with pd.ExcelWriter(DST, engine="openpyxl") as xw:
    merged.to_excel(xw, sheet_name="База", index=False)
    pd.DataFrame(dropped).to_excel(xw, sheet_name="Отброшено", index=False)
    rep = pd.DataFrame(report, columns=["Файл", "Строк с данными"])
    rep.loc[len(rep)] = ["Всего записей на входе", rep["Строк с данными"].sum()]
    rep.loc[len(rep)] = ["Отброшено (мусор, нет телефона)", len(dropped)]
    rep.loc[len(rep)] = ["Склеено дублей", len(all_) - len(merged)]
    rep.loc[len(rep)] = ["Уникальных клиентов в итоге", len(merged)]
    rep.to_excel(xw, sheet_name="Отчёт", index=False)
    for ws in xw.book.worksheets:
        for c in ws[1]:
            c.font = Font(bold=True, color="FFFFFF"); c.fill = PatternFill("solid", fgColor="1F6E43")
            c.alignment = Alignment(vertical="center")
        ws.freeze_panes = "A2"; ws.auto_filter.ref = ws.dimensions
        for col in ws.columns:
            w = max(len(str(c.value or "")) for c in col)
            ws.column_dimensions[get_column_letter(col[0].column)].width = min(max(w + 2, 10), 45)
print(rep.to_string(index=False))
