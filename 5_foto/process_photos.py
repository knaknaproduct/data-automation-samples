"""Пакетная обработка фото для маркетплейсов.
- приводит любые JPG/PNG/WEBP к формату 3:4, 900×1200 (требование WB/Ozon к карточке), белый фон, товар по центру с полями
- сохраняет JPEG с подбором качества, чтобы файл был меньше заданного лимита
- переименовывает по таблице «список_артикулов.xlsx»: артикул_1.jpg
- отдельной папкой делает копии с полупрозрачным водяным знаком (для сайта, Авито, соцсетей)
Запуск: python process_photos.py   (настройки — константы ниже)"""
from pathlib import Path
import pandas as pd
from PIL import Image, ImageDraw, ImageFont, ImageOps

W, H, PAD, MAX_KB = 900, 1200, 0.08, 300
WATERMARK = "© ВАШ МАГАЗИН"
ROOT = Path(__file__).parent
SRC, OUT, OUT_WM = ROOT / "до", ROOT / "после_WB", ROOT / "после_watermark"

def fit(im):
    im = ImageOps.exif_transpose(im).convert("RGBA")
    bbox = im.getchannel("A").getbbox()          # обрезаем прозрачные поля, если есть
    if bbox == (0, 0, im.width, im.height):    # непрозрачное фото: ищем границы по отличию от белого
        from PIL import ImageChops
        bbox = ImageChops.difference(im.convert("RGB"), Image.new("RGB", im.size, "white")).point(lambda v: 255 if v > 12 else 0).getbbox()
    if bbox: im = im.crop(bbox)
    box = (int(W * (1 - 2 * PAD)), int(H * (1 - 2 * PAD)))
    im.thumbnail(box, Image.LANCZOS)
    canvas = Image.new("RGB", (W, H), "white")
    canvas.paste(im, ((W - im.width) // 2, (H - im.height) // 2), im)
    return canvas

def save_limited(im, path):
    for q in range(92, 40, -4):
        im.save(path, "JPEG", quality=q, optimize=True, progressive=True)
        if path.stat().st_size <= MAX_KB * 1024: break

def watermark(im):
    im = im.convert("RGBA"); layer = Image.new("RGBA", im.size, (0, 0, 0, 0)); d = ImageDraw.Draw(layer)
    try: font = ImageFont.truetype("/System/Library/Fonts/Supplemental/Arial Bold.ttf", 46)
    except OSError: font = ImageFont.load_default()
    for y in range(80, H, 260):
        for x in range(-200, W, 420): d.text((x + (y // 260 % 2) * 210, y), WATERMARK, font=font, fill=(0, 0, 0, 28))
    return Image.alpha_composite(im, layer.rotate(25, center=(W // 2, H // 2))).convert("RGB")

names = pd.read_excel(ROOT / "список_артикулов.xlsx", dtype=str).set_index("Исходный файл")["Артикул"].to_dict()
OUT.mkdir(exist_ok=True); OUT_WM.mkdir(exist_ok=True)
counter, report = {}, []
for p in sorted(SRC.iterdir()):
    if p.suffix.lower() not in (".jpg", ".jpeg", ".png", ".webp"): continue
    art = names.get(p.name, p.stem); counter[art] = counter.get(art, 0) + 1
    new = f"{art}_{counter[art]}.jpg"
    img = fit(Image.open(p))
    save_limited(img, OUT / new); save_limited(watermark(img), OUT_WM / new)
    report.append([p.name, f"{Image.open(p).width}×{Image.open(p).height}", round(p.stat().st_size / 1024), new,
                   f"{W}×{H}", round((OUT / new).stat().st_size / 1024)])
rep = pd.DataFrame(report, columns=["Было", "Размер было", "КБ было", "Стало", "Размер стало", "КБ стало"])
rep.to_excel(ROOT / "отчёт_обработки.xlsx", index=False); print(rep.to_string(index=False))
