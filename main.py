import os
import re
import sys
import time
import shutil
import traceback
from PIL import Image, ImageDraw
from playwright.sync_api import sync_playwright
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE

# ================= Конфигурация сезонов и времени =================
SEASONS = [
    {
        "date_title": "22 марта",
        "date_url": "2026.03.22",
        "hours": ["06:00", "12:00", "18:00"],
    },
    {
        "date_title": "22 июня",
        "date_url": "2026.06.22",
        "hours": ["06:00", "12:00", "18:00"],
    },
    {
        "date_title": "22 сентября",
        "date_url": "2026.09.22",
        "hours": ["06:00", "12:00", "18:00"],
    },
    {
        "date_title": "22 декабря",
        "date_url": "2026.12.22",
        "hours": ["06:00", "12:00", "18:00"],
    },
]

TEMP_DIR = "temp_suncalc_shots"


def parse_suncalc_url(raw_url: str):
    """Извлекает домен (org/net), lat, lon, zoom из ссылки."""
    domain_match = re.search(r"https?:\/\/(www\.)?suncalc\.(org|net)", raw_url)
    domain = domain_match.group(2) if domain_match else "org"

    pattern = r"#\/([0-9\.\-]+),([0-9\.\-]+),([0-9]+)"
    match = re.search(pattern, raw_url)
    if not match:
        raise ValueError(
            "Не удалось распознать координаты и зум. "
            "Убедитесь, что ссылка содержит часть вида #/55.94,36.52,13"
        )
    return domain, match.group(1), match.group(2), match.group(3)


def crop_to_ratio_and_round(image_path: str, target_ratio: float = 25 / 16, radius: int = 24):
    """Обрезает изображение из центра под пропорцию 25:16 и скругляет углы."""
    im = Image.open(image_path).convert("RGBA")
    w, h = im.size

    current_ratio = w / h

    # Центрированная обрезка под 25:16
    if current_ratio > target_ratio:
        # Картинка слишком широкая — обрезаем бока
        new_w = int(h * target_ratio)
        left = (w - new_w) // 2
        im = im.crop((left, 0, left + new_w, h))
    else:
        # Картинка слишком высокая — обрезаем верх и низ
        new_h = int(w / target_ratio)
        top = (h - new_h) // 2
        im = im.crop((0, top, w, top + new_h))

    w, h = im.size

    # Скругление углов
    mask = Image.new("L", (w * 4, h * 4), 0)
    draw = ImageDraw.Draw(mask)
    draw.rounded_rectangle((0, 0, w * 4, h * 4), radius=radius * 4, fill=255)
    mask = mask.resize((w, h), Image.Resampling.LANCZOS)

    im.putalpha(mask)
    im.save(image_path, "PNG")


def capture_suncalc_images(domain: str, lat: str, lon: str, zoom: str):
    """Загружает страницу, соглашается с куки и снимает скриншоты."""
    if os.path.exists(TEMP_DIR):
        shutil.rmtree(TEMP_DIR)
    os.makedirs(TEMP_DIR, exist_ok=True)

    captured_files = {}

    with sync_playwright() as p:
        browser = p.chromium.launch(headless=True)
        # Окно подобрано так, чтобы центральная область карты была большой и чёткой
        context = browser.new_context(
            viewport={"width": 1600, "height": 1050},
            user_agent="Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36",
        )
        page = context.new_page()
        page.set_default_timeout(120000)

        base_url = f"https://www.suncalc.{domain}"
        first_url = f"{base_url}/#/{lat},{lon},{zoom}/2026.03.22/12:00/1/3"

        print(f"Подключение к SunCalc ({base_url})...")
        try:
            page.goto(first_url, wait_until="load", timeout=90000)
        except Exception:
            page.goto(first_url, wait_until="domcontentloaded", timeout=90000)

        # 1. Принятие cookie (клик по кнопке)
        try:
            accept_btn = page.locator("#c-p-bn")
            accept_btn.wait_for(state="visible", timeout=7000)
            accept_btn.click()
            print("Куки приняты кнопкой Accept.")
            time.sleep(1)
        except Exception:
            # Если баннер не появился или клик не прошел
            pass

        print("Ожидание готовности карты...")
        page.wait_for_selector("#map", state="visible", timeout=60000)
        time.sleep(3)

        # 2. Принудительно скрываем баннеры куки, шапку и панели управления
        page.add_style_tag(
            content="""
            #header, #footer, .leaflet-control-container, #ui-date, #ui-time,
            #eclipse-banner, .ui-panel, #info, #c-b-cnt, #c-p-bn, .c-b-cnt,
            .cookie-banner, #cookie-law-info-bar, [id*="cookie"] {
                display: none !important;
            }
        """
        )

        for s_idx, season in enumerate(SEASONS):
            d_url = season["date_url"]
            captured_files[s_idx] = []

            for h_str in season["hours"]:
                print(f"Обработка: {season['date_title']} | {h_str}")

                hash_target = f"#/{lat},{lon},{zoom}/{d_url}/{h_str}/1/3"
                page.evaluate(
                    f"""
                    window.location.hash = '{hash_target}';
                    window.dispatchEvent(new HashChangeEvent('hashchange'));
                """
                )

                time.sleep(3.5)

                map_el = page.locator("#map")
                if not map_el.count():
                    map_el = page.locator("body")

                filename = os.path.join(
                    TEMP_DIR, f"shot_{s_idx}_{h_str.replace(':', '-')}.png"
                )
                map_el.screenshot(path=filename)

                # Обрезаем до 25:16 и скругляем
                crop_to_ratio_and_round(filename, target_ratio=25 / 16, radius=24)
                captured_files[s_idx].append(filename)

        browser.close()

    return captured_files


def draw_legend(slide, left, top):
    """Отрисовывает аккуратный блок легенды в левом нижнем углу слайда."""
    legend_items = [
        ("граница рассвета", RGBColor(240, 208, 114), "rect"),
        ("граница заката", RGBColor(184, 134, 11), "rect"),
        ("тень", RGBColor(74, 18, 18), "rect"),
        ("положение солнца", RGBColor(253, 230, 160), "circle"),
        ("солнечный свет", RGBColor(235, 140, 50), "arrow"),
    ]

    row_h = Inches(0.42)
    for i, (text, color, icon_type) in enumerate(legend_items):
        item_top = top + (i * row_h)

        if icon_type == "rect":
            shp = slide.shapes.add_shape(
                MSO_SHAPE.RECTANGLE, left, item_top + Inches(0.06), Inches(0.8), Inches(0.18)
            )
            shp.line.fill.background()
        elif icon_type == "circle":
            shp = slide.shapes.add_shape(
                MSO_SHAPE.OVAL, left + Inches(0.2), item_top, Inches(0.28), Inches(0.28)
            )
            shp.line.color.rgb = RGBColor(200, 170, 90)
            shp.line.width = Pt(1)
        elif icon_type == "arrow":
            shp = slide.shapes.add_shape(
                MSO_SHAPE.RIGHT_ARROW, left, item_top + Inches(0.04), Inches(0.8), Inches(0.22)
            )
            shp.line.fill.background()

        shp.fill.solid()
        shp.fill.fore_color.rgb = color

        tx_box = slide.shapes.add_textbox(
            left + Inches(0.95), item_top, Inches(2.8), Inches(0.3)
        )
        tf = tx_box.text_frame
        tf.word_wrap = True
        tf.margin_left = tf.margin_top = tf.margin_right = tf.margin_bottom = 0
        p = tf.paragraphs[0]
        p.text = text
        p.font.name = "Arial"
        p.font.size = Pt(13)
        p.font.color.rgb = RGBColor(60, 60, 60)


def build_powerpoint(captured_files, output_pptx="Инсоляция_4_сезона.pptx"):
    """Создаёт 4 слайда и раскладывает кадры 25:16 по сетке."""
    prs = Presentation()
    prs.slide_width = Inches(10)
    prs.slide_height = Inches(7.5)
    blank_layout = prs.slide_layouts[6]

    for s_idx, season in enumerate(SEASONS):
        slide = prs.slides.add_slide(blank_layout)

        # Заголовок без завершающей точки
        title_box = slide.shapes.add_textbox(
            Inches(0.8), Inches(0.5), Inches(8.5), Inches(0.6)
        )
        tf = title_box.text_frame
        p = tf.paragraphs[0]
        p.text = f"Инсоляция {season['date_title']} 6:00, 12:00, 18:00"
        p.font.name = "Arial"
        p.font.size = Pt(20)
        p.font.bold = True
        p.font.color.rgb = RGBColor(40, 40, 40)

        # Размеры строго 25:16 -> 4.25 x 2.72 дюйма
        shots = captured_files[s_idx]
        img_w = Inches(4.25)
        img_h = Inches(2.72)

        positions = [
            (Inches(0.65), Inches(1.25)),  # 6:00
            (Inches(5.10), Inches(1.25)),  # 12:00
            (Inches(5.10), Inches(4.25)),  # 18:00
        ]

        for img_path, (l, t) in zip(shots, positions):
            slide.shapes.add_picture(img_path, l, t, width=img_w, height=img_h)

        draw_legend(slide, left=Inches(1.0), top=Inches(4.55))

    prs.save(output_pptx)
    shutil.rmtree(TEMP_DIR, ignore_errors=True)
    print(f"\nГотово! Презентация сохранена в файл: {output_pptx}")


if __name__ == "__main__":
    try:
        user_url = input(
            "Вставьте ссылку на участок из SunCalc (или нажмите Enter для тестовой Москвы):\n"
        ).strip()

        if not user_url:
            user_url = "https://www.suncalc.org/#/55.9436,36.5255,13/2026.10.26/15:42/1/3"

        domain, lat, lon, zoom = parse_suncalc_url(user_url)
        print(f"Домен: {domain} | Координаты: {lat}, {lon} | Масштаб: {zoom}")

        shots = capture_suncalc_images(domain, lat, lon, zoom)
        build_powerpoint(shots)

    except Exception as e:
        print("\n--- ПРОИЗОШЛА ОШИБКА ---")
        traceback.print_exc()
    finally:
        input("\nНажмите Enter для завершения работы...")
