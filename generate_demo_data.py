import random
from datetime import datetime, timedelta
import pandas as pd

# 1. Комбинаторный генератор каталога (~95 реалистичных позиций)
TEMPLATES = [
    ("Apple iPhone 16 Pro Max", ["256GB", "512GB", "1TB"], ["Natural Titanium", "Desert Titanium", "Black Titanium", "White Titanium"], 145000.0, 15000.0),
    ("Apple iPhone 16 Pro", ["128GB", "256GB", "512GB"], ["Natural Titanium", "Desert Titanium", "Black Titanium"], 125000.0, 12000.0),
    ("Apple iPhone 16", ["128GB", "256GB"], ["Ultramarine", "Teal", "Pink", "Black", "White"], 92000.0, 10000.0),
    ("Apple MacBook Pro 14 M3 Pro", ["18/512GB", "36/1TB"], ["Space Black", "Silver"], 235000.0, 45000.0),
    ("Apple MacBook Air 13 M3", ["8/256GB", "16/512GB"], ["Midnight", "Starlight", "Space Gray"], 122000.0, 26000.0),
    ("Apple iPad Pro 11 M4", ["256GB Wi-Fi", "512GB Wi-Fi", "1TB Cellular"], ["Silver", "Space Black"], 112000.0, 22000.0),
    ("Apple Watch Ultra 2 49mm", ["Alpine Loop", "Trail Loop", "Titanium Milanese"], ["Natural", "Black"], 88000.0, 8000.0),
    ("Apple AirPods", ["Pro 2 USB-C", "Max USB-C", "4 ANC"], ["White", "Midnight", "Starlight"], 24000.0, 18000.0),
    ("Samsung Galaxy S24 Ultra", ["12/256GB", "12/512GB", "12/1TB"], ["Titanium Gray", "Titanium Black", "Titanium Violet"], 112000.0, 12000.0),
    ("Samsung Galaxy Z Fold 6", ["12/256GB", "12/512GB"], ["Silver Shadow", "Navy", "Pink"], 158000.0, 14000.0),
    ("Dyson Airwrap Complete Long", ["Diffuse", "Co-anda"], ["Nickel/Copper", "Prussian Blue", "Strawberry Bronze"], 58000.0, 4000.0),
    ("Dyson V15 Detect", ["Absolute", "Submarine"], ["Yellow/Nickel", "Prussian Blue"], 74000.0, 11000.0),
    ("Sony PlayStation 5", ["Slim 1TB", "Pro 2TB"], ["White", "30th Anniversary Gray"], 62000.0, 27000.0),
    ("DJI Mavic 3", ["Classic", "Pro Fly More Combo"], ["Gray"], 165000.0, 80000.0),
    ("Garmin Fenix 8", ["47mm AMOLED", "51mm Sapphire"], ["Titanium", "Carbon Gray"], 105000.0, 15000.0),
    ("Marshall", ["Stanmore III", "Acton III", "Woburn III"], ["Black", "Cream", "Brown"], 34000.0, 14000.0),
]

CATALOG = []
for brand_model, specs, colors, base_price, step_price in TEMPLATES:
    for s_idx, spec in enumerate(specs):
        for color in colors:
            full_name = f"{brand_model} {spec} {color}"
            price = base_price + (s_idx * step_price)
            CATALOG.append((full_name, price))

random.seed(42)
random.shuffle(CATALOG)

# --- 1. ГЕНЕРАЦИЯ ФАЙЛА СКЛАДА (demo_stock.xlsx) ---
stock_rows = []
# Берем 85% каталога на склад, остальные 15% будут с нулевым остатком (проверка дефицита)
for idx, (name, price) in enumerate(CATALOG):
    dirty_name = name
    # Имитируем реальную грязь: у части iPhone убираем слово Apple, у Dyson ставим кириллическую 'о'
    if "Apple iPhone" in name and random.random() > 0.5:
        dirty_name = name.replace("Apple ", "")
    elif "Dyson" in name and random.random() > 0.6:
        dirty_name = name.replace("Dyson", "Dysоn")

    # Первые 10 товаров делаем хитами с малым остатком (0 или 1 шт), чтобы сработал Сигнал 1
    if idx < 10:
        qty = random.choice([0, 1])
        days = random.randint(10, 45)
    # Последние 15 товаров делаем глубоким неликвидом (лежат >120 дней), чтобы сработал Сигнал 2
    elif idx >= len(CATALOG) - 15:
        qty = random.randint(2, 6)
        days = random.randint(125, 240)
    else:
        qty = random.choices([0, 1, 2, 3, 4, 7], weights=[15, 30, 25, 15, 10, 5], k=1)[0]
        days = random.randint(5, 140)

    # У 30% товаров специально ставим цену 0 на складе, чтобы сработал поиск цен по продажам/справочнику
    stock_price = price if random.random() > 0.30 else 0.0

    stock_rows.append({
        "Наименование": dirty_name,
        "Остаток": qty,
        "Дней на складе": days,
        "Цена продажи": stock_price
    })

df_stock = pd.DataFrame(stock_rows)
df_stock.to_excel("demo_stock.xlsx", index=False)


# --- 2. ГЕНЕРАЦИЯ ФАЙЛА ПОСТУПЛЕНИЯ (demo_posting.xlsx) ---
# Берем 12 позиций в свежий приход от 03.11.2026 (подсветятся розовым в отчете)
posting_items = [CATALOG[i][0] for i in range(0, 24, 2)]
df_post_raw = pd.DataFrame([
    ["Накладная прихода № 408 от 03.11.2026", None, None],
    ["Склад: Основной шоурум", None, None],
    [None, None, None],
    ["Артикул", "Номенклатура", "Кол-во"],
    *[[f"ART-{1000+i}", item, random.randint(2, 6)] for i, item in enumerate(posting_items)]
])
df_post_raw.to_excel("demo_posting.xlsx", index=False, header=False)


# --- 3. ГЕНЕРАЦИЯ ФАЙЛА ПРОДАЖ (demo_sales.xlsx) ---
sales_rows = [
    ["Отчет по розничным продажам", None, None, None],
    [None, None, None, None],
    ["Дата продажи", "Наименование товара", "Кол-во", "Выручка"]
]

# Задаем веса по закону Парето: первые 15 товаров дают ~80% объема продаж,
# последние 15 (неликвид) почти не продаются
weights = []
for idx in range(len(CATALOG)):
    if idx < 15:
        weights.append(25)
    elif idx < 45:
        weights.append(6)
    elif idx < len(CATALOG) - 15:
        weights.append(2)
    else:
        weights.append(0.1)

start_dt = datetime(2026, 3, 25)
for _ in range(480):
    name, price = random.choices(CATALOG, weights=weights, k=1)[0]

    sale_name = name.replace("Apple ", "") if ("Apple iPhone" in name and random.random() > 0.5) else name
    qty = random.choices([1, 2, 3], weights=[85, 12, 3], k=1)[0]
    rev = price * qty

    sale_date = start_dt + timedelta(days=random.randint(0, 255))
    if random.random() > 0.3:
        date_val = sale_date.strftime("%Y-%m-%d")
    else:
        date_val = (sale_date - datetime(1899, 12, 30)).days

    sales_rows.append([date_val, sale_name, -qty, rev])

df_sales_raw = pd.DataFrame(sales_rows)
df_sales_raw.to_excel("demo_sales.xlsx", index=False, header=False)

print(f"Готово! Сгенерировано {len(CATALOG)} уникальных товаров и 480 строк продаж.")
