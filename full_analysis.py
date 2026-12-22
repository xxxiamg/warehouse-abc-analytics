import unicodedata
import openpyxl
from openpyxl.styles import Alignment, Border, Font, Side, PatternFill
import pandas as pd


def normalize_text(text):
    if pd.isna(text):
        return ""
    text = " ".join(str(text).strip().lower().split())
    text = text.replace("hermуs", "hermes")
    text = text.replace("è", "e").replace("é", "e").replace("ê", "e").replace("ë", "e")
    normalized = unicodedata.normalize("NFD", text)
    return "".join([c for c in normalized if unicodedata.category(c) != "Mn"])


def parse_excel_dates(series):
    num_dates = pd.to_numeric(series, errors="coerce")
    parsed_num = pd.to_datetime(num_dates, unit="D", origin="1899-12-30", errors="coerce")
    parsed_str = pd.to_datetime(series, errors="coerce")
    return parsed_num.fillna(parsed_str)


def load_posting_items(posting_path):
    df_raw = pd.read_excel(posting_path, header=None)
    name_idx = None
    header_idx = None

    for idx, row in df_raw.head(20).iterrows():
        row_values = [str(val).strip().lower() for val in row.values if pd.notna(val)]
        if any(x in row_values for x in ["наименование", "товар", "номенклатура", "item"]):
            header_idx = idx
            for col_idx, cell_value in enumerate(row.values):
                if pd.isna(cell_value):
                    continue
                if str(cell_value).strip().lower() in ["наименование", "товар", "номенклатура", "item"]:
                    name_idx = col_idx
                    break
            break

    if header_idx is None or name_idx is None:
        raise ValueError("Не удалось найти колонку товаров в файле поступления (posting).")

    df_post = pd.read_excel(posting_path, skiprows=list(range(header_idx)))
    name_col = df_post.columns[name_idx]
    items = df_post[name_col].dropna().apply(normalize_text)
    return {item for item in items if item}


def load_sales_file(sales_path):
    df_raw = pd.read_excel(sales_path, header=None)
    s_name_idx, s_qty_idx, s_date_idx, s_profit_idx, header_row_idx = None, None, None, None, None

    for idx, row in df_raw.head(20).iterrows():
        row_values = [str(val).strip().lower() for val in row.values if pd.notna(val)]
        has_name = any(x in row_values for x in ["наименование", "товар", "номенклатура", "наименование товара", "item"])
        has_qty = any(x in row_values for x in ["кол-во", "количество", "колво", "qty", "quantity"])
        if has_name and has_qty:
            header_row_idx = idx
            for col_idx, cell_value in enumerate(row.values):
                if pd.isna(cell_value):
                    continue
                c_low = str(cell_value).strip().lower()
                if c_low in ["наименование", "товар", "номенклатура", "наименование товара", "item"]:
                    s_name_idx = col_idx
                elif c_low in ["кол-во", "количество", "колво", "qty", "quantity"]:
                    s_qty_idx = col_idx
                elif c_low in ["дата", "дата продажи", "date"]:
                    s_date_idx = col_idx
                elif c_low in ["сумма", "выручка", "прибыль", "amount", "revenue", "price"]:
                    s_profit_idx = col_idx
            break

    if header_row_idx is None:
        raise ValueError(f"Не удалось найти строку с заголовками в файле продаж: {sales_path}")

    df = pd.read_excel(sales_path, skiprows=list(range(header_row_idx)))
    name_col = df.columns[s_name_idx]
    qty_col = df.columns[s_qty_idx]
    date_col = df.columns[s_date_idx] if s_date_idx is not None else None
    profit_col = df.columns[s_profit_idx] if s_profit_idx is not None else None

    df = df.dropna(subset=[name_col]).copy()
    df["name"] = df[name_col].apply(normalize_text)
    df = df[df["name"] != ""]
    df["qty"] = pd.to_numeric(df[qty_col], errors="coerce").fillna(0)

    if (df["qty"] < 0).any():
        df = df[df["qty"] < 0].copy()
        df["qty"] = df["qty"].abs()
    else:
        df = df[df["qty"] > 0].copy()

    df["date"] = parse_excel_dates(df[date_col]) if date_col is not None else pd.NaT
    if profit_col is not None:
        df["revenue"] = pd.to_numeric(df[profit_col], errors="coerce").fillna(0.0).abs()
    else:
        df["revenue"] = None

    return df[["name", "qty", "date", "revenue"]]


def run_full_analysis(stock_path, sales_paths, posting_path, output_path):
    print("[1/3] Запуск обработки данных склада и поступления...")
    posting_set = load_posting_items(posting_path)
    print(f"   -> Загружено уникальных позиций из поступления: {len(posting_set)}")

    df_stock = pd.read_excel(stock_path)
    name_col, qty_col, days_col = "Наименование", "Остаток", "Дней на складе"
    stock_price_col = "Цена продажи" if "Цена продажи" in df_stock.columns else None

    for col in [name_col, qty_col, days_col]:
        if col not in df_stock.columns:
            raise ValueError(f"Нет колонки '{col}' на складе.")

    df_stock = df_stock.dropna(subset=[name_col]).copy()
    df_stock[name_col] = df_stock[name_col].apply(normalize_text)
    df_stock = df_stock[df_stock[name_col] != ""]
    df_stock[days_col] = pd.to_numeric(df_stock[days_col], errors="coerce").fillna(0)
    df_stock[qty_col] = pd.to_numeric(df_stock[qty_col], errors="coerce").fillna(0)
    if stock_price_col:
        df_stock[stock_price_col] = pd.to_numeric(df_stock[stock_price_col], errors="coerce").fillna(0.0)

    df_stock = df_stock.sort_values(by=qty_col, ascending=False)

    stock_dict = df_stock.groupby(name_col)[qty_col].sum().to_dict()
    stock_price_dict = {}
    if stock_price_col:
        valid_prices = df_stock[df_stock[stock_price_col] > 0]
        stock_price_dict = dict(zip(valid_prices[name_col], valid_prices[stock_price_col]))

    sales_dfs = [load_sales_file(path) for path in sales_paths]
    df_sales_all = pd.concat(sales_dfs, ignore_index=True)

    price_dict = dict(stock_price_dict)
    df_with_rev = df_sales_all[df_sales_all["revenue"].notna() & (df_sales_all["revenue"] > 0)]
    if not df_with_rev.empty:
        df_grp_prices = df_with_rev.groupby("name").agg({"qty": "sum", "revenue": "sum"}).reset_index()
        df_grp_prices["CalculatedPrice"] = df_grp_prices["revenue"] / df_grp_prices["qty"]
        for k, v in zip(df_grp_prices["name"], df_grp_prices["CalculatedPrice"]):
            if v > 0:
                price_dict[k] = v

    HARD_PRICE_BOOK = {
        "picotin magnolia togo palladium": 95000.0,
        "picotin magnolia togo gold": 95000.0,
        "constance 18 magnolia epsom gold": 168000.0,
        "constance 18 rose mexico epsom gold": 168000.0,
        "constance 18 craie epsom gold": 168000.0,
        "kelly 32 graphite togo palladium": 219000.0,
        "picotin beton matte alligator palladium": 275000.0,
        "kelly pochette gold epsom palladium": 149500.0,
        "kelly pochette etoupe epsom palladium": 149500.0,
        "kelly pochette malachite ostrich gold": 138000.0,
        "birkin 25 cargo jaune citron palladium": 157000.0,
        "birkin 25 cargo mousse palladium": 157000.0,
        "birkin 25 cargo light blue denim": 157000.0,
        "birkin 30 mimosa shiny porosus palladium": 435000.0,
        "birkin 30 amethyste shiny porosus gold": 435000.0,
        "kelly danse rose sakura evercolor gold": 98500.0,
        "picotin gold matte alligator": 275000.0,
        "kelly cut 31 mauve pale matte porosus gold": 255000.0
    }

    group_A, group_B, group_C = [], [], []
    cols_to_read = [name_col, qty_col, days_col] + ([stock_price_col] if stock_price_col else [])

    for row in df_stock[cols_to_read].values.tolist():
        p_name = row[0]
        p_qty = row[1]
        p_days = row[2]
        direct_price = row[3] if stock_price_col else 0.0

        is_from_posting = p_name in posting_set

        if p_name and p_name.startswith("birkin"):
            p_name = "hermes " + p_name
            if p_name in posting_set:
                is_from_posting = True

        if p_qty <= 0 or p_days == 0:
            continue

        p_price = direct_price if direct_price > 0 else price_dict.get(p_name, 0.0)

        if p_price == 0.0 and p_name:
            clean_name_lower = p_name.replace("hermes", "").strip()
            if clean_name_lower in HARD_PRICE_BOOK:
                p_price = HARD_PRICE_BOOK[clean_name_lower]

        if p_price == 0.0 and p_name:
            clean_stock_name = p_name.replace("hermes", "").strip()
            stock_words = set(clean_stock_name.split())
            best_match_price = 0.0
            max_shared_words = 0

            for sale_title, calculated_price in price_dict.items():
                clean_sale_name = sale_title.replace("hermes", "").strip()
                sale_words = set(clean_sale_name.split())
                shared_words = stock_words.intersection(sale_words)

                stock_numbers = [w for w in stock_words if w.isdigit()]
                sale_numbers = [w for w in sale_words if w.isdigit()]

                if stock_numbers == sale_numbers and len(shared_words) > max_shared_words:
                    if len(shared_words) >= min(len(stock_words), len(sale_words)) - 1:
                        max_shared_words = len(shared_words)
                        best_match_price = calculated_price

            if best_match_price > 0.0:
                p_price = best_match_price

        item_data = [p_name, p_qty, p_price, p_days, is_from_posting]

        if p_days <= 60:
            group_A.append(item_data)
        elif p_days <= 120:
            group_B.append(item_data)
        else:
            group_C.append(item_data)


    wb = openpyxl.Workbook()
    ws1 = wb.active
    ws1.title = "Анализ склада"
    ws1.sheet_view.showGridLines = True

    font_title = Font(name="Calibri", size=14, bold=True)
    font_header = Font(name="Calibri", size=10, bold=True)
    font_data = Font(name="Calibri", size=11)
    font_total = Font(name="Calibri", size=11, bold=True)
    align_center = Alignment(horizontal="center", vertical="center")
    align_left = Alignment(horizontal="left", vertical="center")
    thin_border = Border(
        left=Side(style="thin"), right=Side(style="thin"),
        top=Side(style="thin"), bottom=Side(style="thin")
    )

    fill_blue = PatternFill(start_color="BDD7EE", end_color="BDD7EE", fill_type="solid")
    fill_orange = PatternFill(start_color="FCE4D6", end_color="FCE4D6", fill_type="solid")
    fill_pink = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")

    groups_config = [(2, "A (0-60)", group_A), (9, "B (61-120)", group_B), (16, "C (121-....)", group_C)]
    max_rows_stock = 0

    for start_col, group_title, data in groups_config:
        ws1.merge_cells(start_row=2, start_column=start_col, end_row=2, end_column=start_col + 4)
        title_cell = ws1.cell(row=2, column=start_col, value=group_title)
        title_cell.font = font_title
        title_cell.alignment = align_center

        end_data_row = 5 + len(data) - 1

        lbl_cell = ws1.cell(row=3, column=start_col, value="Итого по группе:")
        lbl_cell.font = font_total
        lbl_cell.alignment = align_left
        lbl_cell.fill = fill_blue

        col_letter_qty = openpyxl.utils.get_column_letter(start_col + 1)
        formula_qty = f"=SUM({col_letter_qty}6:{col_letter_qty}{end_data_row})" if len(data) > 0 else 0
        t_qty = ws1.cell(row=3, column=start_col + 1, value=formula_qty)
        t_qty.font = font_total
        t_qty.alignment = align_center
        t_qty.number_format = "#,##0"
        t_qty.fill = fill_orange

        ws1.cell(row=3, column=start_col + 2).fill = PatternFill(fill_type=None)

        col_letter_sum = openpyxl.utils.get_column_letter(start_col + 3)
        formula_sum = f"=SUM({col_letter_sum}6:{col_letter_sum}{end_data_row})" if len(data) > 0 else 0
        t_sum = ws1.cell(row=3, column=start_col + 3, value=formula_sum)
        t_sum.font = font_total
        t_sum.alignment = align_center
        t_sum.number_format = "#,##0.00"
        t_sum.fill = fill_orange

        ws1.cell(row=3, column=start_col + 4).fill = PatternFill(fill_type=None)

        for r in range(2, 4):
            for c in range(start_col, start_col + 5):
                ws1.cell(row=r, column=c).border = thin_border

        headers = ["Наименование", "кол-во", "Цена продажи", "Общая сумма", "Дни на складе"]
        for idx, header in enumerate(headers):
            cell = ws1.cell(row=4, column=start_col + idx, value=header)
            cell.font = font_header
            cell.alignment = align_center
            cell.border = thin_border

        current_row = 6
        for item in data:
            is_pink = item[4]

            c1 = ws1.cell(row=current_row, column=start_col, value=item[0])
            c1.font = font_data
            c1.alignment = align_left
            c1.border = thin_border

            c2 = ws1.cell(row=current_row, column=start_col + 1, value=item[1])
            c2.font = font_data
            c2.alignment = align_center
            c2.border = thin_border
            c2.number_format = "#,##0"

            c3 = ws1.cell(row=current_row, column=start_col + 2, value=item[2])
            c3.font = font_data
            c3.alignment = align_center
            c3.border = thin_border
            c3.number_format = "#,##0.00"

            let_qty = openpyxl.utils.get_column_letter(start_col + 1)
            let_prc = openpyxl.utils.get_column_letter(start_col + 2)
            c4 = ws1.cell(row=current_row, column=start_col + 3, value=f"={let_qty}{current_row}*{let_prc}{current_row}")
            c4.font = font_data
            c4.alignment = align_center
            c4.border = thin_border
            c4.number_format = "#,##0.00"

            c5 = ws1.cell(row=current_row, column=start_col + 4, value=item[3])
            c5.font = font_data
            c5.alignment = align_center
            c5.border = thin_border
            c5.number_format = "0.00"

            if is_pink:
                for col_offset in range(5):
                    ws1.cell(row=current_row, column=start_col + col_offset).fill = fill_pink

            current_row += 1

        if current_row > max_rows_stock:
            max_rows_stock = current_row

    for col_idx in range(1, ws1.max_column + 1):
        col_letter = openpyxl.utils.get_column_letter(col_idx)
        if col_letter in ["A", "H", "O"]:
            ws1.column_dimensions[col_letter].width = 3
            continue
        if col_letter in ["B", "I", "P"]:
            ws1.column_dimensions[col_letter].width = 50
        elif col_letter in ["D", "K", "R", "E", "L", "S"]:
            ws1.column_dimensions[col_letter].width = 18
        else:
            ws1.column_dimensions[col_letter].width = 15

        print("[2/3] Запуск обработки данных продаж за весь период (20.03.2026 - 24.11.2026)...")
    start_date = pd.to_datetime("2026-03-20 00:00:00")
    end_date = pd.to_datetime("2026-11-24 23:59:59")

    df_filtered = df_sales_all[
        (df_sales_all["date"].isna()) |
        ((df_sales_all["date"] >= start_date) & (df_sales_all["date"] <= end_date))
    ].copy()

    def calc_row_revenue(row):
        if pd.notna(row["revenue"]) and row["revenue"] > 0:
            return row["revenue"]
        unit_price = price_dict.get(row["name"], HARD_PRICE_BOOK.get(row["name"].replace("hermes", "").strip(), 0.0))
        return row["qty"] * unit_price

    df_filtered["total_revenue"] = df_filtered.apply(calc_row_revenue, axis=1)

    df_abc = df_filtered.groupby("name").agg({"qty": "sum", "total_revenue": "sum"}).reset_index()
    df_abc = df_abc.sort_values(by=["total_revenue", "qty"], ascending=False)

    ws2 = wb.create_sheet(title="Анализ продаж")
    ws2.sheet_view.showGridLines = True
    ws2.merge_cells("B2:F3")
    title_sales = ws2.cell(row=2, column=2, value="Рейтинг самых ходовых и прибыльных товаров (20.03.2026 - 24.11.2026)")
    title_sales.font = font_title
    title_sales.alignment = align_center

    for r in range(2, 4):
        for c in range(2, 7):
            ws2.cell(row=r, column=c).border = thin_border

    start_data_row_sales = 6
    end_data_row_sales = start_data_row_sales + len(df_abc) - 1

    ws2.merge_cells("B4:C4")
    total_label_sales = ws2.cell(row=4, column=2, value="ИТОГО ПРОДАЖ:")
    total_label_sales.font = font_total
    total_label_sales.alignment = align_left
    total_label_sales.fill = fill_blue
    ws2.cell(row=4, column=2).border = thin_border
    ws2.cell(row=4, column=3).border = thin_border

    formula_s_qty = f"=SUM(D{start_data_row_sales}:D{end_data_row_sales})" if len(df_abc) > 0 else 0
    t_qty = ws2.cell(row=4, column=4, value=formula_s_qty)
    t_qty.font = font_total
    t_qty.alignment = align_center
    t_qty.border = thin_border
    t_qty.number_format = "#,##0"
    t_qty.fill = fill_orange

    formula_s_stock = f"=SUM(E{start_data_row_sales}:E{end_data_row_sales})" if len(df_abc) > 0 else 0
    t_stock = ws2.cell(row=4, column=5, value=formula_s_stock)
    t_stock.font = font_total
    t_stock.alignment = align_center
    t_stock.border = thin_border
    t_stock.number_format = "#,##0"
    t_stock.fill = fill_orange

    formula_s_profit = f"=SUM(F{start_data_row_sales}:F{end_data_row_sales})" if len(df_abc) > 0 else 0
    t_profit = ws2.cell(row=4, column=6, value=formula_s_profit)
    t_profit.font = font_total
    t_profit.alignment = align_center
    t_profit.border = thin_border
    t_profit.number_format = "#,##0.00"
    t_profit.fill = fill_orange

    headers_sales = ["Ранг", "Наименование товара", "Продано (шт)", "Остатки (склад)", "Общая прибыль / Выручка"]
    for idx, header in enumerate(headers_sales):
        cell = ws2.cell(row=5, column=2 + idx, value=header)
        cell.font = font_header
        cell.alignment = align_center
        cell.border = thin_border

    current_row_sales = start_data_row_sales
    rank = 1
    for product_name, sold_qty, total_profit in df_abc.values.tolist():
        current_stock = stock_dict.get(product_name, 0)

        alt_name = ("hermes " + product_name) if product_name.startswith("birkin") else product_name
        is_from_posting = (product_name in posting_set) or (alt_name in posting_set)

        ws2.cell(row=current_row_sales, column=2, value=rank).font = font_data
        ws2.cell(row=current_row_sales, column=2).alignment = align_center
        ws2.cell(row=current_row_sales, column=2).border = thin_border

        ws2.cell(row=current_row_sales, column=3, value=product_name).font = font_data
        ws2.cell(row=current_row_sales, column=3).alignment = align_left
        ws2.cell(row=current_row_sales, column=3).border = thin_border

        c_qty = ws2.cell(row=current_row_sales, column=4, value=sold_qty)
        c_qty.font = font_data
        c_qty.alignment = align_center
        c_qty.border = thin_border
        c_qty.number_format = "#,##0"

        c_stock = ws2.cell(row=current_row_sales, column=5, value=current_stock)
        c_stock.font = font_data
        c_stock.alignment = align_center
        c_stock.border = thin_border
        c_stock.number_format = "#,##0"

        c_profit = ws2.cell(row=current_row_sales, column=6, value=total_profit)
        c_profit.font = font_data
        c_profit.alignment = align_center
        c_profit.border = thin_border
        c_profit.number_format = "#,##0.00"

        if is_from_posting:
            for col_idx_s in range(2, 7):
                ws2.cell(row=current_row_sales, column=col_idx_s).fill = fill_pink

        rank += 1
        current_row_sales += 1

    ws2.column_dimensions["B"].width = 8
    ws2.column_dimensions["C"].width = 50
    ws2.column_dimensions["D"].width = 18
    ws2.column_dimensions["E"].width = 18
    ws2.column_dimensions["F"].width = 25

    print("[3/3] Сохранение результатов сборки...")
    wb.save(output_path)
    print(f"\nУспех! Сформирован единый итоговый файл: {output_path}")


FILE_STOCK = "stock_24.11.xls"
FILES_SALES = ["sales_table.xls", "sales_24.11.xls"]
FILE_POSTING = "posting_3.11.xls"
FINAL_REPORT = "отчет_склад_финал.xlsx"

if __name__ == "__main__":
    run_full_analysis(FILE_STOCK, FILES_SALES, FILE_POSTING, FINAL_REPORT)
