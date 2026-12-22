import openpyxl
from openpyxl.styles import Alignment, Border, Font, Side, PatternFill
from openpyxl.chart import PieChart, BarChart, Reference
from openpyxl.chart.label import DataLabelList

# Палитра и шрифты
FONT_TITLE = Font(name="Calibri", size=14, bold=True)
FONT_SUBTITLE = Font(name="Calibri", size=12, bold=True)
FONT_HEADER = Font(name="Calibri", size=10, bold=True)
FONT_DATA = Font(name="Calibri", size=11)
FONT_TOTAL = Font(name="Calibri", size=11, bold=True)

ALIGN_CENTER = Alignment(horizontal="center", vertical="center")
ALIGN_LEFT = Alignment(horizontal="left", vertical="center")

THIN_BORDER = Border(
    left=Side(style="thin"), right=Side(style="thin"),
    top=Side(style="thin"), bottom=Side(style="thin")
)

FILL_BLUE = PatternFill(start_color="BDD7EE",
                        end_color="BDD7EE", fill_type="solid")
FILL_ORANGE = PatternFill(start_color="FCE4D6",
                          end_color="FCE4D6", fill_type="solid")
FILL_PINK = PatternFill(start_color="FFC7CE",
                        end_color="FFC7CE", fill_type="solid")

# Цвета для классического ABC-анализа (80 / 15 / 5)
FILL_ABC_A = PatternFill(start_color="C6EFCE",
                         end_color="C6EFCE", fill_type="solid")
FILL_ABC_B = PatternFill(start_color="FFEB9C",
                         end_color="FFEB9C", fill_type="solid")
FILL_ABC_C = PatternFill(start_color="EDEDED",
                         end_color="EDEDED", fill_type="solid")


def build_excel_report(analytics_data, period_title, output_path):
    wb = openpyxl.Workbook()

    # --- ЛИСТ 1: АНАЛИЗ СКЛАДА ---
    ws1 = wb.active
    ws1.title = "Анализ склада"
    ws1.sheet_view.showGridLines = True
    ws1.freeze_panes = "B6"  # Закрепляем шапку и итоговые суммы сверху

    groups_config = [
        (2, "A (0-60)", analytics_data["group_A"]),
        (9, "B (61-120)", analytics_data["group_B"]),
        (16, "C (121-....)", analytics_data["group_C"])
    ]

    for start_col, group_title, data in groups_config:
        ws1.merge_cells(start_row=2, start_column=start_col,
                        end_row=2, end_column=start_col + 4)
        title_cell = ws1.cell(row=2, column=start_col, value=group_title)
        title_cell.font = FONT_TITLE
        title_cell.alignment = ALIGN_CENTER

        end_data_row = 5 + len(data) - 1

        lbl_cell = ws1.cell(row=3, column=start_col, value="Итого по группе:")
        lbl_cell.font = FONT_TOTAL
        lbl_cell.alignment = ALIGN_LEFT
        lbl_cell.fill = FILL_BLUE

        col_letter_qty = openpyxl.utils.get_column_letter(start_col + 1)
        formula_qty = f"=SUM({col_letter_qty}6:{col_letter_qty}{end_data_row})" if len(
            data) > 0 else 0
        t_qty = ws1.cell(row=3, column=start_col + 1, value=formula_qty)
        t_qty.font = FONT_TOTAL
        t_qty.alignment = ALIGN_CENTER
        t_qty.number_format = "#,##0"
        t_qty.fill = FILL_ORANGE

        ws1.cell(row=3, column=start_col +
                 2).fill = PatternFill(fill_type=None)

        col_letter_sum = openpyxl.utils.get_column_letter(start_col + 3)
        formula_sum = f"=SUM({col_letter_sum}6:{col_letter_sum}{end_data_row})" if len(
            data) > 0 else 0
        t_sum = ws1.cell(row=3, column=start_col + 3, value=formula_sum)
        t_sum.font = FONT_TOTAL
        t_sum.alignment = ALIGN_CENTER
        t_sum.number_format = "#,##0.00"
        t_sum.fill = FILL_ORANGE

        ws1.cell(row=3, column=start_col +
                 4).fill = PatternFill(fill_type=None)

        for r in range(2, 4):
            for c in range(start_col, start_col + 5):
                ws1.cell(row=r, column=c).border = THIN_BORDER

        headers = ["Наименование", "кол-во",
                   "Цена продажи", "Общая сумма", "Дни на складе"]
        for idx, header in enumerate(headers):
            cell = ws1.cell(row=4, column=start_col + idx, value=header)
            cell.font = FONT_HEADER
            cell.alignment = ALIGN_CENTER
            cell.border = THIN_BORDER

        current_row = 6
        for name, qty, price, days, is_pink in data:
            c1 = ws1.cell(row=current_row, column=start_col, value=name)
            c1.font = FONT_DATA
            c1.alignment = ALIGN_LEFT
            c1.border = THIN_BORDER

            c2 = ws1.cell(row=current_row, column=start_col + 1, value=qty)
            c2.font = FONT_DATA
            c2.alignment = ALIGN_CENTER
            c2.border = THIN_BORDER
            c2.number_format = "#,##0"

            c3 = ws1.cell(row=current_row, column=start_col + 2, value=price)
            c3.font = FONT_DATA
            c3.alignment = ALIGN_CENTER
            c3.border = THIN_BORDER
            c3.number_format = "#,##0.00"

            let_qty = openpyxl.utils.get_column_letter(start_col + 1)
            let_prc = openpyxl.utils.get_column_letter(start_col + 2)
            c4 = ws1.cell(row=current_row, column=start_col + 3,
                          value=f"={let_qty}{current_row}*{let_prc}{current_row}")
            c4.font = FONT_DATA
            c4.alignment = ALIGN_CENTER
            c4.border = THIN_BORDER
            c4.number_format = "#,##0.00"

            c5 = ws1.cell(row=current_row, column=start_col + 4, value=days)
            c5.font = FONT_DATA
            c5.alignment = ALIGN_CENTER
            c5.border = THIN_BORDER
            c5.number_format = "0.00"

            if is_pink:
                for col_offset in range(5):
                    ws1.cell(row=current_row, column=start_col +
                             col_offset).fill = FILL_PINK

            current_row += 1

    for col_idx in range(1, ws1.max_column + 1):
        col_letter = openpyxl.utils.get_column_letter(col_idx)
        if col_letter in ["A", "H", "O"]:
            ws1.column_dimensions[col_letter].width = 3
        elif col_letter in ["B", "I", "P"]:
            ws1.column_dimensions[col_letter].width = 50
        elif col_letter in ["D", "K", "R", "E", "L", "S"]:
            ws1.column_dimensions[col_letter].width = 18
        else:
            ws1.column_dimensions[col_letter].width = 15

    # --- ЛИСТ 2: АНАЛИЗ ПРОДАЖ (С ПАРЕТО И СКОРОСТЬЮ ОБОРОТА) ---
    ws2 = wb.create_sheet(title="Анализ продаж")
    ws2.sheet_view.showGridLines = True
    ws2.freeze_panes = "B6"

    ws2.merge_cells("B2:K3")
    title_sales = ws2.cell(
        row=2, column=2, value=f"Рейтинг самых ходовых и прибыльных товаров ({period_title})")
    title_sales.font = FONT_TITLE
    title_sales.alignment = ALIGN_CENTER

    for r in range(2, 4):
        for c in range(2, 12):
            ws2.cell(row=r, column=c).border = THIN_BORDER

    sales_rows = analytics_data["sales_rows"]
    start_data_row_sales = 6
    end_data_row_sales = start_data_row_sales + len(sales_rows) - 1

    ws2.merge_cells("B4:C4")
    total_label_sales = ws2.cell(row=4, column=2, value="ИТОГО ПРОДАЖ:")
    total_label_sales.font = FONT_TOTAL
    total_label_sales.alignment = ALIGN_LEFT
    total_label_sales.fill = FILL_BLUE
    for c in range(2, 12):
        ws2.cell(row=4, column=c).border = THIN_BORDER

    formula_s_qty = f"=SUM(D{start_data_row_sales}:D{end_data_row_sales})" if len(
        sales_rows) > 0 else 0
    t_qty = ws2.cell(row=4, column=4, value=formula_s_qty)
    t_qty.font = FONT_TOTAL
    t_qty.alignment = ALIGN_CENTER
    t_qty.number_format = "#,##0"
    t_qty.fill = FILL_ORANGE

    formula_s_stock = f"=SUM(E{start_data_row_sales}:E{end_data_row_sales})" if len(
        sales_rows) > 0 else 0
    t_stock = ws2.cell(row=4, column=5, value=formula_s_stock)
    t_stock.font = FONT_TOTAL
    t_stock.alignment = ALIGN_CENTER
    t_stock.number_format = "#,##0"
    t_stock.fill = FILL_ORANGE

    formula_s_profit = f"=SUM(F{start_data_row_sales}:F{end_data_row_sales})" if len(
        sales_rows) > 0 else 0
    t_profit = ws2.cell(row=4, column=6, value=formula_s_profit)
    t_profit.font = FONT_TOTAL
    t_profit.alignment = ALIGN_CENTER
    t_profit.number_format = "#,##0.00"
    t_profit.fill = FILL_ORANGE

    formula_s_vel = f"=SUM(G{start_data_row_sales}:G{end_data_row_sales})" if len(
        sales_rows) > 0 else 0
    t_vel = ws2.cell(row=4, column=7, value=formula_s_vel)
    t_vel.font = FONT_TOTAL
    t_vel.alignment = ALIGN_CENTER
    t_vel.number_format = "0.00"
    t_vel.fill = FILL_ORANGE

    formula_s_rev_m = f"=SUM(H{start_data_row_sales}:H{end_data_row_sales})" if len(
        sales_rows) > 0 else 0
    t_rev_m = ws2.cell(row=4, column=8, value=formula_s_rev_m)
    t_rev_m.font = FONT_TOTAL
    t_rev_m.alignment = ALIGN_CENTER
    t_rev_m.number_format = "#,##0.00"
    t_rev_m.fill = FILL_ORANGE

    t_share = ws2.cell(
        row=4, column=9, value=1.0 if len(sales_rows) > 0 else 0)
    t_share.font = FONT_TOTAL
    t_share.alignment = ALIGN_CENTER
    t_share.number_format = "0.0%"
    t_share.fill = FILL_ORANGE

    headers_sales = [
        "Ранг", "Наименование товара", "Продано (шт)", "Остатки (склад)",
        "Общая прибыль / Выручка", "Скорость, шт./мес.", "Выручка в месяц",
        "Доля, %", "Накоп. итог, %", "Группа ABC"
    ]
    for idx, header in enumerate(headers_sales):
        cell = ws2.cell(row=5, column=2 + idx, value=header)
        cell.font = FONT_HEADER
        cell.alignment = ALIGN_CENTER
        cell.border = THIN_BORDER

    if len(sales_rows) > 0:
        ws2.auto_filter.ref = f"B5:K{end_data_row_sales}"

    abc_fills = {"A": FILL_ABC_A, "B": FILL_ABC_B, "C": FILL_ABC_C}

    current_row_sales = start_data_row_sales
    for rank, (product_name, sold_qty, current_stock, total_profit, vel_m, rev_m, share, cum_share, abc_group, is_from_posting) in enumerate(sales_rows, start=1):
        c_rank = ws2.cell(row=current_row_sales, column=2, value=rank)
        c_rank.font = FONT_DATA
        c_rank.alignment = ALIGN_CENTER

        c_name = ws2.cell(row=current_row_sales, column=3, value=product_name)
        c_name.font = FONT_DATA
        c_name.alignment = ALIGN_LEFT

        c_qty = ws2.cell(row=current_row_sales, column=4, value=sold_qty)
        c_qty.font = FONT_DATA
        c_qty.alignment = ALIGN_CENTER
        c_qty.number_format = "#,##0"

        c_stock = ws2.cell(row=current_row_sales,
                           column=5, value=current_stock)
        c_stock.font = FONT_DATA
        c_stock.alignment = ALIGN_CENTER
        c_stock.number_format = "#,##0"

        c_profit = ws2.cell(row=current_row_sales,
                            column=6, value=total_profit)
        c_profit.font = FONT_DATA
        c_profit.alignment = ALIGN_CENTER
        c_profit.number_format = "#,##0.00"

        c_vel = ws2.cell(row=current_row_sales, column=7, value=vel_m)
        c_vel.font = FONT_DATA
        c_vel.alignment = ALIGN_CENTER
        c_vel.number_format = "0.00"

        c_rev_m = ws2.cell(row=current_row_sales, column=8, value=rev_m)
        c_rev_m.font = FONT_DATA
        c_rev_m.alignment = ALIGN_CENTER
        c_rev_m.number_format = "#,##0.00"

        c_share = ws2.cell(row=current_row_sales, column=9, value=share)
        c_share.font = FONT_DATA
        c_share.alignment = ALIGN_CENTER
        c_share.number_format = "0.00%"

        c_cum = ws2.cell(row=current_row_sales, column=10, value=cum_share)
        c_cum.font = FONT_DATA
        c_cum.alignment = ALIGN_CENTER
        c_cum.number_format = "0.00%"

        c_abc = ws2.cell(row=current_row_sales, column=11, value=abc_group)
        c_abc.font = FONT_TOTAL
        c_abc.alignment = ALIGN_CENTER

        for col_idx_s in range(2, 12):
            cell = ws2.cell(row=current_row_sales, column=col_idx_s)
            cell.border = THIN_BORDER
            if is_from_posting and col_idx_s < 11:
                cell.fill = FILL_PINK

        c_abc.fill = abc_fills.get(abc_group, FILL_ABC_C)
        current_row_sales += 1

    ws2.column_dimensions["B"].width = 8
    ws2.column_dimensions["C"].width = 50
    ws2.column_dimensions["D"].width = 15
    ws2.column_dimensions["E"].width = 15
    ws2.column_dimensions["F"].width = 23
    ws2.column_dimensions["G"].width = 18
    ws2.column_dimensions["H"].width = 20
    ws2.column_dimensions["I"].width = 13
    ws2.column_dimensions["J"].width = 16
    ws2.column_dimensions["K"].width = 14

    # --- ЛИСТ 3: ДАШБОРД И ГРАФИКИ ---
    ws3 = wb.create_sheet(title="Дашборд и графики")
    ws3.sheet_view.showGridLines = True

    ws3.merge_cells("B2:M3")
    dash_title = ws3.cell(
        row=2, column=2, value=f"УПРАВЛЕНЧЕСКИЙ ДАШБОРД И ABC-АНАЛИЗ ({period_title})")
    dash_title.font = FONT_TITLE
    dash_title.alignment = ALIGN_CENTER
    dash_title.fill = FILL_BLUE
    for r in range(2, 4):
        for c in range(2, 14):
            ws3.cell(row=r, column=c).border = THIN_BORDER

    ws3.merge_cells("B5:E5")
    t1_hdr = ws3.cell(
        row=5, column=2, value="Структура склада по срокам хранения")
    t1_hdr.font = FONT_SUBTITLE
    t1_hdr.alignment = ALIGN_LEFT

    stock_summary_headers = ["Группа хранения",
                             "Кол-во (шт)", "Сумма склада", "Доля, %"]
    for idx, h in enumerate(stock_summary_headers):
        cell = ws3.cell(row=6, column=2 + idx, value=h)
        cell.font = FONT_HEADER
        cell.alignment = ALIGN_CENTER
        cell.fill = FILL_BLUE
        cell.border = THIN_BORDER

    stock_refs = [
        ("Группа A (0–60 дней)", "='Анализ склада'!C3", "='Анализ склада'!E3"),
        ("Группа B (61–120 дней)", "='Анализ склада'!J3", "='Анализ склада'!L3"),
        ("Группа C (121+ дней)", "='Анализ склада'!Q3", "='Анализ склада'!S3"),
    ]
    for i, (label, ref_qty, ref_sum) in enumerate(stock_refs):
        r = 7 + i
        c_lbl = ws3.cell(row=r, column=2, value=label)
        c_lbl.font = FONT_DATA
        c_lbl.alignment = ALIGN_LEFT
        c_lbl.border = THIN_BORDER

        c_q = ws3.cell(row=r, column=3, value=ref_qty)
        c_q.font = FONT_DATA
        c_q.alignment = ALIGN_CENTER
        c_q.number_format = "#,##0"
        c_q.border = THIN_BORDER

        c_s = ws3.cell(row=r, column=4, value=ref_sum)
        c_s.font = FONT_DATA
        c_s.alignment = ALIGN_CENTER
        c_s.number_format = "#,##0.00"
        c_s.border = THIN_BORDER

        c_p = ws3.cell(row=r, column=5, value=f"=IF($D$10>0, D{r}/$D$10, 0)")
        c_p.font = FONT_DATA
        c_p.alignment = ALIGN_CENTER
        c_p.number_format = "0.0%"
        c_p.border = THIN_BORDER

    ws3.cell(row=10, column=2, value="ИТОГО СКЛАД:").font = FONT_TOTAL
    ws3.cell(row=10, column=2).alignment = ALIGN_LEFT
    ws3.cell(row=10, column=2).fill = FILL_ORANGE
    ws3.cell(row=10, column=2).border = THIN_BORDER

    c_tot_q = ws3.cell(row=10, column=3, value="=SUM(C7:C9)")
    c_tot_q.font = FONT_TOTAL
    c_tot_q.alignment = ALIGN_CENTER
    c_tot_q.number_format = "#,##0"
    c_tot_q.fill = FILL_ORANGE
    c_tot_q.border = THIN_BORDER

    c_tot_s = ws3.cell(row=10, column=4, value="=SUM(D7:D9)")
    c_tot_s.font = FONT_TOTAL
    c_tot_s.alignment = ALIGN_CENTER
    c_tot_s.number_format = "#,##0.00"
    c_tot_s.fill = FILL_ORANGE
    c_tot_s.border = THIN_BORDER

    c_tot_p = ws3.cell(row=10, column=5, value="=SUM(E7:E9)")
    c_tot_p.font = FONT_TOTAL
    c_tot_p.alignment = ALIGN_CENTER
    c_tot_p.number_format = "0.0%"
    c_tot_p.fill = FILL_ORANGE
    c_tot_p.border = THIN_BORDER

    ws3.merge_cells("B12:F12")
    t2_hdr = ws3.cell(row=12, column=2,
                      value="Структура выручки по группам Парето (ABC)")
    t2_hdr.font = FONT_SUBTITLE
    t2_hdr.alignment = ALIGN_LEFT

    abc_summary_headers = [
        "Группа ABC", "Позиций (SKU)", "Продано (шт)", "Выручка", "Доля выручки, %"]
    for idx, h in enumerate(abc_summary_headers):
        cell = ws3.cell(row=13, column=2 + idx, value=h)
        cell.font = FONT_HEADER
        cell.alignment = ALIGN_CENTER
        cell.fill = FILL_BLUE
        cell.border = THIN_BORDER

    abc_meta = [
        ("A", "Группа A (Лидеры — до 80%)", FILL_ABC_A),
        ("B", "Группа B (Середняк — 80–95%)", FILL_ABC_B),
        ("C", "Группа C (Хвост — 95–100%)", FILL_ABC_C),
    ]
    for i, (code, label, fill_style) in enumerate(abc_meta):
        r = 14 + i
        grp_items = [x for x in sales_rows if x[8] == code]
        sku_cnt = len(grp_items)
        qty_sum = sum(x[1] for x in grp_items)
        rev_sum = sum(x[3] for x in grp_items)

        c_lbl = ws3.cell(row=r, column=2, value=label)
        c_lbl.font = FONT_DATA
        c_lbl.alignment = ALIGN_LEFT
        c_lbl.fill = fill_style
        c_lbl.border = THIN_BORDER

        c_sku = ws3.cell(row=r, column=3, value=sku_cnt)
        c_sku.font = FONT_DATA
        c_sku.alignment = ALIGN_CENTER
        c_sku.number_format = "#,##0"
        c_sku.border = THIN_BORDER

        c_q = ws3.cell(row=r, column=4, value=qty_sum)
        c_q.font = FONT_DATA
        c_q.alignment = ALIGN_CENTER
        c_q.number_format = "#,##0"
        c_q.border = THIN_BORDER

        c_rev = ws3.cell(row=r, column=5, value=rev_sum)
        c_rev.font = FONT_DATA
        c_rev.alignment = ALIGN_CENTER
        c_rev.number_format = "#,##0.00"
        c_rev.border = THIN_BORDER

        c_sh = ws3.cell(row=r, column=6, value=f"=IF($E$17>0, E{r}/$E$17, 0)")
        c_sh.font = FONT_DATA
        c_sh.alignment = ALIGN_CENTER
        c_sh.number_format = "0.0%"
        c_sh.border = THIN_BORDER

    ws3.cell(row=17, column=2, value="ИТОГО ПРОДАЖИ:").font = FONT_TOTAL
    ws3.cell(row=17, column=2).alignment = ALIGN_LEFT
    ws3.cell(row=17, column=2).fill = FILL_ORANGE
    ws3.cell(row=17, column=2).border = THIN_BORDER

    for col_i, fmt in [(3, "#,##0"), (4, "#,##0"), (5, "#,##0.00"), (6, "0.0%")]:
        col_let = openpyxl.utils.get_column_letter(col_i)
        c_tot = ws3.cell(row=17, column=col_i,
                         value=f"=SUM({col_let}14:{col_let}16)")
        c_tot.font = FONT_TOTAL
        c_tot.alignment = ALIGN_CENTER
        c_tot.number_format = fmt
        c_tot.fill = FILL_ORANGE
        c_tot.border = THIN_BORDER

    pie = PieChart()
    pie.title = "Структура стоимости склада по срокам хранения"
    pie.style = 10
    labels_pie = Reference(ws3, min_col=2, min_row=7, max_row=9)
    data_pie = Reference(ws3, min_col=4, min_row=6, max_row=9)
    pie.add_data(data_pie, titles_from_data=True)
    pie.set_categories(labels_pie)
    pie.dataLabels = DataLabelList()
    pie.dataLabels.showPercent = True
    pie.width = 16
    pie.height = 10
    ws3.add_chart(pie, "G5")

    if len(sales_rows) > 0:
        top_n = min(10, len(sales_rows))
        bar = BarChart()
        bar.type = "bar"
        bar.style = 11
        bar.title = f"ТОП-{top_n} самых прибыльных товаров ({period_title})"
        bar.y_axis.title = "Товар"
        bar.x_axis.title = "Выручка"
        bar.legend = None
        data_bar = Reference(ws2, min_col=6, min_row=5, max_row=5 + top_n)
        cats_bar = Reference(ws2, min_col=3, min_row=6, max_row=5 + top_n)
        bar.add_data(data_bar, titles_from_data=True)
        bar.set_categories(cats_bar)
        bar.width = 28
        bar.height = 14
        ws3.add_chart(bar, "B19")

    ws3.column_dimensions["B"].width = 30
    ws3.column_dimensions["C"].width = 16
    ws3.column_dimensions["D"].width = 20
    ws3.column_dimensions["E"].width = 22
    ws3.column_dimensions["F"].width = 18

    # --- ЛИСТ 4: СИГНАЛЫ (УПРАВЛЕНЧЕСКИЕ РЕКОМЕНДАЦИИ) ---
    ws4 = wb.create_sheet(title="Сигналы")
    ws4.sheet_view.showGridLines = True
    ws4.freeze_panes = "B7"

    ws4.merge_cells("B2:K3")
    sig_main_title = ws4.cell(
        row=2, column=2, value=f"УПРАВЛЕНЧЕСКИЕ СИГНАЛЫ: ЗАКУПКИ И НЕЛИКВИДЫ ({period_title})")
    sig_main_title.font = FONT_TITLE
    sig_main_title.alignment = ALIGN_CENTER
    sig_main_title.fill = FILL_BLUE
    for r in range(2, 4):
        for c in range(2, 12):
            ws4.cell(row=r, column=c).border = THIN_BORDER

    signals_start_row = 5

    ws4.merge_cells(start_row=signals_start_row, start_column=2,
                    end_row=signals_start_row, end_column=5)
    sig1_title = ws4.cell(
        row=signals_start_row,
        column=2,
        value="СИГНАЛ 1: Срочно в закупку (Лидеры группы A, продажи от 2 шт., остаток 0–1 шт.)"
    )
    sig1_title.font = FONT_SUBTITLE
    sig1_title.alignment = ALIGN_LEFT

    sig1_headers = ["Товар (Группа A)", "Продано (шт)",
                    "Остаток", "Выручка за период"]
    for idx, h in enumerate(sig1_headers):
        c = ws4.cell(row=signals_start_row + 1, column=2 + idx, value=h)
        c.font = FONT_HEADER
        c.alignment = ALIGN_CENTER
        c.fill = FILL_PINK
        c.border = THIN_BORDER

    deficit_items = [x for x in sales_rows if x[8]
                     == "A" and x[1] >= 2 and x[2] <= 1]
    r_sig1 = signals_start_row + 2
    if deficit_items:
        for p_name, s_qty, cur_stock, tot_rev, _, _, _, _, _, _ in deficit_items:
            c1 = ws4.cell(row=r_sig1, column=2, value=p_name)
            c1.font = FONT_DATA
            c1.alignment = ALIGN_LEFT
            c1.border = THIN_BORDER

            c2 = ws4.cell(row=r_sig1, column=3, value=s_qty)
            c2.font = FONT_DATA
            c2.alignment = ALIGN_CENTER
            c2.number_format = "#,##0"
            c2.border = THIN_BORDER

            c3 = ws4.cell(row=r_sig1, column=4, value=cur_stock)
            c3.font = FONT_TOTAL
            c3.alignment = ALIGN_CENTER
            c3.number_format = "#,##0"
            c3.border = THIN_BORDER
            if cur_stock == 0:
                c3.fill = FILL_PINK

            c4 = ws4.cell(row=r_sig1, column=5, value=tot_rev)
            c4.font = FONT_DATA
            c4.alignment = ALIGN_CENTER
            c4.number_format = "#,##0.00"
            c4.border = THIN_BORDER
            r_sig1 += 1
    else:
        ws4.merge_cells(start_row=r_sig1, start_column=2,
                        end_row=r_sig1, end_column=5)
        c_empty = ws4.cell(
            row=r_sig1, column=2, value="Дефицита по регулярным хитам группы A (от 2 продаж) нет")
        c_empty.font = FONT_DATA
        c_empty.alignment = ALIGN_CENTER
        c_empty.border = THIN_BORDER

    sales_abc_map = {x[0]: x[8] for x in sales_rows}
    illiquid_items = []
    for p_name, p_qty, p_price, p_days, _ in analytics_data["group_C"]:
        abc_cat = sales_abc_map.get(p_name, "Нет продаж")
        if abc_cat in ("C", "Нет продаж"):
            illiquid_items.append(
                (p_name, p_qty, p_qty * p_price, p_days, abc_cat))

    illiquid_items.sort(key=lambda x: x[2], reverse=True)

    ws4.merge_cells(start_row=signals_start_row, start_column=7,
                    end_row=signals_start_row, end_column=11)
    sig2_title = ws4.cell(row=signals_start_row, column=7,
                          value="СИГНАЛ 2: Замороженный капитал (Склад 121+ дней, группа C / без продаж)")
    sig2_title.font = FONT_SUBTITLE
    sig2_title.alignment = ALIGN_LEFT

    sig2_headers = ["Товар на складе", "Остаток",
                    "Заморожено денег", "Дней на складе", "Статус ABC"]
    for idx, h in enumerate(sig2_headers):
        c = ws4.cell(row=signals_start_row + 1, column=7 + idx, value=h)
        c.font = FONT_HEADER
        c.alignment = ALIGN_CENTER
        c.fill = FILL_ABC_B
        c.border = THIN_BORDER

    r_sig2 = signals_start_row + 2
    if illiquid_items:
        for p_name, p_qty, frozen_sum, p_days, abc_cat in illiquid_items:
            c1 = ws4.cell(row=r_sig2, column=7, value=p_name)
            c1.font = FONT_DATA
            c1.alignment = ALIGN_LEFT
            c1.border = THIN_BORDER

            c2 = ws4.cell(row=r_sig2, column=8, value=p_qty)
            c2.font = FONT_DATA
            c2.alignment = ALIGN_CENTER
            c2.number_format = "#,##0"
            c2.border = THIN_BORDER

            c3 = ws4.cell(row=r_sig2, column=9, value=frozen_sum)
            c3.font = FONT_DATA
            c3.alignment = ALIGN_CENTER
            c3.number_format = "#,##0.00"
            c3.border = THIN_BORDER

            c4 = ws4.cell(row=r_sig2, column=10, value=p_days)
            c4.font = FONT_DATA
            c4.alignment = ALIGN_CENTER
            c4.number_format = "0"
            c4.border = THIN_BORDER

            c5 = ws4.cell(row=r_sig2, column=11, value=abc_cat)
            c5.font = FONT_DATA
            c5.alignment = ALIGN_CENTER
            c5.border = THIN_BORDER
            c5.fill = FILL_ABC_C
            r_sig2 += 1
    else:
        ws4.merge_cells(start_row=r_sig2, start_column=7,
                        end_row=r_sig2, end_column=11)
        c_empty2 = ws4.cell(
            row=r_sig2, column=7, value="Критичных неликвидов свыше 120 дней не найдено")
        c_empty2.font = FONT_DATA
        c_empty2.alignment = ALIGN_CENTER
        c_empty2.border = THIN_BORDER

    ws4.column_dimensions["B"].width = 45
    ws4.column_dimensions["C"].width = 16
    ws4.column_dimensions["D"].width = 14
    ws4.column_dimensions["E"].width = 22
    ws4.column_dimensions["F"].width = 4
    ws4.column_dimensions["G"].width = 45
    ws4.column_dimensions["H"].width = 14
    ws4.column_dimensions["I"].width = 20
    ws4.column_dimensions["J"].width = 16
    ws4.column_dimensions["K"].width = 16

    wb.save(output_path)
