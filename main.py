from logic import calculate_analytics
from excel_report import build_excel_report

FILE_STOCK = "demo_stock.xlsx"
FILES_SALES = ["demo_sales.xlsx"]
FILE_POSTING = "demo_posting.xlsx"
FINAL_REPORT = "demo_analytics_report.xlsx"


DATE_FROM = "2026-03-20 00:00:00"
DATE_TO = "2026-12-09 23:59:59" 
PERIOD_TITLE = "20.03.2026 - 09.12.2026"

if __name__ == "__main__":
    print("[1/3] Сбор и расчет аналитики...")
    data = calculate_analytics(
        FILE_STOCK, FILES_SALES, FILE_POSTING, DATE_FROM, DATE_TO)

    print("[2/3] Формирование Excel-отчета и применение стилей...")
    build_excel_report(data, PERIOD_TITLE, FINAL_REPORT)

    print(f"[3/3] Готово! Отчет сохранен в файл: {FINAL_REPORT}")
