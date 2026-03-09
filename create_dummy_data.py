#!/usr/bin/env python3
"""Create dummy debtor data Excel file for demo purposes."""

import os
import xlsxwriter

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
OUTPUT_PATH = os.path.join(SCRIPT_DIR, "data", "debtors_sample.xlsx")

HEADERS = [
    "שם לקוח",
    "שם חייב",
    "ת.ז. חייב",
    "כתובת חייב",
    "סכום קרן",
    "מספר צ'ק / פסק דין",
    "הוצאות",
    "סוג תיק",
    "תאריך חוב",
    "טלפון חייב",
    "סטטוס",
]

ROWS = [
    ["אברהם כהן", "דוד ישראלי", "012345678", "רח' הרצל 15, תל אביב", 15000, "צ'ק 784523", 500, "צ'ק", "2025-06-15", "050-1234567", "חדש"],
    ["שרה לוי", "רחל מזרחי", "023456789", "רח' ויצמן 42, חיפה", 8500, "פס\"ד 2025/1234", 750, "פסק דין", "2025-04-20", "052-9876543", "מכתב דרישה נשלח"],
    ["יוסף מלכה", "משה אביטל", "034567890", "רח' בן גוריון 8, באר שבע", 32000, "שטר 90012", 1200, "שטר", "2025-03-10", "054-5551234", "מסירה אישית"],
    ["מרים גולן", "יעקב פרץ", "045678901", "רח' רוטשילד 23, ראשון לציון", 5200, "צ'ק 331287", 350, "צ'ק", "2025-08-01", "050-7773344", "הוצאה לפועל"],
    ["אברהם כהן", "נועה שלום", "056789012", "רח' סוקולוב 7, נתניה", 47500, "פס\"ד 2025/5678", 2100, "פסק דין", "2025-01-12", "053-1112233", "מכתב דרישה נשלח"],
    ["רונית דהן", "אלי בן דוד", "067890123", "רח' ז'בוטינסקי 55, פתח תקווה", 12800, "צ'ק 992341", 600, "צ'ק", "2025-07-28", "058-4445566", "חדש"],
    ["יוסף מלכה", "סיגל כהן", "078901234", "רח' אלנבי 112, תל אביב", 9300, "שטר 70045", 450, "שטר", "2025-05-05", "050-8889900", "מסירה אישית"],
    ["שרה לוי", "חיים ברק", "089012345", "רח' הנשיא 3, הרצליה", 21000, "פס\"ד 2024/9012", 900, "פסק דין", "2024-11-30", "052-3334455", "שולם"],
    ["רונית דהן", "ענת שפירא", "090123456", "רח' המלך דוד 19, ירושלים", 6700, "צ'ק 445678", 400, "צ'ק", "2025-09-14", "054-6667788", "חדש"],
    ["מרים גולן", "עומר חדד", "001234567", "רח' הגפן 31, כפר סבא", 38000, "שטר 80023", 1500, "שטר", "2025-02-22", "050-2223344", "הוצאה לפועל"],
]


def main():
    os.makedirs(os.path.dirname(OUTPUT_PATH), exist_ok=True)
    workbook = xlsxwriter.Workbook(OUTPUT_PATH)
    worksheet = workbook.add_worksheet("חייבים")

    # Header format
    header_fmt = workbook.add_format({
        "bold": True,
        "bg_color": "#4472C4",
        "font_color": "white",
        "border": 1,
        "align": "right",
        "font_size": 12,
    })

    # Data format
    data_fmt = workbook.add_format({"border": 1, "align": "right", "font_size": 11})
    money_fmt = workbook.add_format({"border": 1, "align": "right", "font_size": 11, "num_format": '#,##0 ₪'})

    # Set RTL
    worksheet.right_to_left()

    # Set column widths
    widths = [15, 15, 12, 25, 12, 18, 10, 10, 12, 14, 18]
    for i, w in enumerate(widths):
        worksheet.set_column(i, i, w)

    # Write headers
    for col, header in enumerate(HEADERS):
        worksheet.write(0, col, header, header_fmt)

    # Write data
    for row_idx, row_data in enumerate(ROWS, start=1):
        for col_idx, value in enumerate(row_data):
            fmt = money_fmt if col_idx in (4, 6) else data_fmt
            worksheet.write(row_idx, col_idx, value, fmt)

    workbook.close()
    print(f"✅ Created {OUTPUT_PATH}")
    print(f"   {len(ROWS)} debtor records")


if __name__ == "__main__":
    main()
