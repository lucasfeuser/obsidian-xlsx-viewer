"""Generate test fixtures for the xlsx-viewer plugin.

Run from the plugin root:
    python3 scripts/build-fixtures.py

Outputs to fixtures/. Idempotent — overwrites existing files.
"""
import os
import xlsxwriter

FIX_DIR = os.path.join(os.path.dirname(__file__), "..", "fixtures")
os.makedirs(FIX_DIR, exist_ok=True)


def write_simple_single_sheet():
    path = os.path.join(FIX_DIR, "simple-single-sheet.xlsx")
    wb = xlsxwriter.Workbook(path)
    ws = wb.add_worksheet("Data")
    ws.write_row(0, 0, ["Name", "Age", "City"])
    ws.write_row(1, 0, ["Alice", 30, "Seattle"])
    ws.write_row(2, 0, ["Bob", 25, "Boston"])
    ws.write_row(3, 0, ["Carol", 41, "Chicago"])
    wb.close()
    print(f"wrote {path}")


def write_currency_test():
    path = os.path.join(FIX_DIR, "currency-test.xlsx")
    wb = xlsxwriter.Workbook(path)
    ws = wb.add_worksheet("Projections")
    usd = wb.add_format({"num_format": '"$"#,##0.00'})
    pct = wb.add_format({"num_format": "0.0%"})
    bold = wb.add_format({"bold": True})
    ws.write_row(0, 0, ["Year", "Revenue", "Growth"], bold)
    ws.write(1, 0, "Year 1"); ws.write_number(1, 1, 1_200_000, usd); ws.write_number(1, 2, 0.15, pct)
    ws.write(2, 0, "Year 2"); ws.write_number(2, 1, 1_500_000, usd); ws.write_number(2, 2, 0.25, pct)
    ws.write(3, 0, "Year 3"); ws.write_number(3, 1, 1_900_000, usd); ws.write_number(3, 2, 0.27, pct)
    wb.close()
    print(f"wrote {path}")


def write_multi_sheet():
    path = os.path.join(FIX_DIR, "multi-sheet.xlsx")
    wb = xlsxwriter.Workbook(path)
    for name, data in [
        ("P&L", [["Revenue", 1000], ["COGS", 600], ["Gross", 400]]),
        ("BS", [["Cash", 500], ["AR", 200], ["Total Assets", 700]]),
        ("CF", [["Opening Cash", 100], ["Inflow", 500], ["Outflow", -300]]),
        ("Notes", [["Date", "Note"], ["2026-01-15", "Initial forecast"], ["2026-02-01", "Updated assumptions"]]),
    ]:
        ws = wb.add_worksheet(name)
        for r, row in enumerate(data):
            ws.write_row(r, 0, row)
    wb.close()
    print(f"wrote {path}")


def write_merged_cells():
    path = os.path.join(FIX_DIR, "merged-cells.xlsx")
    wb = xlsxwriter.Workbook(path)
    ws = wb.add_worksheet("Merged")
    title = wb.add_format({"bold": True, "align": "center", "bg_color": "#1F4E79", "font_color": "white"})
    ws.merge_range("A1:D1", "Quarterly Report", title)
    ws.write_row(1, 0, ["Q1", "Q2", "Q3", "Q4"])
    ws.write_row(2, 0, [100, 200, 300, 400])
    ws.merge_range("A4:B4", "Totals (H1):")
    ws.write(3, 2, 300)
    wb.close()
    print(f"wrote {path}")


def write_large_5k_rows():
    path = os.path.join(FIX_DIR, "large-5k-rows.xlsx")
    wb = xlsxwriter.Workbook(path)
    ws = wb.add_worksheet("Big")
    ws.write_row(0, 0, ["Index", "Value A", "Value B", "Value C"])
    for i in range(1, 5001):
        ws.write_row(i, 0, [i, i * 2, i * 3.14, f"row-{i}"])
    wb.close()
    print(f"wrote {path}")


def write_formulas():
    path = os.path.join(FIX_DIR, "formulas.xlsx")
    wb = xlsxwriter.Workbook(path)
    ws = wb.add_worksheet("Formulas")
    ws.write_row(0, 0, ["A", "B", "Sum"])
    ws.write(1, 0, 10); ws.write(1, 1, 20); ws.write_formula(1, 2, "=A2+B2", None, 30)
    ws.write(2, 0, 7);  ws.write(2, 1, 3);  ws.write_formula(2, 2, "=A3*B3", None, 21)
    wb.close()
    print(f"wrote {path}")


def write_dates_times():
    path = os.path.join(FIX_DIR, "dates-times.xlsx")
    import datetime
    wb = xlsxwriter.Workbook(path)
    ws = wb.add_worksheet("Dates")
    d_fmt = wb.add_format({"num_format": "yyyy-mm-dd"})
    t_fmt = wb.add_format({"num_format": "h:mm:ss AM/PM"})
    ws.write_row(0, 0, ["Event", "Date", "Time"])
    ws.write(1, 0, "Open");  ws.write_datetime(1, 1, datetime.datetime(2026, 5, 27), d_fmt); ws.write_datetime(1, 2, datetime.datetime(2026, 1, 1, 9, 30, 0), t_fmt)
    ws.write(2, 0, "Close"); ws.write_datetime(2, 1, datetime.datetime(2026, 6, 1),  d_fmt); ws.write_datetime(2, 2, datetime.datetime(2026, 1, 1, 17, 0, 0), t_fmt)
    wb.close()
    print(f"wrote {path}")


def write_borders_colors_fonts():
    path = os.path.join(FIX_DIR, "borders-colors-fonts.xlsx")
    wb = xlsxwriter.Workbook(path)
    ws = wb.add_worksheet("Style")
    header = wb.add_format({"bold": True, "bg_color": "#1F4E79", "font_color": "white", "border": 1})
    yellow = wb.add_format({"bg_color": "#FFFF00", "border": 2})
    italic_red = wb.add_format({"italic": True, "font_color": "#FF0000"})
    ws.write_row(0, 0, ["Bold", "Yellow", "Italic Red"], header)
    ws.write(1, 0, "Heading", header)
    ws.write(1, 1, "Highlight", yellow)
    ws.write(1, 2, "Warning", italic_red)
    wb.close()
    print(f"wrote {path}")


def write_live_edit_test():
    path = os.path.join(FIX_DIR, "live-edit-test.xlsx")
    wb = xlsxwriter.Workbook(path)
    ws = wb.add_worksheet("Live")
    ws.write_row(0, 0, ["Try editing me in Excel", "Then watch this view update"])
    ws.write_row(1, 0, ["Cell A2", "Cell B2"])
    wb.close()
    print(f"wrote {path}")


def write_inserted_row_test():
    path = os.path.join(FIX_DIR, "inserted-row-test.xlsx")
    wb = xlsxwriter.Workbook(path)
    ws = wb.add_worksheet("Insert")
    for r in range(10):
        ws.write_row(r, 0, [f"Row {r+1}", r, r * 100])
    wb.close()
    print(f"wrote {path}")


def write_empty():
    path = os.path.join(FIX_DIR, "empty.xlsx")
    wb = xlsxwriter.Workbook(path)
    wb.add_worksheet("Empty")  # one empty sheet
    wb.close()
    print(f"wrote {path}")


def write_corrupt():
    path = os.path.join(FIX_DIR, "corrupt.xlsx")
    with open(path, "wb") as f:
        f.write(b"this is not a valid xlsx file at all")
    print(f"wrote {path}")


def write_simple_csv():
    path = os.path.join(FIX_DIR, "simple.csv")
    with open(path, "w", encoding="utf-8") as f:
        f.write("Name,Age,City\n")
        f.write("Alice,30,Seattle\n")
        f.write("Bob,25,Boston\n")
        f.write("Carol,41,Chicago\n")
    print(f"wrote {path}")


def write_utf8_csv():
    path = os.path.join(FIX_DIR, "utf8-csv.csv")
    with open(path, "w", encoding="utf-8-sig") as f:  # with BOM
        f.write("名前,年齢,都市\n")
        f.write("Аnна,30,Москва\n")
        f.write("Élodie,28,Montréal\n")
        f.write("José,45,Madrid\n")
    print(f"wrote {path}")


if __name__ == "__main__":
    write_simple_single_sheet()
    write_currency_test()
    write_multi_sheet()
    write_merged_cells()
    write_large_5k_rows()
    write_formulas()
    write_dates_times()
    write_borders_colors_fonts()
    write_live_edit_test()
    write_inserted_row_test()
    write_empty()
    write_corrupt()
    write_simple_csv()
    write_utf8_csv()
    print("all fixtures written.")
