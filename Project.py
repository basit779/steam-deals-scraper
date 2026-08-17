import requests
from bs4 import BeautifulSoup
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter
from openpyxl.chart import BarChart, Reference
import time
import re

HEADERS = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
                  "(KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36"
}

all_games = []
start = 0
count = 50
max_games = 500   # kitne games chahiye - badha/ghata sakta hai

while start < max_games:
    url = (
        "https://store.steampowered.com/search/results/"
        f"?query&start={start}&count={count}"
        "&dynamic_data=&sort_by=_ASC&category1=998&supportedlang=english&ndl=1"
    )
    try:
        response = requests.get(url, headers=HEADERS, timeout=10)
        response.raise_for_status()
        soup = BeautifulSoup(response.text, "html.parser")   # seedha text, JSON nahi
        rows = soup.find_all("a", class_="search_result_row")

        if not rows:
            print("No more games, stopping")
            break

        for row in rows:
            name_tag = row.find("span", class_="title")
            name = name_tag.text.strip() if name_tag else "Unknown"

            final_price_tag = row.find("div", class_="discount_final_price")
            final_price_text = final_price_tag.text.strip() if final_price_tag else "N/A"

            original_price_tag = row.find("div", class_="discount_original_price")
            original_price_text = original_price_tag.text.strip() if original_price_tag else final_price_text

            discount_tag = row.find("div", class_="discount_pct")
            discount_text = discount_tag.text.strip() if discount_tag else "0%"
            discount_number = 0
            match = re.search(r"(\d+)", discount_text)
            if match:
                discount_number = int(match.group(1))

            all_games.append({
                "Game": name,
                "Original Price": original_price_text,
                "Current Price": final_price_text,
                "Discount %": discount_number
            })

        print(f"Fetched games {start} to {start + count}")
        start += count
        time.sleep(0.5)   # politeness delay

    except requests.exceptions.RequestException as e:
        print(f"Failed at start={start}: {e}")
        break

df = pd.DataFrame(all_games).drop_duplicates(subset=["Game"])
print("Total games scraped:", len(df))

if len(df) == 0:
    print("No data collected - send a screenshot and we'll debug it.")
else:
    top_deals = df.sort_values("Discount %", ascending=False).head(20).reset_index(drop=True)

    # ---------------- WRITE DATA SHEETS ----------------
    with pd.ExcelWriter("Steam_Games_Report.xlsx", engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name="All Games", index=False)
        top_deals.to_excel(writer, sheet_name="Top 20 Deals", index=False)

    wb = load_workbook("Steam_Games_Report.xlsx")
    data_ws = wb["All Games"]
    deals_ws = wb["Top 20 Deals"]
    last_row = data_ws.max_row

    # ---------------- SUMMARY SHEET (live formulas) ----------------
    summary_ws = wb.create_sheet("Summary")
    summary_rows = [
        ("Metric", "Value"),
        ("Total Games Scraped", f"=COUNTA('All Games'!A2:A{last_row})"),
        ("Games Currently On Sale", f'=COUNTIF(\'All Games\'!D2:D{last_row},">0")'),
        ("Average Discount % (on sale)", f'=ROUND(AVERAGEIF(\'All Games\'!D2:D{last_row},">0"),1)'),
        ("Biggest Discount Found", f"=MAX('All Games'!D2:D{last_row})"),
    ]
    for row in summary_rows:
        summary_ws.append(row)

    # ---------------- CHART: Top 10 deals bar chart ----------------
    chart = BarChart()
    chart.title = "Top 10 Biggest Discounts Right Now"
    chart.y_axis.title = "Discount %"
    chart.x_axis.title = "Game"

    data_ref = Reference(deals_ws, min_col=4, min_row=1, max_row=11)
    cats_ref = Reference(deals_ws, min_col=1, min_row=2, max_row=11)
    chart.add_data(data_ref, titles_from_data=True)
    chart.set_categories(cats_ref)
    chart.width = 24
    chart.height = 10
    deals_ws.add_chart(chart, "F2")

    # ---------------- FORMATTING ----------------
    header_fill = PatternFill(start_color="1B2838", end_color="1B2838", fill_type="solid")  # Steam dark blue
    header_font = Font(name="Arial", color="FFFFFF", bold=True, size=11)
    normal_font = Font(name="Arial", size=11)

    for ws in [data_ws, deals_ws, summary_ws]:
        for cell in ws[1]:
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center")
        for row in ws.iter_rows(min_row=2):
            for cell in row:
                cell.font = normal_font
        for col in ws.columns:
            max_len = max((len(str(c.value)) for c in col if c.value is not None), default=8)
            col_letter = get_column_letter(col[0].column)
            ws.column_dimensions[col_letter].width = max_len + 4
        ws.freeze_panes = "A2"

    wb.save("Steam_Games_Report.xlsx")
    print("Saved Steam_Games_Report.xlsx")