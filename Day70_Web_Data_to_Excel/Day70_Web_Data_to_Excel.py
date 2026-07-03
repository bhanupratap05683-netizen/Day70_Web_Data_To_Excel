"""
================================================================
DAY 70: WEB DATA TO EXCEL
84-Day Python & Advanced Excel Mastery Roadmap
Author: Bhanu Pratap Singh
================================================================
Topics Covered:
    - Auto-collect web data pipeline
    - pd.ExcelWriter with openpyxl engine
    - Multi-sheet Excel reports
    - Programmatic formatting (bold headers, column width, freeze panes)
    - Summary statistics sheet
    - Timestamped filenames
    - Data validation before export
================================================================
Requirements: pip install requests beautifulsoup4 pandas openpyxl
================================================================
"""

import requests
from bs4 import BeautifulSoup
import pandas as pd
from datetime import datetime
import time


HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/120.0.0.0 Safari/537.36"
    )
}


def scrape_quotes(max_pages=5):
    """Scrape quotes from multiple pages (reused from Day 69)."""
    all_quotes = []
    base_url = "http://quotes.toscrape.com/page/{}/"

    for page in range(1, max_pages + 1):
        url = base_url.format(page)
        try:
            resp = requests.get(url, headers=HEADERS, timeout=10)
            resp.raise_for_status()
            soup = BeautifulSoup(resp.text, "html.parser")
            
            for quote in soup.find_all("div", class_="quote"):
                all_quotes.append({
                    "Page": page,
                    "Quote": quote.find("span", class_="text").get_text(strip=True),
                    "Author": quote.find("small", class_="author").get_text(strip=True),
                })
        except Exception as e:
            print(f"Error on page {page}: {e}")
            continue
        time.sleep(1)
    
    return pd.DataFrame(all_quotes)


def format_worksheet(worksheet):
    """Apply professional formatting using openpyxl."""
    # Bold headers and freeze top row
    for cell in worksheet[1]:
        cell.font = cell.font.copy(bold=True)
    
    worksheet.freeze_panes = 'A2'
    
    # Auto-adjust column widths
    for column in worksheet.columns:
        max_length = 0
        column_letter = column[0].column_letter
        for cell in column:
            try:
                if len(str(cell.value)) > max_length:
                    max_length = len(str(cell.value))
            except:
                pass
        adjusted_width = min(max_length + 2, 50)
        worksheet.column_dimensions[column_letter].width = adjusted_width


def generate_financial_web_report(max_pages=5):
    """Complete pipeline: Scrape → Clean → Formatted Excel Export"""
    print("\n" + "="*70)
    print("DAY 70: WEB DATA TO EXCEL PIPELINE")
    print("="*70)

    # 1. Scrape
    df = scrape_quotes(max_pages)
    print(f"✅ Scraped {len(df)} records from {max_pages} pages")

    # 2. Data Validation & Cleaning
    df = df.drop_duplicates(subset=["Quote"])
    df = df[df["Quote"].notna()]
    print(f"✅ After cleaning: {len(df)} unique records")

    # 3. Generate timestamped filename
    date_str = datetime.now().strftime("%Y-%m-%d")
    filename = f"market_quotes_report_{date_str}.xlsx"
    
    # 4. Create Summary Statistics
    summary = {
        "Metric": [
            "Total Quotes",
            "Unique Authors",
            "Pages Scraped",
            "Report Generated",
            "Avg Quotes per Page"
        ],
        "Value": [
            len(df),
            df["Author"].nunique(),
            max_pages,
            datetime.now().strftime("%Y-%m-%d %H:%M"),
            round(len(df) / max_pages, 2)
        ]
    }
    summary_df = pd.DataFrame(summary)

    # 5. Export with formatting
    with pd.ExcelWriter(filename, engine='openpyxl') as writer:
        # Write Raw Data
        df.to_excel(writer, sheet_name="Raw_Data", index=False)
        # Write Summary
        summary_df.to_excel(writer, sheet_name="Summary", index=False)
        
        # Get workbook for formatting
        workbook = writer.book
        raw_sheet = workbook["Raw_Data"]
        summary_sheet = workbook["Summary"]
        
        format_worksheet(raw_sheet)
        format_worksheet(summary_sheet)

    print(f"✅ Professional Excel report created: {filename}")
    print("   Sheets created: 'Raw_Data' and 'Summary'")
    print("   Formatting applied: bold headers, auto column width, frozen panes")
    print("\n🎯 DAY 70 COMPLETED SUCCESSFULLY")


if __name__ == "__main__":
    generate_financial_web_report(max_pages=5)