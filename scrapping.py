import time
import random
import logging
import pandas as pd
from datetime import datetime
import requests
import re  
from bs4 import BeautifulSoup

#Setup Logging
logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(levelname)s - %(message)s',
    handlers=[logging.FileHandler("scraper_log.txt"), logging.StreamHandler()]
)

class ProfessionalScraper:
    def __init__(self):
        self.base_url = "http://books.toscrape.com/catalogue/page-{}.html"
        self.headers = {
            "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36"
        }
        self.results = []
        self.rating_map = {"One": 1, "Two": 2, "Three": 3, "Four": 4, "Five": 5}

    def clean_price(self, price_str):
        try:
            numeric_value = re.findall(r'[\d\.\,]+', price_str)
            return float(numeric_value[0]) if numeric_value else 0.0
        except Exception as e:
            logging.error(f"Price cleaning error: {e}")
            return 0.0

    def scrape_pages(self, num_pages=3):
        for page in range(1, num_pages + 1):
            url = self.base_url.format(page)
            logging.info(f"Accessing Page {page}...")
            
            try:
                response = requests.get(url, headers=self.headers, timeout=15)
                response.raise_for_status()
                soup = BeautifulSoup(response.text, "html.parser")
                books = soup.find_all("article", class_="product_pod")

                for book in books:
                    try: # SECONDARY TRY-EXCEPT: If one book fails, keep going!
                        title = book.h3.a["title"]
                        
                        rating_class = book.find("p", class_="star-rating")["class"][1]
                        rating_int = self.rating_map.get(rating_class, 0)
                        
                        raw_price = book.find("p", class_="price_color").text
                        clean_price = self.clean_price(raw_price)
                        
                        stock = book.find("p", class_="instock availability").text.strip()

                        self.results.append({
                            "Date Scraped": datetime.now().strftime("%Y-%m-%d"),
                            "Title": title,
                            "Price (£)": clean_price,
                            "Rating (Stars)": rating_int,
                            "Stock Status": stock
                        })
                    except Exception as inner_e:
                        logging.warning(f"Skipped a book on page {page} due to error: {inner_e}")

                time.sleep(random.uniform(1, 2))

            except Exception as e:
                logging.error(f" Failed to scrape page {page}: {e}")

    def export_to_excel(self):
        if not self.results:
            logging.warning("No data to export.")
            return

        df = pd.DataFrame(self.results)
        rating_summary = df.groupby("Rating (Stars)").size().reset_index(name='Count')
        timestamp = datetime.now().strftime("%Y%m%d_%H%M")
        filename = f"Market_Report_{timestamp}.xlsx"

        with pd.ExcelWriter(filename, engine='xlsxwriter') as writer:
            df.to_excel(writer, index=False, sheet_name='ProductData')
            rating_summary.to_excel(writer, index=False, sheet_name='Dashboard')
            
            workbook  = writer.book
            worksheet_data = writer.sheets['ProductData']
            worksheet_dash = writer.sheets['Dashboard']
            
            #FORMATTING
            header_format = workbook.add_format({'bold': True, 'bg_color': '#1F4E78', 'font_color': 'white', 'border': 1})
            kpi_format = workbook.add_format({'bold': True, 'font_size': 14, 'bg_color': '#D9E1F2', 'align': 'center', 'border': 2})
            
            for col_num, value in enumerate(df.columns.values):
                worksheet_data.write(0, col_num, value, header_format)

            # --- PIE CHART (Moved to Column B) ---
            pie_chart = workbook.add_chart({'type': 'pie'})
            pie_chart.add_series({
                'name': 'Book Rating Distribution',
                'categories': ['Dashboard', 1, 0, len(rating_summary), 0],
                'values':      ['Dashboard', 1, 1, len(rating_summary), 1],
                'data_labels': {'percentage': True, 'category': True},
            })
            # We insert at B2 so it stays on the left side
            worksheet_dash.insert_chart('D2', pie_chart)

            # --- KPI BOXES (Moved way over to Column J) ---
            # 1. Formatting
            currency_format = workbook.add_format({'num_format': '£#,##0.00', 'bold': True, 'font_size': 12, 'bg_color': '#D9E1F2', 'align': 'center', 'border': 1})
            label_format = workbook.add_format({'bold': True, 'bg_color': '#1F4E78', 'font_color': 'white', 'align': 'center', 'border': 1})

            # 2. Writing (Moved to J and K to avoid the chart)
            worksheet_dash.write('N2', 'TOTAL MARKET VALUE', label_format)
            worksheet_dash.write_formula('O2', f'=SUM(ProductData!C2:C{len(df)+1})', currency_format)

            # 3. Column Widths
            worksheet_dash.set_column('N:N', 25) 
            worksheet_dash.set_column('O:O', 15)
            
            # --- BAR CHART (Moved down to avoid everything) ---
            bar_chart = workbook.add_chart({'type': 'column'})
            bar_chart.add_series({
                'name': 'Price per Book (Top 10)',
                'categories': ['ProductData', 1, 1, 11, 1],
                'values':      ['ProductData', 1, 2, 11, 2],
            })
            worksheet_dash.insert_chart('D20', bar_chart)

            # Final Polish
            worksheet_dash.hide_gridlines(2)
            
        logging.info(f"Report generated sucessffully : {filename}")

if __name__ == "__main__":
    scraper = ProfessionalScraper()
    scraper.scrape_pages(num_pages=3)
    scraper.export_to_excel()