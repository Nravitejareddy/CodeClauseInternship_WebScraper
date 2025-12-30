import requests
from bs4 import BeautifulSoup
from datetime import datetime
from openpyxl import Workbook

# Website to scrape
url = "https://quotes.toscrape.com/"
response = requests.get(url)
response.encoding = 'utf-8'
soup = BeautifulSoup(response.text, "html.parser")

quotes = soup.find_all("div", class_="quote")

# Create workbook
wb = Workbook()
ws = wb.active
ws.title = "Quotes"

# Headers
ws.append(["S.No", "Quote", "Author", "Source"])

# Add data
for i, quote_block in enumerate(quotes, start=1):
    text = quote_block.find("span", class_="text").text
    author = quote_block.find("small", class_="author").text
    source = url
    ws.append([i, text, author, source])

# Auto-adjust column width
for col in ws.columns:
    max_length = 0
    col_letter = col[0].column_letter
    for cell in col:
        try:
            if cell.value:
                max_length = max(max_length, len(str(cell.value)))
        except:
            pass
    ws.column_dimensions[col_letter].width = max_length + 5

# Save Excel file
timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
filename = f"Quotes_{timestamp}.xlsx"
wb.save(filename)

print(f"Scraping completed. Excel file saved as {filename}")
