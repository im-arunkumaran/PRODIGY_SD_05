import requests
from bs4 import BeautifulSoup
from openpyxl import Workbook
from openpyxl.styles import Font

url = "http://books.toscrape.com/"
page = requests.get(url)
page.encoding = "utf-8"

soup = BeautifulSoup(page.text, "html.parser")

books = soup.find_all("article", class_="product_pod")

wb = Workbook()
ws = wb.active

# bold headings
bold = Font(bold=True)

ws["A1"] = "Book Name"
ws["B1"] = "Price"

ws["A1"].font = bold
ws["B1"].font = bold

row = 2

for book in books:
    name = book.h3.a["title"]
    price = book.find("p", class_="price_color").text.replace("Â","")

    ws.cell(row=row, column=1).value = name
    ws.cell(row=row, column=2).value = price

    print(name, "-", price)
    row += 1

wb.save("books.xlsx")

print("Data saved to books.xlsx")
