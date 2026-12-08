# Coffee Shop Sales Dashboard | Excel

An interactive Excel dashboard that analyzes coffee orders from January 2022 to August 2025: revenue trends, products, roast types, cup sizes, countries and top customers.

> **Credit:** The dataset and tutorial come from **Mo Chen** ([video: The ONLY EXCEL PORTFOLIO PROJECT YOU NEED](https://www.youtube.com/watch?v=m13o5aqeCbM) and [project files on GitHub](https://github.com/mochen862/excel-project-coffee-sales)). I built the dashboard layout and design in my own way. The dataset is not included in this repository, so please use the link above to get it.

## Dashboard preview
![Coffee Shop Sales Dashboard](screenshots/dashboard.png)

## Key numbers
| Metric | Value |
|---|---|
| Total revenue | $45,134.26 |
| Total cups sold | 3,551 |
| Total order items | 1,000 |
| Avg. sale value (per order item) | $45.13 |
| Top product | Excelsa ($12,306.44) |

Note: the 1,000 order items belong to 957 unique order IDs, because some orders include more than one product.

## What the data shows
- **Top product:** Excelsa leads with $12,306, followed closely by Liberica ($12,054) and Arabica ($11,769). Robusta is the lowest at $9,005.
- **Countries:** The United States brings about 79% of revenue ($35,639), followed by Ireland ($6,697) and the United Kingdom ($2,799).
- **Cup sizes:** The 2.5 kg size brings about 53% of revenue ($23,786), and the 0.2 kg size is the smallest ($3,308).
- **Roast types:** Light roast leads with 39% ($17,354), followed by Medium (32%) and Dark (29%).
- **Customers:** The top 5 customers each spent between about $278 and $317.

## How it was built
**Data preparation (orders sheet)**
- Converted the orders range into an Excel Table.
- Used **XLOOKUP** to bring customer name, email, country and loyalty card from the customers sheet (with an IF to handle blank emails).
- Used **INDEX-MATCH** to bring coffee type, roast type, size and unit price from the products sheet.
- Calculated **Sales** as quantity x unit price.
- Used **nested IF** formulas to turn codes (such as Rob, Exc, M, L) into full names (Robusta, Excelsa, Medium, Light).

**Dashboard**
- **14 Pivot Tables** feeding **7 Pivot Charts**: monthly revenue trend, revenue by coffee type, revenue by roast type, revenue by country, top 5 customers, sales by cup size, and sales by coffee type and roast type.
- **Slicers** for coffee type, size, roast type and country, and a **Timeline** for the order date, all connected to the pivot tables.
- **KPI cards** linked to pivot table cells.

## Excel workbook
The workbook is not published in this repository because it contains the tutorial dataset, including customer details. To work with the same data, download it from [Mo Chen's repository](https://github.com/mochen862/excel-project-coffee-sales). If you would like to see my workbook, I am happy to walk you through it on a screen share. You can reach me on [LinkedIn](https://www.linkedin.com/in/ekansh-goil-8a03b1124/).

## Tools
Microsoft Excel (XLOOKUP, INDEX-MATCH, IF, Excel Tables, Pivot Tables and Charts, Slicers, Timeline)
