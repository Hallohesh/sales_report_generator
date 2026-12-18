# Sales Report Generator

I built this while teaching myself Python. It takes a messy sales spreadsheet from a made-up online makeup and perfume seller, cleans it up, and turns it into a tidy Excel report that also warns the seller when stock is running low.

All the names, products and numbers in this project are made up. I wrote them myself so I could practise on data that looks like the real thing.

## The problem

Online sellers often keep their orders in a spreadsheet that they type up in a hurry, usually from WhatsApp chats. After a few weeks it looks something like this:

- the same order typed in twice
- dates written four different ways
- the same product spelled in several ways (`fenty lipgloss`, `Fenty Lip Gloss`, `fenty gloss`)
- prices written like `N60500`, or left blank
- a quantity of 0

Numbers in a sheet like that can't be trusted until it's cleaned, so that's what this project does.

## What the script does

1. Removes exact duplicate rows (25 rows become 20).
2. Turns all the date styles into real dates.
3. Tidies customer names and product names, and fixes the misspellings, so there are 12 products instead of 19 spellings.
4. Turns prices into proper numbers and fills the blank ones using the same product's price from another order.
5. Treats the one quantity of 0 as a typo and changes it to 1.
6. Gives a repeated order ID a new number, because it belonged to a different order.
7. Works out the total for each row (quantity × unit price).
8. Builds a customer summary and a best-sellers table.
9. Combines the sales with a stock table to work out how much of each product is left, and flags anything at or below its reorder level.
10. Saves everything to an Excel report and styles it.

## The report

`cleaned_sales.xlsx` has four tabs:

- **Cleaned_Data**: the full cleaned orders
- **Best_Seller**: units sold and revenue for each product
- **Customer_Summary**: orders, items and total spent for each customer
- **low_stock_alert**: the products that need restocking, highlighted in red

Money columns show the ₦ sign with commas, the header row is coloured and stays visible when you scroll, and the columns are wide enough to read.

The script also prints a few quick checks when it runs: 20 rows, 12 products, no missing prices, no missing dates, and total sales of ₦1,561,860. If one of those looks off, I know something went wrong in the cleaning.

## Files

- `clean_sales.py`: the main script
- `messy_sales.xlsx`: the messy sample data
- `stock.xlsx`: the stock levels and reorder levels for each product
- `cleaned_sales.xlsx`: the report the script produces
- `make_messy_sales.py`: the script I used to create the messy sample data
-  `make_stock_table.py`: the script I used to build the stock table

## How to run it

1. Install Python 3, then run `pip install pandas openpyxl`.
2. Put the files in the same folder.
3. Close `cleaned_sales.xlsx` if it's open in Excel, otherwise it can't be saved.
4. Run `python clean_sales.py`.

If you see a time like `00:00:00` next to the dates in Excel, that's just how pandas saves them. The dates themselves are fine.

## Things I assumed

- The `price` column is the price of one item, not the total for the row.
- A quantity of 0 is a typing mistake, so I counted it as 1. With real client data I'd ask the seller instead of guessing.
- The list that fixes product spellings was made by looking at this sample data. For a different seller, I'd read through their product names first and build a new one.
- Customers are matched by name, since the sheet has no customer ID. Two different people with the same name would be counted as one.

## What I learned

Coming from SQL, `groupby` and `merge` felt familiar, because they work like `GROUP BY` and `JOIN`. I also learned to check the numbers after every cleaning step, because a wrong number can pass through quietly and only show up in the final report.

## Demo


https://github.com/user-attachments/assets/65ce7b11-46a1-4848-816f-1123a3ada86b

