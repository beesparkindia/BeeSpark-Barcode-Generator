# Bee Spark Labels

Create printable barcode labels from Excel or CSV files in a desktop browser. The app runs locally, including PDF generation. No account, installation or internet connection is needed after download.

## Try it in a minute

1. On GitHub, choose **Code → Download ZIP**. Extract the entire folder.
2. Keep the files together and open **index.html** in Chrome or Edge.
3. Review the two example products and download the sample PDF. The first product has two copies and the second has one.
4. Download the Excel template from **Product data**. Replace both rows with your own products and save the workbook.
5. Choose the workbook, verify the preview and print queue, then download your PDF. Print at **100% / Actual size** and scan one test label before printing a batch.

## Prepare your spreadsheet

Use row 1 for headers. Save codes as text to preserve leading zeros. Use English label text. For a quick CSV test, save the lines below as products.csv in UTF-8.

```csv
Barcode,Product,MRP,Copies
000123,Notebook,65,2
BS-204-M,Shirt,899,1
```

Only Barcode is required. Copies defaults to one and must be a positive integer. MRP is a numeric price in rupees. Open **Column mapping & help** to match different headings. Use only trusted spreadsheets. Keep real inventory and customer details out of public issues and commits.

## Print settings

- Auto uses EAN-13 for 13 digits and Code 128 otherwise. Choose Code 128 explicitly for internal 13-digit identifiers. Sample codes are for testing only.
- A4 mode supports margins, gaps, cutting guides and skipping used positions on the first sheet.
- Roll mode places one label per PDF page. Match the printer paper size to the label dimensions.

## Development and checks

Edit the interface in index.html and the parsing, validation and PDF logic in app.js. Refresh the page to test. No build step is required.

Before sending a change, try the included workbook and the CSV above. Confirm the leading zeros survive, roll mode produces three pages, and a negative copy count triggers a warning. For bug reports, include the browser, print settings and a fictional example that reproduces the problem.

## Licence

Original project code is available under the [MIT licence](LICENSE). SheetJS, JsBarcode, jsPDF and embedded fonts retain their own terms. See [third-party notices](THIRD-PARTY.txt) and the headers in vendor.js.
