# Excel Combiner

A small browser app for combining Excel `.xlsx` files into one workbook.

## What It Does

- Lets you choose a folder of Excel files or drag files into the page.
- Lets you choose which worksheet to combine, or use the first worksheet in each file.
- Waits to load worksheet data until after a worksheet is chosen.
- Shows the detected header row and sample rows for all selected files in a scrollable preview area.
- Skips temporary Excel files that start with `~$`.
- Skips prior output files that start with `combined_output` or `combined_ouput`.
- Adds a `Source File` column.
- Removes duplicate rows while ignoring the `Source File` column.
- Optionally combines matching items by column A, sums quantity from column C, sums revenue from column K, and adds an average revenue column.
- Downloads the combined file with the name you choose.

The web app runs in the browser, so files are not uploaded to a server.

## Local Use

Open `index.html` in a browser.

## Deploy To Vercel

1. Push this folder to a GitHub repository.
2. In Vercel, choose **Add New Project**.
3. Import the GitHub repository.
4. Keep the default settings and deploy.

After that, Vercel will automatically redeploy when you push changes to GitHub.

## Desktop Python Version

The original desktop script is still available as `combine_excel.py`.

## Security and privacy

The spreadsheet parser is a locally hosted copy of SheetJS CE 0.20.3 from its official CDN (license in vendor/SHEETJS-LICENSE.txt), so no third-party script is loaded while using the app. Production CSP disallows network requests and framing. The browser rejects selections above 500 files, 50 MB per file or 250 MB total, and worksheet/combined used ranges above five million cells. These are resource guardrails, not a guarantee that all malformed files are safe; use trusted workbook files and split large batches.
