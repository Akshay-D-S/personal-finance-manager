# Personal Finance Manager

The app creates a personal Excel ledger from the accounts you add. A savings account and a credit card get different sheets. You can enter transactions here, or download the file and edit it in Excel.

The Excel workbook and archive files are intentionally excluded because they can contain private financial data. The app can be hosted with GitHub Pages by publishing the `web-app` directory (or, for a simple Pages setup, use the supplied `web-app` files as the repository root).

## Privacy

Do not commit workbooks, exported transactions, OAuth secrets, access tokens, API keys, or `.env` files. The workbook stays in this browser. Google Drive is optional: the app requests only the `drive.file` scope (the one workbook you choose), keeps the access token in memory, and saves an on-device backup before it replaces a copy.
