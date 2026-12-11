# Personal Finance Manager

This repository contains the public, installable web app in `web-app/`.

The Excel workbook and archive files are intentionally excluded because they can contain private financial data. The app can be hosted with GitHub Pages by publishing the `web-app` directory (or, for a simple Pages setup, use the supplied `web-app` files as the repository root).

## Privacy

Do not commit workbooks, exported transactions, OAuth secrets, access tokens, or `.env` files. The current PWA asks each user for their own Google OAuth client ID at runtime and stores data locally in the browser unless that user explicitly connects Google Drive.
