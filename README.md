# SheetGuard — Google Sheets Add-on for Shopify/GMC Feeds & EU Invoices

Zero-dependency Google Sheets Add-on using strictly the non-restricted `spreadsheets.currentonly` OAuth scope (zero CASA review friction).

## Features
- **Shopify & Google Merchant Center (GMC) Feed Auditor**: Validates product title length, prices, EAN-13 / UPC-12 / GTIN check digits, and HTTPS URLs directly in Google Sheets, highlighting broken cells in red.
- **EU B2B Invoice Auditor**: Validates MOD-97 IBAN checksums, EU VAT IDs, and `Net + Tax = Gross` EN 16931 (`BR-CO-15`) arithmetic.
- **Freemium Licensing**: Free up to 50 rows/run; unlock unlimited rows via Creem Pro key at https://einvoice.ii-x.com/#pricing.
