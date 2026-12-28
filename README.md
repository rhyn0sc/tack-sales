# Tack Sales

A consignment tracker for selling tack: inventory with Google Drive photo folders, PayPal G&S quotes, sold items, and a 20% profit breakdown by month and year.

Live at: https://rhyn0sc.github.io/tack-sales/

The page is public but holds no data. Items and sales live in a private spreadsheet, and photos in Drive folders, inside one Google account. The page reaches them through a small Apps Script ([`apps-script/Code.gs`](apps-script/Code.gs)) that only answers requests carrying a secret key.

## Setup

Open the live page and follow **First-time setup** (about 10 minutes, on a computer). To add another phone or computer, use **Settings → Copy connection link**. Treat that link like a password.

## Good to know

- **Profit** is 20% of the final item price. Shipping and the PayPal fee are never counted.
- **G&S total** is worked out so that price + shipping is left after PayPal's fee. The rate is in Settings.
- **Photo folders** are named `Brand_Type`, and anyone with the link can view them. Marking an item Sold or Returned moves its folder to the Drive trash, where it can be restored for 30 days.
- **Changing the script later:** paste the new version with your key in it, then **Deploy → Manage deployments → Edit → Version: New version**. This keeps the same URL.
