# Shipping Label Automation

Google Apps Script for Custom Patch Lab's Google Forms, Google Sheets, and Shippo shipping workflow. Orders move through **New Orders → Completed → Shipped**.

## Files

- [Code.gs](Code.gs): complete Apps Script source.
- [Custom_Patch_Lab_Order_Workflow.txt](Custom_Patch_Lab_Order_Workflow.txt): identical plain-text copy for copying into Apps Script. Install only one copy.
- [LICENSE](LICENSE): project license.

This public repository uses placeholder return-address and notification settings. Configure those locally; never commit your Shippo API token or customer records.

## Workflow

| Tab | Purpose |
| --- | --- |
| Original form responses | Receives Google Form submissions. The script retains these raw records. |
| Order backup | Snapshot of a source tab when first registered during setup; does not update. |
| New Orders | Working queue. Choose a Box and create labels here. |
| Completed | Successfully purchased labels awaiting manual confirmation that packages shipped. |
| Shipped | Orders explicitly marked shipped, including tracking and shipping dates. |

Setup copies unlabeled orders into New Orders and previously labeled orders into Completed. It skips historical orders whose exact tracking number is already in Shipped. Original response rows are retained, and an archive without headings receives a header row. Setup is not a full duplicate/test-entry cleanup audit.

## Features

- Imports form submissions automatically after installing the form-submit trigger.
- Trims surrounding whitespace in customer shipping fields. Collapses repeated spaces, tabs, and line breaks in names and address lines. Preserves apartment punctuation and text ZIP codes, including leading zeros.
- Uses cleaned values for both address validation and label creation, including existing orders.
- Purchases USPS flat-rate labels after confirmation, using saved package dropdowns and PDF_4x6 output for thermal printers.
- Processes selected orders or up to 20 eligible pending orders per run; stops starting additional orders as execution time approaches the batch limit.
- Emails label PDFs individually or as separate PDF attachments in one business email.
- Stores label URLs, tracking numbers, transaction IDs, and label dates before emailing.
- Uses stable order IDs and a document lock to coordinate imports and script actions.
- Records purchase attempts to prevent an uncertain result from automatically buying another label. Successful stored transactions can be recovered without repurchasing.
- Moves selected Completed orders to Shipped and sends customer notices at that step. Imported legacy labels do not automatically receive duplicate notices.
- Provides a separate retry action for failed customer emails.

## Installation

1. Link a shipping-details Google Form to a Google Sheet. Expected headings include `Timestamp`, `Name`, `Phone Number`, `Email address`, `Street Address`, `Apt / Suite / Unit`, `City`, `State`, and `ZIP Code`.
2. Open **Extensions → Apps Script**. Replace the old shipping code with all of `Code.gs` or the `.txt` copy. Do not append it, and remove duplicate old shipping declarations from other script files. Preserve unrelated project code.
3. In **Project Settings → Script Properties**, set `SHIPPO_TOKEN` to your Shippo token. Retain an existing token when upgrading.
4. Set the `SENDER_*` and `NOTIFY_EMAIL` placeholders at the top of the script to your local configuration. Review the customer email wording and `EMAIL_CUSTOMERS` setting.
5. Save and reload the spreadsheet.
6. Select the original response tab that receives current submissions. Choose **Custom Patch Lab → Set up order workflow** and authorize the script if prompted. Setup creates a backup, registers that source tab, prepares workflow tabs, and installs the import trigger. It buys no postage and sends no customer notices.
7. If intentionally importing another historical response tab, select it and run setup there too. Cross-tab records without a common order ID are not comprehensively deduplicated; review them before purchases.

If the workflow is already installed, replacing the code does not require running setup again. Keep existing Script Properties and the `cplFormSubmitted` trigger. Keep the original form-response tab; it may be hidden but should not be deleted.

## Menu commands

| Command | Behavior |
| --- | --- |
| Make labels for selected orders | Purchases labels for selected eligible New Orders rows with a valid Box. |
| Make all pending labels | Purchases up to 20 eligible orders; selection does not limit it. Emails each PDF separately. |
| Make all pending labels (one email) | Same purchase batch with all fetched PDFs attached to one email. |
| Mark selected orders shipped | Moves selected Completed orders to Shipped and sends eligible customer notices. |
| Retry failed customer emails | Retries selected Shipped rows with FAILED or NO EMAIL status after their email address is supplied/corrected. |
| Recover selected labels (no new purchase) | Retrieves a previously attempted transaction for selected New Orders rows and moves successful labels to Completed. |
| Set up order workflow | Registers the selected original source and prepares the workflow. |
| Sync new form responses | Manually imports missing orders from registered sources; does not buy labels. |

You can select multiple order rows using row numbers, including separate selections. Open saved labels in Completed's **Label PDF** column to print or reprint without buying new postage.

## Recovery and limits

- An email/download failure does not undo a successful label purchase. Open the saved Label PDF rather than creating another label.
- An uncertain purchase blocks repurchase. Use recovery when a transaction ID exists. If no ID was saved, inspect Shippo before any manual reset of the corresponding `CPL_TX_<Order ID>` property. Never remove that guard until you have established whether postage was purchased.
- A customer notification left at SENDING after an interruption requires checking sent mail before a manual retry. FAILED notices can be retried from the menu.
- Legacy labels may not have PDF URLs because the old script did not retain them.
- Address-validation failures stop purchases. Whitespace cleanup does not invent apartment numbers or guarantee deliverability.
- Shipping uses USPS flat-rate templates with the existing 16 oz parcel setting. Other carrier preferences are not implemented. Review parcel settings against actual packages before use.
- Carrier-scan status updates, Google Address Validation integration, automatic postage purchases on submission, and a full one-time cleanup audit are not included.
- The transaction recovery journal remains in Script Properties. Long-running/high-volume deployments must account for Apps Script storage and execution quotas; this is not an unlimited order database.

## Verification

Syntax checks and local simulated workflow checks covered repeat imports, archive preservation, text ZIP/tracking values, multi-row moves, email failure handling, delayed customer notices, legacy notice suppression, purchase-attempt guards, recovery, and whitespace normalization. No live labels were purchased or customer emails sent during these checks. Live Apps Script, authorization, and Shippo behavior must be verified in the installed environment.

Updating this repository does not deploy the code to Google Apps Script automatically.

## Tech stack

Google Apps Script, Google Sheets, Google Forms, and the Shippo REST API.
