# Shipping Label Automation

A Google Apps Script tool that turns customer order submissions into printable,
trackable USPS shipping labels with one click, replacing manual label creation
for a small e-commerce business.

Built for **Custom Patch Lab**, a custom patch manufacturer, to eliminate the
per-order copy-and-paste of shipping through USPS Click-N-Ship. Designed to
expand to multi-carrier (UPS, FedEx) support.

---

## The Problem

Orders were fulfilled by hand: for every package, the shipping address was
re-typed into USPS Click-N-Ship one order at a time. As volume grew this became
slow, repetitive, and error-prone, a manual bottleneck with no record-keeping
beyond the raw form responses.

## The Solution

A tool that lives inside a Google Sheet and integrates two systems:

1. A **Google Form** collects each customer's shipping details, which land as
   rows in a linked **Google Sheet**.
2. The script reads an order row, calls the **Shippo shipping API** to generate
   a USPS flat-rate label, and emails the printable PDF (with tracking) back to
   the business, all triggered from a custom menu in the spreadsheet.

The entire USPS Click-N-Ship form is replaced by picking a box from a dropdown
and clicking a menu item.

## Features

- **One-click label generation** from a selected order row, with a recipient
  confirmation step to prevent shipping to the wrong address.
- **Batch processing** of all pending orders, with two modes: individual emails
  or a single email containing every label.
- **Resilient error handling**, one bad address in a batch is skipped and
  reported without stopping the rest of the run; only successful orders are
  marked complete, so failures stay pending for a retry.
- **Duplicate-label protection**, orders already labeled are flagged before a
  second label can be created.
- **Order status tracking**, each completed order is stamped with its tracking
  number and ship date.
- **Automatic archiving**, shipped orders move to a separate "Shipped" tab with
  tracking numbers and clickable USPS tracking links, keeping the working sheet
  focused on orders that still need labels.
- **Secure credential handling**, the API token is stored in Script Properties
  and is never committed to source.
- **Rate inspection utility** for verifying live carrier pricing before
  purchasing a label.

## How It Works

```
Customer submits Google Form
          |
          v
   Row added to Google Sheet
          |
   (pick a box from dropdown)
          |
          v
  Apps Script builds shipment  ->  Shippo API  ->  USPS
          |
          v
   Label PDF + tracking number
          |
          v
   Emailed to the business + row stamped "LABEL MADE"
          |
          v
   "Archive Shipped Orders" -> moves to Shipped tab
```

## Tech Stack

- **Google Apps Script** (JavaScript) — application logic, custom spreadsheet
  menu, triggers
- **Shippo Shipping API** — token-authenticated REST; label generation,
  rate selection, tracking
- **Google Sheets** — data layer for orders and the shipped-order archive
- **Google Forms** — customer order intake

## Setup

1. Create a Google Form for shipping details and link it to a Google Sheet.
   Expected columns: `Name`, `Phone Number`, `Email address`, `Street Address`,
   `Apt / Suite / Unit`, `City`, `State`, `ZIP Code`.
2. In the Sheet, open **Extensions -> Apps Script** and paste `Code.gs`.
3. Get a Shippo API token and store it as a Script Property named
   `SHIPPO_TOKEN` (Project Settings -> Script Properties). Do not hardcode it.
4. Replace the `SENDER_*` and `NOTIFY_EMAIL` placeholders at the top of
   `Code.gs` with your own return address and notification email.
5. Reload the Sheet, then run **Custom Patch Lab -> Set Up Box Dropdown** once.

## Usage

1. Orders arrive from the form as new rows.
2. Pick a flat-rate box for each order from the **Box** dropdown.
3. Run **Make Label for Selected Row** (single) or **Make All Pending
   (One Email)** (batch).
4. The label PDF is emailed for printing; the row is stamped with tracking.
5. After shipping, run **Archive Shipped Orders** to move completed orders to
   the "Shipped" tab.

## Roadmap

- Multi-carrier support (UPS, FedEx) with weight/dimension-based rating for
  non-flat-rate services.
- Optional auto-generation on form submit for uniform order types.
- Consolidated label printing (single merged PDF per batch).

## What I Learned

- Integrating a third-party REST API with token authentication end to end.
- Designing around external API failure modes (missing rates, invalid
  addresses) so a single failure doesn't break a batch.
- Secure credential management, keeping secrets out of source control.
- Turning a real, recurring business problem into a maintainable automated
  workflow with a usable interface for non-technical operation.

## Note

This repository contains a sanitized version of the tool. Sender address,
phone, email, and API credentials are placeholders and must be supplied by the
user. No live credentials are included.
