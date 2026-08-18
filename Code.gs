/**
 * Shipping Label Automation
 * -------------------------
 * Google Apps Script tool that turns Google Form order submissions into
 * printable, trackable USPS labels via the Shippo shipping API.
 *
 * SETUP (required before use):
 *   1. Get a Shippo API token (https://goshippo.com) and store it as a
 *      Script Property named SHIPPO_TOKEN
 *      (Project Settings -> Script Properties). Never hardcode it here.
 *   2. Replace the SENDER_* placeholders below with your own return address.
 *   3. Replace NOTIFY_EMAIL with the address that should receive labels.
 *   4. Run "Set Up Box Dropdown" once from the Custom Patch Lab menu.
 *
 * The form's questions become the sheet's column headers. This script
 * expects columns named: Name, Phone Number, Email address, Street Address,
 * Apt / Suite / Unit, City, State, ZIP Code. It also creates "Box" and
 * "Label Status" columns.
 */

// ============ CONFIG ============
// Replace these placeholders with your own sender (return) details.
const SENDER_NAME   = "Your Business Name";
const SENDER_STREET = "123 Example St";
const SENDER_CITY   = "Your City";
const SENDER_STATE  = "PA";
const SENDER_ZIP    = "00000";
const SENDER_PHONE  = "0000000000";
const SENDER_EMAIL  = "you@example.com";

// Address that receives the generated label PDFs.
const NOTIFY_EMAIL  = "you@example.com";

const BOX_OPTIONS = {
  'Small Flat Rate Box': 'USPS_SmallFlatRateBox',
  'Medium Flat Rate Box': 'USPS_MediumFlatRateBox',
  'Large Flat Rate Box': 'USPS_LargeFlatRateBox',
  'Flat Rate Envelope': 'USPS_FlatRateEnvelope',
  'Padded Flat Rate Envelope': 'USPS_FlatRatePaddedEnvelope'
};

function getSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  return ss.getSheetByName("Form Responses 1") || ss.getSheets()[0];
}

// ============ MENU ============
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Custom Patch Lab')
    .addItem('Make Label for Selected Row', 'makeLabelForSelectedRow')
    .addItem('Make All Pending Labels', 'makeAllPendingLabels')
    .addItem('Make All Pending (One Email)', 'makeAllPendingOneEmail')
    .addSeparator()
    .addItem('Archive Shipped Orders', 'archiveShippedOrders')
    .addItem('Set Up Box Dropdown', 'setupBoxColumn')
    .addItem('Inspect Rates (diagnostic)', 'inspectRates')
    .addToUi();
}

// ============ SETUP: creates the Box + Label Status columns ============
function setupBoxColumn() {
  const ui = SpreadsheetApp.getUi();
  const sheet = getSheet();
  const lastCol = sheet.getLastColumn();
  const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0]
    .map(h => h.toString().trim());

  let boxCol = headers.indexOf("Box") + 1;
  let statusCol = headers.indexOf("Label Status") + 1;

  if (boxCol === 0) {
    boxCol = sheet.getLastColumn() + 1;
    sheet.getRange(1, boxCol).setValue("Box");
  }
  if (statusCol === 0) {
    statusCol = sheet.getLastColumn() + 1;
    sheet.getRange(1, statusCol).setValue("Label Status");
  }

  const numRows = Math.max(sheet.getMaxRows() - 1, 1);
  const rule = SpreadsheetApp.newDataValidation()
    .requireValueInList(Object.keys(BOX_OPTIONS), true)
    .setAllowInvalid(false)
    .build();
  sheet.getRange(2, boxCol, numRows, 1).setDataValidation(rule);

  ui.alert('Setup complete!\n\nA "Box" column (with a dropdown) and a "Label Status" column are ready. Pick a box for each order, then use "Make All Pending Labels".');
}

// ============ RATE SELECTION (shared) ============
// Picks the correct flat rate from Shippo's returned rates. Flat rate
// templates return Priority rates; the flat rate price is the cheapest
// Priority rate for the specified template.
function pickFlatRate(shipment) {
  if (!shipment.rates || shipment.rates.length === 0) return null;
  const priority = shipment.rates.filter(r =>
    r.servicelevel && r.servicelevel.token === "usps_priority"
  );
  const pool = priority.length > 0 ? priority : shipment.rates;
  pool.sort((a, b) => parseFloat(a.amount) - parseFloat(b.amount));
  return pool[0];
}

// ============ CORE: make a label from a row ============
function makeLabelFromRow(rowNumber, flatRateBox) {
  const token = PropertiesService.getScriptProperties().getProperty('SHIPPO_TOKEN');
  const sheet = getSheet();
  const lastCol = sheet.getLastColumn();
  const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
  const rowValues = sheet.getRange(rowNumber, 1, 1, lastCol).getValues()[0];

  const row = {};
  headers.forEach((h, i) => { row[h.toString().trim()] = rowValues[i]; });

  const toAddress = {
    name: row["Name"],
    street1: row["Street Address"],
    street2: row["Apt / Suite / Unit"] || "",
    city: row["City"],
    state: row["State"],
    zip: (row["ZIP Code"] || "").toString().trim(),
    country: "US",
    phone: (row["Phone Number"] || "").toString(),
    email: row["Email address"] || ""
  };

  const payload = {
    address_from: {
      name: SENDER_NAME,
      street1: SENDER_STREET,
      city: SENDER_CITY,
      state: SENDER_STATE,
      zip: SENDER_ZIP,
      country: "US",
      phone: SENDER_PHONE,
      email: SENDER_EMAIL
    },
    address_to: toAddress,
    parcels: [{
      template: flatRateBox,
      weight: "16",
      mass_unit: "oz",
      length: "1", width: "1", height: "1", distance_unit: "in"
    }],
    async: false
  };

  const shipRes = UrlFetchApp.fetch("https://api.goshippo.com/shipments/", {
    method: "post",
    contentType: "application/json",
    headers: { "Authorization": "ShippoToken " + token },
    payload: JSON.stringify(payload),
    muteHttpExceptions: true
  });

  const shipment = JSON.parse(shipRes.getContentText());
  const rate = pickFlatRate(shipment);

  if (!rate) {
    const msg = (shipment.messages && shipment.messages.length)
      ? JSON.stringify(shipment.messages) : "no rates returned";
    return { status: "ERROR", error: msg, name: toAddress.name };
  }

  Logger.log("Selected rate: " + rate.servicelevel.token + " $" + rate.amount);

  const txRes = UrlFetchApp.fetch("https://api.goshippo.com/transactions/", {
    method: "post",
    contentType: "application/json",
    headers: { "Authorization": "ShippoToken " + token },
    payload: JSON.stringify({
      rate: rate.object_id,
      label_file_type: "PDF",
      async: false
    }),
    muteHttpExceptions: true
  });

  const tx = JSON.parse(txRes.getContentText());
  tx.name = toAddress.name;

  if (tx.status === "SUCCESS") {
    emailLabel(tx, toAddress.name, flatRateBox);
  }
  return tx;
}

// ============ EMAIL ============
function emailLabel(tx, recipientName, flatRateBox) {
  if (!tx || !tx.label_url) return;
  const pdfBlob = UrlFetchApp.fetch(tx.label_url).getBlob()
    .setName("Label_" + recipientName.replace(/[^a-zA-Z0-9]/g, "_") + ".pdf");

  const subject = "Shipping Label - " + recipientName + " (" + tx.tracking_number + ")";
  const body =
    "Shipping label ready.\n\n" +
    "Recipient: " + recipientName + "\n" +
    "Box: " + flatRateBox.replace("USPS_", "").replace(/([A-Z])/g, " $1").trim() + "\n" +
    "Tracking Number: " + tx.tracking_number + "\n\n" +
    "The label PDF is attached. Print and affix to the package.";

  MailApp.sendEmail({
    to: NOTIFY_EMAIL,
    subject: subject,
    body: body,
    attachments: [pdfBlob]
  });
}

// ============ SINGLE ROW (menu) ============
function makeLabelForSelectedRow() {
  const ui = SpreadsheetApp.getUi();
  const sheet = getSheet();
  const selectedRow = sheet.getActiveRange().getRow();
  if (selectedRow === 1) { ui.alert('Please select an order row, not the header.'); return; }

  const lastCol = sheet.getLastColumn();
  const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0].map(h => h.toString().trim());
  const rowValues = sheet.getRange(selectedRow, 1, 1, lastCol).getValues()[0];
  const row = {};
  headers.forEach((h, i) => { row[h] = rowValues[i]; });

  if (!row["Name"] || !row["Street Address"]) {
    ui.alert('This row has no address data. Did you select the right row?'); return;
  }

  const boxCol = headers.indexOf("Box") + 1;
  const statusCol = headers.indexOf("Label Status") + 1;

  if (statusCol > 0) {
    const s = sheet.getRange(selectedRow, statusCol).getValue();
    if (s && s.toString().indexOf("LABEL MADE") === 0) {
      const go = ui.alert('Already Labeled',
        row["Name"] + ' already has a label:\n' + s + '\n\nMake another anyway?',
        ui.ButtonSet.YES_NO);
      if (go !== ui.Button.YES) return;
    }
  }

  let boxName = boxCol > 0 ? sheet.getRange(selectedRow, boxCol).getValue() : "";
  let boxTemplate = BOX_OPTIONS[boxName];
  if (!boxTemplate) {
    ui.alert('No valid box set for this row. Pick a box in the "Box" column first (run "Set Up Box Dropdown" if you don\'t have one).');
    return;
  }

  const confirm = ui.alert('Confirm',
    'Make a label for:\n\n' + row["Name"] + '\n' + row["City"] + ', ' + row["State"] +
    '\nBox: ' + boxName + '\n(Row ' + selectedRow + ')\n\nCorrect?',
    ui.ButtonSet.YES_NO);
  if (confirm !== ui.Button.YES) return;

  const tx = makeLabelFromRow(selectedRow, boxTemplate);
  if (tx && tx.status === 'SUCCESS') {
    stampRow(sheet, selectedRow, statusCol, tx.tracking_number);
    ui.alert('Label created and emailed!\n\nTracking: ' + tx.tracking_number);
  } else {
    ui.alert('Failed: ' + (tx ? tx.error : 'unknown error') + '\n\nCheck the address and try again.');
  }
}

// ============ BATCH: all pending (separate emails) ============
function makeAllPendingLabels() {
  const ui = SpreadsheetApp.getUi();
  const sheet = getSheet();
  const lastCol = sheet.getLastColumn();
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) { ui.alert('No orders found.'); return; }

  const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0].map(h => h.toString().trim());
  const boxCol = headers.indexOf("Box") + 1;
  const statusCol = headers.indexOf("Label Status") + 1;

  if (boxCol === 0 || statusCol === 0) {
    ui.alert('Missing "Box" or "Label Status" column. Run "Set Up Box Dropdown" first.');
    return;
  }

  const data = sheet.getRange(2, 1, lastRow - 1, lastCol).getValues();

  const pending = [];
  data.forEach((vals, i) => {
    const rowNum = i + 2;
    const row = {};
    headers.forEach((h, j) => { row[h] = vals[j]; });
    const hasAddress = row["Name"] && row["Street Address"];
    const hasBox = BOX_OPTIONS[row["Box"]];
    const alreadyDone = row["Label Status"] &&
      row["Label Status"].toString().indexOf("LABEL MADE") === 0;
    if (hasAddress && hasBox && !alreadyDone) {
      pending.push({ rowNum: rowNum, name: row["Name"], boxTemplate: BOX_OPTIONS[row["Box"]] });
    }
  });

  if (pending.length === 0) {
    ui.alert('No pending orders.\n\n(An order is pending if it has an address, a Box selected, and no label yet.)');
    return;
  }

  const go = ui.alert('Make ' + pending.length + ' Labels?',
    'Found ' + pending.length + ' pending order(s) ready to label.\n\nProceed?',
    ui.ButtonSet.YES_NO);
  if (go !== ui.Button.YES) return;

  let ok = 0;
  const failures = [];
  pending.forEach(p => {
    try {
      const tx = makeLabelFromRow(p.rowNum, p.boxTemplate);
      if (tx && tx.status === 'SUCCESS') {
        stampRow(sheet, p.rowNum, statusCol, tx.tracking_number);
        ok++;
      } else {
        failures.push(p.name + ' (row ' + p.rowNum + '): ' + (tx ? tx.error : 'unknown'));
      }
    } catch (err) {
      failures.push(p.name + ' (row ' + p.rowNum + '): ' + err.message);
    }
    Utilities.sleep(500);
  });

  let report = ok + ' label(s) created and emailed.';
  if (failures.length > 0) {
    report += '\n\n' + failures.length + ' failed:\n- ' + failures.join('\n- ');
  }
  ui.alert('Batch Complete', report, ui.ButtonSet.OK);
}

// ============ BATCH: all pending, ONE email with all labels attached ============
function makeAllPendingOneEmail() {
  const ui = SpreadsheetApp.getUi();
  const sheet = getSheet();
  const lastCol = sheet.getLastColumn();
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) { ui.alert('No orders found.'); return; }

  const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0].map(h => h.toString().trim());
  const boxCol = headers.indexOf("Box") + 1;
  const statusCol = headers.indexOf("Label Status") + 1;

  if (boxCol === 0 || statusCol === 0) {
    ui.alert('Missing "Box" or "Label Status" column. Run "Set Up Box Dropdown" first.');
    return;
  }

  const data = sheet.getRange(2, 1, lastRow - 1, lastCol).getValues();
  const pending = [];
  data.forEach((vals, i) => {
    const rowNum = i + 2;
    const row = {};
    headers.forEach((h, j) => { row[h] = vals[j]; });
    const hasAddress = row["Name"] && row["Street Address"];
    const hasBox = BOX_OPTIONS[row["Box"]];
    const alreadyDone = row["Label Status"] &&
      row["Label Status"].toString().indexOf("LABEL MADE") === 0;
    if (hasAddress && hasBox && !alreadyDone) {
      pending.push({ rowNum: rowNum, name: row["Name"], boxTemplate: BOX_OPTIONS[row["Box"]] });
    }
  });

  if (pending.length === 0) {
    ui.alert('No pending orders.');
    return;
  }

  const go = ui.alert('Make ' + pending.length + ' Labels (one email)?',
    'Found ' + pending.length + ' pending order(s).\n\nAll labels will be attached to ONE email. Proceed?',
    ui.ButtonSet.YES_NO);
  if (go !== ui.Button.YES) return;

  const labelBlobs = [];
  const summaryLines = [];
  let ok = 0;
  const failures = [];

  pending.forEach(p => {
    try {
      const tx = makeLabelNoEmail(p.rowNum, p.boxTemplate);
      if (tx && tx.status === 'SUCCESS') {
        const blob = UrlFetchApp.fetch(tx.label_url).getBlob()
          .setName("Label_" + p.name.replace(/[^a-zA-Z0-9]/g, "_") + "_" + tx.tracking_number + ".pdf");
        labelBlobs.push(blob);
        stampRow(sheet, p.rowNum, statusCol, tx.tracking_number);
        summaryLines.push(p.name + " - " + tx.tracking_number);
        ok++;
      } else {
        failures.push(p.name + ' (row ' + p.rowNum + '): ' + (tx ? tx.error : 'unknown'));
      }
    } catch (err) {
      failures.push(p.name + ' (row ' + p.rowNum + '): ' + err.message);
    }
    Utilities.sleep(500);
  });

  if (labelBlobs.length > 0) {
    const subject = "Shipping Labels Batch - " + ok + " labels - " +
      Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "MM/dd/yyyy");
    const body = ok + " shipping labels attached (one PDF each).\n\n" +
      summaryLines.join("\n") +
      (failures.length ? "\n\nFAILED:\n" + failures.join("\n") : "");
    MailApp.sendEmail({
      to: NOTIFY_EMAIL,
      subject: subject,
      body: body,
      attachments: labelBlobs
    });
  }

  let report = ok + ' label(s) created and sent in one email.';
  if (failures.length > 0) {
    report += '\n\n' + failures.length + ' failed:\n- ' + failures.join('\n- ');
  }
  ui.alert('Batch Complete', report, ui.ButtonSet.OK);
}

// Makes a label but does NOT email it individually (used by the one-email batch)
function makeLabelNoEmail(rowNumber, flatRateBox) {
  const token = PropertiesService.getScriptProperties().getProperty('SHIPPO_TOKEN');
  const sheet = getSheet();
  const lastCol = sheet.getLastColumn();
  const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
  const rowValues = sheet.getRange(rowNumber, 1, 1, lastCol).getValues()[0];
  const row = {};
  headers.forEach((h, i) => { row[h.toString().trim()] = rowValues[i]; });

  const toAddress = {
    name: row["Name"], street1: row["Street Address"],
    street2: row["Apt / Suite / Unit"] || "", city: row["City"],
    state: row["State"], zip: (row["ZIP Code"] || "").toString().trim(),
    country: "US", phone: (row["Phone Number"] || "").toString(),
    email: row["Email address"] || ""
  };

  const payload = {
    address_from: {
      name: SENDER_NAME, street1: SENDER_STREET, city: SENDER_CITY,
      state: SENDER_STATE, zip: SENDER_ZIP, country: "US", phone: SENDER_PHONE,
      email: SENDER_EMAIL
    },
    address_to: toAddress,
    parcels: [{
      template: flatRateBox, weight: "16", mass_unit: "oz",
      length: "1", width: "1", height: "1", distance_unit: "in"
    }],
    async: false
  };

  const shipRes = UrlFetchApp.fetch("https://api.goshippo.com/shipments/", {
    method: "post", contentType: "application/json",
    headers: { "Authorization": "ShippoToken " + token },
    payload: JSON.stringify(payload), muteHttpExceptions: true
  });
  const shipment = JSON.parse(shipRes.getContentText());
  const rate = pickFlatRate(shipment);
  if (!rate) {
    const msg = (shipment.messages && shipment.messages.length) ? JSON.stringify(shipment.messages) : "no rates";
    return { status: "ERROR", error: msg, name: toAddress.name };
  }
  const txRes = UrlFetchApp.fetch("https://api.goshippo.com/transactions/", {
    method: "post", contentType: "application/json",
    headers: { "Authorization": "ShippoToken " + token },
    payload: JSON.stringify({ rate: rate.object_id, label_file_type: "PDF", async: false }),
    muteHttpExceptions: true
  });
  const tx = JSON.parse(txRes.getContentText());
  tx.name = toAddress.name;
  return tx;
}

// ============ HELPER: stamp a row as done ============
function stampRow(sheet, rowNum, statusCol, tracking) {
  if (statusCol === 0) {
    statusCol = sheet.getLastColumn() + 1;
    sheet.getRange(1, statusCol).setValue("Label Status");
  }
  const stamp = "LABEL MADE - " + tracking + " - " +
    Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "MM/dd/yyyy");
  sheet.getRange(rowNum, statusCol).setValue(stamp);
}

// ============ ARCHIVE: move completed to "Shipped" tab ============
function archiveShippedOrders() {
  const ui = SpreadsheetApp.getUi();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = getSheet();
  const lastCol = sheet.getLastColumn();
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) { ui.alert('No orders to archive.'); return; }

  const headerNames = sheet.getRange(1, 1, 1, lastCol).getValues()[0].map(h => h.toString().trim());
  const statusCol = headerNames.indexOf("Label Status") + 1;
  if (statusCol === 0) { ui.alert('No "Label Status" column found.'); return; }

  const data = sheet.getRange(2, 1, lastRow - 1, lastCol).getValues();

  const shippedRows = [];
  const completedRowNums = [];
  data.forEach((vals, i) => {
    const row = {};
    headerNames.forEach((h, j) => { row[h] = vals[j]; });
    const status = row["Label Status"] ? row["Label Status"].toString() : "";
    if (status.indexOf("LABEL MADE") === 0) {
      const parts = status.split(" - ");
      const tracking = parts[1] || "";
      const shipDate = parts[2] || "";
      const fullAddress = [row["Street Address"], row["Apt / Suite / Unit"],
        row["City"] + ", " + row["State"] + " " + row["ZIP Code"]]
        .filter(x => x && x.toString().trim()).join(", ");
      const trackingLink = tracking
        ? "https://tools.usps.com/go/TrackConfirmAction?tLabels=" + tracking : "";

      shippedRows.push([
        row["Name"] || "",
        fullAddress,
        row["Box"] || "",
        tracking,
        shipDate,
        trackingLink
      ]);
      completedRowNums.push(i + 2);
    }
  });

  if (shippedRows.length === 0) {
    ui.alert('No completed orders to archive.\n\n(Nothing has a "LABEL MADE" status yet.)');
    return;
  }

  const confirm = ui.alert('Archive ' + shippedRows.length + ' shipped order(s)?',
    shippedRows.length + ' completed order(s) will move to the "Shipped" tab. Pending orders stay here.\n\nProceed?',
    ui.ButtonSet.YES_NO);
  if (confirm !== ui.Button.YES) return;

  let archive = ss.getSheetByName("Shipped");
  if (!archive) {
    archive = ss.insertSheet("Shipped");
    archive.getRange(1, 1, 1, 6).setValues([[
      "Name", "Address", "Box", "Tracking Number", "Ship Date", "Tracking Link"
    ]]);
    archive.getRange(1, 1, 1, 6).setFontWeight("bold");
    archive.setFrozenRows(1);
  }

  const archiveLastRow = archive.getLastRow();
  archive.getRange(archiveLastRow + 1, 1, shippedRows.length, 6).setValues(shippedRows);

  completedRowNums.sort((a, b) => b - a).forEach(rowNum => sheet.deleteRow(rowNum));

  ui.alert('Archived ' + shippedRows.length + ' order(s) to the "Shipped" tab.\n\nThis sheet now shows only pending orders.');
}

// ============ DIAGNOSTIC: show all rates for a box without buying ============
function inspectRates() {
  const token = PropertiesService.getScriptProperties().getProperty('SHIPPO_TOKEN');
  const flatRateBox = "USPS_FlatRatePaddedEnvelope"; // change to test other boxes

  const payload = {
    address_from: {
      name: SENDER_NAME, street1: SENDER_STREET, city: SENDER_CITY,
      state: SENDER_STATE, zip: SENDER_ZIP, country: "US", phone: SENDER_PHONE,
      email: SENDER_EMAIL
    },
    address_to: {
      name: "Test Recipient", street1: "1600 Amphitheatre Pkwy",
      city: "Mountain View", state: "CA", zip: "94043", country: "US"
    },
    parcels: [{
      template: flatRateBox, weight: "16", mass_unit: "oz",
      length: "1", width: "1", height: "1", distance_unit: "in"
    }],
    async: false
  };

  const res = UrlFetchApp.fetch("https://api.goshippo.com/shipments/", {
    method: "post", contentType: "application/json",
    headers: { "Authorization": "ShippoToken " + token },
    payload: JSON.stringify(payload), muteHttpExceptions: true
  });
  const shipment = JSON.parse(res.getContentText());

  Logger.log("=== ALL RATES for " + flatRateBox + " ===");
  (shipment.rates || []).forEach(r => {
    Logger.log(r.servicelevel.token + " | " + r.servicelevel.name +
      " | $" + r.amount + " | provider: " + r.provider);
  });
  if (shipment.messages && shipment.messages.length) {
    Logger.log("Messages: " + JSON.stringify(shipment.messages));
  }
}
