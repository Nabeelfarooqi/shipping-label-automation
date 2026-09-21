/* CUSTOM PATCH LAB — replace the old shipping script with this entire file.
INSTALL
1. Extensions > Apps Script: replace the old code, do not append this below it.
   Remove duplicate old shipping functions/constants from other .gs files.
   Keep the existing SHIPPO_TOKEN script property. Configure the SENDER_*
   and NOTIFY_EMAIL placeholders locally before buying labels.
2. Save, reload the spreadsheet, select the ORIGINAL form response tab containing
   current orders, then Custom Patch Lab > Set up order workflow.
3. Setup preserves the form source, imports its orders, creates New Orders and
   Completed, and uses the existing Shipped tab. It installs a form-submit trigger.
   Run setup on another response tab only if you intentionally want to import it.
4. New Orders: pick Box, select rows, then Make labels for selected orders.
   Successful labels move to Completed. PDFs remain accessible in Label PDF.
5. Completed: select rows, then Mark selected orders shipped. They move to Shipped.
   Customer shipping email is sent at this step. No labels are bought during setup.

Existing shipped records are matched by exact tracking number. Existing labeled
orders not in Shipped are placed in Completed for your review. Their Label PDF may
be blank because the old script did not save URLs. Raw form responses stay intact.
SHIPPO SAFETY: uncertain purchase results block repurchase; use Recover selected
labels to retrieve a known transaction. If no transaction ID was returned, check
Shippo before clearing the CPL_TX_<Order ID> property manually. Never clear it
until you have confirmed no purchase occurred. A failed customer email can be
retried from Shipped. SENDING means delivery was interrupted/uncertain; inspect
sent mail first. Historical customer-email status is unknown, so imported labeled
orders are not emailed again automatically.

No live labels or emails were created while preparing/testing this script.
*/
// ============ CONFIG ============
// Public repository configuration: replace locally before use.
const SENDER_NAME = "Your Business Name";
const SENDER_STREET = "123 Example St";
const SENDER_CITY = "Your City";
const SENDER_STATE = "PA";
const SENDER_ZIP = "00000";
const SENDER_PHONE = "0000000000";
const SENDER_EMAIL = "you@example.com";
const NOTIFY_EMAIL = "you@example.com";


const BOX_OPTIONS = {
  'Small Flat Rate Box': 'USPS_SmallFlatRateBox',
  'Medium Flat Rate Box': 'USPS_MediumFlatRateBox1',
  'Large Flat Rate Box': 'USPS_LargeFlatRateBox',
  'Flat Rate Envelope': 'USPS_FlatRateEnvelope',
  'Padded Flat Rate Envelope': 'USPS_FlatRatePaddedEnvelope'
};

// Label format returned by Shippo. "PDF_4x6" is sized for a 4x6 thermal
// label printer (like the Munbyn). Use "PDF" for a standard 8.5x11 sheet.
const LABEL_FORMAT = "PDF_4x6";

// Set to true ONLY when live and ready to email real customers.
const EMAIL_CUSTOMERS = true;


const CPL_FLOW = {
  incoming: 'New Orders', completed: 'Completed', shipped: 'Shipped',
  sourceKey: 'CPL_SOURCE_SHEET_IDS',
  fields: ['Name', 'Box', 'Label Status', 'Street Address', 'Apt / Suite / Unit',
    'City', 'State', 'ZIP Code', 'Email address', 'Phone Number', 'Timestamp',
    'Preferred Shipping Carrier', 'Tracking Number', 'Label PDF', 'Tracking Link',
    'Label Created', 'Ship Date', 'Customer Email Status', 'Order ID', 'Shippo Transaction ID'],
  shippedFields: ['Name', 'Address', 'Box', 'Tracking Number', 'Ship Date', 'Tracking Link']
};
function getSheet() {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CPL_FLOW.incoming);
  if (!sh) throw new Error('Run Set up order workflow first.');
  return sh;
}
function onOpen() {
  SpreadsheetApp.getUi().createMenu('Custom Patch Lab')
    .addItem('Make labels for selected orders', 'makeLabelForSelectedRow')
    .addItem('Make all pending labels', 'makeAllPendingLabels')
    .addItem('Make all pending labels (one email)', 'makeAllPendingOneEmail')
    .addSeparator()
    .addItem('Mark selected orders shipped', 'markSelectedShipped')
    .addItem('Retry failed customer emails', 'retryCustomerEmails')
    .addItem('Recover selected labels (no new purchase)', 'recoverSelectedLabels')
    .addSeparator()
    .addItem('Set up order workflow', 'setupOrderWorkflow')
    .addItem('Sync new form responses', 'syncFormResponses')
    .addToUi();
}
function cplLock_(work) {
  const lock = LockService.getDocumentLock();
  lock.waitLock(30000);
  try { return work(); } finally { lock.releaseLock(); }
}
function cplHeaders_(sh) {
  return sh.getLastColumn() ? sh.getRange(1, 1, 1, sh.getLastColumn()).getDisplayValues()[0].map(String).map(x => x.trim()) : [];
}
function cplEnsure_(sh, fields) {
  const hs = cplHeaders_(sh);
  fields.forEach(h => { if (h && !hs.includes(h)) hs.push(h); });
  if (sh.getMaxColumns() < hs.length) sh.insertColumnsAfter(sh.getMaxColumns(), hs.length - sh.getMaxColumns());
  sh.getRange(1, 1, 1, hs.length).setValues([hs]);
  return hs;
}
// Normalize customer shipping fields without changing punctuation or identifiers.
// Raw response cells remain intact; imported orders and label requests are cleaned.
function cplCleanField_(header, value) {
  if (typeof value !== 'string') return value;
  const addressFields = ['Name', 'Street Address', 'Apt / Suite / Unit', 'City', 'State', 'Address'];
  if (addressFields.includes(header)) return value.replace(/\s+/g, ' ').trim();
  if (['ZIP Code', 'Phone Number', 'Email address', 'Email', 'Box', 'Preferred Shipping Carrier'].includes(header)) {
    return value.trim();
  }
  return value;
}
function cplRows_(sh) {
  if (sh.getLastRow() < 2) return [];
  const hs = cplHeaders_(sh);
  const values = sh.getRange(2, 1, sh.getLastRow()-1, hs.length).getValues();
  const display = sh.getRange(2, 1, values.length, hs.length).getDisplayValues();
  return values.map((vals, i) => {
    const o = {_row: i+2};
    hs.forEach((h,j) => {
      if (h) o[h] = cplCleanField_(h, ['Tracking Number','ZIP Code','Phone Number'].includes(h) ? display[i][j] : vals[j]);
    });
    return o;
  });
}
function cplSafe_(v) { return typeof v === 'string' && v.startsWith('=') ? "'" + v : v; }
function cplWrite_(sh, row, obj) {
  const hs = cplHeaders_(sh);
  if (row > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), row - sh.getMaxRows());
  ['Tracking Number','ZIP Code','Phone Number','Order ID'].forEach(h => {
    if (hs.includes(h)) sh.getRange(row, hs.indexOf(h)+1).setNumberFormat('@');
  });
  sh.getRange(row, 1, 1, hs.length).setValues([hs.map(h => cplSafe_(obj[h] == null ? '' : obj[h]))]);
}
function cplFind_(sh, id) { return cplRows_(sh).find(o => o['Order ID'] === id); }
function cplAppend_(sh, obj) {
  cplEnsure_(sh, Object.keys(obj).filter(k => k !== '_row'));
  const old = obj['Order ID'] && cplFind_(sh, obj['Order ID']);
  if (old) return old;
  cplWrite_(sh, sh.getLastRow()+1, obj);
  SpreadsheetApp.flush();
  if (obj['Order ID'] && !cplFind_(sh, obj['Order ID'])) throw new Error('Copy could not be verified. Original retained.');
  return obj;
}
function cplMove_(source, target, obj) {
  cplAppend_(target, obj); // Write and verify before deleting the source.
  const current = cplFind_(source, obj['Order ID']);
  if (current) source.deleteRow(current._row);
}
function cplStyle_(sh, color) {
  const hs = cplHeaders_(sh);
  sh.setFrozenRows(1);
  sh.setTabColor(color);
  sh.getRange(1,1,1,hs.length).setBackground(color).setFontColor('#ffffff').setFontWeight('bold').setWrap(true);
  sh.setRowHeight(1,40);
  sh.setColumnWidths(1,hs.length,150);
  ['Name','Street Address','Address','Email address','Label Status'].forEach(h => {
    if (hs.includes(h)) sh.setColumnWidth(hs.indexOf(h)+1,240);
  });
  if (!sh.getFilter()) sh.getRange(1,1,sh.getMaxRows(),hs.length).createFilter();
  const box = hs.indexOf('Box')+1;
  if (box && sh.getMaxRows()>1) sh.getRange(2,box,sh.getMaxRows()-1,1).setDataValidation(
    SpreadsheetApp.newDataValidation().requireValueInList(Object.keys(BOX_OPTIONS),true).setAllowInvalid(false).build());
  ['Order ID','Shippo Transaction ID'].forEach(h => { if (hs.includes(h)) sh.hideColumns(hs.indexOf(h)+1); });
}
function setupOrderWorkflow() {
  const ss = SpreadsheetApp.getActiveSpreadsheet(), source = ss.getActiveSheet();
  const hs = cplHeaders_(source);
  if ([CPL_FLOW.incoming,CPL_FLOW.completed,CPL_FLOW.shipped].includes(source.getName()) ||
      !['Name','Street Address','Timestamp'].every(h => hs.includes(h))) {
    SpreadsheetApp.getUi().alert('Select the original form response tab with your current orders, then run setup.'); return;
  }
  cplLock_(() => {
    const props = PropertiesService.getScriptProperties();
    const ids = JSON.parse(props.getProperty(CPL_FLOW.sourceKey) || '[]');
    // One preserved snapshot per source, before modifying headers.
    if (!ids.includes(source.getSheetId())) {
      source.copyTo(ss).setName('Order backup ' + source.getSheetId() + ' ' + Date.now());
    }
    const incoming = ss.getSheetByName(CPL_FLOW.incoming) || ss.insertSheet(CPL_FLOW.incoming);
    const completed = ss.getSheetByName(CPL_FLOW.completed) || ss.insertSheet(CPL_FLOW.completed);
    const shipped = ss.getSheetByName(CPL_FLOW.shipped) || ss.insertSheet(CPL_FLOW.shipped);
    // The supplied archive screenshot has customer data in row 1, not headings.
    if (shipped.getLastRow() && cplHeaders_(shipped)[0] !== 'Name') {
      shipped.insertRowBefore(1);
      shipped.getRange(1,1,1,6).setValues([CPL_FLOW.shippedFields]);
    }
    cplEnsure_(incoming,CPL_FLOW.fields);
    cplEnsure_(completed,CPL_FLOW.fields);
    cplEnsure_(shipped,CPL_FLOW.shippedFields.concat(CPL_FLOW.fields));
    cplEnsure_(source,['Order ID']);
    if (!ids.includes(source.getSheetId())) ids.push(source.getSheetId());
    props.setProperty(CPL_FLOW.sourceKey,JSON.stringify(ids));
    cplSync_();
    cplStyle_(incoming,'#215caa'); cplStyle_(completed,'#9a6500'); cplStyle_(shipped,'#257044');
    [incoming,completed,shipped].forEach((sh,i) => { ss.setActiveSheet(sh); ss.moveActiveSheet(i+1); });
    ss.setActiveSheet(incoming);
    if (!ScriptApp.getProjectTriggers().some(t => t.getHandlerFunction()==='cplFormSubmitted')) {
      ScriptApp.newTrigger('cplFormSubmitted').forSpreadsheet(ss).onFormSubmit().create();
    }
  });
  SpreadsheetApp.getUi().alert('Ready. New orders appear in New Orders. Make a label to move an order to Completed. Select rows there and choose Mark selected orders shipped. Original responses and a backup are retained.');
}
function cplSync_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const incoming = getSheet(), completed = ss.getSheetByName(CPL_FLOW.completed), shipped = ss.getSheetByName(CPL_FLOW.shipped);
  const known = new Set([incoming,completed,shipped].flatMap(s => cplRows_(s).map(o => o['Order ID']).filter(Boolean)));
  const shippedTracking = new Set(cplRows_(shipped).map(o => String(o['Tracking Number']||'').trim()).filter(Boolean));
  const ids = JSON.parse(PropertiesService.getScriptProperties().getProperty(CPL_FLOW.sourceKey)||'[]');
  ids.forEach(id => {
    const source = ss.getSheets().find(s => s.getSheetId()===id);
    if (!source) return;
    const idCol = cplHeaders_(source).indexOf('Order ID')+1;
    cplRows_(source).forEach(o => {
      if (!o.Name || !o['Street Address']) return;
      if (!o['Order ID']) {
        o['Order ID'] = Utilities.getUuid();
        source.getRange(o._row,idCol).setValue(o['Order ID']);
        SpreadsheetApp.flush();
      }
      if (known.has(o['Order ID'])) return;
      const match = String(o['Label Status']||'').match(/^LABEL MADE\s*[-–]\s*(\S+)/i);
      const tracking = String(o['Tracking Number'] || (match ? match[1] : '')).trim();
      if (tracking && shippedTracking.has(tracking)) return;
      if (tracking) {
        o['Tracking Number'] = tracking;
        o['Tracking Link'] = o['Tracking Link'] || 'https://tools.usps.com/go/TrackConfirmAction?tLabels='+tracking;
        o['Customer Email Status'] = o['Customer Email Status'] || 'LEGACY - previous notification unknown';
        o['Label Status'] = 'LABEL MADE - '+tracking;
      }
      cplAppend_(tracking || match ? completed : incoming,o);
      known.add(o['Order ID']);
    });
  });
}
function cplFormSubmitted(e) {
  if (!e || !e.range) return;
  cplLock_(() => cplSync_());
}
function syncFormResponses() {
  cplLock_(() => cplSync_());
  SpreadsheetApp.getActiveSpreadsheet().toast('Form responses synchronized.');
}
function cplSelected_(name) {
  const ss = SpreadsheetApp.getActiveSpreadsheet(), sh = ss.getActiveSheet();
  if (sh.getName() !== name) throw new Error('Select order rows in '+name+'.');
  const list = ss.getActiveRangeList();
  if (!list) return [];
  const ranges = list.getRanges();
  return cplRows_(sh).filter(o => o['Order ID'] && ranges.some(r => o._row>=r.getRow() && o._row<r.getRow()+r.getNumRows()));
}
function cplJournal_(id, value) {
  const props = PropertiesService.getScriptProperties(), key = 'CPL_TX_'+id;
  if (value) {
    // Store only recovery fields, not the entire API response (property size limit).
    const t=value.tx;
    props.setProperty(key,JSON.stringify({state:value.state,started:value.started,tx:t ? {
      object_id:t.object_id,status:t.status,label_url:t.label_url,tracking_number:t.tracking_number,
      tracking_url_provider:t.tracking_url_provider,name:t.name,messages:t.messages
    }: undefined}));
  }
  return JSON.parse(props.getProperty(key)||'null');
}
function cplComplete_(o,tx) {
  if (!tx.tracking_number || !tx.label_url) throw new Error('Transaction needs review: missing tracking or label URL. Recover it before trying again.');
  const source=getSheet(), target=SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CPL_FLOW.completed);
  o['Label Status']='LABEL MADE - '+tx.tracking_number;
  o['Tracking Number']=String(tx.tracking_number);
  o['Tracking Link']=tx.tracking_url_provider || 'https://tools.usps.com/go/TrackConfirmAction?tLabels='+tx.tracking_number;
  o['Label PDF']=tx.label_url;
  o['Shippo Transaction ID']=tx.object_id||'';
  o['Label Created']=o['Label Created']||new Date();
  cplWrite_(source,o._row,o);
  SpreadsheetApp.flush();
  cplMove_(source,target,o);
}
function makeLabelForSelectedRow() { cplLabelMenu_(false,false); }
function makeAllPendingLabels() { cplLabelMenu_(true,false); }
function makeAllPendingOneEmail() { cplLabelMenu_(true,true); }
function cplLabelMenu_(all,oneEmail) {
  const ui=SpreadsheetApp.getUi();
  try {
    const orders=(all?cplRows_(getSheet()):cplSelected_(CPL_FLOW.incoming))
      .filter(o=>o.Name && o['Street Address'] && BOX_OPTIONS[o.Box] && !o['Tracking Number'] && !/^LABEL MADE/i.test(String(o['Label Status']||'')));
    if (!orders.length) { ui.alert('Select orders in New Orders and choose a Box first.'); return; }
    const batch=orders.slice(0,20);
    if (ui.alert('Buy '+batch.length+' shipping label(s)?','This purchases postage. Successful orders move to Completed. Customers are notified when you mark them shipped. Up to 20 orders per run.',ui.ButtonSet.YES_NO)!==ui.Button.YES) return;
    const report=[], blobs=[], lines=[];
    const started=Date.now();
    cplLock_(()=>{
      for (const selected of batch) {
        if (Date.now()-started>240000) { report.push('Time limit approaching. Run again for remaining orders.'); break; }
        try {
          const o=cplFind_(getSheet(),selected['Order ID']);
          if (!o) continue;
          if (JSON.stringify(Object.assign({},o,{_row:0}))!==JSON.stringify(Object.assign({},selected,{_row:0}))) throw new Error('Order changed since confirmation. Select it again.');
          if (cplJournal_(o['Order ID'])) throw new Error('A purchase was already attempted. Use Recover selected labels; do not buy again.');
          if (!PropertiesService.getScriptProperties().getProperty('SHIPPO_TOKEN')) throw new Error('Missing SHIPPO_TOKEN script property.');
          const v=verifyAddress({name:o.Name,street1:o['Street Address'],street2:o['Apt / Suite / Unit'],city:o.City,state:o.State,zip:String(o['ZIP Code']||'')});
          if (!v.valid) throw new Error('Address needs correction: '+v.messages);
          const tx=cplBuyLabel_(o._row,BOX_OPTIONS[o.Box],o['Order ID']);
          if (tx.status!=='SUCCESS') throw new Error('Shippo status '+tx.status+'. Use Recover selected labels to check the existing transaction.');
          cplComplete_(o,tx); // Commit before any email/PDF download can fail.
          report.push(o.Name+': moved to Completed.');
          try {
            if (oneEmail) {
              blobs.push(UrlFetchApp.fetch(tx.label_url).getBlob().setName('Label_'+String(tx.tracking_number)+'.pdf'));
              lines.push(o.Name+' — '+tx.tracking_number);
            } else emailLabel(tx,o.Name,BOX_OPTIONS[o.Box]);
          } catch(err) { report.push(o.Name+': label saved; business email/download failed. Open Label PDF in Completed.'); }
        } catch(err) { report.push(selected.Name+': '+err.message); }
      }
    });
    if (oneEmail && blobs.length) {
      try { MailApp.sendEmail({to:NOTIFY_EMAIL,subject:'Custom Patch Lab shipping labels',body:lines.join('\n'),attachments:blobs}); }
      catch(err) { report.push('Batch email failed. All purchased labels are saved in Completed, under Label PDF.'); }
    }
    ui.alert(report.join('\n'));
  } catch(err) { ui.alert(err.message); }
}
function recoverSelectedLabels() {
  const ui=SpreadsheetApp.getUi();
  try {
    const selected=cplSelected_(CPL_FLOW.incoming), report=[];
    cplLock_(()=>selected.forEach(item=>{
      try {
        const o=cplFind_(getSheet(),item['Order ID']); if (!o) return;
        const j=cplJournal_(o['Order ID']);
        if (!j || !j.tx || !j.tx.object_id) throw new Error('No transaction ID saved. Check Shippo before any further purchase.');
        let tx=j.tx;
        if (tx.status!=='SUCCESS') {
          const res=UrlFetchApp.fetch('https://api.goshippo.com/transactions/'+encodeURIComponent(tx.object_id)+'/',{
            headers:{Authorization:'ShippoToken '+PropertiesService.getScriptProperties().getProperty('SHIPPO_TOKEN')},muteHttpExceptions:true});
          if (res.getResponseCode()!==200) throw new Error('Could not retrieve transaction.');
          tx=JSON.parse(res.getContentText()); cplJournal_(o['Order ID'],{state:tx.status,tx:tx});
        }
        if (tx.status!=='SUCCESS') throw new Error('Existing transaction status: '+tx.status+'. Review it in Shippo.');
        cplComplete_(o,tx); report.push(o.Name+': recovered to Completed.');
      } catch(err) { report.push(item.Name+': '+err.message); }
    }));
    ui.alert(report.join('\n')||'Select orders in New Orders.');
  } catch(err) { ui.alert(err.message); }
}
function markSelectedShipped() {
  const ui=SpreadsheetApp.getUi();
  try {
    const selected=cplSelected_(CPL_FLOW.completed);
    if (!selected.length) { ui.alert('Select order rows in Completed.'); return; }
    if (ui.alert('Mark '+selected.length+' order(s) shipped?','These orders will move to Shipped. Customer shipping notices will be sent for newly created labels.',ui.ButtonSet.YES_NO)!==ui.Button.YES) return;
    const report=[];
    cplLock_(()=>{
      const ss=SpreadsheetApp.getActiveSpreadsheet(), source=ss.getSheetByName(CPL_FLOW.completed), target=ss.getSheetByName(CPL_FLOW.shipped);
      selected.forEach(item=>{
        try {
          const o=cplFind_(source,item['Order ID']); if (!o) return;
          if (!o['Tracking Number']) throw new Error('Missing tracking number.');
          o.Address=[o['Street Address'],o['Apt / Suite / Unit'],[o.City,o.State,o['ZIP Code']].filter(Boolean).join(' ')].filter(Boolean).join(', ');
          o['Ship Date']=o['Ship Date']||new Date();
          o['Label Status']='SHIPPED';
          cplMove_(source,target,o);
          cplNotify_(target,cplFind_(target,o['Order ID']));
          report.push(o.Name+': shipped.');
        } catch(err) { report.push(item.Name+': '+err.message); }
      });
    });
    ui.alert(report.join('\n'));
  } catch(err) { ui.alert(err.message); }
}
function cplNotify_(sh,o) {
  if (!EMAIL_CUSTOMERS || !o) return;
  const status=String(o['Customer Email Status']||'');
  if (/^(SENT|SENDING|LEGACY)/.test(status)) return;
  if (!o['Email address']) { o['Customer Email Status']='NO EMAIL'; cplWrite_(sh,o._row,o); return; }
  o['Customer Email Status']='SENDING - check sent mail if interrupted';
  cplWrite_(sh,o._row,o); SpreadsheetApp.flush();
  try { emailCustomerTracking(o['Email address'],o.Name,o['Tracking Number']); }
  catch(err) {
    o['Customer Email Status']='FAILED - '+err.message; cplWrite_(sh,o._row,o);
    throw new Error('Order is in Shipped; customer email failed. Use Retry failed customer emails.');
  }
  o['Customer Email Status']='SENT '+new Date().toISOString();
  cplWrite_(sh,o._row,o);
}
function retryCustomerEmails() {
  const ui=SpreadsheetApp.getUi();
  try {
    const selected=cplSelected_(CPL_FLOW.shipped), report=[];
    cplLock_(()=>{
      const sh=SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CPL_FLOW.shipped);
      selected.forEach(item=>{
        const o=cplFind_(sh,item['Order ID']);
        if (!o || !/^(FAILED|NO EMAIL)/.test(String(o['Customer Email Status']||''))) return;
        try { cplNotify_(sh,o); report.push(o.Name+': '+o['Customer Email Status']); }
        catch(err) { report.push(o.Name+': '+err.message); }
      });
    });
    ui.alert(report.join('\n')||'No selected failed email notices to retry.');
  } catch(err) { ui.alert(err.message); }
}
// Old menu/assigned-button aliases now follow the new workflow.
function setupBoxColumn() { setupOrderWorkflow(); }
function archiveShippedOrders() { markSelectedShipped(); }

function verifyAddress(addr) {
  const token = PropertiesService.getScriptProperties().getProperty('SHIPPO_TOKEN');

  const payload = {
    name: addr.name,
    street1: addr.street1,
    street2: addr.street2 || "",
    city: addr.city,
    state: addr.state,
    zip: addr.zip,
    country: "US",
    validate: true
  };

  try {
    const res = UrlFetchApp.fetch("https://api.goshippo.com/addresses/", {
      method: "post",
      contentType: "application/json",
      headers: { "Authorization": "ShippoToken " + token },
      payload: JSON.stringify(payload),
      muteHttpExceptions: true
    });

    const result = JSON.parse(res.getContentText());
    const vr = result.validation_results || {};
    const isValid = vr.is_valid === true;
    const messages = (vr.messages || []).map(m => m.text || m.code || "issue").join("; ");

    return {
      valid: isValid,
      messages: messages || (isValid ? "" : "Address could not be verified")
    };
  } catch (err) {
    // Stop purchase if verification is unavailable.
    return { valid: false, messages: "(verification unavailable: " + err.message + ")" };
  }
}
function pickFlatRate(shipment) {
  if (!shipment.rates || shipment.rates.length === 0) return null;
  const priority = shipment.rates.filter(r =>
    r.servicelevel && r.servicelevel.token === "usps_priority"
  );
  const pool = priority.length > 0 ? priority : shipment.rates.filter(r => String(r.provider).toUpperCase() === "USPS");
  if (!pool.length) return null;
  pool.sort((a, b) => parseFloat(a.amount) - parseFloat(b.amount));
  return pool[0];
}
function cplBuyLabel_(rowNumber, flatRateBox, orderId) {
  const token = PropertiesService.getScriptProperties().getProperty('SHIPPO_TOKEN');
  const sheet = getSheet();
  // Use the same normalized values used during address verification.
  // Display values preserve leading zeros in ZIP codes.
  const row = cplRows_(sheet).find(o => o._row === rowNumber);
  if (!row || row['Order ID'] !== orderId) {
    throw new Error('Order changed. Select the order again before purchasing.');
  }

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
  cplJournal_(orderId, {state: 'PURCHASING', started: new Date().toISOString()});
  const txRes = UrlFetchApp.fetch("https://api.goshippo.com/transactions/", {
    method: "post", contentType: "application/json",
    headers: { "Authorization": "ShippoToken " + token },
    payload: JSON.stringify({ rate: rate.object_id, label_file_type: LABEL_FORMAT, async: false }),
    muteHttpExceptions: true
  });
  const tx = JSON.parse(txRes.getContentText());
  tx.name = toAddress.name;
  cplJournal_(orderId, {state: tx.status, tx: tx});

  return tx;
}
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
function emailCustomerTracking(customerEmail, customerName, trackingNumber) {
  if (!customerEmail || !trackingNumber) return;

  const trackingLink = "https://tools.usps.com/go/TrackConfirmAction?tLabels=" + trackingNumber;

  const subject = "Your Custom Patch Lab order has shipped!";
  const body =
    "Hi " + customerName + ",\n\n" +
    "Great news, your order from Custom Patch Lab is on its way!\n\n" +
    "You can track your package using the information below:\n\n" +
    "Tracking Number: " + trackingNumber + "\n" +
    "Track your package: " + trackingLink + "\n\n" +
    "Your order is being shipped via USPS. Please allow a few business days for " +
    "tracking updates to appear as the package moves through the postal network.\n\n" +
    "If you have any questions about your order, please reach out to us at " +
    "inquiry@custompatchlab.com.\n\n" +
    "Thank you for your business,\n" +
    "Custom Patch Lab\n" +
    "custompatchlab.com";

  MailApp.sendEmail({
    to: customerEmail,
    subject: subject,
    body: body,
    replyTo: "inquiry@custompatchlab.com",
    name: "Custom Patch Lab"
  });

  Logger.log("Tracking email sent to customer: " + customerEmail);
}
function inspectRates() {
  const token = PropertiesService.getScriptProperties().getProperty('SHIPPO_TOKEN');
  const flatRateBox = "USPS_FlatRatePaddedEnvelope";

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
function findMediumBoxTemplates() {
  const response = UrlFetchApp.fetch(
    "https://api.goshippo.com/parcel-templates/",
    {
      headers: {
        Authorization: "ShippoToken " +
          PropertiesService.getScriptProperties()
            .getProperty("SHIPPO_TOKEN")
      },
      muteHttpExceptions: true
    }
  );

  const text = response.getContentText();

  if (response.getResponseCode() !== 200) {
    Logger.log(text);
    return;
  }

  const data = JSON.parse(text);
  const templates = Array.isArray(data) ? data : data.results;

  if (!Array.isArray(templates)) {
    Logger.log(text);
    return;
  }

  templates.filter(t =>
    /medium/i.test(JSON.stringify(t))
  ).forEach(t => Logger.log(JSON.stringify(t)));
}