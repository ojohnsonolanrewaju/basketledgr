/**
 * BasketLedgr by Infolytics: server side (Google Apps Script).
 * Data lives in the "BasketLedgr Database" Google Sheet.
 * Script properties needed: GEMINI_API_KEY and APP_PIN. Optional: GEMINI_MODEL.
 * Every function the app calls takes the PIN first, so only you can use it
 * even though the web app is open to any signed-in Google account.
 */

const SHEET_ID = '1T-R2zW3qirjoTUf43ChzyfZDI0oTg3ZD3Ga9QvtRqSM';
const TZ = 'Europe/Berlin';
const GROUP_FOOD = 'Food and drinks';
const GROUP_HOUSE = 'Household and drugstore';
const HOUSE_CATEGORIES = ['Household', 'Personal care'];

/* ---------- web app entry ---------- */

function doGet() {
  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle('BasketLedgr')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.DEFAULT);
}

/* ---------- access ---------- */

function checkPin_(pin) {
  const want = PropertiesService.getScriptProperties().getProperty('APP_PIN');
  if (!want) throw new Error('APP_PIN is not set in Script properties');
  if (String(pin) !== String(want)) throw new Error('WRONG_PIN');
}

/* ---------- sheet helpers ---------- */

function ss_() { return SpreadsheetApp.openById(SHEET_ID); }
function sheet_(name) { return ss_().getSheetByName(name); }

function rows_(name) {
  const sh = sheet_(name);
  const last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, sh.getLastColumn()).getValues()
    .filter(r => String(r[0]).trim() !== '');
}

function nextId_(name, prefix, width) {
  let max = 0;
  rows_(name).forEach(r => {
    const n = parseInt(String(r[0]).replace(prefix, ''), 10);
    if (!isNaN(n) && n > max) max = n;
  });
  return prefix + String(max + 1).padStart(width, '0');
}

function groupFor_(category) {
  return HOUSE_CATEGORIES.indexOf(category) >= 0 ? GROUP_HOUSE : GROUP_FOOD;
}

function iso_(d) {
  return d instanceof Date ? Utilities.formatDate(d, TZ, 'yyyy-MM-dd') : String(d || '');
}

function dateFromIso_(s) {
  const p = String(s).split('-').map(Number);
  return new Date(p[0], p[1] - 1, p[2], 12); // noon avoids time-zone date shifts
}

/* ---------- read everything the app needs ---------- */

function getData(pin) {
  checkPin_(pin);
  const settings = {};
  rows_('Settings').forEach(r => { settings[r[0]] = r[1]; });

  const shops = rows_('Shops').filter(r => r[3] !== 'No').map(r => ({ id: r[0], name: r[1], note: r[2] }));

  const products = rows_('Products').map(r => ({
    id: r[0], name: r[1], category: r[2], pack: r[3], unit: r[4],
    usualShop: r[6], status: r[7] || '', group: r[11] || groupFor_(r[2]),
    mixed: /mixed/i.test(String(r[10] || ''))  // Notes says "Mixed": several different items, skip in price insights
  }));

  const prices = rows_('Prices').map(r => ({
    date: iso_(r[1]), productId: r[2], shop: r[4],
    price: Number(r[5]), qty: Number(r[6]) || 1, unit: r[7], source: r[9]
  }));

  const receipts = rows_('Receipts').map(r => ({
    id: r[0], date: iso_(r[1]), shop: r[2], total: Number(r[3]), lines: r[4]
  })).sort((a, b) => b.date.localeCompare(a.date));

  const lines = rows_('Receipt lines').map(r => ({ price: Number(r[6]), group: r[8], date: iso_(r[9]) }));

  return {
    settings: {
      budget: Number(settings['Monthly grocery budget (€)']) || 200,
      appName: settings['App name'] || 'BasketLedgr by Infolytics',
      tagline: settings['Tagline'] || ''
    },
    today: Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'),
    shops: shops, products: products, prices: prices, receipts: receipts, lines: lines
  };
}

function round2_(n) { return Math.round(n * 100) / 100; }

/* ---------- pantry ---------- */

function setStatus(pin, productId, status) {
  checkPin_(pin);
  const sh = sheet_('Products');
  const ids = sh.getRange(2, 1, Math.max(sh.getLastRow() - 1, 1), 1).getValues();
  for (let i = 0; i < ids.length; i++) {
    if (ids[i][0] === productId) {
      sh.getRange(i + 2, 8, 1, 2).setValues([[status, new Date()]]);
      return true;
    }
  }
  throw new Error('Product not found: ' + productId);
}

function addProduct(pin, p) {
  checkPin_(pin);
  return addProduct_(p);
}

function addProduct_(p) {
  const name = String(p.name || '').trim();
  if (!name) throw new Error('Product name is missing');
  const existing = rows_('Products').find(r => String(r[1]).toLowerCase() === name.toLowerCase());
  if (existing) return { id: existing[0], name: existing[1] };
  const id = nextId_('Products', 'P', 3);
  const category = p.category || 'Other';
  sheet_('Products').appendRow([id, name, category, p.pack || '', p.unit || '', '',
    p.usualShop || '', p.status || '', '', '', '', groupFor_(category)]);
  return { id: id, name: name };
}

function addShop(pin, name) {
  checkPin_(pin);
  return addShop_(name);
}

function addShop_(name) {
  name = String(name || '').trim();
  if (!name) throw new Error('Shop name is missing');
  const found = rows_('Shops').find(r => String(r[1]).toLowerCase() === name.toLowerCase());
  if (found) return found[1];
  sheet_('Shops').appendRow([nextId_('Shops', 'S', 2), name, '', 'Yes']);
  return name;
}

/* ---------- receipt reading with Gemini ---------- */

function parseReceipt(pin, base64, mimeType) {
  checkPin_(pin);
  const key = PropertiesService.getScriptProperties().getProperty('GEMINI_API_KEY');
  if (!key) throw new Error('GEMINI_API_KEY is not set in Script properties');
  const model = pickModel_(key);

  const shops = rows_('Shops').map(r => r[1]);
  const prompt = [
    'You read German supermarket receipts. Return JSON only, with this shape:',
    '{"shop": string, "date": "YYYY-MM-DD", "total": number, "lines": [{"text": string, "qty": number, "unit": "piece"|"kg"|"pack", "price": number}]}',
    'Rules:',
    '- "price" is the final amount paid for that line in EUR, after any discount lines directly below it (Lidl Plus Rabatt, Preisvorteil). Do not list discount lines separately.',
    '- Weighed items such as "0,948 kg x 2,89 EUR/kg": qty = the kg, unit = "kg".',
    '- "2 x 1,89" or "0,79 x 3": qty = the count.',
    '- Keep deposit lines (Pfand, Pfandrückgabe) as their own lines; returns are negative.',
    '- "text" is the item name exactly as printed.',
    '- "total" is the amount paid (zu zahlen / Summe).',
    '- Use a comma as decimal separator when reading, output normal numbers.',
    '- If the shop is one of these, use this exact name: ' + shops.join(', ') + '. Otherwise use the name printed on the receipt.'
  ].join('\n');

  const body = {
    contents: [{ parts: [{ inlineData: { mimeType: mimeType, data: base64 } }, { text: prompt }] }],
    generationConfig: { responseMimeType: 'application/json', temperature: 0 }
  };
  const res = UrlFetchApp.fetch(
    'https://generativelanguage.googleapis.com/v1beta/models/' + model + ':generateContent',
    { method: 'post', contentType: 'application/json', payload: JSON.stringify(body),
      headers: { 'x-goog-api-key': key }, muteHttpExceptions: true });
  if (res.getResponseCode() !== 200) {
    throw new Error('Gemini error ' + res.getResponseCode() + ': ' + res.getContentText().slice(0, 300));
  }
  const out = JSON.parse(res.getContentText());
  if (!out.candidates || !out.candidates[0].content) throw new Error('Gemini returned no result. Try a sharper photo.');
  const text = out.candidates[0].content.parts.filter(p => !p.thought).map(p => p.text || '').join('');
  const data = JSON.parse(text.replace(/^```json\s*|```$/g, ''));

  // Match each line to a product using the remembered receipt names.
  const names = rows_('Receipt names');
  data.lines = (data.lines || []).map(l => {
    const hit = names.find(n => n[0] === l.text && (!data.shop || n[1] === data.shop))
      || names.find(n => n[0] === l.text);
    return Object.assign(l, hit ? { productId: hit[2], productName: hit[3], match: 'Matched' }
                                : { productId: '', productName: '', match: 'New item' });
  });
  data.model = model;
  return data;
}

/** Finds the newest available "flash" model once, then remembers it. */
function pickModel_(key) {
  const props = PropertiesService.getScriptProperties();
  const fixed = props.getProperty('GEMINI_MODEL');
  if (fixed) return fixed;
  const cached = CacheService.getScriptCache().get('model');
  if (cached) return cached;
  const res = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models?pageSize=200',
    { headers: { 'x-goog-api-key': key }, muteHttpExceptions: true });
  if (res.getResponseCode() !== 200) throw new Error('Could not list Gemini models: ' + res.getContentText().slice(0, 200));
  const models = (JSON.parse(res.getContentText()).models || [])
    .filter(m => (m.supportedGenerationMethods || []).indexOf('generateContent') >= 0)
    .map(m => m.name.replace('models/', ''))
    .filter(n => /^gemini-[\d.]+-flash$/.test(n) || /^gemini-[\d.]+-flash-\d+$/.test(n));
  models.sort((a, b) => parseFloat(b.split('-')[1]) - parseFloat(a.split('-')[1]));
  if (!models.length) throw new Error('No Gemini flash model found. Set GEMINI_MODEL in Script properties.');
  CacheService.getScriptCache().put('model', models[0], 21600);
  return models[0];
}

/* ---------- save a confirmed receipt ---------- */

/**
 * r = {shop, date:"YYYY-MM-DD", total, source:"Receipt"|"Manual",
 *      lines:[{text, qty, unit, price, productId, productName, newCategory}]}
 */
function saveReceipt(pin, r) {
  checkPin_(pin);
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const shop = addShop_(r.shop);
    const date = dateFromIso_(r.date);
    const now = new Date();
    const productsById = {};
    rows_('Products').forEach(p => { productsById[p[0]] = p; });

    // Create products for new items first.
    r.lines.forEach(l => {
      if (!l.productId) {
        const made = addProduct_({ name: l.productName || l.text, category: l.newCategory || 'Other', usualShop: shop });
        l.productId = made.id; l.productName = made.name;
        productsById[made.id] = [made.id, made.name, l.newCategory || 'Other'];
      }
    });

    const rid = nextId_('Receipts', 'R', 3);
    const total = r.total !== '' && r.total != null ? Number(r.total)
      : round2_(r.lines.reduce((s, l) => s + Number(l.price || 0), 0));
    sheet_('Receipts').appendRow([rid, date, shop, total, r.lines.length, '', 'Confirmed', now]);

    let e = parseInt(nextId_('Prices', 'E', 4).slice(1), 10);
    const lineRows = [], priceRows = [], nameRows = [];
    const known = {};
    rows_('Receipt names').forEach(n => { known[n[0] + '|' + n[1]] = true; });

    r.lines.forEach((l, i) => {
      const prod = productsById[l.productId] || [];
      const group = groupFor_(prod[2]);
      const qty = Number(l.qty) || 1, price = Number(l.price) || 0;
      lineRows.push([rid, i + 1, l.text || '(entered by hand)', l.productId, l.productName || prod[1],
        qty, price, l.productId ? 'Matched' : 'New item', group, date]);
      const isDeposit = /pfand/i.test(l.text || '') || prod[2] === 'Deposit';
      if (!isDeposit && price > 0) {
        priceRows.push(['E' + String(e++).padStart(4, '0'), date, l.productId, l.productName || prod[1],
          shop, price, qty, l.unit || 'piece', rid, r.source || 'Receipt']);
      }
      if (l.text && !known[l.text + '|' + shop] && r.source !== 'Manual') {
        nameRows.push([l.text, shop, l.productId, l.productName || prod[1]]);
        known[l.text + '|' + shop] = true;
      }
    });

    appendRows_('Receipt lines', lineRows);
    appendRows_('Prices', priceRows);
    appendRows_('Receipt names', nameRows);

    // Everything bought is full again.
    const ps = sheet_('Products');
    const ids = ps.getRange(2, 1, ps.getLastRow() - 1, 1).getValues().map(x => x[0]);
    const bought = {};
    r.lines.forEach(l => { bought[l.productId] = true; });
    ids.forEach((id, i) => { if (bought[id]) ps.getRange(i + 2, 8, 1, 2).setValues([['Full', now]]); });

    return { receiptId: rid, total: total };
  } finally {
    lock.releaseLock();
  }
}

function appendRows_(name, rows) {
  if (!rows.length) return;
  const sh = sheet_(name);
  sh.getRange(sh.getLastRow() + 1, 1, rows.length, rows[0].length).setValues(rows);
}

/* ---------- manual checks (run from the editor) ---------- */

function testSetup() {
  const pin = PropertiesService.getScriptProperties().getProperty('APP_PIN');
  const d = getData(pin);
  Logger.log('Sheet OK: %s products, %s shops, %s receipts', d.products.length, d.shops.length, d.receipts.length);
  const key = PropertiesService.getScriptProperties().getProperty('GEMINI_API_KEY');
  Logger.log(key ? 'Gemini model: ' + pickModel_(key) : 'GEMINI_API_KEY not set yet');
}
