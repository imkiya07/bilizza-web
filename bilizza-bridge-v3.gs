// ============================================================
//  Bilizza Bridge v3 — WooCommerce -> Sheet orders + Facebook Ads sync
//                      + Tracking sync + Inbox (WhatsApp/Messenger)
//                      + Steadfast courier + BD SMS gateways
//  - doPost: WooCommerce webhook (Order created) -> Sheet-e order save
//  - doPost: Meta webhook (WhatsApp / Messenger messages) -> Inbox tab
//  - doPost: panel actions (JSON body-e "action" thakle):
//      tracksync | steadfast_create | steadfast_status | steadfast_fraud | sms | reply | autoreply_toggle
//  - doGet (default): panel order JSON
//  - doGet ?type=ads: Meta Graph API theke campaign data
//  - doGet ?type=track&id=&phone=: customer tracking lookup
//  - doGet ?type=inbox: Inbox tab theke conversations JSON
//  - doGet ?type=autoreply: auto-reply status/rules/recent log JSON
//  - doGet hub.mode=subscribe: Meta webhook verification
//  Script Properties:
//    META_TOKEN, META_AD_ACCOUNT  — Facebook Ads (v2 thekei)
//    META_VERIFY_TOKEN            — Meta webhook verify token (nijer banano)
//    WA_TOKEN, WA_PHONE_ID        — WhatsApp Cloud API reply pathanor jonno
//    PAGE_TOKEN                   — Messenger reply pathanor jonno
//    AUTO_REPLY_ON                — 'false'/'0'/'off' dile auto-reply bondho
//                                   (na thakle token configure thaklei ON)
//  NOTE: Steadfast key/secret ar SMS token PANEL theke request body-te
//        ashe (Script Properties-e na) — panel settings-ei segulo thake.
// ============================================================

// Steadfast API base — 2026-12-10: portal.steadfast.com.bd is DEAD (NXDOMAIN); live host is portal.packzy.com.
var STEADFAST_BASE = 'https://portal.packzy.com/api/v1';
var GRAPH_VER = 'v21.0';

var HEADERS = ['Woo ID', 'Date', 'Customer Name', 'Phone', 'Email', 'Address',
               'Items (text)', 'Items JSON', 'Subtotal', 'Shipping', 'Total',
               'Woo Status', 'Payment Method'];

var TRACKING_HEADERS = ['Order ID', 'Customer', 'Phone', 'Status', 'Courier', 'Tracking Code', 'Updated'];
var INBOX_HEADERS = ['Ts', 'Channel', 'Sender ID', 'Name', 'Phone', 'Direction', 'Text'];

function sheet_() {
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheets()[0];
  if (sh.getLastRow() === 0) sh.appendRow(HEADERS);
  return sh;
}

function tab_(name, headers) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.appendRow(headers);
  } else if (sh.getLastRow() === 0) {
    sh.appendRow(headers);
  }
  return sh;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function text_(s) {
  return ContentService.createTextOutput(String(s == null ? '' : s))
    .setMimeType(ContentService.MimeType.TEXT);
}

function digits_(s) { return String(s == null ? '' : s).replace(/[^\d]/g, ''); }
function last10_(s) { var d = digits_(s); return d.length > 10 ? d.slice(-10) : d; }

// ============================================================
//  doPost — 3 rokomer POST ashte pare:
//   1) Meta webhook      -> body-te "object" field thake
//   2) Panel action      -> body-te "action" field thake (JSON)
//   3) WooCommerce order -> uporer 2ta na hole ager v2 logic
// ============================================================
function doPost(e) {
  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    var raw = (e && e.postData && e.postData.contents) || '';
    var body = null;
    try { body = JSON.parse(raw); } catch (err) { body = null; }
    if (body && body.object) return metaWebhook_(body);
    if (body && body.action) return panelAction_(body);
    return wooOrder_(body);
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

// WooCommerce webhook ekhane POST kore (v2 logic, oporibortito)
function wooOrder_(order) {
  // Webhook toiri hole WooCommerce ekta ping pathay - seta order na
  if (!order || !order.id) return json_({ ok: true, ping: true });
  var sh = sheet_();
  // একই order duibar save hobe na
  var last = sh.getLastRow();
  if (last > 1) {
    var ids = sh.getRange(2, 1, last - 1, 1).getValues();
    for (var i = 0; i < ids.length; i++) {
      if (String(ids[i][0]) === String(order.id)) return json_({ ok: true, duplicate: true });
    }
  }
  var b = order.billing || {};
  var name = ((b.first_name || '') + ' ' + (b.last_name || '')).trim();
  var address = [b.address_1, b.address_2, b.city, b.state, b.postcode, b.country]
    .filter(function (x) { return x; }).join(', ');
  var items = (order.line_items || []).map(function (it) {
    return {
      name: it.name || '',
      sku: it.sku || '',
      quantity: it.quantity || 1,
      unitPrice: Number(it.price) || 0,
      lineTotal: Number(it.total) || 0
    };
  });
  var itemsText = items.map(function (it) { return it.name + ' x' + it.quantity; }).join(', ');
  var subtotal = items.reduce(function (s, it) { return s + it.lineTotal; }, 0);
  sh.appendRow([
    order.id,
    order.date_created || new Date().toISOString(),
    name,
    "'" + (b.phone || ''), // ' dile Sheet phone-er ager 0 kete fele na
    b.email || '',
    address,
    itemsText,
    JSON.stringify(items),
    subtotal,
    Number(order.shipping_total) || 0,
    Number(order.total) || 0,
    order.status || '',
    order.payment_method_title || order.payment_method || ''
  ]);
  return json_({ ok: true, saved: order.id });
}

// ---------- Panel actions ----------
function panelAction_(body) {
  switch (body.action) {
    case 'tracksync':        return actionTracksync_(body);
    case 'steadfast_create': return actionSteadfastCreate_(body);
    case 'steadfast_status': return actionSteadfastStatus_(body);
    case 'steadfast_fraud':  return actionSteadfastFraud_(body);
    case 'sms':              return actionSms_(body);
    case 'reply':            return actionReply_(body);
    case 'autoreply_toggle': return actionAutoreplyToggle_(body);
    default:                 return json_({ ok: false, error: 'UNKNOWN_ACTION' });
  }
}

// Tracking tab-e order upsert (Order ID diye khuje update, na thakle append)
function actionTracksync_(body) {
  var orders = body.orders || [];
  var sh = tab_('Tracking', TRACKING_HEADERS);
  var values = sh.getDataRange().getValues();
  var rowById = {};
  for (var i = 1; i < values.length; i++) rowById[String(values[i][0])] = i + 1; // 1-based row no
  var saved = 0;
  orders.forEach(function (o) {
    if (!o || !o.id) return;
    var row = [String(o.id), o.customerName || '', "'" + (o.phone || ''),
               o.status || '', o.courier || '', o.trackingCode || '', o.updatedAt || new Date().toISOString()];
    var existing = rowById[String(o.id)];
    if (existing) sh.getRange(existing, 1, 1, row.length).setValues([row]);
    else { sh.appendRow(row); rowById[String(o.id)] = sh.getLastRow(); }
    saved++;
  });
  return json_({ ok: true, action: 'tracksync', saved: saved });
}

// ---------- Steadfast courier ----------
// API: POST {BASE}/create_order, GET {BASE}/status_by_cid/<consignment_id>
// Headers: Api-Key, Secret-Key, Content-Type: application/json
function sfFetch_(path, method, key, secret, payload) {
  var opts = {
    method: method,
    muteHttpExceptions: true,
    headers: { 'Api-Key': key, 'Secret-Key': secret, 'Content-Type': 'application/json' }
  };
  if (payload) opts.payload = JSON.stringify(payload);
  var resp = UrlFetchApp.fetch(STEADFAST_BASE + path, opts);
  var data = null;
  try { data = JSON.parse(resp.getContentText()); } catch (err) { data = null; }
  return { code: resp.getResponseCode(), data: data, text: resp.getContentText() };
}

function actionSteadfastCreate_(body) {
  if (!body.key || !body.secret) return json_({ ok: false, error: 'STEADFAST_KEYS_MISSING' });
  var payload = {
    invoice: body.invoice || ('BLZ-' + new Date().getTime()),
    recipient_name: body.recipient_name || '',
    recipient_phone: body.recipient_phone || '',
    recipient_address: body.recipient_address || '',
    cod_amount: Number(body.cod_amount) || 0,
    note: body.note || ''
  };
  var r = sfFetch_('/create_order', 'post', body.key, body.secret, payload);
  var cons = (r.data && r.data.consignment) || null;
  if (cons && (cons.consignment_id || cons.tracking_code)) {
    return json_({ ok: true, consignmentId: String(cons.consignment_id || ''),
                   trackingCode: String(cons.tracking_code || ''), raw: r.data });
  }
  return json_({ ok: false, error: (r.data && (r.data.message || r.data.error)) || ('STEADFAST_HTTP_' + r.code), raw: r.data || r.text });
}

// Network-wide fraud check: GET {BASE}/fraud_check/score/<phone 01XXXXXXXXX>
// Returns Steadfast's record for the number across ALL merchants.
function actionSteadfastFraud_(body) {
  if (!body.key || !body.secret) return json_({ ok: false, error: 'STEADFAST_KEYS_MISSING' });
  if (!body.phone) return json_({ ok: false, error: 'PHONE_MISSING' });
  var phone = String(body.phone).replace(/[^\d]/g, '');
  if (phone.indexOf('880') === 0) phone = '0' + phone.slice(3);
  if (phone.length !== 11) return json_({ ok: false, error: 'PHONE_INVALID' });
  var r = sfFetch_('/fraud_check/score/' + encodeURIComponent(phone), 'get', body.key, body.secret, null);
  if (r.data && (typeof r.data.delivery_ratio !== 'undefined' || typeof r.data.cancellation_ratio !== 'undefined' || r.data.phone)) {
    return json_({ ok: true, fraud: r.data });
  }
  return json_({ ok: false, error: (r.data && (r.data.message || r.data.error)) || ('STEADFAST_HTTP_' + r.code), raw: r.data || r.text });
}

function actionSteadfastStatus_(body) {
  if (!body.key || !body.secret) return json_({ ok: false, error: 'STEADFAST_KEYS_MISSING' });
  if (!body.consignment_id) return json_({ ok: false, error: 'CONSIGNMENT_ID_MISSING' });
  var r = sfFetch_('/status_by_cid/' + encodeURIComponent(body.consignment_id), 'get', body.key, body.secret, null);
  if (r.data && r.data.delivery_status) {
    return json_({ ok: true, deliveryStatus: String(r.data.delivery_status), raw: r.data });
  }
  return json_({ ok: false, error: (r.data && (r.data.message || r.data.error)) || ('STEADFAST_HTTP_' + r.code), raw: r.data || r.text });
}

// ---------- SMS gateways (Bangladesh) ----------
function smsPhone_(p) {
  var d = digits_(p);
  if (d.indexOf('880') === 0) return d;
  if (d.charAt(0) === '0') return '880' + d.slice(1);
  if (d.length === 10) return '880' + d;
  return d;
}

function actionSms_(body) {
  if (!body.token) return json_({ ok: false, error: 'SMS_TOKEN_MISSING' });
  if (!body.phone || !body.msg) return json_({ ok: false, error: 'SMS_FIELDS_MISSING' });
  var provider = String(body.provider || 'Greenweb');
  var to = smsPhone_(body.phone);
  var msg = String(body.msg);
  var resp, text;
  try {
    if (provider === 'BulksmsBD') {
      // GET http://bulksmsbd.net/api/smsapi?api_key=&type=text&number=&senderid=&message=
      var u = 'http://bulksmsbd.net/api/smsapi?api_key=' + encodeURIComponent(body.token) +
              '&type=text&number=' + encodeURIComponent(to) +
              '&senderid=' + encodeURIComponent(body.senderId || '') +
              '&message=' + encodeURIComponent(msg);
      resp = UrlFetchApp.fetch(u, { muteHttpExceptions: true });
      text = resp.getContentText();
      // BulksmsBD success code = 202
      return json_({ ok: String(text).indexOf('202') === 0 || /"response"\s*:\s*202/.test(text), raw: text });
    }
    if (provider === 'SSL Wireless') {
      // POST https://smsplus.sslwireless.com/api/v3/send-sms (JSON)
      resp = UrlFetchApp.fetch('https://smsplus.sslwireless.com/api/v3/send-sms', {
        method: 'post', contentType: 'application/json', muteHttpExceptions: true,
        payload: JSON.stringify({ api_token: body.token, sid: body.senderId || '', msisdn: to,
                                  sms: msg, csms_id: 'bilizza-' + new Date().getTime() })
      });
      text = resp.getContentText();
      var okSsl = false;
      try { var j = JSON.parse(text); okSsl = (j.status === 'success' || j.status === 'SUCCESS' || j.status_code === 200 || j.statusCode === 200); } catch (err) {}
      return json_({ ok: okSsl, raw: text });
    }
    // Default: Greenweb — POST https://api.greenweb.com.bd/api.php?json (form: token, to, message)
    resp = UrlFetchApp.fetch('https://api.greenweb.com.bd/api.php?json', {
      method: 'post', muteHttpExceptions: true,
      payload: { token: body.token, to: to, message: msg }
    });
    text = resp.getContentText();
    var okGw = false;
    try {
      var arr = JSON.parse(text);
      var first = Array.isArray(arr) ? arr[0] : arr;
      okGw = !!first && (String(first.status).toUpperCase() === 'SENT' || String(first.result).toUpperCase() === '100' || String(first.statusCode) === '200');
    } catch (err) { okGw = /SENT|success/i.test(text); }
    return json_({ ok: okGw, raw: text });
  } catch (err) {
    return json_({ ok: false, error: 'SMS_HTTP_ERROR: ' + String(err) });
  }
}

// ---------- Meta webhook: WhatsApp + Messenger incoming -> Inbox tab ----------
// Inbox-e save korar pashapashi AUTO-REPLY engine-o chole (nicher section).
// First-contact check-er jonno notun row jog korar AGEY purono sender set neya hoy.
function metaWebhook_(body) {
  var sh = tab_('Inbox', INBOX_HEADERS);
  var existing = sh.getDataRange().getValues();
  var seenSenders = {};
  for (var i = 1; i < existing.length; i++) {
    if (String(existing[i][5]) === 'in') seenSenders[String(existing[i][1]) + '|' + String(existing[i][2])] = true;
  }
  var rows = [];
  var events = []; // auto-reply-er jonno: {channel, senderId, text, mid, postback, payload}
  var now = new Date().toISOString();
  (body.entry || []).forEach(function (entry) {
    // WhatsApp: entry.changes[].value.messages[]
    (entry.changes || []).forEach(function (ch) {
      var v = ch.value || {};
      var contacts = v.contacts || [];
      (v.messages || []).forEach(function (m) {
        var name = '';
        for (var j = 0; j < contacts.length; j++) {
          if (String(contacts[j].wa_id) === String(m.from)) name = (contacts[j].profile && contacts[j].profile.name) || '';
        }
        var txt = (m.text && m.text.body) || (m.caption) ||
                  (m.type ? '[' + m.type + ']' : '');
        rows.push([now, 'whatsapp', String(m.from || ''), name, String(m.from || ''), 'in', txt]);
        if (m.text && m.text.body) events.push({ channel: 'whatsapp', senderId: String(m.from || ''), text: String(m.text.body), mid: String(m.id || ''), postback: false, payload: '' });
      });
    });
    // Messenger: entry.messaging[] (Page inbox)
    (entry.messaging || []).forEach(function (ev) {
      var senderId = String((ev.sender && ev.sender.id) || '');
      if (ev.message && !ev.message.is_echo) {
        rows.push([now, 'messenger', senderId, '',
                   '', 'in', ev.message.text || (ev.message.attachments ? '[attachment]' : '')]);
        if (ev.message.text) events.push({ channel: 'messenger', senderId: senderId, text: String(ev.message.text), mid: String(ev.message.mid || ''), postback: false, payload: '' });
      } else if (ev.postback && senderId) {
        // Get Started / menu button — text na, kintu welcome pathanor trigger
        events.push({ channel: 'messenger', senderId: senderId, text: '', mid: '', postback: true, payload: String(ev.postback.payload || '') });
      }
    });
  });
  rows.forEach(function (r) { sh.appendRow(r); });
  // ---- Auto-reply: shudhu inbound user message-er reply jay (cold outreach na) ----
  var autoSent = 0;
  if (events.length && autoReplyEnabled_()) {
    var welcomed = {};
    events.forEach(function (ev) {
      if (!ev.senderId) return;
      if (ev.mid && midSeen_(ev.mid)) return; // Meta retry duplicate — ekbar-i reply hobe
      var key = ev.channel + '|' + ev.senderId;
      var isFirst = !seenSenders[key] && !welcomed[key];
      autoSent += processAutoReply_(ev, isFirst);
      if (isFirst) welcomed[key] = true;
      seenSenders[key] = true;
    });
  }
  return json_({ ok: true, webhook: true, saved: rows.length, autoReplies: autoSent });
}

// Meta ek-i message retry pathale jate duibar reply na jay (6 ghonta cache)
function midSeen_(mid) {
  try {
    var c = CacheService.getScriptCache();
    var k = 'mid_' + mid;
    if (c.get(k)) return true;
    c.put(k, '1', 21600);
    return false;
  } catch (err) { return false; }
}

// ============================================================
//  AUTO-REPLY engine — Meta 24-hour rule men-e chole: shudhu
//  customer-er inbound message-er reply jay (messaging_type
//  RESPONSE), kokhono nije theke cold message pathano hoy na.
//  Switch: Script Property AUTO_REPLY_ON ('false' dile bondho).
//  Log: 'AutoReplies' tab | Messenger PSID->phone: 'PsidMap' tab
// ============================================================
var AUTOREPLY_HEADERS = ['Ts', 'Channel', 'Sender ID', 'Rule', 'Incoming', 'Reply', 'Status'];
var PSIDMAP_HEADERS = ['Sender ID', 'Phone', 'Name', 'Updated'];

var AR_WELCOME = 'আসসালামু আলাইকুম! Bilizza-তে স্বাগতম 🌼\n' +
  'আমরা বাচ্চাদের খেলনা ও বেবি প্রোডাক্টের অনলাইন শপ। সব অর্ডারে ক্যাশ অন ডেলিভারি (COD) সুবিধা আছে — ঢাকার ভিতরে ডেলিভারি চার্জ ৳৬০, ঢাকার বাইরে ৳১২০।\n' +
  'কী জানতে চান? প্রোডাক্টের নাম লিখলেই দাম জানিয়ে দেবো। অর্ডার করতে চাইলে নাম, মোবাইল নম্বর আর ঠিকানা পাঠালেই হবে। অর্ডারের অবস্থা জানতে অর্ডার আইডি বা মোবাইল নম্বর পাঠান।';

var AR_FALLBACK = 'ধন্যবাদ আপনার মেসেজের জন্য! আপনার প্রশ্নটি আমাদের টিমের কাছে পৌঁছে দিয়েছি — খুব শীঘ্রই একজন উত্তর দেবেন।\n' +
  'জরুরি হলে অর্ডার আইডি বা মোবাইল নম্বর লিখে পাঠান — অর্ডারের স্ট্যাটাস এখান থেকেই জানিয়ে দেবো।';

var AR_TRACKING_ASK = 'আপনার অর্ডারের অবস্থা জানাতে অর্ডার আইডি (যেমন BLZ-00009) অথবা অর্ডারের সময় দেওয়া মোবাইল নম্বরটি লিখে পাঠান — এখনই যাচাই করে জানিয়ে দিচ্ছি।';

var AR_TRACKING_NOTFOUND = 'দুঃখিত, এই তথ্য দিয়ে কোনো অর্ডার খুঁজে পাইনি। অর্ডার আইডি বা মোবাইল নম্বরটা যাচাই করে আবার পাঠাবেন কি? আমাদের টিমও বিষয়টি দেখছে।';

// Keyword rules — uporer theke prothom match tai jay (tracking alada, data-driven)
var AR_RULES = [
  { id: 'price', label: 'দাম (Price)',
    keywords: ['দাম', 'মূল্য', 'কত টাকা', 'কতো', 'price', ' dam ', 'koto taka', 'কত করে'],
    reply: 'কোন প্রোডাক্টটার দাম জানতে চান? প্রোডাক্টের নামটা লিখে পাঠান — দাম জানিয়ে দিচ্ছি। সব প্রোডাক্টের দাম আমাদের ওয়েবসাইটেও দেওয়া আছে: bilizza.com\nডেলিভারি চার্জ: ঢাকার ভিতরে ৳৬০, ঢাকার বাইরে ৳১২০। পেমেন্ট: ক্যাশ অন ডেলিভারি (COD)।' },
  { id: 'order', label: 'অর্ডার (Order)',
    keywords: ['অর্ডার', 'order', 'কিনতে', 'কিনব', 'kinbo', 'kinte', 'buy'],
    reply: 'অর্ডার করা খুব সহজ! দুইভাবে করতে পারবেন:\n১) ওয়েবসাইটে: bilizza.com — পছন্দের প্রোডাক্টের অর্ডার বাটনে চেপে নাম, মোবাইল নম্বর ও ঠিকানা দিলেই অর্ডার হয়ে যাবে।\n২) এখানেই: আপনার নাম, মোবাইল নম্বর আর পুরো ঠিকানা লিখে পাঠান — আমাদের টিম অর্ডার কনফার্ম করে দেবে।\nপেমেন্ট: ক্যাশ অন ডেলিভারি (COD) — প্রোডাক্ট হাতে পেয়ে টাকা দেবেন।' },
  { id: 'delivery', label: 'ডেলিভারি (Delivery)',
    keywords: ['ডেলিভারি', 'delivery', 'শিপিং', 'shipping', 'চার্জ', 'charge', 'কুরিয়ার', 'courier', 'কতদিন', 'পৌঁছা'],
    reply: 'ডেলিভারি চার্জ: ঢাকার ভিতরে ৳৬০, ঢাকার বাইরে ৳১২০। সারা দেশে ক্যাশ অন ডেলিভারি (COD) সুবিধা আছে — প্রোডাক্ট হাতে পেয়ে মূল্য ও ডেলিভারি চার্জ পরিশোধ করলেই হবে।' },
  { id: 'payment', label: 'পেমেন্ট (Payment / bKash / COD)',
    keywords: ['বিকাশ', 'bkash', 'bikash', 'নগদ', 'nagad', 'পেমেন্ট', 'payment', 'ক্যাশ অন', 'cod', 'অগ্রিম', 'advance'],
    reply: 'আমাদের এখানে ক্যাশ অন ডেলিভারি (COD) সুবিধা আছে — প্রোডাক্ট হাতে পেয়ে টাকা দিলেই হবে, অগ্রিম পেমেন্ট লাগবে না। বিকাশ/নগদে পেমেন্ট করতে চাইলে অর্ডারের সময় আমাদের টিম নম্বরটি জানিয়ে দেবে।' }
];

var AR_TRACKING_KEYWORDS = ['ট্র্যাকিং', 'tracking', 'track', 'ট্র্যাক', 'প্যাকেট', 'parcel', 'স্ট্যাটাস', 'status', 'অর্ডার কোথায়', 'কোথায় আছে', 'কখন পাব', 'পাইনি', 'আসেনি'];

function autoReplyEnabled_() {
  var v = PropertiesService.getScriptProperties().getProperty('AUTO_REPLY_ON');
  if (v == null || v === '') return true; // default ON (token configure thaklei cholbe)
  v = String(v).toLowerCase();
  return !(v === 'false' || v === '0' || v === 'off' || v === 'no');
}

function matchRule_(text) {
  var t = ' ' + String(text || '').toLowerCase() + ' ';
  for (var i = 0; i < AR_RULES.length; i++) {
    for (var j = 0; j < AR_RULES[i].keywords.length; j++) {
      if (t.indexOf(AR_RULES[i].keywords[j]) !== -1) return AR_RULES[i];
    }
  }
  return null;
}

function hasTrackingKeyword_(text) {
  var t = ' ' + String(text || '').toLowerCase() + ' ';
  for (var i = 0; i < AR_TRACKING_KEYWORDS.length; i++) {
    if (t.indexOf(AR_TRACKING_KEYWORDS[i]) !== -1) return true;
  }
  return false;
}

// BD mobile number (01XXXXXXXXX ba 8801XXXXXXXXX) ber kore
function extractPhone_(text) {
  var d = digits_(text);
  var m = d.match(/8801[3-9]\d{8}/) || d.match(/01[3-9]\d{8}/);
  return m ? m[0] : '';
}

// Panel order id (BLZ-00009) ber kore
function extractOrderId_(text) {
  var m = String(text || '').match(/BLZ[-\s]?(\d{3,})/i);
  return m ? ('BLZ-' + m[1]) : '';
}

// ---- PSID -> phone link (Messenger customer pore phone na diyei tracking pabe) ----
function psidPhone_(senderId) {
  var sh = tab_('PsidMap', PSIDMAP_HEADERS);
  var values = sh.getDataRange().getValues();
  for (var i = 1; i < values.length; i++) {
    if (String(values[i][0]) === String(senderId)) return String(values[i][1] || '').replace(/^'/, '');
  }
  return '';
}

function linkPsidPhone_(senderId, phone, name) {
  if (!senderId || !phone) return;
  var sh = tab_('PsidMap', PSIDMAP_HEADERS);
  var values = sh.getDataRange().getValues();
  for (var i = 1; i < values.length; i++) {
    if (String(values[i][0]) === String(senderId)) {
      sh.getRange(i + 1, 2).setValue("'" + phone);
      sh.getRange(i + 1, 4).setValue(new Date().toISOString());
      return;
    }
  }
  sh.appendRow([String(senderId), "'" + phone, name || '', new Date().toISOString()]);
}

// ---- Tracking lookup: agey Tracking tab, na pele main orders sheet ----
function normId_(s) { return String(s || '').replace(/[^A-Za-z0-9]/g, '').toUpperCase(); }

function findTrackingRow_(orderId, phone10) {
  var sh = tab_('Tracking', TRACKING_HEADERS);
  var values = sh.getDataRange().getValues();
  var i, r;
  if (orderId) {
    for (i = values.length - 1; i >= 1; i--) { r = values[i]; if (normId_(r[0]) === normId_(orderId)) return r; }
  }
  if (phone10) {
    for (i = values.length - 1; i >= 1; i--) { r = values[i]; if (last10_(r[2]) === phone10) return r; }
  }
  return null;
}

function buildTrackingReply_(orderId, phone) {
  var phone10 = phone ? last10_(phone) : '';
  var r = findTrackingRow_(orderId, phone10);
  if (r) {
    var msg = 'আপনার অর্ডার (' + String(r[0]) + ')-এর সর্বশেষ অবস্থা: ' + (String(r[3] || 'Processing')) + '।';
    if (r[4]) msg += '\nকুরিয়ার: ' + String(r[4]) + '।';
    if (r[5]) msg += '\nট্র্যাকিং কোড: ' + String(r[5]) + '।';
    msg += '\nধন্যবাদ Bilizza-এর সাথে থাকার জন্য!';
    return msg;
  }
  if (phone10) {
    var sh = sheet_();
    var values = sh.getDataRange().getValues();
    for (var i = values.length - 1; i >= 1; i--) {
      if (last10_(values[i][3]) === phone10) {
        return 'আপনার অর্ডারটি আমরা পেয়েছি — বর্তমান অবস্থা: ' + (String(values[i][11] || 'Processing')) + '। কুরিয়ারে পাঠানো হলে ট্র্যাকিং তথ্য এখানেই জানিয়ে দেবো। ধন্যবাদ!';
      }
    }
  }
  return '';
}

// ---- Meta Send API (Messenger PAGE_TOKEN / WhatsApp Cloud API) ----
function sendMetaText_(channel, to, textMsg) {
  var props = PropertiesService.getScriptProperties();
  try {
    if (channel === 'whatsapp') {
      var waToken = props.getProperty('WA_TOKEN');
      var waPhoneId = props.getProperty('WA_PHONE_ID');
      if (!waToken || !waPhoneId) return { ok: false, error: 'META_NOT_CONFIGURED' };
      var r1 = UrlFetchApp.fetch('https://graph.facebook.com/' + GRAPH_VER + '/' + waPhoneId + '/messages', {
        method: 'post', contentType: 'application/json', muteHttpExceptions: true,
        headers: { Authorization: 'Bearer ' + waToken },
        payload: JSON.stringify({ messaging_product: 'whatsapp', to: to, type: 'text', text: { body: textMsg } })
      });
      var j1 = null; try { j1 = JSON.parse(r1.getContentText()); } catch (err) {}
      if (!j1 || j1.error) return { ok: false, error: (j1 && j1.error && j1.error.message) || 'WHATSAPP_SEND_FAILED' };
      return { ok: true };
    }
    var pageToken = props.getProperty('PAGE_TOKEN');
    if (!pageToken) return { ok: false, error: 'META_NOT_CONFIGURED' };
    var r2 = UrlFetchApp.fetch('https://graph.facebook.com/' + GRAPH_VER + '/me/messages?access_token=' + encodeURIComponent(pageToken), {
      method: 'post', contentType: 'application/json', muteHttpExceptions: true,
      payload: JSON.stringify({ recipient: { id: to }, messaging_type: 'RESPONSE', message: { text: textMsg } })
    });
    var j2 = null; try { j2 = JSON.parse(r2.getContentText()); } catch (err) {}
    if (!j2 || j2.error) return { ok: false, error: (j2 && j2.error && j2.error.message) || 'MESSENGER_SEND_FAILED' };
    return { ok: true };
  } catch (err) {
    return { ok: false, error: 'SEND_HTTP_ERROR: ' + String(err) };
  }
}

function logAutoReply_(channel, senderId, rule, incoming, reply, status) {
  try {
    tab_('AutoReplies', AUTOREPLY_HEADERS).appendRow([new Date().toISOString(), channel, String(senderId), rule,
      String(incoming || '').slice(0, 300), String(reply || '').slice(0, 500), status]);
  } catch (err) {}
}

// Fallback ek-i customer-ke 6 ghontay ekbar-er beshi jabe na (spam rodh)
function fallbackThrottled_(channel, senderId) {
  try {
    var sh = tab_('AutoReplies', AUTOREPLY_HEADERS);
    var values = sh.getDataRange().getValues();
    var cutoff = new Date().getTime() - 6 * 60 * 60 * 1000;
    for (var i = values.length - 1; i >= 1; i--) {
      var r = values[i];
      if (String(r[1]) === channel && String(r[2]) === String(senderId) && String(r[3]) === 'fallback') {
        var ts = (r[0] instanceof Date) ? r[0].getTime() : new Date(r[0]).getTime();
        return ts >= cutoff;
      }
    }
  } catch (err) {}
  return false;
}

// Ekta inbound message-er jonno ki ki auto-reply jabe tar plan [{rule, text}]
function planAutoReplies_(channel, senderId, text, isFirst) {
  var out = [];
  if (isFirst) out.push({ rule: 'welcome', text: AR_WELCOME });
  var phone = extractPhone_(text);
  var orderId = extractOrderId_(text);
  if (phone && channel === 'messenger') linkPsidPhone_(senderId, phone, '');
  var linked = channel === 'whatsapp' ? last10_(senderId)
             : (phone ? last10_(phone) : last10_(psidPhone_(senderId)));
  var trackKw = hasTrackingKeyword_(text);
  if (orderId || phone || (trackKw && linked)) {
    var tr = buildTrackingReply_(orderId, phone || linked);
    if (tr) { out.push({ rule: 'tracking', text: tr }); return out; }
    out.push({ rule: 'tracking_notfound', text: AR_TRACKING_NOTFOUND });
    return out;
  }
  if (trackKw) { out.push({ rule: 'tracking_ask', text: AR_TRACKING_ASK }); return out; }
  var rule = matchRule_(text);
  if (rule) { out.push({ rule: rule.id, text: rule.reply }); return out; }
  if (!isFirst && !fallbackThrottled_(channel, senderId)) out.push({ rule: 'fallback', text: AR_FALLBACK });
  return out;
}

// Plan onujayi pathano + log + Inbox-e 'out' row (thread-e dekha jabe)
function processAutoReply_(ev, isFirst) {
  var props = PropertiesService.getScriptProperties();
  var configured = ev.channel === 'whatsapp'
    ? !!(props.getProperty('WA_TOKEN') && props.getProperty('WA_PHONE_ID'))
    : !!props.getProperty('PAGE_TOKEN');
  if (!configured) return 0; // token na thakle chup — message Inbox-e joma ache, human dekhbe
  var planned;
  if (ev.postback) {
    if (ev.payload !== 'GET_STARTED' && ev.payload !== '') return 0;
    planned = [{ rule: 'welcome', text: AR_WELCOME }];
  } else {
    planned = planAutoReplies_(ev.channel, ev.senderId, ev.text, isFirst);
  }
  var sent = 0;
  planned.forEach(function (p) {
    var r = sendMetaText_(ev.channel, ev.senderId, p.text);
    logAutoReply_(ev.channel, ev.senderId, p.rule, ev.text || ('[postback ' + (ev.payload || '') + ']'), p.text,
                  r.ok ? 'sent' : ('failed: ' + r.error));
    if (r.ok) {
      sent++;
      try {
        tab_('Inbox', INBOX_HEADERS).appendRow([new Date().toISOString(), ev.channel, ev.senderId, '',
          ev.channel === 'whatsapp' ? ev.senderId : '', 'out', p.text]);
      } catch (err) {}
    }
  });
  return sent;
}

// Panel Inbox theke auto-reply on/off (Script Property AUTO_REPLY_ON set kore)
function actionAutoreplyToggle_(body) {
  PropertiesService.getScriptProperties().setProperty('AUTO_REPLY_ON', body.on ? 'true' : 'false');
  return json_({ ok: true, action: 'autoreply_toggle', enabled: autoReplyEnabled_() });
}

// Panel Inbox-er Auto-reply card-er jonno status (GET ?type=autoreply)
function autoreplyStatus_() {
  var props = PropertiesService.getScriptProperties();
  var raw = props.getProperty('AUTO_REPLY_ON');
  var recent = [];
  try {
    var sh = tab_('AutoReplies', AUTOREPLY_HEADERS);
    var values = sh.getDataRange().getValues();
    recent = values.slice(1).slice(-10).reverse().map(function (r) {
      return { ts: (r[0] instanceof Date) ? r[0].toISOString() : String(r[0] || ''),
               channel: r[1] || '', sender: r[2] || '', rule: r[3] || '', status: r[6] || '' };
    });
  } catch (err) {}
  return json_({
    ok: true,
    enabled: autoReplyEnabled_(),
    switchSet: (raw == null || raw === '') ? null : String(raw),
    configured: {
      pageToken: !!props.getProperty('PAGE_TOKEN'),
      waToken: !!props.getProperty('WA_TOKEN'),
      waPhoneId: !!props.getProperty('WA_PHONE_ID'),
      verifyToken: !!props.getProperty('META_VERIFY_TOKEN')
    },
    rules: AR_RULES.map(function (r) { return { id: r.id, label: r.label, keywords: r.keywords, reply: r.reply }; }),
    extraRules: [
      'welcome — প্রথম মেসেজে (বা Get Started চাপলে) স্বাগতম বার্তা',
      'tracking — অর্ডার আইডি/ফোন পেলে Sheet থেকে আসল স্ট্যাটাস',
      'fallback — অজানা প্রশ্নে টিমকে জানানোর বার্তা (একই customer-কে ৬ ঘণ্টায় সর্বোচ্চ একবার)'
    ],
    recent: recent
  });
}

// ---------- Inbox reply (WhatsApp Cloud API / Messenger Send API) ----------
function actionReply_(body) {
  var props = PropertiesService.getScriptProperties();
  var channel = String(body.channel || '');
  var to = String(body.to || '');
  var textMsg = String(body.text || '');
  if (!to || !textMsg) return json_({ ok: false, error: 'REPLY_FIELDS_MISSING' });
  try {
    if (channel === 'whatsapp') {
      var waToken = props.getProperty('WA_TOKEN');
      var waPhoneId = props.getProperty('WA_PHONE_ID');
      if (!waToken || !waPhoneId) return json_({ ok: false, error: 'META_NOT_CONFIGURED' });
      var r1 = UrlFetchApp.fetch('https://graph.facebook.com/' + GRAPH_VER + '/' + waPhoneId + '/messages', {
        method: 'post', contentType: 'application/json', muteHttpExceptions: true,
        headers: { Authorization: 'Bearer ' + waToken },
        payload: JSON.stringify({ messaging_product: 'whatsapp', to: to, type: 'text', text: { body: textMsg } })
      });
      var j1 = null; try { j1 = JSON.parse(r1.getContentText()); } catch (err) {}
      if (!j1 || j1.error) return json_({ ok: false, error: (j1 && j1.error && j1.error.message) || 'WHATSAPP_SEND_FAILED' });
    } else if (channel === 'messenger') {
      var pageToken = props.getProperty('PAGE_TOKEN');
      if (!pageToken) return json_({ ok: false, error: 'META_NOT_CONFIGURED' });
      var r2 = UrlFetchApp.fetch('https://graph.facebook.com/' + GRAPH_VER + '/me/messages?access_token=' + encodeURIComponent(pageToken), {
        method: 'post', contentType: 'application/json', muteHttpExceptions: true,
        payload: JSON.stringify({ recipient: { id: to }, message: { text: textMsg } })
      });
      var j2 = null; try { j2 = JSON.parse(r2.getContentText()); } catch (err) {}
      if (!j2 || j2.error) return json_({ ok: false, error: (j2 && j2.error && j2.error.message) || 'MESSENGER_SEND_FAILED' });
    } else {
      return json_({ ok: false, error: 'UNKNOWN_CHANNEL' });
    }
  } catch (err) {
    return json_({ ok: false, error: 'REPLY_HTTP_ERROR: ' + String(err) });
  }
  // Nijer reply-tao Inbox tab-e rekhe dei, jate thread-e dekha jay
  try {
    tab_('Inbox', INBOX_HEADERS).appendRow([new Date().toISOString(), channel, to, '', channel === 'whatsapp' ? to : '', 'out', textMsg]);
  } catch (err) {}
  return json_({ ok: true, sent: true });
}

// ============================================================
//  doGet — hub verify | ?type=ads | ?type=track | ?type=inbox | orders
// ============================================================
function doGet(e) {
  var p = (e && e.parameter) || {};
  // Meta webhook verification (GET)
  if (p['hub.mode'] === 'subscribe' && p['hub.verify_token']) {
    var expected = PropertiesService.getScriptProperties().getProperty('META_VERIFY_TOKEN');
    if (expected && p['hub.verify_token'] === expected) return text_(p['hub.challenge'] || '');
    return json_({ ok: false, error: 'VERIFY_TOKEN_MISMATCH' });
  }
  if (p.type === 'ads') return ads_();
  if (p.type === 'track') return track_(p);
  if (p.type === 'inbox') return inbox_();
  if (p.type === 'autoreply') return autoreplyStatus_();
  var sh = sheet_();
  var values = sh.getDataRange().getValues();
  var rows = [];
  for (var i = 1; i < values.length; i++) {
    var r = values[i];
    var items = [];
    try { items = JSON.parse(r[7] || '[]'); } catch (err) { items = []; }
    rows.push({
      wooId: r[0],
      date: (r[1] instanceof Date) ? r[1].toISOString() : String(r[1] || ''),
      customerName: r[2] || '',
      phone: String(r[3] || '').replace(/^'/, ''),
      email: r[4] || '',
      address: r[5] || '',
      itemsText: r[6] || '',
      items: items,
      subtotal: Number(r[8]) || 0,
      shipping: Number(r[9]) || 0,
      total: Number(r[10]) || 0,
      wooStatus: r[11] || '',
      paymentMethod: r[12] || ''
    });
  }
  return json_({ ok: true, count: rows.length, rows: rows });
}

// Customer tracking: Order ID + phone (last 10 digit mile gelei hobe)
function track_(p) {
  var id = String(p.id || '');
  var phone10 = last10_(p.phone || '');
  if (!id || !phone10) return json_({ ok: true, found: false });
  var sh = tab_('Tracking', TRACKING_HEADERS);
  var values = sh.getDataRange().getValues();
  for (var i = values.length - 1; i >= 1; i--) {
    var r = values[i];
    if (String(r[0]) === id && last10_(r[2]) === phone10) {
      return json_({ ok: true, found: true, status: r[3] || '', courier: r[4] || '',
                     trackingCode: r[5] || '', customerName: r[1] || '',
                     updatedAt: (r[6] instanceof Date) ? r[6].toISOString() : String(r[6] || '') });
    }
  }
  return json_({ ok: true, found: false });
}

// Inbox: sesh 200 row ke conversation hisebe sajiye dey
function inbox_() {
  var sh = tab_('Inbox', INBOX_HEADERS);
  var values = sh.getDataRange().getValues();
  var dataRows = values.slice(1).slice(-200);
  var convMap = {}, order = [];
  dataRows.forEach(function (r) {
    var channel = String(r[1] || ''), sender = String(r[2] || '');
    if (!channel || !sender) return;
    var key = channel + '|' + sender;
    if (!convMap[key]) {
      convMap[key] = { id: sender, to: sender, channel: channel, name: r[3] || '', phone: r[4] || '', messages: [] };
      order.push(key);
    }
    var c = convMap[key];
    if (r[3] && !c.name) c.name = r[3];
    if (r[4] && !c.phone) c.phone = r[4];
    c.messages.push({ dir: r[5] || 'in', text: r[6] || '',
                      ts: (r[0] instanceof Date) ? r[0].toISOString() : String(r[0] || '') });
  });
  // Sesh message jeta sobar upore — conversation order ulta kore dei
  var convs = order.reverse().map(function (k) { return convMap[k]; });
  return json_({ ok: true, conversations: convs });
}

// ---- Facebook Ads (Meta Graph API) ----
// Script Properties: META_TOKEN (long-lived user token, ads_read),
// META_AD_ACCOUNT (shudhu number ba act_XXXX)
function ads_() {
  var props = PropertiesService.getScriptProperties();
  var token = props.getProperty('META_TOKEN');
  var account = props.getProperty('META_AD_ACCOUNT');
  if (!token || !account) return json_({ ok: false, error: 'META_NOT_CONFIGURED' });
  var act = String(account).replace(/^act_/, '');
  var fields = 'name,status,objective,start_time,stop_time,insights.date_preset(maximum){spend,actions,action_values}';
  var url = 'https://graph.facebook.com/v21.0/act_' + act + '/campaigns?fields=' +
            encodeURIComponent(fields) + '&limit=100&access_token=' + encodeURIComponent(token);
  var resp = UrlFetchApp.fetch(url, { muteHttpExceptions: true });
  var data;
  try { data = JSON.parse(resp.getContentText()); }
  catch (err) { return json_({ ok: false, error: 'META_BAD_RESPONSE' }); }
  if (data.error) return json_({ ok: false, error: String(data.error.message || data.error.type || 'META_ERROR') });

  function pick(actions, types) {
    // nested variant gulo double count hobe na — prothom match tai neya hoy
    for (var t = 0; t < types.length; t++) {
      for (var i = 0; i < (actions || []).length; i++) {
        if (actions[i].action_type === types[t]) return Number(actions[i].value) || 0;
      }
    }
    return 0;
  }

  var out = (data.data || []).map(function (c) {
    var ins = (c.insights && c.insights.data && c.insights.data[0]) || {};
    var msgs = pick(ins.actions, [
      'onsite_conversion.messaging_conversation_started_7d',
      'onsite_conversion.messaging_first_reply']);
    var orders = pick(ins.actions, [
      'omni_purchase',
      'offsite_conversion.fb_pixel_purchase',
      'purchase']);
    var revenue = pick(ins.action_values, [
      'omni_purchase',
      'offsite_conversion.fb_pixel_purchase',
      'purchase']);
    return {
      fbId: String(c.id),
      name: c.name || '',
      objective: c.objective || '',
      status: c.status || '',
      startDate: (c.start_time || '').slice(0, 10),
      endDate: (c.stop_time || '').slice(0, 10),
      adSpend: Math.round(Number(ins.spend) || 0),
      totalMessages: msgs,
      confirmedOrders: orders,
      attributedRevenue: Math.round(revenue)
    };
  });
  return json_({ ok: true, campaigns: out });
}
