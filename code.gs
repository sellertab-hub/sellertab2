const CONFIG = {
  REGISTRY_SHEET: 'databrev',
  TEMPLATE_FILE: 'template',
  COL_DATE: 1,
  COL_SOURCE_URL: 2,
  COL_CLIENT_ID: 3,
  COL_ORDER_JSON: 4,
  COL_CONFIRMED_JSON: 5,
  COL_CONFIRMED_AT: 6,
  COL_CONFIRMED_SUM: 7,
  COL_OPEN_COUNT: 8,
  COL_LAST_OPENED: 9,
  // Новые колонки для таймеров
  COL_FIRST_OPENED_MS: 10,
  COL_DISCOUNT_ENDS_MS: 11,
  COL_VALID_ENDS_MS: 12
};

const ANALYTICS_SHEET   = 'Clients';
const ANALYTICS_HEADERS = ['CLIENT_ID', 'Событие', 'Значение', 'Дата', 'Время'];

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('КП')
    .addItem('Скопировать ссылку для текущей строки', 'copyOfferLinkForActiveRow')
    .addItem('Проверить строку databrev', 'validateActiveRegistryRow')
    .addToUi();
}

function ensureHeaders_() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.REGISTRY_SHEET);
  if (!sheet) return;
  const headers = sheet.getRange(1, 1, 1, 12).getValues()[0];
  const needed = ['', '', '', '', 'Подтверждённый заказ', 'Дата подтверждения', 'Сумма заказа', 'Открытий', 'Последнее открытие', 'Первое открытие Ms', 'Скидка до Ms', 'КП до Ms'];
  needed.forEach((h, i) => {
    if (h && !headers[i]) sheet.getRange(1, i + 1).setValue(h);
  });
}

function getSettings_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName('📊 Смета');
  if (!sh) return {};
  const data = sh.getRange(1, 3, sh.getLastRow(), 2).getValues();
  const map = {};
  data.forEach(r => {
    const key = String(r[0]).trim();
    if (key) map[key] = r[1];
  });
  return map;
}

function doGet(e) {
  try {
    const action = String((e && e.parameter && e.parameter.action) || '').toLowerCase();

    // ── Трекинг открытия ──
    if (action === 'track') {
      const clientId = getClientIdFromRequest_(e);
      if (clientId) trackOpen_(clientId);
      return ContentService.createTextOutput('ok').setMimeType(ContentService.MimeType.TEXT);
    }

    // ── Подтверждение заказа ──
    if (action === 'confirm') {
      const clientId = getClientIdFromRequest_(e);
      const orderJson = (e.parameter && e.parameter.order) || '';
      const totalSum  = (e.parameter && e.parameter.total) || '0';
      if (clientId && orderJson) confirmOrder_(clientId, orderJson, totalSum);
      return ContentService.createTextOutput('ok').setMimeType(ContentService.MimeType.TEXT);
    }

    // ── Аналитика: все события ──
    const analyticsActions = [
      'open',
      'block_view', 'block_return', 'scroll_max',
      'btn_order', 'btn_pdf', 'btn_excel', 'btn_call'
    ];
    if (analyticsActions.indexOf(action) !== -1) {
      const clientId = getClientIdFromRequest_(e);
      const value    = (e.parameter && e.parameter.value) || '—';
      if (clientId) {
        trackAnalytics_(clientId, action, value);
        if (action === 'open') trackOpen_(clientId);
      }
      return ContentService
        .createTextOutput(JSON.stringify({ status: 'ok', action: action }))
        .setMimeType(ContentService.MimeType.JSON);
    }

    // ── Основной рендер КП ──
    const clientId = getClientIdFromRequest_(e);
    if (!clientId) {
      return renderMessage_('Не передан параметр id', 'Укажи параметр ?id=37529... или ?client=...');
    }

    const rowData = findRegistryRowByClientId_(clientId);
    if (!rowData) {
      return renderMessage_('КП не найдено', 'В листе databrev нет строки для ID/Tel: ' + escHtml_(clientId));
    }

    const mode = String((e.parameter && e.parameter.mode) || '').toLowerCase();
    if (mode === 'xlsx') {
      return buildExcelDownloadPage_(rowData);
    }

    const payload = buildOfferPayloadFromRegistryRow_(rowData);
    const html    = buildOfferHtmlFromTemplate_(payload);

    return HtmlService.createHtmlOutput(html)
      .setTitle('Коммерческое предложение')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
      .addMetaTag('viewport', 'width=device-width, initial-scale=1');

  } catch (err) {
    return renderMessage_('Ошибка сборки КП', escHtml_(err && err.message ? err.message : String(err)));
  }
}

function trackOpen_(clientId) {
  try {
    ensureHeaders_();
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.REGISTRY_SHEET);
    if (!sheet) return;
    const lastRow = sheet.getLastRow();
    if (lastRow < 2) return;
    const rows = sheet.getRange(2, 1, lastRow - 1, 12).getValues();
    for (let i = 0; i < rows.length; i++) {
      const candidate = normalizeClientId_(rows[i][CONFIG.COL_CLIENT_ID - 1]);
      if (candidate === clientId) {
        const sheetRow = i + 2;
        const tz  = Session.getScriptTimeZone();
        const now = new Date();
        const nowMs = now.getTime();
        const nowStr = Utilities.formatDate(now, tz, 'dd.MM.yyyy HH:mm');
        
        const currentCount = Number(rows[i][CONFIG.COL_OPEN_COUNT - 1]) || 0;
        sheet.getRange(sheetRow, CONFIG.COL_OPEN_COUNT).setValue(currentCount + 1);
        sheet.getRange(sheetRow, CONFIG.COL_LAST_OPENED).setValue(nowStr);

        // Проверяем первое открытие (колонка 10)
        if (!rows[i][CONFIG.COL_FIRST_OPENED_MS - 1]) {
          const settings = getSettings_();
          const discountHours = Number(settings['Часов действия скидки']) || 5;
          const validDays = Number(settings['Дней действия КП']) || 14;
          
          sheet.getRange(sheetRow, CONFIG.COL_FIRST_OPENED_MS).setValue(nowMs);
          sheet.getRange(sheetRow, CONFIG.COL_DISCOUNT_ENDS_MS).setValue(nowMs + discountHours * 3600 * 1000);
          sheet.getRange(sheetRow, CONFIG.COL_VALID_ENDS_MS).setValue(nowMs + validDays * 24 * 3600 * 1000);
        }
        return;
      }
    }
  } catch(e) {}
}

function confirmOrder_(clientId, orderJson, totalSum) {
  try {
    ensureHeaders_();
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.REGISTRY_SHEET);
    if (!sheet) return;
    const lastRow = sheet.getLastRow();
    if (lastRow < 2) return;
    const rows = sheet.getRange(2, 1, lastRow - 1, 9).getValues();
    for (let i = 0; i < rows.length; i++) {
      const candidate = normalizeClientId_(rows[i][CONFIG.COL_CLIENT_ID - 1]);
      if (candidate === clientId) {
        const sheetRow = i + 2;
        const tz  = Session.getScriptTimeZone();
        const now = Utilities.formatDate(new Date(), tz, 'dd.MM.yyyy HH:mm');
        sheet.getRange(sheetRow, CONFIG.COL_CONFIRMED_JSON).setValue(orderJson);
        sheet.getRange(sheetRow, CONFIG.COL_CONFIRMED_AT).setValue(now);
        sheet.getRange(sheetRow, CONFIG.COL_CONFIRMED_SUM).setValue(Number(totalSum) || 0);
        return;
      }
    }
  } catch(e) {}
}

function trackAnalytics_(clientId, action, value) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sheet = ss.getSheetByName(ANALYTICS_SHEET);
    if (!sheet) {
      sheet = ss.insertSheet(ANALYTICS_SHEET);
      sheet.appendRow(ANALYTICS_HEADERS);
      const h = sheet.getRange(1, 1, 1, ANALYTICS_HEADERS.length);
      h.setBackground('#0b5fcf').setFontColor('#ffffff').setFontWeight('bold').setFontSize(10);
      sheet.setFrozenRows(1);
      sheet.setColumnWidth(1, 160);
      sheet.setColumnWidth(2, 130);
      sheet.setColumnWidth(3, 160);
      sheet.setColumnWidth(4, 100);
      sheet.setColumnWidth(5, 90);
    }
    const tz   = Session.getScriptTimeZone();
    const now  = new Date();
    const date = Utilities.formatDate(now, tz, 'dd.MM.yyyy');
    const time = Utilities.formatDate(now, tz, 'HH:mm:ss');
    sheet.appendRow([clientId, action, value || '—', date, time]);

    const colors = {
      'open':         '#f0f7ff',
      'block_view':   '#f5f9f5',
      'block_return': '#fffbea',
      'scroll_max':   '#f0f0f0',
      'btn_order':    '#fff8e1',
      'btn_pdf':      '#fff3e0',
      'btn_excel':    '#fff3e0',
      'btn_call':     '#fce4ec'
    };
    sheet.getRange(sheet.getLastRow(), 1, 1, ANALYTICS_HEADERS.length)
         .setBackground(colors[action] || '#ffffff');
  } catch(e) {}
}

function copyOfferLinkForActiveRow() {
  const sheet = SpreadsheetApp.getActiveSheet();
  if (sheet.getName() !== CONFIG.REGISTRY_SHEET) {
    SpreadsheetApp.getUi().alert('Открой лист "' + CONFIG.REGISTRY_SHEET + '" и выдели строку клиента.');
    return;
  }
  const row = sheet.getActiveRange().getRow();
  if (row < 2) {
    SpreadsheetApp.getUi().alert('Выдели строку клиента ниже заголовков.');
    return;
  }
  const values = sheet.getRange(row, 1, 1, 4).getValues()[0];
  const clientIdRaw = values[CONFIG.COL_CLIENT_ID - 1];
  const jsonRaw     = values[CONFIG.COL_ORDER_JSON - 1];
  if (!clientIdRaw) { SpreadsheetApp.getUi().alert('В колонке ID/Tel пусто.'); return; }
  if (!jsonRaw)     { SpreadsheetApp.getUi().alert('В колонке Заказ пусто.'); return; }
  const clientId = normalizeClientId_(clientIdRaw);
  const offerUrl = buildOfferUrl_(clientId);
  showLinkDialog_(offerUrl, String(clientIdRaw));
}

function validateActiveRegistryRow() {
  const sheet = SpreadsheetApp.getActiveSheet();
  if (sheet.getName() !== CONFIG.REGISTRY_SHEET) {
    SpreadsheetApp.getUi().alert('Открой лист "' + CONFIG.REGISTRY_SHEET + '" и выдели строку клиента.');
    return;
  }
  const row = sheet.getActiveRange().getRow();
  if (row < 2) { SpreadsheetApp.getUi().alert('Выдели строку клиента ниже заголовков.'); return; }
  const values = sheet.getRange(row, 1, 1, 4).getValues()[0];
  const data = {
    date: values[CONFIG.COL_DATE - 1],
    sourceUrl: values[CONFIG.COL_SOURCE_URL - 1],
    clientId: values[CONFIG.COL_CLIENT_ID - 1],
    orderJson: values[CONFIG.COL_ORDER_JSON - 1],
    sheetRow: row
  };
  try {
    buildOfferPayloadFromRegistryRow_(data);
    SpreadsheetApp.getUi().alert('Строка валидна. Ссылка: ' + buildOfferUrl_(normalizeClientId_(data.clientId)));
  } catch (err) {
    SpreadsheetApp.getUi().alert('Ошибка: ' + (err && err.message ? err.message : err));
  }
}

function getClientIdFromRequest_(e) {
  const p = (e && e.parameter) ? e.parameter : {};
  return normalizeClientId_(p.id || p.client || p.tel || '');
}

function findRegistryRowByClientId_(clientId) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.REGISTRY_SHEET);
  if (!sheet) throw new Error('Лист "' + CONFIG.REGISTRY_SHEET + '" не найден');
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return null;
  const rows = sheet.getRange(2, 1, lastRow - 1, 12).getValues();
  for (let i = 0; i < rows.length; i++) {
    const candidate = normalizeClientId_(rows[i][CONFIG.COL_CLIENT_ID - 1]);
    if (candidate && candidate === clientId) {
      return {
        sheetRow: i + 2,
        date: rows[i][CONFIG.COL_DATE - 1],
        sourceUrl: rows[i][CONFIG.COL_SOURCE_URL - 1],
        clientId: rows[i][CONFIG.COL_CLIENT_ID - 1],
        orderJson: rows[i][CONFIG.COL_ORDER_JSON - 1],
        firstOpenedMs: rows[i][CONFIG.COL_FIRST_OPENED_MS - 1],
        discountEndsMs: rows[i][CONFIG.COL_DISCOUNT_ENDS_MS - 1],
        validEndsMs: rows[i][CONFIG.COL_VALID_ENDS_MS - 1]
      };
    }
  }
  return null;
}

function buildOfferPayloadFromRegistryRow_(rowData) {
  if (!rowData || !rowData.orderJson) throw new Error('Пустой JSON заказа');
  const raw = String(rowData.orderJson).trim();
  let items;
  try { items = JSON.parse(raw); } catch (err) { throw new Error('JSON в колонке "Заказ" невалидный'); }
  if (!Array.isArray(items) || !items.length) throw new Error('JSON заказа пустой или не является массивом');

  const estimateRows = items.filter(x => String(x.section || '').toLowerCase() === 'estimate');
  const extraRows    = items.filter(x => String(x.section || '').toLowerCase() === 'extra');

  const estimateMap = new Map();
  estimateRows.forEach(item => {
    const num = String(item.num || '').trim();
    if (!num) return;
    if (!estimateMap.has(num)) estimateMap.set(num, []);
    estimateMap.get(num).push(item);
  });

  const estimateItems = [];
  estimateMap.forEach((group, num) => {
    const main = group[0];
    const alts = group.slice(1);
    estimateItems.push({
      num: num,
      name: stringOrEmpty_(main.name),
      description: stringOrEmpty_(main.description),
      specs: stringOrEmpty_(main.specs),
      photo: stringOrEmpty_(main.photo),
      qty: numberOrDefault_(main.qty, 1),
      unit: stringOrEmpty_(main.unit) || 'шт',
      oldPrice: numberOrNull_(main.oldPrice),
      price: numberOrNull_(main.price) !== null ? numberOrNull_(main.price) : numberOrNull_(main.oldPrice) || 0,
      editable: toBoolean_(main.editable),
      altOptions: alts.map(alt => ({
        name: stringOrEmpty_(alt.name),
        price: numberOrNull_(alt.price) !== null ? numberOrNull_(alt.price) : numberOrNull_(alt.oldPrice) || 0,
        oldPrice: numberOrNull_(alt.oldPrice),
        description: stringOrEmpty_(alt.description),
        specs: stringOrEmpty_(alt.specs),
        photo: stringOrEmpty_(alt.photo),
        unit: stringOrEmpty_(alt.unit) || 'шт'
      }))
    });
  });

  const extraProducts = extraRows.map(item => ({
    name: stringOrEmpty_(item.name),
    description: stringOrEmpty_(item.description),
    specs: stringOrEmpty_(item.specs),
    photo: stringOrEmpty_(item.photo),
    qty: numberOrNull_(item.qty),
    unit: stringOrEmpty_(item.unit) || 'шт',
    oldPrice: numberOrNull_(item.oldPrice),
    price: numberOrNull_(item.price) !== null ? numberOrNull_(item.price) : numberOrNull_(item.oldPrice) || 0,
    editable: toBoolean_(item.editable),
    altOptions: []
  }));

  const now     = new Date();
  const tz      = Session.getScriptTimeZone();
  const validTo = rowData.validEndsMs ? new Date(Number(rowData.validEndsMs)) : new Date(now.getTime() + 14 * 24 * 60 * 60 * 1000);

  const settings = getSettings_();

  return {
    clientId: normalizeClientId_(rowData.clientId),
    sourceUrl: stringOrEmpty_(rowData.sourceUrl),
    sourceDate: rowData.date,
    dateCreated: Utilities.formatDate(now, tz, 'dd.MM.yyyy'),
    dateValid: Utilities.formatDate(validTo, tz, 'dd.MM.yyyy'),
    estimateItems: estimateItems,
    extraProducts: extraProducts,
    
    firstOpenedMs: rowData.firstOpenedMs || '',
    discountEndsMs: rowData.discountEndsMs || '',
    validEndsMs: rowData.validEndsMs || '',
    
    discountExpiredText: stringOrEmpty_(settings['Текст когда скидка истекла']) || 'Скидка больше не действует',
    offerExpiredText: stringOrEmpty_(settings['Текст когда КП истёк']) || 'Срок действия этого коммерческого предложения истёк. Пожалуйста, уточните актуальность цен у менеджера.'
  };
}

function buildOfferHtmlFromTemplate_(payload) {
  let template = HtmlService.createHtmlOutputFromFile(CONFIG.TEMPLATE_FILE).getContent();
  template = template.replace('{{ESTIMATE_JSON}}', safeJson_(payload.estimateItems));
  template = template.replace('{{EXTRA_JSON}}',    safeJson_(payload.extraProducts));
  template = template.replace('{{CLIENT_ID}}',     payload.clientId);
  template = template.replace('{{WEBAPP_URL}}',    getWebAppUrl_());
  
  template = template.replace('{{FIRST_OPENED_MS}}', String(payload.firstOpenedMs));
  template = template.replace('{{DISCOUNT_ENDS_MS}}', String(payload.discountEndsMs));
  template = template.replace('{{VALID_ENDS_MS}}', String(payload.validEndsMs));
  template = template.replace('{{DISCOUNT_EXPIRED_TEXT}}', escHtml_(payload.discountExpiredText));
  template = template.replace('{{OFFER_EXPIRED_TEXT}}', escHtml_(payload.offerExpiredText));
  return template;
}

function buildOfferUrl_(clientId) {
  return 'https://sellertab.by/kp.html?id=' + encodeURIComponent(clientId);
}

function getWebAppUrl_() {
  return 'https://script.google.com/macros/s/AKfycby4Ee5sBTBewgUnp4cP2GOta0JSOCfiAelxyctCQkQ1WvrQsneZHWZn8So7B3uUiZlixg/exec';
}

function buildExcelDownloadPage_(rowData) {
  const fileId = createExcelFileForOffer_(rowData);
  const url = 'https://drive.google.com/uc?export=download&id=' + fileId;
  const html =
    '<!DOCTYPE html><html><head><meta charset="UTF-8">' +
    '<meta name="viewport" content="width=device-width, initial-scale=1">' +
    '<title>Скачивание Excel</title></head>' +
    '<body style="font-family:Arial,sans-serif;padding:24px;line-height:1.5;">' +
    '<p>Подготавливаем Excel-файл…</p>' +
    '<script>window.location.replace(' + JSON.stringify(url) + ');<\/script>' +
    '<p><a href="' + escHtml_(url) + '">Нажми сюда, если скачивание не началось</a></p>' +
    '</body></html>';
  return HtmlService.createHtmlOutput(html)
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function createExcelFileForOffer_(rowData) {
  const payload = buildOfferPayloadFromRegistryRow_(rowData);
  const ss = SpreadsheetApp.create(
    'spec_' + payload.clientId + '_' +
    Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyyMMdd_HHmmss')
  );
  const sh = ss.getSheets()[0];
  sh.setName('Спецификация');
  const rows = [['Раздел','№','Наименование','Описание','Характеристики','Кол-во','Ед.','Цена без скидки','Цена со скидкой']];
  payload.estimateItems.forEach(item => {
    rows.push(['Смета',item.num||'',item.name||'',item.description||'',item.specs||'',item.qty||'',item.unit||'',item.oldPrice??'',item.price??'']);
    (item.altOptions||[]).forEach(alt => {
      rows.push(['Смета / альтернатива',item.num||'',alt.name||'',alt.description||'',alt.specs||'','',alt.unit||item.unit||'',alt.oldPrice??'',alt.price??'']);
    });
  });
  payload.extraProducts.forEach((item,i) => {
    rows.push(['Дополнительно',i+1,item.name||'',item.description||'',item.specs||'',item.qty||'',item.unit||'',item.oldPrice??'',item.price??'']);
  });
  sh.getRange(1,1,rows.length,rows[0].length).setValues(rows);
  sh.setFrozenRows(1);
  sh.autoResizeColumns(1,rows[0].length);
  const exportUrl = 'https://docs.google.com/spreadsheets/d/' + ss.getId() + '/export?format=xlsx';
  const blob = UrlFetchApp.fetch(exportUrl,{headers:{Authorization:'Bearer '+ScriptApp.getOAuthToken()}}).getBlob().setName('spec_'+payload.clientId+'.xlsx');
  const file = DriveApp.createFile(blob);
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  DriveApp.getFileById(ss.getId()).setTrashed(true);
  return file.getId();
}

function showLinkDialog_(url, clientIdRaw) {
  const html =
    '<!DOCTYPE html><html><head><base target="_top"><meta charset="UTF-8">' +
    '<style>body{font-family:Arial,sans-serif;padding:16px;margin:0;}h3{margin:0 0 12px 0;font-size:18px;}p{margin:0 0 12px 0;color:#555;line-height:1.45;}input{width:100%;box-sizing:border-box;padding:10px 12px;font-size:13px;border:1px solid #ccc;border-radius:8px;}.row{display:flex;gap:8px;margin-top:12px;flex-wrap:wrap;}button,a.btn{padding:10px 14px;border:none;border-radius:8px;background:#0b76ef;color:#fff;font-size:13px;cursor:pointer;text-decoration:none;display:inline-block;}.btn-secondary{background:#eef2f7;color:#1f2937;}.small{font-size:12px;color:#6b7280;margin-top:10px;}</style></head><body>' +
    '<h3>Ссылка на КП</h3>' +
    '<p><strong>ID/Tel:</strong> ' + escHtml_(String(clientIdRaw||'')) + '</p>' +
    '<input id="offerLink" value="' + escHtml_(url) + '" readonly>' +
    '<div class="row">' +
    '<button onclick="copyLink()">Скопировать ссылку</button>' +
    '<a class="btn" href="' + escHtml_(url) + '" target="_blank">Открыть КП</a>' +
    '<button class="btn-secondary" onclick="google.script.host.close()">Закрыть</button>' +
    '</div>' +
    '<div class="small">Эту ссылку можно отправлять клиенту. HTML будет собран из JSON в databrev.</div>' +
    '<script>function copyLink(){var inp=document.getElementById("offerLink");inp.focus();inp.select();try{document.execCommand("copy");alert("Ссылка скопирована");}catch(e){alert("Скопируй ссылку вручную");}}<\/script>' +
    '</body></html>';
  SpreadsheetApp.getUi().showModalDialog(
    HtmlService.createHtmlOutput(html).setWidth(640).setHeight(230),
    'Коммерческое предложение'
  );
}

function renderMessage_(title, message) {
  return HtmlService.createHtmlOutput(
    '<!DOCTYPE html><html><head><meta charset="UTF-8"><title>' + escHtml_(title) + '</title></head>' +
    '<body style="font-family:Arial,sans-serif;padding:24px;line-height:1.5;">' +
    '<h2 style="margin:0 0 10px 0;">' + escHtml_(title) + '</h2>' +
    '<div>' + message + '</div>' +
    '</body></html>'
  ).setTitle(title);
}

function normalizeClientId_(value) { return String(value||'').replace(/\D/g,''); }
function stringOrEmpty_(value) { return value===null||value===undefined?'':String(value); }
function numberOrNull_(value) {
  if(value===null||value===undefined||value==='') return null;
  const n=Number(String(value).replace(',','.'));
  return isNaN(n)?null:n;
}
function numberOrDefault_(value,fallback) { const n=numberOrNull_(value); return n===null?fallback:n; }
function toBoolean_(value) { if(value===true||value===false)return value; return String(value).toLowerCase()==='true'; }
function safeJson_(value) {
  return JSON.stringify(value)
    .replace(/</g,'\\u003c').replace(/>/g,'\\u003e')
    .replace(/&/g,'\\u0026').replace(/\u2028/g,'\\u2028').replace(/\u2029/g,'\\u2029');
}
function escHtml_(str) {
  if(str===null||str===undefined)return'';
  return String(str).replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;').replace(/'/g,'&#39;');
}
