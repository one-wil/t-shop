//---------- دوال المساعدة: hashCode ----------
if (typeof String.prototype.hashCode === 'undefined') {
  String.prototype.hashCode = function() {
    var hash = 0, i, chr;
    if (this.length === 0) return hash;
    for (i = 0; i < this.length; i++) {
      chr = this.charCodeAt(i);
      hash = ((hash << 5) - hash) + chr;
      hash |= 0;
    }
    return Math.abs(hash);
  };
}
// ---------- الإعدادات الأساسية ----------
const SPREADSHEET_ID = '1ie0uIyKxLagFof1fhBinOIiCQ9Sy5lRcSYWQfD-GPy0';
const SHEET_NAME = 'Commandes';
const STORE_EMAIL = 'benaakrabahcene@gmail.com';
const STORE_NAME = 'SHOPLIVE';
const ORDERS_API_SECRET_PROPERTY = 'ORDERS_API_SECRET';
// بنية ورقة الطلبات: عنوان في الصف 1، رؤوس في الصف 2، والبيانات تبدأ من الصف 3.
const TITLE_ROW = 1;
const HEADER_ROW = 2;
const DATA_START_ROW = 3;
const ARCHIVE_SHEET_NAME = 'Archive_Commandes';
const ARCHIVE_HEADER_ROW = 2;
const ARCHIVE_DATA_START_ROW = 3;
const ACTIVE_DAYS = 30;
const FINAL_RETENTION_DAYS = 90;
const ORDER_STATUSES = ['Nouvelle commande', 'En attente', 'Confirmée', 'En cours de livraison', 'Livrée', 'Retour'];

// ---------- دالة الدخول الرئيسية ----------
function doPost(e) {
  var requestId = null;
  var lock = LockService.getScriptLock();
  try {
    console.log('=== DÉBUT TRAITEMENT COMMANDE ===');
    if (!e || !e.postData || !e.postData.contents) {
      throw new Error('Aucun postData fourni');
    }
    const data = JSON.parse(e.postData.contents);

    // كل الاتصالات تمر عبر Worker وتحتاج Secret.
    if (!isValidOrdersApiSecret(data.secret)) {
      return sendResponse('error', 'Accès non autorisé');
    }

    // أوامر الإدارة (list/get/updateStatus/setup) لها مسار API مستقل.
    // Worker هو الذي يحدد StoreKey الموثوق، وليس المتصفح.
    if (data.action && data.action !== 'createOrder') {
      const apiResult = ordersApi(data);
      return ContentService.createTextOutput(JSON.stringify(apiResult))
        .setMimeType(ContentService.MimeType.JSON);
    }

    // API متعددة المتاجر: الطلب يجب أن يحمل StoreKey الذي حدده Worker.
    const storeKey = normalizeStoreKey(data.storeKey);
    if (!storeKey) {
      return sendResponse('error', 'StoreKey obligatoire');
    }

    const orderData = data.data || data.order || data;
    orderData.storeKey = storeKey;
    if (data.storeName) orderData.storeName = String(data.storeName).trim();

    requestId = generateRequestId(orderData, storeKey);
    console.log('🆔 Request ID:', requestId);

    lock.waitLock(30000);
    console.log('🔒 Lock obtenu');

    if (isRequestProcessed(requestId)) {
      console.log('⚠️ Requête déjà traitée (properties):', requestId);
      lock.releaseLock();
      return sendResponse('success', 'Commande déjà traitée (properties)', { requestId: requestId });
    }

    if (isRequestInSheet(requestId, storeKey)) {
      console.log('⚠️ Requête déjà dans le sheet:', requestId);
      markRequestAsCompleted(requestId);
      lock.releaseLock();
      return sendResponse('success', 'Commande déjà enregistrée dans la feuille', { requestId: requestId });
    }

    markRequestAsProcessing(requestId);
    const orderId = generateOrderId();
    console.log('📋 Order ID généré:', orderId);

    const sheetResult = saveToSpreadsheet(orderData, orderId, requestId, storeKey);
    console.log('💾 Résultat sheet:', sheetResult);

    // IMPORTANT: once the order is actually saved, register the purchase
    // server-side using the same browser Checkout session. This makes the
    // funnel authoritative even if the browser's Analytics request is lost
    // during redirect/pagehide/network delay. The current ScriptLock is
    // already held, so this helper must NOT acquire the lock again.
    recordPurchaseForSavedOrderUnlocked_(orderData, orderId, requestId, storeKey);

    if (!isEmailSentForRequest(requestId)) {
      console.log('📧 Envoi de l\'email...');
      const emailResult = sendSingleEmail(orderData, orderId, STORE_EMAIL, orderData.storeName || STORE_NAME);
      if (emailResult.success) {
        markEmailAsSent(requestId);
      } else {
        console.warn('⚠️ Probleme envoi email:', emailResult);
      }
      console.log('✅ Résultat email:', emailResult);
    } else {
      console.log('⚠️ Email déjà envoyé pour cette requête');
    }

    markRequestAsCompleted(requestId);
    lock.releaseLock();
    console.log('🔓 Lock released');

    return sendResponse('success', 'Commande envoyée avec succès', {
      orderId: orderId,
      sheetSaved: true,
      requestId: requestId,
      storeKey: storeKey
    });
  } catch (error) {
    console.error('❌ Erreur:', error);
    try { lock.releaseLock(); } catch (e) { }
    if (requestId) cleanupRequest(requestId);
    return sendResponse('error', 'Erreur lors de l\'envoi de la commande: ' + error.toString());
  }
}

// ---------- توليد Request ID ثابت ----------
function generateRequestId(data, storeKey) {
  const customer = (data.customerPhone || '').toString().trim();
  const address = (data.customerAddress || '').toString().trim();
  const itemsString = JSON.stringify(data.items || []);
  const total = (data.total || 0).toString();
  const raw = normalizeStoreKey(storeKey) + '|' + customer + '|' + address + '|' + itemsString + '|' + total;
  return 'REQ_' + raw.hashCode();
}

// ---------- توليد رقم طلب فريد ----------
function generateOrderId() {
  const timestamp = Date.now();
  const random = Math.floor(Math.random() * 10000);
  return 'ORD-' + timestamp + '-' + random;
}

// ---------- التحقق من Script Properties ----------
function isRequestProcessed(requestId) {
  try {
    const props = PropertiesService.getScriptProperties();
    const status = props.getProperty(requestId);
    console.log('🔍 Vérification requête (props):', requestId, '->', status);
    return status === 'DONE' || status === 'PROCESSING';
  } catch (err) {
    console.error('Erreur vérification requête:', err);
    return false;
  }
}
function markRequestAsProcessing(requestId) {
  try {
    const props = PropertiesService.getScriptProperties();
    props.setProperty(requestId, 'PROCESSING');
    console.log('🔄 Marked PROCESSING:', requestId);
  } catch (err) {
    console.error('Erreur marquage traitement:', err);
  }
}
function markRequestAsCompleted(requestId) {
  try {
    const props = PropertiesService.getScriptProperties();
    props.setProperty(requestId, 'DONE');
    console.log('✅ Marked DONE:', requestId);
  } catch (err) {
    console.error('Erreur marquage complétion:', err);
  }
}
function cleanupRequest(requestId) {
  try {
    const props = PropertiesService.getScriptProperties();
    props.deleteProperty(requestId);
    props.deleteProperty(requestId + '_email');
    console.log('🧹 Requête nettoyée:', requestId);
  } catch (err) {
    console.error('Erreur nettoyage:', err);
  }
}

// ---------- التحقق من وجود requestId داخل الشيت ----------
function isRequestInSheet(requestId, storeKey) {
  try {
    const sheet = getOrdersSheet();
    const lastRow = sheet.getLastRow();
    if (lastRow < DATA_START_ROW) return false;
    const idx = getHeaderIndexes(sheet);
    const values = sheet.getRange(DATA_START_ROW, 1, lastRow - DATA_START_ROW + 1, sheet.getLastColumn()).getValues();
    const target = normalizeStoreKey(storeKey);
    return values.some(function(row) {
      return String(row[idx.RequestID] || '').trim() === String(requestId || '').trim() &&
        normalizeStoreKey(row[idx.StoreKey]) === target;
    });
  } catch (err) { console.error('Erreur isRequestInSheet:', err); return false; }
}

// ---------- إدارة الإيميل المرسل ----------
function markEmailAsSent(requestId) {
  try {
    const props = PropertiesService.getScriptProperties();
    props.setProperty(requestId + '_email', 'SENT');
    console.log('📫 Email marqué comme envoyé:', requestId);
  } catch (err) {
    console.error('Erreur marquage email:', err);
  }
}
function isEmailSentForRequest(requestId) {
  try {
    const props = PropertiesService.getScriptProperties();
    const val = props.getProperty(requestId + '_email');
    console.log('🔍 Vérification email:', requestId, '->', val);
    return val === 'SENT';
  } catch (err) {
    console.error('Erreur vérification email:', err);
    return false;
  }
}

// ---------- إرسال إيميل مرة واحدة ----------
function sendSingleEmail(data, orderId, storeEmail, storeName) {
  try {
    const remainingQuota = MailApp.getRemainingDailyQuota();
    console.log('📊 Quota email restant:', remainingQuota);
    if (remainingQuota < 1) return { success: false, message: 'Quota e-mail épuisé' };
    const subject = `🛍️ Nouvelle Commande - ${storeName} - ${orderId}`;
    const body = createEmailBody(data, orderId);
    MailApp.sendEmail({
      to: storeEmail,
      subject: subject,
      htmlBody: body,
      replyTo: data.customerPhone || storeEmail
    });
    console.log('✅ Email envoyé avec succès à:', storeEmail);
    return { success: true, message: 'Email envoyé' };
  } catch (err) {
    console.error('❌ Erreur envoi email:', err);
    return { success: false, message: err.toString() };
  }
}

// ---------- حفظ الطلب في Google Sheet ----------
function saveToSpreadsheet(data, orderId, requestId, storeKey) {
  try {
    const sheet = getOrdersSheet();
    if (isRequestInSheet(requestId, storeKey)) {
      return { success: false, message: 'Duplicate - déjà dans sheet' };
    }

    const idx = getHeaderIndexes(sheet);
    const items = Array.isArray(data.items) ? data.items : [];
    const articlesText = buildArticlesText(items);
    const totalQuantity = items.reduce(function(total, item) {
      return total + (parseInt(item.quantity || 1, 10) || 0);
    }, 0);
    const phone = String(data.customerPhone || '');

    const row = new Array(getOrdersSheetWidth()).fill('');
    row[idx.StoreKey] = storeKey;
    row[idx.Statut] = 'Nouvelle commande';
    row[idx.RequestID] = requestId;
    row[idx['Date et Heure']] = new Date();
    row[idx['ID Commande']] = orderId;
    row[idx['Nom Client']] = data.customerName || '';
    row[idx['Téléphone']] = phone;
    row[idx.Commune] = data.customerCommune || '';
    row[idx.Adresse] = data.customerAddress || '';
    row[idx.Wilaya] = data.wilaya || '';
    row[idx['Type Livraison']] = data.deliveryType === 'desk' ? 'Bureau' : 'Domicile';
    row[idx['Articles Commandés']] = articlesText;
    row[idx['Quantité Totale']] = totalQuantity;
    row[idx['Sous-total']] = Number(data.subtotal || 0);
    row[idx.Remise] = Number(data.discount || 0);
    row[idx['Frais Livraison']] = Number(data.deliveryCost || 0);
    row[idx['Total Général']] = Number(data.total || 0);
    if (idx.OrderData >= 0) row[idx.OrderData] = JSON.stringify(items);
    if (idx.UpdatedAt >= 0) row[idx.UpdatedAt] = new Date();

    const rowNumber = Math.max(sheet.getLastRow() + 1, DATA_START_ROW);
    sheet.getRange(rowNumber, 1, 1, getOrdersSheetWidth()).setValues([row]);
    sheet.getRange(rowNumber, idx['Téléphone'] + 1).setNumberFormat('@').setValue(phone);
    formatOrderRow(sheet, rowNumber);

    return { success: true, row: rowNumber };
  } catch (err) {
    console.error('❌ Erreur sauvegarde Sheet:', err);
    throw err;
  }
}

function buildArticlesText(items) {
  if (!items || items.length === 0) return 'Aucun article';
  return items.map(function(item, index) {
    const quantity = parseInt(item.quantity || 1, 10) || 1;
    const name = item.name || 'Produit';
    const size = item.size || 'N/A';
    const color = item.color || 'N/A';
    const price = Number(item.finalPrice || item.price || 0);
    const total = price * quantity;
    return '🛍️ ' + (index + 1) + '--->: ' + quantity + ' x ' + name + '\n' +
      '   Taille: ' + size + '   |   Couleur: ' + color + '\n' +
      '   Prix: ' + formatNumber(price) + ' DA   |   Total: ' + formatNumber(total) + ' DA';
  }).join('\n\n');
}


// ---------- إنشاء محتوى إيميل ----------
function createEmailBody(data, orderId) {
  const itemsHtml = (data.items || []).map(function(item) {
    const imageHtml = item.image ? `<img src="${item.image}" alt="${item.name || 'Produit'}" style="width:50px;height:50px;object-fit:cover;border-radius:5px;margin-right:8px;">` : '';
    const promoHtml = (item.finalPrice && item.finalPrice !== item.price) ? `<br><small style="color:#FF6B35;">Prix promo: ${formatNumber(item.finalPrice)} DA</small>` : '';
    return `
      <tr>
        <td style="border:1px solid #ddd;padding:8px;">
          <div style="display:flex;align-items:center;">
            ${imageHtml}
            <div>
              <strong>${item.name || 'Non spécifié'}</strong>${promoHtml}
            </div>
          </div>
        </td>
        <td style="border:1px solid #ddd;padding:8px;text-align:center;">${item.quantity || 0}</td>
        <td style="border:1px solid #ddd;padding:8px;text-align:right;">${formatNumber(item.price || 0)} DA</td>
        <td style="border:1px solid #ddd;padding:8px;text-align:right;">${formatNumber((item.finalPrice || item.price || 0) * (item.quantity || 1))} DA</td>
        <td style="border:1px solid #ddd;padding:8px;">${item.size || 'N/A'}</td>
        <td style="border:1px solid #ddd;padding:8px;">
          <div style="display:flex;align-items:center;gap:6px;">
            <div style="width:20px;height:20px;border-radius:50%;background-color:${getColorHex(item.color)};border:1px solid #ddd;"></div>
            ${item.color || 'N/A'}
          </div>
        </td>
      </tr>`;
  }).join('');
  const deliveryType = data.deliveryType === 'desk' ? 'Livraison au bureau' : 'Livraison à domicile';
  const freeDeliveryText = data.isFreeDelivery ? '<span style="color:#06D6A0;font-weight:bold;">OUI (Livraison Gratuite)</span>' : '<span style="color:#FF9E16;">NON</span>';
  return `
  <!DOCTYPE html>
  <html lang="fr">
  <head><meta charset="utf-8"></head>
  <body style="font-family:Arial, sans-serif;color:#333;max-width:800px;margin:0 auto;padding:20px;background:#f9f9f9;">
    <div style="background:linear-gradient(135deg,#4A6CF7,#00D4FF);color:#fff;padding:25px;border-radius:10px;text-align:center;margin-bottom:20px;">
      <h1 style="margin:0;">🎉 NOUVELLE COMMANDE REÇUE 🎉</h1>
      <div style="font-size:18px;margin-top:8px;">${orderId}</div>
    </div>
    <div style="background:#fff;padding:15px;border-radius:8px;margin-bottom:12px;">
      <h3>📋 Informations du Client</h3>
      <p><strong>Nom:</strong> ${data.customerName || 'Non spécifié'}</p>
      <p><strong>Téléphone:</strong> ${data.customerPhone || 'Non spécifié'}</p>
      <p><strong>Adresse:</strong> ${data.customerAddress || 'Non spécifié'} — ${data.customerCommune || ''} — ${data.wilaya || ''}</p>
    </div>
    <div style="background:#fff;padding:15px;border-radius:8px;margin-bottom:12px;">
      <h3>🚚 Livraison</h3>
      <p><strong>Type:</strong> ${deliveryType}</p>
      <p><strong>Frais:</strong> ${formatNumber(data.deliveryCost || 0)} DA</p>
      <p><strong>Livraison gratuite:</strong> ${freeDeliveryText}</p>
    </div>
    <div style="background:#fff;padding:15px;border-radius:8px;margin-bottom:12px;">
      <h3>🛒 Détails des Articles</h3>
      <table style="width:100%;border-collapse:collapse;font-size:14px;">
        <thead>
          <tr>
            <th style="background:#4A6CF7;color:#fff;padding:10px;text-align:left;">Produit</th>
            <th style="background:#4A6CF7;color:#fff;padding:10px;">Quantité</th>
            <th style="background:#4A6CF7;color:#fff;padding:10px;text-align:right;">Prix Unitaire</th>
            <th style="background:#4A6CF7;color:#fff;padding:10px;text-align:right;">Total</th>
            <th style="background:#4A6CF7;color:#fff;padding:10px;">Taille</th>
            <th style="background:#4A6CF7;color:#fff;padding:10px;">Couleur</th>
          </tr>
        </thead>
        <tbody>${itemsHtml}</tbody>
      </table>
    </div>
    <div style="background:linear-gradient(135deg,#fff9e6,#ffe6cc);padding:12px;border-radius:8px;border:2px solid #FF9E16;">
      <p><strong>Sous-total:</strong> ${formatNumber(data.subtotal || 0)} DA</p>
      ${data.discount > 0 ? `<p><strong>Remise:</strong> -${formatNumber(data.discount || 0)} DA</p>` : ''}
      <p><strong>Frais livraison:</strong> ${formatNumber(data.deliveryCost || 0)} DA</p>
      <h3 style="color:#06D6A0;">TOTAL: ${formatNumber(data.total || 0)} DA</h3>
    </div>
    <p style="color:#666;font-size:12px;margin-top:18px;">Email généré automatiquement - ${new Date().toLocaleString('fr-FR')}</p>
  </body>
  </html>`;
}

// ---------- خريطة الألوان ----------
function getColorHex(colorName) {
  const colorMap = {
    "كما في الصورة": "#4A6CF7", "أبيض": "#ffffff", "أسود": "#000000", "رمادي": "#808080",
    "أزرق": "#3498db", "أحمر": "#e74c3c", "أخضر": "#2ecc71", "زهري": "#e84393",
    "بنفسجي": "#9b59b6", "Rouge": "#e74c3c", "Bleu": "#3498db", "Vert": "#2ecc71",
    "Rose": "#e84393", "Violet": "#9b59b6", "Blanc": "#ffffff", "Noir": "#000000", "Gris": "#808080"
  };
  return colorMap[colorName] || "#bdc3c7";
}
function formatNumber(number) {
  try { return new Intl.NumberFormat('fr-FR').format(Number(number || 0)); } catch (e) { return number; }
}

// ---------- اختبار محلي ----------
function testOrderSubmission() {
  const testData = {
    storeKey: 'test.pages.dev',
    storeName: 'TEST STORE',
    customerName: "Jean Dupont", customerPhone: "0550123456", customerAddress: "123 Rue de la République",
    customerCommune: "Alger Centre", wilaya: "Alger", deliveryType: "home", deliveryCost: 600,
    subtotal: 15000, discount: 1500, total: 14100, isFreeDelivery: false,
    items: [
      { name: "Chemise élégante", quantity: 2, price: 5000, finalPrice: 4500, size: "M", color: "Bleu" },
      { name: "Pantalon classique", quantity: 1, price: 6000, finalPrice: 6000, size: "42", color: "Noir" }
    ]
  };
  if (!PropertiesService.getScriptProperties().getProperty(ORDERS_API_SECRET_PROPERTY)) setupOrdersApi();
  return processOrderDirect(testData);
}

// ---------- GET ----------
function doGet(e) {
  return ContentService.createTextOutput(JSON.stringify({
    status: 'active', message: 'Service Google Apps Script opérationnel!',
    timestamp: new Date().toLocaleString('fr-FR'), quota: MailApp.getRemainingDailyQuota()
  })).setMimeType(ContentService.MimeType.JSON);
}
function sendResponse(status, message, extra) {
  var payload = Object.assign({ status: status, message: message }, extra || {});
  return ContentService.createTextOutput(JSON.stringify(payload)).setMimeType(ContentService.MimeType.JSON);
}

// =====================================================================
// StoreMaster — Secure Multi-Tenant Orders API
// =====================================================================
function normalizeStoreKey(value) {
  return String(value || '').trim().toLowerCase()
    .replace(/^https?:\/\//, '').replace(/\/.*$/, '')
    .replace(/^\/+|\/+$/g, '');
}
function isValidOrdersApiSecret(secret) {
  const configured = String(PropertiesService.getScriptProperties().getProperty(ORDERS_API_SECRET_PROPERTY) || '').trim();
  return Boolean(configured && String(secret || '').trim() === configured);
}

const SHEET_HEADERS = [
  'StoreKey','Statut','RequestID','Date et Heure','ID Commande','Nom Client','Téléphone',
  'Commune','Adresse','Wilaya','Type Livraison','Articles Commandés','Quantité Totale',
  'Sous-total','Remise','Frais Livraison','Total Général','OrderData','UpdatedAt','ZR Tracking Number','ZR Statut','ZR Situation','ZR Tracking UpdatedAt','ZR Tracking Mode','ZR Statut Date','ZR Situation Date','ZR Collection Status'
];
const SHEET_WIDTH = SHEET_HEADERS.length;
function getOrdersSheetWidth() { return SHEET_WIDTH; }

function getHeaderIndexes(sheet) {
  const headerRow = HEADER_ROW;
  const lastColumn = Math.max(sheet.getLastColumn(), SHEET_WIDTH);
  const headers = sheet.getRange(headerRow, 1, 1, lastColumn).getValues()[0].map(v => String(v || '').trim());
  const index = {};
  headers.forEach((h, i) => { if (h) index[h] = i; });
  // Safe additive schema migration: append newly introduced tracking metadata columns only.
  ['ZR Tracking Mode','ZR Statut Date','ZR Situation Date','ZR Collection Status'].forEach(h => { if (index[h] === undefined) { const col = sheet.getLastColumn()+1; sheet.getRange(HEADER_ROW,col).setValue(h); index[h]=col-1; } });
  SHEET_HEADERS.forEach(h => { if (!(h in index)) index[h] = -1; });
  return index;
}

function initializeOrdersSheet(sheet) {
  try {
    sheet.clear();
    try { sheet.getRange(TITLE_ROW, 1, 1, sheet.getMaxColumns()).breakApart(); } catch (_) {}
    sheet.getRange(TITLE_ROW, 1, 1, SHEET_WIDTH).merge();
    sheet.getRange(TITLE_ROW, 1).setValue('🛍️ SHOPLIVE — TABLEAU DES COMMANDES')
      .setFontSize(20).setFontWeight('bold').setFontColor('#FFFFFF').setBackground('#1F4E78')
      .setHorizontalAlignment('center').setVerticalAlignment('middle');
    sheet.setRowHeight(TITLE_ROW, 48);
    sheet.getRange(HEADER_ROW, 1, 1, SHEET_WIDTH).setValues([SHEET_HEADERS]);
    formatHeader(sheet);
    setColumnWidths(sheet);
    sheet.setFrozenRows(HEADER_ROW);
  } catch (err) { console.error('Erreur initializeOrdersSheet:', err); throw err; }
}

function ensureOrderSheetSchema(sheet) {
  if (sheet.getLastRow() === 0) { initializeOrdersSheet(sheet); return; }

  const maxCols = Math.max(sheet.getLastColumn(), SHEET_WIDTH);
  const row2 = sheet.getRange(HEADER_ROW, 1, 1, maxCols).getValues()[0].map(v => String(v || '').trim());
  const row1 = sheet.getRange(TITLE_ROW, 1, 1, maxCols).getValues()[0].map(v => String(v || '').trim());

  // 1) Existing original structure with headers on ROW 1 (as in the current sheet).
  // We migrate it safely to the multi-tenant structure without losing existing orders.
  if (row1[0] === 'Statut' && row1[1] === 'RequestID') {
    const oldHeaders = row1.slice(0, sheet.getLastColumn());
    const oldLastRow = sheet.getLastRow();
    const oldData = oldLastRow >= 2 ? sheet.getRange(2, 1, oldLastRow - 1, oldHeaders.length).getValues() : [];
    const oldIndex = {};
    oldHeaders.forEach((h, i) => { if (h) oldIndex[h] = i; });
    const val = (r, h) => oldIndex[h] === undefined ? '' : r[oldIndex[h]];
    const migrated = oldData.map(r => {
      const out = new Array(SHEET_WIDTH).fill('');
      // Existing historical rows do not have a reliable store identity.
      // Keep StoreKey blank rather than assigning them to the wrong store.
      out[0] = '';
      out[1] = val(r, 'Statut') || 'En attente';
      out[2] = val(r, 'RequestID');
      out[3] = val(r, 'Date et Heure');
      out[4] = val(r, 'ID Commande');
      out[5] = val(r, 'Nom Client');
      out[6] = val(r, 'Téléphone');
      out[7] = val(r, 'Commune');
      out[8] = val(r, 'Adresse');
      out[9] = val(r, 'Wilaya');
      out[10] = val(r, 'Type Livraison');
      out[11] = val(r, 'Articles Commandés');
      out[12] = val(r, 'Quantité Totale');
      out[13] = val(r, 'Sous-total');
      out[14] = val(r, 'Remise');
      out[15] = val(r, 'Frais Livraison');
      out[16] = val(r, 'Total Général');
      out[17] = '';
      return out;
    }).filter(r => String(r[2] || '').trim() !== '');
    sheet.clear();
    initializeOrdersSheet(sheet);
    if (migrated.length) sheet.getRange(DATA_START_ROW, 1, migrated.length, SHEET_WIDTH).setValues(migrated);
    for (let i = 0; i < migrated.length; i++) formatOrderRow(sheet, DATA_START_ROW + i);
    return;
  }
  // 2) Original SHOPLIVE structure with title row 1 + headers row 2, 16 columns.
  if (row2[0] === 'Statut' && row2[1] === 'RequestID') {
    sheet.insertColumnBefore(1);
    sheet.getRange(HEADER_ROW, 1).setValue('StoreKey');
    sheet.insertColumnAfter(sheet.getLastColumn());
    sheet.getRange(HEADER_ROW, SHEET_WIDTH).setValue('OrderData');
  }
  // 3) Previous Multi-Tenant structure: headers on row 1.
  else if (row1[0] === 'StoreKey' && row1[1] === 'RequestID') {
    const oldHeaders = row1.slice(0, sheet.getLastColumn());
    const oldLastRow = sheet.getLastRow();
    const oldData = oldLastRow >= 2 ? sheet.getRange(2, 1, oldLastRow - 1, oldHeaders.length).getValues() : [];
    const oldIndex = {};
    oldHeaders.forEach((h, i) => { if (h) oldIndex[h] = i; });
    const val = (r, h) => oldIndex[h] === undefined ? '' : r[oldIndex[h]];
    const migrated = oldData.map(r => {
      const out = new Array(SHEET_WIDTH).fill('');
      out[0] = val(r, 'StoreKey');
      out[1] = val(r, 'Statut') || 'En attente';
      out[2] = val(r, 'RequestID');
      out[3] = val(r, 'Date et Heure');
      out[4] = val(r, 'ID Commande');
      out[5] = val(r, 'Nom Client');
      out[6] = val(r, 'Téléphone');
      out[7] = val(r, 'Commune');
      out[8] = val(r, 'Adresse');
      out[9] = val(r, 'Wilaya');
      out[10] = val(r, 'Type Livraison');
      out[11] = val(r, 'Articles Commandés');
      out[12] = val(r, 'Quantité Totale');
      out[13] = val(r, 'Sous-total');
      out[14] = val(r, 'Remise');
      out[15] = val(r, 'Frais Livraison');
      out[16] = val(r, 'Total Général');
      out[17] = val(r, 'OrderData');
      return out;
    }).filter(r => String(r[2] || '').trim() !== '');
    sheet.clear();
    initializeOrdersSheet(sheet);
    if (migrated.length) sheet.getRange(DATA_START_ROW, 1, migrated.length, SHEET_WIDTH).setValues(migrated);
    for (let i = 0; i < migrated.length; i++) formatOrderRow(sheet, DATA_START_ROW + i);
    return;
  }
  // 3) Unknown but empty-ish sheet.
  else if (row2[0] !== 'StoreKey' || row2[1] !== 'Statut') {
    if (sheet.getLastRow() <= 1) { initializeOrdersSheet(sheet); return; }
    throw new Error('Structure de la feuille Commandes non reconnue');
  }

  // Ensure the hidden technical OrderData column exists.
  const headersNow = sheet.getRange(HEADER_ROW, 1, 1, Math.max(sheet.getLastColumn(), SHEET_WIDTH)).getValues()[0].map(v => String(v || '').trim());
  if (headersNow.indexOf('OrderData') === -1) {
    sheet.insertColumnAfter(sheet.getLastColumn());
  }
  // V8.3: technical modification timestamp used by the smart client cache.
  let headersAfterOrderData = sheet.getRange(HEADER_ROW, 1, 1, Math.max(sheet.getLastColumn(), SHEET_WIDTH)).getValues()[0].map(v => String(v || '').trim());
  if (headersAfterOrderData.indexOf('UpdatedAt') === -1) {
    sheet.insertColumnAfter(sheet.getLastColumn());
  }
  // Normalize expected headers/positions.
  SHEET_HEADERS.forEach((h, i) => sheet.getRange(HEADER_ROW, i + 1).setValue(h));

  // Backfill legacy rows once: UpdatedAt falls back to the original order date.
  try {
    const lastData = sheet.getLastRow();
    const updCol = SHEET_HEADERS.indexOf('UpdatedAt') + 1;
    const dateCol = SHEET_HEADERS.indexOf('Date et Heure') + 1;
    if (lastData >= DATA_START_ROW && updCol > 0 && dateCol > 0) {
      const upd = sheet.getRange(DATA_START_ROW, updCol, lastData - DATA_START_ROW + 1, 1).getValues();
      const dates = sheet.getRange(DATA_START_ROW, dateCol, lastData - DATA_START_ROW + 1, 1).getValues();
      let dirty = false;
      for (let i=0;i<upd.length;i++) { if (!upd[i][0] && dates[i][0]) { upd[i][0] = dates[i][0]; dirty = true; } }
      if (dirty) sheet.getRange(DATA_START_ROW, updCol, upd.length, 1).setValues(upd);
    }
  } catch (e) { console.warn('UpdatedAt backfill:', e); }

  // Rebuild the title merge so adding StoreKey/OrderData never leaves a broken title range.
  try { sheet.getRange(TITLE_ROW, 1, 1, sheet.getMaxColumns()).breakApart(); } catch (_) {}
  try { sheet.getRange(TITLE_ROW, 1, 1, SHEET_WIDTH).merge(); } catch (_) {}
  sheet.getRange(TITLE_ROW, 1).setValue('🛍️ SHOPLIVE — TABLEAU DES COMMANDES')
    .setFontSize(20).setFontWeight('bold').setFontColor('#FFFFFF').setBackground('#1F4E78')
    .setHorizontalAlignment('center').setVerticalAlignment('middle');
  sheet.setRowHeight(TITLE_ROW, 48);
  formatHeader(sheet);
  setColumnWidths(sheet);
  sheet.setFrozenRows(HEADER_ROW);
  addStatusValidationToSheet(sheet);
}
function addStatusValidationToSheet(sheet) {
  const idx = getHeaderIndexes(sheet);
  if (idx.Statut < 0) return;
  const lastRow = sheet.getLastRow();
  if (lastRow < DATA_START_ROW) return;
  const rule = SpreadsheetApp.newDataValidation().requireValueInList(ORDER_STATUSES, true).setAllowInvalid(false).build();
  sheet.getRange(DATA_START_ROW, idx.Statut + 1, lastRow - DATA_START_ROW + 1, 1).setDataValidation(rule);
}
function addStatusDropdown(sheet, row) {
  const idx = getHeaderIndexes(sheet);
  const cell = sheet.getRange(row, idx.Statut + 1);
  const rule = SpreadsheetApp.newDataValidation().requireValueInList(ORDER_STATUSES, true).setAllowInvalid(false).build();
  cell.setDataValidation(rule);
  if (!cell.getValue()) cell.setValue('Nouvelle commande');
  applyStatusColor(sheet, row);
}
function applyStatusColor(sheet, row) {
  const idx = getHeaderIndexes(sheet);
  const cell = sheet.getRange(row, idx.Statut + 1);
  const status = String(cell.getValue() || '').trim();
  cell.setFontWeight('bold').setHorizontalAlignment('center').setVerticalAlignment('middle');
  if (status === 'Nouvelle commande') cell.setBackground('#DDEBF7').setFontColor('#1F4E78');
  else if (status === 'Confirmée') cell.setBackground('#D9EAD3').setFontColor('#274E13');
  else if (status === 'En cours de livraison') cell.setBackground('#CFE2F3').setFontColor('#073763');
  else if (status === 'Livrée') cell.setBackground('#B6D7A8').setFontColor('#1B4332');
  else if (status === 'Retour') cell.setBackground('#F4CCCC').setFontColor('#990000');
  else cell.setBackground('#FFF2CC').setFontColor('#7F6000');
}
function formatHeader(sheet) {
  sheet.getRange(HEADER_ROW, 1, 1, SHEET_WIDTH).setBackground('#2F75B5').setFontColor('#FFFFFF')
    .setFontWeight('bold').setFontSize(11).setHorizontalAlignment('center').setVerticalAlignment('middle')
    .setWrap(true).setBorder(true,true,true,true,true,true,'#FFD966',SpreadsheetApp.BorderStyle.SOLID);
  sheet.setRowHeight(HEADER_ROW, 38);
}
function setColumnWidths(sheet) {
  const widths = {1:150,2:150,3:145,4:145,5:155,6:150,7:125,8:125,9:190,10:110,11:140,12:390,13:105,14:120,15:110,16:125,17:130,18:40,19:145};
  Object.keys(widths).forEach(c => sheet.setColumnWidth(Number(c), widths[c]));
}
function formatOrderRow(sheet, row) {
  try {
    const idx = getHeaderIndexes(sheet);
    
    // 1. تطبيق التنسيق العام وتمرير خيار CLIP بدلاً من setWrap(true)
    sheet.getRange(row, 1, 1, SHEET_WIDTH)
      .setVerticalAlignment('middle')
      .setWrapStrategy(SpreadsheetApp.WrapStrategy.CLIP)
      .setBorder(true, true, true, true, true, true, '#FFD966', SpreadsheetApp.BorderStyle.SOLID);
      
    addStatusDropdown(sheet, row);
    
    sheet.getRange(row, idx['Téléphone'] + 1).setNumberFormat('@').setHorizontalAlignment('center');
    sheet.getRange(row, idx['Date et Heure'] + 1).setNumberFormat('dd/MM/yyyy HH:mm').setHorizontalAlignment('center');
    sheet.getRange(row, idx['Quantité Totale'] + 1).setNumberFormat('0').setHorizontalAlignment('center');
    
    [idx['Sous-total'] + 1, idx.Remise + 1, idx['Frais Livraison'] + 1, idx['Total Général'] + 1].forEach(c => {
      sheet.getRange(row, c).setNumberFormat('#,##0 "DA"').setHorizontalAlignment('right');
    });
    
    sheet.getRange(row, idx['ID Commande'] + 1).setFontWeight('bold').setHorizontalAlignment('center');
    
    // 2. ضمان عدم تفاف النص في خلية المنتجات لكي لا يرتفع الصف
    sheet.getRange(row, idx['Articles Commandés'] + 1)
      .setWrapStrategy(SpreadsheetApp.WrapStrategy.CLIP)
      .setVerticalAlignment('middle');
      
    sheet.getRange(row, idx.OrderData + 1).setFontColor('#FFFFFF').setBackground('#FFFFFF');
    
    // 3. تعيين الارتفاع الثابت للصف
    sheet.setRowHeight(row, 27);
    
  } catch(err) { 
    console.error('Erreur formatOrderRow:', err); 
  }
}
function getOrdersSheet() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);

  // استعمال الورقة الموجودة حتى لو كان اسمها "commandes" بحروف صغيرة.
  let sheet = ss.getSheetByName(SHEET_NAME);

  if (!sheet) {
    const wanted = String(SHEET_NAME).trim().toLowerCase();
    const sheets = ss.getSheets();
    for (let i = 0; i < sheets.length; i++) {
      if (String(sheets[i].getName()).trim().toLowerCase() === wanted) {
        sheet = sheets[i];
        break;
      }
    }
  }

  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
  }

  ensureOrderSheetSchema(sheet);
  return sheet;
}

// قراءة الطلبات فقط: لا تعيد بناء/تنسيق مخطط ورقة الطلبات في كل طلب Analytics.
function getOrdersSheetReadOnly_() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    const wanted = String(SHEET_NAME).trim().toLowerCase();
    const sheets = ss.getSheets();
    for (let i = 0; i < sheets.length; i++) {
      if (String(sheets[i].getName()).trim().toLowerCase() === wanted) { sheet = sheets[i]; break; }
    }
  }
  return sheet || null;
}

function processOrderDirect(data) {
  const storeKey = normalizeStoreKey(data.storeKey);
  if (!storeKey) throw new Error('StoreKey obligatoire');
  const requestId = generateRequestId(data, storeKey);
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    if (isRequestInSheet(requestId, storeKey)) return { success: true, message: 'Commande déjà enregistrée', requestId };
    const orderId = generateOrderId();
    saveToSpreadsheet(data, orderId, requestId, storeKey);

    // Same server-side purchase reconciliation for the direct admin/API path.
    // The lock is already held by processOrderDirect().
    recordPurchaseForSavedOrderUnlocked_(data, orderId, requestId, storeKey);

    if (!isEmailSentForRequest(requestId)) {
      const emailResult = sendSingleEmail(data, orderId, STORE_EMAIL, data.storeName || STORE_NAME);
      if (emailResult.success) markEmailAsSent(requestId);
    }
    markRequestAsCompleted(requestId);
    return { success: true, orderId, requestId, storeKey };
  } finally { try { lock.releaseLock(); } catch (_) {} }
}

// =====================================================================
// ARCHIVAGE AUTOMATIQUE — 30 jours actifs / 90 jours rétention totale
// =====================================================================
function getArchiveSheet() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  let sheet = ss.getSheetByName(ARCHIVE_SHEET_NAME);
  if (!sheet) sheet = ss.insertSheet(ARCHIVE_SHEET_NAME);
  ensureArchiveSheetSchema(sheet);
  return sheet;
}

function ensureArchiveSheetSchema(sheet) {
  const headers = SHEET_HEADERS.concat(['ArchivedAt']);
  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, headers.length).merge();
    sheet.getRange(1, 1).setValue('📦 SHOPLIVE — ARCHIVE DES COMMANDES')
      .setFontSize(18).setFontWeight('bold').setFontColor('#FFFFFF').setBackground('#674EA7')
      .setHorizontalAlignment('center');
    sheet.setRowHeight(1, 44);
    sheet.getRange(2, 1, 1, headers.length).setValues([headers]);
    sheet.getRange(2, 1, 1, headers.length).setBackground('#8E7CC3').setFontColor('#FFFFFF')
      .setFontWeight('bold').setHorizontalAlignment('center').setWrap(true);
    sheet.setFrozenRows(2);
    const widths = [150,150,145,145,155,150,125,125,190,110,140,390,105,120,110,125,130,40,145,145];
    widths.forEach((w,i)=>sheet.setColumnWidth(i+1,w));
  } else {
    const current = sheet.getRange(2,1,1,Math.max(sheet.getLastColumn(),headers.length)).getValues()[0].map(v=>String(v||'').trim());
    headers.forEach((h,i)=>sheet.getRange(2,i+1).setValue(h));
    if (current[19] !== 'ArchivedAt') sheet.getRange(2,20).setValue('ArchivedAt');
    try { sheet.getRange(1,1,1,sheet.getMaxColumns()).breakApart(); } catch (_) {}
    try { sheet.getRange(1,1,1,headers.length).merge(); } catch (_) {}
    sheet.getRange(1,1).setValue('📦 SHOPLIVE — ARCHIVE DES COMMANDES')
      .setFontSize(18).setFontWeight('bold').setFontColor('#FFFFFF').setBackground('#674EA7')
      .setHorizontalAlignment('center');
    sheet.setFrozenRows(2);
  }
}

function parseArchiveDate(value) {
  if (value instanceof Date && !isNaN(value.getTime())) return value;
  return parseOrderDate(value);
}

function archiveAgeDays(date) {
  if (!date) return null;
  return Math.floor((Date.now() - date.getTime()) / 86400000);
}

function archiveOrderRowExists(archiveSheet, orderId, storeKey) {
  if (!orderId) return false;
  const last = archiveSheet.getLastRow();
  if (last < ARCHIVE_DATA_START_ROW) return false;
  const values = archiveSheet.getRange(ARCHIVE_DATA_START_ROW,1,last-ARCHIVE_DATA_START_ROW+1,Math.max(archiveSheet.getLastColumn(),20)).getValues();
  return values.some(r => String(r[4]||'').trim() === String(orderId).trim() && normalizeStoreKey(r[0]) === normalizeStoreKey(storeKey));
}

function archiveOrdersDaily() {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const active = getOrdersSheet();
    const archive = getArchiveSheet();
    const idx = getHeaderIndexes(active);
    const last = active.getLastRow();
    let moved = 0, deletedActive = 0, deletedArchive = 0;

    if (last >= DATA_START_ROW) {
      const width = Math.max(active.getLastColumn(), SHEET_WIDTH);
      const values = active.getRange(DATA_START_ROW,1,last-DATA_START_ROW+1,width).getValues();
      const rowsToDelete = [];
      const archiveRows = [];
      const now = new Date();
      // تحميل مفاتيح الأرشيف مرة واحدة بدلاً من البحث داخل الورقة لكل طلب.
      const archiveKeys = new Set();
      const archiveLastForKeys = archive.getLastRow();
      if (archiveLastForKeys >= ARCHIVE_DATA_START_ROW) {
        const keyValues = archive.getRange(ARCHIVE_DATA_START_ROW,1,archiveLastForKeys-ARCHIVE_DATA_START_ROW+1,5).getValues();
        keyValues.forEach(r => {
          const sk=normalizeStoreKey(r[0]), oid=String(r[4]||'').trim();
          if (sk && oid) archiveKeys.add(sk+'|'+oid);
        });
      }

      values.forEach((row, offset) => {
        const orderDate = parseArchiveDate(row[idx['Date et Heure']]);
        const age = archiveAgeDays(orderDate);
        if (age === null || age < ACTIVE_DAYS) return;
        const orderId = String(row[idx['ID Commande']] || '').trim();
        const storeKey = normalizeStoreKey(row[idx.StoreKey]);
        const rowNumber = DATA_START_ROW + offset;

        // Au-delà de 90 jours, le système supprime définitivement l'enregistrement actif.
        if (age >= FINAL_RETENTION_DAYS) {
          rowsToDelete.push(rowNumber);
          deletedActive++;
          return;
        }

        const archiveKey = storeKey + '|' + orderId;
        if (!orderId || archiveKeys.has(archiveKey)) {
          rowsToDelete.push(rowNumber);
          if (orderId) moved++;
          return;
        }

        const out = new Array(20).fill('');
        for (let i=0;i<SHEET_WIDTH;i++) out[i] = row[i] === undefined ? '' : row[i];
        out[19] = now;
        archiveRows.push(out);
        archiveKeys.add(archiveKey);
        rowsToDelete.push(rowNumber);
        moved++;
      });

      if (archiveRows.length) {
        const start = Math.max(archive.getLastRow()+1, ARCHIVE_DATA_START_ROW);
        archive.getRange(start,1,archiveRows.length,20).setValues(archiveRows);
        archive.getRange(start,4,archiveRows.length,1).setNumberFormat('dd/MM/yyyy HH:mm');
        archive.getRange(start,20,archiveRows.length,1).setNumberFormat('dd/MM/yyyy HH:mm');
      }

      // Suppression en remontant pour ne pas décaler les lignes.
      rowsToDelete.sort((a,b)=>b-a).forEach(r=>active.deleteRow(r));
    }

    // Purge définitive de l'archive au-delà de 90 jours depuis la date originale de la commande.
    const alast = archive.getLastRow();
    if (alast >= ARCHIVE_DATA_START_ROW) {
      const avalues = archive.getRange(ARCHIVE_DATA_START_ROW,1,alast-ARCHIVE_DATA_START_ROW+1,20).getValues();
      const toDelete = [];
      const dateIdx = SHEET_HEADERS.indexOf('Date et Heure');
      avalues.forEach((row,i)=>{
        const d = parseArchiveDate(row[dateIdx]);
        const age = archiveAgeDays(d);
        if (age !== null && age >= FINAL_RETENTION_DAYS) toDelete.push(ARCHIVE_DATA_START_ROW+i);
      });
      toDelete.sort((a,b)=>b-a).forEach(r=>archive.deleteRow(r));
      deletedArchive = toDelete.length;
    }

    return {success:true,moved,deletedActive,deletedArchive,activeDays:ACTIVE_DAYS,finalRetentionDays:FINAL_RETENTION_DAYS};
  } finally {
    try { lock.releaseLock(); } catch (_) {}
  }
}

function setupArchiveSystem() {
  getArchiveSheet();
  const triggers = ScriptApp.getProjectTriggers();
  triggers.forEach(t => { if (t.getHandlerFunction() === 'archiveOrdersDaily') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('archiveOrdersDaily').timeBased().everyDays(1).atHour(2).create();
  return {success:true,message:'Archivage automatique configuré: 30 jours actifs, suppression définitive à 90 jours.'};
}

function apiListArchive(body) {
  const storeKey = normalizeStoreKey(body.storeKey);
  if (!storeKey) throw new Error('StoreKey obligatoire');
  const page = Math.max(1, Number(body.page) || 1);
  const pageSize = Math.min(100, Math.max(10, Number(body.pageSize) || 50));
  const sheet = getArchiveSheet();
  const last = sheet.getLastRow();
  const filters = body.filters || {};
  const matches = [];
  if (last >= ARCHIVE_DATA_START_ROW) {
    const values = sheet.getRange(ARCHIVE_DATA_START_ROW,1,last-ARCHIVE_DATA_START_ROW+1,19).getValues();
    values.forEach((row,n)=>{
      if (normalizeStoreKey(row[0]) !== storeKey) return;
      const idx = getHeaderIndexesForHeaders(SHEET_HEADERS.concat(['ArchivedAt']));
      const order = rowToOrder(row, idx, n + ARCHIVE_DATA_START_ROW);
      if (matchesOrderFilters(order, filters)) matches.push(order);
    });
  }
  matches.sort((a,b)=>(parseOrderDate(b.timestamp)?.getTime()||0)-(parseOrderDate(a.timestamp)?.getTime()||0));
  const total = matches.length;
  const start=(page-1)*pageSize;
  return {success:true,orders:matches.slice(start,start+pageSize),total,page,pageSize,totalPages:Math.max(1,Math.ceil(total/pageSize))};
}

function getHeaderIndexesForHeaders(headers) {
  const idx={};
  headers.forEach((h,i)=>idx[h]=i);
  return idx;
}

function apiExportArchive(body) {
  const storeKey = normalizeStoreKey(body.storeKey);
  if (!storeKey) throw new Error('StoreKey obligatoire');
  const sheet = getArchiveSheet();
  const last = sheet.getLastRow();
  const filters = body.filters || {};
  const idx = getHeaderIndexesForHeaders(SHEET_HEADERS.concat(['ArchivedAt']));
  const rows = [];
  if (last >= ARCHIVE_DATA_START_ROW) {
    const values = sheet.getRange(ARCHIVE_DATA_START_ROW,1,last-ARCHIVE_DATA_START_ROW+1,19).getValues();
    values.forEach((row,n)=>{
      if (normalizeStoreKey(row[0]) !== storeKey) return;
      const order=rowToOrder(row,idx,n+ARCHIVE_DATA_START_ROW);
      if (matchesOrderFilters(order,filters)) rows.push(row);
    });
  }
  const headers = SHEET_HEADERS.concat(['ArchivedAt']);
  const escCsv = v => '"' + String(v instanceof Date ? Utilities.formatDate(v, Session.getScriptTimeZone(), 'dd/MM/yyyy HH:mm') : (v ?? '')).replace(/"/g,'""') + '"';
  const csv = [headers.map(escCsv).join(';')].concat(rows.map(r=>r.map(escCsv).join(';'))).join('\r\n');
  return {success:true,filename:'Archive_Commandes_'+Utilities.formatDate(new Date(),Session.getScriptTimeZone(),'yyyyMMdd_HHmm')+'.csv',csv,count:rows.length};
}

function apiListOrders(body) {
  const storeKey = normalizeStoreKey(body.storeKey);
  if (!storeKey) throw new Error('StoreKey obligatoire');

  const page = Math.max(1, Number(body.page) || 1);
  const pageSize = Math.min(100, Math.max(10, Number(body.pageSize) || 50));

  const sheet = getOrdersSheetReadOnly_();
  if (!sheet) return {success:true,orders:[],total:0,page,pageSize,totalPages:1,stats:buildOrderStats([])};
  const idx = getHeaderIndexes(sheet);
  const lastRow = sheet.getLastRow();
  const orders = [];

  // الطلبات النشطة فقط: آخر 30 يوماً، ما لم يحدد المدير فترة يدوياً.
  const filters = Object.assign({}, body.filters || {});
  const activeFrom = new Date();
  activeFrom.setHours(0,0,0,0);
  activeFrom.setDate(activeFrom.getDate() - ACTIVE_DAYS);
  const activeFromText = Utilities.formatDate(activeFrom, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  const todayText = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
  // حتى مع فلترة يدوية لا نسمح لقسم الطلبات النشطة بعرض ما قبل 30 يوماً.
  if (!filters.dateFrom || String(filters.dateFrom) < activeFromText) filters.dateFrom = activeFromText;
  if (!filters.dateTo || String(filters.dateTo) > todayText) filters.dateTo = todayText;

  if (lastRow >= DATA_START_ROW) {
    const values = sheet.getRange(
      DATA_START_ROW, 1,
      lastRow - DATA_START_ROW + 1,
      Math.max(SHEET_WIDTH, sheet.getLastColumn())
    ).getValues();

    values.forEach((row, n) => {
      if (normalizeStoreKey(row[idx.StoreKey]) !== storeKey) return;
      const order = rowToOrder(row, idx, n + DATA_START_ROW);
      if (matchesOrderFilters(order, filters)) orders.push(order);
    });
  }

  orders.sort((a, b) =>
    (parseOrderDate(b.timestamp)?.getTime() || 0) -
    (parseOrderDate(a.timestamp)?.getTime() || 0)
  );

  const total = orders.length;
  const start = (page - 1) * pageSize;
  const pagedOrders = orders.slice(start, start + pageSize);

  return {
    success: true,
    orders: pagedOrders,
    total,
    page,
    pageSize,
    totalPages: Math.max(1, Math.ceil(total / pageSize)),
    stats: buildOrderStats(orders)
  };
}

function apiSyncOrders(body) {
  const storeKey = normalizeStoreKey(body.storeKey);
  if (!storeKey) throw new Error('StoreKey obligatoire');
  const since = String(body.since || '').trim();
  const limit = Math.min(500, Math.max(1, Number(body.limit) || 200));
  const sinceDate = since ? new Date(since) : new Date(0);
  const sheet = getOrdersSheet();
  const idx = getHeaderIndexes(sheet);
  const lastRow = sheet.getLastRow();
  const changed = [];
  if (lastRow >= DATA_START_ROW) {
    const values = sheet.getRange(DATA_START_ROW,1,lastRow-DATA_START_ROW+1,sheet.getLastColumn()).getValues();
    values.forEach((row,n)=>{
      if (normalizeStoreKey(row[idx.StoreKey]) !== storeKey) return;
      const updated = idx.UpdatedAt >= 0 && row[idx.UpdatedAt] instanceof Date ? row[idx.UpdatedAt] : row[idx['Date et Heure']];
      if (!(updated instanceof Date)) return;
      if (updated.getTime() > sinceDate.getTime()) changed.push(rowToOrder(row,idx,n+DATA_START_ROW));
    });
  }
  changed.sort((a,b)=>(new Date(b.updatedAt||b.timestamp).getTime()||0)-(new Date(a.updatedAt||a.timestamp).getTime()||0));
  const serverTime = new Date().toISOString();
  return {success:true,orders:changed.slice(0,limit),hasMore:changed.length>limit,serverTime,since};
}

function apiGetOrder(body) {
  const storeKey = normalizeStoreKey(body.storeKey), orderId = String(body.orderId || '').trim();
  if (!storeKey || !orderId) throw new Error('storeKey et orderId obligatoires');
  const sheet = getOrdersSheet(), idx = getHeaderIndexes(sheet), lastRow = sheet.getLastRow();
  if (lastRow < DATA_START_ROW) return { success:false, error:'Commande introuvable' };
  const values = sheet.getRange(DATA_START_ROW,1,lastRow-DATA_START_ROW+1,sheet.getLastColumn()).getValues();
  for (let i=0;i<values.length;i++) {
    if (normalizeStoreKey(values[i][idx.StoreKey]) === storeKey && String(values[i][idx['ID Commande']] || '') === orderId) return { success:true, order:rowToOrder(values[i],idx,i+DATA_START_ROW) };
  }
  return { success:false, error:'Commande introuvable' };
}
// Convertit les libellés réels de ZR Express vers les statuts commerciaux StoreMaster.
// Les libellés inconnus ne modifient PAS le statut commercial.
function mapZrStatusToStoreMaster_(zrStatut) {
  // ZR may return labels with spaces, underscores or hyphens (e.g. sortie_en_livraison).
  // Normalize separators before matching; accents are removed for stable matching.
  const raw = String(zrStatut || '')
    .toLowerCase()
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/[_-]+/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();

  if (!raw) return null;

  if (/^(commande recue|order received|created)$/.test(raw)) return 'Nouvelle commande';
  if (/^(pret a expedier|ready to dispatch|en attente|pending|en preparation|non expedie)$/.test(raw)) return 'En attente';
  if (/^(confirmee au bureau|confirmee|confirme|prise en charge|ramasse|collecte|expedie|expediee|shipped|picked up)$/.test(raw)) return 'Confirmée';
  if (/(vers wilaya|dispatch dans la meme wilaya|sortie en livraison|en cours de livraison|en livraison|out for delivery|delivery in progress|livraison en cours)/.test(raw)) return 'En cours de livraison';
  if (/^(livre|livree|delivre|distribue|delivered|delivered to customer|encaisse|recouvre)$/.test(raw)) return 'Livrée';
  if (/(^retour$|retourne|returned|return to sender)/.test(raw)) return 'Retour';

  return null;
}

function apiUpdateZrTracking(body) {
  const storeKey = normalizeStoreKey(body.storeKey);
  const orderId = String(body.orderId || '').trim();
  if (!storeKey || !orderId) throw new Error('storeKey et orderId obligatoires');
  const sheet = getOrdersSheet(), idx = getHeaderIndexes(sheet), lastRow = sheet.getLastRow();
  if (lastRow < DATA_START_ROW) return { success:false, error:'Commande introuvable' };
  const values = sheet.getRange(DATA_START_ROW,1,lastRow-DATA_START_ROW+1,sheet.getLastColumn()).getValues();
  for (let i=0;i<values.length;i++) {
    const row = values[i];
    if (normalizeStoreKey(row[idx.StoreKey]) === storeKey && String(row[idx['ID Commande']] || '') === orderId) {
      const rowNumber = DATA_START_ROW+i;
      const trackingNumber = String(body.trackingNumber || '');
      const zrStatut = String(body.zrStatut || '');
      const zrSituation = String(body.zrSituation || '');
      const trackingMode = String(body.trackingMode || 'manual').toLowerCase() === 'auto' ? 'auto' : 'manual';
      const checkedAt = body.trackingUpdatedAt ? new Date(body.trackingUpdatedAt) : new Date();
      if (!Number.isFinite(checkedAt.getTime())) throw new Error('تاريخ تحديث التتبع غير صالح');
      const zrStatutDate = body.zrStatutDate ? new Date(body.zrStatutDate) : null;
      const zrSituationDate = body.zrSituationDate ? new Date(body.zrSituationDate) : null;
      if (zrStatutDate && !Number.isFinite(zrStatutDate.getTime())) throw new Error('تاريخ Statut من ZR غير صالح');
      if (zrSituationDate && !Number.isFinite(zrSituationDate.getTime())) throw new Error('تاريخ Situation من ZR غير صالح');
      const collectionStatus = String(body.collectionStatus || '');
      const fields = [
        ['ZR Tracking Number', trackingNumber], ['ZR Statut', zrStatut], ['ZR Situation', zrSituation],
        ['ZR Tracking UpdatedAt', checkedAt], ['ZR Tracking Mode', trackingMode],
        ['ZR Statut Date', zrStatutDate], ['ZR Situation Date', zrSituationDate],
        ['ZR Collection Status', collectionStatus]
      ];
      fields.forEach(([name,value]) => {
        if (idx[name] < 0 || value === null || value === undefined) return;
        // Situation must be overwritten even when the provider returns an empty value,
        // otherwise an old value (e.g. 'Ne répond pas 1') remains in Google Sheets.
        if (name === 'ZR Situation' || value !== '') {
          sheet.getRange(rowNumber,idx[name]+1).setValue(value);
        }
      });
      // Only the provider's Statut determines the commercial status. Situation and collection are separate facts.
      const mappedStatus = mapZrStatusToStoreMaster_(zrStatut);
      let statusUpdated = false;
      if (mappedStatus && idx.Statut >= 0) {
        sheet.getRange(rowNumber,idx.Statut+1).setValue(mappedStatus);
        if (idx.UpdatedAt >= 0) sheet.getRange(rowNumber,idx.UpdatedAt+1).setValue(checkedAt);
        applyStatusColor(sheet,rowNumber);
        statusUpdated = true;
      }
      SpreadsheetApp.flush();
      return {success:true,orderId,trackingNumber,zrStatut,zrSituation,trackingUpdatedAt:checkedAt.toISOString(),zrStatutDate:zrStatutDate?.toISOString()||null,zrSituationDate:zrSituationDate?.toISOString()||null,trackingMode,statusUpdated,commercialStatus:mappedStatus,carrierFieldsSaved:true};
    }
  }
  return {success:false,error:'Commande introuvable'};
}


function apiReassignOrderCustomer(body) {
  const storeKey = normalizeStoreKey(body.storeKey);
  const orderId = String(body.orderId || '').trim();
  const c = body.customer || {};
  const name = String(c.customerName || '').trim();
  const phone = String(c.customerPhone || '').replace(/\s+/g, '').trim();
  const wilaya = String(c.wilaya || '').trim();
  const commune = String(c.customerCommune || '').trim();
  const address = String(c.customerAddress || '').trim();
  const deliveryType = String(c.deliveryType || '').trim();
  if (!storeKey || !orderId) throw new Error('معرّف الطلبية غير مكتمل');
  if (!name || !phone || !wilaya || !commune || !address) throw new Error('يرجى إدخال جميع بيانات الزبون الجديد');
  if (!/^(0[567]\d{8}|\+213[567]\d{8})$/.test(phone)) throw new Error('رقم الهاتف غير صالح');

  const sheet = getOrdersSheet();
  const idx = getHeaderIndexes(sheet);
  const lastCol = sheet.getLastColumn();
  const headerRow = Math.max(1, DATA_START_ROW - 1);
  const headers = sheet.getRange(headerRow, 1, 1, lastCol).getDisplayValues()[0];
  let auditCol = headers.findIndex(h => String(h).trim() === 'Historique Réaffectation') + 1;
  if (!auditCol) {
    auditCol = lastCol + 1;
    sheet.getRange(headerRow, auditCol).setValue('Historique Réaffectation');
  }

  const lastRow = sheet.getLastRow();
  if (lastRow < DATA_START_ROW) return {success:false,error:'Commande introuvable'};
  const rows = sheet.getRange(DATA_START_ROW, 1, lastRow - DATA_START_ROW + 1, sheet.getLastColumn()).getValues();
  for (let i = 0; i < rows.length; i++) {
    const row = rows[i];
    if (normalizeStoreKey(row[idx.StoreKey]) !== storeKey ||
        String(row[idx['ID Commande']] || '').trim() !== orderId) continue;

    const rowNumber = DATA_START_ROW + i;
    const oldCustomer = {
      customerName: String(row[idx['Nom Client']] || ''),
      customerPhone: String(row[idx['Téléphone']] || ''),
      customerCommune: String(row[idx.Commune] || ''),
      customerAddress: String(row[idx.Adresse] || ''),
      wilaya: String(row[idx.Wilaya] || '')
    };
    const cell = sheet.getRange(rowNumber, auditCol);
    let history = [];
    try { history = JSON.parse(String(cell.getValue() || '[]')); } catch (_) {}
    if (!Array.isArray(history)) history = [];
    history.push({
      at: new Date().toISOString(),
      previousCustomer: oldCustomer,
      newCustomer: {customerName:name,customerPhone:phone,customerCommune:commune,customerAddress:address,wilaya,deliveryType}
    });

    sheet.getRange(rowNumber, idx['Nom Client'] + 1).setValue(name);
    sheet.getRange(rowNumber, idx['Téléphone'] + 1).setNumberFormat('@').setValue(phone);
    sheet.getRange(rowNumber, idx.Commune + 1).setValue(commune);
    sheet.getRange(rowNumber, idx.Adresse + 1).setValue(address);
    sheet.getRange(rowNumber, idx.Wilaya + 1).setValue(wilaya);
    if (deliveryType && idx['Type Livraison'] >= 0) {
      sheet.getRange(rowNumber, idx['Type Livraison'] + 1).setValue(
        (deliveryType === 'desk' || deliveryType === 'Bureau') ? 'Bureau' : 'Domicile'
      );
    }
    cell.setValue(JSON.stringify(history));
    if (idx.UpdatedAt >= 0) sheet.getRange(rowNumber, idx.UpdatedAt + 1).setValue(new Date());
    SpreadsheetApp.flush();
    const refreshedIdx = getHeaderIndexes(sheet);
    const updated = sheet.getRange(rowNumber, 1, 1, sheet.getLastColumn()).getValues()[0];
    return {success:true,order:rowToOrder(updated, refreshedIdx, rowNumber),auditEntries:history.length};
  }
  return {success:false,error:'Commande introuvable'};
}

function apiUpdateOrderStatus(body) {
  const storeKey = normalizeStoreKey(body.storeKey), orderId = String(body.orderId || '').trim(), status = String(body.status || '').trim();
  if (!storeKey || !orderId || !status) throw new Error('Paramètres de mise à jour incomplets');
  if (ORDER_STATUSES.indexOf(status) === -1) throw new Error('Statut non autorisé');
  const sheet = getOrdersSheet(), idx = getHeaderIndexes(sheet), lastRow = sheet.getLastRow();
  if (lastRow < DATA_START_ROW) return { success:false, error:'Commande introuvable' };
  const values = sheet.getRange(DATA_START_ROW,1,lastRow-DATA_START_ROW+1,sheet.getLastColumn()).getValues();
  for (let i=0;i<values.length;i++) {
    if (normalizeStoreKey(values[i][idx.StoreKey]) === storeKey && String(values[i][idx['ID Commande']] || '') === orderId) {
      const rowNumber = i + DATA_START_ROW;
      sheet.getRange(rowNumber, idx.Statut + 1).setValue(status);
      if (idx.UpdatedAt >= 0) sheet.getRange(rowNumber, idx.UpdatedAt + 1).setValue(new Date());
      if (status === 'Nouvelle commande') sheet.getRange(rowNumber, idx.Statut + 1).setBackground('#DDEBF7');
      else if (status === 'En attente') sheet.getRange(rowNumber, idx.Statut + 1).setBackground('#FFF2CC');
      else if (status === 'Confirmée') sheet.getRange(rowNumber, idx.Statut + 1).setBackground('#D9EAF7');
      else if (status === 'En cours de livraison') sheet.getRange(rowNumber, idx.Statut + 1).setBackground('#E8DDF7');
      else if (status === 'Livrée') sheet.getRange(rowNumber, idx.Statut + 1).setBackground('#D9EAD3');
      else if (status === 'Retour') sheet.getRange(rowNumber, idx.Statut + 1).setBackground('#F4CCCC');
      return { success:true, order:rowToOrder(sheet.getRange(rowNumber,1,1,sheet.getLastColumn()).getValues()[0],idx,rowNumber) };
    }
  }
  return { success:false, error:'Commande introuvable' };
}
function rowToOrder(row, idx, rowNumber) {
  const articlesText = String(row[idx['Articles Commandés']] || '');
  let items = [];
  if (idx.OrderData >= 0) {
    try {
      const parsed = JSON.parse(String(row[idx.OrderData] || '[]'));
      if (Array.isArray(parsed)) items = parsed;
    } catch (_) {}
  }
  return {
    row: rowNumber,
    storeKey: String(row[idx.StoreKey] || ''),
    requestId: String(row[idx.RequestID] || ''),
    timestamp: row[idx['Date et Heure']] instanceof Date ? Utilities.formatDate(row[idx['Date et Heure']], Session.getScriptTimeZone(), 'dd/MM/yyyy HH:mm') : String(row[idx['Date et Heure']] || ''),
    orderId: String(row[idx['ID Commande']] || ''),
    customerName: String(row[idx['Nom Client']] || ''),
    customerPhone: String(row[idx['Téléphone']] || ''),
    customerCommune: String(row[idx.Commune] || ''),
    customerAddress: String(row[idx.Adresse] || ''),
    wilaya: String(row[idx.Wilaya] || ''),
    deliveryType: String(row[idx['Type Livraison']] || ''),
    itemsText: articlesText,
    items: items,
    totalPieces: Number(row[idx['Quantité Totale']] || 0),
    subtotal: Number(row[idx['Sous-total']] || 0),
    discount: Number(row[idx.Remise] || 0),
    deliveryCost: Number(row[idx['Frais Livraison']] || 0),
    total: Number(row[idx['Total Général']] || 0),
    status: String(row[idx.Statut] || 'En attente'),
    trackingNumber: idx['ZR Tracking Number'] >= 0 ? String(row[idx['ZR Tracking Number']] || '') : '',
    zrStatut: idx['ZR Statut'] >= 0 ? String(row[idx['ZR Statut']] || '') : '',
    zrSituation: idx['ZR Situation'] >= 0 ? String(row[idx['ZR Situation']] || '') : '',
    zrTrackingUpdatedAt: idx['ZR Tracking UpdatedAt'] >= 0 ? (row[idx['ZR Tracking UpdatedAt']] instanceof Date ? row[idx['ZR Tracking UpdatedAt']].toISOString() : String(row[idx['ZR Tracking UpdatedAt']] || '')) : '',
    trackingMode: idx['ZR Tracking Mode'] >= 0 ? String(row[idx['ZR Tracking Mode']] || 'manual') : 'manual',
    zrStatutDate: idx['ZR Statut Date'] >= 0 ? (row[idx['ZR Statut Date']] instanceof Date ? row[idx['ZR Statut Date']].toISOString() : String(row[idx['ZR Statut Date']] || '')) : '',
    zrSituationDate: idx['ZR Situation Date'] >= 0 ? (row[idx['ZR Situation Date']] instanceof Date ? row[idx['ZR Situation Date']].toISOString() : String(row[idx['ZR Situation Date']] || '')) : '',
    zrCollectionStatus: idx['ZR Collection Status'] >= 0 ? String(row[idx['ZR Collection Status']] || '') : '',
    updatedAt: row[idx.UpdatedAt] instanceof Date ? row[idx.UpdatedAt].toISOString() : (row[idx.UpdatedAt] ? String(row[idx.UpdatedAt]) : '')
  };
}
function matchesOrderFilters(o, f) {
  const q = String(f.search || '').trim().toLowerCase();
  if (q && ![o.orderId,o.customerName,o.customerPhone,o.wilaya,o.customerCommune,o.itemsText].some(v => String(v || '').toLowerCase().includes(q))) return false;
  if (f.status && o.status !== f.status) return false;
  if (f.deliveryType) {
    const wanted = String(f.deliveryType).toLowerCase();
    if (wanted === 'desk' && !o.deliveryType.toLowerCase().includes('bureau')) return false;
    if (wanted === 'home' && !o.deliveryType.toLowerCase().includes('domicile')) return false;
  }
  const orderDate = parseOrderDate(o.timestamp);
  if (orderDate && f.dateFrom) {
    const from = new Date(String(f.dateFrom) + 'T00:00:00');
    if (orderDate < from) return false;
  }
  if (orderDate && f.dateTo) {
    const to = new Date(String(f.dateTo) + 'T23:59:59');
    if (orderDate > to) return false;
  }
  return true;
}
function parseOrderDate(value) {
  if (value instanceof Date) return value;
  const s = String(value || '').trim();
  let m = s.match(/^(\d{1,2})[\/](\d{1,2})[\/](\d{4})(?:,?\s+(\d{1,2}):(\d{2})(?::(\d{2}))?)?/);
  if (m) return new Date(Number(m[3]), Number(m[2])-1, Number(m[1]), Number(m[4]||0), Number(m[5]||0), Number(m[6]||0));
  const d = new Date(s);
  return isNaN(d.getTime()) ? null : d;
}
function buildOrderStats(orders) {
  const effective = orders.map(o => {
    if (String(o.trackingMode||'').toLowerCase() !== 'auto' || !o.zrStatut) return String(o.status||'');
    const raw=String(o.zrStatut||'').toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g,'');
    if (/(livre|livree|delivre|distribue|delivered)/.test(raw)) return 'Livrée';
    if (/(retour|returned|refuse|echec livraison)/.test(raw)) return 'Retour';
    if (/(sortie en livraison|en cours de livraison|en livraison|out for delivery)/.test(raw)) return 'En cours de livraison';
    if (/(confirme|prise en charge|ramasse|collecte|expedie|shipped|picked up)/.test(raw)) return 'Confirmée';
    if (/(attente|pending|preparation)/.test(raw)) return 'En attente';
    return String(o.zrStatut||o.status||'');
  });
  return { total:orders.length, pending:effective.filter(s=>s==='En attente').length, confirmed:effective.filter(s=>s==='Confirmée').length, delivery:effective.filter(s=>s==='En cours de livraison').length, delivered:effective.filter(s=>s==='Livrée').length, returned:effective.filter(s=>s==='Retour').length };
}

// ---------- Checkout Analytics المركزي ----------
const CHECKOUT_ANALYTICS_SHEET = 'Checkout_Analytics';
const CHECKOUT_ANALYTICS_HEADERS = ['StoreKey','SessionID','Event','Timestamp','Stage','Wilaya','DeliveryType','Field','CartCount','CartValue','Total','Path','Items'];

function getCheckoutAnalyticsSheet_() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  let sh = ss.getSheetByName(CHECKOUT_ANALYTICS_SHEET);
  if (!sh) sh = ss.insertSheet(CHECKOUT_ANALYTICS_SHEET);
  if (sh.getLastRow() === 0) {
    sh.getRange(1,1,1,CHECKOUT_ANALYTICS_HEADERS.length).setValues([CHECKOUT_ANALYTICS_HEADERS]);
    sh.setFrozenRows(1);
  } else {
    // Migration sûre : ne remplace jamais les anciens enregistrements.
    // On ajoute seulement les colonnes manquantes (notamment Items).
    const lastColumn = Math.max(sh.getLastColumn(), 1);
    const current = sh.getRange(1,1,1,lastColumn).getValues()[0].map(v => String(v || '').trim());
    CHECKOUT_ANALYTICS_HEADERS.forEach((header) => {
      if (current.indexOf(header) < 0) {
        sh.getRange(1, sh.getLastColumn() + 1).setValue(header);
      }
    });
    sh.setFrozenRows(1);
  }
  return sh;
}
// Register a purchase after the order has been successfully written to the
// Orders sheet. The caller already owns ScriptLock, so this function never
// waits for or releases the lock.
function recordPurchaseForSavedOrderUnlocked_(data, orderId, requestId, storeKey) {
  try {
    let session = String(data.checkoutSessionId || data.sessionId || '').trim();
    // إذا لم يصل معرف الجلسة من المتصفح، لا نسقط تسجيل purchase بعد نجاح الطلب.
    // نستخدم جلسة احتياطية مرتبطة بالطلب نفسه، مع إبقاء الربط الأصلي إذا وصل.
    if (!session) {
      session = 'ORDER-' + String(orderId || requestId || Date.now()).trim();
      console.warn('⚠️ checkoutSessionId absent; fallback analytics session used:', session);
    }

    const sh = getCheckoutAnalyticsSheet_();
    const last = sh.getLastRow();
    if (last >= 2) {
      const rows = sh.getRange(2, 1, last - 1, Math.max(sh.getLastColumn(), CHECKOUT_ANALYTICS_HEADERS.length)).getValues();
      for (let i = 0; i < rows.length; i++) {
        if (normalizeStoreKey(rows[i][0]) === storeKey &&
            String(rows[i][1] || '').trim() === session &&
            String(rows[i][2] || '').trim() === 'purchase') {
          return {success:true,deduplicated:true};
        }
      }
    }

    const items = sanitizeCheckoutItems_(data.items);
    const itemJson = items.length ? JSON.stringify(items) : '';
    const row = new Array(Math.max(sh.getLastColumn(), CHECKOUT_ANALYTICS_HEADERS.length)).fill('');
    row[0] = storeKey;
    row[1] = session;
    row[2] = 'purchase';
    row[3] = new Date().toISOString();
    row[4] = 6;
    row[5] = String(data.wilaya || '');
    row[6] = String(data.deliveryType || '');
    row[7] = 'server_order';
    row[8] = items.reduce((n, it) => n + (Number(it.quantity) || 1), 0);
    row[9] = Number(data.total || 0);
    row[10] = Number(data.total || 0);
    row[11] = 'server_order:' + String(orderId || '') + '|request:' + String(requestId || '');
    const itemsIndex = CHECKOUT_ANALYTICS_HEADERS.indexOf('Items');
    if (itemsIndex >= 0) row[itemsIndex] = itemJson;
    sh.appendRow(row);
    console.log('✅ Purchase Analytics reconcilié côté serveur:', orderId, session);
    return {success:true};
  } catch (err) {
    // Never reject a successfully saved order because Analytics failed.
    console.error('⚠️ Erreur Purchase Analytics serveur:', err);
    return {success:false,reason:String(err)};
  }
}

function recordCheckoutEvent(data) {
  const storeKey = normalizeStoreKey(data.storeKey);
  const d = data.data || {};
  const allowed = ['store_home_view','product_view','begin_checkout','wilaya_selected','delivery_selected','details_started','checkout_submit_attempt','purchase','checkout_abandoned'];
  const event = String(d.event || '').trim();
  const session = String(d.sessionId || '').trim();
  if (!storeKey || !session || allowed.indexOf(event) < 0) return {success:false,error:'Données Analytics invalides'};
  const sh = getCheckoutAnalyticsSheet_();
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const items = sanitizeCheckoutItems_(d.items);
    const itemJson = items.length ? JSON.stringify(items) : '';

    // A purchase can be sent by both the browser and the server-side
    // reconciliation. Keep one purchase event per Checkout session.
    if (event === 'purchase') {
      const last = sh.getLastRow();
      if (last >= 2) {
        const rows = sh.getRange(2, 1, last - 1, Math.max(sh.getLastColumn(), CHECKOUT_ANALYTICS_HEADERS.length)).getValues();
        for (let i = 0; i < rows.length; i++) {
          if (normalizeStoreKey(rows[i][0]) === storeKey &&
              String(rows[i][1] || '').trim() === session &&
              String(rows[i][2] || '').trim() === 'purchase') {
            return {success:true,event:'purchase',sessionId:session,deduplicated:true};
          }
        }
      }
    }

    const row = new Array(Math.max(sh.getLastColumn(), CHECKOUT_ANALYTICS_HEADERS.length)).fill('');
    row[0] = storeKey;
    row[1] = session;
    row[2] = event;
    row[3] = String(d.timestamp || new Date().toISOString());
    row[4] = Number(d.stage||0);
    row[5] = String(d.wilaya||'');
    row[6] = String(d.deliveryType||'');
    row[7] = String(d.field||'');
    row[8] = Number(d.cartCount||0);
    row[9] = Number(d.cartValue||0);
    row[10] = Number(d.total||0);
    row[11] = String(d.path||'');
    const itemsIndex = CHECKOUT_ANALYTICS_HEADERS.indexOf('Items');
    if (itemsIndex >= 0) row[itemsIndex] = itemJson;
    sh.appendRow(row);
    return {success:true,event:event,sessionId:session};
  } finally {
    lock.releaseLock();
  }
}
function sanitizeCheckoutItems_(items) {
  if (!Array.isArray(items)) return [];
  return items.slice(0,30).map(function(it) {
    it = it || {};
    return {
      name: String(it.name || it.productName || it.title || 'منتج').slice(0,160),
      quantity: Math.max(1, Math.min(999, Number(it.quantity) || 1)),
      price: Number(it.price) || 0,
      finalPrice: Number(it.finalPrice != null ? it.finalPrice : it.price) || 0,
      size: String(it.size || '').slice(0,50),
      color: String(it.color || '').slice(0,80),
      productId: String(it.productId || it.id || '').slice(0,100)
    };
  });
}
function parseCheckoutItems_(value) {
  if (!value) return [];
  try {
    const parsed = typeof value === 'string' ? JSON.parse(value) : value;
    return sanitizeCheckoutItems_(parsed);
  } catch (_) { return []; }
}
function checkoutAnalytics(body) {
  const storeKey = normalizeStoreKey(body.storeKey);
  if (!storeKey) return {success:false,error:'StoreKey obligatoire'};
  const f = body.filters || {};
  const from = f.dateFrom ? new Date(String(f.dateFrom)+'T00:00:00') : null;
  const to = f.dateTo ? new Date(String(f.dateTo)+'T23:59:59.999') : null;
  const sh = getCheckoutAnalyticsSheet_();
  const last = sh.getLastRow();
  if (last < 2) return buildCheckoutAnalyticsResult_([], storeKey);
  const rows = sh.getRange(2,1,last-1,CHECKOUT_ANALYTICS_HEADERS.length).getValues();
  const events = [];
  rows.forEach(r=>{
    if (normalizeStoreKey(r[0]) !== storeKey) return;
    const dt = new Date(r[3]);
    if (from && (!isFinite(dt.getTime()) || dt < from)) return;
    if (to && (!isFinite(dt.getTime()) || dt > to)) return;
    events.push({storeKey:String(r[0]||''),sessionId:String(r[1]||''),event:String(r[2]||''),timestamp:isFinite(dt.getTime())?dt.toISOString():String(r[3]||''),stage:Number(r[4]||0),wilaya:String(r[5]||''),deliveryType:String(r[6]||''),field:String(r[7]||''),cartCount:Number(r[8]||0),cartValue:Number(r[9]||0),total:Number(r[10]||0),path:String(r[11]||''),items:parseCheckoutItems_(r[12])});
  });
  return buildCheckoutAnalyticsResult_(events, storeKey);
}
function buildCheckoutAnalyticsResult_(events, storeKey) {
  const stageForEvent_ = (event, fallback) => {
    const map = {
      product_view: 1,
      begin_checkout: 2,
      wilaya_selected: 3,
      delivery_selected: 4,
      details_started: 5,
      checkout_submit_attempt: 6,
      purchase: 6,
      checkout_abandoned: Number(fallback || 1)
    };
    return map[event] || Number(fallback || 0);
  };

  const sessions = {};
  events.forEach(e=>{
    e.stage = stageForEvent_(e.event, e.stage);
    if(!sessions[e.sessionId]) sessions[e.sessionId]={events:[],home:false,product:false,begin:false,purchase:false,abandoned:false,lastStage:0,wilaya:'',deliveryType:'',total:0,items:[]};
    const s=sessions[e.sessionId];
    s.events.push(e);
    if(e.event==='store_home_view')s.home=true;
    if(e.event==='product_view')s.product=true;
    if(e.event==='begin_checkout')s.begin=true;
    if(e.event==='purchase'){s.purchase=true;s.total=e.total||s.total;}
    if(e.event==='checkout_abandoned')s.abandoned=true;
    if(e.stage)s.lastStage=Math.max(s.lastStage,e.stage);
    if(e.wilaya)s.wilaya=e.wilaya;
    if(e.deliveryType)s.deliveryType=e.deliveryType;
    if(Array.isArray(e.items)&&e.items.length)s.items=e.items;
  });

  const ids=Object.keys(sessions);
  const productIds=ids.filter(id=>sessions[id].product);
  const checkoutIds=ids.filter(id=>sessions[id].begin);
  const uniqueCount=(event, pool=productIds)=>pool.filter(id=>sessions[id].events.some(e=>e.event===event)).length;
  const visitors=ids.length;
  const home=uniqueCount('store_home_view',ids);
  const product=productIds.length;
  const begin=uniqueCount('begin_checkout');
  const wilaya=uniqueCount('wilaya_selected');
  const delivery=uniqueCount('delivery_selected');
  const details=uniqueCount('details_started');
  const attempts=uniqueCount('checkout_submit_attempt');

  // جلسة Checkout تبدأ من عرض تفاصيل المنتج، وليس من الصفحة الرئيسية.
  // أي جلسة شاهدت تفاصيل منتج ولم تُتم الشراء تُعتبر غير مكتملة، حتى لو غادرت قبل بدء Checkout.
  const sessionIds=productIds;
  const sessionCount=sessionIds.length;
  const purchases=sessionIds.filter(id=>sessions[id].purchase).length;
  // المرحلة 6 تجمع محاولات الإرسال وإتمام الطلب على مستوى الجلسة الفريدة.
  // الجلسة التي تحتوي الحدثين معًا تُحسب مرة واحدة فقط.
  const sendStage=sessionIds.filter(id=>sessions[id].events.some(e=>e.event==='checkout_submit_attempt'||e.event==='purchase')).length;
  const abandoned=sessionIds.filter(id=>!sessions[id].purchase).length;
  const explicitAbandoned=sessionIds.filter(id=>sessions[id].abandoned&&!sessions[id].purchase).length;
  const pct=(a,b)=>b?Math.round(a/b*1000)/10:0;
  const byWilaya={}; const byDelivery={};
  productIds.forEach(id=>{
    const s=sessions[id];
    if(s.wilaya){if(!byWilaya[s.wilaya]) byWilaya[s.wilaya]={sessions:0,purchases:0};byWilaya[s.wilaya].sessions++;if(s.purchase)byWilaya[s.wilaya].purchases++;}
    if(s.deliveryType){if(!byDelivery[s.deliveryType]) byDelivery[s.deliveryType]={sessions:0,purchases:0};byDelivery[s.deliveryType].sessions++;if(s.purchase)byDelivery[s.deliveryType].purchases++;}
  });
  const abandonedSessions=productIds.filter(id=>!sessions[id].purchase).map(id=>{
    const s=sessions[id]; const last=s.events[s.events.length-1]||{};
    return {sessionId:id,lastStage:s.lastStage||last.stage||1,wilaya:s.wilaya||'',deliveryType:s.deliveryType||'',lastEvent:last.event||'',lastAt:last.timestamp||'',cartCount:last.cartCount||0,cartValue:last.cartValue||0,total:last.total||s.total||0,items:s.items||last.items||[]};
  }).sort((a,b)=>String(b.lastAt).localeCompare(String(a.lastAt))).slice(0,100);

  return {
    success:true,
    storeKey,
    generatedAt:new Date().toISOString(),
    summary:{visitors:visitors,sessions:sessionCount,checkoutSessions:sessionCount,storeHomeViews:home,stage1:product,stage2:begin,stage3:wilaya,stage4:delivery,stage5:details,submitAttempts:attempts,sendStage:sendStage,purchases:purchases,conversionRate:pct(purchases,sessionCount),abandoned:abandoned,abandonedRate:pct(abandoned,sessionCount),explicitAbandoned:explicitAbandoned},
    funnel:[
      {stage:1,label:'عرض تفاصيل المنتج',sessions:product,rate:pct(product,sessionCount)},
      {stage:2,label:'السلة / بدء Checkout',sessions:begin,rate:pct(begin,sessionCount)},
      {stage:3,label:'اختيار الولاية',sessions:wilaya,rate:pct(wilaya,sessionCount)},
      {stage:4,label:'طريقة التوصيل',sessions:delivery,rate:pct(delivery,sessionCount)},
      {stage:5,label:'بيانات العميل',sessions:details,rate:pct(details,sessionCount)},
      {stage:6,label:'إرسال الطلب',sessions:sendStage,rate:pct(sendStage,sessionCount)}
    ],
    byWilaya:Object.entries(byWilaya).map(([name,v])=>({name,...v,conversionRate:pct(v.purchases,v.sessions)})).sort((a,b)=>b.sessions-a.sessions),
    byDelivery:Object.entries(byDelivery).map(([name,v])=>({name,...v,conversionRate:pct(v.purchases,v.sessions)})).sort((a,b)=>b.sessions-a.sessions),
    abandonedSessions
  };
}

function ordersApi(body) {
  if (!isValidOrdersApiSecret(body.secret)) return {success:false,error:'Accès non autorisé'};
  const action=String(body.action||'').trim();
  if (action==='recordCheckoutEvent') return recordCheckoutEvent(body);
  if (action==='checkoutAnalytics') return checkoutAnalytics(body);
  if (action==='createOrder') {
    const data=body.data||{}; data.storeKey=normalizeStoreKey(body.storeKey); data.storeName=String(body.storeName||'').trim();
    return processOrderDirect(data);
  }
  if (action==='list') return apiListOrders(body);
  if (action==='syncOrders') return apiSyncOrders(body);
  if (action==='listArchive') return apiListArchive(body);
  if (action==='exportArchive') return apiExportArchive(body);
  if (action==='setupArchive') return setupArchiveSystem();
  if (action==='runArchiveNow') return archiveOrdersDaily();
  if (action==='get' || action==='getOrder') return apiGetOrder(body);
  if (action==='updateStatus' || action==='updateOrderStatus') return apiUpdateOrderStatus(body);
  if (action==='reassignOrderCustomer') return apiReassignOrderCustomer(body);
  if (action==='updateZrTracking') return apiUpdateZrTracking(body);
  if (action==='setup') return setupOrdersApi();
  return {success:false,error:'Action inconnue'};
}
function setupOrdersApi() {
  const sheet=getOrdersSheet();
  let secret=PropertiesService.getScriptProperties().getProperty(ORDERS_API_SECRET_PROPERTY);
  if (!secret) { secret=Utilities.getUuid().replace(/-/g,'')+Utilities.getUuid().replace(/-/g,''); PropertiesService.getScriptProperties().setProperty(ORDERS_API_SECRET_PROPERTY,secret); }
  return {success:true,message:'Sheet prête et Secret configuré',secret:secret,columns:sheet.getLastColumn()};
}

// ---------- دوال إدارة عامة ----------
function clearAllProcessedRequests() {
  try { const props=PropertiesService.getScriptProperties(); const keys=Object.keys(props.getProperties()||{}); keys.forEach(k=>props.deleteProperty(k)); console.log('🧹 Toutes les requêtes ont été nettoyées'); return {success:true}; }
  catch(err){console.error('Erreur nettoyage:',err);return {success:false,error:err.toString()};}
}
function showProcessedRequests() {
  try { const props=PropertiesService.getScriptProperties(); const p=props.getProperties(); console.log('📋 Requêtes actuelles:',p); return p; }
  catch(err){console.error('Erreur affichage:',err);return {};}
}
