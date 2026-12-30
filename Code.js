/**
 * RAMU SAZEE - Google Apps Script Backend (Production Edition)
 * Fitur: Pisah Customer & Admin (URL Rahasia), Hash SHA-256 + Lockout,
 *        Self-Pickup Only, Pembayaran QRIS/Bank + Bukti Bayar Privat,
 *        Upload Drive, Notifikasi Telegram & WhatsApp, Laporan Keuangan
 */

const ASSETS_FOLDER_NAME = 'RAMU_SAZEE_Assets';
const PROOFS_FOLDER_NAME = 'RAMU_SAZEE_Bukti_Bayar';
const ADMIN_SESSION_TTL = 21600; // 6 jam
const MAX_LOGIN_FAILS = 5;
const LOCKOUT_SECONDS = 900; // 15 menit
const TZ = 'Asia/Jakarta';

const ORDER_HEADERS = [
  'OrderID', 'Date', 'CustomerName', 'WhatsApp', 'Method',
  'Notes', 'ItemsJSON', 'Total', 'PaymentMethod',
  'PaymentProofFileId', 'PaymentStatus', 'Status'
];

const VALID_ORDER_STATUSES = [
  'Menunggu Verifikasi',
  'Diproses Barista',
  'Siap Diambil',
  'Selesai',
  'Ditolak / Batal'
];

/* ================= ROUTING TERPISAH (ADMIN TERSEMBUNYI) ================= */

function doGet(e) {
  const props = PropertiesService.getScriptProperties();
  const secretRouteKey = props.getProperty('ADMIN_ROUTE_KEY') || '';
  const providedKey = (e && e.parameter && e.parameter.k) ? String(e.parameter.k) : '';

  // Hanya tampilkan Web Admin jika URL membawa kunci rahasia yang cocok persis
  if (secretRouteKey && providedKey && safeEquals_(secretRouteKey, providedKey)) {
    const tpl = HtmlService.createTemplateFromFile('Admin');
    tpl.publicUrl = getBaseWebAppUrl_();
    return tpl.evaluate()
      .setTitle('RAMU SAZEE | Artisan Console')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1.0')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }

  // Selain itu selalu tampilkan Web Pembeli (tidak ada kode/tombol admin sama sekali)
  return HtmlService.createHtmlOutputFromFile('Customer')
    .setTitle('RAMU SAZEE | Modern Artisan Coffee Shop')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1.0')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function getBaseWebAppUrl_() {
  try {
    return ScriptApp.getService().getUrl() || '';
  } catch (e) {
    return '';
  }
}

/* ================= SETUP AWAL (DIJALANKAN DI EDITOR APPS SCRIPT) ================= */

/**
 * 1. Jalankan fungsi ini SEKALI untuk membuat struktur Google Sheets & Folder Drive.
 * Aman dijalankan ulang: tidak menghapus data yang sudah ada.
 */
function setupDatabase() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  // Sheet Products
  let prodSheet = ss.getSheetByName('Products');
  if (!prodSheet) {
    prodSheet = ss.insertSheet('Products');
    prodSheet.appendRow(['ID', 'Name', 'Category', 'Price', 'Stock', 'Description', 'Badge', 'ImageURL']);
    const seedProducts = [
      ['P001', 'Aren Latte', 'Coffee Series', 22000, 45, 'Espresso house-blend berpadu susu creamy dan gula aren organik asli Nusantara.', 'Best Seller', 'https://images.unsplash.com/photo-1541167760496-1628856ab772?w=600'],
      ['P002', 'Americano', 'Coffee Series', 18000, 50, 'Ekstraksi ganda biji kopi arabika pilihan dengan air murni yang menyegarkan.', 'Classic', 'https://images.unsplash.com/photo-1551030173-122aabc4489c?w=600'],
      ['P003', 'Salted Caramel', 'Coffee Series', 25000, 30, 'Perpaduan espresso bold, susu segar dingin, dan siraman saus karamel gurih.', 'Best Seller', 'https://images.unsplash.com/photo-1485808191679-5f86510681a2?w=600'],
      ['P004', 'Butterscotch Sea Salt', 'Coffee Series', 26000, 20, 'Kopi susu artisan dengan aroma butterscotch panggang dan sentuhan sea salt lembut.', 'New', 'https://images.unsplash.com/photo-1572442388796-11668a67e53d?w=600'],
      ['P005', 'Matcha Latte', 'Non-Coffee Series', 25000, 18, 'Bubuk ceremonial matcha Jepang autentik yang dikocok halus bersama susu segar.', 'Best Seller', 'https://images.unsplash.com/photo-1515823064-d6e0c04616a7?w=600'],
      ['P006', 'Wanpaku Sandwich', 'Food', 10000, 15, 'Roti lapis dengan isian melimpah yang disusun berlapis-lapis sehingga tampak penuh dan berwarna-warni saat dibelah.', 'New', 'https://images.unsplash.com/photo-1528735602780-2552fd46c7af?w=600'],
      ['P007', 'Gimbap', 'Food', 13000, 14, 'Nasi yang digulung dengan rumput laut kering (gim) dan dipotong menjadi ukuran sekali suap.', 'Best Seller', 'https://images.unsplash.com/photo-1579871494447-9811cf80d66c?w=600'],
      ['P008', 'Mac n Cheese', 'Food', 10000, 12, 'Pasta makaroni yang dimasak dengan saus keju kental dan creamy.', '', 'https://images.unsplash.com/photo-1543339494-b4cd4f7ba686?w=600']
    ];
    prodSheet.getRange(2, 1, seedProducts.length, 8).setValues(seedProducts);
    prodSheet.getRange(1, 1, 1, 8).setFontWeight('bold').setBackground('#3B2419').setFontColor('#FFFFFF');
  }

  // Sheet Orders (migrasi header aman jika sheet lama sudah ada)
  ensureOrdersSheet_();

  // Sheet Settings
  let setSheet = ss.getSheetByName('Settings');
  if (!setSheet) {
    setSheet = ss.insertSheet('Settings');
    setSheet.appendRow(['Key', 'Value']);
    setSheet.getRange(1, 1, 1, 2).setFontWeight('bold').setBackground('#3B2419').setFontColor('#FFFFFF');
  }

  const defaults = {
    BrandName: 'RAMU SAZEE',
    LogoUrl: '',
    ShopAddress: 'No. 14 Coffee Garden Way, Highlands',
    HoursWeekday: 'Senin – Jumat: 07:00 – 20:00',
    HoursWeekend: 'Sabtu – Minggu: 08:00 – 21:00',
    HoursNote: 'Roastery Tour: Minggu 10:00',
    ShopEmail: 'concierge@ramusazee.coffee',
    ShopInstagram: 'ramusazee.coffee',
    MonthlyTarget: '80000000',
    AdminWA: '6281234567890',
    QrisEnabled: 'true',
    QrisMerchantName: 'SAZEE Coffee and Eatery',
    QrisImageUrl: '',
    BankEnabled: 'true',
    BankAccountsJSON: JSON.stringify([
      { bank: 'BCA', number: '', name: 'RAMU SAZEE' }
    ]),
    WaProvider: 'none',
    WaApiKey: '',
    TelegramEnabled: 'false',
    TelegramBotToken: '',
    TelegramChatId: '',
    AssetsFolderId: '',
    ProofsFolderId: ''
  };

  const current = readSettings_();
  Object.keys(defaults).forEach(k => {
    if (current[k] === undefined) setSheet.appendRow([k, defaults[k]]);
  });

  // Buat folder publik (aset produk/logo/QRIS) dan folder privat (bukti bayar)
  const assetsFolder = getOrCreateFolder_('AssetsFolderId', ASSETS_FOLDER_NAME);
  const proofsFolder = getOrCreateFolder_('ProofsFolderId', PROOFS_FOLDER_NAME);

  SpreadsheetApp.flush();
  Logger.log('Database siap! Assets Folder: ' + assetsFolder.getUrl());
  Logger.log('Proofs Folder (PRIVAT): ' + proofsFolder.getUrl());
  return 'Setup database selesai.';
}

/**
 * 2. Jalankan SEKALI untuk mengatur Username, Password (di-hash SHA-256 + salt),
 * dan menghasilkan Link Rahasia Web Admin.
 * PENTING: Setelah berhasil Run, KOSONGKAN kembali teks password di baris bawah lalu Save!
 */
function setupAdminAccess() {
  const username = 'icad';
  const password = 'icadtamvan123';

  if (!username || username.indexOf('icad_') === 0) {
    throw new Error('Isi username rahasia Anda terlebih dahulu di dalam setupAdminAccess().');
  }
  if (!password || password.indexOf('icadtamvan123_') === 0 || password.length < 8) {
    throw new Error('Isi password kuat minimal 8 karakter terlebih dahulu di dalam setupAdminAccess().');
  }

  const props = PropertiesService.getScriptProperties();
  const salt = Utilities.getUuid();
  const hash = sha256Hex_(salt + ':' + password);

  props.setProperty('ADMIN_USERNAME', String(username).trim());
  props.setProperty('ADMIN_PASSWORD_SALT', salt);
  props.setProperty('ADMIN_PASSWORD_HASH', hash);

  let routeKey = props.getProperty('ADMIN_ROUTE_KEY');
  if (!routeKey) {
    routeKey = generateSecretKey_();
    props.setProperty('ADMIN_ROUTE_KEY', routeKey);
  }

  CacheService.getScriptCache().remove('LOGIN_FAIL');
  const baseUrl = getBaseWebAppUrl_();
  const adminUrl = baseUrl ? (baseUrl + '?k=' + routeKey) : ('<URL_WEB_APP>?k=' + routeKey);

  Logger.log('✅ Akun admin berhasil disimpan secara ter-hash (SHA-256 + salt).');
  Logger.log('🔐 LINK RAHASIA WEB ADMIN (simpan baik-baik, jangan dibagikan ke pembeli):');
  Logger.log(adminUrl);
  Logger.log('⚠️ SEGERA hapus teks password dari kode setupAdminAccess() lalu tekan Save!');
  return adminUrl;
}

/**
 * Opsional: jalankan jika link rahasia admin bocor agar link lama langsung mati.
 */
function rotateAdminRouteKey() {
  const props = PropertiesService.getScriptProperties();
  const newKey = generateSecretKey_();
  props.setProperty('ADMIN_ROUTE_KEY', newKey);
  const baseUrl = getBaseWebAppUrl_();
  const adminUrl = baseUrl ? (baseUrl + '?k=' + newKey) : ('<URL_WEB_APP>?k=' + newKey);
  Logger.log('🔄 Link rahasia baru: ' + adminUrl);
  return adminUrl;
}

/* ================= HELPER KEAMANAN & SHEET ================= */

function generateSecretKey_() {
  return (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, '').slice(0, 40);
}

function sha256Hex_(text) {
  const digest = Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256,
    String(text),
    Utilities.Charset.UTF_8
  );
  return digest.map(b => ((b + 256) % 256).toString(16).padStart(2, '0')).join('');
}

function safeEquals_(a, b) {
  const sa = String(a || '');
  const sb = String(b || '');
  if (sa.length !== sb.length) return false;
  let diff = 0;
  for (let i = 0; i < sa.length; i++) {
    diff |= sa.charCodeAt(i) ^ sb.charCodeAt(i);
  }
  return diff === 0;
}

function assertAdmin_(token) {
  if (!token || !CacheService.getScriptCache().get('ADM_' + String(token))) {
    throw new Error('SESSION_EXPIRED');
  }
}

function normalizePhone_(phone) {
  let digits = String(phone || '').replace(/\D/g, '');
  if (digits.startsWith('0')) digits = '62' + digits.slice(1);
  return digits;
}

function escapeHtml_(str) {
  return String(str || '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;');
}

function formatSheetDate_(val) {
  if (val instanceof Date) {
    return Utilities.formatDate(val, TZ, 'yyyy-MM-dd HH:mm');
  }
  return String(val || '').trim();
}

function readSettings_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('Settings');
  const map = {};
  if (!sheet || sheet.getLastRow() < 2) return map;
  const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, 2).getValues();
  rows.forEach(r => {
    if (r[0]) map[String(r[0]).trim()] = (r[1] === null || r[1] === undefined) ? '' : String(r[1]).trim();
  });
  return map;
}

function writeSetting_(key, value) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName('Settings');
  if (!sheet) {
    sheet = ss.insertSheet('Settings');
    sheet.appendRow(['Key', 'Value']);
    sheet.getRange(1, 1, 1, 2).setFontWeight('bold').setBackground('#3B2419').setFontColor('#FFFFFF');
  }
  const lastRow = sheet.getLastRow();
  if (lastRow >= 2) {
    const keys = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
    for (let i = 0; i < keys.length; i++) {
      if (String(keys[i][0]).trim() === key) {
        sheet.getRange(i + 2, 2).setValue(String(value));
        return;
      }
    }
  }
  sheet.appendRow([key, String(value)]);
}

function getOrCreateFolder_(settingKey, folderName) {
  const settings = readSettings_();
  if (settings[settingKey]) {
    try {
      const f = DriveApp.getFolderById(settings[settingKey]);
      if (!f.isTrashed()) return f;
    } catch (e) {}
  }
  const existing = DriveApp.getFoldersByName(folderName);
  if (existing.hasNext()) {
    const f = existing.next();
    writeSetting_(settingKey, f.getId());
    return f;
  }
  const created = DriveApp.createFolder(folderName);
  writeSetting_(settingKey, created.getId());
  return created;
}

function ensureOrdersSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName('Orders');
  if (!sheet) {
    sheet = ss.insertSheet('Orders');
    sheet.appendRow(ORDER_HEADERS);
    sheet.getRange(1, 1, 1, ORDER_HEADERS.length).setFontWeight('bold').setBackground('#3B2419').setFontColor('#FFFFFF');
    return sheet;
  }
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(ORDER_HEADERS);
    sheet.getRange(1, 1, 1, ORDER_HEADERS.length).setFontWeight('bold').setBackground('#3B2419').setFontColor('#FFFFFF');
    return sheet;
  }
  const lastCol = Math.max(1, sheet.getLastColumn());
  const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0].map(h => String(h).trim());
  ORDER_HEADERS.forEach(h => {
    if (headers.indexOf(h) === -1) {
      headers.push(h);
      const cell = sheet.getRange(1, headers.length);
      cell.setValue(h).setFontWeight('bold').setBackground('#3B2419').setFontColor('#FFFFFF');
    }
  });
  return sheet;
}

function getHeaderMap_(sheet) {
  const lastCol = Math.max(1, sheet.getLastColumn());
  const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
  const map = {};
  headers.forEach((h, i) => {
    const name = String(h).trim();
    if (name) map[name] = i;
  });
  return { map, width: headers.length };
}

function parseBankAccounts_(jsonStr) {
  try {
    const arr = JSON.parse(jsonStr || '[]');
    if (!Array.isArray(arr)) return [];
    return arr
      .map(b => ({
        bank: String(b.bank || '').trim(),
        number: String(b.number || '').trim(),
        name: String(b.name || '').trim()
      }))
      .filter(b => b.bank && b.number);
  } catch (e) {
    return [];
  }
}

function getProductsList_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('Products');
  const out = [];
  if (!sheet || sheet.getLastRow() < 2) return out;
  const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, 8).getValues();
  rows.forEach(r => {
    if (!r[0]) return;
    out.push({
      id: String(r[0]),
      name: String(r[1]),
      category: String(r[2]),
      price: Number(r[3]) || 0,
      stock: Number(r[4]) || 0,
      desc: String(r[5] || ''),
      badge: String(r[6] || ''),
      image: String(r[7] || '')
    });
  });
  return out;
}

function getOrdersList_() {
  const sheet = ensureOrdersSheet_();
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];
  const { map, width } = getHeaderMap_(sheet);
  const rows = sheet.getRange(2, 1, lastRow - 1, width).getValues();
  const getVal = (row, name, fallback) => map[name] !== undefined ? row[map[name]] : fallback;

  const orders = rows.filter(r => r[map['OrderID']]).map(r => {
    let items = [];
    try { items = JSON.parse(getVal(r, 'ItemsJSON', '[]') || '[]'); } catch (e) {}
    return {
      id: String(getVal(r, 'OrderID', '')),
      date: formatSheetDate_(getVal(r, 'Date', '')),
      customer: String(getVal(r, 'CustomerName', '')),
      whatsapp: String(getVal(r, 'WhatsApp', '')),
      method: String(getVal(r, 'Method', 'Pickup di Kasir')),
      notes: String(getVal(r, 'Notes', '-')),
      items,
      total: Number(getVal(r, 'Total', 0)) || 0,
      paymentMethod: String(getVal(r, 'PaymentMethod', '-')),
      proofFileId: String(getVal(r, 'PaymentProofFileId', '')),
      paymentStatus: String(getVal(r, 'PaymentStatus', 'Menunggu Verifikasi')),
      status: String(getVal(r, 'Status', 'Menunggu Verifikasi'))
    };
  });
  return orders.reverse();
}

function saveBase64Image_(dataUrl, fileName, folder, makePublic) {
  const match = String(dataUrl || '').match(/^data:(image\/(?:jpeg|jpg|png|webp|gif));base64,(.+)$/i);
  if (!match) throw new Error('Format gambar harus JPG, PNG, WebP, atau GIF.');
  const mimeType = match[1].toLowerCase() === 'image/jpg' ? 'image/jpeg' : match[1].toLowerCase();
  const bytes = Utilities.base64Decode(match[2]);
  if (bytes.length > 5 * 1024 * 1024) throw new Error('Ukuran gambar maksimal 5 MB.');

  const safeName = String(fileName || 'image').replace(/[^a-zA-Z0-9._-]/g, '_');
  const blob = Utilities.newBlob(bytes, mimeType, Date.now() + '_' + safeName);
  const file = folder.createFile(blob);

  if (makePublic) {
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  }
  return file;
}

/* ================= ENDPOINT PUBLIK (WEB PEMBELI) ================= */

/**
 * Hanya mengembalikan data publik yang aman untuk pembeli.
 * Tidak pernah mengirim data pesanan pelanggan, API key, token, atau kredensial admin.
 */
function getPublicStoreData() {
  const s = readSettings_();
  const banks = parseBankAccounts_(s.BankAccountsJSON);
  return {
    products: getProductsList_(),
    brand: {
      name: s.BrandName || 'RAMU SAZEE',
      logoUrl: s.LogoUrl || '',
      address: s.ShopAddress || 'No. 14 Coffee Garden Way, Highlands',
      hoursWeekday: s.HoursWeekday || 'Senin – Jumat: 07:00 – 20:00',
      hoursWeekend: s.HoursWeekend || 'Sabtu – Minggu: 08:00 – 21:00',
      hoursNote: s.HoursNote || '',
      email: s.ShopEmail || 'concierge@ramusazee.coffee',
      instagram: (s.ShopInstagram || 'ramusazee.coffee').replace(/^@/, ''),
      shopWA: normalizePhone_(s.AdminWA || '6281234567890')
    },
    payment: {
      qrisEnabled: s.QrisEnabled === 'true' && Boolean(s.QrisImageUrl),
      qrisMerchantName: s.QrisMerchantName || 'SAZEE Coffee and Eatery',
      qrisImageUrl: s.QrisImageUrl || '',
      bankEnabled: s.BankEnabled === 'true' && banks.length > 0,
      bankAccounts: banks
    }
  };
}

/**
 * Membuat pesanan BARU hanya setelah pembayaran selesai (bukti bayar terunggah & dikonfirmasi).
 * Pengambilan selalu dikunci "Pickup di Kasir".
 */
function createPaidOrder(payload) {
  if (!payload || !Array.isArray(payload.items) || !payload.items.length) {
    throw new Error('Keranjang masih kosong.');
  }
  const customer = String(payload.customer || '').trim();
  const whatsapp = String(payload.whatsapp || '').trim();
  const notes = String(payload.notes || '-').trim() || '-';
  const paymentMethod = String(payload.paymentMethod || '').trim();

  if (!customer || !whatsapp) {
    throw new Error('Nama lengkap dan nomor WhatsApp wajib diisi.');
  }
  if (!payload.paymentConfirmed) {
    throw new Error('Harap selesaikan pembayaran dan centang konfirmasi terlebih dahulu.');
  }
  if (!payload.proofDataUrl) {
    throw new Error('Bukti pembayaran wajib diunggah sebelum pesanan dikirim.');
  }

  const s = readSettings_();
  const banks = parseBankAccounts_(s.BankAccountsJSON);
  const qrisReady = s.QrisEnabled === 'true' && Boolean(s.QrisImageUrl);
  const bankReady = s.BankEnabled === 'true' && banks.length > 0;

  let paymentLabel = '';
  if (paymentMethod === 'QRIS') {
    if (!qrisReady) throw new Error('Metode QRIS sedang tidak tersedia.');
    paymentLabel = 'QRIS';
  } else if (paymentMethod.indexOf('BANK:') === 0) {
    if (!bankReady) throw new Error('Metode Transfer Bank sedang tidak tersedia.');
    const targetBank = paymentMethod.slice(5).trim();
    const matched = banks.find(b => (b.bank + ' - ' + b.number) === targetBank) || banks[0];
    paymentLabel = 'Transfer ' + matched.bank + ' (' + matched.number + ')';
  } else {
    throw new Error('Pilih metode pembayaran yang valid (QRIS atau Transfer Bank).');
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(12000);
  let proofFile = null;
  let orderObj = null;

  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const prodSheet = ss.getSheetByName('Products');
    const ordSheet = ensureOrdersSheet_();
    const { map, width } = getHeaderMap_(ordSheet);
    const pData = prodSheet.getDataRange().getValues();

    const verifiedItems = [];
    let serverTotal = 0;

    for (let k = 0; k < payload.items.length; k++) {
      const req = payload.items[k];
      const qty = Math.max(1, parseInt(req.qty, 10) || 1);
      let rowIdx = -1;
      for (let i = 1; i < pData.length; i++) {
        if (String(pData[i][0]) === String(req.id)) {
          rowIdx = i;
          break;
        }
      }
      if (rowIdx === -1) throw new Error('Produk tidak ditemukan.');
      const stock = Number(pData[rowIdx][4]) || 0;
      if (stock < qty) {
        throw new Error('Stok "' + pData[rowIdx][1] + '" tidak mencukupi (sisa ' + stock + ').');
      }
      const price = Number(pData[rowIdx][3]) || 0;
      verifiedItems.push({
        id: String(pData[rowIdx][0]),
        name: String(pData[rowIdx][1]),
        price,
        qty
      });
      serverTotal += price * qty;
      pData[rowIdx][4] = stock - qty;
    }

    const orderId = 'RSZ-' + Math.floor(10000 + Math.random() * 90000);
    const now = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm');

    // Simpan bukti bayar secara PRIVAT (tidak dibagikan publik)
    const proofsFolder = getOrCreateFolder_('ProofsFolderId', PROOFS_FOLDER_NAME);
    const proofName = orderId + '_' + Utilities.getUuid().slice(0, 8) + '_' + (payload.proofFileName || 'bukti.jpg');
    proofFile = saveBase64Image_(payload.proofDataUrl, proofName, proofsFolder, false);

    // Kurangi stok setelah bukti berhasil tersimpan
    for (let i = 1; i < pData.length; i++) {
      prodSheet.getRange(i + 1, 5).setValue(pData[i][4]);
    }

    // Tulis baris pesanan sesuai nama header
    const newRow = new Array(width).fill('');
    const setCol = (name, val) => { if (map[name] !== undefined) newRow[map[name]] = val; };
    setCol('OrderID', orderId);
    setCol('Date', "'" + now);
    setCol('CustomerName', customer);
    setCol('WhatsApp', "'" + whatsapp);
    setCol('Method', 'Pickup di Kasir');
    setCol('Notes', notes);
    setCol('ItemsJSON', JSON.stringify(verifiedItems));
    setCol('Total', serverTotal);
    setCol('PaymentMethod', paymentLabel);
    setCol('PaymentProofFileId', proofFile.getId());
    setCol('PaymentStatus', 'Menunggu Verifikasi');
    setCol('Status', 'Menunggu Verifikasi');

    ordSheet.appendRow(newRow);
    SpreadsheetApp.flush();

    orderObj = {
      id: orderId,
      date: now,
      customer,
      whatsapp,
      method: 'Pickup di Kasir',
      notes,
      items: verifiedItems,
      total: serverTotal,
      paymentMethod: paymentLabel
    };
  } catch (err) {
    if (proofFile) {
      try { proofFile.setTrashed(true); } catch (e) {}
    }
    throw err;
  } finally {
    lock.releaseLock();
  }

  // Kirim notifikasi ke admin di luar lock
  try {
    notifyNewOrder_(orderObj);
  } catch (e) {
    Logger.log('Notif error: ' + e.message);
  }

  return {
    success: true,
    orderId: orderObj.id,
    date: orderObj.date,
    total: orderObj.total,
    paymentMethod: orderObj.paymentMethod,
    method: orderObj.method
  };
}

/* ================= NOTIFIKASI TELEGRAM & WHATSAPP ================= */

function formatOrderMessage_(order, mode) {
  const rp = n => 'Rp ' + Number(n || 0).toLocaleString('id-ID');
  const lines = order.items.map(i =>
    `• ${mode === 'html' ? escapeHtml_(i.name) : i.name} × ${i.qty} (${rp(i.price * i.qty)})`
  ).join('\n');

  if (mode === 'html') {
    return [
      `<b>☕ PESANAN BARU (BUKTI BAYAR MASUK)</b>`,
      `No. Pesanan: <b>${escapeHtml_(order.id)}</b>`,
      `Waktu: ${escapeHtml_(order.date)} WIB`,
      ``,
      `<b>Pelanggan:</b> ${escapeHtml_(order.customer)}`,
      `<b>WhatsApp:</b> ${escapeHtml_(order.whatsapp)}`,
      `<b>Pengambilan:</b> Ambil di Kasir`,
      `<b>Pembayaran:</b> ${escapeHtml_(order.paymentMethod)}`,
      order.notes && order.notes !== '-' ? `<b>Catatan:</b> ${escapeHtml_(order.notes)}` : null,
      ``,
      `<b>Item:</b>`,
      lines,
      ``,
      `<b>TOTAL: ${rp(order.total)}</b>`,
      `<i>Cek bukti transfer di Artisan Console → Live Orders.</i>`
    ].filter(x => x !== null).join('\n');
  }

  return [
    `*☕ PESANAN BARU — RAMU SAZEE*`,
    `No. Pesanan: *${order.id}*`,
    `Waktu: ${order.date} WIB`,
    ``,
    `Pelanggan: ${order.customer}`,
    `WhatsApp: ${order.whatsapp}`,
    `Pengambilan: Ambil di Kasir`,
    `Pembayaran: ${order.paymentMethod}`,
    order.notes && order.notes !== '-' ? `Catatan: ${order.notes}` : null,
    ``,
    `*Item:*`,
    lines,
    ``,
    `*TOTAL: ${rp(order.total)}*`,
    `Bukti bayar telah diunggah. Silakan verifikasi di Admin Console.`
  ].filter(x => x !== null).join('\n');
}

function sendTelegram_(botToken, chatId, htmlText) {
  if (!botToken || !chatId) return { ok: false, detail: 'Bot Token atau Chat ID kosong.' };
  const res = UrlFetchApp.fetch('https://api.telegram.org/bot' + botToken + '/sendMessage', {
    method: 'post',
    contentType: 'application/json',
    payload: JSON.stringify({
      chat_id: chatId,
      text: htmlText,
      parse_mode: 'HTML',
      disable_web_page_preview: true
    }),
    muteHttpExceptions: true
  });
  const code = res.getResponseCode();
  const body = res.getContentText();
  if (code >= 200 && code < 300) return { ok: true, detail: 'Terkirim ke Telegram.' };
  let desc = body;
  try { desc = JSON.parse(body).description || body; } catch (e) {}
  return { ok: false, detail: 'Telegram HTTP ' + code + ': ' + desc };
}

function sendWhatsApp_(provider, apiKey, targetPhone, text) {
  const phone = normalizePhone_(targetPhone);
  if (!phone || !apiKey) return { ok: false, detail: 'Nomor WA Admin atau API Key kosong.' };

  if (provider === 'fonnte') {
    const res = UrlFetchApp.fetch('https://api.fonnte.com/send', {
      method: 'post',
      headers: { Authorization: apiKey },
      payload: { target: phone, message: text, countryCode: '62' },
      muteHttpExceptions: true
    });
    const body = res.getContentText();
    try {
      const p = JSON.parse(body);
      return p.status === true
        ? { ok: true, detail: 'Terkirim via Fonnte.' }
        : { ok: false, detail: 'Fonnte: ' + (p.reason || body) };
    } catch (e) {
      return { ok: res.getResponseCode() >= 200 && res.getResponseCode() < 300, detail: body };
    }
  }

  if (provider === 'callmebot') {
    const url = 'https://api.callmebot.com/whatsapp.php?phone=' + encodeURIComponent(phone) +
                '&text=' + encodeURIComponent(text) +
                '&apikey=' + encodeURIComponent(apiKey);
    const res = UrlFetchApp.fetch(url, { method: 'get', muteHttpExceptions: true });
    const body = res.getContentText();
    if (res.getResponseCode() >= 200 && res.getResponseCode() < 300 && !/error|invalid/i.test(body)) {
      return { ok: true, detail: 'Terkirim via CallMeBot.' };
    }
    return { ok: false, detail: 'CallMeBot: ' + body.slice(0, 140) };
  }

  return { ok: false, detail: 'Gateway WhatsApp tidak aktif.' };
}

function notifyNewOrder_(order) {
  const s = readSettings_();
  if (s.TelegramEnabled === 'true' && s.TelegramBotToken && s.TelegramChatId) {
    sendTelegram_(s.TelegramBotToken, s.TelegramChatId, formatOrderMessage_(order, 'html'));
  }
  if (s.WaProvider && s.WaProvider !== 'none' && s.WaApiKey && s.AdminWA) {
    sendWhatsApp_(s.WaProvider, s.WaApiKey, s.AdminWA, formatOrderMessage_(order, 'text'));
  }
}

/* ================= ENDPOINT AUTENTIKASI & ADMIN ================= */

function isAdminConfigured() {
  const props = PropertiesService.getScriptProperties();
  return Boolean(props.getProperty('ADMIN_USERNAME') && props.getProperty('ADMIN_PASSWORD_HASH'));
}

function verifyAdmin(username, password) {
  const cache = CacheService.getScriptCache();
  const fails = parseInt(cache.get('LOGIN_FAIL') || '0', 10);
  if (fails >= MAX_LOGIN_FAILS) {
    return { ok: false, message: 'Terlalu banyak percobaan gagal. Akun dikunci sementara 15 menit.' };
  }

  const props = PropertiesService.getScriptProperties();
  const storedUser = props.getProperty('ADMIN_USERNAME') || '';
  const storedSalt = props.getProperty('ADMIN_PASSWORD_SALT') || '';
  const storedHash = props.getProperty('ADMIN_PASSWORD_HASH') || '';

  if (!storedUser || !storedHash) {
    return { ok: false, message: 'Akun admin belum dikonfigurasi. Jalankan setupAdminAccess() di Apps Script.' };
  }

  const computed = sha256Hex_(storedSalt + ':' + String(password || ''));
  const userOk = safeEquals_(storedUser, String(username || '').trim());
  const passOk = safeEquals_(storedHash, computed);

  if (userOk && passOk) {
    cache.remove('LOGIN_FAIL');
    const token = Utilities.getUuid() + Utilities.getUuid();
    cache.put('ADM_' + token, storedUser, ADMIN_SESSION_TTL);
    return { ok: true, token, adminName: storedUser };
  }

  const nextFails = fails + 1;
  cache.put('LOGIN_FAIL', String(nextFails), LOCKOUT_SECONDS);
  Utilities.sleep(600); // Perlambat brute-force
  const sisa = Math.max(0, MAX_LOGIN_FAILS - nextFails);
  return {
    ok: false,
    message: sisa > 0
      ? 'Username atau password salah. Sisa percobaan: ' + sisa
      : 'Terlalu banyak percobaan gagal. Akun dikunci sementara 15 menit.'
  };
}

function logoutAdminSession(token) {
  if (token) CacheService.getScriptCache().remove('ADM_' + String(token));
  return true;
}

function changeAdminCredentials(token, currentPassword, newUsername, newPassword) {
  assertAdmin_(token);
  const props = PropertiesService.getScriptProperties();
  const storedSalt = props.getProperty('ADMIN_PASSWORD_SALT') || '';
  const storedHash = props.getProperty('ADMIN_PASSWORD_HASH') || '';

  if (!safeEquals_(storedHash, sha256Hex_(storedSalt + ':' + String(currentPassword || '')))) {
    throw new Error('Password saat ini tidak sesuai.');
  }
  const cleanUser = String(newUsername || '').trim();
  const cleanPass = String(newPassword || '');
  if (cleanUser.length < 4) throw new Error('Username baru minimal 4 karakter.');
  if (cleanPass.length < 8) throw new Error('Password baru minimal 8 karakter.');

  const newSalt = Utilities.getUuid();
  props.setProperty('ADMIN_USERNAME', cleanUser);
  props.setProperty('ADMIN_PASSWORD_SALT', newSalt);
  props.setProperty('ADMIN_PASSWORD_HASH', sha256Hex_(newSalt + ':' + cleanPass));
  return { success: true, adminName: cleanUser };
}

function rotateSecretUrlFromAdmin(token) {
  assertAdmin_(token);
  const newUrl = rotateAdminRouteKey();
  return { success: true, newAdminUrl: newUrl };
}

function getAdminData(token) {
  assertAdmin_(token);
  const s = readSettings_();
  let assetsFolderUrl = '';
  let proofsFolderUrl = '';
  try { assetsFolderUrl = getOrCreateFolder_('AssetsFolderId', ASSETS_FOLDER_NAME).getUrl(); } catch (e) {}
  try { proofsFolderUrl = getOrCreateFolder_('ProofsFolderId', PROOFS_FOLDER_NAME).getUrl(); } catch (e) {}

  const now = new Date();
  return {
    adminName: PropertiesService.getScriptProperties().getProperty('ADMIN_USERNAME') || 'Admin',
    todayStr: Utilities.formatDate(now, TZ, 'yyyy-MM-dd'),
    monthStr: Utilities.formatDate(now, TZ, 'yyyy-MM'),
    weekStartStr: Utilities.formatDate(new Date(now.getTime() - 6 * 86400000), TZ, 'yyyy-MM-dd'),
    products: getProductsList_(),
    orders: getOrdersList_(),
    settings: s,
    bankAccounts: parseBankAccounts_(s.BankAccountsJSON),
    assetsFolderUrl,
    proofsFolderUrl
  };
}

/**
 * Mengambil gambar bukti bayar dari folder PRIVAT hanya untuk admin yang terautentikasi.
 */
function getPaymentProof(token, fileId) {
  assertAdmin_(token);
  if (!fileId) throw new Error('File bukti bayar tidak tersedia.');

  const settings = readSettings_();
  const file = DriveApp.getFileById(String(fileId));
  // Pastikan file benar-benar berasal dari folder ProofsFolderId
  let allowed = false;
  const parents = file.getParents();
  while (parents.hasNext()) {
    if (parents.next().getId() === settings.ProofsFolderId) {
      allowed = true;
      break;
    }
  }
  if (!allowed) throw new Error('Akses file ditolak.');

  const blob = file.getBlob();
  const dataUrl = 'data:' + blob.getContentType() + ';base64,' + Utilities.base64Encode(blob.getBytes());
  return { dataUrl, name: file.getName() };
}

function uploadAssetToDrive(token, dataUrl, fileName) {
  assertAdmin_(token);
  const folder = getOrCreateFolder_('AssetsFolderId', ASSETS_FOLDER_NAME);
  const file = saveBase64Image_(dataUrl, fileName, folder, true);
  return {
    success: true,
    fileId: file.getId(),
    url: 'https://drive.google.com/thumbnail?id=' + file.getId() + '&sz=w1000'
  };
}

function saveProduct(token, prod) {
  assertAdmin_(token);
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName('Products');
    const data = sheet.getDataRange().getValues();
    const imgUrl = String(prod.image || '').trim() || 'https://images.unsplash.com/photo-1509042239860-f550ce710b93?w=600';

    if (prod.id) {
      for (let i = 1; i < data.length; i++) {
        if (String(data[i][0]) === String(prod.id)) {
          sheet.getRange(i + 1, 2, 1, 7).setValues([[
            String(prod.name).trim(),
            String(prod.category).trim(),
            Math.max(0, Number(prod.price) || 0),
            Math.max(0, parseInt(prod.stock, 10) || 0),
            String(prod.desc || '').trim(),
            String(prod.badge || '').trim(),
            imgUrl
          ]]);
          SpreadsheetApp.flush();
          return { success: true, id: prod.id };
        }
      }
    }

    const newId = 'P' + String(Date.now()).slice(-6);
    sheet.appendRow([
      newId,
      String(prod.name).trim(),
      String(prod.category).trim(),
      Math.max(0, Number(prod.price) || 0),
      Math.max(0, parseInt(prod.stock, 10) || 0),
      String(prod.desc || '').trim(),
      String(prod.badge || '').trim(),
      imgUrl
    ]);
    SpreadsheetApp.flush();
    return { success: true, id: newId };
  } finally {
    lock.releaseLock();
  }
}

function deleteProduct(token, id) {
  assertAdmin_(token);
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName('Products');
    const data = sheet.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0]) === String(id)) {
        sheet.deleteRow(i + 1);
        SpreadsheetApp.flush();
        return { success: true };
      }
    }
    return { success: false };
  } finally {
    lock.releaseLock();
  }
}

function updateOrderStatus(token, orderId, newStatus) {
  assertAdmin_(token);
  if (VALID_ORDER_STATUSES.indexOf(newStatus) === -1) {
    throw new Error('Status pesanan tidak valid.');
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const ordSheet = ensureOrdersSheet_();
    const prodSheet = ss.getSheetByName('Products');
    const { map, width } = getHeaderMap_(ordSheet);
    const lastRow = ordSheet.getLastRow();
    if (lastRow < 2) return { success: false };

    const rows = ordSheet.getRange(2, 1, lastRow - 1, width).getValues();
    for (let i = 0; i < rows.length; i++) {
      if (String(rows[i][map['OrderID']]) === String(orderId)) {
        const oldStatus = String(rows[i][map['Status']] || '');
        let items = [];
        try { items = JSON.parse(rows[i][map['ItemsJSON']] || '[]'); } catch (e) {}

        // Kelola pengembalian / pengurangan stok otomatis saat status ditolak/batal berubah
        const pData = prodSheet.getDataRange().getValues();
        if (oldStatus !== 'Ditolak / Batal' && newStatus === 'Ditolak / Batal') {
          items.forEach(it => {
            for (let r = 1; r < pData.length; r++) {
              if (String(pData[r][0]) === String(it.id)) {
                const updated = (Number(pData[r][4]) || 0) + (Number(it.qty) || 0);
                prodSheet.getRange(r + 1, 5).setValue(updated);
                break;
              }
            }
          });
        } else if (oldStatus === 'Ditolak / Batal' && newStatus !== 'Ditolak / Batal') {
          items.forEach(it => {
            for (let r = 1; r < pData.length; r++) {
              if (String(pData[r][0]) === String(it.id)) {
                const cur = Number(pData[r][4]) || 0;
                const need = Number(it.qty) || 0;
                if (cur < need) throw new Error('Stok "' + pData[r][1] + '" tidak cukup untuk mengaktifkan ulang pesanan.');
                prodSheet.getRange(r + 1, 5).setValue(cur - need);
                break;
              }
            }
          });
        }

        const payStatus = newStatus === 'Menunggu Verifikasi'
          ? 'Menunggu Verifikasi'
          : (newStatus === 'Ditolak / Batal' ? 'Pembayaran Ditolak' : 'Terverifikasi (Lunas)');

        ordSheet.getRange(i + 2, map['Status'] + 1).setValue(newStatus);
        if (map['PaymentStatus'] !== undefined) {
          ordSheet.getRange(i + 2, map['PaymentStatus'] + 1).setValue(payStatus);
        }
        SpreadsheetApp.flush();
        return { success: true };
      }
    }
    return { success: false };
  } finally {
    lock.releaseLock();
  }
}

function savePaymentAndBrandSettings(token, cfg) {
  assertAdmin_(token);
  writeSetting_('LogoUrl', String(cfg.LogoUrl || '').trim());
  writeSetting_('ShopAddress', String(cfg.ShopAddress || '').trim());
  writeSetting_('HoursWeekday', String(cfg.HoursWeekday || '').trim());
  writeSetting_('HoursWeekend', String(cfg.HoursWeekend || '').trim());
  writeSetting_('HoursNote', String(cfg.HoursNote || '').trim());
  writeSetting_('ShopEmail', String(cfg.ShopEmail || '').trim());
  writeSetting_('ShopInstagram', String(cfg.ShopInstagram || '').trim().replace(/^@/, ''));
  writeSetting_('MonthlyTarget', String(Math.max(0, Number(cfg.MonthlyTarget) || 0)));
  writeSetting_('AdminWA', normalizePhone_(cfg.AdminWA || ''));

  writeSetting_('QrisEnabled', cfg.QrisEnabled ? 'true' : 'false');
  writeSetting_('QrisMerchantName', String(cfg.QrisMerchantName || '').trim());
  writeSetting_('QrisImageUrl', String(cfg.QrisImageUrl || '').trim());

  writeSetting_('BankEnabled', cfg.BankEnabled ? 'true' : 'false');
  const cleanBanks = Array.isArray(cfg.BankAccounts)
    ? cfg.BankAccounts.map(b => ({
        bank: String(b.bank || '').trim(),
        number: String(b.number || '').trim(),
        name: String(b.name || '').trim()
      })).filter(b => b.bank && b.number)
    : [];
  writeSetting_('BankAccountsJSON', JSON.stringify(cleanBanks));
  SpreadsheetApp.flush();
  return { success: true };
}

function saveNotificationSettings(token, cfg) {
  assertAdmin_(token);
  writeSetting_('AdminWA', normalizePhone_(cfg.AdminWA || ''));
  writeSetting_('WaProvider', String(cfg.WaProvider || 'none'));
  writeSetting_('WaApiKey', String(cfg.WaApiKey || '').trim());
  writeSetting_('TelegramEnabled', cfg.TelegramEnabled ? 'true' : 'false');
  writeSetting_('TelegramBotToken', String(cfg.TelegramBotToken || '').trim());
  writeSetting_('TelegramChatId', String(cfg.TelegramChatId || '').trim());
  SpreadsheetApp.flush();
  return { success: true };
}

function testNotifications(token) {
  assertAdmin_(token);
  const s = readSettings_();
  const sample = {
    id: 'RSZ-TEST',
    date: Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm'),
    customer: 'Uji Coba Notifikasi',
    whatsapp: s.AdminWA || '081234567890',
    method: 'Pickup di Kasir',
    paymentMethod: 'QRIS',
    notes: 'Pesan tes dari RAMU SAZEE Artisan Console.',
    items: [{ name: 'Aren Latte', qty: 1, price: 22000 }],
    total: 22000
  };

  return {
    telegram: s.TelegramEnabled === 'true'
      ? sendTelegram_(s.TelegramBotToken, s.TelegramChatId, formatOrderMessage_(sample, 'html'))
      : { ok: false, skipped: true, detail: 'Nonaktif.' },
    whatsapp: s.WaProvider !== 'none'
      ? sendWhatsApp_(s.WaProvider, s.WaApiKey, s.AdminWA, formatOrderMessage_(sample, 'text'))
      : { ok: false, skipped: true, detail: 'Nonaktif.' }
  };
}