/**
 * SOUQIFY-BH. Free Google Sheets backend
 * -----------------------------------------------------
 * Paste this whole file into Extensions > Apps Script in your
 * Google Sheet, then Deploy > New deployment > Web app.
 *   - Execute as: Me
 *   - Who has access: Anyone
 * Copy the deployment URL into CONFIG.API_URL in index.html, admin.html
 * and gift-bahrain.html.
 *
 * IMPORTANT: every time you edit this file, you must go to
 * Deploy > Manage deployments > (pencil icon) > New version > Deploy,
 * or your live site keeps calling the OLD version of this script.
 *
 * Sheet tabs (created / auto-repaired automatically on first run):
 *   Products:    id | name | description | price | compareAtPrice | image1 | image2
 *                | image3 | image4 | image5 | category | stock | active | featured | bestseller
 *                | giftEnabled | priceINR | compareAtPriceINR | giftBoxEnabled | giftVariantImages
 *   Orders:      id | timestamp | customerName | customerEmail | phone | address | items
 *                | total | paidAmount | paymentMethod | paymentStatus | orderStatus | notes
 *                | trackingNumber | trackingUrl | walletUsed | promoCode | promoDiscount | amountCollected
 *                | orderType | currency | recipientName | recipientPhone | recipientAddress
 *                | recipientLocationLink | deliveryMethod | customScript | customerNote
 *                | designNote | eventType | deliveryDate | deliveryTimeSlot | expiresAt
 *                | razorpayOrderId | razorpayPaymentId
 *   Customers:   id | name | email | phone | passwordHash | salt | createdAt | resetToken
 *                | resetTokenExpiry | referralCode | referredBy | walletBalance | registrationIp
 *                | passwordSet | autoCreated
 *   PromoCodes, Media, Settings, Subscribers, Campaigns, Wishlist, GiveawayEntries,
 *   LoginOtps: see the individual *_HEADERS constants below.
 *
 * CUSTOMER LOGIN (email OTP + optional password. See "CUSTOMER LOGIN /
 * AUTO-ACCOUNT" section further down): a shopper who fills in the delivery
 * details at checkout without being logged in no longer sees a "log in or
 * continue as guest" popup. placeOrder_() itself creates their account for
 * them from those details (no password set), logs them in, and sends the
 * normal welcome email. From then on they log in with just their email + a
 * one-time 6-digit code emailed to them (getLoginOptions_/requestLoginOtp_/
 * verifyLoginOtp_ below). An account that also has a password (set at
 * registerCustomer_ time, OR added later from the Profile tab via
 * setPasswordWithOtp_) can choose "Login with password" instead.
 */

const ADMIN_PASSWORD = 'irshad786'; // <-- set your own admin password

/* ================= store / email branding ================= */
const STORE_NAME = 'Souqify-bh';
const STORE_URL = 'https://souqify-bh.com';
const STORE_LOGO_URL = 'https://souqify-bh.com/android-chrome-192x192.png';
const FROM_NAME = 'Souqify-bh';
const BRAND_COLOR = '#46501B';
const BRAND_COLOR_DARK = '#333C14';
const EMAIL_BRAND_BG = '#E5FFB4';
const HEADER_BG = EMAIL_BRAND_BG;
const BODY_TINT = '#F7F8F0';
const PAGE_BG = '#EDEFE1';
const FOOTER_TINT = '#F0F2E4';
const BORDER_TINT = '#DEE2C9';
const MUTED = '#6E7260';
const MUTED_LIGHT = '#8C8F7C';
const BRAND_INK = '#262B1D';
const BRAND_FONT_STACK = "'Poppins','Century Gothic','Trebuchet MS',Arial,Helvetica,sans-serif";
const BRAND_TAGLINE = 'SHOP MORE. PAY LESS.';
const STORE_WORDMARK_URL = 'https://souqify-bh.com/souqify-wordmark.png';
const SUPPORT_WHATSAPP = '97335184023';

/* ================= Resend email config ================= */
const RESEND_FROM_EMAIL = 'no-reply@souqify-bh.com';
const ADMIN_NOTIFY_EMAIL = 'customercaresouqifybh@gmail.com';
const RESEND_API_URL = 'https://api.resend.com/emails';

function getResendApiKey() {
  const key = PropertiesService.getScriptProperties().getProperty('RESEND_API_KEY');
  if (!key) throw new Error('RESEND_API_KEY is not set. Run setResendApiKey() once from the Apps Script editor.');
  return key;
}
function setResendApiKey() {
  PropertiesService.getScriptProperties().setProperty('RESEND_API_KEY', 're_eZxG7UGL_EscFyvtQyjfuspnq5SBj7rnU');
}
function setRazorpayKeySecret() {
  PropertiesService.getScriptProperties().setProperty('RAZORPAY_KEY_SECRET', 'BIqMqrw3coFLTHxMkZ1nvrBZ');
}
function getRazorpayKeySecret_() {
  return PropertiesService.getScriptProperties().getProperty('RAZORPAY_KEY_SECRET');
}
function setRazorpayWebhookToken() {
  PropertiesService.getScriptProperties().setProperty('RAZORPAY_WEBHOOK_TOKEN', 'e64ee774-c0cc-4725-b3d0-4fc3740d95012882b224-d774-4d9a-92eb-6a75a163c2e2');
}
function getRazorpayWebhookToken_() {
  return PropertiesService.getScriptProperties().getProperty('RAZORPAY_WEBHOOK_TOKEN');
}

function sendViaResend_(to, subject, htmlBody, fromName) {
  const payload = { from: `${fromName || FROM_NAME} <${RESEND_FROM_EMAIL}>`, to: [to], subject: subject, html: htmlBody };
  const options = { method: 'post', contentType: 'application/json', headers: { Authorization: 'Bearer ' + getResendApiKey() }, payload: JSON.stringify(payload), muteHttpExceptions: true };
  const response = UrlFetchApp.fetch(RESEND_API_URL, options);
  const code = response.getResponseCode();
  if (code < 200 || code >= 300) { Logger.log('Resend send failed (' + code + ') for ' + to + ': ' + response.getContentText()); return false; }
  return true;
}

/* ================= generic sheet helpers ================= */
function getSheet_(name, headers) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(name);
  if (!sheet) { sheet = ss.insertSheet(name); sheet.appendRow(headers); }
  ensureHeaders_(sheet, headers);
  return sheet;
}
function ensureHeaders_(sheet, expectedHeaders) {
  const lastCol = sheet.getLastColumn();
  const existing = lastCol ? sheet.getRange(1, 1, 1, lastCol).getValues()[0] : [];
  const missing = expectedHeaders.filter(h => existing.indexOf(h) === -1);
  if (missing.length) sheet.getRange(1, existing.length + 1, 1, missing.length).setValues([missing]);
}
function headerMap_(sheet) {
  const lastCol = sheet.getLastColumn();
  const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
  const map = {};
  headers.forEach((h, i) => { if (h) map[h] = i + 1; });
  return map;
}
function sheetToObjects_(sheet) {
  const values = sheet.getDataRange().getValues();
  const headers = values.shift();
  return values.filter(row => row[0] !== '').map(row => { const obj = {}; headers.forEach((h, i) => obj[h] = (row[i] instanceof Date && DATE_ONLY_FIELDS_[h]) ? ymd_(row[i]) : row[i]); return obj; });
}
// Pre-order dates are plain calendar dates. Google Sheets turns "2026-10-15"
// into a real date cell, so they are converted back to "YYYY-MM-DD" text here
// to stop timezone shifts when the site reads them.
const DATE_ONLY_FIELDS_ = { preorderDate: true, preorderEta: true };
function ymd_(v) {
  if (v instanceof Date) {
    let tz = 'GMT+3';
    try { tz = SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone() || tz; } catch (e) {}
    return Utilities.formatDate(v, tz, 'yyyy-MM-dd');
  }
  return String(v || '').trim().slice(0, 10);
}
function jsonOut_(obj) { return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON); }

const CACHE_TTL_SECONDS = 30;
function getCache_(key) { try { const raw = CacheService.getScriptCache().get(key); return raw ? JSON.parse(raw) : null; } catch (e) { return null; } }
function setCache_(key, obj) { try { CacheService.getScriptCache().put(key, JSON.stringify(obj), CACHE_TTL_SECONDS); } catch (e) {} }
function clearCache_(keys) { try { CacheService.getScriptCache().removeAll(keys); } catch (e) {} }
function isTrue_(v) { return v === true || v === 'TRUE' || v === 1 || v === '1'; }

/* ================= sheet schemas ================= */
const PRODUCT_HEADERS = ['id','name','description','shortDescription','features','moreDetails','price','compareAtPrice','image1','image2','image3','image4','image5','category','stock','active','featured','bestseller','valueAmount','colors','giftEnabled','priceINR','compareAtPriceINR','giftBoxEnabled','giftVariantImages','moa','preorder','preorderDays','preorderDate'];
const ORDER_HEADERS = ['id','timestamp','customerName','customerEmail','phone','address','items','total','paidAmount','paymentMethod','paymentStatus','orderStatus','notes','trackingNumber','trackingUrl','walletUsed','promoCode','promoDiscount','cartOfferDiscount','amountCollected','orderType','currency','recipientName','recipientPhone','recipientAddress','recipientLocationLink','deliveryMethod','customScript','customerNote','designNote','eventType','deliveryDate','deliveryTimeSlot','expiresAt','razorpayOrderId','razorpayPaymentId','shippingFee','deliveryOption','preorderEta'];
const REVIEW_HEADERS = ['id','productId','customerName','customerEmail','rating','text','createdAt'];
const CUSTOMER_HEADERS = ['id','name','email','phone','passwordHash','salt','createdAt','resetToken','resetTokenExpiry','referralCode','referredBy','walletBalance','registrationIp','passwordSet','autoCreated'];
const ADDRESS_HEADERS = ['id','customerId','label','fullName','phone','flat','building','road','block','area','address','isDefault'];
const SETTINGS_HEADERS = ['key','value'];
const SUBSCRIBER_HEADERS = ['email','subscribedAt','status'];
const CAMPAIGN_HEADERS = ['id','subject','sentAt','recipients','theme'];
const RETURN_HEADERS = ['id','orderId','type','customerName','customerEmail','phone','address','items','total','reason','status','refundAmount','trackingNumber','trackingUrl','notes','createdAt','updatedAt'];
const PROMO_HEADERS = ['id','code','discountType','discountValue','minOrderValue','active','createdAt'];
const MEDIA_HEADERS = ['id','videoUrl','title','active','sortOrder','ratio','createdAt'];
const WISHLIST_HEADERS = ['id','customerId','productId','createdAt'];
const GIVEAWAY_HEADERS = ['id','timestamp','customerName','customerEmail','phone','address','deliveryDate','deliveryTimeSlot','eventType','amount','currency','paymentMethod','paymentStatus','expiresAt','razorpayOrderId','razorpayPaymentId','isWinner','notifiedWinner','notes'];
const LOGIN_OTP_HEADERS = ['email','purpose','codeHash','expiresAt','attempts','lastSentAt'];
// Automatic bundle deals shown/applied in the cart (no code needed), e.g.
// "Buy 2 Get 1.000 BHD Off", "Buy 2 Get 1 Free", "Buy 2 Get 10% Off".
// offerType: 'amount' (fixed BHD off per qualifying group), 'free' (cheapest
// item(s) in each group given away), 'percent' (% off the qualifying group).
// scope: 'all' (any product), 'category' (scopeValue = category name), or
// 'product' (scopeValue = comma-separated product ids).
const CART_OFFER_HEADERS = ['id','name','badgeText','offerType','buyQty','freeQty','discountValue','scope','scopeValue','active','createdAt'];

const REFERRAL_REWARD_BHD = 0.200;
const GIFT_MIN_ORDER = { INR: 1000, BHD: 5 };
const MOA_MIN_CART_BHD = 5.000;
const SHIPPING_STANDARD_BHD = 0.600;
const SHIPPING_SAME_DAY_BHD = 1.200;
const MOA_EXEMPT_CATEGORY_KEYWORDS = ['watch']; // category containing "watch" skips the MOA charge
function giftMinOrderFor_(currency, settings) {
  const raw = currency === 'INR' ? settings.giftMinOrderINR : settings.giftMinOrderBHD;
  const n = Number(raw);
  if (n > 0) return n;
  return GIFT_MIN_ORDER[currency];
}
const GIFT_MIN_DELIVERY_GAP_DAYS = 2;
const RETURN_STATUSES = ['Return Scheduled','Picked Up','On the Way to Store','Reached Store','Quality Inspection','Quality Inspection Passed','Refund Issued'];
const REPLACEMENT_STATUSES = ['Replacement Scheduled','Shipped','Product Replaced with Delivery'];
function statusListForType_(type) { return type === 'replacement' ? REPLACEMENT_STATUSES : RETURN_STATUSES; }

function productsSheet_()    { return getSheet_('Products', PRODUCT_HEADERS); }
function ordersSheet_()      { return getSheet_('Orders', ORDER_HEADERS); }
function customersSheet_()   { return getSheet_('Customers', CUSTOMER_HEADERS); }
function settingsSheet_()    { return getSheet_('Settings', SETTINGS_HEADERS); }
function subscribersSheet_() { return getSheet_('Subscribers', SUBSCRIBER_HEADERS); }
function campaignsSheet_()   { return getSheet_('Campaigns', CAMPAIGN_HEADERS); }
function addressesSheet_()   { return getSheet_('Addresses', ADDRESS_HEADERS); }
function reviewsSheet_()     { return getSheet_('Reviews', REVIEW_HEADERS); }
function returnsSheet_()     { return getSheet_('Returns', RETURN_HEADERS); }
function promoCodesSheet_()  { return getSheet_('PromoCodes', PROMO_HEADERS); }
function mediaSheet_()       { return getSheet_('Media', MEDIA_HEADERS); }
function wishlistSheet_()    { return getSheet_('Wishlist', WISHLIST_HEADERS); }
function giveawayEntriesSheet_() { return getSheet_('GiveawayEntries', GIVEAWAY_HEADERS); }
function loginOtpSheet_()    { return getSheet_('LoginOtps', LOGIN_OTP_HEADERS); }
function cartOffersSheet_()  { return getSheet_('CartOffers', CART_OFFER_HEADERS); }

function withImagesArray_(p) {
  const images = [p.image1, p.image2, p.image3, p.image4, p.image5].filter(v => v !== '' && v != null);
  const colorsList = (p.colors || '').toString().split(',').map(c => c.trim()).filter(Boolean);
  let variantImages = {};
  try { if (p.giftVariantImages) { const parsed = JSON.parse(p.giftVariantImages); if (parsed && typeof parsed === 'object') variantImages = parsed; } } catch (e) { variantImages = {}; }
  return Object.assign({}, p, { images, colorsList, variantImages });
}
function reviewSummaries_() {
  const reviews = sheetToObjects_(reviewsSheet_());
  const map = {};
  reviews.forEach(r => { if (!map[r.productId]) map[r.productId] = { sum: 0, count: 0 }; map[r.productId].sum += Number(r.rating) || 0; map[r.productId].count += 1; });
  const out = {};
  Object.keys(map).forEach(pid => { out[pid] = { avgRating: map[pid].sum / map[pid].count, reviewCount: map[pid].count }; });
  return out;
}

/* ================= entry points ================= */
function doGet(e) {
  const action = (e.parameter.action || 'listProducts');
  if (action === 'listProducts') {
    let payload = getCache_('gm_listProducts');
    if (!payload) {
      const summaries = reviewSummaries_();
      const products = sheetToObjects_(productsSheet_()).filter(p => isTrue_(p.active)).map(withImagesArray_)
        .map(p => Object.assign({}, p, summaries[p.id] || { avgRating: 0, reviewCount: 0 }));
      payload = { ok: true, products };
      setCache_('gm_listProducts', payload);
    }
    return jsonOut_(payload);
  }
  if (action === 'getSettings') {
    let payload = getCache_('gm_settings');
    if (!payload) { payload = { ok: true, settings: readSettings_() }; setCache_('gm_settings', payload); }
    return jsonOut_(payload);
  }
  if (action === 'listReviews') {
    const productId = e.parameter.productId;
    let reviews = sheetToObjects_(reviewsSheet_());
    if (productId) reviews = reviews.filter(r => r.productId === productId);
    reviews.sort((a, b) => new Date(b.createdAt) - new Date(a.createdAt));
    return jsonOut_({ ok: true, reviews });
  }
  if (action === 'listMedia') {
    let payload = getCache_('gm_listMedia');
    if (!payload) {
      const media = sheetToObjects_(mediaSheet_()).filter(m => isTrue_(m.active)).sort((a, b) => (Number(a.sortOrder) || 0) - (Number(b.sortOrder) || 0));
      payload = { ok: true, media };
      setCache_('gm_listMedia', payload);
    }
    return jsonOut_(payload);
  }
  if (action === 'listCartOffers') {
    let payload = getCache_('gm_listCartOffers');
    if (!payload) {
      const offers = sheetToObjects_(cartOffersSheet_()).filter(o => isTrue_(o.active));
      payload = { ok: true, offers };
      setCache_('gm_listCartOffers', payload);
    }
    return jsonOut_(payload);
  }
  if (action === 'shareProduct') return shareProductPage_(e.parameter.id || e.parameter.productId || '');
  return jsonOut_({ ok: false, error: 'Unknown GET action' });
}

function shareProductPage_(productId) {
  const notFoundHtml = '<!doctype html><html><head><meta charset="utf-8">' +
    '<meta http-equiv="refresh" content="0; url=' + escapeHtml_(STORE_URL) + '">' +
    '</head><body>Redirecting…</body></html>';
  if (!productId) return HtmlService.createHtmlOutput(notFoundHtml);
  const products = sheetToObjects_(productsSheet_()).map(withImagesArray_);
  const p = products.find(x => x.id === productId);
  if (!p) return HtmlService.createHtmlOutput(notFoundHtml);
  const destUrl = STORE_URL + '/#/product/' + encodeURIComponent(p.id);
  const image = (p.images && p.images[0]) || STORE_LOGO_URL;
  const price = Number(p.price || 0).toFixed(3) + ' BHD';
  const rawShort = (p.shortDescription || p.description || '').toString().split('\n')[0];
  const shortBit = rawShort ? (rawShort.length > 110 ? rawShort.slice(0, 110).trim() + '…' : rawShort) : '';
  const description = '🚚 Free Delivery in Bahrain • ' + price + (shortBit ? ' • ' + shortBit : '');
  const title = p.name + ' - ' + STORE_NAME;
  const html = '<!doctype html><html><head>' +
    '<meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1">' +
    '<title>' + escapeHtml_(title) + '</title>' +
    '<meta name="description" content="' + escapeHtml_(description) + '">' +
    '<meta property="og:type" content="product">' +
    '<meta property="og:title" content="' + escapeHtml_(title) + '">' +
    '<meta property="og:description" content="' + escapeHtml_(description) + '">' +
    '<meta property="og:image" content="' + escapeHtml_(image) + '">' +
    '<meta property="og:url" content="' + escapeHtml_(destUrl) + '">' +
    '<meta property="og:site_name" content="' + escapeHtml_(STORE_NAME) + '">' +
    '<meta property="product:price:amount" content="' + escapeHtml_(String(p.price || '')) + '">' +
    '<meta property="product:price:currency" content="BHD">' +
    '<meta name="twitter:card" content="summary_large_image">' +
    '<meta name="twitter:title" content="' + escapeHtml_(title) + '">' +
    '<meta name="twitter:description" content="' + escapeHtml_(description) + '">' +
    '<meta name="twitter:image" content="' + escapeHtml_(image) + '">' +
    '<meta http-equiv="refresh" content="0; url=' + escapeHtml_(destUrl) + '">' +
    '</head><body style="font-family:sans-serif;text-align:center;padding:60px 20px;">' +
    '<p>Taking you to <b>' + escapeHtml_(p.name) + '</b> on ' + escapeHtml_(STORE_NAME) + '…</p>' +
    '<p><a href="' + escapeHtml_(destUrl) + '">Tap here if you are not redirected</a></p>' +
    '</body></html>';
  return HtmlService.createHtmlOutput(html);
}

// Actions that never change anything the admin screens show. Every OTHER action
// clears the admin cache afterwards, so the admin never sees stale data.
const NO_CACHE_CLEAR_ = { adminLogin:1, adminBootstrap:1, adminBootstrapCore:1, adminBootstrapExtra:1, acctGetData:1, listAllProducts:1,
  listOrdersAdmin:1, listCustomersAdmin:1, listSubscribersAdmin:1, listCampaignsAdmin:1, listReturnsAdmin:1, listPromoCodesAdmin:1, listMediaAdmin:1,
  listGiveawayEntriesAdmin:1, listCartOffersAdmin:1, trackProductView:1, getProductActivity:1, getShippingQuote:1, validatePromoCode:1, getLoginOptions:1,
  listOrdersForCustomer:1, listAddresses:1, listWishlist:1, getCustomerWallet:1, listReturnsForCustomer:1, listActivePromoCodes:1, trackOrder:1,
  saveAbandonedCart:1, clearAbandonedCart:1, getGiveawayEntryStatus:1 };
function doPost(e) {
  let action = '';
  try { action = JSON.parse(e.postData.contents).action || ''; } catch (err) {}
  const out = doPostInner_(e);
  if (!NO_CACHE_CLEAR_[action]) adminCacheClear_();
  return out;
}
function doPostInner_(e) {
  let body;
  try { body = JSON.parse(e.postData.contents); } catch (err) { return jsonOut_({ ok: false, error: 'Bad JSON' }); }

  if (body.event && e.parameter && e.parameter.wh) return handleRazorpayWebhook_(body, e);

  const action = body.action;
  const adminActions = ['addProduct','updateProduct','deleteProduct','listOrdersAdmin','updateOrderStatus','deleteOrder','listAllProducts','updateSettings','listCustomersAdmin','listSubscribersAdmin','sendMarketingCampaign','listCampaignsAdmin','updateReview','deleteReview','addReviewAdmin','sendSampleOrderEmail','createReturnRequest','listReturnsAdmin','updateReturnStatus','deleteReturn','adjustCustomerWallet','listPromoCodesAdmin','addPromoCode','updatePromoCode','deletePromoCode','listMediaAdmin','addMedia','updateMedia','deleteMedia','adminBootstrap','listGiveawayEntriesAdmin','pickGiveawayWinner','updateGiveawayEntry','deleteGiveawayEntry','notifyGiveawayWinner','adminBootstrapCore','adminBootstrapExtra','listCartOffersAdmin','addCartOffer','updateCartOffer','deleteCartOffer','cancelOrderAdmin','adminLogin','acctGetData','acctSaveExpense','acctDeleteExpense','acctMarkReceived'];
  if (adminActions.includes(action) && body.password !== ADMIN_PASSWORD) return jsonOut_({ ok: false, error: 'Invalid admin password' });

  switch (action) {
    case 'placeOrder': return placeOrder_(body);
    case 'getShippingQuote': return getShippingQuote_(body);
    case 'addProduct': return addProduct_(body);
    case 'updateProduct': return updateProduct_(body);
    case 'deleteProduct': return deleteProduct_(body);
    case 'listAllProducts': return jsonOut_({ ok: true, products: sheetToObjects_(productsSheet_()).map(withImagesArray_) });
    case 'listOrdersAdmin': return jsonOut_({ ok: true, orders: sheetToObjects_(ordersSheet_()) });
    case 'updateOrderStatus': return updateOrderStatus_(body);
    case 'deleteOrder': return deleteOrder_(body);
    case 'cancelOrderCustomer': return cancelOrderCustomer_(body);
    case 'cancelOrderAdmin': return cancelOrderAdmin_(body);
    case 'sendSampleOrderEmail': return sendSampleOrderEmail_(body);
    case 'createReturnRequest': return createReturnRequest_(body);
    case 'listReturnsAdmin': return jsonOut_({ ok: true, returns: sheetToObjects_(returnsSheet_()) });
    case 'updateReturnStatus': return updateReturnStatus_(body);
    case 'deleteReturn': return deleteReturn_(body);
    case 'listReturnsForCustomer': return listReturnsForCustomer_(body);
    case 'addReview': return addReview_(body);
    case 'addReviewAdmin': return addReviewAdmin_(body);
    case 'updateReview': return updateReview_(body);
    case 'deleteReview': return deleteReview_(body);
    case 'trackOrder': return trackOrder_(body);
    case 'updateDeliveryStage': return updateDeliveryStage_(body);
    case 'updateSettings': return updateSettings_(body);
    case 'convertPreorder': return convertPreorder_(body);
    case 'makeProductAvailable': return makeProductAvailable_(body);
    case 'setPreorderEta': return setPreorderEta_(body);
    case 'listCustomersAdmin': return jsonOut_({ ok: true, customers: sheetToObjects_(customersSheet_()).map(stripAuthFields_) });
    case 'registerCustomer': return registerCustomer_(body);
    case 'loginCustomer': return loginCustomer_(body);
    case 'getLoginOptions': return getLoginOptions_(body);
    case 'requestLoginOtp': return requestLoginOtp_(body);
    case 'verifyLoginOtp': return verifyLoginOtp_(body);
    case 'setPasswordWithOtp': return setPasswordWithOtp_(body);
    case 'listOrdersForCustomer': return listOrdersForCustomer_(body);
    case 'subscribeNewsletter': return subscribeNewsletter_(body);
    case 'listSubscribersAdmin': return jsonOut_({ ok: true, subscribers: sheetToObjects_(subscribersSheet_()) });
    case 'sendMarketingCampaign': return sendMarketingCampaign_(body);
    case 'listCampaignsAdmin': return jsonOut_({ ok: true, campaigns: sheetToObjects_(campaignsSheet_()) });
    case 'requestPasswordReset': return requestPasswordReset_(body);
    case 'resetPassword': return resetPassword_(body);
    case 'updateProfile': return updateProfile_(body);
    case 'adminLogin': return jsonOut_({ ok: true });
    case 'adminBootstrapCore': return adminBootstrapCore_(body.fresh === true);
    case 'adminBootstrapExtra': return adminBootstrapExtra_(body.fresh === true);
    case 'listAddresses': return listAddresses_(body);
    case 'addAddress': return addAddress_(body);
    case 'updateAddress': return updateAddress_(body);
    case 'deleteAddress': return deleteAddress_(body);
    case 'setDefaultAddress': return setDefaultAddress_(body);
    case 'getCustomerWallet': return getCustomerWallet_(body);
    case 'adjustCustomerWallet': return adjustCustomerWallet_(body);
    case 'validatePromoCode': return validatePromoCode_(body);
    case 'listActivePromoCodes': return jsonOut_({ ok: true, promoCodes: sheetToObjects_(promoCodesSheet_()).filter(p => isTrue_(p.active)).map(p => ({ code: p.code, discountType: p.discountType, discountValue: Number(p.discountValue || 0), minOrderValue: Number(p.minOrderValue || 0) })) });
    case 'listPromoCodesAdmin': return jsonOut_({ ok: true, promoCodes: sheetToObjects_(promoCodesSheet_()) });
    case 'addPromoCode': return addPromoCode_(body);
    case 'updatePromoCode': return updatePromoCode_(body);
    case 'deletePromoCode': return deletePromoCode_(body);
    case 'listMediaAdmin': return jsonOut_({ ok: true, media: sheetToObjects_(mediaSheet_()).sort((a,b) => (Number(a.sortOrder)||0) - (Number(b.sortOrder)||0)) });
    case 'addMedia': return addMedia_(body);
    case 'updateMedia': return updateMedia_(body);
    case 'deleteMedia': return deleteMedia_(body);
    case 'adminBootstrap': return adminBootstrap_();
    case 'listWishlist': return listWishlist_(body);
    case 'toggleWishlist': return toggleWishlist_(body);
    case 'removeFromWishlist': return removeFromWishlist_(body);
    case 'createGiftOrder': return createGiftOrder_(body);
    case 'cancelGiftOrder': return cancelGiftOrder_(body);
    case 'createRazorpayOrder': return createRazorpayOrder_(body);
    case 'verifyRazorpayPayment': return verifyRazorpayPayment_(body);
    case 'submitBenefitPayProof': return submitBenefitPayProof_(body);
    case 'createGiveawayEntry': return createGiveawayEntry_(body);
    case 'getGiveawayEntryStatus': return getGiveawayEntryStatus_(body);
    case 'cancelGiveawayEntry': return cancelGiveawayEntry_(body);
    case 'createGiveawayRazorpayOrder': return createGiveawayRazorpayOrder_(body);
    case 'verifyGiveawayPayment': return verifyGiveawayPayment_(body);
    case 'submitGiveawayBenefitPayProof': return submitGiveawayBenefitPayProof_(body);
    case 'listGiveawayEntriesAdmin': return jsonOut_({ ok: true, entries: sheetToObjects_(giveawayEntriesSheet_()) });
    case 'pickGiveawayWinner': return pickGiveawayWinner_(body);
    case 'updateGiveawayEntry': return updateGiveawayEntry_(body);
    case 'deleteGiveawayEntry': return deleteGiveawayEntry_(body);
    case 'notifyGiveawayWinner': return notifyGiveawayWinner_(body);
    case 'trackProductView': return trackProductView_(body);
    case 'getProductActivity': return getProductActivity_(body);
    case 'listCartOffersAdmin': return jsonOut_({ ok: true, offers: sheetToObjects_(cartOffersSheet_()) });
    case 'addCartOffer': return addCartOffer_(body);
    case 'updateCartOffer': return updateCartOffer_(body);
    case 'deleteCartOffer': return deleteCartOffer_(body);
    case 'saveAbandonedCart': return saveAbandonedCart_(body);
    case 'clearAbandonedCart': return clearAbandonedCart_(body);
    case 'acctGetData': return acctGetData_(body.fresh === true);
    case 'acctSaveExpense': return acctSaveExpense_(body);
    case 'acctDeleteExpense': return acctDeleteExpense_(body);
    case 'acctMarkReceived': return acctMarkReceived_(body);
    default: return jsonOut_({ ok: false, error: 'Unknown POST action' });
  }
}

function adminBootstrap_() {
  const products = sheetToObjects_(productsSheet_()).map(withImagesArray_);
  const orders = sheetToObjects_(ordersSheet_());
  const customers = sheetToObjects_(customersSheet_()).map(stripAuthFields_);
  const settings = readSettings_();
  const subscribers = sheetToObjects_(subscribersSheet_());
  const campaigns = sheetToObjects_(campaignsSheet_());
  const promoCodes = sheetToObjects_(promoCodesSheet_());
  const media = sheetToObjects_(mediaSheet_()).sort((a, b) => (Number(a.sortOrder) || 0) - (Number(b.sortOrder) || 0));
  const returns = sheetToObjects_(returnsSheet_());
  const giveawayEntries = sheetToObjects_(giveawayEntriesSheet_());
  const cartOffers = sheetToObjects_(cartOffersSheet_());
  return jsonOut_({ ok: true, products, orders, customers, settings, subscribers, campaigns, promoCodes, media, returns, giveawayEntries, cartOffers });
}

/* ================= media library ================= */
function addMedia_(body) {
  const videoUrl = (body.videoUrl || '').trim();
  if (!videoUrl) return jsonOut_({ ok: false, error: 'Please paste a Cloudinary video link.' });
  const sheet = mediaSheet_();
  const map = headerMap_(sheet);
  const numCols = sheet.getLastColumn();
  const row = new Array(numCols).fill('');
  const set = (name, val) => { if (map[name]) row[map[name] - 1] = val; };
  const existing = sheetToObjects_(sheet);
  const maxOrder = existing.reduce((m, r) => Math.max(m, Number(r.sortOrder) || 0), 0);
  const id = 'MED-' + new Date().getTime();
  set('id', id); set('videoUrl', videoUrl); set('title', (body.title || '').trim());
  set('active', body.active !== undefined ? !!body.active : true);
  set('sortOrder', body.sortOrder !== undefined ? Number(body.sortOrder) : maxOrder + 1);
  set('ratio', body.ratio || '9:16'); set('createdAt', new Date());
  sheet.appendRow(row);
  clearCache_(['gm_listMedia']);
  return jsonOut_({ ok: true, id });
}
function updateMedia_(body) {
  const sheet = mediaSheet_();
  const map = headerMap_(sheet);
  const idCol = (map['id'] || 1) - 1;
  const values = sheet.getDataRange().getValues();
  for (let i = 1; i < values.length; i++) {
    if (values[i][idCol] === body.id) {
      const row = i + 1;
      const setCell = (name, val) => { if (map[name]) sheet.getRange(row, map[name]).setValue(val); };
      if (body.videoUrl !== undefined) setCell('videoUrl', body.videoUrl.trim());
      if (body.title !== undefined) setCell('title', body.title.trim());
      if (body.active !== undefined) setCell('active', !!body.active);
      if (body.sortOrder !== undefined) setCell('sortOrder', Number(body.sortOrder) || 0);
      if (body.ratio !== undefined) setCell('ratio', body.ratio);
      clearCache_(['gm_listMedia']);
      return jsonOut_({ ok: true });
    }
  }
  return jsonOut_({ ok: false, error: 'Video not found' });
}
function deleteMedia_(body) {
  const sheet = mediaSheet_();
  const map = headerMap_(sheet);
  const idCol = (map['id'] || 1) - 1;
  const values = sheet.getDataRange().getValues();
  for (let i = 1; i < values.length; i++) {
    if (values[i][idCol] === body.id) { sheet.deleteRow(i + 1); clearCache_(['gm_listMedia']); return jsonOut_({ ok: true }); }
  }
  return jsonOut_({ ok: false, error: 'Video not found' });
}

/* ================= settings ================= */
function readSettings_() {
  const rows = sheetToObjects_(settingsSheet_());
  const out = {};
  rows.forEach(r => { out[r.key] = r.value; });
  return out;
}
function updateSettings_(body) {
  const sheet = settingsSheet_();
  const updates = body.settings || {};
  const values = sheet.getDataRange().getValues();
  const existingKeys = {};
  for (let i = 1; i < values.length; i++) existingKeys[values[i][0]] = i + 1;
  Object.keys(updates).forEach(key => {
    const val = updates[key];
    if (existingKeys[key]) sheet.getRange(existingKeys[key], 2).setValue(val);
    else sheet.appendRow([key, val]);
  });
  clearCache_(['gm_settings']);
  return jsonOut_({ ok: true, settings: readSettings_() });
}

/* ================= products ================= */
function imagesFromBody_(body) {
  const imgs = Array.isArray(body.images) ? body.images : [];
  const out = [];
  for (let i = 0; i < 5; i++) out.push(imgs[i] || '');
  return out;
}
function giftVariantImagesJson_(raw) {
  const out = {};
  if (raw && typeof raw === 'object') Object.keys(raw).forEach(k => { const v = (raw[k] || '').toString().trim(); if (v) out[k] = v; });
  try { return JSON.stringify(out); } catch (e) { return '{}'; }
}
/* ================= pre-order helpers ================= */
// Writes the pre-order columns of a product. A pre-order product is kept out
// of the normal catalogue and sold on the Pre-order page instead. The
// estimated delivery is EITHER a fixed date (preorderDate, YYYY-MM-DD) OR a
// number of days counted from the moment the customer orders (preorderDays).
function setPreorderFields_(set, body, isNew) {
  if (body.preorder !== undefined || isNew) set('preorder', !!body.preorder);
  if (body.preorderDays !== undefined || isNew) set('preorderDays', Math.max(0, Math.round(Number(body.preorderDays) || 0)));
  if (body.preorderDate !== undefined || isNew) set('preorderDate', /^\d{4}-\d{2}-\d{2}$/.test(String(body.preorderDate || '').trim()) ? String(body.preorderDate).trim() : '');
}
function bahrainTodayParts_() { return Utilities.formatDate(new Date(), 'GMT+3', 'yyyy-MM-dd').split('-').map(Number); }
function addDaysYmd_(days) {
  const t = bahrainTodayParts_();
  return Utilities.formatDate(new Date(Date.UTC(t[0], t[1] - 1, t[2] + (Number(days) || 0))), 'UTC', 'yyyy-MM-dd');
}
// Estimated delivery date (YYYY-MM-DD) for a pre-order product row.
function preorderEtaFor_(p) {
  const d = String(p.preorderDate || '').trim();
  if (/^\d{4}-\d{2}-\d{2}$/.test(d)) return d;
  return addDaysYmd_(Math.max(0, Math.round(Number(p.preorderDays) || 0)));
}
function productsById_() {
  const byId = {};
  sheetToObjects_(productsSheet_()).forEach(p => { byId[p.id] = p; });
  return byId;
}

function addProduct_(body) {
  const sheet = productsSheet_();
  const map = headerMap_(sheet);
  const numCols = sheet.getLastColumn();
  const row = new Array(numCols).fill('');
  const set = (name, val) => { if (map[name]) row[map[name] - 1] = val; };
  const id = 'P-' + new Date().getTime();
  const imgs = imagesFromBody_(body);
  set('id', id); set('name', body.name || ''); set('description', body.description || '');
  set('shortDescription', body.shortDescription || ''); set('features', body.features || ''); set('moreDetails', body.moreDetails || '');
  set('price', Number(body.price || 0)); set('compareAtPrice', body.compareAtPrice ? Number(body.compareAtPrice) : '');
  imgs.forEach((v, i) => set('image' + (i + 1), v));
  set('category', body.category || ''); set('stock', Number(body.stock || 0));
  set('active', body.active !== undefined ? !!body.active : true);
  set('featured', !!body.featured); set('bestseller', !!body.bestseller);
  set('valueAmount', Number(body.valueAmount) || 0); set('colors', body.colors || '');
  set('giftEnabled', !!body.giftEnabled); set('giftBoxEnabled', !!body.giftBoxEnabled);
  set('priceINR', body.priceINR !== undefined ? Number(body.priceINR || 0) : '');
  set('compareAtPriceINR', body.compareAtPriceINR ? Number(body.compareAtPriceINR) : '');
  set('giftVariantImages', giftVariantImagesJson_(body.giftVariantImages));
  set('moa', !!body.moa);
  setPreorderFields_(set, body, true);
  sheet.appendRow(row);
  clearCache_(['gm_listProducts']);
  return jsonOut_({ ok: true, id });
}
function updateProduct_(body) {
  const sheet = productsSheet_();
  const map = headerMap_(sheet);
  const idCol = (map['id'] || 1) - 1;
  const values = sheet.getDataRange().getValues();
  for (let i = 1; i < values.length; i++) {
    if (values[i][idCol] === body.id) {
      const row = i + 1;
      const setCell = (name, val) => { if (map[name]) sheet.getRange(row, map[name]).setValue(val); };
      if (body.name !== undefined) setCell('name', body.name);
      if (body.description !== undefined) setCell('description', body.description);
      if (body.shortDescription !== undefined) setCell('shortDescription', body.shortDescription);
      if (body.features !== undefined) setCell('features', body.features);
      if (body.moreDetails !== undefined) setCell('moreDetails', body.moreDetails);
      if (body.price !== undefined) setCell('price', Number(body.price));
      if (body.compareAtPrice !== undefined) setCell('compareAtPrice', body.compareAtPrice ? Number(body.compareAtPrice) : '');
      if (Array.isArray(body.images)) { const imgs = imagesFromBody_(body); imgs.forEach((v, idx) => setCell('image' + (idx + 1), v)); }
      if (body.category !== undefined) setCell('category', body.category);
      if (body.stock !== undefined) setCell('stock', Number(body.stock));
      if (body.active !== undefined) setCell('active', !!body.active);
      if (body.featured !== undefined) setCell('featured', !!body.featured);
      if (body.bestseller !== undefined) setCell('bestseller', !!body.bestseller);
      if (body.valueAmount !== undefined) setCell('valueAmount', Number(body.valueAmount) || 0);
      if (body.colors !== undefined) setCell('colors', body.colors);
      if (body.giftEnabled !== undefined) setCell('giftEnabled', !!body.giftEnabled);
      if (body.giftBoxEnabled !== undefined) setCell('giftBoxEnabled', !!body.giftBoxEnabled);
      if (body.priceINR !== undefined) setCell('priceINR', Number(body.priceINR || 0));
      if (body.compareAtPriceINR !== undefined) setCell('compareAtPriceINR', body.compareAtPriceINR ? Number(body.compareAtPriceINR) : '');
      if (body.giftVariantImages !== undefined) setCell('giftVariantImages', giftVariantImagesJson_(body.giftVariantImages));
      if (body.moa !== undefined) setCell('moa', !!body.moa);
      setPreorderFields_(setCell, body, false);
      clearCache_(['gm_listProducts']);
      return jsonOut_({ ok: true });
    }
  }
  return jsonOut_({ ok: false, error: 'Product not found' });
}
function deleteProduct_(body) {
  const sheet = productsSheet_();
  const map = headerMap_(sheet);
  const idCol = (map['id'] || 1) - 1;
  const values = sheet.getDataRange().getValues();
  for (let i = 1; i < values.length; i++) {
    if (values[i][idCol] === body.id) { sheet.deleteRow(i + 1); clearCache_(['gm_listProducts']); return jsonOut_({ ok: true }); }
  }
  return jsonOut_({ ok: false, error: 'Product not found' });
}

/* ================= product reviews ================= */
function customerHasDeliveredProduct_(email, productId) {
  if (!email || !productId) return false;
  email = email.toLowerCase();
  const orders = sheetToObjects_(ordersSheet_());
  return orders.some(o => {
    if ((o.customerEmail || '').toString().toLowerCase() !== email) return false;
    if (o.orderStatus !== 'delivered') return false;
    let items = [];
    try { items = JSON.parse(o.items || '[]'); } catch (err) { return false; }
    return items.some(i => i.id === productId);
  });
}
function addReview_(body) {
  const productId = body.productId;
  const rating = Math.round(Number(body.rating));
  const text = (body.text || '').trim();
  const customerEmail = (body.customerEmail || '').trim().toLowerCase();
  const customerName = (body.customerName || 'Anonymous').trim();
  if (!productId) return jsonOut_({ ok: false, error: 'Missing product.' });
  if (!rating || rating < 1 || rating > 5) return jsonOut_({ ok: false, error: 'Rating must be between 1 and 5 stars.' });
  if (!text) return jsonOut_({ ok: false, error: 'Please write a short review.' });
  if (!customerEmail) return jsonOut_({ ok: false, error: 'Please log in to leave a review.' });
  if (!customerHasDeliveredProduct_(customerEmail, productId)) return jsonOut_({ ok: false, error: "You can review this product once your order for it has been delivered." });
  const sheet = reviewsSheet_();
  const map = headerMap_(sheet);
  const numCols = sheet.getLastColumn();
  const row = new Array(numCols).fill('');
  const set = (name, val) => { if (map[name]) row[map[name] - 1] = val; };
  const id = 'REV-' + new Date().getTime();
  set('id', id); set('productId', productId); set('customerName', customerName); set('customerEmail', customerEmail);
  set('rating', rating); set('text', text); set('createdAt', new Date());
  sheet.appendRow(row);
  clearCache_(['gm_listProducts']);
  return jsonOut_({ ok: true, id });
}
function addReviewAdmin_(body) {
  const productId = body.productId;
  const rating = Math.round(Number(body.rating));
  const text = (body.text || '').trim();
  const customerName = (body.customerName || 'Anonymous').trim();
  if (!productId) return jsonOut_({ ok: false, error: 'Missing product.' });
  if (!rating || rating < 1 || rating > 5) return jsonOut_({ ok: false, error: 'Rating must be between 1 and 5 stars.' });
  if (!text) return jsonOut_({ ok: false, error: 'Please write a short review.' });
  const sheet = reviewsSheet_();
  const map = headerMap_(sheet);
  const numCols = sheet.getLastColumn();
  const row = new Array(numCols).fill('');
  const set = (name, val) => { if (map[name]) row[map[name] - 1] = val; };
  const id = 'REV-' + new Date().getTime();
  set('id', id); set('productId', productId); set('customerName', customerName); set('customerEmail', '');
  set('rating', rating); set('text', text); set('createdAt', new Date());
  sheet.appendRow(row);
  clearCache_(['gm_listProducts']);
  return jsonOut_({ ok: true, id });
}
function updateReview_(body) {
  const sheet = reviewsSheet_();
  const map = headerMap_(sheet);
  const idCol = (map['id'] || 1) - 1;
  const values = sheet.getDataRange().getValues();
  for (let i = 1; i < values.length; i++) {
    if (values[i][idCol] === body.id) {
      const row = i + 1;
      const setCell = (name, val) => { if (map[name]) sheet.getRange(row, map[name]).setValue(val); };
      if (body.rating !== undefined) { const rating = Math.round(Number(body.rating)); if (!rating || rating < 1 || rating > 5) return jsonOut_({ ok: false, error: 'Rating must be between 1 and 5 stars.' }); setCell('rating', rating); }
      if (body.text !== undefined) setCell('text', body.text);
      if (body.customerName !== undefined) setCell('customerName', body.customerName);
      clearCache_(['gm_listProducts']);
      return jsonOut_({ ok: true });
    }
  }
  return jsonOut_({ ok: false, error: 'Review not found' });
}
function deleteReview_(body) {
  const sheet = reviewsSheet_();
  const map = headerMap_(sheet);
  const idCol = (map['id'] || 1) - 1;
  const values = sheet.getDataRange().getValues();
  for (let i = 1; i < values.length; i++) {
    if (values[i][idCol] === body.id) { sheet.deleteRow(i + 1); clearCache_(['gm_listProducts']); return jsonOut_({ ok: true }); }
  }
  return jsonOut_({ ok: false, error: 'Review not found' });
}

/* ================= orders / stock ================= */
function checkAndDeductStock_(items) {
  const sheet = productsSheet_();
  const map = headerMap_(sheet);
  const idCol = (map['id'] || 1) - 1;
  const stockCol = map['stock'];
  const nameCol = map['name'];
  if (!stockCol) return { ok: true };
  const requested = {};
  (items || []).forEach(it => { const id = it && it.id; const qty = Number(it && it.qty || 0); if (!id || qty <= 0) return; requested[id] = (requested[id] || 0) + qty; });
  const ids = Object.keys(requested);
  if (!ids.length) return { ok: true };
  const values = sheet.getDataRange().getValues();
  const rowIndexById = {};
  for (let i = 1; i < values.length; i++) { const id = values[i][idCol]; if (id) rowIndexById[id] = i; }
  const preorderCol = map['preorder'];
  const outOfStock = [];
  ids.forEach(id => {
    const rowIdx = rowIndexById[id];
    if (rowIdx === undefined) return;
    if (preorderCol && isTrue_(values[rowIdx][preorderCol - 1])) { delete requested[id]; return; } // pre-order items have no stock to check
    const currentStock = Number(values[rowIdx][stockCol - 1] || 0);
    if (currentStock < requested[id]) outOfStock.push({ id, name: nameCol ? values[rowIdx][nameCol - 1] : id, available: currentStock });
  });
  if (outOfStock.length) {
    const names = outOfStock.map(o => `${o.name} (only ${o.available} left)`).join(', ');
    return { ok: false, error: 'Sorry, some items in your cart just sold out or dropped in stock: ' + names + '. Please update your cart and try again.', outOfStock };
  }
  ids.forEach(id => { const rowIdx = rowIndexById[id]; if (rowIdx === undefined || requested[id] === undefined) return; const currentStock = Number(values[rowIdx][stockCol - 1] || 0); sheet.getRange(rowIdx + 1, stockCol).setValue(Math.max(0, currentStock - requested[id])); });
  clearCache_(['gm_listProducts']);
  return { ok: true };
}

/* ================= promo codes ================= */
function findPromoByCode_(sheet, map, code) {
  const norm = (code || '').toString().trim().toUpperCase();
  if (!norm || !map['code']) return null;
  const col = map['code'] - 1;
  const values = sheet.getDataRange().getValues();
  for (let i = 1; i < values.length; i++) {
    if ((values[i][col] || '').toString().toUpperCase() === norm) { const obj = {}; Object.keys(map).forEach(h => obj[h] = values[i][map[h] - 1]); return { row: i + 1, data: obj }; }
  }
  return null;
}
function computePromoDiscount_(promo, orderTotal) {
  let discount = 0;
  if (promo.discountType === 'percent') discount = orderTotal * (Number(promo.discountValue || 0) / 100);
  else discount = Number(promo.discountValue || 0);
  return round3_(Math.max(0, Math.min(discount, orderTotal)));
}
function customerAlreadyUsedPromo_(email, code) {
  const sheet = ordersSheet_();
  const map = headerMap_(sheet);
  if (!map['promoCode']) return false;
  const emailCol = (map['customerEmail'] || 4) - 1;
  const codeCol = map['promoCode'] - 1;
  const norm = (code || '').toString().trim().toUpperCase();
  const values = sheet.getDataRange().getValues();
  const statusCol = map['orderStatus'] ? map['orderStatus'] - 1 : -1;
  for (let i = 1; i < values.length; i++) {
    if (statusCol >= 0 && String(values[i][statusCol] || '').toLowerCase() === 'cancelled') continue;
    if ((values[i][emailCol] || '').toString().toLowerCase() === email && (values[i][codeCol] || '').toString().toUpperCase() === norm) return true;
  }
  return false;
}
function evaluatePromoCode_(code, customerEmail, orderTotal) {
  const norm = (code || '').toString().trim().toUpperCase();
  if (!norm) return { ok: false, error: 'Please enter a code.' };
  if (!customerEmail) return { ok: false, error: 'Please log in to your account to use a promo code.' };
  const sheet = promoCodesSheet_();
  const map = headerMap_(sheet);
  const found = findPromoByCode_(sheet, map, norm);
  if (!found) return { ok: false, error: 'This code is not valid.' };
  if (!isTrue_(found.data.active)) return { ok: false, error: 'This code is no longer active.' };
  const minOrderValue = Number(found.data.minOrderValue || 0);
  if (orderTotal < minOrderValue) return { ok: false, error: 'This code needs a cart value of at least ' + minOrderValue.toFixed(3) + ' BHD.' };
  if (customerAlreadyUsedPromo_(customerEmail, norm)) return { ok: false, error: 'You have already used this promo code once.' };
  const discount = computePromoDiscount_(found.data, orderTotal);
  return { ok: true, code: norm, discount, discountType: found.data.discountType, discountValue: Number(found.data.discountValue) };
}
function validatePromoCode_(body) {
  const email = (body.customerEmail || '').trim().toLowerCase();
  const cartTotal = Number(body.cartTotal || 0);
  return jsonOut_(evaluatePromoCode_(body.code, email, cartTotal));
}
function addPromoCode_(body) {
  const code = (body.code || '').trim().toUpperCase();
  if (!code) return jsonOut_({ ok: false, error: 'Please enter a code.' });
  const discountType = body.discountType === 'percent' ? 'percent' : 'fixed';
  const discountValue = Number(body.discountValue || 0);
  const minOrderValue = Number(body.minOrderValue || 0);
  if (discountValue <= 0) return jsonOut_({ ok: false, error: 'Discount value must be greater than 0.' });
  const sheet = promoCodesSheet_();
  const map = headerMap_(sheet);
  if (findPromoByCode_(sheet, map, code)) return jsonOut_({ ok: false, error: 'A code with this name already exists.' });
  const id = 'PROMO-' + new Date().getTime();
  const numCols = sheet.getLastColumn();
  const row = new Array(numCols).fill('');
  const set = (name, val) => { if (map[name]) row[map[name] - 1] = val; };
  set('id', id); set('code', code); set('discountType', discountType); set('discountValue', discountValue);
  set('minOrderValue', minOrderValue); set('active', true); set('createdAt', new Date());
  sheet.appendRow(row);
  return jsonOut_({ ok: true, id });
}
function updatePromoCode_(body) {
  const sheet = promoCodesSheet_();
  const map = headerMap_(sheet);
  const idCol = (map['id'] || 1) - 1;
  const values = sheet.getDataRange().getValues();
  for (let i = 1; i < values.length; i++) {
    if (values[i][idCol] === body.id) {
      const row = i + 1;
      const setCell = (name, val) => { if (map[name]) sheet.getRange(row, map[name]).setValue(val); };
      if (body.discountType !== undefined) setCell('discountType', body.discountType === 'percent' ? 'percent' : 'fixed');
      if (body.discountValue !== undefined) setCell('discountValue', Number(body.discountValue) || 0);
      if (body.minOrderValue !== undefined) setCell('minOrderValue', Number(body.minOrderValue) || 0);
      if (body.active !== undefined) setCell('active', body.active);
      return jsonOut_({ ok: true });
    }
  }
  return jsonOut_({ ok: false, error: 'Code not found.' });
}
function deletePromoCode_(body) {
  const sheet = promoCodesSheet_();
  const map = headerMap_(sheet);
  const idCol = (map['id'] || 1) - 1;
  const values = sheet.getDataRange().getValues();
  for (let i = 1; i < values.length; i++) { if (values[i][idCol] === body.id) { sheet.deleteRow(i + 1); return jsonOut_({ ok: true }); } }
  return jsonOut_({ ok: false, error: 'Code not found.' });
}

/* ================= cart offers (automatic bundle deals) =================
 * Admin-defined deals that apply automatically in the cart — no code to
 * type, works for guests and logged-in customers alike. Each offer scopes
 * to 'all' products, one 'category', or a specific list of 'product' ids.
 *   - 'amount' : Buy X of the scoped items, get a fixed BHD amount off
 *                each qualifying group of X.
 *   - 'free'   : Buy X, get Y free — the Y cheapest items in each group of
 *                (X+Y) qualifying items are discounted to zero.
 *   - 'percent': Buy X, get a percentage off that group's combined price.
 * The frontend computes the same discount client-side (from the same
 * active-offers list plus its own product catalogue) purely for display,
 * but placeOrder_ below always recomputes it here from the item list and
 * the live Products sheet — the client's number is never trusted.
 */
function validateCartOfferBody_(body) {
  const name = (body.name || '').trim();
  if (!name) return { ok: false, error: 'Please name this offer.' };
  const offerType = ['amount', 'free', 'percent', 'bundle'].includes(body.offerType) ? body.offerType : '';
  if (!offerType) return { ok: false, error: 'Please choose an offer type.' };
  const buyQty = Math.round(Number(body.buyQty));
  if (!buyQty || buyQty < 1) return { ok: false, error: 'Buy quantity must be at least 1.' };
  let freeQty = 0, discountValue = 0;
  if (offerType === 'free') {
    freeQty = Math.round(Number(body.freeQty)) || 1;
    if (freeQty < 1) return { ok: false, error: 'Free quantity must be at least 1.' };
  } else {
    discountValue = Number(body.discountValue) || 0;
    if (discountValue <= 0) return { ok: false, error: 'Discount value must be greater than 0.' };
    if (offerType === 'percent' && discountValue > 100) return { ok: false, error: 'Percent off cannot exceed 100.' };
  }
  const scope = ['all', 'category', 'product'].includes(body.scope) ? body.scope : 'all';
  let scopeValue = (body.scopeValue || '').toString().trim();
  if (scope === 'category' && !scopeValue) return { ok: false, error: 'Please choose a category for this offer.' };
  if (scope === 'product' && !scopeValue) return { ok: false, error: 'Please choose at least one product for this offer.' };
  if (scope === 'all') scopeValue = '';
  return { ok: true, name, offerType, buyQty, freeQty, discountValue, scope, scopeValue };
}
function addCartOffer_(body) {
  const v = validateCartOfferBody_(body);
  if (!v.ok) return jsonOut_(v);
  const sheet = cartOffersSheet_();
  const map = headerMap_(sheet);
  const numCols = sheet.getLastColumn();
  const row = new Array(numCols).fill('');
  const set = (name, val) => { if (map[name]) row[map[name] - 1] = val; };
  const id = 'OFFER-' + new Date().getTime();
  set('id', id); set('name', v.name); set('badgeText', (body.badgeText || '').trim());
  set('offerType', v.offerType); set('buyQty', v.buyQty); set('freeQty', v.freeQty);
  set('discountValue', v.discountValue); set('scope', v.scope); set('scopeValue', v.scopeValue);
  set('active', body.active !== undefined ? !!body.active : true); set('createdAt', new Date());
  sheet.appendRow(row);
  clearCache_(['gm_listCartOffers']);
  return jsonOut_({ ok: true, id });
}
function updateCartOffer_(body) {
  const sheet = cartOffersSheet_();
  const map = headerMap_(sheet);
  const idCol = (map['id'] || 1) - 1;
  const values = sheet.getDataRange().getValues();
  for (let i = 1; i < values.length; i++) {
    if (values[i][idCol] === body.id) {
      const row = i + 1;
      const setCell = (name, val) => { if (map[name]) sheet.getRange(row, map[name]).setValue(val); };
      // Full-field edits (name/type/qty/value/scope) are re-validated together,
      // same as creating a new offer; a bare active-toggle skips validation.
      const isFullEdit = body.name !== undefined || body.offerType !== undefined || body.scope !== undefined;
      if (isFullEdit) {
        const current = {}; Object.keys(map).forEach(h => current[h] = values[i][map[h] - 1]);
        const merged = Object.assign({}, current, body);
        const v = validateCartOfferBody_(merged);
        if (!v.ok) return jsonOut_(v);
        setCell('name', v.name); setCell('badgeText', (merged.badgeText || '').trim());
        setCell('offerType', v.offerType); setCell('buyQty', v.buyQty); setCell('freeQty', v.freeQty);
        setCell('discountValue', v.discountValue); setCell('scope', v.scope); setCell('scopeValue', v.scopeValue);
      }
      if (body.active !== undefined) setCell('active', !!body.active);
      clearCache_(['gm_listCartOffers']);
      return jsonOut_({ ok: true });
    }
  }
  return jsonOut_({ ok: false, error: 'Offer not found.' });
}
function deleteCartOffer_(body) {
  const sheet = cartOffersSheet_();
  const map = headerMap_(sheet);
  const idCol = (map['id'] || 1) - 1;
  const values = sheet.getDataRange().getValues();
  for (let i = 1; i < values.length; i++) {
    if (values[i][idCol] === body.id) { sheet.deleteRow(i + 1); clearCache_(['gm_listCartOffers']); return jsonOut_({ ok: true }); }
  }
  return jsonOut_({ ok: false, error: 'Offer not found.' });
}

// True if a unit (one cart item's product) is inside an offer's scope.
function unitMatchesOfferScope_(unit, offer) {
  if (offer.scope === 'all') return true;
  if (offer.scope === 'category') return unit.category && unit.category === offer.scopeValue;
  if (offer.scope === 'product') {
    const ids = (offer.scopeValue || '').split(',').map(s => s.trim()).filter(Boolean);
    return ids.indexOf(unit.id) !== -1;
  }
  return false;
}

// Authoritative discount calculator. items: the cart's [{id, qty, ...}]
// array as sent by the client. Never trusts the client's price/category —
// both are looked up fresh from the Products sheet here. Each unit
// (one item quantity) can only be claimed by ONE offer, so overlapping
// offers on the same products never double-discount the same unit.
function computeCartOfferDiscount_(items) {
  const offers = sheetToObjects_(cartOffersSheet_()).filter(o => isTrue_(o.active));
  if (!offers.length || !Array.isArray(items) || !items.length) return { discount: 0, appliedOffers: [] };

  const products = sheetToObjects_(productsSheet_());
  const productById = {};
  products.forEach(p => { productById[p.id] = p; });

  // Expand into one entry per unit (qty=3 -> 3 entries), so "free the
  // cheapest N" logic can pick individual units rather than whole lines.
  let units = [];
  (items || []).forEach(it => {
    const id = it && it.id;
    const qty = Math.max(0, Math.round(Number(it && it.qty || 0)));
    if (!id || !qty) return;
    const product = productById[id];
    const price = product ? Number(product.price || 0) : Number((it && it.price) || 0);
    const category = product ? (product.category || '') : '';
    for (let n = 0; n < qty; n++) units.push({ id, price, category, used: false });
  });
  if (!units.length) return { discount: 0, appliedOffers: [] };

  let totalDiscount = 0;
  const appliedOffers = [];

  offers.forEach(offer => {
    const buyQty = Math.max(1, Math.round(Number(offer.buyQty) || 1));
    const freeQty = Math.max(0, Math.round(Number(offer.freeQty) || 0));
    const groupSize = offer.offerType === 'free' ? (buyQty + freeQty) : buyQty;
    if (groupSize < 1) return;

    // Cheapest-first, so "free" offers give away the lowest-priced units
    // and so grouping is stable/deterministic across offers.
    const eligible = units
      .map((u, idx) => ({ u, idx }))
      .filter(x => !x.u.used && unitMatchesOfferScope_(x.u, offer))
      .sort((a, b) => a.u.price - b.u.price);

    const numGroups = Math.floor(eligible.length / groupSize);
    if (numGroups < 1) return;

    const usedCount = numGroups * groupSize;
    const usedEntries = eligible.slice(0, usedCount);
    usedEntries.forEach(x => { units[x.idx].used = true; });

    let offerDiscount = 0;
    if (offer.offerType === 'amount') {
      const groupTotal = usedEntries.reduce((s, x) => s + x.u.price, 0);
      offerDiscount = Math.min(numGroups * Number(offer.discountValue || 0), groupTotal);
    } else if (offer.offerType === 'percent') {
      const groupTotal = usedEntries.reduce((s, x) => s + x.u.price, 0);
      offerDiscount = groupTotal * (Number(offer.discountValue || 0) / 100);
    } else if (offer.offerType === 'free') {
      for (let g = 0; g < numGroups; g++) {
        const groupSlice = usedEntries.slice(g * groupSize, (g + 1) * groupSize); // already ascending
        const freeSlice = groupSlice.slice(0, freeQty); // cheapest freeQty of this group
        offerDiscount += freeSlice.reduce((s, x) => s + x.u.price, 0);
      }
    } else if (offer.offerType === 'bundle') {
  for (let g = 0; g < numGroups; g++) {
    const groupSlice = usedEntries.slice(g * groupSize, (g + 1) * groupSize);
    const groupTotal = groupSlice.reduce((s, x) => s + x.u.price, 0);
    offerDiscount += Math.max(0, groupTotal - Number(offer.discountValue || 0));
  }
}
    offerDiscount = round3_(offerDiscount);
    if (offerDiscount > 0) {
      totalDiscount = round3_(totalDiscount + offerDiscount);
      appliedOffers.push({ id: offer.id, name: offer.name, amount: offerDiscount });
    }
  });

  return { discount: totalDiscount, appliedOffers };
}

function isMoaExemptCategory_(category) {
  const c = (category || '').toString().toLowerCase();
  return MOA_EXEMPT_CATEGORY_KEYWORDS.some(k => c.indexOf(k) !== -1);
}
function computeShipping_(items, requestedOption) {
  const byId = {};
  sheetToObjects_(productsSheet_()).forEach(p => { byId[p.id] = p; });
  let subtotal = 0, hasMoa = false, hasExempt = false, hasPreorder = false;
  (items || []).forEach(it => {
    const qty = Math.max(0, Math.round(Number(it && it.qty || 0)));
    const p = it && byId[it.id];
    if (!p || !qty) return;
    if (isTrue_(p.preorder)) hasPreorder = true;
    subtotal += Number(p.price || 0) * qty;
    if (isTrue_(p.moa)) hasMoa = true;
    if (isMoaExemptCategory_(p.category)) hasExempt = true;
  });
  subtotal = round3_(subtotal);
  const chargeApplies = hasMoa && !hasExempt && subtotal < MOA_MIN_CART_BHD;
  const option = (requestedOption === 'same_day' && !hasPreorder) ? 'same_day' : 'standard'; // pre-orders can't be same-day
  const fee = option === 'same_day' ? SHIPPING_SAME_DAY_BHD : (chargeApplies ? SHIPPING_STANDARD_BHD : 0);
  return {
    subtotal, hasMoa, hasExempt, chargeApplies, option, fee: round3_(fee),
    amountToFree: chargeApplies ? round3_(MOA_MIN_CART_BHD - subtotal) : 0,
    standardFee: chargeApplies ? SHIPPING_STANDARD_BHD : 0,
    sameDayFee: SHIPPING_SAME_DAY_BHD
  };
}
function getShippingQuote_(body) { return jsonOut_(Object.assign({ ok: true }, computeShipping_(body.items, body.deliveryOption))); }

const ABANDONED_CART_HEADERS = ['id','sessionId','customerEmail','customerName','items','cartTotal','currency','createdAt','updatedAt','remindersSent','lastReminderAt','recovered'];
function abandonedCartsSheet_() { return getSheet_('AbandonedCarts', ABANDONED_CART_HEADERS); }

const ABANDONED_CART_FIRST_REMINDER_MINUTES = 60;   // send reminder #1 this long after the cart was last touched
const ABANDONED_CART_SECOND_REMINDER_HOURS = 24;    // send reminder #2 this long after reminder #1, if still not ordered
const ABANDONED_CART_MAX_REMINDERS = 2;
const ABANDONED_CART_STALE_DAYS = 14;                // housekeeping: forget carts nobody ever came back for

function findAbandonedCartRow_(sessionId) {
  const sheet = abandonedCartsSheet_();
  const map = headerMap_(sheet);
  const sidCol = (map['sessionId'] || 2) - 1;
  const values = sheet.getDataRange().getValues();
  for (let i = 1; i < values.length; i++) { if (values[i][sidCol] === sessionId) return { sheet, map, row: i + 1, data: values[i] }; }
  return null;
}

// Upserts the cart snapshot for this browser (sessionId). Silently no-ops
// (but still returns ok:true) if there's no valid email yet or the cart is
// empty — there's nothing useful to remind someone about in that case.
function saveAbandonedCart_(body) {
  const sessionId = (body.sessionId || '').toString().trim();
  if (!sessionId) return jsonOut_({ ok: false, error: 'Missing sessionId' });
  const items = Array.isArray(body.items) ? body.items : [];
  const customerEmail = (body.customerEmail || '').toString().trim().toLowerCase();
  if (!customerEmail || customerEmail.indexOf('@') === -1 || !items.length) return jsonOut_({ ok: true, skipped: true });

  const sheet = abandonedCartsSheet_();
  const map = headerMap_(sheet);
  const found = findAbandonedCartRow_(sessionId);
  const now = new Date();
  if (found) {
    const setCell = (name, val) => { if (map[name]) sheet.getRange(found.row, map[name]).setValue(val); };
    setCell('customerEmail', customerEmail);
    setCell('customerName', body.customerName || (map['customerName'] ? found.data[map['customerName'] - 1] : ''));
    setCell('items', JSON.stringify(items));
    setCell('cartTotal', Number(body.cartTotal || 0));
    setCell('currency', body.currency || 'BHD');
    setCell('updatedAt', now);
    setCell('recovered', false);
    setCell('remindersSent', 0);   // cart changed again — restart the reminder clock
    setCell('lastReminderAt', '');
  } else {
    const numCols = sheet.getLastColumn();
    const row = new Array(numCols).fill('');
    const set = (name, val) => { if (map[name]) row[map[name] - 1] = val; };
    set('id', 'AC-' + new Date().getTime()); set('sessionId', sessionId); set('customerEmail', customerEmail);
    set('customerName', body.customerName || ''); set('items', JSON.stringify(items));
    set('cartTotal', Number(body.cartTotal || 0)); set('currency', body.currency || 'BHD');
    set('createdAt', now); set('updatedAt', now); set('remindersSent', 0); set('lastReminderAt', ''); set('recovered', false);
    sheet.appendRow(row);
  }
  return jsonOut_({ ok: true });
}

// Called when the shopper empties their own cart (checkout success, or
// manually removing everything) — stops further reminders for this browser.
function clearAbandonedCart_(body) {
  const sessionId = (body.sessionId || '').toString().trim();
  if (!sessionId) return jsonOut_({ ok: true });
  const found = findAbandonedCartRow_(sessionId);
  if (found && found.map['recovered']) found.sheet.getRange(found.row, found.map['recovered']).setValue(true);
  return jsonOut_({ ok: true });
}

// Called from placeOrder_ right after an order is saved, matched by
// sessionId (most reliable) and/or email (catches the same shopper
// checking out on a different browser/device than the one that abandoned
// the cart). Marks matching rows recovered so no reminder email goes out
// for a cart they already bought.
function markAbandonedCartRecovered_(sessionId, customerEmail) {
  try {
    const sheet = abandonedCartsSheet_();
    const map = headerMap_(sheet);
    const recCol = map['recovered'];
    if (!recCol) return;
    const values = sheet.getDataRange().getValues();
    const sidCol = (map['sessionId'] || 2) - 1;
    const emailCol = (map['customerEmail'] || 3) - 1;
    const email = (customerEmail || '').toString().toLowerCase();
    for (let i = 1; i < values.length; i++) {
      const rowSid = values[i][sidCol];
      const rowEmail = (values[i][emailCol] || '').toString().toLowerCase();
      if ((sessionId && rowSid === sessionId) || (email && rowEmail === email)) sheet.getRange(i + 1, recCol).setValue(true);
    }
  } catch (err) { Logger.log('markAbandonedCartRecovered_ failed: ' + err); }
}

function sendAbandonedCartEmail_(rec) {
  const to = rec.customerEmail;
  if (!to) return false;
  let items = [];
  try { items = JSON.parse(rec.items || '[]'); } catch (err) { return false; }
  if (!items.length) return false;
  const currency = rec.currency === 'INR' ? 'INR' : 'BHD';
  const isFirst = Number(rec.remindersSent || 0) === 0;
  const title = isFirst ? "You left something in your cart 🛒" : "Still thinking it over?";
  const text = isFirst
    ? "You added some great picks to your cart but didn't check out. They're still saved for you — grab them before they sell out."
    : "Your cart is still waiting for you. Complete your order now before these items run out of stock.";
  const body = `
    <p style="font-size:14px;color:#1C1C1E;margin:0 0 10px;">Hi ${escapeHtml_(firstName_(rec.customerName))},</p>
    <h2 style="margin:0 0 10px;font-size:20px;">${title}</h2>
    <p style="font-size:13.5px;color:#6E7260;margin:0 0 20px;">${text}</p>
    <div style="margin-top:6px;">
      <p style="font-size:11.5px;font-weight:800;text-transform:uppercase;letter-spacing:.05em;color:#8C8F7C;margin:0 0 10px;">Your cart</p>
      <table style="width:100%;border-collapse:collapse;">${orderItemRowsHtml_(items, currency)}</table>
      <table style="width:100%;border-collapse:collapse;margin-top:10px;padding-top:10px;border-top:1px solid #E3E7D5;">
        <tr><td style="padding:5px 0;font-size:13px;color:#6E7260;">Cart total</td><td style="padding:5px 0;font-size:13px;text-align:right;font-weight:800;color:#1C1C1E;">${escapeHtml_(formatMoney_(rec.cartTotal, currency))}</td></tr>
      </table>
    </div>
  `;
  return sendBrandEmail_(to, `${isFirst ? '' : 'Reminder: '}You left items in your cart - ${STORE_NAME}`, body, 'Complete your order', STORE_URL);
}

// The scheduled job (see createAbandonedCartTrigger below). Scans every
// row once, decides who's due a reminder, sends it, and does light
// housekeeping (forgets carts nobody returned to after ABANDONED_CART_STALE_DAYS).
function sendAbandonedCartReminders_() {
  const sheet = abandonedCartsSheet_();
  const map = headerMap_(sheet);
  const values = sheet.getDataRange().getValues();
  const now = Date.now();
  const rowsToDelete = [];

  for (let i = 1; i < values.length; i++) {
    const get = (name) => map[name] ? values[i][map[name] - 1] : '';
    const recovered = isTrue_(get('recovered'));
    const email = (get('customerEmail') || '').toString().trim();
    const updatedAtRaw = get('updatedAt');
    const updatedAt = updatedAtRaw ? new Date(updatedAtRaw).getTime() : 0;
    if (!updatedAt) continue;
    const ageDays = (now - updatedAt) / (1000 * 60 * 60 * 24);

    if (recovered || !email) { if (ageDays > ABANDONED_CART_STALE_DAYS) rowsToDelete.push(i + 1); continue; }
    if (ageDays > ABANDONED_CART_STALE_DAYS) { rowsToDelete.push(i + 1); continue; }

    const remindersSent = Number(get('remindersSent') || 0);
    if (remindersSent >= ABANDONED_CART_MAX_REMINDERS) continue;

    const lastReminderAtRaw = get('lastReminderAt');
    const lastReminderAt = lastReminderAtRaw ? new Date(lastReminderAtRaw).getTime() : 0;
    let shouldSend = false;
    if (remindersSent === 0 && (now - updatedAt) / 60000 >= ABANDONED_CART_FIRST_REMINDER_MINUTES) shouldSend = true;
    else if (remindersSent === 1 && lastReminderAt && (now - lastReminderAt) / (1000 * 60 * 60) >= ABANDONED_CART_SECOND_REMINDER_HOURS) shouldSend = true;
    if (!shouldSend) continue;

    const rec = {};
    Object.keys(map).forEach(h => rec[h] = values[i][map[h] - 1]);
    try {
      const sent = sendAbandonedCartEmail_(rec);
      if (sent) {
        if (map['remindersSent']) sheet.getRange(i + 1, map['remindersSent']).setValue(remindersSent + 1);
        if (map['lastReminderAt']) sheet.getRange(i + 1, map['lastReminderAt']).setValue(new Date());
      }
    } catch (err) { Logger.log('Abandoned cart email failed for row ' + (i + 1) + ': ' + err); }
  }

  rowsToDelete.sort((a, b) => b - a).forEach(r => sheet.deleteRow(r)); // bottom-to-top so row numbers stay valid
}

// Run this ONCE from the Apps Script editor (pick it in the function
// dropdown, click ▶ Run, approve the permissions prompt) to schedule
// sendAbandonedCartReminders_ every 30 minutes from now on. Safe to
// re-run later — it clears its own previous trigger first so you never
// end up with two triggers double-sending emails.
function createAbandonedCartTrigger() {
  ScriptApp.getProjectTriggers().forEach(t => { if (t.getHandlerFunction() === 'sendAbandonedCartReminders_') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('sendAbandonedCartReminders_').timeBased().everyMinutes(30).create();
}

/* ================= placeOrder_ (with auto-account creation) =================
 * A shopper who isn't logged in is no longer blocked by a login/guest
 * wall. The checkout form collects name/phone/email/address, and this
 * function:
 *   1. Looks up whether an account already exists for that email.
 *   2. If yes: the order is attached to it as usual, and the response
 *      carries accountExists:true so the frontend can show a short
 *      "log in to see this order" note.
 *   3. If no: a new, passwordless account is created from those details
 *      (see autoCreateOrFindCustomerAccount_ below), the normal welcome
 *      email is sent, and the response carries accountCreated:true plus
 *      the full customer object so the frontend can log the shopper in
 *      immediately without any separate login/register step.
 */
function placeOrder_(body) {
  if (!body.customerEmail) return jsonOut_({ ok: false, error: 'Please enter your email so we can create your order.' });
  const items = Array.isArray(body.items) ? body.items : [];
  if (!items.length) return jsonOut_({ ok: false, error: 'Your cart is empty.' });
  const customerEmail = (body.customerEmail || '').toLowerCase();
  const orderTotal = Number(body.total || 0);

  // Pre-order items (products flagged "preorder" in the Products sheet) are
  // never mixed with normal in-stock items: they are not in stock yet, and
  // they get their own estimated delivery date.
  const productMap_ = productsById_();
  const preorderCount_ = items.filter(it => it && productMap_[it.id] && isTrue_(productMap_[it.id].preorder)).length;
  const isPreorderOrder = preorderCount_ > 0;
  if (isPreorderOrder && preorderCount_ !== items.length) {
    return jsonOut_({ ok: false, error: 'Pre-order items have to be ordered separately from in-stock items. Please check out your pre-order items on their own.' });
  }
  let preorderEta = '';
  const itemsToStore = isPreorderOrder ? items.map(it => {
    const eta = preorderEtaFor_(productMap_[it.id] || {});
    if (!preorderEta || eta > preorderEta) preorderEta = eta;
    return Object.assign({}, it, { preorder: true, eta });
  }) : items;

  const lock = LockService.getScriptLock();
  try { lock.waitLock(30000); } catch (err) { return jsonOut_({ ok: false, error: 'The store is busy right now. Please try placing your order again in a moment.' }); }

  let stockResult, walletUsed = 0, promoDiscount = 0, appliedPromoCode = '', cartOfferDiscount = 0;
  let shipping = { fee: 0, option: 'standard' };
  let acctResult = { accountCreated: false, accountExists: false, customer: null };
  try {
    stockResult = checkAndDeductStock_(items);
    if (!stockResult.ok) return jsonOut_({ ok: false, error: stockResult.error, outOfStock: stockResult.outOfStock || [] });

    acctResult = autoCreateOrFindCustomerAccount_(body, customerEmail);

    // Automatic bundle deals (Cart Offers). No code needed, applies for
    // guests and logged-in customers alike, always recomputed here from the
    // live Products sheet — never trusts a client-supplied discount amount.
    const cartOfferResult = computeCartOfferDiscount_(items);
    cartOfferDiscount = cartOfferResult.discount;
    shipping = computeShipping_(items, body.deliveryOption);

    const promoCodeInput = (body.promoCode || '').trim().toUpperCase();
    if (promoCodeInput) {
      const promoResult = evaluatePromoCode_(promoCodeInput, customerEmail, orderTotal);
      if (!promoResult.ok) { restoreStock_(items); return jsonOut_({ ok: false, error: promoResult.error }); }
      promoDiscount = promoResult.discount;
      appliedPromoCode = promoResult.code;
    }

    const requestedWallet = Number(body.walletAmountUsed || 0);
    if (requestedWallet > 0) {
      const custSheet = customersSheet_();
      const custMap = headerMap_(custSheet);
      const found = findCustomerByEmail_(custSheet, custMap, customerEmail);
      if (found && custMap['walletBalance']) {
        const currentBalance = Number(found.data.walletBalance || 0);
        const remainingAfterPromo = Math.max(0, orderTotal - promoDiscount - cartOfferDiscount + shipping.fee);
        walletUsed = round3_(Math.max(0, Math.min(requestedWallet, currentBalance, remainingAfterPromo)));
        if (walletUsed > 0) {
          custSheet.getRange(found.row, custMap['walletBalance']).setValue(round3_(currentBalance - walletUsed));
          if (acctResult.customer) acctResult.customer.walletBalance = round3_(currentBalance - walletUsed);
        }
      }
    }
  } finally { lock.releaseLock(); }

  const amountCollected = round3_(Math.max(0, orderTotal - promoDiscount - cartOfferDiscount + shipping.fee - walletUsed));

  const sheet = ordersSheet_();
  const map = headerMap_(sheet);
  const numCols = sheet.getLastColumn();
  const row = new Array(numCols).fill('');
  const set = (name, val) => { if (map[name]) row[map[name] - 1] = val; };
  const id = 'ORD-' + Utilities.formatDate(new Date(), 'GMT+3', 'yyMMdd-HHmmss');

  set('id', id); set('timestamp', new Date()); set('customerName', body.customerName || '');
  set('customerEmail', customerEmail); set('phone', body.phone || ''); set('address', body.address || '');
  set('items', JSON.stringify(itemsToStore)); set('total', orderTotal); set('paidAmount', 0);
  set('paymentMethod', body.paymentMethod || ''); set('paymentStatus', 'pending'); set('orderStatus', 'new');
  if (isPreorderOrder) { set('orderType', 'preorder'); set('preorderEta', preorderEta); }
  set('notes', body.notes || ''); set('walletUsed', walletUsed); set('promoCode', appliedPromoCode);
  set('promoDiscount', promoDiscount); set('cartOfferDiscount', cartOfferDiscount); set('amountCollected', amountCollected);
  set('shippingFee', shipping.fee); set('deliveryOption', shipping.option);
  sheet.appendRow(row);
  try { markAbandonedCartRecovered_(body.sessionId || '', customerEmail); } catch (err) {}

  const fullOrder = {
    id, timestamp: new Date(), customerName: body.customerName || '', customerEmail, phone: body.phone || '',
    address: body.address || '', items: JSON.stringify(itemsToStore), total: orderTotal, paidAmount: 0,
    paymentMethod: body.paymentMethod || '', paymentStatus: 'pending', orderStatus: 'new',
    orderType: isPreorderOrder ? 'preorder' : '', preorderEta,
    walletUsed, promoCode: appliedPromoCode, promoDiscount, cartOfferDiscount, amountCollected,
    shippingFee: shipping.fee, deliveryOption: shipping.option
  };
  try { sendOrderConfirmationEmail_(fullOrder); } catch (err) { Logger.log('Order confirmation email failed: ' + err); }
  try { sendAdminOrderNotification_(fullOrder); } catch (err) { Logger.log('Admin order notification failed: ' + err); }

  return jsonOut_({
    ok: true, orderId: id, walletUsed, promoDiscount, cartOfferDiscount, promoCode: appliedPromoCode, amountCollected,
    isPreorder: isPreorderOrder, preorderEta,
    shippingFee: shipping.fee, deliveryOption: shipping.option,
    accountCreated: acctResult.accountCreated, accountExists: acctResult.accountExists, customer: acctResult.customer
  });
}

function listOrdersForCustomer_(body) {
  const email = (body.email || '').trim().toLowerCase();
  if (!email) return jsonOut_({ ok: false, error: 'Missing email.' });
  const orders = sheetToObjects_(ordersSheet_()).filter(o => (o.customerEmail || '').toString().toLowerCase() === email).sort((a, b) => new Date(b.timestamp) - new Date(a.timestamp));
  return jsonOut_({ ok: true, orders });
}

/* ================= gift orders ================= */
function findOrderRow_(orderId) {
  const sheet = ordersSheet_();
  const map = headerMap_(sheet);
  const idCol = (map['id'] || 1) - 1;
  const values = sheet.getDataRange().getValues();
  for (let i = 1; i < values.length; i++) { if (values[i][idCol] === orderId) return { sheet, map, row: i + 1, data: values[i] }; }
  return null;
}
function findOrderByRazorpayOrderId_(rzpOrderId) {
  const sheet = ordersSheet_();
  const map = headerMap_(sheet);
  const col = map['razorpayOrderId'];
  if (!col) return null;
  const values = sheet.getDataRange().getValues();
  for (let i = 1; i < values.length; i++) { if (values[i][col - 1] === rzpOrderId) return { sheet, map, row: i + 1, data: values[i] }; }
  return null;
}
function formatGiftMinOrder_(amount, currency) {
  if (currency === 'INR') return '₹' + Number(amount).toLocaleString('en-IN');
  return Number(amount).toFixed(3) + ' BHD';
}
function bahrainMidnightToday_() {
  const parts = Utilities.formatDate(new Date(), 'GMT+3', 'yyyy-MM-dd').split('-').map(Number);
  return new Date(parts[0], parts[1] - 1, parts[2]);
}
function createGiftOrder_(body) {
  const items = Array.isArray(body.items) ? body.items : [];
  if (!items.length) return jsonOut_({ ok: false, error: 'Your gift cart is empty.' });
  if (!body.customerName || !body.customerEmail || !body.phone) return jsonOut_({ ok: false, error: 'Please fill in your name, email and phone.' });
  if (!body.recipientName || !body.recipientPhone || !body.recipientAddress) return jsonOut_({ ok: false, error: "Please fill in the recipient's name, phone and address." });
  const deliveryMethod = body.deliveryMethod || 'normal';
  if (deliveryMethod === 'custom_script' && !body.customScript) return jsonOut_({ ok: false, error: 'Please describe how you want the surprise delivered.' });
  const currency = body.currency === 'BHD' ? 'BHD' : 'INR';
  const total = Number(body.total || 0);
  if (!(total > 0)) return jsonOut_({ ok: false, error: 'Invalid order total.' });
  const minOrder = giftMinOrderFor_(currency, readSettings_());
  if (minOrder && total < minOrder) return jsonOut_({ ok: false, error: 'Minimum gift order amount is ' + formatGiftMinOrder_(minOrder, currency) + '.' });
  if (!body.deliveryDate) return jsonOut_({ ok: false, error: 'Please choose a delivery date.' });
  if (!body.deliveryTimeSlot) return jsonOut_({ ok: false, error: 'Please choose a delivery time slot.' });
  const deliveryDateParts = String(body.deliveryDate).split('-').map(Number);
  const deliveryDateObj = (deliveryDateParts.length === 3) ? new Date(deliveryDateParts[0], deliveryDateParts[1] - 1, deliveryDateParts[2]) : null;
  const minDeliveryDate = bahrainMidnightToday_();
  minDeliveryDate.setDate(minDeliveryDate.getDate() + GIFT_MIN_DELIVERY_GAP_DAYS);
  if (!deliveryDateObj || isNaN(deliveryDateObj.getTime()) || deliveryDateObj < minDeliveryDate) {
    return jsonOut_({ ok: false, error: 'Please choose a delivery date at least ' + GIFT_MIN_DELIVERY_GAP_DAYS + ' days from today (' + Utilities.formatDate(minDeliveryDate, 'GMT+3', 'd MMM yyyy') + ' or later).' });
  }
  const eventType = (body.eventType || '').toString().trim() || 'Other';
  const sheet = ordersSheet_();
  const map = headerMap_(sheet);
  const numCols = sheet.getLastColumn();
  const row = new Array(numCols).fill('');
  const set = (name, val) => { if (map[name]) row[map[name] - 1] = val; };
  const id = 'GFT-' + Utilities.formatDate(new Date(), 'GMT+3', 'yyMMdd-HHmmss');
  const expiresAt = new Date(Date.now() + 5 * 60 * 1000);
  set('id', id); set('timestamp', new Date()); set('orderType', 'gift'); set('customerName', body.customerName);
  set('customerEmail', (body.customerEmail || '').toLowerCase()); set('phone', body.phone); set('items', JSON.stringify(items));
  set('total', total); set('paidAmount', 0); set('currency', currency);
  set('paymentMethod', currency === 'INR' ? 'Razorpay' : 'BenefitPay/IBAN'); set('paymentStatus', 'pending'); set('orderStatus', 'new');
  set('recipientName', body.recipientName); set('recipientPhone', body.recipientPhone); set('recipientAddress', body.recipientAddress);
  set('recipientLocationLink', body.recipientLocationLink || ''); set('deliveryMethod', deliveryMethod);
  set('customScript', body.customScript || ''); set('customerNote', body.customerNote || ''); set('designNote', body.designNote || '');
  set('eventType', eventType); set('deliveryDate', body.deliveryDate); set('deliveryTimeSlot', body.deliveryTimeSlot);
  set('expiresAt', expiresAt.toISOString());
  sheet.appendRow(row);
  return jsonOut_({ ok: true, orderId: id, currency, expiresAt: expiresAt.toISOString() });
}
function cancelGiftOrder_(body) {
  const found = findOrderRow_(body.orderId);
  if (!found) return jsonOut_({ ok: false, error: 'Order not found' });
  const { sheet, map, row, data } = found;
  const paymentStatus = map['paymentStatus'] ? data[map['paymentStatus'] - 1] : '';
  if (paymentStatus === 'paid') return jsonOut_({ ok: false, error: 'This order is already paid and cannot be cancelled automatically.' });
  if (map['paymentStatus']) sheet.getRange(row, map['paymentStatus']).setValue('cancelled');
  if (map['orderStatus']) sheet.getRange(row, map['orderStatus']).setValue('cancelled');
  return jsonOut_({ ok: true });
}
function createRazorpayOrder_(body) {
  const found = findOrderRow_(body.orderId);
  if (!found) return jsonOut_({ ok: false, error: 'Order not found' });
  const { sheet, map, row, data } = found;
  const expiresAtStr = map['expiresAt'] ? data[map['expiresAt'] - 1] : '';
  if (expiresAtStr && new Date(expiresAtStr).getTime() < Date.now()) return jsonOut_({ ok: false, error: 'expired' });
  const currency = map['currency'] ? data[map['currency'] - 1] : 'INR';
  if (currency !== 'INR') return jsonOut_({ ok: false, error: 'This order is not payable via Razorpay.' });
  const paymentStatus = map['paymentStatus'] ? data[map['paymentStatus'] - 1] : '';
  if (paymentStatus === 'paid') return jsonOut_({ ok: false, error: 'This order is already paid.' });
  if (paymentStatus === 'cancelled') return jsonOut_({ ok: false, error: 'expired' });
  const total = map['total'] ? Number(data[map['total'] - 1]) : 0;
  const amountPaise = Math.round(total * 100);
  const keyId = readSettings_().razorpayKeyId;
  const keySecret = getRazorpayKeySecret_();
  if (!keyId || !keySecret) return jsonOut_({ ok: false, error: 'Online payment is not set up yet. Please contact the store.' });
  const resp = UrlFetchApp.fetch('https://api.razorpay.com/v1/orders', { method: 'post', contentType: 'application/json', headers: { Authorization: 'Basic ' + Utilities.base64Encode(keyId + ':' + keySecret) }, payload: JSON.stringify({ amount: amountPaise, currency: 'INR', receipt: body.orderId, notes: { giftOrderId: body.orderId } }), muteHttpExceptions: true });
  let rzpData;
  try { rzpData = JSON.parse(resp.getContentText()); } catch (e) { rzpData = {}; }
  if (resp.getResponseCode() !== 200 || !rzpData.id) { Logger.log('Razorpay order creation failed: ' + resp.getContentText()); return jsonOut_({ ok: false, error: (rzpData.error && rzpData.error.description) || 'Could not start payment. Please try again.' }); }
  if (map['razorpayOrderId']) sheet.getRange(row, map['razorpayOrderId']).setValue(rzpData.id);
  return jsonOut_({ ok: true, keyId, amount: amountPaise, currency: 'INR', name: STORE_NAME + ' - Gift to Bahrain', razorpayOrderId: rzpData.id });
}
function fetchRazorpayPayment_(paymentId) {
  const keyId = readSettings_().razorpayKeyId;
  const keySecret = getRazorpayKeySecret_();
  if (!keyId || !keySecret) return null;
  const resp = UrlFetchApp.fetch('https://api.razorpay.com/v1/payments/' + encodeURIComponent(paymentId), { method: 'get', headers: { Authorization: 'Basic ' + Utilities.base64Encode(keyId + ':' + keySecret) }, muteHttpExceptions: true });
  if (resp.getResponseCode() !== 200) { Logger.log('fetchRazorpayPayment_ failed (' + resp.getResponseCode() + '): ' + resp.getContentText()); return null; }
  try { return JSON.parse(resp.getContentText()); } catch (e) { return null; }
}
function markGiftOrderPaidIfNeeded_(orderId, razorpayPaymentId) {
  const lock = LockService.getScriptLock();
  try { lock.waitLock(30000); } catch (err) { return { ok: false, error: 'Could not acquire lock' }; }
  try {
    const found = findOrderRow_(orderId);
    if (!found) return { ok: false, error: 'Order not found' };
    const { sheet, map, row, data } = found;
    const currentStatus = map['paymentStatus'] ? data[map['paymentStatus'] - 1] : '';
    if (currentStatus === 'paid') return { ok: true, alreadyPaid: true };
    if (map['paymentStatus']) sheet.getRange(row, map['paymentStatus']).setValue('paid');
    if (map['orderStatus']) sheet.getRange(row, map['orderStatus']).setValue('confirmed');
    if (map['razorpayPaymentId']) sheet.getRange(row, map['razorpayPaymentId']).setValue(razorpayPaymentId || '');
    if (map['paidAmount'] && map['total']) sheet.getRange(row, map['paidAmount']).setValue(sheet.getRange(row, map['total']).getValue());
    return { ok: true, alreadyPaid: false };
  } finally { lock.releaseLock(); }
}
function sendGiftOrderPaidEmails_(orderRow) {
  try {
    const updated = orderRow.sheet.getRange(orderRow.row, 1, 1, orderRow.sheet.getLastColumn()).getValues()[0];
    const order = {};
    Object.keys(orderRow.map).forEach(h => order[h] = updated[orderRow.map[h] - 1]);
    sendOrderConfirmationEmail_(order);
    sendAdminOrderNotification_(order);
  } catch (err) { Logger.log('Order-paid confirmation email failed: ' + err); }
}
function verifyRazorpayPayment_(body) {
  const found = findOrderRow_(body.orderId);
  if (!found) return jsonOut_({ ok: false, error: 'Order not found' });
  const keySecret = getRazorpayKeySecret_();
  if (!keySecret) return jsonOut_({ ok: false, error: 'Online payment is not set up yet. Please contact the store.' });
  const signedPayload = body.razorpay_order_id + '|' + body.razorpay_payment_id;
  const signatureBytes = Utilities.computeHmacSha256Signature(signedPayload, keySecret);
  const expectedSignature = signatureBytes.map(b => ((b < 0 ? b + 256 : b).toString(16)).padStart(2, '0')).join('');
  if (expectedSignature !== body.razorpay_signature) { Logger.log('Razorpay signature mismatch for order ' + body.orderId); return jsonOut_({ ok: false, error: 'Payment verification failed.' }); }
  const result = markGiftOrderPaidIfNeeded_(body.orderId, body.razorpay_payment_id || '');
  if (!result.ok) return jsonOut_(result);
  if (!result.alreadyPaid) sendGiftOrderPaidEmails_(found);
  return jsonOut_({ ok: true });
}
function handleRazorpayWebhook_(body, e) {
  const token = getRazorpayWebhookToken_();
  if (!token || !e.parameter || e.parameter.wh !== token) { Logger.log('Razorpay webhook: bad or missing token'); return jsonOut_({ ok: false, error: 'Unauthorized' }); }
  const event = body.event;
  if (event !== 'payment.captured' && event !== 'order.paid') return jsonOut_({ ok: true, ignored: event });
  const payment = body.payload && body.payload.payment && body.payload.payment.entity;
  if (!payment || !payment.id || !payment.order_id) return jsonOut_({ ok: false, error: 'Malformed webhook payload' });
  const verified = fetchRazorpayPayment_(payment.id);
  if (!verified || verified.status !== 'captured') return jsonOut_({ ok: true, note: 'Payment not confirmed captured on re-check' });
  const orderRow = findOrderByRazorpayOrderId_(verified.order_id);
  if (orderRow) {
    const expectedPaise = Math.round(Number(orderRow.data[orderRow.map['total'] - 1]) * 100);
    if (Number(verified.amount) !== expectedPaise) { Logger.log('Razorpay webhook: amount mismatch for ' + verified.order_id + '. Expected ' + expectedPaise + ', got ' + verified.amount); return jsonOut_({ ok: false, error: 'Amount mismatch' }); }
    const orderId = orderRow.data[(orderRow.map['id'] || 1) - 1];
    const result = markGiftOrderPaidIfNeeded_(orderId, verified.id);
    if (result.ok && !result.alreadyPaid) sendGiftOrderPaidEmails_(orderRow);
    return jsonOut_({ ok: true, orderId, alreadyPaid: !!result.alreadyPaid });
  }
  const entryRow = findGiveawayEntryByRazorpayOrderId_(verified.order_id);
  if (entryRow) {
    const expectedPaise = Math.round(Number(entryRow.data[entryRow.map['amount'] - 1]) * 100);
    if (Number(verified.amount) !== expectedPaise) { Logger.log('Razorpay webhook: giveaway amount mismatch for ' + verified.order_id); return jsonOut_({ ok: false, error: 'Amount mismatch' }); }
    const entryId = entryRow.data[(entryRow.map['id'] || 1) - 1];
    const result = markGiveawayEntryPaidIfNeeded_(entryId, verified.id);
    if (result.ok && !result.alreadyPaid) { try { sendGiveawayWinnerPaymentConfirmedEmail_(entryRow); } catch (err) { Logger.log('Giveaway winner payment email failed: ' + err); } }
    return jsonOut_({ ok: true, entryId, alreadyPaid: !!result.alreadyPaid });
  }
  Logger.log('Razorpay webhook: no order or giveaway entry found for razorpayOrderId ' + verified.order_id);
  return jsonOut_({ ok: false, error: 'No matching order' });
}
function submitBenefitPayProof_(body) {
  const found = findOrderRow_(body.orderId);
  if (!found) return jsonOut_({ ok: false, error: 'Order not found' });
  const { sheet, map, row } = found;
  if (map['paymentStatus']) sheet.getRange(row, map['paymentStatus']).setValue('awaiting_verification');
  return jsonOut_({ ok: true });
}
function updateOrderStatus_(body) {
  const sheet = ordersSheet_();
  const map = headerMap_(sheet);
  const idCol = (map['id'] || 1) - 1;
  const values = sheet.getDataRange().getValues();
  for (let i = 1; i < values.length; i++) {
    if (values[i][idCol] === body.id) {
      const row = i + 1;
      const setCell = (name, val) => { if (map[name]) sheet.getRange(row, map[name]).setValue(val); };
      const prevPaymentStatus = map['paymentStatus'] ? values[i][map['paymentStatus'] - 1] : '';
      if (body.paymentStatus !== undefined) {
        setCell('paymentStatus', body.paymentStatus);
        if (body.paymentStatus === 'paid' && body.paidAmount === undefined) { const totalCol = map['total']; const total = totalCol ? sheet.getRange(row, totalCol).getValue() : 0; setCell('paidAmount', total); }
      }
      if (body.paidAmount !== undefined) setCell('paidAmount', Number(body.paidAmount) || 0);
      if (body.paymentMethod !== undefined) setCell('paymentMethod', body.paymentMethod);
      if (body.orderStatus !== undefined) setCell('orderStatus', String(body.orderStatus).trim().toLowerCase());
      if (body.notes !== undefined) setCell('notes', body.notes);
      if (body.trackingNumber !== undefined) setCell('trackingNumber', String(body.trackingNumber).trim());
      if (body.trackingUrl !== undefined) setCell('trackingUrl', String(body.trackingUrl).trim());
      if (String(body.orderStatus || '').trim().toLowerCase() === 'shipped') {
        const currentTrackingNumber = map['trackingNumber'] ? sheet.getRange(row, map['trackingNumber']).getValue() : '';
        const currentTrackingUrl = map['trackingUrl'] ? sheet.getRange(row, map['trackingUrl']).getValue() : '';
        if (!String(currentTrackingNumber || '').trim()) setCell('trackingNumber', String(body.id || '').trim());
        if (!String(currentTrackingUrl || '').trim()) setCell('trackingUrl', 'https://souqify-bh.com/track');
      }
      const updated = sheet.getRange(row, 1, 1, sheet.getLastColumn()).getValues()[0];
      acctOnStatus_(body.id);
      const order = {};
      Object.keys(map).forEach(h => order[h] = updated[map[h] - 1]);
      try {
        const requestedStatus = body.orderStatus !== undefined ? String(body.orderStatus).trim().toLowerCase() : '';
        if (requestedStatus === 'confirmed') sendOrderStatusEmail_(order, 'confirmed');
        if (requestedStatus === 'delivered') sendOrderStatusEmail_(order, 'delivered');
        if (String(order.orderStatus || '').trim().toLowerCase() === 'shipped' && (requestedStatus === 'shipped' || body.trackingNumber !== undefined || body.trackingUrl !== undefined)) {
          const sent = sendOrderStatusEmail_(order, 'shipped');
          if (!sent) Logger.log('Shipping email could not be sent for order ' + order.id);
        }
        const methodLower = (order.paymentMethod || '').toString().toLowerCase();
        const isCod = methodLower.indexOf('cod') !== -1 || methodLower.indexOf('cash on delivery') !== -1;
        if (body.paymentStatus === 'paid' && prevPaymentStatus !== 'paid' && isCod) sendPaymentReceivedEmail_(order);
      } catch (err) { Logger.log('Order status email failed: ' + err); }
      return jsonOut_({ ok: true });
    }
  }
  return jsonOut_({ ok: false, error: 'Order not found' });
}
/* ================= PRE-ORDERS =================
 * A pre-order is an order whose orderType is 'preorder'. It is collected here
 * (customer details, items, estimated delivery) but no stock is taken and it
 * stays out of the normal Orders flow until the admin converts it:
 *   - convertPreorder        : turns ONE pre-order into a normal order.
 *   - makeProductAvailable   : takes a product OUT of pre-order mode, sets its
 *                              stock, and (optionally) converts every waiting
 *                              pre-order for it in one go.
 *   - setPreorderEta         : changes the estimated delivery date of one order.
 */
function deductStockLenient_(items) {
  // Takes stock for converted pre-orders. Never fails and never goes below 0:
  // the admin decides what is actually available.
  const sheet = productsSheet_();
  const map = headerMap_(sheet);
  const idCol = (map['id'] || 1) - 1;
  const stockCol = map['stock'];
  if (!stockCol) return;
  const qtyById = {};
  (items || []).forEach(it => { const id = it && it.id; const qty = Number(it && it.qty || 0); if (id && qty > 0) qtyById[id] = (qtyById[id] || 0) + qty; });
  const values = sheet.getDataRange().getValues();
  for (let i = 1; i < values.length; i++) {
    const id = values[i][idCol];
    if (qtyById[id]) sheet.getRange(i + 1, stockCol).setValue(Math.max(0, Number(values[i][stockCol - 1] || 0) - qtyById[id]));
  }
  clearCache_(['gm_listProducts']);
}
function convertPreorderCore_(orderId, opts) {
  opts = opts || {};
  const lock = LockService.getScriptLock();
  try { lock.waitLock(30000); } catch (err) { return { ok: false, error: 'The store is busy right now. Please try again in a moment.' }; }
  let snapshot;
  try {
    const found = findOrderRow_(orderId);
    if (!found) return { ok: false, error: 'Order not found.' };
    const { sheet, map, row, data } = found;
    const get = name => map[name] ? data[map[name] - 1] : '';
    if (String(get('orderType') || '') !== 'preorder') return { ok: false, error: 'This order is not a pre-order (or was already converted).' };
    if (String(get('orderStatus') || '').trim().toLowerCase() === 'cancelled') return { ok: false, error: 'This pre-order was cancelled.' };
    let items = [];
    try { items = JSON.parse(get('items') || '[]'); } catch (err) { items = []; }
    deductStockLenient_(items);
    if (map['orderType']) sheet.getRange(row, map['orderType']).setValue('');
    if (map['orderStatus']) sheet.getRange(row, map['orderStatus']).setValue('new');
    if (map['notes']) {
      const stamp = Utilities.formatDate(new Date(), 'GMT+3', 'd MMM yyyy HH:mm');
      const prev = String(get('notes') || '');
      sheet.getRange(row, map['notes']).setValue((prev ? prev + ' | ' : '') + 'Converted from pre-order on ' + stamp);
    }
    snapshot = {};
    Object.keys(map).forEach(h => snapshot[h] = data[map[h] - 1]);
    snapshot.orderType = '';
    snapshot.orderStatus = 'new';
  } finally { lock.releaseLock(); }
  if (opts.sendEmail !== false) { try { sendPreorderAvailableEmail_(snapshot); } catch (err) { Logger.log('Pre-order available email failed: ' + err); } }
  return { ok: true };
}
function convertPreorder_(body) {
  const id = String(body.id || '').trim();
  if (!id) return jsonOut_({ ok: false, error: 'Missing order id.' });
  return jsonOut_(convertPreorderCore_(id, { sendEmail: body.sendEmail !== false }));
}
function makeProductAvailable_(body) {
  const productId = String(body.id || '').trim();
  if (!productId) return jsonOut_({ ok: false, error: 'Missing product id.' });
  const sheet = productsSheet_();
  const map = headerMap_(sheet);
  const idCol = (map['id'] || 1) - 1;
  const values = sheet.getDataRange().getValues();
  let found = false;
  for (let i = 1; i < values.length; i++) {
    if (values[i][idCol] === productId) {
      if (map['preorder']) sheet.getRange(i + 1, map['preorder']).setValue(false);
      if (map['stock'] && body.stock !== undefined && body.stock !== '') sheet.getRange(i + 1, map['stock']).setValue(Math.max(0, Number(body.stock) || 0));
      found = true;
      break;
    }
  }
  if (!found) return jsonOut_({ ok: false, error: 'Product not found.' });
  clearCache_(['gm_listProducts']);
  let converted = 0, waiting = 0;
  const failed = [];
  if (body.convertOrders !== false) {
    const byId = productsById_();
    const orders = sheetToObjects_(ordersSheet_()).filter(o => String(o.orderType || '') === 'preorder' && String(o.orderStatus || '').trim().toLowerCase() !== 'cancelled');
    orders.forEach(o => {
      let items = [];
      try { items = JSON.parse(o.items || '[]'); } catch (err) { items = []; }
      if (!items.some(it => it && it.id === productId)) return;
      // An order with several pre-order products is only converted once EVERY product in it is available.
      if (items.some(it => it && byId[it.id] && isTrue_(byId[it.id].preorder))) { waiting++; return; }
      const r = convertPreorderCore_(o.id, { sendEmail: body.sendEmail !== false });
      if (r.ok) converted++; else failed.push(o.id + ': ' + r.error);
    });
  }
  return jsonOut_({ ok: true, converted, waiting, failed });
}
function setPreorderEta_(body) {
  const id = String(body.id || '').trim();
  const eta = String(body.eta || '').trim();
  if (!id || !/^\d{4}-\d{2}-\d{2}$/.test(eta)) return jsonOut_({ ok: false, error: 'Please choose a valid date.' });
  const found = findOrderRow_(id);
  if (!found) return jsonOut_({ ok: false, error: 'Order not found.' });
  const { sheet, map, row, data } = found;
  if (!map['preorderEta']) return jsonOut_({ ok: false, error: 'Pre-order column missing.' });
  sheet.getRange(row, map['preorderEta']).setValue(eta);
  if (body.notify) {
    const order = {};
    Object.keys(map).forEach(h => order[h] = data[map[h] - 1]);
    order.preorderEta = eta;
    try {
      sendBrandEmail_(order.customerEmail, `Update on your pre-order ${order.id} - ${STORE_NAME}`,
        `<p style="font-size:14px;color:#1C1C1E;margin:0 0 10px;">Hi ${escapeHtml_(firstName_(order.customerName))},</p>
         <h2 style="margin:0 0 6px;font-size:20px;">Your delivery estimate has changed</h2>
         <p style="font-size:13.5px;color:#6E7260;margin:0 0 16px;">Order <strong>${order.id}</strong> is now estimated for delivery on <strong>${escapeHtml_(formatEtaLong_(eta))}</strong>. Thanks for your patience!</p>`,
        'Track my order', trackUrl_(order.id));
    } catch (err) { Logger.log('Pre-order ETA email failed: ' + err); }
  }
  return jsonOut_({ ok: true, preorderEta: eta });
}
function sendPreorderAvailableEmail_(order) {
  const body = `
    <p style="font-size:14px;color:#1C1C1E;margin:0 0 10px;">Hi ${escapeHtml_(firstName_(order.customerName))},</p>
    <h2 style="margin:0 0 6px;font-size:20px;">Your pre-order is now available 🎉</h2>
    <p style="font-size:13.5px;color:#6E7260;margin:0 0 20px;">Good news! The item(s) in order <strong>${order.id}</strong> have arrived. Your order is now being processed like a normal order, and you'll get a confirmation email once it's verified.</p>
    ${orderDetailsBlockHtml_(order)}
  `;
  sendBrandEmail_(order.customerEmail, `Your pre-order ${order.id} is now available - ${STORE_NAME}`, body, 'Track my order', trackUrl_(order.id));
}

/* ================= customer cancels their own order =================
 * Allowed only while orderStatus is still 'new' (before the admin marks it
 * Confirmed) and only if no payment has been taken. Puts the stock back,
 * refunds any wallet credit used, marks the order cancelled, and emails
 * both the customer and the store. Runs under the script lock so it can't
 * race with the admin confirming the same order.
 */
function restoreStock_(items) {
  const sheet = productsSheet_();
  const map = headerMap_(sheet);
  const idCol = (map['id'] || 1) - 1;
  const stockCol = map['stock'];
  if (!stockCol) return;
  const qtyById = {};
  (items || []).forEach(it => { const id = it && it.id; const qty = Number(it && it.qty || 0); if (id && qty > 0) qtyById[id] = (qtyById[id] || 0) + qty; });
  const values = sheet.getDataRange().getValues();
  for (let i = 1; i < values.length; i++) {
    const id = values[i][idCol];
    if (qtyById[id]) sheet.getRange(i + 1, stockCol).setValue(Number(values[i][stockCol - 1] || 0) + qtyById[id]);
  }
  clearCache_(['gm_listProducts']);
}
function cancelOrderCore_(orderId, opts) {
  const byAdmin = !!opts.byAdmin;
  const lock = LockService.getScriptLock();
  try { lock.waitLock(30000); } catch (err) { return { ok: false, error: 'The store is busy right now. Please try again in a moment.' }; }

  let snapshot, walletBalanceAfter, wasPaid = false;
  try {
    const found = findOrderRow_(orderId);
    if (!found) return { ok: false, error: 'Order not found.' };
    const { sheet, map, row, data } = found;
    const get = name => map[name] ? data[map[name] - 1] : '';
    if (!byAdmin && String(get('customerEmail') || '').toLowerCase() !== opts.email) return { ok: false, error: 'Order not found.' };

    const status = String(get('orderStatus') || 'new').trim().toLowerCase();
    const payStatus = String(get('paymentStatus') || '').trim().toLowerCase();
    if (status === 'cancelled') return { ok: false, error: 'This order is already cancelled.', tooLate: true };
    if (!byAdmin) {
      if (status !== 'new') return { ok: false, error: 'Sorry, this order has already been confirmed and can no longer be cancelled here. Please message us on WhatsApp.', tooLate: true };
      if (payStatus === 'paid' || payStatus === 'awaiting_verification') return { ok: false, error: 'A payment has been recorded for this order, so please message us on WhatsApp to cancel it and arrange your refund.', tooLate: true };
    }

    const isGift = String(get('orderType') || '') === 'gift';
    const isPreorder = String(get('orderType') || '') === 'preorder'; // no stock was taken for a pre-order
    const restock = byAdmin ? !!opts.restock : true;
    let items = [];
    try { items = JSON.parse(get('items') || '[]'); } catch (err) { items = []; }
    if (restock && !isGift && !isPreorder) restoreStock_(items);

    const walletUsed = round3_(get('walletUsed'));
    if (walletUsed > 0) {
      const custSheet = customersSheet_();
      const custMap = headerMap_(custSheet);
      const cust = findCustomerByEmail_(custSheet, custMap, String(get('customerEmail') || '').toLowerCase());
      if (cust) walletBalanceAfter = addWalletBalance_(custSheet, custMap, cust.row, walletUsed);
    }

    wasPaid = payStatus === 'paid' || Number(get('paidAmount') || 0) > 0;
    if (map['orderStatus']) sheet.getRange(row, map['orderStatus']).setValue('cancelled');
    if (map['paymentStatus']) sheet.getRange(row, map['paymentStatus']).setValue(wasPaid && byAdmin ? 'refund_due' : 'cancelled');
    if (map['notes']) {
      const stamp = Utilities.formatDate(new Date(), 'GMT+3', 'd MMM yyyy HH:mm');
      const note = (byAdmin ? 'Cancelled by admin' : 'Cancelled by customer') + ' on ' + stamp + (byAdmin && !restock ? ' (items NOT returned to stock)' : '') + (wasPaid && byAdmin ? ' - refund due' : '');
      const prev = String(get('notes') || '');
      sheet.getRange(row, map['notes']).setValue((prev ? prev + ' | ' : '') + note);
    }

    snapshot = {};
    Object.keys(map).forEach(h => snapshot[h] = data[map[h] - 1]);
    snapshot.orderStatus = 'cancelled';
    snapshot.walletUsed = walletUsed;
  } finally { lock.releaseLock(); }

  acctOnStatus_(orderId);
  try { sendOrderCancelledEmail_(snapshot, byAdmin, wasPaid && byAdmin); } catch (err) { Logger.log('Order cancelled email failed: ' + err); }
  const out = { ok: true };
  if (walletBalanceAfter !== undefined) out.walletBalance = walletBalanceAfter;
  if (wasPaid && byAdmin) out.refundDue = true;
  return out;
}
function cancelOrderCustomer_(body) {
  const orderId = String(body.orderId || '').trim();
  const email = String(body.email || '').trim().toLowerCase();
  if (!orderId || !email) return jsonOut_({ ok: false, error: 'Missing order or email.' });
  return jsonOut_(cancelOrderCore_(orderId, { byAdmin: false, email }));
}
function cancelOrderAdmin_(body) {
  const orderId = String(body.id || '').trim();
  if (!orderId) return jsonOut_({ ok: false, error: 'Missing order id.' });
  return jsonOut_(cancelOrderCore_(orderId, { byAdmin: true, restock: body.restock !== false }));
}
function sendOrderCancelledEmail_(order, byAdmin, refundDue) {
  const currency = order.currency === 'INR' ? 'INR' : 'BHD';
  const walletUsed = Number(order.walletUsed || 0);
  const walletLine = walletUsed > 0
    ? `<p style="font-size:13.5px;margin:0 0 16px;background:#F5F7EE;border-radius:10px;padding:12px 14px;"><strong>${formatMoney_(walletUsed, currency)}</strong> you paid from your Souqify wallet has been returned to your wallet.</p>` : '';
  const refundLine = refundDue
    ? `<p style="font-size:13.5px;margin:0 0 16px;background:#F5F7EE;border-radius:10px;padding:12px 14px;">We'll refund the amount you paid (<strong>${formatMoney_(Number(order.paidAmount || order.total) || 0, currency)}</strong>) to your original payment method. Our team will message you on WhatsApp with the details.</p>` : '';
  const intro = byAdmin
    ? `Order <strong>${escapeHtml_(order.id)}</strong> has been cancelled by our team. If you have any questions, please message us on WhatsApp.`
    : `Order <strong>${escapeHtml_(order.id)}</strong> was cancelled at your request. Nothing has been charged.`;
  const body = `
    <p style="font-size:14px;color:#1C1C1E;margin:0 0 10px;">Hi ${escapeHtml_(firstName_(order.customerName))},</p>
    <h2 style="margin:0 0 10px;font-size:20px;">Your order has been cancelled</h2>
    <p style="font-size:13.5px;color:#6E7260;margin:0 0 16px;">${intro}</p>
    ${walletLine}${refundLine}
    ${orderDetailsBlockHtml_(order)}
  `;
  sendBrandEmail_(order.customerEmail, `Order ${order.id} cancelled - ${STORE_NAME}`, body, 'Continue shopping', STORE_URL);
  if (!byAdmin) {
    const adminBody = `
      <h2 style="margin:0 0 6px;font-size:20px;">❌ Order cancelled by customer</h2>
      <p style="font-size:13.5px;color:#6E7260;margin:0 0 18px;">Order <strong>${escapeHtml_(order.id)}</strong> from ${escapeHtml_(order.customerName)} (${escapeHtml_(order.customerEmail)}). Stock was returned automatically.</p>
      ${orderDetailsBlockHtml_(order)}
    `;
    sendBrandEmail_(ADMIN_NOTIFY_EMAIL, `❌ Order ${order.id} cancelled by customer`, adminBody, 'Open admin panel', STORE_URL + '/admin.html');
  }
}

function deleteOrder_(body) {
  const sheet = ordersSheet_();
  const map = headerMap_(sheet);
  const idCol = (map['id'] || 1) - 1;
  const values = sheet.getDataRange().getValues();
  for (let i = 1; i < values.length; i++) { if (values[i][idCol] === body.id) { sheet.deleteRow(i + 1); return jsonOut_({ ok: true }); } }
  return jsonOut_({ ok: false, error: 'Order not found' });
}

/* ================= GIVEAWAY ================= */
function findGiveawayEntryRow_(entryId) {
  const sheet = giveawayEntriesSheet_();
  const map = headerMap_(sheet);
  const idCol = (map['id'] || 1) - 1;
  const values = sheet.getDataRange().getValues();
  for (let i = 1; i < values.length; i++) { if (values[i][idCol] === entryId) return { sheet, map, row: i + 1, data: values[i] }; }
  return null;
}
function findGiveawayEntryByRazorpayOrderId_(rzpOrderId) {
  const sheet = giveawayEntriesSheet_();
  const map = headerMap_(sheet);
  const col = map['razorpayOrderId'];
  if (!col) return null;
  const values = sheet.getDataRange().getValues();
  for (let i = 1; i < values.length; i++) { if (values[i][col - 1] === rzpOrderId) return { sheet, map, row: i + 1, data: values[i] }; }
  return null;
}
const GIVEAWAY_DEFAULT_PRICE = { INR: 149, BHD: 0.7 };
function giveawayPriceFor_(currency, settings) {
  const raw = currency === 'INR' ? settings.giveawayPriceINR : settings.giveawayPriceBHD;
  const n = Number(raw);
  if (n > 0) return n;
  return GIVEAWAY_DEFAULT_PRICE[currency];
}
function isGiveawayWinnerRow_(data, map) { const col = map['isWinner']; if (!col) return false; return isTrue_(data[col - 1]); }
function createGiveawayEntry_(body) {
  const settings = readSettings_();
  if (!isTrue_(settings.giveawayEnabled)) return jsonOut_({ ok: false, error: 'The giveaway is not currently open.' });
  if (!body.customerName || !body.customerEmail || !body.phone) return jsonOut_({ ok: false, error: 'Please fill in your name, email and phone.' });
  if (!body.address) return jsonOut_({ ok: false, error: 'Please fill in your delivery address.' });
  if (!body.deliveryDate) return jsonOut_({ ok: false, error: 'Please choose a preferred delivery date.' });
  if (!body.deliveryTimeSlot) return jsonOut_({ ok: false, error: 'Please choose a delivery time slot.' });
  const deliveryDateParts = String(body.deliveryDate).split('-').map(Number);
  const deliveryDateObj = (deliveryDateParts.length === 3) ? new Date(deliveryDateParts[0], deliveryDateParts[1] - 1, deliveryDateParts[2]) : null;
  const minDeliveryDate = bahrainMidnightToday_();
  minDeliveryDate.setDate(minDeliveryDate.getDate() + GIFT_MIN_DELIVERY_GAP_DAYS);
  if (!deliveryDateObj || isNaN(deliveryDateObj.getTime()) || deliveryDateObj < minDeliveryDate) {
    return jsonOut_({ ok: false, error: 'Please choose a date at least ' + GIFT_MIN_DELIVERY_GAP_DAYS + ' days from today (' + Utilities.formatDate(minDeliveryDate, 'GMT+3', 'd MMM yyyy') + ' or later).' });
  }
  const currency = body.currency === 'BHD' ? 'BHD' : 'INR';
  const eventType = (body.eventType || 'Birthday').toString().trim();
  const hamperPrice = giveawayPriceFor_(currency, settings);
  const sheet = giveawayEntriesSheet_();
  const map = headerMap_(sheet);
  const numCols = sheet.getLastColumn();
  const row = new Array(numCols).fill('');
  const set = (name, val) => { if (map[name]) row[map[name] - 1] = val; };
  const id = 'GWY-' + Utilities.formatDate(new Date(), 'GMT+3', 'yyMMdd-HHmmss');
  set('id', id); set('timestamp', new Date()); set('customerName', body.customerName);
  set('customerEmail', (body.customerEmail || '').toLowerCase()); set('phone', body.phone); set('address', body.address);
  set('deliveryDate', body.deliveryDate); set('deliveryTimeSlot', body.deliveryTimeSlot); set('eventType', eventType);
  set('amount', hamperPrice); set('currency', currency); set('paymentMethod', ''); set('paymentStatus', '');
  set('expiresAt', ''); set('isWinner', false); set('notifiedWinner', false);
  sheet.appendRow(row);
  const entryForEmail = { id, customerName: body.customerName, customerEmail: (body.customerEmail || '').toLowerCase(), amount: hamperPrice, currency };
  try { sendGiveawayEntryEnteredEmail_(entryForEmail); } catch (err) { Logger.log('Giveaway entry confirmation email failed: ' + err); }
  return jsonOut_({ ok: true, entryId: id });
}
function getGiveawayEntryStatus_(body) {
  const found = findGiveawayEntryRow_(body.entryId);
  if (!found) return jsonOut_({ ok: false, error: 'Entry not found.' });
  const { map, data } = found;
  if (!isGiveawayWinnerRow_(data, map)) return jsonOut_({ ok: false, error: 'This entry has not been selected as a winner.' });
  const get = (name) => map[name] ? data[map[name] - 1] : '';
  return jsonOut_({ ok: true, id: get('id'), customerName: get('customerName'), amount: Number(get('amount') || 0), currency: get('currency') || 'INR', paymentStatus: get('paymentStatus') || '' });
}
function cancelGiveawayEntry_(body) {
  const found = findGiveawayEntryRow_(body.entryId);
  if (!found) return jsonOut_({ ok: false, error: 'Entry not found' });
  const { sheet, map, row, data } = found;
  const paymentStatus = map['paymentStatus'] ? data[map['paymentStatus'] - 1] : '';
  if (paymentStatus === 'paid') return jsonOut_({ ok: false, error: 'This entry is already paid and cannot be cancelled automatically.' });
  if (map['paymentStatus']) sheet.getRange(row, map['paymentStatus']).setValue('cancelled');
  return jsonOut_({ ok: true });
}
function createGiveawayRazorpayOrder_(body) {
  const found = findGiveawayEntryRow_(body.entryId);
  if (!found) return jsonOut_({ ok: false, error: 'Entry not found' });
  const { sheet, map, row, data } = found;
  if (!isGiveawayWinnerRow_(data, map)) return jsonOut_({ ok: false, error: 'This entry has not been selected as a winner.' });
  const currency = map['currency'] ? data[map['currency'] - 1] : 'INR';
  if (currency !== 'INR') return jsonOut_({ ok: false, error: 'This entry is not payable via Razorpay.' });
  const paymentStatus = map['paymentStatus'] ? data[map['paymentStatus'] - 1] : '';
  if (paymentStatus === 'paid') return jsonOut_({ ok: false, error: 'This entry is already paid.' });
  const amount = map['amount'] ? Number(data[map['amount'] - 1]) : 0;
  const amountPaise = Math.round(amount * 100);
  const keyId = readSettings_().razorpayKeyId;
  const keySecret = getRazorpayKeySecret_();
  if (!keyId || !keySecret) return jsonOut_({ ok: false, error: 'Online payment is not set up yet. Please contact the store.' });
  const resp = UrlFetchApp.fetch('https://api.razorpay.com/v1/orders', { method: 'post', contentType: 'application/json', headers: { Authorization: 'Basic ' + Utilities.base64Encode(keyId + ':' + keySecret) }, payload: JSON.stringify({ amount: amountPaise, currency: 'INR', receipt: body.entryId, notes: { giveawayEntryId: body.entryId } }), muteHttpExceptions: true });
  let rzpData;
  try { rzpData = JSON.parse(resp.getContentText()); } catch (e) { rzpData = {}; }
  if (resp.getResponseCode() !== 200 || !rzpData.id) { Logger.log('Razorpay giveaway order creation failed: ' + resp.getContentText()); return jsonOut_({ ok: false, error: (rzpData.error && rzpData.error.description) || 'Could not start payment. Please try again.' }); }
  if (map['paymentMethod']) sheet.getRange(row, map['paymentMethod']).setValue('Razorpay');
  if (map['paymentStatus']) sheet.getRange(row, map['paymentStatus']).setValue('pending');
  if (map['razorpayOrderId']) sheet.getRange(row, map['razorpayOrderId']).setValue(rzpData.id);
  return jsonOut_({ ok: true, keyId, amount: amountPaise, currency: 'INR', name: STORE_NAME + ' - Giveaway hamper', razorpayOrderId: rzpData.id });
}
function markGiveawayEntryPaidIfNeeded_(entryId, razorpayPaymentId) {
  const lock = LockService.getScriptLock();
  try { lock.waitLock(30000); } catch (err) { return { ok: false, error: 'Could not acquire lock' }; }
  try {
    const found = findGiveawayEntryRow_(entryId);
    if (!found) return { ok: false, error: 'Entry not found' };
    const { sheet, map, row, data } = found;
    const currentStatus = map['paymentStatus'] ? data[map['paymentStatus'] - 1] : '';
    if (currentStatus === 'paid') return { ok: true, alreadyPaid: true };
    if (map['paymentStatus']) sheet.getRange(row, map['paymentStatus']).setValue('paid');
    if (map['razorpayPaymentId']) sheet.getRange(row, map['razorpayPaymentId']).setValue(razorpayPaymentId || '');
    return { ok: true, alreadyPaid: false };
  } finally { lock.releaseLock(); }
}
function verifyGiveawayPayment_(body) {
  const found = findGiveawayEntryRow_(body.entryId);
  if (!found) return jsonOut_({ ok: false, error: 'Entry not found' });
  const { map, data } = found;
  if (!isGiveawayWinnerRow_(data, map)) return jsonOut_({ ok: false, error: 'This entry has not been selected as a winner.' });
  const keySecret = getRazorpayKeySecret_();
  if (!keySecret) return jsonOut_({ ok: false, error: 'Online payment is not set up yet. Please contact the store.' });
  const signedPayload = body.razorpay_order_id + '|' + body.razorpay_payment_id;
  const signatureBytes = Utilities.computeHmacSha256Signature(signedPayload, keySecret);
  const expectedSignature = signatureBytes.map(b => ((b < 0 ? b + 256 : b).toString(16)).padStart(2, '0')).join('');
  if (expectedSignature !== body.razorpay_signature) { Logger.log('Razorpay signature mismatch for giveaway entry ' + body.entryId); return jsonOut_({ ok: false, error: 'Payment verification failed.' }); }
  const result = markGiveawayEntryPaidIfNeeded_(body.entryId, body.razorpay_payment_id || '');
  if (!result.ok) return jsonOut_(result);
  if (!result.alreadyPaid) { try { sendGiveawayWinnerPaymentConfirmedEmail_(found); } catch (err) { Logger.log('Giveaway winner payment email failed: ' + err); } }
  return jsonOut_({ ok: true });
}
function submitGiveawayBenefitPayProof_(body) {
  const found = findGiveawayEntryRow_(body.entryId);
  if (!found) return jsonOut_({ ok: false, error: 'Entry not found' });
  const { sheet, map, row, data } = found;
  if (!isGiveawayWinnerRow_(data, map)) return jsonOut_({ ok: false, error: 'This entry has not been selected as a winner.' });
  if (map['paymentMethod']) sheet.getRange(row, map['paymentMethod']).setValue('BenefitPay/IBAN');
  if (map['paymentStatus']) sheet.getRange(row, map['paymentStatus']).setValue('awaiting_verification');
  return jsonOut_({ ok: true });
}
function pickGiveawayWinner_(body) {
  const sheet = giveawayEntriesSheet_();
  const map = headerMap_(sheet);
  const values = sheet.getDataRange().getValues();
  const eligibleRows = [];
  for (let i = 1; i < values.length; i++) { const isWinner = map['isWinner'] ? values[i][map['isWinner'] - 1] : false; if (!isTrue_(isWinner)) eligibleRows.push(i); }
  if (!eligibleRows.length) return jsonOut_({ ok: false, error: 'No giveaway entries are available to pick from.' });
  const pickedIndex = eligibleRows[Math.floor(Math.random() * eligibleRows.length)];
  const row = pickedIndex + 1;
  if (map['isWinner']) sheet.getRange(row, map['isWinner']).setValue(true);
  const winnerId = values[pickedIndex][(map['id'] || 1) - 1];
  const winnerName = map['customerName'] ? values[pickedIndex][map['customerName'] - 1] : '';
  return jsonOut_({ ok: true, winnerId, winnerName });
}
function updateGiveawayEntry_(body) {
  const found = findGiveawayEntryRow_(body.id);
  if (!found) return jsonOut_({ ok: false, error: 'Entry not found' });
  const { sheet, map, row, data } = found;
  const prevPaymentStatus = map['paymentStatus'] ? data[map['paymentStatus'] - 1] : '';
  const setCell = (name, val) => { if (map[name]) sheet.getRange(row, map[name]).setValue(val); };
  if (body.isWinner !== undefined) setCell('isWinner', !!body.isWinner);
  if (body.paymentStatus !== undefined) setCell('paymentStatus', body.paymentStatus);
  if (body.notes !== undefined) setCell('notes', body.notes);
  if (body.paymentStatus === 'paid' && prevPaymentStatus !== 'paid') { try { sendGiveawayWinnerPaymentConfirmedEmail_(found); } catch (err) { Logger.log('Giveaway winner payment email failed: ' + err); } }
  return jsonOut_({ ok: true });
}
function deleteGiveawayEntry_(body) {
  const found = findGiveawayEntryRow_(body.id);
  if (!found) return jsonOut_({ ok: false, error: 'Entry not found' });
  found.sheet.deleteRow(found.row);
  return jsonOut_({ ok: true });
}
function sendGiveawayEntryEnteredEmail_(entry) {
  const to = entry.customerEmail;
  if (!to) return;
  const settings = readSettings_();
  const hamperName = settings.giveawayHamperName || 'Birthday & Anniversary Hamper';
  const priceLabel = formatMoney_(entry.amount, entry.currency);
  const body = `
    <p style="font-size:14px;color:#1C1C1E;margin:0 0 10px;">Hi ${escapeHtml_(firstName_(entry.customerName))},</p>
    <h2 style="margin:0 0 10px;font-size:20px;">🎉 You're entered. For free!</h2>
    <p style="font-size:13.5px;color:#6E7260;margin:0 0 16px;">
      Entry <strong>${escapeHtml_(entry.id)}</strong> for our <strong>${escapeHtml_(hamperName)}</strong> giveaway is confirmed .
      entering costs nothing. One lucky winner is picked at random. If you're picked, we'll email you
      personally with a link to pay just ${priceLabel} for the hamper itself, so we can arrange delivery.
    </p>
    <div class="info-box" style="background:#F5F7EE;border-radius:10px;padding:14px;font-size:13px;color:#6E7260;">
      Meanwhile, you're always welcome to send an affordable hamper to Bahrain, from anywhere, anytime.
    </div>
  `;
  sendBrandEmail_(to, `You're entered (free) - ${hamperName} giveaway`, body, 'Send a hamper to Bahrain', STORE_URL + '/gift-bahrain.html');
}
function notifyGiveawayWinner_(body) {
  const found = findGiveawayEntryRow_(body.id);
  if (!found) return jsonOut_({ ok: false, error: 'Entry not found' });
  const { sheet, map, row, data } = found;
  const to = map['customerEmail'] ? data[map['customerEmail'] - 1] : '';
  if (!to) return jsonOut_({ ok: false, error: 'This entry has no email on file.' });
  const settings = readSettings_();
  const hamperName = settings.giveawayHamperName || 'Birthday & Anniversary Hamper';
  const name = map['customerName'] ? data[map['customerName'] - 1] : '';
  const amount = map['amount'] ? Number(data[map['amount'] - 1]) : 0;
  const currency = map['currency'] ? data[map['currency'] - 1] : 'INR';
  const entryId = map['id'] ? data[map['id'] - 1] : body.id;
  const priceLabel = formatMoney_(amount, currency);
  const claimUrl = STORE_URL + '/giveaway-bahrain.html?claim=' + encodeURIComponent(entryId);
  const bodyHtml = `
    <p style="font-size:14px;color:#1C1C1E;margin:0 0 10px;">Hi ${escapeHtml_(firstName_(name))},</p>
    <h2 style="margin:0 0 10px;font-size:20px;">🏆 Congratulations. You won!</h2>
    <p style="font-size:13.5px;color:#6E7260;margin:0 0 16px;">
      You're our lucky winner of the <strong>${escapeHtml_(hamperName)}</strong> giveaway! Your entry was free .
      to have the hamper prepared and delivered, please pay <strong>${priceLabel}</strong> using the button below.
      Once that's done we'll be in touch shortly to arrange delivery.
    </p>
  `;
  sendBrandEmail_(to, `🏆 You won the ${hamperName} giveaway!`, bodyHtml, `Pay ${priceLabel} to claim your hamper`, claimUrl);
  if (map['notifiedWinner']) sheet.getRange(row, map['notifiedWinner']).setValue(true);
  if (map['paymentStatus'] && !data[map['paymentStatus'] - 1]) sheet.getRange(row, map['paymentStatus']).setValue('pending');
  return jsonOut_({ ok: true });
}
function sendGiveawayWinnerPaymentConfirmedEmail_(entryRow) {
  const updated = entryRow.sheet.getRange(entryRow.row, 1, 1, entryRow.sheet.getLastColumn()).getValues()[0];
  const entry = {};
  Object.keys(entryRow.map).forEach(h => entry[h] = updated[entryRow.map[h] - 1]);
  const to = entry.customerEmail;
  if (!to) return;
  const settings = readSettings_();
  const hamperName = settings.giveawayHamperName || 'Birthday & Anniversary Hamper';
  const priceLabel = formatMoney_(Number(entry.amount || 0), entry.currency);
  const body = `
    <p style="font-size:14px;color:#1C1C1E;margin:0 0 10px;">Hi ${escapeHtml_(firstName_(entry.customerName))},</p>
    <h2 style="margin:0 0 10px;font-size:20px;">Payment received. Your hamper is on its way! 🎁</h2>
    <p style="font-size:13.5px;color:#6E7260;margin:0 0 16px;">
      We've received your payment of <strong>${priceLabel}</strong> for the <strong>${escapeHtml_(hamperName)}</strong>.
      We'll be in touch shortly to arrange delivery. Thank you, and congratulations again!
    </p>
  `;
  sendBrandEmail_(to, `Payment received - ${hamperName} giveaway`, body, 'Visit Souqify-bh', STORE_URL);
}

/* ================= returns & replacements ================= */
function returnStatusCopy_(type, status) {
  const RETURN_COPY = {
    'Return Scheduled': { subject: 'has been scheduled', title: 'Your return has been scheduled ↩️', text: "We've scheduled your return. Our courier will pick up the item(s) from your address soon." },
    'Picked Up': { subject: 'has been picked up', title: 'Your return has been picked up', text: "Our courier has picked up your item(s) and they're on their way back to us." },
    'On the Way to Store': { subject: 'is on its way to our store', title: 'Your return is on its way to our store', text: 'Your returned item(s) are currently en route to our store.' },
    'Reached Store': { subject: 'has reached our store', title: 'Your return has reached our store', text: 'Your returned item(s) have arrived at our store and will be inspected shortly.' },
    'Quality Inspection': { subject: 'is under quality inspection', title: 'Your return is under quality inspection', text: "We're currently inspecting the returned item(s) to confirm their condition." },
    'Quality Inspection Passed': { subject: 'passed quality inspection', title: 'Your return passed quality inspection ✅', text: 'Good news. Your returned item(s) passed inspection, and your refund is now being processed.' },
    'Refund Issued': { subject: 'refund has been issued', title: 'Your refund has been issued 💰', text: 'Your refund has been issued. Depending on your payment method, it may take a few business days to reflect.' }
  };
  const REPLACEMENT_COPY = {
    'Replacement Scheduled': { subject: 'has been scheduled', title: 'Your replacement has been scheduled 🔄', text: "We've scheduled a replacement for your item(s). You'll get another email once it ships." },
    'Shipped': { subject: 'has shipped', title: 'Your replacement is on its way', text: 'Your replacement has been packed and handed over to our delivery team. Please keep your phone reachable in case our courier needs to reach you.' },
    'Product Replaced with Delivery': { subject: 'has been delivered', title: 'Your replacement has been delivered ✅', text: 'Your replacement item(s) have been delivered. We hope this resolves things. Thanks for your patience!' }
  };
  return (type === 'replacement' ? REPLACEMENT_COPY : RETURN_COPY)[status];
}
function sendReturnStatusEmail_(rec, status, overrideEmail, subjectPrefix) {
  const to = overrideEmail || rec.customerEmail;
  if (!to) return;
  const copy = returnStatusCopy_(rec.type, status);
  if (!copy) return;
  const kindLabel = rec.type === 'replacement' ? 'Replacement' : 'Return';
  const currency = rec.currency === 'INR' ? 'INR' : 'BHD';
  let extra = '';
  if (rec.type === 'replacement' && status === 'Shipped') {
    extra = rec.trackingNumber
      ? `<p style="font-size:13.5px;margin:14px 0 0;background:#F5F7EE;border-radius:10px;padding:12px 14px;"><strong>Tracking number:</strong> ${escapeHtml_(rec.trackingNumber)}</p>`
      : `<p style="font-size:13.5px;margin:14px 0 0;color:#6E7260;">Your tracking number will follow shortly.</p>`;
  }
  if (rec.type === 'replacement' && status === 'Product Replaced with Delivery') {
    extra += `<p style="font-size:13.5px;margin:14px 0 0;background:#F5F7EE;border-radius:10px;padding:12px 14px;"><strong>Your replacement order number:</strong> ${escapeHtml_(rec.id)}<br><span style="color:#6E7260;">This replaces item(s) from your original order ${escapeHtml_(rec.orderId)}.</span></p>`;
  }
  if (rec.type === 'return' && status === 'Refund Issued') {
    const amt = Number(rec.refundAmount || rec.total) || 0;
    extra = `<p style="font-size:13.5px;margin:14px 0 0;background:#F5F7EE;border-radius:10px;padding:12px 14px;"><strong>Refund amount:</strong> ${formatMoney_(amt, currency)}</p>`;
  }
  let items = [];
  try { items = JSON.parse(rec.items || '[]'); } catch (err) {}
  const body = `
    <p style="font-size:14px;color:#1C1C1E;margin:0 0 10px;">Hi ${escapeHtml_(firstName_(rec.customerName))},</p>
    <h2 style="margin:0 0 10px;font-size:20px;">${copy.title}</h2>
    <p style="font-size:13.5px;color:#6E7260;margin:0 0 14px;">${kindLabel} <strong>${rec.id}</strong> for order <strong>${rec.orderId}</strong>. ${copy.text}</p>
    ${rec.reason ? `<p style="font-size:13px;color:#1C1C1E;margin:0 0 20px;background:#F5F7EE;border-radius:10px;padding:10px 14px;"><strong>Reason:</strong> ${escapeHtml_(rec.reason)}</p>` : ''}
    <div style="margin-top:6px;">
      <p style="font-size:11.5px;font-weight:800;text-transform:uppercase;letter-spacing:.05em;color:#8C8F7C;margin:0 0 10px;">Item(s)</p>
      <table style="width:100%;border-collapse:collapse;">${orderItemRowsHtml_(items, currency)}</table>
    </div>
    ${extra}
  `;
  sendBrandEmail_(to, `${subjectPrefix || ''}${kindLabel} ${rec.id} (order ${rec.orderId}) ${copy.subject}`, body, 'View my orders', STORE_URL);
}
function createReturnRequest_(body) {
  const orderId = body.orderId;
  const type = body.type === 'replacement' ? 'replacement' : 'return';
  const reason = (body.reason || '').trim();
  if (!orderId) return jsonOut_({ ok: false, error: 'Missing order id.' });
  if (!reason) return jsonOut_({ ok: false, error: 'Please add a reason for the return/replacement.' });
  const order = sheetToObjects_(ordersSheet_()).find(o => o.id === orderId);
  if (!order) return jsonOut_({ ok: false, error: 'Order not found.' });
  const sheet = returnsSheet_();
  const map = headerMap_(sheet);
  const numCols = sheet.getLastColumn();
  const row = new Array(numCols).fill('');
  const set = (name, val) => { if (map[name]) row[map[name] - 1] = val; };
  const prefix = type === 'replacement' ? 'REP-' : 'RET-';
  const id = prefix + Utilities.formatDate(new Date(), 'GMT+3', 'yyMMdd-HHmmss');
  const status = statusListForType_(type)[0];
  const now = new Date();
  set('id', id); set('orderId', orderId); set('type', type); set('customerName', order.customerName || '');
  set('customerEmail', order.customerEmail || ''); set('phone', order.phone || ''); set('address', order.address || '');
  set('items', order.items || '[]'); set('total', order.total || 0); set('reason', reason); set('status', status);
  set('refundAmount', 0); set('createdAt', now); set('updatedAt', now);
  sheet.appendRow(row);
  const rec = { id, orderId, type, status, reason, customerName: order.customerName || '', customerEmail: order.customerEmail || '', items: order.items || '[]', total: order.total || 0, currency: order.currency || '' };
  try { sendReturnStatusEmail_(rec, status); } catch (err) { Logger.log('Return/replacement creation email failed: ' + err); }
  return jsonOut_({ ok: true, id, status });
}
function listReturnsForCustomer_(body) {
  const email = (body.email || '').trim().toLowerCase();
  if (!email) return jsonOut_({ ok: false, error: 'Missing email.' });
  const returns = sheetToObjects_(returnsSheet_()).filter(r => (r.customerEmail || '').toString().toLowerCase() === email).sort((a, b) => new Date(b.createdAt) - new Date(a.createdAt));
  return jsonOut_({ ok: true, returns });
}
function updateReturnStatus_(body) {
  const sheet = returnsSheet_();
  const map = headerMap_(sheet);
  const idCol = (map['id'] || 1) - 1;
  const values = sheet.getDataRange().getValues();
  for (let i = 1; i < values.length; i++) {
    if (values[i][idCol] === body.id) {
      const row = i + 1;
      const setCell = (name, val) => { if (map[name]) sheet.getRange(row, map[name]).setValue(val); };
      if (body.status !== undefined) setCell('status', body.status);
      if (body.refundAmount !== undefined) setCell('refundAmount', Number(body.refundAmount) || 0);
      if (body.trackingNumber !== undefined) setCell('trackingNumber', body.trackingNumber);
      if (body.trackingUrl !== undefined) setCell('trackingUrl', body.trackingUrl);
      if (body.notes !== undefined) setCell('notes', body.notes);
      setCell('updatedAt', new Date());
      const updated = sheet.getRange(row, 1, 1, sheet.getLastColumn()).getValues()[0];
      const rec = {};
      Object.keys(map).forEach(h => rec[h] = updated[map[h] - 1]);
      if (body.status !== undefined) { try { sendReturnStatusEmail_(rec, body.status); } catch (err) { Logger.log('Return/replacement status email failed: ' + err); } }
      return jsonOut_({ ok: true });
    }
  }
  return jsonOut_({ ok: false, error: 'Return/replacement request not found' });
}
function deleteReturn_(body) {
  const sheet = returnsSheet_();
  const map = headerMap_(sheet);
  const idCol = (map['id'] || 1) - 1;
  const values = sheet.getDataRange().getValues();
  for (let i = 1; i < values.length; i++) { if (values[i][idCol] === body.id) { sheet.deleteRow(i + 1); return jsonOut_({ ok: true }); } }
  return jsonOut_({ ok: false, error: 'Return/replacement request not found' });
}
function sendSampleOrderEmail_(body) {
  const id = body.id;
  const emailType = body.emailType;
  if (!id) return jsonOut_({ ok: false, error: 'Missing order id.' });
  const order = sheetToObjects_(ordersSheet_()).find(o => o.id === id);
  if (!order) return jsonOut_({ ok: false, error: 'Order not found' });
  const SAMPLE_PREFIX = '[SAMPLE] ';
  try {
    switch (emailType) {
      case 'confirmation': sendOrderConfirmationEmail_(order, ADMIN_NOTIFY_EMAIL, SAMPLE_PREFIX); break;
      case 'confirmed': case 'shipped': case 'delivered': sendOrderStatusEmail_(order, emailType, ADMIN_NOTIFY_EMAIL, SAMPLE_PREFIX); break;
      case 'paymentReceived': sendPaymentReceivedEmail_(order, ADMIN_NOTIFY_EMAIL, SAMPLE_PREFIX); break;
      default: return jsonOut_({ ok: false, error: 'Unknown email type' });
    }
  } catch (err) { Logger.log('Sample order email failed: ' + err); return jsonOut_({ ok: false, error: 'Failed to send sample email: ' + err }); }
  return jsonOut_({ ok: true });
}

/* ================= customers (email OTP + optional password auth) ================= */
function randomSalt_() { return Utilities.getUuid(); }
function hashPassword_(password, salt) {
  const digest = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, password + ':' + salt);
  return digest.map(b => (b < 0 ? b + 256 : b).toString(16).padStart(2, '0')).join('');
}
function stripAuthFields_(c) {
  const clean = Object.assign({}, c);
  delete clean.passwordHash; delete clean.salt; delete clean.resetToken; delete clean.resetTokenExpiry;
  return clean;
}
function randomToken_() { return Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, ''); }
function findCustomerByEmail_(sheet, map, email) {
  const emailCol = (map['email'] || 3) - 1;
  const values = sheet.getDataRange().getValues();
  for (let i = 1; i < values.length; i++) {
    if ((values[i][emailCol] || '').toString().toLowerCase() === email.toLowerCase()) { const obj = {}; Object.keys(map).forEach(h => obj[h] = values[i][map[h] - 1]); return { row: i + 1, data: obj }; }
  }
  return null;
}
function normalizePhone_(phone) { return (phone || '').toString().replace(/\D/g, '').replace(/^0+/, ''); }
function findCustomerByPhone_(sheet, map, phone) {
  const norm = normalizePhone_(phone);
  if (!norm) return null;
  const phoneCol = (map['phone'] || 4) - 1;
  const values = sheet.getDataRange().getValues();
  for (let i = 1; i < values.length; i++) { if (normalizePhone_(values[i][phoneCol]) === norm) { const obj = {}; Object.keys(map).forEach(h => obj[h] = values[i][map[h] - 1]); return { row: i + 1, data: obj }; } }
  return null;
}
function findCustomerByReferralCode_(sheet, map, code) {
  const norm = (code || '').toString().trim().toUpperCase();
  if (!norm || !map['referralCode']) return null;
  const col = map['referralCode'] - 1;
  const values = sheet.getDataRange().getValues();
  for (let i = 1; i < values.length; i++) { if ((values[i][col] || '').toString().toUpperCase() === norm) { const obj = {}; Object.keys(map).forEach(h => obj[h] = values[i][map[h] - 1]); return { row: i + 1, data: obj }; } }
  return null;
}
function generateReferralCode_(sheet, map, name) {
  const base = (name || 'GM').toString().toUpperCase().replace(/[^A-Z]/g, '').slice(0, 4) || 'GM';
  let code, attempts = 0;
  do { code = base + Math.random().toString(36).slice(2, 6).toUpperCase(); attempts++; } while (findCustomerByReferralCode_(sheet, map, code) && attempts < 20);
  return code;
}
function round3_(n) { return Math.round(Number(n || 0) * 1000) / 1000; }
function indianDigitGroup_(intStr) {
  if (intStr.length <= 3) return intStr;
  const lastThree = intStr.slice(-3);
  const rest = intStr.slice(0, -3).replace(/\B(?=(\d{2})+(?!\d))/g, ',');
  return rest + ',' + lastThree;
}
function formatMoney_(amount, currency) {
  const n = Number(amount) || 0;
  if (currency === 'INR') {
    const neg = n < 0 ? '-' : '';
    const fixed = Math.abs(n).toFixed(2);
    const parts = fixed.split('.');
    const intPart = indianDigitGroup_(parts[0]);
    return neg + '₹' + intPart + (parts[1] === '00' ? '' : '.' + parts[1]);
  }
  return n.toFixed(3) + ' BHD';
}
function addWalletBalance_(sheet, map, row, amount) {
  const col = map['walletBalance'];
  if (!col) return 0;
  const current = Number(sheet.getRange(row, col).getValue() || 0);
  const updated = round3_(current + amount);
  sheet.getRange(row, col).setValue(updated);
  return updated;
}

// Public shape the frontend stores as CUSTOMER / localStorage 'gm_customer'.
// hasPassword decides whether the login screen offers a "Login with
// password" tab at all.
function publicCustomerShape_(sheet, map, found) {
  const referralCode = ensureReferralCode_(sheet, map, found);
  return {
    id: found.data.id, name: found.data.name, email: found.data.email, phone: found.data.phone,
    referralCode, walletBalance: Number(found.data.walletBalance || 0), hasPassword: isTrue_(found.data.passwordSet)
  };
}

function registerCustomer_(body) {
  const email = (body.email || '').trim().toLowerCase();
  const password = body.password || '';
  const name = (body.name || '').trim();
  if (!email || !password || !name) return jsonOut_({ ok: false, error: 'Name, email and password are all required.' });
  if (password.length < 6) return jsonOut_({ ok: false, error: 'Password must be at least 6 characters.' });
  const sheet = customersSheet_();
  const map = headerMap_(sheet);
  const existing = findCustomerByEmail_(sheet, map, email);
  if (existing && isTrue_(existing.data.passwordSet)) return jsonOut_({ ok: false, error: 'An account with this email already exists. Please log in instead.' });
  // An email that only has an auto-created (passwordless) account from a
  // previous checkout is upgraded in place rather than rejected, so the
  // shopper doesn't end up with two accounts for the same email.
  if (existing) return upgradeAutoAccountWithPassword_(sheet, map, existing, { name, password, phone: body.phone, referralCode: body.referralCode, ip: body.ip });

  const phone = body.phone || '';
  const existingPhone = phone ? findCustomerByPhone_(sheet, map, phone) : null;
  const referralCodeInput = (body.referralCode || '').trim().toUpperCase();
  let referralMessage = '';
  let walletBalance = 0;
  if (existingPhone) {
    referralMessage = 'No referral income earned. An account (' + existingPhone.data.name + ') is already registered with this phone number, so this registration isn\'t calculated in referrals.';
  } else if (referralCodeInput) {
    const referrer = findCustomerByReferralCode_(sheet, map, referralCodeInput);
    if (!referrer) referralMessage = 'That referral code wasn\'t found, so this account was created without a referral bonus.';
    else { walletBalance = REFERRAL_REWARD_BHD; addWalletBalance_(sheet, map, referrer.row, REFERRAL_REWARD_BHD); referralMessage = 'You earned ' + REFERRAL_REWARD_BHD.toFixed(3) + ' BHD in your Souqify wallet for signing up with a referral code!'; }
  }

  const salt = randomSalt_();
  const passwordHash = hashPassword_(password, salt);
  const id = 'C-' + new Date().getTime();
  const myReferralCode = generateReferralCode_(sheet, map, name);
  const numCols = sheet.getLastColumn();
  const row = new Array(numCols).fill('');
  const set = (name_, val) => { if (map[name_]) row[map[name_] - 1] = val; };
  set('id', id); set('name', name); set('email', email); set('phone', phone);
  set('passwordHash', passwordHash); set('salt', salt); set('createdAt', new Date());
  set('referralCode', myReferralCode); set('referredBy', referralCodeInput); set('walletBalance', walletBalance);
  set('registrationIp', body.ip || ''); set('passwordSet', true); set('autoCreated', false);
  sheet.appendRow(row);
  try { sendWelcomeEmail_({ name, email }); } catch (err) { Logger.log('Welcome email failed: ' + err); }
  return jsonOut_({ ok: true, customer: { id, name, email, phone, referralCode: myReferralCode, walletBalance, hasPassword: true }, referralMessage });
}

// An auto-created (no-password) account fills in the register form for the
// same email: rather than reject as "already exists", give it a password
// (and top up name/phone if those were blank) in place.
function upgradeAutoAccountWithPassword_(sheet, map, found, opts) {
  const salt = randomSalt_();
  const passwordHash = hashPassword_(opts.password, salt);
  const setCell = (name, val) => { if (map[name]) sheet.getRange(found.row, map[name]).setValue(val); };
  setCell('passwordHash', passwordHash); setCell('salt', salt); setCell('passwordSet', true);
  if (opts.name && !found.data.name) setCell('name', opts.name);
  if (opts.phone && !found.data.phone) setCell('phone', opts.phone);
  const referralCode = ensureReferralCode_(sheet, map, found);
  return jsonOut_({
    ok: true,
    customer: { id: found.data.id, name: opts.name || found.data.name, email: found.data.email, phone: opts.phone || found.data.phone, referralCode, walletBalance: Number(found.data.walletBalance || 0), hasPassword: true },
    referralMessage: ''
  });
}

function ensureReferralCode_(sheet, map, found) {
  let code = found.data.referralCode || '';
  if (!code && map['referralCode']) { code = generateReferralCode_(sheet, map, found.data.name); sheet.getRange(found.row, map['referralCode']).setValue(code); found.data.referralCode = code; }
  return code;
}

function loginCustomer_(body) {
  const email = (body.email || '').trim().toLowerCase();
  const password = body.password || '';
  if (!email || !password) return jsonOut_({ ok: false, error: 'Email and password are required.' });
  const sheet = customersSheet_();
  const map = headerMap_(sheet);
  const found = findCustomerByEmail_(sheet, map, email);
  if (!found) return jsonOut_({ ok: false, error: 'No account found with this email. Please register first.' });
  if (!isTrue_(found.data.passwordSet) || !found.data.passwordHash) return jsonOut_({ ok: false, error: 'This account doesn\'t have a password yet. Please log in with a one-time code instead.' });
  const computed = hashPassword_(password, found.data.salt);
  if (computed !== found.data.passwordHash) return jsonOut_({ ok: false, error: 'Incorrect password.' });
  return jsonOut_({ ok: true, customer: publicCustomerShape_(sheet, map, found) });
}

/* ================= CUSTOMER LOGIN / AUTO-ACCOUNT =================
 * A shopper never sees a "log in or continue as guest" wall before
 * checkout. They fill in the delivery form; placeOrder_() creates their
 * account automatically the first time, with no password. From then on,
 * logging back in is email-first:
 *   1. getLoginOptions_(email) tells the frontend whether an account
 *      exists, and if so whether it also has a password set.
 *   2. If it has a password, the frontend offers a "Login with password" /
 *      "Login with OTP" toggle (loginCustomer_ above handles the password
 *      path). If it doesn't, OTP is the only option shown.
 *   3. requestLoginOtp_ emails a 6-digit code (purpose 'login'), valid for
 *      10 minutes, rate-limited to one send per 30 seconds per email.
 *   4. verifyLoginOtp_ checks the code and logs the customer in — the ONLY
 *      account-creation-free login path; it never creates a new account.
 * The Profile tab's "Set/Change password" flow reuses the same OTP
 * plumbing (purpose 'setPassword') via setPasswordWithOtp_.
 */
const LOGIN_OTP_TTL_MINUTES = 10;
const LOGIN_OTP_RESEND_SECONDS = 30;
const LOGIN_OTP_MAX_ATTEMPTS = 5;

function hashOtp_(email, purpose, code) {
  const digest = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, email + ':' + purpose + ':' + code);
  return digest.map(b => (b < 0 ? b + 256 : b).toString(16).padStart(2, '0')).join('');
}
function generateOtpCode_() { return String(Math.floor(100000 + Math.random() * 900000)); }
function findOtpRow_(sheet, map, email, purpose) {
  const emailCol = (map['email'] || 1) - 1, purposeCol = (map['purpose'] || 2) - 1;
  const values = sheet.getDataRange().getValues();
  for (let i = 1; i < values.length; i++) { if ((values[i][emailCol] || '').toString().toLowerCase() === email && values[i][purposeCol] === purpose) return { row: i + 1, data: values[i] }; }
  return null;
}

// Tells the frontend, for the email the shopper just typed at the login
// screen, whether an account exists and whether it has a password. Never
// reveals anything else, so this can't be used to probe whose email is
// registered beyond the yes/no the login flow already needs.
function getLoginOptions_(body) {
  const email = (body.email || '').trim().toLowerCase();
  if (!email || email.indexOf('@') === -1) return jsonOut_({ ok: false, error: 'Please enter a valid email.' });
  const sheet = customersSheet_();
  const map = headerMap_(sheet);
  const found = findCustomerByEmail_(sheet, map, email);
  if (!found) return jsonOut_({ ok: true, exists: false });
  return jsonOut_({ ok: true, exists: true, hasPassword: isTrue_(found.data.passwordSet) });
}

// Emails a 6-digit one-time code. purpose is 'login' or 'setPassword'.
function requestLoginOtp_(body) {
  const email = (body.email || '').trim().toLowerCase();
  const purpose = body.purpose === 'setPassword' ? 'setPassword' : 'login';
  if (!email || email.indexOf('@') === -1) return jsonOut_({ ok: false, error: 'Please enter a valid email.' });

  const custSheet = customersSheet_();
  const custMap = headerMap_(custSheet);
  const custFound = findCustomerByEmail_(custSheet, custMap, email);
  if (!custFound) return jsonOut_({ ok: false, error: 'No account found with this email.' });

  const otpSheet = loginOtpSheet_();
  const otpMap = headerMap_(otpSheet);
  const existing = findOtpRow_(otpSheet, otpMap, email, purpose);

  if (existing) {
    const lastSent = existing.data[otpMap['lastSentAt'] - 1];
    const lastSentMs = lastSent ? new Date(lastSent).getTime() : 0;
    const waitedSec = (Date.now() - lastSentMs) / 1000;
    if (waitedSec < LOGIN_OTP_RESEND_SECONDS) return jsonOut_({ ok: false, error: 'Please wait a few seconds before requesting another code.', retryAfter: Math.ceil(LOGIN_OTP_RESEND_SECONDS - waitedSec) });
  }

  const code = generateOtpCode_();
  const codeHash = hashOtp_(email, purpose, code);
  const expiresAt = new Date(Date.now() + LOGIN_OTP_TTL_MINUTES * 60 * 1000);
  const now = new Date();

  if (existing) {
    const setCell = (name, val) => { if (otpMap[name]) otpSheet.getRange(existing.row, otpMap[name]).setValue(val); };
    setCell('codeHash', codeHash); setCell('expiresAt', expiresAt.toISOString()); setCell('attempts', 0); setCell('lastSentAt', now.toISOString());
  } else {
    const numCols = otpSheet.getLastColumn();
    const row = new Array(numCols).fill('');
    const set = (name, val) => { if (otpMap[name]) row[otpMap[name] - 1] = val; };
    set('email', email); set('purpose', purpose); set('codeHash', codeHash); set('expiresAt', expiresAt.toISOString());
    set('attempts', 0); set('lastSentAt', now.toISOString());
    otpSheet.appendRow(row);
  }

  try { sendLoginOtpEmail_(email, code, purpose); } catch (err) { Logger.log('Login OTP email failed: ' + err); return jsonOut_({ ok: false, error: 'Could not send the code. Please try again.' }); }
  return jsonOut_({ ok: true });
}

// Shared verify step: checks the code against the stored hash, respecting
// expiry and a small attempt limit. Deletes the OTP row once used
// successfully or once expired, so codes are single-use.
function consumeLoginOtp_(email, purpose, code) {
  const sheet = loginOtpSheet_();
  const map = headerMap_(sheet);
  const found = findOtpRow_(sheet, map, email, purpose);
  if (!found) return { ok: false, error: 'Please request a new code.' };
  const expiresAtStr = found.data[map['expiresAt'] - 1];
  if (!expiresAtStr || new Date(expiresAtStr).getTime() < Date.now()) { sheet.deleteRow(found.row); return { ok: false, error: 'This code has expired. Please request a new one.' }; }
  const attempts = Number(found.data[map['attempts'] - 1] || 0);
  if (attempts >= LOGIN_OTP_MAX_ATTEMPTS) { sheet.deleteRow(found.row); return { ok: false, error: 'Too many incorrect attempts. Please request a new code.' }; }
  const expectedHash = found.data[map['codeHash'] - 1];
  const gotHash = hashOtp_(email, purpose, String(code || '').trim());
  if (gotHash !== expectedHash) { sheet.getRange(found.row, map['attempts']).setValue(attempts + 1); return { ok: false, error: 'That code did not match. Please check and try again.' }; }
  sheet.deleteRow(found.row);
  return { ok: true };
}

// Email-first, no-password login. Only ever authenticates an existing
// account — never creates one (accounts are only created by placeOrder_'s
// auto-create path or by registerCustomer_).
function verifyLoginOtp_(body) {
  const email = (body.email || '').trim().toLowerCase();
  const code = body.otp || body.code || '';
  if (!email || !code) return jsonOut_({ ok: false, error: 'Missing email or code.' });
  const result = consumeLoginOtp_(email, 'login', code);
  if (!result.ok) return jsonOut_(result);
  const sheet = customersSheet_();
  const map = headerMap_(sheet);
  const found = findCustomerByEmail_(sheet, map, email);
  if (!found) return jsonOut_({ ok: false, error: 'No account found with this email.' });
  return jsonOut_({ ok: true, customer: publicCustomerShape_(sheet, map, found) });
}

// Profile tab: add a password to an account that doesn't have one, or
// change an existing one — gated behind a fresh OTP (purpose 'setPassword').
function setPasswordWithOtp_(body) {
  const email = (body.email || '').trim().toLowerCase();
  const otp = body.otp || '';
  const newPassword = body.newPassword || '';
  if (!email || !otp || !newPassword) return jsonOut_({ ok: false, error: 'Missing information.' });
  if (newPassword.length < 6) return jsonOut_({ ok: false, error: 'Password must be at least 6 characters.' });
  const result = consumeLoginOtp_(email, 'setPassword', otp);
  if (!result.ok) return jsonOut_(result);
  const sheet = customersSheet_();
  const map = headerMap_(sheet);
  const found = findCustomerByEmail_(sheet, map, email);
  if (!found) return jsonOut_({ ok: false, error: 'Account not found.' });
  const salt = randomSalt_();
  const passwordHash = hashPassword_(newPassword, salt);
  const setCell = (name, val) => { if (map[name]) sheet.getRange(found.row, map[name]).setValue(val); };
  setCell('passwordHash', passwordHash); setCell('salt', salt); setCell('passwordSet', true);
  return jsonOut_({ ok: true, customer: publicCustomerShape_(sheet, map, found) });
}

// Sent for both login codes and "set a password" codes.
function sendLoginOtpEmail_(email, code, purpose) {
  const isSetPw = purpose === 'setPassword';
  const title = isSetPw ? 'Your password code' : 'Your login code';
  const text = isSetPw
    ? "Use this code to set a password on your Souqify-bh account. It's valid for 10 minutes."
    : "Use this code to log in to Souqify-bh. It's valid for 10 minutes.";
  const body = `
    <h2 style="margin:0 0 12px;font-size:20px;">${title}</h2>
    <p style="font-size:14px;line-height:1.7;color:#4d4d4f;margin:0 0 18px;">${text}</p>
    <div style="text-align:center;background:#F5F7EE;border-radius:12px;padding:18px 14px;margin:0 0 18px;">
      <span style="font-size:30px;font-weight:800;letter-spacing:8px;color:${BRAND_INK};">${escapeHtml_(code)}</span>
    </div>
    <p style="font-size:12.5px;color:#8C8F7C;margin:0;">If you didn't request this, you can safely ignore this email.</p>
  `;
  sendBrandEmail_(email, `${code} is your ${isSetPw ? 'password' : 'login'} code - ${STORE_NAME}`, body, '', '');
}

// Given the delivery details a not-logged-in shopper filled in at checkout,
// either finds their existing account (accountExists:true — nothing is
// created or changed) or creates a brand-new, passwordless one from those
// details (accountCreated:true), sends the welcome email, and returns the
// public shape so the frontend can log them straight in.
function autoCreateOrFindCustomerAccount_(body, email) {
  const sheet = customersSheet_();
  const map = headerMap_(sheet);
  const existing = findCustomerByEmail_(sheet, map, email);
  if (existing) return { accountCreated: false, accountExists: true, customer: publicCustomerShape_(sheet, map, existing) };

  const name = (body.customerName || '').trim() || 'there';
  const phone = (body.phone || '').trim();
  const referralCodeInput = (body.referralCode || '').trim().toUpperCase();
  const existingPhone = phone ? findCustomerByPhone_(sheet, map, phone) : null;
  let walletBalance = 0;
  if (!existingPhone && referralCodeInput) {
    const referrer = findCustomerByReferralCode_(sheet, map, referralCodeInput);
    if (referrer) { walletBalance = REFERRAL_REWARD_BHD; addWalletBalance_(sheet, map, referrer.row, REFERRAL_REWARD_BHD); }
  }

  const id = 'C-' + new Date().getTime();
  const myReferralCode = generateReferralCode_(sheet, map, name);
  const numCols = sheet.getLastColumn();
  const row = new Array(numCols).fill('');
  const set = (name_, val) => { if (map[name_]) row[map[name_] - 1] = val; };
  set('id', id); set('name', name); set('email', email); set('phone', phone);
  set('passwordHash', ''); set('salt', ''); set('createdAt', new Date());
  set('referralCode', myReferralCode); set('referredBy', referralCodeInput); set('walletBalance', walletBalance);
  set('registrationIp', ''); set('passwordSet', false); set('autoCreated', true);
  sheet.appendRow(row);
  try { sendWelcomeEmail_({ name, email }); } catch (err) { Logger.log('Welcome email failed: ' + err); }
  return { accountCreated: true, accountExists: false, customer: { id, name, email, phone, referralCode: myReferralCode, walletBalance, hasPassword: false } };
}

/* ================= wallet / referrals ================= */
function getCustomerWallet_(body) {
  const email = (body.email || '').trim().toLowerCase();
  if (!email) return jsonOut_({ ok: false, error: 'Missing email.' });
  const sheet = customersSheet_();
  const map = headerMap_(sheet);
  const found = findCustomerByEmail_(sheet, map, email);
  if (!found) return jsonOut_({ ok: false, error: 'Account not found.' });
  const referralCode = ensureReferralCode_(sheet, map, found);
  return jsonOut_({ ok: true, walletBalance: Number(found.data.walletBalance || 0), referralCode });
}
function adjustCustomerWallet_(body) {
  const email = (body.email || '').trim().toLowerCase();
  if (!email) return jsonOut_({ ok: false, error: 'Missing email.' });
  const sheet = customersSheet_();
  const map = headerMap_(sheet);
  const found = findCustomerByEmail_(sheet, map, email);
  if (!found) return jsonOut_({ ok: false, error: 'Account not found.' });
  if (!map['walletBalance']) return jsonOut_({ ok: false, error: 'Wallet column missing.' });
  const newBalance = round3_(Math.max(0, Number(body.walletBalance || 0)));
  sheet.getRange(found.row, map['walletBalance']).setValue(newBalance);
  return jsonOut_({ ok: true, walletBalance: newBalance });
}

/* ================= password reset (existing "forgot password" email link) ================= */
function requestPasswordReset_(body) {
  const email = (body.email || '').trim().toLowerCase();
  if (!email) return jsonOut_({ ok: false, error: 'Please enter your email.' });
  const sheet = customersSheet_();
  const map = headerMap_(sheet);
  const found = findCustomerByEmail_(sheet, map, email);
  if (found) {
    const token = randomToken_();
    const expiry = new Date(Date.now() + 60 * 60 * 1000);
    const setCell = (name, val) => { if (map[name]) sheet.getRange(found.row, map[name]).setValue(val); };
    setCell('resetToken', token); setCell('resetTokenExpiry', expiry);
    const resetUrl = `${STORE_URL}/?resetToken=${encodeURIComponent(token)}&resetEmail=${encodeURIComponent(email)}`;
    const bodyHtml = `
      <h2 style="margin:0 0 12px;font-size:20px;">Reset your password</h2>
      <p style="font-size:14px;line-height:1.7;color:#4d4d4f;">We got a request to reset the password on your ${STORE_NAME} account. This link works for 1 hour.</p>
      <p style="font-size:13px;color:#8C8F7C;margin-top:14px;">If you didn't request this, you can safely ignore this email. Your password won't change.</p>
    `;
    sendBrandEmail_(email, `Reset your ${STORE_NAME} password`, bodyHtml, 'Reset password', resetUrl);
  }
  return jsonOut_({ ok: true, message: 'If an account exists with that email, a reset link is on its way.' });
}
function resetPassword_(body) {
  const email = (body.email || '').trim().toLowerCase();
  const token = (body.token || '').trim();
  const newPassword = body.newPassword || '';
  if (!email || !token || !newPassword) return jsonOut_({ ok: false, error: 'Missing information.' });
  if (newPassword.length < 6) return jsonOut_({ ok: false, error: 'Password must be at least 6 characters.' });
  const sheet = customersSheet_();
  const map = headerMap_(sheet);
  const found = findCustomerByEmail_(sheet, map, email);
  if (!found || !found.data.resetToken || String(found.data.resetToken) !== token) return jsonOut_({ ok: false, error: 'This reset link is invalid. Please request a new one.' });
  const expiry = found.data.resetTokenExpiry ? new Date(found.data.resetTokenExpiry) : null;
  if (!expiry || expiry.getTime() < Date.now()) return jsonOut_({ ok: false, error: 'This reset link has expired. Please request a new one.' });
  const salt = randomSalt_();
  const passwordHash = hashPassword_(newPassword, salt);
  const setCell = (name, val) => { if (map[name]) sheet.getRange(found.row, map[name]).setValue(val); };
  setCell('passwordHash', passwordHash); setCell('salt', salt); setCell('resetToken', ''); setCell('resetTokenExpiry', ''); setCell('passwordSet', true);
  return jsonOut_({ ok: true, customer: publicCustomerShape_(sheet, map, found) });
}

/* ================= profile ================= */
function updateProfile_(body) {
  const email = (body.email || '').trim().toLowerCase();
  if (!email) return jsonOut_({ ok: false, error: 'Missing email.' });
  const sheet = customersSheet_();
  const map = headerMap_(sheet);
  const found = findCustomerByEmail_(sheet, map, email);
  if (!found) return jsonOut_({ ok: false, error: 'Account not found.' });
  const setCell = (name, val) => { if (map[name]) sheet.getRange(found.row, map[name]).setValue(val); };
  if (body.name !== undefined && body.name.trim()) setCell('name', body.name.trim());
  if (body.phone !== undefined) setCell('phone', body.phone.trim());
  const updated = sheet.getRange(found.row, 1, 1, sheet.getLastColumn()).getValues()[0];
  const customer = {};
  Object.keys(map).forEach(h => customer[h] = updated[map[h] - 1]);
  return jsonOut_({ ok: true, customer: stripAuthFields_(customer) });
}

/* ================= saved addresses ================= */
function clearOtherDefaultAddresses_(customerId, exceptId) {
  const sheet = addressesSheet_();
  const map = headerMap_(sheet);
  const values = sheet.getDataRange().getValues();
  const idCol = (map['id'] || 1) - 1, custCol = (map['customerId'] || 2) - 1, defCol = map['isDefault'];
  if (!defCol) return;
  for (let i = 1; i < values.length; i++) { if (values[i][custCol] === customerId && values[i][idCol] !== exceptId) sheet.getRange(i + 1, defCol).setValue(false); }
}
function composeAddress_(flat, building, road, block, area) {
  return [flat ? 'Flat/Shop ' + flat : '', building ? 'Building ' + building : '', road ? 'Road ' + road : '', block ? 'Block ' + block : '', area || ''].filter(Boolean).join(', ');
}
function listAddresses_(body) {
  const customerId = body.customerId;
  if (!customerId) return jsonOut_({ ok: false, error: 'Missing customer.' });
  const addresses = sheetToObjects_(addressesSheet_()).filter(a => a.customerId === customerId);
  return jsonOut_({ ok: true, addresses });
}
function addAddress_(body) {
  if (!body.customerId) return jsonOut_({ ok: false, error: 'Missing customer.' });
  const sheet = addressesSheet_();
  const map = headerMap_(sheet);
  const numCols = sheet.getLastColumn();
  const row = new Array(numCols).fill('');
  const set = (name, val) => { if (map[name]) row[map[name] - 1] = val; };
  const id = 'A-' + new Date().getTime();
  set('id', id); set('customerId', body.customerId); set('label', body.label || 'Home'); set('fullName', body.fullName || '');
  set('phone', body.phone || ''); set('flat', body.flat || ''); set('building', body.building || ''); set('road', body.road || '');
  set('block', body.block || ''); set('area', body.area || '');
  set('address', body.address || composeAddress_(body.flat, body.building, body.road, body.block, body.area));
  set('isDefault', !!body.isDefault);
  sheet.appendRow(row);
  if (body.isDefault) clearOtherDefaultAddresses_(body.customerId, id);
  return jsonOut_({ ok: true, id });
}
function updateAddress_(body) {
  const sheet = addressesSheet_();
  const map = headerMap_(sheet);
  const idCol = (map['id'] || 1) - 1;
  const values = sheet.getDataRange().getValues();
  for (let i = 1; i < values.length; i++) {
    if (values[i][idCol] === body.id) {
      const row = i + 1;
      const setCell = (name, val) => { if (map[name]) sheet.getRange(row, map[name]).setValue(val); };
      if (body.label !== undefined) setCell('label', body.label);
      if (body.fullName !== undefined) setCell('fullName', body.fullName);
      if (body.phone !== undefined) setCell('phone', body.phone);
      if (body.flat !== undefined) setCell('flat', body.flat);
      if (body.building !== undefined) setCell('building', body.building);
      if (body.road !== undefined) setCell('road', body.road);
      if (body.block !== undefined) setCell('block', body.block);
      if (body.area !== undefined) setCell('area', body.area);
      if (body.flat !== undefined || body.building !== undefined || body.road !== undefined || body.block !== undefined || body.area !== undefined) setCell('address', composeAddress_(body.flat, body.building, body.road, body.block, body.area));
      else if (body.address !== undefined) setCell('address', body.address);
      if (body.isDefault !== undefined) { setCell('isDefault', !!body.isDefault); if (body.isDefault) clearOtherDefaultAddresses_(body.customerId, body.id); }
      return jsonOut_({ ok: true });
    }
  }
  return jsonOut_({ ok: false, error: 'Address not found' });
}
function deleteAddress_(body) {
  const sheet = addressesSheet_();
  const map = headerMap_(sheet);
  const idCol = (map['id'] || 1) - 1;
  const values = sheet.getDataRange().getValues();
  for (let i = 1; i < values.length; i++) { if (values[i][idCol] === body.id) { sheet.deleteRow(i + 1); return jsonOut_({ ok: true }); } }
  return jsonOut_({ ok: false, error: 'Address not found' });
}
function setDefaultAddress_(body) {
  const sheet = addressesSheet_();
  const map = headerMap_(sheet);
  const idCol = (map['id'] || 1) - 1;
  const values = sheet.getDataRange().getValues();
  for (let i = 1; i < values.length; i++) {
    if (values[i][idCol] === body.id) { if (map['isDefault']) sheet.getRange(i + 1, map['isDefault']).setValue(true); clearOtherDefaultAddresses_(body.customerId, body.id); return jsonOut_({ ok: true }); }
  }
  return jsonOut_({ ok: false, error: 'Address not found' });
}

/* ================= wishlist ================= */
function listWishlist_(body) {
  const customerId = body.customerId;
  if (!customerId) return jsonOut_({ ok: false, error: 'Missing customer.' });
  const rows = sheetToObjects_(wishlistSheet_()).filter(w => w.customerId === customerId);
  const productIds = rows.map(w => w.productId);
  const summaries = reviewSummaries_();
  const products = sheetToObjects_(productsSheet_()).filter(p => productIds.indexOf(p.id) !== -1).map(withImagesArray_)
    .map(p => Object.assign({}, p, summaries[p.id] || { avgRating: 0, reviewCount: 0 }));
  return jsonOut_({ ok: true, products, productIds });
}
function toggleWishlist_(body) {
  if (!body.customerId) return jsonOut_({ ok: false, error: 'Missing customer.' });
  if (!body.productId) return jsonOut_({ ok: false, error: 'Missing product.' });
  const sheet = wishlistSheet_();
  const map = headerMap_(sheet);
  const custCol = (map['customerId'] || 1) - 1;
  const prodCol = (map['productId'] || 1) - 1;
  const values = sheet.getDataRange().getValues();
  for (let i = 1; i < values.length; i++) { if (values[i][custCol] === body.customerId && values[i][prodCol] === body.productId) { sheet.deleteRow(i + 1); return jsonOut_({ ok: true, inWishlist: false }); } }
  const numCols = sheet.getLastColumn();
  const row = new Array(numCols).fill('');
  const set = (name, val) => { if (map[name]) row[map[name] - 1] = val; };
  set('id', 'W-' + new Date().getTime()); set('customerId', body.customerId); set('productId', body.productId); set('createdAt', new Date().toISOString());
  sheet.appendRow(row);
  return jsonOut_({ ok: true, inWishlist: true });
}
function removeFromWishlist_(body) {
  if (!body.customerId || !body.productId) return jsonOut_({ ok: false, error: 'Missing customer or product.' });
  const sheet = wishlistSheet_();
  const map = headerMap_(sheet);
  const custCol = (map['customerId'] || 1) - 1;
  const prodCol = (map['productId'] || 1) - 1;
  const values = sheet.getDataRange().getValues();
  for (let i = 1; i < values.length; i++) { if (values[i][custCol] === body.customerId && values[i][prodCol] === body.productId) { sheet.deleteRow(i + 1); return jsonOut_({ ok: true, inWishlist: false }); } }
  return jsonOut_({ ok: true, inWishlist: false });
}

/* ================= newsletter subscribers ================= */
function subscribeNewsletter_(body) {
  const email = (body.email || '').trim().toLowerCase();
  if (!email || email.indexOf('@') === -1) return jsonOut_({ ok: false, error: 'Please enter a valid email.' });
  const sheet = subscribersSheet_();
  const map = headerMap_(sheet);
  const emailCol = (map['email'] || 1) - 1;
  const values = sheet.getDataRange().getValues();
  for (let i = 1; i < values.length; i++) {
    if ((values[i][emailCol] || '').toString().toLowerCase() === email) { if (map['status']) sheet.getRange(i + 1, map['status']).setValue('subscribed'); return jsonOut_({ ok: true, alreadySubscribed: true }); }
  }
  const numCols = sheet.getLastColumn();
  const row = new Array(numCols).fill('');
  const set = (name, val) => { if (map[name]) row[map[name] - 1] = val; };
  set('email', email); set('subscribedAt', new Date()); set('status', 'subscribed');
  sheet.appendRow(row);
  try { sendNewsletterConfirmationEmail_(email); } catch (err) { Logger.log('Newsletter confirmation email failed: ' + err); }
  return jsonOut_({ ok: true });
}

/* ================= marketing campaigns ================= */
const CAMPAIGN_THEMES = { olive: HEADER_BG, mint: '#B9F0D4', sky: '#BFDDFF', gold: '#FFE1A8', lavender: '#DCC9F5' };
function sendMarketingCampaign_(body) {
  const subject = (body.subject || '').trim();
  const headline = (body.headline || '').trim();
  const message = (body.message || '').trim();
  const ctaText = (body.ctaText || 'Shop now').trim();
  const ctaUrl = (body.ctaUrl || STORE_URL).trim();
  const imageUrl = (body.imageUrl || '').trim();
  const color = CAMPAIGN_THEMES[body.theme] || HEADER_BG;
  if (!subject || !headline) return jsonOut_({ ok: false, error: 'Subject and headline are required.' });
  const testOnly = !!body.testOnly;
  let recipients;
  if (testOnly) { const testEmail = (body.testEmail || '').trim(); if (!testEmail) return jsonOut_({ ok: false, error: 'Enter an email address to send the test to.' }); recipients = [testEmail]; }
  else recipients = sheetToObjects_(subscribersSheet_()).filter(s => s.status !== 'unsubscribed' && s.email).map(s => s.email);
  const bodyHtml = `
    ${imageUrl ? `<img src="${escapeHtml_(imageUrl)}" style="width:100%;border-radius:12px;margin-bottom:18px;display:block;" alt="">` : ''}
    <h2 style="margin:0 0 12px;font-size:21px;">${escapeHtml_(headline)}</h2>
    <p style="font-size:14px;line-height:1.7;color:#4d4d4f;white-space:pre-wrap;">${escapeHtml_(message)}</p>
  `;
  const fullHtml = emailShell_({ bodyHtml, ctaText, ctaUrl, color });
  let sent = 0;
  recipients.forEach(email => { try { if (sendViaResend_(email, subject, fullHtml, FROM_NAME)) sent++; } catch (err) { Logger.log('Campaign email failed for ' + email + ': ' + err); } });
  if (!testOnly) {
    const sheet = campaignsSheet_();
    const map = headerMap_(sheet);
    const numCols = sheet.getLastColumn();
    const row = new Array(numCols).fill('');
    const set = (name, val) => { if (map[name]) row[map[name] - 1] = val; };
    set('id', 'CMP-' + new Date().getTime()); set('subject', subject); set('sentAt', new Date()); set('recipients', sent); set('theme', body.theme || 'olive');
    sheet.appendRow(row);
  }
  return jsonOut_({ ok: true, sent, total: recipients.length });
}

/* ================= email templates ================= */
function escapeHtml_(s) { return (s || '').toString().replace(/[&<>"']/g, c => ({ '&':'&amp;', '<':'&lt;', '>':'&gt;', '"':'&quot;', "'":'&#39;' }[c])); }
function emailShell_(opts) {
  const headerColor = EMAIL_BRAND_BG;
  return `<!DOCTYPE html>
<html xmlns="http://www.w3.org/1999/xhtml" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<meta http-equiv="X-UA-Compatible" content="IE=edge">
<meta name="format-detection" content="telephone=no,date=no,address=no,email=no">
<meta name="x-apple-disable-message-reformatting">
<meta name="color-scheme" content="light">
<meta name="supported-color-schemes" content="light">
<title>${STORE_NAME}</title>
<!--[if mso]>
<style>* { font-family: Arial, Helvetica, sans-serif !important; }</style>
<![endif]-->
<style>
  :root { color-scheme: light only; supported-color-schemes: light only; }
  body,table,td,div,p,a { -webkit-text-size-adjust:100%; -ms-text-size-adjust:100%; }
  body { margin:0 !important; padding:0 !important; background:${PAGE_BG} !important; }
  img { border:0; outline:none; text-decoration:none; -ms-interpolation-mode:bicubic; }
  a { color:${BRAND_COLOR_DARK}; text-decoration:none; }
  @media (prefers-color-scheme: dark) {
    body, .em-page    { background:${PAGE_BG} !important; }
    .em-card          { background:${BODY_TINT} !important; }
    .em-header        { background:${headerColor} !important; }
    .em-ink, .em-ink * { color:${BRAND_INK} !important; }
    .em-muted         { color:${MUTED} !important; }
    .em-footer        { background:${FOOTER_TINT} !important; color:${MUTED_LIGHT} !important; }
    a.em-cta          { background:${BRAND_COLOR} !important; color:#ffffff !important; }
    a.em-link         { color:${BRAND_COLOR_DARK} !important; }
  }
  [data-ogsc] .em-page, [data-ogsb] .em-page { background:${PAGE_BG} !important; }
  [data-ogsc] .em-card, [data-ogsb] .em-card { background:${BODY_TINT} !important; }
  [data-ogsc] .em-header, [data-ogsb] .em-header { background:${headerColor} !important; }
  [data-ogsc] .em-ink, [data-ogsb] .em-ink { color:${BRAND_INK} !important; }
  [data-ogsc] .em-footer, [data-ogsb] .em-footer { background:${FOOTER_TINT} !important; color:${MUTED_LIGHT} !important; }
</style>
</head>
<body class="em-page" style="margin:0;padding:0;background:${PAGE_BG};" bgcolor="${PAGE_BG}">
<table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0" class="em-page" bgcolor="${PAGE_BG}" style="background:${PAGE_BG};">
<tr><td align="center" style="padding:32px 12px;font-family:Arial,Helvetica,sans-serif;">
<table role="presentation" width="520" cellpadding="0" cellspacing="0" border="0" class="em-card" bgcolor="${BODY_TINT}" style="max-width:520px;width:100%;background:${BODY_TINT};border-radius:16px;overflow:hidden;border:1px solid ${BORDER_TINT};">
<tr>
<td class="em-header" bgcolor="${headerColor}" align="center" style="background:${headerColor};padding:24px 28px 20px;text-align:center;">
  <img src="${STORE_LOGO_URL}" width="34" height="34" style="display:block;margin:0 auto 8px;border-radius:8px;" alt="${STORE_NAME}">
  <img src="${STORE_WORDMARK_URL}" width="120" style="display:block;margin:0 auto;width:120px;max-width:45%;height:auto;" alt="${STORE_NAME} - ${BRAND_TAGLINE}">
</td>
</tr>
<tr>
<td class="em-ink" bgcolor="${BODY_TINT}" style="background:${BODY_TINT};padding:32px 28px;color:${BRAND_INK};">
  ${opts.bodyHtml}
  ${opts.ctaText && opts.ctaUrl ? `
  <div style="text-align:center;margin-top:28px;">
    <a class="em-cta" href="${opts.ctaUrl}" style="background:${BRAND_COLOR};color:#ffffff;text-decoration:none;font-weight:700;font-size:14px;padding:14px 26px;border-radius:10px;display:inline-block;">${escapeHtml_(opts.ctaText)}</a>
  </div>` : ''}
</td>
</tr>
<tr>
<td class="em-footer" bgcolor="${FOOTER_TINT}" align="center" style="background:${FOOTER_TINT};padding:18px 28px;text-align:center;font-size:11.5px;color:${MUTED_LIGHT};">
  <div style="margin-bottom:6px;font-family:${BRAND_FONT_STACK};letter-spacing:0.04em;">${STORE_NAME.replace('-bh','')} · ${BRAND_TAGLINE}</div>
  <div>Questions? <a class="em-link" href="https://wa.me/${SUPPORT_WHATSAPP}" style="color:${BRAND_COLOR_DARK};">Message us on WhatsApp</a></div>
</td>
</tr>
</table>
</td></tr>
</table>
</body>
</html>`;
}
function sendBrandEmail_(to, subject, bodyHtml, ctaText, ctaUrl) {
  if (!to) { Logger.log('Email send skipped: missing recipient. Subject: ' + subject); return false; }
  try {
    const ok = sendViaResend_(to, subject, emailShell_({ bodyHtml, ctaText, ctaUrl }), FROM_NAME);
    if (!ok) Logger.log('Email send failed/was rejected by Resend. Recipient: ' + to + ' Subject: ' + subject);
    return ok;
  } catch (err) { Logger.log('Email send exception. Recipient: ' + to + ' Subject: ' + subject + ' Error: ' + err); return false; }
}
function firstName_(fullName) { return (fullName || '').toString().trim().split(' ')[0] || 'there'; }
function sendWelcomeEmail_(customer) {
  const firstName = (customer.name || '').split(' ')[0] || 'there';
  const body = `
    <h2 style="margin:0 0 12px;font-size:20px;">Welcome, ${escapeHtml_(firstName)} 👋</h2>
    <p style="font-size:14px;line-height:1.7;color:#4d4d4f;">Your account is ready. Next time you check out, your name and phone number will already be filled in. Just add to cart and go.</p>
    <p style="font-size:14px;line-height:1.7;color:#4d4d4f;">To log in next time, just enter your email on the login screen — we'll send a 6-digit code to this inbox, no password needed. You can also set a password any time from your Profile if you'd rather use one.</p>
  `;
  sendBrandEmail_(customer.email, `Welcome to ${STORE_NAME}!`, body, 'Start shopping', STORE_URL);
}
function orderItemRowsHtml_(items, currency) {
  return items.map(i => `
    <tr>
      <td style="padding:8px 0;width:52px;">
        ${i.image ? `<img src="${escapeHtml_(i.image)}" width="46" height="46" style="border-radius:8px;object-fit:cover;display:block;" alt="">` : ''}
      </td>
      <td style="padding:8px 10px;font-size:13.5px;">
        ${escapeHtml_(i.name)}${i.color ? `<div style="font-size:12px;color:#8C8F7C;margin-top:2px;">Color: ${escapeHtml_(i.color)}</div>` : ''}
        <div style="font-size:12px;color:#8C8F7C;margin-top:2px;">Qty ${i.qty}</div>
      </td>
      <td style="padding:8px 0;font-size:13.5px;text-align:right;vertical-align:top;">${formatMoney_(Number(i.price) * Number(i.qty), currency)}</td>
    </tr>`).join('');
}
function paymentBreakdownRowsHtml_(order) {
  const currency = order.currency === 'INR' ? 'INR' : 'BHD';
  const total = Number(order.total) || 0;
  const paid = Number(order.paidAmount) || 0;
  const due = Math.max(0, (order.amountCollected !== undefined && order.amountCollected !== '' ? Number(order.amountCollected) : total) - paid);
  const method = (order.paymentMethod || '').toString();
  const isCod = method.toLowerCase().indexOf('cod') !== -1 || method.toLowerCase().indexOf('cash on delivery') !== -1;
  const rows = [['Subtotal', formatMoney_(total, currency), true]];
  if (order.deliveryOption) {
    const fee = Number(order.shippingFee) || 0;
    rows.push([order.deliveryOption === 'same_day' ? 'Same-day delivery' : 'Standard delivery', fee > 0 ? formatMoney_(fee, currency) : 'FREE', true]);
  }
  if (order.paymentStatus === 'paid') rows.push([isCod ? 'Paid now (COD)' : `Paid now (${method || 'Prepaid'})`, formatMoney_(paid, currency), true]);
  else if (isCod) { rows.push(['Payment method', 'Cash on Delivery (COD)', false]); rows.push(['Need to be paid on delivery', formatMoney_(due, currency), true]); }
  else { rows.push(['Payment method', method || '-', false]); if (paid > 0) rows.push(['Paid now', formatMoney_(paid, currency), true]); if (due > 0) rows.push(['Balance due', formatMoney_(due, currency), true]); }
  return rows.map(([label, val, bold]) => `
    <tr>
      <td style="padding:5px 0;font-size:13px;color:#6E7260;">${label}</td>
      <td style="padding:5px 0;font-size:13px;text-align:right;font-weight:${bold ? '800' : '600'};color:#1C1C1E;">${escapeHtml_(val)}</td>
    </tr>`).join('');
}
function formatEtaLong_(ymd) {
  const m = String(ymd || '').match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (!m) return '';
  return Utilities.formatDate(new Date(Date.UTC(+m[1], +m[2] - 1, +m[3])), 'UTC', 'd MMM yyyy');
}
function preorderEtaBlockHtml_(order) {
  if (order.orderType !== 'preorder' || !order.preorderEta) return '';
  return `<p style="font-size:13.5px;margin:0 0 16px;background:#F5F7EE;border-radius:10px;padding:12px 14px;">📅 <strong>Estimated delivery:</strong> ${escapeHtml_(formatEtaLong_(ymd_(order.preorderEta)))}<br><span style="color:#6E7260;">This is an estimate. If it changes, we'll let you know.</span></p>`;
}
function orderDetailsBlockHtml_(order) {
  let items = [];
  try { items = JSON.parse(order.items || '[]'); } catch (err) {}
  const currency = order.currency === 'INR' ? 'INR' : 'BHD';
  return `
    <div style="margin-top:6px;">
      <p style="font-size:11.5px;font-weight:800;text-transform:uppercase;letter-spacing:.05em;color:#8C8F7C;margin:0 0 10px;">Order summary</p>
      <table style="width:100%;border-collapse:collapse;">${orderItemRowsHtml_(items, currency)}</table>
      <table style="width:100%;border-collapse:collapse;margin-top:12px;padding-top:12px;border-top:1px solid #E3E7D5;">${paymentBreakdownRowsHtml_(order)}</table>
      <div style="margin-top:18px;padding-top:14px;border-top:1px solid #E3E7D5;">
        <p style="font-size:11.5px;font-weight:800;text-transform:uppercase;letter-spacing:.05em;color:#8C8F7C;margin:0 0 6px;">Shipping address</p>
        <p style="font-size:13.5px;color:#1C1C1E;margin:0;line-height:1.6;">${escapeHtml_(order.customerName)}<br>${escapeHtml_(order.address)}<br>${escapeHtml_(order.phone)}</p>
      </div>
    </div>
  `;
}
function sendOrderConfirmationEmail_(order, overrideEmail, subjectPrefix) {
  const to = overrideEmail || order.customerEmail;
  const body = `
    <p style="font-size:14px;color:#1C1C1E;margin:0 0 10px;">Hi ${escapeHtml_(firstName_(order.customerName))},</p>
    <h2 style="margin:0 0 6px;font-size:20px;">${order.orderType === 'preorder' ? 'Your pre-order has been placed 🎉' : 'Your order has been placed 🎉'}</h2>
    <p style="font-size:13.5px;color:#6E7260;margin:0 0 20px;">Order <strong>${order.id}</strong>. ${order.orderType === 'preorder'
      ? "This item isn't in stock yet, so we've reserved it for you. We'll email you as soon as it's available and on its way."
      : "Our team will review it shortly, and you'll get a confirmation email as soon as it's verified."}</p>
    ${preorderEtaBlockHtml_(order)}
    ${orderDetailsBlockHtml_(order)}
  `;
  sendBrandEmail_(to, `${subjectPrefix || ''}Order ${order.id} received - ${STORE_NAME}`, body, 'Track my order', trackUrl_(order.id));
}
function sendAdminOrderNotification_(order) {
  const currency = order.currency === 'INR' ? 'INR' : 'BHD';
  const body = `
    <h2 style="margin:0 0 6px;font-size:20px;">${order.orderType === 'preorder' ? '⏳ New PRE-ORDER received' : '🛒 New order received'}</h2>
    <p style="font-size:13.5px;color:#6E7260;margin:0 0 18px;">Order <strong>${order.id}</strong> from ${escapeHtml_(order.customerName)} (${escapeHtml_(order.customerEmail)})</p>
    ${preorderEtaBlockHtml_(order)}
    ${orderDetailsBlockHtml_(order)}
  `;
  sendBrandEmail_(ADMIN_NOTIFY_EMAIL, `${order.orderType === 'preorder' ? '⏳ New PRE-ORDER' : '🛒 New order'} ${order.id} - ${formatMoney_(order.total, currency)}`, body, 'Open admin panel', STORE_URL + '/admin.html');
}
function sendOrderStatusEmail_(order, status, overrideEmail, subjectPrefix) {
  const to = (overrideEmail || order.customerEmail || '').toString().trim();
  if (!to) { Logger.log('Order status email skipped: missing recipient for order ' + (order.id || 'unknown')); return false; }
  status = String(status || '').trim().toLowerCase();
  const copy = {
    confirmed: { subject: `Order ${order.id} confirmed`, title: 'Your order is confirmed ✅', text: "Our team has verified your order. It's confirmed and we've started packing it. Once it's packed and picked up by our delivery team, you'll get a shipping email with tracking details." },
    shipped: { subject: `Order ${order.id} has shipped`, title: 'Your order is on its way', text: "Your order has been packed and handed over to our delivery team. Please keep your phone reachable in case our courier needs to reach you. Delivery details are below." },
    delivered: { subject: `Order ${order.id} delivered`, title: 'Your order has been delivered', text: "Your order has arrived and delivery is now complete. We hope you're happy with your purchase. We'd love to hear your thoughts, so please take a moment to review each item below. If anything needs attention, reach out to us on WhatsApp and we'll assist promptly." }
  }[status];
  if (!copy) { Logger.log('Order status email skipped: unsupported status "' + status + '" for order ' + (order.id || 'unknown')); return false; }
  let extra = '';
  if (status === 'shipped') {
    const trackingNumber = String(order.trackingNumber || '').trim();
    const trackingUrl = String(order.trackingUrl || '').trim();
    const hasValidTrackingUrl = /^https?:\/\/\S+$/i.test(trackingUrl);
    const orderTrackingUrl = trackingUrl || 'https://souqify-bh.com/track';
    if (trackingNumber && hasValidTrackingUrl) {
      extra = `
        <div style="font-size:13.5px;margin:14px 0 0;background:#F5F7EE;border-radius:10px;padding:12px 14px;">
          <strong>Tracking number:</strong> ${escapeHtml_(trackingNumber)}
          <br>
          <a class="em-link" href="${escapeHtml_(orderTrackingUrl)}" style="display:inline-block;margin-top:6px;color:${BRAND_COLOR_DARK};font-weight:700;text-decoration:none;">Track your order →</a>
          <br>
          <a class="em-link" href="${escapeHtml_(trackingUrl)}" style="display:inline-block;margin-top:6px;color:#6E7260;font-weight:600;text-decoration:none;">Track with courier →</a>
        </div>`;
    } else if (trackingNumber) {
      extra = `<p style="font-size:13.5px;margin:14px 0 0;background:#F5F7EE;border-radius:10px;padding:12px 14px;"><strong>Tracking number:</strong> ${escapeHtml_(trackingNumber)}<br><a class="em-link" href="${escapeHtml_(orderTrackingUrl)}" style="display:inline-block;margin-top:6px;color:${BRAND_COLOR_DARK};font-weight:700;text-decoration:none;">Track your order →</a></p>`;
    } else if (hasValidTrackingUrl) {
      extra = `<p style="font-size:13.5px;margin:14px 0 0;background:#F5F7EE;border-radius:10px;padding:12px 14px;"><a class="em-link" href="${escapeHtml_(orderTrackingUrl)}" style="color:${BRAND_COLOR_DARK};font-weight:700;text-decoration:none;">Track your order →</a><br><a class="em-link" href="${escapeHtml_(trackingUrl)}" style="display:inline-block;margin-top:6px;color:#6E7260;font-weight:600;text-decoration:none;">Track with courier →</a></p>`;
    } else {
      extra = `<p style="font-size:13.5px;margin:14px 0 0;color:#6E7260;"><a class="em-link" href="${escapeHtml_(orderTrackingUrl)}" style="color:${BRAND_COLOR_DARK};font-weight:700;text-decoration:none;">Track your order →</a><br>Your tracking number will follow shortly.</p>`;
    }
  }
  if (status === 'delivered') {
    let items = [];
    try { items = JSON.parse(order.items || '[]'); } catch (err) {}
    if (items.length) {
      const rows = items.map(i => `
        <tr>
          <td style="padding:8px 0;width:52px;">
            ${i.image ? `<img src="${escapeHtml_(i.image)}" width="42" height="42" style="border-radius:8px;object-fit:cover;display:block;" alt="">` : ''}
          </td>
          <td style="padding:8px 10px;font-size:13px;">${escapeHtml_(i.name)}</td>
          <td style="padding:8px 0;text-align:right;">
            <a href="${escapeHtml_(STORE_URL)}/?reviewProduct=${encodeURIComponent(i.id)}" style="font-size:12.5px;font-weight:700;color:${BRAND_COLOR};text-decoration:none;">★ Rate & review</a>
          </td>
        </tr>`).join('');
      extra += `
        <div style="margin-top:22px;padding-top:18px;border-top:1px solid #E3E7D5;">
          <p style="font-size:13.5px;font-weight:800;margin:0 0 4px;">Rate your purchase</p>
          <p style="font-size:12.5px;color:#6E7260;margin:0 0 12px;">Tell us what you thought of each item. It only takes a moment.</p>
          <table style="width:100%;border-collapse:collapse;">${rows}</table>
        </div>`;
    }
  }
  const body = `
    <p style="font-size:14px;color:#1C1C1E;margin:0 0 10px;">Hi ${escapeHtml_(firstName_(order.customerName))},</p>
    <h2 style="margin:0 0 10px;font-size:20px;">${copy.title}</h2>
    <p style="font-size:13.5px;color:#6E7260;margin:0 0 20px;">Order <strong>${escapeHtml_(order.id)}</strong>. ${copy.text}</p>
    ${orderDetailsBlockHtml_(order)}
    ${extra}
  `;
  const ctaUrl = status === 'delivered' ? STORE_URL : trackUrl_(order.id);
  const ctaText = status === 'delivered' ? 'Visit the store' : 'Track your order';
  return sendBrandEmail_(to, (subjectPrefix || '') + copy.subject, body, ctaText, ctaUrl);
}
function sendPaymentReceivedEmail_(order, overrideEmail, subjectPrefix) {
  const to = overrideEmail || order.customerEmail;
  if (!to) return;
  const currency = order.currency === 'INR' ? 'INR' : 'BHD';
  const paid = Number(order.paidAmount || order.total) || 0;
  const body = `
    <p style="font-size:14px;color:#1C1C1E;margin:0 0 10px;">Hi ${escapeHtml_(firstName_(order.customerName))},</p>
    <h2 style="margin:0 0 10px;font-size:20px;">Payment received. Thank you! 🎉</h2>
    <p style="font-size:13.5px;color:#6E7260;margin:0 0 20px;">We've collected <strong>${formatMoney_(paid, currency)}</strong> cash on delivery for order <strong>${order.id}</strong>. We really appreciate your business. Thanks for shopping with ${STORE_NAME}!</p>
    ${orderDetailsBlockHtml_(order)}
  `;
  sendBrandEmail_(to, (subjectPrefix || '') + `Payment received - order ${order.id}`, body, 'Visit the store', STORE_URL);
}
function sendNewsletterConfirmationEmail_(email) {
  const body = `
    <h2 style="margin:0 0 12px;font-size:20px;">You're subscribed 🎉</h2>
    <p style="font-size:14px;line-height:1.7;color:#4d4d4f;">You'll get an email whenever we drop new gadgets, restocks, or Bahrain-only offers. No spam. Just the good stuff.</p>
  `;
  sendBrandEmail_(email, `You're on the list - ${STORE_NAME}`, body, 'Browse the shop', STORE_URL);
}

/* ================= product activity (live viewers + real recent-order counts) ================= */
const VIEW_HEARTBEAT_TTL_SECONDS = 90;
const VIEW_CACHE_TTL_SECONDS = 300;
const ORDER_ACTIVITY_WINDOW_MINUTES = 60;
function viewCacheKey_(productId) { return 'pv_' + productId; }
function trackProductView_(body) {
  const productId = (body.productId || '').toString();
  const sessionId = (body.sessionId || '').toString();
  if (!productId || !sessionId) return jsonOut_({ ok: false, error: 'Missing productId or sessionId' });
  const cache = CacheService.getScriptCache();
  const key = viewCacheKey_(productId);
  let entries = {};
  try { const raw = cache.get(key); if (raw) entries = JSON.parse(raw); } catch (e) { entries = {}; }
  const now = Date.now();
  const cutoff = now - VIEW_HEARTBEAT_TTL_SECONDS * 1000;
  Object.keys(entries).forEach(sid => { if (entries[sid] < cutoff) delete entries[sid]; });
  entries[sessionId] = now;
  try { cache.put(key, JSON.stringify(entries), VIEW_CACHE_TTL_SECONDS); } catch (e) {}
  return jsonOut_({ ok: true, viewers: Object.keys(entries).length });
}
function recentOrderCountsForProducts_(productIds) {
  const cacheKey = 'gm_recentOrderCounts';
  let allCounts = getCache_(cacheKey);
  if (!allCounts) {
    allCounts = {};
    const cutoff = Date.now() - ORDER_ACTIVITY_WINDOW_MINUTES * 60 * 1000;
    const orders = sheetToObjects_(ordersSheet_());
    orders.forEach(o => {
      const ts = new Date(o.timestamp).getTime();
      if (!ts || ts < cutoff) return;
      let items = [];
      try { items = JSON.parse(o.items || '[]'); } catch (e) { return; }
      items.forEach(it => { if (!it || !it.id) return; allCounts[it.id] = (allCounts[it.id] || 0) + 1; });
    });
    setCache_(cacheKey, allCounts);
  }
  const out = {};
  productIds.forEach(pid => { out[pid] = allCounts[pid] || 0; });
  return out;
}
function getProductActivity_(body) {
  const productIds = Array.isArray(body.productIds) ? body.productIds.map(String) : [];
  if (!productIds.length) return jsonOut_({ ok: false, error: 'Missing productIds' });
  const cache = CacheService.getScriptCache();
  const now = Date.now();
  const cutoff = now - VIEW_HEARTBEAT_TTL_SECONDS * 1000;
  const viewers = {};
  productIds.forEach(pid => {
    let entries = {};
    try { const raw = cache.get(viewCacheKey_(pid)); if (raw) entries = JSON.parse(raw); } catch (e) { entries = {}; }
    let count = 0;
    Object.keys(entries).forEach(sid => { if (entries[sid] >= cutoff) count++; });
    viewers[pid] = count;
  });
  const orders = recentOrderCountsForProducts_(productIds);
  return jsonOut_({ ok: true, viewers, orders });
}

/* ================= order tracking page + delivery stage ================= */
const DELIVERY_STAGES = ['Order confirmed', 'Booked delivery slot', 'Picked by courier partner', 'Delivery hub', 'Out for delivery', 'Delivered'];
function trackUrl_(orderId) { return STORE_URL + '/track.html?id=' + encodeURIComponent(orderId); }
function trackOrder_(body) {
  try {
    const id = String(body.orderId || '').trim().toUpperCase();
    if (!id || id.length > 40) return jsonOut_({ ok: false, error: 'Please enter a valid order number.' });
    const order = sheetToObjects_(ordersSheet_()).find(o => String(o.id || '').toUpperCase() === id);
    if (!order) return jsonOut_({ ok: false, error: 'We could not find an order with this number. Please check it and try again.' });
    const orderStatus = String(order.orderStatus || 'new').toLowerCase();
    const paymentStatus = String(order.paymentStatus || '').toLowerCase();
    let status = 'placed';
    if (orderStatus === 'cancelled' || paymentStatus === 'cancelled') status = 'cancelled';
    else if (orderStatus === 'delivered') status = 'delivered';
    else if (orderStatus === 'shipped') status = 'shipped';
    else if (orderStatus === 'confirmed') status = 'confirmed';
    const method = String(order.paymentMethod || '').toLowerCase();
    const isCod = method.indexOf('cod') !== -1 || method.indexOf('cash on delivery') !== -1;
    let items = [];
    try { items = JSON.parse(order.items || '[]'); } catch (err) { items = []; }
    items = items.map(i => ({ name: String(i.name || 'Item'), qty: Number(i.qty) || 1, color: i.color ? String(i.color) : '', image: /^https?:\/\//i.test(String(i.image || '')) ? String(i.image) : '' }));
    const ts = order.timestamp ? new Date(order.timestamp) : null;
    const validTs = ts && !isNaN(ts.getTime()) ? ts : null;
    const dateOnly_ = v => {
      if (!v) return '';
      if (Object.prototype.toString.call(v) === '[object Date]') { if (isNaN(v.getTime())) return ''; try { return Utilities.formatDate(v, 'GMT+3', 'yyyy-MM-dd'); } catch (e) { return ''; } }
      return String(v);
    };
    const isGift = String(order.orderType || '') === 'gift';
    const showTracking = status === 'shipped' || status === 'delivered';
    const stage = String(order.deliveryStage || '');
    return jsonOut_({
      ok: true,
      order: {
        id: String(order.id), placedAt: validTs ? validTs.toISOString() : '', status,
        deliveryStage: status === 'shipped' && DELIVERY_STAGES.indexOf(stage) !== -1 ? stage : '',
        paymentMode: isCod ? 'cod' : 'prepaid', paymentStatus, paymentMethod: String(order.paymentMethod || ''),
        total: Number(order.total) || 0, currency: order.currency === 'INR' ? 'INR' : 'BHD', isGift,
        deliveryDate: isGift ? dateOnly_(order.deliveryDate) : '', deliveryTimeSlot: isGift ? String(order.deliveryTimeSlot || '') : '',
        trackingNumber: showTracking ? String(order.trackingNumber || '') : '',
        trackingUrl: showTracking && /^https?:\/\//i.test(String(order.trackingUrl || '')) ? String(order.trackingUrl) : '',
        items
      }
    });
  } catch (err) {
    Logger.log('trackOrder_ failed: ' + err);
    return jsonOut_({ ok: false, error: 'We had trouble looking up that order. Please try again in a moment or message us on WhatsApp.' });
  }
}
function updateDeliveryStage_(body) {
  if (body.password !== ADMIN_PASSWORD) return jsonOut_({ ok: false, error: 'Invalid admin password' });
  const stage = String(body.stage || '');
  if (stage && DELIVERY_STAGES.indexOf(stage) === -1) return jsonOut_({ ok: false, error: 'Unknown delivery stage.' });
  const sheet = ordersSheet_();
  ensureHeaders_(sheet, ['deliveryStage']);
  const map = headerMap_(sheet);
  const idCol = (map['id'] || 1) - 1;
  const values = sheet.getDataRange().getValues();
  for (let i = 1; i < values.length; i++) {
    if (values[i][idCol] === body.id) {
      sheet.getRange(i + 1, map['deliveryStage']).setValue(stage);
      if (stage === 'Delivered') updateOrderStatus_({ id: body.id, orderStatus: 'delivered' });
      return jsonOut_({ ok: true });
    }
  }
  return jsonOut_({ ok: false, error: 'Order not found' });
}
function buildAdminCore_() {
  return { ok: true, products: sheetToObjects_(productsSheet_()).map(withImagesArray_), orders: sheetToObjects_(ordersSheet_()), settings: readSettings_() };
}
function buildAdminExtra_() {
  return { ok: true,
    customers: sheetToObjects_(customersSheet_()).map(stripAuthFields_),
    subscribers: sheetToObjects_(subscribersSheet_()),
    campaigns: sheetToObjects_(campaignsSheet_()),
    promoCodes: sheetToObjects_(promoCodesSheet_()),
    media: sheetToObjects_(mediaSheet_()).sort((a, b) => (Number(a.sortOrder) || 0) - (Number(b.sortOrder) || 0)),
    returns: sheetToObjects_(returnsSheet_()),
    giveawayEntries: sheetToObjects_(giveawayEntriesSheet_()),
    cartOffers: sheetToObjects_(cartOffersSheet_()) };
}
function adminBootstrapCore_(fresh) { return cachedAdminJson_('adm_core', fresh, buildAdminCore_); }
function adminBootstrapExtra_(fresh) { return cachedAdminJson_('adm_extra', fresh, buildAdminExtra_); }

/* ===== ACCOUNTS ADD-ON for backend-Code.gs  (paste at the very BOTTOM of Code.gs) =====
 * Sheets auto-created: Expenses, AcctOrders.
 * Settings keys used (stored in the existing Settings tab): acctInrRate, acctCourierFee,
 * acctCourierDeduct, acctCategories, acctSeller.
 */
const EXPENSE_HEADERS = ['id','date','kind','category','description','vendor','amount','status','paidDate','method','ref','createdAt'];
const ACCTORDER_HEADERS = ['orderId','invoiceNo','invoiceDate','creditNoteNo','creditNoteDate','shippedDate','deliveredDate','received','receivedDate','receivedAmount','notes','deliveredBy','deleted'];
const ACCT_DELETE_PASSCODE = '786'; // passcode needed to delete / restore an invoice
const ACCT_DATE_COLS_ = { date:1, paidDate:1, invoiceDate:1, creditNoteDate:1, shippedDate:1, deliveredDate:1, receivedDate:1 };
function expensesSheet_() { return getSheet_('Expenses', EXPENSE_HEADERS); }
function acctOrdersSheet_() { return getSheet_('AcctOrders', ACCTORDER_HEADERS); }
function acctRows_(sheet) {
  let tz = 'GMT+3'; try { tz = SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone() || tz; } catch (e) {} // looked up ONCE (was slow per cell)
  const v = sheet.getDataRange().getValues(); const h = v.shift();
  return v.filter(r => r[0] !== '').map(r => { const o = {}; h.forEach((k, i) => o[k] = (r[i] instanceof Date && ACCT_DATE_COLS_[k]) ? Utilities.formatDate(r[i], tz, 'yyyy-MM-dd') : r[i]); return o; });
}
function acctToday_() { return Utilities.formatDate(new Date(), 'GMT+3', 'yyyy-MM-dd'); }
function acctYmd_(d) { const x = new Date(d); if (isNaN(x.getTime())) return acctToday_(); return Utilities.formatDate(x, 'GMT+3', 'yyyy-MM-dd'); }

// Gives every confirmed/shipped/delivered/cancelled order a sequential invoice number
// (and a credit note number when cancelled), and stamps shipped/delivered dates once.
// hookId = the order that was just changed (gets today's date; older orders are back-filled
// with their original order date).
function acctSync_(hookId) {
  const lock = LockService.getScriptLock();
  try { lock.waitLock(10000); } catch (e) { return; }
  try {
    const sh = acctOrdersSheet_(), map = headerMap_(sh), n = sh.getLastColumn();
    const vals = sh.getDataRange().getValues();
    const col = k => map[k] - 1, rowOf = {};
    for (let i = 1; i < vals.length; i++) if (vals[i][0] !== '') rowOf[vals[i][col('orderId')]] = i;
    const num = (s, p) => Number(String(s || '').replace(p, '')) || 0;
    let inv = 0, cn = 0;
    for (let i = 1; i < vals.length; i++) { inv = Math.max(inv, num(vals[i][col('invoiceNo')], 'INV-')); cn = Math.max(cn, num(vals[i][col('creditNoteNo')], 'CN-')); }
    const pad = x => ('000000' + x).slice(-6);
    const orders = sheetToObjects_(ordersSheet_()).sort((a, b) => new Date(a.timestamp) - new Date(b.timestamp));
    let changed = false;
    orders.forEach(o => {
      const st = String(o.orderStatus || '').toLowerCase();
      if (['confirmed', 'shipped', 'delivered', 'cancelled'].indexOf(st) === -1) return;
      const today = (o.id === hookId) ? acctToday_() : acctYmd_(o.timestamp);
      if (rowOf[o.id] === undefined) {
        const nr = new Array(n).fill('');
        nr[col('orderId')] = o.id; nr[col('invoiceNo')] = 'INV-' + pad(++inv); nr[col('invoiceDate')] = acctYmd_(o.timestamp); nr[col('received')] = false;
        vals.push(nr); rowOf[o.id] = vals.length - 1; changed = true;
      }
      const r = vals[rowOf[o.id]];
      if (st === 'cancelled' && !r[col('creditNoteNo')]) { r[col('creditNoteNo')] = 'CN-' + pad(++cn); r[col('creditNoteDate')] = today; changed = true; }
      if ((st === 'shipped' || st === 'delivered') && !r[col('shippedDate')]) { r[col('shippedDate')] = today; changed = true; }
      if (st === 'delivered' && !r[col('deliveredDate')]) { r[col('deliveredDate')] = today; changed = true; }
    });
    if (changed) sh.getRange(1, 1, vals.length, n).setValues(vals); // ONE write instead of hundreds
  } finally { lock.releaseLock(); }
}
function acctOnStatus_(orderId) { try { acctSync_(orderId); } catch (e) { Logger.log('acctSync failed: ' + e); } }

function buildAcctData_() {
  if (acctNeedsSync_()) acctSync_('');   // only does the slow work when something actually changed
  return { ok: true, orders: sheetToObjects_(ordersSheet_()), docs: acctRows_(acctOrdersSheet_()), expenses: acctRows_(expensesSheet_()), settings: readSettings_() };
}
function acctGetDataCore_(fresh) { return cachedAdminJson_('adm_acct', fresh, buildAcctData_); }
// Cheap check: reads only 2 Orders columns + the small AcctOrders sheet.
function acctNeedsSync_() {
  try {
    const osh = ordersSheet_(), om = headerMap_(osh), last = osh.getLastRow();
    if (last < 2) return false;
    const ids = osh.getRange(2, om['id'], last - 1, 1).getValues();
    const sts = osh.getRange(2, om['orderStatus'], last - 1, 1).getValues();
    const ash = acctOrdersSheet_(), am = headerMap_(ash), alast = ash.getLastRow(), rows = {};
    if (alast >= 2) ash.getRange(2, 1, alast - 1, ash.getLastColumn()).getValues().forEach(r => { if (r[0] !== '') rows[r[am['orderId'] - 1]] = r; });
    for (let i = 0; i < ids.length; i++) {
      if (ids[i][0] === '') continue;
      const st = String(sts[i][0] || '').toLowerCase();
      if (['confirmed', 'shipped', 'delivered', 'cancelled'].indexOf(st) === -1) continue;
      const r = rows[ids[i][0]];
      if (!r) return true;
      if (st === 'cancelled' && !r[am['creditNoteNo'] - 1]) return true;
      if ((st === 'shipped' || st === 'delivered') && !r[am['shippedDate'] - 1]) return true;
      if (st === 'delivered' && !r[am['deliveredDate'] - 1]) return true;
    }
    return false;
  } catch (e) { return true; }
}
function acctSaveExpenseCore_(b) {
  const amount = Number(b.amount);
  if (!(amount > 0)) return jsonOut_({ ok: false, error: 'Enter an amount greater than 0.' });
  if (!b.category) return jsonOut_({ ok: false, error: 'Choose a category.' });
  const sh = expensesSheet_(), map = headerMap_(sh);
  const data = { date: b.date || acctToday_(), kind: b.kind === 'purchase' ? 'purchase' : 'expense', category: b.category, description: b.description || '',
    vendor: b.vendor || '', amount: round3_(amount), status: b.status === 'paid' ? 'paid' : 'unpaid', paidDate: b.status === 'paid' ? (b.paidDate || acctToday_()) : '', method: b.method || '', ref: b.ref || '' };
  if (b.id) {
    const v = sh.getDataRange().getValues();
    for (let i = 1; i < v.length; i++) if (v[i][0] === b.id) { Object.keys(data).forEach(k => { if (map[k]) sh.getRange(i + 1, map[k]).setValue(data[k]); }); return jsonOut_({ ok: true, id: b.id }); }
    return jsonOut_({ ok: false, error: 'Entry not found.' });
  }
  const id = 'EXP-' + new Date().getTime(), row = new Array(sh.getLastColumn()).fill('');
  data.id = id; data.createdAt = new Date();
  Object.keys(data).forEach(k => { if (map[k]) row[map[k] - 1] = data[k]; });
  sh.appendRow(row);
  return jsonOut_({ ok: true, id });
}
function acctDeleteExpenseCore_(b) {
  if (String(b.passcode || '') !== ACCT_DELETE_PASSCODE) return jsonOut_({ ok: false, error: 'Wrong passcode.' });
  const sh = expensesSheet_(), v = sh.getDataRange().getValues();
  for (let i = 1; i < v.length; i++) if (v[i][0] === b.id) { sh.deleteRow(i + 1); return jsonOut_({ ok: true }); }
  return jsonOut_({ ok: false, error: 'Entry not found.' });
}
// Mark one or many orders as money-received (or undo).
function acctMarkReceivedCore_(b) {
  acctSync_('');
  const ids = Array.isArray(b.ids) ? b.ids : [], on = b.received !== false;
  const sh = acctOrdersSheet_(), map = headerMap_(sh), v = sh.getDataRange().getValues();
  if (b.deleteInvoice !== undefined) { // delete (hide from the books) or restore an invoice; needs the passcode
    if (String(b.passcode || '') !== ACCT_DELETE_PASSCODE) return jsonOut_({ ok: false, error: 'Wrong passcode.' });
    let c = 0;
    for (let i = 1; i < v.length; i++) if (ids.indexOf(v[i][0]) !== -1) { sh.getRange(i + 1, map['deleted']).setValue(!!b.deleteInvoice); c++; }
    return jsonOut_({ ok: true, updated: c });
  }
  if (b.deliveredBy !== undefined) { // choose who delivers: 'delybell' or 'own'
    const who = b.deliveredBy === 'own' ? 'own' : 'delybell'; let c = 0;
    for (let i = 1; i < v.length; i++) if (ids.indexOf(v[i][0]) !== -1) { sh.getRange(i + 1, map['deliveredBy']).setValue(who); c++; }
    return jsonOut_({ ok: true, updated: c });
  }
  const amounts = b.amounts || {}; let n = 0;
  for (let i = 1; i < v.length; i++) if (ids.indexOf(v[i][0]) !== -1) {
    sh.getRange(i + 1, map['received']).setValue(on);
    sh.getRange(i + 1, map['receivedDate']).setValue(on ? (b.date || acctToday_()) : '');
    sh.getRange(i + 1, map['receivedAmount']).setValue(on ? Number(amounts[v[i][0]] || 0) : '');
    n++;
  }
  return jsonOut_({ ok: true, updated: n });
}

// Public entry points: any crash is returned as a readable error instead of an HTML error page.
function acctSafe_(fn) { try { return fn(); } catch (e) { Logger.log('Accounts error: ' + e + ' ' + (e && e.stack)); return jsonOut_({ ok: false, error: 'Accounts error: ' + (e && e.message ? e.message : e) }); } }
function acctGetData_(fresh) { return acctSafe_(() => acctGetDataCore_(fresh)); }
function acctSaveExpense_(b) { return acctSafe_(() => acctSaveExpenseCore_(b)); }
function acctDeleteExpense_(b) { return acctSafe_(() => acctDeleteExpenseCore_(b)); }
function acctMarkReceived_(b) { return acctSafe_(() => acctMarkReceivedCore_(b)); }


/* ===== ADMIN SPEED-UP: compressed, chunked cache + warm-up trigger (paste at the very BOTTOM) =====
 * CacheService only holds 100KB per key, so big payloads are gzipped, base64'd and split into
 * chunks. The admin login/refresh then gets answered from cache in about a second instead of
 * re-reading every sheet. The cache is cleared automatically after any write (see doPost) and
 * rebuilt every 5 minutes by warmAdminCache_ (run createWarmupTrigger once).
 */
const ADMIN_CACHE_TTL = 600;          // seconds
const ADMIN_CACHE_KEYS_ = ['adm_core', 'adm_extra', 'adm_acct'];
const BIG_CHUNK_ = 90000;
function putBig_(key, json, ttl) {
  try {
    const b64 = Utilities.base64Encode(Utilities.gzip(Utilities.newBlob(json, 'application/json')).getBytes());
    const n = Math.ceil(b64.length / BIG_CHUNK_), kv = {};
    if (n > 40) return false;
    for (let i = 0; i < n; i++) kv[key + '_' + i] = b64.substr(i * BIG_CHUNK_, BIG_CHUNK_);
    kv[key] = String(n);   // written last: a reader that sees the count sees every chunk
    CacheService.getScriptCache().putAll(kv, ttl || ADMIN_CACHE_TTL);
    return true;
  } catch (e) { return false; }
}
function getBig_(key) {
  try {
    const c = CacheService.getScriptCache(), n = Number(c.get(key));
    if (!n) return null;
    const names = []; for (let i = 0; i < n; i++) names.push(key + '_' + i);
    const got = c.getAll(names); let b64 = '';
    for (let i = 0; i < n; i++) { const part = got[key + '_' + i]; if (!part) return null; b64 += part; }
    return Utilities.ungzip(Utilities.newBlob(Utilities.base64Decode(b64), 'application/x-gzip')).getDataAsString();
  } catch (e) { return null; }
}
function adminCacheClear_() {
  try {
    const names = [];
    ADMIN_CACHE_KEYS_.forEach(k => { names.push(k); for (let i = 0; i < 40; i++) names.push(k + '_' + i); });
    CacheService.getScriptCache().removeAll(names);
  } catch (e) {}
}
function cachedAdminJson_(key, fresh, builder) {
  if (!fresh) { const hit = getBig_(key); if (hit) return ContentService.createTextOutput(hit).setMimeType(ContentService.MimeType.JSON); }
  const json = JSON.stringify(builder());
  putBig_(key, json, ADMIN_CACHE_TTL);
  return ContentService.createTextOutput(json).setMimeType(ContentService.MimeType.JSON);
}
function warmAdminCache_() {
  try { cachedAdminJson_('adm_core', true, buildAdminCore_); } catch (e) { Logger.log('warm core: ' + e); }
  try { cachedAdminJson_('adm_extra', true, buildAdminExtra_); } catch (e) { Logger.log('warm extra: ' + e); }
  try { cachedAdminJson_('adm_acct', true, buildAcctData_); } catch (e) { Logger.log('warm acct: ' + e); }
}
// RUN THIS ONCE from the Apps Script editor (select it, press Run, accept permissions).
function createWarmupTrigger() {
  ScriptApp.getProjectTriggers().forEach(t => { if (t.getHandlerFunction() === 'warmAdminCache_') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('warmAdminCache_').timeBased().everyMinutes(5).create();
  warmAdminCache_();
}
