const DATA = window.HANTAI_PRODUCT_DATA || { products: [], priceMeta: {} };
const AUTH_CONFIG = window.HANTAI_AUTH_CONFIG || { enabled: false };
const STORAGE_KEY = 'hantai-quote-builder-v1';
let appStarted = false;

const state = {
  products: DATA.products || [],
  activeCategory: 'all',
  query: '',
  quote: [],
};

const els = {
  productCount: document.querySelector('#product-count'),
  rateMeta: document.querySelector('#rate-meta'),
  search: document.querySelector('#product-search'),
  clearSearch: document.querySelector('#clear-search'),
  categoryFilters: document.querySelector('#category-filters'),
  resultStatus: document.querySelector('#result-status'),
  resultList: document.querySelector('#result-list'),
  quoteBody: document.querySelector('#quote-body'),
  grandTotal: document.querySelector('#grand-total'),
  projectName: document.querySelector('#project-name'),
  quoteDate: document.querySelector('#quote-date'),
  addCustom: document.querySelector('#add-custom'),
  printQuote: document.querySelector('#print-quote'),
  exportExcel: document.querySelector('#export-excel'),
  clearQuote: document.querySelector('#clear-quote'),
  customDialog: document.querySelector('#custom-dialog'),
  cancelCustom: document.querySelector('#cancel-custom'),
  customModel: document.querySelector('#custom-model'),
  customName: document.querySelector('#custom-name'),
  customSize: document.querySelector('#custom-size'),
  customWeight: document.querySelector('#custom-weight'),
  customPrice: document.querySelector('#custom-price'),
  customQty: document.querySelector('#custom-qty'),
  loginForm: document.querySelector('#login-form'),
  loginAccount: document.querySelector('#login-account'),
  loginPassword: document.querySelector('#login-password'),
  loginError: document.querySelector('#login-error'),
  logoutButton: document.querySelector('#logout-button'),
  cartFab: document.querySelector('#cart-fab'),
  cartFabCount: document.querySelector('#cart-fab-count'),
  cartFabTotal: document.querySelector('#cart-fab-total'),
  cartDrawer: document.querySelector('#cart-drawer'),
  cartBackdrop: document.querySelector('#cart-backdrop'),
  cartClose: document.querySelector('#cart-close'),
  cartList: document.querySelector('#cart-list'),
  cartDrawerCount: document.querySelector('#cart-drawer-count'),
  cartDrawerTotal: document.querySelector('#cart-drawer-total'),
};

const currencyFormatter = new Intl.NumberFormat('zh-CN', {
  style: 'currency',
  currency: 'CNY',
  maximumFractionDigits: 1,
});

const EXPORT_IMAGE_WIDTH = 170;
const EXPORT_IMAGE_HEIGHT = 120;
const EXPORT_IMAGE_FETCH_WIDTH = 720;
const EXPORT_IMAGE_FETCH_HEIGHT = 540;
const XLSX_IMAGE_COLUMN_WIDTH = 26;
const XLSX_IMAGE_CELL_WIDTH = 190;
const XLSX_IMAGE_ROW_HEIGHT = 95;
const XLSX_IMAGE_CELL_HEIGHT = Math.round(XLSX_IMAGE_ROW_HEIGHT * 4 / 3);

function escapeHtml(value) {
  return String(value ?? '')
    .replaceAll('&', '&amp;')
    .replaceAll('<', '&lt;')
    .replaceAll('>', '&gt;')
    .replaceAll('"', '&quot;')
    .replaceAll("'", '&#39;');
}

function normalize(value) {
  return String(value || '')
    .toLowerCase()
    .replace(/[，。/｜|·,.;:：\-_+&()（）\s]+/g, '');
}

function currency(value) {
  return currencyFormatter.format(Number(value || 0));
}

function productPriceLabel(product) {
  const price = Number(product.unitPrice || 0);
  const unit = String(product.priceUnit || '').trim();
  return price > 0
    ? `${currency(price)}${unit ? `/${unit}` : ''}`
    : (product.displayPrice || '价格待定');
}

function humanizeProductDetail(value) {
  return String(value || '')
    .replace(/\s*\+\s*/g, ' / ')
    .replace(/\s*\*\s*/g, ' × ')
    .replace(/\s*｜\s*/g, ' · ')
    .replace(/\s{2,}/g, ' ')
    .trim();
}

function productSizeDetail(product) {
  const raw = String(product.size || '').trim();
  const values = raw.includes('+') ? raw.split('+').map((part) => Number(part.trim())) : [];
  const isNumericSequence = values.length >= 5 && values.every(Number.isFinite);

  if (isNumericSequence) {
    const step = values[1] - values[0];
    const hasRegularStep = step > 0 && values.slice(2).every((value, index) => (
      Math.abs((value - values[index + 1]) - step) < 0.0001
    ));
    if (hasRegularStep) {
      const unit = String(product.priceUnit || '').trim();
      const unitText = unit ? ` ${unit}` : '';
      return ['可选规格', `${values[0]}–${values[values.length - 1]}${unitText}（每 ${step}${unitText} 一档）`];
    }
  }

  return ['规格', humanizeProductDetail(raw)];
}

function productDetailRows(product) {
  const rows = [];
  if (product.size) rows.push(productSizeDetail(product));
  if (product.weight) rows.push(['重量', `${humanizeProductDetail(product.weight)} kg`]);
  if (!rows.length && product.material) rows.push(['说明', humanizeProductDetail(product.material)]);
  if (!rows.length) rows.push(['说明', '产品资料待补充']);
  return rows;
}

function todayIso() {
  const date = new Date();
  date.setMinutes(date.getMinutes() - date.getTimezoneOffset());
  return date.toISOString().slice(0, 10);
}

function makeRowId() {
  return `row-${Date.now()}-${Math.random().toString(36).slice(2, 8)}`;
}

function sha256Fallback(value) {
  const bytes = new TextEncoder().encode(value);
  const bitLength = bytes.length * 8;
  const paddedLength = (((bytes.length + 9 + 63) >> 6) << 6);
  const padded = new Uint8Array(paddedLength);
  padded.set(bytes);
  padded[bytes.length] = 0x80;
  const view = new DataView(padded.buffer);
  view.setUint32(paddedLength - 4, bitLength, false);

  const h = new Uint32Array([
    0x6a09e667, 0xbb67ae85, 0x3c6ef372, 0xa54ff53a,
    0x510e527f, 0x9b05688c, 0x1f83d9ab, 0x5be0cd19,
  ]);
  const k = new Uint32Array([
    0x428a2f98, 0x71374491, 0xb5c0fbcf, 0xe9b5dba5, 0x3956c25b, 0x59f111f1, 0x923f82a4, 0xab1c5ed5,
    0xd807aa98, 0x12835b01, 0x243185be, 0x550c7dc3, 0x72be5d74, 0x80deb1fe, 0x9bdc06a7, 0xc19bf174,
    0xe49b69c1, 0xefbe4786, 0x0fc19dc6, 0x240ca1cc, 0x2de92c6f, 0x4a7484aa, 0x5cb0a9dc, 0x76f988da,
    0x983e5152, 0xa831c66d, 0xb00327c8, 0xbf597fc7, 0xc6e00bf3, 0xd5a79147, 0x06ca6351, 0x14292967,
    0x27b70a85, 0x2e1b2138, 0x4d2c6dfc, 0x53380d13, 0x650a7354, 0x766a0abb, 0x81c2c92e, 0x92722c85,
    0xa2bfe8a1, 0xa81a664b, 0xc24b8b70, 0xc76c51a3, 0xd192e819, 0xd6990624, 0xf40e3585, 0x106aa070,
    0x19a4c116, 0x1e376c08, 0x2748774c, 0x34b0bcb5, 0x391c0cb3, 0x4ed8aa4a, 0x5b9cca4f, 0x682e6ff3,
    0x748f82ee, 0x78a5636f, 0x84c87814, 0x8cc70208, 0x90befffa, 0xa4506ceb, 0xbef9a3f7, 0xc67178f2,
  ]);
  const w = new Uint32Array(64);
  const rotr = (x, n) => (x >>> n) | (x << (32 - n));

  for (let offset = 0; offset < padded.length; offset += 64) {
    for (let i = 0; i < 16; i += 1) w[i] = view.getUint32(offset + i * 4, false);
    for (let i = 16; i < 64; i += 1) {
      const s0 = rotr(w[i - 15], 7) ^ rotr(w[i - 15], 18) ^ (w[i - 15] >>> 3);
      const s1 = rotr(w[i - 2], 17) ^ rotr(w[i - 2], 19) ^ (w[i - 2] >>> 10);
      w[i] = (w[i - 16] + s0 + w[i - 7] + s1) >>> 0;
    }

    let [a, b, c, d, e, f, g, hh] = h;
    for (let i = 0; i < 64; i += 1) {
      const s1 = rotr(e, 6) ^ rotr(e, 11) ^ rotr(e, 25);
      const ch = (e & f) ^ (~e & g);
      const temp1 = (hh + s1 + ch + k[i] + w[i]) >>> 0;
      const s0 = rotr(a, 2) ^ rotr(a, 13) ^ rotr(a, 22);
      const maj = (a & b) ^ (a & c) ^ (b & c);
      const temp2 = (s0 + maj) >>> 0;
      hh = g; g = f; f = e; e = (d + temp1) >>> 0;
      d = c; c = b; b = a; a = (temp1 + temp2) >>> 0;
    }

    h[0] = (h[0] + a) >>> 0; h[1] = (h[1] + b) >>> 0; h[2] = (h[2] + c) >>> 0; h[3] = (h[3] + d) >>> 0;
    h[4] = (h[4] + e) >>> 0; h[5] = (h[5] + f) >>> 0; h[6] = (h[6] + g) >>> 0; h[7] = (h[7] + hh) >>> 0;
  }

  return Array.from(h).map((part) => part.toString(16).padStart(8, '0')).join('');
}

async function sha256Hex(value) {
  if (window.crypto && window.crypto.subtle) {
    const bytes = new TextEncoder().encode(value);
    const hash = await window.crypto.subtle.digest('SHA-256', bytes);
    return Array.from(new Uint8Array(hash)).map((byte) => byte.toString(16).padStart(2, '0')).join('');
  }
  return sha256Fallback(value);
}

function authSessionKey() {
  return AUTH_CONFIG.sessionKey || 'hantai-quote-auth-v1';
}

function isAuthenticated() {
  return !AUTH_CONFIG.enabled || sessionStorage.getItem(authSessionKey()) === 'ok';
}

function showLogin(message = '') {
  document.body.classList.add('auth-locked');
  if (els.loginError) els.loginError.textContent = message;
  if (els.loginAccount) els.loginAccount.focus();
}

function showApp() {
  document.body.classList.remove('auth-locked');
  if (!appStarted) startApp();
}

async function handleLogin(event) {
  event.preventDefault();
  const account = (els.loginAccount.value || '').trim();
  const password = els.loginPassword.value || '';
  const hash = await sha256Hex(password);
  if (account === AUTH_CONFIG.accountId && hash === AUTH_CONFIG.passwordHash) {
    sessionStorage.setItem(authSessionKey(), 'ok');
    els.loginPassword.value = '';
    showApp();
    return;
  }
  showLogin('账户或密码不正确');
  els.loginPassword.value = '';
}

function handleLogout() {
  sessionStorage.removeItem(authSessionKey());
  showLogin('');
}

function productToQuoteRow(product, qty = 1) {
  return {
    rowId: makeRowId(),
    productId: product.id,
    model: product.model || '',
    name: product.name || product.fullName || '',
    image: product.image || '',
    size: product.size || '',
    weight: product.weight || '',
    unitPrice: Number(product.unitPrice || 0),
    priceUnit: product.priceUnit || '',
    qty: Number(qty || 1),
    categoryName: product.categoryName || '',
    custom: Boolean(product.custom),
  };
}

function getCategories() {
  const categories = new Map();
  state.products.forEach((product) => {
    if (product.category) {
      categories.set(product.category, product.categoryName || product.category);
    }
  });
  return [['all', '全部'], ...Array.from(categories.entries())];
}

function scoreProduct(product, query) {
  if (!query) return 1;
  const raw = String(query).trim().toLowerCase();
  const compact = normalize(raw);
  const model = normalize(product.model);
  const name = normalize(product.name);
  const fullName = normalize(product.fullName);
  const keywords = normalize(product.keywords);

  if (!compact) return 1;
  let score = 0;
  if (model === compact) score += 120;
  if (model.startsWith(compact)) score += 90;
  if (fullName.includes(compact)) score += 70;
  if (name.includes(compact)) score += 60;
  if (keywords.includes(compact)) score += 25;

  const tokens = raw.split(/\s+/).filter(Boolean);
  if (tokens.length > 1 && tokens.every((token) => keywords.includes(normalize(token)))) {
    score += 30;
  }
  return score;
}

function getFilteredProducts() {
  const query = state.query.trim();
  return state.products
    .filter((product) => state.activeCategory === 'all' || product.category === state.activeCategory)
    .map((product) => ({ product, score: scoreProduct(product, query) }))
    .filter((item) => !query || item.score > 0)
    .sort((a, b) => b.score - a.score || a.product.id - b.product.id)
    .map((item) => item.product);
}

function renderMeta() {
  els.productCount.textContent = `${state.products.length} 款产品`;
  const meta = DATA.priceMeta || {};
  els.rateMeta.textContent = meta.usdCnyRate
    ? `USD/CNY ${meta.usdCnyRate} · ${meta.rateDate || ''}`
    : 'CNY';
}

function renderCategoryFilters() {
  els.categoryFilters.innerHTML = getCategories().map(([key, label]) => (
    `<button type="button" data-category="${escapeHtml(key)}" aria-pressed="${key === state.activeCategory}">${escapeHtml(label)}</button>`
  )).join('');
}

function renderResults() {
  const results = getFilteredProducts();
  els.resultStatus.textContent = `${results.length} 个匹配`;
  els.resultList.innerHTML = results.map((product) => {
    const detailRows = productDetailRows(product);
    return `
      <article class="result-item" role="listitem">
        <img class="result-image" src="${escapeHtml(product.image)}" alt="${escapeHtml(product.fullName)}" loading="lazy">
        <div class="result-main">
          <div class="result-title">
            <span class="result-model">${escapeHtml(product.model)}</span>
            <span class="result-name">${escapeHtml(product.name)}</span>
          </div>
          <div class="result-details">
            ${detailRows.map(([label, value]) => `
              <div class="result-detail">
                <span class="result-detail__label">${escapeHtml(label)}</span>
                <span class="result-detail__value">${escapeHtml(value)}</span>
              </div>
            `).join('')}
          </div>
          <div class="result-actions">
            <span class="category-pill">${escapeHtml(product.categoryName || '')}</span>
            <div class="result-purchase">
              <span class="result-price">${escapeHtml(productPriceLabel(product))}</span>
              <button class="add-button" type="button" data-add-id="${escapeHtml(product.id)}">加入购物车</button>
            </div>
          </div>
        </div>
      </article>
    `;
  }).join('');
}

function rowTotal(row) {
  return Number(row.unitPrice || 0) * Number(row.qty || 0);
}

function quoteTotal() {
  return state.quote.reduce((sum, row) => sum + rowTotal(row), 0);
}

function quoteItemCount() {
  return state.quote.reduce((sum, row) => sum + Number(row.qty || 0), 0);
}

function updateCartSummary() {
  const itemCount = quoteItemCount();
  const rowCount = state.quote.length;
  const total = currency(quoteTotal());
  document.body.classList.toggle('has-cart-items', rowCount > 0);
  if (els.cartFabCount) els.cartFabCount.textContent = String(itemCount);
  if (els.cartFabTotal) els.cartFabTotal.textContent = total;
  if (els.cartDrawerCount) els.cartDrawerCount.textContent = `${rowCount} 款 / ${itemCount} 件`;
  if (els.cartDrawerTotal) els.cartDrawerTotal.textContent = total;
}

function renderCartUi() {
  if (!els.cartList) return;
  updateCartSummary();

  if (!state.quote.length) {
    els.cartList.innerHTML = '<div class="cart-empty">购物车暂无产品</div>';
    return;
  }

  els.cartList.innerHTML = state.quote.map((row) => `
    <article class="cart-item" data-row-id="${escapeHtml(row.rowId)}">
      <div class="cart-item__media">
        ${row.image ? `<img src="${escapeHtml(row.image)}" alt="${escapeHtml(row.model)} ${escapeHtml(row.name)}" loading="lazy">` : '<span>自定义</span>'}
      </div>
      <div class="cart-item__body">
        <div class="cart-item__title">
          <span>${escapeHtml(row.model)}</span>
          <strong>${escapeHtml(row.name)}</strong>
        </div>
        <div class="cart-item__meta">${escapeHtml([row.size, row.weight ? `${row.weight}kg` : ''].filter(Boolean).join(' · '))}</div>
        <div class="cart-item__controls">
          <label>
            单价${row.priceUnit ? `（元/${escapeHtml(row.priceUnit)}）` : ''}
            <input class="cart-price-input" data-cart-field="unitPrice" type="number" min="0" step="0.1" value="${Number(row.unitPrice || 0)}" aria-label="${escapeHtml(row.model)} 单价">
          </label>
          <label>
            数量
            <div class="qty-stepper cart-qty-stepper">
              <button class="qty-stepper__button" type="button" data-cart-qty-delta="-1" aria-label="${escapeHtml(row.model)} 数量减 1">-</button>
              <input class="qty-input" data-cart-field="qty" type="number" min="1" step="1" value="${Number(row.qty || 1)}" aria-label="${escapeHtml(row.model)} 数量">
              <button class="qty-stepper__button" type="button" data-cart-qty-delta="1" aria-label="${escapeHtml(row.model)} 数量加 1">+</button>
            </div>
          </label>
        </div>
        <div class="cart-item__foot">
          <span class="cart-row-total">${currency(rowTotal(row))}</span>
          <button class="cart-remove" type="button" data-cart-remove-row="${escapeHtml(row.rowId)}">删除</button>
        </div>
      </div>
    </article>
  `).join('');
}

function setCartOpen(open) {
  if (!els.cartDrawer || !els.cartBackdrop || !els.cartFab) return;
  document.body.classList.toggle('cart-open', open);
  els.cartFab.setAttribute('aria-expanded', String(open));
  els.cartDrawer.hidden = !open;
  els.cartBackdrop.hidden = !open;
  els.cartDrawer.setAttribute('aria-hidden', String(!open));
  if (open) {
    renderCartUi();
    window.setTimeout(() => els.cartClose && els.cartClose.focus(), 0);
  }
}

function pulseCartFab() {
  if (!els.cartFab) return;
  els.cartFab.classList.remove('cart-fab--pulse');
  void els.cartFab.offsetWidth;
  els.cartFab.classList.add('cart-fab--pulse');
}

function renderQuote() {
  if (!state.quote.length) {
    els.quoteBody.innerHTML = '<tr class="empty-row"><td colspan="10">暂无产品</td></tr>';
    els.grandTotal.textContent = currency(0);
    renderCartUi();
    saveState();
    return;
  }

  els.quoteBody.innerHTML = state.quote.map((row, index) => `
    <tr data-row-id="${escapeHtml(row.rowId)}">
      <td class="center-cell">${index + 1}</td>
      <td class="center-cell">${escapeHtml(row.model)}</td>
      <td class="text-cell">${escapeHtml(row.name)}</td>
      <td class="quote-image-cell">${row.image ? `<img class="quote-image" src="${escapeHtml(row.image)}" alt="${escapeHtml(row.model)} ${escapeHtml(row.name)}" loading="lazy">` : ''}</td>
      <td class="text-cell">${escapeHtml(row.size)}</td>
      <td class="center-cell">${escapeHtml(row.weight)}</td>
      <td>
        <div class="price-editor">
          <input class="price-input" data-field="unitPrice" type="number" min="0" step="0.1" value="${Number(row.unitPrice || 0)}" aria-label="${escapeHtml(row.model)} 单价">
          ${row.priceUnit ? `<span class="price-unit">元/${escapeHtml(row.priceUnit)}</span>` : ''}
        </div>
      </td>
      <td>
        <div class="qty-stepper" aria-label="${escapeHtml(row.model)} 数量调整">
          <button class="qty-stepper__button" type="button" data-qty-delta="-1" aria-label="${escapeHtml(row.model)} 数量减 1">-</button>
          <input class="qty-input" data-field="qty" type="number" min="1" step="1" value="${Number(row.qty || 1)}" aria-label="${escapeHtml(row.model)} 数量">
          <button class="qty-stepper__button" type="button" data-qty-delta="1" aria-label="${escapeHtml(row.model)} 数量加 1">+</button>
        </div>
      </td>
      <td class="number-cell row-total">${currency(rowTotal(row))}</td>
      <td class="center-cell no-export"><button class="remove-row" type="button" data-remove-row="${escapeHtml(row.rowId)}" aria-label="删除 ${escapeHtml(row.model)}">×</button></td>
    </tr>
  `).join('');

  els.grandTotal.textContent = currency(quoteTotal());
  renderCartUi();
  saveState();
}

function addProductById(id) {
  const product = state.products.find((item) => String(item.id) === String(id));
  if (!product) return;
  const existing = state.quote.find((row) => !row.custom && String(row.productId) === String(product.id));
  if (existing) {
    existing.qty += 1;
  } else {
    state.quote.push(productToQuoteRow(product));
  }
  renderQuote();
  pulseCartFab();
}

function syncQuoteTotals() {
  document.querySelectorAll('tr[data-row-id]').forEach((tr) => {
    const row = state.quote.find((item) => item.rowId === tr.dataset.rowId);
    const totalCell = tr.querySelector('.row-total');
    if (row && totalCell) totalCell.textContent = currency(rowTotal(row));
  });
  document.querySelectorAll('.cart-item[data-row-id]').forEach((item) => {
    const row = state.quote.find((quoteRow) => quoteRow.rowId === item.dataset.rowId);
    const totalCell = item.querySelector('.cart-row-total');
    if (row && totalCell) totalCell.textContent = currency(rowTotal(row));
  });
  els.grandTotal.textContent = currency(quoteTotal());
  updateCartSummary();
  saveState();
}

function setRowQuantity(rowId, nextQty) {
  const row = state.quote.find((item) => item.rowId === rowId);
  if (!row) return;
  row.qty = Math.max(1, Number(nextQty || 1));
  const tr = Array.from(document.querySelectorAll('tr[data-row-id]')).find((item) => item.dataset.rowId === rowId);
  const input = tr && tr.querySelector('input[data-field="qty"]');
  if (input) input.value = row.qty;
  const cartItem = Array.from(document.querySelectorAll('.cart-item[data-row-id]')).find((item) => item.dataset.rowId === rowId);
  const cartInput = cartItem && cartItem.querySelector('input[data-cart-field="qty"]');
  if (cartInput) cartInput.value = row.qty;
  syncQuoteTotals();
}

function saveState() {
  const payload = {
    quote: state.quote,
    projectName: els.projectName.value,
    quoteDate: els.quoteDate.value,
  };
  localStorage.setItem(STORAGE_KEY, JSON.stringify(payload));
}

function loadState() {
  els.quoteDate.value = todayIso();
  try {
    const saved = JSON.parse(localStorage.getItem(STORAGE_KEY) || '{}');
    if (saved.projectName) els.projectName.value = saved.projectName;
    if (saved.quoteDate) els.quoteDate.value = saved.quoteDate;
    if (Array.isArray(saved.quote)) state.quote = saved.quote;
  } catch {
    state.quote = [];
  }
}

function clearQuote() {
  if (!state.quote.length) return;
  state.quote = [];
  renderQuote();
}

function downloadFile(filename, content, type) {
  const blob = new Blob([content], { type });
  const url = URL.createObjectURL(blob);
  const link = document.createElement('a');
  link.href = url;
  link.download = filename;
  document.body.append(link);
  link.click();
  link.remove();
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}

function cleanFilename(value) {
  return String(value || '报价单')
    .replace(/[\\/:*?"<>|]/g, '')
    .trim()
    .slice(0, 42) || '报价单';
}

function getExportImageUrl(imageUrl) {
  if (!imageUrl) return '';
  try {
    const url = new URL(imageUrl);
    url.search = `imageMogr2/thumbnail/${EXPORT_IMAGE_FETCH_WIDTH}x${EXPORT_IMAGE_FETCH_HEIGHT}r/format/png&v=4`;
    return url.toString();
  } catch {
    return imageUrl;
  }
}

function getBlobImageSize(blob) {
  if (window.createImageBitmap) {
    return window.createImageBitmap(blob).then((bitmap) => {
      const size = { width: bitmap.width, height: bitmap.height };
      if (bitmap.close) bitmap.close();
      return size;
    });
  }

  return new Promise((resolve, reject) => {
    const url = URL.createObjectURL(blob);
    const image = new Image();
    image.onload = () => {
      URL.revokeObjectURL(url);
      resolve({ width: image.naturalWidth || image.width, height: image.naturalHeight || image.height });
    };
    image.onerror = () => {
      URL.revokeObjectURL(url);
      reject(new Error('图片尺寸读取失败'));
    };
    image.src = url;
  });
}

function loadBlobImage(blob) {
  if (window.createImageBitmap) {
    return window.createImageBitmap(blob);
  }

  return new Promise((resolve, reject) => {
    const url = URL.createObjectURL(blob);
    const image = new Image();
    image.onload = () => {
      URL.revokeObjectURL(url);
      resolve(image);
    };
    image.onerror = () => {
      URL.revokeObjectURL(url);
      reject(new Error('图片加载失败'));
    };
    image.src = url;
  });
}

function canvasToPngBlob(canvas) {
  return new Promise((resolve, reject) => {
    canvas.toBlob((blob) => {
      if (blob) resolve(blob);
      else reject(new Error('图片处理失败'));
    }, 'image/png');
  });
}

async function prepareExportImageBlob(blob) {
  const image = await loadBlobImage(blob);
  const width = image.naturalWidth || image.width;
  const height = image.naturalHeight || image.height;

  try {
    const canvas = document.createElement('canvas');
    const context = canvas.getContext && canvas.getContext('2d', { willReadFrequently: true });
    if (!context || !width || !height) throw new Error('canvas unsupported');

    canvas.width = width;
    canvas.height = height;
    context.drawImage(image, 0, 0);
    if (image.close) image.close();

    const pixels = context.getImageData(0, 0, width, height).data;
    let left = width;
    let top = height;
    let right = -1;
    let bottom = -1;
    for (let y = 0; y < height; y += 1) {
      for (let x = 0; x < width; x += 1) {
        if (pixels[(y * width + x) * 4 + 3] > 8) {
          if (x < left) left = x;
          if (x > right) right = x;
          if (y < top) top = y;
          if (y > bottom) bottom = y;
        }
      }
    }

    if (right < left || bottom < top) return { blob, width, height };

    const padding = Math.max(10, Math.round(Math.min(width, height) * 0.025));
    const cropLeft = Math.max(0, left - padding);
    const cropTop = Math.max(0, top - padding);
    const cropRight = Math.min(width, right + 1 + padding);
    const cropBottom = Math.min(height, bottom + 1 + padding);
    const cropWidth = cropRight - cropLeft;
    const cropHeight = cropBottom - cropTop;

    if (cropWidth >= width * 0.98 && cropHeight >= height * 0.98) {
      return { blob, width, height };
    }

    const cropCanvas = document.createElement('canvas');
    cropCanvas.width = cropWidth;
    cropCanvas.height = cropHeight;
    const cropContext = cropCanvas.getContext('2d');
    if (!cropContext) throw new Error('canvas unsupported');
    cropContext.drawImage(canvas, cropLeft, cropTop, cropWidth, cropHeight, 0, 0, cropWidth, cropHeight);
    const croppedBlob = await canvasToPngBlob(cropCanvas);
    return { blob: croppedBlob, width: cropWidth, height: cropHeight };
  } catch {
    if (image.close) image.close();
    return { blob, width, height };
  }
}

function getRemoteImageSize(imageUrl) {
  return new Promise((resolve, reject) => {
    const image = new Image();
    const timer = setTimeout(() => reject(new Error('图片加载超时')), 12000);
    image.onload = () => {
      clearTimeout(timer);
      resolve({ width: image.naturalWidth || image.width, height: image.naturalHeight || image.height });
    };
    image.onerror = () => {
      clearTimeout(timer);
      reject(new Error('图片加载失败'));
    };
    image.src = imageUrl;
  });
}

function fitImageInCell(width, height) {
  const safeWidth = Number(width) > 0 ? Number(width) : EXPORT_IMAGE_WIDTH;
  const safeHeight = Number(height) > 0 ? Number(height) : EXPORT_IMAGE_HEIGHT;
  const scale = Math.min(EXPORT_IMAGE_WIDTH / safeWidth, EXPORT_IMAGE_HEIGHT / safeHeight);
  const displayWidth = Math.round(safeWidth * scale);
  const displayHeight = Math.round(safeHeight * scale);
  return {
    width: displayWidth,
    height: displayHeight,
    offsetX: Math.max(0, Math.round((XLSX_IMAGE_CELL_WIDTH - displayWidth) / 2)),
    offsetY: Math.max(0, Math.round((XLSX_IMAGE_CELL_HEIGHT - displayHeight) / 2)),
  };
}

function blobToDataUrl(blob) {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => resolve(reader.result);
    reader.onerror = reject;
    reader.readAsDataURL(blob);
  });
}

async function buildExportImages() {
  const imageRows = state.quote.filter((row) => row.image);
  const entries = await Promise.all(imageRows.map(async (row) => {
    const exportUrl = getExportImageUrl(row.image);
    try {
      const response = await fetch(exportUrl, { mode: 'cors' });
      if (!response.ok) throw new Error(`image ${response.status}`);
      const dataUrl = await blobToDataUrl(await response.blob());
      const match = String(dataUrl).match(/^data:([^;]+);base64,(.+)$/);
      if (!match) throw new Error('invalid image data');
      const location = `product-image-${row.rowId}.png`;
      return {
        rowId: row.rowId,
        src: location,
        mimePart: {
          location,
          contentType: match[1],
          base64: match[2],
        },
      };
    } catch {
      return { rowId: row.rowId, src: exportUrl, mimePart: null };
    }
  }));
  return {
    imageMap: new Map(entries.map((entry) => [entry.rowId, entry.src])),
    mimeParts: entries.map((entry) => entry.mimePart).filter(Boolean),
  };
}

function buildExportTable(imageMap = new Map()) {
  const rows = state.quote.map((row, index) => `
    <tr class="data-row">
      <td class="index-cell">${index + 1}</td>
      <td>${escapeHtml(row.model)}</td>
      <td>${escapeHtml(row.name)}</td>
      <td class="picture-cell">${row.image ? `<img class="product-photo" src="${escapeHtml(imageMap.get(row.rowId) || getExportImageUrl(row.image))}" style="max-width:${EXPORT_IMAGE_WIDTH}px;max-height:${EXPORT_IMAGE_HEIGHT}px;width:auto;height:auto;object-fit:contain;">` : ''}</td>
      <td>${escapeHtml(row.size)}</td>
      <td>${escapeHtml(row.weight)}</td>
      <td>${Number(row.unitPrice || 0)}${row.priceUnit ? `/${escapeHtml(row.priceUnit)}` : ''}</td>
      <td>${Number(row.qty || 0)}</td>
      <td>${rowTotal(row)}</td>
    </tr>
  `).join('');

  return `
    <table>
      <colgroup>
        <col style="width:42px">
        <col style="width:74px">
        <col style="width:150px">
        <col style="width:116px">
        <col style="width:190px">
        <col style="width:88px">
        <col style="width:72px">
        <col style="width:64px">
        <col style="width:86px">
      </colgroup>
      <tr><td colspan="9" class="title">悍泰健身器材</td></tr>
      <tr><td colspan="9" class="subtitle">产品信息</td></tr>
      <tr>
        <th>序号</th><th>型号</th><th>器械名称</th><th>产品图片</th><th>规格（MM)</th><th>重量（KG)</th><th>单价</th><th>数量</th><th>合计</th>
      </tr>
      ${rows}
      <tr><td colspan="6" class="note">此价格不含税运</td><td colspan="2" class="total-label">总计</td><td>${quoteTotal()}</td></tr>
      <tr><td colspan="9" class="note-left">可定制颜色</td></tr>
    </table>
  `;
}

function buildMhtmlDocument(html, mimeParts) {
  if (!mimeParts.length) return `\ufeff${html}`;

  const boundary = '----=_HantaiQuoteExport';
  const htmlPart = [
    `--${boundary}`,
    'Content-Type: text/html; charset="utf-8"',
    'Content-Location: quote.html',
    '',
    html,
  ].join('\r\n');

  const imageParts = mimeParts.map((part) => [
    `--${boundary}`,
    `Content-Type: ${part.contentType}`,
    'Content-Transfer-Encoding: base64',
    `Content-Location: ${part.location}`,
    '',
    part.base64,
  ].join('\r\n'));

  return [
    'MIME-Version: 1.0',
    `Content-Type: multipart/related; boundary="${boundary}"; type="text/html"`,
    'X-MimeOLE: Produced By Hantai Quote Export',
    '',
    htmlPart,
    ...imageParts,
    `--${boundary}--`,
    '',
  ].join('\r\n');
}

function escapeXml(value) {
  return String(value ?? '')
    .replaceAll('&', '&amp;')
    .replaceAll('<', '&lt;')
    .replaceAll('>', '&gt;')
    .replaceAll('"', '&quot;')
    .replaceAll("'", '&apos;');
}

function columnName(index) {
  let n = index + 1;
  let name = '';
  while (n > 0) {
    const rem = (n - 1) % 26;
    name = String.fromCharCode(65 + rem) + name;
    n = Math.floor((n - 1) / 26);
  }
  return name;
}

function cellRef(colIndex, rowIndex) {
  return `${columnName(colIndex)}${rowIndex}`;
}

function xmlInlineCell(colIndex, rowIndex, value, style = 0) {
  return `<c r="${cellRef(colIndex, rowIndex)}" s="${style}" t="inlineStr"><is><t>${escapeXml(value)}</t></is></c>`;
}

function xmlNumberCell(colIndex, rowIndex, value, style = 0) {
  const numericValue = Number(value || 0);
  return `<c r="${cellRef(colIndex, rowIndex)}" s="${style}"><v>${Number.isFinite(numericValue) ? numericValue : 0}</v></c>`;
}

function xmlBlankCell(colIndex, rowIndex, style = 0) {
  return `<c r="${cellRef(colIndex, rowIndex)}" s="${style}"/>`;
}

function isNumericText(value) {
  return /^-?\d+(\.\d+)?$/.test(String(value || '').trim());
}

function xmlMaybeNumberCell(colIndex, rowIndex, value, style = 0) {
  return isNumericText(value)
    ? xmlNumberCell(colIndex, rowIndex, Number(value), style)
    : xmlInlineCell(colIndex, rowIndex, value, style);
}

async function buildXlsxImages() {
  const rowsWithImages = state.quote
    .map((row, index) => ({ row, index }))
    .filter((item) => item.row.image);

  const images = await Promise.all(rowsWithImages.map(async ({ row, index }, imageIndex) => {
    const exportUrl = getExportImageUrl(row.image);
    const baseImage = {
      rowId: row.rowId,
      rowIndex: 3 + index,
      name: `image${imageIndex + 1}.png`,
      relationshipId: `rId${imageIndex + 1}`,
    };

    try {
      const response = await fetch(exportUrl, { mode: 'cors' });
      if (!response.ok) throw new Error(`图片读取失败：${row.model || row.name}`);
      const blob = await response.blob();
      const preparedImage = await prepareExportImageBlob(blob);
      const fit = fitImageInCell(preparedImage.width, preparedImage.height);
      return {
        ...baseImage,
        bytes: new Uint8Array(await preparedImage.blob.arrayBuffer()),
        width: fit.width,
        height: fit.height,
        offsetX: fit.offsetX,
        offsetY: fit.offsetY,
      };
    } catch {
      try {
        const size = await getRemoteImageSize(exportUrl);
        const fit = fitImageInCell(size.width, size.height);
        return {
          ...baseImage,
          externalUrl: exportUrl,
          width: fit.width,
          height: fit.height,
          offsetX: fit.offsetX,
          offsetY: fit.offsetY,
        };
      } catch {
        const fit = fitImageInCell(EXPORT_IMAGE_WIDTH, EXPORT_IMAGE_HEIGHT);
        return {
          ...baseImage,
          externalUrl: exportUrl,
          width: fit.width,
          height: fit.height,
          offsetX: fit.offsetX,
          offsetY: fit.offsetY,
        };
      }
    }
  }));

  return images.filter(Boolean);
}

function buildXlsxSheetXml(images) {
  const lastDataRow = 3 + state.quote.length;
  const totalRow = lastDataRow + 1;
  const noteRow = totalRow + 1;
  const imageRowIds = new Set(images.map((image) => image.rowId));

  const header = ['序号', '型号', '器械名称', '产品图片', '规格（MM)', '重量（KG)', '单价', '数量', '合计'];
  const rows = [
    `<row r="1" ht="28" customHeight="1">${xmlInlineCell(0, 1, '悍泰健身器材', 1)}</row>`,
    `<row r="2" ht="26" customHeight="1">${xmlInlineCell(0, 2, '产品信息', 2)}</row>`,
    `<row r="3" ht="24" customHeight="1">${header.map((label, col) => xmlInlineCell(col, 3, label, 3)).join('')}</row>`,
  ];

  state.quote.forEach((row, index) => {
    const rowIndex = 4 + index;
    const cells = [
      xmlNumberCell(0, rowIndex, index + 1, 4),
      xmlInlineCell(1, rowIndex, row.model, 4),
      xmlInlineCell(2, rowIndex, row.name, 4),
      imageRowIds.has(row.rowId) ? xmlBlankCell(3, rowIndex, 4) : xmlInlineCell(3, rowIndex, '', 4),
      xmlInlineCell(4, rowIndex, row.size, 4),
      xmlMaybeNumberCell(5, rowIndex, row.weight, 4),
      row.priceUnit
        ? xmlInlineCell(6, rowIndex, `${Number(row.unitPrice || 0)}/${row.priceUnit}`, 5)
        : xmlNumberCell(6, rowIndex, row.unitPrice, 5),
      xmlNumberCell(7, rowIndex, row.qty, 4),
      xmlNumberCell(8, rowIndex, rowTotal(row), 5),
    ];
    rows.push(`<row r="${rowIndex}" ht="${XLSX_IMAGE_ROW_HEIGHT}" customHeight="1">${cells.join('')}</row>`);
  });

  rows.push(`<row r="${totalRow}" ht="24" customHeight="1">${xmlInlineCell(0, totalRow, '此价格不含税运', 6)}${xmlInlineCell(6, totalRow, '总计', 7)}${xmlNumberCell(8, totalRow, quoteTotal(), 5)}</row>`);
  rows.push(`<row r="${noteRow}" ht="24" customHeight="1">${xmlInlineCell(0, noteRow, '可定制颜色', 8)}</row>`);

  const mergeRefs = [
    'A1:I1',
    'A2:I2',
    `A${totalRow}:F${totalRow}`,
    `G${totalRow}:H${totalRow}`,
    `A${noteRow}:I${noteRow}`,
  ];

  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <dimension ref="A1:I${noteRow}"/>
  <sheetViews><sheetView workbookViewId="0"/></sheetViews>
  <sheetFormatPr defaultRowHeight="20"/>
  <cols>
    <col min="1" max="1" width="6" customWidth="1"/>
    <col min="2" max="2" width="11" customWidth="1"/>
    <col min="3" max="3" width="22" customWidth="1"/>
    <col min="4" max="4" width="${XLSX_IMAGE_COLUMN_WIDTH}" customWidth="1"/>
    <col min="5" max="5" width="30" customWidth="1"/>
    <col min="6" max="6" width="13" customWidth="1"/>
    <col min="7" max="7" width="11" customWidth="1"/>
    <col min="8" max="8" width="10" customWidth="1"/>
    <col min="9" max="9" width="12" customWidth="1"/>
  </cols>
  <sheetData>${rows.join('')}</sheetData>
  <mergeCells count="${mergeRefs.length}">${mergeRefs.map((ref) => `<mergeCell ref="${ref}"/>`).join('')}</mergeCells>
  ${images.length ? '<drawing r:id="rId1"/>' : ''}
</worksheet>`;
}

function buildXlsxStylesXml() {
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <fonts count="3">
    <font><sz val="11"/><name val="Microsoft YaHei"/></font>
    <font><b/><sz val="16"/><name val="Microsoft YaHei"/></font>
    <font><b/><sz val="12"/><name val="Microsoft YaHei"/></font>
  </fonts>
  <fills count="3">
    <fill><patternFill patternType="none"/></fill>
    <fill><patternFill patternType="gray125"/></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFF4EFE4"/><bgColor indexed="64"/></patternFill></fill>
  </fills>
  <borders count="2">
    <border><left/><right/><top/><bottom/><diagonal/></border>
    <border>
      <left style="thin"><color rgb="FF666666"/></left>
      <right style="thin"><color rgb="FF666666"/></right>
      <top style="thin"><color rgb="FF666666"/></top>
      <bottom style="thin"><color rgb="FF666666"/></bottom>
      <diagonal/>
    </border>
  </borders>
  <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
  <cellXfs count="9">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>
    <xf numFmtId="0" fontId="1" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="0" fontId="2" fillId="0" borderId="1" xfId="0" applyFont="1" applyBorder="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="0" fontId="2" fillId="0" borderId="1" xfId="0" applyFont="1" applyBorder="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>
    <xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>
    <xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="0" fontId="2" fillId="0" borderId="1" xfId="0" applyFont="1" applyBorder="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="0" fontId="2" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="0" fontId="2" fillId="0" borderId="1" xfId="0" applyFont="1" applyBorder="1"><alignment horizontal="left" vertical="center"/></xf>
  </cellXfs>
  <cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>
  <dxfs count="0"/>
  <tableStyles count="0" defaultTableStyle="TableStyleMedium2" defaultPivotStyle="PivotStyleLight16"/>
</styleSheet>`;
}

function buildXlsxDrawingXml(images) {
  const emuPerPixel = 9525;

  const anchors = images.map((image, index) => {
    const cx = Math.round(image.width * emuPerPixel);
    const cy = Math.round(image.height * emuPerPixel);
    const colOff = Math.round(image.offsetX * emuPerPixel);
    const rowOff = Math.round(image.offsetY * emuPerPixel);
    return `
  <xdr:oneCellAnchor>
    <xdr:from><xdr:col>3</xdr:col><xdr:colOff>${colOff}</xdr:colOff><xdr:row>${image.rowIndex}</xdr:row><xdr:rowOff>${rowOff}</xdr:rowOff></xdr:from>
    <xdr:ext cx="${cx}" cy="${cy}"/>
    <xdr:pic>
      <xdr:nvPicPr><xdr:cNvPr id="${index + 1}" name="产品图片 ${index + 1}"/><xdr:cNvPicPr><a:picLocks noChangeAspect="1"/></xdr:cNvPicPr></xdr:nvPicPr>
      <xdr:blipFill><a:blip ${image.bytes ? 'r:embed' : 'r:link'}="${image.relationshipId}"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill>
      <xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr>
    </xdr:pic>
    <xdr:clientData/>
  </xdr:oneCellAnchor>`;
  }).join('');

  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">${anchors}
</xdr:wsDr>`;
}

function buildXlsxZipFiles(images) {
  const files = [
    {
      name: '[Content_Types].xml',
      content: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Default Extension="png" ContentType="image/png"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
  ${images.length ? '<Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>' : ''}
</Types>`,
    },
    {
      name: '_rels/.rels',
      content: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>`,
    },
    {
      name: 'xl/workbook.xml',
      content: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets><sheet name="报价单" sheetId="1" r:id="rId1"/></sheets>
</workbook>`,
    },
    {
      name: 'xl/_rels/workbook.xml.rels',
      content: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>`,
    },
    { name: 'xl/styles.xml', content: buildXlsxStylesXml() },
    { name: 'xl/worksheets/sheet1.xml', content: buildXlsxSheetXml(images) },
  ];

  if (images.length) {
    files.push({
      name: 'xl/worksheets/_rels/sheet1.xml.rels',
      content: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/>
</Relationships>`,
    });
    files.push({
      name: 'xl/drawings/drawing1.xml',
      content: buildXlsxDrawingXml(images),
    });
    files.push({
      name: 'xl/drawings/_rels/drawing1.xml.rels',
      content: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  ${images.map((image) => image.bytes
    ? `<Relationship Id="${image.relationshipId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/${image.name}"/>`
    : `<Relationship Id="${image.relationshipId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="${escapeXml(image.externalUrl)}" TargetMode="External"/>`).join('')}
</Relationships>`,
    });
    images.forEach((image) => {
      if (image.bytes) files.push({ name: `xl/media/${image.name}`, content: image.bytes });
    });
  }

  return files;
}

function makeCrc32Table() {
  const table = new Uint32Array(256);
  for (let i = 0; i < 256; i += 1) {
    let c = i;
    for (let k = 0; k < 8; k += 1) {
      c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
    }
    table[i] = c >>> 0;
  }
  return table;
}

const CRC32_TABLE = makeCrc32Table();

function crc32(bytes) {
  let crc = 0xffffffff;
  for (let i = 0; i < bytes.length; i += 1) {
    crc = CRC32_TABLE[(crc ^ bytes[i]) & 0xff] ^ (crc >>> 8);
  }
  return (crc ^ 0xffffffff) >>> 0;
}

function uint16(value) {
  return [value & 0xff, (value >>> 8) & 0xff];
}

function uint32(value) {
  return [value & 0xff, (value >>> 8) & 0xff, (value >>> 16) & 0xff, (value >>> 24) & 0xff];
}

function bytesFromContent(content) {
  if (content instanceof Uint8Array) return content;
  return new TextEncoder().encode(String(content));
}

function concatBytes(parts) {
  const total = parts.reduce((sum, part) => sum + part.length, 0);
  const out = new Uint8Array(total);
  let offset = 0;
  parts.forEach((part) => {
    out.set(part, offset);
    offset += part.length;
  });
  return out;
}

function buildZip(files) {
  const localParts = [];
  const centralParts = [];
  let offset = 0;
  const now = new Date();
  const dosTime = (now.getHours() << 11) | (now.getMinutes() << 5) | Math.floor(now.getSeconds() / 2);
  const dosDate = ((now.getFullYear() - 1980) << 9) | ((now.getMonth() + 1) << 5) | now.getDate();

  files.forEach((file) => {
    const nameBytes = new TextEncoder().encode(file.name);
    const data = bytesFromContent(file.content);
    const crc = crc32(data);
    const localHeader = new Uint8Array([
      ...uint32(0x04034b50),
      ...uint16(20),
      ...uint16(0),
      ...uint16(0),
      ...uint16(dosTime),
      ...uint16(dosDate),
      ...uint32(crc),
      ...uint32(data.length),
      ...uint32(data.length),
      ...uint16(nameBytes.length),
      ...uint16(0),
    ]);
    localParts.push(localHeader, nameBytes, data);

    const centralHeader = new Uint8Array([
      ...uint32(0x02014b50),
      ...uint16(20),
      ...uint16(20),
      ...uint16(0),
      ...uint16(0),
      ...uint16(dosTime),
      ...uint16(dosDate),
      ...uint32(crc),
      ...uint32(data.length),
      ...uint32(data.length),
      ...uint16(nameBytes.length),
      ...uint16(0),
      ...uint16(0),
      ...uint16(0),
      ...uint16(0),
      ...uint32(0),
      ...uint32(offset),
    ]);
    centralParts.push(centralHeader, nameBytes);
    offset += localHeader.length + nameBytes.length + data.length;
  });

  const centralStart = offset;
  const centralDirectory = concatBytes(centralParts);
  const endRecord = new Uint8Array([
    ...uint32(0x06054b50),
    ...uint16(0),
    ...uint16(0),
    ...uint16(files.length),
    ...uint16(files.length),
    ...uint32(centralDirectory.length),
    ...uint32(centralStart),
    ...uint16(0),
  ]);

  return concatBytes([...localParts, centralDirectory, endRecord]);
}

async function buildXlsxWorkbook() {
  const images = await buildXlsxImages();
  return buildZip(buildXlsxZipFiles(images));
}

async function exportExcel() {
  const oldText = els.exportExcel.textContent;
  els.exportExcel.disabled = true;
  els.exportExcel.textContent = '导出中';

  try {
    const filename = `${cleanFilename(els.projectName.value)}-${els.quoteDate.value || todayIso()}.xlsx`;
    const workbookBytes = await buildXlsxWorkbook();
    downloadFile(filename, workbookBytes, 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
  } finally {
    els.exportExcel.disabled = false;
    els.exportExcel.textContent = oldText;
  }
}

function openCustomDialog() {
  els.customModel.value = '';
  els.customName.value = '';
  els.customSize.value = '';
  els.customWeight.value = '';
  els.customPrice.value = '';
  els.customQty.value = '1';
  els.customDialog.showModal();
  els.customModel.focus();
}

function addCustomProduct() {
  const name = els.customName.value.trim();
  const model = els.customModel.value.trim();
  if (!name && !model) {
    els.customName.focus();
    return;
  }

  state.quote.push(productToQuoteRow({
    id: `custom-${Date.now()}`,
    model,
    name: name || model,
    image: '',
    size: els.customSize.value.trim(),
    weight: els.customWeight.value.trim(),
    unitPrice: Number(els.customPrice.value || 0),
    categoryName: '自定义',
    custom: true,
  }, Number(els.customQty.value || 1)));
  els.customDialog.close();
  renderQuote();
}

function bindEvents() {
  els.search.addEventListener('input', () => {
    state.query = els.search.value;
    renderResults();
  });

  els.clearSearch.addEventListener('click', () => {
    els.search.value = '';
    state.query = '';
    renderResults();
    els.search.focus();
  });

  els.categoryFilters.addEventListener('click', (event) => {
    const button = event.target.closest('button[data-category]');
    if (!button) return;
    state.activeCategory = button.dataset.category;
    renderCategoryFilters();
    renderResults();
  });

  els.resultList.addEventListener('click', (event) => {
    const button = event.target.closest('button[data-add-id]');
    if (!button) return;
    addProductById(button.dataset.addId);
  });

  els.resultList.addEventListener('dblclick', (event) => {
    const item = event.target.closest('.result-item');
    if (!item) return;
    const button = item.querySelector('button[data-add-id]');
    if (button) addProductById(button.dataset.addId);
  });

  els.quoteBody.addEventListener('input', (event) => {
    const input = event.target.closest('input[data-field]');
    if (!input) return;
    const tr = input.closest('tr[data-row-id]');
    const row = state.quote.find((item) => item.rowId === tr.dataset.rowId);
    if (!row) return;
    const value = Number(input.value || 0);
    row[input.dataset.field] = input.dataset.field === 'qty' ? Math.max(1, value) : Math.max(0, value);
    syncQuoteTotals();
  });

  els.quoteBody.addEventListener('change', (event) => {
    const input = event.target.closest('input[data-field]');
    if (!input) return;
    const tr = input.closest('tr[data-row-id]');
    const row = state.quote.find((item) => item.rowId === tr.dataset.rowId);
    if (!row) return;
    input.value = Number(row[input.dataset.field] || (input.dataset.field === 'qty' ? 1 : 0));
  });

  els.quoteBody.addEventListener('click', (event) => {
    const qtyButton = event.target.closest('button[data-qty-delta]');
    if (qtyButton) {
      const tr = qtyButton.closest('tr[data-row-id]');
      const row = state.quote.find((item) => item.rowId === tr.dataset.rowId);
      if (!row) return;
      setRowQuantity(row.rowId, Number(row.qty || 1) + Number(qtyButton.dataset.qtyDelta || 0));
      return;
    }

    const button = event.target.closest('button[data-remove-row]');
    if (!button) return;
    state.quote = state.quote.filter((row) => row.rowId !== button.dataset.removeRow);
    renderQuote();
  });

  if (els.cartFab) {
    els.cartFab.addEventListener('click', () => setCartOpen(true));
  }

  if (els.cartClose) {
    els.cartClose.addEventListener('click', () => setCartOpen(false));
  }

  if (els.cartBackdrop) {
    els.cartBackdrop.addEventListener('click', () => setCartOpen(false));
  }

  if (els.cartList) {
    els.cartList.addEventListener('input', (event) => {
      const input = event.target.closest('input[data-cart-field]');
      if (!input) return;
      const item = input.closest('.cart-item[data-row-id]');
      const row = state.quote.find((quoteRow) => quoteRow.rowId === item.dataset.rowId);
      if (!row) return;
      const value = Number(input.value || 0);
      row[input.dataset.cartField] = input.dataset.cartField === 'qty' ? Math.max(1, value) : Math.max(0, value);
      const tr = Array.from(document.querySelectorAll('tr[data-row-id]')).find((tableRow) => tableRow.dataset.rowId === row.rowId);
      const tableInput = tr && tr.querySelector(`input[data-field="${input.dataset.cartField}"]`);
      if (tableInput) tableInput.value = row[input.dataset.cartField];
      syncQuoteTotals();
    });

    els.cartList.addEventListener('change', (event) => {
      const input = event.target.closest('input[data-cart-field]');
      if (!input) return;
      const item = input.closest('.cart-item[data-row-id]');
      const row = state.quote.find((quoteRow) => quoteRow.rowId === item.dataset.rowId);
      if (!row) return;
      input.value = Number(row[input.dataset.cartField] || (input.dataset.cartField === 'qty' ? 1 : 0));
    });

    els.cartList.addEventListener('click', (event) => {
      const qtyButton = event.target.closest('button[data-cart-qty-delta]');
      if (qtyButton) {
        const item = qtyButton.closest('.cart-item[data-row-id]');
        const row = state.quote.find((quoteRow) => quoteRow.rowId === item.dataset.rowId);
        if (!row) return;
        setRowQuantity(row.rowId, Number(row.qty || 1) + Number(qtyButton.dataset.cartQtyDelta || 0));
        return;
      }

      const removeButton = event.target.closest('button[data-cart-remove-row]');
      if (!removeButton) return;
      state.quote = state.quote.filter((row) => row.rowId !== removeButton.dataset.cartRemoveRow);
      renderQuote();
    });
  }

  document.addEventListener('keydown', (event) => {
    if (event.key === 'Escape' && document.body.classList.contains('cart-open')) {
      setCartOpen(false);
    }
  });

  document.querySelectorAll('[data-cart-action]').forEach((button) => {
    button.addEventListener('click', () => {
      const action = button.dataset.cartAction;
      if (action === 'custom') openCustomDialog();
      if (action === 'print') window.print();
      if (action === 'export') exportExcel();
      if (action === 'clear') clearQuote();
    });
  });

  [els.projectName, els.quoteDate].forEach((input) => input.addEventListener('input', saveState));
  els.clearQuote.addEventListener('click', clearQuote);
  els.printQuote.addEventListener('click', () => window.print());
  els.exportExcel.addEventListener('click', exportExcel);
  els.addCustom.addEventListener('click', openCustomDialog);
  els.cancelCustom.addEventListener('click', () => els.customDialog.close());

  els.customDialog.addEventListener('submit', (event) => {
    event.preventDefault();
    addCustomProduct();
  });
}

function bindAuthEvents() {
  if (els.loginForm) els.loginForm.addEventListener('submit', handleLogin);
  if (els.logoutButton) els.logoutButton.addEventListener('click', handleLogout);
}

function startApp() {
  appStarted = true;
  loadState();
  renderMeta();
  renderCategoryFilters();
  renderResults();
  renderQuote();
  bindEvents();
  window.HantaiQuoteApp = {
    getQuote: () => state.quote.map((row) => ({ ...row })),
    getExportHtml: buildExportTable,
  };
}

function init() {
  bindAuthEvents();
  if (isAuthenticated()) {
    showApp();
  } else {
    showLogin('');
  }
}

init();
