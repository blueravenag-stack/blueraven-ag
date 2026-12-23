// ── CONFIG ──────────────────────────────────────────────────────────────────
// After converting your .xlsx to a Google Sheet, paste the Sheet ID here.
// The ID is in the URL: docs.google.com/spreadsheets/d/SHEET_ID/edit
const SHEET_ID = '1txSQJVw7nA42BtS8ilDyrM4H0nYtGWvP3mb4tcZJ034';

// Sheet tab names (must match exactly)
const TABS = {
  orders:       'Orders',
  customers:    'Customers',
  pilots:       'Pilots',
  products:     'Products',
  templates:    'MixTemplates',
  templateProds:'MixTemplateProducts',
  orderProds:   'OrderProducts',
};

// Google Apps Script Web App URL (set up in Step 2 of setup guide)
const GAS_URL = 'https://script.google.com/macros/s/AKfycby-9LUgvhXKSi0Cj-8NRextt-pGjYvodK7YOQHCE35xmrmEKBLEE5FG8QXQOiICCkfUEA/exec';

// ── STATE ───────────────────────────────────────────────────────────────────
let DB = {
  orders: [], customers: [], pilots: [],
  products: [], templates: [], templateProds: [], orderProds: [],
  fields: [], orderFields: []
};

// App settings — persisted to localStorage
// ── PARAMS — loaded from params.json on GitHub Pages ────────────────────────
let AppParams = {
  crops: ['Corn', 'Soybeans', 'Wheat', 'Sorghum', 'Cotton', 'Other'],
  orderStatuses: ['Open', 'Scheduled', 'Completed'],
  pricingTypes: ['Flat Rate', 'Flat Rate + Chemical'],
  suppliedByOptions: ['Me', 'Customer'],
  defaultSprayRate: 2,
  defaultTankSize: 100,
  defaultDailyAcres: 200,
  appName: 'Blue Raven Ag',
  version: '4.9.2',
  defaultAppFee: 14,
  currentSeason: '2027',
  defaultMarkupPct: 15,
  productCategories: ['Herbicide','Fungicide','Insecticide','Adjuvant','Fertilizer','Other'],
};

async function loadParams() {
  try {
    const res = await fetch('params.json?v=' + Date.now());
    if (res.ok) {
      const p = await res.json();
      AppParams = { ...AppParams, ...p };
      // Sync settings defaults from params
      if (!localStorage.getItem('blueraven_settings')) {
        AppSettings.defaultSprayRate  = AppParams.defaultSprayRate;
        AppSettings.defaultTankSize   = AppParams.defaultTankSize;
        AppSettings.defaultDailyAcres = AppParams.defaultDailyAcres;
      }
    }
  } catch(e) { console.warn('params.json not loaded, using defaults', e); }
}

let AppSettings = {
  defaultSprayRate: 2,      // gal/ac
  defaultTankSize:  100,    // gallons
  homeBaseLat:      null,   // scheduling home base (global fallback)
  homeBaseLng:      null,
  homeBaseLabel:    '',
  pilotTargets:     {},     // { PilotID: acresPerDay }
  defaultDailyAcres: 200,   // fallback if pilot has no target set
  apiKey:           '',     // shared key sent with every backend call (set in Settings)
  startView:        'dashboard', // screen the app opens on
};

function apiKey() { return encodeURIComponent(AppSettings.apiKey || ''); }

// ── PHONE SETUP (QR) ─────────────────────────────────────────────────────────
// The setup link carries the key in the URL fragment (#key=...), which browsers never send to a server.
function applyKeyFromLink() {
  const m = (location.hash || '').match(/[#&]key=([^&]+)/);
  if (!m) return;
  const key = decodeURIComponent(m[1]).trim();
  history.replaceState(null, '', location.pathname + location.search);   // remove key from the address bar
  if (!key) return;
  AppSettings.apiKey = key;
  saveSettings();
  setTimeout(showInstallHint, 600);
  showToast('App key saved on this device', 'success');
}

function isStandalone() {
  return window.matchMedia?.('(display-mode: standalone)').matches || window.navigator.standalone === true;
}

function showInstallHint() {
  if (isStandalone()) return;
  const ios = /iPhone|iPad|iPod/i.test(navigator.userAgent);
  const steps = ios
    ? 'Tap the Share button (square with arrow) → <strong>Add to Home Screen</strong> → Add.'
    : 'Tap the ⋮ menu → <strong>Add to Home screen</strong> (or <strong>Install app</strong>).';
  const el = document.createElement('div');
  el.id = 'installHint';
  el.style.cssText = 'position:fixed;left:12px;right:12px;bottom:12px;z-index:2000;background:var(--bg-card,#fff);color:var(--text,#111);border:1px solid var(--border,#ccc);border-radius:10px;padding:14px 16px;box-shadow:0 6px 24px rgba(0,0,0,.25);font-size:0.9rem;line-height:1.4';
  el.innerHTML = `<strong>This phone is set up.</strong><br>To put Blue Raven on your home screen: ${steps}`
    + (ios ? '<br><span style="font-size:0.78rem;opacity:.75">If the home-screen app asks for the key, scan the setup code again from inside it or paste the key in Settings.</span>' : '')
    + '<div style="text-align:right;margin-top:8px"><button class="btn-ghost" onclick="this.closest(\'#installHint\').remove()">Got it</button></div>';
  document.body.appendChild(el);
}

// Start-screen card shown when this device has no key (or a wrong one)
function showKeyPrompt(reason) {
  if (document.getElementById('keyPrompt')) return;
  const el = document.createElement('div');
  el.id = 'keyPrompt';
  el.style.cssText = 'position:fixed;inset:0;z-index:2500;background:rgba(0,0,0,.55);display:flex;align-items:center;justify-content:center;padding:16px';
  el.innerHTML = `
    <div style="background:var(--bg-card,#fff);color:var(--text,#111);border-radius:12px;padding:20px;max-width:380px;width:100%;box-shadow:0 10px 40px rgba(0,0,0,.35)">
      <div style="font-weight:700;font-size:1.05rem;margin-bottom:0.4rem">Enter the app key</div>
      <div style="font-size:0.85rem;color:var(--text-sub,#555);margin-bottom:0.9rem">${reason ? reason + ' ' : ''}Copy the key, then tap <strong>Paste key</strong>. You only need to do this once on this device.</div>
      <button class="btn-primary" style="width:100%;padding:0.8rem;font-size:1rem" onclick="pasteKeyFromClipboard()">📋 Paste key</button>
      <div style="font-size:0.75rem;color:var(--text-sub,#555);margin:0.8rem 0 0.3rem">Or type it:</div>
      <input class="form-input" id="keyPromptInput" type="text" autocomplete="off" autocapitalize="off" spellcheck="false" placeholder="br-…" style="width:100%">
      <div style="display:flex;gap:0.5rem;justify-content:flex-end;margin-top:0.8rem">
        <button class="btn-ghost" onclick="document.getElementById('keyPrompt').remove()">Later</button>
        <button class="btn-primary" onclick="saveKeyFromPrompt(document.getElementById('keyPromptInput').value)">Save</button>
      </div>
    </div>`;
  document.body.appendChild(el);
}

async function pasteKeyFromClipboard() {
  try {
    const t = await navigator.clipboard.readText();
    if (!t || !t.trim()) { showToast('Clipboard is empty — copy the key first', 'error'); return; }
    saveKeyFromPrompt(t);
  } catch (e) {
    const inp = document.getElementById('keyPromptInput');
    if (inp) inp.focus();
    showToast('Paste into the box below, then tap Save', 'error');
  }
}

function saveKeyFromPrompt(raw) {
  let key = String(raw || '').trim();
  const m = key.match(/[#&]key=([^&\s]+)/);          // accept a pasted setup link too
  if (m) key = decodeURIComponent(m[1]);
  key = key.replace(/^["'`]+|["'`]+$/g, '');          // strip stray quotes
  if (!key) { showToast('Enter the key first', 'error'); return; }
  AppSettings.apiKey = key;
  saveSettings();
  document.getElementById('keyPrompt')?.remove();
  showToast('App key saved — syncing…', 'success');
  syncData();
}

let _qrLibPromise = null;
function loadQrLib() {
  if (window.qrcode) return Promise.resolve();
  if (!_qrLibPromise) _qrLibPromise = new Promise((resolve, reject) => {
    const sc = document.createElement('script');
    sc.src = 'https://cdnjs.cloudflare.com/ajax/libs/qrcode-generator/1.4.4/qrcode.min.js';
    sc.onload = resolve; sc.onerror = () => { _qrLibPromise = null; reject(new Error('QR library failed to load')); };
    document.head.appendChild(sc);
  });
  return _qrLibPromise;
}

function phoneSetupLink() {
  return location.origin + location.pathname + '#key=' + encodeURIComponent(AppSettings.apiKey || '');
}

async function showPhoneSetupQR() {
  const box = document.getElementById('phoneSetupBox');
  if (!box) return;
  if (box.dataset.open === '1') { box.innerHTML = ''; box.dataset.open = ''; return; }
  if (!AppSettings.apiKey) { showToast('Enter the app key on this device first', 'error'); return; }
  try { await loadQrLib(); } catch (e) { showToast(e.message, 'error'); return; }
  const qr = window.qrcode(0, 'M');
  qr.addData(phoneSetupLink());
  qr.make();
  box.dataset.open = '1';
  box.innerHTML = `
    <div style="text-align:center;margin:0.75rem 0">
      <div style="display:inline-block;background:#fff;padding:12px;border-radius:8px">${qr.createSvgTag({ cellSize: 5, margin: 2 })}</div>
    </div>
    <ol style="font-size:0.8rem;color:var(--text-sub);padding-left:1.2rem;margin:0 0 0.5rem">
      <li>Open the phone's camera and point it at this code, then tap the link.</li>
      <li>The app opens and saves the key on that phone.</li>
      <li>Add it to the home screen when the app shows how.</li>
    </ol>
    <div style="font-size:0.75rem;color:var(--text-sub)">This code contains the app key. Only show it to phones you trust.</div>
    <div style="margin-top:0.5rem;display:flex;gap:0.5rem;flex-wrap:wrap">
      <button class="btn-ghost" onclick="navigator.clipboard?.writeText(phoneSetupLink()).then(()=>showToast('Setup link copied','success'))">Copy setup link</button>
      <button class="btn-ghost" onclick="showPhoneSetupQR()">Hide</button>
    </div>`;
}
function checkAuthError(msg) {
  if (/unauthori[sz]ed/i.test(msg || '')) {
    showKeyPrompt(AppSettings.apiKey ? 'The saved app key was not accepted.' : '');
    return true;
  }
  return false;
}

function loadSettings() {
  try {
    const s = localStorage.getItem('blueraven_settings');
    if (s) AppSettings = { ...AppSettings, ...JSON.parse(s) };
  } catch(e) {}
}

function saveSettings() {
  try { localStorage.setItem('blueraven_settings', JSON.stringify(AppSettings)); } catch(e) {}
}
let currentView = 'dashboard';
let previousView = 'dashboard';
let currentOrderId = null;
let selectedCalcOrders = new Set();
let batchMode = false;
let selectedBatchOrders = new Set();

// ── THEME ────────────────────────────────────────────────────────────────────
function toggleTheme() {
  const isLight = document.body.classList.toggle('light');
  localStorage.setItem('blueraven_theme', isLight ? 'light' : 'dark');
  updateThemeButton(isLight);
}

function updateThemeButton(isLight) {
  const label = document.getElementById('themeLabel');
  const icon  = document.getElementById('themeIcon');
  if (!label || !icon) return;
  if (isLight) {
    label.textContent = 'Dark Mode';
    icon.innerHTML = '<path d="M21 12.79A9 9 0 1 1 11.21 3 7 7 0 0 0 21 12.79z"/>';
  } else {
    label.textContent = 'Light Mode';
    icon.innerHTML = '<circle cx="12" cy="12" r="5"/><path d="M12 1v2M12 21v2M4.22 4.22l1.42 1.42M18.36 18.36l1.42 1.42M1 12h2M21 12h2M4.22 19.78l1.42-1.42M18.36 5.64l1.42-1.42"/>';
  }
}

function loadTheme() {
  const saved = localStorage.getItem('blueraven_theme');
  // Default to light mode if no preference saved
  const isLight = saved === null ? true : saved === 'light';
  if (isLight) document.body.classList.add('light');
  updateThemeButton(isLight);
}

// ── INIT ────────────────────────────────────────────────────────────────────
document.addEventListener('DOMContentLoaded', async () => {
  loadTheme();
  document.getElementById('dashDate').textContent =
    new Date().toLocaleDateString('en-US', { weekday:'long', year:'numeric', month:'long', day:'numeric' });

  // Nav clicks
  document.querySelectorAll('.nav-link').forEach(link => {
    link.addEventListener('click', e => {
      e.preventDefault();
      navigateTo(link.dataset.view);
    });
  });

  await loadParams();   // load params.json before anything renders
  loadFromLocalStorage();
  applyKeyFromLink();   // phone setup: #key=... from the setup QR
  if (!AppSettings.apiKey) showKeyPrompt();
  loadPersistedGDU();   // restore cached GDU results for schedule cards
  if (AppSettings.startView && AppSettings.startView !== 'dashboard') {
    if (AppSettings.startView === 'mixcalc') openMixCalc(); else navigateTo(AppSettings.startView);
  }
  syncData();
});

// ── NAVIGATION ──────────────────────────────────────────────────────────────
function navigateTo(view) {
  previousView = currentView;
  currentView = view;
  document.querySelectorAll('.view').forEach(v => v.classList.remove('active'));
  document.querySelectorAll('.nav-link').forEach(l => l.classList.remove('active'));
  const el = document.getElementById('view-' + view);
  if (el) el.classList.add('active');
  const link = document.querySelector(`[data-view="${view}"]`);
  if (link) link.classList.add('active');
  renderView(view);
  toggleSidebar(false);
}

function goBack() {
  navigateTo(previousView === 'order-detail' ? 'orders' : previousView);
}

function renderView(view) {
  // Reset report status to Scheduled whenever entering reports view
  if (view === 'reports') {
    const statusEl = document.getElementById('reportStatus');
    if (statusEl) statusEl.value = 'Scheduled';
  }
  switch(view) {
    case 'dashboard':  renderDashboard(); break;
    case 'orders':     renderOrdersList(); break;
    case 'customers':  renderCustomers(); break;
    case 'products':   renderProducts(); break;
    case 'fields':     renderFields(); break;
    case 'calculator': renderCalculator(); break;
    case 'reports':    renderReports(); break;
    case 'gdu':        renderGDU(); break;
    case 'settings':   renderSettings(); break;
    case 'schedule':   renderSchedule(); break;
    case 'quote':      renderQuotePage(); break;
  }
}

// ── DATA SYNC ───────────────────────────────────────────────────────────────
async function syncData() {
  const btn = document.getElementById('syncBtn');
  const status = document.getElementById('syncStatus');
  btn.classList.add('syncing');
  status.className = 'sync-status';
  status.textContent = 'Syncing...';

  if (GAS_URL === 'YOUR_APPS_SCRIPT_URL_HERE' || SHEET_ID === 'YOUR_SHEET_ID_HERE') {
    btn.classList.remove('syncing');
    status.className = 'sync-status err';
    status.textContent = 'Setup required';
    showToast('See setup guide to connect Google Sheets', 'error');
    renderView(currentView);
    return;
  }

  try {
    const res = await fetch(`${GAS_URL}?action=read&key=${apiKey()}`);
    const data = await res.json();
    if (data.error) throw new Error(data.error);

    DB.orders       = parseSheet(data.orders,       orderHeaders()).map(o => ({
      ...o,
      OrderDate:     toDateStr(o.OrderDate),
      PlantingDate:  toDateStr(o.PlantingDate),
      ScheduledDate: toDateStr(o.ScheduledDate),
      CompletedDate: toDateStr(o.CompletedDate),
    }));
    DB.customers    = parseSheet(data.customers,     customerHeaders());
    DB.pilots       = parseSheet(data.pilots,        pilotHeaders());
    DB.products     = parseSheet(data.products,      productHeaders());
    DB.templates    = parseSheet(data.templates,     templateHeaders());
    DB.templateProds= parseSheet(data.templateProds, templateProdHeaders());
    DB.orderProds   = parseSheet(data.orderProds,    orderProdHeaders());
    DB.fields       = parseSheet(data.fields,        fieldHeaders());
    DB.orderFields  = parseSheet(data.orderFields,   orderFieldHeaders());

    saveToLocalStorage();
    status.className = 'sync-status ok';
    status.textContent = 'Synced ' + new Date().toLocaleTimeString();
    showToast('Data synced', 'success');
  } catch(e) {
    status.className = 'sync-status err';
    status.textContent = 'Sync failed';
    if (!checkAuthError(e.message)) showToast('Sync failed: ' + e.message, 'error');
  }

  btn.classList.remove('syncing');
  renderView(currentView);
}

function parseSheet(rows, expectedHeaders) {
  if (!rows || rows.length < 2) return [];
  // Use ACTUAL sheet header row for column mapping — never assume position
  const actualHeaders = rows[0].map(h => String(h).trim());
  const idCol = actualHeaders[0] || expectedHeaders[0];
  return rows.slice(1).map(row => {
    const obj = {};
    // Map by actual sheet column name
    actualHeaders.forEach((h, i) => { if (h) obj[h] = row[i] !== undefined ? String(row[i]) : ''; });
    // Also fill any expected headers that are missing from sheet (default empty)
    expectedHeaders.forEach(h => { if (!(h in obj)) obj[h] = ''; });
    return obj;
  }).filter(r => r[idCol]);
}

// Header definitions match sheet columns exactly
function orderHeaders()       { return ['OrderID','OrderDate','CustomerID','CustomerName','CropType','PlantingDate','RelativeMaturity','ScheduledDate','CompletedDate','PilotID','PilotName','Status','PricingType','RatePerAcre','TotalAcres','BillableAcres','EstimatedTotal','ChemicalCost','TemplateUsed','Invoiced','DJI_FlightFile','Attachments','Notes']; }
function customerHeaders()    { return ['CustomerID','Name','Phone','Email','Address','City','State','Zip','Notes','MapCenterLat','MapCenterLng']; }
function pilotHeaders()       { return ['PilotID','Name','Phone','Email','FAA_Part107_Num','Active','HomeBaseLat','HomeBaseLng','HomeBaseLabel']; }
function productHeaders()     { return ['ProductID','ProductName','Manufacturer','Unit','CostPerUnit','REI_Hours','PHI_Days','Notes','Category','Formulation','BaseCostPerUnit','MarkupPct','PriceBasis','PackageSize','PackageUnit','Season','Active']; }
function templateHeaders()    { return ['TemplateID','TemplateName','CropType','SprayRate','Description','Active','Season','Program','OptionNumber','ServiceType','Favorite','SupplierQuotedPerAcre']; }
function templateProdHeaders(){ return ['LineID','TemplateID','ProductID','ProductName','RatePerAcre','Unit','SuppliedBy','Notes','RateBasis']; }
function orderProdHeaders()   { return ['LineID','OrderID','ProductID','ProductName','RatePerAcre','Unit','SuppliedBy','CostPerUnit','Acres','TotalUnitsNeeded','TotalProductCost']; }
function fieldHeaders()       { return ['FieldID','CustomerID','CustomerName','FieldName','Acres','CentroidLat','CentroidLng','PolygonKML','CLU_TractID','CLU_FarmNum','Active','Notes']; }
function orderFieldHeaders()  { return ['LineID','OrderID','FieldID','FieldName','CustomerID','Acres','Notes']; }

// ── LOCAL STORAGE ───────────────────────────────────────────────────────────
function saveToLocalStorage() {
  try { localStorage.setItem('blueraven_db', JSON.stringify(DB)); } catch(e) {}
}
function loadFromLocalStorage() {
  loadSettings();
  try {
    const d = localStorage.getItem('blueraven_db');
    if (d) { DB = JSON.parse(d); renderView(currentView); }
  } catch(e) {}
}

// ── DASHBOARD ───────────────────────────────────────────────────────────────
// ── DASHBOARD (v4.9 home screen) ─────────────────────────────────────────────
function isoDay(d) { return d.toISOString().slice(0, 10); }
function todayISO() { const d = new Date(); return new Date(d.getTime() - d.getTimezoneOffset() * 60000).toISOString().slice(0, 10); }
function addDaysISO(iso, n) { const d = new Date(iso + 'T12:00:00'); d.setDate(d.getDate() + n); return isoDay(d); }
function money(n) { return '$' + (Math.round((n || 0) * 100) / 100).toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 }); }
function orderAcres(o) { return parseFloat(o.BillableAcres || o.TotalAcres || 0) || 0; }
function orderFieldsLabel(o) { return DB.orderFields.filter(f => f.OrderID === o.OrderID).map(f => f.FieldName).join(', ') || o.CropType || ''; }

function renderDashboard() {
  const today = todayISO();
  const week  = addDaysISO(today, 7);

  // Quick actions
  const actions = [
    ['🧪', 'Batch Calc', 'Mix a load', "openMixCalc()"],
    ['💲', 'Quick Quote', 'Price a mix', "navigateTo('quote')"],
    ['➕', 'New Order', 'Add a job', "showNewOrderModal()"],
    ['📅', 'Schedule', 'Plan the week', "navigateTo('schedule')"],
    ['🌽', 'GDU', 'Fungicide timing', "navigateTo('gdu')"],
    ['📋', 'Orders', 'All orders', "navigateTo('orders')"],
  ];
  const actEl = document.getElementById('dashActions');
  if (actEl) actEl.innerHTML = actions.map(([i, l, s, fn]) =>
    `<button class="dash-action" onclick="${fn}"><span class="da-icon">${i}</span><span class="da-label">${l}</span><span class="da-sub">${s}</span></button>`).join('');

  // Pilot day sheets for today and tomorrow
  const psEl = document.getElementById('dashPilot');
  if (psEl) {
    const tom = addDaysISO(today, 1);
    const dayJobs = d => DB.orders.filter(o => (o.ScheduledDate || o.OrderDate || '') === d);
    psEl.innerHTML = [[today, 'Today'], [tom, 'Tomorrow']].map(([d, l]) => {
      const jobs = dayJobs(d), ac = jobs.reduce((s, o) => s + orderAcres(o), 0);
      const sub = jobs.length ? `${jobs.length} job${jobs.length !== 1 ? 's' : ''} · ${ac.toFixed(0)} ac` : 'Nothing scheduled';
      return `<button class="dash-pilot${jobs.length ? '' : ' empty'}" onclick="printPilotSheet('${d}')"><span class="dp-icon">🗺</span><span><span class="dp-label">Pilot sheet · ${l}</span><span class="dp-sub">${fmtDate(d)} · ${sub}</span></span></button>`;
    }).join('');
  }

  // Favorite mixes → straight into the calc
  const favEl = document.getElementById('dashFavs');
  if (favEl) {
    const favs = sortedTemplates(t => t.Favorite === 'Yes');
    favEl.innerHTML = favs.length ? '<div class="quick-picks-label">Favorite mixes</div><div class="quick-picks" style="margin-bottom:1rem">' +
      favs.map(t => quickPickHTML(t, 'fav', `openMixCalc('${t.TemplateID}')`)).join('') + '</div>' : '';
  }

  const active = DB.orders.filter(o => o.Status !== 'Completed');

  // Today & this week
  const upcoming = active.filter(o => o.ScheduledDate && o.ScheduledDate >= today && o.ScheduledDate <= week)
    .sort((a, b) => a.ScheduledDate.localeCompare(b.ScheduledDate));
  const weekEl = document.getElementById('dashWeek');
  if (weekEl) {
    if (!upcoming.length) weekEl.innerHTML = '<div class="dash-empty">Nothing scheduled in the next 7 days.</div>';
    else {
      let html = '', day = null;
      upcoming.forEach(o => {
        if (o.ScheduledDate !== day) {
          day = o.ScheduledDate;
          const dayAc = upcoming.filter(x => x.ScheduledDate === day).reduce((s, x) => s + orderAcres(x), 0);
          html += `<div class="dash-day">${day === today ? 'Today' : fmtDate(day)} · ${dayAc.toFixed(0)} ac</div>`;
        }
        const pilot = DB.pilots.find(p => p.PilotID === o.PilotID)?.Name || 'No pilot';
        const mix = DB.templates.find(t => t.TemplateID === o.TemplateUsed)?.TemplateName || '';
        html += `<div class="dash-row" onclick="viewOrder('${o.OrderID}')"><div><div>${o.CustomerName}</div><div class="dr-sub">${orderFieldsLabel(o)}${mix ? ' · ' + mix : ''}</div></div><div style="text-align:right"><div>${orderAcres(o).toFixed(1)} ac</div><div class="dr-sub">${pilot}</div></div></div>`;
      });
      weekEl.innerHTML = html;
    }
  }

  // Needs attention
  const overdue   = active.filter(o => o.ScheduledDate && o.ScheduledDate < today);
  const unsched   = active.filter(o => !o.ScheduledDate);
  const uninv     = DB.orders.filter(o => o.Status === 'Completed' && o.Invoiced !== 'Yes');
  const inWindow  = (typeof gduResults !== 'undefined' ? gduResults : []).filter(r => {
    if (!r || r.error || !r.orderId) return false;
    const o = DB.orders.find(x => x.OrderID === r.orderId);
    if (!o || o.Status === 'Completed' || o.ScheduledDate) return false;
    const start = r.vtDate || r.windowStart, end = r.windowEnd;
    return start && end && String(start).slice(0, 10) <= addDaysISO(today, 7) && String(end).slice(0, 10) >= today;
  });
  const items = [
    [overdue.length, 'Past scheduled date, not completed', "navigateTo('orders')"],
    [inWindow.length, 'Fungicide window open or opening this week, not scheduled', "navigateTo('gdu')"],
    [unsched.length, 'Open orders with no scheduled date', "navigateTo('orders')"],
    [uninv.length, 'Completed, not invoiced', "navigateTo('orders')"],
  ].filter(x => x[0] > 0);
  const attEl = document.getElementById('dashAttention');
  if (attEl) attEl.innerHTML = items.length
    ? items.map(([n, l, fn]) => `<div class="dash-row" onclick="${fn}"><div>${l}</div><div><span class="dash-pill">${n}</span></div></div>`).join('')
    : '<div class="dash-empty">All clear.</div>';

  // Season to date (falls back to the latest season with orders)
  const yearOf = o => String(o.CompletedDate || o.ScheduledDate || o.OrderDate || '').slice(0, 4);
  let season = String(AppParams.currentSeason || new Date().getFullYear());
  let sOrders = DB.orders.filter(o => yearOf(o) === season);
  let note = '';
  if (!sOrders.length) {
    const years = [...new Set(DB.orders.map(yearOf).filter(Boolean))].sort();
    const last = years[years.length - 1];
    if (last) { note = `No ${season} orders yet — showing ${last}.`; season = last; sOrders = DB.orders.filter(o => yearOf(o) === last); }
  }
  const done  = sOrders.filter(o => o.Status === 'Completed');
  const acres = done.reduce((s, o) => s + orderAcres(o), 0);
  const billed = done.reduce((s, o) => s + (parseFloat(o.EstimatedTotal) || 0), 0);
  const chem  = done.reduce((s, o) => s + (parseFloat(o.ChemicalCost) || 0), 0);
  const byCrop = {};
  done.forEach(o => { byCrop[o.CropType || 'Other'] = (byCrop[o.CropType || 'Other'] || 0) + orderAcres(o); });
  const titleEl = document.getElementById('dashSeasonTitle');
  if (titleEl) titleEl.textContent = season + ' season to date';
  const sEl = document.getElementById('dashSeason');
  if (sEl) sEl.innerHTML = (note ? `<div class="dash-empty" style="margin-bottom:0.4rem">${note}</div>` : '') + `
    <div class="season-stats">
      <div class="season-stat"><div class="ss-val">${acres.toLocaleString('en-US', { maximumFractionDigits: 0 })}</div><div class="ss-lbl">Acres sprayed</div></div>
      <div class="season-stat"><div class="ss-val">${done.length}</div><div class="ss-lbl">Jobs completed</div></div>
      <div class="season-stat"><div class="ss-val">${money(billed)}</div><div class="ss-lbl">Billed (est.)</div></div>
      <div class="season-stat"><div class="ss-val">${money(chem)}</div><div class="ss-lbl">Chem supplied</div></div>
      ${Object.entries(byCrop).sort((a, b) => b[1] - a[1]).map(([c, a]) => `<div class="season-stat"><div class="ss-val">${a.toFixed(0)}</div><div class="ss-lbl">${c} ac</div></div>`).join('')}
    </div>`;

  // Upcoming list (all open/scheduled)
  const list = active.sort((a, b) => (a.ScheduledDate || '9999').localeCompare(b.ScheduledDate || '9999')).slice(0, 8);
  document.getElementById('dashOrders').innerHTML =
    list.length ? list.map(orderCardHTML).join('') : '<div class="empty-state">No upcoming orders</div>';
}

function openMixCalc(tmplId) {
  navigateTo('calculator');
  switchCalcTab('mix', document.querySelectorAll('.calc-tab')[1]);
  if (tmplId) pickMix(tmplId);
}

// ── QUICK QUOTE (v4.9) — nothing is saved ───────────────────────────────────
let quoteLines = [];   // [{ProductID, rate, unit, by}]
let quoteInit = false;

function renderQuotePage() {
  if (!quoteInit) {
    document.getElementById('qAppFee').value = AppParams.defaultAppFee ?? 14;
    document.getElementById('qSprayRate').value = AppSettings.defaultSprayRate || 2;
    quoteInit = true;
  }
  fillQuoteTemplates();
  renderQuoteLines();
  renderQuote();
}

function fillQuoteTemplates() {
  const sel = document.getElementById('qTemplate');
  if (!sel) return;
  const q = (document.getElementById('qTmplSearch')?.value || '').toLowerCase();
  const list = sortedTemplates(t => !q || (t.TemplateName || '').toLowerCase().includes(q) ||
    DB.templateProds.some(p => p.TemplateID === t.TemplateID && (p.ProductName || '').toLowerCase().includes(q)));
  const prev = sel.value;
  sel.innerHTML = '<option value="">— Select template —</option>' + templateOptionsHTML(list, true);
  if (prev) sel.value = prev;
  if (q && list.length === 1) sel.value = list[0].TemplateID;
}

function loadQuoteTemplate() {
  const id = document.getElementById('qTemplate').value;
  const t = DB.templates.find(x => x.TemplateID === id);
  if (!t) { showToast('Pick a template first', 'error'); return; }
  const sr = parseFloat(t.SprayRate) || AppSettings.defaultSprayRate || 2;
  document.getElementById('qSprayRate').value = sr;
  quoteLines = DB.templateProds.filter(p => p.TemplateID === id).map(p => ({
    ProductID: p.ProductID,
    rate: Math.round(templateLineRatePerAcre(p, sr) * 1000) / 1000,
    unit: p.Unit, by: p.SuppliedBy || 'Me',
    per100: isPer100(p) ? parseFloat(p.RatePerAcre) || 0 : null,
  }));
  if (!(document.getElementById('qField').value || '').trim()) document.getElementById('qField').placeholder = t.TemplateName;
  renderQuoteLines(); renderQuote();
}

function onQuoteSprayRate() {
  const sr = parseFloat(document.getElementById('qSprayRate')?.value) || 0;
  quoteLines.forEach(l => { if (l.per100 != null) l.rate = Math.round(l.per100 * sr / 100 * 1000) / 1000; });
  renderQuoteLines(); renderQuote();
}

function addQuoteLine() {
  quoteLines.push({ ProductID: '', rate: '', unit: 'fl oz', by: 'Me' });
  renderQuoteLines(); renderQuote();
}

function renderQuoteLines() {
  const el = document.getElementById('qLines');
  if (!el) return;
  const prods = [...DB.products].filter(p => p.Active !== 'No').sort((a, b) => (a.ProductName || '').localeCompare(b.ProductName || ''));
  const units = ['fl oz', 'pt', 'qt', 'gal', 'lb', 'oz (wt)'];
  el.innerHTML = quoteLines.map((l, i) => `
    <div class="q-line">
      <div class="q-prod"><label class="form-label">Product</label>
        <select class="form-input" onchange="setQuoteLine(${i},'ProductID',this.value)">
          <option value="">— Product —</option>
          ${prods.map(p => `<option value="${p.ProductID}" ${p.ProductID === l.ProductID ? 'selected' : ''}>${p.ProductName}</option>`).join('')}
        </select></div>
      <div><label class="form-label">Rate/ac</label><input class="form-input" type="number" step="0.01" value="${l.rate}" oninput="setQuoteLine(${i},'rate',this.value,true)"></div>
      <div><label class="form-label">Unit</label><select class="form-input" onchange="setQuoteLine(${i},'unit',this.value)">${units.map(u => `<option ${u === l.unit ? 'selected' : ''}>${u}</option>`).join('')}</select></div>
      <div><label class="form-label">Supplied by</label><select class="form-input" onchange="setQuoteLine(${i},'by',this.value)"><option ${l.by !== 'Customer' ? 'selected' : ''}>Me</option><option ${l.by === 'Customer' ? 'selected' : ''}>Customer</option></select></div>
      <button class="chem-line-remove" onclick="quoteLines.splice(${i},1);renderQuoteLines();renderQuote()" title="Remove">×</button>
    </div>`).join('') || '<div class="dash-empty">No products yet — load a template or add one.</div>';
}

function setQuoteLine(i, k, v, noRerender) {
  if (!quoteLines[i]) return;
  quoteLines[i][k] = v;
  if (k === 'rate' || k === 'unit') quoteLines[i].per100 = null;
  if (k === 'ProductID') { const p = DB.products.find(x => x.ProductID === v); if (p) quoteLines[i].unit = unitFamily(p.Unit) === 'dry' ? (p.Unit === 'oz' ? 'oz (wt)' : p.Unit) : 'fl oz'; }
  if (!noRerender) renderQuoteLines();
  renderQuote();
}

function quoteCalc() {
  const acres = parseFloat(document.getElementById('qAcres')?.value || 0) || 0;
  const fee   = parseFloat(document.getElementById('qAppFee')?.value || 0) || 0;
  const lines = quoteLines.map(l => {
    const p = DB.products.find(x => x.ProductID === l.ProductID);
    const rate = parseFloat(l.rate) || 0;
    const qty = p ? toBaseUnits(rate, l.unit, p.Unit) : 0;
    const sell = p && l.by !== 'Customer' ? qty * (parseFloat(p.CostPerUnit) || 0) : 0;
    const baseUnit = p ? (parseFloat(p.BaseCostPerUnit) || (parseFloat(p.CostPerUnit) || 0) / (1 + (parseFloat(AppParams.defaultMarkupPct) || 0) / 100)) : 0;
    const base = p && l.by !== 'Customer' ? qty * baseUnit : 0;
    return { l, p, rate, sellPerAc: sell, basePerAc: base };
  }).filter(x => x.p && x.rate > 0);
  const chemPerAc = lines.reduce((s, x) => s + x.sellPerAc, 0);
  const basePerAc = lines.reduce((s, x) => s + x.basePerAc, 0);
  return { acres, fee, lines, chemPerAc, basePerAc, totalPerAc: chemPerAc + fee, total: (chemPerAc + fee) * acres };
}

function fmtRate(r, u) { return `${Math.round(r * 100) / 100}${u === 'fl oz' ? 'oz' : ' ' + u}`; }

function quoteDescription(q) {
  const prods = q.lines.map(x => `${fmtRate(x.rate, x.l.unit)} ${(x.p.ProductName || '').replace(/^Gen /, '')}${x.l.by === 'Customer' ? ' (customer supplied)' : ''}`);
  return 'Application' + (prods.length ? ' + ' + prods.join(', ') : '');
}

function renderQuote() {
  const el = document.getElementById('qResults');
  if (!el) return;
  const q = quoteCalc();
  if (!q.lines.length && !q.fee) { el.innerHTML = '<div class="calc-empty">Enter acres and add products</div>'; return; }
  const rows = q.lines.map(x => `<tr><td>${x.p.ProductName}${x.l.by === 'Customer' ? '<span class="cust-tag">CUSTOMER</span>' : ''}<div class="dr-sub" style="font-size:0.72rem;color:var(--text-sub)">${fmtRate(x.rate, x.l.unit)}/ac</div></td><td>${money(x.sellPerAc)}</td><td>${q.acres ? money(x.sellPerAc * q.acres) : '—'}</td></tr>`).join('');
  el.innerHTML = `
    <div style="text-align:center;margin-bottom:0.75rem">
      <div class="q-big">${money(q.totalPerAc)}<span style="font-size:0.9rem;color:var(--text-sub)"> /ac</span></div>
      <div style="font-size:0.95rem">${q.acres ? money(q.total) + ' for ' + q.acres + ' ac' : 'Enter acres for a field total'}</div>
    </div>
    <table class="q-table">
      <thead><tr><th>Item</th><th>$/ac</th><th>Total</th></tr></thead>
      <tbody>
        <tr><td>Application</td><td>${money(q.fee)}</td><td>${q.acres ? money(q.fee * q.acres) : '—'}</td></tr>
        ${rows}
        <tr class="q-total-row"><td>Total</td><td>${money(q.totalPerAc)}</td><td>${q.acres ? money(q.total) : '—'}</td></tr>
      </tbody>
    </table>
    <div style="font-size:0.78rem;margin-top:0.6rem;color:var(--text-sub)">Invoice line: <em>${quoteDescription(q)}</em></div>
    <div class="q-margin">Your chem cost ${money(q.basePerAc)}/ac · chem margin ${money(q.chemPerAc - q.basePerAc)}/ac${q.acres ? ' (' + money((q.chemPerAc - q.basePerAc) * q.acres) + ')' : ''} — not shown on the printout</div>`;
}

function quoteText() {
  const q = quoteCalc();
  const cust = document.getElementById('qCustomer').value.trim();
  const field = document.getElementById('qField').value.trim();
  const lines = [
    'Blue Raven Ag — Spray Quote' + (cust ? ' for ' + cust : ''),
    field ? 'Field: ' + field : '',
    q.acres ? 'Acres: ' + q.acres : '',
    '',
    'Application: ' + money(q.fee) + '/ac',
    ...q.lines.map(x => `${x.p.ProductName} ${fmtRate(x.rate, x.l.unit)}/ac: ${x.l.by === 'Customer' ? 'customer supplied' : money(x.sellPerAc) + '/ac'}`),
    '',
    'Total: ' + money(q.totalPerAc) + '/ac' + (q.acres ? ' — ' + money(q.total) + ' for ' + q.acres + ' ac' : ''),
  ].filter((x, i, a) => x !== '' || (a[i - 1] !== '' && i > 0));
  return lines.join('\n');
}

function copyQuoteText() {
  const t = quoteText();
  (navigator.clipboard?.writeText(t) || Promise.reject()).then(() => showToast('Quote copied', 'success'))
    .catch(() => { prompt('Copy the quote:', t); });
}


// ── IN-APP REPORT VIEWER (v4.9.1) ─────────────────────────────────────────────
// Reports open in a full-screen panel with Back + Print instead of a new window,
// so the home-screen app always has a way back.
function showReport(html) {
  closeReport(true);
  const ov = document.createElement('div');
  ov.id = 'reportOverlay';
  ov.innerHTML = `<div class="rep-bar"><button class="rep-btn" onclick="closeReport()">← Back</button>
    <button class="rep-btn rep-print" onclick="printReport()">🖨 Print / Save PDF</button></div>
    <iframe id="reportFrame" title="Report"></iframe>`;
  document.body.appendChild(ov);
  document.body.classList.add('report-open');
  const inject = '<script>window.close=function(){parent.closeReport()};<\/script><style>.no-print-btn{display:none!important}</style>';
  const f = ov.querySelector('iframe');
  f.srcdoc = /<head[^>]*>/i.test(html) ? html.replace(/<head[^>]*>/i, m => m + inject) : inject + html;
  try { history.pushState({ brReport: 1 }, ''); } catch (e) {}
}
function closeReport(silent) {
  const ov = document.getElementById('reportOverlay');
  if (!ov) return;
  ov.remove();
  document.body.classList.remove('report-open');
  if (!silent && history.state && history.state.brReport) { try { history.back(); } catch (e) {} }
}
function printReport() {
  const f = document.getElementById('reportFrame');
  if (!f) return;
  try { f.contentWindow.focus(); f.contentWindow.print(); }
  catch (e) { showToast('Printing is not available here', 'error'); }
}
window.addEventListener('popstate', () => { if (document.getElementById('reportOverlay')) closeReport(true); });

function printQuote() {
  const q = quoteCalc();
  if (!q.lines.length && !q.fee) { showToast('Nothing to print yet', 'error'); return; }
  const cust = document.getElementById('qCustomer').value.trim();
  const field = document.getElementById('qField').value.trim();
  const esc = s => String(s).replace(/[&<>]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;' }[c]));
  const rows = q.lines.map(x => `<tr><td>${esc(x.p.ProductName)} — ${fmtRate(x.rate, x.l.unit)}/ac${x.l.by === 'Customer' ? ' (customer supplied)' : ''}</td><td>${money(x.sellPerAc)}</td><td>${q.acres ? money(x.sellPerAc * q.acres) : ''}</td></tr>`).join('');
  showReport(`<!doctype html><html><head><meta charset="utf-8"><title>Quote</title><style>
    body{font-family:Arial,sans-serif;color:#111;max-width:720px;margin:32px auto;padding:0 16px}
    h1{margin:0;font-size:28px} .sub{color:#555;margin:4px 0 20px}
    table{width:100%;border-collapse:collapse;margin-top:12px} th,td{padding:8px 6px;border-bottom:1px solid #ddd;text-align:right}
    th:first-child,td:first-child{text-align:left} th{background:#0414e6;color:#fff} .tot td{font-weight:bold;border-bottom:none;font-size:16px}
    .note{font-size:12px;color:#555;margin-top:20px}</style></head><body>
    <h1>Blue Raven Ag LLC</h1><div class="sub">Spray quote · ${new Date().toLocaleDateString('en-US', { year: 'numeric', month: 'long', day: 'numeric' })}</div>
    ${cust ? `<div><strong>For:</strong> ${esc(cust)}</div>` : ''}${field ? `<div><strong>Field:</strong> ${esc(field)}</div>` : ''}${q.acres ? `<div><strong>Acres:</strong> ${q.acres}</div>` : ''}
    <table><thead><tr><th>Item</th><th>$/acre</th><th>Total</th></tr></thead><tbody>
    <tr><td>Drone application</td><td>${money(q.fee)}</td><td>${q.acres ? money(q.fee * q.acres) : ''}</td></tr>${rows}
    <tr class="tot"><td>Total</td><td>${money(q.totalPerAc)}</td><td>${q.acres ? money(q.total) : ''}</td></tr></tbody></table>
    <div class="note">Prices are estimates based on current product pricing and may change. Products marked customer supplied are not included in the price.</div>
    </body></html>`);
}

function resetQuote() {
  quoteLines = [];
  ['qCustomer', 'qField', 'qAcres', 'qTmplSearch'].forEach(id => { const e = document.getElementById(id); if (e) e.value = ''; });
  document.getElementById('qAppFee').value = AppParams.defaultAppFee ?? 14;
  document.getElementById('qSprayRate').value = AppSettings.defaultSprayRate || 2;
  document.getElementById('qTemplate').value = '';
  renderQuoteLines(); renderQuote();
}

// ── ORDERS LIST ─────────────────────────────────────────────────────────────
function renderOrdersList() {
  // Reset crop dropdown when navigating to orders (repopulate from fresh data)
  const cropSel = document.getElementById('filterCrop');
  if (cropSel) cropSel.innerHTML = '<option value="">All Crops</option>';
  // Exit batch mode on navigate
  if (batchMode) toggleBatchMode(true);
  filterOrders();
}

// ── BATCH EDIT ───────────────────────────────────────────────────────────────
function toggleBatchMode(forceOff) {
  batchMode = forceOff ? false : !batchMode;
  selectedBatchOrders.clear();
  const bar  = document.getElementById('batchBar');
  const btn  = document.getElementById('btnBatchToggle');
  if (bar)  bar.style.display  = batchMode ? 'flex' : 'none';
  if (btn)  btn.textContent    = batchMode ? '✕ Cancel' : '☑ Select';

  if (batchMode) {
    // Populate pilot dropdown
    const pilotSel = document.getElementById('batchPilot');
    if (pilotSel) {
      pilotSel.innerHTML = '<option value="">— Assign Pilot —</option>' +
        DB.pilots.filter(p => p.Active === 'Yes').map(p =>
          `<option value="${p.PilotID}" data-name="${p.Name}">${p.Name}</option>`
        ).join('');
    }
  }
  filterOrders();
}

function toggleBatchOrder(orderId, el) {
  if (!batchMode) return;
  el.stopPropagation?.();
  if (selectedBatchOrders.has(orderId)) selectedBatchOrders.delete(orderId);
  else selectedBatchOrders.add(orderId);
  const count = document.getElementById('batchCount');
  if (count) count.textContent = `${selectedBatchOrders.size} selected`;
  // Update card state without full re-render
  const card = document.querySelector(`.order-card[data-id="${orderId}"]`);
  if (card) {
    const sel = selectedBatchOrders.has(orderId);
    card.classList.toggle('batch-selected', sel);
    const chk = card.querySelector('.batch-check');
    if (chk) chk.textContent = sel ? '✓' : '';
  }
}

async function applyBatchEdit() {
  if (selectedBatchOrders.size === 0) { showToast('No orders selected', 'error'); return; }
  const pilotSel  = document.getElementById('batchPilot');
  const dateVal   = document.getElementById('batchDate')?.value || '';
  const statusVal = document.getElementById('batchStatus')?.value || '';
  const pilotId   = pilotSel?.value || '';
  const pilotName = pilotSel?.selectedOptions[0]?.dataset.name || '';

  if (!pilotId && !dateVal && !statusVal) {
    showToast('Set at least one field to apply', 'error'); return;
  }

  const ids = [...selectedBatchOrders];
  let autoStatusCount = 0;

  // Update local DB optimistically
  ids.forEach(id => {
    const o = DB.orders.find(x => x.OrderID === id);
    if (!o) return;
    if (pilotId)   { o.PilotID = pilotId; o.PilotName = pilotName; }
    if (dateVal)   { o.ScheduledDate = dateVal; }
    if (statusVal) { o.Status = statusVal; }
    // Auto-status: future date on an Open order → Scheduled
    if (dateVal && !statusVal) {
      const today = new Date(); today.setHours(0,0,0,0);
      const sched = new Date(dateVal + 'T12:00:00');
      if (sched >= today && o.Status === 'Open') { o.Status = 'Scheduled'; autoStatusCount++; }
    }
  });

  saveToLocalStorage();
  toggleBatchMode(true);
  renderView('orders');
  showToast(`Updated ${ids.length} order${ids.length !== 1 ? 's' : ''}${autoStatusCount ? ` · ${autoStatusCount} auto-set to Scheduled` : ''}`, 'success');

  // Background writes in parallel
  await Promise.all(ids.map(id => {
    const o = DB.orders.find(x => x.OrderID === id);
    return o ? writeRow('orders', o) : Promise.resolve();
  }));
}

function filterOrders() {
  const search   = (document.getElementById('orderSearch')?.value || '').toLowerCase();
  const status   = document.getElementById('filterStatus')?.value || '';
  const crop     = document.getElementById('filterCrop')?.value || '';
  const invoiced = document.getElementById('filterInvoiced')?.value || '';

  // Populate crop dropdown dynamically from data (once)
  const cropSel = document.getElementById('filterCrop');
  if (cropSel && cropSel.options.length <= 1) {
    const crops = [...new Set(DB.orders.map(o => o.CropType).filter(Boolean))].sort();
    crops.forEach(c => {
      const opt = document.createElement('option');
      opt.value = c; opt.textContent = c;
      cropSel.appendChild(opt);
    });
  }

  const filtered = DB.orders.filter(o => {
    const matchSearch = !search ||
      o.CustomerName.toLowerCase().includes(search) ||
      DB.orderFields.filter(f=>f.OrderID===o.OrderID).some(f=>f.FieldName.toLowerCase().includes(search)) ||
      o.OrderID.toLowerCase().includes(search);
    const matchStatus   = !status   || o.Status === status;
    const matchCrop     = !crop     || o.CropType === crop;
    const matchInvoiced = !invoiced || o.Invoiced === invoiced;
    return matchSearch && matchStatus && matchCrop && matchInvoiced;
  }).sort((a, b) => new Date(b.OrderDate) - new Date(a.OrderDate));

  document.getElementById('ordersList').innerHTML =
    filtered.length ? filtered.map(orderCardHTML).join('') :
    '<div class="empty-state">No orders match your filters</div>';
}

function orderCardHTML(o) {
  const badge = statusBadge(o.Status);
  const invoicedBadge = o.Invoiced === 'Yes' ? '<span class="badge badge-invoiced">Invoiced</span>' : '';
  const acres = o.TotalAcres ? `${parseFloat(o.TotalAcres).toLocaleString()} ac` : '';
  const date  = o.ScheduledDate ? fmtDate(o.ScheduledDate) : '';
  const fieldNames = DB.orderFields.filter(f => f.OrderID === o.OrderID).map(f => f.FieldName).join(', ') || '—';
  const isSelected = selectedBatchOrders.has(o.OrderID);
  const clickHandler = batchMode
    ? `onclick="toggleBatchOrder('${o.OrderID}', event)"`
    : `onclick="viewOrder('${o.OrderID}')"`;
  return `
  <div class="order-card ${batchMode ? 'batch-mode' : ''} ${isSelected ? 'batch-selected' : ''}" data-id="${o.OrderID}" ${clickHandler}>
    ${batchMode ? `<div class="batch-check">${isSelected ? '✓' : ''}</div>` : ''}
    <span class="order-id">${o.OrderID}</span>
    <div class="order-main">
      <div class="order-customer">${o.CustomerName}</div>
      <div class="order-field">${fieldNames} · ${o.CropType}</div>
    </div>
    <div class="order-meta">
      <div>${acres}</div>
      <div>${date}</div>
    </div>
    <div style="display:flex;flex-direction:column;gap:0.3rem;align-items:flex-end">
      ${badge}${invoicedBadge}
    </div>
  </div>`;
}

function statusBadge(status) {
  const cls = { Open:'badge-open', Scheduled:'badge-scheduled', Completed:'badge-completed' }[status] || 'badge-open';
  return `<span class="badge ${cls}">${status}</span>`;
}

// ── ORDER DETAIL ─────────────────────────────────────────────────────────────
function viewOrder(orderId) {
  currentOrderId = orderId;
  const o = DB.orders.find(x => x.OrderID === orderId);
  if (!o) return;

  const prods = DB.orderProds.filter(p => p.OrderID === orderId);
  const fields = DB.orderFields.filter(f => f.OrderID === orderId);
  const fieldNames = fields.map(f => f.FieldName).join(', ') || '—';
  const estTotal = o.EstimatedTotal ? '$' + parseFloat(o.EstimatedTotal).toLocaleString('en-US',{minimumFractionDigits:2}) : '—';
  const hasChemProds = DB.orderProds.filter(p => p.OrderID === o.OrderID && parseFloat(p.TotalProductCost||0) > 0).length > 0;
  const chemTotal = parseFloat(o.ChemicalCost || 0);
  const chemAcres = parseFloat(o.TotalAcres || 0);
  const chemCostPerAc = (hasChemProds && chemAcres > 0) ? (chemTotal / chemAcres).toFixed(2) : null;
  const chemCost = hasChemProds
    ? '$' + chemTotal.toLocaleString('en-US',{minimumFractionDigits:2}) + (chemCostPerAc ? ' ($' + chemCostPerAc + '/ac)' : '')
    : '—';

  let chemTable = '';
  if (prods.length) {
    chemTable = `<table class="chem-table">
      <thead><tr><th>Product</th><th>Rate/Ac</th><th>Unit</th><th>Supplied By</th><th>Total Qty</th><th>Cost</th></tr></thead>
      <tbody>${prods.map(p => `<tr>
        <td>${p.ProductName}</td><td>${p.RatePerAcre}</td><td>${p.Unit}</td>
        <td>${p.SuppliedBy}</td>
        <td>${parseFloat(p.TotalUnitsNeeded||0).toFixed(1)} ${p.Unit}</td>
        <td>${p.TotalProductCost ? '$'+parseFloat(p.TotalProductCost).toFixed(2) : '—'}</td>
      </tr>`).join('')}</tbody>
    </table>`;
  } else {
    chemTable = '<div style="color:var(--text-sub);font-size:0.85rem">No chemicals on this order</div>';
  }

  const btnComplete  = document.getElementById('btnMarkComplete');
  const btnInvoiced  = document.getElementById('btnMarkInvoiced');
  // Always reset the shared button back to its default label/enabled state —
  // this button is reused across every order, so a leftover 'Saving…' from a
  // previous order must never persist into the next one.
  if (btnComplete) {
    btnComplete.disabled = false;
    btnComplete.textContent = 'Mark Complete';
    btnComplete.style.display = o.Status !== 'Completed' ? 'inline-flex' : 'none';
  }
  if (btnInvoiced) btnInvoiced.style.display  = o.Invoiced !== 'Yes'     ? 'inline-flex' : 'none';

  document.getElementById('orderDetailContent').innerHTML = `
    <div class="detail-grid">
      <div class="detail-card">
        <div class="detail-section-title">Job Info</div>
        <div class="detail-row"><span>Order</span><strong>${o.OrderID}</strong></div>
        <div class="detail-row"><span>Customer</span><span>${o.CustomerName}</span></div>
        <div class="detail-row"><span>Status</span>${statusBadge(o.Status)}</div>
        <div class="detail-row"><span>Crop</span><span>${o.CropType || '—'}</span></div>
        ${o.PlantingDate ? `<div class="detail-row"><span>Planted</span><span>${fmtDate(o.PlantingDate)}</span></div>` : ''}
        ${o.RelativeMaturity ? `<div class="detail-row"><span>RM</span><span>${o.RelativeMaturity}</span></div>` : ''}
        ${o.TemplateUsed ? `<div class="detail-row"><span>Mix Template</span><span>${DB.templates.find(t=>t.TemplateID===o.TemplateUsed)?.TemplateName || o.TemplateUsed}</span></div>` : ''}
        <div class="detail-row"><span>Scheduled</span><span>${o.ScheduledDate ? fmtDate(o.ScheduledDate) : '—'}</span></div>
        ${o.CompletedDate ? `<div class="detail-row"><span>Completed</span><span>${fmtDate(o.CompletedDate)}</span></div>` : ''}
        <div class="detail-row"><span>Pilot</span><span>${o.PilotName || '—'}</span></div>
      </div>
      <div class="detail-card">
        <div class="detail-section-title">Fields</div>
        ${fields.length ? fields.map(f => `
          <div class="detail-row"><span>${f.FieldName}</span><span>${f.Acres ? parseFloat(f.Acres).toFixed(1)+' ac' : '—'}</span></div>
        `).join('') : '<div style="color:var(--text-sub);font-size:0.85rem">No fields linked</div>'}
        ${o.TotalAcres ? `<div class="detail-row" style="border-top:1px solid var(--border);margin-top:0.5rem;padding-top:0.5rem"><span><strong>Total</strong></span><strong>${parseFloat(o.TotalAcres).toFixed(1)} ac</strong></div>` : ''}
        ${(o.BillableAcres !== undefined && o.BillableAcres !== '' && parseFloat(o.BillableAcres).toFixed(1) !== parseFloat(o.TotalAcres||0).toFixed(1)) ? `<div class="detail-row"><span>Billable</span><span>${parseFloat(o.BillableAcres).toFixed(1)} ac</span></div>` : ''}
      </div>
      <div class="detail-card">
        <div class="detail-section-title">Pricing</div>
        <div class="detail-row"><span>Type</span><span>${o.PricingType || '—'}</span></div>
        <div class="detail-row"><span>Rate/Acre</span><span>${o.RatePerAcre ? '$'+parseFloat(o.RatePerAcre).toFixed(2) : '—'}</span></div>
        <div class="detail-row"><span>Billable Acres</span><span>${o.BillableAcres !== undefined && o.BillableAcres !== '' ? parseFloat(o.BillableAcres).toFixed(1)+' ac' : '—'}</span></div>
        <div class="detail-row"><span>Chem Cost</span><span>${chemCost}</span></div>
        <div class="detail-row"><span>Est. Total</span><strong>${estTotal}</strong></div>
        <div class="detail-row"><span>Invoiced</span><span>${o.Invoiced || 'No'}</span></div>
      </div>
    </div>
    <div class="detail-card" style="margin-top:1rem">
      <div class="detail-section-title">Chemical Mix</div>
      ${chemTable}
    </div>
    ${o.Notes ? `<div class="detail-card" style="margin-top:1rem"><div class="detail-section-title">Notes</div><p style="color:var(--text-sub);font-size:0.85rem">${o.Notes}</p></div>` : ''}
  `;

  navigateTo('order-detail');
}

async function markComplete() {
  const o = DB.orders.find(x => x.OrderID === currentOrderId);
  if (!o) return;
  if (o.Status === 'Completed') { showToast('Order already completed', 'error'); return; }
  const btn = document.getElementById('btnMarkComplete');
  if (btn) { btn.disabled = true; btn.textContent = 'Saving…'; }
  o.Status = 'Completed';
  o.CompletedDate = new Date().toISOString().split('T')[0];
  saveToLocalStorage();
  try {
    await writeRow('orders', o);
    showToast('Order marked complete', 'success');
  } catch(e) {
    showToast('Save failed — try again', 'error');
    o.Status = 'Scheduled'; o.CompletedDate = '';
    saveToLocalStorage();
  }
  viewOrder(currentOrderId);
}

async function markInvoiced() {
  const o = DB.orders.find(x => x.OrderID === currentOrderId);
  if (!o) return;
  if (o.Invoiced === 'Yes') { showToast('Order already invoiced', 'error'); return; }
  o.Invoiced = 'Yes';
  saveToLocalStorage();
  viewOrder(currentOrderId);
  showToast('Order marked invoiced', 'success');
  await writeRow('orders', o);
}

function renderCustomers() {
  filterCustomers();
}

function filterCustomers() {
  const search = (document.getElementById('customerSearch')?.value || '').toLowerCase();
  const filtered = DB.customers.filter(c =>
    !search || c.Name.toLowerCase().includes(search) || c.Email.toLowerCase().includes(search)
  );

  document.getElementById('customersList').innerHTML = filtered.length ?
    filtered.map(c => {
      const orders = DB.orders.filter(o => o.CustomerID === c.CustomerID);
      const totalAcres = orders.reduce((s, o) => s + parseFloat(o.TotalAcres||0), 0);
      return `<div class="customer-card" onclick="editCustomer('${c.CustomerID}')">
        <div class="customer-name">${c.Name}</div>
        <div class="customer-info">
          ${c.Phone ? `📞 ${c.Phone}<br>` : ''}
          ${c.Email ? `✉️ ${c.Email}<br>` : ''}
          ${c.City ? `📍 ${c.City}, ${c.State}` : ''}
        </div>
        <div class="customer-stat">${orders.length} orders · ${totalAcres.toLocaleString()} ac total</div>
        <div style="font-size:0.72rem;color:var(--text-sub);margin-top:0.4rem">tap to edit</div>
      </div>`;
    }).join('') :
    '<div class="empty-state">No customers found</div>';
}

// ── CUSTOMER MODAL ────────────────────────────────────────────────────────────
function showNewCustomerModal() {
  document.getElementById('editCustomerId').value = '';
  document.getElementById('customerModalTitle').textContent = 'New Customer';
  ['cName','cPhone','cEmail','cAddress','cCity','cState','cZip','cNotes','cMapLat','cMapLng'].forEach(id => {
    document.getElementById(id).value = '';
  });
  document.getElementById('btnDeleteCustomer').style.display = 'none';
  resetCustomerMiniMap();
  openModal('customerModal');
}

function editCustomer(customerId) {
  const c = DB.customers.find(x => x.CustomerID === customerId);
  if (!c) return;
  document.getElementById('editCustomerId').value = c.CustomerID;
  document.getElementById('customerModalTitle').textContent = 'Edit Customer';
  document.getElementById('cName').value    = c.Name    || '';
  document.getElementById('cPhone').value   = c.Phone   || '';
  document.getElementById('cEmail').value   = c.Email   || '';
  document.getElementById('cAddress').value = c.Address || '';
  document.getElementById('cCity').value    = c.City    || '';
  document.getElementById('cState').value   = c.State   || '';
  document.getElementById('cZip').value     = c.Zip     || '';
  document.getElementById('cNotes').value   = c.Notes   || '';
  document.getElementById('cMapLat').value  = c.MapCenterLat || '';
  document.getElementById('cMapLng').value  = c.MapCenterLng || '';
  document.getElementById('btnDeleteCustomer').style.display = '';
  updateCustomerMapStatus(c.MapCenterLat, c.MapCenterLng);
  openModal('customerModal');
}

async function saveCustomer() {
  const name = document.getElementById('cName').value.trim();
  if (!name) { showToast('Customer name is required', 'error'); return; }

  const editId = document.getElementById('editCustomerId').value;
  const customer = {
    CustomerID: editId || nextId('CUST', DB.customers.map(c => c.CustomerID)),
    Name:    name,
    Phone:   document.getElementById('cPhone').value.trim(),
    Email:   document.getElementById('cEmail').value.trim(),
    Address: document.getElementById('cAddress').value.trim(),
    City:    document.getElementById('cCity').value.trim(),
    State:   document.getElementById('cState').value.trim().toUpperCase(),
    Zip:     document.getElementById('cZip').value.trim(),
    Notes:   document.getElementById('cNotes').value.trim(),
    MapCenterLat: document.getElementById('cMapLat').value.trim(),
    MapCenterLng: document.getElementById('cMapLng').value.trim(),
  };

  if (editId) {
    const idx = DB.customers.findIndex(c => c.CustomerID === editId);
    if (idx > -1) DB.customers[idx] = customer;
  } else {
    DB.customers.push(customer);
  }

  saveToLocalStorage();
  closeModal();
  showToast(editId ? 'Customer updated' : 'Customer added', 'success');
  await writeRow('customers', customer);
  renderCustomers();
}

async function deleteCustomer() {
  const editId = document.getElementById('editCustomerId').value;
  if (!editId) return;
  const inUse = DB.orders.some(o => o.CustomerID === editId);
  if (inUse) { showToast('Cannot delete — customer has existing orders', 'error'); return; }
  if (!confirm('Delete this customer? This cannot be undone.')) return;
  DB.customers = DB.customers.filter(c => c.CustomerID !== editId);
  saveToLocalStorage();
  closeModal();
  showToast('Customer deleted', 'success');
  await writeRow('customers', { CustomerID: editId, _delete: true });
  renderCustomers();
}

// ── CUSTOMER MAP LOCATION PICKER ─────────────────────────────────────────────
let _custMiniMap = null;
let _custMiniPin = null;

function updateCustomerMapStatus(lat, lng) {
  const statusEl = document.getElementById('cMapStatus');
  if (!statusEl) return;
  if (lat && lng) {
    statusEl.textContent = `📍 ${parseFloat(lat).toFixed(5)}, ${parseFloat(lng).toFixed(5)}`;
    statusEl.style.color = 'var(--accent2)';
  } else {
    statusEl.textContent = 'No pin set — will geocode from address';
    statusEl.style.color = 'var(--text-sub)';
  }
}

function resetCustomerMiniMap() {
  if (_custMiniMap) { _custMiniMap.remove(); _custMiniMap = null; _custMiniPin = null; }
  document.getElementById('cMiniMapWrap').style.display = 'none';
  updateCustomerMapStatus('', '');
}

async function openCustomerMiniMap() {
  const wrap = document.getElementById('cMiniMapWrap');
  wrap.style.display = 'block';

  // Give DOM time to paint the container before init
  await new Promise(r => setTimeout(r, 80));

  const existLat = parseFloat(document.getElementById('cMapLat').value);
  const existLng = parseFloat(document.getElementById('cMapLng').value);

  // Try to get initial center: saved coords → geocode address → IL default
  let centerLat = !isNaN(existLat) ? existLat : null;
  let centerLng = !isNaN(existLng) ? existLng : null;

  if (!centerLat) {
    const addr = [
      document.getElementById('cAddress').value,
      document.getElementById('cCity').value,
      document.getElementById('cState').value
    ].filter(Boolean).join(', ');

    if (addr) {
      const geo = await GeoUtils.geocodeAddress(addr);
      if (geo) { centerLat = geo.lat; centerLng = geo.lng; }
    }
    if (!centerLat) { centerLat = 39.17; centerLng = -90.10; } // Medora IL default
  }

  if (_custMiniMap) { _custMiniMap.remove(); _custMiniMap = null; _custMiniPin = null; }

  _custMiniMap = L.map('cMiniMap', { zoomControl: true }).setView([centerLat, centerLng], 13);
  L.tileLayer('https://server.arcgisonline.com/ArcGIS/rest/services/World_Imagery/MapServer/tile/{z}/{y}/{x}',
    { attribution: 'Imagery © Esri', maxZoom: 19 }).addTo(_custMiniMap);
  L.tileLayer('https://server.arcgisonline.com/ArcGIS/rest/services/Reference/World_Transportation/MapServer/tile/{z}/{y}/{x}',
    { maxZoom: 19, opacity: 0.7 }).addTo(_custMiniMap);

  // Place pin if coords already set
  if (!isNaN(existLat) && !isNaN(existLng)) {
    _custMiniPin = L.marker([existLat, existLng], { draggable: true }).addTo(_custMiniMap);
    _custMiniPin.on('dragend', onCustPinMoved);
  }

  // Click map to place/move pin
  _custMiniMap.on('click', e => {
    if (_custMiniPin) _custMiniMap.removeLayer(_custMiniPin);
    _custMiniPin = L.marker(e.latlng, { draggable: true }).addTo(_custMiniMap);
    _custMiniPin.on('dragend', onCustPinMoved);
    setCustPinCoords(e.latlng.lat, e.latlng.lng);
  });

  setTimeout(() => _custMiniMap.invalidateSize(), 150);

  // Show hint
  document.getElementById('cMapHint').style.display = 'block';
}

function onCustPinMoved(e) {
  const ll = e.target.getLatLng();
  setCustPinCoords(ll.lat, ll.lng);
}

function setCustPinCoords(lat, lng) {
  document.getElementById('cMapLat').value = lat.toFixed(6);
  document.getElementById('cMapLng').value = lng.toFixed(6);
  updateCustomerMapStatus(lat.toFixed(6), lng.toFixed(6));
}

function clearCustPin() {
  if (_custMiniPin && _custMiniMap) _custMiniMap.removeLayer(_custMiniPin);
  _custMiniPin = null;
  document.getElementById('cMapLat').value = '';
  document.getElementById('cMapLng').value = '';
  updateCustomerMapStatus('', '');
}
function prodFilterState() {
  let s = {};
  try { s = JSON.parse(localStorage.getItem('br_prod_filters') || '{}'); } catch (e) {}
  return Object.assign({ pq: '', pcat: '', pstat: 'Yes', psort: 'cat', mq: '', mseason: '', mcrop: '', mprog: '', mstat: 'Yes', mfav: false }, s);
}
function saveProdFilters() {
  const g = id => document.getElementById(id);
  const s = {
    pq: g('pfSearch')?.value || '', pcat: g('pfCategory')?.value || '', pstat: g('pfStatus')?.value ?? 'Yes', psort: g('pfSort')?.value || 'cat',
    mq: g('mfSearch')?.value || '', mseason: g('mfSeason')?.value || '', mcrop: g('mfCrop')?.value || '', mprog: g('mfProgram')?.value || '',
    mstat: g('mfStatus')?.value ?? 'Yes', mfav: !!g('mfFav')?.checked,
  };
  try { localStorage.setItem('br_prod_filters', JSON.stringify(s)); } catch (e) {}
  return s;
}
function fillSelect(id, values, allLabel, current) {
  const el = document.getElementById(id);
  if (!el) return;
  el.innerHTML = `<option value="">${allLabel}</option>` + values.map(v => `<option value="${v}">${v}</option>`).join('');
  el.value = values.includes(current) ? current : '';
}
function renderProducts() {
  const s = prodFilterState();
  const uniq = arr => [...new Set(arr.filter(Boolean).map(String))].sort();
  fillSelect('pfCategory', uniq(DB.products.map(p => p.Category)), 'All categories', s.pcat);
  fillSelect('mfSeason', uniq(DB.templates.map(t => t.Season)).reverse(), 'All seasons', s.mseason);
  fillSelect('mfCrop', uniq(DB.templates.map(t => t.CropType)), 'All crops', s.mcrop);
  fillSelect('mfProgram', uniq(DB.templates.map(t => t.Program)), 'All programs', s.mprog);
  const set = (id, v) => { const e = document.getElementById(id); if (e) { if (e.type === 'checkbox') e.checked = !!v; else e.value = v; } };
  set('pfSearch', s.pq); set('pfStatus', s.pstat); set('pfSort', s.psort);
  set('mfSearch', s.mq); set('mfStatus', s.mstat); set('mfFav', s.mfav);
  renderProductList(); renderMixList();
}
function renderProductList() {
  const s = saveProdFilters();
  const q = s.pq.toLowerCase().trim();
  let list = DB.products.filter(p =>
    (!s.pstat || (s.pstat === 'No' ? p.Active === 'No' : p.Active !== 'No')) &&
    (!s.pcat || p.Category === s.pcat) &&
    (!q || [p.ProductName, p.Manufacturer, p.Category, p.Notes].join(' ').toLowerCase().includes(q)));
  const byName = (a, b) => (a.ProductName || '').localeCompare(b.ProductName || '');
  if (s.psort === 'name') list.sort(byName);
  else if (s.psort === 'price') list.sort((a, b) => (parseFloat(b.CostPerUnit) || 0) - (parseFloat(a.CostPerUnit) || 0));
  else list.sort((a, b) => (a.Category || 'zz').localeCompare(b.Category || 'zz') || byName(a, b));
  const cnt = document.getElementById('pfCount');
  if (cnt) cnt.textContent = `${list.length} of ${DB.products.length}`;
  const money3 = v => (v !== '' && v !== undefined && v !== null && !isNaN(parseFloat(v))) ? '$' + parseFloat(v).toFixed(3) : '';
  document.getElementById('productsList').innerHTML = list.length ?
    `<div class="table-scroll"><table class="product-table">
      <thead><tr><th>Product</th><th>Category</th><th>Unit</th><th>Base/Unit</th><th>Markup</th><th>Price/Unit</th><th>REI (hrs)</th><th>PHI (days)</th><th>Notes</th></tr></thead>
      <tbody>${list.map(p => `
        <tr onclick="editProduct('${p.ProductID}')" style="cursor:pointer${p.Active === 'No' ? ';opacity:0.5' : ''}" title="Click to edit">
          <td><strong>${p.ProductName}</strong>${p.Manufacturer ? `<div style="font-size:0.72rem;color:var(--text-sub)">${p.Manufacturer}</div>` : ''}</td>
          <td>${p.Category || ''}</td>
          <td class="mono">${p.Unit}</td>
          <td class="mono">${money3(p.BaseCostPerUnit)}</td>
          <td class="mono">${p.MarkupPct !== '' && p.MarkupPct !== undefined ? p.MarkupPct + '%' : ''}</td>
          <td class="mono">$${parseFloat(p.CostPerUnit||0).toFixed(3)}</td>
          <td class="mono">${p.REI_Hours}</td>
          <td class="mono">${p.PHI_Days}</td>
          <td style="color:var(--text-sub)">${p.Notes}</td>
        </tr>`).join('')}
      </tbody>
    </table></div>
    <div class="prod-cards">${list.map(p => `
      <div class="prod-card${p.Active === 'No' ? ' inactive' : ''}" onclick="editProduct('${p.ProductID}')">
        <div class="pc-main"><strong>${p.ProductName}</strong><span class="mono">$${parseFloat(p.CostPerUnit||0).toFixed(2)}/${p.Unit}</span></div>
        <div class="pc-sub">${[p.Category, p.Manufacturer, money3(p.BaseCostPerUnit) ? 'cost ' + money3(p.BaseCostPerUnit) : '', p.MarkupPct !== '' && p.MarkupPct !== undefined ? p.MarkupPct + '% markup' : '', p.Active === 'No' ? 'Inactive' : ''].filter(Boolean).join(' · ')}</div>
      </div>`).join('')}</div>` :
    `<div class="empty-state">${DB.products.length ? 'No products match these filters' : 'No products loaded'}</div>`;
}
function renderMixList() {
  const s = saveProdFilters();
  const q = s.mq.toLowerCase().trim();
  const pool = DB.templates.filter(t =>
    (!s.mstat || (s.mstat === 'No' ? t.Active !== 'Yes' : t.Active === 'Yes')) &&
    (!s.mseason || String(t.Season || '') === s.mseason) &&
    (!s.mcrop || t.CropType === s.mcrop) &&
    (!s.mprog || t.Program === s.mprog) &&
    (!s.mfav || t.Favorite === 'Yes') &&
    (!q || (t.TemplateName || '').toLowerCase().includes(q) ||
      DB.templateProds.some(l => l.TemplateID === t.TemplateID && (l.ProductName || '').toLowerCase().includes(q))));
  // same order as the pickers: favorites, current season, program, option
  const order = new Map(sortedTemplates().map((t, i) => [t.TemplateID, i]));
  pool.sort((a, b) => (order.has(a.TemplateID) ? order.get(a.TemplateID) : 1e6) - (order.has(b.TemplateID) ? order.get(b.TemplateID) : 1e6) || (a.TemplateName || '').localeCompare(b.TemplateName || ''));
  const cnt = document.getElementById('mfCount');
  if (cnt) cnt.textContent = `${pool.length} of ${DB.templates.length}`;
  document.getElementById('mixesList').innerHTML = pool.length ?
    pool.map(t => {
      const prods = DB.templateProds.filter(p => p.TemplateID === t.TemplateID);
      const cpa   = templateCostPerAcre(t.TemplateID);
      return `<div class="mix-card">
        <div class="mix-header" onclick="editMix('${t.TemplateID}')">
          <div style="min-width:0">
            <div class="mix-name">${t.TemplateName}</div>
            <div class="mix-crop">${t.Favorite === 'Yes' ? '★ ' : ''}${[t.Season, t.Program].filter(Boolean).join(' · ')}${t.Season || t.Program ? ' · ' : ''}${t.CropType} · ${t.SprayRate || AppSettings.defaultSprayRate} gal/ac · ${prods.length} product${prods.length !== 1 ? 's' : ''} · $${cpa.sell.toFixed(2)}/ac chem · tap to edit</div>
          </div>
          <span class="badge ${t.Active === 'Yes' ? 'badge-completed' : 'badge-open'}">${t.Active === 'Yes' ? 'Active' : 'Inactive'}</span>
        </div>
        <div class="mix-body">
          <table class="chem-table">
            <thead><tr><th>Product</th><th>Rate</th><th>Unit</th><th>Supplied By</th></tr></thead>
            <tbody>${prods.map(p => `
              <tr><td>${p.ProductName}</td><td>${p.RatePerAcre}${isPer100(p) ? ' /100 gal' : ''}</td><td>${p.Unit}</td><td>${p.SuppliedBy}</td></tr>
            `).join('')}</tbody>
          </table>
          ${t.Description ? `<p style="color:var(--text-sub);font-size:0.8rem;margin-top:0.75rem">${t.Description}</p>` : ''}
        </div>
      </div>`;
    }).join('') :
    `<div class="empty-state">${DB.templates.length ? 'No mix templates match these filters' : 'No mix templates loaded'}</div>`;
}

// ── PRODUCT MODAL ─────────────────────────────────────────────────────────────
function showNewProductModal() {
  document.getElementById('editProductId').value = '';
  document.getElementById('productModalTitle').textContent = 'New Product';
  ['pName','pManufacturer','pCostPerUnit','pREI','pPHI','pNotes','pBaseCost','pMarkup','pPackageSize'].forEach(id => {
    const el = document.getElementById(id); if (el) el.value = '';
  });
  document.getElementById('pUnit').value = 'fl oz';
  fillProductCategoryOptions('');
  const pa = document.getElementById('pActive'); if (pa) pa.value = 'Yes';
  updateProductPricePreview();
  document.getElementById('btnDeleteProduct').style.display = 'none';
  openModal('productModal');
}

function editProduct(productId) {
  const p = DB.products.find(x => x.ProductID === productId);
  if (!p) return;
  document.getElementById('editProductId').value    = p.ProductID;
  document.getElementById('productModalTitle').textContent = 'Edit Product';
  document.getElementById('pName').value            = p.ProductName;
  document.getElementById('pManufacturer').value    = p.Manufacturer;
  document.getElementById('pUnit').value            = p.Unit;
  document.getElementById('pCostPerUnit').value     = p.CostPerUnit;
  document.getElementById('pREI').value             = p.REI_Hours;
  document.getElementById('pPHI').value             = p.PHI_Days;
  document.getElementById('pNotes').value           = p.Notes;
  fillProductCategoryOptions(p.Category || '');
  document.getElementById('pBaseCost').value        = p.BaseCostPerUnit || '';
  document.getElementById('pMarkup').value          = p.MarkupPct || '';
  document.getElementById('pPackageSize').value     = p.PackageSize || '';
  document.getElementById('pActive').value          = p.Active === 'No' ? 'No' : 'Yes';
  updateProductPricePreview();
  document.getElementById('btnDeleteProduct').style.display = '';
  openModal('productModal');
}

async function saveProduct() {
  const name = document.getElementById('pName').value.trim();
  if (!name) { showToast('Product name is required', 'error'); return; }

  const editId = document.getElementById('editProductId').value;
  const prev   = editId ? (DB.products.find(p => p.ProductID === editId) || {}) : {};
  const baseIn = document.getElementById('pBaseCost').value.trim();
  const mkIn   = document.getElementById('pMarkup').value.trim();
  const sell   = baseIn !== '' ? sellFromBase(baseIn, mkIn) : parseFloat(document.getElementById('pCostPerUnit').value || 0);
  const product = {
    ...prev,
    ProductID:    editId || nextId('PROD', DB.products.map(p => p.ProductID)),
    ProductName:  name,
    Manufacturer: document.getElementById('pManufacturer').value.trim(),
    Unit:         document.getElementById('pUnit').value,
    CostPerUnit:  sell,
    REI_Hours:    document.getElementById('pREI').value.trim(),
    PHI_Days:     document.getElementById('pPHI').value.trim(),
    Notes:        document.getElementById('pNotes').value.trim(),
    Category:     document.getElementById('pCategory').value,
    BaseCostPerUnit: baseIn,
    MarkupPct:    mkIn,
    PackageSize:  document.getElementById('pPackageSize').value.trim(),
    PackageUnit:  document.getElementById('pPackageSize').value.trim() ? 'gal' : (prev.PackageUnit || ''),
    Season:       prev.Season || String(AppParams.currentSeason || ''),
    Active:       document.getElementById('pActive').value,
  };

  // Write first, then reflect in the UI
  const btn = document.getElementById('btnSaveProduct');
  if (btn) { btn.disabled = true; btn.dataset.t = btn.textContent; btn.textContent = 'Saving…'; }
  try {
    await writeRow('products', product);
  } catch (e) {
    showToast('Save failed — check connection and try again', 'error');
    if (btn) { btn.disabled = false; btn.textContent = btn.dataset.t || 'Save'; }
    return;
  }
  if (btn) { btn.disabled = false; btn.textContent = btn.dataset.t || 'Save'; }
  if (editId) {
    const idx = DB.products.findIndex(p => p.ProductID === editId);
    if (idx > -1) DB.products[idx] = product;
  } else {
    DB.products.push(product);
  }
  saveToLocalStorage();
  closeModal();
  showToast(editId ? 'Product updated' : 'Product added', 'success');
  renderProducts();
}

function fillProductCategoryOptions(selected) {
  const sel = document.getElementById('pCategory');
  if (!sel) return;
  sel.innerHTML = ['', ...(AppParams.productCategories || [])].map(c =>
    `<option value="${c}" ${c === selected ? 'selected' : ''}>${c || '—'}</option>`).join('');
}

function updateProductPricePreview() {
  const base = document.getElementById('pBaseCost')?.value.trim();
  const mk   = document.getElementById('pMarkup')?.value.trim();
  const cost = document.getElementById('pCostPerUnit');
  const hint = document.getElementById('pPriceHint');
  if (!cost) return;
  if (base !== '' && base !== undefined) {
    cost.value = sellFromBase(base, mk);
    cost.readOnly = true;
    if (hint) hint.textContent = `Base × (1 + ${mk !== '' ? mk : AppParams.defaultMarkupPct}% markup)`;
  } else {
    cost.readOnly = false;
    if (hint) hint.textContent = 'Enter a base cost to calculate price from markup';
  }
}

async function deleteProduct() {
  const editId = document.getElementById('editProductId').value;
  if (!editId) return;
  const inUse = DB.orderProds.some(p => p.ProductID === editId) ||
                DB.templateProds.some(p => p.ProductID === editId);
  if (inUse) { showToast('Cannot delete — product is used in orders or templates', 'error'); return; }
  if (!confirm('Delete this product? This cannot be undone.')) return;
  DB.products = DB.products.filter(p => p.ProductID !== editId);
  saveToLocalStorage();
  closeModal();
  showToast('Product deleted', 'success');
  await writeRow('products', { ProductID: editId, _delete: true });
  renderProducts();
}

// ── MIX TEMPLATE MODAL ────────────────────────────────────────────────────────
function showNewMixModal() {
  document.getElementById('editMixId').value = '';
  document.getElementById('mixModalTitle').textContent = 'New Mix Template';
  ['mName','mDescription'].forEach(id => document.getElementById(id).value = '');
  document.getElementById('mActive').value = 'Yes';
  document.getElementById('mSprayRate').value = AppSettings.defaultSprayRate || 2;
  document.getElementById('mSeason').value  = AppParams.currentSeason || '';
  document.getElementById('mProgram').value = '';
  document.getElementById('mFavorite').checked = false;
  document.getElementById('mixChemLines').innerHTML = '';
  document.getElementById('btnDeleteMix').style.display = 'none';
  fillProgramList();
  // Populate crop type from AppParams
  const cropSel = document.getElementById('mCropType');
  if (cropSel) cropSel.innerHTML = ['General', ...AppParams.crops].map(c => `<option>${c}</option>`).join('');
  openModal('mixModal');
}

function editMix(templateId) {
  const t = DB.templates.find(x => x.TemplateID === templateId);
  if (!t) return;
  document.getElementById('editMixId').value          = t.TemplateID;
  document.getElementById('mixModalTitle').textContent = 'Edit Mix Template';
  document.getElementById('mName').value              = t.TemplateName;
  const cropSelE = document.getElementById('mCropType');
  if (cropSelE) cropSelE.innerHTML = ['General', ...AppParams.crops].map(c => `<option>${c}</option>`).join('');
  document.getElementById('mCropType').value          = t.CropType;
  document.getElementById('mActive').value            = t.Active;
  document.getElementById('mDescription').value       = t.Description;
  document.getElementById('mSprayRate').value         = t.SprayRate || AppSettings.defaultSprayRate || 2;
  document.getElementById('mSeason').value            = t.Season || '';
  document.getElementById('mProgram').value           = t.Program || '';
  document.getElementById('mFavorite').checked        = t.Favorite === 'Yes';
  document.getElementById('btnDeleteMix').style.display = '';

  // Load existing chemicals
  fillProgramList();
  const prods = DB.templateProds.filter(p => p.TemplateID === templateId);
  document.getElementById('mixChemLines').innerHTML = '';
  prods.forEach(p => addMixChemLine(p));

  openModal('mixModal');
}

function addMixChemLine(prefill) {
  const container = document.getElementById('mixChemLines');
  const div = document.createElement('div');
  div.className = 'chem-line';
  const prodOptions = DB.products.map(p =>
    `<option value="${p.ProductID}" data-unit="${p.Unit}" ${prefill?.ProductID === p.ProductID ? 'selected' : ''}>${p.ProductName}</option>`
  ).join('');

  const unitOptions = ['fl oz','pt','qt','gal','lb','oz (wt)'].map(u =>
    `<option value="${u}" ${(prefill?.Unit || 'fl oz') === u ? 'selected' : ''}>${u}</option>`
  ).join('');

  div.innerHTML = `
    <div class="form-group" style="margin:0">
      <label class="form-label">Product</label>
      <select class="form-input" onchange="this.closest('.chem-line').querySelector('.unit-field').value = this.options[this.selectedIndex].dataset.unit || 'fl oz'">
        ${prodOptions}
      </select>
    </div>
    <div class="form-group" style="margin:0">
      <label class="form-label">Rate/Ac</label>
      <input class="form-input" type="number" step="0.01" value="${prefill?.RatePerAcre||''}" placeholder="0">
    </div>
    <div class="form-group" style="margin:0">
      <label class="form-label">Unit</label>
      <select class="form-input unit-field">
        ${unitOptions}
      </select>
    </div>
    <div class="form-group" style="margin:0">
      <label class="form-label">By</label>
      <select class="form-input">
        <option ${prefill?.SuppliedBy==='Me'||!prefill?'selected':''}>Me</option>
        <option ${prefill?.SuppliedBy==='Customer'?'selected':''}>Customer</option>
      </select>
    </div>
    <div class="form-group" style="margin:0">
      <label class="form-label">Basis</label>
      <select class="form-input rate-basis">
        <option value="" ${!isPer100(prefill) ? 'selected' : ''}>per acre</option>
        <option value="per 100 gal" ${isPer100(prefill) ? 'selected' : ''}>per 100 gal</option>
      </select>
    </div>
    <button class="chem-line-remove" onclick="this.parentElement.remove()">×</button>
  `;
  container.appendChild(div);
}

async function saveMix() {
  const name = document.getElementById('mName').value.trim();
  if (!name) { showToast('Template name is required', 'error'); return; }

  const editId = document.getElementById('editMixId').value;
  const templateId = editId || nextId('TMPL', DB.templates.map(t => t.TemplateID));

  const prevT = editId ? (DB.templates.find(t => t.TemplateID === editId) || {}) : {};
  const template = {
    ...prevT,
    Season:       document.getElementById('mSeason').value.trim(),
    Program:      document.getElementById('mProgram').value.trim(),
    Favorite:     document.getElementById('mFavorite').checked ? 'Yes' : '',
    TemplateID:   templateId,
    TemplateName: name,
    CropType:     document.getElementById('mCropType').value,
    SprayRate:    parseFloat(document.getElementById('mSprayRate')?.value) || AppSettings.defaultSprayRate || 2,
    Active:       document.getElementById('mActive').value,
    Description:  document.getElementById('mDescription').value.trim(),
  };

  // Gather chemical lines — reuse existing LineIDs when editing to avoid duplicates
  const existingLines = editId ? DB.templateProds.filter(p => p.TemplateID === editId) : [];
  // Track IDs as we assign them so multiple new lines in the same save don't collide
  const reservedLineIds = DB.templateProds.map(p => p.LineID);
  const lines = [...document.getElementById('mixChemLines').querySelectorAll('.chem-line')].map((line, i) => {
    const selects = line.querySelectorAll('select');
    const inputs  = line.querySelectorAll('input');
    const prodId  = selects[0].value;
    const prod    = DB.products.find(p => p.ProductID === prodId);
    // Reuse LineID if this product already existed in the template
    const existing = existingLines.find(e => e.ProductID === prodId);
    let lineId;
    if (existing) {
      lineId = existing.LineID;
    } else {
      lineId = nextId('MTP', reservedLineIds);
      reservedLineIds.push(lineId); // reserve so the next new line in this batch gets a distinct ID
    }
    return {
      LineID:      lineId,
      TemplateID:  templateId,
      ProductID:   prodId,
      ProductName: prod?.ProductName || '',
      RatePerAcre: parseFloat(inputs[0].value || 0),
      Unit:        selects[1].value,
      SuppliedBy:  selects[2].value,
      Notes:       existing?.Notes && !/^Base: \$/.test(existing.Notes) ? existing.Notes : '',
      RateBasis:   line.querySelector('.rate-basis')?.value || '',
    };
  });
  // Lines removed in the editor must also be removed from the sheet
  const keptIds = new Set(lines.map(l => l.LineID));
  const removedLines = existingLines.filter(e => !keptIds.has(e.LineID));

  const saveBtn = document.getElementById('btnSaveMix');
  const origBtnText = saveBtn ? saveBtn.textContent : '';
  if (saveBtn) { saveBtn.disabled = true; saveBtn.textContent = 'Saving…'; }

  // ── Write to the sheet FIRST — only reflect success in the UI once confirmed ──
  try {
    await writeRow('templates', template);
    for (const line of lines) await writeRow('templateProds', line);
    for (const gone of removedLines) await writeRow('templateProds', { LineID: gone.LineID, _delete: true });
  } catch (e) {
    console.warn('Template save failed:', e.message);
    showToast('Save failed — check connection and try again', 'error');
    if (saveBtn) { saveBtn.disabled = false; saveBtn.textContent = origBtnText || 'Save Template'; }
    return;
  }

  if (editId) {
    const idx = DB.templates.findIndex(t => t.TemplateID === editId);
    if (idx > -1) DB.templates[idx] = template;
    // Remove old template product lines
    DB.templateProds = DB.templateProds.filter(p => p.TemplateID !== editId);
  } else {
    DB.templates.push(template);
  }

  DB.templateProds.push(...lines);
  saveToLocalStorage();
  if (saveBtn) { saveBtn.disabled = false; saveBtn.textContent = origBtnText || 'Save Template'; }
  closeModal();
  showToast(editId ? 'Template updated' : 'Template added', 'success');
  renderProducts();
}

async function deleteMix() {
  const editId = document.getElementById('editMixId').value;
  if (!editId) return;
  if (!confirm('Delete this mix template? This cannot be undone.')) return;
  const lineIds = DB.templateProds.filter(p => p.TemplateID === editId).map(p => p.LineID);
  try {
    for (const id of lineIds) await writeRow('templateProds', { LineID: id, _delete: true });
    await writeRow('templates', { TemplateID: editId, _delete: true });
  } catch (e) {
    showToast('Delete failed — check connection and try again', 'error');
    return;
  }
  DB.templates     = DB.templates.filter(t => t.TemplateID !== editId);
  DB.templateProds = DB.templateProds.filter(p => p.TemplateID !== editId);
  saveToLocalStorage();
  closeModal();
  showToast('Template deleted', 'success');
  renderProducts();
}

function switchTab(tab, el) {
  document.querySelectorAll('.tab').forEach(t => t.classList.remove('active'));
  document.querySelectorAll('.tab-content').forEach(t => t.classList.remove('active'));
  el.classList.add('active');
  document.getElementById('tab-' + tab).classList.add('active');
}


// ── FIELDS ───────────────────────────────────────────────────────────────────
let orderFieldsSelected = []; // fields staged in the order modal
let billableAcresTouched = false; // true once the user manually edits Billable Acres for this order

function renderFields() {
  const search  = (document.getElementById('fieldSearch')?.value || '').toLowerCase();
  const custFil = document.getElementById('filterFieldCustomer')?.value || '';
  const actFil  = document.getElementById('filterFieldActive')?.value;

  // Populate customer filter
  const custSel = document.getElementById('filterFieldCustomer');
  if (custSel && custSel.options.length <= 1) {
    DB.customers.forEach(c => {
      const o = document.createElement('option');
      o.value = c.CustomerID; o.textContent = c.Name;
      custSel.appendChild(o);
    });
  }

  const filtered = DB.fields.filter(f => {
    const matchSearch = !search || f.FieldName.toLowerCase().includes(search) || f.CustomerName.toLowerCase().includes(search);
    const matchCust   = !custFil || f.CustomerID === custFil;
    const matchActive = actFil === '' || f.Active === actFil;
    return matchSearch && matchCust && matchActive;
  }).sort((a, b) => a.CustomerName.localeCompare(b.CustomerName) || a.FieldName.localeCompare(b.FieldName));

  const el = document.getElementById('fieldsList');
  if (!el) return;
  if (!filtered.length) { el.innerHTML = '<div class="empty-state">No fields found</div>'; return; }

  // Group by customer
  const grouped = {};
  filtered.forEach(f => {
    if (!grouped[f.CustomerName]) grouped[f.CustomerName] = [];
    grouped[f.CustomerName].push(f);
  });

  el.innerHTML = Object.entries(grouped).map(([custName, fields]) => `
    <div class="field-customer-group">
      <div class="field-customer-header">${custName}</div>
      ${fields.map(f => `
        <div class="field-card" onclick="showEditFieldModal('${f.FieldID}')">
          <div class="field-card-main">
            <span class="field-card-name">${f.FieldName}</span>
            ${f.Active === 'No' ? '<span class="badge badge-inactive">Inactive</span>' : ''}
          </div>
          <div class="field-card-meta">
            ${f.Acres ? parseFloat(f.Acres).toFixed(1) + ' ac' : 'Acres TBD'}
            ${f.CentroidLat ? ' · ' + parseFloat(f.CentroidLat).toFixed(4) + ', ' + parseFloat(f.CentroidLng).toFixed(4) : ''}
          </div>
        </div>
      `).join('')}
    </div>
  `).join('');
}

function filterFields() { renderFields(); }

function showNewFieldModal(presetCustomerId) {
  document.getElementById('fieldModalTitle').textContent = 'New Field';
  document.getElementById('editFieldId').value = '';
  document.getElementById('fFieldName').value = '';
  document.getElementById('fFieldAcres').value = '';
  document.getElementById('fFieldLat').value = '';
  document.getElementById('fFieldLng').value = '';
  document.getElementById('fFieldNotes').value = '';
  document.getElementById('fFieldActive').value = 'Yes';
  document.getElementById('btnDeleteField').style.display = 'none';
  // Ensure KML hidden input exists and is cleared
  let kmlNew = document.getElementById('fFieldKML');
  if (!kmlNew) {
    kmlNew = document.createElement('input');
    kmlNew.type = 'hidden'; kmlNew.id = 'fFieldKML';
    document.getElementById('fieldModal').appendChild(kmlNew);
  }
  kmlNew.value = '';
  const prevNew = document.getElementById('fieldPolygonPreview');
  if (prevNew) prevNew.innerHTML = '';

  // Populate customer dropdown
  const sel = document.getElementById('fFieldCustomer');
  sel.innerHTML = '<option value="">— Select customer —</option>';
  DB.customers.forEach(c => {
    const o = document.createElement('option');
    o.value = c.CustomerID; o.textContent = c.Name;
    if (c.CustomerID === presetCustomerId) o.selected = true;
    sel.appendChild(o);
  });

  openModal('fieldModal');
}

function showEditFieldModal(fieldId) {
  const f = DB.fields.find(x => x.FieldID === fieldId);
  if (!f) return;
  document.getElementById('fieldModalTitle').textContent = 'Edit Field';
  document.getElementById('editFieldId').value = f.FieldID;
  document.getElementById('fFieldName').value = f.FieldName;
  document.getElementById('fFieldAcres').value = f.Acres;
  document.getElementById('fFieldLat').value = f.CentroidLat;
  document.getElementById('fFieldLng').value = f.CentroidLng;
  document.getElementById('fFieldNotes').value = f.Notes;
  document.getElementById('fFieldActive').value = f.Active || 'Yes';
  document.getElementById('btnDeleteField').style.display = 'inline-flex';

  const sel = document.getElementById('fFieldCustomer');
  sel.innerHTML = '';
  DB.customers.forEach(c => {
    const o = document.createElement('option');
    o.value = c.CustomerID; o.textContent = c.Name;
    if (c.CustomerID === f.CustomerID) o.selected = true;
    sel.appendChild(o);
  });

  // Ensure fFieldKML hidden input exists and is populated
  let kmlHidden = document.getElementById('fFieldKML');
  if (!kmlHidden) {
    kmlHidden = document.createElement('input');
    kmlHidden.type = 'hidden';
    kmlHidden.id   = 'fFieldKML';
    document.getElementById('fieldModal').appendChild(kmlHidden);
  }
  kmlHidden.value = f.PolygonKML || '';

  // Reload polygon preview from stored KML
  const preview = document.getElementById('fieldPolygonPreview');
  if (preview) {
    if (f.PolygonKML) {
      preview.innerHTML = GeoUtils.polygonToSVGFromKML(f.PolygonKML, { height: 120 }) || '';
    } else {
      preview.innerHTML = '';
    }
  }
  openModal('fieldModal');
}

async function saveField() {
  const custId   = document.getElementById('fFieldCustomer').value;
  const custName = document.getElementById('fFieldCustomer').selectedOptions[0]?.text || '';
  const name     = document.getElementById('fFieldName').value.trim();
  const editId   = document.getElementById('editFieldId').value;

  if (!custId) { showToast('Please select a customer', 'error'); return; }
  if (!name)   { showToast('Field name is required', 'error'); return; }

  const fieldId = editId || nextId('FLD', DB.fields.map(f => f.FieldID));
  const field = {
    FieldID: fieldId, CustomerID: custId, CustomerName: custName,
    FieldName: name,
    Acres: document.getElementById('fFieldAcres').value || '',
    CentroidLat: document.getElementById('fFieldLat').value || '',
    CentroidLng: document.getElementById('fFieldLng').value || '',
    PolygonKML: document.getElementById('fFieldKML')?.value || (editId ? (DB.fields.find(f => f.FieldID === editId)?.PolygonKML || '') : ''),
    CLU_TractID: '', CLU_FarmNum: '',
    Active: document.getElementById('fFieldActive').value,
    Notes: document.getElementById('fFieldNotes').value
  };

  const idx = DB.fields.findIndex(f => f.FieldID === fieldId);
  if (idx > -1) DB.fields[idx] = field; else DB.fields.push(field);
  await writeRow('fields', field);
  saveToLocalStorage();
  closeModal();
  renderFields();
  showToast(editId ? 'Field updated' : 'Field created', 'success');

  // If field picker is open, refresh it
  if (document.getElementById('fieldPickerModal')?.classList.contains('active')) {
    const custFilter = document.getElementById('fCustomer')?.value;
    renderFieldPicker(custFilter);
  }
}

async function deleteField() {
  const fieldId = document.getElementById('editFieldId').value;
  const inUse   = DB.orderFields.some(f => f.FieldID === fieldId);
  if (inUse) { showToast('Field is used in orders — set Inactive instead', 'error'); return; }
  if (!confirm('Delete this field permanently?')) return;
  DB.fields = DB.fields.filter(f => f.FieldID !== fieldId);
  await writeRow('fields', { FieldID: fieldId, _delete: true });
  saveToLocalStorage();
  closeModal();
  renderFields();
  showToast('Field deleted', 'success');
}

// ── FIELD PICKER (in order modal) ────────────────────────────────────────────
function loadCustomerFields() {
  // Reset field selection when customer changes
  orderFieldsSelected = [];
  renderOrderFieldsList();
}

function showFieldPicker() {
  const custId = document.getElementById('fCustomer').value;
  if (!custId) { showToast('Select a customer first', 'error'); return; }
  const custName = document.getElementById('fCustomer').selectedOptions[0]?.text || '';
  document.getElementById('fieldPickerCustomerName').textContent = custName + ' — select one or more fields';
  renderFieldPicker(custId);
  document.getElementById('modalOverlay').classList.add('active');
  document.getElementById('fieldPickerModal').classList.add('active');
}

function renderFieldPicker(custId) {
  const fields = DB.fields.filter(f => f.CustomerID === custId && f.Active !== 'No');
  const alreadySelected = new Set(orderFieldsSelected.map(f => f.FieldID));
  const el = document.getElementById('fieldPickerList');
  if (!fields.length) {
    el.innerHTML = '<div class="empty-state">No fields for this customer yet</div>';
    return;
  }
  el.innerHTML = fields.map(f => `
    <label class="field-picker-item ${alreadySelected.has(f.FieldID) ? 'already-added' : ''}">
      <input type="checkbox" value="${f.FieldID}" ${alreadySelected.has(f.FieldID) ? 'checked disabled' : ''}>
      <div class="field-picker-info">
        <span class="field-picker-name">${f.FieldName}</span>
        <span class="field-picker-acres">${f.Acres ? parseFloat(f.Acres).toFixed(1) + ' ac' : 'Acres TBD'}</span>
      </div>
    </label>
  `).join('');
}

function confirmFieldSelection() {
  const custId = document.getElementById('fCustomer').value;
  const checked = document.querySelectorAll('#fieldPickerList input[type=checkbox]:checked:not(:disabled)');
  checked.forEach(cb => {
    const field = DB.fields.find(f => f.FieldID === cb.value);
    if (field && !orderFieldsSelected.find(f => f.FieldID === field.FieldID)) {
      orderFieldsSelected.push(field);
    }
  });
  closeFieldPicker();
  renderOrderFieldsList();
}

function closeFieldPicker() {
  document.getElementById('fieldPickerModal').classList.remove('active');
  document.getElementById('modalOverlay').classList.remove('active');
}

function removeOrderField(fieldId) {
  orderFieldsSelected = orderFieldsSelected.filter(f => f.FieldID !== fieldId);
  renderOrderFieldsList();
}

function renderOrderFieldsList() {
  const el   = document.getElementById('orderFieldsList');
  const sumEl = document.getElementById('orderFieldsSummary');
  const acEl  = document.getElementById('orderFieldsAcres');
  if (!el) return;

  if (!orderFieldsSelected.length) {
    el.innerHTML = '<div class="empty-state" style="padding:0.5rem 0;font-size:0.8rem">No fields selected</div>';
    sumEl.style.display = 'none';
    return;
  }

  const total = orderFieldsSelected.reduce((s, f) => s + parseFloat(f.Acres || 0), 0);
  el.innerHTML = orderFieldsSelected.map(f => `
    <div class="order-field-chip">
      <span class="order-field-chip-name">${f.FieldName}</span>
      <span class="order-field-chip-acres">${f.Acres ? parseFloat(f.Acres).toFixed(1) + ' ac' : '—'}</span>
      <button class="order-field-chip-remove" onclick="removeOrderField('${f.FieldID}')">×</button>
    </div>
  `).join('');
  sumEl.style.display = 'block';
  acEl.textContent = total.toFixed(1) + ' ac total';

  // Update chem line acres
  document.querySelectorAll('.chem-acres').forEach(el => el.textContent = total.toFixed(1));

  // Keep Billable Acres in sync with field acres until the user overrides it
  if (!billableAcresTouched) {
    const bEl = document.getElementById('fBillableAcres');
    if (bEl) bEl.value = total.toFixed(1);
  }
}


// ── MAP INTEGRATION ───────────────────────────────────────────────────────────

function openMapForOrder() {
  const custId = document.getElementById('fCustomer').value;
  if (!custId) { showToast('Select a customer first', 'error'); return; }

  const cust = DB.customers.find(c => c.CustomerID === custId);
  const addr = cust ? [cust.Address, cust.City, cust.State].filter(Boolean).join(', ') : '';

  // Use saved map center coords if available — skips geocoding entirely
  let centerLat = cust?.MapCenterLat ? parseFloat(cust.MapCenterLat) : null;
  let centerLng = cust?.MapCenterLng ? parseFloat(cust.MapCenterLng) : null;
  if (isNaN(centerLat)) centerLat = null;
  if (orderFieldsSelected.length) {
    const pts = orderFieldsSelected.flatMap(f => {
      const field = DB.fields.find(x => x.FieldID === f.FieldID);
      return field?.CentroidLat ? [{ lat: parseFloat(field.CentroidLat), lng: parseFloat(field.CentroidLng) }] : [];
    });
    if (pts.length) {
      const ctr = GeoUtils.centroid(pts);
      centerLat = ctr.lat; centerLng = ctr.lng;
    }
  }

  // Build preselected list with points decoded from stored KML
  const preselected = orderFieldsSelected.map(f => {
    const field = DB.fields.find(x => x.FieldID === f.FieldID) || f;
    const kml   = field.PolygonKML || '';
    // Use primary ring for centroid/points, pass full KML for multi-polygon display
    const allRings = kml ? GeoUtils.parseKMLAllRings(kml) : [];
    const points   = allRings.length > 0 ? allRings[0] : null;
    return {
      id:        field.FieldID,
      fieldName: field.FieldName,
      acres:     field.Acres || '0',
      points,
      kml,
      fromDB:    true,
    };
  }).filter(f => f.points && f.points.length >= 3);

  // Load all customer fields with KML as background context
  const customerFields = DB.fields
    .filter(f => f.CustomerID === custId && f.PolygonKML && f.Active !== 'No')
    .map(f => {
      const points = GeoUtils.parsePolygon(f.PolygonKML);
      if (!points || points.length < 3) return null;
      return { id: f.FieldID, fieldName: f.FieldName, acres: f.Acres||'0', points, kml: f.PolygonKML, fromDB: true };
    }).filter(Boolean);

  MapModal.open({
    centerLat,
    centerLng,
    customerAddress: (!centerLat) ? addr : '',
    preselected,
    customerFields,
    onConfirm: async (mapFields) => {
      // Prompt for name on drawn/pasted fields before saving
      for (const mf of mapFields) {
        if ((mf.id.startsWith('DRAWN') || mf.id.startsWith('PASTE')) && !mf.fieldName) {
          const name = prompt(`Name this drawn field (${mf.acres} ac):`, 'New Field');
          mf.fieldName = name || ('Field-' + mf.id.slice(-4));
        }
      }
      await onMapFieldsConfirmed(mapFields, custId, cust?.Name || '');
    }
  });
}

async function onMapFieldsConfirmed(mapFields, custId, custName) {
  // mapFields: [{id, farmNum, acres, points, kml, centroid, fieldName, fromDB}]
  //
  // Strategy: if multiple NEW polygons are selected together, merge them into
  // ONE field record with a multi-polygon KML. This matches how a farmer thinks
  // about a single job ("the Cottinghams fields") and keeps order selection simple.
  // Preselected/existing DB fields are always added individually (already saved).

  let added = 0;

  // ── Separate preselected existing fields from new selections ──────────────
  const existingFields = mapFields.filter(mf => mf.fromDB);
  const newFields      = mapFields.filter(mf => !mf.fromDB);

  // ── Add preselected existing DB fields directly ───────────────────────────
  for (const mf of existingFields) {
    const dbField = DB.fields.find(f => f.FieldID === mf.id);
    if (!dbField) continue;
    // If the user edited the polygon, write updated acres + KML back to the field record
    if (mf.points && mf.points.length >= 3) {
      const updatedAcres = parseFloat(GeoUtils.calcAcres(mf.points).toFixed(1));
      const currentAcres = parseFloat(dbField.Acres || 0);
      if (Math.abs(updatedAcres - currentAcres) > 0.05) {
        dbField.Acres      = updatedAcres.toFixed(1);
        dbField.CentroidLat= mf.centroid ? mf.centroid.lat.toFixed(6) : dbField.CentroidLat;
        dbField.CentroidLng= mf.centroid ? mf.centroid.lng.toFixed(6) : dbField.CentroidLng;
        dbField.PolygonKML = mf.kml || dbField.PolygonKML;
        await writeRow('fields', dbField);
      }
    }
    if (!orderFieldsSelected.find(f => f.FieldID === dbField.FieldID)) {
      orderFieldsSelected.push(dbField);
      added++;
    }
  }

  // ── Handle new field polygons ─────────────────────────────────────────────
  if (newFields.length === 0) {
    // nothing new
  } else if (newFields.length === 1) {
    // Single new polygon → save as individual field record (simple path)
    const mf = newFields[0];
    const isEphemeral = ['DRAWN-','PASTE-','EXISTING-'].some(p => mf.id.startsWith(p));
    const cluId = isEphemeral ? '' : mf.id;
    let field = cluId ? DB.fields.find(f => f.CLU_TractID === cluId && f.CustomerID === custId) : null;

    if (!field) {
      const fieldId = nextId('FLD', DB.fields.map(f => f.FieldID));
      const acres   = parseFloat(mf.acres || 0).toFixed(1);
      const ctr     = mf.centroid || GeoUtils.centroid(mf.points || []);
      field = {
        FieldID:      fieldId,
        CustomerID:   custId,
        CustomerName: custName,
        FieldName:    mf.fieldName || `Field ${fieldId} (${acres} ac)`,
        Acres:        acres,
        CentroidLat:  ctr ? ctr.lat.toFixed(6) : '',
        CentroidLng:  ctr ? ctr.lng.toFixed(6) : '',
        PolygonKML:   GeoUtils.pointsToKML(GeoUtils.simplifyPolygon(mf.points || [], 0.00005)),
        CLU_TractID:  cluId,
        CLU_FarmNum:  mf.farmNum || '',
        Active:       'Yes',
        Notes:        '',
      };
      DB.fields.push(field);
      await writeRow('fields', field);
    }
    if (!orderFieldsSelected.find(f => f.FieldID === field.FieldID)) {
      orderFieldsSelected.push(field);
      added++;
    }

  } else {
    // Multiple new polygons → prompt for a group name, merge into ONE field record
    const totalAcres = newFields.reduce((s, mf) => s + parseFloat(mf.acres || 0), 0).toFixed(1);
    // Use field name from first new field or auto-generate
    // (prompt() is unreliable in async browser contexts — user can rename via Edit Field)
    const firstName = newFields.find(f => f.fieldName)?.fieldName || '';
    const fieldName = firstName || `Combined Fields (${totalAcres} ac)`;

    // Build multi-polygon KML: one <Polygon> element per ring
    const multiKML = newFields.map(mf => {
      const simplified = GeoUtils.simplifyPolygon(mf.points || [], 0.00005);
      return GeoUtils.pointsToKML(simplified);
    }).join('');

    // Centroid of all points combined
    const allPoints = newFields.flatMap(mf => mf.points || []);
    const ctr       = GeoUtils.centroid(allPoints);

    const fieldId = nextId('FLD', DB.fields.map(f => f.FieldID));
    const field = {
      FieldID:      fieldId,
      CustomerID:   custId,
      CustomerName: custName,
      FieldName:    fieldName,
      Acres:        totalAcres,
      CentroidLat:  ctr ? ctr.lat.toFixed(6) : '',
      CentroidLng:  ctr ? ctr.lng.toFixed(6) : '',
      PolygonKML:   multiKML,
      CLU_TractID:  '',
      CLU_FarmNum:  newFields.find(f => f.farmNum)?.farmNum || '',
      Active:       'Yes',
      Notes:        `${newFields.length} polygons`,
    };
    DB.fields.push(field);
    await writeRow('fields', field);

    if (!orderFieldsSelected.find(f => f.FieldID === field.FieldID)) {
      orderFieldsSelected.push(field);
      added++;
    }
  }

  saveToLocalStorage();
  renderOrderFieldsList();
  showToast(
    added > 0 ? `${added} field${added !== 1 ? 's' : ''} added` : 'Already in order',
    'success'
  );
}

function openMapForField() {
  const custId   = document.getElementById('fFieldCustomer').value;
  const cust     = DB.customers.find(c => c.CustomerID === custId);
  const addr     = cust ? [cust.Address, cust.City, cust.State].filter(Boolean).join(', ') : '';
  const existLat = parseFloat(document.getElementById('fFieldLat').value) || null;
  const existLng = parseFloat(document.getElementById('fFieldLng').value) || null;

  // Use saved customer map center if no field coords yet
  const custMapLat = (!existLat && cust?.MapCenterLat) ? parseFloat(cust.MapCenterLat) : null;
  const custMapLng = (!existLat && cust?.MapCenterLng) ? parseFloat(cust.MapCenterLng) : null;

  // Build preselected from existing KML in the field form
  const existingKML = document.getElementById('fFieldKML')?.value || '';
  const existingPoints = existingKML ? GeoUtils.parsePolygon(existingKML) : null;
  const preselected = existingPoints && existingPoints.length >= 3 ? [{
    id:        'EXISTING-' + Date.now(),
    fieldName: document.getElementById('fFieldName').value || 'Current boundary',
    acres:     document.getElementById('fFieldAcres').value || '0',
    points:    existingPoints,
    kml:       existingKML,
    fromDB:    true,
  }] : [];

  // Hide field modal while map is open
  document.getElementById('fieldModal').style.display = 'none';

  MapModal.open({
    centerLat:       existLat || custMapLat || (existingPoints ? GeoUtils.centroid(existingPoints)?.lat : null),
    centerLng:       existLng || custMapLng || (existingPoints ? GeoUtils.centroid(existingPoints)?.lng : null),
    customerAddress: (!existLat && !custMapLat) ? addr : '',
    preselected,
    onConfirm: (mapFields) => {
      // Restore field modal
      document.getElementById('fieldModal').style.display = '';
      if (!mapFields.length) return;

      // Merge ALL confirmed polygons into this one field record
      // (filter out the preselected EXISTING field — that's the current field)
      const newMaps = mapFields.filter(mf => !mf.id.startsWith('EXISTING-'));
      const allMaps = newMaps.length > 0 ? newMaps : mapFields;

      // Merge KML and acres from all confirmed polygons
      const mergedKML   = allMaps.map(mf => mf.kml || '').filter(Boolean).join('');
      const totalAcres  = allMaps.reduce((s, mf) => s + parseFloat(mf.acres || 0), 0).toFixed(1);
      const allPoints   = allMaps.flatMap(mf => mf.points || []);
      const ctr         = GeoUtils.centroid(allPoints);

      if (ctr) {
        document.getElementById('fFieldLat').value = ctr.lat.toFixed(6);
        document.getElementById('fFieldLng').value = ctr.lng.toFixed(6);
      }
      if (totalAcres > 0) document.getElementById('fFieldAcres').value = totalAcres;

      const preview = document.getElementById('fieldPolygonPreview');
      if (preview) preview.innerHTML = GeoUtils.polygonToSVGFromKML(mergedKML, { height: 120 }) || '';

      let kmlHidden = document.getElementById('fFieldKML');
      if (!kmlHidden) {
        kmlHidden = document.createElement('input');
        kmlHidden.type = 'hidden'; kmlHidden.id = 'fFieldKML';
        document.getElementById('fieldModal').appendChild(kmlHidden);
      }
      kmlHidden.value = mergedKML;
      const n = allMaps.length;
      showToast(`${n} polygon${n!==1?'s':''} merged — ${totalAcres} ac total. Save Field to apply.`, 'success');
    },
    onClose: () => {
      document.getElementById('fieldModal').style.display = '';
    }
  });
}



// ── TEMPLATE HELPERS (v4.8) ─────────────────────────────────────────────────
function fillProgramList() {
  const dl = document.getElementById('mProgramList');
  if (dl) dl.innerHTML = [...new Set(DB.templates.map(t => t.Program).filter(Boolean))].sort().map(p => `<option value="${p}">`).join('');
}
// RateBasis: '' or 'per acre' = rate is per acre; 'per 100 gal' = rate per 100 gal of spray water
function isPer100(line) { return /100/.test(String(line?.RateBasis || '')); }
function templateLineRatePerAcre(line, sprayRate) {
  const r = parseFloat(line?.RatePerAcre || 0);
  return isPer100(line) ? r * (parseFloat(sprayRate) || 0) / 100 : r;
}
function rateLabel(line) { return isPer100(line) ? `${line.RatePerAcre} ${line.Unit}/100 gal` : `${line.RatePerAcre} ${line.Unit}/ac`; }
// Customer price per acre for a template (Me-supplied products only), computed live from Products
function templateCostPerAcre(tmplId) {
  const tmpl = DB.templates.find(t => t.TemplateID === tmplId);
  const sr = parseFloat(tmpl?.SprayRate) || AppSettings.defaultSprayRate || 2;
  let sell = 0, base = 0;
  DB.templateProds.filter(p => p.TemplateID === tmplId && p.SuppliedBy !== 'Customer').forEach(p => {
    const prod = DB.products.find(x => x.ProductID === p.ProductID);
    if (!prod) return;
    const qty = toBaseUnits(templateLineRatePerAcre(p, sr), p.Unit, prod.Unit);
    sell += qty * parseFloat(prod.CostPerUnit || 0);
    base += qty * parseFloat(prod.BaseCostPerUnit || (parseFloat(prod.CostPerUnit || 0) / (1 + (parseFloat(AppParams.defaultMarkupPct) || 0) / 100)));
  });
  return { sell, base };
}
// Sell price from base cost + markup (markup blank → default)
function sellFromBase(base, markupPct) {
  const m = (markupPct === '' || markupPct === null || markupPct === undefined || isNaN(parseFloat(markupPct)))
    ? (parseFloat(AppParams.defaultMarkupPct) || 0) : parseFloat(markupPct);
  return Math.round(parseFloat(base) * (1 + m / 100) * 10000) / 10000;
}
// Active templates sorted: favorites, current season, then program/option/name
function sortedTemplates(filterFn) {
  const cur = String(AppParams.currentSeason || '');
  return DB.templates.filter(t => t.Active === 'Yes' && (!filterFn || filterFn(t))).sort((a, b) => {
    const fa = a.Favorite === 'Yes' ? 0 : 1, fb = b.Favorite === 'Yes' ? 0 : 1;
    if (fa !== fb) return fa - fb;
    const sa = String(a.Season || '') === cur ? 0 : 1, sb = String(b.Season || '') === cur ? 0 : 1;
    if (sa !== sb) return sa - sb;
    if (String(a.Season||'') !== String(b.Season||'')) return String(b.Season||'').localeCompare(String(a.Season||''));
    const pa = a.Program || 'zz', pb = b.Program || 'zz';
    if (pa !== pb) return pa.localeCompare(pb);
    const oa = parseFloat(a.OptionNumber) || 0, ob = parseFloat(b.OptionNumber) || 0;
    if (oa !== ob) return oa - ob;
    return (a.TemplateName || '').localeCompare(b.TemplateName || '');
  });
}
function templateGroupLabel(t) {
  if (t.Favorite === 'Yes') return '★ Favorites';
  return [t.Season, t.Program].filter(Boolean).join(' · ') || 'Other templates';
}
function templateOptionsHTML(list, showRate) {
  let html = '', group = null;
  list.forEach(t => {
    const g = templateGroupLabel(t);
    if (g !== group) { if (group !== null) html += '</optgroup>'; html += `<optgroup label="${g}">`; group = g; }
    const extra = showRate && t.SprayRate ? ' · ' + t.SprayRate + ' gal/ac' : '';
    html += `<option value="${t.TemplateID}">${t.TemplateName} (${t.CropType}${extra})</option>`;
  });
  if (group !== null) html += '</optgroup>';
  return html;
}

// ── UNIT CONVERSION ───────────────────────────────────────────────────────────
// Convert an entered rate/amount from its display unit to the product's stored unit for cost math.
// Liquid conversions all go to fl oz. Dry (lb / oz(wt)) pass through unchanged.
const LIQUID_TO_FLOZ = { 'fl oz': 1, 'pt': 16, 'qt': 32, 'gal': 128, 'gallon': 128, 'pint': 16, 'quart': 32 };
function toBaseUnits(amount, enteredUnit, productUnit) {
  const eu = (enteredUnit || '').toLowerCase().trim();
  const pu = (productUnit  || '').toLowerCase().trim();
  // If both are dry units or same category, no conversion needed
  if (eu === pu) return amount;
  const euFactor = LIQUID_TO_FLOZ[eu];
  const puFactor = LIQUID_TO_FLOZ[pu];
  if (euFactor !== undefined && puFactor !== undefined) {
    // Convert entered → fl oz → product unit
    return amount * euFactor / puFactor;
  }
  // Dry units or unknown — return as-is
  return amount;
}

function smartUnit(amount, unit) {
  // Convert to sensible display unit based on quantity
  const u = (unit || '').toLowerCase().trim();
  if (['fl oz', 'fl. oz', 'floz', 'oz'].includes(u)) {
    if (amount >= 128) return { val: (amount / 128).toFixed(2), unit: 'gal' };
    if (amount >= 32)  return { val: (amount / 32).toFixed(2),  unit: 'qt' };
    if (amount >= 16)  return { val: (amount / 16).toFixed(2),  unit: 'pt' };
    return { val: amount.toFixed(1), unit };
  }
  if (u === 'ml') {
    if (amount >= 3785) return { val: (amount / 3785).toFixed(2), unit: 'gal' };
    if (amount >= 1000) return { val: (amount / 1000).toFixed(2), unit: 'L' };
    return { val: amount.toFixed(1), unit };
  }
  if (u === 'lb' || u === 'lbs') {
    if (amount >= 2000) return { val: (amount / 2000).toFixed(2), unit: 'ton' };
    return { val: amount.toFixed(2), unit: 'lb' };
  }
  return { val: amount % 1 === 0 ? amount : amount.toFixed(2), unit };
}

function fmtAmt(amount, unit) {
  const { val, unit: u } = smartUnit(amount, unit);
  return `${val} ${u}`;
}

// ── BATCH CALCULATOR ─────────────────────────────────────────────────────────
function renderCalculator() {
  const tab = lsGet('br_calc_tab', 'mix');
  const tabs = document.querySelectorAll('.calc-tab');
  switchCalcTab(tab, tab === 'mix' ? tabs[1] : tabs[0]);
}

function switchCalcTab(tab, el) {
  document.querySelectorAll('.calc-tab').forEach(t => t.classList.remove('active'));
  document.querySelectorAll('#view-calculator .tab-content').forEach(t => t.classList.remove('active'));
  if (el) el.classList.add('active');
  document.getElementById('calcTab-' + tab).classList.add('active');
  lsSet('br_calc_tab', tab);
  if (tab === 'orders') renderOrderCalc();
  else                  renderMixCalc();
}

// ── TAB 1: ORDER BATCH CALC ───────────────────────────────────────────────────
function renderOrderCalc() {
  // Populate filter dropdowns once
  const custSel = document.getElementById('calcFilterCustomer');
  if (custSel && custSel.options.length <= 1) {
    DB.customers.forEach(c => {
      const o = document.createElement('option');
      o.value = c.CustomerID; o.textContent = c.Name;
      custSel.appendChild(o);
    });
  }
  const cropSel = document.getElementById('calcFilterCrop');
  if (cropSel && cropSel.options.length <= 1) {
    // Use AppParams crops + any in-use crops not in the list
    const allCrops = [...new Set([...AppParams.crops, ...DB.orders.map(o => o.CropType).filter(Boolean)])].sort();
    allCrops.forEach(c => {
      const o = document.createElement('option');
      o.value = c; o.textContent = c;
      cropSel.appendChild(o);
    });
  }

  // Apply filters
  const custFilter   = document.getElementById('calcFilterCustomer')?.value || '';
  const cropFilter   = document.getElementById('calcFilterCrop')?.value || '';
  const statusFilter = document.getElementById('calcFilterStatus')?.value || '';
  const dateFrom     = document.getElementById('calcFilterDateFrom')?.value || '';
  const dateTo       = document.getElementById('calcFilterDateTo')?.value || '';

  const eligible = DB.orders.filter(o => {
    if (!DB.orderProds.some(p => p.OrderID === o.OrderID)) return false;
    if (custFilter   && o.CustomerID !== custFilter) return false;
    if (cropFilter   && o.CropType   !== cropFilter) return false;
    if (statusFilter && o.Status     !== statusFilter) return false;
    const d = o.ScheduledDate || o.OrderDate || '';
    if (dateFrom && d && d < dateFrom) return false;
    if (dateTo   && d && d > dateTo)   return false;
    return true;
  });

  document.getElementById('calcOrderList').innerHTML = eligible.length ?
    eligible.map(o => `
      <div class="calc-order-item" onclick="toggleCalcOrder('${o.OrderID}', this)">
        <input type="checkbox" id="calc_${o.OrderID}" ${selectedCalcOrders.has(o.OrderID) ? 'checked' : ''} onclick="event.stopPropagation()">
        <div>
          <div style="font-weight:500">${o.OrderID} — ${o.CustomerName}</div>
          <div style="font-size:0.75rem;color:var(--text-sub)">
            ${DB.orderFields.filter(f=>f.OrderID===o.OrderID).map(f=>f.FieldName).join(', ')||'—'} · ${o.TotalAcres||0} ac · ${o.CropType}
            ${o.ScheduledDate ? ' · ' + fmtDate(o.ScheduledDate) : ''}
          </div>
        </div>
      </div>`).join('') :
    '<div style="color:var(--text-sub);font-size:0.82rem">No orders match filters</div>';
  runOrderCalc();
}

function toggleCalcOrder(orderId, el) {
  const cb = document.getElementById('calc_' + orderId);
  if (selectedCalcOrders.has(orderId)) { selectedCalcOrders.delete(orderId); if(cb) cb.checked = false; }
  else                                 { selectedCalcOrders.add(orderId);    if(cb) cb.checked = true; }
  runOrderCalc();
}

function runOrderCalc() {
  const resultsEl = document.getElementById('calcResults');
  if (!resultsEl) return;
  if (selectedCalcOrders.size === 0) {
    resultsEl.innerHTML = '<div class="calc-empty">Select one or more orders above</div>';
    return;
  }

  const tankSize  = parseFloat(document.getElementById('tankSize')?.value || AppSettings.defaultTankSize);

  // Derive spray rate per order from its template, fall back to settings default
  let totalAcres   = 0;
  let totalGallons = 0;
  const orderSprayRates = [];
  [...selectedCalcOrders].forEach(id => {
    const o = DB.orders.find(x => x.OrderID === id);
    if (!o) return;
    const ac = parseFloat(o.TotalAcres || 0);
    const tmpl = DB.templates.find(t => t.TemplateID === o.TemplateUsed);
    const rate = parseFloat(tmpl?.SprayRate || AppSettings.defaultSprayRate);
    totalAcres   += ac;
    totalGallons += ac * rate;
    orderSprayRates.push({ id, rate, ac });
  });
  // Show effective rate in UI
  const effectiveRate = totalAcres > 0 ? (totalGallons / totalAcres).toFixed(1) : AppSettings.defaultSprayRate;
  const rateEl = document.getElementById('calcEffectiveRate');
  if (rateEl) rateEl.textContent = effectiveRate + ' gal/ac (weighted avg from templates)';
  const loadsNeeded  = tankSize > 0 ? Math.ceil(totalGallons / tankSize) : 0;
  const acresPerLoad = loadsNeeded > 0 ? (totalAcres / loadsNeeded).toFixed(1) : 0;

  // Aggregate chemicals
  const chemMap = {};
  [...selectedCalcOrders].forEach(orderId => {
    DB.orderProds.filter(p => p.OrderID === orderId).forEach(p => {
      const key = p.ProductID || p.ProductName;
      if (!chemMap[key]) chemMap[key] = { name: p.ProductName, unit: p.Unit, totalUnits: 0, ratePerAc: 0, costPerUnit: parseFloat(p.CostPerUnit||0) };
      chemMap[key].totalUnits += parseFloat(p.TotalUnitsNeeded || 0);
      chemMap[key].ratePerAc  += parseFloat(p.RatePerAcre || 0);
    });
  });

  const chems = Object.values(chemMap);
  if (!chems.length) { resultsEl.innerHTML = '<div class="calc-empty">No chemicals on selected orders</div>'; return; }

  const perLoadRows = chems.map(c => {
    const totalDisp = fmtAmt(c.totalUnits, c.unit);
    const perLoadAmt = loadsNeeded > 0 ? c.totalUnits / loadsNeeded : 0;
    const perLoadDisp = loadsNeeded > 0 ? fmtAmt(perLoadAmt, c.unit) : '—';
    const cost = c.costPerUnit > 0 ? ' · $' + (c.totalUnits * c.costPerUnit).toFixed(2) : '';
    return `<div class="calc-result-item">
      <div class="calc-product-name">${c.name}</div>
      <div class="calc-product-qty">${totalDisp} total</div>
      <div class="calc-product-detail">
        <span>${perLoadDisp}/load${cost}</span>
        <span style="color:var(--text-sub);font-size:0.75rem">${c.ratePerAc.toFixed(1)} ${c.unit}/ac</span>
      </div>
    </div>`;
  }).join('');

  resultsEl.innerHTML = `
    <div class="calc-summary-row">
      <div class="calc-summary-item"><div class="calc-summary-val">${totalAcres.toFixed(1)}</div><div class="calc-summary-lbl">Total Acres</div></div>
      <div class="calc-summary-item"><div class="calc-summary-val">${totalGallons.toFixed(0)}</div><div class="calc-summary-lbl">Total Gallons</div></div>
      <div class="calc-summary-item accent"><div class="calc-summary-val">${loadsNeeded}</div><div class="calc-summary-lbl">Tank Loads</div></div>
      <div class="calc-summary-item"><div class="calc-summary-val">${acresPerLoad}</div><div class="calc-summary-lbl">Ac/Load</div></div>
    </div>
    <div style="font-size:0.75rem;color:var(--text-sub);margin-bottom:0.75rem" id="calcEffectiveRate">${tankSize} gal tank · ${effectiveRate} gal/ac avg spray rate</div>
    ${perLoadRows}`;
}

// ── TAB 2: MIX CALC (no order needed) ────────────────────────────────────────
function renderMixCalc() {
  const tmplSel = document.getElementById('mixCalcTemplate');
  if (tmplSel) {
    // Build crop filter + text search if not already there
    if (!document.getElementById('mixCalcCropFilter')) {
      const filterWrap = document.createElement('div');
      filterWrap.id = 'mixCalcCropFilter';
      filterWrap.innerHTML = `
        <div style="display:flex;gap:0.4rem;flex-wrap:wrap;margin-bottom:0.4rem" id="mixCalcChips">
          ${['All', ...new Set(DB.templates.filter(t=>t.Active==='Yes').map(t=>t.CropType).filter(Boolean))].map(c =>
            `<button class="btn-ghost mix-crop-chip ${c==='All'?'active':''}" style="font-size:0.75rem;padding:0.2rem 0.6rem" onclick="filterMixCalcTemplates('${c}',this)">${c}</button>`
          ).join('')}
        </div>
        <input class="filter-input" type="text" id="mixCalcSearch" placeholder="Search template or product name..." style="width:100%;margin-bottom:0.4rem;font-size:0.82rem" oninput="populateMixCalcTemplates()">`;
      const row = document.getElementById('mixTmplRow') || tmplSel;
      row.parentNode.insertBefore(filterWrap, row);
    }
    populateMixCalcTemplates();
  }
  if (!_mixRestored) { _mixRestored = true; restoreMixState(); }
  else { updateMixStar(); renderMixQuickPicks(); runMixCalc(); }
}
let _mixRestored = false;

function populateMixCalcTemplates(cropFilter) {
  const tmplSel = document.getElementById('mixCalcTemplate');
  if (!tmplSel) return;
  // Persist crop filter via active chip
  if (!cropFilter) {
    const activeChip = document.querySelector('.mix-crop-chip.active');
    cropFilter = activeChip?.textContent || 'All';
  }
  const searchText = (document.getElementById('mixCalcSearch')?.value || '').toLowerCase();
  const prev = tmplSel.value;
  const list = sortedTemplates(t => {
    if (cropFilter !== 'All' && t.CropType !== cropFilter) return false;
    if (searchText) {
      // Match on template name or any product in the template
      const nameMatch = t.TemplateName.toLowerCase().includes(searchText);
      const prodMatch = DB.templateProds.filter(p => p.TemplateID === t.TemplateID)
        .some(p => (p.ProductName||'').toLowerCase().includes(searchText));
      return nameMatch || prodMatch;
    }
    return true;
  });
  tmplSel.innerHTML = '<option value="">— Select template —</option>' + templateOptionsHTML(list, true);
  if (prev) tmplSel.value = prev;
  if (searchText && list.length === 1 && tmplSel.value !== list[0].TemplateID) { tmplSel.value = list[0].TemplateID; onMixCalcTemplateChange(); }
}

function filterMixCalcTemplates(crop, btn) {
  document.querySelectorAll('.mix-crop-chip').forEach(b => b.classList.remove('active'));
  btn.classList.add('active');
  populateMixCalcTemplates(crop);
  runMixCalc();
}

// Track which mix calc input was last changed so they override each other
let mixCalcLastChanged = 'acres'; // 'acres' or 'gallons'

function onMixCalcAcresInput() {
  mixCalcLastChanged = 'acres';
  // Sync gallons from acres
  const tmplId  = document.getElementById('mixCalcTemplate')?.value;
  const tmpl    = DB.templates.find(t => t.TemplateID === tmplId);
  const galPerAc= (parseFloat(tmpl?.SprayRate) || AppSettings.defaultSprayRate || 2);
  const acres   = parseFloat(document.getElementById('mixCalcAcres')?.value || 0);
  if (acres > 0) {
    const galEl = document.getElementById('mixCalcTotalGal');
    if (galEl) galEl.value = (acres * galPerAc).toFixed(0);
  }
  runMixCalc();
}

function onMixCalcGalInput() {
  mixCalcLastChanged = 'gallons';
  // Sync acres from gallons
  const tmplId  = document.getElementById('mixCalcTemplate')?.value;
  const tmpl    = DB.templates.find(t => t.TemplateID === tmplId);
  const galPerAc= (parseFloat(tmpl?.SprayRate) || AppSettings.defaultSprayRate || 2);
  const gal     = parseFloat(document.getElementById('mixCalcTotalGal')?.value || 0);
  if (gal > 0 && galPerAc > 0) {
    const acEl = document.getElementById('mixCalcAcres');
    if (acEl) acEl.value = (gal / galPerAc).toFixed(1);
  }
  runMixCalc();
}

function onMixCalcTemplateChange() {
  const tmplId = document.getElementById('mixCalcTemplate')?.value;
  const tmpl   = DB.templates.find(t => t.TemplateID === tmplId);
  const rate   = (parseFloat(tmpl?.SprayRate) || AppSettings.defaultSprayRate || 2);
  const rateEl = document.getElementById('mixCalcSprayRateDisplay');
  if (rateEl) rateEl.textContent = tmpl ? rate + ' gal/ac' : '—';
  // Populate back-calc product dropdown
  const backSel = document.getElementById('mixBackProduct');
  if (backSel) {
    const prods = tmplId ? DB.templateProds.filter(p => p.TemplateID === tmplId) : [];
    backSel.innerHTML = '<option value="">— Pick product —</option>' +
      prods.map(p => `<option value="${p.LineID}" data-rate="${templateLineRatePerAcre(p, rate)}" data-unit="${p.Unit}">${p.ProductName} (${rateLabel(p)})</option>`).join('');
    document.getElementById('mixBackAmount').value = '';
    fillBackUnitOptions('');
  }
  if (tmplId) addMixRecent(tmplId);
  updateMixStar();
  renderMixQuickPicks();
  // Recalc from whichever was last changed
  if (mixCalcLastChanged === 'acres') onMixCalcAcresInput();
  else onMixCalcGalInput();
}

// ── v4.9 back-calc units ──────────────────────────────────────────────────────
const DRY_TO_OZWT = { 'lb': 16, 'lbs': 16, 'oz (wt)': 1, 'oz wt': 1 };
function unitFamily(u) {
  const x = (u || '').toLowerCase().trim();
  if (LIQUID_TO_FLOZ[x] !== undefined) return 'liquid';
  if (DRY_TO_OZWT[x] !== undefined) return 'dry';
  return 'other';
}
function convertAmount(amount, from, to) {
  const f = (from || '').toLowerCase().trim(), t = (to || '').toLowerCase().trim();
  if (f === t) return amount;
  if (LIQUID_TO_FLOZ[f] !== undefined && LIQUID_TO_FLOZ[t] !== undefined) return amount * LIQUID_TO_FLOZ[f] / LIQUID_TO_FLOZ[t];
  if (DRY_TO_OZWT[f] !== undefined && DRY_TO_OZWT[t] !== undefined) return amount * DRY_TO_OZWT[f] / DRY_TO_OZWT[t];
  return amount;
}
function fillBackUnitOptions(lineUnit, keep) {
  const sel = document.getElementById('mixBackUnit');
  const jugs = document.getElementById('mixJugButtons');
  if (!sel) return;
  const fam = unitFamily(lineUnit);
  const opts = fam === 'liquid' ? ['gal', 'qt', 'pt', 'fl oz'] : fam === 'dry' ? ['lb', 'oz (wt)'] : (lineUnit ? [lineUnit] : ['—']);
  const prev = keep || sel.value;
  sel.innerHTML = opts.map(u => `<option value="${u}">${u}</option>`).join('');
  sel.value = opts.includes(prev) ? prev : opts[0];
  if (!jugs) return;
  if (!lineUnit) { jugs.innerHTML = ''; return; }
  const line = DB.templateProds.find(p => p.LineID === document.getElementById('mixBackProduct')?.value);
  const prod = line ? DB.products.find(p => p.ProductID === line.ProductID) : null;
  const sizes = fam === 'liquid' ? [1, 2.5, 30] : fam === 'dry' ? [1, 5, 10] : [];
  const pkg = parseFloat(prod?.PackageSize);
  if (pkg && !sizes.includes(pkg)) sizes.unshift(pkg);
  const u = fam === 'liquid' ? 'gal' : 'lb';
  jugs.innerHTML = sizes.length ? '<span style="font-size:0.72rem;color:var(--text-sub);align-self:center">Full container:</span>' +
    sizes.map(z => `<button class="quick-pick" onclick="setBackAmount(${z},'${u}')">${z} ${u}${z === pkg ? ' (jug)' : ''}</button>`).join('') : '';
}
function setBackAmount(amount, unit) {
  document.getElementById('mixBackAmount').value = amount;
  const sel = document.getElementById('mixBackUnit');
  if (sel) sel.value = unit;
  onMixBackCalcInput();
}

function onMixBackCalcInput() {
  const sel    = document.getElementById('mixBackProduct');
  const opt    = sel?.selectedOptions[0];
  const rate   = parseFloat(opt?.dataset.rate || 0);
  const lineUnit = opt?.dataset.unit || '';
  const unitSel = document.getElementById('mixBackUnit');
  if (unitSel && unitSel.dataset.line !== (sel?.value || '')) {
    unitSel.dataset.line = sel?.value || '';
    fillBackUnitOptions(lineUnit);
  }
  const amtIn  = parseFloat(document.getElementById('mixBackAmount')?.value || 0);
  if (!rate || !amtIn) { runMixCalc(); return; }
  // Convert the entered amount into the template line's unit, then acres = total / rate
  const amt     = convertAmount(amtIn, unitSel?.value || lineUnit, lineUnit);
  const acres   = amt / rate;
  const tmplId  = document.getElementById('mixCalcTemplate')?.value;
  const tmpl    = DB.templates.find(t => t.TemplateID === tmplId);
  const galPerAc= (parseFloat(tmpl?.SprayRate) || AppSettings.defaultSprayRate || 2);
  const gallons = acres * galPerAc;
  const acEl  = document.getElementById('mixCalcAcres');
  const galEl = document.getElementById('mixCalcTotalGal');
  if (acEl)  acEl.value  = acres.toFixed(1);
  if (galEl) galEl.value = gallons.toFixed(0);
  mixCalcLastChanged = 'acres';
  runMixCalc();
}

// Suggested mixing order: dry products, then liquids, then adjuvants (always follow the label)
function mixOrderRank(line) {
  const prod = DB.products.find(p => p.ProductID === line.ProductID);
  if (prod?.Category === 'Adjuvant') return 2;
  if (unitFamily(line.Unit) === 'dry' || prod?.Formulation === 'Dry') return 0;
  return 1;
}
const _mixDone = new Set();

function runMixCalc() {
  const resultsEl = document.getElementById('mixCalcResults');
  if (!resultsEl) return;
  saveMixState();
  const tmplId   = document.getElementById('mixCalcTemplate')?.value;
  if (!tmplId) { resultsEl.innerHTML = '<div class="calc-empty">Pick a mix above</div>'; return; }

  const tmpl     = DB.templates.find(t => t.TemplateID === tmplId);
  const galPerAc = (parseFloat(tmpl?.SprayRate) || AppSettings.defaultSprayRate || 2);
  const totalGal = parseFloat(document.getElementById('mixCalcTotalGal')?.value || 0);
  const totalAc  = parseFloat(document.getElementById('mixCalcAcres')?.value || 0);
  const tankSize = parseFloat(document.getElementById('mixCalcTankSize')?.value || 0);

  const prods = DB.templateProds.filter(p => p.TemplateID === tmplId)
    .map((p, i) => ({ p, i })).sort((a, b) => mixOrderRank(a.p) - mixOrderRank(b.p) || a.i - b.i).map(x => x.p);
  if (!prods.length) { resultsEl.innerHTML = '<div class="calc-empty">No chemicals in this template</div>'; return; }

  const gallons = totalGal > 0 ? totalGal : (totalAc > 0 ? totalAc * galPerAc : 0);
  const acres   = gallons > 0 && galPerAc > 0 ? gallons / galPerAc : totalAc;
  if (!gallons && !acres) {
    resultsEl.innerHTML = '<div class="calc-empty">Enter acres, gallons, or a container amount</div>';
    return;
  }

  const loads      = tankSize > 0 ? Math.ceil(gallons / tankSize) : 1;
  const galPerLoad = loads > 0 && gallons > 0 ? gallons / loads : gallons;
  const perLoadMode = tankSize > 0 && loads > 1;
  const chemPerLoad = prods.reduce((s, p) => s + (unitFamily(p.Unit) === 'liquid' ? toBaseUnits(templateLineRatePerAcre(p, galPerAc) * acres / loads, p.Unit, 'gal') : 0), 0);

  const rows = prods.map(p => {
    const rate       = templateLineRatePerAcre(p, galPerAc);
    const totalAmt   = rate * acres;
    const perLoadAmt = loads > 0 ? totalAmt / loads : totalAmt;
    const big        = fmtAmt(perLoadMode ? perLoadAmt : totalAmt, p.Unit);
    const cust       = p.SuppliedBy === 'Customer';
    const done       = _mixDone.has(tmplId + '|' + p.LineID);
    return `<div class="mix-line ${done ? 'done' : ''}">
      <input type="checkbox" class="mix-check" ${done ? 'checked' : ''} onchange="toggleMixDone('${tmplId}','${p.LineID}', this)" aria-label="Added ${p.ProductName}">
      <div class="mix-line-body">
        <div class="mix-line-name">${p.ProductName}${cust ? '<span class="cust-tag">CUSTOMER SUPPLIED</span>' : ''}</div>
        <div class="mix-line-big">${big}${perLoadMode ? ' <span style="font-size:0.8rem;color:var(--text-sub)">per load</span>' : ''}</div>
        <div class="mix-line-sub">${perLoadMode ? fmtAmt(totalAmt, p.Unit) + ' total · ' : ''}${rateLabel(p)}</div>
      </div>
    </div>`;
  }).join('');

  const loadsDisp    = tankSize > 0 ? loads : '—';
  const galLoadDisp  = tankSize > 0 ? galPerLoad.toFixed(0) : '—';
  const waterDisp    = tankSize > 0 ? Math.max(0, galPerLoad - chemPerLoad).toFixed(0) : Math.max(0, gallons - chemPerLoad * loads).toFixed(0);

  resultsEl.innerHTML = `
    <div class="calc-summary-row">
      <div class="calc-summary-item"><div class="calc-summary-val">${acres.toFixed(1)}</div><div class="calc-summary-lbl">Acres</div></div>
      <div class="calc-summary-item"><div class="calc-summary-val">${gallons.toFixed(0)}</div><div class="calc-summary-lbl">Total Gal</div></div>
      <div class="calc-summary-item accent"><div class="calc-summary-val">${loadsDisp}</div><div class="calc-summary-lbl">Loads</div></div>
      <div class="calc-summary-item"><div class="calc-summary-val">${galLoadDisp}</div><div class="calc-summary-lbl">Gal/Load</div></div>
    </div>
    <div style="font-size:0.75rem;color:var(--text-sub);margin-bottom:0.25rem">
      ${tmpl?.TemplateName || ''} · ${galPerAc} gal/ac${tankSize > 0 ? ' · ' + tankSize + ' gal tank' : ''} · ~${waterDisp} gal water${tankSize > 0 ? ' per load' : ''}
    </div>
    <div class="mix-order-note">Listed in a suggested mixing order (dry → liquid → adjuvants). Always follow label directions. Tick each product as you add it.</div>
    ${rows}`;
}

function toggleMixDone(tmplId, lineId, el) {
  const k = tmplId + '|' + lineId;
  if (el.checked) _mixDone.add(k); else _mixDone.delete(k);
  el.closest('.mix-line')?.classList.toggle('done', el.checked);
}

// ── v4.9 favorites, recents, remembered state ────────────────────────────────
function lsGet(k, d) { try { const v = localStorage.getItem(k); return v ? JSON.parse(v) : d; } catch (e) { return d; } }
function lsSet(k, v) { try { localStorage.setItem(k, JSON.stringify(v)); } catch (e) {} }

function addMixRecent(tmplId) {
  const r = lsGet('br_mix_recents', []).filter(x => x !== tmplId);
  r.unshift(tmplId);
  lsSet('br_mix_recents', r.slice(0, 6));
}

function quickPickHTML(t, cls, onclick) {
  const short = (t.TemplateName || '').length > 42 ? t.TemplateName.slice(0, 40) + '…' : t.TemplateName;
  return `<button class="quick-pick ${cls}" title="${(t.TemplateName || '').replace(/"/g, '&quot;')}" onclick="${onclick}">${cls.includes('fav') ? '★ ' : ''}${short}</button>`;
}

function renderMixQuickPicks() {
  const el = document.getElementById('mixQuickPicks');
  if (!el) return;
  const cur  = document.getElementById('mixCalcTemplate')?.value;
  const favs = sortedTemplates(t => t.Favorite === 'Yes');
  const recents = lsGet('br_mix_recents', [])
    .map(id => DB.templates.find(t => t.TemplateID === id && t.Active === 'Yes'))
    .filter(t => t && t.Favorite !== 'Yes').slice(0, 5);
  let html = '';
  if (favs.length) html += '<div class="quick-picks-label">Favorites</div><div class="quick-picks">' +
    favs.map(t => quickPickHTML(t, 'fav' + (t.TemplateID === cur ? ' active' : ''), `pickMix('${t.TemplateID}')`)).join('') + '</div>';
  if (recents.length) html += '<div class="quick-picks-label">Recent</div><div class="quick-picks">' +
    recents.map(t => quickPickHTML(t, t.TemplateID === cur ? 'active' : '', `pickMix('${t.TemplateID}')`)).join('') + '</div>';
  if (!html) html = '<div class="mix-order-note">Tip: tap ☆ next to a mix to add it to your favorites here.</div>';
  el.innerHTML = html;
}

function pickMix(tmplId) {
  const sel = document.getElementById('mixCalcTemplate');
  if (!sel) return;
  if (![...sel.options].some(o => o.value === tmplId)) {
    // Clear filters so the mix is in the list
    const search = document.getElementById('mixCalcSearch'); if (search) search.value = '';
    document.querySelectorAll('.mix-crop-chip').forEach(b => b.classList.toggle('active', b.textContent === 'All'));
    populateMixCalcTemplates('All');
  }
  sel.value = tmplId;
  onMixCalcTemplateChange();
  if (window.innerWidth <= 768 && document.getElementById('mixCalcAcres')?.value) {
    setTimeout(() => document.getElementById('mixCalcResults')?.scrollIntoView({ behavior: 'smooth', block: 'start' }), 150);
  }
}

function updateMixStar() {
  const btn = document.getElementById('mixStarBtn');
  const t = DB.templates.find(x => x.TemplateID === document.getElementById('mixCalcTemplate')?.value);
  if (!btn) return;
  btn.disabled = !t;
  const on = t?.Favorite === 'Yes';
  btn.textContent = on ? '★' : '☆';
  btn.classList.toggle('on', on);
  btn.title = on ? 'Remove from favorites' : 'Add to favorites';
}

async function toggleMixFavorite() {
  const id = document.getElementById('mixCalcTemplate')?.value;
  const t  = DB.templates.find(x => x.TemplateID === id);
  if (!t) return;
  const newVal = t.Favorite === 'Yes' ? '' : 'Yes';
  const btn = document.getElementById('mixStarBtn'); if (btn) btn.disabled = true;
  try {
    await writeRow('templates', { TemplateID: t.TemplateID, Favorite: newVal });
  } catch (e) {
    showToast('Could not save favorite — check connection', 'error');
    if (btn) btn.disabled = false;
    return;
  }
  t.Favorite = newVal;
  saveToLocalStorage();
  populateMixCalcTemplates();
  document.getElementById('mixCalcTemplate').value = id;
  updateMixStar();
  renderMixQuickPicks();
  showToast(newVal ? 'Added to favorites' : 'Removed from favorites', 'success');
}

function saveMixState() {
  const g = id => document.getElementById(id)?.value || '';
  lsSet('br_mix_state', {
    tmpl: g('mixCalcTemplate'), acres: g('mixCalcAcres'), gal: g('mixCalcTotalGal'), tank: g('mixCalcTankSize'),
    last: mixCalcLastChanged, backLine: g('mixBackProduct'), backAmt: g('mixBackAmount'), backUnit: g('mixBackUnit'),
  });
}

function restoreMixState() {
  const st = lsGet('br_mix_state', null);
  if (!st) return;
  const sel = document.getElementById('mixCalcTemplate');
  if (st.tmpl && DB.templates.some(t => t.TemplateID === st.tmpl)) {
    if (![...sel.options].some(o => o.value === st.tmpl)) populateMixCalcTemplates('All');
    sel.value = st.tmpl;
  }
  const set = (id, v) => { const e = document.getElementById(id); if (e && v !== undefined) e.value = v; };
  mixCalcLastChanged = st.last || 'acres';
  set('mixCalcTankSize', st.tank);
  onMixCalcTemplateChange();           // fills back-calc list
  set('mixCalcAcres', st.acres); set('mixCalcTotalGal', st.gal);
  if (st.backLine) {
    set('mixBackProduct', st.backLine);
    const opt = document.getElementById('mixBackProduct')?.selectedOptions[0];
    document.getElementById('mixBackUnit').dataset.line = st.backLine;
    fillBackUnitOptions(opt?.dataset.unit || '', st.backUnit);
    set('mixBackAmount', st.backAmt);
  }
  updateMixStar();
  renderMixQuickPicks();
  runMixCalc();
}

// ── SETTINGS ──────────────────────────────────────────────────────────────────
function renderSettings() {
  const el = document.getElementById('settingsContent');
  if (!el) return;
  el.innerHTML = `
    <div class="detail-card" style="margin-bottom:1rem">
      <div class="detail-section-title">App Key</div>
      <div class="detail-row">
        <span>Key for this device</span>
        <input class="form-input" type="password" style="width:180px" autocomplete="off"
          id="setApiKey" value="${AppSettings.apiKey || ''}" placeholder="Enter app key" onchange="saveSettingsUI(); syncData()">
      </div>
      <div style="font-size:0.75rem;color:var(--text-sub);padding:0 0.25rem">Required to read and save data. Enter it once per phone or computer.</div>
      <div style="margin-top:0.6rem"><button class="btn-primary" onclick="showPhoneSetupQR()">📱 Set up a phone</button></div>
      <div id="phoneSetupBox"></div>
    </div>
    <div class="detail-card" style="margin-bottom:1rem">
      <div class="detail-section-title">App Defaults</div>
      <div class="detail-row">
        <span>Open the app on</span>
        <select class="form-input" style="width:180px" id="setStartView" onchange="saveSettingsUI()">
          ${[['dashboard','Home (Dashboard)'],['mixcalc','Batch Calc — Mix'],['quote','Quick Quote'],['orders','Orders'],['schedule','Schedule']].map(([v,l]) => `<option value="${v}" ${(AppSettings.startView||'dashboard')===v?'selected':''}>${l}</option>`).join('')}
        </select>
      </div>
      <div class="detail-row">
        <span>Default Spray Rate (gal/ac)</span>
        <input class="form-input" type="number" step="0.1" style="width:90px;text-align:right"
          id="setSprayRate" value="${AppSettings.defaultSprayRate}" oninput="saveSettingsUI()">
      </div>
      <div class="detail-row">
        <span>Default Tank Size (gal)</span>
        <input class="form-input" type="number" step="1" style="width:90px;text-align:right"
          id="setTankSize" value="${AppSettings.defaultTankSize}" oninput="saveSettingsUI()">
      </div>
    </div>
    <div class="detail-card" style="margin-bottom:1rem">
      <div class="detail-section-title">Crop List <span style="font-weight:400;font-size:0.78rem;color:var(--text-sub)">— one per line</span></div>
      <textarea class="form-input" id="setCropList" rows="8" style="font-family:var(--font-mono);font-size:0.82rem" oninput="saveSettingsUI()">${AppParams.crops.join('\n')}</textarea>
      <div style="font-size:0.75rem;color:var(--text-sub);margin-top:0.4rem">Changes take effect immediately. To make permanent, update <code>params.json</code> in GitHub.</div>
    </div>
    <div class="detail-card" style="margin-bottom:1rem">
      <div class="detail-section-title">Scheduling — Home Base</div>
      <div class="detail-row">
        <span>Address / label</span>
        <input class="form-input" type="text" style="width:180px;text-align:right"
          id="setHomeLabel" value="${AppSettings.homeBaseLabel || ''}" placeholder="e.g. Shop" oninput="saveSettingsUI()">
      </div>
      <div class="detail-row">
        <span>Latitude</span>
        <input class="form-input" type="number" step="0.00001" style="width:130px;text-align:right"
          id="setHomeLat" value="${AppSettings.homeBaseLat || ''}" placeholder="e.g. 40.12345" oninput="saveSettingsUI()">
      </div>
      <div class="detail-row">
        <span>Longitude</span>
        <input class="form-input" type="number" step="0.00001" style="width:130px;text-align:right"
          id="setHomeLng" value="${AppSettings.homeBaseLng || ''}" placeholder="e.g. -88.54321" oninput="saveSettingsUI()">
      </div>
      <div style="font-size:0.75rem;color:var(--text-sub);margin-top:0.4rem">Used as the starting point for auto-route calculations.</div>
    </div>
    <div class="detail-card" style="margin-bottom:1rem">
      <div class="detail-section-title">Scheduling — Pilot Daily Acre Targets</div>
      <div class="detail-row">
        <span>Default (unassigned)</span>
        <input class="form-input" type="number" step="1" style="width:90px;text-align:right"
          id="setDefaultAcres" value="${AppSettings.defaultDailyAcres || 200}" oninput="saveSettingsUI()">
      </div>
      <div id="pilotTargetRows">
        ${DB.pilots.filter(p => p.Active === 'Yes').map(p => `
        <div class="detail-row">
          <span>${p.Name}</span>
          <input class="form-input" type="number" step="1" style="width:90px;text-align:right"
            id="setPT_${p.PilotID}" value="${AppSettings.pilotTargets?.[p.PilotID] || AppSettings.defaultDailyAcres || 200}"
            oninput="saveSettingsUI()">
        </div>`).join('')}
      </div>
    </div>
    <div class="detail-card">
      <div class="detail-section-title">About</div>
      <div class="detail-row"><span>Version</span><span>${AppParams.version || '—'}</span></div>
      <div class="detail-row"><span>Sheet ID</span><span style="font-family:var(--font-mono);font-size:0.75rem">${SHEET_ID}</span></div>
    </div>
  `;
}

function saveSettingsUI() {
  const rate = parseFloat(document.getElementById('setSprayRate')?.value);
  const tank = parseFloat(document.getElementById('setTankSize')?.value);
  const crops = (document.getElementById('setCropList')?.value || '').split('\n').map(s => s.trim()).filter(Boolean);
  const svEl = document.getElementById('setStartView');
  if (svEl) AppSettings.startView = svEl.value;
  const keyEl = document.getElementById('setApiKey');
  if (keyEl) AppSettings.apiKey = keyEl.value.trim();
  if (!isNaN(rate)) AppSettings.defaultSprayRate = rate;
  if (!isNaN(tank)) AppSettings.defaultTankSize  = tank;
  if (crops.length) AppParams.crops = crops;
  // Scheduling settings
  const homeLat   = parseFloat(document.getElementById('setHomeLat')?.value);
  const homeLng   = parseFloat(document.getElementById('setHomeLng')?.value);
  const homeLabel = document.getElementById('setHomeLabel')?.value.trim() || '';
  const defAcres  = parseFloat(document.getElementById('setDefaultAcres')?.value);
  if (!isNaN(homeLat)) AppSettings.homeBaseLat   = homeLat;
  if (!isNaN(homeLng)) AppSettings.homeBaseLng   = homeLng;
  AppSettings.homeBaseLabel    = homeLabel;
  if (!isNaN(defAcres)) AppSettings.defaultDailyAcres = defAcres;
  // Per-pilot targets
  if (!AppSettings.pilotTargets) AppSettings.pilotTargets = {};
  DB.pilots.filter(p => p.Active === 'Yes').forEach(p => {
    const v = parseFloat(document.getElementById('setPT_' + p.PilotID)?.value);
    if (!isNaN(v)) AppSettings.pilotTargets[p.PilotID] = v;
  });
  saveSettings();
}


function _fmtCoord(lat, lng) {
  const la = parseFloat(lat), lo = parseFloat(lng);
  if (isNaN(la) || isNaN(lo)) return '—';
  return la.toFixed(5) + ', ' + lo.toFixed(5);
}

// ── SHARED PRINT UTILITIES ───────────────────────────────────────────────────

const _PRINT_CSS = `
<link href='https://fonts.googleapis.com/css2?family=DM+Sans:wght@300;400;500;600&family=DM+Mono:wght@400;500&display=swap' rel='stylesheet'>
<style>
  *, *::before, *::after { box-sizing: border-box; margin: 0; padding: 0; }
  body { font-family: 'DM Sans', sans-serif; font-size: 12px; color: #1a2332; background: #fff; line-height: 1.4; }
  .print-wrap { max-width: 900px; margin: 0 auto; padding: 18px 24px; }
  .print-header { display: flex; align-items: flex-start; justify-content: space-between; border-bottom: 2px solid #1a2332; padding-bottom: 10px; margin-bottom: 14px; }
  .print-logo { font-size: 20px; font-weight: 700; color: #1a2332; letter-spacing: 0.04em; }
  .print-logo span { color: #1a7fc4; }
  .print-meta { text-align: right; font-size: 11px; color: #555; }
  .print-meta strong { display: block; font-size: 13px; color: #1a2332; margin-bottom: 2px; }
  .section { margin-bottom: 14px; }
  .section-title { font-size: 10px; font-weight: 600; text-transform: uppercase; letter-spacing: 0.06em; color: #888; border-bottom: 1px solid #e0e0e0; padding-bottom: 4px; margin-bottom: 8px; }
  .order-card { border: 1px solid #dde2ea; border-radius: 6px; margin-bottom: 10px; overflow: hidden; page-break-inside: avoid; }
  .order-card-header { background: #f4f6f9; padding: 7px 12px; display: flex; justify-content: space-between; align-items: center; flex-wrap: wrap; gap: 4px; }
  .order-card-title { font-weight: 600; font-size: 13px; }
  .order-card-sub { font-size: 11px; color: #555; }
  .order-card-badge { font-size: 10px; font-weight: 600; padding: 2px 7px; border-radius: 99px; }
  .badge-scheduled { background: #e3f2fd; color: #1565c0; }
  .badge-completed { background: #e8f5e9; color: #2e7d32; }
  .badge-open      { background: #fff8e1; color: #f57f17; }
  .order-card-body { padding: 8px 12px; }
  .field-row { display: flex; align-items: baseline; gap: 10px; padding: 4px 0; border-bottom: 1px solid #f0f0f0; }
  .field-row:last-child { border-bottom: none; }
  .field-name { font-weight: 500; flex: 1; }
  .field-acres { font-family: 'DM Mono', monospace; font-size: 11px; color: #555; white-space: nowrap; }
  .prod-table { width: 100%; border-collapse: collapse; margin-top: 6px; font-size: 11px; }
  .prod-table th { text-align: left; padding: 3px 6px; background: #f9fafb; font-weight: 500; color: #555; border-bottom: 1px solid #e8e8e8; }
  .prod-table td { padding: 3px 6px; border-bottom: 1px solid #f4f4f4; }
  .prod-table tr:last-child td { border-bottom: none; }
  .by-customer { color: #2e7d32; font-weight: 500; }
  .field-map { width: 100%; height: 420px; border-radius: 6px; border: 1px solid #dde2ea; }
  .cust-table { width: 100%; border-collapse: collapse; font-size: 11px; }
  .cust-table th { text-align: left; padding: 4px 8px; background: #1a2332; color: #fff; font-size: 10px; font-weight: 500; letter-spacing: 0.04em; }
  .cust-table td { padding: 5px 8px; border-bottom: 1px solid #eee; vertical-align: top; }
  .cust-table tr:nth-child(even) td { background: #f9fafb; }
  .prod-chip { display: inline-block; background: #eef2f7; border-radius: 3px; padding: 1px 5px; margin: 1px 2px 1px 0; font-size: 10px; white-space: nowrap; }
  .prod-chip.by-customer { background: #e8f5e9; color: #2e7d32; }
  .summary-row { display: flex; gap: 24px; flex-wrap: wrap; padding: 8px 0; border-top: 1px solid #e0e0e0; margin-top: 4px; }
  .summary-item .summary-val { font-size: 16px; font-weight: 700; color: #1a2332; }
  .summary-item .summary-lbl { font-size: 10px; color: #888; }
  .day-table { width: 100%; border-collapse: collapse; font-size: 12px; }
  .day-table th { text-align: left; padding: 5px 8px; background: #1a2332; color: #fff; font-weight: 500; font-size: 10px; letter-spacing: 0.04em; }
  .day-table td { padding: 6px 8px; border-bottom: 1px solid #eee; vertical-align: top; }
  .day-table tr:nth-child(even) td { background: #f9fafb; }
  .num { font-family: 'DM Mono', monospace; }
  .row-num { display: inline-block; width: 20px; height: 20px; border-radius: 50%; text-align: center; line-height: 20px; font-size: 10px; font-weight: 700; margin-right: 4px; }
  .map-full { width: 100%; height: 420px; border-radius: 8px; border: 1px solid #dde2ea; margin-top: 10px; }
  .no-print-btn { display: inline-block; margin: 0 8px 16px 0; padding: 7px 14px; background: #1a7fc4; color: #fff; border: none; border-radius: 6px; cursor: pointer; font-size: 13px; font-weight: 500; font-family: inherit; }
  .no-print-btn.secondary { background: #fff; color: #1a2332; border: 1px solid #ccc; }
  @media print {
    .no-print-btn { display: none !important; }
    body { font-size: 11px; }
    .print-wrap { padding: 6px; max-width: 100%; }
    .order-card { page-break-inside: avoid; }
    .map-full { height: 380px; }
    .field-map { height: 380px; }
  }
</style>`;

const _LEAFLET_HEAD = `
<link rel='stylesheet' href='https://unpkg.com/leaflet@1.9.4/dist/leaflet.css'>
<script src='https://unpkg.com/leaflet@1.9.4/dist/leaflet.js'><\/script>`;

const _PRINT_UTILS_JS = `
function _fmtDate(s) {
  if (!s || s === '—') return '—';
  try {
    var d = /^\\d{4}-\\d{2}-\\d{2}$/.test(s) ? new Date(s + 'T12:00:00') : new Date(s);
    return d.toLocaleDateString('en-US', { month: 'short', day: 'numeric', year: 'numeric' });
  } catch(e) { return s; }
}
function _fmtAmt(amount, unit) {
  var u = (unit || '').toLowerCase().trim();
  var val;
  if (['fl oz','fl. oz','floz','oz'].includes(u)) {
    if (amount >= 128) { val = (amount/128).toFixed(2); u = 'gal'; }
    else if (amount >= 32) { val = (amount/32).toFixed(2); u = 'qt'; }
    else if (amount >= 16) { val = (amount/16).toFixed(2); u = 'pt'; }
    else val = amount.toFixed(1);
  } else if (u === 'lb' || u === 'lbs') {
    val = amount >= 2000 ? (amount/2000).toFixed(2) + ' ton' : amount.toFixed(2);
    if (amount >= 2000) return val;
  } else {
    val = amount % 1 === 0 ? String(amount) : amount.toFixed(2);
  }
  return val + ' ' + u;
}
function _fmtCoord(lat, lng) {
  var la = parseFloat(lat), lo = parseFloat(lng);
  if (isNaN(la) || isNaN(lo)) return '—';
  return la.toFixed(5) + ', ' + lo.toFixed(5);
}
function _parseKML(kml) {
  if (!kml) return [];
  var rings = [], re = /<coordinates>([\\s\\S]*?)<\\/coordinates>/gi, m;
  while ((m = re.exec(kml)) !== null) {
    var pts = m[1].trim().split(/\\s+/).map(function(c){
      var p = c.split(','); return p.length >= 2 ? { lat: parseFloat(p[1]), lng: parseFloat(p[0]) } : null;
    }).filter(Boolean);
    if (pts.length >= 3) rings.push(pts);
  }
  return rings;
}
function _addFieldToMap(map, field, color, label) {
  var rings = _parseKML(field.kml);
  var bounds = [];
  rings.forEach(function(pts) {
    var latlngs = pts.map(function(p){ return [p.lat, p.lng]; });
    L.polygon(latlngs, { color: color, weight: 2, fillColor: color, fillOpacity: 0.25 }).addTo(map);
    latlngs.forEach(function(ll){ bounds.push(ll); });
  });
  if (field.lat && field.lng && !isNaN(parseFloat(field.lat))) {
    var ll = [parseFloat(field.lat), parseFloat(field.lng)];
    if (label) L.marker(ll, { icon: L.divIcon({ className: '', iconSize: [22,22], iconAnchor: [11,11],
      html: '<div style="width:22px;height:22px;background:' + color + ';color:#fff;border-radius:50%;display:flex;align-items:center;justify-content:center;font-weight:700;font-size:11px;border:2px solid #fff;box-shadow:0 1px 4px rgba(0,0,0,0.4)">' + label + '</div>' })
    }).addTo(map);
    else if (!rings.length) bounds.push(ll);
  }
  return bounds;
}
function _makeSatMap(container) {
  var m = L.map(container, { zoomControl: true, scrollWheelZoom: false });
  L.tileLayer('https://server.arcgisonline.com/ArcGIS/rest/services/World_Imagery/MapServer/tile/{z}/{y}/{x}', { maxZoom: 19 }).addTo(m);
  L.tileLayer('https://server.arcgisonline.com/ArcGIS/rest/services/Reference/World_Transportation/MapServer/tile/{z}/{y}/{x}', { maxZoom: 19, opacity: 0.7 }).addTo(m);
  return m;
}`;

// ── CUSTOMER REPORT ───────────────────────────────────────────────────────────
function printCustomerReport() {
  const { from, to, label } = getReportDateRange();
  const pilotFilter  = document.getElementById('reportPilot')?.value  || '';
  const statusFilter = document.getElementById('reportStatus')?.value || '';

  const customerFilter = document.getElementById('reportCustomer')?.value || '';

  const filtered = DB.orders.filter(o => {
    const d = o.ScheduledDate || o.OrderDate || '';
    if (!d || d < from || d > to) return false;
    if (customerFilter && o.CustomerID !== customerFilter) return false;
    if (pilotFilter    && o.PilotID    !== pilotFilter)    return false;
    if (statusFilter   && o.Status     !== statusFilter)   return false;
    return true;
  }).sort((a,b) => (a.ScheduledDate||a.OrderDate||'').localeCompare(b.ScheduledDate||b.OrderDate||''));

  if (!filtered.length) { showToast('No orders in current filter to report', 'error'); return; }

  // Group by customer
  const custMap = {};
  filtered.forEach(o => {
    if (!custMap[o.CustomerID]) {
      custMap[o.CustomerID] = {
        cust: DB.customers.find(c => c.CustomerID === o.CustomerID),
        name: o.CustomerName, orders: []
      };
    }
    custMap[o.CustomerID].orders.push(o);
  });

  // Serialize all field/prod data needed in print window
  const fieldIds = new Set();
  filtered.forEach(o => DB.orderFields.filter(f=>f.OrderID===o.OrderID).forEach(f=>fieldIds.add(f.FieldID)));
  const fieldsData = [...fieldIds].map(id => {
    const f = DB.fields.find(x => x.FieldID === id);
    return f ? { id: f.FieldID, name: f.FieldName, acres: f.Acres, kml: f.PolygonKML, lat: f.CentroidLat, lng: f.CentroidLng } : null;
  }).filter(Boolean);

  const ordersData = filtered.map(o => ({
    id: o.OrderID, custId: o.CustomerID, custName: o.CustomerName,
    date: o.ScheduledDate || o.OrderDate, status: o.Status, crop: o.CropType,
    acres: o.TotalAcres, notes: o.Notes || '',
    fields: DB.orderFields.filter(f=>f.OrderID===o.OrderID).map(f=>({ fid: f.FieldID, name: f.FieldName, acres: f.Acres })),
    prods:  DB.orderProds.filter(p=>p.OrderID===o.OrderID).map(p=>({
      name: p.ProductName, rate: p.RatePerAcre, unit: p.Unit,
      total: p.TotalUnitsNeeded, by: p.SuppliedBy
    }))
  }));

  const custsData = Object.values(custMap).map(g => ({
    id: g.cust?.CustomerID || '', name: g.name,
    addr: g.cust ? [g.cust.Address, g.cust.City, g.cust.State, g.cust.Zip].filter(Boolean).join(', ') : '',
    phone: g.cust?.Phone || '', email: g.cust?.Email || '',
    orderIds: g.orders.map(o => o.OrderID)
  }));

  const today = new Date().toLocaleDateString('en-US',{month:'long',day:'numeric',year:'numeric'});
  const COLORS = ['#4FC3F7','#81C784','#FFB74D','#F48FB1','#CE93D8','#80DEEA','#FFCC02','#a5d6a7'];

  // Group: customer → date → [orders]
  const custDateMap = {};
  filtered.forEach(o => {
    const cid  = o.CustomerID;
    const date = o.ScheduledDate || o.OrderDate || 'Unknown Date';
    if (!custDateMap[cid]) custDateMap[cid] = {};
    if (!custDateMap[cid][date]) custDateMap[cid][date] = [];
    custDateMap[cid][date].push(o);
  });

  const blocks = [];
  Object.keys(custDateMap).forEach(cid => {
    const custRec = DB.customers.find(c => c.CustomerID === cid);
    const custName = custRec?.Name || filtered.find(o => o.CustomerID === cid)?.CustomerName || cid;
    const custAddr = custRec ? [custRec.Address, custRec.City, custRec.State, custRec.Zip].filter(Boolean).join(', ') : '';
    const custPhone = custRec?.Phone || '';
    Object.keys(custDateMap[cid]).sort().forEach(date => {
      const dayOrders = custDateMap[cid][date];
      let totalAcres = 0;
      const rows = dayOrders.map((o, idx) => {
        const oFields = DB.orderFields.filter(f => f.OrderID === o.OrderID);
        const oProds  = DB.orderProds.filter(p => p.OrderID === o.OrderID);
        const ac = parseFloat(o.TotalAcres || 0);
        totalAcres += ac;
        const fieldDbRows = oFields.map(f => DB.fields.find(x => x.FieldID === f.FieldID)).filter(Boolean);
        const mny = orderMoney(o);
        return {
          num: idx + 1, status: o.Status, crop: o.CropType || '—', acres: ac, notes: o.Notes || '',
          app: mny.app, chem: mny.chem, total: mny.total,
          fieldNames: oFields.map(f => f.FieldName).join(', ') || '—',
          prods: oProds.map(p => ({ name: p.ProductName, rate: p.RatePerAcre, unit: p.Unit, total: p.TotalUnitsNeeded, by: p.SuppliedBy,
            perAc: (mny.billsChem && p.SuppliedBy !== 'Customer' && parseFloat(p.Acres)) ? (parseFloat(p.TotalProductCost) || 0) / parseFloat(p.Acres) : null })),
          mapFields: fieldDbRows.map(f => ({ name: f.FieldName, kml: f.PolygonKML, lat: f.CentroidLat, lng: f.CentroidLng }))
        };
      });
      blocks.push({ cid, custName, custAddr, custPhone, date, rows, totalAcres });
    });
  });

  const html = `<!DOCTYPE html><html lang="en"><head><meta charset="UTF-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>Blue Raven Ag — Customer Report</title>
${_PRINT_CSS}
${_LEAFLET_HEAD}
<script>
${_PRINT_UTILS_JS}
var BLOCKS = ${JSON.stringify(blocks)};
var COLORS = ${JSON.stringify(COLORS)};
var SHOWPRICE = ${reportShowPrices() ? 'true' : 'false'};
var RANGE_LABEL = ${JSON.stringify(label + ' (' + from + ' to ' + to + ')')};
window.addEventListener('load', function() {
  BLOCKS.forEach(function(block, bi) {
    var container = document.getElementById('custmap_' + bi);
    if (!container) return;
    var m = _makeSatMap(container);
    var bounds = [];
    block.rows.forEach(function(r, ri) {
      var color = COLORS[ri % COLORS.length];
      r.mapFields.forEach(function(f) { var b = _addFieldToMap(m, f, color, r.num); bounds = bounds.concat(b); });
    });
    if (bounds.length) m.fitBounds(bounds, { padding: [20, 20], maxZoom: 16 });
  });
});
<\/script>
</head><body>
<div style="margin:16px">
  <button class="no-print-btn" onclick="window.print()">🖨 Print / Save PDF</button>
  <button class="no-print-btn secondary" onclick="window.close()">Close</button>
</div>
<div id="reportBody"></div>
<script>
(function() {
  var body = document.getElementById('reportBody');
  var fmtD = function(s) {
    if (!s || s === 'Unknown Date') return s;
    try { var d = /^\\d{4}-\\d{2}-\\d{2}$/.test(s) ? new Date(s + 'T12:00:00') : new Date(s);
      return d.toLocaleDateString('en-US', { weekday:'long', month:'long', day:'numeric', year:'numeric' }); } catch(e) { return s; }
  };
  var custSeen = {}, custTot = {};
  var M = function(n) { return '$' + (Math.round((n||0)*100)/100).toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 }); };
  BLOCKS.forEach(function(block, bi) {
    var ct = custTot[block.cid] = custTot[block.cid] || { n: 0, acres: 0, app: 0, chem: 0, total: 0, days: 0 };
    ct.days++;
    block.rows.forEach(function(r) { ct.n++; ct.acres += r.acres; ct.app += r.app || 0; ct.chem += r.chem || 0; ct.total += r.total || 0; });
    var newCust = !custSeen[block.cid]; custSeen[block.cid] = true;
    var html = '<div class="print-wrap" style="' + (bi > 0 ? 'page-break-before:always;' : '') + '">';
    html += '<div class="print-header"><div class="print-logo">BLUE <span>RAVEN</span> AG</div>';
    html += '<div class="print-meta"><strong>Customer Spray Report</strong> · ' + (newCust ? block.custName : block.custName + ' (cont.)') + '</div></div>';
    if (newCust) {
      html += '<div class="section"><div class="section-title">Customer</div>';
      html += '<div style="font-size:18px;font-weight:700;margin-bottom:4px">' + block.custName + '</div>';
      if (block.custAddr)  html += '<div style="color:#555;font-size:13px">' + block.custAddr  + '</div>';
      if (block.custPhone) html += '<div style="color:#555;font-size:13px">' + block.custPhone + '</div>';
      html += '</div>';
    }
    html += '<div class="section"><div class="section-title">Schedule Date</div>';
    html += '<div style="display:flex;gap:24px;flex-wrap:wrap">';
    html += '<div><div style="color:#888;font-size:12px">Date</div><div style="font-size:15px;font-weight:700">' + fmtD(block.date) + '</div></div>';
    html += '<div><div style="color:#888;font-size:12px">Orders</div><div style="font-size:15px;font-weight:700">' + block.rows.length + '</div></div>';
    html += '<div><div style="color:#888;font-size:12px">Total Acres</div><div style="font-size:15px;font-weight:700">' + block.totalAcres.toFixed(1) + '</div></div>';
    html += '</div></div>';
    html += '<div class="section"><div class="section-title">Field Map — ' + fmtD(block.date) + '</div>';
    html += '<div id="custmap_' + bi + '" class="field-map"></div></div>';
    html += '<div class="section"><div class="section-title">Fields &amp; Products</div>';
    html += '<table class="cust-table"><thead><tr><th>#</th><th>Fields</th><th>Acres</th><th>Crop</th><th>Products</th><th>Status</th>' + (SHOWPRICE ? '<th style="text-align:right">Application</th><th style="text-align:right">Chemical</th><th style="text-align:right">Total</th>' : '') + '</tr></thead><tbody>';
    var dayTot = 0;
    block.rows.forEach(function(r, ri) {
      var color = COLORS[ri % COLORS.length];
      var badge = r.status === 'Completed' ? 'completed' : r.status === 'Scheduled' ? 'scheduled' : 'open';
      var prodsHtml = r.prods.length
        ? r.prods.map(function(p) {
            var qty = _fmtAmt(parseFloat(p.total||0), p.unit);
            return '<span class="prod-chip' + (p.by === 'Customer' ? ' by-customer' : '') + '">' + p.name + ' ' + p.rate + ' ' + p.unit + '/ac (' + qty + ')' + (SHOWPRICE ? (p.by === 'Customer' ? ' · customer supplied' : (p.perAc !== null ? ' · ' + M(p.perAc) + '/ac' : '')) : '') + '</span>';
          }).join('')
        : '<span style="color:#aaa">—</span>';
      html += '<tr>';
      html += '<td><span class="row-num" style="background:' + color + '">' + r.num + '</span></td>';
      html += '<td><strong>' + r.fieldNames + '</strong>' + (r.notes ? '<br><span style="color:#888;font-size:10px">' + r.notes + '</span>' : '') + '</td>';
      html += '<td style="white-space:nowrap">' + r.acres.toFixed(1) + ' ac</td>';
      html += '<td>' + r.crop + '</td>';
      html += '<td>' + prodsHtml + '</td>';
      html += '<td><span class="order-card-badge badge-' + badge + '">' + r.status + '</span></td>';
      if (SHOWPRICE) {
        dayTot += r.total || 0;
        html += '<td class="num" style="text-align:right;white-space:nowrap">' + M(r.app) + '</td><td class="num" style="text-align:right;white-space:nowrap">' + M(r.chem) + '</td><td class="num" style="text-align:right;white-space:nowrap"><strong>' + M(r.total) + '</strong></td>';
      }
      html += '</tr>';
    });
    html += '</tbody></table>';
    // Summary row
    html += '<div style="display:flex;gap:20px;padding:6px 0;border-top:1px solid #e0e0e0;margin-top:6px;font-size:11px;color:#555">';
    html += '<span><strong>' + block.rows.length + '</strong> order' + (block.rows.length !== 1 ? 's' : '') + '</span>';
    html += '<span><strong>' + block.totalAcres.toFixed(1) + ' ac</strong> total</span>';
    if (SHOWPRICE) html += '<span><strong>' + M(dayTot) + '</strong> for this date' + (block.totalAcres ? ' · ' + M(dayTot / block.totalAcres) + '/ac' : '') + '</span>';
    html += '</div>';
    // Customer totals after the customer's last date
    var nextB = BLOCKS[bi + 1];
    if (SHOWPRICE && (!nextB || nextB.cid !== block.cid) && ct.days > 1) {
      html += '<div class="section" style="margin-top:14px"><div class="section-title">Totals · ' + block.custName + ' · ' + RANGE_LABEL + '</div>';
      html += '<div class="summary-row">';
      [[ct.n, 'Jobs'], [ct.acres.toFixed(1), 'Acres'], [M(ct.app), 'Application'], [M(ct.chem), 'Chemical'], [M(ct.total), 'Total'], [ct.acres ? M(ct.total / ct.acres) : '—', 'Avg per acre']].forEach(function(x) {
        html += '<div class="summary-item"><div class="summary-val">' + x[0] + '</div><div class="summary-lbl">' + x[1] + '</div></div>';
      });
      html += '</div></div>';
    }
    html += '</div>';
    body.insertAdjacentHTML('beforeend', html);
  });
})();
<\/script>
</body></html>`;

  showReport(html);
}


// ── ORDER MONEY (v4.9.2) ──────────────────────────────────────────────────────
// Application, chemical and total for an order. Chemical counts only lines I supply,
// and only on "+ Chemical" pricing. A saved EstimatedTotal wins (keeps special pricing).
function orderMoney(o) {
  const acres = orderAcres(o);
  const lines = DB.orderProds.filter(l => l.OrderID === o.OrderID);
  const billsChem = /chem/i.test(o.PricingType || '');
  const chem = billsChem ? lines.filter(l => l.SuppliedBy !== 'Customer').reduce((s, l) => s + (parseFloat(l.TotalProductCost) || 0), 0) : 0;
  const computed = (parseFloat(o.RatePerAcre) || 0) * acres + chem;
  const stored = parseFloat(o.EstimatedTotal);
  const total = stored > 0 ? stored : computed;
  const app = Math.max(0, total - chem);
  return { acres, app, chem, total, perAc: acres ? total / acres : 0, billsChem, lines };
}
function orderSeason(o) { return String(o.ScheduledDate || o.CompletedDate || o.OrderDate || '').slice(0, 4); }
function seasonOptions() {
  const yrs = [...new Set(DB.orders.map(orderSeason).filter(y => /^\d{4}$/.test(y)))].sort().reverse();
  return yrs.length ? yrs : [String(AppParams.currentSeason || new Date().getFullYear())];
}
function fillReportSeason() {
  const sel = document.getElementById('reportSeason');
  if (!sel) return;
  const prev = sel.value, yrs = seasonOptions();
  sel.innerHTML = yrs.map(y => `<option value="${y}">${y} season</option>`).join('');
  const cur = String(AppParams.currentSeason || '');
  sel.value = yrs.includes(prev) ? prev : (yrs.includes(cur) ? cur : yrs[0]);
}
function reportShowPrices() {
  const el = document.getElementById('reportPrices');
  return el ? el.checked : true;
}
function onReportPricesChange() {
  try { localStorage.setItem('br_report_prices', reportShowPrices() ? '1' : '0'); } catch (e) {}
}

// ── CUSTOMER SEASON SUMMARY (v4.9.2) ─────────────────────────────────────────
function printSeasonSummary() {
  fillReportSeason();
  const season = document.getElementById('reportSeason')?.value || String(AppParams.currentSeason);
  const customerFilter = document.getElementById('reportCustomer')?.value || '';
  const showPrices = reportShowPrices();
  const orders = DB.orders.filter(o => orderSeason(o) === season && (!customerFilter || o.CustomerID === customerFilter));
  if (!orders.length) { showToast('No orders for the ' + season + ' season' + (customerFilter ? ' for this customer' : ''), 'error'); return; }

  const esc = s => String(s ?? '').replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
  const $ = n => money(n);
  const ac = n => (Math.round((n || 0) * 10) / 10).toLocaleString('en-US', { minimumFractionDigits: 1, maximumFractionDigits: 1 });
  const d = s => s ? new Date(s + 'T12:00:00').toLocaleDateString('en-US', { month: 'short', day: 'numeric' }) : '—';
  const monthName = s => s ? new Date(s.slice(0, 7) + '-15T12:00:00').toLocaleDateString('en-US', { month: 'long' }) : 'No date';
  const mixName = o => {
    const t = DB.templates.find(x => x.TemplateID === o.TemplateUsed);
    if (t) return t.TemplateName;
    const ps = DB.orderProds.filter(l => l.OrderID === o.OrderID).map(l => l.ProductName);
    return ps.length ? ps.join(' + ') : 'Application only';
  };
  const mixShort = o => {
    const t = DB.templates.find(x => x.TemplateID === o.TemplateUsed);
    if (t && t.Program) return t.Program + (t.OptionNumber ? ' ' + t.OptionNumber : '');
    const n = mixName(o); return n.length > 28 ? n.slice(0, 26) + '…' : n;
  };
  const date = o => o.ScheduledDate || o.CompletedDate || o.OrderDate || '';
  const isDone = o => o.Status === 'Completed';
  const add = (a, m) => { a.n++; a.acres += m.acres; a.app += m.app; a.chem += m.chem; a.total += m.total; return a; };
  const zero = () => ({ n: 0, acres: 0, app: 0, chem: 0, total: 0 });
  const moneyCells = a => showPrices ? `<td class="r">${$(a.app)}</td><td class="r">${$(a.chem)}</td><td class="r"><strong>${$(a.total)}</strong></td><td class="r">${a.acres ? $(a.total / a.acres) : '—'}</td>` : '';
  const moneyHead = showPrices ? '<th class="r">Application</th><th class="r">Chemical</th><th class="r">Total</th><th class="r">$/ac</th>' : '';
  const today = new Date().toLocaleDateString('en-US', { month: 'long', day: 'numeric', year: 'numeric' });

  // group by customer
  const byCust = {};
  orders.forEach(o => { (byCust[o.CustomerID] = byCust[o.CustomerID] || []).push(o); });
  const custIds = Object.keys(byCust).sort((a, b) => (byCust[a][0].CustomerName || '').localeCompare(byCust[b][0].CustomerName || ''));

  let body = '';
  // Overview page when more than one customer
  if (custIds.length > 1) {
    const all = zero(); let rows = '';
    custIds.forEach(cid => {
      const a = zero(), done = zero(), inv = zero();
      byCust[cid].forEach(o => { const m = orderMoney(o); add(a, m); if (isDone(o)) { add(done, m); if (o.Invoiced === 'Yes') add(inv, m); } add(all, m); });
      rows += `<tr><td><strong>${esc(byCust[cid][0].CustomerName)}</strong></td><td class="r">${a.n}</td><td class="r">${ac(a.acres)}</td>${moneyCells(a)}${showPrices ? `<td class="r">${$(done.total - inv.total)}</td>` : ''}</tr>`;
    });
    body += `<div class="print-wrap"><div class="print-header"><div class="print-logo">BLUE <span>RAVEN</span> AG</div><div class="print-meta"><strong>${season} Season Summary</strong>All customers · ${today}</div></div>
      ${summaryCards(all)}
      <div class="section"><div class="section-title">By customer</div><table class="ss-table"><thead><tr><th>Customer</th><th class="r">Jobs</th><th class="r">Acres</th>${moneyHead}${showPrices ? '<th class="r">Done, not invoiced</th>' : ''}</tr></thead>
      <tbody>${rows}<tr class="tot"><td>Total</td><td class="r">${all.n}</td><td class="r">${ac(all.acres)}</td>${moneyCells(all)}${showPrices ? '<td></td>' : ''}</tr></tbody></table></div></div>`;
  }

  function summaryCards(a, extra) {
    const card = (v, l) => `<div class="ss-card"><div class="ss-val">${v}</div><div class="ss-lbl">${l}</div></div>`;
    return `<div class="ss-cards">${extra || ''}${card(a.n, 'Applications')}${card(ac(a.acres), 'Acres applied')}${showPrices ? card($(a.app), 'Application') + card($(a.chem), 'Chemical') + card($(a.total), 'Total') + card(a.acres ? $(a.total / a.acres) : '—', 'Avg per acre') : ''}</div>`;
  }

  custIds.forEach((cid, ci) => {
    const list = byCust[cid].sort((a, b) => date(a).localeCompare(date(b)));
    const cust = DB.customers.find(c => c.CustomerID === cid);
    const name = cust?.Name || list[0].CustomerName;
    const addr = cust ? [cust.Address, cust.City, cust.State, cust.Zip].filter(Boolean).join(', ') : '';
    const tot = zero(), done = zero(), planned = zero(), inv = zero();
    const byMix = {}, byField = {}, byMonth = {}, prods = {};
    list.forEach(o => {
      const m = orderMoney(o);
      add(tot, m); add(isDone(o) ? done : planned, m); if (isDone(o) && o.Invoiced === 'Yes') add(inv, m);
      const mk = mixName(o);
      byMix[mk] = byMix[mk] || Object.assign(zero(), { crop: o.CropType || '', first: date(o), last: date(o) });
      add(byMix[mk], m); if (date(o) && date(o) < byMix[mk].first) byMix[mk].first = date(o); if (date(o) > byMix[mk].last) byMix[mk].last = date(o);
      const mo = (date(o) || '').slice(0, 7) || 'zz';
      byMonth[mo] = byMonth[mo] || zero(); add(byMonth[mo], m);
      // split the order across its fields by field acres
      const ofs = DB.orderFields.filter(f => f.OrderID === o.OrderID);
      const fAcSum = ofs.reduce((s, f) => s + (parseFloat(f.Acres) || 0), 0);
      (ofs.length ? ofs : [{ FieldID: 'none-' + o.OrderID, FieldName: '(no field)', Acres: m.acres }]).forEach(f => {
        const share = fAcSum ? (parseFloat(f.Acres) || 0) / fAcSum : 1 / Math.max(1, ofs.length);
        const k = f.FieldID || f.FieldName;
        const rec = DB.fields.find(x => x.FieldID === f.FieldID);
        byField[k] = byField[k] || { name: f.FieldName || rec?.FieldName || '—', acres: parseFloat(rec?.Acres || f.Acres) || 0, crops: new Set(), passes: [], total: 0, app: 0, chem: 0 };
        byField[k].crops.add(o.CropType || '');
        byField[k].passes.push(mixShort(o) + ' (' + d(date(o)) + ')');
        byField[k].total += m.total * share; byField[k].app += m.app * share; byField[k].chem += m.chem * share;
      });
      m.lines.forEach(l => {
        const fam = unitFamily(l.Unit);
        const k = l.ProductName + '|' + (l.SuppliedBy === 'Customer' ? 'Customer' : 'Me');
        prods[k] = prods[k] || { name: l.ProductName, by: l.SuppliedBy === 'Customer' ? 'Customer' : 'Blue Raven', fam, qty: 0, unit: l.Unit, cost: 0, acres: 0 };
        const q = parseFloat(l.TotalUnitsNeeded) || 0;
        prods[k].qty += fam === 'liquid' ? convertAmount(q, l.Unit, 'fl oz') : fam === 'dry' ? convertAmount(q, l.Unit, 'lb') : q;
        if (fam !== 'other') prods[k].unit = fam === 'liquid' ? 'fl oz' : 'lb';
        if (m.billsChem && l.SuppliedBy !== 'Customer') prods[k].cost += parseFloat(l.TotalProductCost) || 0;
        prods[k].acres += parseFloat(l.Acres) || m.acres;
      });
    });
    const fieldAcres = Object.values(byField).reduce((s, f) => s + f.acres, 0);
    const extraCards = `<div class="ss-card"><div class="ss-val">${Object.keys(byField).length}</div><div class="ss-lbl">Fields · ${ac(fieldAcres)} ac</div></div>`;

    let h = `<div class="print-wrap" style="${ci > 0 || custIds.length > 1 ? 'page-break-before:always;' : ''}">
      <div class="print-header"><div class="print-logo">BLUE <span>RAVEN</span> AG</div><div class="print-meta"><strong>${season} Season Summary</strong>${esc(name)} · ${today}</div></div>
      <div class="section"><div style="font-size:18px;font-weight:700">${esc(name)}</div>${addr ? `<div style="color:#555">${esc(addr)}</div>` : ''}${cust?.Phone ? `<div style="color:#555">${esc(cust.Phone)}</div>` : ''}</div>
      ${summaryCards(tot, extraCards)}
      <div class="ss-status">${done.n ? `<span><strong>${done.n}</strong> completed${showPrices ? ' · ' + $(done.total) : ''}</span>` : ''}${planned.n ? `<span><strong>${planned.n}</strong> planned / open${showPrices ? ' · ' + $(planned.total) : ''}</span>` : ''}${showPrices && done.n ? `<span>Invoiced ${$(inv.total)} · not yet invoiced ${$(done.total - inv.total)}</span>` : ''}</div>`;

    // By application (mix)
    const mixRows = Object.entries(byMix).sort((a, b) => (a[1].first || '').localeCompare(b[1].first || ''));
    h += `<div class="section"><div class="section-title">By application</div><table class="ss-table"><thead><tr><th>Mix</th><th>Crop</th><th>When</th><th class="r">Jobs</th><th class="r">Acres</th>${moneyHead}</tr></thead><tbody>
      ${mixRows.map(([k, a]) => `<tr><td>${esc(k)}</td><td>${esc(a.crop)}</td><td>${a.first ? d(a.first) + (a.last !== a.first ? ' – ' + d(a.last) : '') : '—'}</td><td class="r">${a.n}</td><td class="r">${ac(a.acres)}</td>${moneyCells(a)}</tr>`).join('')}
      <tr class="tot"><td>Total</td><td></td><td></td><td class="r">${tot.n}</td><td class="r">${ac(tot.acres)}</td>${moneyCells(tot)}</tr></tbody></table></div>`;

    // By field
    const fRows = Object.values(byField).sort((a, b) => a.name.localeCompare(b.name, undefined, { numeric: true }));
    h += `<div class="section"><div class="section-title">By field</div><table class="ss-table"><thead><tr><th>Field</th><th>Crop</th><th class="r">Acres</th><th>Applications</th>${showPrices ? '<th class="r">Total</th><th class="r">$/field ac</th>' : ''}</tr></thead><tbody>
      ${fRows.map(f => `<tr><td><strong>${esc(f.name)}</strong></td><td>${esc([...f.crops].filter(Boolean).join(', '))}</td><td class="r">${ac(f.acres)}</td><td class="small">${f.passes.map(esc).join('<br>')}</td>${showPrices ? `<td class="r">${$(f.total)}</td><td class="r">${f.acres ? $(f.total / f.acres) : '—'}</td>` : ''}</tr>`).join('')}
      </tbody></table></div>`;

    // Products
    const pRows = Object.values(prods).sort((a, b) => a.by.localeCompare(b.by) || a.name.localeCompare(b.name));
    if (pRows.length) {
      const qty = p => p.fam === 'liquid' ? (p.qty >= 128 ? (p.qty / 128).toFixed(1) + ' gal' : p.qty.toFixed(1) + ' fl oz') : p.fam === 'dry' ? p.qty.toFixed(1) + ' lb' : p.qty.toFixed(1) + ' ' + p.unit;
      h += `<div class="section"><div class="section-title">Products for the season</div><table class="ss-table"><thead><tr><th>Product</th><th>Supplied by</th><th class="r">Acres</th><th class="r">Total amount</th>${showPrices ? '<th class="r">Charged</th>' : ''}</tr></thead><tbody>
        ${pRows.map(p => `<tr><td>${esc(p.name)}</td><td>${p.by}</td><td class="r">${ac(p.acres)}</td><td class="r">${qty(p)}</td>${showPrices ? `<td class="r">${p.cost ? $(p.cost) : '—'}</td>` : ''}</tr>`).join('')}
        ${showPrices ? `<tr class="tot"><td>Total</td><td></td><td></td><td></td><td class="r">${$(pRows.reduce((s, p) => s + p.cost, 0))}</td></tr>` : ''}</tbody></table></div>`;
    }

    // By month
    const mRows = Object.entries(byMonth).sort((a, b) => a[0].localeCompare(b[0]));
    if (mRows.length > 1) h += `<div class="section"><div class="section-title">By month</div><table class="ss-table"><thead><tr><th>Month</th><th class="r">Jobs</th><th class="r">Acres</th>${moneyHead}</tr></thead><tbody>
      ${mRows.map(([k, a]) => `<tr><td>${k === 'zz' ? 'No date' : monthName(k)}</td><td class="r">${a.n}</td><td class="r">${ac(a.acres)}</td>${moneyCells(a)}</tr>`).join('')}</tbody></table></div>`;

    // Job list
    h += `<div class="section" style="page-break-before:always"><div class="section-title">All jobs · ${esc(name)} · ${season}</div><table class="ss-table"><thead><tr><th>Date</th><th>Field</th><th>Mix</th><th class="r">Acres</th>${showPrices ? '<th class="r">Application</th><th class="r">Chemical</th><th class="r">Total</th>' : ''}<th>Status</th></tr></thead><tbody>
      ${list.map(o => { const m = orderMoney(o); return `<tr><td>${d(date(o))}</td><td>${esc(DB.orderFields.filter(f => f.OrderID === o.OrderID).map(f => f.FieldName).join(', ') || '—')}</td><td class="small">${esc(mixName(o))}</td><td class="r">${ac(m.acres)}</td>${showPrices ? `<td class="r">${$(m.app)}</td><td class="r">${$(m.chem)}</td><td class="r">${$(m.total)}</td>` : ''}<td class="small">${esc(o.Status)}${isDone(o) ? (o.Invoiced === 'Yes' ? ' · invoiced' : ' · not invoiced') : ''}</td></tr>`; }).join('')}
      <tr class="tot"><td>Total</td><td></td><td></td><td class="r">${ac(tot.acres)}</td>${showPrices ? `<td class="r">${$(tot.app)}</td><td class="r">${$(tot.chem)}</td><td class="r">${$(tot.total)}</td>` : ''}<td></td></tr></tbody></table>
      ${showPrices ? '<div class="ss-note">Planned and open jobs are estimates at current pricing. Chemical is charged only on products Blue Raven supplies.</div>' : ''}</div></div>`;
    body += h;
  });

  const css = `<style>
    .ss-cards { display:flex; flex-wrap:wrap; gap:8px; margin:6px 0 10px; }
    .ss-card { border:1px solid #dde2ea; border-radius:6px; padding:6px 10px; min-width:105px; }
    .ss-val { font-size:16px; font-weight:700; color:#1a2332; }
    .ss-lbl { font-size:10px; color:#888; }
    .ss-status { display:flex; flex-wrap:wrap; gap:16px; font-size:11px; color:#555; margin-bottom:12px; }
    .ss-table { width:100%; border-collapse:collapse; font-size:11px; }
    .ss-table th { text-align:left; padding:4px 6px; background:#1a2332; color:#fff; font-size:10px; font-weight:500; }
    .ss-table td { padding:4px 6px; border-bottom:1px solid #eee; vertical-align:top; }
    .ss-table tr:nth-child(even) td { background:#f9fafb; }
    .ss-table .r { text-align:right; white-space:nowrap; font-family:'DM Mono', monospace; }
    .ss-table th.r { font-family:inherit; }
    .ss-table .small { font-size:10px; color:#444; }
    .ss-table tr.tot td { font-weight:700; border-top:2px solid #1a2332; background:#fff; }
    .ss-note { font-size:10px; color:#777; margin-top:8px; }
    @media print { .ss-table tr { page-break-inside:avoid; } }
  </style>`;
  showReport(`<!DOCTYPE html><html lang="en"><head><meta charset="UTF-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>Blue Raven Ag — ${season} Season Summary</title>${_PRINT_CSS}${css}</head><body>${body}</body></html>`);
}

// ── PILOT DAY SHEET ───────────────────────────────────────────────────────────
function printPilotSheet(forDate) {
  const { from, to, label } = forDate ? { from: forDate, to: forDate, label: fmtDate(forDate) } : getReportDateRange();
  const pilotFilter    = forDate ? '' : (document.getElementById('reportPilot')?.value    || '');
  const statusFilter   = forDate ? '' : (document.getElementById('reportStatus')?.value   || '');
  const customerFilter = forDate ? '' : (document.getElementById('reportCustomer')?.value || '');

  const filtered = DB.orders.filter(o => {
    const d = o.ScheduledDate || o.OrderDate || '';
    if (!d || d < from || d > to) return false;
    if (customerFilter && o.CustomerID !== customerFilter) return false;
    if (pilotFilter    && o.PilotID    !== pilotFilter)    return false;
    if (statusFilter   && o.Status     !== statusFilter)   return false;
    return true;
  }).sort((a,b) => {
    // Sort by pilot, then date
    const pa = a.PilotName || '', pb = b.PilotName || '';
    if (pa !== pb) return pa.localeCompare(pb);
    return (a.ScheduledDate||a.OrderDate||'').localeCompare(b.ScheduledDate||b.OrderDate||'');
  });

  if (!filtered.length) { showToast(forDate ? 'Nothing scheduled for ' + fmtDate(forDate) : 'No orders in current filter for day sheet', 'error'); return; }

  // Group: pilot → date → [orders]
  const pilotDayMap = {};
  filtered.forEach(o => {
    const pid  = o.PilotID || 'unassigned';
    const date = o.ScheduledDate || o.OrderDate || 'Unknown Date';
    if (!pilotDayMap[pid]) pilotDayMap[pid] = {};
    if (!pilotDayMap[pid][date]) pilotDayMap[pid][date] = [];
    pilotDayMap[pid][date].push(o);
  });

  // Build rowsData per pilot-day block
  // Each block: { pilotId, pilotName, pilotPhone, pilotCert, date, rows[], totalAcres }
  const blocks = [];
  // Sort pilots alphabetically by name, then dates chronologically within each pilot
  const sortedPilotIds = Object.keys(pilotDayMap).sort((a, b) => {
    const nameA = DB.pilots.find(p => p.PilotID === a)?.Name || filtered.find(o=>o.PilotID===a)?.PilotName || 'Unassigned';
    const nameB = DB.pilots.find(p => p.PilotID === b)?.Name || filtered.find(o=>o.PilotID===b)?.PilotName || 'Unassigned';
    return nameA.localeCompare(nameB);
  });
  sortedPilotIds.forEach(pid => {
    const pilotRec  = DB.pilots.find(p => p.PilotID === pid);
    const pilotName = pilotRec?.Name  || filtered.find(o=>o.PilotID===pid)?.PilotName || 'Unassigned';
    const pilotPhone= pilotRec?.Phone || '';
    const pilotCert = pilotRec?.FAA_Part107_Num || '';

    Object.keys(pilotDayMap[pid]).sort().forEach(date => {
      // Apply schedule order set in smart scheduler (stored in localStorage)
      let dayOrders = pilotDayMap[pid][date];
      const routeOrder = getScheduleOrder(date, pid);
      if (routeOrder) {
        dayOrders = [
          ...routeOrder.map(id => dayOrders.find(o => o.OrderID === id)).filter(Boolean),
          ...dayOrders.filter(o => !routeOrder.includes(o.OrderID))
        ];
      }
      let totalAcres = 0;
      const rows = dayOrders.map((o, idx) => {
        const oFields  = DB.orderFields.filter(f => f.OrderID === o.OrderID);
        const oProds   = DB.orderProds.filter(p => p.OrderID === o.OrderID);
        const tmpl     = DB.templates.find(t => t.TemplateID === o.TemplateUsed);
        const ac       = parseFloat(o.TotalAcres || 0);
        totalAcres    += ac;
        const fieldDbRows = oFields.map(f => DB.fields.find(x => x.FieldID === f.FieldID)).filter(Boolean);
        return {
          num:        idx + 1,
          custName:   o.CustomerName,
          fieldNames: oFields.map(f => f.FieldName).join(', ') || '—',
          crop:       o.CropType || '—',
          acres:      ac,
          mix:        tmpl ? tmpl.TemplateName : (oProds.length ? 'Custom mix' : 'None'),
          prods:      oProds.map(p => p.ProductName + ' @ ' + p.RatePerAcre + ' ' + p.Unit + '/ac').join(' | '),
          coords:     fieldDbRows.map(f => _fmtCoord(f.CentroidLat, f.CentroidLng)).join(' / '),
          notes:      o.Notes || '',
          mapFields:  fieldDbRows.map(f => ({ name: f.FieldName, kml: f.PolygonKML, lat: f.CentroidLat, lng: f.CentroidLng }))
        };
      });
      blocks.push({ pilotId: pid, pilotName, pilotPhone, pilotCert, date, rows, totalAcres });
    });
  });

  const today  = new Date().toLocaleDateString('en-US',{month:'long',day:'numeric',year:'numeric'});
  const COLORS = ['#4FC3F7','#81C784','#FFB74D','#F48FB1','#CE93D8','#80DEEA','#FFCC02','#a5d6a7'];

  const html = `<!DOCTYPE html><html lang="en"><head><meta charset="UTF-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>Blue Raven Ag — Pilot Day Sheet</title>
${_PRINT_CSS}
${_LEAFLET_HEAD}
<script>
${_PRINT_UTILS_JS}
var BLOCKS = ${JSON.stringify(blocks)};
var COLORS = ${JSON.stringify(COLORS)};
window.addEventListener('load', function() {
  BLOCKS.forEach(function(block, bi) {
    var container = document.getElementById('daymap_' + bi);
    if (!container) return;
    var m = _makeSatMap(container);
    var bounds = [];
    block.rows.forEach(function(r) {
      var color = COLORS[(r.num - 1) % COLORS.length];
      r.mapFields.forEach(function(f) {
        var b = _addFieldToMap(m, f, color, r.num);
        bounds = bounds.concat(b);
      });
    });
    if (bounds.length) m.fitBounds(bounds, { padding: [30, 30] });
  });
});
<\/script>
</head><body>
<div style="margin:16px">
  <button class="no-print-btn" onclick="window.print()">🖨 Print / Save PDF</button>
  <button class="no-print-btn secondary" onclick="window.close()">Close</button>
</div>
<div id="sheetBody"></div>
<script>
(function() {
  var body = document.getElementById('sheetBody');
  BLOCKS.forEach(function(block, bi) {
    var fmtDate = function(s) {
      if (!s || s === 'Unknown Date') return s;
      try {
        var d = /^\\d{4}-\\d{2}-\\d{2}$/.test(s) ? new Date(s + 'T12:00:00') : new Date(s);
        return d.toLocaleDateString('en-US', { weekday:'long', month:'long', day:'numeric', year:'numeric' });
      } catch(e) { return s; }
    };
    var isFirstBlock = bi === 0;
    var html = '<div class="print-wrap" style="' + (isFirstBlock ? '' : 'page-break-before:always') + '">';
    // Header
    html += '<div class="print-header"><div class="print-logo">BLUE <span>RAVEN</span> AG</div>';
    html += '<div class="print-meta"><strong>Pilot Day Sheet</strong>' + new Date().toLocaleDateString('en-US',{month:'long',day:'numeric',year:'numeric'}) + '</div></div>';
    // Pilot + date summary
    html += '<div class="section"><div class="section-title">Pilot &amp; Date</div>';
    html += '<div style="display:flex;gap:28px;flex-wrap:wrap">';
    html += '<div><div style="color:#888;font-size:12px">Pilot</div><div style="font-size:15px;font-weight:700">' + block.pilotName + '</div>';
    if (block.pilotPhone) html += '<div style="font-size:12px;color:#555">' + block.pilotPhone + '</div>';
    if (block.pilotCert)  html += '<div style="font-size:11px;color:#888">FAA Part 107: ' + block.pilotCert + '</div>';
    html += '</div>';
    html += '<div><div style="color:#888;font-size:12px">Date</div><div style="font-size:15px;font-weight:700">' + fmtDate(block.date) + '</div></div>';
    html += '<div><div style="color:#888;font-size:12px">Orders</div><div style="font-size:15px;font-weight:700">' + block.rows.length + '</div></div>';
    html += '<div><div style="color:#888;font-size:12px">Total Acres</div><div style="font-size:15px;font-weight:700">' + block.totalAcres.toFixed(1) + '</div></div>';
    html += '</div></div>';
    // Table
    html += '<div class="section"><div class="section-title">Field Schedule</div><div style="overflow-x:auto">';
    html += '<table class="day-table"><thead><tr><th>#</th><th>Customer</th><th>Fields / Notes</th><th>Crop</th><th>Acres</th><th>Mix Template</th><th>Products</th><th>GPS Coords</th></tr></thead><tbody>';
    block.rows.forEach(function(r) {
      var color = COLORS[(r.num - 1) % COLORS.length];
      html += '<tr>';
      html += '<td><span class="row-num" style="background:' + color + '">' + r.num + '</span></td>';
      html += '<td>' + r.custName + '</td>';
      html += '<td><strong>' + r.fieldNames + '</strong>' + (r.notes ? '<br><span style="color:#888;font-size:11px">' + r.notes + '</span>' : '') + '</td>';
      html += '<td>' + r.crop + '</td>';
      html += '<td class="num">' + r.acres.toFixed(1) + '</td>';
      html += '<td style="font-size:11px">' + r.mix + '</td>';
      html += '<td style="font-size:11px">' + (r.prods || '—') + '</td>';
      html += '<td class="num" style="font-size:11px">' + (r.coords || '—') + '</td>';
      html += '</tr>';
    });
    html += '</tbody></table></div></div>';
    // Map
    html += '<div class="section"><div class="section-title">Field Map — numbered markers match schedule above</div>';
    html += '<div id="daymap_' + bi + '" class="map-full"></div></div>';
    html += '</div>'; // print-wrap
    body.insertAdjacentHTML('beforeend', html);
  });
})();
<\/script>
</body></html>`;

  showReport(html);
}



// ── GDU FUNGICIDE PREDICTOR ──────────────────────────────────────────────────
let gduResults  = [];   // cached results, persisted to localStorage
let gduRunning  = false;

function loadPersistedGDU() {
  try {
    const raw = localStorage.getItem('blueraven_gdu');
    if (!raw) return;
    const { results, ts, ver } = JSON.parse(raw);
    if (!results?.length) return;
    // Invalidate cache if version doesn't match (code changed) or older than 7 days
    if (ver !== '4.3b') return;
    const age = (Date.now() - new Date(ts).getTime()) / 3600000;
    if (age > 168) return;
    gduResults = results;
    const lastRun = document.getElementById('gduLastRun');
    if (lastRun) lastRun.textContent = 'Last run ' + new Date(ts).toLocaleDateString('en-US', { month:'short', day:'numeric', hour:'numeric', minute:'2-digit' });
  } catch(e) { console.warn('GDU load failed:', e); }
}

function switchGDUTab(tab, el) {
  document.querySelectorAll('.gdu-tab').forEach(t => t.classList.remove('active'));
  document.querySelectorAll('#view-gdu .tab-content').forEach(t => t.classList.remove('active'));
  if (el) el.classList.add('active');
  document.getElementById('gduTab-' + tab).classList.add('active');
  if (tab === 'timeline') renderGDUTimeline();
}

function renderGDU() {
  const container = document.getElementById('gduContent');
  if (!container) return;

  // Find all corn orders with planting date + RM set
  const cornOrders = DB.orders.filter(o =>
    o.CropType === 'Corn' && o.PlantingDate && o.RelativeMaturity &&
    o.Status !== 'Completed'
  );

  if (!cornOrders.length) {
    container.innerHTML = `<div class="empty-state">No active corn orders with Planting Date and RM set.<br>
      Add these fields to your corn orders to enable GDU prediction.</div>`;
    return;
  }

  // Show order list with run button if no results yet
  if (!gduResults.length) {
    container.innerHTML = `
      <div class="gdu-intro">
        <p>Found <strong>${cornOrders.length}</strong> active corn order${cornOrders.length !== 1 ? 's' : ''} with planting data.</p>
        <p style="color:var(--text-sub);font-size:0.85rem;margin-top:0.25rem">
          Fetches daily temps from Open-Meteo (free) from each field's planting date through today + 14-day forecast.
        </p>
        <button class="btn-primary" style="margin-top:0.75rem" onclick="runGDUAnalysis()">
          🌽 Run GDU Analysis
        </button>
      </div>
      <div class="gdu-order-preview">
        ${cornOrders.map(o => {
          const fields = DB.orderFields.filter(f => f.OrderID === o.OrderID);
          return `<div class="gdu-preview-row">
            <span>${o.OrderID} — ${o.CustomerName}</span>
            <span style="color:var(--text-sub);font-size:0.8rem">
              RM ${o.RelativeMaturity} · Planted ${GDUCalc.fmtDate(o.PlantingDate)} · 
              ${fields.map(f=>f.FieldName).join(', ') || '—'}
            </span>
          </div>`;
        }).join('')}
      </div>`;
    return;
  }

  // Show results
  container.innerHTML = `
    <div style="display:flex;align-items:center;gap:0.75rem;margin-bottom:0.75rem;flex-wrap:wrap">
      <button class="btn-secondary" onclick="runGDUAnalysis()">🔄 Refresh Analysis</button>
      <span style="font-size:0.8rem;color:var(--text-sub)" id="gduLastRun"></span>
    </div>
    <div style="display:flex;gap:0.5rem;flex-wrap:wrap;margin-bottom:1rem;align-items:center">
      <input class="filter-input" type="text" id="gduFilterText" placeholder="Filter customer / field..." style="max-width:220px" oninput="renderGDUFiltered()">
      <select class="filter-select" id="gduSortBy" onchange="renderGDUFiltered()" style="max-width:200px">
        <option value="urgency">Sort: Urgency</option>
        <option value="customer">Sort: Customer</option>
        <option value="target">Sort: Target Date</option>
        <option value="scheduled">Sort: Scheduled Date</option>
      </select>
    </div>
    <div id="gduCardContainer"></div>`;
  renderGDUFiltered();
}

function renderGDUCards(results) {
  const filterText = (document.getElementById('gduFilterText')?.value || '').toLowerCase();
  const sortBy     = document.getElementById('gduSortBy')?.value || 'urgency';

  let filtered = results.filter(r => {
    if (!filterText) return true;
    return (r.customerName || '').toLowerCase().includes(filterText) ||
           (r.fieldNames   || '').toLowerCase().includes(filterText);
  });

  filtered.sort((a, b) => {
    if (sortBy === 'customer')  return (a.customerName||'').localeCompare(b.customerName||'');
    if (sortBy === 'target')    return (a.targetDate||'').localeCompare(b.targetDate||'');
    if (sortBy === 'scheduled') {
      const aD = DB.orders.find(o=>o.OrderID===a.orderId)?.ScheduledDate || '';
      const bD = DB.orders.find(o=>o.OrderID===b.orderId)?.ScheduledDate || '';
      return aD.localeCompare(bD);
    }
    return (b.pctToVT || 0) - (a.pctToVT || 0); // urgency
  });

  return filtered.map(r => renderGDUCard(r)).join('') || '<div class="empty-state">No results match filter</div>';
}

function renderGDUFiltered() {
  const container = document.getElementById('gduCardContainer');
  if (container) container.innerHTML = renderGDUCards(gduResults);
}

function renderGDUCard(r) {
  if (r.error) {
    return `<div class="gdu-card error">
      <div class="gdu-card-header">${r.orderId || 'Unknown'} — ${r.customerName || ''}</div>
      <div style="color:var(--danger);font-size:0.85rem">${r.error}</div>
    </div>`;
  }

  const urgency    = GDUCalc.urgencyClass(r);
  const barWidth   = Math.min(100, r.pctToVT) + '%';
  // Mark window start (VT onset, 80%) and end (R1/R2, 105%) on bar
  const winStartPct = Math.min(100, r.windowStartGDU / r.vtGDU * 100) + '%';
  const winEndPct   = Math.min(100, r.windowEndGDU   / r.vtGDU * 100) + '%';
  const vtPct       = '100%';

  // Find the order for this result to get scheduled date
  const order = DB.orders.find(o => o.OrderID === r.orderId);
  const scheduledDate = order?.ScheduledDate || '';
  const scheduledDisp = scheduledDate ? GDUCalc.fmtDate(scheduledDate) : 'Not set';

  const statusMsg = r.pctToVT >= 105
    ? '⚠ Past R1 — fungicide window closing'
    : r.pctToVT >= 100
    ? '✅ At VT — ideal window open now'
    : r.pctToVT >= 80
    ? '⚡ Approaching VT — apply soon'
    : r.targetProjected
    ? `Projected application: <strong>${GDUCalc.fmtDate(r.targetDate)}</strong>`
    : `Target date: <strong>${GDUCalc.fmtDate(r.targetDate)}</strong>`;

  const schedMatchesTarget = scheduledDate === r.targetDate;

  return `<div class="gdu-card ${urgency}">
    <div class="gdu-card-header">
      <div>
        <div class="gdu-card-title">${r.customerName} — ${r.fieldNames}</div>
        <div class="gdu-card-sub">${r.orderId} · RM ${r.rm} · Planted ${GDUCalc.fmtDate(r.plantDate)} · ${r.stage}</div>
      </div>
      <div class="gdu-card-gdu">
        <div class="gdu-val">${r.currentGDU}</div>
        <div class="gdu-lbl">GDU today</div>
      </div>
    </div>

    <div class="gdu-progress-wrap">
      <div class="gdu-progress-bar">
        <div class="gdu-progress-fill" style="width:${barWidth}"></div>
        <!-- VT-R1 window band -->
        <div class="gdu-window-band" style="left:${winStartPct};width:${Math.min(100,r.windowEndGDU/r.vtGDU*100) - Math.min(100,r.windowStartGDU/r.vtGDU*100)}%" title="VT–R1 fungicide window"></div>
        <div class="gdu-vt-label" style="left:${vtPct}" title="VT — Begin applying">VT</div>
      </div>
      <div class="gdu-progress-labels">
        <span>Planting</span>
        <span style="color:var(--warn);font-size:0.68rem">▓ Fungicide window (VT→R1)</span>
        <span>VT=${r.vtGDU} GDU</span>
      </div>
    </div>

    <div class="gdu-window-row">
      <div class="gdu-window-item">
        <span class="gdu-window-lbl">Window opens (VT)</span>
        <span class="gdu-window-val">${GDUCalc.fmtDate(r.vtDate)}</span>
      </div>
      <div class="gdu-window-item target">
        <span class="gdu-window-lbl">🎯 Peak (VT-R1)</span>
        <span class="gdu-window-val">${GDUCalc.fmtDate(r.targetDate)}${r.targetProjected ? ' *' : ''}</span>
      </div>
      <div class="gdu-window-item">
        <span class="gdu-window-lbl">Window closes (R2)</span>
        <span class="gdu-window-val">${GDUCalc.fmtDate(r.windowEnd)}</span>
      </div>
    </div>

    <div class="gdu-scheduled-row">
      <div>
        <span class="gdu-window-lbl">Scheduled date</span>
        <span class="gdu-scheduled-val ${scheduledDate ? '' : 'unset'}">${scheduledDisp}</span>
      </div>
      <div style="display:flex;gap:0.5rem;align-items:center;flex-wrap:wrap">
        <button class="btn-secondary gdu-set-btn" onclick="toggleGDUDatePicker('${r.orderId}')">
          📅 Set Date
        </button>
        <button class="btn-secondary gdu-set-btn" onclick="emailGDUSummary('${r.orderId}')">
          ✉ Email
        </button>
      </div>
    </div>
    <div class="gdu-date-picker" id="gduDatePicker-${r.orderId}" style="display:none">
      <div class="gdu-date-picker-label">Select scheduled date · Target: <strong>${GDUCalc.fmtDate(r.targetDate)}</strong></div>
      <div class="gdu-date-scroll" id="gduDateScroll-${r.orderId}">
        ${buildGDUDateOptions(r.targetDate, scheduledDate)}
      </div>
    </div>

    <div class="gdu-status ${urgency}">${statusMsg}${r.targetProjected ? ' <span style="color:var(--text-sub);font-size:0.78rem">(*projected beyond 14-day forecast)</span>' : ''}</div>

    <div class="gdu-data-quality">
      <span>📡 ${r.histDays||0}d ERA5 actual · ${(r.tier2Days||0)+(r.fcstDays||0)}d GFS forecast · ${r.seasDays||0}d SEAS5 seasonal · ${r.coverage||0}% coverage</span>
      <button class="gdu-detail-toggle" onclick="toggleGDUDetail('${r.orderId}')">▼ Daily data</button>
    </div>

    <div class="gdu-daily-table" id="gduDetail-${r.orderId}" style="display:none">
      <table>
        <thead><tr><th>Date</th><th>High</th><th>Low</th><th>GDU/day</th><th>Cum GDU</th><th></th></tr></thead>
        <tbody>
          ${(r.withGDU||[]).filter(d=>(d.cumGDU||0)<=(r.windowEndGDU||9999)*1.05).map(d=>`<tr class="${d.isForecast?'forecast-row':''} ${d.cumGDU>=r.windowStartGDU&&d.cumGDU<=r.windowEndGDU?'window-row':''}">
              <td>${d.date}</td>
              <td>${d.maxF!=null?d.maxF.toFixed(1)+'°':'—'}</td>
              <td>${d.minF!=null?d.minF.toFixed(1)+'°':'—'}</td>
              <td>${d.dailyGDU!=null?d.dailyGDU.toFixed(1):'—'}</td>
              <td>${d.cumGDU!=null?Math.round(d.cumGDU):'—'}</td>
              <td style="color:var(--text-sub);font-size:0.7rem">${d.tier===3?'seasonal':d.isForecast?'GFS':'ERA5'}</td>
            </tr>`).join('')}
        </tbody>
      </table>
      <div style="color:var(--text-sub);font-size:0.72rem;padding:0.3rem 0">Planting → R1 (${r.windowEndGDU} GDU) · ${(r.withGDU||[]).filter(d=>(d.cumGDU||0)<=(r.windowEndGDU||9999)*1.05).length} days</div>
    </div>
  </div>`;
}

function toggleGDUDetail(orderId) {
  const el = document.getElementById('gduDetail-' + orderId);
  const btn = el?.previousElementSibling?.querySelector('.gdu-detail-toggle');
  if (!el) return;
  const show = el.style.display === 'none';
  el.style.display = show ? 'block' : 'none';
  if (btn) btn.textContent = show ? '▲ Daily data' : '▼ Daily data';
}

async function setGDUScheduledDate(orderId, date) {
  const o = DB.orders.find(x => x.OrderID === orderId);
  if (!o) return;
  o.ScheduledDate = date;
  // Auto-promote to Scheduled if Open
  if (o.Status === 'Open') {
    const today = new Date(); today.setHours(0,0,0,0);
    if (new Date(date + 'T12:00:00') >= today) o.Status = 'Scheduled';
  }
  await writeRow('orders', o);
  saveToLocalStorage();
  showToast(`Scheduled ${GDUCalc.fmtDate(date)} for ${orderId}`, 'success');
  renderGDU();
}

function buildGDUDateOptions(targetDate, currentDate) {
  if (!targetDate) return '<div style="color:var(--text-sub);font-size:0.82rem;padding:0.5rem">No target date available</div>';
  const options = [];
  for (let d = -7; d <= 7; d++) {
    const date = GDUCalc.addDays(targetDate, d);
    const label = GDUCalc.fmtDate(date);
    const isTarget = d === 0;
    const isCurrent = date === currentDate;
    options.push(`
      <button class="gdu-date-option ${isTarget ? 'target' : ''} ${isCurrent ? 'current' : ''}"
        onclick="selectGDUDate(event, '${date}')" data-date="${date}">
        ${label}${isTarget ? ' 🎯' : ''}${isCurrent ? ' ✓' : ''}
      </button>`);
  }
  return options.join('');
}

function toggleGDUDatePicker(orderId) {
  const picker = document.getElementById('gduDatePicker-' + orderId);
  if (!picker) return;
  const isOpen = picker.style.display !== 'none';
  // Close all other pickers first
  document.querySelectorAll('.gdu-date-picker').forEach(p => p.style.display = 'none');
  picker.style.display = isOpen ? 'none' : 'block';
  if (!isOpen) {
    // Scroll target date into view
    const target = picker.querySelector('.gdu-date-option.target');
    if (target) setTimeout(() => target.scrollIntoView({ inline: 'center', behavior: 'smooth' }), 50);
    // Store orderId for selectGDUDate
    picker.dataset.orderId = orderId;
  }
}

async function selectGDUDate(e, date) {
  e.stopPropagation();
  // Find parent picker to get orderId
  const picker = e.target.closest('.gdu-date-picker');
  const orderId = picker?.dataset.orderId;
  if (!orderId) return;
  picker.style.display = 'none';
  await setGDUScheduledDate(orderId, date);
}

function emailGDUSummary(orderId) {
  const r = gduResults.find(x => x.orderId === orderId);
  if (!r) return;
  const order = DB.orders.find(o => o.OrderID === orderId);
  const customer = DB.customers.find(c => c.CustomerID === order?.CustomerID);
  const email = customer?.Email || '';

  if (!email) {
    showToast('No email address on file for this customer', 'error');
    return;
  }

  const subject = `Fungicide Timing Update — ${r.customerName} (${orderId})`;
  const scheduled = order?.ScheduledDate ? GDUCalc.fmtDate(order.ScheduledDate) : 'Not yet scheduled';
  const body = [
    `Hi ${customer?.Name || r.customerName},`,
    ``,
    `Here is an update on fungicide timing for your corn fields:`,
    ``,
    `Order: ${orderId}`,
    `Fields: ${r.fieldNames}`,
    `Planted: ${GDUCalc.fmtDate(r.plantDate)}  |  RM: ${r.rm}`,
    `Current GDU: ${r.currentGDU} of ${r.vtGDU} (${r.pctToVT}% to VT)`,
    `Stage: ${r.stage}`,
    ``,
    `Fungicide Window:`,
    `  Opens (VT):  ${GDUCalc.fmtDate(r.vtDate)}`,
    `  Peak target: ${GDUCalc.fmtDate(r.targetDate)}${r.targetProjected ? ' (projected)' : ''}`,
    `  Closes (R1): ${GDUCalc.fmtDate(r.windowEnd)}`,
    ``,
    `Your scheduled application date: ${scheduled}`,
    ``,
    `Please contact us if you have any questions.`,
    ``,
    `Blue Raven Ag Operations`,
  ].join('\n');

  // Open Gmail compose in new tab — works without a desktop email client
  const gmailUrl = `https://mail.google.com/mail/?view=cm&to=${encodeURIComponent(email)}&su=${encodeURIComponent(subject)}&body=${encodeURIComponent(body)}`;
  window.open(gmailUrl, '_blank');
}

// ── GDU TIMELINE VIEW ────────────────────────────────────────────────────────
function renderGDUTimeline() {
  const container = document.getElementById('gduTimeline');
  if (!container) return;

  if (!gduResults.length) {
    container.innerHTML = '<div class="empty-state">Run GDU Analysis on the Field Cards tab first.</div>';
    return;
  }

  const validResults = gduResults.filter(r => !r.error && r.vtDate && r.windowEnd);
  if (!validResults.length) {
    container.innerHTML = '<div class="empty-state">No valid results to display.</div>';
    return;
  }

  // Determine timeline date bounds: earliest windowStart to latest windowEnd
  const allDates = validResults.flatMap(r => [r.vtDate, r.windowEnd, r.targetDate].filter(Boolean));
  const today = (d => d.getFullYear()+'-'+String(d.getMonth()+1).padStart(2,'0')+'-'+String(d.getDate()).padStart(2,'0'))(new Date());
  allDates.push(today);
  const minDate = allDates.reduce((a, b) => a < b ? a : b);
  const maxDate = allDates.reduce((a, b) => a > b ? a : b);
  const pad = 7; // days of padding each side
  const chartStart = GDUCalc.addDays(minDate, -pad);
  const chartEnd   = GDUCalc.addDays(maxDate,  pad);
  const totalDays  = Math.round((new Date(chartEnd + 'T12:00:00') - new Date(chartStart + 'T12:00:00')) / 86400000);

  function pct(dateStr) {
    const d = Math.round((new Date(dateStr + 'T12:00:00') - new Date(chartStart + 'T12:00:00')) / 86400000);
    return Math.max(0, Math.min(100, (d / totalDays) * 100));
  }

  // Build month labels
  const monthLabels = [];
  let cur = new Date(chartStart + 'T12:00:00');
  const endD = new Date(chartEnd + 'T12:00:00');
  while (cur <= endD) {
    const label = cur.toLocaleDateString('en-US', { month: 'short', day: 'numeric' });
    monthLabels.push({ label, pct: pct(cur.toISOString().split('T')[0]) });
    cur.setDate(cur.getDate() + 7);
  }

  // Top chart: GDU windows
  const windowRows = validResults.map(r => {
    const order = DB.orders.find(o => o.OrderID === r.orderId);
    const schedDate = order?.ScheduledDate || '';
    const urgency = GDUCalc.urgencyClass(r);
    const winLeft   = pct(r.vtDate).toFixed(1);
    const winWidth  = (pct(r.windowEnd) - pct(r.vtDate)).toFixed(1);
    const targLeft  = pct(r.targetDate).toFixed(1);
    const todayLeft = pct(today).toFixed(1);
    const schedLeft = schedDate ? pct(schedDate).toFixed(1) : null;

    return `<div class="tl-row">
      <div class="tl-label" title="${r.orderId}">${r.customerName}<br><span style="font-size:0.68rem;color:var(--text-sub)">${r.fieldNames}</span></div>
      <div class="tl-bar-wrap">
        <div class="tl-window" style="left:${winLeft}%;width:${winWidth}%" title="Fungicide window: ${GDUCalc.fmtDate(r.windowStart)} – ${GDUCalc.fmtDate(r.windowEnd)}"></div>
        <div class="tl-target" style="left:${targLeft}%" title="Peak target: ${GDUCalc.fmtDate(r.targetDate)}"></div>
        ${schedLeft !== null ? `<div class="tl-scheduled" style="left:${schedLeft}%" title="Scheduled: ${GDUCalc.fmtDate(schedDate)}"></div>` : ''}
        <div class="tl-today" style="left:${todayLeft}%"></div>
      </div>
    </div>`;
  }).join('');

  // Bottom chart: scheduled acres per day
  const acresByDate = {};
  validResults.forEach(r => {
    const order = DB.orders.find(o => o.OrderID === r.orderId);
    const d = order?.ScheduledDate;
    if (d) {
      acresByDate[d] = (acresByDate[d] || 0) + parseFloat(order.TotalAcres || 0);
    }
  });
  const maxAcres = Math.max(...Object.values(acresByDate), 1);
  const acreBars = Object.entries(acresByDate).map(([d, ac]) => {
    const left = pct(d).toFixed(1);
    const height = Math.max(4, (ac / maxAcres) * 100).toFixed(0);
    return `<div class="tl-acre-bar" style="left:${left}%;height:${height}%" title="${GDUCalc.fmtDate(d)}: ${ac.toFixed(0)} ac">
      <div class="tl-acre-label">${ac.toFixed(0)}</div>
    </div>`;
  }).join('');

  // Month tick marks
  const ticks = monthLabels.map(m =>
    `<div class="tl-tick" style="left:${m.pct.toFixed(1)}%">${m.label}</div>`
  ).join('');

  // Rebuild window rows to include draggable scheduled marker
  const windowRowsDraggable = validResults.map(r => {
    const order = DB.orders.find(o => o.OrderID === r.orderId);
    const schedDate = order?.ScheduledDate || '';
    const urgency = GDUCalc.urgencyClass(r);
    const winLeft   = pct(r.vtDate).toFixed(1);
    const winWidth  = (pct(r.windowEnd) - pct(r.vtDate)).toFixed(1);
    const targLeft  = pct(r.targetDate).toFixed(1);
    const todayLeft = pct(today).toFixed(1);
    const schedLeft = schedDate ? pct(schedDate).toFixed(1) : null;

    const draggableSchedMarker = schedLeft !== null
      ? `<div class="tl-scheduled tl-scheduled-drag" 
            data-order="${r.orderId}"
            title="Scheduled: ${GDUCalc.fmtDate(schedDate)} · Drag to change"
            style="left:${schedLeft}%"
            onmousedown="tlDragStart(event,'${r.orderId}')"></div>`
      : `<div class="tl-sched-unset" data-order="${r.orderId}"
            title="Click to set scheduled date"
            style="left:${targLeft}%"
            onclick="tlClickSetDate(event,'${r.orderId}','${r.targetDate}')">+</div>`;

    return `<div class="tl-row">
      <div class="tl-label" title="${r.orderId}">${r.customerName}<br><span style="font-size:0.68rem;color:var(--text-sub)">${r.fieldNames}</span></div>
      <div class="tl-bar-wrap" data-order="${r.orderId}">
        <div class="tl-window" style="left:${winLeft}%;width:${winWidth}%" title="Fungicide window: ${GDUCalc.fmtDate(r.vtDate)} – ${GDUCalc.fmtDate(r.windowEnd)}"></div>
        <div class="tl-target" style="left:${targLeft}%" title="Peak target: ${GDUCalc.fmtDate(r.targetDate)}"></div>
        ${draggableSchedMarker}
        <div class="tl-today" style="left:${todayLeft}%"></div>
      </div>
    </div>`;
  }).join('');

  container.innerHTML = `
    <div class="tl-wrap">
      ${Object.keys(acresByDate).length ? `
      <div class="tl-section-title">Scheduled Acres by Date</div>
      <div class="tl-chart tl-acres-section">
        <div class="tl-row">
          <div class="tl-label" style="font-size:0.65rem;color:var(--text-sub)">Acres</div>
          <div class="tl-bar-wrap tl-acres-bars-inline">${acreBars}</div>
        </div>
        <div class="tl-axis">${ticks}</div>
      </div>` : ''}
      <div class="tl-section-title" style="margin-top:1rem">Fungicide Windows <span style="font-size:0.72rem;font-weight:400">· <span style="color:var(--warn)">▓</span> window &nbsp; <span style="color:var(--accent)">|</span> target &nbsp; <span style="color:var(--accent2)">◆</span> scheduled (drag to move) &nbsp; <span style="color:var(--danger)">|</span> today</span></div>
      <div class="tl-chart" id="tlGanttChart" data-chart-start="${chartStart}" data-total-days="${totalDays}">
        <div class="tl-rows">${windowRowsDraggable}</div>
        <div class="tl-axis">${ticks}</div>
      </div>
    </div>`;
}

// ── TIMELINE DRAG-TO-RESCHEDULE ───────────────────────────────────────────────
let _tlDrag = null; // { orderId, el, barEl, chartStart, totalDays }

function tlDragStart(e, orderId) {
  e.preventDefault();
  const el    = e.currentTarget;
  const barEl = el.closest('.tl-bar-wrap');
  if (!barEl) return;
  // Retrieve chart bounds from the renderGDUTimeline closure via dataset on container
  const chart = document.getElementById('tlGanttChart');
  if (!chart) return;
  const chartStartStr = chart.dataset.chartStart;
  const totalDays     = parseInt(chart.dataset.totalDays);
  _tlDrag = { orderId, el, barEl, chartStartStr, totalDays };
  el.style.cursor = 'grabbing';
  document.addEventListener('mousemove', tlDragMove);
  document.addEventListener('mouseup',   tlDragEnd);
}

function tlDragMove(e) {
  if (!_tlDrag) return;
  const { el, barEl, chartStartStr, totalDays } = _tlDrag;
  const rect  = barEl.getBoundingClientRect();
  const rawPct = Math.max(0, Math.min(1, (e.clientX - rect.left) / rect.width));
  const daysFromStart = Math.round(rawPct * totalDays);
  const newDate = GDUCalc.addDays(chartStartStr, daysFromStart);
  el.style.left = (rawPct * 100).toFixed(1) + '%';
  el.title = 'Scheduled: ' + GDUCalc.fmtDate(newDate) + ' · Release to set';
  _tlDrag.pendingDate = newDate;
}

async function tlDragEnd(e) {
  if (!_tlDrag) return;
  document.removeEventListener('mousemove', tlDragMove);
  document.removeEventListener('mouseup',   tlDragEnd);
  const { orderId, el, pendingDate } = _tlDrag;
  el.style.cursor = 'grab';
  _tlDrag = null;
  if (!pendingDate) return;
  // Save and re-render
  await setGDUScheduledDate(orderId, pendingDate);
  showToast(`Scheduled → ${GDUCalc.fmtDate(pendingDate)}`, 'success');
  renderGDUTimeline();
}

async function tlClickSetDate(e, orderId, targetDate) {
  await setGDUScheduledDate(orderId, targetDate);
  showToast(`Scheduled → ${GDUCalc.fmtDate(targetDate)}`, 'success');
  renderGDUTimeline();
}

async function runGDUAnalysis() {
  if (gduRunning) return;
  gduRunning = true;
  const container = document.getElementById('gduContent');
  if (container) container.innerHTML = '<div class="gdu-loading">🌽 Fetching weather data and calculating GDUs...<br><span style="color:var(--text-sub);font-size:0.82rem">This may take a moment for each field</span></div>';

  const cornOrders = DB.orders.filter(o =>
    o.CropType === 'Corn' && o.PlantingDate && o.RelativeMaturity && o.Status !== 'Completed'
  );

  gduResults = [];
  // Deduplicate weather fetches by location (lat/lng rounded to 2dp ≈ 1km)
  // and run all orders in parallel for speed
  // Deduplicate weather by location, batch in groups of 3 to avoid 429s
  const weatherCache = {};
  const fetchCached = async (lat, lng, plantDate, endDate) => {
    const key = `${lat.toFixed(2)},${lng.toFixed(2)},${plantDate}`;
    if (!weatherCache[key]) {
      weatherCache[key] = GDUCalc.fetchWeatherPublic(lat, lng, plantDate, endDate);
    }
    return weatherCache[key];
  };

  // Run in batches of 3 with a 400ms gap to stay under rate limits
  const BATCH_SIZE = 3;
  for (let i = 0; i < cornOrders.length; i += BATCH_SIZE) {
    const batch = cornOrders.slice(i, i + BATCH_SIZE);
    const batchResults = await Promise.allSettled(batch.map(async o => {
      const orderField = DB.orderFields.find(f => f.OrderID === o.OrderID);
      const field = orderField ? DB.fields.find(f => f.FieldID === orderField.FieldID) : null;
      return GDUCalc.analyzeOrder(o, field, fetchCached);
    }));
    batchResults.forEach(r => {
      if (r.status === 'fulfilled') gduResults.push(r.value);
      else gduResults.push({ error: r.reason?.message || 'Analysis failed', orderId: '' });
    });
    // Brief pause between batches to avoid rate limiting
    if (i + BATCH_SIZE < cornOrders.length) await new Promise(res => setTimeout(res, 400));
  }

  // Sort by urgency (highest pctToTarget first)
  gduResults.sort((a, b) => (b.pctToVT || 0) - (a.pctToVT || 0));

  gduRunning = false;
  // Persist results so schedule cards show GDU data without re-running
  try {
    const toStore = gduResults.map(r => {
      const { withGDU, ...rest } = r; // omit large withGDU array from storage
      return rest;
    });
    localStorage.setItem('blueraven_gdu', JSON.stringify({
      results: toStore,
      ts: new Date().toISOString(),
      ver: '4.3b'
    }));
  } catch(e) { console.warn('GDU storage failed:', e); }
  renderGDU();
  const lastRun = document.getElementById('gduLastRun');
  if (lastRun) lastRun.textContent = 'Updated ' + new Date().toLocaleTimeString();
  // Refresh timeline if it's the active tab
  if (document.getElementById('gduTab-timeline')?.classList.contains('active')) {
    renderGDUTimeline();
  }
}

// ── REPORTS / OPERATIONS ─────────────────────────────────────────────────────

function onReportDateChange() {
  const val = document.getElementById('reportDateRange')?.value;
  const customEl = document.getElementById('reportCustomDates');
  if (customEl) customEl.style.display = val === 'custom' ? 'flex' : 'none';
  renderReports();
}

function getReportDateRange() {
  const sel = document.getElementById('reportDateRange')?.value || 'week';
  const today = new Date();
  today.setHours(0,0,0,0);

  const fmt = d => d.toISOString().split('T')[0];

  if (sel === 'custom') {
    return {
      from: document.getElementById('reportDateFrom')?.value || fmt(today),
      to:   document.getElementById('reportDateTo')?.value   || fmt(today),
      label: 'Custom range',
    };
  }

  const dow   = today.getDay(); // 0=Sun
  const mon   = new Date(today); mon.setDate(today.getDate() - (dow === 0 ? 6 : dow - 1));
  const sun   = new Date(mon);  sun.setDate(mon.getDate() + 6);
  const nextMon = new Date(mon); nextMon.setDate(mon.getDate() + 7);
  const nextSun = new Date(sun); nextSun.setDate(sun.getDate() + 7);
  const monthStart = new Date(today.getFullYear(), today.getMonth(), 1);
  const monthEnd   = new Date(today.getFullYear(), today.getMonth() + 1, 0);
  const seasonStart= new Date(today.getFullYear(), 3, 1);  // Apr 1
  const seasonEnd  = new Date(today.getFullYear(), 10, 30); // Nov 30

  const tomorrow = new Date(today); tomorrow.setDate(today.getDate() + 1);

  const ranges = {
    today:     { from: fmt(today),      to: fmt(today),      label: 'Today' },
    tomorrow:  { from: fmt(tomorrow),   to: fmt(tomorrow),   label: 'Tomorrow' },
    week:      { from: fmt(mon),        to: fmt(sun),        label: 'This Week' },
    next_week: { from: fmt(nextMon),    to: fmt(nextSun),    label: 'Next Week' },
    month:     { from: fmt(monthStart), to: fmt(monthEnd),   label: 'This Month' },
    season:    { from: fmt(seasonStart),to: fmt(seasonEnd),  label: 'This Season' },
  };
  return ranges[sel] || ranges.week;
}

function renderReports() {
  fillReportSeason();
  const rp = document.getElementById('reportPrices');
  if (rp && !rp.dataset.init) { rp.dataset.init = '1'; try { rp.checked = localStorage.getItem('br_report_prices') !== '0'; } catch (e) {} }
  const { from, to, label } = getReportDateRange();
  const pilotFilter    = document.getElementById('reportPilot')?.value    || '';
  const statusFilter   = document.getElementById('reportStatus')?.value   || '';
  const customerFilter = document.getElementById('reportCustomer')?.value || '';

  // Populate pilot dropdown once
  const pilotSel = document.getElementById('reportPilot');
  if (pilotSel && pilotSel.options.length <= 1) {
    DB.pilots.filter(p => p.Active === 'Yes').forEach(p => {
      const o = document.createElement('option');
      o.value = p.PilotID; o.textContent = p.Name;
      pilotSel.appendChild(o);
    });
  }

  // Populate customer dropdown once
  const custSel = document.getElementById('reportCustomer');
  if (custSel && custSel.options.length <= 1) {
    DB.customers.slice().sort((a,b) => (a.Name||'').localeCompare(b.Name||'')).forEach(c => {
      const o = document.createElement('option');
      o.value = c.CustomerID; o.textContent = c.Name;
      custSel.appendChild(o);
    });
  }

  // Filter orders by date range, customer, pilot, status
  const filtered = DB.orders.filter(o => {
    const d = o.ScheduledDate || o.OrderDate || '';
    if (!d) return false;
    if (d < from || d > to) return false;
    if (customerFilter && o.CustomerID !== customerFilter) return false;
    if (pilotFilter    && o.PilotID    !== pilotFilter)    return false;
    if (statusFilter   && o.Status     !== statusFilter)   return false;
    return true;
  }).sort((a, b) => (a.ScheduledDate||a.OrderDate||'').localeCompare(b.ScheduledDate||b.OrderDate||''));

  const el = document.getElementById('reportContent');
  if (!el) return;

  if (!filtered.length) {
    el.innerHTML = `<div class="empty-state">No orders found for ${label}</div>`;
    return;
  }

  // ── SECTION 1: Field summary with expandable chem rows ────────────────────
  let totalAcres = 0;
  const fieldRows = filtered.map(o => {
    const fields = DB.orderFields.filter(f => f.OrderID === o.OrderID);
    const prods  = DB.orderProds.filter(p => p.OrderID === o.OrderID);
    const ac = parseFloat(o.TotalAcres || 0);
    totalAcres += ac;

    const chemDetail = prods.length ? `
      <tr class="report-chem-detail" id="chemDetail-${o.OrderID}" style="display:none">
        <td colspan="8" style="padding:0.5rem 1rem 0.75rem;background:var(--bg-card)">
          <table style="width:100%;font-size:0.78rem;border-collapse:collapse">
            <thead><tr style="color:var(--text-sub)">
              <th style="text-align:left;padding:0.2rem 0.5rem">Product</th>
              <th style="text-align:right;padding:0.2rem 0.5rem">Rate/Ac</th>
              <th style="text-align:left;padding:0.2rem 0.5rem">Unit</th>
              <th style="text-align:right;padding:0.2rem 0.5rem">Total Qty</th>
              <th style="text-align:left;padding:0.2rem 0.5rem">By</th>
            </tr></thead>
            <tbody>${prods.map(p => `<tr>
              <td style="padding:0.2rem 0.5rem">${p.ProductName}</td>
              <td style="text-align:right;padding:0.2rem 0.5rem;font-family:var(--font-mono)">${p.RatePerAcre}</td>
              <td style="padding:0.2rem 0.5rem">${p.Unit}</td>
              <td style="text-align:right;padding:0.2rem 0.5rem;font-family:var(--font-mono)">${fmtAmt(parseFloat(p.TotalUnitsNeeded||0), p.Unit)}</td>
              <td style="padding:0.2rem 0.5rem;color:${p.SuppliedBy==='Customer'?'var(--accent2)':'var(--text-sub)'}">${p.SuppliedBy}</td>
            </tr>`).join('')}</tbody>
          </table>
        </td>
      </tr>` : '';

    const hasChems = prods.length > 0;
    return `<tr class="report-row-expandable ${hasChems ? 'has-chems' : ''}" data-cust-id="${o.CustomerID}" ${hasChems ? `onclick="toggleReportChemDetail('${o.OrderID}')"` : ''} title="${hasChems ? 'Click to show chemical details' : ''}">
      <td>${o.ScheduledDate ? fmtDate(o.ScheduledDate) : fmtDate(o.OrderDate)}</td>
      <td class="report-col-hide-mobile">${o.OrderID}</td>
      <td>${o.CustomerName}</td>
      <td>${fields.map(f => f.FieldName).join(', ') || '—'}</td>
      <td class="report-col-hide-mobile">${o.CropType || '—'}</td>
      <td class="report-col-hide-mobile">${o.PilotName || '—'}</td>
      <td>${statusBadge(o.Status)}</td>
      <td style="text-align:right">${ac > 0 ? ac.toFixed(1) : '—'}${hasChems ? ' <span style="font-size:0.65rem;color:var(--text-sub)">▼</span>' : ''}</td>
    </tr>${chemDetail}`;
  }).join('');

  // ── SECTION 2: Product summary split Me vs Customer + proper water ────────
  const prodMapMe  = {};
  const prodMapCust = {};
  let totalWater = 0;

  filtered.forEach(o => {
    const tmpl = DB.templates.find(t => t.TemplateID === o.TemplateUsed);
    const sprayRate = parseFloat(tmpl?.SprayRate || AppSettings.defaultSprayRate || 2);
    const ac = parseFloat(o.TotalAcres || 0);
    totalWater += ac * sprayRate;

    DB.orderProds.filter(p => p.OrderID === o.OrderID).forEach(p => {
      const key = p.ProductID || p.ProductName;
      const isCust = (p.SuppliedBy || '').toLowerCase() === 'customer';
      const map = isCust ? prodMapCust : prodMapMe;
      if (!map[key]) {
        map[key] = { name: p.ProductName, unit: p.Unit, total: 0 };
      }
      map[key].total += parseFloat(p.TotalUnitsNeeded || 0);
    });
  });

  const buildProdRows = (map) => Object.values(map).map(p =>
    `<tr>
      <td>${p.name}</td>
      <td style="text-align:right;font-family:var(--font-mono)">${fmtAmt(p.total, p.unit)}</td>
    </tr>`
  ).join('');

  const meProdRows   = buildProdRows(prodMapMe);
  const custProdRows = buildProdRows(prodMapCust);
  const waterDisp    = fmtAmt(totalWater, 'gallon');

  const prodSection = `
    <div class="report-section">
      <div class="report-section-title">Products Needed</div>
      <div style="overflow-x:auto">
        ${meProdRows ? `
        <div style="font-size:0.75rem;font-weight:600;color:var(--text-sub);text-transform:uppercase;letter-spacing:0.05em;margin-bottom:0.35rem">Supplied by Me</div>
        <table class="report-table" style="margin-bottom:1rem">
          <thead><tr><th>Product</th><th style="text-align:right">Total Needed</th></tr></thead>
          <tbody>${meProdRows}</tbody>
          <tfoot><tr>
            <td style="font-weight:600">Water (spray solution)</td>
            <td style="text-align:right;font-weight:600">${waterDisp}</td>
          </tr></tfoot>
        </table>` : `
        <div style="font-size:0.75rem;font-weight:600;color:var(--text-sub);text-transform:uppercase;letter-spacing:0.05em;margin-bottom:0.35rem">Supplied by Me</div>
        <table class="report-table" style="margin-bottom:1rem">
          <thead><tr><th>Product</th><th style="text-align:right">Total Needed</th></tr></thead>
          <tbody><tr><td colspan="2" style="color:var(--text-sub);font-size:0.82rem">No products supplied by me</td></tr></tbody>
          <tfoot><tr>
            <td style="font-weight:600">Water (spray solution)</td>
            <td style="text-align:right;font-weight:600">${waterDisp}</td>
          </tr></tfoot>
        </table>`}
        ${custProdRows ? `
        <div style="font-size:0.75rem;font-weight:600;color:var(--accent2);text-transform:uppercase;letter-spacing:0.05em;margin-bottom:0.35rem">Supplied by Customer</div>
        <table class="report-table">
          <thead><tr><th>Product</th><th style="text-align:right">Total Needed</th></tr></thead>
          <tbody>${custProdRows}</tbody>
        </table>` : ''}
      </div>
    </div>`;

  // ── SECTION 3: Map of all fields ─────────────────────────────────────────
  const fieldIds = new Set();
  filtered.forEach(o => DB.orderFields.filter(f => f.OrderID === o.OrderID).forEach(f => fieldIds.add(f.FieldID)));
  const mapFields = [...fieldIds].map(id => DB.fields.find(f => f.FieldID === id)).filter(Boolean);
  const hasMapData = mapFields.some(f => f.PolygonKML || (f.CentroidLat && f.CentroidLng));

  // Build customer tab strip if multiple customers in results
  const custIds = [...new Set(filtered.map(o => o.CustomerID))];
  const custTabsHtml = custIds.length > 1 ? `
    <div class="report-cust-tabs" id="reportCustTabs">
      <button class="report-cust-tab ${!customerFilter ? 'active' : ''}" onclick="filterReportByCust('',this)">All</button>
      ${custIds.map(id => {
        const name = DB.customers.find(c=>c.CustomerID===id)?.Name || filtered.find(o=>o.CustomerID===id)?.CustomerName || id;
        return `<button class="report-cust-tab ${customerFilter===id ? 'active' : ''}" onclick="filterReportByCust('${id}',this)">${name}</button>`;
      }).join('')}
    </div>` : '';

  el.innerHTML = `
    ${custTabsHtml}
    <div class="report-summary-header">
      <strong>${label}</strong>
      ${pilotFilter ? ' · ' + (DB.pilots.find(p=>p.PilotID===pilotFilter)?.Name||'') : ''}
      ${statusFilter ? ' · ' + statusFilter : ''}
      · ${filtered.length} order${filtered.length!==1?'s':''} · ${totalAcres.toFixed(1)} ac total
    </div>

    <div class="report-section">
      <div class="report-section-title">Fields to Apply <span style="font-size:0.72rem;font-weight:400;color:var(--text-sub)">· tap row to expand chemicals</span></div>
      <div style="overflow-x:auto">
        <table class="report-table">
          <thead><tr>
            <th>Date</th><th class="report-col-hide-mobile">Order</th><th>Customer</th><th>Fields</th>
            <th class="report-col-hide-mobile">Crop</th><th class="report-col-hide-mobile">Pilot</th><th>Status</th><th style="text-align:right">Acres</th>
          </tr></thead>
          <tbody>${fieldRows}</tbody>
          <tfoot><tr>
            <td colspan="4" style="font-weight:600;padding-top:0.5rem">Total</td>
            <td class="report-col-hide-mobile"></td>
            <td class="report-col-hide-mobile"></td>
            <td></td>
            <td style="text-align:right;font-weight:600">${totalAcres.toFixed(1)} ac</td>
          </tr></tfoot>
        </table>
      </div>
    </div>

    ${prodSection}

    ${hasMapData ? `
    <div class="report-section">
      <div class="report-section-title">Field Map</div>
      <div id="reportMapContainer" class="report-map-container"></div>
    </div>` : ''}
  `;

  if (hasMapData) {
    setTimeout(() => renderReportMap(mapFields, filtered), 100);
  }
}

function filterReportByCust(custId, btn) {
  // Set the customer dropdown to match the chip, then fully re-render
  const custSel = document.getElementById('reportCustomer');
  if (custSel) custSel.value = custId;
  renderReports();
}

function toggleReportChemDetail(orderId) {
  const row = document.getElementById('chemDetail-' + orderId);
  if (!row) return;
  const isVisible = row.style.display !== 'none';
  row.style.display = isVisible ? 'none' : 'table-row';
  // Flip the arrow indicator on the parent row
  const parentRow = row.previousElementSibling;
  if (parentRow) {
    const arrow = parentRow.querySelector('span[style*="0.65rem"]');
    if (arrow) arrow.textContent = isVisible ? '▼' : '▲';
  }

  // Zoom report map to this order's fields when expanding
  if (!isVisible && window._reportMap) {
    const orderFields = DB.orderFields.filter(f => f.OrderID === orderId);
    const bounds = [];
    orderFields.forEach(of => {
      const field = DB.fields.find(f => f.FieldID === of.FieldID);
      if (!field) return;
      if (field.PolygonKML) {
        const rings = GeoUtils.parseKMLAllRings(field.PolygonKML);
        rings.forEach(pts => pts.forEach(p => bounds.push([p.lat, p.lng])));
      } else if (field.CentroidLat && field.CentroidLng) {
        bounds.push([parseFloat(field.CentroidLat), parseFloat(field.CentroidLng)]);
      }
    });
    if (bounds.length) {
      window._reportMap.fitBounds(bounds, { padding: [40, 40], maxZoom: 16 });
    }
  }
}

function renderReportMap(mapFields, orders) {
  const container = document.getElementById('reportMapContainer');
  if (!container) return;

  if (typeof L === 'undefined') { container.innerHTML = '<div class="empty-state">Map not available</div>'; return; }

  if (window._reportMap) { window._reportMap.remove(); window._reportMap = null; }

  window._reportMap = L.map(container, { zoomControl: true });
  L.tileLayer(
    'https://server.arcgisonline.com/ArcGIS/rest/services/World_Imagery/MapServer/tile/{z}/{y}/{x}',
    { attribution: 'Imagery © Esri', maxZoom: 19 }
  ).addTo(window._reportMap);
  L.tileLayer(
    'https://server.arcgisonline.com/ArcGIS/rest/services/Reference/World_Transportation/MapServer/tile/{z}/{y}/{x}',
    { maxZoom: 19, opacity: 0.7 }
  ).addTo(window._reportMap);

  // Build a map from FieldID → order (first match is fine for coloring)
  const fieldToOrder = {};
  orders.forEach(o => {
    DB.orderFields.filter(of => of.OrderID === o.OrderID).forEach(of => {
      if (!fieldToOrder[of.FieldID]) fieldToOrder[of.FieldID] = o;
    });
  });

  const bounds = [];
  let drawnCount = 0;

  mapFields.forEach(f => {
    if (!f) return;
    const order = fieldToOrder[f.FieldID];
    const color = !order ? '#FFB74D'
      : order.Status === 'Completed' ? '#81C784'
      : order.Status === 'Scheduled' ? '#4FC3F7'
      : '#FFB74D';

    if (f.PolygonKML) {
      const rings = GeoUtils.parseKMLAllRings(f.PolygonKML);
      if (rings.length) {
        rings.forEach(pts => {
          if (pts.length >= 3) {
            const latlngs = pts.map(p => [p.lat, p.lng]);
            L.polygon(latlngs, { color, weight: 2, fillColor: color, fillOpacity: 0.3 })
              .bindTooltip(`${f.FieldName} · ${f.Acres || '?'} ac`, { permanent: false })
              .addTo(window._reportMap);
            latlngs.forEach(ll => bounds.push(ll));
          }
        });
        drawnCount++;
        return;
      }
    }
    // Fallback: centroid marker
    if (f.CentroidLat && f.CentroidLng) {
      const ll = [parseFloat(f.CentroidLat), parseFloat(f.CentroidLng)];
      if (!isNaN(ll[0]) && !isNaN(ll[1])) {
        L.circleMarker(ll, { color, radius: 8, fillColor: color, fillOpacity: 0.6 })
          .bindTooltip(`${f.FieldName} · ${f.Acres || '?'} ac`)
          .addTo(window._reportMap);
        bounds.push(ll);
        drawnCount++;
      }
    }
  });

  if (bounds.length) {
    window._reportMap.fitBounds(bounds, { padding: [30, 30] });
  }

  // Click map to drop a pin for directions
  let _reportPin = null;
  window._reportMap.on('click', (e) => {
    if (_reportPin) { _reportPin.remove(); _reportPin = null; }
    _reportPin = L.marker(e.latlng, {
      icon: L.divIcon({
        className: '',
        html: '<div style="width:20px;height:20px;background:var(--danger);border:2px solid #fff;border-radius:50%;box-shadow:0 2px 4px rgba(0,0,0,0.4);cursor:pointer"></div>',
        iconSize: [20, 20], iconAnchor: [10, 10]
      })
    }).addTo(window._reportMap);

    const lat = e.latlng.lat.toFixed(6);
    const lng = e.latlng.lng.toFixed(6);
    const mapsUrl = `https://maps.google.com/maps?q=${lat},${lng}&z=16`;
    const appleMaps = `maps://maps.apple.com/?q=${lat},${lng}&z=16`;

    _reportPin.bindPopup(`
      <div style="text-align:center;padding:4px">
        <div style="font-weight:600;margin-bottom:6px">📍 Drop Pin</div>
        <a href="${mapsUrl}" target="_blank" rel="noopener"
           style="display:block;padding:4px 8px;background:#4285F4;color:#fff;border-radius:4px;margin-bottom:4px;text-decoration:none;font-size:0.82rem">
          Open in Google Maps
        </a>
        <a href="${appleMaps}"
           style="display:block;padding:4px 8px;background:#000;color:#fff;border-radius:4px;text-decoration:none;font-size:0.82rem">
          Open in Apple Maps
        </a>
        <div style="font-size:0.7rem;color:#666;margin-top:4px">${lat}, ${lng}</div>
      </div>
    `, { maxWidth: 180 }).openPopup();
  });

  const mapHint = document.createElement('div');
  mapHint.style.cssText = 'position:absolute;bottom:8px;left:50%;transform:translateX(-50%);background:rgba(0,0,0,0.6);color:#fff;font-size:0.72rem;padding:4px 10px;border-radius:12px;pointer-events:none;z-index:1000';
  mapHint.textContent = 'Click map to drop a pin for directions';
  container.style.position = 'relative';
  container.appendChild(mapHint);
  setTimeout(() => mapHint.style.opacity = '0', 3000);
  mapHint.style.transition = 'opacity 1s';
}


// ── ORDER MODAL ──────────────────────────────────────────────────────────────
function showNewOrderModal() {
  orderFieldsSelected = [];
  billableAcresTouched = false;
  document.getElementById('editOrderId').value = '';
  document.getElementById('modalTitle').textContent = 'New Order';

  ['fNotes','fAttachments','fRatePerAcre','fPlantingDate','fRelativeMaturity','fScheduledDate','fBillableAcres'].forEach(id => {
    const el = document.getElementById(id);
    if (el) el.value = '';
  });
  const phChk = document.getElementById('fUsePlaceholder');
  if (phChk) { phChk.checked = false; togglePlaceholderFields(); }
  document.getElementById('fStatus').value = 'Open';
  document.getElementById('fPricingType').value = 'Flat Rate';
  document.getElementById('fCropType').value = 'Corn';
  document.getElementById('fInvoiced').value = 'No';
  document.getElementById('chemicalLines').innerHTML = '';
  document.getElementById('fTemplate').value = '';
  document.getElementById('btnDeleteOrder').style.display = 'none';

  renderOrderFieldsList();
  populateModalDropdowns();
  openModal('orderModal');
}

function editCurrentOrder() {
  const o = DB.orders.find(x => x.OrderID === currentOrderId);
  if (!o) return;
  populateModalDropdowns();

  document.getElementById('editOrderId').value = o.OrderID;
  document.getElementById('modalTitle').textContent = 'Edit Order — ' + o.OrderID;
  document.getElementById('fNotes').value = o.Notes || '';
  document.getElementById('fAttachments').value = o.Attachments || '';
  document.getElementById('fRatePerAcre').value = o.RatePerAcre || '';
  document.getElementById('fBillableAcres').value = (o.BillableAcres !== undefined && o.BillableAcres !== '') ? o.BillableAcres : (o.TotalAcres || '');
  billableAcresTouched = true; // already-set order — don't silently overwrite it if fields change
  document.getElementById('fStatus').value = o.Status || 'Open';
  document.getElementById('fPricingType').value = o.PricingType || 'Flat Rate';
  document.getElementById('fCropType').value = o.CropType || 'Corn';
  document.getElementById('fInvoiced').value = o.Invoiced || 'No';
  document.getElementById('fPlantingDate').value = o.PlantingDate || '';
  document.getElementById('fRelativeMaturity').value = o.RelativeMaturity || '';
  document.getElementById('fScheduledDate').value = o.ScheduledDate || '';
  setOrderTemplateValue(o.TemplateUsed || '');

  // Load selected fields from orderFields
  orderFieldsSelected = DB.orderFields
    .filter(f => f.OrderID === o.OrderID)
    .map(f => DB.fields.find(x => x.FieldID === f.FieldID) || {
      FieldID: f.FieldID, FieldName: f.FieldName, Acres: f.Acres
    });
  renderOrderFieldsList();

  // Set customer/pilot selects after DOM settles
  setTimeout(() => {
    document.getElementById('fCustomer').value = o.CustomerID;
    document.getElementById('fPilot').value = o.PilotID;
  }, 50);

  // Load chemical lines
  const prods = DB.orderProds.filter(p => p.OrderID === o.OrderID);
  document.getElementById('chemicalLines').innerHTML = '';
  prods.forEach(p => addChemicalLine(p));

  document.getElementById('btnDeleteOrder').style.display = '';
  // Reset placeholder UI
  const phChk = document.getElementById('fUsePlaceholder');
  if (phChk) { phChk.checked = false; togglePlaceholderFields(); }
  openModal('orderModal');
}


function togglePlaceholderFields() {
  const checked = document.getElementById('fUsePlaceholder')?.checked;
  const phFields = document.getElementById('placeholderFields');
  const mapBtns  = document.getElementById('orderMapButtons');
  if (phFields) phFields.style.display = checked ? 'block' : 'none';
  if (mapBtns)  mapBtns.style.display  = checked ? 'none'  : '';
  if (checked) {
    orderFieldsSelected = [];
    renderOrderFieldsList();
  }
}

function populateModalDropdowns() {
  // Customers
  const custSel = document.getElementById('fCustomer');
  custSel.innerHTML = '<option value="">— Select customer —</option>' +
    DB.customers.map(c => `<option value="${c.CustomerID}">${c.Name}</option>`).join('');

  // Pilots
  const pilotSel = document.getElementById('fPilot');
  pilotSel.innerHTML = '<option value="">— Select pilot —</option>' +
    DB.pilots.filter(p => p.Active === 'Yes').map(p => `<option value="${p.PilotID}">${p.Name}</option>`).join('');

  // Templates
  const tmplSel = document.getElementById('fTemplate');
  // Build crop filter chips above template selector if not there
  if (!document.getElementById('orderTmplCropFilter')) {
    const filterWrap = document.createElement('div');
    filterWrap.id = 'orderTmplCropFilter';
    filterWrap.style.cssText = 'display:flex;gap:0.4rem;flex-wrap:wrap;margin-bottom:0.4rem';
    const crops = ['All', ...new Set(DB.templates.filter(t=>t.Active==='Yes').map(t=>t.CropType).filter(Boolean))];
    filterWrap.innerHTML = crops.map(c =>
      `<button class="btn-ghost order-tmpl-chip ${c==='All'?'active':''}" style="font-size:0.75rem;padding:0.2rem 0.6rem" onclick="filterOrderTemplates('${c}',this)">${c}</button>`
    ).join('');
    tmplSel.parentNode.insertBefore(filterWrap, tmplSel);
  }
  populateOrderTemplates('All');

  // Crop type — from AppParams so it's editable via params.json
  const cropSel = document.getElementById('fCropType');
  if (cropSel) cropSel.innerHTML = AppParams.crops.map(c => `<option>${c}</option>`).join('');
}

function populateOrderTemplates(cropFilter) {
  const tmplSel = document.getElementById('fTemplate');
  if (!tmplSel) return;
  const prev = tmplSel.value;
  tmplSel.innerHTML = '<option value="">— Select template —</option>' +
    templateOptionsHTML(sortedTemplates(t => cropFilter === 'All' || t.CropType === cropFilter), false);
  if (prev) setOrderTemplateValue(prev);
}

// Select a template in the order form, adding it if it is inactive or filtered out
function setOrderTemplateValue(id) {
  const tmplSel = document.getElementById('fTemplate');
  if (!tmplSel) return;
  if (id && ![...tmplSel.options].some(o => o.value === id)) {
    const t = DB.templates.find(x => x.TemplateID === id);
    const opt = document.createElement('option');
    opt.value = id; opt.textContent = (t ? t.TemplateName : id) + (t && t.Active !== 'Yes' ? ' (inactive)' : '');
    tmplSel.appendChild(opt);
  }
  tmplSel.value = id || '';
}

function filterOrderTemplates(crop, btn) {
  document.querySelectorAll('.order-tmpl-chip').forEach(b => b.classList.remove('active'));
  btn.classList.add('active');
  populateOrderTemplates(crop);
}

function addChemicalLine(prefill) {
  const container = document.getElementById('chemicalLines');
  const div = document.createElement('div');
  div.className = 'chem-line';
  const prodOptions = DB.products.map(p =>
    `<option value="${p.ProductID}" data-unit="${p.Unit}" data-cost="${p.CostPerUnit}" ${prefill?.ProductID === p.ProductID ? 'selected' : ''}>${p.ProductName}</option>`
  ).join('');

  const unitOptions = ['fl oz','pt','qt','gal','lb','oz (wt)'].map(u =>
    `<option value="${u}" ${(prefill?.Unit || 'fl oz') === u ? 'selected' : ''}>${u}</option>`
  ).join('');

  div.innerHTML = `
    <div class="form-group" style="margin:0">
      <label class="form-label">Product</label>
      <select class="form-input chem-product" onchange="this.closest('.chem-line').querySelector('.chem-unit').value = this.options[this.selectedIndex].dataset.unit || 'fl oz'">${prodOptions}</select>
    </div>
    <div class="form-group" style="margin:0">
      <label class="form-label">Rate/Ac</label>
      <input class="form-input chem-rate" type="number" step="0.01" value="${prefill?.RatePerAcre||''}" placeholder="0">
    </div>
    <div class="form-group" style="margin:0">
      <label class="form-label">Unit</label>
      <select class="form-input chem-unit">${unitOptions}</select>
    </div>
    <div class="form-group" style="margin:0">
      <label class="form-label">By</label>
      <select class="form-input chem-supplied">
        <option ${prefill?.SuppliedBy==='Me'?'selected':''}>Me</option>
        <option ${prefill?.SuppliedBy==='Customer'?'selected':''}>Customer</option>
      </select>
    </div>
    <button class="chem-line-remove" onclick="this.parentElement.remove()">×</button>
  `;
  container.appendChild(div);
}

function applyTemplate() {
  const tmplId = document.getElementById('fTemplate').value;
  if (!tmplId) return;
  const tmpl  = DB.templates.find(t => t.TemplateID === tmplId);
  const sr    = parseFloat(tmpl?.SprayRate) || AppSettings.defaultSprayRate || 2;
  const prods = DB.templateProds.filter(p => p.TemplateID === tmplId)
    .map(p => ({ ...p, RatePerAcre: Math.round(templateLineRatePerAcre(p, sr) * 1000) / 1000 }));
  document.getElementById('chemicalLines').innerHTML = '';
  prods.forEach(p => addChemicalLine(p));
  showToast(`Applied ${prods.length} chemicals from template`, 'success');
}

async function saveOrder() {
  const custId  = document.getElementById('fCustomer').value;
  const custName = document.getElementById('fCustomer').selectedOptions[0]?.text || '';
  const editId  = document.getElementById('editOrderId').value;
  // Generate a safe new ID by finding the highest existing ORD number and incrementing
  const newOrderId = (() => {
    const maxNum = DB.orders.reduce((max, o) => {
      const n = parseInt((o.OrderID || '').replace('ORD-', ''), 10);
      return isNaN(n) ? max : Math.max(max, n);
    }, 0);
    return 'ORD-' + String(maxNum + 1).padStart(3, '0');
  })();
  const orderId = editId || newOrderId;

  if (!custId) { showToast('Please select a customer', 'error'); return; }
  // Allow either real fields OR a placeholder acre entry
  const placeholderAcres = parseFloat(document.getElementById('fPlaceholderAcres')?.value || 0);
  const hasPlaceholder   = document.getElementById('fUsePlaceholder')?.checked && placeholderAcres > 0;
  if (orderFieldsSelected.length === 0 && !hasPlaceholder) {
    showToast('Add at least one field or enter placeholder acres', 'error'); return;
  }
  // Build placeholder field entry if needed
  if (hasPlaceholder && orderFieldsSelected.length === 0) {
    const cust = DB.customers.find(c => c.CustomerID === custId);
    const addr = cust ? [cust.Address, cust.City, cust.State].filter(Boolean).join(', ') : '';
    orderFieldsSelected = [{
      FieldID:   'PH-' + custId,
      FieldName: document.getElementById('fPlaceholderName')?.value.trim() || 'Placeholder',
      Acres:     placeholderAcres,
      CentroidLat: cust?.MapCenterLat || '',
      CentroidLng: cust?.MapCenterLng || '',
      PolygonKML: '',
      _placeholder: true,
      _address: addr,
    }];
  }

  const totalAcres = orderFieldsSelected.reduce((s, f) => s + parseFloat(f.Acres || 0), 0);
  // Billable acres drives pricing + chemical quantity — defaults to field acres, but
  // can be edited when what's billed differs from actual field acreage.
  const billableAcresRaw = document.getElementById('fBillableAcres').value;
  const billableAcres = billableAcresRaw !== '' ? parseFloat(billableAcresRaw) || 0 : totalAcres;
  const ratePerAcre = parseFloat(document.getElementById('fRatePerAcre').value) || 0;
  const pricingType = document.getElementById('fPricingType').value;
  const scheduledDate = document.getElementById('fScheduledDate').value;

  // Collect chemical lines
  const lines = [];
  let chemCost = 0;
  document.querySelectorAll('.chem-line').forEach((row, i) => {
    const prodSel  = row.querySelector('.chem-product');
    const rateFld  = row.querySelector('.chem-rate');
    const unitFld  = row.querySelector('.chem-unit');
    const suppFld  = row.querySelector('.chem-supplied');
    if (!prodSel || !prodSel.value) return;
    const prod = DB.products.find(p => p.ProductID === prodSel.value) || {};
    const rate = parseFloat(rateFld?.value) || 0;
    const unit = unitFld?.value || prod.Unit || 'fl oz';
    const cost = parseFloat(prod.CostPerUnit || 0);
    // Convert entered rate to the product's base unit for cost calc
    // Liquid: entered unit → fl oz; Dry: lb/oz(wt) stored as-is
    const totalUnits = rate * billableAcres;
    const costUnits  = toBaseUnits(rate, unit, prod.Unit) * billableAcres;
    const lineCost   = costUnits * cost;
    if ((suppFld?.value || 'Me') !== 'Customer') chemCost += lineCost;
    lines.push({
      LineID: (editId ? DB.orderProds.find(l => l.OrderID === editId && l.ProductID === prodSel.value)?.LineID : null) || `OPL-${Date.now()}-${i}`,
      OrderID: orderId, ProductID: prodSel.value,
      ProductName: prod.ProductName || prodSel.value,
      RatePerAcre: rate, Unit: unit,
      SuppliedBy: suppFld?.value || 'Me',
      CostPerUnit: cost, Acres: billableAcres,
      TotalUnitsNeeded: totalUnits, TotalProductCost: lineCost
    });
  });

  const estTotal = pricingType === 'Flat Rate + Chemical'
    ? ratePerAcre * billableAcres + chemCost
    : ratePerAcre * billableAcres;

  // Auto-status logic: future scheduled date → Scheduled; cleared date → revert to Open
  let status = document.getElementById('fStatus').value;
  if (scheduledDate) {
    const today = new Date(); today.setHours(0,0,0,0);
    const sched = new Date(scheduledDate + 'T12:00:00');
    if (sched >= today && status === 'Open') status = 'Scheduled';
  } else {
    if (status === 'Scheduled') status = 'Open';
  }

  const order = {
    OrderID: orderId,
    OrderDate: editId ? toDateStr(DB.orders.find(o => o.OrderID === editId)?.OrderDate || new Date().toISOString().split('T')[0]) : new Date().toISOString().split('T')[0],
    CustomerID: custId,
    CustomerName: custName,
    CropType: document.getElementById('fCropType').value,
    PlantingDate: document.getElementById('fPlantingDate').value,
    RelativeMaturity: document.getElementById('fRelativeMaturity').value,
    ScheduledDate: scheduledDate,
    CompletedDate: editId ? (DB.orders.find(o => o.OrderID === editId)?.CompletedDate || '') : '',
    PilotID: document.getElementById('fPilot').value,
    PilotName: DB.pilots.find(p => p.PilotID === document.getElementById('fPilot').value)?.Name || '',
    Status: status,
    PricingType: pricingType,
    RatePerAcre: ratePerAcre,
    TotalAcres: totalAcres,
    BillableAcres: billableAcres,
    EstimatedTotal: estTotal,
    ChemicalCost: chemCost,
    TemplateUsed: document.getElementById('fTemplate').value,
    Invoiced: document.getElementById('fInvoiced').value,
    DJI_FlightFile: '',
    Attachments: document.getElementById('fAttachments').value,
    Notes: document.getElementById('fNotes').value
  };

  const originalStatus = document.getElementById('fStatus').value;

  // ── Optimistic UI: update local state and close modal immediately ──────────
  const existIdx = DB.orders.findIndex(o => o.OrderID === orderId);
  if (existIdx > -1) DB.orders[existIdx] = order; else DB.orders.push(order);

  // Update orderFields in local state
  const newOrderFields = orderFieldsSelected.map((f, i) => ({
    LineID: `OFL-${orderId}-${i}`, OrderID: orderId,
    FieldID: f.FieldID, FieldName: f.FieldName, CustomerID: custId, Acres: f.Acres, Notes: ''
  }));
  const oldOrderFields = editId ? DB.orderFields.filter(f => f.OrderID === orderId) : [];
  if (editId) DB.orderFields = DB.orderFields.filter(f => f.OrderID !== orderId);
  newOrderFields.forEach(f => DB.orderFields.push(f));

  // Update orderProds in local state
  const oldOrderProds = editId ? DB.orderProds.filter(p => p.OrderID === orderId) : [];
  if (editId) DB.orderProds = DB.orderProds.filter(p => p.OrderID !== orderId);
  lines.forEach(l => DB.orderProds.push(l));

  saveToLocalStorage();
  closeModal();
  renderView(currentView);
  showToast((editId ? 'Order updated' : 'Order created') + (status !== originalStatus ? ' · Status → ' + status : ''), 'success');

  // ── Background: fire all sheet writes in parallel where possible ───────────
  const writes = [];

  // 1. Write the order row
  writes.push(writeRow('orders', order));

  // 2. Delete old orderFields and orderProds in parallel
  const deletions = [
    ...oldOrderFields.map(f => writeRow('orderFields', { LineID: f.LineID, _delete: true })),
    ...oldOrderProds.map(p => writeRow('orderProds',   { LineID: p.LineID, _delete: true })),
  ];
  await Promise.all([...writes, ...deletions]);

  // 3. Insert new orderFields and orderProds in parallel
  await Promise.all([
    ...newOrderFields.map(f => writeRow('orderFields', f)),
    ...lines.map(l => writeRow('orderProds', l)),
  ]);
}

// ── DELETE ORDER ─────────────────────────────────────────────────────────────
async function deleteOrder() {
  const editId = document.getElementById('editOrderId').value;
  if (!editId) return;
  if (!confirm(`Delete order ${editId}? This will also remove all linked field and chemical records. This cannot be undone.`)) return;

  // Remove from local state
  const orderFields = DB.orderFields.filter(f => f.OrderID === editId);
  const orderProds  = DB.orderProds.filter(p => p.OrderID === editId);
  DB.orders      = DB.orders.filter(o => o.OrderID !== editId);
  DB.orderFields = DB.orderFields.filter(f => f.OrderID !== editId);
  DB.orderProds  = DB.orderProds.filter(p => p.OrderID !== editId);

  saveToLocalStorage();
  closeModal();
  navigateTo('orders');
  showToast(`Order ${editId} deleted`, 'success');

  // Background: delete all related rows in parallel
  await Promise.all([
    writeRow('orders', { OrderID: editId, _delete: true }),
    ...orderFields.map(f => writeRow('orderFields', { LineID: f.LineID, _delete: true })),
    ...orderProds.map(p => writeRow('orderProds',   { LineID: p.LineID, _delete: true })),
  ]);
}

// ── WRITE TO SHEET ───────────────────────────────────────────────────────────
// ── WRITE QUEUE ──────────────────────────────────────────────────────────────
// GAS can only process one request at a time (execution lock). Parallel writes
// from a single saveOrder() call — or rapid successive saves — cause dropped
// rows when requests pile up. This queue serializes every write so GAS never
// sees concurrent requests.
let _writeQueue = Promise.resolve();
function _queueWrite(fn) {
  // Chain this write onto the queue so GAS never sees concurrent requests.
  const result = _writeQueue.then(fn);
  // Keep the QUEUE itself moving even if this write fails, so later queued
  // writes still run — but return the real (possibly rejecting) promise to
  // the caller so failures are no longer silently swallowed.
  _writeQueue = result.catch(() => {});
  return result;
}

async function writeRow(table, data) {
  return _queueWrite(() => _writeRowImmediate(table, data));
}

async function _writeRowImmediate(table, data) {
  // Fields always contain KML polygons — always use POST to avoid URL length issues.
  // All other tables use GET (small payloads, more reliable response handling).
  const usePost = (table === 'fields');
  if (usePost) {
    await fetch(GAS_URL, {
      method:  'POST',
      mode:    'no-cors',
      headers: { 'Content-Type': 'text/plain' },
      body:    JSON.stringify({ action: 'write', table, data, key: AppSettings.apiKey || '' }),
    });
    console.log('Write POST:', table, data[Object.keys(data)[0]]);
    return;
  }
  // GET for all non-field tables
  const encoded = encodeURIComponent(JSON.stringify(data));
  const getUrl  = `${GAS_URL}?action=write&table=${table}&key=${apiKey()}&data=${encoded}`;
  if (getUrl.length > 6000) {
    // Safety fallback: very large non-field payload
    await fetch(GAS_URL, {
      method: 'POST', mode: 'no-cors',
      headers: { 'Content-Type': 'text/plain' },
      body: JSON.stringify({ action: 'write', table, data, key: AppSettings.apiKey || '' }),
    });
    console.log('Write POST (fallback):', table, data[Object.keys(data)[0]]);
    return;
  }
  const res    = await fetch(getUrl);
  const result = await res.json();
  if (result.error) {
    console.warn('Write error:', result.error);
    checkAuthError(result.error);
    throw new Error(result.error);
  }
  console.log('Write OK:', result.action, table, data[Object.keys(data)[0]]);
}

// ── HELPERS ──────────────────────────────────────────────────────────────────
// Returns home base {lat,lng,label} — pilot-specific if set, else AppSettings global
function getHomeBase(pilotId) {
  if (pilotId) {
    const pilot = DB.pilots.find(p => p.PilotID === pilotId);
    if (pilot&&pilot.HomeBaseLat&&pilot.HomeBaseLng) {
      return { lat: parseFloat(pilot.HomeBaseLat), lng: parseFloat(pilot.HomeBaseLng),
               label: pilot.HomeBaseLabel || pilot.Name + ' Home' };
    }
  }
  if (AppSettings.homeBaseLat && AppSettings.homeBaseLng) {
    return { lat: parseFloat(AppSettings.homeBaseLat), lng: parseFloat(AppSettings.homeBaseLng),
             label: AppSettings.homeBaseLabel || 'Home Base' };
  }
  return null;
}

function nextId(prefix, existing) {
  // Use timestamp suffix to guarantee uniqueness across sessions and devices
  // Fall back to incrementing only if we need a readable ID (e.g. CUST-, PLT-)
  const nums = existing.map(id => parseInt(id.replace(prefix + '-', '') || 0)).filter(Boolean);
  const max  = nums.length ? Math.max(...nums) : 0;
  const next = max + 1;
  // Check if next sequential ID already exists (race condition guard)
  const candidate = `${prefix}-${String(next).padStart(3, '0')}`;
  if (existing.includes(candidate)) {
    // Fallback: use timestamp to guarantee uniqueness
    return `${prefix}-${Date.now().toString(36).toUpperCase().slice(-4)}`;
  }
  return candidate;
}

function fmtDate(dateStr) {
  if (!dateStr || dateStr === '—') return '—';
  try {
    const s = String(dateStr).trim();
    let d;
    // Google Sheets date serial (number of days since Dec 30 1899)
    if (/^\d{4,5}(\.\d+)?$/.test(s)) {
      d = new Date((parseFloat(s) - 25569) * 86400 * 1000);
    }
    // Full ISO timestamp — strip time component
    else if (s.includes('T')) {
      d = new Date(s.split('T')[0] + 'T12:00:00');
    }
    // Plain YYYY-MM-DD
    else if (/^\d{4}-\d{2}-\d{2}$/.test(s)) {
      d = new Date(s + 'T12:00:00');
    }
    // Anything else — try direct parse
    else {
      d = new Date(s);
    }
    if (isNaN(d.getTime())) return dateStr;
    return d.toLocaleDateString('en-US', { month:'short', day:'numeric', year:'numeric' });
  } catch { return String(dateStr); }
}

function toDateStr(val) {
  // Normalize any date value to YYYY-MM-DD string for storage
  if (!val) return '';
  const s = String(val).trim();
  if (/^\d{4}-\d{2}-\d{2}$/.test(s)) return s;          // already clean
  if (s.includes('T')) return s.split('T')[0];            // strip timestamp
  if (/^\d{4,5}(\.\d+)?$/.test(s)) {                      // Sheets serial
    const d = new Date((parseFloat(s) - 25569) * 86400 * 1000);
    return d.toISOString().split('T')[0];
  }
  const d = new Date(s);
  if (!isNaN(d.getTime())) return d.toISOString().split('T')[0];
  return s;
}

function openModal(id) {
  document.getElementById('modalOverlay').classList.add('active');
  document.getElementById(id).classList.add('active');
}

function closeModal() {
  document.getElementById('modalOverlay').classList.remove('active');
  document.querySelectorAll('.modal').forEach(m => m.classList.remove('active'));
}

function toggleSidebar(force) {
  const sb = document.getElementById('sidebar');
  if (force === false) { sb.classList.remove('open'); return; }
  sb.classList.toggle('open');
}

function showToast(msg, type) {
  const t = document.getElementById('toast');
  t.textContent = msg;
  t.className = 'toast show ' + (type || '');
  setTimeout(() => { t.className = 'toast'; }, 3000);
}

// ── SMART SCHEDULING ─────────────────────────────────────────────────────────

let scheduleState = {
  weekStart:    null,   // Monday of displayed week (YYYY-MM-DD)
  activePilot:  '',     // '' = show all pilots (kept for detail/route compat)
  showAll:      false,  // include orders that already have a date
  showProducts: true,   // toggle product list on cards
  dragging:     null,   // { orderId, fromDay } during drag
  dayDetail:    null,   // date string currently shown in map panel
  detailPilot:  null,   // pilot filter for detail map
  detailMap:    null,   // Leaflet map instance for day detail
};

// ── DATE HELPERS ─────────────────────────────────────────────────────────────
function schedWeekDates(weekStart) {
  const dates = [];
  for (let i = 0; i < 7; i++) {
    const d = new Date(weekStart + 'T12:00:00');
    d.setDate(d.getDate() + i);
    dates.push(d.toISOString().split('T')[0]);
  }
  return dates;
}

function schedMonday(fromDate) {
  const d = new Date((fromDate || new Date().toISOString().split('T')[0]) + 'T12:00:00');
  const day = d.getDay();
  d.setDate(d.getDate() - (day === 0 ? 6 : day - 1));
  return d.toISOString().split('T')[0];
}

function schedFmtDay(dateStr) {
  const d = new Date(dateStr + 'T12:00:00');
  return d.toLocaleDateString('en-US', { weekday: 'short', month: 'numeric', day: 'numeric' });
}

// ── NEAREST-NEIGHBOR AUTO-ROUTE ───────────────────────────────────────────────
function autoRouteDay(dateStr, pilotId) {
  const home = getHomeBase(pilotId);
  if (!home) { showToast('Set a home base in Settings (or pilot record) first', 'error'); return; }

  const dayOrders = DB.orders.filter(o =>
    o.ScheduledDate === dateStr &&
    (!pilotId || o.PilotID === pilotId)
  );

  if (dayOrders.length < 2) { showToast('Need at least 2 fields to auto-route', 'error'); return; }

  // Get centroids
  const withPos = dayOrders.map(o => {
    const of = DB.orderFields.find(f => f.OrderID === o.OrderID);
    const f  = of ? DB.fields.find(x => x.FieldID === of.FieldID) : null;
    const lat = parseFloat(f?.CentroidLat || o.CentroidLat);
    const lng = parseFloat(f?.CentroidLng || o.CentroidLng);
    return { order: o, lat: isNaN(lat) ? null : lat, lng: isNaN(lng) ? null : lng };
  }).filter(x => x.lat !== null);

  if (withPos.length < 2) { showToast('Not enough GPS data to auto-route', 'error'); return; }

  // Nearest-neighbor greedy from home base
  let current = home;
  const unvisited = [...withPos];
  const sorted = [];
  while (unvisited.length) {
    let best = 0, bestDist = Infinity;
    unvisited.forEach((x, i) => {
      const d = GeoUtils.haversineKm(current, x);
      if (d < bestDist) { bestDist = d; best = i; }
    });
    sorted.push(unvisited.splice(best, 1)[0]);
    current = sorted[sorted.length - 1];
  }

  // Store display order in localStorage (no sheet column for sequence)
  const key = `sched_order_${dateStr}_${pilotId || 'all'}`;
  const orderedIds = sorted.map(x => x.order.OrderID);
  try { localStorage.setItem(key, JSON.stringify(orderedIds)); } catch(e) {}

  renderSchedule();
  showToast(`Auto-routed ${sorted.length} fields`, 'success');
}

function getScheduleOrder(dateStr, pilotId) {
  // Try pilot-specific key first, then fall back to 'all' key
  // (handles case where order was set while viewing "All Pilots")
  const keys = pilotId
    ? [`sched_order_${dateStr}_${pilotId}`, `sched_order_${dateStr}_all`]
    : [`sched_order_${dateStr}_all`];
  for (const key of keys) {
    try {
      const s = localStorage.getItem(key);
      if (s) return JSON.parse(s);
    } catch(e) {}
  }
  return null;
}

// ── ASSIGN ORDER TO DATE + PILOT ─────────────────────────────────────────────
async function schedAssign(orderId, newDate, newPilotId) {
  const o = DB.orders.find(x => x.OrderID === orderId);
  if (!o) return;

  const prevDate   = o.ScheduledDate;
  const prevPilot  = o.PilotID;
  const prevStatus = o.Status;

  o.ScheduledDate = newDate;
  if (newPilotId) {
    const p = DB.pilots.find(x => x.PilotID === newPilotId);
    o.PilotID   = newPilotId;
    o.PilotName = p?.Name || o.PilotName;
  }
  if (newDate && o.Status === 'Open') o.Status = 'Scheduled';
  saveToLocalStorage();
  renderSchedule();

  try {
    await writeRow('orders', o);
  } catch(e) {
    showToast('Save failed — changes reverted', 'error');
    o.ScheduledDate = prevDate;
    o.PilotID       = prevPilot;
    o.Status        = prevStatus;
    saveToLocalStorage();
    renderSchedule();
  }
}

// ── MAIN RENDER ───────────────────────────────────────────────────────────────

// ── SHARED ORDER CARD BUILDER ─────────────────────────────────────────────────
function buildSchedCardBody(o, { compact = false } = {}) {
  const oFields   = DB.orderFields.filter(f => f.OrderID === o.OrderID);
  const oProds    = DB.orderProds.filter(p => p.OrderID === o.OrderID);
  const gr        = gduResults.find(r => r.orderId === o.OrderID);
  const urg       = gr ? GDUCalc.urgencyClass(gr) : '';
  const urgDot    = urg ? `<span class="sched-urg-dot sched-urg-${urg}" title="${urg}"></span>` : '';
  const fieldNames= oFields.map(f => f.FieldName).join(', ') || '—';
  const ac        = parseFloat(o.TotalAcres || 0);
  const pricing   = o.PricingType === 'Flat Rate + Chemical' ? 'Flat+Chem' : 'Flat Rate';
  const prodList  = oProds.map(p => `<div class="sched-prod-row">${p.ProductName} <span class="sched-prod-rate">${p.RatePerAcre} ${p.Unit}/ac</span></div>`).join('');

  let html = `
    <div class="sched-card-top">
      ${urgDot}
      <span class="sched-card-field">${fieldNames}</span>
      <span class="sched-card-acres">${ac.toFixed(1)} ac</span>
    </div>
    <div class="sched-card-sub">${o.CustomerName} · ${o.CropType || '—'} · <span class="sched-pricing-tag">${pricing}</span></div>`;

  if (!compact) {
    // Planting + RM
    const meta = [
      o.PlantingDate     ? 'Planted ' + fmtDate(o.PlantingDate) : '',
      o.RelativeMaturity ? 'RM ' + o.RelativeMaturity : ''
    ].filter(Boolean).join(' · ');
    if (meta) html += `<div class="sched-card-meta">${meta}</div>`;

    // GDU window — vtDate is true VT (100%), windowEnd is R2 cutoff
    const fmtShort = d => { try { const dt=new Date(d+'T12:00:00'); return dt.toLocaleDateString('en-US',{month:'short',day:'numeric'}); } catch(e){return d||'';} };
    if (gr && gr.vtDate) {
      html += `<div class="sched-suggest-label">VT ${fmtShort(gr.vtDate)} · R2 ${fmtShort(gr.windowEnd)}</div>`;
    } else if (o.PlantingDate && o.RelativeMaturity) {
      html += `<div class="sched-suggest-label sched-suggest-hint">Run GDU for window dates</div>`;
    }

    // Products (toggled by scheduleState.showProducts)
    if (oProds.length && scheduleState.showProducts) {
      html += `<div class="sched-card-prods">${prodList}</div>`;
    }
  }

  return html;
}

function renderSchedule() {
  const el = document.getElementById('scheduleContent');
  if (!el) return;

  if (!scheduleState.weekStart) scheduleState.weekStart = schedMonday(null);

  const weekDates = schedWeekDates(scheduleState.weekStart);
  const pilots    = DB.pilots.filter(p => p.Active === 'Yes');
  const today     = new Date().toISOString().split('T')[0];

  // ── Pool orders ──────────────────────────────────────────────────────────
  const poolOrders = DB.orders.filter(o => {
    if (!['Open','Scheduled'].includes(o.Status)) return false;
    if (!scheduleState.showAll && o.ScheduledDate) return false;
    return true;
  }).sort((a, b) => {
    const ga = gduResults.find(r => r.orderId === a.OrderID);
    const gb = gduResults.find(r => r.orderId === b.OrderID);
    const vtA = ga?.vtDate || '9999-99-99';
    const vtB = gb?.vtDate || '9999-99-99';
    if (vtA !== vtB) return vtA.localeCompare(vtB);
    if (AppSettings.homeBaseLat && AppSettings.homeBaseLng) {
      const home = getHomeBase(a.PilotID || b.PilotID);
      if (home) {
        const getPos = o => {
          const of = DB.orderFields.find(f => f.OrderID === o.OrderID);
          const f  = of ? DB.fields.find(x => x.FieldID === of.FieldID) : null;
          return f?.CentroidLat ? { lat: parseFloat(f.CentroidLat), lng: parseFloat(f.CentroidLng) } : null;
        };
        const posA = getPos(a), posB = getPos(b);
        if (posA && posB) return GeoUtils.haversineKm(home, posA) - GeoUtils.haversineKm(home, posB);
      }
    }
    return (a.CustomerName || '').localeCompare(b.CustomerName || '');
  });

  const poolHtml = poolOrders.length === 0
    ? '<div class="sched-pool-empty">All orders scheduled</div>'
    : poolOrders.map(o => {
        const isSelected = _schedSelected === o.OrderID;
        return `<div class="sched-pool-card ${isSelected ? 'sched-pool-selected' : ''}" draggable="true"
            data-order-id="${o.OrderID}"
            ondragstart="schedDragStart(event,'${o.OrderID}','')"
            ondragend="schedDragEnd(event)"
            onclick="schedSelectCard('${o.OrderID}')">
          ${buildSchedCardBody(o)}
          ${o.PilotName ? `<span class="sched-chip">${o.PilotName}</span>` : ''}
        </div>`;
      }).join('');

  // ── Build one pilot section per pilot + unassigned ───────────────────────
  function buildPilotSection(pilotId, pilotName, target) {
    const isUnassigned = !pilotId;
    const dayColsHtml = weekDates.map(date => {
      let dayOrders = DB.orders.filter(o =>
        o.ScheduledDate === date &&
        (isUnassigned ? !o.PilotID : o.PilotID === pilotId) &&
        ['Open','Scheduled','Completed'].includes(o.Status)
      );
      const routeOrder = getScheduleOrder(date, pilotId);
      if (routeOrder) {
        dayOrders = [
          ...routeOrder.map(id => dayOrders.find(o => o.OrderID === id)).filter(Boolean),
          ...dayOrders.filter(o => !routeOrder.includes(o.OrderID))
        ];
      }
      const totalAc  = dayOrders.reduce((s, o) => s + parseFloat(o.TotalAcres || 0), 0);
      const pct      = target ? Math.min(100, (totalAc / target) * 100) : 0;
      const barColor = pct >= 100 ? 'var(--danger)' : pct >= 80 ? 'var(--warn)' : 'var(--accent2)';
      const isToday  = date === today;
      const isActive = scheduleState.dayDetail === date && scheduleState.detailPilot === (pilotId||'');

      const cardsHtml = dayOrders.map(o => {
        const isDone = o.Status === 'Completed';
        return `<div class="sched-day-card ${isDone ? 'sched-done' : ''}"
            draggable="true"
            data-order-id="${o.OrderID}"
            ondragstart="schedDragStart(event,'${o.OrderID}','${date}')"
            ondragend="schedDragEnd(event)"
            onclick="event.stopPropagation();viewOrder('${o.OrderID}')">
          ${buildSchedCardBody(o, { compact: false })}
          <div class="sched-card-actions">
            <button class="sched-move-btn" onclick="schedMoveCard('${date}','${o.OrderID}',-1,event)" title="Move up">▲</button>
            <button class="sched-move-btn" onclick="schedMoveCard('${date}','${o.OrderID}',1,event)" title="Move down">▼</button>
            <span style="flex:1"></span>
            <button class="sched-unassign-btn" onclick="schedUnassign('${o.OrderID}',event)" title="Return to pool">✕</button>
          </div>
        </div>`;
      }).join('');

      const tapTarget = _schedSelected && !isUnassigned ? 'sched-tap-target' : '';
      return `<div class="sched-day-col ${isToday ? 'sched-today' : ''} ${isActive ? 'sched-day-active' : ''} ${tapTarget}"
          data-date="${date}" data-pilot="${pilotId||''}"
          ondragover="event.preventDefault();event.currentTarget.classList.add('sched-drop-target')"
          ondragleave="event.currentTarget.classList.remove('sched-drop-target')"
          ondrop="schedDrop(event,'${date}','${pilotId||''}')"
          onclick="schedTapDay('${date}','${pilotId||''}')">
        <div class="sched-day-header">
          <span class="sched-day-acres">${totalAc.toFixed(0)}${target ? '/' + target : ''} ac</span>
        </div>
        ${target ? `<div class="sched-acre-bar"><div class="sched-acre-fill" style="width:${pct}%;background:${barColor}"></div></div>` : ''}
        <div class="sched-day-cards">${cardsHtml}</div>
        ${!isUnassigned ? `<div class="sched-day-footer">
          <button class="sched-route-btn" onclick="event.stopPropagation();autoRouteDay('${date}','${pilotId}')" title="Auto-route by distance">⇌ Route</button>
        </div>` : ''}
      </div>`;
    }).join('');

    const targetLabel = target ? `${target} ac` : '';
    const isActive    = scheduleState.detailPilot === (pilotId||'') && scheduleState.dayDetail;
    return `<div class="sched-pilot-row ${isUnassigned ? 'sched-pilot-row-ua' : ''}">
      <div class="sched-pilot-label">
        <span class="sched-pilot-label-name">${pilotName}</span>
        ${targetLabel ? `<span class="sched-pilot-label-target">${targetLabel}/day</span>` : ''}
        ${!isUnassigned ? `<button class="sched-route-btn sched-route-week"
          onclick="autoRouteWeek('${pilotId}')"
          title="Auto-route all days this week">⇌</button>` : ''}
      </div>
      <div class="sched-cols">${dayColsHtml}</div>
    </div>`;
  }

  // Build sections for each pilot + unassigned
  const pilotSections = [
    ...pilots.map(p => buildPilotSection(
      p.PilotID, p.Name,
      AppSettings.pilotTargets?.[p.PilotID] || AppSettings.defaultDailyAcres || 200
    )),
    buildPilotSection('', 'Unassigned', 0)
  ].join('');

  el.innerHTML = `
    <div class="sched-toolbar">
      <div class="sched-nav">
        <button class="btn-ghost sched-nav-btn" onclick="schedChangeWeek(-1)">‹ Prev</button>
        <span class="sched-week-label">${schedFmtDay(weekDates[0])} – ${schedFmtDay(weekDates[6])}</span>
        <button class="btn-ghost sched-nav-btn" onclick="schedChangeWeek(1)">Next ›</button>
        <button class="btn-ghost sched-nav-btn" onclick="scheduleState.weekStart=schedMonday(null);renderSchedule()">Today</button>
      </div>
      <label class="sched-showall-label">
        <input type="checkbox" ${scheduleState.showAll ? 'checked' : ''} onchange="scheduleState.showAll=this.checked;renderSchedule()">
        Scheduled in pool
      </label>
      <button class="sched-toggle-btn ${scheduleState.showProducts ? 'active' : ''}"
        onclick="scheduleState.showProducts=!scheduleState.showProducts;renderSchedule()">
        ${scheduleState.showProducts ? '🧪 Hide Products' : '🧪 Show Products'}
      </button>
    </div>
    <div class="sched-body">
      <div class="sched-pool">
        <div class="sched-pool-header">
          Unscheduled <span class="sched-pool-count">${poolOrders.length}</span>
          <div class="sched-instructions">${_schedSelected ? '👆 Tap a day in a pilot row' : 'Tap a card to select'}</div>
        </div>
        <div class="sched-pool-list">${poolHtml}</div>
      </div>
      <div class="sched-grid">
        <div class="sched-grid-scroll">
          <div class="sched-grid-inner">
            <div class="sched-week-header">
              ${weekDates.map(d => `<div class="sched-week-day-lbl ${d === today ? 'sched-today-label' : ''}">${schedFmtDay(d)}</div>`).join('')}
            </div>
            <div class="sched-pilot-rows">${pilotSections}</div>
          </div>
        </div>
      </div>
      <div class="sched-detail" id="schedDetail">
        <div class="sched-detail-placeholder">Click a day to see field map</div>
      </div>
    </div>`;

  if (scheduleState.dayDetail) schedRenderDetail(scheduleState.dayDetail);
}

function autoRouteWeek(pilotId) {
  const weekDates = schedWeekDates(scheduleState.weekStart);
  weekDates.forEach(d => autoRouteDay(d, pilotId));
}

function schedChangeWeek(dir) {
  const d = new Date(scheduleState.weekStart + 'T12:00:00');
  d.setDate(d.getDate() + dir * 7);
  scheduleState.weekStart = d.toISOString().split('T')[0];
  renderSchedule();
}

function schedSelectDay(date) {
  scheduleState.dayDetail = scheduleState.dayDetail === date ? null : date;
  renderSchedule();
}

// ── DAY DETAIL MAP ────────────────────────────────────────────────────────────
function schedRenderDetail(date) {
  const el = document.getElementById('schedDetail');
  if (!el) return;
  if (!date) {
    el.innerHTML = '<div class="sched-detail-placeholder">Click a day to see field map</div>';
    if (scheduleState.detailMap) { scheduleState.detailMap.remove(); scheduleState.detailMap = null; }
    return;
  }
  const activePilot = scheduleState.activePilot;
  let dayOrders = DB.orders.filter(o => o.ScheduledDate === date &&
    (!activePilot || o.PilotID === activePilot));

  const routeOrder = getScheduleOrder(date, activePilot);
  if (routeOrder) {
    dayOrders = [
      ...routeOrder.map(id => dayOrders.find(o => o.OrderID === id)).filter(Boolean),
      ...dayOrders.filter(o => !routeOrder.includes(o.OrderID))
    ];
  }

  if (!dayOrders.length) {
    el.innerHTML = '<div class="sched-detail-placeholder">No orders on this day</div>';
    return;
  }

  const COLORS = ['#4FC3F7','#81C784','#FFB74D','#F48FB1','#CE93D8','#80DEEA','#FFCC02','#a5d6a7'];

  const listHtml = dayOrders.map((o, i) => {
    const of = DB.orderFields.filter(f => f.OrderID === o.OrderID);
    const color = COLORS[i % COLORS.length];
    return `<div class="sched-detail-row" style="border-left:3px solid ${color}">
      <span class="sched-detail-num" style="background:${color}">${i+1}</span>
      <div class="sched-detail-info">
        <div class="sched-detail-field">${of.map(f=>f.FieldName).join(', ')||'—'}</div>
        <div class="sched-detail-sub">${o.CustomerName} · ${parseFloat(o.TotalAcres||0).toFixed(1)} ac</div>
      </div>
    </div>`;
  }).join('');

  el.innerHTML = `
    <div class="sched-detail-header">${schedFmtDay(date)}<button class="sched-detail-close" onclick="scheduleState.dayDetail=null;schedRenderDetail(null)" title="Close map">✕</button></div>
    <div class="sched-detail-list">${listHtml}</div>
    <div id="schedDetailMap" style="height:280px;border-radius:var(--radius);overflow:hidden;margin-top:0.5rem"></div>`;

  // Render map
  if (typeof L === 'undefined') return;
  if (scheduleState.detailMap) { scheduleState.detailMap.remove(); scheduleState.detailMap = null; }

  setTimeout(() => {
    const mapEl = document.getElementById('schedDetailMap');
    if (!mapEl) return;
    const m = L.map(mapEl, { zoomControl: true });
    L.tileLayer('https://server.arcgisonline.com/ArcGIS/rest/services/World_Imagery/MapServer/tile/{z}/{y}/{x}', { maxZoom: 19 }).addTo(m);
    L.tileLayer('https://server.arcgisonline.com/ArcGIS/rest/services/Reference/World_Transportation/MapServer/tile/{z}/{y}/{x}', { maxZoom: 19, opacity: 0.7 }).addTo(m);
    scheduleState.detailMap = m;

    const bounds = [];

    // Home base marker
    const _hb = getHomeBase(activePilot);
    if (_hb) {
      const hll = [_hb.lat, _hb.lng];
      L.marker(hll, { icon: L.divIcon({ className: '', iconSize: [20,20], iconAnchor: [10,10],
        html: '<div style="width:20px;height:20px;background:#fff;border:3px solid #1a2332;border-radius:50%;box-shadow:0 1px 4px rgba(0,0,0,0.4)"></div>'
      }) }).bindTooltip(_hb.label).addTo(m);
      bounds.push(hll);
    }

    dayOrders.forEach((o, i) => {
      const color = COLORS[i % COLORS.length];
      const icon  = L.divIcon({ className: '', iconSize: [24,24], iconAnchor: [12,12],
        html: `<div style="width:24px;height:24px;background:${color};color:#fff;border-radius:50%;display:flex;align-items:center;justify-content:center;font-weight:700;font-size:11px;border:2px solid #fff;box-shadow:0 1px 4px rgba(0,0,0,0.4)">${i+1}</div>` });

      const of = DB.orderFields.filter(f => f.OrderID === o.OrderID);
      of.forEach(ofRow => {
        const f = DB.fields.find(x => x.FieldID === ofRow.FieldID);
        if (!f) return;
        if (f.PolygonKML) {
          GeoUtils.parseKMLAllRings(f.PolygonKML).forEach(pts => {
            if (pts.length >= 3) {
              const ll = pts.map(p => [p.lat, p.lng]);
              L.polygon(ll, { color, weight: 2, fillColor: color, fillOpacity: 0.25 }).addTo(m);
              ll.forEach(x => bounds.push(x));
            }
          });
        }
        if (f.CentroidLat && f.CentroidLng) {
          const fll = [parseFloat(f.CentroidLat), parseFloat(f.CentroidLng)];
          if (!isNaN(fll[0])) {
            L.marker(fll, { icon }).bindTooltip(`${i+1}. ${f.FieldName}`).addTo(m);
            if (!f.PolygonKML) bounds.push(fll);
          }
        }
      });
    });

    // Route line between field centroids in order
    const routePts = [];
    const _rhb = getHomeBase(activePilot);
    if (_rhb) routePts.push([_rhb.lat, _rhb.lng]);
    dayOrders.forEach(o => {
      const of = DB.orderFields.find(f => f.OrderID === o.OrderID);
      const f  = of ? DB.fields.find(x => x.FieldID === of.FieldID) : null;
      if (f?.CentroidLat) routePts.push([parseFloat(f.CentroidLat), parseFloat(f.CentroidLng)]);
    });
    if (routePts.length > 1) {
      L.polyline(routePts, { color: '#fff', weight: 1.5, dashArray: '6 4', opacity: 0.6 }).addTo(m);
    }

    if (bounds.length) m.fitBounds(bounds, { padding: [20, 20] });
  }, 80);
}

// ── MANUAL REORDER ────────────────────────────────────────────────────────────
function schedMoveCard(dateStr, orderId, dir, event) {
  if (event) event.stopPropagation();
  const activePilot = scheduleState.activePilot;
  const key = `sched_order_${dateStr}_${activePilot || 'all'}`;
  // Get current order or build from DB
  let current = getScheduleOrder(dateStr, activePilot);
  if (!current) {
    current = DB.orders
      .filter(o => o.ScheduledDate === dateStr && (!activePilot || o.PilotID === activePilot))
      .map(o => o.OrderID);
  }
  const idx = current.indexOf(orderId);
  if (idx === -1) return;
  const newIdx = idx + dir;
  if (newIdx < 0 || newIdx >= current.length) return;
  // Swap
  [current[idx], current[newIdx]] = [current[newIdx], current[idx]];
  try { localStorage.setItem(key, JSON.stringify(current)); } catch(e) {}
  renderSchedule();
}

// ── DRAG AND DROP + TAP-TO-ASSIGN (iOS-compatible) ───────────────────────────
let _schedSelected     = null; // orderId currently tapped/selected in pool
let _schedAssignPilot  = null; // pilot to assign on next tap-day (required)

function schedSelectCard(orderId) {
  _schedSelected    = _schedSelected === orderId ? null : orderId;
  _schedAssignPilot = null;
  // Update pool card highlights without scroll jump
  document.querySelectorAll('.sched-pool-card').forEach(el => {
    el.classList.toggle('sched-pool-selected', el.dataset.orderId === _schedSelected);
  });
  // Highlight all day columns as tap targets when a card is selected
  document.querySelectorAll('.sched-day-col').forEach(el => {
    el.classList.toggle('sched-tap-target', !!_schedSelected);
  });
  // Update instructions
  const instrEl = document.querySelector('.sched-instructions');
  if (instrEl) instrEl.textContent = _schedSelected ? '👆 Tap a day in a pilot row' : 'Tap a card to select';
}

function schedTapDay(date, pilotId) {
  if (_schedSelected) {
    // pilotId comes from which pilot row was tapped
    const assignPilot = pilotId || _schedAssignPilot;
    if (!assignPilot) {
      showToast('Tap a day in a pilot row to assign', 'error');
      return;
    }
    schedAssign(_schedSelected, date, assignPilot);
    _schedSelected    = null;
    _schedAssignPilot = null;
  } else {
    // Open detail map for this date/pilot
    scheduleState.dayDetail = (scheduleState.dayDetail === date && scheduleState.detailPilot === (pilotId||'')) ? null : date;
    scheduleState.detailPilot = pilotId || '';
    scheduleState.activePilot = pilotId || '';
    schedRenderDetail(scheduleState.dayDetail);
  }
}

// HTML5 drag (desktop)
function schedDragStart(event, orderId, fromDay) {
  scheduleState.dragging = { orderId, fromDay };
  event.dataTransfer.effectAllowed = 'move';
  event.dataTransfer.setData('text/plain', orderId);
  setTimeout(() => event.target.classList.add('sched-dragging'), 0);
}

function schedDragEnd(event) {
  event.target.classList.remove('sched-dragging');
  document.querySelectorAll('.sched-drop-target').forEach(el => el.classList.remove('sched-drop-target'));
  scheduleState.dragging = null;
}

function schedDrop(event, toDay, pilotId) {
  event.preventDefault();
  event.currentTarget.classList.remove('sched-drop-target');
  const orderId = event.dataTransfer.getData('text/plain');
  if (!orderId) return;
  // pilotId comes from which pilot row column was dropped into
  if (!pilotId) {
    showToast('Drop into a pilot row to assign', 'error');
    return;
  }
  schedAssign(orderId, toDay, pilotId);
}

// Unschedule an order (move back to pool)
function schedUnassign(orderId, event) {
  if (event) event.stopPropagation();
  const o = DB.orders.find(x => x.OrderID === orderId);
  if (!o) return;
  if (!confirm('Remove from schedule and return to pool?')) return;
  schedAssign(orderId, '', null);
}

