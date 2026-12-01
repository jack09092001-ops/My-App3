'use strict';

// ── 運動類型設定 ───────────────────────────────────────────────
// 熱量由使用者手動輸入（大卡）或由 Strava 同步帶入，此表只負責標籤、單位與月曆色條顏色。
// 舊版的 kcalPerUnit 自動換算係數已整組移除，請勿再加回來。
// 物件的鍵順序 = 下拉選單、圖例、彙總表的顯示順序。
const EXERCISE_TYPES = {
  spinBike: { label: '飛輪', unit: 'KM', color: '#2fa84f' }, // 綠
  roadBike: { label: '公路車', unit: 'KM', color: '#2f6fed' }, // 藍
  abMachine: { label: '健腹機', unit: '個', color: '#f08a24' }, // 橘
  jogging: { label: '慢跑', unit: 'KM', color: '#d64545' }, // 紅
  kettlebell: { label: '壺鈴有氧', unit: '個', color: '#e86fb0' }, // 粉紅
  other: { label: '其他', unit: '分鐘', color: '#e6c229' }, // 黃
};

const STORAGE_KEY = 'workout_records_v1';
const VITALS_STORAGE_KEY = 'daily_vitals_v1';
const PROFILE_STORAGE_KEY = 'user_profile_v1';
const LEGACY_WEIGHT_STORAGE_KEY = 'daily_weights_v1'; // 僅供一次性搬移，之後不再寫入
const LAST_BACKUP_STORAGE_KEY = 'workout_last_backup_v1';
const STRAVA_AUTH_STORAGE_KEY = 'strava_auth_v1'; // 金鑰與 token：刻意不放進備份
const STRAVA_SYNC_STORAGE_KEY = 'strava_sync_v1'; // 同步進度與「使用者刪掉、不要再加回來」的清單
const UI_TAB_STORAGE_KEY = 'workout_ui_tab_v1';
const BACKUP_APP_ID = 'workout-tracker';
const BACKUP_KEYS = [STORAGE_KEY, VITALS_STORAGE_KEY, PROFILE_STORAGE_KEY, STRAVA_SYNC_STORAGE_KEY];

const WEEKLY_GOAL_KCAL = 2500;

// 健康標準值（超出即以紅字標示）
const BP_SYSTOLIC_LIMIT = 120; // 標準：收縮壓 < 120 mmHg
const BP_DIASTOLIC_LIMIT = 80; // 標準：舒張壓 < 80 mmHg
const BMI_MIN = 18.5; // 正常區間：18.5 ≦ BMI < 24
const BMI_MAX = 24;
const SLEEP_MIN = 7; // 標準：7～9 小時
const SLEEP_MAX = 9;
const WATER_MIN = 2000; // 標準：2,000～2,500 ml
const WATER_MAX = 2500;

const RECIPIENT_EMAIL_HINT = 'jack09092001@gmail.com';

// Strava
const STRAVA_AUTHORIZE_URL = 'https://www.strava.com/oauth/authorize';
const STRAVA_TOKEN_URL = 'https://www.strava.com/oauth/token';
const STRAVA_API_BASE = 'https://www.strava.com/api/v3';
const STRAVA_AUTO_SYNC_INTERVAL_SEC = 60 * 60; // 開 App 時距上次同步超過 1 小時才自動同步
const STRAVA_RESYNC_OVERLAP_SEC = 7 * 24 * 60 * 60; // 往回多抓 7 天，接住晚上傳的活動（靠 stravaId 去重）
const STRAVA_MAX_DETAIL_FETCH = 40; // 單次同步最多逐筆查熱量的次數，避免撞到 Strava 的 100 次／15 分鐘限制
const STRAVA_RIDE_TYPES = ['Ride', 'MountainBikeRide', 'GravelRide', 'EBikeRide', 'EMountainBikeRide', 'Velomobile'];
const STRAVA_RUN_TYPES = ['Run', 'TrailRun', 'VirtualRun'];

// 折線圖尺寸與系列設定。
// 注意：顏色刻意寫死在這裡、以 SVG presentation attribute 輸出，而不是走 CSS class，
// 因為這張圖要序列化成獨立 SVG 再轉 PNG 塞進 Excel，屆時吃不到 style.css 也吃不到 CSS 變數。
const TREND_W = 640;
const TREND_H = 356;
const TREND_PAD_X = 30;
const TREND_PLOT_T = 20;
const TREND_PLOT_H = 196; // 繪圖區底部 = 216
const TREND_XLABEL_Y = 236;
const TREND_LEGEND_T = 258;
const TREND_FONT = "'Segoe UI','PingFang TC','Microsoft JhengHei',sans-serif";
const TREND_SERIES = [
  { key: 'weight', label: '體重', unit: 'kg', color: '#4a7fd6' },
  { key: 'systolic', label: '收縮壓', unit: 'mmHg', color: '#d64545' },
  { key: 'diastolic', label: '舒張壓', unit: 'mmHg', color: '#e0a72a' },
  { key: 'bmi', label: 'BMI', unit: '', color: '#8a5fd6' },
  { key: 'sleepHours', label: '睡眠', unit: '小時', color: '#2a9d5c' },
  { key: 'waterMl', label: '飲水', unit: 'ml', color: '#1f9bb8' },
];

const XLSX_RED_ARGB = 'FFD64545'; // 與 --color-danger 同色

// ── 共用小工具 ─────────────────────────────────────────────────
function escapeHtml(s) {
  return String(s).replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' })[c]);
}

function typeDef(key) {
  return EXERCISE_TYPES[key] || { label: key, unit: '', color: '#9aa5b1' };
}

function round1(v) {
  return Math.round((v || 0) * 10) / 10;
}

function readJsonKey(key) {
  const raw = localStorage.getItem(key);
  if (!raw) return null;
  try {
    return JSON.parse(raw);
  } catch (e) {
    return null;
  }
}

// ── 運動紀錄資料層 ─────────────────────────────────────────────
function loadRecords() {
  const parsed = readJsonKey(STORAGE_KEY);
  if (!Array.isArray(parsed)) return [];
  return parsed
    .filter((r) => r && typeof r === 'object' && typeof r.date === 'string')
    .map((r) => ({
      ...r,
      amount: typeof r.amount === 'number' && isFinite(r.amount) ? r.amount : null,
      calories: typeof r.calories === 'number' && isFinite(r.calories) ? r.calories : 0,
      source: r.source === 'strava' ? 'strava' : 'manual', // 舊資料沒有 source → 手動
    }));
}

function saveRecords(records) {
  localStorage.setItem(STORAGE_KEY, JSON.stringify(records));
}

function generateId() {
  return `${Date.now()}-${Math.random().toString(36).slice(2, 8)}`;
}

// ── 每日健康資料（體重／血壓／睡眠／飲水）層 ─────────────────────────
function loadVitals() {
  const parsed = readJsonKey(VITALS_STORAGE_KEY);
  if (!parsed || typeof parsed !== 'object' || Array.isArray(parsed)) return {};
  const num = (x) => (typeof x === 'number' && isFinite(x) && x > 0 ? x : null);
  const out = {};
  Object.keys(parsed).forEach((date) => {
    const v = parsed[date];
    if (!v || typeof v !== 'object') return;
    out[date] = {
      weight: num(v.weight),
      systolic: num(v.systolic),
      diastolic: num(v.diastolic),
      sleepHours: num(v.sleepHours),
      waterMl: num(v.waterMl),
      updatedAt: typeof v.updatedAt === 'string' ? v.updatedAt : null,
    };
  });
  return out;
}

function saveVitals(vitals) {
  localStorage.setItem(VITALS_STORAGE_KEY, JSON.stringify(vitals));
}

// 一次性搬移：舊版 daily_weights_v1 是 {date: number}，新版是 {date: {weight,...}}。
// 只在新 key 完全不存在時執行；舊 key 不刪除，留作保險。
function migrateLegacyWeights() {
  if (localStorage.getItem(VITALS_STORAGE_KEY) !== null) return;
  const legacy = readJsonKey(LEGACY_WEIGHT_STORAGE_KEY);
  if (!legacy || typeof legacy !== 'object' || Array.isArray(legacy)) return;

  const vitals = {};
  Object.keys(legacy).forEach((date) => {
    const w = Number(legacy[date]);
    if (isFinite(w) && w > 0) {
      vitals[date] = { weight: w, systolic: null, diastolic: null, sleepHours: null, waterMl: null, updatedAt: null };
    }
  });
  saveVitals(vitals);
}

function getVitalsForDate(dateStr, vitalsMap) {
  const map = vitalsMap || loadVitals();
  return Object.prototype.hasOwnProperty.call(map, dateStr) ? map[dateStr] : null;
}

// 只有體重沿用：往更早的日期找最近一筆「有體重」的紀錄。血壓、睡眠、飲水一律不沿用。絕不往未來找。
function getCarryForwardWeight(dateStr, vitalsMap) {
  const map = vitalsMap || loadVitals();
  const priorDates = Object.keys(map)
    .filter((d) => d < dateStr)
    .sort();
  for (let i = priorDates.length - 1; i >= 0; i -= 1) {
    const entry = map[priorDates[i]];
    if (entry && entry.weight !== null) {
      return { value: entry.weight, fromDate: priorDates[i] };
    }
  }
  return null;
}

// ── 個人設定資料層 ─────────────────────────────────────────────
function defaultProfile() {
  return { heightCm: null, monthBanner: { lastSeenMonth: null, dismissedMonths: [] } };
}

function loadProfile() {
  const base = defaultProfile();
  const parsed = readJsonKey(PROFILE_STORAGE_KEY);
  if (!parsed || typeof parsed !== 'object' || Array.isArray(parsed)) return base;
  const mb = parsed.monthBanner && typeof parsed.monthBanner === 'object' ? parsed.monthBanner : {};
  return {
    heightCm:
      typeof parsed.heightCm === 'number' && isFinite(parsed.heightCm) && parsed.heightCm > 0 ? parsed.heightCm : null,
    monthBanner: {
      lastSeenMonth: typeof mb.lastSeenMonth === 'string' ? mb.lastSeenMonth : null,
      dismissedMonths: Array.isArray(mb.dismissedMonths) ? mb.dismissedMonths : [],
    },
  };
}

function saveProfile(profile) {
  localStorage.setItem(PROFILE_STORAGE_KEY, JSON.stringify(profile));
}

// ── BMI／異常值判斷 ────────────────────────────────────────────
// BMI = 體重(kg) / 身高(m)²，四捨五入到小數一位。
function computeBmi(weightKg, heightCm) {
  if (typeof weightKg !== 'number' || !isFinite(weightKg) || weightKg <= 0) return null;
  if (typeof heightCm !== 'number' || !isFinite(heightCm) || heightCm <= 0) return null;
  const m = heightCm / 100;
  return Math.round((weightKg / (m * m)) * 10) / 10;
}

const isNum = (v) => typeof v === 'number' && isFinite(v);

// 判斷一律用「四捨五入後、畫面上真正顯示的那個數字」，
// 否則會出現顯示 24.0 卻是黑字（原值 23.96）這種看起來像 bug 的狀況。
function isSystolicAbnormal(v) {
  return isNum(v) && v >= BP_SYSTOLIC_LIMIT;
}

function isDiastolicAbnormal(v) {
  return isNum(v) && v >= BP_DIASTOLIC_LIMIT;
}

function isBmiAbnormal(v) {
  return isNum(v) && (v < BMI_MIN || v >= BMI_MAX);
}

function isSleepAbnormal(v) {
  return isNum(v) && (v < SLEEP_MIN || v > SLEEP_MAX);
}

function isWaterAbnormal(v) {
  return isNum(v) && (v < WATER_MIN || v > WATER_MAX);
}

// 健康指標定義：列表、月度總結、Excel 共用
const HEALTH_METRICS = [
  { key: 'weight', label: '體重', unit: 'kg', decimals: 1, isAbnormal: null, standard: '—' },
  { key: 'bmi', label: 'BMI', unit: '', decimals: 1, isAbnormal: isBmiAbnormal, standard: '18.5 ≦ BMI < 24' },
  { key: 'systolic', label: '收縮壓', unit: 'mmHg', decimals: 0, isAbnormal: isSystolicAbnormal, standard: '< 120' },
  { key: 'diastolic', label: '舒張壓', unit: 'mmHg', decimals: 0, isAbnormal: isDiastolicAbnormal, standard: '< 80' },
  { key: 'sleepHours', label: '睡眠', unit: '小時', decimals: 1, isAbnormal: isSleepAbnormal, standard: '7～9 小時' },
  { key: 'waterMl', label: '飲水', unit: 'ml', decimals: 0, isAbnormal: isWaterAbnormal, standard: '2,000～2,500 ml' },
];

// ── DOM 參照 ───────────────────────────────────────────────
const $ = (id) => document.getElementById(id);

const rolloverBanner = $('rollover-banner');
const rolloverBannerText = $('rollover-banner-text');
const rolloverExportBtn = $('rollover-export-btn');
const rolloverLaterBtn = $('rollover-later-btn');
const rolloverNeverBtn = $('rollover-never-btn');

const heightInput = $('height-cm');
const heightHint = $('height-hint');
const heightSaveBtn = $('height-save-btn');

const form = $('record-form');
const formTitle = $('form-title');
const idInput = $('record-id');
const dateInput = $('date');
const typeSelect = $('type');
const amountInput = $('amount');
const unitLabel = $('unit-label');
const caloriesInput = $('calories');
const submitBtn = $('submit-btn');
const cancelBtn = $('cancel-btn');
const errorDate = $('error-date');
const errorAmount = $('error-amount');
const errorCalories = $('error-calories');
const recordSourceHint = $('record-source-hint');

const calTitle = $('cal-title');
const calendarEl = $('calendar');
const dayDetailEl = $('day-detail');
const typeLegendEl = $('type-legend');
const monthTotalsTitle = $('month-totals-title');
const monthTotalsEl = $('month-totals');

const stravaStatusEl = $('strava-status');
const stravaSetupEl = $('strava-setup');
const stravaClientIdInput = $('strava-client-id');
const stravaClientSecretInput = $('strava-client-secret');
const stravaConnectBtn = $('strava-connect-btn');
const stravaSyncBtn = $('strava-sync-btn');
const stravaDisconnectBtn = $('strava-disconnect-btn');

const vitalsForm = $('vitals-form');
const vitalsFormTitle = $('vitals-form-title');
const vitalsEditingInput = $('vitals-editing-date');
const vitalsDateInput = $('vitals-date');
const vitalsWeightInput = $('vitals-weight');
const vitalsSysInput = $('vitals-systolic');
const vitalsDiaInput = $('vitals-diastolic');
const vitalsSleepInput = $('vitals-sleep');
const vitalsWaterInput = $('vitals-water');
const vitalsHint = $('vitals-hint');
const vitalsBmiPreview = $('vitals-bmi-preview');
const vitalsSubmitBtn = $('vitals-submit-btn');
const vitalsCancelBtn = $('vitals-cancel-btn');
const vitalsErrorDate = $('vitals-error-date');
const vitalsErrorValues = $('vitals-error-values');
const vitalsListEl = $('vitals-list');

const weeklyGoalContent = $('weekly-goal-content');
const summaryContent = $('summary-content');
const healthSummaryContent = $('health-summary-content');
const monthPickers = Array.from(document.querySelectorAll('.month-picker'));
const exportMonthLabel = $('export-month-label');
const exportExcelBtn = $('export-excel-btn');

// ── 畫面狀態 ───────────────────────────────────────────────
let selectedMonth = null; // 'YYYY-MM'，全 App 共用（月曆、兩個月度總結、Excel 匯出）
let selectedDay = null; // 月曆上被點選的日期 'YYYY-MM-DD'

// ── 日期／月份工具 ─────────────────────────────────────────────
function formatDate(d) {
  const yyyy = d.getFullYear();
  const mm = String(d.getMonth() + 1).padStart(2, '0');
  const dd = String(d.getDate()).padStart(2, '0');
  return `${yyyy}-${mm}-${dd}`;
}

function todayStr() {
  return formatDate(new Date());
}

function currentMonthStr() {
  return todayStr().slice(0, 7);
}

function monthOf(dateStr) {
  return dateStr.slice(0, 7);
}

function shiftMonth(month, delta) {
  const [y, m] = month.split('-').map(Number);
  const d = new Date(y, m - 1 + delta, 1);
  return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}`;
}

function prevMonthStr(month) {
  return shiftMonth(month, -1);
}

function monthBounds(month) {
  const [y, m] = month.split('-').map(Number);
  return { start: formatDate(new Date(y, m - 1, 1)), end: formatDate(new Date(y, m, 0)) };
}

function formatKcal(v) {
  return `${round1(v)} 大卡`;
}

function formatAmount(r) {
  const def = typeDef(r.type);
  return r.amount === null ? `— ${def.unit}` : `${r.amount} ${def.unit}`;
}

// 週一為錨點的週範圍，dateStr 為 'YYYY-MM-DD'
function getWeekRange(dateStr) {
  const [y, m, d] = dateStr.split('-').map(Number);
  const date = new Date(y, m - 1, d);
  const day = date.getDay(); // 0=週日..6=週六
  const diffToMonday = day === 0 ? -6 : 1 - day;
  const monday = new Date(date);
  monday.setDate(date.getDate() + diffToMonday);
  const sunday = new Date(monday);
  sunday.setDate(monday.getDate() + 6);
  return { start: formatDate(monday), end: formatDate(sunday) };
}

function computeWeeklyTotal(records, weekStart, weekEnd) {
  return records.filter((r) => r.date >= weekStart && r.date <= weekEnd).reduce((sum, r) => sum + r.calories, 0);
}

// ── 分頁 ───────────────────────────────────────────────────
function setActiveTab(tab) {
  const target = tab === 'health' ? 'health' : 'workout';
  document.querySelectorAll('[data-tab]').forEach((el) => {
    const t = el.dataset.tab;
    el.classList.toggle('hidden', t !== 'shared' && t !== target);
  });
  document.querySelectorAll('.tab-btn').forEach((btn) => {
    const active = btn.dataset.tabTarget === target;
    btn.classList.toggle('active', active);
    btn.setAttribute('aria-selected', active ? 'true' : 'false');
  });
  try {
    localStorage.setItem(UI_TAB_STORAGE_KEY, target);
  } catch (e) {
    // 無痕模式等情況存不了也沒關係，只是下次回到預設分頁
  }
}

function loadActiveTab() {
  try {
    return localStorage.getItem(UI_TAB_STORAGE_KEY) || 'workout';
  } catch (e) {
    return 'workout';
  }
}

// ── 月份切換（全 App 共用）──────────────────────────────────────
function setSelectedMonth(month) {
  if (!/^\d{4}-\d{2}$/.test(month || '')) return;
  selectedMonth = month;
  if (selectedDay && monthOf(selectedDay) !== month) selectedDay = null;
  monthPickers.forEach((p) => {
    p.value = month;
  });
  exportMonthLabel.textContent = month;
  renderAll();
}

// ── 初始化表單控制項 ────────────────────────────────────────
function populateTypeSelect() {
  typeSelect.innerHTML = '';
  Object.entries(EXERCISE_TYPES).forEach(([key, def]) => {
    const opt = document.createElement('option');
    opt.value = key;
    opt.textContent = def.label;
    typeSelect.appendChild(opt);
  });
}

function updateUnitLabel() {
  unitLabel.textContent = typeDef(typeSelect.value).unit;
}

function renderTypeLegend() {
  typeLegendEl.innerHTML = Object.values(EXERCISE_TYPES)
    .map((d) => `<span class="legend-item"><span class="legend-bar" style="background:${d.color}"></span>${d.label}</span>`)
    .join('');
}

// ── 運動表單模式切換 ───────────────────────────────────────────
function clearRecordErrors() {
  errorDate.textContent = '';
  errorAmount.textContent = '';
  errorCalories.textContent = '';
}

function resetForm(keepDate) {
  const date = keepDate || todayStr();
  idInput.value = '';
  form.reset();
  dateInput.value = date;
  typeSelect.selectedIndex = 0;
  updateUnitLabel();
  formTitle.textContent = '新增紀錄';
  submitBtn.textContent = '儲存';
  cancelBtn.classList.add('hidden');
  recordSourceHint.classList.add('hidden');
  clearRecordErrors();
}

function enterEditMode(record) {
  idInput.value = record.id;
  dateInput.value = record.date;
  typeSelect.value = record.type in EXERCISE_TYPES ? record.type : 'other';
  amountInput.value = record.amount === null ? '' : record.amount;
  caloriesInput.value = record.calories;
  updateUnitLabel();
  formTitle.textContent = record.source === 'strava' ? '編輯紀錄（Strava）' : '編輯紀錄';
  submitBtn.textContent = '更新';
  cancelBtn.classList.remove('hidden');
  recordSourceHint.classList.toggle('hidden', record.source !== 'strava');
  clearRecordErrors();
  $('form-section').scrollIntoView({ behavior: 'smooth', block: 'start' });
}

// ── 運動表單送出 ───────────────────────────────────────────────
function editingRecord() {
  return idInput.value ? loadRecords().find((r) => r.id === idInput.value) || null : null;
}

function validateForm() {
  let valid = true;
  clearRecordErrors();

  if (!dateInput.value) {
    errorDate.textContent = '請選擇日期';
    valid = false;
  }

  // Strava 帶進來的紀錄（例如重訓）可能沒有數量，允許留空；手動紀錄必填
  const editing = editingRecord();
  const amountOptional = editing && editing.source === 'strava';
  const amount = parseFloat(amountInput.value);
  if (amountInput.value === '' ? !amountOptional : !isFinite(amount) || amount <= 0) {
    errorAmount.textContent = '請輸入大於 0 的數量';
    valid = false;
  }

  const calories = parseFloat(caloriesInput.value);
  if (caloriesInput.value === '' || !isFinite(calories) || calories < 0) {
    errorCalories.textContent = '請輸入熱量（大卡）';
    valid = false;
  } else if (calories === 0 && !(editing && editing.source === 'strava')) {
    errorCalories.textContent = '請輸入大於 0 的熱量（大卡）';
    valid = false;
  }

  return valid;
}

function handleSubmit(e) {
  e.preventDefault();
  if (!validateForm()) return;

  const records = loadRecords();
  const date = dateInput.value;
  const type = typeSelect.value;
  const amount = amountInput.value === '' ? null : parseFloat(amountInput.value);
  const calories = parseFloat(caloriesInput.value);
  const now = new Date().toISOString();
  const editingId = idInput.value;

  if (editingId) {
    const idx = records.findIndex((r) => r.id === editingId);
    if (idx !== -1) {
      // 保留 source / stravaId；同步只新增沒見過的 stravaId，不會覆蓋使用者改過的紀錄
      records[idx] = { ...records[idx], date, type, amount, calories, updatedAt: now };
    }
  } else {
    records.push({ id: generateId(), date, type, amount, calories, source: 'manual', createdAt: now, updatedAt: now });
  }

  saveRecords(records);
  selectedDay = date;
  resetForm(date);
  if (monthOf(date) !== selectedMonth) setSelectedMonth(monthOf(date));
  else renderAll();
}

function deleteRecord(id) {
  const records = loadRecords();
  const target = records.find((r) => r.id === id);
  if (!target) return;
  if (!window.confirm(`確定要刪除 ${target.date} 的「${typeDef(target.type).label}」紀錄嗎？`)) return;

  // 刪掉的 Strava 紀錄要記下來，否則下次同步又會被加回來
  if (target.stravaId) {
    const sync = loadStravaSync();
    const sid = String(target.stravaId);
    if (!sync.ignoredIds.includes(sid)) sync.ignoredIds.push(sid);
    saveStravaSync(sync);
  }

  saveRecords(records.filter((r) => r.id !== id));
  if (idInput.value === id) resetForm();
  renderAll();
}

// ── 運動月曆 ───────────────────────────────────────────────
const CAL_MAX_BARS = 4;

function sortRecordsForDisplay(list) {
  const order = Object.keys(EXERCISE_TYPES);
  return list.slice().sort((a, b) => {
    const ia = order.indexOf(a.type);
    const ib = order.indexOf(b.type);
    if (ia !== ib) return (ia === -1 ? 99 : ia) - (ib === -1 ? 99 : ib);
    return (a.createdAt || '') < (b.createdAt || '') ? -1 : 1;
  });
}

function groupByDate(records) {
  const byDate = {};
  records.forEach((r) => {
    if (!byDate[r.date]) byDate[r.date] = [];
    byDate[r.date].push(r);
  });
  return byDate;
}

function renderCalendar() {
  const month = selectedMonth;
  const [y, m] = month.split('-').map(Number);
  calTitle.textContent = `${y} 年 ${m} 月`;

  const byDate = groupByDate(loadRecords().filter((r) => r.date.startsWith(month)));
  const lead = (new Date(y, m - 1, 1).getDay() + 6) % 7; // 週一開頭
  const daysInMonth = new Date(y, m, 0).getDate();
  const today = todayStr();

  const head = ['一', '二', '三', '四', '五', '六', '日'].map((w) => `<div class="cal-weekday">${w}</div>`).join('');

  const cells = [];
  for (let i = 0; i < lead; i += 1) cells.push('<div class="cal-cell cal-empty"></div>');
  for (let d = 1; d <= daysInMonth; d += 1) {
    const date = `${month}-${String(d).padStart(2, '0')}`;
    const list = sortRecordsForDisplay(byDate[date] || []);
    const bars = list
      .slice(0, CAL_MAX_BARS)
      .map((r) => `<span class="cal-bar" style="background:${typeDef(r.type).color}" title="${typeDef(r.type).label}"></span>`)
      .join('');
    const more = list.length > CAL_MAX_BARS ? `<span class="cal-more">+${list.length - CAL_MAX_BARS}</span>` : '';
    const cls = ['cal-cell', 'cal-day'];
    if (date === today) cls.push('is-today');
    if (date === selectedDay) cls.push('is-selected');
    if (list.length) cls.push('has-records');
    const label = list.length ? `${date}，${list.length} 筆運動` : date;
    cells.push(
      `<button type="button" class="${cls.join(' ')}" data-date="${date}" aria-label="${label}"><span class="cal-date">${d}</span><span class="cal-bars">${bars}${more}</span></button>`
    );
  }
  while (cells.length % 7 !== 0) cells.push('<div class="cal-cell cal-empty"></div>');

  calendarEl.innerHTML = head + cells.join('');
  renderDayDetail();
}

function renderDayDetail() {
  if (!selectedDay) {
    dayDetailEl.classList.add('hidden');
    dayDetailEl.innerHTML = '';
    return;
  }
  const list = sortRecordsForDisplay(loadRecords().filter((r) => r.date === selectedDay));
  const total = list.reduce((s, r) => s + r.calories, 0);

  const rows = list.length
    ? list
        .map((r) => {
          const def = typeDef(r.type);
          const badge = r.source === 'strava' ? '<span class="source-badge">Strava</span>' : '';
          const title = r.title ? `<span class="record-title">${escapeHtml(r.title)}</span>` : '';
          return `
            <div class="record-row">
              <div class="record-info">
                <span class="type-dot" style="background:${def.color}"></span>
                <span class="type-label">${def.label}</span>
                <span class="amount">${formatAmount(r)}</span>
                <span class="kcal">${formatKcal(r.calories)}</span>
                ${badge}${title}
              </div>
              <div class="record-actions">
                <button type="button" class="edit-btn" data-id="${r.id}">編輯</button>
                <button type="button" class="delete-btn" data-id="${r.id}">刪除</button>
              </div>
            </div>`;
        })
        .join('')
    : '<p class="empty-state small">這天沒有運動紀錄。</p>';

  dayDetailEl.innerHTML = `
    <div class="day-header">
      <span>${selectedDay}</span>
      <span class="day-total">當日小計：${formatKcal(total)}</span>
    </div>
    ${rows}
    <div class="form-actions">
      <button type="button" class="secondary" id="day-add-btn">在這天新增紀錄</button>
    </div>`;
  dayDetailEl.classList.remove('hidden');
}

function handleCalendarClick(e) {
  const cell = e.target.closest('.cal-day');
  if (!cell) return;
  const date = cell.dataset.date;
  selectedDay = selectedDay === date ? null : date;
  // 不在編輯模式時，把新增表單的日期順手帶成點選的那天
  if (selectedDay && !idInput.value) dateInput.value = selectedDay;
  renderCalendar();
}

function handleDayDetailClick(e) {
  const editBtn = e.target.closest('.edit-btn');
  const deleteBtn = e.target.closest('.delete-btn');
  if (editBtn) {
    const record = loadRecords().find((r) => r.id === editBtn.dataset.id);
    if (record) enterEditMode(record);
    return;
  }
  if (deleteBtn) {
    deleteRecord(deleteBtn.dataset.id);
    return;
  }
  if (e.target.closest('#day-add-btn')) {
    resetForm(selectedDay);
    $('form-section').scrollIntoView({ behavior: 'smooth', block: 'start' });
    amountInput.focus({ preventScroll: true });
  }
}

// ── 當月各項運動累積 ───────────────────────────────────────────
function computeMonthTotalsByType(monthRecords) {
  const totals = {};
  Object.keys(EXERCISE_TYPES).forEach((key) => {
    totals[key] = { amount: 0, calories: 0, count: 0 };
  });
  monthRecords.forEach((r) => {
    if (!totals[r.type]) totals[r.type] = { amount: 0, calories: 0, count: 0 };
    totals[r.type].amount += r.amount || 0;
    totals[r.type].calories += r.calories;
    totals[r.type].count += 1;
  });
  return totals;
}

function renderMonthTotals() {
  const [y, m] = selectedMonth.split('-').map(Number);
  monthTotalsTitle.textContent = `${y} 年 ${m} 月各項運動累積`;
  const totals = computeMonthTotalsByType(loadRecords().filter((r) => r.date.startsWith(selectedMonth)));
  let grand = 0;
  const rows = Object.keys(totals)
    .map((key) => {
      const t = totals[key];
      const def = typeDef(key);
      grand += t.calories;
      return `<tr class="${t.count ? '' : 'is-zero'}">
        <td><span class="type-dot" style="background:${def.color}"></span>${def.label}</td>
        <td class="num">${round1(t.amount)} ${def.unit}</td>
        <td class="num">${t.count} 次</td>
        <td class="num">${formatKcal(t.calories)}</td>
      </tr>`;
    })
    .join('');
  monthTotalsEl.innerHTML = `
    <table class="summary-table">
      <thead><tr><th>運動</th><th class="num">累積</th><th class="num">次數</th><th class="num">熱量</th></tr></thead>
      <tbody>
        ${rows}
        <tr class="total-row"><td>消耗熱量合計</td><td></td><td></td><td class="num">${formatKcal(grand)}</td></tr>
      </tbody>
    </table>`;
}

// ── 個人設定卡片 ───────────────────────────────────────────────
function renderProfileCard() {
  const profile = loadProfile();
  // 使用者正在輸入時不要覆寫他打的字（renderAll 可能因其他表單送出而被觸發）
  if (document.activeElement !== heightInput) {
    heightInput.value = profile.heightCm === null ? '' : profile.heightCm;
  }
  heightHint.textContent =
    profile.heightCm === null
      ? '尚未設定身高，設定後才能計算 BMI（只需設定一次，日後仍可修改）。'
      : `目前身高 ${profile.heightCm} cm，所有日期的 BMI 都以此值即時計算。`;
}

function handleProfileSave() {
  const heightCm = parseFloat(heightInput.value);
  if (!isFinite(heightCm) || heightCm <= 0 || heightCm > 300) {
    window.alert('請輸入有效的身高（cm）');
    return;
  }
  const profile = loadProfile();
  profile.heightCm = Math.round(heightCm * 10) / 10;
  saveProfile(profile);
  renderAll();
  updateVitalsBmiPreview();
}

// ── 每日健康紀錄表單 ───────────────────────────────────────────
function updateVitalsBmiPreview() {
  const heightCm = loadProfile().heightCm;
  const bmi = computeBmi(parseFloat(vitalsWeightInput.value), heightCm);

  vitalsBmiPreview.classList.remove('flag-abnormal');
  if (heightCm === null) {
    vitalsBmiPreview.textContent = 'BMI：請先於上方「個人設定」輸入身高';
    return;
  }
  if (bmi === null) {
    vitalsBmiPreview.textContent = 'BMI：請輸入體重';
    return;
  }
  vitalsBmiPreview.textContent = `BMI：${bmi}（正常區間 18.5 ≦ BMI < 24）`;
  vitalsBmiPreview.classList.toggle('flag-abnormal', isBmiAbnormal(bmi));
}

function updateVitalsFlags() {
  const pairs = [
    [vitalsSysInput, isSystolicAbnormal],
    [vitalsDiaInput, isDiastolicAbnormal],
    [vitalsSleepInput, isSleepAbnormal],
    [vitalsWaterInput, isWaterAbnormal],
  ];
  pairs.forEach(([el, fn]) => el.classList.toggle('input-abnormal', fn(parseFloat(el.value))));
}

// 帶入該日期的資料：已有紀錄→原值全部帶入（方便編輯）；
// 沒有紀錄→只沿用體重，血壓／睡眠／飲水一律留空。
function prefillVitalsForDate() {
  const date = vitalsDateInput.value || todayStr();
  const existing = getVitalsForDate(date);
  const fill = (el, v) => {
    el.value = v === null || v === undefined ? '' : v;
  };

  if (existing) {
    fill(vitalsWeightInput, existing.weight);
    fill(vitalsSysInput, existing.systolic);
    fill(vitalsDiaInput, existing.diastolic);
    fill(vitalsSleepInput, existing.sleepHours);
    fill(vitalsWaterInput, existing.waterMl);
    vitalsHint.textContent = `${date} 已有紀錄，儲存將覆蓋原本的數值。`;
  } else {
    const carried = getCarryForwardWeight(date);
    fill(vitalsWeightInput, carried ? carried.value : null);
    [vitalsSysInput, vitalsDiaInput, vitalsSleepInput, vitalsWaterInput].forEach((el) => fill(el, null));
    vitalsHint.textContent = carried
      ? `體重沿用 ${carried.fromDate} 的紀錄（可修改）；血壓、睡眠、飲水請重新輸入。`
      : '尚無體重紀錄，請直接輸入。';
  }

  updateVitalsBmiPreview();
  updateVitalsFlags();
}

function resetVitalsForm() {
  vitalsEditingInput.value = '';
  vitalsForm.reset();
  vitalsDateInput.value = todayStr();
  prefillVitalsForDate();
  vitalsFormTitle.textContent = '新增／更新每日健康紀錄';
  vitalsSubmitBtn.textContent = '儲存';
  vitalsCancelBtn.classList.add('hidden');
  vitalsErrorDate.textContent = '';
  vitalsErrorValues.textContent = '';
}

function enterVitalsEditMode(date) {
  vitalsEditingInput.value = date;
  vitalsDateInput.value = date;
  prefillVitalsForDate(); // 該日有紀錄，會精確帶入原值
  vitalsFormTitle.textContent = '編輯每日健康紀錄';
  vitalsSubmitBtn.textContent = '更新';
  vitalsCancelBtn.classList.remove('hidden');
  vitalsErrorDate.textContent = '';
  vitalsErrorValues.textContent = '';
  $('vitals-form-section').scrollIntoView({ behavior: 'smooth', block: 'start' });
}

function validateVitalsForm() {
  let valid = true;
  vitalsErrorDate.textContent = '';
  vitalsErrorValues.textContent = '';

  if (!vitalsDateInput.value) {
    vitalsErrorDate.textContent = '請選擇日期';
    valid = false;
  }

  const fields = [
    { el: vitalsWeightInput, name: '體重' },
    { el: vitalsSysInput, name: '收縮壓' },
    { el: vitalsDiaInput, name: '舒張壓' },
    { el: vitalsSleepInput, name: '睡眠時間', max: 24 },
    { el: vitalsWaterInput, name: '飲水量' },
  ];
  let filled = 0;
  fields.forEach((f) => {
    if (f.el.value === '') return;
    const num = parseFloat(f.el.value);
    if (!isFinite(num) || num <= 0) {
      vitalsErrorValues.textContent = `${f.name}請輸入大於 0 的數值`;
      valid = false;
    } else if (f.max && num > f.max) {
      vitalsErrorValues.textContent = `${f.name}不可超過 ${f.max}`;
      valid = false;
    } else {
      filled += 1;
    }
  });
  if (valid && filled === 0) {
    vitalsErrorValues.textContent = '請至少輸入體重、血壓、睡眠、飲水其中一項';
    valid = false;
  }

  return valid;
}

function handleVitalsSubmit(e) {
  e.preventDefault();
  if (!validateVitalsForm()) return;

  const vitals = loadVitals();
  const date = vitalsDateInput.value;
  const editingDate = vitalsEditingInput.value;
  const toNum = (el) => (el.value === '' ? null : parseFloat(el.value));

  // 編輯時把日期改掉＝整筆搬家，先刪舊 key 免得留下孤兒資料
  if (editingDate && editingDate !== date) delete vitals[editingDate];

  vitals[date] = {
    weight: toNum(vitalsWeightInput),
    systolic: toNum(vitalsSysInput),
    diastolic: toNum(vitalsDiaInput),
    sleepHours: toNum(vitalsSleepInput),
    waterMl: toNum(vitalsWaterInput),
    updatedAt: new Date().toISOString(),
  };

  saveVitals(vitals);
  resetVitalsForm();
  renderAll();
}

function flagSpan(value, abnormal) {
  return `<span class="${abnormal ? 'flag-abnormal' : ''}">${value}</span>`;
}

function renderVitalsList() {
  const vitals = loadVitals();
  const heightCm = loadProfile().heightCm;
  const dates = Object.keys(vitals).sort((a, b) => (a < b ? 1 : -1));

  if (dates.length === 0) {
    vitalsListEl.innerHTML = '<p class="empty-state">尚無健康紀錄，量完體重／血壓後記得登入。</p>';
    return;
  }

  vitalsListEl.innerHTML = dates
    .map((date) => {
      const v = vitals[date];
      const bmi = computeBmi(v.weight, heightCm);
      const items = [];
      if (v.weight !== null) items.push(`體重 ${v.weight} kg`);
      if (bmi !== null) items.push(`BMI ${flagSpan(bmi, isBmiAbnormal(bmi))}`);
      if (v.systolic !== null || v.diastolic !== null) {
        items.push(
          `血壓 ${flagSpan(v.systolic === null ? '—' : v.systolic, isSystolicAbnormal(v.systolic))} / ${flagSpan(
            v.diastolic === null ? '—' : v.diastolic,
            isDiastolicAbnormal(v.diastolic)
          )} mmHg`
        );
      }
      if (v.sleepHours !== null) items.push(`睡眠 ${flagSpan(v.sleepHours, isSleepAbnormal(v.sleepHours))} 小時`);
      if (v.waterMl !== null) items.push(`飲水 ${flagSpan(v.waterMl, isWaterAbnormal(v.waterMl))} ml`);

      return `
        <div class="record-row" data-date="${date}">
          <div class="record-info">
            <span class="type-label">${date}</span>
            ${items.map((t) => `<span class="vital-item">${t}</span>`).join('')}
          </div>
          <div class="record-actions">
            <button type="button" class="vitals-edit-btn" data-date="${date}">編輯</button>
            <button type="button" class="vitals-delete-btn delete-btn" data-date="${date}">刪除</button>
          </div>
        </div>`;
    })
    .join('');
}

function handleVitalsListClick(e) {
  const editBtn = e.target.closest('.vitals-edit-btn');
  const deleteBtn = e.target.closest('.vitals-delete-btn');

  if (editBtn) {
    enterVitalsEditMode(editBtn.dataset.date);
    return;
  }

  if (deleteBtn) {
    const date = deleteBtn.dataset.date;
    if (!window.confirm(`確定要刪除 ${date} 的健康紀錄嗎？`)) return;
    const vitals = loadVitals();
    delete vitals[date];
    saveVitals(vitals);
    if (vitalsEditingInput.value === date) resetVitalsForm();
    renderAll();
  }
}

// ── 月度資料彙整 ───────────────────────────────────────────────
// 把某月的每日健康資料整成陣列（依日期排序），BMI 在此即時算出。
function collectMonthMetrics(month) {
  const vitals = loadVitals();
  const heightCm = loadProfile().heightCm;
  return Object.keys(vitals)
    .filter((d) => d.startsWith(month))
    .sort()
    .map((d) => {
      const v = vitals[d];
      return {
        date: d,
        weight: v.weight,
        systolic: v.systolic,
        diastolic: v.diastolic,
        sleepHours: v.sleepHours,
        waterMl: v.waterMl,
        bmi: computeBmi(v.weight, heightCm),
      };
    });
}

// 列出「與所選月份有交集」的所有週（週一錨點），沒運動的週也要出現（達成率 0%）。
// monthRecords 已先過濾成該月，所以跨月的週自然只會算到月內天數。
function computeWeeklyGoalBreakdown(month, monthRecords) {
  const { start, end } = monthBounds(month);
  const weeks = [];
  let cursor = getWeekRange(start).start; // 含 1 號的那一週的週一
  while (cursor <= end) {
    const wr = getWeekRange(cursor);
    const calories = monthRecords.filter((r) => r.date >= wr.start && r.date <= wr.end).reduce((s, r) => s + r.calories, 0);
    weeks.push({ start: wr.start, end: wr.end, calories });
    const [wy, wm, wd] = cursor.split('-').map(Number);
    cursor = formatDate(new Date(wy, wm - 1, wd + 7));
  }
  return weeks;
}

// ── 本週目標（放在運動月度總結最上方）──────────────────────────────
function renderWeeklyGoal() {
  const today = todayStr();
  const { start, end } = getWeekRange(today);
  const total = computeWeeklyTotal(loadRecords(), start, end);
  const barPct = Math.min((total / WEEKLY_GOAL_KCAL) * 100, 100);
  const pct = Math.round((total / WEEKLY_GOAL_KCAL) * 100);
  const metGoal = total >= WEEKLY_GOAL_KCAL;

  weeklyGoalContent.innerHTML = `
    <h3 class="subsection-title">本週目標</h3>
    <div class="week-range">${start} ～ ${end}</div>
    <div class="goal-progress-track ${metGoal ? 'goal-met' : ''}">
      <div class="goal-progress-fill" style="width:${barPct}%"></div>
    </div>
    <div class="goal-progress-label">
      <span>${round1(total)} / ${WEEKLY_GOAL_KCAL} 大卡</span>
      <span>${pct}%</span>
    </div>`;
}

// ── 圖表：每週熱量目標達成率直條圖 ────────────────────────────────
function renderWeeklyGoalBarChart(month, monthRecords) {
  const weeks = computeWeeklyGoalBreakdown(month, monthRecords);
  if (weeks.length === 0) return '';

  const rows = weeks
    .map((w) => {
      const pct = (w.calories / WEEKLY_GOAL_KCAL) * 100;
      const width = Math.min(Math.max(pct, w.calories > 0 ? 2 : 0), 100); // 條長封頂 100%
      const met = w.calories >= WEEKLY_GOAL_KCAL;
      return `
        <div class="bar-row">
          <span class="bar-label">${w.start.slice(5)}~${w.end.slice(5)}</span>
          <div class="bar-track"><div class="bar-fill ${met ? 'goal-met' : ''}" style="width:${width.toFixed(1)}%"></div></div>
          <span class="bar-value">${Math.round(pct)}%<br><span class="bar-subvalue">${formatKcal(w.calories)}</span></span>
        </div>`;
    })
    .join('');

  return `
    <h3 class="subsection-title">每週熱量目標達成率（目標 ${WEEKLY_GOAL_KCAL} 大卡／週）</h3>
    <p class="chart-note">註：橫跨兩個月的週次僅計入所選月份內的天數；長條最長為 100%，達標的週以綠色顯示，右側百分比可超過 100%。</p>
    <div class="bar-chart weekly">${rows}</div>`;
}

// ── 圖表：健康指標多系列折線圖 ─────────────────────────────────────
// 回傳完整、可獨立存在的 SVG 字串（含 xmlns、白底、內嵌 presentation attributes 與圖例），
// 這樣同一份 markup 既能直接塞進頁面，也能序列化 → 轉 PNG → 塞進 Excel。
// 沒資料時回傳空字串。
function buildVitalsTrendSvg(month) {
  const points = collectMonthMetrics(month);
  if (points.length === 0) return '';

  const n = points.length;
  const xFor = (i) => (n === 1 ? TREND_W / 2 : TREND_PAD_X + (i / (n - 1)) * (TREND_W - TREND_PAD_X * 2));

  // 各指標量級差太多（體重~70、血壓 80~130、BMI~24、飲水~2000），共用一條軸會把小的壓成直線，
  // 因此每個系列各自依自身 min/max 正規化，實際數值以圖例的區間與圓點 tooltip 呈現。
  const ranges = {};
  TREND_SERIES.forEach((s) => {
    const vals = points.map((p) => p[s.key]).filter(isNum);
    ranges[s.key] = vals.length ? { min: Math.min(...vals), max: Math.max(...vals), count: vals.length } : null;
  });

  const yFor = (s, v) => {
    const r = ranges[s.key];
    if (!r || r.max === r.min) return TREND_PLOT_T + TREND_PLOT_H / 2;
    return TREND_PLOT_T + TREND_PLOT_H - ((v - r.min) / (r.max - r.min)) * TREND_PLOT_H;
  };

  const grid = [0, 0.25, 0.5, 0.75, 1]
    .map((f) => {
      const y = (TREND_PLOT_T + TREND_PLOT_H - f * TREND_PLOT_H).toFixed(1);
      return `<line x1="${TREND_PAD_X}" y1="${y}" x2="${TREND_W - TREND_PAD_X}" y2="${y}" stroke="#e0e4e8" stroke-width="1"/>`;
    })
    .join('');

  const seriesMarkup = TREND_SERIES.map((s) => {
    if (!ranges[s.key]) return ''; // 該指標本月完全沒資料 → 不畫線
    const coords = points
      .map((p, i) => ({ v: p[s.key], date: p.date, x: xFor(i) }))
      .filter((c) => isNum(c.v))
      .map((c) => ({ ...c, y: yFor(s, c.v) }));
    const line =
      coords.length > 1
        ? `<polyline points="${coords.map((c) => `${c.x.toFixed(1)},${c.y.toFixed(1)}`).join(' ')}" fill="none" stroke="${s.color}" stroke-width="2" stroke-linejoin="round" stroke-linecap="round"/>`
        : '';
    const dots = coords
      .map(
        (c) =>
          `<circle cx="${c.x.toFixed(1)}" cy="${c.y.toFixed(1)}" r="3" fill="${s.color}" stroke="#ffffff" stroke-width="1"><title>${c.date} ${s.label} ${c.v}${s.unit ? ` ${s.unit}` : ''}</title></circle>`
      )
      .join('');
    return line + dots;
  }).join('');

  const labelIdx = n === 1 ? [0] : n === 2 ? [0, 1] : [0, Math.floor((n - 1) / 2), n - 1];
  const xLabels = labelIdx
    .map((i, k) => {
      const anchor = labelIdx.length === 1 ? 'middle' : k === 0 ? 'start' : k === labelIdx.length - 1 ? 'end' : 'middle';
      return `<text x="${xFor(i).toFixed(1)}" y="${TREND_XLABEL_Y}" text-anchor="${anchor}" font-family="${TREND_FONT}" font-size="11" fill="#6b7684">${points[i].date.slice(5)}</text>`;
    })
    .join('');

  const legend = TREND_SERIES.map((s, i) => {
    const r = ranges[s.key];
    const x = TREND_PAD_X + (i % 2) * ((TREND_W - TREND_PAD_X * 2) / 2);
    const y = TREND_LEGEND_T + Math.floor(i / 2) * 26;
    const unit = s.unit ? ` ${s.unit}` : '';
    const text = r ? `${s.label} ${r.min}–${r.max}${unit}（${r.count} 天）` : `${s.label}（本月無資料）`;
    return `<g opacity="${r ? '1' : '0.4'}"><rect x="${x}" y="${y - 9}" width="11" height="11" rx="2" fill="${s.color}"/><text x="${x + 17}" y="${y}" font-family="${TREND_FONT}" font-size="12" fill="#1f2933">${text}</text></g>`;
  }).join('');

  return (
    `<svg class="trend-chart-svg" xmlns="http://www.w3.org/2000/svg" width="${TREND_W}" height="${TREND_H}" viewBox="0 0 ${TREND_W} ${TREND_H}" preserveAspectRatio="xMidYMid meet" role="img" aria-label="${month} 健康指標趨勢圖">` +
    `<rect x="0" y="0" width="${TREND_W}" height="${TREND_H}" fill="#ffffff"/>` +
    `<text x="${TREND_PAD_X}" y="13" font-family="${TREND_FONT}" font-size="12" fill="#6b7684">${month} 健康指標趨勢（各系列依自身範圍縮放）</text>` +
    grid +
    seriesMarkup +
    xLabels +
    legend +
    `</svg>`
  );
}

// ── 圖表：運動類別熱量佔比圓餅圖（顏色與月曆色條一致）──────────────────
function renderTypePieChart(monthRecords) {
  const totals = computeMonthTotalsByType(monthRecords);
  const data = Object.keys(totals)
    .map((key) => ({ key, def: typeDef(key), calories: totals[key].calories }))
    .filter((d) => d.calories > 0);

  const total = data.reduce((s, d) => s + d.calories, 0);
  if (total <= 0) return '<p class="empty-state">本月尚無熱量資料。</p>';

  const cx = 100;
  const cy = 100;
  const r = 70;
  const strokeWidth = 30;
  const circumference = 2 * Math.PI * r;
  let acc = 0;
  const segments = data
    .map((d) => {
      const dash = (d.calories / total) * circumference;
      const seg = `<circle cx="${cx}" cy="${cy}" r="${r}" stroke="${d.def.color}" stroke-width="${strokeWidth}" fill="none" stroke-dasharray="${dash.toFixed(2)} ${(circumference - dash).toFixed(2)}" stroke-dashoffset="${(-acc).toFixed(2)}"><title>${d.def.label}: ${formatKcal(d.calories)}</title></circle>`;
      acc += dash;
      return seg;
    })
    .join('');

  const legend = data
    .map((d) => {
      const pct = Math.round((d.calories / total) * 1000) / 10;
      return `
        <div class="pie-legend-row">
          <span class="pie-swatch" style="background:${d.def.color}"></span>
          <span class="pie-legend-label">${d.def.label}</span>
          <span class="pie-legend-value">${formatKcal(d.calories)}（${pct}%）</span>
        </div>`;
    })
    .join('');

  return `
    <svg class="pie-chart-svg" viewBox="0 0 200 200" role="img" aria-label="運動類別熱量佔比圓餅圖">
      <circle cx="${cx}" cy="${cy}" r="${r}" fill="none" stroke="var(--color-border)" stroke-width="${strokeWidth}"/>
      <g transform="rotate(-90 ${cx} ${cy})">${segments}</g>
    </svg>
    <div class="pie-legend">${legend}</div>`;
}

// ── 運動月度總結 ─────────────────────────────────────────────
function renderSummary() {
  const month = selectedMonth;
  const records = loadRecords().filter((r) => r.date.startsWith(month));

  if (records.length === 0) {
    summaryContent.innerHTML = '<p class="empty-state">這個月還沒有運動紀錄。</p>';
    return;
  }

  summaryContent.innerHTML = `
    <h3 class="subsection-title">運動類別熱量佔比</h3>
    ${renderTypePieChart(records)}
    ${renderWeeklyGoalBarChart(month, records)}`;
}

// ── 健康月度總結 ─────────────────────────────────────────────
function formatMetric(v, decimals) {
  if (!isNum(v)) return '—';
  const f = 10 ** decimals;
  return String(Math.round(v * f) / f);
}

function renderHealthSummary() {
  const month = selectedMonth;
  const metrics = collectMonthMetrics(month);
  const svg = buildVitalsTrendSvg(month);

  if (metrics.length === 0) {
    healthSummaryContent.innerHTML = '<p class="empty-state">這個月沒有健康紀錄。</p>';
    return;
  }

  const rows = HEALTH_METRICS.map((def) => {
    const vals = metrics.map((m) => m[def.key]).filter(isNum);
    if (!vals.length) {
      return `<tr class="is-zero"><td>${def.label}</td><td class="num">—</td><td class="num">${def.standard}</td><td class="num">0 天</td></tr>`;
    }
    const avgRaw = vals.reduce((s, v) => s + v, 0) / vals.length;
    const avg = Number(formatMetric(avgRaw, def.decimals));
    const avgAbnormal = def.isAbnormal ? def.isAbnormal(avg) : false;
    const okDays = def.isAbnormal ? vals.filter((v) => !def.isAbnormal(v)).length : null;
    const okText = okDays === null ? `${vals.length} 天` : `${okDays} / ${vals.length} 天`;
    const okClass = okDays !== null && okDays < vals.length ? 'flag-abnormal' : '';
    return `<tr>
      <td>${def.label}</td>
      <td class="num">${flagSpan(avg, avgAbnormal)}${def.unit ? ` ${def.unit}` : ''}</td>
      <td class="num">${def.standard}</td>
      <td class="num"><span class="${okClass}">${okText}</span></td>
    </tr>`;
  }).join('');

  healthSummaryContent.innerHTML = `
    <h3 class="subsection-title">當月平均與達標天數</h3>
    <table class="summary-table">
      <thead><tr><th>指標</th><th class="num">平均</th><th class="num">標準</th><th class="num">達標／紀錄</th></tr></thead>
      <tbody>${rows}</tbody>
    </table>
    <p class="chart-note">紅字表示平均值超出標準，或當月有超出標準的日子。BMI 以個人設定的身高計算。</p>
    <h3 class="subsection-title">健康指標趨勢（體重／血壓／BMI／睡眠／飲水）</h3>
    <p class="chart-note">註：各項指標量級差異大，因此各自依當月自身的最小～最大值縮放；實際數值請看圖例區間與資料點提示。缺值的日期該系列不畫點。</p>
    ${svg}`;
}

// ── Strava 同步 ───────────────────────────────────────────────
// 純前端、沒有後端：用使用者自己在 Strava 建立的 API 應用（Client ID / Secret），
// 金鑰與 token 只存在本機 localStorage，不寫進 repo、也不放進備份檔。
function loadStravaAuth() {
  const a = readJsonKey(STRAVA_AUTH_STORAGE_KEY);
  return a && typeof a === 'object' ? a : {};
}

function saveStravaAuth(auth) {
  localStorage.setItem(STRAVA_AUTH_STORAGE_KEY, JSON.stringify(auth));
}

function loadStravaSync() {
  const s = readJsonKey(STRAVA_SYNC_STORAGE_KEY) || {};
  return {
    lastSyncAt: isNum(s.lastSyncAt) ? s.lastSyncAt : null, // epoch 秒
    lastResult: typeof s.lastResult === 'string' ? s.lastResult : '',
    ignoredIds: Array.isArray(s.ignoredIds) ? s.ignoredIds.map(String) : [],
  };
}

function saveStravaSync(sync) {
  localStorage.setItem(STRAVA_SYNC_STORAGE_KEY, JSON.stringify(sync));
}

function isStravaConnected(auth) {
  const a = auth || loadStravaAuth();
  return Boolean(a.refreshToken && a.clientId && a.clientSecret);
}

function stravaRedirectUri() {
  return `${location.origin}${location.pathname}`;
}

let stravaSyncing = false;
let stravaMessage = '';

function renderStravaCard() {
  const auth = loadStravaAuth();
  const sync = loadStravaSync();
  const connected = isStravaConnected(auth);

  stravaSetupEl.classList.toggle('hidden', connected);
  stravaConnectBtn.classList.toggle('hidden', connected);
  stravaSyncBtn.classList.toggle('hidden', !connected);
  stravaDisconnectBtn.classList.toggle('hidden', !connected);
  stravaSyncBtn.disabled = stravaSyncing;
  stravaSyncBtn.textContent = stravaSyncing ? '同步中…' : '立即同步';

  if (!connected && document.activeElement !== stravaClientIdInput) stravaClientIdInput.value = auth.clientId || '';

  const lines = [];
  if (connected) {
    lines.push(`已連結 Strava${auth.athleteName ? `（${auth.athleteName}）` : ''}。`);
    lines.push(
      sync.lastSyncAt
        ? `上次同步：${new Date(sync.lastSyncAt * 1000).toLocaleString('zh-Hant-TW')}${sync.lastResult ? `，${sync.lastResult}` : ''}`
        : '尚未同步過。'
    );
    lines.push('開啟 App 時若距上次同步超過 1 小時會自動同步；同步進來的紀錄可在月曆中編輯或刪除。');
  } else {
    lines.push('尚未連結 Strava。');
  }
  if (stravaMessage) lines.push(stravaMessage);
  stravaStatusEl.textContent = lines.join(' ');
}

function startStravaConnect() {
  const clientId = stravaClientIdInput.value.trim();
  const clientSecret = stravaClientSecretInput.value.trim();
  if (!/^\d+$/.test(clientId) || !clientSecret) {
    window.alert('請輸入 Strava 的 Client ID（數字）與 Client Secret。');
    return;
  }
  const state = Math.random().toString(36).slice(2, 12);
  saveStravaAuth({ clientId, clientSecret, pendingState: state });
  const params = new URLSearchParams({
    client_id: clientId,
    redirect_uri: stravaRedirectUri(),
    response_type: 'code',
    approval_prompt: 'auto',
    scope: 'read,activity:read_all',
    state,
  });
  location.href = `${STRAVA_AUTHORIZE_URL}?${params.toString()}`;
}

// 用 form-urlencoded 送，屬於 CORS「簡單請求」，不會觸發 preflight
async function stravaTokenRequest(fields) {
  const res = await fetch(STRAVA_TOKEN_URL, { method: 'POST', body: new URLSearchParams(fields) });
  const data = await res.json().catch(() => ({}));
  if (!res.ok) {
    const err = new Error(data.message || `HTTP ${res.status}`);
    err.status = res.status;
    throw err;
  }
  return data;
}

function applyTokenResponse(auth, data) {
  auth.accessToken = data.access_token;
  auth.refreshToken = data.refresh_token || auth.refreshToken;
  auth.expiresAt = data.expires_at;
  if (data.athlete) {
    const name = [data.athlete.firstname, data.athlete.lastname].filter(Boolean).join(' ');
    if (name) auth.athleteName = name;
  }
  delete auth.pendingState;
  saveStravaAuth(auth);
}

// Strava 授權完會帶著 ?code=...&state=...&scope=... 回到本頁
async function handleStravaCallback() {
  const params = new URLSearchParams(location.search);
  const code = params.get('code');
  const error = params.get('error');
  if (!code && !error) return false;

  history.replaceState(null, '', location.pathname + location.hash); // 立刻清掉網址上的 code
  setActiveTab('workout');

  const auth = loadStravaAuth();
  if (error) {
    stravaMessage = '你取消了 Strava 授權。';
    return false;
  }
  if (!auth.pendingState || params.get('state') !== auth.pendingState) {
    stravaMessage = '授權狀態不符，請重新按「連結 Strava」。';
    return false;
  }
  if (!(params.get('scope') || '').includes('activity:read')) {
    stravaMessage = '授權時沒有勾選「查看活動資料」，無法同步，請重新連結並勾選。';
    return false;
  }
  try {
    const data = await stravaTokenRequest({
      client_id: auth.clientId,
      client_secret: auth.clientSecret,
      code,
      grant_type: 'authorization_code',
    });
    applyTokenResponse(auth, data);
    stravaMessage = '連結成功！';
    return true;
  } catch (err) {
    stravaMessage = `連結失敗：${err.message}（請確認 Client Secret 正確）`;
    return false;
  }
}

async function getStravaAccessToken() {
  const auth = loadStravaAuth();
  if (!isStravaConnected(auth)) throw new Error('尚未連結 Strava');
  const now = Math.floor(Date.now() / 1000);
  if (auth.accessToken && isNum(auth.expiresAt) && auth.expiresAt - 120 > now) return auth.accessToken;
  const data = await stravaTokenRequest({
    client_id: auth.clientId,
    client_secret: auth.clientSecret,
    grant_type: 'refresh_token',
    refresh_token: auth.refreshToken,
  });
  applyTokenResponse(auth, data);
  return auth.accessToken;
}

async function stravaGet(path) {
  const token = await getStravaAccessToken();
  const res = await fetch(`${STRAVA_API_BASE}${path}`, { headers: { Authorization: `Bearer ${token}` } });
  if (!res.ok) {
    const err = new Error(res.status === 429 ? 'Strava 請求次數超過限制，請 15 分鐘後再試' : `HTTP ${res.status}`);
    err.status = res.status;
    throw err;
  }
  return res.json();
}

// Strava 活動 → App 運動類型。對應規則經使用者確認，同步後仍可在 App 內手動改類型。
function mapStravaActivity(a) {
  const sport = a.sport_type || a.type || '';
  const km = Math.round((a.distance || 0) / 10) / 100; // 公尺 → KM，小數兩位
  const minutes = Math.round((a.moving_time || 0) / 60);
  const isRide = STRAVA_RIDE_TYPES.includes(sport) || a.type === 'Ride';

  if (sport === 'VirtualRide' || (isRide && a.trainer)) return { type: 'spinBike', amount: km || null };
  if (isRide) return { type: 'roadBike', amount: km || null };
  if (STRAVA_RUN_TYPES.includes(sport) || a.type === 'Run') return { type: 'jogging', amount: km || null };
  if (sport === 'WeightTraining') return { type: 'kettlebell', amount: null };
  return { type: 'other', amount: minutes || null };
}

// 騎乘的機械功（kJ）約等於人體消耗的大卡數，是常用的換算法；其他運動沒有可靠的替代值就回 0 讓使用者補。
function fallbackCalories(a) {
  return isNum(a.kilojoules) && a.kilojoules > 0 ? Math.round(a.kilojoules) : 0;
}

async function syncStrava() {
  if (stravaSyncing || !isStravaConnected()) return;
  stravaSyncing = true;
  stravaMessage = '';
  renderStravaCard();

  try {
    const sync = loadStravaSync();
    // 首次同步：從上個月 1 號（本地時間）開始抓
    const [py, pm] = prevMonthStr(currentMonthStr()).split('-').map(Number);
    const firstAfter = Math.floor(new Date(py, pm - 1, 1).getTime() / 1000);
    const after = sync.lastSyncAt ? sync.lastSyncAt - STRAVA_RESYNC_OVERLAP_SEC : firstAfter;
    const startedAt = Math.floor(Date.now() / 1000);

    const activities = [];
    for (let page = 1; page <= 10; page += 1) {
      const batch = await stravaGet(`/athlete/activities?after=${after}&per_page=100&page=${page}`);
      if (!Array.isArray(batch)) break;
      activities.push(...batch);
      if (batch.length < 100) break;
    }

    const records = loadRecords();
    const existing = new Set(records.filter((r) => r.stravaId).map((r) => String(r.stravaId)));
    const ignored = new Set(sync.ignoredIds);
    const fresh = activities.filter((a) => !existing.has(String(a.id)) && !ignored.has(String(a.id)));

    let detailBudget = STRAVA_MAX_DETAIL_FETCH;
    let missingCalories = 0;
    const now = new Date().toISOString();
    for (const a of fresh) {
      let calories = null;
      if (detailBudget > 0) {
        detailBudget -= 1;
        try {
          const detail = await stravaGet(`/activities/${a.id}`);
          if (isNum(detail.calories) && detail.calories > 0) calories = Math.round(detail.calories);
        } catch (err) {
          if (err.status === 429) detailBudget = 0; // 撞到限制就不再逐筆查，改用估算
        }
      }
      if (calories === null) calories = fallbackCalories(a);
      if (!calories) missingCalories += 1;

      const mapped = mapStravaActivity(a);
      records.push({
        id: generateId(),
        date: String(a.start_date_local || a.start_date || '').slice(0, 10),
        type: mapped.type,
        amount: mapped.amount,
        calories,
        source: 'strava',
        stravaId: String(a.id),
        title: typeof a.name === 'string' ? a.name.slice(0, 80) : '',
        createdAt: now,
        updatedAt: now,
      });
    }

    saveRecords(records.filter((r) => /^\d{4}-\d{2}-\d{2}$/.test(r.date)));
    sync.lastSyncAt = startedAt;
    sync.lastResult = fresh.length ? `新增 ${fresh.length} 筆` : '沒有新活動';
    saveStravaSync(sync);
    stravaMessage = missingCalories ? `其中 ${missingCalories} 筆 Strava 沒有提供熱量，請在月曆中點選補上。` : '';
  } catch (err) {
    if (err.status === 400 || err.status === 401) {
      // refresh token 失效（例如使用者在 Strava 撤銷授權）→ 清掉 token，請使用者重新連結
      const auth = loadStravaAuth();
      saveStravaAuth({ clientId: auth.clientId, clientSecret: auth.clientSecret });
      stravaMessage = 'Strava 授權已失效，請重新連結。';
    } else {
      stravaMessage = `同步失敗：${err.message}`;
    }
  } finally {
    stravaSyncing = false;
    renderAll();
  }
}

function disconnectStrava() {
  if (!window.confirm('要中斷與 Strava 的連結嗎？已同步進來的紀錄會保留。')) return;
  const auth = loadStravaAuth();
  saveStravaAuth({ clientId: auth.clientId });
  stravaMessage = '';
  renderStravaCard();
}

function maybeAutoSyncStrava() {
  if (!isStravaConnected()) return;
  const sync = loadStravaSync();
  const now = Math.floor(Date.now() / 1000);
  if (!sync.lastSyncAt || now - sync.lastSyncAt > STRAVA_AUTO_SYNC_INTERVAL_SEC) syncStrava();
}

// ── 跨月匯出提醒橫幅 ───────────────────────────────────────────
// 靜態 PWA 沒有後端也沒有背景排程，App 沒開就不可能主動提醒。
// 折衷做法：跨月後「下一次打開 App」時跳提醒橫幅。
// 注意：本函式只在 init() 呼叫一次，不放進 renderAll()——
// 因為它會把 lastSeenMonth 寫成當月，放進 renderAll 會導致第二次重繪就把橫幅關掉。
function checkMonthRollover() {
  const profile = loadProfile();
  const currentMonth = currentMonthStr();
  const lastSeen = profile.monthBanner.lastSeenMonth;
  const bannerMonth = prevMonthStr(currentMonth);

  const hasData =
    loadRecords().some((r) => monthOf(r.date) === bannerMonth) ||
    Object.keys(loadVitals()).some((d) => monthOf(d) === bannerMonth);

  const shouldShow =
    lastSeen !== null && lastSeen !== currentMonth && hasData && !profile.monthBanner.dismissedMonths.includes(bannerMonth);

  if (shouldShow) {
    rolloverBannerText.textContent = `已進入新的月份，要產出上個月（${bannerMonth}）的健康 Excel 報表，並分享／寄到 ${RECIPIENT_EMAIL_HINT} 嗎？`;
    rolloverBanner.classList.remove('hidden');
    rolloverBanner.dataset.month = bannerMonth;
  } else {
    rolloverBanner.classList.add('hidden');
  }

  if (lastSeen !== currentMonth) {
    profile.monthBanner.lastSeenMonth = currentMonth;
    saveProfile(profile);
  }
}

function dismissRolloverBanner(persist) {
  const bannerMonth = rolloverBanner.dataset.month;
  if (persist && bannerMonth) {
    const profile = loadProfile();
    if (!profile.monthBanner.dismissedMonths.includes(bannerMonth)) {
      profile.monthBanner.dismissedMonths.push(bannerMonth);
      saveProfile(profile);
    }
  }
  rolloverBanner.classList.add('hidden');
}

// ── SVG 轉 PNG（給 Excel 用）─────────────────────────────────────
function svgToDataUrl(svgMarkup) {
  // btoa 只吃 Latin-1，直接丟含中文的 SVG 會炸 InvalidCharacterError，先轉 UTF-8 bytes。
  const bytes = new TextEncoder().encode(svgMarkup);
  let binary = '';
  bytes.forEach((b) => {
    binary += String.fromCharCode(b);
  });
  return `data:image/svg+xml;base64,${btoa(binary)}`;
}

function rasterizeSvgMarkup(svgMarkup, width, height, scale) {
  return new Promise((resolve, reject) => {
    const s = scale || 2;
    let settled = false;
    const finish = (fn, arg) => {
      if (settled) return;
      settled = true;
      clearTimeout(timer);
      fn(arg);
    };
    const timer = setTimeout(() => finish(reject, new Error('SVG 轉圖逾時')), 8000);

    const img = new Image();
    img.onload = () => {
      try {
        const canvas = document.createElement('canvas');
        canvas.width = width * s;
        canvas.height = height * s;
        const ctx = canvas.getContext('2d');
        ctx.fillStyle = '#ffffff';
        ctx.fillRect(0, 0, canvas.width, canvas.height);
        ctx.drawImage(img, 0, 0, canvas.width, canvas.height);
        finish(resolve, canvas.toDataURL('image/png'));
      } catch (err) {
        finish(reject, err);
      }
    };
    img.onerror = () => finish(reject, new Error('SVG 載入失敗'));
    img.src = svgToDataUrl(svgMarkup); // data: URL 屬同源，不會汙染 canvas
  });
}

// ── Excel 報表產生 ────────────────────────────────────────────
async function buildWorkbookForMonth(month) {
  const wb = new ExcelJS.Workbook();
  wb.creator = '運動紀錄';
  wb.created = new Date();

  const profile = loadProfile();
  const metrics = collectMonthMetrics(month);
  const records = loadRecords()
    .filter((r) => r.date.startsWith(month))
    .sort((a, b) => (a.date < b.date ? -1 : 1));
  const red = { color: { argb: XLSX_RED_ARGB }, bold: true };

  // ── Sheet 1：每日健康紀錄（含紅字標示 + 內嵌折線圖圖片）──
  const wsV = wb.addWorksheet('每日健康紀錄');
  wsV.columns = [
    { header: '日期', key: 'date', width: 12 },
    { header: '體重 (kg)', key: 'weight', width: 11 },
    { header: 'BMI', key: 'bmi', width: 8 },
    { header: '收縮壓 (mmHg)', key: 'systolic', width: 14 },
    { header: '舒張壓 (mmHg)', key: 'diastolic', width: 14 },
    { header: '睡眠 (小時)', key: 'sleepHours', width: 11 },
    { header: '飲水 (ml)', key: 'waterMl', width: 10 },
  ];
  wsV.getRow(1).font = { bold: true };

  metrics.forEach((m) => {
    const rowData = { date: m.date };
    HEALTH_METRICS.forEach((def) => {
      rowData[def.key] = m[def.key] === null ? '' : m[def.key];
    });
    const row = wsV.addRow(rowData);
    HEALTH_METRICS.forEach((def) => {
      if (def.isAbnormal && def.isAbnormal(m[def.key])) row.getCell(def.key).font = red;
    });
  });

  wsV.addRow([]);
  wsV.addRow(['身高 (cm)', profile.heightCm === null ? '未設定' : profile.heightCm]);
  wsV.addRow([
    '標準值',
    '收縮壓 < 120、舒張壓 < 80、18.5 ≦ BMI < 24、睡眠 7～9 小時、飲水 2,000～2,500 ml；紅字表示超出標準',
  ]);

  // 折線圖：把畫面上同一份 SVG markup 轉成 PNG 後嵌入 I2 附近，避開 A~G 的資料區
  const svgMarkup = buildVitalsTrendSvg(month);
  if (svgMarkup) {
    try {
      const png = await rasterizeSvgMarkup(svgMarkup, TREND_W, TREND_H, 2);
      const imageId = wb.addImage({ base64: png, extension: 'png' });
      wsV.addImage(imageId, { tl: { col: 8, row: 1 }, ext: { width: TREND_W, height: TREND_H } });
    } catch (err) {
      // 圖失敗不該讓整份報表失敗，退化成只有資料表
      console.warn('趨勢圖轉檔失敗，Excel 將不含圖片：', err);
      wsV.addRow(['（趨勢圖產生失敗，本檔僅含數據表）']);
    }
  }

  // ── Sheet 2：運動紀錄 ──
  const wsR = wb.addWorksheet('運動紀錄');
  wsR.columns = [
    { header: '日期', key: 'date', width: 12 },
    { header: '運動類型', key: 'type', width: 12 },
    { header: '數量', key: 'amount', width: 10 },
    { header: '單位', key: 'unit', width: 8 },
    { header: '熱量 (大卡)', key: 'calories', width: 14 },
    { header: '來源', key: 'source', width: 10 },
  ];
  wsR.getRow(1).font = { bold: true };
  records.forEach((r) => {
    const def = typeDef(r.type);
    wsR.addRow({
      date: r.date,
      type: def.label,
      amount: r.amount === null ? '' : r.amount,
      unit: def.unit,
      calories: r.calories,
      source: r.source === 'strava' ? 'Strava' : '手動',
    });
  });

  // ── Sheet 3：月度彙總 ──
  const wsS = wb.addWorksheet('月度彙總');
  wsS.addRow(['運動類型', '總數量', '單位', '總熱量 (大卡)']).font = { bold: true };
  const totals = computeMonthTotalsByType(records);
  let grand = 0;
  Object.keys(totals).forEach((key) => {
    const t = totals[key];
    const def = typeDef(key);
    grand += t.calories;
    wsS.addRow([def.label, round1(t.amount), def.unit, round1(t.calories)]);
  });
  wsS.addRow(['總計', '', '', round1(grand)]).font = { bold: true };

  wsS.addRow([]);
  wsS.addRow(['週次', '熱量 (大卡)', `目標 (${WEEKLY_GOAL_KCAL})`, '達成率']).font = { bold: true };
  computeWeeklyGoalBreakdown(month, records).forEach((w) => {
    const pct = Math.round((w.calories / WEEKLY_GOAL_KCAL) * 100);
    const row = wsS.addRow([`${w.start} ~ ${w.end}`, round1(w.calories), WEEKLY_GOAL_KCAL, `${pct}%`]);
    if (w.calories < WEEKLY_GOAL_KCAL) row.getCell(4).font = { color: { argb: XLSX_RED_ARGB } };
  });
  wsS.getColumn(1).width = 26;
  wsS.getColumn(2).width = 14;
  wsS.getColumn(3).width = 14;
  wsS.getColumn(4).width = 10;

  return wb;
}

function fallbackDownload(blob, filename) {
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}

// 沒有後端、沒有第三方寄信服務：只能產檔 + 交給系統分享選單（手機可選 Gmail），
// 或退化成單純下載讓使用者自己夾帶。無法在 App 沒開的情況下自動寄出。
async function exportMonthExcel(month) {
  if (typeof ExcelJS === 'undefined') {
    window.alert('Excel 函式庫尚未載入完成，請稍候再試。');
    return;
  }

  exportExcelBtn.disabled = true;
  const originalText = exportExcelBtn.textContent;
  exportExcelBtn.textContent = '產生中…';

  try {
    const wb = await buildWorkbookForMonth(month);
    const buf = await wb.xlsx.writeBuffer();
    const blob = new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    const filename = `運動健康報表_${month}.xlsx`;

    let file = null;
    try {
      file = new File([blob], filename, { type: blob.type });
    } catch (e) {
      file = null;
    }

    if (file && navigator.canShare && navigator.canShare({ files: [file] })) {
      try {
        await navigator.share({ files: [file], title: filename, text: `${month} 運動與健康月報，請寄給 ${RECIPIENT_EMAIL_HINT}` });
      } catch (e) {
        // 使用者取消分享也會走到這裡；統一退化成下載，不會遺失檔案
        fallbackDownload(blob, filename);
      }
    } else {
      fallbackDownload(blob, filename);
      window.alert(`已下載 ${filename}，請於檔案管理／Gmail 中以附件寄給 ${RECIPIENT_EMAIL_HINT}`);
    }
  } catch (err) {
    console.error(err);
    window.alert('產生 Excel 失敗，請稍後再試。');
  } finally {
    exportExcelBtn.disabled = false;
    exportExcelBtn.textContent = originalText;
  }
}

// ── 備份／還原 ─────────────────────────────────────────────
// 同一個網域下的其他 App 共用瀏覽器儲存區，一旦「刪除網站資料」會全部消失，備份檔是唯一的救命繩。
async function shareOrDownload(blob, filename) {
  let file = null;
  try {
    file = new File([blob], filename, { type: blob.type });
  } catch (e) {
    file = null;
  }
  if (file && navigator.canShare && navigator.canShare({ files: [file] })) {
    try {
      await navigator.share({ files: [file], title: filename });
      return;
    } catch (e) {
      // 使用者取消分享也會走到這裡；統一退化成下載，不會遺失檔案
    }
  }
  fallbackDownload(blob, filename);
}

function renderBackupStatus() {
  const el = $('backup-status');
  const last = localStorage.getItem(LAST_BACKUP_STORAGE_KEY);
  el.textContent = last ? `上次備份：${new Date(last).toLocaleString('zh-Hant-TW')}` : '尚未備份過，建議現在就匯出一份。';
}

async function exportBackup() {
  const data = {};
  BACKUP_KEYS.forEach((key) => {
    const parsed = readJsonKey(key);
    if (parsed !== null) data[key] = parsed; // 已損毀的資料不備份
  });
  const payload = { app: BACKUP_APP_ID, schemaVersion: 1, exportedAt: new Date().toISOString(), data };
  const blob = new Blob([JSON.stringify(payload, null, 2)], { type: 'application/json' });
  await shareOrDownload(blob, `運動紀錄備份_${todayStr()}.json`);
  localStorage.setItem(LAST_BACKUP_STORAGE_KEY, new Date().toISOString());
  renderBackupStatus();
}

function importBackup(file) {
  const reader = new FileReader();
  reader.onload = () => {
    let payload = null;
    try {
      payload = JSON.parse(reader.result);
    } catch (e) {
      payload = null;
    }
    if (!payload || payload.app !== BACKUP_APP_ID || !payload.data || typeof payload.data !== 'object') {
      window.alert('這不是「運動紀錄」的備份檔，無法還原。');
      return;
    }
    const when = payload.exportedAt ? new Date(payload.exportedAt).toLocaleString('zh-Hant-TW') : '未知時間';
    if (!window.confirm(`將以 ${when} 的備份覆蓋目前所有紀錄，確定要還原嗎？`)) return;
    BACKUP_KEYS.forEach((key) => {
      if (key in payload.data) localStorage.setItem(key, JSON.stringify(payload.data[key]));
      else localStorage.removeItem(key);
    });
    window.alert('還原完成');
    location.reload();
  };
  reader.readAsText(file);
}

// ── 整體渲染 ───────────────────────────────────────────────
// 刻意不呼叫 checkMonthRollover()（它有一次性副作用），也不重設任何表單。
function renderAll() {
  renderCalendar();
  renderMonthTotals();
  renderStravaCard();
  renderWeeklyGoal();
  renderSummary();
  renderProfileCard();
  renderVitalsList();
  renderHealthSummary();
}

// ── 事件綁定與初始化 ───────────────────────────────────────
async function init() {
  migrateLegacyWeights();

  populateTypeSelect();
  renderTypeLegend();
  selectedMonth = currentMonthStr();
  monthPickers.forEach((p) => {
    p.value = selectedMonth;
  });
  exportMonthLabel.textContent = selectedMonth;

  resetForm();
  resetVitalsForm();
  setActiveTab(loadActiveTab());

  document.querySelectorAll('.tab-btn').forEach((btn) => {
    btn.addEventListener('click', () => {
      setActiveTab(btn.dataset.tabTarget);
      window.scrollTo({ top: 0 });
    });
  });

  form.addEventListener('submit', handleSubmit);
  cancelBtn.addEventListener('click', () => resetForm());
  typeSelect.addEventListener('change', updateUnitLabel);

  calendarEl.addEventListener('click', handleCalendarClick);
  dayDetailEl.addEventListener('click', handleDayDetailClick);
  $('cal-prev-btn').addEventListener('click', () => setSelectedMonth(shiftMonth(selectedMonth, -1)));
  $('cal-next-btn').addEventListener('click', () => setSelectedMonth(shiftMonth(selectedMonth, 1)));
  monthPickers.forEach((p) => p.addEventListener('change', () => setSelectedMonth(p.value || currentMonthStr())));

  stravaConnectBtn.addEventListener('click', startStravaConnect);
  stravaSyncBtn.addEventListener('click', syncStrava);
  stravaDisconnectBtn.addEventListener('click', disconnectStrava);

  heightSaveBtn.addEventListener('click', handleProfileSave);

  vitalsForm.addEventListener('submit', handleVitalsSubmit);
  vitalsCancelBtn.addEventListener('click', resetVitalsForm);
  vitalsDateInput.addEventListener('change', prefillVitalsForDate);
  vitalsWeightInput.addEventListener('input', updateVitalsBmiPreview);
  [vitalsSysInput, vitalsDiaInput, vitalsSleepInput, vitalsWaterInput].forEach((el) =>
    el.addEventListener('input', updateVitalsFlags)
  );
  vitalsListEl.addEventListener('click', handleVitalsListClick);

  exportExcelBtn.addEventListener('click', () => exportMonthExcel(selectedMonth));

  rolloverExportBtn.addEventListener('click', () => {
    exportMonthExcel(rolloverBanner.dataset.month);
    dismissRolloverBanner(true);
  });
  rolloverLaterBtn.addEventListener('click', () => dismissRolloverBanner(false));
  rolloverNeverBtn.addEventListener('click', () => dismissRolloverBanner(true));

  const backupRestoreInput = $('backup-restore-input');
  $('backup-export-btn').addEventListener('click', exportBackup);
  $('backup-restore-btn').addEventListener('click', () => backupRestoreInput.click());
  backupRestoreInput.addEventListener('change', (e) => {
    const file = e.target.files && e.target.files[0];
    if (file) importBackup(file);
    e.target.value = '';
  });
  renderBackupStatus();

  checkMonthRollover(); // 只呼叫這一次
  renderAll();

  const justConnected = await handleStravaCallback();
  if (justConnected) syncStrava();
  else {
    renderStravaCard();
    maybeAutoSyncStrava();
  }
}

document.addEventListener('DOMContentLoaded', init);

if ('serviceWorker' in navigator) {
  window.addEventListener('load', () => {
    navigator.serviceWorker.register('service-worker.js').catch(() => {});
  });
}
