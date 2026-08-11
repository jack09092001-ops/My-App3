'use strict';

// ── 運動類型設定 ───────────────────────────────────────────────
// 熱量已改為使用者手動輸入（大卡），此表只負責下拉選單標籤與數量單位。
// 舊版的 kcalPerUnit 自動換算係數已整組移除，請勿再加回來。
const EXERCISE_TYPES = {
  abMachine: { label: '健腹機', unit: '個' },
  kettlebell: { label: '壺鈴', unit: '個' },
  spinBike: { label: '飛輪', unit: 'KM' },
  jogging: { label: '慢跑', unit: 'KM' },
  roadBike: { label: '公路車', unit: 'KM' },
};

const STORAGE_KEY = 'workout_records_v1';
const VITALS_STORAGE_KEY = 'daily_vitals_v1';
const PROFILE_STORAGE_KEY = 'user_profile_v1';
const LEGACY_WEIGHT_STORAGE_KEY = 'daily_weights_v1'; // 僅供一次性搬移，之後不再寫入

const WEEKLY_GOAL_KCAL = 2500;

// 健康標準值（達到或超出即以紅字標示）
const BP_SYSTOLIC_LIMIT = 120; // 標準：收縮壓 < 120 mmHg
const BP_DIASTOLIC_LIMIT = 80; // 標準：舒張壓 < 80 mmHg
const BMI_MIN = 18.5; // 正常區間：18.5 ≦ BMI < 24
const BMI_MAX = 24;

const PIE_COLOR_COUNT = 5; // 對應 style.css 的 --chart-color-0..4，與姊妹專案「財務記帳」一致
const RECIPIENT_EMAIL_HINT = 'jack09092001@gmail.com';

// 折線圖尺寸與系列設定。
// 注意：顏色刻意寫死在這裡、以 SVG presentation attribute 輸出，而不是走 CSS class，
// 因為這張圖要序列化成獨立 SVG 再轉 PNG 塞進 Excel，屆時吃不到 style.css 也吃不到 CSS 變數。
const TREND_W = 640;
const TREND_H = 330;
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
];

const XLSX_RED_ARGB = 'FFD64545'; // 與 --color-danger 同色

// ── 運動紀錄資料層 ─────────────────────────────────────────────
function loadRecords() {
  const raw = localStorage.getItem(STORAGE_KEY);
  if (!raw) return [];
  try {
    const parsed = JSON.parse(raw);
    return Array.isArray(parsed) ? parsed : [];
  } catch (e) {
    return [];
  }
}

function saveRecords(records) {
  localStorage.setItem(STORAGE_KEY, JSON.stringify(records));
}

function generateId() {
  return `${Date.now()}-${Math.random().toString(36).slice(2, 8)}`;
}

// ── 每日健康資料（體重／血壓）層 ─────────────────────────────────
function loadVitals() {
  const raw = localStorage.getItem(VITALS_STORAGE_KEY);
  if (!raw) return {};
  try {
    const parsed = JSON.parse(raw);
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
        updatedAt: typeof v.updatedAt === 'string' ? v.updatedAt : null,
      };
    });
    return out;
  } catch (e) {
    return {};
  }
}

function saveVitals(vitals) {
  localStorage.setItem(VITALS_STORAGE_KEY, JSON.stringify(vitals));
}

// 一次性搬移：舊版 daily_weights_v1 是 {date: number}，新版是 {date: {weight,systolic,diastolic}}。
// 只在新 key 完全不存在時執行；舊 key 不刪除，留作保險。
function migrateLegacyWeights() {
  if (localStorage.getItem(VITALS_STORAGE_KEY) !== null) return;
  const raw = localStorage.getItem(LEGACY_WEIGHT_STORAGE_KEY);
  if (!raw) return;
  let legacy;
  try {
    legacy = JSON.parse(raw);
  } catch (e) {
    return;
  }
  if (!legacy || typeof legacy !== 'object' || Array.isArray(legacy)) return;

  const vitals = {};
  Object.keys(legacy).forEach((date) => {
    const w = Number(legacy[date]);
    if (isFinite(w) && w > 0) {
      vitals[date] = { weight: w, systolic: null, diastolic: null, updatedAt: null };
    }
  });
  saveVitals(vitals);
}

function getVitalsForDate(dateStr, vitalsMap) {
  const map = vitalsMap || loadVitals();
  return Object.prototype.hasOwnProperty.call(map, dateStr) ? map[dateStr] : null;
}

// 只有體重沿用：往更早的日期找最近一筆「有體重」的紀錄。血壓一律不沿用。絕不往未來找。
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
  const raw = localStorage.getItem(PROFILE_STORAGE_KEY);
  if (!raw) return base;
  try {
    const parsed = JSON.parse(raw);
    if (!parsed || typeof parsed !== 'object' || Array.isArray(parsed)) return base;
    const mb = parsed.monthBanner && typeof parsed.monthBanner === 'object' ? parsed.monthBanner : {};
    return {
      heightCm:
        typeof parsed.heightCm === 'number' && isFinite(parsed.heightCm) && parsed.heightCm > 0
          ? parsed.heightCm
          : null,
      monthBanner: {
        lastSeenMonth: typeof mb.lastSeenMonth === 'string' ? mb.lastSeenMonth : null,
        dismissedMonths: Array.isArray(mb.dismissedMonths) ? mb.dismissedMonths : [],
      },
    };
  } catch (e) {
    return base;
  }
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

// 判斷一律用「四捨五入後、畫面上真正顯示的那個數字」，
// 否則會出現顯示 24.0 卻是黑字（原值 23.96）這種看起來像 bug 的狀況。
function isSystolicAbnormal(v) {
  return typeof v === 'number' && isFinite(v) && v >= BP_SYSTOLIC_LIMIT;
}

function isDiastolicAbnormal(v) {
  return typeof v === 'number' && isFinite(v) && v >= BP_DIASTOLIC_LIMIT;
}

function isBmiAbnormal(v) {
  return typeof v === 'number' && isFinite(v) && (v < BMI_MIN || v >= BMI_MAX);
}

// ── DOM 參照 ───────────────────────────────────────────────
const rolloverBanner = document.getElementById('rollover-banner');
const rolloverBannerText = document.getElementById('rollover-banner-text');
const rolloverExportBtn = document.getElementById('rollover-export-btn');
const rolloverLaterBtn = document.getElementById('rollover-later-btn');
const rolloverNeverBtn = document.getElementById('rollover-never-btn');

const heightInput = document.getElementById('height-cm');
const heightHint = document.getElementById('height-hint');
const heightSaveBtn = document.getElementById('height-save-btn');

const form = document.getElementById('record-form');
const formTitle = document.getElementById('form-title');
const idInput = document.getElementById('record-id');
const dateInput = document.getElementById('date');
const typeSelect = document.getElementById('type');
const amountInput = document.getElementById('amount');
const unitLabel = document.getElementById('unit-label');
const caloriesInput = document.getElementById('calories');
const submitBtn = document.getElementById('submit-btn');
const cancelBtn = document.getElementById('cancel-btn');
const errorDate = document.getElementById('error-date');
const errorAmount = document.getElementById('error-amount');
const errorCalories = document.getElementById('error-calories');
const recordsListEl = document.getElementById('records-list');

const vitalsForm = document.getElementById('vitals-form');
const vitalsFormTitle = document.getElementById('vitals-form-title');
const vitalsEditingInput = document.getElementById('vitals-editing-date');
const vitalsDateInput = document.getElementById('vitals-date');
const vitalsWeightInput = document.getElementById('vitals-weight');
const vitalsSysInput = document.getElementById('vitals-systolic');
const vitalsDiaInput = document.getElementById('vitals-diastolic');
const vitalsHint = document.getElementById('vitals-hint');
const vitalsBmiPreview = document.getElementById('vitals-bmi-preview');
const vitalsSubmitBtn = document.getElementById('vitals-submit-btn');
const vitalsCancelBtn = document.getElementById('vitals-cancel-btn');
const vitalsErrorDate = document.getElementById('vitals-error-date');
const vitalsErrorValues = document.getElementById('vitals-error-values');
const vitalsListEl = document.getElementById('vitals-list');

const weeklyGoalContent = document.getElementById('weekly-goal-content');
const monthPicker = document.getElementById('month-picker');
const summaryContent = document.getElementById('summary-content');
const exportExcelBtn = document.getElementById('export-excel-btn');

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
  const def = EXERCISE_TYPES[typeSelect.value];
  unitLabel.textContent = def ? def.unit : '';
}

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
  const d = new Date();
  const yyyy = d.getFullYear();
  const mm = String(d.getMonth() + 1).padStart(2, '0');
  return `${yyyy}-${mm}`;
}

function monthOf(dateStr) {
  return dateStr.slice(0, 7);
}

function prevMonthStr(month) {
  const [y, m] = month.split('-').map(Number);
  const d = new Date(y, m - 2, 1);
  return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}`;
}

function monthBounds(month) {
  const [y, m] = month.split('-').map(Number);
  return { start: formatDate(new Date(y, m - 1, 1)), end: formatDate(new Date(y, m, 0)) };
}

function formatKcal(v) {
  return `${Math.round((v || 0) * 10) / 10} 大卡`;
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
  return records
    .filter((r) => r.date >= weekStart && r.date <= weekEnd)
    .reduce((sum, r) => sum + r.calories, 0);
}

// ── 運動表單模式切換 ───────────────────────────────────────────
function resetForm() {
  idInput.value = '';
  form.reset();
  dateInput.value = todayStr();
  typeSelect.selectedIndex = 0;
  updateUnitLabel();
  formTitle.textContent = '新增紀錄';
  submitBtn.textContent = '儲存';
  cancelBtn.classList.add('hidden');
  errorDate.textContent = '';
  errorAmount.textContent = '';
  errorCalories.textContent = '';
}

function enterEditMode(record) {
  idInput.value = record.id;
  dateInput.value = record.date;
  typeSelect.value = record.type;
  amountInput.value = record.amount;
  caloriesInput.value = record.calories;
  updateUnitLabel();
  formTitle.textContent = '編輯紀錄';
  submitBtn.textContent = '更新';
  cancelBtn.classList.remove('hidden');
  errorDate.textContent = '';
  errorAmount.textContent = '';
  errorCalories.textContent = '';
  document.getElementById('form-section').scrollIntoView({ behavior: 'smooth', block: 'start' });
}

// ── 運動表單送出 ───────────────────────────────────────────────
function validateForm() {
  let valid = true;
  errorDate.textContent = '';
  errorAmount.textContent = '';
  errorCalories.textContent = '';

  if (!dateInput.value) {
    errorDate.textContent = '請選擇日期';
    valid = false;
  }

  const amount = parseFloat(amountInput.value);
  if (amountInput.value === '' || !isFinite(amount) || amount <= 0) {
    errorAmount.textContent = '請輸入大於 0 的數量';
    valid = false;
  }

  const calories = parseFloat(caloriesInput.value);
  if (caloriesInput.value === '' || !isFinite(calories) || calories <= 0) {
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
  const amount = parseFloat(amountInput.value);
  const calories = parseFloat(caloriesInput.value); // 使用者手動輸入，不再由體重/係數推算
  const now = new Date().toISOString();
  const editingId = idInput.value;

  if (editingId) {
    const idx = records.findIndex((r) => r.id === editingId);
    if (idx !== -1) {
      records[idx] = { ...records[idx], date, type, amount, calories, updatedAt: now };
    }
  } else {
    records.push({
      id: generateId(),
      date,
      type,
      amount,
      calories,
      createdAt: now,
      updatedAt: now,
    });
  }

  saveRecords(records);
  resetForm();
  renderAll();
}

// ── 每日運動紀錄列表 ───────────────────────────────────────────
function renderRecordsList() {
  const records = loadRecords();

  if (records.length === 0) {
    recordsListEl.innerHTML = '<p class="empty-state">尚無紀錄，新增你的第一筆運動紀錄吧！</p>';
    return;
  }

  const byDate = {};
  records.forEach((r) => {
    if (!byDate[r.date]) byDate[r.date] = [];
    byDate[r.date].push(r);
  });

  const dates = Object.keys(byDate).sort((a, b) => (a < b ? 1 : -1));

  const html = dates
    .map((date) => {
      const dayRecords = byDate[date].slice().sort((a, b) => (a.createdAt < b.createdAt ? 1 : -1));
      const dayTotal = dayRecords.reduce((sum, r) => sum + r.calories, 0);

      const rowsHtml = dayRecords
        .map((r) => {
          const def = EXERCISE_TYPES[r.type] || { label: r.type, unit: '' };
          return `
            <div class="record-row" data-id="${r.id}">
              <div class="record-info">
                <span class="type-label">${def.label}</span>
                <span class="amount">${r.amount} ${def.unit}</span>
                <span class="kcal">${r.calories} 大卡</span>
              </div>
              <div class="record-actions">
                <button type="button" class="edit-btn" data-id="${r.id}">編輯</button>
                <button type="button" class="delete-btn" data-id="${r.id}">刪除</button>
              </div>
            </div>`;
        })
        .join('');

      return `
        <div class="day-group">
          <div class="day-header">
            <span>${date}</span>
            <span class="day-total">當日小計：${Math.round(dayTotal * 10) / 10} 大卡</span>
          </div>
          ${rowsHtml}
        </div>`;
    })
    .join('');

  recordsListEl.innerHTML = html;
}

function handleListClick(e) {
  const editBtn = e.target.closest('.edit-btn');
  const deleteBtn = e.target.closest('.delete-btn');

  if (editBtn) {
    const records = loadRecords();
    const record = records.find((r) => r.id === editBtn.dataset.id);
    if (record) enterEditMode(record);
    return;
  }

  if (deleteBtn) {
    const confirmed = window.confirm('確定要刪除這筆紀錄嗎？');
    if (!confirmed) return;
    const records = loadRecords().filter((r) => r.id !== deleteBtn.dataset.id);
    saveRecords(records);
    if (idInput.value === deleteBtn.dataset.id) resetForm();
    renderAll();
  }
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
  const weight = parseFloat(vitalsWeightInput.value);
  const bmi = computeBmi(weight, heightCm);

  if (heightCm === null) {
    vitalsBmiPreview.textContent = 'BMI：請先於上方「個人設定」輸入身高';
    vitalsBmiPreview.classList.remove('flag-abnormal');
    return;
  }
  if (bmi === null) {
    vitalsBmiPreview.textContent = 'BMI：請輸入體重';
    vitalsBmiPreview.classList.remove('flag-abnormal');
    return;
  }
  vitalsBmiPreview.textContent = `BMI：${bmi}（正常區間 18.5 ≦ BMI < 24）`;
  vitalsBmiPreview.classList.toggle('flag-abnormal', isBmiAbnormal(bmi));
}

function updateVitalsBpFlags() {
  vitalsSysInput.classList.toggle('input-abnormal', isSystolicAbnormal(parseFloat(vitalsSysInput.value)));
  vitalsDiaInput.classList.toggle('input-abnormal', isDiastolicAbnormal(parseFloat(vitalsDiaInput.value)));
}

// 帶入該日期的資料：已有紀錄→原值全部帶入（含血壓，方便編輯）；
// 沒有紀錄→只沿用體重，血壓一律留空。
function prefillVitalsForDate() {
  const date = vitalsDateInput.value || todayStr();
  const existing = getVitalsForDate(date);

  if (existing) {
    vitalsWeightInput.value = existing.weight === null ? '' : existing.weight;
    vitalsSysInput.value = existing.systolic === null ? '' : existing.systolic;
    vitalsDiaInput.value = existing.diastolic === null ? '' : existing.diastolic;
    vitalsHint.textContent = `${date} 已有紀錄，儲存將覆蓋原本的數值。`;
  } else {
    const carried = getCarryForwardWeight(date);
    vitalsWeightInput.value = carried ? carried.value : '';
    vitalsSysInput.value = '';
    vitalsDiaInput.value = '';
    vitalsHint.textContent = carried
      ? `體重沿用 ${carried.fromDate} 的紀錄（可修改）；血壓請重新量測輸入。`
      : '尚無體重紀錄，請直接輸入。';
  }

  updateVitalsBmiPreview();
  updateVitalsBpFlags();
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
  prefillVitalsForDate(); // 該日有紀錄，會精確帶入含血壓的原值
  vitalsFormTitle.textContent = '編輯每日健康紀錄';
  vitalsSubmitBtn.textContent = '更新';
  vitalsCancelBtn.classList.remove('hidden');
  vitalsErrorDate.textContent = '';
  vitalsErrorValues.textContent = '';
  document.getElementById('vitals-form-section').scrollIntoView({ behavior: 'smooth', block: 'start' });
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
  ];
  let filled = 0;
  fields.forEach((f) => {
    if (f.el.value === '') return;
    const num = parseFloat(f.el.value);
    if (!isFinite(num) || num <= 0) {
      vitalsErrorValues.textContent = `${f.name}請輸入大於 0 的數值`;
      valid = false;
    } else {
      filled += 1;
    }
  });
  if (valid && filled === 0) {
    vitalsErrorValues.textContent = '請至少輸入體重、收縮壓、舒張壓其中一項';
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
    updatedAt: new Date().toISOString(),
  };

  saveVitals(vitals);
  resetVitalsForm();
  renderAll();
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

      const weightHtml = v.weight === null ? '' : `<span class="vital-item">體重 ${v.weight} kg</span>`;
      const bpHtml =
        v.systolic === null && v.diastolic === null
          ? ''
          : `<span class="vital-item">血壓 <span class="${isSystolicAbnormal(v.systolic) ? 'flag-abnormal' : ''}">${v.systolic === null ? '—' : v.systolic}</span> / <span class="${isDiastolicAbnormal(v.diastolic) ? 'flag-abnormal' : ''}">${v.diastolic === null ? '—' : v.diastolic}</span> mmHg</span>`;
      const bmiHtml =
        bmi === null
          ? ''
          : `<span class="vital-item">BMI <span class="${isBmiAbnormal(bmi) ? 'flag-abnormal' : ''}">${bmi}</span></span>`;

      return `
        <div class="record-row" data-date="${date}">
          <div class="record-info">
            <span class="type-label">${date}</span>
            ${weightHtml}${bpHtml}${bmiHtml}
          </div>
          <div class="record-actions">
            <button type="button" class="vitals-edit-btn" data-date="${date}">編輯</button>
            <button type="button" class="vitals-delete-btn" data-date="${date}">刪除</button>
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
    const calories = monthRecords
      .filter((r) => r.date >= wr.start && r.date <= wr.end)
      .reduce((s, r) => s + r.calories, 0);
    weeks.push({ start: wr.start, end: wr.end, calories });
    const [wy, wm, wd] = cursor.split('-').map(Number);
    cursor = formatDate(new Date(wy, wm - 1, wd + 7));
  }
  return weeks;
}

// ── 本週目標 ───────────────────────────────────────────────
function renderWeeklyGoal() {
  const today = todayStr();
  const { start, end } = getWeekRange(today);
  const total = computeWeeklyTotal(loadRecords(), start, end);
  const barPct = Math.min((total / WEEKLY_GOAL_KCAL) * 100, 100);
  const pct = Math.round((total / WEEKLY_GOAL_KCAL) * 100);
  const metGoal = total >= WEEKLY_GOAL_KCAL;

  weeklyGoalContent.innerHTML = `
    <div class="week-range">${start} ～ ${end}</div>
    <div class="goal-progress-track ${metGoal ? 'goal-met' : ''}">
      <div class="goal-progress-fill" style="width:${barPct}%"></div>
    </div>
    <div class="goal-progress-label">
      <span>${Math.round(total * 10) / 10} / ${WEEKLY_GOAL_KCAL} 大卡</span>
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
      const shownPct = Math.round(pct);
      const width = Math.min(Math.max(pct, w.calories > 0 ? 2 : 0), 100); // 條長封頂 100%
      const met = w.calories >= WEEKLY_GOAL_KCAL;
      return `
        <div class="bar-row">
          <span class="bar-label">${w.start.slice(5)}~${w.end.slice(5)}</span>
          <div class="bar-track"><div class="bar-fill ${met ? 'goal-met' : ''}" style="width:${width.toFixed(1)}%"></div></div>
          <span class="bar-value">${shownPct}%<br><span class="bar-subvalue">${formatKcal(w.calories)}</span></span>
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

  // 四個指標量級差太多（體重~70、血壓 80~130、BMI~24），共用一條軸會把 BMI 壓成直線，
  // 因此每個系列各自依自身 min/max 正規化，實際數值以圖例的區間與圓點 tooltip 呈現。
  const ranges = {};
  TREND_SERIES.forEach((s) => {
    const vals = points.map((p) => p[s.key]).filter((v) => typeof v === 'number' && isFinite(v));
    ranges[s.key] = vals.length
      ? { min: Math.min(...vals), max: Math.max(...vals), count: vals.length }
      : null;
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
      .filter((c) => typeof c.v === 'number' && isFinite(c.v))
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
      const anchor =
        labelIdx.length === 1 ? 'middle' : k === 0 ? 'start' : k === labelIdx.length - 1 ? 'end' : 'middle';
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

function renderVitalsTrendSection(month) {
  const svg = buildVitalsTrendSvg(month);
  return (
    '<h3 class="subsection-title">健康指標趨勢（體重／收縮壓／舒張壓／BMI）</h3>' +
    '<p class="chart-note">註：四項指標量級差異大，因此各自依當月自身的最小～最大值縮放；實際數值請看圖例區間與資料點提示。缺值的日期該系列不畫點。</p>' +
    (svg || '<p class="empty-state">這個月沒有健康紀錄。</p>')
  );
}

// ── 圖表：運動類別熱量佔比圓餅圖（改寫自姊妹專案「財務記帳」的 renderExpensePieChart）──
function renderTypePieChart(monthRecords) {
  const totals = {};
  Object.keys(EXERCISE_TYPES).forEach((k) => {
    totals[k] = 0;
  });
  monthRecords.forEach((r) => {
    if (!(r.type in totals)) totals[r.type] = 0;
    totals[r.type] += r.calories;
  });

  // colorIndex 綁定「類型在表中的順序」而非「本月有無資料」，顏色才會跨月份維持一致
  const data = Object.keys(totals)
    .map((key, i) => ({
      key,
      label: EXERCISE_TYPES[key] ? EXERCISE_TYPES[key].label : key,
      calories: totals[key],
      colorIndex: i % PIE_COLOR_COUNT,
    }))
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
      const seg = `<circle cx="${cx}" cy="${cy}" r="${r}" class="pie-segment pie-color-${d.colorIndex}" stroke-width="${strokeWidth}" fill="none" stroke-dasharray="${dash.toFixed(2)} ${(circumference - dash).toFixed(2)}" stroke-dashoffset="${(-acc).toFixed(2)}"><title>${d.label}: ${formatKcal(d.calories)}</title></circle>`;
      acc += dash;
      return seg;
    })
    .join('');

  const legend = data
    .map((d) => {
      const pct = Math.round((d.calories / total) * 1000) / 10;
      return `
        <div class="pie-legend-row">
          <span class="pie-swatch pie-color-${d.colorIndex}"></span>
          <span class="pie-legend-label">${d.label}</span>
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

// ── 月度總結 ───────────────────────────────────────────────
function renderSummary() {
  const month = monthPicker.value || currentMonthStr();
  const records = loadRecords().filter((r) => r.date.startsWith(month));
  const trendHtml = renderVitalsTrendSection(month);

  if (records.length === 0) {
    summaryContent.innerHTML = '<p class="empty-state">這個月還沒有運動紀錄。</p>' + trendHtml;
    return;
  }

  const totalsByType = {};
  Object.keys(EXERCISE_TYPES).forEach((key) => {
    totalsByType[key] = { amount: 0, calories: 0 };
  });
  records.forEach((r) => {
    if (!totalsByType[r.type]) totalsByType[r.type] = { amount: 0, calories: 0 };
    totalsByType[r.type].amount += r.amount;
    totalsByType[r.type].calories += r.calories;
  });

  const activeTypes = Object.entries(totalsByType).filter(([, v]) => v.calories > 0 || v.amount > 0);
  const grandTotalCalories = activeTypes.reduce((sum, [, v]) => sum + v.calories, 0);

  const tableRows = activeTypes
    .map(([key, v]) => {
      const def = EXERCISE_TYPES[key] || { label: key, unit: '' };
      return `<tr><td>${def.label}</td><td>${Math.round(v.amount * 10) / 10} ${def.unit}</td><td>${formatKcal(v.calories)}</td></tr>`;
    })
    .join('');

  summaryContent.innerHTML = `
    <h3 class="subsection-title">運動類別熱量佔比</h3>
    ${renderTypePieChart(records)}
    <h3 class="subsection-title">類別彙總表</h3>
    <table class="summary-table">
      <thead><tr><th>運動類型</th><th>總數量</th><th>總熱量</th></tr></thead>
      <tbody>
        ${tableRows}
        <tr class="total-row"><td>總計</td><td></td><td>${formatKcal(grandTotalCalories)}</td></tr>
      </tbody>
    </table>
    ${renderWeeklyGoalBarChart(month, records)}
    ${trendHtml}`;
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
    lastSeen !== null &&
    lastSeen !== currentMonth &&
    hasData &&
    !profile.monthBanner.dismissedMonths.includes(bannerMonth);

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

  // ── Sheet 1：每日健康紀錄（含紅字標示 + 內嵌折線圖圖片）──
  const wsV = wb.addWorksheet('每日健康紀錄');
  wsV.columns = [
    { header: '日期', key: 'date', width: 12 },
    { header: '體重 (kg)', key: 'weight', width: 12 },
    { header: '收縮壓 (mmHg)', key: 'systolic', width: 15 },
    { header: '舒張壓 (mmHg)', key: 'diastolic', width: 15 },
    { header: 'BMI', key: 'bmi', width: 10 },
  ];
  wsV.getRow(1).font = { bold: true };

  metrics.forEach((m) => {
    const row = wsV.addRow({
      date: m.date,
      weight: m.weight === null ? '' : m.weight,
      systolic: m.systolic === null ? '' : m.systolic,
      diastolic: m.diastolic === null ? '' : m.diastolic,
      bmi: m.bmi === null ? '' : m.bmi,
    });
    const red = { color: { argb: XLSX_RED_ARGB }, bold: true };
    if (isSystolicAbnormal(m.systolic)) row.getCell('systolic').font = red;
    if (isDiastolicAbnormal(m.diastolic)) row.getCell('diastolic').font = red;
    if (isBmiAbnormal(m.bmi)) row.getCell('bmi').font = red;
  });

  wsV.addRow([]);
  wsV.addRow(['身高 (cm)', profile.heightCm === null ? '未設定' : profile.heightCm]);
  wsV.addRow(['標準值', '收縮壓 < 120、舒張壓 < 80、18.5 ≦ BMI < 24；紅字表示超出標準']);

  // 折線圖：把畫面上同一份 SVG markup 轉成 PNG 後嵌入 G2 附近，避開 A~E 的資料區
  const svgMarkup = buildVitalsTrendSvg(month);
  if (svgMarkup) {
    try {
      const png = await rasterizeSvgMarkup(svgMarkup, TREND_W, TREND_H, 2);
      const imageId = wb.addImage({ base64: png, extension: 'png' });
      wsV.addImage(imageId, { tl: { col: 6, row: 1 }, ext: { width: TREND_W, height: TREND_H } });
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
  ];
  wsR.getRow(1).font = { bold: true };
  records.forEach((r) => {
    const def = EXERCISE_TYPES[r.type] || { label: r.type, unit: '' };
    wsR.addRow({ date: r.date, type: def.label, amount: r.amount, unit: def.unit, calories: r.calories });
  });

  // ── Sheet 3：月度彙總 ──
  const wsS = wb.addWorksheet('月度彙總');
  wsS.addRow(['運動類型', '總數量', '單位', '總熱量 (大卡)']).font = { bold: true };
  const totalsByType = {};
  records.forEach((r) => {
    if (!totalsByType[r.type]) totalsByType[r.type] = { amount: 0, calories: 0 };
    totalsByType[r.type].amount += r.amount;
    totalsByType[r.type].calories += r.calories;
  });
  let grand = 0;
  Object.keys(EXERCISE_TYPES).forEach((key) => {
    const t = totalsByType[key] || { amount: 0, calories: 0 };
    grand += t.calories;
    wsS.addRow([EXERCISE_TYPES[key].label, Math.round(t.amount * 10) / 10, EXERCISE_TYPES[key].unit, Math.round(t.calories * 10) / 10]);
  });
  wsS.addRow(['總計', '', '', Math.round(grand * 10) / 10]).font = { bold: true };

  wsS.addRow([]);
  wsS.addRow(['週次', '熱量 (大卡)', `目標 (${WEEKLY_GOAL_KCAL})`, '達成率']).font = { bold: true };
  computeWeeklyGoalBreakdown(month, records).forEach((w) => {
    const pct = Math.round((w.calories / WEEKLY_GOAL_KCAL) * 100);
    const row = wsS.addRow([`${w.start} ~ ${w.end}`, Math.round(w.calories * 10) / 10, WEEKLY_GOAL_KCAL, `${pct}%`]);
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
    const blob = new Blob([buf], {
      type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    });
    const filename = `運動健康報表_${month}.xlsx`;

    let file = null;
    try {
      file = new File([blob], filename, { type: blob.type });
    } catch (e) {
      file = null;
    }

    if (file && navigator.canShare && navigator.canShare({ files: [file] })) {
      try {
        await navigator.share({
          files: [file],
          title: filename,
          text: `${month} 運動與健康月報，請寄給 ${RECIPIENT_EMAIL_HINT}`,
        });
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

// ── 整體渲染 ───────────────────────────────────────────────
// 刻意不呼叫 checkMonthRollover()（它有一次性副作用），也不重設任何表單。
function renderAll() {
  renderProfileCard();
  renderRecordsList();
  renderVitalsList();
  renderWeeklyGoal();
  renderSummary();
}

// ── 事件綁定與初始化 ───────────────────────────────────────
function init() {
  migrateLegacyWeights();

  populateTypeSelect();
  monthPicker.value = currentMonthStr();

  resetForm();
  resetVitalsForm();

  form.addEventListener('submit', handleSubmit);
  cancelBtn.addEventListener('click', resetForm);
  typeSelect.addEventListener('change', updateUnitLabel);
  recordsListEl.addEventListener('click', handleListClick);

  heightSaveBtn.addEventListener('click', handleProfileSave);

  vitalsForm.addEventListener('submit', handleVitalsSubmit);
  vitalsCancelBtn.addEventListener('click', resetVitalsForm);
  vitalsDateInput.addEventListener('change', prefillVitalsForDate);
  vitalsWeightInput.addEventListener('input', updateVitalsBmiPreview);
  vitalsSysInput.addEventListener('input', updateVitalsBpFlags);
  vitalsDiaInput.addEventListener('input', updateVitalsBpFlags);
  vitalsListEl.addEventListener('click', handleVitalsListClick);

  monthPicker.addEventListener('change', renderSummary);
  exportExcelBtn.addEventListener('click', () => exportMonthExcel(monthPicker.value || currentMonthStr()));

  rolloverExportBtn.addEventListener('click', () => {
    const month = rolloverBanner.dataset.month;
    exportMonthExcel(month);
    dismissRolloverBanner(true);
  });
  rolloverLaterBtn.addEventListener('click', () => dismissRolloverBanner(false));
  rolloverNeverBtn.addEventListener('click', () => dismissRolloverBanner(true));

  checkMonthRollover(); // 只呼叫這一次
  renderAll();
}

document.addEventListener('DOMContentLoaded', init);

if ('serviceWorker' in navigator) {
  window.addEventListener('load', () => {
    navigator.serviceWorker.register('service-worker.js').catch(() => {});
  });
}
