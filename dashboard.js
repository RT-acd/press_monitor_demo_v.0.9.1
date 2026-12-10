/* ==========================================================
   PRESS MONITOR — 経営レポート（管理者・社長向け閲覧画面）
   クラウドの「集計データ」シートを受け取り、期間と表示単位を
   切り替えて主要指標を表示する。このページはデータを保存しない。

   受け取るデータの形（1行＝勤務日 × 設備）
   {
     workDate: 'YYYY-MM-DD',  // 勤務日（始業日。夜勤で日付をまたいでも始業した日に入る）
     equipment: '1軸100tプレス',
     production: 1200,        // 生産数（不良品を含む）
     defects: 8,              // 不良数
     runSec: 20000,           // 稼働時間
     moldSec: 2400,           // 段取り・調整
     breakSec: 1800,          // 計画停止
     stopSec: 900,            // 異常停止
     stopCount: 2,            // 異常停止の件数
     theoreticalSec: 18000,   // 理論所要時間 Σ(60 ÷ 基準SPM × 生産数)。性能稼働率の分子
     workSec: 33300,          // 就業時間（規定休憩を除く実働）
     overtimeSec: 1800,       // 残業時間
     earlySec: 0,             // 早出時間
     estimated: false,        // true＝始業未記録のため、製造開始〜製造終了から推定した日
     breakOverlapSec: 2400,   // 昼休みに押された計画停止（二重計上を避けるため計画停止から差し引き済み）
     stopReasons: { '材料待ち': { count: 1, sec: 600 } },  // 異常停止の理由内訳
     // 品番別の内訳。計画停止と日報外の時間は品番に割り当てられないため入っていない
     parts: { 'SP-200': { production: 3000, defects: 18, runSec: 12000, moldSec: 1200, stopSec: 600, theoreticalSec: 12000 } }
   }
   ========================================================== */

const DASHBOARD_SETTINGS_KEY = 'pm_dashboard_settings_v1';
const ALL_EQUIPMENT = '全設備';

// 時間の内訳の色（グラフと凡例で共用）
const TIME_PARTS = [
  { key: 'runSec',   name: '稼働',     color: '#059669' },
  { key: 'moldSec',  name: '段取り・調整', color: '#d97706' },
  { key: 'breakSec', name: '計画停止', color: '#2563eb' },
  { key: 'stopSec',  name: '異常停止', color: '#e11d48' },
  { key: 'outside',  name: '日報外',   color: '#94a3b8' },
];

const state = {
  rows: [],          // 受け取った集計データ
  targets: {},       // 目標値（goodRate / availability / oee / production）
  isDemo: false,
  updatedAt: '',    // クラウド側で集計データが作られた時刻
  trendMode: 'total', // 推移グラフの表示（'total'＝全体／'part'＝品番別の積み上げ）
  part: '',          // 絞り込み中の品番（空＝全品番）
  partList: [],      // 入力候補に出す品番
  unit: 'day',       // day | week | month
  range: 'thisMonth',
  from: '',
  to: '',
};

let trendChart = null;
let trendChartMode = '';  // 'total' か 'part'。切り替え時はグラフを作り直す
let breakdownChart = null;

/* ==========================================================
   起動
   ========================================================== */
window.onload = function () {
  const saved = loadSettings();
  document.getElementById('gas-url').value = saved.gasUrl || '';
  setRange('thisMonth', true);
  reload();
};

function loadSettings() {
  try {
    const raw = localStorage.getItem(DASHBOARD_SETTINGS_KEY);
    if (raw) return JSON.parse(raw);
  } catch (e) {}
  return { gasUrl: '' };
}
function saveSettings(patch) {
  const merged = Object.assign({}, loadSettings(), patch);
  try { localStorage.setItem(DASHBOARD_SETTINGS_KEY, JSON.stringify(merged)); } catch (e) {}
}
function getGasUrl() {
  return (document.getElementById('gas-url').value || '').trim();
}

function toggleSettings() {
  document.getElementById('settings-box').classList.toggle('hidden');
}
function saveUrlAndReload() {
  saveSettings({ gasUrl: getGasUrl() });
  reload();
}
function useDemo() {
  state.isDemo = true;
  state.updatedAt = '';
  loadDemoData();
  document.getElementById('conn-result').innerHTML = '<span class="text-amber-600">サンプルデータを表示しています。</span>';
  afterLoad();
}

/* ==========================================================
   データの取得
   ========================================================== */
async function gasRequest(payload) {
  const url = getGasUrl();
  if (!url) throw new Error('NO_URL');
  const res = await fetch(url, {
    method: 'POST',
    headers: { 'Content-Type': 'text/plain;charset=utf-8' },
    body: JSON.stringify(payload),
  });
  if (!res.ok) throw new Error('HTTP ' + res.status);
  return res.json();
}

async function reload(force) {
  const result = document.getElementById('conn-result');
  if (!getGasUrl()) {
    // URL未設定のあいだはサンプルを表示する（画面の確認用）
    useDemo();
    return;
  }
  result.innerHTML = '<span class="text-slate-500">取得中…</span>';
  try {
    const res = await gasRequest({ action: 'getDashboardData', rebuild: force === true });
    if (!res || res.status !== 'ok' || !Array.isArray(res.rows)) {
      throw new Error((res && res.message) || '想定外の応答');
    }
    state.rows = res.rows;
    state.targets = res.targets || {};
    state.updatedAt = res.updatedAt || '';
    state.isDemo = false;
    result.innerHTML = '<span class="text-emerald-600"><svg class="ic mr-1"><use href="#i-circle-check"/></svg>最新のデータを取得しました</span>';
  } catch (e) {
    // 取得できないあいだもレイアウトを確認できるよう、サンプルに切り替える
    state.isDemo = true;
    state.updatedAt = '';
    loadDemoData();
    result.innerHTML = '<span class="text-rose-600"><svg class="ic mr-1"><use href="#i-triangle-exclamation"/></svg>取得できませんでした（' +
      escapeHtml(String(e.message || e)) + '）。サンプルを表示しています。</span>';
  }
  afterLoad();
}

function afterLoad() {
  document.getElementById('demo-banner').classList.toggle('hidden', !state.isDemo);
  const now = new Date();
  document.getElementById('last-updated').innerText = state.updatedAt
    ? '集計 ' + state.updatedAt
    : '表示 ' + pad2(now.getHours()) + ':' + pad2(now.getMinutes());
  renderEquipmentOptions();
  // 前回選んでいた推移の表示（全体／品番別）を戻す
  const savedMode = loadSettings().trendMode;
  state.trendMode = (savedMode === 'part') ? 'part' : 'total';
  document.querySelectorAll('[data-trend]').forEach(b => {
    b.classList.toggle('on', b.getAttribute('data-trend') === state.trendMode);
  });
  render();
}

/* ==========================================================
   日付のユーティリティ（週は月曜始まり）
   ========================================================== */
function pad2(n) { return String(n).padStart(2, '0'); }
function ymd(d) { return d.getFullYear() + '-' + pad2(d.getMonth() + 1) + '-' + pad2(d.getDate()); }
function parseYmd(s) {
  const m = String(s || '').match(/^(\d{4})-(\d{2})-(\d{2})/);
  return m ? new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3])) : null;
}
function addDays(d, n) { const x = new Date(d); x.setDate(x.getDate() + n); return x; }
function mondayOf(d) { const x = new Date(d); x.setDate(x.getDate() - ((x.getDay() + 6) % 7)); return x; }
function diffDays(a, b) { return Math.round((parseYmd(b) - parseYmd(a)) / 86400000); }

/* ==========================================================
   期間・表示単位の切り替え
   ========================================================== */
function setUnit(unit) {
  state.unit = unit;
  document.querySelectorAll('#unit-group button').forEach(b => b.classList.toggle('on', b.dataset.unit === unit));
  render();
}

function setRange(range, skipRender) {
  state.range = range;
  document.querySelectorAll('#range-group button').forEach(b => b.classList.toggle('on', b.dataset.range === range));
  const customBox = document.getElementById('custom-range');
  customBox.classList.toggle('hidden', range !== 'custom');
  customBox.classList.toggle('flex', range === 'custom');

  const now = new Date();
  if (range === 'today') {
    state.from = state.to = ymd(now);
  } else if (range === 'thisWeek') {
    state.from = ymd(mondayOf(now)); state.to = ymd(now);
  } else if (range === 'thisMonth') {
    state.from = ymd(new Date(now.getFullYear(), now.getMonth(), 1)); state.to = ymd(now);
  } else if (range === 'lastMonth') {
    state.from = ymd(new Date(now.getFullYear(), now.getMonth() - 1, 1));
    state.to = ymd(new Date(now.getFullYear(), now.getMonth(), 0));
  } else {
    // 期間を指定：初回は直近30日を入れておく
    const f = document.getElementById('date-from'), t = document.getElementById('date-to');
    if (!f.value) f.value = ymd(addDays(now, -29));
    if (!t.value) t.value = ymd(now);
    state.from = f.value; state.to = t.value;
  }
  if (range !== 'custom') {
    document.getElementById('date-from').value = state.from;
    document.getElementById('date-to').value = state.to;
  }
  if (!skipRender) render();
}

function onCustomDate() {
  const f = document.getElementById('date-from').value;
  const t = document.getElementById('date-to').value;
  if (!f || !t) return;
  state.from = f <= t ? f : t;
  state.to = f <= t ? t : f;
  render();
}

function renderEquipmentOptions() {
  const select = document.getElementById('equipment-select');
  const prev = select.value;
  const list = [ALL_EQUIPMENT].concat(uniq(state.rows.map(r => r.equipment)).sort());
  select.innerHTML = list.map(e => `<option value="${escapeHtml(e)}">${escapeHtml(e)}</option>`).join('');
  select.value = list.includes(prev) ? prev : ALL_EQUIPMENT;
  renderPartOptions();
}

function onEquipmentChange() {
  renderPartOptions();
  // 設備を変えて、いま絞り込んでいる品番がその設備に無ければ解除する
  if (state.part && !state.partList.includes(state.part)) {
    document.getElementById('part-input').value = '';
    state.part = '';
  }
  render();
}

// 品番の入力候補（予測変換）。選択中の設備で実績がある品番だけを並べる
function renderPartOptions() {
  const equipment = document.getElementById('equipment-select').value;
  const names = {};
  state.rows.forEach(r => {
    if (equipment && equipment !== ALL_EQUIPMENT && r.equipment !== equipment) return;
    Object.keys(r.parts || {}).forEach(p => { names[p] = true; });
  });
  state.partList = Object.keys(names).sort();
  document.getElementById('part-list').innerHTML =
    state.partList.map(p => `<option value="${escapeHtml(p)}"></option>`).join('');
}

// 候補にある品番が入力されたときだけ絞り込む（入力の途中では切り替えない）
function onPartInput() {
  const v = document.getElementById('part-input').value.trim();
  state.part = state.partList.includes(v) ? v : '';
  render();
}

function clearPart() {
  document.getElementById('part-input').value = '';
  state.part = '';
  render();
}

/* ==========================================================
   集計
   ========================================================== */
function rowsIn(from, to, equipment) {
  return state.rows.filter(r =>
    r.workDate >= from && r.workDate <= to &&
    (!equipment || equipment === ALL_EQUIPMENT || r.equipment === equipment));
}

/**
 * 期間内の行を集計する。
 * part を渡すとその品番だけを集計する。品番を指定した場合、就業時間は
 * どの品番の分か分けられないため、時間稼働率・設備総合効率・残業は出さない。
 */
function agg(rows, part) {
  const s = {
    production: 0, defects: 0, runSec: 0, moldSec: 0, breakSec: 0, stopSec: 0,
    stopCount: 0, theoreticalSec: 0, workSec: 0, overtimeSec: 0, earlySec: 0,
    days: 0, estimatedDays: 0, isPart: !!part,
  };
  const dayKeys = {};
  rows.forEach(r => {
    if (part) {
      const p = (r.parts || {})[part];
      if (!p) return;
      s.production += num(p.production); s.defects += num(p.defects);
      s.runSec += num(p.runSec); s.moldSec += num(p.moldSec);
      s.stopSec += num(p.stopSec); s.theoreticalSec += num(p.theoreticalSec);
    } else {
      s.production += num(r.production); s.defects += num(r.defects);
      s.runSec += num(r.runSec); s.moldSec += num(r.moldSec);
      s.breakSec += num(r.breakSec); s.stopSec += num(r.stopSec);
      s.stopCount += num(r.stopCount); s.theoreticalSec += num(r.theoreticalSec);
      s.workSec += num(r.workSec); s.overtimeSec += num(r.overtimeSec); s.earlySec += num(r.earlySec);
    }
    dayKeys[r.workDate] = true;
    if (r.estimated) s.estimatedDays++;
  });
  s.days = Object.keys(dayKeys).length;

  // 良品率 ＝ 良品数 ÷ 生産数
  s.goodRate = s.production > 0 ? (s.production - s.defects) / s.production : null;
  // 時間稼働率 ＝ 稼働時間 ÷ 就業時間（就業時間は規定休憩を除いた実働。残業分も分母に入る）
  s.availability = (!part && s.workSec > 0) ? s.runSec / s.workSec : null;
  // 性能稼働率 ＝ 理論所要時間 ÷（稼働＋段取り・調整＋異常停止）。計画停止は分母から外す。
  //   これは現場iPadの画面に出している性能稼働率と同じ式にそろえている。
  const perfBase = s.runSec + s.moldSec + s.stopSec;
  s.performance = perfBase > 0 ? s.theoreticalSec / perfBase : null;
  // 基準SPM ＝ 品番マスタのSPM。複数品番をまたぐ期間では生産数で重みをつけた平均になる
  s.baseSpm = s.theoreticalSec > 0 ? s.production * 60 / s.theoreticalSec : null;
  // 設備総合効率 ＝ 時間稼働率 × 性能稼働率 × 良品率
  s.oee = (s.availability != null && s.performance != null && s.goodRate != null)
    ? s.availability * s.performance * s.goodRate : null;
  // 日報外の時間 ＝ 就業時間 − 日報に記録された時間
  s.outside = part ? null : Math.max(0, s.workSec - (s.runSec + s.moldSec + s.breakSec + s.stopSec));
  // 負荷時間 ＝ 就業時間 − 休憩時間 − 計画停止
  //   就業時間（workSec）は規定休憩を差し引いた実働のため、ここでは計画停止を引くだけでよい。
  //   品番を指定したときは、休憩と計画停止をその品番に割り当てられないため、
  //   その品番の 稼働＋段取り・調整＋異常停止 を負荷時間とみなす。
  s.loadSec = part ? (s.runSec + s.moldSec + s.stopSec) : Math.max(0, s.workSec - s.breakSec);
  // 時間あたり生産数 ＝ 生産数 ÷ 負荷時間。1時間に何個作れたかを見る指標
  s.perHour = s.loadSec > 0 ? s.production / (s.loadSec / 3600) : null;
  // 実績SPM ＝ 生産数 ÷ 稼働時間（分）。
  //   機械が動いていた間の実際の打鍵速度。段取り・調整と異常停止の長さに影響されないので、
  //   品番マスタの設定SPM（基準SPM）とそのまま速度比較できる。
  s.actualSpm = s.runSec > 0 ? s.production / (s.runSec / 60) : null;
  return s;
}

// 直前の同じ長さの期間（前期間比の計算用）
function previousRange() {
  const span = diffDays(state.from, state.to); // 0起算
  const prevTo = ymd(addDays(parseYmd(state.from), -1));
  const prevFrom = ymd(addDays(parseYmd(prevTo), -span));
  return { from: prevFrom, to: prevTo };
}

function bucketKey(workDate) {
  if (state.unit === 'day') return workDate;
  if (state.unit === 'week') return ymd(mondayOf(parseYmd(workDate)));
  return workDate.slice(0, 7);
}
function bucketLabel(key) {
  if (state.unit === 'month') return Number(key.slice(5, 7)) + '月';
  const d = parseYmd(key);
  const label = (d.getMonth() + 1) + '/' + d.getDate();
  return state.unit === 'week' ? label + '〜' : label;
}

/* ==========================================================
   描画
   ========================================================== */
function render() {
  if (!state.from || !state.to) return;
  const equipment = document.getElementById('equipment-select').value;
  const part = state.part;
  const rows = rowsIn(state.from, state.to, equipment);
  const cur = agg(rows, part);
  const prevR = previousRange();
  const prev = agg(rowsIn(prevR.from, prevR.to, equipment), part);

  document.getElementById('range-label').innerText =
    state.from.replace(/-/g, '/') + ' 〜 ' + state.to.replace(/-/g, '/') +
    '（' + cur.days + '日分' + (cur.estimatedDays ? '／うち推定 ' + cur.estimatedDays + '日' : '') + '）';
  document.getElementById('trend-unit-label').innerText =
    '（' + ({ day: '日ごと', week: '週ごと', month: '月ごと' })[state.unit] + '）';

  // 品番を絞り込んでいるときの注意書き
  document.getElementById('part-clear').classList.toggle('hidden', !part);
  const note = document.getElementById('part-note');
  note.classList.toggle('hidden', !part);
  if (part) {
    note.innerHTML = '品番「<b class="font-black">' + escapeHtml(part) + '</b>」で絞り込み中。' +
      '計画停止と日報外の時間は品番ごとに分けられないため、時間稼働率・設備総合効率・残業時間は出せません。' +
      '実績SPMはこの品番の稼働時間で、時間あたり生産数はこの品番の負荷時間（稼働＋段取り・調整＋異常停止）で割っています。';
  }

  // 1か所で失敗しても他の表示が止まらないよう、個別に囲む
  safely('主要指標', function () { renderKpi(cur, prev); });
  safely('補助指標', function () { renderSub(cur, prev); });
  safely('推移グラフ', function () { renderTrend(rows); });
  safely('時間の内訳', function () { renderBreakdown(cur); });
  safely('品番別の比較', function () { renderPartTable(rows); });
  safely('設備別の比較', function () { renderEquipmentTable(); });
  safely('気になる点', function () { renderTopLists(rows); });
}

function safely(name, fn) {
  try { fn(); }
  catch (e) { console.error('[' + name + '] の表示に失敗しました:', e); }
}

/* ==========================================================
   計算のしかた（画面に出している数字の式と、いまの値）
   ========================================================== */

function toggleFormulas() {
  const body = document.getElementById('formula-body');
  const btn = document.getElementById('formula-toggle');
  if (!body || !btn) return;
  const hide = !body.classList.contains('hidden');
  body.classList.toggle('hidden', hide);
  btn.innerText = hide ? '式を見る' : '閉じる';
  saveSettings({ formulaOpen: !hide });
}

/**
 * 式と、いまの期間の実際の値を並べて出す。
 * 数字がどこから来ているかを画面だけで追えるようにするためのもの。
 */
function renderFormulas(cur) {
  const body = document.getElementById('formula-body');
  const scope = document.getElementById('formula-scope');
  if (!body) return;
  if (scope) {
    scope.innerText = cur.isPart
      ? '（品番「' + state.part + '」で絞り込み中の値）'
      : '（いま表示している期間・設備の値）';
  }

  const hm = sec => fmtHm(num(sec));
  const p = fmtInt(cur.production);
  const rows = [];

  rows.push(['稼働時間',
    '日報で「製造中」として記録された時間。段取り・調整／計画停止／異常停止は含みません',
    hm(cur.runSec)]);

  if (cur.isPart) {
    rows.push(['負荷時間',
      'この品番の 稼働 ＋ 段取り・調整 ＋ 異常停止<br>' +
      '<span class="text-slate-400">休憩時間と計画停止は、どの品番の分か分けられないため含みません</span>',
      hm(cur.runSec) + ' ＋ ' + hm(cur.moldSec) + ' ＋ ' + hm(cur.stopSec) + ' ＝ ' + hm(cur.loadSec)]);
  } else {
    rows.push(['負荷時間',
      '就業時間 − 計画停止<br>' +
      '<span class="text-slate-400">就業時間は休憩時間を差し引いた実働です。ラインの全員が休憩している時間だけを休憩と数え、誰かが動いていれば稼働として扱います</span>',
      hm(cur.workSec) + ' − ' + hm(cur.breakSec) + ' ＝ ' + hm(cur.loadSec)]);
  }

  rows.push(['時間あたり生産数',
    '生産数 ÷ 負荷時間',
    p + ' ÷ ' + hm(cur.loadSec) + ' ＝ ' + (cur.perHour == null ? '—' : fmtInt(cur.perHour) + ' pcs/h')]);

  rows.push(['実績SPM',
    '生産数 ÷ 稼働時間（分）<br>' +
    '<span class="text-slate-400">機械が動いていた間の速度です。段取りや停止が長くても下がりません</span>',
    p + ' ÷ ' + hm(cur.runSec) + ' ＝ ' + fmt1(cur.actualSpm) + ' spm']);

  rows.push(['基準SPM',
    '品番マスタの設定SPM' + (cur.isPart ? '' : '<br><span class="text-slate-400">複数の品番がある期間は、生産数で重みをつけてまとめた値です</span>'),
    fmt1(cur.baseSpm) + ' spm' +
    (cur.baseSpm && cur.actualSpm
      ? '　<span class="' + (cur.actualSpm >= cur.baseSpm ? 'text-emerald-600' : 'text-amber-600') + ' font-black">実績は ' +
        fmtPct(cur.actualSpm / cur.baseSpm) + '%</span>'
      : '')]);

  rows.push(['理論所要時間',
    '各日の（60 ÷ 基準SPM × 生産数）の合計<br>' +
    '<span class="text-slate-400">基準SPMは、その日の日報に記録された設定SPMを使います</span>',
    hm(cur.theoreticalSec)]);

  rows.push(['性能稼働率',
    '理論所要時間 ÷（稼働 ＋ 段取り・調整 ＋ 異常停止）<br>' +
    '<span class="text-slate-400">現場iPadの画面に出している性能稼働率と同じ式です</span>',
    hm(cur.theoreticalSec) + ' ÷ ' + hm(cur.runSec + cur.moldSec + cur.stopSec) + ' ＝ ' +
      (cur.performance == null ? '—' : fmtPct(cur.performance) + '%')]);

  rows.push(['良品率',
    '良品数 ÷ 生産数<br><span class="text-slate-400">生産数 ＝ 良品数 ＋ 不良数</span>',
    fmtInt(cur.production - cur.defects) + ' ÷ ' + p + ' ＝ ' +
      (cur.goodRate == null ? '—' : fmtPct(cur.goodRate) + '%')]);

  if (!cur.isPart) {
    rows.push(['時間稼働率',
      '稼働時間 ÷ 就業時間<br><span class="text-slate-400">残業した分も分母に入ります</span>',
      hm(cur.runSec) + ' ÷ ' + hm(cur.workSec) + ' ＝ ' +
        (cur.availability == null ? '—' : fmtPct(cur.availability) + '%')]);
    rows.push(['設備総合効率（OEE）',
      '時間稼働率 × 性能稼働率 × 良品率',
      (cur.oee == null ? '—'
        : fmtPct(cur.availability) + '% × ' + fmtPct(cur.performance) + '% × ' + fmtPct(cur.goodRate) + '% ＝ ' +
          fmtPct(cur.oee) + '%')]);
    rows.push(['日報外の時間',
      '就業時間 −（稼働 ＋ 段取り・調整 ＋ 計画停止 ＋ 異常停止）<br>' +
      '<span class="text-slate-400">就業中なのに、どの日報にも記録されていない時間です</span>',
      hm(cur.outside)]);
  }

  body.innerHTML = rows.map(r => `
    <div class="border-b border-line pb-1.5">
      <div class="font-black text-slate-800">${r[0]}</div>
      <div class="text-slate-500 leading-snug">${r[1]}</div>
      <div class="num text-slate-900 font-bold mt-0.5">${r[2]}</div>
    </div>`).join('');
}

/* ==========================================================
   品番別の集計
   ========================================================== */

// 期間内に実績のある品番を、生産数の多い順に並べて集計する
function partStats(rows) {
  const names = {};
  rows.forEach(r => { Object.keys(r.parts || {}).forEach(p => { names[p] = true; }); });
  return Object.keys(names)
    .map(name => ({ name: name, a: agg(rows, name) }))
    .filter(x => x.a.production > 0 || x.a.defects > 0)
    .sort((x, y) => y.a.production - x.a.production);
}

/**
 * 品番別の比較表。
 * 実績SPMの分母はその品番の稼働時間、時間あたり生産数の分母はその品番の負荷時間
 * （稼働＋段取り・調整＋異常停止）。休憩時間と計画停止はどの品番の分か分けられないため入らない。
 */
function renderPartTable(rows) {
  const tbody = document.getElementById('part-table');
  const countEl = document.getElementById('part-table-count');
  if (!tbody) return;
  const list = partStats(rows);
  if (countEl) countEl.innerText = list.length ? list.length + '品番' : '';
  if (list.length === 0) {
    tbody.innerHTML = '<tr><td colspan="10" class="p-4 text-center text-slate-500">品番ごとの実績がありません</td></tr>';
    return;
  }
  tbody.innerHTML = list.map(x => {
    const a = x.a;
    const on = state.part === x.name;
    return `<tr class="row-hover cursor-pointer${on ? ' bg-emerald-50' : ''}" onclick="selectPart('${escapeAttr(x.name)}')">
      <td class="p-2 font-bold ${on ? 'text-emerald-700' : 'text-sky-700'}">${escapeHtml(x.name)}</td>
      <td class="p-2 text-right num text-slate-900 font-bold">${fmtInt(a.production)}</td>
      <td class="p-2 text-right num text-purple-700 font-bold">${a.perHour == null ? '—' : fmtInt(a.perHour)}</td>
      <td class="p-2 text-right num text-slate-700">${fmt1(a.actualSpm)}</td>
      <td class="p-2 text-right num text-slate-400">${fmt1(a.baseSpm)}</td>
      <td class="p-2 text-right num">${a.performance == null ? '—' : fmtPct(a.performance) + '%'}</td>
      <td class="p-2 text-right num">${a.goodRate == null ? '—' : fmtPct(a.goodRate) + '%'}</td>
      <td class="p-2 text-right num ${a.defects > 0 ? 'text-rose-600 font-bold' : 'text-slate-400'}">${fmtInt(a.defects)}</td>
      <td class="p-2 text-right num text-slate-500">${fmtHm(a.runSec)}</td>
      <td class="p-2 text-right num text-slate-500">${fmtHm(a.loadSec)}</td>
    </tr>`;
  }).join('');
}

// 表の行をタップしたとき。同じ品番をもう一度押すと絞り込みを解除する
function selectPart(name) {
  state.part = (state.part === name) ? '' : name;
  const input = document.getElementById('part-input');
  if (input) input.value = state.part;
  render();
}

function escapeAttr(s) {
  return escapeHtml(s).replace(/'/g, '&#39;');
}

function renderKpi(cur, prev) {
  const naNote = '品番を選択中は出せません';
  const cards = [
    { name: '生産数', value: fmtInt(cur.production), unit: 'pcs',
      delta: ratio(cur.production, prev.production), isPct: false,
      target: state.targets.production, actual: cur.production },
    { name: '時間あたり生産数', value: cur.perHour == null ? null : fmtInt(cur.perHour), unit: 'pcs/h',
      delta: ratio(cur.perHour, prev.perHour), isPct: false,
      target: state.targets.perHour, actual: cur.perHour,
      note: '生産数 ÷ 負荷時間 ' + fmtHm(cur.loadSec)
        + (cur.isPart ? '（稼働＋段取り・調整＋異常停止）' : '（就業時間−休憩−計画停止）') },
    { name: '実績SPM', value: fmt1(cur.actualSpm), unit: 'spm',
      delta: ratio(cur.actualSpm, prev.actualSpm), isPct: false,
      foot: cur.baseSpm == null || cur.actualSpm == null
        ? '<span class="text-slate-400">基準SPMなし</span>'
        : (function () {
            const gap = Math.round((cur.actualSpm - cur.baseSpm) * 10) / 10;
            return `<span class="text-slate-500">基準 ${fmt1(cur.baseSpm)}</span> ` +
              `<span class="${gap >= 0 ? 'text-emerald-600' : 'text-amber-600'} font-black">${gap >= 0 ? '+' : ''}${gap.toFixed(1)}</span>`;
          })(),
      note: '生産数 ÷ 稼働時間 ' + fmtHm(cur.runSec) + '（段取り・調整と異常停止は除く）'
        + (cur.isPart ? '' : '／基準は品番の加重平均') },
    { name: '良品率', value: fmtPct(cur.goodRate), unit: '%',
      delta: diffPt(cur.goodRate, prev.goodRate), isPct: true,
      target: state.targets.goodRate, actual: pct(cur.goodRate) },
    { name: '時間稼働率', value: cur.availability == null ? null : fmtPct(cur.availability), unit: '%',
      delta: diffPt(cur.availability, prev.availability), isPct: true,
      target: state.targets.availability, actual: pct(cur.availability), na: cur.isPart ? naNote : '' },
    { name: '設備総合効率', value: cur.oee == null ? null : fmtPct(cur.oee), unit: '%',
      delta: diffPt(cur.oee, prev.oee), isPct: true,
      target: state.targets.oee, actual: pct(cur.oee), na: cur.isPart ? naNote : '',
      note: cur.oee == null ? '' : 'OEE＝' + fmtPct(cur.availability) + '％ × ' + fmtPct(cur.performance) + '％ × ' + fmtPct(cur.goodRate) + '％' },
  ];

  document.getElementById('kpi-row').innerHTML = cards.map(c => {
    const d = c.delta;
    let deltaHtml;
    if (c.na) deltaHtml = `<span class="text-slate-400">${escapeHtml(c.na)}</span>`;
    else if (d == null) deltaHtml = '<span class="text-slate-400">前期間のデータなし</span>';
    else deltaHtml = `<span class="${d > 0 ? 'text-emerald-600' : d < 0 ? 'text-rose-600' : 'text-slate-500'} font-black">` +
      `<svg class="ic text-[9px] mr-0.5"><use href="#i-${d > 0 ? 'arrow-up' : d < 0 ? 'arrow-down' : 'minus'}"/></svg>` +
      `${d > 0 ? '+' : ''}${d}${c.isPct ? 'pt' : '%'}</span><span class="text-slate-400"> 前期間比</span>`;

    let targetHtml = c.foot || '<span class="text-slate-400">目標未設定</span>';
    if (!c.foot && c.target != null && c.actual != null) {
      const gap = Math.round((c.actual - c.target) * 10) / 10;
      targetHtml = `<span class="text-slate-500">目標 ${c.target}${c.isPct ? '%' : ''}</span> ` +
        `<span class="${gap >= 0 ? 'text-emerald-600' : 'text-amber-600'} font-black">${gap >= 0 ? '+' : ''}${gap}</span>`;
    }

    return `<div class="kpi border border-line rounded-2xl p-3 flex flex-col gap-1">
      <p class="text-[11px] text-slate-500 font-black">${escapeHtml(c.name)}</p>
      <p class="num text-slate-900 font-black leading-none"><span class="text-[32px]">${c.value == null ? '—' : c.value}</span><span class="text-xs text-slate-500 ml-1">${c.value == null ? '' : escapeHtml(c.unit)}</span></p>
      <p class="text-[10px] flex flex-wrap gap-x-2">${deltaHtml}</p>
      <p class="text-[10px] flex flex-wrap gap-x-2 border-t border-line pt-1 mt-0.5">${targetHtml}</p>
      ${c.note ? `<p class="text-[9px] text-slate-400 num">${escapeHtml(c.note)}</p>` : ''}
    </div>`;
  }).join('');
}

function renderSub(cur, prev) {
  // 品番を選んでいるときは、就業時間から出す指標の代わりに品番の時間を出す
  const items = cur.isPart
    ? [
        { name: '稼働時間', value: fmtHm(cur.runSec), sub: 'この品番の製造にかかった時間', color: 'text-emerald-600' },
        { name: '異常停止', value: fmtHm(cur.stopSec), sub: 'この品番の製造中', color: 'text-rose-600' },
        { name: '段取り・調整', value: fmtHm(cur.moldSec), sub: 'この品番の段取り', color: 'text-amber-600' },
      ]
    : [
        { name: '残業時間', value: fmtHm(cur.overtimeSec), sub: '前期間 ' + fmtHm(prev.overtimeSec), color: 'text-amber-600' },
        { name: '異常停止', value: fmtHm(cur.stopSec), sub: cur.stopCount + ' 件', color: 'text-rose-600' },
        { name: '日報外の時間', value: fmtHm(cur.outside), sub: '就業時間 ' + fmtHm(cur.workSec) + ' のうち', color: 'text-slate-700' },
      ];
  document.getElementById('sub-row').innerHTML = items.map(i =>
    `<div class="bg-panel2 border border-line rounded-xl px-3 py-2 flex flex-col gap-0.5">
      <p class="text-[10px] text-slate-500 font-bold">${escapeHtml(i.name)}</p>
      <p class="num text-lg font-black ${i.color} leading-none">${escapeHtml(i.value)}</p>
      <p class="text-[10px] text-slate-400">${escapeHtml(i.sub)}</p>
    </div>`).join('');
}

// 品番別の積み上げに使う色。7品番目以降は「その他」にまとめる
const PART_COLORS = ['#1d68c9', '#7c3aed', '#059669', '#d97706', '#e11d48', '#0891b2', '#94a3b8'];
const TREND_PART_MAX = 6;

function setTrendMode(mode) {
  state.trendMode = mode;
  saveSettings({ trendMode: mode });
  document.querySelectorAll('[data-trend]').forEach(b => {
    b.classList.toggle('on', b.getAttribute('data-trend') === mode);
  });
  render();
}

function renderTrend(rows) {
  const buckets = {};
  rows.forEach(r => {
    const k = bucketKey(r.workDate);
    (buckets[k] = buckets[k] || []).push(r);
  });
  const keys = Object.keys(buckets).sort();
  const labels = keys.map(bucketLabel);
  if (state.trendMode === 'part') { renderTrendByPart(keys, labels, buckets, rows); return; }
  const note = document.getElementById('trend-note');
  if (note) note.classList.add('hidden');
  if (trendChart && trendChartMode !== 'total') { trendChart.destroy(); trendChart = null; }
  trendChartMode = 'total';
  const stats = keys.map(k => agg(buckets[k], state.part));
  const production = stats.map(a => a.production);
  const perHour = stats.map(a => a.perHour == null ? null : Math.round(a.perHour));
  const goodRate = stats.map(a => pct(a.goodRate));

  const data = {
    labels,
    datasets: [
      { type: 'bar', label: '生産数', data: production, backgroundColor: '#1d68c9', borderRadius: 3, yAxisID: 'y', order: 3 },
      { type: 'line', label: '時間あたり生産数', data: perHour, borderColor: '#7c3aed', backgroundColor: '#7c3aed', yAxisID: 'y2', tension: .3, pointRadius: 2, borderWidth: 2, order: 1 },
      { type: 'line', label: '良品率', data: goodRate, borderColor: '#059669', backgroundColor: '#059669', yAxisID: 'y1', tension: .3, pointRadius: 2, borderWidth: 2, order: 2 },
    ],
  };
  const options = {
    responsive: true, maintainAspectRatio: false,
    interaction: { mode: 'index', intersect: false },
    plugins: {
      legend: { labels: { color: '#475569', boxWidth: 10, font: { size: 10 } } },
      tooltip: { callbacks: { label: c =>
        c.dataset.yAxisID === 'y1' ? `${c.dataset.label}: ${c.parsed.y}%`
        : c.dataset.yAxisID === 'y2' ? `${c.dataset.label}: ${fmtInt(c.parsed.y)} pcs/h`
        : `${c.dataset.label}: ${fmtInt(c.parsed.y)} pcs` } },
    },
    scales: {
      x: { ticks: { color: '#64748b', font: { size: 10 }, maxRotation: 0, autoSkipPadding: 12 }, grid: { color: '#e7eaf0' } },
      y: { position: 'left', beginAtZero: true, ticks: { color: '#64748b', font: { size: 10 } }, grid: { color: '#e7eaf0' }, title: { display: true, text: '生産数 (pcs)', color: '#64748b', font: { size: 10 } } },
      y1: { position: 'right', min: 0, max: 100, ticks: { color: '#64748b', font: { size: 10 }, callback: v => v + '%' }, grid: { drawOnChartArea: false } },
      y2: { display: false, beginAtZero: true },
    },
  };
  if (trendChart) { trendChart.data = data; trendChart.options = options; trendChart.update(); }
  else trendChart = new Chart(document.getElementById('trend-chart'), { type: 'bar', data, options });
}

/**
 * 品番別の推移。どの日にどの品番をどれだけ作ったかを積み上げ棒で見る。
 * 品番が多いときは、生産数の多い上位6品番だけを色分けし、残りは「その他」にまとめる。
 */
function renderTrendByPart(keys, labels, buckets, rows) {
  const ranked = partStats(rows).map(x => x.name);
  const shown = state.part ? [state.part] : ranked.slice(0, TREND_PART_MAX);
  const rest = state.part ? [] : ranked.slice(TREND_PART_MAX);

  const sumPart = (rowsOfBucket, name) => rowsOfBucket.reduce(
    (s, r) => s + num(((r.parts || {})[name] || {}).production), 0);

  const datasets = shown.map((name, i) => ({
    label: name,
    data: keys.map(k => sumPart(buckets[k], name)),
    backgroundColor: PART_COLORS[i % PART_COLORS.length],
    borderRadius: 2, stack: 'p',
  }));
  if (rest.length) {
    datasets.push({
      label: 'その他 ' + rest.length + '品番',
      data: keys.map(k => rest.reduce((s, name) => s + sumPart(buckets[k], name), 0)),
      backgroundColor: '#cbd5e1', borderRadius: 2, stack: 'p',
    });
  }

  const data = { labels, datasets };
  const options = {
    responsive: true, maintainAspectRatio: false,
    interaction: { mode: 'index', intersect: false },
    plugins: {
      legend: { labels: { color: '#475569', boxWidth: 10, font: { size: 10 } } },
      tooltip: {
        callbacks: {
          label: c => `${c.dataset.label}: ${fmtInt(c.parsed.y)} pcs`,
          footer: items => '合計 ' + fmtInt(items.reduce((s, i) => s + num(i.parsed.y), 0)) + ' pcs',
        },
      },
    },
    scales: {
      x: { stacked: true, ticks: { color: '#64748b', font: { size: 10 }, maxRotation: 0, autoSkipPadding: 12 }, grid: { color: '#e7eaf0' } },
      y: { stacked: true, beginAtZero: true, ticks: { color: '#64748b', font: { size: 10 } }, grid: { color: '#e7eaf0' }, title: { display: true, text: '生産数 (pcs)', color: '#64748b', font: { size: 10 } } },
    },
  };

  const note = document.getElementById('trend-note');
  if (note) {
    note.classList.remove('hidden');
    note.innerText = state.part
      ? '品番「' + state.part + '」で絞り込み中のため、この品番だけを表示しています。'
      : (rest.length
          ? '生産数の多い上位' + TREND_PART_MAX + '品番を色分けし、残り' + rest.length + '品番は「その他」にまとめています。'
          : '期間内に実績のある品番をすべて色分けしています。');
  }

  if (trendChart && trendChartMode !== 'part') { trendChart.destroy(); trendChart = null; }
  trendChartMode = 'part';
  if (trendChart) { trendChart.data = data; trendChart.options = options; trendChart.update(); }
  else trendChart = new Chart(document.getElementById('trend-chart'), { type: 'bar', data, options });
}

function renderBreakdown(cur) {
  // 品番を選んでいるときは、品番に割り当てられる3つだけを出す
  const parts = cur.isPart ? TIME_PARTS.filter(p => ['runSec', 'moldSec', 'stopSec'].includes(p.key)) : TIME_PARTS;
  const valueOf = p => p.key === 'outside' ? num(cur.outside) : num(cur[p.key]);
  const total = parts.reduce((s, p) => s + valueOf(p), 0);

  const data = {
    labels: [cur.isPart ? 'この品番の時間' : '就業時間'],
    datasets: parts.map(p => ({ label: p.name, data: [valueOf(p) / 3600], backgroundColor: p.color, borderWidth: 0 })),
  };
  const options = {
    indexAxis: 'y', responsive: true, maintainAspectRatio: false,
    plugins: {
      legend: { display: false },
      tooltip: { callbacks: { label: c => `${c.dataset.label}: ${c.parsed.x.toFixed(1)} 時間` } },
    },
    scales: {
      x: { stacked: true, beginAtZero: true, ticks: { color: '#64748b', font: { size: 10 }, callback: v => v + 'h' }, grid: { color: '#e7eaf0' } },
      y: { stacked: true, ticks: { color: '#64748b', font: { size: 10 } }, grid: { display: false } },
    },
  };
  if (breakdownChart) { breakdownChart.data = data; breakdownChart.options = options; breakdownChart.update(); }
  else breakdownChart = new Chart(document.getElementById('breakdown-chart'), { type: 'bar', data, options });

  document.getElementById('breakdown-legend').innerHTML = parts.map(p => {
    const sec = valueOf(p);
    const share = total > 0 ? Math.round(sec / total * 1000) / 10 : 0;
    return `<div class="flex items-center gap-1.5">
      <span class="w-2.5 h-2.5 rounded-sm shrink-0" style="background:${p.color}"></span>
      <span class="text-slate-500">${escapeHtml(p.name)}</span>
      <span class="num text-slate-800 font-bold ml-auto">${fmtHm(sec)}</span>
      <span class="num text-slate-400 w-10 text-right">${share}%</span>
    </div>`;
  }).join('');
}

function renderEquipmentTable() {
  const tbody = document.getElementById('equipment-table');
  const names = uniq(state.rows.map(r => r.equipment)).sort();
  if (names.length === 0) {
    tbody.innerHTML = '<tr><td colspan="7" class="p-4 text-center text-slate-500">データがありません</td></tr>';
    return;
  }
  tbody.innerHTML = names.map(name => {
    const a = agg(rowsIn(state.from, state.to, name), state.part);
    return `<tr class="row-hover">
      <td class="p-2 text-sky-700 font-bold">${escapeHtml(name)}</td>
      <td class="p-2 text-right num text-slate-900 font-bold">${fmtInt(a.production)}</td>
      <td class="p-2 text-right num text-purple-700 font-bold">${a.perHour == null ? '—' : fmtInt(a.perHour)}</td>
      <td class="p-2 text-right num text-slate-700">${fmt1(a.actualSpm)}</td>
      <td class="p-2 text-right num">${a.goodRate == null ? '—' : fmtPct(a.goodRate) + '%'}</td>
      <td class="p-2 text-right num">${a.availability == null ? '—' : fmtPct(a.availability) + '%'}</td>
      <td class="p-2 text-right num text-emerald-600 font-bold">${a.oee == null ? '—' : fmtPct(a.oee) + '%'}</td>
    </tr>`;
  }).join('');
}

function renderTopLists(rows) {
  // 異常停止の理由（品番ごとには分けられないため、設備・期間の全体）
  const reasons = {};
  rows.forEach(r => {
    const map = r.stopReasons || {};
    Object.keys(map).forEach(k => {
      const v = map[k] || {};
      reasons[k] = reasons[k] || { count: 0, sec: 0 };
      reasons[k].count += num(v.count);
      reasons[k].sec += num(v.sec);
    });
  });
  const topReasons = Object.keys(reasons).map(k => ({ name: k, count: reasons[k].count, sec: reasons[k].sec }))
    .sort((a, b) => b.sec - a.sec).slice(0, 3);
  const maxSec = topReasons.length ? topReasons[0].sec : 1;
  document.getElementById('reason-title').innerText =
    '異常停止の理由（上位3件）' + (state.part ? '／品番によらず設備全体' : '');
  document.getElementById('top-reasons').innerHTML = topReasons.length === 0
    ? '<p class="text-[11px] text-slate-400">この期間の異常停止はありません</p>'
    : topReasons.map(r => bar(r.name, fmtHm(r.sec) + '／' + r.count + '件', r.sec / maxSec, '#e11d48')).join('');

  // 品番別の不良数
  const parts = {};
  rows.forEach(r => {
    const map = r.parts || {};
    Object.keys(map).forEach(k => {
      if (state.part && k !== state.part) return;
      parts[k] = (parts[k] || 0) + num((map[k] || {}).defects);
    });
  });
  const topParts = Object.keys(parts).map(k => ({ name: k, defects: parts[k] }))
    .filter(p => p.defects > 0).sort((a, b) => b.defects - a.defects).slice(0, 3);
  const maxDef = topParts.length ? topParts[0].defects : 1;
  document.getElementById('top-parts').innerHTML = topParts.length === 0
    ? '<p class="text-[11px] text-slate-400">この期間の不良はありません</p>'
    : topParts.map(p => bar(p.name, p.defects + ' pcs', p.defects / maxDef, '#d97706')).join('');
}

function bar(name, value, share, color) {
  return `<div>
    <div class="flex justify-between text-[11px] mb-0.5">
      <span class="text-slate-700 font-bold truncate">${escapeHtml(name)}</span>
      <span class="num text-slate-500 shrink-0 ml-2">${escapeHtml(value)}</span>
    </div>
    <div class="h-1.5 rounded-full bg-slate-200 overflow-hidden">
      <div class="h-full rounded-full" style="width:${Math.max(4, share * 100)}%;background:${color}"></div>
    </div>
  </div>`;
}

/* ==========================================================
   表示用の整形
   ========================================================== */
function num(v) { return Number(v) || 0; }
function uniq(arr) { return arr.filter((v, i) => v && arr.indexOf(v) === i); }
function pct(v) { return v == null ? null : Math.round(v * 1000) / 10; }
function fmtPct(v) { return v == null ? '—' : (Math.round(v * 1000) / 10).toFixed(1); }
function fmt1(v) { return v == null ? '—' : (Math.round(v * 10) / 10).toFixed(1); }
function fmtInt(v) { return v == null ? '—' : Math.round(v).toLocaleString('ja-JP'); }
function fmtHm(sec) {
  sec = Math.max(0, Math.round(num(sec)));
  const h = Math.floor(sec / 3600), m = Math.floor((sec % 3600) / 60);
  return h > 0 ? h + '時間' + pad2(m) + '分' : m + '分';
}
function ratio(cur, prev) {
  if (!prev) return null;
  return Math.round((cur - prev) / prev * 1000) / 10;
}
function diffPt(cur, prev) {
  if (cur == null || prev == null) return null;
  return Math.round((cur - prev) * 1000) / 10;
}
function escapeHtml(s) {
  return String(s == null ? '' : s).replace(/[&<>"']/g, c =>
    ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' })[c]);
}

/* ==========================================================
   サンプルデータ（クラウド未接続時に画面を確認するため）
   実データに切り替わればこの関数は使われない
   ========================================================== */
function loadDemoData() {
  const rand = mulberry32(20261114);
  const equipments = ['1軸100tプレス', '2軸200tプレス'];
  const reasonList = ['材料待ち', '設備トラブル', '品質確認・不良対応', '段取り替え', '人員不足・応援待ち'];
  // 設備ごとに流す品番を変えておく（品番の候補が設備で絞られることを確認できる）
  const partsByEquipment = [['SP-200', 'SP-210', 'SP-225'], ['SP-305', 'SP-412', 'SP-430']];
  const rows = [];
  const today = new Date();

  for (let back = 119; back >= 0; back--) {
    const d = addDays(today, -back);
    if (d.getDay() === 0) continue;                    // 日曜は稼働なし
    if (d.getDay() === 6 && rand() < 0.7) continue;    // 土曜はたまに稼働

    equipments.forEach((equipment, ei) => {
      const baseSpm = ei === 0 ? 15 : 12;
      // 就業時間は9時間ちょっと（始業8:00〜終業17:55前後から、規定休憩40分を除いた実働）
      const workSec = Math.round(32400 + rand() * 2400);           // 9時間00分〜9時間40分
      const moldSec = Math.round((1 + rand() * 3) * 900);          // 段取り・調整 15〜60分
      const breakSec = Math.round(rand() * 1200);                  // 計画停止（昼休み以外）0〜20分
      const stopCount = rand() < 0.45 ? Math.ceil(rand() * 3) : 0; // 異常停止の件数
      const stopSec = stopCount ? Math.round(stopCount * (300 + rand() * 900)) : 0;
      const outside = Math.round(600 + rand() * 1800);             // 日報に現れない時間 10〜40分
      const runSec = Math.max(3600, workSec - moldSec - breakSec - stopSec - outside);

      const effSpm = baseSpm * (0.82 + rand() * 0.16);             // 実際のペース
      const defectRate = 0.002 + rand() * 0.016;

      // その日に流した品番（1〜2品番）へ、時間と生産数を割り振る
      const pool = partsByEquipment[ei];
      const picks = [pool[Math.floor(rand() * pool.length)]];
      if (rand() < 0.45) {
        const second = pool[Math.floor(rand() * pool.length)];
        if (second !== picks[0]) picks.push(second);
      }
      const shares = picks.length === 1 ? [1] : (function () { const w = 0.35 + rand() * 0.3; return [w, 1 - w]; })();

      const parts = {};
      let production = 0, defects = 0, theoreticalSec = 0;
      picks.forEach(function (name, i) {
        const w = shares[i];
        const pRun = Math.round(runSec * w);
        const pProd = Math.round(pRun / 60 * effSpm);
        const pDef = Math.round(pProd * defectRate);
        const pTheo = Math.round(pProd * 60 / baseSpm);
        parts[name] = {
          production: pProd, defects: pDef,
          runSec: pRun, moldSec: Math.round(moldSec * w), stopSec: Math.round(stopSec * w),
          theoreticalSec: pTheo,
        };
        production += pProd; defects += pDef; theoreticalSec += pTheo;
      });

      const stopReasons = {};
      for (let i = 0; i < stopCount; i++) {
        const name = reasonList[Math.floor(rand() * reasonList.length)];
        stopReasons[name] = stopReasons[name] || { count: 0, sec: 0 };
        stopReasons[name].count += 1;
        stopReasons[name].sec += Math.round(stopSec / stopCount);
      }
      rows.push({
        workDate: ymd(d), equipment,
        production, defects, runSec, moldSec, breakSec, stopSec, stopCount,
        theoreticalSec, workSec,
        overtimeSec: Math.max(0, workSec - 30000),  // 所定 8時間20分（日勤 8:00-17:00 − 休憩40分）
        earlySec: 0,
        estimated: rand() < 0.05,
        stopReasons, parts,
      });
    });
  }

  state.rows = rows;
  // 目標値のサンプル。実運用では「目標値マスタ」シートから受け取る
  state.targets = { goodRate: 99.0, availability: 75.0, oee: 60.0 };
}

// 毎回同じサンプルになるよう、乱数は種から作る
function mulberry32(a) {
  return function () {
    a |= 0; a = a + 0x6D2B79F5 | 0;
    let t = Math.imul(a ^ a >>> 15, 1 | a);
    t = t + Math.imul(t ^ t >>> 7, 61 | t) ^ t;
    return ((t ^ t >>> 14) >>> 0) / 4294967296;
  };
}
