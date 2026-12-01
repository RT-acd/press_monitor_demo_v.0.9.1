/* ==========================================================
   PRESS MONITOR — 就業時間（始業・終業）
   ・ヘッダーの「始業」ボタン → 勤務区分を選んで始業を記録 → 同じ位置が「終業」ボタンに変わる
   ・始業時刻／勤務区分は後から修正できる（「就業中 hh:mm〜」をタップ）
   ・製造中（製造開始〜製造終了の間）は終業できない
   ・就業中は設備を切り替えられない（updateEquipmentLock が参照）
   ・就業中データはブラウザ更新しても残る（localStorage）。終業の押し忘れは次回起動時に補正を確認する
   ・終業すると 就業時間／所定／残業／早出 を計算して、クラウド（就業時間データ）へ送る
   ========================================================== */

let workSession = null;      // 就業中（始業済み・終業前）のデータ。無ければ null
let sessionHistory = [];     // 終業済みの就業データ（クラウド未送信の再送用）
let sessionModalMode = 'start';   // 'start' | 'edit'
let sessionModalShift = '';       // モーダルで選択中の勤務区分名
let endModalMode = 'end';         // 'end' | 'forgot'
let pendingMfgAfterSession = false; // 「製造開始」→始業確認→（始業後に）製造開始を続行する印
let cancelArmed = false;

/* ---------- 時刻ユーティリティ ---------- */
function pad2(n) { return String(n).padStart(2, '0'); }
function fmtHm(d) { return pad2(d.getHours()) + ':' + pad2(d.getMinutes()); }
function fmtDateSlash(d) { return d.getFullYear() + '/' + pad2(d.getMonth() + 1) + '/' + pad2(d.getDate()); }
function fmtDateTimeSlash(d) { return fmtDateSlash(d) + ' ' + fmtHm(d) + ':' + pad2(d.getSeconds()); }
function toLocalInput(d) { return d.getFullYear() + '-' + pad2(d.getMonth() + 1) + '-' + pad2(d.getDate()) + 'T' + fmtHm(d); }
function hmToMin(hm) {
  const m = String(hm || '').match(/^(\d{1,2}):(\d{2})/);
  return m ? parseInt(m[1]) * 60 + parseInt(m[2]) : null;
}
function atMinutes(baseDate, dayOffset, minutes) {
  const d = new Date(baseDate.getFullYear(), baseDate.getMonth(), baseDate.getDate() + dayOffset, 0, 0, 0, 0);
  d.setMinutes(minutes);
  return d;
}
function fmtDuration(sec) {
  sec = Math.max(0, Math.round(sec));
  const h = Math.floor(sec / 3600), m = Math.floor((sec % 3600) / 60);
  return h + '時間' + pad2(m) + '分';
}

/**
 * 勤務区分の休憩リストを取り出す（v0.9）。
 * 休憩は勤務区分ごとに複数ある（例：10:00-10:10／12:00-12:40／14:50-15:00）。
 * 旧形式（breakStart / breakEnd が1本だけ）のデータもそのまま扱えるようにしている。
 */
function shiftBreakList(t) {
  if (!t) return [];
  if (Array.isArray(t.breaks) && t.breaks.length) return t.breaks;
  if (t.breakStart && t.breakEnd) return [{ start: t.breakStart, end: t.breakEnd }];
  return [];
}
function shiftOvertimeBreakList(t) {
  return (t && Array.isArray(t.overtimeBreaks)) ? t.overtimeBreaks : [];
}
/** 「10:00-10:10」形式の文字列から {start,end} の配列を作る（マスタの文字列を読むとき用） */
function parseBreakListText(v) {
  const text = String(v == null ? '' : v).trim();
  if (!text) return [];
  return text.split(/[,、\n]/).map(part => {
    const m = String(part).replace(/：/g, ':').replace(/[〜～]/g, '-').match(/(\d{1,2}):(\d{2})\s*-\s*(\d{1,2}):(\d{2})/);
    return m ? { start: pad2(m[1]) + ':' + m[2], end: pad2(m[3]) + ':' + m[4] } : null;
  }).filter(x => x);
}
/** 休憩の合計（分） */
function breakListMinutes(list) {
  return (list || []).reduce((sum, b) => {
    const bs = hmToMin(b.start), be = hmToMin(b.end);
    if (bs == null || be == null) return sum;
    return sum + (be > bs ? be - bs : be + 1440 - bs);
  }, 0);
}
/** 休憩リストの表示用テキスト（例：10:00-10:10／12:00-12:40） */
function breakListText(list) {
  return (list || []).map(b => b.start + '-' + b.end).join('／');
}

/* ---------- 勤務区分 ---------- */
function getShiftTypes() {
  return (Array.isArray(masters.shiftTypes) && masters.shiftTypes.length > 0) ? masters.shiftTypes : DEFAULT_MASTERS.shiftTypes;
}
function findShiftType(name) {
  return getShiftTypes().find(t => t.name === name) || null;
}
// 現在時刻に一番近い定時始業の勤務区分を初期選択にする（0:00をまたぐ差も考慮）
function suggestShiftName(now) {
  const nowMin = now.getHours() * 60 + now.getMinutes();
  let best = null, bestDiff = Infinity;
  getShiftTypes().forEach(t => {
    const sm = hmToMin(t.start);
    if (sm == null) return;
    const raw = Math.abs(nowMin - sm);
    const diff = Math.min(raw, 1440 - raw);
    if (diff < bestDiff) { bestDiff = diff; best = t.name; }
  });
  return best || (getShiftTypes()[0] && getShiftTypes()[0].name) || '';
}

/* 就業の定時（スナップショット）から、実際の日時に直した定時始業／終業／休憩を求める。
   定時始業は「始業時刻に一番近い日」に置く（夜勤で0:00をまたいでも、早出・遅れが正しく出る） */
function plannedDates(sess) {
  return plannedDatesOf(new Date(sess.start), sess);
}

/**
 * 勤務区分（start/end/breaks を持つもの）を、実際の日時の区間に直す。
 * baseDate は「その勤務のだいたいの基準日時」。定時始業はこれに一番近い日に置く。
 */
function plannedDatesOf(baseDate, shiftLike) {
  const sess = shiftLike;
  const start = baseDate;
  const sm = hmToMin(sess.plannedStart != null ? sess.plannedStart : sess.start);
  const em = hmToMin(sess.plannedEnd != null ? sess.plannedEnd : sess.end);
  if (sm == null || em == null) return null;
  let ps = null;
  [-1, 0, 1].forEach(off => {
    const c = atMinutes(start, off, sm);
    if (!ps || Math.abs(c - start) < Math.abs(ps - start)) ps = c;
  });
  const pe = new Date(ps.getTime() + ((em > sm ? em - sm : em + 1440 - sm) * 60000));
  // 休憩（複数可）を実際の日時に直す。定時始業より前の時刻は翌日側として扱う
  const toWindows = (list) => (list || []).map(b => {
    const bsm2 = hmToMin(b.start), bem2 = hmToMin(b.end);
    if (bsm2 == null || bem2 == null || bsm2 === bem2) return null;
    const bOff = bsm2 >= sm ? 0 : 1;
    const s2 = atMinutes(ps, bOff, bsm2);
    const e2 = new Date(s2.getTime() + ((bem2 > bsm2 ? bem2 - bsm2 : bem2 + 1440 - bsm2) * 60000));
    return { bs: s2, be: e2 };
  }).filter(x => x);

  const breaks = toWindows(shiftBreakList(sess));
  const overtimeBreaks = toWindows(shiftOvertimeBreakList(sess));
  // 従来コード互換（最初の休憩）
  const first = breaks[0] || null;
  return { ps, pe, bs: first ? first.bs : null, be: first ? first.be : null, breaks, overtimeBreaks };
}

/**
 * この就業（ライン）で動いている勤務区分の一覧。
 * 早番＝就業に記録した勤務区分、遅番＝あとから設定した勤務区分（lateShift）。
 */
function sessionShiftList(sess) {
  if (!sess) return [];
  const list = [{
    slot: '早番',
    plannedStart: sess.plannedStart, plannedEnd: sess.plannedEnd,
    breaks: sess.breaks, overtimeBreaks: sess.overtimeBreaks,
    name: sess.shiftType,
  }];
  if (sess.lateShift && sess.lateShift.start && sess.lateShift.end) {
    list.push({
      slot: '遅番',
      plannedStart: sess.lateShift.start, plannedEnd: sess.lateShift.end,
      breaks: sess.lateShift.breaks, overtimeBreaks: sess.lateShift.overtimeBreaks,
      name: sess.lateShift.name,
    });
  }
  return list;
}

/**
 * ラインとしての休憩時間帯を求める（v0.9）。
 * 1人が休憩していても、同じラインで別の直の作業員が動いていればラインは稼働している。
 * そのため「その時刻に勤務中の直が、全員休憩している」区間だけをラインの休憩として返す。
 *
 * 例：早番9:00入り（10:00-10:20休憩）＋遅番10:00入り → 10:00-10:20は遅番が稼働中なので休憩にしない。
 */
function lineBreakWindows(sess, endBound) {
  const shifts = sessionShiftList(sess);
  if (!shifts.length) return [];
  const base = new Date(sess.start);
  const limit = endBound || new Date();

  const info = shifts.map(sh => {
    const pd = plannedDatesOf(base, sh);
    if (!pd) return null;
    const present = { from: pd.ps, to: new Date(Math.max(pd.pe.getTime(), limit.getTime())) };
    const breaks = (pd.breaks || []).concat(pd.overtimeBreaks || []);
    return { present, breaks };
  }).filter(x => x);
  if (!info.length) return [];

  // 区間の切れ目（勤務の開始・終了、休憩の開始・終了）を集めて、間の状態を調べる
  const points = [];
  info.forEach(s => {
    points.push(s.present.from.getTime(), s.present.to.getTime());
    s.breaks.forEach(b => points.push(b.bs.getTime(), b.be.getTime()));
  });
  const sorted = [...new Set(points)].sort((a, b) => a - b);

  const out = [];
  for (let i = 0; i < sorted.length - 1; i++) {
    const a = sorted[i], b = sorted[i + 1];
    if (b <= a) continue;
    const mid = (a + b) / 2;
    const working = info.filter(s => mid >= s.present.from.getTime() && mid < s.present.to.getTime());
    if (!working.length) continue; // 誰も勤務していない時間帯はラインの休憩とはしない
    const allOnBreak = working.every(s => s.breaks.some(br => mid >= br.bs.getTime() && mid < br.be.getTime()));
    if (!allOnBreak) continue;
    const last = out[out.length - 1];
    if (last && last.be.getTime() === a) last.be = new Date(b); // 連続していればつなげる
    else out.push({ bs: new Date(a), be: new Date(b) });
  }
  return out;
}

function computeSessionMetrics(sess, endDate) {
  const start = new Date(sess.start);
  const pd = plannedDates(sess);
  const rawSec = Math.max(0, (endDate - start) / 1000);
  let breakOverlapSec = 0, plannedSec = 0, overtimeSec = 0, earlySec = 0, breakMin = 0;
  if (pd) {
    // 所定時間の計算に使う規定休憩（この勤務区分の規定休憩の合計）
    (pd.breaks || []).forEach(w => { breakMin += Math.round((w.be - w.bs) / 60000); });
    // 実際に差し引く休憩は「ラインとしての休憩」。
    // 他の直が動いていた時間帯は、誰かが休憩していてもラインは稼働しているため差し引かない。
    lineBreakWindows(sess, endDate).forEach(w => {
      breakOverlapSec += Math.max(0, (Math.min(endDate, w.be) - Math.max(start, w.bs)) / 1000);
    });
    plannedSec = Math.max(0, (pd.pe - pd.ps) / 1000 - breakMin * 60);
    overtimeSec = Math.max(0, (endDate - pd.pe) / 1000);
    earlySec = Math.max(0, (pd.ps - start) / 1000);
  }
  return {
    workSec: Math.round(Math.max(0, rawSec - breakOverlapSec)),
    plannedSec: Math.round(plannedSec),
    overtimeSec: Math.round(overtimeSec),
    earlySec: Math.round(earlySec),
    breakMin,
  };
}

/* ---------- 永続化 ---------- */
function persistWorkSession() {
  try {
    if (workSession) localStorage.setItem(STORAGE.WORK_SESSION, JSON.stringify(workSession));
    else localStorage.removeItem(STORAGE.WORK_SESSION);
  } catch (e) {}
}
function persistSessionHistory() {
  try { localStorage.setItem(STORAGE.SESSION_HISTORY, JSON.stringify(sessionHistory)); } catch (e) {}
}
function restoreWorkSession() {
  try {
    const raw = localStorage.getItem(STORAGE.WORK_SESSION);
    if (raw) {
      const s = JSON.parse(raw);
      if (s && s.id && s.start) workSession = s;
    }
  } catch (e) {}
  try {
    const raw = localStorage.getItem(STORAGE.SESSION_HISTORY);
    if (raw) sessionHistory = JSON.parse(raw) || [];
  } catch (e) {}
  if (workSession && workSession.equipment && getEquipmentList().includes(workSession.equipment)) {
    setEquipment(workSession.equipment, true);
  }
  renderSessionUI();
}

/* ---------- ヘッダー表示 ---------- */
function renderSessionUI() {
  const btn = document.getElementById('session-btn');
  const label = document.getElementById('session-label');
  const labelText = document.getElementById('session-label-text');
  if (!btn) return;
  if (workSession) {
    const st = new Date(workSession.start);
    const sameDay = fmtDateSlash(st) === fmtDateSlash(new Date());
    // v0.9：勤務区分は作業員欄の「早番／遅番」に表示するため、ヘッダーは始業時刻だけにする
    labelText.innerText = '就業中 '
      + (sameDay ? '' : (st.getMonth() + 1) + '/' + st.getDate() + ' ') + fmtHm(st) + '〜';
    label.classList.remove('hidden'); label.classList.add('flex');
    label.title = '始業時刻・勤務区分を修正（' + workSession.shiftType + '）';
    btn.className = 'session-btn-end px-2.5 py-1 rounded-lg text-[11px] font-black bg-rose-600 hover:bg-rose-500 text-white border border-rose-400/60 active:scale-95 transition-all whitespace-nowrap';
    btn.innerHTML = '<i class="fa-solid fa-flag-checkered mr-1"></i>終業';
  } else {
    label.classList.add('hidden'); label.classList.remove('flex');
    btn.className = 'session-btn-start px-2.5 py-1 rounded-lg text-[11px] font-black bg-emerald-600 hover:bg-emerald-500 text-white border border-emerald-400/60 active:scale-95 transition-all whitespace-nowrap';
    btn.innerHTML = '<i class="fa-solid fa-sun mr-1"></i>始業';
  }
  renderLateShiftChip();
  updateEquipmentLock();
  if (typeof updateNextBreakLabel === 'function') updateNextBreakLabel();
}

/**
 * 作業員の行にある「早番／遅番」ボタンの表示を更新する。
 * ここから、その直の勤務区分（勤務時間と休憩）を設定できる。
 */
function renderLateShiftChip() {
  const early = document.getElementById('early-shift-badge-text');
  if (early) {
    if (!workSession) early.innerText = '未設定';
    else early.innerText = (workSession.shiftCustom ? 'その他' : workSession.shiftType) + ' ' + (workSession.plannedStart || '') + '〜' + (workSession.plannedEnd || '');
  }
  const late = document.getElementById('late-shift-badge-text');
  if (late) {
    const ls = workSession && workSession.lateShift;
    late.innerText = ls ? ((ls.custom ? 'その他' : ls.name) + ' ' + ls.start + '〜' + ls.end) : '未設定';
  }
}

/** 作業員の行の「早番／遅番」ボタンから勤務区分を設定する */
function openShiftForSlot(slot) {
  if (slot === 'late') {
    if (!workSession) { showToast('先に早番の勤務区分（始業）を記録してください', true); return; }
    openLateShiftModal();
    return;
  }
  if (workSession) openSessionEditModal();
  else openSessionModal('start');
}

function onSessionButton() {
  if (!workSession) { openSessionModal('start'); return; }
  if (state.isShiftActive) { showModal('session-block-modal'); return; }
  openSessionEndModal('end');
}

/* ---------- 始業／始業修正モーダル ---------- */
const CUSTOM_SHIFT_KEY = '__custom__';

/**
 * 勤務区分の一覧（縦1列）。入り・出の時刻だけを並べる。
 * 休憩時間はここでは出さない（区分ごとに違うため、選んだあとヘッダーの「次の休憩」で確認する）。
 * 最後に「その他（手入力）」を置き、一覧に無い勤務時間と休憩を直接入力できるようにしている。
 */
function renderSessionShiftButtons() {
  const wrap = document.getElementById('session-shift-list');
  const row = (key, label, time, on) => `
    <button type="button" data-shift="${escapeHtml(key)}" onclick="selectSessionShift(this.dataset.shift)"
      class="${on ? 'border-emerald-400 bg-emerald-500/15' : 'border-line bg-panel2'} border-2 rounded-xl py-2 px-3 flex items-center justify-between gap-3 active:scale-[0.99] transition-all w-full">
      <span class="text-sm font-black ${on ? 'text-emerald-300' : 'text-slate-200'}">${escapeHtml(label)}</span>
      <span class="text-sm font-mono font-bold ${on ? 'text-emerald-300' : 'text-slate-400'}">${escapeHtml(time)}</span>
    </button>`;

  wrap.innerHTML = getShiftTypes()
    .map(t => row(t.name, t.name, `${t.start} 〜 ${t.end}`, t.name === sessionModalShift))
    .join('') + row(CUSTOM_SHIFT_KEY, 'その他（手入力）', '時間を入力', sessionModalShift === CUSTOM_SHIFT_KEY);

  const box = document.getElementById('session-custom-box');
  if (box) box.classList.toggle('hidden', sessionModalShift !== CUSTOM_SHIFT_KEY);
}
function selectSessionShift(name) { sessionModalShift = name; renderSessionShiftButtons(); }

/** 「その他（手入力）」の入力内容から勤務区分オブジェクトを作る */
function buildCustomShift() {
  const st = normalizeHmText(document.getElementById('session-custom-start').value);
  const en = normalizeHmText(document.getElementById('session-custom-end').value);
  if (!st || !en) return null;
  const breaks = parseBreakListText(document.getElementById('session-custom-breaks').value);
  return { name: 'その他 ' + st + '〜' + en, start: st, end: en,
    breakStart: breaks[0] ? breaks[0].start : '', breakEnd: breaks[0] ? breaks[0].end : '',
    breaks: breaks, overtimeBreaks: [] };
}
function normalizeHmText(v) {
  const m = String(v || '').trim().replace(/：/g, ':').match(/^(\d{1,2}):?(\d{2})$/);
  return m ? pad2(m[1]) + ':' + m[2] : '';
}

function openSessionModal(mode, focusTime) {
  sessionModalMode = mode;
  cancelArmed = false;
  const now = new Date();
  const isEdit = mode === 'edit' && workSession;
  document.getElementById('session-modal-title').innerText = isEdit ? '始業の修正' : '始業を記録';
  document.getElementById('session-ok-btn').innerText = isEdit ? '修正する' : '始業する';
  document.getElementById('session-shift-help').innerText = '勤務区分（現在時刻から自動で選択しています。違う場合は選び直してください）';
  document.getElementById('session-time-label').classList.remove('hidden');
  document.getElementById('session-time-input').classList.remove('hidden');
  document.getElementById('session-time-input').value = toLocalInput(isEdit ? new Date(workSession.start) : now);
  const isCustom = isEdit && workSession.shiftCustom;
  sessionModalShift = isCustom ? CUSTOM_SHIFT_KEY : (isEdit ? workSession.shiftType : suggestShiftName(now));
  document.getElementById('session-custom-start').value = isCustom ? workSession.plannedStart : '';
  document.getElementById('session-custom-end').value = isCustom ? workSession.plannedEnd : '';
  document.getElementById('session-custom-breaks').value = isCustom ? breakListText(workSession.breaks || []).replace(/／/g, ',') : '';
  document.getElementById('session-error').innerText = '';
  const cancelBtn = document.getElementById('session-cancel-record-btn');
  cancelBtn.classList.toggle('hidden', !isEdit);
  cancelBtn.innerHTML = '<i class="fa-solid fa-trash-can mr-1"></i>この始業を取り消す';
  renderSessionShiftButtons();
  showModal('session-modal');
  if (focusTime) { try { document.getElementById('session-time-input').focus(); } catch (e) {} }
}
function openSessionEditModal() { if (workSession) openSessionModal('edit'); }

/** 遅番の勤務区分を設定する（同じラインで2直が動く場合に使う） */
function openLateShiftModal() {
  if (!workSession) { showToast('先に始業を記録してください', true); return; }
  sessionModalMode = 'late';
  cancelArmed = false;
  const cur = workSession.lateShift;
  sessionModalShift = cur ? (cur.custom ? CUSTOM_SHIFT_KEY : cur.name) : suggestShiftName(new Date());
  document.getElementById('session-modal-title').innerText = '遅番の勤務区分';
  document.getElementById('session-shift-help').innerText = '遅番の勤務区分を選ぶと、その休憩も計算に入ります（両方の直が休憩している時間だけ、ラインの休憩になります）';
  document.getElementById('session-ok-btn').innerText = '設定する';
  document.getElementById('session-custom-start').value = cur && cur.custom ? cur.start : '';
  document.getElementById('session-custom-end').value = cur && cur.custom ? cur.end : '';
  document.getElementById('session-custom-breaks').value = cur && cur.custom ? breakListText(cur.breaks || []).replace(/／/g, ',') : '';
  document.getElementById('session-error').innerText = '';
  document.getElementById('session-time-label').classList.add('hidden');
  document.getElementById('session-time-input').classList.add('hidden');
  const cancelBtn = document.getElementById('session-cancel-record-btn');
  cancelBtn.classList.toggle('hidden', !cur);
  cancelBtn.innerHTML = '<i class="fa-solid fa-xmark mr-1"></i>遅番の設定を外す';
  renderSessionShiftButtons();
  showModal('session-modal');
}

function confirmLateShift() {
  let t;
  if (sessionModalShift === CUSTOM_SHIFT_KEY) {
    t = buildCustomShift();
    if (!t) { sessionError('「その他」の始業・終業の時刻を入力してください（例 17:00）'); return; }
    t.custom = true;
  } else {
    t = findShiftType(sessionModalShift);
  }
  if (!t) { sessionError('勤務区分を選んでください'); return; }
  workSession.lateShift = {
    name: t.name, start: t.start, end: t.end, custom: !!t.custom,
    breaks: shiftBreakList(t).map(b => ({ start: b.start, end: b.end })),
    overtimeBreaks: shiftOvertimeBreakList(t).map(b => ({ start: b.start, end: b.end })),
  };
  persistWorkSession();
  renderSessionUI();
  hideModal('session-modal');
  showToast('遅番の勤務区分を設定しました（' + t.name + '）');
}

function clearLateShift() {
  if (!workSession) return;
  workSession.lateShift = null;
  persistWorkSession();
  renderSessionUI();
  hideModal('session-modal');
  showToast('遅番の設定を外しました');
}
function closeSessionModal() {
  hideModal('session-modal');
  pendingMfgAfterSession = false; // 始業せずに閉じた場合は、製造開始も行わない
}

function sessionError(msg) { document.getElementById('session-error').innerText = msg; }

function confirmSessionModal() {
  if (sessionModalMode === 'late') { confirmLateShift(); return; }
  let t;
  if (sessionModalShift === CUSTOM_SHIFT_KEY) {
    t = buildCustomShift();
    if (!t) { sessionError('「その他」の始業・終業の時刻を入力してください（例 09:00）'); return; }
  } else {
    t = findShiftType(sessionModalShift);
  }
  if (!t) { sessionError('勤務区分を選んでください'); return; }
  const v = document.getElementById('session-time-input').value;
  const d = v ? new Date(v) : null;
  if (!d || isNaN(d)) { sessionError('始業時刻を入力してください'); return; }
  if (d.getTime() > Date.now() + 60000) { sessionError('始業時刻が未来になっています'); return; }

  if (sessionModalMode === 'edit' && workSession) {
    workSession.start = d.toISOString();
    if (workSession.shiftType !== t.name) applyShiftSnapshot(workSession, t);
    persistWorkSession();
    renderSessionUI();
    hideModal('session-modal');
    showToast('始業を修正しました（' + workSession.shiftType + ' ' + fmtHm(d) + '〜）');
    return;
  }
  hideModal('session-modal');
  beginSession(d, t);
}

function applyShiftSnapshot(sess, t) {
  sess.shiftType = t.name;
  sess.shiftCustom = !findShiftType(t.name); // マスタに無い＝手入力の勤務区分
  sess.plannedStart = t.start; sess.plannedEnd = t.end;
  sess.breakStart = t.breakStart || ''; sess.breakEnd = t.breakEnd || '';
  // v0.9：勤務区分ごとの休憩（複数）も控えておく。あとでマスタが変わっても当日の計算は変わらない
  sess.breaks = shiftBreakList(t).map(b => ({ start: b.start, end: b.end }));
  sess.overtimeBreaks = shiftOvertimeBreakList(t).map(b => ({ start: b.start, end: b.end }));
}

function beginSession(startDate, shiftType) {
  const sess = {
    id: 'S' + Date.now(),
    equipment: currentEquipmentName(),
    start: startDate.toISOString(),
    lastMfgEnd: null,
    kind: '実績',
  };
  applyShiftSnapshot(sess, shiftType);
  workSession = sess;
  persistWorkSession();
  renderSessionUI();
  showToast('始業を記録しました（' + sess.shiftType + ' ' + fmtHm(startDate) + '〜）');
  if (pendingMfgAfterSession) { pendingMfgAfterSession = false; startMfg(true); }
}

// 始業を取り消す（誤って押した場合）。2回タップで確定
function cancelSessionRecord() {
  if (sessionModalMode === 'late') { clearLateShift(); return; }
  if (!workSession) return;
  if (state.isShiftActive) { sessionError('製造中は取り消せません。製造終了後に操作してください'); return; }
  const btn = document.getElementById('session-cancel-record-btn');
  if (!cancelArmed) {
    cancelArmed = true;
    btn.innerHTML = '<i class="fa-solid fa-triangle-exclamation mr-1"></i>もう一度タップで取り消し';
    return;
  }
  workSession = null;
  persistWorkSession();
  renderSessionUI();
  hideModal('session-modal');
  showToast('始業の記録を取り消しました');
}

/* ---------- 製造開始時：始業が未記録の場合の確認 ---------- */
function openSessionPrompt() { showModal('session-prompt-modal'); }
function sessionPromptNow() {
  hideModal('session-prompt-modal');
  const now = new Date();
  const t = findShiftType(suggestShiftName(now));
  if (!t) { startMfg(true); return; }
  pendingMfgAfterSession = true;
  beginSession(now, t);
}
function sessionPromptSpecify() {
  hideModal('session-prompt-modal');
  pendingMfgAfterSession = true;
  openSessionModal('start', true);
}
function sessionPromptSkip() {
  hideModal('session-prompt-modal');
  startMfg(true);
}
function sessionPromptCancel() {
  hideModal('session-prompt-modal');
  // 製造開始を取りやめたので、品番入力による自動開始の予約も取り消す（v0.9.1）
  if (typeof pendingAutoMold !== 'undefined') pendingAutoMold = false;
}

/* ---------- 終業モーダル（通常／押し忘れ補正） ---------- */
function openSessionEndModal(mode) {
  if (!workSession) return;
  endModalMode = mode;
  const st = new Date(workSession.start);
  const isForgot = mode === 'forgot';
  document.getElementById('session-end-title').innerText = isForgot ? '前回の終業が未記録です' : '終業を記録';
  document.getElementById('session-end-lead').innerText = isForgot
    ? '終業ボタンが押されないまま時間が経っています。終業時刻を確認してください（補正として記録されます）。'
    : 'お疲れさまでした。終業時刻を確認して「終業する」を押してください。';
  document.getElementById('session-end-ok-btn').innerText = isForgot ? 'この時刻で終業を記録' : '終業する';
  document.getElementById('session-end-later-btn').innerText = isForgot ? 'あとで' : 'キャンセル';
  document.getElementById('session-end-start').innerText =
    workSession.shiftType + '　' + fmtDateSlash(st) + ' ' + fmtHm(st) + '〜';

  let def = new Date();
  if (isForgot) {
    const last = workSession.lastMfgEnd ? new Date(workSession.lastMfgEnd) : null;
    if (last && last > st) def = last;
    else { const pd = plannedDates(workSession); if (pd) def = pd.pe; }
  }
  const hint = document.getElementById('session-end-hint');
  hint.innerText = isForgot
    ? (workSession.lastMfgEnd ? '初期値は、この就業中の最後の「製造終了」時刻です。' : '初期値は、定時終業の時刻です（この就業中の製造終了の記録がありません）。')
    : '';
  document.getElementById('session-end-input').value = toLocalInput(def);
  document.getElementById('session-end-error').innerText = '';
  updateSessionEndPreview();
  showModal('session-end-modal');
}
function closeSessionEndModal() { hideModal('session-end-modal'); }

function readEndInput() {
  const v = document.getElementById('session-end-input').value;
  const d = v ? new Date(v) : null;
  return (d && !isNaN(d)) ? d : null;
}
function updateSessionEndPreview() {
  const el = document.getElementById('session-end-preview');
  if (!workSession) return;
  const d = readEndInput();
  if (!d || d <= new Date(workSession.start)) { el.innerHTML = ''; return; }
  const m = computeSessionMetrics(workSession, d);
  el.innerHTML =
    `<span class="text-slate-400">就業時間</span> <b class="text-white">${fmtDuration(m.workSec)}</b>` +
    `<span class="mx-2 text-slate-600">|</span><span class="text-slate-400">残業</span> <b class="${m.overtimeSec > 0 ? 'text-amber-300' : 'text-slate-300'}">${fmtDuration(m.overtimeSec)}</b>` +
    (m.earlySec > 0 ? `<span class="mx-2 text-slate-600">|</span><span class="text-slate-400">早出</span> <b class="text-sky-300">${fmtDuration(m.earlySec)}</b>` : '');
}

function confirmSessionEnd() {
  if (!workSession) return;
  if (state.isShiftActive) { closeSessionEndModal(); showModal('session-block-modal'); return; }
  const d = readEndInput();
  const err = document.getElementById('session-end-error');
  if (!d) { err.innerText = '終業時刻を入力してください'; return; }
  if (d <= new Date(workSession.start)) { err.innerText = '終業時刻は始業より後にしてください'; return; }
  if (d.getTime() > Date.now() + 60000) { err.innerText = '終業時刻が未来になっています'; return; }

  const sess = workSession;
  const m = computeSessionMetrics(sess, d);
  const isForgot = endModalMode === 'forgot';
  const rec = {
    id: sess.id,
    workDate: fmtDateSlash(new Date(sess.start)),
    shiftType: sess.shiftType,
    equipment: sess.equipment,
    start: fmtDateTimeSlash(new Date(sess.start)),
    end: fmtDateTimeSlash(d),
    workSec: m.workSec, plannedSec: m.plannedSec, overtimeSec: m.overtimeSec, earlySec: m.earlySec,
    breakMin: m.breakMin,
    kind: isForgot ? '補正' : '実績',
    plannedStart: sess.plannedStart, plannedEnd: sess.plannedEnd,
    breakStart: sess.breakStart || '', breakEnd: sess.breakEnd || '',
    note: isForgot ? '終業の押し忘れを次回起動時に補正' : '',
    syncStatus: 'pending',
  };
  sessionHistory.unshift(rec);
  if (sessionHistory.length > 200) sessionHistory.length = 200;
  persistSessionHistory();

  workSession = null;
  persistWorkSession();
  closeSessionEndModal();
  renderSessionUI();
  updateSyncBadge();
  updateCloudStatusChip();
  showToast(`終業を記録しました（就業 ${fmtDuration(m.workSec)}／残業 ${fmtDuration(m.overtimeSec)}）`);
  syncSessionToCloud(rec);
}

/* ---------- 製造終了との連携 ---------- */
function noteMfgEndForSession(endDate) {
  if (!workSession || !endDate) return;
  workSession.lastMfgEnd = endDate.toISOString();
  persistWorkSession();
}

/* ---------- 押し忘れ確認（起動時） ---------- */
function checkForgottenSession() {
  if (!workSession || state.isShiftActive) return;
  const pd = plannedDates(workSession);
  if (!pd) return;
  const hours = Number(masters.forgotConfirmHours) > 0 ? Number(masters.forgotConfirmHours) : 4;
  if (Date.now() >= pd.pe.getTime() + hours * 3600000) openSessionEndModal('forgot');
}

/* ---------- 未送信の就業データ ---------- */
function pendingSessionCount() {
  return sessionHistory.filter(r => r.syncStatus !== 'synced').length;
}
