/* ==========================================================
   PRESS MONITOR — 設定値・定数
   このファイルは他のどのJSファイルよりも先に読み込まれます。
   ========================================================== */

const STORAGE = {
  HISTORY: 'pm_history_v1',
  SETTINGS: 'pm_settings_v1',
  MASTERS: 'pm_masters_v2', // 品番／作業員マスタのローカルキャッシュ（クラウドから取得）
  SHIFT_STATE: 'pm_shift_state_v1', // 製造中のデータ（ブラウザ更新時の復元用）。製造終了保存 or クリア操作でのみ削除する
  LAST_OPERATORS: 'pm_last_operators_v1', // 前回選択した作業員（最大4名）。次回起動時に自動入力する
  WORK_SESSION: 'pm_work_session_v1', // 就業中（始業済み・終業前）のデータ。ブラウザ更新しても残す。終業で削除
  SESSION_HISTORY: 'pm_session_history_v1', // 終業済みの就業データ（クラウド未送信の再送用）
};

const CONFIG = {
  INITIAL_TARGET_COUNT: 1200,
  PERFORMANCE_GOOD_LIMIT: 95,
  PERFORMANCE_NORMAL_LIMIT: 85,
  SYNC_RETRY_INTERVAL_MS: 30000,
  MASTER_AUTO_REFRESH_MS: 10 * 60 * 1000, // 10分ごとにマスタをバックグラウンド再取得
  // 部品番号の候補として表示する工程名（品番マスタの「工程名」列に含まれる文字列）。
  // 工程名の列が無い／空欄の品番は絞り込み対象外（全設備で表示）。
  PART_PROCESS_FILTER: 'プレス',
  // 計画停止の理由（クラウドの「計画停止理由マスタ」が取得できないときのフォールバック）
  PLAN_STOP_REASONS: ['朝礼・終礼', '材料待ち', '容器待ち', 'フォーク待ち', '人員不足・応援待ち', 'その他'],
};

// アプリ固有の設定（クラウド接続情報など）。gasUrl未設定時はクラウド機能は使えません。
const DEFAULT_SETTINGS = {
  gasUrl: '',
  defaultEmail: 'factory-report@example.com',
  // 設備名はクラウドの「設備マスタ」で管理する。以下はクラウド未接続・未取得のときだけ使う予備の値
  equipmentList: ['1軸100tプレス', '2軸200tプレス', '高速300tプレス', 'Aライン プレス機', 'Bライン プレス機'],
};

// 品番・作業員・異常停止理由マスタの初期値（クラウド未接続時のフォールバック用）
const DEFAULT_MASTERS = {
  partMasters: [
    { part: 'SP-200', spm: 15.0, process: '', machine: '', setSize: 1 },
    { part: 'SP-210', spm: 18.0, process: '', machine: '', setSize: 1 },
  ],
  operators: ['山田', '佐藤', '鈴木', '田中'],
  equipments: [], // 設備名（クラウドの「設備マスタ」から取得。空の間は DEFAULT_SETTINGS.equipmentList を使う）
  stopReasons: ['なし', '段取り替え', '材料待ち', '品質確認・不良対応', '設備トラブル', 'スクラップ交換', '材料替え', '人員不足・応援待ち', '朝礼・清掃・保全', 'その他'],
  // 計画停止の理由（異常停止とは別のマスタ：「計画停止理由マスタ」シート）
  planStopReasons: ['朝礼・終礼', '材料待ち', '容器待ち', 'フォーク待ち', '人員不足・応援待ち', 'その他'],
  // 勤務区分（クラウド未接続時のフォールバック。クラウドの「勤務区分マスタ」シートで編集する）
  // 勤務区分（クラウドの「勤務区分マスタ」が取得できないときのフォールバック）
  // 休憩は勤務区分ごとに複数ある。breaks が規定休憩、overtimeBreaks が残業時の休憩
  shiftTypes: [
    { name: '基本', start: '08:00', end: '17:00', breakStart: '10:00', breakEnd: '10:10',
      breaks: [{ start: '10:00', end: '10:10' }, { start: '12:00', end: '12:40' }, { start: '14:50', end: '15:00' }],
      overtimeBreaks: [{ start: '17:00', end: '17:10' }, { start: '19:00', end: '19:10' }] },
    { name: '変則①', start: '05:00', end: '14:00', breakStart: '07:50', breakEnd: '08:00',
      breaks: [{ start: '07:50', end: '08:00' }, { start: '10:30', end: '11:20' }],
      overtimeBreaks: [{ start: '14:00', end: '14:10' }, { start: '16:00', end: '16:10' }] },
    { name: '変則②', start: '06:00', end: '15:00', breakStart: '07:50', breakEnd: '08:00',
      breaks: [{ start: '07:50', end: '08:00' }, { start: '10:00', end: '10:10' }, { start: '12:00', end: '12:40' }],
      overtimeBreaks: [{ start: '14:50', end: '15:00' }, { start: '17:00', end: '17:10' }] },
    { name: '変則③', start: '07:00', end: '16:00', breakStart: '10:00', breakEnd: '10:10',
      breaks: [{ start: '10:00', end: '10:10' }, { start: '12:00', end: '12:40' }, { start: '14:50', end: '15:00' }],
      overtimeBreaks: [{ start: '17:00', end: '17:10' }, { start: '19:00', end: '19:10' }] },
    { name: '変則④', start: '10:00', end: '19:00', breakStart: '12:00', breakEnd: '12:40',
      breaks: [{ start: '12:00', end: '12:40' }, { start: '14:50', end: '15:00' }, { start: '17:00', end: '17:10' }],
      overtimeBreaks: [{ start: '19:00', end: '19:10' }, { start: '21:00', end: '21:10' }] },
    { name: '変則⑤', start: '13:00', end: '22:00', breakStart: '14:50', breakEnd: '15:00',
      breaks: [{ start: '14:50', end: '15:00' }, { start: '17:00', end: '17:10' }, { start: '19:00', end: '19:40' }],
      overtimeBreaks: [{ start: '22:00', end: '22:10' }, { start: '24:00', end: '24:10' }] },
    { name: '変則⑥', start: '15:00', end: '24:00', breakStart: '17:00', breakEnd: '17:10',
      breaks: [{ start: '17:00', end: '17:10' }, { start: '19:00', end: '19:40' }, { start: '22:00', end: '22:10' }],
      overtimeBreaks: [{ start: '24:00', end: '24:10' }, { start: '26:00', end: '26:10' }] },
    { name: '変則⑦', start: '17:00', end: '26:00', breakStart: '19:00', breakEnd: '19:10',
      breaks: [{ start: '19:00', end: '19:10' }, { start: '21:00', end: '21:10' }, { start: '23:00', end: '23:40' }],
      overtimeBreaks: [{ start: '26:00', end: '26:10' }, { start: '28:00', end: '28:10' }] },
    { name: '変則⑧', start: '18:00', end: '27:00', breakStart: '20:00', breakEnd: '20:10',
      breaks: [{ start: '20:00', end: '20:10' }, { start: '22:00', end: '22:10' }, { start: '24:00', end: '24:40' }],
      overtimeBreaks: [{ start: '27:00', end: '27:10' }, { start: '29:00', end: '29:10' }] },
  ],
  forgotConfirmHours: 4, // 定時終業からこの時間を過ぎても終業が未記録なら、次回起動時に補正を確認する
  lastSyncedAt: null,
};
