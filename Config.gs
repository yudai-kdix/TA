/**
 * Config.gs
 * - シート名・セル位置・時間割レイアウトなど全体設定を集約
 *
 * @author Yudai Homma (2212110335)
 * @version 1.0.1
 * @created 2025/12/16
 *
 * @revisions
 * - 2025/12/16 created
 */
/*** 設定・定数 ***/
const TZ   = 'Asia/Tokyo';
const SHEET_TIMETABLE = '時間割';
const SHEET_YEAR_CONFIG = '年度設定';
const SHEET_DB        = 'DB';
const SHEET_MANAGER   = '管理シート';
const SHEET_TODAY     = '今日';
const SHEET_LOG       = '代打募集シート';
const DEV_MODE = (function() {
  const v = PropertiesService.getScriptProperties().getProperty('DEV_MODE');
  return String(v || '').toUpperCase() === 'TRUE';
})(); // TRUE のときのみ開発用リセットを許可

// 時間割シート内のセル配置（再設計後のレイアウト）
// A3: 任意の日付（UI表示用）、B3: 学期選択、C3: シート生成チェック、D3: 開発用リセットチェック
const CELL_TARGET_MONTH    = 'A3';
const CELL_TERM_SELECT     = 'B3';
const CELL_GEN_CHECK       = 'C3';
const CELL_DEV_RESET_CHECK = 'D3';

// 管理シートのセル配置（年月単位の生成/削除）
const MANAGE_CREATE_MONTH_CELL = 'A3';
const MANAGE_CREATE_CHECK_CELL = 'B3';
const MANAGE_DELETE_MONTH_CELL = 'A6';
const MANAGE_DELETE_CHECK_CELL = 'B6';

// 新時間割レイアウト：各曜日4列ブロック（授業名/教室/時限/担当者）を縦方向に並べる
// 月: A-D, 火: E-H, 水: I-L, 木: M-P, 金: Q-T（必要に応じて拡張可）
const TIMETABLE_DATA_START_ROW = 6; // 行4:曜日見出し, 行5:カラム見出しのためデータは6行目から
const TIMETABLE_WEEKDAY_GROUPS = [
  { key: 'Mon', colStart: 1 },
  { key: 'Tue', colStart: 5 },
  { key: 'Wed', colStart: 9 },
  { key: 'Thu', colStart: 13 },
  { key: 'Fri', colStart: 17 }
];
const TIMETABLE_GROUP_WIDTH = 4; // 授業名/時限/担当者/教室

// オプション
const CREATE_MONTH_SHEET = false;         // true: 従来の月シートも作る
const CLEANUP_OLD_DAILY_SHEETS = true;    // 月内の日次シートを再生成前に削除
