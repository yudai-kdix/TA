/**
 * Triggers.gs
 * - onEditなどのトリガーハンドラ（DB生成、LINE通知、リセット、管理シート操作）
 *
 * @author Yudai Homma (2212110335)
 * @version 1.0.1
 * @created 2025/12/16
 *
 * @revisions
 * - 2025/12/16 created
 */
/*** トリガ：onEdit ***/
function onEdit(e) {
  try {
    // インストール型トリガーと単純トリガーの二重発火対策
    // installable の onEdit のみ通し、simple onEdit は無視する
    // installable では e.triggerUid が与えられるが、simple では undefined
    if (!e || !e.triggerUid) {
      return;
    }
    const sh = e.range.getSheet();
    const sheetName = sh.getName();

    if (sheetName === SHEET_TIMETABLE) {
      const notation = e.range.getA1Notation();

      // 生成チェックがTRUEになったら学期指定でDBを一括生成（シートは非表示）
      if (notation === CELL_GEN_CHECK && e.value === 'TRUE') {
        try {
          const term = String(sh.getRange(CELL_TERM_SELECT).getValue() || '').trim();
          if (!term) {
            SpreadsheetApp.getUi().alert('B3 に「前期」または「後期」を入力してください');
            sh.getRange(CELL_GEN_CHECK).setValue(false);
            return;
          }
          const ui = SpreadsheetApp.getUi();
          const res = ui.alert(
            'DB生成の確認',
            `${term} 全期間のデータを DB シートに再生成し既存を上書きします。続行しますか？`,
            ui.ButtonSet.YES_NO
          );
          if (res !== ui.Button.YES) {
            sh.getRange(CELL_GEN_CHECK).setValue(false);
            return;
          }
          generateDbForTerm(term);
          SpreadsheetApp.getActive().toast(`${term} のDB生成が完了しました`, 'DB', 5);
        } catch (err) {
          SpreadsheetApp.getUi().alert(`シート生成に失敗しました: ${err.message || err}`);
        } finally {
          sh.getRange(CELL_GEN_CHECK).setValue(false);
        }
        return;
      }

      // D2 のチェックボックスが TRUE になったら開発用データをリセット
      if (notation === CELL_DEV_RESET_CHECK && e.value === 'TRUE') {
        if (!DEV_MODE) {
          SpreadsheetApp.getUi().alert('現在は開発モードではないため、リセットを実行しません。');
          sh.getRange(CELL_DEV_RESET_CHECK).setValue(false);
          return;
        }
        const ui = SpreadsheetApp.getUi();
        const response = ui.alert(
          '開発用データのリセット',
          '代打募集ログの履歴と日次シートを削除します。続行しますか？',
          ui.ButtonSet.YES_NO
        );

        if (response !== ui.Button.YES) {
          sh.getRange(CELL_DEV_RESET_CHECK).setValue(false);
          return;
        }

        try {
          resetDevelopmentData();
          SpreadsheetApp.getActive().toast('開発用データを削除しました', 'Reset', 5);
        } catch (resetError) {
          console.error('resetDevelopmentData failed', resetError);
          ui.alert('リセットに失敗しました', String(resetError), ui.ButtonSet.OK);
        } finally {
          sh.getRange(CELL_DEV_RESET_CHECK).setValue(false);
        }
        return;
      }
      return;
    }

    // 管理シート（月単位での日次/カレンダー生成・削除）
    if (sheetName === SHEET_MANAGER) {
      const notation = e.range.getA1Notation();
      const ui = SpreadsheetApp.getUi();

      // 生成
      if (notation === MANAGE_CREATE_CHECK_CELL && e.value === 'TRUE') {
        try {
          const monthVal = sh.getRange(MANAGE_CREATE_MONTH_CELL).getValue();
          if (!monthVal || Object.prototype.toString.call(monthVal) !== '[object Date]') {
            ui.alert('A3 に対象月 (YYYY/MM/01 など月内の日付) を入力してください');
            sh.getRange(MANAGE_CREATE_CHECK_CELL).setValue(false);
            return;
          }
          const res = ui.alert(
            '月シート生成の確認',
            `${Utilities.formatDate(monthVal, TZ, 'yyyy/MM')} の日付シートとカレンダーを作成します。続行しますか？`,
            ui.ButtonSet.YES_NO
          );
          if (res !== ui.Button.YES) {
            sh.getRange(MANAGE_CREATE_CHECK_CELL).setValue(false);
            return;
          }
          createMonthSheetsFromDb(new Date(monthVal));
          SpreadsheetApp.getActive().toast('月シートを作成しました', 'Create', 5);
        } catch (err) {
          ui.alert(`月シート生成に失敗しました: ${err.message || err}`);
        } finally {
          sh.getRange(MANAGE_CREATE_CHECK_CELL).setValue(false);
        }
        return;
      }

      // 削除
      if (notation === MANAGE_DELETE_CHECK_CELL && e.value === 'TRUE') {
        try {
          const monthVal = sh.getRange(MANAGE_DELETE_MONTH_CELL).getValue();
          if (!monthVal || Object.prototype.toString.call(monthVal) !== '[object Date]') {
            ui.alert('A6 に対象月 (YYYY/MM/01 など月内の日付) を入力してください');
            sh.getRange(MANAGE_DELETE_CHECK_CELL).setValue(false);
            return;
          }
          const res = ui.alert(
            '月シート削除の確認',
            `${Utilities.formatDate(monthVal, TZ, 'yyyy/MM')} の日付シートとカレンダーを削除します。続行しますか？`,
            ui.ButtonSet.YES_NO
          );
          if (res !== ui.Button.YES) {
            sh.getRange(MANAGE_DELETE_CHECK_CELL).setValue(false);
            return;
          }
          const ss = SpreadsheetApp.getActive();
          const start = new Date(monthVal.getFullYear(), monthVal.getMonth(), 1);
          const end = new Date(monthVal.getFullYear(), monthVal.getMonth() + 1, 0);
          deleteDailySheetsInRange(start, end, ss);
          deleteMonthCalendar(monthVal, ss);
          SpreadsheetApp.getActive().toast('月シートを削除しました', 'Delete', 5);
        } catch (err) {
          ui.alert(`月シート削除に失敗しました: ${err.message || err}`);
        } finally {
          sh.getRange(MANAGE_DELETE_CHECK_CELL).setValue(false);
        }
        return;
      }
    }

    // 月次 or 日次シート
    if (isMonthSheetName(sheetName) || isDailySheetName(sheetName)) {
      const col = e.range.getColumn();
      const row = e.range.getRow();
      if (row < 2) return;

      const vals = sh.getRange(row, 1, 1, 9).getValues()[0]; // A〜I
      const [date, youbi, period, cls, room, person, recruitFlag, agentName, confirmFlag] = vals;
      const isChecked = v => v === true || v === 'TRUE';
      const isUnchecked = v => v === false || v === 'FALSE';

      // G列：代打募集
      if (col === 7 && isChecked(e.value)) {
        const roomInfo = room ? `\n教室：${room}` : '';
        const text = `【代打募集】${formatDateYMD(date)}（${youbi}） ${period}限「${cls}」${roomInfo}\n欠席（募集主）：${person}\n代打可能な方は「${sheetName}」シートの該当行 H列にお名前を入力し、I列をチェックしてください。`;
        const ok = lineMulticast(text);
        logRow('募集', sheetName, row, date, period, cls, room, person, ok ? 'OK' : 'NG');
        return;
      }
      // G列：募集の取り下げ（FALSE）
      if (col === 7 && isUnchecked(e.value) && agentName) {
        const roomInfo = room ? `\n教室：${room}` : '';
        const text = `【代打取り下げ】${formatDateYMD(date)}（${youbi}） ${period}限「${cls}」${roomInfo}\n代打：${agentName}\n（募集はクローズ）`;
        const ok = lineMulticast(text);
        logRow('取り下げ', sheetName, row, date, period, cls, room, agentName, ok ? 'OK' : 'NG');
        return;
      }
      // I列：確定
      if (col === 9 && isChecked(e.value)) {
        const agent = agentName || '(未入力)';
        const roomInfo = room ? `\n教室：${room}` : '';
        const text = `【代打確定】${formatDateYMD(date)}（${youbi}） ${period}限「${cls}」${roomInfo}\n代打：${agent}\n元担当：${person}`;
        const ok = lineMulticast(text);
        // ログへの「確定」追記はせず、対応する「募集」ログを削除して視認性を保つ
        try {
          removeRecruitLog(sheetName, row, date, period, cls, person);
        } catch (e2) {
          console.error('removeRecruitLog failed', e2);
        }
        console.log('confirm handled', { sheetName, row, cls, period, person, agent });
        // 今日シートも更新
        updateTodaySheet();
        return;
      }
    }
  } catch (err) {
    console.error(err);
  }
}

/*** 毎日0時に実行：過去日のシートを非表示（失敗時は削除） ***/
function archivePastDailySheets() {
  const ss = SpreadsheetApp.getActive();
  const todayStr = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd');
  let hidden = 0;
  let deleted = 0;

  ss.getSheets().forEach(sh => {
    const name = sh.getName();
    if (!isDailySheetName(name)) return; // yyyy-MM-dd のみ対象
    if (name >= todayStr) return; // 今日以降は対象外

    try {
      sh.hideSheet();
      hidden++;
    } catch (e) {
      try {
        ss.deleteSheet(sh);
        deleted++;
      } catch (e2) {
        console.error('archivePastDailySheets failed', { name, e: String(e2) });
      }
    }
  });

  console.log('archivePastDailySheets summary', { hidden, deleted, todayStr });
}

/** 任意: トリガー作成（毎日0時） */
function setupArchiveTriggerDailyAtMidnight() {
  // スクリプトのタイムゾーン（ファイル→プロジェクトの設定）に依存して実行されます
  ScriptApp.newTrigger('archivePastDailySheets')
    .timeBased()
    .atHour(0)
    .everyDays(1)
    .create();
}

/** 任意: 今日シートを毎日自動更新（例: 0時10分） */
function setupTodaySheetTriggerDaily() {
  ScriptApp.newTrigger('updateTodaySheet')
    .timeBased()
    .atHour(0)
    .everyDays(1)
    .create();
}

/*** 開発用：ログ（ヘッダー以外）クリア＆日付シート全削除 ***/
function resetDevelopmentData() {
  const ss = SpreadsheetApp.getActive();

  // 1) 代打募集シート（ログ）のヘッダー以外を削除
  let cleared = 0;
  const logSh = ss.getSheetByName(SHEET_LOG);
  if (logSh) {
    const lastRow = logSh.getLastRow();
    if (lastRow >= 2) {
      // 2行目以降を一括削除
      logSh.deleteRows(2, lastRow - 1);
      cleared = lastRow - 1;
    }
  }

  // 2) yyyy-MM-dd 形式の「日付シート」を全削除
  let deleted = 0;
  ss.getSheets().forEach(sh => {
    const name = sh.getName();
    if (isDailySheetName(name)) {
      try {
        ss.deleteSheet(sh);
        deleted++;
      } catch (e) {
        console.error('resetDevelopmentData: delete failed', { name, e: String(e) });
      }
    }
  });

  console.log('resetDevelopmentData summary', { cleared, deleted });
}
