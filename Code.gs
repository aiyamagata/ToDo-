// ========================================
// Google Sheets + Apps Script + Slack Webhook
// タスク管理システム
// ========================================

// ========================================
// 設定値
// ========================================
const CONFIG = {
  // Slack Webhook URLを設定
  SLACK_WEBHOOK_URL: 'https://hooks.slack.com/services/YOUR/WEBHOOK/URL',
  
  // シート名を設定（スプレッドシートのシート名と一致させる）
  TASK_SHEET_NAME: 'タスクリスト',
  ARCHIVE_SHEET_NAME: 'アーカイブ',
  
  // 通知先Slackチャネル名（表示用）
  SLACK_CHANNEL: '#タスク管理',
  
  // 列番号（0ベース）
  COL_ID: 0,              // ID
  COL_TASK: 1,            // タスク内容
  COL_CATEGORY: 2,        // カテゴリー
  COL_ASSIGNEE: 3,        // 担当者
  COL_DEADLINE: 4,        // 期日
  COL_STATUS: 5,          // 進捗状況
  COL_PRIORITY: 6,        // 優先度
  COL_MEMO: 7,            // メモ
  COL_CREATED_AT: 8,      // 作成日
  COL_UPDATED_AT: 9,      // 最終更新日
  
  // 優先度の値
  PRIORITY_HIGH: '高',
  PRIORITY_MEDIUM: '中',
  PRIORITY_LOW: '低',
  
  // 進捗状況の値
  STATUS_NOT_STARTED: '未着手',
  STATUS_IN_PROGRESS: '進行中',
  STATUS_COMPLETED: '完了'
};

// ========================================
// メイン処理
// ========================================

/**
 * 編集時に自動実行される関数
 * 進捗状況を「完了」に変更したタスクを自動でアーカイブに移動
 */
function onEdit(e) {
  // 編集情報を取得
  const range = e.range;
  const sheet = range.getSheet();
  
  // タスクリストシートの編集のみ処理
  if (sheet.getName() !== CONFIG.TASK_SHEET_NAME) {
    return;
  }
  
  const row = range.getRow();
  const col = range.getColumn();
  
  // ヘッダー行は除外
  if (row === 1) {
    return;
  }
  
  // 進捗状況列（F列=6列目）の編集をチェック
  if (col === CONFIG.COL_STATUS + 1) {
    const status = range.getValue();
    
    // 「完了」に変更された場合、アーカイブへ移動
    if (status === CONFIG.STATUS_COMPLETED) {
      archiveTask(row);
    }
  }
  
  // 最終更新日を自動更新
  updateLastModifiedDate(row);
}

/**
 * 完了タスクをアーカイブに移動
 */
function archiveTask(row) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const taskSheet = ss.getSheetByName(CONFIG.TASK_SHEET_NAME);
    const archiveSheet = ss.getSheetByName(CONFIG.ARCHIVE_SHEET_NAME);
    
    if (!taskSheet || !archiveSheet) {
      Logger.log('シートが見つかりません');
      return;
    }
    
    // タスクデータを取得
    const taskData = taskSheet.getRange(row, 1, 1, 10).getValues()[0];
    
    // アーカイブ用データを作成（完了日を追加）
    const archiveData = [
      taskData[CONFIG.COL_ID],           // ID
      taskData[CONFIG.COL_TASK],         // タスク内容
      taskData[CONFIG.COL_CATEGORY],     // カテゴリー
      taskData[CONFIG.COL_ASSIGNEE],     // 担当者
      taskData[CONFIG.COL_DEADLINE],     // 期日
      new Date(),                        // 完了日
      taskData[CONFIG.COL_PRIORITY],     // 優先度
      taskData[CONFIG.COL_MEMO]          // メモ
    ];
    
    // アーカイブシートに追加
    archiveSheet.appendRow(archiveData);
    
    // 元のタスクを削除
    taskSheet.deleteRow(row);
    
    Logger.log('タスクをアーカイブしました: ' + taskData[CONFIG.COL_TASK]);
  } catch (error) {
    Logger.log('アーカイブエラー: ' + error);
  }
}

/**
 * 最終更新日を更新
 */
function updateLastModifiedDate(row) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const taskSheet = ss.getSheetByName(CONFIG.TASK_SHEET_NAME);
    
    if (!taskSheet) {
      return;
    }
    
    // 最終更新日（J列=10列目）を現在日時に更新
    taskSheet.getRange(row, CONFIG.COL_UPDATED_AT + 1).setValue(new Date());
  } catch (error) {
    Logger.log('最終更新日更新エラー: ' + error);
  }
}

/**
 * 全完了タスクを一括アーカイブ
 */
function archiveCompletedTasks() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const taskSheet = ss.getSheetByName(CONFIG.TASK_SHEET_NAME);
    
    if (!taskSheet) {
      Logger.log('タスクリストシートが見つかりません');
      return;
    }
    
    const lastRow = taskSheet.getLastRow();
    if (lastRow <= 1) {
      Logger.log('タスクがありません');
      return;
    }
    
    // 2行目以降のデータを取得
    const data = taskSheet.getRange(2, 1, lastRow - 1, 10).getValues();
    
    // 完了タスクの行番号を収集（後ろから削除するためreverse）
    const completedRows = [];
    for (let i = data.length - 1; i >= 0; i--) {
      if (data[i][CONFIG.COL_STATUS] === CONFIG.STATUS_COMPLETED) {
        completedRows.push(i + 2); // 実際の行番号に変換
      }
    }
    
    // 完了タスクをアーカイブ
    completedRows.forEach(row => {
      archiveTask(row);
    });
    
    Logger.log(`${completedRows.length}件のタスクをアーカイブしました`);
  } catch (error) {
    Logger.log('一括アーカイブエラー: ' + error);
  }
}

/**
 * アーカイブから復元
 */
function restoreFromArchive() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const archiveSheet = ss.getSheetByName(CONFIG.ARCHIVE_SHEET_NAME);
    
    if (!archiveSheet) {
      SpreadsheetApp.getUi().alert('アーカイブシートが見つかりません');
      return;
    }
    
    // 選択範囲を取得
    const activeRange = ss.getActiveRange();
    
    if (!activeRange) {
      SpreadsheetApp.getUi().alert('アーカイブから復元したい行を選択してください');
      return;
    }
    
    // 選択行のシート名を確認
    if (activeRange.getSheet().getName() !== CONFIG.ARCHIVE_SHEET_NAME) {
      SpreadsheetApp.getUi().alert('アーカイブシートで行を選択してください');
      return;
    }
    
    const row = activeRange.getRow();
    if (row === 1) {
      SpreadsheetApp.getUi().alert('ヘッダー行は選択できません');
      return;
    }
    
    // 復元確認
    const response = SpreadsheetApp.getUi().alert(
      'このタスクをリストに戻しますか？',
      SpreadsheetApp.getUi().ButtonSet.YES_NO
    );
    
    if (response !== SpreadsheetApp.getUi().Button.YES) {
      return;
    }
    
    // アーカイブデータを取得
    const archiveData = archiveSheet.getRange(row, 1, 1, 8).getValues()[0];
    
    // タスクリスト用データを作成
    const taskData = [
      archiveData[0],           // ID
      archiveData[1],           // タスク内容
      archiveData[2],           // カテゴリー
      archiveData[3],           // 担当者
      archiveData[4],           // 期日
      CONFIG.STATUS_IN_PROGRESS, // 進捗状況（進行中に戻す）
      archiveData[6],           // 優先度
      archiveData[7],           // メモ
      new Date(),               // 作成日
      new Date()                // 最終更新日
    ];
    
    // タスクリストに追加
    const taskSheet = ss.getSheetByName(CONFIG.TASK_SHEET_NAME);
    taskSheet.appendRow(taskData);
    
    // アーカイブから削除
    archiveSheet.deleteRow(row);
    
    SpreadsheetApp.getUi().alert('タスクを復元しました');
    Logger.log('タスクを復元しました: ' + archiveData[1]);
  } catch (error) {
    Logger.log('復元エラー: ' + error);
    SpreadsheetApp.getUi().alert('復元に失敗しました: ' + error);
  }
}

// ========================================
// Slack通知機能
// ========================================

/**
 * 週次自動通知（毎週月曜日に実行）
 */
function weeklyNotification() {
  try {
    const stats = getTaskStatistics();
    const spreadsheetUrl = SpreadsheetApp.getActiveSpreadsheet().getUrl();
    
    // Slack通知メッセージを作成
    const message = createWeeklyReport(stats, spreadsheetUrl);
    
    // Slackに送信
    sendSlackNotification(message, null);
    
    Logger.log('週次通知を送信しました');
  } catch (error) {
    Logger.log('週次通知エラー: ' + error);
  }
}

/**
 * タスク統計を取得
 */
function getTaskStatistics() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const taskSheet = ss.getSheetByName(CONFIG.TASK_SHEET_NAME);
  
  if (!taskSheet) {
    return {
      totalTasks: 0,
      dueThisWeek: 0,
      highPriority: 0,
      inProgress: 0,
      completed: 0,
      notStarted: 0
    };
  }
  
  const lastRow = taskSheet.getLastRow();
  if (lastRow <= 1) {
    return {
      totalTasks: 0,
      dueThisWeek: 0,
      highPriority: 0,
      inProgress: 0,
      completed: 0,
      notStarted: 0
    };
  }
  
  // 2行目以降のデータを取得
  const data = taskSheet.getRange(2, 1, lastRow - 1, 10).getValues();
  
  // 今日の日付
  const today = new Date();
  today.setHours(0, 0, 0, 0);
  
  // 今週末（日曜日）の日付を計算
  const daysUntilSunday = (7 - today.getDay()) % 7;
  const endOfWeek = new Date(today);
  endOfWeek.setDate(today.getDate() + daysUntilSunday);
  endOfWeek.setHours(23, 59, 59, 999);
  
  // 統計を計算
  let totalTasks = 0;
  let dueThisWeek = 0;
  let highPriority = 0;
  let inProgress = 0;
  let completed = 0;
  let notStarted = 0;
  
  for (let i = 0; i < data.length; i++) {
    const task = data[i];
    const status = task[CONFIG.COL_STATUS];
    const priority = task[CONFIG.COL_PRIORITY];
    const deadline = task[CONFIG.COL_DEADLINE];
    
    totalTasks++;
    
    // 進捗状況別カウント
    if (status === CONFIG.STATUS_NOT_STARTED) {
      notStarted++;
    } else if (status === CONFIG.STATUS_IN_PROGRESS) {
      inProgress++;
    } else if (status === CONFIG.STATUS_COMPLETED) {
      completed++;
    }
    
    // 優先度別カウント
    if (priority === CONFIG.PRIORITY_HIGH) {
      highPriority++;
    }
    
    // 今週中締切カウント
    if (deadline instanceof Date) {
      if (deadline >= today && deadline <= endOfWeek) {
        dueThisWeek++;
      }
    }
  }
  
  return {
    totalTasks: totalTasks,
    dueThisWeek: dueThisWeek,
    highPriority: highPriority,
    inProgress: inProgress,
    completed: completed,
    notStarted: notStarted
  };
}

/**
 * 週次レポートメッセージを作成
 */
function createWeeklyReport(stats, spreadsheetUrl) {
  const today = new Date();
  const dateStr = Utilities.formatDate(today, Session.getScriptTimeZone(), 'yyyy年MM月dd日');
  
  let message = `📊 *今週のタスク管理レポート* (${dateStr})\n\n`;
  message += `━━━━━━━━━━━━━━━━━━━━━━━━\n\n`;
  
  // 今週中締切のタスク
  message += `🚨 *今週中締切のタスク*: ${stats.dueThisWeek}件\n`;
  
  // 優先度の高いタスク
  message += `⭐ *優先度：高のタスク*: ${stats.highPriority}件\n\n`;
  
  message += `━━━━━━━━━━━━━━━━━━━━━━━━\n\n`;
  
  // 全体統計
  message += `📈 *進捗状況サマリー*\n`;
  message += `• 未着手: ${stats.notStarted}件\n`;
  message += `• 進行中: ${stats.inProgress}件\n`;
  message += `• 完了: ${stats.completed}件\n`;
  message += `• 合計: ${stats.totalTasks}件\n\n`;
  
  message += `━━━━━━━━━━━━━━━━━━━━━━━━\n\n`;
  
  // タスクリストのURL
  message += `📋 *タスクリストを確認*\n`;
  message += `<${spreadsheetUrl}|こちらからアクセス>\n\n`;
  
  message += `💡 今週も頑張りましょう！`;
  
  return message;
}

/**
 * Slack Webhook に通知を送信
 */
function sendSlackNotification(message, blocks) {
  try {
    const url = CONFIG.SLACK_WEBHOOK_URL;
    
    if (!url || url === 'https://hooks.slack.com/services/YOUR/WEBHOOK/URL') {
      Logger.log('Slack Webhook URLが設定されていません');
      return;
    }
    
    const payload = {
      text: message
    };
    
    // Block Kitを使用する場合
    if (blocks) {
      payload.blocks = blocks;
    }
    
    const options = {
      method: 'post',
      contentType: 'application/json',
      payload: JSON.stringify(payload)
    };
    
    const response = UrlFetchApp.fetch(url, options);
    
    if (response.getResponseCode() !== 200) {
      Logger.log('Slack送信エラー: ' + response.getContentText());
    } else {
      Logger.log('Slack通知を送信しました');
    }
  } catch (error) {
    Logger.log('Slack送信エラー: ' + error);
  }
}

// ========================================
// ユーティリティ関数
// ========================================

/**
 * タスクリストを自動ソート
 * 優先度：高→中→低、次に期日の近い順
 */
function sortTasks() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const taskSheet = ss.getSheetByName(CONFIG.TASK_SHEET_NAME);
    
    if (!taskSheet) {
      SpreadsheetApp.getUi().alert('タスクリストシートが見つかりません');
      return;
    }
    
    const lastRow = taskSheet.getLastRow();
    if (lastRow <= 2) {
      SpreadsheetApp.getUi().alert('ソートするタスクがありません');
      return;
    }
    
    // データ範囲を取得（ヘッダー行は除外）
    const dataRange = taskSheet.getRange(2, 1, lastRow - 1, 10);
    const values = dataRange.getValues();
    
    // 優先度を数値に変換してソート用のキーを作成
    const priorityToNum = {
      '高': 1,
      '中': 2,
      '低': 3
    };
    
    // カスタムソート関数
    const sortedValues = values.sort(function(a, b) {
      // 優先度で比較
      const priorityA = priorityToNum[a[CONFIG.COL_PRIORITY]] || 999;
      const priorityB = priorityToNum[b[CONFIG.COL_PRIORITY]] || 999;
      
      if (priorityA !== priorityB) {
        return priorityA - priorityB; // 数値が小さい順（高→中→低）
      }
      
      // 優先度が同じ場合は期日で比較
      const dateA = a[CONFIG.COL_DEADLINE];
      const dateB = b[CONFIG.COL_DEADLINE];
      
      if (dateA instanceof Date && dateB instanceof Date) {
        return dateA - dateB; // 期日が近い順
      }
      if (dateA instanceof Date) {
        return -1; // dateAがある方を前に
      }
      if (dateB instanceof Date) {
        return 1; // dateBがある方を前に
      }
      return 0;
    });
    
    // ソート済みデータを書き戻す
    dataRange.setValues(sortedValues);
    
    SpreadsheetApp.getUi().alert('タスクリストをソートしました');
    Logger.log('タスクリストをソートしました');
  } catch (error) {
    Logger.log('ソートエラー: ' + error);
    SpreadsheetApp.getUi().alert('ソートに失敗しました: ' + error);
  }
}

/**
 * テスト用：手動でSlack通知を送信
 */
function testSlackNotification() {
  const testMessage = '🧪 *テスト通知*\n\nこれはタスク管理システムのテスト通知です。';
  sendSlackNotification(testMessage, null);
  SpreadsheetApp.getUi().alert('テスト通知を送信しました');
}

/**
 * メニューにカスタム機能を追加
 */
function onOpen() {
  const ui = SpreadsheetApp.getUi();
  ui.createMenu('タスク管理')
    .addItem('完了タスクを一括アーカイブ', 'archiveCompletedTasks')
    .addItem('アーカイブから復元', 'restoreFromArchive')
    .addSeparator()
    .addItem('タスクリストを自動ソート', 'sortTasks')
    .addSeparator()
    .addItem('今週のレポートを送信', 'weeklyNotification')
    .addItem('Slack通知テスト', 'testSlackNotification')
    .addToUi();
}

