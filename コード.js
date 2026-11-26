const PROPS = PropertiesService.getScriptProperties();
const BOT_TOKEN = PROPS.getProperty('BOT_TOKEN');
const GUILD_ID = PROPS.getProperty('GUILD_ID');
const FORUM_CHANNEL_ID = PROPS.getProperty('FORUM_CHANNEL_ID');
const DASHBOARD_CHANNEL_ID = PROPS.getProperty('DASHBOARD_CHANNEL_ID');
const PROXY_URL = PROPS.getProperty('PROXY_URL');
const DONE_TAG_NAME = '完了';

/**
 * スプレッドシート起動時にカスタムメニューを追加
 */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('📋 タスク管理')
    .addItem('🔄 Discordと同期して一覧更新', 'syncForumTasks')
    .addItem('📝 一覧メッセージだけ更新（シート編集後）', 'updateDashboardMessage')
    .addSeparator()
    .addItem('⏰ リマインド判定・送信を今すぐ実行', 'sendDailyReminders')
    .addToUi();
}

/**
 * 1. メイン同期処理（15分〜1時間おきのトリガー、またはメニューから実行）
 */
function syncForumTasks() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('Tasks');
  const data = sheet.getDataRange().getValues();

  // 既存行を thread_id をキーにしてマップ化
  const existingMap = new Map();
  for (let i = 1; i < data.length; i++) {
    if (data[i][0]) {
      existingMap.set(String(data[i][0]), { row: i + 1, values: data[i] });
    }
  }

  // フォーラムのタグID -> タグ名マップを取得
  const forumInfo = callDiscordApi(`/channels/${FORUM_CHANNEL_ID}`, 'GET');
  const tagMap = new Map();
  (forumInfo.available_tags || []).forEach(t => tagMap.set(t.id, t.name));

  // サーバー内のアクティブスレッド一覧を取得して対象フォーラムでフィルタ
  const activeRes = callDiscordApi(`/guilds/${GUILD_ID}/threads/active`, 'GET');
  const activeThreads = (activeRes.threads || []).filter(t => t.parent_id === FORUM_CHANNEL_ID);
  const activeIds = new Set();

  activeThreads.forEach(thread => {
    const threadId = String(thread.id);
    activeIds.add(threadId);

    const appliedTagNames = (thread.applied_tags || []).map(id => tagMap.get(id));
    const isDoneByTag = appliedTagNames.includes(DONE_TAG_NAME);
    const parsedDateFromTitle = parseDueDate(thread.name);
    const url = `https://discord.com/channels/${GUILD_ID}/${threadId}`;

    let rowNum;
    let currentTitle = thread.name;
    let currentDue = '';
    let currentAssignee = String(thread.owner_id);
    let currentStatus = isDoneByTag ? '完了' : '未完了';

    if (existingMap.has(threadId)) {
      const record = existingMap.get(threadId);
      rowNum = record.row;
      currentDue = record.values[2] ? Utilities.formatDate(new Date(record.values[2]), 'Asia/Tokyo', 'yyyy-MM-dd') : '';
      currentAssignee = String(record.values[3] || thread.owner_id);
      currentStatus = isDoneByTag ? '完了' : (record.values[4] || '未完了');

      // タイトルが変わっていた場合のみタイトル由来の日付を再反映
      if (record.values[1] !== thread.name && parsedDateFromTitle) {
        currentDue = parsedDateFromTitle;
      }
      sheet.getRange(rowNum, 2).setValue(currentTitle);
      sheet.getRange(rowNum, 3).setValue(currentDue);
      sheet.getRange(rowNum, 5).setValue(currentStatus);
    } else {
      // 新規スレッド：初回メッセージから最初のメンション対象（なければスレッド作成者）を取得
      currentDue = parsedDateFromTitle || '';
      try {
        const firstMsg = callDiscordApi(`/channels/${threadId}/messages/${threadId}`, 'GET');
        if (firstMsg.mentions && firstMsg.mentions.length > 0) {
          currentAssignee = String(firstMsg.mentions[0].id);
        }
      } catch (e) { }

      sheet.appendRow([
        threadId,
        currentTitle,
        currentDue,
        currentAssignee,
        currentStatus,
        url
      ]);
      rowNum = sheet.getLastRow();
    }

    // スレッド内の直近メッセージから「!期限」「!担当」コマンドを検知して反映
    if (currentStatus !== '完了') {
      const cmdUpdate = checkThreadCommands(threadId);
      if (cmdUpdate.updated) {
        if (cmdUpdate.hasDue) {
          currentDue = cmdUpdate.dueDate;
          sheet.getRange(rowNum, 3).setValue(currentDue);
        }
        if (cmdUpdate.hasAssignee) {
          currentAssignee = cmdUpdate.assigneeId;
          sheet.getRange(rowNum, 4).setValue(currentAssignee);
        }
        const dueLabel = currentDue || 'なし';
        callDiscordApi(`/channels/${threadId}/messages`, 'POST', {
          content: `✅ タスク情報を更新しました（期限: **${dueLabel}** / 担当: <@${currentAssignee}>）`
        });
      }
    }
  });

  // アクティブ一覧から消えた（アーカイブされた）スレッドを自動完了にする
  existingMap.forEach((record, threadId) => {
    if (!activeIds.has(threadId) && record.values[4] !== '完了') {
      sheet.getRange(record.row, 5).setValue('完了');
    }
  });

  SpreadsheetApp.flush();
  updateDashboardMessage();
}

/**
 * スレッド内の最新メッセージから「!期限」「!担当」コマンドを解析
 */
function checkThreadCommands(threadId) {
  const result = { updated: false, hasDue: false, dueDate: '', hasAssignee: false, assigneeId: '' };
  try {
    const messages = callDiscordApi(`/channels/${threadId}/messages?limit=5`, 'GET');
    if (!Array.isArray(messages)) return result;

    // Bot自身の完了返信より新しいメッセージだけを対象にする（古い→新しの順に走査）
    const recent = [];
    for (const m of messages) {
      if (m.author && m.author.bot && String(m.content).startsWith('✅ タスク情報を更新しました')) {
        break;
      }
      recent.unshift(m);
    }

    for (const m of recent) {
      if (m.author && m.author.bot) continue;
      const text = String(m.content || '');

      // !期限 YYYY-MM-DD / !期限 MM/DD / !期限 なし
      const dueMatch = text.match(/[!！]期限\s*(?:[:：]\s*)?(なし|未定|(?:(\d{4})[/-])?(\d{1,2})[/-](\d{1,2}))/);
      if (dueMatch) {
        result.updated = true;
        result.hasDue = true;
        if (dueMatch[1] === 'なし' || dueMatch[1] === '未定') {
          result.dueDate = '';
        } else {
          result.dueDate = parseDueDate(`[${dueMatch[1]}]`) || '';
        }
      }

      // !担当 @ユーザー
      if (/[!！]担当/.test(text) && m.mentions && m.mentions.length > 0) {
        result.updated = true;
        result.hasAssignee = true;
        result.assigneeId = String(m.mentions[0].id);
      }
    }
  } catch (e) { }
  return result;
}

/**
 * 2. 一覧チャンネルの固定メッセージを通常メッセージ（見出し＋広い行間）で更新
 */
function updateDashboardMessage() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('Tasks');
  const configSheet = ss.getSheetByName('Config');
  const rows = sheet.getDataRange().getValues().slice(1);

  const today = new Date();
  today.setHours(0, 0, 0, 0);

  // 未完了のみ抽出し、期限昇順（期限なしは末尾）でソート
  const pending = rows
    .filter(r => r[0] && r[4] !== '完了')
    .sort((a, b) => {
      if (!a[2] && !b[2]) return 0;
      if (!a[2]) return 1;
      if (!b[2]) return -1;
      return new Date(a[2]) - new Date(b[2]);
    });

  const lines = pending.map(r => {
    const threadId = r[0];
    const dueStr = r[2] ? Utilities.formatDate(new Date(r[2]), 'Asia/Tokyo', 'yyyy-MM-dd') : '';
    const assignee = r[3] ? `<@${r[3]}>` : '未定';

    let badge = '📌 期限なし';
    if (dueStr) {
      const dueDate = new Date(dueStr);
      dueDate.setHours(0, 0, 0, 0);
      const diff = Math.round((dueDate - today) / 86400000);
      if (diff < 0) badge = `🚨 **${dueStr} (${Math.abs(diff)}日超過)**`;
      else if (diff === 0) badge = `⚠️ **${dueStr} (今日)**`;
      else if (diff <= 3) badge = `⏳ ${dueStr} (あと${diff}日)`;
      else badge = `📅 ${dueStr}`;
    }
    return `${badge}｜<#${threadId}>（担当: ${assignee}）`;
  });

  const payload = {
    embeds: [{
      title: '📋 未完了タスク一覧（期限順）',
      description: lines.length > 0 ? lines.join('\n') : '現在未完了のタスクはありません。',
      color: 3447003,
      timestamp: new Date().toISOString()
    }]
  };

  const msgId = String(configSheet.getRange('B1').getValue() || '');
  if (msgId) {
    try {
      callDiscordApi(`/channels/${DASHBOARD_CHANNEL_ID}/messages/${msgId}`, 'PATCH', payload);
      return;
    } catch (e) {
      // メッセージが削除されていた場合は新規投稿へフォールバック
    }
  }

  const created = callDiscordApi(`/channels/${DASHBOARD_CHANNEL_ID}/messages`, 'POST', payload);
  configSheet.getRange('B1').setValue(String(created.id));
}

/**
 * 3. 朝9時の定期リマインド（毎日午前9時〜10時のトリガーに設定）
 */
function sendDailyReminders() {
  // 最新のステータスを反映してからチェック
  syncForumTasks();

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('Tasks');
  const rows = sheet.getDataRange().getValues().slice(1);

  const today = new Date();
  today.setHours(0, 0, 0, 0);

  rows.forEach(r => {
    const [threadId, , rawDate, assigneeId, status] = r;
    if (!threadId || status === '完了' || !rawDate) return;

    const dueDate = new Date(rawDate);
    dueDate.setHours(0, 0, 0, 0);
    const diff = Math.round((dueDate - today) / 86400000);
    if (![1, 0, -1, -3].includes(diff)) return;

    const dueStr = Utilities.formatDate(dueDate, 'Asia/Tokyo', 'yyyy-MM-dd');
    const mention = assigneeId ? `<@${assigneeId}> ` : '';
    let content = '';

    if (diff === 1) content = `${mention}⏰ **明日（${dueStr}）** が期限です。`;
    else if (diff === 0) content = `${mention}⚠️ **本日（${dueStr}）** が期限です！`;
    else content = `${mention}🚨 期限（${dueStr}）を **${Math.abs(diff)}日超過** しています。完了したら「${DONE_TAG_NAME}」タグを付けてください。`;

    callDiscordApi(`/channels/${threadId}/messages`, 'POST', { content });
  });
}

function parseDueDate(title) {
  const m = String(title).match(/\[(?:(\d{4})[/-])?(\d{1,2})[/-](\d{1,2})\]/);
  if (!m) return null;
  const now = new Date();
  let year = m[1] ? Number(m[1]) : now.getFullYear();
  const month = Number(m[2]);
  const day = Number(m[3]);
  const dt = new Date(year, month - 1, day);
  if (!m[1] && (now - dt) / 86400000 > 90) {
    dt.setFullYear(year + 1);
  }
  return Utilities.formatDate(dt, 'Asia/Tokyo', 'yyyy-MM-dd');
}

function callDiscordApi(endpoint, method, payload) {
  const options = {
    method: method,
    headers: {
      'Authorization': `Bot ${BOT_TOKEN}`,
      'Content-Type': 'application/json'
    },
    muteHttpExceptions: true
  };
  if (payload) options.payload = JSON.stringify(payload);

  const res = UrlFetchApp.fetch(`${PROXY_URL}/api/v10${endpoint}`, options);
  const code = res.getResponseCode();
  const text = res.getContentText();

  if (code >= 400) {
    throw new Error(`Discord API Error (${code}): ${text.slice(0, 300)}`);
  }

  try {
    return text ? JSON.parse(text) : {};
  } catch (e) {
    throw new Error(`JSON Parse Error (HTTP ${code}): ${text.slice(0, 300)}`);
  }
}