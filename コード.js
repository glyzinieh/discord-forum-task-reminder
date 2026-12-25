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
  const doneTag = (forumInfo.available_tags || []).find(t => t.name === DONE_TAG_NAME);
  const doneTagId = doneTag ? String(doneTag.id) : null;

  // サーバー内のアクティブスレッド一覧を取得して対象フォーラムでフィルタ
  const activeRes = callDiscordApi(`/guilds/${GUILD_ID}/threads/active`, 'GET');
  const activeThreads = (activeRes.threads || []).filter(t => t.parent_id === FORUM_CHANNEL_ID);
  const activeIds = new Set();

  activeThreads.forEach(thread => {
    const threadId = String(thread.id);
    activeIds.add(threadId);
    const wasCompleted = existingMap.has(threadId) && existingMap.get(threadId).values[4] === '完了';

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

    // 完了タグが新たに付いた場合はスレッド内に完了メッセージを投稿
    if (isDoneByTag && !wasCompleted) {
      postCompletionMessage(threadId);
    }

    // 完了タグが付いているのにアーカイブされていないスレッドは自動アーカイブする
    if (isDoneByTag && !thread.archived) {
      try {
        callDiscordApi(`/channels/${threadId}`, 'PATCH', { archived: true });
      } catch (e) {
        console.warn(`スレッド ${threadId} のアーカイブに失敗しました: ${e.message}`);
      }
    }

    // スレッド内の直近メッセージから「!期限」「!担当」「!完了」コマンドを検知して反映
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

        if (cmdUpdate.hasComplete) {
          currentStatus = '完了';
          sheet.getRange(rowNum, 5).setValue(currentStatus);
          postCompletionMessage(threadId);
          if (!thread.archived) {
            try {
              callDiscordApi(`/channels/${threadId}`, 'PATCH', { archived: true });
            } catch (e) {
              console.warn(`スレッド ${threadId} のアーカイブに失敗しました: ${e.message}`);
            }
          }
        } else {
          const dueLabel = currentDue || 'なし';
          callDiscordApi(`/channels/${threadId}/messages`, 'POST', {
            content: `✅ タスク情報を更新しました（期限: **${dueLabel}** / 担当: <@${currentAssignee}>）`
          });
        }
      }
    }

    if (currentStatus === '完了' && !isDoneByTag) {
      applyCompletionTag(threadId, thread.applied_tags || [], doneTagId);
    }
  });

  // アクティブ一覧から消えた（アーカイブされた）スレッドを自動完了にする
  existingMap.forEach((record, threadId) => {
    if (!activeIds.has(threadId) && record.values[4] !== '完了') {
      sheet.getRange(record.row, 5).setValue('完了');
      try {
        const archivedThread = callDiscordApi(`/channels/${threadId}`, 'GET');
        applyCompletionTag(threadId, archivedThread.applied_tags || [], doneTagId);
      } catch (e) {
        console.warn(`スレッド ${threadId} の完了タグ取得に失敗しました: ${e.message}`);
      }
      postCompletionMessage(threadId, true);
    }
  });

  SpreadsheetApp.flush();
  updateDashboardMessage();
}

function applyCompletionTag(threadId, appliedTags, doneTagId) {
  if (!doneTagId) {
    console.warn(`フォーラムに「${DONE_TAG_NAME}」タグが見つかりません。`);
    return;
  }

  const tags = appliedTags.map(String);
  if (tags.includes(doneTagId)) return;

  try {
    callDiscordApi(`/channels/${threadId}`, 'PATCH', {
      applied_tags: [...new Set([...tags, doneTagId])]
    });
  } catch (e) {
    console.warn(`スレッド ${threadId} への完了タグ付与に失敗しました: ${e.message}`);
  }
}

/**
 * スレッド内に完了メッセージを投稿
 * @param {boolean} unarchive - アーカイブ済みスレッドの場合は一時的にアーカイブを解除
 */
function postCompletionMessage(threadId, unarchive = false) {
  try {
    if (unarchive) {
      callDiscordApi(`/channels/${threadId}`, 'PATCH', { archived: false });
    }
    callDiscordApi(`/channels/${threadId}/messages`, 'POST', {
      content: `🎉 **タスクが完了しました！**\nおつかれさまでした。`
    });
  } catch (e) {
    console.warn(`スレッド ${threadId} への完了メッセージ投稿に失敗しました: ${e.message}`);
  } finally {
    if (unarchive) {
      try {
        callDiscordApi(`/channels/${threadId}`, 'PATCH', { archived: true });
      } catch (e) {
        console.warn(`スレッド ${threadId} の再アーカイブに失敗しました: ${e.message}`);
      }
    }
  }
}

/**
 * スレッド内の最新メッセージから「!期限」「!担当」「!完了」コマンドを解析
 */
function checkThreadCommands(threadId) {
  const result = { updated: false, hasDue: false, dueDate: '', hasAssignee: false, assigneeId: '', hasComplete: false };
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

      // !完了
      if (/[!！]完了/.test(text)) {
        result.updated = true;
        result.hasComplete = true;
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

  const urgentItems = [];   // 期限超過・今日
  const upcomingItems = []; // 1〜7日以内
  const laterItems = [];    // 8日以降
  const noDueItems = [];    // 期限なし

  pending.forEach(r => {
    const threadId = r[0];
    const assignee = r[3] ? `<@${r[3]}>` : '未定';

    if (!r[2]) {
      noDueItems.push(`<#${threadId}>\n 担当: ${assignee}`);
      return;
    }

    const dueDate = new Date(r[2]);
    dueDate.setHours(0, 0, 0, 0);
    const diff = Math.round((dueDate - today) / 86400000);
    const shortDate = Utilities.formatDate(dueDate, 'Asia/Tokyo', 'M/d');

    if (diff < 0) {
      urgentItems.push(`**${shortDate}（${Math.abs(diff)}日超過）**｜<#${threadId}>\n 担当: ${assignee}`);
    } else if (diff === 0) {
      urgentItems.push(`**${shortDate}（今日）**｜<#${threadId}>\n 担当: ${assignee}`);
    } else if (diff <= 7) {
      upcomingItems.push(`**${shortDate}**（あと${diff}日）｜<#${threadId}>\n 担当: ${assignee}`);
    } else {
      laterItems.push(`**${shortDate}**｜<#${threadId}>\n 担当: ${assignee}`);
    }
  });

  // セクションごとのブロック配列を作成（タスク間は空行 \n\n で行間を広げる）
  const blocks = [];
  blocks.push(`# 📋 未完了タスク一覧（全 ${pending.length} 件）`);

  if (pending.length === 0) {
    blocks.push('🎉 現在未完了のタスクはありません！');
  } else {
    const pushSection = (heading, items) => {
      if (items.length === 0) return;
      blocks.push(`\n## ${heading}`);
      items.forEach(item => blocks.push(item));
    };

    pushSection('🚨 期限超過・本日締切', urgentItems);
    pushSection('⏳ 直近7日以内', upcomingItems);
    pushSection('📅 今後の予定（8日以降）', laterItems);
    pushSection('📌 期限未設定', noDueItems);
  }

  const nowStr = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'M/d HH:mm');
  const sheetUrl = ss.getUrl();
  blocks.push([
    '\n---',
    '### 💡 期限・担当の変更＆完了方法',
    '• **期限変更：** スレッド内で `!期限 12/15` または `!期限 なし` と送信',
    '• **担当変更：** スレッド内で `!担当 @メンバー` と送信',
    `• **完了にする：** スレッド内で \`!完了\` と送信、または \`${DONE_TAG_NAME}\` タグを付ける（自動でアーカイブされます / アーカイブでも完了扱い）`,
    `• **直接編集：** <${sheetUrl}>（※同期まで最大30分 / 最終同期: ${nowStr}）`
  ].join('\n'));

  // 通常メッセージの2000文字制限に合わせてチャンク分割（ゆとりを持って1800文字基準）
  const chunks = [];
  let current = '';
  blocks.forEach(block => {
    const separator = current ? '\n\n' : '';
    if ((current + separator + block).length > 1800) {
      if (current) chunks.push(current);
      current = block;
    } else {
      current += separator + block;
    }
  });
  if (current) chunks.push(current);

  // 既存メッセージID群（カンマ区切り）を取得して順番に更新・新規投稿・余剰削除
  const rawIds = String(configSheet.getRange('B1').getValue() || '');
  const oldIds = rawIds ? rawIds.split(',').map(s => s.trim()).filter(Boolean) : [];
  const newIds = [];

  for (let i = 0; i < chunks.length; i++) {
    const payload = {
      content: chunks[i],
      allowed_mentions: { parse: [] } // 一覧更新のたびに全員へメンション通知が飛ばないように抑制
    };

    let updated = false;
    if (oldIds[i]) {
      try {
        callDiscordApi(`/channels/${DASHBOARD_CHANNEL_ID}/messages/${oldIds[i]}`, 'PATCH', payload);
        newIds.push(oldIds[i]);
        updated = true;
      } catch (e) { }
    }

    if (!updated) {
      const created = callDiscordApi(`/channels/${DASHBOARD_CHANNEL_ID}/messages`, 'POST', payload);
      newIds.push(String(created.id));
    }
  }

  // タスクが減って不要になった古い分割メッセージがあれば削除
  for (let i = chunks.length; i < oldIds.length; i++) {
    try {
      callDiscordApi(`/channels/${DASHBOARD_CHANNEL_ID}/messages/${oldIds[i]}`, 'DELETE');
    } catch (e) { }
  }

  configSheet.getRange('B1').setValue(newIds.join(','));
}

/**
 * 3. 朝9時の定期リマインド（毎日午前9時〜10時のトリガーに設定）
 */
function sendDailyReminders() {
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

    const dueStr = Utilities.formatDate(dueDate, 'Asia/Tokyo', 'M/d');
    const mention = assigneeId ? `<@${assigneeId}> ` : '';
    let content = '';

    if (diff === 1) content = `${mention}⏰ **明日（${dueStr}）** が期限です。`;
    else if (diff === 0) content = `${mention}⚠️ **本日（${dueStr}）** が期限です！`;
    else content = `${mention}🚨 期限（${dueStr}）を **${Math.abs(diff)}日超過** しています。完了したらスレッド内で \`!完了\` と送信するか、「${DONE_TAG_NAME}」タグを付けてください。`;

    postReminder(threadId, content);
  });
}

function getReminderMessageIds() {
  try {
    const value = PROPS.getProperty('LAST_REMINDER_MESSAGE_IDS');
    const ids = value ? JSON.parse(value) : {};
    return ids && typeof ids === 'object' && !Array.isArray(ids) ? ids : {};
  } catch (e) {
    return {};
  }
}

function saveReminderMessageIds(ids) {
  PROPS.setProperty('LAST_REMINDER_MESSAGE_IDS', JSON.stringify(ids));
}

function postReminder(threadId, content) {
  const ids = getReminderMessageIds();
  const key = String(threadId);
  const previousId = ids[key];

  if (previousId) {
    try {
      callDiscordApi(`/channels/${threadId}/messages/${previousId}`, 'DELETE');
      delete ids[key];
      saveReminderMessageIds(ids);
    } catch (e) {
      console.warn(`前回のリマインド ${previousId} の削除に失敗しました: ${e.message}`);
    }
  }

  const created = callDiscordApi(`/channels/${threadId}/messages`, 'POST', { content });
  ids[key] = String(created.id);
  saveReminderMessageIds(ids);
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
