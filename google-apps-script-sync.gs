/**
 * 「快記 AI 記帳」Google Sheet 自動備份 + Gmail 信用卡每週勾稽腳本 (Google Apps Script)
 *
 * 【安裝步驟】
 * 1. 開啟一個新的 Google 試算表，點上方選單「擴充功能」→「Apps Script」。
 * 2. 將本檔案所有程式碼貼上覆蓋預設內容，按 Ctrl+S 儲存。
 * 3. 點右上角「部署」→「新增部署作業」→ 類型選「網頁應用程式」：
 *    - 執行身分：我（你的 Google 帳號）
 *    - 誰可以存取：所有人（僅供你本人的 App 透過此專屬網址同步）
 *    複製產生的「網頁應用程式網址」，貼回「快記 AI 記帳」的「☁️ 雲端同步」設定中。
 * 4. 【設定每週自動 Gmail 信用卡勾稽提醒】
 *    點左側時鐘圖示「觸發條件」→「新增觸發條件」：
 *    - 選擇要執行的函式：weeklyReconcileAndNotify
 *    - 活動來源：時間驅動 → 週計時器（例如：每週日 上午 9 點至 10 點）
 */

const SHEET_TX = '記帳明細備份';
const SHEET_RAW = 'JSON完整備份';
const SHEET_RECON = '信用卡對帳紀錄';

// 預設 Gmail 搜尋條件與大筆漏記提醒門檻（台幣）
const DEFAULT_GMAIL_QUERY = '(刷卡通知 OR 消費通知 OR 信用卡帳單 OR 刷卡消費) newer_than:35d';
const DEFAULT_LARGE_SPEND_THRESHOLD = 1000;

function doPost(e) {
  try {
    const payload = JSON.parse(e.postData.contents || '{}');
    if (payload.action === 'backup') {
      const result = saveBackupToSheet(payload.transactions || [], payload.meta || {});
      return jsonResponse({ ok: true, ...result });
    }
    if (payload.action === 'reconcile') {
      const threshold = Number(payload.threshold) || DEFAULT_LARGE_SPEND_THRESHOLD;
      const query = payload.gmailQuery || DEFAULT_GMAIL_QUERY;
      const txs = Array.isArray(payload.transactions) ? payload.transactions : loadBackupFromSheet();
      const report = reconcileCreditCards(txs, query, threshold);
      return jsonResponse({ ok: true, report });
    }
    return jsonResponse({ ok: false, error: '未知的操作類型' });
  } catch (err) {
    return jsonResponse({ ok: false, error: String(err) });
  }
}

function doGet(e) {
  try {
    const action = (e && e.parameter && e.parameter.action) || 'status';
    if (action === 'restore') {
      const transactions = loadBackupFromSheet();
      return jsonResponse({ ok: true, transactions, count: transactions.length });
    }
    if (action === 'reconcile') {
      const threshold = Number(e.parameter.threshold) || DEFAULT_LARGE_SPEND_THRESHOLD;
      const query = e.parameter.gmailQuery || DEFAULT_GMAIL_QUERY;
      const transactions = loadBackupFromSheet();
      const report = reconcileCreditCards(transactions, query, threshold);
      return jsonResponse({ ok: true, report });
    }
    return jsonResponse({ ok: true, service: 'Smart Ledger Cloud Sync & Gmail Reconciler', time: new Date().toISOString() });
  } catch (err) {
    return jsonResponse({ ok: false, error: String(err) });
  }
}

function jsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

/** 將記帳資料同時寫入可閱讀明細表與 JSON 完整備份表 */
function saveBackupToSheet(transactions, meta) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let txSheet = ss.getSheetByName(SHEET_TX) || ss.insertSheet(SHEET_TX);
  let rawSheet = ss.getSheetByName(SHEET_RAW) || ss.insertSheet(SHEET_RAW);

  txSheet.clearContents();
  const headers = ['交易編號', '日期', '店家/地點', '支付方式', '專區', '旅程名稱', '品項名稱', '分類', '台幣金額', '原幣別', '原幣金額', '匯率', '原文備註', '來源'];
  const rows = [headers];

  transactions.forEach(tx => {
    const payLabel = tx.paymentMethod === 'card' ? '信用卡' : '現金';
    const zoneLabel = tx.isTravel ? '海外旅遊' : '日常記帳';
    (tx.items || []).forEach(it => {
      rows.push([
        tx.id || '',
        tx.date || '',
        tx.merchant || '',
        payLabel,
        zoneLabel,
        tx.tripName || '',
        it.name || '',
        it.category || '其他',
        Number(it.amount) || 0,
        tx.currency || 'TWD',
        it.originalAmount != null ? Number(it.originalAmount) : '',
        tx.exchangeRate || '',
        it.originalText || '',
        tx.source || ''
      ]);
    });
  });

  txSheet.getRange(1, 1, rows.length, headers.length).setValues(rows);
  txSheet.setFrozenRows(1);

  const nowStr = new Date().toISOString();
  rawSheet.clearContents();
  rawSheet.getRange(1, 1, 1, 3).setValues([['最後備份時間', '筆數', 'JSON資料']]);
  // 若資料量大於 45,000 字元則自動分段儲存避免儲存格上限
  const jsonStr = JSON.stringify(transactions);
  const chunkSize = 40000;
  const chunks = [];
  for (let i = 0; i < jsonStr.length; i += chunkSize) {
    chunks.push([nowStr, transactions.length, jsonStr.slice(i, i + chunkSize)]);
  }
  if (chunks.length === 0) chunks.push([nowStr, 0, '[]']);
  rawSheet.getRange(2, 1, chunks.length, 3).setValues(chunks);

  return { backedUpAt: nowStr, txCount: transactions.length, rowCount: rows.length - 1 };
}

function loadBackupFromSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const rawSheet = ss.getSheetByName(SHEET_RAW);
  if (!rawSheet || rawSheet.getLastRow() < 2) return [];
  const vals = rawSheet.getRange(2, 3, rawSheet.getLastRow() - 1, 1).getValues();
  const joined = vals.map(r => r[0] || '').join('');
  return joined ? JSON.parse(joined) : [];
}

/** 掃描 Gmail 信用卡消費通知／帳單並與 App 信用卡消費勾稽 */
function reconcileCreditCards(transactions, gmailQuery, largeSpendThreshold) {
  const threads = GmailApp.search(gmailQuery || DEFAULT_GMAIL_QUERY, 0, 40);
  const emailCharges = [];

  threads.forEach(thread => {
    const msgs = thread.getMessages();
    msgs.forEach(msg => {
      const subject = msg.getSubject() || '';
      const body = msg.getPlainBody() || '';
      const combined = subject + '\n' + body;
      const dateStr = Utilities.formatDate(msg.getDate(), Session.getScriptTimeZone(), 'yyyy-MM-dd');

      // 擷取台幣消費金額（支援 NT$ 1,280 / TWD 1,280 / 新台幣 1,280 元 / 消費 1,280 元）
      const amtRegex = /(?:NT\$|TWD|新台幣|台幣|消費(?:金額)?|刷卡(?:金額)?)\s*[:：]?\s*\$?\s*([0-9]{1,3}(?:,[0-9]{3})+|[0-9]{2,6})(?:\.\d+)?\s*(?:元)?/gi;
      let m;
      const seenAmounts = new Set();
      while ((m = amtRegex.exec(combined)) !== null) {
        const amt = parseInt(m[1].replace(/,/g, ''), 10);
        if (amt >= 10 && amt <= 500000 && !seenAmounts.has(amt)) {
          seenAmounts.add(amt);
          // 嘗試擷取特約商店名稱
          const merchMatch = combined.match(/(?:特約商店|消費商店|商家名稱|店家|消費地點)\s*[:：]\s*([^\r\n]{2,30})/);
          emailCharges.push({
            id: msg.getId() + '_' + amt,
            date: dateStr,
            amount: amt,
            merchant: merchMatch ? merchMatch[1].trim() : subject.slice(0, 32),
            subject: subject.slice(0, 60)
          });
        }
      }
    });
  });

  // 篩出近 35 天內 App 標記為信用卡的消費
  const cutoff = new Date();
  cutoff.setDate(cutoff.getDate() - 35);
  const cardTxs = (transactions || [])
    .filter(tx => tx.paymentMethod === 'card' && new Date(tx.date) >= cutoff)
    .map(tx => ({
      id: tx.id,
      date: tx.date,
      merchant: tx.merchant,
      amount: (tx.items || []).reduce((s, it) => s + (Number(it.amount) || 0), 0)
    }));

  const usedEmailIdx = new Set();
  const matched = [];
  const unmatchedApp = [];

  cardTxs.forEach(tx => {
    const txTime = new Date(tx.date).getTime();
    let bestIdx = -1;
    for (let i = 0; i < emailCharges.length; i++) {
      if (usedEmailIdx.has(i)) continue;
      const ec = emailCharges[i];
      const dayDiff = Math.abs(txTime - new Date(ec.date).getTime()) / 86400000;
      const amtDiff = Math.abs(tx.amount - ec.amount);
      if (dayDiff <= 3 && (amtDiff <= 5 || amtDiff / Math.max(1, tx.amount) <= 0.03)) {
        bestIdx = i;
        break;
      }
    }
    if (bestIdx !== -1) {
      usedEmailIdx.add(bestIdx);
      matched.push({ appTx: tx, emailCharge: emailCharges[bestIdx] });
    } else {
      unmatchedApp.push(tx);
    }
  });

  const missedLargeCharges = emailCharges.filter((ec, idx) =>
    !usedEmailIdx.has(idx) && ec.amount >= largeSpendThreshold
  );

  const report = {
    checkedAt: new Date().toISOString(),
    threshold: largeSpendThreshold,
    matchedCount: matched.length,
    unmatchedApp,
    missedLargeCharges
  };

  // 將對帳摘要紀錄到試算表
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let reconSheet = ss.getSheetByName(SHEET_RECON) || ss.insertSheet(SHEET_RECON);
  if (reconSheet.getLastRow() === 0) {
    reconSheet.appendRow(['對帳時間', '已勾稽筆數', 'App未勾稽筆數', 'Gmail大筆漏記筆數', '摘要']);
  }
  reconSheet.appendRow([
    report.checkedAt,
    report.matchedCount,
    unmatchedApp.length,
    missedLargeCharges.length,
    `未勾稽：${unmatchedApp.map(x => x.merchant + '($' + x.amount + ')').join('、') || '無'} | 漏記：${missedLargeCharges.map(x => x.merchant + '($' + x.amount + ')').join('、') || '無'}`
  ]);

  return report;
}

/** 每週定時觸發函式：自動執行 Gmail 信用卡勾稽，若有異常立即寄信提醒 */
function weeklyReconcileAndNotify() {
  const transactions = loadBackupFromSheet();
  const report = reconcileCreditCards(transactions, DEFAULT_GMAIL_QUERY, DEFAULT_LARGE_SPEND_THRESHOLD);

  if (report.unmatchedApp.length === 0 && report.missedLargeCharges.length === 0) {
    return; // 全部勾稽完成，不打擾使用者
  }

  const email = Session.getActiveUser().getEmail();
  const lines = [
    '【快記 AI 記帳｜每週信用卡自動對帳提醒】',
    `檢查時間：${report.checkedAt}`,
    `✅ 已成功勾稽：${report.matchedCount} 筆`,
    ''
  ];

  if (report.unmatchedApp.length > 0) {
    lines.push(`⚠️ App 標記為「信用卡」但未在 Gmail 勾稽到的紀錄（${report.unmatchedApp.length} 筆）：`);
    report.unmatchedApp.forEach(tx => {
      lines.push(`  - ${tx.date}｜${tx.merchant}｜NT$ ${tx.amount}`);
    });
    lines.push('');
  }

  if (report.missedLargeCharges.length > 0) {
    lines.push(`🔔 Gmail 發現超過 NT$ ${report.threshold} 但 App 尚未記帳的刷卡（${report.missedLargeCharges.length} 筆）：`);
    report.missedLargeCharges.forEach(ec => {
      lines.push(`  - ${ec.date}｜${ec.merchant}｜NT$ ${ec.amount}（信件：${ec.subject}）`);
    });
    lines.push('');
  }

  lines.push('請打開「快記 AI 記帳」→「☁️ 雲端同步」查看完整對帳結果並一鍵補記。');
  MailApp.sendEmail(email, '【快記 AI 記帳】每週信用卡對帳異常／漏記提醒', lines.join('\n'));
}
