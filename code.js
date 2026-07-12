/**
 * File Code.gs
 * YBOX EMAIL TOOL V4.1
 * - Dùng sheet active (không tạo mới)
 * - Gmail Drafts làm source nội dung
 * - Cá nhân hóa theo tên cột thực tế
 * - Gửi test trước khi gửi hàng loạt
 * - Validate biến / nội dung rỗng / email đã gửi trước khi gửi thật
 * - Tự bảo vệ khỏi timeout 6 phút bằng cách dồn phần còn lại vào hàng đợi
 */

const SHEET_QUEUE = 'Email_Queue';
const SYSTEM_COLUMNS = ['Status', 'Last_Sent']; // Các cột hệ thống, không dùng làm biến
const MAX_RUNTIME_MS = 4.5 * 60 * 1000; // Dừng gửi sớm để tránh timeout 6 phút của Apps Script
const SENT_STATUS = 'Đã gửi';
const EMAIL_COLUMN_PROP = 'YBOX_EMAIL_COLUMN';

// --- COLUMN HELPERS ---

function colLetterFromIndex(idx) {
  let s = '';
  let n = idx + 1;
  while (n > 0) {
    const r = (n - 1) % 26;
    s = String.fromCharCode(65 + r) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}

function getEmailColumnOverride() {
  try {
    return PropertiesService.getDocumentProperties().getProperty(EMAIL_COLUMN_PROP);
  } catch (e) {
    return null;
  }
}

function setEmailColumnOverride(colName) {
  PropertiesService.getDocumentProperties().setProperty(EMAIL_COLUMN_PROP, colName);
}

/**
 * Chọn cột email: ưu tiên cột user đã xác nhận (override),
 * nếu không có thì auto-detect theo từ khóa "email".
 */
function getEmailColumnIndex(sheet, colMap) {
  const override = getEmailColumnOverride();
  if (override && colMap[override] !== undefined) return colMap[override];
  return findEmailColumn(colMap);
}

function collectDuplicates(members) {
  const groups = {};
  members.forEach(m => {
    if (m.emailValid === false || !m.email) return;
    const key = m.email.toLowerCase();
    if (!groups[key]) groups[key] = { email: m.email, rows: [] };
    groups[key].rows.push(m.rowIndex);
  });
  return Object.keys(groups)
    .filter(k => groups[k].rows.length > 1)
    .map(k => ({ email: groups[k].email, rows: groups[k].rows, count: groups[k].rows.length }));
}

// --- UI & SETUP ---
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('🚀 YBOX Tool')
    .addItem('Mở công cụ gửi Email', 'openSidebar')
    .addToUi();
}

function openSidebar() {
  const html = HtmlService.createHtmlOutputFromFile('Sidebar')
    .setTitle('YBOX - Gửi Email')
    .setWidth(480);
  SpreadsheetApp.getUi().showSidebar(html);
}

// --- API LẤY DỮ LIỆU ---

/**
 * Lấy sheet đang active và đảm bảo có cột Status/Last_Sent
 */
function getActiveMemberSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getActiveSheet();

  if (!sheet || sheet.getName() === SHEET_QUEUE) {
    throw new Error('Vui lòng mở sheet chứa danh sách thành viên trước khi dùng tool.');
  }

  ensureRequiredColumns(sheet);
  return sheet;
}

/**
 * Điểm 3: Đọc sheet Email_Queue, gộp các dòng theo ID thành từng "đợt gửi".
 * Trả về danh sách batch (cả đã gửi + chưa gửi) để frontend hiển thị.
 */
function getScheduledBatches() {
  try {
    const sheet = getOrCreateQueueSheet();
    const data = sheet.getDataRange().getValues();
    if (data.length < 2) return { batches: [] };

    const groups = {};
    for (let i = 1; i < data.length; i++) {
      const [id, email, rowIndex, subject, , , schedDate, status, triggerId] = data[i];
      if (!id) continue;
      if (!groups[id]) {
        groups[id] = {
          id: id,
          subject: subject || '(Không có tiêu đề)',
          scheduledTime: schedDate ? new Date(schedDate).getTime() : 0,
          recipients: [],
          done: 0,
          pending: 0
        };
      }
      groups[id].recipients.push({
        email: email || '',
        rowIndex: rowIndex,
        status: status || 'Chưa gửi',
        sent: status === SENT_STATUS
      });
      if (status === SENT_STATUS) groups[id].done++; else groups[id].pending++;
    }

    const batches = Object.keys(groups).map(k => groups[k]);
    // Sắp xếp: chưa gửi trước, rồi theo thời gian tăng dần
    batches.sort((a, b) => {
      if ((a.pending > 0) !== (b.pending > 0)) return a.pending > 0 ? -1 : 1;
      return a.scheduledTime - b.scheduledTime;
    });
    return { batches: batches };
  } catch (e) {
    Logger.log(e);
    return { batches: [], error: e.message };
  }
}

/**
 * Thêm cột Status/Last_Sent nếu thiếu (không tạo sheet mới)
 */
function ensureRequiredColumns(sheet) {
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  const headersStr = headers.map(h => String(h || '').trim());

  const colsToAdd = [];
  SYSTEM_COLUMNS.forEach(col => {
    if (!headersStr.includes(col)) colsToAdd.push(col);
  });

  if (colsToAdd.length > 0) {
    const startCol = headers.length + 1;
    sheet.getRange(1, startCol, 1, colsToAdd.length).setValues([colsToAdd]);
    sheet.getRange(1, startCol, 1, colsToAdd.length)
         .setFontWeight('bold')
         .setBackground('#fff3cd')
         .setNote('Cột hệ thống - Tự động tạo bởi YBOX Tool');
  }
}

/**
 * Lấy danh sách tên cột khả dụng để tạo biến cá nhân hóa
 */
function getAvailableVariables() {
  try {
    const sheet = getActiveMemberSheet();
    const lastCol = sheet.getLastColumn();
    if (lastCol === 0) return []; // Không có cột nào

    const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
    if (!headers || headers.length === 0) return [];

    return headers
      .map(h => String(h || '').trim())
      .filter(h => h && !SYSTEM_COLUMNS.includes(h));
  } catch (e) {
    console.error("Lỗi lấy tên cột:", e);
    return [];
  }
}

/**
 * Map tên cột -> chỉ số cột
 */
function buildColumnMap(sheet) {
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  const map = {};
  headers.forEach((h, idx) => {
    const name = String(h || '').trim();
    if (name) map[name] = idx;
  });
  return map;
}

/**
 * Lấy danh sách thành viên với dynamic column mapping
 */
function getMemberList() {
  const sheet = getActiveMemberSheet();
  const colMap = buildColumnMap(sheet);

  // Chọn cột email (override nếu user đã xác nhận, không thì auto-detect)
  const emailCol = getEmailColumnIndex(sheet, colMap);
  if (emailCol === null) {
    throw new Error('Sheet phải có 1 cột chứa "Email" (không phân biệt hoa thường).');
  }

  const data = sheet.getDataRange().getValues();
  const members = [];

  // Đánh dấu email trùng (không xóa, chỉ cảnh báo)
  const emailSeen = {};
  const dupRowSet = new Set();
  for (let i = 1; i < data.length; i++) {
    const rawEmail = String(data[i][emailCol] || '').trim();
    if (!rawEmail) continue;
    const key = rawEmail.toLowerCase();
    if (emailSeen[key]) {
      dupRowSet.add(emailSeen[key]);
      dupRowSet.add(i);
    } else {
      emailSeen[key] = i;
    }
  }

  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    const email = String(row[emailCol] || '').trim();
    if (!email) continue;

    // Build member object với TẤT CẢ cột làm dữ liệu cá nhân hóa
    const member = { rowIndex: i, _data: {} };
    Object.keys(colMap).forEach(colName => {
      member._data[colName] = String(row[colMap[colName]] || '').trim();
    });
    member.email = member._data[Object.keys(colMap).find(k => colMap[k] === emailCol)] || email;
    member.emailValid = isValidEmail(member.email);
    member.isDuplicateEmail = dupRowSet.has(i);

    // Lấy tên hiển thị: ưu tiên cột có chữ "tên", "name", "họ"
    member.displayName = findDisplayName(member._data) || member.email;
    member.status = member._data['Status'] || 'Chưa gửi';
    member.alreadySent = member.status === SENT_STATUS;

    members.push(member);
  }

  return members;
}

function findEmailColumn(colMap) {
  const keys = Object.keys(colMap);
  const emailKey = keys.find(k => k.toLowerCase().includes('email'));
  return emailKey ? colMap[emailKey] : null;
}

function findDisplayName(data) {
  const keys = Object.keys(data);
  // Ưu tiên cao -> thấp
  const priorityKeys = ['Tên', 'Name', 'Họ tên', 'Full Name', 'FirstName', 'LastName', 'FullName'];
  for (const key of priorityKeys) {
    if (data[key]) return data[key];
  }
  // Tìm kiếm mềm theo từ khóa
  const nameKey = keys.find(k => {
    const lower = k.toLowerCase();
    return lower.includes('tên') || lower.includes('name') || lower.includes('họ');
  });
  if (nameKey) return data[nameKey];

  // Fallback: lấy cột đầu tiên có dữ liệu (trừ Email)
  const fallbackKey = keys.find(k => k.toLowerCase() !== 'email' && data[k]);
  return fallbackKey ? data[fallbackKey] : null;
}

// --- GMAIL DRAFTS API ---

/**
 * Hàm kiểm tra và kích hoạt OAuth Permission
 * Gọi ngay khi mở sidebar để đảm bảo user đã cấp quyền Gmail
 */
function triggerOAuth() {
  try {
    // Gọi 1 API Gmail bất kỳ để trigger OAuth prompt nếu chưa cấp
    GmailApp.getInboxUnreadCount();
    // Gọi thêm getDrafts() vì đọc draft cần scope rộng hơn (mail.google.com)
    // so với chỉ đọc inbox - nếu thiếu scope, lỗi sẽ nổi ra ngay ở đây.
    GmailApp.getDrafts();
    return { success: true };
  } catch (e) {
    return { success: false, error: e.message };
  }
}

/**
 * Lấy danh sách drafts với error handling đầy đủ
 */
/**
 * Lấy danh sách drafts — dùng Gmail API nâng cao (advanced service) để đọc
 * tiêu đề ổn định. Nếu service chưa bật, fallback sang GmailApp.
 */
function getDraftsList() {
  try {
    let draftsMeta = [];
    let usedAdvanced = false;

    try {
      draftsMeta = Gmail.Users.Drafts.list('me', { format: 'metadata' }).drafts || [];
      usedAdvanced = true;
    } catch (apiErr) {
      // Advanced service chưa bật -> dùng GmailApp
      const drafts = GmailApp.getDrafts();
      const totalCount = drafts ? drafts.length : 0;
      if (totalCount === 0) {
        return {
          success: true, drafts: [], totalCount: 0, parseFailures: 0,
          message: '📭 Không tìm thấy thư nháp nào trong tài khoản Gmail đang chạy script. ' +
            'Nếu bạn chắc chắn có nháp, hãy kiểm tra tài khoản Google đang mở spreadsheet có TRÙNG với tài khoản chứa thư nháp không?'
        };
      }
      return buildDraftsFromGmailApp(drafts);
    }

    const totalCount = draftsMeta.length;
    if (totalCount === 0) {
      return {
        success: true, drafts: [], totalCount: 0, parseFailures: 0,
        message: '📭 Không tìm thấy thư nháp nào trong tài khoản Gmail đang chạy script. ' +
          'Nếu bạn chắc chắn có nháp, hãy kiểm tra tài khoản Google đang mở spreadsheet có TRÙNG với tài khoản chứa thư nháp không?'
      };
    }

    let parseFailures = 0;
    const result = draftsMeta.map(d => {
      try {
        const id = d.id;
        const msg = d.message || {};
        // Ưu tiên lấy Subject từ metadata headers; nếu rỗng, thử GmailApp
        let subject = extractHeader(msg, 'Subject');
        if (!subject) {
          try { subject = GmailApp.getDraft(id).getMessage().getSubject(); } catch (e2) { subject = ''; }
        }
        subject = subject || '(Không có tiêu đề)';
        const snippet = cleanSnippet(msg.snippet || '');
        return { id: id, subject: subject, snippet: snippet };
      } catch (e) {
        Logger.log('Draft meta parse error: ' + e.message);
        parseFailures++;
        return { id: d.id, subject: '(Không đọc được nháp)', snippet: '' };
      }
    });

    const payload = { success: true, drafts: result, totalCount: totalCount, parseFailures: parseFailures };
    if (parseFailures === totalCount) {
      payload.message = '⚠️ Tìm thấy ' + totalCount + ' thư nháp nhưng không đọc được tiêu đề nháp nào.';
    } else if (parseFailures > 0) {
      payload.message = 'ℹ️ Có ' + parseFailures + '/' + totalCount + ' thư nháp không đọc được tiêu đề.';
    }
    return payload;

  } catch (e) {
    const errMsg = (e.message || '').toLowerCase();
    if (errMsg.includes('not authorized') || errMsg.includes('permission') || errMsg.includes('authorization')) {
      return {
        success: false, errorType: 'PERMISSION',
        message: '🔒 Script chưa được cấp đủ quyền đọc Gmail (cần scope "https://mail.google.com/"). Hãy mở Extensions → Apps Script → Project Settings → appsscript.json, thêm scope đó, rồi chạy hàm "triggerOAuth" trực tiếp trong trình soạn thảo (KHÔNG phải trong sidebar này) để cấp quyền lại. Sau đó mở lại sidebar.'
      };
    }
    if (errMsg.includes('service invoked') || errMsg.includes('quota')) {
      return { success: false, errorType: 'QUOTA', message: '⚠️ Đã vượt giới hạn gọi Gmail API. Hãy đợi 1-2 phút rồi thử lại.' };
    }
    return { success: false, errorType: 'UNKNOWN', message: '❌ Lỗi không xác định: ' + e.message };
  }
}

function buildDraftsFromGmailApp(drafts) {
  let parseFailures = 0;
  const result = drafts.map(d => {
    try {
      const msg = d.getMessage();
      return { id: d.getId(), subject: msg.getSubject() || '(Không có tiêu đề)', snippet: cleanSnippet(msg.getSnippet() || '') };
    } catch (msgErr) {
      Logger.log('Draft parse error: ' + msgErr.message);
      parseFailures++;
      return { id: d.getId(), subject: '(Không đọc được nháp)', snippet: '' };
    }
  });
  return { success: true, drafts: result, totalCount: drafts.length, parseFailures: parseFailures };
}

/**
 * Làm sạch snippet để hiển thị đẹp
 */
function extractHeader(msg, name) {
  const headers = (msg && msg.payload && msg.payload.headers) || [];
  const h = headers.find(x => x.name && x.name.toLowerCase() === name.toLowerCase());
  return h ? h.value : '';
}

/**
 * Làm sạch snippet để hiển thị đẹp
 */
function cleanSnippet(snippet) {
  if (!snippet) return '';
  return snippet
    .replace(/&nbsp;/g, ' ')
    .replace(/&amp;/g, '&')
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&#39;/g, "'")
    .replace(/&quot;/g, '"')
    .replace(/\s+/g, ' ')
    .trim()
    .substring(0, 80);
}

function getDraftContent(draftId) {
  try {
    // Ưu tiên GmailApp vì trả plainBody + htmlBody chuẩn, tin cậy.
    // Gmail API advanced chỉ dùng làm dự phòng nếu GmailApp lỗi.
    try {
      const draft = GmailApp.getDraft(draftId);
      const m = draft.getMessage();
      return {
        subject: m.getSubject() || '',
        plainBody: m.getPlainBody() || '',
        htmlBody: m.getBody() || ''
      };
    } catch (gErr) {
      // Dự phòng: Gmail API advanced
      const draft = Gmail.Users.Drafts.get('me', draftId, { format: 'full' });
      const msg = draft.message || {};
      const subject = extractHeader(msg, 'Subject') || '';
      const plainBody = msg.textPlain || (msg.payload && msg.payload.textPlain) || '';
      let htmlBody = '';
      if (msg.html) {
        htmlBody = msg.html;
      } else if (msg.payload) {
        htmlBody = extractHtmlFromParts(msg.payload);
      }
      if (!subject) {
        try { subject = GmailApp.getDraft(draftId).getMessage().getSubject() || ''; } catch (e3) { /* ignore */ }
      }
      return { subject: subject, plainBody: plainBody, htmlBody: htmlBody };
    }
  } catch (e) {
    throw new Error('Lỗi đọc thư nháp: ' + e.message);
  }
}

function extractHtmlFromParts(payload) {
  if (!payload) return '';
  if (payload.mimeType === 'text/html' && payload.body && payload.body.data) {
    return _b64decode(payload.body.data);
  }
  if (payload.parts && payload.parts.length) {
    for (const part of payload.parts) {
      const html = extractHtmlFromParts(part);
      if (html) return html;
    }
  }
  return '';
}

function _b64decode(data) {
  try {
    return Utilities.newBlob(Utilities.base64DecodeWebSafe(data)).getDataAsString();
  } catch (e) {
    return '';
  }
}

// --- TEMPLATE PARSING (ĐỘNG THEO TÊN CỘT) ---

function parseTemplateDynamic(templateStr, memberData) {
  if (!templateStr) return '';

  let result = templateStr;
  const data = memberData._data || {};

  // [FIX TC-30] Thay thế {{Tên Cột}} bằng giá trị thực tế (escape HTML mặc định)
  // Dùng {{!Tên Cột}} để giữ raw HTML (không escape)
  Object.keys(data).forEach(colName => {
    if (SYSTEM_COLUMNS.includes(colName)) return;

    // {{!Tên Cột}} — raw HTML, không escape (xử lý trước để không bị trùng với {{Tên Cột}})
    const rawPlaceholder = `{{!${colName}}}`;
    const rawEscaped = rawPlaceholder.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    result = result.replace(new RegExp(rawEscaped, 'g'), data[colName] || '');

    // {{Tên Cột}} — escape HTML để chống injection
    const placeholder = `{{${colName}}}`;
    // Escape regex special chars trong tên cột
    const escaped = placeholder.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    const regex = new RegExp(escaped, 'g');
    result = result.replace(regex, escapeHtmlForEmail(data[colName] || ''));
  });

  return result;
}

// [FIX TC-30] Escape HTML cho giá trị biến khi chèn vào email
function escapeHtmlForEmail(str) {
  return String(str)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

/**
 * Tìm tất cả token {{...}} trong 1 chuỗi
 */
function extractPlaceholders(str) {
  if (!str) return [];
  // [FIX TC-30] Hỗ trợ cú pháp {{!Tên cột}} — bỏ dấu ! khi kiểm tra tính hợp lệ
  const matches = str.match(/\{\{\s*!?[^{}]+?\s*\}\}/g) || [];
  return matches.map(m => m.replace(/[{}]/g, '').trim().replace(/^!\s*/, ''));
}

/**
 * Kiểm tra draft trước khi gửi thật:
 * - Nội dung có bị rỗng không
 * - Có biến {{...}} nào không khớp với tên cột thực tế trong sheet không (lỗi gõ sai tên cột)
 * Trả về object để front-end quyết định có cảnh báo/xác nhận hay không.
 */
function validateDraftBeforeSend(draftId) {
  if (!draftId) throw new Error('Thiếu draftId.');

  const draftContent = getDraftContent(draftId);
  const availableVars = getAvailableVariables();

  const subjectEmpty = !draftContent.subject.trim();
  const bodyEmpty = !draftContent.plainBody.trim() && !stripHtml(draftContent.htmlBody).trim();

  const allTokens = [
    ...extractPlaceholders(draftContent.subject),
    ...extractPlaceholders(draftContent.plainBody),
    ...extractPlaceholders(draftContent.htmlBody)
  ];
  const uniqueTokens = Array.from(new Set(allTokens));
  const invalidVars = uniqueTokens.filter(t => !availableVars.includes(t));

  return {
    subjectEmpty,
    bodyEmpty,
    invalidVars,      // ví dụ: gõ {{Ho ten}} nhưng cột thật là "Họ tên"
    availableVars
  };
}

function stripHtml(html) {
  if (!html) return '';
  return html.replace(/<[^>]*>/g, ' ');
}

// --- CONTROLLER ---

function handleSendEmail(payload) {
  try {
    if (!payload.draftId) {
      return { error: true, message: '❌ Vui lòng chọn thư nháp.' };
    }

    if (!payload.recipients || payload.recipients.length === 0) {
      return { error: true, message: '❌ Chưa chọn người nhận nào.' };
    }

    const sheet = getActiveMemberSheet();
    const colMap = buildColumnMap(sheet);
    const fullMembers = getMemberList();

    let recipients = payload.recipients
      .map(r => fullMembers.find(m => m.rowIndex === r.rowIndex))
      .filter(m => m && isValidEmail(m.email));

    // Bỏ qua người đã gửi trước đó nếu người dùng chọn tùy chọn này
    let skippedAlreadySent = 0;
    if (payload.skipAlreadySent) {
      const before = recipients.length;
      recipients = recipients.filter(m => !m.alreadySent);
      skippedAlreadySent = before - recipients.length;
    }

    // KHÔNG dedupe theo email — nếu user tick 2 dòng cùng email, vẫn gửi cả 2.
    // Cảnh báo trùng được show ở bước preflight (collectDuplicates) nếu user muốn biết.

    let warningMessage = "";
    if (skippedAlreadySent > 0) {
      warningMessage += `ℹ️ Đã bỏ qua ${skippedAlreadySent} người có trạng thái "Đã gửi".\n\n`;
    }

    if (recipients.length === 0) {
      return { error: true, message: '❌ Không có email hợp lệ nào để gửi (kiểm tra định dạng email hoặc tùy chọn "bỏ qua người đã gửi").' };
    }

    const draftContent = getDraftContent(payload.draftId);

    // Chặn gửi nếu draft không có nội dung gì
    const bodyEmpty = !draftContent.plainBody.trim() && !stripHtml(draftContent.htmlBody).trim();
    if (bodyEmpty) {
      return { error: true, message: '❌ Thư nháp không có nội dung. Vui lòng soạn nội dung trong Gmail trước khi gửi.' };
    }

    // Check quota
    const quota = MailApp.getRemainingDailyQuota();
    if (recipients.length > quota) {
      return {
        error: true,
        message: `⚠️ Vượt quota gửi mail.\n(Còn: ${quota} | Cần: ${recipients.length})`
      };
    }

    if (payload.sendNow) {
      return sendNow(recipients, draftContent, warningMessage);
    } else {
      return schedule(recipients, draftContent, payload.scheduledTime, warningMessage);
    }

  } catch (e) {
    Logger.log(e);
    return { error: true, message: '❌ ' + e.message };
  }
}

// --- GỬI TEST ---

function sendTestEmail(payload) {
  try {
    if (!payload.draftId) {
      return { error: true, message: '❌ Vui lòng chọn thư nháp.' };
    }
    if (!payload.recipients || payload.recipients.length === 0) {
      return { error: true, message: '❌ Chọn ít nhất 1 người nhận để làm mẫu.' };
    }

    const fullMembers = getMemberList();
    const sample = fullMembers.find(m => m.rowIndex === payload.recipients[0].rowIndex);
    if (!sample) {
      return { error: true, message: '❌ Không tìm thấy người nhận mẫu.' };
    }
    if (!isValidEmail(sample.email)) {
      return { error: true, message: `❌ Email mẫu "${sample.email}" không đúng định dạng, không thể dùng để test.` };
    }

    const draftContent = getDraftContent(payload.draftId);
    const bodyEmpty = !draftContent.plainBody.trim() && !stripHtml(draftContent.htmlBody).trim();
    if (bodyEmpty) {
      return { error: true, message: '❌ Thư nháp không có nội dung. Vui lòng soạn nội dung trong Gmail trước khi test.' };
    }

    const personalizedSubject = '[TEST] ' + parseTemplateDynamic(draftContent.subject, sample);
    const personalizedPlain = parseTemplateDynamic(draftContent.plainBody, sample);
    const personalizedHtml = parseTemplateDynamic(draftContent.htmlBody, sample);

    const userEmail = Session.getActiveUser().getEmail();

    GmailApp.sendEmail(userEmail, personalizedSubject, personalizedPlain, {
      htmlBody: personalizedHtml,
      name: 'YBOX Tool Test'
    });

    return {
      error: false,
      message: `✅ Đã gửi email test đến:\n${userEmail}\n\n(Dữ liệu mẫu từ: ${sample.displayName})`
    };

  } catch (e) {
    Logger.log(e);
    return { error: true, message: '❌ ' + e.message };
  }
}

// --- LOGIC GỬI ---

/**
 * Gửi ngay, có bảo vệ timeout: nếu gần hết 6 phút thực thi, phần còn lại
 * sẽ được đẩy vào hàng đợi và tự động gửi tiếp sau 1 phút (không bị mất người nhận).
 */
function sendNow(recipients, draftContent, warningMessage) {
  const startTime = Date.now();
  const sheet = getActiveMemberSheet();
  const colMap = buildColumnMap(sheet);
  let success = 0;
  const errors = [];
  let stoppedEarly = false;
  let remaining = [];

  for (let i = 0; i < recipients.length; i++) {
    if (Date.now() - startTime > MAX_RUNTIME_MS) {
      stoppedEarly = true;
      remaining = recipients.slice(i);
      break;
    }

    const r = recipients[i];
    try {
      const subject = parseTemplateDynamic(draftContent.subject, r);
      const plainBody = parseTemplateDynamic(draftContent.plainBody, r);
      const htmlBody = parseTemplateDynamic(draftContent.htmlBody, r);

      GmailApp.sendEmail(r.email, subject, plainBody, { htmlBody: htmlBody });
      updateMemberStatus(sheet, colMap, r.rowIndex, SENT_STATUS);
      success++;
    } catch (e) {
      updateMemberStatus(sheet, colMap, r.rowIndex, 'Lỗi - ' + e.message);
      errors.push(r.email);
    }
  }

  let msg = `✅ Đã gửi ${success}/${recipients.length} email.`;
  if (errors.length > 0) {
    msg += `\n❌ Lỗi (${errors.length}): ${errors.slice(0, 5).join(', ')}${errors.length > 5 ? '...' : ''}`;
  }

  if (stoppedEarly && remaining.length > 0) {
    queueRemainingForContinuation(remaining, draftContent);
    msg += `\n⏳ Sắp hết thời gian thực thi (giới hạn 6 phút/lần). ${remaining.length} email còn lại đã được xếp hàng và sẽ tự động gửi tiếp trong ~1 phút nữa.`;
  }

  return { error: false, message: (warningMessage || '') + msg };
}

/**
 * Đẩy phần người nhận chưa gửi kịp vào Email_Queue, tạo trigger chạy sau 1 phút
 * để processDueEmails() gửi tiếp - tránh mất dữ liệu khi timeout.
 */
function queueRemainingForContinuation(remaining, draftContent) {
  const queueSheet = getOrCreateQueueSheet();
  const id = Utilities.getUuid();
  const runAt = new Date(Date.now() + 60 * 1000);

  const trigger = ScriptApp.newTrigger('processDueEmails')
    .timeBased().at(runAt).create();

  remaining.forEach(r => {
    queueSheet.appendRow([
      id, r.email, r.rowIndex,
      parseTemplateDynamic(draftContent.subject, r),
      parseTemplateDynamic(draftContent.plainBody, r),
      parseTemplateDynamic(draftContent.htmlBody, r),
      runAt, 'Chưa gửi', trigger.getUniqueId()
    ]);
  });
}

function schedule(recipients, draftContent, scheduledTimeStr, warningMessage) {
  const queueSheet = getOrCreateQueueSheet();
  const id = Utilities.getUuid();
  const scheduledDate = new Date(scheduledTimeStr);

  if (isNaN(scheduledDate.getTime())) {
    return { error: true, message: '❌ Thời gian không hợp lệ.' };
  }
  if (scheduledDate <= new Date()) {
    return { error: true, message: '❌ Thời gian phải ở tương lai.' };
  }

  const trigger = ScriptApp.newTrigger('processDueEmails')
    .timeBased().at(scheduledDate).create();

  recipients.forEach(r => {
    queueSheet.appendRow([
      id, r.email, r.rowIndex,
      parseTemplateDynamic(draftContent.subject, r),
      parseTemplateDynamic(draftContent.plainBody, r),
      parseTemplateDynamic(draftContent.htmlBody, r),
      scheduledDate, 'Chưa gửi', trigger.getUniqueId()
    ]);
  });

  return {
    error: false,
    message: `${warningMessage || ''}⏰ Đã lên lịch ${recipients.length} email lúc ${scheduledDate.toLocaleString('vi-VN')}`
  };
}

function processDueEmails() {
  // [FIX TC-24] LockService: chống race condition khi 2 trigger chạy cùng lúc
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) {
    // Trigger khác đang chạy → tạo trigger bù sau 2 phút
    ScriptApp.newTrigger('processDueEmails')
      .timeBased().after(2 * 60 * 1000).create();
    return;
  }

  try {
    const queueSheet = getOrCreateQueueSheet();
    const data = queueSheet.getDataRange().getValues();
    const sheet = getActiveMemberSheet();
    const colMap = buildColumnMap(sheet);
    const now = new Date();
    const startTime = Date.now(); // [FIX TC-31]

    // Quota có thể đã đổi (reset theo ngày) kể từ lúc lên lịch — kiểm tra lại tại thời điểm gửi thật.
    let quotaLeft = MailApp.getRemainingDailyQuota();
    let stoppedEarly = false; // [FIX TC-31]

    for (let i = 1; i < data.length; i++) {
      const [id, email, rowIndex, subject, plainBody, htmlBody, schedDate, status, triggerId] = data[i];
      if (status === SENT_STATUS || new Date(schedDate) > now) continue;

      // [FIX TC-31] Timeout protection: nếu sắp hết 6 phút, dừng và tạo trigger tiếp
      if (Date.now() - startTime > MAX_RUNTIME_MS) {
        stoppedEarly = true;
        break;
      }

      if (quotaLeft <= 0) {
        queueSheet.getRange(i + 1, 8).setValue('Lỗi - Vượt quota, thử lại sau');
        continue;
      }

      try {
        GmailApp.sendEmail(email, subject, plainBody, { htmlBody: htmlBody });
        updateMemberStatus(sheet, colMap, rowIndex, SENT_STATUS);
        queueSheet.getRange(i + 1, 8).setValue(SENT_STATUS);
        quotaLeft--;
      } catch (e) {
        updateMemberStatus(sheet, colMap, rowIndex, 'Lỗi - ' + e.message);
        queueSheet.getRange(i + 1, 8).setValue('Lỗi - ' + e.message);
      }
    }

    // [FIX TC-31] Nếu dừng sớm do timeout, tạo trigger tiếp sau 1 phút
    if (stoppedEarly) {
      ScriptApp.newTrigger('processDueEmails')
        .timeBased().after(60 * 1000).create();
    } else {
      // [FIX TC-32] Xóa trigger đã hoàn thành (chỉ khi không còn email due chưa gửi)
      cleanupCompletedTriggers();
    }
  } finally {
    lock.releaseLock();
  }
}

// [FIX TC-32] Xóa trigger processDueEmails đã hoàn thành
// Giữ lại trigger cho các đợt lên lịch trong tương lai, xóa trigger cũ đã chạy xong
function cleanupCompletedTriggers() {
  try {
    const queueSheet = getOrCreateQueueSheet();
    const data = queueSheet.getDataRange().getValues();
    const now = new Date();

    // Thu thập triggerId vẫn còn cần (đợt chưa gửi + lên lịch trong tương lai)
    const activeTriggerIds = new Set();
    for (let i = 1; i < data.length; i++) {
      const schedDate = data[i][6];
      const status = data[i][7];
      const triggerId = data[i][8];
      if (triggerId && status !== SENT_STATUS && !String(status).startsWith('Lỗi') && new Date(schedDate) > now) {
        activeTriggerIds.add(triggerId);
      }
    }

    // Xóa trigger processDueEmails không còn cần
    const triggers = ScriptApp.getProjectTriggers();
    triggers.forEach(t => {
      if (t.getHandlerFunction() !== 'processDueEmails') return;
      if (!activeTriggerIds.has(t.getUniqueId())) {
        ScriptApp.deleteTrigger(t);
      }
    });
  } catch (e) {
    Logger.log('cleanupCompletedTriggers error: ' + e.message);
  }
}

// --- HELPERS ---

function isValidEmail(email) {
  return /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email);
}

function updateMemberStatus(sheet, colMap, rowIndex, status) {
  if (colMap['Status'] !== undefined) {
    sheet.getRange(rowIndex + 1, colMap['Status'] + 1).setValue(status);
  }
  if (colMap['Last_Sent'] !== undefined) {
    sheet.getRange(rowIndex + 1, colMap['Last_Sent'] + 1).setValue(new Date());
  }
}

function getOrCreateQueueSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_QUEUE);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_QUEUE);
    sheet.appendRow(['ID','Email','RowIndex','Subject','PlainBody','HtmlBody','ScheduledTime','Status','TriggerId']);
    sheet.hideSheet();
  }
  return sheet;
}


function getInitialData() {
  try {
    const sheet = getActiveMemberSheet();
    const colMap = buildColumnMap(sheet);

    // Danh sách các cột (để user chọn lại nếu cần) — tính ĐỘC LẬP với cột email
    const allColumns = Object.keys(colMap).map(name => ({
      name: name,
      letter: colLetterFromIndex(colMap[name])
    }));

    // Thông tin cột email để confirm (điểm 1)
    const emailColIndex = getEmailColumnIndex(sheet, colMap);
    const emailColName = emailColIndex !== null
      ? Object.keys(colMap).find(k => colMap[k] === emailColIndex)
      : null;
    const emailColLetter = emailColIndex !== null ? colLetterFromIndex(emailColIndex) : null;

    // Lấy members — nếu thiếu cột email thì KHÔNG ném lỗi làm mất allColumns,
    // mà báo cờ riêng để frontend hiện cảnh báo rõ ràng.
    let members = [];
    let duplicates = [];
    let emailColumnMissing = false;
    try {
      members = getMemberList();
      duplicates = collectDuplicates(members);
    } catch (mErr) {
      emailColumnMissing = true;
      members = [];
      duplicates = [];
      Logger.log('Lỗi lấy members: ' + mErr.message);
    }

    const variables = getAvailableVariables();

    return {
      members: members,
      variables: variables,
      emailColumn: { name: emailColName, letter: emailColLetter },
      emailColumnMissing: emailColumnMissing,
      allColumns: allColumns,
      duplicates: duplicates
    };
  } catch (e) {
    Logger.log(e);
    return { members: [], variables: [], error: e.message };
  }
}

/**
 * User xác nhận (hoặc chọn lại) cột email từ frontend
 */
function setEmailColumn(colName) {
  if (!colName) { setEmailColumnOverride(''); return { success: true, cleared: true }; }
  setEmailColumnOverride(colName);
  return { success: true, colName: colName };
}

// [FIX TC-14] Reset cột email đã chọn, quay về auto-detect
function resetEmailColumn() {
  setEmailColumnOverride('');
  return { success: true, cleared: true };
}

