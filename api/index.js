const express = require('express');
const { google } = require('googleapis');
const XLSX = require('xlsx');

const app = express();

// Allow up to 4MB JSON payloads (PDF + Excel base64)
app.use(express.json({ limit: '4mb' }));

// CORS Middleware for Odoo Website Embed
app.use((req, res, next) => {
  res.setHeader('Access-Control-Allow-Origin', '*');
  res.setHeader('Access-Control-Allow-Methods', 'GET, POST, PUT, OPTIONS');
  res.setHeader('Access-Control-Allow-Headers', 'Content-Type, x-admin-password');
  if (req.method === 'OPTIONS') {
    return res.status(200).end();
  }
  next();
});

const SHEET_TAB = process.env.GOOGLE_SHEET_TAB || 'Sheet1';
const WEBDAV_BASE = (
  process.env.NEXTCLOUD_WEBDAV_BASE ||
  'https://cloudshare.frontiir.net/remote.php/dav/files/d1981222-3d3b-103e-8b61-9d14aa48a5f2/'
).replace(/\/+$/, '');
const WEBDAV_FOLDER = (process.env.NEXTCLOUD_FOLDER || 'Interview').replace(/^\/+|\/+$/g, '');

const HEADERS = [
  'ID',
  'Submitted At',
  'Full Name',
  'Phone',
  'Email',
  'Position / Branch',
  'Excel Score',
  'Excel Details',
  'Excel Time Used',
  'Worked Before',
  'Q1 (POS Software)',
  'Q2 (Cash & Stock Exp)',
  'Q3 (Stock Missing 1)',
  'Q4 (Cash +10k / Stock -10k)',
  'Q5 (Rude Customer)',
  'Q6 (Beyond Role Authority)',
  'Q7 (Duty Change Stock Diff)',
  'Active WPM',
  'Gross WPM',
  'Anti-Cheat Log',
  'PDF Filename',
  'Excel Filename',
  'HR Status',
  'HR Notes'
];

// Google Sheets Client
function getSheetsClient() {
  const auth = new google.auth.JWT(
    process.env.GOOGLE_SERVICE_ACCOUNT_EMAIL,
    null,
    (process.env.GOOGLE_PRIVATE_KEY || '').replace(/\\n/g, '\n'),
    ['https://www.googleapis.com/auth/spreadsheets']
  );
  return google.sheets({ version: 'v4', auth });
}

// Ensure Row 1 headers exist in Google Sheet
async function ensureHeaders(sheets, spreadsheetId) {
  const res = await sheets.spreadsheets.values.get({
    spreadsheetId,
    range: `${SHEET_TAB}!A1:X1`
  });
  if (!res.data.values || res.data.values.length === 0) {
    await sheets.spreadsheets.values.update({
      spreadsheetId,
      range: `${SHEET_TAB}!A1:X1`,
      valueInputOption: 'USER_ENTERED',
      requestBody: { values: [HEADERS] }
    });
  }
}

// Upload binary buffer to Nextcloud WebDAV (/Interview/filename)
async function uploadToNextcloud(fileName, buffer, contentType) {
  const user = process.env.NEXTCLOUD_USER;
  const pass = process.env.NEXTCLOUD_APP_PASSWORD;
  if (!user || !pass) {
    throw new Error('Missing NEXTCLOUD_USER or NEXTCLOUD_APP_PASSWORD environment variables.');
  }

  const targetUrl = `${WEBDAV_BASE}/${WEBDAV_FOLDER}/${encodeURIComponent(fileName)}`;
  const authHeader = 'Basic ' + Buffer.from(`${user}:${pass}`).toString('base64');

  const response = await fetch(targetUrl, {
    method: 'PUT',
    headers: {
      Authorization: authHeader,
      'Content-Type': contentType
    },
    body: buffer
  });

  if (!response.ok) {
    const errText = await response.text();
    throw new Error(`Nextcloud upload failed (${response.status}): ${errText}`);
  }
  return targetUrl;
}

// Sanitize filenames for Nextcloud
function safeFilename(str) {
  return String(str || 'Candidate')
    .replace(/[^a-zA-Z0-9_\-\u1000-\u109F]/g, '_')
    .replace(/_+/g, '_')
    .slice(0, 40);
}

// Health check
app.get('/api/health', (req, res) => {
  res.json({ ok: true, service: 'Interview Portal Backend v1.1' });
});

// 0. DOWNLOAD EXCEL TEST TEMPLATE (100% Guaranteed .xlsx extension on all browsers & Odoo Embed)
app.get('/api/download-test-excel', (req, res) => {
  try {
    const wb = XLSX.utils.book_new();
    const rows = [
      ['FINANCE & OPERATION - EXCEL PRACTICAL TEST (TIME LIMIT: 10 MINS)'],
      ['ညွှန်ကြားချက်: G, H, I, J ကော်လံများနှင့် J12 (Total) ကို Formula (=, *, -, /, +, SUM) ဖြင့်တွက်ပါ။ ပြီးလျှင် Branch ကော်လံ (Col B) ကို Filter တပ်၍ "Bago" တစ်ခုတည်းကို Filter လုပ်ပြီး Save ပြန်တင်ပါ။'],
      [],
      ['No', 'Branch', 'Item Name', 'Qty', 'Unit Price', 'Discount', 'Subtotal (Qty * Unit Price)', 'Net Amount (Subtotal - Discount)', 'Service Fee 5% (Net / 20)', 'Grand Total (Net + Service Fee)'],
      [1, 'Bago', 'Router CPE-01', 5, 45000, 5000, '', '', '', ''],
      [2, 'Taungoo', 'Fiber Cable 100m', 10, 12000, 2000, '', '', '', ''],
      [3, 'Bago', 'ONU Dual Band', 4, 35000, 4000, '', '', '', ''],
      [4, 'Yangon', 'Switch 8-Port', 2, 28000, 1000, '', '', '', ''],
      [5, 'Taungoo', 'WiFi Mesh Node', 6, 60000, 10000, '', '', '', ''],
      [6, 'Bago', 'Power Adapter 12V', 8, 8000, 2000, '', '', '', ''],
      [],
      ['', '', '', '', '', '', '', '', 'ALL TOTAL (SUM J5:J10):', '']
    ];

    const ws = XLSX.utils.aoa_to_sheet(rows);
    ws['!cols'] = [
      { wch: 6 }, { wch: 12 }, { wch: 20 }, { wch: 8 }, { wch: 12 },
      { wch: 12 }, { wch: 24 }, { wch: 26 }, { wch: 22 }, { wch: 26 }
    ];
    XLSX.utils.book_append_sheet(wb, ws, 'Excel_Test');

    const buffer = XLSX.write(wb, { bookType: 'xlsx', type: 'buffer' });
    res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    res.setHeader('Content-Disposition', 'attachment; filename="Interview_Excel_Test_10Mins.xlsx"');
    res.send(buffer);
  } catch (err) {
    console.error('Excel Generate Error:', err);
    res.status(500).json({ error: 'Failed to generate Excel template.' });
  }
});

// 1. SUBMIT INTERVIEW
app.post('/api/submit', async (req, res) => {
  try {
    const d = req.body;
    if (!d.fullName || !d.phone) {
      return res.status(400).json({ error: 'အမည်နှင့် ဖုန်းနံပါတ် မဖြစ်မနေ ဖြည့်ရပါမည်။' });
    }

    const now = new Date();
    const mmTime = new Intl.DateTimeFormat('en-GB', {
      timeZone: 'Asia/Yangon',
      year: 'numeric',
      month: '2-digit',
      day: '2-digit',
      hour: '2-digit',
      minute: '2-digit',
      second: '2-digit',
      hour12: false
    }).format(now);

    const dateStamp = now.toISOString().slice(0, 10).replace(/-/g, '');
    const randCode = Math.random().toString(36).substring(2, 6).toUpperCase();
    const recordId = `INT-${dateStamp}-${randCode}`;
    const safeName = safeFilename(d.fullName);

    let pdfFilename = '';
    let excelFilename = '';

    // Upload PDF to Nextcloud WebDAV
    if (d.pdfBase64) {
      pdfFilename = `${recordId}_${safeName}_Interview.pdf`;
      const pdfBuffer = Buffer.from(d.pdfBase64, 'base64');
      await uploadToNextcloud(pdfFilename, pdfBuffer, 'application/pdf');
    }

    // Upload Candidate's Completed Excel to Nextcloud WebDAV
    if (d.excelBase64) {
      excelFilename = `${recordId}_${safeName}_ExcelTest.xlsx`;
      const excelBuffer = Buffer.from(d.excelBase64, 'base64');
      await uploadToNextcloud(
        excelFilename,
        excelBuffer,
        'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
      );
    }

    // Save record to Google Sheets
    const spreadsheetId = process.env.GOOGLE_SHEET_ID;
    const sheets = getSheetsClient();
    await ensureHeaders(sheets, spreadsheetId);

    const ans = d.answers || {};
    const antiCheat = `Paste Blocked: ${d.pasteAttempts || 0} | Tab Switches: ${d.tabSwitches || 0}`;

    const row = [
      recordId,
      mmTime,
      d.fullName || '',
      d.phone || '',
      d.email || '',
      d.position || '',
      `${d.excelScore ?? 0}/100`,
      d.excelDetails || 'Not uploaded',
      d.excelTimeUsed || '00:00',
      d.workedBefore || '',
      ans.q1 || '-',
      ans.q2 || '-',
      ans.q3 || '-',
      ans.q4 || '-',
      ans.q5 || '-',
      ans.q6 || '-',
      ans.q7 || '-',
      `${d.activeWpm ?? 0} WPM`,
      `${d.grossWpm ?? 0} WPM`,
      antiCheat,
      pdfFilename,
      excelFilename,
      'Pending',
      ''
    ];

    await sheets.spreadsheets.values.append({
      spreadsheetId,
      range: `${SHEET_TAB}!A:X`,
      valueInputOption: 'USER_ENTERED',
      requestBody: { values: [row] }
    });

    res.json({
      success: true,
      recordId,
      pdfFilename,
      excelFilename
    });
  } catch (err) {
    console.error('Submit Error:', err);
    res.status(500).json({ error: err.message || 'Server error during submission.' });
  }
});

// Admin Auth Helper
function verifyAdmin(req, res) {
  const expected = process.env.ADMIN_PASSWORD || 'admin123';
  const provided = req.headers['x-admin-password'] || req.query.pass;
  if (provided !== expected) {
    res.status(401).json({ error: 'Unauthorized: Invalid HR Admin Password' });
    return false;
  }
  return true;
}

// 2. GET ALL SUBMISSIONS FOR HR DASHBOARD
app.get('/api/submissions', async (req, res) => {
  if (!verifyAdmin(req, res)) return;
  try {
    const spreadsheetId = process.env.GOOGLE_SHEET_ID;
    const sheets = getSheetsClient();
    await ensureHeaders(sheets, spreadsheetId);

    const response = await sheets.spreadsheets.values.get({
      spreadsheetId,
      range: `${SHEET_TAB}!A2:X`
    });

    const rows = response.data.values || [];
    const records = rows.map((r, idx) => ({
      rowIndex: idx + 2,
      id: r[0] || '',
      submittedAt: r[1] || '',
      fullName: r[2] || '',
      phone: r[3] || '',
      email: r[4] || '',
      position: r[5] || '',
      excelScore: r[6] || '0/100',
      excelDetails: r[7] || '',
      excelTimeUsed: r[8] || '',
      workedBefore: r[9] || '',
      answers: {
        q1: r[10] || '',
        q2: r[11] || '',
        q3: r[12] || '',
        q4: r[13] || '',
        q5: r[14] || '',
        q6: r[15] || '',
        q7: r[16] || ''
      },
      activeWpm: r[17] || '0 WPM',
      grossWpm: r[18] || '0 WPM',
      antiCheat: r[19] || '',
      pdfFilename: r[20] || '',
      excelFilename: r[21] || '',
      hrStatus: r[22] || 'Pending',
      hrNotes: r[23] || ''
    })).reverse();

    res.json({ success: true, records });
  } catch (err) {
    console.error('Fetch Error:', err);
    res.status(500).json({ error: err.message });
  }
});

// 3. UPDATE HR STATUS & NOTES
app.post('/api/update-status', async (req, res) => {
  if (!verifyAdmin(req, res)) return;
  try {
    const { rowIndex, hrStatus, hrNotes } = req.body;
    if (!rowIndex) return res.status(400).json({ error: 'rowIndex is required' });

    const spreadsheetId = process.env.GOOGLE_SHEET_ID;
    const sheets = getSheetsClient();

    await sheets.spreadsheets.values.update({
      spreadsheetId,
      range: `${SHEET_TAB}!W${rowIndex}:X${rowIndex}`,
      valueInputOption: 'USER_ENTERED',
      requestBody: {
        values: [[hrStatus || 'Pending', hrNotes || '']]
      }
    });

    res.json({ success: true });
  } catch (err) {
    console.error('Update Status Error:', err);
    res.status(500).json({ error: err.message });
  }
});

// 4. SECURE FILE DOWNLOAD PROXY FROM NEXTCLOUD WEBDAV
app.get('/api/download-file', async (req, res) => {
  if (!verifyAdmin(req, res)) return;
  try {
    const { filename } = req.query;
    if (!filename || filename.includes('..') || filename.includes('/')) {
      return res.status(400).json({ error: 'Invalid filename' });
    }

    const user = process.env.NEXTCLOUD_USER;
    const pass = process.env.NEXTCLOUD_APP_PASSWORD;
    const fileUrl = `${WEBDAV_BASE}/${WEBDAV_FOLDER}/${encodeURIComponent(filename)}`;
    const authHeader = 'Basic ' + Buffer.from(`${user}:${pass}`).toString('base64');

    const response = await fetch(fileUrl, {
      method: 'GET',
      headers: { Authorization: authHeader }
    });

    if (!response.ok) {
      return res.status(response.status).json({ error: 'File not found on CloudShare' });
    }

    const contentType = filename.endsWith('.pdf')
      ? 'application/pdf'
      : 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';

    const asciiName = filename.replace(/[^\x20-\x7E]/g, '_') || 'download';
    res.setHeader('Content-Type', contentType);
    res.setHeader(
      'Content-Disposition',
      `attachment; filename="${asciiName}"; filename*=UTF-8''${encodeURIComponent(filename)}`
    );

    const arrayBuffer = await response.arrayBuffer();
    res.send(Buffer.from(arrayBuffer));
  } catch (err) {
    console.error('Download Error:', err);
    res.status(500).json({ error: err.message });
  }
});

module.exports = app;
