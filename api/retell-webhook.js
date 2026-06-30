import { google } from 'googleapis';

const SHEET_ID = process.env.GOOGLE_SHEET_ID;
const SHEET_NAME = 'QCC Call Reports';

function getAuth() {
  return new google.auth.JWT({
    email: process.env.GOOGLE_SERVICE_ACCOUNT_EMAIL,
    key: process.env.GOOGLE_PRIVATE_KEY.replace(/\\n/g, '\n'),
    scopes: ['https://www.googleapis.com/auth/spreadsheets'],
  });
}

function formatDuration(startMs, endMs) {
  if (!startMs || !endMs) return '-';
  const mins = Math.round((endMs - startMs) / 60000);
  return mins + ' min';
}

function formatTimestamp(ms) {
  if (!ms) return '-';
  return new Date(ms).toLocaleString('en-AU', { timeZone: 'Australia/Brisbane' });
}

async function ensureHeaders(sheets) {
  const res = await sheets.spreadsheets.values.get({
    spreadsheetId: SHEET_ID,
    range: SHEET_NAME + '!A1:H1',
  });
  if (!res.data.values || res.data.values.length === 0) {
    await sheets.spreadsheets.values.update({
      spreadsheetId: SHEET_ID,
      range: SHEET_NAME + '!A1:H1',
      valueInputOption: 'RAW',
      requestBody: {
        values: [['Date/Time', 'Caller Number', 'Duration', 'Name', 'Service', 'Suburb', 'Call Summary', 'Transcript']],
      },
    });
  }
}

export default async function handler(req, res) {
  if (req.method !== 'POST') {
    return res.status(405).json({ error: 'Method not allowed' });
  }

  try {
    const body = req.body;
    const event = body.event;
    if (event !== 'call_ended') {
      return res.status(200).json({ ok: true, skipped: true });
    }

    const call = body.call || {};
    const analysis = call.call_analysis || {};
    const vars = call.retell_llm_dynamic_variables || {};

    const row = [
      formatTimestamp(call.start_timestamp),
      call.from_number || '-',
      formatDuration(call.start_timestamp, call.end_timestamp),
      vars.name || '-',
      vars.service || '-',
      vars.suburb || '-',
      analysis.call_summary || '-',
      call.transcript || '-',
    ];

    const auth = getAuth();
    const sheets = google.sheets({ version: 'v4', auth });

    await ensureHeaders(sheets);

    await sheets.spreadsheets.values.append({
      spreadsheetId: SHEET_ID,
      range: SHEET_NAME + '!A:H',
      valueInputOption: 'RAW',
      insertDataOption: 'INSERT_ROWS',
      requestBody: { values: [row] },
    });

    return res.status(200).json({ ok: true });
  } catch (err) {
    console.error('Webhook error:', err);
    return res.status(500).json({ error: err.message });
  }
}
