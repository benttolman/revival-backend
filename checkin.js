const { google } = require('googleapis');

const SHEET_ID = process.env.GOOGLE_SHEET_ID;
const SHEET_NAME = 'Responses';

const HEADERS = [
  'ID','Timestamp','Name','Week',
  'Effort','Performance','Supported','Go-backs','Meetings',
  'First Door Days','Last Door Days',
  'Runs','DMs','Zone',
  'Adjust','Support Needed',
  'Effort Feedback','Perf Feedback','Go-backs Feedback',
  'Support Feeling','Meetings Feedback',
  'RU Homework','RU HW When',
  'RU Prep','RU Prep When',
  'Carry Forward','Leave Behind','Open Note'
];

function getAuth() {
  const credentials = JSON.parse(process.env.GOOGLE_SERVICE_ACCOUNT_JSON);
  return new google.auth.GoogleAuth({
    credentials,
    scopes: ['https://www.googleapis.com/auth/spreadsheets'],
  });
}

async function getSheets() {
  const auth = await getAuth();
  return google.sheets({ version: 'v4', auth });
}

async function ensureHeaders(sheets) {
  const res = await sheets.spreadsheets.values.get({
    spreadsheetId: SHEET_ID,
    range: `${SHEET_NAME}!1:1`,
  });
  if (!res.data.values || res.data.values.length === 0) {
    await sheets.spreadsheets.values.update({
      spreadsheetId: SHEET_ID,
      range: `${SHEET_NAME}!A1`,
      valueInputOption: 'RAW',
      requestBody: { values: [HEADERS] },
    });
  }
}

export default async function handler(req, res) {
  res.setHeader('Access-Control-Allow-Origin', '*');
  res.setHeader('Access-Control-Allow-Methods', 'GET, POST, OPTIONS');
  res.setHeader('Access-Control-Allow-Headers', 'Content-Type');

  if (req.method === 'OPTIONS') return res.status(200).end();

  try {
    const sheets = await getSheets();
    await ensureHeaders(sheets);

    if (req.method === 'GET') {
      const action = req.query.action || 'get';

      if (action === 'get') {
        const result = await sheets.spreadsheets.values.get({
          spreadsheetId: SHEET_ID,
          range: `${SHEET_NAME}!A:AB`,
        });
        const rows = result.data.values || [];
        if (rows.length <= 1) return res.json([]);
        const headers = rows[0];
        const data = rows.slice(1).map(row => {
          const r = {};
          headers.forEach((h, i) => r[h] = row[i] || '');
          return {
            id: r['ID'],
            time: r['Timestamp'],
            name: r['Name'],
            week: r['Week'],
            scores: {
              'sc-effort': Number(r['Effort']) || null,
              'sc-perf': Number(r['Performance']) || null,
              'sc-teamcare': Number(r['Supported']) || null,
              'sc-gobacks': Number(r['Go-backs']) || null,
              'sc-meetings': Number(r['Meetings']) || null,
            },
            firstDoor: r['First Door Days'] !== '' ? Number(r['First Door Days']) : null,
            lastDoor: r['Last Door Days'] !== '' ? Number(r['Last Door Days']) : null,
            runs: r['Runs'] !== '' ? Number(r['Runs']) : null,
            dms: r['DMs'] !== '' ? Number(r['DMs']) : null,
            zone: r['Zone'],
            adjust: r['Adjust'],
            support: r['Support Needed'],
            effortFeedback: r['Effort Feedback'],
            perfFeedback: r['Perf Feedback'],
            gobacksFeedback: r['Go-backs Feedback'],
            supportFeeling: r['Support Feeling'],
            meetingsFeedback: r['Meetings Feedback'],
            ruHw: r['RU Homework'],
            ruHwWhen: r['RU HW When'],
            ruPrep: r['RU Prep'],
            ruWhen: r['RU Prep When'],
            carry: r['Carry Forward'],
            leave: r['Leave Behind'],
            freeform: r['Open Note'],
          };
        });
        return res.json(data);
      }

      if (action === 'clear') {
        const result = await sheets.spreadsheets.values.get({
          spreadsheetId: SHEET_ID,
          range: `${SHEET_NAME}!A:A`,
        });
        const rowCount = (result.data.values || []).length;
        if (rowCount > 1) {
          await sheets.spreadsheets.values.clear({
            spreadsheetId: SHEET_ID,
            range: `${SHEET_NAME}!A2:Z${rowCount}`,
          });
        }
        return res.json({ status: 'ok' });
      }
    }

    if (req.method === 'POST') {
      const { action, entry } = req.body;
      if (action === 'submit' && entry) {
        const s = entry.scores || {};
        const row = [
          entry.id || Date.now(),
          entry.time || new Date().toISOString(),
          entry.name || '',
          entry.week || '',
          s['sc-effort'] || '',
          s['sc-perf'] || '',
          s['sc-teamcare'] || '',
          s['sc-gobacks'] || '',
          s['sc-meetings'] || '',
          entry.firstDoor !== undefined ? entry.firstDoor : '',
          entry.lastDoor !== undefined ? entry.lastDoor : '',
          entry.runs !== undefined ? entry.runs : '',
          entry.dms !== undefined ? entry.dms : '',
          entry.zone || '',
          entry.adjust || '',
          entry.support || '',
          entry.effortFeedback || '',
          entry.perfFeedback || '',
          entry.gobacksFeedback || '',
          entry.supportFeeling || '',
          entry.meetingsFeedback || '',
          entry.ruHw || '',
          entry.ruHwWhen || '',
          entry.ruPrep || '',
          entry.ruWhen || '',
          entry.carry || '',
          entry.leave || '',
          entry.freeform || '',
        ];
        await sheets.spreadsheets.values.append({
          spreadsheetId: SHEET_ID,
          range: `${SHEET_NAME}!A:AB`,
          valueInputOption: 'RAW',
          requestBody: { values: [row] },
        });
        return res.json({ status: 'ok' });
      }
    }

    return res.status(400).json({ error: 'Invalid request' });
  } catch (err) {
    console.error(err);
    return res.status(500).json({ error: err.message });
  }
}
