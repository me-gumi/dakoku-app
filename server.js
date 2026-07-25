/**
 * タイムカードチェックアプリ サーバー
 *
 * エクセルの読み込み・書き出しはすべてサーバー側（Node）で行います。
 * ブラウザ側ではエクセル処理をしないので、Mac(Safari)・Windows どのブラウザでも同じように動きます。
 */
const express = require('express');
const multer = require('multer');
const ExcelJS = require('exceljs');
const path = require('path');

const app = express();
const PORT = process.env.PORT || 3000;
const APP_PASSWORD = process.env.APP_PASSWORD || 'timecard'; // 合言葉（Renderの環境変数で変更可）

/* ---------- パスワード（Basic認証：ブラウザの「ユーザー名とパスワード」ポップアップ） ---------- */
app.use((req, res, next) => {
  const hdr = req.headers.authorization || '';
  if (hdr.indexOf('Basic ') === 0) {
    let decoded = '';
    try { decoded = Buffer.from(hdr.slice(6), 'base64').toString('utf8'); } catch (e) {}
    const pass = decoded.slice(decoded.indexOf(':') + 1); // ユーザー名は自由（何でもOK）
    if (pass === APP_PASSWORD) return next();
  }
  res.set('WWW-Authenticate', 'Basic realm="TimecardApp"');
  res.status(401).send('パスワードを入力してください（ユーザー名は自由）');
});

app.use(express.static(path.join(__dirname, 'public')));
app.use(express.urlencoded({ extended: false, limit: '30mb' }));
app.use(express.json({ limit: '30mb' }));

const upload = multer({ storage: multer.memoryStorage(), limits: { fileSize: 20 * 1024 * 1024 } });

/* ---------- 共通処理 ---------- */
function cellStr(v) {
  if (v === null || v === undefined) return '';
  if (typeof v === 'object') {
    if (v.result !== undefined && v.result !== null) return String(v.result);
    if (v.text !== undefined) return String(v.text);
    if (v.richText) return v.richText.map(t => t.text).join('');
    return '';
  }
  return String(v).trim();
}
function getPlain(v) {
  if (v === null || v === undefined) return null;
  if (typeof v === 'object') {
    if (v.result !== undefined && v.result !== null) return v.result;
    if (v.text !== undefined) return v.text;
    if (v.richText) return v.richText.map(t => t.text).join('');
    return null;
  }
  return v;
}
const isDateStr = d => /\d{4}\/\d{1,2}\/\d{1,2}/.test(String(d || ''));
function parseTime(s) {
  s = String(s || '').trim(); if (!s) return null;
  const m = s.match(/^(\d{1,2}):(\d{2})/); if (!m) return null;
  return parseInt(m[1], 10) + parseInt(m[2], 10) / 60;
}
function parseNum(s) {
  s = String(s || '').trim(); if (!s) return 0;
  if (s.indexOf(':') >= 0) { const t = parseTime(s); return t === null ? 0 : t; }
  const n = parseFloat(s); return isNaN(n) ? 0 : n;
}
function findSheet(wb) {
  let ws = null;
  wb.eachSheet(s => { if (!ws && cellStr(s.getRow(1).getCell(1).value) === '(年月日)') ws = s; });
  return ws;
}

/* ---------- ① アップロード：エクセルを読み取ってJSONで返す ---------- */
app.post('/api/parse', upload.single('file'), async (req, res) => {
  try {
    if (!req.file) return res.status(400).json({ error: 'ファイルが送信されませんでした。' });
    const wb = new ExcelJS.Workbook();
    await wb.xlsx.load(req.file.buffer);
    const ws = findSheet(wb);
    if (!ws) return res.status(400).json({ error: '勤務データのシートが見つかりませんでした。' });

    const lastCol = ws.columnCount;
    const hdrRow = ws.getRow(1);
    const headers = []; for (let c = 1; c <= lastCol; c++) headers[c] = cellStr(hdrRow.getCell(c).value);
    const find = name => { for (let c = 1; c <= lastCol; c++) { if (headers[c] === name) return c; } return -1; };
    const ci = {
      date: 1, code: 2,
      name: (find('姓 名') > 0 ? find('姓 名') : 3),
      type: (find('スタッフ種別') > 0 ? find('スタッフ種別') : 4),
      inC: find('出勤時刻'), outC: find('退勤時刻'), brkC: find('休憩時間'), workC: find('実労働時間'),
      stdInC: find('所定内労働時間'), yuqC: find('有休日数')
    };
    const keyOf = n => n === '出勤時刻' ? 'in' : n === '退勤時刻' ? 'out' : n === '休憩時間' ? 'brk' : n === '実労働時間' ? 'work' : null;
    const gridDesc = [];
    for (let c = 1; c <= 5; c++) gridDesc.push({ src: c, header: headers[c], key: keyOf(headers[c]), edit: false });
    gridDesc.push({ src: 'comment', header: 'コメント', key: 'comment' });
    gridDesc.push({ src: 'yasumi', header: '休み', key: 'yasumi' });
    for (let c = 6; c <= lastCol; c++) {
      const k = keyOf(headers[c]);
      gridDesc.push({ src: c, header: headers[c], key: k, edit: (k === 'in' || k === 'out' || k === 'brk') });
    }

    const records = []; let firstMonth = null;
    for (let r = 2; r <= ws.rowCount; r++) {
      const row = ws.getRow(r);
      const date = cellStr(row.getCell(1).value), code = cellStr(row.getCell(2).value);
      if (!date && !code) continue;
      const cells = []; for (let c = 1; c <= lastCol; c++) cells[c] = cellStr(row.getCell(c).value);
      const rec = {
        srcRow: r, isTotal: !isDateStr(date), date: date, rawDate: date, code: code,
        name: cells[ci.name], type: cells[ci.type],
        inT: cells[ci.inC], outT: cells[ci.outC], brkH: parseNum(cells[ci.brkC]),
        workH: (cells[ci.workC] ? parseNum(cells[ci.workC]) : null),
        yuq: (ci.yuqC > 0 ? parseNum(cells[ci.yuqC]) : 0),
        stdIn: (ci.stdInC > 0 ? parseNum(cells[ci.stdInC]) : 0),
        cells: cells, dirty: {}
      };
      if (!rec.isTotal && firstMonth === null) { const m = date.match(/\/(\d{1,2})\//); if (m) firstMonth = parseInt(m[1], 10); }
      records.push(rec);
    }
    res.json({ month: firstMonth || '', lastCol, headers, gridDesc, ci, records });
  } catch (err) {
    console.error(err);
    res.status(500).json({ error: '読み込みに失敗しました：' + (err && err.message ? err.message : err) });
  }
});

/* ---------- ② ダウンロード：チェック結果をエクセルにして返す ---------- */
app.post('/export', async (req, res) => {
  try {
    let payload = req.body && req.body.payload ? req.body.payload : null;
    const data = typeof payload === 'string' ? JSON.parse(payload) : (payload || req.body);
    const { headers, lastCol, ci, records } = data;

    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet('勤務データ');
    const map = c => (c <= 5 ? c : c + 2); // 6列目に「コメント」「休み」を挿入
    const cIn = map(ci.inC), cOut = map(ci.outC), cBrk = map(ci.brkC), cWork = map(ci.workC), cCom = 6, cYas = 7;

    for (let c = 1; c <= lastCol; c++) { const v = getPlain(headers[c]); if (v !== null && v !== '') ws.getRow(1).getCell(map(c)).value = v; }
    ws.getRow(1).getCell(cCom).value = 'コメント';
    ws.getRow(1).getCell(cYas).value = '休み';

    // PC一画面で「実深夜時間」あたりまで見えるよう、全列の既定幅を約9に（年月日・コメントだけ少し広め）
    ws.properties.defaultColWidth = 9;
    ws.getColumn(1).width = 11;
    ws.getColumn(cCom).width = 11;

    const RED = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF8C9C9' } };
    const AMBER = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFE49B' } };
    const colOfKey = k => k === 'comment' ? cCom : k === 'in' ? cIn : k === 'out' ? cOut : k === 'brk' ? cBrk : k === 'work' ? cWork : null;

    let maxRow = 1;
    (records || []).forEach(rec => {
      const orow = ws.getRow(rec.srcRow);
      if (rec.srcRow > maxRow) maxRow = rec.srcRow;
      const cells = rec.cells || [];
      for (let c = 1; c <= lastCol; c++) { const v = getPlain(cells[c]); if (v !== null && v !== '') orow.getCell(map(c)).value = v; }
      const d = rec.dirty || {};
      if (d.in) orow.getCell(cIn).value = rec.inT || null;
      if (d.out) orow.getCell(cOut).value = rec.outT || null;
      if (d.brk) orow.getCell(cBrk).value = (rec.brkH || rec.brkH === 0) ? rec.brkH : null;
      if (d.work) orow.getCell(cWork).value = (rec.workH || rec.workH === 0) ? rec.workH : null;
      orow.getCell(cCom).value = rec.errType || rec.warnType || null;
      orow.getCell(cYas).value = (rec.yasumi !== '' && rec.yasumi !== null && rec.yasumi !== undefined) ? rec.yasumi : null;
      if (rec.red) Object.keys(rec.red).forEach(k => { const c = colOfKey(k); if (c) orow.getCell(c).fill = RED; });
      if (rec.amber) Object.keys(rec.amber).forEach(k => { const c = colOfKey(k); if (c) orow.getCell(c).fill = AMBER; });
    });

    // A〜E列（年月日〜所属グループ名）は長文なので縮小表示にし、コメント・休み列へのはみ出しを防ぐ
    for (let r = 1; r <= maxRow; r++) { for (let c = 1; c <= 5; c++) { ws.getRow(r).getCell(c).alignment = { shrinkToFit: true }; } }

    const buf = await wb.xlsx.writeBuffer();
    const fname = 'タイムカードチェック済み.xlsx';
    res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    res.setHeader('Content-Disposition', 'attachment; filename="timecard-checked.xlsx"; filename*=UTF-8\'\'' + encodeURIComponent(fname));
    res.send(Buffer.from(buf));
  } catch (err) {
    console.error(err);
    res.status(500).send('出力に失敗しました：' + (err && err.message ? err.message : err));
  }
});

app.listen(PORT, () => console.log('タイムカードチェックアプリ起動: http://localhost:' + PORT));
