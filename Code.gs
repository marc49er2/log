/**
 * 🚙LOG の窓口(Google Apps Script)
 * スプレッドシート「通勤所要時間記録」を、アプリ(GitHub Pages)から読み書きするための小さなAPIです。
 * 合言葉(スクリプトプロパティ LOG_TOKEN)が合わないリクエストは、すべて断ります。
 */
const SHEET_ID = '1rPahfwFIiTuddO7XOeVLZrODSk6vl2IIBuhi3R4hd_0';

function doGet() { return out_({ ok: true, app: 'LOG' }); }

function doPost(e) {
  try {
    const req = JSON.parse(e.postData.contents);
    const token = PropertiesService.getScriptProperties().getProperty('LOG_TOKEN');
    if (!token) return out_({ error: 'サーバー側に合言葉(LOG_TOKEN)が設定されていません' });
    if (req.token !== token) return out_({ error: '合言葉が違います' });
    const ss = SpreadsheetApp.openById(SHEET_ID);
    const a = req.args || {};
    if (req.tool === 'get_values') return out_(getValues_(ss, a.range));
    if (req.tool === 'update_values') return out_(updateValues_(ss, a.range, a.values));
    if (req.tool === 'get_spreadsheet') return out_(getGrid_(ss, (a.ranges || [])[0]));
    return out_({ error: '知らない操作です: ' + req.tool });
  } catch (err) {
    return out_({ error: String(err && err.message || err) });
  }
}

function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

// "REC往路!A3:O3000" / "REC給油!A:A" → {sheet, a1}
function parse_(ss, range) {
  const i = String(range).lastIndexOf('!');
  if (i < 0) throw new Error('範囲の書き方が違います: ' + range);
  const name = range.slice(0, i).replace(/^'|'$/g, '');
  const sh = ss.getSheetByName(name);
  if (!sh) throw new Error('シートが見つかりません: ' + name);
  return { sh: sh, a1: range.slice(i + 1) };
}

// 範囲を、実際にデータのある行までに切り詰める
function clamp_(sh, a1) {
  const r = sh.getRange(a1);
  const r1 = r.getRow(), c1 = r.getColumn(), nc = r.getNumColumns();
  const last = sh.getLastRow();
  const n = Math.min(r.getNumRows(), last - r1 + 1);
  return n > 0 ? sh.getRange(r1, c1, n, nc) : null;
}

function trim_(rows) {
  const out = rows.map(function (row) {
    let k = row.length; while (k > 0 && row[k - 1] === '') k--; return row.slice(0, k);
  });
  while (out.length && out[out.length - 1].length === 0) out.pop();
  return out;
}

function getValues_(ss, range) {
  const p = parse_(ss, range), r = clamp_(p.sh, p.a1);
  return { range: range, values: r ? trim_(r.getDisplayValues()) : [] };
}

function updateValues_(ss, range, values) {
  const p = parse_(ss, range), r0 = p.sh.getRange(p.a1);
  const w = Math.max.apply(null, values.map(function (v) { return v.length; }));
  const rows = values.map(function (v) { const x = v.slice(); while (x.length < w) x.push(''); return x; });
  const need = r0.getRow() + rows.length - 1;
  if (need > p.sh.getMaxRows()) p.sh.insertRowsAfter(p.sh.getMaxRows(), need - p.sh.getMaxRows());
  p.sh.getRange(r0.getRow(), r0.getColumn(), rows.length, w).setValues(rows);
  return { ok: true };
}

// Googleシートの「日付のシリアル値」(時刻だけのセルは1日に対する割合) に直す
function serial_(d, disp, tz) {
  if (d.getFullYear() < 1950) {   // 時刻だけのセル
    const m = String(disp).match(/(\d+):(\d+)(?::(\d+))?/);
    return m ? (+m[1] * 3600 + +m[2] * 60 + (+m[3] || 0)) / 86400 : 0;
  }
  const f = Utilities.formatDate(d, tz, 'yyyy-M-d-H-m-s').split('-').map(Number);
  return Date.UTC(f[0], f[1] - 1, f[2]) / 86400000 + 25569 + (f[3] * 3600 + f[4] * 60 + f[5]) / 86400;
}

// アプリが読みやすいように、Sheets API の get_spreadsheet (includeGridData) と同じ形で返す
function getGrid_(ss, range) {
  const p = parse_(ss, range), r = clamp_(p.sh, p.a1), tz = ss.getSpreadsheetTimeZone();
  if (!r) return { sheets: [{ data: [{ startRow: 0, rowData: [] }] }] };
  const vals = r.getValues(), disp = r.getDisplayValues();
  const rowData = vals.map(function (row, i) {
    return {
      values: row.map(function (v, j) {
        if (v === '' || v === null) return {};
        if (v instanceof Date) return { effectiveValue: { numberValue: serial_(v, disp[i][j], tz) } };
        if (typeof v === 'number') return { effectiveValue: { numberValue: v } };
        if (typeof v === 'boolean') return { effectiveValue: { boolValue: v } };
        return { effectiveValue: { stringValue: String(v) } };
      })
    };
  });
  while (rowData.length && rowData[rowData.length - 1].values.every(function (c) { return !c.effectiveValue; })) rowData.pop();
  return { sheets: [{ data: [{ startRow: r.getRow() - 1, rowData: rowData }] }] };
}
