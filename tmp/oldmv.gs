// v21 舊機調撥（12/15 V姐姐）：循環箱總部按調撥 → 寫進「舊機調撥提醒」分頁。
// 原店結帳前要勾「已完成打包送件」；新店收到後勾「收到了」，勾了手機才正式算到新店（回寫循環箱 AA 欄）。
// 沒勾完的，日結單網頁不讓列印、送出（送件：調撥當晚要勾；收件：調撥隔天起要勾）。總部取消的（L 欄有字）不再提醒。
const OLD_MV_SH = '舊機調撥提醒';
function oldMvRows_() {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(OLD_MV_SH);
  if (!sh || sh.getLastRow() < 2) return { sh: sh, list: [] };
  const f = function (c) { return c instanceof Date ? now_(c).slice(0, 16) : String(c || '').trim(); };
  const v = sh.getRange(2, 1, sh.getLastRow() - 1, 12).getValues().map(function (r) { return r.map(f); });
  return { sh: sh, list: v.map(function (r, i) {
    return { r: i + 2, at: r[0], no: r[1], model: r[2], from: r[3], to: r[4], by: r[5], sentAt: r[6], sentBy: r[7], gotAt: r[8], gotBy: r[9], rec: r[10], cancel: r[11] };
  }) };
}
function oldTodo_(p) {
  const store = String(p.store || ''), today = today_(), out = [];
  if (STORES.indexOf(store) < 0) return { ok: true, list: out };
  oldMvRows_().list.forEach(function (x) {
    if (!x.no || x.cancel) return;
    if (x.gotAt) return;
    const days = Math.round((Date.parse(today) - Date.parse(String(x.at).slice(0, 10))) / 864e5) || 0;
    const o = { r: x.r, no: x.no, model: x.model, from: x.from, to: x.to, by: x.by, at: x.at, sentAt: x.sentAt, sentBy: x.sentBy, days: days };
    if (x.from === store) out.push(Object.assign({}, o, x.sentAt ? { kind: 'wait', block: false } : { kind: 'send', block: true }));
    if (x.to === store) out.push(Object.assign({}, o, { kind: 'recv', block: days >= 1 }));
  });
  return { ok: true, list: out };
}
function oldDone_(p) {
  const w = person_(staff_(), p.id, p.code, '勾選人');
  const store = String(p.store || ''), kind = String(p.kind || ''), d = oldMvRows_();
  const x = d.list.filter(function (i) { return i.r === Number(p.r); })[0];
  if (!x || !x.no) throw new Error('找不到這筆舊機調撥，請重新整理');
  if (x.cancel) throw new Error('總部已經取消這筆調撥了，請重新整理');
  const now = now_(new Date()).slice(0, 16);
  let box = null, rec = Number(x.rec) || 0;
  try { box = SpreadsheetApp.openById(OLD_BOX_ID); } catch (e) { box = null; }
  const mv = box && box.getSheetByName('調撥紀錄');
  if (kind === 'send') {
    if (x.from !== store) throw new Error('這台不是從 ' + store + ' 送出的');
    if (x.sentAt) throw new Error('已經勾過打包送件了');
    d.sh.getRange(x.r, 7, 1, 2).setValues([[now, w.name]]);
    if (mv && rec > 1) mv.getRange(rec, 8).setValue(now + ' ' + w.name);
  } else if (kind === 'recv') {
    if (x.to !== store) throw new Error('這台不是送到 ' + store + ' 的');
    if (x.gotAt) throw new Error('已經勾過收到了');
    d.sh.getRange(x.r, 9, 1, 2).setValues([[now, w.name]]);
    if (box) {
      const s = box.getSheetByName('循環箱'), ids = s.getRange(2, 1, Math.max(1, s.getLastRow() - 1), 1).getDisplayValues();
      for (let i = 0; i < ids.length; i++) if (String(ids[i][0]).trim() === x.no) { s.getRange(i + 2, 27).setValue(x.to); break; }
    }
    if (mv && rec > 1) mv.getRange(rec, 7).setValue('已收到'), mv.getRange(rec, 9).setValue(now + ' ' + w.name);
  } else throw new Error('不支援的勾選');
  return oldTodo_({ store: store });
}
// 循環箱用日結單的個人密碼確認是誰（打錯 5 次一樣鎖 15 分鐘）
function oldVerify_(p) {
  const w = person_(staff_(), p.id, p.code, '調撥人');
  return { ok: true, name: w.name };
}
