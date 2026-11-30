// 持ち物リスト共有 — スプレッドシート連携用
// このシートに紐づけて使う（シートを開く → 拡張機能 → Apps Script → このコードを貼る → デプロイ → ウェブアプリ）
// アクセス: 全員（リンクを知っている人）

function sheet_(name) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  return sh;
}
function rows_(name) {
  const v = sheet_(name).getDataRange().getValues();
  return v.slice(1).filter(r => String(r[0]).trim() !== '');
}
function data_() {
  const items = rows_('items').map(r => ({ id: String(r[0]), name: String(r[1]) }));
  const links = rows_('set_items');
  const sets = rows_('sets').map(r => ({
    id: String(r[0]),
    name: String(r[1]),
    itemIds: links.filter(l => String(l[0]) === String(r[0])).map(l => String(l[1]))
  }));
  return { items, sets };
}
function out_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
function doGet() { return out_(data_()); }

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const p = JSON.parse(e.postData.contents);
    const uid = () => Utilities.getUuid();
    if (p.action === 'addItem') {
      sheet_('items').appendRow([uid(), p.name]);
    } else if (p.action === 'deleteItem') {
      delRow_('items', p.id);
      delLinks_('item', p.id);
    } else if (p.action === 'saveSet') {
      let id = p.id;
      if (id) {
        // 名称を更新し、紐づけを作り直す
        const sh = sheet_('sets'); const v = sh.getDataRange().getValues();
        for (let i = 1; i < v.length; i++) if (String(v[i][0]) === String(id)) sh.getRange(i + 1, 2).setValue(p.name);
        delLinks_('set', id);
      } else {
        id = uid();
        sheet_('sets').appendRow([id, p.name]);
      }
      const sh2 = sheet_('set_items');
      (p.itemIds || []).forEach(it => sh2.appendRow([id, it]));
    } else if (p.action === 'deleteSet') {
      delRow_('sets', p.id);
      delLinks_('set', p.id);
    }
    return out_(data_());
  } finally { lock.releaseLock(); }
}
function delRow_(name, id) {
  const sh = sheet_(name); const v = sh.getDataRange().getValues();
  for (let i = v.length - 1; i >= 1; i--) if (String(v[i][0]) === String(id)) sh.deleteRow(i + 1);
}
function delLinks_(kind, id) {
  const sh = sheet_('set_items'); const v = sh.getDataRange().getValues();
  const col = kind === 'set' ? 0 : 1;
  for (let i = v.length - 1; i >= 1; i--) if (String(v[i][col]) === String(id)) sh.deleteRow(i + 1);
}
