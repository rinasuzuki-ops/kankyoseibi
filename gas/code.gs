/**
 * 環境整備点検 ルートビルダー — 保存サーバー（Google Apps Script）
 *
 * 【セットアップ】
 *  1. Googleスプレッドシートを新規作成（名前は「環境整備点検_ルート保存」など）
 *  2. 拡張機能 → Apps Script
 *  3. 出てきたコードを全部消して、このファイルの中身を貼り付け
 *  4. 保存（フロッピーのアイコン）
 *  5. 右上「デプロイ」→「新しいデプロイ」
 *       種類：ウェブアプリ
 *       次のユーザーとして実行：自分
 *       アクセスできるユーザー：全員
 *     →「デプロイ」→ 権限を承認（「詳細」→「安全ではないページに移動」でOK）
 *  6. 出てきた「ウェブアプリのURL」（https://script.google.com/macros/s/..../exec）をコピー
 *  7. ルートビルダーの「5. 保存」→「全員で共有する保存先」に貼り付けて「つなぐ」
 *
 * 【コードを直したとき】
 *   デプロイ →「デプロイを管理」→ 鉛筆アイコン → バージョン「新バージョン」→ デプロイ
 *   （URLは変わりません）
 *
 * シートは自動で作られます。手で触る必要はありません。
 *   courses … コース1件＝1行（id / 名前 / 日付 / 更新 / 更新者 / 中身）
 *   ov      … 号車・出口・徒歩分などの共通の修正（1行）
 *   stores  … 店舗の一覧（電話・住所・出口など／ボタンで書き出し）
 *   segs    … 区間の一覧（路線・番線・乗車位置・確認状況／ボタンで書き出し）
 *   photos  … 現場から送られてきた写真（サムネイル付き。読み取ったら「読み取り結果」に記入）
 *             写真の実体は、同じフォルダの「環境整備点検_現場写真」に入ります
 */

var SH_C = 'courses';
var SH_O = 'ov';
var SH_P = 'photos';
var TZ   = 'Asia/Tokyo';
var PHOTO_FOLDER = '環境整備点検_現場写真';

function sheet_(name, headers, textCols) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var s = ss.getSheetByName(name);
  if (!s) s = ss.insertSheet(name);
  if (s.getLastRow() === 0) s.appendRow(headers);
  // 日付や時刻の列をスプレッドシートが勝手に日付型に変換しないよう、書式を「書式なしテキスト」に固定する
  (textCols || []).forEach(function (c) {
    s.getRange(1, c, s.getMaxRows(), 1).setNumberFormat('@');
  });
  return s;
}
/** セルが日付型になっていても文字列として読む */
function tstr_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, TZ, 'yyyy-MM-dd HH:mm:ss');
  return String(v == null ? '' : v);
}
function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o))
    .setMimeType(ContentService.MimeType.JSON);
}
function now_() {
  return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm:ss');
}
function emptyOV_() {
  return { stn: {}, seg: {}, pair: {}, extra: {}, news: [], hide: {}, ride: {}, spot: {}, tel: {}, round: {}, name: {}, exit: {} };
}

function readCourses_() {
  var s = sheet_(SH_C, ['id', 'name', 'date', 'updated', 'by', 'json'], [3, 4]);
  var v = s.getDataRange().getValues();
  var out = [];
  for (var i = 1; i < v.length; i++) {
    if (!v[i][0]) continue;
    var d = null;
    try { d = JSON.parse(v[i][5]); } catch (e) { continue; }
    out.push({
      id: String(v[i][0]), name: String(v[i][1]), date: tstr_(v[i][2]),
      updated: tstr_(v[i][3]), by: String(v[i][4]), data: d
    });
  }
  out.sort(function (a, b) { return (a.date + a.name < b.date + b.name) ? -1 : 1; });
  return out;
}

/** 写真の置き場（スプレッドシートと同じ場所に作る） */
function photoFolder_() {
  var ss = SpreadsheetApp.getActive();
  var parents = DriveApp.getFileById(ss.getId()).getParents();
  var base = parents.hasNext() ? parents.next() : DriveApp.getRootFolder();
  var it = base.getFoldersByName(PHOTO_FOLDER);
  return it.hasNext() ? it.next() : base.createFolder(PHOTO_FOLDER);
}

function readOV_() {
  var s = sheet_(SH_O, ['key', 'json', 'updated', 'by'], [3]);
  var v = s.getDataRange().getValues();
  for (var i = 1; i < v.length; i++) {
    if (String(v[i][0]) !== 'OV') continue;
    var o = emptyOV_();
    try {
      var p = JSON.parse(v[i][1]);
      Object.keys(o).forEach(function (k) { if (p[k]) o[k] = p[k]; });
    } catch (e) {}
    return { OV: o, updated: tstr_(v[i][2]), row: i + 1 };
  }
  return { OV: emptyOV_(), updated: '', row: 0 };
}

/** 表をまるごと書き出す（stores / segs シート） */
function writeGrid_(name, rows) {
  if (!rows || !rows.length) return;
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var s = ss.getSheetByName(name);
  if (!s) s = ss.insertSheet(name);
  s.clear();
  var w = 0;
  rows.forEach(function (r) { if (r.length > w) w = r.length; });
  var g = rows.map(function (r) {
    var a = r.slice();
    while (a.length < w) a.push('');
    return a.map(function (x) { return (x === null || x === undefined) ? '' : x; });
  });
  s.getRange(1, 1, g.length, w).setValues(g);
  s.getRange(1, 1, 1, w).setFontWeight('bold').setBackground('#1B3A5C').setFontColor('#FFFFFF');
  s.setFrozenRows(1);
  s.autoResizeColumns(1, Math.min(w, 9));
}

function doGet(e) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var c = readCourses_(), o = readOV_(), last = o.updated;
    c.forEach(function (x) { if (x.updated > last) last = x.updated; });
    return out_({ ok: true, updated: last, courses: c, OV: o.OV });
  } catch (err) {
    return out_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var b = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    var by = String(b.by || '').slice(0, 40);
    var t = now_();

    if (b.action === 'saveCourse') {
      var s = sheet_(SH_C, ['id', 'name', 'date', 'updated', 'by', 'json'], [3, 4]);
      var v = s.getDataRange().getValues(), row = -1;
      for (var i = 1; i < v.length; i++) {
        if (String(v[i][0]) === String(b.id)) { row = i + 1; break; }
      }
      // 後勝ち防止：読み込んだ時点より新しくなっていたら断る
      if (row > 0 && b.base !== undefined && tstr_(v[row - 1][3]) > String(b.base || '')) {
        return out_({ ok: false, conflict: true,
                      updated: tstr_(v[row - 1][3]), by: String(v[row - 1][4]) });
      }
      var rec = [String(b.id), String((b.course && b.course.name) || ''),
                 String((b.course && b.course.date) || ''), t, by, JSON.stringify(b.course)];
      if (row > 0) s.getRange(row, 1, 1, 6).setValues([rec]);
      else s.appendRow(rec);
      return out_({ ok: true, updated: t });
    }

    if (b.action === 'deleteCourse') {
      var s2 = sheet_(SH_C, ['id', 'name', 'date', 'updated', 'by', 'json'], [3, 4]);
      var v2 = s2.getDataRange().getValues();
      for (var j = v2.length - 1; j >= 1; j--) {
        if (String(v2[j][0]) === String(b.id)) s2.deleteRow(j + 1);
      }
      return out_({ ok: true, updated: t });
    }

    if (b.action === 'saveOV') {
      var cur = readOV_();
      var m = cur.OV, inc = b.OV || {};
      // キー単位で足し込む（他の人が入れた修正を消さない）
      ['stn', 'seg', 'pair', 'extra', 'hide', 'ride', 'spot', 'tel', 'round', 'name', 'exit'].forEach(function (k) {
        var src = inc[k] || {};
        Object.keys(src).forEach(function (key) { m[k][key] = src[key]; });
      });
      if (inc.news && inc.news.length) {
        var seen = {};
        m.news = (m.news || []).concat(inc.news).filter(function (x) {
          var s3 = JSON.stringify(x);
          if (seen[s3]) return false; seen[s3] = 1; return true;
        });
      }
      var so = sheet_(SH_O, ['key', 'json', 'updated', 'by'], [3]);
      var rec2 = ['OV', JSON.stringify(m), t, by];
      if (cur.row > 0) so.getRange(cur.row, 1, 1, 4).setValues([rec2]);
      else so.appendRow(rec2);
      return out_({ ok: true, updated: t, OV: m });
    }

    // ---- 現場から送られてきた写真を Drive に置く ----
    if (b.action === 'savePhoto') {
      var m = String(b.data || '').match(/^data:(image\/[\w.+-]+);base64,(.+)$/);
      if (!m) return out_({ ok: false, error: '画像が読み取れませんでした' });
      var fol = photoFolder_();
      var stamp = Utilities.formatDate(new Date(), TZ, 'yyyyMMdd_HHmmss');
      var nm = (String(b.label || 'genba').replace(/[\\/:*?"<>|]/g, '_')) + '_' + stamp + '.jpg';
      var file = fol.createFile(Utilities.newBlob(Utilities.base64Decode(m[2]), m[1], nm));
      try { file.setSharing(DriveApp.Access.DOMAIN_WITH_LINK, DriveApp.Permission.VIEW); }
      catch (e1) { try { file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (e2) {} }
      var sp = sheet_(SH_P, ['いつ', 'だれ', '区間・店', '写真', '読み取り結果', '反映した'], [1]);
      var row = sp.getLastRow() + 1;
      sp.appendRow([now_(), by, String(b.label || ''),
                    '=IMAGE("https://drive.google.com/thumbnail?id=' + file.getId() + '&sz=w400")',
                    '', '']);
      sp.setRowHeight(row, 120);
      sp.getRange(row, 4).setNote(file.getUrl());
      return out_({ ok: true, url: file.getUrl(), id: file.getId() });
    }

    if (b.action === 'saveAll') {           // 最初の一括登録用
      var sa = sheet_(SH_C, ['id', 'name', 'date', 'updated', 'by', 'json'], [3, 4]);
      if (sa.getLastRow() > 1) sa.deleteRows(2, sa.getLastRow() - 1);
      (b.courses || []).forEach(function (c2) {
        sa.appendRow([String(c2.uid || (String(c2.date || '') + '|' + String(c2.name || ''))),
                      String(c2.name || ''), String(c2.date || ''), t, by, JSON.stringify(c2)]);
      });
      if (b.OV) {
        var cur2 = readOV_();
        var so2 = sheet_(SH_O, ['key', 'json', 'updated', 'by'], [3]);
        var rec3 = ['OV', JSON.stringify(b.OV), t, by];
        if (cur2.row > 0) so2.getRange(cur2.row, 1, 1, 4).setValues([rec3]);
        else so2.appendRow(rec3);
      }
      return out_({ ok: true, updated: t });
    }

    if (b.action === 'saveMaster') {       // 店舗・区間の一覧（見るだけ用）
      writeGrid_('stores', b.stores);
      writeGrid_('segs', b.segs);
      return out_({ ok: true, updated: t });
    }

    return out_({ ok: false, error: 'unknown action' });
  } catch (err) {
    return out_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}
