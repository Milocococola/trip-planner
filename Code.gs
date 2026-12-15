/**
 * 旅程規劃同步後端（Google Apps Script + Google Sheet）
 * 整包 JSON 存在工作表「data」的 A1 儲存格，簡單可靠。
 *
 * 安全：前端放在公開的 GitHub Pages，原始碼任何人看得到，
 * 所以同步網址本身不能當鑰匙。每次讀寫都要帶存取鑰匙：
 *   讀取 GET  ?k=<鑰匙>
 *   寫入 POST {"key":"<鑰匙>","data":{trips:[...]}}
 *   照片 POST {"key":"<鑰匙>","action":"uploadPhoto","name":"x.jpg",
 *              "mime":"image/jpeg","data":"<base64>"}
 *        → 存到 Drive 資料夾「旅程規劃照片」，回傳 {ok:true,url:"..."}
 *        同步 JSON 只存照片 URL，不存 base64（Sheet A1 有 5 萬字元上限）。
 *        首次部署此版會多要求 Google Drive 授權，重新部署時按允許即可。
 *   翻譯 POST {"key":"<鑰匙>","action":"translate","text":"<品名>"}
 *        → 用 Gemini 翻成繁體中文，回傳 {ok:true,text:"..."}。
 *        Gemini 金鑰存在指令碼屬性（見下方雙金鑰說明）；兩把都未設定時回
 *        {ok:false,error:"no_ai_key"}，前端會改用免費翻譯備援。
 *   辨識 POST {"key":"<鑰匙>","action":"ocrPhoto","kind":"expense"|"souvenir",
 *              "mime":"image/jpeg","data":"<base64>","dest":"目的地"}
 *        → 用 Gemini 視覺辨識照片（收據拆品項/商品包裝品名，
 *          品名已翻成繁體中文），回傳 {ok:true,result:{...}}；
 *          兩把金鑰都未設定回 no_ai_key，前端改用手機端 Tesseract 備援。
 *   AI 問答 POST {"key":"<鑰匙>","action":"askAi","question":"這是什麼？",
 *              "imageBase64":"<base64，可省略>","mime":"image/jpeg",
 *              "context":"旅程目的地等背景，可省略"}
 *        → 用 Gemini 看照片＋問題，以繁體中文回答，回傳 {ok:true,answer:"..."}；
 *          兩把金鑰都未設定回 no_ai_key。
 *   Gemini 雙金鑰：優先用指令碼屬性 GEMINI_KEY_2（另一個帳號），
 *        額度滿（HTTP 429）或被拒（HTTP 403）時自動改用 GEMINI_KEY
 *        （原帳號）重試一次；任一把有設定即可，兩把都沒設定回 no_ai_key。
 * 鑰匙存在 Apps Script 的「指令碼屬性」ACCESS_KEY，
 * 不寫在程式碼裡（Code.gs 就算被公開也沒關係）。
 * 家人用分享連結 https://<帳號>.github.io/trip-planner/#k=<鑰匙> 開啟即可，
 * # 後面的鑰匙不會送到 GitHub。
 *
 * 設定鑰匙：Apps Script 編輯器左側「專案設定」→「指令碼屬性」
 *           → 新增屬性 ACCESS_KEY，值填一串隨機字串（至少 20 字元）。
 *           →（選用）新增屬性 GEMINI_KEY，值填 Gemini API 金鑰，
 *             即可啟用 AI 翻譯、AI 照片辨識與 AI 問答；不設定也不影響
 *             其他功能（照片辨識會改用手機端 Tesseract）。
 *           →（選用）再新增屬性 GEMINI_KEY_2，值填另一個帳號的
 *             Gemini API 金鑰：AI 功能會優先用 GEMINI_KEY_2 的額度，
 *             額度滿（429）或被拒（403）時自動切換 GEMINI_KEY 重試一次。
 *             只設定其中一把也可以，兩把都沒設定時 AI 功能回 no_ai_key。
 * 部署：部署 > 新增部署作業 > 網頁應用程式
 *       執行身分：我；存取權：任何人
 * 改完程式碼要「部署 > 管理部署作業 > 編輯 > 新版本」才會生效。
 */

var SHEET_NAME = 'data';
var CELL = 'A1';

function getSheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) sheet = ss.insertSheet(SHEET_NAME);
  return sheet;
}

function jsonOut_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

/** 沒設定鑰匙時一律拒絕（fail closed），避免忘記設定就全公開。 */
function keyOk_(given) {
  var expected = PropertiesService.getScriptProperties().getProperty('ACCESS_KEY');
  if (!expected || !given) return false;
  given = String(given);
  if (given.length !== expected.length) return false;
  var diff = 0;
  for (var i = 0; i < expected.length; i++) {
    diff |= given.charCodeAt(i) ^ expected.charCodeAt(i);
  }
  return diff === 0;
}

/** 讀取全部資料：需要 ?k=<鑰匙>；尚無資料時回傳空 trips */
function doGet(e) {
  if (!keyOk_(e && e.parameter && e.parameter.k)) {
    return jsonOut_({ ok: false, error: 'unauthorized' });
  }
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var raw = getSheet_().getRange(CELL).getValue();
    if (!raw) return jsonOut_({ trips: [] });
    // 直接回傳儲存的 JSON 文字
    return ContentService
      .createTextOutput(String(raw))
      .setMimeType(ContentService.MimeType.JSON);
  } finally {
    lock.releaseLock();
  }
}

var PHOTO_FOLDER = '旅程規劃照片';

/** 照片上傳：驗證鑰匙後存到 Drive 資料夾，設為知道連結的人可檢視，回傳縮圖 URL */
function uploadPhoto_(payload) {
  var mime = String(payload.mime || 'image/jpeg');
  if (['image/jpeg', 'image/png', 'image/webp'].indexOf(mime) < 0) {
    return jsonOut_({ ok: false, error: '不支援的圖片格式' });
  }
  var b64 = String(payload.data || '');
  if (!b64 || b64.length > 8 * 1024 * 1024) { // base64 上限約 8MB（前端已壓縮，正常遠小於此）
    return jsonOut_({ ok: false, error: '照片太大或沒有資料' });
  }
  var name = String(payload.name || 'photo.jpg').replace(/[^\w.\-]/g, '_').slice(0, 80);
  var folders = DriveApp.getFoldersByName(PHOTO_FOLDER);
  var folder = folders.hasNext() ? folders.next() : DriveApp.createFolder(PHOTO_FOLDER);
  var blob = Utilities.newBlob(Utilities.base64Decode(b64), mime, name);
  var file = folder.createFile(blob);
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return jsonOut_({
    ok: true,
    id: file.getId(),
    url: 'https://drive.google.com/thumbnail?id=' + file.getId() + '&sz=w800'
  });
}

/**
 * Gemini 金鑰清單（優先順序）：GEMINI_KEY_2（另一個帳號，優先用他的額度）
 * → GEMINI_KEY（原帳號，備援）。任一把有設定就可用；都沒設定回空陣列。
 * 金鑰只存在指令碼屬性，不進前端原始碼。
 */
function geminiKeys_() {
  var props = PropertiesService.getScriptProperties();
  var keys = [];
  var key2 = String(props.getProperty('GEMINI_KEY_2') || '').trim();
  var key1 = String(props.getProperty('GEMINI_KEY') || '').trim();
  if (key2) keys.push(key2);
  if (key1) keys.push(key1);
  return keys;
}

/**
 * 共用 Gemini 呼叫：先用第一把金鑰，HTTP 429（額度滿）或 403（被拒）
 * 時自動改用下一把重試一次；其他錯誤不切換、照原樣回報。
 * 回傳 {status, data, text}（成功）或 {error:'no_ai_key'|'gemini_http_<status>'}。
 * 網路例外直接往外丟，由呼叫端 catch 成 gemini_failed（不切換金鑰）。
 * 注意：不要加 generationConfig，此模型曾因此回 400。
 */
function geminiFetch_(parts) {
  var keys = geminiKeys_();
  if (!keys.length) return { error: 'no_ai_key' };
  for (var i = 0; i < keys.length; i++) {
    var response = UrlFetchApp.fetch(
      'https://generativelanguage.googleapis.com/v1beta/models/gemini-flash-lite-latest:generateContent?key=' +
        encodeURIComponent(keys[i]),
      {
        method: 'post',
        contentType: 'application/json',
        payload: JSON.stringify({ contents: [{ parts: parts }] }),
        muteHttpExceptions: true
      }
    );
    var status = response.getResponseCode();
    if ((status === 429 || status === 403) && i < keys.length - 1) {
      continue; // 這把額度滿/被拒，換下一把重試
    }
    if (status < 200 || status >= 300) {
      return { status: status, error: 'gemini_http_' + status };
    }
    var data = JSON.parse(response.getContentText());
    var text = data && data.candidates && data.candidates[0] &&
      data.candidates[0].content && data.candidates[0].content.parts &&
      data.candidates[0].content.parts[0] && data.candidates[0].content.parts[0].text;
    return { status: status, data: data, text: String(text || '').trim() };
  }
}

/**
 * AI 翻譯：驗證鑰匙後（由 doPost 先驗證）用 Gemini 把品名翻成繁體中文。
 * 金鑰只存在指令碼屬性（GEMINI_KEY_2 優先、GEMINI_KEY 備援），
 * 不進前端原始碼；兩把都未設定時回 no_ai_key，讓前端改用免費翻譯。
 * 只送品名文字，不送照片。
 */
function translateWithGemini_(payload) {
  var text = String((payload && payload.text) || '').trim().slice(0, 200);
  if (!text) return jsonOut_({ ok: false, error: 'empty_text' });

  if (!geminiKeys_().length) return jsonOut_({ ok: false, error: 'no_ai_key' });

  var prompt = '把以下商品名稱/收據品項翻譯成繁體中文，只回傳翻譯結果，不要解釋。' +
    '若是品牌名保留原文並加上中文說明。文字：' + text;
  try {
    var res = geminiFetch_([{ text: prompt }]);
    if (res.error) return jsonOut_({ ok: false, error: res.error });
    var translated = res.text;
    if (!translated) return jsonOut_({ ok: false, error: 'gemini_empty' });
    return jsonOut_({ ok: true, text: translated });
  } catch (err) {
    return jsonOut_({ ok: false, error: 'gemini_failed' });
  }
}

/**
 * AI 照片辨識：驗證鑰匙後（由 doPost 先驗證）用 Gemini 視覺辨識照片。
 * Tesseract 對小字中文收據太弱（實測全是亂碼），改由 Gemini 直接看圖：
 * expense 拆收據品項、souvenir 認商品包裝品名，品名都翻成繁體中文。
 * 金鑰只存在指令碼屬性（GEMINI_KEY_2 優先、GEMINI_KEY 備援）；
 * 兩把都未設定回 no_ai_key，前端改用 Tesseract 備援。
 * 注意：不要加 generationConfig，此模型曾因此回 400。
 */
function ocrPhoto_(payload) {
  if (!geminiKeys_().length) return jsonOut_({ ok: false, error: 'no_ai_key' });

  var mime = String(payload.mime || 'image/jpeg');
  if (['image/jpeg', 'image/png', 'image/webp'].indexOf(mime) < 0) {
    return jsonOut_({ ok: false, error: '不支援的圖片格式' });
  }
  var b64 = String(payload.data || '');
  if (!b64 || b64.length > 8 * 1024 * 1024) { // 前端送壓縮圖，正常遠小於此
    return jsonOut_({ ok: false, error: '照片太大或沒有資料' });
  }
  var kind = payload.kind === 'souvenir' ? 'souvenir' : 'expense';
  /* 記帳 app 傳入使用者自己的支出分類清單，逐項判斷分類用 */
  var cats = [];
  if (Array.isArray(payload.categories)) {
    cats = payload.categories.map(function (c) { return String(c || '').trim().slice(0, 30); })
      .filter(function (c) { return c; }).slice(0, 60);
  }
  var dest = String(payload.dest || '').trim().slice(0, 50);
  var destHint = dest ? '（旅行目的地：' + dest + '）' : '';

  var prompt = kind === 'expense'
    ? '辨識這張收據照片' + destHint + '，只回傳 JSON，不要解釋、不要 markdown 圍欄，格式：' +
      '{"items":[{"name":"品名(翻成繁體中文)","original":"原文品名","amount":數字' +
      (cats.length ? ',"category":"分類"' : '') + '}],' +
      '"total":總額數字或null,"currency":"THB/TWD/USD等幣別代碼","store":"店名"}。' +
      '逐項列出購買品項與各自金額；排除小計、稅金、現金、找零、折扣、會員點數等非品項行，' +
      '服務費保留為品項。數量大於1時品名後加 ×數量，金額填該項總價。' +
      (cats.length
        ? '每一項都要個別判斷分類 category，只能從以下分類清單選一個、原文照抄：' +
          cats.join('、') + '。同一家店買的東西不一定同分類，逐項依品項本身判斷' +
          '（例如超商的咖啡是飲料、衛生紙是生活用品、便當是餐飲）；' +
          '服務費跟著主要消費的分類。判斷不出來就選「其他」（清單裡有才選）。'
        : '') +
      '看不清楚的品項不要猜，寧可少列。'
    : '辨識這張商品照片' + destHint + '，只回傳 JSON，不要解釋、不要 markdown 圍欄，格式：' +
      '{"name":"品名(翻成繁體中文)","original":"原文品名"}。' +
      '品牌名保留原文並加上中文說明。看不出品名時 name 與 original 都回空字串。';

  try {
    var res = geminiFetch_([
      { text: prompt },
      { inlineData: { mimeType: mime, data: b64 } }
    ]);
    if (res.error) return jsonOut_({ ok: false, error: res.error });
    var text = res.text;
    if (!text) return jsonOut_({ ok: false, error: 'gemini_empty' });
    /* 去掉 ```json 圍欄，再擷取第一個 { 到最後一個 } 解析 */
    text = text.replace(/^```(?:json)?\s*/i, '').replace(/\s*```$/, '');
    var start = text.indexOf('{'), end = text.lastIndexOf('}');
    if (start < 0 || end <= start) return jsonOut_({ ok: false, error: 'gemini_bad_json' });
    var result = JSON.parse(text.slice(start, end + 1));
    if (!result || typeof result !== 'object') {
      return jsonOut_({ ok: false, error: 'gemini_bad_json' });
    }
    return jsonOut_({ ok: true, result: result });
  } catch (err) {
    return jsonOut_({ ok: false, error: 'gemini_failed' });
  }
}


/**
 * AI 問答：驗證鑰匙後（由 doPost 先驗證）用 Gemini 回答問題，可附照片。
 * 拍菜單問這是什麼、拍景點問介紹、拍商品問值不值得買都走這裡。
 * 金鑰只存在指令碼屬性（GEMINI_KEY_2 優先、GEMINI_KEY 備援）；
 * 兩把都未設定回 no_ai_key。
 * 注意：不要加 generationConfig，此模型曾因此回 400。
 */
function askAi_(payload) {
  if (!geminiKeys_().length) return jsonOut_({ ok: false, error: 'no_ai_key' });

  var question = String(payload.question || '').trim().slice(0, 500);
  var context = String(payload.context || '').trim().slice(0, 2000);
  var b64 = String(payload.imageBase64 || payload.data || '');
  if (!question && !b64) return jsonOut_({ ok: false, error: 'empty_question' });
  if (!question) question = '這是什麼？請介紹照片裡的內容。';
  if (b64.length > 8 * 1024 * 1024) { // 前端送壓縮圖，正常遠小於此
    return jsonOut_({ ok: false, error: '照片太大' });
  }
  var mime = String(payload.mime || 'image/jpeg');
  if (b64 && ['image/jpeg', 'image/png', 'image/webp'].indexOf(mime) < 0) {
    return jsonOut_({ ok: false, error: '不支援的圖片格式' });
  }

  var prompt = '你是一位陪台灣旅客出國的旅行助手，一律用繁體中文回答，' +
    '簡潔實用、條列清楚，不要用 markdown 表格。' +
    (context ? '旅程背景：' + context + '。' : '') +
    (b64 ? '請結合照片內容回答；照片是菜單就翻譯並推薦招牌菜，' +
           '是商品就說明用途與值不值得買（價格看不到就明說），' +
           '是景點/招牌/文件就介紹或翻譯重點。看不清楚的地方不要猜，明說看不清楚。' : '') +
    '問題：' + question;

  var parts = [{ text: prompt }];
  if (b64) parts.push({ inlineData: { mimeType: mime, data: b64 } });

  try {
    var res = geminiFetch_(parts);
    if (res.error) return jsonOut_({ ok: false, error: res.error });
    var answer = res.text;
    if (!answer) return jsonOut_({ ok: false, error: 'gemini_empty' });
    return jsonOut_({ ok: true, answer: answer });
  } catch (err) {
    return jsonOut_({ ok: false, error: 'gemini_failed' });
  }
}

/* ================= 記帳多使用者（帳號＋密碼） =================
 * 與旅程同步共用同一個試算表，但資料完全分開：
 *   工作表 ledgerUsers：username | salt | hash | tokenHash | createdAt |
 *                       disabled | role | failCount | lockedUntil
 *                       密碼只存 SHA-256(salt+password)；登入 token 只存其
 *                       SHA-256（可多裝置，逗號分隔保留最近 5 個）。
 *   工作表 ledgerData ：username | jsonChunk1 | jsonChunk2 | ...
 *                       每位使用者一列，帳本 JSON 以 40000 字元分塊存
 *                       B 欄起（避開單一儲存格 5 萬字元上限）。
 * 這些 action 不需要 ACCESS_KEY，改以帳號密碼或帳號+token 驗證：
 *   ledgerRegister {username,password}
 *       開放任何人自由註冊，不需管理者核准。唯一管理者是帳號
 *       scott790502（role=admin），其他人一律 role=user。
 *       回 {ok,username,token,role}
 *   ledgerLogin {username,password} → {ok,username,token,role}
 *       帳號不存在/密碼錯/已停用一律回 {ok:false,error:'bad_login'}；
 *       連續失敗 10 次鎖定 10 分鐘。
 *   ledgerGet {username,token} → {ok,ledger}
 *       管理者 scott790502 帳本為空時，自動繼承舊共用資料的
 *       data.ledger（v1 單人版資料）並寫入自己的 ledgerData 列。
 *   ledgerSave {username,token,ledger} → {ok,savedAt}（上限約 2MB）
 *   ledgerChangePassword {username,token,oldPassword,newPassword}
 *       → {ok,token}（舊 token 全部失效）
 *   ledgerAdminList {username,token}（僅 scott790502）→ {ok,users:[...]}（不含雜湊）
 *   ledgerAdminReset {username,token,target,newPassword}（僅 scott790502）
 *   ledgerAdminDisable {username,token,target,disabled}（僅 scott790502，不可停用自己）
 * ocrPhoto / uploadPhoto 除了 ACCESS_KEY，也接受記帳帳號+token。
 */

var LEDGER_USERS_SHEET = 'ledgerUsers';
var LEDGER_DATA_SHEET = 'ledgerData';
var LEDGER_CHUNK = 40000;
var LEDGER_MAX_JSON = 2000000;
var LEDGER_ADMIN_USERNAME = 'scott790502'; // 唯一管理者，其他帳號不可管理他人
function ledgerRole_(username) {
  return username === LEDGER_ADMIN_USERNAME ? 'admin' : 'user';
}

function getOrCreateSheet_(name) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(name);
  if (!sheet) sheet = ss.insertSheet(name);
  return sheet;
}

function sha256Hex_(text) {
  var bytes = Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256, String(text), Utilities.Charset.UTF_8);
  var out = '';
  for (var i = 0; i < bytes.length; i++) {
    var b = bytes[i] < 0 ? bytes[i] + 256 : bytes[i];
    out += (b < 16 ? '0' : '') + b.toString(16);
  }
  return out;
}

function constEq_(a, b) {
  a = String(a || ''); b = String(b || '');
  if (!a || a.length !== b.length) return false;
  var diff = 0;
  for (var i = 0; i < a.length; i++) diff |= a.charCodeAt(i) ^ b.charCodeAt(i);
  return diff === 0;
}

function newToken_() {
  return (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, '');
}

/** 讀全部使用者。回傳 [{row,username,salt,hash,tokenHash,createdAt,disabled,role,failCount,lockedUntil}] */
function readLedgerUsers_() {
  var sheet = getOrCreateSheet_(LEDGER_USERS_SHEET);
  var last = sheet.getLastRow();
  if (last < 1) return [];
  var values = sheet.getRange(1, 1, last, 9).getValues();
  var users = [];
  for (var i = 0; i < values.length; i++) {
    var v = values[i];
    if (!String(v[0] || '').trim()) continue;
    users.push({
      row: i + 1,
      username: String(v[0]),
      salt: String(v[1] || ''),
      hash: String(v[2] || ''),
      tokenHash: String(v[3] || ''),
      createdAt: v[4] ? new Date(v[4]).toISOString() : '',
      disabled: v[5] === true || String(v[5]).toLowerCase() === 'true',
      role: String(v[6] || 'user'),
      failCount: Number(v[7]) || 0,
      lockedUntil: Number(v[8]) || 0
    });
  }
  return users;
}

function findLedgerUser_(users, username) {
  username = String(username || '');
  for (var i = 0; i < users.length; i++) {
    if (users[i].username === username) return users[i];
  }
  return null;
}

function setUserCell_(user, col, value) {
  getOrCreateSheet_(LEDGER_USERS_SHEET).getRange(user.row, col).setValue(value);
}

/** 發新 token 給使用者（保留最近 5 個裝置），回傳原始 token（只回這一次）。 */
function issueToken_(user) {
  var token = newToken_();
  var hashes = user.tokenHash ? user.tokenHash.split(',').filter(Boolean) : [];
  hashes.push(sha256Hex_(token));
  while (hashes.length > 5) hashes.shift();
  user.tokenHash = hashes.join(',');
  setUserCell_(user, 4, user.tokenHash);
  return token;
}

/** 以帳號+token 驗證；成功回使用者物件，失敗/停用回 null。 */
function ledgerAuth_(username, token) {
  if (!username || !token) return null;
  var user = findLedgerUser_(readLedgerUsers_(), username);
  if (!user || user.disabled || !user.tokenHash) return null;
  var given = sha256Hex_(String(token));
  var hashes = user.tokenHash.split(',');
  for (var i = 0; i < hashes.length; i++) {
    if (constEq_(given, hashes[i])) return user;
  }
  return null;
}

function validUsername_(u) {
  return /^[\w\u4e00-\u9fff]{2,20}$/.test(String(u || ''));
}
function validPassword_(p) {
  p = String(p || '');
  return p.length >= 6 && p.length <= 100;
}

function ledgerRegister_(payload) {
  var username = String(payload.username || '').trim();
  var password = String(payload.password || '');
  if (!validUsername_(username)) return jsonOut_({ ok: false, error: 'invalid_username' });
  if (!validPassword_(password)) return jsonOut_({ ok: false, error: 'weak_password' });
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var users = readLedgerUsers_();
    var role = ledgerRole_(username); // 開放註冊；只有 scott790502 是管理者
    if (findLedgerUser_(users, username)) {
      return jsonOut_({ ok: false, error: 'username_taken' });
    }
    var salt = Utilities.getUuid().replace(/-/g, '');
    var sheet = getOrCreateSheet_(LEDGER_USERS_SHEET);
    sheet.appendRow([username, salt, sha256Hex_(salt + password), '',
      new Date().toISOString(), false, role, 0, 0]);
    var user = findLedgerUser_(readLedgerUsers_(), username);
    var token = issueToken_(user);
    return jsonOut_({ ok: true, username: username, token: token, role: role });
  } finally {
    lock.releaseLock();
  }
}

function ledgerLogin_(payload) {
  var username = String(payload.username || '').trim();
  var password = String(payload.password || '');
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var user = findLedgerUser_(readLedgerUsers_(), username);
    var now = Date.now();
    if (!user || user.disabled || user.lockedUntil > now ||
        !constEq_(sha256Hex_(user.salt + password), user.hash)) {
      if (user && !user.disabled && user.lockedUntil <= now) {
        var fails = user.failCount + 1;
        if (fails >= 10) {
          setUserCell_(user, 8, 0);
          setUserCell_(user, 9, now + 10 * 60 * 1000); // 鎖 10 分鐘
        } else {
          setUserCell_(user, 8, fails);
        }
      }
      return jsonOut_({ ok: false, error: 'bad_login' });
    }
    if (user.failCount || user.lockedUntil) {
      setUserCell_(user, 8, 0);
      setUserCell_(user, 9, 0);
    }
    var token = issueToken_(user);
    return jsonOut_({ ok: true, username: user.username, token: token, role: ledgerRole_(user.username) });
  } finally {
    lock.releaseLock();
  }
}

/** 讀某使用者的帳本 JSON 物件；無資料回 null。呼叫端需已持鎖或可接受競態。 */
function readLedgerData_(username) {
  var sheet = getOrCreateSheet_(LEDGER_DATA_SHEET);
  var lastRow = sheet.getLastRow(), lastCol = sheet.getLastColumn();
  if (lastRow < 1 || lastCol < 2) return null;
  var names = sheet.getRange(1, 1, lastRow, 1).getValues();
  for (var i = 0; i < names.length; i++) {
    if (String(names[i][0]) === username) {
      var chunks = sheet.getRange(i + 1, 2, 1, lastCol - 1).getValues()[0];
      var text = chunks.map(function (c) { return String(c || ''); }).join('');
      if (!text) return null;
      try { return JSON.parse(text); } catch (e) { return null; }
    }
  }
  return null;
}

/** 寫某使用者的帳本（分塊）。呼叫端需持鎖。 */
function writeLedgerData_(username, ledger) {
  var text = JSON.stringify(ledger);
  var sheet = getOrCreateSheet_(LEDGER_DATA_SHEET);
  var lastRow = sheet.getLastRow();
  var row = 0;
  if (lastRow >= 1) {
    var names = sheet.getRange(1, 1, lastRow, 1).getValues();
    for (var i = 0; i < names.length; i++) {
      if (String(names[i][0]) === username) { row = i + 1; break; }
    }
  }
  if (!row) row = lastRow + 1;
  var chunks = [];
  for (var p = 0; p < text.length; p += LEDGER_CHUNK) {
    chunks.push(text.slice(p, p + LEDGER_CHUNK));
  }
  if (!chunks.length) chunks = [''];
  var width = Math.max(sheet.getLastColumn(), chunks.length + 1);
  sheet.getRange(row, 1, 1, width).clearContent();
  sheet.getRange(row, 1, 1, chunks.length + 1)
    .setValues([[username].concat(chunks)]);
}

function ledgerGet_(payload) {
  var user = ledgerAuth_(payload.username, payload.token);
  if (!user) return jsonOut_({ ok: false, error: 'unauthorized' });
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var ledger = readLedgerData_(user.username);
    if (!ledger && user.username === LEDGER_ADMIN_USERNAME) {
      /* v1 單人版資料存在共用物件的 data.ledger，admin 首次登入自動繼承 */
      try {
        var raw = getSheet_().getRange(CELL).getValue();
        var shared = raw ? JSON.parse(String(raw)) : null;
        if (shared && shared.ledger && typeof shared.ledger === 'object') {
          ledger = shared.ledger;
          writeLedgerData_(user.username, ledger);
        }
      } catch (e) { /* 繼承失敗就當空帳本，不擋登入 */ }
    }
    return jsonOut_({ ok: true, ledger: ledger || { entries: [] } });
  } finally {
    lock.releaseLock();
  }
}

function ledgerSave_(payload) {
  var user = ledgerAuth_(payload.username, payload.token);
  if (!user) return jsonOut_({ ok: false, error: 'unauthorized' });
  var ledger = payload.ledger;
  if (!ledger || typeof ledger !== 'object' || Array.isArray(ledger) ||
      (ledger.entries !== undefined && !Array.isArray(ledger.entries))) {
    return jsonOut_({ ok: false, error: 'bad_ledger' });
  }
  if (JSON.stringify(ledger).length > LEDGER_MAX_JSON) {
    return jsonOut_({ ok: false, error: 'ledger_too_large' });
  }
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    writeLedgerData_(user.username, ledger);
  } finally {
    lock.releaseLock();
  }
  return jsonOut_({ ok: true, savedAt: new Date().toISOString() });
}

function ledgerChangePassword_(payload) {
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var user = ledgerAuth_(payload.username, payload.token);
    if (!user) return jsonOut_({ ok: false, error: 'unauthorized' });
    if (!constEq_(sha256Hex_(user.salt + String(payload.oldPassword || '')), user.hash)) {
      return jsonOut_({ ok: false, error: 'bad_login' });
    }
    if (!validPassword_(payload.newPassword)) {
      return jsonOut_({ ok: false, error: 'weak_password' });
    }
    var salt = Utilities.getUuid().replace(/-/g, '');
    setUserCell_(user, 2, salt);
    setUserCell_(user, 3, sha256Hex_(salt + String(payload.newPassword)));
    user.tokenHash = '';
    setUserCell_(user, 4, ''); // 舊 token 全部失效
    var token = issueToken_(user);
    return jsonOut_({ ok: true, token: token });
  } finally {
    lock.releaseLock();
  }
}

function ledgerAdmin_(payload) {
  var user = ledgerAuth_(payload.username, payload.token);
  // 只有 scott790502 本人可管理其他帳號，不看試算表裡存的 role
  if (!user || user.username !== LEDGER_ADMIN_USERNAME) return null;
  return user;
}

function ledgerAdminList_(payload) {
  if (!ledgerAdmin_(payload)) return jsonOut_({ ok: false, error: 'unauthorized' });
  var users = readLedgerUsers_().map(function (u) {
    return { username: u.username, role: ledgerRole_(u.username), disabled: u.disabled, createdAt: u.createdAt };
  });
  return jsonOut_({ ok: true, users: users });
}

function ledgerAdminReset_(payload) {
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    if (!ledgerAdmin_(payload)) return jsonOut_({ ok: false, error: 'unauthorized' });
    if (!validPassword_(payload.newPassword)) {
      return jsonOut_({ ok: false, error: 'weak_password' });
    }
    var target = findLedgerUser_(readLedgerUsers_(), String(payload.target || ''));
    if (!target) return jsonOut_({ ok: false, error: 'no_such_user' });
    var salt = Utilities.getUuid().replace(/-/g, '');
    setUserCell_(target, 2, salt);
    setUserCell_(target, 3, sha256Hex_(salt + String(payload.newPassword)));
    setUserCell_(target, 4, ''); // 強制該使用者重新登入
    setUserCell_(target, 8, 0);
    setUserCell_(target, 9, 0);
    return jsonOut_({ ok: true });
  } finally {
    lock.releaseLock();
  }
}

function ledgerAdminDisable_(payload) {
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var admin = ledgerAdmin_(payload);
    if (!admin) return jsonOut_({ ok: false, error: 'unauthorized' });
    var target = findLedgerUser_(readLedgerUsers_(), String(payload.target || ''));
    if (!target) return jsonOut_({ ok: false, error: 'no_such_user' });
    if (target.username === admin.username) {
      return jsonOut_({ ok: false, error: 'cannot_disable_self' });
    }
    var disabled = payload.disabled === true;
    setUserCell_(target, 6, disabled);
    if (disabled) setUserCell_(target, 4, ''); // 停用即撤銷所有登入
    return jsonOut_({ ok: true, disabled: disabled });
  } finally {
    lock.releaseLock();
  }
}

/**
 * 儲存全部資料：接收 {"key":..., "data":{trips:[...]}}，驗證鑰匙後寫入 A1
 * 照片上傳：接收 {"key":..., "action":"uploadPhoto", ...}，見 uploadPhoto_
 * AI 翻譯：接收 {"key":..., "action":"translate", "text":...}，見 translateWithGemini_
 * AI 辨識：接收 {"key":..., "action":"ocrPhoto", ...}，見 ocrPhoto_
 * AI 問答：接收 {"key":..., "action":"askAi", ...}，見 askAi_
 * 未帶正確鑰匙一律拒絕（fail closed）。
 */
function doPost(e) {
  try {
    var body = (e && e.postData && e.postData.contents) || '';
    var payload = JSON.parse(body); // 驗證是合法 JSON
    if (!payload) {
      return jsonOut_({ ok: false, error: 'unauthorized' });
    }
    /* 記帳帳號 action：以帳號密碼/token 驗證，不需要 ACCESS_KEY */
    switch (payload.action) {
      case 'ledgerRegister': return ledgerRegister_(payload);
      case 'ledgerLogin': return ledgerLogin_(payload);
      case 'ledgerGet': return ledgerGet_(payload);
      case 'ledgerSave': return ledgerSave_(payload);
      case 'ledgerChangePassword': return ledgerChangePassword_(payload);
      case 'ledgerAdminList': return ledgerAdminList_(payload);
      case 'ledgerAdminReset': return ledgerAdminReset_(payload);
      case 'ledgerAdminDisable': return ledgerAdminDisable_(payload);
    }
    /* 照片上傳與 AI 辨識：ACCESS_KEY 或記帳帳號+token 任一通過即可 */
    if (payload.action === 'uploadPhoto' || payload.action === 'ocrPhoto') {
      if (!keyOk_(payload.key) && !ledgerAuth_(payload.username, payload.token)) {
        return jsonOut_({ ok: false, error: 'unauthorized' });
      }
      return payload.action === 'uploadPhoto'
        ? uploadPhoto_(payload)   // 不占 Sheet 寫入鎖
        : ocrPhoto_(payload);     // 不占 Sheet 寫入鎖
    }
    if (!keyOk_(payload.key)) {
      return jsonOut_({ ok: false, error: 'unauthorized' });
    }
    if (payload.action === 'translate') {
      return translateWithGemini_(payload); // 不占 Sheet 寫入鎖
    }
    if (payload.action === 'askAi') {
      return askAi_(payload); // 不占 Sheet 寫入鎖
    }
    var data = payload.data;
    if (!data || !Array.isArray(data.trips)) {
      return jsonOut_({ ok: false, error: '格式錯誤：需要 {key, data:{trips:[...]}}' });
    }
    var lock = LockService.getScriptLock();
    lock.waitLock(10000);
    try {
      getSheet_().getRange(CELL).setValue(JSON.stringify(data));
    } finally {
      lock.releaseLock();
    }
    return jsonOut_({ ok: true, savedAt: new Date().toISOString() });
  } catch (err) {
    return jsonOut_({ ok: false, error: String(err) });
  }
}
