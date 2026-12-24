// 방명록과 게스트스냅 저장소. 배포: 웹 앱, 실행: 나, 액세스: 모든 사용자.
// 먼저 setupGuestbook 와 setupSnapFolder 를 한 번씩 실행한 뒤 배포합니다.
// 게스트스냅 파일은 비공개 Drive 폴더에 저장됩니다.

var PRIVATE_NAME = "모바일청첩장 방명록";
var PUBLIC_NAME = "모바일청첩장 방명록 공개";
var PRIVATE_HEADERS = ["id", "name", "date", "message", "passwordHash"];
var PUBLIC_HEADERS = ["id", "name", "date", "message"];
var MAX_NOTES = 500;
var SNAP_FOLDER_NAME = "모바일청첩장 게스트스냅";
var SNAP_MAX_BYTES = 20 * 1024 * 1024;
var SNAP_OPEN_AT = new Date("2027-02-20T00:00:00+09:00");

function json_(data) {
  return ContentService
    .createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
}

function props_() {
  return PropertiesService.getScriptProperties();
}

function hash_(password) {
  var salt = props_().getProperty("SALT");
  var bytes = Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256,
    salt + "\n" + String(password),
    Utilities.Charset.UTF_8
  );
  return bytes.map(function (b) {
    var v = (b + 256) % 256;
    return ("0" + v.toString(16)).slice(-2);
  }).join("");
}

function textColumn_(sheet) {
  sheet.getRange(1, 1, Math.max(sheet.getMaxRows(), 2), 1).setNumberFormat("@");
}

function ensureSheet_(ss, headers) {
  var sheet = ss.getSheets()[0];
  if (String(sheet.getRange(1, 1).getValue()) !== headers[0]) {
    sheet.clear();
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  }
  textColumn_(sheet);
  return sheet;
}

function openOrCreate_(key, name, headers) {
  var id = props_().getProperty(key);
  var ss = id ? SpreadsheetApp.openById(id) : SpreadsheetApp.create(name);
  if (!id) props_().setProperty(key, ss.getId());
  return ensureSheet_(ss, headers);
}

function privateSheet_() {
  return openOrCreate_("PRIVATE_SHEET_ID", PRIVATE_NAME, PRIVATE_HEADERS);
}

function publicSheet_() {
  return openOrCreate_("PUBLIC_SHEET_ID", PUBLIC_NAME, PUBLIC_HEADERS);
}

function setupGuestbook() {
  if (!props_().getProperty("SALT")) props_().setProperty("SALT", Utilities.getUuid());
  privateSheet_();
  var sheet = publicSheet_();
  var file = DriveApp.getFileById(sheet.getParent().getId());
  if (file.getSharingAccess() !== DriveApp.Access.ANYONE_WITH_LINK) {
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  }
  Logger.log(props_().getProperty("PUBLIC_SHEET_ID"));
  return sheet.getParent().getId();
}

function snapFolder_() {
  var id = props_().getProperty("SNAP_FOLDER_ID");
  if (id) {
    try {
      return DriveApp.getFolderById(id);
    } catch (err) {}
  }
  var folder = DriveApp.createFolder(SNAP_FOLDER_NAME);
  props_().setProperty("SNAP_FOLDER_ID", folder.getId());
  return folder;
}

function setupSnapFolder() {
  var folder = snapFolder_();
  Logger.log(folder.getId());
  return folder.getId();
}

function snapMimeOk_(mime) {
  return /^image\/(jpeg|png|webp|heic|heif)$/.test(mime) || /^video\/(mp4|quicktime|webm)$/.test(mime);
}

function snapMimeFromName_(name, mime) {
  var type = String(mime || "").toLowerCase();
  if (snapMimeOk_(type)) return type;
  var lower = String(name || "").toLowerCase();
  if (/\.jpe?g$/.test(lower)) return "image/jpeg";
  if (/\.png$/.test(lower)) return "image/png";
  if (/\.webp$/.test(lower)) return "image/webp";
  if (/\.heic$/.test(lower)) return "image/heic";
  if (/\.heif$/.test(lower)) return "image/heif";
  if (/\.mp4$/.test(lower)) return "video/mp4";
  if (/\.mov$/.test(lower)) return "video/quicktime";
  if (/\.webm$/.test(lower)) return "video/webm";
  return type;
}

function snapSafeName_(name) {
  var text = String(name || "guest").replace(/[\\\/:*?"<>|]/g, "_").trim();
  return text.slice(0, 80) || "guest";
}

function uploadSnap_(data) {
  if (new Date() < SNAP_OPEN_AT) return { ok: false, error: "closed" };
  var mime = snapMimeFromName_(data.name, data.mime);
  var encoded = String(data.data || "");
  if (!snapMimeOk_(mime) || !encoded) return { ok: false, error: "type" };
  var bytes;
  try {
    bytes = Utilities.base64Decode(encoded);
  } catch (err) {
    return { ok: false, error: "type" };
  }
  if (!bytes.length || bytes.length > SNAP_MAX_BYTES) return { ok: false, error: "size" };
  var stamp = Utilities.formatDate(new Date(), "Asia/Seoul", "yyyyMMdd-HHmmss");
  var blob = Utilities.newBlob(bytes, mime, stamp + "-" + snapSafeName_(data.name));
  snapFolder_().createFile(blob);
  return { ok: true };
}

function clip_(value, max) {
  return String(value || "").trim().slice(0, max);
}

function safe_(value) {
  var text = String(value || "");
  if (/^[=+\-@]/.test(text)) text = "'" + text;
  return text;
}

function list_() {
  var values = publicSheet_().getDataRange().getValues();
  var notes = [];
  for (var i = 1; i < values.length; i++) {
    if (!values[i][0]) continue;
    notes.push({
      id: String(values[i][0]),
      name: String(values[i][1]),
      date: String(values[i][2]),
      message: String(values[i][3])
    });
  }
  return notes;
}

function findRow_(sheet, id) {
  var values = sheet.getDataRange().getValues();
  for (var i = 1; i < values.length; i++) {
    if (String(values[i][0]) === String(id)) return i + 1;
  }
  return 0;
}

function add_(data) {
  var name = clip_(data.name, 20);
  var message = clip_(data.message, 200);
  var password = String(data.password || "").trim().slice(0, 20);
  var date = clip_(data.date, 10);
  var id = clip_(data.id, 20);
  if (!name || !message || !password || !id) return { ok: false, error: "required" };
  if (data.website) return { ok: false, error: "spam" };
  var priv = privateSheet_();
  if (findRow_(priv, id)) return { ok: true };
  if (priv.getLastRow() - 1 >= MAX_NOTES) return { ok: false, error: "full" };
  priv.appendRow([id, safe_(name), safe_(date), safe_(message), hash_(password)]);
  var pub = publicSheet_();
  pub.insertRowAfter(1);
  pub.getRange(2, 1, 1, 4).setValues([[id, safe_(name), safe_(date), safe_(message)]]);
  pub.getRange(2, 1).setNumberFormat("@");
  return { ok: true };
}

function remove_(data) {
  var id = String(data.id || "");
  var password = String(data.password || "").trim();
  var priv = privateSheet_();
  var row = findRow_(priv, id);
  if (!row) return { ok: true };
  var stored = String(priv.getRange(row, 5).getValue());
  if (hash_(password) !== stored) return { ok: false, error: "password" };
  priv.deleteRow(row);
  var pub = publicSheet_();
  var publicRow = findRow_(pub, id);
  if (publicRow) pub.deleteRow(publicRow);
  return { ok: true };
}

function handle_(data) {
  var action = data.action || "list";
  if (action === "upload") {
    try {
      return json_(uploadSnap_(data));
    } catch (err) {
      return json_({ ok: false, error: "server" });
    }
  }
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
  } catch (err) {
    return json_({ ok: false, error: "busy" });
  }
  try {
    if (!props_().getProperty("SALT")) props_().setProperty("SALT", Utilities.getUuid());
    if (action === "info") {
      publicSheet_();
      return json_({ ok: true, sheetId: props_().getProperty("PUBLIC_SHEET_ID") });
    }
    if (action === "list") return json_({ ok: true, notes: list_() });
    if (action === "add") return json_(add_(data));
    if (action === "delete") return json_(remove_(data));
    return json_({ ok: false, error: "unknown" });
  } catch (err) {
    return json_({ ok: false, error: "server" });
  } finally {
    lock.releaseLock();
  }
}

function doGet(e) {
  return handle_(e && e.parameter ? e.parameter : {});
}

function doPost(e) {
  var data = {};
  try {
    data = JSON.parse(e.postData && e.postData.contents ? e.postData.contents : "{}");
  } catch (err) {
    data = e && e.parameter ? e.parameter : {};
  }
  return handle_(data);
}
