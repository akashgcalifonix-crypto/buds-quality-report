const ACCESS_PIN = "1234"; // Change to your 4-digit PIN
const FILE_NAME = "califonix_buds_qa_state.json";

function getOrCreateFile_() {
  const files = DriveApp.getFilesByName(FILE_NAME);
  if (files.hasNext()) return files.next();
  return DriveApp.createFile(FILE_NAME, JSON.stringify({}), MimeType.PLAIN_TEXT);
}

function jsonOut_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  const pin = (e && e.parameter && e.parameter.pin) || "";
  if (pin !== ACCESS_PIN) return jsonOut_({ ok: false, error: "Invalid PIN" });

  const file = getOrCreateFile_();
  const txt = file.getBlob().getDataAsString() || "{}";
  let payload = {};
  try { payload = JSON.parse(txt); } catch (_) {}
  return jsonOut_({ ok: true, payload });
}

function doPost(e) {
  try {
    const body = JSON.parse((e && e.postData && e.postData.contents) || "{}");
    if (body.pin !== ACCESS_PIN) return jsonOut_({ ok: false, error: "Invalid PIN" });

    const file = getOrCreateFile_();
    file.setContent(JSON.stringify(body.payload || {}));
    return jsonOut_({ ok: true, savedAt: new Date().toISOString() });
  } catch (err) {
    return jsonOut_({ ok: false, error: String(err) });
  }
}
