const ACCESS_KEY = "CHANGE_THIS_TO_YOUR_SECRET_KEY";
const TAB_NAME = "CloudData";

function doGet(e) {
  const callback = String((e && e.parameter && e.parameter.callback) || "");
  const key = String((e && e.parameter && e.parameter.key) || "");
  let result;
  if (key !== ACCESS_KEY) {
    result = {ok:false, error:"ভুল গোপন কী"};
  } else {
    const sheet = getDataSheet_();
    const raw = sheet.getRange("A1").getValue();
    let data = null;
    if (raw) {
      try { data = JSON.parse(raw); } catch (err) {
        result = {ok:false, error:"Sheet-এর ডেটা পড়া যাচ্ছে না"};
      }
    }
    if (!result) result = {ok:true, data:data};
  }
  const json = JSON.stringify(result).replace(/</g, "\\u003c");
  if (callback && /^[a-zA-Z_$][0-9a-zA-Z_$]*$/.test(callback)) {
    return ContentService.createTextOutput(callback + "(" + json + ");")
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return ContentService.createTextOutput(json).setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  try {
    const body = JSON.parse((e && e.postData && e.postData.contents) || "{}");
    if (String(body.key || "") !== ACCESS_KEY) {
      return ContentService.createTextOutput("Unauthorized");
    }
    if (!body.data || !Array.isArray(body.data.groups) || !Array.isArray(body.data.entries)) {
      return ContentService.createTextOutput("Invalid data");
    }
    const lock = LockService.getScriptLock();
    lock.waitLock(10000);
    try {
      getDataSheet_().getRange("A1").setValue(JSON.stringify(body.data));
    } finally {
      lock.releaseLock();
    }
    return ContentService.createTextOutput("Saved");
  } catch (err) {
    return ContentService.createTextOutput("Error: " + err.message);
  }
}

function getDataSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(TAB_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(TAB_NAME);
    sheet.getRange("A1").setValue("");
  }
  return sheet;
}
