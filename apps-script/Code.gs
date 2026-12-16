/**
 * BISMILLAH COMPUTER — Certificate API v4
 * Student lookup + certificate issue. Existing certificate records are preserved.
 * Required Script Property in this Certificate Apps Script project: ADMIN_PASSWORD
 */
const CONFIG = {
  CERTIFICATE_SPREADSHEET_ID: "1KBmOo_znFs6U-0Wf-JiMco1z8w2OtbgOT0SMcctSkWQ",
  STUDENT_SPREADSHEET_ID: "1uMuN5RsMD07JXdDuaqJ3aGeHTvAV3rDTLZBcwBFgz1E",
  STUDENT_SHEET_NAME: "Students",
  TIMEZONE: "Asia/Dhaka"
};

function getCertificateSheet() {
  const sh = SpreadsheetApp.openById(CONFIG.CERTIFICATE_SPREADSHEET_ID).getSheets()[0];
  if (!sh) throw new Error("Certificate Sheet-এর কোনো ট্যাব পাওয়া যায়নি।");
  if (!sh.getRange("A1").getValue()) sh.getRange("A1").setValue("Certificate ID");
  return sh;
}
function setupSystem() {
  getCertificateSheet();
  return "Certificate system checked. Existing records were not changed.";
}
function jsonOutput(data) {
  return ContentService.createTextOutput(JSON.stringify(data)).setMimeType(ContentService.MimeType.JSON);
}
function clean_(v, n) { return String(v == null ? "" : v).trim().slice(0, n || 200); }
function checkAdminPassword_(password) {
  const expected = PropertiesService.getScriptProperties().getProperty("ADMIN_PASSWORD");
  if (!expected) throw new Error("এই Apps Script-এর Script Properties-এ ADMIN_PASSWORD সেট করুন।");
  if (!password || String(password) !== expected) throw new Error("Admin Password সঠিক নয়।");
}
function findCompletedStudent_(registrationId) {
  const id = clean_(registrationId, 60).toUpperCase();
  if (!/^BCSR-[0-9]{8}-[A-Z0-9]{6}$/.test(id)) throw new Error("সঠিক Student Registration ID দিন।");
  const sh = SpreadsheetApp.openById(CONFIG.STUDENT_SPREADSHEET_ID).getSheetByName(CONFIG.STUDENT_SHEET_NAME);
  if (!sh) throw new Error("Student Database-এর Students tab পাওয়া যায়নি।");
  const last = sh.getLastRow();
  if (last < 2) throw new Error("কোনো শিক্ষার্থী পাওয়া যায়নি।");
  const ids = sh.getRange(2, 1, last - 1, 1).getDisplayValues();
  let rowNo = -1;
  for (let i = 0; i < ids.length; i++) if (clean_(ids[i][0], 60).toUpperCase() === id) { rowNo = i + 2; break; }
  if (rowNo < 0) throw new Error("এই Registration ID পাওয়া যায়নি।");
  const r = sh.getRange(rowNo, 1, 1, 12).getDisplayValues()[0];
  if (clean_(r[9], 30).toLowerCase() !== "completed") throw new Error("শিক্ষার্থীর Status Completed নয়। সনদ তৈরি করা যাবে না।");
  return { registrationId: clean_(r[0], 60), name: clean_(r[1], 100), guardian: clean_(r[2], 100),
    course: clean_(r[6], 100), duration: clean_(r[7], 50), status: "Completed" };
}
function generateCertificateID() {
  const y = Utilities.formatDate(new Date(), CONFIG.TIMEZONE, "yyyy");
  return "BC-" + y + "-" + Utilities.getUuid().replace(/-/g, "").substring(0, 10).toUpperCase();
}
function doPost(e) {
  try {
    const d = JSON.parse(e && e.postData && e.postData.contents ? e.postData.contents : "{}");
    checkAdminPassword_(d.adminPassword);
    const student = findCompletedStudent_(d.registrationId);

    if (clean_(d.action, 40) === "studentLookup") {
      return jsonOutput({ success: true, student: student });
    }

    // Never trust the student name/course supplied by the browser; use the verified database row.
    const grade = clean_(d.grade, 50), issueDate = clean_(d.issueDate, 30);
    if (!grade) throw new Error("ফলাফল/Grade লিখুন।");
    if (!issueDate) throw new Error("সনদের Issue Date লিখুন।");

    const sh = getCertificateSheet(), last = sh.getLastRow();
    if (last >= 2) {
      const old = sh.getRange(2, 1, last - 1, 10).getDisplayValues();
      if (old.some(r => clean_(r[3], 60).toUpperCase() === student.registrationId.toUpperCase() &&
        clean_(r[8], 30).toLowerCase() === "valid")) {
        throw new Error("এই শিক্ষার্থীর জন্য ইতিমধ্যে একটি Valid Certificate আছে।");
      }
    }
    const id = generateCertificateID(), now = new Date();
    const created = Utilities.formatDate(now, CONFIG.TIMEZONE, "dd/MM/yyyy");
    const extra = clean_(d.extraCourse, 100);
    const row = [id, student.name, student.guardian, student.registrationId,
      student.course + (extra ? " + " + extra : ""), student.duration, issueDate, grade, "Valid", created];
    const lock = LockService.getScriptLock();
    lock.waitLock(15000);
    try { sh.appendRow(row); } finally { lock.releaseLock(); }
    return jsonOutput({ success: true, certificateID: id, message: "Certificate saved successfully." });
  } catch (err) {
    return jsonOutput({ success: false, verified: false, message: "তথ্য যাচাই/সনদ সংরক্ষণ করা যায়নি: " + err.message });
  }
}
function doGet(e) {
  const p = e && e.parameter ? e.parameter : {};
  if (clean_(p.action, 30) !== "verify") return jsonOutput({ success: true, service: "Bismillah Computer Certificate Verification", version: "4.0" });
  const id = clean_(p.id || p.certificateID, 80).toUpperCase();
  if (!id) return jsonOutput({ success: false, verified: false, message: "Certificate ID দিন।" });
  try {
    const sh = getCertificateSheet(), last = sh.getLastRow();
    if (last < 2) return notFound();
    const rows = sh.getRange(2, 1, last - 1, 10).getDisplayValues();
    for (const r of rows) if (clean_(r[0], 80).toUpperCase() === id) {
      const status = clean_(r[8], 30);
      return jsonOutput({ success: true, verified: status.toLowerCase() === "valid",
        certificate: { certificateID:r[0], studentName:r[1], fatherName:r[2], roll:r[3],
          courseName:r[4], duration:r[5], issueDate:r[6], grade:r[7], status:status || "Revoked" } });
    }
    return notFound();
  } catch (err) {
    return jsonOutput({ success: false, verified: false, message: "যাচাই করতে সমস্যা হয়েছে: " + err.message });
  }
}
function notFound() { return jsonOutput({ success: false, verified: false, message: "সনদটি পাওয়া যায়নি।" }); }
