const CONFIG = {
  SCHOOL: "GOVT. HIGHER SECONDARY SCHOOL NASEER KILLI, MARDAN",
  PHONE: "03348435318",
  TIMEZONE: "Asia/Karachi",
  SESSION_SECONDS: 21600,
  SESSION_YEAR: "2026-27",
  SESSION_START: "2026-06-01",
  SESSION_END: "2027-05-31",
  SHEETS: {
    STUDENTS: "Students",
    ATTENDANCE: "Attendance",
    ABSENT: "Absent Students",
    SUMMARY: "Class Summary",
    LOGIN: "Login Settings",
    FINE_PAYMENTS: "Fine Payments",
    OFFLINE_LOG: "Offline Sync Log",
    SESSION_REPORT: "Session Attendance Report"
  }
};

// ---------------- WEB APP ----------------
function doGet() {
  return HtmlService.createHtmlOutputFromFile("Index")
    .setTitle("GHSS Naseer Killi | Attendance System")
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// ---------------- INITIAL SETUP ----------------
function setupAttendanceSystem() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error("اس Apps Script کو اپنی Google Sheet کے ساتھ کھولیں۔");

  createSheet_(ss, CONFIG.SHEETS.STUDENTS,
    ["Roll No", "Student Name", "Father Name", "Class", "Parent Mobile"]);
  createSheet_(ss, CONFIG.SHEETS.ATTENDANCE,
    ["Date", "Class", "Roll No", "Student Name", "Father Name", "Parent Mobile", "Status", "Marked By", "Timestamp", "Submitted By Gmail"]);
  createSheet_(ss, CONFIG.SHEETS.ABSENT,
    ["Date", "Class", "Roll No", "Student Name", "Father Name", "Parent Mobile", "Status", "Marked By", "Timestamp", "Submitted By Gmail"]);
  ensureGmailColumn_(ss.getSheetByName(CONFIG.SHEETS.ATTENDANCE));
  ensureGmailColumn_(ss.getSheetByName(CONFIG.SHEETS.ABSENT));
  createSheet_(ss, CONFIG.SHEETS.SUMMARY,
    ["Date", "Class", "Total", "Present", "Absent", "C/Leave"]);
  createSheet_(ss, CONFIG.SHEETS.FINE_PAYMENTS,
    ["Payment Date", "Month", "Class", "Roll No", "Student Name", "Amount Paid", "Received By", "Timestamp"]);
  createSheet_(ss, CONFIG.SHEETS.OFFLINE_LOG,
    ["Batch ID", "Synced At", "Class", "Attendance Date", "Result"]);
  createSheet_(ss, CONFIG.SHEETS.SESSION_REPORT,
    ["Session", "Class", "Roll No", "Student Name", "Father Name", "Present Days", "Absent Days", "C/Leave Days", "Marked School Days", "Attendance %", "Generated At"]);
  createSheet_(ss, "Struck Off Students", ["Class", "Roll No", "Student Name", "Father Name", "Parent Mobile", "Struck Off Date", "Reason", "Status", "Re-Added Date", "Updated By"]);
  const login = createSheet_(ss, CONFIG.SHEETS.LOGIN,
    ["Username", "Role", "Salt", "Password Hash"]);

  const users = login.getLastRow() > 1
    ? login.getRange(2, 1, login.getLastRow() - 1, 1).getDisplayValues().flat().map(x => String(x).toLowerCase())
    : [];
  if (!users.includes("teacher")) addLogin_("teacher", "TEACHER", "12345");
  if (!users.includes("principal")) addLogin_("principal", "PRINCIPAL", "12345");

  SpreadsheetApp.flush();
  return "Setup completed. تمام شیٹس تیار ہیں۔";
}

function ensureGmailColumn_(sh) {
  if (!sh) return;
  const lastCol = Math.max(1, sh.getLastColumn());
  const headers = sh.getRange(1, 1, 1, lastCol).getDisplayValues()[0];
  const existing = headers.findIndex(h => normalize_(h) === "submittedbygmail");
  if (existing >= 0) return;
  const targetCol = lastCol + 1;
  sh.getRange(1, targetCol).setValue("Submitted By Gmail")
    .setFontWeight("bold").setBackground("#17365D").setFontColor("#FFFFFF");
}

function createSheet_(ss, name, headers) {
  let sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  if (sh.getLastRow() === 0) sh.appendRow(headers);
  else {
    const first = sh.getRange(1, 1, 1, Math.max(headers.length, sh.getLastColumn())).getDisplayValues()[0];
    if (first.every(v => !v)) sh.getRange(1, 1, 1, headers.length).setValues([headers]);
  }
  sh.setFrozenRows(1);
  sh.getRange(1, 1, 1, headers.length).setFontWeight("bold").setBackground("#17365D").setFontColor("#FFFFFF");
  return sh;
}

// ---------------- LOGIN / PASSWORD ----------------
function addLogin_(username, role, password) {
  const sh = getSheet_(CONFIG.SHEETS.LOGIN);
  const salt = Utilities.getUuid();
  sh.appendRow([username, role, salt, hashPassword_(salt, password)]);
}

function hashPassword_(salt, password) {
  const bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + String(password), Utilities.Charset.UTF_8);
  return bytes.map(b => ("0" + ((b + 256) % 256).toString(16)).slice(-2)).join("");
}

function login(username, password) {
  setupIfLoginMissing_();
  username = String(username || "").trim().toLowerCase();
  password = String(password || "");
  if (!username || !password) throw new Error("Username اور Password درج کریں۔");

  const data = getSheet_(CONFIG.SHEETS.LOGIN).getDataRange().getDisplayValues();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]).trim().toLowerCase() !== username) continue;
    if (hashPassword_(data[i][2], password) !== data[i][3]) throw new Error("غلط Username یا Password۔");

    const token = Utilities.getUuid();
    const user = {username: data[i][0], role: String(data[i][1]).toUpperCase()};
    CacheService.getScriptCache().put("SESSION_" + token, JSON.stringify(user), CONFIG.SESSION_SECONDS);
    return {token, user};
  }
  throw new Error("غلط Username یا Password۔");
}

function setupIfLoginMissing_() {
  const cache = CacheService.getScriptCache();
  if (cache.get("LOGIN_SETUP_READY")) return;
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error("Google Sheet کے ساتھ Apps Script کھولیں۔");
  let sh = ss.getSheetByName(CONFIG.SHEETS.LOGIN);
  if (!sh) sh = createSheet_(ss, CONFIG.SHEETS.LOGIN, ["Username", "Role", "Salt", "Password Hash"]);
  if (sh.getLastRow() < 1) sh.appendRow(["Username", "Role", "Salt", "Password Hash"]);
  const users = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, 1).getDisplayValues().flat().map(x => String(x).toLowerCase()) : [];
  if (!users.includes("teacher")) addLogin_("teacher", "TEACHER", "12345");
  if (!users.includes("principal")) addLogin_("principal", "PRINCIPAL", "12345");
  cache.put("LOGIN_SETUP_READY", "1", 21600);
}

function getSession_(token) {
  if (!token) throw new Error("آپ کا سیشن ختم ہو گیا ہے۔ دوبارہ لاگ اِن کریں۔");
  const value = CacheService.getScriptCache().get("SESSION_" + token);
  if (!value) throw new Error("Session expired. دوبارہ لاگ اِن کریں۔");
  return JSON.parse(value);
}

function logout(token) {
  if (token) CacheService.getScriptCache().remove("SESSION_" + token);
  return true;
}

function changePassword(token, oldPassword, newPassword) {
  const user = getSession_(token);
  if (String(newPassword || "").length < 5) throw new Error("نیا Password کم از کم 5 حروف یا اعداد کا ہونا چاہیے۔");
  const sh = getSheet_(CONFIG.SHEETS.LOGIN);
  const data = sh.getDataRange().getDisplayValues();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]).toLowerCase() !== user.username.toLowerCase()) continue;
    if (hashPassword_(data[i][2], oldPassword) !== data[i][3]) throw new Error("پرانا Password درست نہیں ہے۔");
    const salt = Utilities.getUuid();
    sh.getRange(i + 1, 3, 1, 2).setValues([[salt, hashPassword_(salt, newPassword)]]);
    return "Password کامیابی سے تبدیل ہوگیا۔";
  }
  throw new Error("User نہیں ملا۔");
}

// ---------------- SHEET HELPERS ----------------
function getSheet_(name) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error("Active Google Spreadsheet نہیں ملی۔");
  let sh = ss.getSheetByName(name);
  if (!sh && name === CONFIG.SHEETS.LOGIN) sh = createSheet_(ss, name, ["Username", "Role", "Salt", "Password Hash"]);
  if (!sh) throw new Error('Sheet "' + name + '" نہیں ملی۔');
  return sh;
}

function normalize_(s) {
  return String(s || "").toLowerCase().replace(/[^a-z0-9]/g, "");
}

function getStudentColumns_(sh) {
  const lastCol = sh.getLastColumn();
  if (!lastCol) throw new Error("Students شیٹ میں کالم موجود نہیں۔");
  const headers = sh.getRange(1, 1, 1, lastCol).getDisplayValues()[0];
  const find = aliases => {
    for (let i = 0; i < headers.length; i++) if (aliases.includes(normalize_(headers[i]))) return i;
    return -1;
  };
  const cols = {
    roll: find(["rollno", "rollnumber", "classrollno", "srno", "serialno"]),
    name: find(["studentname", "name", "student"]),
    father: find(["fathername", "father"]),
    className: find(["class", "classname", "classsection", "classandsection"]),
    mobile: find(["parentmobile", "parentnumber", "mobileno", "mobile", "contact"])
  };
  const missing = [];
  if (cols.roll < 0) missing.push("Roll No");
  if (cols.name < 0) missing.push("Student Name");
  if (cols.father < 0) missing.push("Father Name");
  if (cols.className < 0) missing.push("Class");
  if (missing.length) throw new Error("Students شیٹ میں یہ کالم موجود نہیں: " + missing.join(", "));
  return cols;
}

function getStudentsData_() {
  const sh = getSheet_(CONFIG.SHEETS.STUDENTS);
  if (sh.getLastRow() < 2) return [];
  const cols = getStudentColumns_(sh);
  const values = sh.getRange(2, 1, sh.getLastRow() - 1, sh.getLastColumn()).getDisplayValues();
  return values.filter(r => r[cols.name] && r[cols.className]).map(r => ({
    roll: String(r[cols.roll]).trim(),
    name: String(r[cols.name]).trim(),
    father: String(r[cols.father] || "").trim(),
    className: String(r[cols.className]).trim(),
    mobile: cols.mobile >= 0 ? String(r[cols.mobile] || "").trim() : ""
  }));
}

function today_() {
  return Utilities.formatDate(new Date(), CONFIG.TIMEZONE, "yyyy-MM-dd");
}

// ---------------- STRUCK OFF / RE-ADD STUDENTS ----------------
function getStruckOffSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  return createSheet_(ss, "Struck Off Students", ["Class", "Roll No", "Student Name", "Father Name", "Parent Mobile", "Struck Off Date", "Reason", "Status", "Re-Added Date", "Updated By"]);
}

function getStruckOffMap_() {
  const sh = getStruckOffSheet_();
  const map = {};
  if (sh.getLastRow() > 1) {
    sh.getRange(2,1,sh.getLastRow()-1,10).getDisplayValues().forEach((r,i) => {
      const key = String(r[0]).trim().toUpperCase() + "|" + String(r[1]).trim();
      if (key !== "|") map[key] = {row:i+2, status:String(r[7] || "STRUCK OFF").toUpperCase(), data:r};
    });
  }
  return map;
}

function isStudentStruckOff_(className, roll, map) {
  const item = (map || getStruckOffMap_())[String(className).trim().toUpperCase()+"|"+String(roll).trim()];
  return !!item && item.status === "STRUCK OFF";
}

function getActiveStudentsData_() {
  const all = getStudentsData_();
  const struck = getStruckOffMap_();
  return all.filter(s => !isStudentStruckOff_(s.className,s.roll,struck));
}

// A school day means a date on which the teacher saved attendance for that class.
// C/Leave and Present both break the continuous Absent streak.
function updateAutomaticStruckOffs_(className) {
  className = String(className || "").trim();
  if (!className) return;
  const students = getStudentsData_().filter(s => s.className.toUpperCase() === className.toUpperCase());
  if (!students.length) return;
  const attendance = getSheet_(CONFIG.SHEETS.ATTENDANCE);
  const last = attendance.getLastRow();
  if (last < 2) return;

  // One read, then retain only the six latest saved school dates for this class.
  const rows = attendance.getRange(2,1,last-1,7).getValues();
  const classRows = [];
  const dateSet = Object.create(null);
  for (let i=0; i<rows.length; i++) {
    const r = rows[i];
    if (String(r[1] || "").trim().toUpperCase() !== className.toUpperCase()) continue;
    const day = fineDateKey_(r[0]);
    if (!day) continue;
    dateSet[day] = true;
    classRows.push({day, roll:String(r[2] || "").trim(), status:String(r[6] || "").trim()});
  }
  const dates = Object.keys(dateSet).sort().slice(-6);
  if (dates.length < 6) return;
  const latest = Object.create(null);
  classRows.forEach(x => {
    if (dates.indexOf(x.day) < 0 || !x.roll) return;
    if (!latest[x.roll]) latest[x.roll] = Object.create(null);
    latest[x.roll][x.day] = x.status;
  });

  const struckSheet = getStruckOffSheet_();
  const struckMap = getStruckOffMap_();
  const newRows = [];
  students.forEach(student => {
    const key = student.className.toUpperCase()+"|"+student.roll;
    if (struckMap[key]) return; // Respect manual re-add and existing struck-off record.
    const statusByDay = latest[student.roll] || {};
    const allAbsent = dates.every(day => statusByDay[day] === "Absent");
    if (allAbsent) newRows.push([student.className,student.roll,student.name,student.father,student.mobile,
      dates[5],"6 consecutive school days absent","STRUCK OFF","", "SYSTEM"]);
  });
  if (newRows.length) struckSheet.getRange(struckSheet.getLastRow()+1,1,newRows.length,10).setValues(newRows);
}

function getStruckOffStudents(token, className) {
  const user = getSession_(token);
  if (user.role !== "TEACHER") throw new Error("صرف Teacher یہ فہرست دیکھ سکتا ہے۔");
  className = String(className || "").trim();
  if (!className) throw new Error("Class منتخب کریں۔");
  const sh = getStruckOffSheet_();
  if (sh.getLastRow() < 2) return [];
  return sh.getRange(2,1,sh.getLastRow()-1,10).getDisplayValues()
    .filter(r => String(r[0]).trim().toUpperCase() === className.toUpperCase() && String(r[7]).toUpperCase() === "STRUCK OFF")
    .map(r => ({className:r[0],roll:r[1],name:r[2],father:r[3],mobile:r[4],struckDate:r[5],reason:r[6]}));
}

function getPrincipalStruckOffStudents(token) {
  const user = getSession_(token);
  if (user.role !== "PRINCIPAL") throw new Error("صرف Principal یہ فہرست دیکھ سکتا ہے۔");

  // Six-day checks run immediately after attendance is saved; this view only reads the saved register.

  const sh = getStruckOffSheet_();
  if (sh.getLastRow() < 2) return { total: 0, active: 0, reAdded: 0, students: [] };
  const students = sh.getRange(2, 1, sh.getLastRow() - 1, 10).getDisplayValues()
    .filter(r => String(r[0]).trim() && String(r[1]).trim())
    .map(r => ({
      className:r[0], roll:r[1], name:r[2], father:r[3], mobile:r[4],
      struckDate:r[5], reason:r[6], status:r[7], reAddedDate:r[8], updatedBy:r[9]
    }))
    .sort((a,b) => a.className.localeCompare(b.className) || a.name.localeCompare(b.name));
  return {
    total: students.length,
    active: students.filter(s => String(s.status).toUpperCase() === "STRUCK OFF").length,
    reAdded: students.filter(s => String(s.status).toUpperCase() === "RE-ADDED").length,
    students
  };
}

function reAddStudent(token, className, roll) {
  const user = getSession_(token);
  if (user.role !== "TEACHER") throw new Error("صرف Teacher طالب علم کو دوبارہ شامل کر سکتا ہے۔");
  className = String(className || "").trim(); roll = String(roll || "").trim();
  const map = getStruckOffMap_();
  const item = map[className.toUpperCase()+"|"+roll];
  if (!item || item.status !== "STRUCK OFF") throw new Error("یہ طالب علم Struck Off فہرست میں موجود نہیں۔");
  const sh = getStruckOffSheet_();
  sh.getRange(item.row,8,1,3).setValues([["RE-ADDED",today_(),user.username]]);
  CacheService.getScriptCache().remove("GHSS_CLASS_LIST_V1");
  return {message:"طالب علم دوبارہ Active کر دیا گیا ہے۔",className,roll};
}

// ---------------- TEACHER / CLASS ----------------
function getClasses(token) {
  const user = getSession_(token);
  if (!["TEACHER", "PRINCIPAL"].includes(user.role)) throw new Error("Access denied.");
  const cache = CacheService.getScriptCache();
  const cached = cache.get("GHSS_CLASS_LIST_V1");
  if (cached) return JSON.parse(cached);
  const classes = [...new Set(getStudentsData_().map(s => s.className))]
    .sort((a, b) => a.localeCompare(b, undefined, {numeric:true}));
  cache.put("GHSS_CLASS_LIST_V1", JSON.stringify(classes), 21600);
  return classes;
}

function getStudents(token, className, date) {
  const user = getSession_(token);
  if (!["TEACHER", "PRINCIPAL"].includes(user.role)) throw new Error("Access denied.");
  className = String(className || "").trim();
  if (!className) throw new Error("Class منتخب کریں۔");
  const struckMap = getStruckOffMap_();
  const classKey = className.toUpperCase();
  const students = getStudentsData_().filter(s =>
    s.className.toUpperCase() === classKey &&
    !(struckMap[s.className.toUpperCase() + "|" + s.roll] &&
      struckMap[s.className.toUpperCase() + "|" + s.roll].status === "STRUCK OFF")
  );
  const existing = getAttendanceForClass_(date || today_(), className);
  const byRoll = {};
  existing.forEach(r => byRoll[String(r.roll)] = r.status);
  const attendanceLocked = existing.length > 0;
  return students.map(s => ({
    ...s,
    status: byRoll[s.roll] || "Present",
    attendanceLocked
  }));
}

function getAttendanceForClass_(date, className) {
  const key = "GHSS_DAY_" + String(date).replace(/[^0-9]/g, "") + "_" + Utilities.base64EncodeWebSafe(String(className).toUpperCase()).slice(0,35);
  const cache = CacheService.getScriptCache();
  const cached = cache.get(key);
  if (cached) { try { return JSON.parse(cached); } catch (_) {} }
  const sh = getSheet_(CONFIG.SHEETS.ATTENDANCE);
  if (sh.getLastRow() < 2) return [];
  const values = sh.getRange(2, 1, sh.getLastRow() - 1, 7).getDisplayValues();
  const result = values.filter(r => String(r[0]).trim() === String(date).trim() &&
    String(r[1]).trim().toUpperCase() === String(className).trim().toUpperCase())
    .map(r => ({roll:String(r[2]||"").trim(), name:r[3], father:r[4], mobile:r[5], status:r[6]}));
  try { cache.put(key, JSON.stringify(result), 120); } catch (_) {}
  return result;
}

function saveAttendance(token, className, date, records) {
  const user = getSession_(token);
  if (user.role !== "TEACHER") throw new Error("صرف Teacher حاضری محفوظ کر سکتا ہے۔");
  className = String(className || "").trim();
  date = date || today_();
  if (!className || !Array.isArray(records) || !records.length) throw new Error("Class یا طلبہ کا ریکارڈ موجود نہیں۔");
  const allowed = ["Present", "Absent", "C/Leave"];
  records.forEach(r => { if (!allowed.includes(r.status)) throw new Error("غلط Attendance Status۔"); });

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const attendance = getSheet_(CONFIG.SHEETS.ATTENDANCE);
    const absent = getSheet_(CONFIG.SHEETS.ABSENT);
    const summary = getSheet_(CONFIG.SHEETS.SUMMARY);

    // HARD LOCK: once this class/date exists, never overwrite or submit it again.
    if (attendance.getLastRow() > 1) {
      const savedKeys = attendance.getRange(2, 1, attendance.getLastRow() - 1, 2).getDisplayValues();
      const alreadySaved = savedKeys.some(r =>
        String(r[0]).trim() === String(date).trim() &&
        String(r[1]).trim().toUpperCase() === className.toUpperCase()
      );
      if (alreadySaved) {
        throw new Error("اس کلاس کی حاضری آج پہلے ہی محفوظ ہو چکی ہے۔ اب اسے تبدیل یا دوبارہ جمع نہیں کیا جا سکتا۔");
      }
    }

    ensureGmailColumn_(attendance);
    ensureGmailColumn_(absent);
    const submittingGmail = Session.getActiveUser().getEmail() ||
      "Not available (Google privacy restriction)";

    const now = new Date(), rows = [], absentRows = [];
    let present = 0, absentCount = 0, leave = 0;
    records.forEach(r => {
      if (r.status === "Present") present++;
      if (r.status === "Absent") absentCount++;
      if (r.status === "C/Leave") leave++;
      const row = [date, className, r.roll, r.name, r.father || "", r.mobile || "", r.status, user.username, now, submittingGmail];
      rows.push(row);
      if (r.status === "Absent" || r.status === "C/Leave") absentRows.push(row);
    });
    if (rows.length) attendance.getRange(attendance.getLastRow()+1, 1, rows.length, 10).setValues(rows);
    if (absentRows.length) absent.getRange(absent.getLastRow()+1, 1, absentRows.length, 10).setValues(absentRows);
    summary.appendRow([date, className, records.length, present, absentCount, leave]);
    const registerMonthKey = "GHSS_REG_" + String(date).slice(0,7).replace("-","") + "_" + Utilities.base64EncodeWebSafe(className).slice(0,35);
    const scriptCache = CacheService.getScriptCache();
    scriptCache.remove(registerMonthKey);
    scriptCache.remove("GHSS_DAY_" + String(date).replace(/[^0-9]/g, "") + "_" + Utilities.base64EncodeWebSafe(String(className).toUpperCase()).slice(0,35));
    scriptCache.remove("GHSS_PRINCIPAL_DASH_" + String(date).replace(/[^0-9]/g, ""));
    // Evaluate the just-saved day immediately; students reaching six consecutive
    // saved school days as Absent are marked STRUCK OFF for the next attendance load.
    updateAutomaticStruckOffs_(className);
    return {
      message:"حاضری کامیابی سے محفوظ ہوگئی۔",
      total:records.length, present, absent:absentCount, leave,
      submittingGmail, locked:true
    };
  } finally {
    lock.releaseLock();
  }
}

function deleteClassDateRows_(sh, date, className) {
  if (sh.getLastRow() < 2) return;
  const data = sh.getRange(2, 1, sh.getLastRow()-1, 2).getDisplayValues();
  for (let i = data.length-1; i >= 0; i--) {
    if (String(data[i][0]) === String(date) && String(data[i][1]).toUpperCase() === String(className).toUpperCase()) sh.deleteRow(i+2);
  }
}

// ---------------- EDIT STUDENT PROFILE ----------------
function updateStudentDetails(token, className, roll, name, father, mobile) {
  const user = getSession_(token);
  if (user.role !== "TEACHER") throw new Error("صرف Teacher طلبہ کی معلومات تبدیل کر سکتا ہے۔");
  className = String(className || "").trim();
  roll = String(roll || "").trim();
  name = String(name || "").trim();
  father = String(father || "").trim();
  mobile = String(mobile || "").trim();
  if (!className || !roll || !name) throw new Error("Class، Roll No اور Student Name لازمی ہیں۔");

  const sh = getSheet_(CONFIG.SHEETS.STUDENTS);
  let cols = getStudentColumns_(sh);
  if (cols.mobile < 0) {
    const newCol = sh.getLastColumn() + 1;
    sh.getRange(1, newCol).setValue("Parent Mobile");
    cols.mobile = newCol - 1;
  }
  if (sh.getLastRow() < 2) throw new Error("Students شیٹ میں کوئی طالب علم موجود نہیں۔");
  const data = sh.getRange(2, 1, sh.getLastRow() - 1, sh.getLastColumn()).getDisplayValues();
  let found = -1;
  for (let i = 0; i < data.length; i++) {
    if (String(data[i][cols.roll]).trim() === roll &&
        String(data[i][cols.className]).trim().toUpperCase() === className.toUpperCase()) {
      found = i + 2; break;
    }
  }
  if (found < 0) throw new Error("اس کلاس میں یہ Roll No نہیں ملا۔");
  sh.getRange(found, cols.name+1).setValue(name);
  sh.getRange(found, cols.father+1).setValue(father);
  sh.getRange(found, cols.mobile+1).setValue(mobile);
  CacheService.getScriptCache().remove("GHSS_CLASS_LIST_V1");
  return {message:"طالب علم کی معلومات کامیابی سے اپ ڈیٹ ہوگئیں۔", name, father, mobile};
}

// ---------------- MONTHLY FINE REPORT ----------------
// Fine is calculated from saved attendance records. Re-saving a date replaces that date's
// attendance rows, so the report never double-counts an absence.
function getFineRate_(className) {
  const match = String(className || "").match(/\d+/);
  if (!match) return 0;
  const grade = Number(match[0]);
  if (grade >= 1 && grade <= 8) return 5;
  if (grade === 9 || grade === 10) return 10;
  return 0;
}

function getFinePaymentsSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(CONFIG.SHEETS.FINE_PAYMENTS);
  if (!sh) sh = createSheet_(ss, CONFIG.SHEETS.FINE_PAYMENTS,
    ["Payment Date", "Month", "Class", "Roll No", "Student Name", "Amount Paid", "Received By", "Timestamp"]);
  return sh;
}

function fineDateKey_(value) {
  if (value instanceof Date && !isNaN(value.getTime())) {
    return Utilities.formatDate(value, CONFIG.TIMEZONE, "yyyy-MM-dd");
  }
  const v = String(value || "").trim();
  if (/^\d{4}-\d{2}-\d{2}$/.test(v)) return v;
  const m = v.match(/^(\d{1,2})[\/.-](\d{1,2})[\/.-](\d{4})$/);
  if (m) return m[3] + "-" + String(m[2]).padStart(2,"0") + "-" + String(m[1]).padStart(2,"0");
  return v;
}

function getMonthlyFineReport(token, className, month) {
  const user = getSession_(token);
  if (user.role !== "TEACHER" && user.role !== "PRINCIPAL") throw new Error("Access denied.");
  className = String(className || "").trim();
  month = String(month || Utilities.formatDate(new Date(), CONFIG.TIMEZONE, "yyyy-MM")).trim();
  if (!/^\d{4}-\d{2}$/.test(month)) throw new Error("ماہ درست منتخب کریں۔");
  if (!className) throw new Error("Class منتخب کریں۔");

  const rate = getFineRate_(className);
  const sh = getSheet_(CONFIG.SHEETS.ATTENDANCE);
  const rows = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow()-1, 9).getValues() : [];
  const byStudent = {};
  let monthPresent = 0, monthMarked = 0;
  rows.forEach(r => {
    const dateKey = fineDateKey_(r[0]);
    if (!dateKey.startsWith(month + "-") ||
        String(r[1]).trim().toUpperCase() !== className.toUpperCase()) return;

    const status = String(r[6] || "").trim().toLowerCase();
    const rollNo = String(r[2] || "").trim();
    if (!rollNo) return;

    // Monthly class attendance percentage: Present / all marked attendance entries.
    if (status === "present" || status === "absent" || status === "c/leave") {
      monthMarked++;
      if (status === "present") monthPresent++;
    }

    if (status !== "absent") return;
    if (!byStudent[rollNo]) byStudent[rollNo] = {absentDays:0, dates:[]};
    if (!byStudent[rollNo].dates.includes(dateKey)) {
      byStudent[rollNo].absentDays++;
      byStudent[rollNo].dates.push(dateKey);
    }
  });
  const attendancePercent = monthMarked ? Math.round((monthPresent / monthMarked) * 1000) / 10 : 0;

  const paymentSheet = getFinePaymentsSheet_();
  const paymentRows = paymentSheet.getLastRow() > 1
    ? paymentSheet.getRange(2,1,paymentSheet.getLastRow()-1,8).getDisplayValues() : [];
  const paidByStudent = {};
  paymentRows.forEach(r => {
    if (String(r[1]).trim() !== month || String(r[2]).trim().toUpperCase() !== className.toUpperCase()) return;
    const roll = String(r[3] || "").trim();
    if (roll) paidByStudent[roll] = (paidByStudent[roll] || 0) + (Number(r[5]) || 0);
  });

  const classStudents = getStudentsData_()
    .filter(s => s.className.toUpperCase() === className.toUpperCase())
    .sort((a,b) => a.roll.localeCompare(b.roll, undefined, {numeric:true}));
  const allStudents = classStudents.map(s => {
    const count = byStudent[s.roll] || {absentDays:0, dates:[]};
    const fine = count.absentDays * rate;
    const finePaid = paidByStudent[s.roll] || 0;
    return {roll:s.roll,name:s.name,father:s.father,mobile:s.mobile,absentDays:count.absentDays,
      rate, fine, finePaid, remainingFine:Math.max(0,fine-finePaid), dates:count.dates};
  });

  // Fine report must contain ONLY students who were marked Absent in this month.
  const students = allStudents.filter(s => s.absentDays > 0 && s.fine > 0);
  const totalAbsentDays = students.reduce((n,s) => n+s.absentDays, 0);
  const totalFine = students.reduce((n,s) => n+s.fine, 0);
  const totalPaid = students.reduce((n,s) => n+s.finePaid, 0);
  return {school:CONFIG.SCHOOL,className,month,rate,totalStudents:classStudents.length,
    studentsWithFine:students.length,totalAbsentDays,totalFine,totalPaid,
    totalRemaining:Math.max(0,totalFine-totalPaid),attendancePercent,students};
}

function saveFinePayment(token, className, month, roll, amount) {
  const user = getSession_(token);
  if (!['TEACHER','PRINCIPAL'].includes(user.role)) throw new Error('Access denied.');
  className = String(className || '').trim();
  month = String(month || '').trim();
  roll = String(roll || '').trim();
  amount = Number(amount);
  if (!className || !/^\d{4}-\d{2}$/.test(month) || !roll) throw new Error('Class، Month اور Roll No درست درج کریں۔');
  if (!Number.isFinite(amount) || amount <= 0) throw new Error('جمع شدہ رقم صفر سے زیادہ درج کریں۔');

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const report = getMonthlyFineReport(token, className, month);
    const student = report.students.find(s => s.roll === roll);
    if (!student) throw new Error('طالب علم نہیں ملا۔');
    if (student.remainingFine <= 0) throw new Error('اس طالب علم کا کوئی بقایا جرمانہ نہیں ہے۔');
    if (amount > student.remainingFine) throw new Error('جمع رقم بقایا جرمانے سے زیادہ نہیں ہو سکتی۔ بقایا: Rs. ' + student.remainingFine);
    const sh = getFinePaymentsSheet_();
    sh.appendRow([today_(),month,className,roll,student.name,amount,user.username,new Date()]);
    SpreadsheetApp.flush();
    return {message:'Fine payment کامیابی سے محفوظ ہوگئی۔', amount, remaining:student.remainingFine-amount};
  } finally {
    lock.releaseLock();
  }
}


// ---------------- PRINCIPAL MONTHLY CLASS-WISE OUTSTANDING FINE SUMMARY ----------------
// Calculates unpaid fine for each active class and month in the current session.
function getPrincipalMonthlyFineDueSummary(token) {
  const user = getSession_(token);
  if (user.role !== "PRINCIPAL") throw new Error("صرف Principal یہ Summary دیکھ سکتا ہے۔");

  const start = CONFIG.SESSION_START.split("-").map(Number);
  const end = CONFIG.SESSION_END.split("-").map(Number);
  const months = [];
  let y = start[0], m = start[1];
  while (y < end[0] || (y === end[0] && m <= end[1])) {
    months.push(Utilities.formatString("%04d-%02d", y, m));
    m++; if (m > 12) { m = 1; y++; }
  }

  const students = getActiveStudentsData_();
  const studentByKey = Object.create(null);
  const classNames = Object.create(null);
  students.forEach(st => {
    const cls = String(st.className || "").trim();
    const roll = String(st.roll || "").trim();
    if (!cls || !roll) return;
    classNames[cls] = true;
    studentByKey[cls.toUpperCase() + "|" + roll] = cls;
  });

  const absentByMonth = Object.create(null);
  const attendance = getSheet_(CONFIG.SHEETS.ATTENDANCE);
  if (attendance.getLastRow() > 1) {
    attendance.getRange(2, 1, attendance.getLastRow()-1, 9).getValues().forEach(r => {
      const dateKey = fineDateKey_(r[0]);
      const month = dateKey.slice(0, 7);
      if (months.indexOf(month) < 0 || String(r[6] || "").trim().toLowerCase() !== "absent") return;
      const clsRaw = String(r[1] || "").trim();
      const roll = String(r[2] || "").trim();
      const activeClass = studentByKey[clsRaw.toUpperCase() + "|" + roll];
      if (!activeClass) return;
      const key = month + "|" + activeClass.toUpperCase() + "|" + roll;
      if (!absentByMonth[key]) absentByMonth[key] = Object.create(null);
      absentByMonth[key][dateKey] = true;
    });
  }

  const paidByMonth = Object.create(null);
  const paymentSheet = getFinePaymentsSheet_();
  if (paymentSheet.getLastRow() > 1) {
    paymentSheet.getRange(2, 1, paymentSheet.getLastRow()-1, 8).getDisplayValues().forEach(r => {
      const month = String(r[1] || "").trim();
      const cls = String(r[2] || "").trim();
      const roll = String(r[3] || "").trim();
      if (months.indexOf(month) < 0 || !studentByKey[cls.toUpperCase() + "|" + roll]) return;
      const key = month + "|" + cls.toUpperCase() + "|" + roll;
      paidByMonth[key] = (paidByMonth[key] || 0) + (Number(String(r[5] || "0").replace(/[^0-9.-]/g, "")) || 0);
    });
  }

  const rows = [];
  let grandTotal = 0;
  months.forEach(month => {
    const classTotals = Object.create(null);
    students.forEach(st => {
      const cls = String(st.className || "").trim();
      const roll = String(st.roll || "").trim();
      const key = month + "|" + cls.toUpperCase() + "|" + roll;
      const absentDays = absentByMonth[key] ? Object.keys(absentByMonth[key]).length : 0;
      if (!absentDays) return;
      const assessed = absentDays * getFineRate_(cls);
      const paid = paidByMonth[key] || 0;
      const due = Math.max(0, assessed - paid);
      if (due > 0) classTotals[cls] = (classTotals[cls] || 0) + due;
    });
    const details = [];
    let monthTotal = 0;
    Object.keys(classTotals).sort((a,b) => a.localeCompare(b, undefined, {numeric:true})).forEach(cls => {
      const amount = Math.round(classTotals[cls] * 100) / 100;
      if (amount <= 0) return;
      details.push({className:cls, amountDue:amount});
      monthTotal += amount;
    });
    if (details.length) {
      rows.push({month, details, monthTotal:Math.round(monthTotal * 100) / 100});
      grandTotal += monthTotal;
    }
  });

  return {school:CONFIG.SCHOOL, session:CONFIG.SESSION_YEAR, months, rows,
    grandTotal:Math.round(grandTotal * 100) / 100};
}


// ---------------- SESSION-WISE ATTENDANCE REPORT ----------------
// Session 2026-27: 01-Jun-2026 to 31-May-2027.
// Percentage = Present Days / Class Marked School Days * 100.
// C/Leave is counted separately and is not counted as Present.
function getSessionAttendanceReport(token, className) {
  const user = getSession_(token);
  if (!["TEACHER", "PRINCIPAL"].includes(user.role)) throw new Error("Access denied.");

  className = String(className || "").trim();
  if (user.role === "TEACHER" && !className) throw new Error("Teacher اپنی کلاس منتخب کریں۔");

  const start = CONFIG.SESSION_START;
  const end = CONFIG.SESSION_END;
  const attendance = getSheet_(CONFIG.SHEETS.ATTENDANCE);
  const raw = attendance.getLastRow() > 1
    ? attendance.getRange(2, 1, attendance.getLastRow() - 1, 9).getValues()
    : [];

  const sessionRows = raw.filter(r => {
    const day = fineDateKey_(r[0]);
    return day >= start && day <= end;
  });

  // Count distinct school days on which attendance was saved for each class.
  const classDays = {};
  const studentCounts = {};
  sessionRows.forEach(r => {
    const day = fineDateKey_(r[0]);
    const cls = String(r[1] || "").trim();
    const roll = String(r[2] || "").trim();
    const status = String(r[6] || "").trim();
    if (!cls || !roll || !day) return;

    if (!classDays[cls]) classDays[cls] = {};
    classDays[cls][day] = true;

    const key = cls.toUpperCase() + "|" + roll;
    if (!studentCounts[key]) {
      studentCounts[key] = {present:0, absent:0, leave:0, seen:{}};
    }
    // Protect against accidental duplicate rows for the same student/date.
    if (studentCounts[key].seen[day]) return;
    studentCounts[key].seen[day] = true;
    if (status === "Present") studentCounts[key].present++;
    else if (status === "Absent") studentCounts[key].absent++;
    else if (status === "C/Leave") studentCounts[key].leave++;
  });

  const allStudents = getStudentsData_()
    .sort((a,b) => a.className.localeCompare(b.className, undefined, {numeric:true}) ||
      a.roll.localeCompare(b.roll, undefined, {numeric:true}));

  const fullReport = allStudents.map(s => {
    const key = s.className.toUpperCase() + "|" + s.roll;
    const count = studentCounts[key] || {present:0, absent:0, leave:0};
    const markedDays = Object.keys(classDays[s.className] || {}).length;
    const percent = markedDays ? Math.round((count.present / markedDays) * 10000) / 100 : 0;
    return {
      session:CONFIG.SESSION_YEAR, className:s.className, roll:s.roll, name:s.name, father:s.father,
      present:count.present, absent:count.absent, leave:count.leave,
      markedDays, attendancePercent:percent
    };
  });

  const report = fullReport.filter(s =>
    !className || s.className.toUpperCase() === className.toUpperCase()
  );

  // Keep one current full-school session report in Google Sheets (no duplicate append rows).
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let reportSheet = ss.getSheetByName(CONFIG.SHEETS.SESSION_REPORT);
  if (!reportSheet) reportSheet = createSheet_(ss, CONFIG.SHEETS.SESSION_REPORT,
    ["Session", "Class", "Roll No", "Student Name", "Father Name", "Present Days", "Absent Days", "C/Leave Days", "Marked School Days", "Attendance %", "Generated At"]);
  const headers = ["Session", "Class", "Roll No", "Student Name", "Father Name", "Present Days", "Absent Days", "C/Leave Days", "Marked School Days", "Attendance %", "Generated At"];
  reportSheet.getRange(1,1,1,headers.length).setValues([headers]);
  reportSheet.getRange(1,1,1,headers.length).setFontWeight("bold").setBackground("#17365D").setFontColor("#FFFFFF");
  if (reportSheet.getLastRow() > 1) reportSheet.getRange(2,1,reportSheet.getLastRow()-1,headers.length).clearContent();
  const generatedAt = new Date();
  if (fullReport.length) {
    const values = fullReport.map(s => [s.session,s.className,s.roll,s.name,s.father,s.present,s.absent,s.leave,s.markedDays,s.attendancePercent + "%",generatedAt]);
    reportSheet.getRange(2,1,values.length,headers.length).setValues(values);
  }
  reportSheet.setFrozenRows(1);
  reportSheet.autoResizeColumns(1, headers.length);

  const markedDaysForClass = className
    ? Object.keys(classDays[className] || {}).length
    : 0;
  const classPresentTotal = report.reduce((sum, student) => sum + Number(student.present || 0), 0);
  const classAttendancePercent = className && markedDaysForClass && report.length
    ? Math.round((classPresentTotal / (markedDaysForClass * report.length)) * 1000) / 10
    : 0;

  return {
    school:CONFIG.SCHOOL, session:CONFIG.SESSION_YEAR, startDate:start, endDate:end,
    className:className || "All Classes", totalStudents:report.length,
    classAttendancePercent, markedSchoolDays:markedDaysForClass, students:report
  };
}


// ---------------- MONTHLY CLASS ATTENDANCE REGISTER ----------------
function getMonthlyAttendanceRegister(token, className, month) {
  const user = getSession_(token);
  if (!["TEACHER","PRINCIPAL"].includes(user.role)) throw new Error("Access denied.");
  className = String(className || "").trim();
  month = String(month || Utilities.formatDate(new Date(), CONFIG.TIMEZONE, "yyyy-MM")).trim();
  if (!className) throw new Error("Class منتخب کریں۔");
  if (!/^\d{4}-\d{2}$/.test(month)) throw new Error("ماہ اور سال درست منتخب کریں۔");
  const parts = month.split("-").map(Number), year = parts[0], monthNo = parts[1];
  if (monthNo < 1 || monthNo > 12) throw new Error("ماہ درست منتخب کریں۔");

  const cache = CacheService.getScriptCache();
  const cacheKey = "GHSS_REG_" + month.replace("-", "") + "_" + Utilities.base64EncodeWebSafe(className).slice(0,35);
  const cached = cache.get(cacheKey);
  if (cached) { try { return JSON.parse(cached); } catch (_) {} }

  const daysInMonth = new Date(year, monthNo, 0).getDate();
  const dates = Array.from({length:daysInMonth}, (_,i) => year + "-" + String(monthNo).padStart(2,"0") + "-" + String(i+1).padStart(2,"0"));
  const attendance = getSheet_(CONFIG.SHEETS.ATTENDANCE);
  const last = attendance.getLastRow();
  const raw = last > 1 ? attendance.getRange(2,1,last-1,9).getValues() : [];
  const clsKey = className.toUpperCase();
  const monthMarkedDates = Object.create(null), monthStatus = Object.create(null);
  const sessionDates = Object.create(null), sessionCounts = Object.create(null);
  raw.forEach(r => {
    const cls = String(r[1] || "").trim();
    if (cls.toUpperCase() !== clsKey) return;
    const day = fineDateKey_(r[0]), roll = String(r[2] || "").trim();
    const status = String(r[6] || "").trim();
    if (!day || !roll || !["Present","Absent","C/Leave"].includes(status)) return;
    const key = clsKey + "|" + roll;
    if (day >= CONFIG.SESSION_START && day <= CONFIG.SESSION_END) {
      sessionDates[day] = true;
      if (!sessionCounts[key]) sessionCounts[key] = {present:0,seen:Object.create(null)};
      if (!sessionCounts[key].seen[day]) {
        sessionCounts[key].seen[day] = true;
        if (status === "Present") sessionCounts[key].present++;
      }
    }
    if (day.startsWith(month + "-")) {
      monthMarkedDates[day] = true;
      if (!monthStatus[key]) monthStatus[key] = Object.create(null);
      monthStatus[key][day] = status;
    }
  });
  const markedDays = Object.keys(monthMarkedDates).length;
  const sessionMarkedDays = Object.keys(sessionDates).length;
  const students = getActiveStudentsData_()
    .filter(s => s.className.toUpperCase() === clsKey)
    .sort((a,b) => a.roll.localeCompare(b.roll,undefined,{numeric:true}))
    .map(s => {
      const key = clsKey + "|" + s.roll;
      const map = monthStatus[key] || {};
      let present=0, absent=0, leave=0;
      const daily = dates.map(day => {
        const status = map[day] || "";
        if (status === "Present") present++;
        else if (status === "Absent") absent++;
        else if (status === "C/Leave") leave++;
        return status === "Present" ? "P" : status === "Absent" ? "A" : status === "C/Leave" ? "L" : "";
      });
      const session = sessionCounts[key] || {present:0};
      const sessionPercent = sessionMarkedDays ? Math.round(session.present / sessionMarkedDays * 1000) / 10 : 0;
      return {roll:s.roll,name:s.name,father:s.father,daily,present,absent,leave,markedDays,
        attendancePercent:markedDays ? Math.round(present / markedDays * 1000) / 10 : 0,
        sessionPercent,sessionMarkedDays};
    });
  const result = {school:CONFIG.SCHOOL,className,month,year,monthNo,daysInMonth,dates,markedDays,students};
  try { cache.put(cacheKey, JSON.stringify(result), 300); } catch (_) {}
  return result;
}

function getLowAttendanceStudents(token, month) {
  const user = getSession_(token);
  if (user.role !== "PRINCIPAL") throw new Error("صرف Principal یہ فہرست دیکھ سکتا ہے۔");
  month = String(month || Utilities.formatDate(new Date(), CONFIG.TIMEZONE, "yyyy-MM")).trim();
  if (!/^\d{4}-\d{2}$/.test(month)) throw new Error("ماہ اور سال درست منتخب کریں۔");
  const monthlyByClass = {}, monthlyByStudent = {};
  const attendance = getSheet_(CONFIG.SHEETS.ATTENDANCE);
  const raw = attendance.getLastRow() > 1 ? attendance.getRange(2,1,attendance.getLastRow()-1,9).getValues() : [];
  raw.forEach(r => {
    const day = fineDateKey_(r[0]), cls = String(r[1] || "").trim();
    const roll = String(r[2] || "").trim(), status = String(r[6] || "").trim();
    if (!day.startsWith(month+"-") || !cls || !roll || !["Present","Absent","C/Leave"].includes(status)) return;
    if (!monthlyByClass[cls]) monthlyByClass[cls] = {};
    monthlyByClass[cls][day] = true;
    const key = cls.toUpperCase()+"|"+roll;
    if (!monthlyByStudent[key]) monthlyByStudent[key] = {present:0,seen:{}};
    if (monthlyByStudent[key].seen[day]) return;
    monthlyByStudent[key].seen[day] = true;
    if (status === "Present") monthlyByStudent[key].present++;
  });
  const session = getSessionAttendanceReport(token, ""), sessionMap = {};
  (session.students || []).forEach(s => {
    sessionMap[s.className.toUpperCase()+"|"+s.roll] = {
      percent:Number(s.attendancePercent || 0), markedDays:Number(s.markedDays || 0)
    };
  });
  const students = getActiveStudentsData_().map(s => {
    const key = s.className.toUpperCase()+"|"+s.roll;
    const count = monthlyByStudent[key] || {present:0};
    const markedDays = Object.keys(monthlyByClass[s.className] || {}).length;
    const monthlyPercent = markedDays ? Math.round(count.present / markedDays * 1000) / 10 : 0;
    const sessionInfo = sessionMap[key] || {percent:0,markedDays:0};
    const sessionPercent = sessionInfo.percent;
    return {className:s.className,roll:s.roll,name:s.name,father:s.father,
      monthlyPercent,sessionPercent,monthlyMarkedDays:markedDays,sessionMarkedDays:sessionInfo.markedDays,
      lowMonthly:markedDays > 0 && monthlyPercent < 90,
      lowSession:sessionInfo.markedDays > 0 && sessionPercent < 85};
  }).filter(s => s.lowMonthly || s.lowSession)
    .sort((a,b) => a.className.localeCompare(b.className,undefined,{numeric:true}) ||
      a.roll.localeCompare(b.roll,undefined,{numeric:true}));
  return {month,session:CONFIG.SESSION_YEAR,students,total:students.length};
}


// ---------------- PRINCIPAL DASHBOARD ----------------
function getPrincipalDashboard(token, date) {
  const user = getSession_(token);
  if (user.role !== "PRINCIPAL") throw new Error("صرف Principal یہ Dashboard دیکھ سکتا ہے۔");
  date = date || today_();
  const dashboardCache = CacheService.getScriptCache();
  const dashboardKey = "GHSS_PRINCIPAL_DASH_" + String(date).replace(/[^0-9]/g, "");
  const dashboardCached = dashboardCache.get(dashboardKey);
  if (dashboardCached) { try { return JSON.parse(dashboardCached); } catch (_) {} }

  const attendance = getSheet_(CONFIG.SHEETS.ATTENDANCE);
  const lastRow = attendance.getLastRow();
  const data = lastRow > 1 ? attendance.getRange(2,1,lastRow-1,9).getDisplayValues() : [];
  const rows = [];
  const attendanceByClass = Object.create(null);
  let present = 0, absent = 0, leave = 0;
  data.forEach(r => {
    if (String(r[0]).trim() !== String(date)) return;
    const item = {date:r[0],className:r[1],roll:r[2],name:r[3],father:r[4],mobile:r[5],status:r[6],markedBy:r[7]};
    rows.push(item);
    const key = String(item.className || "");
    if (!attendanceByClass[key]) attendanceByClass[key] = {marked:0,present:0,absent:0,leave:0};
    const a = attendanceByClass[key];
    a.marked++;
    if (item.status === "Present") { present++; a.present++; }
    else if (item.status === "Absent") { absent++; a.absent++; }
    else if (item.status === "C/Leave") { leave++; a.leave++; }
  });

  const students = getActiveStudentsData_();
  const totalsByClass = Object.create(null);
  students.forEach(s => {
    const key = String(s.className || "");
    totalsByClass[key] = (totalsByClass[key] || 0) + 1;
  });
  const classes = Object.keys(totalsByClass).sort((a,b)=>a.localeCompare(b,undefined,{numeric:true}));
  const classSummary = classes.map(c => {
    const a = attendanceByClass[c] || {marked:0,present:0,absent:0,leave:0};
    return {className:c,total:totalsByClass[c],marked:a.marked,present:a.present,absent:a.absent,leave:a.leave};
  });

  const result = {date,school:CONFIG.SCHOOL,totalStudents:students.length,totalMarked:rows.length,
    present,absent,leave,classSummary,
    absentStudents:rows.filter(r=>r.status==="Absent"||r.status==="C/Leave"),allRecords:rows};
  try { dashboardCache.put(dashboardKey, JSON.stringify(result), 45); } catch (_) {}
  return result;
}
function getPrincipalClassRecords(token, date, className) {
  const user = getSession_(token);
  if (user.role !== "PRINCIPAL") throw new Error("Access denied.");
  const dashboard = getPrincipalDashboard(token, date);
  return dashboard.allRecords.filter(r => !className || r.className === className);
}


// ---------------- OFFLINE ATTENDANCE SYNC ----------------
// Each locally queued batch has a unique ID. If the browser retries after a timeout,
// this endpoint will not write the same batch twice.
function syncOfflineAttendance(token, batch) {
  const user = getSession_(token);
  if (user.role !== "TEACHER") throw new Error("صرف Teacher حاضری Sync کر سکتا ہے۔");
  if (!batch || !batch.id || !batch.className || !Array.isArray(batch.records) || !batch.records.length) {
    throw new Error("Offline attendance batch نامکمل ہے۔");
  }
  const log = getSheet_(CONFIG.SHEETS.OFFLINE_LOG);
  const last = log.getLastRow();
  if (last > 1) {
    const ids = log.getRange(2, 1, last - 1, 1).getDisplayValues().flat();
    const index = ids.indexOf(String(batch.id));
    if (index >= 0) {
      const saved = log.getRange(index + 2, 5).getDisplayValue();
      try { return JSON.parse(saved); } catch (_) { return {message:"یہ Offline batch پہلے Sync ہو چکا ہے۔", batchId:batch.id}; }
    }
  }
  // saveAttendance replaces the class/date snapshot, so a retry after a network timeout
  // cannot create duplicate attendance rows.
  const result = saveAttendance(token, batch.className, batch.date, batch.records);
  result.message = "Offline حاضری Google Sheet میں Sync ہوگئی۔";
  result.batchId = batch.id;
  log.appendRow([String(batch.id), new Date(), batch.className, batch.date, JSON.stringify(result)]);
  return result;
}

// ---------------- GITHUB PWA API BRIDGE ----------------
// The GitHub Pages PWA sends form POST requests to this web app.
// The hidden iframe response uses postMessage so the PWA can receive results
// without relying on google.script.run or cross-origin fetch/CORS.
function doPost(e) {
  let request = {};
  try {
    const raw = e && e.parameter && e.parameter.payload;
    if (!raw) throw new Error("API request payload missing.");
    request = JSON.parse(raw);
    const method = String(request.method || "");
    const args = Array.isArray(request.args) ? request.args : [];
    const allowed = {
      login: login, logout: logout, changePassword: changePassword,
      getClasses: getClasses, getStudents: getStudents, getStruckOffStudents: getStruckOffStudents, getPrincipalStruckOffStudents: getPrincipalStruckOffStudents, reAddStudent: reAddStudent,
      saveAttendance: saveAttendance, syncOfflineAttendance: syncOfflineAttendance,
      updateStudentDetails: updateStudentDetails,
      getMonthlyFineReport: getMonthlyFineReport, saveFinePayment: saveFinePayment,
      getPrincipalDashboard: getPrincipalDashboard,
      getPrincipalMonthlyFineDueSummary: getPrincipalMonthlyFineDueSummary,
      getPrincipalClassRecords: getPrincipalClassRecords,
      getSessionAttendanceReport: getSessionAttendanceReport,
      getMonthlyAttendanceRegister: getMonthlyAttendanceRegister,
      getLowAttendanceStudents: getLowAttendanceStudents
    };
    if (!Object.prototype.hasOwnProperty.call(allowed, method)) throw new Error("API method not allowed.");
    const result = allowed[method].apply(null, args);
    return pwaApiResponse_({id: request.id, ok: true, result: result});
  } catch (err) {
    return pwaApiResponse_({id: request.id || "", ok: false, error: err && err.message ? err.message : String(err)});
  }
}

function pwaApiResponse_(data) {
  const safe = JSON.stringify(data)
    .replace(/</g, "\\u003c")
    .replace(/>/g, "\\u003e")
    .replace(/&/g, "\\u0026");

  const html =
    '<!doctype html>' +
    '<html>' +
    '<head>' +
    '<meta charset="utf-8">' +
    '<meta name="viewport" content="width=device-width, initial-scale=1">' +
    '</head>' +
    '<body>' +
    '<script>' +
    '(function () {' +
    '  var response = ' + safe + ';' +

    // Send response to the main GitHub Pages window.
    '  try {' +
    '    window.top.postMessage(response, "*");' +
    '  } catch (e) {}' +

    // Also send to the immediate parent if it is different.
    '  try {' +
    '    if (window.parent !== window.top) {' +
    '      window.parent.postMessage(response, "*");' +
    '    }' +
    '  } catch (e) {}' +

    '})();' +
    '</script>' +
    '</body>' +
    '</html>';

  return HtmlService
    .createHtmlOutput(html)
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}
 

