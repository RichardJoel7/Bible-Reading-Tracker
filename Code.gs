// Code.gs

const SHEET_NAME_USERS = "Users";
const SHEET_NAME_CANONICAL_INDEX = "Canonical_Index";
const SHEET_NAME_CHRONOLOGICAL_INDEX = "Chronological_Index";
const SHEET_NAME_PROGRESS_CANONICAL = "Progress_Canonical";
const SHEET_NAME_PROGRESS_CHRONOLOGICAL = "Progress_Chronological";

function doGet(e) {
  return ContentService.createTextOutput("Bible Tracker API is running.")
    .setMimeType(ContentService.MimeType.TEXT);
}

function doPost(e) {
  // CORS Headers for external access
  const headers = {
    "Access-Control-Allow-Origin": "*",
    "Access-Control-Allow-Methods": "POST, GET, OPTIONS",
    "Access-Control-Allow-Headers": "Content-Type"
  };

  try {
    if (!e || !e.postData || !e.postData.contents) {
      return jsonResponse_({ success: false, message: "No payload provided." });
    }

    const payload = JSON.parse(e.postData.contents);
    const action = payload.action;
    const email = payload.email; // From frontend Google Sign-In
    const name = payload.name;   // From frontend Google Sign-In

    if (!email) {
      return jsonResponse_({ success: false, message: "Email identity required." });
    }

    let result;
    switch (action) {
      case "login":
        result = handleApiLogin_(email, name);
        break;
      case "getSummary":
        result = getApiProgressSummary_(email);
        break;
      case "getModuleData":
        result = getApiModuleData_(email, name, payload.module);
        break;
      case "setProgress":
        result = setApiModuleProgress_(email, payload.module, payload.itemId, payload.completed);
        break;
      default:
        result = { success: false, message: `Unknown action: ${action}` };
    }

    return jsonResponse_(result);
  } catch (error) {
    return jsonResponse_({ success: false, message: "Server Error: " + error.message });
  }
}

function jsonResponse_(data) {
  return ContentService.createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
}

// ==========================================
// API Handlers (Stateless, takes email explicitly)
// ==========================================

function handleApiLogin_(email, name) {
  setupDatabase();
  const ss = getSpreadsheet_();
  const sheet = ss.getSheetByName(SHEET_NAME_USERS);
  const data = sheet.getDataRange().getValues();
  const timestamp = new Date();
  
  let userExists = false;
  let rowIndex = -1;
  
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]).toLowerCase().trim() === email.toLowerCase().trim()) {
      userExists = true;
      rowIndex = i + 1;
      break;
    }
  }
  
  if (userExists) {
    sheet.getRange(rowIndex, 3).setValue(timestamp);
    sheet.getRange(rowIndex, 7).setValue(timestamp);
  } else {
    sheet.appendRow([email, name || email.split('@')[0], timestamp, 0, 0, timestamp, timestamp]);
  }

  ensureUserProgressRows_(email, name || email.split('@')[0]);
  syncUserProgressToUsers_(email);
  
  return { success: true, message: "Login successful", email: email, name: name, isNewUser: !userExists };
}

function getApiProgressSummary_(email) {
  const canonical = getModuleProgressStats_("canonical", email);
  const chronological = getModuleProgressStats_("chronological", email);
  return {
    success: true,
    email,
    canonical,
    chronological
  };
}

function getApiModuleData_(email, name, module) {
  ensureUserProgressRows_(email, name || email.split('@')[0]);

  const ss = getSpreadsheet_();
  const indexSheet = ss.getSheetByName(getIndexSheetNameByModule_(module));
  const progressSheet = ss.getSheetByName(getProgressSheetNameByModule_(module));

  if (!indexSheet || !progressSheet) {
    return { success: false, message: `Required sheet missing for module: ${module}` };
  }

  const total = getModuleTotal_(module);
  const userRow = findUserRowByEmail_(progressSheet, email);
  if (userRow === -1) return { success: false, message: "User progress row not found." };

  const statusValues = progressSheet.getRange(userRow, 7, 1, total).getValues()[0];
  const dataRows = indexSheet.getRange(2, 1, indexSheet.getLastRow() - 1, indexSheet.getLastColumn()).getDisplayValues();

  const items = dataRows.map((row, idx) => {
    if (module === "chronological") {
      const readingEn = row[1];
      return {
        id: Number(row[0]),
        title: `Day ${row[0]}`,
        titleTa: `நாள் ${row[0]}`,
        subtitle: readingEn,
        subtitleTa: translateReadingToTamil_(readingEn),
        completed: Boolean(statusValues[idx])
      };
    }
    const bookEn = row[1];
    const chapterNo = row[2];
    const titleEn = row[3];
    const titleTa = `${getTamilBookName_(bookEn)} ${chapterNo}`;
    return {
      id: Number(row[0]),
      title: titleEn,
      titleTa: titleTa,
      subtitle: `${bookEn} ${chapterNo}`,
      subtitleTa: titleTa,
      completed: Boolean(statusValues[idx])
    };
  });

  const completedCount = statusValues.filter(Boolean).length;
  const progressPercent = total === 0 ? 0 : (completedCount / total) * 100;

  return {
    success: true,
    module,
    total,
    completedCount,
    progressPercent,
    items
  };
}

function setApiModuleProgress_(email, module, itemId, completed) {
  const normalizedModule = String(module || "").toLowerCase();
  const total = getModuleTotal_(normalizedModule);
  const id = Number(itemId);

  if (!id || id < 1 || id > total) {
    return { success: false, message: "Invalid item id." };
  }

  const ss = getSpreadsheet_();
  const progressSheet = ss.getSheetByName(getProgressSheetNameByModule_(normalizedModule));
  if (!progressSheet) return { success: false, message: "Progress sheet missing." };

  const row = findUserRowByEmail_(progressSheet, email);
  if (row === -1) return { success: false, message: "User row not found in progress sheet." };

  const statusColumn = 6 + id;
  progressSheet.getRange(row, statusColumn).setValue(Boolean(completed));

  const statusValues = progressSheet.getRange(row, 7, 1, total).getValues()[0];
  const completedCount = statusValues.filter(Boolean).length;
  const progressPercent = total === 0 ? 0 : (completedCount / total) * 100;
  const now = new Date();

  progressSheet.getRange(row, 4).setValue(now);
  progressSheet.getRange(row, 5).setValue(completedCount);
  progressSheet.getRange(row, 6).setValue(progressPercent);

  syncUserProgressToUsers_(email);

  return {
    success: true,
    module: normalizedModule,
    itemId: id,
    completed: Boolean(completed),
    completedCount,
    total,
    progressPercent
  };
}

function ensureUserRowInProgressSheet_(sheet, email, name, totalColumns, now) {
  if (!sheet) return;
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) {
    const row = [email, name, now, now, 0, 0];
    for (let i = 0; i < totalColumns; i++) row.push(false);
    sheet.appendRow(row);
    return;
  }
  const emails = sheet.getRange(2, 1, lastRow - 1, 1).getDisplayValues().map(r => String(r[0]).toLowerCase().trim());
  const target = String(email).toLowerCase().trim();
  if (emails.indexOf(target) !== -1) return;

  const row = [email, name, now, now, 0, 0];
  for (let i = 0; i < totalColumns; i++) row.push(false);
  sheet.appendRow(row);
}

function syncUserProgressToUsers_(email) {
  const ss = getSpreadsheet_();
  const usersSheet = ss.getSheetByName(SHEET_NAME_USERS);
  if (!usersSheet) return;
  const row = findUserRowByEmail_(usersSheet, email);
  if (row === -1) return;

  const canonical = getModuleProgressStats_("canonical", email);
  const chronological = getModuleProgressStats_("chronological", email);
  usersSheet.getRange(row, 4).setValue(chronological.progressPercent);
  usersSheet.getRange(row, 5).setValue(canonical.progressPercent);
  usersSheet.getRange(row, 7).setValue(new Date());
}

function getModuleProgressStats_(module, email) {
  const ss = getSpreadsheet_();
  const progressSheet = ss.getSheetByName(getProgressSheetNameByModule_(module));
  const total = getModuleTotal_(module);
  if (!progressSheet) return { completedCount: 0, total, progressPercent: 0 };
  const row = findUserRowByEmail_(progressSheet, email);
  if (row === -1) return { completedCount: 0, total, progressPercent: 0 };
  const completedCount = Number(progressSheet.getRange(row, 5).getValue() || 0);
  const progressPercent = Number(progressSheet.getRange(row, 6).getValue() || 0);
  return { completedCount, total, progressPercent };
}

function findUserRowByEmail_(sheet, email) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return -1;
  const values = sheet.getRange(2, 1, lastRow - 1, 1).getDisplayValues();
  const target = String(email).toLowerCase().trim();
  for (let i = 0; i < values.length; i++) {
    if (String(values[i][0]).toLowerCase().trim() === target) return i + 2;
  }
  return -1;
}

function getProgressSheetNameByModule_(module) {
  const m = String(module || "").toLowerCase();
  if (m === "chronological") return SHEET_NAME_PROGRESS_CHRONOLOGICAL;
  if (m === "canonical") return SHEET_NAME_PROGRESS_CANONICAL;
  throw new Error(`Invalid module: ${module}`);
}

function getIndexSheetNameByModule_(module) {
  const m = String(module || "").toLowerCase();
  if (m === "chronological") return SHEET_NAME_CHRONOLOGICAL_INDEX;
  if (m === "canonical") return SHEET_NAME_CANONICAL_INDEX;
  throw new Error(`Invalid module: ${module}`);
}

function getModuleTotal_(module) {
  const m = String(module || "").toLowerCase();
  if (m === "chronological") return 365;
  if (m === "canonical") return 1189;
  throw new Error(`Invalid module: ${module}`);
}

function getCurrentIdentity_() {
  const activeEmail = String(Session.getActiveUser().getEmail() || "").trim();
  if (activeEmail) {
    return {
      id: activeEmail.toLowerCase(),
      name: activeEmail.split("@")[0],
      type: "email"
    };
  }

  const tempKey = String(Session.getTemporaryActiveUserKey() || "").trim();
  if (tempKey) {
    const shortKey = tempKey.slice(0, 10);
    return {
      id: `temp_${tempKey}`,
      name: `User-${shortKey}`,
      type: "temp_key"
    };
  }

  const fallback = `guest_${new Date().getTime()}`;
  return {
    id: fallback,
    name: "Guest",
    type: "guest"
  };
}

function getSpreadsheet_() {
  const active = SpreadsheetApp.getActiveSpreadsheet();
  if (active) return active;

  const spreadsheetId = PropertiesService.getScriptProperties().getProperty("SPREADSHEET_ID");
  if (spreadsheetId) return SpreadsheetApp.openById(spreadsheetId);

  throw new Error("No spreadsheet available. Bind this Apps Script to a Google Sheet or set SPREADSHEET_ID in Script Properties.");
}

function translateReadingToTamil_(reading) {
  if (!reading) return "";
  return replaceBookTokens_(reading);
}

function replaceBookTokens_(input) {
  const tamilMap = getTamilBookMap_();
  const keys = Object.keys(tamilMap).sort((a, b) => b.length - a.length);
  let out = String(input);
  keys.forEach(key => {
    const escaped = key.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
    const rx = new RegExp(escaped, "g");
    out = out.replace(rx, tamilMap[key]);
  });
  return out;
}

function getTamilBookName_(bookEn) {
  const tamilMap = getTamilBookMap_();
  return tamilMap[bookEn] || bookEn;
}

function getTamilBookMap_() {
  return {
    "Genesis": "ஆதியாகமம்",
    "Exodus": "யாத்திராகமம்",
    "Leviticus": "லேவியராகமம்",
    "Numbers": "எண்ணாகமம்",
    "Deuteronomy": "உபாகமம்",
    "Joshua": "யோசுவா",
    "Judges": "நியாயாதிபதிகள்",
    "Ruth": "ரூத்",
    "1 Samuel": "1 சாமுவேல்",
    "2 Samuel": "2 சாமுவேல்",
    "1 Kings": "1 இராஜாக்கள்",
    "2 Kings": "2 இராஜாக்கள்",
    "1 Chronicles": "1 நாளாகமம்",
    "2 Chronicles": "2 நாளாகமம்",
    "Ezra": "எஸ்றா",
    "Nehemiah": "நெகேமியா",
    "Esther": "எஸ்தர்",
    "Job": "யோபு",
    "Psalms": "சங்கீதம்",
    "Psalm": "சங்கீதம்",
    "Proverbs": "நீதிமொழிகள்",
    "Ecclesiastes": "பிரசங்கி",
    "Song of Solomon": "உன்னதப்பாட்டு",
    "Isaiah": "எசாயா",
    "Jeremiah": "எரேமியா",
    "Lamentations": "புலம்பல்",
    "Ezekiel": "எசேக்கியேல்",
    "Daniel": "தானியேல்",
    "Hosea": "ஓசியா",
    "Joel": "யோவேல்",
    "Amos": "ஆமோஸ்",
    "Obadiah": "ஒபதியா",
    "Jonah": "யோனா",
    "Micah": "மீகா",
    "Nahum": "நாகூம்",
    "Habakkuk": "ஆபக்கூக்",
    "Zephaniah": "செப்பனியா",
    "Haggai": "ஆகாய்",
    "Zechariah": "சகரியா",
    "Malachi": "மல்கியா",
    "Matthew": "மத்தேயு",
    "Mark": "மாற்கு",
    "Luke": "லூக்கா",
    "John": "யோவான்",
    "Acts": "அப்போஸ்தலர் செயல்கள்",
    "Romans": "ரோமர்",
    "1 Corinthians": "1 கொரிந்தியர்",
    "2 Corinthians": "2 கொரிந்தியர்",
    "Galatians": "கலாத்தியர்",
    "Ephesians": "எபேசியர்",
    "Philippians": "பிலிப்பியர்",
    "Colossians": "கொலோசெயர்",
    "1 Thessalonians": "1 தெசலோனிக்கெயர்",
    "2 Thessalonians": "2 தெசலோனிக்கெயர்",
    "1 Timothy": "1 தீமோத்தேயு",
    "2 Timothy": "2 தீமோத்தேயு",
    "Titus": "தீத்து",
    "Philemon": "பிலேமோன்",
    "Hebrews": "எபிரெயர்",
    "James": "யாக்கோபு",
    "1 Peter": "1 பேதுரு",
    "2 Peter": "2 பேதுரு",
    "1 John": "1 யோவான்",
    "2 John": "2 யோவான்",
    "3 John": "3 யோவான்",
    "Jude": "யூதா",
    "Revelation": "வெளிப்படுத்தின விசேஷம்",
    "1 & 2 Thessalonians": "1 & 2 தெசலோனிக்கெயர்",
    "Colossians, Philemon": "கொலோசெயர், பிலேமோன்",
    "2, 3 John": "2, 3 யோவான்",
    "2 Peter, Jude": "2 பேதுரு, யூதா"
  };
}

function getOrCreateSheet_(ss, name) {
  return ss.getSheetByName(name) || ss.insertSheet(name);
}

function styleHeader_(sheet, row, colCount) {
  sheet.getRange(row, 1, 1, colCount).setFontWeight("bold").setBackground("#e8f0fe");
}

function buildCanonicalChapterRows_() {
  const books = getCanonicalBookChapters_();
  const rows = [];
  let chapterId = 1;
  books.forEach(b => {
    for (let ch = 1; ch <= b.chapters; ch++) {
      rows.push([chapterId, b.book, ch, `${b.book} ${ch}`]);
      chapterId++;
    }
  });
  return rows;
}

function buildChronologicalRows_() {
  const readings = getChronologicalPlanReadings_();
  return readings.map((reading, i) => [i + 1, reading, estimateChapterCount_(reading)]);
}

function estimateChapterCount_(reading) {
  let count = 0;
  const parts = reading.split(";").map(s => s.trim()).filter(Boolean);
  parts.forEach(part => {
    const m = part.match(/^([1-3]?\s?[A-Za-z]+(?:\s+of\s+[A-Za-z]+)?)\s+(.+)$/);
    if (!m) {
      const fullBook = getCanonicalBookMap_()[part];
      if (fullBook) count += fullBook;
      return;
    }
    const chapterExpr = m[2];
    const pieces = chapterExpr.split(",").map(s => s.trim()).filter(Boolean);
    pieces.forEach(p => {
      const r = p.match(/^(\d+)-(\d+)$/);
      if (r) {
        count += Math.max(0, Number(r[2]) - Number(r[1]) + 1);
      } else if (/^\d+$/.test(p)) {
        count += 1;
      }
    });
  });
  return count;
}

function getCanonicalBookMap_() {
  const out = {};
  getCanonicalBookChapters_().forEach(b => out[b.book] = b.chapters);
  return out;
}

function getCanonicalBookChapters_() {
  return [
    { book: "Genesis", chapters: 50 }, { book: "Exodus", chapters: 40 }, { book: "Leviticus", chapters: 27 },
    { book: "Numbers", chapters: 36 }, { book: "Deuteronomy", chapters: 34 }, { book: "Joshua", chapters: 24 },
    { book: "Judges", chapters: 21 }, { book: "Ruth", chapters: 4 }, { book: "1 Samuel", chapters: 31 },
    { book: "2 Samuel", chapters: 24 }, { book: "1 Kings", chapters: 22 }, { book: "2 Kings", chapters: 25 },
    { book: "1 Chronicles", chapters: 29 }, { book: "2 Chronicles", chapters: 36 }, { book: "Ezra", chapters: 10 },
    { book: "Nehemiah", chapters: 13 }, { book: "Esther", chapters: 10 }, { book: "Job", chapters: 42 },
    { book: "Psalms", chapters: 150 }, { book: "Proverbs", chapters: 31 }, { book: "Ecclesiastes", chapters: 12 },
    { book: "Song of Solomon", chapters: 8 }, { book: "Isaiah", chapters: 66 }, { book: "Jeremiah", chapters: 52 },
    { book: "Lamentations", chapters: 5 }, { book: "Ezekiel", chapters: 48 }, { book: "Daniel", chapters: 12 },
    { book: "Hosea", chapters: 14 }, { book: "Joel", chapters: 3 }, { book: "Amos", chapters: 9 },
    { book: "Obadiah", chapters: 1 }, { book: "Jonah", chapters: 4 }, { book: "Micah", chapters: 7 },
    { book: "Nahum", chapters: 3 }, { book: "Habakkuk", chapters: 3 }, { book: "Zephaniah", chapters: 3 },
    { book: "Haggai", chapters: 2 }, { book: "Zechariah", chapters: 14 }, { book: "Malachi", chapters: 4 },
    { book: "Matthew", chapters: 28 }, { book: "Mark", chapters: 16 }, { book: "Luke", chapters: 24 },
    { book: "John", chapters: 21 }, { book: "Acts", chapters: 28 }, { book: "Romans", chapters: 16 },
    { book: "1 Corinthians", chapters: 16 }, { book: "2 Corinthians", chapters: 13 }, { book: "Galatians", chapters: 6 },
    { book: "Ephesians", chapters: 6 }, { book: "Philippians", chapters: 4 }, { book: "Colossians", chapters: 4 },
    { book: "1 Thessalonians", chapters: 5 }, { book: "2 Thessalonians", chapters: 3 }, { book: "1 Timothy", chapters: 6 },
    { book: "2 Timothy", chapters: 4 }, { book: "Titus", chapters: 3 }, { book: "Philemon", chapters: 1 },
    { book: "Hebrews", chapters: 13 }, { book: "James", chapters: 5 }, { book: "1 Peter", chapters: 5 },
    { book: "2 Peter", chapters: 3 }, { book: "1 John", chapters: 5 }, { book: "2 John", chapters: 1 },
    { book: "3 John", chapters: 1 }, { book: "Jude", chapters: 1 }, { book: "Revelation", chapters: 22 }
  ];
}

function getChronologicalPlanReadings_() {
  return [
    "Genesis 1-3","Genesis 4-7","Genesis 8-11","Job 1-5","Job 6-9","Job 10-13","Job 14-16","Job 17-20","Job 21-23","Job 24-28","Job 29-31","Job 32-34","Job 35-37","Job 38-39","Job 40-42","Genesis 12-15","Genesis 16-18","Genesis 19-21","Genesis 22-24","Genesis 25-26","Genesis 27-29","Genesis 30-31","Genesis 32-34","Genesis 35-37","Genesis 38-40","Genesis 41-42","Genesis 43-45","Genesis 46-47","Genesis 48-50","Exodus 1-3","Exodus 4-6","Exodus 7-9","Exodus 10-12","Exodus 13-15","Exodus 16-18","Exodus 19-21","Exodus 22-24","Exodus 25-27","Exodus 28-29","Exodus 30-32","Exodus 33-35","Exodus 36-38","Exodus 39-40","Leviticus 1-4","Leviticus 5-7","Leviticus 8-10","Leviticus 11-13","Leviticus 14-15","Leviticus 16-18","Leviticus 19-21","Leviticus 22-23","Leviticus 24-25","Leviticus 26-27","Numbers 1-2","Numbers 3-4","Numbers 5-6","Numbers 7","Numbers 8-10","Numbers 11-13","Numbers 14-15","Numbers 16-17","Numbers 18-20","Numbers 21-22","Numbers 23-25","Numbers 26-27","Numbers 28-30","Numbers 31-32","Numbers 33-34","Numbers 35-36","Deuteronomy 1-2","Deuteronomy 3-4","Deuteronomy 5-7","Deuteronomy 8-10","Deuteronomy 11-13","Deuteronomy 14-16","Deuteronomy 17-20","Deuteronomy 21-23","Deuteronomy 24-27","Deuteronomy 28-29","Deuteronomy 30-31","Deuteronomy 32-34; Psalm 90","Joshua 1-4","Joshua 5-8","Joshua 9-11","Joshua 12-15","Joshua 16-18","Joshua 19-21","Joshua 22-24","Judges 1-2","Judges 3-5","Judges 6-7","Judges 8-9","Judges 10-12","Judges 13-15","Judges 16-18","Judges 19-21","Ruth","1 Samuel 1-3","1 Samuel 4-8","1 Samuel 9-12","1 Samuel 13-14","1 Samuel 15-17","1 Samuel 18-20; Psalms 11, 59","1 Samuel 21-24; Psalm 91","Psalms 7, 27, 31, 34, 52","Psalms 56, 120, 140-142","1 Samuel 25-27","Psalms 17, 35, 54, 63","1 Samuel 28-31; Psalm 18","Psalms 121, 123-125, 128-130","2 Samuel 1-4","Psalms 6, 8-10, 14, 16, 19, 21","1 Chronicles 1-2","Psalms 43-45, 49, 84-85, 87","1 Chronicles 3-5","Psalms 73, 77-78","1 Chronicles 6","Psalms 81, 88, 92-93","1 Chronicles 7-10","Psalms 102-104","2 Samuel 5; 1 Chronicles 11-12","Psalm 133","Psalms 106-107","1 Chronicles 13-16","Psalms 1-2, 15, 22-24, 47, 68","Psalms 89, 96, 100-101, 105, 132","2 Samuel 6-7; 1 Chronicles 17","Psalms 25, 29, 33, 36, 39","2 Samuel 8-9; 1 Chronicles 18","Psalms 50, 53, 60, 75","2 Samuel 10; 1 Chronicles 19; Psalm 20","Psalms 65-67, 69-70","2 Samuel 11-12; 1 Chronicles 20","Psalms 32, 51, 86, 122","2 Samuel 13-15","Psalms 3-4, 12-13, 28, 55","2 Samuel 16-18","Psalms 26, 40, 58, 61-62, 64","2 Samuel 19-21","Psalms 5, 38, 41-42","2 Samuel 22-23; Psalm 57","Psalms 95, 97-99","2 Samuel 24; 1 Chronicles 21-22; Psalm 30","Psalms 108-110","1 Chronicles 23-25","Psalms 131, 138-139, 143-145","1 Chronicles 26-29; Psalm 127","Psalms 111-118","1 Kings 1-2; Psalms 37, 71, 94","Psalm 119","1 Kings 3-4","2 Chronicles 1; Psalm 72","Song of Solomon","Proverbs 1-3","Proverbs 4-6","Proverbs 7-9","Proverbs 10-12","Proverbs 13-15","Proverbs 16-18","Proverbs 19-21","Proverbs 22-24","1 Kings 5-6; 2 Chronicles 2-3","1 Kings 7; 2 Chronicles 4","1 Kings 8; 2 Chronicles 5","2 Chronicles 6-7; Psalm 136","Psalms 134, 146-150","1 Kings 9; 2 Chronicles 8","Proverbs 25-26","Proverbs 27-29","Ecclesiastes 1-6","Ecclesiastes 7-12","1 Kings 10-11; 2 Chronicles 9","Proverbs 30-31","1 Kings 12-14","2 Chronicles 10-12","1 Kings 15; 2 Chronicles 13-16","1 Kings 16; 2 Chronicles 17","1 Kings 17-19","1 Kings 20-21","1 Kings 22; 2 Chronicles 18","2 Chronicles 19-23","Obadiah; Psalms 82-83","2 Kings 1-4","2 Kings 5-8","2 Kings 9-11","2 Kings 12-13; 2 Chronicles 24","2 Kings 14; 2 Chronicles 25","Jonah","2 Kings 15; 2 Chronicles 26","Isaiah 1-4","Isaiah 5-8","Amos 1-5","Amos 6-9","2 Chronicles 27; Isaiah 9-12","Micah","2 Chronicles 28; 2 Kings 16-17","Isaiah 13-17","Isaiah 18-22","Isaiah 23-27","2 Kings 18; 2 Chronicles 29-31; Psalm 48","Hosea 1-7","Hosea 8-14","Isaiah 28-30","Isaiah 31-34","Isaiah 35-36","Isaiah 37-39; Psalm 76","Isaiah 40-43","Isaiah 44-48","2 Kings 19; Psalms 46, 80, 135","Isaiah 49-53","Isaiah 54-58","Isaiah 59-63","Isaiah 64-66","2 Kings 20-21","2 Chronicles 32-33","Nahum","2 Kings 22-23; 2 Chronicles 34-35","Zephaniah","Jeremiah 1-3","Jeremiah 4-6","Jeremiah 7-9","Jeremiah 10-13","Jeremiah 14-17","Jeremiah 18-22","Jeremiah 23-25","Jeremiah 26-29","Jeremiah 30-31","Jeremiah 32-34","Jeremiah 35-37","Jeremiah 38-40; Psalms 74, 79","2 Kings 24-25; 2 Chronicles 36","Habakkuk","Jeremiah 41-45","Jeremiah 46-48","Jeremiah 49-50","Jeremiah 51-52","Lamentations 1-2","Lamentations 3-5","Ezekiel 1-4","Ezekiel 5-8","Ezekiel 9-12","Ezekiel 13-15","Ezekiel 16-17","Ezekiel 18-20","Ezekiel 21-22","Ezekiel 23-24","Ezekiel 25-27","Ezekiel 28-30","Ezekiel 31-33","Ezekiel 34-36","Ezekiel 37-39","Ezekiel 40-42","Ezekiel 43-45","Ezekiel 46-48","Joel","Daniel 1-3","Daniel 4-6","Daniel 7-9","Daniel 10-12","Ezra 1-3","Ezra 4-6; Psalm 137","Haggai","Zechariah 1-4","Zechariah 5-9","Zechariah 10-14","Esther 1-5","Esther 6-10","Ezra 7-10","Nehemiah 1-5","Nehemiah 6-7","Nehemiah 8-10","Nehemiah 11-13; Psalm 126","Malachi","Luke 1; John 1","Matthew 1; Luke 2","Matthew 2","Matthew 3; Mark 1; Luke 3","Matthew 4; Luke 4-5","John 2-4","Matthew 8; Mark 2","John 5","Matthew 12; Mark 3; Luke 6","Matthew 5-7","Matthew 9; Luke 7","Matthew 11","Luke 11","Matthew 13; Luke 8","Mark 4-5","Matthew 10","Matthew 14; Mark 6; Luke 9","John 6","Matthew 15; Mark 7","Matthew 16; Mark 8","Matthew 17; Mark 9","Matthew 18","John 7-8","John 9-10","Luke 10","Luke 12-13","Luke 14-15","Luke 16-17","John 11","Luke 18","Matthew 19; Mark 10","Matthew 20-21","Luke 19","Mark 11; John 12","Matthew 22; Mark 12","Matthew 23; Luke 20-21","Mark 13","Matthew 24","Matthew 25","Matthew 26; Mark 14","Luke 22; John 13","John 14-17","Matthew 27; Mark 15","Luke 23; John 18-19","Matthew 28; Mark 16","Luke 24; John 20-21","Acts 1-3","Acts 4-6","Acts 7-8","Acts 9-10","Acts 11-12","Acts 13-14","James","Acts 15-16","Galatians 1-3","Galatians 4-6","Acts 17","1 & 2 Thessalonians","Acts 18-19","1 Corinthians 1-4","1 Corinthians 5-8","1 Corinthians 9-11","1 Corinthians 12-14","1 Corinthians 15-16","2 Corinthians 1-4","2 Corinthians 5-9","2 Corinthians 10-13","Romans 1-3","Romans 4-7","Romans 8-10","Romans 11-13","Romans 14-16","Acts 20-23","Acts 24-26","Acts 27-28","Colossians, Philemon","Ephesians","Philippians","1 Timothy","Titus","1 Peter","Hebrews 1-6","Hebrews 7-10","Hebrews 11-13","2 Timothy","2 Peter, Jude","1 John","2, 3 John","Revelation 1-5","Revelation 6-11","Revelation 12-18","Revelation 19-22"
  ];
}
