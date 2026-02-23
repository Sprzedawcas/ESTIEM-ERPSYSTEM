/**
 * ESTIEM ERP - Backend Logic
 * V 2.0.0 (Edit Features, Dark Mode Fix, VP Logic)
 */

const CONFIG = {
  FOLDER_GLOWNY_ID: "1gBcwumZxwBCYM3ke8Blt2QGTY9EWhMg5",
  NEW_MEMBER_PDF_ID: "1iHSiga7md3z6NXTXv_hY3qDP5tdxMwFc-NxDjwPKXyM",
  REGULAR_FEE_PDF_ID: "1Sz-j7ifPjTcZcGeqo86s4kYHovi2QaGsstVEagMccn4",
  EXIT_DOC_ID: "12i-DCP74f3HZ-nEQ9QLTW8jxwvfeadewqJ6SjWUgJQI",
  SHEET_ID: SpreadsheetApp.getActiveSpreadsheet().getId()
};

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
      .setTitle('ESTIEM ERP System')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
      .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function setupSystem() {
  const sheets = ['Dokumenty', 'Finanse', 'Składki', 'Członkowie', 'Magazyn', 'Ustawienia'];
  const ss = SpreadsheetApp.openById(CONFIG.SHEET_ID);
  sheets.forEach(name => { if (!ss.getSheetByName(name)) ss.insertSheet(name); });
  const setSheet = ss.getSheetByName('Ustawienia');
  if (setSheet.getLastRow() === 0) { setSheet.getRange("A1").setValue("Last_ID"); setSheet.getRange("B1").setValue(0); }
}

function getCurrentUser() { return Session.getActiveUser().getEmail(); }
function getSheetByName(name) { return SpreadsheetApp.openById(CONFIG.SHEET_ID).getSheetByName(name); }

function getUserDetails() {
  const email = getCurrentUser();
  const sheet = getSheetByName('Członkowie');
  const data = sheet.getDataRange().getValues();
  let userDetails = { name: "Gość", email: email, position: "Niezarejestrowany", permission: 0 };
  for (let i = 1; i < data.length; i++) {
    if (data[i][1] === email) {
      userDetails.name = data[i][0];
      userDetails.position = data[i][2];
      userDetails.permission = data[i][4] == -1 ? 0 : data[i][4];
      break;
    }
  }
  return userDetails;
}

// --- DOKUMENTY ---
function registerDocument(fileData, description, who, docDateStr, binder) {
  const user = getCurrentUser();
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const settingSheet = getSheetByName('Ustawienia');
    let lastId = settingSheet.getRange("B1").getValue() || 0;
    let newIdNum = lastId + 1;
    settingSheet.getRange("B1").setValue(newIdNum);
    
    const docDateObj = docDateStr ? new Date(docDateStr) : new Date();
    const year = docDateObj.getFullYear();
    const docId = `${year}/${String(newIdNum).padStart(3, '0')}`;
    
    const mainFolder = DriveApp.getFolderById(CONFIG.FOLDER_GLOWNY_ID);
    const folderName = `Dokumenty ${year}`;
    let yearFolder = mainFolder.getFoldersByName(folderName).hasNext() ? mainFolder.getFoldersByName(folderName).next() : mainFolder.createFolder(folderName);
    
    let fileUrl = "";
    if (fileData) {
      if (fileData.type === 'driveId') {
        const file = DriveApp.getFileById(fileData.id);
        file.moveTo(yearFolder);
        file.setName(`${docId} - ${description}`);
        fileUrl = file.getUrl();
      } else {
        const blob = Utilities.newBlob(Utilities.base64Decode(fileData.base64), fileData.mimeType, fileData.name);
        const file = yearFolder.createFile(blob);
        file.setName(`${docId} - ${description}`);
        fileUrl = file.getUrl();
      }
    }
    getSheetByName('Dokumenty').appendRow([docId, new Date(), description, who, docDateStr || new Date(), user, binder, fileUrl, "Digital"]);
    return { success: true, docId: docId, url: fileUrl };
  } catch (e) { throw new Error(e.message); } finally { lock.releaseLock(); }
}

function getAllDocuments() {
  const sheet = getSheetByName('Dokumenty');
  const data = sheet.getDataRange().getValues();
  if (data.length < 2) return [];
  // Zwracamy: ID, Date, Desc, Who, Link
  return data.slice(1).reverse().map(r => ({
    id: r[0],
    created: Utilities.formatDate(new Date(r[1]), Session.getScriptTimeZone(), "dd.MM.yy"),
    desc: r[2],
    who: r[3],
    docDate: Utilities.formatDate(new Date(r[4]), Session.getScriptTimeZone(), "dd.MM.yy"),
    link: r[7]
  }));
}

// --- CZŁONKOWIE ---
function getMembersData() {
  const sheet = getSheetByName('Członkowie');
  const data = sheet.getDataRange().getValues();
  data.shift();
  return { rows: data, permission: getUserDetails().permission };
}

function saveMember(memberData, feeData, isEditMode) {
  const user = getCurrentUser();
  const sheet = getSheetByName('Członkowie');
  if (getUserDetails().permission != 1) throw new Error("Brak uprawnień.");

  // Logika VP = Admin
  if (memberData.isVP) {
    memberData.permission = 1; // Wymuś admina
  }

  if (isEditMode) {
    const data = sheet.getDataRange().getValues();
    for(let i=1; i<data.length; i++) {
      if(data[i][1] === memberData.email) {
        sheet.getRange(i+1, 1).setValue(memberData.name);
        sheet.getRange(i+1, 3).setValue(memberData.position);
        sheet.getRange(i+1, 4).setValue(memberData.wg);
        sheet.getRange(i+1, 5).setValue(memberData.permission); // Aktualizuj uprawnienia
        return { success: true, message: "Zaktualizowano." };
      }
    }
    throw new Error("Nie znaleziono.");
  } else {
    // Sprawdź duplikaty
    const data = sheet.getDataRange().getValues();
    for(let i=1; i<data.length; i++) if(data[i][1] === memberData.email) throw new Error("Email istnieje!");
    
    sheet.appendRow([memberData.name, memberData.email, memberData.position, memberData.wg, memberData.permission]);
    if (feeData && feeData.isPaid) processRegularFee({personName: memberData.name, email: memberData.email, amount: feeData.amount, period: "Start", method: "Cash"});
    return { success: true, message: "Dodano." };
  }
}

function removeMember(email, isAmicable) {
  if (getUserDetails().permission != 1) throw new Error("Brak uprawnień.");
  const sheet = getSheetByName('Członkowie');
  const data = sheet.getDataRange().getValues();
  let rowIndex = -1; let memberName = "";
  for (let i = 1; i < data.length; i++) { if (data[i][1] === email) { rowIndex = i + 1; memberName = data[i][0]; break; } }
  if (rowIndex === -1) throw new Error("Nie znaleziono.");
  sheet.getRange(rowIndex, 5).setValue(-1); // Soft delete
  if (isAmicable) { try { generateAndSendPdf(CONFIG.EXIT_DOC_ID, { "{{Name}}": memberName, "{{Date}}": Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "dd.MM.yyyy") }, email, "Odejście"); } catch (e) {} }
  return { success: true, message: "Zarchiwizowano." };
}

function restoreMember(email) {
  if (getUserDetails().permission != 1) throw new Error("Brak uprawnień.");
  const sheet = getSheetByName('Członkowie');
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) { if (data[i][1] === email) { sheet.getRange(i + 1, 5).setValue(0); return { success: true, message: "Przywrócono." }; } }
}

// --- MAGAZYN ---
function getInventoryData() {
  const sheet = getSheetByName('Magazyn');
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];
  const data = sheet.getRange(2, 1, lastRow - 1, 5).getValues();
  // Zwracamy dane + indeks wiersza (i+2 bo tablica od 0, arkusz od 1, nagłówek to 1)
  return data.map((row, i) => ({
    name: String(row[0]),
    qty: row[1],
    status: String(row[2]),
    holder: String(row[3] || ""),
    updated: row[4] instanceof Date ? Utilities.formatDate(row[4], Session.getScriptTimeZone(), "dd.MM.yyyy") : String(row[4]),
    rowIndex: i + 2
  }));
}

function addInventoryItem(n, q) { getSheetByName('Magazyn').appendRow([n, q, "Available", "", new Date()]); return { success: true }; }

function updateInventoryItem(rowIndex, n, q) {
  if (getUserDetails().permission != 1) throw new Error("Brak uprawnień.");
  const sheet = getSheetByName('Magazyn');
  sheet.getRange(rowIndex, 1).setValue(n);
  sheet.getRange(rowIndex, 2).setValue(q);
  sheet.getRange(rowIndex, 5).setValue(new Date());
  return { success: true };
}

function toggleInventoryStatus(n, a) {
  const u = getCurrentUser(); const s = getSheetByName('Magazyn'); const d = s.getDataRange().getValues();
  for (let i = 1; i < d.length; i++) { if (String(d[i][0]) === String(n)) {
    s.getRange(i+1, 3).setValue(a==="borrow"?"Borrowed":"Available"); s.getRange(i+1, 4).setValue(a==="borrow"?u:""); s.getRange(i+1, 5).setValue(new Date()); return {success:true};
  }} throw new Error("Brak przedmiotu");
}

// --- FINANSE ---
function getFinanceData() {
  const s = getSheetByName('Finanse'); const lr = s.getLastRow(); if (lr < 2) return [];
  // Pobierz dane + zwróć prawdziwy indeks wiersza z arkusza
  // Żeby edycja działała, musimy wiedzieć który to wiersz
  const rawData = s.getRange(2, 1, lr - 1, 7).getValues();
  
  // Mapujemy na obiekty z rowIndex
  const mapped = rawData.map((row, i) => ({
    date: Utilities.formatDate(new Date(row[0]), Session.getScriptTimeZone(), "dd.MM.yyyy"),
    type: row[1], amount: row[2], cat: row[3], method: row[4], desc: row[5], who: row[6],
    rowIndex: i + 2 // Prawdziwy wiersz w arkuszu
  }));
  
  return mapped.reverse().slice(0, 50); // Ostatnie 50, odwrócone
}

function addFinanceEntry(e) { getSheetByName('Finanse').appendRow([new Date(), e.type, e.amount, e.category, e.method, e.description, getCurrentUser()]); return { success: true }; }

function updateFinanceEntry(rowIndex, entry) {
  if (getUserDetails().permission != 1) throw new Error("Brak uprawnień.");
  const sheet = getSheetByName('Finanse');
  // rowIndex to numer wiersza w arkuszu
  sheet.getRange(rowIndex, 2).setValue(entry.type);
  sheet.getRange(rowIndex, 3).setValue(entry.amount);
  sheet.getRange(rowIndex, 4).setValue(entry.category);
  sheet.getRange(rowIndex, 5).setValue(entry.method);
  sheet.getRange(rowIndex, 6).setValue(entry.description);
  return { success: true };
}

// --- DASHBOARD & UTILS ---
function getChartData(year) {
  const sheet = getSheetByName('Finanse'); const data = sheet.getDataRange().getValues(); const selectedYear = parseInt(year);
  let income = new Array(12).fill(0); let expense = new Array(12).fill(0);
  for (let i = 1; i < data.length; i++) {
    const rowDate = new Date(data[i][0]);
    if (rowDate.getFullYear() === selectedYear && !isNaN(data[i][2])) {
      const month = rowDate.getMonth();
      if (data[i][1] === 'Income') income[month] += Number(data[i][2]);
      if (data[i][1] === 'Expense') expense[month] += Number(data[i][2]);
    }
  }
  return { income: income, expense: expense };
}

function getDashboardStats() {
  const u = getUserDetails();
  const fin = getSheetByName('Finanse').getDataRange().getValues();
  let inc = 0, exp = 0, bank = 0, safe = 0;
  for(let i=1; i<fin.length; i++) {
    const amt = Number(fin[i][2]); if(isNaN(amt)) continue;
    if(fin[i][1] === 'Income') inc += amt; else exp += amt;
    if(String(fin[i][4]).toLowerCase().includes('cash')) { if(fin[i][1]==='Income') safe+=amt; else safe-=amt; }
    else { if(fin[i][1]==='Income') bank+=amt; else bank-=amt; }
  }
  const inv = getSheetByName('Magazyn').getDataRange().getValues(); let borr = 0; for(let i=1; i<inv.length; i++) if(inv[i][2] === 'Borrowed') borr++;
  return { budget: (inc - exp).toFixed(2), bank: bank.toFixed(2), safe: safe.toFixed(2), members: getSheetByName('Członkowie').getLastRow()-1, borrowed: borr, docs: getSheetByName('Dokumenty').getLastRow()-1, userInfo: u };
}

function processRegularFee(data) {
  const user = getCurrentUser();
  getSheetByName('Finanse').appendRow([new Date(), "Income", data.amount, "Membership", data.method, `Składka: ${data.personName}`, user]);
  getSheetByName('Składki').appendRow([data.personName, data.amount, data.period, new Date(), user]);
  try { generateAndSendPdf(CONFIG.REGULAR_FEE_PDF_ID, { "{{Name}}": data.personName, "{{Date}}": Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "dd.MM.yyyy"), "{{Amount}}": data.amount, "{{Period}}": data.period }, data.email, "Potwierdzenie"); } catch(e){}
  return { success: true };
}

function generateAndSendPdf(templateId, replacements, emailTo, subject) {
  const templateFile = DriveApp.getFileById(templateId); const tempFile = templateFile.makeCopy("TEMP_PDF");
  const tempDoc = DocumentApp.openById(tempFile.getId()); const body = tempDoc.getBody();
  for (const key in replacements) body.replaceText(key, replacements[key]);
  tempDoc.saveAndClose();
  const pdfBlob = tempFile.getAs(MimeType.PDF);
  if (emailTo) MailApp.sendEmail({ to: emailTo, subject: subject, body: "Załącznik", attachments: [pdfBlob] });
  tempFile.setTrashed(true); return { fileId: null }; 
}
function handleManualUpload(f) { return registerDocument({ base64: Utilities.base64Encode(f.myFile.getBytes()), mimeType: f.myFile.getContentType(), name: f.myFile.getName() }, f.desc, f.who, f.docDate, f.binder); }