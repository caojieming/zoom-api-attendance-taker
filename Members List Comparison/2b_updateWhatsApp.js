/**
 * Updates the sheet with the name "WhatsApp Members" by taking
 * the contents in cell J1 and converting it into a list, then
 * going through the list and checking if the current item already
 * exists in column "name" or "phone". If it doesn't, it adds it.
 */
function updateWhatsAppSheet() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("WhatsApp Members");
  if (!sheet) throw new Error('Sheet "WhatsApp Members" not found.');

  // currently using cell J1 in "WhatsApp Members" to input the raw list
  const input = String(sheet.getRange("J1").getValue() || "").trim();
  if (!input) return;

  const data = sheet.getDataRange().getValues();
  const headers = data[0].map(h => String(h).trim().toLowerCase());
  const nameCol = headers.indexOf("name") + 1;
  const phoneCol = headers.indexOf("phone") + 1;

  if (!nameCol || !phoneCol) {
    throw new Error('Table must contain headers "name" and "phone".');
  }

  // Existing values for duplicate checking
  const existingNames = new Set();
  const existingPhones = new Set();

  // adding existing table names and phones to their respective sets
  for (const row of data.slice(1)) {
    const name = String(row[nameCol - 1] || "").trim();
    const phone = String(row[phoneCol - 1] || "").trim();
    if (name) existingNames.add(name);
    if (phone) existingPhones.add(normalizePhone_(phone));
  }

  // Split by commas, but keep entries like "MBA,MS,PMP,SPC" attached to the name
  const rowsToAdd = [];

  for (const rawMember of parseWAMembers_(input)) {
    const member = rawMember.trim();
    if (!member || member.toLowerCase() === "you") continue;

    if (isPhoneNumber_(member)) {
      const phone = normalizePhone_(member);
      if (existingPhones.has(phone)) continue;

      rowsToAdd.push(buildRow_(sheet, nameCol, phoneCol, null, member));
      existingPhones.add(phone);
      continue;
    }

    // remove leading "~" and any space immediately after it
    const name = removeTildePrefix_(member);
    const duplicate = [...existingNames].some(existing =>
      isSubsequence_(existing, name, 4) ||
      isSubsequence_(name, existing, 4)
    );

    if (!duplicate) {
      rowsToAdd.push(buildRow_(sheet, nameCol, phoneCol, name, null));
      existingNames.add(name);
    }
  }

  if (rowsToAdd.length) {
    sheet.getRange(sheet.getLastRow() + 1, 1, rowsToAdd.length, sheet.getLastColumn())
      .setValues(rowsToAdd);
  }

  // auto resize columns
  resizeColumnsToFit_(sheet);
}


// turns the contents of cell J1 into a list (Array)
function parseWAMembers_(text) {
  const members = [];
  let current = "";

  for (const part of String(text).split(",")) {
    const token = part.trim();
    if (!token) continue;

    // Ignore "You"
    if (token.toLowerCase() === "you") {
      if (current) members.push(current.trim());
      current = "";
    }
    else if (isPhoneNumber_(token)) {
      if (current) members.push(current.trim());
      members.push(token);
      current = "";
    }
    else if (/^~\s*/.test(token)) {
      if (current) members.push(current.trim());
      current = removeTildePrefix_(token);
    }
    else if (current && /^[A-Z]{2,10}$/.test(token)) {
      // If we're already building a tilde-started name, keep uppercase credential fragments attached
      current += "," + token;
    }
    else {
      if (current) members.push(current.trim());
      current = token;
    }
  }

  if (current) members.push(current.trim());
  return members;
}


// Removes a leading "~" and any space immediately after it.
function removeTildePrefix_(value) {
  return String(value).replace(/^~\s*/, "").trim();
}

function isPhoneNumber_(value) {
  // removes all non number chars, leaving only numbers
  const digits = String(value).replace(/\D/g, "");

  // return true if value contains >= 7 numbers and only contains numbers or "+.()-"
  return digits.length >= 7 && /^[+\d][\d\s().-]+$/.test(String(value).trim());
}

function normalizePhone_(value) {
  // removes all non number chars
  return String(value).replace(/\D/g, "");
}

function buildRow_(sheet, nameCol, phoneCol, name, phone) {
  const row = Array(sheet.getLastColumn()).fill("");
  if (name) row[nameCol - 1] = name;
  if (phone) row[phoneCol - 1] = phone;
  return row;
}
