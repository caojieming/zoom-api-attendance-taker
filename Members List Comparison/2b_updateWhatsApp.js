/**
 * Updates the sheet with the name "WhatsApp Members" by taking
 * the contents in cell J1 and converting it into a list, then
 * going through the list and checking if the current item already
 * exists in column "name" or "phone". If it doesn't, it adds it.
 */
function updateWhatsAppSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName("WhatsApp Members");
  if (!sheet) throw new Error('Sheet "WhatsApp Members" not found.');

  // currently using cell J1 in "WhatsApp Members" to input the raw list
  const j1 = String(sheet.getRange("J1").getValue() || "").trim();
  if (!j1) return;

  const data = sheet.getDataRange().getValues();
  if (data.length < 1) return;

  const headers = data[0].map(h => String(h).trim().toLowerCase());
  const nameCol = headers.indexOf("name") + 1;
  const phoneCol = headers.indexOf("phone") + 1;

  if (nameCol === 0 || phoneCol === 0) {
    throw new Error('Table must contain headers "name" and "phone".');
  }

  // Existing values for duplicate checking
  const existingNames = new Set();
  const existingPhones = new Set();

  // adding existing table names and phones to their respective sets
  for (let r = 1; r < data.length; r++) {
    // 1 of name or phone cols will be filled, and the other may be empty: grab both, prioritizing name
    const nameVal = String(data[r][nameCol - 1] || "").trim();
    const phoneVal = String(data[r][phoneCol - 1] || "").trim();
    if (nameVal) existingNames.add(nameVal);
    if (phoneVal) existingPhones.add(normalizePhone_(phoneVal));
  }

  // Split by commas, but keep entries like "MBA,MS,PMP,SPC" attached to the name
  const members = parseWAMembers_(j1);
  // console.log(members);

  const rowsToAdd = [];

  for (const rawMember of members) {
    const member = rawMember.trim();
    if (!member) continue;

    // ignore "You", that provides no useful info (manually add your own row if you want to)
    if (member.toLowerCase() === "you") continue;

    // is a phone
    if (isPhoneNumber_(member)) {
      const normalizedPhone = normalizePhone_(member);
      if (!existingPhones.has(normalizedPhone)) {
        rowsToAdd.push(buildRow_(sheet, nameCol, phoneCol, null, member));
        existingPhones.add(normalizedPhone);
      }
    }
    // is a name
    else {
      // remove leading "~" and any space immediately after it
      const cleanName = removeTildePrefix_(member);

      // check whether the current name is a subsequence of any existing name in the sheet
      const isDuplicateName = Array.from(existingNames).some(existingName =>
        isSubsequence_(existingName, cleanName) ||
        isSubsequence_(cleanName, existingName)
      );

      if (!isDuplicateName) {
        rowsToAdd.push(buildRow_(sheet, nameCol, phoneCol, cleanName, null));
        existingNames.add(cleanName);
      }
    }
  }

  if (rowsToAdd.length > 0) {
    const startRow = sheet.getLastRow() + 1;
    sheet.getRange(startRow, 1, rowsToAdd.length, sheet.getLastColumn()).setValues(rowsToAdd);
  }

  // auto resize columns
  resizeColumnsToFit_(sheet);
}


// turns the contents of cell J1 into a list (Array)
function parseWAMembers_(text) {
  const parts = String(text).split(",");
  const members = [];
  let current = null;

  for (let i = 0; i < parts.length; i++) {
    const token = parts[i].trim();
    if (!token) continue;

    // Ignore "You"
    if (token.toLowerCase() === "you") {
      if (current) {
        members.push(current.trim());
        current = null;
      }
      continue;
    }

    // Phone numbers are always standalone members
    if (isPhoneNumber_(token)) {
      if (current) {
        members.push(current.trim());
        current = null;
      }
      members.push(token);
      continue;
    }

    // Start of a new name
    if (/^~\s*/.test(token)) {
      if (current) {
        members.push(current.trim());
      }
      current = token.replace(/^~\s*/, "").trim();
      continue;
    }

    // If we're already building a tilde-started name, keep uppercase credential fragments attached
    if (current && /^[A-Z]{2,10}$/.test(token)) {
      current += "," + token;
      continue;
    }

    // Otherwise treat it as a normal standalone name
    if (current) {
      members.push(current.trim());
    }
    current = token;
  }

  if (current) {
    members.push(current.trim());
  }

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

function normalizeName_(value) {
  return String(value)
    .trim()
    .replace(/\s+/g, " ")
    .toLowerCase();
}

function buildRow_(sheet, nameCol, phoneCol, name, phone) {
  const row = new Array(sheet.getLastColumn()).fill("");
  if (nameCol > 0 && name) row[nameCol - 1] = name;
  if (phoneCol > 0 && phone) row[phoneCol - 1] = phone;
  return row;
}
