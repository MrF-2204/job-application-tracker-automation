function syncJobstreetEmails() {
  const SHEET_NAME = 'Job Tracker';
  const LABEL_NAME = 'JobTracker-Synced';
  const QUERY = 'from:noreply@e.jobstreet.com ("successfully submitted" OR "has viewed your application" OR "unlikely to progress" OR "has closed") -label:' + LABEL_NAME;

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) throw new Error('Sheet "' + SHEET_NAME + '" not found.');

  let label = GmailApp.getUserLabelByName(LABEL_NAME);
  if (!label) label = GmailApp.createLabel(LABEL_NAME);

  // Read existing rows in B16:G
  const lastRow = Math.max(sheet.getLastRow(), 16);
  const existingData = sheet.getRange(16, 2, lastRow - 15, 6).getValues(); // B:G

  const existingRecords = [];
  existingData.forEach((row, idx) => {
    const company = String(row[0] || '').trim();
    const position = String(row[1] || '').trim();
    if (company && position) {
      existingRecords.push({
        rowNum: 16 + idx,
        company: company,
        position: position,
        normCompany: normalizeCompany(company),
        normPosition: normalizeText(position),
        notes: String(row[3] || '')
      });
    }
  });

  const threads = GmailApp.search(QUERY, 0, 50);
  const toAppend = [];
  const possibleDuplicates = [];

  threads.forEach(thread => {
    const messages = thread.getMessages();
    messages.forEach(msg => {
      const subject = msg.getSubject() || '';
      const body = msg.getPlainBody() || '';
      const dateStr = Utilities.formatDate(msg.getDate(), ss.getSpreadsheetTimeZone(), 'yyyy-MM-dd');

      let company = '';
      let position = '';
      let status = 'Submitted';
      let note = '';

      // 1. Application submitted
      let match = body.match(/your application for\s+(.+?)\s+was successfully submitted to\s+([^\r\n]+)/i);
      if (match) {
        position = match[1].trim();
        company = match[2].replace(/\s*jobstreet.*$/i, '').trim();
        status = 'Submitted';
        note = 'Submitted ' + dateStr;
      }

      // 2. Employer viewed application
      if (!company) {
        match = subject.match(/^(.+?)\s+has viewed your application for\s+(.+)$/i);
        if (match) {
          company = match[1].trim();
          position = match[2].trim();
          status = 'Viewed';
          note = 'Viewed on ' + dateStr;
        }
      }

      // 3. Unlikely to progress / Rejected
      if (!company) {
        match = subject.match(/Application update for\s+(.+?)\s+at\s+(.+)$/i);
        if (match && /unlikely to progress/i.test(body)) {
          position = match[1].trim();
          company = match[2].trim();
          status = 'Rejected';
          note = 'Marked unlikely to progress on ' + dateStr;
        }
      }

      // 4. Job closed / expired
      if (!company) {
        match = subject.match(/the\s+(.+?)\s+job with\s+(.+?)\s+has closed/i);
        if (match) {
          position = match[1].trim();
          company = match[2].trim();
          status = 'Closed / Expired';
          note = 'Listing closed on ' + dateStr;
        }
      }

      if (company && position) {
        const normComp = normalizeCompany(company);
        const normPos = normalizeText(position);

        // Check for exact/normalized match
        let exactMatch = existingRecords.find(r =>
          r.normCompany === normComp && r.normPosition === normPos
        );

        if (exactMatch) {
          // Update existing row only if note is not already recorded
          if (!exactMatch.notes.includes(note)) {
            const newNotes = exactMatch.notes ? exactMatch.notes + '; ' + note : note;
            sheet.getRange(exactMatch.rowNum, 5).setValue(newNotes);
            exactMatch.notes = newNotes;
          }
          sheet.getRange(exactMatch.rowNum, 6).setValue(dateStr);
          // Don't downgrade Pre-Screening Replied or Interview back to Submitted/Viewed
          const currentStatus = String(sheet.getRange(exactMatch.rowNum, 7).getValue() || '');
          const protectedStatuses = ['Pre-Screening Replied', 'Interview', 'In Review'];
          if (!protectedStatuses.includes(currentStatus) || status === 'Rejected' || status === 'Closed / Expired') {
            sheet.getRange(exactMatch.rowNum, 7).setValue(status);
          }
          return;
        }

        // Check for fuzzy/partial duplicate (same position + partial company match)
        let fuzzyMatch = existingRecords.find(r =>
          r.normPosition === normPos && (
            r.normCompany.includes(normComp) ||
            normComp.includes(r.normCompany)
          )
        );

        if (fuzzyMatch) {
          // Don't auto-insert; collect for email alert
          possibleDuplicates.push({
            emailCompany: company,
            emailPosition: position,
            emailStatus: status,
            emailDate: dateStr,
            sheetRow: fuzzyMatch.rowNum,
            sheetCompany: fuzzyMatch.company,
            sheetPosition: fuzzyMatch.position
          });
          return;
        }

        // Brand new job: queue to append and track in memory
        toAppend.push([company, position, 'Jobstreet', note, dateStr, status]);
        existingRecords.push({
          rowNum: -1,
          company: company,
          position: position,
          normCompany: normComp,
          normPosition: normPos,
          notes: note
        });
      }
    });
    thread.addLabel(label);
  });

  // Append new rows with matching borders, fonts, wrapping & Status dropdown
  if (toAppend.length > 0) {
    const startRow = sheet.getLastRow() + 1;
    const templateRow = Math.max(16, startRow - 1);
    const destRange = sheet.getRange(startRow, 2, toAppend.length, 6);

    // Copy formatting + data validation (dropdown) from the row above
    const templateRange = sheet.getRange(templateRow, 2, 1, 6);
    templateRange.copyTo(destRange, SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
    sheet.getRange(templateRow, 7, 1, 1).copyTo(
      sheet.getRange(startRow, 7, toAppend.length, 1),
      SpreadsheetApp.CopyPasteType.PASTE_DATA_VALIDATION,
      false
    );

    destRange.setValues(toAppend);
    sheet.getRange(startRow, 6, toAppend.length, 1).setNumberFormat('yyyy-mm-dd');
  }

  // Send Gmail alert if any possible duplicates need your confirmation
  if (possibleDuplicates.length > 0) {
    const userEmail = Session.getActiveUser().getEmail();
    let msgBody = 'Hi Fakhrul,\n\nThe Job Tracker script paused these emails because they might be duplicates of jobs already in your sheet. Please check if they are the same role or a different application:\n\n';
    possibleDuplicates.forEach((d, i) => {
      msgBody += (i + 1) + '. From Email: ' + d.emailCompany + ' — ' + d.emailPosition + ' (' + d.emailStatus + ', ' + d.emailDate + ')\n';
      msgBody += '   Matches Row ' + d.sheetRow + ': ' + d.sheetCompany + ' — ' + d.sheetPosition + '\n\n';
    });
    msgBody += 'Open your tracker here:\n' + ss.getUrl();

    MailApp.sendEmail({
      to: userEmail,
      subject: '[Job Tracker] ' + possibleDuplicates.length + ' possible duplicate(s) need confirmation',
      body: msgBody
    });
  }
}

// Helper: strip punctuation & extra spaces for clean matching
function normalizeText(str) {
  return String(str || '')
    .toLowerCase()
    .replace(/[^a-z0-9\s]/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
}

// Helper: strip legal suffixes (Sdn Bhd, Bhd, Pte Ltd, etc.) before comparing
function normalizeCompany(str) {
  return normalizeText(str)
    .replace(/\b(sdn bhd|sdn|bhd|berhad|pte ltd|pte|ltd|m|malaysia|opc)\b/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
}
