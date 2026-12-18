function syncJobstreetEmails() {
  const SHEET_NAME = 'Job Tracker';
  const LABEL_NAME = 'JobTracker-Synced';
  const QUERY = 'from:noreply@e.jobstreet.com ("successfully submitted" OR "has viewed your application" OR "unlikely to progress" OR "has closed") -label:' + LABEL_NAME;

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) throw new Error('Sheet "' + SHEET_NAME + '" not found.');

  // Create label if it doesn't exist yet
  let label = GmailApp.getUserLabelByName(LABEL_NAME);
  if (!label) label = GmailApp.createLabel(LABEL_NAME);

  // Read existing rows in B16:G to avoid duplicates and update statuses
  const lastRow = Math.max(sheet.getLastRow(), 16);
  const existingData = sheet.getRange(16, 2, lastRow - 15, 6).getValues(); // B:G

  const rowMap = {};
  existingData.forEach((row, idx) => {
    const company = String(row[0] || '').trim().toLowerCase();
    const position = String(row[1] || '').trim().toLowerCase();
    if (company && position) {
      rowMap[company + '||' + position] = 16 + idx;
    }
  });

  const threads = GmailApp.search(QUERY, 0, 50);
  const toAppend = [];
  const queuedMap = {};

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
      let match = body.match(/your application for\s+(.+?)\s+was successfully submitted to\s+(.+?)(?:\r?\n|jobstreet|$)/i);
      if (match) {
        position = match[1].trim();
        company = match[2].trim();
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
        const key = company.toLowerCase() + '||' + position.toLowerCase();
        if (rowMap[key]) {
          // Update existing row status & latest date if status changed
          const targetRow = rowMap[key];
          const existingNote = sheet.getRange(targetRow, 5).getValue();
          sheet.getRange(targetRow, 5).setValue(existingNote ? existingNote + '; ' + note : note);
          sheet.getRange(targetRow, 6).setValue(dateStr);
          sheet.getRange(targetRow, 7).setValue(status);
        } else if (queuedMap[key] !== undefined) {
          const queuedRow = toAppend[queuedMap[key]];
          queuedRow[3] = queuedRow[3] ? queuedRow[3] + '; ' + note : note;
          queuedRow[4] = dateStr;
          queuedRow[5] = status;
        } else {
          queuedMap[key] = toAppend.length;
          toAppend.push([company, position, 'Jobstreet', note, dateStr, status]);
        }
      }
    });
    thread.addLabel(label);
  });

  if (toAppend.length > 0) {
    const startRow = sheet.getLastRow() + 1;
    sheet.getRange(startRow, 2, toAppend.length, 6).setValues(toAppend);
  }
}
