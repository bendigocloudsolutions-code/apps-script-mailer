function sendWeeklySummary() {
  const sheet = SpreadsheetApp
    .getActiveSpreadsheet()
    .getSheetByName("Summary");
  const data = sheet.getDataRange().getValues();

  let body = "Weekly Sales Summary\n\n";
  data.forEach(row => {
    body += row[0] + ": $" + row[1] + "\n";
  });

  MailApp.sendEmail({
    to: "you@yourbusiness.com.au",
    subject: "Weekly Sales Summary",
    body: body
  });
}
