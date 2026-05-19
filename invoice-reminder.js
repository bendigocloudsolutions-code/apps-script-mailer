// ─────────────────────────────────────────────
// Invoice Chaser — Google Apps Script
// 
// Sheet setup required:
//   Tab 1: "Invoices"
//   Columns: A=Invoice #, B=Client Name, 
//            C=Client Email, D=Amount Due,
//            E=Due Date, F=Status
//
//   Tab 2: "Log"
//   Columns: A=Timestamp, B=Invoice #, 
//            C=Client Name, D=Email Sent
//
// Trigger: time-driven, daily, 8am
// ─────────────────────────────────────────────

function sendInvoiceChasers() {

  // ── 1. GET THE SHEET DATA ──────────────────
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const invoiceSheet = ss.getSheetByName("Invoices");
  const logSheet     = ss.getSheetByName("Log");

  // Get all rows except the header
  const data = invoiceSheet
    .getDataRange()
    .getValues()
    .slice(1);

  const today = new Date();
  today.setHours(0, 0, 0, 0);


  // ── 2. LOOP THROUGH INVOICES ───────────────
  data.forEach((row, index) => {

    const invoiceNum  = row[0];
    const clientName  = row[1];
    const clientEmail = row[2];
    const amountDue   = row[3];
    const dueDate     = new Date(row[4]);
    const status      = row[5].toString().trim().toLowerCase();

    dueDate.setHours(0, 0, 0, 0);

    // ── 3. SKIP IF NOT OVERDUE ─────────────
    // Only send if status is "overdue" and
    // the due date has passed
    // 
    if (status !== "overdue" || dueDate >= today) {
      return;
    }


    // ── 4. CALCULATE DAYS OVERDUE ──────────
    const msPerDay    = 1000 * 60 * 60 * 24;
    const daysOverdue = Math.floor(
      (today - dueDate) / msPerDay
    );

    // ── 5. OPTIONAL: SKIP IF NOT ON YOUR SCHEDULE ─────────────
    // Only send emails on specific days - uncomment the next 4 lines and edit the chaseDays
    const chaseDays = [7, 14, 30];
    if (!chaseDays.includes(daysOverdue)) {
      return;
    }


    // ── 6. BUILD THE EMAIL ─────────────────
    const subject = 
      `Friendly reminder: Invoice ${invoiceNum} ` +
      `is now ${daysOverdue} day` +
      `${daysOverdue === 1 ? "" : "s"} overdue`;

    const body =
      `Hi ${clientName},\n\n` +
      `This is a friendly reminder that invoice ` +
      `${invoiceNum} for $${amountDue} was due on ` +
      `${dueDate.toLocaleDateString("en-AU")} and ` +
      `is now ${daysOverdue} day` +
      `${daysOverdue === 1 ? "" : "s"} overdue.\n\n` +
      `If you have already arranged payment, ` +
      `please disregard this message.\n\n` +
      `If you have any questions about this invoice, ` +
      `please don't hesitate to get in touch.\n\n` +
      `Kind regards,\n` +
      `[YOUR NAME]\n` +
      `[YOUR BUSINESS NAME]\n` +
      `[YOUR PHONE NUMBER]`;


    // ── 7. SEND THE EMAIL ──────────────────
    MailApp.sendEmail({
      to:      clientEmail,
      subject: subject,
      body:    body
    });


    // ── 8. WRITE TO THE LOG ────────────────
    // Records every email sent with a timestamp
    // — your paper trail if a client disputes
    // receiving a reminder
    logSheet.appendRow([
      new Date(),       // Timestamp
      invoiceNum,       // Invoice #
      clientName,       // Client name
      clientEmail,      // Email address
      `${daysOverdue} days overdue`,  // Status at send
      "Sent"            // Result
    ]);

  });

}


