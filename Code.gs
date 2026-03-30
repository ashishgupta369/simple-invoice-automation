function generateInvoicesSimple() {
  let sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  let data = sheet.getDataRange().getValues();

  for (let i = 1; i < data.length; i++) {

    let name = data[i][0];
    let email = data[i][1];
    let invoiceNo = data[i][2];
    let amount = data[i][3];
    let status = data[i][4];

    if (!email || status.toString().trim().toLowerCase() !== "pending") continue;

    let invoiceText =
      "INVOICE\n\n" +
      "Client: " + name + "\n" +
      "Email: " + email + "\n" +
      "Invoice No: " + invoiceNo + "\n" +
      "Amount: ₹" + amount + "\n\n" +
      "Thank you for your business!";

    GmailApp.sendEmail(
      email,
      "Invoice " + invoiceNo,
      invoiceText
    );

    sheet.getRange(i + 1, 5).setValue("Done");
  }
}
