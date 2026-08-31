/**
 * Sabzi Ledger — Google Sheet bridge script.
 *
 * SETUP:
 * 1. Open your Google Sheet (the one made from sabzi-ledger-sheet.xlsx).
 * 2. Go to Extensions -> Apps Script.
 * 3. Delete any starter code in the editor and paste this file's contents in its place.
 * 4. Click Deploy -> New deployment.
 * 5. Next to "Select type," click the gear icon and choose "Web app."
 * 6. Set "Execute as" to Me, and "Who has access" to Anyone.
 * 7. Click Deploy, then authorize the script when Google prompts you
 *    (click Advanced -> Go to project (unsafe) -> Allow — this warning is
 *    normal for a script you wrote yourself).
 * 8. Copy the Web app URL it gives you.
 * 9. Paste that URL into the Sabzi Ledger app: tap the gear icon (Settings)
 *    -> "Apps Script Web App URL" -> Save connection.
 *
 * If you edit this script later, changes only take effect after:
 * Deploy -> Manage deployments -> Edit (pencil icon) -> New version -> Deploy.
 */
function doPost(e) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName("Purchases") || ss.getActiveSheet();
  var data = JSON.parse(e.postData.contents);

  // Convert the date string (e.g. "2026-08-31") into a real Date value.
  // This keeps it consistent with the Monthly Summary and Price
  // Comparison tabs, which compare against real dates, not text.
  var dateObj = new Date(data.date + "T00:00:00");

  data.items.forEach(function(item) {
    sheet.appendRow([dateObj, item.name, item.price, item.qty, item.amount]);
  });
  sheet.appendRow([dateObj, "TOTAL", "", "", data.total]);

  return ContentService.createTextOutput("ok");
}
