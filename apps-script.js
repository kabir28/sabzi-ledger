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
function getLastDataRow(sheet) {
  // Looks only at column A (Date) to find where real purchase data ends,
  // so stray content anywhere else in the sheet (e.g. leftover test
  // markers in far columns) can never throw off where new rows land.
  var colA = sheet.getRange(1, 1, sheet.getMaxRows(), 1).getValues();
  for (var i = colA.length - 1; i >= 0; i--) {
    if (colA[i][0] !== "" && colA[i][0] !== null) return i + 1;
  }
  return 0;
}

// Keeps "Monthly Summary" (column A) and "Price Comparison" (row 3
// headers) in sync with whatever vegetable names show up in Purchases.
// Both tabs ship with a handful of pre-built formula rows/columns that
// are blank until a name is typed into them. Once those run out, this
// inserts a brand new row/column with formulas copied over, so the
// list can grow without limit.
function syncVegetableLists_(ss, vegNames) {
  var notes = [];

  // ---- Monthly Summary: one row per vegetable ----
  var ms = ss.getSheetByName("Monthly Summary");
  if (ms) {
    var msLastCol = ms.getLastColumn();
    var findState = function() {
      var lastRow = ms.getLastRow();
      var colA = ms.getRange(1, 1, lastRow, 1).getValues();
      var existing = {};
      var blankRows = [];
      var grandTotalRow = -1;
      for (var r = 4; r < colA.length; r++) { // row 5 onward (index 4)
        var val = colA[r][0];
        if (typeof val === "string" && val.trim().toLowerCase() === "grand total") {
          grandTotalRow = r + 1;
          break;
        }
        if (val === "" || val === null) blankRows.push(r + 1);
        else existing[val] = true;
      }
      return { existing: existing, blankRows: blankRows, grandTotalRow: grandTotalRow };
    };

    var state = findState();
    vegNames.forEach(function(name) {
      if (state.existing[name]) return;

      if (state.blankRows.length > 0) {
        var targetRow = state.blankRows.shift();
        ms.getRange(targetRow, 1).setValue(name);
        state.existing[name] = true;
        return;
      }

      if (state.grandTotalRow === -1) {
        notes.push("Monthly Summary: couldn't find the 'Grand total' row — add '" + name + "' manually.");
        return;
      }

      // No spare rows left: insert a new one right above the last
      // existing vegetable row (i.e. right before Grand total), which
      // keeps it inside the SUM() ranges below so they auto-expand.
      var lastVegRow = state.grandTotalRow - 1;
      ms.insertRowBefore(lastVegRow);
      // The row that used to be lastVegRow is now one row further down;
      // copy its formulas (as R1C1 text only — never full-cell copyTo,
      // which drags formatting/merges along and can collide with frozen
      // rows) into the freshly inserted blank row.
      var sourceRow = lastVegRow + 1;
      var msFormulas = ms.getRange(sourceRow, 2, 1, msLastCol - 1).getFormulasR1C1();
      ms.getRange(lastVegRow, 2, 1, msLastCol - 1).setFormulasR1C1(msFormulas);
      ms.getRange(lastVegRow, 1).setValue(name);

      state.existing[name] = true;
      state.grandTotalRow += 1; // Grand total shifted down by the insert
    });
  }

  // ---- Price Comparison: one column per vegetable ----
  var pc = ss.getSheetByName("Price Comparison");
  if (pc) {
    var findPCState = function() {
      var lastCol = pc.getLastColumn();
      var headerRow = pc.getRange(3, 1, 1, lastCol).getValues()[0];
      var existing = {};
      var blankCols = [];
      for (var c = 1; c < headerRow.length; c++) { // skip column A ("Date")
        var val = headerRow[c];
        var hasFormulaBelow = pc.getRange(4, c + 1).getFormula() !== "";
        if (val === "" || val === null) {
          if (hasFormulaBelow) blankCols.push(c + 1);
        } else {
          existing[val] = true;
        }
      }
      return { existing: existing, blankCols: blankCols, lastCol: lastCol };
    };

    var pcState = findPCState();
    var pcLastDataRow = Math.max(pc.getLastRow(), 4);

    vegNames.forEach(function(name) {
      if (pcState.existing[name]) return;

      if (pcState.blankCols.length > 0) {
        pc.getRange(3, pcState.blankCols.shift()).setValue(name);
        pcState.existing[name] = true;
        return;
      }

      // No spare columns left: insert a new one right after the last
      // existing column and copy that column's formulas across (as
      // R1C1 text only — see note above about avoiding copyTo).
      var newCol = pcState.lastCol + 1;
      pc.insertColumnAfter(pcState.lastCol);
      var pcColFormulas = pc.getRange(4, pcState.lastCol, pcLastDataRow - 3, 1).getFormulasR1C1();
      pc.getRange(4, newCol, pcLastDataRow - 3, 1).setFormulasR1C1(pcColFormulas);
      pc.getRange(3, newCol).setValue(name);

      pcState.existing[name] = true;
      pcState.lastCol = newCol;
    });
  }

  return notes;
}

// Ensures Price Comparison has a row reflecting a price CHANGE. Rather
// than adding a row for every purchase date, this only adds a row when
// at least one item's price differs from its last known price. That
// row then shows the new price for whatever changed, and the last
// known (carried-forward) price for everything else — so no cell in a
// price-change row is ever blank.
function updatePriceComparison_(ss, dateObj, items) {
  var notes = [];
  var pc = ss.getSheetByName("Price Comparison");
  if (!pc) return notes;

  var lastCol = pc.getLastColumn();
  var headerRow = pc.getRange(3, 1, 1, lastCol).getValues()[0];
  var lastDataRow = Math.max(pc.getLastRow(), 3);

  var colIndexByName = {};
  for (var c = 1; c < headerRow.length; c++) {
    if (headerRow[c]) colIndexByName[headerRow[c]] = c + 1;
  }

  function getLastKnownPrice(colNum, beforeRow) {
    if (!colNum) return null;
    for (var r = beforeRow; r >= 4; r--) {
      var v = pc.getRange(r, colNum).getValue();
      if (v !== "" && v !== null) return v;
    }
    return null;
  }

  // Which of today's items actually differ from their last known price?
  var changedItems = {};
  items.forEach(function(item) {
    var colNum = colIndexByName[item.name];
    var lastPrice = getLastKnownPrice(colNum, lastDataRow);
    if (lastPrice === null || Number(lastPrice) !== Number(item.price)) {
      changedItems[item.name] = item.price;
    }
  });

  var changedNames = Object.keys(changedItems);
  if (changedNames.length === 0) return notes; // nothing changed — no new row

  // Reuse today's row if one already exists (e.g. a second save today
  // that also changed a price); otherwise find/create one.
  var colADates = pc.getRange(1, 1, lastDataRow, 1).getValues();
  var targetRow = -1;
  for (var r1 = 3; r1 < colADates.length; r1++) {
    var v1 = colADates[r1][0];
    if (v1 instanceof Date && v1.getTime() === dateObj.getTime()) {
      targetRow = r1 + 1;
      break;
    }
  }

  if (targetRow === -1) {
    var blankRow = -1;
    for (var r2 = 3; r2 < colADates.length; r2++) {
      if (colADates[r2][0] === "" || colADates[r2][0] === null) { blankRow = r2 + 1; break; }
    }
    if (blankRow !== -1) {
      targetRow = blankRow;
    } else {
      targetRow = lastDataRow + 1;
      pc.insertRowAfter(lastDataRow);
    }
    pc.getRange(targetRow, 1).setValue(dateObj);
    pc.getRange(targetRow, 1).setNumberFormat("yyyy-mm-dd");
  }

  // Fill every known vegetable column in this row: the new price for
  // whatever changed, the carried-forward last known price otherwise.
  Object.keys(colIndexByName).forEach(function(name) {
    var colNum = colIndexByName[name];
    var value;
    if (changedItems.hasOwnProperty(name)) {
      value = changedItems[name];
    } else {
      value = getLastKnownPrice(colNum, targetRow - 1);
      if (value === null) value = "";
    }
    pc.getRange(targetRow, colNum).setValue(value);
  });

  return notes;
}

// ONE-TIME BACKFILL. Run this manually (once) from the Apps Script editor
// if you already have purchase rows saved before the auto-sync feature
// existed. It won't touch Purchases — it only reads it, then reuses the
// exact same sync logic the app uses on every new save, so Monthly
// Summary and Price Comparison catch up with all of your existing data
// (past vegetable names AND past dates) in one go.
//
// HOW TO RUN: In the Apps Script editor, use the function dropdown near
// the Run/Debug buttons (top toolbar) to select "backfillExistingData",
// then click Run. Approve authorization if prompted. When it finishes,
// check View -> Logs (or Executions) to see a summary of what it did.
function backfillExistingData() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName("Purchases") || ss.getActiveSheet();
  var lastRow = getLastDataRow(sheet);

  if (lastRow < 2) {
    Logger.log("No purchase rows found to backfill.");
    return;
  }

  // columns: A date, B vegetable, C price, D qty, E amount
  var rows = sheet.getRange(2, 1, lastRow - 1, 5).getValues();

  // Group by date (in the order dates first appear, which should be
  // chronological for normal usage) so price-change detection sees
  // history in the right order.
  var dateOrder = [];
  var byDateKey = {};
  var allVegNames = [];
  var seenVeg = {};

  rows.forEach(function(row) {
    var dateVal = row[0], name = row[1], price = row[2];
    if (!(dateVal instanceof Date) || !name || name === "TOTAL") return;

    if (!seenVeg[name]) { seenVeg[name] = true; allVegNames.push(name); }

    var key = dateVal.getTime();
    if (!byDateKey[key]) {
      byDateKey[key] = { date: dateVal, items: [] };
      dateOrder.push(key);
    }
    byDateKey[key].items.push({ name: name, price: price });
  });

  // Make sure every vegetable ever purchased has a column before we
  // start walking through dates.
  var notes = syncVegetableLists_(ss, allVegNames);

  dateOrder.forEach(function(key) {
    var entry = byDateKey[key];
    notes = notes.concat(updatePriceComparison_(ss, entry.date, entry.items));
  });

  Logger.log(
    "Backfill complete. " +
    allVegNames.length + " vegetable(s): " + allVegNames.join(", ") + " | " +
    dateOrder.length + " purchase date(s) processed." +
    (notes.length ? " | Notes: " + notes.join(" | ") : "")
  );
}

function doPost(e) {
  try {
    if (!e || !e.postData || !e.postData.contents) {
      throw new Error("No postData received — request did not arrive as expected.");
    }

    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName("Purchases") || ss.getActiveSheet();
    var data = JSON.parse(e.postData.contents);

    // Build the date from its Y/M/D parts directly (rather than string
    // concatenation) to avoid any date-parsing ambiguity.
    var parts = data.date.split("-"); // "2026-09-01" -> ["2026","09","01"]
    var dateObj = new Date(Number(parts[0]), Number(parts[1]) - 1, Number(parts[2]));

    var startRow = getLastDataRow(sheet) + 1;
    var rowsToWrite = [];
    data.items.forEach(function(item) {
      rowsToWrite.push([dateObj, item.name, item.price, item.qty, item.amount]);
    });
    rowsToWrite.push([dateObj, "TOTAL", "", "", data.total]);

    var range = sheet.getRange(startRow, 1, rowsToWrite.length, 5);
    range.setValues(rowsToWrite);
    // Force column A in these new rows to a clean date-only format,
    // regardless of any time component, so it always displays as
    // e.g. 2026-09-01 with no time of day attached.
    sheet.getRange(startRow, 1, rowsToWrite.length, 1).setNumberFormat("yyyy-mm-dd");

    // Auto-add any brand-new vegetable names to Monthly Summary and
    // Price Comparison, so those tabs never need manual upkeep.
    var uniqueNames = [];
    var seen = {};
    data.items.forEach(function(item) {
      if (!seen[item.name]) { seen[item.name] = true; uniqueNames.push(item.name); }
    });
    var syncNotes = syncVegetableLists_(ss, uniqueNames);

    // Only adds a Price Comparison row if at least one item's price
    // actually changed since last time.
    syncNotes = syncNotes.concat(updatePriceComparison_(ss, dateObj, data.items));

    return ContentService.createTextOutput("ok" + (syncNotes.length ? " | " + syncNotes.join(" | ") : ""));
  } catch (err) {
    // Logged to Extensions -> Apps Script -> Executions so you can see
    // exactly why a save failed if it ever happens again.
    console.error("doPost failed: " + err.message + "\n" + err.stack);
    return ContentService.createTextOutput("error: " + err.message);
  }
}

// Lets you sanity-check that the deployment itself is live and reachable
// by simply opening the Web app URL in a browser tab.
function doGet(e) {
  return ContentService.createTextOutput(
    "Sabzi Ledger bridge is live. POST purchase data here; GET is just a health check."
  );
}
