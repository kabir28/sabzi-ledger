/**
 * Expense Ledger — Google Sheet bridge script (cleaned).
 *
 * Deployment: paste this file into Apps Script for your spreadsheet.
 */

// --- Begin cleaned script ---
function getLastDataRow(sheet) {
	var colA = sheet.getRange(1, 1, sheet.getMaxRows(), 1).getValues();
	for (var i = colA.length - 1; i >= 0; i--) {
		if (colA[i][0] !== "" && colA[i][0] !== null) return i + 1;
	}
	return 0;
}

function syncVegetableLists_(ss, vegNames) {
	var notes = [];
	var ms = ss.getSheetByName("Monthly Summary");
	if (ms) {
		var msLastCol = ms.getLastColumn();
		var findState = function() {
			var lastRow = ms.getLastRow();
			var colA = ms.getRange(1, 1, lastRow, 1).getValues();
			var existing = {};
			var blankRows = [];
			var grandTotalRow = -1;
			for (var r = 4; r < colA.length; r++) {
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
			var lastVegRow = state.grandTotalRow - 1;
			var templateRow = lastVegRow - 1;
			ms.insertRowBefore(lastVegRow);
			if (templateRow >= 5) {
				ms.getRange(templateRow, 1, 1, msLastCol).copyTo(
					ms.getRange(lastVegRow, 1, 1, msLastCol),
					SpreadsheetApp.CopyPasteType.PASTE_FORMAT,
					false
				);
				var msFormulas = ms.getRange(templateRow, 2, 1, msLastCol - 1).getFormulasR1C1();
				ms.getRange(lastVegRow, 2, 1, msLastCol - 1).setFormulasR1C1(msFormulas);
			}
			ms.getRange(lastVegRow, 1).setValue(name);
			state.existing[name] = true;
			state.grandTotalRow += 1;
		});
		ensureMonthlySummaryDiscount_(ms);
	}

	var pc = ss.getSheetByName("Price Comparison");
	if (pc) {
		var lastCol = pc.getLastColumn();
		var headerRow = pc.getRange(3, 1, 1, lastCol).getValues()[0];
		var existing = {};
		var blankCols = [];
		for (var c = 1; c < headerRow.length; c++) {
			var val = headerRow[c];
			if (val === "" || val === null) blankCols.push(c + 1);
			else existing[val] = true;
		}
		var pcLastRow = pc.getLastRow();
		var pcDataRows = Math.max(pcLastRow - 3, 0);

		vegNames.forEach(function(name) {
			if (existing[name]) return;
			if (blankCols.length > 0) {
				var col = blankCols.shift();
				pc.getRange(3, col).setValue(name);
				if (pcDataRows > 0) {
					var zeros = [];
					for (var zr = 0; zr < pcDataRows; zr++) zeros.push([0]);
					pc.getRange(4, col, pcDataRows, 1).setValues(zeros);
					sanitizeErrorCellsInRange_(pc, 4, col, pcDataRows, 1);
				} else {
					pc.getRange(4, col, Math.max(pc.getMaxRows() - 3, 1), 1).clearContent();
				}
				existing[name] = true;
				return;
			}
			var newCol = pc.getLastColumn() + 1;
			pc.insertColumnAfter(newCol - 1);
			pc.getRange(3, newCol).setValue(name);
			pc.getRange(4, newCol, Math.max(pc.getMaxRows() - 3, 1), 1).clearContent();
			if (pcDataRows > 0) {
				var zerosEnd = [];
				for (var zr2 = 0; zr2 < pcDataRows; zr2++) zerosEnd.push([0]);
				pc.getRange(4, newCol, pcDataRows, 1).setValues(zerosEnd);
				sanitizeErrorCellsInRange_(pc, 4, newCol, pcDataRows, 1);
			}
			existing[name] = true;
		});

		cleanPriceComparisonErrorsAndLog(pc);
	}

	return notes;
}

function ensureMonthlySummaryDiscount_(ms) {
	if (!ms) return;
	var lastRow = ms.getLastRow();
	var lastCol = ms.getLastColumn();
	if (lastRow < 5 || lastCol < 2) return;

	var labels = ms.getRange(1, 1, lastRow, 1).getValues();
	var grandTotalRow = -1;
	var discountRow = -1;
	for (var r = 4; r < labels.length; r++) {
		var label = labels[r][0];
		if (typeof label !== "string") continue;
		var normalized = label.trim().toLowerCase();
		if (normalized === "grand total") {
			grandTotalRow = r + 1;
			break;
		}
		if (normalized === "discount") discountRow = r + 1;
	}
	if (grandTotalRow === -1) return;

	if (discountRow === -1) {
		ms.insertRowBefore(grandTotalRow);
		discountRow = grandTotalRow;
		grandTotalRow += 1;
		var templateRow = discountRow - 1;
		if (templateRow >= 5 && lastCol >= 2) {
			var templateFormulas = ms.getRange(templateRow, 2, 1, lastCol - 1).getFormulasR1C1();
			ms.getRange(discountRow, 2, 1, lastCol - 1).setFormulasR1C1(templateFormulas);
		}
		ms.getRange(discountRow, 1).setValue("Discount");
	}

	// Include the negative Discount row in the existing summary total.
	var totalFormulas = [[]];
	for (var c = 2; c <= lastCol; c++) totalFormulas[0].push("=SUM(R5C:R[-1]C)");
	ms.getRange(grandTotalRow, 2, 1, lastCol - 1).setFormulasR1C1(totalFormulas);
}

function sanitizeErrorCellsInRange_(sheet, startRow, startCol, numRows, numCols) {
	if (!sheet || numRows <= 0 || numCols <= 0) return 0;
	var values = sheet.getRange(startRow, startCol, numRows, numCols).getValues();
	var formulas = sheet.getRange(startRow, startCol, numRows, numCols).getFormulas();
	var changed = 0;
	for (var r = 0; r < values.length; r++) {
		for (var c = 0; c < values[r].length; c++) {
			var cellVal = values[r][c];
			if (formulas[r][c] === "" && typeof cellVal === "string" && cellVal.length > 0 && cellVal.charAt(0) === "#") {
				sheet.getRange(startRow + r, startCol + c).setValue(0);
				changed++;
			}
		}
	}
	return changed;
}

function updatePriceComparison_(ss, dateObj, items) {
	var pc = ss.getSheetByName("Price Comparison");
	if (!pc) return [];
	var lastCol = pc.getLastColumn();
	var lastDataRow = Math.max(pc.getLastRow(), 3);
	var numDataRows = lastDataRow - 3;
	var headerRow = pc.getRange(3, 1, 1, lastCol).getValues()[0];
	var colIndexByName = {};
	for (var c = 1; c < headerRow.length; c++) {
		if (headerRow[c]) colIndexByName[headerRow[c]] = c + 1;
	}
	var lastKnownByCol = {};
	if (numDataRows > 0) {
		var valuesBlock = pc.getRange(4, 1, numDataRows, lastCol).getValues();
		var formulasBlock = pc.getRange(4, 1, numDataRows, lastCol).getFormulas();
		var sanitized = valuesBlock.map(function(r) { return r.slice(); });
		var sanitizedAny = false;
		for (var rr = 0; rr < numDataRows; rr++) {
			for (var cc = 0; cc < lastCol; cc++) {
				if (formulasBlock[rr][cc] === "") {
					var cellVal = sanitized[rr][cc];
					if (typeof cellVal === 'string' && cellVal.length > 0 && cellVal.charAt(0) === '#') {
						sanitized[rr][cc] = 0;
						pc.getRange(4 + rr, 1 + cc).setValue(0);
						sanitizedAny = true;
					}
				}
			}
		}
		if (sanitizedAny) valuesBlock = sanitized;
		Object.keys(colIndexByName).forEach(function(name) {
			var colNum = colIndexByName[name];
			var idx = colNum - 1;
			for (var r = numDataRows - 1; r >= 0; r--) {
				if (formulasBlock[r][idx] !== "") continue;
				var v = valuesBlock[r][idx];
				if (v === "" || v === null) continue;
				var nv = Number(v);
				if (!isNaN(nv)) { lastKnownByCol[colNum] = nv; break; }
			}
		});
	}

	var changedItems = {};
	items.forEach(function(item) {
		var colNum = colIndexByName[item.name];
		var lastPrice = colNum ? lastKnownByCol[colNum] : undefined;
		if (lastPrice === undefined || lastPrice === null || Number(lastPrice) !== Number(item.price)) {
			changedItems[item.name] = item.price;
		}
	});
	if (Object.keys(changedItems).length === 0) return [];
	var newRowValues = new Array(lastCol).fill(0);
	newRowValues[0] = dateObj;
	Object.keys(colIndexByName).forEach(function(name) {
		var colNum = colIndexByName[name];
		var value = changedItems.hasOwnProperty(name) ? changedItems[name] : lastKnownByCol[colNum];
		newRowValues[colNum - 1] = (value === undefined || value === null) ? 0 : value;
	});
	var newRow = lastDataRow + 1;
	pc.getRange(newRow, 1, 1, lastCol).setValues([newRowValues]);
	pc.getRange(newRow, 1).setNumberFormat("yyyy-mm-dd");
	return [];
}

function backfillExistingData() {
	var ss = SpreadsheetApp.getActiveSpreadsheet();
	var sheet = ss.getSheetByName("Purchases") || ss.getActiveSheet();
	var lastRow = getLastDataRow(sheet);
	if (lastRow < 2) { Logger.log("No purchase rows found to backfill."); return; }
	var rows = sheet.getRange(2, 1, lastRow - 1, 5).getValues();
	var sessions = [];
	var currentItems = [];
	var currentDate = null;
	var allVegNames = [];
	var seenVeg = {};
	rows.forEach(function(row) {
		var dateVal = row[0], name = row[1], price = row[2];
		if (!name) return;
		if (name === "TOTAL" || name === "Discount") {
			if (name === "TOTAL" && currentItems.length > 0) sessions.push({ date: currentDate, items: currentItems });
			if (name === "TOTAL") { currentItems = []; currentDate = null; }
			return;
		}
		if (!(dateVal instanceof Date)) return;
		currentDate = dateVal;
		currentItems.push({ name: name, price: price });
		if (!seenVeg[name]) { seenVeg[name] = true; allVegNames.push(name); }
	});
	if (currentItems.length > 0) sessions.push({ date: currentDate, items: currentItems });
	var notes = syncVegetableLists_(ss, allVegNames);
	var pc = ss.getSheetByName("Price Comparison");
	var lastCol = pc.getLastColumn();
	var headerRow = pc.getRange(3, 1, 1, lastCol).getValues()[0];
	var colIndexByName = {};
	for (var c = 1; c < headerRow.length; c++) { if (headerRow[c]) colIndexByName[headerRow[c]] = c + 1; }
	var lastKnown = {};
	var newRows = [];
	sessions.forEach(function(session) {
		var changed = {};
		session.items.forEach(function(item) {
			var colNum = colIndexByName[item.name];
			if (!colNum) return;
			var last = lastKnown[colNum];
			if (last === undefined || Number(last) !== Number(item.price)) changed[colNum] = item.price;
		});
		if (Object.keys(changed).length === 0) return;
		var rowArr = new Array(lastCol).fill("");
		rowArr[0] = session.date;
		Object.keys(colIndexByName).forEach(function(name) {
			var colNum = colIndexByName[name];
			var val = changed.hasOwnProperty(colNum) ? changed[colNum] : lastKnown[colNum];
			rowArr[colNum - 1] = (val === undefined || val === null) ? 0 : val;
			if (changed.hasOwnProperty(colNum)) lastKnown[colNum] = changed[colNum];
		});
		newRows.push(rowArr);
	});
	if (newRows.length > 0) {
		var startRow = Math.max(pc.getLastRow(), 3) + 1;
		pc.getRange(startRow, 1, newRows.length, lastCol).setValues(newRows);
		pc.getRange(startRow, 1, newRows.length, 1).setNumberFormat("yyyy-mm-dd");
	}
	Logger.log("Backfill complete. " + allVegNames.length + " vegetable(s) | " + sessions.length + " sessions replayed | " + newRows.length + " rows written.");
}

function diagnosePriceComparison() {
	var ss = SpreadsheetApp.getActiveSpreadsheet();
	var pc = ss.getSheetByName("Price Comparison");
	if (!pc) { Logger.log("Price Comparison sheet not found"); return; }
	var lastCol = pc.getLastColumn();
	var lastRow = pc.getLastRow();
	var dataRows = Math.max(lastRow - 3, 0);
	Logger.log("lastCol=%s lastRow=%s dataRows=%s", lastCol, lastRow, dataRows);
	Logger.log("headerRow: %s", JSON.stringify(pc.getRange(3,1,1,lastCol).getValues()[0]));
	if (dataRows > 0) {
		var rows = Math.min(dataRows, 10);
		Logger.log("values (rows 4..): %s", JSON.stringify(pc.getRange(4,1,rows,lastCol).getValues()));
		Logger.log("formulas: %s", JSON.stringify(pc.getRange(4,1,rows,lastCol).getFormulas()));
	} else {
		Logger.log("No data rows present (dataRows=0).");
	}
}

function cleanPriceComparisonErrorsAndLog(pc) {
	if (!pc) return;
	var lastColAll = pc.getLastColumn();
	var lastRowAll = pc.getLastRow();
	var dataRowsAll = Math.max(lastRowAll - 3, 0);
	if (dataRowsAll <= 0 || lastColAll <= 1) { Logger.log('clean: no data rows'); return; }
	var vals = pc.getRange(4, 2, dataRowsAll, lastColAll - 1).getValues();
	var formulas = pc.getRange(4, 2, dataRowsAll, lastColAll - 1).getFormulas();
	var changed = 0;
	var details = [];
	for (var r = 0; r < vals.length; r++) {
		for (var c = 0; c < vals[r].length; c++) {
			var cellVal = vals[r][c];
			if (formulas[r][c] === '' && typeof cellVal === 'string' && cellVal.length > 0 && cellVal.charAt(0) === '#') {
				details.push({row: 4 + r, col: 2 + c, old: cellVal});
				pc.getRange(4 + r, 2 + c).setValue(0);
				changed++;
			}
		}
	}
	Logger.log('cleanPriceComparisonErrorsAndLog: replaced %s cells', changed);
	if (details.length > 0) Logger.log('details: %s', JSON.stringify(details.slice(0,50)));
	return changed;
}

function doPost(e) {
	try {
		if (!e || !e.postData || !e.postData.contents) throw new Error("No postData received");
		var ss = SpreadsheetApp.getActiveSpreadsheet();
		var sheet = ss.getSheetByName("Purchases") || ss.getActiveSheet();
		var data = JSON.parse(e.postData.contents);
		var parts = data.date.split("-");
		var dateObj = new Date(Number(parts[0]), Number(parts[1]) - 1, Number(parts[2]));
		var startRow = getLastDataRow(sheet) + 1;
		var rowsToWrite = [];
		data.items.forEach(function(item) { rowsToWrite.push([dateObj, item.name, item.price, item.qty, item.amount]); });
		if (data.discount && Number(data.discount) > 0) rowsToWrite.push([dateObj, "Discount", "", "", -Math.abs(Number(data.discount))]);
		rowsToWrite.push([dateObj, "TOTAL", "", "", data.total]);
		sheet.getRange(startRow, 1, rowsToWrite.length, 5).setValues(rowsToWrite);
		sheet.getRange(startRow, 1, rowsToWrite.length, 1).setNumberFormat("yyyy-mm-dd");
		var uniqueNames = [];
		var seen = {};
		data.items.forEach(function(item) { if (!seen[item.name]) { seen[item.name] = true; uniqueNames.push(item.name); } });
		var syncNotes = syncVegetableLists_(ss, uniqueNames);
		syncNotes = syncNotes.concat(updatePriceComparison_(ss, dateObj, data.items));
		return ContentService.createTextOutput("ok" + (syncNotes.length ? " | " + syncNotes.join(" | ") : ""));
	} catch (err) {
		console.error("doPost failed: " + err.message + "\n" + err.stack);
		return ContentService.createTextOutput("error: " + err.message);
	}
}

function doGet(e) { return ContentService.createTextOutput("Expense Ledger bridge is live. POST purchase data here; GET is just a health check."); }

// --- End cleaned script ---
