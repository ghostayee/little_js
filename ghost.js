function onEdit(e) {
  const sheet = e.source.getActiveSheet();
  const range = e.range;

  // Trigger only when cell A1 is edited
  if (sheet.getName() === "Sheet1" && range.getA1Notation() === "A1") {
    const numCols = 11; // A to K
    const numRows = 67;

    // Insert columns to the left of column A
    sheet.insertColumnsBefore(1, numCols);

    // After insertion, the original block shifts right → now at L1:V67
    const sourceRange = sheet.getRange(1, numCols + 1, numRows, numCols); // L1:V67
    const targetRange = sheet.getRange(1, 1, numRows, numCols); // new A1:K67

    // Copy values (text + checkbox states)
    sourceRange.copyTo(targetRange, SpreadsheetApp.CopyPasteType.PASTE_VALUES, false);

    // Copy formats (colors, borders, fonts)
    sourceRange.copyTo(targetRange, SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);

    // Copy data validation (checkbox logic)
    sourceRange.copyTo(targetRange, SpreadsheetApp.CopyPasteType.PASTE_DATA_VALIDATION, false);

    // ✅ Copy column widths
    for (let c = 0; c < numCols; c++) {
      const width = sheet.getColumnWidth(numCols + 1 + c); // original width
      sheet.setColumnWidth(1 + c, width); // apply to new column
    }

    // ✅ Copy row heights
    for (let r = 0; r < numRows; r++) {
      const height = sheet.getRowHeight(r + 1 + 0); // original row height
      sheet.setRowHeight(r + 1, height); // apply to new row
    }

    // Custom alert message
    SpreadsheetApp.getActiveSpreadsheet().toast(
      "Hey Mr. Ghost your file is ready all the best",
      "Done",
      5
    );
  }
}