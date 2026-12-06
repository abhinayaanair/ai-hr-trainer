/*************************************************************************
 * IMPORT DRIVE LINKS — Google Sheets / Apps Script
 *
 * Reads a Google Drive FOLDER link from the "Config" sheet, lists every
 * file in that folder, and writes each file's URL into the "ATS" sheet's
 * "Resume Drive Link" column (B) — skipping any link already there, so
 * re-running after adding more resumes to the folder only appends the
 * new ones instead of duplicating or overwriting rows you've already
 * masked.
 *
 * Companion to ResumeMasker.gs: both files live in the same Apps Script
 * project and share the "Resume Masking" menu, which is defined once, in
 * ResumeMasker.gs's onOpen() — two files each defining onOpen() would
 * silently collide, so this file intentionally does not define one.
 *
 * SETUP
 *   The "Config" sheet is laid out as one label/value pair per row — a
 *   label in column A ("Drive link (resumes)", "Target Job Description
 *   (JD)", "Target Role Name", ...) and its value in column B, in
 *   whatever row order you like. Paste the Drive FOLDER link (or just its
 *   ID) as the value next to the "Drive link (resumes)" label — this
 *   script searches column A for that label and reads column B from
 *   whichever row it's actually on, so reordering Config rows later won't
 *   break it. Then use Resume Masking ▸ "Import Drive links from Config".
 *************************************************************************/

var IMPORT_CONFIG = {
  CONFIG_SHEET_NAME: 'Config',
  FOLDER_LINK_LABEL: 'Drive link (resumes)',   // searched for in column A
  FOLDER_LINK_LABEL_COLUMN: 1,                  // A
  FOLDER_LINK_VALUE_COLUMN: 2,                  // B

  ATS_SHEET_NAME: 'ATS',
  ATS_HEADER_ROW: 1,
  ATS_LINK_COLUMN: 2,        // B — "Resume Drive Link"
};

/** First value in `valueCol` whose same-row `labelCol` cell matches `label` (case/whitespace-insensitive). */
function findConfigValueByLabel_(sheet, label, labelCol, valueCol) {
  var lastRow = sheet.getLastRow();
  if (lastRow < 1) return null;
  var labels = sheet.getRange(1, labelCol, lastRow, 1).getValues();
  var target = label.trim().toLowerCase();
  for (var i = 0; i < labels.length; i++) {
    if (String(labels[i][0]).trim().toLowerCase() === target) {
      return sheet.getRange(i + 1, valueCol).getValue();
    }
  }
  return null;
}

function importDriveLinksToATS() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var ui = SpreadsheetApp.getUi();

  var configSheet = ss.getSheetByName(IMPORT_CONFIG.CONFIG_SHEET_NAME);
  if (!configSheet) {
    ui.alert(IMPORT_CONFIG.CONFIG_SHEET_NAME + ' sheet not found!');
    return;
  }

  var folderInput = findConfigValueByLabel_(
    configSheet,
    IMPORT_CONFIG.FOLDER_LINK_LABEL,
    IMPORT_CONFIG.FOLDER_LINK_LABEL_COLUMN,
    IMPORT_CONFIG.FOLDER_LINK_VALUE_COLUMN
  );
  if (!folderInput) {
    ui.alert(
      'Could not find a row labelled "' + IMPORT_CONFIG.FOLDER_LINK_LABEL + '" in column ' +
      columnToLetter_(IMPORT_CONFIG.FOLDER_LINK_LABEL_COLUMN) + ' of the ' +
      IMPORT_CONFIG.CONFIG_SHEET_NAME + ' sheet (or its value is empty).'
    );
    return;
  }

  var match = String(folderInput).match(/[-\w]{25,}/);
  var folderId = match ? match[0] : String(folderInput).trim();

  var atsSheet = ss.getSheetByName(IMPORT_CONFIG.ATS_SHEET_NAME);
  if (!atsSheet) {
    ui.alert(IMPORT_CONFIG.ATS_SHEET_NAME + ' sheet not found!');
    return;
  }

  var folder;
  try {
    folder = DriveApp.getFolderById(folderId);
  } catch (e) {
    ui.alert('Could not open the Drive folder (check the link/ID in Config): ' + e.message);
    return;
  }

  // Every file ID already present in the ATS sheet's link column, so
  // re-running after adding more resumes to the folder only appends the
  // files that aren't there yet.
  var lastRow = atsSheet.getLastRow();
  var existingIds = new Set();
  if (lastRow > IMPORT_CONFIG.ATS_HEADER_ROW) {
    var existingLinks = atsSheet
      .getRange(
        IMPORT_CONFIG.ATS_HEADER_ROW + 1,
        IMPORT_CONFIG.ATS_LINK_COLUMN,
        lastRow - IMPORT_CONFIG.ATS_HEADER_ROW,
        1
      )
      .getValues();
    existingLinks.forEach(function (row) {
      var idMatch = String(row[0] || '').match(/[-\w]{25,}/);
      if (idMatch) existingIds.add(idMatch[0]);
    });
  }

  var files = folder.getFiles();
  var newLinks = [];
  var skipped = 0;
  while (files.hasNext()) {
    var file = files.next();
    var id = file.getId();
    if (existingIds.has(id)) { skipped++; continue; }
    newLinks.push(file.getUrl());
    existingIds.add(id);
  }

  if (newLinks.length === 0) {
    ui.alert(
      'No new files to import.' +
      (skipped ? ' (' + skipped + ' link(s) already in ' + IMPORT_CONFIG.ATS_SHEET_NAME + ' were skipped.)' : ' The folder is empty.')
    );
    return;
  }

  var startRow = Math.max(lastRow, IMPORT_CONFIG.ATS_HEADER_ROW) + 1;
  atsSheet
    .getRange(startRow, IMPORT_CONFIG.ATS_LINK_COLUMN, newLinks.length, 1)
    .setValues(newLinks.map(function (url) { return [url]; }));

  ui.alert(
    'Imported ' + newLinks.length + ' new link(s) into ' + IMPORT_CONFIG.ATS_SHEET_NAME + '!' +
    columnToLetter_(IMPORT_CONFIG.ATS_LINK_COLUMN) + '.' +
    (skipped ? '\n(' + skipped + ' already present, skipped.)' : '')
  );
}
