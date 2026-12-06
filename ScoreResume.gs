/***************************************************************************
 * SCORE RESUMES AGAINST PARAMETERS — Google Sheets / Apps Script
 *
 * Two-phase, review-before-you-run workflow, using Sheets' native
 * =GEMINI(...) formula (no API key needed):
 *
 * NO GEMINI ALLOWANCE LEFT? Install the "GPT for Sheets" add-on
 * (Extensions › Add-ons › Get add-ons › GPT for Sheets), then add a row
 * to Config with "AI formula" in column A and GPT in column B. Phase 2
 * then writes =GPT(...) instead of =GEMINI(...). Leave the row out, or
 * set it to GEMINI, to keep using Gemini.
 *
 * PHASE 1 — "Generate scoring prompts": for every "Parameter N" row in
 * the "Config" sheet, builds two prompts — a Score prompt and a Summary
 * prompt, each with a {{RESUME}} placeholder — and writes them into
 * columns C and D of that same row, right next to the parameter.
 * Nothing is written to ATS yet; this is just text for you to read and,
 * if you want, hand-edit before running Phase 2. Never overwrites a
 * prompt that's already there, so editing one and re-running Phase 1
 * for newly-added parameters is safe.
 *
 * PHASE 2 — "Run Gemini scoring for all rows": for every candidate row
 * with a Masked Resume, takes each parameter's Score/Summary prompts
 * (as they currently read in Config — your edits included), and writes
 * a =GEMINI(...) formula into that parameter's "<description> — Score"
 * / "<description> — Summary" column in ATS (auto-created) — the
 * {{RESUME}} placeholder becomes a live reference to that row's Masked
 * Resume cell, not baked-in text, so editing the resume later would
 * still feed the formula correctly. Also fills the "AI summary" column
 * (one whole-resume summary, not tied to a parameter) the same way.
 *
 * A CAVEAT WORTH KNOWING: in testing, a =GEMINI(...) formula written by
 * script sat there unevaluated, showing a "Generate and fill" prompt in
 * the Sheets UI rather than computing on its own. If that happens here
 * too, select the whole column Phase 2 just filled and click "Generate
 * and fill" once — that applies to every cell in the selection, not one
 * click per row, so it's still one action per parameter column rather
 * than one per candidate.
 *
 * CONFIG SHEET LAYOUT THIS EXPECTS: one label/value pair per row, label in
 * column A, value in column B, Score prompt in column C, Summary prompt
 * in column D — same layout ImportDriveLinks.gs relies on for A/B. Needs
 * a row labelled "Target Job Description (JD)", and one row per scoring
 * parameter labelled "Parameter 1", "Parameter 2", etc. (case-insensitive,
 * any row order, add as many as you want).
 *
 * PLACEHOLDER COLUMNS: if ATS already has a column literally headed
 * "parameter 1", "parameter 2", etc., this script renames it to
 * "<description> — Score" and reuses it, instead of creating a duplicate.
 *
 * Companion to ResumeMasker.gs / ImportDriveLinks.gs: shares the one
 * "Resume Masking" menu (defined in ResumeMasker.gs's onOpen()) — this
 * file intentionally does not define onOpen() itself.
 ***************************************************************************/

var SCORING_CONFIG = {
  CONFIG_SHEET_NAME: 'Config',
  LABEL_COLUMN: 1,               // A
  VALUE_COLUMN: 2,                // B
  SCORE_PROMPT_COLUMN: 3,          // C — generated/editable "just the number" prompt
  SUMMARY_PROMPT_COLUMN: 4,        // D — generated/editable "just the reasoning" prompt
  JD_LABEL: 'Target Job Description (JD)',
  AI_FORMULA_LABEL: 'AI formula',    // optional Config row: GEMINI (default) or GPT (needs the GPT for Sheets add-on)
  PARAMETER_LABEL_PATTERN: /^parameter\s*(\d+)$/i,
  ATS_SHEET_NAME: 'ATS',
  ATS_HEADER_ROW: 1,
  ATS_MASKED_COLUMN: 3,             // C — Masked Resume; used as the resume Gemini sees
  AI_SUMMARY_COLUMN_HEADER: 'AI summary',
  SCORE_SUFFIX: ' — Score',
  SUMMARY_SUFFIX: ' — Summary',
  OVERWRITE_EXISTING: false,       // true = regenerate ATS formulas even where a cell already has a value
  OVERWRITE_PROMPTS: false,        // true = Phase 1 regenerates prompts that already exist (discards edits!)
};

var RESUME_PLACEHOLDER = '{{RESUME}}';

// =========================================================================
// PHASE 1 — generate reviewable prompts into Config, next to each parameter
// =========================================================================
function generateScoringPrompts() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var ui = SpreadsheetApp.getUi();
  var configSheet = ss.getSheetByName(SCORING_CONFIG.CONFIG_SHEET_NAME);
  if (!configSheet) {
    ui.alert(SCORING_CONFIG.CONFIG_SHEET_NAME + ' sheet not found!');
    return;
  }

  var jdRow = findConfigRowByLabel_(configSheet, SCORING_CONFIG.JD_LABEL, SCORING_CONFIG.LABEL_COLUMN);
  if (!jdRow) {
    ui.alert('Could not find a row labelled "' + SCORING_CONFIG.JD_LABEL + '" in ' + SCORING_CONFIG.CONFIG_SHEET_NAME + '.');
    return;
  }

  var jdText = String(configSheet.getRange(jdRow, SCORING_CONFIG.VALUE_COLUMN).getValue() || '').trim();
  if (!jdText) {
    ui.alert('The "' + SCORING_CONFIG.JD_LABEL + '" row has no job description text yet.');
    return;
  }

  var parameters = findParameterRows_(configSheet);
  if (parameters.length === 0) {
    ui.alert(
      'No rows labelled "Parameter 1", "Parameter 2", etc. were found in column ' +
      columnToLetter_(SCORING_CONFIG.LABEL_COLUMN) + ' of ' + SCORING_CONFIG.CONFIG_SHEET_NAME + '.'
    );
    return;
  }

  var generated = 0, skippedExisting = 0, skippedNoDescription = 0;

  parameters.forEach(function (param) {
    var description = String(configSheet.getRange(param.row, SCORING_CONFIG.VALUE_COLUMN).getValue() || '').trim();
    if (!description) { skippedNoDescription++; return; }

    var scorePromptCell = configSheet.getRange(param.row, SCORING_CONFIG.SCORE_PROMPT_COLUMN);
    var summaryPromptCell = configSheet.getRange(param.row, SCORING_CONFIG.SUMMARY_PROMPT_COLUMN);

    var scoreExisting = String(scorePromptCell.getValue() || '').trim();
    if (!scoreExisting || SCORING_CONFIG.OVERWRITE_PROMPTS) {
      scorePromptCell.setValue(buildDefaultScorePrompt_(jdText, description));
      generated++;
    } else {
      skippedExisting++;
    }

    var summaryExisting = String(summaryPromptCell.getValue() || '').trim();
    if (!summaryExisting || SCORING_CONFIG.OVERWRITE_PROMPTS) {
      summaryPromptCell.setValue(buildDefaultSummaryPrompt_(jdText, description));
      generated++;
    } else {
      skippedExisting++;
    }
  });

  ui.alert(
    'Generated ' + generated + ' prompt(s) in columns ' +
    columnToLetter_(SCORING_CONFIG.SCORE_PROMPT_COLUMN) +
    '/' + columnToLetter_(SCORING_CONFIG.SUMMARY_PROMPT_COLUMN) + ' of ' + SCORING_CONFIG.CONFIG_SHEET_NAME + '.\n' +
    'Skipped (prompt already there): ' + skippedExisting + '\n' +
    'Skipped (parameter has no description yet): ' + skippedNoDescription + '\n\n' +
    'Review/edit each prompt in Config, then run "Run Gemini scoring for all rows" when ready.'
  );
}

function buildDefaultScorePrompt_(jdText, parameterDescription) {
  return [
    'You are helping a recruiter screen a candidate for a role.',
    'Job description: ' + jdText,
    'Evaluation criterion — score the resume ONLY against this specific criterion, ignoring everything else it covers: ' + parameterDescription,
    'Candidate resume (personal contact details already redacted): ' + RESUME_PLACEHOLDER,
    'On a scale of 1 to 10, how well does this candidate match the criterion above? Respond with ONLY a single whole number from 1 to 10 — no slash, no word \'Score\', no explanation, nothing else.',
  ].join('\n');
}

function buildDefaultSummaryPrompt_(jdText, parameterDescription) {
  return [
    'You are helping a recruiter screen a candidate for a role.',
    'Job description: ' + jdText,
    'Evaluation criterion — judge the resume ONLY against this specific criterion, ignoring everything else it covers: ' + parameterDescription,
    'Candidate resume (personal contact details already redacted): ' + RESUME_PLACEHOLDER,
    'In one or two sentences, explain how well this candidate matches the criterion above and why. Do not include a numeric score or the word \'Score\' in your answer — just the explanation.',
  ].join('\n');
}

// =========================================================================
// PHASE 2 — turn each (possibly edited) prompt into a =GEMINI(...) formula
// =========================================================================
function runGeminiScoring() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var ui = SpreadsheetApp.getUi();
  var configSheet = ss.getSheetByName(SCORING_CONFIG.CONFIG_SHEET_NAME);
  if (!configSheet) {
    ui.alert(SCORING_CONFIG.CONFIG_SHEET_NAME + ' sheet not found!');
    return;
  }

  var parameters = findParameterRows_(configSheet);
  var paramPrompts = [];
  parameters.forEach(function (param) {
    var description = String(configSheet.getRange(param.row, SCORING_CONFIG.VALUE_COLUMN).getValue() || '').trim();
    var scorePrompt = String(configSheet.getRange(param.row, SCORING_CONFIG.SCORE_PROMPT_COLUMN).getValue() || '').trim();
    var summaryPrompt = String(configSheet.getRange(param.row, SCORING_CONFIG.SUMMARY_PROMPT_COLUMN).getValue() || '').trim();
    if (!description || (!scorePrompt && !summaryPrompt)) return; // run Phase 1 first for this one
    paramPrompts.push({ num: param.num, description: description, scorePrompt: scorePrompt, summaryPrompt: summaryPrompt });
  });

  if (paramPrompts.length === 0) {
    ui.alert('No parameters have generated prompts yet. Run "Generate scoring prompts" first.');
    return;
  }

  var atsSheet = ss.getSheetByName(SCORING_CONFIG.ATS_SHEET_NAME);
  if (!atsSheet) {
    ui.alert(SCORING_CONFIG.ATS_SHEET_NAME + ' sheet not found!');
    return;
  }

  var lastRow = atsSheet.getLastRow();
  if (lastRow <= SCORING_CONFIG.ATS_HEADER_ROW) {
    ui.alert('No candidate rows found in ' + SCORING_CONFIG.ATS_SHEET_NAME + '.');
    return;
  }

  var numDataRows = lastRow - SCORING_CONFIG.ATS_HEADER_ROW;
  var maskedValues = atsSheet.getRange(SCORING_CONFIG.ATS_HEADER_ROW + 1, SCORING_CONFIG.ATS_MASKED_COLUMN, numDataRows, 1)
    .getValues();

  var lastCol = atsSheet.getLastColumn();
  var headerValues = atsSheet.getRange(SCORING_CONFIG.ATS_HEADER_ROW, 1, 1, lastCol).getValues()[0];

  var aiSummaryCol0 = findOrAppendColumn_(atsSheet, headerValues, SCORING_CONFIG.AI_SUMMARY_COLUMN_HEADER);

  var paramColumns = [];
  paramPrompts.forEach(function (param) {
    var scoreCol0 = ensureParameterColumn_(atsSheet, headerValues, param.num, param.description + SCORING_CONFIG.SCORE_SUFFIX);
    var summaryCol0 = findOrAppendColumn_(atsSheet, headerValues, param.description + SCORING_CONFIG.SUMMARY_SUFFIX);
    paramColumns.push({
      scorePrompt: param.scorePrompt,
      summaryPrompt: param.summaryPrompt,
      scoreCol: scoreCol0 + 1,
      summaryCol: summaryCol0 + 1,
    });
  });

  var written = 0, skippedNoResume = 0, skippedExisting = 0;

  // AI summary — one column, independent of any parameter.
  var existingSummaries = atsSheet.getRange(SCORING_CONFIG.ATS_HEADER_ROW + 1, aiSummaryCol0 + 1, numDataRows, 1).getValues();
  for (var s = 0; s < numDataRows; s++) {
    var sheetRowS = SCORING_CONFIG.ATS_HEADER_ROW + 1 + s;
    var maskedTextS = maskedValues[s][0];
    if (!maskedTextS || String(maskedTextS).trim() === '') { skippedNoResume++; continue; }
    if (!SCORING_CONFIG.OVERWRITE_EXISTING && existingSummaries[s][0] && String(existingSummaries[s][0]).trim() !== '') {
      skippedExisting++;
      continue;
    }
    var resumeCellRefS = '$' + columnToLetter_(SCORING_CONFIG.ATS_MASKED_COLUMN) + '$' + sheetRowS;
    var aiSummaryPrompt = 'Generate a concise 2-3 sentence professional summary of the following candidate resume: ' + RESUME_PLACEHOLDER;
    atsSheet.getRange(sheetRowS, aiSummaryCol0 + 1).setFormula(promptToFormula_(aiSummaryPrompt, resumeCellRefS));
    written++;
  }

  // Score + Summary, per parameter.
  paramColumns.forEach(function (param) {
    var existingScores = atsSheet.getRange(SCORING_CONFIG.ATS_HEADER_ROW + 1, param.scoreCol, numDataRows, 1).getValues();
    var existingSummariesP = atsSheet.getRange(SCORING_CONFIG.ATS_HEADER_ROW + 1, param.summaryCol, numDataRows, 1).getValues();

    for (var i = 0; i < numDataRows; i++) {
      var sheetRow = SCORING_CONFIG.ATS_HEADER_ROW + 1 + i;
      var maskedText = maskedValues[i][0];
      if (!maskedText || String(maskedText).trim() === '') { skippedNoResume++; continue; }

      var resumeCellRef = '$' + columnToLetter_(SCORING_CONFIG.ATS_MASKED_COLUMN) + '$' + sheetRow;

      var scoreEmpty = !existingScores[i][0] || String(existingScores[i][0]).trim() === '';
      if (param.scorePrompt && (SCORING_CONFIG.OVERWRITE_EXISTING || scoreEmpty)) {
        atsSheet.getRange(sheetRow, param.scoreCol).setFormula(promptToFormula_(param.scorePrompt, resumeCellRef));
        written++;
      } else if (!scoreEmpty) {
        skippedExisting++;
      }

      var summaryEmpty = !existingSummariesP[i][0] || String(existingSummariesP[i][0]).trim() === '';
      if (param.summaryPrompt && (SCORING_CONFIG.OVERWRITE_EXISTING || summaryEmpty)) {
        atsSheet.getRange(sheetRow, param.summaryCol).setFormula(promptToFormula_(param.summaryPrompt, resumeCellRef));
        written++;
      } else if (!summaryEmpty) {
        skippedExisting++;
      }
    }
  });

  ui.alert(
    'Wrote ' + written + ' formula(s) across ' + paramColumns.length + ' parameter(s) (Score + Summary columns) plus the AI summary column.\n' +
    'Skipped (no masked resume yet): ' + skippedNoResume + '\n' +
    'Skipped (already filled in): ' + skippedExisting + '\n\n' +
    'If a cell shows the raw formula instead of a computed value, select that column and click Sheets\' own "Generate and fill" once — Gemini needs a moment either way, so give it time before reading results.'
  );
}

/**
 * Turns a prompt template (with a {{RESUME}} placeholder) into a
 * =GEMINI(...) formula, splicing in `resumeCellRef` as a live cell
 * reference rather than baked-in text — so it keeps reading whatever
 * that row's Masked Resume cell currently holds.
 */
function promptToFormula_(promptTemplate, resumeCellRef) {
  var segments = promptTemplate.split(RESUME_PLACEHOLDER);
  var pieces = [];
  for (var i = 0; i < segments.length; i++) {
    if (segments[i] !== '') pieces.push(escapeFormulaString_(segments[i])); // skip empty literal pieces (e.g. a prompt ending right at {{RESUME}})
    if (i < segments.length - 1) pieces.push(resumeCellRef);
  }
  if (pieces.length === 0) pieces.push('""'); // template was empty or just "{{RESUME}}" with nothing else
  return '=' + aiFunctionName_() + '(' + pieces.join(' & ') + ')';
}

/**
 * Which sheet function to write: GEMINI (Sheets' built-in, the default) or
 * GPT (from the "GPT for Sheets" add-on, for people with no Gemini
 * allowance left). Read once per run from the optional "AI formula" row in
 * Config; anything other than GPT falls back to GEMINI.
 */
var AI_FUNCTION_NAME_CACHE_ = null;
function aiFunctionName_() {
  if (AI_FUNCTION_NAME_CACHE_) return AI_FUNCTION_NAME_CACHE_;
  var name = 'GEMINI';
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SCORING_CONFIG.CONFIG_SHEET_NAME);
  if (sheet && sheet.getLastRow() > 0) {
    var rows = sheet.getRange(1, SCORING_CONFIG.LABEL_COLUMN, sheet.getLastRow(), SCORING_CONFIG.VALUE_COLUMN).getValues();
    for (var i = 0; i < rows.length; i++) {
      if (String(rows[i][0]).trim().toLowerCase() === SCORING_CONFIG.AI_FORMULA_LABEL.toLowerCase()) {
        if (String(rows[i][SCORING_CONFIG.VALUE_COLUMN - 1]).trim().toUpperCase() === 'GPT') name = 'GPT';
        break;
      }
    }
  }
  AI_FUNCTION_NAME_CACHE_ = name;
  return name;
}

/** Wraps `text` as a Sheets formula string literal, doubling any embedded double-quotes. */
function escapeFormulaString_(text) {
  return '"' + text.replace(/"/g, '""') + '"';
}

// =========================================================================
// RESET — clear stale prompts/results so the next Phase 1 + Phase 2 run
// starts completely fresh. Use this if a prompt was generated by an
// earlier version of this script (or edited into something broken) and
// Phase 1's "don't overwrite an existing prompt" safety is now protecting
// that staleness instead of a real hand-edit.
// =========================================================================
function resetScoringPromptsAndResults() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var ui = SpreadsheetApp.getUi();
  var configSheet = ss.getSheetByName(SCORING_CONFIG.CONFIG_SHEET_NAME);
  var atsSheet = ss.getSheetByName(SCORING_CONFIG.ATS_SHEET_NAME);
  if (!configSheet || !atsSheet) {
    ui.alert('Could not find the ' + SCORING_CONFIG.CONFIG_SHEET_NAME + ' and/or ' + SCORING_CONFIG.ATS_SHEET_NAME + ' sheet.');
    return;
  }

  var confirmed = ui.alert(
    'Reset scoring prompts and results?',
    'This clears every "Parameter N" row\'s Score/Summary prompt in ' + SCORING_CONFIG.CONFIG_SHEET_NAME +
    ', and every matching "<parameter> — Score" / "<parameter> — Summary" column\'s values in ' + SCORING_CONFIG.ATS_SHEET_NAME +
    ' — including any prompts you\'ve hand-edited. Run "Generate scoring prompts" afterwards to rebuild them fresh. ' +
    '(Sheets\' own Undo, Cmd/Ctrl+Z, still works right after this if you change your mind.)',
    ui.ButtonSet.OK_CANCEL
  );
  if (confirmed !== ui.Button.OK) return;

  var parameters = findParameterRows_(configSheet);
  var descriptions = [];
  parameters.forEach(function (param) {
    var description = String(configSheet.getRange(param.row, SCORING_CONFIG.VALUE_COLUMN).getValue() || '').trim();
    if (description) descriptions.push(description);
    configSheet.getRange(param.row, SCORING_CONFIG.SCORE_PROMPT_COLUMN).clearContent();
    configSheet.getRange(param.row, SCORING_CONFIG.SUMMARY_PROMPT_COLUMN).clearContent();
  });

  var clearedColumns = 0;
  var lastRow = atsSheet.getLastRow();
  var lastCol = atsSheet.getLastColumn();
  if (lastRow > SCORING_CONFIG.ATS_HEADER_ROW && lastCol > 0) {
    var headerValues = atsSheet.getRange(SCORING_CONFIG.ATS_HEADER_ROW, 1, 1, lastCol).getValues()[0];
    var numDataRows = lastRow - SCORING_CONFIG.ATS_HEADER_ROW;
    descriptions.forEach(function (description) {
      [description + SCORING_CONFIG.SCORE_SUFFIX, description + SCORING_CONFIG.SUMMARY_SUFFIX].forEach(function (header) {
        var target = header.trim().toLowerCase();
        var idx = -1;
        for (var i = 0; i < headerValues.length; i++) {
          if (String(headerValues[i]).trim().toLowerCase() === target) { idx = i; break; }
        }
        if (idx !== -1) {
          atsSheet.getRange(SCORING_CONFIG.ATS_HEADER_ROW + 1, idx + 1, numDataRows, 1).clearContent();
          clearedColumns++;
        }
      });
    });
  }

  ui.alert(
    'Cleared prompts for ' + descriptions.length + ' parameter(s) in ' + SCORING_CONFIG.CONFIG_SHEET_NAME +
    ', and ' + clearedColumns + ' result column(s) in ' + SCORING_CONFIG.ATS_SHEET_NAME + '.\n\n' +
    'Run "Generate scoring prompts" next to rebuild fresh prompts.'
  );
}

// =========================================================================
// SHARED HELPERS
// =========================================================================

/** Row number of the first row whose `labelCol` cell matches `label` (case/whitespace-insensitive), or null. */
function findConfigRowByLabel_(sheet, label, labelCol) {
  var lastRow = sheet.getLastRow();
  if (lastRow < 1) return null;
  var labels = sheet.getRange(1, labelCol, lastRow, 1).getValues();
  var target = label.trim().toLowerCase();
  for (var i = 0; i < labels.length; i++) {
    if (String(labels[i][0]).trim().toLowerCase() === target) return i + 1;
  }
  return null;
}

/** Every row labelled "Parameter N" in Config, sorted by N — works for any N, not just 1-10. */
function findParameterRows_(sheet) {
  var lastRow = sheet.getLastRow();
  if (lastRow < 1) return [];
  var labels = sheet.getRange(1, SCORING_CONFIG.LABEL_COLUMN, lastRow, 1).getValues();
  var rows = [];
  for (var i = 0; i < labels.length; i++) {
    var text = String(labels[i][0] || '').trim();
    var match = SCORING_CONFIG.PARAMETER_LABEL_PATTERN.exec(text);
    if (match) rows.push({ row: i + 1, num: parseInt(match[1], 10) });
  }
  rows.sort(function (a, b) { return a.num - b.num; });
  return rows;
}

/**
 * Finds/creates the ATS column for parameter number `num`. Reuses (and
 * renames) an existing literal "parameter N" placeholder column if one
 * exists; otherwise reuses a column already headed with the exact target
 * text, or appends a new column if neither exists yet.
 */
function ensureParameterColumn_(sheet, headerValues, num, targetHeader) {
  var placeholders = ['parameter ' + num, 'parameter' + num];
  for (var i = 0; i < headerValues.length; i++) {
    var h = String(headerValues[i]).trim().toLowerCase();
    if (placeholders.indexOf(h) !== -1) {
      sheet.getRange(SCORING_CONFIG.ATS_HEADER_ROW, i + 1).setValue(targetHeader);
      headerValues[i] = targetHeader;
      return i;
    }
  }
  return findOrAppendColumn_(sheet, headerValues, targetHeader);
}

/** Column (0-based) headed with `headerName`, or a newly appended one at the end. */
function findOrAppendColumn_(sheet, headerValues, headerName) {
  var target = headerName.trim().toLowerCase();
  for (var i = 0; i < headerValues.length; i++) {
    if (String(headerValues[i]).trim().toLowerCase() === target) return i;
  }
  var newColNumber = headerValues.length + 1;
  sheet.getRange(SCORING_CONFIG.ATS_HEADER_ROW, newColNumber).setValue(headerName);
  headerValues.push(headerName);
  return newColNumber - 1;
}
