/*************************************************************************
 * RESUME PII MASKER — Google Sheets / Apps Script
 *
 * One pass, one output column: for each row, pulls the resume from its
 * Google Drive link, extracts text, and immediately masks it — the raw
 * extracted text is never written to the sheet, only the final masked
 * result (column C). There is deliberately no separate "raw text" column:
 * the whole point is that unmasked PII never touches the spreadsheet, not
 * even transiently in a hidden column.
 *
 * Detects: name, email, phone (including bare Indian mobile numbers),
 * physical address, ZIP/PIN code, government ID (SSN, Aadhaar, PAN,
 * passport, Voter ID/EPIC, driving licence), date of birth, relative names
 * (Father's/Husband's Name), URLs and social handles. Mirrors the
 * detection rules of this repo's Python resume_masker package (regex
 * detectors + header-block heuristics), adapted to run standalone inside
 * Apps Script (no external libraries, no NER model), with extra detectors
 * for Indian resume/bio-data conventions.
 *
 * A regex/heuristic masker is never provably perfect, so every row's
 * masked output is also re-scanned for anything that still looks like
 * PII, and a short note is written to an auto-created "Audit Notes"
 * column — "OK", or a specific thing to double-check by eye. That
 * flagged cell is also highlighted so it's easy to spot. Treat "no row
 * flagged" plus a spot check of a handful of flagged rows as the actual
 * accuracy bar — not "the script ran with no errors". Set
 * CONFIG.ADD_AUDIT_COLUMN = false if you want column C alone and nothing
 * else added to the sheet.
 *
 * SHEET LAYOUT THIS SCRIPT EXPECTS (edit CONFIG below if yours differs):
 *   Column A: Candidate Name (optional, but strongly improves name
 *             detection — see the NAMES section further down)
 *   Column B: Google Drive link to the resume (PDF, DOCX, or TXT)
 *   Column C: Masked Resume — extraction + masking result goes here
 *             directly; created/used in place, no raw-text column
 *   Column D: Audit Notes — auto-created if CONFIG.ADD_AUDIT_COLUMN
 *
 * PREREQUISITE — the Drive API advanced service:
 *   Extraction (unchanged from the working version you already had) uses
 *   Drive.Files.create/.remove to convert PDF/DOCX to a temporary Google
 *   Doc (which is what gives free OCR on scanned PDFs). That needs the
 *   Drive API advanced service enabled once per Apps Script project:
 *   Editor → Services (+ icon) → find "Drive API" → Add.
 *
 * SETUP
 *   1. Open the Google Sheet → Extensions → Apps Script.
 *   2. Delete the boilerplate `myFunction` and paste this whole file in.
 *   3. Editor → Services (+) → add "Drive API" (see PREREQUISITE above).
 *   4. Save, reload the spreadsheet tab. A "Resume Masking" menu appears.
 *   5. Menu → "Run self-test" first — check the log output (View ▸ Logs).
 *   6. Menu → "Extract + mask all rows".
 *   7. Sort/filter the Audit Notes column for anything other than "OK"
 *      and eyeball those rows before sharing masked resumes onward.
 *
 * NOTES
 *   - Re-running is safe: rows that already have a value in column C are
 *     skipped (set CONFIG.OVERWRITE_EXISTING = true to force re-processing).
 *   - Name detection has no ML model the way the Python version does
 *     (spaCy NER). Instead it uses column A as ground truth — every
 *     standalone occurrence of each name token is masked wherever it
 *     appears in the resume — plus a header-shape heuristic as a backstop
 *     for rows with no name filled in.
 *   - A single Apps Script run is capped at ~6 minutes, and each row here
 *     also makes a Drive API round trip (slower than the old text-only
 *     version). "Extract + mask all rows" stops itself with margin to
 *     spare and reports how far it got; run it again to continue — rows
 *     already filled in are skipped automatically.
 *************************************************************************/

// =========================================================================
// CONFIG — column numbers match your existing "ATS" sheet (A/B/C); edit if
// yours differs. 1 = column A, 2 = column B, etc.
// =========================================================================

var CONFIG = {
  SHEET_NAME: 'ATS',
  HEADER_ROW: 1,
  NAME_COLUMN: 1,     // A — Candidate Name (optional but recommended)
  URL_COLUMN: 2,       // B — Google Drive link
  MASKED_COLUMN: 3,    // C — extraction + masking result (no raw-text column)
  OVERWRITE_EXISTING: false,   // true = re-process rows that already have a column-C value
  MAX_RUNTIME_MS: 5.5 * 60 * 1000,   // stay under the ~6 min Apps Script limit
  MAX_CELL_CHARS: 49000,             // Sheets hard-caps a cell at 50,000 chars

  // Safety net — see the file header comment. Set to false for column C
  // alone with nothing else added to the sheet.
  ADD_AUDIT_COLUMN: true,
  AUDIT_COLUMN: 4,      // D
  AUDIT_COLUMN_HEADER: 'Audit Notes',
  HIGHLIGHT_AUDIT_ISSUES: true,
};

var ERROR_BACKGROUND = '#f4c7c3';

// =========================================================================
// MENU
// =========================================================================

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Resume Masking')
    .addItem('Import Drive links from Config', 'importDriveLinksToATS')
    .addItem('Extract + mask all rows', 'processResumesOnSheet3')
    .addSeparator()
    .addItem('1. Generate scoring prompts (review in Config)', 'generateScoringPrompts')
    .addItem('2. Run Gemini scoring for all rows', 'runGeminiScoring')
    .addSeparator()
    .addItem('Run self-test (see logs)', 'runSelfTest_')
    .addToUi();
}

function runSelfTest_() {
  var sample = [
    'PRIYA MENON',
    'Senior HR Business Partner  |  Bangalore, Karnataka',
    'priya.menon@email.com  |  9876543210',
    'LinkedIn: linkedin.com/in/priyamenon',
    '',
    'PROFESSIONAL SUMMARY',
    'Results-driven HRBP with 9 years of progressive experience partnering',
    'with leadership on org design, talent strategy, and employee relations.',
    'Reduced attrition by 15% and managed a team supporting 50000 employees.',
    '',
    'PERMANENT ADDRESS',
    'Koramangala, 8th Block,',
    'Bangalore, 560095',
    '',
    'DOB: 14/03/1990',
    "Father's Name: Ramesh Menon",
    'PAN: ABCDE1234F',
    'Voter ID: ABC1234567',
    '',
    'REFERENCES',
    'Available on request from Priya Menon.',
  ].join('\n');

  var detailed = maskResumeTextDetailed_(sample, 'Priya Menon');
  var note = auditMaskedText_(detailed.maskedText, detailed.spans);
  Logger.log('--- ORIGINAL ---\n%s', sample);
  Logger.log('--- MASKED ---\n%s', detailed.maskedText);
  Logger.log('--- AUDIT NOTE ---\n%s', note);
  SpreadsheetApp.getUi().alert(
    'Self-test finished (no Drive access needed for this check). Open ' +
    'View ▸ Logs to see the masked sample output and audit note before ' +
    'running this on real resumes.'
  );
}

// =========================================================================
// MAIN DRIVER — extract from Drive, mask in memory, write only the result
// =========================================================================

function processResumesOnSheet3() {
  var startTime = Date.now();
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.SHEET_NAME);
  if (!sheet) {
    SpreadsheetApp.getUi().alert(CONFIG.SHEET_NAME + ' not found!');
    return;
  }

  var lastRow = sheet.getLastRow();
  if (lastRow <= CONFIG.HEADER_ROW) return; // only headers exist

  if (CONFIG.ADD_AUDIT_COLUMN) {
    var headerCell = sheet.getRange(CONFIG.HEADER_ROW, CONFIG.AUDIT_COLUMN);
    if (!headerCell.getValue()) headerCell.setValue(CONFIG.AUDIT_COLUMN_HEADER);
  }

  var numDataRows = lastRow - CONFIG.HEADER_ROW;
  var lastCol = Math.max(sheet.getLastColumn(), CONFIG.ADD_AUDIT_COLUMN ? CONFIG.AUDIT_COLUMN : CONFIG.MASKED_COLUMN);
  var dataRange = sheet.getRange(CONFIG.HEADER_ROW + 1, 1, numDataRows, lastCol);
  var values = dataRange.getValues();

  // Backgrounds are collected and applied in one batched call at the end —
  // one Range.setBackgrounds() call instead of one API call per row.
  var maskedBg = new Array(numDataRows).fill(null);

  var processed = 0, skipped = 0, failed = 0, flagged = 0, timedOut = false;

  for (var i = 0; i < values.length; i++) {
    if (Date.now() - startTime > CONFIG.MAX_RUNTIME_MS) {
      timedOut = true;
      break;
    }

    var candidateName = values[i][CONFIG.NAME_COLUMN - 1];
    var url = values[i][CONFIG.URL_COLUMN - 1];
    var existing = values[i][CONFIG.MASKED_COLUMN - 1];

    if (!url) { skipped++; continue; }
    if (!CONFIG.OVERWRITE_EXISTING && existing && String(existing).trim() !== '') { skipped++; continue; }

    var rawText = extractTextFromDriveLink(String(url));

    if (!rawText || rawText.indexOf('Error') === 0 || rawText.indexOf('Unsupported') === 0) {
      values[i][CONFIG.MASKED_COLUMN - 1] = rawText || 'Error: no text extracted.';
      maskedBg[i] = ERROR_BACKGROUND;
      if (CONFIG.ADD_AUDIT_COLUMN) values[i][CONFIG.AUDIT_COLUMN - 1] = 'EXTRACTION FAILED';
      failed++;
      continue;
    }

    try {
      var detailed = maskResumeTextDetailed_(rawText, String(candidateName || ''));
      values[i][CONFIG.MASKED_COLUMN - 1] = truncateForCell_(detailed.maskedText);
      if (CONFIG.ADD_AUDIT_COLUMN) {
        var note = auditMaskedText_(detailed.maskedText, detailed.spans);
        values[i][CONFIG.AUDIT_COLUMN - 1] = note;
        if (note !== 'OK') flagged++;
      }
      processed++;
    } catch (err) {
      values[i][CONFIG.MASKED_COLUMN - 1] = 'MASKING_ERROR: ' + err.message;
      maskedBg[i] = ERROR_BACKGROUND;
      if (CONFIG.ADD_AUDIT_COLUMN) values[i][CONFIG.AUDIT_COLUMN - 1] = 'ERROR';
      failed++;
    }
  }

  dataRange.setValues(values);
  sheet.getRange(CONFIG.HEADER_ROW + 1, CONFIG.MASKED_COLUMN, numDataRows, 1)
    .setBackgrounds(maskedBg.map(function (c) { return [c]; }));

  if (CONFIG.ADD_AUDIT_COLUMN && CONFIG.HIGHLIGHT_AUDIT_ISSUES) {
    applyAuditHighlighting_(sheet, CONFIG.AUDIT_COLUMN - 1, CONFIG.HEADER_ROW + 1, numDataRows);
  }

  var summary = 'Processed: ' + processed + '\nSkipped (no URL or already done): ' + skipped + '\nFailed: ' + failed;
  if (CONFIG.ADD_AUDIT_COLUMN) summary += '\nFlagged for review: ' + flagged;
  if (timedOut) {
    SpreadsheetApp.getUi().alert(
      'Stopped after ~5.5 minutes to avoid an Apps Script timeout.\n' + summary +
      '\n\nRun "Extract + mask all rows" again to continue with the remaining rows.'
    );
  } else {
    SpreadsheetApp.getUi().alert('Done.\n' + summary);
  }
}

// =========================================================================
// EXTRACTION — unchanged from the version that was already working; PDFs
// and DOCX are converted through a temporary Google Doc (free OCR on
// scanned PDFs), then deleted. Needs the Drive API advanced service — see
// the file header comment.
// =========================================================================

function extractTextFromDriveLink(url) {
  if (!url) return "";
  try {
    // Extract the File ID from the Google Drive URL
    var match = url.match(/[-\w]{25,}/);
    if (!match) return "Error: Invalid Drive URL.";
    var fileId = match[0];

    var file = DriveApp.getFileById(fileId);
    var mimeType = file.getMimeType();
    var rawText = "";

    if (mimeType === "text/plain") {
      rawText = file.getAs('text/plain').getDataAsString();
    } else if (mimeType === "application/pdf") {
      var blob = file.getBlob();
      var resource = {
        name: file.getName(),
        mimeType: "application/vnd.google-apps.document"
      };
      var tempDoc = Drive.Files.create(resource, blob, { ocr: true });
      var doc = DocumentApp.openById(tempDoc.id);
      rawText = doc.getBody().getText();
      Drive.Files.remove(tempDoc.id);
    } else if (mimeType === "application/vnd.openxmlformats-officedocument.wordprocessingml.document") {
      var blob = file.getBlob();
      var resource = {
        name: "temp",
        mimeType: "application/vnd.google-apps.document"
      };
      var tempDoc = Drive.Files.create(resource, blob);
      var doc = DocumentApp.openById(tempDoc.id);
      rawText = doc.getBody().getText();
      Drive.Files.remove(tempDoc.id);
    } else {
      return "Unsupported file format. Please use PDF, DOCX, or TXT.";
    }
    // No length cap here on purpose: this text is masked in full before
    // anything is written to the sheet. Only the final masked result gets
    // truncated (see truncateForCell_), so a cap here would risk silently
    // dropping the tail of a long resume — and any PII in it — before
    // masking ever sees it.
    return rawText;
  } catch (e) {
    return "Error reading file: " + e.toString();
  }
}

function truncateForCell_(s) {
  if (s.length <= CONFIG.MAX_CELL_CHARS) return s;
  return s.slice(0, CONFIG.MAX_CELL_CHARS - 200) +
    '\n\n[TRUNCATED — masked text exceeded the Google Sheets 50,000-character cell limit]';
}

/** Highlight any audit cell that isn't exactly "OK", via one conditional-format rule. */
function applyAuditHighlighting_(sheet, auditColZeroBased, firstDataRow, numDataRows) {
  var auditColNumber = auditColZeroBased + 1;
  var range = sheet.getRange(firstDataRow, auditColNumber, numDataRows, 1);
  var a1 = range.getA1Notation();

  var rules = sheet.getConditionalFormatRules().filter(function (r) {
    return !r.getRanges().some(function (rr) { return rr.getA1Notation() === a1; });
  });

  var colLetter = columnToLetter_(auditColNumber);
  var formula = '=AND($' + colLetter + firstDataRow + '<>"", $' + colLetter + firstDataRow + '<>"OK")';
  var rule = SpreadsheetApp.newConditionalFormatRule()
    .whenFormulaSatisfied(formula)
    .setBackground('#FCE8E6')
    .setRanges([range])
    .build();

  rules.push(rule);
  sheet.setConditionalFormatRules(rules);
}

function columnToLetter_(column) {
  var letter = '';
  while (column > 0) {
    var rem = (column - 1) % 26;
    letter = String.fromCharCode(65 + rem) + letter;
    column = Math.floor((column - 1) / 26);
  }
  return letter;
}

// =========================================================================
// CORE PIPELINE
// =========================================================================

/**
 * Mask personal information in `text`. All detectors run against the
 * original string and report candidate spans; overlaps are resolved once
 * and applied in a single right-to-left pass, so no detector's output can
 * corrupt another detector's input (unlike a sequential regex-replace
 * cascade).
 */
function maskResumeText(text, candidateName) {
  return maskResumeTextDetailed_(text, candidateName).maskedText;
}

/** Same as maskResumeText, but also returns the spans and header used — needed for the audit pass. */
function maskResumeTextDetailed_(text, candidateName) {
  if (!text || !text.trim()) return { maskedText: '', spans: [], header: { regions: [] } };

  var header = headerBlock_(text);
  var candidates = [];

  candidates = candidates.concat(detectEmails_(text));
  candidates = candidates.concat(detectUrls_(text, header));
  candidates = candidates.concat(detectHandles_(text, header));
  candidates = candidates.concat(detectPhones_(text, header));
  candidates = candidates.concat(detectAddresses_(text, header));
  candidates = candidates.concat(detectPostalCodes_(text, header));
  candidates = candidates.concat(detectGovernmentIds_(text));
  candidates = candidates.concat(detectDatesOfBirth_(text));
  candidates = candidates.concat(detectRelativeNames_(text));
  candidates = candidates.concat(detectNames_(text, header, candidateName, emailLocalparts_(text)));

  var kept = resolveSpans_(candidates);
  var maskedText = applySpans_(text, kept);
  return { maskedText: maskedText, spans: kept, header: header };
}

// =========================================================================
// SPAN MODEL + OVERLAP RESOLUTION
// =========================================================================

// Lower number wins an overlap: a span that is part of an email should be
// reported as EMAIL, not as a PHONE number that happens to sit inside it.
var PRIORITY = {
  SSN: 10, GOV_ID: 15, EMAIL: 20, URL: 30, DATE_OF_BIRTH: 40, PHONE: 50,
  ADDRESS: 60, ZIP_CODE: 70, NAME: 80, HANDLE: 90,
};
var DEFAULT_PRIORITY = 100;

function priorityOf_(label) {
  return PRIORITY.hasOwnProperty(label) ? PRIORITY[label] : DEFAULT_PRIORITY;
}

function spansOverlap_(a, b) {
  return a.start < b.end && b.start < a.end;
}

/** Keep the strongest claim on each region: priority, then length, then position. */
function resolveSpans_(spans) {
  var ordered = spans.slice().sort(function (a, b) {
    var pa = priorityOf_(a.label), pb = priorityOf_(b.label);
    if (pa !== pb) return pa - pb;
    var la = a.end - a.start, lb = b.end - b.start;
    if (la !== lb) return lb - la;
    return a.start - b.start;
  });

  var kept = [];
  for (var i = 0; i < ordered.length; i++) {
    var candidate = ordered[i];
    var winner = null;
    for (var j = 0; j < kept.length; j++) {
      if (spansOverlap_(kept[j], candidate)) { winner = kept[j]; break; }
    }
    if (!winner) kept.push(candidate);
  }
  kept.sort(function (a, b) { return a.start - b.start; });
  return kept;
}

/** Replace each span with `[LABEL]`, right-to-left so earlier offsets stay valid. */
function applySpans_(text, spans) {
  var out = text;
  var sorted = spans.slice().sort(function (a, b) { return b.start - a.start; });
  for (var i = 0; i < sorted.length; i++) {
    var span = sorted[i];
    out = out.slice(0, span.start) + '[' + span.label + ']' + out.slice(span.end);
  }
  return out;
}

// =========================================================================
// REGEX HELPERS
// =========================================================================

/** Global-match a pattern built from a string source, returning match objects with .index. */
function matchAll_(source, flags, text) {
  var f = flags || '';
  if (f.indexOf('g') === -1) f += 'g';
  var re = new RegExp(source, f);
  var out = [];
  var m;
  while ((m = re.exec(text)) !== null) {
    out.push(m);
    if (m[0].length === 0) re.lastIndex++;
  }
  return out;
}

/** Anchor a pattern at an exact position (like Python's re.match(pattern, text, pos)). */
function matchAtPosition_(source, flags, text, pos) {
  var f = flags || '';
  if (f.indexOf('y') === -1) f += 'y';
  var re = new RegExp(source, f);
  re.lastIndex = pos;
  return re.exec(text);
}

function escapeRegExp_(s) {
  return s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
}

/** Span of a capturing group that sits at the very end of its match (no trailing literal after it). */
function trailingGroupSpan_(m, groupIndex) {
  var group = m[groupIndex];
  var end = m.index + m[0].length;
  return [end - group.length, end];
}

function lastNewlineBefore_(text, pos) {
  if (pos <= 0) return -1;
  return text.lastIndexOf('\n', pos - 1);
}

function trimTrailingPunct_(text, start, end) {
  while (end > start && ".,;:!?)]}>'\"".indexOf(text[end - 1]) !== -1) end -= 1;
  return [start, end];
}

function digitGroups_(value) {
  return value.match(/\d+/g) || [];
}

// =========================================================================
// VOCAB — section headings, allowlist, and other shared word lists
// =========================================================================

var SECTION_HEADINGS = new Set([
  'objective', 'summary', 'profile', 'about', 'about me',
  'professional summary', 'career summary', 'executive summary',
  'professional profile', 'career objective',
  'experience', 'work experience', 'professional experience', 'employment',
  'work history', 'employment history', 'career history',
  'education', 'academics', 'qualifications',
  'skills', 'technical skills', 'core competencies', 'competencies',
  'key skills', 'areas of expertise', 'technical expertise', 'core skills',
  'projects', 'personal projects', 'portfolio',
  'certifications', 'certificates', 'licenses', 'awards', 'honors',
  'publications', 'research', 'volunteer', 'volunteering', 'activities',
  'interests', 'hobbies', 'languages', 'references', 'achievements',
  'leadership', 'coursework', 'relevant coursework', 'training',
  // Common on Indian resume/bio-data layouts.
  'personal details', 'personal information', 'personal data', 'bio data',
  'biodata', 'declaration', 'hobbies and interests', 'strengths',
]);

// Tokens that look like personal identifiers but are not. Checked lowercase.
var ALLOWLIST = new Set([
  'node.js', 'nodejs', 'next.js', 'nuxt.js', 'vue.js', 'express.js',
  'socket.io', 'vue.io', 'd3.js', 'three.js', 'react.js', 'backbone.js',
  'asyncio', 'scikit-learn', 'sklearn', 'numpy', 'pandas', 'pytorch',
  'tensorflow', 'keras', 'matplotlib', 'kubernetes', 'docker', 'ansible',
  'data.ai', 'fast.ai', 'arxiv.org', 'github.io', 'readthedocs.io',
  'email', 'e-mail', 'phone', 'tel', 'telephone', 'mobile', 'cell',
  'contact', 'address', 'linkedin', 'github', 'gitlab', 'portfolio',
  'website', 'http', 'https', 'www', 'resume', 'cv', 'curriculum', 'vitae',
  'bachelor', 'master', 'doctor', 'phd', 'ph.d', 'mba', 'bsc', 'msc',
  'b.tech', 'm.tech', 'b.s', 'm.s', 'b.a', 'm.a',
]);

var MONTHS = new Set([
  'jan', 'january', 'feb', 'february', 'mar', 'march', 'apr', 'april',
  'may', 'jun', 'june', 'jul', 'july', 'aug', 'august', 'sep', 'sept',
  'september', 'oct', 'october', 'nov', 'november', 'dec', 'december',
]);

// Very common words, so a short email localpart (mark@, dev@, info@) never
// turns into a document-wide find-and-replace.
var COMMON_WORDS = new Set([
  'mark', 'bill', 'will', 'may', 'june', 'april', 'art', 'grace', 'hope',
  'info', 'admin', 'dev', 'team', 'work', 'jobs', 'hello', 'contact', 'me',
  'my', 'the', 'and', 'for', 'with', 'data', 'lead', 'sales', 'design',
  'test', 'build', 'site', 'web', 'app', 'code', 'user', 'users', 'home',
  'first', 'last', 'name', 'student', 'intern', 'summer', 'senior', 'junior',
]);

var US_STATES = new Set([
  'al', 'ak', 'az', 'ar', 'ca', 'co', 'ct', 'de', 'fl', 'ga', 'hi', 'id',
  'il', 'in', 'ia', 'ks', 'ky', 'la', 'me', 'md', 'ma', 'mi', 'mn', 'ms',
  'mo', 'mt', 'ne', 'nv', 'nh', 'nj', 'nm', 'ny', 'nc', 'nd', 'oh', 'ok',
  'or', 'pa', 'ri', 'sc', 'sd', 'tn', 'tx', 'ut', 'vt', 'va', 'wa', 'wv',
  'wi', 'wy', 'dc',
]);

var PHONE_LABEL = /(?:phone|tel|telephone|mobile|mob|cell|contact|ph|fax|whatsapp)\b\.?\s*[:#]?\s*$/i;
var HEADING_CLEAN_RE = /[^\w\s&/]+/g;

function isSectionHeading_(line) {
  var cleaned = line.replace(HEADING_CLEAN_RE, ' ').trim().toLowerCase();
  cleaned = cleaned.replace(/\s+/g, ' ');
  if (!cleaned || cleaned.length > 40) return false;
  return SECTION_HEADINGS.has(cleaned);
}

// =========================================================================
// CONTACT HEADER — the region where weak signals (a bare phone number, a
// lone surname) are trusted; the same shapes mid-document are almost always
// a metric or a reference, not personal data.
// =========================================================================

var CONTACT_ANCHOR_SOURCE =
  '[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\\.[A-Za-z]{2,}' +
  '|(?:linkedin|github|gitlab)\\.com/[A-Za-z0-9/_-]+' +
  '|\\b(?:phone|mobile|tel|telephone|e-?mail|contact)\\b\\s*[:#|\u2013-]';

// Indian resumes routinely carry a separate "Address" / bio-data block
// further down the page, outside the top contact block. Anchoring on these
// labels lets the (otherwise header-only) locality and PIN-code detectors
// reach it. Kept as a *separate*, narrower-windowed anchor set from the one
// above: a bio-data field sits in a tight label:value block, so a wide
// \u00b16-line window (fine for a sparse top contact block) would otherwise pull
// in an unrelated paragraph sitting just above it.
var CONTACT_ANCHOR_NARROW_SOURCE =
  '\\b(?:permanent\\s+address|current\\s+address|correspondence\\s+address|residential\\s+address|address)\\b\\s*[:#|\u2013-]' +
  "|\\b(?:father'?s?\\s*name|husband'?s?\\s*name|guardian'?s?\\s*name|voter\\s*id|epic|driving\\s*licen[cs]e)\\b\\s*[:#|\u2013-]";

var MAX_EXTRA_REGIONS = 6;

function lineBounds_(text, position, before, after) {
  var start = position;
  for (var i = 0; i < before; i++) {
    var previous = lastNewlineBefore_(text, start);
    if (previous === -1) { start = 0; break; }
    start = previous;
  }
  start = start ? lastNewlineBefore_(text, start) + 1 : 0;

  var end = position;
  for (var j = 0; j < after; j++) {
    var idx = text.indexOf('\n', end + 1);
    if (idx === -1) { end = text.length; break; }
    end = idx;
  }
  return [start, Math.min(end, text.length)];
}

/**
 * The contact-header regions of `text`: from the top down to the first
 * section heading (or `maxLines`, whichever comes first), plus up to
 * MAX_EXTRA_REGIONS windows around contact anchors (an email, a "Phone:"
 * label) that a multi-column or out-of-order PDF extraction placed
 * elsewhere in the text.
 */
function headerBlock_(text, maxLines) {
  maxLines = maxLines || 12;
  var offset = 0;
  var end = text.length;
  var substantive = 0;
  var lines = text.split('\n');
  var broke = false;

  for (var i = 0; i < lines.length; i++) {
    var line = lines[i];
    if (substantive >= maxLines) { end = offset; broke = true; break; }
    if (isSectionHeading_(line)) { end = offset; broke = true; break; }
    if (line.trim().length >= 2) substantive += 1;
    offset += line.length + 1;
  }
  if (!broke) end = Math.min(offset, text.length);

  // A single-line header that swallowed the whole document: cut at the
  // first inline section heading so the block stays a contact block.
  if (end > 400) {
    var headings = Array.from(SECTION_HEADINGS).sort(function (a, b) { return b.length - a.length; });
    var inlineSource = '\\b(' + headings.map(escapeRegExp_).join('|') + ')\\b';
    var m = new RegExp(inlineSource, 'i').exec(text.slice(0, end));
    if (m && m.index > 0) end = m.index;
  }

  var regions = [[0, Math.max(end, 0)]];

  var anchorSets = [
    [CONTACT_ANCHOR_SOURCE, 6, 6],
    [CONTACT_ANCHOR_NARROW_SOURCE, 2, 2],
  ];
  for (var s = 0; s < anchorSets.length; s++) {
    var anchorMatches = matchAll_(anchorSets[s][0], 'gi', text);
    for (var k = 0; k < anchorMatches.length; k++) {
      if (regions.length > MAX_EXTRA_REGIONS) break;
      var am = anchorMatches[k];
      if (am.index < regions[0][1]) continue;
      var region = lineBounds_(text, am.index, anchorSets[s][1], anchorSets[s][2]);
      var overlapsExisting = regions.some(function (existing) {
        return region[0] < existing[1] && existing[0] < region[1];
      });
      if (overlapsExisting) continue;
      regions.push(region);
    }
  }

  regions.sort(function (a, b) { return a[0] - b[0]; });
  return { regions: regions };
}

function inHeader_(position, header) {
  return header.regions.some(function (r) { return r[0] <= position && position < r[1]; });
}

function headerText_(text, header) {
  return header.regions.map(function (r) { return text.slice(r[0], r[1]); }).join('\n');
}

// =========================================================================
// EMAIL
// =========================================================================

var EMAIL_SOURCE = '(?<![\\w.+-])([A-Za-z0-9._%+-]{1,64})@([A-Za-z0-9-]+(?:\\.[A-Za-z0-9-]+)*\\.[A-Za-z]{2,24})(?![\\w-])';

function detectEmails_(text) {
  return matchAll_(EMAIL_SOURCE, 'g', text).map(function (m) {
    return { start: m.index, end: m.index + m[0].length, label: 'EMAIL', text: m[0] };
  });
}

/** Localparts of every email found, used as a name-hint source. */
function emailLocalparts_(text) {
  return matchAll_(EMAIL_SOURCE, 'g', text).map(function (m) { return m[1]; });
}

// =========================================================================
// URLS AND SOCIAL HANDLES
// =========================================================================

var SOCIAL_DOMAINS = [
  'linkedin.com', 'github.com', 'gitlab.com', 'bitbucket.org', 'twitter.com',
  'x.com', 'facebook.com', 'instagram.com', 'medium.com', 'behance.net',
  'dribbble.com', 'stackoverflow.com', 'kaggle.com', 'leetcode.com',
  'hackerrank.com', 'codepen.io', 'youtube.com', 'tiktok.com',
];

var WEB_TLDS = [
  'com', 'org', 'net', 'io', 'co', 'in', 'edu', 'gov', 'me', 'dev', 'app',
  'tech', 'ai', 'uk', 'us', 'ca', 'info', 'biz', 'xyz', 'site', 'online',
];

var URL_SCHEME_SOURCE = 'https?://[^\\s<>"\'\\)\\]]+';
var URL_WWW_SOURCE = '(?<![\\w@.])www\\.[^\\s<>"\'\\)\\]]+';
var URL_SOCIAL_SOURCE = '(?<![\\w@.])(?:' + SOCIAL_DOMAINS.map(escapeRegExp_).join('|') + ')(?:/[^\\s<>"\'\\)\\]]*)?';
var URL_BARE_SOURCE = '(?<![\\w@.])([A-Za-z0-9][A-Za-z0-9-]*(?:\\.[A-Za-z0-9-]+)*\\.(?:' + WEB_TLDS.join('|') + '))(?:/[^\\s<>"\'\\)\\]]*)?(?![\\w-])';

var HANDLE_LABELLED_SOURCE = '\\b(?:linkedin|github|gitlab|twitter|instagram|medium|behance|dribbble|kaggle)\\b\\s*[:\\-|/]?\\s*(?:@\\s*)?([A-Za-z0-9][A-Za-z0-9._-]{2,39})\\b';
var HANDLE_AT_SOURCE = '(?<![\\w@./])@([A-Za-z0-9][A-Za-z0-9._-]{2,30})\\b';

var WRAPPED_URL_TAIL_SOURCE = "[ \\t]*\\n[ \\t]*([A-Za-z0-9._~:/?#@!$&'*+,;=%-]+)";

/**
 * Follow a URL that PDF export wrapped onto the next line (LinkedIn's own
 * export does this: "www.linkedin.com/in/pawan-" then "bhadauria-25980b7"
 * on the next line). A trailing hyphen at the break is the signature of
 * the wrap, so only that case is joined.
 */
function extendWrappedUrl_(text, end) {
  for (var i = 0; i < 4; i++) {
    if (end <= 0 || end >= text.length || text[end - 1] !== '-') break;
    var tail = matchAtPosition_(WRAPPED_URL_TAIL_SOURCE, '', text, end);
    if (!tail) break;
    end = end + tail[0].length;
  }
  return end;
}

function detectUrls_(text, header) {
  var spans = [];
  var sets = [
    [URL_SCHEME_SOURCE, 'gi'],
    [URL_WWW_SOURCE, 'gi'],
    [URL_SOCIAL_SOURCE, 'gi'],
  ];

  for (var s = 0; s < sets.length; s++) {
    var matches = matchAll_(sets[s][0], sets[s][1], text);
    for (var i = 0; i < matches.length; i++) {
      var m = matches[i];
      var bounds = trimTrailingPunct_(text, m.index, extendWrappedUrl_(text, m.index + m[0].length));
      if (bounds[1] > bounds[0]) {
        spans.push({ start: bounds[0], end: bounds[1], label: 'URL', text: text.slice(bounds[0], bounds[1]) });
      }
    }
  }

  // A bare domain (no scheme, not a known social site) is ambiguous — just
  // as likely to be "socket.io" in a skills list. Only trust it in the
  // contact header, and never if allowlisted.
  var bareMatches = matchAll_(URL_BARE_SOURCE, 'gi', text);
  for (var j = 0; j < bareMatches.length; j++) {
    var bm = bareMatches[j];
    var b = trimTrailingPunct_(text, bm.index, bm.index + bm[0].length);
    var candidate = text.slice(b[0], b[1]);
    if (ALLOWLIST.has(candidate.toLowerCase()) || ALLOWLIST.has(bm[1].toLowerCase())) continue;
    if (!inHeader_(b[0], header)) continue;
    spans.push({ start: b[0], end: b[1], label: 'URL', text: candidate, confidence: 0.7 });
  }

  return spans;
}

function detectHandles_(text, header) {
  var spans = [];

  var labelled = matchAll_(HANDLE_LABELLED_SOURCE, 'gi', text);
  for (var i = 0; i < labelled.length; i++) {
    var m = labelled[i];
    var handle = m[1];
    if (ALLOWLIST.has(handle.toLowerCase())) continue;
    var bounds = trailingGroupSpan_(m, 1);
    spans.push({ start: bounds[0], end: bounds[1], label: 'HANDLE', text: handle, confidence: 0.8 });
  }

  var atHandles = matchAll_(HANDLE_AT_SOURCE, 'g', text);
  for (var j = 0; j < atHandles.length; j++) {
    var am = atHandles[j];
    if (!inHeader_(am.index, header)) continue;
    spans.push({ start: am.index, end: am.index + am[0].length, label: 'HANDLE', text: am[0], confidence: 0.8 });
  }

  return spans;
}

// =========================================================================
// PHONE NUMBERS
//
// Governing rule: strong shapes (real telephone punctuation) are masked
// anywhere; weak shapes (a bare run of digits) only with supporting
// context — a "Phone:" label, or sitting inside the contact header. That
// is what keeps quantified resume achievements ("served 50000 users",
// "reduced latency 300 400 5000 ms") from being redacted as phone numbers.
// =========================================================================

// Deliberately no `\s`: a phone number sits on one line, whereas a column
// of figures ("2022\n2006\n2004") does not.
var PHONE_CANDIDATE_SOURCE = '(?<![\\w])(\\+?\\d[\\d \\t().\\-]{5,22}\\d)(?![\\w])';
var PHONE_EXT_SOURCE = '\\s*(?:ext\\.?|x|extension)\\s*[#:]?\\s*\\d{1,6}\\b';

var UNIT_AFTER_RE = /^\s*(?:ms|sec|secs|seconds|min|mins|minutes|hours|hrs|days|weeks|months|years|yrs|%|percent|k|m|mm|bn|users|customers|clients|people|students|employees|records|rows|requests|transactions|units|items|sales|orders|lines|tests|projects|hours)\b/i;
var CURRENCY_BEFORE_RE = /[$€£¥₹]\s*$/;
var YEAR_RANGE_RE = /\b(?:19|20)\d{2}\s*[-–—]\s*(?:19|20)\d{2}\b/;

// An Indian mobile number is always 10 digits starting 6-9 (optionally with
// the "91" country code glued on with no separator). That shape is
// distinctive enough — resumes essentially never produce a stray 10-digit
// run starting 6-9 as a metric — that it's trusted anywhere in the
// document, not just the header, unlike an arbitrary bare digit run.
var INDIAN_MOBILE_BARE_RE = /^(?:91)?[6-9]\d{9}$/;

function isStrongPhoneShape_(value) {
  if (/^\s*\+/.test(value)) return true;
  if (value.indexOf('(') !== -1 && value.indexOf(')') !== -1) return true;
  return /\d[.\-]\d/.test(value);
}

function looksLikeDates_(value, before, after) {
  if (YEAR_RANGE_RE.test(value)) return true;
  var groups = digitGroups_(value);
  var years = groups.filter(function (g) { return g.length === 4 && Number(g) >= 1900 && Number(g) <= 2099; });
  if (years.length >= 2) return true;
  if (groups.length === 1 && groups[0].length === 4 && years.length) return true;
  var wordsBefore = (before.toLowerCase().slice(-20).match(/[a-z]+/g)) || [];
  var wordsAfter = (after.toLowerCase().slice(0, 20).match(/[a-z]+/g)) || [];
  return wordsBefore.concat(wordsAfter).some(function (w) { return MONTHS.has(w); });
}

function detectPhones_(text, header) {
  var spans = [];
  var matches = matchAll_(PHONE_CANDIDATE_SOURCE, 'g', text);

  for (var i = 0; i < matches.length; i++) {
    var m = matches[i];
    var start = m.index;
    var end = m.index + m[0].length;

    if (start > 0 && text[start - 1] === '(' && text.slice(start, end).indexOf(')') !== -1) {
      start -= 1;
    }
    while (end > start && text[end - 1] === ')' && text.slice(start, end).indexOf('(') === -1) {
      end -= 1;
    }

    var raw = text.slice(start, end);

    var ext = matchAtPosition_(PHONE_EXT_SOURCE, 'i', text, end);
    if (ext) {
      end = end + ext[0].length;
      raw = text.slice(start, end);
    }

    var groups = digitGroups_(raw);
    var digitCount = groups.reduce(function (sum, g) { return sum + g.length; }, 0);
    if (digitCount < 7 || digitCount > 15 || groups.length > 6) continue;

    var before = text.slice(Math.max(0, start - 30), start);
    var after = text.slice(end, end + 25);

    if (looksLikeDates_(raw, before, after)) continue;
    if (UNIT_AFTER_RE.test(after) || CURRENCY_BEFORE_RE.test(before)) continue;

    var labelled = PHONE_LABEL.test(before);
    var strong = isStrongPhoneShape_(raw);

    var confidence;
    if (strong || labelled) {
      confidence = strong ? 1.0 : 0.9;
    } else if (inHeader_(start, header)) {
      confidence = 0.75;
    } else if (INDIAN_MOBILE_BARE_RE.test(groups.join(''))) {
      confidence = 0.8;
    } else {
      // A bare run of digits mid-document is a metric far more often than
      // a phone number.
      continue;
    }

    spans.push({ start: start, end: end, label: 'PHONE', text: raw, confidence: confidence });
  }

  return spans;
}

// =========================================================================
// ADDRESSES AND POSTAL CODES
// =========================================================================

var STREET_TYPES = [
  'Street', 'St', 'Avenue', 'Ave', 'Road', 'Rd', 'Drive', 'Dr', 'Lane', 'Ln',
  'Boulevard', 'Blvd', 'Court', 'Ct', 'Place', 'Pl', 'Way', 'Circle', 'Cir',
  'Terrace', 'Ter', 'Parkway', 'Pkwy', 'Highway', 'Hwy', 'Square', 'Sq',
  'Trail', 'Trl', 'Crescent', 'Close', 'Marg', 'Nagar', 'Colony', 'Sector',
];

var ADDRESS_SOURCE =
  '\\b\\d{1,6}[A-Za-z]?[,\\s]+' +                        // house number (Indian addresses often comma it: "221B,")
  "(?:[A-Za-z0-9.'\\-]+[,\\s]+){0,4}" +                  // up to 4 words of street name
  '(?:' + STREET_TYPES.join('|') + ')\\b\\.?' +          // street type
  '(?:\\s*,?\\s*(?:Apt|Apartment|Suite|Ste|Unit|Floor|Flat|#)\\s*[\\w-]{1,10})?' +
  "(?:\\s*,\\s*[A-Za-z][A-Za-z .'\\-]{1,30})?" +         // city
  '(?:\\s*,?\\s*[A-Z]{2}\\b)?' +                         // state
  '(?:\\s+\\d{5}(?:-\\d{4})?)?';                         // zip

var ZIP_SOURCE = '(?<!\\d)(\\d{5}(?:-\\d{4})?)(?!\\d)';
var ZIP_LABEL_RE = /\b(?:zip|postal|post)\s*(?:code)?\s*[:#]?\s*$/i;
var STATE_BEFORE_RE = /\b([A-Za-z]{2})\.?[,\s]+$/;
var PIN_SOURCE = '(?<!\\d)(\\d{6})(?!\\d)';

// Locality words in Indian (and other non-Western) addresses. Each must be
// preceded by a number-ish token ("39th Cross", "8th Block") so ordinary
// prose ("main responsibilities") is not matched.
var LOCALITY_SOURCE =
  '\\b\\d+(?:st|nd|rd|th)?\\s+' +
  '(?:cross|main|block|phase|stage|layout|sector|nagar|colony|marg|extension|' +
  'enclave|vihar|puram|society|chowk|bazaar|residency|floor)\\b' +
  // The same words just as often come *before* the number ("Sector 15",
  // "Phase 2", "Block A") rather than after ("15th Sector") — both orders
  // are common in Indian addresses.
  '|\\b(?:cross|main|block|phase|stage|layout|sector|nagar|colony|extension|' +
  'enclave|vihar|puram|society|chowk|bazaar|residency|floor)\\s+[A-Za-z0-9]{1,4}\\b';

var MAX_ADDRESS_CHARS = 140;

// Two adjacent capitalised words: the signature of a person's name.
var NAME_PAIR_SOURCE = '[A-Z][a-z]+\\s+[A-Z][a-z]+|[A-Z]{2,}\\s+[A-Z]{2,}';

/** Spans on this line that an address must not swallow. */
function blockerPositions_(text, start, end) {
  var blockers = [];
  var window = text.slice(start, end);
  var sets = [
    [EMAIL_SOURCE, 'g'],
    [URL_SCHEME_SOURCE, 'gi'],
    [URL_WWW_SOURCE, 'gi'],
    [URL_SOCIAL_SOURCE, 'gi'],
    [PHONE_CANDIDATE_SOURCE, 'g'],
  ];
  for (var s = 0; s < sets.length; s++) {
    var matches = matchAll_(sets[s][0], sets[s][1], window);
    for (var i = 0; i < matches.length; i++) {
      blockers.push([start + matches[i].index, start + matches[i].index + matches[i][0].length]);
    }
  }
  blockers.sort(function (a, b) { return a[0] - b[0]; });
  return blockers;
}

/** Grow a locality match outward over comma-separated address chunks. */
function localityAddressSpan_(text, mstart, mend) {
  var lineStart = lastNewlineBefore_(text, mstart) + 1;
  var lineEndIdx = text.indexOf('\n', mend);
  var lineEnd = lineEndIdx === -1 ? text.length : lineEndIdx;

  var blockers = blockerPositions_(text, lineStart, lineEnd);
  var leftCandidates = blockers.filter(function (b) { return b[1] <= mstart; }).map(function (b) { return b[1]; });
  var leftBound = leftCandidates.length ? Math.max.apply(null, leftCandidates) : lineStart;
  var rightCandidates = blockers.filter(function (b) { return b[0] >= mend; }).map(function (b) { return b[0]; });
  var rightBound = rightCandidates.length ? Math.min.apply(null, rightCandidates) : lineEnd;

  var commas = [];
  for (var i = leftBound; i < rightBound; i++) if (text[i] === ',') commas.push(i);

  var startCandidates = commas.filter(function (c) { return c < mstart; }).map(function (c) { return c + 1; });
  var start = startCandidates.length ? Math.max.apply(null, startCandidates) : leftBound;
  var endCandidates = commas.filter(function (c) { return c >= mend; });
  var end = endCandidates.length ? Math.min.apply(null, endCandidates) : rightBound;

  // Absorb neighbouring chunks before `start` that still look like address parts.
  var precedingCommas = commas.filter(function (c) { return c < start - 1; }).sort(function (a, b) { return b - a; });
  for (var p = 0; p < precedingCommas.length; p++) {
    var comma = precedingCommas[p];
    var chunkStartCandidates = commas.filter(function (c) { return c < comma; }).map(function (c) { return c + 1; });
    var chunkStart = chunkStartCandidates.length ? Math.max.apply(null, chunkStartCandidates) : leftBound;
    var chunk = text.slice(chunkStart, comma);
    if (chunk.length > 40 || chunk.indexOf('@') !== -1 || !/\d/.test(chunk)) break;

    // Stop at the candidate's name so it is reported as NAME rather than
    // absorbed into the address, but keep whatever follows the name (the
    // flat/house number).
    var nameMatches = matchAll_(NAME_PAIR_SOURCE, 'g', chunk);
    if (nameMatches.length) {
      var lastName = nameMatches[nameMatches.length - 1];
      start = chunkStart + lastName.index + lastName[0].length;
      break;
    }
    start = chunkStart;
  }

  // Absorb neighbouring chunks after `end`.
  var idx = commas.reduce(function (found, c) { return found === -1 && c >= end ? c : found; }, -1);
  while (idx !== -1) {
    var nextGreater = commas.filter(function (c) { return c > idx; });
    var chunkEnd = nextGreater.length ? Math.min.apply(null, nextGreater) : rightBound;
    var afterChunk = text.slice(idx + 1, chunkEnd);
    if (afterChunk.length > 40 || afterChunk.indexOf('@') !== -1 || !/\d/.test(afterChunk)) break;
    end = chunkEnd;
    idx = commas.reduce(function (found, c) { return found === -1 && c >= end ? c : found; }, -1);
  }

  start = Math.max(start, leftBound);
  end = Math.min(end, rightBound);
  while (start < end && ' \t,'.indexOf(text[start]) !== -1) start += 1;
  var trimmed = trimTrailingPunct_(text, start, end);
  start = trimmed[0]; end = trimmed[1];

  if (end - start < 8 || end - start > MAX_ADDRESS_CHARS) return null;
  if (!/\d/.test(text.slice(start, end))) return null;
  return [start, end];
}

function detectAddresses_(text, header) {
  var spans = [];

  var addressMatches = matchAll_(ADDRESS_SOURCE, 'gi', text);
  for (var i = 0; i < addressMatches.length; i++) {
    var m = addressMatches[i];
    if (m[0].indexOf('\n') !== -1) continue;
    var bounds = trimTrailingPunct_(text, m.index, m.index + m[0].length);
    spans.push({ start: bounds[0], end: bounds[1], label: 'ADDRESS', text: text.slice(bounds[0], bounds[1]), confidence: 0.85 });
  }

  // Non-Western street layouts, only inside the contact header.
  var localityMatches = matchAll_(LOCALITY_SOURCE, 'gi', text);
  for (var j = 0; j < localityMatches.length; j++) {
    var lm = localityMatches[j];
    if (!inHeader_(lm.index, header)) continue;
    var addrBounds = localityAddressSpan_(text, lm.index, lm.index + lm[0].length);
    if (!addrBounds) continue;
    spans.push({ start: addrBounds[0], end: addrBounds[1], label: 'ADDRESS', text: text.slice(addrBounds[0], addrBounds[1]), confidence: 0.8 });
  }

  // Multi-page resumes repeat the contact line as a page header, outside
  // the header region. Once an address is identified, mask every occurrence.
  var uniqueAddresses = Array.from(new Set(spans.map(function (s) { return s.text; })));
  for (var k = 0; k < uniqueAddresses.length; k++) {
    var address = uniqueAddresses[k];
    if (address.length < 8) continue;
    var repeats = matchAll_(escapeRegExp_(address), 'g', text);
    for (var r = 0; r < repeats.length; r++) {
      var rm = repeats[r];
      spans.push({ start: rm.index, end: rm.index + rm[0].length, label: 'ADDRESS', text: address, confidence: 0.8 });
    }
  }

  return spans;
}

/** True if the number sits alone on its line, or right after a comma. */
function isIsolatedNumber_(text, start, end) {
  var lineStart = lastNewlineBefore_(text, start) + 1;
  var lineEndIdx = text.indexOf('\n', end);
  var lineEnd = lineEndIdx === -1 ? text.length : lineEndIdx;
  if (text.slice(lineStart, lineEnd).trim() === text.slice(start, end)) return true;
  var before = text.slice(Math.max(lineStart, start - 12), start).replace(/\s+$/, '');
  var lastChar = before.slice(-1);
  // ", 560095" is the US/comma-separated style; "Haryana - 122001" — a
  // dash before the PIN — is at least as common in Indian addresses.
  return lastChar === ',' || lastChar === '-' || lastChar === '–' || lastChar === '—';
}

/**
 * Postal codes only where address context supports it. A bare five-digit
 * number is overwhelmingly a metric ("served 50000 users"), so this
 * requires a preceding US state abbreviation, an explicit ZIP label, or
 * placement inside the contact header.
 */
function detectPostalCodes_(text, header) {
  var spans = [];

  var zipMatches = matchAll_(ZIP_SOURCE, 'g', text);
  for (var i = 0; i < zipMatches.length; i++) {
    var m = zipMatches[i];
    var lineStart = lastNewlineBefore_(text, m.index) + 1;
    var before = text.slice(Math.max(lineStart, m.index - 30), m.index);
    var stateMatch = STATE_BEFORE_RE.exec(before);
    var hasState = !!(stateMatch && US_STATES.has(stateMatch[1].toLowerCase()));
    var hasLabel = ZIP_LABEL_RE.test(before);
    var inContactBlock = inHeader_(m.index, header) && isIsolatedNumber_(text, m.index, m.index + m[0].length);
    if (!(hasState || hasLabel || inContactBlock)) continue;
    spans.push({ start: m.index, end: m.index + m[0].length, label: 'ZIP_CODE', text: m[0], confidence: 0.85 });
  }

  // Indian PIN codes: six digits, labelled anywhere, or standing alone
  // inside a contact block ("Bangalore,\n560020").
  var pinMatches = matchAll_(PIN_SOURCE, 'g', text);
  for (var j = 0; j < pinMatches.length; j++) {
    var pm = pinMatches[j];
    var pLineStart = lastNewlineBefore_(text, pm.index) + 1;
    var pBefore = text.slice(Math.max(pLineStart, pm.index - 30), pm.index);
    var pHasLabel = ZIP_LABEL_RE.test(pBefore);
    var pInContact = inHeader_(pm.index, header) && isIsolatedNumber_(text, pm.index, pm.index + pm[0].length);
    if (!(pHasLabel || pInContact)) continue;
    spans.push({ start: pm.index, end: pm.index + pm[0].length, label: 'ZIP_CODE', text: pm[0], confidence: 0.8 });
  }

  return spans;
}

// =========================================================================
// GOVERNMENT IDS AND DATE OF BIRTH
// =========================================================================

var SSN_SOURCE = '(?<!\\d)\\d{3}-\\d{2}-\\d{4}(?!\\d)';
var SSN_LABELLED_SOURCE = '\\b(?:ssn|social security(?:\\s+number)?)\\b\\s*[:#]?\\s*(\\d{3}[-\\s]?\\d{2}[-\\s]?\\d{4})';
var AADHAAR_SOURCE = '\\b(?:aadhaar|aadhar|uid)\\b\\s*[:#]?\\s*(\\d{4}\\s?\\d{4}\\s?\\d{4})';
var PAN_SOURCE = '\\b(?:pan)\\b\\s*[:#]?\\s*([A-Z]{5}\\d{4}[A-Z])\\b';
var PASSPORT_SOURCE = '\\b(?:passport)(?:\\s*(?:no|number|#))?\\s*[:#]?\\s*([A-Z0-9]{6,10})\\b';

// Voter ID (EPIC number): 3 letters + 7 digits, e.g. "ABC1234567". The
// shape is distinctive enough on its own that only a loose label is
// required, unlike PAN/Aadhaar which stay label-anchored because their
// captured shapes are more easily confused with other codes.
var VOTER_ID_SOURCE = '\\b(?:voter\\s*id(?:\\s*card)?|epic(?:\\s*no)?|election\\s*card)\\b\\s*(?:no\\.?|number|#)?\\s*[:#]?\\s*([A-Z]{3}\\s?[0-9]{7})\\b';

// Driving licence formats vary a lot by Indian state (e.g. "MH1220110012345",
// "MH-12 2011 0012345"), so — unlike Voter ID — this only captures a broad
// alphanumeric token after an explicit label and is validated separately
// (needs at least 4 digits) to avoid grabbing a stray word like "Pending".
var DRIVING_LICENCE_SOURCE = "\\b(?:driving\\s*licen[cs]e|driver'?s?\\s*licen[cs]e|\\bDL\\b)\\s*(?:no\\.?|number|#)?\\s*[:#]?\\s*([A-Z0-9][A-Z0-9\\-\\s]{4,18}[A-Z0-9])\\b";

var DOB_SOURCE =
  '\\b(?:DOB|D\\.O\\.B\\.?|Date of Birth|Birth ?date|Born)\\b\\s*[:\\-]?\\s*' +
  '(?:\\d{1,2}[/\\-.]\\d{1,2}[/\\-.]\\d{2,4}' +
  '|\\d{1,2}\\s+[A-Za-z]{3,9},?\\s+\\d{2,4}' +
  '|[A-Za-z]{3,9}\\s+\\d{1,2},?\\s+\\d{2,4})';

function detectGovernmentIds_(text) {
  var spans = [];

  var ssnMatches = matchAll_(SSN_SOURCE, 'g', text);
  for (var i = 0; i < ssnMatches.length; i++) {
    var m = ssnMatches[i];
    spans.push({ start: m.index, end: m.index + m[0].length, label: 'SSN', text: m[0] });
  }

  var ssnLabelled = matchAll_(SSN_LABELLED_SOURCE, 'gi', text);
  for (var j = 0; j < ssnLabelled.length; j++) {
    var lm = ssnLabelled[j];
    var lb = trailingGroupSpan_(lm, 1);
    spans.push({ start: lb[0], end: lb[1], label: 'SSN', text: lm[1] });
  }

  var idPatterns = [AADHAAR_SOURCE, PAN_SOURCE, PASSPORT_SOURCE, VOTER_ID_SOURCE];
  for (var p = 0; p < idPatterns.length; p++) {
    var idMatches = matchAll_(idPatterns[p], 'gi', text);
    for (var k = 0; k < idMatches.length; k++) {
      var im = idMatches[k];
      var ib = trailingGroupSpan_(im, 1);
      spans.push({ start: ib[0], end: ib[1], label: 'GOV_ID', text: im[1] });
    }
  }

  // Driving licence capture is broad (see comment on DRIVING_LICENCE_SOURCE),
  // so require at least 4 digits in the captured token before trusting it.
  var dlMatches = matchAll_(DRIVING_LICENCE_SOURCE, 'gi', text);
  for (var d = 0; d < dlMatches.length; d++) {
    var dm = dlMatches[d];
    var captured = dm[1];
    var digitCount = (captured.match(/\d/g) || []).length;
    if (digitCount < 4) continue;
    var db = trailingGroupSpan_(dm, 1);
    spans.push({ start: db[0], end: db[1], label: 'GOV_ID', text: captured });
  }

  return spans;
}

function detectDatesOfBirth_(text) {
  return matchAll_(DOB_SOURCE, 'gi', text).map(function (m) {
    return { start: m.index, end: m.index + m[0].length, label: 'DATE_OF_BIRTH', text: m[0] };
  });
}

// --------------------------------------------------------------------------
// Relative names (Indian bio-data-style resumes)
//
// "Father's Name", "Husband's Name" and the "S/O" / "D/O" / "W/O" convention
// still identify the candidate, just indirectly. Masked as NAME like any
// other name — this is a one-off labelled capture, not fed into the
// document-wide name-token search, since it is not the candidate's own name.
// --------------------------------------------------------------------------

var RELATIVE_NAME_SOURCE =
  "\\b(?:father'?s?\\s*name|husband'?s?\\s*name|guardian'?s?\\s*name|" +
  "s\\s*/\\s*o|d\\s*/\\s*o|w\\s*/\\s*o|son\\s+of|daughter\\s+of|wife\\s+of)\\b" +
  "\\s*[:#]?\\s*([A-Za-z][A-Za-z.'-]*(?:[ \\t]+[A-Za-z][A-Za-z.'-]*){0,3})";

function detectRelativeNames_(text) {
  var spans = [];
  var matches = matchAll_(RELATIVE_NAME_SOURCE, 'gi', text);
  for (var i = 0; i < matches.length; i++) {
    var m = matches[i];
    var candidate = m[1];
    if (!candidate || !isPlausibleNameText_(candidate)) continue;
    var bounds = trailingGroupSpan_(m, 1);
    spans.push({ start: bounds[0], end: bounds[1], label: 'NAME', text: candidate, confidence: 0.8 });
  }
  return spans;
}

// =========================================================================
// NAMES
//
// The Python version of this pipeline leans on spaCy NER because it has no
// independent source of truth for who the resume belongs to. Here the
// sheet already carries a verified Candidate Name per row, so that is used
// as the primary signal — every standalone occurrence of each name token
// is masked document-wide — backed by a header-shape heuristic (a
// name-looking line at the very top of the resume) for rows where the
// name column is blank or the resume uses a different spelling.
// =========================================================================

var NAME_WORD_SOURCE = "\\p{L}(?:[\\p{L}''\\-])*";
var NAME_INITIAL_SOURCE = '\\p{L}\\.';
var NAME_LINE_SOURCE = '^\\s*((?:(?:' + NAME_INITIAL_SOURCE + '|' + NAME_WORD_SOURCE + ')[ \\t]+){1,3}' + NAME_WORD_SOURCE + ')\\s*$';
var NAME_LEAD_SOURCE = '^[ \\t]*((?:(?:' + NAME_INITIAL_SOURCE + '|' + NAME_WORD_SOURCE + ')[ \\t]+){1,2}' + NAME_WORD_SOURCE + ')';

function isPlausibleNameText_(value) {
  value = value.trim();
  if (value.length < 3 || value.length > 60) return false;
  if (/\d/.test(value)) return false;
  var words = value.split(/\s+/);
  if (words.length < 1 || words.length > 4) return false;
  if (isSectionHeading_(value)) return false;
  var lowered = value.toLowerCase();
  if (ALLOWLIST.has(lowered)) return false;
  return words.every(function (w) {
    return !ALLOWLIST.has(w.replace(/^['.\-]+|['.\-]+$/g, '').toLowerCase());
  });
}

function shapeSpansInRegion_(text, regionStart, regionEnd) {
  var block = text.slice(regionStart, regionEnd);
  var offset = regionStart;
  var lines = block.split('\n');

  for (var i = 0; i < lines.length; i++) {
    var line = lines[i];
    var stripped = line.trim();
    if (stripped && !isSectionHeading_(line)) {
      var match = new RegExp(NAME_LINE_SOURCE, 'u').exec(line);
      if (match && isPlausibleNameText_(match[1]) && match[1].trim().split(/\s+/).length >= 2) {
        var leadingWs = (line.match(/^\s*/) || [''])[0].length;
        var start = offset + leadingWs;
        return [{ start: start, end: start + match[1].length, label: 'NAME', text: match[1], confidence: 0.7 }];
      }
    }
    offset += line.length + 1;
  }

  // The region collapsed onto one line ("Victor Meza Davis, CA | ..."), so
  // take the leading capitalised words instead.
  var leadMatch = new RegExp(NAME_LEAD_SOURCE, 'u').exec(block);
  if (leadMatch) {
    var candidate = leadMatch[1];
    var words = candidate.trim().split(/\s+/);
    if (words.length >= 2 && isPlausibleNameText_(candidate) && words.every(function (w) { return /^\p{L}/u.test(w); })) {
      var leadWs = (block.match(/^[ \t]*/) || [''])[0].length;
      var leadStart = regionStart + leadWs;
      return [{ start: leadStart, end: leadStart + candidate.length, label: 'NAME', text: candidate, confidence: 0.6 }];
    }
  }

  return [];
}

function headerShapeSpans_(text, header) {
  for (var i = 0; i < header.regions.length; i++) {
    var spans = shapeSpansInRegion_(text, header.regions[i][0], header.regions[i][1]);
    if (spans.length) return spans;
  }
  return [];
}

/** Split a name into maskable tokens, dropping initials and noise words. */
function nameTokens_(value) {
  var tokens = new Set();
  value.split(/[\s,]+/).forEach(function (raw) {
    var token = raw.replace(/^['.\-]+|['.\-]+$/g, '');
    if (token.length < 2 || /\d/.test(token)) return;
    var lowered = token.toLowerCase();
    if (COMMON_WORDS.has(lowered) || ALLOWLIST.has(lowered)) return;
    tokens.add(lowered);
  });
  return tokens;
}

/** Name tokens implied by an email localpart, corroborated by the header text. */
function localpartTokens_(localpart, headerText) {
  var tokens = new Set();
  var parts = localpart.split(/[._\-+0-9]+/).filter(Boolean);
  var headerWords = new Set((headerText.match(/[^\W\d_]{2,}/g) || []).map(function (w) { return w.toLowerCase(); }));

  parts.forEach(function (part) {
    var lowered = part.toLowerCase();
    if (lowered.length >= 3 && !COMMON_WORDS.has(lowered) && !ALLOWLIST.has(lowered) && headerWords.has(lowered)) {
      tokens.add(lowered);
    }
  });

  // "vmeza" = first initial + surname: trust it only if the tail is a word
  // that actually appears in the header.
  parts.forEach(function (part) {
    if (part.length >= 4 && /^[A-Za-z]+$/.test(part)) {
      var tail = part.slice(1).toLowerCase();
      if (tail.length >= 3 && headerWords.has(tail) && !COMMON_WORDS.has(tail)) tokens.add(tail);
    }
  });

  return tokens;
}

/**
 * Mask every standalone occurrence of each confirmed name token.
 *
 * The lookahead excludes `@` (so "menon@email.com" isn't half-matched) but
 * deliberately allows a trailing `.` — unlike the lookbehind. A name is
 * very often the last word of a sentence ("...available from Priya
 * Menon."), and EMAIL/URL spans already win any real overlap with a
 * domain-like "menon.dev" via priority resolution, so there is no upside
 * to leaving a sentence-final name unmasked.
 */
function tokenSpans_(text, tokens) {
  var spans = [];
  tokens.forEach(function (token) {
    var source = '(?<![\\w@.])' + escapeRegExp_(token) + '(?![\\w@])';
    matchAll_(source, 'gi', text).forEach(function (m) {
      spans.push({ start: m.index, end: m.index + m[0].length, label: 'NAME', text: m[0], confidence: 0.75 });
    });
  });
  return spans;
}

function detectNames_(text, header, candidateName, localparts) {
  var spans = [];
  var headerText = headerText_(text, header);

  var shapeSpans = headerShapeSpans_(text, header);
  spans = spans.concat(shapeSpans);

  var tokens = new Set();
  if (candidateName && candidateName.trim()) {
    nameTokens_(candidateName).forEach(function (t) { tokens.add(t); });
  }
  (localparts || []).forEach(function (lp) {
    localpartTokens_(lp, headerText).forEach(function (t) { tokens.add(t); });
  });

  // No ground-truth name and nothing from the email: fall back to the
  // header-shape guess itself so document-wide masking still has a seed.
  if (tokens.size === 0 && shapeSpans.length) {
    nameTokens_(shapeSpans[0].text).forEach(function (t) { tokens.add(t); });
  }

  spans = spans.concat(tokenSpans_(text, tokens));
  return spans;
}

// =========================================================================
// AUDIT — re-scan the OUTPUT for anything that still looks personal
//
// No regex/heuristic masker is ever perfect, so instead of trusting it
// blindly, every row's masked text is scanned a second time and a short
// note is written to the Audit Notes column. "OK" means nothing suspicious
// was found; anything else names the specific thing to double-check by eye
// before the resume goes out. This mirrors resume_masker/audit.py's
// scan_residual + check_coverage in the Python version of this pipeline.
// =========================================================================

var RESIDUAL_SOCIAL_SOURCE = '(?:linkedin\\.com|github\\.com|twitter\\.com)/[A-Za-z0-9/_-]+';
// Single line only, for the same reason the phone detector avoids `\s`: a
// stacked column of years is not an unmasked phone number.
var RESIDUAL_DIGITS_SOURCE = '(?<!\\d)(?:\\d[ \\t.\\-()]?){9,}\\d(?!\\d)';
// Two adjacent capitalised words still sitting in the header: the classic
// unmasked-name signature. Excludes anything right after a placeholder's
// closing bracket, so "[NAME] Something" doesn't self-trigger.
var CAPITALISED_PAIR_SOURCE = "(?<![\\w\\[])([A-Za-z][A-Za-z'\\-]{1,}[ \\t]+[A-Za-z][A-Za-z'\\-]{1,})";

// Job-title, department and org-suffix words that routinely sit right next
// to each other in a resume header ("Senior HR", "Backend Engineer",
// "Mechanical Engineer", "Foobar Pvt Ltd") and would otherwise swamp the
// residual-name check with false positives on every single row. A real
// first/last name essentially never coincides with one of these.
var TITLE_WORDS = new Set([
  'senior', 'junior', 'lead', 'head', 'chief', 'president', 'vice', 'assistant',
  'associate', 'staff', 'principal', 'intern', 'trainee',
  'engineer', 'manager', 'developer', 'designer', 'analyst', 'specialist',
  'executive', 'director', 'officer', 'consultant', 'coordinator',
  'administrator', 'architect', 'scientist', 'technician', 'supervisor',
  'partner', 'founder', 'owner', 'representative', 'agent', 'advisor',
  'business', 'product', 'project', 'program', 'marketing', 'sales',
  'operations', 'finance', 'financial', 'human', 'resources', 'hr',
  'backend', 'frontend', 'fullstack', 'mobile', 'cloud', 'data', 'software',
  'hardware', 'mechanical', 'electrical', 'civil', 'chemical', 'industrial',
  'technical', 'professional', 'quality', 'customer', 'client', 'account',
  'private', 'public', 'limited', 'pvt', 'ltd', 'inc', 'llc', 'llp', 'corp',
  'company', 'group', 'solutions', 'services', 'technologies', 'systems',
  // Bio-data field labels themselves ("Father's Name:", "Driving Licence:")
  // — the label text isn't PII, only the value that follows it.
  "father's", "husband's", "guardian's", 'voter', 'epic', 'driving',
  'licence', 'license', 'permanent', 'current', 'correspondence',
  'residential', 'marital', 'nationality',
]);

// City/state names collide with the same "two capitalised words" shape as a
// person's name ("San Francisco", "New Delhi"). No fixed list is complete —
// this isn't a substitute for a real NER model, which is exactly why the
// Python version of this pipeline leans on spaCy for names — it only cuts
// the single most common source of noise in this heuristic, weighted
// towards Indian metros given that's this tool's focus. Expect occasional
// false positives on other cities/companies; that's an acceptable cost for
// a check whose job is to flag things for a human glance, not to be silent.
var LOCATION_WORDS = new Set([
  'san', 'francisco', 'los', 'angeles', 'new', 'york', 'las', 'vegas',
  'york', 'jersey', 'hong', 'kong', 'san', 'diego', 'san', 'jose',
  'delhi', 'mumbai', 'bangalore', 'bengaluru', 'hyderabad', 'chennai',
  'kolkata', 'pune', 'ahmedabad', 'jaipur', 'lucknow', 'surat', 'kanpur',
  'nagpur', 'indore', 'thane', 'bhopal', 'visakhapatnam', 'patna', 'vadodara',
  'ghaziabad', 'ludhiana', 'agra', 'nashik', 'faridabad', 'meerut', 'rajkot',
  'varanasi', 'srinagar', 'amritsar', 'noida', 'gurgaon', 'gurugram',
  'chandigarh', 'coimbatore', 'kochi', 'mysore', 'mysuru', 'trivandrum',
  'thiruvananthapuram', 'guwahati', 'bhubaneswar', 'dehradun', 'ranchi',
  'jamshedpur', 'raipur', 'jodhpur', 'madurai', 'nashik',
  'karnataka', 'maharashtra', 'telangana', 'tamil', 'nadu', 'kerala',
  'gujarat', 'rajasthan', 'punjab', 'haryana', 'bihar', 'odisha', 'assam',
  'jharkhand', 'chhattisgarh', 'uttarakhand', 'goa', 'manipur', 'tripura',
  'nagaland', 'meghalaya', 'mizoram', 'sikkim', 'pradesh', 'bengal',
]);

function auditMaskedText_(maskedText, spans) {
  var counts = {};
  spans.forEach(function (s) { counts[s.label] = (counts[s.label] || 0) + 1; });
  var issues = [];

  if (!counts.NAME) {
    issues.push('CRITICAL: no name was masked — verify manually.');
  }
  if (!counts.EMAIL && !counts.PHONE) {
    issues.push('WARNING: no email or phone was masked — check the contact block extracted correctly.');
  }

  var residualEmail = matchAll_(EMAIL_SOURCE, 'g', maskedText);
  if (residualEmail.length) {
    issues.push('CRITICAL: an email address survived masking ("' + residualEmail[0][0] + '").');
  }

  var residualSocial = matchAll_(RESIDUAL_SOCIAL_SOURCE, 'gi', maskedText);
  if (residualSocial.length) {
    issues.push('CRITICAL: a social profile URL survived masking ("' + residualSocial[0][0] + '").');
  }

  var residualDigits = matchAll_(RESIDUAL_DIGITS_SOURCE, 'g', maskedText);
  for (var i = 0; i < residualDigits.length; i++) {
    var m = residualDigits[i];
    var digits = m[0].replace(/\D/g, '');
    if (digits.length < 10 || digits.length > 15) continue;
    var after = maskedText.slice(m.index + m[0].length, m.index + m[0].length + 25);
    if (UNIT_AFTER_RE.test(after)) continue;
    issues.push('WARNING: a long digit sequence survived masking, check it is not a phone number ("' + m[0].trim() + '").');
    break;
  }

  // Only worth checking at all if masking did find *a* name somewhere —
  // if it found none, "no name was masked" above already covers it, and
  // this check's false-positive rate (job titles, company names) isn't
  // worth paying twice.
  if (counts.NAME) {
    var maskedHeader = headerBlock_(maskedText);
    var headText = headerText_(maskedText, maskedHeader);
    var pairMatches = matchAll_(CAPITALISED_PAIR_SOURCE, 'g', headText);
    for (var j = 0; j < pairMatches.length; j++) {
      var phrase = pairMatches[j][1];
      var words = phrase.split(/\s+/);
      if (!words.every(function (w) { return /^[A-Z]/.test(w); })) continue;
      if (SECTION_HEADINGS.has(phrase.toLowerCase())) continue;
      if (words.some(function (w) {
        var lw = w.toLowerCase();
        return ALLOWLIST.has(lw) || MONTHS.has(lw) || TITLE_WORDS.has(lw) || SECTION_HEADINGS.has(lw) ||
          COMMON_WORDS.has(lw) || LOCATION_WORDS.has(lw);
      })) continue;
      issues.push('WARNING: a capitalised name-like phrase remains in the header ("' + phrase + '").');
      break;
    }
  }

  return issues.length ? issues.join(' | ') : 'OK';
}
