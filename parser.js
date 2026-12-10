// Shared parser for the Time/Section/Say/On screen/Cut as a short/Words
// spreadsheet shape, used for both xlsx-sheet rows and pasted TSV text.

function parseTimeToSeconds(str) {
  const parts = String(str).trim().split(':').map((p) => parseInt(p, 10));
  if (parts.some((n) => Number.isNaN(n))) return null;
  if (parts.length === 2) return parts[0] * 60 + parts[1];
  if (parts.length === 3) return parts[0] * 3600 + parts[1] * 60 + parts[2];
  return null;
}

function parseTimeRange(str) {
  const s = String(str).trim().replace(/[‒-―−]/g, '-'); // normalize en/em dashes to '-'
  const dashIndex = s.indexOf('-');
  if (dashIndex === -1) return null;
  const startSec = parseTimeToSeconds(s.slice(0, dashIndex));
  const endSec = parseTimeToSeconds(s.slice(dashIndex + 1));
  if (startSec === null || endSec === null) return null;
  return { startSec, endSec };
}

function normalizeHeader(cell) {
  return String(cell || '').trim().toLowerCase();
}

// rows: array of arrays (strings), as from XLSX.utils.sheet_to_json(ws, {header:1})
// or from splitting pasted text on newlines/tabs.
// Returns { blocks, error }. blocks: [{ startSec, endSec, section, text }]
function countWords(text) {
  const trimmed = String(text || '').trim();
  if (!trimmed) return 0;
  return trimmed.split(/\s+/).length;
}

function parseScriptRows(rows) {
  let headerRowIndex = -1;
  let timeCol = -1, sectionCol = -1, sayCol = -1, wordsCol = -1;

  for (let r = 0; r < rows.length; r++) {
    const row = rows[r] || [];
    const normalized = row.map(normalizeHeader);
    const tIdx = normalized.indexOf('time');
    const sIdx = normalized.indexOf('say');
    if (tIdx !== -1 && sIdx !== -1) {
      headerRowIndex = r;
      timeCol = tIdx;
      sayCol = sIdx;
      sectionCol = normalized.indexOf('section');
      wordsCol = normalized.indexOf('words');
      break;
    }
  }

  if (headerRowIndex === -1) {
    return { blocks: [], error: "Couldn't find a header row with both 'Time' and 'Say' columns." };
  }

  const blocks = [];
  for (let r = headerRowIndex + 1; r < rows.length; r++) {
    const row = rows[r] || [];
    const isBlank = row.every((c) => String(c || '').trim() === '');
    if (isBlank) break;

    const timeCell = row[timeCol];
    const sayCell = row[sayCol];
    const range = parseTimeRange(timeCell);

    // Stop at summary rows (e.g. "Total spoken words") which won't have a valid time range
    if (!range) break;
    if (!sayCell || String(sayCell).trim() === '') continue;

    const text = String(sayCell).trim();
    const wordsCellVal = wordsCol !== -1 ? parseInt(row[wordsCol], 10) : NaN;
    const words = Number.isFinite(wordsCellVal) && wordsCellVal > 0 ? wordsCellVal : countWords(text);

    blocks.push({
      originalStartSec: range.startSec,
      originalEndSec: range.endSec,
      startSec: range.startSec,
      endSec: range.endSec,
      section: sectionCol !== -1 ? String(row[sectionCol] || '').trim() : '',
      text,
      words
    });
  }

  if (blocks.length === 0) {
    return { blocks: [], error: 'Found the header row, but no script lines after it.' };
  }

  return { blocks, error: null };
}

// Recomputes each block's start/end time from its word count at a fixed
// reading pace, instead of trusting the spreadsheet's (often rounded)
// Time column — gives scroll pacing matched to how fast the user actually talks.
function applyWpmPacing(blocks, wpm) {
  let cursor = 0;
  return blocks.map((b) => {
    const durationSec = (b.words / wpm) * 60;
    const paced = {
      ...b,
      startSec: cursor,
      endSec: cursor + durationSec
    };
    cursor += durationSec;
    return paced;
  });
}

// Parses pasted clipboard text (TSV, as Excel/Sheets copy produces) into rows.
function pastedTextToRows(text) {
  return text
    .split(/\r\n|\r|\n/)
    .filter((line) => line.length > 0)
    .map((line) => line.split('\t'));
}
