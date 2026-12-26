/* Reading and writing CSV the way Excel actually behaves. */
(function (root, factory) {
  if (typeof module === 'object' && module.exports) module.exports = factory();
  else root.EXCELPROOF = factory();
})(typeof self !== 'undefined' ? self : this, function () {
  'use strict';

  function detectDelimiter(text) {
    var firstLine = String(text).split(/\r?\n/)[0] || '';
    var candidates = [',', ';', '\t', '|'];
    var best = ',', bestCount = -1;
    for (var i = 0; i < candidates.length; i++) {
      var c = candidates[i], n = 0, inQuotes = false;
      for (var j = 0; j < firstLine.length; j++) {
        var ch = firstLine[j];
        if (ch === '"') inQuotes = !inQuotes;
        else if (ch === c && !inQuotes) n++;
      }
      if (n > bestCount) { bestCount = n; best = c; }
    }
    return bestCount > 0 ? best : ',';
  }

  function parseCSV(text, delimiter) {
    text = String(text == null ? '' : text).replace(/^\uFEFF/, '');
    delimiter = delimiter || detectDelimiter(text);
    var rows = [], row = [], field = '', inQuotes = false, i = 0;
    while (i < text.length) {
      var ch = text[i];
      if (inQuotes) {
        if (ch === '"') {
          if (text[i + 1] === '"') { field += '"'; i += 2; continue; }
          inQuotes = false; i++; continue;
        }
        field += ch; i++; continue;
      }
      // A quote only opens a quoted field at the start of that field.
      if (ch === '"' && field === '') { inQuotes = true; i++; continue; }
      if (ch === '"') { field += ch; i++; continue; }
      if (ch === delimiter) { row.push(field); field = ''; i++; continue; }
      if (ch === '\r') { i++; continue; }
      if (ch === '\n') { row.push(field); rows.push(row); row = []; field = ''; i++; continue; }
      field += ch; i++;
    }
    if (field !== '' || row.length) { row.push(field); rows.push(row); }
    return { rows: rows, delimiter: delimiter };
  }

  // Why Excel changes a value when it opens a plain CSV.
  function inspectValue(value) {
    var s = String(value == null ? '' : value);
    var reasons = [];
    if (s === '') return reasons;
    if (s !== s.trim()) reasons.push('stray spaces');
    var plainNumber = /^[+-]?\d+(\.\d+)?$/.test(s);
    if (!plainNumber && /^[=@]/.test(s)) reasons.push('starts like a formula');
    if (!plainNumber && /^[+-]/.test(s)) reasons.push('starts like a formula');
    if (/^0\d+$/.test(s)) reasons.push('leading zero');
    if (/^\d{15,}$/.test(s)) reasons.push('more digits than Excel keeps');
    if (/^\d+(\.\d+)?[eE][+-]?\d+$/.test(s)) reasons.push('already in scientific notation');
    var dateShaped = /^\d{1,2}[\/.\-]\d{1,2}[\/.\-]\d{2,4}$/.test(s);
    var isoShaped = /^\d{4}-\d{2}-\d{2}([T ].*)?$/.test(s);
    if (dateShaped) reasons.push('looks like a date');
    if (isoShaped) reasons.push('ISO date or timestamp');
    var digits = (s.match(/\d/g) || []).length;
    var phoneChars = /^[+]?[\d\s().\-]+$/.test(s);
    var separators = /[ ()\-]/.test(s.replace(/^\+/, ''));
    var phoneShaped = phoneChars && !dateShaped && !isoShaped &&
      (s.charAt(0) === '+' || (separators && digits >= 7) || (!separators && digits >= 10 && digits <= 13));
    if (phoneShaped) reasons.push('looks like a phone number');
    if (/^\d{1,2}:\d{2}(:\d{2})?$/.test(s)) reasons.push('looks like a time');
    return reasons;
  }

  // Per column: what would go wrong, how many cells, and what to do about it.
  function analyseColumns(rows) {
    if (!rows || !rows.length) return [];
    var width = 0;
    for (var r = 0; r < rows.length; r++) width = Math.max(width, rows[r].length);
    var columns = [];
    for (var c = 0; c < width; c++) {
      var counts = {}, affected = 0, filled = 0;
      for (var i = 1; i < rows.length; i++) {
        var v = rows[i][c] == null ? '' : String(rows[i][c]);
        if (v === '') continue;
        filled++;
        var reasons = inspectValue(v);
        if (reasons.length) affected++;
        for (var k = 0; k < reasons.length; k++) {
          counts[reasons[k]] = (counts[reasons[k]] || 0) + 1;
        }
      }
      var reasonsList = Object.keys(counts).sort(function (a, b) { return counts[b] - counts[a]; });
      columns.push({
        index: c,
        name: rows[0][c] == null ? 'column ' + (c + 1) : String(rows[0][c]),
        filled: filled,
        affected: affected,
        reasons: reasonsList,
        counts: counts,
        protect: affected > 0
      });
    }
    return columns;
  }

  function quoteField(value, delimiter) {
    var s = String(value == null ? '' : value);
    if (s === '') return '';
    var needsQuotes = s.indexOf(delimiter) >= 0 || /["\r\n]/.test(s) || s !== s.trim();
    return needsQuotes ? '"' + s.replace(/"/g, '""') + '"' : s;
  }

  // ="0123" is the one thing Excel reads back as exactly that text.
  function protectField(value) {
    return '="' + String(value == null ? '' : value).replace(/"/g, '""') + '"';
  }

  function unprotectField(value) {
    var s = String(value == null ? '' : value);
    var m = s.match(/^="([\s\S]*)"$/);
    return m ? m[1].replace(/""/g, '"') : s;
  }

  function buildCSV(rows, options) {
    options = options || {};
    var delimiter = options.delimiter || ',';
    var protect = options.protect || {};
    var bom = options.bom !== false;
    var out = [];
    for (var r = 0; r < rows.length; r++) {
      var cells = [];
      for (var c = 0; c < rows[r].length; c++) {
        var value = rows[r][c];
        if (r > 0 && protect[c]) cells.push(protectField(value));
        else cells.push(quoteField(value, delimiter));
      }
      out.push(cells.join(delimiter));
    }
    return (bom ? '\uFEFF' : '') + out.join('\r\n') + '\r\n';
  }

  function planFor(columns, mode) {
    // mode: 'excel-us' | 'excel-eu' | 'plain'
    var protect = {};
    if (mode !== 'plain') {
      for (var i = 0; i < columns.length; i++) {
        if (columns[i].protect) protect[columns[i].index] = true;
      }
    }
    return {
      delimiter: mode === 'excel-eu' ? ';' : ',',
      bom: mode !== 'plain',
      protect: protect
    };
  }

  function summarise(rows, columns, mode) {
    var plan = planFor(columns, mode);
    var protectedCells = 0;
    for (var c in plan.protect) {
      if (!Object.prototype.hasOwnProperty.call(plan.protect, c)) continue;
      for (var r = 1; r < rows.length; r++) {
        if (String(rows[r][c] == null ? '' : rows[r][c]) !== '') protectedCells++;
      }
    }
    var columnsTouched = Object.keys(plan.protect).length;
    return {
      rows: Math.max(0, rows.length - 1),
      columns: columns.length,
      protectedCells: protectedCells,
      columnsTouched: columnsTouched,
      delimiter: plan.delimiter
    };
  }

    // Reading the bytes of a file the person dropped in. UTF-8 first, then the two byte order
  // marks that mean UTF-16 - which is what Excel's "Unicode Text" export writes, and the export
  // Arabic speakers reach for because it is the one that keeps Arabic intact. Without this the
  // UTF-16 file falls through to the code-page guess and every character arrives as garbage.
  // Scores a decoding: Arabic letters and ordinary printable text count in its favour,
  // control characters and replacement characters count hard against it.
  function badness(text) {
    var bad = 0, good = 0, n = text.length;
    for (var i = 0; i < n; i++) {
      var c = text.charCodeAt(i);
      if (c === 0 || (c < 0x20 && c !== 9 && c !== 10 && c !== 13) || c === 0xFFFD) { bad++; continue; }
      if (c < 0x7F) { good++; continue; }
      if ((c >= 0x0600 && c <= 0x06FF) || (c >= 0xFB50 && c <= 0xFEFF)) { good += 2; continue; }
      if ((c >= 0x00A0 && c <= 0x024F) || (c >= 0x2000 && c <= 0x206F) || (c >= 0x0600 && c <= 0x065F)) { good++; continue; }
      if (c === 0x20AC || c === 0x2018 || c === 0x2019 || c === 0x201C || c === 0x201D || c === 0x2013 || c === 0x2014) { good++; continue; }
      // Anything else - CJK, Hangul, private use, symbols - is what a single-byte Arabic file
      // turns into when it is read as UTF-16, so it counts against the reading.
      bad += 2;
    }
    return { bad: bad, score: good - bad * 4 };
  }

  function decodeBytes(bytes) {
    var b = bytes || new Uint8Array(0);
    if (!b.length) return { text: '', encoding: 'utf-8' };
    if (b.length >= 2 && b[0] === 0xFF && b[1] === 0xFE) {
      return { text: new TextDecoder('utf-16le').decode(b.subarray(2)), encoding: 'utf-16le' };
    }
    if (b.length >= 2 && b[0] === 0xFE && b[1] === 0xFF) {
      return { text: new TextDecoder('utf-16be').decode(b.subarray(2)), encoding: 'utf-16be' };
    }
    // No byte order mark. Excel and several ERP exports write UTF-16 without one, and an
    // Arabic file in that shape is mostly ASCII bytes in the low position plus 0x06 in the
    // high one, so a NUL count alone does not catch it and UTF-8 "succeeds" on the noise.
    // Decode every plausible way and keep the one with the fewest control characters.
    var evenNul = 0, oddNul = 0, pairs = 0;
    for (var i = 0; i + 1 < b.length; i += 2) {
      pairs++;
      if (b[i] === 0) evenNul++;
      if (b[i + 1] === 0) oddNul++;
    }
    if (pairs > 4 && oddNul > pairs * 0.6) return { text: new TextDecoder('utf-16le').decode(b), encoding: 'utf-16le' };
    if (pairs > 4 && evenNul > pairs * 0.6) return { text: new TextDecoder('utf-16be').decode(b), encoding: 'utf-16be' };

    var candidates = [];
    if (pairs > 4 && b.length % 2 === 0) {
      try {
        var le = new TextDecoder('utf-16le').decode(b);
        var sl = badness(le);
        candidates.push({ encoding: 'utf-16le', text: le, bad: sl.bad, score: sl.score });
      } catch (error) { /* ignore */ }
      try {
        var be = new TextDecoder('utf-16be').decode(b);
        var sb = badness(be);
        candidates.push({ encoding: 'utf-16be', text: be, bad: sb.bad, score: sb.score });
      } catch (error) { /* ignore */ }
    }
    var utf8 = null;
    try {
      var u = new TextDecoder('utf-8', { fatal: true }).decode(b);
      var su = badness(u);
      utf8 = { encoding: 'utf-8', text: u, bad: su.bad, score: su.score };
    } catch (error) { /* not UTF-8 */ }
    if (utf8) candidates.push(utf8);

    if (candidates.length) {
      var best = candidates[0];
      for (var k = 1; k < candidates.length; k++) {
        // A UTF-16 reading wins only if it scores strictly better, so ordinary UTF-8 text
        // that happens to be even-length is never pulled into UTF-16 by a tie.
        if (candidates[k].score > best.score) best = candidates[k];
      }
      if (best.bad === 0 || best.encoding === 'utf-8') return { text: best.text, encoding: best.encoding };
      // every reading has control characters: fall through to the legacy single-byte path
    }
    var high = 0, run = 0, longestRun = 0;
    for (var j = 0; j < b.length; j++) {
      if (b[j] < 0x80) { run = 0; continue; }
      high++;
      run++;
      if (run > longestRun) longestRun = run;
    }
    var encoding = high && longestRun >= 2 ? 'windows-1256' : 'windows-1252';
    return { text: new TextDecoder(encoding).decode(b), encoding: encoding };
  }

return {
    detectDelimiter: detectDelimiter,
    parseCSV: parseCSV,
    inspectValue: inspectValue,
    analyseColumns: analyseColumns,
    quoteField: quoteField,
    protectField: protectField,
    unprotectField: unprotectField,
    buildCSV: buildCSV,
    planFor: planFor,
    summarise: summarise,
    decodeBytes: decodeBytes
  };
});
