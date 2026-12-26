(function () {
  'use strict';

  var $ = function (id) { return document.getElementById(id); };

  var SAMPLE = [
    'customer_id,zip,phone,invoice_no,opened_on,amount,notes',
    '00123,01234,+1 (415) 555-0134,1000000000000000123,2026-01-05,1240.50,"Called twice, no answer"',
    '00871,02139,+1 (617) 555-0199,1000000000000000444,2026-01-06,89.00,',
    '00042,30301,+1 (303) 555-0110,1000000000000000781,2026-01-07,3120.75,"Left a note with reception"',
    '00518,94107,+1 (415) 555-0177,1000000000000000927,2026-01-08,540.00,"Wants the invoice as a PDF"'
  ].join('\n');

  var state = {
    rows: [],
    columns: [],
    fileName: 'data.csv',
    mode: 'excel-us'
  };

  function load(text, name) {
    var parsed;
    try {
      parsed = EXCELPROOF.parseCSV(text);
    } catch (err) {
      alert('That file could not be read as CSV.');
      return;
    }
    if (!parsed.rows.length || parsed.rows[0].length < 1) {
      alert('That file is empty.');
      return;
    }
    state.rows = parsed.rows;
    state.columns = EXCELPROOF.analyseColumns(parsed.rows);
    if (name) state.fileName = name;
    $('options').classList.remove('hidden');
    $('result').classList.remove('hidden');
    renderColumns();
    renderOutput();
    $('options').scrollIntoView({ behavior: 'smooth', block: 'start' });
  }

  function renderColumns() {
    var table = $('cols');
    var html = '<tr><th style="width:38px">Keep</th><th>Column</th><th>What Excel would do</th></tr>';
    state.columns.forEach(function (col) {
      var reasons = col.reasons.length
        ? col.reasons.map(function (r) { return '<span class="tag on">' + escapeHtml(r) + '</span>'; }).join('')
        : '<span class="tag">nothing to fix</span>';
      var detail = col.affected
        ? '<div class="small muted" style="margin-top:4px">' + col.affected + ' of ' + col.filled + ' filled cells</div>'
        : '';
      html += '<tr>' +
        '<td><input type="checkbox" data-col="' + col.index + '"' + (col.protect ? ' checked' : '') + '></td>' +
        '<td class="mono">' + escapeHtml(col.name) + '</td>' +
        '<td>' + reasons + detail + '</td>' +
        '</tr>';
    });
    table.innerHTML = html;
    table.querySelectorAll('input[type=checkbox]').forEach(function (box) {
      box.addEventListener('change', function () {
        var index = Number(box.getAttribute('data-col'));
        state.columns[index].protect = box.checked;
        renderOutput();
      });
    });
  }

  function modeNote() {
    if (state.mode === 'excel-eu') {
      return 'Semicolon between fields and a byte order mark at the front, which is what Excel expects on a machine set to a European locale.';
    }
    if (state.mode === 'plain') {
      return 'The file is written back as it came in, with proper quoting only. Nothing is wrapped.';
    }
    return 'Comma between fields and a byte order mark at the front, so accented letters stay readable in Excel.';
  }

  function renderOutput() {
    var plan = EXCELPROOF.planFor(state.columns, state.mode);
    var text = EXCELPROOF.buildCSV(state.rows, plan);
    var summary = EXCELPROOF.summarise(state.rows, state.columns, state.mode);
    state.output = text;

    $('mode-note').textContent = modeNote();
    $('summary').innerHTML = '<strong class="count">' + summary.rows + '</strong> rows, ' +
      '<strong class="count">' + summary.columns + '</strong> columns. ' +
      (summary.protectedCells
        ? '<strong class="count">' + summary.protectedCells + '</strong> cells in ' + summary.columnsTouched + ' columns are written as text so Excel leaves them alone.'
        : 'Nothing is wrapped, so this file opens exactly as written.');

    var head = state.rows[0] || [];
    var html = '<tr>' + head.map(function (h) { return '<th>' + escapeHtml(h) + '</th>'; }).join('') + '</tr>';
    var limit = Math.min(state.rows.length, 7);
    for (var r = 1; r < limit; r++) {
      html += '<tr>' + state.rows[r].map(function (cell, c) {
        var protectedCell = plan.protect[c] && String(cell) !== '';
        return '<td class="mono"' + (protectedCell ? ' style="color:#0b5d56"' : '') + '>' + escapeHtml(cell) + '</td>';
      }).join('') + '</tr>';
    }
    $('preview').innerHTML = html;
  }

  function downloadName() {
    var base = state.fileName.replace(/\.(csv|txt)$/i, '');
    return base + (state.mode === 'plain' ? '-plain.csv' : '-excel.csv');
  }

  function save() {
    if (!state.output) return;
    var blob = new Blob([state.output], { type: 'text/csv;charset=utf-8' });
    var url = URL.createObjectURL(blob);
    var a = document.createElement('a');
    a.href = url;
    a.download = downloadName();
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    setTimeout(function () { URL.revokeObjectURL(url); }, 2000);
  }

  function escapeHtml(value) {
    return String(value == null ? '' : value)
      .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;');
  }

  function readFile(file) {
    readFileText(file, function (text, encoding) {
      showEncoding(encoding);
      load(text, file.name);
    });
  }

  $('drop').addEventListener('click', function () { $('file').click(); });
  $('drop').addEventListener('dragover', function (e) {
    e.preventDefault();
    $('drop').classList.add('hot');
  });
  $('drop').addEventListener('dragleave', function () { $('drop').classList.remove('hot'); });
  $('drop').addEventListener('drop', function (e) {
    e.preventDefault();
    $('drop').classList.remove('hot');
    if (e.dataTransfer.files && e.dataTransfer.files[0]) readFile(e.dataTransfer.files[0]);
  });
  // Reads a file as text. UTF-8 first, and only when the bytes are not valid UTF-8 does it
  // fall back: Windows-1256 when the high bytes look Arabic, Windows-1252 otherwise.
  // Reads a file as text. The sniffing lives in core.js so it can be tested: UTF-8
  // first, then the UTF-16 byte order marks Excel writes, then the code-page guess.
  function readFileText(file, done) {
    var reader = new FileReader();
    reader.onload = function () {
      var result = EXCELPROOF.decodeBytes(new Uint8Array(reader.result));
      done(result.text, result.encoding);
    };
    reader.readAsArrayBuffer(file);
  }

  function showEncoding(encoding) {
    var note = $('encoding-note');
    if (!note) return;
    if (encoding === 'utf-8') {
      note.textContent = '';
      note.classList.add('hidden');
      return;
    }
    note.textContent = 'Read as ' + encoding + '. If the text looks wrong, save the file as CSV UTF-8 and load it again.';
    note.classList.remove('hidden');
  }

  $('file').addEventListener('change', function () {
    if (this.files && this.files[0]) readFile(this.files[0]);
  });
  $('sample').addEventListener('click', function () {
    load(SAMPLE, 'sample-orders.csv');
  });
  $('paste-toggle').addEventListener('click', function () {
    $('paste-wrap').classList.toggle('hidden');
  });
  $('paste-go').addEventListener('click', function () {
    var text = $('paste').value;
    if (!text.trim()) return;
    load(text, 'pasted.csv');
  });
  $('mode').addEventListener('change', function () {
    state.mode = this.value;
    if (state.rows.length) renderOutput();
  });
  $('download').addEventListener('click', save);
  $('reset').addEventListener('click', function () {
    state.rows = [];
    state.columns = [];
    state.output = null;
    $('options').classList.add('hidden');
    $('result').classList.add('hidden');
    $('paste').value = '';
    $('file').value = '';
    window.scrollTo({ top: 0, behavior: 'smooth' });
  });
})();
