// ==========================================
// CSV PARSING (PapaParse, chunked, in a Web Worker when available)
// ==========================================
(function (SC) {
  'use strict';

  var CHUNK_SIZE_BYTES = 2 * 1024 * 1024;

  // ==========================================
  // CORE PARSER
  // ==========================================
  function runParser(text, useWorker, shouldCancel) {
    return new Promise(function (resolve, reject) {
      var rows = [];
      var maxColumns = 0;
      var fatalError = '';
      var cancelled = false;
      var settled = false;

      function finish(value) {
        if (settled) return;
        settled = true;
        resolve(value);
      }

      Papa.parse(text, {
        delimiter: '',
        skipEmptyLines: 'greedy',
        worker: useWorker,
        chunkSize: CHUNK_SIZE_BYTES,
        chunk: function (results, parser) {
          if (shouldCancel && shouldCancel()) {
            cancelled = true;
            parser.abort();
            return;
          }
          for (var e = 0; e < results.errors.length; e += 1) {
            if (results.errors[e].code === 'MissingQuotes') {
              fatalError = 'Malformed CSV: a quoted value is never closed. Check for a missing closing quotation mark.';
              parser.abort();
              return;
            }
          }
          for (var i = 0; i < results.data.length; i += 1) {
            var row = results.data[i];
            rows.push(row);
            if (row.length > maxColumns) maxColumns = row.length;
          }
        },
        complete: function () {
          finish({ rows: rows, maxColumns: maxColumns, fatalError: fatalError, cancelled: cancelled });
        },
        error: function (err) {
          if (!settled) {
            settled = true;
            reject(err instanceof Error ? err : new Error(String(err)));
          }
        },
      });
    });
  }

  function readFileText(file) {
    if (typeof file.text === 'function') return file.text();
    return new Promise(function (resolve, reject) {
      var reader = new FileReader();
      reader.onload = function () { resolve(reader.result); };
      reader.onerror = function () { reject(reader.error); };
      reader.readAsText(file);
    });
  }

  // ==========================================
  // PUBLIC API
  // ==========================================
  /** Resolves with { rows, rowCount, columnCount, warnings } or { cancelled: true }. Rejects with a readable Error. */
  SC.parseCSV = async function (input, options) {
    var shouldCancel = options && options.shouldCancel;
    var text;
    try {
      text = typeof input === 'string' ? input : await readFileText(input);
    } catch (err) {
      throw new Error('The file could not be read. It may be too large for available browser memory, or it is no longer accessible.');
    }

    var warnings = [];
    if (text.indexOf('�') !== -1) {
      warnings.push('Some characters could not be decoded as UTF-8 and may appear as �. Re-save the CSV as UTF-8.');
    }

    var outcome;
    try {
      var canUseWorker = typeof Worker !== 'undefined' && typeof URL !== 'undefined' && typeof URL.createObjectURL === 'function';
      try {
        outcome = await runParser(text, canUseWorker, shouldCancel);
      } catch (workerError) {
        if (!canUseWorker) throw workerError;
        outcome = await runParser(text, false, shouldCancel); // worker blocked: fall back to the main thread
      }
    } catch (err) {
      if (err instanceof RangeError) {
        throw new Error('The file is too large for available browser memory. Try splitting it into smaller files.');
      }
      throw new Error('The CSV could not be parsed: ' + (err.message || err));
    }

    if (outcome.cancelled) return { cancelled: true };
    if (outcome.fatalError) throw new Error(outcome.fatalError);

    var rows = outcome.rows;
    var maxColumns = outcome.maxColumns;
    if (rows.length === 0 || maxColumns === 0) throw new Error('The CSV file contains no data.');

    var ragged = false;
    for (var i = 0; i < rows.length; i += 1) {
      if (rows[i].length !== maxColumns) { ragged = true; break; }
    }
    if (ragged) warnings.push('Some rows have fewer values than others. Missing values are treated as empty cells.');

    return { rows: rows, rowCount: rows.length, columnCount: maxColumns, warnings: warnings };
  };
})((window.SC = window.SC || {}));
