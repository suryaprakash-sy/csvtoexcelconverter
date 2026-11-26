// ==========================================
// EXCEL CONVERSION (SheetJS) AND DOWNLOADS
// ==========================================
(function (SC) {
  'use strict';

  // ==========================================
  // CONSTANTS
  // ==========================================
  var NUMERIC_PATTERN = /^-?(?:0|[1-9]\d*)(?:\.\d+)?$/;
  var MAX_NUMERIC_DIGITS = 15;
  var WIDTH_SAMPLE_ROWS = 2000;
  var MIN_COLUMN_WIDTH = 8;
  var MAX_COLUMN_WIDTH = 60;
  var DOWNLOAD_GAP_MS = 400;

  var MIME_TYPES = {
    xlsx: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    xls: 'application/vnd.ms-excel',
  };

  var HEADER_STYLE = {
    font: { bold: true, color: { rgb: 'FFFFFF' } },
    fill: { patternType: 'solid', fgColor: { rgb: '16A34A' } },
    alignment: { vertical: 'center', horizontal: 'left' },
  };

  function waitForPaint() {
    return new Promise(function (resolve) { setTimeout(resolve, 40); });
  }

  function wait(ms) {
    return new Promise(function (resolve) { setTimeout(resolve, ms); });
  }

  // ==========================================
  // LIMIT CHECKS
  // ==========================================
  /** Returns [{ id, name, message }] for every ready file that exceeds the chosen format's limits. */
  SC.getLimitProblems = function (files, format) {
    var limits = SC.FORMAT_LIMITS[format];
    var problems = [];
    files.forEach(function (file) {
      if (file.status !== 'ready') return;
      var issues = [];
      if (file.rowCount > limits.maxRows) {
        issues.push(SC.formatNumber(file.rowCount) + ' rows (' + limits.label + ' allows ' + SC.formatNumber(limits.maxRows) + ')');
      }
      if (file.columnCount > limits.maxColumns) {
        issues.push(SC.formatNumber(file.columnCount) + ' columns (' + limits.label + ' allows ' + SC.formatNumber(limits.maxColumns) + ')');
      }
      if (issues.length > 0) {
        var hint = format === 'xls' ? ' Choose XLSX instead, or split the file.' : ' Split the file into smaller files.';
        problems.push({ id: file.id, name: file.name, message: '"' + file.name + '" has ' + issues.join(' and ') + '.' + hint });
      }
    });
    return problems;
  };

  // ==========================================
  // WORKSHEET CONSTRUCTION
  // ==========================================
  function toCell(value, rowIndex, columnIndex) {
    if (value.length > SC.MAX_CELL_CHARACTERS) {
      throw new Error(
        'Cell ' + SC.columnLabel(columnIndex) + (rowIndex + 1) + ' contains ' + SC.formatNumber(value.length) +
        ' characters. Excel cells are limited to ' + SC.formatNumber(SC.MAX_CELL_CHARACTERS) + '.'
      );
    }
    // Only plain decimal numbers become numeric cells. Leading zeros ("007"), long IDs and anything else stay text.
    if (value.length <= MAX_NUMERIC_DIGITS + 2 && NUMERIC_PATTERN.test(value) && value.replace(/\D/g, '').length <= MAX_NUMERIC_DIGITS) {
      return { t: 'n', v: Number(value) };
    }
    return { t: 's', v: value };
  }

  function calculateColumnWidths(rows, columnCount) {
    var widths = [];
    for (var c = 0; c < columnCount; c += 1) widths.push(MIN_COLUMN_WIDTH);
    var sampleSize = Math.min(rows.length, WIDTH_SAMPLE_ROWS);
    for (var r = 0; r < sampleSize; r += 1) {
      var row = rows[r];
      for (var i = 0; i < row.length; i += 1) {
        var length = row[i].length + 2;
        if (length > widths[i]) widths[i] = length;
      }
    }
    return widths.map(function (wch) { return { wch: Math.min(wch, MAX_COLUMN_WIDTH) }; });
  }

  /** Builds a worksheet cell by cell straight from parsed rows (no second copy of the data). */
  SC.buildWorksheet = function (rows, options) {
    var columnCount = 0;
    for (var r = 0; r < rows.length; r += 1) {
      if (rows[r].length > columnCount) columnCount = rows[r].length;
    }
    var labels = [];
    for (var l = 0; l < columnCount; l += 1) labels.push(SC.columnLabel(l));

    var worksheet = {};
    for (var rowIndex = 0; rowIndex < rows.length; rowIndex += 1) {
      var row = rows[rowIndex];
      for (var c = 0; c < row.length; c += 1) {
        var value = row[c];
        if (value === '' || value === null || value === undefined) continue; // empty cells stay empty
        var cell = options.firstRowHeader && rowIndex === 0 ? { t: 's', v: String(value), s: HEADER_STYLE } : toCell(String(value), rowIndex, c);
        worksheet[labels[c] + (rowIndex + 1)] = cell;
      }
    }

    if (options.firstRowHeader) {
      for (var h = 0; h < columnCount; h += 1) {
        if (!worksheet[labels[h] + '1']) worksheet[labels[h] + '1'] = { t: 's', v: '', s: HEADER_STYLE };
      }
    }

    var range = 'A1:' + labels[columnCount - 1] + rows.length;
    worksheet['!ref'] = range;
    if (options.autoWidth) worksheet['!cols'] = calculateColumnWidths(rows, columnCount);
    if (options.firstRowHeader && options.format === 'xlsx' && rows.length > 1) worksheet['!autofilter'] = { ref: range };
    return worksheet;
  };

  // ==========================================
  // WORKBOOK CONSTRUCTION
  // ==========================================
  SC.buildWorkbook = function (entries, options) {
    var workbook = XLSX.utils.book_new();
    entries.forEach(function (entry) {
      XLSX.utils.book_append_sheet(workbook, SC.buildWorksheet(entry.rows, options), entry.name);
    });
    return workbook;
  };

  SC.writeWorkbookToBytes = function (workbook, format) {
    var bookType = format === 'xls' ? 'biff8' : 'xlsx';
    return new Uint8Array(XLSX.write(workbook, { bookType: bookType, type: 'array', compression: true }));
  };

  function buildFileBytes(file, rows, options) {
    try {
      var workbook = SC.buildWorkbook([{ name: file.sheetName.trim(), rows: rows }], options);
      return SC.writeWorkbookToBytes(workbook, options.format);
    } catch (err) {
      if (err instanceof RangeError) {
        throw new Error('"' + file.name + '" is too large for available browser memory. Try splitting it into smaller files.');
      }
      throw err;
    }
  }

  // ==========================================
  // DOWNLOAD
  // ==========================================
  SC.downloadBlob = function (blob, filename) {
    var url = URL.createObjectURL(blob);
    var anchor = document.createElement('a');
    anchor.href = url;
    anchor.download = filename;
    anchor.style.display = 'none';
    document.body.appendChild(anchor);
    anchor.click();
    anchor.remove();
    setTimeout(function () { URL.revokeObjectURL(url); }, 30000); // release the object URL after the download starts
  };

  function uniqueFileName(fileName, extension, used) {
    var base = SC.sanitizeFilename(SC.getBaseName(fileName), 'file');
    var name = base + '.' + extension;
    for (var n = 2; used[name.toLowerCase()]; n += 1) name = base + ' (' + n + ').' + extension;
    used[name.toLowerCase()] = true;
    return name;
  }

  function prepare(files, getRows, format) {
    var ready = files.filter(function (file) { return file.status === 'ready'; });
    if (ready.length === 0) throw new Error('There are no valid CSV files to convert.');
    var problems = SC.getLimitProblems(ready, format);
    if (problems.length > 0) throw new Error(problems.map(function (p) { return p.message; }).join(' '));
    ready.forEach(function (file) {
      if (!getRows(file.id)) throw new Error('The data for "' + file.name + '" is no longer available. Please upload it again.');
    });
    return ready;
  }

  // ==========================================
  // CONVERT & DOWNLOAD: one Excel file per CSV
  // ==========================================
  SC.convertAndDownload = async function (params) {
    var ready = prepare(params.files, params.getRows, params.format);
    await waitForPaint();
    var options = { format: params.format, firstRowHeader: params.firstRowHeader, autoWidth: params.autoWidth };
    var used = {};
    var filenames = [];
    var totalBytes = 0;
    for (var i = 0; i < ready.length; i += 1) {
      var bytes = buildFileBytes(ready[i], params.getRows(ready[i].id), options);
      var blob = new Blob([bytes], { type: MIME_TYPES[params.format] });
      var filename = uniqueFileName(ready[i].name, SC.FORMAT_LIMITS[params.format].extension, used);
      SC.downloadBlob(blob, filename);
      filenames.push(filename);
      totalBytes += blob.size;
      if (i < ready.length - 1) await wait(DOWNLOAD_GAP_MS); // lets browsers treat these as separate downloads
    }
    return { filenames: filenames, fileCount: filenames.length, sizeBytes: totalBytes };
  };

  // ==========================================
  // DOWNLOAD ONE FILE
  // ==========================================
  SC.convertSingleAndDownload = async function (params) {
    var file = params.file;
    var problems = SC.getLimitProblems([file], params.format);
    if (problems.length > 0) throw new Error(problems[0].message);
    var rows = params.getRows(file.id);
    if (!rows) throw new Error('The data for "' + file.name + '" is no longer available. Please upload it again.');
    await waitForPaint();
    var bytes = buildFileBytes(file, rows, { format: params.format, firstRowHeader: params.firstRowHeader, autoWidth: params.autoWidth });
    var blob = new Blob([bytes], { type: MIME_TYPES[params.format] });
    var filename = uniqueFileName(file.name, SC.FORMAT_LIMITS[params.format].extension, {});
    SC.downloadBlob(blob, filename);
    return { filename: filename, sizeBytes: blob.size };
  };

  // ==========================================
  // CONVERT & DOWNLOAD AS ZIP
  // ==========================================
  SC.convertAllAndDownloadZip = async function (params) {
    var ready = prepare(params.files, params.getRows, params.format);
    await waitForPaint();
    var options = { format: params.format, firstRowHeader: params.firstRowHeader, autoWidth: params.autoWidth };
    var used = {};
    var archive = {};
    for (var i = 0; i < ready.length; i += 1) {
      await waitForPaint();
      var name = uniqueFileName(ready[i].name, SC.FORMAT_LIMITS[params.format].extension, used);
      archive[name] = buildFileBytes(ready[i], params.getRows(ready[i].id), options);
    }
    var zipBytes;
    try {
      zipBytes = fflate.zipSync(archive, { level: 0 }); // Excel files are already compressed, so just store them
    } catch (err) {
      if (err instanceof RangeError) throw new Error('The files are too large for available browser memory. Try converting fewer or smaller files at a time.');
      throw err;
    }
    var blob = new Blob([zipBytes], { type: 'application/zip' });
    var filename = SC.sanitizeFilename(params.outputName) + '_all.zip';
    SC.downloadBlob(blob, filename);
    return { filename: filename, fileCount: ready.length, sizeBytes: blob.size };
  };
})((window.SC = window.SC || {}));
