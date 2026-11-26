// ==========================================
// HELPERS (constants, formatting, file and worksheet name rules)
// ==========================================
(function (SC) {
  'use strict';

  // ==========================================
  // CONSTANTS
  // ==========================================
  SC.MAX_FILE_SIZE_BYTES = 150 * 1024 * 1024; // 150 MB per file
  SC.MAX_SHEET_NAME_LENGTH = 31;
  SC.MAX_CELL_CHARACTERS = 32767;

  SC.FORMAT_LIMITS = {
    xlsx: { label: 'XLSX', maxRows: 1048576, maxColumns: 16384, extension: 'xlsx' },
    xls: { label: 'XLS', maxRows: 65536, maxColumns: 256, extension: 'xls' },
  };

  var INVALID_SHEET_CHARS = /[\\/?*[\]:]/g;
  var INVALID_FILENAME_CHARS = /[\\/:*?"<>|\u0000-\u001f]/g;

  // ==========================================
  // FORMATTING HELPERS
  // ==========================================
  SC.formatBytes = function (bytes) {
    if (!isFinite(bytes) || bytes <= 0) return '0 B';
    var units = ['B', 'KB', 'MB', 'GB'];
    var exponent = Math.min(Math.floor(Math.log(bytes) / Math.log(1024)), units.length - 1);
    var value = bytes / Math.pow(1024, exponent);
    return value.toFixed(exponent === 0 || value >= 100 ? 0 : 1) + ' ' + units[exponent];
  };

  SC.formatNumber = function (value) {
    return new Intl.NumberFormat('en-US').format(value);
  };

  SC.generateId = function () {
    if (window.crypto && crypto.randomUUID) return crypto.randomUUID();
    return 'id-' + Date.now() + '-' + Math.random().toString(36).slice(2, 10);
  };

  // ==========================================
  // FILE NAME HELPERS
  // ==========================================
  SC.getBaseName = function (fileName) {
    return fileName.replace(/\.[^./\\]+$/, '');
  };

  SC.getFileKey = function (file) {
    return file.name + '::' + file.size + '::' + file.lastModified;
  };

  SC.sanitizeFilename = function (rawName, fallback) {
    var cleaned = (rawName || '')
      .replace(INVALID_FILENAME_CHARS, '')
      .replace(/\.(xlsx|xls|zip)$/i, '')
      .trim()
      .replace(/^\.+/, '')
      .slice(0, 120);
    return cleaned || fallback || 'converted';
  };

  // ==========================================
  // COLUMN LABELS (A, B, ... Z, AA, AB ...)
  // ==========================================
  SC.columnLabel = function (index) {
    var label = '';
    var n = index;
    while (n >= 0) {
      label = String.fromCharCode(65 + (n % 26)) + label;
      n = Math.floor(n / 26) - 1;
    }
    return label;
  };

  // ==========================================
  // WORKSHEET NAME RULES
  // ==========================================
  SC.sanitizeSheetName = function (rawName, fallback) {
    var name = (rawName || '').replace(INVALID_SHEET_CHARS, ' ').replace(/\s+/g, ' ').trim();
    name = name.replace(/^'+/, '').replace(/'+$/, '').trim();
    name = name.slice(0, SC.MAX_SHEET_NAME_LENGTH).trim();
    if (!name || name.toLowerCase() === 'history') name = fallback || 'Sheet';
    return name;
  };

  SC.makeUniqueSheetName = function (baseName, takenNames) {
    var taken = {};
    takenNames.forEach(function (name) { taken[name.toLowerCase()] = true; });
    var base = SC.sanitizeSheetName(baseName);
    if (!taken[base.toLowerCase()]) return base;
    for (var counter = 2; counter < 100000; counter += 1) {
      var suffix = ' (' + counter + ')';
      var candidate = base.slice(0, SC.MAX_SHEET_NAME_LENGTH - suffix.length).replace(/\s+$/, '') + suffix;
      if (!taken[candidate.toLowerCase()]) return candidate;
    }
    return base.slice(0, 20) + '-' + Date.now();
  };

  /** Returns an error message, or an empty string when the name is valid. */
  SC.validateSheetName = function (name) {
    if (!name || !name.trim()) return 'Worksheet name cannot be empty.';
    if (name.length > SC.MAX_SHEET_NAME_LENGTH) {
      return 'Worksheet names are limited to ' + SC.MAX_SHEET_NAME_LENGTH + ' characters.';
    }
    var invalid = name.match(INVALID_SHEET_CHARS);
    if (invalid) {
      var unique = invalid.filter(function (ch, i) { return invalid.indexOf(ch) === i; });
      return 'Worksheet names cannot contain ' + unique.join(' ');
    }
    if (name.charAt(0) === "'" || name.charAt(name.length - 1) === "'") {
      return 'Worksheet names cannot start or end with an apostrophe.';
    }
    if (name.trim().toLowerCase() === 'history') return '"History" is reserved by Excel.';
    return '';
  };
})((window.SC = window.SC || {}));
