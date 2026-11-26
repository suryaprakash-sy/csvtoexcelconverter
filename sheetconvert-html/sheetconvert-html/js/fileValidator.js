// ==========================================
// FILE VALIDATION
// ==========================================
(function (SC) {
  'use strict';

  var ACCEPTED_MIME_TYPES = [
    '', 'text/csv', 'text/plain', 'application/csv', 'application/vnd.ms-excel', 'text/x-csv', 'application/x-csv',
  ];

  /** Validates a single file before parsing. Returns { valid, error }. */
  SC.validateFile = function (file, existingKeys) {
    if (!/\.csv$/i.test(file.name)) {
      return { valid: false, error: 'Not a CSV file. Only files ending in .csv are accepted.' };
    }
    if (ACCEPTED_MIME_TYPES.indexOf(file.type) === -1) {
      return { valid: false, error: 'Unexpected file type "' + file.type + '". Please upload a plain CSV file.' };
    }
    if (file.size === 0) {
      return { valid: false, error: 'The file is empty (0 bytes).' };
    }
    if (file.size > SC.MAX_FILE_SIZE_BYTES) {
      return {
        valid: false,
        error: 'The file is ' + SC.formatBytes(file.size) + '. The maximum supported size is ' + SC.formatBytes(SC.MAX_FILE_SIZE_BYTES) + '.',
      };
    }
    if (existingKeys[SC.getFileKey(file)]) {
      return { valid: false, error: 'This file has already been added.' };
    }
    return { valid: true };
  };
})((window.SC = window.SC || {}));
