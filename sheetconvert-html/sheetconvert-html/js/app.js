// ==========================================
// APPLICATION (state, rendering, events)
// ==========================================
(function (SC) {
  'use strict';

  // ==========================================
  // DOM HELPERS (text is always set with textContent, never as HTML)
  // ==========================================
  function $(id) {
    return document.getElementById(id);
  }

  function el(tag, className, text) {
    var node = document.createElement(tag);
    if (className) node.className = className;
    if (text !== undefined && text !== null) node.textContent = text;
    return node;
  }

  function clear(node) {
    while (node.firstChild) node.removeChild(node.firstChild);
  }

  // ==========================================
  // STATE
  // ==========================================
  var state = {
    files: [],
    settings: { format: 'xlsx', outputName: 'converted', firstRowAsHeader: true, autoColumnWidth: true },
    outputNameEdited: false,
    isProcessing: false,
    isConverting: false,
  };

  var rowStore = {}; // file id -> parsed rows (kept out of the DOM and out of any copies)
  var fileKeys = {}; // duplicate detection
  var removedIdsMap = {}; // ids of files removed while (or after) being parsed

  function readyFiles() {
    return state.files.filter(function (file) { return file.status === 'ready'; });
  }

  function findFile(id) {
    for (var i = 0; i < state.files.length; i += 1) if (state.files[i].id === id) return state.files[i];
    return null;
  }

  function getRows(id) {
    return rowStore[id];
  }

  // Map of file id -> worksheet name error (invalid names only; separate files may share a name)
  function getSheetNameErrors() {
    var errors = {};
    readyFiles().forEach(function (file) {
      var message = SC.validateSheetName(file.sheetName);
      if (message) errors[file.id] = message;
    });
    return errors;
  }

  // ==========================================
  // TOAST NOTIFICATIONS
  // ==========================================
  var TOAST_DURATION = { success: 5000, info: 5000, error: 9000 };
  var TOAST_ICON = { success: 'success', error: 'error', info: 'info' };

  function notify(type, message) {
    var container = $('toast-container');
    while (container.children.length > 3) container.removeChild(container.firstChild);

    var toast = el('div', 'toast toast--' + type);
    toast.setAttribute('role', type === 'error' ? 'alert' : 'status');
    toast.appendChild(SC.icon(TOAST_ICON[type] || 'info', 18));
    toast.appendChild(el('p', 'toast__message', message));
    var close = el('button', 'icon-btn');
    close.type = 'button';
    close.setAttribute('aria-label', 'Dismiss notification');
    close.appendChild(SC.icon('close', 14));
    toast.appendChild(close);

    var timer = setTimeout(dismiss, TOAST_DURATION[type] || 5000);
    function dismiss() {
      clearTimeout(timer);
      toast.remove();
    }
    close.addEventListener('click', dismiss);
    container.appendChild(toast);
  }

  // ==========================================
  // UPLOAD FEEDBACK (errors and success line)
  // ==========================================
  function renderUploadFeedback(issues) {
    var host = $('upload-feedback');
    clear(host);
    if (!issues) return;
    var problems = issues.rejected.concat(issues.failed);

    if (problems.length > 0) {
      var alert = el('div', 'alert alert--error');
      alert.setAttribute('role', 'alert');
      alert.appendChild(SC.icon('error', 18));
      var body = el('div', 'alert__body');
      body.appendChild(el('strong', null, 'Some files could not be added'));
      var list = el('ul', 'alert__list');
      problems.forEach(function (problem) {
        var item = el('li');
        item.appendChild(el('span', 'alert__file', problem.name));
        item.appendChild(document.createTextNode(' – ' + problem.reason));
        list.appendChild(item);
      });
      body.appendChild(list);
      alert.appendChild(body);
      var dismiss = el('button', 'icon-btn');
      dismiss.type = 'button';
      dismiss.setAttribute('aria-label', 'Dismiss upload errors');
      dismiss.appendChild(SC.icon('close', 16));
      dismiss.addEventListener('click', function () { renderUploadFeedback(null); });
      alert.appendChild(dismiss);
      host.appendChild(alert);
    } else if (issues.succeeded.length > 0) {
      var line = el('p', 'success-line');
      line.setAttribute('role', 'status');
      line.appendChild(SC.icon('success', 16));
      line.appendChild(document.createTextNode(
        issues.succeeded.length === 1 ? issues.succeeded[0] + ' added successfully.' : issues.succeeded.length + ' files added successfully.'
      ));
      host.appendChild(line);
    }
  }

  function renderDropzone() {
    var icon = $('dropzone-icon');
    clear(icon);
    var spinner = state.isProcessing;
    var svg = SC.icon(spinner ? 'loader' : 'upload', 28);
    if (spinner) svg.setAttribute('class', 'spin');
    icon.appendChild(svg);
    $('dropzone-title').textContent = spinner ? 'Processing your files…' : 'Drag & drop CSV files here';
  }

  // ==========================================
  // FILE LIST
  // ==========================================
  function statusBadge(status) {
    var badge;
    if (status === 'processing') {
      badge = el('span', 'status status--processing');
      var spinner = SC.icon('loader', 14);
      spinner.setAttribute('class', 'spin');
      badge.appendChild(spinner);
      badge.appendChild(document.createTextNode(' Processing'));
    } else if (status === 'error') {
      badge = el('span', 'status status--error');
      badge.appendChild(SC.icon('error', 14));
      badge.appendChild(document.createTextNode(' Error'));
    } else {
      badge = el('span', 'status status--ready');
      badge.appendChild(SC.icon('success', 14));
      badge.appendChild(document.createTextNode(' Ready'));
    }
    return badge;
  }

  function renderFileList() {
    var list = $('file-list');
    clear(list);
    var sheetErrors = getSheetNameErrors();
    var limitProblems = SC.getLimitProblems(state.files, state.settings.format);

    state.files.forEach(function (file) {
      var isReady = file.status === 'ready';
      var item = el('li', 'file-item' + (file.status === 'error' ? ' file-item--error' : ''));

      var main = el('div', 'file-item__main');
      var iconBox = el('span', 'file-item__icon');
      iconBox.appendChild(SC.icon('file', 20));
      main.appendChild(iconBox);

      var info = el('span', 'file-item__info');
      info.appendChild(el('span', 'file-item__name', file.name)).title = file.name;
      var meta = el('span', 'file-item__meta');
      meta.appendChild(el('span', null, SC.formatBytes(file.size)));
      if (isReady) {
        meta.appendChild(el('span', null, SC.formatNumber(file.rowCount) + ' rows'));
        meta.appendChild(el('span', null, SC.formatNumber(file.columnCount) + ' columns'));
      }
      info.appendChild(meta);
      if (file.status === 'error') info.appendChild(el('span', 'file-item__error', file.error));
      if (isReady && file.warnings.length > 0) info.appendChild(el('span', 'file-item__warning', file.warnings[0]));
      main.appendChild(info);
      main.appendChild(statusBadge(file.status));
      item.appendChild(main);

      if (isReady) {
        var blocked = sheetErrors[file.id]
          ? 'Fix the worksheet name: ' + sheetErrors[file.id]
          : (limitProblems.filter(function (p) { return p.id === file.id; })[0] || {}).message || '';
        var download = el('button', 'icon-btn icon-btn--download');
        download.type = 'button';
        download.disabled = state.isConverting || Boolean(blocked);
        download.title = blocked || 'Download ' + file.name + ' as Excel';
        download.setAttribute('aria-label', 'Download ' + file.name + ' as Excel');
        download.setAttribute('data-download-id', file.id);
        download.appendChild(SC.icon('download', 16));
        download.addEventListener('click', function () { handleDownloadSingle(file.id); });
        item.appendChild(download);
      }

      var remove = el('button', 'icon-btn icon-btn--danger');
      remove.type = 'button';
      remove.setAttribute('aria-label', 'Remove ' + file.name);
      remove.appendChild(SC.icon('trash', 16));
      remove.addEventListener('click', function () { removeFile(file.id); });
      item.appendChild(remove);

      list.appendChild(item);
    });

    $('files-card').hidden = state.files.length === 0;
    $('file-count').textContent = String(state.files.length);
  }

  // ==========================================
  // SETTINGS
  // ==========================================
  function renderSheetList() {
    var list = $('sheet-list');
    clear(list);
    readyFiles().forEach(function (file) {
      var inputId = 'sheet-' + file.id;
      var row = el('li', 'sheet-row');
      row.setAttribute('data-sheet-row', file.id);

      var label = el('label', 'sheet-row__file', file.name);
      label.htmlFor = inputId;
      label.title = file.name;
      row.appendChild(label);

      var field = el('div', 'sheet-row__field');
      var input = el('input', 'input');
      input.type = 'text';
      input.id = inputId;
      input.value = file.sheetName;
      input.autocomplete = 'off';
      var counter = el('span', 'sheet-row__count', file.sheetName.length + '/' + SC.MAX_SHEET_NAME_LENGTH);
      input.addEventListener('input', function () {
        file.sheetName = input.value; // typing does not re-render the list, so focus is never lost
        counter.textContent = input.value.length + '/' + SC.MAX_SHEET_NAME_LENGTH;
        refreshDerived();
      });
      field.appendChild(input);
      field.appendChild(counter);
      row.appendChild(field);

      var error = el('p', 'field__error');
      error.id = inputId + '-error';
      error.hidden = true;
      row.appendChild(error);
      list.appendChild(row);
    });
  }

  function updateSheetErrors() {
    var errors = getSheetNameErrors();
    readyFiles().forEach(function (file) {
      var row = document.querySelector('[data-sheet-row="' + file.id + '"]');
      if (!row) return;
      var input = row.querySelector('input');
      var message = row.querySelector('.field__error');
      var text = errors[file.id] || '';
      input.classList.toggle('input--error', Boolean(text));
      input.setAttribute('aria-invalid', text ? 'true' : 'false');
      if (text) input.setAttribute('aria-describedby', message.id);
      else input.removeAttribute('aria-describedby');
      message.textContent = text;
      message.hidden = !text;
    });
  }

  function renderLimitAlert() {
    var host = $('limit-alert');
    clear(host);
    var problems = SC.getLimitProblems(state.files, state.settings.format);
    if (problems.length === 0) return;
    var alert = el('div', 'alert alert--error');
    alert.setAttribute('role', 'alert');
    alert.appendChild(SC.icon('warning', 18));
    var body = el('div', 'alert__body');
    body.appendChild(el('strong', null, SC.FORMAT_LIMITS[state.settings.format].label + ' limits exceeded'));
    var list = el('ul', 'alert__list');
    problems.forEach(function (problem) { list.appendChild(el('li', null, problem.message)); });
    body.appendChild(list);
    alert.appendChild(body);
    host.appendChild(alert);
  }

  function renderSettings() {
    var ready = readyFiles();
    $('settings-card').hidden = ready.length === 0;
    $('format-option-xlsx').classList.toggle('format-option--active', state.settings.format === 'xlsx');
    $('format-option-xls').classList.toggle('format-option--active', state.settings.format === 'xls');
    $('zip-name-field').hidden = ready.length < 2;
    $('zip-name-hint').textContent =
      'Used when you choose Convert & Download as ZIP: ' + SC.sanitizeFilename(state.settings.outputName) + '_all.zip. Each Excel file inside is named after its CSV.';
    $('header-desc').textContent =
      'Applies bold white-on-green header styling' + (state.settings.format === 'xlsx' ? ' and a filter row' : '') + '. When off, the first row is ordinary data.';
    renderLimitAlert();
  }

  // ==========================================
  // CONVERT BUTTONS
  // ==========================================
  function updateConvertButtons() {
    var ready = readyFiles();
    var hasSheetErrors = Object.keys(getSheetNameErrors()).length > 0;
    var limitProblems = SC.getLimitProblems(state.files, state.settings.format);

    var reason = '';
    if (state.isProcessing) reason = 'Please wait until all files finish processing.';
    else if (ready.length === 0) reason = 'Upload at least one valid CSV file to continue.';
    else if (hasSheetErrors) reason = 'Fix the worksheet name errors above to continue.';
    else if (limitProblems.length > 0) reason = 'Some files exceed the ' + state.settings.format.toUpperCase() + ' limits. See the details above.';

    var disabled = Boolean(reason) || state.isConverting;
    var convert = $('convert-btn');
    var zip = $('zip-btn');
    convert.disabled = disabled;
    zip.disabled = disabled;
    zip.hidden = ready.length < 2;

    var icon = $('convert-icon');
    clear(icon);
    var svg = SC.icon(state.isConverting ? 'loader' : 'download', 20);
    if (state.isConverting) svg.setAttribute('class', 'spin');
    icon.appendChild(svg);
    $('convert-label').textContent = state.isConverting ? 'Converting…' : 'Convert & Download';

    var reasonNode = $('convert-reason');
    if (reason) {
      reasonNode.textContent = reason;
    } else if (ready.length > 1) {
      reasonNode.textContent =
        'Convert & Download saves a separate Excel file for each CSV. If your browser asks to allow multiple downloads, choose Allow – or use the ZIP button to get everything in one file.';
    } else {
      reasonNode.textContent = '';
    }
  }

  /** Cheap refresh used while typing: updates error messages and button states only. */
  function refreshDerived() {
    updateSheetErrors();
    updateConvertButtons();
    renderFileList();
  }

  function renderAll() {
    renderDropzone();
    renderFileList();
    renderSheetList();
    renderSettings();
    updateSheetErrors();
    updateConvertButtons();
  }

  // ==========================================
  // FILE HANDLING
  // ==========================================
  function patchFile(id, patch) {
    var file = findFile(id);
    if (file) Object.keys(patch).forEach(function (key) { file[key] = patch[key]; });
  }

  function syncOutputName() {
    if (state.outputNameEdited) return;
    var first = readyFiles()[0];
    state.settings.outputName = first ? SC.getBaseName(first.name) : 'converted';
    $('output-filename').value = state.settings.outputName;
  }

  async function addFiles(fileList) {
    var incoming = Array.prototype.slice.call(fileList);
    var accepted = [];
    var rejected = [];

    incoming.forEach(function (file) {
      var result = SC.validateFile(file, fileKeys);
      if (!result.valid) {
        rejected.push({ name: file.name, reason: result.error });
        return;
      }
      fileKeys[SC.getFileKey(file)] = true;
      accepted.push({ id: SC.generateId(), file: file });
    });

    var taken = state.files.map(function (item) { return item.sheetName; });
    accepted.forEach(function (entry) {
      var sheetName = SC.makeUniqueSheetName(SC.getBaseName(entry.file.name), taken);
      taken.push(sheetName);
      state.files.push({
        id: entry.id,
        key: SC.getFileKey(entry.file),
        name: entry.file.name,
        size: entry.file.size,
        status: 'processing',
        sheetName: sheetName,
        rowCount: 0,
        columnCount: 0,
        warnings: [],
        error: '',
      });
    });

    var succeeded = [];
    var failed = [];
    state.isProcessing = true;
    renderAll();

    for (var i = 0; i < accepted.length; i += 1) {
      var id = accepted[i].id;
      var file = accepted[i].file;
      try {
        var result = await SC.parseCSV(file, { shouldCancel: function () { return Boolean(removedIdsMap[id]); } });
        if (result.cancelled || removedIdsMap[id]) continue;
        rowStore[id] = result.rows;
        patchFile(id, { status: 'ready', rowCount: result.rowCount, columnCount: result.columnCount, warnings: result.warnings });
        succeeded.push(file.name);
      } catch (err) {
        if (removedIdsMap[id]) continue;
        var message = err.message || 'The file could not be processed.';
        patchFile(id, { status: 'error', error: message });
        failed.push({ name: file.name, reason: message });
      }
      syncOutputName();
      renderAll();
    }

    state.isProcessing = false;
    syncOutputName();
    renderAll();
    return { succeeded: succeeded, failed: failed, rejected: rejected };
  }

  function removeFile(id) {
    removedIdsMap[id] = true;
    delete rowStore[id];
    var target = findFile(id);
    if (target) delete fileKeys[target.key];
    state.files = state.files.filter(function (file) { return file.id !== id; });
    syncOutputName();
    renderAll();
  }

  function clearAll() {
    state.files.forEach(function (file) { removedIdsMap[file.id] = true; });
    state.files = [];
    rowStore = {};
    fileKeys = {};
    state.outputNameEdited = false;
    syncOutputName();
    renderUploadFeedback(null);
    renderAll();
    notify('info', 'All files cleared.');
  }

  async function handleFilesSelected(fileList) {
    renderUploadFeedback(null);
    var result = await addFiles(fileList);
    renderUploadFeedback(result);
    if (result.succeeded.length > 0) {
      notify('success', result.succeeded.length + ' file' + (result.succeeded.length > 1 ? 's' : '') + ' ready to convert.');
    }
    var problemCount = result.rejected.length + result.failed.length;
    if (problemCount > 0) {
      notify('error', problemCount + ' file' + (problemCount > 1 ? 's were' : ' was') + ' not added. See details below the upload area.');
    }
  }

  // ==========================================
  // CONVERSION ACTIONS
  // ==========================================
  async function runConversion(task) {
    state.isConverting = true;
    updateConvertButtons();
    renderFileList();
    try {
      await task();
    } catch (error) {
      notify('error', error.message || 'The conversion failed. Please try again.');
    } finally {
      state.isConverting = false;
      updateConvertButtons();
      renderFileList();
    }
  }

  function conversionParams() {
    return {
      files: state.files,
      getRows: getRows,
      format: state.settings.format,
      outputName: state.settings.outputName,
      firstRowHeader: state.settings.firstRowAsHeader,
      autoWidth: state.settings.autoColumnWidth,
    };
  }

  function handleConvert() {
    return runConversion(async function () {
      var result = await SC.convertAndDownload(conversionParams());
      notify(
        'success',
        result.fileCount === 1
          ? 'Download started: ' + result.filenames[0] + ' (' + SC.formatBytes(result.sizeBytes) + ').'
          : 'Download started for ' + result.fileCount + ' Excel files (' + SC.formatBytes(result.sizeBytes) +
              '). If some are missing, allow multiple downloads in your browser or use the ZIP button.'
      );
    });
  }

  function handleConvertZip() {
    return runConversion(async function () {
      var result = await SC.convertAllAndDownloadZip(conversionParams());
      notify('success', 'Download started: ' + result.filename + ' (' + result.fileCount + ' Excel files, ' + SC.formatBytes(result.sizeBytes) + ').');
    });
  }

  function handleDownloadSingle(id) {
    var file = findFile(id);
    if (!file) return Promise.resolve();
    return runConversion(async function () {
      var params = conversionParams();
      params.file = file;
      var result = await SC.convertSingleAndDownload(params);
      notify('success', 'Download started: ' + result.filename + ' (' + SC.formatBytes(result.sizeBytes) + ').');
    });
  }

  // ==========================================
  // THEME (system / light / dark)
  // ==========================================
  var THEME_KEY = 'sheetconvert-theme';
  var themePreference = 'system';

  function applyTheme() {
    var prefersDark = window.matchMedia('(prefers-color-scheme: dark)').matches;
    var resolved = themePreference === 'system' ? (prefersDark ? 'dark' : 'light') : themePreference;
    document.documentElement.setAttribute('data-theme', resolved);
    document.querySelectorAll('[data-theme-option]').forEach(function (button) {
      button.setAttribute('aria-pressed', String(button.getAttribute('data-theme-option') === themePreference));
    });
  }

  function initTheme() {
    try {
      var stored = localStorage.getItem(THEME_KEY);
      if (stored === 'light' || stored === 'dark' || stored === 'system') themePreference = stored;
    } catch (e) { /* storage unavailable */ }

    document.querySelectorAll('[data-theme-option]').forEach(function (button) {
      button.addEventListener('click', function () {
        themePreference = button.getAttribute('data-theme-option');
        try { localStorage.setItem(THEME_KEY, themePreference); } catch (e) { /* choice just is not remembered */ }
        applyTheme();
      });
    });
    window.matchMedia('(prefers-color-scheme: dark)').addEventListener('change', function () {
      if (themePreference === 'system') applyTheme();
    });
    applyTheme();
  }

  // ==========================================
  // EVENT WIRING
  // ==========================================
  function init() {
    SC.hydrateIcons();
    $('year').textContent = String(new Date().getFullYear());
    initTheme();

    var dropzone = $('dropzone');
    var input = $('file-input');
    var dragDepth = 0;

    function submit(files) {
      if (files && files.length > 0) handleFilesSelected(files);
    }

    dropzone.addEventListener('click', function () { input.click(); });
    dropzone.addEventListener('keydown', function (event) {
      if (event.key === 'Enter' || event.key === ' ') {
        event.preventDefault();
        input.click();
      }
    });
    input.addEventListener('change', function () {
      submit(input.files);
      input.value = ''; // allows selecting the same file again after removing it
    });
    dropzone.addEventListener('dragover', function (event) { event.preventDefault(); });
    dropzone.addEventListener('dragenter', function (event) {
      event.preventDefault();
      dragDepth += 1;
      dropzone.classList.add('dropzone--active');
    });
    dropzone.addEventListener('dragleave', function (event) {
      event.preventDefault();
      dragDepth = Math.max(0, dragDepth - 1);
      if (dragDepth === 0) dropzone.classList.remove('dropzone--active');
    });
    dropzone.addEventListener('drop', function (event) {
      event.preventDefault();
      dragDepth = 0;
      dropzone.classList.remove('dropzone--active');
      submit(event.dataTransfer.files);
    });
    // Dropping a file outside the dropzone must not make the browser open it.
    window.addEventListener('dragover', function (event) { event.preventDefault(); });
    window.addEventListener('drop', function (event) { event.preventDefault(); });

    $('clear-all').addEventListener('click', clearAll);

    document.querySelectorAll('input[name="output-format"]').forEach(function (radio) {
      radio.addEventListener('change', function () {
        if (!radio.checked) return;
        state.settings.format = radio.value;
        renderSettings();
        renderFileList();
        updateConvertButtons();
      });
    });

    var nameInput = $('output-filename');
    nameInput.value = state.settings.outputName;
    nameInput.addEventListener('input', function () {
      state.outputNameEdited = true;
      state.settings.outputName = nameInput.value;
      renderSettings();
    });

    $('first-row-header').addEventListener('change', function (event) {
      state.settings.firstRowAsHeader = event.target.checked;
    });
    $('auto-width').addEventListener('change', function (event) {
      state.settings.autoColumnWidth = event.target.checked;
    });

    $('convert-btn').addEventListener('click', handleConvert);
    $('zip-btn').addEventListener('click', handleConvertZip);

    renderAll();
  }

  init();
})((window.SC = window.SC || {}));
