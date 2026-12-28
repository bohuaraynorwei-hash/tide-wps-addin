/* Tide term audit pane.
 *
 * Runs inside the WPS task pane. Termbase and settings stay local. The change
 * archive is AES-GCM encrypted at rest and only the approved termbase can be
 * pushed, through the local helper, with its own password.
 */
(function () {
  'use strict';

  var K = {
    settings: 'tide.settings',
    terms: 'tide.terms',
    termStore: 'tide.termbase.v1',
    archive: 'tide.archive',
    snapshot: 'tide.snapshot',
    lastTab: 'tide.lastTab',
    profiles: 'tide.profiles',
    repo: 'tide.syncRepo',
    branch: 'tide.syncBranch',
    nas: 'tide.nas',
    nasAuth: 'tide.nas.auth',
    nasTermCache: 'tide.nas.termcache.v1',
    termMode: 'tide.terms.mode',
    perSheetCols: 'tide.perSheetCols',
    pluginVersions: 'tide.plugin.versions.v1'
  };
  var HISTORY_LIMIT = 3000;
  var NAS_TERM_CACHE_TTL = 24 * 60 * 60 * 1000;
  var HELPER = 'http://127.0.0.1:8765';
  var PROJECT_TAB_ENABLED = false;

  var state = {
    terms: [],
    settings: { sourceCol: 'C', targetCol: 'F', oldCol: 'E', targetLang: 'en' },
    perSheetCols: {},
    scanned: [],
    termSheetRows: [],
    archive: { history: [], snapshot: {} },
    passphrase: null,
    unlocked: false,
    lastTab: 'matches',
    prevTab: '',
    helper: { ok: false, token: false },
    bundledTerms: [],
    matchTerms: [],
    bundledMeta: null,
    termsBlob: null,
    termsMeta: null,
    entries: [],
    profiles: [],
    activeProfile: 'default',
    findResults: [],
    tm: [],
    qaFindings: [],
    qaMode: '全部检查',
    nas: { base: '', token: '', user: '', projects: [], pid: null,
      langs: [], lang: '', items: [], total: 0, offset: 0, q: '', loaded: false,
      termsCache: {}, termbases: {}, assignedProjects: [], termbasesLoading: false, termProject: null, cacheProject: '',
      tasks: [], tasksLoading: false, activeTask: null, taskIndex: -1,
      jumpStarted: false, jumpBusy: false },
    preNasTerms: null, preNasMeta: null,
    pendingTranslateFocus: null,
    gridRows: [],
    projectScan: [],
    project: null,
    projectPath: '',
    selectedSegment: '',
    batchPreview: [],
    lastBatch: [],
    sourceDirty: false,
    memory: [],
    cursor: 0,
    lastWrite: null,
    sessionEdits: {},
    navColumn: 'source' 
  };

  function $(id) { return document.getElementById(id); }

  function readJSON(key, fallback) {
    try {
      var raw = window.localStorage.getItem(key);
      return raw ? JSON.parse(raw) : fallback;
    } catch (err) {
      return fallback;
    }
  }

  function writeJSON(key, value) {
    try {
      window.localStorage.setItem(key, JSON.stringify(value));
      return true;
    } catch (err) {
      return false;
    }
  }

  // The pane knows the build it was opened with (?b=…); build.json on the server
  // says what is deployed. A mismatch is offered as a one-click reload.
  var SELF_BUILD = (function () {
    var m = /[?&]b=([^&]+)/.exec(window.location.search);
    return m ? decodeURIComponent(m[1]) : '';
  })();

  var updateInfo = null;

  function reloadToBuild(build) {
    var url = new URL(window.location.href);
    url.searchParams.set('b', build);
    window.location.replace(url.toString());
  }

  function showUpdateDialog(data) {
    if (!data || !data.build) return;
    updateInfo = data;
    var modal = $('updateModal');
    if (!modal) return;
    $('updateBuild').textContent = '新版本 ' + data.build;
    var list = $('updateNotes');
    list.textContent = '';
    var notes = Array.isArray(data.notes) ? data.notes.slice() : [];
    if (!notes.length) notes = ['功能与体验优化。'];
    notes.forEach(function (note) {
      var li = document.createElement('li');
      li.textContent = String(note || '');
      list.appendChild(li);
    });
    modal.hidden = false;
    try { window.localStorage.setItem('tide.updateSeen', data.build); } catch (err) { /* ignore */ }
    var later = $('btnUpdateLater');
    var now = $('btnUpdateNow');
    if (later) later.onclick = function () { modal.hidden = true; };
    if (now) now.onclick = function () { reloadToBuild(data.build); };
  }

  function applyFeatureFlags(data) {
    var enabled = !(data && data.features && data.features.ai === false);
    if (document.body) document.body.classList.toggle('ai-enabled', enabled);
  }

  function loadFeatureFlags() {
    if (window.location.protocol === 'file:') return;
    fetch('../build.json', { cache: 'no-store' }).then(function (response) {
      return response.ok ? response.json() : null;
    }).then(applyFeatureFlags).catch(function () { applyFeatureFlags(null); });
  }

  function checkForUpdate() {
    if (window.location.protocol === 'file:') return;
    fetch('../build.json', { cache: 'no-store' }).then(function (response) {
      return response.ok ? response.json() : null;
    }).then(function (data) {
      applyFeatureFlags(data);
      // No stamp (pane opened by an older ribbon) is treated as stale, so the
      // update button still appears at least once.
      if (!data || !data.build || data.build === SELF_BUILD) return;
      updateInfo = data;
      var bar = $('updateBar');
      if (bar) {
        bar.hidden = false;
        bar.textContent = '有新版本 · 查看更新';
        bar.onclick = function () { showUpdateDialog(updateInfo || data); };
      }
      var seen = '';
      try { seen = window.localStorage.getItem('tide.updateSeen') || ''; } catch (err) { seen = ''; }
      if (seen !== data.build) showUpdateDialog(data);
    }).catch(function () { /* offline: keep the current pane */ });
  }

  function sheetApp() {
    return (typeof window.Application !== 'undefined' && window.Application) ? window.Application : null;
  }

  function currentSheet() {
    var app = sheetApp();
    return app && app.ActiveSheet ? app.ActiveSheet : null;
  }

  function sheetByName(name) {
    var app = sheetApp();
    if (!app || !name) return currentSheet();
    var book = app.ActiveWorkbook;
    var sheets = book && book.Worksheets;
    if (!sheets) return currentSheet();
    try {
      var direct = sheets.Item(name);
      if (direct && String(direct.Name) === String(name)) return direct;
    } catch (err) { /* some hosts only accept an index */ }
    try {
      var count = sheets.Count;
      for (var i = 1; i <= count; i += 1) {
        var candidate = sheets.Item(i);
        if (candidate && candidate.Name === name) return candidate;
      }
    } catch (err2) { /* fall through */ }
    return currentSheet();
  }

  // Exact lookup for anything that writes: a missing worksheet must stay
  // missing instead of silently resolving to whatever tab is active.
  // Everything that writes must name the workbook and sheet it was captured
  // from. These helpers never fall back to the active sheet.
  function activeBookName() {
    var app = sheetApp();
    var book = app && app.ActiveWorkbook;
    return book && book.Name ? String(book.Name) : '';
  }

  function boundSheet(bookName, sheetName) {
    if (!sheetName) return null;
    var book = activeBookName();
    if (!book) return null;
    if (bookName && String(book) !== String(bookName)) return null;
    return sheetByNameExact(sheetName);
  }

  function cellTextAt(sheet, address) {
    try {
      var v = sheet.Range(address).Value2;
      return v == null ? '' : String(v);
    } catch (err) { return null; }
  }

  function writeVerified(sheet, address, value) {
    try { sheet.Range(address).Value2 = value; } catch (err) { return false; }
    var back = cellTextAt(sheet, address);
    if (back === null) return false;
    return String(back) === String(value == null ? '' : value);
  }

  function sheetByNameExact(name) {
    var app = sheetApp();
    if (!app || !name) return null;
    var book = app.ActiveWorkbook;
    var sheets = book && book.Worksheets;
    if (!sheets) return null;
    try {
      var direct = sheets.Item(name);
      if (direct && String(direct.Name) === String(name)) return direct;
    } catch (err) { /* fall through to the scan */ }
    try {
      var count = sheets.Count;
      for (var i = 1; i <= count; i += 1) {
        var candidate = sheets.Item(i);
        if (candidate && String(candidate.Name) === String(name)) return candidate;
      }
    } catch (err2) { /* fall through */ }
    return null;
  }

  // Reveal a cell reliably: Application.Goto handles activation + scroll in one
  // call; otherwise activate the sheet, select, then scroll the window.
  function revealCell(sheet, address) {
    if (!sheet) return false;
    var app = sheetApp();
    try {
      var cell = sheet.Range(address);
      if (app && typeof app.Goto === 'function') {
        app.Goto(cell, true);
        return true;
      }
    } catch (err) { /* fall back below */ }
    try {
      sheet.Activate();
    } catch (err) { /* already active */ }
    try {
      if (app && app.ActiveWindow && typeof app.ActiveWindow.Activate === 'function') {
        app.ActiveWindow.Activate();
      }
    } catch (err) { /* window may already be frontmost */ }
    try {
      if (app) app.ActiveSheet = sheet;
    } catch (err) { /* read-only in some hosts */ }
    try {
      var target = sheet.Range(address);
      // Activate sets the active cell (the visible cursor); Select sets the
      // highlighted block. Some hosts need Activate before Select takes effect.
      if (typeof target.Activate === 'function') target.Activate();
      target.Select();
      if (app && app.ActiveWindow && typeof app.ActiveWindow.ScrollIntoView === 'function') {
        app.ActiveWindow.ScrollIntoView(target, true);
      }
      return true;
    } catch (err) {
      return false;
    }
  }

  // Click-to-locate for every list that names a row: reveal the cell that the
  // item came from, so the pane always points at something real in the sheet.
  function jumpToRow(row, sheetName, messageEl) {
    var sheet = sheetName ? sheetByName(sheetName) : currentSheet();
    var address = state.settings.targetCol + row;
    var ok = revealCell(sheet, address);
    if (messageEl) {
      messageEl.textContent = ok
        ? '已定位 ' + address + (sheetName ? '（' + sheetName + '）' : '')
        : '定位失败：' + address;
    }
    return ok;
  }

  function jumpToText(text, prefer, messageEl) {
    var sheet = currentSheet();
    var found = findInSheet(sheet, text, prefer);
    if (!found) {
      if (messageEl) messageEl.textContent = '当前表里找不到「' + String(text).slice(0, 20) + '」';
      return false;
    }
    var column = found.foundIn === 'target' ? state.settings.targetCol : state.settings.sourceCol;
    var ok = revealCell(sheet, column + found.row);
    if (messageEl) messageEl.textContent = ok ? '已定位第 ' + found.row + ' 行' : '定位失败：第 ' + found.row + ' 行';
    return ok;
  }

  function activateSheet(sheet) {
    try { if (sheet && sheet.Activate) sheet.Activate(); } catch (err) { /* already active */ }
    return sheet;
  }

  function entrySheet(entry) {
    return sheetByName(entry && entry.sheet ? entry.sheet : state.sheetName);
  }

  function numberToCol(value) {
    var n = Number(value) || 0;
    if (n <= 0) return '';
    var text = '';
    while (n > 0) {
      var rem = (n - 1) % 26;
      text = String.fromCharCode(65 + rem) + text;
      n = Math.floor((n - 1) / 26);
    }
    return text;
  }

  // Column letter of whatever cell is selected in WPS right now.
  function selectedColumnLetter() {
    var app = sheetApp();
    if (!app || !app.Selection) return '';
    try {
      var column = Number(app.Selection.Column);
      if (column > 0) return numberToCol(column);
      var address = String(app.Selection.Address || '');
      var match = /\$?([A-Z]{1,3})\$?\d+/.exec(address);
      if (match) return match[1];
    } catch (err) { /* no selection */ }
    return '';
  }

  function colToNumber(letter) {
    var text = String(letter || '').toUpperCase().replace(/[^A-Z]/g, '');
    var value = 0;
    for (var i = 0; i < text.length; i += 1) value = value * 26 + (text.charCodeAt(i) - 64);
    return value;
  }

  // WPS returns Value2 as a 1-based 2D array; tolerate 0-based arrays too.
  function toGrid(values) {
    if (values === null || values === undefined) return [];
    if (!Array.isArray(values)) return [[values]];
    var oneBased = values[0] === undefined && values[1] !== undefined;
    var rows = oneBased ? values.slice(1) : values;
    return rows.map(function (row) {
      if (!Array.isArray(row)) return [row];
      return oneBased ? row.slice(1) : row;
    });
  }

  // Does this column hold anything below the header row?
  function columnHasData(grid, fromRow, idx) {
    for (var r = Math.max(0, fromRow); r < grid.length; r += 1) {
      if (String(cellText(grid, r, idx) || '').trim()) return true;
    }
    return false;
  }

  function cellText(grid, r, c) {
    var row = grid[r];
    if (!row || c < 0) return '';
    var value = row[c];
    return value === null || value === undefined ? '' : String(value);
  }

  // Real export sheets often carry 2-3 header rows ("导出标记", "标记字段",
  // "字段解释") before data. Treat every leading header-ish row as header.
  // Was a hardcoded literal that drifted from the real build (the bridge probe
  // reported 202611301440 while the pane was running 20261202143735). The pane
  // already knows its build from the ?b= stamp, so report that.
  var BUILD = SELF_BUILD || 'unknown';
  var HEADER_RX = /^(source(\s*text)?(\s*\(old\))?|name|title|desc|weight|en(\s*\(old\))?|字段解释|标记字段|导出标记|中文|原文|备注)$/i;

  function detectHeaderEnd(grid) {
    var last = -1;
    var limit = Math.min(grid.length, 12);
    for (var r = 0; r < limit; r += 1) {
      var line = grid[r] || [];
      var blank = true;
      var headerish = false;
      for (var c = 0; c < line.length; c += 1) {
        var text = String(line[c] == null ? '' : line[c]).trim();
        if (!text) continue;
        blank = false;
        if (HEADER_RX.test(text)) headerish = true;
      }
      if (blank) { last = r; continue; }
      if (headerish) { last = r; continue; }
      break;
    }
    return last;
  }

  // One rule for both callers. These disagreed: the group detector rejected
  // "Source Text (old)", which is exactly the header the TW LanguagePatch export
  // writes, so no column group was found and a save pushed nothing at all.
  function isSourceHeader(text) {
    return /^(source(\s*text)?(\s*\(old\))?|name|原文|源文|中文|zh|chinese)$/i.test(String(text || '').trim());
  }

  // One definition only. A second copy further down used to shadow this one, so
  // the generic aliases below (译文/target/final/approved) never ran. Keeping the
  // language-aware rule that actually shipped; a sheet headed 译文 needs the
  // alias list re-added deliberately, not by accident.

  function isOldTargetHeader(text) {
    var value = String(text || '').trim();
    return /^en\s*\(old\)$/i.test(value) ||
      /^[a-z]{2,3}\s*\((old|alt)\)$/i.test(value) ||
      /^[a-z]{2,3}\s*\(旧\)$/i.test(value) ||
      /^(英文\s*\(旧\)|旧译文|old)$/i.test(value);
  }

  // The header can span several leading rows (export marker, field labels,
  // explanation). Analyze each column across those rows, not just one row.
  function headerColumnInfo(grid, startCol) {
    var limit = Math.min(grid.length, 12);
    var info = {};
    for (var r = 0; r < limit; r += 1) {
      var line = grid[r] || [];
      // The 标记字段 row names the fields ("name", "title"): its cells are not
      // column headers. Counting them made the field column look like a source
      // column, which produced a bogus group and collected the real header row as
      // data (target came back as the literal "TW").
      // Only the field-name row. A 导出标记 row can be a legitimate header row
      // that also carries Source Text / EN, so it must not be skipped.
      if (/^标记字段$/.test(String(line[0] == null ? '' : line[0]).trim())) continue;
      for (var c = 0; c < line.length; c += 1) {
        var text = String(line[c] == null ? '' : line[c]).trim();
        if (!text) continue;
        if (!info[c]) info[c] = { source: false, target: false, old: false, any: false };
        info[c].any = true;
        if (isSourceHeader(text)) info[c].source = true;
        else if (isOldTargetHeader(text)) info[c].old = true;
        else if (isTargetHeader(text)) info[c].target = true;
      }
    }
    return info;
  }

  // Read the header row and report where "Source Text" and "EN" actually are,
  // so a mismatched column mapping can be corrected instead of silently
  // producing nonsense.
  function detectColumns(grid, startCol) {
    var groups = detectColumnGroups(grid, startCol);
    return groups && groups.length ? groups[0] : null;
  }

  // Repeated "Source Text / EN" blocks in one sheet are separate segment
  // groups: B–F, G–K, L–P … Each becomes its own set of segments.
  function detectColumnGroups(grid, startCol) {
    var info = headerColumnInfo(grid, startCol);
    var groups = [];
    var current = null;
    var maxCol = 0;
    Object.keys(info).forEach(function (key) { maxCol = Math.max(maxCol, Number(key)); });
    for (var c = 0; c <= maxCol; c += 1) {
      var col = info[c];
      if (!col) continue;
      if (col.source) {
        current = { sourceIdx: c, targetIdx: -1, oldIdx: -1 };
        groups.push(current);
      } else if (current && col.old && current.oldIdx < 0) {
        current.oldIdx = c;
      } else if (current && col.target && current.targetIdx < 0) {
        current.targetIdx = c;
      }
    }
    var valid = groups.filter(function (group) {
      return group.sourceIdx > -1 && (group.targetIdx > group.sourceIdx || group.oldIdx > group.sourceIdx);
    });
    if (!valid.length) return null;
    return valid.map(function (group) {
      var hasTarget = group.targetIdx > group.sourceIdx;
      var targetIdx = hasTarget ? group.targetIdx : (group.oldIdx + 1);
      var occupied = !hasTarget && !!(info[targetIdx] && info[targetIdx].any);
      return {
        sourceCol: numberToCol(startCol + group.sourceIdx),
        targetCol: numberToCol(startCol + targetIdx),
        oldCol: group.oldIdx > -1 ? numberToCol(startCol + group.oldIdx) : numberToCol(startCol + targetIdx - 1),
        missingTarget: !hasTarget,
        blocked: occupied
      };
    });
  }

  function isTargetHeader(text) {
    var code = state.settings.targetLang || 'en';
    var names = window.TideLangs ? window.TideLangs.headersFor(code) : ['EN'];
    var value = String(text || '').trim();
    for (var i = 0; i < names.length; i += 1) {
      if (value.toLowerCase() === names[i].toLowerCase()) return true;
    }
    return false;
  }

  function sameColumnGroup(a, b) {
    return !!(a && b && String(a.sourceCol) === String(b.sourceCol) &&
      String(a.targetCol) === String(b.targetCol));
  }

  function askColumnGroup(sheetName, groups, force) {
    if (!groups || !groups.length) return null;
    if (!force && groups.length < 2) return groups[0];
    var current = state.perSheetCols[sheetName];
    var currentIndex = 0;
    for (var i = 0; i < groups.length; i += 1) {
      if (sameColumnGroup(current, groups[i])) { currentIndex = i; break; }
    }
    var lines = groups.map(function (g, idx) {
      return (idx + 1) + '. 原文 ' + g.sourceCol + ' / 译文 ' + g.targetCol +
        (g.missingTarget ? '（无译文列）' : '') + (g.blocked ? '（目标格不可写）' : '');
    });
    var answer = window.prompt('检测到当前表有多组源语/目标语列，请选择作为标准的一组：\n\n' +
      lines.join('\n') + '\n\n输入序号 1-' + groups.length + '。', String(currentIndex + 1));
    if (answer === null) {
      showToast('已取消列选择；本次先使用第 1 组，可随时点「识别/选择列」重选。');
      return groups[0];
    }
    var n = parseInt(answer, 10);
    if (!isFinite(n) || n < 1 || n > groups.length) {
      showToast('序号无效；本次先使用第 1 组，可随时点「识别/选择列」重选。');
      return groups[0];
    }
    return groups[n - 1];
  }

  function applyColumnGroup(sheetName, group) {
    if (!sheetName || !group) return;
    state.perSheetCols[sheetName] = group;
    state.settings.sourceCol = group.sourceCol;
    state.settings.targetCol = group.targetCol;
    state.settings.oldCol = group.oldCol;
    if ($('colSource')) $('colSource').value = group.sourceCol;
    if ($('colTarget')) $('colTarget').value = group.targetCol;
    if ($('colOld')) $('colOld').value = group.oldCol;
    writeJSON(K.settings, state.settings);
    writeJSON(K.perSheetCols, state.perSheetCols);
  }

  function renderColumnMapCandidates() {
    var box = $('columnMapCandidates');
    var hint = $('columnMapHint');
    if (!box) return;
    box.textContent = '';
    var sheet = currentSheet();
    if (!sheet) { if (hint) hint.textContent = '未连接工作表。'; return; }
    var used = null, grid = [];
    try { used = sheet.UsedRange; if (used) grid = toGrid(used.Value2); } catch (err) { grid = []; }
    var groups = used ? detectColumnGroups(grid, Number(used.Column) || 1) : null;
    if (!groups || !groups.length) {
      if (hint) hint.textContent = '未识别到表头。请直接输入源语/目标语列字母后应用。';
      return;
    }
    if (hint) hint.textContent = '人工设置优先；识别到 ' + groups.length + ' 组候选。点一组填入，或直接改上面的列字母，再点「应用列映射」。';
    groups.forEach(function (group) {
      var btn = document.createElement('button');
      btn.type = 'button';
      btn.className = 'act ghost';
      btn.textContent = trText('原文') + ' ' + group.sourceCol + ' / ' + trText('译文') + ' ' + group.targetCol;
      btn.addEventListener('click', function () {
        $('columnMapSource').value = group.sourceCol;
        $('columnMapTarget').value = group.targetCol;
        $('columnMapOld').value = group.oldCol || '';
        Array.prototype.forEach.call(box.querySelectorAll('button'), function (b) { b.classList.remove('on'); });
        btn.classList.add('on');
        $('columnMapStatus').textContent = '已填入候选，确认无误后点「应用列映射」。';
      });
      box.appendChild(btn);
    });
  }

  function openColumnMapPanel() {
    var panel = $('columnMapPanel');
    if (!panel) return;
    panel.hidden = false;
    var source = state.settings.sourceCol || 'C';
    var target = state.settings.targetCol || 'F';
    var old = state.settings.oldCol || '';
    var sheet = currentSheet();
    var saved = sheet ? state.perSheetCols[sheet.Name] : null;
    if (sheet && !(saved && saved.manual)) {
      var used = null, grid = [];
      try { used = sheet.UsedRange; if (used) grid = toGrid(used.Value2); } catch (err) { grid = []; }
      var groups = used ? detectColumnGroups(grid, Number(used.Column) || 1) : null;
      if (groups && groups.length) {
        var chosen = groups[0];
        for (var i = 0; i < groups.length; i += 1) {
          if (sameColumnGroup(saved, groups[i])) { chosen = groups[i]; break; }
        }
        source = chosen.sourceCol;
        target = chosen.targetCol;
        old = chosen.oldCol || '';
      }
    }
    $('columnMapSource').value = source;
    $('columnMapTarget').value = target;
    $('columnMapOld').value = old;
    $('columnMapStatus').textContent = '';
    renderColumnMapCandidates();
    $('columnMapSource').focus();
  }

  function closeColumnMapPanel() {
    var panel = $('columnMapPanel');
    if (panel) panel.hidden = true;
  }

  function normalizeColumnLetter(value) {
    var text = String(value == null ? '' : value);
    try { text = text.normalize('NFKC'); } catch (err) { /* older CEF */ }
    text = text.replace(/[\u200B-\u200D\uFEFF]/g, '').toUpperCase();
    // Cyrillic/Greek homoglyphs look identical to Latin letters in the pane.
    var homoglyphs = {
      'А': 'A', 'В': 'B', 'С': 'C', 'Е': 'E', 'Н': 'H', 'К': 'K',
      'М': 'M', 'О': 'O', 'Р': 'P', 'Т': 'T', 'У': 'Y', 'Х': 'X',
      'І': 'I', 'Ј': 'J', 'Ѕ': 'S', 'Ԛ': 'Q', 'Ѵ': 'V',
      'Α': 'A', 'Β': 'B', 'Ε': 'E', 'Ζ': 'Z', 'Η': 'H', 'Ι': 'I',
      'Κ': 'K', 'Μ': 'M', 'Ν': 'N', 'Ο': 'O', 'Ρ': 'P', 'Τ': 'T',
      'Υ': 'Y', 'Χ': 'X'
    };
    text = text.split('').map(function (ch) { return homoglyphs[ch] || ch; }).join('');
    return text.replace(/[^A-Z]/g, '').slice(0, 3);
  }

  function applyManualColumnMap() {
    var sheet = currentSheet();
    if (!sheet) { showToast('未连接工作表'); return; }
    var source = normalizeColumnLetter($('columnMapSource').value);
    var target = normalizeColumnLetter($('columnMapTarget').value);
    var old = normalizeColumnLetter($('columnMapOld').value);
    $('columnMapSource').value = source;
    $('columnMapTarget').value = target;
    $('columnMapOld').value = old;
    if (!/^[A-Z]{1,3}$/.test(source) || !/^[A-Z]{1,3}$/.test(target)) {
      $('columnMapStatus').textContent = '列字母无效，例如 C、F、AA。';
      return;
    }
    if (source === target) {
      $('columnMapStatus').textContent = '源语列和目标语列不能相同。';
      return;
    }
    if (old && !/^[A-Z]{1,3}$/.test(old)) {
      $('columnMapStatus').textContent = '旧译文列字母无效。';
      return;
    }
    applyColumnGroup(sheet.Name, { sourceCol: source, targetCol: target, oldCol: old || '' });
    state.perSheetCols[sheet.Name] = { sourceCol: source, targetCol: target, oldCol: old || '', manual: true };
    writeJSON(K.perSheetCols, state.perSheetCols);
    $('columnMapStatus').textContent = '已应用（人工优先）：原文 ' + source + ' / 译文 ' + target;
    closeColumnMapPanel();
    loadEntries(); renderEntry();
    showToast('已应用列映射：原文 ' + source + ' / 译文 ' + target);
  }

  function buildRows(sheetOverride, silent, forTerms) {
    var sheet = sheetOverride || currentSheet();
    if (!sheet) return { error: 'not-in-wps' };
    var used = sheet.UsedRange;
    if (!used) return { rows: [], sheetName: sheet.Name };
    var grid = toGrid(used.Value2);
    var startRow = Number(used.Row) || 1;
    var startCol = Number(used.Column) || 1;
    var srcIdx = colToNumber(state.settings.sourceCol) - startCol;
    var tgtIdx = colToNumber(state.settings.targetCol) - startCol;
    var headerAt = detectHeaderEnd(grid);

    // Explicit user mapping wins. Otherwise the header is the source of truth:
    // every Source Text / EN pair becomes a group.
    var saved = state.perSheetCols[sheet.Name];
    var groups = null;
    if (saved && saved.manual && saved.sourceCol && saved.targetCol) {
      groups = [saved];
    } else {
      groups = detectColumnGroups(grid, startCol);
    }
    if (groups && groups.length) {
      var chosen = null;
      for (var gi = 0; gi < groups.length; gi += 1) {
        if (sameColumnGroup(state.perSheetCols[sheet.Name], groups[gi])) { chosen = groups[gi]; break; }
      }
      if (!chosen && groups.length > 1) chosen = askColumnGroup(sheet.Name, groups, false);
      if (!chosen) chosen = groups[0];
      groups = [chosen];
      if (!silent) applyColumnGroup(sheet.Name, chosen);
      state.perSheetCols[sheet.Name] = chosen;
    } else {
      groups = [{ sourceCol: state.settings.sourceCol, targetCol: state.settings.targetCol, oldCol: state.settings.oldCol }];
    }

    var rows = [];
    groups.forEach(function (group, groupIndex) {
      var groupSrc = colToNumber(group.sourceCol) - startCol;
      var groupTgt = colToNumber(group.targetCol) - startCol;
      var noteIdx = -1;
      if (forTerms) {
        var manualNote = readJSON(termNoteKey(sheet), '');
        if (manualNote) noteIdx = colToNumber(manualNote) - startCol;
        else for (var h = 0; h <= headerAt && noteIdx < 0; h += 1) {
          noteIdx = termNoteColumn(grid[h] || [], groupSrc, groupTgt);
        }
        if (noteIdx === groupSrc || noteIdx === groupTgt) noteIdx = -1;
      }
      for (var r = headerAt + 1; r < grid.length; r += 1) {
        var source = cellText(grid, r, groupSrc);
        if (!source.trim()) continue;
        rows.push({
          row: startRow + r,
          sheet: sheet.Name,
          group: groupIndex,
          sourceCol: group.sourceCol,
          targetCol: group.targetCol,
          oldCol: group.oldCol,
          missingTarget: !!group.missingTarget,
          blocked: !!group.blocked,
          source: source,
          // A blocked group has no EN column; never mirror the neighbour's text.
          target: group.blocked ? '' : (groupTgt >= 0 ? cellText(grid, r, groupTgt) : '')
        });
        if (forTerms && noteIdx >= 0) rows[rows.length - 1].note = cellText(grid, r, noteIdx).trim();
      }
    });
    rows.sort(function (a, b) { return (a.row - b.row) || (a.group - b.group); });
    return {
      rows: rows,
      sheetName: sheet.Name,
      headerEnd: headerAt,
      groups: groups
    };
  }

  // ---------- encrypted archive ----------

  async function saveArchive() {
    if (!state.unlocked || !state.passphrase) return false;
    var staging = K.archive + '.staging';
    try {
      var blob = await window.TideCrypto.encrypt(state.passphrase, JSON.stringify(state.archive));
      var text = JSON.stringify(blob);
      window.localStorage.setItem(staging, text);
      // A version that cannot be read back is not a recoverable version.
      var readBack = window.localStorage.getItem(staging);
      if (!readBack || readBack !== text) throw new Error('回读失败');
      var decoded = await window.TideCrypto.decrypt(state.passphrase, JSON.parse(readBack));
      var check = JSON.parse(decoded);
      if (!check || !Array.isArray(check.history)) throw new Error('回读内容不完整');
      window.localStorage.setItem(K.archive, text);
      window.localStorage.removeItem(staging);
      var confirm = window.localStorage.getItem(K.archive);
      if (!confirm || confirm !== text) throw new Error('切换后回读失败');
      return true;
    } catch (err) {
      // Keep the previous good version: only the staging copy is dropped.
      try { window.localStorage.removeItem(staging); } catch (e2) { /* ignore */ }
      $('lockStatus').textContent = '归档写入失败（已保留上一个有效版本）：' + err.message;
      return false;
    }
  }

  async function unlockArchive(password) {
    var raw = window.localStorage.getItem(K.archive);
    if (!raw) throw new Error('尚未设置归档口令');
    var text = await window.TideCrypto.decrypt(password, JSON.parse(raw));
    state.archive = JSON.parse(text);
    state.passphrase = password;
    state.unlocked = true;
  }

  async function createArchive(password) {
    state.archive = { history: [], snapshot: {} };
    state.passphrase = password;
    state.unlocked = true;
    await saveArchive();
  }

  function lockArchive() {
    state.passphrase = null;
    state.unlocked = false;
    state.archive = { history: [], snapshot: {} };
    renderLock();
    renderHistory();
  }

  function archiveChanges(sheetName, result) {
    if (!state.unlocked) return 0;
    var snapshot = state.archive.snapshot;
    var history = state.archive.history;
    var changed = 0;
    var stamp = new Date().toISOString();
    result.rows.forEach(function (row) {
      [[state.settings.sourceCol, row.source], [state.settings.targetCol, row.target]].forEach(function (pair) {
        var key = sheetName + '!' + pair[0] + row.row;
        var before = Object.prototype.hasOwnProperty.call(snapshot, key) ? snapshot[key] : null;
        if (before !== null && before !== pair[1]) {
          history.push({ ts: stamp, sheet: sheetName, cell: pair[0] + row.row, before: before, after: pair[1] });
          changed += 1;
        }
        snapshot[key] = pair[1];
      });
    });
    if (history.length > HISTORY_LIMIT) history.splice(0, history.length - HISTORY_LIMIT);
    return changed;
  }

  // ---------- rendering ----------

  function textNode(tag, text, cls) {
    var el = document.createElement(tag);
    if (cls) el.className = cls;
    el.textContent = text;
    return el;
  }

  function highlighted(source, matches) {
    var wrap = document.createElement('span');
    wrap.className = 'zh';
    var cursor = 0;
    matches.forEach(function (hit) {
      var start = source.indexOf(hit.matched, cursor);
      if (start < 0) return;
      if (start > cursor) wrap.appendChild(document.createTextNode(source.slice(cursor, start)));
      var mark = document.createElement('mark');
      mark.textContent = hit.matched;
      wrap.appendChild(mark);
      cursor = start + hit.matched.length;
    });
    if (cursor < source.length) wrap.appendChild(document.createTextNode(source.slice(cursor)));
    return wrap;
  }

  function renderMatches() {
    var table = $('matchTable');
    var body = table.tBodies[0];
    body.textContent = '';
    $('matchCount').textContent = state.scanned.length
      ? trFormat('match.rows', '{count} 行命中', { count: state.scanned.length })
      : tr('match.none', '无命中');
    $('matchEmpty').hidden = state.scanned.length > 0;
    table.hidden = state.scanned.length === 0;
    state.scanned.forEach(function (row) {
      var tr = document.createElement('tr');
      tr.dataset.row = String(row.row);
      tr.appendChild(textNode('td', (row.targetCol || state.settings.targetCol) + row.row, 'num'));
      var tdSource = document.createElement('td');
      tdSource.appendChild(highlighted(row.source, row.matches));
      tr.appendChild(tdSource);
      var tdPair = document.createElement('td');
      row.matches.forEach(function (match) {
        var pair = textNode('div', (match.zh || '') + ' → ' + (match.en || '—'), 'pair');
        if (match.note) pair.appendChild(textNode('div', match.note, 'term-note'));
        tdPair.appendChild(pair);
      });
      tr.appendChild(tdPair);
      var tdCopy = document.createElement('td');
      var copyBtn = document.createElement('button');
      copyBtn.className = 'act ghost';
      copyBtn.textContent = trText('复制');
      copyBtn.addEventListener('click', function () {
        var pairs = row.matches.map(function (m) { return m.zh + ' → ' + m.en; }).join('\n');
        copyText(pairs).then(function (ok) {
          copyBtn.textContent = ok ? '已复制' : '失败';
          window.setTimeout(function () { copyBtn.textContent = trText('复制'); }, 1500);
        });
      });
      tdCopy.appendChild(copyBtn);
      tr.appendChild(tdCopy);
      tr.appendChild(textNode('td', row.target || '—', 'hint'));
      tr.classList.add('rowlink');
      tr.addEventListener('click', function (event) {
        if (event.target && event.target.tagName === 'BUTTON') return;
        revealCell(currentSheet(), state.settings.sourceCol + row.row);
        $('matchCount').textContent = '已定位第 ' + row.row + ' 行';
      });
      body.appendChild(tr);
    });
  }

  function currentTermQuery() {
    var el = $('termSearch');
    return el ? String(el.value || '').trim() : '';
  }

  // Substring first; when that finds nothing, fall back to similarity so a
  // partial or mistyped word still surfaces something.
  function filterTerms(query) {
    var list = currentTerms();
    var q = query.toLowerCase();
    if (!q) return { rows: list, fuzzy: false };
    var direct = list.filter(function (t) {
      return String(t.zh || '').toLowerCase().indexOf(q) > -1 ||
             String(t.en || '').toLowerCase().indexOf(q) > -1 ||
             String(t.note || '').toLowerCase().indexOf(q) > -1;
    });
    if (direct.length) return { rows: direct, fuzzy: false };
    var scored = [];
    list.forEach(function (t) {
      var score = Math.max(
        window.TideEngine.similarity(query, t.zh || ''),
        window.TideEngine.similarity(query, t.en || '')
      );
      if (score >= 0.34) scored.push({ term: t, score: score });
    });
    scored.sort(function (a, b) { return b.score - a.score; });
    return { rows: scored.slice(0, 60).map(function (x) { return x.term; }), fuzzy: true };
  }

  // Notes are read-only. Their mapping must not change the translation write target.
  function termNoteKey(sheet) {
    var file = '';
    try {
      var book = sheet && sheet.Parent;
      file = book && (book.FullName || book.Name) || '';
    } catch (err) { /* A protected sheet can hide its parent workbook. */ }
    return 'tide.noteColumn.' + JSON.stringify([file, sheet && sheet.Name || '']);
  }

  // Re-read the sheet with whatever column letters are in the inputs right now,
  // so a mapping change is visible without visiting 设置 → 保存 first.
  function syncTermColumns() {
    state.termSheetRows = [];
    if ($('termColNote')) $('termColNote').value = readJSON(termNoteKey(currentSheet()), '');
    if ($('termColSource')) $('termColSource').value = state.settings.sourceCol || 'C';
    if ($('termColTarget')) $('termColTarget').value = state.settings.targetCol || 'F';
  }

  function readTermColumns() {
    var src = (($('termColSource') && $('termColSource').value) || state.settings.sourceCol || 'C').toUpperCase();
    var tgt = (($('termColTarget') && $('termColTarget').value) || state.settings.targetCol || 'F').toUpperCase();
    state.settings.sourceCol = src;
    state.settings.targetCol = tgt;
    writeJSON(K.settings, state.settings);
    if ($('colSource')) $('colSource').value = src;
    if ($('colTarget')) $('colTarget').value = tgt;
    return { src: src, tgt: tgt };
  }

  function markTermColumnsManual() {
    var cols = readTermColumns();
    var sheet = currentSheet();
    if (!sheet) return;
    state.perSheetCols[sheet.Name] = {
      sourceCol: state.settings.sourceCol,
      targetCol: state.settings.targetCol,
      oldCol: state.settings.oldCol || '',
      manual: true
    };
    writeJSON(K.perSheetCols, state.perSheetCols);
    state.termSheetRows = [];
    if ($('termRefreshStatus')) {
      $('termRefreshStatus').textContent = '已启用人工列映射：源文 ' +
        state.settings.sourceCol + ' / 译文 ' + state.settings.targetCol + '；点「刷新」重新统计。';
    }
    return cols;
  }

  function refreshTermsFromSheet() {
    var cols = readTermColumns();
    var src = cols.src;
    var tgt = cols.tgt;

    var result = buildRows(null, false, true);
    if (result.error) {
      $('termRefreshStatus').textContent = '未连接 WPS，无法刷新。';
      renderTerms();
      return;
    }
    state.termSheetRows = result.rows;
    state.scanned = window.TideEngine.scanRows(result.rows, state.matchTerms);
    var hitRows = state.scanned.length;
    var hitTerms = 0;
    state.scanned.forEach(function (row) { hitTerms += row.matches.length; });
    renderTerms();
    $('termRefreshStatus').textContent = '已刷新「' + (result.sheetName || '当前表') + '」：' +
      result.rows.length + ' 条原文，' + hitRows + ' 行命中（' + src + '→' + tgt + '），共 ' + hitTerms + ' 个术语命中。';
  }

  function termSheetRowsForQuery(query) {
    var rows = state.termSheetRows;
    if (rows && rows.length && rows[0].sheet !== activeSheetName()) rows = [];
    if (!rows || !rows.length) {
      var result = buildRows(null, false, true);
      if (result && !result.error) {
        rows = result.rows;
        state.termSheetRows = rows;
      } else {
        return [];
      }
    }
    var q = String(query || '').toLowerCase();
    if (!q) return [];
    return rows.filter(function (row) {
      return String(row.source || '').toLowerCase().indexOf(q) > -1 ||
        String(row.target || '').toLowerCase().indexOf(q) > -1 ||
        String(row.note || '').toLowerCase().indexOf(q) > -1;
    }).slice(0, 300);
  }

  function appendNote(row, note) {
    var cell = textNode('td', note || '', 'term-note');
    if (note) cell.title = note;
    // Selecting or copying a note must not jump the workbook to another cell.
    cell.addEventListener('click', function (event) { event.stopPropagation(); });
    row.appendChild(cell);
  }

  function renderTermSheetRows(rows, query) {
    var table = $('termTable');
    var body = table.tBodies[0];
    body.textContent = '';
    var targetCol = state.settings.targetCol || '译文';
    if ($('termTargetHeader')) $('termTargetHeader').textContent = targetCol + ' 列';
    $('termCount').textContent = rows.length + ' 行 · 当前表';
    table.hidden = false;
    $('termEmpty').hidden = true;
    var annotated = Object.create(null);
    var notes = Object.create(null);
    var related = [];
    var q = String(query || '').toLowerCase();
    currentTerms().forEach(function (term) {
      if (!term.note) return;
      var key = term.zh + '\u0000' + term.en;
      notes[key] = term.note;
      if (related.length < 300 && [term.zh, term.en, term.note].some(function (v) {
        return String(v || '').toLowerCase().indexOf(q) >= 0;
      })) related.push(term);
    });
    rows.forEach(function (row) {
      var tr = document.createElement('tr');
      tr.appendChild(textNode('td', row.source || ''));
      tr.appendChild(textNode('td', row.target || '—'));
      var key = row.source + '\u0000' + row.target;
      appendNote(tr, row.note || notes[key]);
      if (!row.note || row.note === notes[key]) annotated[key] = true;
      tr.classList.add('rowlink');
      tr.addEventListener('click', function (event) {
        if (event.target && event.target.tagName === 'BUTTON') return;
        jumpToRow(row.row, row.sheet, $('termEmpty'));
      });
      body.appendChild(tr);
    });
    // Keep sheet results first without hiding glossary notes for partial matches.
    var extra = related.filter(function (term) { return !annotated[term.zh + '\u0000' + term.en]; });
    if (extra.length) {
      var heading = document.createElement('tr');
      var label = textNode('td', tr('tab.terms', '术语') + ' · ' + extra.length, 'term-note-group');
      label.colSpan = 3;
      heading.appendChild(label);
      body.appendChild(heading);
      extra.forEach(function (term) { appendTermRow(body, term); });
    }
  }

  function appendTermRow(body, term) {
    var row = document.createElement('tr');
    row.appendChild(textNode('td', term.zh || ''));
    row.appendChild(textNode('td', term.en || '—'));
    appendNote(row, term.note);
    row.classList.add('rowlink');
    row.addEventListener('click', function () { jumpToText(term.zh, 'source', $('termEmpty')); });
    body.appendChild(row);
  }

  function renderTerms() {
    renderLocalTermField();
    var table = $('termTable');
    if (!table) return;
    var body = table.tBodies[0];
    body.textContent = '';
    var query = currentTermQuery();
    if (query) {
      var sheetRows = termSheetRowsForQuery(query);
      if (sheetRows.length) { renderTermSheetRows(sheetRows, query); return; }
    }
    var total = currentTerms().length;
    var langProfile = window.TideLangs ? window.TideLangs.get(state.settings.targetLang || 'en') : null;
    var langName = langProfile ? (langProfile.native || langProfile.name) : '';
    if ($('termTargetHeader')) $('termTargetHeader').textContent = langName || '译文';
    if (!total) {
      $('termCount').textContent = tr('term.notImported', '术语表未导入');
      $('termEmpty').hidden = false;
      table.hidden = true;
      return;
    }
    var result = filterTerms(query);
    var rows = result.rows.slice(0, 300);
    $('termCount').textContent = (query
      ? trFormat('term.filteredCount', '{shown} / {total} 条', { shown: rows.length, total: total }) + (result.fuzzy ? ' · ' + tr('term.fuzzy', '近似匹配') : '')
      : trFormat(total === 1 ? 'term.totalCountOne' : 'term.totalCount', '{count} 条术语', { count: total })) + (langName ? ' · ' + langName : '');
    table.hidden = rows.length === 0;
    $('termEmpty').hidden = rows.length > 0;
    $('termEmpty').textContent = query ? tr('term.noMatch', '没有匹配的术语，换个词试试。') : tr('term.isEmpty', '术语表为空。');
    rows.forEach(function (term) { appendTermRow(body, term); });
  }

  var TERM_DB = 'tide.terms';
  var TERM_DB_STORE = 'payload';

  function openTermDb() {
    return new Promise(function (resolve, reject) {
      if (!window.indexedDB) { reject(new Error('indexedDB unavailable')); return; }
      var request = window.indexedDB.open(TERM_DB, 1);
      request.onupgradeneeded = function () {
        if (!request.result.objectStoreNames.contains(TERM_DB_STORE)) {
          request.result.createObjectStore(TERM_DB_STORE);
        }
      };
      request.onsuccess = function () { resolve(request.result); };
      request.onerror = function () { reject(request.error || new Error('indexedDB open failed')); };
    });
  }

  function persistTermStoreIdb(payload) {
    openTermDb().then(function (db) {
      var tx = db.transaction(TERM_DB_STORE, 'readwrite');
      tx.objectStore(TERM_DB_STORE).put(payload, 'active');
      tx.oncomplete = function () { db.close(); };
      tx.onerror = function () { db.close(); };
    }).catch(function () { /* localStorage remains the primary store */ });
  }

  function readTermStoreIdb() {
    return openTermDb().then(function (db) {
      return new Promise(function (resolve, reject) {
        var tx = db.transaction(TERM_DB_STORE, 'readonly');
        var request = tx.objectStore(TERM_DB_STORE).get('active');
        request.onsuccess = function () { resolve(request.result || null); };
        request.onerror = function () { reject(request.error); };
        tx.oncomplete = function () { db.close(); };
      });
    });
  }

  function persistTerms(meta) {
    // Full localization workbooks can carry 70k+ terms. Keep the persisted
    // payload compact; if localStorage quota is exceeded, use IndexedDB.
    var compact = (state.terms || []).map(function (term) {
      var item = { zh: term.zh, en: term.en, lang: term.lang || 'en', status: term.status || 'approved' };
      if (term.note) item.note = term.note;
      if (term.variants && term.variants.length) item.variants = term.variants;
      return item;
    });
    var payload = { meta: meta || null, terms: compact, savedAt: new Date().toISOString() };
    try {
      window.localStorage.setItem(K.termStore, JSON.stringify(payload));
      return true;
    } catch (err) {
      persistTermStoreIdb(payload);
      return false;
    }
  }

  function loadTermStoreFromIdb() {
    if (!window.indexedDB || state.terms.length) return;
    readTermStoreIdb().then(function (payload) {
      if (!payload || !Array.isArray(payload.terms) || state.nas.token) return;
      // The bundled fallback can finish loading before IndexedDB. Replace it
      // only when the current terms are just that fallback, not a real import.
      var onlyBundled = !state.terms.length || (!state.termsMeta && state.bundledMeta);
      if (!onlyBundled) return;
      var terms = window.TideEngine.parseTermbase(payload.terms);
      if (!terms.length) return;
      state.preNasTerms = terms.slice();
      state.preNasMeta = payload.meta || { count: terms.length, source: '本机保存' };
      writeJSON(K.termMode, 'local');
      setTerms(terms, state.preNasMeta);
      renderTermSource();
      renderTerms();
      loadEntries();
      renderEntry();
    }).catch(function () { /* no IndexedDB fallback available */ });
  }

  function loadSavedTerms() {
    try {
      var raw = window.localStorage.getItem(K.termStore);
      if (raw) {
        var saved = JSON.parse(raw);
        if (saved && Array.isArray(saved.terms) && saved.terms.length) {
          setTerms(window.TideEngine.parseTermbase(saved.terms), saved.meta || { count: saved.terms.length, source: '本机保存' });
          return true;
        }
      }
      // migrate a termbase imported by an older build
      var legacy = window.localStorage.getItem(K.terms);
      if (legacy) {
        var list = window.TideEngine.parseTermbase(JSON.parse(legacy));
        if (list.length) {
          setTerms(list, { count: list.length, source: '旧版本导入' });
          persistTerms(state.termsMeta);
          window.localStorage.removeItem(K.terms);
          return true;
        }
      }
    } catch (err) { /* corrupted store: fall back to the bundled termbase */ }
    return false;
  }

  // Entries flagged needs_review carry notes or several variants in the English
  // column; they would produce false matches, so they stay visible but unused.
  function currentTerms() {
    var lang = state.settings.targetLang || 'en';
    return (state.terms || []).filter(function (term) {
      return (term.lang || 'en') === lang;
    });
  }

  function setTerms(list, meta) {
    state.terms = list || [];
    state.termsMeta = meta || null;
    state.matchTerms = currentTerms().filter(function (term) {
      return term.status !== 'needs_review';
    });
  }

  function readNasTermCache() {
    var cache = readJSON(K.nasTermCache, null);
    if (!cache || typeof cache !== 'object' || !cache.projects || typeof cache.projects !== 'object') return null;
    return cache;
  }

  function saveNasTermCache(cache) {
    try {
      cache.updatedAt = new Date().toISOString();
      writeJSON(K.nasTermCache, cache);
    } catch (err) { /* quota or disabled storage: keep the in-memory glossary */ }
  }

  function cacheEntry(pid) {
    var cache = readNasTermCache();
    if (!cache) return null;
    var key = String(pid || cache.activeProject || '');
    if (!key && Object.keys(cache.projects).length) key = Object.keys(cache.projects)[0];
    var entry = key ? cache.projects[key] : null;
    return entry && Array.isArray(entry.terms) ? entry : null;
  }

  function cacheIsFresh(entry) {
    if (!entry || !entry.fetchedAt) return false;
    var at = new Date(entry.fetchedAt).getTime();
    return !isNaN(at) && (Date.now() - at) < NAS_TERM_CACHE_TTL;
  }

  function cacheProjectTerms(project, terms, version) {
    var cache = readNasTermCache() || { projects: {} };
    var key = String(project.id);
    var now = new Date().toISOString();
    cache.activeProject = key;
    cache.projects[key] = {
      id: project.id,
      name: project.name || ('项目 ' + project.id),
      lang: project.lang || state.settings.targetLang || 'en',
      terms: terms || [],
      version: Number(version || 0),
      fetchedAt: now
    };
    saveNasTermCache(cache);
  }

  function currentTermMode() {
    var mode = readJSON(K.termMode, 'nas');
    return mode === 'local' ? 'local' : 'nas';
  }

  function captureLocalTerms() {
    if (state.preNasTerms === null) {
      state.preNasTerms = (state.terms || []).slice();
      state.preNasMeta = state.termsMeta;
    }
  }

  function applyCachedNasTerms(pid) {
    var cache = readNasTermCache();
    if (!cache) return false;
    var key = String(pid || cache.activeProject || '');
    if (!key && Object.keys(cache.projects).length) key = Object.keys(cache.projects)[0];
    var entry = key ? cache.projects[key] : null;
    if (!entry || !Array.isArray(entry.terms) || !entry.terms.length && !entry.name) return false;
    state.nas.cacheProject = String(entry.id);
    setTerms(entry.terms, {
      projectId: entry.id,
      source: tr('term.nasCache', 'NAS 缓存') + ' · ' + (entry.name || ('项目 ' + entry.id)),
      count: entry.terms.length,
      cached: true,
      cachedAt: entry.fetchedAt,
      version: entry.version || 0
    });
    renderTermSource();
    renderTerms();
    renderLocalTermField();
    return true;
  }

  function setTermMode(mode) {
    if (state.nas && (state.nas.token || state.nas.termProject)) return false;
    var next = mode === 'local' ? 'local' : 'nas';
    writeJSON(K.termMode, next);
    if (next === 'local') {
      state.nas.cacheProject = '';
      captureLocalTerms();
      setTerms(state.preNasTerms || [], state.preNasMeta);
      renderTermSource();
      renderTerms();
    } else {
      if (!applyCachedNasTerms()) {
        showToast('本机还没有 NAS 术语缓存');
      }
    }
    renderLocalTermField();
    return true;
  }

  function suspendLocalTermsForNas() {
    if (!state.nas.token) return;
    captureLocalTerms();
    writeJSON(K.termMode, 'nas');
    // Show the last NAS cache while the fresh glossary syncs; never fall back
    // to the local glossary once a NAS session exists.
    if (!applyCachedNasTerms(state.nas.termProject)) {
      setTerms([], { projectId: "pending", source: "NAS · 连接中", count: 0 });
    }
    renderTermSource();
    renderTerms();
    renderLocalTermField();
  }

  function renderLocalTermField() {
    var field = $('localTermField'), status = $('localTermState');
    if (!field) return;
    // While NAS is connected, only the NAS project glossary is shown.
    var nasOnline = !!(state.nas && (state.nas.token || state.nas.termProject));
    field.hidden = nasOnline;
    if (nasOnline || !status) return;
    var cache = readNasTermCache();
    var key = cache && (cache.activeProject || (Object.keys(cache.projects || {})[0] || ''));
    var entry = key && cache ? cache.projects[key] : null;
    var mode = currentTermMode();
    if (!entry) mode = 'local';
    var sw = $('btnSwitchTermSource');
    if (sw) {
      sw.hidden = false;
      sw.disabled = !entry;
      sw.title = entry
        ? (mode === 'nas' ? '当前：NAS 缓存；点击切换到本地术语表' : '当前：本地术语表；点击切换到 NAS 缓存')
        : '还没有 NAS 缓存，无法切换';
    }
    if (mode === 'nas' && entry) {
      status.textContent = (entry.terms || []).length + ' ' + tr('term.items', '条') + ' · ' + tr('term.nasCache', 'NAS 缓存');
      var cacheState = $('nasCacheState');
      if (cacheState) {
        var fresh = cacheIsFresh(entry);
        cacheState.textContent = tr('term.nasCache', 'NAS 缓存') + ': ' + (entry.name || '') +
          (entry.fetchedAt ? ' · ' + localStamp(entry.fetchedAt) : '') +
          (fresh ? ' · ' + tr('term.fresh', '24 小时内有效') : ' · ' + tr('term.stale', '已超过 24 小时，登录 NAS 后自动刷新'));
      }
    } else {
      var meta = state.termsMeta;
      if (meta && !meta.projectId) {
        status.textContent = (meta.count || state.terms.length) + ' ' + tr('term.items', '条') + ' · ' + tr('term.onDevice', '本机');
      } else {
        status.textContent = state.terms.length
          ? (state.terms.length + ' ' + tr('term.items', '条') + ' · ' + tr('term.localShort', '本地术语'))
          : tr('term.localNotImported', '未导入本地术语');
      }
      var cs = $('nasCacheState');
      if (cs) cs.textContent = entry
        ? tr('term.localMode', '本地术语表模式：不会使用 NAS 缓存。')
        : tr('term.noCache', '还没有 NAS 缓存。');
    }
  }

  function importLocalTermsFile(file, done) {
    if (!file) return;
    if (!/\.(json|xlsx|xls|txt)$/i.test(file.name)) {
      var unsupported = new Error('仅支持 JSON、XLSX、XLS、TXT 术语文件。');
      if (done) done(null, null, unsupported);
      else showToast(unsupported.message);
      return;
    }
    if (state.nas && (state.nas.token || state.nas.termProject)) {
      showToast('NAS 术语库优先，请断开 NAS 后再导入本地术语');
      return;
    }
    var isSheet = /\.(xlsx|xls)$/i.test(file.name);
    var isTxt = /\.txt$/i.test(file.name);
    var reader = new FileReader();
    reader.onload = function () {
      try {
        var parsed = isSheet
          ? parseWorkbook(reader.result)
          : isTxt
            ? window.TideEngine.parseTermTxt(String(reader.result), state.settings.targetLang || 'en')
            : window.TideEngine.parseTermbase(JSON.parse(String(reader.result)), state.settings.targetLang);
        if (!parsed.length) throw new Error('没有解析到有效术语；TXT 每行需要“源语 TAB 译文”。');
        var langCode = state.settings.targetLang || 'en';
        var terms = parsed.map(function (term) {
          term.lang = term.lang || langCode;
          return term;
        });
        var meta = { source: file.name, count: terms.length, importedAt: new Date().toISOString() };
        // A fresh local import is an explicit local-mode choice.
        state.nas.cacheProject = '';
        state.preNasTerms = terms.slice();
        state.preNasMeta = meta;
        writeJSON(K.termMode, 'local');
        setTerms(terms, meta);
        persistTerms(meta);
        renderTermSource();
        renderTerms();
        if (done) done(terms, meta);
      } catch (err) {
        if (done) done(null, null, err);
        else showToast('导入失败：' + err.message);
      }
    };
    if (isSheet) reader.readAsArrayBuffer(file);
    else reader.readAsText(file, 'utf-8');
  }

  function renderTermLangSelect() {
    var select = $('termLangSelect');
    if (!select || !window.TideLangs) return;
    select.textContent = '';
    window.TideLangs.list.forEach(function (lang) {
      if (lang.code === 'zh') return;
      var option = document.createElement('option');
      option.value = lang.code;
      option.textContent = lang.native || lang.name;
      option.title = lang.name;
      option.selected = lang.code === (state.settings.targetLang || 'en');
      select.appendChild(option);
    });
    select.value = state.settings.targetLang || 'en';
    select.onchange = function () { setTargetLanguage(select.value); };
  }

  function setTargetLanguage(code) {
    if (!window.TideLangs || !code) return;
    var lang = window.TideLangs.get(code);
    state.settings.targetLang = lang.code;
    writeJSON(K.settings, state.settings);
    if ($('targetLang')) $('targetLang').value = lang.code;
    saveColumnsToProfile();
    refreshTermLanguage();
    renderTermLangSelect();
    if ($('termRefreshStatus')) {
      $('termRefreshStatus').textContent = trFormat('term.langSet', '目标语言：{lang}', { lang: lang.native || lang.name });
    }
  }

  function refreshTermLanguage() {
    state.termSheetRows = [];
    setTerms(state.terms, state.termsMeta);
    renderTerms();
    loadEntries();
    renderEntry();
  }

  function tr(key, fallback) {
    var value = window.TideI18n && window.TideI18n.t ? window.TideI18n.t(key) : '';
    return value || fallback;
  }

  // Buttons built at runtime are not covered by the static pass: translate the
  // source string at creation time using the same map the panel uses.
  function trText(zh) {
    if (currentLangIsZh()) return zh;
    var map = (window.TideI18nStatic || {})[(window.TideI18n && window.TideI18n.lang) || 'zh'];
    return (map && map[zh]) || zh;
  }

  function currentLangIsZh() {
    return !window.TideI18n || !window.TideI18n.lang || window.TideI18n.lang === 'zh';
  }

  function trFormat(key, fallback, values) {
    var text = tr(key, fallback);
    Object.keys(values || {}).forEach(function (name) {
      text = text.split('{' + name + '}').join(String(values[name]));
    });
    return text;
  }

  function localStamp(iso) {
    var d = new Date(iso);
    if (isNaN(d.getTime())) return '';
    function two(n) { return (n < 10 ? '0' : '') + n; }
    return d.getFullYear() + '-' + two(d.getMonth() + 1) + '-' + two(d.getDate()) +
      ' ' + two(d.getHours()) + ':' + two(d.getMinutes());
  }

  function renderTermSourceBox() {
    var box = $('termSourceBox'), value = $('termSourceValue'), detail = $('termSourceDetail');
    if (!box || !value || !detail) return;
    var meta = state.termsMeta;
    var mode = 'none';
    var title = tr('term.notLoaded', '尚未加载');
    var note = '打开术语页后自动识别 NAS 项目、缓存或本地术语。';
    if (meta && meta.projectId) {
      var count = Number(meta.count || state.terms.length || 0);
      if (meta.cached) {
        mode = 'nas';
        title = tr('term.nasCache', 'NAS 缓存');
        note = (meta.source || tr('term.nasCache', 'NAS 缓存')) + ' · ' + count + ' ' + (count === 1 ? tr('term.itemOne', '条') : tr('term.items', '条')) +
          (meta.cachedAt ? ' · ' + tr('term.cachedAt', '缓存于') + ' ' + localStamp(meta.cachedAt) : '');
      } else {
        mode = 'nas';
        title = tr('term.nasProject', 'NAS 项目术语表');
        note = (meta.source || tr('term.projectGlossary', '项目术语表')) + ' · ' + count + ' ' + tr('term.items', '条') + ' · ' + tr('term.synced', '已同步');
      }
    } else if (meta) {
      mode = 'local';
      title = tr('term.local', '本地术语表');
      note = (state.terms.length || meta.count || 0) + ' ' + tr('term.items', '条') + ' · ' + (meta.source || tr('term.imported', '本机导入')) +
        (meta.importedAt ? ' · ' + localStamp(meta.importedAt) : '') + ' · ' + tr('term.onDevice', '本机');
    } else if (state.bundledMeta) {
      mode = 'bundled';
      title = tr('term.bundled', '内置术语表');
      note = (state.terms.length || state.bundledMeta.count || 0) + ' ' + tr('term.items', '条') + ' · ' + tr('term.bundledNote', '随插件提供');
    }
    box.className = 'term-source-box ' + mode;
    value.textContent = title;
    detail.textContent = note;
  }

  function renderTermSource() {
    renderTermSourceBox();
    var el = $('termSource');
    if (!el) return;
    if (state.termsMeta) {
      var meta = state.termsMeta;
      var held = state.terms.length - state.matchTerms.length;
      if (meta.projectId) {
        if (meta.cached) {
          el.textContent = (meta.source || tr('term.nasCache', 'NAS 缓存')) + ' · ' + meta.count + ' ' + (meta.count === 1 ? tr('term.itemOne', '条') : tr('term.items', '条')) +
            (meta.cachedAt ? ' · ' + tr('term.cachedAt', '缓存于') + ' ' + localStamp(meta.cachedAt) : '');
        } else {
          el.textContent = tr('term.nasProject', 'NAS 项目术语表') + ': ' + (meta.source || '') + ' · ' + meta.count + ' ' + tr('term.items', '条') + ' · ' + tr('term.synced', '已同步');
        }
        return;
      }
      el.textContent = tr('term.savedImport', '已保存导入') + ': ' + meta.count + ' ' + tr('term.items', '条') + ' · ' + (meta.source || tr('term.onDevice', '本机')) +
        (meta.importedAt ? ' · ' + localStamp(meta.importedAt) : '') +
        ' · ' + tr('term.onDevice', '本机') + (held ? ' · ' + held + ' ' + tr('term.pending', '条待确认') : '');
      return;
    }
    if (state.bundledMeta) {
      var meta = state.bundledMeta;
      var held = state.terms.length - state.matchTerms.length;
      el.textContent = '内置术语表 ' + meta.count + ' 条 · ' + meta.source + ' · 构建 ' +
        String(meta.built_at || '').slice(0, 10) +
        (held ? ' · ' + held + ' 条待确认，不参与匹配' : '');
    } else if (state.termsBlob) {
      el.textContent = '术语表已加密随包分发；到下方输入口令解锁。';
    } else {
      el.textContent = '内置术语表未加载；可用「导入术语表」或「恢复内置术语表」。';
    }
  }

  function usePayload(data) {
    state.bundledTerms = window.TideEngine.parseTermbase(data.terms);
    state.bundledMeta = data.meta || { count: state.bundledTerms.length, source: 'bundled' };
    if (!state.terms.length && !state.nas.token && !state.nas.cacheProject) {
      setTerms(state.bundledTerms.slice());
      // Keep the offline/local snapshot in sync with the built-in fallback.
      state.preNasTerms = (state.terms || []).slice();
      state.preNasMeta = state.termsMeta;
    }
    renderTermSource();
    renderTerms();
    return state.bundledTerms;
  }

  // Portable builds ship the termbase encrypted (data/terms.enc.json); a local
  // build has the plaintext file, which needs no passphrase.
  function loadBundled() {
    // file:// preview (design lint, local double-click) cannot fetch; stay quiet.
    if (window.location.protocol === 'file:') return Promise.resolve(null);
    return fetch('../data/terms.json').then(function (response) {
      return response.ok ? response.json() : null;
    }).then(function (data) {
      if (data && Array.isArray(data.terms)) return usePayload(data);
      return fetch('../data/terms.enc.json').then(function (response) {
        return response.ok ? response.json() : null;
      }).then(function (blob) {
        if (!blob) return null;
        state.termsBlob = blob;
        var saved = window.localStorage.getItem('tide.termsPass');
        if (saved) return decryptTerms(saved).catch(function () { return null; });
        $('termsUnlockBlock').hidden = false;
        renderTermSource();
        return null;
      });
    }).catch(function () {
      return null;
    });
  }

  function decryptTerms(passphrase) {
    return window.TideCrypto.decrypt(passphrase, state.termsBlob).then(function (text) {
      window.localStorage.setItem('tide.termsPass', passphrase);
      $('termsUnlockBlock').hidden = true;
      return usePayload(JSON.parse(text));
    });
  }

  // ---------- translation workspace ----------

  function activeSheetName() {
    var sheet = currentSheet();
    return sheet && sheet.Name ? String(sheet.Name) : '';
  }

  var lastScopeBook = '';
  var lastScopeSheet = '';
  function watchFindScope() {
    var book = sheetApp() && sheetApp().ActiveWorkbook;
    var key = book && book.Name ? String(book.Name) : '';
    var sheet = activeSheetName();
    if (key === lastScopeBook && sheet === lastScopeSheet) return;
    lastScopeBook = key;
    lastScopeSheet = sheet;
    if (key) refreshFindSheets();
  }

  // WPS switched the visible worksheet: the batch must follow it, otherwise
  // every locate and write points at the previous sheet.
  function syncActiveSheet() {
    var name = activeSheetName();
    if (!name || name === state.sheetName) return false;
    refreshFindSheets();
    var draft = $('entryDraft') ? $('entryDraft').value : '';
    var entry = currentEntry();
    var dirty = state.sourceDirty || (entry && draft !== (entry.target || ''));
    if (dirty) {
      // Do not overwrite the result line the user is reading; flag it in the
      // position line instead and wait for an explicit refresh.
      state.sheetMismatch = name;
      renderPosition();
      return false;
    }
    state.sheetMismatch = '';
    loadEntries();
    if (state.lastTab === 'terms') { syncTermColumns(); renderTerms(); }
    renderEntry();
    $('entryCheck').textContent = '工作表已切换到 ' + name + '，条目已更新';
    return true;
  }

  function loadEntries() {
    var result = buildRows();
    if (result.error) {
      state.entries = [];
      return [];
    }
    state.entries = result.rows;
    var firstEmpty = 0;
    for (var i = 0; i < state.entries.length; i += 1) {
      if (!String(state.entries[i].target || '').trim()) { firstEmpty = i; break; }
    }
    state.sheetName = result.sheetName;
    state.entries.forEach(function (entry) { entry.sheet = result.sheetName; });
    state.cursor = firstEmpty;
    refreshMemory();
    ensureWorkbookMemory();
    return state.entries;
  }

  function currentEntry() {
    return state.entries[state.cursor] || null;
  }

  function entryAddress(row) {
    // Callers pass either a row object or a bare row number.
    var column = (row && row.targetCol) ? row.targetCol : state.settings.targetCol;
    var number = (row && row.row) ? row.row : row;
    return column + number;
  }

  // EN (old) holds exactly the previous translation; the current EN is the
  // only official text. Keeping the archive in the sheet lets anyone roll back.
  function archivePrevious(sheet, row, before, oldColumn) {
    var column = oldColumn || state.settings.oldCol;
    if (!column || !sheet) return;
    var previous = String(before == null ? '' : before);
    if (!previous.trim()) return;
    try { sheet.Range(column + row).Value2 = previous; } catch (err) { /* read-only cell */ }
  }

  function rollbackEntry() {
    var entry = currentEntry();
    if (!entry) return;
    var sheet = boundSheet(activeBookName(), entry.sheet);
    if (!sheet) { $('entryCheck').textContent = '回退被拒绝：工作表「' + (entry.sheet || '') + '」不存在或已改名。'; return; }
    var live = cellTextAt(sheet, entryAddress(entry.row));
    if (live === null) { $('entryCheck').textContent = '回退失败：单元格无法读取。'; return; }
    if (live !== String(entry.target == null ? '' : entry.target)) {
      $('entryCheck').textContent = '回退被拒绝：' + entryAddress(entry.row) + ' 当前是「' + live +
        '」，与载入时不一致，未覆盖。';
      return;
    }
    var oldAddress = (entry.oldCol || state.settings.oldCol) + entry.row;
    var archived = '';
    try { archived = String(sheet.Range(oldAddress).Value2 == null ? '' : sheet.Range(oldAddress).Value2); }
    catch (err) { archived = ''; }
    if (!archived.trim()) { $('entryCheck').textContent = '旧译文列是空的，没有可回退的版本。'; return; }
    var current = entry.target;
    if (!writeVerified(sheet, entryAddress(entry.row), archived)) {
      $('entryCheck').textContent = '回退失败：写入后回读不一致。';
      return;
    }
    // swap, so pressing again undoes
    if (!writeVerified(sheet, oldAddress, current)) {
      $('entryCheck').textContent = '回退部分完成：译文已换回旧版，但旧译文列写入失败（' + oldAddress + '）。';
    }
    recordRevision(entry.sheet, entry.row, entry.source, current, archived);
    trackSessionEdit('译文', entry.sheet || sheet.Name, entry.row, entry.targetCol || state.settings.targetCol,
      entry.source, current, archived);
    entry.target = archived;
    renderEntry();
    $('entryCheck').textContent = '已回退到旧译文（' + oldAddress + '），再次点击可换回。';
  }

  function trackSessionEdit(kind, sheet, row, column, sourceText, before, after) {
    var sheetName = sheet || (currentSheet() ? currentSheet().Name : '');
    if (!sheetName || !row) return;
    var col = String(column || '').toUpperCase();
    var key = sheetName + '!' + row + '!' + col;
    var now = new Date().toISOString();
    var current = state.sessionEdits[key];
    if (!current) {
      state.sessionEdits[key] = {
        key: key, kind: kind, sheet: sheetName, row: row, column: col,
        address: col + row, source: String(sourceText == null ? '' : sourceText),
        before: before == null ? '' : String(before),
        after: after == null ? '' : String(after),
        firstAt: now, updatedAt: now, count: 1
      };
    } else {
      current.kind = kind;
      current.source = String(sourceText == null ? '' : sourceText);
      current.after = after == null ? '' : String(after);
      current.updatedAt = now;
      current.count += 1;
    }
    renderSessionEditCount();
  }

  function sessionEditRows() {
    var keys = Object.keys(state.sessionEdits);
    return keys.map(function (key) { return state.sessionEdits[key]; }).sort(function (a, b) {
      if (a.sheet !== b.sheet) return a.sheet.localeCompare(b.sheet);
      return a.row - b.row;
    });
  }

  function renderSessionEditCount() {
    var el = $('sessionEditCount');
    if (!el) return;
    var n = Object.keys(state.sessionEdits).length;
    el.textContent = n
      ? trFormat('session.edited', '{count} 条已编辑', { count: n })
      : tr('session.zero', '0 条');
  }

  function sessionExportName() {
    var wb = sheetApp() && sheetApp().ActiveWorkbook;
    var base = wb && wb.Name ? String(wb.Name).replace(/\.(xlsx|xlsm|xls)$/i, '') : 'Tide';
    var d = new Date();
    function two(n) { return (n < 10 ? '0' : '') + n; }
    return base + '-本次编辑-' + d.getFullYear() + two(d.getMonth() + 1) + two(d.getDate()) +
      '-' + two(d.getHours()) + two(d.getMinutes()) + '.xlsx';
  }

  function chooseSessionExportPath() {
    var app = sheetApp();
    if (!app) return null;
    var name = sessionExportName();
    try {
      if (typeof app.GetSaveAsFilename === 'function') {
        var picked = app.GetSaveAsFilename(name, 'Excel 工作簿 (*.xlsx), *.xlsx', 1, '导出本次编辑');
        if (picked === false || !picked) return null;
        var path = String(picked);
        if (!/\.xlsx$/i.test(path)) path += '.xlsx';
        return path;
      }
    } catch (err) { /* fall through */ }
    var wb = app.ActiveWorkbook;
    var dir = wb && wb.Path ? String(wb.Path) : '';
    if (!dir) return null;
    return dir + '/' + name;
  }

  // Full workbook copy: SaveCopyAs preserves original sheets and headers
  // columns and layout. The copy is then reduced to modified data rows only.
  function exportSessionWorkbook() {
    var edits = sessionEditRows();
    if (!edits.length) {
      $('entryCheck').textContent = '本次还没有编辑过内容。';
      return;
    }
    var app = sheetApp();
    var original = app && app.ActiveWorkbook;
    if (!app || !original) {
      $('entryCheck').textContent = '未连接 WPS，无法导出完整工作簿。';
      return;
    }
    var mods = {};
    edits.forEach(function (e) { (mods[e.sheet] = mods[e.sheet] || {})[e.row] = 1; });
    var plans = [];
    try {
      var sheets = original.Worksheets;
      var count = Number(sheets.Count) || 0;
      for (var i = 1; i <= count; i += 1) {
        var sheet = sheets.Item(i);
        var rows = rowsForSheet(sheet) || [];
        plans.push({ name: sheet.Name, rows: rows });
      }
    } catch (err) {
      $('entryCheck').textContent = '读取原表结构失败：' + err.message;
      return;
    }
    var path = chooseSessionExportPath();
    if (!path) {
      $('entryCheck').textContent = '已取消导出。';
      return;
    }
    $('entryCheck').textContent = '正在复制原工作簿…';
    var copy = null;
    try {
      original.SaveCopyAs(path);
      copy = app.Workbooks.Open(path);
      plans.forEach(function (plan) {
        var ws = copy.Worksheets.Item(plan.name);
        if (!ws) return;
        var keep = mods[plan.name] || {};
        var rows = plan.rows.slice().sort(function (a, b) { return a.row - b.row; });
        var runStart = -1, runEnd = -1;
        function flush() {
          if (runStart < 0) return;
          ws.Range('A' + runStart + ':A' + runEnd).EntireRow.Delete();
          runStart = -1; runEnd = -1;
        }
        rows.forEach(function (row) {
          if (keep[row.row]) { flush(); return; }
          if (runStart < 0) { runStart = row.row; runEnd = row.row; }
          else if (row.row === runEnd + 1) runEnd = row.row;
          else { flush(); runStart = row.row; runEnd = row.row; }
        });
        flush();
      });
      copy.Save();
      copy.Close(false);
      copy = null;
      try { original.Activate(); } catch (err) { /* ignore */ }
      $('entryCheck').textContent = '已导出完整表格：仅保留本次修改的 ' + edits.length + ' 条数据行；原表布局与全部工作表已保留。';
    } catch (err) {
      try { if (copy) copy.Close(false); } catch (err2) { /* ignore */ }
      $('entryCheck').textContent = '导出完整表格失败：' + (err && err.message ? err.message : '未知错误');
    }
  }

  function exportSessionEdits() {
    var rows = sessionEditRows();
    if (!rows.length) {
      $('entryCheck').textContent = '本次还没有编辑过内容。';
      return;
    }
    if (typeof XLSX === 'undefined') {
      $('entryCheck').textContent = 'xlsx 导出库未加载，无法导出。';
      return;
    }
    var data = [['工作表', '行', '列', '单元格', '类型', '原文', '修改前', '修改后', '修改时间', '编辑次数']];
    rows.forEach(function (edit) {
      data.push([
        edit.sheet, edit.row, edit.column, edit.address, edit.kind,
        edit.source, edit.before, edit.after, edit.updatedAt, edit.count
      ]);
    });
    var ws = XLSX.utils.aoa_to_sheet(data);
    ws['!cols'] = [{ wch: 18 }, { wch: 7 }, { wch: 6 }, { wch: 10 }, { wch: 8 },
      { wch: 36 }, { wch: 36 }, { wch: 36 }, { wch: 22 }, { wch: 8 }];
    var wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, '本次编辑');
    var stamp = new Date();
    function two(n) { return (n < 10 ? '0' : '') + n; }
    var name = 'Tide-本次编辑-' + stamp.getFullYear() + two(stamp.getMonth() + 1) + two(stamp.getDate()) +
      '-' + two(stamp.getHours()) + two(stamp.getMinutes()) + '.xlsx';
    var out = XLSX.write(wb, { bookType: 'xlsx', type: 'array' });
    var blob = new Blob([out], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    var link = document.createElement('a');
    link.href = URL.createObjectURL(blob);
    link.download = name;
    document.body.appendChild(link);
    link.click();
    document.body.removeChild(link);
    window.setTimeout(function () { URL.revokeObjectURL(link.href); }, 1000);
    $('entryCheck').textContent = '已导出本次编辑 ' + rows.length + ' 条：' + name;
  }

  function pluginVersionStoreKey() {
    return K.pluginVersions + ':' + workbookKey();
  }

  function loadPluginVersions() {
    var rows = readJSON(pluginVersionStoreKey(), []);
    return Array.isArray(rows) ? rows : [];
  }

  function persistPluginVersions(rows) {
    try { writeJSON(pluginVersionStoreKey(), rows.slice(-30)); } catch (err) { /* quota */ }
    renderPluginVersionCount(rows);
  }

  function renderPluginVersionCount(rows) {
    var el = $('versionCount');
    if (el) el.textContent = (rows ? rows.length : loadPluginVersions().length) + ' 个版本';
  }

  function capturePluginVersionCells() {
    var prior = loadPluginVersions();
    var base = prior.length ? (prior[prior.length - 1].cells || {}) : {};
    var cells = {};
    Object.keys(base).forEach(function (key) { cells[key] = base[key]; });
    Object.keys(state.sessionEdits).forEach(function (key) {
      var edit = state.sessionEdits[key];
      if (!edit) return;
      var value = edit.after;
      try {
        var sheet = sheetByName(edit.sheet);
        if (sheet) value = sheet.Range(edit.column + edit.row).Value2;
      } catch (err) { /* use known value */ }
      cells[key] = { sheet: edit.sheet, row: edit.row, column: edit.column,
        kind: edit.kind, source: edit.source, value: value == null ? '' : String(value) };
    });
    return cells;
  }

  function savePluginVersion() {
    if (!Object.keys(state.sessionEdits).length) {
      $('entryCheck').textContent = '本次还没有编辑，先写入一些内容再保存版本。';
      return;
    }
    var name = window.prompt('版本名称（可留空）', '');
    if (name === null) return;
    var rows = loadPluginVersions();
    rows.push({ id: 'v' + Date.now(), name: String(name || '').trim() || ('版本 ' + (rows.length + 1)),
      created: new Date().toISOString(), cells: capturePluginVersionCells() });
    persistPluginVersions(rows);
    renderPluginVersions();
    var last = rows[rows.length - 1];
    $('entryCheck').textContent = '已保存本地版本：' + last.name + '（' + Object.keys(last.cells).length + ' 个单元格）';
  }

  function renderPluginVersions() {
    var box = $('pluginVersionList');
    if (!box) return;
    var rows = loadPluginVersions();
    renderPluginVersionCount(rows);
    box.textContent = '';
    if (!rows.length) {
      var empty = document.createElement('div'); empty.className = 'hint'; empty.textContent = '还没有保存版本。';
      box.appendChild(empty); return;
    }
    rows.slice().reverse().forEach(function (v) {
      var row = document.createElement('div');
      row.style.cssText = 'display:flex;align-items:center;gap:8px;padding:7px 0;border-bottom:1px solid var(--hair)';
      var label = document.createElement('div'); label.style.cssText = 'flex:1;min-width:0';
      var title = document.createElement('div'); title.style.cssText = 'font-size:12px;font-weight:600';
      title.textContent = v.name || '未命名版本';
      var meta = document.createElement('div'); meta.className = 'hint';
      meta.textContent = localStamp(v.created) + ' · ' + Object.keys(v.cells || {}).length + ' 个单元格';
      label.append(title, meta);
      var btn = document.createElement('button'); btn.className = 'act ghost'; btn.textContent = trText('回滚');
      btn.addEventListener('click', function () { rollbackPluginVersion(v.id); });
      row.append(label, btn); box.appendChild(row);
    });
  }

  function rollbackPluginVersion(id) {
    var rows = loadPluginVersions(), version = null;
    for (var i = 0; i < rows.length; i += 1) if (rows[i].id === id) { version = rows[i]; break; }
    if (!version) return;
    if (!window.confirm('回滚到「' + (version.name || '未命名版本') + '」？本次之后的插件修改会被恢复。')) return;
    var cells = version.cells || {}, keys = {};
    Object.keys(cells).forEach(function (key) { keys[key] = 1; });
    Object.keys(state.sessionEdits).forEach(function (key) { keys[key] = 1; });
    var changed = 0, failed = 0, conflicts = 0;
    Object.keys(keys).forEach(function (key) {
      var target = cells[key], edit = state.sessionEdits[key];
      var sheetName = target ? target.sheet : (edit && edit.sheet);
      var row = target ? target.row : (edit && edit.row);
      var column = target ? target.column : (edit && edit.column);
      var value = target ? target.value : (edit ? edit.before : '');
      var sheet = boundSheet(version.book || '', sheetName);
      if (!sheet || !row || !column) { failed += 1; return; }
      var address = column + row;
      var live = cellTextAt(sheet, address);
      if (live === null) { failed += 1; return; }
      if (edit && live !== String(edit.after == null ? '' : edit.after)) { conflicts += 1; return; }
      if (!writeVerified(sheet, address, value)) { failed += 1; return; }
      if (edit) edit.after = value;
      changed += 1;
    });
    renderSessionEditCount();
    try { loadEntries(); renderEntry(); } catch (err) { /* ignore */ }
    $('entryCheck').textContent = '已回滚到「' + (version.name || '未命名版本') + '」：恢复 ' + changed + ' 个单元格' +
      (conflicts ? '，冲突跳过 ' + conflicts + ' 个（写入后已被修改）' : '') +
      (failed ? '，失败 ' + failed + ' 个' : '') + '。';
  }

  function writeCell(entry, value) {
    var sheet = entrySheet(entry);
    if (!sheet) return false;
    var address = entryAddress(entry);
    try {
      var cell = sheet.Range(address);
      var before = cell.Value2;
      cell.Value2 = value;
      state.lastWrite = {
        book: activeBookName(), row: entry.row, sheet: entry.sheet,
        column: entry.targetCol || state.settings.targetCol,
        uid: entry.uid || '', key: entry.item_key || '', source: entry.source || '',
        before: before, after: value, address: address
      };
      trackSessionEdit('译文', entry.sheet || (sheet && sheet.Name), entry.row,
        entry.targetCol || state.settings.targetCol, entry.source, before, value);
      return true;
    } catch (err) {
      $('entryCheck').textContent = '写入失败：' + address + ' · ' + (err && err.message ? err.message : err);
      return false;
    }
  }

  function recordWrite(entry, before, after) {
    if (!state.unlocked) return;
    state.archive.history.push({
      ts: new Date().toISOString(),
      sheet: entry.sheet || (currentSheet() ? currentSheet().Name : ''),
      cell: entryAddress(entry.row),
      before: before == null ? '' : String(before),
      after: String(after)
    });
    saveArchive();
  }

  // The batch view is per sheet, but a translator works across the workbook:
  // index every worksheet once, then keep it fresh on writes.
  function refreshMemory() {
    state.memory = window.TideEngine.buildMemory(state.entries);
  }

  function workbookKey() {
    var book = sheetApp() && sheetApp().ActiveWorkbook;
    return book && book.Name ? String(book.Name) : 'default';
  }

  function ensureWorkbookMemory(done) {
    var app = sheetApp();
    if (!app || !app.ActiveWorkbook) { if (done) done(); return; }
    var key = workbookKey();
    if (state.workbookKey === key && state.workbookMemory) {
      state.memory = state.workbookMemory;
      if (done) done();
      return;
    }
    // A build is already running for this workbook; do not start a second one.
    if (state.workbookKey === key && state.workbookBuilding) return;
    var sheets = app.ActiveWorkbook.Worksheets;
    var count = 0;
    try { count = sheets.Count; } catch (err) { count = 0; }
    if (!count) { if (done) done(); return; }

    var memory = [];
    var index = 1;
    state.workbookKey = key;
    state.workbookBuilding = true;
    $('memoryCount').textContent = '正在索引整本工作簿…';

    function step() {
      if (index > count) {
        state.workbookMemory = window.TideEngine.buildMemory(memory);
        state.workbookBuilding = false;
        state.memory = state.workbookMemory;
        renderMemory(currentEntry(), currentSourceText());
        if (done) done();
        return;
      }
      try {
        var sheet = sheets.Item(index);
        var result = buildRows(sheet, true);
        (result.rows || []).forEach(function (row) {
          if (String(row.source || '').trim() && String(row.target || '').trim()) {
            memory.push({
              source: row.source, target: row.target, row: row.row,
              sheet: result.sheetName
            });
          }
        });
      } catch (err) { /* a single unreadable sheet must not stop the index */ }
      $('memoryCount').textContent = '正在索引整本工作簿 ' + index + ' / ' + count + ' …';
      index += 1;
      window.setTimeout(step, 0);
    }
    step();
  }

  function rememberPair(sheetName, row, source, target) {
    if (!state.workbookMemory) return;
    var text = String(source || '').trim();
    if (!text) return;
    var found = null;
    for (var i = 0; i < state.workbookMemory.length; i += 1) {
      var item = state.workbookMemory[i];
      if (item.sheet === sheetName && item.row === row && item.source === text) { found = item; break; }
    }
    if (found) found.target = target;
    else state.workbookMemory.push({ source: text, target: target, row: row, sheet: sheetName });
    state.memory = state.workbookMemory;
  }

  function applyMemory(target) {
    $('entryDraft').value = target;
    $('entryDraft').dispatchEvent(new Event('input'));
    $('entryDraft').focus();
  }

  function renderMemory(entry, sourceText) {
    var table = $('memoryTable');
    var body = table.tBodies[0];
    body.textContent = '';
    var count = $('memoryCount');
    if (!entry || !state.memory.length) {
      table.hidden = true;
      $('memoryEmpty').hidden = false;
      $('memoryEmpty').textContent = state.memory.length
        ? tr('entry.noMemory', '当前条目没有匹配。')
        : tr('entry.memoryEmpty', '当前表还没有可用的已确认译文。');
      count.textContent = state.memory.length ? state.memory.length + ' 条记忆' : '';
      return;
    }
    var result = window.TideEngine.findMemory(sourceText || entry.source, state.memory, 0.5, 5);
    var rows = result.exact.map(function (item) { return { item: item, exact: true, score: 1 }; })
      .concat(result.fuzzy.map(function (item) { return { item: item, exact: false, score: item.score }; }));
    count.textContent = rows.length
      ? trFormat('memory.matchCount', '{matches} 条匹配 / {total} 条整簿记忆', { matches: rows.length, total: state.memory.length })
      : '';
    table.hidden = rows.length === 0;
    $('memoryEmpty').hidden = rows.length > 0;
    $('memoryEmpty').textContent = '当前条目没有匹配。';
    rows.forEach(function (row) {
      var tr = document.createElement('tr');
      tr.appendChild(textNode('td', row.exact ? '精确' : Math.round(row.score * 100) + '%', 'num'));
      tr.appendChild(textNode('td', row.item.source.slice(0, 40), 'hint'));
      tr.appendChild(textNode('td', row.item.target.slice(0, 40)));
      var tdUse = document.createElement('td');
      var use = document.createElement('button');
      use.className = 'act ghost';
      use.textContent = trText('采用');
      use.addEventListener('click', function () { applyMemory(row.item.target); });
      tdUse.appendChild(use);
      tr.appendChild(tdUse);
      body.appendChild(tr);
    });
  }

  // ---------- workbook-wide substring search ----------

  function matchesFindText(text, needle, mode) {
    var value = String(text == null ? '' : text).toLowerCase();
    var wanted = String(needle || '').toLowerCase();
    if (mode === 'exact') return value === wanted;
    return value.indexOf(wanted) > -1;
  }

  function scanSheetFor(sheet, needle, onlyRow, mode) {
    var hits = [];
    var used;
    try { used = sheet.UsedRange; } catch (err) { return hits; }
    if (!used) return hits;
    var grid;
    try { grid = toGrid(used.Value2); } catch (err) { return hits; }
    var startRow = Number(used.Row) || 1;
    var startCol = Number(used.Column) || 1;
    var srcIdx = colToNumber(state.settings.sourceCol) - startCol;
    var tgtIdx = colToNumber(state.settings.targetCol) - startCol;
    var first = 0, last = grid.length;
    if (onlyRow) {
      first = Number(onlyRow) - startRow;
      if (first < 0 || first >= grid.length) return hits;
      last = first + 1;
    }
    for (var i = first; i < last; i += 1) {
      var source = srcIdx >= 0 ? cellText(grid, i, srcIdx) : '';
      if (source && matchesFindText(source, needle, mode)) {
        hits.push({ sheet: sheet.Name, row: startRow + i, column: 'source', text: source });
      }
      var target = tgtIdx >= 0 ? cellText(grid, i, tgtIdx) : '';
      if (target && matchesFindText(target, needle, mode)) {
        hits.push({ sheet: sheet.Name, row: startRow + i, column: 'target', text: target });
      }
    }
    return hits;
  }

  function selectedFindSheet() {
    return $('findSheet') ? String($('findSheet').value || '') : '';
  }

  function updateFindScopeSummary() {
    var sheet = selectedFindSheet();
    var el = $('findScopeSummary');
    if (!el) return;
    el.textContent = sheet
      ? '指定工作表：' + sheet + '；行号和文本都在此表内搜索。'
      : '未指定工作表：行号使用当前页，文本搜索全表。';
  }

  function refreshFindSheets(selectCurrent) {
    var sel = $('findSheet');
    if (!sel) return;
    var current = sel.value;
    var names = [];
    try {
      var book = sheetApp() && sheetApp().ActiveWorkbook;
      var sheets = book && book.Worksheets;
      var count = sheets ? Number(sheets.Count) || 0 : 0;
      for (var i = 1; i <= count; i += 1) {
        var sheet = sheets.Item(i);
        if (sheet && sheet.Name) names.push(String(sheet.Name));
      }
    } catch (err) { names = []; }
    sel.textContent = '';
    var all = document.createElement('option');
    all.value = ''; all.textContent = tr('find.allSheets', '全部工作表'); sel.appendChild(all);
    names.forEach(function (name) {
      var option = document.createElement('option');
      option.value = name; option.textContent = name; sel.appendChild(option);
    });
    var active = activeSheetName();
    if (selectCurrent && active && names.indexOf(active) > -1) sel.value = active;
    else if (current && names.indexOf(current) > -1) sel.value = current;
    else sel.value = '';
    syncFindSheetPicker();
    updateFindScopeSummary();
  }

  function findSheetLabel(value) {
    var sel = $('findSheet');
    if (!sel) return '';
    for (var i = 0; i < sel.options.length; i += 1) {
      if (sel.options[i].value === value) return String(sel.options[i].textContent || '');
    }
    return '';
  }

  function renderFindSheetMenu(filter) {
    var menu = $('findSheetMenu');
    var sel = $('findSheet');
    if (!menu || !sel) return;
    menu.textContent = '';
    var q = String(filter || '').trim().toLowerCase();
    var items = [];
    for (var i = 0; i < sel.options.length; i += 1) {
      items.push({ value: sel.options[i].value, label: String(sel.options[i].textContent || '') });
    }
    var shown = items;
    if (q) {
      var direct = items.filter(function (item) { return item.label.toLowerCase().indexOf(q) > -1; });
      if (direct.length) {
        shown = direct;
      } else if (window.TideEngine && window.TideEngine.similarity) {
        var scored = items.map(function (item) {
          return { item: item, score: window.TideEngine.similarity(q, item.label) };
        }).filter(function (entry) { return entry.score >= 0.34; });
        scored.sort(function (a, b) { return b.score - a.score; });
        shown = scored.map(function (entry) { return entry.item; });
      } else {
        shown = [];
      }
    }
    shown.forEach(function (entry) {
      var item = document.createElement('button');
      item.type = 'button';
      item.textContent = entry.label;
      item.className = entry.value === sel.value ? 'on' : '';
      item.dataset.value = entry.value;
      item.addEventListener('mousedown', function (event) { event.preventDefault(); });
      item.addEventListener('click', function () {
        sel.value = this.dataset.value;
        syncFindSheetPicker();
        updateFindScopeSummary();
        menu.hidden = true;
      });
      menu.appendChild(item);
    });
    if (!shown.length) {
      var empty = document.createElement('button');
      empty.type = 'button';
      empty.className = 'empty';
      empty.disabled = true;
      empty.textContent = '没有匹配的工作表';
      menu.appendChild(empty);
    }
  }

  function syncFindSheetPicker() {
    var input = $('findSheetInput');
    var sel = $('findSheet');
    if (!input || !sel) return;
    input.value = sel.value ? findSheetLabel(sel.value) : '';
  }

  function openFindSheetMenu() {
    var menu = $('findSheetMenu');
    if (!menu) return;
    renderFindSheetMenu('');
    menu.hidden = false;
  }

  function renderFind(emptyText) {
    refreshFindSheets();
    var table = $('findTable');
    var body = table.tBodies[0];
    body.textContent = '';
    var results = state.findResults || [];
    $('findCount').textContent = results.length ? results.length + ' 处命中' : '';
    table.hidden = results.length === 0;
    $('findEmpty').hidden = results.length > 0;
    $('findEmpty').textContent = emptyText || '选择工作表后，按行号或文本搜索；结果按工作表顺序排列，点击任意行可跳转。';
    results.forEach(function (hit) {
      var tr = document.createElement('tr');
      tr.appendChild(textNode('td', hit.sheet, 'num'));
      tr.appendChild(textNode('td', (hit.column === 'target' ? state.settings.targetCol : state.settings.sourceCol) + hit.row, 'num'));
      tr.appendChild(textNode('td', hit.column === 'target' ? '译文' : '原文', 'num'));
      tr.appendChild(textNode('td', hit.text.slice(0, 60), 'hint'));
      tr.addEventListener('click', function () {
        var sheet = sheetByName(hit.sheet);
        var column = hit.column === 'target' ? state.settings.targetCol : state.settings.sourceCol;
        var ok = revealCell(sheet, column + hit.row);
        $('findStatus').textContent = ok
          ? '已跳转 ' + hit.sheet + ' ' + column + hit.row
          : '跳转失败：' + hit.sheet + ' ' + column + hit.row;
      });
      body.appendChild(tr);
    });
  }

  function setFindInline(id, text, bad) {
    var el = $(id);
    if (!el) return;
    el.textContent = text || '';
    el.className = 'find-inline' + (bad ? ' bad' : '');
  }

  function scrollFindResults() {
    var table = $('findTable');
    if (!table || table.hidden) return;
    window.setTimeout(function () {
      try { table.scrollIntoView({ block: 'nearest', behavior: 'smooth' }); }
      catch (err) { try { table.scrollIntoView(false); } catch (err2) { /* ignore */ } }
    }, 60);
    try { table.scrollIntoView({ block: 'nearest', behavior: 'smooth' }); }
    catch (err) { try { table.scrollIntoView(false); } catch (err2) { /* ignore */ } }
  }

  function runFindRow() {
    setFindInline('findRowStatus', '查找中…', false);
    var raw = $('findRow') ? String($('findRow').value || '').trim() : '';
    if (!raw) {
      setFindInline('findRowStatus', '先输入行号。', true);
      $('findStatus').textContent = '先输入行号。';
      return;
    }
    var row = parseInt(raw, 10);
    if (!isFinite(row) || row < 1) {
      setFindInline('findRowStatus', '行号无效。', true);
      $('findStatus').textContent = '行号无效。';
      return;
    }
    var selected = selectedFindSheet();
    var sheet = selected ? sheetByName(selected) : currentSheet();
    if (!sheet) {
      var missing = selected ? '找不到工作表：' + selected : '未连接当前工作表。';
      setFindInline('findRowStatus', missing, true);
      $('findStatus').textContent = missing;
      return;
    }
    try {
      var sourceText = '';
      var targetText = '';
      try {
        var sourceCell = sheet.Range(state.settings.sourceCol + row);
        sourceText = String(sourceCell && sourceCell.Value2 != null ? sourceCell.Value2 : '').trim();
      } catch (err) { sourceText = ''; }
      try {
        var targetCell = sheet.Range(state.settings.targetCol + row);
        targetText = String(targetCell && targetCell.Value2 != null ? targetCell.Value2 : '').trim();
      } catch (err) { targetText = ''; }
      if (!sourceText && !targetText) {
        renderFind('无文本');
        setFindInline('findRowStatus', '无文本', true);
        $('findStatus').textContent = '无文本：' + sheet.Name + ' 第 ' + row + ' 行没有原文或译文。';
        return;
      }
      var address = (sourceText ? state.settings.sourceCol : state.settings.targetCol) + row;
      var ok = revealCell(sheet, address);
      setFindInline('findRowStatus', ok ? '已跳转到 ' + sheet.Name + ' ' + address : '跳转失败：' + sheet.Name + ' ' + address, !ok);
      $('findStatus').textContent = ok
        ? '已跳转到 ' + sheet.Name + ' 第 ' + row + ' 行（' + address + '）。'
        : '跳转失败：' + sheet.Name + ' ' + address;
    } catch (err) {
      setFindInline('findRowStatus', '查找失败：' + (err && err.message ? err.message : err), true);
      $('findStatus').textContent = '查找失败：' + (err && err.message ? err.message : err);
    }
  }

  function runFindText() {
    var term = $('findInput').value.trim();
    setFindInline('findTextStatus', '搜索中…', false);
    if (!term) {
      setFindInline('findTextStatus', '先输入要搜索的片段。', true);
      $('findStatus').textContent = '先输入要搜索的片段。';
      return;
    }
    var mode = $('findMode') ? $('findMode').value : 'fuzzy';
    var selected = selectedFindSheet();
    var needle = term.toLowerCase();
    if (selected) {
      var onlySheet = sheetByName(selected);
      if (!onlySheet) { $('findStatus').textContent = '找不到工作表：' + selected; return; }
      var scoped = scanSheetFor(onlySheet, needle, null, mode);
      state.findResults = scoped;
      renderFind(scoped.length ? '' : '无匹配');
      setFindInline('findTextStatus', scoped.length ? '找到 ' + scoped.length + ' 处' : '无匹配', !scoped.length);
      $('findStatus').textContent = scoped.length
        ? '指定工作表 ' + selected + ' 找到 ' + scoped.length + ' 处。'
        : '无匹配：' + selected + ' 中没有符合条件的内容。';
      if (scoped.length) scrollFindResults();
      return;
    }

    var app = sheetApp();
    var book = app && app.ActiveWorkbook;
    if (!book || !book.Worksheets) { $('findStatus').textContent = '未连接工作簿。'; return; }
    var sheets = book.Worksheets;
    var count = 0;
    try { count = sheets.Count; } catch (err) { count = 0; }
    var results = [];
    var index = 1;
    state.findResults = [];
    $('findStatus').textContent = '搜索中…';
    $('btnFindAll').disabled = true;

    function step() {
      if (index > count || results.length >= 200) {
        state.findResults = results;
        renderFind(results.length ? '' : '无匹配');
        $('btnFindAll').disabled = false;
        setFindInline('findTextStatus', results.length >= 200
          ? '已到 200 条上限'
          : (results.length ? '找到 ' + results.length + ' 处' : '无匹配'), !results.length);
        $('findStatus').textContent = results.length >= 200
          ? '已到 200 条上限，请把片段写长一点。'
          : (results.length ? '全表搜索完成：' + results.length + ' 处。' : '无匹配：全表没有符合条件的内容。');
        if (results.length) scrollFindResults();
        return;
      }
      var sheet;
      try { sheet = sheets.Item(index); } catch (err) { sheet = null; }
      index += 1;
      if (sheet) {
        try { results = results.concat(scanSheetFor(sheet, needle, null, mode)); } catch (err) { /* skip sheet */ }
      }
      window.setTimeout(step, 0);
    }
    step();
  }

  // ---------- batch find & replace ----------

  function replaceAllIn(text, find, repl, caseSensitive) {
    if (!find) return text;
    if (caseSensitive) return text.split(find).join(repl);
    var escaped = find.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    return text.replace(new RegExp(escaped, 'gi'), repl);
  }

  // Replacement only ever touches the translation column: the source is the
  // reference, and the preview must show target state only.
  function batchColumns() {
    return [{ kind: 'target', letter: state.settings.targetCol }];
  }

  function scanSheetForReplace(sheet, find, repl, caseSensitive, cols) {
    var hits = [];
    var used;
    try { used = sheet.UsedRange; } catch (err) { return hits; }
    if (!used) return hits;
    var grid;
    try { grid = toGrid(used.Value2); } catch (err) { return hits; }
    var startRow = Number(used.Row) || 1;
    var startCol = Number(used.Column) || 1;
    for (var c = 0; c < cols.length; c += 1) {
      var idx = colToNumber(cols[c].letter) - startCol;
      if (idx < 0) continue;
      for (var i = 0; i < grid.length; i += 1) {
        var before = cellText(grid, i, idx);
        if (!before) continue;
        var after = replaceAllIn(before, find, repl, caseSensitive);
        if (after === before) continue;
        if (hits.length >= 200) return hits;
        hits.push({
          book: activeBookName(), sheet: sheet.Name, row: startRow + i,
          column: cols[c].kind, writable: cols[c].kind === 'target',
          letter: cols[c].letter, before: before, after: after
        });
      }
    }
    return hits;
  }

  function runBatchScan(find, repl, caseSensitive, scope, onDone) {
    var app = sheetApp();
    var book = app && app.ActiveWorkbook;
    if (!book || !book.Worksheets) { onDone([]); return; }
    var sheets = book.Worksheets;
    var count = 0;
    try { count = sheets.Count; } catch (err) { count = 0; }
    var current = currentSheet();
    var cols = batchColumns();
    var hits = [];
    var index = 1;

    function step() {
      if (index > count || hits.length >= 200) { onDone(hits); return; }
      var sheet = null;
      try { sheet = sheets.Item(index); } catch (err) { sheet = null; }
      index += 1;
      var skip = scope === 'sheet' && current && (!sheet || sheet.Name !== current.Name);
      if (sheet && !skip) {
        try { hits = hits.concat(scanSheetForReplace(sheet, find, repl, caseSensitive, cols)); } catch (err) { /* skip */ }
      }
      if (index % 5 === 0) $('repStatus').textContent = '扫描中 ' + index + '/' + count;
      window.setTimeout(step, 0);
    }
    step();
  }

  function renderBatch() {
    var table = $('repTable');
    var body = table.tBodies[0];
    body.textContent = '';
    var hits = state.batchPreview || [];
    $('repCount').textContent = hits.length ? hits.length + ' 处待替换' : '';
    table.hidden = hits.length === 0;
    hits.slice(0, 200).forEach(function (hit) {
      var tr = document.createElement('tr');
      tr.appendChild(textNode('td', hit.sheet, 'num'));
      tr.appendChild(textNode('td', hit.letter + hit.row, 'num'));
      tr.appendChild(textNode('td', hit.before.slice(0, 34), 'hint'));
      tr.appendChild(textNode('td', hit.after.slice(0, 34)));
      body.appendChild(tr);
    });
    $('btnRepApply').disabled = hits.length === 0;
  }

  function previewBatch() {
    var find = $('repFind').value;
    if (!find) { $('repStatus').textContent = '先填写查找内容。'; return; }
    var repl = $('repWith').value;
    $('repStatus').textContent = '扫描中…';
    $('btnRepPreview').disabled = true;
    runBatchScan(find, repl, $('repCase').checked, $('repScope').value, function (hits) {
      state.batchPreview = hits;
      renderBatch();
      $('btnRepPreview').disabled = false;
      $('repStatus').textContent = hits.length
        ? '预览完成：译文列命中 ' + hits.length + ' 处（上限 200），只有下表列出的条目会被写入。'
        : '译文列没有匹配的单元格。';
    });
  }


  async function applyBatch() {
    // Source text is read-only in this tool: matches there are shown in the
    // preview but never written back.
    var hits = state.batchPreview || [];
    if (!hits.length) { $('repStatus').textContent = '没有可替换的译文命中。'; return; }
    if (!window.confirm('将修改 ' + hits.length + ' 个译本单元格，确定执行？')) return;
    var sheetCache = {};
    var applied = [];
    var conflicts = [];
    var failed = 0;
    var stamp = new Date().toISOString();
    var archiveSaved = null;
    var book = activeBookName();
    hits.forEach(function (hit) {
      if (hit.book && String(hit.book) !== String(book)) {
        conflicts.push({ hit: hit, why: '工作簿已切换' });
        return;
      }
      var cacheKey = String(hit.sheet);
      var sheet = sheetCache[cacheKey] || (sheetCache[cacheKey] = boundSheet(hit.book, hit.sheet));
      if (!sheet) { conflicts.push({ hit: hit, why: '工作表不存在或已改名' }); return; }
      var address = hit.letter + hit.row;
      var current = cellTextAt(sheet, address);
      if (current === null) { failed += 1; return; }
      if (current !== hit.before) {
        // Someone changed the cell after the preview: never overwrite it.
        conflicts.push({ hit: hit, why: '预览后该单元格已被修改' });
        return;
      }
      if (!writeVerified(sheet, address, hit.after)) { failed += 1; return; }
      applied.push(hit);
    });
    state.lastBatch = applied;
    if (state.unlocked) {
      applied.forEach(function (hit) {
        state.archive.history.push({
          ts: stamp, sheet: hit.sheet, cell: hit.letter + hit.row,
          before: hit.before, after: hit.after
        });
      });
      archiveSaved = await saveArchive();
    }
    state.batchPreview = [];
    renderBatch();
    $('btnRepUndo').disabled = applied.length === 0;
    var receipt = '已替换 ' + applied.length + ' 个单元格';
    if (conflicts.length) {
      receipt += '；冲突 ' + conflicts.length + ' 个未覆盖（' +
        conflicts.slice(0, 3).map(function (c) {
          return c.hit.sheet + '!' + c.hit.letter + c.hit.row + ' ' + c.why;
        }).join('，') + (conflicts.length > 3 ? ' 等' : '') + '）';
    }
    if (failed) receipt += '；写入失败 ' + failed + ' 个';
    if (!state.unlocked) receipt += '（归档未解锁，未记录）。';
    else if (archiveSaved === false) receipt += '，但归档保存失败，未生成可恢复版本。';
    else receipt += '，已记入归档。';
    $('repStatus').textContent = receipt;
    loadEntries();
    renderEntry();
  }

  function undoBatch() {
    var batch = state.lastBatch || [];
    if (!batch.length) return;
    if (!window.confirm('撤销上次批量替换（' + batch.length + ' 个单元格）？')) return;
    var sheetCache = {};
    var restored = 0;
    var conflicts = [];
    var book = activeBookName();
    batch.forEach(function (hit) {
      if (hit.book && String(hit.book) !== String(book)) { conflicts.push(hit); return; }
      var sheet = sheetCache[hit.sheet] || (sheetCache[hit.sheet] = boundSheet(hit.book, hit.sheet));
      if (!sheet) { conflicts.push(hit); return; }
      var address = hit.letter + hit.row;
      var current = cellTextAt(sheet, address);
      if (current !== hit.after) { conflicts.push(hit); return; }
      if (writeVerified(sheet, address, hit.before)) restored += 1; else conflicts.push(hit);
    });
    state.lastBatch = [];
    $('btnRepUndo').disabled = true;
    $('repStatus').textContent = '已撤销 ' + restored + ' 个单元格' +
      (conflicts.length ? '；' + conflicts.length + ' 个已跳过（内容已被修改或工作表不存在）' : '') + '。';
    loadEntries();
    renderEntry();
  }

  // ---------- review layer: revisions + comments ----------

  function authorName() {
    return window.localStorage.getItem('tide.author') || '本机';
  }

  function segKey(sheet, row, column) {
    return String(sheet) + '!' + (column || state.settings.targetCol) + row;
  }

  function ensureProject() {
    if (!state.project) state.project = { version: 1, segments: {} };
    if (!state.project.segments) state.project.segments = {};
    return state.project;
  }

  function segmentRecord(sheet, row, sourceText, targetText, column) {
    var project = ensureProject();
    var key = segKey(sheet, row, column);
    var record = project.segments[key];
    if (!record) {
      record = project.segments[key] = { source: sourceText || '', target: targetText || '', revisions: [], comments: [], status: '' };
    } else {
      if (sourceText) record.source = sourceText;
      if (targetText !== undefined && targetText !== null) record.target = targetText;
    }
    return record;
  }

  // Keys are "sheet!row", which collide across workbooks; scope storage by
  // workbook name so one project's revisions never appear in another.
  function reviewStoreKey() {
    var book = sheetApp() && sheetApp().ActiveWorkbook;
    var name = book && (book.FullName || book.Name) ? String(book.FullName || book.Name) : 'default';
    return 'tide.review:' + name;
  }

  function saveProject() {
    var project = ensureProject();
    if (window.TideProject) { window.TideProject.save(project); return; }
    try { window.localStorage.setItem(reviewStoreKey(), JSON.stringify(project)); } catch (err) { /* quota */ }
  }

  function recordRevision(sheet, row, sourceText, before, after, column) {
    if (String(before == null ? '' : before) === String(after == null ? '' : after)) return;
    var record = segmentRecord(sheet, row, sourceText, after, column);
    // A new edit replaces any earlier pending revision of the same segment;
    // keeping both is what made the review list look like stacked versions.
    (record.revisions || []).forEach(function (rev) {
      if (rev.state === 'pending') rev.state = 'superseded';
    });
    record.revisions.push({
      id: 'r' + Date.now() + Math.floor(Math.random() * 1000),
      ts: new Date().toISOString(),
      author: authorName(),
      before: before == null ? '' : String(before),
      after: String(after),
      state: 'pending'
    });
    record.target = String(after);
    saveProject();
  }

  function recordSourceRevision(sheet, row, column, before, after) {
    if (String(before == null ? '' : before) === String(after == null ? '' : after)) return;
    var record = segmentRecord(sheet, row, after, undefined, state.settings.targetCol);
    if (!record.sourceRevisions) record.sourceRevisions = [];
    record.sourceRevisions.push({
      id: 's' + Date.now() + Math.floor(Math.random() * 1000),
      ts: new Date().toISOString(),
      author: authorName(),
      column: column || state.settings.sourceCol,
      before: before == null ? '' : String(before),
      after: String(after)
    });
    record.source = String(after);
    saveProject();
  }

  // Common prefix/suffix trimming: cheaper and clearer than a full diff for
  // short UI strings, and it reads correctly for both Chinese and English.
  function diffParts(before, after) {
    var a = String(before), b = String(after);
    var start = 0;
    while (start < a.length && start < b.length && a[start] === b[start]) start += 1;
    var endA = a.length, endB = b.length;
    while (endA > start && endB > start && a[endA - 1] === b[endB - 1]) { endA -= 1; endB -= 1; }
    return {
      prefix: a.slice(0, start),
      removed: a.slice(start, endA),
      added: b.slice(start, endB),
      suffix: a.slice(endA)
    };
  }

  function diffNode(before, after) {
    var wrap = document.createElement('span');
    var parts = diffParts(before, after);
    if (parts.prefix) wrap.appendChild(document.createTextNode(parts.prefix));
    if (parts.removed) {
      var del = document.createElement('del');
      del.textContent = parts.removed;
      wrap.appendChild(del);
    }
    if (parts.added) {
      var ins = document.createElement('ins');
      ins.textContent = parts.added;
      wrap.appendChild(ins);
    }
    if (parts.suffix) wrap.appendChild(document.createTextNode(parts.suffix));
    return wrap;
  }

  function pendingCount(record) {
    return (record.revisions || []).filter(function (r) { return r.state === 'pending'; }).length;
  }

  function openComments(record) {
    return (record.comments || []).filter(function (c) { return !c.resolved; }).length;
  }

  // Bring the stored revisions back in line with the sheet: anything whose
  // result is no longer in the cell is history, not a pending decision.
  function reconcileReview() {
    var project = ensureProject();
    var changed = false;
    Object.keys(project.segments).forEach(function (key) {
      var record = project.segments[key];
      var match = /^(.*)!([A-Z]+)(\d+)$/.exec(key);
      if (!match) return;
      var sheet = sheetByName(match[1]);
      var address = match[2] + match[3];
      var current = '';
      try { current = String(sheet.Range(address).Value2 == null ? '' : sheet.Range(address).Value2); }
      catch (err) { return; }
      if (record.target !== current) { record.target = current; changed = true; }
      (record.revisions || []).forEach(function (rev) {
        if (rev.state === 'pending' && String(rev.after) !== current) {
          rev.state = 'superseded';
          changed = true;
        }
      });
    });
    if (changed) saveProject();
    return changed;
  }

  function parseSegKey(key) {
    var m = /^(.*)!([A-Z]+)(\d+)$/.exec(String(key || ''));
    if (!m) return null;
    return { sheet: m[1], column: m[2], row: Number(m[3]), address: m[2] + m[3] };
  }

  function versionKind() {
    return $('versionKind') && $('versionKind').value === 'source' ? 'source' : 'target';
  }

  function versionEntryModels(query, kind) {
    reconcileReview();
    var project = ensureProject();
    var q = String(query || '').trim().toLowerCase();
    var sourceMode = kind === 'source';
    var out = [];
    Object.keys(project.segments || {}).forEach(function (key) {
      var record = project.segments[key] || {};
      var revs = (sourceMode ? (record.sourceRevisions || []) : (record.revisions || [])).slice().sort(function (a, b) {
        return String(a.ts || '').localeCompare(String(b.ts || ''));
      });
      if (!revs.length) return;
      var pos = parseSegKey(key);
      if (!pos) return;
      if (sourceMode) {
        pos = { sheet: pos.sheet, column: revs[0].column || state.settings.sourceCol, row: pos.row,
          address: (revs[0].column || state.settings.sourceCol) + pos.row };
      }
      if (q) {
        var hay = (pos.address + ' ' + (record.source || '') + ' ' + (record.target || '')).toLowerCase();
        if (hay.indexOf(q) < 0) return;
      }
      out.push({ key: key, pos: pos, record: record, revisions: revs, kind: kind,
        current: sourceMode ? (record.source || '') : (record.target || '') });
    });
    out.sort(function (a, b) {
      var ta = a.revisions.length ? a.revisions[a.revisions.length - 1].ts : '';
      var tb = b.revisions.length ? b.revisions[b.revisions.length - 1].ts : '';
      return String(tb).localeCompare(String(ta));
    });
    return out;
  }

  function renderVersionsTab() {
    var box = $('versionEntries');
    if (!box) return;
    var query = $('versionQuery') ? $('versionQuery').value : '';
    var kind = versionKind();
    var label = kind === 'source' ? tr('version.source', '原文') : tr('version.target', '译文');
    var models = versionEntryModels(query, kind);
    $('versionEntryCount').textContent = models.length + ' ' +
      tr(kind === 'source' ? 'version.entriesSource' : 'version.entriesTarget', '个词条有' + label + '版本');
    $('versionEmpty').hidden = models.length > 0;
    $('versionEmpty').textContent = kind === 'source'
      ? tr('version.emptySource', '还没有原文版本。原文通常不改；通过「写回原文」修改后，这里会记录。')
      : tr('version.emptyTarget', '还没有译文版本。通过插件写入译文后，这里会按词条记录。');
    box.textContent = '';
    models.slice(0, 300).forEach(function (model) {
      var details = document.createElement('details');
      details.className = 'card';
      details.style.cssText = 'margin:8px 0;padding:8px 10px';
      var summary = document.createElement('summary');
      summary.style.cssText = 'cursor:pointer;padding:2px 0';
      var head = document.createElement('span');
      head.style.cssText = 'font-size:12px;font-weight:600';
      head.textContent = model.pos.address + ' · ' + (kind === 'source' ? tr('version.source', '原文') : (model.record.source || '（无原文）'));
      var meta = document.createElement('span');
      meta.className = 'hint';
      meta.style.marginLeft = '8px';
      meta.textContent = trFormat('version.meta', '{count} 个版本 · 当前：{value}', {
        count: model.revisions.length, value: model.current || tr('version.emptyValue', '空')
      });
      summary.append(head, meta);
      details.appendChild(summary);
      var body = document.createElement('div');
      body.style.cssText = 'margin-top:8px;border-top:1px solid var(--hair);padding-top:6px';
      body.appendChild(versionRow(model, tr('version.initial', '初始值'), '—', model.revisions[0].before, true, kind, model.pos.column));
      model.revisions.forEach(function (rev) {
        body.appendChild(versionRow(model, localStamp(rev.ts), rev.author || '', rev.after, false, kind, model.pos.column));
      });
      details.appendChild(body);
      box.appendChild(details);
    });
    if (models.length > 300) {
      var more = document.createElement('div'); more.className = 'hint';
      more.textContent = '仅显示最近 300 个有版本的词条。';
      box.appendChild(more);
    }
  }

  function versionRow(model, label, author, value, initial, kind, column) {
    var row = document.createElement('div');
    row.style.cssText = 'display:flex;align-items:center;gap:8px;padding:5px 0;border-bottom:1px solid var(--hair)';
    var text = document.createElement('div');
    text.style.cssText = 'flex:1;min-width:0';
    var title = document.createElement('div'); title.textContent = label + (author ? ' · ' + author : '');
    var val = document.createElement('div'); val.className = 'hint';
    val.textContent = initial
      ? tr('version.before', '修改前：') + (value || tr('version.emptyValue', '空'))
      : tr('version.value', '值：') + (value || tr('version.emptyValue', '空'));
    text.append(title, val);
    var btn = document.createElement('button');
    btn.className = 'act ghost'; btn.textContent = tr('version.rollback', '回滚');
    btn.addEventListener('click', function () {
      var typeLabel = kind === 'source' ? '原文' : '译文';
      if (!window.confirm('只回滚词条 ' + model.pos.address + ' 的' + typeLabel + '到「' + label + '」？其他词条和另一列不会改变。')) return;
      restoreEntryVersion(model.key, value, label, kind, column);
    });
    row.append(text, btn);
    return row;
  }

  function restoreEntryVersion(key, value, label, kind, column) {
    var base = parseSegKey(key);
    if (!base) return;
    var sourceMode = kind === 'source';
    var col = column || (sourceMode ? state.settings.sourceCol : base.column);
    var address = col + base.row;
    var sheet = sheetByName(base.sheet);
    if (!sheet) { showToast('找不到工作表 ' + base.sheet); return; }
    var current = '';
    try { current = String(sheet.Range(address).Value2 == null ? '' : sheet.Range(address).Value2); }
    catch (err) { showToast('读取单元格失败'); return; }
    var target = value == null ? '' : String(value);
    try { sheet.Range(address).Value2 = target; }
    catch (err) { showToast('回滚失败：' + err.message); return; }
    var project = ensureProject();
    var record = project.segments[key];
    if (record) {
      if (sourceMode) {
        record.source = target;
        recordSourceRevision(base.sheet, base.row, col, current, target);
      } else {
        record.target = target;
        recordRevision(base.sheet, base.row, record.source || '', current, target, col);
      }
      saveProject();
    }
    renderVersionsTab();
    try { loadEntries(); renderEntry(); } catch (err) { /* ignore */ }
    showToast('已回滚 ' + address + ' 的' + (sourceMode ? '原文' : '译文') + '到「' + label + '」');
  }

  function renderReview() {
    reconcileReview();
    var project = ensureProject();
    var keys = Object.keys(project.segments);
    var table = $('reviewTable');
    var body = table.tBodies[0];
    body.textContent = '';
    var rows = keys.filter(function (key) {
      var record = project.segments[key];
      return pendingCount(record) > 0 || (record.comments || []).length > 0;
    });
    $('reviewCount').textContent = rows.length ? rows.length + ' 条有修订或评论 / ' + keys.length + ' 条记录' : '';
    table.hidden = rows.length === 0;
    $('reviewEmpty').hidden = rows.length > 0;
    rows.forEach(function (key) {
      var record = project.segments[key];
      var tr = document.createElement('tr');
      var address = key.split('!')[1];
      tr.appendChild(textNode('td', address, 'num'));
      var summary = document.createElement('td');
      summary.appendChild(textNode('div', record.source.slice(0, 30), 'zh'));
      summary.appendChild(textNode('div', (record.target || '—').slice(0, 40), 'hint'));
      tr.appendChild(summary);
      var status = document.createElement('td');
      if (pendingCount(record)) status.appendChild(textNode('span', pendingCount(record) + ' 处修订', 'badge'));
      if (openComments(record)) status.appendChild(textNode('span', openComments(record) + ' 条评论', 'badge'));
      tr.appendChild(status);
      tr.appendChild(textNode('td', key.split('!')[0], 'num'));
      tr.addEventListener('click', function () {
        state.selectedSegment = key;
        renderReviewDetail();
        // Jump to the target cell this revision belongs to.
        var parts = key.split('!');
        var targetSheet = sheetByName(parts[0]);
        var address = state.settings.targetCol + parts[1];
        var ok = revealCell(targetSheet, address);
        $('reviewStatus').textContent = ok
          ? '已定位 ' + address + '（' + parts[0] + '）'
          : '定位失败：请手动跳到 ' + address;
      });
      body.appendChild(tr);
    });
    if (state.selectedSegment && project.segments[state.selectedSegment]) renderReviewDetail();
    else $('reviewDetail').hidden = true;
  }

  function renderReviewDetail() {
    var project = ensureProject();
    var key = state.selectedSegment;
    var record = project.segments[key];
    var panel = $('reviewDetail');
    if (!record) { panel.hidden = true; return; }
    panel.hidden = false;
    $('reviewDetailTitle').textContent = key + ' · ' + (record.source || '').slice(0, 40);

    var revisions = $('revisionList');
    revisions.textContent = '';
    var list = (record.revisions || []).slice().reverse();
    if (!list.length) revisions.appendChild(textNode('div', '还没有修订。', 'hint'));
    list.forEach(function (rev) {
      var line = document.createElement('div');
      line.className = 'rev' + (rev.state === 'accepted' ? ' accepted' : '');
      line.appendChild(textNode('span', rev.author + ' · ' + rev.ts.slice(5, 16).replace('T', ' '), 'who'));
      line.appendChild(diffNode(rev.before, rev.after));
      if (rev.state === 'superseded') {
        line.appendChild(textNode('span', '已过期（单元格已是别的值）', 'badge'));
      } else if (rev.state === 'pending') {
        var accept = document.createElement('button');
        accept.className = 'act ghost';
        accept.textContent = trText('接受');
        accept.addEventListener('click', function () { resolveRevision(rev.id, 'accepted'); });
        var reject = document.createElement('button');
        reject.className = 'act ghost';
        reject.textContent = trText('拒绝');
        reject.addEventListener('click', function () { resolveRevision(rev.id, 'rejected'); });
        line.appendChild(accept);
        line.appendChild(reject);
      } else {
        line.appendChild(textNode('span', rev.state === 'accepted' ? '已接受' : '已拒绝', 'badge ' + (rev.state === 'accepted' ? 'ok' : '')));
      }
      revisions.appendChild(line);
    });

    var comments = $('commentList');
    comments.textContent = '';
    if (!(record.comments || []).length) comments.appendChild(textNode('div', '还没有评论。', 'hint'));
    (record.comments || []).forEach(function (comment) {
      var box = document.createElement('div');
      box.className = 'comment' + (comment.resolved ? ' resolved' : '');
      var meta = document.createElement('div');
      meta.className = 'meta';
      meta.appendChild(textNode('span', comment.author + ' · ' + comment.ts.slice(5, 16).replace('T', ' ')));
      box.appendChild(meta);
      box.appendChild(textNode('div', comment.body));
      if (!comment.resolved) {
        var done = document.createElement('button');
        done.className = 'act ghost';
        done.textContent = trText('标记解决');
        done.style.marginTop = '6px';
        done.addEventListener('click', function () {
          comment.resolved = true;
          saveProject();
          renderReviewDetail();
          renderReview();
        });
        box.appendChild(done);
      }
      comments.appendChild(box);
    });
  }

  function resolveRevision(id, next) {
    var project = ensureProject();
    var key = state.selectedSegment;
    var record = project.segments[key];
    if (!record) return;
    var rev = (record.revisions || []).find(function (r) { return r.id === id; });
    if (!rev) return;
    rev.state = next;
    if (next === 'rejected') {
      var match = /^(.*)!([A-Z]+)(\d+)$/.exec(key);
      if (match) {
        var sheet = sheetByName(match[1]);
        try { sheet.Range(match[2] + match[3]).Value2 = rev.before; } catch (err) { /* cell gone */ }
      }
      record.target = rev.before;
    }
    saveProject();
    renderReviewDetail();
    renderReview();
  }

  function addComment() {
    var body = ($('commentInput').value || '').trim();
    if (!body) { $('reviewStatus').textContent = '先写点内容。'; return; }
    var project = ensureProject();
    var record = project.segments[state.selectedSegment];
    if (!record) return;
    record.comments.push({
      id: 'c' + Date.now(),
      ts: new Date().toISOString(),
      author: authorName(),
      body: body,
      resolved: false
    });
    $('commentInput').value = '';
    saveProject();
    renderReviewDetail();
    renderReview();
    $('reviewStatus').textContent = '已添加评论。';
  }

  function loadProject() {
    if (!window.TideProject) {
      try {
        var raw = window.localStorage.getItem(reviewStoreKey());
        state.project = raw ? JSON.parse(raw) : { version: 1, segments: {} };
      } catch (err) {
        state.project = { version: 1, segments: {} };
      }
      if (!state.project.segments) state.project.segments = {};
      return Promise.resolve(state.project);
    }
    return window.TideProject.load().then(function (result) {
      state.projectPath = result && result.path ? result.path : '';
      state.project = (result && result.data) || { version: 1, segments: {} };
      if (!state.project.segments) state.project.segments = {};
      return state.project;
    }).catch(function () {
      state.project = { version: 1, segments: {} };
    });
  }

  // ---------- translation memory ----------

  function tmIndex() {
    return window.TideTM.buildIndex(state.tm || []);
  }

  function persistTM() {
    try { window.localStorage.setItem('tide.tm', JSON.stringify(state.tm)); } catch (err) { /* quota */ }
  }

  function loadTM() {
    try {
      var raw = window.localStorage.getItem('tide.tm');
      state.tm = raw ? JSON.parse(raw) : [];
    } catch (err) { state.tm = []; }
    if (!Array.isArray(state.tm)) state.tm = [];
  }

  function mergeTM(units) {
    var index = tmIndex();
    var added = 0;
    (units || []).forEach(function (unit) {
      var source = String(unit.source || '').trim();
      var target = String(unit.target || '').trim();
      if (!source || !target || index.bySource[source]) return;
      state.tm.push({ source: source, target: target });
      index.bySource[source] = { source: source, target: target };
      added += 1;
    });
    persistTM();
    return added;
  }

  function renderTM() {
    var table = $('tmTable');
    var body = table.tBodies[0];
    body.textContent = '';
    $('tmCount').textContent = state.tm.length ? state.tm.length + ' 条记忆' : '记忆库为空';
    var query = ($('tmQuery').value || '').trim();
    if (!query) {
      table.hidden = true;
      $('tmEmpty').hidden = state.tm.length > 0;
      $('tmEmpty').textContent = state.tm.length ? '输入片段开始检索。' : '导入 TMX，或把当前工作表的已有译文合并进来。';
      return;
    }
    var hits = window.TideTM.concordance(tmIndex(), query, { limit: 50, threshold: 0.4 });
    table.hidden = hits.length === 0;
    $('tmEmpty').hidden = hits.length > 0;
    $('tmEmpty').textContent = '记忆库里没有匹配。';
    hits.forEach(function (hit) {
      var tr = document.createElement('tr');
      tr.appendChild(textNode('td', Math.round(hit.score * 100) + '%', 'num'));
      tr.appendChild(textNode('td', hit.entry.source.slice(0, 30), 'hint'));
      tr.appendChild(textNode('td', hit.entry.target.slice(0, 34)));
      var td = document.createElement('td');
      var use = document.createElement('button');
      use.className = 'act ghost';
      use.textContent = trText('采用');
      use.addEventListener('click', function () {
        adoptIntoDraft(hit.entry.target, '记忆匹配：' + (hit.entry.source || '').slice(0, 20));
      });
      td.appendChild(use);
      tr.appendChild(td);
      tr.classList.add('rowlink');
      tr.addEventListener('click', function (event) {
        if (event.target && event.target.tagName === 'BUTTON') return;
        if (!jumpToText(hit.entry.source, 'source', $('tmStats'))) {
          jumpToText(hit.entry.target, 'target', $('tmStats'));
        }
      });
      body.appendChild(tr);
    });
  }

  function tmAnalyze() {
    var result = buildRows();
    if (result.error) { $('tmStats').textContent = '未连接表格。'; return; }
    var sources = result.rows.map(function (row) { return row.source; });
    var stats = window.TideTM.analyze(sources, tmIndex());
    $('tmStats').textContent = '「' + result.sheetName + '」' + stats.total + ' 条源文：'
      + '精确 ' + stats.exact + '（' + stats.exactPct + '%） · '
      + '高相似 ' + stats.high + '（' + stats.highPct + '%） · '
      + '低相似 ' + stats.low + '（' + stats.lowPct + '%） · '
      + '新增 ' + stats.new + '（' + stats.newPct + '%） · '
      + '复用率 ' + stats.leveragePct + '%';
  }

  function tmCollectFromSheet() {
    var result = buildRows();
    if (result.error) { $('tmStats').textContent = '未连接表格。'; return; }
    var pairs = result.rows.filter(function (row) {
      return String(row.source || '').trim() && String(row.target || '').trim();
    });
    var added = mergeTM(pairs);
    renderTM();
    $('tmStats').textContent = '从「' + result.sheetName + '」合并 ' + added + ' 条新记忆。';
  }

  function tmImport(file) {
    var isSheet = /\.(xlsx|xls)$/i.test(file.name);
    var reader = new FileReader();
    reader.onload = function () {
      try {
        var units;
        if (isSheet) {
          var terms = parseWorkbook(reader.result);
          units = terms.map(function (term) { return { source: term.zh, target: term.en }; });
        } else {
          units = window.TideTM.parseTmx(String(reader.result));
        }
        var added = mergeTM(units);
        renderTM();
        $('tmStats').textContent = (isSheet ? 'Excel ' : 'TMX ') + '导入 ' + units.length +
          ' 条，新增 ' + added + ' 条。';
      } catch (err) {
        $('tmStats').textContent = '导入失败：' + err.message;
      }
    };
    if (isSheet) reader.readAsArrayBuffer(file);
    else reader.readAsText(file, 'utf-8');
  }

  function tmExport() {
    if (!state.tm.length) { $('tmStats').textContent = '记忆库为空，无法导出。'; return; }
    var locale = window.TideLangs ? window.TideLangs.get(state.settings.targetLang || 'en') : { tmx: 'en-US' };
    var xml = window.TideTM.buildTmx(state.tm, 'zh-CN', locale.tmx);
    var blob = new Blob([xml], { type: 'application/xml' });
    var link = document.createElement('a');
    link.href = URL.createObjectURL(blob);
    link.download = 'tide-memory.tmx';
    link.click();
    URL.revokeObjectURL(link.href);
    $('tmStats').textContent = '已导出 ' + state.tm.length + ' 条记忆。';
  }

  function tmExportChanges() {
    var project = state.project;
    if (!project) {
      loadProject().then(tmExportChanges);
      return;
    }
    if (!project.segments) {
      $('tmStats').textContent = '当前文档没有修改记忆。';
      return;
    }
    var units = [];
    var seen = {};
    var revisions = 0;
    Object.keys(project.segments).forEach(function (key) {
      var record = project.segments[key] || {};
      if (!record.revisions || !record.revisions.length) return;
      revisions += record.revisions.length;
      var source = String(record.source || '').trim();
      var target = String(record.target || '').trim();
      if (!target) {
        for (var i = record.revisions.length - 1; i >= 0; i -= 1) {
          if (String(record.revisions[i].after || '').trim()) {
            target = String(record.revisions[i].after).trim();
            break;
          }
        }
      }
      if (!source || !target) return;
      var pair = source + '\u0000' + target;
      if (seen[pair]) return;
      seen[pair] = true;
      units.push({ source: source, target: target });
    });
    if (!units.length) {
      $('tmStats').textContent = '当前文档没有可导出的修改记忆。';
      return;
    }
    var app = sheetApp();
    var book = app && app.ActiveWorkbook;
    var bookName = book && (book.Name || book.FullName) ? String(book.Name || book.FullName) : 'current';
    var baseName = bookName.replace(/\.[^.]+$/, '');
    var safeName = baseName.replace(/[\\/:*?"<>|]+/g, '-');
    var locale = window.TideLangs ? window.TideLangs.get(state.settings.targetLang || 'en') : { tmx: 'en-US' };
    var xml = window.TideTM.buildTmx(units, 'zh-CN', locale.tmx);
    var blob = new Blob([xml], { type: 'application/xml' });
    var link = document.createElement('a');
    link.href = URL.createObjectURL(blob);
    link.download = 'tide-changes-' + safeName + '.tmx';
    link.click();
    URL.revokeObjectURL(link.href);
    $('tmStats').textContent = '已导出当前文档 ' + units.length + ' 条修改记忆（' + revisions + ' 条修订）。';
  }

  // ---------- QA ----------

  function severityLabel(sev) {
    return sev === 'high' ? '高' : (sev === 'medium' ? '中' : '低');
  }

  // Every check the QA engine can emit, in the order the filter shows them.
  // The engine already reports empty targets; without 'empty' here the pane never
  // offered it and, because the run always passes an explicit list, every empty
  // translation was filtered out of the review result.
  var QA_CATEGORIES = ['empty', 'terminology', 'number', 'placeholder', 'punctuation',
                       'punct-format', 'whitespace', 'untranslated', 'length'];
  // Length is a machine estimate with a wide margin, so it stays off until a
  // reviewer asks for it.
  var QA_DEFAULT_SELECTION = ['empty', 'terminology', 'number', 'placeholder', 'punctuation',
                              'punct-format', 'whitespace', 'untranslated'];
  var QA_STORE_KEY = 'tide.qa.categories';
  var qaSelection = null;

  function qaSelected() {
    if (qaSelection) return qaSelection.slice();
    var saved = null;
    try { saved = window.localStorage.getItem(QA_STORE_KEY); } catch (err) { saved = null; }
    if (saved) {
      try {
        var parsed = JSON.parse(saved);
        if (Array.isArray(parsed)) {
          qaSelection = parsed.filter(function (k) { return QA_CATEGORIES.indexOf(k) > -1; });
          return qaSelection.slice();
        }
      } catch (err) { /* fall through to the default */ }
    }
    qaSelection = QA_DEFAULT_SELECTION.slice();
    return qaSelection.slice();
  }

  function qaSetSelected(list) {
    var clean = [];
    (list || []).forEach(function (k) {
      if (QA_CATEGORIES.indexOf(k) > -1 && clean.indexOf(k) === -1) clean.push(k);
    });
    qaSelection = clean;
    try { window.localStorage.setItem(QA_STORE_KEY, JSON.stringify(clean)); } catch (err) { /* ignore */ }
    renderQaFilter();
  }

  function qaOptionsFor(mode, only) {
    var list = Array.isArray(only) ? only.slice() : qaSelected();
    var options = {
      lang: state.settings.targetLang || 'en',
      // The pane always translates Chinese sources; documented default, not a
      // per-row guess. qa.js honours an explicit override.
      sourceLang: state.settings.sourceLang || 'zh-CN',
      only: list
    };
    if (list.indexOf('placeholder') > -1) options.checkPlaceholders = true;
    var label = '全部检查';
    if (mode === 'punct') {
      list = ['punctuation', 'punct-format'];
      options.only = list;
      label = '标点符号';
    } else if (mode === 'placeholder') {
      list = ['placeholder'];
      options.only = list;
      options.checkPlaceholders = true;
      label = '占位符';
    } else if (!list.length) {
      label = '未勾选检查项';
    } else if (list.length < QA_CATEGORIES.length) {
      label = '自选 ' + list.length + ' 项';
    }
    return { options: options, label: label, categories: list };
  }

  function renderQaFilter() {
    if (!window.document || !document.querySelectorAll) return;
    var list = qaSelected();
    var boxes = document.querySelectorAll('#qaFilter input[data-qa]');
    for (var i = 0; i < boxes.length; i += 1) {
      boxes[i].checked = list.indexOf(boxes[i].getAttribute('data-qa')) > -1;
    }
    var hint = $('qaFilterHint');
    if (hint) {
      hint.textContent = list.length
        ? '只运行勾选的 ' + list.length + ' 项检查' +
          (list.indexOf('length') > -1 ? '；长度按机器估算，误报较多' : '；长度检查未启用')
        : '未勾选任何检查项，运行质检不会产生结果';
    }
    var run = $('btnRunQA');
    if (run) run.disabled = list.length === 0;
  }

  // A workbook scan either covered every sheet or it did not. Saying "全部通过"
  // after skipping sheets that failed to read is a false clean bill of health.
  function qaCountText(findings, scan) {
    if (findings.length) {
      return findings.length + ' 个问题' + (scan && scan.failed && scan.failed.length ? '（扫描不完整）' : '');
    }
    if (scan && scan.failed && scan.failed.length) return '扫描不完整';
    return '无问题';
  }

  function qaSummaryText(label, scopeLabel, rowCount, sheetCount, summary, scan) {
    var head = '「' + label + '」「' + scopeLabel + '」';
    var counts = '高 ' + summary.bySeverity.high + ' · 中 ' + summary.bySeverity.medium +
      ' · 低 ' + summary.bySeverity.low;
    if (!scan) {
      // Single-sheet run: nothing was skipped, so the old wording still holds.
      if (!rowCount) return head + '没有可检查的行。';
      return findingsTail(findingsText(summary), head, sheetCount, rowCount, counts);
    }
    var failed = scan.failed || [];
    var tableLine = '共 ' + scan.total + ' 张表，成功扫描 ' + scan.scanned + ' 张' +
      (scan.empty ? '（其中 ' + scan.empty + ' 张可读但无可检查行）' : '') +
      (failed.length ? '，失败跳过 ' + failed.length + ' 张' : '');
    var detail = failed.slice(0, 3).map(function (item) {
      return '「' + item.name + '」' + item.reason;
    }).join('，') + (failed.length > 3 ? ' 等' : '');
    if (failed.length) {
      return head + '扫描不完整：' + tableLine + '。失败的检查表：' + detail +
        '。已扫描部分 ' + rowCount + ' 条，' + counts + '；结论仅覆盖已扫描的表。';
    }
    if (!rowCount) return head + tableLine + '，没有可检查的行。';
    if (!summary.total) return head + tableLine + '，' + rowCount + ' 条全部通过。';
    return head + tableLine + '，' + rowCount + ' 条：' + counts +
      '（' + findingsText(summary) + '）';
  }

  function findingsText(summary) {
    var parts = Object.keys(summary.byCategory).sort().map(function (key) {
      return key + ' ' + summary.byCategory[key];
    });
    return parts.join('，');
  }

  function findingsTail(parts, head, sheetCount, rowCount, counts) {
    return head + (sheetCount ? sheetCount + ' 张表 · ' : '') + rowCount + ' 条：' + counts +
      (parts ? '（' + parts + '）' : '');
  }

  function renderQAResult(findings, label, scopeLabel, rowCount, sheetCount, scan) {
    state.qaFindings = findings;
    var summary = window.TideQA.summarize(findings);
    $('qaCount').textContent = qaCountText(findings, scan);
    $('qaSummary').textContent = qaSummaryText(label, scopeLabel, rowCount, sheetCount, summary, scan);
    var table = $('qaTable');
    var body = table.tBodies[0];
    body.textContent = '';
    table.hidden = findings.length === 0;
    findings.slice(0, 300).forEach(function (finding) {
      var tr = document.createElement('tr');
      tr.appendChild(textNode('td', (sheetCount ? (finding.sheet || '') + ' · ' : '') + String(finding.row), 'num'));
      var sev = textNode('td', severityLabel(finding.severity), 'num');
      sev.style.color = finding.severity === 'high' ? 'var(--red)'
        : (finding.severity === 'medium' ? 'var(--orange)' : 'var(--label-3)');
      tr.appendChild(sev);
      tr.appendChild(textNode('td', finding.category, 'num'));
      tr.appendChild(renderQaMessage(finding));
      tr.classList.add('rowlink');
      tr.addEventListener('click', function () {
        var sheetName = finding.sheet || state.sheetName;
        jumpToRow(finding.row, sheetName, $('qaSummary'));
        $('qaSummary').textContent = (sheetName ? sheetName + ' · ' : '') + '第 ' + finding.row + ' 行 · ' +
          $('qaSummary').textContent + ' · ' + finding.category + '：' + finding.message.slice(0, 40);
      });
      body.appendChild(tr);
    });
  }

  function runQAWorkbook(mode) {
    if (mode !== 'punct' && mode !== 'placeholder' && !qaSelected().length) {
      $('qaSummary').textContent = '未勾选任何检查项，运行质检不会产生结果。';
      return;
    }
    var app = sheetApp();
    var book = app && app.ActiveWorkbook;
    var sheets = book && book.Worksheets;
    if (!sheets) { $('qaSummary').textContent = '未连接表格。'; return; }
    var total = 0;
    try { total = Number(sheets.Count) || 0; } catch (err) { total = 0; }
    if (!total) { $('qaSummary').textContent = '当前工作簿没有工作表。'; return; }
    var spec = qaOptionsFor(mode);
    state.qaMode = spec.label;
    $('qaCount').textContent = '检测中…';
    $('qaTable').hidden = true;
    var findings = [];
    var rowsTotal = 0;
    var sheetCount = 0;
    var scan = { total: total, scanned: 0, empty: 0, failed: [] };
    var index = 1;
    function sheetName(sheet, fallback) {
      try { return (sheet && sheet.Name) ? String(sheet.Name) : fallback; }
      catch (err) { return fallback; }
    }
    function step() {
      if (index > total) {
        renderQAResult(findings, spec.label, '全表', rowsTotal, sheetCount, scan);
        return;
      }
      var position = index;
      var sheet = null;
      var sheetNameText = '第 ' + position + ' 张';
      try {
        sheet = sheets.Item(position);
        sheetNameText = sheetName(sheet, sheetNameText);
      } catch (err) {
        sheet = null;
        scan.failed.push({ name: sheetNameText, reason: '无法访问该工作表' });
      }
      if (!sheet) {
        // Item() can return null instead of throwing; that is still a skipped sheet.
        if (!scan.failed.length || scan.failed[scan.failed.length - 1].name !== sheetNameText) {
          scan.failed.push({ name: sheetNameText, reason: '取不到工作表对象' });
        }
      }
      index += 1;
      if (sheet) {
        var result = null;
        try {
          result = buildRows(sheet, true);
        } catch (err) {
          result = null;
          scan.failed.push({ name: sheetNameText, reason: (err && err.message) || '读取异常' });
        }
        if (result) {
          if (result.error) {
            scan.failed.push({ name: sheetNameText, reason: result.error });
          } else if (!result.rows.length) {
            scan.scanned += 1;
            scan.empty += 1;
          } else {
            // Count the sheet only after the engine returned. A throwing engine
            // used to leave 成功扫描/已检查 already incremented, so one broken
            // sheet reported as both scanned and failed.
            var sheetFindings = null;
            try {
              sheetFindings = window.TideQA.runQA(result.rows, state.matchTerms, spec.options) || [];
            } catch (err2) {
              scan.failed.push({
                name: sheetNameText,
                reason: '审校引擎异常：' + ((err2 && err2.message) || '未知错误')
              });
            }
            if (sheetFindings) {
              scan.scanned += 1;
              sheetCount += 1;
              rowsTotal += result.rows.length;
              findings = findings.concat(sheetFindings);
            }
          }
        }
      }
      $('qaSummary').textContent = '检测全表 ' + Math.min(index - 1, total) + ' / ' + total +
        '，已检查 ' + rowsTotal + ' 条' +
        (scan.failed.length ? '，失败 ' + scan.failed.length + ' 张' : '') + '…';
      window.setTimeout(step, 0);
    }
    step();
  }

  function runQA(mode) {
    if (mode !== 'punct' && mode !== 'placeholder' && !qaSelected().length) {
      $('qaSummary').textContent = '未勾选任何检查项，运行质检不会产生结果。';
      return;
    }
    var scope = $('qaScope') ? $('qaScope').value : 'sheet';
    if (scope === 'workbook') { runQAWorkbook(mode); return; }
    var result = buildRows();
    if (result.error) { $('qaSummary').textContent = '未连接表格。'; return; }
    var spec = qaOptionsFor(mode);
    state.qaMode = spec.label;
    var findings = window.TideQA.runQA(result.rows, state.matchTerms, spec.options);
    renderQAResult(findings, spec.label, result.sheetName, result.rows.length, 0);
  }

  function escapeRegExp(text) {
    return String(text).replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  }

  function markTokens(text, tokens) {
    var node = document.createElement('span');
    var list = (tokens || []).filter(Boolean);
    if (!list.length) { node.textContent = text; return node; }
    var re = new RegExp('(' + list.map(escapeRegExp).join('|') + ')');
    String(text).split(re).forEach(function (part) {
      if (!part) return;
      if (list.indexOf(part) > -1) {
        var mark = document.createElement('mark');
        mark.className = 'qa-mark';
        mark.textContent = part;
        node.appendChild(mark);
      } else {
        node.appendChild(document.createTextNode(part));
      }
    });
    return node;
  }

  function renderQaMessage(finding) {
    var cell = document.createElement('td');
    var text = document.createElement('div');
    text.appendChild(markTokens(finding.message, finding.highlight));
    cell.appendChild(text);
    if (finding.target && finding.highlight && finding.highlight.length) {
      var snippet = document.createElement('div');
      snippet.className = 'qa-snippet';
      snippet.appendChild(markTokens(String(finding.target).slice(0, 60), finding.highlight));
      cell.appendChild(snippet);
    }
    return cell;
  }

  function exportQA() {
    var findings = state.qaFindings || [];
    if (!findings.length) { $('qaSummary').textContent = '先运行一次质检。'; return; }
    var header = ['sheet', 'row', 'severity', 'category', 'message', 'source', 'target'];
    var lines = [header.join(',')];
    findings.forEach(function (f) {
      var cells = [f.sheet, f.row, f.severity, f.category, f.message, f.source, f.target].map(function (value) {
        return '"' + String(value == null ? '' : value).replace(/"/g, '""') + '"';
      });
      lines.push(cells.join(','));
    });
    // Excel reads a UTF-8 CSV without a BOM as the system code page, which turns
    // every Chinese message into mojibake. The BOM costs three bytes.
    var blob = new Blob(['\ufeff' + lines.join('\n')], { type: 'text/csv;charset=utf-8' });
    var link = document.createElement('a');
    link.href = URL.createObjectURL(blob);
    link.download = 'tide-qa.csv';
    link.click();
    URL.revokeObjectURL(link.href);
  }

  // ---------- segment grid ----------

  function gridIssuesFor(row, terms) {
    try {
      var spec = qaOptionsFor('all');
      if (!spec.categories.length) return 0;
      return window.TideQA.checkRow({ row: row.row, sheet: row.sheet, source: row.source, target: row.target },
        terms, spec.options).length;
    } catch (err) {
      return 0;
    }
  }

  function gridPendingRevision(row) {
    var project = state.project;
    if (!project || !project.segments) return 0;
    var record = project.segments[segKey(row.sheet, row.row, row.targetCol)];
    return record ? pendingCount(record) : 0;
  }

  function writeGridCell(row, value) {
    var sheet = sheetByName(row.sheet);
    if (!sheet) { $('gridHint').textContent = '未连接表格。'; return false; }
    if (row.blocked) { $('gridHint').textContent = '该组没有 EN 列，右侧被下一组占用，不能写入。'; return false; }
    var before = row.target;
    archivePrevious(sheet, row.row, before, row.oldCol);
    try {
      sheet.Range((row.targetCol || state.settings.targetCol) + row.row).Value2 = value;
    } catch (err) {
      $('gridHint').textContent = '写入失败：' + err.message;
      return false;
    }
    row.target = value;
    trackSessionEdit('译文', row.sheet, row.row, row.targetCol || state.settings.targetCol,
      row.source, before, value);
    rememberPair(row.sheet, row.row, row.source, value);
    recordRevision(row.sheet, row.row, row.source, before, value, row.targetCol);
    recordWrite({ sheet: row.sheet, row: row.row, source: row.source }, before, value);
    return true;
  }

  function locateGridRow(row) {
    var sheet = sheetByName(row.sheet);
    if (!sheet) { $('gridHint').textContent = '未连接表格。'; return; }
    var address = (row.targetCol || state.settings.targetCol) + row.row;
    var ok = revealCell(sheet, address);
    selectGridRow(row.row);
    $('gridHint').textContent = ok
      ? ('已定位 ' + row.sheet + '!' + address + '（译文单元格）')
      : ('定位失败：' + row.sheet + '!' + address);
  }

  function selectGridRow(rowNumber) {
    var rows = document.querySelectorAll('#gridTable tbody tr');
    for (var i = 0; i < rows.length; i += 1) {
      rows[i].className = Number(rows[i].dataset.row) === rowNumber ? 'on' : '';
    }
  }

  function updateGridRow(tr, row) {
    var cells = tr.querySelectorAll('td');
    var qaCell = cells[cells.length - 1];
    if (!qaCell) return;
    var issues = gridIssuesFor(row, state.matchTerms);
    qaCell.textContent = issues ? String(issues) : '—';
    qaCell.className = issues ? 'num grid-qa' : 'num grid-qa ok';
  }

  function renderGrid() {
    var result = buildRows();
    if (result.error) { $('gridHint').textContent = '未连接表格。'; return; }
    state.gridRows = result.rows.map(function (row) {
      row.sheet = result.sheetName;
      return row;
    });
    var filter = $('gridFilter').value;
    var rows = state.gridRows.filter(function (row) {
      if (filter === 'empty') return !String(row.target || '').trim();
      if (filter === 'qa') return gridIssuesFor(row, state.matchTerms) > 0;
      if (filter === 'rev') return gridPendingRevision(row) > 0;
      return true;
    });
    var shown = rows.slice(0, 200);
    var table = $('gridTable');
    var body = table.tBodies[0];
    body.textContent = '';
    table.hidden = shown.length === 0;
    $('gridCount').textContent = rows.length
      ? trFormat('grid.count', '{shown} / {total} 条', { shown: shown.length, total: rows.length }) +
        (rows.length > shown.length ? tr('grid.limit', '（仅显示前 200）') : '')
      : tr('grid.noMatch', '没有符合条件的条目');
    shown.forEach(function (row) {
      var tr = document.createElement('tr');
      tr.dataset.row = String(row.row);
      tr.appendChild(textNode('td', (row.targetCol || state.settings.targetCol) + row.row, 'num'));
      var tdSource = document.createElement('td');
      tdSource.appendChild(textNode('div', row.source.slice(0, 60), 'zh'));
      tr.appendChild(tdSource);
      var tdTarget = document.createElement('td');
      var input = document.createElement('input');
      input.className = 'grid-cell';
      input.value = row.target || '';
      if (row.missingTarget) input.placeholder = 'BLANK';
      if (row.blocked) {
        input.disabled = true;
        input.title = '该组没有 EN 列，右侧是下一组的表头，不能写入';
      }
      input.addEventListener('change', function () {
        if (writeGridCell(row, input.value)) {
          tr.classList.add('dirty');
          // Update this row in place; rebuilding the grid would replace the
          // input the user is still in.
          updateGridRow(tr, row);
        }
      });
      tdTarget.appendChild(input);
      tr.appendChild(tdTarget);
      var issues = gridIssuesFor(row, state.matchTerms);
      var tdQA = textNode('td', issues ? String(issues) : '—', 'num');
      tdQA.className = issues ? 'num grid-qa' : 'num grid-qa ok';
      tr.appendChild(tdQA);
      tr.title = '点击定位到表格中的译文单元格';
      tr.addEventListener('mousedown', function () { selectGridRow(row.row); });
      tr.addEventListener('click', function (event) {
        if (event.target && event.target.tagName === 'INPUT') return;
        locateGridRow(row);
      });
      body.appendChild(tr);
    });
  }

  // ---------- project-wide analysis ----------

  function rowsForSheet(sheet) {
    var used;
    try { used = sheet.UsedRange; } catch (err) { return []; }
    if (!used) return [];
    var grid = toGrid(used.Value2);
    var startRow = Number(used.Row) || 1;
    var startCol = Number(used.Column) || 1;
    var srcIdx = colToNumber(state.settings.sourceCol) - startCol;
    var tgtIdx = colToNumber(state.settings.targetCol) - startCol;
    if (srcIdx < 0) return [];
    var headerAt = 0;
    for (var h = 0; h < grid.length; h += 1) {
      if (cellText(grid, h, srcIdx).trim()) { headerAt = h; break; }
    }
    var rows = [];
    for (var r = headerAt + 1; r < grid.length; r += 1) {
      var source = cellText(grid, r, srcIdx);
      if (!source.trim()) continue;
      rows.push({
        row: startRow + r,
        sheet: sheet.Name,
        source: source,
        target: tgtIdx >= 0 ? cellText(grid, r, tgtIdx) : ''
      });
    }
    return rows;
  }

  function analyzeWorkbook() {
    var app = sheetApp();
    var book = app && app.ActiveWorkbook;
    if (!book || !book.Worksheets) { $('projectSummary').textContent = '未连接工作簿。'; return; }
    var sheets = book.Worksheets;
    var count = 0;
    try { count = sheets.Count; } catch (err) { count = 0; }
    var results = [];
    var index = 1;
    var btn = $('btnProjectScan');
    btn.disabled = true;
    $('projectSummary').textContent = '分析中…';

    function step() {
      if (index > count) {
        state.projectScan = results;
        renderProject();
        btn.disabled = false;
        return;
      }
      var sheet = null;
      try { sheet = sheets.Item(index); } catch (err) { sheet = null; }
      if (sheet) {
        var rows = rowsForSheet(sheet);
        if (rows.length) {
          var translated = rows.filter(function (row) { return String(row.target || '').trim(); }).length;
          var stats = window.TideTM.analyze(rows.map(function (r) { return r.source; }), tmIndex());
          var issues = 0;
          try {
            issues = window.TideQA.runQA(rows.slice(0, 2000), state.matchTerms, {
              lang: state.settings.targetLang || 'en', sourceLang: state.settings.sourceLang || 'zh-CN'
            }).length;
          } catch (err) { issues = 0; }
          results.push({
            name: sheet.Name, total: rows.length, translated: translated,
            empty: rows.length - translated, leverage: stats.leveragePct, issues: issues
          });
        }
      }
      index += 1;
      $('projectSummary').textContent = '分析中 ' + index + '/' + count + ' …';
      window.setTimeout(step, 0);
    }
    step();
  }

  function renderProject() {
    var table = $('projectTable');
    var body = table.tBodies[0];
    body.textContent = '';
    var rows = state.projectScan || [];
    table.hidden = rows.length === 0;
    var totals = rows.reduce(function (acc, row) {
      acc.total += row.total; acc.translated += row.translated; acc.empty += row.empty; acc.issues += row.issues;
      return acc;
    }, { total: 0, translated: 0, empty: 0, issues: 0 });
    $('projectCount').textContent = rows.length
      ? rows.length + ' 张表 · ' + totals.total + ' 条 · 已译 ' + totals.translated + ' · 问题 ' + totals.issues
      : '';
    rows.forEach(function (row) {
      var tr = document.createElement('tr');
      tr.appendChild(textNode('td', row.name, 'hint'));
      tr.appendChild(textNode('td', String(row.total), 'num'));
      tr.appendChild(textNode('td', row.translated + ' / ' + row.total, 'num'));
      tr.appendChild(textNode('td', row.leverage + '%', 'num'));
      tr.appendChild(textNode('td', String(row.issues), 'num'));
      body.appendChild(tr);
    });
    if (rows.length) {
      $('projectSummary').textContent = '合计 ' + totals.total + ' 条，已译 ' + totals.translated +
        '，未译 ' + totals.empty + '，QA 问题 ' + totals.issues + '。';
    }
  }

  // ---------- project profiles ----------
  // Reserved entry: the selector exists and switching applies a table rule,
  // but profile management (create/edit) is intentionally not wired yet.

  function loadProfiles() {
    var saved = readJSON(K.profiles, null);
    if (saved && saved.length) state.profiles = saved;
    else state.profiles = [{ id: 'default', name: '当前项目', note: '', columns: JSON.parse(JSON.stringify(state.settings)) }];
    state.activeProfile = window.localStorage.getItem('tide.activeProfile') || state.profiles[0].id;
    if (!state.profiles.some(function (p) { return p.id === state.activeProfile; })) {
      state.activeProfile = state.profiles[0].id;
    }
  }

  function persistProfiles() {
    window.localStorage.setItem(K.profiles, JSON.stringify(state.profiles));
    window.localStorage.setItem('tide.activeProfile', state.activeProfile);
  }

  function renderProjects() {
    var select = $('projectSelect');
    if (!select) return;
    select.textContent = '';
    state.profiles.forEach(function (profile) {
      var option = document.createElement('option');
      option.value = profile.id;
      option.textContent = profile.name;
      option.selected = profile.id === state.activeProfile;
      select.appendChild(option);
    });
  }

  function applyProfile(id) {
    var profile = state.profiles.find(function (p) { return p.id === id; });
    if (!profile) return;
    state.activeProfile = id;
    state.settings = Object.assign({}, state.settings, profile.columns || {});
    $('colSource').value = state.settings.sourceCol;
    $('colTarget').value = state.settings.targetCol;
    if ($('colOld')) $('colOld').value = state.settings.oldCol || 'E';
    if ($('targetLang') && window.TideLangs) {
      var select = $('targetLang');
      select.textContent = '';
      window.TideLangs.list.forEach(function (lang) {
        var option = document.createElement('option');
        option.value = lang.code;
        option.textContent = lang.name + (lang.native && lang.native !== lang.name ? ' · ' + lang.native : '');
        option.selected = lang.code === (state.settings.targetLang || 'en');
        select.appendChild(option);
      });
    }
    writeJSON(K.settings, state.settings);
    persistProfiles();
    renderProjects();
    loadEntries();
    renderEntry();
  }

  function saveColumnsToProfile() {
    var profile = state.profiles.find(function (p) { return p.id === state.activeProfile; });
    if (!profile) return;
    profile.columns = JSON.parse(JSON.stringify(state.settings));
    persistProfiles();
  }

  // ---------- content scrollbars (vertical + horizontal) ----------

  function updateMainScroll() {
    var el = $('mainScroll');
    if (!el) return;
    updateRail('V', el.scrollHeight, el.clientHeight, el.scrollTop, el);
    updateRail('H', el.scrollWidth, el.clientWidth, el.scrollLeft, el);
  }

  function updateRail(axis, total, view, offset) {
    var rail = $('mainRail' + axis);
    var thumb = $('mainThumb' + axis);
    if (!rail || !thumb) return;
    var overflow = total > view + 1;
    rail.classList.toggle('on', overflow);
    if (!overflow) return;
    var track = axis === 'V' ? rail.clientHeight : rail.clientWidth;
    var size = Math.max(30, Math.round(track * (view / total)));
    var max = track - size;
    var progress = offset / Math.max(1, total - view);
    if (axis === 'V') {
      thumb.style.height = size + 'px';
      thumb.style.top = Math.round(max * progress) + 'px';
    } else {
      thumb.style.width = size + 'px';
      thumb.style.left = Math.round(max * progress) + 'px';
    }
  }

  function wireMainScroll() {
    var el = $('mainScroll');
    if (!el) return;
    el.addEventListener('scroll', updateMainScroll);
    window.addEventListener('resize', updateMainScroll);
    ['V', 'H'].forEach(function (axis) {
      var rail = $('mainRail' + axis);
      var thumb = $('mainThumb' + axis);
      if (!rail || !thumb) return;
      var dragging = false;
      var start = 0;
      var startOffset = 0;
      thumb.addEventListener('mousedown', function (event) {
        dragging = true;
        start = axis === 'V' ? event.clientY : event.clientX;
        startOffset = axis === 'V' ? el.scrollTop : el.scrollLeft;
        event.preventDefault();
      });
      document.addEventListener('mousemove', function (event) {
        if (!dragging) return;
        var track = axis === 'V' ? rail.clientHeight : rail.clientWidth;
        var size = axis === 'V' ? thumb.offsetHeight : thumb.offsetWidth;
        var max = track - size;
        if (max <= 0) return;
        var total = axis === 'V' ? el.scrollHeight - el.clientHeight : el.scrollWidth - el.clientWidth;
        var delta = ((axis === 'V' ? event.clientY : event.clientX) - start) * (total / max);
        if (axis === 'V') el.scrollTop = startOffset + delta;
        else el.scrollLeft = startOffset + delta;
      });
      document.addEventListener('mouseup', function () { dragging = false; });
      rail.addEventListener('mousedown', function (event) {
        if (event.target === thumb) return;
        var rect = rail.getBoundingClientRect();
        var ratio = axis === 'V'
          ? (event.clientY - rect.top) / rect.height
          : (event.clientX - rect.left) / rect.width;
        if (axis === 'V') el.scrollTop = ratio * (el.scrollHeight - el.clientHeight);
        else el.scrollLeft = ratio * (el.scrollWidth - el.clientWidth);
      });
    });
    if (window.MutationObserver) {
      var timer = 0;
      new MutationObserver(function () {
        window.clearTimeout(timer);
        timer = window.setTimeout(updateMainScroll, 60);
      }).observe(el, { childList: true, subtree: true, characterData: true });
    }
    updateMainScroll();
  }

  // ---------- tab strip scrollbar ----------

  function updateTabScroll() {
    var nav = $('tabs');
    var bar = $('tabScroll');
    var thumb = $('tabThumb');
    if (!nav || !bar || !thumb) return;
    var overflow = nav.scrollWidth > nav.clientWidth + 1;
    bar.classList.toggle('on', overflow);
    if (!overflow) return;
    var trackWidth = bar.clientWidth;
    var width = Math.max(32, Math.round(trackWidth * (nav.clientWidth / nav.scrollWidth)));
    var maxLeft = trackWidth - width;
    var progress = nav.scrollLeft / Math.max(1, nav.scrollWidth - nav.clientWidth);
    thumb.style.width = width + 'px';
    thumb.style.left = Math.round(maxLeft * progress) + 'px';
  }

  function wireTabScroll() {
    var nav = $('tabs');
    var thumb = $('tabThumb');
    var bar = $('tabScroll');
    if (!nav || !thumb || !bar) return;
    nav.addEventListener('scroll', updateTabScroll);
    window.addEventListener('resize', updateTabScroll);
    var dragging = false;
    var startX = 0;
    var startLeft = 0;
    thumb.addEventListener('mousedown', function (event) {
      dragging = true;
      startX = event.clientX;
      startLeft = nav.scrollLeft;
      event.preventDefault();
    });
    document.addEventListener('mousemove', function (event) {
      if (!dragging) return;
      var maxLeft = bar.clientWidth - thumb.offsetWidth;
      if (maxLeft <= 0) return;
      var delta = (event.clientX - startX) * ((nav.scrollWidth - nav.clientWidth) / maxLeft);
      nav.scrollLeft = startLeft + delta;
    });
    document.addEventListener('mouseup', function () { dragging = false; });
    bar.addEventListener('mousedown', function (event) {
      if (event.target === thumb) return;
      var rect = bar.getBoundingClientRect();
      var ratio = (event.clientX - rect.left) / rect.width;
      nav.scrollLeft = ratio * (nav.scrollWidth - nav.clientWidth);
    });
    updateTabScroll();
    updateMainScroll();
  }

  // ---------- key lookup ----------

  // Keys live in their own columns ("完整Key" / "完整Key（复制用）"), which are
  // unrelated to the translation columns, so they are detected from the header.
  function keyColumns(grid) {
    var limit = Math.min(grid.length, 12);
    for (var r = 0; r < limit; r += 1) {
      var line = grid[r] || [];
      var keyIdx = -1;
      var copyIdx = -1;
      for (var c = 0; c < line.length; c += 1) {
        var text = String(line[c] == null ? '' : line[c]).trim();
        if (!text) continue;
        if (!/完整\s*key/i.test(text)) continue;
        if (/复制/.test(text)) { if (copyIdx < 0) copyIdx = c; }
        else if (keyIdx < 0) keyIdx = c;
      }
      if (keyIdx > -1 || copyIdx > -1) return { keyIdx: keyIdx, copyIdx: copyIdx, headerRow: r };
    }
    return null;
  }

  function collectKeyRows(sheet) {
    var used;
    try { used = sheet.UsedRange; } catch (err) { return null; }
    if (!used) return null;
    var grid = toGrid(used.Value2);
    if (!grid.length) return null;
    var startRow = Number(used.Row) || 1;
    var startCol = Number(used.Column) || 1;
    var cols = keyColumns(grid);
    if (!cols) return null;
    var headerAt = Math.max(detectHeaderEnd(grid), cols.headerRow);
    var srcIdx = colToNumber(state.settings.sourceCol) - startCol;
    var tgtIdx = colToNumber(state.settings.targetCol) - startCol;
    var rows = [];
    for (var r = headerAt + 1; r < grid.length; r += 1) {
      var key = cols.keyIdx > -1 ? cellText(grid, r, cols.keyIdx).trim() : '';
      var copyKey = cols.copyIdx > -1 ? cellText(grid, r, cols.copyIdx).trim() : '';
      if (!key && !copyKey) continue;
      rows.push({
        row: startRow + r,
        sheet: sheet.Name,
        key: key,
        copyKey: copyKey,
        source: cols.keyIdx > -1 ? (srcIdx >= 0 ? cellText(grid, r, srcIdx) : '') : '',
        target: tgtIdx >= 0 ? cellText(grid, r, tgtIdx) : ''
      });
    }
    return rows;
  }

  function keyScore(item, query) {
    var q = query.toLowerCase();
    var key = (item.key || '').toLowerCase();
    var copy = (item.copyKey || '').toLowerCase();
    if (key === q || copy === q) return 1;
    if (key.indexOf(q) > -1 || copy.indexOf(q) > -1) return 0.9;
    var best = Math.max(window.TideEngine.similarity(item.key || '', query),
                        window.TideEngine.similarity(item.copyKey || '', query));
    return best;
  }

  function runKeySearch() {
    var query = String($('keyQuery').value || '').trim();
    var table = $('keyTable');
    var body = table.tBodies[0];
    body.textContent = '';
    if (!query) {
      table.hidden = true;
      $('keyHint').textContent = '输入 Key 或片段后点「搜索」。';
      $('keyCount').textContent = '';
      return;
    }
    var app = sheetApp();
    if (!app || !app.ActiveWorkbook) { $('keyHint').textContent = '未连接工作簿。'; return; }

    var sheets = app.ActiveWorkbook.Worksheets;
    var whole = $('keyWholeBook').checked;
    var count = 0;
    try { count = sheets.Count; } catch (err) { count = 0; }
    var targets = [];
    if (whole) {
      for (var i = 1; i <= count; i += 1) targets.push(sheets.Item(i));
    } else {
      targets.push(currentSheet());
    }

    var found = [];
    var missing = [];
    var exactOnly = $('keyExactOnly').checked;
    targets.forEach(function (sheet) {
      if (!sheet) return;
      var rows = collectKeyRows(sheet);
      if (!rows) { missing.push(sheet.Name); return; }
      rows.forEach(function (item) {
        var score = keyScore(item, query);
        if (score >= 0.5 && (!exactOnly || score === 1)) {
          found.push({ item: item, score: score, exact: score === 1 });
        }
      });
    });

    found.sort(function (a, b) { return (b.exact - a.exact) || (b.score - a.score); });
    var shown = found.slice(0, 200);
    var exactCount = found.filter(function (hit) { return hit.exact; }).length;
    table.hidden = shown.length === 0;
    $('keyCount').textContent = found.length
      ? '精确 ' + exactCount + ' · 近似 ' + (found.length - exactCount)
      : '无匹配';
    $('keyHint').textContent = missing.length
      ? '这些表没有「完整Key」列，已跳过：' + missing.join('、')
      : '点任意结果跳到对应词条。';

    shown.forEach(function (hit) {
      var item = hit.item;
      var tr = document.createElement('tr');
      var posCell = textNode('td', item.sheet + '!' + item.row, 'num');
      var badge = document.createElement('span');
      badge.className = 'match-badge' + (hit.exact ? ' exact' : '');
      badge.textContent = hit.exact ? '精确' : Math.round(hit.score * 100) + '%';
      posCell.appendChild(badge);
      tr.appendChild(posCell);
      var keyCell = document.createElement('td');
      var keyLine = document.createElement('div');
      keyLine.className = 'keycell';
      keyLine.textContent = item.key || '—';
      keyCell.appendChild(keyLine);
      if (item.copyKey && item.copyKey !== item.key) {
        var copyLine = document.createElement('div');
        copyLine.className = 'copycell';
        copyLine.textContent = '复制用：' + item.copyKey;
        keyCell.appendChild(copyLine);
      }
      tr.appendChild(keyCell);
      var textCell = document.createElement('td');
      var src = document.createElement('div');
      src.textContent = (item.source || '').slice(0, 40) || '—';
      textCell.appendChild(src);
      var tgt = document.createElement('div');
      tgt.className = 'hint';
      tgt.textContent = (item.target || '').slice(0, 40) || '（未译）';
      textCell.appendChild(tgt);
      tr.appendChild(textCell);
      tr.addEventListener('click', function () {
        var sheet = sheetByName(item.sheet);
        var address = (item.source && state.settings.sourceCol ? state.settings.sourceCol : state.settings.sourceCol) + item.row;
        var ok = revealCell(sheet, address);
        $('keyHint').textContent = ok
          ? '已定位 ' + item.sheet + '!' + address
          : '定位失败：' + item.sheet + '!' + address;
      });
      body.appendChild(tr);
    });
  }

  function renderPosition() {
    var sheetLabel = state.sheetName ? ' · ' + state.sheetName : '';
    var base = state.entries.length
      ? (state.cursor + 1) + ' / ' + state.entries.length + sheetLabel
      : '0 / 0';
    if (state.sheetMismatch) base += ' · 表已切换，点「刷新条目」';
    $('entryPos').textContent = base;
  }

  function focusTranslateEntry(source, target) {
    var wanted = String(source || '').trim();
    if (!wanted) return false;
    var entries = state.entries || [];
    var first = -1;
    for (var i = 0; i < entries.length; i += 1) {
      if (String(entries[i].source || '').trim() !== wanted) continue;
      if (first < 0) first = i;
      if (target != null && String(entries[i].target || '') === String(target)) {
        first = i;
        break;
      }
    }
    if (first < 0) return false;
    state.cursor = first;
    renderEntry();
    return true;
  }

  function applyPendingTranslateFocus() {
    var pending = state.pendingTranslateFocus;
    if (!pending) return false;
    var found = focusTranslateEntry(pending.source, pending.target);
    if (found) state.pendingTranslateFocus = null;
    return found;
  }

  function renderEntryTerms(source) {
    try {
    var field = $('entryTermField');
    if (!field) return;
    var text = String(source || '');
    var hits = text ? window.TideEngine.findMatches(text, state.matchTerms) : [];
    var seen = {};
    var terms = [];
    (hits || []).forEach(function (hit) {
      var term = hit && hit.term;
      if (!term || (!term.zh && !term.en)) return;
      var key = (term.zh || '') + '\u0000' + (term.en || '');
      if (seen[key]) return;
      seen[key] = 1;
      terms.push(term);
    });
    if (!terms.length) {
      field.hidden = true;
      $('entryTermHits').textContent = '';
      $('entrySourceHighlight').textContent = '';
      $('entryTermCount').textContent = '';
      return;
    }
    field.hidden = false;
    $('entryTermCount').textContent = trFormat('entry.termCount', '{count} 条', { count: terms.length });
    var preview = $('entrySourceHighlight');
    preview.textContent = '';
    preview.appendChild(markTokens(text, terms.map(function (term) { return term.zh; }).filter(Boolean)));
    var box = $('entryTermHits');
    box.textContent = '';
    terms.forEach(function (term) {
      var chip = document.createElement('button');
      chip.type = 'button';
      chip.className = 'term-chip';
      chip.title = '采用此术语并填入译文草稿' + (term.note ? '\n' + term.note : '');
      var zh = document.createElement('b'); zh.textContent = term.zh || '';
      var arrow = document.createElement('span'); arrow.textContent = '→';
      var en = document.createElement('span'); en.textContent = term.en || '（无译文）';
      chip.append(zh, arrow, en);
      chip.addEventListener('click', function () {
        adoptIntoDraft(term.en || '', (term.zh || '') + ' → ' + (term.en || ''));
      });
      box.appendChild(chip);
    });
    $('entryTermHint').textContent = trFormat('entry.termHint', '已标出 {count} 条命中术语；点击术语填入译文草稿。', { count: terms.length });
    } catch (err) {
      paneLog('terms:error', { message: String(err && err.message).slice(0, 100) });
      var termField = $('entryTermField');
      if (termField) termField.hidden = true;
    }
  }

  function renderEntry() {
    var entry = currentEntry();
    renderPosition();
    if (!entry) {
      $('entrySource').value = '';
      $('entryDraft').value = '';
      $('entryCheck').textContent = '';
      renderMemory(null);
      renderEntryTerms('');
      return;
    }
    $('entrySource').value = entry.source;
    $('entrySource').classList.remove('dirty');
    state.sourceDirty = false;
    $('entryDraft').value = entry.target || '';
    $('entryCheck').textContent = describeEntry(entry, $('entryDraft').value);
    renderMemory(entry, entry.source);
    renderEntryTerms(entry.source);
  }

  // WPS's CEF host swallows the usual shortcuts, so copying goes through an
  // explicit path: async clipboard first, hidden textarea + execCommand second.
  function copyText(text) {
    if (!text) return Promise.resolve(false);
    if (navigator.clipboard && navigator.clipboard.writeText) {
      return navigator.clipboard.writeText(text).then(function () { return true; }).catch(function () {
        return legacyCopy(text);
      });
    }
    return Promise.resolve(legacyCopy(text));
  }

  function legacyCopy(text) {
    var area = document.createElement('textarea');
    area.className = 'clip';
    area.value = text;
    document.body.appendChild(area);
    area.focus();
    area.select();
    var ok = false;
    try { ok = document.execCommand('copy'); } catch (err) { ok = false; }
    document.body.removeChild(area);
    return ok;
  }

  // Last resort that never depends on clipboard permissions or key forwarding:
  // the text is put in a plain textarea the user can select / paste into.
  // WPS blocks clipboard reads in the pane, but a drag from another app still
  // delivers the text through dataTransfer.
  function wireDrop(el, kind) {
    if (!el) return;
    el.addEventListener('dragover', function (event) {
      event.preventDefault();
      el.classList.add('dropping');
    });
    el.addEventListener('dragleave', function () { el.classList.remove('dropping'); });
    el.addEventListener('drop', function (event) {
      event.preventDefault();
      el.classList.remove('dropping');
      var text = event.dataTransfer ? event.dataTransfer.getData('text') : '';
      if (!text) return;
      el.value = text;
      el.dispatchEvent(new Event('input', { bubbles: true }));
      $('entryCheck').textContent = (kind === 'source' ? '已拖入原文 ' : '已拖入译文 ') + text.length + ' 个字符';
    });
  }

  // Diagnostics go to the local channel server so a real WPS session can be
  // inspected without a devtools window.
  // Every free-text field gets the same pointer affordances as the draft:
  // the host swallows the clipboard shortcuts, so paste must be clickable.
  function decorateFields(ids) {
    ids.forEach(function (id) {
      var input = $(id);
      if (!input || input.dataset.tideActions) return;
      input.dataset.tideActions = '1';
      if (input.style && input.style.width) input.style.width = 'auto';

      var row = document.createElement('div');
      row.className = 'field-row' + (input.tagName === 'TEXTAREA' ? ' tall' : '');
      input.parentNode.insertBefore(row, input);
      row.appendChild(input);

      var actions = document.createElement('div');
      actions.className = 'field-buttons';
      actions.innerHTML =
        '<button type="button" class="act mini" data-paste-for="' + id + '" title="粘贴剪贴板内容">粘贴</button>' +
        '<button type="button" class="act ghost mini" data-clear-for="' + id + '" title="清空">清空</button>';
      row.appendChild(actions);
    });
  }

  function showToast(text) {
    var toast = $('tideToast');
    if (!toast) {
      toast = document.createElement('div');
      toast.id = 'tideToast';
      toast.className = 'tide-toast';
      document.body.appendChild(toast);
    }
    toast.textContent = text;
    toast.classList.add('on');
    window.clearTimeout(showToast.timer);
    showToast.timer = window.setTimeout(function () { toast.classList.remove('on'); }, 1800);
  }

  var PANE_LOG_URL = 'http://127.0.0.1:8902/__log';
  function paneLog(event, data) {
    try {
      if (!window.fetch) return;
      fetch(PANE_LOG_URL, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ ts: new Date().toISOString(), event: event, data: data || {} })
      }).catch(function () { /* ignore */ });
    } catch (err) { /* ignore */ }
  }

  // execCommand('paste') is the last bridge that can work when the async
  // clipboard API is blocked: CEF may still route it through the host.
  function execPaste() {
    var holder = document.createElement('div');
    holder.contentEditable = 'true';
    holder.style.cssText = 'position:fixed;left:-9999px;top:0;width:1px;height:1px;opacity:0';
    document.body.appendChild(holder);
    holder.focus();
    var ok = false;
    try { ok = document.execCommand('paste'); } catch (err) { ok = false; }
    var text = holder.textContent || '';
    document.body.removeChild(holder);
    return ok && text ? text : '';
  }

  // One click, three strategies, and a message that names the failing layer so
  // the next report says exactly which one WPS blocks.
  function pasteWithDiagnostics(target) {
    var el = target || $('entryDraft');
    // Strategy 0: same-origin clipboard bridge (works inside CEF, where the
    // clipboard API is denied). Falls through to the browser APIs elsewhere.
    function bridgeRequest(url) {
      return fetch(url, { cache: 'no-store', mode: 'cors' }).then(function (res) {
        if (!res.ok) throw new Error('bridge ' + res.status);
        return res.json();
      }).then(function (data) {
        if (!data || !data.text) return '';
        // base64 of UTF-8 bytes: decoding here avoids CEF's locale-based guess
        var raw = atob(data.text);
        var bytes = new Uint8Array(raw.length);
        for (var i = 0; i < raw.length; i += 1) bytes[i] = raw.charCodeAt(i);
        return new TextDecoder('utf-8').decode(bytes);
      });
    }
    var bridge = function () {
      // Try the loopback bridge first: when the pane is served from the static
      // server (:8901) or from file://, a same-origin call has no route at all.
      return bridgeRequest('http://127.0.0.1:8902/__clipboard').catch(function () {
        return bridgeRequest('/__clipboard');
      });
    };
    paneLog('paste:start', {
      target: el ? el.id : null,
      hasClipboard: !!(navigator.clipboard),
      hasReadText: !!(navigator.clipboard && navigator.clipboard.readText),
      hasFocus: document.hasFocus(),
      active: document.activeElement ? document.activeElement.id || document.activeElement.tagName : null
    });
    if (!el) return;
    var insert = function (text) {
      try { el.value = text; } catch (err) { paneLog('paste:set-failed', { message: String(err && err.message).slice(0, 80) }); }
      try {
        el.dispatchEvent(new Event('input', { bubbles: true }));
      } catch (err) {
        paneLog('paste:input-failed', { message: String(err && err.message).slice(0, 80) });
        // Keep the pasted value even if a downstream input listener failed.
        try { el.value = text; } catch (err2) { /* ignore */ }
      }
      paneLog('paste:inserted', { length: text.length, via: window.__tidePasteVia || 'clipboard', target: el.id || el.tagName });
      var note = '已粘贴 ' + text.length + ' 个字符（来源：' + (window.__tidePasteVia || 'clipboard') + '）。';
      try { if (el.id === 'entryDraft') $('entryCheck').textContent = note; else showToast(note); } catch (err) { /* ignore */ }
    };
    var note = function (text) { pasteNote(el, text); };
    var timeout = new Promise(function (_resolve, reject) {
      window.setTimeout(function () { reject(new Error('bridge timeout')); }, 1500);
    });
    if (el.id === 'entryDraft') $('entryCheck').textContent = '正在读取剪贴板…';
    else showToast('正在读取剪贴板…');
    Promise.race([bridge(), timeout]).then(function (text) {
      paneLog('paste:bridge', { length: text ? text.length : 0 });
      if (text) { window.__tidePasteVia = '本机通道'; insert(text); return; }
      throw new Error('empty');
    }).catch(function (err) {
      paneLog('paste:bridge-failed', { message: String(err && err.message).slice(0, 80) });
      pasteViaBrowser(el, insert);
    });
  }

  // Report a paste result where the user clicked: the 翻译 tab keeps its own
  // status line, every other field gets a toast plus an adjacent hint if the
  // markup provides one.
  function pasteNote(el, text) {
    try {
      if (el && el.id === 'entryDraft') { $('entryCheck').textContent = text; return; }
      showToast(text);
      var hint = document.querySelector && el
        ? document.querySelector('[data-paste-hint-for="' + el.id + '"]')
        : null;
      if (hint) hint.textContent = text;
    } catch (err) { /* ignore */ }
  }

  function pasteViaBrowser(el, insert) {
    if (navigator.clipboard && navigator.clipboard.readText) {
      navigator.clipboard.readText().then(function (text) {
        paneLog('paste:readText', { ok: true, length: text ? text.length : 0 });
        if (text) { window.__tidePasteVia = 'clipboard API'; insert(text); return; }
        var fallback = execPaste();
        if (fallback) { window.__tidePasteVia = 'execCommand'; insert(fallback); return; }
        pasteNote(el, '剪贴板为空，或 WPS 未授权读取。');
      }).catch(function (err) {
        paneLog('paste:readText', { ok: false, name: err && err.name, message: String(err && err.message).slice(0, 120) });
        var fallback = execPaste();
        paneLog('paste:execCommand', { length: fallback ? fallback.length : 0 });
        if (fallback) { window.__tidePasteVia = 'execCommand'; insert(fallback); return; }
        pasteNote(el, '粘贴失败：本机剪贴板通道不可用，WPS 也拒绝读取。把文字直接打进输入框，或先用「读取选区」。');
      });
      return;
    }
    var text = execPaste();
    if (text) { window.__tidePasteVia = 'execCommand'; insert(text); return; }
    pasteNote(el, '粘贴失败：本机剪贴板通道不可用，浏览器也没有剪贴板接口，请手动输入。');
  }

  function pasteIntoActive() {
    var el = document.activeElement;
    var target = (el && (el.tagName === 'TEXTAREA' || el.tagName === 'INPUT')) ? el : $('entryDraft');
    if (!target) return;
    if (!navigator.clipboard || !navigator.clipboard.readText) {
      $('entryCheck').textContent = '读不到剪贴板：请用右键→粘贴，或「读取选区→译文」。';
      return;
    }
    navigator.clipboard.readText().then(function (text) {
      if (!text) return;
      target.value = text;
      target.dispatchEvent(new Event('input', { bubbles: true }));
      $('entryCheck').textContent = '已粘贴 ' + text.length + ' 个字符。';
    }).catch(function () {
      $('entryCheck').textContent = '剪贴板读取被拒绝：请用右键→粘贴，或「读取选区→译文」。';
    });
  }



  function describeEntry(entry, draft) {
    var head = trFormat('entry.line', '第 {row} 行 · {cell}', { row: entry.row, cell: entryAddress(entry.row) });
    if (!String(draft || '').trim()) return head + ' · ' + tr('entry.untranslated', '尚未翻译');
    var check = window.TideEngine.checkTokens(entry.source, draft);
    if (check.ok) return head + ' · ' + tr('entry.tokensOk', '占位符一致');
    return head + ' · ' + tr('entry.tokensBad', '占位符不一致：缺 ') +
      (check.missing.join(' ') || tr('entry.none', '无')) +
      ' / ' + tr('entry.extra', '多 ') + (check.extra.join(' ') || tr('entry.none', '无'));
  }

  function currentSourceText() {
    return $('entrySource').value;
  }

  function markSourceDirty() {
    state.sourceDirty = true;
    $('entrySource').classList.add('dirty');
    var entry = currentEntry();
    if (entry) renderMemory(entry, currentSourceText());
    $('entryCheck').textContent = describeEntry(entry, $('entryDraft').value) + ' · 原文已改（未写回）';
  }

  function resetSource() {
    var entry = currentEntry();
    if (!entry) return;
    $('entrySource').value = entry.source;
    $('entrySource').classList.remove('dirty');
    state.sourceDirty = false;
    renderMemory(entry, entry.source);
    $('entryCheck').textContent = describeEntry(entry, $('entryDraft').value);
  }

  function saveSource() {
    var entry = currentEntry();
    var sheet = currentSheet();
    if (!entry || !sheet) return;
    var text = currentSourceText();
    if (text === entry.source) {
      $('entryCheck').textContent = '原文没有变化，无需写回。';
      return;
    }
    if (!window.confirm('写回源文单元格 ' + state.settings.sourceCol + entry.row + '？这会修改游戏源文。')) {
      $('entryCheck').textContent = '已取消写回。';
      return;
    }
    var cell = sheet.Range(state.settings.sourceCol + entry.row);
    var before = cell.Value2;
    cell.Value2 = text;
    trackSessionEdit('原文', sheet.Name, entry.row, state.settings.sourceCol, text, before, text);
    recordSourceRevision(sheet.Name, entry.row, state.settings.sourceCol, before, text);
    if (state.unlocked) {
      state.archive.history.push({
        ts: new Date().toISOString(),
        sheet: currentSheet() ? currentSheet().Name : '',
        cell: state.settings.sourceCol + entry.row,
        before: before == null ? '' : String(before),
        after: text
      });
      saveArchive();
    }
    entry.source = text;
    state.sourceDirty = false;
    $('entrySource').classList.remove('dirty');
    refreshMemory();
    $('entryCheck').textContent = '已写回原文 ' + state.settings.sourceCol + entry.row;
  }

  // Navigation moves the grid too, so the sheet and the pane never disagree
  // about which row is being worked on.
  function normalizeNavSource(text) {
    return String(text || '').replace(/\s+/g, ' ').trim();
  }

  function findEntryBySource(text) {
    var wanted = normalizeNavSource(text);
    if (!wanted) return -1;
    var best = -1, bestDist = 1e9;
    for (var i = 0; i < state.entries.length; i += 1) {
      if (normalizeNavSource(state.entries[i].source) !== wanted) continue;
      var dist = Math.abs(i - state.cursor);
      if (dist < bestDist) { best = i; bestDist = dist; }
    }
    return best;
  }

  function findTranslatedNeighbor(anchor, delta) {
    for (var i = anchor + delta; i >= 0 && i < state.entries.length; i += delta) {
      if (String(state.entries[i].target || '').trim()) return i;
    }
    return -1;
  }

  function navigationColumn() {
    var col = selectedColumnLetter();
    if (col && (col === state.settings.sourceCol || col === state.settings.targetCol)) return col;
    if (state.navColumn === 'source' || state.navColumn === 'target') {
      return state.navColumn === 'source' ? state.settings.sourceCol : state.settings.targetCol;
    }
    return state.settings.sourceCol;
  }

  // When the user pastes a new source into the read box, the arrows first
  // anchor on that source, then jump to the previous/next already-translated
  // row instead of blindly walking from the old cursor.
  function navigateEntry(delta) {
    try {
    if (!state.entries.length) { move(delta); return; }
    var entry = currentEntry();
    var typed = normalizeNavSource($('entrySource').value);
    var changed = !!(typed && (state.sourceDirty || !entry || typed !== normalizeNavSource(entry.source)));
    if (!changed) { move(delta); return; }
    var anchor = findEntryBySource(typed);
    if (anchor < 0) {
      $('entryCheck').textContent = '当前表中找不到与粘贴原文完全一致的条目，未移动。';
      return;
    }
    var neighbor = findTranslatedNeighbor(anchor, delta);
    if (neighbor < 0) {
      state.cursor = anchor;
      renderEntry();
      var at = state.entries[anchor];
      if (at) revealCell(entrySheet(at), navigationColumn() + at.row);
      $('entryCheck').textContent = '已定位粘贴原文到第 ' + at.row + ' 行；' +
        (delta < 0 ? '上方' : '下方') + '没有已有译文的条目。';
      return;
    }
    state.cursor = neighbor;
    renderEntry();
    var found = state.entries[neighbor];
    if (found) revealCell(entrySheet(found), navigationColumn() + found.row);
    $('entryCheck').textContent = '已按粘贴原文定位，跳到' + (delta < 0 ? '上' : '下') +
      '一条已有译文：第 ' + found.row + ' 行。';
    } catch (err) {
      paneLog('nav:error', { message: String(err && err.message).slice(0, 100) });
      try { move(delta); } catch (e2) {
        $('entryCheck').textContent = '上一条/下一条切换失败：' + (err && err.message ? err.message : '未知错误');
      }
    }
  }

  function move(delta) {
    if (!state.entries.length) {
      $('entryCheck').textContent = '当前工作表没有可导航的条目（0 条）。' +
        '请确认停在有原文/译文列的表上，并点「刷新条目」。';
      return;
    }
    var next = Math.min(Math.max(state.cursor + delta, 0), state.entries.length - 1);
    if (next === state.cursor && delta !== 0) {
      $('entryCheck').textContent = delta < 0 ? '已经是第一条' : '已经是最后一条';
      return;
    }
    state.cursor = next;
    renderEntry();
    var entry = currentEntry();
    if (entry) revealCell(entrySheet(entry), navigationColumn() + entry.row);
  }

  var AI_PRESETS = {
    codex: { model: '', baseUrl: '' },
    openai: { model: 'gpt-4.1-mini', baseUrl: 'https://api.openai.com/v1' },
    deepseek: { model: 'deepseek-chat', baseUrl: 'https://api.deepseek.com' },
    anthropic: { model: 'claude-sonnet-4-5', baseUrl: 'https://api.anthropic.com/v1' },
    gemini: { model: 'gemini-2.5-flash', baseUrl: 'https://generativelanguage.googleapis.com/v1beta' },
    workbuddy: { model: '', baseUrl: '' },
    openrouter: { model: 'openrouter/auto', baseUrl: 'https://openrouter.ai/api/v1' },
    groq: { model: 'llama-3.3-70b-versatile', baseUrl: 'https://api.groq.com/openai/v1' },
    mistral: { model: 'mistral-large-latest', baseUrl: 'https://api.mistral.ai/v1' },
    xai: { model: 'grok-4', baseUrl: 'https://api.x.ai/v1' },
    qwen: { model: 'qwen-plus', baseUrl: 'https://dashscope.aliyuncs.com/compatible-mode/v1' },
    moonshot: { model: 'moonshot-v1-8k', baseUrl: 'https://api.moonshot.cn/v1' },
    local: { model: 'qwen2.5:7b', baseUrl: 'http://127.0.0.1:11434/v1' },
    custom: { model: '', baseUrl: '' }
  };

  var AI_QUICK_LABELS = {
    codex: 'Codex CLI（本机）', openai: 'OpenAI', deepseek: 'DeepSeek',
    anthropic: 'Claude / Anthropic', gemini: 'Google Gemini',
    workbuddy: 'WorkBuddy', openrouter: 'OpenRouter', groq: 'Groq',
    mistral: 'Mistral', xai: 'xAI Grok', qwen: 'Qwen', moonshot: 'Moonshot',
    local: '本地 OpenAI 兼容', custom: '自定义 OpenAI 兼容'
  };

  function renderAIQuickProviders() {
    var sel = $('aiQuickProvider');
    if (!sel) return;
    sel.textContent = '';
    Object.keys(AI_PRESETS).forEach(function (key) {
      var option = document.createElement('option');
      option.value = key;
      option.textContent = AI_QUICK_LABELS[key] || key;
      sel.appendChild(option);
    });
  }

  function syncAIQuickProvider(provider) {
    var sel = $('aiQuickProvider');
    if (sel && provider) sel.value = provider;
  }

  var lastMCPContext = '';
  function loadMCPConfig() {
    fetch('http://127.0.0.1:8913/mcp-config', { cache: 'no-store' }).then(function (response) {
      if (!response.ok) throw new Error('HTTP ' + response.status);
      return response.json();
    }).then(function (config) {
      if ($('mcpConfig')) $('mcpConfig').value = JSON.stringify(config, null, 2);
      if ($('mcpStatus')) $('mcpStatus').textContent = '本机 MCP 服务已就绪';
    }).catch(function () {
      if ($('mcpStatus')) $('mcpStatus').textContent = '本机 MCP 网关未启动';
    });
  }

  function mcpContextPayload() {
    var source = String(currentSourceText() || '').trim().slice(0, 4000);
    var entry = currentEntry();
    var terms = (state.matchTerms || []).filter(function (term) {
      return source && String(term.zh || '') && source.indexOf(term.zh) > -1;
    }).slice(0, 30).map(function (term) { return { source: term.zh, target: term.en }; });
    return {
      source: source,
      target: entry ? String(entry.target || '') : '',
      row: entry ? entry.row : 0,
      sheet: entry ? (entry.sheet || '') : (activeSheetName() || ''),
      targetLang: state.settings.targetLang || 'en',
      terms: terms
    };
  }

  function mcpTick() {
    if (!document.body.classList.contains('ai-enabled') || document.hidden) return;
    var payload = mcpContextPayload();
    var serialized = JSON.stringify(payload);
    if (serialized !== lastMCPContext && payload.source) {
      lastMCPContext = serialized;
      fetch('http://127.0.0.1:8913/plugin/context', {
        method: 'POST', headers: { 'Content-Type': 'application/json' }, body: serialized
      }).catch(function () { lastMCPContext = ''; });
    }
    fetch('http://127.0.0.1:8913/plugin/draft', { cache: 'no-store' }).then(function (response) {
      return response.ok ? response.json() : {};
    }).then(function (data) {
      if (!data || !data.translation) return;
      var draft = $('entryDraft');
      if (!draft) return;
      draft.value = data.translation;
      draft.dispatchEvent(new Event('input', { bubbles: true }));
      $('entryCheck').textContent = 'MCP 已填入译文草稿，请核对后点击「写入」。';
      if ($('mcpStatus')) $('mcpStatus').textContent = '已收到外部 AI 草稿';
    }).catch(function () { /* gateway not running */ });
  }

  function detectLocalAI() {
    var status = $('aiDetectStatus');
    if (status) status.textContent = '检测本机 AI…';
    fetch('http://127.0.0.1:8913/detect', { cache: 'no-store' }).then(function (response) {
      if (!response.ok) throw new Error('HTTP ' + response.status);
      return response.json();
    }).then(function (data) {
      var found = [];
      if (data.codex && data.codex.available) found.push('Codex CLI');
      (data.providers || []).forEach(function (provider) {
        var models = (provider.models || []).slice(0, 3).join(', ');
        found.push(provider.label + (models ? '（' + models + '）' : ''));
      });
      var text = found.length ? '检测到：' + found.join('、') : '未检测到 Ollama / LM Studio / vLLM 等本地模型。';
      if (data.dsh && data.dsh.running) text += ' DeepSeek Harness 正在运行，但没有本地模型接口。';
      if (status) status.textContent = text;
      if (data.dsh && data.dsh.running && $('aiTranslateHint')) {
        $('aiTranslateHint').textContent = 'AI 会调用当前选择的服务；DeepSeek Harness 本身没有可直连的本地模型 API。';
      }
    }).catch(function (err) {
      if (status) status.textContent = '检测失败：' + (err && err.message ? err.message : err);
    });
  }

  function applyAIQuickProvider(provider) {
    var preset = AI_PRESETS[provider] || { model: '', baseUrl: '' };
    if ($('aiProvider')) $('aiProvider').value = provider;
    if ($('aiModel')) $('aiModel').value = preset.model;
    if ($('aiBaseUrl')) $('aiBaseUrl').value = preset.baseUrl;
    if ($('aiApiKey')) $('aiApiKey').value = '';
    setAIStatus('切换到 ' + (AI_QUICK_LABELS[provider] || provider) + '…', false);
    fetch('http://127.0.0.1:8913/config', {
      method: 'POST', headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ provider: provider, model: preset.model, baseUrl: preset.baseUrl })
    }).then(function (response) {
      return response.json().then(function (data) {
        if (!response.ok) throw new Error(data.message || data.error || ('HTTP ' + response.status));
        return data;
      });
    }).then(function (cfg) {
      syncAIQuickProvider(cfg.provider);
      window.__tideAIConfig = cfg;
      if ($('aiApiKey')) $('aiApiKey').placeholder = cfg.hasKey ? '已保存；留空保持不变' : '未配置';
      syncAIQuickProvider(cfg.provider || 'codex');
      window.__tideAIConfig = cfg;
      setAIStatus((cfg.providerName || cfg.provider) + (cfg.hasKey ? ' · 密钥已保存' : ' · 未配置密钥'), false);
    }).catch(function (err) {
      setAIStatus('切换失败：' + (err && err.message ? err.message : err), true);
    });
  }

  function applyAIProviderPreset(force) {
    var provider = $('aiProvider') ? $('aiProvider').value : 'codex';
    var preset = AI_PRESETS[provider] || { model: '', baseUrl: '' };
    if (force || !$('aiModel').value) $('aiModel').value = preset.model;
    if (force || !$('aiBaseUrl').value) $('aiBaseUrl').value = preset.baseUrl;
    if ($('aiApiKey')) $('aiApiKey').placeholder = provider === 'codex' ? 'Codex 不需要 API Key' : '留空保持已保存的密钥';
  }

  function setAIStatus(text, bad) {
    var el = $('aiConfigStatus');
    if (!el) return;
    el.textContent = text || '';
    el.style.color = bad ? 'var(--red)' : 'var(--label-2)';
  }

  function loadAIConfig() {
    fetch('http://127.0.0.1:8913/config', { cache: 'no-store' }).then(function (response) {
      if (!response.ok) throw new Error('HTTP ' + response.status);
      return response.json();
    }).then(function (cfg) {
      if ($('aiProvider')) $('aiProvider').value = cfg.provider || 'codex';
      if ($('aiModel')) $('aiModel').value = cfg.model || '';
      if ($('aiBaseUrl')) $('aiBaseUrl').value = cfg.baseUrl || '';
      if ($('aiApiKey')) $('aiApiKey').value = '';
      if ($('aiApiKey')) $('aiApiKey').placeholder = cfg.hasKey ? '已保存；留空保持不变' : '未配置';
      setAIStatus((cfg.providerName || cfg.provider) + (cfg.hasKey ? ' · 密钥已保存' : ' · 未配置密钥'), false);
    }).catch(function () {
      setAIStatus('本机 AI 网关未启动：先运行 ./tools/ai-trial.sh start', true);
    });
  }

  function saveAIConfig() {
    if (!$('aiProvider')) return;
    var body = {
      provider: $('aiProvider').value,
      model: $('aiModel') ? $('aiModel').value.trim() : '',
      baseUrl: $('aiBaseUrl') ? $('aiBaseUrl').value.trim() : ''
    };
    if ($('aiApiKey') && $('aiApiKey').value.trim()) body.apiKey = $('aiApiKey').value.trim();
    setAIStatus('保存中…', false);
    fetch('http://127.0.0.1:8913/config', {
      method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(body)
    }).then(function (response) {
      return response.json().then(function (data) {
        if (!response.ok) throw new Error(data.message || data.error || ('HTTP ' + response.status));
        return data;
      });
    }).then(function (cfg) {
      if ($('aiApiKey')) { $('aiApiKey').value = ''; $('aiApiKey').placeholder = cfg.hasKey ? '已保存；留空保持不变' : '未配置'; }
      syncAIQuickProvider(cfg.provider || 'codex');
      window.__tideAIConfig = cfg;
      setAIStatus('已保存：' + (cfg.providerName || cfg.provider) + (cfg.hasKey ? ' · 密钥已保存' : ' · 未配置密钥'), false);
    }).catch(function (err) {
      setAIStatus('保存失败：' + (err && err.message ? err.message : err), true);
    });
  }

  function clearAIKey() {
    fetch('http://127.0.0.1:8913/config', {
      method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ clearKey: true })
    }).then(function (response) { return response.json(); }).then(function () {
      if ($('aiApiKey')) { $('aiApiKey').value = ''; $('aiApiKey').placeholder = '未配置'; }
      setAIStatus('已清除本机保存的 API Key', false);
    }).catch(function (err) {
      setAIStatus('清除失败：' + (err && err.message ? err.message : err), true);
    });
  }

  function readAIProxyConfig() {
    return {
      enabled: (function () { try { return window.localStorage.getItem('tide.aiProxyOn') === '1'; } catch (e) { return false; } })(),
      url: (function () { try { return String(window.localStorage.getItem('tide.aiProxyUrl') || '').replace(/\/$/, ''); } catch (e) { return ''; } })(),
      token: (function () { try { return String(window.localStorage.getItem('tide.aiProxyToken') || ''); } catch (e) { return ''; } })()
    };
  }

  function loadAIProxySettings() {
    var cfg = readAIProxyConfig();
    if ($('useAIProxy')) $('useAIProxy').checked = cfg.enabled;
    if ($('aiProxyUrl')) $('aiProxyUrl').value = cfg.url;
    if ($('aiProxyToken')) $('aiProxyToken').value = cfg.token;
    if ($('aiProxyStatus')) $('aiProxyStatus').textContent = cfg.enabled ? '代理模式已启用' : '直连本机 AI 网关';
  }

  function saveAIProxySettings() {
    var enabled = !!($('useAIProxy') && $('useAIProxy').checked);
    var url = $('aiProxyUrl') ? $('aiProxyUrl').value.trim().replace(/\/$/, '') : '';
    var token = $('aiProxyToken') ? $('aiProxyToken').value.trim() : '';
    try {
      window.localStorage.setItem('tide.aiProxyOn', enabled ? '1' : '0');
      window.localStorage.setItem('tide.aiProxyUrl', url);
      window.localStorage.setItem('tide.aiProxyToken', token);
    } catch (err) { /* storage may be disabled */ }
    if ($('aiProxyStatus')) $('aiProxyStatus').textContent = enabled
      ? '代理模式已启用；点「测试连接」检查。'
      : '已切换到直连本机 AI 网关。';
  }

  function testAIProxy() {
    var cfg = readAIProxyConfig();
    if (!cfg.url) { if ($('aiProxyStatus')) $('aiProxyStatus').textContent = '先填写代理地址'; return; }
    if ($('aiProxyStatus')) $('aiProxyStatus').textContent = '测试中…';
    fetch(cfg.url + '/health', { cache: 'no-store' }).then(function (response) {
      if (!response.ok) throw new Error('HTTP ' + response.status);
      return response.json();
    }).then(function (data) {
      if ($('aiProxyStatus')) $('aiProxyStatus').textContent = '连接正常：' + (data.service || 'Tide AI Proxy');
    }).catch(function (err) {
      if ($('aiProxyStatus')) $('aiProxyStatus').textContent = '连接失败：' + (err && err.message ? err.message : err);
    });
  }

  function aiTranslateDraft() {
    if (!document.body.classList.contains('ai-enabled')) {
      $('entryCheck').textContent = '当前版本未启用 AI 翻译。';
      return;
    }
    var proxy = readAIProxyConfig();
    var cfg = window.__tideAIConfig || {};
    var provider = cfg.provider || (($('aiProvider') && $('aiProvider').value) || 'codex');
    if (proxy.enabled && (!proxy.url || !proxy.token)) {
      $('entryCheck').textContent = '代理模式缺少代理地址或设备令牌。';
      return;
    }
    if (!proxy.enabled && provider !== 'codex' && provider !== 'local' && !cfg.hasKey) {
      var providerLabel = (AI_QUICK_LABELS[provider] || provider);
      var need = providerLabel + ' 未配置 API Key。请在「AI 设置」填写，或改用 MCP 让 Codex 写入草稿。';
      $('entryCheck').textContent = need;
      if ($('aiTranslateHint')) $('aiTranslateHint').textContent = need;
      return;
    }
    var source = String(currentSourceText() || '').trim();
    if (!source) { $('entryCheck').textContent = '原文为空，无法生成译文草稿。'; return; }
    var draft = $('entryDraft');
    var button = $('btnAITranslate');
    var hint = $('aiTranslateHint');
    var oldText = button ? button.textContent : '';
    if (button) { button.disabled = true; button.textContent = '生成中…'; }
    if (hint) hint.textContent = proxy.enabled
      ? '正在请求 AI 代理平台…'
      : '正在请求本机 AI，首次调用可能需要约一分钟…';
    var target = (window.TideLangs && window.TideLangs.get(state.settings.targetLang || 'en').code) || 'en';
    var controller = window.AbortController ? new AbortController() : null;
    var timer = controller ? window.setTimeout(function () { controller.abort(); }, 180000) : null;
    var endpoint = proxy.enabled ? (proxy.url + '/v1/translate') : 'http://127.0.0.1:8913/translate';
    var headers = { 'Content-Type': 'application/json' };
    if (proxy.enabled) headers.Authorization = 'Bearer ' + proxy.token;
    fetch(endpoint, {
      method: 'POST',
      headers: headers,
      body: JSON.stringify({ text: source, targetLang: target }),
      signal: controller ? controller.signal : undefined
    }).then(function (response) {
      return response.json().then(function (data) {
        if (!response.ok) throw new Error(data.message || data.error || ('HTTP ' + response.status));
        return data;
      });
    }).then(function (data) {
      draft.value = String(data.translation || '');
      draft.dispatchEvent(new Event('input', { bubbles: true }));
      draft.focus();
      $('entryCheck').textContent = 'AI 草稿已生成，请核对后点击「写入」。';
      if (hint) hint.textContent = 'AI 草稿已生成；只填入草稿框，未写入工作表。';
    }).catch(function (err) {
      var detail = err && err.message ? err.message : String(err);
      var message = err && err.name === 'AbortError'
        ? 'AI 请求超时。'
        : ('AI 请求失败：' + detail +
           (/API Key|配置|not configured/i.test(detail) ? '' : (proxy.enabled ? '。请检查代理地址、令牌和服务器。' : '。请确认本机 AI 网关已启动。')));
      $('entryCheck').textContent = message;
      if (hint) hint.textContent = 'AI 未生成草稿：' + message;
    }).finally(function () {
      if (timer) window.clearTimeout(timer);
      if (button) { button.disabled = false; button.textContent = oldText; }
    });
  }

  function writeDraft(advance) {
    if (syncActiveSheet()) {
      $('entryCheck').textContent = '工作表已切换，条目已更新；请确认后再写入。';
      return;
    }
    var entry = currentEntry();
    if (!entry) {
      $('entryCheck').textContent = state.entries.length
        ? '没有可写入的条目，请先刷新条目或点击一条原文。'
        : '当前工作表没有条目（0 条），无法写入。请确认工作表与列设置后点「刷新条目」。';
      return;
    }
    var sheet = currentSheet();
    if (!sheet) { $('entryCheck').textContent = '未连接 WPS，无法写入。'; return; }
    var value = $('entryDraft').value;
    if (!value.trim()) { $('entryCheck').textContent = '草稿为空，未写入。'; return; }
    try {
      var before = entry.target;
      archivePrevious(entrySheet(entry), entry.row, before, entry.oldCol);
      if (!writeCell(entry, value)) return;
      state.navColumn = 'target';
      var address = entryAddress(entry);
      entry.target = value;
      refreshMemory();
      recordWrite(entry, before, value);
      rememberPair(entry.sheet, entry.row, entry.source, value);
      recordRevision(entry.sheet, entry.row, entry.source, before, value, entry.targetCol);
      if (advance) move(1);
      $('entryCheck').textContent = '已写入 ' + address + ' · ' + $('entryCheck').textContent;
    } catch (err) {
      $('entryCheck').textContent = '写入失败：' + (err && err.message ? err.message : err);
    }
  }

  function writeAndNext() {
    writeDraft(true);
  }

  function undoSelf() {
    var last = state.lastWrite;
    if (!last) { $('entryCheck').textContent = '没有可撤销的写入。'; return; }
    var book = activeBookName();
    if (last.book && String(last.book) !== String(book)) {
      $('entryCheck').textContent = '撤销被拒绝：当前工作簿已不是写入时的工作簿（' + last.book + '）。';
      return;
    }
    var sheet = boundSheet(last.book, last.sheet);
    if (!sheet) {
      $('entryCheck').textContent = '撤销被拒绝：工作表「' + last.sheet + '」不存在或已改名。';
      return;
    }
    var current = cellTextAt(sheet, last.address);
    if (current === null) { $('entryCheck').textContent = '撤销失败：单元格无法读取。'; return; }
    if (current !== String(last.after == null ? '' : last.after)) {
      // The cell changed after the write: report instead of overwriting.
      $('entryCheck').textContent = '撤销被拒绝：' + last.address + ' 当前是「' + current +
        '」，不是这次写入的值，未覆盖。';
      return;
    }
    if (!writeVerified(sheet, last.address, last.before)) {
      $('entryCheck').textContent = '撤销失败：' + last.address + ' 写入后回读不一致。';
      return;
    }
    var entry = null;
    for (var i = 0; i < state.entries.length; i += 1) {
      var e = state.entries[i];
      if (e.row !== last.row) continue;
      if (last.sheet && e.sheet && String(e.sheet) !== String(last.sheet)) continue;
      if (last.uid && e.uid && String(e.uid) !== String(last.uid)) continue;
      entry = e;
      break;
    }
    if (entry) {
      entry.target = last.before == null ? '' : String(last.before);
      trackSessionEdit('译文', last.sheet, last.row, entry.targetCol || state.settings.targetCol,
        entry.source, last.after, last.before);
    }
    $('entryCheck').textContent = '已撤销 ' + last.address + '（' + last.sheet + '）';
    state.lastWrite = null;
    renderEntry();
  }

  // Look for the text in one sheet: source column first, then target column.
  function findInSheet(sheet, text, prefer) {
    if (!sheet || !text) return null;
    var used;
    try { used = sheet.UsedRange; } catch (err) { return null; }
    if (!used) return null;
    var grid;
    try { grid = toGrid(used.Value2); } catch (err) { return null; }
    if (!grid.length) return null;
    var startRow = Number(used.Row) || 1;
    var startCol = Number(used.Column) || 1;
    var srcIdx = colToNumber(state.settings.sourceCol) - startCol;
    var tgtIdx = colToNumber(state.settings.targetCol) - startCol;
    var wanted = String(text).trim();
    var order = prefer === 'target'
      ? [['target', tgtIdx], ['source', srcIdx]]
      : [['source', srcIdx], ['target', tgtIdx]];
    for (var c = 0; c < order.length; c += 1) {
      var kind = order[c][0];
      var col = order[c][1];
      if (col < 0) continue;
      for (var i = 0; i < grid.length; i += 1) {
        if (cellText(grid, i, col).trim() === wanted) {
          return { row: startRow + i, foundIn: kind };
        }
      }
    }
    return null;
  }

  // Search the visible sheet, then every other worksheet in the workbook.
  function findAcrossWorkbook(text) {
    var current = currentSheet();
    var local = findInSheet(current, text, prefer);
    if (local) return { sheet: current, row: local.row, foundIn: local.foundIn };
    var app = sheetApp();
    var book = app && app.ActiveWorkbook;
    if (!book || !book.Worksheets) return null;
    var sheets = book.Worksheets;
    var count = 0;
    try { count = sheets.Count; } catch (err) { return null; }
    for (var i = 1; i <= count; i += 1) {
      var sheet;
      try { sheet = sheets.Item(i); } catch (err) { continue; }
      if (!sheet || (current && sheet.Name === current.Name)) continue;
      var hit = findInSheet(sheet, text);
      if (hit) return { sheet: sheet, row: hit.row, foundIn: hit.foundIn };
    }
    return null;
  }

  // Non-blocking workbook scan: one sheet per tick, with progress feedback.
  // A synchronous sweep of 93 sheets freezes the pane and reads as "no response".
  function searchWorkbookAsync(text, prefer, onHit, onDone) {
    var app = sheetApp();
    var book = app && app.ActiveWorkbook;
    if (!book || !book.Worksheets) { onDone(); return; }
    var current = currentSheet();
    var local = findInSheet(current, text, prefer);
    if (local) { onHit({ sheet: current, row: local.row, foundIn: local.foundIn }); return; }
    var sheets = book.Worksheets;
    var count = 0;
    try { count = sheets.Count; } catch (err) { onDone(); return; }
    var index = 1;
    function step() {
      if (index > count) { onDone(); return; }
      var sheet = null;
      try { sheet = sheets.Item(index); } catch (err) { sheet = null; }
      if (sheet && current && sheet.Name === current.Name) { index += 1; step(); return; }
      index += 1;
      if (sheet) {
        var hit = findInSheet(sheet, text, prefer);
        if (hit) { onHit({ sheet: sheet, row: hit.row, foundIn: hit.foundIn }); return; }
      }
      if (index % 5 === 0) $('entryCheck').textContent = '搜索中 ' + index + '/' + count;
      window.setTimeout(step, 0);
    }
    step();
  }

  // Find the worksheet row whose source cell matches the text exactly.
  function findRowBySource(sheet, text) {
    if (!sheet || !text) return 0;
    var used = sheet.UsedRange;
    if (!used) return 0;
    var grid = toGrid(used.Value2);
    var startRow = Number(used.Row) || 1;
    var startCol = Number(used.Column) || 1;
    var srcIdx = colToNumber(state.settings.sourceCol) - startCol;
    var wanted = String(text).trim();
    for (var i = 0; i < grid.length; i += 1) {
      if (cellText(grid, i, srcIdx).trim() === wanted) return startRow + i;
    }
    return 0;
  }

  // The row to operate on: the entry's row when it still holds this text, the
  // searched row when the text moved, 0 when it is nowhere in the sheet.
  function resolveRow(entry, text) {
    var sheet = entrySheet(entry);
    var row = findRowBySource(sheet, text);
    if (!row) return 0;
    if (entry && row !== entry.row) {
      entry.row = row;
      state.cursor = state.entries.indexOf(entry);
    }
    return row;
  }

  function setLocateStatus(text, bad) {
    var el = $('locateStatus');
    if (!el) return;
    el.textContent = text || '';
    el.className = 'hint locate-status' + (bad ? ' bad' : '');
    $('entryCheck').textContent = text || '';
  }

  function locateTarget() {
    var entry = currentEntry();
    var sheet = entry ? entrySheet(entry) : null;
    if (entry && sheet) {
      var address = entryAddress(entry);
      setLocateStatus('定位中：译文 ' + address + '…', false);
      var ok = revealCell(sheet, address);
      setLocateStatus(ok ? '已定位译文 ' + address + '（' + sheet.Name + '）' : '定位失败：' + address, !ok);
      if (ok) state.navColumn = 'target';
      return;
    }
    var text = (currentSourceText() || '').trim();
    if (!text) { setLocateStatus('原文为空，没有可定位的译文。', true); return; }
    setLocateStatus('按原文定位译文：' + text.slice(0, 20), false);
    searchWorkbookAsync(text, 'source', function (hit) {
      var targetAddress = state.settings.targetCol + hit.row;
      var found = revealCell(hit.sheet, targetAddress);
      if (found) state.navColumn = 'target';
      setLocateStatus(found ? '已定位译文 ' + targetAddress + '（' + hit.sheet.Name + '）' : '定位失败：' + targetAddress, !found);
    }, function () {
      setLocateStatus('整本工作簿都没有这段原文：' + text.slice(0, 20), true);
    });
  }

  function locateSource() {
    var entry = currentEntry();
    var sheet = entry ? entrySheet(entry) : null;
    if (entry && sheet) {
      var address = (entry.sourceCol || state.settings.sourceCol) + entry.row;
      setLocateStatus('定位中：原文 ' + address + '…', false);
      var ok = revealCell(sheet, address);
      setLocateStatus(ok ? '已定位原文 ' + address + '（' + sheet.Name + '）' : '定位失败：' + address, !ok);
      if (ok) state.navColumn = 'source';
      return;
    }
    var text = currentSourceText().trim();
    if (!text) { setLocateStatus('先输入要定位的原文。', true); return; }
    setLocateStatus('搜索中：' + text.slice(0, 20), false);
    searchWorkbookAsync(text, 'source', function (hit) {
      var column = hit.foundIn === 'target' ? state.settings.targetCol : state.settings.sourceCol;
      var sourceAddress = column + hit.row;
      var found = revealCell(hit.sheet, sourceAddress);
      if (found) state.navColumn = hit.foundIn === 'target' ? 'target' : 'source';
      if (entry && entry.sheet === hit.sheet.Name) entry.row = hit.row;
      setLocateStatus(found ? '已定位 ' + sourceAddress + '（' + hit.sheet.Name + '）' : '定位失败：' + sourceAddress, !found);
    }, function () {
      setLocateStatus('整本工作簿都没有这段文字：' + text.slice(0, 20), true);
    });
  }

  function deliveryCheck() {
    loadEntries();
    var issues = [];
    state.entries.forEach(function (entry) {
      var target = String(entry.target || '');
      if (!target.trim()) {
        issues.push({ row: entry.row, problem: '空译文', source: entry.source });
        return;
      }
      var check = window.TideEngine.checkTokens(entry.source, target);
      if (!check.ok) {
        issues.push({ row: entry.row, problem: '占位符不匹配', source: entry.source });
        return;
      }
      if (target === entry.source && window.TideEngine.hasCJK(target)) {
        issues.push({ row: entry.row, problem: '疑似未翻译', source: entry.source });
      }
    });
    $('deliveryCount').textContent = issues.length + ' 个问题 / ' + state.entries.length + ' 条';
    var table = $('deliveryTable');
    var body = table.tBodies[0];
    body.textContent = '';
    table.hidden = issues.length === 0;
    issues.slice(0, 100).forEach(function (issue) {
      var tr = document.createElement('tr');
      tr.appendChild(textNode('td', String(issue.row), 'num'));
      tr.appendChild(textNode('td', issue.problem));
      tr.appendChild(textNode('td', issue.source.slice(0, 40), 'hint'));
      body.appendChild(tr);
    });
    renderEntry();
  }

  // ---- workbook import (SheetJS) ----

  function termTargetHeaders() {
    var code = state.settings.targetLang || 'en';
    var names = window.TideLangs ? window.TideLangs.headersFor(code) : ['EN'];
    return names.map(function (name) { return String(name).toLowerCase(); });
  }

  function isTermTargetHeader(text, headers) {
    var value = String(text == null ? '' : text).trim().toLowerCase();
    if (!value) return false;
    for (var i = 0; i < headers.length; i += 1) if (value === headers[i]) return true;
    return false;
  }

  function isTermNoteHeader(cell) {
    return /^(?:(?:术语|術語|中文|英文|译文|原文|翻译)?(?:备注|備註|注释|註釋|说明|說明)(?:列)?|(?:(?:term|translator|translation|source|target)\s+)?(?:notes?|remarks?|comments?)|примечание|комментарий|observaç(?:ão|ões)|ghi chú)$/i.test(String(cell || '').trim());
  }

  function termSourceHeader(cell) {
    return isSourceHeader(cell) || /^(中文词条|中文术语|术语|源语|原词|term)$/i.test(String(cell || '').trim());
  }

  // Each repeated source block owns its own note. Never borrow from a neighbouring block.
  function termNoteColumn(header, source, target) {
    var start = source, end = header.length;
    for (var c = source + 1; c < header.length; c += 1) {
      if (c !== target && termSourceHeader(header[c])) { end = c; break; }
    }
    if (end === header.length && !header.slice(0, source).some(termSourceHeader)) start = 0;
    var best = -1;
    for (var i = Math.max(start, 0); i < end; i += 1) {
      if (i === source || i === target || !isTermNoteHeader(header[i])) continue;
      if (best < 0 || Math.abs(i - target) < Math.abs(best - target)) best = i;
    }
    return best;
  }

  // Termbase headers can have several English columns. Prefer the newest
  // revision, then the modified revision, then the original.
  function pickTermColumnMap(header, sheetName) {
    var map = {};
    var latest = [];
    var modified = [];
    var original = [];
    (header || []).forEach(function (cell, index) {
      var text = String(cell == null ? '' : cell).trim();
      if (!text) return;
      if (isTermNoteHeader(text)) {
        if (map.note === undefined) map.note = index;
        return;
      }
      if (map.zh === undefined && (termSourceHeader(text) || /中文词条|中文|源文|原文|source|^zh$/i.test(text))) map.zh = index;
      else if (/最新修改英文|最新英文|最新译文|latest|newest/i.test(text)) latest.push(index);
      else if (/原表已修改英文|已修改英文|修改英文|modified/i.test(text)) modified.push(index);
      else if (/原有英文|原英文|现有英文|英文|english|^(en|译文|目标语|target|translation)$/i.test(text)) original.push(index);
    });
    if (map.zh === undefined) map.zh = map.note === 0 ? 1 : 0;
    if (latest.length) map.approved = latest[0];
    if (modified.length) map.modified = modified[0];
    if (original.length) map.working = original[0];
    if (map.approved === undefined && map.modified === undefined && map.working === undefined) {
      map.working = header.findIndex(function (_, i) { return i !== map.zh && i !== map.note; });
    }
    return map;
  }

  function mapSheetColumns(header) {
    return pickTermColumnMap(header, '');
  }

  function parseWorkbook(buffer) {
    if (typeof XLSX === 'undefined') throw new Error('xlsx 解析库未加载');
    var workbook = XLSX.read(new Uint8Array(buffer), { type: 'array' });
    var terms = [];
    var seen = {};
    var langCode = state.settings.targetLang || 'en';
    var targetHeaders = termTargetHeaders();

    function addTerm(zh, target, sheetName, note) {
      zh = String(zh == null ? '' : zh).trim();
      target = String(target == null ? '' : target).trim();
      if (!zh || !target) return;
      var key = zh + '\u0000' + target.toLowerCase();
      // Keep the existing case-insensitive merge and let the engine retain every distinct note.
      if (!seen[key]) seen[key] = target;
      terms.push({ zh: zh, en: seen[key], status: 'approved', lang: langCode, sheet: sheetName, note: note });
    }

    workbook.SheetNames.forEach(function (name) {
      var rows = XLSX.utils.sheet_to_json(workbook.Sheets[name], { header: 1, blankrows: false, defval: '' });
      if (!rows.length) return;

      // Localization patches put several source/target blocks on one sheet.
      // Find the header row that owns the current target language, then pair
      // each target column with the source column immediately left of EN.
      var headerAt = -1;
      var groups = [];
      var limit = Math.min(rows.length, 8);
      for (var h = 0; h < limit; h += 1) {
        var line = rows[h] || [];
        var targets = [];
        for (var c = 0; c < line.length; c += 1) {
          if (isTermTargetHeader(line[c], targetHeaders)) targets.push(c);
        }
        if (!targets.length) continue;
        var found = [];
        targets.forEach(function (targetCol) {
          var sourceCol = -1, beforeEnglish = -1;
          for (var j = targetCol - 1; j >= 0; j -= 1) {
            var value = String(line[j] == null ? '' : line[j]).trim();
            if (termSourceHeader(value)) { sourceCol = j; break; }
            if (/^(en|english|英文)$/i.test(value) && beforeEnglish < 0) beforeEnglish = j - 1;
          }
          if (sourceCol < 0) sourceCol = beforeEnglish >= 0 ? beforeEnglish : targetCol - 1;
          while (sourceCol >= 0 && isTermNoteHeader(line[sourceCol])) sourceCol -= 1;
          if (sourceCol >= 0 && sourceCol !== targetCol) found.push({
            source: sourceCol, target: targetCol, note: termNoteColumn(line, sourceCol, targetCol)
          });
        });
        if (found.length) { headerAt = h; groups = found; break; }
      }

      if (groups.length) {
        for (var i = headerAt + 1; i < rows.length; i += 1) {
          var row = rows[i] || [];
          groups.forEach(function (group) {
            addTerm(row[group.source], row[group.target], name, row[group.note]);
          });
        }
        return;
      }

      // Ordinary two-column termbases keep the old column map.
      var map = pickTermColumnMap(rows[0], name);
      for (var r = 1; r < rows.length; r += 1) {
        var line2 = rows[r] || [];
        var zh = String(line2[map.zh] == null ? '' : line2[map.zh]).trim();
        var target = '';
        var targetIndexes = [map.approved, map.modified, map.working];
        for (var ti = 0; ti < targetIndexes.length; ti += 1) {
          if (targetIndexes[ti] === undefined) continue;
          var candidate = String(line2[targetIndexes[ti]] == null ? '' : line2[targetIndexes[ti]]).trim();
          if (candidate) { target = candidate; break; }
        }
        addTerm(zh, target, name, line2[map.note]);
      }
    });

    if (!terms.length) throw new Error('没有读到原文/译文对照行');
    return window.TideEngine.parseTermbase(terms);
  }

  // ---------- free input (no sheet writes) ----------

  // Apply a glossary/memory hit to the current translation draft. The old
  // handlers set entryDraft before showTab('translate'); showTab re-rendered
  // the entry and overwrote it, so the pane jumped but stayed empty.
  function adoptIntoDraft(value, label) {
    var text = String(value || '');
    if (!text.trim()) {
      showToast('这条术语没有译文');
      return;
    }
    showTab('translate');
    var entry = currentEntry();
    if (!entry) {
      $('entryCheck').textContent = '当前没有可用的原文条目，请先在表格中定位一条原文。';
      showToast('未定位到原文条目');
      return;
    }
    var draft = $('entryDraft');
    draft.value = text;
    draft.dispatchEvent(new Event('input', { bubbles: true }));
    draft.focus();
    $('entryCheck').textContent = '已采用术语：' + (label || text) + '。已填入当前译文草稿，请核对后点击「写入」。';
    showToast('已填入译文草稿');
  }

  var freeTimer = null;

  function adoptIntoFree(text) {
    $('freeDraft').value = text;
    $('freeDraft').focus();
  }

  function renderFree() {
    var text = $('freeSource').value;
    var termBody = $('freeTermTable').tBodies[0];
    var memoryBody = $('freeMemoryTable').tBodies[0];
    termBody.textContent = '';
    memoryBody.textContent = '';
    if (!text.trim()) {
      $('freeTermTable').hidden = true;
      $('freeMemoryTable').hidden = true;
      $('freeTermEmpty').hidden = false;
      $('freeMemoryEmpty').hidden = false;
      $('freeTermCount').textContent = '';
      $('freeMemoryCount').textContent = '';
      $('freeStatus').textContent = '';
      return;
    }

    var hits = window.TideEngine.findMatches(text, state.matchTerms);
    var seen = {};
    var unique = [];
    hits.forEach(function (hit) {
      var key = hit.term.zh + '\u0000' + hit.term.en;
      if (seen[key]) return;
      seen[key] = 1;
      unique.push(hit.term);
    });
    $('freeTermCount').textContent = unique.length ? unique.length + ' 条' : '';
    $('freeTermTable').hidden = unique.length === 0;
    $('freeTermEmpty').hidden = unique.length > 0;
    unique.forEach(function (term) {
      var tr = document.createElement('tr');
      tr.appendChild(textNode('td', term.zh));
      tr.appendChild(textNode('td', term.en || '—'));
      appendNote(tr, term.note);
      var td = document.createElement('td');
      var use = document.createElement('button');
      use.className = 'act ghost';
      use.textContent = trText('采用');
      use.addEventListener('click', function () { adoptIntoFree(term.en || ''); });
      td.appendChild(use);
      tr.appendChild(td);
      termBody.appendChild(tr);
    });

    var memory = window.TideEngine.findMemory(text, state.memory, 0.5, 5);
    var rows = memory.exact.map(function (item) { return { item: item, exact: true, score: 1 }; })
      .concat(memory.fuzzy.map(function (item) { return { item: item, exact: false, score: item.score }; }));
    $('freeMemoryCount').textContent = rows.length ? rows.length + ' 条 / ' + state.memory.length + ' 条记忆' : '';
    $('freeMemoryTable').hidden = rows.length === 0;
    $('freeMemoryEmpty').hidden = rows.length > 0;
    rows.forEach(function (row) {
      var tr = document.createElement('tr');
      tr.appendChild(textNode('td', row.exact ? '精确' : Math.round(row.score * 100) + '%', 'num'));
      tr.appendChild(textNode('td', row.item.source.slice(0, 30), 'hint'));
      tr.appendChild(textNode('td', row.item.target.slice(0, 30)));
      var td = document.createElement('td');
      var use = document.createElement('button');
      use.className = 'act ghost';
      use.textContent = trText('采用');
      use.addEventListener('click', function () { adoptIntoFree(row.item.target); });
      td.appendChild(use);
      tr.appendChild(td);
      memoryBody.appendChild(tr);
    });

    $('freeStatus').textContent = '字符 ' + text.length + ' · 术语 ' + unique.length + ' · 记忆 ' + rows.length;
  }

  function renderLock() {
    var exists = !!window.localStorage.getItem(K.archive);
    $('btnUnlock').hidden = !exists || state.unlocked;
    $('btnSetPass').hidden = exists || state.unlocked;
    $('passInput').hidden = state.unlocked;
    $('lockBar').hidden = state.unlocked && !!state.passphrase;
    $('lockStatus').textContent = state.unlocked
      ? tr('history.unlocked', '归档已解锁，本次修改会加密记录。')
      : (exists ? tr('history.locked', '归档已锁定。解锁后才会记录改动。')
        : tr('history.noPass', '尚未设置归档口令。设置后修改才会被记录。'));
  }

  function renderHistory() {
    var history = state.archive.history || [];
    var table = $('historyTable');
    var body = table.tBodies[0];
    body.textContent = '';
    $('historyCount').textContent = state.unlocked ? history.length + ' 条' : '已锁定';
    $('historyEmpty').hidden = history.length > 0 || !state.unlocked;
    table.hidden = history.length === 0 || !state.unlocked;
    history.slice(-200).reverse().forEach(function (entry) {
      var tr = document.createElement('tr');
      tr.appendChild(textNode('td', entry.ts.slice(11, 19), 'num'));
      tr.appendChild(textNode('td', entry.sheet, 'num'));
      tr.appendChild(textNode('td', entry.cell, 'num'));
      tr.appendChild(textNode('td', entry.before + ' → ' + entry.after, 'hint'));
      body.appendChild(tr);
    });
  }

  async function scan() {
    var result = buildRows();
    if (result.error) {
      $('matchCount').textContent = '未在 WPS 中运行';
      return;
    }
    state.scanned = window.TideEngine.scanRows(result.rows, state.matchTerms);
    renderMatches();
    if (state.terms.length) {
      var changed = archiveChanges(result.sheetName, result);
      if (state.unlocked) await saveArchive();
      $('matchCount').textContent = state.scanned.length + ' 行命中' + (changed ? ' · 记录 ' + changed + ' 处改动' : '');
      renderHistory();
    }
    if ($('docName')) $('docName').textContent = result.sheetName || '当前工作簿';
  }

  function nasHeaders() {
    return { 'Authorization': 'Bearer ' + state.nas.token };
  }

  function nasURL(path) {
    if (!state.nas.base) throw new Error('请先设置 NAS 地址。');
    return state.nas.base.replace(/\/+$/, '') + path;
  }

  // Keep deployment-specific addresses on the host or on the user's device.
  function nasOrigin(value) {
    try {
      var url = new URL(String(value || '').trim());
      if (url.protocol !== 'https:' || url.username || url.password ||
          url.pathname !== '/' || url.search || url.hash) return '';
      return url.origin;
    } catch (err) { return ''; }
  }

  function configureNasOrigin() {
    var hosted = location.pathname.indexOf('/wps/') === 0 ? location.origin : '';
    var managed = (window.NAS_CONFIG && window.NAS_CONFIG.base) || hosted;
    state.nas.base = nasOrigin(managed || readJSON('tide.nas.origin', ''));
    var input = $('nasOrigin');
    if (input) {
      input.value = state.nas.base;
      input.readOnly = !!(managed && state.nas.base);
    }
  }

  function readNasAuth() {
    try {
      var raw = localStorage.getItem(K.nasAuth);
      if (!raw) return null;
      var auth = JSON.parse(raw);
      // Never forward a token from a different origin, including unbound legacy sessions.
      return auth && auth.token && state.nas.base && auth.origin === state.nas.base ? auth : null;
    } catch (err) { return null; }
  }

  function saveNasAuth() {
    try {
      writeJSON('tide.nas.origin', state.nas.base);
      localStorage.setItem(K.nasAuth, JSON.stringify({ origin: state.nas.base, token: state.nas.token, username: state.nas.user }));
    } catch (err) { /* storage may be unavailable */ }
  }

  function clearNasAuth() {
    state.nas.token = '';
    state.nas.user = '';
    state.nas.loaded = false;
    state.nas.projects = [];
    state.nas.items = [];
    if (state.nas.jumpAbort) {
      try { state.nas.jumpAbort.abort(); } catch (err) { /* ignore */ }
      state.nas.jumpAbort = null;
    }
    try { localStorage.removeItem(K.nasAuth); } catch (err) { /* ignore */ }
    renderNasAuthUI();
    clearNasTermbases();
  }

  function renderNasAuthUI() {
    var logged = !!state.nas.token;
    if ($('nasLoginBox')) $('nasLoginBox').hidden = logged;
    if ($('nasSession')) $('nasSession').hidden = !logged;
    if ($('nasWho')) $('nasWho').textContent = logged ? (state.nas.user || '') : '';
    if ($('nasTermsCard')) $('nasTermsCard').hidden = !logged;
  }

  async function nasFetch(path, options) {
    var init = options || {};
    init.headers = Object.assign({}, nasHeaders(), init.headers || {});
    var timeoutMs = Number(init.timeoutMs || 20000);
    delete init.timeoutMs;
    var controller = (typeof AbortController === 'function') ? new AbortController() : null;
    var timer = null;
    if (controller) {
      init.signal = controller.signal;
      timer = window.setTimeout(function () {
        try { controller.abort(); } catch (err) { /* ignore */ }
      }, timeoutMs);
    }
    var response;
    try {
      response = await fetch(nasURL(path), init);
    } catch (err) {
      if (err && (err.name === 'AbortError' || String(err).indexOf('abort') >= 0)) {
        throw new Error('请求超时（' + Math.round(timeoutMs / 1000) + ' 秒）：' + path);
      }
      throw err;
    } finally {
      if (timer) window.clearTimeout(timer);
    }
    var data = await response.json().catch(function () { return {}; });
    if (response.status === 401) {
      clearNasAuth();
      throw new Error('登录已失效，请重新登录');
    }
    if (!response.ok) throw new Error(data.error || ('HTTP ' + response.status));
    return data;
  }

  function nasFillSelect(select, values, current, labelFn) {
    select.textContent = '';
    values.forEach(function (value) {
      var option = document.createElement('option');
      option.value = value;
      option.textContent = labelFn ? labelFn(value) : value;
      option.selected = value === current;
      select.appendChild(option);
    });
  }

  async function loadNasTerms(pid, source) {
    var card = $('nasTermsCard'), list = $('nasTermList'), count = $('nasTermCount');
    if (!card || !list) return;
    if (!state.nas.token || !pid) { card.hidden = true; return; }
    var terms = state.nas.termsCache[pid];
    if (!terms) {
      try {
        var data = await nasFetch('/api/terms?project_id=' + encodeURIComponent(pid));
        terms = data.terms || [];
        state.nas.termsCache[pid] = terms;
      } catch (err) { card.hidden = true; return; }
    }
    card.hidden = false;
    var hay = String(source || '').toLowerCase();
    var hits = hay ? terms.filter(function (t) {
      return t.source && hay.indexOf(String(t.source).toLowerCase()) >= 0;
    }) : terms.slice(0, 8);
    list.textContent = '';
    if (count) count.textContent = hay ? (hits.length + ' / ' + terms.length) : (terms.length + ' 条');
    if (!terms.length) {
      var empty = document.createElement('div'); empty.className = 'nas-term-empty';
      empty.textContent = '这个项目还没有术语。'; list.appendChild(empty); return;
    }
    if (!hits.length) {
      var miss = document.createElement('div'); miss.className = 'nas-term-empty';
      miss.textContent = '当前片段未命中术语表；项目共 ' + terms.length + ' 条。'; list.appendChild(miss); return;
    }
    hits.slice(0, 12).forEach(function (t) {
      var row = document.createElement('div'); row.className = 'nas-term-row';
      var src = document.createElement('span'); src.className = 'nas-term-src'; src.textContent = t.source || '';
      var arrow = document.createElement('span'); arrow.className = 'nas-term-arrow'; arrow.textContent = '→';
      var tgt = document.createElement('span'); tgt.className = 'nas-term-tgt'; tgt.textContent = t.target || '';
      var badge = document.createElement('span'); badge.className = 'nas-term-badge' + (t.reviewed ? ' ok' : '');
      badge.textContent = t.reviewed ? '已审' : '待审';
      row.append(src, arrow, tgt, badge);
      row.title = t.source + ' → ' + t.target + (t.note ? '\n' + t.note : '');
      row.addEventListener('click', function () { nasLocate(t.source, t.target); });
      list.appendChild(row);
    });
  }

  function openExternalURL(url, hint, label) {
    if (hint) hint.textContent = label || ('正在打开：' + url);
    try {
      if (typeof wps !== 'undefined' && wps && wps.OAAssist && typeof wps.OAAssist.ShellExecute === 'function') {
        wps.OAAssist.ShellExecute(url);
        return;
      }
    } catch (err) { /* fall through */ }
    try {
      var win = window.open(url, '_blank');
      if (!win && hint) hint.textContent = '浏览器被拦截，请手动打开：' + url;
    } catch (err) {
      if (hint) hint.textContent = '请手动打开：' + url;
    }
  }

  async function openNasConsole() {
    var hint = $('nasConsoleHint');
    var origin = state.nas.token ? state.nas.base : nasOrigin($('nasOrigin').value);
    if (!origin) { hint.textContent = '请先填写 NAS 的 HTTPS 地址。'; return; }
    if (state.nas.token) {
      if (hint) hint.textContent = '正在验证登录…';
      try {
        var response = await fetch(nasURL('/api/wps/sso'), { method: 'POST', headers: nasHeaders() });
        var data = await response.json().catch(function () { return {}; });
        if (response.ok && data.path && new URL(data.path, state.nas.base).origin === state.nas.base) {
          openExternalURL(new URL(data.path, state.nas.base).href, hint, '已登录，正在打开 NAS 操作台…');
          return;
        }
      } catch (err) { /* fall back to normal console */ }
    }
    openExternalURL(origin + '/', hint);
  }

  function renderNasServer() {
    var el = $('nasServerLabel');
    if (!el) return;
    try { el.textContent = new URL(state.nas.base).host; }
    catch (err) { el.textContent = '未设置 NAS 地址'; }
  }

  async function nasLogin() {
    var origin = nasOrigin($('nasOrigin').value);
    if (!origin) { $('nasStatus').textContent = '请输入完整的 NAS HTTPS 地址，可包含端口，不含路径。'; return; }
    var user = ($('nasUser').value || '').trim();
    var pass = $('nasPass').value || '';
    if (!user || !pass) { $('nasStatus').textContent = '请输入账号和密码。'; return; }
    $('nasStatus').textContent = '登录中…';
    try {
      var response = await fetch(origin + '/api/wps/login', {
        method: 'POST',
        redirect: 'error',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ username: user, password: pass })
      });
      var data = await response.json().catch(function () { return {}; });
      if (!response.ok) throw new Error(data.error || ('HTTP ' + response.status));
      state.nas.base = origin;
      renderNasServer();
      state.nas.token = data.token || '';
      state.nas.user = data.username || user;
      saveNasAuth();
      renderNasAuthUI();
      suspendLocalTermsForNas();
      $('nasPass').value = '';
      $('nasStatus').textContent = '已登录 ' + state.nas.user;
      await nasConnect();
      loadNasTasks();
    } catch (err) {
      clearNasAuth();
      $('nasStatus').textContent = '登录失败：' + err.message;
    }
  }

  function nasLogout() {
    clearNasAuth();
    state.nas.pid = null;
    if ($('nasUser')) $('nasUser').value = '';
    if ($('nasPass')) $('nasPass').value = '';
    if ($('nasProject')) $('nasProject').textContent = '';
    if ($('nasLang')) $('nasLang').textContent = '';
    if ($('nasTable')) $('nasTable').hidden = true;
    if ($('nasPage')) $('nasPage').textContent = '';
    state.nas.tasks = [];
    clearNasTermbases();
    loadNasTasks();
    $('nasStatus').textContent = '已退出登录。';
  }

  async function nasConnect() {
    if (!state.nas.token) { $('nasStatus').textContent = '请先登录。'; return; }
    $('nasStatus').textContent = '连接中…';
    try {
      var data = await nasFetch('/api/projects');
      state.nas.projects = data.projects || [];
      nasFillSelect($('nasProject'), state.nas.projects.map(function (p) { return String(p.id); }),
        state.nas.pid ? String(state.nas.pid) : null,
        function (id) { var p = state.nas.projects.find(function (x) { return String(x.id) === id; }); return p ? p.name : id; });
      if (!state.nas.projects.length) {
        $('nasStatus').textContent = '已连接，但没有项目。';
        return;
      }
      state.nas.loaded = true;
      $('nasStatus').textContent = '已连接';
      var first = state.nas.projects[0];
      $('nasProject').value = String(first.id);
      await nasLoadProject(first.id);
    } catch (err) {
      state.nas.loaded = false;
      $('nasStatus').textContent = '连接失败：' + err.message;
    }
  }

  async function nasLoadProject(pid, lang) {
    state.nas.pid = Number(pid);
    state.nas.offset = 0;
    state.nas.q = $('nasQuery') ? $('nasQuery').value.trim() : '';
    var query = '?id=' + encodeURIComponent(pid) + '&limit=50&offset=0';
    if (lang) query += '&lang=' + encodeURIComponent(lang);
    try {
      var data = await nasFetch('/api/projects/detail' + query);
      state.nas.langs = data.langs || [];
      state.nas.lang = data.lang;
      state.nas.items = data.segments || [];
      state.nas.total = data.filtered_total || 0;
      nasFillSelect($('nasLang'), state.nas.langs, state.nas.lang);
      renderNasRows();
      loadNasTerms(state.nas.pid, '');
    } catch (err) {
      $('nasStatus').textContent = '读取失败：' + err.message;
    }
  }

  async function nasLoadPage(offset) {
    if (!state.nas.pid) return;
    var query = '?id=' + encodeURIComponent(state.nas.pid) + '&limit=50&offset=' + offset;
    if (state.nas.lang) query += '&lang=' + encodeURIComponent(state.nas.lang);
    if (state.nas.q) query += '&q=' + encodeURIComponent(state.nas.q);
    try {
      var data = await nasFetch('/api/projects/detail' + query);
      state.nas.items = data.segments || [];
      state.nas.total = data.filtered_total || 0;
      state.nas.offset = offset;
      renderNasRows();
    } catch (err) {
      $('nasStatus').textContent = '读取失败：' + err.message;
    }
  }

  var TASK_PAGE_SIZE = 20;

  async function loadTaskPage(task, page) {
    if (!task || task._pageLoading) return;
    task._pageLoading = true;
    task._pageError = '';
    renderNasTasks();
    try {
      var q = new URLSearchParams();
      q.set('kind', task.kind || 'job');
      q.set('project_id', String(task.project_id || 0));
      q.set('job_id', String(task.job_id || 0));
      q.set('doc', task.doc || '');
      q.set('lang', task.lang || '');
      q.set('offset', String((page - 1) * TASK_PAGE_SIZE));
      q.set('limit', String(TASK_PAGE_SIZE));
      var data = await nasFetch('/api/tasks/items?' + q.toString());
      if (!task._pageCache) task._pageCache = {};
      task._pageCache[page] = data.items || [];
      if (data.total != null) task.items_total = data.total;
    } catch (err) {
      task._pageError = '读取条目失败：' + err.message;
    } finally {
      task._pageLoading = false;
      renderNasTasks();
    }
  }

  function goTaskPage(task, page) {
    var total = task.items_total || (task.items ? task.items.length : 0);
    var pages = Math.max(1, Math.ceil(total / TASK_PAGE_SIZE));
    if (page < 1 || page > pages) return;
    task._page = page;
    renderNasTasks();
    if (page > 1 && !(task._pageCache && task._pageCache[page])) loadTaskPage(task, page);
  }

  async function loadNasTasks() {
    var list = $('taskList'), empty = $('taskEmpty'), count = $('taskCount'), login = $('btnTasksLogin');
    if (!list) return;
    if (!state.nas.token) {
      state.nas.tasks = [];
      list.textContent = '';
      if (count) count.textContent = '';
      if (empty) { empty.hidden = false; empty.textContent = tr('task.loginEmpty', '请先登录 NAS，登录后会显示分配给你的任务。'); }
      if (login) login.hidden = false;
      return;
    }
    if (login) login.hidden = true;
    var now = Date.now();
    // A request that never settled used to freeze the button forever; a stale
    // lock is dropped instead of blocking every later refresh.
    if (state.nas.tasksLoading && now - (state.nas.tasksStarted || 0) < 15000) return;
    state.nas.tasksLoading = true;
    state.nas.tasksStarted = now;
    var refreshBtn = $('btnTasksRefresh');
    if (refreshBtn) { refreshBtn.disabled = true; refreshBtn.textContent = '刷新中…'; }
    if ($('taskHint')) $('taskHint').textContent = tr('task.loading', '正在读取任务…');
    try {
      var data = await nasFetch('/api/tasks', { timeoutMs: 15000 });
      state.nas.tasks = data.tasks || [];
      state.nas.queue = null;
      state.nas.queueIndex = -1;
      renderNasTasks();
      syncNasTermbases();
      if ($('taskHint')) $('taskHint').textContent = state.nas.tasks.length
        ? tr('task.hint', '点击任务可定位到表格中的对应原文。')
        : tr('task.none', '当前没有分配给你的任务。');
    } catch (err) {
      state.nas.tasks = [];
      renderNasTasks();
      if ($('taskHint')) $('taskHint').textContent = tr('task.loadFailed', '读取任务失败：') + err.message;
    } finally {
      state.nas.tasksLoading = false;
      if (refreshBtn) { refreshBtn.disabled = false; refreshBtn.textContent = tr('btn.refresh', '刷新'); }
    }
  }

  function localizedTaskName(name) {
    var text = String(name || '');
    if (currentLangIsZh()) return text;
    return text.replace(/选中\s*(\d+)\s*条/g, function (_, count) {
      return trFormat('task.selectedPattern', 'đã chọn {count} mục', { count: count });
    });
  }

  function taskKey(task) {
    return [task.kind || 'job', task.project_id || 0, task.job_id || 0, task.doc || '', task.lang || ''].join('|');
  }

  async function submitTask(task) {
    var hint = $('taskHint');
    var app = sheetApp();
    var wb = app && app.ActiveWorkbook;
    if (!wb) { if (hint) hint.textContent = '没有打开的工作簿，无法提交。'; return; }
    if (!state.nas.token) { if (hint) hint.textContent = '请先登录 NAS。'; return; }
    if (hint) hint.textContent = '正在提交到 NAS…';
    try {
      if (task.project_id !== state.nas.pid || task.lang !== state.nas.lang) {
        await nasLoadProject(task.project_id, task.lang);
      }
      var result = await syncWorkbookToNas(wb);
      if (!result || !result.ok) {
        if (hint) hint.textContent = '提交失败：' + ((result && result.error) || '未知错误');
        return;
      }
      var completed = await nasFetch('/api/tasks/submit', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          project_id: task.project_id,
          lang: task.lang,
          job_id: task.job_id || 0,
          doc: task.doc || '',
          kind: task.kind || 'segments'
        })
      });
      var updated = completed && completed.updated ? completed.updated : 0;
      var doneMessage = '已提交，标记 ' + updated + ' 条为已完成';
      if (result.changed) doneMessage += '，同步 ' + result.changed + ' 处修改';
      await loadNasTasks();
      if (hint) hint.textContent = doneMessage;
    } catch (err) {
      if (hint) hint.textContent = '提交失败：' + err.message;
    }
  }

  async function fetchAllTaskItems(task) {
    var items = [], offset = 0, total = 0;
    do {
      var q = new URLSearchParams();
      q.set('kind', task.kind || 'segments');
      q.set('project_id', String(task.project_id || 0));
      q.set('job_id', String(task.job_id || 0));
      q.set('doc', task.doc || '');
      q.set('lang', task.lang || '');
      q.set('offset', String(offset));
      q.set('limit', '100');
      var data = await nasFetch('/api/tasks/items?' + q.toString());
      var batch = data.items || [];
      total = data.total != null ? data.total : (offset + batch.length);
      items = items.concat(batch);
      offset += batch.length;
      if (!batch.length) break;
    } while (offset < total && items.length < 5000);
    return items;
  }

  // Find the column that actually holds this task's source strings.
  function detectColumnsFromItems(grid, headerAt, startCol, task) {
    var items = (task && task.items) || [];
    if (!items.length || !grid.length) return null;
    var wanted = [];
    for (var i = 0; i < items.length && wanted.length < 5; i += 1) {
      var src = String(items[i].source == null ? '' : items[i].source);
      if (src) wanted.push(src);
    }
    if (!wanted.length) return null;
    var width = 0;
    grid.forEach(function (row) { if (row && row.length > width) width = row.length; });
    if (width < 1) return null;
    var bestCol = -1, bestHits = 0, bestFirstRow = -1;
    for (var c = 0; c < width; c += 1) {
      var hits = 0;
      for (var r = Math.max(0, headerAt + 1); r < grid.length && hits < wanted.length; r += 1) {
        var cell = String((grid[r] || [])[c] == null ? '' : (grid[r] || [])[c]).replace(/\r\n?/g, '\n').trim();
        if (!cell) continue;
        for (var k = 0; k < wanted.length; k += 1) {
          if (wanted[k].replace(/\r\n?/g, '\n').trim() === cell) {
            hits += 1;
            if (bestCol === c && bestFirstRow < 0) bestFirstRow = r;
            break;
          }
        }
      }
      if (hits > bestHits) { bestHits = hits; bestCol = c; bestFirstRow = -1; }
    }
    if (bestCol < 0 || bestHits === 0) return null;
    // The target is the next column that is mostly empty, else the one right after.
    var srcColAbs = startCol + bestCol;
    var tgtAbs = srcColAbs + 1;
    for (var cand = srcColAbs + 1; cand <= startCol + width - 1; cand += 1) {
      var filled = 0;
      for (var rr = Math.max(0, headerAt + 1); rr < grid.length; rr += 1) {
        var v = (grid[rr] || [])[cand - startCol];
        if (v != null && String(v).trim()) filled += 1;
      }
      if (filled <= Math.max(1, Math.floor(grid.length * 0.1))) { tgtAbs = cand; break; }
    }
    return { src: srcColAbs, tgt: tgtAbs, firstRow: bestFirstRow };
  }

  // Identity columns. These workbooks label the UID column 导出标记 and the key
  // column 标记字段, so the aliases must cover the real headers.
  function identityColumns(header, startCol) {
    var uid = -1, key = -1;
    (header || []).forEach(function (cell, idx) {
      var t = String(cell == null ? '' : cell).trim().toLowerCase().replace(/[\s_()（）-]/g, '');
      if (uid < 0 && (t === 'uid' || t === 'uuid' || t === '唯一id' || t === '唯一标识' ||
                      t === '导出标记' || t === '标记' || t === 'exportmarker' || t === 'exportmark')) uid = startCol + idx;
      if (key < 0 && (t === 'key' || t === 'itemkey' || t === '完整key' || t === '业务key' ||
                      t === '标记字段' || t === '字段' || t === 'field')) key = startCol + idx;
    });
    return { uid: uid, key: key };
  }

  // These workbooks keep the identity headers in the first rows (导出标记 /
  // 标记字段) while the parsing header row holds the field label. Look at both
  // so the UID column is found even when it has no header on that row.
  function identityColumnsDeep(header, startCol, grid) {
    var ids = identityColumns(header, startCol);
    if (ids.uid > 0 && ids.key > 0) return ids;
    for (var i = 0; i < grid.length && i < 3; i += 1) {
      var more = identityColumns(grid[i], startCol);
      if (ids.uid < 0 && more.uid > 0) ids.uid = more.uid;
      if (ids.key < 0 && more.key > 0) ids.key = more.key;
      if (ids.uid > 0 && ids.key > 0) break;
    }
    return ids;
  }

  // Absolute 1-based column whose header names this language. Returns -1 when
  // the header is missing or names more than one column, because a guess here
  // is how a translation ends up in another language's column.
  // Multi-field worksheets repeat the source column per field, so the text may
  // sit in any column of that row; the row is the unit that must match.
  function rowCarriesSource(row, srcIdx, text) {
    if (!row) return false;
    var want = String(text == null ? '' : text).replace(/\r\n?/g, '\n').trim();
    if (!want) return false;
    var at = row[srcIdx];
    if (String(at == null ? '' : at).replace(/\r\n?/g, '\n').trim() === want) return true;
    for (var i = 0; i < row.length; i += 1) {
      if (String(row[i] == null ? '' : row[i]).replace(/\r\n?/g, '\n').trim() === want) return true;
    }
    return false;
  }

  // These workbooks label language columns with short tags (EN, TW, JP, KO, ES)
  // while the project language is a full code (zh-TW, ja-JP). Both must map to
  // the same key or the column cannot be identified.
  function langToken(value) {
    var LANG_TOKENS = {
      en: 'en', eng: 'en', english: 'en',
      es: 'es', spa: 'es', spanish: 'es',
      ja: 'ja', jp: 'ja', jpn: 'ja', japanese: 'ja',
      ko: 'ko', kr: 'ko', kor: 'ko', korean: 'ko',
      zh: 'zh', cn: 'zh-cn', chs: 'zh-cn', 'zh-cn': 'zh-cn', hans: 'zh-cn',
      tw: 'zh-tw', cht: 'zh-tw', 'zh-tw': 'zh-tw', hant: 'zh-tw',
      pt: 'pt', br: 'pt-br', 'pt-br': 'pt-br', 'pt-pt': 'pt-pt',
      fr: 'fr', de: 'de', ru: 'ru', it: 'it', th: 'th', vi: 'vi', id: 'id', tr: 'tr'
    };
    var raw = String(value == null ? '' : value).trim().toLowerCase().replace(/[\s_()（）]/g, '');
    if (!raw) return null;
    if (LANG_TOKENS[raw]) return LANG_TOKENS[raw];
    var m = /^([a-z]{2})(?:-([a-z0-9]{2,8}))?$/.exec(raw);
    if (!m) return null;
    return m[2] ? m[1] + '-' + m[2] : m[1];
  }
  function headerNamesLang(cell, lang) {
    var t = String(cell == null ? '' : cell).trim();
    if (!t || /old|旧/i.test(t)) return false;
    var a = langToken(t);
    var b = langToken(lang);
    if (!a || !b) return false;
    if (a === b) return true;
    // A header without a region names the whole language: EN covers en-US.
    return a.indexOf('-') < 0 && b.split('-')[0] === a;
  }

  function languageColumn(header, startCol, lang) {
    var hits = [];
    (header || []).forEach(function (cell, idx) {
      if (headerNamesLang(cell, lang)) hits.push(startCol + idx);
    });
    return hits.length === 1 ? hits[0] : -1;
  }

  async function pullTask(task, options) {
    var silent = !!(options && options.silent);
    var hint = silent ? null : $('taskHint');
    // Never fall back to the active sheet: writing another project's rows into
    // 总览 is silent corruption. A named worksheet must exist here.
    var sheet = task.doc ? sheetByNameExact(task.doc) : currentSheet();
    if (!sheet) {
      if (hint) hint.textContent = '当前工作簿没有工作表「' + (task.doc || '') + '」，已跳过该任务。';
      return { written: 0, updated: 0, placed: 0, skipped: Number(task.total || 0), failed: 0,
               relocated: 0, empty: false, existing: 0, missingSheet: true };
    }
    var used = sheet.UsedRange;
    if (!used) { if (hint) hint.textContent = '当前工作表为空，无法确定源文/译文列。'; return; }
    var grid = toGrid(used.Value2);
    if (!grid.length) { if (hint) hint.textContent = '当前工作表为空。'; return; }
    var startRow = Number(used.Row) || 1;
    var startCol = Number(used.Column) || 1;
    var headerAt = detectHeaderEnd(grid);
    var scanFrom = headerAt + 1;
    var header = headerAt >= 0 ? (grid[headerAt] || []) : [];
    var group = state.perSheetCols[sheet.Name] ||
      { sourceCol: state.settings.sourceCol, targetCol: state.settings.targetCol };
    // The saved mapping may come from another sheet/workbook. Prefer a header
    // match when the saved columns fall outside this UsedRange.
    var srcIdx = group.sourceCol ? colToNumber(group.sourceCol) - startCol : -1;
    var tgtIdx = group.targetCol ? colToNumber(group.targetCol) - startCol : -1;
    if (srcIdx < 0 || tgtIdx < 0) {
      var detectedSrc = -1, detectedTgt = -1;
      header.forEach(function (cell, idx) {
        var t = String(cell == null ? '' : cell).trim();
        if (detectedSrc < 0 && /^(source\s*text|source|原文|源文|msgid)$/i.test(t)) detectedSrc = idx;
        if (detectedTgt < 0 && /^(en|english|译文|target)$/i.test(t) && !/old|旧/i.test(t)) detectedTgt = idx;
      });
      if (detectedSrc >= 0) group.sourceCol = numberToCol(startCol + detectedSrc);
      if (detectedTgt >= 0) group.targetCol = numberToCol(startCol + detectedTgt);
      srcIdx = group.sourceCol ? colToNumber(group.sourceCol) - startCol : -1;
      tgtIdx = group.targetCol ? colToNumber(group.targetCol) - startCol : -1;
    }
    // A task carries its own source strings, so the columns can be discovered
    // from the data instead of forcing the user back to the column picker.
    var gridWidth = 0;
    grid.forEach(function (row) { if (row && row.length > gridWidth) gridWidth = row.length; });
    // A mapping that points past the used range is just as broken as a negative
    // one: treat both as "not set" and fall back to discovery.
    if (srcIdx < 0 || tgtIdx < 0 || srcIdx >= gridWidth || tgtIdx >= gridWidth ||
        group.sourceCol === group.targetCol) {
      var byData = detectColumnsFromItems(grid, headerAt, startCol, task);
      if (byData) {
        // Header detection can eat the first data row; scan from where the
        // task text was actually found so that row is matched, not cloned.
        if (byData.firstRow >= 0 && byData.firstRow < scanFrom) scanFrom = byData.firstRow;
        group.sourceCol = numberToCol(byData.src);
        group.targetCol = numberToCol(byData.tgt);
        srcIdx = byData.src - startCol;
        tgtIdx = byData.tgt - startCol;
        state.perSheetCols[sheet.Name] = { sourceCol: group.sourceCol, targetCol: group.targetCol };
        if (hint) hint.textContent = '已按任务原文自动定位：原文列 ' + group.sourceCol +
          ' / 译文列 ' + group.targetCol + '，并已记住。';
      }
    }
    if (srcIdx < 0 || tgtIdx < 0 || srcIdx >= gridWidth || tgtIdx >= gridWidth ||
        group.sourceCol === group.targetCol) {
      if (hint) hint.textContent = '无法确定原文/译文列：任务原文在该表中找不到，请点「识别/选择列」手动指定。';
      return;
    }
    // Identity columns are absolute 1-based numbers. Comparing a column letter
    // against -1 silently disabled every uid/key read and write, so relocation
    // could only fall back to the source text.
    var idCols = identityColumnsDeep(header, startCol, grid);
    var uidNum = idCols.uid, keyNum = idCols.key;
    var tgtNum = tgtIdx + startCol;
    // The column that really belongs to this task's language. Without a single
    // matching header the item's own column is not trusted at all.
    var langNum = languageColumn(header, startCol, task.lang);
    var langHits = 0;
    header.forEach(function (cell) { if (headerNamesLang(cell, task.lang)) langHits += 1; });
    var trustedCol = langNum > 0 ? langNum : 0;

    var existingSources = {}, existingUids = {}, existingKeys = {}, sourceCount = {};
    for (var r = scanFrom; r < grid.length; r += 1) {
      var src = cellText(grid, r, srcIdx);
      if (!src) continue;
      var rec = {
        row: startRow + r,
        source: src,
        target: cellText(grid, r, tgtIdx),
        uid: uidNum > 0 ? cellText(grid, r, uidNum - startCol) : '',
        key: keyNum > 0 ? cellText(grid, r, keyNum - startCol) : ''
      };
      if (!existingSources[src]) existingSources[src] = rec;
      if (rec.uid && !existingUids[rec.uid]) existingUids[rec.uid] = rec;
      if (rec.key && !existingKeys[rec.key]) existingKeys[rec.key] = rec;
      sourceCount[src] = (sourceCount[src] || 0) + 1;
    }
    // A multi-field worksheet can leave the first source column empty, so the
    // identity index covers every non-empty row and the source text is found by
    // scanning the whole row on demand.
    for (var ir = scanFrom; ir < grid.length; ir += 1) {
      var irow = grid[ir] || [];
      var anyInRow = false;
      for (var ic = 0; ic < irow.length; ic += 1) {
        if (String(irow[ic] == null ? '' : irow[ic]).trim()) { anyInRow = true; break; }
      }
      if (!anyInRow) continue;
      var irec = {
        row: startRow + ir, source: cellText(grid, ir, srcIdx),
        target: cellText(grid, ir, tgtIdx),
        uid: uidNum > 0 ? cellText(grid, ir, uidNum - startCol) : '',
        key: keyNum > 0 ? cellText(grid, ir, keyNum - startCol) : ''
      };
      if (irec.uid && !existingUids[irec.uid]) existingUids[irec.uid] = irec;
      if (irec.key && !existingKeys[irec.key]) existingKeys[irec.key] = irec;
    }
    function rowsCarryingSource(text) {
      var out = [];
      for (var rr = scanFrom; rr < grid.length; rr += 1) {
        if (rowCarriesSource(grid[rr], srcIdx, text)) {
          out.push({ row: startRow + rr, source: cellText(grid, rr, srcIdx),
                     target: cellText(grid, rr, tgtIdx),
                     uid: uidNum > 0 ? cellText(grid, rr, uidNum - startCol) : '',
                     key: keyNum > 0 ? cellText(grid, rr, keyNum - startCol) : '' });
          if (out.length > 1) break;
        }
      }
      return out;
    }

    if (!silent && task.lang && state.settings.targetLang && String(task.lang).split('-')[0] !== String(state.settings.targetLang).split('-')[0]) {
      if (!confirm('任务语言是 ' + task.lang + '，当前工作表目标语是 ' + state.settings.targetLang + '。仍然拉取？')) return null;
    }
    var items = [];
    if (task.items && task.items.length && task.items.length >= Number(task.total || 0)) {
      // The task panel already carries the full first page. Avoid a NAS
      // round-trip for the common one-page task.
      items = task.items.slice();
    } else {
      if (hint) hint.textContent = '正在读取 NAS 增量条目…';
      try { items = await fetchAllTaskItems(task); }
      catch (err) { if (hint) hint.textContent = '读取增量失败：' + err.message; return; }
    }
    // Two delivery modes travel through the same task list:
    //   full        -> the NAS keeps the original workbook cell, so the row is
    //                  written back at that exact position.
    //   incremental -> no position is trusted; the row is matched by source
    //                  text and only the translation is refreshed.
    function sameText(a, b) {
      return String(a == null ? '' : a).replace(/\r\n?/g, '\n').trim() ===
             String(b == null ? '' : b).replace(/\r\n?/g, '\n').trim();
    }
    // NAS contract (/api/tasks/items, /api/projects/sync): an empty or absent
    // `target` means "not translated yet". It never means "delete". Only an
    // explicit marker may clear a cell, and the current contract sends none.
    function targetWrite(item) {
      if (item.deleted === true || String(item.action || '') === 'delete') return { write: true, value: '' };
      if (!Object.prototype.hasOwnProperty.call(item, 'target')) return { write: false, reason: 'missing' };
      var text = item.target == null ? '' : String(item.target);
      if (!text.trim()) return { write: false, reason: 'empty' };
      return { write: true, value: text };
    }
    // Relocation needs one verifiable row: identity columns first, then a source
    // text that appears exactly once.
    function locateRow(item) {
      var byId = null;
      if (uidNum > 0 && item.uid) byId = existingUids[String(item.uid)] || null;
      if (!byId && keyNum > 0 && item.item_key) byId = existingKeys[String(item.item_key)] || null;
      if (byId) return { rec: byId, how: 'identity' };
      var rows = rowsCarryingSource(item.source);
      var count = rows.length;
      if (count === 1) {
        var only = rows[0];
        // A row that already carries a different stable identity is a different
        // entry that happens to share the text: never relocate onto it.
        if (uidNum > 0 && item.uid && String(only.uid || '').trim() &&
            String(only.uid) !== String(item.uid)) return { rec: null, how: 'mismatch' };
        if (keyNum > 0 && item.item_key && String(only.key || '').trim() &&
            String(only.key) !== String(item.item_key)) return { rec: null, how: 'mismatch' };
        return { rec: only, how: 'source' };
      }
      return { rec: null, how: count > 1 ? 'ambiguous' : 'missing' };
    }
    function identityAt(rowNumber) {
      var idx = rowNumber - startRow;
      if (idx < 0 || idx >= grid.length) return null;
      return {
        uid: uidNum > 0 ? cellText(grid, idx, uidNum - startCol) : '',
        key: keyNum > 0 ? cellText(grid, idx, keyNum - startCol) : '',
        source: cellText(grid, idx, srcIdx)
      };
    }

    var positional = [], matched = [], incoming = [], conflicts = [], skipped = 0;
    items.forEach(function (item) {
      var source = String(item.source == null ? '' : item.source);
      if (!source) { skipped += 1; return; }
      var isFull = String(item.origin || '') === 'full';
      var row = Number(item.sheet_row || 0), col = Number(item.sheet_col || 0);
      if (isFull && row > 0 && col > 0) { positional.push({ item: item, row: row, col: col }); return; }
      var hit = locateRow(item);
      if (hit.rec) { matched.push({ item: item, rec: hit.rec }); return; }
      if (hit.how === 'ambiguous') { conflicts.push({ item: item, reason: '原文在表中出现多次' }); return; }
      incoming.push(item);
    });

    // Where does the sheet actually end? Appends go after it, and a positional
    // write must not silently overwrite unrelated text.
    var lastRow = startRow + grid.length - 1;
    var plan = [], relocated = [], placeAt = [];
    positional.forEach(function (entry) {
      var item = entry.item, wantRow = entry.row, wantCol = entry.col;
      var here = identityAt(wantRow);
      // A moved language column or a shifted row must never be trusted blindly:
      // the stored position has to still describe this very row.
      var columnOk = langHits
        ? headerNamesLang(header[wantCol - startCol], task.lang)
        : (!tgtNum || wantCol === tgtNum);
      var rowOk = !!here && rowCarriesSource(grid[wantRow - startRow], srcIdx, item.source);
      var identityOk = true;
      if (uidNum > 0 && item.uid) identityOk = String(here ? here.uid : '') === String(item.uid);
      if (identityOk && keyNum > 0 && item.item_key) identityOk = String(here ? here.key : '') === String(item.item_key);
      if (rowOk && columnOk && identityOk) { plan.push({ item: item, row: wantRow, col: wantCol }); return; }
      // Stale position: relocate only when exactly one row can be proven to be
      // the same entry; otherwise this is a conflict, not a write.
      var hit = locateRow(item);
      if (hit.rec) { relocated.push({ item: item, rec: hit.rec }); return; }
      if (hit.how === 'ambiguous') { conflicts.push({ item: item, reason: '原文在表中出现多次' }); return; }
      if (hit.how === 'mismatch') { conflicts.push({ item: item, reason: '原文同名的行属于其他 UID/Key' }); return; }
      // A row past the used range is still a legitimate empty slot.
      if (columnOk && wantRow >= startRow && (!here || !String(here.source || '').trim())) {
        placeAt.push({ item: item, row: wantRow, col: wantCol });
        return;
      }
      conflicts.push({ item: item, reason: columnOk ? '原位置已被其他内容占用' : '语言列已移动且找不到唯一对应行' });
    });

    if (!positional.length && !matched.length && !incoming.length && !conflicts.length) {
      if (hint) hint.textContent = '没有可拉取的增量条目。';
      return;
    }
    if (!silent && !confirm('全量定位写入 ' + (plan.length + placeAt.length) + ' 条（按原表位置），\n' +
        '原文匹配更新 ' + (matched.length + relocated.length) + ' 条，追加新增 ' + incoming.length + ' 条' +
        (conflicts.length ? '，冲突跳过 ' + conflicts.length + ' 条' : '') + '。\n工作表「' + sheet.Name + '」，继续？')) return null;

    var written = 0, positioned = 0, placed = 0, matchedUpdated = 0, kept = 0, failed = 0;
    function writeCell(r, c, value) {
      try { sheet.Range(numberToCol(c) + r).Value2 = value; return true; } catch (err) { return false; }
    }
    // 1. Authoritative position from the full table.
    (plan.concat(placeAt)).forEach(function (entry) {
      var item = entry.item;
      var isPlace = placeAt.some(function (x) { return x.item === item; });
      try {
        var didWrite = false;
        if (isPlace) {
          if (!writeCell(entry.row, srcIdx + startCol, item.source)) { failed += 1; return; }
          didWrite = true;
        }
        var t = targetWrite(item);
        if (!t.write) {
          // NAS has no translation for this row: leave the cell alone.
          kept += 1;
        } else if (!writeCell(entry.row, entry.col, t.value)) {
          failed += 1;
          return;
        } else {
          didWrite = true;
        }
        if (uidNum > 0 && item.uid) { writeCell(entry.row, uidNum, item.uid); didWrite = true; }
        if (keyNum > 0 && item.item_key) { writeCell(entry.row, keyNum, item.item_key); didWrite = true; }
        if (entry.row > lastRow) lastRow = entry.row;
        // A row where nothing was written is not an update.
        if (!didWrite) return;
        if (isPlace) placed += 1; else positioned += 1;
      } catch (err) { failed += 1; }
    });
    // 2. Same entry found elsewhere: refresh only the values that differ, and
    //    only inside this language's column.
    var syncCol = trustedCol || tgtNum;
    function columnFor(item) {
      var own = Number(item.sheet_col || 0);
      if (own > 0 && headerNamesLang(header[own - startCol], task.lang)) return own;
      return syncCol;
    }
    matched.concat(relocated).forEach(function (pair) {
      var item = pair.item, rec = pair.rec;
      try {
        var changed = false;
        if (item.source && !sameText(item.source, rec.source)) { writeCell(rec.row, srcIdx + startCol, item.source); changed = true; }
        var t = targetWrite(item);
        if (!t.write) {
          kept += 1;
        } else if (!sameText(t.value, rec.target)) {
          writeCell(rec.row, columnFor(item), t.value);
          rec.target = t.value;
          changed = true;
        }
        if (uidNum > 0 && item.uid && item.uid !== rec.uid) { writeCell(rec.row, uidNum, item.uid); changed = true; }
        if (keyNum > 0 && item.item_key && item.item_key !== rec.key) { writeCell(rec.row, keyNum, item.item_key); changed = true; }
        if (changed) matchedUpdated += 1;
      } catch (err) { failed += 1; }
    });
    // 3. Genuinely new strings with no position: append to the end.
    var row = lastRow + 1;
    incoming.forEach(function (item) {
      try {
        if (!writeCell(row, srcIdx + startCol, item.source)) { failed += 1; return; }
        var t = targetWrite(item);
        if (t.write) writeCell(row, columnFor(item), t.value);
        else kept += 1;
        if (uidNum > 0 && item.uid) writeCell(row, uidNum, item.uid);
        if (keyNum > 0 && item.item_key) writeCell(row, keyNum, item.item_key);
        row += 1; written += 1;
      } catch (err) { failed += 1; }
    });

    if (!silent) {
      if (typeof syncActiveSheet === 'function') syncActiveSheet();
      if (typeof loadEntries === 'function') loadEntries();
    }
    if (hint) {
      if (!written && !positioned && !placed && !matchedUpdated && !failed && !conflicts.length) {
        hint.textContent = kept
          ? '已核对当前工作表：' + kept + ' 条 NAS 上没有译文，本地译文保持不动。'
          : '该任务的条目都已在表中且位置一致，无需写入。';
      } else {
        hint.textContent = '已同步到本地全量表：按原位置写入 ' + (positioned + placed) + ' 条' +
          (placed ? '（其中新占位 ' + placed + ' 条）' : '') +
          '，原文匹配更新 ' + matchedUpdated + ' 条，追加到表尾 ' + written + ' 条' +
          (kept ? '，保留本地译文 ' + kept + ' 条' : '') +
          (conflicts.length ? '，冲突跳过 ' + conflicts.length + ' 条' : '') +
          (relocated.length ? '，位置变动后改按唯一匹配定位 ' + relocated.length + ' 条' : '') +
          (skipped ? '，跳过 ' + skipped + ' 条' : '') + (failed ? '，失败 ' + failed + ' 条。' : '，无失败。');
        if (conflicts.length) {
          hint.textContent += ' 冲突原因：' + conflicts.slice(0, 3).map(function (c) {
            return (c.item && c.item.source ? String(c.item.source).slice(0, 18) : '—') + '（' + c.reason + '）';
          }).join('；') + (conflicts.length > 3 ? ' 等' : '');
        }
      }
    }
    if (!silent && (written || positioned || placed || matchedUpdated)) {
      showToast('已同步到本地全量表：定位 ' + (positioned + placed) + '，匹配更新 ' + matchedUpdated +
        '，表尾新增 ' + written);
    }
    return { written: written, updated: positioned + matchedUpdated, placed: placed,
             skipped: skipped, failed: failed, kept: kept, conflicts: conflicts.length,
             relocated: relocated.length,
             empty: (!written && !positioned && !placed && !matchedUpdated && !failed && !conflicts.length),
             existing: matched.length + relocated.length };
  }

  async function pullAllTasks(options) {
    var silent = !!(options && options.silent);
    var tasks = (state.nas.tasks || []).slice();
    var hint = silent ? null : $('taskHint');
    if (!tasks.length) { if (hint) hint.textContent = '当前没有可拉取的任务。'; return {written:0,updated:0,skipped:0,failed:0}; }
    if (hint) hint.textContent = '正在读取全部任务条目…';
    // Read the first page of every task without writing yet, so the user can
    // approve one aggregate operation instead of approving each task.
    var plans = [];
    var total = 0;
    var missingDoc = [];
    var otherProject = 0;
    try {
      for (var i = 0; i < tasks.length; i += 1) {
        var task = tasks[i];
        // Different projects can own sheets with identical names. Pulling
        // another project's task into this workbook would append its rows to a
        // look-alike sheet, so keep the pull inside the selected project.
        if (state.nas.pid && Number(task.project_id || 0) !== Number(state.nas.pid)) {
          otherProject += 1; continue;
        }
        if (task.doc && !sheetByNameExact(task.doc)) { missingDoc.push(task.doc); continue; }
        var items = (task.items && task.items.length && task.items.length >= Number(task.total || 0))
          ? task.items.slice() : await fetchAllTaskItems(task);
        plans.push({ task: task, items: items });
        total += items.length;
      }
    } catch (err) {
      if (hint) hint.textContent = '读取全部任务失败：' + err.message;
      return;
    }
    if (!silent && !confirm('将一次性处理 ' + tasks.length + ' 个任务，共 ' + total + ' 条增量。\n按各任务所在工作表写入/更新，继续？')) return null;
    var sum = { written: 0, updated: 0, skipped: 0, failed: 0, kept: 0, conflicts: 0 };
    for (var j = 0; j < plans.length; j += 1) {
      try {
        var res = await pullTask(plans[j].task, { silent: true });
        if (res) {
          sum.written += res.written || 0;
          sum.updated += res.updated || 0;
          sum.skipped += res.skipped || 0;
          sum.failed += res.failed || 0;
          sum.kept += res.kept || 0;
          sum.conflicts += res.conflicts || 0;
        }
      } catch (err2) { sum.failed += 1; }
    }
    if (typeof syncActiveSheet === 'function') syncActiveSheet();
    if (typeof loadEntries === 'function') loadEntries();
    if (hint) hint.textContent = '全部增量处理完成：新增 ' + sum.written + ' 条，更新已有 ' + sum.updated +
      ' 条，保留本地译文 ' + sum.kept + ' 条，冲突跳过 ' + sum.conflicts + ' 条，跳过 ' + sum.skipped + ' 条' +
      (sum.failed ? '，失败 ' + sum.failed + ' 条。' : '，无失败。') +
      (missingDoc.length ? '当前工作簿缺少 ' + missingDoc.length + ' 个任务的工作表，已跳过。' : '') +
      (otherProject ? '另有 ' + otherProject + ' 个任务属于别的项目，已跳过。' : '');
    if (!silent) showToast('全部任务已拉取');
    return sum;
  }

  // Reconcile the whole local workbook with the NAS full table, no assignment
  // needed. Every NAS row carries its original sheet/row/column, so only cells
  // that actually differ are rewritten and local-only rows are left alone.
  async function syncWholeTable(options) {
    var silent = !!(options && options.silent);
    var hint = $('taskHint');
    if (!state.nas.token) { if (hint) hint.textContent = '还没有登录 NAS。'; return null; }
    // Prefer the project opened in the NAS panel; fall back to its dropdown so
    // the button still works straight from the task panel.
    var pid = Number(state.nas.pid || 0);
    if (!pid && $('nasProject') && $('nasProject').value) pid = Number($('nasProject').value);
    var lang = state.nas.lang || '';
    if (!lang && $('nasLang') && $('nasLang').value) lang = $('nasLang').value;
    if (!pid) { if (hint) hint.textContent = '请先在 NAS 面板选择一个项目，再做整表同步。'; return null; }
    if (hint) hint.textContent = '正在读取 NAS 全量表…';
    var items = [], total = 0, offset = 0;
    try {
      while (true) {
        var page = await nasFetch('/api/projects/sync?project_id=' + pid + '&lang=' + encodeURIComponent(lang) +
          '&offset=' + offset + '&limit=5000');
        total = page.total || 0;
        var batch = page.items || [];
        items = items.concat(batch);
        offset += batch.length;
        if (!batch.length || offset >= total) break;
        if (hint) hint.textContent = '已读取 ' + offset + ' / ' + total + ' 条…';
      }
    } catch (err) {
      if (hint) hint.textContent = '读取全量表失败：' + err.message;
      return null;
    }
    if (!items.length) { if (hint) hint.textContent = '该语言没有可同步的全量条目。'; return null; }
    if (!silent && !confirm('把 NAS 上该语言的全量表（' + items.length + ' 条）按原表位置对齐到当前工作簿？\n' +
        '只改写有差异的单元格，不会删除本地多出的行。')) return null;

    // Group by worksheet, then by target column, so consecutive cells can be
    // written as one range instead of thousands of single-cell calls.
    var byDoc = {};
    items.forEach(function (it) {
      var doc = String(it.doc || '');
      if (!doc || !it.sheet_row || !it.sheet_col) return;
      (byDoc[doc] = byDoc[doc] || []).push(it);
    });
    var stats = { sheets: 0, written: 0, same: 0, kept: 0, relocated: 0,
                  conflict: 0, missingSheets: [], failed: 0, conflicts: [] };
    // One identical-comparison helper for every decision below.
    function same(a, b) {
      return String(a == null ? '' : a).replace(/\r\n?/g, '\n').trim() ===
             String(b == null ? '' : b).replace(/\r\n?/g, '\n').trim();
    }
    Object.keys(byDoc).forEach(function (doc) {
      var sheet = sheetByNameExact(doc);
      if (!sheet) { stats.missingSheets.push(doc); return; }
      stats.sheets += 1;
      var used = sheet.UsedRange;
      if (!used) { stats.missingSheets.push(doc + '（空表）'); return; }
      var grid = toGrid(used.Value2);
      var startRow = Number(used.Row) || 1;
      var startCol = Number(used.Column) || 1;
      var headerAt = detectHeaderEnd(grid);
      var header = headerAt >= 0 ? (grid[headerAt] || []) : [];
      var group = state.perSheetCols[sheet.Name] ||
        { sourceCol: state.settings.sourceCol, targetCol: state.settings.targetCol };
      var width = 0;
      grid.forEach(function (row) { if (row && row.length > width) width = row.length; });
      var srcIdx = group.sourceCol ? colToNumber(group.sourceCol) - startCol : -1;
      var tgtIdx = group.targetCol ? colToNumber(group.targetCol) - startCol : -1;
      if (srcIdx < 0 || tgtIdx < 0 || srcIdx >= width || tgtIdx >= width) {
        var ds = -1, dt = -1;
        header.forEach(function (cell, idx) {
          var t = String(cell == null ? '' : cell).trim();
          if (ds < 0 && /^(source\s*text|source|原文|源文|msgid)$/i.test(t)) ds = idx;
          if (dt < 0 && /^(en|english|译文|target)$/i.test(t) && !/old|旧/i.test(t)) dt = idx;
        });
        if (ds >= 0) srcIdx = ds;
        if (dt >= 0) tgtIdx = dt;
      }
      if (srcIdx < 0 || tgtIdx < 0 || srcIdx >= width) {
        stats.missingSheets.push(doc + '（无法定位原文/译文列）');
        return;
      }
      var srcNum = startCol + srcIdx;
      var tgtNum = startCol + tgtIdx;
      // Identity columns and the column that truly belongs to this language.
      var idCols = identityColumnsDeep(header, startCol, grid);
      var uidNum = idCols.uid, keyNum = idCols.key;
      var langNum = languageColumn(header, startCol, lang);
      var langHits = 0;
      header.forEach(function (cell) { if (headerNamesLang(cell, lang)) langHits += 1; });
      var trustedCol = langNum > 0 ? langNum : 0;
      var scanFrom = headerAt + 1;
      var bySource = {}, byUid = {}, byKey = {}, sourceCount = {};
      for (var r = scanFrom; r < grid.length; r += 1) {
        var srow = cellText(grid, r, srcIdx);
        if (!srow) continue;
        var recRow = {
          row: startRow + r, source: srow,
          target: cellText(grid, r, tgtIdx),
          uid: uidNum > 0 ? cellText(grid, r, uidNum - startCol) : '',
          key: keyNum > 0 ? cellText(grid, r, keyNum - startCol) : ''
        };
        if (!bySource[srow]) bySource[srow] = recRow;
        if (recRow.uid && !byUid[recRow.uid]) byUid[recRow.uid] = recRow;
        if (recRow.key && !byKey[recRow.key]) byKey[recRow.key] = recRow;
        sourceCount[srow] = (sourceCount[srow] || 0) + 1;
      }
      function locate(it) {
        var hit = null;
        if (uidNum > 0 && it.uid) hit = byUid[String(it.uid)] || null;
        if (!hit && keyNum > 0 && it.item_key) hit = byKey[String(it.item_key)] || null;
        if (hit) return { rec: hit, how: 'identity' };
        var srcRows = rowsCarryingSource(it.source);
        var n = srcRows.length;
        if (n === 1) {
          var only = srcRows[0];
          if (uidNum > 0 && it.uid && String(only.uid || '').trim() &&
              String(only.uid) !== String(it.uid)) return { rec: null, how: 'mismatch' };
          if (keyNum > 0 && it.item_key && String(only.key || '').trim() &&
              String(only.key) !== String(it.item_key)) return { rec: null, how: 'mismatch' };
          return { rec: only, how: 'source' };
        }
        return { rec: null, how: n > 1 ? 'ambiguous' : 'missing' };
      }
      function atRow(rowNumber) {
        var idx = rowNumber - startRow;
        if (idx < 0 || idx >= grid.length) return null;
        return {
          source: cellText(grid, idx, srcIdx),
          uid: uidNum > 0 ? cellText(grid, idx, uidNum - startCol) : '',
          key: keyNum > 0 ? cellText(grid, idx, keyNum - startCol) : '',
          target: cellText(grid, idx, tgtIdx)
        };
      }
      for (var ir = scanFrom; ir < grid.length; ir += 1) {
        var irow = grid[ir] || [];
        var anyInRow = false;
        for (var ic = 0; ic < irow.length; ic += 1) {
          if (String(irow[ic] == null ? '' : irow[ic]).trim()) { anyInRow = true; break; }
        }
        if (!anyInRow) continue;
        var irec = {
          row: startRow + ir, source: cellText(grid, ir, srcIdx),
          target: cellText(grid, ir, tgtIdx),
          uid: uidNum > 0 ? cellText(grid, ir, uidNum - startCol) : '',
          key: keyNum > 0 ? cellText(grid, ir, keyNum - startCol) : ''
        };
        if (irec.uid && !byUid[irec.uid]) byUid[irec.uid] = irec;
        if (irec.key && !byKey[irec.key]) byKey[irec.key] = irec;
      }
      function rowsCarryingSource(text) {
        var out = [];
        for (var rr = scanFrom; rr < grid.length; rr += 1) {
          if (rowCarriesSource(grid[rr], srcIdx, text)) {
            out.push({ row: startRow + rr, source: cellText(grid, rr, srcIdx),
                       target: cellText(grid, rr, tgtIdx),
                       uid: uidNum > 0 ? cellText(grid, rr, uidNum - startCol) : '',
                       key: keyNum > 0 ? cellText(grid, rr, keyNum - startCol) : '' });
            if (out.length > 1) break;
          }
        }
        return out;
      }
      var runs = {};
      function queue(col, rowNumber, value) {
        (runs[col] = runs[col] || []).push({ row: rowNumber, value: value });
      }
      byDoc[doc].forEach(function (it) {
        var wantTarget = (it.target == null ? '' : String(it.target));
        var here = atRow(it.sheet_row);
        var columnOk = langHits
          ? headerNamesLang(header[it.sheet_col - startCol], lang)
          : (!tgtNum || it.sheet_col === tgtNum);
        var rowOk = !!here && rowCarriesSource(grid[it.sheet_row - startRow], srcIdx, it.source);
        var identityOk = true;
        if (uidNum > 0 && it.uid) identityOk = String(here ? here.uid : '') === String(it.uid);
        if (identityOk && keyNum > 0 && it.item_key) identityOk = String(here ? here.key : '') === String(it.item_key);
        var writeRow = it.sheet_row, writeCol = it.sheet_col, relocatedHere = false;
        if (!(rowOk && columnOk && identityOk)) {
          // An empty row at the claimed position is a placement; anything else
          // needs one provable match before a single cell may be touched.
          // Rows past the used range are legitimate empty slots too; only a
          // row inside the sheet can be "occupied".
          // Never place a duplicate: if the text already exists somewhere in
          // this sheet the row has to be identified, not appended.
          var emptySlot = columnOk && it.sheet_row >= startRow &&
            rowsCarryingSource(it.source).length === 0 &&
            (!here || !String(here.source || '').trim());
          var identityBlocked = !!(emptySlot && here && uidNum > 0 && it.uid &&
            String(here.uid || '').trim() && String(here.uid) !== String(it.uid));
          if (!(emptySlot && !identityBlocked)) {
            var hit = locate(it);
            if (!hit.rec) {
              stats.conflict += 1;
              var why = hit.how === 'ambiguous' ? '原文在该表出现多次'
                      : (hit.how === 'mismatch' ? '原文同名的行属于其他 UID/Key' : '位置不符且无唯一匹配');
              stats.conflicts.push({ sheet: doc, source: String(it.source || '').slice(0, 24), reason: why });
              return;
            }
            writeRow = hit.rec.row;
            // Keep the item's own language column when its header still looks
            // like a language (多字段工作表里同一语言会出现多次).
            writeCol = headerNamesLang(header[it.sheet_col - startCol], lang)
              ? it.sheet_col : (trustedCol || tgtNum);
            relocatedHere = true;
          }
        }
        var pending = [];
        // Compare against the row we will actually write.
        var local = atRow(writeRow) || {};
        var localTarget = String(local.target == null ? '' : local.target);
        if (relocatedHere && !rowCarriesSource(grid[writeRow - startRow], srcIdx, it.source)) {
          stats.conflict += 1;
          stats.conflicts.push({ sheet: doc, source: String(it.source || '').slice(0, 24),
            reason: '匹配行的原文不一致' });
          return;
        }
        if (!rowOk && !String(local.source || '').trim()) pending.push([srcNum, it.source]);
        var writes = pending;
        if (wantTarget && wantTarget !== localTarget) writes.push([writeCol, wantTarget]);
        if (!writes.length) {
          if (!wantTarget) stats.kept += 1; else stats.same += 1;
          if (relocatedHere) stats.relocated += 1;
          return;
        }
        writes.forEach(function (pair) { queue(pair[0], writeRow, pair[1]); });
        stats.written += 1;
        if (relocatedHere) stats.relocated += 1;
      });
      Object.keys(runs).forEach(function (colKey) {
        var col = Number(colKey);
        var list = runs[colKey].sort(function (a, b) { return a.row - b.row; });
        var i = 0;
        while (i < list.length) {
          var j = i;
          while (j + 1 < list.length && list[j + 1].row === list[j].row + 1) j += 1;
          try {
            var letter = numberToCol(col);
            if (i === j) {
              sheet.Range(letter + list[i].row).Value2 = list[i].value;
            } else {
              var block = [];
              for (var k = i; k <= j; k += 1) block.push([list[k].value]);
              sheet.Range(letter + list[i].row + ':' + letter + list[j].row).Value2 = block;
            }
          } catch (err) { stats.failed += (j - i + 1); }
          i = j + 1;
        }
      });
    });
    if (typeof syncActiveSheet === 'function') syncActiveSheet();
    if (typeof loadEntries === 'function') loadEntries();
    var summary = '整表同步完成：' + stats.sheets + ' 个工作表，改写 ' + stats.written +
      ' 条（其中一致 ' + stats.same + ' 条）' +
      (stats.kept ? '，NAS 无译文保留本地 ' + stats.kept + ' 条' : '') +
      (stats.relocated ? '，位置变动后按唯一匹配重定位 ' + stats.relocated + ' 条' : '') +
      (stats.conflict ? '，冲突跳过 ' + stats.conflict + ' 条' : '') +
      (stats.failed ? '，写入失败 ' + stats.failed + ' 条' : '') +
      (stats.missingSheets.length ? '，本地缺少 ' + stats.missingSheets.length + ' 个工作表' : '') + '。';
    if (stats.conflicts.length) {
      summary += ' 冲突原因：' + stats.conflicts.slice(0, 3).map(function (c) {
        return c.sheet + ' ' + c.source + '（' + c.reason + '）';
      }).join('；') + (stats.conflicts.length > 3 ? ' 等' : '');
    }
    if (hint) hint.textContent = summary;
    if (!silent) showToast(summary);
    return stats;
  }

  function renderNasTasks() {
    var list = $('taskList'), empty = $('taskEmpty'), count = $('taskCount');
    if (!list) return;
    list.textContent = '';
    var tasks = state.nas.tasks || [];
    // Tasks from other projects cannot be located in this workbook, so the list
    // follows the project selected in the NAS panel.
    var otherProjects = 0;
    if (state.nas.pid) {
      var mine = tasks.filter(function (t) { return Number(t.project_id || 0) === Number(state.nas.pid); });
      otherProjects = tasks.length - mine.length;
      tasks = mine;
    }
    if (count) {
      var label = tasks.length
        ? trFormat(tasks.length === 1 ? 'task.countOne' : 'task.count', '{count} 个任务', { count: tasks.length })
        : '';
      count.textContent = label + (otherProjects ? '（另有 ' + otherProjects + ' 个属于其他项目）' : '');
    }
    if (empty) {
      empty.hidden = tasks.length > 0;
      empty.textContent = otherProjects
        ? '当前项目没有任务；另有 ' + otherProjects + ' 个任务属于其他项目，切换 NAS 面板的项目可查看。'
        : tr('task.empty', '暂无分配给你的任务。');
    }
    var statusText = {
      new: tr('status.new', '待译'), draft: tr('status.draft', '草稿'),
      translated: tr('status.translated', '已译'), reviewed: tr('status.reviewed', '已审')
    };
    tasks.forEach(function (task) {
      var card = document.createElement('div');
      var key = taskKey(task);
      var expanded = state.nas.expandedTask === key;
      card.className = 'wps-task-card' + (expanded ? ' expanded' : '');
      card.tabIndex = 0;
      card.setAttribute('role', 'button');
      var head = document.createElement('div');
      head.className = 'wps-task-head';
      var caret = document.createElement('span'); caret.className = 'wps-task-caret'; caret.textContent = expanded ? '▾' : '▸';
      var main = document.createElement('div');
      main.className = 'wps-task-main';
      var name = document.createElement('div'); name.className = 'wps-task-name'; name.textContent = localizedTaskName(task.name) || tr('task.unnamed', '未命名任务');
      var meta = document.createElement('div'); meta.className = 'wps-task-meta';
      meta.textContent = (task.project_name || '') + ' · ' + (task.lang || '') +
        (task.kind === 'segments' ? ' · ' + tr('task.selectedItems', '选中条目') : '') +
        (task.due ? ' · ' + tr('task.due', '截止') + ' ' + task.due : '');
      main.append(name, meta);
      if (task.segment && task.segment.source) {
        var src = document.createElement('div'); src.className = 'wps-task-src';
        src.textContent = tr('task.nextSegment', '下一段：') + task.segment.source; main.append(src);
      }
      var bottom = document.createElement('div'); bottom.className = 'wps-task-bottom';
      var bar = document.createElement('div'); bar.className = 'wps-task-bar';
      var fill = document.createElement('i');
      fill.style.width = (task.total ? Math.round(100 * (task.done || 0) / task.total) : 0) + '%';
      bar.append(fill);
      var pct = document.createElement('span'); pct.className = 'wps-task-pct';
      pct.textContent = (task.done || 0) + '/' + (task.total || 0);
      bottom.append(bar, pct); main.append(bottom);
      var actions = document.createElement('div'); actions.className = 'wps-task-actions';
      var pull = document.createElement('button'); pull.type = 'button'; pull.className = 'wps-task-pull';
      pull.textContent = tr('task.pull', '拉取增量');
      pull.addEventListener('click', function (ev) { ev.stopPropagation(); pullTask(task); });
      var locate = document.createElement('span'); locate.className = 'wps-task-locate';
      locate.textContent = task.segment ? tr('task.locate', '定位') : tr('task.done', '已完成');
      var submit = document.createElement('button'); submit.type = 'button'; submit.className = 'wps-task-submit'; submit.textContent = tr('task.submit', '提交');
      locate.addEventListener('click', function (ev) { ev.stopPropagation(); openNasTask(task); });
      submit.addEventListener('click', function (ev) { ev.stopPropagation(); submitTask(task); });
      actions.append(submit, pull, locate);
      head.append(caret, main, actions);
      card.append(head);
      if (expanded) {
        var totalItems = task.items_total || (task.items ? task.items.length : 0);
        var pages = Math.max(1, Math.ceil(totalItems / TASK_PAGE_SIZE));
        var page = Math.min(Math.max(1, task._page || 1), pages);
        task._page = page;
        var cached = task._pageCache && task._pageCache[page];
        var items = cached || (page === 1 ? (task.items || []).slice(0, TASK_PAGE_SIZE) : []);
        if (!cached && page > 1 && !task._pageLoading) {
          loadTaskPage(task, page);
        }
        if (totalItems > 0) {
          var itemBox = document.createElement('div'); itemBox.className = 'wps-task-items';
          var itemHead = document.createElement('div'); itemHead.className = 'wps-task-items-head';
          itemHead.textContent = tr('task.items', '条目') + ' ' + totalItems;
          itemBox.append(itemHead);
          if (!items.length) {
            var loading = document.createElement('div'); loading.className = 'wps-task-item-loading';
            loading.textContent = task._pageError || tr('task.loadingPage', '加载中…');
            itemBox.append(loading);
          }
          items.forEach(function (seg) {
            var row = document.createElement('button'); row.type = 'button'; row.className = 'wps-task-item';
            var s1 = document.createElement('span'); s1.className = 'wps-task-item-src'; s1.textContent = seg.source || '';
            var s2 = document.createElement('span'); s2.className = 'wps-task-item-tgt';
            s2.textContent = (seg.target || '未翻译') + ' · ' + (statusText[seg.status] || seg.status || '');
            row.append(s1, s2);
            row.addEventListener('click', function (ev) { ev.stopPropagation(); openNasTask(task, seg); });
            itemBox.append(row);
          });
          var pager = document.createElement('div'); pager.className = 'wps-task-pager';
          var prev = document.createElement('button'); prev.type = 'button'; prev.textContent = tr('task.prevPage', '上一页'); prev.disabled = page <= 1;
          var indicator = document.createElement('span'); indicator.textContent = page + '/' + pages;
          var next = document.createElement('button'); next.type = 'button'; next.textContent = tr('task.nextPage', '下一页'); next.disabled = page >= pages;
          prev.addEventListener('click', function (ev) { ev.stopPropagation(); goTaskPage(task, page - 1); });
          next.addEventListener('click', function (ev) { ev.stopPropagation(); goTaskPage(task, page + 1); });
          pager.append(prev, indicator, next);
          card.append(itemBox);
          card.append(pager);
        }
      }
      card.addEventListener('click', function () {
        state.nas.expandedTask = expanded ? null : key;
        renderNasTasks();
      });
      card.addEventListener('keydown', function (ev) {
        if (ev.key === 'Enter' || ev.key === ' ') {
          ev.preventDefault();
          state.nas.expandedTask = expanded ? null : key;
          renderNasTasks();
        }
      });
      list.append(card);

    });
  }

  // Prev/next walk the whole assigned queue (every task of the current
  // project), not just the task that happens to be open.
  async function buildTaskQueue() {
    var tasks = state.nas.tasks || [];
    if (state.nas.pid) {
      tasks = tasks.filter(function (t) { return Number(t.project_id || 0) === Number(state.nas.pid); });
    }
    if (state.nas.queue && state.nas.queue.length && state.nas.queueFor === state.nas.pid) {
      return state.nas.queue;
    }
    var queue = [];
    for (var i = 0; i < tasks.length; i += 1) {
      var task = tasks[i];
      var items = (task.items || []).slice();
      if (Number(task.total || 0) > items.length) {
        try { items = await fetchAllTaskItems(task); } catch (err) { /* keep the page we have */ }
      }
      items.forEach(function (item) { queue.push({ task: task, item: item }); });
    }
    state.nas.queue = queue;
    state.nas.queueFor = state.nas.pid;
    state.nas.queueIndex = -1;
    return queue;
  }

  async function navigateTaskItem(delta) {
    var hint = $('taskHint');
    var queue = await buildTaskQueue();
    if (!queue.length) { if (hint) hint.textContent = '当前项目没有可处理的条目。'; return; }
    var current = Number(state.nas.queueIndex);
    if (!(current >= 0 && current < queue.length)) {
      var entry = currentEntry();
      current = -1;
      for (var i = 0; i < queue.length; i += 1) {
        if (taskItemMatches(queue[i].item, entry)) { current = i; break; }
      }
      if (current < 0) {
        current = (delta > 0 ? -1 : queue.length);
      }
    }
    var next = current + delta;
    if (next < 0) { if (hint) hint.textContent = '已经是第一条。'; return; }
    if (next >= queue.length) { if (hint) hint.textContent = '已经是最后一条。'; return; }
    var pick = queue[next];
    await openNasTask(pick.task, pick.item);
    state.nas.queueIndex = next;
    if (hint) {
      hint.textContent = '第 ' + (next + 1) + ' / ' + queue.length + ' 条 · ' +
        (pick.task.doc || '') + ' · 第 ' + (pick.item.sheet_row || '?') + ' 行';
    }
    renderActiveTask();
  }

  function taskItemMatches(item, entry) {
    if (!item || !entry) return false;
    if (String(item.source || '') !== String(entry.source || '')) return false;
    var row = Number(item.sheet_row || 0);
    return !row || !entry.row || row === Number(entry.row);
  }

  function taskItemIndexFor(items, entry) {
    if (!entry) return -1;
    for (var i = 0; i < items.length; i += 1) {
      var it = items[i];
      if (Number(it.sheet_row || 0) === Number(entry.row) &&
          String(it.source || '') === String(entry.source || '')) return i;
      if (it.id && entry.id && Number(it.id) === Number(entry.id)) return i;
    }
    for (var j = 0; j < items.length; j += 1) {
      if (String(items[j].source || '') === String(entry.source || '')) return j;
    }
    return -1;
  }

  // The pane HTML may be cached by the host, so the task navigation is also
  // installed from script. Running twice is harmless.
  function ensureTaskNavButtons() {
    var actions = document.querySelector('#taskContext .task-context-actions');
    if (!actions || document.getElementById('btnTaskPrev')) return;
    var prev = document.createElement('button');
    prev.className = 'act ghost mini';
    prev.id = 'btnTaskPrev';
    prev.type = 'button';
    prev.title = '在当前任务分配到的条目里跳到上一条';
    prev.textContent = '上一条';
    prev.addEventListener('click', function () { navigateTaskItem(-1); });
    var pos = document.createElement('span');
    pos.className = 'count';
    pos.id = 'taskItemPos';
    var next = document.createElement('button');
    next.className = 'act ghost mini';
    next.id = 'btnTaskNext';
    next.type = 'button';
    next.title = '在当前任务分配到的条目里跳到下一条';
    next.textContent = '下一条';
    next.addEventListener('click', function () { navigateTaskItem(1); });
    var first = actions.firstChild;
    actions.insertBefore(prev, first);
    actions.insertBefore(pos, first);
    actions.insertBefore(next, first);
    if (state.nas.activeTask) renderActiveTask();
  }

  function renderActiveTask() {
    var box = $('taskContext'), task = state.nas.activeTask;
    if (!box) return;
    if (!task) { box.hidden = true; return; }
    box.hidden = false;
    ensureTaskNavButtons();
    if ($('taskContextName')) $('taskContextName').textContent = task.name || '任务';
    if ($('taskContextMeta')) {
      $('taskContextMeta').textContent = (task.project_name || '') + ' · ' + (task.lang || '') +
        ' · ' + (task.done || 0) + '/' + (task.total || 0);
    }
    if ($('taskItemPos')) {
      var total = (state.nas.queue || []).length;
      var pos = Number(state.nas.queueIndex);
      $('taskItemPos').textContent = total
        ? ((pos >= 0 && pos < total ? pos + 1 : 0) + ' / ' + total)
        : '';
    }
  }

  // One column-resolution path for 拉取 and 定位: saved mapping, header, then
  // the task's own source strings.
  function resolveSheetColumns(sheet, grid, headerAt, startCol, task) {
    var width = 0;
    grid.forEach(function (row) { if (row && row.length > width) width = row.length; });
    var header = headerAt >= 0 ? (grid[headerAt] || []) : [];
    var group = state.perSheetCols[sheet.Name] ||
      { sourceCol: state.settings.sourceCol, targetCol: state.settings.targetCol };
    var srcIdx = group.sourceCol ? colToNumber(group.sourceCol) - startCol : -1;
    var tgtIdx = group.targetCol ? colToNumber(group.targetCol) - startCol : -1;
    var usable = srcIdx >= 0 && tgtIdx >= 0 && srcIdx < width && tgtIdx < width &&
      group.sourceCol !== group.targetCol;
    if (usable) return { srcIdx: srcIdx, tgtIdx: tgtIdx, sourceCol: group.sourceCol,
                         targetCol: group.targetCol, scanFrom: headerAt + 1 };
    var ds = -1, dt = -1;
    header.forEach(function (cell, idx) {
      var t = String(cell == null ? '' : cell).trim();
      if (ds < 0 && /^(source\s*text|source|原文|源文|msgid)$/i.test(t)) ds = idx;
      if (dt < 0 && /^(en|english|译文|target)$/i.test(t) && !/old|旧/i.test(t)) dt = idx;
    });
    if (ds >= 0 && dt >= 0 && ds !== dt) {
      return { srcIdx: ds, tgtIdx: dt, sourceCol: numberToCol(startCol + ds),
               targetCol: numberToCol(startCol + dt), scanFrom: headerAt + 1 };
    }
    var byData = detectColumnsFromItems(grid, headerAt, startCol, task);
    if (!byData) return null;
    state.perSheetCols[sheet.Name] = { sourceCol: numberToCol(byData.src),
                                       targetCol: numberToCol(byData.tgt) };
    var scan = headerAt + 1;
    if (byData.firstRow >= 0 && byData.firstRow < scan) scan = byData.firstRow;
    return { srcIdx: byData.src - startCol, tgtIdx: byData.tgt - startCol,
             sourceCol: numberToCol(byData.src), targetCol: numberToCol(byData.tgt),
             scanFrom: scan };
  }

  function findTaskEntry(task, source, wantedTarget, uid, itemKey) {
    var sheet = task.doc ? sheetByNameExact(task.doc) : currentSheet();
    if (!sheet) return null;
    var used = sheet.UsedRange;
    if (!used) return null;
    var grid = toGrid(used.Value2);
    if (!grid.length) return null;
    var startRow = Number(used.Row) || 1;
    var startCol = Number(used.Column) || 1;
    var headerAt = detectHeaderEnd(grid);
    var header = headerAt >= 0 ? (grid[headerAt] || []) : [];
    var uidCol = -1, keyCol = -1;
    header.forEach(function (cell, idx) {
      var t = String(cell == null ? '' : cell).trim().toLowerCase().replace(/[\s_()（）-]/g, '');
      if (uidCol < 0 && (t === 'uid' || t === 'uuid' || t === '唯一id' || t === '唯一标识')) uidCol = idx;
      if (keyCol < 0 && (t === 'key' || t === 'itemkey' || t === '完整key' || t === '业务key')) keyCol = idx;
    });
    var cols = resolveSheetColumns(sheet, grid, headerAt, startCol, task);
    if (!cols) return null;
    var srcIdx = cols.srcIdx, tgtIdx = cols.tgtIdx, group = cols;
    var needle = String(source || '').trim();
    if (!needle) return null;
    var first = null, bySource = null;
    for (var r = cols.scanFrom; r < grid.length; r += 1) {
      var rowUid = uidCol > -1 ? cellText(grid, r, uidCol) : '';
      var rowKey = keyCol > -1 ? cellText(grid, r, keyCol) : '';
      var rowSource = cellText(grid, r, srcIdx);
      var candidate = {
        row: startRow + r, sheet: sheet.Name, group: 0,
        sourceCol: group.sourceCol, targetCol: group.targetCol,
        source: rowSource, target: cellText(grid, r, tgtIdx),
        missingTarget: false, blocked: false
      };
      if (uid && rowUid && rowUid === String(uid)) return candidate;
      if (itemKey && rowKey && rowKey === String(itemKey)) return candidate;
      if (rowSource !== needle) continue;
      if (!bySource) bySource = candidate;
      if (wantedTarget != null && String(candidate.target || '') === String(wantedTarget || '')) first = candidate;
    }
    return first || bySource;
  }

  async function openNasTask(task, segment) {
    var hint = $('taskHint');
    var targetSeg = segment || (task && task.segment);
    if (!task || !targetSeg) {
      if (hint) hint.textContent = '这个任务已经全部完成。';
      return;
    }
    if (hint) hint.textContent = '正在打开任务…';
    state.nas.queueIndex = -1;
    try {
      state.nas.pid = Number(task.project_id) || state.nas.pid;
      state.nas.lang = task.lang || state.nas.lang;
      var matchSeg = segment || (task.items && task.items[0]) || targetSeg;
      if (task.items && task.items.length) {
        var seedIdx = task.items.indexOf(matchSeg);
        state.nas.taskIndex = seedIdx >= 0 ? seedIdx : 0;
      }
      var entry = findTaskEntry(task, targetSeg.source, targetSeg.target,
        matchSeg.uid || '', matchSeg.item_key || '');
      state.nas.activeTask = task;
      renderActiveTask();
      if (entry) {
        // Do not scan the whole workbook or reload the NAS project just to
        // open one task. The task context keeps the editor scoped to this row.
        state.taskFastEntry = entry;
        state.sheetName = entry.sheet;
        // Move the WPS cursor to the task row; switching tabs alone is not a
        // correct "定位".
        var taskSheet = sheetByName(entry.sheet);
        if (taskSheet) {
          try { if (taskSheet.Activate) taskSheet.Activate(); } catch (errAct) { /* already active */ }
          revealCell(taskSheet, (entry.sourceCol || state.settings.sourceCol) + entry.row);
        }
        showTab('translate');
      }
      if (!entry) {
        var missingDoc = task.doc && !sheetByName(task.doc);
        if (missingDoc) {
          var book = sheetApp() && sheetApp().ActiveWorkbook;
          hint.textContent = '当前工作簿「' + (book && book.Name ? book.Name : '未命名') +
            '」没有工作表「' + task.doc + '」。这个任务属于「' + (task.project_name || '其他项目') +
            '」，请先打开对应项目的表格再点任务。';
        } else {
          var book2 = sheetApp() && sheetApp().ActiveWorkbook;
          hint.textContent = '在「' + (task.doc || '当前工作表') + '」里找不到原文「' +
            String(targetSeg.source || '').slice(0, 40) + '」。该任务属于「' +
            (task.project_name || '未知项目') + ' · ' + (task.lang || '') + '」。' +
            '请确认打开的是这个项目的工作簿；如果表结构特殊，先点「拉取增量」让它按原文定位并记住列。';
        }
      } else {
        hint.textContent = '已打开任务：' + (task.name || '任务') + ' · 翻译页已载入当前条目';
      }
    } catch (err) {
      if (hint) hint.textContent = '打开任务失败：' + err.message;
    }
  }

  function nasTermProjectsFromTasks(tasks) {
    var seen = {}, projects = [];
    (tasks || []).forEach(function (task) {
      var pid = Number(task.project_id || 0);
      if (!pid || seen[pid]) return;
      seen[pid] = true;
      projects.push({ id: pid, name: task.project_name || ('项目 ' + pid), lang: task.lang || '' });
    });
    return projects;
  }

  function renderNasTermProject() {
    var field = $('termProjectField'), sel = $('termProject'), hint = $('termSyncState');
    if (!field || !sel) return;
    var projects = state.nas.assignedProjects || [];
    if (!state.nas.token || !projects.length) {
      field.hidden = true;
      return;
    }
    field.hidden = false;
    var current = state.nas.termProject || '';
    sel.textContent = '';
    projects.forEach(function (project) {
      var base = state.nas.termbases[String(project.id)];
      var option = document.createElement('option');
      option.value = String(project.id);
      var n = base ? base.terms.length : 0;
      option.textContent = project.name + ' · ' + n + ' ' + (n === 1 ? tr('term.itemOne', '条') : tr('term.items', '条'));
      option.selected = String(project.id) === current;
      sel.appendChild(option);
    });
    if (!current || !projects.some(function (p) { return String(p.id) === current; })) {
      current = String(projects[0].id);
      sel.value = current;
    }
    if (hint) {
      var total = projects.reduce(function (n, p) {
        var base = state.nas.termbases[String(p.id)];
        return n + (base ? base.terms.length : 0);
      }, 0);
      hint.textContent = state.nas.termbasesLoading
        ? tr('term.syncLoading', '正在同步全部术语表…')
        : trFormat('term.syncSummary', '已同步 {projects} 个项目 · {terms} 条术语', {
          projects: projects.length, terms: total
        });
    }
  }

  async function loadNasTermbase(project, force) {
    var pid = String(project.id);
    var cached = cacheEntry(pid);
    var serverVersion = null;
    try {
      var v = await nasFetch('/api/terms/version?project_id=' + encodeURIComponent(pid));
      serverVersion = Number(v.version || 0);
    } catch (err) { /* older server or offline: fall through */ }
    if (!force && cached && cacheIsFresh(cached) &&
        (serverVersion === null || Number(cached.version || 0) === serverVersion)) {
      state.nas.termsCache[project.id] = cached.terms;
      state.nas.termbases[pid] = {
        id: project.id,
        name: project.name || cached.name || ('项目 ' + project.id),
        terms: cached.terms.slice(),
        loadedAt: cached.fetchedAt,
        version: cached.version || 0,
        cached: true
      };
      return true;
    }
    var data = await nasFetch('/api/terms?project_id=' + encodeURIComponent(pid));
    var rows = data.terms || [];
    state.nas.termsCache[project.id] = rows;
    var terms = rows.map(function (t) {
      return {
        zh: t.source || '',
        en: t.target || '',
        status: '',
        lang: state.settings.targetLang || 'en',
        note: window.TideEngine.termNote(t)
      };
    }).filter(function (t) { return t.zh || t.en; });
    var version = data.version != null ? Number(data.version) : (serverVersion || 0);
    cacheProjectTerms(project, terms, version);
    state.nas.termbases[pid] = {
      id: project.id,
      name: project.name,
      terms: terms,
      loadedAt: new Date().toISOString(),
      version: version
    };
    return true;
  }

  async function syncNasTermbases() {
    if (!state.nas.token || state.nas.termbasesLoading) return;
    var projects = [];
    try {
      var data = await nasFetch('/api/projects');
      state.nas.projects = data.projects || [];
      projects = state.nas.projects.map(function (project) {
        return { id: project.id, name: project.name, lang: project.target_lang || '' };
      });
    } catch (err) {
      projects = (state.nas.assignedProjects || []).slice();
    }
    if (!projects.length) {
      state.nas.assignedProjects = [];
      renderNasTermProject();
      return;
    }
    state.nas.assignedProjects = projects;
    state.nas.termbasesLoading = true;
    renderNasTermProject();
    var failed = [];
    await Promise.all(projects.map(function (project) {
      return loadNasTermbase(project).catch(function () { failed.push(project.name); });
    }));
    state.nas.termbasesLoading = false;
    renderNasTermProject();
    if (failed.length && $('termSyncState')) {
      $('termSyncState').textContent += ' · ' + failed.length + ' 个项目同步失败';
    }
    var preferred = state.nas.termProject;
    if (!preferred || !projects.some(function (p) { return String(p.id) === preferred; })) {
      try { preferred = window.localStorage.getItem('tide.nasTermProject'); } catch (err) { preferred = null; }
    }
    if (!preferred || !projects.some(function (p) { return String(p.id) === preferred; })) {
      preferred = String(projects[0].id);
    }
    selectNasTermbase(preferred);
  }

  function selectNasTermbase(pid) {
    var base = state.nas.termbases[String(pid)];
    if (!base) return;
    if (state.preNasTerms === null) {
      state.preNasTerms = (state.terms || []).slice();
      state.preNasMeta = state.termsMeta;
    }
    state.nas.termProject = String(pid);
    var cache = readNasTermCache();
    if (cache && cache.projects && cache.projects[String(pid)]) {
      cache.activeProject = String(pid);
      saveNasTermCache(cache);
      state.nas.cacheProject = String(pid);
    }
    try { window.localStorage.setItem('tide.nasTermProject', String(pid)); } catch (err) { /* ignore */ }
    setTerms(base.terms, {
      projectId: base.id,
      source: 'NAS · ' + base.name,
      count: base.terms.length
    });
    renderNasTermProject();
    renderTermSource();
    renderTerms();
    renderLocalTermField();
  }

  function clearNasTermbases() {
    state.nas.termbases = {};
    state.nas.assignedProjects = [];
    state.nas.termProject = null;
    state.nas.termsCache = {};
    var field = $('termProjectField');
    if (field) field.hidden = true;
    // Offline default: cached NAS glossary. The local glossary remains
    // available only through the explicit source switch.
    if (currentTermMode() === 'local' && state.preNasTerms !== null) {
      setTerms(state.preNasTerms, state.preNasMeta);
    } else if (!applyCachedNasTerms() && state.preNasTerms !== null) {
      setTerms(state.preNasTerms, state.preNasMeta);
    }
    renderTermSource();
    renderTerms();
    renderLocalTermField();
  }

  function renderNasRows() {
    var table = $('nasTable');
    var body = table.tBodies[0];
    body.textContent = '';
    var items = state.nas.items || [];
    table.hidden = items.length === 0;
    items.forEach(function (item) {
      var tr = document.createElement('tr');
      tr.title = '点击定位到 WPS 表格';
      var c0 = document.createElement('td'); c0.textContent = item.source; tr.appendChild(c0);
      var c1 = document.createElement('td'); c1.textContent = item.target || ''; tr.appendChild(c1);
      var c2 = document.createElement('td'); c2.textContent = item.status; tr.appendChild(c2);
      tr.addEventListener('click', function () {
        nasLocate(item.source, item.target);
        loadNasTerms(state.nas.pid, item.source);
      });
      body.appendChild(tr);
    });
    var start = state.nas.offset + 1;
    var end = state.nas.offset + items.length;
    $('nasPage').textContent = items.length ? (start + '–' + end + ' / ' + state.nas.total) : ('共 ' + state.nas.total + ' 条');
    $('btnNasPrev').disabled = state.nas.offset <= 0;
    $('btnNasNext').disabled = state.nas.offset + 50 >= state.nas.total;
  }

  function nasLocate(text, target) {
    var app = sheetApp();
    if (!app) { $('nasHint').textContent = '未连接 WPS 工作簿。'; return false; }
    var book = app.ActiveWorkbook;
    var sheets = book && book.Worksheets;
    if (!sheets) { $('nasHint').textContent = '没有打开的工作簿。'; return false; }
    var count = 0;
    try { count = sheets.Count; } catch (err) { count = 0; }
    var needle = String(text || '').trim();
    var wanted = String(target || '').trim();
    var fallback = null;
    for (var i = 1; i <= count; i += 1) {
      var sheet = null;
      try { sheet = sheets.Item(i); } catch (err) { continue; }
      var used = null;
      try { used = sheet.UsedRange; } catch (err2) { continue; }
      if (!used) continue;
      var grid = toGrid(used.Value2);
      var startRow = Number(used.Row) || 1;
      var startCol = Number(used.Column) || 1;
      for (var r = 0; r < grid.length; r += 1) {
        for (var c = 0; c < grid[r].length; c += 1) {
          if (String(cellText(grid, r, c)).trim() !== needle) continue;
          var address = numberToCol(startCol + c) + (startRow + r);
          var targetHit = false;
          if (wanted) {
            for (var tc = 0; tc < grid[r].length; tc += 1) {
              if (String(cellText(grid, r, tc)).trim() === wanted) { targetHit = true; break; }
            }
          }
          if (!wanted || targetHit) {
            var ok = revealCell(sheet, address);
            $('nasHint').textContent = ok
              ? ('已精确定位 ' + sheet.Name + '!' + address)
              : ('定位失败：' + sheet.Name + '!' + address);
            return ok;
          }
          if (!fallback) fallback = { sheet: sheet, address: address };
        }
      }
    }
    if (fallback) {
      var fallbackOk = revealCell(fallback.sheet, fallback.address);
      $('nasHint').textContent = fallbackOk
        ? ('已按原文定位 ' + fallback.sheet.Name + '!' + fallback.address + '（译文未匹配）')
        : ('定位失败：' + fallback.sheet.Name + '!' + fallback.address);
      return fallbackOk;
    }
    $('nasHint').textContent = '当前工作簿未找到该原文。';
    return false;
  }

  function isSourceHeaderText(text) {
    return isSourceHeader(text);
  }

  function collectSheetSegments(sheet) {
    var used;
    try { used = sheet.UsedRange; } catch (err) { return []; }
    if (!used) return [];
    var grid;
    try { grid = toGrid(used.Value2); } catch (err) { return []; }
    if (!grid.length) return [];
    var startRow = Number(used.Row) || 1;
    var startCol = Number(used.Column) || 1;
    var saved = state.perSheetCols[sheet.Name];
    var groups = (saved && saved.manual && saved.sourceCol && saved.targetCol)
      ? [saved]
      : detectColumnGroups(grid, startCol);
    if (!groups || !groups.length) {
      var detected = detectColumns(grid, startCol);
      groups = detected ? [detected] : [{ sourceCol: state.settings.sourceCol, targetCol: state.settings.targetCol }];
    }
    var rows = [];
    groups.forEach(function (group) {
      var srcIdx = colToNumber(group.sourceCol) - startCol;
      var tgtIdx = colToNumber(group.targetCol) - startCol;
      if (srcIdx < 0 || tgtIdx < 0 || srcIdx === tgtIdx) return;
      var headerAt = -1;
      for (var r = 0; r < Math.min(12, grid.length); r += 1) {
        if (isSourceHeaderText(cellText(grid, r, srcIdx)) && isTargetHeader(cellText(grid, r, tgtIdx))) {
          headerAt = r;
          break;
        }
      }
      // No header row means the layout is not understood. Returning nothing is
      // safe; guessing made the header row itself look like a translation.
      if (headerAt < 0) return [];
      var first = headerAt + 1;
      // This export labels the source column "Source Text (old)" and leaves it
      // empty; the source text sits in the next column (the field-description
      // column). Adopt the first populated column before the target when the
      // labelled one carries no data, otherwise the push is silently empty.
      if (headerAt >= 0 && !columnHasData(grid, first, srcIdx)) {
        for (var alt = srcIdx + 1; alt < tgtIdx && alt <= srcIdx + 2; alt += 1) {
          if (columnHasData(grid, first, alt)) { srcIdx = alt; break; }
        }
      }
      // Carry the row's identity (导出标记 / 标记字段) with the text. Without it
      // the server can only match by source text, and 71.9% of this project's
      // rows sit in duplicate (doc, source) groups — those would come back as
      // conflicts instead of being written.
      var headerRow = headerAt >= 0 ? (grid[headerAt] || []) : [];
      var idCols = identityColumnsDeep(headerRow, startCol, grid);
      for (var row = first; row < grid.length; row += 1) {
        var source = String(cellText(grid, row, srcIdx) || '').trim();
        var target = String(cellText(grid, row, tgtIdx) || '').trim();
        if (!source || !target) continue;
        var rec = { source: source, target: target };
        if (idCols.uid > 0) {
          var uidVal = String(cellText(grid, row, idCols.uid - startCol) || '').trim();
          if (uidVal) rec.uid = uidVal;
        }
        if (idCols.key > 0) {
          var keyVal = String(cellText(grid, row, idCols.key - startCol) || '').trim();
          // In this export the 标记字段 row label lives in column A, so the key
          // detector lands on the uid column. Sending the same value twice would
          // make the server match item_key against a uid.
          if (keyVal && keyVal !== (rec.uid || '')) rec.key = keyVal;
        }
        rows.push(rec);
      }
    });
    return rows;
  }

  function collectWorkbookSegments(wb) {
    var out = [];
    var sheets = wb && wb.Worksheets;
    var count = 0;
    try { count = sheets ? sheets.Count : 0; } catch (err) { count = 0; }
    for (var i = 1; i <= count; i += 1) {
      var sheet;
      try { sheet = sheets.Item(i); } catch (err) { continue; }
      if (!sheet) continue;
      var rows = collectSheetSegments(sheet);
      if (rows.length) out.push({ name: sheet.Name, rows: rows });
    }
    return out;
  }

  async function syncWorkbookToNas(wb) {
    if (state.nas.syncing) return { ok: false, error: '正在同步，请稍后再试' };
    var hint = $('nasSyncState');
    if (!state.nas.token || !state.nas.pid) {
      if (hint) hint.textContent = '保存已完成；未登录 NAS 或未选择项目，未同步修改。';
      return { ok: false, error: '未登录 NAS 或未选择项目' };
    }
    state.nas.syncing = true;
    if (hint) hint.textContent = '保存后正在同步修改…';
    try {
      var sheets = collectWorkbookSegments(wb);
      var inspected = sheets.reduce(function (n, sh) { return n + sh.rows.length; }, 0);
      if (!inspected) {
        if (hint) hint.textContent = '保存完成：没有可同步的非空译文。';
        return { ok: true, changed: 0, inspected: 0 };
      }
      var data = await nasFetch('/api/wps/sync', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          project_id: state.nas.pid,
          lang: state.nas.lang,
          workbook: wb && wb.Name ? wb.Name : '',
          sheets: sheets
        })
      });
      if (hint) {
        hint.textContent = data.changed
          ? ('已同步 ' + data.changed + ' 处修改到 NAS')
          : '保存完成：没有需要同步的修改。';
      }
      return { ok: true, changed: data.changed || 0, inspected: inspected, data: data };
    } catch (err) {
      if (hint) hint.textContent = '保存同步失败：' + err.message;
      return { ok: false, error: err.message };
    } finally {
      state.nas.syncing = false;
    }
  }

  function installSaveSync() {
    try {
      if (typeof wps === 'undefined' || !wps || !wps.ApiEvent || typeof wps.ApiEvent.AddApiEventListener !== 'function') return;
      wps.ApiEvent.AddApiEventListener('WorkbookBeforeSave', function (wb) {
        syncWorkbookToNas(wb);
      });
    } catch (err) { /* WPS build without the event API */ }
  }

  function startJumpWatch() {
    if (state.nas.jumpStarted) return;
    state.nas.jumpStarted = true;
    jumpStreamLoop();
  }

  async function jumpStreamLoop() {
    var failures = 0;
    while (true) {
      if (!state.nas.token) {
        await new Promise(function (resolve) { window.setTimeout(resolve, 1000); });
        continue;
      }
      try {
        var controller = new AbortController();
        state.nas.jumpAbort = controller;
        var response = await fetch(nasURL('/api/jump/stream'), {
          headers: nasHeaders(), cache: 'no-store', signal: controller.signal
        });
        if (!response.ok || !response.body || !response.body.getReader) throw new Error('stream unavailable');
        failures = 0;
        var reader = response.body.getReader();
        var decoder = new TextDecoder();
        var buffer = '';
        while (true) {
          var chunk = await reader.read();
          if (chunk.done) break;
          buffer += decoder.decode(chunk.value, { stream: true });
          var blocks = buffer.split('\n\n');
          buffer = blocks.pop() || '';
          for (var i = 0; i < blocks.length; i += 1) {
            var line = blocks[i].split('\n').find(function (x) { return x.indexOf('data:') === 0; });
            if (!line) continue;
            try {
              var data = JSON.parse(line.slice(5).trim());
              var jumps = data.jumps || [];
              if (jumps.length && !state.nas.jumpBusy) {
                state.nas.jumpBusy = true;
                await applyJump(jumps[jumps.length - 1]);
                state.nas.jumpBusy = false;
              }
            } catch (err) { /* malformed event */ }
          }
        }
      } catch (err) {
        failures += 1;
        state.nas.jumpAbort = null;
        await new Promise(function (resolve) { window.setTimeout(resolve, failures > 2 ? 4000 : 1200); });
        if (failures > 2) await pollJump();
      }
    }
  }

  async function pollJump() {
    if (!state.nas.token || state.nas.jumpBusy) return;
    try {
      var data = await nasFetch('/api/jump/pending');
      var jumps = data.jumps || [];
      if (jumps.length) {
        state.nas.jumpBusy = true;
        await applyJump(jumps[jumps.length - 1]);
      }
    } catch (err) { /* offline or logged out */ }
    finally { state.nas.jumpBusy = false; }
  }

  async function applyJump(j) {
    showTab('nas');
    state.nas.pid = j.project_id;
    state.nas.lang = j.lang || '';
    state.nas.q = j.source || '';
    if (!state.nas.loaded) await nasConnect();
    if ($('nasProject')) $('nasProject').value = String(j.project_id);
    if ($('nasLang')) $('nasLang').value = j.lang || '';
    await nasLoadPage(0);
    showTab('nas');
    nasLocate(j.source);
    loadNasTerms(j.project_id, j.source);
    $('nasStatus').textContent = '来自 OA：' + j.project_name + ' · ' + (j.job_name || '任务');
  }

  function renderNas() {
    renderNasServer();
    renderNasAuthUI();
    if (!state.nas.loaded && !state.nas.token) {
      $('nasStatus').textContent = '使用 NAS 账号登录后加载项目。';
      return;
    }
    if (!state.nas.loaded && state.nas.token) { nasConnect(); return; }
    if (state.nas.projects.length) {
      nasFillSelect($('nasProject'), state.nas.projects.map(function (p) { return String(p.id); }),
        state.nas.pid ? String(state.nas.pid) : null,
        function (id) { var p = state.nas.projects.find(function (x) { return String(x.id) === id; }); return p ? p.name : id; });
      nasFillSelect($('nasLang'), state.nas.langs, state.nas.lang);
    }
    renderNasRows();
  }

  function showTab(name) {
    if (name === 'project' && !PROJECT_TAB_ENABLED) name = 'matches';
    var buttons = $('tabs').querySelectorAll('button');
    for (var i = 0; i < buttons.length; i += 1) buttons[i].classList.toggle('on', buttons[i].dataset.tab === name);
    if ($('topNas')) $('topNas').classList.toggle('on', name === 'nas');
    ['tasks', 'matches', 'translate', 'keys', 'free', 'find', 'review', 'versions', 'tm', 'grid', 'project', 'nas', 'terms', 'history', 'sync', 'settings'].forEach(function (tab) {
      $('panel-' + tab).hidden = tab !== name;
    });
    if (state.lastTab && state.lastTab !== name) state.prevTab = state.lastTab;
    state.lastTab = name;
    writeJSON(K.lastTab, name);
    updateTabScroll();
    updateMainScroll();
    var activeTab = $('tabs').querySelector('button.on');
    if (activeTab && activeTab.scrollIntoView) {
      try { activeTab.scrollIntoView({ inline: 'nearest', block: 'nearest' }); } catch (err) { /* older engine */ }
    }
    if (name === 'tasks') loadNasTasks();
    if (name === 'translate') {
      if (state.taskFastEntry) {
        state.entries = [state.taskFastEntry];
        state.cursor = 0;
        state.taskFastEntry = null;
        renderEntry();
      } else {
        loadEntries(); renderEntry(); applyPendingTranslateFocus();
      }
    }
    if (name === 'free') { if (!state.memory.length) loadEntries(); renderFree(); }
    if (name === 'find') renderFind();
    if (name === 'history') { renderLock(); renderHistory(); }
    if (name === 'terms') {
      syncTermColumns();
      renderNasTermProject();
      renderTerms();
      if (state.nas.token && !state.nas.assignedProjects.length) loadNasTasks();
      if (state.nas.token) syncNasTermbases();
    }
    if (name === 'review') renderReview();
    if (name === 'versions') renderVersionsTab();
    if (name === 'tm') renderTM();
    if (name === 'grid') renderGrid();
    if (name === 'project') renderProject();
    if (name === 'keys') { $('keyQuery').focus(); }
    if (name === 'sync') refreshHelper();
    if (name === 'nas') renderNas();
  }

  function refreshHelper() {
    fetch(HELPER + '/status').then(function (response) {
      return response.json();
    }).then(function (data) {
      state.helper = data;
      $('syncStatus').textContent = '助手在线 · 口令' + (data.password_set ? '已设' : '未设') +
        ' · 令牌' + (data.token_set ? '已备' : '缺失');
      $('btnPush').disabled = !data.password_set;
    }).catch(function () {
      state.helper = { ok: false };
      $('syncStatus').textContent = tr('sync.helperOff', '助手未运行。在 sync/ 目录执行 python3 helper.py serve。');
      $('btnPush').disabled = true;
    });
  }

  async function pushTerms() {
    var password = $('syncPass').value;
    if (!password) { $('syncStatus').textContent = '请先输入口令。'; return; }
    if (!state.terms.length) { $('syncStatus').textContent = '没有可上传的术语表。'; return; }
    $('syncStatus').textContent = '上传中…';
    try {
      var response = await fetch(HELPER + '/push', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json', 'X-Tide-Password': password },
        body: JSON.stringify({
          terms: state.terms,
          repo: $('syncRepo').value.trim(),
          branch: $('syncBranch').value.trim() || 'main'
        })
      });
      var data = await response.json();
      $('syncStatus').textContent = response.ok
        ? '已上传 ' + data.count + ' 条术语，提交 ' + String(data.commit || '').slice(0, 8)
        : '失败：' + (data.error || response.status);
    } catch (err) {
      $('syncStatus').textContent = '无法连接本机助手：' + err.message;
    }
  }

  function bind() {
    $('tabs').addEventListener('click', function (event) {
      var tab = event.target && event.target.closest ? event.target.closest('button[data-tab]') : null;
      if (tab) showTab(tab.dataset.tab);
    });
    $('btnBack').addEventListener('click', function () {
      var target = state.prevTab;
      if (target && target !== state.lastTab) showTab(target);
      else showTab('matches');
    });
    $('btnScan').addEventListener('click', scan);
    $('btnSave').addEventListener('click', function () {
      state.settings = {
        sourceCol: $('colSource').value.toUpperCase() || 'C',
        targetCol: $('colTarget').value.toUpperCase() || 'F',
        oldCol: ($('colOld') && $('colOld').value.toUpperCase()) || 'E',
        targetLang: ($('targetLang') && $('targetLang').value) || state.settings.targetLang || 'en'
      };
      writeJSON(K.settings, state.settings);
      saveColumnsToProfile();
      writeJSON(K.repo, $('syncRepo').value);
      writeJSON(K.branch, $('syncBranch').value);
      $('settingsStatus').textContent = '已保存到本机。';
    });
    if ($('btnTermFile')) $('btnTermFile').addEventListener('click', function () { $('termFile').click(); });
    $('termFile').addEventListener('change', function (event) {
      var file = event.target.files && event.target.files[0];
      if (!file) return;
      if ($('termFileName')) $('termFileName').textContent = trFormat('file.selected', '已选择：{name}', { name: file.name });
      event.target.value = '';
      if (state.nas && (state.nas.token || state.nas.termProject)) {
        $('settingsStatus').textContent = 'NAS 术语库优先，断开 NAS 后再导入本地术语。';
        return;
      }
      importLocalTermsFile(file, function (terms, meta, err) {
        if (err) { $('settingsStatus').textContent = '导入失败：' + err.message; return; }
        $('settingsStatus').textContent = '已导入并保存到本机：' + terms.length + ' 条（' + file.name + '）。';
      });
    });
    if ($('btnImportLocalTerm')) {
      $('btnImportLocalTerm').addEventListener('click', function () {
        if (state.nas && (state.nas.token || state.nas.termProject)) {
          showToast('NAS 术语库优先，请断开 NAS 后再导入本地术语');
          return;
        }
        $('localTermFile').click();
      });
    }
    if ($('localTermFile')) {
      $('localTermFile').addEventListener('change', function (event) {
        var file = event.target.files && event.target.files[0];
        event.target.value = '';
        if (!file) return;
        importLocalTermsFile(file, function (terms, meta, err) {
          if (err) { showToast('导入失败：' + err.message); return; }
          showToast('已导入本地术语 ' + terms.length + ' 条');
        });
      });
    }
    $('btnUnlock').addEventListener('click', async function () {
      try {
        await unlockArchive($('passInput').value);
        $('passInput').value = '';
        renderLock(); renderHistory();
      } catch (err) {
        $('lockStatus').textContent = '解锁失败：' + err.message;
      }
    });
    $('btnSetPass').addEventListener('click', async function () {
      var value = $('passInput').value;
      if (value.length < 8) { $('lockStatus').textContent = '口令至少 8 位。'; return; }
      await createArchive(value);
      $('passInput').value = '';
      renderLock(); renderHistory();
    });
    $('btnExport').addEventListener('click', function () {
      var raw = window.localStorage.getItem(K.archive);
      if (!raw) { $('syncStatus').textContent = '没有可导出的归档。'; return; }
      var blob = new Blob([raw], { type: 'application/json' });
      var link = document.createElement('a');
      link.href = URL.createObjectURL(blob);
      link.download = 'tide-archive.enc.json';
      link.click();
      URL.revokeObjectURL(link.href);
    });
    $('btnClear').addEventListener('click', async function () {
      if (!state.unlocked) { $('lockStatus').textContent = '请先解锁再清空。'; return; }
      if (!window.confirm('清空本机加密归档？此操作不可撤销。')) return;
      state.archive = { history: [], snapshot: {} };
      await saveArchive();
      renderHistory();
    });
    $('btnResetTerms').addEventListener('click', function () {
      if (state.nas && (state.nas.token || state.nas.termProject)) {
        $('settingsStatus').textContent = 'NAS 术语库优先，断开 NAS 后再恢复本地内置术语。';
        return;
      }
      if (!state.bundledTerms.length) {
        $('settingsStatus').textContent = '没有可恢复的内置术语表。';
        return;
      }
      setTerms(state.bundledTerms.slice(), null);
      state.preNasTerms = (state.terms || []).slice();
      state.preNasMeta = null;
      state.nas.cacheProject = '';
      writeJSON(K.termMode, 'local');
      try {
        window.localStorage.removeItem(K.termStore);
        window.localStorage.removeItem(K.terms);
      } catch (err) { /* ignore */ }
      $('settingsStatus').textContent = '已清除本机保存的术语表，恢复内置：' + state.terms.length + ' 条。';
      renderTermSource();
      renderTerms();
    });
    $('btnExportTerms').addEventListener('click', function () {
      if (!state.terms.length) {
        $('settingsStatus').textContent = '当前没有可导出的术语。';
        return;
      }
      var blob = new Blob([JSON.stringify({ meta: state.bundledMeta, terms: state.terms }, null, 1)], { type: 'application/json' });
      var link = document.createElement('a');
      link.href = URL.createObjectURL(blob);
      link.download = 'tide-terms.json';
      link.click();
      URL.revokeObjectURL(link.href);
    });
    if ($('btnExportTermsTxt')) $('btnExportTermsTxt').addEventListener('click', function () {
      if (!state.terms.length) {
        $('settingsStatus').textContent = '当前没有可导出的术语。';
        return;
      }
      var lines = state.terms.map(window.TideEngine.termTxtLine);
      var blob = new Blob(['\uFEFF' + lines.join('\r\n') + '\r\n'], { type: 'text/plain;charset=utf-8' });
      var link = document.createElement('a');
      link.href = URL.createObjectURL(blob);
      link.download = 'tide-terms.txt';
      link.click();
      URL.revokeObjectURL(link.href);
      $('settingsStatus').textContent = '已导出 TXT：UTF-8 BOM + CRLF，' + lines.length + ' 条。';
    });
    $('btnCopySource').addEventListener('click', function () {
      var entry = currentEntry();
      if (!entry) return;
      copyText(entry.source).then(function (ok) {
        if (ok) { $('entryCheck').textContent = '已复制原文（' + entry.row + ' 行）'; }
        else { $('entryCheck').textContent = '复制被拒绝：请在表格里选中原文后按 ⌘C。'; }
      });
    });
    $('btnCopyDraft').addEventListener('click', function () {
      copyText($('entryDraft').value).then(function (ok) {
        if (ok) { $('entryCheck').textContent = '已复制草稿'; }
        else { $('entryCheck').textContent = '复制被拒绝：请手动选中文本后按 ⌘C。'; }
      });
    });
    $('btnReadCell').addEventListener('click', function () { readSelection('draft'); });
    $('btnReadCellSrc').addEventListener('click', function () { readSelection('source'); });
    wireDrop($('entryDraft'), 'draft');
    wireDrop($('entrySource'), 'source');
    // If the host ever does forward the key, handle it without relying on focus.
    document.addEventListener('keydown', function (event) {
      if ((event.metaKey || event.ctrlKey) && String(event.key).toLowerCase() === 'v') {
        var tag = (event.target && event.target.tagName) || '';
        if (tag === 'TEXTAREA' || tag === 'INPUT') return;
        $('clipHint').textContent = '⌘V 被 WPS 截获时的替代路径：表格里粘贴 → 选中单元格 → 点「读取选区」。';
      }
    });

    $('freeSource').addEventListener('input', function () {
      window.clearTimeout(freeTimer);
      freeTimer = window.setTimeout(renderFree, 250);
    });
    $('btnFreeCopy').addEventListener('click', function () {
      copyText($('freeDraft').value).then(function (ok) {
        $('freeStatus').textContent = ok ? '已复制译文' : '复制失败，请手动选择。';
      });
    });
    $('btnFreeClear').addEventListener('click', function () {
      $('freeSource').value = '';
      $('freeDraft').value = '';
      renderFree();
    });
    var colButtons = document.querySelectorAll('button[data-col]');
    for (var c = 0; c < colButtons.length; c += 1) {
      colButtons[c].addEventListener('click', function (event) {
        var target = $(event.currentTarget.getAttribute('data-col'));
        var letter = selectedColumnLetter();
        if (!letter) {
          $('settingsStatus').textContent = '请先在表格里选中一个单元格。';
          return;
        }
        target.value = letter;
        $('settingsStatus').textContent = '已填入第 ' + letter + ' 列，记得点「保存设置」。';
      });
    }
    $('btnFindAll').addEventListener('click', runFindText);
    if ($('findSheet')) $('findSheet').addEventListener('change', function () {
      syncFindSheetPicker();
      updateFindScopeSummary();
    });
    if ($('findSheetInput')) {
      var sheetPicker = $('findSheetPicker');
      var sheetInput = $('findSheetInput');
      var sheetMenu = $('findSheetMenu');
      sheetInput.addEventListener('focus', openFindSheetMenu);
      sheetInput.addEventListener('click', openFindSheetMenu);
      sheetInput.addEventListener('input', function () {
        var value = '';
        var sel = $('findSheet');
        for (var i = 0; i < sel.options.length; i += 1) {
          if (String(sel.options[i].textContent || '').toLowerCase() === this.value.trim().toLowerCase()) {
            value = sel.options[i].value;
            break;
          }
        }
        sel.value = value;
        updateFindScopeSummary();
        if (sheetMenu) {
          renderFindSheetMenu(this.value);
          sheetMenu.hidden = false;
        }
      });
      sheetInput.addEventListener('keydown', function (event) {
        if (event.key === 'Escape') {
          if (sheetMenu) sheetMenu.hidden = true;
          syncFindSheetPicker();
        }
      });
      sheetInput.addEventListener('blur', function () {
        window.setTimeout(function () {
          if (sheetPicker && sheetPicker.contains(document.activeElement)) return;
          if (sheetMenu) sheetMenu.hidden = true;
          syncFindSheetPicker();
        }, 120);
      });
      document.addEventListener('click', function (event) {
        if (!sheetPicker || sheetPicker.contains(event.target)) return;
        if (sheetMenu) sheetMenu.hidden = true;
      });
    }
    if ($('findRow')) {
      $('findRow').addEventListener('input', updateFindScopeSummary);
      $('findRow').addEventListener('keydown', function (event) { if (event.key === 'Enter') runFindRow(); });
    }
    if ($('findInput')) {
      $('findInput').addEventListener('keydown', function (event) { if (event.key === 'Enter') runFindText(); });
    }
    if ($('btnFindJumpSource')) $('btnFindJumpSource').addEventListener('click', runFindRow);
    if ($('btnFindClearScope')) $('btnFindClearScope').addEventListener('click', function () {
      if ($('findSheet')) $('findSheet').value = '';
      if ($('findRow')) $('findRow').value = '';
      syncFindSheetPicker();
      updateFindScopeSummary();
      state.findResults = [];
      renderFind('已清除工作表选择；行号使用当前页，文本搜索全表。');
      setFindInline('findRowStatus', '', false);
      setFindInline('findTextStatus', '', false);
      $('findStatus').textContent = '已清除工作表选择。';
    });
    var refreshTerms = $('btnRefreshTerms');
    if (refreshTerms) refreshTerms.addEventListener('click', refreshTermsFromSheet);
    if ($('termColNote')) $('termColNote').addEventListener('input', function () {
      this.value = normalizeColumnLetter(this.value);
      var sheet = currentSheet();
      if (sheet) writeJSON(termNoteKey(sheet), this.value);
      state.termSheetRows = [];
    });
    ['termColSource', 'termColTarget'].forEach(function (id) {
      var field = $(id);
      if (!field) return;
      field.addEventListener('input', function () {
        this.value = normalizeColumnLetter(this.value);
        markTermColumnsManual();
      });
      field.addEventListener('change', function () {
        this.value = normalizeColumnLetter(this.value);
        markTermColumnsManual();
      });
    });
    $('btnProjectScan').addEventListener('click', analyzeWorkbook);
    $('btnKeySearch').addEventListener('click', runKeySearch);
    $('keyQuery').addEventListener('keydown', function (event) {
      if (event.key === 'Enter') runKeySearch();
    });
    $('btnGridRefresh').addEventListener('click', renderGrid);
    $('gridFilter').addEventListener('change', renderGrid);
    (function wireQaFilter() {
      renderQaFilter();
      var boxes = document.querySelectorAll ? document.querySelectorAll('#qaFilter input[data-qa]') : [];
      for (var i = 0; i < boxes.length; i += 1) {
        boxes[i].addEventListener('change', function () {
          var next = [];
          var all = document.querySelectorAll('#qaFilter input[data-qa]');
          for (var j = 0; j < all.length; j += 1) {
            if (all[j].checked) next.push(all[j].getAttribute('data-qa'));
          }
          qaSetSelected(next);
        });
      }
      if ($('btnQaAll')) $('btnQaAll').addEventListener('click', function () { qaSetSelected(QA_CATEGORIES.slice()); });
      if ($('btnQaNone')) $('btnQaNone').addEventListener('click', function () { qaSetSelected([]); });
      if ($('btnQaDefault')) $('btnQaDefault').addEventListener('click', function () {
        qaSetSelected(QA_DEFAULT_SELECTION.slice());
      });
    })();
    $('btnRunQA').addEventListener('click', function () { runQA('all'); });
    $('btnPunctQA').addEventListener('click', function () { runQA('punct'); });
    $('btnPlaceholderQA').addEventListener('click', function () { runQA('placeholder'); });
    $('btnExportQA').addEventListener('click', exportQA);
    if ($('btnExportSessionEdits')) $('btnExportSessionEdits').addEventListener('click', exportSessionWorkbook);
    if ($('btnExportSessionLog')) $('btnExportSessionLog').addEventListener('click', exportSessionEdits);
    if ($('btnSaveVersion')) $('btnSaveVersion').addEventListener('click', savePluginVersion);
    if ($('btnVersionHistory')) $('btnVersionHistory').addEventListener('click', function () {
      var panel = $('pluginVersionPanel');
      panel.hidden = !panel.hidden;
      if (!panel.hidden) renderPluginVersions();
    });
    $('btnTmImport').addEventListener('click', function () { $('tmFile').click(); });
    $('tmFile').addEventListener('change', function (event) {
      var file = event.target.files && event.target.files[0];
      if (file) tmImport(file);
    });
    $('btnTmExport').addEventListener('click', tmExport);
    $('btnTmExportChanges').addEventListener('click', tmExportChanges);
    $('btnTmCollect').addEventListener('click', tmCollectFromSheet);
    $('btnTmAnalyze').addEventListener('click', tmAnalyze);
    $('tmQuery').addEventListener('input', function () {
      window.clearTimeout(state.tmTimer);
      state.tmTimer = window.setTimeout(renderTM, 200);
    });
    wireTabScroll();
    // Cmd+V never reaches the webview (WPS owns it), but Ctrl+V is not a WPS
    // shortcut on macOS, so the page should receive it.
    window.addEventListener('keydown', function (event) {
      var el = document.activeElement;
      var editable = el && (el.tagName === 'INPUT' || el.tagName === 'TEXTAREA');
      var combo = (event.metaKey ? '⌘' : '') + (event.ctrlKey ? 'Ctrl+' : '') + (event.altKey ? '⌥' : '') + 'V';
      if ((event.metaKey || event.ctrlKey || event.altKey) && (event.key === 'v' || event.key === 'V')) {
        // In an editable field, let WPS/CEF perform the native paste. The old
        // preventDefault path replaced native Ctrl+V with the bridge and left
        // the textarea empty when the bridge was unavailable.
        if (editable) return;
        event.preventDefault();
        event.stopPropagation();
        pasteWithDiagnostics($('entryDraft'));
        return;
      }
      if (event.key === 'Escape' && editable && el.value) {
        el.value = '';
        el.dispatchEvent(new Event('input', { bubbles: true }));
        el.dispatchEvent(new Event('change', { bubbles: true }));
        showToast('已清空');
        event.preventDefault();
      }
    }, true);
    wireMainScroll();
    $('tabs').addEventListener('wheel', function (event) {
      if (event.deltaY && !event.deltaX) {
        this.scrollLeft += event.deltaY;
        event.preventDefault();
      }
    }, { passive: false });
    $('btnReviewRefresh').addEventListener('click', function () { loadProject().then(renderReview); });
    if ($('btnVersionsRefresh')) $('btnVersionsRefresh').addEventListener('click', renderVersionsTab);
    if ($('versionQuery')) $('versionQuery').addEventListener('input', renderVersionsTab);
    if ($('versionKind')) $('versionKind').addEventListener('change', renderVersionsTab);
    $('btnAddComment').addEventListener('click', addComment);
    decorateFields(['freeSource', 'freeDraft', 'findInput', 'repFind', 'repWith', 'commentInput',
      'tmQuery', 'keyQuery', 'termSearch']);
    document.addEventListener('click', function (event) {
      var pasteBtn = event.target.closest ? event.target.closest('[data-paste-for]') : null;
      if (pasteBtn) {
        pasteWithDiagnostics($(pasteBtn.dataset.pasteFor));
        return;
      }
      var clearBtn = event.target.closest ? event.target.closest('[data-clear-for]') : null;
      if (clearBtn) {
        var field = $(clearBtn.dataset.clearFor);
        if (!field || !field.value) return;
        field.value = '';
        field.dispatchEvent(new Event('input', { bubbles: true }));
        field.dispatchEvent(new Event('change', { bubbles: true }));
        showToast('已清空');
        field.focus();
      }
    });

    var termSearch = $('termSearch');
    if (termSearch) {
      var termTimer = null;
      termSearch.addEventListener('input', function () {
        window.clearTimeout(termTimer);
        termTimer = window.setTimeout(renderTerms, 150);
      });
    }
    $('btnRepPreview').addEventListener('click', previewBatch);
    $('btnRepApply').addEventListener('click', applyBatch);
    $('btnRepUndo').addEventListener('click', undoBatch);
    $('btnRefreshEntries').addEventListener('click', function () {
      state.sheetMismatch = '';
      state.workbookMemory = null;
      state.workbookKey = '';
      state.workbookBuilding = false;
      loadEntries();
      renderEntry();
      $('entryCheck').textContent = '已刷新到 ' + activeSheetName() + '，正在重建整簿记忆…';
    });
    if ($('btnColumnChoice')) $('btnColumnChoice').addEventListener('click', openColumnMapPanel);
    if ($('btnColumnMapApply')) $('btnColumnMapApply').addEventListener('click', applyManualColumnMap);
    if ($('btnColumnMapCancel')) $('btnColumnMapCancel').addEventListener('click', closeColumnMapPanel);
    if ($('btnColumnMapDetect')) $('btnColumnMapDetect').addEventListener('click', renderColumnMapCandidates);
    ['columnMapSource', 'columnMapTarget', 'columnMapOld'].forEach(function (id) {
      if ($(id)) $(id).addEventListener('input', function () {
        this.value = normalizeColumnLetter(this.value);
      });
    });
    $('btnPrevEntry').addEventListener('click', function () { navigateEntry(-1); });
    $('btnNextEntry').addEventListener('click', function () { navigateEntry(1); });
    $('btnWriteDraft').addEventListener('click', function () { writeDraft(false); });
    if ($('btnAITranslate')) $('btnAITranslate').addEventListener('click', aiTranslateDraft);
    renderAIQuickProviders();
    if ($('aiProvider')) $('aiProvider').addEventListener('change', function () { applyAIProviderPreset(true); });
    if ($('aiQuickProvider')) $('aiQuickProvider').addEventListener('change', function () { applyAIQuickProvider(this.value); });
    if ($('btnAISaveConfig')) $('btnAISaveConfig').addEventListener('click', saveAIConfig);
    if ($('btnAIClearKey')) $('btnAIClearKey').addEventListener('click', clearAIKey);
    if ($('btnAIDetect')) $('btnAIDetect').addEventListener('click', detectLocalAI);
    loadAIProxySettings();
    if ($('btnSaveAIProxy')) $('btnSaveAIProxy').addEventListener('click', saveAIProxySettings);
    if ($('btnTestAIProxy')) $('btnTestAIProxy').addEventListener('click', testAIProxy);
    if ($('btnCopyMCP')) $('btnCopyMCP').addEventListener('click', function () {
      var text = $('mcpConfig') ? $('mcpConfig').value : '';
      if (!text) { $('mcpStatus').textContent = 'MCP 配置尚未加载'; return; }
      copyText(text).then(function (ok) {
        $('mcpStatus').textContent = ok ? 'MCP 配置已复制' : '复制失败，请手动选择文本';
      });
    });
    loadMCPConfig();
    window.setInterval(mcpTick, 1500);
    if ($('btnAISettings')) $('btnAISettings').addEventListener('click', function () {
      showTab('settings');
      window.setTimeout(function () {
        if ($('aiProvider')) {
          $('aiProvider').focus();
          try { $('aiProvider').scrollIntoView({ block: 'center', behavior: 'smooth' }); } catch (err) { /* ignore */ }
        }
      }, 80);
    });
    loadAIConfig();
    $('btnWriteNext').addEventListener('click', writeAndNext);
    $('entrySource').addEventListener('input', function () {
      try {
        markSourceDirty();
        renderEntryTerms($('entrySource').value);
      } catch (err) {
        paneLog('source:input-error', { message: String(err && err.message).slice(0, 100) });
      }
    });
    $('btnResetSource').addEventListener('click', resetSource);
    $('btnSaveSource').addEventListener('click', saveSource);
    $('btnLocateSource').addEventListener('click', locateSource);
    $('btnLocate').addEventListener('click', locateTarget);
    $('btnUndoWrite').addEventListener('click', undoSelf);
    $('btnRollback').addEventListener('click', rollbackEntry);
    $('btnDraftPaste').addEventListener('click', function () { pasteWithDiagnostics($('entryDraft')); });
    if ($('btnSourcePaste')) $('btnSourcePaste').addEventListener('click', function () { pasteWithDiagnostics($('entrySource')); });
    if ($('btnSourceClear')) $('btnSourceClear').addEventListener('click', function () {
      var field = $('entrySource');
      if (!field || !field.value) return;
      field.value = '';
      field.dispatchEvent(new Event('input', { bubbles: true }));
      $('entryCheck').textContent = '已清空原文输入。';
      field.focus();
    });
    $('btnDraftClear').addEventListener('click', function () {
      var draft = $('entryDraft');
      if (!draft.value) return;
      draft.value = '';
      draft.dispatchEvent(new Event('input', { bubbles: true }));
      draft.focus();
      $('entryCheck').textContent = '已清空译文草稿。';
    });
    if ($('targetLang')) {
      $('targetLang').addEventListener('change', function () {
        setTargetLanguage($('targetLang').value);
        $('entryCheck').textContent = '目标语言已切换为 ' + window.TideLangs.get(state.settings.targetLang).name;
      });
    }
    if ($('projectSelect')) $('projectSelect').addEventListener('change', function (event) { applyProfile(event.target.value); });
    $('btnDelivery').addEventListener('click', deliveryCheck);
    $('entryDraft').addEventListener('input', function () {
      var entry = currentEntry();
      if (!entry) return;
      $('entryCheck').textContent = describeEntry(entry, $('entryDraft').value);
    });
    $('btnUnlockTerms').addEventListener('click', function () {
      if (state.nas && (state.nas.token || state.nas.termProject)) {
        $('settingsStatus').textContent = 'NAS 术语库优先，断开 NAS 后再解锁本地术语。';
        return;
      }
      var pass = $('termsPass').value;
      if (!pass) { $('settingsStatus').textContent = '请输入术语表口令。'; return; }
      decryptTerms(pass).then(function () {
        state.preNasTerms = (state.terms || []).slice();
        state.preNasMeta = state.termsMeta;
        state.nas.cacheProject = '';
        writeJSON(K.termMode, 'local');
        renderLocalTermField();
        $('settingsStatus').textContent = '术语表已解锁：' + state.terms.length + ' 条。';
      }).catch(function () {
        $('settingsStatus').textContent = '口令错误，或加密包已损坏。';
      });
    });
    $('btnNasLogin').addEventListener('click', nasLogin);
    $('btnNasConsole').addEventListener('click', openNasConsole);
    if ($('topNas')) $('topNas').addEventListener('click', function () { showTab('nas'); });
    $('btnNasLogout').addEventListener('click', nasLogout);
    $('nasPass').addEventListener('keydown', function (event) { if (event.key === 'Enter') nasLogin(); });
    if ($('btnTasksRefresh')) $('btnTasksRefresh').addEventListener('click', loadNasTasks);
    if ($('btnTaskPrev')) $('btnTaskPrev').addEventListener('click', function () { navigateTaskItem(-1); });
    if ($('btnTaskNext')) $('btnTaskNext').addEventListener('click', function () { navigateTaskItem(1); });
    if ($('btnPullAllTasks')) $('btnPullAllTasks').addEventListener('click', pullAllTasks);
    if ($('btnSyncTable')) $('btnSyncTable').addEventListener('click', function () { syncWholeTable({}); });
    if ($('btnTaskBack')) $('btnTaskBack').addEventListener('click', function () { showTab('tasks'); });
    if ($('btnTaskComplete')) $('btnTaskComplete').addEventListener('click', function () {
      if (state.nas.activeTask) submitTask(state.nas.activeTask);
    });
    if ($('btnTasksLogin')) $('btnTasksLogin').addEventListener('click', function () {
      showTab('nas');
      if ($('nasUser')) $('nasUser').focus();
    });
    $('nasProject').addEventListener('change', function () { nasLoadProject($('nasProject').value); });
    if ($('termProject')) $('termProject').addEventListener('change', function () { selectNasTermbase(this.value); });
    if ($('btnSwitchTermSource')) {
      $('btnSwitchTermSource').addEventListener('click', function () {
        if (state.nas && (state.nas.token || state.nas.termProject)) {
          showToast('NAS 已登录，术语库由 NAS 决定');
          return;
        }
        var entry = cacheEntry(state.nas.cacheProject);
        if (!entry) { showToast('还没有 NAS 缓存'); return; }
        setTermMode(currentTermMode() === 'nas' ? 'local' : 'nas');
      });
    }
    $('nasLang').addEventListener('change', function () { nasLoadProject(state.nas.pid, $('nasLang').value); });
    $('nasQuery').addEventListener('input', function () {
      state.nas.q = $('nasQuery').value.trim();
      clearTimeout(state.nas.timer);
      state.nas.timer = setTimeout(function () { nasLoadPage(0); }, 300);
    });
    $('btnNasPrev').addEventListener('click', function () { if (state.nas.offset > 0) nasLoadPage(Math.max(0, state.nas.offset - 50)); });
    $('btnNasNext').addEventListener('click', function () { nasLoadPage(state.nas.offset + 50); });
    $('btnPush').addEventListener('click', pushTerms);
    $('btnPull').addEventListener('click', refreshHelper);
  }

  function loadSettings() {
    var saved = readJSON(K.settings, null);
    state.nas.token = '';
    configureNasOrigin();
    renderNasServer();
    if ($('nasPass')) $('nasPass').value = '';
    var savedAuth = readNasAuth();
    if (savedAuth) {
      state.nas.token = savedAuth.token;
      state.nas.user = savedAuth.username || '';
    }
    renderNasAuthUI();
    if (saved) state.settings = saved;
    if (!loadSavedTerms()) setTerms([]);
    renderTermLangSelect();
    // The saved termbase may have been parsed before settings were restored, so
    // re-filter it against the project's language now that the settings exist.
    setTerms(state.terms, state.termsMeta);
    loadTermStoreFromIdb();
    captureLocalTerms();
    if (state.nas.token) {
      suspendLocalTermsForNas();
    } else if (currentTermMode() !== 'local') {
      applyCachedNasTerms();
    }
    $('colSource').value = state.settings.sourceCol;
    $('colTarget').value = state.settings.targetCol;
    if ($('colOld')) $('colOld').value = state.settings.oldCol || 'E';
    if ($('targetLang') && window.TideLangs) {
      var select = $('targetLang');
      select.textContent = '';
      window.TideLangs.list.forEach(function (lang) {
        var option = document.createElement('option');
        option.value = lang.code;
        option.textContent = lang.name + (lang.native && lang.native !== lang.name ? ' · ' + lang.native : '');
        option.selected = lang.code === (state.settings.targetLang || 'en');
        select.appendChild(option);
      });
    }
    loadProfiles();
    var profile = state.profiles.find(function (p) { return p.id === state.activeProfile; });
    if (profile && profile.columns) {
      state.settings = Object.assign({}, state.settings, profile.columns);
      $('colSource').value = state.settings.sourceCol;
      $('colTarget').value = state.settings.targetCol;
        if ($('colOld')) $('colOld').value = state.settings.oldCol || 'E';
    if ($('targetLang') && window.TideLangs) {
      var select = $('targetLang');
      select.textContent = '';
      window.TideLangs.list.forEach(function (lang) {
        var option = document.createElement('option');
        option.value = lang.code;
        option.textContent = lang.name + (lang.native && lang.native !== lang.name ? ' · ' + lang.native : '');
        option.selected = lang.code === (state.settings.targetLang || 'en');
        select.appendChild(option);
      });
    }
    }
    renderProjects();
    $('syncRepo').value = readJSON(K.repo, '') || '';
    $('syncBranch').value = readJSON(K.branch, 'main') || 'main';
    $('envHint').textContent = sheetApp() ? '已连接 WPS 表格。' : '当前不在 WPS 中，仅能查看设置与记录。';
    if ($('docName')) $('docName').textContent = sheetApp() && currentSheet() ? currentSheet().Name : '未连接 WPS';
  }

  function watchRibbon() {
    var app = sheetApp();
    if (!app || !app.PluginStorage) return;
    var last = app.PluginStorage.getItem('tide_scan_request');
    window.setInterval(function () {
      var current = app.PluginStorage.getItem('tide_scan_request');
      if (current && current !== last) {
        last = current;
        showTab('matches');
        scan();
      }
      // Follow the visible worksheet: without this the batch and its memory
      // stay on the previous sheet until the user notices and refreshes.
      if (typeof syncActiveSheet === 'function') syncActiveSheet();
    }, 1500);
  }

  function bootUiLanguage() {
    if (!window.TideI18n) return;
    /* floating disabled in this build */
    window.TideI18n.boot();

    var select = $('uiLang');
    if (select) {
      select.textContent = '';
      window.TideI18n.langs.forEach(function (lang) {
        var option = document.createElement('option');
        option.value = lang.code;
        option.textContent = lang.label;
        option.selected = lang.code === window.TideI18n.lang;
        select.appendChild(option);
      });
      select.addEventListener('change', function () {
        window.TideI18n.setLang(select.value);
        renderLangMenu();
        $('settingsStatus').textContent = '界面语言：' + select.options[select.selectedIndex].textContent;
      });
    }

    // Header globe: the same setting, available without opening 设置.
    var button = $('btnLang');
    var menu = $('langMenu');
    if (!button || !menu) return;

    function renderLangMenu() {
      menu.textContent = '';
      window.TideI18n.langs.forEach(function (lang) {
        var item = document.createElement('button');
        item.type = 'button';
        item.textContent = lang.label;
        if (lang.code === window.TideI18n.lang) {
          item.className = 'on';
          var tick = document.createElement('span');
          tick.className = 'tick';
          tick.textContent = '✓';
          item.appendChild(tick);
        }
        item.addEventListener('click', function () {
          window.TideI18n.setLang(lang.code);
          if ($('uiLang')) $('uiLang').value = lang.code;
          menu.hidden = true;
          renderLangMenu();
        });
        menu.appendChild(item);
      });
    }

    renderLangMenu();
    button.addEventListener('click', function (event) {
      event.stopPropagation();
      menu.hidden = !menu.hidden;
    });
    document.addEventListener('click', function (event) {
      if (!menu.hidden && !menu.contains(event.target) && event.target !== button) menu.hidden = true;
    });
    document.addEventListener('keydown', function (event) {
      if (event.key === 'Escape') menu.hidden = true;
    });
  }

  function setupFloatingBridge() {
    if (window._tideBridgeStarted) return;
    window._tideBridgeStarted = true;
    var bridgeBusy = false;

    async function reply(cmd, ok, result, error) {
      if (!state.nas.token || !cmd.id) return;
      try {
        await nasFetch('/api/bridge/reply', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ id: cmd.id, ok: !!ok, result: result || null, error: error || '' })
        });
      } catch (err) { /* bridge relay unavailable */ }
    }

    // One slow command used to block the whole loop: a keySearch over 198 sheets
    // never returned, so even ping stopped answering and the agent side saw the
    // pane as linked but dead. Bound each command and report the overrun.
    var COMMAND_TIMEOUT_MS = 20000;
    async function runBounded(cmd) {
      var timer = null;
      var guard = new Promise(function (resolve) {
        timer = window.setTimeout(function () { resolve('timeout'); }, COMMAND_TIMEOUT_MS);
      });
      var state_ = await Promise.race([handle(cmd).then(function () { return 'done'; }),
        guard]);
      if (timer) window.clearTimeout(timer);
      if (state_ === 'timeout') {
        await reply(cmd, false, null, '指令超过 ' + Math.round(COMMAND_TIMEOUT_MS / 1000) + ' 秒未完成：' + (cmd.action || ''));
      }
    }

    async function handle(cmd) {
      try {
        if (cmd.action === 'tasksUpdated') {
          await loadNasTasks();
          await reply(cmd, true, { refreshed: true, count: (cmd.payload || {}).count || 0 });
          return;
        }
        if (cmd.action === 'ping') { await reply(cmd, true, { wps: true }); return; }
        if (cmd.action === 'getAuth') { await reply(cmd, true, { token: state.nas.token || '', username: state.nas.user || '' }); return; }
        if (cmd.action === 'locate') {
          var p = cmd.payload || {};
          var taskEntry = findTaskEntry({doc: p.doc || ''}, p.source || '', p.target || '', '', '');
          if (!taskEntry) {
            await reply(cmd, false, null, '当前工作表未找到该原文：' + (p.source || ''));
            return;
          }
          var taskSheet = sheetByName(taskEntry.sheet);
          if (taskSheet) {
            try { if (taskSheet.Activate) taskSheet.Activate(); } catch (errAct) { /* already active */ }
            revealCell(taskSheet, (taskEntry.sourceCol || state.settings.sourceCol) + taskEntry.row);
          }
          try { window.focus(); } catch (errFocus) { /* CEF may ignore */ }
          await reply(cmd, true, { located: true, sheet: taskEntry.sheet, row: taskEntry.row });
          return;
        }
        if (cmd.action === 'keySearch') {
          var kp = cmd.payload || {};
          var query = String(kp.query || '').trim();
          if (!query) { await reply(cmd, true, { results: [] }); return; }
          var app = sheetApp();
          var wb = app && app.ActiveWorkbook;
          if (!wb) throw new Error('没有打开的工作簿');
          var results = [];
          var sheets = wb.Worksheets, count = 0;
          try { count = sheets.Count; } catch (errCount) { count = 0; }
          // 198-sheet workbooks make a full scan take minutes; stop early and say
          // the answer is partial rather than freezing the bridge.
          var deadline = Date.now() + 8000;
          var scanned = 0;
          for (var si = 1; si <= count; si += 1) {
            if (Date.now() > deadline) break;
            scanned = si;
            var sh = null;
            try { sh = sheets.Item(si); } catch (errSheet) { continue; }
            var keyRows = collectKeyRows(sh);
            if (!keyRows) continue;
            for (var ki = 0; ki < keyRows.length && results.length < 100; ki += 1) {
              var item = keyRows[ki];
              var score = keyScore(item, query);
              if (score >= 0.5) results.push({
                sheet: sh.Name, row: item.row, key: item.key || '', copyKey: item.copyKey || '',
                source: item.source || '', target: item.target || '', score: score
              });
            }
          }
          results.sort(function (a, b) { return b.score - a.score; });
          await reply(cmd, true, { results: results.slice(0, 100),
            scanned: scanned, totalSheets: count, partial: scanned < count });
          return;
        }
        if (cmd.action === 'writeTarget') {
          var p2 = cmd.payload || {};
          // This route used the old unverified write and sheetByName(), which
          // falls back to whatever tab is active — the exact failure the Dec 1
          // build fixed everywhere else. Match with an optional 'expect'
          // constraint (was: the new value, so a changed row never matched),
          // resolve the sheet exactly, then read the cell back.
          var entry = findTaskEntry({doc: p2.doc || ''}, p2.source || '', p2.expect || '', '', '');
          if (!entry) throw new Error('当前工作簿中找不到该原文');
          var sh = sheetByNameExact(entry.sheet);
          if (!sh) throw new Error('找不到工作表：' + entry.sheet + '（可能已改名或删除）');
          var addr = (entry.targetCol || state.settings.targetCol) + entry.row;
          if (!writeVerified(sh, addr, p2.target || '')) {
            throw new Error('写入后回读不一致：' + entry.sheet + '!' + addr);
          }
          await reply(cmd, true, { written: 1, sheet: entry.sheet, cell: addr });
          return;
        }
        if (cmd.action === 'probe') {
          var app0 = sheetApp();
          var sh0 = currentSheet();
          var wb0 = app0 && app0.ActiveWorkbook ? app0.ActiveWorkbook : null;
          var used0 = sh0 ? sh0.UsedRange : null;
          var p0 = cmd.payload || {};
          var out0 = {
            workbook: wb0 && wb0.Name ? wb0.Name : '',
            sheet: sh0 && sh0.Name ? sh0.Name : '',
            sheets: wb0 && wb0.Worksheets ? wb0.Worksheets.Count : 0,
            rows: used0 ? used0.Rows.Count : 0,
            cols: used0 ? used0.Columns.Count : 0
          };
          out0.entries = state.entries ? state.entries.length : 0;
          out0.cursor = typeof state.cursor === 'number' ? state.cursor : -1;
          out0.sourceCol = state.settings.sourceCol;
          out0.targetCol = state.settings.targetCol;
          out0.activeSheet = currentSheet() ? currentSheet().Name : '';
          out0.taskDoc = (state.nas.activeTask && state.nas.activeTask.doc) || '';
          out0.build = BUILD;
          if (p0.sheet && p0.row && p0.col) {
            var probeSheet = sheetByName(p0.sheet);
            if (!probeSheet) { out0.cellError = 'no such sheet: ' + p0.sheet; }
            else {
              var probeCell = probeSheet.Range(numberToCol(Number(p0.col)) + Number(p0.row)).Value2;
              out0.cell = probeCell == null ? '' : String(probeCell);
              out0.cellRef = p0.sheet + '!' + p0.row + ',' + p0.col;
            }
          }
          await reply(cmd, true, out0);
          return;
        }
        if (cmd.action === 'syncTable') {
          var sres = await syncWholeTable({ silent: true });
          await reply(cmd, !!sres, sres || null,
            sres ? '' : '整表同步没有执行，请检查 NAS 面板是否选了项目');
          return;
        }
        if (cmd.action === 'pullAll') {
          await loadNasTasks();
          var result = await pullAllTasks({ silent: true });
          await reply(cmd, true, {
            summary: result ? ('新增 ' + result.written + '，更新 ' + result.updated +
              '，保留 ' + (result.kept || 0) + '，冲突 ' + (result.conflicts || 0) +
              '，跳过 ' + result.skipped + '，失败 ' + result.failed) : '完成'
          });
          return;
        }
        await reply(cmd, false, null, 'unknown bridge action');
      } catch (err) { await reply(cmd, false, null, err && err.message ? err.message : String(err)); }
    }

    async function poll() {
      if (state.nas.token && !bridgeBusy) {
        bridgeBusy = true;
        try {
          var data = await nasFetch('/api/bridge/poll');
          var cmds = (data && data.commands) || [];
          for (var i = 0; i < cmds.length; i += 1) await runBounded(cmds[i]);
        } catch (err) { /* WPS may not be logged in yet */ }
        finally { bridgeBusy = false; }
      }
      window.setTimeout(poll, state.nas.token ? 650 : 1500);
    }
    window.setTimeout(poll, 700);
  }

  function showFloatFallback(url) {
    var old = $('floatFallback');
    if (old) old.remove();
    var box = document.createElement('div');
    box.id = 'floatFallback';
    box.style.cssText = 'position:fixed;z-index:99999;inset:0;background:rgba(0,0,0,.45);display:flex;align-items:center;justify-content:center;padding:20px;font-family:-apple-system,BlinkMacSystemFont,"PingFang SC",sans-serif';
    var card = document.createElement('div');
    card.style.cssText = 'width:min(420px,100%);background:#fff;color:#1d1d1f;border-radius:14px;padding:18px;box-shadow:0 20px 60px rgba(0,0,0,.3)';
    var h = document.createElement('div'); h.textContent = '打开浮动工作台'; h.style.cssText = 'font-weight:650;font-size:15px;margin-bottom:6px';
    var p = document.createElement('div'); p.textContent = 'WPS 阻止了弹窗。复制下面的地址到 Chrome/Safari 打开：'; p.style.cssText = 'font-size:12px;color:#6e6e73;line-height:1.6';
    var input = document.createElement('input'); input.value = url; input.readOnly = true; input.style.cssText = 'width:100%;margin-top:10px;padding:8px;border:1px solid #d2d2d7;border-radius:7px;font:12px ui-monospace,monospace';
    var row = document.createElement('div'); row.style.cssText = 'display:flex;gap:8px;justify-content:flex-end;margin-top:12px';
    var close = document.createElement('button'); close.textContent = trText('关闭'); close.style.cssText = 'padding:7px 12px;border:1px solid #d2d2d7;background:#fff;border-radius:7px;cursor:pointer';
    var copy = document.createElement('button'); copy.textContent = trText('复制地址'); copy.style.cssText = 'padding:7px 12px;border:0;background:#0066cc;color:#fff;border-radius:7px;cursor:pointer';
    close.onclick = function () { box.remove(); };
    copy.onclick = function () {
      try { input.select(); document.execCommand('copy'); } catch (err) { /* ignore */ }
      copy.textContent = '已复制';
    };
    row.append(close, copy); card.append(h, p, input, row); box.append(card);
    document.body.append(box);
  }

  function wireFloatingButton() {
    var btn = $('btnFloat');
    if (!btn || btn._tideFloatWired) return;
    btn._tideFloatWired = true;
    btn.addEventListener('click', function () {
      var url = location.origin + '/ui/float.html';
      var win = null;
      try { win = window.open(url, 'tide-float', 'width=440,height=860,resizable=yes,scrollbars=yes'); } catch (err) { win = null; }
      if (!win) { showFloatFallback(url); return; }
      try { win.focus(); } catch (err2) { /* popup may be external */ }
      setTimeout(function () {
        if (!win || win.closed) showFloatFallback(url);
      }, 600);
    });
  }

  function boot() {
    wireFloatingButton();
    /* floating disabled in this build */
    bootUiLanguage();
    bind();
    loadSettings();
    state.perSheetCols = readJSON(K.perSheetCols, {}) || {};
    renderPluginVersionCount();
    startJumpWatch();
    installSaveSync();
    var app = sheetApp();
    var requested = app && app.PluginStorage ? app.PluginStorage.getItem('tide_open_tab') : null;
    showTab(requested || readJSON(K.lastTab, 'matches') || 'matches');
    if (state.nas.token) loadNasTasks();
    // Tasks are pushed by NAS assignment; poll while the task tab is open so
    // new work appears without reopening the pane.
    window.setInterval(function () {
      if (state.nas.token && state.lastTab === 'tasks' && !document.hidden) loadNasTasks();
    }, 30000);
    window.addEventListener('focus', function () {
      if (state.nas.token && state.lastTab === 'tasks') loadNasTasks();
    });
    document.addEventListener('visibilitychange', function () {
      if (!document.hidden && state.nas.token && state.lastTab === 'tasks') loadNasTasks();
    });
    renderLock();
    renderTermSource();
    loadBundled().then(function () { renderTermSource(); });
    renderHistory();
    loadTM();
    loadProject().then(function () {
      if (state.lastTab === 'review') renderReview();
    });
    watchRibbon();
    if (sheetApp()) {
      window.setInterval(syncActiveSheet, 1200);
      window.setInterval(watchFindScope, 1000);
    }
    loadFeatureFlags();
    checkForUpdate();
    window.setInterval(checkForUpdate, 30000);
    // A pane that was hidden while the app was in the background should check
    // as soon as it becomes visible again, not up to two minutes later.
    document.addEventListener('visibilitychange', function () {
      if (!document.hidden) checkForUpdate();
    });
    window.addEventListener('focus', checkForUpdate);
  }

  // Read-only inspection hook for the desktop smoke test.
  Object.defineProperty(window, '__tide', {
    value: {
      get project() { return state.project; },
      get selected() { return state.selectedSegment; },
      get lastTab() { return state.lastTab; }
    },
    configurable: true
  });

  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', boot);
  else boot();
})();
