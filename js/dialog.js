(function () {
  'use strict';

  // ── State ────────────────────────────────────────────────────────────────
  var items = []; // { id, name, worksheet, rowCount, limited, error }
  var exportFormat = 'xlsx';
  var dashboardName = '';
  var exportState = { running: false, cancelled: false };
  var pendingClosePayload = null; // set after a successful export; button then closes the dialog

  // Read a setting saved by configure dialog, with fallback
  function extGet(key, fallback) {
    try {
      var v = tableau.extensions.settings.get(key);
      return (v !== undefined && v !== null && v !== '') ? v : fallback;
    } catch (e) { return fallback; }
  }

  var STATUS_ICON = {
    pending:    '<span class="s-dot"></span>',
    processing: '<span class="s-spin"></span>',
    done:       '<svg width="15" height="15" viewBox="0 0 15 15"><circle cx="7.5" cy="7.5" r="7" fill="#217346"/><path d="M4 7.5L6.5 10L11 5.5" stroke="white" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round" fill="none"/></svg>',
    error:      '<svg width="15" height="15" viewBox="0 0 15 15"><circle cx="7.5" cy="7.5" r="7" fill="#e74c3c"/><path d="M5 5l5 5M10 5l-5 5" stroke="white" stroke-width="1.6" stroke-linecap="round"/></svg>',
    skipped:    '<svg width="15" height="15" viewBox="0 0 15 15"><circle cx="7.5" cy="7.5" r="7" fill="#b0b0b0"/><path d="M4 7.5H11" stroke="white" stroke-width="1.6" stroke-linecap="round"/></svg>'
  };

  // ── Init ──────────────────────────────────────────────────────────────────
  tableau.extensions.initializeDialogAsync().then(function () {
    // Apply dialog theme
    var theme = extGet('dlgTheme', 'system');
    if (theme !== 'system') document.documentElement.setAttribute('data-theme', theme);

    var dashboard = tableau.extensions.dashboardContent.dashboard;
    dashboardName = dashboard.name || '';

    var wsObjects = (dashboard.objects || []).filter(function (o) {
      return o.type === tableau.DashboardObjectType.Worksheet && o.worksheet;
    });

    var raw = wsObjects.length
      ? wsObjects.map(function (o) { return { name: o.name, worksheet: o.worksheet }; })
      : dashboard.worksheets.map(function (ws) { return { name: ws.name, worksheet: ws }; });

    items = raw.map(function (x, i) {
      return { id: 'ws-' + i, name: x.name, worksheet: x.worksheet, rowCount: null, limited: false, error: false, checked: true };
    });

    setDashboardBadge(dashboardName, items.length);
    setDefaultFilename(dashboardName);
    loadPrefs();
    renderList();
    bindEvents();
    fetchRowCounts();
    setTimeout(function () { var s = document.getElementById('search'); if (s) s.focus(); }, 60);

    // Auto-export if requested via URL param
    if (window.location.search.indexOf('auto=1') !== -1) {
      setTimeout(function () { runExport(); }, 400);
    }
  }).catch(function (err) {
    showError('Ошибка инициализации: ' + (err && err.message ? err.message : String(err)));
  });

  // ── Row count preview ─────────────────────────────────────────────────────
  function fetchRowCounts() {
    items.forEach(function (item) {
      item.worksheet.getSummaryDataAsync({ ignoreSelection: true, maxRows: 1 })
        .then(function (dt) {
          item.rowCount = dt.totalRowCount;
          item.limited  = dt.isTotalRowCountLimited;
          updateBadgeFor(item);
          updateFooterTotals();
        })
        .catch(function () {
          item.error = true;
          updateBadgeFor(item);
        });
    });
  }

  function updateBadgeFor(item) {
    var badge = document.querySelector('.ws-count[data-id="' + item.id + '"]');
    if (!badge) return;
    if (item.error) { badge.textContent = '—'; badge.classList.add('is-err'); return; }
    badge.textContent = fmtCount(item.rowCount, item.limited);
  }

  // ── Render list ───────────────────────────────────────────────────────────
  function renderList() {
    var q = (document.getElementById('search').value || '').toLowerCase().trim();
    var list = document.getElementById('ws-list');
    // Sync DOM checkbox state back to items before re-render (in case caller didn't).
    syncCheckedFromDom();
    list.innerHTML = '';

    var visible = items.filter(function (it) {
      return !q || it.name.toLowerCase().indexOf(q) !== -1;
    });

    if (!visible.length) {
      list.innerHTML =
        '<div class="empty-state">' +
          '<div class="empty-icon">' + (q ? '🔍' : '📊') + '</div>' +
          '<div class="empty-title">' + (q ? 'Ничего не найдено' : 'Нет визуализаций') + '</div>' +
          (q ? '<div class="empty-desc">Попробуйте изменить запрос</div>' : '') +
        '</div>';
      updateBtn();
      updateSearchStats(0, 0);
      return;
    }

    var draggable = !q;
    visible.forEach(function (item) {
      var el = document.createElement('div');
      el.className = 'ws-item';
      el.setAttribute('data-id', item.id);
      if (draggable) el.setAttribute('draggable', 'true');

      var checked = !!item.checked;
      var handle  = draggable
        ? '<svg viewBox="0 0 8 14" width="8" height="14" aria-hidden="true"><circle cx="2" cy="3"  r="1.2"/><circle cx="6" cy="3"  r="1.2"/><circle cx="2" cy="7"  r="1.2"/><circle cx="6" cy="7"  r="1.2"/><circle cx="2" cy="11" r="1.2"/><circle cx="6" cy="11" r="1.2"/></svg>'
        : '';

      el.innerHTML =
        '<span class="drag-handle" title="Перетащить">' + handle + '</span>' +
        '<label class="ws-check-wrap" title="' + escHtml(item.name) + '">' +
          '<input type="checkbox" class="ws-check" data-id="' + item.id + '"' + (checked ? ' checked' : '') + '>' +
        '</label>' +
        '<span class="ws-name" title="' + escHtml(item.name) + '">' + highlight(item.name, q) + '</span>' +
        '<span class="ws-count" data-id="' + item.id + '">' +
          (item.error ? '—'
            : (item.rowCount !== null ? fmtCount(item.rowCount, item.limited) : '<span class="count-dot"></span>')) +
        '</span>' +
        '<button class="copy-btn" data-id="' + item.id + '" title="Копировать TSV в буфер" aria-label="Копировать TSV">' +
          '<svg width="13" height="13" viewBox="0 0 14 14" fill="none">' +
            '<rect x="4" y="1" width="9" height="10" rx="1.5" stroke="currentColor" stroke-width="1.3"/>' +
            '<rect x="1" y="3.5" width="9" height="10" rx="1.5" fill="var(--copy-btn-bg, white)" stroke="currentColor" stroke-width="1.3"/>' +
            '<line x1="3.5" y1="6.5" x2="7.5" y2="6.5" stroke="currentColor" stroke-width="1"/>' +
            '<line x1="3.5" y1="9" x2="7.5" y2="9" stroke="currentColor" stroke-width="1"/>' +
          '</svg>' +
        '</button>';
      list.appendChild(el);
    });

    updateBtn();
    updateSearchStats(visible.length, items.length);
  }

  function highlight(name, q) {
    if (!q) return escHtml(name);
    var lower = name.toLowerCase();
    var start = lower.indexOf(q);
    if (start === -1) return escHtml(name);
    return escHtml(name.slice(0, start)) +
      '<mark class="hl">' + escHtml(name.slice(start, start + q.length)) + '</mark>' +
      escHtml(name.slice(start + q.length));
  }

  function syncCheckedFromDom() {
    var byId = {};
    items.forEach(function (it) { byId[it.id] = it; });
    document.querySelectorAll('.ws-check').forEach(function (cb) {
      var it = byId[cb.getAttribute('data-id')];
      if (it) it.checked = !!cb.checked;
    });
  }

  function updateSearchStats(visible, total) {
    var el = document.getElementById('search-stats');
    if (!el) return;
    el.textContent = (visible < total) ? (visible + ' из ' + total) : '';
  }

  // ── Drag & Drop ───────────────────────────────────────────────────────────
  function enableDragDrop() {
    var list = document.getElementById('ws-list');
    var dragSrc = null;
    var dropTarget = null;
    var dropBefore = true;
    var autoScrollRAF = null;

    list.addEventListener('dragstart', function (e) { e.preventDefault(); });

    function clearIndicators() {
      list.querySelectorAll('.drop-above,.drop-below').forEach(function (el) {
        el.classList.remove('drop-above', 'drop-below');
      });
    }

    function autoscroll(clientY) {
      if (autoScrollRAF) cancelAnimationFrame(autoScrollRAF);
      var r = list.getBoundingClientRect();
      var edge = 32;
      var speed = 0;
      if (clientY < r.top + edge) speed = -Math.max(4, (r.top + edge - clientY) / 3);
      else if (clientY > r.bottom - edge) speed = Math.max(4, (clientY - (r.bottom - edge)) / 3);
      if (speed) {
        list.scrollTop += speed;
        autoScrollRAF = requestAnimationFrame(function () { autoscroll(clientY); });
      }
    }

    function onMove(e) {
      var y = e.clientY !== undefined ? e.clientY : (e.touches && e.touches[0] ? e.touches[0].clientY : 0);
      clearIndicators();
      dropTarget = null;
      var wsItems = list.querySelectorAll('.ws-item');
      for (var i = 0; i < wsItems.length; i++) {
        if (wsItems[i] === dragSrc) continue;
        var r = wsItems[i].getBoundingClientRect();
        if (y >= r.top && y <= r.bottom) {
          dropTarget = wsItems[i];
          dropBefore = y < r.top + r.height / 2;
          dropTarget.classList.add(dropBefore ? 'drop-above' : 'drop-below');
          break;
        }
      }
      autoscroll(y);
      if (e.cancelable) e.preventDefault();
    }

    function onUp() {
      document.removeEventListener('mousemove', onMove);
      document.removeEventListener('mouseup', onUp);
      document.removeEventListener('touchmove', onMove);
      document.removeEventListener('touchend', onUp);
      document.body.classList.remove('dragging-active');
      if (autoScrollRAF) { cancelAnimationFrame(autoScrollRAF); autoScrollRAF = null; }
      clearIndicators();
      if (dragSrc) dragSrc.classList.remove('dragging');
      if (dragSrc && dropTarget) {
        list.insertBefore(dragSrc, dropBefore ? dropTarget : dropTarget.nextSibling);
        syncOrder();
        savePrefs();
      }
      dragSrc = null;
      dropTarget = null;
    }

    function start(e, target) {
      dragSrc = target;
      target.classList.add('dragging');
      document.body.classList.add('dragging-active');
      document.addEventListener('mousemove', onMove);
      document.addEventListener('mouseup', onUp);
      document.addEventListener('touchmove', onMove, { passive: false });
      document.addEventListener('touchend', onUp);
      if (e.cancelable) e.preventDefault();
    }

    list.addEventListener('mousedown', function (e) {
      if (e.button !== 0) return;
      if (!e.target.closest('.drag-handle')) return;
      var item = e.target.closest('.ws-item');
      if (!item || !item.hasAttribute('draggable')) return;
      start(e, item);
    });

    list.addEventListener('touchstart', function (e) {
      if (!e.target.closest('.drag-handle')) return;
      var item = e.target.closest('.ws-item');
      if (!item || !item.hasAttribute('draggable')) return;
      start(e, item);
    }, { passive: false });
  }

  function syncOrder() {
    var newItems = [];
    document.querySelectorAll('.ws-item').forEach(function (el) {
      var id = el.getAttribute('data-id');
      var it = items.filter(function (x) { return x.id === id; })[0];
      if (it) newItems.push(it);
    });
    // Include any hidden-by-search items at the end preserving their prior order
    items.forEach(function (it) { if (newItems.indexOf(it) === -1) newItems.push(it); });
    items = newItems;
  }

  // ── Events ────────────────────────────────────────────────────────────────
  function bindEvents() {
    enableDragDrop();

    document.getElementById('select-all').addEventListener('click', function () {
      // Only affect currently visible items so that search + Все is scoped.
      var visIds = getVisibleIdSet();
      items.forEach(function (it) { if (visIds.has(it.id)) it.checked = true; });
      document.querySelectorAll('.ws-check').forEach(function (cb) { cb.checked = true; });
      afterSelectionChange();
    });
    document.getElementById('deselect-all').addEventListener('click', function () {
      var visIds = getVisibleIdSet();
      items.forEach(function (it) { if (visIds.has(it.id)) it.checked = false; });
      document.querySelectorAll('.ws-check').forEach(function (cb) { cb.checked = false; });
      afterSelectionChange();
    });

    document.getElementById('ws-list').addEventListener('change', function (e) {
      var cb = e.target && e.target.classList && e.target.classList.contains('ws-check') ? e.target : null;
      if (cb) {
        var id = cb.getAttribute('data-id');
        var it = items.filter(function (x) { return x.id === id; })[0];
        if (it) it.checked = !!cb.checked;
      }
      afterSelectionChange();
    });

    var searchInput = document.getElementById('search');
    searchInput.addEventListener('input', renderList);
    var clearBtn = document.getElementById('search-clear');
    if (clearBtn) clearBtn.addEventListener('click', function () {
      searchInput.value = ''; renderList(); searchInput.focus();
    });

    document.querySelectorAll('.fmt-btn').forEach(function (btn) {
      btn.addEventListener('click', function () {
        exportFormat = this.getAttribute('data-fmt');
        document.querySelectorAll('.fmt-btn').forEach(function (b) {
          b.classList.remove('active');
          b.setAttribute('aria-pressed', 'false');
        });
        this.classList.add('active');
        this.setAttribute('aria-pressed', 'true');
        document.querySelector('.filename-ext').textContent = exportFormat === 'csv' ? '.zip' : '.xlsx';
        var xlsxOnly = exportFormat === 'xlsx';
        setOptDisabled('opt-freeze', !xlsxOnly);
        setOptDisabled('opt-autofit', !xlsxOnly);
        savePrefs();
      });
    });

    document.getElementById('ws-list').addEventListener('click', function (e) {
      var btn = e.target.closest('.copy-btn');
      if (btn) {
        e.preventDefault(); e.stopPropagation();
        copySheet(btn.getAttribute('data-id'), btn);
      }
    });

    document.getElementById('export-btn').addEventListener('click', function () {
      // After a successful export the button becomes a "close" action so the
      // browser download / native Save dialog is not aborted by closing early.
      if (pendingClosePayload) {
        tableau.extensions.ui.closeDialog(pendingClosePayload);
        return;
      }
      runExport();
    });
    document.getElementById('cancel-btn').addEventListener('click', closeDialog);
    var cancelExp = document.getElementById('cancel-export-btn');
    if (cancelExp) cancelExp.addEventListener('click', function () { exportState.cancelled = true; });

    var resetBtn = document.getElementById('reset-btn');
    if (resetBtn) resetBtn.addEventListener('click', resetPrefs);

    var filenameInput = document.getElementById('filename');
    filenameInput.addEventListener('input', function () {
      filenameInput.value = sanitizeFilename(filenameInput.value);
    });

    ['opt-summary', 'opt-freeze', 'opt-autofit', 'opt-bom', 'opt-typed', 'opt-skip-errors'].forEach(function (id) {
      var el = document.getElementById(id);
      if (el) el.addEventListener('change', savePrefs);
    });
    document.querySelectorAll('input[name="dtype"]').forEach(function (r) {
      r.addEventListener('change', savePrefs);
    });

    // Keyboard shortcuts
    document.addEventListener('keydown', function (e) {
      if (exportState.running) {
        if (e.key === 'Escape') { exportState.cancelled = true; e.preventDefault(); }
        return;
      }
      if (e.key === 'Escape') { e.preventDefault(); closeDialog(); return; }
      if ((e.ctrlKey || e.metaKey) && e.key === 'Enter') {
        e.preventDefault();
        var btn = document.getElementById('export-btn');
        if (!btn.disabled) btn.click();
      }
      if ((e.ctrlKey || e.metaKey) && (e.key === 'a' || e.key === 'A') && e.target.id === 'search') {
        // Ctrl+A in search → select all visible
        e.preventDefault();
        document.querySelectorAll('.ws-check').forEach(function (cb) { cb.checked = true; });
        afterSelectionChange();
      }
    });
  }

  function afterSelectionChange() {
    // Changing the selection means the user wants to export again — drop the
    // "close" state so the button reverts to a normal export action.
    pendingClosePayload = null;
    updateBtn();
    updateFooterTotals();
  }

  function setOptDisabled(id, disabled) {
    var el = document.getElementById(id);
    if (!el) return;
    el.disabled = disabled;
    var wrap = el.closest('.opt-item');
    if (wrap) wrap.classList.toggle('disabled', disabled);
  }

  function updateBtn() {
    if (pendingClosePayload) return; // keep the "✓ Готово — закрыть" state intact
    var count = items.filter(function (it) { return it.checked; }).length;
    var btn = document.getElementById('export-btn');
    btn.disabled = count === 0;
    var label = count === 0 ? 'Выберите визы'
      : count === 1 ? 'Экспорт 1 листа'
      : 'Экспорт ' + count + ' ' + pluralSheets(count);
    var kbdHint = count > 0
      ? '<span class="kbd-hint"><kbd class="kbd-key">Ctrl</kbd><kbd class="kbd-key">Enter</kbd></span>'
      : '';
    btn.innerHTML = '<span>' + label + '</span>' + kbdHint;
  }

  function markExportDone(payload) {
    pendingClosePayload = payload;
    var btn = document.getElementById('export-btn');
    if (!btn) return;
    btn.disabled = false;
    btn.classList.add('is-done');
    btn.innerHTML = '<span>✓ Готово — закрыть</span>';
  }

  function getCheckedItems() {
    syncCheckedFromDom();
    return items.filter(function (it) { return !!it.checked; });
  }

  function getVisibleIdSet() {
    var s = new Set();
    document.querySelectorAll('.ws-item').forEach(function (el) { s.add(el.getAttribute('data-id')); });
    return s;
  }

  function updateFooterTotals() {
    var totalEl = document.getElementById('footer-total');
    if (!totalEl) return;
    var sel = getCheckedItems();
    var total = 0;
    var hasUnknown = false;
    var hasLimited = false;
    sel.forEach(function (it) {
      if (it.rowCount === null) { hasUnknown = true; return; }
      total += it.rowCount;
      if (it.limited) hasLimited = true;
    });
    if (!sel.length) { totalEl.textContent = ''; totalEl.classList.remove('warn'); return; }
    var prefix = hasLimited ? '>' : '';
    var suffix = hasUnknown ? ' + …' : '';
    totalEl.textContent = '~' + prefix + total.toLocaleString('ru-RU') + ' стр.' + suffix;
    totalEl.classList.toggle('warn', total > 200000);
  }

  // ── Copy to clipboard ─────────────────────────────────────────────────────
  function copySheet(id, btn) {
    var item = items.filter(function (x) { return x.id === id; })[0];
    if (!item) return;
    btn.classList.add('copying');
    item.worksheet.getSummaryDataAsync({ ignoreSelection: true, maxRows: 0 })
      .then(function (dt) {
        var arr = dtToArray(dt, false);
        var tsv = arr.map(function (row) {
          return row.map(function (c) {
            return String(c === null || c === undefined ? '' : c).replace(/\t/g, '  ').replace(/\r?\n/g, ' ');
          }).join('\t');
        }).join('\n');
        return clipboardWrite(tsv).then(function () { return arr.length - 1; });
      })
      .then(function (n) {
        btn.classList.remove('copying');
        btn.classList.add('copied');
        var oldTitle = btn.title;
        btn.title = 'Скопировано ' + n + ' стр.';
        showToast('✓ Скопировано ' + n.toLocaleString('ru-RU') + ' стр. — «' + item.name + '»');
        setTimeout(function () {
          btn.classList.remove('copied');
          btn.title = 'Копировать TSV в буфер';
        }, 2200);
      })
      .catch(function (err) {
        btn.classList.remove('copying');
        showToast('✗ Не удалось скопировать: ' + (err && err.message ? err.message : 'ошибка'), true);
      });
  }

  function clipboardWrite(text) {
    return new Promise(function (resolve, reject) {
      var ta = document.createElement('textarea');
      ta.value = text;
      ta.setAttribute('readonly', '');
      ta.style.cssText = 'position:fixed;top:-9999px;left:-9999px;opacity:0';
      document.body.appendChild(ta);
      ta.focus();
      ta.select();
      var ok = false;
      try { ok = document.execCommand('copy'); } catch (e) {}
      document.body.removeChild(ta);
      if (ok) { resolve(); return; }
      if (navigator.clipboard && navigator.clipboard.writeText) {
        navigator.clipboard.writeText(text).then(resolve, reject);
      } else {
        reject(new Error('Clipboard not available'));
      }
    });
  }

  // ── Preferences ───────────────────────────────────────────────────────────
  var PREF_KEY = 'tbl-excel-export-prefs-v3';

  function savePrefs() {
    try {
      localStorage.setItem(PREF_KEY, JSON.stringify({
        dtype:      getRadio('dtype') || 'agg',
        format:     exportFormat,
        summary:    isChecked('opt-summary'),
        freeze:     isChecked('opt-freeze'),
        autofit:    isChecked('opt-autofit'),
        bom:        isChecked('opt-bom'),
        typed:      isChecked('opt-typed'),
        skipErrors: isChecked('opt-skip-errors'),
        order:      items.map(function (i) { return i.name; })
      }));
      // Save checked state if remember is on
      if (extGet('dlgRemember', 'false') === 'true') {
        var remKey = 'tbl-export-checked-' + dashboardName;
        var checked = items.filter(function (it) { return it.checked; }).map(function (it) { return it.name; });
        localStorage.setItem(remKey, JSON.stringify(checked));
      }
    } catch (e) {}
  }

  function loadPrefs() {
    try {
      var p = JSON.parse(localStorage.getItem(PREF_KEY) || '{}');

      // Fall back to configure-dialog defaults when no saved prefs
      var dtype  = p.dtype  || extGet('expDtype',  'agg');
      var format = p.format || extGet('expFormat', 'xlsx');

      var r = document.querySelector('input[name="dtype"][value="' + dtype + '"]');
      if (r) r.checked = true;

      setChecked('opt-summary',     p.summary);
      setChecked('opt-freeze',      p.freeze);
      setChecked('opt-autofit',     p.autofit);
      setChecked('opt-bom',         p.bom, true);
      setChecked('opt-typed',       p.typed, true);
      setChecked('opt-skip-errors', p.skipErrors, true);

      var fBtn = document.querySelector('.fmt-btn[data-fmt="' + format + '"]');
      if (fBtn) fBtn.click();

      if (Array.isArray(p.order) && p.order.length) {
        var byName = {};
        items.forEach(function (it) { byName[it.name] = it; });
        var reordered = [];
        p.order.forEach(function (n) { if (byName[n] && reordered.indexOf(byName[n]) === -1) reordered.push(byName[n]); });
        items.forEach(function (it) { if (reordered.indexOf(it) === -1) reordered.push(it); });
        items = reordered;
      }

      // Restore remembered checked state
      if (extGet('dlgRemember', 'false') === 'true') {
        var remKey = 'tbl-export-checked-' + dashboardName;
        var saved  = JSON.parse(localStorage.getItem(remKey) || 'null');
        if (saved && Array.isArray(saved)) {
          var savedSet = {};
          saved.forEach(function (n) { savedSet[n] = true; });
          items.forEach(function (it) { it.checked = !!savedSet[it.name]; });
        }
      }
    } catch (e) {}
  }

  function resetPrefs() {
    if (!confirm('Сбросить все настройки экспорта?')) return;
    try { localStorage.removeItem(PREF_KEY); } catch (e) {}
    window.location.reload();
  }

  function setChecked(id, val, dflt) {
    var el = document.getElementById(id);
    if (!el) return;
    if (val !== undefined) el.checked = !!val;
    else if (dflt !== undefined) el.checked = !!dflt;
  }
  function isChecked(id) { var el = document.getElementById(id); return el ? !!el.checked : false; }
  function getRadio(name) { var el = document.querySelector('input[name="' + name + '"]:checked'); return el ? el.value : null; }

  // ── Export ────────────────────────────────────────────────────────────────
  function runExport() {
    var selected = getCheckedItems();
    if (!selected.length) return;

    var isAgg      = getRadio('dtype') === 'agg';
    var doSummary  = isChecked('opt-summary');
    var doFreeze   = isChecked('opt-freeze')   && exportFormat === 'xlsx';
    var doAutofit  = isChecked('opt-autofit')  && exportFormat === 'xlsx';
    var addBom     = isChecked('opt-bom');
    var typedCells = isChecked('opt-typed');
    var skipErrors = isChecked('opt-skip-errors');

    var rawName    = (document.getElementById('filename').value || '').trim() || 'export';
    var filename   = rawName + (exportFormat === 'csv' ? '.zip' : '.xlsx');

    hideError();
    pendingClosePayload = null;
    exportState.running = true;
    exportState.cancelled = false;
    initStatusPanel(selected);
    var overlay = document.getElementById('loading-overlay');
    overlay.style.display = 'flex';
    requestAnimationFrame(function () { overlay.classList.add('visible'); });

    var wb        = exportFormat === 'xlsx' ? XLSX.utils.book_new() : null;
    var zip       = exportFormat === 'csv'  ? new JSZip() : null;
    var usedNames = {};
    var meta      = [];
    var totalRows = 0;
    var startedAt = Date.now();
    var errors    = [];

    var chain = Promise.resolve();
    selected.forEach(function (item, pos) {
      chain = chain.then(function () {
        if (exportState.cancelled) throw new Error('__CANCELLED__');
        setSheetStatus(pos, 'processing');
        setProgress(pos, selected.length, startedAt);

        return fetchData(item.worksheet, isAgg).then(function (bundle) {
          var rows = bundle.rows;
          var cols = bundle.cols;
          var dataRows = Math.max(0, rows.length - 1);
          totalRows += dataRows;
          var sheetName = uniqueName(item.name, usedNames);

          var csvSep = extGet('expCsvSep', ',');
          var decSep = extGet('expDecSep', '.');

          if (exportFormat === 'xlsx') {
            var xlSheet = buildSheet(rows, cols, typedCells);
            if (doAutofit) xlSheet['!cols'] = calcColWidths(rows);
            if (doFreeze) applyFreeze(xlSheet);
            XLSX.utils.book_append_sheet(wb, xlSheet, sheetName);
          } else {
            var csv = XLSX.utils.sheet_to_csv(buildSheet(rows, cols, typedCells, decSep), { blankrows: false, FS: csvSep });
            if (addBom) csv = '﻿' + csv;
            zip.file(sheetName + '.csv', csv);
          }

          meta.push({ name: item.name, sheetName: sheetName, rows: dataRows, dtype: isAgg ? 'Агрегированные' : 'Исходные' });
          setSheetStatus(pos, 'done', dataRows);
          setProgress(pos + 1, selected.length, startedAt);
        }).catch(function (err) {
          if (err && err.message === '__CANCELLED__') throw err;
          errors.push({ name: item.name, error: err && err.message ? err.message : 'ошибка' });
          if (skipErrors) {
            setSheetStatus(pos, 'error');
            setProgress(pos + 1, selected.length, startedAt);
            return; // continue
          }
          setSheetStatus(pos, 'error');
          throw err;
        });
      });
    });

    chain.then(function () {
      if (exportState.cancelled) throw new Error('__CANCELLED__');
      if (!meta.length) throw new Error('Ни одна виза не была успешно выгружена');

      if (doSummary) {
        var sumSheet = buildSummarySheet(meta, errors);
        if (doFreeze) applyFreeze(sumSheet);
        if (exportFormat === 'xlsx') {
          wb.SheetNames.unshift('Сводка');
          wb.Sheets['Сводка'] = sumSheet;
        } else {
          var scsv = XLSX.utils.sheet_to_csv(sumSheet);
          if (addBom) scsv = '﻿' + scsv;
          zip.file('00_Сводка.csv', scsv);
        }
      }

      if (exportFormat === 'xlsx') {
        XLSX.writeFile(wb, filename);
        return Promise.resolve();
      }
      return zip.generateAsync({ type: 'blob' }).then(function (blob) {
        var url = URL.createObjectURL(blob);
        var a   = document.createElement('a');
        a.href = url; a.download = filename;
        document.body.appendChild(a); a.click(); document.body.removeChild(a);
        URL.revokeObjectURL(url);
      });
    }).then(function () {
      hideOverlay();
      exportState.running = false;
      var msg = '✓ Экспортировано ' + meta.length + ' ' + pluralSheets(meta.length) +
        ' · ' + totalRows.toLocaleString('ru-RU') + ' стр. · ' + filename;
      if (errors.length) msg += ' · пропущено ' + errors.length;
      showToast(msg);
      // Do NOT auto-close: the browser download / native "Save as" dialog is still
      // open, and destroying this webview would abort it. Turn the button into an
      // explicit close action instead — the user closes once the file is saved.
      markExportDone(JSON.stringify({
        sheets: meta.length, rows: totalRows, filename: filename, skipped: errors.length
      }));
    }).catch(function (err) {
      hideOverlay();
      exportState.running = false;
      if (err && err.message === '__CANCELLED__') {
        showToast('Экспорт отменён', true);
        return;
      }
      showError('Ошибка экспорта: ' + (err && err.message ? err.message : String(err)));
      console.error(err);
    });
  }

  function hideOverlay() {
    var overlay = document.getElementById('loading-overlay');
    overlay.classList.remove('visible');
    setTimeout(function () { overlay.style.display = 'none'; }, 220);
  }

  // ── Sheet building with types ─────────────────────────────────────────────
  function buildSheet(rows, cols, typed, decSep) {
    if (!typed) return XLSX.utils.aoa_to_sheet(rows);
    var ws = {};
    if (!rows.length) { ws['!ref'] = 'A1'; return ws; }
    var nRows = rows.length;
    var nCols = rows[0].length;
    var colTypes = (cols || []).map(function (c) { return detectType(c && c.dataType); });

    for (var r = 0; r < nRows; r++) {
      for (var c = 0; c < nCols; c++) {
        var v = rows[r][c];
        var ref = XLSX.utils.encode_cell({ r: r, c: c });
        if (r === 0) {
          ws[ref] = { t: 's', v: String(v == null ? '' : v) };
          continue;
        }
        if (v === null || v === undefined || v === '') { continue; }
        var type = colTypes[c] || 'auto';
        ws[ref] = coerceCell(v, type, decSep);
      }
    }
    ws['!ref'] = XLSX.utils.encode_range({ s: { r: 0, c: 0 }, e: { r: nRows - 1, c: Math.max(0, nCols - 1) } });
    return ws;
  }

  function detectType(dataType) {
    switch ((dataType || '').toLowerCase()) {
      case 'int':
      case 'integer':
      case 'float':
      case 'number':
      case 'decimal':
        return 'number';
      case 'date':
        return 'date';
      case 'date-time':
      case 'datetime':
        return 'datetime';
      case 'bool':
      case 'boolean':
        return 'boolean';
      case 'string':
        return 'string';
    }
    return 'auto';
  }

  var DATE_FMT_MAP = {
    'YYYY-MM-DD': { d: 'yyyy-mm-dd',          dt: 'yyyy-mm-dd hh:mm:ss' },
    'DD.MM.YYYY': { d: 'dd.mm.yyyy',          dt: 'dd.mm.yyyy hh:mm:ss' },
    'MM/DD/YYYY': { d: 'mm/dd/yyyy',          dt: 'mm/dd/yyyy hh:mm:ss' },
    'DD/MM/YYYY': { d: 'dd/mm/yyyy',          dt: 'dd/mm/yyyy hh:mm:ss' }
  };

  function coerceCell(v, type, decSep) {
    if (type === 'string') return { t: 's', v: String(v) };
    if (type === 'boolean') {
      if (typeof v === 'boolean') return { t: 'b', v: v };
      var s = String(v).toLowerCase();
      if (s === 'true' || s === 'истина' || s === '1') return { t: 'b', v: true };
      if (s === 'false' || s === 'ложь' || s === '0') return { t: 'b', v: false };
      return { t: 's', v: String(v) };
    }
    if (type === 'number') {
      var n = Number(v);
      if (!isNaN(n) && isFinite(n) && v !== '' && v !== null) {
        // For CSV with comma decimal sep, output as string to preserve separator
        if (decSep === ',') return { t: 's', v: String(n).replace('.', ',') };
        return { t: 'n', v: n };
      }
      return { t: 's', v: String(v) };
    }
    if (type === 'date' || type === 'datetime') {
      var d = v instanceof Date ? v : new Date(v);
      if (!isNaN(d.getTime())) {
        var fmtKey = extGet('expDateFmt', 'YYYY-MM-DD');
        var fmts   = DATE_FMT_MAP[fmtKey] || DATE_FMT_MAP['YYYY-MM-DD'];
        return { t: 'd', v: d, z: type === 'date' ? fmts.d : fmts.dt };
      }
      return { t: 's', v: String(v) };
    }
    // auto
    if (typeof v === 'number') {
      if (decSep === ',') return { t: 's', v: String(v).replace('.', ',') };
      return { t: 'n', v: v };
    }
    if (typeof v === 'boolean') return { t: 'b', v: v };
    return { t: 's', v: String(v) };
  }

  function applyFreeze(ws) {
    // Try both known SheetJS shapes for freeze/panes so it works across versions.
    ws['!freeze'] = { xSplit: 0, ySplit: 1 };
    ws['!views'] = [{ state: 'frozen', ySplit: 1, xSplit: 0, topLeftCell: 'A2' }];
  }

  // ── Status panel ──────────────────────────────────────────────────────────
  function initStatusPanel(selectedItems) {
    var list = document.getElementById('sheet-status-list');
    list.innerHTML = '';
    selectedItems.forEach(function (item, i) {
      var div = document.createElement('div');
      div.className = 'status-row pending';
      div.setAttribute('data-si', i);
      div.innerHTML =
        '<span class="status-icon-wrap">' + STATUS_ICON.pending + '</span>' +
        '<span class="status-name" title="' + escHtml(item.name) + '">' + escHtml(item.name) + '</span>' +
        '<span class="status-count"></span>';
      list.appendChild(div);
    });
    setProgress(0, selectedItems.length, Date.now());
  }

  function setSheetStatus(idx, state, rowCount) {
    var row = document.querySelector('.status-row[data-si="' + idx + '"]');
    if (!row) return;
    row.className = 'status-row ' + state;
    row.querySelector('.status-icon-wrap').innerHTML = STATUS_ICON[state] || STATUS_ICON.pending;
    if (rowCount !== undefined && rowCount !== null) {
      row.querySelector('.status-count').textContent = rowCount.toLocaleString('ru-RU') + ' стр.';
    }
    // Scroll into view
    var listEl = document.getElementById('sheet-status-list');
    if (listEl && state === 'processing') {
      var lr = row.getBoundingClientRect();
      var lb = listEl.getBoundingClientRect();
      if (lr.bottom > lb.bottom || lr.top < lb.top) {
        row.scrollIntoView({ block: 'nearest', behavior: 'smooth' });
      }
    }
  }

  function setProgress(done, total, startedAt) {
    var pct = total ? Math.round(done / total * 100) : 0;
    document.getElementById('progress-fill').style.width = pct + '%';
    document.getElementById('progress-text').textContent = done + ' / ' + total;
    var etaEl = document.getElementById('progress-eta');
    if (etaEl) {
      if (done > 0 && done < total && startedAt) {
        var elapsed = (Date.now() - startedAt) / 1000;
        var perItem = elapsed / done;
        var remaining = Math.round(perItem * (total - done));
        etaEl.textContent = remaining > 0 ? '~' + fmtDur(remaining) : '';
      } else {
        etaEl.textContent = '';
      }
    }
  }

  function fmtDur(s) {
    if (s < 60) return s + ' сек.';
    var m = Math.floor(s / 60), r = s % 60;
    return m + ' мин.' + (r ? ' ' + r + ' сек.' : '');
  }

  // ── Toast ─────────────────────────────────────────────────────────────────
  var toastHideTimer = null;
  function showToast(msg, isErr) {
    var toast = document.getElementById('toast');
    var msgEl = document.getElementById('toast-msg');
    msgEl.textContent = msg;
    toast.classList.toggle('toast-error', !!isErr);
    toast.style.display = 'flex';
    if (toastHideTimer) clearTimeout(toastHideTimer);
    requestAnimationFrame(function () { toast.classList.add('toast-visible'); });
    toastHideTimer = setTimeout(function () {
      toast.classList.remove('toast-visible');
      setTimeout(function () { toast.style.display = 'none'; }, 260);
    }, isErr ? 4500 : 3000);
  }

  // ── Data fetching ─────────────────────────────────────────────────────────
  function fetchData(worksheet, isAgg) {
    var maxRows = parseInt(extGet('expMaxRows', '0')) || 0;
    if (isAgg) {
      return worksheet.getSummaryDataAsync({ ignoreSelection: true, maxRows: maxRows })
        .then(function (dt) { return { rows: dtToArray(dt), cols: dt.columns }; });
    }
    return worksheet.getUnderlyingTablesAsync().then(function (tables) {
      if (!tables || !tables.length) return { rows: [['(нет данных)']], cols: [] };
      var t = tables[0];
      return worksheet.getUnderlyingTableDataAsync(t.id, { ignoreSelection: true, maxRows: maxRows })
        .then(function (dt) { return { rows: dtToArray(dt), cols: dt.columns }; });
    }).catch(function () {
      return worksheet.getUnderlyingDataAsync({ ignoreSelection: true, maxRows: maxRows })
        .then(function (dt) { return { rows: dtToArray(dt), cols: dt.columns }; });
    });
  }

  function dtToArray(dt) {
    var headers = dt.columns.map(function (c) { return c.fieldName; });
    return [headers].concat(dt.data.map(function (row) {
      return row.map(function (cell) {
        var v = cell.value;
        if (v === '%null%' || v === null || v === undefined) return null;
        return v;
      });
    }));
  }

  // ── Summary sheet ─────────────────────────────────────────────────────────
  function buildSummarySheet(meta, errors) {
    var now = new Date();
    var dateStr = now.toLocaleDateString('ru-RU') + ' ' + now.toLocaleTimeString('ru-RU', { hour: '2-digit', minute: '2-digit' });
    var aoa = [['Лист', 'Вкладка Excel', 'Строк', 'Тип данных']];

    meta.forEach(function (m) { aoa.push([m.name, m.sheetName, m.rows, m.dtype]); });

    if (errors && errors.length) {
      aoa.push(['', '', '', '']);
      aoa.push(['⚠ Ошибки:', '', '', '']);
      errors.forEach(function (e) { aoa.push([e.name, e.error, '', '']); });
    }

    aoa.push(['', '', '', '']);
    aoa.push(['Дата экспорта', dateStr, '', '']);
    aoa.push(['Дашборд', dashboardName || '—', '', '']);
    aoa.push(['Листов экспортировано', meta.length, '', '']);
    if (errors && errors.length) aoa.push(['Пропущено', errors.length, '', '']);

    var ws = XLSX.utils.aoa_to_sheet(aoa);
    meta.forEach(function (m, i) {
      var ref = XLSX.utils.encode_cell({ r: i + 1, c: 1 });
      if (ws[ref]) ws[ref].l = { Target: '#\'' + m.sheetName + '\'!A1', Tooltip: 'Перейти к ' + m.name };
    });
    ws['!cols'] = [{ wch: 34 }, { wch: 34 }, { wch: 12 }, { wch: 18 }];
    return ws;
  }

  // ── Utilities ─────────────────────────────────────────────────────────────
  function calcColWidths(data) {
    if (!data.length) return [];
    var w = data[0].map(function () { return 8; });
    var sample = Math.min(data.length, 200);
    for (var r = 0; r < sample; r++) {
      var row = data[r];
      if (!row) continue;
      for (var i = 0; i < row.length; i++) {
        var l = String(row[i] === null || row[i] === undefined ? '' : row[i]).length;
        if (l > w[i]) w[i] = Math.min(l + 1, 60);
      }
    }
    return w.map(function (v) { return { wch: v }; });
  }

  function uniqueName(name, used) {
    var clean = String(name || 'Лист').replace(/[\\\/\*\?\:\[\]]/g, '_').slice(0, 31).trim();
    if (!clean) clean = 'Лист';
    if (!used[clean]) { used[clean] = 1; return clean; }
    for (var n = 2; n <= 999; n++) {
      var s = ' (' + n + ')';
      var c = clean.slice(0, 31 - s.length) + s;
      if (!used[c]) { used[c] = 1; return c; }
    }
    var fallback = clean.slice(0, 27) + '_' + Object.keys(used).length;
    used[fallback] = 1;
    return fallback;
  }

  function setDefaultFilename(dashName) {
    var tpl = extGet('expFilename', '{dashboard}_{date}');
    var d   = new Date();
    var date = d.getFullYear() + pad2(d.getMonth() + 1) + pad2(d.getDate());
    var time = pad2(d.getHours()) + pad2(d.getMinutes());
    var result = tpl
      .replace(/\{dashboard\}/gi, sanitizeFilename(dashName || 'export') || 'export')
      .replace(/\{date\}/gi, date)
      .replace(/\{time\}/gi, time);
    document.getElementById('filename').value = sanitizeFilename(result) || 'export';
  }

  function sanitizeFilename(s) {
    return String(s || '').replace(/[<>:"/\\|?*\x00-\x1f]/g, '').replace(/\s+/g, ' ').trim().slice(0, 100);
  }

  function setDashboardBadge(name, count) {
    var el = document.getElementById('dashboard-badge');
    if (!el) return;
    var wsWord = pluralWord(count, 'виза', 'визы', 'виз');
    el.textContent = (name ? '«' + name + '» · ' : '') + count + ' ' + wsWord;
  }

  function fmtCount(n, limited) {
    if (n === null || n === undefined) return '';
    return (limited ? '>' : '') + n.toLocaleString('ru-RU') + ' стр.';
  }

  function pluralSheets(n) { return pluralWord(n, 'лист', 'листа', 'листов'); }

  function pluralWord(n, one, few, many) {
    var mod10 = n % 10, mod100 = n % 100;
    if (mod100 >= 11 && mod100 <= 14) return many;
    if (mod10 === 1) return one;
    if (mod10 >= 2 && mod10 <= 4) return few;
    return many;
  }

  function pad2(n) { return n < 10 ? '0' + n : '' + n; }

  function escHtml(s) {
    return String(s === null || s === undefined ? '' : s)
      .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;').replace(/'/g, '&#39;');
  }

  function showError(msg) {
    var el = document.getElementById('error-msg');
    el.textContent = msg;
    el.style.display = 'block';
    el.scrollIntoView({ block: 'nearest', behavior: 'smooth' });
  }
  function hideError() { document.getElementById('error-msg').style.display = 'none'; }

  function closeDialog() { tableau.extensions.ui.closeDialog(''); }
})();
