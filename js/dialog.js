(function () {
  var items = []; // { name, worksheet, rowCount, limited }
  var exportFormat = 'xlsx';

  var STATUS_ICON = {
    pending:    '<span class="s-dot"></span>',
    processing: '<span class="s-spin"></span>',
    done:  '<svg width="15" height="15" viewBox="0 0 15 15"><circle cx="7.5" cy="7.5" r="7" fill="#217346"/><path d="M4 7.5L6.5 10L11 5.5" stroke="white" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round" fill="none"/></svg>',
    error: '<svg width="15" height="15" viewBox="0 0 15 15"><circle cx="7.5" cy="7.5" r="7" fill="#e74c3c"/><path d="M5 5l5 5M10 5l-5 5" stroke="white" stroke-width="1.6" stroke-linecap="round"/></svg>'
  };

  // ── Init ──────────────────────────────────────────────────────────────────
  tableau.extensions.initializeDialogAsync().then(function () {
    var dashboard = tableau.extensions.dashboardContent.dashboard;
    var wsObjects = (dashboard.objects || []).filter(function (o) {
      return o.type === tableau.DashboardObjectType.Worksheet && o.worksheet;
    });

    items = wsObjects.length
      ? wsObjects.map(function (o) { return { name: o.name, worksheet: o.worksheet, rowCount: null, limited: false }; })
      : dashboard.worksheets.map(function (ws) { return { name: ws.name, worksheet: ws, rowCount: null, limited: false }; });

    setDefaultFilename(dashboard.name);
    loadPrefs();
    renderList();
    bindEvents();
    fetchRowCounts();
  }).catch(function (err) { showError('Ошибка инициализации: ' + err.message); });

  // ── Row count preview ─────────────────────────────────────────────────────
  function fetchRowCounts() {
    items.forEach(function (item, i) {
      item.worksheet.getSummaryDataAsync({ ignoreSelection: true, maxRows: 1 })
        .then(function (dt) {
          item.rowCount = dt.totalRowCount;
          item.limited  = dt.isTotalRowCountLimited;
          var badge = document.querySelector('.ws-count[data-idx="' + i + '"]');
          if (badge) badge.textContent = fmtCount(item.rowCount, item.limited);
        })
        .catch(function () {
          var badge = document.querySelector('.ws-count[data-idx="' + i + '"]');
          if (badge) badge.textContent = '';
        });
    });
  }

  // ── Render list ───────────────────────────────────────────────────────────
  function renderList() {
    var q   = (document.getElementById('search').value || '').toLowerCase().trim();
    var list = document.getElementById('ws-list');
    list.innerHTML = '';

    var visible = items.filter(function (it) {
      return !q || it.name.toLowerCase().indexOf(q) !== -1;
    });

    if (!visible.length) {
      list.innerHTML = '<p class="empty-state">' + (q ? 'Ничего не найдено.' : 'Нет визуализаций.') + '</p>';
      updateBtn();
      return;
    }

    var draggable = !q;
    visible.forEach(function (item) {
      var i = items.indexOf(item);
      var el = document.createElement('div');
      el.className = 'ws-item';
      if (draggable) el.setAttribute('draggable', 'true');
      el.innerHTML =
        '<span class="drag-handle">' + (draggable ? '⠿' : '') + '</span>' +
        '<label class="ws-check-wrap">' +
          '<input type="checkbox" class="ws-check" value="' + i + '" checked>' +
        '</label>' +
        '<span class="ws-name">' + escHtml(item.name) + '</span>' +
        '<span class="ws-count" data-idx="' + i + '">' +
          (item.rowCount !== null
            ? fmtCount(item.rowCount, item.limited)
            : '<span class="count-dot"></span>') +
        '</span>' +
        '<button class="copy-btn" data-idx="' + i + '" title="Копировать как TSV">' +
          '<svg width="13" height="13" viewBox="0 0 14 14" fill="none">' +
            '<rect x="4" y="1" width="9" height="10" rx="1.5" stroke="currentColor" stroke-width="1.3"/>' +
            '<rect x="1" y="3.5" width="9" height="10" rx="1.5" fill="white" stroke="currentColor" stroke-width="1.3"/>' +
            '<line x1="3.5" y1="6.5" x2="7.5" y2="6.5" stroke="currentColor" stroke-width="1"/>' +
            '<line x1="3.5" y1="9" x2="7.5" y2="9" stroke="currentColor" stroke-width="1"/>' +
          '</svg>' +
        '</button>';
      list.appendChild(el);
    });

    updateBtn();
  }

  // ── Drag & Drop ───────────────────────────────────────────────────────────
  // Uses mouse events instead of HTML5 DnD API — DnD API is unreliable in Tableau's iframe
  function enableDragDrop() {
    var list      = document.getElementById('ws-list');
    var dragSrc   = null;
    var dropTarget = null;
    var dropBefore = true;

    // Prevent browser native DnD from interfering
    list.addEventListener('dragstart', function (e) { e.preventDefault(); });

    function clearIndicators() {
      list.querySelectorAll('.drop-above,.drop-below').forEach(function (el) {
        el.classList.remove('drop-above', 'drop-below');
      });
    }

    function onMove(e) {
      clearIndicators();
      dropTarget = null;
      var wsItems = list.querySelectorAll('.ws-item');
      for (var i = 0; i < wsItems.length; i++) {
        if (wsItems[i] === dragSrc) continue;
        var r = wsItems[i].getBoundingClientRect();
        if (e.clientY >= r.top && e.clientY <= r.bottom) {
          dropTarget = wsItems[i];
          dropBefore = e.clientY < r.top + r.height / 2;
          dropTarget.classList.add(dropBefore ? 'drop-above' : 'drop-below');
          break;
        }
      }
    }

    function onUp() {
      document.removeEventListener('mousemove', onMove);
      document.removeEventListener('mouseup', onUp);
      clearIndicators();
      if (dragSrc) dragSrc.classList.remove('dragging');
      if (dragSrc && dropTarget) {
        list.insertBefore(dragSrc, dropBefore ? dropTarget : dropTarget.nextSibling);
        syncOrder();
      }
      dragSrc = null;
      dropTarget = null;
    }

    list.addEventListener('mousedown', function (e) {
      if (!e.target.closest('.drag-handle')) return;
      var item = e.target.closest('.ws-item');
      if (!item || !item.hasAttribute('draggable')) return;
      e.preventDefault();
      dragSrc = item;
      item.classList.add('dragging');
      document.addEventListener('mousemove', onMove);
      document.addEventListener('mouseup', onUp);
    });
  }

  function syncOrder() {
    var newItems = [];
    document.querySelectorAll('.ws-item').forEach(function (el, i) {
      var cb = el.querySelector('.ws-check');
      if (!cb) return;
      newItems.push(items[parseInt(cb.value, 10)]);
      cb.value = i;
      var c = el.querySelector('.ws-count');   if (c) c.setAttribute('data-idx', i);
      var b = el.querySelector('.copy-btn');   if (b) b.setAttribute('data-idx', i);
    });
    items = newItems;
  }

  // ── Events ────────────────────────────────────────────────────────────────
  function bindEvents() {
    enableDragDrop();
    document.getElementById('select-all').addEventListener('click', function () {
      document.querySelectorAll('.ws-check').forEach(function (cb) { cb.checked = true; });
      updateBtn();
    });
    document.getElementById('deselect-all').addEventListener('click', function () {
      document.querySelectorAll('.ws-check').forEach(function (cb) { cb.checked = false; });
      updateBtn();
    });
    document.getElementById('ws-list').addEventListener('change', updateBtn);
    document.getElementById('search').addEventListener('input', renderList);

    // Format toggle
    document.querySelectorAll('.fmt-btn').forEach(function (btn) {
      btn.addEventListener('click', function () {
        exportFormat = this.getAttribute('data-fmt');
        document.querySelectorAll('.fmt-btn').forEach(function (b) { b.classList.remove('active'); });
        this.classList.add('active');
        document.querySelector('.filename-ext').textContent = exportFormat === 'csv' ? '.zip' : '.xlsx';
        var xlsxOnly = exportFormat === 'xlsx';
        setOptDisabled('opt-style',      !xlsxOnly);
        setOptDisabled('opt-freeze',     !xlsxOnly);
        setOptDisabled('opt-screenshot', !xlsxOnly);
        savePrefs();
      });
    });

    // Copy buttons (delegated)
    document.getElementById('ws-list').addEventListener('click', function (e) {
      var btn = e.target.closest('.copy-btn');
      if (btn) { e.preventDefault(); e.stopPropagation(); copySheet(parseInt(btn.getAttribute('data-idx'), 10), btn); }
    });

    document.getElementById('export-btn').addEventListener('click', runExport);
    document.getElementById('cancel-btn').addEventListener('click', function () {
      tableau.extensions.ui.closeDialog('');
    });

    ['opt-summary', 'opt-style', 'opt-freeze', 'opt-screenshot'].forEach(function (id) {
      var el = document.getElementById(id);
      if (el) el.addEventListener('change', savePrefs);
    });
    document.querySelectorAll('input[name="dtype"]').forEach(function (r) {
      r.addEventListener('change', savePrefs);
    });
  }

  function setOptDisabled(id, disabled) {
    var el = document.getElementById(id);
    if (!el) return;
    el.disabled = disabled;
    el.closest('.opt-item').classList.toggle('disabled', disabled);
  }

  function updateBtn() {
    var count = document.querySelectorAll('.ws-check:checked').length;
    var btn   = document.getElementById('export-btn');
    btn.disabled = count === 0;
    btn.textContent = count === 0 ? 'Выберите визы'
      : count === 1 ? 'Экспорт 1 листа →'
      : 'Экспорт ' + count + ' листов →';
  }

  // ── Copy to clipboard ─────────────────────────────────────────────────────
  function copySheet(idx, btn) {
    var item = items[idx];
    if (!item) return;
    btn.classList.add('copying');
    item.worksheet.getSummaryDataAsync({ ignoreSelection: true, maxRows: 0 })
      .then(function (dt) {
        var arr = dtToArray(dt);
        var tsv = arr.map(function (row) {
          return row.map(function (c) {
            return String(c === null ? '' : c).replace(/\t/g, '  ').replace(/\n/g, ' ');
          }).join('\t');
        }).join('\n');
        return clipboardWrite(tsv);
      })
      .then(function () {
        btn.classList.remove('copying');
        btn.classList.add('copied');
        btn.title = 'Скопировано!';
        setTimeout(function () { btn.classList.remove('copied'); btn.title = 'Копировать как TSV'; }, 2200);
      })
      .catch(function () {
        btn.classList.remove('copying');
      });
  }

  function clipboardWrite(text) {
    // execCommand is more reliable inside iframes; async Clipboard API as fallback
    return new Promise(function (resolve, reject) {
      var ta = document.createElement('textarea');
      ta.value = text;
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
  var PREF_KEY = 'tbl-excel-export-prefs-v2';

  function savePrefs() {
    try {
      localStorage.setItem(PREF_KEY, JSON.stringify({
        dtype:   document.querySelector('input[name="dtype"]:checked').value,
        format:  exportFormat,
        summary:    document.getElementById('opt-summary').checked,
        style:      document.getElementById('opt-style').checked,
        freeze:     document.getElementById('opt-freeze').checked,
        screenshot: document.getElementById('opt-screenshot').checked
      }));
    } catch (e) {}
  }

  function loadPrefs() {
    try {
      var p = JSON.parse(localStorage.getItem(PREF_KEY) || '{}');
      if (p.dtype) {
        var r = document.querySelector('input[name="dtype"][value="' + p.dtype + '"]');
        if (r) r.checked = true;
      }
      if (p.summary    !== undefined) document.getElementById('opt-summary').checked    = p.summary;
      if (p.style      !== undefined) document.getElementById('opt-style').checked      = p.style;
      if (p.freeze     !== undefined) document.getElementById('opt-freeze').checked     = p.freeze;
      if (p.screenshot !== undefined) document.getElementById('opt-screenshot').checked = p.screenshot;
      if (p.format) {
        var fBtn = document.querySelector('.fmt-btn[data-fmt="' + p.format + '"]');
        if (fBtn) fBtn.click();
      }
    } catch (e) {}
  }

  // ── Export ────────────────────────────────────────────────────────────────
  function runExport() {
    var selected  = Array.from(document.querySelectorAll('.ws-check:checked'))
      .map(function (cb) { return parseInt(cb.value, 10); });
    var isAgg     = document.querySelector('input[name="dtype"]:checked').value === 'agg';
    var doSummary = document.getElementById('opt-summary').checked;
    var doStyle      = document.getElementById('opt-style').checked && exportFormat === 'xlsx';
    var doFreeze     = document.getElementById('opt-freeze').checked && exportFormat === 'xlsx';
    var doScreenshot = document.getElementById('opt-screenshot').checked && exportFormat === 'xlsx';
    var rawName   = document.getElementById('filename').value.trim() || 'export';
    var filename  = rawName + (exportFormat === 'csv' ? '.zip' : '.xlsx');

    hideError();
    initStatusPanel(selected.map(function (i) { return items[i]; }));
    document.getElementById('loading-overlay').style.display = 'flex';

    var wb        = exportFormat === 'xlsx' ? XLSX.utils.book_new() : null;
    var zip       = exportFormat === 'csv'  ? new JSZip() : null;
    var usedNames = {};
    var meta      = [];
    var totalRows = 0;

    // Start screenshots in parallel with data loading
    var screenshotMap = {}; // originalName → Promise<dataUrl|null>
    var xlsxNameMap   = {}; // originalName → xlsxSheetName
    if (doScreenshot) {
      selected.forEach(function (idx) {
        var item = items[idx];
        var ws   = item.worksheet;
        screenshotMap[item.name] = (typeof ws.getImageAsync === 'function')
          ? ws.getImageAsync().then(function (r) {
              return typeof r === 'string' ? r : (r && (r.url || r.imageData) || null);
            }).catch(function () { return null; })
          : Promise.resolve(null);
      });
    }

    var chain = Promise.resolve();
    selected.forEach(function (idx, pos) {
      chain = chain.then(function () {
        var item = items[idx];
        setSheetStatus(pos, 'processing');
        setProgress(pos, selected.length);

        return fetchData(item.worksheet, isAgg).then(function (rows) {
          var dataRows = Math.max(0, rows.length - 1);
          totalRows += dataRows;
          var sheetName = uniqueName(item.name, usedNames);
          xlsxNameMap[item.name] = sheetName;

          if (exportFormat === 'xlsx') {
            var xlSheet = XLSX.utils.aoa_to_sheet(rows);
            xlSheet['!cols'] = calcColWidths(rows);
            if (doFreeze) xlSheet['!freeze'] = { xSplit: 0, ySplit: 1 };
            if (doStyle)  applyStyles(xlSheet, false);
            XLSX.utils.book_append_sheet(wb, xlSheet, sheetName);
          } else {
            zip.file(sheetName + '.csv', XLSX.utils.sheet_to_csv(XLSX.utils.aoa_to_sheet(rows)));
          }

          meta.push({ name: item.name, sheetName: sheetName, rows: dataRows, dtype: isAgg ? 'Агрегированные' : 'Исходные' });
          setSheetStatus(pos, 'done', dataRows);
          setProgress(pos + 1, selected.length);
        }).catch(function (err) {
          setSheetStatus(pos, 'error');
          throw err;
        });
      });
    });

    chain.then(function () {
      if (doSummary) {
        var sumSheet = buildSummarySheet(meta);
        if (doStyle) applyStyles(sumSheet, true);
        if (doFreeze) sumSheet['!freeze'] = { xSplit: 0, ySplit: 1 };
        if (exportFormat === 'xlsx') {
          wb.SheetNames.unshift('Сводка');
          wb.Sheets['Сводка'] = sumSheet;
        } else {
          zip.file('00_Сводка.csv', XLSX.utils.sheet_to_csv(sumSheet));
        }
      }

      if (exportFormat === 'xlsx') {
        if (doScreenshot) {
          var shotEntries = selected.map(function (idx) {
            var origName = items[idx].name;
            return (screenshotMap[origName] || Promise.resolve(null)).then(function (dataUrl) {
              return { xlsxSheetName: xlsxNameMap[origName], dataUrl: dataUrl };
            });
          });
          return Promise.all(shotEntries).then(function (shots) {
            var valid = shots.filter(function (s) { return s.dataUrl && s.xlsxSheetName; });
            var buf   = XLSX.write(wb, { bookType: 'xlsx', type: 'array' });
            if (!valid.length) { saveArrayBuf(buf, filename); return; }
            return addImagesToXlsx(buf, valid, wb).then(function (finalBuf) {
              saveArrayBuf(finalBuf, filename);
            }).catch(function (err) {
              console.error('Screenshot embed failed:', err);
              saveArrayBuf(buf, filename);
            });
          });
        }
        XLSX.writeFile(wb, filename);
        return Promise.resolve();
      } else {
        return zip.generateAsync({ type: 'blob' }).then(function (blob) {
          var url = URL.createObjectURL(blob);
          var a   = document.createElement('a');
          a.href     = url;
          a.download = filename;
          document.body.appendChild(a);
          a.click();
          document.body.removeChild(a);
          URL.revokeObjectURL(url);
        });
      }
    }).then(function () {
      document.getElementById('loading-overlay').style.display = 'none';
      showToast(
        '✓ Экспортировано ' + selected.length + ' ' + pluralSheets(selected.length) +
        ' · ' + totalRows.toLocaleString() + ' строк · ' + filename
      );
      setTimeout(function () {
        tableau.extensions.ui.closeDialog(JSON.stringify({ sheets: selected.length, rows: totalRows, filename: filename }));
      }, 2200);
    }).catch(function (err) {
      document.getElementById('loading-overlay').style.display = 'none';
      showError('Ошибка экспорта: ' + err.message);
      console.error(err);
    });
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
        '<span class="status-name">' + escHtml(item.name) + '</span>' +
        '<span class="status-count"></span>';
      list.appendChild(div);
    });
    setProgress(0, selectedItems.length);
  }

  function setSheetStatus(idx, state, rowCount) {
    var row = document.querySelector('.status-row[data-si="' + idx + '"]');
    if (!row) return;
    row.className = 'status-row ' + state;
    row.querySelector('.status-icon-wrap').innerHTML = STATUS_ICON[state] || STATUS_ICON.pending;
    if (rowCount !== undefined) {
      row.querySelector('.status-count').textContent = rowCount.toLocaleString() + ' стр.';
    }
  }

  function setProgress(done, total) {
    document.getElementById('progress-fill').style.width = total ? Math.round(done / total * 100) + '%' : '0%';
    document.getElementById('progress-text').textContent = done + ' / ' + total;
  }

  // ── Toast ─────────────────────────────────────────────────────────────────
  function showToast(msg) {
    var toast = document.getElementById('toast');
    document.getElementById('toast-msg').textContent = msg;
    toast.style.display = 'flex';
    toast.classList.remove('toast-visible');
    setTimeout(function () { toast.classList.add('toast-visible'); }, 10);
  }

  // ── Data fetching ─────────────────────────────────────────────────────────
  function fetchData(worksheet, isAgg) {
    if (isAgg) {
      return worksheet.getSummaryDataAsync({ ignoreSelection: true, maxRows: 0 }).then(dtToArray);
    }
    return worksheet.getUnderlyingTablesAsync().then(function (tables) {
      if (!tables || !tables.length) return [['(нет данных)']];
      var rows = [];
      var chain = Promise.resolve();
      tables.forEach(function (table) {
        chain = chain.then(function () {
          return worksheet.getUnderlyingTableDataAsync(table.id, { ignoreSelection: true, maxRows: 0 })
            .then(function (dt) {
              var arr = dtToArray(dt);
              rows = rows.length ? rows.concat(arr.slice(1)) : arr;
            });
        });
      });
      return chain.then(function () { return rows; });
    }).catch(function () {
      return worksheet.getUnderlyingDataAsync({ ignoreSelection: true, maxRows: 0 }).then(dtToArray);
    });
  }

  function dtToArray(dt) {
    var headers = dt.columns.map(function (c) { return c.fieldName; });
    return [headers].concat(dt.data.map(function (row) {
      return row.map(function (cell) {
        var v = cell.value;
        return (v === '%null%' || v === null || v === undefined) ? null : v;
      });
    }));
  }

  // ── Screenshot helpers ────────────────────────────────────────────────────
  function saveArrayBuf(buf, filename) {
    var blob = new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    var url  = URL.createObjectURL(blob);
    var a    = document.createElement('a');
    a.href = url; a.download = filename;
    document.body.appendChild(a); a.click();
    document.body.removeChild(a);
    setTimeout(function () { URL.revokeObjectURL(url); }, 1500);
  }

  function addImagesToXlsx(xlsxBuf, screenshots, wb) {
    // screenshots: [{ xlsxSheetName, dataUrl }]
    return JSZip.loadAsync(xlsxBuf).then(function (zip) {
      return Promise.all([
        zip.file('xl/workbook.xml').async('string'),
        zip.file('xl/_rels/workbook.xml.rels').async('string')
      ]).then(function (xmls) {
        var wbXml = xmls[0], wbRelsXml = xmls[1];

        // Sheet name → rId
        var nameToRId = {};
        wbXml.replace(/<sheet\b[^>]+>/g, function (tag) {
          var nm  = (tag.match(/name="([^"]*)"/)  || [])[1];
          var rid = (tag.match(/r:id="([^"]*)"/)  || [])[1];
          if (nm && rid) nameToRId[nm] = rid;
        });
        // rId → file target
        var rIdToTarget = {};
        wbRelsXml.replace(/<Relationship\b[^>]+>/g, function (tag) {
          var id  = (tag.match(/Id="([^"]*)"/)     || [])[1];
          var tgt = (tag.match(/Target="([^"]*)"/) || [])[1];
          if (id && tgt) rIdToTarget[id] = tgt;
        });

        // Build embed list
        var toEmbed = [];
        screenshots.forEach(function (s, i) {
          if (!s.dataUrl) return;
          var rid = nameToRId[s.xlsxSheetName];
          if (!rid || !rIdToTarget[rid]) return;
          var sheetWs = wb.Sheets[s.xlsxSheetName];
          var range   = sheetWs && sheetWs['!ref']
            ? XLSX.utils.decode_range(sheetWs['!ref'])
            : { e: { c: 4, r: 10 } };
          // Place image below the data table, spanning its full width
          var numCols = range.e.c + 1;
          var numRows = range.e.r + 1;
          toEmbed.push({
            xlsxSheetName: s.xlsxSheetName,
            dataUrl:       s.dataUrl,
            sheetFile:     'xl/' + rIdToTarget[rid],
            imgIdx:        i + 1,
            startCol:      0,
            startRow:      numRows + 1,
            endCol:        Math.max(numCols, 8),
            endRow:        numRows + 23
          });
        });

        if (!toEmbed.length) return zip.generateAsync({ type: 'uint8array' });

        // Update [Content_Types].xml
        var ctPromise = zip.file('[Content_Types].xml').async('string').then(function (xml) {
          if (xml.indexOf('Extension="png"') === -1) {
            xml = xml.replace('</Types>', '<Default Extension="png" ContentType="image/png"/></Types>');
          }
          toEmbed.forEach(function (s) {
            var pn = '/xl/drawings/drawing' + s.imgIdx + '.xml';
            if (xml.indexOf(pn) === -1) {
              xml = xml.replace('</Types>',
                '<Override PartName="' + pn + '" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/></Types>');
            }
          });
          zip.file('[Content_Types].xml', xml);
        });

        // Per-sheet work
        var sheetPromises = toEmbed.map(function (s) {
          // Add image binary
          zip.file('xl/media/image' + s.imgIdx + '.png',
            s.dataUrl.replace(/^data:[^;]+;base64,/, ''), { base64: true });

          // Drawing XML — image placed below the data table
          zip.file('xl/drawings/drawing' + s.imgIdx + '.xml',
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
            '<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"' +
            ' xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">' +
            '<xdr:twoCellAnchor editAs="oneCell">' +
            '<xdr:from>' +
              '<xdr:col>' + s.startCol + '</xdr:col><xdr:colOff>0</xdr:colOff>' +
              '<xdr:row>' + s.startRow + '</xdr:row><xdr:rowOff>0</xdr:rowOff>' +
            '</xdr:from>' +
            '<xdr:to>' +
              '<xdr:col>' + s.endCol + '</xdr:col><xdr:colOff>0</xdr:colOff>' +
              '<xdr:row>' + s.endRow + '</xdr:row><xdr:rowOff>0</xdr:rowOff>' +
            '</xdr:to>' +
            '<xdr:pic>' +
              '<xdr:nvPicPr>' +
                '<xdr:cNvPr id="2" name="Picture 1"/>' +
                '<xdr:cNvPicPr><a:picLocks noChangeAspect="1"/></xdr:cNvPicPr>' +
              '</xdr:nvPicPr>' +
              '<xdr:blipFill>' +
                '<a:blip xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"' +
                ' r:embed="rId1"/>' +
                '<a:stretch><a:fillRect/></a:stretch>' +
              '</xdr:blipFill>' +
              '<xdr:spPr>' +
                '<a:xfrm><a:off x="0" y="0"/><a:ext cx="6858000" cy="3886200"/></a:xfrm>' +
                '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>' +
              '</xdr:spPr>' +
            '</xdr:pic>' +
            '<xdr:clientData/>' +
            '</xdr:twoCellAnchor>' +
            '</xdr:wsDr>'
          );

          // Drawing rels
          zip.file('xl/drawings/_rels/drawing' + s.imgIdx + '.xml.rels',
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
            '<Relationship Id="rId1"' +
            ' Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image"' +
            ' Target="../media/image' + s.imgIdx + '.png"/>' +
            '</Relationships>'
          );

          // Patch sheet XML + rels
          var sheetBase = s.sheetFile.replace(/.*\//, '');
          var sheetDir  = s.sheetFile.replace(/\/[^/]+$/, '');
          var relsPath  = sheetDir + '/_rels/' + sheetBase + '.rels';

          return zip.file(s.sheetFile).async('string').then(function (sheetXml) {
            var maxId = 0;
            sheetXml.replace(/rId(\d+)/g, function (_, n) {
              maxId = Math.max(maxId, parseInt(n, 10));
            });
            var drawingRId = 'rId' + (maxId + 1);

            if (sheetXml.indexOf('<drawing') === -1) {
              sheetXml = sheetXml.replace('</worksheet>',
                '<drawing r:id="' + drawingRId + '"/></worksheet>');
            }
            zip.file(s.sheetFile, sheetXml);

            var existingRels = zip.file(relsPath);
            return (existingRels ? existingRels.async('string') : Promise.resolve('')).then(function (relsXml) {
              var newRel = '<Relationship Id="' + drawingRId + '"' +
                ' Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing"' +
                ' Target="../drawings/drawing' + s.imgIdx + '.xml"/>';
              if (relsXml && relsXml.indexOf('Relationships') !== -1) {
                relsXml = relsXml.replace('</Relationships>', newRel + '</Relationships>');
              } else {
                relsXml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
                  '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
                  newRel + '</Relationships>';
              }
              zip.file(relsPath, relsXml);
            });
          });
        });

        return Promise.all([ctPromise].concat(sheetPromises)).then(function () {
          return zip.generateAsync({ type: 'uint8array' });
        });
      });
    });
  }

  // ── Excel styling ─────────────────────────────────────────────────────────
  function applyStyles(ws, isSummary) {
    var range    = XLSX.utils.decode_range(ws['!ref'] || 'A1');
    var hdrBg    = isSummary ? '1A5C38' : '217346';
    for (var R = range.s.r; R <= range.e.r; R++) {
      for (var C = range.s.c; C <= range.e.c; C++) {
        var ref = XLSX.utils.encode_cell({ r: R, c: C });
        if (!ws[ref]) ws[ref] = { t: 'z', v: null };
        var isHdr = R === 0;
        ws[ref].s = {
          font:      { name: 'Calibri', sz: 11, bold: isHdr, color: { rgb: isHdr ? 'FFFFFF' : '1A1A1A' } },
          fill:      isHdr ? { patternType: 'solid', fgColor: { rgb: hdrBg } }
                           : (R % 2 === 0 ? { patternType: 'solid', fgColor: { rgb: 'EEF6F1' } } : { patternType: 'none' }),
          alignment: { vertical: 'center', wrapText: false },
          border:    { bottom: { style: 'thin', color: { rgb: isHdr ? '155D38' : 'D0E8D8' } } }
        };
      }
    }
  }

  // ── Summary sheet ─────────────────────────────────────────────────────────
  function buildSummarySheet(meta) {
    var now     = new Date();
    var dateStr = now.toLocaleDateString('ru-RU') + ' ' + now.toLocaleTimeString('ru-RU', { hour: '2-digit', minute: '2-digit' });
    var aoa = [['Лист', 'Вкладка Excel', 'Строк', 'Тип данных']];

    meta.forEach(function (m) {
      aoa.push([m.name, m.sheetName, m.rows, m.dtype]);
    });

    aoa.push(['', '', '', '']);
    aoa.push(['Дата экспорта', dateStr, '', '']);
    aoa.push(['Листов экспортировано', meta.length, '', '']);

    var ws = XLSX.utils.aoa_to_sheet(aoa);

    // Гиперссылки на каждый лист (колонка B, строки 2+)
    meta.forEach(function (m, i) {
      var ref = XLSX.utils.encode_cell({ r: i + 1, c: 1 });
      if (ws[ref]) ws[ref].l = { Target: '#\'' + m.sheetName + '\'!A1', Tooltip: 'Перейти к ' + m.name };
    });

    ws['!cols'] = [{ wch: 32 }, { wch: 32 }, { wch: 12 }, { wch: 18 }];
    return ws;
  }

  // ── Utilities ─────────────────────────────────────────────────────────────
  function calcColWidths(data) {
    if (!data.length) return [];
    var w = data[0].map(function () { return 8; });
    data.forEach(function (row) {
      row.forEach(function (c, i) { var l = String(c === null ? '' : c).length; if (l > w[i]) w[i] = Math.min(l, 60); });
    });
    return w.map(function (v) { return { wch: v }; });
  }

  function uniqueName(name, used) {
    var clean = name.replace(/[\\\/\*\?\:\[\]]/g, '_').slice(0, 31);
    if (!used[clean]) { used[clean] = 1; return clean; }
    for (var n = 2; n <= 99; n++) {
      var s = ' (' + n + ')'; var c = clean.slice(0, 31 - s.length) + s;
      if (!used[c]) { used[c] = 1; return c; }
    }
    return clean.slice(0, 27) + '_' + Object.keys(used).length;
  }

  function setDefaultFilename(dashName) {
    var d = new Date();
    var stamp = d.getFullYear() + pad2(d.getMonth() + 1) + pad2(d.getDate());
    var base  = (dashName || 'export').replace(/[^a-zA-Z0-9_\-а-яёА-ЯЁ ]/gu, '').trim() || 'export';
    document.getElementById('filename').value = base + '_' + stamp;
  }

  function fmtCount(n, limited) {
    if (n === null || n === undefined) return '';
    return (limited ? '>' : '') + n.toLocaleString('ru-RU') + ' стр.';
  }

  function pluralSheets(n) {
    if (n % 10 === 1 && n % 100 !== 11) return 'лист';
    if ([2,3,4].indexOf(n % 10) !== -1 && ![12,13,14].indexOf(n % 100) === -1) return 'листа';
    return 'листов';
  }

  function pad2(n) { return n < 10 ? '0' + n : '' + n; }

  function escHtml(s) {
    return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
  }

  function showError(msg) {
    var el = document.getElementById('error-msg');
    el.textContent = msg;
    el.style.display = 'block';
  }

  function hideError() { document.getElementById('error-msg').style.display = 'none'; }
})();
