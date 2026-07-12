(function () {
  'use strict';

  var DEFAULTS = {
    btnLabel:       'Экспорт в Excel',
    btnBgColor:     '#217346',
    btnBgColor2:    '#1a5c38',
    btnBgGradient:  'true',
    btnTextColor:   '#ffffff',
    btnFontSize:    '13',
    btnFontWeight:  '600',
    btnUppercase:   'false',
    btnOpacity:     '100',
    btnIconShow:    'true',
    btnIconPos:     'left',
    btnIconSize:    '18',
    btnIconPreset:  'download',
    btnPaddingV:    '10',
    btnPaddingH:    '20',
    btnRadius:      '7',
    btnBorderWidth: '0',
    btnBorderStyle: 'solid',
    btnBorderColor: '#217346',
    btnShadow:      'sm',
    btnAlignH:      'center',
    btnAlignV:      'center',
    btnMargin:      '8',
    btnFullWidth:   'false',
    expFormat:      'xlsx',
    expDtype:       'agg',
    expAutoExport:  'false',
    expFilename:    '{dashboard}_{date}',
    expMaxRows:     '0',
    expCsvSep:      ',',
    expDecSep:      '.',
    expDateFmt:     'YYYY-MM-DD',
    dlgTheme:       'system',
    dlgRemember:    'false'
  };

  var SHADOW_CSS = {
    none: 'none',
    sm:   '0 1px 3px rgba(0,0,0,0.2)',
    md:   '0 4px 12px rgba(0,0,0,0.28)',
    lg:   '0 8px 24px rgba(0,0,0,0.38)'
  };

  var ICONS = {
    download: function (s) {
      return svg(s, '<rect x="1" y="1" width="11" height="14" rx="1.5" fill="currentColor" opacity="0.25"/>' +
        '<rect x="3" y="4" width="7" height="1.2" rx="0.6" fill="currentColor"/>' +
        '<rect x="3" y="7" width="7" height="1.2" rx="0.6" fill="currentColor" opacity="0.8"/>' +
        '<rect x="3" y="10" width="5" height="1.2" rx="0.6" fill="currentColor" opacity="0.6"/>' +
        '<path d="M13 8V14" stroke="currentColor" stroke-width="1.8" stroke-linecap="round"/>' +
        '<path d="M10.5 11.5L13 14L15.5 11.5" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"/>' +
        '<line x1="10.5" y1="16.5" x2="15.5" y2="16.5" stroke="currentColor" stroke-width="1.8" stroke-linecap="round"/>');
    },
    table: function (s) {
      return svg(s, '<rect x="1.5" y="1.5" width="15" height="15" rx="2" fill="currentColor" opacity="0.15" stroke="currentColor" stroke-width="1.3"/>' +
        '<line x1="1.5" y1="6.5" x2="16.5" y2="6.5" stroke="currentColor" stroke-width="1.2"/>' +
        '<line x1="1.5" y1="11.5" x2="16.5" y2="11.5" stroke="currentColor" stroke-width="1.2" opacity="0.6"/>' +
        '<line x1="7" y1="6.5" x2="7" y2="16.5" stroke="currentColor" stroke-width="1.2" opacity="0.5"/>' +
        '<line x1="12" y1="6.5" x2="12" y2="16.5" stroke="currentColor" stroke-width="1.2" opacity="0.35"/>');
    },
    arrow: function (s) {
      return svg(s, '<circle cx="9" cy="9" r="7.5" fill="currentColor" opacity="0.2" stroke="currentColor" stroke-width="1.3"/>' +
        '<path d="M9 5.5V12.5" stroke="currentColor" stroke-width="1.8" stroke-linecap="round"/>' +
        '<path d="M6.5 10L9 12.5L11.5 10" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"/>');
    },
    export: function (s) {
      return svg(s, '<path d="M3 12.5v2A1 1 0 004 15.5h10a1 1 0 001-1v-2" stroke="currentColor" stroke-width="1.6" stroke-linecap="round"/>' +
        '<path d="M9 2.5V11" stroke="currentColor" stroke-width="1.8" stroke-linecap="round"/>' +
        '<path d="M6.5 8.5L9 11L11.5 8.5" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"/>');
    },
    chart: function (s) {
      return svg(s, '<rect x="2" y="10" width="3.5" height="6" rx="0.8" fill="currentColor" opacity="0.6"/>' +
        '<rect x="7.25" y="6" width="3.5" height="10" rx="0.8" fill="currentColor" opacity="0.8"/>' +
        '<rect x="12.5" y="2" width="3.5" height="14" rx="0.8" fill="currentColor"/>' +
        '<line x1="1" y1="17" x2="17" y2="17" stroke="currentColor" stroke-width="1.2" stroke-linecap="round"/>');
    },
    excel: function (s) {
      return svg(s, '<rect x="1" y="2" width="16" height="14" rx="2" fill="currentColor" opacity="0.18" stroke="currentColor" stroke-width="1.3"/>' +
        '<line x1="1" y1="7" x2="17" y2="7" stroke="currentColor" stroke-width="1.1" opacity="0.4"/>' +
        '<line x1="1" y1="11" x2="17" y2="11" stroke="currentColor" stroke-width="1.1" opacity="0.3"/>' +
        '<line x1="9" y1="2" x2="9" y2="16" stroke="currentColor" stroke-width="1.1" opacity="0.4"/>' +
        '<path d="M4.5 4.5L7.5 9L4.5 13.5" stroke="currentColor" stroke-width="1.4" stroke-linecap="round" stroke-linejoin="round" fill="none"/>');
    }
  };

  var ICON_LABELS = { download: 'Скачать', table: 'Таблица', arrow: 'Стрелка', export: 'Экспорт', chart: 'График', excel: 'Excel' };

  function svg(size, paths) {
    return '<svg width="' + size + '" height="' + size + '" viewBox="0 0 18 18" fill="none">' + paths + '</svg>';
  }

  // ── Init ──────────────────────────────────────────────────────────────────
  tableau.extensions.initializeDialogAsync().then(function () {
    buildIconGrid();
    loadSettings();
    bindAll();
    updatePreview();
    updatePosPreview();
    refreshConditional();
  }).catch(function (err) {
    console.error('Configure init error:', err);
  });

  // ── Settings ──────────────────────────────────────────────────────────────
  function get(key) {
    try {
      var v = tableau.extensions.settings.get(key);
      return (v !== undefined && v !== null && v !== '') ? v : DEFAULTS[key];
    } catch (e) { return DEFAULTS[key]; }
  }

  function loadSettings() {
    setVal('cfg-label',       get('btnLabel'));
    setVal('cfg-filename-tpl',get('expFilename'));
    setVal('cfg-max-rows',    get('expMaxRows') === '0' ? '' : get('expMaxRows'));
    setColor('cfg-bg-color',    'cfg-bg-hex',    get('btnBgColor'));
    setColor('cfg-bg-color2',   'cfg-bg-hex2',   get('btnBgColor2'));
    setColor('cfg-text-color',  'cfg-text-hex',  get('btnTextColor'));
    setColor('cfg-border-color','cfg-border-hex',get('btnBorderColor'));
    setSlider('cfg-font-size',    'font-size-val',  get('btnFontSize'),    'px');
    setSlider('cfg-opacity',      'opacity-val',     get('btnOpacity'),     '%');
    setSlider('cfg-icon-size',    'icon-size-val',   get('btnIconSize'),    'px');
    setSlider('cfg-pad-v',        'pad-v-val',       get('btnPaddingV'),    'px');
    setSlider('cfg-pad-h',        'pad-h-val',       get('btnPaddingH'),    'px');
    setSlider('cfg-radius',       'radius-val',      get('btnRadius'),      'px');
    setSlider('cfg-border-width', 'border-w-val',    get('btnBorderWidth'), 'px');
    setSlider('cfg-margin',       'margin-val',      get('btnMargin'),      'px');
    setCheck('cfg-gradient',    get('btnBgGradient')  !== 'false');
    setCheck('cfg-uppercase',   get('btnUppercase')   === 'true');
    setCheck('cfg-show-icon',   get('btnIconShow')    !== 'false');
    setCheck('cfg-full-width',  get('btnFullWidth')   === 'true');
    setCheck('cfg-auto-export', get('expAutoExport')  === 'true');
    setCheck('cfg-remember',    get('dlgRemember')    === 'true');
    setGroup('weight',      get('btnFontWeight'));
    setGroup('iconpos',     get('btnIconPos'));
    setGroup('borderstyle', get('btnBorderStyle'));
    setGroup('alignh',      get('btnAlignH'));
    setGroup('alignv',      get('btnAlignV'));
    setGroup('expformat',   get('expFormat'));
    setGroup('expdtype',    get('expDtype'));
    setGroup('csvsep',      get('expCsvSep'));
    setGroup('decsep',      get('expDecSep'));
    setGroup('dlgtheme',    get('dlgTheme'));
    setIconActive(get('btnIconPreset'));
    setShadowActive(get('btnShadow'));
    var dateFmtEl = el('cfg-date-fmt');
    if (dateFmtEl) dateFmtEl.value = get('expDateFmt');
  }

  function saveSettings() {
    tableau.extensions.settings.set('btnLabel',       (val('cfg-label') || DEFAULTS.btnLabel).trim());
    tableau.extensions.settings.set('btnBgColor',     hexOrPicker('cfg-bg-hex',    'cfg-bg-color'));
    tableau.extensions.settings.set('btnBgColor2',    hexOrPicker('cfg-bg-hex2',   'cfg-bg-color2'));
    tableau.extensions.settings.set('btnBgGradient',  checked('cfg-gradient')    ? 'true' : 'false');
    tableau.extensions.settings.set('btnTextColor',   hexOrPicker('cfg-text-hex', 'cfg-text-color'));
    tableau.extensions.settings.set('btnFontSize',    sliderVal('cfg-font-size'));
    tableau.extensions.settings.set('btnFontWeight',  groupVal('weight')    || '600');
    tableau.extensions.settings.set('btnUppercase',   checked('cfg-uppercase')   ? 'true' : 'false');
    tableau.extensions.settings.set('btnOpacity',     sliderVal('cfg-opacity'));
    tableau.extensions.settings.set('btnIconShow',    checked('cfg-show-icon')   ? 'true' : 'false');
    tableau.extensions.settings.set('btnIconPos',     groupVal('iconpos')   || 'left');
    tableau.extensions.settings.set('btnIconSize',    sliderVal('cfg-icon-size'));
    tableau.extensions.settings.set('btnIconPreset',  activeIcon());
    tableau.extensions.settings.set('btnPaddingV',    sliderVal('cfg-pad-v'));
    tableau.extensions.settings.set('btnPaddingH',    sliderVal('cfg-pad-h'));
    tableau.extensions.settings.set('btnRadius',      sliderVal('cfg-radius'));
    tableau.extensions.settings.set('btnBorderWidth', sliderVal('cfg-border-width'));
    tableau.extensions.settings.set('btnBorderStyle', groupVal('borderstyle') || 'solid');
    tableau.extensions.settings.set('btnBorderColor', hexOrPicker('cfg-border-hex','cfg-border-color'));
    tableau.extensions.settings.set('btnShadow',      activeShadow());
    tableau.extensions.settings.set('btnAlignH',      groupVal('alignh')    || 'center');
    tableau.extensions.settings.set('btnAlignV',      groupVal('alignv')    || 'center');
    tableau.extensions.settings.set('btnMargin',      sliderVal('cfg-margin'));
    tableau.extensions.settings.set('btnFullWidth',   checked('cfg-full-width')  ? 'true' : 'false');
    tableau.extensions.settings.set('expFormat',      groupVal('expformat') || 'xlsx');
    tableau.extensions.settings.set('expDtype',       groupVal('expdtype')  || 'agg');
    tableau.extensions.settings.set('expAutoExport',  checked('cfg-auto-export') ? 'true' : 'false');
    tableau.extensions.settings.set('expFilename',    (val('cfg-filename-tpl') || DEFAULTS.expFilename).trim());
    tableau.extensions.settings.set('expMaxRows',     String(parseInt(val('cfg-max-rows')) || 0));
    tableau.extensions.settings.set('expCsvSep',      groupVal('csvsep')    || ',');
    tableau.extensions.settings.set('expDecSep',      groupVal('decsep')    || '.');
    tableau.extensions.settings.set('expDateFmt',     (el('cfg-date-fmt') && el('cfg-date-fmt').value) || 'YYYY-MM-DD');
    tableau.extensions.settings.set('dlgTheme',       groupVal('dlgtheme')  || 'system');
    tableau.extensions.settings.set('dlgRemember',    checked('cfg-remember')    ? 'true' : 'false');

    tableau.extensions.settings.saveAsync()
      .then(function () { tableau.extensions.ui.closeDialog('saved'); })
      .catch(function (err) { console.error('Save error:', err); });
  }

  function applyDefaults() {
    if (!confirm('Сбросить все настройки к стандартным?')) return;
    Object.keys(DEFAULTS).forEach(function (k) { tableau.extensions.settings.set(k, DEFAULTS[k]); });
    loadSettings();
    updatePreview();
    updatePosPreview();
    refreshConditional();
  }

  // ── Icon grid ─────────────────────────────────────────────────────────────
  function buildIconGrid() {
    var grid = el('icon-grid');
    if (!grid) return;
    Object.keys(ICONS).forEach(function (key) {
      var btn = document.createElement('button');
      btn.type = 'button';
      btn.className = 'cfg-icon-btn';
      btn.setAttribute('data-icon', key);
      btn.innerHTML = ICONS[key](20) + '<span>' + (ICON_LABELS[key] || key) + '</span>';
      btn.addEventListener('click', function () { setIconActive(key); updatePreview(); });
      grid.appendChild(btn);
    });
  }

  function setIconActive(key) {
    document.querySelectorAll('.cfg-icon-btn').forEach(function (b) {
      b.classList.toggle('active', b.getAttribute('data-icon') === key);
    });
  }

  function setShadowActive(val) {
    document.querySelectorAll('.cfg-shadow-btn').forEach(function (b) {
      b.classList.toggle('active', b.getAttribute('data-val') === val);
    });
  }

  function activeIcon()   { var b = document.querySelector('.cfg-icon-btn.active');   return b ? b.getAttribute('data-icon') : 'download'; }
  function activeShadow() { var b = document.querySelector('.cfg-shadow-btn.active'); return b ? b.getAttribute('data-val')  : 'sm'; }

  // ── Conditional visibility ────────────────────────────────────────────────
  function refreshConditional() {
    show('row-bg2',       checked('cfg-gradient'));
    show('icon-extra',    checked('cfg-show-icon'));
    show('border-extra',  parseInt(sliderVal('cfg-border-width')) > 0);
  }

  function show(id, visible) {
    var e = el(id);
    if (e) e.style.display = visible ? '' : 'none';
  }

  // ── Events ────────────────────────────────────────────────────────────────
  function bindAll() {
    // Tabs
    document.querySelectorAll('.cfg-tab').forEach(function (tab) {
      tab.addEventListener('click', function () {
        document.querySelectorAll('.cfg-tab').forEach(function (t) { t.classList.remove('active'); });
        document.querySelectorAll('.cfg-panel').forEach(function (p) { p.classList.remove('active'); });
        tab.classList.add('active');
        var panel = el('panel-' + tab.getAttribute('data-tab'));
        if (panel) panel.classList.add('active');
      });
    });

    // Color pairs
    [['cfg-bg-color','cfg-bg-hex'], ['cfg-bg-color2','cfg-bg-hex2'],
     ['cfg-text-color','cfg-text-hex'], ['cfg-border-color','cfg-border-hex']
    ].forEach(function (p) { bindColorPair(p[0], p[1]); });

    // Sliders
    [['cfg-font-size','font-size-val','px'], ['cfg-opacity','opacity-val','%'],
     ['cfg-icon-size','icon-size-val','px'], ['cfg-pad-v','pad-v-val','px'],
     ['cfg-pad-h','pad-h-val','px'],         ['cfg-radius','radius-val','px'],
     ['cfg-margin','margin-val','px']
    ].forEach(function (t) { bindSlider(t[0], t[1], t[2]); });

    // Border width slider — also toggles extra rows
    on('cfg-border-width', 'input', function () {
      var e = el('border-w-val');
      if (e) e.textContent = sliderVal('cfg-border-width') + 'px';
      refreshConditional();
      updatePreview();
    });

    // Label
    on('cfg-label', 'input', updatePreview);

    // Checkboxes
    on('cfg-gradient',   'change', function () { refreshConditional(); updatePreview(); });
    on('cfg-show-icon',  'change', function () { refreshConditional(); updatePreview(); });
    on('cfg-full-width', 'change', function () { updatePreview(); updatePosPreview(); });
    on('cfg-uppercase',  'change', updatePreview);

    // Option button groups (cfg-opt-btn)
    document.querySelectorAll('.cfg-opt-btn').forEach(function (btn) {
      btn.addEventListener('click', function () {
        var g = btn.getAttribute('data-group');
        if (!g) return;
        document.querySelectorAll('.cfg-opt-btn[data-group="' + g + '"]').forEach(function (b) { b.classList.remove('active'); });
        btn.classList.add('active');
        updatePreview();
      });
    });

    // Shadow presets
    document.querySelectorAll('.cfg-shadow-btn').forEach(function (btn) {
      btn.addEventListener('click', function () {
        document.querySelectorAll('.cfg-shadow-btn').forEach(function (b) { b.classList.remove('active'); });
        btn.classList.add('active');
        updatePreview();
      });
    });

    // Alignment buttons (also update position preview)
    document.querySelectorAll('.cfg-align-btn').forEach(function (btn) {
      btn.addEventListener('click', function () {
        var g = btn.getAttribute('data-group');
        if (!g) return;
        document.querySelectorAll('.cfg-align-btn[data-group="' + g + '"]').forEach(function (b) { b.classList.remove('active'); });
        btn.classList.add('active');
        updatePosPreview();
      });
    });

    // Footer
    on('cfg-save',   'click', saveSettings);
    on('cfg-cancel', 'click', function () { tableau.extensions.ui.closeDialog(''); });
    on('cfg-reset',  'click', applyDefaults);

    // Keyboard
    document.addEventListener('keydown', function (e) {
      if (e.key === 'Escape')                          { e.preventDefault(); tableau.extensions.ui.closeDialog(''); }
      if ((e.ctrlKey || e.metaKey) && e.key === 'Enter') { e.preventDefault(); saveSettings(); }
    });
  }

  function bindColorPair(pickId, hexId) {
    var picker = el(pickId), hexIn = el(hexId);
    if (!picker || !hexIn) return;
    picker.addEventListener('input', function () {
      hexIn.value = picker.value;
      hexIn.classList.remove('invalid');
      updatePreview();
    });
    hexIn.addEventListener('input', function () {
      var n = normalizeHex(hexIn.value);
      if (n) { picker.value = n; hexIn.classList.remove('invalid'); updatePreview(); }
      else hexIn.classList.add('invalid');
    });
    hexIn.addEventListener('blur', function () {
      var n = normalizeHex(hexIn.value);
      hexIn.value = n || picker.value;
      hexIn.classList.remove('invalid');
    });
  }

  function bindSlider(sliderId, valId, suffix) {
    on(sliderId, 'input', function () {
      var e = el(valId);
      if (e) e.textContent = sliderVal(sliderId) + suffix;
      updatePreview();
      if (sliderId === 'cfg-margin') updatePosPreview();
    });
  }

  // ── Preview: button ───────────────────────────────────────────────────────
  function updatePreview() {
    var btn = el('preview-btn');
    if (!btn) return;

    var bgColor  = el('cfg-bg-color')  ? el('cfg-bg-color').value  : DEFAULTS.btnBgColor;
    var bgColor2 = el('cfg-bg-color2') ? el('cfg-bg-color2').value : DEFAULTS.btnBgColor2;
    var gradient = checked('cfg-gradient');
    var txtColor = el('cfg-text-color') ? el('cfg-text-color').value : DEFAULTS.btnTextColor;
    var showIcon = checked('cfg-show-icon');
    var iconPos  = groupVal('iconpos') || 'left';
    var iconSize = sliderVal('cfg-icon-size') || '18';
    var preset   = activeIcon();
    var weight   = groupVal('weight') || '600';
    var uppercase = checked('cfg-uppercase');
    var opacity  = sliderVal('cfg-opacity') || '100';
    var padV     = sliderVal('cfg-pad-v')   || '10';
    var padH     = sliderVal('cfg-pad-h')   || '20';
    var radius   = sliderVal('cfg-radius')  || '7';
    var bw       = parseInt(sliderVal('cfg-border-width')) || 0;
    var bc       = el('cfg-border-color') ? el('cfg-border-color').value : DEFAULTS.btnBorderColor;
    var bs       = groupVal('borderstyle') || 'solid';
    var shadow   = SHADOW_CSS[activeShadow()] || SHADOW_CSS.sm;
    var label    = val('cfg-label') || DEFAULTS.btnLabel;
    var fullWidth = checked('cfg-full-width');

    var bg = gradient
      ? 'linear-gradient(180deg, ' + bgColor + ' 0%, ' + bgColor2 + ' 100%)'
      : bgColor;

    btn.style.setProperty('--btn-bg',       bg);
    btn.style.setProperty('--btn-bg-hover', bg);
    btn.style.setProperty('--btn-bg-act',   bg);
    btn.style.color         = txtColor;
    btn.style.fontWeight    = weight;
    btn.style.fontSize      = sliderVal('cfg-font-size') + 'px';
    btn.style.textTransform = uppercase ? 'uppercase' : '';
    btn.style.letterSpacing = uppercase ? '0.06em' : '0.01em';
    btn.style.padding       = padV + 'px ' + padH + 'px';
    btn.style.borderRadius  = radius + 'px';
    btn.style.opacity       = Number(opacity) / 100;
    btn.style.border        = bw > 0 ? bw + 'px ' + bs + ' ' + bc : 'none';
    btn.style.boxShadow     = shadow;
    btn.style.width         = fullWidth ? '100%' : '';

    var iconHtml  = showIcon
      ? '<span class="btn-export-icon" style="display:inline-flex;width:' + iconSize + 'px;height:' + iconSize + 'px">' + ICONS[preset](iconSize) + '</span>'
      : '';
    var labelHtml = '<span class="btn-export-label">' + escHtml(label) + '</span>';
    btn.innerHTML = iconPos === 'right' ? labelHtml + iconHtml : iconHtml + labelHtml;
  }

  // ── Preview: position ─────────────────────────────────────────────────────
  function updatePosPreview() {
    var box = el('pos-btn-preview');
    if (!box) return;
    var alignH = groupVal('alignh') || 'center';
    var alignV = groupVal('alignv') || 'center';
    var margin = sliderVal('cfg-margin') || '8';

    box.style.top    = alignV === 'top'    ? margin + 'px'  : (alignV === 'bottom' ? 'auto' : '50%');
    box.style.bottom = alignV === 'bottom' ? margin + 'px'  : 'auto';
    box.style.left   = alignH === 'left'   ? margin + 'px'  : (alignH === 'right'  ? 'auto' : '50%');
    box.style.right  = alignH === 'right'  ? margin + 'px'  : 'auto';
    var tx = alignH === 'center' ? '-50%' : '0';
    var ty = alignV === 'center' ? '-50%' : '0';
    box.style.transform = (tx === '0' && ty === '0') ? 'none' : 'translate(' + tx + ',' + ty + ')';
  }

  // ── DOM helpers ───────────────────────────────────────────────────────────
  function el(id)        { return document.getElementById(id); }
  function on(id, ev, fn){ var e = el(id); if (e) e.addEventListener(ev, fn); }
  function val(id)       { var e = el(id); return e ? e.value : ''; }
  function sliderVal(id) { var e = el(id); return e ? e.value : '0'; }
  function checked(id)   { var e = el(id); return e ? e.checked : false; }

  function setVal(id, v)   { var e = el(id); if (e) e.value = v; }
  function setCheck(id, v) { var e = el(id); if (e) e.checked = !!v; }

  function setColor(pickId, hexId, v) {
    var p = el(pickId), h = el(hexId);
    if (p) p.value = v;
    if (h) h.value = v;
  }

  function setSlider(sliderId, valId, v, suffix) {
    var s = el(sliderId), lbl = el(valId);
    if (s) s.value = v;
    if (lbl) lbl.textContent = v + suffix;
  }

  function setGroup(group, val) {
    document.querySelectorAll('[data-group="' + group + '"]').forEach(function (b) {
      b.classList.toggle('active', b.getAttribute('data-val') === val);
    });
  }

  function groupVal(group) {
    var b = document.querySelector('[data-group="' + group + '"].active');
    return b ? b.getAttribute('data-val') : null;
  }

  function hexOrPicker(hexId, pickId) {
    return normalizeHex(val(hexId)) || (el(pickId) ? el(pickId).value : DEFAULTS.btnBgColor);
  }

  function normalizeHex(v) {
    v = String(v || '').trim();
    if (v[0] !== '#') v = '#' + v;
    if (/^#[0-9a-fA-F]{3}$/.test(v)) v = '#' + v[1]+v[1]+v[2]+v[2]+v[3]+v[3];
    return /^#[0-9a-fA-F]{6}$/i.test(v) ? v.toLowerCase() : null;
  }

  function escHtml(s) {
    return String(s == null ? '' : s).replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;');
  }
})();
