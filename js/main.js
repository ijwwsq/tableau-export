(function () {
  'use strict';

  var DIALOG_W     = 640;
  var DIALOG_H     = 720;
  var DIALOG_W_CFG = 520;
  var DIALOG_H_CFG = 680;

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

  var SHADOWS = {
    none: 'none',
    sm:   '0 1px 3px rgba(0,0,0,0.2)',
    md:   '0 4px 12px rgba(0,0,0,0.28)',
    lg:   '0 8px 24px rgba(0,0,0,0.38)'
  };

  var ICONS = {
    download: '<rect x="1" y="1" width="11" height="14" rx="1.5" fill="currentColor" opacity="0.25"/><rect x="3" y="4" width="7" height="1.2" rx="0.6" fill="currentColor"/><rect x="3" y="7" width="7" height="1.2" rx="0.6" fill="currentColor" opacity="0.8"/><rect x="3" y="10" width="5" height="1.2" rx="0.6" fill="currentColor" opacity="0.6"/><path d="M13 8V14" stroke="currentColor" stroke-width="1.8" stroke-linecap="round"/><path d="M10.5 11.5L13 14L15.5 11.5" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"/><line x1="10.5" y1="16.5" x2="15.5" y2="16.5" stroke="currentColor" stroke-width="1.8" stroke-linecap="round"/>',
    table:    '<rect x="1.5" y="1.5" width="15" height="15" rx="2" fill="currentColor" opacity="0.15" stroke="currentColor" stroke-width="1.3"/><line x1="1.5" y1="6.5" x2="16.5" y2="6.5" stroke="currentColor" stroke-width="1.2"/><line x1="1.5" y1="11.5" x2="16.5" y2="11.5" stroke="currentColor" stroke-width="1.2" opacity="0.6"/><line x1="7" y1="6.5" x2="7" y2="16.5" stroke="currentColor" stroke-width="1.2" opacity="0.5"/><line x1="12" y1="6.5" x2="12" y2="16.5" stroke="currentColor" stroke-width="1.2" opacity="0.35"/>',
    arrow:    '<circle cx="9" cy="9" r="7.5" fill="currentColor" opacity="0.2" stroke="currentColor" stroke-width="1.3"/><path d="M9 5.5V12.5" stroke="currentColor" stroke-width="1.8" stroke-linecap="round"/><path d="M6.5 10L9 12.5L11.5 10" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"/>',
    export:   '<path d="M3 12.5v2A1 1 0 004 15.5h10a1 1 0 001-1v-2" stroke="currentColor" stroke-width="1.6" stroke-linecap="round"/><path d="M9 2.5V11" stroke="currentColor" stroke-width="1.8" stroke-linecap="round"/><path d="M6.5 8.5L9 11L11.5 8.5" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"/>',
    chart:    '<rect x="2" y="10" width="3.5" height="6" rx="0.8" fill="currentColor" opacity="0.6"/><rect x="7.25" y="6" width="3.5" height="10" rx="0.8" fill="currentColor" opacity="0.8"/><rect x="12.5" y="2" width="3.5" height="14" rx="0.8" fill="currentColor"/><line x1="1" y1="17" x2="17" y2="17" stroke="currentColor" stroke-width="1.2" stroke-linecap="round"/>',
    excel:    '<rect x="1" y="2" width="16" height="14" rx="2" fill="currentColor" opacity="0.18" stroke="currentColor" stroke-width="1.3"/><line x1="1" y1="7" x2="17" y2="7" stroke="currentColor" stroke-width="1.1" opacity="0.4"/><line x1="1" y1="11" x2="17" y2="11" stroke="currentColor" stroke-width="1.1" opacity="0.3"/><line x1="9" y1="2" x2="9" y2="16" stroke="currentColor" stroke-width="1.1" opacity="0.4"/><path d="M4.5 4.5L7.5 9L4.5 13.5" stroke="currentColor" stroke-width="1.4" stroke-linecap="round" stroke-linejoin="round" fill="none"/>'
  };

  tableau.extensions.initializeAsync({ configure: openConfigureDialog }).then(function () {
    var btn = document.getElementById('export-btn');
    btn.disabled = false;
    applyButtonStyle();

    var settingsBtn = document.getElementById('settings-btn');
    if (settingsBtn) settingsBtn.addEventListener('click', openConfigureDialog);

    var busy = false;
    var resetTimer = null;

    function showSuccess(sheets, skipped) {
      if (resetTimer) clearTimeout(resetTimer);
      var suffix = skipped ? ' (пропущено ' + skipped + ')' : '';
      btn.innerHTML = makeIconHtml() + '<span class="btn-export-label">✓ ' + sheets + ' ' + pluralSheets(sheets) + suffix + '</span>';
      btn.classList.add('success');
      resetTimer = setTimeout(function () { btn.classList.remove('success'); applyButtonStyle(); }, 3500);
    }

    function showError(msg) {
      if (resetTimer) clearTimeout(resetTimer);
      btn.innerHTML = makeIconHtml() + '<span class="btn-export-label">✗ Ошибка</span>';
      btn.classList.add('error');
      btn.title = msg;
      resetTimer = setTimeout(function () { btn.classList.remove('error'); btn.title = ''; applyButtonStyle(); }, 4000);
    }

    btn.addEventListener('click', function () {
      if (busy) return;
      busy = true;
      btn.disabled = true;
      btn.classList.add('is-busy');

      var auto = get('expAutoExport') === 'true';
      var base = window.location.href.substring(0, window.location.href.lastIndexOf('/') + 1);
      var url  = base + 'dialog.html' + (auto ? '?auto=1' : '');

      tableau.extensions.ui
        .displayDialogAsync(url, '', { height: DIALOG_H, width: DIALOG_W })
        .then(function (payload) {
          if (!payload) return;
          try {
            var data = JSON.parse(payload);
            if ((data.sheets || 0) > 0) showSuccess(data.sheets, data.skipped);
          } catch (e) {}
        })
        .catch(function (err) {
          var code = err && err.errorCode;
          if (code !== tableau.ErrorCodes.DialogClosedByUser) {
            showError(err && err.message ? err.message : 'Ошибка диалога');
          }
        })
        .finally(function () {
          busy = false;
          btn.classList.remove('is-busy');
          btn.disabled = false;
        });
    });

  }).catch(function (err) {
    var btn = document.getElementById('export-btn');
    if (btn) {
      btn.disabled = true;
      btn.textContent = 'Ошибка инициализации';
      btn.title = err && err.message ? err.message : String(err);
    }
  });

  // ── Configure dialog ──────────────────────────────────────────────────────
  function openConfigureDialog() {
    var base = window.location.href.substring(0, window.location.href.lastIndexOf('/') + 1);
    tableau.extensions.ui
      .displayDialogAsync(base + 'configure.html', '', { height: DIALOG_H_CFG, width: DIALOG_W_CFG })
      .then(function (result) { if (result === 'saved') applyButtonStyle(); })
      .catch(function () {});
  }

  // ── Apply button style ────────────────────────────────────────────────────
  function applyButtonStyle() {
    var root = document.querySelector('.extension-root');
    var btn  = document.getElementById('export-btn');
    if (!btn) return;

    var bgColor  = get('btnBgColor');
    var bgColor2 = get('btnBgColor2');
    var gradient = get('btnBgGradient') !== 'false';
    var txtColor = get('btnTextColor');
    var showIcon = get('btnIconShow')    !== 'false';
    var iconPos  = get('btnIconPos');
    var fullWidth= get('btnFullWidth')   === 'true';
    var shadow   = SHADOWS[get('btnShadow')] || SHADOWS.sm;
    var alignH   = get('btnAlignH');
    var alignV   = get('btnAlignV');
    var margin   = get('btnMargin');
    var bw       = parseInt(get('btnBorderWidth')) || 0;

    var bg = gradient
      ? 'linear-gradient(180deg, ' + bgColor + ' 0%, ' + bgColor2 + ' 100%)'
      : bgColor;
    var bgHov = gradient
      ? 'linear-gradient(180deg, ' + darken(bgColor, 0.08) + ' 0%, ' + darken(bgColor2, 0.08) + ' 100%)'
      : darken(bgColor, 0.1);
    var bgAct = gradient
      ? 'linear-gradient(180deg, ' + darken(bgColor, 0.16) + ' 0%, ' + darken(bgColor2, 0.16) + ' 100%)'
      : darken(bgColor, 0.2);

    btn.style.setProperty('--btn-bg',      bg);
    btn.style.setProperty('--btn-bg-hover',bgHov);
    btn.style.setProperty('--btn-bg-act',  bgAct);
    btn.style.color         = txtColor;
    btn.style.fontSize      = get('btnFontSize')  + 'px';
    btn.style.fontWeight    = get('btnFontWeight');
    btn.style.textTransform = get('btnUppercase') === 'true' ? 'uppercase' : '';
    btn.style.letterSpacing = get('btnUppercase') === 'true' ? '0.06em' : '0.01em';
    btn.style.padding       = get('btnPaddingV')  + 'px ' + get('btnPaddingH') + 'px';
    btn.style.borderRadius  = get('btnRadius')    + 'px';
    btn.style.opacity       = get('btnOpacity')   / 100;
    btn.style.border        = bw > 0 ? bw + 'px ' + get('btnBorderStyle') + ' ' + get('btnBorderColor') : 'none';
    btn.style.boxShadow     = shadow;
    btn.style.width         = fullWidth ? '100%' : '';

    var iconHtml = makeIconHtml();
    var labelHtml = '<span class="btn-export-label">' + escHtml(get('btnLabel')) + '</span>';
    btn.innerHTML = iconPos === 'right' ? labelHtml + iconHtml : iconHtml + labelHtml;

    // Alignment
    if (root) {
      var hMap = { left:'flex-start', center:'center', right:'flex-end' };
      var vMap = { top:'flex-start',  center:'center', bottom:'flex-end' };
      root.style.justifyContent = hMap[alignH] || 'center';
      root.style.alignItems     = vMap[alignV]  || 'center';
      root.style.padding        = margin + 'px';
    }
  }

  function makeIconHtml() {
    var showIcon = get('btnIconShow') !== 'false';
    var size     = get('btnIconSize');
    var preset   = get('btnIconPreset');
    var paths    = ICONS[preset] || ICONS.download;
    return '<span class="btn-export-icon" aria-hidden="true" style="display:' + (showIcon ? 'inline-flex' : 'none') + ';width:' + size + 'px;height:' + size + 'px">' +
      '<svg width="' + size + '" height="' + size + '" viewBox="0 0 18 18" fill="none">' + paths + '</svg></span>';
  }

  // ── Utilities ─────────────────────────────────────────────────────────────
  function get(key) {
    var v = tableau.extensions.settings.get(key);
    return (v !== undefined && v !== null && v !== '') ? v : DEFAULTS[key];
  }

  function darken(hex, amount) {
    if (!/^#[0-9a-fA-F]{6}$/.test(hex)) return hex;
    var r = Math.max(0, Math.round(parseInt(hex.slice(1,3), 16) * (1 - amount)));
    var g = Math.max(0, Math.round(parseInt(hex.slice(3,5), 16) * (1 - amount)));
    var b = Math.max(0, Math.round(parseInt(hex.slice(5,7), 16) * (1 - amount)));
    return '#' + h2(r) + h2(g) + h2(b);
  }

  function h2(n) { var s = n.toString(16); return s.length < 2 ? '0' + s : s; }

  function escHtml(s) {
    return String(s == null ? '' : s).replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;');
  }

  function pluralSheets(n) {
    var m10 = n % 10, m100 = n % 100;
    if (m100 >= 11 && m100 <= 14) return 'листов';
    if (m10 === 1) return 'лист';
    if (m10 >= 2 && m10 <= 4) return 'листа';
    return 'листов';
  }
})();
