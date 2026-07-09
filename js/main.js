(function () {
  'use strict';

  var DIALOG_W = 640;
  var DIALOG_H = 720;

  tableau.extensions.initializeAsync().then(function () {
    var btn = document.getElementById('export-btn');
    btn.disabled = false;

    var origHtml = btn.innerHTML;
    var busy = false;
    var resetTimer = null;

    btn.addEventListener('click', function () {
      if (busy) return;
      busy = true;
      btn.disabled = true;
      btn.classList.add('is-busy');

      var base = window.location.href.substring(0, window.location.href.lastIndexOf('/') + 1);
      var dialogUrl = base + 'dialog.html';

      tableau.extensions.ui
        .displayDialogAsync(dialogUrl, '', { height: DIALOG_H, width: DIALOG_W })
        .then(function (payload) {
          if (!payload) return;
          try {
            var data = JSON.parse(payload);
            var sheets = data.sheets || 0;
            if (sheets > 0) showSuccess(btn, sheets, data.skipped);
          } catch (e) {}
        })
        .catch(function (err) {
          var code = err && err.errorCode;
          if (code !== tableau.ErrorCodes.DialogClosedByUser) {
            showError(btn, err && err.message ? err.message : 'Ошибка диалога');
          }
        })
        .finally(function () {
          busy = false;
          btn.classList.remove('is-busy');
          btn.disabled = false;
        });
    });

    function iconHtmlOf(btn) {
      var wrap = btn.querySelector('.btn-export-icon');
      if (wrap) return wrap.outerHTML;
      var svg = btn.querySelector('svg');
      return svg ? '<span class="btn-export-icon" aria-hidden="true">' + svg.outerHTML + '</span>' : '';
    }

    function showSuccess(btn, sheets, skipped) {
      if (resetTimer) clearTimeout(resetTimer);
      var suffix = skipped ? ' (пропущено ' + skipped + ')' : '';
      btn.innerHTML = iconHtmlOf(btn) +
        '<span class="btn-export-label">✓ ' + sheets + ' ' + pluralSheets(sheets) + suffix + '</span>';
      btn.classList.add('success');
      resetTimer = setTimeout(function () {
        btn.innerHTML = origHtml;
        btn.classList.remove('success');
      }, 3500);
    }

    function showError(btn, msg) {
      if (resetTimer) clearTimeout(resetTimer);
      btn.innerHTML = iconHtmlOf(btn) + '<span class="btn-export-label">✗ Ошибка</span>';
      btn.classList.add('error');
      btn.title = msg;
      resetTimer = setTimeout(function () {
        btn.innerHTML = origHtml;
        btn.classList.remove('error');
        btn.title = '';
      }, 4000);
    }
  }).catch(function (err) {
    var btn = document.getElementById('export-btn');
    if (btn) {
      btn.disabled = true;
      btn.textContent = 'Ошибка инициализации';
      btn.title = err && err.message ? err.message : String(err);
    }
  });

  function pluralSheets(n) {
    var mod10 = n % 10, mod100 = n % 100;
    if (mod100 >= 11 && mod100 <= 14) return 'листов';
    if (mod10 === 1) return 'лист';
    if (mod10 >= 2 && mod10 <= 4) return 'листа';
    return 'листов';
  }
})();
