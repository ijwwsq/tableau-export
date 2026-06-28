(function () {
  tableau.extensions.initializeAsync().then(function () {
    var btn = document.getElementById('export-btn');
    btn.disabled = false;

    btn.addEventListener('click', function () {
      btn.disabled = true;

      // Build absolute URL — displayDialogAsync requires it
      var base = window.location.href.substring(0, window.location.href.lastIndexOf('/') + 1);
      var dialogUrl = base + 'dialog.html';

      tableau.extensions.ui
        .displayDialogAsync(dialogUrl, '', { height: 680, width: 640 })
        .then(function (payload) {
          if (payload) {
            try {
              var data = JSON.parse(payload);
              var icon = btn.querySelector('svg');
              var iconHtml = icon ? icon.outerHTML : '';
              btn.innerHTML = iconHtml + ' ✓ ' + data.sheets + ' ' + pluralSheets(data.sheets) + ' экспортировано';
              btn.style.background = '#155D38';
              setTimeout(function () {
                btn.innerHTML = iconHtml + ' Экспорт в Excel';
                btn.style.background = '';
              }, 3500);
            } catch (e) {}
          }
        })
        .catch(function (err) {
          if (err.errorCode !== tableau.ErrorCodes.DialogClosedByUser) {
            alert('Ошибка диалога: ' + JSON.stringify(err));
          }
        })
        .finally(function () {
          btn.disabled = false;
        });
    });
  }).catch(function (err) {
    alert('Ошибка инициализации: ' + err.message);
  });

  function pluralSheets(n) {
    if (n % 10 === 1 && n % 100 !== 11) return 'лист';
    if ([2,3,4].indexOf(n % 10) !== -1) return 'листа';
    return 'листов';
  }
})();
