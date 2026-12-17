(function () {
  'use strict';
  var KEY = 'recipientGuardConfigV1';
  var $ = function (id) { return document.getElementById(id); };
  function email(value) { return /^[^\s@<>;,]+@[^\s@<>;,]+\.[^\s@<>;,]+$/.test(value); }
  function norm(s) { return s.trim().toLowerCase(); }
  function status(s, bad) { $('status').textContent = s; $('status').style.color = bad ? '#a12525' : '#175d41'; }
  function readSaved() {
    var data = Office.context.roamingSettings.get(KEY);
    if (data && Array.isArray(data.monitored) && typeof data.required === 'string') {
      $('monitored').value = data.monitored.join('\n'); $('required').value = data.required;
      status('Configuración almacenada en este buzón.');
    } else { $('monitored').value = ''; $('required').value = ''; status('Sin configuración: introduce las direcciones privadas.'); }
  }
  function save() {
    var monitored = $('monitored').value.split(/[\r\n]+/).map(norm).filter(Boolean);
    var required = norm($('required').value);
    if (!monitored.length || monitored.length > 100 || !monitored.every(email) || !email(required)) {
      status('Error: introduce direcciones válidas y al menos un destinatario supervisado.', true); return;
    }
    if (new Set(monitored).size !== monitored.length || monitored.includes(required)) {
      status('Error: no puede haber duplicados ni incluir al responsable en la lista supervisada.', true); return;
    }
    var btn = $('save'); btn.disabled = true; status('Guardando...');
    try {
      Office.context.roamingSettings.set(KEY, { version: 1, monitored: monitored, required: required });
      Office.context.roamingSettings.saveAsync(function (result) {
        btn.disabled = false;
        if (result.status === Office.AsyncResultStatus.Succeeded) status('Guardado en el buzón. Cierra y vuelve a abrir la redacción del mensaje antes de probar.');
        else status('No se ha podido guardar: ' + (result.error ? result.error.message : 'error desconocido'), true);
      });
    } catch (e) { btn.disabled = false; status('Error de almacenamiento: ' + e.message, true); }
  }
  Office.onReady(function (info) {
    if (!info || info.host !== Office.HostType.Outlook || !Office.context.roamingSettings) {
      status('Este panel debe abrirse desde Outlook compatible.', true); return;
    }
    $('save').disabled = false; $('reload').disabled = false;
    $('save').addEventListener('click', save); $('reload').addEventListener('click', readSaved);
    readSaved();
  });
})();
