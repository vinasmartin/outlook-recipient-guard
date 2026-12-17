/* Recipient Guard: archivo público, sin destinatarios ni credenciales.
   Debe ser autocontenido para el runtime JavaScript-only de Outlook clásico. */
(function (root) {
  'use strict';
  var CONFIG_KEY = 'recipientGuardConfigV1';
  var MSG_MISSING = 'Revisa los destinatarios: falta incluir al responsable requerido en Para o CC. Puedes corregirlo o enviar de todos modos.';
  var MSG_CONFIG = 'Recipient Guard no tiene una configuración válida en este buzón. Abre «Configurar Recipient Guard», guarda la lista privada y vuelve a intentarlo. Puedes enviar de todos modos.';
  var MSG_READ = 'Recipient Guard no ha podido comprobar todos los destinatarios. Revisa Para y CC manualmente antes de continuar. Puedes enviar de todos modos.';

  function normalize(value) {
    return typeof value === 'string' ? value.trim().toLowerCase() : '';
  }
  function validEmail(value) {
    return /^[^\s@<>;,]+@[^\s@<>;,]+\.[^\s@<>;,]+$/.test(value);
  }
  function validateConfig(value) {
    if (!value || value.version !== 1 || !Array.isArray(value.monitored) || !value.monitored.length || typeof value.required !== 'string') return null;
    var required = normalize(value.required);
    if (!validEmail(required)) return null;
    var monitored = [];
    for (var i = 0; i < value.monitored.length; i++) {
      var email = normalize(value.monitored[i]);
      if (!validEmail(email)) return null;
      if (monitored.indexOf(email) === -1) monitored.push(email);
    }
    if (monitored.indexOf(required) !== -1) return null;
    return { required: required, monitored: monitored };
  }
  function inspect(to, cc, config) {
    var addresses = (to || []).concat(cc || []).map(function (item) {
      return normalize(typeof item === 'string' ? item : item && item.emailAddress);
    }).filter(Boolean);
    if (addresses.indexOf(config.required) >= 0) return false;
    return addresses.some(function (a) { return config.monitored.indexOf(a) >= 0; });
  }
  function fetchRecipients(field) {
    return new Promise(function (resolve, reject) {
      if (!field || typeof field.getAsync !== 'function') { reject(new Error('getAsync no disponible')); return; }
      field.getAsync(function (r) {
        if (r && r.status === 'succeeded' && Array.isArray(r.value)) resolve(r.value);
        else reject(new Error('Error de lectura de destinatarios'));
      });
    });
  }
  function onMessageSendHandler(event) {
    var done = false;
    function complete(allow, message) {
      if (done) return;
      done = true;
      // PromptUser en el manifiesto permite «Enviar de todos modos» ante allowEvent:false.
      try { event.completed(allow ? { allowEvent: true } : { allowEvent: false, errorMessage: message }); }
      catch (e) { /* Outlook gestiona el tiempo límite si falla event.completed */ }
    }
    try {
      var office = root.Office;
      var config = validateConfig(office.context.roamingSettings.get(CONFIG_KEY));
      if (!config) { complete(false, MSG_CONFIG); return; }
      var item = office.context.mailbox.item;
      Promise.all([fetchRecipients(item.to), fetchRecipients(item.cc)]).then(function (lists) {
        complete(!inspect(lists[0], lists[1], config), MSG_MISSING);
      }).catch(function () { complete(false, MSG_READ); });
    } catch (e) { complete(false, MSG_READ); }
  }
  if (root.Office && root.Office.actions && typeof root.Office.actions.associate === 'function') {
    root.Office.actions.associate('onMessageSendHandler', onMessageSendHandler);
  }
  // Exportación únicamente para pruebas fuera de Outlook; en Office se usa Office.actions.associate.
  if (typeof module !== 'undefined' && module.exports) {
    module.exports = { normalize: normalize, validateConfig: validateConfig, inspect: inspect, onMessageSendHandler: onMessageSendHandler };
  }
})(typeof globalThis !== 'undefined' ? globalThis : this);
