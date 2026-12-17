/* Outlook Recipient Guard: prueba aislada de OnMessageSend.
   Sin direcciones, sin roamingSettings y sin lectura de destinatarios.
   No usar en produccion. */
(function () {
  "use strict";
  function onMessageSendHandler(event) {
    // Rechazo deliberado para mostrar Smart Alerts sin enviar el correo.
    event.completed({
      allowEvent: false,
      errorMessage: "PRUEBA MINIMA: OnMessageSend ejecutado correctamente. No envies este mensaje; vuelve al borrador."
    });
  }
  Office.actions.associate("onMessageSendHandler", onMessageSendHandler);
})();
