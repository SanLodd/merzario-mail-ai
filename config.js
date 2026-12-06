// ===== Merzario Mail AI – configuratie =====
// Pas alleen deze waarden aan. Na een wijziging: bestand opnieuw uploaden naar GitHub.
window.APP_CONFIG = {
  // Entra app-registratie (dezelfde als de Seaexport AI add-in)
  clientId: "cf80d352-e6f7-4fed-ac27-25b39cf0432f",
  tenantId: "d94482f8-7979-4a8d-839c-d848fb70f46a",

  // SharePoint-site met de logs
  spHost: "totabitbv.sharepoint.com",
  spSitePath: "/sites/MerzarioAutomations",

  // Eén regel per mailbox. Sleutel = mailadres van de mailbox (kleine letters).
  // profile bepaalt welke tabs en velden worden getoond.
  mailboxes: {
    "airfreight@merzario.nl": {
      title: "Airfreight AI",
      profile: "airfreight",
      spListName: "Airfreight email triage log"
    }
  },

  // Link naar CargoWise shipment (leeg laten = geen knop). {shipment} wordt vervangen.
  cargowiseUrl: "",

  // ===== Tab "Links" =====
  // Placeholders: {awb} (zonder streepje), {prefix} (3 cijfers), {serial} (8 cijfers), {flight}, {shipment}
  // Controleer de URL's: trackingsites wijzigen weleens hun adresformaat.
  links: {
    awb: [
      { label: "Track-Trace AWB", url: "https://www.track-trace.com/aircargo?number={prefix}-{serial}" }
    ],
    flight: [
      { label: "Flightradar24", url: "https://www.flightradar24.com/data/flights/{flight}" }
    ],
    shipment: []
  }
};
