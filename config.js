/*
  CONFIGURACIÓN MICROSOFT 365
  Autenticación delegada mediante Microsoft Entra ID y MSAL.
  No colocar client secrets en este archivo.
*/

window.APP_CONFIG = {
  demoMode: false,

  msal: {
    clientId: "31c07e22-986d-4b9d-a684-e6bbe9735063",
    authority: "https://login.microsoftonline.com/dbab984f-4bb1-4b60-9dff-da59f54acdf1",
    redirectUri: window.location.origin + window.location.pathname
  },

  graph: {
    siteUrl: "https://alferzaholding-my.sharepoint.com/personal/soporte1_alferza_pe",
    listName: "ListaNoConformidades",
    evidenceFolder: "Evidencias NC"
  },

  scopes: [
    "User.Read",
    "User.ReadBasic.All",
    "Sites.ReadWrite.All",
    "Files.ReadWrite.All"
  ]
};