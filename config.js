/*
  CONFIGURACIÓN MICROSOFT 365
  La aplicación resuelve automáticamente el Site ID y el List ID mediante Microsoft Graph.
  No coloques client secrets en este archivo: la autenticación es delegada con MSAL.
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
    listName: "ListaNoConformidades"
  },
  // Permisos de Microsoft Graph (lista, sitio y búsqueda de personas)
  scopes: ["User.Read", "Sites.ReadWrite.All", "User.ReadBasic.All"],
  // Permisos de SharePoint REST (adjuntos y resolución de usuarios para campos Persona/Grupo)
  spScopes: ["https://alferzaholding-my.sharepoint.com/AllSites.Write"]
};