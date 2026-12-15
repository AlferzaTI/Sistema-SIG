/*
  CONFIGURACIÓN MICROSOFT 365
  1. Registra una aplicación en Microsoft Entra ID.
  2. Configura la plataforma "Aplicación de página única (SPA)" con la URL de GitHub Pages.
  3. Completa estos valores. No coloques client secrets en este archivo.
  4. Crea la lista de SharePoint y la biblioteca/carpeta de evidencias.
*/
window.APP_CONFIG = {
  demoMode: true, // Cambia a false cuando completes la configuración de Microsoft Graph.
  msal: {
    clientId: "TU_CLIENT_ID",
    authority: "https://login.microsoftonline.com/TU_TENANT_ID",
    redirectUri: window.location.origin + window.location.pathname
  },
  graph: {
    siteId: "TU_SITE_ID",
    listId: "TU_LIST_ID",
    driveId: "TU_DOCUMENT_LIBRARY_DRIVE_ID",
    evidenceFolder: "EvidenciasNoConformidades"
  },
  // Permisos delegados sugeridos para esta plantilla: User.Read, Sites.ReadWrite.All, Files.ReadWrite.All.
  // Solicita únicamente los permisos aprobados por el administrador de Microsoft 365.
  scopes: ["User.Read", "Sites.ReadWrite.All", "Files.ReadWrite.All"]
};
