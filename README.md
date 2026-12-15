# Control de No Conformidades

Plantilla frontend estática para GitHub Pages + Microsoft 365. No utiliza backend propio.

## Incluye
- Panel general con indicadores, distribución por área y actividad reciente.
- Tabla de registros con búsqueda y filtros por área y año.
- Formulario con emisor, receptor, área, fecha automática, título, descripción y evidencias.
- Modo de demostración para revisar el diseño sin conectar Microsoft 365.
- Integración preparada con Microsoft Entra ID (MSAL) y Microsoft Graph.

## 1. Probar localmente
Abre `index.html` o sirve la carpeta con una extensión/servidor estático local. Para autenticación Microsoft, utiliza un origen HTTP/HTTPS registrado en Entra ID; `file://` no sirve para el flujo SPA.

## 2. Configurar SharePoint
Crea una lista de SharePoint llamada `NoConformidades` con estas columnas (los nombres internos deben coincidir con los indicados):

| Nombre | Tipo |
|---|---|
| Title | Una línea de texto (se usa para el código NC) |
| Fecha | Fecha y hora (solo fecha) |
| Titulo | Una línea de texto |
| Descripcion | Varias líneas de texto |
| Area | Una línea de texto o elección |
| Emisor | Una línea de texto |
| Receptor | Una línea de texto |
| Evidencias | Varias líneas de texto |

Crea una biblioteca de documentos (o usa la predeterminada) y una carpeta llamada `EvidenciasNoConformidades`. La plantilla crea una subcarpeta por código de registro.

## 3. Registrar la aplicación en Microsoft Entra ID
1. Entra al centro de administración de Microsoft Entra.
2. Registra una aplicación de tipo **Single-page application (SPA)**.
3. Agrega como URI de redirección la URL publicada, por ejemplo `https://USUARIO.github.io/REPOSITORIO/`.
4. Copia el Application (client) ID y Directory (tenant) ID.
5. En permisos de API agrega permisos **delegados**: `User.Read`, `Sites.ReadWrite.All` y `Files.ReadWrite.All`. Solicita consentimiento administrativo si tu organización lo requiere.
6. No crees ni publiques un client secret. Una SPA es pública y no puede proteger secretos.

## 4. Obtener IDs de SharePoint
Con una cuenta autorizada y Graph Explorer o una herramienta administrativa, obtén:
- `siteId`: `GET https://graph.microsoft.com/v1.0/sites/{host}:/sites/{ruta-del-sitio}`
- `listId`: `GET https://graph.microsoft.com/v1.0/sites/{siteId}/lists`
- `driveId`: `GET https://graph.microsoft.com/v1.0/sites/{siteId}/drives`

Completa `config.js` con esos valores y cambia `demoMode` a `false`.

## 5. Publicar en GitHub Pages
Sube los archivos al repositorio. En GitHub: **Settings → Pages → Deploy from a branch**, selecciona `main` y `/ (root)`. Espera a que GitHub publique la URL y registra esa URL como redirect URI en Entra ID.

## Consideraciones importantes
- No hay backend propio, pero sí se requiere configurar Entra ID y permisos de Microsoft Graph.
- Los datos y archivos quedan en SharePoint; GitHub Pages solo aloja los archivos estáticos.
- El acceso real lo controla Microsoft 365. No publiques permisos amplios sin aprobación del administrador.
- La plantilla usa permisos delegados: cada persona opera con su propia cuenta Microsoft.
- Para una solución de producción, restringe el acceso al sitio/lista y valida con el administrador de Microsoft 365 la política de consentimiento y los permisos mínimos.
- La fecha se genera en el navegador del usuario. Si necesitas una fecha oficial e inalterable, conviene guardar también la fecha/hora de creación del elemento de SharePoint.
- La carga de archivos de esta primera plantilla utiliza carga simple de Graph; para evidencias grandes será necesario implementar upload sessions.
- El ejemplo mapea los campos por nombre interno. Si SharePoint genera nombres internos distintos, ajusta el objeto `fields` y la lectura de `item.fields` en `app.js`.
