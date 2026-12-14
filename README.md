# Seguimiento de metas comerciales

Tablero web que lee los informes de ventas desde una carpeta de Google Drive. **El repositorio no contiene datos: no suba archivos de Excel.**

## 1. Carpeta de Drive
- Informe del mes: el nombre debe contener `seguimiento`.
- Histórico: el nombre debe contener `historico` o `por_asesor`.
- Manténgalos en formato .xlsx. Comparta la carpeta solo con las personas autorizadas, como lectores.

## 2. Google Cloud (una sola vez) — https://console.cloud.google.com
1. Cree un proyecto y active **Google Drive API**.
2. Configure la pantalla de consentimiento (Google Auth Platform). Con Google Workspace, elija *Interno*; con Gmail, *Externo* en modo de prueba y agregue cada correo como usuario de prueba.
3. Agregue el permiso `.../auth/drive.readonly`.
4. Cree un **ID de cliente de OAuth** de tipo *Aplicación web*. En *Orígenes autorizados de JavaScript* ponga `https://SU-USUARIO.github.io` (sin ruta ni barra final).
5. No necesita secreto de cliente ni clave de API.

## 3. Publicación
1. Escriba el ID de cliente y el ID de la carpeta en `config.js`.
2. Suba todos los archivos de esta carpeta al repositorio.
3. En el repositorio: *Settings → Pages → Deploy from a branch → main*.

## Uso
Abra la dirección de GitHub Pages y pulse **Conectar Drive**. La página revisa la carpeta cada 60 segundos. La sesión de Google vence más o menos cada hora; pulse **Reconectar Drive**.

## Privacidad
Cualquiera que tenga acceso de lectura a la carpeta puede ver todos los asesores y clientes. Las notas de gestión y compromisos se guardan solo en el navegador de cada persona.
