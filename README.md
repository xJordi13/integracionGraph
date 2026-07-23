# Nexo Mail

Centro de mensajería distribuido que permite iniciar sesión con Microsoft, enviar correos
mediante Microsoft Graph y conservar una bitácora de entregas en PostgreSQL.

## Integrantes y contribuciones

- **Jordi Palma:** realizó la integración general del proyecto, organizó la configuración,
  verificó su funcionamiento y preparó la presentación final.
- **David Castro:** diseñó la apariencia de la aplicación y trabajó en la experiencia de
  inicio de sesión, redacción y visualización de los mensajes.
- **Jeremy Pérez:** desarrolló el registro de los correos enviados y la conservación de la
  información para consultar el historial.

## Arquitectura

- **Nexo Web:** React 19, Vite y MSAL Browser.
- **Nexo API:** Express, TypeScript y PostgreSQL.
- **Orquestación:** Aspire AppHost 13.4.
- **Proveedor de correo:** Microsoft Graph `POST /me/sendMail`.

Aspire levanta tres recursos:

1. `nexo-db`: PostgreSQL 16.
2. `nexo-api`: API REST y migración automática de la base de datos.
3. `nexo-web`: interfaz web y proxy hacia la API.

## Requisitos

- Node.js 20.19 o una versión compatible indicada en `package.json`.
- Docker Desktop en ejecución.
- Aspire CLI 13.4.
- Una aplicación propia registrada en Microsoft Entra ID para habilitar el envío.

## Configuración de Microsoft Entra ID

El repositorio no incluye identificadores de terceros. Crea una aplicación de tipo SPA en
Microsoft Entra ID y agrega como URI de redirección:

```text
http://localhost:5174
```

Copia `frontend/.env.example` como `frontend/.env` y completa:

```dotenv
VITE_AZURE_TENANT_ID=tu-tenant-id
VITE_AZURE_CLIENT_ID=tu-client-id
VITE_GRAPH_SCOPES=User.Read Mail.Send
```

La aplicación registrada necesita los permisos delegados `User.Read` y `Mail.Send`. Sin
estos valores, todo el entorno inicia y la interfaz puede consultarse, pero el botón para
conectar Microsoft permanece deshabilitado.

## Instalación

Desde la raíz del proyecto:

```powershell
npm run install:all
npm run build
```

## Ejecución

Con Docker Desktop abierto:

```powershell
npm run dev
```

Aspire mostrará el dashboard. También puedes abrir directamente:

```text
http://localhost:5174
```

La contraseña local de PostgreSQL usa `nexo-local` de manera predeterminada. Para
reemplazarla durante el desarrollo:

```powershell
$env:NEXO_DB_PASSWORD = "otra-clave-local"
npm run dev
```

## API REST

```http
GET /health
GET /api/email-logs
POST /api/email-logs
```

Ejemplo de registro:

```json
{
  "authenticatedUser": "usuario@empresa.com",
  "recipients": ["destino@empresa.com"],
  "subject": "Actualización semanal",
  "htmlBody": "<p>Contenido del mensaje</p>",
  "status": "Entregado",
  "graphStatusCode": 202
}
```

## Evidencias

La carpeta `evidencias` se conserva sin cambios para que las capturas puedan actualizarse
después de configurar la cuenta de Microsoft y probar un envío real.

## Seguridad y propiedad

- Los IDs de Tenant y Client se mantienen fuera del código fuente.
- Los archivos `.env` están ignorados por Git.
- El repositorio no debe apuntar al remoto del proyecto del que se obtuvo la base; agrega
  tu propio remoto cuando tengas creado el repositorio de destino.
