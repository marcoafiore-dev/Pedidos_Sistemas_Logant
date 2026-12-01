# Pedidos de Sistemas - LOGANT

Formulario de solicitud de desarrollos/mejoras de sistemas para LOGANT. Envía las solicitudes directamente a la lista de SharePoint "Pedidos de Sistemas" vía Microsoft Graph.

## Stack
- Next.js (Pages Router) + React
- API route serverless (`pages/api/createItem.js`) que autentica con Azure AD (client_credentials) y crea el item en SharePoint vía Microsoft Graph
- API route `pages/api/uploadAttachment.js` que guarda los adjuntos en SharePoint

## Aviso de cierre
- El formulario pide un email `@logisticaantartica.com` (columna `EmailSolicitante`).
- Un flujo de Power Automate envía el aviso cuando `Estado` pasa a `Cerrado`, con los comentarios del panel Comments del pedido, y completa `AvisoCierreEnviado`.
- Escribir los comentarios antes de cerrar. En pedidos anteriores sin email, completarlo a mano antes de cerrar.

## Adjuntos
- Hasta 5 archivos de 4 MB cada uno (Vercel limita cada request a ~4,5 MB). Tipos permitidos en `lib/attachments.js`.
- Se guardan en `Documentos compartidos/Pedidos_Adjuntos/Pedido_<ID>/` del sitio Sistemas.
- La columna de texto `Adjuntos` de la lista guarda el link a esa carpeta (se muestra como "📎 Ver adjuntos" mediante formato de columna).
- Permisos: la carpeta hereda los de Documentos (solo el grupo Sistemas). No crear vínculos para compartir.
- Solo se puede adjuntar con el token temporal (15 min) que devuelve `createItem` para esa solicitud.
- El aviso por mail de Power Automate se dispara al crear el item, antes de que terminen de subir los adjuntos.

## Deploy
Producción: https://pedidos-sistemas-logant.vercel.app/

Variables de entorno requeridas en Vercel:
- `AZURE_CLIENT_ID`
- `AZURE_CLIENT_SECRET`
- `AZURE_TENANT_ID`

## Notas importantes
- El permiso `Sites.ReadWrite.All` debe estar otorgado como **Application permission bajo la API "Microsoft Graph"** (no bajo la API legacy "SharePoint") en el App Registration "Pedidos Sistemas Form" en Entra ID, con admin consent.
- Los valores de los campos tipo Choice (`Tipo`, `Sistema`, `Urgencia`, `Areadenegocio`, `Estado`) deben coincidir exactamente con las opciones configuradas en la columna correspondiente de la lista SharePoint. Si se agrega/cambia una opción en el formulario, hay que actualizar también la columna en SharePoint (y viceversa).

<!-- redeploy trigger -->
<!-- verify production auto-deploy -->
