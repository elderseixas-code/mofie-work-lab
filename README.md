# Mofie Work Lab · Depósito

Panel interno de **Proyecto Color Brasil** para que el depósito arme y despache sin errores los pedidos de **Mercado Livre Brasil**.

Corre gratis sobre **Google Apps Script** (servidor + página web) y guarda sus datos en una planilla de Google privada.

## Qué hace

- **Pedidos en vivo** desde la API de Mercado Livre: producto, SKU, color, tipo y cantidad, agrupados por pack.
- Pestañas **Pedidos**, **Envios de hoje**, **Envios de amanhã** y **Separação do dia** (picking consolidado), con los horarios exactos de corte y colecta de Mercado Livre.
- **Hoja de pedido imprimible**, etiqueta de envío, checklist de armado y estados: pendiente → en armado → conferido → despachado.
- **Tomar pedidos desde el celular**: cada colaborador toma sus pedidos (por defecto hasta 20), quedan a su nombre para todos y se imprimen en orden de urgencia.
- **Excel de informes**: pedidos conferidos por fecha, con cliente, cuenta de ML, venta, orden Ecom, producto, quién lo armó y a qué hora.
- **Ecom (EcomExperts)**: trae los pedidos pagados pendientes de envío, separados por origen (Mercado Livre / Página web), con los datos del cliente para corroborar, y deja responder las preguntas de Mercado Livre.
- **Usuarios y permisos**: el admin crea a cada colaborador y elige qué pestañas, tipos de envío y acciones ve.
- **Control del admin**: resumen del día, rendimiento por persona, alertas de atraso y registro de actividad.
- **Pós-venda**: mensajes, preguntas y reclamos de Mercado Livre en un solo lugar.
- **WhatsApp Business** compartido (WhatsApp Cloud API).
- **MOFIE LAB**: soporte interno donde los colaboradores mandan sus dudas al admin.
- Tres idiomas: português (Brasil), español (Argentina) e English (UK).

## Archivos

| Archivo | Qué es |
|---|---|
| `Codigo.gs` | Servidor (Apps Script) |
| `Index.html` | Toda la interfaz. Sin Apps Script abre en modo demostración |
| `appsscript.json` | Manifiesto del proyecto |
| `whatsapp-relay.js` | Cloudflare Worker que verifica los webhooks de Meta y los reenvía |
| `LEEME.md` | Guía de instalación paso a paso |

## Seguridad

- **Ninguna clave está en este repositorio.** El Client Secret de Mercado Livre, los tokens de Mercado Livre y de WhatsApp, la clave del webhook y el código de instalación se guardan en las *Propiedades del script* de Google, que solo ve el dueño del proyecto.
- Los datos (usuarios, estados, mensajes) viven en una planilla privada de Google Drive.
- Contraseñas guardadas con SHA-256, sal única por usuario y 5.000 rondas; nunca en texto plano. Cinco intentos fallidos bloquean el usuario 15 minutos.
- Sesiones con token aleatorio que vencen a las 6 horas; desactivar a un usuario corta su sesión.
- Todos los permisos se verifican en el servidor, no solo en la pantalla.
- Todo texto que viene de clientes o de Mercado Livre se escapa antes de mostrarlo, y lo que se escribe en la planilla se guarda como texto, sin fórmulas.
- El webhook de WhatsApp verifica la firma de Meta (HMAC-SHA256) en tiempo constante.
- El primer admin solo se puede crear con un código de instalación de un solo uso.

¿Encontraste un problema de seguridad? Avisá en privado al dueño del repositorio en lugar de abrir un issue público.

---

© Proyecto Color Brasil. Todos los derechos reservados.
