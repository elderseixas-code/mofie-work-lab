# Mofie Work Lab · Depósito (Google Apps Script)

Panel de pedidos de Mercado Livre Brasil para el depósito. Incluye:
- **Login** con usuario y contraseña para cada persona.
- **Inicio:** saludo, reloj, clima, pedidos de hoy, horarios de corte y retiro de Mercado Livre y, para el admin, alertas y equipo.
- **Pedidos, Envíos de hoy, Envíos de mañana y Picking:** con checklist, estados, hoja imprimible y etiqueta de Mercado Livre.
- **Admin:**
  - **Equipo:** crear usuarios y elegir con llaves qué pestañas ve cada uno, qué tipos de envío, qué acciones puede hacer y si ve solo los pedidos que tiene asignados.
  - **Control:** resumen del día, rendimiento por persona, alertas de atraso y registro de actividad.
  - **Conexión:** las claves de Mercado Livre y la ciudad del clima.
- Tres idiomas: PT-BR (principal), ES-AR y EN-GB.

## Archivos
| Archivo | Dónde va en Apps Script |
|---|---|
| `Codigo.gs` | Archivo de script (reemplaza el contenido de `Código.gs`) |
| `Index.html` | Archivo HTML llamado exactamente **Index** |
| `appsscript.json` | Manifiesto (Configuración del proyecto → "Mostrar el archivo de manifiesto appsscript.json") |

## Instalación (una sola vez, unos 10 minutos)
1. Entrá a https://script.google.com → **Nuevo proyecto**. Ponele de nombre "Mofie Work Lab · Depósito".
2. Pegá `Codigo.gs` en `Código.gs`. Creá un archivo HTML llamado **Index** y pegá `Index.html`. Activá el manifiesto en Configuración y pegá `appsscript.json`. Guardá.
3. Elegí la función **instalar** y tocá **Ejecutar**. Aceptá los permisos de Google: la app necesita la planilla de datos, conectarse a Mercado Livre y crear el disparador de cada 10 minutos.
   En el **Registro de ejecución** aparece el **CÓDIGO DE INSTALACIÓN** de 6 dígitos.
4. **Implementar → Nueva implementación → Aplicación web**
   - Ejecutar como: **Yo**
   - Quién tiene acceso: **Cualquier usuario**. Hace falta para que tu equipo entre con usuario y contraseña de la app, sin cuenta de Google. Igual, nadie ve nada sin iniciar sesión.
   - Copiá el link que termina en **/exec**.
5. Abrí ese link. Vas a ver **Crear administrador**: cargá el código, tu nombre, tu usuario y tu contraseña.
6. En **Conexión** copiá la **URI de redirect** que aparece ahí y usala para crear la aplicación en https://developers.mercadolivre.com.br/devcenter, con la cuenta vendedora. Activá los permisos de pedidos/ventas, envíos y acceso offline.
7. Volvé a **Conexión**, pegá el **Client ID** y el **Client Secret**, tocá **Guardar claves** y después **Conectar con Mercado Livre**. Autorizá y volvé al panel.
8. En **Equipo** creá a cada colaborador con sus permisos.

## Dónde quedan los datos
- **Planilla "Depósito ML · Datos"** en tu Drive. Pestañas:
  - **Usuarios:** las contraseñas guardadas como hash, nunca en texto.
  - **Estados:** cada pedido con quién lo armó, controló o despachó y a qué hora.
  - **Actividad:** el registro completo.
  - **Cache:** los datos de Mercado Livre.
- **Propiedades del script:** claves de Mercado Livre, tokens y ciudad del clima. No aparecen en la planilla ni en la pantalla.

## Notas
- La app se actualiza sola cada 10 minutos, y el botón **Actualizar** fuerza una actualización. El límite del botón es una cada 30 segundos.
- **Atrasos:** se mide por separado si se **controló** y si se **despachó** después del corte de Mercado Livre de cada pedido. Si Mercado Livre registra el despacho, se usa su hora exacta.
- **Seguridad:**
  - Después de 5 contraseñas equivocadas, el usuario queda bloqueado 15 minutos.
  - Si desactivás a alguien, pierde la sesión en el momento.
  - Las sesiones duran 6 horas sin actividad.
- **Cambios en el código:** si cambiás algo, hacé **Implementar → Gestionar implementaciones → editar → Nueva versión** para que el link /exec use la versión nueva.

## Postventa (reclamos, mensajes de Mercado Livre, preguntas y WhatsApp)
- **Reclamos, mensajes de posventa y preguntas** de Mercado Livre aparecen solos cuando conectás la API de Mercado Livre. En la aplicación del DevCenter marcá también los permisos de **mensajes**, **preguntas/respuestas** y **reclamos (post-purchase)**.
- **WhatsApp Business** usa la API oficial de Meta (Cloud API):
  1. En Meta: Business Manager → app tipo Business → producto WhatsApp → agregar el número y verificarlo.
  2. Creá un **Cloudflare Worker** (gratis) con el código de `whatsapp-relay.js`. Cargá las variables `VERIFY_TOKEN` (una palabra que inventás), `APP_SECRET` (clave secreta de la app de Meta) y `FORWARD_URL` (la "URL del relé" que muestra Mofie en Conexión → WhatsApp).
  3. En Meta → WhatsApp → Configuración: URL del webhook = la del Worker; token de verificación = tu `VERIFY_TOKEN`; suscribite a **messages**.
  4. En Mofie → Conexión → WhatsApp: número, Phone Number ID, WhatsApp Business Account ID y token permanente.
- Permisos por colaborador: **Postventa** (ve la sección) y **Responder mensajes**.
- WhatsApp solo deja responder dentro de las 24 h del último mensaje del cliente. Pasado ese plazo hace falta una plantilla aprobada por Meta (no incluida todavía).
- Los mensajes de Mercado Livre tienen un máximo de 350 caracteres.

## MOFIE LAB · soporte interno

Botón redondo abajo a la derecha, visible para todos después de entrar.
- **Colaborador:** escribe su duda; ve un saludo en el idioma de la página y las respuestas del admin.
- **Admin:** ve la lista de conversaciones con los mensajes sin leer, responde a cada colaborador y puede escribirle primero a cualquiera.
- Los mensajes se guardan en la hoja **Soporte** de la planilla. Solo los admins pueden leer todas las conversaciones.
