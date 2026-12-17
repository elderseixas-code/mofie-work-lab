// Mofie Work Lab · relé de WhatsApp (Cloudflare Worker, plan gratis)
// Recibe los avisos de Meta (webhook), verifica que vengan de Meta y los pasa a la app de Apps Script.
//
// Variables del Worker (Settings → Variables and Secrets):
//   VERIFY_TOKEN  → una palabra secreta que inventás; la misma va en Meta → WhatsApp → Configuración → Webhook
//   APP_SECRET    → "Clave secreta de la app" de Meta (Configuración de la app → Básica)
//   FORWARD_URL   → la "URL del relé" que muestra Mofie en Conexión → WhatsApp
//
// En Meta, la URL del webhook es la del Worker (https://….workers.dev) y hay que suscribirse al campo "messages".
export default {
  async fetch(req, env, ctx) {
    const url = new URL(req.url);
    if (req.method === 'GET') {
      if (url.searchParams.get('hub.mode') === 'subscribe' && url.searchParams.get('hub.verify_token') === env.VERIFY_TOKEN) {
        return new Response(url.searchParams.get('hub.challenge') || '', { status: 200 });
      }
      return new Response('forbidden', { status: 403 });
    }
    if (req.method !== 'POST') return new Response('ok');
    const body = await req.text();
    const firma = req.headers.get('x-hub-signature-256') || '';
    // Verificación de la firma de Meta en tiempo constante (crypto.subtle.verify).
    const hex = firma.startsWith('sha256=') ? firma.slice(7) : '';
    if (!/^[0-9a-f]{64}$/i.test(hex)) return new Response('bad signature', { status: 401 });
    const bytes = new Uint8Array(hex.match(/../g).map(h => parseInt(h, 16)));
    const clave = await crypto.subtle.importKey('raw', new TextEncoder().encode(env.APP_SECRET), { name: 'HMAC', hash: 'SHA-256' }, false, ['verify']);
    if (!(await crypto.subtle.verify('HMAC', clave, bytes, new TextEncoder().encode(body)))) return new Response('bad signature', { status: 401 });
    if (body.length > 1e6) return new Response('too large', { status: 413 });
    // Responder rápido a Meta y reenviar en segundo plano (Apps Script contesta con una redirección).
    ctx.waitUntil(fetch(env.FORWARD_URL, { method: 'POST', body, headers: { 'Content-Type': 'application/json' }, redirect: 'follow' }));
    return new Response('ok');
  }
};
