// Пересыльщик склад-бота: принимает сообщения от Telegram и передаёт их скрипту Google.
// Секреты воркера: RELAY_SECRET, SCRIPT_URL.

const CODE_VERSION = '1.0 · 2';

export default {
  async fetch(request, env, ctx) {
    const url = new URL(request.url);

    if (request.method !== 'POST') {
      return new Response('Склад-бот, пересыльщик ' + CODE_VERSION);
    }
    if (!env.RELAY_SECRET || request.headers.get('X-Telegram-Bot-Api-Secret-Token') !== env.RELAY_SECRET) {
      return new Response('forbidden', { status: 403 });
    }

    const scriptUrl = String(env.SCRIPT_URL || '').trim();
    const target = scriptUrl + (scriptUrl.includes('?') ? '&' : '?') + 'key=' + encodeURIComponent(env.RELAY_SECRET);
    const post = (body) => fetch(target, { method: 'POST', headers: { 'content-type': 'application/json' }, body, redirect: 'follow' });

    // Проверка цепочки: её вызывает функция proverit из скрипта.
    if (url.pathname === '/check') {
      const out = { version: CODE_VERSION, script_url: !!scriptUrl, ends_exec: /\/exec$/.test(scriptUrl) };
      if (scriptUrl) {
        try { const g = await fetch(scriptUrl); out.get = { status: g.status, text: (await g.text()).slice(0, 200) }; }
        catch (e) { out.get = { error: String(e) }; }
        try { const p = await post('{"ping":1}'); out.post = { status: p.status, text: (await p.text()).slice(0, 200) }; }
        catch (e) { out.post = { error: String(e) }; }
      }
      return new Response(JSON.stringify(out), { headers: { 'content-type': 'application/json' } });
    }

    if (url.pathname !== '/webhook') {
      return new Response('not found', { status: 404 });
    }

    const body = await request.text();

    // Пропускаем только сообщения с текстом или подписью — остальное скрипту не нужно.
    let update;
    try { update = JSON.parse(body); } catch (e) { return new Response('ok'); }
    const msg = update && update.message;
    if (!msg || !(msg.text || msg.caption)) return new Response('ok');
    if (!scriptUrl) return new Response('ok');

    // Telegram получает «ok» сразу, скрипт работает сколько нужно.
    ctx.waitUntil(post(body).catch(() => {}));
    return new Response('ok');
  }
};
