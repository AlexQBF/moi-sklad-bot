// Пересыльщик склад-бота: принимает сообщения от Telegram и передаёт их скрипту Google.
// Секреты воркера: RELAY_SECRET, SCRIPT_URL.

const CODE_VERSION = '1.0 · 1';

export default {
  async fetch(request, env, ctx) {
    const url = new URL(request.url);

    if (request.method !== 'POST') {
      return new Response('Склад-бот, пересыльщик ' + CODE_VERSION);
    }
    if (url.pathname !== '/webhook') {
      return new Response('not found', { status: 404 });
    }
    if (!env.RELAY_SECRET || request.headers.get('X-Telegram-Bot-Api-Secret-Token') !== env.RELAY_SECRET) {
      return new Response('forbidden', { status: 403 });
    }

    const body = await request.text();

    // Пропускаем только сообщения с текстом или подписью — остальное скрипту не нужно.
    let update;
    try { update = JSON.parse(body); } catch (e) { return new Response('ok'); }
    const msg = update && update.message;
    if (!msg || !(msg.text || msg.caption)) return new Response('ok');

    const target = env.SCRIPT_URL + (env.SCRIPT_URL.includes('?') ? '&' : '?') + 'key=' + encodeURIComponent(env.RELAY_SECRET);
    // Telegram получает «ok» сразу, скрипт работает сколько нужно.
    ctx.waitUntil(
      fetch(target, { method: 'POST', headers: { 'content-type': 'application/json' }, body, redirect: 'follow' })
        .catch(() => {})
    );
    return new Response('ok');
  }
};
