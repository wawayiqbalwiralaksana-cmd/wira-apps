export default {
  async fetch(request, env) {
    const origin = request.headers.get('Origin') || '';
    const ok = ['https://wawayiqbalwiralaksana-cmd.github.io', 'null'];
    const cors = {
      'Access-Control-Allow-Origin': ok.includes(origin) ? origin : ok[0],
      'Access-Control-Allow-Methods': 'GET, OPTIONS',
      'Access-Control-Allow-Headers': 'Content-Type',
      'Vary': 'Origin',
      'Cache-Control': 'no-store'
    };
    const json = (o, s) => new Response(JSON.stringify(o), { status: s, headers: { 'Content-Type': 'application/json; charset=utf-8', ...cors } });
    if (request.method === 'OPTIONS') return new Response(null, { status: 204, headers: cors });
    if (request.method !== 'GET') return json({ ok: false, message: 'Method not allowed' }, 405);
    const u = new URL(request.url);
    if (u.pathname !== '/rek') return json({ ok: false, message: 'Not found' }, 404);
    const code = (u.searchParams.get('code') || '').replace(/\D/g, '').slice(0, 4);
    const no = (u.searchParams.get('no') || '').replace(/\D/g, '').slice(0, 16);
    if (code.length < 3 || code.length > 4 || no.length < 10 || no.length > 16) return json({ ok: false, message: 'Kode bank atau nomor rekening tidak valid' }, 400);
    if (!env.API_KEY) return json({ ok: false, message: 'Secret API_KEY belum diset di Worker' }, 500);
    const cache = typeof caches !== 'undefined' && caches.default ? caches.default : null;
    const ck = new Request('https://rek-cache.internal/rek?code=' + code + '&no=' + no);
    const bk = new Request('https://rek-cache.internal/saldo');
    if (cache) {
      const hit = await cache.match(ck);
      if (hit) {
        const d = await hit.json();
        let bal = null;
        try { const bh = await cache.match(bk); if (bh) { const bd = await bh.json(); if (typeof bd.balance === 'number') bal = bd.balance; } } catch (e) {}
        return json({ ok: true, name: d.name, cached: true, balance: bal }, 200);
      }
    }
    let r;
    try { r = await fetch('https://app.apivalidasi.my.id/api/v3/validate?code=' + code + '&accountNumber=' + no, { headers: { 'X-API-Key': env.API_KEY, 'Accept': 'application/json' } }); }
    catch (e) { return json({ ok: false, message: 'Gagal menghubungi ApiValidasi' }, 502); }
    let data = null;
    try { data = await r.json(); } catch (e) {}
    const billing = data && data.billing ? data.billing : null;
    const balance = billing && typeof billing.balance_after === 'number' ? billing.balance_after
      : (billing && typeof billing.balance === 'number' ? billing.balance : null);
    if (r.ok && data && data.success && data.data && data.data.account_name) {
      const name = String(data.data.account_name);
      if (cache) {
        await cache.put(ck, new Response(JSON.stringify({ name }), { headers: { 'Content-Type': 'application/json', 'Cache-Control': 'max-age=86400' } }));
        if (balance !== null) await cache.put(bk, new Response(JSON.stringify({ balance }), { headers: { 'Content-Type': 'application/json', 'Cache-Control': 'max-age=86400' } }));
      }
      return json({ ok: true, name, cached: false, balance }, 200);
    }
    return json({ ok: false, message: String((data && (data.message || data.error_code)) || ('HTTP ' + r.status)), balance }, 200);
  }
};
