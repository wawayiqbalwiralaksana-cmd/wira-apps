// Cloudflare Worker — proxy "cek nama pemilik rekening" pakai ApiValidasi
// Deploy: Workers & Pages → Create Worker → paste kode ini.
// Rahasia: buka Settings → Variables and Secrets → Add → nama "API_KEY", isi API key ApiValidasi (Type: Secret).
// Endpoint: GET /rek?code=014&no=1234567890  →  { ok:true, name:"NAMA PEMILIK", balance:9950 }

export default {
  async fetch(request, env) {
    const ALLOWED_ORIGINS = ['https://wawayiqbalwiralaksana-cmd.github.io', 'null'];
    const origin = request.headers.get('Origin') || '';
    const allowOrigin = ALLOWED_ORIGINS.includes(origin) ? origin : ALLOWED_ORIGINS[0];
    const cors = {
      'Access-Control-Allow-Origin': allowOrigin,
      'Access-Control-Allow-Methods': 'GET, OPTIONS',
      'Access-Control-Allow-Headers': 'Content-Type',
      'Vary': 'Origin',
      'Cache-Control': 'no-store'
    };
    const json = (obj, status) => new Response(JSON.stringify(obj), {
      status,
      headers: { 'Content-Type': 'application/json; charset=utf-8', ...cors }
    });
    if (request.method === 'OPTIONS') return new Response(null, { status: 204, headers: cors });
    if (request.method !== 'GET') return json({ ok: false, message: 'Method not allowed' }, 405);

    const u = new URL(request.url);
    if (u.pathname !== '/rek') return json({ ok: false, message: 'Not found' }, 404);

    const code = (u.searchParams.get('code') || '').replace(/\D/g, '').slice(0, 4);
    const no = (u.searchParams.get('no') || '').replace(/\D/g, '').slice(0, 16);
    if (code.length < 3 || code.length > 4 || no.length < 10 || no.length > 16) {
      return json({ ok: false, message: 'Kode bank atau nomor rekening tidak valid' }, 400);
    }
    if (!env.API_KEY) return json({ ok: false, message: 'Secret API_KEY belum diset di Worker' }, 500);

    // cache nama yang sudah pernah ketemu di KV (24 jam) — hemat kuota ACoin
    // catatan: caches.default nggak jalan di *.workers.dev, makanya pakai KV binding REK_CACHE
    const kv = env.REK_CACHE || null;
    const kvKey = 'rek:' + code + ':' + no;
    if (kv) {
      try {
        const hit = await kv.get(kvKey);
        if (hit) {
          let bal = null;
          try { const b = await kv.get('saldo'); if (b !== null && b !== '') bal = Number(b); } catch (e) {}
          return json({ ok: true, name: hit, cached: true, cacheReady: true, balance: bal }, 200);
        }
      } catch (e) {}
    }

    let r;
    try {
      r = await fetch('https://app.apivalidasi.my.id/api/v3/validate?code=' + code + '&accountNumber=' + no, {
        headers: { 'X-API-Key': env.API_KEY, 'Accept': 'application/json' }
      });
    } catch (e) {
      return json({ ok: false, message: 'Gagal menghubungi ApiValidasi' }, 502);
    }
    let data = null;
    try { data = await r.json(); } catch (e) {}
    const billing = data && data.billing ? data.billing : null;
    const balance = billing && typeof billing.balance_after === 'number' ? billing.balance_after
      : (billing && typeof billing.balance === 'number' ? billing.balance : null);
    if (r.ok && data && data.success && data.data && data.data.account_name) {
      const name = String(data.data.account_name);
      if (kv) {
        try { await kv.put(kvKey, name, { expirationTtl: 86400 }); } catch (e) {}
        if (balance !== null) { try { await kv.put('saldo', String(balance)); } catch (e) {} }
      }
      return json({ ok: true, name, cached: false, cacheReady: !!kv, balance }, 200);
    }
    const msg = (data && data.message) || (data && data.error_code) || ('HTTP ' + r.status);
    return json({ ok: false, message: String(msg), cacheReady: !!kv, balance }, 200);
  }
};
