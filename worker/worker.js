// Cloudflare Worker — proxy "cek nama pemilik rekening" pakai ApiValidasi
// Deploy: Workers & Pages → Create Worker → paste kode ini.
// Rahasia: buka Settings → Variables and Secrets → Add → nama "API_KEY", isi API key ApiValidasi (Type: Secret).
// Endpoint: GET /rek?code=014&no=1234567890  →  { ok:true, name:"NAMA PEMILIK" }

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

    const code = (u.searchParams.get('code') || '').replace(/\D/g, '').slice(0, 3);
    const no = (u.searchParams.get('no') || '').replace(/\D/g, '').slice(0, 16);
    if (code.length !== 3 || no.length < 10 || no.length > 16) {
      return json({ ok: false, message: 'Kode bank atau nomor rekening tidak valid' }, 400);
    }
    if (!env.API_KEY) return json({ ok: false, message: 'Secret API_KEY belum diset di Worker' }, 500);

    // cache nama yang sudah pernah ketemu (24 jam) biar kuota nggak habis buat cek ulang
    const cache = typeof caches !== 'undefined' && caches.default ? caches.default : null;
    const cacheKey = new Request('https://rek-cache.internal/rek?code=' + code + '&no=' + no);
    if (cache) {
      const hit = await cache.match(cacheKey);
      if (hit) {
        const d = await hit.json();
        return json({ ok: true, name: d.name, cached: true }, 200);
      }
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
    if (r.ok && data && data.success && data.data && data.data.account_name) {
      const name = String(data.data.account_name);
      if (cache) {
        const resp = new Response(JSON.stringify({ name }), { headers: { 'Content-Type': 'application/json', 'Cache-Control': 'max-age=86400' } });
        await cache.put(cacheKey, resp);
      }
      return json({ ok: true, name, cached: false }, 200);
    }
    const msg = (data && data.message) || (data && data.error_code) || ('HTTP ' + r.status);
    return json({ ok: false, message: String(msg) }, 200);
  }
};
