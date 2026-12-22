# Worker cek nama pemilik rekening (ApiValidasi)

1. Buka https://dash.cloudflare.com → Workers & Pages → Create Worker (nama bebas, mis. `wira-rek`).
2. Paste isi `worker.js` → Deploy.
3. Settings → Variables and Secrets → Add → Type: Secret, Variable name: `API_KEY`, value: API key ApiValidasi → Save & Deploy.
4. URL Worker jadi: `https://wira-rek.<subdomain>.workers.dev/rek` — salin, itu yang dipasang di `REK_API_URL` pada `index.html`.

Catatan:
- Jangan taruh API key di HTML/repo — cuma di Worker secret.
- Worker ini cuma nerima GET /rek dari origin GitHub Pages app (dan `null` buat file://) dan cuma jalan di subpath `/rek`.
- Hasil yang ketemu di-cache 24 jam di Cloudflare (hemat kuota).
