// 線上人數與總使用人數。只存隨機編號與最後回報時間，不存 IP、姓名或瀏覽內容。
// 線上：最近 ONLINE_SECONDS 秒內有回報的瀏覽器數。總人數：不重複的編號數（資料列不刪除，所以等於最大的 n）。
const ONLINE_SECONDS = 150; // 網頁每 60 秒回報一次，容許漏一次

export default {
  async fetch(req, env) {
    const origin = req.headers.get('Origin') || '';
    if (origin !== env.SITE_ORIGIN) return new Response('forbidden', { status: 403 });
    const headers = { 'Access-Control-Allow-Origin': origin, 'Cache-Control': 'no-store', Vary: 'Origin' };
    if (req.method !== 'POST') return new Response('method not allowed', { status: 405, headers });
    const id = (await req.text()).slice(0, 64);
    if (!/^[0-9a-f]{32}$/.test(id)) return new Response('bad id', { status: 400, headers });
    const now = Math.floor(Date.now() / 1000);
    const [, r] = await env.DB.batch([
      env.DB.prepare('INSERT INTO visitor (id, last) VALUES (?1, ?2) ON CONFLICT (id) DO UPDATE SET last = ?2').bind(id, now),
      env.DB.prepare('SELECT (SELECT COUNT(*) FROM visitor WHERE last > ?1) AS online, (SELECT MAX(n) FROM visitor) AS total').bind(now - ONLINE_SECONDS),
    ]);
    return Response.json(r.results[0], { headers });
  },
};
