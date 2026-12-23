// 兩個網站共用的人數與用量統計。
// 每位訪客只存隨機編號與最後回報時間；用量只存「每日總次數」，不記錄是誰點的，也不存 IP、姓名或搜尋文字。
//
// POST：網頁每 60 秒回報一次，內容 {id, site, m: 是否手機, ev: {項目: 次數}}（舊版網頁只送 id，仍可用）
// GET ?days=30：統計頁用的彙總數字
//
// daily 的 k：people 當日人數、visits 人次、new 新訪客、mobile 用手機的人數、h00～h23 各時段人次、
//            bank:通路、fund:基金代號、act:功能（xlsx、csv、copy）
//
// 線上：最近 ONLINE_SECONDS 秒內有回報的瀏覽器數。總人數：不重複的編號數（資料列不刪除，所以等於最大的 n）。
// 人次：新的編號，或距離上次回報超過 VISIT_GAP 秒再回來，就加 1。
const ONLINE_SECONDS = 150; // 網頁每 60 秒回報一次，容許漏一次
const VISIT_GAP = 1800; // 30 分鐘
const TAIWAN = 8 * 3600;
const MAX_EVENTS = 30; // 一次回報最多幾種項目、每種最多幾次，避免被灌大量資料
const MAX_COUNT = 50;
const SITES = {
  query: { table: 'visitor', visits: 'visits', ev: /^(bank:[\u4e00-\u9fff]{2,4}|fund:[A-Z0-9]{4,10}|act:(xlsx|copy))$/ },
  portfolio: { table: 'visitor_p', visits: 'visits_p', ev: /^(fund:\d{4,8}|act:(xlsx|csv))$/ },
};
const TOTALS = "('people','visits','new','mobile')";

const dayOf = t => new Date((t + TAIWAN) * 1000).toISOString().slice(0, 10);

function parse(text) {
  if (/^[0-9a-f]{32}$/.test(text)) return { id: text, site: 'query', ev: {} };
  try {
    const b = JSON.parse(text);
    if (/^[0-9a-f]{32}$/.test(b.id) && Object.hasOwn(SITES, b.site)) return { ...b, ev: b.ev && typeof b.ev === 'object' ? b.ev : {} };
  } catch (e) {}
  return null;
}

async function report(db, { id, site, m, ev }, now) {
  const { table, visits, ev: allowed } = SITES[site], day = dayOf(now), hour = new Date((now + TAIWAN) * 1000).toISOString().slice(11, 13);
  const midnight = Math.floor((now + TAIWAN) / 86400) * 86400 - TAIWAN;
  // 這個編號在 since 之後沒有回報過，才加 1。要在更新 last 之前判斷；batch 是同一個交易，依序執行
  const bump = (k, since) => db.prepare(`INSERT INTO daily (day, site, k, v) SELECT ?1, ?2, ?3, 1 WHERE NOT EXISTS (SELECT 1 FROM ${table} WHERE id = ?4 AND last > ?5) ON CONFLICT (day, site, k) DO UPDATE SET v = v + 1`).bind(day, site, k, id, since);
  const events = Object.entries(ev).filter(([k, v]) => allowed.test(k) && Number.isInteger(v) && v > 0).slice(0, MAX_EVENTS);
  const out = await db.batch([
    bump('people', midnight - 1), bump('new', -1), bump('visits', now - VISIT_GAP), bump('h' + hour, now - VISIT_GAP),
    ...(m ? [bump('mobile', midnight - 1)] : []),
    db.prepare(`UPDATE stat SET v = v + 1 WHERE k = ?3 AND NOT EXISTS (SELECT 1 FROM ${table} WHERE id = ?1 AND last > ?2)`).bind(id, now - VISIT_GAP, visits),
    db.prepare(`INSERT INTO ${table} (id, last) VALUES (?1, ?2) ON CONFLICT (id) DO UPDATE SET last = ?2`).bind(id, now),
    ...events.map(([k, v]) => db.prepare('INSERT INTO daily (day, site, k, v) VALUES (?1, ?2, ?3, ?4) ON CONFLICT (day, site, k) DO UPDATE SET v = v + ?4').bind(day, site, k, Math.min(v, MAX_COUNT))),
    current(db, site, now),
  ]);
  return out.at(-1).results[0];
}

const current = (db, site, now) => db.prepare(`SELECT (SELECT COUNT(*) FROM ${SITES[site].table} WHERE last > ?1) AS online, (SELECT COALESCE(MAX(n), 0) FROM ${SITES[site].table}) AS total, (SELECT v FROM stat WHERE k = ?2) AS visits`).bind(now - ONLINE_SECONDS, SITES[site].visits);

async function summary(db, days, now) {
  const from = dayOf(now - (days - 1) * 86400), names = Object.keys(SITES);
  const [first, daily, sum, ...cur] = await db.batch([
    db.prepare('SELECT MIN(day) AS day FROM daily'),
    db.prepare(`SELECT day, site, k, v FROM daily WHERE day >= ?1 AND k IN ${TOTALS} ORDER BY day`).bind(from),
    db.prepare(`SELECT site, k, SUM(v) AS v FROM daily WHERE day >= ?1 AND k NOT IN ${TOTALS} GROUP BY site, k ORDER BY v DESC, k`).bind(from),
    ...names.map(s => current(db, s, now)),
  ]);
  return { first: first.results[0].day, from, today: dayOf(now), now: Object.fromEntries(names.map((s, i) => [s, cur[i].results[0]])), daily: daily.results, sum: sum.results };
}

export default {
  async fetch(req, env) {
    const origin = req.headers.get('Origin') || '';
    if (origin !== env.SITE_ORIGIN) return new Response('forbidden', { status: 403 });
    const headers = { 'Access-Control-Allow-Origin': origin, 'Cache-Control': 'no-store', Vary: 'Origin' };
    const now = Math.floor(Date.now() / 1000);
    if (req.method === 'GET') {
      const days = Number(new URL(req.url).searchParams.get('days'));
      return Response.json(await summary(env.DB, [7, 30, 90, 365].includes(days) ? days : 30, now), { headers: { ...headers, 'Cache-Control': 'max-age=60' } });
    }
    if (req.method !== 'POST') return new Response('method not allowed', { status: 405, headers });
    const data = parse((await req.text()).slice(0, 4000));
    if (!data) return new Response('bad id', { status: 400, headers });
    return Response.json(await report(env.DB, data, now), { headers });
  },
};
