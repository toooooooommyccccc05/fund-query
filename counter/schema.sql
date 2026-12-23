-- 每個網站一張訪客表。id：瀏覽器第一次開啟網頁時產生的隨機編號；last：最後一次回報的時間（Unix 秒）
CREATE TABLE IF NOT EXISTS visitor (n INTEGER PRIMARY KEY, id TEXT NOT NULL UNIQUE, last INTEGER NOT NULL);
CREATE INDEX IF NOT EXISTS visitor_last ON visitor (last);
CREATE TABLE IF NOT EXISTS visitor_p (n INTEGER PRIMARY KEY, id TEXT NOT NULL UNIQUE, last INTEGER NOT NULL);
CREATE INDEX IF NOT EXISTS visitor_p_last ON visitor_p (last);
-- 累計人次；第一次建立時以當時的累計人數為起點
CREATE TABLE IF NOT EXISTS stat (k TEXT PRIMARY KEY, v INTEGER NOT NULL);
INSERT OR IGNORE INTO stat (k, v) SELECT 'visits', COALESCE(MAX(n), 0) FROM visitor;
INSERT OR IGNORE INTO stat (k, v) VALUES ('visits_p', 0);
-- 每日總次數，不含任何訪客編號。day：台灣日期；k 的種類見 worker.js 開頭
CREATE TABLE IF NOT EXISTS daily (day TEXT NOT NULL, site TEXT NOT NULL, k TEXT NOT NULL, v INTEGER NOT NULL, PRIMARY KEY (day, site, k)) WITHOUT ROWID;
