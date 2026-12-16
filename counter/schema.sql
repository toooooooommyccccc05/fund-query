-- id：瀏覽器第一次開啟網頁時產生的隨機編號；last：最後一次回報的時間（Unix 秒）
CREATE TABLE IF NOT EXISTS visitor (n INTEGER PRIMARY KEY, id TEXT NOT NULL UNIQUE, last INTEGER NOT NULL);
CREATE INDEX IF NOT EXISTS visitor_last ON visitor (last);
