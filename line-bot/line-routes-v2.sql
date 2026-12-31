-- Run once immediately before deploying the new Worker. Existing line_routes remains unchanged.
CREATE TABLE IF NOT EXISTS line_routes_v2 (
  user_key TEXT PRIMARY KEY NOT NULL,
  platform TEXT NOT NULL CHECK (platform IN ('00','16','17')),
  switchable INTEGER NOT NULL DEFAULT 1 CHECK (switchable IN (0,1))
);
INSERT OR IGNORE INTO line_routes_v2 (user_key,platform,switchable)
SELECT user_key,platform,1 FROM line_routes;
SELECT platform,COUNT(*) AS routes FROM line_routes_v2 GROUP BY platform;
