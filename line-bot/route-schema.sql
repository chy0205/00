CREATE TABLE IF NOT EXISTS line_routes (
  user_key TEXT PRIMARY KEY NOT NULL,
  platform TEXT NOT NULL CHECK (platform IN ('00','17'))
);