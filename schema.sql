CREATE TABLE IF NOT EXISTS page_hits (
  key TEXT PRIMARY KEY,
  count INTEGER NOT NULL DEFAULT 0,
  updated_at INTEGER NOT NULL
);

INSERT OR IGNORE INTO page_hits (key, count, updated_at) VALUES ('human_views', 0, 0);
INSERT OR IGNORE INTO page_hits (key, count, updated_at) VALUES ('bot_or_probe_hits', 0, 0);
