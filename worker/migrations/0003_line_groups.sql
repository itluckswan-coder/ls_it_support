-- LINE groups the LINE OA's bot is in (owner, 22 Dec 2026): written by the LINE webhook (/api/line-webhook) when the bot
-- joins or hears from a group; ev = JSON list of the notifications that group gets (NULL = none, chosen by an admin)
CREATE TABLE IF NOT EXISTS line_groups (
  id      TEXT PRIMARY KEY,
  name    TEXT,
  seen    TEXT NOT NULL,
  left_at TEXT,
  ev      TEXT
);
