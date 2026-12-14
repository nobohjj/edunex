CREATE TABLE IF NOT EXISTS bggpt_conversations (
  id TEXT PRIMARY KEY,
  user_id TEXT NOT NULL,
  title TEXT NOT NULL,
  created_at TEXT NOT NULL,
  updated_at TEXT NOT NULL
);

CREATE INDEX IF NOT EXISTS idx_bggpt_conversations_user_updated
  ON bggpt_conversations (user_id, updated_at DESC);

CREATE TABLE IF NOT EXISTS bggpt_messages (
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  conversation_id TEXT NOT NULL,
  role TEXT NOT NULL CHECK (role IN ('user', 'assistant')),
  content TEXT NOT NULL,
  created_at TEXT NOT NULL,
  FOREIGN KEY (conversation_id)
    REFERENCES bggpt_conversations (id)
    ON DELETE CASCADE
);

CREATE INDEX IF NOT EXISTS idx_bggpt_messages_conversation_id
  ON bggpt_messages (conversation_id, id);
