CREATE TABLE IF NOT EXISTS bggpt_pending_actions (
  id TEXT PRIMARY KEY,
  user_id TEXT NOT NULL,
  conversation_id TEXT NOT NULL,
  tool_name TEXT NOT NULL,
  arguments_json TEXT NOT NULL,
  summary TEXT NOT NULL,
  status TEXT NOT NULL CHECK (
    status IN ('pending', 'processing', 'completed', 'rejected', 'failed', 'expired')
  ),
  created_at TEXT NOT NULL,
  expires_at TEXT NOT NULL,
  FOREIGN KEY (conversation_id)
    REFERENCES bggpt_conversations (id)
    ON DELETE CASCADE
);

CREATE INDEX IF NOT EXISTS idx_bggpt_pending_actions_user_status
  ON bggpt_pending_actions (user_id, status, expires_at);
