CREATE TABLE IF NOT EXISTS bggpt_agent_profiles (
  user_id TEXT PRIMARY KEY,
  role_description TEXT NOT NULL DEFAULT '',
  updated_at TEXT NOT NULL
);

CREATE TABLE IF NOT EXISTS bggpt_document_templates (
  id TEXT PRIMARY KEY,
  user_id TEXT NOT NULL,
  name TEXT NOT NULL CHECK (length(name) BETWEEN 1 AND 100),
  content TEXT NOT NULL CHECK (length(content) BETWEEN 1 AND 5000),
  created_at TEXT NOT NULL,
  updated_at TEXT NOT NULL
);

CREATE INDEX IF NOT EXISTS idx_bggpt_document_templates_user_created
  ON bggpt_document_templates (user_id, created_at DESC);
