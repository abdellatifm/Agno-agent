-- Agno Agent API — initial schema

CREATE TABLE IF NOT EXISTS agents (
    id          VARCHAR(100) PRIMARY KEY,
    name        VARCHAR(255) NOT NULL,
    description TEXT,
    model_id    VARCHAR(100) NOT NULL DEFAULT 'claude-sonnet-4-6',
    enabled     BOOLEAN NOT NULL DEFAULT TRUE,
    created_at  TIMESTAMPTZ NOT NULL DEFAULT NOW()
);

CREATE TABLE IF NOT EXISTS business_rules (
    id        SERIAL PRIMARY KEY,
    agent_id  VARCHAR(100) NOT NULL REFERENCES agents(id) ON DELETE CASCADE,
    rule_key  VARCHAR(255) NOT NULL,
    rule_value TEXT NOT NULL,
    enabled   BOOLEAN NOT NULL DEFAULT TRUE,
    created_at TIMESTAMPTZ NOT NULL DEFAULT NOW()
);

CREATE INDEX IF NOT EXISTS idx_business_rules_agent_id ON business_rules(agent_id) WHERE enabled = TRUE;

CREATE TABLE IF NOT EXISTS glossary (
    id         SERIAL PRIMARY KEY,
    -- NULL agent_id means the term is global (shared across all agents)
    agent_id   VARCHAR(100) REFERENCES agents(id) ON DELETE CASCADE,
    term       VARCHAR(255) NOT NULL,
    definition TEXT NOT NULL,
    created_at TIMESTAMPTZ NOT NULL DEFAULT NOW(),
    UNIQUE (agent_id, term)
);

CREATE INDEX IF NOT EXISTS idx_glossary_agent_id ON glossary(agent_id);

-- ── Seed data ──────────────────────────────────────────────────────────────

INSERT INTO agents (id, name, description) VALUES
    ('general-assistant', 'General Assistant', 'Versatile enterprise assistant'),
    ('data-analyst',      'Data Analyst',      'Data analysis and SQL specialist')
ON CONFLICT (id) DO NOTHING;

-- Example business rule
INSERT INTO business_rules (agent_id, rule_key, rule_value) VALUES
    ('general-assistant', 'confidentiality', 'Never disclose internal salary bands or unreleased product roadmaps.'),
    ('data-analyst',      'data_access',     'Only reference data sources approved by the data governance team.')
ON CONFLICT DO NOTHING;

-- Example global glossary term
INSERT INTO glossary (agent_id, term, definition) VALUES
    (NULL, 'ARR',  'Annual Recurring Revenue — the annualised value of active subscriptions.'),
    (NULL, 'NPS',  'Net Promoter Score — a customer loyalty metric ranging from -100 to +100.'),
    ('data-analyst', 'Cohort', 'A group of users who share a common characteristic within a defined time period.')
ON CONFLICT DO NOTHING;
