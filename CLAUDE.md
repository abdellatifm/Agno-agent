# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## Project Overview

FastAPI backend that exposes an **OpenAI-compatible API** (`/v1/chat/completions`, `/v1/models`) backed by multiple [Agno](https://github.com/agno-agi/agno) agents. Business rules and glossary terms are loaded from PostgreSQL at runtime and injected into each agent's system prompt. A `runner.py` CLI provides interactive local testing without starting the HTTP server.

## Commands

```bash
# Install dependencies
pip install -r requirements.txt

# Run the API server
uvicorn app.main:app --reload --port 8000

# Interactive CLI runner (local testing without HTTP)
python runner.py --agent general-assistant --user dev-user
python runner.py --agent general-assistant --message "Hello" --user dev-user  # single-shot

# Apply DB schema
psql $DATABASE_URL -f migrations/001_init.sql

# Lint / format
ruff check .
ruff format .

# Type-check
mypy app/
```

## Architecture

### OpenAI → Agno mapping

The `model` field in every `/v1/chat/completions` request is treated as an **agent ID** (e.g. `"model": "general-assistant"`). The `AgentRunner` in `app/services/runner.py` resolves that ID from the agent registry, assembles the runtime configuration, and delegates execution to Agno.

```
POST /v1/chat/completions
  └─ routes/chat.py
       └─ AgentRunner.run() / .stream()          ← app/services/runner.py
            ├─ AgentRegistry.get(agent_id)        ← app/agents/registry.py
            ├─ BusinessRulesService.get_rules()   ← app/services/business_rules.py
            ├─ GlossaryService.get_glossary()     ← app/services/glossary.py
            ├─ ToolRegistry.resolve(names)        ← app/tools/registry.py
            └─ agno.Agent(...).arun(messages)
```

### Agent definitions (`app/agents/definitions/`)

Each file exports an `AgentDefinition` dataclass with:
- `agent_id` – used as the OpenAI `model` name
- `name`, `description`
- `model_id` – Anthropic / OpenAI model string
- `base_instructions` – static system prompt lines
- `default_tool_names` – tool names pulled from `ToolRegistry` at runtime
- `skill_names` – skill groups to attach

Agent definitions are registered in `app/agents/registry.py` (`AGENT_REGISTRY` dict).

### Runtime system-prompt assembly

`AgentRunner` builds the final instructions list in this order:
1. `AgentDefinition.base_instructions`
2. Business rules fetched from `business_rules` table for this `agent_id`
3. Glossary terms fetched from `glossary` table (agent-specific + global)

### Session and user injection

`session_id` and `user_id` are read from HTTP headers (`X-Session-ID`, `X-User-ID`) or auto-generated. Both are passed directly to `agno.Agent(session_id=..., user_id=...)` for Agno memory partitioning.

### Tool system (`app/tools/`)

- `ToolRegistry` (`registry.py`) – global dict of `name → callable`. Tools register themselves via `@tool_registry.register("name")`.
- `DynamicToolFactory` (`dynamic.py`) – converts OpenAI-format tool definitions (passed in the request `tools` field) into Agno-compatible callables backed by registered implementations.
- `extra_tool_names` accepted by `AgentRunner.run()` / `.stream()` to inject additional tools beyond the agent defaults.

### Skills (`app/skills/`)

A skill is a named group of tool names (e.g. `"web"` → `["web_search", "fetch_url"]`). `SkillRegistry` expands skill names to tool callables before building the agent.

### Database (`app/database.py`)

Uses `asyncpg` connection pool. `get_pool()` returns the singleton pool; `close_pool()` tears it down on shutdown. The pool is stored in `app.state.db_pool` and passed to services via dependency injection.

### Middleware

| Module | Purpose |
|--------|---------|
| `app/middleware/auth.py` | API-key validation via `Authorization: Bearer <key>` header; keys configured in `API_KEYS` env var (comma-separated) |
| `app/middleware/logging.py` | Structured JSON request/response logging via `structlog`; attaches `request_id`, `session_id`, `user_id` |

### Streaming

Streaming responses use `StreamingResponse` with `media_type="text/event-stream"`. Each chunk is formatted as an OpenAI-compatible SSE `chat.completion.chunk` object. The generator ends with `data: [DONE]\n\n`.

## Key Conventions

- **Agent ID = model name**: Never use actual LLM model names (like `claude-sonnet-4-6`) as the API `model` field externally. Always use the logical agent ID.
- **No direct DB queries in routes**: Routes call services; services own all DB access.
- **Tool names are strings**: The registry key is the authoritative name. Use the same string in `AgentDefinition.default_tool_names`, skill definitions, and client requests.
- **Business rules override base instructions**: Rules from DB are appended after base instructions, so DB-driven rules take precedence for the agent's reasoning.
- **`X-Session-ID` header is idempotent**: Pass the same session ID across turns to maintain Agno conversation memory.
- **`agno.Agent` is created per-request**: Do not cache Agent instances; they carry per-request context (session, user, assembled instructions).

## Environment Variables

```
DATABASE_URL=postgresql://user:password@localhost:5432/agno_db
ANTHROPIC_API_KEY=sk-ant-...
OPENAI_API_KEY=sk-...          # optional, for OpenAI-backed agents
API_KEYS=key1,key2             # comma-separated valid bearer tokens
DEFAULT_MODEL=claude-sonnet-4-6
LOG_LEVEL=INFO
```

## Database Schema (see `migrations/001_init.sql`)

| Table | Purpose |
|-------|---------|
| `agents` | Agent registry mirror (optional, for DB-managed agents) |
| `business_rules` | Per-agent runtime rules injected into system prompt |
| `glossary` | Terms/definitions — `agent_id NULL` means global |
