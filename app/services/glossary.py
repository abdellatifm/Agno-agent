"""Fetch glossary terms from PostgreSQL.

Loads global terms (agent_id IS NULL) plus agent-specific terms.
The result is injected into the agent's system prompt so the model
can use precise company terminology.
"""
from __future__ import annotations
import asyncpg
import structlog

log = structlog.get_logger()


class GlossaryService:
    def __init__(self, pool: asyncpg.Pool) -> None:
        self._pool = pool

    async def get_glossary(self, agent_id: str) -> str:
        """Return a formatted glossary block, or empty string if none exist."""
        async with self._pool.acquire() as conn:
            rows = await conn.fetch(
                """
                SELECT term, definition
                FROM glossary
                WHERE agent_id IS NULL OR agent_id = $1
                ORDER BY term
                """,
                agent_id,
            )

        if not rows:
            return ""

        lines = ["## Glossary", ""]
        for row in rows:
            lines.append(f"- **{row['term']}**: {row['definition']}")

        log.debug("glossary_loaded", agent_id=agent_id, count=len(rows))
        return "\n".join(lines)
