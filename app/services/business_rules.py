"""Fetch agent-specific business rules from PostgreSQL.

Rules are formatted as a numbered list and appended to the agent's system prompt.
"""
from __future__ import annotations
import asyncpg
import structlog

log = structlog.get_logger()


class BusinessRulesService:
    def __init__(self, pool: asyncpg.Pool) -> None:
        self._pool = pool

    async def get_rules(self, agent_id: str) -> str:
        """Return a formatted block of rules for the given agent, or empty string."""
        async with self._pool.acquire() as conn:
            rows = await conn.fetch(
                """
                SELECT rule_key, rule_value
                FROM business_rules
                WHERE agent_id = $1 AND enabled = TRUE
                ORDER BY id
                """,
                agent_id,
            )

        if not rows:
            return ""

        lines = ["## Business Rules", ""]
        for i, row in enumerate(rows, 1):
            lines.append(f"{i}. **{row['rule_key']}**: {row['rule_value']}")

        log.debug("business_rules_loaded", agent_id=agent_id, count=len(rows))
        return "\n".join(lines)
