"""AgentRunner — orchestrates Agno agent execution for a single request.

Responsibilities:
- Resolve agent definition from registry
- Fetch and merge business rules + glossary into system prompt
- Merge default tools, skill tools, and request-level extra tools
- Pass session_id and user_id to Agno for memory partitioning
- Expose both a one-shot .run() and a streaming .stream() interface
"""
from __future__ import annotations

import asyncio
from typing import AsyncGenerator

import asyncpg
import structlog
from agno.agent import Agent
from agno.models.anthropic import Claude

from app.agents.registry import get_agent
from app.models.openai_compat import ChatMessage
from app.services.business_rules import BusinessRulesService
from app.services.glossary import GlossaryService
from app.skills.registry import skill_registry
from app.tools.registry import tool_registry

log = structlog.get_logger()


def _messages_to_prompt(messages: list[ChatMessage]) -> tuple[str, list[dict]]:
    """Split messages into (last_user_prompt, history).

    Returns the last user message as the prompt string, and the preceding
    messages as a list of dicts for Agno's message history.
    """
    if not messages:
        return "", []

    # Collect all messages in Agno format
    history = []
    last_user = ""
    for msg in messages:
        if msg.role == "user":
            last_user = msg.content or ""
            history.append({"role": "user", "content": msg.content or ""})
        elif msg.role == "assistant":
            history.append({"role": "assistant", "content": msg.content or ""})
        # system messages are handled via instructions, not history

    # Remove the last user message from history — it becomes the live prompt
    if history and history[-1]["role"] == "user":
        history = history[:-1]

    return last_user, history


class AgentRunner:
    def __init__(self, pool: asyncpg.Pool) -> None:
        self._pool = pool
        self._rules_svc = BusinessRulesService(pool)
        self._glossary_svc = GlossaryService(pool)

    async def _build_agent(
        self,
        agent_id: str,
        session_id: str,
        user_id: str,
        extra_tool_names: list[str],
    ) -> Agent:
        defn = get_agent(agent_id)

        # Assemble system prompt sections in parallel
        rules_text, glossary_text = await asyncio.gather(
            self._rules_svc.get_rules(agent_id),
            self._glossary_svc.get_glossary(agent_id),
        )

        instructions: list[str] = list(defn.base_instructions)
        if rules_text:
            instructions.append(rules_text)
        if glossary_text:
            instructions.append(glossary_text)

        # Resolve tools: defaults + skills + request-level extras
        default_tools = tool_registry.resolve(defn.default_tool_names)
        skill_tools = skill_registry.resolve(defn.skill_names)
        extra_tools = tool_registry.resolve(extra_tool_names)

        # Deduplicate while preserving order (extras override defaults by name)
        seen: set[str] = set()
        merged_tools: list = []
        for fn in [*extra_tools, *default_tools, *skill_tools]:
            if fn.__name__ not in seen:
                seen.add(fn.__name__)
                merged_tools.append(fn)

        return Agent(
            name=defn.name,
            agent_id=agent_id,
            model=Claude(id=defn.model_id),
            instructions=instructions,
            tools=merged_tools,
            session_id=session_id,
            user_id=user_id,
            markdown=False,
        )

    async def run(
        self,
        agent_id: str,
        messages: list[ChatMessage],
        session_id: str,
        user_id: str,
        extra_tool_names: list[str] | None = None,
    ):
        """Execute the agent and return a single RunResponse."""
        agent = await self._build_agent(
            agent_id, session_id, user_id, extra_tool_names or []
        )
        prompt, _history = _messages_to_prompt(messages)
        log.info("agent_run", agent_id=agent_id, session_id=session_id)
        return await agent.arun(prompt)

    async def stream(
        self,
        agent_id: str,
        messages: list[ChatMessage],
        session_id: str,
        user_id: str,
        extra_tool_names: list[str] | None = None,
    ) -> AsyncGenerator[str, None]:
        """Yield text chunks from the agent as they are produced."""
        agent = await self._build_agent(
            agent_id, session_id, user_id, extra_tool_names or []
        )
        prompt, _history = _messages_to_prompt(messages)
        log.info("agent_stream", agent_id=agent_id, session_id=session_id)

        async for chunk in await agent.arun(prompt, stream=True):
            if chunk.content:
                yield chunk.content
