#!/usr/bin/env python3
"""CLI runner for local agent testing.

Starts an interactive chat with any registered agent without running the HTTP server.

Usage:
    python runner.py                                     # defaults
    python runner.py --agent data-analyst --user alice
    python runner.py --agent general-assistant --message "What is our Q1 revenue?" --user bob
    python runner.py --agent general-assistant --tools web_search --session abc123
"""
import asyncio
import argparse
import sys
import uuid

from dotenv import load_dotenv

load_dotenv()

from app.database import get_pool, close_pool  # noqa: E402 — must load .env first
from app.services.runner import AgentRunner    # noqa: E402
from app.agents.registry import AGENT_REGISTRY  # noqa: E402
from app.models.openai_compat import ChatMessage  # noqa: E402


async def _single_shot(
    runner: AgentRunner,
    agent_id: str,
    message: str,
    session_id: str,
    user_id: str,
    tools: list[str],
) -> None:
    messages = [ChatMessage(role="user", content=message)]
    response = await runner.run(
        agent_id=agent_id,
        messages=messages,
        session_id=session_id,
        user_id=user_id,
        extra_tool_names=tools,
    )
    print(response.content)


async def _interactive(
    runner: AgentRunner,
    agent_id: str,
    session_id: str,
    user_id: str,
    tools: list[str],
) -> None:
    print(f"Agent  : {agent_id}")
    print(f"Session: {session_id}")
    print(f"User   : {user_id}")
    print("Type 'exit' or Ctrl-C to quit.\n")

    history: list[ChatMessage] = []
    while True:
        try:
            user_input = input("You: ").strip()
        except (EOFError, KeyboardInterrupt):
            print("\nBye.")
            break

        if user_input.lower() in ("exit", "quit", "q"):
            break
        if not user_input:
            continue

        history.append(ChatMessage(role="user", content=user_input))

        try:
            response = await runner.run(
                agent_id=agent_id,
                messages=history,
                session_id=session_id,
                user_id=user_id,
                extra_tool_names=tools,
            )
            reply = response.content or ""
            print(f"Agent: {reply}\n")
            history.append(ChatMessage(role="assistant", content=reply))
        except Exception as exc:
            print(f"[error] {exc}\n")


async def main() -> None:
    parser = argparse.ArgumentParser(description="Agno Agent CLI Runner")
    parser.add_argument(
        "--agent",
        default="general-assistant",
        choices=list(AGENT_REGISTRY.keys()),
        help="Agent ID to use",
    )
    parser.add_argument("--session", default=str(uuid.uuid4()), help="Session ID")
    parser.add_argument("--user", default="cli-user", help="User ID")
    parser.add_argument("--tools", nargs="*", default=[], help="Extra tool names to inject")
    parser.add_argument("--message", help="Single message (non-interactive mode)")
    parser.add_argument("--list-agents", action="store_true", help="List available agents and exit")
    args = parser.parse_args()

    if args.list_agents:
        for agent_id, defn in AGENT_REGISTRY.items():
            status = "enabled" if defn.enabled else "disabled"
            print(f"  {agent_id:<30} {defn.name} ({status})")
        return

    pool = await get_pool()
    runner = AgentRunner(pool=pool)

    try:
        if args.message:
            await _single_shot(runner, args.agent, args.message, args.session, args.user, args.tools)
        else:
            await _interactive(runner, args.agent, args.session, args.user, args.tools)
    finally:
        await close_pool()


if __name__ == "__main__":
    asyncio.run(main())
