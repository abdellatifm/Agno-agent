"""ToolRouter — LLM-driven tool selection for Agno agents.

Workflow
--------
1. Mandatory tools (plain callables, Agno Function objects, or whole Toolkits)
   are always forwarded to the agent unchanged.

2. Optional toolkits are introspected: every function registered in
   ``toolkit.functions`` and ``toolkit.async_functions`` is surfaced as a
   candidate, with its name, description, and parameter names extracted.

3. The last user message and the assembled system prompt (agent instructions)
   are combined with the candidate list into a routing prompt.

4. ``_call_structured_output`` is invoked.  It is intentionally left as a
   ``NotImplementedError`` stub — replace it with your own API client that
   returns a ``SelectedTools`` instance.

5. The LLM-selected function names are resolved back to their ``Function``
   objects and merged with the mandatory tools.

Usage
-----
    router = MyToolRouter(          # subclass and override _call_structured_output
        mandatory_tools=[always_needed_fn, AnotherToolkit()],
        optional_toolkits=[BigToolkit(), AnotherBigToolkit()],
    )

    # In AgentRunner._build_agent, replace the static tool merge with:
    tools = await router.route(messages, system_prompt=assembled_instructions)
    agent = Agent(..., tools=tools)
"""
from __future__ import annotations

import json
from dataclasses import dataclass, field
from typing import Any

import structlog
from pydantic import BaseModel

log = structlog.get_logger()


# ── Data model for introspected function metadata ─────────────────────────────

@dataclass
class ToolCandidate:
    """A single function extracted from an optional Agno Toolkit."""
    name: str
    description: str
    param_names: list[str]          # positional/keyword param names only (no schema noise)
    toolkit_name: str
    function_obj: Any               # agno.tools.function.Function — passed directly to Agent


# ── Structured output schema (returned by the routing LLM call) ───────────────

class SelectedTools(BaseModel):
    selected_tool_names: list[str]
    reasoning: str                  # logged for observability, not shown to users


# ── Router ────────────────────────────────────────────────────────────────────

class ToolRouter:
    """
    Decides at runtime which optional toolkit functions to include in an agent call.

    Subclass and override ``_call_structured_output`` to wire in your LLM client.
    """

    _ROUTING_SYSTEM = (
        "You are a tool selection assistant. "
        "Given an agent's context and a user question, choose the minimum set "
        "of tools required to answer accurately and completely. "
        "Omit tools that are clearly irrelevant. "
        "Return the exact tool names as they appear in the provided list."
    )

    def __init__(
        self,
        mandatory_tools: list,
        optional_toolkits: list,
    ) -> None:
        """
        Parameters
        ----------
        mandatory_tools:
            Tools always injected into the agent.  Each item can be a plain
            Python callable, an ``agno.tools.function.Function`` instance, or
            an Agno ``Toolkit`` subclass.  These are forwarded unchanged.

        optional_toolkits:
            Agno ``Toolkit`` subclass instances whose individual functions are
            evaluated per-request and selectively included.
        """
        self._mandatory = list(mandatory_tools)
        self._optional_toolkits = list(optional_toolkits)

    # ── Toolkit introspection ─────────────────────────────────────────────────

    @staticmethod
    def _param_names_from_schema(parameters: dict | None) -> list[str]:
        """Extract parameter names from a JSON-schema ``parameters`` dict."""
        if not parameters:
            return []
        props = parameters.get("properties", {})
        return [k for k in props if k not in ("self",)]

    def _extract_candidates(self) -> list[ToolCandidate]:
        """
        Iterate every optional toolkit and surface each registered function as
        a ``ToolCandidate``.

        Agno ``Toolkit`` stores functions in ``toolkit.functions`` (a
        ``dict[str, Function]``).  Some toolkit subclasses also expose
        ``async_functions`` as a separate dict; both are checked.

        The two dicts may overlap — ``async_functions`` takes precedence so
        that async variants are preferred when both exist for the same name.
        """
        candidates: list[ToolCandidate] = []

        for toolkit in self._optional_toolkits:
            toolkit_name: str = getattr(toolkit, "name", type(toolkit).__name__)

            sync_fns: dict = getattr(toolkit, "functions", {}) or {}
            async_fns: dict = getattr(toolkit, "async_functions", {}) or {}

            # async_functions overrides sync when names collide
            merged: dict = {**sync_fns, **async_fns}

            if not merged:
                log.debug("tool_router_empty_toolkit", toolkit=toolkit_name)
                continue

            for fn_name, fn_obj in merged.items():
                # Prefer the Agno Function's description, fall back to __doc__
                raw_desc: str = (
                    getattr(fn_obj, "description", None)
                    or getattr(getattr(fn_obj, "entrypoint", None), "__doc__", None)
                    or getattr(getattr(fn_obj, "async_entrypoint", None), "__doc__", None)
                    or ""
                )
                description = raw_desc.strip().splitlines()[0] if raw_desc.strip() else ""

                parameters_schema: dict = getattr(fn_obj, "parameters", None) or {}
                param_names = ToolRouter._param_names_from_schema(parameters_schema)

                candidates.append(
                    ToolCandidate(
                        name=fn_name,
                        description=description,
                        param_names=param_names,
                        toolkit_name=toolkit_name,
                        function_obj=fn_obj,
                    )
                )

        return candidates

    # ── Context extraction ────────────────────────────────────────────────────

    @staticmethod
    def _last_user_message(messages: list) -> str:
        """
        Return the content of the most recent user message.

        Accepts both dict messages (``{"role": ..., "content": ...}``) and
        Pydantic ``ChatMessage`` instances (with ``.role`` / ``.content``).
        """
        for msg in reversed(messages):
            if isinstance(msg, dict):
                role, content = msg.get("role", ""), msg.get("content", "") or ""
            else:
                role, content = getattr(msg, "role", ""), getattr(msg, "content", "") or ""
            if role == "user":
                return content
        return ""

    # ── Prompt building ───────────────────────────────────────────────────────

    @staticmethod
    def _build_user_prompt(
        last_user_message: str,
        system_prompt: str,
        candidates: list[ToolCandidate],
    ) -> str:
        """
        Compose the routing prompt sent to the LLM.

        Includes:
        - The agent's assembled system prompt (business rules, glossary, base
          instructions) so the LLM understands the agent's role.
        - The user's last message.
        - A compact catalogue of candidate tools (name, toolkit, description,
          parameter names).
        """
        tool_lines: list[str] = []
        for c in candidates:
            params_str = f"  params: {', '.join(c.param_names)}" if c.param_names else ""
            desc_str = f" — {c.description}" if c.description else ""
            tool_lines.append(
                f"- {c.name} (toolkit: {c.toolkit_name}){desc_str}{params_str}"
            )

        sections: list[str] = []

        if system_prompt:
            sections.append(f"## Agent context\n{system_prompt}")

        sections.append(f"## User question\n{last_user_message}")

        sections.append("## Available tools\n" + "\n".join(tool_lines))

        sections.append(
            "## Task\n"
            "Return a JSON object with exactly two keys:\n"
            '  "selected_tool_names": list[str]  — tool names to activate\n'
            '  "reasoning": str                  — one-sentence justification\n'
            "\nOnly include tools from the list above. "
            "Return an empty list if no tool is needed."
        )

        return "\n\n".join(sections)

    # ── Structured output (REPLACE THIS METHOD) ───────────────────────────────

    async def _call_structured_output(
        self,
        system_prompt: str,
        user_prompt: str,
    ) -> SelectedTools:
        """
        Call your LLM with structured output and return a ``SelectedTools``.

        Replace this method in your subclass.  The implementation receives two
        plain strings and must return a ``SelectedTools(selected_tool_names=[...],
        reasoning="...")`` instance.

        Example skeleton::

            async def _call_structured_output(self, system_prompt, user_prompt):
                response = await your_client.chat(
                    model="...",
                    system=system_prompt,
                    messages=[{"role": "user", "content": user_prompt}],
                    response_format=SelectedTools,   # or parse manually
                )
                return SelectedTools.model_validate(response.parsed)
        """
        raise NotImplementedError(
            "Subclass ToolRouter and override _call_structured_output to wire "
            "in your LLM client.  It must return a SelectedTools instance."
        )

    # ── Resolution ────────────────────────────────────────────────────────────

    @staticmethod
    def _resolve(
        selected_names: set[str],
        candidates: list[ToolCandidate],
    ) -> list:
        """Map selected names back to their Function objects, preserving candidate order."""
        index: dict[str, ToolCandidate] = {c.name: c for c in candidates}
        resolved = []
        for name in selected_names:
            candidate = index.get(name)
            if candidate is None:
                log.warning("tool_router_unknown_name", name=name)
                continue
            resolved.append(candidate.function_obj)
        return resolved

    # ── Public API ────────────────────────────────────────────────────────────

    async def route(
        self,
        messages: list,
        system_prompt: str = "",
    ) -> list:
        """
        Return the final tool list for an agent call.

        Parameters
        ----------
        messages:
            Conversation history.  Each item is either a ``dict`` with
            ``role``/``content`` keys or a Pydantic ``ChatMessage`` instance.

        system_prompt:
            The assembled agent instructions (base instructions + business rules
            + glossary).  Giving the router this context produces better
            tool-selection decisions.

        Returns
        -------
        list
            ``mandatory_tools`` + LLM-selected ``Function`` objects from optional
            toolkits, deduplicated by function name (mandatory takes precedence).
        """
        # Fast path — nothing optional to evaluate
        if not self._optional_toolkits:
            return list(self._mandatory)

        candidates = self._extract_candidates()
        if not candidates:
            return list(self._mandatory)

        last_user = self._last_user_message(messages)

        # No user message yet — include everything so the agent is not blind
        if not last_user:
            log.debug("tool_router_no_user_message_fallback_all")
            return self._merge(self._mandatory, [c.function_obj for c in candidates])

        user_prompt = self._build_user_prompt(last_user, system_prompt, candidates)

        try:
            result = await self._call_structured_output(
                system_prompt=self._ROUTING_SYSTEM,
                user_prompt=user_prompt,
            )
            selected_names = set(result.selected_tool_names)
            log.info(
                "tool_router_decision",
                selected=sorted(selected_names),
                total_candidates=len(candidates),
                reasoning=result.reasoning,
            )
        except NotImplementedError:
            raise
        except Exception as exc:
            # Routing call failed — fall back to all candidates so the agent
            # is never left without tools it might need.
            log.warning("tool_router_fallback_all", error=str(exc))
            selected_names = {c.name for c in candidates}

        selected_fns = self._resolve(selected_names, candidates)
        return self._merge(self._mandatory, selected_fns)

    # ── Helpers ───────────────────────────────────────────────────────────────

    @staticmethod
    def _merge(mandatory: list, optional: list) -> list:
        """
        Concatenate mandatory + optional, deduplicated by function name.

        Mandatory entries always win when names collide.
        """
        seen: set[str] = set()
        merged: list = []
        for item in [*mandatory, *optional]:
            name = getattr(item, "name", None) or getattr(item, "__name__", repr(item))
            if name not in seen:
                seen.add(name)
                merged.append(item)
        return merged

    def describe_candidates(self) -> list[dict]:
        """
        Return serialisable metadata for every optional tool candidate.

        Useful for debugging routing decisions or building admin dashboards.
        """
        return [
            {
                "name": c.name,
                "toolkit": c.toolkit_name,
                "description": c.description,
                "param_names": c.param_names,
            }
            for c in self._extract_candidates()
        ]
