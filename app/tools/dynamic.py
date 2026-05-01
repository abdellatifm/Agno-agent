"""Convert OpenAI-format tool definitions to Agno-compatible callables.

If the tool name matches a registered tool, the registered implementation is used.
Unknown tool names produce a stub that logs a warning when called.
"""
from __future__ import annotations
import structlog
from app.models.openai_compat import ToolDefinition
from app.tools.registry import tool_registry

log = structlog.get_logger()


def _make_stub(name: str, description: str):
    """Fallback callable for tools not found in the registry."""
    def stub(**kwargs):
        log.warning("unregistered_tool_called", tool=name, kwargs=kwargs)
        return f"[Tool '{name}' is not implemented on this server]"
    stub.__name__ = name
    stub.__doc__ = description
    return stub


def resolve_tool_definitions(tool_defs: list[ToolDefinition]) -> list:
    """Return a list of callables from a list of OpenAI ToolDefinitions."""
    callables = []
    for td in tool_defs:
        fn_name = td.function.name
        try:
            callables.append(tool_registry.get(fn_name))
        except KeyError:
            callables.append(_make_stub(fn_name, td.function.description))
    return callables
