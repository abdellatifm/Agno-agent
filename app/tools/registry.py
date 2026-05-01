"""Global tool registry.

Tools self-register via @tool_registry.register("name") when their module is imported.
The registry maps a stable tool name to a plain Python callable that Agno can use.
"""
from __future__ import annotations
from typing import Callable


class ToolRegistry:
    def __init__(self) -> None:
        self._tools: dict[str, Callable] = {}

    def register(self, name: str):
        """Decorator: @tool_registry.register("my_tool")"""
        def decorator(fn: Callable) -> Callable:
            self._tools[name] = fn
            return fn
        return decorator

    def get(self, name: str) -> Callable:
        if name not in self._tools:
            raise KeyError(f"Tool '{name}' not registered. Available: {list(self._tools)}")
        return self._tools[name]

    def resolve(self, names: list[str]) -> list[Callable]:
        return [self.get(n) for n in names]

    def all_names(self) -> list[str]:
        return list(self._tools.keys())


tool_registry = ToolRegistry()

# Eagerly import all builtin tools so they self-register
import app.tools.builtin.web_search  # noqa: E402, F401
