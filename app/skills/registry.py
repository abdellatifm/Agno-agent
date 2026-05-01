"""Skill registry — named groups of tool names.

A skill bundles related tools so an agent definition stays readable.
"""
from __future__ import annotations
from typing import Callable
from app.tools.registry import tool_registry


_SKILL_MAP: dict[str, list[str]] = {
    "web": ["web_search"],
    # Add more skill groups here, e.g.:
    # "data": ["sql_query", "csv_parser"],
    # "docs": ["document_search", "fetch_url"],
}


class SkillRegistry:
    def expand(self, skill_names: list[str]) -> list[str]:
        """Return the flat list of tool names for a list of skill names."""
        tool_names: list[str] = []
        for skill in skill_names:
            if skill not in _SKILL_MAP:
                raise KeyError(f"Unknown skill: '{skill}'. Available: {list(_SKILL_MAP)}")
            tool_names.extend(_SKILL_MAP[skill])
        return tool_names

    def resolve(self, skill_names: list[str]) -> list[Callable]:
        """Return callables for all tools in the given skills."""
        return tool_registry.resolve(self.expand(skill_names))


skill_registry = SkillRegistry()
