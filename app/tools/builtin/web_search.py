"""Built-in web search tool.

Uses DuckDuckGo via httpx (no API key required).
Replace the implementation with your enterprise search provider as needed.
"""
import httpx
import structlog
from app.tools.registry import tool_registry

log = structlog.get_logger()

_DDG_URL = "https://api.duckduckgo.com/"


@tool_registry.register("web_search")
def web_search(query: str, max_results: int = 5) -> str:
    """Search the web for up-to-date information.

    Args:
        query: The search query.
        max_results: Maximum number of results to return.

    Returns:
        Newline-separated list of result titles and snippets.
    """
    try:
        response = httpx.get(
            _DDG_URL,
            params={"q": query, "format": "json", "no_html": "1", "skip_disambig": "1"},
            timeout=10,
        )
        response.raise_for_status()
        data = response.json()

        results = []
        for item in data.get("RelatedTopics", [])[:max_results]:
            text = item.get("Text", "")
            url = item.get("FirstURL", "")
            if text:
                results.append(f"- {text} ({url})")

        return "\n".join(results) if results else "No results found."
    except Exception as exc:
        log.warning("web_search_failed", query=query, error=str(exc))
        return f"Search failed: {exc}"
