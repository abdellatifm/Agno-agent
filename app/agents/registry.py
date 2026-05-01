"""Central registry of all agent definitions.

Add a new agent by importing its AgentDefinition and adding it to AGENT_REGISTRY.
"""
from dataclasses import dataclass, field


@dataclass
class AgentDefinition:
    agent_id: str
    name: str
    description: str
    model_id: str
    base_instructions: list[str]
    default_tool_names: list[str] = field(default_factory=list)
    skill_names: list[str] = field(default_factory=list)
    enabled: bool = True


# Populated by importing each definition module
from app.agents.definitions.general import GENERAL_ASSISTANT
from app.agents.definitions.analyst import DATA_ANALYST

AGENT_REGISTRY: dict[str, AgentDefinition] = {
    defn.agent_id: defn
    for defn in [GENERAL_ASSISTANT, DATA_ANALYST]
}


def get_agent(agent_id: str) -> AgentDefinition:
    defn = AGENT_REGISTRY.get(agent_id)
    if defn is None:
        raise KeyError(f"Unknown agent: '{agent_id}'. Available: {list(AGENT_REGISTRY)}")
    if not defn.enabled:
        raise ValueError(f"Agent '{agent_id}' is disabled.")
    return defn
