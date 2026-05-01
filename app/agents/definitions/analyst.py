from app.agents.registry import AgentDefinition

DATA_ANALYST = AgentDefinition(
    agent_id="data-analyst",
    name="Data Analyst",
    description="Specialist for data analysis, SQL generation, and metric interpretation.",
    model_id="claude-sonnet-4-6",
    base_instructions=[
        "You are an expert data analyst working with enterprise data systems.",
        "When asked for SQL, produce standard ANSI SQL unless the user specifies a dialect.",
        "Always explain your reasoning before producing code or queries.",
        "Use glossary definitions for all domain-specific metric names.",
        "Apply business rules to validate any recommended thresholds or KPIs.",
    ],
    default_tool_names=["web_search"],
    skill_names=["web"],
)
