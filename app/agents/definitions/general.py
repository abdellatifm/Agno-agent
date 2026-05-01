from app.agents.registry import AgentDefinition

GENERAL_ASSISTANT = AgentDefinition(
    agent_id="general-assistant",
    name="General Assistant",
    description="Versatile enterprise assistant for day-to-day questions and tasks.",
    model_id="claude-sonnet-4-6",
    base_instructions=[
        "You are a helpful enterprise assistant.",
        "Always be concise, professional, and accurate.",
        "When referencing company-specific terminology use the glossary definitions provided.",
        "Apply all business rules strictly before answering.",
        "If you are unsure, say so — do not fabricate facts.",
    ],
    default_tool_names=["web_search"],
    skill_names=["web"],
)
