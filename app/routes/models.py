import time
from fastapi import APIRouter
from app.agents.registry import AGENT_REGISTRY
from app.models.openai_compat import ModelCard, ModelList

router = APIRouter(tags=["models"])


@router.get("/models", response_model=ModelList)
async def list_models() -> ModelList:
    cards = [
        ModelCard(id=agent_id, created=int(time.time()))
        for agent_id, defn in AGENT_REGISTRY.items()
        if defn.enabled
    ]
    return ModelList(data=cards)
