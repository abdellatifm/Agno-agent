import json
import uuid
import time
import structlog
from fastapi import APIRouter, Request, Header, HTTPException
from fastapi.responses import StreamingResponse
from slowapi import Limiter
from slowapi.util import get_remote_address

from app.models.openai_compat import (
    ChatCompletionRequest,
    ChatCompletionResponse,
    ChatCompletionChunk,
    Choice,
    ChoiceMessage,
    DeltaMessage,
    StreamChoice,
    UsageInfo,
)
from app.services.runner import AgentRunner

log = structlog.get_logger()
router = APIRouter(tags=["chat"])
limiter = Limiter(key_func=get_remote_address)


def _extra_tool_names(request: ChatCompletionRequest) -> list[str]:
    """Extract tool names from OpenAI-format tools list."""
    if not request.tools:
        return []
    return [t.function.name for t in request.tools]


@router.post("/chat/completions")
@limiter.limit("60/minute")
async def chat_completions(
    request: Request,
    body: ChatCompletionRequest,
    x_session_id: str | None = Header(None, alias="X-Session-ID"),
    x_user_id: str | None = Header(None, alias="X-User-ID"),
):
    session_id = x_session_id or str(uuid.uuid4())
    user_id = x_user_id or body.user or "anonymous"
    agent_id = body.model
    extra_tools = _extra_tool_names(body)

    pool = request.app.state.db_pool
    runner = AgentRunner(pool=pool)

    log.info("chat_request", agent_id=agent_id, session_id=session_id, user_id=user_id, stream=body.stream)

    if body.stream:
        return StreamingResponse(
            _stream_generator(runner, agent_id, body, session_id, user_id, extra_tools),
            media_type="text/event-stream",
            headers={"Cache-Control": "no-cache", "X-Accel-Buffering": "no"},
        )

    response = await runner.run(
        agent_id=agent_id,
        messages=body.messages,
        session_id=session_id,
        user_id=user_id,
        extra_tool_names=extra_tools,
    )

    return ChatCompletionResponse(
        model=agent_id,
        choices=[Choice(message=ChoiceMessage(content=response.content or ""))],
        usage=UsageInfo(),
    )


async def _stream_generator(runner, agent_id, body, session_id, user_id, extra_tools):
    completion_id = f"chatcmpl-{uuid.uuid4().hex[:12]}"
    created = int(time.time())

    # Opening chunk — role announcement
    opening = ChatCompletionChunk(
        id=completion_id,
        created=created,
        model=agent_id,
        choices=[StreamChoice(delta=DeltaMessage(role="assistant"), finish_reason=None)],
    )
    yield f"data: {opening.model_dump_json()}\n\n"

    try:
        async for chunk_text in runner.stream(
            agent_id=agent_id,
            messages=body.messages,
            session_id=session_id,
            user_id=user_id,
            extra_tool_names=extra_tools,
        ):
            chunk = ChatCompletionChunk(
                id=completion_id,
                created=created,
                model=agent_id,
                choices=[StreamChoice(delta=DeltaMessage(content=chunk_text), finish_reason=None)],
            )
            yield f"data: {chunk.model_dump_json()}\n\n"
    except Exception as exc:
        log.error("stream_error", error=str(exc), agent_id=agent_id)

    # Closing chunk
    closing = ChatCompletionChunk(
        id=completion_id,
        created=created,
        model=agent_id,
        choices=[StreamChoice(delta=DeltaMessage(), finish_reason="stop")],
    )
    yield f"data: {closing.model_dump_json()}\n\n"
    yield "data: [DONE]\n\n"
