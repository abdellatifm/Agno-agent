from fastapi import APIRouter, Request

router = APIRouter(tags=["health"])


@router.get("/health")
async def health(request: Request) -> dict:
    pool = getattr(request.app.state, "db_pool", None)
    db_ok = pool is not None and not pool._closed
    return {"status": "ok", "db": "connected" if db_ok else "unavailable"}
