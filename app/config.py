from functools import lru_cache
from pydantic_settings import BaseSettings, SettingsConfigDict


class Settings(BaseSettings):
    model_config = SettingsConfigDict(
        env_file=".env",
        env_file_encoding="utf-8",
        case_sensitive=False,
    )

    api_title: str = "Agno Agent API"
    api_version: str = "1.0.0"

    # Comma-separated bearer tokens accepted by the auth middleware
    api_keys: str = "changeme"

    database_url: str = "postgresql://user:password@localhost:5432/agno_db"
    db_pool_size: int = 10
    db_min_pool_size: int = 2

    anthropic_api_key: str = ""
    openai_api_key: str = ""
    default_model: str = "claude-sonnet-4-6"

    log_level: str = "INFO"

    @property
    def valid_api_keys(self) -> set[str]:
        return {k.strip() for k in self.api_keys.split(",") if k.strip()}


@lru_cache
def get_settings() -> Settings:
    return Settings()
