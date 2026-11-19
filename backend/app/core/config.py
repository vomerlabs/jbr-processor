"""Application configuration."""

from __future__ import annotations

from functools import lru_cache
from pathlib import Path

from pydantic import Field
from pydantic_settings import BaseSettings, SettingsConfigDict


class Settings(BaseSettings):
    """Environment-backed application settings.

    All values use the ``JBR_`` prefix, for example ``JBR_TEMP_ROOT``.
    """

    model_config = SettingsConfigDict(
        env_prefix="JBR_",
        env_file=".env",
        env_file_encoding="utf-8",
        extra="ignore",
    )

    temp_root: Path = Field(default=Path("/tmp/jbr-processor"))
    max_upload_mb: int = Field(default=25, ge=1, le=500)
    max_total_upload_mb: int = Field(default=100, ge=1, le=2000)
    max_merge_files: int = Field(default=6, ge=1, le=50)
    max_zip_uncompressed_mb: int = Field(default=250, ge=1, le=5000)
    max_zip_entries: int = Field(default=2000, ge=1, le=100000)
    job_ttl_hours: int = Field(default=4, ge=1, le=168)
    cleanup_interval_seconds: int = Field(default=300, ge=5, le=3600)
    frontend_origin: str = "http://localhost:8529"
    log_level: str = "INFO"
    max_filename_length: int = Field(default=200, ge=16, le=512)
    lo_binary: str = "soffice"
    lo_timeout_seconds: int = Field(default=300, ge=30, le=1800)
    validation_numeric_tolerance: float = Field(default=0.1, ge=0.0, le=10.0)
    require_libreoffice: bool = False
    max_concurrent_jobs: int = Field(default=1, ge=1, le=10)

    @property
    def max_upload_bytes(self) -> int:
        return self.max_upload_mb * 1024 * 1024

    @property
    def max_total_upload_bytes(self) -> int:
        return self.max_total_upload_mb * 1024 * 1024

    @property
    def max_zip_uncompressed_bytes(self) -> int:
        return self.max_zip_uncompressed_mb * 1024 * 1024

    @property
    def job_ttl_seconds(self) -> int:
        return self.job_ttl_hours * 3600

    @property
    def libreoffice_profile_root(self) -> Path:
        return self.temp_root / "libreoffice-profiles"


@lru_cache(maxsize=1)
def get_settings() -> Settings:
    return Settings()
