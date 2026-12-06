from __future__ import annotations

import os
from sqlalchemy import create_engine
from sqlalchemy.orm import sessionmaker, DeclarativeBase

from app.core.config import get_settings

settings = get_settings()


def _get_engine():
    """Create engine based on DATABASE_URL (supports SQLite and PostgreSQL)."""
    url = settings.database_url
    if url.startswith("postgresql"):
        # PostgreSQL — no check_same_thread
        return create_engine(
            url,
            echo=False,
            pool_pre_ping=True,
            pool_size=5,
            max_overflow=10,
        )
    else:
        # SQLite fallback
        DB_PATH = str(settings.repository_root / "data" / "lute_starlink.db")
        return create_engine(
            f"sqlite:///{DB_PATH}",
            echo=False,
            connect_args={"check_same_thread": False},
        )


engine = _get_engine()
SessionLocal = sessionmaker(autocommit=False, autoflush=False, bind=engine)


class Base(DeclarativeBase):
    pass


def get_db():
    db = SessionLocal()
    try:
        yield db
    finally:
        db.close()


def init_db():
    if not settings.database_url.startswith("postgresql"):
        import os as _os
        from sqlalchemy import text as _text

        _os.makedirs(str(settings.repository_root / "data"), exist_ok=True)
        with engine.connect() as conn:
            conn.execute(_text("PRAGMA journal_mode=WAL"))
            conn.execute(_text("PRAGMA foreign_keys=ON"))
    import app.models  # noqa: F401
    Base.metadata.create_all(bind=engine)
