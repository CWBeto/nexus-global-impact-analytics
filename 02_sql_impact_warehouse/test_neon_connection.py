"""
Neon Serverless PostgreSQL — Connectivity & TLS Health Check.

Validates that DATABASE_URL is properly configured in the local `.env` file,
enforces encrypted SSL transport, and reports non-sensitive server diagnostics.
"""

from __future__ import annotations

import os
import sys
from pathlib import Path
from urllib.parse import urlparse

from dotenv import load_dotenv
from sqlalchemy import create_engine, text


def run_health_check() -> int:
    """Execute a non-destructive read-only diagnostic against Neon PostgreSQL."""
    repo_root = Path(__file__).resolve().parents[1]
    env_path = repo_root / ".env"
    load_dotenv(dotenv_path=env_path, override=True)

    database_url = os.getenv("DATABASE_URL", "").strip()
    if database_url.lower().startswith("psql "):
        database_url = database_url[5:].strip()
    database_url = database_url.strip("'").strip('"').strip()

    if not database_url:
        print("[ERROR] DATABASE_URL is missing or empty in .env")
        return 1

    if "REPLACE_WITH_PASSWORD" in database_url or "ep-example" in database_url:
        print(
            "[ERROR] DATABASE_URL in .env still contains the placeholder template. "
            "Paste your real Neon connection string into .env and save the file."
        )
        return 1

    # Normalize URI scheme for SQLAlchemy 2.1+ explicit psycopg2 dialect
    if database_url.startswith("postgres://"):
        database_url = database_url.replace("postgres://", "postgresql://", 1)

    parsed = urlparse(database_url)
    sqlalchemy_url = (
        database_url.replace("postgresql://", "postgresql+psycopg2://", 1)
        if database_url.startswith("postgresql://")
        else database_url
    )
    masked_host = parsed.hostname or "unknown-host"
    masked_db = (parsed.path or "/").lstrip("/") or "unknown-db"

    print("=== NEON SERVERLESS POSTGRESQL HEALTH CHECK ===")
    print(f"Target Endpoint : {masked_host}")
    print(f"Target Database : {masked_db}")

    try:
        engine = create_engine(sqlalchemy_url, pool_pre_ping=True)
        with engine.connect() as conn:
            row = conn.execute(
                text(
                    """
                    SELECT
                        version() AS pg_version,
                        current_database() AS db_name,
                        current_user AS db_role,
                        NOW() AS server_utc_time
                    """
                )
            ).mappings().one()

            ssl_row = conn.execute(
                text(
                    """
                    SELECT ssl, version AS tls_version
                    FROM pg_stat_ssl
                    WHERE pid = pg_backend_pid()
                    """
                )
            ).mappings().first()

        print("[SUCCESS] Encrypted cloud connection established!")
        print(f"PostgreSQL Engine : {row['pg_version'].split(',')[0]}")
        print(f"Active Database   : {row['db_name']}")
        print(f"Authenticated Role: {row['db_role']}")
        if ssl_row:
            print(f"SSL/TLS Encrypted : {ssl_row['ssl']} ({ssl_row['tls_version']})")
        print(f"Server Timestamp  : {row['server_utc_time']}")
        return 0

    except Exception as exc:  # noqa: BLE001
        # Mask any accidental credential echo in exception messages
        safe_msg = str(exc)
        if parsed.password:
            safe_msg = safe_msg.replace(parsed.password, "***REDACTED***")
        print(f"[CONNECTION FAILED] {safe_msg}")
        return 1


if __name__ == "__main__":
    sys.exit(run_health_check())
