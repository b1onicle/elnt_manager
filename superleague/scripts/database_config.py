"""PostgreSQL settings shared by ELNT Manager, import and export."""

import os
import sys
from pathlib import Path

from dotenv import dotenv_values


BASE = Path(sys.executable).parent if getattr(sys, "frozen", False) else Path(__file__).resolve().parents[1]


def settings():
    return {**dotenv_values(BASE / ".env", interpolate=False), **os.environ}


def database_config(env, *, migration=False):
    target = env.get("ELNT_DATABASE", "local")
    if target == "local" and not migration:
        return {
            "host": env.get("DB_HOST", "localhost"),
            "port": env.get("DB_PORT", "5432"),
            "dbname": env.get("DB_NAME", "postgres"),
            "user": env.get("DB_USER", "postgres"),
            "password": env.get("DB_PASSWORD"),
        }
    if target != "supabase":
        raise ValueError("Check ELNT_DATABASE in superleague/.env")
    role = "postgres" if migration else "elnt_manager"
    return {
        "host": env["SUPABASE_DB_HOST"],
        "port": env.get("SUPABASE_DB_PORT", "5432"),
        "dbname": "postgres",
        "user": f"{role}.{env['SUPABASE_PROJECT_REF']}",
        "password": env.get("SUPABASE_DB_PASSWORD" if migration else "ELNT_DB_PASSWORD"),
        "sslmode": "verify-full",
        "sslrootcert": str(BASE / "prod-ca-2021.crt"),
    }


DB_CONFIG = database_config(settings())
