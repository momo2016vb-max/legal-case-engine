"""Deployment settings shared by the ASGI server and the management command."""
import os
from pathlib import Path

DATA = Path(os.environ.get("DATA_DIR", "data")).resolve()
database_url = os.environ.get("DATABASE_URL", f"sqlite:///{DATA}/legal.db")
if not database_url.startswith("sqlite:////"):
    raise RuntimeError("DATABASE_URL must point to an absolute SQLite file: sqlite:////path/to/legal.db")
database_name = database_url.removeprefix("sqlite:///")
if "?" in database_name or "#" in database_name or database_name.endswith("/"):
    raise RuntimeError("DATABASE_URL must name a SQLite file without a query or fragment")
DATABASE_PATH = Path(database_name).resolve()
SESSION_SECRET = os.environ.get("SESSION_SECRET", "")
if len(SESSION_SECRET.strip()) < 32:
    raise RuntimeError("Set SESSION_SECRET to a random secret of at least 32 characters")
secure = os.environ.get("HTTPS_ONLY", "1")
if secure not in {"0", "1"}:
    raise RuntimeError("HTTPS_ONLY must be 0 or 1")
HTTPS_ONLY = secure == "1"
DATA.mkdir(mode=0o700, parents=True, exist_ok=True)
DATABASE_PATH.parent.mkdir(mode=0o700, parents=True, exist_ok=True)
