"""Conventions of the local PostgreSQL rehearsal stack (scripts/pg-ensayo, #1854).

The stack runs on a machine that also runs CI runners in Docker, so every resource it owns
carries the ``a2w-pgensayo-`` prefix, its data lives in a named volume, the port is bound to
the loopback only and no password is ever written into the repository.
"""

from pathlib import Path

import yaml

ROOT = Path(__file__).resolve().parents[1]
STACK = ROOT / "scripts" / "pg-ensayo"
COMPOSE = STACK / "compose.yml"
PREFIX = "a2w-pgensayo-"


def _compose() -> dict:
    return yaml.safe_load(COMPOSE.read_text(encoding="utf-8"))


def test_every_owned_resource_carries_the_prefix() -> None:
    compose = _compose()
    assert compose["name"] == "a2w-pgensayo"
    for name, service in compose["services"].items():
        assert service["container_name"].startswith(PREFIX), name
    for name, volume in compose["volumes"].items():
        assert volume["name"].startswith(PREFIX), name


def test_the_data_lives_in_a_named_volume() -> None:
    service = _compose()["services"]["postgres"]
    mounts = [m for m in service["volumes"] if m.endswith(":/var/lib/postgresql/data")]
    assert mounts == ["pgdata:/var/lib/postgresql/data"]


def test_postgres_listens_on_the_loopback_only() -> None:
    # WSL mirrored networking: Windows reaches the WSL host network, not docker-proxy ports.
    service = _compose()["services"]["postgres"]
    assert service["network_mode"] == "host"
    assert "ports" not in service
    assert "listen_addresses=127.0.0.1" in service["command"]


def test_no_password_is_written_in_the_repository() -> None:
    service = _compose()["services"]["postgres"]
    env = service.get("environment", {})
    assert "POSTGRES_PASSWORD" not in env
    assert env.get("POSTGRES_PASSWORD_FILE") == "/run/secrets/pgensayo_password"
    secret = _compose()["secrets"]["pgensayo_password"]
    assert set(secret) == {"environment"}


def test_the_rehearsal_data_is_not_protected() -> None:
    # Owner decision (2026-11-30): the data is rebuilt from the reference copy.
    labels = _compose()["services"]["postgres"].get("labels", {})
    assert "apap.protect" not in labels
    assert labels.get("a2w.owner") == "pgensayo"


def test_the_database_creates_the_case_insensitive_collation() -> None:
    init = (STACK / "init" / "01-ensayo.sql").read_text(encoding="utf-8")
    assert "CREATE COLLATION IF NOT EXISTS ci" in init
    assert "deterministic = false" in init


def test_the_helper_never_prints_the_password() -> None:
    script = (STACK / "ensayo.sh").read_text(encoding="utf-8")
    assert "set -euo pipefail" in script
    for line in script.splitlines():
        if "PGENSAYO_PASSWORD" in line and ("echo" in line or "printf" in line):
            # The only output that names the password goes into the secret file.
            assert line.rstrip().endswith('>"$SECRET_FILE"'), line
