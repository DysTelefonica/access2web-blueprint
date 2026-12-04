"""Final schema of the rehearsal mail queue (pg-ensayo/cola_final.py, #1972)."""

from pathlib import Path

import pytest

from tests.test_pg_ensayo_shims import PGENSAYO_ENV, ROOT, _dsn, _module, _run

SCRIPT = ROOT / "scripts" / "pg-ensayo" / "cola_final.py"
TABLE = "correos_legacy.tbcorreosenviados"


def _cola():
    return _module(SCRIPT, "cola_final")


# -- refusals ---------------------------------------------------------------------------------


@pytest.mark.parametrize("database", ["a2w_ensayo", "ensayo", "a2w_", "A2W_x", "a2w_x-y", "a2w_é"])
def test_a_database_other_than_an_application_one_is_refused(database, tmp_path: Path) -> None:
    result = _run(SCRIPT, database, "--carpeta", str(tmp_path), "--aplicar")
    assert result.returncode == 2
    assert result.stderr.startswith("error: refused:"), result.stderr
    assert result.stdout == ""


@pytest.mark.parametrize(
    "folder",
    [r"\\servidor\datos", r"C:\00repos\access2web-datos", r"c:/00repos/access2web-datos/x"],
)
def test_unc_and_reference_copy_folders_are_refused(folder: str) -> None:
    result = _run(SCRIPT, "a2w_x", "--carpeta", folder, "--aplicar")
    assert result.returncode == 2
    assert result.stderr.startswith("error: refused:"), result.stderr
    assert result.stdout == ""


def test_the_renumbering_keeps_the_first_row_and_numbers_the_rest_above_the_maximum() -> None:
    rows = [("a", 2), ("b", 2), ("c", 3), ("d", 3), ("e", 3)]
    plan = _cola().plan_renumber(rows, 7)
    assert plan == [("b", 2, 7), ("d", 3, 8), ("e", 3, 9)]
    assert _cola().plan_renumber(rows, 7) == plan
    assert _cola().plan_renumber([("a", 1)], 7) == []
    assert _cola().plan_renumber([], 7) == []


# -- real PostgreSQL --------------------------------------------------------------------------


@pytest.mark.integration
def test_apply_gives_a_throwaway_database_the_final_schema_and_is_idempotent(
    tmp_path: Path,
) -> None:
    psycopg = pytest.importorskip("psycopg")
    if not PGENSAYO_ENV.is_file():
        pytest.skip(".a2w/pgensayo.env is missing on this machine")
    database = "a2w_t_colafinal"
    try:
        server = psycopg.connect(_dsn(), autocommit=True, connect_timeout=5)
    except psycopg.OperationalError:
        pytest.skip("a2w-pgensayo-postgres is not reachable on 127.0.0.1:25432")
    app_dsn = _module(ROOT / "scripts" / "pg-ensayo" / "ensayo_app.py", "ensayo_app").dsn_for(
        _dsn(), database
    )
    server.execute(f'DROP DATABASE IF EXISTS "{database}" WITH (FORCE)')
    server.execute(f'CREATE DATABASE "{database}"')
    try:
        with psycopg.connect(app_dsn, autocommit=True) as pg:
            pg.execute("CREATE SCHEMA correos_legacy")
            pg.execute(
                f"CREATE TABLE {TABLE} (idcorreo integer, asunto text, fechagrabacion timestamp)"
            )
            rows = [
                (1, "a", 1),
                (2, "late", 9),
                (2, "early", 2),
                (3, "x", 5),
                (3, "y", 3),
                (3, "z", 4),
            ]
            for ident, subject, day in rows:
                pg.execute(
                    f"INSERT INTO {TABLE} VALUES (%s, %s, make_timestamp(2026, 1, %s, 0, 0, 0))",
                    (ident, subject, day),
                )
        env = {"PGENSAYO_DSN": _dsn()}
        args = [database, "--carpeta", str(tmp_path)]
        dry = _run(SCRIPT, *args, env=env)
        assert dry.returncode == 0, dry.stderr
        assert "duplicate idcorreo groups: 2" in dry.stdout
        first = _run(SCRIPT, *args, "--aplicar", env=env)
        assert first.returncode == 0, first.stderr
        assert first.stdout.splitlines()[-1] == "ok"
        assert "renumbered: 2 -> 4" in first.stdout
        second = _run(SCRIPT, *args, "--aplicar", env=env)
        assert second.returncode == 0, second.stderr
        assert second.stdout.splitlines()[-1] == "already final"
        assert _dsn().split("password=")[1] not in first.stdout + first.stderr + second.stdout
        with psycopg.connect(app_dsn, autocommit=True) as pg:
            assert pg.execute(
                f"SELECT count(*), count(DISTINCT idcorreo) FROM {TABLE}"
            ).fetchone() == (6, 6)
            kept = pg.execute(f"SELECT idcorreo FROM {TABLE} WHERE asunto = 'early'").fetchone()
            assert kept == (2,)  # the older fechagrabacion keeps the number
            query = (
                "SELECT is_identity FROM information_schema.columns WHERE column_name = 'idcorreo'"
            )
            assert pg.execute(query).fetchone() == ("YES",)
            assert pg.execute(
                "SELECT count(*) FROM pg_index WHERE indrelid = %s::regclass AND indisprimary",
                (TABLE,),
            ).fetchone() == (1,)
            new = pg.execute(f"INSERT INTO {TABLE} (asunto) VALUES ('n') RETURNING idcorreo")
            assert new.fetchone() == (7,)
    finally:
        server.execute(f'DROP DATABASE IF EXISTS "{database}" WITH (FORCE)')
        server.close()
