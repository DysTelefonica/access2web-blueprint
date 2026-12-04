"""Final schema of the rehearsal mail queue (pg-ensayo/cola_final.py, #1972)."""

from contextlib import contextmanager
from pathlib import Path

import pytest

from tests.test_pg_ensayo_shims import PGENSAYO_ENV, ROOT, _dsn, _module, _run

SCRIPT = ROOT / "scripts" / "pg-ensayo" / "cola_final.py"
TABLE = "correos_legacy.tbcorreosenviados"
DSN = "host=127.0.0.1 port=25432 dbname=a2w_ensayo user=a2w_ensayo password=hunter2"
ODBC = "ODBC;DRIVER={PostgreSQL Unicode(x64)};SERVER=127.0.0.1;DATABASE=a2w_x;PWD=hunter2;"


def _cola():
    return _module(SCRIPT, "cola_final")


class _Rows(list):
    def fetchone(self):
        return self[0] if self else None

    def fetchall(self):
        return list(self)


class _FakePg:
    """Answers each query by the first needle it contains; keeps every statement."""

    def __init__(self, **answers):
        self.answers = answers
        self.log = []

    def execute(self, sql, params=None):
        self.log.append(" ".join(sql.split()))
        for needle, rows in self.answers.items():
            if needle in sql:
                return _Rows(rows)
        return _Rows()

    @contextmanager
    def transaction(self):
        self.log.append("BEGIN")
        yield
        self.log.append("COMMIT")

    def __enter__(self):
        return self

    def __exit__(self, *exc):
        return False

    def writes(self):
        return [s for s in self.log if not s.startswith("SELECT")]


def _pg(identity="NO", pk=False, dups=(), maximum=6, sessions=(), exists=True):
    return _FakePg(
        to_regclass=[(exists,)],
        pg_stat_activity=list(sessions),
        **{
            "information_schema.columns": [
                ("idcorreo", identity, None),
                ("fechagrabacion", "NO", None),
            ],
            "indisprimary": [(pk,)],
            "count(DISTINCT": [(True,)],
            "GROUP BY idcorreo": list(dups),
            "coalesce(max(idcorreo)": [(maximum,)],
        },
    )


class _Link:
    def __init__(self, name, connect, source, updatable=False):
        self.Name, self.Connect, self.SourceTableName = name, connect, source
        self.Updatable, self.refreshed = updatable, 0

    def RefreshLink(self):  # noqa: N802 - DAO name
        self.refreshed += 1
        self.Updatable = True


class _Db:
    def __init__(self, links):
        self.TableDefs, self.closed = links, False

    def OpenRecordset(self, sql, kind=None, options=None):  # noqa: N802
        link = next(t for t in self.TableDefs if f"[{t.Name}]" in sql)
        return type("Rs", (), {"Updatable": link.Updatable, "Close": lambda self: None})()

    def Close(self):  # noqa: N802
        self.closed = True


class _Dao:
    def __init__(self, links):
        self.links, self.opened = links, []

    def OpenDatabase(self, path, *args):  # noqa: N802
        self.opened.append(path)
        return _Db(self.links)


def _env(monkeypatch):
    monkeypatch.setenv("PGENSAYO_DSN", DSN)
    monkeypatch.setenv("DYSFLOW_BACKEND_PASSWORD", "accdbpw")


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


def test_a_folder_with_an_open_backend_is_refused(tmp_path: Path) -> None:
    (tmp_path / "Correos_datos.laccdb").write_bytes(b"")
    result = _run(SCRIPT, "a2w_x", "--carpeta", str(tmp_path), "--aplicar")
    assert result.returncode == 2
    assert result.stderr.startswith("error: refused:"), result.stderr
    assert "Correos_datos.laccdb" in result.stderr


def test_a_database_without_the_queue_table_is_refused_and_untouched(
    monkeypatch, tmp_path: Path, capsys
) -> None:
    _env(monkeypatch)
    pg = _pg(exists=False)
    code = _cola().main(["a2w_x", "--carpeta", str(tmp_path), "--aplicar"], connect=lambda dsn: pg)
    assert code == 2
    assert capsys.readouterr().err.startswith(f"error: refused: {TABLE} does not exist")
    assert pg.writes() == []


def test_other_client_sessions_are_refused_and_nothing_changes(
    monkeypatch, tmp_path: Path, capsys
) -> None:
    _env(monkeypatch)
    pg = _pg(dups=[("(0,1)", 2), ("(0,2)", 2)], sessions=[(77, "access", "127.0.0.1")])
    code = _cola().main(["a2w_x", "--carpeta", str(tmp_path), "--aplicar"], connect=lambda dsn: pg)
    assert code == 2
    err = capsys.readouterr().err
    assert err.startswith("error: refused:")
    assert "pid 77 (access, 127.0.0.1)" in err
    assert pg.writes() == []


# -- pure functions ---------------------------------------------------------------------------


def test_the_renumbering_keeps_the_first_row_and_numbers_the_rest_above_the_maximum() -> None:
    rows = [("a", 2), ("b", 2), ("c", 3), ("d", 3), ("e", 3)]
    plan = _cola().plan_renumber(rows, 7)
    assert plan == [("b", 2, 7), ("d", 3, 8), ("e", 3, 9)]
    assert _cola().plan_renumber(rows, 7) == plan
    assert _cola().plan_renumber([("a", 1)], 7) == []
    assert _cola().plan_renumber([], 7) == []


def test_a_null_idcorreo_is_numbered_too() -> None:
    assert _cola().plan_renumber([("a", 5), ("b", None)], 6) == [("b", None, 6)]


@pytest.mark.parametrize(
    ("source", "matches"),
    [
        ("correos_legacy.tbcorreosenviados", True),
        ("Correos_Legacy.TbCorreosEnviados", True),
        ("correos_legacy.tbotra", False),
        ("otro_legacy.tbcorreosenviados", False),
        ("tbcorreosenviados", False),  # bare, and the Connect holds no search_path
    ],
)
def test_links_are_matched_by_their_qualified_source_name(source: str, matches: bool) -> None:
    links = [("TbCorreosEnviados", ODBC, source)]
    assert bool(_cola().matching_links(links)) is matches


def test_a_bare_source_name_resolves_through_the_search_path_and_local_links_never_match() -> None:
    path = ODBC + "A6={SET search_path TO correos_legacy};"
    links = [
        ("Bare", path, "tbcorreosenviados"),
        ("Local", "", "tbcorreosenviados"),
        ("Access", r"MS Access;DATABASE=C:\x\y.accdb", "tbcorreosenviados"),
    ]
    assert _cola().matching_links(links) == ["Bare"]


# -- dry run and apply with fakes -------------------------------------------------------------


def test_the_dry_run_prints_the_plan_and_writes_nothing(
    monkeypatch, tmp_path: Path, capsys
) -> None:
    _env(monkeypatch)
    (tmp_path / "Correos_datos.accdb").write_bytes(b"")
    link = _Link("TbCorreosEnviados", ODBC, TABLE)
    other = _Link("TbOtra", ODBC, "otra_legacy.tbotra")
    dao = _Dao([link, other])
    pg = _pg(dups=[("(0,1)", 2), ("(0,2)", 2), ("(0,3)", 3), ("(0,4)", 3)])
    code = _cola().main(
        ["a2w_x", "--carpeta", str(tmp_path)], connect=lambda dsn: pg, dao_factory=lambda: dao
    )
    out = capsys.readouterr()
    assert code == 0, out.err
    assert "duplicate idcorreo groups: 2" in out.out
    assert "renumber: 2 -> 7" in out.out and "renumber: 3 -> 8" in out.out
    assert "primary key: no" in out.out and "identity: no" in out.out
    assert "link: Correos_datos.accdb: TbCorreosEnviados" in out.out
    assert "TbOtra" not in out.out
    assert "hunter2" not in out.out + out.err
    assert pg.writes() == []
    assert link.refreshed == 0


def test_apply_runs_every_step_in_one_transaction_and_refreshes_the_links(
    monkeypatch, tmp_path: Path, capsys
) -> None:
    _env(monkeypatch)
    (tmp_path / "Correos_datos.accdb").write_bytes(b"")
    link = _Link("TbCorreosEnviados", ODBC, TABLE)
    dao = _Dao([link])
    pg = _pg(dups=[("(0,1)", 2), ("(0,2)", 2)], maximum=6)
    # After the changes the verification sees the final state.
    cola = _cola()
    original = cola.read_state
    calls = []

    def read_state(connection):
        calls.append(1)
        state = original(connection)
        return state | {"has_pk": True, "identity": True, "dups": []} if len(calls) > 1 else state

    monkeypatch.setattr(cola, "read_state", read_state)
    code = cola.main(
        ["a2w_x", "--carpeta", str(tmp_path), "--aplicar"],
        connect=lambda dsn: pg,
        dao_factory=lambda: dao,
    )
    out = capsys.readouterr()
    assert code == 0, out.err
    assert "renumbered: 2 -> 7" in out.out
    assert out.out.splitlines()[-1] == "ok"
    writes = pg.writes()
    assert writes[0] == "BEGIN" and writes[-1] == "COMMIT"
    joined = "\n".join(writes)
    assert "ADD PRIMARY KEY (idcorreo)" in joined
    assert "ADD GENERATED BY DEFAULT AS IDENTITY" in joined
    assert any("setval" in s for s in pg.log)
    assert link.refreshed == 1
    assert "hunter2" not in out.out + out.err


def test_a_final_table_with_updatable_links_changes_nothing(
    monkeypatch, tmp_path: Path, capsys
) -> None:
    _env(monkeypatch)
    (tmp_path / "Correos_datos.accdb").write_bytes(b"")
    link = _Link("TbCorreosEnviados", ODBC, TABLE, updatable=True)
    pg = _pg(identity="YES", pk=True)
    code = _cola().main(
        ["a2w_x", "--carpeta", str(tmp_path), "--aplicar"],
        connect=lambda dsn: pg,
        dao_factory=lambda: _Dao([link]),
    )
    out = capsys.readouterr()
    assert code == 0, out.err
    assert out.out.splitlines()[-1] == "already final"
    assert pg.writes() == []
    assert link.refreshed == 0


def test_a_link_that_stays_read_only_fails_the_verification(
    monkeypatch, tmp_path: Path, capsys
) -> None:
    _env(monkeypatch)
    (tmp_path / "Correos_datos.accdb").write_bytes(b"")
    link = _Link("TbCorreosEnviados", ODBC, TABLE)
    link.RefreshLink = lambda: None
    pg = _pg(identity="YES", pk=True)
    code = _cola().main(
        ["a2w_x", "--carpeta", str(tmp_path), "--aplicar"],
        connect=lambda dsn: pg,
        dao_factory=lambda: _Dao([link]),
    )
    assert code == 1
    assert (
        "problem: Correos_datos.accdb: TbCorreosEnviados is not updatable"
        in capsys.readouterr().err
    )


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
