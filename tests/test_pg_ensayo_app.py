"""Rehearsal of one application in its own database (pg-ensayo/ensayo_app.py, #1854)."""

import secrets
import shlex
import shutil
from pathlib import Path

import pytest

from tests.test_pg_ensayo_shims import (
    ACCDB_PASSWORD,
    LONG_TABLE,
    PG_DRIVER,
    PGENSAYO_ENV,
    ROOT,
    _build_backends,
    _dsn,
    _module,
    _run,
)

SCRIPT = ROOT / "scripts" / "pg-ensayo" / "ensayo_app.py"
NEEDS = "falta en la carpeta: {} (lo necesitan: Prueba_Datos)"


def _app():
    return _module(SCRIPT, "ensayo_app")


def _plan(*rounds: str):
    """Fake make_shims.py plan: one stderr per round, the last one repeated."""
    calls = []

    def plan(folder: Path):
        calls.append(sorted(p.name for p in folder.iterdir()))
        return 1, "", rounds[min(len(calls), len(rounds)) - 1]

    return plan, calls


class _FakePg:
    def __init__(self, rows):
        self.rows = rows

    def execute(self, sql, params=None):
        return self.rows


@pytest.mark.parametrize(
    ("app", "base_datos", "expected"),
    [("NoConformidades", None, "a2w_noconformidades"), ("AGEDYS_ECO", None, "a2w_agedys_eco")]
    + [("HPS", "hps_t2", "hps_t2")],
)
def test_the_database_is_a2w_and_the_lowercase_application(app, base_datos, expected) -> None:
    assert _app().database_for(app, base_datos) == expected


@pytest.mark.parametrize(
    ("app", "base_datos"),
    [("Gestión", None), ("Expedientes-2", None), ("HPS", "Hps"), ("HPS", ""), ("HPS", "h" * 64)],
)
def test_a_database_outside_ascii_lowercase_digits_and_underscore_is_refused(
    app, base_datos
) -> None:
    module = _app()
    with pytest.raises(module.UsageError, match=r"\[a-z0-9_\]\{1,63\}"):
        module.database_for(app, base_datos)


def test_the_tools_get_the_dsn_with_only_the_database_changed() -> None:
    dsn = "host=127.0.0.1 port=25432 dbname=a2w_ensayo user=a2w_ensayo password='s3c r;t'"
    rewritten = _app().dsn_for(dsn, "a2w_hps")
    keys = dict(item.split("=", 1) for item in shlex.split(rewritten))
    assert keys == {
        "host": "127.0.0.1",
        "port": "25432",
        "dbname": "a2w_hps",
        "user": "a2w_ensayo",
        "password": "s3c r;t",
    }


def test_the_plan_step_gets_the_dsn_like_the_other_steps(monkeypatch, tmp_path: Path) -> None:
    # #1944: with the DSN read from pgensayo.env, PGENSAYO_DSN is not in the
    # environment, so make_shims.py's plan must receive it explicitly.
    module = _app()
    calls = []

    def fake_tool(script, *args, dsn=None):
        calls.append((script, args, dsn))
        return module.subprocess.CompletedProcess([script], 0, "out", "")

    monkeypatch.setattr(module, "tool", fake_tool)
    dsn = "host=127.0.0.1 port=25432 dbname=a2w_condor user=a2w_ensayo password=x"
    assert module.planner(dsn)(tmp_path) == (0, "out", "")
    assert calls == [("make_shims.py", (str(tmp_path),), dsn)]


@pytest.mark.parametrize(
    "base",
    [r"\\servidor\datos", r"C:\00repos\access2web-datos", r"c:/00repos/access2web-datos/sub"],
)
def test_unc_and_reference_copy_folders_are_refused_with_exit_2(base: str) -> None:
    result = _run(SCRIPT, "Prueba", "--backends", "Prueba_Datos", "--carpeta-base", base)
    assert result.returncode == 2
    assert result.stderr.startswith("error: refused:"), result.stderr
    assert result.stdout == ""


def test_an_existing_folder_is_refused_without_recargar(tmp_path: Path) -> None:
    (tmp_path / "Prueba-pg").mkdir()
    (tmp_path / "Prueba-pg" / "Prueba_Datos.accdb").write_bytes(b"shim")
    args = ["Prueba", "--backends", "Prueba_Datos", "--carpeta-base", str(tmp_path)]
    result = _run(SCRIPT, *args, "--referencia", str(tmp_path / "ref"))
    assert result.returncode == 2
    assert "use --recargar" in result.stderr
    assert (tmp_path / "Prueba-pg" / "Prueba_Datos.accdb").read_bytes() == b"shim"


def test_recargar_is_refused_while_a_backend_of_the_folder_is_open(tmp_path: Path) -> None:
    (tmp_path / "Prueba-pg").mkdir()
    (tmp_path / "Prueba-pg" / "Prueba_Datos.laccdb").write_bytes(b"")
    args = ["Prueba", "--backends", "Prueba_Datos", "--carpeta-base", str(tmp_path), "--recargar"]
    result = _run(SCRIPT, *args, "--referencia", str(tmp_path / "ref"))
    assert result.returncode == 2
    assert "Prueba_Datos.laccdb" in result.stderr


def test_recargar_is_refused_while_another_client_is_connected() -> None:
    app = _app()
    with pytest.raises(app.UsageError, match=r"pid 4242 \(MSACCESS, 127\.0\.0\.1\)"):
        app.refuse_shared_database(_FakePg([(4242, "MSACCESS", "127.0.0.1")]))
    app.refuse_shared_database(_FakePg([]))


def test_closure_copies_each_backend_the_plan_names_until_none_is_missing(tmp_path) -> None:
    reference, folder = tmp_path / "ref", tmp_path / "app"
    reference.mkdir()
    folder.mkdir()
    for name in ("Prueba_Datos", "Otra_Datos", "HPST"):
        (reference / f"{name}.accdb").write_bytes(name.encode())
    shutil.copy2(reference / "Prueba_Datos.accdb", folder)
    plan, calls = _plan(NEEDS.format("OTRA_DATOS.accdb"), NEEDS.format("HPST.accdb"), "")
    _app().close_links(folder, reference, plan)
    assert calls[-1] == ["HPST.accdb", "Otra_Datos.accdb", "Prueba_Datos.accdb"]
    assert len(calls) == 3
    assert (folder / "Otra_Datos.accdb").read_bytes() == b"Otra_Datos"


def test_closure_fails_naming_what_the_reference_copy_lacks(tmp_path: Path) -> None:
    reference, folder = tmp_path / "ref", tmp_path / "app"
    reference.mkdir()
    folder.mkdir()
    plan, _ = _plan(NEEDS.format("AGEDYS_DATOS.accdb"))
    app = _app()
    with pytest.raises(app.UsageError, match="not in the reference copy .*: AGEDYS_DATOS.accdb"):
        app.close_links(folder, reference, plan)
    assert list(folder.iterdir()) == []


def test_closure_stops_after_its_rounds_when_the_plan_keeps_asking(tmp_path: Path) -> None:
    reference, folder = tmp_path / "ref", tmp_path / "app"
    reference.mkdir()
    folder.mkdir()
    (reference / "Otra_Datos.accdb").write_bytes(b"x")
    plan, calls = _plan(NEEDS.format("Otra_Datos.accdb"))
    app = _app()
    with pytest.raises(app.UsageError, match="not reached in 3 rounds: Otra_Datos.accdb"):
        app.close_links(folder, reference, plan, rounds=3)
    assert len(calls) == 3


def test_summary_lists_rows_verify_mismatches_and_read_only_tables() -> None:
    shims = (
        "== Prueba_Datos.accdb\nlink: TbPadre -> p_prueba_legacy.tbpadre\n"
        "link: TbLibre -> p_prueba_legacy.tblibre [solo lectura por ODBC]\n"
        "verify: Prueba_Datos: TbPadre: shim 3, pg 3\n"
    )
    steps = [
        ("load Prueba_Datos", 0, "TbPadre: access 3, pg 3\ntotal: 1 tables, access 3, pg 3\n", ""),
        (
            "load Otra_Datos",
            1,
            "total: 1 tables, access 2, pg 1\n",
            "mismatch: TbOtra: access 2 vs pg 1\n",
        ),
        ("make_shims --apply", 0, shims, ""),
    ]
    lines, problems = _app().summarize(steps, ("s3cr3t",))
    assert lines == [
        "rows: Prueba_Datos: total: 1 tables, access 3, pg 3",
        "rows: Otra_Datos: total: 1 tables, access 2, pg 1",
        "verify: Prueba_Datos: TbPadre: shim 3, pg 3",
        "solo lectura: Prueba_Datos: TbLibre",
    ]
    assert problems == [
        "failed: load Otra_Datos: exit 1",
        "load Otra_Datos: mismatch: TbOtra: access 2 vs pg 1",
    ]


def test_summary_reports_a_password_in_any_output_without_printing_it() -> None:
    steps = [("make_shims --apply", 0, "PWD=s3cr3t;", ""), ("load X", 0, "", "pw hunter2")]
    lines, problems = _app().summarize(steps, ("hunter2", "s3cr3t", ""))
    assert problems == [
        "secret: make_shims --apply: the output holds a password",
        "secret: load X: the output holds a password",
    ]
    assert not any(s in line for line in lines + problems for s in ("hunter2", "s3cr3t"))


@pytest.fixture
def reference_copy(tmp_path: Path):
    """A fake reference copy: Prueba_Datos links TbOtra of Otra_Datos; erd.json per backend.

    The rehearsal creates the throwaway database t6_<hex>; teardown drops only it.
    """
    client = pytest.importorskip("win32com.client")
    pyodbc = pytest.importorskip("pyodbc")
    psycopg = pytest.importorskip("psycopg")
    if PG_DRIVER not in pyodbc.drivers() or not PGENSAYO_ENV.is_file():
        pytest.skip("psqlODBC x64 or .a2w/pgensayo.env is missing on this machine")
    try:
        dao = client.Dispatch("DAO.DBEngine.120")
    except Exception as error:  # noqa: BLE001 - any COM failure means ACE DAO is unusable here
        pytest.skip(f"ACE DAO is not available: {error}")
    try:
        pg = psycopg.connect(_dsn(), autocommit=True, connect_timeout=5)
    except psycopg.OperationalError:
        pytest.skip("a2w-pgensayo-postgres is not reachable on 127.0.0.1:25432")
    reference, erd_dir = tmp_path / "ref", tmp_path / "erd"
    reference.mkdir()
    database = f"t6_{secrets.token_hex(4)}"
    try:
        _build_backends(reference, dao)
        for erd in reference.glob("*.erd.json"):
            (erd_dir / erd.name.split(".")[0]).mkdir(parents=True)
            erd.rename(erd_dir / erd.name.split(".")[0] / "erd.json")
        yield dao, pg, reference, erd_dir, database
    finally:
        pg.execute(f'DROP DATABASE IF EXISTS "{database}" WITH (FORCE)')
        pg.close()


@pytest.mark.integration
def test_an_application_rehearsal_closes_its_links_and_shims_reach_its_own_database(
    reference_copy, tmp_path: Path
) -> None:
    dao, pg, reference, erd_dir, database = reference_copy
    env = {"PGENSAYO_DSN": _dsn(), "DYSFLOW_BACKEND_PASSWORD": ACCDB_PASSWORD}
    args = ["Prueba", "--backends", "Prueba_Datos", "--base-datos", database]
    args += ["--referencia", str(reference), "--erd-dir", str(erd_dir)]
    args += ["--carpeta-base", str(tmp_path / "datos")]
    query = "SELECT count(*) FROM pg_database WHERE datname = %s"
    assert pg.execute(query, (database,)).fetchone() == (0,)
    result = _run(SCRIPT, *args, env=env)
    assert result.returncode == 0, result.stderr
    assert pg.execute(query, (database,)).fetchone() == (1,)
    folder = tmp_path / "datos" / "Prueba-pg"
    assert sorted(p.name for p in folder.iterdir()) == ["Otra_Datos.accdb", "Prueba_Datos.accdb"]
    for line in (
        "rows: Prueba_Datos: total: 5 tables, access 308, pg 308",
        "rows: Otra_Datos: total: 1 tables, access 2, pg 2",
        "verify: Prueba_Datos: TbOtraVinculada: shim 2, pg 2",
        "solo lectura: Prueba_Datos: TbLibre",
    ):
        assert line in result.stdout.splitlines()
    output = result.stdout + result.stderr
    assert ACCDB_PASSWORD not in output
    assert _dsn().split("password=")[1] not in output
    again = _run(SCRIPT, *args, env=env)
    assert again.returncode == 2
    assert "use --recargar" in again.stderr
    # The fixture's own session is in a2w_ensayo: only sessions in this database block a reload.
    reloaded = _run(SCRIPT, *args, "--recargar", env=env)
    assert reloaded.returncode == 0, reloaded.stderr
    psycopg = pytest.importorskip("psycopg")
    dsn = _app().dsn_for(_dsn(), database)
    with psycopg.connect(dsn, autocommit=True, application_name="t6_holder") as holder:
        pid = holder.info.backend_pid
        refused = _run(SCRIPT, *args, "--recargar", env=env)
    assert refused.returncode == 2
    assert f"pid {pid} (t6_holder, 127.0.0.1)" in refused.stderr
    # Last: ACE keeps its ODBC connection open, which would block a later --recargar.
    db = dao.OpenDatabase(str(folder / "Prueba_Datos.accdb"), False, True, f";PWD={ACCDB_PASSWORD}")
    try:
        links = {t.Name: t.SourceTableName for t in db.TableDefs if not t.Name.startswith("MSys")}
        assert links["TbOtraVinculada"] == "otra_legacy.tbotra"
        assert links["TbPadre"] == "prueba_legacy.tbpadre"
        # Booleans only: a failing assert must not print the Connect, which holds the password.
        connect = db.TableDefs(LONG_TABLE).Connect
        in_database = f"DATABASE={database};" in connect
        assert in_database
        # Unprefixed, prueba_legacy.<LONG_TABLE> fits in 64 characters: no search_path.
        has_path = "search_path" in connect
        assert not has_path
        for table, rows in (("TbPadre", 3), ("TbOtraVinculada", 2)):
            records = db.OpenRecordset(f"SELECT COUNT(*) FROM [{table}]", 4)
            assert records.Fields(0).Value == rows
            records.Close()
    finally:
        db.Close()


# --- #1942: the connection comes from pgensayo.env when PGENSAYO_DSN is unset -----------------

SECRET = "Zq9" + "secretoDePrueba42"


def _keys(dsn: str) -> dict:
    return dict(item.split("=", 1) for item in shlex.split(dsn))


def test_pgensayo_dsn_wins_over_the_password_file(tmp_path: Path) -> None:
    secret_file = tmp_path / "pgensayo.env"
    secret_file.write_text(f"PGENSAYO_PASSWORD={SECRET}\n", encoding="utf-8")
    env = {
        "PGENSAYO_DSN": "host=h port=1 dbname=d user=u password=s3cr3t-xyz",
        "PGENSAYO_SECRET_FILE": str(secret_file),
    }
    assert _app().resolve_dsn(env) == "host=h port=1 dbname=d user=u password=s3cr3t-xyz"


def test_without_pgensayo_dsn_the_connection_comes_from_the_password_file(
    tmp_path: Path,
) -> None:
    secret_file = tmp_path / "pgensayo.env"
    secret_file.write_text(f"# generated\nPGENSAYO_PASSWORD={SECRET}\n", encoding="utf-8")
    keys = _keys(_app().resolve_dsn({"PGENSAYO_SECRET_FILE": str(secret_file)}))
    assert keys == {
        "host": "127.0.0.1",
        "port": "25432",
        "dbname": "a2w_ensayo",
        "user": "a2w_ensayo",
        "password": SECRET,
    }


def test_the_port_of_the_password_file_replaces_the_default(tmp_path: Path) -> None:
    secret_file = tmp_path / "pgensayo.env"
    secret_file.write_text(f"PGENSAYO_PASSWORD={SECRET}\nPGENSAYO_PORT=25999\n", encoding="utf-8")
    assert _keys(_app().resolve_dsn({"PGENSAYO_SECRET_FILE": str(secret_file)}))["port"] == "25999"


def test_the_default_password_file_is_in_the_user_profile(tmp_path: Path) -> None:
    (tmp_path / ".a2w").mkdir()
    (tmp_path / ".a2w" / "pgensayo.env").write_text(
        f"PGENSAYO_PASSWORD={SECRET}\n", encoding="utf-8"
    )
    assert _keys(_app().resolve_dsn({"USERPROFILE": str(tmp_path)}))["password"] == SECRET


def test_without_dsn_or_password_file_the_error_names_both_and_no_secret(
    tmp_path: Path,
) -> None:
    missing = tmp_path / "no-existe.env"
    app = _app()
    with pytest.raises(app.UsageError) as error:
        app.resolve_dsn({"PGENSAYO_SECRET_FILE": str(missing)})
    assert "PGENSAYO_DSN" in str(error.value)
    assert str(missing) in str(error.value)


def test_a_password_file_without_the_password_key_is_refused_without_its_content(
    tmp_path: Path,
) -> None:
    secret_file = tmp_path / "pgensayo.env"
    secret_file.write_text(f"OTRA_CLAVE={SECRET}\n", encoding="utf-8")
    app = _app()
    with pytest.raises(app.UsageError) as error:
        app.resolve_dsn({"PGENSAYO_SECRET_FILE": str(secret_file)})
    assert "PGENSAYO_PASSWORD" in str(error.value)
    assert SECRET not in str(error.value)


def test_the_cli_without_any_connection_exits_2_without_printing_a_secret(
    tmp_path: Path,
) -> None:
    result = _run(
        SCRIPT,
        "Prueba",
        "--backends",
        "Prueba_Datos",
        "--carpeta-base",
        str(tmp_path),
        "--dry-run",
        env={
            "PGENSAYO_DSN": "",
            "PGENSAYO_SECRET_FILE": str(tmp_path / "no-existe.env"),
        },
    )
    assert result.returncode == 2
    assert "PGENSAYO_DSN" in result.stderr


H20_ERR = (
    "problem: the search_path needs 2 schemas (a, b), and psqlODBC finds a table-only link"
    " only in the first\n"
    "problem: table-only links (schema.table over 64 characters) come from: A (1), B (1);"
    " split one of them out\n"
    "problem: Prueba_Datos: TbX: a.tbx not in PostgreSQL\n"
)
DRY_ENV = "host=h dbname=a2w_ensayo user=u password=s3cr3t-xyz"


def _dry_run(monkeypatch, tmp_path: Path, stderr: str) -> int:
    module = _app()
    reference = tmp_path / "ref"
    reference.mkdir()
    (reference / "Prueba_Datos.accdb").write_bytes(b"x")
    monkeypatch.setenv("PGENSAYO_DSN", DRY_ENV)
    monkeypatch.setattr(
        module, "planner", lambda dsn, database=None: lambda folder: (1, "", stderr)
    )
    argv = ["Prueba", "--backends", "Prueba_Datos", "--referencia", str(reference)]
    return module.main([*argv, "--carpeta-base", str(tmp_path / "base"), "--dry-run"])


def test_closure_returns_the_last_plan_stderr(tmp_path: Path) -> None:
    plan, _ = _plan("problem: x")
    assert _app().close_links(tmp_path, tmp_path, plan) == "problem: x"


def test_the_plan_step_measures_the_connect_string_with_the_application_database(
    monkeypatch, tmp_path: Path
) -> None:
    module = _app()
    calls = []

    def fake_tool(script, *args, dsn=None):
        calls.append((script, args, dsn))
        return module.subprocess.CompletedProcess([script], 0, "", "")

    monkeypatch.setattr(module, "tool", fake_tool)
    module.planner("host=h dbname=a2w_ensayo", "a2w_app")(tmp_path)
    assert calls == [
        ("make_shims.py", (str(tmp_path), "--database", "a2w_app"), "host=h dbname=a2w_ensayo")
    ]


def test_the_dry_run_fails_on_the_h20_limit_and_prints_only_its_problems(
    monkeypatch, tmp_path: Path, capsys
) -> None:
    assert _dry_run(monkeypatch, tmp_path, H20_ERR) == 1
    captured = capsys.readouterr()
    assert captured.err.splitlines() == [
        *H20_ERR.splitlines()[:2],
        "Prueba: problems, database a2w_prueba",
    ]
    assert "plan:" not in captured.out


def test_the_dry_run_of_a_valid_folder_still_exits_0(monkeypatch, tmp_path: Path, capsys) -> None:
    not_found = "problem: Prueba_Datos: TbX: a.tbx not in PostgreSQL\n"
    assert _dry_run(monkeypatch, tmp_path, not_found) == 0
    assert "plan: Prueba_Datos -> a2w_prueba.prueba_legacy" in capsys.readouterr().out


# #1966: --solo-backends.
SOLO_OUT = "== Prueba_Datos.accdb\nsin convertir: Access: Prueba_Datos.TbX -> Otro_Datos.accdb\n"


def _fake_copy(ref, folder, names) -> None:
    for name in names:
        (folder / f"{name}.accdb").write_bytes(b"x")


def test_solo_backends_makes_the_plan_step_pass_convertir(monkeypatch, tmp_path: Path) -> None:
    module = _app()
    calls = []

    def fake_tool(script, *args, dsn=None):
        calls.append(args)
        return module.subprocess.CompletedProcess([script], 0, "", "")

    monkeypatch.setattr(module, "tool", fake_tool)
    module.planner("host=h", "a2w_app", ["Uno_Datos", "Dos_Datos.accdb"])(tmp_path)
    module.planner("host=h")(tmp_path)
    assert calls == [
        (str(tmp_path), "--database", "a2w_app", "--convertir", "Uno_Datos", "Dos_Datos"),
        (str(tmp_path),),
    ]


def _solo_dry_run(monkeypatch, tmp_path: Path, extra: list[str]) -> int:
    module = _app()
    reference = tmp_path / "ref"
    reference.mkdir()
    monkeypatch.setenv("PGENSAYO_DSN", DRY_ENV)
    monkeypatch.setattr(module, "copy_backends", _fake_copy)

    def fake_close(folder, reference, plan):
        (folder / "Otro_Datos.accdb").write_bytes(b"x")
        return plan(folder)[2]

    monkeypatch.setattr(module, "close_links", fake_close)
    monkeypatch.setattr(
        module,
        "planner",
        lambda dsn, database=None, convertir=None: lambda folder: (1, SOLO_OUT, "problem: x\n"),
    )
    argv = ["Prueba", "--backends", "Prueba_Datos", "--referencia", str(reference), *extra]
    return module.main([*argv, "--carpeta-base", str(tmp_path / "base"), "--dry-run"])


def test_the_solo_dry_run_plans_only_the_named_backends_and_lists_the_unconverted(
    monkeypatch, tmp_path: Path, capsys
) -> None:
    assert _solo_dry_run(monkeypatch, tmp_path, ["--solo-backends"]) == 0
    out = capsys.readouterr().out.splitlines()
    assert out[1:] == [
        "plan: Prueba_Datos -> a2w_prueba.prueba_legacy",
        "sin convertir: Access: Prueba_Datos.TbX -> Otro_Datos.accdb",
    ]


def test_the_dry_run_without_solo_backends_plans_every_backend_of_the_closure(
    monkeypatch, tmp_path: Path, capsys
) -> None:
    assert _solo_dry_run(monkeypatch, tmp_path, []) == 0
    out = capsys.readouterr().out
    assert "plan: Otro_Datos -> a2w_prueba.otro_legacy" in out
    assert "sin convertir" not in out


def test_the_rehearsal_with_solo_backends_limits_schemas_and_applies_convertir(
    monkeypatch, tmp_path: Path
) -> None:
    module = _app()
    calls = []

    def fake_tool(script, *args, dsn=None):
        calls.append((script, args))
        return module.subprocess.CompletedProcess([script], 0, "", "")

    def fake_close(folder, reference, plan):
        (folder / "Otro_Datos.accdb").write_bytes(b"x")
        return ""

    monkeypatch.setattr(module, "tool", fake_tool)
    monkeypatch.setattr(module, "close_links", fake_close)
    monkeypatch.setattr(module, "copy_backends", _fake_copy)
    erd = tmp_path / "erd"
    for stem in ("Prueba_Datos", "Otro_Datos"):
        (erd / stem).mkdir(parents=True)
        (erd / stem / "erd.json").write_text("{}", encoding="utf-8")
    args = module.argparse.Namespace(
        recargar=False,
        referencia=tmp_path,
        erd_dir=erd,
        solo_backends=True,
        backends=["Prueba_Datos"],
    )
    steps = module.rehearse(_FakePg([]), args, tmp_path / "f", "host=h", ["Prueba_Datos"], ())
    assert [name for name, *_ in steps] == [
        "erd_to_ddl Prueba_Datos",
        "load Prueba_Datos",
        "make_shims --apply",
    ]
    assert calls[-1][1][-3:] == ("--apply", "--convertir", "Prueba_Datos")


def test_summarize_prints_the_unconverted_links_and_does_not_count_them_as_problems() -> None:
    steps = [("make_shims --apply", 0, SOLO_OUT, "")]
    lines, problems = _app().summarize(steps, ())
    assert lines == ["sin convertir: Access: Prueba_Datos.TbX -> Otro_Datos.accdb"]
    assert problems == []
