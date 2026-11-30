"""Loader Access backend -> <app>_legacy (scripts/pg-ensayo/load_legacy.py, #1854, D92)."""

import datetime
import decimal
import importlib.util
import os
import subprocess
import sys
import uuid
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parents[1]
SCRIPT = ROOT / "scripts" / "pg-ensayo" / "load_legacy.py"


def _module(path: Path, name: str):
    spec = importlib.util.spec_from_file_location(name, path)
    module = importlib.util.module_from_spec(spec)
    sys.path.insert(0, str(path.parent))
    spec.loader.exec_module(module)
    return module


def _run(*args: str, env: dict | None = None) -> subprocess.CompletedProcess:
    command = [sys.executable, str(SCRIPT), *args]
    return subprocess.run(
        command,
        capture_output=True,
        encoding="utf-8",
        timeout=300,
        check=False,
        env=dict(os.environ) | (env or {}),
    )


@pytest.mark.parametrize(
    ("value", "access_type", "expected"),
    [
        (-1, 1, True),
        (True, 1, True),
        (0, 1, False),
        (None, 1, None),
        (datetime.datetime(2024, 2, 29, 13, 45, 10), 8, datetime.datetime(2024, 2, 29, 13, 45, 10)),
        (datetime.date(1999, 12, 31), 8, datetime.datetime(1999, 12, 31)),
        ("ñ" * 300, 12, "ñ" * 300),
        ("", 10, ""),
        (bytearray(b"\x00\x01"), 11, b"\x00\x01"),
        (
            "{0B1D4F0E-3C2A-4E5B-9C1D-2E3F4A5B6C7D}",
            15,
            uuid.UUID("0b1d4f0e-3c2a-4e5b-9c1d-2e3f4a5b6c7d"),
        ),
        (decimal.Decimal("12.5000"), 5, decimal.Decimal("12.5000")),
        (2147483647, 4, 2147483647),
    ],
)
def test_access_values_convert_to_the_target_type(value, access_type, expected) -> None:
    converted = _module(SCRIPT, "load_legacy").convert(value, access_type)
    assert converted == expected
    assert type(converted) is type(expected)


def test_unconvertible_value_raises_naming_the_value() -> None:
    with pytest.raises(ValueError, match="not-a-guid"):
        _module(SCRIPT, "load_legacy").convert("not-a-guid", 15)


def test_report_lists_every_table_with_totals_and_exit_0_when_counts_match() -> None:
    lines, code = _module(SCRIPT, "load_legacy").report([("TbA", 3, 3), ("TbB", 0, 0)])
    assert code == 0
    assert lines == [
        "TbA: access 3, pg 3",
        "TbB: access 0, pg 0",
        "total: 2 tables, access 3, pg 3",
    ]


def test_report_exits_1_and_names_each_mismatch() -> None:
    lines, code = _module(SCRIPT, "load_legacy").report([("TbA", 3, 2), ("TbB", 1, 1)])
    assert code == 1
    assert "mismatch: TbA: access 3 vs pg 2" in lines
    assert not any(line.startswith("mismatch: TbB") for line in lines)


def test_report_in_dry_run_shows_access_counts_only() -> None:
    lines, code = _module(SCRIPT, "load_legacy").report([("TbA", 5, None)])
    assert (lines, code) == (["TbA: access 5", "total: 1 tables, access 5"], 0)


def test_unc_source_is_refused_with_exit_2(tmp_path: Path) -> None:
    erd = str(tmp_path / "erd.json")
    result = _run(r"\\servidor\datos\X_Datos.accdb", "--erd", erd, "--backend", "X")
    assert result.returncode == 2
    assert "UNC" in result.stderr
    assert result.stdout == ""


def test_missing_source_or_dsn_variable_exits_2(tmp_path: Path) -> None:
    erd = str(tmp_path / "erd.json")
    missing = _run(str(tmp_path / "no.accdb"), "--erd", erd, "--backend", "X")
    assert missing.returncode == 2
    assert "no.accdb" in missing.stderr
    source = tmp_path / "X_Datos.accdb"
    source.write_bytes(b"")
    no_dsn = _run(str(source), "--erd", erd, "--backend", "X", "--dsn-env", "T4_NO_DSN")
    assert no_dsn.returncode == 2
    assert "T4_NO_DSN" in no_dsn.stderr
