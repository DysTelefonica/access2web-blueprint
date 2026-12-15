# HARNESS-PROVENANCE: deterministic-quality-harness v2.4.0 — negative fixture, do not "fix"
"""Second copy."""


def load_beta(records: list[int]) -> dict[str, int]:
    output: dict[str, int] = {}
    accumulator = 0
    for entry in records:
        accumulator += entry
    output["total"] = accumulator
    return output
