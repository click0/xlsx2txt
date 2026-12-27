"""Settings of the fuzz tests.

``XLSX2TXT_FUZZ_EXAMPLES``: how many examples per test, drawn anew each time.
Without it a few fixed ones are tried, so that the usual test run is short and
gives the same result every time.

``XLSX2TXT_FUZZ_FAILURES``: a directory for the workbook of a failing example
(the smallest one Hypothesis finds, as it is written last).
"""

import os
import shutil
from contextlib import contextmanager
from pathlib import Path

import pytest

pytest.importorskip("hypothesis")
from hypothesis import HealthCheck, settings  # noqa: E402

THOROUGH = "XLSX2TXT_FUZZ_EXAMPLES" in os.environ
EXAMPLES = int(os.environ.get("XLSX2TXT_FUZZ_EXAMPLES") or 25)


def fuzz(times: float = 1) -> settings:
    """``times``: for a test whose examples are quicker, or worth more, than others'."""
    return settings(max_examples=max(1, int(EXAMPLES * times)), deadline=None, derandomize=not THOROUGH, print_blob=THOROUGH,
                    suppress_health_check=[HealthCheck.too_slow, HealthCheck.data_too_large,
                                           HealthCheck.function_scoped_fixture])


FUZZ = fuzz()


@contextmanager
def kept_when_failing(path, name: str):
    """Keep the workbook if the test fails with it."""
    try:
        yield
    except Exception:
        directory = os.environ.get("XLSX2TXT_FUZZ_FAILURES")
        if directory and Path(path).exists():
            Path(directory).mkdir(parents=True, exist_ok=True)
            shutil.copyfile(path, Path(directory) / f"{name}{Path(path).suffix}")
        raise
