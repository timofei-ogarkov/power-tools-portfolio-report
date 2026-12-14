import sys
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

import check  # noqa: E402
import layout as L  # noqa: E402


@pytest.fixture(scope="session")
def root() -> Path:
    return ROOT


@pytest.fixture(scope="session")
def workbook(root) -> Path:
    path = root / L.WORKBOOK
    if not path.exists():
        pytest.fail(f"{path.name} not found: run `python build_workbook.py --excel` first")
    return path


@pytest.fixture(scope="session")
def comparison(workbook, root):
    """check.py run once per session: (rows, excel values, pandas values)."""
    return check.run(workbook, root / "data")
