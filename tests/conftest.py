import sys
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

MODEL = ROOT / "Investment_Project_Model_audit_fixed.xlsx"


@pytest.fixture(scope="session")
def model_path():
    return MODEL


@pytest.fixture(scope="session")
def info(model_path):
    import levers
    return levers.discover(model_path)


@pytest.fixture(scope="session")
def by_label(info):
    return {lv["label"].strip(): lv for lv in info["levers"]}
