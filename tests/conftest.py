import os
import sys

import pytest

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if ROOT not in sys.path:
    sys.path.insert(0, ROOT)

SAMPLES = os.path.join(ROOT, "samples")


@pytest.fixture(scope="session")
def root_dir() -> str:
    return ROOT


@pytest.fixture(scope="session")
def samples_dir() -> str:
    return SAMPLES


@pytest.fixture(scope="session")
def sample_paths() -> list[str]:
    return [os.path.join(SAMPLES, n) for n in sorted(os.listdir(SAMPLES))]


@pytest.fixture(scope="session")
def valid_sample_paths() -> list[str]:
    out = []
    for n in sorted(os.listdir(SAMPLES)):
        if n == "sample_06_scanned.pdf":
            continue
        out.append(os.path.join(SAMPLES, n))
    return out
