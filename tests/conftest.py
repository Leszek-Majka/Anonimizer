import os
import shutil
import sys
import tempfile
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parent.parent
TESTS = Path(__file__).resolve().parent
for path in (ROOT, TESTS):
    if str(path) not in sys.path:
        sys.path.insert(0, str(path))

# Słownik imion użytkownika w testach trafia do katalogu tymczasowego,
# nigdy do prawdziwego %APPDATA% użytkownika.
_USER_DIR = tempfile.mkdtemp(prefix="anonimizator_test_user_")
os.environ["ANONIMIZATOR_USER_DIR"] = _USER_DIR


@pytest.fixture(autouse=True)
def clean_user_dictionary():
    from name_forms import load_dictionary

    shutil.rmtree(_USER_DIR, ignore_errors=True)
    load_dictionary.cache_clear()
    yield
    shutil.rmtree(_USER_DIR, ignore_errors=True)
    load_dictionary.cache_clear()


def pytest_sessionfinish(session, exitstatus):
    shutil.rmtree(_USER_DIR, ignore_errors=True)
