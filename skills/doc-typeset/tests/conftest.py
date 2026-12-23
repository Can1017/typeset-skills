"""Use pytest temporary paths for the standalone Word test functions."""

import pytest


@pytest.fixture
def root(tmp_path):
    return tmp_path
