import pytest
from config import COOKIES


@pytest.fixture(scope="module")
def browser_context_args(browser_context_args):
    return {
        **browser_context_args,
        "storage_state": {
            "cookies": COOKIES,
            "origins": [],
        },
    }
