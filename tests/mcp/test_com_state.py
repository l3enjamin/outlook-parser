"""Tests for COM state management.

This module verifies that COM is correctly initialized and uninitialized
per thread, ensuring thread-safety and resource management.
"""

import threading
from unittest.mock import patch

import pytest
import pythoncom

from mailtool.mcp import com_state
from mailtool.mcp.com_state import (
    _ComCleanup,
    ensure_com_initialized,
    is_com_initialized_for_thread,
)


@pytest.fixture(autouse=True)
def reset_thread_local():
    """Reset the thread-local storage before each test to ensure isolation."""
    # We need to clear the attributes from the actual _thread_local object
    # used by the module under test.
    if hasattr(com_state._thread_local, "com_initialized"):
        del com_state._thread_local.com_initialized
    if hasattr(com_state._thread_local, "_cleanup"):
        del com_state._thread_local._cleanup
    yield


def test_ensure_com_initialized_flow():
    """Verify CoInitialize is called and flags are set on first call."""
    with patch("pythoncom.CoInitialize") as mock_init:
        ensure_com_initialized()
        mock_init.assert_called_once()
        assert is_com_initialized_for_thread() is True
        assert hasattr(com_state._thread_local, "_cleanup")
        assert isinstance(com_state._thread_local._cleanup, _ComCleanup)


def test_idempotency():
    """Verify multiple calls on the same thread only initialize COM once."""
    with patch("pythoncom.CoInitialize") as mock_init:
        ensure_com_initialized()
        ensure_com_initialized()
        mock_init.assert_called_once()
        assert is_com_initialized_for_thread() is True


def test_thread_isolation():
    """Verify separate threads have independent COM initialization state."""
    # State for the background thread to report back
    thread_results = {"initialized": None, "call_count": 0, "initial_state": None}

    def thread_func():
        with patch("pythoncom.CoInitialize") as mock_init:
            # Should be False initially in a new thread
            thread_results["initial_state"] = is_com_initialized_for_thread()
            ensure_com_initialized()
            thread_results["initialized"] = is_com_initialized_for_thread()
            thread_results["call_count"] = mock_init.call_count

    # 1. Initialize COM in main thread
    with patch("pythoncom.CoInitialize"):
        ensure_com_initialized()
        assert is_com_initialized_for_thread() is True

    # 2. Run in another thread and check it's independent
    t = threading.Thread(target=thread_func)
    t.start()
    t.join()

    assert thread_results["initial_state"] is False
    assert thread_results["initialized"] is True
    assert thread_results["call_count"] == 1

    # 3. Verify main thread still reflects its own state
    assert is_com_initialized_for_thread() is True


def test_cleanup_sentinel():
    """Verify _ComCleanup calls CoUninitialize when deleted."""
    with patch("pythoncom.CoUninitialize") as mock_uninit:
        cleanup = _ComCleanup()
        # Explicitly call __del__ to ensure it's triggered for the test
        cleanup.__del__()
        mock_uninit.assert_called_once()


def test_cleanup_sentinel_error_handling():
    """Verify _ComCleanup catches and logs errors during CoUninitialize."""
    with patch("pythoncom.CoUninitialize", side_effect=Exception("COM Error")):
        with patch("mailtool.mcp.com_state.logger.warning") as mock_log:
            cleanup = _ComCleanup()
            cleanup.__del__()
            mock_log.assert_called_once()
            # The error message should be logged
            log_message = mock_log.call_args[0][0]
            assert "Error during COM cleanup" in log_message
            assert "COM Error" in log_message


def test_is_com_initialized_for_thread():
    """Verify is_com_initialized_for_thread correctly reports state."""
    # Initially False (due to reset_thread_local fixture)
    assert is_com_initialized_for_thread() is False

    with patch("pythoncom.CoInitialize"):
        ensure_com_initialized()
        assert is_com_initialized_for_thread() is True


def test_is_com_initialized_for_thread_with_args():
    """Verify is_com_initialized_for_thread accepts unused thread_id."""
    assert is_com_initialized_for_thread(thread_id=123) is False
