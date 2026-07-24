import threading
from unittest.mock import MagicMock, patch

import pytest

# Mock pythoncom before importing com_state if on non-Windows
# (conftest.py usually handles this, but let's be safe for unit testing)
import pythoncom
from mailtool.mcp.com_state import (
    _thread_local,
    ensure_com_initialized,
    is_com_initialized_for_thread,
    _ComCleanup,
)


@pytest.fixture(autouse=True)
def reset_thread_local():
    """Reset the thread-local COM state before each test."""
    if hasattr(_thread_local, "com_initialized"):
        del _thread_local.com_initialized
    if hasattr(_thread_local, "_cleanup"):
        del _thread_local._cleanup
    yield
    if hasattr(_thread_local, "com_initialized"):
        del _thread_local.com_initialized
    if hasattr(_thread_local, "_cleanup"):
        del _thread_local._cleanup


def test_ensure_com_initialized_calls_coinitialize():
    """Verify CoInitialize is called when ensure_com_initialized is invoked."""
    with patch("pythoncom.CoInitialize") as mock_init:
        ensure_com_initialized()
        mock_init.assert_called_once()
        assert is_com_initialized_for_thread() is True


def test_ensure_com_initialized_once_per_thread():
    """Verify CoInitialize is only called once in the same thread."""
    with patch("pythoncom.CoInitialize") as mock_init:
        ensure_com_initialized()
        ensure_com_initialized()
        mock_init.assert_called_once()
        assert is_com_initialized_for_thread() is True


def test_ensure_com_initialized_multiple_threads():
    """Verify CoInitialize is called once per thread."""
    with patch("pythoncom.CoInitialize") as mock_init:
        # First call in main thread
        ensure_com_initialized()
        assert mock_init.call_count == 1

        # Call in a second thread
        def thread_func():
            ensure_com_initialized()

        thread = threading.Thread(target=thread_func)
        thread.start()
        thread.join()

        # Should have been called twice total (once per thread)
        assert mock_init.call_count == 2


def test_is_com_initialized_for_thread():
    """Verify is_com_initialized_for_thread reports correct status."""
    assert is_com_initialized_for_thread() is False
    with patch("pythoncom.CoInitialize"):
        ensure_com_initialized()
        assert is_com_initialized_for_thread() is True


def test_com_cleanup_calls_couninitialize():
    """Verify _ComCleanup calls CoUninitialize on deletion."""
    with patch("pythoncom.CoUninitialize") as mock_uninit:
        cleanup = _ComCleanup()
        # Explicitly call __del__ or let it be garbage collected
        cleanup.__del__()
        mock_uninit.assert_called_once()


def test_com_cleanup_handles_exceptions():
    """Verify _ComCleanup handles exceptions during CoUninitialize."""
    with patch("pythoncom.CoUninitialize", side_effect=Exception("COM Error")):
        cleanup = _ComCleanup()
        # This should not raise an exception
        cleanup.__del__()
