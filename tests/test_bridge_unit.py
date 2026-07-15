"""
Unit tests for OutlookBridge helper methods.
"""
import pytest
from mailtool.bridge import OutlookBridge

class TestOutlookBridgeUnit:
    """Unit tests for OutlookBridge static methods and helpers"""

    def test_safe_get_attr(self):
        """Test _safe_get_attr handles normal access, missing attrs, and exceptions"""

        # 1. Normal attribute access
        class NormalObject:
            def __init__(self):
                self.value = "test_value"

        obj = NormalObject()
        assert OutlookBridge._safe_get_attr(obj, "value") == "test_value"
        assert OutlookBridge._safe_get_attr(obj, "missing", default="default") == "default"

        # 2. Attribute access raising Exception (simulating COM error)
        class ErrorObject:
            @property
            def error_attr(self):
                raise Exception("COM Error")

        error_obj = ErrorObject()
        assert OutlookBridge._safe_get_attr(error_obj, "error_attr", default="error_default") == "error_default"

        # 3. Attribute access raising specific COM error (if available)
        # Since we might be mocking win32com, let's just use a general Exception subclass
        # that mimics a COM error structure if needed, but Exception is broad enough.
        # The code catches Exception, so any exception works.

    def test_map_row_to_email_dict(self):
        """Test _map_row_to_email_dict parses various data types correctly"""
        from datetime import datetime
        bridge = OutlookBridge.__new__(OutlookBridge)

        # 1. Standard row
        dt = datetime(2023, 10, 27, 10, 0, 0)
        row = [
            "EntryID123",
            "Subject Test",
            "Sender Name",
            "sender@example.com",
            dt,
            True,
            False
        ]
        email = bridge._map_row_to_email_dict(row)
        assert email["entry_id"] == "EntryID123"
        assert email["subject"] == "Subject Test"
        assert email["sender_name"] == "Sender Name"
        assert email["sender"] == "sender@example.com"
        assert email["received_time"] == "2023-10-27 10:00:00"
        assert email["unread"] is True
        assert email["has_attachments"] is False

        # 2. Binary EntryID
        row[0] = b"\x01\x02\xAB"
        email = bridge._map_row_to_email_dict(row)
        assert email["entry_id"] == "0102AB"

        # 3. Missing data
        row = [None] * 7
        email = bridge._map_row_to_email_dict(row)
        assert email["entry_id"] == "None"
        assert email["subject"] == "(No Subject)"
        assert email["sender_name"] == ""
        assert email["received_time"] is None
        assert email["unread"] is False
        assert email["has_attachments"] is False
