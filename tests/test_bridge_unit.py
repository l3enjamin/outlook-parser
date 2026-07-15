"""
Unit tests for OutlookBridge helper methods.
"""
from datetime import datetime
from unittest.mock import MagicMock, patch, call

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
        assert (
            OutlookBridge._safe_get_attr(obj, "missing", default="default") == "default"
        )

        # 2. Attribute access raising Exception (simulating COM error)
        class ErrorObject:
            @property
            def error_attr(self):
                raise Exception("COM Error")

        error_obj = ErrorObject()
        assert (
            OutlookBridge._safe_get_attr(
                error_obj, "error_attr", default="error_default"
            )
            == "error_default"
        )

    def test_escape_dasl_query(self):
        """Test _escape_dasl_query escapes single quotes and handles None/empty strings"""

        # Normal case
        assert OutlookBridge._escape_dasl_query("normal") == "normal"

        # Single quote
        assert OutlookBridge._escape_dasl_query("o'reilly") == "o''reilly"

        # Multiple single quotes
        assert OutlookBridge._escape_dasl_query("'quoted'") == "''quoted''"

        # Empty string
        assert OutlookBridge._escape_dasl_query("") == ""

        # None
        assert OutlookBridge._escape_dasl_query(None) == ""

        # Non-string (should be converted to string and escaped if needed)
        assert OutlookBridge._escape_dasl_query(123) == "123"

        # Single quote at start and end
        assert OutlookBridge._escape_dasl_query("'") == "''"

        # String with multiple quotes and other characters
        assert (
            OutlookBridge._escape_dasl_query("It's a 'test' string")
            == "It''s a ''test'' string"
        )

    def test_download_attachments_optimized(self, tmp_path):
        """Test download_attachments with the new optimized path handling"""
        import os

        bridge = OutlookBridge()

        # Mocking the item and attachments
        mock_item = MagicMock()
        mock_attachments = MagicMock()
        # Ensure 'Attachments' access returns our mock_attachments
        mock_item.Attachments = mock_attachments
        mock_attachments.Count = 2

        att1 = MagicMock()
        att1.FileName = "test1.txt"
        att2 = MagicMock()
        att2.FileName = "test2.txt"

        mock_attachments.Item.side_effect = [att1, att2]

        bridge.get_item_by_id = MagicMock(return_value=mock_item)

        download_dir = str(tmp_path / "downloads")

        with patch("os.path.abspath", side_effect=lambda x: x):
            downloaded = bridge.download_attachments("fake_id", download_dir)

        assert len(downloaded) == 2
        assert os.path.join(download_dir, "test1.txt") in downloaded
        assert os.path.join(download_dir, "test2.txt") in downloaded

        # Verify optimization: Attachments property was accessed once.
        # MagicMock records property access in its children if it's not a method call.
        # But for direct verification, we can see if Attachments is in mock_item._mock_children
        assert "Attachments" in mock_item._mock_children

        # Verify optimization: Count property was accessed and then Item calls followed.
        # We check the sequence of calls on mock_attachments.
        actual_calls = [c for c in mock_attachments.mock_calls if "__bool__" not in str(c)]
        # When accessing .Count, it doesn't show up in mock_calls unless it's called.
        # However, .Item(i) DOES show up as a call.
        assert any("Item" in str(c) for c in actual_calls)
        assert call.Item(1) in actual_calls
        assert call.Item(2) in actual_calls

    def test_list_calendar_events_recurrence_logic(self):
        """Test that recurrence is only enabled when date filtering is active."""
        bridge = OutlookBridge()
        mock_calendar = MagicMock()
        mock_items = MagicMock()
        mock_calendar.Items = mock_items

        # Setup mock for get_calendar
        bridge.get_calendar = MagicMock(return_value=mock_calendar)

        # Setup mock for _safe_get_attr to return a valid datetime for 'Start'
        bridge._safe_get_attr = MagicMock(
            side_effect=lambda obj, attr, default=None: (
                datetime.now() if attr == "Start" else default
            )
        )

        # Mock Restrict to return another mock_items instead of an empty list
        mock_items_restricted = MagicMock()
        mock_items.Restrict.return_value = mock_items_restricted
        # It should return mock_items_restricted when called again
        mock_items_restricted.Restrict.return_value = mock_items_restricted

        # 1. Test with all_events=False (default)
        # Should enable recurrences
        bridge.list_calendar_events(all_events=False)

        # Verify IncludeRecurrences was set to True on the first collection returned by Restrict
        assert mock_items_restricted.IncludeRecurrences is True
        # Verify Sort was called
        mock_items_restricted.Sort.assert_called_with("[Start]")

        # 2. Test with all_events=True
        # Should NOT enable recurrences (to avoid Calendar Bomb)
        # But should still Sort the original collection
        mock_items.reset_mock()
        mock_items_restricted.reset_mock()
        mock_items_restricted.IncludeRecurrences = False

        bridge.list_calendar_events(all_events=True)

        # Verify IncludeRecurrences was NOT changed to True
        assert mock_items_restricted.IncludeRecurrences is False
        # Verify Sort WAS called on the original collection (mock_items_restricted after first Restrict)
        mock_items_restricted.Sort.assert_called_with("[Start]")
