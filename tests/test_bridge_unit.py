"""
Unit tests for OutlookBridge helper methods.
"""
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
        assert OutlookBridge._escape_dasl_query("It's a 'test' string") == "It''s a ''test'' string"

        # 3. Attribute access raising specific COM error (if available)
        # Since we might be mocking win32com, let's just use a general Exception subclass
        # that mimics a COM error structure if needed, but Exception is broad enough.
        # The code catches Exception, so any exception works.

    def test_download_attachments_optimized(self, tmp_path):
        """Test download_attachments with the new optimized path handling"""
        import os
        from unittest.mock import MagicMock, call, patch

        bridge = OutlookBridge()

        # Mocking the item and attachments
        mock_item = MagicMock()
        mock_attachments = MagicMock()
        mock_item.Attachments = mock_attachments
        mock_attachments.Count = 2

        att1 = MagicMock()
        att1.FileName = "test1.txt"
        att2 = MagicMock()
        att2.FileName = "test2.txt"

        mock_attachments.Item.side_effect = [att1, att2]

        bridge.get_item_by_id = MagicMock(return_value=mock_item)

        download_dir = str(tmp_path / "downloads")

        # We need to patch os.path.abspath to return predictable results in the mock environment
        with patch("os.path.abspath", side_effect=lambda x: x):
            downloaded = bridge.download_attachments("fake_id", download_dir)

        assert len(downloaded) == 2
        assert os.path.join(download_dir, "test1.txt") in downloaded
        assert os.path.join(download_dir, "test2.txt") in downloaded

        # Verify that the attachments were processed via the expected COM calls
        mock_attachments.Item.assert_has_calls([call(1), call(2)])

        # Verify that we didn't miss the calls due to some error
        assert mock_attachments.Item.call_count == 2

    def test_check_parent_exists(self):
        """Test _check_parent_exists searches both Inbox and Sent Items"""
        from unittest.mock import MagicMock

        bridge = OutlookBridge()

        # Mock folders
        mock_inbox = MagicMock()
        mock_sent = MagicMock()

        bridge.get_inbox = MagicMock(return_value=mock_inbox)
        bridge.get_sent_items = MagicMock(return_value=mock_sent)

        # 1. Test Message-ID search (Tier LOW/MEDIUM)
        mock_item = MagicMock()
        mock_prop_accessor = MagicMock()
        mock_item.PropertyAccessor = mock_prop_accessor
        # PR_IN_REPLY_TO_ID
        mock_prop_accessor.GetProperty.return_value = "<parent-msg-id@example.com>"

        # Mock folder items for Message-ID search
        mock_found_items = MagicMock()
        mock_found_items.Count = 0
        mock_inbox.Items.Restrict.return_value = mock_found_items
        mock_sent.Items.Restrict.return_value = mock_found_items

        # Call with tier="low" (should attempt Message-ID search)
        result = bridge._check_parent_exists(item=mock_item, tier="low")

        # Verify searched both Inbox and Sent Items
        assert bridge.get_inbox.called
        assert bridge.get_sent_items.called
        assert mock_inbox.Items.Restrict.called
        assert mock_sent.Items.Restrict.called
        assert result is False

        # Now simulate finding it in Sent Items
        mock_found_items_sent = MagicMock()
        mock_found_items_sent.Count = 1
        mock_sent.Items.Restrict.return_value = mock_found_items_sent

        result = bridge._check_parent_exists(item=mock_item, tier="low")
        assert result is True

        # 2. Test Subject search (Tier MEDIUM)
        mock_inbox.Items.Restrict.reset_mock()
        mock_sent.Items.Restrict.reset_mock()
        bridge.get_inbox.reset_mock()
        bridge.get_sent_items.reset_mock()

        # Clear In-Reply-To to trigger subject search in medium tier
        mock_prop_accessor.GetProperty.return_value = None
        mock_item.Subject = "Re: Hello World"

        # Mock folder items for Subject search
        mock_found_items_subject = MagicMock()
        mock_found_items_subject.Count = 0
        mock_inbox.Items.Restrict.return_value = mock_found_items_subject
        mock_sent.Items.Restrict.return_value = mock_found_items_subject

        result = bridge._check_parent_exists(item=mock_item, tier="medium")

        # Verify searched both Inbox and Sent Items by Subject
        assert bridge.get_inbox.called
        assert bridge.get_sent_items.called
        # Verify subject search was called with clean subject
        # clean_subject = "Hello World", escaped_subject = "Hello World"
        expected_filter = "[Subject] = 'Hello World'"
        mock_inbox.Items.Restrict.assert_any_call(expected_filter)
        mock_sent.Items.Restrict.assert_any_call(expected_filter)
        assert result is False

        # Simulate finding it in Inbox by subject
        mock_found_items_subject_inbox = MagicMock()
        mock_found_items_subject_inbox.Count = 1
        mock_inbox.Items.Restrict.side_effect = lambda f: mock_found_items_subject_inbox if f == expected_filter else mock_found_items_subject

        result = bridge._check_parent_exists(item=mock_item, tier="medium")
        assert result is True
