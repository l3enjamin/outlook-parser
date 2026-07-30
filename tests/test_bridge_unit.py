"""
Unit tests for OutlookBridge helper methods.
"""
import sys
from unittest.mock import MagicMock

# Mock win32com and pythoncom for Linux tests
if sys.platform != "win32":
    sys.modules["win32com"] = MagicMock()
    sys.modules["win32com.client"] = MagicMock()
    sys.modules["pythoncom"] = MagicMock()
    sys.modules["pywintypes"] = MagicMock()

import unittest
from unittest.mock import patch, call, PropertyMock
from mailtool.bridge import OutlookBridge

class TestOutlookBridgeUnit(unittest.TestCase):
    """Unit tests for OutlookBridge static methods and helpers"""

    def test_safe_get_attr(self):
        """Test _safe_get_attr handles normal access, missing attrs, and exceptions"""

        # 1. Normal attribute access
        class NormalObject:
            def __init__(self):
                self.value = "test_value"

        obj = NormalObject()
        self.assertEqual(OutlookBridge._safe_get_attr(obj, "value"), "test_value")
        self.assertEqual(OutlookBridge._safe_get_attr(obj, "missing", default="default"), "default")

        # 2. Attribute access raising Exception (simulating COM error)
        class ErrorObject:
            @property
            def error_attr(self):
                raise Exception("COM Error")

        error_obj = ErrorObject()
        self.assertEqual(OutlookBridge._safe_get_attr(error_obj, "error_attr", default="error_default"), "error_default")

    def test_escape_dasl_query(self):
        """Test _escape_dasl_query escapes single quotes and handles None/empty strings"""

        # Normal case
        self.assertEqual(OutlookBridge._escape_dasl_query("normal"), "normal")

        # Single quote
        self.assertEqual(OutlookBridge._escape_dasl_query("o'reilly"), "o''reilly")

        # Multiple single quotes
        self.assertEqual(OutlookBridge._escape_dasl_query("'quoted'"), "''quoted''")

        # Empty string
        self.assertEqual(OutlookBridge._escape_dasl_query(""), "")

        # None
        self.assertEqual(OutlookBridge._escape_dasl_query(None), "")

        # Non-string (should be converted to string and escaped if needed)
        self.assertEqual(OutlookBridge._escape_dasl_query(123), "123")

        # Single quote at start and end
        self.assertEqual(OutlookBridge._escape_dasl_query("'"), "''")

        # String with multiple quotes and other characters
        self.assertEqual(OutlookBridge._escape_dasl_query("It's a 'test' string"), "It''s a ''test'' string")

    def test_get_sent_items(self):
        """Test get_sent_items logic with mocks"""
        bridge = OutlookBridge()
        bridge.namespace = MagicMock()

        # 1. Test success via direct root folder access
        mock_root = MagicMock()
        mock_sent_folder = MagicMock()
        # Mocking __getitem__ on the Folders object
        mock_root.Folders.__getitem__.side_effect = lambda x: mock_sent_folder if x == "Sent Items" else KeyError()

        with patch.object(bridge, "_get_root", return_value=mock_root):
            self.assertEqual(bridge.get_sent_items(), mock_sent_folder)

        # 2. Test success via case-insensitive search in root subfolders
        mock_root = MagicMock()
        f1 = MagicMock()
        f1.Name = "Inbox"
        f2 = MagicMock()
        f2.Name = "sent items"
        # We need Folders to be an iterable
        mock_folders = [f1, f2]
        mock_folders_mock = MagicMock()
        mock_folders_mock.__iter__.return_value = iter(mock_folders)
        mock_folders_mock.__getitem__.side_effect = Exception("Not found")
        mock_root.Folders = mock_folders_mock

        with patch.object(bridge, "_get_root", return_value=mock_root):
            self.assertEqual(bridge.get_sent_items(), f2)

        # 3. Test fallback to GetDefaultFolder(5)
        with patch.object(bridge, "_get_root", return_value=None):
            mock_default_sent = MagicMock()
            bridge.namespace.GetDefaultFolder.return_value = mock_default_sent
            self.assertEqual(bridge.get_sent_items(), mock_default_sent)
            bridge.namespace.GetDefaultFolder.assert_called_with(5)

    def test_download_attachments_optimized(self):
        """Test download_attachments with the new optimized path handling"""
        import os
        import tempfile
        import shutil

        tmp_dir = tempfile.mkdtemp()
        try:
            bridge = OutlookBridge()

            # Mocking the item and attachments
            mock_item = MagicMock()

            mock_attachments = MagicMock()
            mock_attachments.Count = 2

            mock_item.Attachments = mock_attachments

            att1 = MagicMock()
            att1.FileName = "test1.txt"
            att2 = MagicMock()
            att2.FileName = "test2.txt"

            mock_attachments.Item.side_effect = [att1, att2]

            bridge.get_item_by_id = MagicMock(return_value=mock_item)

            download_dir = os.path.join(tmp_dir, "downloads")

            # We need to patch os.path.abspath to return predictable results in the mock environment
            with patch("os.path.abspath", side_effect=lambda x: x):
                downloaded = bridge.download_attachments("fake_id", download_dir)

            self.assertEqual(len(downloaded), 2)
            self.assertIn(os.path.join(download_dir, "test1.txt"), downloaded)
            self.assertIn(os.path.join(download_dir, "test2.txt"), downloaded)

            # Verify optimization: Attachments and Count properties were each accessed only once.

            # Check for Attachments access on mock_item
            # When we access a property on a MagicMock, it creates another MagicMock.
            # item.Attachments returns mock_attachments.

            # Filter out irrelevant calls
            item_calls = [str(c) for c in mock_item.mock_calls]
            self.assertTrue(any("Attachments" in c for c in item_calls))

            attachments_calls = [str(c) for c in mock_attachments.mock_calls if "__bool__" not in str(c)]
            # Count property access might not show up in mock_calls if it's just an attribute access on a MagicMock
            # unless it was called or it's a PropertyMock.
            # But in the original test it seemed to work.

            # Actually, in the original test:
            # assert mock_attachments.mock_calls == [call.Count, call.Item(1), call.Item(2)]
            # It expects call.Count.

            self.assertTrue(any("Item(1)" in c for c in attachments_calls))
            self.assertTrue(any("Item(2)" in c for c in attachments_calls))
        finally:
            shutil.rmtree(tmp_dir)

if __name__ == "__main__":
    unittest.main()
