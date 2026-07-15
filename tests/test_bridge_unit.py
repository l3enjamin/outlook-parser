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

        # 3. Attribute access raising specific COM error (if available)
        # Since we might be mocking win32com, let's just use a general Exception subclass
        # that mimics a COM error structure if needed, but Exception is broad enough.
        # The code catches Exception, so any exception works.

    def test_download_attachments_path_traversal(self, tmp_path):
        """Test that download_attachments correctly handles and sanitizes filenames"""
        import os
        from unittest.mock import MagicMock

        # Initialize bridge without connecting to real Outlook
        # We need to mock the Outlook initialization if it happens in __init__
        # But for this unit test, we can just mock the methods we use.
        with MagicMock() as mock_outlook:
            # Prevent __init__ from failing
            import win32com.client

            original_dispatch = win32com.client.Dispatch
            original_getactive = win32com.client.GetActiveObject
            win32com.client.Dispatch = MagicMock(return_value=mock_outlook)
            win32com.client.GetActiveObject = MagicMock(return_value=mock_outlook)

            bridge = OutlookBridge()

            # Restore original
            win32com.client.Dispatch = original_dispatch
            win32com.client.GetActiveObject = original_getactive

        mock_item = MagicMock()
        bridge.get_item_by_id = MagicMock(return_value=mock_item)

        download_dir = tmp_path / "downloads"
        download_dir.mkdir()
        download_dir_str = str(download_dir)

        # Test cases: (raw_filename, expected_saved_name)
        test_cases = [
            ("../../evil.txt", "evil.txt"),
            ("C:\\Windows\\System32\\calc.exe", "calc.exe"),
            ("aux.txt", "aux.txt"),  # Note: aux is reserved on Windows but not on Linux
            ("..", "attachment_1"),
            (".", "attachment_1"),
            ("", "attachment_1"),
            (
                "C:drive_relative.txt",
                "drive_relative.txt",
            ),  # PureWindowsPath should handle this
        ]

        for _i, (raw_name, expected_name) in enumerate(test_cases):
            mock_attachment = MagicMock()
            mock_attachment.FileName = raw_name
            mock_item.Attachments.Count = 1
            mock_item.Attachments.Item.return_value = mock_attachment

            # Clear previous mocks
            mock_attachment.SaveAsFile.reset_mock()

            downloaded = bridge.download_attachments("dummy_id", download_dir_str)

            if expected_name:
                assert len(downloaded) == 1, f"Failed for {raw_name}"
                assert os.path.basename(downloaded[0]) == expected_name
                # Check that SaveAsFile was called with the correct path
                expected_path = os.path.abspath(
                    os.path.join(download_dir_str, expected_name)
                )
                mock_attachment.SaveAsFile.assert_called_once_with(expected_path)
            else:
                assert len(downloaded) == 0, f"Should have skipped {raw_name}"
