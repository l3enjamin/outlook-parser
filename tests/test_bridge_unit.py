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

    def test_download_attachments_sanitization(self, tmp_path):
        """Test that download_attachments correctly sanitizes filenames and prevents traversal"""
        import os
        from unittest.mock import MagicMock, patch

        # Create a mock bridge
        # We need to patch __init__ to avoid COM connection
        with patch("mailtool.bridge.win32com.client"), \
             patch.object(OutlookBridge, "__init__", return_value=None), \
             patch.object(OutlookBridge, "get_item_by_id") as mock_get_item:

            bridge = OutlookBridge()
            # Manually set what would have been set in __init__ if needed
            # bridge.outlook = ...

            # Mock item and attachments
            mock_item = MagicMock()
            mock_get_item.return_value = mock_item

            # Case 1: Safe filename
            mock_att1 = MagicMock()
            mock_att1.FileName = "report.pdf"

            # Case 2: Relative path traversal
            mock_att2 = MagicMock()
            mock_att2.FileName = "../../etc/passwd"

            # Case 3: Windows absolute path
            mock_att3 = MagicMock()
            mock_att3.FileName = "C:\\Windows\\System32\\calc.exe"

            # Case 4: Special directory markers
            mock_att4 = MagicMock()
            mock_att4.FileName = ".."

            # Case 5: Empty filename
            mock_att5 = MagicMock()
            mock_att5.FileName = ""

            mock_item.Attachments.Count = 5
            # Side effect for Item(i+1)
            mock_item.Attachments.Item.side_effect = [
                mock_att1, mock_att2, mock_att3, mock_att4, mock_att5
            ]

            download_dir = tmp_path / "downloads"
            # Ensure it doesn't exist yet to test os.makedirs

            downloaded = bridge.download_attachments("fake_id", str(download_dir))

            # Verify results
            assert len(downloaded) == 5

            # Check filenames
            filenames = [os.path.basename(p) for p in downloaded]
            assert "report.pdf" in filenames
            assert "passwd" in filenames
            assert "calc.exe" in filenames
            assert "attachment_4" in filenames
            assert "attachment_5" in filenames

            # Verify all paths are within download_dir
            abs_download_dir = os.path.abspath(str(download_dir))
            for p in downloaded:
                assert os.path.abspath(p).startswith(abs_download_dir)
                # Also check that they are directly IN the download dir (no subdirs)
                assert os.path.dirname(os.path.abspath(p)) == abs_download_dir

            # Verify SaveAsFile was called for each with the correct path
            assert mock_att1.SaveAsFile.called
            assert mock_att2.SaveAsFile.called
            assert mock_att3.SaveAsFile.called
            assert mock_att4.SaveAsFile.called
            assert mock_att5.SaveAsFile.called
