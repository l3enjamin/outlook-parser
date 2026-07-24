import os
import tempfile
import sys
from unittest.mock import MagicMock, patch
import pytest

# Mock mailparser before importing anything that might use it
mock_mailparser = MagicMock()
sys.modules["mailparser"] = mock_mailparser

from mailtool.bridge import OutlookBridge

def test_get_email_parsed_cleanup():
    """Test that get_email_parsed cleans up temporary files even on error."""
    # Ensure bridge is created on a non-windows platform if needed
    with patch("win32com.client.GetActiveObject"), patch("win32com.client.Dispatch"):
        bridge = OutlookBridge()

    # Mock item
    mock_item = MagicMock()
    bridge.get_item_by_id = MagicMock(return_value=mock_item)

    # Setup mailparser mock
    mock_mail = MagicMock()
    mock_mail.body = "test body"
    mock_mail.text_html = []
    mock_mail.attachments = []
    mock_mail.date = None
    mock_mail.subject = "test"
    mock_mail.from_ = []
    mock_mail.to = []
    mock_mail.cc = []
    mock_mail.bcc = []
    mock_mail.message_id = ""
    mock_mail.headers = {}
    mock_mailparser.parse_from_file_msg.return_value = mock_mail

    with patch("mailtool.bridge.logger") as mock_logger:
        # Case 1: Success path
        temp_dirs_created = []
        original_tempdir = tempfile.TemporaryDirectory

        def wrapped_tempdir(*args, **kwargs):
            td = original_tempdir(*args, **kwargs)
            temp_dirs_created.append(td.name)
            return td

        with patch("tempfile.TemporaryDirectory", side_effect=wrapped_tempdir):
            bridge.get_email_parsed("fake_id")

        assert len(temp_dirs_created) == 1
        assert not os.path.exists(temp_dirs_created[0]), "Temp directory should be deleted"

        # Case 2: Error path in SaveAs
        mock_item.SaveAs.side_effect = Exception("SaveAs failed")
        # Should fallback to _fallback_parsed_model
        with patch.object(bridge, "_fallback_parsed_model") as mock_fallback:
            with patch("tempfile.TemporaryDirectory", side_effect=wrapped_tempdir):
                bridge.get_email_parsed("fake_id")

            assert len(temp_dirs_created) == 2
            assert not os.path.exists(temp_dirs_created[1]), "Temp directory should be deleted even on SaveAs error"
            mock_fallback.assert_called_once()

        # Case 3: Error path in parse_from_file_msg
        mock_item.SaveAs.side_effect = None
        mock_mailparser.parse_from_file_msg.side_effect = Exception("Parsing failed")
        with patch.object(bridge, "_fallback_parsed_model") as mock_fallback:
            with patch("tempfile.TemporaryDirectory", side_effect=wrapped_tempdir):
                bridge.get_email_parsed("fake_id")

            assert len(temp_dirs_created) == 3
            assert not os.path.exists(temp_dirs_created[2]), "Temp directory should be deleted even on Parse error"
            mock_fallback.assert_called_once()
