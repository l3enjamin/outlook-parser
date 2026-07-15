"""
Tests for Outlook Bridge Lifespan Management
"""

import sys
import asyncio
from unittest.mock import MagicMock, patch, AsyncMock, PropertyMock
import pytest

# Mock mcp and pydantic before importing lifespan
mock_mcp = MagicMock()
sys.modules["mcp"] = mock_mcp
sys.modules["mcp.server"] = MagicMock()
sys.modules["mcp.shared"] = MagicMock()
sys.modules["mcp.shared.exceptions"] = MagicMock()

class MockBaseModel:
    def __init__(self, **kwargs):
        for k, v in kwargs.items():
            setattr(self, k, v)

mock_pydantic = MagicMock()
mock_pydantic.BaseModel = MockBaseModel
sys.modules["pydantic"] = mock_pydantic

import mailtool.mcp
from mailtool.mcp.lifespan import _warmup_bridge, outlook_lifespan

# Ensure mailtool.mcp has 'server' and 'resources' attributes for patching
if not hasattr(mailtool.mcp, "server"):
    mailtool.mcp.server = MagicMock()
if not hasattr(mailtool.mcp, "resources"):
    mailtool.mcp.resources = MagicMock()

class TestLifespanWarmup:
    """Tests for the _warmup_bridge function"""

    def test_warmup_bridge_success(self):
        """Test _warmup_bridge successful path"""
        mock_bridge = MagicMock()
        mock_inbox = MagicMock()
        mock_items = MagicMock()

        mock_bridge.get_inbox.return_value = mock_inbox
        # Use a property mock to track access to .Count
        count_mock = PropertyMock(return_value=42)
        type(mock_items).Count = count_mock
        mock_inbox.Items = mock_items

        # Should not raise any exception
        _warmup_bridge(mock_bridge)

        mock_bridge.get_inbox.assert_called_once()
        # Verify Items.Count was accessed
        count_mock.assert_called_once()

    def test_warmup_bridge_failure(self):
        """Test _warmup_bridge when COM call fails"""
        mock_bridge = MagicMock()
        mock_bridge.get_inbox.side_effect = Exception("COM error")

        with pytest.raises(Exception, match="COM error"):
            _warmup_bridge(mock_bridge)

class TestOutlookLifespan:
    """Tests for the outlook_lifespan async context manager"""

    def test_lifespan_success(self):
        """Test successful lifespan startup and shutdown"""
        async def run_test():
            mock_app = MagicMock()
            mock_bridge_class = MagicMock()
            mock_bridge_instance = MagicMock()
            mock_bridge_class.return_value = mock_bridge_instance

            mock_server = MagicMock()
            mock_server._default_account = "test@example.com"

            mock_resources = MagicMock()

            with patch("pythoncom.CoInitialize") as mock_init, \
                 patch("pythoncom.CoUninitialize") as mock_uninit, \
                 patch("mailtool.mcp.lifespan.OutlookBridge", mock_bridge_class), \
                 patch("mailtool.mcp.lifespan._warmup_bridge") as mock_warmup, \
                 patch("mailtool.mcp.server", mock_server), \
                 patch("mailtool.mcp.resources", mock_resources), \
                 patch("asyncio.sleep", new_callable=AsyncMock):

                async with outlook_lifespan(mock_app, default_account="test@example.com"):
                    # Check initialization
                    mock_init.assert_called_once()
                    mock_bridge_class.assert_called_once_with(default_account="test@example.com")
                    mock_warmup.assert_called_once_with(mock_bridge_instance)

                    # Check bridge registration
                    # Note: server_module._bridge = bridge in lifespan.py
                    # mock_server itself was patched as server_module
                    assert mock_server._bridge == mock_bridge_instance
                    mock_resources._set_bridge.assert_called_once_with(mock_bridge_instance)

                # Check cleanup
                mock_uninit.assert_called_once()
                assert mock_bridge_instance.outlook is None
                assert mock_bridge_instance.namespace is None

        # Reset bridge state before test
        import mailtool.mcp.server as server_module
        server_module._bridge = None

        asyncio.run(run_test())

    def test_lifespan_retry_success(self):
        """Test lifespan retries warmup and eventually succeeds"""
        async def run_test():
            mock_app = MagicMock()
            mock_bridge_instance = MagicMock()

            mock_server = MagicMock()
            mock_resources = MagicMock()

            with patch("pythoncom.CoInitialize"), \
                 patch("pythoncom.CoUninitialize"), \
                 patch("mailtool.mcp.lifespan.OutlookBridge", return_value=mock_bridge_instance), \
                 patch("mailtool.mcp.lifespan._warmup_bridge") as mock_warmup, \
                 patch("mailtool.mcp.server", mock_server), \
                 patch("mailtool.mcp.resources", mock_resources), \
                 patch("asyncio.sleep", new_callable=AsyncMock) as mock_sleep:

                # Fail twice, then succeed
                mock_warmup.side_effect = [Exception("Fail 1"), Exception("Fail 2"), None]

                async with outlook_lifespan(mock_app):
                    assert mock_warmup.call_count == 3
                    assert mock_sleep.call_count == 2

        asyncio.run(run_test())

    def test_lifespan_warmup_failure(self):
        """Test lifespan fails after max retries"""
        async def run_test():
            mock_app = MagicMock()

            mock_server = MagicMock()
            mock_resources = MagicMock()

            with patch("pythoncom.CoInitialize"), \
                 patch("pythoncom.CoUninitialize"), \
                 patch("mailtool.mcp.lifespan.OutlookBridge"), \
                 patch("mailtool.mcp.lifespan._warmup_bridge") as mock_warmup, \
                 patch("mailtool.mcp.server", mock_server), \
                 patch("mailtool.mcp.resources", mock_resources), \
                 patch("asyncio.sleep", new_callable=AsyncMock):

                # Always fail
                mock_warmup.side_effect = Exception("Permanent Failure")

                with pytest.raises(Exception, match="Outlook warmup failed after 5 attempts"):
                    async with outlook_lifespan(mock_app):
                        pass

        asyncio.run(run_test())
