
import sys
import time
from unittest.mock import MagicMock
from datetime import datetime

# MAPI Property Tags
PR_ENTRYID = "http://schemas.microsoft.com/mapi/proptag/0x0FFF0102"
PR_SUBJECT = "http://schemas.microsoft.com/mapi/proptag/0x0037001E"
PR_SENDER_NAME = "http://schemas.microsoft.com/mapi/proptag/0x0C1A001E"
PR_SENT_REPRESENTING_NAME = "http://schemas.microsoft.com/mapi/proptag/0x0042001E"
PR_SENDER_SMTP_ADDRESS = "http://schemas.microsoft.com/mapi/proptag/0x5D01001E"
PR_MESSAGE_DELIVERY_TIME = "http://schemas.microsoft.com/mapi/proptag/0x0E060040"
PR_HASATTACH = "http://schemas.microsoft.com/mapi/proptag/0x0E1B000B"
PR_UNREAD = "http://schemas.microsoft.com/mapi/proptag/0x0E09000B"

class COMCallCounter:
    def __init__(self):
        self.count = 0
    def increment(self):
        self.count += 1

counter = COMCallCounter()

class MockPropertyAccessor:
    def __init__(self, item_data):
        self.item_data = item_data

    def GetProperty(self, prop):
        counter.increment()
        return self.item_data.get(prop)

    def GetProperties(self, props):
        # Force failure to trigger the SLOW fallback path
        raise Exception("Batch GetProperties NOT available in baseline")

class MockAttachments:
    def __init__(self):
        self._count = 0
    @property
    def Count(self):
        counter.increment()
        return self._count

class MockMailItem:
    def __init__(self, i):
        self._i = i
        self._received_time = datetime.now()
        self.PropertyAccessor = MockPropertyAccessor({
            PR_ENTRYID: f"EntryID_{i}",
            PR_SUBJECT: f"Subject {i}",
            PR_SENDER_NAME: f"Sender Name {i}",
            PR_SENT_REPRESENTING_NAME: f"Sender Name {i}",
            PR_SENDER_SMTP_ADDRESS: f"sender{i}@example.com",
            PR_MESSAGE_DELIVERY_TIME: self._received_time,
            PR_UNREAD: False,
            PR_HASATTACH: False
        })
        self.Attachments = MockAttachments()

    @property
    def EntryID(self):
        counter.increment()
        return f"EntryID_{self._i}"

    @property
    def Subject(self):
        counter.increment()
        return f"Subject {self._i}"

    @property
    def SenderName(self):
        counter.increment()
        return f"Sender Name {self._i}"

    @property
    def ReceivedTime(self):
        counter.increment()
        return self._received_time

    @property
    def Unread(self):
        counter.increment()
        return False

    @property
    def SenderEmailType(self):
        counter.increment()
        return "SMTP"

    @property
    def SenderEmailAddress(self):
        counter.increment()
        return f"sender{self._i}@example.com"

class MockFolder:
    def __init__(self, items_count):
        self.Items = MagicMock()
        self._items_list = [MockMailItem(i) for i in range(items_count)]
        self.Items.__iter__.return_value = iter(self._items_list)
        self.Items.Count = items_count
        self.Items.Sort = MagicMock()

    def GetTable(self, filter_str="", content_table_provider=0):
        raise Exception("GetTable failed for benchmark")

def run_benchmark(num_emails=100):
    # Mock modules
    mock_win32 = MagicMock()
    sys.modules["win32com"] = mock_win32
    sys.modules["win32com.client"] = mock_win32

    from mailtool.bridge import OutlookBridge

    bridge = OutlookBridge()
    folder = MockFolder(num_emails)
    bridge.get_inbox = MagicMock(return_value=folder)

    counter.count = 0
    start_time = time.time()
    emails = bridge.list_emails(limit=num_emails)
    duration = time.time() - start_time

    print(f"BASELINE (Fallback Path)")
    print(f"Emails processed: {len(emails)}")
    print(f"Time taken: {duration:.6f}s")
    print(f"Total COM operations: {counter.count}")
    print(f"Ops per email: {counter.count / len(emails) if emails else 0:.2f}")

if __name__ == "__main__":
    run_benchmark(100)
