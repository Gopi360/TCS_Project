import time

import win32com.client

from . import config, db
from .classifier import classify_email
from .extractor import extract_fields


def get_inbox_items():
    outlook = win32com.client.Dispatch("Outlook.Application").GetNamespace("MAPI")
    inbox = outlook.GetDefaultFolder(6)  # olFolderInbox
    items = inbox.Items
    items.Sort("[ReceivedTime]", True)
    return items


def _process_item(item):
    subject = item.Subject or ""
    body = item.Body or ""
    received_at = item.ReceivedTime

    if not classify_email(subject, body):
        return None

    fields = extract_fields(subject, body, received_at)
    db.insert_docket(fields)
    return fields


def run(poll_interval=None):
    poll_interval = poll_interval or config.POLL_INTERVAL_SECONDS
    db.init_db()

    try:
        items = get_inbox_items()
    except Exception as exc:
        print(f"Could not connect to Outlook via COM: {exc}")
        raise

    seen_ids = set()
    first = items.GetFirst()
    if first is not None:
        seen_ids.add(first.EntryID)

    print(f"Watcher started. Polling every {poll_interval}s. No UI automation is used.")

    while True:
        try:
            items = get_inbox_items()
            new_items = []
            item = items.GetFirst()
            while item is not None and item.EntryID not in seen_ids:
                new_items.append(item)
                item = items.GetNext()

            for item in reversed(new_items):
                seen_ids.add(item.EntryID)
                try:
                    fields = _process_item(item)
                    if fields:
                        print(f"Stored docket {fields['docket_number']} from '{item.Subject}'")
                except Exception as exc:
                    print(f"Skipped one email due to a processing error: {exc}")
        except Exception as exc:
            print(f"Watcher poll failed, will retry next cycle: {exc}")

        time.sleep(poll_interval)


if __name__ == "__main__":
    run()
