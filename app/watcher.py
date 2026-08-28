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
    received_at = item.ReceivedTime.replace(tzinfo=None)

    if not classify_email(subject, body):
        return None

    fields = extract_fields(subject, body, received_at)
    if not fields["docket_number"]:
        print(f"Classified but no docket number found in '{subject}', skipping")
        return None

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

    # A time-based watermark, not an EntryID, is what actually protects against
    # backlog reprocessing: identity-based tracking breaks if the seed email is
    # later deleted/moved, and walking the whole inbox by EntryID at startup is
    # an O(n) COM call per message — too slow for a real, years-old mailbox.
    first = items.GetFirst()
    watermark = first.ReceivedTime if first is not None else None
    seen_ids = {first.EntryID} if first is not None else set()

    print(f"Watcher started. Polling every {poll_interval}s. No UI automation is used.")

    while True:
        try:
            items = get_inbox_items()
            new_items = []
            item = items.GetFirst()
            while item is not None and (watermark is None or item.ReceivedTime >= watermark):
                if item.EntryID not in seen_ids:
                    new_items.append(item)
                item = items.GetNext()

            for item in reversed(new_items):
                # Marked seen before processing so a malformed/poison email can't be retried forever;
                # the tradeoff is a genuinely transient failure (e.g. a momentary DB lock) also won't retry.
                seen_ids.add(item.EntryID)
                if watermark is None or item.ReceivedTime > watermark:
                    watermark = item.ReceivedTime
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
