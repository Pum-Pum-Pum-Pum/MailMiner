from __future__ import annotations

import time
import os
from typing import Generator, Optional

import win32com.client  # type: ignore
import pythoncom  # type: ignore
import threading

from .models import EmailItem


DEFAULT_SLEEP_BETWEEN_MOVES_SEC = 0.1


class OutlookClient:
    """
    Thin wrapper over pywin32 Outlook automation focused on:
    - Resolving folders by path like "Inbox/Pending_Process"
    - Iterating items oldest -> newest
    - Moving items between folders
    """

    def __init__(self) -> None:
        # Ensure COM is initialized in this thread
        import traceback
        try:
            print("[DEBUG] OutlookClient.__init__: Calling pythoncom.CoInitialize()")
            pythoncom.CoInitialize()
            print("[DEBUG] OutlookClient.__init__: CoInitialize OK, attempting Dispatch")
            self._app = win32com.client.Dispatch("Outlook.Application")
            print("[DEBUG] OutlookClient.__init__: Dispatch OK, attempting GetNamespace")
            self._namespace = self._app.GetNamespace("MAPI")
            print("[DEBUG] OutlookClient.__init__: GetNamespace OK")
            # Test connectivity immediately
            _ = self._namespace.GetDefaultFolder(6)
            print("[DEBUG] OutlookClient.__init__: Initial ping to MAPI OK")
        except Exception as e:
            print(f"[WARN] OutlookClient.__init__ initial connect failed: {e}")
            traceback.print_exc()
            print("[DEBUG] OutlookClient.__init__: Attempting full rebuild of Outlook COM session")
            try:
                self._rebuild_outlook()
                # Final ping/verification
                _ = self._namespace.GetDefaultFolder(6)
                print("[DEBUG] OutlookClient.__init__: Rebuild successful and MAPI ping OK")
            except Exception as e2:
                print(f"[CRITICAL] OutlookClient.__init__ rebuild failed: {e2}")
                traceback.print_exc()
                print("Make sure that Outlook is running, and this script is running under the same user/session context as Outlook.")
                print("You may need to start Outlook manually, or restart both Outlook and this script in the same Windows session.")
                raise

    def _rebuild_outlook(self) -> None:
        """
        Fully rebuild Outlook COM objects and MAPI session.
        - Binds to an existing Outlook instance if possible (EnsureDispatch).
        - If Outlook is not running, attempts to start it.
        - Acquires NameSpace via .Session if available, else GetNamespace("MAPI").
        - Attempts a non-interactive Logon.
        """
        import traceback
        try:
            try:
                print("[DEBUG] _rebuild_outlook: Calling pythoncom.CoInitialize()")
                pythoncom.CoInitialize()
            except Exception as coe:
                print(f"[DEBUG] _rebuild_outlook: CoInitialize warning: {coe}")

            # Prefer binding to an existing Outlook instance
            try:
                print("[DEBUG] _rebuild_outlook: Trying EnsureDispatch('Outlook.Application')")
                self._app = win32com.client.gencache.EnsureDispatch("Outlook.Application")
                print("[DEBUG] _rebuild_outlook: EnsureDispatch OK")
            except Exception as edx:
                print(f"[WARN] _rebuild_outlook: EnsureDispatch failed: {edx}")
                # Try to start Outlook then Dispatch
                try:
                    print("[DEBUG] _rebuild_outlook: Attempting to start Outlook via os.startfile('outlook.exe')")
                    os.startfile("outlook.exe")
                    time.sleep(2.0)
                except Exception as start_ex:
                    print(f"[WARN] _rebuild_outlook: Could not start Outlook: {start_ex}")
                print("[DEBUG] _rebuild_outlook: Falling back to Dispatch('Outlook.Application')")
                self._app = win32com.client.Dispatch("Outlook.Application")
                print("[DEBUG] _rebuild_outlook: Dispatch OK")

            # Acquire NameSpace
            try:
                self._namespace = getattr(self._app, "Session", None) or self._app.GetNamespace("MAPI")
                print("[DEBUG] _rebuild_outlook: Obtained MAPI NameSpace")
            except Exception as nsx:
                print(f"[WARN] _rebuild_outlook: Session/GetNamespace failed: {nsx}")
                self._namespace = self._app.GetNamespace("MAPI")

            # Non-interactive Logon (best-effort)
            try:
                print("[DEBUG] _rebuild_outlook: Attempting non-interactive Logon")
                self._namespace.Logon("", "", False, False)
            except Exception as logx:
                print(f"[WARN] _rebuild_outlook: Logon warning: {logx}")

        except Exception as e:
            print(f"[CRITICAL] _rebuild_outlook: Unhandled exception: {e}")
            traceback.print_exc()
            raise

    def _ensure_connected(self):
        """
        Ensure Outlook Application/Namespace are valid; reconnect if COM session dropped.
        Enhanced with robust rebuild and verification. Reacquires NameSpace from Application.Session to avoid stale pointers.
        """
        import traceback
        # Try to reacquire NameSpace from current Application first
        try:
            ns = getattr(self._app, "Session", None) or self._app.GetNamespace("MAPI")
            if ns is not None:
                self._namespace = ns
        except Exception as reacq_err:
            print(f"[WARN] _ensure_connected: Failed to reacquire NameSpace from Application: {reacq_err}")

        # Lightweight ping
        try:
            print("[DEBUG] _ensure_connected: Pinging MAPI for COM connection")
            _ = self._namespace.GetDefaultFolder(6)
            print("[DEBUG] _ensure_connected: Ping successful")
            return
        except Exception as e:
            print(f"[ERROR] _ensure_connected ping failed: {e}")
            traceback.print_exc()

        # Rebuild completely and verify
        print("[DEBUG] _ensure_connected: Rebuilding Outlook COM session")
        self._rebuild_outlook()
        # Small settle delay
        try:
            time.sleep(0.25)
        except Exception:
            pass

        # Reacquire NameSpace again post-rebuild (belt and suspenders)
        try:
            ns = getattr(self._app, "Session", None) or self._app.GetNamespace("MAPI")
            if ns is not None:
                self._namespace = ns
                print("[DEBUG] _ensure_connected: Reacquired NameSpace after rebuild")
        except Exception as reacq2_err:
            print(f"[WARN] _ensure_connected: Failed to reacquire NameSpace post-rebuild: {reacq2_err}")

        # Final verification ping
        print("[DEBUG] _ensure_connected: Verifying MAPI after rebuild")
        _ = self._namespace.GetDefaultFolder(6)
        print("[DEBUG] _ensure_connected: Verification ping successful")

    def _get_inbox(self):
        # 6 is the constant for olFolderInbox
        return self._namespace.GetDefaultFolder(6)

    def _resolve_folder_with_ns(self, ns, path: str):
        """
        Resolve a folder using the provided NameSpace (ns) instead of self._namespace.
        Supports paths like 'Inbox/Processed' or 'StoreName/Sub/Folder'.
        """
        if not path:
            raise ValueError("Folder path must be non-empty")
        parts = [p for p in path.split("/") if p]
        if not parts:
            raise ValueError(f"Invalid folder path: {path}")

        # Start at Inbox when path begins with 'Inbox'
        if parts[0].lower() == "inbox":
            folder = ns.GetDefaultFolder(6)
            parts = parts[1:]
        else:
            # Attempt absolute resolution from top-level stores
            folder = None
            for store in ns.Folders:
                try:
                    if str(store.Name).lower() == parts[0].lower():
                        folder = store
                        parts = parts[1:]
                        break
                except Exception:
                    continue
            if folder is None:
                folder = ns.GetDefaultFolder(6)

        for part in parts:
            folder = folder.Folders.Item(part)
            if folder is None:
                raise RuntimeError(f"Cannot resolve subfolder '{part}' in path '{path}'")
        return folder

    def resolve_folder(self, path: str):
        """
        Resolve a folder path like "Inbox/Pending_Process" to a COM folder.
        Supports nested subfolders under Inbox.
        """
        self._ensure_connected()
        if not path:
            raise ValueError("Folder path must be non-empty")
        parts = [p for p in path.split("/") if p]
        if not parts:
            raise ValueError(f"Invalid folder path: {path}")

        # Start at Inbox when path begins with 'Inbox'
        if parts[0].lower() == "inbox":
            folder = self._get_inbox()
            parts = parts[1:]
        else:
            # Attempt absolute resolution from top-level stores
            folder = None
            for store in self._namespace.Folders:
                if store.Name.lower() == parts[0].lower():
                    folder = store
                    parts = parts[1:]
                    break
            if folder is None:
                # Default to Inbox if no store name matched
                folder = self._get_inbox()

        for part in parts:
            folder = folder.Folders.Item(part)
            if folder is None:
                raise RuntimeError(f"Cannot resolve subfolder '{part}' in path '{path}'")
        return folder

    def list_entry_ids_sorted_oldest(self, folder_path: str) -> list[str]:
        """
        Return a stable snapshot list of EntryIDs in the specified folder, sorted oldest -> newest.
        """
        self._ensure_connected()
        folder = self.resolve_folder(folder_path)
        items = folder.Items
        items.Sort("[ReceivedTime]", True)
        try:
            items.IncludeRecurrences = False
        except Exception:
            pass

        entry_ids: list[str] = []
        try:
            count = int(items.Count)
        except Exception:
            count = 0

        for i in range(1, count + 1):
            try:
                it = items.Item(i)
                message_class = str(getattr(it, "MessageClass", "") or "")
                if not message_class.lower().startswith("ipm.note"):
                    continue
                eid = str(getattr(it, "EntryID", "") or "")
                if eid:
                    entry_ids.append(eid)
            except Exception:
                continue
        return entry_ids

    def get_item_by_id(self, entry_id: str) -> Optional[EmailItem]:
        """
        Fetch the latest COM item snapshot by EntryID and wrap as EmailItem.
        Returns None if not found/not a MailItem or if the COM call hangs (timed out).
        To prevent the entire loop from hanging on a single COM call, the fetch runs
        in a short-lived daemon thread with a timeout.

        Important: Use a local Outlook.Application/Namespace within the worker thread
        instead of the instance stored on self, to avoid cross-thread COM apartment issues.
        """
        result: dict[str, Optional[EmailItem]] = {"item": None}

        def _worker():
            try:
                # Each thread needs its own COM init and its own Outlook objects
                pythoncom.CoInitialize()
                app = None
                ns = None
                try:
                    app = win32com.client.Dispatch("Outlook.Application")
                    ns = app.GetNamespace("MAPI")
                    # Optional ping to ensure session is alive
                    try:
                        _ = ns.GetDefaultFolder(6)
                    except Exception:
                        pass

                    it = ns.GetItemFromID(entry_id)
                    if it is None:
                        return
                    message_class = str(getattr(it, "MessageClass", "") or "")
                    if not message_class.lower().startswith("ipm.note"):
                        return

                    # Build fields defensively
                    try:
                        sender = str(getattr(it, "SenderEmailAddress", None) or "")
                    except Exception:
                        sender = None
                    try:
                        subject = str(getattr(it, "Subject", None) or "")
                    except Exception:
                        subject = None
                    try:
                        body = str(getattr(it, "Body", None) or "")
                    except Exception:
                        body = None
                    try:
                        html_body = str(getattr(it, "HTMLBody", None) or "")
                    except Exception:
                        html_body = None
                    try:
                        received_time = getattr(it, "ReceivedTime", None)
                    except Exception:
                        received_time = None

                    result["item"] = EmailItem(
                        entry_id=entry_id,
                        sender=sender,
                        received_time=received_time,
                        subject=subject,
                        body=body,
                        html_body=html_body,
                        raw_item=it,
                    )
                finally:
                    # Do NOT app.Quit(): that would close the user's Outlook.
                    try:
                        pythoncom.CoUninitialize()
                    except Exception:
                        pass
            except Exception:
                # Swallow inside worker; main thread interprets as None
                result["item"] = None

        t = threading.Thread(target=_worker, daemon=True)
        t.start()
        # Timeout (seconds): if COM blocks/hangs, we skip this item and continue the loop
        t.join(10.0)
        return result["item"]

    def iter_items_sorted_oldest(self, folder_path: str) -> Generator[EmailItem, None, None]:
        """
        Backwards-compatible generator using the snapshot list + get_item_by_id.
        """
        for eid in self.list_entry_ids_sorted_oldest(folder_path):
            item = self.get_item_by_id(eid)
            if item:
                yield item

    def move_item(self, item: EmailItem, dest_folder_path: str, *, sleep_after: float = DEFAULT_SLEEP_BETWEEN_MOVES_SEC) -> Optional[str]:
        """
        Move the underlying MailItem to the destination folder. Returns the new EntryID or None.
        Enhanced: Now includes debug prints for tracing movement and exceptions.
        """
        print(f"[DEBUG] move_item called: EntryID={getattr(item, 'entry_id', None)} to folder='{dest_folder_path}'")
        print("[DEBUG] move_item: using fresh COM session for move")
        try:
            # Fresh COM objects in this thread to avoid stale pointers
            try:
                pythoncom.CoInitialize()
            except Exception:
                pass
            app_local = None
            ns_local = None
            try:
                app_local = win32com.client.gencache.EnsureDispatch("Outlook.Application")
            except Exception:
                app_local = win32com.client.Dispatch("Outlook.Application")
            try:
                ns_local = getattr(app_local, "Session", None) or app_local.GetNamespace("MAPI")
                _ = ns_local.GetDefaultFolder(6)  # ping
            except Exception as ns_err:
                print(f"[ERROR] move_item: failed to acquire NameSpace in fresh session: {ns_err}")
                import traceback as _tb
                _tb.print_exc()
                return None

            dest_folder = self._resolve_folder_with_ns(ns_local, dest_folder_path)
            print(f"[DEBUG] Resolved dest_folder (fresh session): {dest_folder}")

            # Re-fetch the MailItem via the fresh NameSpace
            try:
                mail = ns_local.GetItemFromID(item.entry_id)
            except Exception as gx:
                print(f"[ERROR] GetItemFromID (fresh session) failed for EntryID={getattr(item,'entry_id',None)}: {gx}")
                import traceback as _tb
                _tb.print_exc()
                return None
            if mail is None:
                print(f"[ERROR] MailItem not found (fresh session) for EntryID={getattr(item,'entry_id',None)}")
                return None

            print(f"[DEBUG] Refetched MailItem (fresh session) for move: {mail}")
            moved = mail.Move(dest_folder)
            print(f"[DEBUG] Move executed: {moved}")
            # give Outlook a tiny moment to finish move/update EntryID
            time.sleep(max(0.0, sleep_after))
            entry_id_new = str(getattr(moved, "EntryID", None)) if moved is not None else None
            print(f"[DEBUG] move_item returning new EntryID: {entry_id_new}")
            return entry_id_new
        except Exception as ex:
            import traceback
            print(f"[ERROR] Exception in move_item for EntryID={getattr(item, 'entry_id', None)} to '{dest_folder_path}': {ex}")
            traceback.print_exc()
            return None
