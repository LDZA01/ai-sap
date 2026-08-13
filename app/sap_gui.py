from __future__ import annotations

import subprocess
import time
from dataclasses import dataclass
from pathlib import Path

from app.models import SapConfig


@dataclass(frozen=True)
class SapMessage:
    status: str
    message: str
    result: str = ""


class SapGuiClient:
    def __init__(self, config: SapConfig, log):
        self.config = config
        self.log = log
        self.application = None
        self.connection = None
        self.session = None

    def connect(self) -> None:
        self._start_sap_logon()
        self.dismiss_scripting_warning()
        try:
            import win32com.client
        except ImportError as exc:
            raise RuntimeError("pywin32 is required on Windows to control SAP GUI") from exc

        sap_gui_auto = self._get_sap_gui_auto(win32com.client)
        self.dismiss_scripting_warning()
        self.application = sap_gui_auto.GetScriptingEngine
        self.dismiss_scripting_warning()
        self.connection = self._open_connection()
        self.dismiss_scripting_warning()
        if self.connection is None:
            raise RuntimeError(f"Cannot open SAP connection: {self.config.connection_name}")
        time.sleep(2)
        self.session = self.connection.Children(0)
        self._login()
        self._handle_multi_logon()
        self._verify_login_success()
        self.session.findById("wnd[0]").maximize()

    def close(self) -> None:
        """Close the SAP connection and release scripting resources."""
        try:
            if self.session is not None:
                try:
                    self.session.findById("wnd[1]").close()
                except Exception:
                    pass
                try:
                    self.session.findById("wnd[0]").close()
                except Exception:
                    pass

            if self.connection is not None:
                self.connection.CloseConnection()
                self.log.info("SAP connection closed")
        except Exception as exc:
            self.log.warning("Could not close SAP connection cleanly: %s", exc)
        finally:
            self.connection = None
            self.session = None
            self.application = None

        self._ensure_sap_gui_process_closed()

    def _ensure_sap_gui_process_closed(self) -> None:
        try:
            subprocess.run(
                ["taskkill", "/F", "/IM", "sapgui.exe"],
                stdout=subprocess.DEVNULL,
                stderr=subprocess.DEVNULL,
                shell=False,
            )
        except Exception as exc:
            self.log.warning("Could not terminate sapgui.exe process: %s", exc)

    def _get_sap_gui_auto(self, win32_client):
        last_error: Exception | None = None
        for attempt in range(1, 11):
            try:
                return win32_client.GetObject("SAPGUI")
            except Exception as exc:
                last_error = exc
                self.log.warning("Waiting for SAP GUI scripting object. attempt=%s error=%s", attempt, exc)
                time.sleep(1)
                self.dismiss_scripting_warning()
        raise RuntimeError("Cannot attach to SAP GUI scripting object. Open SAP Logon and try again.") from last_error

    def _open_connection(self):
        last_error: Exception | None = None
        for attempt in range(1, 6):
            try:
                self.log.info("Opening SAP connection: %s", self.config.connection_name)
                return self.application.OpenConnection(self.config.connection_name, True)
            except Exception as exc:
                last_error = exc
                self.log.warning("Cannot open SAP connection yet. attempt=%s error=%s", attempt, exc)
                time.sleep(1)
                self.dismiss_scripting_warning()
        raise RuntimeError(f"Cannot open SAP connection: {self.config.connection_name}") from last_error

    def _start_sap_logon(self) -> None:
        sap_logon = Path(self.config.sap_logon_path)
        if not sap_logon.exists():
            raise RuntimeError(f"SAP Logon not found: {sap_logon}")
        if self._sap_logon_window_exists():
            self.log.info("SAP Logon is already open")
            return
        subprocess.Popen(
            [
                "powershell",
                "-NoProfile",
                "-Command",
                f"Start-Process -FilePath '{str(sap_logon)}' -WindowStyle Normal",
            ],
            shell=False,
        )
        time.sleep(5)

    def _sap_logon_window_exists(self) -> bool:
        try:
            import win32gui
        except Exception:
            return False

        found = False

        def enum_windows(hwnd, _):
            nonlocal found
            class_name = win32gui.GetClassName(hwnd)
            title = win32gui.GetWindowText(hwnd)
            if win32gui.IsWindowVisible(hwnd) and ("SAP" in title or "SAP" in class_name):
                found = True
                return False
            return True

        try:
            win32gui.EnumWindows(enum_windows, None)
        except Exception:
            return False
        return found

    def _login(self) -> None:
        session = self._session()
        session.findById("wnd[0]/usr/txtRSYST-MANDT").Text = self.config.client
        session.findById("wnd[0]/usr/txtRSYST-BNAME").Text = self.config.username
        session.findById("wnd[0]/usr/pwdRSYST-BCODE").Text = self.config.password
        session.findById("wnd[0]/usr/txtRSYST-LANGU").Text = self.config.language
        session.findById("wnd[0]").sendVKey(0)
        time.sleep(2)

    def _handle_multi_logon(self) -> None:
        session = self._session()
        try:
            popup = session.findById("wnd[1]")
        except Exception:
            return

        option = self.config.multi_logon_option
        radio_map = {
            "terminate_other_logons": "wnd[1]/usr/radMULTI_LOGON_OPT1",
            "continue_without_ending": "wnd[1]/usr/radMULTI_LOGON_OPT2",
            "cancel": "wnd[1]/usr/radMULTI_LOGON_OPT3",
        }
        radio_id = radio_map.get(option, radio_map["continue_without_ending"])
        try:
            popup.findById(radio_id).Select()
            popup.findById("tbar[0]/btn[0]").Press()
        except Exception as exc:
            self.log.warning("Could not handle multi-logon popup automatically: %s", exc)

    def _verify_login_success(self) -> None:
        session = self._session()

        # 1. Check if we are still stuck on the initial Login screen (RSYST-BNAME field exists)
        try:
            session.findById("wnd[0]/usr/txtRSYST-BNAME")
            bar = self.status_bar()
            msg = bar.message or bar.result or "Invalid credentials or login rejected"
            raise RuntimeError(f"SAP Login Failed: {msg}")
        except RuntimeError:
            raise
        except Exception:
            pass  # Expected: Username input is no longer present on screen

        # 2. Check if a modal popup (wnd[1]) is still open (e.g. New Password dialog, Error dialog)
        try:
            popup = session.findById("wnd[1]")
            popup_title = getattr(popup, "Text", "") or "Modal Dialog"
            bar = self.status_bar()
            msg = bar.message or f"Modal popup active ({popup_title})"
            raise RuntimeError(f"SAP Login Failed: {msg}")
        except RuntimeError:
            raise
        except Exception:
            pass  # Expected: No modal popup open

        # 3. Check status bar for Error / Abort messages
        bar = self.status_bar()
        if bar.status in {"E", "A"}:
            raise RuntimeError(f"SAP Login Failed: {bar.message or bar.result or 'Error on login screen'}")

        # 4. Ensure OK Code toolbar field exists (verifies we reached SAP Easy Access main screen)
        try:
            session.findById("wnd[0]/tbar[0]/okcd")
        except Exception as exc:
            raise RuntimeError("SAP Login Failed: Cannot access OK Code field (Not on SAP Easy Access screen)") from exc

    def go_transaction(self, tcode: str) -> None:
        self.dismiss_scripting_warning()
        session = self._session()
        session.findById("wnd[0]/tbar[0]/okcd").Text = f"/n{tcode}"
        session.findById("wnd[0]").sendVKey(0)
        self.dismiss_scripting_warning()
        time.sleep(1)

    def status_bar(self) -> SapMessage:
        self.dismiss_scripting_warning()
        session = self._session()
        bar = session.findById("wnd[0]/sbar")
        message_type = getattr(bar, "MessageType", "") or ""
        text = getattr(bar, "Text", "") or ""
        message_id = getattr(bar, "MessageId", "") or ""
        return SapMessage(status=message_type, message=text, result=message_id)

    def screenshot(self, path: Path) -> None:
        try:
            self.dismiss_scripting_warning()
            self._session().findById("wnd[0]").HardCopy(str(path), 2)
        except Exception as exc:
            self.log.warning("Could not save SAP screenshot: %s", exc)

    def dismiss_scripting_warning(self) -> None:
        try:
            import win32con
            import win32gui
        except Exception:
            return

        try:
            def enum_windows(hwnd, _):
                title = win32gui.GetWindowText(hwnd)
                if title != "SAP Logon":
                    return True

                child_texts: list[str] = []
                buttons: list[int] = []

                def enum_children(child_hwnd, __):
                    text = win32gui.GetWindowText(child_hwnd)
                    if text:
                        child_texts.append(text)
                    if text == "OK":
                        buttons.append(child_hwnd)
                    return True

                win32gui.EnumChildWindows(hwnd, enum_children, None)
                combined_text = " ".join(child_texts).lower()
                if "script is attempting to access sap gui" in combined_text and buttons:
                    self.log.info("Dismissing SAP GUI scripting warning")
                    win32gui.PostMessage(buttons[0], win32con.BM_CLICK, 0, 0)
                    time.sleep(0.5)
                return True

            win32gui.EnumWindows(enum_windows, None)
        except Exception as exc:
            self.log.warning("Could not inspect SAP scripting warning popup: %s", exc)

    def _session(self):
        if self.session is None:
            raise RuntimeError("SAP session is not connected")
        return self.session
