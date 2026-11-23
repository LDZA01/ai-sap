"""SAP GUI login and ownership checks for queued MIRO."""

from pathlib import Path
import re
import subprocess
import time

from app.sap_gui import SapGuiClient

MULTI_LOGON_TITLE = 'license information for multiple logons'
MULTI_LOGON_CONTINUE = 'wnd[1]/usr/radMULTI_LOGON_OPT2'
MULTI_LOGON_CANCEL = 'wnd[1]/usr/radMULTI_LOGON_OPT3'


def _session_identity(session):
    info = session.Info
    system_session_id = info.SystemSessionId.strip()
    session_number = info.SessionNumber
    if not system_session_id or type(session_number) is not int:
        return None
    return session.Id, system_session_id, session_number, info.SystemName, info.Client, info.User


class SapGuiMultipleLogonError(RuntimeError):
    """The new login requires manual review because another session is signed in."""


class SapGuiLoginError(RuntimeError):
    """The credentials or login screen did not allow the Worker to sign in."""

    def __init__(self, message, *, password_change_required=False):
        super().__init__(message)
        self.password_change_required = password_change_required


class MiroSapClient(SapGuiClient):
    def __init__(self, config, log, check, verify_target):
        super().__init__(config, log)
        self._authorization = check
        self._target_verifier = verify_target
        self._opened_session = None

    def connect(self) -> None:
        self._opened_session = None
        self._authorization()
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
        try:
            prior_connections = {connection.Id for connection in self.application.Connections}
        except Exception:
            raise RuntimeError('Cannot verify existing SAP connections') from None
        self._authorization()  # Final check immediately before opening the SAP connection.
        self.connection = self._open_connection()
        self.dismiss_scripting_warning()
        if self.connection is None:
            raise RuntimeError(f"Cannot open SAP connection: {self.config.connection_name}")
        time.sleep(2)
        self.session = self.connection.Children(0)
        # Fail closed before entering the SAP user or password; no default verifier.
        if self._target_verifier(self.session) is not True:
            raise RuntimeError('SAP target could not be independently verified')
        login_error = None
        try:
            self._login()
            if (popup := self.session.findById('wnd[1]', False)) is not None:
                known_popup = popup.Text.strip().casefold() == MULTI_LOGON_TITLE
                if known_popup:
                    self._confirm_multiple_logon_without_ending_sessions(popup)
                elif known_popup or self.session.findById(MULTI_LOGON_CANCEL, False) is not None:
                    raise SapGuiMultipleLogonError()
                else:
                    raise RuntimeError('SAP login dialog requires operator review')
            self._verify_login_success()
            # The pre-login SystemName and requested client guard the login
            # boundary; re-check the authenticated SAP session before exposing it.
            if self._target_verifier(self.session) is not True:
                raise RuntimeError('SAP target could not be independently verified')
        except SapGuiMultipleLogonError:
            login_error = SapGuiMultipleLogonError('SAP login paused because another session is signed in')
        except Exception:
            login_error = SapGuiLoginError('SAP login failed; operator review required',
                                           password_change_required=self._password_change_required())
        if login_error is not None:
            # Raise outside the handler so even __context__ cannot retain a COM error
            # that might contain credential material.
            raise login_error
        self.session.findById("wnd[0]").maximize()
        self._record_opened_session(prior_connections)

    def _record_opened_session(self, prior_connections):
        """Tie the new login to one session on the connection returned by OpenConnection."""
        try:
            connection_id = self.connection.Id
            if (connection_id in prior_connections
                    or not re.fullmatch(r'/app/con\[\d+\]', connection_id)):
                return
            identity = _session_identity(self.session)
            if (identity is not None and identity[-1]
                    and re.fullmatch(re.escape(connection_id) + r'/ses\[\d+\]', identity[0])):
                self._opened_session = (connection_id, identity)
        except Exception:
            self.log.warning('Could not verify a newly opened SAP session for batch cleanup')

    def close_opened_session(self) -> bool:
        """Close the single session tracked by connect, leaving any other SAP sessions alone."""
        if self._opened_session is None:
            return False
        connection_id, identity = self._opened_session
        session_id = identity[0]
        try:
            if self._authorization() is False:
                return False
            if (self.connection.Id != connection_id or _session_identity(self.session) != identity
                    or self.session.Busy not in (False, 0) or self.session.FindById('wnd[1]', False) is not None):
                return False
            live = self.application.FindById(session_id, False)
            if live is None or _session_identity(live) != identity or self._target_verifier(live) is not True:
                return False
            self.connection.CloseSession(session_id)
            deadline = time.monotonic() + 5
            while time.monotonic() < deadline:
                if self.application.FindById(session_id, False) is None:
                    self.session = self.connection = self.application = None
                    self._opened_session = None
                    return True
                time.sleep(0.1)
        except Exception as exc:
            self.log.warning('Could not confirm SAP batch session closure (%s)', type(exc).__name__)
        return False

    def close(self) -> None:
        """Release local references without closing an unverified SAP session."""
        try:
            if self.session is not None or self.connection is not None:
                self.log.warning("SAP session ownership is unverified; session was left open for operator review")
        finally:
            self.connection = None
            self.session = None
            self.application = None
            self._opened_session = None

    def _start_sap_logon(self) -> None:
        sap_logon = Path(self.config.sap_logon_path)
        if not sap_logon.exists():
            raise RuntimeError(f"SAP Logon not found: {sap_logon}")
        if self._sap_logon_window_exists(sap_logon.resolve()):
            self.log.info("SAP Logon is already open")
            return
        # Launch the configured executable directly. Avoid constructing a
        # PowerShell command from a filesystem path.
        subprocess.Popen([str(sap_logon)], shell=False)
        time.sleep(5)

    @staticmethod
    def _sap_logon_window_exists(sap_logon: Path) -> bool:
        try:
            import pywintypes
            import win32api
            import win32con
            import win32gui
            import win32process
        except ImportError:
            return False

        found = False
        inspected_pids = set()

        def enum_windows(hwnd, _):
            nonlocal found
            try:
                if not win32gui.IsWindowVisible(hwnd):
                    return True
                _, pid = win32process.GetWindowThreadProcessId(hwnd)
                if pid in inspected_pids:
                    return True
                inspected_pids.add(pid)
                process = win32api.OpenProcess(win32con.PROCESS_QUERY_LIMITED_INFORMATION, False, pid)
                try:
                    image = Path(win32process.GetModuleFileNameEx(process, 0))
                    found = image == sap_logon
                finally:
                    process.Close()
            except (OSError, pywintypes.error):
                # An inaccessible or vanished window does not prove SAP Logon is open.
                return True
            return not found

        try:
            win32gui.EnumWindows(enum_windows, None)
        except Exception:
            return False
        return found

    def _confirm_multiple_logon_without_ending_sessions(self, popup) -> None:
        session = self._session()
        middle = session.findById(MULTI_LOGON_CONTINUE, False)
        confirm = session.findById('wnd[1]/tbar[0]/btn[0]', False)
        if (popup.Type != 'GuiModalWindow' or middle is None or middle.Type != 'GuiRadioButton'
                or confirm is None or confirm.Type != 'GuiButton'):
            raise SapGuiMultipleLogonError()
        self._authorization()
        if self._target_verifier(session) is not True:
            raise SapGuiMultipleLogonError()
        middle.Select()
        if middle.Selected not in (True, 1):
            raise SapGuiMultipleLogonError()
        self._authorization()
        confirm.Press()

    def _password_change_required(self):
        try:
            popup = self.session.findById('wnd[1]', False)
            title = popup.Text.strip().casefold() if popup is not None else ''
            if title in {'new password', 'change password', 'password expired'}:
                return True
            message = self.status_bar().message.casefold()
            return bool(re.search(r'\bpassword\b.*\b(?:expired|change|changed)\b|\bchange\b.*\bpassword\b', message))
        except Exception:
            return False
