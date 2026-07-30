"""UI-automation driver for the AMSA 5.1 desktop application (Win32/MFC).

AMSA 5.1 is a GUI-only legacy application, driven through :mod:`pywinauto` (``win32``
backend). The public entry point is :func:`run_analysis`, which performs the full
documented sequence:

    launch (clean slate) -> dismiss "Precondition failed" -> File>New -> add the four EFF
    files with TestSetup 1,1,2,2 -> set analysis options -> Start -> exclude tests ->
    Remove chips / info dialogs -> read the results grid -> mark Scatter+Probability plots
    for GrR >= threshold (self-calibrated, verified) -> set Setup Information descriptions
    -> Results>Write HTML-Report -> close AMSA.

Every selector comes from :mod:`config` so the automation can be re-calibrated via
``BEAR_*`` environment variables without editing code. Only the proven, active marking
path (coordinate right-click + runtime row self-calibration + verify/converge) is kept;
the prototype's dead keyboard-marking and single-pass branches were removed.
"""
from __future__ import annotations

import logging
import os
import re
import subprocess
import time
from contextlib import contextmanager
from dataclasses import dataclass, field
from pathlib import Path
from typing import Callable

from . import config
from .folders import FolderValidation

log = logging.getLogger(__name__)


class AmsaError(RuntimeError):
    """Raised when AMSA 5.1 cannot be driven as expected."""


@dataclass
class AmsaResult:
    """Outcome of a full AMSA run."""

    folder: Path
    html_path: Path | None = None
    graphs_dir: Path | None = None
    grid_headers: list[str] = field(default_factory=list)
    grid_rows: list[list[str]] = field(default_factory=list)
    marked_tests: list[int] = field(default_factory=list)
    unmarked_tests: list[int] = field(default_factory=list)
    timings: dict[str, float] = field(default_factory=dict)


@contextmanager
def _phase(name: str, timings: dict[str, float] | None = None,
           on_start: Callable[[str], None] | None = None):
    """Log the wall-clock duration of a run phase (and record it in ``timings``).

    Emitting a start/finish log with elapsed seconds turns the silent GUI drive into
    visible progress and pinpoints the slowest step.
    """
    log.info("[phase] %s ...", name)
    if on_start is not None:
        on_start(name)
    start = time.monotonic()
    try:
        yield
    finally:
        elapsed = time.monotonic() - start
        if timings is not None:
            timings[name] = round(elapsed, 1)
        log.info("[phase] %s done in %.1fs", name, elapsed)


# --------------------------------------------------------------------- plumbing
def _pywinauto():
    try:
        import pywinauto  # noqa: WPS433
        from pywinauto import Application, findwindows, keyboard, mouse  # noqa: WPS433
    except ImportError as exc:  # pragma: no cover
        raise AmsaError("pywinauto is not installed. Run: pip install pywinauto") from exc
    return pywinauto, Application, findwindows, keyboard, mouse


def _send_keys(keystrokes: str) -> None:
    from pywinauto.keyboard import send_keys  # noqa: WPS433

    send_keys(keystrokes)


# ------------------------------------------------------------- DPI / display scaling
_DPI_AWARENESS_SET = False


def _set_dpi_awareness() -> None:
    """Make this process Per-Monitor-DPI-Aware (v2) so pywinauto rectangles and mouse
    clicks share ONE physical-pixel space on every monitor, whatever its display scaling.

    Without this a DPI-unaware process sees virtualized coordinates, so calibrated grid
    clicks land off-target on a second monitor with different scaling (the classic
    "works on the laptop, not on the external monitor" bug). Idempotent, best-effort.
    """
    global _DPI_AWARENESS_SET
    if _DPI_AWARENESS_SET or not config.SET_DPI_AWARE:
        return
    import ctypes  # noqa: WPS433

    for ctx in (-4, -3):  # Win10 1703+: PER_MONITOR_AWARE_V2, then PER_MONITOR.
        try:
            if ctypes.windll.user32.SetProcessDpiAwarenessContext(ctypes.c_void_p(ctx)):
                _DPI_AWARENESS_SET = True
                log.info("DPI awareness set: Per-Monitor-Aware context %d", ctx)
                return
        except Exception:  # noqa: BLE001
            pass
    try:  # Win8.1+: PROCESS_PER_MONITOR_DPI_AWARE.
        ctypes.windll.shcore.SetProcessDpiAwareness(2)
        _DPI_AWARENESS_SET = True
        return
    except Exception:  # noqa: BLE001
        pass
    try:  # Vista+: system-DPI aware (still better than fully virtualized).
        ctypes.windll.user32.SetProcessDPIAware()
        _DPI_AWARENESS_SET = True
    except Exception:  # noqa: BLE001
        log.debug("Could not set DPI awareness (already set by manifest?)")


def _window_dpi(win) -> int:
    """Return the DPI of the monitor hosting ``win`` (96 = 100%; 96 on failure)."""
    import ctypes  # noqa: WPS433

    try:
        hwnd = int(win.handle)
    except Exception:  # noqa: BLE001
        return 96
    try:  # Win10 1607+.
        dpi = int(ctypes.windll.user32.GetDpiForWindow(hwnd))
        if dpi > 0:
            return dpi
    except Exception:  # noqa: BLE001
        pass
    try:  # Win8.1+ per-monitor DPI.
        hmon = ctypes.windll.user32.MonitorFromWindow(hwnd, 2)  # NEAREST
        dx, dy = ctypes.c_uint(0), ctypes.c_uint(0)
        if (ctypes.windll.shcore.GetDpiForMonitor(hmon, 0, ctypes.byref(dx),
                                                  ctypes.byref(dy)) == 0 and dx.value > 0):
            return int(dx.value)
    except Exception:  # noqa: BLE001
        pass
    return 96


def _mark_scale(win) -> float:
    """Physical-pixel scale for the calibrated grid offsets on ``win``'s monitor.

    Factor = ``monitor DPI / CALIB_DPI`` (both 96 => 1.0 => no change on the calibration
    monitor), clamped so a mis-detected DPI can never fling clicks off-screen.
    """
    calib = config.CALIB_DPI or 96.0
    dpi = _window_dpi(win)
    scale = dpi / calib if config.DPI_SCALE_MARKS else 1.0
    scale = max(config.DPI_SCALE_MIN, min(config.DPI_SCALE_MAX, scale))
    log.info("[marks] monitor DPI=%d, calib DPI=%.0f, offset scale=%.3f", dpi, calib, scale)
    return scale


# Establish DPI awareness at import (before any window is measured/clicked).
_set_dpi_awareness()


# -------------------------------------------------------------------- clipboard I/O
def _empty_clipboard() -> None:
    """Best-effort clear of the Windows clipboard so a stale value is never re-read."""
    try:
        import win32clipboard  # noqa: WPS433
    except ImportError:
        return
    try:
        win32clipboard.OpenClipboard()
        win32clipboard.EmptyClipboard()
    except Exception:  # noqa: BLE001
        pass
    finally:
        try:
            win32clipboard.CloseClipboard()
        except Exception:  # noqa: BLE001
            pass


def _read_clipboard_text(retries: int = 8, delay: float = 0.2) -> str:
    """Read text from the Windows clipboard robustly.

    Opens the clipboard directly, retries while empty/locked, and falls back from
    ``CF_UNICODETEXT`` to ``CF_TEXT`` so a slow or ANSI-only copy is not mistaken for a
    hard failure (avoids pywinauto's "That format is not available"). Returns ``""`` only
    if nothing text-like ever appears.
    """
    try:
        import win32clipboard  # noqa: WPS433
    except ImportError:  # pragma: no cover
        from pywinauto import clipboard  # noqa: WPS433

        for _ in range(retries):
            try:
                data = clipboard.GetData() or ""
            except Exception:  # noqa: BLE001
                data = ""
            if data:
                return data
            time.sleep(delay)
        return ""

    last_exc: Exception | None = None
    for _ in range(retries):
        opened = False
        try:
            win32clipboard.OpenClipboard()
            opened = True
            for fmt in (win32clipboard.CF_UNICODETEXT, win32clipboard.CF_TEXT):
                if win32clipboard.IsClipboardFormatAvailable(fmt):
                    data = win32clipboard.GetClipboardData(fmt)
                    if isinstance(data, bytes):
                        data = data.decode("mbcs", errors="replace")
                    if data:
                        return data
        except Exception as exc:  # noqa: BLE001
            last_exc = exc
        finally:
            if opened:
                try:
                    win32clipboard.CloseClipboard()
                except Exception:  # noqa: BLE001
                    pass
        time.sleep(delay)
    if last_exc is not None:
        log.debug("Clipboard read failed after %d retries: %s", retries, last_exc)
    return ""


def _copy_then_read(copy_fn, *, attempts: int = 4, delay: float = 0.3) -> str:
    """Empty the clipboard, run ``copy_fn`` (which issues Ctrl+C), then read it.

    Retries the whole copy+read cycle so a copy that has not yet landed is re-issued
    rather than raising on the first miss.
    """
    text = ""
    for _ in range(attempts):
        _empty_clipboard()
        copy_fn()
        text = _read_clipboard_text()
        if text.strip():
            return text
        time.sleep(delay)
    return text


# --------------------------------------------------------------- process lifecycle
def _process_running() -> bool:
    try:
        out = subprocess.run(
            ["tasklist", "/FI", f"IMAGENAME eq {config.AMSA_PROCESS_NAME}", "/NH"],
            capture_output=True, text=True, timeout=10,
        )
        return config.AMSA_PROCESS_NAME.lower() in out.stdout.lower()
    except Exception as exc:  # noqa: BLE001
        log.debug("tasklist check failed: %s", exc)
        return False


def kill_stale_amsa(wait: float = 1.0) -> None:
    """Force-terminate every AMSA (``GageAnalysis.exe``) process for a clean slate.

    A prior run that crashed leaves AMSA alive but broken; because the driver reuses any
    running instance, that stale process would be driven next and fail non-obviously.
    Killing first guarantees a fresh instance; killing after a run/timeout ensures nothing
    lingers. Safe to call when nothing is running.
    """
    if not _process_running():
        return
    log.info("Terminating stale %s instance(s)", config.AMSA_PROCESS_NAME)
    try:
        subprocess.run(["taskkill", "/F", "/IM", config.AMSA_PROCESS_NAME, "/T"],
                       capture_output=True, text=True, timeout=15)
    except Exception as exc:  # noqa: BLE001
        log.debug("taskkill failed: %s", exc)
    deadline = time.monotonic() + max(wait, 0.0) + 5.0
    while time.monotonic() < deadline:
        if not _process_running():
            break
        time.sleep(0.3)


def _find_main(findwindows):
    """Return the AMSA MFC main-frame element, or ``None`` while it is not up yet.

    Only ever accept a top-level window whose class starts with the MFC frame prefix
    ('Afx'); the same "AMSA" title is shared by the '#32770' precondition popup and a File
    Explorer 'CabinetWClass' window, which must never be mistaken for the main window.
    """
    try:
        elems = findwindows.find_elements(
            title_re=config.MAIN_WINDOW_TITLE_RE, backend=config.UI_BACKEND
        )
    except Exception:  # noqa: BLE001
        return None
    prefix = config.MAIN_WINDOW_CLASS_PREFIX
    frames = [e for e in elems if (getattr(e, "class_name", "") or "").startswith(prefix)]
    return frames[0] if frames else None


def _connect_or_start(Application, findwindows):
    """Return ``(app, win)`` for AMSA, launching it via the .lnk only if not running."""
    elem = _find_main(findwindows)
    if elem is None and not _process_running():
        if not config.AMSA_LNK.exists():
            raise AmsaError(f"AMSA shortcut not found: {config.AMSA_LNK}")
        log.info("Launching AMSA 5.1 via %s", config.AMSA_LNK)
        os.startfile(str(config.AMSA_LNK))  # noqa: S606 - trusted local shortcut

    deadline = time.monotonic() + config.APP_START_TIMEOUT
    while time.monotonic() < deadline:
        elem = _find_main(findwindows)
        if elem is not None:
            app = Application(backend=config.UI_BACKEND).connect(process=elem.process_id)
            win = app.window(handle=elem.handle)
            try:
                win.wait("exists visible ready", timeout=config.WINDOW_TIMEOUT)
            except Exception:  # noqa: BLE001
                pass
            time.sleep(config.SHORT_PAUSE)
            return app, win
        time.sleep(0.8)
    raise AmsaError(
        f"AMSA main window (title~={config.MAIN_WINDOW_TITLE_RE!r}) did not appear within "
        f"{config.APP_START_TIMEOUT:.0f}s. Calibrate BEAR_MAIN_WINDOW_TITLE_RE."
    )


# ------------------------------------------------------------- generic UI helpers
def _first_existing(*specs):
    for spec in specs:
        try:
            if spec is not None and spec.exists(timeout=1):
                return spec
        except Exception:  # noqa: BLE001
            continue
    return None


def _click(spec) -> None:
    spec.click_input()
    time.sleep(config.SHORT_PAUSE)


def _find_dialog(app, title_re: str, timeout: float | None = None):
    """Return a top-level dialog window matching ``title_re`` (or ``None``)."""
    timeout = config.DIALOG_TIMEOUT if timeout is None else timeout
    dlg = app.window(title_re=title_re)
    try:
        dlg.wait("exists visible ready", timeout=timeout)
        return dlg
    except Exception:  # noqa: BLE001
        return None


def _click_button(container, *titles) -> bool:
    """Click the first button whose title matches one of ``titles`` (regex allowed)."""
    for title in titles:
        btn = _first_existing(
            container.child_window(title=title, control_type="Button"),
            container.child_window(title_re=title, control_type="Button"),
            container.child_window(best_match=title),
        )
        if btn is not None:
            _click(btn)
            return True
    return False


def _click_id(container, ctrl_id: int) -> bool:
    """Click a Button by its native control id (more reliable than title text)."""
    try:
        btn = container.child_window(control_id=ctrl_id, class_name="Button")
        if btn.exists(timeout=2):
            btn.click_input()
            time.sleep(config.SHORT_PAUSE)
            return True
    except Exception:  # noqa: BLE001
        pass
    return False


def _set_check_by_id(container, ctrl_id: int, enable: bool = True) -> None:
    """Ensure a radio/checkbox Button (by control id) is in the desired checked state."""
    try:
        btn = container.child_window(control_id=ctrl_id, class_name="Button")
        if not btn.exists(timeout=2):
            log.warning("Option id %s not found in Setup Dialog.", ctrl_id)
            return
        try:
            checked = btn.get_check_state() == 1
        except Exception:  # noqa: BLE001
            checked = None
        if checked is None or checked != enable:
            btn.click_input()
            time.sleep(0.2)
    except Exception as exc:  # noqa: BLE001
        log.warning("Could not set option id %s: %s", ctrl_id, exc)


def _amsa_message_dialogs(app):
    """Return WindowSpecifications for every ``#32770`` message box of the AMSA process."""
    from pywinauto import findwindows  # noqa: WPS433

    try:
        pid = app.process
    except Exception:  # noqa: BLE001
        pid = None
    out = []
    try:
        for elem in findwindows.find_elements(class_name=config.DIALOG_CLASS,
                                               backend=config.UI_BACKEND):
            if pid is None or elem.process_id == pid:
                out.append(app.window(handle=elem.handle))
    except Exception as exc:  # noqa: BLE001
        log.debug("message-dialog scan failed: %s", exc)
    return out


def _dialog_body_text(dlg) -> str:
    """Concatenate the Static-control texts of a message dialog."""
    parts: list[str] = []
    try:
        for c in dlg.children(class_name="Static"):
            try:
                txt = c.window_text()
                if txt:
                    parts.append(txt)
            except Exception:  # noqa: BLE001
                continue
    except Exception:  # noqa: BLE001
        pass
    return "\n".join(parts)


def _dismiss_precondition(app) -> None:
    """If the startup 'Precondition failed' popup is present, click Yes.

    The popup is a ``#32770`` whose title is just "AMSA"; the "Precondition failed:" text
    lives in a Static child, so it is matched on body text. It is modal, so it must be
    cleared before any menu works.
    """
    deadline = time.monotonic() + 10.0
    while time.monotonic() < deadline:
        for dlg in _amsa_message_dialogs(app):
            body = _dialog_body_text(dlg).lower()
            if config.PRECONDITION_BODY_MATCH.lower() in body:
                if not _click_button(dlg, config.PRECONDITION_YES_TITLE, "Yes", "&Yes"):
                    try:
                        dlg.child_window(control_id=6, class_name="Button").click_input()
                    except Exception:  # noqa: BLE001
                        log.warning("Precondition popup: no Yes button matched.")
                time.sleep(config.SHORT_PAUSE)
                return
        time.sleep(0.5)


def _menu_select(win, path: str) -> None:
    """Select a native MFC menu path like 'File->New', retrying transient failures.

    Waits for the main window to leave the disabled state it briefly enters while AMSA
    creates its working directory after the precondition popup is answered.
    """
    ready = time.monotonic() + 20.0
    while time.monotonic() < ready:
        try:
            if win.is_enabled():
                break
        except Exception:  # noqa: BLE001
            pass
        time.sleep(0.4)
    last: Exception | None = None
    for _ in range(6):
        try:
            try:
                win.set_focus()
            except Exception:  # noqa: BLE001
                pass
            win.menu_select(path)
            time.sleep(config.SHORT_PAUSE)
            return
        except Exception as exc:  # noqa: BLE001
            last = exc
            time.sleep(0.6)
    raise AmsaError(f"Menu path {path!r} could not be selected: {last}")


# --------------------------------------------------------------- Setup Dialog flow
def _set_edit(spec, value: str) -> None:
    spec.set_focus()
    try:
        spec.set_edit_text(value)
    except Exception:  # noqa: BLE001
        spec.type_keys("^a{BACKSPACE}", set_foreground=True)
        spec.type_keys(value, with_spaces=True, set_foreground=True)
    time.sleep(config.SHORT_PAUSE)


def _add_one_file(app, setup_dlg, eff_path: Path, testsetup: int) -> None:
    """Add a single EFF file via Add File -> Choose Data File -> Add file (TestSetup)."""
    if not (_click_id(setup_dlg, config.BTN_ADD_FILE_ID)
            or _click_button(setup_dlg, config.BTN_ADD_FILE)):
        raise AmsaError("'Add File' button not found in the Setup Dialog.")

    choose = _find_dialog(app, config.CHOOSE_FILE_TITLE_RE)
    if choose is None:
        raise AmsaError("'Choose Data File' dialog did not appear after Add File.")
    name_edit = _first_existing(
        choose.child_window(control_id=config.FILE_NAME_EDIT_ID, class_name="Edit"),
        choose.child_window(class_name="Edit"),
        choose.child_window(control_type="Edit"),
    )
    if name_edit is None:
        raise AmsaError("File name edit not found in 'Choose Data File'.")
    _set_edit(name_edit, str(eff_path))
    name_edit.type_keys("{ENTER}", set_foreground=True)
    time.sleep(config.SHORT_PAUSE)

    add_dlg = _find_dialog(app, config.ADD_FILE_DIALOG_TITLE_RE)
    if add_dlg is None:
        raise AmsaError("'Add File' (TestSetup) dialog did not appear.")
    ts_edit = _first_existing(
        add_dlg.child_window(control_id=config.TESTSETUP_EDIT_ID, class_name="Edit"),
    )
    if ts_edit is None:
        raise AmsaError(
            f"TestSetup edit (id {config.TESTSETUP_EDIT_ID}) not found in 'Add File' dialog."
        )
    _set_edit(ts_edit, str(testsetup))
    if not (_click_id(add_dlg, config.ADD_FILE_OK_ID)
            or _click_button(add_dlg, config.BTN_OK, "OK")):
        raise AmsaError("OK button not found in the 'Add File' dialog.")
    time.sleep(config.SHORT_PAUSE)


def _configure_options(setup_dlg) -> None:
    """Enable the five required analysis options using their calibrated control IDs."""
    _set_check_by_id(setup_dlg, config.OPT_TEST_ID_ID, True)
    _set_check_by_id(setup_dlg, config.OPT_DEVICE_ID_ID, True)
    _set_check_by_id(setup_dlg, config.OPT_UNIT_NO_RESCALING_ID, True)
    _set_check_by_id(setup_dlg, config.OPT_UNIT_DBLOG_ID, True)
    _set_check_by_id(setup_dlg, config.OPT_COORD_OVERRIDE_ID, True)


# ----------------------------------------------------------- Exclusion of Tests
def _exclusion_test_order(grid) -> list[int]:
    """Return the Test Nr values of the exclusion grid in display (row) order.

    The GXWND grid copies its visible text columns to the clipboard, one tab-separated
    line per row, in Nr order with no header; the first token is the Test Nr. NOTE:
    ``Ctrl+A`` on this Stingray grid only selects the focused cell, so ``Ctrl+Shift+End``
    is used to select the whole populated range.
    """
    grid.set_focus()
    time.sleep(0.2)

    def _copy() -> None:
        _send_keys("^{HOME}")
        time.sleep(0.1)
        _send_keys("^+{END}")
        time.sleep(0.2)
        _send_keys("^c")
        time.sleep(0.2)

    raw = _copy_then_read(_copy)
    order: list[int] = []
    for line in raw.replace("\r\n", "\n").split("\n"):
        token = line.split("\t")[0].strip() if line.strip() else ""
        digits = re.sub(r"\D", "", token)
        if digits:
            order.append(int(digits))
    return order


def _handle_exclusion(app, exclude_nrs: list[int]) -> None:
    """Tick the 'Exclude Test' checkbox for every listed Test Nr that is present.

    Driven by keyboard: the grid always starts with every checkbox clear, so ``Space`` on
    a checkbox cell ticks it. From the top-left cell, Right-arrow to the 'Exclude Test'
    column, then for each target Down-arrow to its row and press Space.
    """
    dlg = _find_dialog(app, config.EXCLUSION_DIALOG_TITLE_RE)
    if dlg is None:
        log.info("No 'Exclusion of Tests' dialog appeared; skipping.")
        return
    grid = dlg.child_window(control_id=config.EXCLUSION_GRID_ID,
                            class_name=config.EXCLUSION_GRID_CLASS).wrapper_object()

    order = _exclusion_test_order(grid)
    row_of = {nr: i for i, nr in enumerate(order)}
    targets = sorted(row_of[nr] for nr in set(exclude_nrs) if nr in row_of)
    log.info("Exclusion: %d of %d requested tests present in grid.",
             len(targets), len(set(exclude_nrs)))

    grid.set_focus()
    time.sleep(0.2)
    _send_keys("^{HOME}")
    time.sleep(0.15)
    _send_keys("{RIGHT %d}" % config.EXCLUDE_COL_RIGHT_COUNT)
    time.sleep(0.15)
    current = 0
    for row_index in targets:
        delta = row_index - current
        if delta > 0:
            _send_keys("{DOWN %d}" % delta)
            time.sleep(0.05)
        _send_keys("{SPACE}")
        time.sleep(0.05)
        current = row_index

    if not _click_id(dlg, config.BTN_CONTINUE_ID):
        _click_button(dlg, config.BTN_CONTINUE, "Continue", "OK")


def _handle_remove_chips(app) -> None:
    dlg = _find_dialog(app, config.REMOVE_CHIPS_TITLE_RE, timeout=15.0)
    if dlg is not None and not _click_id(dlg, config.REMOVE_CHIPS_CONTINUE_ID):
        _click_button(dlg, config.BTN_CONTINUE, "Continue", "OK")


def _handle_info_ok(app) -> None:
    dlg = _find_dialog(app, config.AMSA_INFO_TITLE_RE, timeout=15.0)
    if dlg is not None:
        _click_button(dlg, config.BTN_OK, "OK")


# ------------------------------------------------------- results view + plot marks
def _area(rect) -> int:
    return rect.width() * rect.height()


def _find_results_view(win):
    """Return the largest AfxFrameOrView70 results view wrapper."""
    views = list(win.descendants(class_name=config.RESULTS_VIEW_CLASS))
    if not views:
        raise AmsaError("Results view (AfxFrameOrView70) not found.")
    return max(views, key=lambda v: _area(v.rectangle()))


def _results_view_handles(win) -> set[int]:
    handles: set[int] = set()
    for ctrl in win.descendants(class_name=config.RESULTS_VIEW_CLASS):
        try:
            handles.add(ctrl.handle)
        except Exception:  # noqa: BLE001
            pass
    return handles


def _read_results_rows(view) -> list[list[str]]:
    """Copy every results row to the clipboard (TSV, no header) and split into fields."""
    view.set_focus()
    view.click_input(coords=(60, 40))
    time.sleep(0.15)

    def _copy() -> None:
        _send_keys("^{HOME}")
        time.sleep(0.15)
        _send_keys("^+{END}")
        time.sleep(0.15)
        _send_keys("^c")
        time.sleep(0.2)

    raw = _copy_then_read(_copy)
    if not raw.strip():
        raise AmsaError(
            "Could not read the results view: the clipboard stayed empty after Ctrl+C."
        )
    return [ln.split("\t") for ln in raw.replace("\r\n", "\n").split("\n") if ln.strip()]


def _parse_test_nr(field_value: str) -> int:
    try:
        return int(re.sub(r"\D", "", field_value) or "-1")
    except ValueError:
        return -1


def _parse_grr(field_value: str) -> float:
    try:
        return float(re.sub(r"[^0-9.\-]", "", field_value) or "nan")
    except ValueError:
        return float("nan")


def _read_graphs_state(view) -> dict[int, tuple[int, float, bool, bool]]:
    """Read the sorted results grid -> ``pos -> (test_nr, grr, has_S, has_P)``.

    ``pos`` is the display row index (0 = top), stable because the view stays GrR-sorted,
    so it is a reliable click target.
    """
    rows = _read_results_rows(view)
    ti, gi, gri = (config.RESULTS_FIELD_TESTNR, config.RESULTS_FIELD_GRAPHS,
                   config.RESULTS_FIELD_GRR)
    state: dict[int, tuple[int, float, bool, bool]] = {}
    for pos, row in enumerate(rows):
        if len(row) <= gri:
            continue
        test_nr = _parse_test_nr(row[ti])
        grr = _parse_grr(row[gri])
        if test_nr < 0 or grr != grr:  # skip invalid / NaN
            continue
        graphs = row[gi] if len(row) > gi else ""
        state[pos] = (test_nr, grr, config.GRAPHS_SCATTER_TOKEN in graphs,
                      config.GRAPHS_PROB_TOKEN in graphs)
    return state


def _reread_graphs_state(view, prev_len: int) -> dict[int, tuple[int, float, bool, bool]]:
    """Re-read the grid after a marking pass, resilient to transient failures.

    A right-click/menu step can leave a menu open or the grid unfocused, so a plain read
    may come back empty/truncated. This dismisses any lingering menu (Esc), re-focuses the
    grid, and retries until the read returns roughly as many rows as before.
    """
    best: dict[int, tuple[int, float, bool, bool]] = {}
    for attempt in range(3):
        try:
            view.set_focus()
        except Exception:  # noqa: BLE001
            pass
        _send_keys("{ESC}")
        time.sleep(0.2)
        state = _read_graphs_state(view)
        if len(state) > len(best):
            best = state
        if len(state) >= max(1, prev_len):
            return state
        log.warning("[marks] re-read got %d/%d rows (attempt %d); retrying",
                    len(state), prev_len, attempt + 1)
        time.sleep(0.3)
    return best


def _desired_marks(state: dict[int, tuple[int, float, bool, bool]],
                   excluded: set[int]) -> dict[int, bool | None]:
    """Map ``pos -> desired mark state``: True = enable S+P (GrR>=threshold, not excluded),
    False = disable S+P (GrR<threshold), None = leave untouched (excluded test)."""
    desired: dict[int, bool | None] = {}
    for pos, (test_nr, grr, _hs, _hp) in state.items():
        if test_nr in excluded:
            desired[pos] = None
        elif grr >= config.GRR_PLOT_THRESHOLD:
            desired[pos] = True
        else:
            desired[pos] = False
    return desired


def _sort_and_isolate_grr_view(app, win):
    """Sort results by GrR (opens a new MDI child), maximize it, close the others.

    Sorting is descending, so every GrR>=threshold row clusters at the top and is visible
    without scrolling. Returns the isolated, maximized sorted view.
    """
    before = _results_view_handles(win)
    _menu_select(win, f"{config.MENU_RESULTS}->{config.MENU_RESULTS_SORT_GRR}")
    time.sleep(1.0)
    new = _results_view_handles(win) - before
    handle = next(iter(new)) if new else None
    if handle is None:
        return _find_results_view(win)
    sorted_view = app.window(handle=handle).wrapper_object()
    try:
        sorted_view.parent().maximize()  # merge the MDI child into the main frame
        time.sleep(0.8)
    except Exception as exc:  # noqa: BLE001
        log.warning("Could not maximize the sorted results frame: %s", exc)
    for ctrl in win.descendants(class_name=config.RESULTS_VIEW_CLASS):
        try:
            if ctrl.handle != handle:
                ctrl.parent().close()
        except Exception:  # noqa: BLE001
            pass
    time.sleep(0.5)
    return app.window(handle=handle).wrapper_object()


def _collapse_selection(view, mouse, scale: float) -> None:
    """Reset scroll to top-left and collapse any multi-row selection to a single row.

    After ``_read_results_rows`` the whole table is highlighted; invoking a "Mark" menu
    item on a multi-row selection applies it to EVERY highlighted row. A single left-click
    plus ``Ctrl+Home`` leaves exactly one row selected.
    """
    view.set_focus()
    _send_keys("^{HOME}")
    time.sleep(0.3)
    rect = view.rectangle()
    mouse.click(button="left",
                coords=(rect.left + int(config.RESULTS_GRAPHS_X_OFF * scale),
                        rect.top + int(config.RESULTS_ROW0_Y_OFF * scale)))
    time.sleep(0.2)


def _right_click_mark_abs(view, mouse, scale: float, y_abs: float, downs: int) -> None:
    """Right-click the Graphs column at absolute screen-Y ``y_abs`` and invoke a Mark
    toggle (Down x ``downs`` then Enter -- sent separately, as the owner-drawn menu
    ignores a combined keystroke)."""
    rect = view.rectangle()
    x = rect.left + int(config.RESULTS_GRAPHS_X_OFF * scale)
    view.set_focus()
    mouse.click(button="right", coords=(int(x), int(y_abs)))
    time.sleep(0.5)
    _send_keys("{DOWN %d}" % downs)
    time.sleep(0.25)
    _send_keys("{ENTER}")
    time.sleep(0.5)


def _row_y(rect, pos: float, scale: float) -> float:
    """Absolute screen-Y of display row ``pos`` from the config geometry."""
    return rect.top + (config.RESULTS_ROW0_Y_OFF + pos * config.RESULTS_ROW_H) * scale


def _calibrate_row_geometry(view, mouse, scale: float, nrows: int):
    """Measure the grid's true ``(row0_abs_Y, row_height)`` on the CURRENT monitor.

    AfxFrameOrView70 exposes no per-cell geometry, so the assumed ``RESULTS_ROW_H`` can be
    wrong on a differently-scaled screen (row drift then silently misses lower rows). This
    toggles Scatter on two probe rows at the config-computed Y, reads back which row each
    click actually hit, solves the real pitch, and undoes both probes. Returns
    ``(y0_abs, row_h)`` or ``None`` if the probes could not be resolved.
    """
    def _read_collapsed():
        st = _read_graphs_state(view)
        _collapse_selection(view, mouse, scale)
        return st

    def _changed(before, after, field_idx):
        return sorted(p for p in before if p in after
                      and before[p][field_idx] != after[p][field_idx])

    def _probe(guess):
        y = _row_y(view.rectangle(), guess, scale)
        before = _read_collapsed()
        _right_click_mark_abs(view, mouse, scale, y, config.MARK_SCATTER_DOWN)
        after = _read_collapsed()
        hit = _changed(before, after, 2)  # has_S index
        _right_click_mark_abs(view, mouse, scale, y, config.MARK_SCATTER_DOWN)  # undo
        _read_collapsed()
        return (y, hit[0]) if len(hit) == 1 else None

    a_guesses = [config.MARK_CALIB_PROBE_A, 1, 3]
    b_guesses = [min(nrows - 1, n) for n in (config.MARK_CALIB_PROBE_B, 14, 10, 8, 6) if n > 0]
    pt_a = next((r for g in a_guesses if 0 <= g < nrows and (r := _probe(g))), None)
    if pt_a is None:
        return None
    pt_b = None
    for g in b_guesses:
        if g <= pt_a[1] + 1:
            continue
        r = _probe(g)
        if r and r[1] != pt_a[1]:
            pt_b = r
            break
    if pt_b is None:
        return None
    (y1, p1), (y2, p2) = pt_a, pt_b
    row_h = (y2 - y1) / (p2 - p1)
    y0 = y1 - p1 * row_h
    log.info("[marks] calibrated row geometry: ROW_H=%.2fpx y0=%.1fpx "
             "(probes %d@%.0f, %d@%.0f)", row_h, y0, p1, y1, p2, y2)
    return (y0, row_h)


def _mark_plots(app, win, excluded: set[int]) -> tuple[list[int], list[int]]:
    """Enable Scatter+Probability for every GrR>=threshold test and disable stray marks.

    Reads GrR and existing Graphs marks straight from the sorted results view:
      * GrR >= threshold and not excluded -> ensure BOTH S and P are marked;
      * GrR <  threshold                  -> ensure S and P are NOT marked (toggle off);
      * excluded test                     -> left untouched (never marked).
    The grid is RE-READ after each pass and only still-wrong cells are re-clicked (nudged
    vertically per pass) until everything matches or the pass budget is exhausted, so a
    coordinate click that misses a row on a differently-scaled monitor self-corrects.
    Returns ``(marked_ok, failed)``.
    """
    mouse = _pywinauto()[4]
    view = _sort_and_isolate_grr_view(app, win)
    scale = _mark_scale(view)

    initial = _read_graphs_state(view)
    desired = _desired_marks(initial, excluded)
    want_true = [initial[p][0] for p, w in desired.items() if w is True]
    log.info("[marks] %d test(s) need S+P (GrR>=%.1f): %s",
             len(want_true), config.GRR_PLOT_THRESHOLD, sorted(want_true))

    nudges = config.MARK_NUDGE_ROWS or [0.0]
    # Measure the true row pitch on THIS monitor so clicks hit the right row regardless of
    # display scaling; fall back to config geometry + per-pass nudge if it can't resolve.
    geom = None
    if config.MARK_CALIBRATE:
        try:
            nrows = (max(initial) + 1) if initial else 0
            geom = _calibrate_row_geometry(view, mouse, scale, nrows)
        except Exception as exc:  # noqa: BLE001
            log.warning("[marks] row calibration failed (%s); using config geometry", exc)
        if geom is not None:
            initial = _read_graphs_state(view)  # refresh after the net-zero probe toggles
            desired = _desired_marks(initial, excluded)

    state = initial
    for pass_idx in range(config.MARK_MAX_PASSES):
        mismatches: list[tuple[int, str]] = []
        for pos, want in desired.items():
            if want is None or pos > config.MARK_MAX_VISIBLE_ROWS:
                continue
            cur = state.get(pos)
            if cur is None:
                if want:  # row absent this read; queue its marks, retry next pass
                    mismatches.extend([(pos, "scatter"), (pos, "prob")])
                continue
            _tnr, _grr, has_s, has_p = cur
            if has_s != want:
                mismatches.append((pos, "scatter"))
            if has_p != want:
                mismatches.append((pos, "prob"))
        if not mismatches:
            log.info("[marks] converged after %d pass(es)", pass_idx)
            break
        nudge = nudges[min(pass_idx, len(nudges) - 1)]
        log.info("[marks] pass %d: %d cell(s) to fix (nudge=%+.2f row)",
                 pass_idx, len(mismatches), nudge)
        _collapse_selection(view, mouse, scale)
        rect = view.rectangle()
        for pos, kind in mismatches:
            downs = config.MARK_SCATTER_DOWN if kind == "scatter" else config.MARK_PROB_DOWN
            y_abs = (geom[0] + pos * geom[1]) if geom is not None \
                else _row_y(rect, pos + nudge, scale)
            _right_click_mark_abs(view, mouse, scale, y_abs, downs)
        state = _reread_graphs_state(view, len(initial))
    else:
        log.warning("[marks] pass budget (%d) exhausted; some cells may remain wrong",
                    config.MARK_MAX_PASSES)

    marked: list[int] = []
    failed: list[int] = []
    disabled: list[int] = []
    for pos, want in desired.items():
        if want is None or pos not in state:
            continue
        test_nr, _grr, has_s, has_p = state[pos]
        if want:
            (marked if (has_s and has_p) else failed).append(test_nr)
        else:
            was = initial.get(pos)
            if was is not None and (was[2] or was[3]) and not (has_s or has_p):
                disabled.append(test_nr)
    if disabled:
        log.info("[marks] disabled stray S/P on below-threshold test(s): %s", sorted(disabled))
    if failed:
        log.warning("[marks] could NOT enable S+P for test(s): %s", sorted(failed))
    return sorted(marked), sorted(failed)


# ------------------------------------------------------- Setup Information + report
def _select_setup_row(listview, idx: int) -> None:
    """Select+focus row ``idx`` of the Setup Information list WITHOUT pixel coordinates.

    Primary path uses the ListView API (LVM_SETITEMSTATE) which selects/focuses by index;
    the keyboard fallback anchors at the top (Ctrl+Home) and steps down.
    """
    if config.SETUP_INFO_SELECT_VIA_API:
        try:
            listview.select(idx)
            return
        except Exception:  # noqa: BLE001
            pass
    _send_keys("^{HOME}")
    if idx:
        _send_keys("{DOWN %d}" % idx)


def _click_setup_row(listview, mouse, idx: int) -> bool:
    """Left-click the actual row ``idx`` of the Setup Information list, monitor/DPI-proof.

    A REAL mouse click on a data row is REQUIRED to re-enable the dialog's Change button
    after each OK write (API/keyboard selection alone does NOT re-enable it). The click
    point is derived from the ListView's own item rectangle (client coords) converted to
    screen via the list window top, so it lands on the right row on any monitor.
    """
    try:
        r = listview.rectangle()
        ir = listview.get_item(idx).rectangle()  # client coords; origin = window top
        x = r.left + 40
        y = r.top + (ir.top + ir.bottom) // 2
        mouse.click(button="left", coords=(int(x), int(y)))
        time.sleep(0.2)
        return True
    except Exception:  # noqa: BLE001
        return False


def _setup_rep_of(name: str) -> tuple[int, int] | None:
    """Extract ``(Setup No, Rep No)`` from an EFF filename's ``_S<d>R<d>`` suffix."""
    m = re.search(r"_S(\d)R(\d)", name.upper())
    return (int(m.group(1)), int(m.group(2))) if m else None


def _set_setup_information(app, win, eff_names: list[str]) -> None:
    """Set each Setup Information row's Description to the EFF file name whose
    (Setup No, Rep No) matches that row."""
    _menu_select(win, f"{config.MENU_CONFIGURATION}->{config.MENU_CONFIG_SETUP_INFO}")
    dlg = _find_dialog(app, config.SETUP_INFO_DIALOG_TITLE_RE)
    if dlg is None:
        log.warning("Setup Information Configuration dialog not found; skipping.")
        return

    try:
        listview = dlg.child_window(control_id=config.SETUP_INFO_LISTVIEW_ID,
                                    class_name="SysListView32").wrapper_object()
    except Exception as exc:  # noqa: BLE001
        log.warning("Setup Information list view not found: %s", exc)
        _click_id(dlg, config.SETUP_INFO_OK_ID) or _click_button(dlg, config.BTN_OK, "OK")
        return

    by_setup_rep: dict[tuple[int, int], str] = {}
    for name in eff_names:
        sr = _setup_rep_of(name)
        if sr is not None:
            by_setup_rep[sr] = name

    def _cell(idx: int, col: int) -> str:
        try:
            return listview.get_item(idx, col).text().strip()
        except Exception:  # noqa: BLE001
            return ""

    mouse = _pywinauto()[4]
    chg = dlg.child_window(control_id=config.SETUP_INFO_CHANGE_ID, class_name="Button")
    for idx in range(listview.item_count()):
        # Match this row to its EFF file by (Setup No, Rep No) from columns 0 and 1.
        filename = ""
        try:
            setup_no = int(_cell(idx, config.SETUP_INFO_SETUPNO_COL))
            rep_no = int(_cell(idx, config.SETUP_INFO_REPNO_COL))
            filename = by_setup_rep.get((setup_no, rep_no), "")
        except (ValueError, TypeError):
            filename = ""
        if not filename:  # fallback: the row's own Filename column
            filename = _cell(idx, config.SETUP_INFO_FILENAME_COL)
        if not filename and idx < len(eff_names):  # last resort: positional order
            filename = eff_names[idx]
        if not filename:
            continue

        edit_dlg = None
        for _attempt in range(4):
            try:
                listview.set_focus()
                _click_setup_row(listview, mouse, idx)  # re-enables Change AND selects row
                _select_setup_row(listview, idx)        # backup: guarantee exact row
                time.sleep(0.2)
                if chg.exists(timeout=2):
                    chg.double_click_input()
                else:
                    _click_button(dlg, config.BTN_CHANGE, "Change")
            except Exception:  # noqa: BLE001
                _click_button(dlg, config.BTN_CHANGE, "Change")
            edit_dlg = _find_dialog(app, config.EDIT_SETUP_INFO_TITLE_RE, timeout=3.0)
            if edit_dlg is not None:
                break
            time.sleep(0.4)
        if edit_dlg is None:
            log.warning("Edit Setup Information dialog not found for row %d.", idx)
            break
        desc = _first_existing(
            edit_dlg.child_window(control_id=config.EDIT_SETUP_INFO_DESC_ID, class_name="Edit"),
            edit_dlg.child_window(control_type="Edit"),
            edit_dlg.child_window(class_name="Edit"),
        )
        if desc is not None:
            _set_edit(desc, filename)
        if not _click_id(edit_dlg, config.EDIT_SETUP_INFO_OK_ID):
            _click_button(edit_dlg, config.BTN_OK, "OK")
        # Wait for the edit dialog to close so the next Change re-opens cleanly.
        deadline = time.monotonic() + 6.0
        while time.monotonic() < deadline:
            if _find_dialog(app, config.EDIT_SETUP_INFO_TITLE_RE, timeout=0.5) is None:
                break
            time.sleep(0.2)
        time.sleep(0.3)
    if not _click_id(dlg, config.SETUP_INFO_OK_ID):
        _click_button(dlg, config.BTN_OK, "OK")


def _write_html_report(app, win, folder: Path) -> Path | None:
    """Trigger Results>Write HTML-Report, confirm output folder, wait for completion.

    The report is written into ``folder`` with its graph JPGs in the ``Graphs``
    subdirectory. Returns the produced ``.htm`` path.
    """
    before = set(folder.glob("*.htm*"))
    _menu_select(win, f"{config.MENU_RESULTS}->{config.MENU_RESULTS_WRITE_HTML}")
    opt_dlg = _find_dialog(app, config.HTML_REPORT_DIALOG_TITLE_RE)
    expected: Path | None = None
    if opt_dlg is not None:
        try:
            fname = opt_dlg.child_window(control_id=config.HTML_REPORT_FILENAME_ID,
                                         class_name="Edit").window_text().strip()
            if fname:
                expected = folder / fname
        except Exception:  # noqa: BLE001
            pass
        try:  # Avoid launching a browser after creation.
            ob = opt_dlg.child_window(control_id=config.HTML_REPORT_OPEN_AFTER_ID,
                                      class_name="Button")
            if ob.exists(timeout=1) and ob.get_check_state() == 1:
                ob.click_input()
        except Exception:  # noqa: BLE001
            pass
        if not _click_id(opt_dlg, config.HTML_REPORT_OK_ID):
            _click_button(opt_dlg, config.BTN_OK, "OK")
    _handle_info_ok(app)  # completion info dialog

    deadline = time.monotonic() + 120.0
    while time.monotonic() < deadline:
        if expected is not None and expected.exists():
            return expected
        new = set(folder.glob("*.htm*")) - before
        if new:
            return max(new, key=lambda p: p.stat().st_mtime)
        time.sleep(1.0)
    if expected is not None and expected.exists():
        return expected
    existing = list(folder.glob("*.htm*"))
    return max(existing, key=lambda p: p.stat().st_mtime) if existing else None


# --------------------------------------------------------------------- orchestrator
def run_analysis(
    validation: FolderValidation,
    on_phase_start: Callable[[str], None] | None = None,
) -> AmsaResult:
    """Run the full AMSA sequence for a validated folder and return the result."""
    _set_dpi_awareness()  # physical-pixel coords on every monitor (idempotent)
    _pw, Application, findwindows, _keyboard, _mouse = _pywinauto()
    timings: dict[str, float] = {}
    run_start = time.monotonic()

    with _phase("launch (clean slate + connect)", timings, on_phase_start):
        kill_stale_amsa()  # never inherit a crashed/half-driven AMSA
        app, win = _connect_or_start(Application, findwindows)
        _dismiss_precondition(app)

    folder = validation.folder
    ordered = validation.ordered_files  # S1R1, S1R2, S2R1, S2R2

    with _phase("File>New + add 4 EFF files", timings, on_phase_start):
        _menu_select(win, f"{config.MENU_FILE}->{config.MENU_FILE_NEW}")
        setup_dlg = _find_dialog(app, config.SETUP_DIALOG_TITLE_RE)
        if setup_dlg is None:
            raise AmsaError("Setup Dialog did not appear after File > New.")
        for eff_path in ordered:
            suffix = next(s for s in config.SUFFIX_ORDER if eff_path.stem.upper().endswith(s))
            _add_one_file(app, setup_dlg, eff_path, config.REQUIRED_SUFFIXES[suffix])

    with _phase("configure options + Start (analysis)", timings, on_phase_start):
        _configure_options(setup_dlg)
        if not (_click_id(setup_dlg, config.BTN_START_ID)
                or _click_button(setup_dlg, config.BTN_START, "Start")):
            raise AmsaError("Start button not found in the Setup Dialog.")

    with _phase("exclude tests + dismiss dialogs", timings, on_phase_start):
        _handle_exclusion(app, config.EXCLUDE_TEST_NRS)
        _handle_remove_chips(app)
        _handle_info_ok(app)

    with _phase("read results grid", timings, on_phase_start):
        view = _find_results_view(win)
        rows = _read_results_rows(view)
        headers = list(config.RESULTS_HEADERS)

    excluded = set(config.EXCLUDE_TEST_NRS)
    with _phase("mark scatter+probability plots", timings, on_phase_start):
        marked, unmarked = _mark_plots(app, win, excluded)

    # Setup Information step is intentionally SKIPPED to speed up the run (user request).
    # The _set_setup_information helper is retained below in case it is needed again.

    with _phase("write HTML report", timings, on_phase_start):
        html_path = _write_html_report(app, win, folder)
    graphs_dir = folder / config.GRAPHS_SUBDIR

    kill_stale_amsa()  # close AMSA on success so it never lingers to block the next run

    timings["TOTAL"] = round(time.monotonic() - run_start, 1)
    slowest = max(((k, v) for k, v in timings.items() if k != "TOTAL"),
                  key=lambda kv: kv[1], default=(None, 0.0))
    log.info("[phase] timings=%s slowest=%s", timings, slowest)

    return AmsaResult(
        folder=folder,
        html_path=html_path,
        graphs_dir=graphs_dir,
        grid_headers=headers,
        grid_rows=rows,
        marked_tests=marked,
        unmarked_tests=unmarked,
        timings=timings,
    )
