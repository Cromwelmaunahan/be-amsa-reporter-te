"""Configuration for be-amsa-reporter-te, sourced from ``BEAR_*`` environment variables.

Every path, window title, dialog title, control identifier and tunable timeout used by
the AMSA 5.1 automation is defined here so the driver can be re-calibrated on a new
machine or a new AMSA build *without code changes* — just override the matching
``BEAR_*`` environment variable (typically in ``mcp.json``).

AMSA 5.1 is a legacy Win32/MFC application; the control identifiers below were confirmed
against a live AMSA 5.1/02 build. Only the constants that the *active* automation path
actually reads are kept here (the inactive keyboard-marking / non-verify paths from the
prototype were removed).
"""
from __future__ import annotations

import os
from pathlib import Path

_PREFIX = "BEAR_"


# --------------------------------------------------------------------- env helpers
def _env(name: str, default: str) -> str:
    value = os.environ.get(_PREFIX + name)
    return value if value else default


def _env_path(name: str, default: str) -> Path:
    return Path(_env(name, default))


def _env_int(name: str, default: int) -> int:
    try:
        return int(_env(name, str(default)))
    except ValueError:
        return default


def _env_float(name: str, default: float) -> float:
    try:
        return float(_env(name, str(default)))
    except ValueError:
        return default


def _env_bool(name: str, default: bool) -> bool:
    raw = os.environ.get(_PREFIX + name)
    if not raw:
        return default
    return raw.strip().lower() in ("1", "true", "yes", "on", "y", "t")


def _env_int_list(name: str, default: list[int]) -> list[int]:
    raw = os.environ.get(_PREFIX + name)
    if not raw:
        return list(default)
    out: list[int] = []
    for tok in raw.replace(";", ",").split(","):
        tok = tok.strip()
        if tok:
            try:
                out.append(int(tok))
            except ValueError:
                continue
    return out or list(default)


def _env_float_list(name: str, default: list[float]) -> list[float]:
    raw = os.environ.get(_PREFIX + name)
    if not raw:
        return list(default)
    out: list[float] = []
    for tok in raw.replace(";", ",").split(","):
        tok = tok.strip()
        if tok:
            try:
                out.append(float(tok))
            except ValueError:
                continue
    return out or list(default)


# --------------------------------------------------------------------------- paths
BASE_ROOT = _env_path(
    "BASE_ROOT",
    r"\\Mucsdn31\ATV_Power_Pro\MOSFET_TE\Test_program_status_tracking\Copilot_BE_AMSA",
)
EFFDATA_ROOT = _env_path("EFFDATA_ROOT", str(BASE_ROOT / "effdata"))
PPT_OUT_ROOT = _env_path("PPT_OUT_ROOT", str(BASE_ROOT / "generatedppt"))
AMSA_LNK = _env_path(
    "AMSA_LNK",
    r"C:\ProgramData\Microsoft\Windows\Start Menu\Programs\AMSA 5.1\AMSA 5.1.lnk",
)
# Process image name of the running AMSA executable (used to detect a live instance).
AMSA_PROCESS_NAME = _env("AMSA_PROCESS_NAME", "GageAnalysis.exe")
# Sub-folder AMSA creates for the plot JPGs inside the selected effdata folder.
GRAPHS_SUBDIR = _env("GRAPHS_SUBDIR", "Graphs")

# --------------------------------------------------------------- EFF file suffixes
# The four EFF files a valid folder must contain, and the AMSA TestSetup number each
# maps to (S1R1 -> 1, S1R2 -> 1, S2R1 -> 2, S2R2 -> 2).
EFF_EXT = _env("EFF_EXT", ".eff")
REQUIRED_SUFFIXES: dict[str, int] = {"_S1R1": 1, "_S1R2": 1, "_S2R1": 2, "_S2R2": 2}
SUFFIX_ORDER = ["_S1R1", "_S1R2", "_S2R1", "_S2R2"]  # deterministic add order

# ------------------------------------------------------------ pywinauto / windowing
UI_BACKEND = _env("UI_BACKEND", "win32")  # MFC app -> win32.
APP_START_TIMEOUT = _env_float("APP_START_TIMEOUT", 60.0)
WINDOW_TIMEOUT = _env_float("WINDOW_TIMEOUT", 30.0)
DIALOG_TIMEOUT = _env_float("DIALOG_TIMEOUT", 20.0)
SHORT_PAUSE = _env_float("SHORT_PAUSE", 0.4)
# Main AMSA window title (regex) + the standard #32770 dialog class. The real main window
# is an MFC frame whose class starts with 'Afx' (a same-titled #32770 popup and a File
# Explorer 'CabinetWClass' also match the title, so the class prefix disambiguates).
MAIN_WINDOW_TITLE_RE = _env("MAIN_WINDOW_TITLE_RE", ".*AMSA.*")
MAIN_WINDOW_CLASS_PREFIX = _env("MAIN_WINDOW_CLASS_PREFIX", "Afx")
DIALOG_CLASS = _env("DIALOG_CLASS", "#32770")

# --------------------------------------------------------- dialog / control titles
# Startup "Precondition failed" popup: #32770 titled just "AMSA"; matched on body text.
PRECONDITION_BODY_MATCH = _env("PRECONDITION_BODY_MATCH", "Precondition failed")
PRECONDITION_YES_TITLE = _env("PRECONDITION_YES_TITLE", "&Yes")

# Menus (native MFC menu bar).
MENU_FILE = _env("MENU_FILE", "File")
MENU_FILE_NEW = _env("MENU_FILE_NEW", "New")
MENU_RESULTS = _env("MENU_RESULTS", "Results")
MENU_RESULTS_WRITE_HTML = _env("MENU_RESULTS_WRITE_HTML", "Write HTML-Report")
MENU_RESULTS_SORT_GRR = _env("MENU_RESULTS_SORT_GRR", "Sorted by GrR")
MENU_CONFIGURATION = _env("MENU_CONFIGURATION", "Configuration")
MENU_CONFIG_SETUP_INFO = _env("MENU_CONFIG_SETUP_INFO", "Setup Information")

# Common buttons.
BTN_OK = _env("BTN_OK", "OK")
BTN_CONTINUE = _env("BTN_CONTINUE", "Continue")
BTN_CHANGE = _env("BTN_CHANGE", "Change")

# Setup Dialog (#32770 "Setup Dialog").
SETUP_DIALOG_TITLE_RE = _env("SETUP_DIALOG_TITLE_RE", ".*Setup.*")
BTN_ADD_FILE = _env("BTN_ADD_FILE", "Add File")
BTN_START = _env("BTN_START", "Start")
BTN_ADD_FILE_ID = _env_int("BTN_ADD_FILE_ID", 1022)
BTN_START_ID = _env_int("BTN_START_ID", 1024)
# Option button IDs to enable (radio/checkbox).
OPT_TEST_ID_ID = _env_int("OPT_TEST_ID_ID", 1070)                 # by Name and Number
OPT_DEVICE_ID_ID = _env_int("OPT_DEVICE_ID_ID", 1094)            # no further identification
OPT_UNIT_NO_RESCALING_ID = _env_int("OPT_UNIT_NO_RESCALING_ID", 1140)  # no rescaling
OPT_UNIT_DBLOG_ID = _env_int("OPT_UNIT_DBLOG_ID", 1158)         # dB/log(A) linearisation
OPT_COORD_OVERRIDE_ID = _env_int("OPT_COORD_OVERRIDE_ID", 1105)  # Override die coordinates

# Choose Data File dialog (standard file-open #32770).
CHOOSE_FILE_TITLE_RE = _env("CHOOSE_FILE_TITLE_RE", ".*Choose Data File.*")
FILE_NAME_EDIT_ID = _env_int("FILE_NAME_EDIT_ID", 1148)

# Add File (TestSetup) dialog (#32770 "Add File").
ADD_FILE_DIALOG_TITLE_RE = _env("ADD_FILE_DIALOG_TITLE_RE", ".*Add File.*")
TESTSETUP_EDIT_ID = _env_int("TESTSETUP_EDIT_ID", 1001)  # editable combo's edit
ADD_FILE_OK_ID = _env_int("ADD_FILE_OK_ID", 1)

# Exclusion of Tests dialog (Stingray GXWND grid, keyboard-toggled).
EXCLUSION_DIALOG_TITLE_RE = _env("EXCLUSION_DIALOG_TITLE_RE", ".*Exclusion of Tests.*")
EXCLUSION_GRID_ID = _env_int("EXCLUSION_GRID_ID", 1165)
EXCLUSION_GRID_CLASS = _env("EXCLUSION_GRID_CLASS", "GXWND")
# Arrow-Right presses from the Test Nr column to the "Exclude Test" checkbox column.
EXCLUDE_COL_RIGHT_COUNT = _env_int("EXCLUDE_COL_RIGHT_COUNT", 7)
BTN_CONTINUE_ID = _env_int("BTN_CONTINUE_ID", 1175)

# Remove-chips + final AMSA info dialogs.
REMOVE_CHIPS_TITLE_RE = _env("REMOVE_CHIPS_TITLE_RE", ".*Remove chips from analysis.*")
REMOVE_CHIPS_CONTINUE_ID = _env_int("REMOVE_CHIPS_CONTINUE_ID", 1)
AMSA_INFO_TITLE_RE = _env("AMSA_INFO_TITLE_RE", "AMSA")

# Results view (AfxFrameOrView70) reading + plot marking (live-calibrated).
RESULTS_VIEW_CLASS = _env("RESULTS_VIEW_CLASS", "AfxFrameOrView70")
# Clipboard TSV field indices (no header line, one row per line).
RESULTS_FIELD_TESTNR = _env_int("RESULTS_FIELD_TESTNR", 1)
RESULTS_FIELD_GRAPHS = _env_int("RESULTS_FIELD_GRAPHS", 6)
RESULTS_FIELD_GRR = _env_int("RESULTS_FIELD_GRR", 9)
RESULTS_HEADERS = ["Status", "Test Nr", "Test Name", "LSL", "HSL", "Unit",
                   "Graphs", "Mean", "Mean Ranges", "GrR", "Gr", "dfr"]
# Geometry of the MAXIMIZED sorted results view (calibrated at 96 DPI).
RESULTS_GRAPHS_X_OFF = _env_float("RESULTS_GRAPHS_X_OFF", 722.0)  # view.left -> Graphs col
RESULTS_ROW0_Y_OFF = _env_float("RESULTS_ROW0_Y_OFF", 55.0)      # view.top -> first row
RESULTS_ROW_H = _env_float("RESULTS_ROW_H", 20.6)               # px per row (self-calibrated)
# Owner-drawn Graphs context menu: Down-count to reach each toggle (separators skipped).
MARK_SCATTER_DOWN = _env_int("MARK_SCATTER_DOWN", 8)   # "Mark Scatter Plot"
MARK_PROB_DOWN = _env_int("MARK_PROB_DOWN", 11)        # "Mark Probability Plot"
# Token shown in a Graphs cell when the scatter / probability plot is already marked.
GRAPHS_SCATTER_TOKEN = _env("GRAPHS_SCATTER_TOKEN", "S")
GRAPHS_PROB_TOKEN = _env("GRAPHS_PROB_TOKEN", "P")

# Setup Information Configuration dialog.
SETUP_INFO_DIALOG_TITLE_RE = _env(
    "SETUP_INFO_DIALOG_TITLE_RE", ".*Setup Information Configuration.*"
)
SETUP_INFO_LISTVIEW_ID = _env_int("SETUP_INFO_LISTVIEW_ID", 1073)
SETUP_INFO_SETUPNO_COL = _env_int("SETUP_INFO_SETUPNO_COL", 0)
SETUP_INFO_REPNO_COL = _env_int("SETUP_INFO_REPNO_COL", 1)
SETUP_INFO_FILENAME_COL = _env_int("SETUP_INFO_FILENAME_COL", 2)
SETUP_INFO_CHANGE_ID = _env_int("SETUP_INFO_CHANGE_ID", 1042)
SETUP_INFO_OK_ID = _env_int("SETUP_INFO_OK_ID", 1)
SETUP_INFO_SELECT_VIA_API = _env_bool("SETUP_INFO_SELECT_VIA_API", True)
EDIT_SETUP_INFO_TITLE_RE = _env("EDIT_SETUP_INFO_TITLE_RE", ".*Edit Setup Information.*")
EDIT_SETUP_INFO_DESC_ID = _env_int("EDIT_SETUP_INFO_DESC_ID", 1037)
EDIT_SETUP_INFO_OK_ID = _env_int("EDIT_SETUP_INFO_OK_ID", 1)

# Html-Report Options Setup dialog.
HTML_REPORT_DIALOG_TITLE_RE = _env("HTML_REPORT_DIALOG_TITLE_RE", ".*Report Options Setup.*")
HTML_REPORT_OK_ID = _env_int("HTML_REPORT_OK_ID", 1)
HTML_REPORT_FILENAME_ID = _env_int("HTML_REPORT_FILENAME_ID", 1018)
HTML_REPORT_OPEN_AFTER_ID = _env_int("HTML_REPORT_OPEN_AFTER_ID", 1163)

# ------------------------------------------------------------------- analysis knobs
GRR_PLOT_THRESHOLD = _env_float("GRR_PLOT_THRESHOLD", 10.0)  # >=  -> mark Scatter + Prob
GRR_HIGH_THRESHOLD = _env_float("GRR_HIGH_THRESHOLD", 25.0)  # >   -> "high" bucket

# Test numbers to exclude in the Exclusion of Tests dialog (only present ones are ticked).
EXCLUDE_TEST_NRS: list[int] = _env_int_list(
    "EXCLUDE_TEST_NRS",
    [
        30000, 30001, 30002, 30003, 30004, 30005,
        10000, 10001, 10002, 10003, 10004, 10005, 10006, 10007,
        10020, 10021, 10022, 10023, 10024,
        80000, 80001, 80002, 80003, 80004, 80005,
        60000, 60001, 60002, 60003, 60004, 60005, 60006, 60007, 60022,
    ],
)

# ------------------------------------------------ plot-marking verify / convergence
# Max convergence passes (read -> click mismatched cells -> re-read).
MARK_MAX_PASSES = _env_int("MARK_MAX_PASSES", 5)
# Per-pass vertical nudge (units of one row height) to absorb residual row-height drift.
MARK_NUDGE_ROWS = _env_float_list("MARK_NUDGE_ROWS", [0.0, 0.34, -0.34, 0.5, -0.5])
# Never right-click a display row past this (GrR>=threshold tests cluster at the top of
# the GrR-sorted view, so this caps clicks to the visible region -- no scrolling).
MARK_MAX_VISIBLE_ROWS = _env_int("MARK_MAX_VISIBLE_ROWS", 45)
# Self-calibrate the true grid row pitch at runtime from mark read-back (monitor/DPI proof).
MARK_CALIBRATE = _env_bool("MARK_CALIBRATE", True)
MARK_CALIB_PROBE_A = _env_int("MARK_CALIB_PROBE_A", 2)
MARK_CALIB_PROBE_B = _env_int("MARK_CALIB_PROBE_B", 18)

# ----------------------------------------------------- DPI / display-scaling robustness
# Make the process Per-Monitor-DPI-Aware v2 at startup so window rectangles and mouse
# coordinates are true physical pixels on EVERY monitor.
SET_DPI_AWARE = _env_bool("SET_DPI_AWARE", True)
# Scale the calibrated grid pixel offsets by (current monitor DPI / CALIB_DPI).
DPI_SCALE_MARKS = _env_bool("DPI_SCALE_MARKS", True)
CALIB_DPI = _env_float("CALIB_DPI", 96.0)  # offsets were calibrated at 100% scaling.
DPI_SCALE_MIN = _env_float("DPI_SCALE_MIN", 0.5)  # safety clamp against mis-detected DPI.
DPI_SCALE_MAX = _env_float("DPI_SCALE_MAX", 3.0)

# ---------------------------------------------------------------- server / watchdog
# Hard ceiling for one report run. On timeout the worker is abandoned, AMSA is killed and
# an error is returned, so the tool can NEVER hang the chat indefinitely.
RUN_TIMEOUT = _env_float("RUN_TIMEOUT", 1200.0)  # 20 min.
# Progress heartbeat cadence so the client sees the long GUI drive is alive.
HEARTBEAT_SECONDS = _env_float("HEARTBEAT_SECONDS", 10.0)
