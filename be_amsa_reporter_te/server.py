"""MCP server: be-amsa-reporter-te.

Exposes a single tool, ``create_backend_amsa_report``, triggered in chat by
"create a backend amsa report". The tool:

1. Lists the sub-folders under ``Copilot_BE_AMSA/effdata`` and asks the user to pick one.
2. Validates the folder holds exactly one EFF file per required suffix
   (``_S1R1``/``_S1R2``/``_S2R1``/``_S2R2``) - otherwise it asks the user to fix it.
3. Stages the four EFFs on local disk, drives AMSA 5.1 through the full analysis, marks
   Scatter+Probability plots for every test with GrR >= 10 %, sets the Setup Information
   descriptions and writes the HTML report, copying the report + Graphs back to the share.
4. Builds a PowerPoint summary into ``Copilot_BE_AMSA/generatedppt/<folder>.pptx``.

The whole multi-minute pipeline runs on a worker thread behind a watchdog timeout, so the
chat can never hang: on timeout AMSA is killed and a clear error is returned. A progress
heartbeat keeps the client informed during the long GUI drive.

Run with::

    python -m be_amsa_reporter_te.server
"""
from __future__ import annotations

import logging
import shutil
import tempfile
import threading
import time
from datetime import datetime
from pathlib import Path

import anyio
from mcp.server.fastmcp import Context, FastMCP
from pydantic import Field, create_model

from . import amsa_driver, config, folders, html_report, ppt_report

logging.basicConfig(level=logging.INFO)
log = logging.getLogger("be_amsa_reporter_te")

mcp = FastMCP("be-amsa-reporter-te")


# --------------------------------------------------------------------- notifications
def _format_elapsed(seconds: float) -> str:
    """Human-readable elapsed time, e.g. '3m 42s' or '48s'."""
    seconds = max(0.0, float(seconds))
    minutes, secs = divmod(int(round(seconds)), 60)
    hours, minutes = divmod(minutes, 60)
    if hours:
        return f"{hours}h {minutes}m {secs}s"
    if minutes:
        return f"{minutes}m {secs}s"
    return f"{secs}s"


def _notify(ok: bool, headline: str, started: float) -> dict:
    """Build the notification fields (status icon + message + elapsed time)."""
    elapsed = time.monotonic() - started
    elapsed_str = _format_elapsed(elapsed)
    return {
        "ok": ok,
        "notification": f"{'OK' if ok else 'FAILED'} - {headline} (elapsed {elapsed_str})",
        "elapsed_seconds": round(elapsed, 1),
        "elapsed_human": elapsed_str,
    }


# Seconds spent in the PPT-build stage (AMSA already closed, HTML report + Graphs saved)
# before the heartbeat starts telling the user how to release the finished .pptx.
_STOP_SERVER_HINT_SECONDS = 60.0

_STOP_SERVER_HINT = (
    "ACTION NEEDED - AMSA analysis is COMPLETE. "
    "The HTML report and Graphs folder are saved, AMSA is closed, "
    "and the PowerPoint is finalized.\n"
    "To release the .pptx file:\n"
    "1) Press Ctrl+Shift+P\n"
    "2) Type and choose: MCP: Stop Server\n"
    "3) Select: be-amsa-reporter-te\n"
    "The PowerPoint will then be ready in the 'generatedppt' folder."
)


class _RunStatus:
    """Thread-safe phase state shared by the async server and the AMSA worker thread."""

    def __init__(self) -> None:
        self._lock = threading.Lock()
        self._phase = "preparing input files"
        self._changed_at = time.monotonic()
        self._ppt_started_at: float | None = None

    def set(self, phase: str) -> None:
        with self._lock:
            self._phase = phase
            self._changed_at = time.monotonic()

    def phase(self) -> str:
        with self._lock:
            return self._phase

    def mark_ppt_stage(self) -> None:
        """Timestamp the start of the PPT-build stage (idempotent)."""
        with self._lock:
            if self._ppt_started_at is None:
                self._ppt_started_at = time.monotonic()

    def ppt_elapsed(self) -> float | None:
        """Seconds since the PPT-build stage began, or None if not started yet."""
        with self._lock:
            if self._ppt_started_at is None:
                return None
            return time.monotonic() - self._ppt_started_at


# --------------------------------------------------------------------- folder elicit
async def _elicit_text(ctx: Context, prompt: str, field_name: str, label: str) -> str:
    model = create_model(field_name, **{field_name: (str, Field(description=label))})
    result = await ctx.elicit(prompt, model)
    if result.action != "accept" or result.data is None:
        raise ValueError("Request cancelled.")
    value = getattr(result.data, field_name, "").strip()
    if not value:
        raise ValueError(f"No {label} provided.")
    return value


async def _resolve_folder_name(folder: str | None, ctx: Context | None) -> str:
    available = folders.list_effdata_folders()
    if not available:
        raise ValueError(f"No folders found under {config.EFFDATA_ROOT}.")
    if folder and folder.strip():
        return folder.strip()
    if ctx is None:
        raise ValueError("A folder name is required.")
    listing = ", ".join(available)
    return await _elicit_text(
        ctx,
        f"Which effdata folder should I analyse? Available: {listing}",
        "folder",
        "effdata folder name",
    )


# --------------------------------------------------------------------- heartbeat
async def _heartbeat(ctx: Context | None, started: float, status: _RunStatus,
                     stop: anyio.Event) -> None:
    """Emit a progress heartbeat every ``HEARTBEAT_SECONDS`` until ``stop`` is set."""
    if ctx is None:
        return
    beat = 0
    while not stop.is_set():
        with anyio.move_on_after(config.HEARTBEAT_SECONDS):
            await stop.wait()
        if stop.is_set():
            return
        beat += 1
        elapsed = _format_elapsed(time.monotonic() - started)
        ppt_el = status.ppt_elapsed()
        if ppt_el is not None and ppt_el >= _STOP_SERVER_HINT_SECONDS:
            msg = _STOP_SERVER_HINT + f"\n(PPT stage running {_format_elapsed(ppt_el)}.)"
        else:
            msg = f"Working: {status.phase()} - {elapsed} elapsed (heartbeat #{beat})"
        try:
            await ctx.report_progress(progress=float(beat), message=msg)
        except Exception:  # noqa: BLE001
            pass


async def _run_in_thread(fn, *args):
    """Run a blocking callable on a worker thread, abandoning it on cancellation.

    The thread is marked abandon-on-cancel so a watchdog timeout returns control to the
    event loop immediately (the worker keeps running until AMSA is killed). Handles the
    anyio 3 (``cancellable``) / anyio 4 (``abandon_on_cancel``) keyword rename.
    """
    try:
        return await anyio.to_thread.run_sync(fn, *args, abandon_on_cancel=True)
    except TypeError:
        return await anyio.to_thread.run_sync(fn, *args, cancellable=True)


# --------------------------------------------------------------------- the tool
@mcp.tool(
    name="create_backend_amsa_report",
    title="Create a backend AMSA report",
    description=(
        "Trigger phrase: 'create a backend amsa report'. Lists the folders under "
        "Copilot_BE_AMSA/effdata, lets the user pick one, validates it has exactly one "
        "EFF file per required suffix (_S1R1/_S1R2/_S2R1/_S2R2), drives AMSA 5.1 to run "
        "the analysis and write the HTML report, then builds a PowerPoint summary into "
        "Copilot_BE_AMSA/generatedppt. If 'folder' is omitted the user is asked which "
        "folder to use."
    ),
)
async def create_backend_amsa_report(
    folder: str | None = None,
    ctx: Context | None = None,
) -> dict:
    """Validate the chosen folder, run AMSA, and produce the review PPT (never hangs)."""
    started = time.monotonic()
    _t = time.monotonic()
    folder_name = await _resolve_folder_name(folder, ctx)
    elicit_secs = round(time.monotonic() - _t, 1)
    status = _RunStatus()
    stop = anyio.Event()

    result: dict | None = None
    async with anyio.create_task_group() as tg:
        tg.start_soon(_heartbeat, ctx, started, status, stop)
        try:
            with anyio.fail_after(config.RUN_TIMEOUT):
                result = await _run_in_thread(
                    _build_report_sync, folder_name, started, elicit_secs, status
                )
        except TimeoutError:
            log.error("Report pipeline exceeded %.0fs watchdog; killing AMSA.",
                      config.RUN_TIMEOUT)
            try:
                await anyio.to_thread.run_sync(amsa_driver.kill_stale_amsa)
            except Exception:  # noqa: BLE001
                pass
            result = {
                "status": "timeout",
                "folder": folder_name,
                "message": (
                    f"Report pipeline exceeded the {_format_elapsed(config.RUN_TIMEOUT)} "
                    "watchdog and was aborted; AMSA has been terminated. Re-run once no "
                    "GageAnalysis.exe is left running."
                ),
                **_notify(False, f"Timed out for '{folder_name}'", started),
            }
        except Exception as exc:  # noqa: BLE001 - one final MCP result on any failure
            log.exception("Report pipeline failed")
            result = {
                "status": "error",
                "folder": folder_name,
                "message": f"Report pipeline failed: {exc}",
                "error_type": type(exc).__name__,
                **_notify(False, f"Report pipeline failed for '{folder_name}'", started),
            }
        finally:
            stop.set()
    return result


# --------------------------------------------------------------------- pipeline
def _build_report_sync(
    folder_name: str, started: float, elicit_secs: float, status: _RunStatus
) -> dict:
    """Blocking report pipeline (AMSA drive + PPT build) on a worker thread.

    Runs the WHOLE AMSA pipeline on fast local disk: the 4 EFFs are staged share->local,
    AMSA reads/writes there, then the report + Graphs are bulk-copied back to the share and
    the PPT is built directly from the already-local report/Graphs. This avoids the slow
    per-file SMB round-trips (AV-scanned network share) that dominated cold runs.
    """
    seg: dict[str, float] = {"resolve_folder (elicit + list share)": elicit_secs}
    status.set("validating selected folder")
    folder_path = folders.resolve_folder(folder_name)

    _t = time.monotonic()
    validation = folders.validate_folder(folder_path)
    seg["validate_folder"] = round(time.monotonic() - _t, 1)
    if not validation.ok:
        return {
            "status": "invalid_folder",
            "folder": str(folder_path),
            "message": folders.validation_message(validation),
            "reasons": validation.reasons,
            **_notify(False, f"Folder '{folder_path.name}' is not valid for analysis", started),
        }

    out_path = config.PPT_OUT_ROOT / f"{folder_path.name}.pptx"
    with tempfile.TemporaryDirectory(prefix="beamsa_run_") as _run_stage:
        run_stage = Path(_run_stage)
        local_folder = run_stage / folder_path.name
        local_folder.mkdir(parents=True, exist_ok=True)

        status.set("staging EFF files locally")
        _ts = time.monotonic()
        for eff in validation.ordered_files:
            shutil.copy2(eff, local_folder / eff.name)
        seg["stage_effs (share->local)"] = round(time.monotonic() - _ts, 1)

        local_validation = folders.validate_folder(local_folder)
        if not local_validation.ok:
            return {
                "status": "error",
                "folder": str(folder_path),
                "message": "Failed to stage the EFF files locally: "
                           + "; ".join(local_validation.reasons),
                **_notify(False, f"Local staging failed for '{folder_path.name}'", started),
            }

        status.set("AMSA: starting")
        _t = time.monotonic()
        try:
            result = amsa_driver.run_analysis(
                local_validation, on_phase_start=lambda phase: status.set(f"AMSA: {phase}")
            )
        except Exception as exc:  # noqa: BLE001
            log.exception("AMSA run failed")
            amsa_driver.kill_stale_amsa()  # never leave a wedged AMSA behind
            return {
                "status": "error",
                "folder": str(folder_path),
                "message": f"AMSA processing failed: {exc}",
                "error_type": type(exc).__name__,
                **_notify(False, f"Processing FAILED for '{folder_path.name}'", started),
            }
        seg["run_analysis (drive AMSA, local)"] = round(time.monotonic() - _t, 1)

        if result.html_path is None or not result.html_path.exists():
            return {
                "status": "no_report",
                "folder": str(folder_path),
                "message": "AMSA ran but no HTML report was found. Confirm the "
                           "Write HTML-Report step completed.",
                "marked_tests": result.marked_tests,
                **_notify(False, f"No HTML report produced for '{folder_path.name}'", started),
            }

        local_graphs = result.graphs_dir or (local_folder / config.GRAPHS_SUBDIR)
        share_html: Path | None = None
        share_graphs = folder_path / config.GRAPHS_SUBDIR
        try:
            status.set("copying HTML report and Graphs to the share")
            _tc = time.monotonic()
            share_html = folder_path / result.html_path.name
            shutil.copy2(result.html_path, share_html)
            if Path(local_graphs).is_dir():
                shutil.copytree(local_graphs, share_graphs, dirs_exist_ok=True)
            seg["copy_report_back (local->share)"] = round(time.monotonic() - _tc, 1)

            # AMSA is closed and the HTML report + Graphs are on the share: start the
            # clock so the heartbeat can tell the user how to release the finished .pptx.
            status.mark_ppt_stage()
            status.set("parsing local report data")
            records = html_report.drop_excluded(html_report.parse_report(result.html_path))
            high = html_report.high_grr_tests(records)
            all_tests = html_report.drop_excluded(
                html_report.records_from_grid(result.grid_rows)
            )

            status.set("generating PowerPoint locally")
            _tb = time.monotonic()
            local_ppt = run_stage / f"{folder_path.name}.pptx"
            ppt_report.build_report(
                folder_name=folder_path.name,
                records=records,
                graphs_dir=local_graphs,
                out_path=local_ppt,
                all_tests=all_tests,
                eff_filenames=[path.name for path in local_validation.ordered_files],
            )
            seg["build_report (local)"] = round(time.monotonic() - _tb, 1)

            status.set("copying finished PowerPoint to the share")
            _tp = time.monotonic()
            out_path.parent.mkdir(parents=True, exist_ok=True)
            shutil.copy2(local_ppt, out_path)
            seg["copy_ppt (local->share)"] = round(time.monotonic() - _tp, 1)
        except Exception as exc:  # noqa: BLE001
            log.exception("Report/PPT generation failed")
            return {
                "status": "error",
                "folder": str(folder_path),
                "message": f"HTML report was written but PPT generation failed: {exc}",
                "error_type": type(exc).__name__,
                "html_report": str(share_html) if share_html else None,
                **_notify(False, f"PPT generation FAILED for '{folder_path.name}'", started),
            }

        if not out_path.exists():
            return {
                "status": "no_ppt",
                "folder": str(folder_path),
                "message": "PPT build reported success but the file is missing on disk.",
                "html_report": str(share_html),
                **_notify(False, f"PPT file missing for '{folder_path.name}'", started),
            }

        ppt_stat = out_path.stat()
        ppt_written = datetime.fromtimestamp(ppt_stat.st_mtime).strftime("%Y-%m-%d %H:%M:%S")
        return {
            "status": "ok",
            "folder": str(folder_path),
            "html_report": str(share_html),
            "graphs_dir": str(share_graphs),
            "ppt": str(out_path),
            "ppt_bytes": ppt_stat.st_size,
            "ppt_written": ppt_written,
            "tests_total": len(records),
            "tests_high_grr": [
                {"number": r.number, "name": r.name, "grr": r.grr} for r in high
            ],
            "marked_tests": result.marked_tests,
            "unmarked_tests": result.unmarked_tests,
            "phase_timings": result.timings,
            "segment_timings": seg,
            **_notify(
                not result.unmarked_tests,
                (
                    f"All good - report for '{folder_path.name}' generated "
                    f"({len(records)} tests, {len(result.marked_tests)} marked, PPT saved)"
                    if not result.unmarked_tests
                    else f"Report for '{folder_path.name}' generated, but "
                    f"{len(result.unmarked_tests)} GrR>=10% test(s) could NOT get S+P "
                    f"marked: {result.unmarked_tests} "
                    f"({len(result.marked_tests)} marked OK, PPT saved)"
                ),
                started,
            ),
        }


def main() -> None:
    mcp.run()


if __name__ == "__main__":
    main()
