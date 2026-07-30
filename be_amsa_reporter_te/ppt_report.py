"""Build the AMSA-review PowerPoint from the parsed HTML report and the Graphs JPGs.

Slide layout (per the BE-AMSA specification):

1. Title:                    ``<folder> AMSA Review``
2. Data Description          (the four processed EFF file names)
3. GrR Summary (with high GrR) -- lists GrR > 25 % and 10 % <= GrR <= 25 %
4. GrR Summary (all tests)   -- headline stats + a bar chart with 10 %/25 % red lines
5..n One slide per test with GrR >= 10 %, showing its scatter + probability JPG and a
     short auto-generated assessment.

The scatter/probability images are the JPGs AMSA writes into ``<folder>/Graphs`` using the
convention ``t_<testnr>_<testname>_scatter.jpg`` / ``..._prob.jpg``.
"""
from __future__ import annotations

import logging
import os
import tempfile
import time
from datetime import date, datetime
from pathlib import Path

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.util import Emu, Pt

from . import config
from .html_report import TestRecord, bucketed_summary, high_grr_tests

log = logging.getLogger(__name__)

_HEADER = RGBColor(0x1F, 0x49, 0x7D)
_HIGH = RGBColor(0xC0, 0x00, 0x00)
_GREY = RGBColor(0x80, 0x80, 0x80)


# ------------------------------------------------------------------- image lookup
def _find_plot(graphs_dir: Path, number: int, kind: str) -> Path | None:
    """Locate the ``scatter`` or ``prob`` JPG for a test number in ``graphs_dir``."""
    if not graphs_dir.is_dir():
        return None
    patterns = [f"t_{number}_*_{kind}.jpg", f"t_{number}_*_{kind}.jpeg",
                f"t_{number}_*{kind}*.jpg"]
    for pattern in patterns:
        hits = sorted(graphs_dir.glob(pattern))
        if hits:
            return hits[0]
    return None


# ----------------------------------------------------------------- assessment text
def _assessment(rec: TestRecord) -> str:
    """One-line heuristic read of what a high-GrR test is telling us."""
    grr = rec.grr or 0.0
    if grr > 100:
        sev = (
            "GrR far exceeds 100 % - measurement variation dominates the data; the test "
            "result is not trustworthy. Investigate contacting, setup and correlation."
        )
    elif grr > config.GRR_HIGH_THRESHOLD:
        sev = (
            "GrR is high (> 25 %) - measurement repeatability/reproducibility is a large "
            "part of the spread. Review the setup and hardware before trusting limits."
        )
    else:
        sev = (
            "GrR is marginal (10-25 %) - measurement noise is noticeable but not "
            "dominant. Monitor and consider setup improvements."
        )
    limits = []
    if rec.lsl is not None:
        limits.append(f"LSL {rec.lsl:g}")
    if rec.hsl is not None:
        limits.append(f"HSL {rec.hsl:g}")
    lim_txt = f" Limits: {', '.join(limits)}." if limits else ""
    unit = f" [{rec.unit}]" if rec.unit else ""
    return f"GrR = {grr:.1f}%{unit}. {sev}{lim_txt}"


# ------------------------------------------------------------------- pptx helpers
def _blank_layout(prs: Presentation):
    for layout in prs.slide_layouts:
        if layout.name and "blank" in layout.name.lower():
            return layout
    return prs.slide_layouts[6] if len(prs.slide_layouts) > 6 else prs.slide_layouts[-1]


def _add_textbox(slide, left, top, width, height, text, size=14, bold=False,
                 color=None, align=PP_ALIGN.LEFT):
    box = slide.shapes.add_textbox(left, top, width, height)
    tf = box.text_frame
    tf.word_wrap = True
    for index, line in enumerate(text.split("\n")):
        para = tf.paragraphs[0] if index == 0 else tf.add_paragraph()
        para.alignment = align
        run = para.add_run()
        run.text = line
        run.font.size = Pt(size)
        run.font.bold = bold
        if color is not None:
            run.font.color.rgb = color
    return box


def _title_bar(slide, prs, text, color=_HEADER):
    sw, sh = prs.slide_width, prs.slide_height
    _add_textbox(slide, Emu(int(sw * 0.04)), Emu(int(sh * 0.03)),
                 Emu(int(sw * 0.92)), Emu(int(sh * 0.11)),
                 text, size=22, bold=True, color=color)


def _new_slide(prs):
    return prs.slides.add_slide(_blank_layout(prs))


# ---------------------------------------------------------------------- slides
def _slide_title(prs, folder_name: str):
    slide = _new_slide(prs)
    sw, sh = prs.slide_width, prs.slide_height
    _add_textbox(slide, Emu(int(sw * 0.08)), Emu(int(sh * 0.34)),
                 Emu(int(sw * 0.84)), Emu(int(sh * 0.22)),
                 f"{folder_name} AMSA Review",
                 size=40, bold=True, align=PP_ALIGN.CENTER, color=_HEADER)
    _add_textbox(slide, Emu(int(sw * 0.08)), Emu(int(sh * 0.60)),
                 Emu(int(sw * 0.84)), Emu(int(sh * 0.10)),
                 f"Generated: {date.today():%Y-%m-%d}", size=14, align=PP_ALIGN.CENTER)


def _slide_eff_files(prs, eff_filenames: list[str]):
    slide = _new_slide(prs)
    _title_bar(slide, prs, "Data Description")
    sw, sh = prs.slide_width, prs.slide_height
    lines = ["Processed EFF files:", ""]
    lines.extend(f"{index}. {name}" for index, name in enumerate(eff_filenames, start=1))
    _add_textbox(slide, Emu(int(sw * 0.08)), Emu(int(sh * 0.20)),
                 Emu(int(sw * 0.84)), Emu(int(sh * 0.55)), "\n".join(lines), size=18)


def _slide_placeholder(prs, title: str):
    slide = _new_slide(prs)
    _title_bar(slide, prs, title)
    sw, sh = prs.slide_width, prs.slide_height
    _add_textbox(slide, Emu(int(sw * 0.06)), Emu(int(sh * 0.20)),
                 Emu(int(sw * 0.88)), Emu(int(sh * 0.15)),
                 "[ To be completed manually ]", size=16, color=_GREY)


def _fmt_line(rec: TestRecord) -> str:
    return f"TEST {rec.number} - {rec.name}    GrR : {rec.grr:.1f}"


def _slide_grr_summary_high(prs, folder_name: str, records: list[TestRecord]):
    slide = _new_slide(prs)
    _title_bar(slide, prs, f"{folder_name} GrR Summary (with high GrR)")
    sw, sh = prs.slide_width, prs.slide_height
    high, mid = bucketed_summary(records)

    lines = ["Result as follows:", "", f"Gr&R > {config.GRR_HIGH_THRESHOLD:g}% ;"]
    lines.extend(_fmt_line(r) for r in high) if high else lines.append("  (none)")
    lines.append("")
    lines.append(f"{config.GRR_PLOT_THRESHOLD:g}% <= Gr&R <= {config.GRR_HIGH_THRESHOLD:g}% ;")
    lines.extend(_fmt_line(r) for r in mid) if mid else lines.append("  (none)")

    _add_textbox(slide, Emu(int(sw * 0.06)), Emu(int(sh * 0.18)),
                 Emu(int(sw * 0.88)), Emu(int(sh * 0.78)), "\n".join(lines), size=13)


def _render_grr_chart(records: list[TestRecord], png_path: str, cap: float = 30.0) -> bool:
    """Render a GrR-per-test bar chart (sorted high->low) to ``png_path``.

    Two red dashed reference lines mark the 10 % and 25 % boundaries. The y-axis is capped
    (default 30 %) so the boundary lines stay visible even when one test has a huge GrR;
    bars above the cap are drawn to the cap and annotated with their true value.
    """
    ordered = sorted(
        (r for r in records if r.grr is not None), key=lambda r: r.grr or 0.0, reverse=True
    )
    if not ordered:
        return False
    try:
        import matplotlib
        matplotlib.use("Agg")
        import matplotlib.pyplot as plt
    except Exception as exc:  # noqa: BLE001
        log.warning("matplotlib unavailable, skipping GrR chart: %s", exc)
        return False

    nums = [str(r.number) for r in ordered]
    vals = [float(r.grr or 0.0) for r in ordered]
    high_t, plot_t = config.GRR_HIGH_THRESHOLD, config.GRR_PLOT_THRESHOLD

    def _color(v: float) -> str:
        if v > high_t:
            return "#C00000"   # red -> GrR > 25 %
        if v >= plot_t:
            return "#ED7D31"   # orange -> 10..25 %
        return "#4472C4"       # blue -> < 10 %

    colors = [_color(v) for v in vals]
    disp = [min(v, cap) for v in vals]

    fig, ax = plt.subplots(figsize=(12.6, 5.2), dpi=150)
    x = list(range(len(vals)))
    ax.bar(x, disp, color=colors, width=0.82)
    ax.set_ylim(0, cap)
    for thr in (plot_t, high_t):
        ax.axhline(thr, color="red", linestyle="--", linewidth=1.3)
        ax.text(len(vals) - 0.5, thr, f" {thr:g}%", color="red",
                va="bottom", ha="right", fontsize=9, fontweight="bold")
    for xi, v in zip(x, vals):
        if v > cap:
            ax.text(xi, cap * 0.995, f"{v:.0f}%", ha="center", va="top",
                    fontsize=6.5, rotation=90, color="white", fontweight="bold")
    ax.set_xticks(x)
    # Bigger, adaptive x-axis test-number labels: readable font that shrinks only when
    # there are very many tests (kept bold so the numbers are legible for viewers).
    label_fs = max(5.5, min(9.0, 720.0 / max(1, len(nums))))
    ax.set_xticklabels(nums, rotation=90, fontsize=label_fs, fontweight="bold")
    ax.set_ylabel("GrR %")
    ax.set_title(
        f"GrR% per test (sorted high->low) - y-axis capped at {cap:g}% for readability",
        fontsize=11,
    )
    ax.margins(x=0.004)
    ax.grid(axis="y", color="#DDDDDD", linewidth=0.5)
    ax.set_axisbelow(True)
    fig.tight_layout()
    fig.savefig(png_path)
    plt.close(fig)
    return True


def _slide_grr_summary_all(prs, folder_name: str, records: list[TestRecord]):
    slide = _new_slide(prs)
    _title_bar(slide, prs, f"{folder_name} GrR Summary (all tests)")
    sw, sh = prs.slide_width, prs.slide_height

    with_grr = [r for r in records if r.grr is not None]
    grrs = [r.grr for r in with_grr if r.grr is not None]
    n_plot = sum(1 for g in grrs if g >= config.GRR_PLOT_THRESHOLD)
    n_high = sum(1 for g in grrs if g > config.GRR_HIGH_THRESHOLD)
    n_mid = n_plot - n_high
    mx = max(grrs) if grrs else 0.0
    mn = min(grrs) if grrs else 0.0
    avg = sum(grrs) / len(grrs) if grrs else 0.0

    stats = (
        f"Total tests: {len(records)}     Tests with GrR value: {len(with_grr)}\n"
        f"GrR > {config.GRR_HIGH_THRESHOLD:g}% : {n_high}      "
        f"{config.GRR_PLOT_THRESHOLD:g}% <= GrR <= {config.GRR_HIGH_THRESHOLD:g}% : {n_mid}"
        f"      (GrR >= {config.GRR_PLOT_THRESHOLD:g}% total: {n_plot})\n"
        f"Max GrR: {mx:.1f}%      Mean GrR: {avg:.1f}%      Min GrR: {mn:.1f}%"
    )
    _add_textbox(slide, Emu(int(sw * 0.06)), Emu(int(sh * 0.15)),
                 Emu(int(sw * 0.88)), Emu(int(sh * 0.15)), stats, size=13)

    tmp = os.path.join(tempfile.gettempdir(), f"_grr_all_{os.getpid()}.png")
    if _render_grr_chart(with_grr, tmp):
        slide.shapes.add_picture(tmp, Emu(int(sw * 0.03)), Emu(int(sh * 0.31)),
                                 width=int(sw * 0.94))
        try:
            os.remove(tmp)
        except OSError:
            pass


def _slide_test(prs, folder_name: str, rec: TestRecord, graphs_dir: Path):
    slide = _new_slide(prs)
    sw, sh = prs.slide_width, prs.slide_height
    _title_bar(
        slide, prs,
        f"{folder_name}  TEST {rec.number} - {rec.name}    GrR : {rec.grr:.1f}",
        color=_HIGH if (rec.grr or 0) > config.GRR_HIGH_THRESHOLD else _HEADER,
    )
    scatter = _find_plot(graphs_dir, rec.number, "scatter")
    prob = _find_plot(graphs_dir, rec.number, "prob")
    top = Emu(int(sh * 0.16))
    if scatter is not None:
        slide.shapes.add_picture(str(scatter), Emu(int(sw * 0.02)), top, width=int(sw * 0.47))
    if prob is not None:
        slide.shapes.add_picture(str(prob), Emu(int(sw * 0.51)), top, width=int(sw * 0.47))
    missing = [k for k, p in (("scatter", scatter), ("prob", prob)) if p is None]
    note = _assessment(rec)
    if missing:
        note += f"  (Missing plot image(s): {', '.join(missing)}.)"
    _add_textbox(slide, Emu(int(sw * 0.04)), Emu(int(sh * 0.84)),
                 Emu(int(sw * 0.92)), Emu(int(sh * 0.14)), note, size=12)


# ---------------------------------------------------------------------- entry point
def build_report(
    folder_name: str,
    records: list[TestRecord],
    graphs_dir: Path,
    out_path: Path,
    all_tests: list[TestRecord] | None = None,
    eff_filenames: list[str] | None = None,
) -> Path:
    """Build the PPTX and save it to ``out_path``; returns the saved path.

    ``records`` is the HTML-parsed list. ``all_tests`` (optional) is the authoritative full
    test list from the AMSA results grid; when supplied it drives the high-GrR summary
    (slide 3), the all-tests overview (slide 4) and the per-test detail slides (slide 5+),
    so every test with GrR >= 10 % is shown, sorted highest -> lowest.
    """
    prs = Presentation()
    prs.slide_width = Emu(9144000)   # 10 in
    prs.slide_height = Emu(6858000)  # 7.5 in
    detail = all_tests if all_tests else records

    _t = time.monotonic()
    _slide_title(prs, folder_name)
    if eff_filenames:
        _slide_eff_files(prs, eff_filenames)
    else:
        _slide_placeholder(prs, "Data Description")
    _slide_grr_summary_high(prs, folder_name, detail)
    log.info("[ppt] summary/high slides: %.1fs", time.monotonic() - _t)

    _t = time.monotonic()
    _slide_grr_summary_all(prs, folder_name, all_tests or records)
    log.info("[ppt] grr-all chart slide: %.1fs", time.monotonic() - _t)

    highs = high_grr_tests(detail)
    log.info("[ppt] per-test detail slides: %d tests", len(highs))
    for rec in highs:
        _slide_test(prs, folder_name, rec, graphs_dir)

    out_path.parent.mkdir(parents=True, exist_ok=True)
    _t = time.monotonic()
    prs.save(str(out_path))
    log.info("[ppt] prs.save -> %s: %.1fs", out_path, time.monotonic() - _t)
    # Re-stat AFTER save so the log reflects the file actually on disk (handle already
    # closed by prs.save) -- proves the PPT is fully written & closed, no restart needed.
    try:
        st = os.stat(out_path)
        log.info("Saved AMSA-review PPT: %s (%d bytes, written %s)", out_path, st.st_size,
                 datetime.fromtimestamp(st.st_mtime).strftime("%Y-%m-%d %H:%M:%S"))
    except OSError as exc:
        log.warning("Saved AMSA-review PPT: %s (stat failed: %s)", out_path, exc)
    return out_path
