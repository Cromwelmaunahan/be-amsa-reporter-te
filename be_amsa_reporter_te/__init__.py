"""be-amsa-reporter-te: MCP server that drives the AMSA 5.1 desktop app end-to-end.

On the chat trigger "create a backend amsa report" the server validates a user-selected
``effdata`` sub-folder (which must contain exactly one each of the ``_S1R1``, ``_S1R2``,
``_S2R1`` and ``_S2R2`` EFF files), drives AMSA 5.1 to run the analysis, marks Scatter +
Probability plots for every test whose GrR is >= 10 %, writes the HTML report, and then
builds a PowerPoint summary into ``Copilot_BE_AMSA/generatedppt``.

Refactored/optimized successor to ``be-amsa-manager-te``: only the proven, active
automation path is kept, the whole pipeline runs on a worker thread behind a watchdog
timeout so the chat can never hang, and the EFF/report I/O is staged on local disk to
avoid slow SMB round-trips.
"""

__all__ = ["config", "folders", "amsa_driver", "html_report", "ppt_report", "server"]
