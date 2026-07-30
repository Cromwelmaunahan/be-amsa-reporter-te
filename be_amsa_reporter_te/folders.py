"""Folder discovery and EFF-file validation for be-amsa-reporter-te.

A valid analysis folder lives directly under :data:`config.EFFDATA_ROOT` and must contain
exactly one EFF file for each of the four required suffixes (``_S1R1``, ``_S1R2``,
``_S2R1``, ``_S2R2``). Anything else (fewer than four EFF files, a missing suffix, or two
or more files sharing the same suffix) is a validation failure the user is asked to fix.
"""
from __future__ import annotations

from dataclasses import dataclass, field
from pathlib import Path

from . import config


@dataclass
class FolderValidation:
    """Outcome of validating one candidate folder.

    ``matched`` maps each required suffix to the single EFF file that carries it (only
    populated when ``ok`` is True).
    """

    folder: Path
    ok: bool
    reasons: list[str] = field(default_factory=list)
    matched: dict[str, Path] = field(default_factory=dict)

    @property
    def ordered_files(self) -> list[Path]:
        """Matched EFF files in canonical add order (S1R1, S1R2, S2R1, S2R2)."""
        return [self.matched[s] for s in config.SUFFIX_ORDER if s in self.matched]


def list_effdata_folders() -> list[str]:
    """Return the names of the sub-folders directly under ``effdata`` (sorted)."""
    root = config.EFFDATA_ROOT
    if not root.is_dir():
        raise FileNotFoundError(f"effdata root not found: {root}")
    return sorted(p.name for p in root.iterdir() if p.is_dir())


def resolve_folder(name_or_path: str) -> Path:
    """Resolve a user selection (folder name or full path) to a path under ``effdata``."""
    candidate = Path(name_or_path)
    if candidate.is_absolute():
        return candidate
    return config.EFFDATA_ROOT / name_or_path.strip().strip("\\/").strip()


def _eff_files(folder: Path) -> list[Path]:
    ext = config.EFF_EXT.lower()
    return sorted(p for p in folder.iterdir() if p.is_file() and p.suffix.lower() == ext)


def _suffix_of(stem: str) -> str | None:
    """Return the required suffix a filename stem ends with, or ``None``."""
    upper = stem.upper()
    for suffix in config.SUFFIX_ORDER:
        if upper.endswith(suffix.upper()):
            return suffix
    return None


def validate_folder(folder: Path) -> FolderValidation:
    """Validate that ``folder`` holds exactly one EFF file per required suffix."""
    result = FolderValidation(folder=folder, ok=False)
    if not folder.is_dir():
        result.reasons.append(f"Folder does not exist: {folder}")
        return result

    eff_files = _eff_files(folder)
    if len(eff_files) < len(config.SUFFIX_ORDER):
        result.reasons.append(
            f"Found {len(eff_files)} EFF file(s); at least "
            f"{len(config.SUFFIX_ORDER)} are required."
        )

    by_suffix: dict[str, list[Path]] = {s: [] for s in config.SUFFIX_ORDER}
    for path in eff_files:
        suffix = _suffix_of(path.stem)
        if suffix is not None:
            by_suffix[suffix].append(path)

    for suffix in config.SUFFIX_ORDER:
        hits = by_suffix[suffix]
        if not hits:
            result.reasons.append(f"Missing an EFF file ending with '{suffix}'.")
        elif len(hits) > 1:
            names = ", ".join(p.name for p in hits)
            result.reasons.append(
                f"Multiple EFF files end with '{suffix}': {names}. Exactly one is required."
            )
        else:
            result.matched[suffix] = hits[0]

    result.ok = not result.reasons and len(result.matched) == len(config.SUFFIX_ORDER)
    return result


def validation_message(result: FolderValidation) -> str:
    """Human-readable, actionable message for a failed validation."""
    header = f"The folder '{result.folder.name}' is not ready for AMSA analysis:"
    bullets = "\n".join(f"  - {reason}" for reason in result.reasons)
    footer = (
        "\nPlease correct the folder so it contains exactly four EFF files, one ending "
        "with each of _S1R1, _S1R2, _S2R1 and _S2R2, then try again."
    )
    return f"{header}\n{bullets}{footer}"
