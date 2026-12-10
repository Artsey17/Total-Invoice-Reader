"""Input selection and path boundary validation for local batch runs."""

from __future__ import annotations

import os
import stat
from pathlib import Path
from typing import Iterable, Optional

from services.models import SelectedInput

FORMAT_EXTENSIONS: dict[str, tuple[str, ...]] = {
    "PDF": (".pdf",),
    "JPG": (".jpg", ".jpeg"),
    "PNG": (".png",),
}


def is_symlink_or_junction(path: Path) -> bool:
    """Return True if path (or any Windows reparse point) is a symlink or junction."""
    try:
        if path.is_symlink():
            return True
        st = os.lstat(path)
        file_attrs = getattr(st, "st_file_attributes", 0)
        reparse_flag = getattr(stat, "FILE_ATTRIBUTE_REPARSE_POINT", 0x0400)
        return bool(file_attrs & reparse_flag)
    except OSError:
        return True


def _has_unsafe_link_in_chain(target: Path, boundary: Path) -> bool:
    """Check target and intermediate parents up to boundary for symlinks/junctions."""
    current = target
    while True:
        if is_symlink_or_junction(current):
            return True
        if current == boundary or current.parent == current:
            break
        current = current.parent
    return False


def validate_input_directory(input_dir: Path) -> Path:
    """Validate that the input directory exists, is a real directory, and is not a link."""
    if not input_dir.exists():
        raise FileNotFoundError(f"Input directory does not exist: {input_dir}")
    if is_symlink_or_junction(input_dir):
        raise ValueError(f"Input directory cannot be a symlink or junction: {input_dir}")
    if not input_dir.is_dir():
        raise ValueError(f"Input path is not a directory: {input_dir}")
    return input_dir.resolve()


def validate_input_file(
    candidate: Path,
    input_dir: Path,
    expected_format: str,
) -> SelectedInput:
    """Validate a single file stays inside input_dir, is a regular file, and matches format."""
    boundary = validate_input_directory(input_dir)
    if not candidate.is_absolute():
        candidate = boundary / candidate

    if not candidate.exists():
        raise FileNotFoundError(f"Missing {expected_format} file: {candidate.name}")

    if _has_unsafe_link_in_chain(candidate, boundary):
        raise ValueError(f"Symlinks and junctions are not allowed: {candidate.name}")

    resolved = candidate.resolve()
    try:
        resolved.relative_to(boundary)
    except ValueError as exc:
        raise ValueError(
            f"Path resolves outside the input directory: {candidate.name}"
        ) from exc

    if not resolved.is_file():
        raise ValueError(f"Input must be a regular file: {candidate.name}")

    allowed = FORMAT_EXTENSIONS[expected_format]
    if resolved.suffix.lower() not in allowed:
        raise ValueError(
            f"File {resolved.name} does not match expected {expected_format} extension ({', '.join(allowed)})."
        )

    return SelectedInput(
        path=resolved,
        filename=resolved.name,
        format=expected_format,
    )


def _discover_single_candidate(
    input_dir: Path,
    expected_format: str,
    extensions: Iterable[str],
) -> SelectedInput:
    """Find exactly one regular file matching extensions in input_dir (non-recursive)."""
    ext_set = {ext.lower() for ext in extensions}
    matches: list[Path] = []
    for entry in sorted(input_dir.iterdir(), key=lambda p: p.name.lower()):
        if entry.suffix.lower() not in ext_set:
            continue
        if is_symlink_or_junction(entry):
            raise ValueError(
                f"Rejected symlink or junction in input directory: {entry.name}"
            )
        if entry.is_file():
            matches.append(entry)

    if len(matches) == 0:
        raise FileNotFoundError(
            f"Missing required {expected_format} input in {input_dir}. "
            f"Supply one file with extension {', '.join(sorted(ext_set))}."
        )
    if len(matches) > 1:
        names = ", ".join(p.name for p in matches)
        raise ValueError(
            f"Multiple {expected_format} candidates found ({names}). "
            f"Pass an explicit --{expected_format.lower()} path."
        )

    return validate_input_file(matches[0], input_dir, expected_format)


def select_batch_inputs(
    input_dir: Path,
    pdf: Optional[str] = None,
    jpg: Optional[str] = None,
    png: Optional[str] = None,
) -> list[SelectedInput]:
    """Select and validate exactly one PDF, one JPG/JPEG, and one PNG."""
    boundary = validate_input_directory(input_dir)
    explicit = {"PDF": pdf, "JPG": jpg, "PNG": png}
    selected: list[SelectedInput] = []

    for fmt in ("PDF", "JPG", "PNG"):
        raw = explicit[fmt]
        if raw:
            selected.append(validate_input_file(Path(raw), boundary, fmt))
        else:
            selected.append(
                _discover_single_candidate(boundary, fmt, FORMAT_EXTENSIONS[fmt])
            )

    return selected
