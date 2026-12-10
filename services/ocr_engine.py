"""Local CPU OCR integration via the Tesseract CLI."""

from __future__ import annotations

import csv
import io
import os
import shutil
import subprocess
import uuid
from pathlib import Path
from typing import Optional

from PIL import Image, UnidentifiedImageError

from services.models import DocumentReadResult, OcrAvailability

DEFAULT_MAX_PIXELS = 25_000_000  # ~5000x5000 cap to keep CPU/RAM bounded
DEFAULT_MAX_DIMENSION = 8000
DEFAULT_OCR_TIMEOUT_SECONDS = 30

COMMON_WINDOWS_TESSERACT_PATHS = (
    Path(r"C:\Program Files\Tesseract-OCR\tesseract.exe"),
    Path(r"C:\Program Files (x86)\Tesseract-OCR\tesseract.exe"),
)


def find_tesseract_executable(explicit_path: Optional[str] = None) -> Optional[Path]:
    """Locate tesseract.exe from explicit path, PATH, or standard Windows install dirs."""
    if explicit_path:
        candidate = Path(explicit_path)
        return candidate if candidate.is_file() else None

    env_path = os.environ.get("TESSERACT_CMD")
    if env_path:
        candidate = Path(env_path)
        if candidate.is_file():
            return candidate

    from_path = shutil.which("tesseract")
    if from_path:
        return Path(from_path)

    for candidate in COMMON_WINDOWS_TESSERACT_PATHS:
        if candidate.is_file():
            return candidate

    local_appdata = os.environ.get("LOCALAPPDATA")
    if local_appdata:
        candidate = Path(local_appdata) / "Programs" / "Tesseract-OCR" / "tesseract.exe"
        if candidate.is_file():
            return candidate

    return None


def _select_preferred_language(languages: tuple[str, ...]) -> Optional[str]:
    """Choose Indonesian+English when both exist, otherwise Indonesian or English."""
    lang_set = set(languages)
    if "ind" in lang_set and "eng" in lang_set:
        return "ind+eng"
    if "ind" in lang_set:
        return "ind"
    if "eng" in lang_set:
        return "eng"
    return None


def check_ocr_availability(
    tesseract_path: Optional[str] = None,
    tessdata_dir: Optional[str] = None,
    timeout_seconds: int = 10,
) -> OcrAvailability:
    """Verify that the local Tesseract executable and language data actually work."""
    exe = find_tesseract_executable(tesseract_path)
    if exe is None:
        return OcrAvailability(
            available=False,
            executable=None,
            version=None,
            languages=(),
            preferred_lang=None,
            tessdata_dir=Path(tessdata_dir) if tessdata_dir else None,
            reason="OCR_UNAVAILABLE",
        )

    tessdata_path = Path(tessdata_dir) if tessdata_dir else None
    if tessdata_path is not None and not tessdata_path.is_dir():
        return OcrAvailability(
            available=False,
            executable=exe,
            version=None,
            languages=(),
            preferred_lang=None,
            tessdata_dir=tessdata_path,
            reason="OCR_TESSDATA_MISSING",
        )

    try:
        ver_proc = subprocess.run(
            [str(exe), "--version"],
            capture_output=True,
            text=True,
            timeout=timeout_seconds,
            check=False,
        )
    except (OSError, subprocess.SubprocessError):
        return OcrAvailability(
            available=False,
            executable=exe,
            version=None,
            languages=(),
            preferred_lang=None,
            tessdata_dir=tessdata_path,
            reason="OCR_UNAVAILABLE",
        )

    if ver_proc.returncode != 0:
        return OcrAvailability(
            available=False,
            executable=exe,
            version=None,
            languages=(),
            preferred_lang=None,
            tessdata_dir=tessdata_path,
            reason="OCR_UNAVAILABLE",
        )

    version_line = (ver_proc.stdout or ver_proc.stderr).splitlines()[0].strip() if (ver_proc.stdout or ver_proc.stderr) else "unknown"

    langs_cmd = [str(exe), "--list-langs"]
    if tessdata_path is not None:
        langs_cmd.extend(["--tessdata-dir", str(tessdata_path)])

    try:
        lang_proc = subprocess.run(
            langs_cmd,
            capture_output=True,
            text=True,
            timeout=timeout_seconds,
            check=False,
        )
    except (OSError, subprocess.SubprocessError):
        return OcrAvailability(
            available=False,
            executable=exe,
            version=version_line,
            languages=(),
            preferred_lang=None,
            tessdata_dir=tessdata_path,
            reason="OCR_LANG_CHECK_FAILED",
        )

    if lang_proc.returncode != 0:
        return OcrAvailability(
            available=False,
            executable=exe,
            version=version_line,
            languages=(),
            preferred_lang=None,
            tessdata_dir=tessdata_path,
            reason="OCR_LANG_CHECK_FAILED",
        )

    raw_lines = [line.strip() for line in (lang_proc.stdout or "").splitlines() if line.strip()]
    languages = tuple(
        line for line in raw_lines
        if not line.lower().startswith("list of available languages")
    )
    preferred = _select_preferred_language(languages)
    if preferred is None:
        return OcrAvailability(
            available=False,
            executable=exe,
            version=version_line,
            languages=languages,
            preferred_lang=None,
            tessdata_dir=tessdata_path,
            reason="OCR_LANGUAGE_DATA_MISSING",
        )

    return OcrAvailability(
        available=True,
        executable=exe,
        version=version_line,
        languages=languages,
        preferred_lang=preferred,
        tessdata_dir=tessdata_path,
        reason="",
    )


def validate_image_file(
    image_path: Path,
    max_pixels: int = DEFAULT_MAX_PIXELS,
    max_dimension: int = DEFAULT_MAX_DIMENSION,
) -> Optional[tuple[str, str]]:
    """Validate image readability and dimensions. Returns (status, reason) on error, else None."""
    try:
        with Image.open(image_path) as img:
            width, height = img.size
            img.verify()
    except (UnidentifiedImageError, OSError, ValueError):
        return ("ERROR", "IMAGE_UNREADABLE")

    if width <= 0 or height <= 0:
        return ("ERROR", "IMAGE_INVALID_DIMENSIONS")
    if width > max_dimension or height > max_dimension or (width * height) > max_pixels:
        return ("ERROR", "IMAGE_SIZE_LIMIT_EXCEEDED")
    return None


def _preprocess_table_image(image_path: Path, output_path: Path) -> None:
    """Remove colored cell fills and long gridlines, upscaling before thresholding.

    Colored backgrounds (e.g. red/green summary cells) and dark table borders
    degrade Tesseract binarization. Erasing long dark border lines, upscaling 3x
    with LANCZOS while anti-aliasing is intact, and then thresholding (< 140)
    keeps small bold text sharp while turning colored fills pure white.
    """
    with Image.open(image_path) as raw:
        gray = raw.convert("L")
        width, height = gray.size
        pixels = gray.load()

        # Erase long horizontal dark table borders (>= 20% of image width).
        min_h_run = max(80, int(width * 0.20))
        for y in range(height):
            run_start = -1
            for x in range(width + 1):
                is_dark = x < width and pixels[x, y] < 100
                if is_dark and run_start < 0:
                    run_start = x
                elif not is_dark and run_start >= 0:
                    if (x - run_start) >= min_h_run:
                        for rx in range(run_start, x):
                            pixels[rx, y] = 255
                    run_start = -1

        # Erase long vertical dark table borders (>= 8% of image height).
        min_v_run = max(35, int(height * 0.08))
        for x in range(width):
            run_start = -1
            for y in range(height + 1):
                is_dark = y < height and pixels[x, y] < 100
                if is_dark and run_start < 0:
                    run_start = y
                elif not is_dark and run_start >= 0:
                    if (y - run_start) >= min_v_run:
                        for ry in range(run_start, y):
                            pixels[x, ry] = 255
                    run_start = -1

        upscaled = gray.resize((width * 3, height * 3), Image.Resampling.LANCZOS)
        bw = upscaled.point(lambda p: 0 if p < 140 else 255, mode="L")
        bw.save(output_path)


def _group_tsv_into_visual_rows(tsv_output: str, y_tolerance: float = 30.0) -> str:
    """Group Tesseract TSV word boxes into left-to-right horizontal lines."""
    reader = csv.DictReader(io.StringIO(tsv_output), delimiter="\t")
    rows: list[list[object]] = []
    for item in reader:
        txt = (item.get("text") or "").strip()
        if not txt:
            continue
        try:
            left = int(item["left"])
            top = int(item["top"])
            height = int(item["height"])
        except (KeyError, TypeError, ValueError):
            continue
        y_mid = top + height / 2.0
        placed = False
        for row in rows:
            if abs(row[0] - y_mid) <= y_tolerance:
                row[1].append((left, txt))
                placed = True
                break
        if not placed:
            rows.append([y_mid, [(left, txt)]])

    return "\n".join(
        " ".join(tok for _, tok in sorted(row[1], key=lambda item: item[0]))
        for row in sorted(rows, key=lambda r: r[0])
    ).strip()


def _looks_like_payment_table(text: str) -> bool:
    """Return True if initial OCR text suggests a structured payment summary table."""
    low = text.lower()
    return (
        "pembayaran rutin" in low
        or ("tagihan" in low and ("belum lunas" in low or "lunas" in low or "total" in low))
    )


def ocr_table_image_preprocessed(
    image_path: Path,
    availability: OcrAvailability,
    temp_root: Path,
    timeout_seconds: int = DEFAULT_OCR_TIMEOUT_SECONDS,
) -> str:
    """Run gridline-removed, background-cleaned Tesseract TSV OCR for table screenshots."""
    if not availability.available or availability.executable is None or not availability.preferred_lang:
        return ""

    run_dir = temp_root / f"table_{uuid.uuid4().hex[:12]}"
    tmp_png = run_dir / "preprocessed.png"
    try:
        run_dir.mkdir(parents=True, exist_ok=True)
        _preprocess_table_image(image_path, tmp_png)
        cmd = [
            str(availability.executable),
            str(tmp_png),
            "stdout",
            "-l",
            availability.preferred_lang,
            "--psm",
            "6",
            "tsv",
        ]
        if availability.tessdata_dir is not None:
            cmd.extend(["--tessdata-dir", str(availability.tessdata_dir)])
        proc = subprocess.run(
            cmd,
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            timeout=timeout_seconds,
            check=False,
        )
        if proc.returncode != 0 or not proc.stdout:
            return ""
        return _group_tsv_into_visual_rows(proc.stdout)
    except (OSError, subprocess.SubprocessError):
        return ""
    finally:
        try:
            if tmp_png.exists():
                tmp_png.unlink()
        except OSError:
            pass
        try:
            shutil.rmtree(run_dir, ignore_errors=True)
        except OSError:
            pass


def ocr_image_file(
    image_path: Path,
    availability: OcrAvailability,
    timeout_seconds: int = DEFAULT_OCR_TIMEOUT_SECONDS,
    max_pixels: int = DEFAULT_MAX_PIXELS,
    max_dimension: int = DEFAULT_MAX_DIMENSION,
    temp_root: Optional[Path] = None,
) -> DocumentReadResult:
    """Run local Tesseract OCR on a single validated image file."""
    validation_error = validate_image_file(
        image_path,
        max_pixels=max_pixels,
        max_dimension=max_dimension,
    )
    if validation_error is not None:
        status, reason = validation_error
        return DocumentReadResult(
            text="",
            read_method="NONE",
            status_override=status,
            reason=reason,
        )

    if not availability.available or availability.executable is None or not availability.preferred_lang:
        return DocumentReadResult(
            text="",
            read_method="NONE",
            status_override="NEEDS_REVIEW",
            reason=availability.reason or "OCR_UNAVAILABLE",
        )

    cmd = [
        str(availability.executable),
        str(image_path),
        "stdout",
        "-l",
        availability.preferred_lang,
    ]
    if availability.tessdata_dir is not None:
        cmd.extend(["--tessdata-dir", str(availability.tessdata_dir)])

    try:
        proc = subprocess.run(
            cmd,
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            timeout=timeout_seconds,
            check=False,
        )
    except subprocess.TimeoutExpired:
        return DocumentReadResult(
            text="",
            read_method="OCR",
            status_override="NEEDS_REVIEW",
            reason="OCR_TIMEOUT",
        )
    except OSError:
        return DocumentReadResult(
            text="",
            read_method="NONE",
            status_override="ERROR",
            reason="OCR_EXECUTION_FAILED",
        )

    if proc.returncode != 0:
        return DocumentReadResult(
            text="",
            read_method="OCR",
            status_override="ERROR",
            reason="OCR_EXECUTION_FAILED",
        )

    extracted = (proc.stdout or "").strip()
    if not any(ch.isalnum() for ch in extracted):
        return DocumentReadResult(
            text="",
            read_method="OCR",
            status_override="NEEDS_REVIEW",
            reason="NO_READABLE_TEXT",
        )

    # For table screenshots with colored cells/borders, run a cleaned TSV pass
    # so horizontal label-value rows (e.g. Belum Lunas / Lunas totals) stay intact.
    if temp_root is not None and _looks_like_payment_table(extracted):
        table_text = ocr_table_image_preprocessed(
            image_path=image_path,
            availability=availability,
            temp_root=temp_root,
            timeout_seconds=timeout_seconds,
        )
        if table_text:
            extracted = f"{extracted}\n\n--- TABLE_ROWS ---\n{table_text}"

    return DocumentReadResult(
        text=extracted,
        read_method="OCR",
        pages_total=1,
        pages_text=0,
        pages_ocr=1,
    )
