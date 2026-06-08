"""Legacy Office format conversion helpers.

This module converts legacy/edge Office formats into parser-friendly modern
formats before translation:
- .xls, .xlsb, .csv -> .xlsx
- .doc -> .docx
- .ppt -> .pptx

Primary backend:
- Microsoft Office COM automation via PowerShell (best fidelity)

Fallback backend:
- CSV -> XLSX via Python stdlib + openpyxl
"""

from __future__ import annotations

import csv
import shutil
import subprocess
import uuid
from pathlib import Path
from typing import Optional, Tuple

from openpyxl import Workbook

from utils.logger import get_logger

logger = get_logger(__name__)


class LegacyConversionError(RuntimeError):
    """Raised when a legacy source file cannot be converted."""


class LegacyConverter:
    """Converts legacy file extensions to modern OpenXML formats."""

    EXCEL_LEGACY_EXTS = {".xls", ".xlsb", ".csv"}
    WORD_LEGACY_EXTS = {".doc"}
    PPT_LEGACY_EXTS = {".ppt"}

    @staticmethod
    def prepare_for_parser(file_path: str) -> Tuple[str, Optional[str], Optional[str]]:
        """Prepare input file for parser.

        Args:
            file_path: Original input file path.

        Returns:
            tuple(prepared_path, output_ext, temp_dir)
                prepared_path: path to feed parser
                output_ext: preferred output extension (e.g. ".xlsx"), or None
                temp_dir: temp directory to clean up, or None
        """
        path = Path(file_path)
        ext = path.suffix.lower()

        if ext not in (
            LegacyConverter.EXCEL_LEGACY_EXTS
            | LegacyConverter.WORD_LEGACY_EXTS
            | LegacyConverter.PPT_LEGACY_EXTS
        ):
            return file_path, None, None

        temp_root = Path.cwd() / "tmp_conversion"
        temp_root.mkdir(parents=True, exist_ok=True)
        temp_dir = temp_root / f"wi_legacy_convert_{uuid.uuid4().hex}"
        temp_dir.mkdir(parents=True, exist_ok=False)
        try:
            if ext in LegacyConverter.EXCEL_LEGACY_EXTS:
                out_path = temp_dir / f"{path.stem}.xlsx"
                if ext == ".csv":
                    LegacyConverter._convert_csv_to_xlsx(path, out_path)
                else:
                    LegacyConverter._convert_with_excel_com(path, out_path)
                return str(out_path), ".xlsx", str(temp_dir)

            if ext in LegacyConverter.WORD_LEGACY_EXTS:
                out_path = temp_dir / f"{path.stem}.docx"
                LegacyConverter._convert_with_word_com(path, out_path)
                return str(out_path), ".docx", str(temp_dir)

            if ext in LegacyConverter.PPT_LEGACY_EXTS:
                out_path = temp_dir / f"{path.stem}.pptx"
                LegacyConverter._convert_with_powerpoint_com(path, out_path)
                return str(out_path), ".pptx", str(temp_dir)

            # Defensive fallback: should not be hit.
            return file_path, None, None
        except Exception:
            shutil.rmtree(temp_dir, ignore_errors=True)
            raise

    @staticmethod
    def cleanup_temp_dir(temp_dir: Optional[str]) -> None:
        if not temp_dir:
            return
        shutil.rmtree(temp_dir, ignore_errors=True)

    @staticmethod
    def _convert_csv_to_xlsx(input_path: Path, output_path: Path) -> None:
        rows = LegacyConverter._read_csv_rows(input_path)
        workbook = Workbook()
        sheet = workbook.active
        sheet.title = input_path.stem[:31] or "Sheet1"

        for row_index, row in enumerate(rows, start=1):
            for col_index, value in enumerate(row, start=1):
                sheet.cell(row=row_index, column=col_index, value=value)

        output_path.parent.mkdir(parents=True, exist_ok=True)
        workbook.save(output_path)
        logger.info("Converted CSV to XLSX: %s -> %s", input_path, output_path)

    @staticmethod
    def _read_csv_rows(input_path: Path) -> list[list[str]]:
        encodings = ("utf-8-sig", "cp949", "euc-kr", "latin-1")
        last_error: Exception | None = None

        for encoding in encodings:
            try:
                with input_path.open("r", encoding=encoding, newline="") as csv_file:
                    sample = csv_file.read(4096)
                    csv_file.seek(0)
                    try:
                        dialect = csv.Sniffer().sniff(sample or ",")
                    except csv.Error:
                        dialect = csv.excel
                    return [row for row in csv.reader(csv_file, dialect)]
            except Exception as exc:  # noqa: PERF203
                last_error = exc

        raise LegacyConversionError(
            f"Failed to read CSV file with known encodings: {input_path}"
        ) from last_error

    @staticmethod
    def _convert_with_excel_com(input_path: Path, output_path: Path) -> None:
        script = (
            "$ErrorActionPreference='Stop';"
            f"$in='{LegacyConverter._ps_quote(str(input_path.resolve()))}';"
            f"$out='{LegacyConverter._ps_quote(str(output_path.resolve()))}';"
            "$excel=$null;$book=$null;"
            "try{"
            "$excel=New-Object -ComObject Excel.Application;"
            "$excel.Visible=$false;"
            "$excel.DisplayAlerts=$false;"
            "$book=$excel.Workbooks.Open($in);"
            "$book.SaveAs($out,51);"
            "}finally{"
            "if($book -ne $null){$book.Close($false)};"
            "if($excel -ne $null){$excel.Quit()};"
            "}"
        )
        LegacyConverter._run_powershell(script, "Excel COM conversion")
        if not output_path.exists():
            raise LegacyConversionError(f"Excel conversion produced no file: {output_path}")
        logger.info("Converted Excel legacy file: %s -> %s", input_path, output_path)

    @staticmethod
    def _convert_with_word_com(input_path: Path, output_path: Path) -> None:
        script = (
            "$ErrorActionPreference='Stop';"
            f"$in='{LegacyConverter._ps_quote(str(input_path.resolve()))}';"
            f"$out='{LegacyConverter._ps_quote(str(output_path.resolve()))}';"
            "$word=$null;$doc=$null;"
            "try{"
            "$word=New-Object -ComObject Word.Application;"
            "$word.Visible=$false;"
            "$word.DisplayAlerts=0;"
            "$doc=$word.Documents.Open($in,$false,$true);"
            "$doc.SaveAs2($out,16);"
            "}finally{"
            "if($doc -ne $null){$doc.Close($false)};"
            "if($word -ne $null){$word.Quit()};"
            "}"
        )
        LegacyConverter._run_powershell(script, "Word COM conversion")
        if not output_path.exists():
            raise LegacyConversionError(f"Word conversion produced no file: {output_path}")
        logger.info("Converted Word legacy file: %s -> %s", input_path, output_path)

    @staticmethod
    def _convert_with_powerpoint_com(input_path: Path, output_path: Path) -> None:
        script = (
            "$ErrorActionPreference='Stop';"
            f"$in='{LegacyConverter._ps_quote(str(input_path.resolve()))}';"
            f"$out='{LegacyConverter._ps_quote(str(output_path.resolve()))}';"
            "$ppt=$null;$pres=$null;"
            "try{"
            "$ppt=New-Object -ComObject PowerPoint.Application;"
            "$pres=$ppt.Presentations.Open($in,$true,$false,$false);"
            "$pres.SaveAs($out,24);"
            "}finally{"
            "if($pres -ne $null){$pres.Close()};"
            "if($ppt -ne $null){$ppt.Quit()};"
            "}"
        )
        LegacyConverter._run_powershell(script, "PowerPoint COM conversion")
        if not output_path.exists():
            raise LegacyConversionError(
                f"PowerPoint conversion produced no file: {output_path}"
            )
        logger.info("Converted PowerPoint legacy file: %s -> %s", input_path, output_path)

    @staticmethod
    def _run_powershell(script: str, context: str) -> None:
        command = [
            "powershell",
            "-NoProfile",
            "-ExecutionPolicy",
            "Bypass",
            "-Command",
            script,
        ]
        result = subprocess.run(
            command,
            capture_output=True,
            text=True,
            check=False,
        )
        if result.returncode != 0:
            stderr = (result.stderr or "").strip()
            stdout = (result.stdout or "").strip()
            detail = stderr or stdout or "unknown error"
            raise LegacyConversionError(
                f"{context} failed. Ensure Microsoft Office is installed. Detail: {detail}"
            )

    @staticmethod
    def _ps_quote(value: str) -> str:
        return value.replace("'", "''")
