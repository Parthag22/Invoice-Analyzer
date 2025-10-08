"""GUI-driven PDF to Excel extraction with GPT-4.1 structured output.

This version provides a simple desktop interface for selecting a folder of
DEWA-style invoice PDFs and running GPT-4.1 (snapshot 2025-04-14) to
extract structured data into an Excel workbook. It supports high levels
of concurrency to scale toward large batches (e.g., 1000 PDFs) while
writing workbook updates sequentially.
"""

from __future__ import annotations

import json
import logging
import os
import queue
import re
import threading
from concurrent.futures import ThreadPoolExecutor, as_completed
from pathlib import Path
from typing import TYPE_CHECKING, Any, Dict, List, Optional, Tuple

import tkinter as tk
from tkinter import filedialog, messagebox, ttk

from dotenv import load_dotenv
from openpyxl import Workbook, load_workbook

if TYPE_CHECKING:  # pragma: no cover
    from openpyxl.worksheet.worksheet import Worksheet
from openpyxl.worksheet.worksheet import Worksheet
from pydantic import BaseModel, Field

try:
    from openai import OpenAI
except ImportError as exc:  # pragma: no cover
    raise RuntimeError("openai package is required for app_v3") from exc


LOGGER = logging.getLogger(__name__)
MODEL_NAME = "gpt-5-2025-08-07"
LLM_SYSTEM_PROMPT = (
    "You are an expert utility-bill analyst. Your job is to read DEWA "
    "utility invoices and emit a structured JSON object capturing key fields. "
    "Use the provided PDF (user_data file) to extract precise values and "
    "identify every distinct utility meter (e.g., electricity, water, gas). "
    "Ensure that each meter is analysed separately so that downstream "
    "automation can create one spreadsheet row per meter. "
    "Here is a sample table that exists only to illustrate the column headers "
    "and the kinds of values typically expected; do not reuse any of these "
    "sample values in your response, they are only examples.\n"
    "File name\tMonth\tAccount Number\tName of Asset\tPremise Number\tPremise Type\t"
    "Type of Meter\tConsumption units\tMeter number(s)\tCurent Reading\tPrevious reading\t"
    "Multiplication factor(MF)\tSub meters consumption\tConsumption\tMeter Service Charge\t"
    "Sub total\tVAT\tTotal\tExtraction Method\tComment\n"
    "002009860772.pdf\tMarch 2025\t2009860772\tGLOBAL VILLAGE\t600990672\tDUBAI SHOPPING FESTIVAL\t"
    "\tKilowatt Hours(kWh)\t['1900002H']\t34423\t33265\t1000\t69832\t1088168\t40\t"
    "478213.92\t23910.7\t502124.62\tgpt-4.1 | gpt-4.1-2025-04-14\tDemand charges spiked 15% versus prior period due to seasonal peak.\n"
    "003001358791.pdf\tFebruary 2025\t3001358791\t513-SAIH SHUAIB 1,N 24.91669; E 55.00856\t"
    "513880062\tLAND LORD SERVICE\tWater\tImperial Gallons(IG)\t['17E0400430']\t39801\t30150\t"
    "220\t\t2123220\t18\t108132.22\t5406.61\t113538.83\tgpt-4.1 | gpt-4.1-2025-04-14\tLate fees was a significant item in this invoice.\n"
    "When the exact metric exists with the same name in the PDF, use that. If an exact "
    "match is missing, map the value that clearly represents the same concept. If no "
    "relevant value is present, leave the field blank. Surface any peculiarities, anomalies, "
    "manual adjustments, or missing data in the comment field as one concise sentence."
    "capabilities and internal reasoning to inspect the PDF and validate extracted "
    "fields. Always return JSON with top-level keys for the shared "
    "invoice metadata and an array called meters that contains one object per utility "
    "meter, with meter_count equal to the number of meter objects. Each meter object "
    "must populate meter-specific values (type_of_meter, consumption_units, "
    "meter_numbers, current_reading, previous_reading, multiplication_factor, "
    "sub_meters_consumption, consumption, meter_service_charge, sub_total, vat, total, "
    "comment)."
)
USER_PROMPT = (
    "Attached is a DEWA PDF invoice as an input_file. Read it carefully and "
    "return only a JSON object with these keys (null if missing): month, "
    "account_number, name_of_asset, premise_number, premise_type, meter_count, "
    "meters, invoice_number, issue_date, period_start, period_end. The meters array "
    "must contain one object per distinct utility meter and meter_count must equal "
    "the array length. Each meter object must include: type_of_meter, "
    "consumption_units, meter_numbers, current_reading, previous_reading, "
    "multiplication_factor, sub_meters_consumption, consumption, meter_service_charge, "
    "sub_total, vat, total, comment. Summarise any notable peculiarity from the invoice "
    "(e.g., estimates, adjustments, missing readings, large variances) in comment as a "
    "single clear sentence."
)

MAX_ATTEMPTS = 3
WORKBOOK_HEADERS = [
    "File name",
    "Month",
    "Account Number",
    "Name of Asset",
    "Premise Number ",
    "Premise Type",
    "Type of Meter",
    "Consumption units",
    "Meter number(s)",
    "Curent Reading",
    "Previous reading",
    "Multiplication factor(MF)",
    "Sub meters consumption",
    "Consumption",
    "Meter Service Charge",
    "Sub total",
    "VAT",
    "Total",
    "Extraction Method",
    "Comment",
]


class InvoiceRecord(BaseModel):
    month: Optional[str] = Field(None)
    account_number: str
    name_of_asset: str
    premise_number: Optional[str] = None
    premise_type: Optional[str] = None
    type_of_meter: Optional[str] = None
    consumption_units: Optional[str] = None
    meter_numbers: Optional[str] = None
    current_reading: Optional[float] = None
    previous_reading: Optional[float] = None
    multiplication_factor: Optional[float] = None
    sub_meters_consumption: Optional[float] = None
    consumption: Optional[float] = None
    meter_service_charge: Optional[float] = None
    sub_total: Optional[float] = None
    vat: Optional[float] = None
    total: Optional[float] = None
    invoice_number: Optional[str] = None
    issue_date: Optional[str] = None
    period_start: Optional[str] = None
    period_end: Optional[str] = None
    extraction_method: Optional[str] = None
    comment: Optional[str] = None


def load_env() -> None:
    load_dotenv()
    base_url = os.getenv("openai_base_url")
    if base_url:
        os.environ.setdefault("OPENAI_API_BASE", base_url)
        os.environ.setdefault("OPENAI_BASE_URL", base_url)
    api_key = os.getenv("openai_api_key")
    if api_key:
        os.environ.setdefault("OPENAI_API_KEY", api_key)


def _ensure_workbook_header(ws: "Worksheet") -> None:
    if ws.max_row == 0:
        ws.append(WORKBOOK_HEADERS)
        return

    header_cells = next(ws.iter_rows(min_row=1, max_row=1))
    current_header = [cell.value for cell in header_cells]

    if not current_header:
        for idx, label in enumerate(WORKBOOK_HEADERS, start=1):
            ws.cell(row=1, column=idx, value=label)
        return

    current_header_trimmed = current_header[: len(WORKBOOK_HEADERS)]
    if current_header_trimmed == WORKBOOK_HEADERS:
        return

    # Handle legacy workbook without File name column
    if (
        len(current_header_trimmed) == len(WORKBOOK_HEADERS) - 1
        and current_header_trimmed[0] == "Month"
    ):
        ws.insert_cols(1)

    for idx, label in enumerate(WORKBOOK_HEADERS, start=1):
        ws.cell(row=1, column=idx, value=label)


def _load_workbook(path: Path) -> Workbook:
    if path.exists():
        wb = load_workbook(path)
        ws = wb.active
        _ensure_workbook_header(ws)
    else:
        wb = Workbook()
        ws = wb.active
        ws.title = "Sheet1"
        ws.append(WORKBOOK_HEADERS)
    return wb


def append_record(record: InvoiceRecord, workbook_path: Path, file_name: str) -> None:
    wb = _load_workbook(workbook_path)
    ws = wb.active
    ws.append(
        [
            file_name,
            record.month,
            record.account_number,
            record.name_of_asset,
            record.premise_number,
            record.premise_type,
            record.type_of_meter,
            record.consumption_units,
            record.meter_numbers,
            record.current_reading,
            record.previous_reading,
            record.multiplication_factor,
            record.sub_meters_consumption,
            record.consumption,
            record.meter_service_charge,
            record.sub_total,
            record.vat,
            record.total,
            record.extraction_method,
            record.comment,
        ]
    )
    wb.save(workbook_path)


def append_failure(file_name: str, workbook_path: Path, error_message: str) -> None:
    wb = _load_workbook(workbook_path)
    ws = wb.active
    failure_note = (error_message or "").strip()
    if len(failure_note) > 250:
        failure_note = failure_note[:247] + "..."
    row: List[Optional[Any]] = [None] * len(WORKBOOK_HEADERS)
    row[0] = file_name
    row[-2] = f"FAILED | {failure_note}" if failure_note else "FAILED"
    ws.append(row)
    wb.save(workbook_path)
def _extract_json_fragment(text: str) -> Dict[str, Any]:
    start = text.find("{")
    end = text.rfind("}")
    if start == -1 or end == -1 or end <= start:
        raise ValueError("Response did not contain a JSON object")
    return json.loads(text[start : end + 1])


def _to_float(value: Any) -> Optional[float]:
    if value is None:
        return None
    if isinstance(value, (int, float)):
        return float(value)
    try:
        cleaned = str(value).replace(",", "").strip()
        return float(cleaned) if cleaned else None
    except ValueError:
        return None


def _stringify_value(value: Any) -> Optional[str]:
    if value is None:
        return None
    if isinstance(value, str):
        text = value.strip()
        return text or None
    if isinstance(value, dict):
        parts: List[str] = []
        for key, item in value.items():
            item_str = _stringify_value(item)
            if not item_str:
                continue
            key_str = str(key).strip()
            parts.append(f"{key_str}: {item_str}" if key_str else item_str)
        joined = "; ".join(parts)
        return joined or None
    if isinstance(value, (list, tuple, set)):
        parts = []
        for item in value:
            item_str = _stringify_value(item)
            if item_str:
                parts.append(item_str)
        joined = "; ".join(parts)
        return joined or None
    text = str(value).strip()
    return text or None


def _normalise_comment(value: Any) -> Optional[str]:
    text = _stringify_value(value)
    if not text:
        return None
    squashed = " ".join(text.split())
    if not squashed:
        return None
    sentences = re.split(r"(?<=[.!?])\s+", squashed)
    if sentences:
        first_sentence = sentences[0].strip()
        if first_sentence:
            return first_sentence
    return squashed


def _build_invoice_records(payload: Dict[str, Any]) -> List[InvoiceRecord]:
    shared = {
        "month": payload.get("month"),
        "account_number": str(payload.get("account_number", "")).strip(),
        "name_of_asset": str(payload.get("name_of_asset", "")).strip(),
        "premise_number": payload.get("premise_number"),
        "premise_type": payload.get("premise_type"),
        "invoice_number": payload.get("invoice_number"),
        "issue_date": payload.get("issue_date"),
        "period_start": payload.get("period_start"),
        "period_end": payload.get("period_end"),
    }

    meters_data = payload.get("meters")
    global_comment = _normalise_comment(payload.get("comment"))
    records: List[InvoiceRecord] = []
    if isinstance(meters_data, list) and meters_data:
        for meter_data in meters_data:
            normalised = {
                **shared,
                "type_of_meter": _stringify_value(meter_data.get("type_of_meter")),
                "consumption_units": _stringify_value(meter_data.get("consumption_units")),
                "meter_numbers": _stringify_value(meter_data.get("meter_numbers")),
                "current_reading": _to_float(meter_data.get("current_reading")),
                "previous_reading": _to_float(meter_data.get("previous_reading")),
                "multiplication_factor": _to_float(meter_data.get("multiplication_factor")),
                "sub_meters_consumption": _to_float(meter_data.get("sub_meters_consumption")),
                "consumption": _to_float(meter_data.get("consumption")),
                "meter_service_charge": _to_float(meter_data.get("meter_service_charge")),
                "sub_total": _to_float(meter_data.get("sub_total")),
                "vat": _to_float(meter_data.get("vat")),
                "total": _to_float(meter_data.get("total")),
                "comment": _normalise_comment(meter_data.get("comment")) or global_comment,
            }
            records.append(InvoiceRecord(**normalised))
        meter_count = payload.get("meter_count")
        if isinstance(meter_count, int) and meter_count != len(records):
            LOGGER.debug(
                "Meter count mismatch: reported %s but parsed %s", meter_count, len(records)
            )
        return records

    # Backwards compatibility: treat payload as single meter object
    normalised = {
        **shared,
        "type_of_meter": _stringify_value(payload.get("type_of_meter")),
        "consumption_units": _stringify_value(payload.get("consumption_units")),
        "meter_numbers": _stringify_value(payload.get("meter_numbers")),
        "current_reading": _to_float(payload.get("current_reading")),
        "previous_reading": _to_float(payload.get("previous_reading")),
        "multiplication_factor": _to_float(payload.get("multiplication_factor")),
        "sub_meters_consumption": _to_float(payload.get("sub_meters_consumption")),
        "consumption": _to_float(payload.get("consumption")),
        "meter_service_charge": _to_float(payload.get("meter_service_charge")),
        "sub_total": _to_float(payload.get("sub_total")),
        "vat": _to_float(payload.get("vat")),
        "total": _to_float(payload.get("total")),
        "comment": _normalise_comment(payload.get("comment")) or global_comment,
    }
    return [InvoiceRecord(**normalised)]


def llm_extract(pdf_path: Path) -> List[InvoiceRecord]:
    client = OpenAI()
    with pdf_path.open("rb") as fh:
        upload = client.files.create(file=fh, purpose="user_data")

    try:
        response = client.responses.create(
            model=MODEL_NAME,
            instructions=LLM_SYSTEM_PROMPT,
            reasoning={"effort": "medium"},
            input=[
                {
                    "role": "user",
                    "content": [
                        {"type": "input_text", "text": USER_PROMPT},
                        {"type": "input_file", "file_id": upload.id},
                    ],
                }
            ],
        )
        text = (response.output_text or "").strip()
        payload = _extract_json_fragment(text)
        records = _build_invoice_records(payload)
        if not records:
            raise ValueError("No meter records returned in model output")
        if not records[0].account_number:
            raise ValueError("account_number missing in model output")
        if not records[0].name_of_asset:
            raise ValueError("name_of_asset missing in model output")
        for record in records:
            if record.comment:
                record.comment = record.comment.strip()
        for record in records:
            record.extraction_method = f"gpt-4.1 | {MODEL_NAME}"
        return records
    finally:
        try:
            client.files.delete(upload.id)
        except Exception:
            LOGGER.debug("Failed to delete temporary upload %s", upload.id, exc_info=True)


class ExtractionApp:
    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.root.title("PDF to Excel - GPT-4.1 Extractor")
        self.log_queue: queue.Queue[str] = queue.Queue()

        self.pdf_dir_var = tk.StringVar(value=str(Path("PDFs").resolve()))
        self.workbook_var = tk.StringVar(value=str(Path("Utilities_Database.xlsx").resolve()))
        self.workers_var = tk.StringVar(value="16")
        self.dry_run_var = tk.BooleanVar(value=False)

        self._build_ui()
        self._poll_log_queue()

    def _build_ui(self) -> None:
        main_frame = ttk.Frame(self.root, padding=12)
        main_frame.grid(row=0, column=0, sticky="nsew")
        self.root.columnconfigure(0, weight=1)
        self.root.rowconfigure(0, weight=1)

        ttk.Label(main_frame, text="PDF Folder:").grid(row=0, column=0, sticky="w")
        pdf_entry = ttk.Entry(main_frame, textvariable=self.pdf_dir_var, width=60)
        pdf_entry.grid(row=0, column=1, sticky="ew", padx=4)
        ttk.Button(main_frame, text="Browse", command=self._select_pdf_dir).grid(row=0, column=2)

        ttk.Label(main_frame, text="Workbook:").grid(row=1, column=0, sticky="w")
        workbook_entry = ttk.Entry(main_frame, textvariable=self.workbook_var, width=60)
        workbook_entry.grid(row=1, column=1, sticky="ew", padx=4)
        ttk.Button(main_frame, text="Browse", command=self._select_workbook).grid(row=1, column=2)

        ttk.Label(main_frame, text="Concurrent workers (1-128):").grid(row=2, column=0, sticky="w")
        workers_entry = ttk.Entry(main_frame, textvariable=self.workers_var, width=10)
        workers_entry.grid(row=2, column=1, sticky="w", padx=4)

        dry_run_check = ttk.Checkbutton(main_frame, text="Dry run (print results only)", variable=self.dry_run_var)
        dry_run_check.grid(row=2, column=2, sticky="w")

        self.run_button = ttk.Button(main_frame, text="Run Extraction", command=self._run_extraction)
        self.run_button.grid(row=3, column=0, columnspan=3, pady=8)

        ttk.Label(main_frame, text="Dashboard:").grid(row=4, column=0, columnspan=3, sticky="w")
        self.log_text = tk.Text(main_frame, height=20, state="disabled", wrap="word")
        log_scroll = ttk.Scrollbar(main_frame, orient="vertical", command=self.log_text.yview)
        self.log_text.configure(yscrollcommand=log_scroll.set)
        self.log_text.grid(row=5, column=0, columnspan=3, sticky="nsew", pady=(4, 0))
        log_scroll.grid(row=5, column=3, sticky="ns")

        main_frame.rowconfigure(5, weight=1)
        main_frame.columnconfigure(1, weight=1)

    def _log(self, message: str) -> None:
        self.log_queue.put(message)

    def _poll_log_queue(self) -> None:
        try:
            while True:
                message = self.log_queue.get_nowait()
                self.log_text.configure(state="normal")
                self.log_text.insert("end", message + "\n")
                self.log_text.see("end")
                self.log_text.configure(state="disabled")
        except queue.Empty:
            pass
        finally:
            self.root.after(200, self._poll_log_queue)

    def _show_summary_message(self, summary: str) -> None:
        def _show() -> None:
            messagebox.showinfo("Extraction Summary", summary, parent=self.root)

        self.root.after(0, _show)

    def _select_pdf_dir(self) -> None:
        path = filedialog.askdirectory(title="Select PDF folder", initialdir=self.pdf_dir_var.get())
        if path:
            self.pdf_dir_var.set(path)

    def _select_workbook(self) -> None:
        path = filedialog.asksaveasfilename(
            title="Select workbook",
            initialfile=Path(self.workbook_var.get()).name,
            defaultextension=".xlsx",
            filetypes=[("Excel Workbook", "*.xlsx"), ("All Files", "*.*")],
        )
        if path:
            self.workbook_var.set(path)

    def _run_extraction(self) -> None:
        thread = threading.Thread(target=self._run_extraction_worker, daemon=True)
        thread.start()
        self.run_button.configure(state="disabled")

    def _run_extraction_worker(self) -> None:
        try:
            pdf_dir = Path(self.pdf_dir_var.get()).expanduser().resolve()
            workbook_path = Path(self.workbook_var.get()).expanduser().resolve()
            dry_run = self.dry_run_var.get()
            try:
                workers = int(self.workers_var.get())
            except ValueError:
                workers = 16
            workers = max(1, min(workers, 128))

            if not pdf_dir.exists() or not pdf_dir.is_dir():
                raise FileNotFoundError(f"PDF directory not found: {pdf_dir}")

            pdfs = [path for path in pdf_dir.rglob("*.pdf") if path.is_file()]
            pdfs.sort(key=lambda p: str(p.relative_to(pdf_dir)).lower())
            if not pdfs:
                self._log(f"No PDF files found in {pdf_dir}")
                return

            pdf_order = {path: idx for idx, path in enumerate(pdfs)}

            self._log(f"Starting extraction for {len(pdfs)} PDFs with {workers} workers...")
            load_env()
            if not os.getenv("OPENAI_API_KEY"):
                raise RuntimeError("OPENAI_API_KEY is not configured")

            records: List[Tuple[Path, InvoiceRecord]] = []
            failures: List[Tuple[Path, str]] = []
            attempts_tracker: Dict[Path, int] = {}
            with ThreadPoolExecutor(max_workers=min(workers, len(pdfs))) as executor:
                future_to_pdf = {
                    executor.submit(self._extract_with_retries, pdf, MAX_ATTEMPTS): pdf for pdf in pdfs
                }
                completed = 0
                for future in as_completed(future_to_pdf):
                    pdf = future_to_pdf[future]
                    try:
                        record_list, attempts_used, error_message = future.result()
                    except Exception as exc:  # pylint: disable=broad-except
                        completed += 1
                        attempts_tracker[pdf] = MAX_ATTEMPTS
                        failures.append((pdf, str(exc)))
                        self._log(f"❌ {pdf.name} encountered an unexpected error: {exc}")
                        continue
                    completed += 1
                    attempts_tracker[pdf] = attempts_used
                    if record_list is not None:
                        records.extend((pdf, record) for record in record_list)
                    else:
                        failures.append((pdf, error_message or "Unknown error"))
                    self._log(f"Progress: {completed}/{len(pdfs)} | {pdf.name}")

            records.sort(key=lambda item: (pdf_order[item[0]], item[1].type_of_meter or ""))
            failures.sort(key=lambda item: pdf_order[item[0]])

            if dry_run:
                payload = [record.model_dump() for _, record in records]
                self._log(json.dumps(payload, indent=2))
            else:
                for pdf_path, record in records:
                    append_record(record, workbook_path, pdf_path.name)
                self._log(f"✔️ Appended {len(records)} records to {workbook_path}")
                if failures:
                    for failed_pdf, error in failures:
                        append_failure(failed_pdf.name, workbook_path, error)
                    self._log(
                        f"📝 Logged {len(failures)} failed files to {workbook_path} for manual review"
                    )

            total = len(pdfs)
            rows_written = len(records)
            failures_count = len(failures)
            successful_pdfs = len({path for path, _ in records})
            retry_successes = len(
                {path for path, _ in records if attempts_tracker.get(path, 1) > 1}
            )
            summary_lines = [
                "── Extraction Summary ──",
                f"Total PDFs processed: {total}",
                f"Successful PDFs: {successful_pdfs} (retried: {retry_successes})",
                f"Spreadsheet rows appended: {rows_written}",
                f"Failed: {failures_count}",
            ]
            if dry_run:
                summary_lines.append("Dry run mode: no workbook changes saved.")
            else:
                summary_lines.append(f"Workbook: {workbook_path}")
                if failures_count:
                    summary_lines.append("Failed files logged in workbook for manual review.")
            summary_message = "\n".join(summary_lines)
            for line in summary_lines:
                self._log(line)
            if failures:
                for failed_pdf, error in failures:
                    self._log(f"   • {failed_pdf.name}: {error}")
            self._show_summary_message(summary_message)
        except Exception as exc:  # pylint: disable=broad-except
            self._log(f"Fatal error: {exc}")
            messagebox.showerror("Extraction Failed", str(exc))
        finally:
            self.run_button.configure(state="normal")

    def _extract_with_retries(
        self, pdf: Path, max_attempts: int
    ) -> Tuple[Optional[List[InvoiceRecord]], int, Optional[str]]:
        last_error: Optional[str] = None
        for attempt in range(1, max_attempts + 1):
            try:
                if attempt > 1:
                    self._log(f"Retrying ({attempt}/{max_attempts}) for {pdf.name}...")
                records = llm_extract(pdf)
                if attempt == 1:
                    self._log(f"✅ {pdf.name} succeeded on first attempt")
                else:
                    self._log(f"✅ {pdf.name} succeeded on retry {attempt}")
                return records, attempt, None
            except Exception as exc:  # pylint: disable=broad-except
                last_error = str(exc)
                if attempt == max_attempts:
                    self._log(f"❌ {pdf.name} failed after {max_attempts} attempts: {exc}")
                else:
                    self._log(f"⚠️ Attempt {attempt} failed for {pdf.name}: {exc}")
        return None, max_attempts, last_error


def configure_logging(verbose: bool = False) -> None:
    level = logging.DEBUG if verbose else logging.INFO
    logging.basicConfig(level=level, format="%(asctime)s - %(levelname)s - %(name)s - %(message)s")


def main() -> None:
    configure_logging()
    load_env()
    root = tk.Tk()
    ExtractionApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()

