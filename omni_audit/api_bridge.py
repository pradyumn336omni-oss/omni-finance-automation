import os
import re
import secrets
import subprocess
import sys
import threading
import time
import uuid
from datetime import datetime
from decimal import Decimal, InvalidOperation
from pathlib import Path

from fastapi import Depends, FastAPI, Header, HTTPException, Request
from fastapi.responses import FileResponse
from pydantic import BaseModel, ConfigDict, StrictStr, field_validator, model_validator

BRIDGE_TOKEN = os.getenv("OMNI_BRIDGE_TOKEN")
if not BRIDGE_TOKEN:
    raise RuntimeError("OMNI_BRIDGE_TOKEN environment variable is required")

MAX_CSV_BYTES = 25 * 1024 * 1024  # 25 MB safety cap
BASE_DIR = Path(__file__).resolve().parent
ENGINE_PATH = BASE_DIR / "engine.py"
OUTPUTS_DIR = (BASE_DIR / "outputs").resolve()
INCOMING_DIR = (BASE_DIR / "incoming").resolve()

OUTPUTS_DIR.mkdir(exist_ok=True)
INCOMING_DIR.mkdir(exist_ok=True)

USER_PATH_RE = re.compile(r"[A-Za-z]:[\\/]+Users[\\/]+[^\\/]+", re.IGNORECASE)
AUDIT_SEMAPHORE = threading.BoundedSemaphore(1)  # Protects low-RAM hardware from parallel runs


def sanitize_paths(text: str) -> str:
    return USER_PATH_RE.sub("[REDACTED_USER]", text)


class AuditRequest(BaseModel):
    model_config = ConfigDict(strict=True, extra="forbid")

    csv_path: StrictStr | None = None
    csv_content: StrictStr | None = None
    filename: StrictStr = "upload.csv"
    tolerance: StrictStr | None = None

    @field_validator("tolerance")
    @classmethod
    def validate_decimal_tolerance(cls, value: str | None) -> str | None:
        if value is None or value.strip() == "":
            return None
        text = value.strip()
        try:
            dec = Decimal(text)
        except InvalidOperation:
            raise ValueError(f"Invalid Decimal tolerance: {text!r}")
        if not dec.is_finite() or dec < 0:
            raise ValueError("Tolerance must be a finite, non-negative Decimal.")
        return str(dec)

    @model_validator(mode="after")
    def validate_exactly_one_source(self) -> "AuditRequest":
        has_path = bool(self.csv_path and self.csv_path.strip())
        has_content = bool(self.csv_content and self.csv_content.strip())
        if has_path == has_content:
            raise ValueError("Provide exactly one of 'csv_path' or 'csv_content'.")
        return self


class AuditResponse(BaseModel):
    model_config = ConfigDict(strict=True, extra="forbid")

    ok: bool
    status: StrictStr
    duration_sec: float
    input_file: StrictStr
    output_file: StrictStr
    output_path: StrictStr
    download_url: StrictStr
    tolerance: StrictStr | None
    metrics: dict[StrictStr, int | None]
    raw_stdout: StrictStr


def parse_metrics(stdout_text: str) -> dict[str, int | None]:
    metrics: dict[str, int | None] = {}
    for key in ("rows", "verified", "quarantined", "ambiguous"):
        match = re.search(rf"\b{key}\s*[=:]\s*(\d+)\b", stdout_text, re.IGNORECASE)
        metrics[key] = int(match.group(1)) if match else None
    return metrics


def verify_bridge_token(
    bridge_token: str | None = Header(default=None, alias="X-Bridge-Token"),
) -> None:
    if bridge_token is None:
        raise HTTPException(status_code=401, detail="Missing X-Bridge-Token header")
    if not secrets.compare_digest(bridge_token, BRIDGE_TOKEN):
        raise HTTPException(status_code=401, detail="Invalid X-Bridge-Token header")


app = FastAPI(
    title="OMNI_Audit Deterministic Bridge",
    version="1.0.0",
    description="Local HTTP microservice wrapping OMNI_Audit (Decimal-exact Python financial reconciliation engine) for n8n orchestration.",
)


@app.get("/health")
def health() -> dict[str, object]:
    return {
        "ok": True,
        "service": "omni_audit_bridge",
        "engine_exists": ENGINE_PATH.is_file(),
        "python": sys.version.split()[0],
    }


@app.post(
    "/audit",
    response_model=AuditResponse,
    dependencies=[Depends(verify_bridge_token)],
)
def run_audit(request: AuditRequest, http_request: Request) -> AuditResponse:
    if not ENGINE_PATH.is_file():
        raise HTTPException(status_code=500, detail="engine.py not found in BASE_DIR")

    if not AUDIT_SEMAPHORE.acquire(blocking=False):
        raise HTTPException(
            status_code=429,
            detail="An audit is already running; retry shortly.",
        )

    temp_csv: Path | None = None
    try:
        stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        run_id = uuid.uuid4().hex

        if request.csv_content is not None:
            encoded = request.csv_content.encode("utf-8")
            if len(encoded) > MAX_CSV_BYTES:
                raise HTTPException(status_code=413, detail="CSV payload exceeds 25 MB limit")
            temp_csv = (INCOMING_DIR / f"{run_id}.csv").resolve()
            try:
                temp_csv.write_bytes(encoded)
            except OSError as exc:
                raise HTTPException(
                    status_code=500,
                    detail=f"Failed to stage CSV input: {sanitize_paths(str(exc))}",
                )
            input_csv = temp_csv
            display_input = Path(request.filename).name or "upload.csv"
            output_name = f"audit_{stamp}_{run_id[:8]}.xlsx"
        else:
            assert request.csv_path is not None
            candidate = Path(request.csv_path.strip())
            input_csv = (
                candidate if candidate.is_absolute() else (BASE_DIR / candidate)
            ).resolve()
            if not input_csv.is_relative_to(BASE_DIR):
                raise HTTPException(
                    status_code=403,
                    detail="csv_path must remain inside the OMNI_Audit directory",
                )
            if not input_csv.is_file() or input_csv.suffix.lower() != ".csv":
                raise HTTPException(
                    status_code=404,
                    detail=f"CSV file not found: {input_csv.name}",
                )
            if input_csv.stat().st_size > MAX_CSV_BYTES:
                raise HTTPException(
                    status_code=413,
                    detail="Local CSV file exceeds 25 MB limit",
                )
            display_input = input_csv.name
            output_name = f"audit_{input_csv.stem}_{stamp}_{run_id[:6]}.xlsx"

        output_xlsx = (OUTPUTS_DIR / output_name).resolve()
        cmd = [sys.executable, str(ENGINE_PATH), str(input_csv), str(output_xlsx)]
        if request.tolerance is not None:
            cmd.append(request.tolerance)

        started = time.perf_counter()
        try:
            proc = subprocess.run(
                cmd,
                cwd=str(BASE_DIR),
                capture_output=True,
                text=True,
                timeout=120,
            )
        except subprocess.TimeoutExpired:
            raise HTTPException(status_code=504, detail="engine.py timed out (>120s)")
        except OSError as exc:
            raise HTTPException(
                status_code=500,
                detail=f"Failed to launch engine.py: {sanitize_paths(str(exc))}",
            )

        duration = round(time.perf_counter() - started, 3)
        clean_stdout = sanitize_paths(proc.stdout.strip())
        clean_stderr = sanitize_paths(proc.stderr.strip())

        if proc.returncode != 0:
            raise HTTPException(
                status_code=500,
                detail={
                    "error": "engine.py execution failed",
                    "exit_code": proc.returncode,
                    "stdout": clean_stdout,
                    "stderr": clean_stderr,
                },
            )

        if not output_xlsx.is_file():
            raise HTTPException(
                status_code=500,
                detail="engine.py exited 0 but did not produce an .xlsx report",
            )

        metrics = parse_metrics(clean_stdout)
        quarantined = metrics["quarantined"]
        if quarantined is None:
            status = "UNPARSED_METRICS"
        elif quarantined > 0:
            status = "ANOMALIES_DETECTED"
        else:
            status = "CLEAN"

        download_url = str(http_request.url_for("download_report", filename=output_name))
        return AuditResponse(
            ok=True,
            status=status,
            duration_sec=duration,
            input_file=display_input,
            output_file=output_name,
            output_path=f"outputs/{output_name}",
            download_url=download_url,
            tolerance=request.tolerance,
            metrics=metrics,
            raw_stdout=clean_stdout,
        )
    finally:
        if temp_csv is not None and temp_csv.is_relative_to(INCOMING_DIR):
            temp_csv.unlink(missing_ok=True)
        AUDIT_SEMAPHORE.release()


@app.get("/download/{filename}", dependencies=[Depends(verify_bridge_token)])
def download_report(filename: str) -> FileResponse:
    safe_name = Path(filename).name
    if safe_name != filename or not safe_name.endswith(".xlsx"):
        raise HTTPException(status_code=400, detail="Invalid report filename")
    target = (OUTPUTS_DIR / safe_name).resolve()
    if not target.is_relative_to(OUTPUTS_DIR) or not target.is_file():
        raise HTTPException(status_code=404, detail="Report file not found")
    return FileResponse(
        path=target,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        filename=safe_name,
    )