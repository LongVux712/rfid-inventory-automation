"""Export active RFID master data from PostgreSQL to a crash-safe UTF-8 CSV.

Designed to run periodically on a dedicated Windows host (via Task Scheduler)
while inventory staff consume the generated CSV from an Excel lookup tool.
"""

from __future__ import annotations

from contextlib import closing
import csv
import logging
from logging.handlers import RotatingFileHandler
import os
from pathlib import Path
import re
import sys
import tempfile
import time
from typing import Any, Mapping, Sequence

try:
    import psycopg2
except ImportError:  # Allows running unit tests without psycopg2 installed
    psycopg2 = None  # type: ignore[assignment]

REPO_ROOT = Path(__file__).resolve().parent.parent
OUTPUT_COLUMNS = ["rfid", "ion", "schedule", "customer"]
IDENTIFIER_RE = re.compile(r"^[A-Za-z_][A-Za-z0-9_]*$")


def load_dotenv(env_path: Path) -> None:
    """Load KEY=VALUE pairs from a .env file without overriding existing env vars."""
    if not env_path.is_file():
        return
    for raw_line in env_path.read_text(encoding="utf-8").splitlines():
        line = raw_line.strip()
        if not line or line.startswith("#") or "=" not in line:
            continue
        key, value = line.split("=", 1)
        key = key.strip()
        value = value.strip().strip('"').strip("'")
        if key:
            os.environ.setdefault(key, value)


def validate_sql_identifier(name: str) -> str:
    """Ensure a schema or table identifier is safe to interpolate into SQL."""
    if not IDENTIFIER_RE.match(name):
        raise ValueError(f"Invalid SQL identifier: {name!r}")
    return name


def build_sql_query(schema: str) -> str:
    """Build parameterized SQL extracting active CONs and their orders in the delivery window.

    Uses a LEFT JOIN against ActiveRFID intentionally so downstream inventory
    reconciliation can see all orders belonging to an active customer order group,
    including orders not yet tagged with an RFID label.
    """
    safe_schema = validate_sql_identifier(schema)
    return f"""
    WITH ActiveRFID AS (
        SELECT
            r.rfid,
            r.internal_order_no AS ion
        FROM {safe_schema}.rfid_ion_info AS r
        WHERE r.connected_date IS NOT NULL
          AND r.disconnected_date IS NULL
    ),
    ActiveCONs AS (
        SELECT DISTINCT
            CASE
                WHEN SUBSTRING(im0.ion, 3, 3) = ANY(%s) THEN LEFT(im0.con, 9)
                ELSE im0.con
            END AS con
        FROM ActiveRFID AS ar
        INNER JOIN {safe_schema}.ion_master AS im0
            ON ar.ion = im0.ion
    ),
    FilteredMaster AS (
        SELECT
            CASE
                WHEN SUBSTRING(im.ion, 3, 3) = ANY(%s) THEN LEFT(im.con, 9)
                ELSE im.con
            END AS con,
            im.ion,
            im.schedule,
            im.customer
        FROM {safe_schema}.ion_master AS im
        WHERE im.delivery_date >= CURRENT_DATE - (%s * INTERVAL '1 month')
          AND im.delivery_date <= CURRENT_DATE + (%s * INTERVAL '1 month')
    )
    SELECT
        ar.rfid,
        fm.ion,
        COALESCE(fm.schedule::text, '') AS schedule,
        fm.customer
    FROM FilteredMaster AS fm
    INNER JOIN ActiveCONs AS ac
        ON fm.con = ac.con
    LEFT JOIN ActiveRFID AS ar
        ON fm.ion = ar.ion
    ORDER BY fm.con, fm.ion;
    """


def build_db_config(env: Mapping[str, str] | None = None) -> dict[str, Any]:
    """Read required PostgreSQL connection settings from environment variables."""
    source = env if env is not None else os.environ
    required = ["DB_HOST", "DB_NAME", "DB_USER", "DB_PASSWORD"]
    missing = [key for key in required if not source.get(key)]
    if missing:
        raise EnvironmentError(
            f"Missing required database environment variables: {', '.join(missing)}. "
            "Copy .env.example to .env and fill in credentials."
        )

    statement_timeout = int(source.get("DB_STATEMENT_TIMEOUT_MS", "60000"))
    return {
        "host": source["DB_HOST"],
        "port": int(source.get("DB_PORT", "5432")),
        "dbname": source["DB_NAME"],
        "user": source["DB_USER"],
        "password": source["DB_PASSWORD"],
        "sslmode": source.get("DB_SSLMODE", "prefer"),
        "connect_timeout": int(source.get("DB_CONNECT_TIMEOUT", "10")),
        "options": f"-c statement_timeout={statement_timeout}",
    }


def setup_logging(log_path: Path) -> logging.Logger:
    """Configure rotating file logging plus optional console logging (pythonw-safe)."""
    logger = logging.getLogger("export_master_data")
    logger.setLevel(logging.INFO)
    logger.handlers.clear()

    formatter = logging.Formatter(
        "%(asctime)s [%(levelname)s] %(message)s",
        datefmt="%Y-%m-%d %H:%M:%S",
    )

    try:
        log_path.parent.mkdir(parents=True, exist_ok=True)
        file_handler = RotatingFileHandler(
            log_path,
            maxBytes=1_000_000,
            backupCount=2,
            encoding="utf-8",
        )
        file_handler.setFormatter(formatter)
        logger.addHandler(file_handler)
    except OSError:
        # Never block CSV export if the log file is temporarily locked
        pass

    # Headless pythonw.exe sets sys.stderr to None
    if sys.stderr is not None:
        stream_handler = logging.StreamHandler(sys.stderr)
        stream_handler.setFormatter(formatter)
        logger.addHandler(stream_handler)

    return logger


def fetch_master_data(
    db_config: Mapping[str, Any],
    schema: str,
    truncate_prefixes: Sequence[str],
    window_months: int,
) -> tuple[list[str], list[tuple[Any, ...]]]:
    """Run the read-only PostgreSQL extraction query and return columns and rows."""
    if psycopg2 is None:
        raise RuntimeError("psycopg2-binary is not installed. Run: pip install -r requirements.txt")

    query = build_sql_query(schema)
    prefixes = list(truncate_prefixes)
    params = (prefixes, prefixes, window_months, window_months)

    with closing(psycopg2.connect(**db_config)) as conn:
        conn.set_session(readonly=True, autocommit=True)
        with conn.cursor() as cur:
            cur.execute(query, params)
            columns = [desc[0] for desc in cur.description]
            rows = cur.fetchall()
    return columns, rows


def write_csv_atomic(
    columns: Sequence[str],
    rows: Sequence[Sequence[Any]],
    target_path: Path,
    logger: logging.Logger,
    max_retries: int = 5,
    retry_delay_seconds: float = 3.0,
) -> Path:
    """Write UTF-8 BOM CSV to a sibling temp file, fsync, then atomically replace target.

    Retries on Windows/SMB sharing lock errors so concurrent readers never see
    a half-written file and temporary files are always cleaned up on failure.
    """
    target_path.parent.mkdir(parents=True, exist_ok=True)
    fd, tmp_name = tempfile.mkstemp(
        prefix=".master_data_",
        suffix=".tmp",
        dir=str(target_path.parent),
    )
    tmp_path = Path(tmp_name)

    try:
        with os.fdopen(fd, "w", encoding="utf-8-sig", newline="") as f:
            writer = csv.writer(f)
            writer.writerow(columns)
            writer.writerows(rows)
            f.flush()
            os.fsync(f.fileno())

        for attempt in range(1, max_retries + 1):
            try:
                os.replace(tmp_path, target_path)
                return target_path
            except OSError as exc:
                is_lock_error = isinstance(exc, PermissionError) or (
                    getattr(exc, "winerror", None) in (5, 32, 33)
                )
                if not is_lock_error or attempt == max_retries:
                    raise
                logger.warning(
                    "Target '%s' is locked (attempt %d/%d); retrying in %.1fs...",
                    target_path,
                    attempt,
                    max_retries,
                    retry_delay_seconds,
                )
                time.sleep(retry_delay_seconds)
        raise RuntimeError("Unreachable retry state")
    except Exception:
        if tmp_path.exists():
            try:
                tmp_path.unlink()
            except OSError:
                pass
        raise


def main() -> int:
    load_dotenv(REPO_ROOT / ".env")

    csv_path = Path(os.environ.get("OUTPUT_CSV_PATH", str(REPO_ROOT / "master_data.csv")))
    log_path = Path(os.environ.get("LOG_FILE_PATH", str(REPO_ROOT / "export_master_data.log")))
    schema = os.environ.get("DB_SCHEMA", "inventory")
    raw_prefixes = os.environ.get("TRUNCATE_CON_PREFIXES", "BRAND_A,BRAND_B")
    truncate_prefixes = [p.strip() for p in raw_prefixes.split(",") if p.strip()]
    window_months = int(os.environ.get("DELIVERY_WINDOW_MONTHS", "3"))
    max_retries = int(os.environ.get("CSV_REPLACE_RETRIES", "5"))
    retry_delay = float(os.environ.get("CSV_RETRY_DELAY_SECONDS", "3"))

    logger = setup_logging(log_path)
    t0 = time.perf_counter()

    try:
        db_config = build_db_config()
        columns, rows = fetch_master_data(db_config, schema, truncate_prefixes, window_months)

        if columns != OUTPUT_COLUMNS:
            raise ValueError(f"Unexpected schema columns: {columns} != {OUTPUT_COLUMNS}")

        if not rows:
            logger.error(
                "Query returned 0 rows -> aborting overwrite to preserve existing '%s'.",
                csv_path,
            )
            return 1

        saved_path = write_csv_atomic(
            columns=columns,
            rows=rows,
            target_path=csv_path,
            logger=logger,
            max_retries=max_retries,
            retry_delay_seconds=retry_delay,
        )
        elapsed = time.perf_counter() - t0
        logger.info("Exported %d rows in %.2fs -> %s", len(rows), elapsed, saved_path)
        return 0
    except Exception:
        logger.exception("Master data export failed after %.2fs", time.perf_counter() - t0)
        return 1


if __name__ == "__main__":
    sys.exit(main())
