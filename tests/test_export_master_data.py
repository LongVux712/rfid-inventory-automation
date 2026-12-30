"""Unit tests for the RFID master data export pipeline."""

from __future__ import annotations

import logging
import os
from pathlib import Path
import sys
import tempfile
import unittest
from unittest import mock

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "src"))

import export_master_data as emd


class TestExportMasterData(unittest.TestCase):
    def setUp(self) -> None:
        self.logger = logging.getLogger("test_export_master_data")
        self.logger.handlers.clear()
        self.logger.addHandler(logging.NullHandler())

    def test_validate_sql_identifier_accepts_valid_and_rejects_injection(self) -> None:
        self.assertEqual(emd.validate_sql_identifier("inventory_ops"), "inventory_ops")
        for bad in ("public; DROP TABLE users;--", "123bad", "inv.schema", ""):
            with self.assertRaises(ValueError):
                emd.validate_sql_identifier(bad)

    def test_load_dotenv_does_not_override_existing_env(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            env_file = Path(tmp) / ".env"
            env_file.write_text(
                "# comment\nTEST_KEY_A=from_file\nTEST_KEY_B='quoted_val'\n",
                encoding="utf-8",
            )
            with mock.patch.dict(os.environ, {"TEST_KEY_A": "from_env"}, clear=False):
                os.environ.pop("TEST_KEY_B", None)
                emd.load_dotenv(env_file)
                self.assertEqual(os.environ["TEST_KEY_A"], "from_env")
                self.assertEqual(os.environ["TEST_KEY_B"], "quoted_val")
                os.environ.pop("TEST_KEY_B", None)

    def test_write_csv_atomic_writes_utf8_bom_and_leaves_no_tmp_files(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            target = Path(tmp) / "master_data.csv"
            rows = [
                ("e28000000000000000000001", "26BRA0001001", "9001001", "BRAND_A"),
                (None, "26BRA0001003", "9001001", "BRAND_A"),
            ]
            saved = emd.write_csv_atomic(emd.OUTPUT_COLUMNS, rows, target, self.logger)
            self.assertEqual(saved, target)

            raw = target.read_bytes()
            self.assertTrue(raw.startswith(b"\xef\xbb\xbf"), "Expected UTF-8 BOM for Excel")
            lines = raw.decode("utf-8-sig").splitlines()
            self.assertEqual(lines[0], "rfid,ion,schedule,customer")
            self.assertEqual(lines[1], "e28000000000000000000001,26BRA0001001,9001001,BRAND_A")
            self.assertEqual(lines[2], ",26BRA0001003,9001001,BRAND_A")
            self.assertEqual([p.name for p in Path(tmp).glob("*.tmp")], [])

    def test_write_csv_atomic_retries_on_lock_and_succeeds(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            target = Path(tmp) / "master_data.csv"
            real_replace = os.replace
            calls = {"count": 0}

            def flaky_replace(src: Path, dst: Path) -> None:
                calls["count"] += 1
                if calls["count"] < 3:
                    raise PermissionError("Locked by Excel")
                real_replace(src, dst)

            with mock.patch("export_master_data.os.replace", side_effect=flaky_replace), mock.patch(
                "export_master_data.time.sleep"
            ) as mock_sleep:
                emd.write_csv_atomic(
                    emd.OUTPUT_COLUMNS,
                    [("e28000000000000000000001", "26BRA0001001", "9001001", "BRAND_A")],
                    target,
                    self.logger,
                    max_retries=5,
                    retry_delay_seconds=0.1,
                )

            self.assertEqual(calls["count"], 3)
            self.assertEqual(mock_sleep.call_count, 2)
            self.assertTrue(target.is_file())

    def test_write_csv_atomic_cleans_up_tmp_file_after_exhausting_retries(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            target = Path(tmp) / "master_data.csv"
            target.write_text("existing_good_data", encoding="utf-8")

            with mock.patch(
                "export_master_data.os.replace", side_effect=PermissionError("Still locked")
            ), mock.patch("export_master_data.time.sleep"):
                with self.assertRaises(PermissionError):
                    emd.write_csv_atomic(
                        emd.OUTPUT_COLUMNS,
                        [("e28000000000000000000001", "26BRA0001001", "9001001", "BRAND_A")],
                        target,
                        self.logger,
                        max_retries=3,
                        retry_delay_seconds=0.01,
                    )

            self.assertEqual(target.read_text(encoding="utf-8"), "existing_good_data")
            self.assertEqual([p.name for p in Path(tmp).glob("*.tmp")], [])

    def test_main_does_not_overwrite_when_query_returns_zero_rows(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            target = Path(tmp) / "master_data.csv"
            target.write_text("rfid,ion,schedule,customer\nkeep,me,1,A\n", encoding="utf-8")
            env_overrides = {
                "DB_HOST": "localhost",
                "DB_NAME": "testdb",
                "DB_USER": "reader",
                "DB_PASSWORD": "secret",
                "OUTPUT_CSV_PATH": str(target),
                "LOG_FILE_PATH": str(Path(tmp) / "test.log"),
            }
            try:
                with mock.patch.dict(os.environ, env_overrides, clear=False), mock.patch(
                    "export_master_data.fetch_master_data", return_value=(emd.OUTPUT_COLUMNS, [])
                ):
                    rc = emd.main()
            finally:
                app_logger = logging.getLogger("export_master_data")
                for h in list(app_logger.handlers):
                    h.close()
                    app_logger.removeHandler(h)

            self.assertEqual(rc, 1)
            self.assertIn("keep,me,1,A", target.read_text(encoding="utf-8"))


if __name__ == "__main__":
    unittest.main()
