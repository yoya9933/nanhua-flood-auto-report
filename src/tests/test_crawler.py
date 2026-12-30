"""Unit and smoke tests for Module 1 (`auto_report.crawler`)."""
from __future__ import annotations

import os
import tempfile
import unittest
from pathlib import Path
from unittest.mock import MagicMock, patch

from auto_report.crawler.cli import DEFAULT_OUT_DIR, build_parser, parse_sources
from auto_report.crawler.codis_rain import (
    CODIS_STATION_META,
    _dts_to_csv_rows,
    download_codis_rainfall,
)
from auto_report.crawler.nanhua_web import (
    NanhuaAuthError,
    extract_aspnet_fields,
    load_nanhua_config,
)
from auto_report.crawler.wrasb_forecast import WrasbQueryConfig, download_wrasb_forecast


class TestCliParsing(unittest.TestCase):
    def test_cli_defaults_and_flags(self) -> None:
        parser = build_parser()
        args = parser.parse_args(["--start", "2026-08-21", "--end", "2026-08-26", "--dry-run"])
        self.assertEqual(args.start, "2026-08-21")
        self.assertEqual(args.end, "2026-08-26")
        self.assertEqual(args.out, DEFAULT_OUT_DIR)
        self.assertTrue(args.dry_run)
        self.assertEqual(parse_sources(args.sources), ["wrasb", "nanhua", "codis"])

    def test_invalid_source_rejected(self) -> None:
        with self.assertRaises(ValueError):
            parse_sources("wrasb,unknown")


class TestNanhuaEnvAndViewState(unittest.TestCase):
    def test_missing_credentials_raises(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            env_file = Path(tmp) / ".env"
            env_file.write_text("NANHUA_USER=\nNANHUA_PASS=\n", encoding="utf-8")
            with patch.dict(os.environ, {"NANHUA_USER": "", "NANHUA_PASS": ""}, clear=False):
                with self.assertRaises(NanhuaAuthError):
                    load_nanhua_config(env_path=env_file, require_credentials=True)

    def test_env_loading_from_file(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            env_file = Path(tmp) / ".env"
            env_file.write_text(
                "NANHUA_USER=demo_user\nNANHUA_PASS=demo_pass\nNANHUA_VERIFY_SSL=false\n",
                encoding="utf-8",
            )
            with patch.dict(os.environ, {}, clear=False):
                os.environ.pop("NANHUA_USER", None)
                os.environ.pop("NANHUA_PASS", None)
                cfg = load_nanhua_config(env_path=env_file, require_credentials=True)
                self.assertEqual(cfg.username, "demo_user")
                self.assertEqual(cfg.password, "demo_pass")
                self.assertFalse(cfg.verify_ssl)

    def test_extract_aspnet_fields(self) -> None:
        html = (
            '<form><input type="hidden" name="__VIEWSTATE" value="abc123" />'
            '<input type="hidden" name="__VIEWSTATEGENERATOR" value="771C382C" /></form>'
        )
        fields = extract_aspnet_fields(html)
        self.assertEqual(fields["__VIEWSTATE"], "abc123")
        self.assertEqual(fields["__VIEWSTATEGENERATOR"], "771C382C")


class TestWrasbAndCodisFormatting(unittest.TestCase):
    def test_wrasb_query_params(self) -> None:
        cfg = WrasbQueryConfig(start_date="2026-08-21")
        params = cfg.to_params()
        self.assertEqual(params["init_time"], "2026-08-21T01:00")
        self.assertEqual(params["fcstraintype"], "QPESUMS_WRF")
        self.assertEqual(params["obshrs"], 0)
        self.assertEqual(params["fcsthrs"], 72)

    def test_wrasb_mock_download(self) -> None:
        mock_sess = MagicMock()
        mock_resp = MagicMock()
        mock_resp.status_code = 200
        mock_resp.json.return_value = [
            {
                "cname": "南化水庫",
                "code": "Nanhua",
                "Times": ["2026-08-21T01:00", "2026-08-21T02:00"],
                "Values": [2.5, -1.0],
            }
        ]
        mock_sess.get.return_value = mock_resp

        with tempfile.TemporaryDirectory() as tmp:
            res = download_wrasb_forecast(
                start_date="2026-08-21",
                out_dir=Path(tmp),
                session=mock_sess,
            )
            self.assertEqual(len(res["files"]), 2)
            csv_text = Path(res["files"][0]).read_text(encoding="utf-8-sig")
            self.assertIn("南化水庫", csv_text)
            self.assertIn("2026/08/21 01:00,2.5", csv_text)

    def test_codis_csv_row_formatting(self) -> None:
        dts = [
            {
                "DataTime": "2026-08-21T03:00:00",
                "StationPressure": {"Instantaneous": 972.9},
                "SeaLevelPressure": {"Instantaneous": 1009.5},
                "AirTemperature": {"Instantaneous": 22.8},
                "DewPointTemperature": {"Instantaneous": 22.4},
                "RelativeHumidity": {"Instantaneous": 98},
                "WindSpeed": {"Mean": 0.2},
                "WindDirection": {"Mean": None},
                "PeakGust": {"Maximum": 2.2, "Direction": 200},
                "Precipitation": {"Accumulation": 1},
                "PrecipitationDuration": {"Total": -9.5},
                "SunshineDuration": {"Total": -9.5},
                "GlobalSolarRadiation": {"Accumulation": 0},
                "UVIndex": {"Accumulation": -99.95},
                "SoilTemperatureAt0cm": {"Instantaneous": 24.1},
                "SoilTemperatureAt30cm": {"Instantaneous": -99.5},
            }
        ]
        rows = _dts_to_csv_rows(dts, "2026-08-21")
        self.assertEqual(rows[0][0], "03")
        self.assertEqual(rows[0][7], "--")
        self.assertEqual(rows[0][10], "1.0")
        self.assertEqual(rows[0][11], "X")
        self.assertEqual(rows[0][19], "/")

    def test_codis_station_keys(self) -> None:
        self.assertEqual(set(CODIS_STATION_META.keys()), {"C2V250", "C0M850", "C0O830", "C1M400"})


if __name__ == "__main__":
    unittest.main()
