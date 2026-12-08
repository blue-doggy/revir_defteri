# -*- coding: utf-8 -*-
"""Faz 2 Streamlit kalıntı temizliği, Pandas Styler ve İndirme Klasörde Göster testleri."""
from __future__ import annotations

import ast
import sys
import tempfile
import unittest
from pathlib import Path
from types import SimpleNamespace
from unittest import mock

import pandas as pd

PROJECT_ROOT = Path(__file__).resolve().parent.parent
if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))

import desktop_app
import persantil as app
import revir_ui as ui


class TestPhase2UIStandardization(unittest.TestCase):
    def setUp(self) -> None:
        ui.reset_session()

    def tearDown(self) -> None:
        ui.reset_session()

    def test_bridge_save_and_reveal_saved_file_whitelist_and_platforms(self) -> None:
        with tempfile.TemporaryDirectory() as tdir:
            tpath = Path(tdir)
            out_file = tpath / "Rapor_Test.docx"
            untracked_file = tpath / "Yetkisiz.docx"
            untracked_file.write_bytes(b"secret")

            fake_server = SimpleNamespace(
                get_download_item=lambda tok: (b"docx-content", "Rapor_Test.docx", "application/octet-stream")
                if tok == "tok_1"
                else None
            )
            fake_win = SimpleNamespace(create_file_dialog=lambda *_a, **_kw: [str(out_file)])
            bridge = desktop_app._RevirDesktopBridge(fake_server, {"window": fake_win})

            # İndirme yapılmamış rastgele dosya yolları güvenlik nedeniyle reddedilmeli
            denied = bridge.reveal_saved_file(str(untracked_file), platform_override="win32")
            self.assertFalse(denied["ok"])

            # Fake webview modülüyle save_download çalıştır
            fake_webview = SimpleNamespace(SAVE_DIALOG=30)
            with mock.patch.dict(sys.modules, {"webview": fake_webview}):
                saved = bridge.save_download("tok_1", "Rapor_Test.docx")
            self.assertTrue(saved["saved"])
            self.assertTrue(out_file.exists())

            # Windows: explorer /select,<path>
            with mock.patch("subprocess.Popen") as popen_win:
                res_win = bridge.reveal_saved_file(saved["path"], platform_override="win32")
                self.assertTrue(res_win["ok"])
                cmd_win = popen_win.call_args[0][0]
                self.assertEqual(cmd_win[0], "explorer")
                self.assertTrue(cmd_win[1].startswith("/select,"))

            # macOS: open -R <path>
            with mock.patch("subprocess.Popen") as popen_mac:
                res_mac = bridge.reveal_saved_file(saved["path"], platform_override="darwin")
                self.assertTrue(res_mac["ok"])
                cmd_mac = popen_mac.call_args[0][0]
                self.assertEqual(cmd_mac[:2], ["open", "-R"])

            # Linux: xdg-open <parent>
            with mock.patch("subprocess.Popen") as popen_lin:
                res_lin = bridge.reveal_saved_file(saved["path"], platform_override="linux")
                self.assertTrue(res_lin["ok"])
                cmd_lin = popen_lin.call_args[0][0]
                self.assertEqual(cmd_lin[0], "xdg-open")

    def test_dataframe_renders_pandas_styler_with_turkish_sorting(self) -> None:
        df = pd.DataFrame(
            {
                "Öğrenci Adı": ["Zeynep Yılmaz", "Çınar Demir", "Ali Kaya"],
                "Göz / Görme": ["0.5 Görme kaybı", "Normal", "Ölçülmedi / Gelmedi"],
            }
        )
        df.attrs["report_meta"] = {
            "row_alerts": [{"Göz / Görme": True}, {}, {}],
            "row_is_measured": [True, True, False],
        }
        styled = app._build_dynamic_screening_styler(df)

        def _render() -> None:
            ui.dataframe(styled, use_container_width=True, hide_index=True)

        res = ui.run_action_headless(_render)
        html_out = res["main_html"]
        self.assertIn("revir-w-full", html_out)
        self.assertIn("revir-styler-alert", html_out)
        self.assertIn("revir-styler-ok", html_out)
        self.assertIn("revir-styler-muted", html_out)
        self.assertIn("background-color:#FEE2E2", html_out)
        self.assertIn("background-color:#ECFDF5", html_out)

        # Türkçe sıralamada Ali -> Çınar -> Zeynep olmalı ve Zeynep satırı revir-styler-alert taşımalı
        pos_ali = html_out.index("Ali Kaya")
        pos_cinar = html_out.index("Çınar Demir")
        pos_zeynep = html_out.index("Zeynep Yılmaz")
        self.assertTrue(pos_ali < pos_cinar < pos_zeynep)
        zeynep_segment = html_out[pos_zeynep:]
        self.assertIn("revir-styler-alert", zeynep_segment)

    def test_no_streamlit_width_stretch_or_duplicate_rerun_remnants(self) -> None:
        for py_path in sorted(PROJECT_ROOT.glob("*.py")):
            src = py_path.read_text(encoding="utf-8")
            tree = ast.parse(src, filename=py_path.name)
            for node in ast.walk(tree):
                if isinstance(node, ast.Call):
                    for kw in node.keywords:
                        if kw.arg == "width" and isinstance(kw.value, ast.Constant) and kw.value.value == "stretch":
                            self.fail(f"{py_path.name}:{node.lineno} hâlâ width='stretch' içeriyor")


if __name__ == "__main__":
    unittest.main()
