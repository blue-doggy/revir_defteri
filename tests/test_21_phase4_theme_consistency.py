# -*- coding: utf-8 -*-
"""Faz 4 Dark Mode, Liquid Glass ve modüller arası semantik CSS tema tutarlılığı testleri."""
from __future__ import annotations

import sys
import unittest
from pathlib import Path

PROJECT_ROOT = Path(__file__).resolve().parent.parent
if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))

import document_studio as dstudio
import infirmary_supply as supply
import medication_prospectus as mprosp
import persantil as app
import revir_ui as ui
import school_calendar as scal
from tests.db_test_helper import isolated_real_db


class TestPhase4ThemeConsistency(unittest.TestCase):
    def setUp(self) -> None:
        self.ctx = isolated_real_db()
        self.tmp_p, self.db_p, self.connect = self.ctx.__enter__()
        ui.reset_session()

    def tearDown(self) -> None:
        ui.reset_session()
        self.ctx.__exit__(None, None, None)

    def test_build_app_css_defines_semantic_variables_and_dark_glass_overrides(self) -> None:
        default_theme = app.THEME_PRESETS["Klinik Turkuaz (Varsayılan)"]
        glass_theme_key = "Liquid Glass (Akıcı Cam)"
        glass_theme = app.THEME_PRESETS[glass_theme_key]

        css_light = app.build_app_css(
            "",
            "",
            "15px",
            "1.5rem",
            default_theme,
            "Klinik Turkuaz (Varsayılan)",
            "Kapalı (Dark Mode'a Adapte Olma - Sabit Aydınlık)",
        )
        for token in (
            "--surface-subtle:",
            "--status-success-bg:",
            "--status-warning-bg:",
            "--status-info-bg:",
            "--status-danger-bg:",
            "--status-purple-bg:",
            "--status-orange-bg:",
            "--status-neutral-bg:",
        ):
            self.assertIn(token, css_light)
        self.assertNotIn("{{", css_light)
        self.assertNotIn("if is_glass", css_light)

        css_dark_glass = app.build_app_css(
            "",
            "",
            "15px",
            "1.5rem",
            glass_theme,
            glass_theme_key,
            "Açık (Daima Karanlık Mod - Yüksek Kontrastlı Koyu)",
        )
        self.assertIn("rgba(30, 41, 59, 0.76)", css_dark_glass)
        self.assertIn("rgba(9, 13, 22, 0.78)", css_dark_glass)
        self.assertIn("rgba(15, 23, 42, 0.66)", css_dark_glass)
        self.assertNotIn("{{", css_dark_glass)
        self.assertNotIn("if is_glass", css_dark_glass)

    def test_school_calendar_has_zero_bg_card_typos_and_renders_with_theme_vars(self) -> None:
        src = (PROJECT_ROOT / "school_calendar.py").read_text(encoding="utf-8")
        self.assertNotIn("var(--bg-card)", src)
        self.assertIn("var(--card-bg)", src)
        self.assertIn("var(--surface-subtle)", src)

        badge = scal.render_symbol_badge("half_day")
        self.assertIn("var(--status-orange-bg)", badge)

        res = ui.run_action_headless(
            lambda: scal.render_overview_calendar_widget(
                connect_db_fn=self.connect,
                get_active_gemini_config_fn=lambda: {"enabled": False, "api_key": ""},
            )
        )
        html_out = str(res.get("main_html", ""))
        self.assertNotIn("var(--bg-card)", html_out)
        self.assertIn("var(--card-bg)", html_out)

    def test_vaccination_matrix_and_ui_modules_use_semantic_theme_variables(self) -> None:
        with self.connect() as conn:
            conn.execute("INSERT OR IGNORE INTO classes(name) VALUES ('1-A')")
            cid = conn.execute("SELECT id FROM classes WHERE name='1-A'").fetchone()["id"]
            sid = int(
                conn.execute(
                    "INSERT INTO students(class_id, person_type, student_no, full_name, sex, birth_date) VALUES (?, 'Öğrenci', '101', 'Aşı Test Öğrenci', 'E', '2019-03-15')",
                    (cid,),
                ).lastrowid
            )
        app.save_student_vaccination(sid, "hep_b_1", True, administered_date="2019-03-15")

        vac_html = app.build_vaccination_matrix_html(sid, "2019-03-15")
        self.assertIn("var(--status-success-bg)", vac_html)
        self.assertIn("var(--surface-subtle)", vac_html)

        for rel_file in ("document_studio.py", "infirmary_supply.py", "medication_prospectus.py", "revir_ui.py"):
            content = (PROJECT_ROOT / rel_file).read_text(encoding="utf-8")
            self.assertNotIn("var(--bg-card)", content)
        self.assertIn("var(--surface-subtle)", (PROJECT_ROOT / "document_studio.py").read_text(encoding="utf-8"))
        self.assertIn("var(--text-heading)", (PROJECT_ROOT / "infirmary_supply.py").read_text(encoding="utf-8"))
        self.assertIn("var(--mint)", (PROJECT_ROOT / "medication_prospectus.py").read_text(encoding="utf-8"))


if __name__ == "__main__":
    unittest.main()
