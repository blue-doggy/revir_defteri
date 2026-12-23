# -*- coding: utf-8 -*-
"""Faz 5 paketleme bütünlüğü, Streamlit/kalıntı dosya temizliği ve ölü kod regresyon testleri."""
from __future__ import annotations

import re
import sys
import unittest
from pathlib import Path

PROJECT_ROOT = Path(__file__).resolve().parent.parent
if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))

import cafeteria as caf
import persantil as app


class TestPhase5PackagingAndCleanup(unittest.TestCase):
    def test_stale_remnant_files_and_old_root_installers_are_removed(self) -> None:
        self.assertFalse((PROJECT_ROOT / "packages.txt").exists(), "Streamlit Cloud packages.txt kalıntısı bulunmamalı")
        self.assertFalse((PROJECT_ROOT / "build_exe.spec").exists(), "İkincil eski build_exe.spec bulunmamalı")

        current_ver = (PROJECT_ROOT / "VERSION").read_text(encoding="utf-8").strip()
        expected_installer = f"RevirDefteri_Kurulum_v{current_ver}.exe"
        for exe_path in PROJECT_ROOT.glob("RevirDefteri_Kurulum_v*.exe"):
            self.assertEqual(
                exe_path.name,
                expected_installer,
                f"Kökte eski sürüm kurulum dosyası kalmamalı: {exe_path.name}",
            )

    def test_canonical_spec_and_requirements_have_zero_streamlit_and_include_all_modules(self) -> None:
        spec_path = PROJECT_ROOT / "RevirDefteri.spec"
        req_path = PROJECT_ROOT / "requirements.txt"
        self.assertTrue(spec_path.exists())
        self.assertTrue(req_path.exists())

        spec_src = spec_path.read_text(encoding="utf-8")
        req_src = req_path.read_text(encoding="utf-8")
        self.assertNotIn("streamlit", spec_src.lower())
        self.assertNotIn("streamlit", req_src.lower())

        required_modules = (
            "persantil",
            "revir_ui",
            "app_navigation",
            "report_settings_ui",
            "report_workflow_ui",
            "gemini_assistant",
            "insulin_diabetes",
            "document_studio",
            "office_suite",
            "school_calendar",
            "cafeteria",
            "food_library_service",
            "school_dormitory",
            "medication_prospectus",
            "infirmary_supply",
            "media_player",
            "screening_import",
            "omaha_care",
            "onboarding_wizard",
        )
        for mod_name in required_modules:
            self.assertIn(f"{mod_name}.py", spec_src, f"{mod_name}.py datas listesinde olmalı")
            self.assertIn(f'"{mod_name}"', spec_src, f"{mod_name} hiddenimports listesinde olmalı")

    def test_zero_streamlit_imports_or_css_selectors_across_runtime_modules(self) -> None:
        forbidden_patterns = (
            re.compile(r"^\s*(?:import|from)\s+streamlit\b", re.MULTILINE),
            re.compile(r'\[data-testid="st[A-Z]'),
            re.compile(r"\.(?:stButton|stApp|stSidebar)\b"),
        )
        for py_file in sorted(PROJECT_ROOT.glob("*.py")):
            if py_file.name == "audit_runner.py":
                continue
            src = py_file.read_text(encoding="utf-8")
            for pat in forbidden_patterns:
                self.assertIsNone(
                    pat.search(src),
                    f"{py_file.name} içinde yasaklı Streamlit izi bulundu: {pat.pattern}",
                )

    def test_confirmed_dead_functions_are_removed(self) -> None:
        self.assertFalse(hasattr(app, "_legacy_render_screening_import_section"))
        self.assertFalse(hasattr(caf, "_calc_live_invoice_totals"))


if __name__ == "__main__":
    unittest.main()
