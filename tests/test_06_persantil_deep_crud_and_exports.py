"""Deep CRUD, exports, main() render, and edge-case tests for persantil.py."""
from __future__ import annotations

import sys
import unittest
from datetime import date, datetime
from pathlib import Path
from unittest import mock

import pandas as pd

PROJECT_ROOT = Path(__file__).resolve().parent.parent
if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))

import persantil
import revir_ui
from tests.db_test_helper import isolated_real_db


class TestPersantilDeepCRUDAndExports(unittest.TestCase):
    def setUp(self):
        self.ctx = isolated_real_db()
        self.tmp_p, self.db_p, self.connect = self.ctx.__enter__()
        revir_ui.reset_session()

    def tearDown(self):
        self.ctx.__exit__(None, None, None)

    def test_main_headless_render(self):
        with mock.patch("school_calendar.get_prayer_times_for_province", return_value={
            "İmsak": "06:00", "Güneş": "07:30", "Öğle": "12:50", "İkindi": "15:20", "Akşam": "17:45", "Yatsı": "19:05"
        }):
            out = revir_ui.run_action_headless(persantil.main, {"action": "render"})
        self.assertIn("main_html", out)
        self.assertNotIn("Çalışma Zamanı Hatası", out["main_html"])

    def test_docx_and_excel_export_builders_with_turkish_unicode(self):
        docx_bytes = persantil.build_ai_custom_report_docx(
            title="Özel Sağlık Raporu ĞÜŞİÖÇ",
            subtitle="Alt Başlık",
            raw_markdown="## Bulgular\n- Öğrenci durumu normal.\n- **Takip** önerilir.",
        )
        self.assertTrue(isinstance(docx_bytes, (bytes, bytearray)) and len(docx_bytes) > 100)

        xlsx_bytes = persantil.build_ai_custom_report_excel(
            title="Tarama Listesi ĞÜŞİÖÇ",
            df=pd.DataFrame([{"Ad Soyad": "Ömer Şahin", "Sınıf": "4-A", "Boy": 140.5}]),
            raw_markdown="Not 1: Normal",
        )
        self.assertTrue(isinstance(xlsx_bytes, (bytes, bytearray)) and len(xlsx_bytes) > 100)

    def test_dialogs_render_headless(self):
        with self.connect() as c:
            c.execute("INSERT INTO classes(name) VALUES ('4-A')")
            c.execute(
                "INSERT INTO students(class_id, full_name, student_no, sex, birth_date, person_type) VALUES (1, 'Ömer Şahin', '101', 'E', '2016-05-01', 'Öğrenci')"
            )
            c.execute(
                "INSERT INTO visits(student_id, visit_date, visit_time, complaint) VALUES (1, '2026-11-22', '10:00', 'Baş ağrısı')"
            )
            c.commit()
        persantil.set_active_person(1)
        revir_ui.session_state["active_person_id"] = 1

        for dlg_call in [
            lambda: persantil.open_class_manager_dialog(),
            lambda: persantil.open_new_profile_dialog("Öğrenci"),
            lambda: persantil.open_edit_profile_dialog(1),
            lambda: persantil.open_add_medication_dialog(1),
            lambda: persantil.open_screening_dialog(1),
            lambda: persantil.open_person_dossier_dialog(1),
            lambda: persantil.open_gemini_api_guide_dialog(),
        ]:
            with self.subTest(dlg=dlg_call):
                revir_ui.reset_session()
                revir_ui.session_state["active_person_id"] = 1
                out = revir_ui.run_action_headless(dlg_call, {"action": "render"})
                self.assertIn("main_html", out)
                self.assertNotIn("Çalışma Zamanı Hatası", out["main_html"])

    def test_edge_cases_empty_and_invalid_inputs(self):
        # Empty / None / extreme values on core helpers
        self.assertEqual(persantil.format_file_size(0), "0 B")
        self.assertIsInstance(persantil.format_file_size(-5), str)
        self.assertEqual(persantil._slugify_person_name("Şükran Öğütçü!"), "sukran_ogutcu")
        self.assertIsNone(persantil.age_in_months(None, date(2026, 11, 22)))
        self.assertIsNone(persantil.age_in_months("", date(2026, 11, 22)))
        self.assertIsNone(persantil.evaluate_measurement(None, "Boy (cm)", "E", 120))
        self.assertIsNone(persantil.evaluate_measurement(-10.0, "Boy (cm)", "E", 120))
        self.assertIsNone(persantil.get_person_by_id(999999))

    def test_gemini_chat_pdf_create_profiles_classes_and_teachers(self):
        import base64
        import json
        import gemini_assistant

        fake_pdf = b"%PDF-1.4\n1 0 obj<<>>endobj\ntrailer<<>>\n%%EOF"
        ai_payload = {
            "action": "create_profiles",
            "classes": [{"name": "4-B", "teacher_name": "Fatma Şahin"}],
            "students": [
                {
                    "full_name": "Zeynep Öztürk",
                    "class_name": "4-B",
                    "student_no": "214",
                    "sex": "K",
                    "birth_date": "2016-03-11",
                    "guardian_name": "Mehmet Öztürk",
                    "guardian_phone": "0532 000 11 22",
                    "allergies": "Polen",
                    "blood_group": "A Rh+",
                }
            ],
            "staff": [
                {
                    "full_name": "Fatma Şahin",
                    "role": "Öğretmen",
                    "class_name": "4-B",
                    "sex": "K",
                    "phone": "0505 111 22 33",
                }
            ],
        }
        fake_reply = f"PDF incelendi, sınıf ve profiller oluşturuluyor.\n[[REVIR_EXPORT:{json.dumps(ai_payload, ensure_ascii=False)}]]"
        with mock.patch.object(gemini_assistant, "call_gemini", return_value=(True, fake_reply, "gemini-3-flash-preview")):
            ok, clean_txt, _m, _tr, export_spec, _w = gemini_assistant.chat_with_gemini_assistant(
                api_key="test",
                model="gemini-3-flash-preview",
                user_message="Ekli PDF'den sınıfları, öğretmenleri ve öğrencileri oluştur",
                attachments=[{"name": "sinif_listesi.pdf", "type": "application/pdf", "data_b64": base64.b64encode(fake_pdf).decode("ascii")}],
            )
        self.assertTrue(ok)
        self.assertIsInstance(export_spec, dict)
        self.assertEqual(export_spec["action"], "create_profiles")

        dls, note = persantil._execute_gemini_chat_export(export_spec, None, clean_txt)
        self.assertEqual(dls, [])
        self.assertIn("1 sınıf", note)
        self.assertIn("1 öğrenci profili", note)
        self.assertIn("1 öğretmen/personel profili", note)

        with self.connect() as c:
            cls_row = c.execute("SELECT name, teacher_name FROM classes WHERE name='4-B'").fetchone()
            self.assertIsNotNone(cls_row)
            self.assertEqual(cls_row["teacher_name"], "Fatma Şahin")
            stu_row = c.execute("SELECT id, full_name, student_no, person_type FROM students WHERE full_name='Zeynep Öztürk'").fetchone()
            self.assertIsNotNone(stu_row)
            self.assertEqual(stu_row["person_type"], "Öğrenci")
            hp_row = c.execute("SELECT allergies, blood_group FROM health_profiles WHERE student_id=?", (stu_row["id"],)).fetchone()
            self.assertEqual(hp_row["allergies"], "Polen")
            stf_row = c.execute("SELECT full_name, person_type FROM students WHERE full_name='Fatma Şahin'").fetchone()
            self.assertIsNotNone(stf_row)
            self.assertEqual(stf_row["person_type"], "Öğretmen")

    def test_gemini_chat_requires_confirmation_before_write_or_delete_and_preserves_classes(self):
        import json
        import gemini_assistant

        with self.connect() as c:
            c.execute("INSERT INTO classes(name) VALUES ('Mevcut-1A')")
            c.execute("INSERT INTO classes(name) VALUES ('Silinecek-Bos')")
            c.commit()

        # 1. Simulate chat create_profiles -> MUST return write_proposal and NOT mutate DB yet
        create_payload = {
            "action": "create_profiles",
            "classes": [{"name": "Yeni-2A", "teacher_name": "Kemal Demir"}],
            "students": [{"full_name": "Ece Yılmaz", "class_name": "Yeni-2A", "student_no": "501", "sex": "K"}],
        }
        fake_reply = f"Yeni-2A sınıfı ve Ece Yılmaz eklenecek. Onaylıyor musunuz?\n[[REVIR_EXPORT:{json.dumps(create_payload, ensure_ascii=False)}]]"
        with mock.patch.object(persantil, "_get_active_gemini_config", return_value=(True, "k", "gemini-3-flash-preview")), \
             mock.patch.object(gemini_assistant, "chat_with_gemini_assistant", return_value=(True, "Yeni-2A sınıfı eklenecek.", "gemini-3-flash-preview", "", create_payload, None)):
            res = persantil._handle_floating_gemini_chat({"message": "Yeni-2A ekle"}, [])

        self.assertTrue(res["ok"])
        self.assertIsNotNone(res.get("write_proposal"))
        self.assertEqual(res["write_proposal"]["mode"], "batch_action")
        self.assertFalse(res["write_proposal"]["is_destructive"])
        with self.connect() as c:
            self.assertIsNone(c.execute("SELECT id FROM classes WHERE name='Yeni-2A'").fetchone())

        # Confirm -> now DB mutates, AND Mevcut-1A is still preserved
        apply_res = persantil._handle_floating_gemini_apply_write({"token": res["write_proposal"]["token"]})
        self.assertTrue(apply_res["ok"])
        with self.connect() as c:
            self.assertIsNotNone(c.execute("SELECT id FROM classes WHERE name='Yeni-2A'").fetchone())
            self.assertIsNotNone(c.execute("SELECT id FROM classes WHERE name='Mevcut-1A'").fetchone())
            self.assertIsNotNone(c.execute("SELECT id FROM students WHERE full_name='Ece Yılmaz'").fetchone())

        # 2. Simulate chat delete_records -> MUST return destructive write_proposal and NOT delete yet
        del_payload = {"action": "delete_records", "classes": ["Silinecek-Bos"]}
        with mock.patch.object(persantil, "_get_active_gemini_config", return_value=(True, "k", "gemini-3-flash-preview")), \
             mock.patch.object(gemini_assistant, "chat_with_gemini_assistant", return_value=(True, "Silinecek-Bos silinecek. Onaylıyor musunuz?", "gemini-3-flash-preview", "", del_payload, None)):
            res_del = persantil._handle_floating_gemini_chat({"message": "Silinecek-Bos şubesini sil"}, [])

        self.assertTrue(res_del["write_proposal"]["is_destructive"])
        with self.connect() as c:
            self.assertIsNotNone(c.execute("SELECT id FROM classes WHERE name='Silinecek-Bos'").fetchone())

        apply_del = persantil._handle_floating_gemini_apply_write({"token": res_del["write_proposal"]["token"]})
        self.assertTrue(apply_del["ok"])
        with self.connect() as c:
            self.assertIsNone(c.execute("SELECT id FROM classes WHERE name='Silinecek-Bos'").fetchone())
            self.assertIsNotNone(c.execute("SELECT id FROM classes WHERE name='Mevcut-1A'").fetchone())
            self.assertIsNotNone(c.execute("SELECT id FROM classes WHERE name='Yeni-2A'").fetchone())

    def test_text_selection_enabled_in_desktop_and_css(self):
        desktop_src = (PROJECT_ROOT / "desktop_app.py").read_text(encoding="utf-8")
        self.assertIn("text_select=True", desktop_src)
        css = persantil.build_app_css(
            "'DM Sans', sans-serif", "", "15px", "1.4rem",
            persantil.THEME_PRESETS["Klinik Turkuaz (Varsayılan)"],
            "Klinik Turkuaz (Varsayılan)",
            "Otomatik (Sistem Temasına ve Dark Mode'a Uyarla)",
        )
        self.assertIn("user-select: text", css)

    def test_gemini_rename_classes_and_sql_update_coercion_with_merge_and_confirm(self):
        import gemini_assistant

        with self.connect() as c:
            cur_old = c.execute("INSERT INTO classes(name, teacher_name) VALUES ('Özel Eğitim Ana Sınıfı / A Şubesi', 'BETÜL CANSU')")
            old_cid = cur_old.lastrowid
            c.execute("INSERT INTO classes(name) VALUES ('A Şubesi')")  # pre-existing empty collision branch
            c.execute("INSERT INTO classes(name, teacher_name) VALUES ('Özel Eğitim Ana Sınıfı / B Şubesi', 'CENNET SÖNMEZ')")
            c.execute("INSERT INTO students(class_id, full_name, sex, person_type) VALUES (?, 'Ali Can', 'E', 'Öğrenci')", (old_cid,))
            c.commit()

        # Simulate Gemini mistakenly emitting UPDATE classes inside sql_export
        bad_sql_spec = {
            "action": "sql_export",
            "sql": "UPDATE classes SET name = REPLACE(name, 'Özel Eğitim Ana Sınıfı / ', '') WHERE name LIKE 'Özel Eğitim Ana Sınıfı / %'",
        }
        with mock.patch.object(persantil, "_get_active_gemini_config", return_value=(True, "k", "gemini-3-flash-preview")), \
             mock.patch.object(gemini_assistant, "chat_with_gemini_assistant", return_value=(True, "Sınıf adları sadeleştirilecek.", "gemini-3-flash-preview", "", bad_sql_spec, None)):
            res = persantil._handle_floating_gemini_chat({"message": "sınıf adlarından özel eğitim ana sınıfı / kısmını sil"}, [])

        self.assertTrue(res["ok"])
        self.assertNotIn("Güvenlik gereği", res["reply_text"])
        self.assertIsNotNone(res.get("write_proposal"))
        self.assertEqual(res["write_proposal"]["mode"], "batch_action")
        self.assertTrue(any("A Şubesi" in it for it in res["write_proposal"]["items"]))

        # Confirm -> merges A Şubesi (preserving Ali Can + BETÜL CANSU) and renames B Şubesi cleanly
        apply_res = persantil._handle_floating_gemini_apply_write({"token": res["write_proposal"]["token"]})
        self.assertTrue(apply_res["ok"])
        with self.connect() as c:
            cls_names = sorted([r["name"] for r in c.execute("SELECT name FROM classes").fetchall()])
            self.assertNotIn("Özel Eğitim Ana Sınıfı / A Şubesi", cls_names)
            self.assertNotIn("Özel Eğitim Ana Sınıfı / B Şubesi", cls_names)
            self.assertIn("A Şubesi", cls_names)
            self.assertIn("B Şubesi", cls_names)
            row_a = c.execute("SELECT id, teacher_name FROM classes WHERE name='A Şubesi'").fetchone()
            self.assertEqual(row_a["teacher_name"], "BETÜL CANSU")
            stu = c.execute("SELECT class_id FROM students WHERE full_name='Ali Can'").fetchone()
            self.assertEqual(stu["class_id"], row_a["id"])

    def test_topbar_ai_pill_toggles_ai_mode_and_redirects_without_key(self):
        import gemini_assistant
        import revir_ui

        persantil.save_app_settings({"gemini_enabled": "1", "gemini_floating_chat": "1"})
        persantil.clear_all_data_caches()

        # 1. With API key configured: clicking topbar AI pill toggles AI OFF then back ON
        with mock.patch.object(gemini_assistant, "get_api_key", return_value="AIzaFakeKey12345"):
            res_init = revir_ui.run_action_headless(persantil.main, {"action": "init"})
            self.assertIn("🤖 AI ·", res_init["topbar_html"])
            self.assertIn("window.__revirTopbarAction('toggle_ai', '')", res_init["topbar_html"])
            self.assertTrue(res_init["floating_chat_enabled"])

            # Click pill -> AI OFF
            res_off = revir_ui.run_action_headless(
                persantil.main,
                {"action": "topbar_action", "key": "toggle_ai", "value": ""},
            )
            self.assertIn("⚪ AI Kapalı", res_off["topbar_html"])
            self.assertFalse(res_off["floating_chat_enabled"])
            self.assertEqual(persantil.get_app_settings().get("gemini_enabled"), "0")
            self.assertFalse(revir_ui.session_state.get("cfg_gemini_enabled_toggle"))

            # Click pill again -> AI ON
            res_on = revir_ui.run_action_headless(
                persantil.main,
                {"action": "topbar_action", "key": "toggle_ai", "value": ""},
            )
            self.assertIn("🤖 AI ·", res_on["topbar_html"])
            self.assertTrue(res_on["floating_chat_enabled"])
            self.assertEqual(persantil.get_app_settings().get("gemini_enabled"), "1")
            self.assertTrue(revir_ui.session_state.get("cfg_gemini_enabled_toggle"))

        # 2. Without API key configured: clicking topbar AI pill navigates to Gemini AI settings with warning
        revir_ui.reset_session()
        persantil.save_app_settings({"gemini_enabled": "0", "gemini_api_key": ""})
        persantil.clear_all_data_caches()
        with mock.patch.object(gemini_assistant, "get_api_key", return_value=""):
            revir_ui.run_action_headless(persantil.main, {"action": "init"})
            res_nokey = revir_ui.run_action_headless(
                persantil.main,
                {"action": "topbar_action", "key": "toggle_ai", "value": ""},
            )
            self.assertEqual(res_nokey["active_page"], "⚙️ Ayarlar")
            self.assertIn("API anahtarı", res_nokey["main_html"])

    def test_github_release_update_check_download_and_installer_open(self):
        import io as _io
        import urllib.error
        import revir_ui

        # 1. Version parsing and comparison boundaries
        self.assertEqual(persantil._parse_version_tuple("RevirDefteri_Kurulum_v1.16.16.exe"), (1, 16, 16))
        self.assertEqual(persantil._parse_version_tuple("RevirDefteri_macOS_arm64_v1.17.2.dmg"), (1, 17, 2))
        self.assertEqual(persantil._compare_versions("v1.16.9", "1.16.16"), -1)
        self.assertEqual(persantil._compare_versions("1.16", "1.16.0"), 0)
        self.assertEqual(persantil._compare_versions("v2.0.0", "1.99.99"), 1)

        sample_releases = [
            {
                "tag_name": "v1.99.0",
                "name": "Okul Revir Defteri v1.99.0",
                "draft": False,
                "prerelease": False,
                "html_url": "https://github.com/blue-doggy/revir_defteri/releases/tag/v1.99.0",
                "published_at": "2026-11-22T11:00:00Z",
                "body": "- Yeni ozellikler\n- Hata duzeltmeleri",
                "assets": [
                    {
                        "name": "RevirDefteri_Kurulum_v1.99.0.exe",
                        "size": 115000000,
                        "browser_download_url": "https://github.com/blue-doggy/revir_defteri/releases/download/v1.99.0/RevirDefteri_Kurulum_v1.99.0.exe",
                        "content_type": "application/x-msdownload",
                        "updated_at": "2026-11-22T11:05:00Z",
                    }
                    # Note: .dmg not yet built for v1.99.0!
                ],
            },
            {
                "tag_name": "v1.98.0",
                "name": "Okul Revir Defteri v1.98.0",
                "draft": False,
                "prerelease": False,
                "html_url": "https://github.com/blue-doggy/revir_defteri/releases/tag/v1.98.0",
                "published_at": "2026-11-21T11:00:00Z",
                "body": "- macOS dmg dahil tam surum",
                "assets": [
                    {
                        "name": "RevirDefteri_Kurulum_v1.98.0.exe",
                        "size": 114000000,
                        "browser_download_url": "https://github.com/blue-doggy/revir_defteri/releases/download/v1.98.0/RevirDefteri_Kurulum_v1.98.0.exe",
                    },
                    {
                        "name": "RevirDefteri_macOS_arm64_v1.98.0.dmg",
                        "size": 148000000,
                        "browser_download_url": "https://github.com/blue-doggy/revir_defteri/releases/download/v1.98.0/RevirDefteri_macOS_arm64_v1.98.0.dmg",
                    },
                ],
            },
        ]

        class _FakeResp:
            def __init__(self, payload_bytes: bytes):
                self._buf = _io.BytesIO(payload_bytes)

            def read(self, n: int = -1) -> bytes:
                return self._buf.read(n)

            def __enter__(self):
                return self

            def __exit__(self, *args):
                return False

        import json as _json
        api_bytes = _json.dumps(sample_releases).encode("utf-8")

        # 2. Windows detects v1.99.0 .exe, macOS selects v1.98.0 .dmg (and notes v1.99.0 pending)
        with mock.patch("urllib.request.urlopen", side_effect=lambda req, timeout=12: _FakeResp(api_bytes)):
            win_res = persantil.check_for_github_release_updates(platform_override="win32", current_version="1.16.16")
        self.assertTrue(win_res["success"])
        self.assertTrue(win_res["has_updates"])
        self.assertEqual(win_res["latest_version"], "1.99.0")
        self.assertEqual(win_res["asset"]["name"], "RevirDefteri_Kurulum_v1.99.0.exe")
        self.assertEqual(win_res["asset"]["size_bytes"], 115000000)
        self.assertIn("MB", win_res["asset"]["size_str"])

        with mock.patch("urllib.request.urlopen", side_effect=lambda req, timeout=12: _FakeResp(api_bytes)):
            mac_res = persantil.check_for_github_release_updates(platform_override="darwin", current_version="1.16.16")
        self.assertTrue(mac_res["success"])
        self.assertTrue(mac_res["has_updates"])
        self.assertEqual(mac_res["latest_version"], "1.98.0")
        self.assertEqual(mac_res["asset"]["name"], "RevirDefteri_macOS_arm64_v1.98.0.dmg")
        self.assertIn("v1.99.0", mac_res["pending_build_note"])

        # Already up to date against macOS .dmg v1.98.0
        with mock.patch("urllib.request.urlopen", side_effect=lambda req, timeout=12: _FakeResp(api_bytes)):
            mac_cur = persantil.check_for_github_release_updates(platform_override="darwin", current_version="1.98.0")
        self.assertTrue(mac_cur["success"])
        self.assertFalse(mac_cur["has_updates"])

        # Network failure graceful handling
        with mock.patch("urllib.request.urlopen", side_effect=urllib.error.URLError("offline")):
            err_res = persantil.check_for_github_release_updates()
        self.assertFalse(err_res["success"])
        self.assertFalse(err_res["has_updates"])
        self.assertIn("bağlanılamadı", err_res["message"])

        # 3. Streaming installer download & launch helpers in tmp dir
        dl_dir = self.tmp_p / "downloads"
        fake_dmg = b"DMG_PAYLOAD_" * 500
        with mock.patch("urllib.request.urlopen", side_effect=lambda req, timeout=120: _FakeResp(fake_dmg)):
            ok_dl, dl_path, msg_dl = persantil.download_github_release_asset(
                "https://github.com/blue-doggy/revir_defteri/releases/download/v1.98.0/RevirDefteri_macOS_arm64_v1.98.0.dmg",
                "RevirDefteri_macOS_arm64_v1.98.0.dmg",
                expected_size=len(fake_dmg),
                target_dir=dl_dir,
            )
        self.assertTrue(ok_dl, msg_dl)
        self.assertIsNotNone(dl_path)
        self.assertEqual(dl_path.read_bytes(), fake_dmg)

        # Invalid URL rejected
        ok_bad, _, _ = persantil.download_github_release_asset("http://insecure/file.exe", "file.exe", target_dir=dl_dir)
        self.assertFalse(ok_bad)

        # Installer open & reveal commands (mocked Popen / os.startfile)
        import os as _os
        import subprocess as _sp
        with mock.patch.object(_sp, "Popen") as p_mock:
            ok_op, _ = persantil.open_downloaded_installer(dl_path, platform_override="darwin", reveal_only=False)
            self.assertTrue(ok_op)
            p_mock.assert_called_with(["open", str(dl_path)], close_fds=True)

            ok_rv, _ = persantil.open_downloaded_installer(dl_path, platform_override="darwin", reveal_only=True)
            self.assertTrue(ok_rv)
            p_mock.assert_called_with(["open", "-R", str(dl_path)], close_fds=True)

            # Windows launcher & reveal
            with mock.patch.object(_os, "startfile", create=True) as sf_mock:
                ok_win, _ = persantil.open_downloaded_installer(dl_path, platform_override="win32", reveal_only=False)
                self.assertTrue(ok_win)
                sf_mock.assert_called_with(str(dl_path))
            ok_win_rv, _ = persantil.open_downloaded_installer(dl_path, platform_override="win32", reveal_only=True)
            self.assertTrue(ok_win_rv)
            p_mock.assert_called_with(["explorer", f"/select,{dl_path}"], close_fds=True)

        # 4. Headless UI Settings -> Sürüm & Güncelleme displays asset info and download button
        revir_ui.reset_session()
        revir_ui.session_state["main_menu_page"] = "⚙️ Ayarlar"
        revir_ui.session_state["settings_vertical_nav"] = "💾 Veri, İçe Aktar & Sistem"
        revir_ui.session_state["last_update_check_result"] = mac_res
        out_ui = revir_ui.run_action_headless(persantil.main, {"action": "init"})
        html_ui = out_ui.get("main_html") or ""
        self.assertIn("RevirDefteri_macOS_arm64_v1.98.0.dmg", html_ui)
        self.assertIn(mac_res["asset"]["size_str"], html_ui)
        self.assertIn("Güncelleme Paketini İndir", html_ui)

    def test_ai_phases_1_2_3_integration_and_headless_ui(self):
        import io as _io
        import gemini_assistant
        import revir_ui

        # 1. Stale "sesli" UI text removed, Katı KVKK PDF Mode added & persisted, new context chips cover all pages
        revir_ui.reset_session()
        revir_ui.session_state["main_menu_page"] = "⚙️ Ayarlar"
        revir_ui.session_state["settings_vertical_nav"] = "🤖 Yapay Zekâ (Gemini) & KVKK"
        out_set = revir_ui.run_action_headless(persantil.main, {"action": "init"})
        set_html = out_set.get("main_html") or ""
        self.assertNotIn("Sesli Konuşma", set_html)
        self.assertNotIn("sesli konuşma", set_html)
        self.assertIn("Katı KVKK PDF Modu", set_html)

        with mock.patch.object(persantil, "_get_active_gemini_config", return_value=(True, "k", "m")):
            cmds = persantil._handle_cmd_search("Klinik Asistan")
        self.assertTrue(any(c["kind"] == "open_chat" for c in cmds))
        self.assertTrue(all("Sesli" not in c["subtitle"] for c in cmds))

        for pg in ("📅 Takvim & Planlama", "🖨️ Raporlar", "📏 Ölçüm ve Gelişim", "💓 Vital Takip", "📋 Sağlık Profili ve Bakım Planı", "👫 Yetişkinler"):
            chips = persantil._build_context_chat_chips(pg)
            self.assertGreaterEqual(len(chips), 4)
            self.assertNotEqual(chips[0]["label"], "🩺 Kişiyi Özetle")

        # 2. Chat [[REVIR_WRITE]] supports student_vaccinations & school_screenings WITH mandatory confirmation
        with self.connect() as c:
            c.execute("INSERT INTO classes(name) VALUES ('2-B')")
            cid = c.execute("SELECT id FROM classes WHERE name='2-B'").fetchone()["id"]
            c.execute("INSERT INTO students(class_id, full_name, student_no, birth_date, sex, person_type) VALUES (?, 'Deniz Aydın', '77', '2018-04-05', 'E', 'Öğrenci')", (cid,))
            sid = c.execute("SELECT id FROM students WHERE full_name='Deniz Aydın'").fetchone()["id"]
            c.execute("INSERT INTO classes(name) VALUES ('Sivil / Diğer')")
            c.execute("INSERT INTO students(class_id, full_name, student_no, sex, person_type) VALUES ((SELECT id FROM classes WHERE name='Sivil / Diğer'), 'Öğrt. Kemal Çelik', 'Öğretmen', 'E', 'Sivil / diğer kişi')")
            c.execute("INSERT INTO isolation_records(student_id, disease_name, detected_date, expected_return_date, status, notes, created_at) VALUES (?, 'Suçiçeği', '2026-11-20', '2026-11-27', 'İzolasyonda / İstirahatte', 'Ev izlemi', '2026-11-20T09:00')", (sid,))
            c.execute("INSERT INTO seizure_logs(student_id, seizure_date, seizure_time, duration_seconds, seizure_type, triggers, observations, created_at) VALUES (?, '2026-11-18', '10:15', 40, 'Absans', 'Uykusuzluk', 'Kısa dalma', '2026-11-18T10:20')", (sid,))
            c.execute("INSERT INTO infirmary_inventory(item_name, category, quantity, min_threshold, expiry_date, updated_at) VALUES ('Gazlı Bez', 'Pansuman', 2, 5, '2026-12-01', '2026-11-22')")
            c.execute("INSERT INTO fridge_temp_logs(log_date, log_time, fridge_temp_c, room_temp_c, created_at) VALUES ('2026-11-22', '08:30', 9.2, 22.0, '2026-11-22T08:30')")
            c.commit()

        write_spec = {
            "person_hint": "Deniz Aydın",
            "document_type": "Aşı ve Tarama",
            "document_date": "2026-11-21",
            "vaccinations": [{"vaccine_code": "kkk_2", "is_done": True, "administered_date": "2026-11-15", "facility": "ASM"}],
            "school_screenings": {"screening_date": "2026-11-21", "height_cm": 128.0, "weight_kg": 26.5, "vision_right": "10/10"},
        }
        with mock.patch.object(persantil, "_get_active_gemini_config", return_value=(True, "k", "m")), \
             mock.patch.object(gemini_assistant, "chat_with_gemini_assistant", return_value=(True, "Aşı ve tarama kartı onayınıza hazır.", "m", "", None, write_spec)):
            chat_res = persantil._handle_floating_gemini_chat({"message": "Deniz Aydın aşı ve tarama kaydını ekle"}, [])
        self.assertTrue(chat_res["ok"])
        self.assertIsNotNone(chat_res.get("write_proposal"))
        self.assertTrue(any("Aşı Takvimi" in it for it in chat_res["write_proposal"]["items"]))
        self.assertTrue(any("Okul Sağlık Taraması" in it for it in chat_res["write_proposal"]["items"]))

        # Before confirmation, DB must remain empty
        with self.connect() as c:
            self.assertEqual(c.execute("SELECT COUNT(*) FROM student_vaccinations WHERE student_id=?", (sid,)).fetchone()[0], 0)
            self.assertEqual(c.execute("SELECT COUNT(*) FROM school_screenings WHERE student_id=?", (sid,)).fetchone()[0], 0)

        ap_res = persantil._handle_floating_gemini_apply_write({"token": chat_res["write_proposal"]["token"], "student_id": sid})
        self.assertTrue(ap_res["ok"], ap_res)
        with self.connect() as c:
            vac_row = c.execute("SELECT vaccine_code, is_done FROM student_vaccinations WHERE student_id=?", (sid,)).fetchone()
            scr_row = c.execute("SELECT height_cm, weight_kg FROM school_screenings WHERE student_id=?", (sid,)).fetchone()
        self.assertEqual(vac_row["vaccine_code"], "kkk_2")
        self.assertEqual(scr_row["height_cm"], 128.0)

        # 3. Phase 3 AI complex screening column mapper normalizes weird headers + meter/gram units locally
        df_weird = pd.DataFrame([
            {"Şube": "2-B", "Ad": "Deniz", "Soyad": "Aydın", "Cins": "Erkek", "D.Tar": "2018-04-05", "Boy (m)": 1.32, "Ağırlık (g)": 28400},
        ])
        x_buf = _io.BytesIO()
        df_weird.to_excel(x_buf, index=False)
        fake_ai_map = {
            "mode": "column_mapping",
            "explanation": "Boy m->cm, kilo g->kg çevrildi.",
            "column_map": {"class_name": "Şube", "first_name": "Ad", "last_name": "Soyad", "sex": "Cins", "birth_date": "D.Tar", "height_cm": "Boy (m)", "weight_kg": "Ağırlık (g)"},
            "height_unit": "m",
            "weight_unit": "g",
        }
        with mock.patch.object(gemini_assistant, "map_screening_table_with_gemini", return_value=(True, fake_ai_map, "m")):
            ok_map, mapped_rows, map_note = persantil.parse_screening_file_with_ai_fallback(x_buf.getvalue(), "tarama_farkli.xlsx", "k", "m")
        self.assertTrue(ok_map)
        self.assertEqual(len(mapped_rows), 1)
        self.assertEqual(mapped_rows[0]["full_name"], "Deniz Aydın")
        self.assertAlmostEqual(mapped_rows[0]["height_cm"], 132.0)
        self.assertAlmostEqual(mapped_rows[0]["weight_kg"], 28.4)
        self.assertIn("çevrildi", map_note)

        # 4. Headless UI smoke check for all new Faz 2 & Faz 3 panels with AI ON
        with mock.patch.object(persantil, "_get_active_gemini_config", return_value=(True, "k", "m")):
            person_row = persantil.get_person_by_id(sid)
            with self.connect() as _chp:
                hp_row = _chp.execute("SELECT * FROM health_profiles WHERE student_id=?", (sid,)).fetchone()

            revir_ui.reset_session()
            vac_out = revir_ui.run_action_headless(lambda: persantil._render_dossier_tab_vaccinations(person_row, sid, hp_row))
            self.assertIn("Gemini AI Aşı Asistanı", vac_out["main_html"])

            revir_ui.reset_session()
            sz_out = revir_ui.run_action_headless(lambda: persantil._render_dossier_tab_seizures(person_row, sid, hp_row))
            self.assertIn("Acil Eylem Kartı", sz_out["main_html"])

            revir_ui.reset_session()
            iso_out = revir_ui.run_action_headless(persantil.render_outbreak_and_isolation_panel)
            self.assertIn("Bulaşıcı Hastalık Veli", iso_out["main_html"])

            revir_ui.reset_session()
            inv_out = revir_ui.run_action_headless(persantil._render_med_tab_infirmary_inventory)
            self.assertIn("Stok Önceliklendirme", inv_out["main_html"])

            revir_ui.reset_session()
            revir_ui.session_state["cc_month_filter"] = "2026-11"
            cc_out = revir_ui.run_action_headless(lambda: persantil._render_med_tab_cold_chain("Hemşire"))
            self.assertIn("Soğuk Zincir Risk Analizi", cc_out["main_html"])

            revir_ui.reset_session()
            rep_out = revir_ui.run_action_headless(persantil.render_reports)
            self.assertIn("1 Sayfalık Yönetici Brifingi", rep_out["main_html"])

            revir_ui.reset_session()
            with self.connect() as _c_civ:
                civ_id = _c_civ.execute("SELECT id FROM students WHERE full_name LIKE '%Kemal%'").fetchone()["id"]
            persantil.set_active_person(civ_id)
            civ_out = revir_ui.run_action_headless(persantil.render_civilians)
            self.assertIn("Periyodik İşyeri", civ_out["main_html"])

    def test_v1_30_0_enhancements_and_integrity(self):
        import re
        import cafeteria
        import insulin_diabetes

        # 1. Zero EVREN traces across application Python files
        for fname in (
            "persantil.py",
            "gemini_assistant.py",
            "school_calendar.py",
            "cafeteria.py",
            "insulin_diabetes.py",
            "document_studio.py",
            "revir_ui.py",
            "desktop_app.py",
        ):
            src = (PROJECT_ROOT / fname).read_text(encoding="utf-8")
            self.assertIsNone(
                re.search(r"evren(?!sel)", src, re.IGNORECASE),
                f"Unexpected EVREN trace found in {fname}",
            )

        # 2. DB health & orphan repair check
        persantil.ensure_db_initialized()
        with self.connect() as c:
            c.execute("PRAGMA foreign_keys = OFF")
            c.execute(
                "INSERT INTO visits(student_id, visit_date, visit_time, complaint, action) VALUES (999999, '2026-11-25', '09:30', 'Test', 'Test')"
            )
        rep_dirty = persantil.run_system_health_and_integrity_check(repair_orphans=False)
        self.assertTrue(rep_dirty["sqlite_ok"])
        self.assertEqual(rep_dirty["orphan_counts"].get("visits"), 1)
        self.assertFalse(rep_dirty["ok"])

        rep_clean = persantil.run_system_health_and_integrity_check(repair_orphans=True)
        self.assertEqual(rep_clean["repaired_orphans"], 1)
        self.assertEqual(rep_clean["total_orphans"], 0)
        self.assertTrue(rep_clean["ok"])

        # 3. Cafeteria -> Insulin Bolus automatic menu carbohydrate bridge
        today_iso = date.today().isoformat()
        with self.connect() as c:
            cafeteria.ensure_cafeteria_tables(c)
            c.execute(
                "INSERT INTO cafeteria_dishes(name, category, portion_g, total_kcal, carbs_g, created_at, updated_at) VALUES ('Bulgur Pilavı', 'Ana Yemek', 180, 250, 42.5, ?, ?)",
                (today_iso, today_iso),
            )
            did = c.execute("SELECT last_insert_rowid()").fetchone()[0]
            c.execute(
                "INSERT INTO cafeteria_menu_plans(year_month, plan_date, meal_slot, dish_ids_json, total_kcal, total_carbs_g, updated_at) VALUES (?, ?, 'Öğle Yemeği', ?, 250, 42.5, ?)",
                (today_iso[:7], today_iso, f"[{did}]", today_iso),
            )
        bridged = insulin_diabetes.get_school_menu_for_date(self.connect, today_iso, "Öğle Yemeği")
        self.assertIsNotNone(bridged)
        self.assertEqual(bridged["source"], "cafeteria_module")
        self.assertAlmostEqual(bridged["items"][0]["carbs_g"], 42.5)

        # 4. Recurring visit warning, growth band-shift alert, active NANDA summary, and KVKK masking
        with self.connect() as c:
            c.execute("INSERT INTO classes(name) VALUES ('3-A')")
            cid = c.execute("SELECT id FROM classes WHERE name='3-A'").fetchone()["id"]
            c.execute(
                "INSERT INTO students(class_id, person_type, student_no, full_name, sex, birth_date) VALUES (?, 'Öğrenci', '301', 'Zeynep Acar', 'K', '2017-05-15')",
                (cid,),
            )
            sid = c.execute("SELECT id FROM students WHERE student_no='301'").fetchone()["id"]
            c.execute(
                "INSERT INTO health_profiles(student_id, allergies, chronic_conditions, updated_at) VALUES (?, 'Yer Fıstığı', 'Astım', ?)",
                (sid, today_iso),
            )
            c.execute(
                "INSERT INTO visits(student_id, visit_date, visit_time, complaint, symptoms, action) VALUES (?, ?, '09:00', 'Karın ağrısı', 'Karın ağrısı', 'İstirahat')",
                (sid, today_iso),
            )
            c.execute(
                "INSERT INTO visits(student_id, visit_date, visit_time, complaint, symptoms, action) VALUES (?, ?, '11:00', 'Baş ağrısı', 'Baş ağrısı', 'İstirahat')",
                (sid, today_iso),
            )
            c.execute(
                "INSERT INTO care_plans(student_id, created_at, reviewed_by, nursing_diagnosis, goals, interventions, monitoring, status) VALUES (?, ?, 'Hemşire', 'Etkisiz Solunum', 'SpO2 >= 95', 'İzlem', 'Haftalık', 'Aktif - İzlemde')",
                (sid, today_iso),
            )
        persantil.import_builtin_who_references()
        persantil.record_linked_measurement(sid, date(2026, 3, 1), 130.0, 24.0, "2017-05-15", "K")
        persantil.record_linked_measurement(sid, date(2026, 10, 1), 131.0, 33.5, "2017-05-15", "K")
        persantil.clear_all_data_caches()

        revir_ui.reset_session()
        persantil.set_active_person(sid)
        vis_out = revir_ui.run_action_headless(persantil.render_visit)
        self.assertIn("Tekrarlayan Başvuru İkazı", vis_out["main_html"])

        revir_ui.reset_session()
        persantil.set_active_person(sid)
        revir_ui.session_state["kvkk_privacy_mode"] = True
        meas_out = revir_ui.run_action_headless(persantil.render_measurements)
        self.assertIn("Persantil Kanal Kayması Saptandı", meas_out["main_html"])
        self.assertNotIn("Zeynep Acar", meas_out["main_html"])

        revir_ui.reset_session()
        persantil.set_active_person(sid)
        hp_out = revir_ui.run_action_headless(persantil.render_health_profile_and_plan)
        self.assertIn("Okul Geneli Aktif / Takipteki NANDA-I Bakım Planları", hp_out["main_html"])


if __name__ == "__main__":
    unittest.main(verbosity=2)
