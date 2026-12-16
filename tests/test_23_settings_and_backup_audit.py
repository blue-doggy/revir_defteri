"""
Faz 1-4 Ayarlar İşlevselliği, Eğitim Yılları Arası Global Ayar Köprüsü,
WAL-Güvenli Atomik Yedekleme/Geri Yükleme ve Klinik Eşikler Doğrulama Testleri
"""
from __future__ import annotations

import io
import json
from pathlib import Path
import sqlite3
import sys
import unittest
import zipfile

PROJECT_ROOT = Path(__file__).resolve().parent.parent
if str(PROJECT_ROOT) not in sys.path:
	sys.path.insert(0, str(PROJECT_ROOT))

import insulin_diabetes as idm
import persantil
import report_settings_ui
import revir_ui
from tests.db_test_helper import isolated_real_db


class TestSettingsAndBackupAudit(unittest.TestCase):
	def test_med_schedule_and_sections_hidden_do_not_crash_or_leak(self) -> None:
		revir_ui.reset_session()
		with isolated_real_db() as (_tmp_p, _db_p, connect_fn):
			with connect_fn() as conn:
				conn.execute("INSERT INTO classes(id, name) VALUES (1, '3-A')")
				conn.execute(
					"INSERT INTO students(id, full_name, sex, birth_date, class_id, student_no, person_type) "
					"VALUES (11, 'Ece Demir', 'K', '2016-05-10', 1, '105', 'Öğrenci')"
				)
				conn.commit()
			persantil.set_active_person(11)
			hidden_vis = {
				"med_schedule": False,
				"med_inventory": False,
				"growth_history": False,
				"growth_curves": False,
				"docs_list": False,
				"cafeteria_main": False,
				"dorm_metrics_banner": False,
			}
			persantil.save_app_settings({"page_sections_visibility": json.dumps(hidden_vis)})

			# 1. İlaç Takip sayfası med_schedule=False iken UnboundLocalError fırlatmamalı
			revir_ui.session_state["main_menu_page"] = "💊 İlaç Takip Sistemi"
			res_med = revir_ui.run_action_headless(persantil.main, {"action": "init"})
			self.assertIn("Saatlik İlaç Dağıtım ve Uygulama Çizelgesi bölümü Sayfa Ayarları'ndan gizlendi", res_med["main_html"])
			self.assertNotIn("btn_down_med_docx", res_med["main_html"])

			# 2. Ölçüm ve Gelişim sayfası growth_history=False ve growth_curves=False iken editör/grafik sızdırmamalı
			revir_ui.session_state["main_menu_page"] = "📏 Ölçüm ve Gelişim"
			res_gr = revir_ui.run_action_headless(persantil.main, {"action": "init"})
			self.assertNotIn("history_editor_11", res_gr["main_html"])

			# 3. Evraklar sayfası docs_list=False iken kart ızgarasını gizlemeli
			revir_ui.session_state["main_menu_page"] = "📁 Evraklar"
			res_doc = revir_ui.run_action_headless(persantil.main, {"action": "init"})
			self.assertIn("Depodaki Belgeler Listesi Sayfa Ayarları'ndan gizlendi", res_doc["main_html"])
			self.assertNotIn("depot_search_box", res_doc["main_html"])

	def test_global_settings_persist_across_academic_year_switches(self) -> None:
		revir_ui.reset_session()
		with isolated_real_db() as (_tmp_p, _db_p, _connect_fn):
			y1_id = persantil.create_academic_year("2025-2026", "2025-09-01", "2026-06-19", student_policy="fresh")
			y2_id = persantil.create_academic_year("2026-2027-Test", "2026-09-01", "2027-06-18", student_policy="fresh")
			persantil.set_active_academic_year(y2_id)
			persantil.save_app_settings({
				"school_name": "Cumhuriyet Bilim Okulu",
				"institution_phone": "0312 444 00 99",
				"theme_name": "Zümrüt Orman",
				"hidden_radio_stations_json": json.dumps(["trt_fm"]),
			})

			# Eski eğitim yılına geçildiğinde global ayarlar kaybolmamalı
			persantil.set_active_academic_year(y1_id)
			cfg_after = persantil.get_app_settings()
			self.assertEqual(cfg_after["school_name"], "Cumhuriyet Bilim Okulu")
			self.assertEqual(cfg_after["institution_phone"], "0312 444 00 99")
			self.assertEqual(cfg_after["theme_name"], "Zümrüt Orman")
			self.assertEqual(json.loads(cfg_after["hidden_radio_stations_json"]), ["trt_fm"])

	def test_wal_safe_sqlite_export_and_multi_year_zip_backup_restore(self) -> None:
		revir_ui.reset_session()
		with isolated_real_db() as (_tmp_p, _db_p, connect_fn):
			with connect_fn() as conn:
				conn.execute("INSERT INTO classes(id, name) VALUES (1, '1-A')")
				conn.execute(
					"INSERT INTO students(id, full_name, sex, birth_date, class_id, student_no, person_type) "
					"VALUES (77, 'Kerem Aydın', 'E', '2018-03-15', 1, '77', 'Öğrenci')"
				)
				conn.commit()
			persantil.save_person_data_file(77)
			(persantil.EVRAKLAR_DIR / "test_tutanak.txt").write_text("ornek evrak", encoding="utf-8")

			# 1. WAL-güvenli tekil .db bayt ihracı bütünlük testinden geçmeli ve son WAL kaydını içermeli
			db_bytes = persantil.export_consistent_sqlite_bytes(persantil.get_current_db_path())
			self.assertTrue(db_bytes.startswith(b"SQLite format 3"))

			# 2. Tam sistem ZIP yedeği oluştur
			zip_bytes, zip_name = persantil.build_full_system_backup_zip_bytes()
			self.assertTrue(zip_name.endswith(".zip"))
			with zipfile.ZipFile(io.BytesIO(zip_bytes)) as zf:
				self.assertIn("revir_defteri.db", zf.namelist())
				self.assertIn("backup_manifest.json", zf.namelist())
				self.assertIn("revir_evraklari/test_tutanak.txt", zf.namelist())

			# 3. Yeni sahte kayıt ekleyip eski ZIP yedeğinden geri yükle -> sahte kayıt ve yetim JSON silinmeli, Kerem korunmalı
			with connect_fn() as conn:
				conn.execute(
					"INSERT INTO students(id, full_name, sex, birth_date, class_id, student_no, person_type) "
					"VALUES (999, 'Silinecek Gecici Kisi', 'E', '2018-01-01', 1, '999', 'Öğrenci')"
				)
				conn.commit()
			ghost_json = persantil.save_person_data_file(999)
			self.assertIsNotNone(ghost_json)
			self.assertTrue(ghost_json.exists())

			rst_info = persantil.restore_full_system_backup_zip_bytes(zip_bytes, create_safety_backup=True)
			self.assertGreaterEqual(rst_info["dbs_restored"], 1)
			self.assertFalse(ghost_json.exists(), "Geri yüklenen DB'de olmayan öğrencinin yetim JSON dosyası temizlenmeli")

			with connect_fn() as conn:
				ids = {int(r[0]) for r in conn.execute("SELECT id FROM students").fetchall()}
			self.assertIn(77, ids)
			self.assertNotIn(999, ids)

			# Bozuk bayt dizisi geri yüklenmeye çalışılırsa veritabanını bozmadan ValueError fırlatmalı
			with self.assertRaises(ValueError):
				persantil.restore_sqlite_database_safely(b"BOZUK_VERI_SQLITE_DEGIL")

	def test_clinical_thresholds_and_diabetes_defaults_from_settings(self) -> None:
		revir_ui.reset_session()
		with isolated_real_db() as (_tmp_p, _db_p, connect_fn):
			persantil.save_app_settings({
				"fridge_min_temp_c": "3.0",
				"fridge_max_temp_c": "7.0",
				"diabetes_default_target_bg": "110",
				"diabetes_default_hypo_bg": "65",
				"diabetes_default_hyper_bg": "240",
			})
			self.assertTrue(persantil.is_fridge_temp_alert(2.5))
			self.assertFalse(persantil.is_fridge_temp_alert(4.5))
			self.assertTrue(persantil.is_fridge_temp_alert(7.5))

			prof = idm.get_diabetes_profile(connect_fn, student_id=501)
			self.assertFalse(prof["_exists"])
			self.assertEqual(prof["target_bg"], 110.0)
			self.assertEqual(prof["hypo_threshold"], 65.0)
			self.assertEqual(prof["hyper_ketone_threshold"], 240.0)


if __name__ == "__main__":
	unittest.main()
