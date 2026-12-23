# -*- coding: utf-8 -*-
"""
İlk Kurulum ve Hızlı Başlangıç Sihirbazı (onboarding_wizard.py) uçtan uca birim testleri:
- Sıfır kurulumda otomatik pop-up açılışı ve mevcut kurulu okulları otomatik taşıma (migration) koruması
- 1. Adım: Kurum adı, müdür adı, hemşire adı, il/ilçe kaydı ve okul adından otomatik kademe (4/8/12) çıkarımı
- 2. Adım: Gemini API anahtarı alma linki, gömülü A4 PDF kılavuz önizlemesi ve canlı aktivasyon
- 3. Adım: Dönem ayarları ve API aktifleştiğinde Yapay Zekâ destekli MEB takvim & tatil senkronizasyonu
- 4. Adım: e-Okul öğrenci-sınıf-doğum tarihi dosyası aktarımı + Yapay Zekâ kurtarıcı & sınıf asistanı
- 📦 Yedekten Kur (.db ve .zip) kısayolu ile tek tıkla kurulum tamamlama
- ⚙️ Ayarlar, 📊 Genel Bakış ve Ctrl+K Komut Paleti giriş noktaları
"""
from __future__ import annotations

import io
import sqlite3
import sys
import unittest
from pathlib import Path
from unittest import mock

PROJECT_ROOT = Path(__file__).resolve().parent.parent
if str(PROJECT_ROOT) not in sys.path:
	sys.path.insert(0, str(PROJECT_ROOT))

import onboarding_wizard as obwiz
import persantil
import revir_ui
from tests.db_test_helper import isolated_real_db


class TestOnboardingWizard(unittest.TestCase):
	def setUp(self) -> None:
		revir_ui.reset_session()
		self._ctx = isolated_real_db()
		self.tmp_p, self.db_p, self.connect = self._ctx.__enter__()

	def tearDown(self) -> None:
		self._ctx.__exit__(None, None, None)

	def test_school_tier_inference_from_turkish_names(self) -> None:
		self.assertEqual(obwiz.infer_school_tier_from_name("Atatürk İlkokulu")[0], 4)
		self.assertEqual(obwiz.infer_school_tier_from_name("Fatih Sultan Mehmet Ortaokulu")[0], 8)
		self.assertEqual(obwiz.infer_school_tier_from_name("Cumhuriyet Anadolu Lisesi")[0], 12)
		self.assertEqual(obwiz.infer_school_tier_from_name("Şehitler İmam Hatip Lisesi")[0], 12)
		self.assertEqual(obwiz.infer_school_tier_from_name("Minik Kalpler Anaokulu")[0], 4)
		self.assertEqual(obwiz.infer_school_tier_from_name("Okul / Kurum Reviri")[0], 0)

	def test_fresh_install_auto_popup_vs_existing_school_migration_guard(self) -> None:
		# 1. Sıfır kurulumda (_force_test_auto_onboarding=True ile gerçek masaüstü açılışını simüle et)
		revir_ui.session_state["_force_test_auto_onboarding"] = True
		with mock.patch("school_calendar.get_prayer_times_for_province", return_value={
			"İmsak": "05:55", "Güneş": "07:25", "Öğle": "12:55", "İkindi": "15:25", "Akşam": "17:48", "Yatsı": "19:10",
		}):
			out = revir_ui.run_action_headless(persantil.main, {"action": "render"})

		dlg_html = str(out.get("dialog_html") or "")
		self.assertIn("Okul Revir Defteri Hızlı Kurulum Sihirbazına Hoş Geldiniz", dlg_html)
		self.assertIn("Yedekten Tek Tıkla Kur", dlg_html)
		self.assertIn("ob_inp_school_name", dlg_html)

		# 2. Mevcut yükseltilen okulda (içeride zaten öğrenci veya özelleştirilmiş okul adı varsa) otomatik açılmamalı
		revir_ui.reset_session()
		persantil.save_app_settings({
			"school_name": "Gazi Mustafa Kemal Ortaokulu",
			"onboarding_completed": "0",
			"onboarding_started": "0",
		})
		revir_ui.session_state["_force_test_auto_onboarding"] = True
		with mock.patch("school_calendar.get_prayer_times_for_province", return_value={
			"İmsak": "05:55", "Güneş": "07:25", "Öğle": "12:55", "İkindi": "15:25", "Akşam": "17:48", "Yatsı": "19:10",
		}):
			out_existing = revir_ui.run_action_headless(persantil.main, {"action": "render"})

		self.assertIsNone(out_existing.get("dialog_html"))
		self.assertEqual(persantil.get_app_settings().get("onboarding_completed"), "1")

	def test_full_4_step_wizard_flow_with_ai_and_eokul_import(self) -> None:
		# Ayarlar ekranındaki "🚀 Hızlı Kurulum Sihirbazı" butonuyla pop-up'ı aç
		out0 = revir_ui.run_action_headless(persantil.render_settings, {"action": "click", "key": "btn_cfg_open_onboarding"})
		self.assertIsNotNone(out0.get("dialog_html"))
		self.assertIn("1️⃣ Kurum, Yetkililer ve İl / İlçe Konum Ayarları", str(out0["dialog_html"]))

		# ADIM 1: Kurum, Müdür, Hemşire, İl ve İlçe bilgilerini doldur ve kaydet
		revir_ui.session_state["ob_inp_school_name"] = "Cumhuriyet Anadolu Lisesi"
		revir_ui.session_state["ob_inp_nurse_name"] = "Hemşire Zeynep Arslan"
		revir_ui.session_state["ob_inp_principal_name"] = "Mehmet Kaya"
		revir_ui.session_state["ob_inp_inst_phone"] = "0232 444 00 11"
		revir_ui.session_state["ob_sel_country"] = "Türkiye"
		revir_ui.session_state["ob_sel_prov"] = "Ankara"
		revir_ui.session_state["ob_sel_dist"] = "Çankaya"

		out1 = revir_ui.run_action_headless(persantil.render_settings, {"action": "click", "key": "ob_btn_save_step1"})
		dlg1 = str(out1.get("dialog_html") or "")
		self.assertIn("2️⃣ Yapay Zekâ (Klinik Asistan / Gemini API) Kurulumu", dlg1)
		self.assertIn("https://aistudio.google.com/app/apikey", dlg1)

		cfg_s1 = persantil.get_app_settings()
		self.assertEqual(cfg_s1["school_name"], "Cumhuriyet Anadolu Lisesi")
		self.assertEqual(cfg_s1["nurse_name"], "Hemşire Zeynep Arslan")
		self.assertEqual(cfg_s1["principal_name"], "Mehmet Kaya")
		self.assertEqual(cfg_s1["default_province"], "Ankara")
		# "Anadolu Lisesi" adından mezuniyet kademesi 12 olarak otomatik çıkarılmalı
		self.assertEqual(cfg_s1["graduation_grade_level"], "12")

		# ADIM 2: PDF Kılavuz A4 önizlemesini aç ve API anahtarını test edip etkinleştir
		out2_pdf = revir_ui.run_action_headless(persantil.render_settings, {"action": "click", "key": "ob_btn_toggle_guide_pdf"})
		dlg2_pdf = str(out2_pdf.get("dialog_html") or "")
		self.assertIn("Gemini API Anahtarı Alma Görsel Kılavuzu", dlg2_pdf)
		self.assertIn("revir-a4-stage", dlg2_pdf)

		revir_ui.session_state["ob_inp_gemini_api_key"] = "AIzaSyMockOnboardingKey999"
		with mock.patch("gemini_assistant.test_gemini_connection", return_value=(True, "OK", "gemini-3-flash-preview")):
			out2_key = revir_ui.run_action_headless(persantil.render_settings, {"action": "click", "key": "ob_btn_test_and_save_ai"})
		self.assertIn("Bağlantı Başarılı", str(out2_key.get("dialog_html") or ""))
		self.assertEqual(persantil.get_app_settings()["gemini_api_key"], "AIzaSyMockOnboardingKey999")
		self.assertTrue((self.tmp_p / ".gemini_api_key").exists())

		# 3. Adıma geç -> Yapay zekâ dönem asistanı aktif görünmeli!
		out2_next = revir_ui.run_action_headless(persantil.render_settings, {"action": "click", "key": "ob_btn_next_s2"})
		dlg3 = str(out2_next.get("dialog_html") or "")
		self.assertIn("3️⃣ Eğitim-Öğretim Yılı ve Dönem / Tatil Takvimi Ayarları", dlg3)
		self.assertIn("ob_btn_ai_fill_period", dlg3)
		self.assertIn("MEB Çalışma Takvimi Asistanı", dlg3)

		# ADIM 3: Yapay Zekâ ile MEB dönem ve tatil tarihlerini otomatik doldur ve kaydet
		mock_cal = {
			"academic_year_name": "2026-2027",
			"start_date": "2026-09-07",
			"break1_start": "2026-11-09",
			"break1_end": "2026-11-13",
			"semester_start": "2027-01-18",
			"semester_end": "2027-01-29",
			"break2_start": "2027-04-05",
			"break2_end": "2027-04-09",
			"end_date": "2027-06-18",
			"graduation_grade": "12",
			"summary": "2026-2027 MEB lise takvimi hazırlandı.",
		}
		with mock.patch("gemini_assistant.generate_meb_academic_calendar_dates_with_ai", return_value=(True, mock_cal, "gemini-3-flash-preview")):
			out3_ai = revir_ui.run_action_headless(persantil.render_settings, {"action": "click", "key": "ob_btn_ai_fill_period"})
		self.assertIn("2026-2027 MEB lise takvimi hazırlandı.", str(out3_ai.get("dialog_html") or ""))

		out3_save = revir_ui.run_action_headless(persantil.render_settings, {"action": "click", "key": "ob_btn_save_step3"})
		dlg4 = str(out3_save.get("dialog_html") or "")
		self.assertIn("4️⃣ Sınıflar ve Öğrenci Listesi Kurulumu", dlg4)
		self.assertEqual(persantil.get_app_settings()["ay_break1_start"], "2026-11-09")
		self.assertEqual(persantil.get_app_settings()["ay_semester_start"], "2027-01-18")

		# ADIM 4A: e-Okul Şube Doğum Tarihleri dosyasını yükle ve içe aktar
		eokul_tpl_bytes = persantil.make_eokul_dogum_ve_yas_template()
		revir_ui._ACTIVE_SESSION.uploaded_files["ob_eokul_pdf_uploader"] = [
			revir_ui.UploadedFile("eokul_dogum_listesi.xlsx", eokul_tpl_bytes, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", "f_eo1")
		]
		out4_prev = revir_ui.run_action_headless(persantil.render_settings, {"action": "render"})
		self.assertIn("ob_btn_commit_eokul_pdf", str(out4_prev.get("dialog_html") or ""))

		out4_imp = revir_ui.run_action_headless(persantil.render_settings, {"action": "click", "key": "ob_btn_commit_eokul_pdf"})
		self.assertIn("e-Okul aktarımı tamamlandı", str(out4_imp.get("dialog_html") or ""))
		revir_ui._ACTIVE_SESSION.uploaded_files.pop("ob_eokul_pdf_uploader", None)

		# ADIM 4B: Yapay Zekâ ile konuşarak ek şubeler ve öğrenci oluştur
		mock_ai_cls = {
			"classes": [
				{"name": "9-A", "teacher_name": "Selim Aydın"},
				{"name": "9-B", "teacher_name": "Burcu Yıldız"},
			],
			"students": [
				{
					"full_name": "Deniz Korkmaz",
					"class_name": "9-A",
					"student_no": "901",
					"sex": "K",
					"birth_date": "2012-04-15",
					"person_type": "Öğrenci",
				}
			],
			"summary": "2 lise şubesi ve 1 öğrenci hazırlandı.",
		}
		with mock.patch("gemini_assistant.parse_classes_and_students_with_gemini", return_value=(True, mock_ai_cls, "gemini-3-flash-preview")):
			out4_ai = revir_ui.run_action_headless(persantil.render_settings, {"action": "click", "key": "ob_btn_ai_suggest_from_school"})
		self.assertIn("ob_btn_commit_ai_preview", str(out4_ai.get("dialog_html") or ""))

		out4_ai_commit = revir_ui.run_action_headless(persantil.render_settings, {"action": "click", "key": "ob_btn_commit_ai_preview"})
		self.assertIn("başarıyla oluşturuldu", str(out4_ai_commit.get("dialog_html") or ""))

		with self.connect() as conn:
			c_names = {r[0] for r in conn.execute("SELECT name FROM classes").fetchall()}
			self.assertIn("9-A", c_names)
			self.assertIn("9-B", c_names)
			stu_r = conn.execute("SELECT full_name, birth_date FROM students WHERE student_no='901'").fetchone()
			self.assertIsNotNone(stu_r)
			self.assertEqual(stu_r["full_name"], "Deniz Korkmaz")
			self.assertEqual(stu_r["birth_date"], "2012-04-15")

		# Kurulumu Tamamla -> pop-up kapanmalı ve onboarding_completed="1" olmalı
		out_done = revir_ui.run_action_headless(persantil.render_settings, {"action": "click", "key": "ob_btn_finish_onboarding"})
		self.assertIsNone(out_done.get("dialog_html"))
		self.assertEqual(persantil.get_app_settings()["onboarding_completed"], "1")

	def test_restore_from_backup_shortcut_completes_onboarding(self) -> None:
		# Kaynak yedek veritabanı oluştur (içinde okul adı ve öğrenci bulunsun)
		src_db_path = self.tmp_p / "eski_bilgisayar_yedek.db"
		persantil.save_app_settings({"school_name": "Yedekten Gelen İlkokul", "nurse_name": "Hemşire Elif"})
		with self.connect() as conn:
			conn.execute("INSERT OR IGNORE INTO classes(name) VALUES ('3-A')")
			cid = conn.execute("SELECT id FROM classes WHERE name='3-A'").fetchone()[0]
			conn.execute(
				"INSERT INTO students(class_id, person_type, student_no, full_name, sex, birth_date) VALUES (?, 'Öğrenci', '305', 'Mert Yılmaz', 'E', '2017-05-20')",
				(cid,),
			)
		src_conn = sqlite3.connect(self.db_p)
		dst_conn = sqlite3.connect(src_db_path)
		try:
			src_conn.backup(dst_conn)
		finally:
			dst_conn.close()
			src_conn.close()
		backup_bytes = src_db_path.read_bytes()

		# Şimdi veritabanını sıfır kurulum durumuna temizle
		with self.connect() as conn:
			conn.execute("DELETE FROM students")
			conn.execute("DELETE FROM classes")
		persantil.save_app_settings({
			"school_name": "Okul / Kurum Reviri",
			"onboarding_completed": "0",
			"onboarding_started": "0",
		})
		persantil.clear_all_data_caches()

		# Ayarlardan "📦 Yedekten Kur" butonuyla sihirbazı aç
		out_open = revir_ui.run_action_headless(persantil.render_settings, {"action": "click", "key": "btn_cfg_open_onboarding_bkp"})
		self.assertIsNotNone(out_open.get("dialog_html"))

		revir_ui._ACTIVE_SESSION.uploaded_files["ob_restore_backup_uploader"] = [
			revir_ui.UploadedFile("eski_bilgisayar_yedek.db", backup_bytes, "application/octet-stream", "f_bkp1")
		]
		revir_ui.run_action_headless(persantil.render_settings, {"action": "render"})
		out_rst = revir_ui.run_action_headless(persantil.render_settings, {"action": "click", "key": "ob_btn_exec_file_restore"})

		# Pop-up kapanmalı, öğrenci ve kurum adı geri yüklenmiş, kurulum tamamlanmış olmalı
		self.assertIsNone(out_rst.get("dialog_html"))
		self.assertEqual(persantil.get_app_settings()["onboarding_completed"], "1")
		self.assertEqual(persantil.get_app_settings()["school_name"], "Yedekten Gelen İlkokul")
		with self.connect() as conn:
			restored_stu = conn.execute("SELECT full_name FROM students WHERE student_no='305'").fetchone()
			self.assertIsNotNone(restored_stu)
			self.assertEqual(restored_stu["full_name"], "Mert Yılmaz")

	def test_nonstandard_eokul_pdf_ai_rescue_and_zip_backup_restore(self) -> None:
		# 1. AI aktifken standart dışı bir PDF yüklendiğinde "ob_btn_ai_rescue_eokul_pdf" kurtarıcı akışı çalışmalı
		persantil.save_app_settings({
			"school_name": "Atatürk İlkokulu",
			"gemini_enabled": "1",
			"gemini_api_key": "AIzaSyRescueKey",
			"onboarding_started": "1",
		})
		persantil.clear_all_data_caches()
		revir_ui.session_state["ob_wizard_step"] = 4
		revir_ui.run_action_headless(persantil.render_settings, {"action": "click", "key": "btn_cfg_open_onboarding"})

		revir_ui._ACTIVE_SESSION.uploaded_files["ob_eokul_pdf_uploader"] = [
			revir_ui.UploadedFile("farkli_eokul_raporu.pdf", b"%PDF-1.4 non-standard sample", "application/pdf", "f_pdf_alt")
		]
		out_alt = revir_ui.run_action_headless(persantil.render_settings, {"action": "render"})
		self.assertIn("ob_btn_ai_rescue_eokul_pdf", str(out_alt.get("dialog_html") or ""))

		rescue_payload = {
			"classes": [{"name": "1-A", "teacher_name": "Ayşe Öğretmen"}],
			"students": [{"full_name": "Ece Demir", "class_name": "1-A", "student_no": "101", "sex": "K", "birth_date": "2019-03-10"}],
			"summary": "1 şube ve 1 öğrenci PDF'den kurtarıldı.",
		}
		with mock.patch("gemini_assistant.parse_classes_and_students_with_gemini", return_value=(True, rescue_payload, "gemini-3-flash-preview")):
			out_res = revir_ui.run_action_headless(persantil.render_settings, {"action": "click", "key": "ob_btn_ai_rescue_eokul_pdf"})
		self.assertIn("Onayla ve Sisteme Kaydet (1 Sınıf, 1 Öğrenci)", str(out_res.get("dialog_html") or ""))
		self.assertIn("Ece Demir", str(out_res.get("dialog_html") or ""))

		revir_ui.run_action_headless(persantil.render_settings, {"action": "click", "key": "ob_btn_commit_ai_preview"})
		revir_ui._ACTIVE_SESSION.uploaded_files.pop("ob_eokul_pdf_uploader", None)

		# 2. Şimdi bu kurulu sistemin tam ZIP yedeğini al, sıfırla ve ZIP yedeğinden tek tıkla kur
		zip_bytes, zip_name = persantil.build_full_system_backup_zip_bytes()
		with self.connect() as conn:
			conn.execute("DELETE FROM students")
			conn.execute("DELETE FROM classes")
		persantil.save_app_settings({"school_name": "Okul / Kurum Reviri", "onboarding_completed": "0"})
		persantil.clear_all_data_caches()

		revir_ui.reset_session()
		revir_ui.run_action_headless(persantil.render_settings, {"action": "click", "key": "btn_cfg_open_onboarding_bkp"})
		revir_ui._ACTIVE_SESSION.uploaded_files["ob_restore_backup_uploader"] = [
			revir_ui.UploadedFile(zip_name, zip_bytes, "application/zip", "f_zip1")
		]
		revir_ui.run_action_headless(persantil.render_settings, {"action": "render"})
		out_zip_rst = revir_ui.run_action_headless(persantil.render_settings, {"action": "click", "key": "ob_btn_exec_file_restore"})

		self.assertIsNone(out_zip_rst.get("dialog_html"))
		self.assertEqual(persantil.get_app_settings()["onboarding_completed"], "1")
		with self.connect() as conn:
			stu_row = conn.execute("SELECT full_name FROM students WHERE student_no='101'").fetchone()
			self.assertIsNotNone(stu_row)
			self.assertEqual(stu_row["full_name"], "Ece Demir")

	def test_command_palette_and_overview_entry_points(self) -> None:
		hits = persantil._handle_cmd_search("kurulum")
		wiz_hit = next((h for h in hits if h.get("kind") == "onboarding_wizard"), None)
		self.assertIsNotNone(wiz_hit)

		with mock.patch("school_calendar.get_prayer_times_for_province", return_value={
			"İmsak": "05:55", "Güneş": "07:25", "Öğle": "12:55", "İkindi": "15:25", "Akşam": "17:48", "Yatsı": "19:10",
		}):
			out_ov = revir_ui.run_action_headless(persantil.render_overview, {"action": "click", "key": "btn_ov_open_onboarding"})
		self.assertIsNotNone(out_ov.get("dialog_html"))
		self.assertIn("Hızlı Kurulum Sihirbazına Hoş Geldiniz", str(out_ov.get("dialog_html") or ""))


if __name__ == "__main__":
	unittest.main()
