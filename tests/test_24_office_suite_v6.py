# -*- coding: utf-8 -*-
"""
Aşama 1–6 Evraklar Office Şerit Menü (Ribbon) WYSIWYG Stüdyoları, Otomatik Sürüm Geçmişi
ve Yerel Microsoft Office Canlı Senkronizasyon Köprüsü Kapsamlı Test Paketi.
"""
from __future__ import annotations

import base64
import io
import sys
import tempfile
import time
import unittest
from hashlib import sha256
from pathlib import Path
from unittest import mock

PROJECT_ROOT = Path(__file__).resolve().parent.parent
if str(PROJECT_ROOT) not in sys.path:
	sys.path.insert(0, str(PROJECT_ROOT))

import desktop_app
import document_studio as dstudio
import office_suite as osuite
import persantil
import revir_ui
from tests.db_test_helper import isolated_real_db


class TestOfficeSuiteAllStages(unittest.TestCase):
	def setUp(self) -> None:
		self.ctx = isolated_real_db()
		self.tmp_p, self.db_p, self.connect = self.ctx.__enter__()
		revir_ui.reset_session()
		self.evrak_dir = self.tmp_p / "revir_evraklari"
		self.evrak_dir.mkdir(parents=True, exist_ok=True)
		self._orig_evrak = persantil.EVRAKLAR_DIR
		persantil.EVRAKLAR_DIR = self.evrak_dir

	def tearDown(self) -> None:
		osuite.get_office_live_sync_manager().stop()
		persantil.EVRAKLAR_DIR = self._orig_evrak
		revir_ui.reset_session()
		self.ctx.__exit__(None, None, None)

	# ------------------------------------------------------------------
	# AŞAMA 1: Sürüm Geçmişi (.versions/) ve Yerel Office Canlı Köprüsü
	# ------------------------------------------------------------------
	def test_stage1_version_history_and_office_bridge_security(self) -> None:
		# 1. ~$ Office kilit dosyaları ve gizli dosyalar filtrelenmeli
		self.assertTrue(osuite.is_ignored_depot_filename("~$rapor.docx"))
		self.assertTrue(osuite.is_ignored_depot_filename(".~lock.tablo.xlsx#"))
		self.assertTrue(osuite.is_ignored_depot_filename(".versions"))
		self.assertTrue(osuite.is_ignored_depot_filename("Thumbs.db"))
		self.assertFalse(osuite.is_ignored_depot_filename("Veli_İzin_Formu_ğüşiöç.docx"))

		# 2. Path traversal güvenlik doğrulaması
		doc_p = self.evrak_dir / "tutanak.txt"
		doc_p.write_text("Sürüm 0", encoding="utf-8")
		resolved = osuite.resolve_safe_evrak_path(self.evrak_dir, "tutanak.txt")
		self.assertEqual(resolved, doc_p.resolve())

		for malicious in ("../revir_defteri.db", "..\\persantil.py", "sub/a.txt", "~$tutanak.txt", ".gizli.txt", "C:/Windows/win.ini", ""):
			with self.assertRaises(ValueError):
				osuite.resolve_safe_evrak_path(self.evrak_dir, malicious, must_exist=False)

		# 3. Son 5 sürüm saklama, aynı SHA-256 tekilleştirme ve geri yükleme
		b1 = osuite.create_document_version_backup(doc_p, self.evrak_dir, reason="save")
		b1_dup = osuite.create_document_version_backup(doc_p, self.evrak_dir, reason="save")
		self.assertEqual(b1, b1_dup)
		self.assertEqual(len(osuite.list_document_versions(doc_p, self.evrak_dir)), 1)

		for i in range(1, 7):
			doc_p.write_text(f"Sürüm İçeriği #{i} — ğüşiöç", encoding="utf-8")
			osuite.create_document_version_backup(doc_p, self.evrak_dir, reason="save")

		vers = osuite.list_document_versions(doc_p, self.evrak_dir)
		self.assertEqual(len(vers), 5)  # Maksimum 5 sürüm korunmalı

		oldest_vid = vers[-1]["version_id"]
		doc_p.write_text("Güncel Son Metin", encoding="utf-8")
		ok_rest, msg_rest = osuite.restore_document_version(doc_p, oldest_vid, self.evrak_dir)
		self.assertTrue(ok_rest, msg_rest)
		self.assertIn("Sürüm İçeriği #2", doc_p.read_text(encoding="utf-8"))

		# 4. _RevirDesktopBridge.open_evrak_in_system_app + canlı mtime/SHA-256 senkronizasyonu
		bridge = desktop_app._RevirDesktopBridge(mock.Mock(), {"window": None}, evrak_dir=self.evrak_dir)
		bad_res = bridge.open_evrak_in_system_app("../gizli.db")
		self.assertFalse(bad_res["ok"])

		cover_refreshed: list[str] = []
		with mock.patch("subprocess.Popen") as m_popen:
			ok_open = osuite.open_evrak_in_system_app(
				self.evrak_dir,
				"tutanak.txt",
				cover_callback=lambda p: cover_refreshed.append(p.name),
				platform_override="darwin",
			)
		self.assertTrue(ok_open["ok"])
		m_popen.assert_called_once()

		# Dış Office uygulamasında Ctrl+S yapılmasını simüle et
		time.sleep(0.02)
		doc_p.write_text("Gerçek Microsoft Word içinden Ctrl+S ile kaydedildi!", encoding="utf-8")
		st_after = osuite.get_office_live_sync_manager().check_file_once(doc_p)
		self.assertTrue(st_after["watching"])
		self.assertGreaterEqual(st_after["sync_count"], 1)
		self.assertIn("tutanak.txt", cover_refreshed)

	# ------------------------------------------------------------------
	# AŞAMA 2: Yapı, Birleştirilmiş Hücre ve Formül Koruyucu Excel Motoru
	# ------------------------------------------------------------------
	def test_stage2_xlsx_merged_cells_formulas_styles_and_large_grid(self) -> None:
		import openpyxl
		from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

		xl_p = self.evrak_dir / "meb_cizelge.xlsx"
		wb = openpyxl.Workbook()
		ws = wb.active
		ws.title = "Tarama_2026"
		ws.merge_cells("A1:D1")
		ws["A1"] = "OKUL SAĞLIK TARAMASI ÖZET ÇİZELGESİ (ğüşiöçİĞÜŞÖÇ)"
		ws["A1"].font = Font(name="Arial", size=14, bold=True, color="FF14532D")
		ws["A1"].fill = PatternFill(fill_type="solid", fgColor="FFDCFCE7")
		ws["A1"].alignment = Alignment(horizontal="center")
		thin = Side(border_style="thin", color="64748B")
		ws["A1"].border = Border(left=thin, right=thin, top=thin, bottom=thin)
		ws.column_dimensions["A"].width = 24

		for r_i in range(2, 52):  # 50 satırlık veri performansı ve toplam formülü
			ws.cell(row=r_i, column=1, value=f"Öğrenci {r_i - 1} Çağrı Şahin")
			ws.cell(row=r_i, column=2, value=130 + (r_i % 20))
			ws.cell(row=r_i, column=3, value=28.5 + (r_i % 10))
		ws["B52"] = "=SUM(B2:B51)"
		wb.save(xl_p)

		t0 = time.perf_counter()
		model = dstudio.load_xlsx_workbook_model(xl_p)
		self.assertLess(time.perf_counter() - t0, 2.5)
		sh = model["sheets"][0]
		self.assertEqual(sh["name"], "Tarama_2026")
		self.assertTrue(any(m["r0"] == 0 and m["c0"] == 0 and m["c1"] == 3 for m in sh["merges"]))
		self.assertEqual(sh["cells"]["51,1"]["v"], "=SUM(B2:B51)")
		self.assertEqual(sh["cells"]["0,0"]["s"]["bg"], "#DCFCE7")

		# Türkçe formül ve yeni çalışma sayfası ekleme testi
		sh["cells"]["51,2"] = {"v": "=ORTALAMA(C2:C51)", "s": {"b": True, "nf": "0.00"}}
		sh["cells"]["52,2"] = {"v": '=EĞER(C2>=25; "Normal"; "Düşük")'}
		model["sheets"].append({
			"name": "Ek_İstatistik",
			"orig_name": "",
			"rows": 10,
			"cols": 5,
			"col_widths": {"0": 150},
			"row_heights": {},
			"merges": [{"r0": 0, "c0": 0, "r1": 0, "c1": 2}],
			"cells": {"0,0": {"v": "Birleşik Alt Başlık", "s": {"b": True, "al": "center"}}},
		})

		xl_out = self.evrak_dir / "meb_cizelge_out.xlsx"
		dstudio.save_xlsx_workbook_model(xl_p, xl_out, model)

		wb2 = openpyxl.load_workbook(xl_out, data_only=False)
		try:
			self.assertEqual(wb2.sheetnames, ["Tarama_2026", "Ek_İstatistik"])
			ws1 = wb2["Tarama_2026"]
			self.assertIn("A1:D1", [str(r) for r in ws1.merged_cells.ranges])
			self.assertEqual(ws1["B52"].value, "=SUM(B2:B51)")
			self.assertEqual(ws1["C52"].value, "=AVERAGE(C2:C51)")
			self.assertEqual(ws1["C53"].value, '=IF(C2>=25, "Normal", "Düşük")')
			ws2 = wb2["Ek_İstatistik"]
			self.assertIn("A1:C1", [str(r) for r in ws2.merged_cells.ranges])
		finally:
			wb2.close()

		prev_html = dstudio.render_xlsx_a4_html(xl_out, "Tarama_2026")
		self.assertIn('colspan="4"', prev_html)
		self.assertIn("#DCFCE7", prev_html)

	# ------------------------------------------------------------------
	# AŞAMA 3: Biçim Kayıpsız Word (.docx) <-> HTML Çift Yönlü Motoru
	# ------------------------------------------------------------------
	def test_stage3_docx_rich_runs_tables_images_and_headers(self) -> None:
		import docx
		from docx.shared import RGBColor
		from PIL import Image

		dx_p = self.evrak_dir / "resmi_yazi.docx"
		d = docx.Document()
		d.sections[0].header.is_linked_to_previous = False
		d.sections[0].header.paragraphs[0].text = "T.C. MİLLÎ EĞİTİM BAKANLIĞI — OKUL REVİRİ"
		d.sections[0].footer.is_linked_to_previous = False
		d.sections[0].footer.paragraphs[0].text = "Gizlilik Sınıfı: Kurum İçi (ğüşiöç)"

		d.add_heading("VELİ ONAM VE İZİN BELGESİ", level=1)
		p = d.add_paragraph()
		r_bold = p.add_run("Önemli Uyarı: ")
		r_bold.bold = True
		r_it = p.add_run("Bu form Türkçe karakterler (ğ, ü, ş, i, ö, ç, İ, Ğ, Ü, Ş, Ö, Ç) içerir ve ")
		r_it.italic = True
		r_col = p.add_run("kırmızı altı çizili")
		r_col.underline = True
		r_col.font.color.rgb = RGBColor(0xB9, 0x1C, 0x1C)

		tbl = d.add_table(rows=2, cols=3)
		tbl.cell(0, 0).merge(tbl.cell(0, 1))
		tbl.cell(0, 0).text = "Öğrenci Kimlik Bilgileri"
		tbl.cell(0, 2).text = "Sınıfı"
		tbl.cell(1, 0).text = "Ayşe Çağla Öztürk"
		tbl.cell(1, 1).text = "No: 412"
		tbl.cell(1, 2).text = "5-A"

		img_buf = io.BytesIO()
		Image.new("RGB", (64, 32), "#0f766e").save(img_buf, format="PNG")
		img_buf.seek(0)
		d.add_paragraph().add_run().add_picture(img_buf)
		d.save(dx_p)

		rm = dstudio.load_docx_rich_model(dx_p)
		self.assertIn("MİLLÎ EĞİTİM", rm["header_text"])
		self.assertIn("ğüşiöç", rm["footer_text"])
		self.assertIn("<strong>", rm["html"])
		self.assertIn("<em>", rm["html"])
		self.assertIn("<u>", rm["html"])
		self.assertIn('colspan="2"', rm["html"])
		self.assertIn("data:image/png;base64,", rm["html"])

		# Yeni madde işaretli liste ekleyip kaydet
		rm["html"] += "<ul><li>Birinci kontrol maddesi</li><li>İkinci kontrol maddesi</li></ul>"
		rm["landscape"] = True
		rm["margin_preset"] = "narrow"
		dx_out = self.evrak_dir / "resmi_yazi_out.docx"
		dstudio.save_rich_html_to_docx(dx_p, dx_out, rm)

		rm2 = dstudio.load_docx_rich_model(dx_out)
		self.assertTrue(rm2["landscape"])
		self.assertEqual(rm2["margin_preset"], "narrow")
		self.assertIn("<strong>", rm2["html"])
		self.assertIn("<em>", rm2["html"])
		self.assertIn("<u>", rm2["html"])
		self.assertIn('colspan="2"', rm2["html"])
		self.assertIn("data:image/png;base64,", rm2["html"])
		self.assertIn("Birinci kontrol maddesi", rm2["html"])

	# ------------------------------------------------------------------
	# AŞAMA 4: PowerPoint (.pptx) Çoklu Slayt Motoru, Sunum ve PDF Çıktısı
	# ------------------------------------------------------------------
	def test_stage4_pptx_creation_multislide_studio_and_pdf_export(self) -> None:
		import pymupdf

		pp_p = dstudio.create_new_office_document_in_depot(
			self.evrak_dir,
			"pptx",
			"Diyabet ve Beslenme Eğitimi",
			{"school_name": "Cumhuriyet Ortaokulu", "nurse_name": "Hemşire Elif"},
		)
		self.assertTrue(pp_p.exists())
		model = dstudio.load_pptx_presentation_model(pp_p)
		self.assertEqual(len(model["slides"]), 2)

		model["slides"].append({
			"bg_color": "#FFF7ED",
			"notes": "Öğretmenlere acil glukagon kitini gösterin.",
			"elements": [
				{
					"id": "s2_t", "type": "shape", "shape_kind": "round_rect",
					"x_pct": 10, "y_pct": 10, "w_pct": 80, "h_pct": 18,
					"text": "Hipoglisemi Belirtileri (ğüşiöç)",
					"font_family": "Calibri", "font_size": 24, "bold": True,
					"align": "center", "color": "#FFFFFF", "bg_color": "#EA580C",
				},
				{
					"id": "s2_tbl", "type": "table",
					"x_pct": 10, "y_pct": 36, "w_pct": 80, "h_pct": 42,
					"rows": [["Belirti", "Müdahale"], ["Terleme / Titreme", "15g Hızlı Karbonhidrat"]],
				},
			],
		})
		pp_out = self.evrak_dir / "diyabet_3slayt.pptx"
		dstudio.save_pptx_presentation_model(pp_p, pp_out, model)

		reloaded = dstudio.load_pptx_presentation_model(pp_out)
		self.assertEqual(len(reloaded["slides"]), 3)
		self.assertIn("glukagon", reloaded["slides"][2]["notes"])
		self.assertTrue(any(e["type"] == "table" for e in reloaded["slides"][2]["elements"]))

		pdf_bytes = dstudio.export_pptx_model_to_pdf_bytes(reloaded)
		doc_pdf = pymupdf.open(stream=pdf_bytes, filetype="pdf")
		try:
			self.assertEqual(len(doc_pdf), 3)
			p2_txt = doc_pdf[2].get_text().replace("\xa0", " ")
			self.assertIn("Hipoglisemi Belirtileri", p2_txt)
		finally:
			doc_pdf.close()

		# Evrak deposundan PowerPoint Stüdyosunu headless açma testi
		h12 = sha256(pp_out.name.encode()).hexdigest()[:12]
		out_st = revir_ui.run_action_headless(
			lambda: persantil.render_documents_depot(),
			{"action": "click", "key": f"btn_studio_card_{h12}"},
		)
		dlg = out_st.get("dialog_html") or ""
		self.assertNotIn("Çalışma Zamanı Hatası", dlg)
		self.assertIn("rx_pptx_studio_", dlg)
		self.assertIn("Sunumu Başlat", dlg)

	# ------------------------------------------------------------------
	# AŞAMA 5: PDF Tam Görüntüleyici (>8 Sayfa), Metin Redaction & Sayfalar
	# ------------------------------------------------------------------
	def test_stage5_pdf_15page_viewer_redaction_markup_and_page_ops(self) -> None:
		import pymupdf

		pdf1 = self.evrak_dir / "yonerge_15sayfa.pdf"
		doc = pymupdf.open()
		for i in range(15):
			pg = doc.new_page(width=595, height=842)
			pg.insert_text((55, 90), f"Bolum {i + 1}: Eski Kurum Adi Taslak")
		doc.save(pdf1)
		doc.close()

		# 8 sayfa sınırı olmadan 15 sayfanın tamamı görüntüleyicide yer almalı
		viewer_html = dstudio.render_pdf_full_viewer_html(pdf1)
		self.assertIn('"total": 15', viewer_html)
		self.assertIn('"num": 15', viewer_html)

		# Mevcut metni yerinde düzenleme (Redaction + Türkçe TTF)
		lines_p0 = dstudio.scan_pdf_existing_text_lines(pdf1, 0)
		self.assertGreaterEqual(len(lines_p0), 1)
		edit_spec = dict(lines_p0[0], new_text="Bölüm 1: Şehit Öğretmen İlkokulu Müdürlüğü (ğüşiöç)")
		changed_n = dstudio.apply_pdf_inplace_text_edits(pdf1, pdf1, [edit_spec])
		self.assertEqual(changed_n, 1)

		d_chk = pymupdf.open(pdf1)
		t0 = d_chk[0].get_text().replace("\xa0", " ")
		d_chk.close()
		self.assertIn("Şehit Öğretmen İlkokulu Müdürlüğü (ğüşiöç)", t0)
		self.assertNotIn("Eski Kurum Adi Taslak", t0)

		# Fosforlu vurgulama & yapışkan not
		self.assertTrue(dstudio.apply_pdf_markup_annotation(
			pdf1, pdf1, page_idx=0, annot_kind="highlight", rect_tuple=(50, 75, 320, 100),
		))
		self.assertTrue(dstudio.apply_pdf_markup_annotation(
			pdf1, pdf1, page_idx=1, annot_kind="sticky_note", rect_tuple=(350, 120, 540, 190), note_text="Hemşire kontrol notu ğüşiöç",
		))

		# Sayfa döndürme, silme, birleştirme ve ayıklama
		ok_rot, _ = dstudio.manipulate_pdf_pages(pdf1, pdf1, operation="rotate", page_idx=0, rotate_deg=90)
		self.assertTrue(ok_rot)
		ok_del, _ = dstudio.manipulate_pdf_pages(pdf1, pdf1, operation="delete", page_idx=14)
		self.assertTrue(ok_del)

		pdf2 = self.evrak_dir / "ek_rapor.pdf"
		d2 = pymupdf.open()
		d2.new_page().insert_text((60, 100), "Ek Sayfa")
		d2.save(pdf2)
		d2.close()

		ok_mrg, _ = dstudio.manipulate_pdf_pages(pdf1, pdf1, operation="merge", merge_pdf_path=pdf2)
		self.assertTrue(ok_mrg)

		ex_out = self.evrak_dir / "ayiklanan.pdf"
		ok_ext, _ = dstudio.manipulate_pdf_pages(pdf1, ex_out, operation="extract", extract_spec="1-2, 15")
		self.assertTrue(ok_ext)
		d_ex = pymupdf.open(ex_out)
		self.assertEqual(len(d_ex), 3)
		self.assertEqual(d_ex[0].rotation, 90)
		d_ex.close()

	# ------------------------------------------------------------------
	# AŞAMA 6: Eski Office Formatları (.xls, .doc, .ppt) Dönüştürme Akışı
	# ------------------------------------------------------------------
	def test_stage6_legacy_xls_doc_ppt_conversion_and_studio_ui(self) -> None:
		import openpyxl

		# 1. e-Okul tarzı HTML tablo içerikli .xls dosyası -> .xlsx dönüşümü
		eokul_xls = self.evrak_dir / "eokul_sinif_listesi.xls"
		eokul_xls.write_text(
			"<html><body><table>"
			"<tr><th>Okul No</th><th>Adı Soyadı</th><th>Sınıfı</th></tr>"
			"<tr><td>145</td><td>Çağatay Öztürk</td><td>6-B</td></tr>"
			"<tr><td>189</td><td>Şeyma Gümüş</td><td>6-B</td></tr>"
			"</table></body></html>",
			encoding="utf-8",
		)
		cov = persantil.get_or_create_document_cover(eokul_xls, force=True)
		self.assertIsNotNone(cov)
		self.assertTrue(cov.exists())

		ok_x, new_xlsx, msg_x = dstudio.convert_legacy_office_to_modern(
			eokul_xls, self.evrak_dir, dstudio._unique_target_path, allow_com_automation=False,
		)
		self.assertTrue(ok_x, msg_x)
		self.assertIsNotNone(new_xlsx)
		self.assertEqual(new_xlsx.suffix, ".xlsx")
		wb = openpyxl.load_workbook(new_xlsx)
		ws = wb.active
		self.assertEqual(ws.cell(row=2, column=2).value, "Çağatay Öztürk")
		wb.close()

		# 2. Metin / RTF içerikli eski .doc dosyası -> .docx dönüşümü
		legacy_doc = self.evrak_dir / "eski_tutanak.doc"
		legacy_doc.write_text("T.C. OKUL REVİR TUTANAĞI\nÖğrenci sağlıklı şekilde sınıfa döndü (ğüşiöç).", encoding="utf-8")
		ok_d, new_docx, msg_d = dstudio.convert_legacy_office_to_modern(
			legacy_doc, self.evrak_dir, dstudio._unique_target_path, allow_com_automation=False,
		)
		self.assertTrue(ok_d, msg_d)
		self.assertEqual(new_docx.suffix, ".docx")
		rm_d = dstudio.load_docx_rich_model(new_docx)
		self.assertIn("sınıfa döndü", rm_d["html"])

		# 3. İkili OLE2 başlığı olan dosya COM kapalıyken çökmeden anlamlı rehber döndürmeli
		ole_ppt = self.evrak_dir / "ikili_sunum.ppt"
		ole_ppt.write_bytes(b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1" + b"\x00" * 128)
		ok_ole, _, msg_ole = dstudio.convert_legacy_office_to_modern(
			ole_ppt, self.evrak_dir, dstudio._unique_target_path, allow_com_automation=False,
		)
		self.assertFalse(ok_ole)
		self.assertIn("PowerPoint", msg_ole)

		# 4. Eski format dosyası Stüdyoda hatasız dönüşüm ekranıyla açılmalı
		xls_h12 = sha256(eokul_xls.name.encode()).hexdigest()[:12]
		out_leg = revir_ui.run_action_headless(
			lambda: persantil.render_documents_depot(),
			{"action": "click", "key": f"btn_studio_card_{xls_h12}"},
		)
		dlg_leg = out_leg.get("dialog_html") or ""
		self.assertNotIn("Çalışma Zamanı Hatası", dlg_leg)
		self.assertIn("Eski Office Formatı Algılandı", dlg_leg)


if __name__ == "__main__":
	unittest.main(verbosity=2)
