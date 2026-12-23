"""
Okul Revir Defteri - İlk Kurulum ve Hızlı Başlangıç Sihirbazı (onboarding_wizard.py)

Özellikler:
- Yalnızca sıfır kurulumlarda otomatik açılan, mevcut okulları rahatsız etmeyen akıllı algılama.
- 📦 Yedekten Hızlı Kur (.zip / .db / yerel oto_yedekler) tek tıkla taşıma kısayolu.
- 1. Adım: Kurum Adı, Okul Müdürü, Hemşire/Revir Sorumlusu ve İl/İlçe/Mahalle konum ayarları
  + okul adından otomatik eğitim kademesi (İlkokul 4 / Ortaokul 8 / Lise 12) çıkarımı.
- 2. Adım: Yapay Zekâ (Google Gemini API) aktivasyonu, doğrudan API alma bağlantısı ve
  gömülü A4 görsel PDF kılavuzu (gemini_api_anahtari_kilavuzu.pdf) + canlı bağlantı testi.
- 3. Adım: Eğitim-Öğretim Yılı, Dönem ve Tatil Takvimi ayarları (API aktifleştiğinde
  Yapay Zekâ doğal dil ve MEB takvim/kademe otomasyonu + çevrimdışı MEB takvim motoru).
- 4. Adım: e-Okul Öğrenci-Sınıf-Doğum Tarihi PDF/Excel içe aktarma + Yapay Zekâ ile
  standart dışı belge okuma ve doğal dille sınıf/şube oluşturma asistanı + hazır şablonlar.
"""
from __future__ import annotations

import datetime as _dt
import html
import os
import re
import sys
from datetime import date, datetime
from pathlib import Path
from typing import Any

import pandas as pd

import gemini_assistant as gai
import revir_ui as ui
import school_calendar


DEFAULT_SCHOOL_PLACEHOLDERS: frozenset[str] = frozenset({
	"",
	"okul / kurum reviri",
	"okul reviri",
})
DEFAULT_NURSE_PLACEHOLDERS: frozenset[str] = frozenset({
	"",
	"okul revir sorumlusu",
})
DEFAULT_PRINCIPAL_PLACEHOLDERS: frozenset[str] = frozenset({
	"",
	"okul müdürü",
	"okul muduru",
})

WIZARD_STEPS: tuple[tuple[int, str, str, str], ...] = (
	(1, "🏛️", "Kurum & Konum", "Okul, Müdür, Hemşire, İl/İlçe"),
	(2, "🤖", "Yapay Zekâ API", "Kılavuz PDF, Link & Aktivasyon"),
	(3, "📅", "Dönem Ayarları", "Eğitim Yılı, Tatiller & AI"),
	(4, "🏫", "Sınıflar & e-Okul", "e-Okul PDF & AI Sınıf Kurucu"),
)


def _tr_lower(text: Any) -> str:
	s = str(text or "").replace("İ", "i").replace("I", "ı").lower().replace("\u0307", "")
	return s.strip()


def _tr_ascii(text: Any) -> str:
	return _tr_lower(text).translate(str.maketrans("çğıöşü", "cgiosu"))


def infer_school_tier_from_name(school_name: str) -> tuple[int, str, str]:
	"""
	Okul adından mezuniyet sınıf seviyesini (4, 8, 12) ve önerilen hazır şablon anahtarını tahmin eder.
	Dönüş: (graduation_grade, tier_label, template_hint) — tahmin yoksa (0, "", "").
	"""
	folded = _tr_ascii(school_name)
	if not folded or folded in {"okul / kurum reviri", "okul reviri"}:
		return 0, "", ""
	if any(k in folded for k in ("lise", "anadolu lisesi", "fen lisesi", "mesleki", "imam hatip lisesi", "cok programli")):
		return 12, "Lise (9–12. Sınıf · 12. Sınıf Mezuniyeti)", "Lise"
	if any(k in folded for k in ("ortaokul", "imam hatip ortaokul")):
		return 8, "Ortaokul (5–8. Sınıf · 8. Sınıf Mezuniyeti)", "Ortaokul"
	if any(k in folded for k in ("anaokul", "anasinifi", "kres")):
		return 4, "Okul Öncesi / Anaokulu", "Okul Öncesi"
	if "ilkokul" in folded:
		return 4, "İlkokul (1–4. Sınıf · 4. Sınıf Mezuniyeti)", "İlkokul"
	return 0, "", ""


def _safe_iso_date(val: Any, fallback: date | None = None) -> date:
	if isinstance(val, datetime):
		return val.date()
	if isinstance(val, date):
		return val
	if val:
		raw = str(val).strip()[:10]
		try:
			return date.fromisoformat(raw)
		except Exception:
			pass
	return fallback or date.today()


def get_onboarding_status(ctx_hooks: dict[str, Any]) -> dict[str, Any]:
	"""Mevcut veritabanı ve ayarlara göre kurulum tamamlanma durumunu döndürür."""
	cfg = ctx_hooks["get_app_settings"]()
	app_dir: Path = ctx_hooks["app_dir"]
	connect_db = ctx_hooks["connect_db"]

	school_nm = str(cfg.get("school_name") or "").strip()
	nurse_nm = str(cfg.get("nurse_name") or "").strip()
	princ_nm = str(cfg.get("principal_name") or "").strip()

	inst_customized = (
		_tr_lower(school_nm) not in DEFAULT_SCHOOL_PLACEHOLDERS
		or _tr_lower(nurse_nm) not in DEFAULT_NURSE_PLACEHOLDERS
		or _tr_lower(princ_nm) not in DEFAULT_PRINCIPAL_PLACEHOLDERS
	)

	ai_key = gai.get_api_key(cfg, app_dir)
	ai_ready = bool(ai_key) and str(cfg.get("gemini_enabled", "1")).strip() != "0"

	students_cnt = 0
	classes_cnt = 0
	try:
		with connect_db() as conn:
			students_cnt = int(conn.execute("SELECT COUNT(*) FROM students").fetchone()[0] or 0)
			classes_cnt = int(
				conn.execute(
					"SELECT COUNT(*) FROM classes WHERE name NOT IN ('Sivil / Diğer', 'Sınıf Belirtilmedi')"
				).fetchone()[0]
				or 0
			)
	except Exception:
		pass

	active_ay = ctx_hooks["get_active_academic_year"]()
	period_ready = bool(cfg.get("ay_break1_start")) or str(cfg.get("onboarding_period_configured", "0")) == "1"
	classes_ready = (classes_cnt > 0) or (students_cnt > 0)

	completed = str(cfg.get("onboarding_completed", "0")).strip() == "1"
	dismissed = str(cfg.get("onboarding_dismissed", "0")).strip() == "1"
	started = str(cfg.get("onboarding_started", "0")).strip() == "1"

	done_pillars = sum([
		1 if inst_customized else 0,
		1 if ai_ready else 0,
		1 if period_ready else 0,
		1 if classes_ready else 0,
	])
	progress_pct = 100 if completed else int(round((done_pillars / 4.0) * 100))

	return {
		"completed": completed,
		"dismissed": dismissed,
		"started": started,
		"inst_ready": inst_customized,
		"ai_ready": ai_ready,
		"has_ai_key": bool(ai_key),
		"period_ready": period_ready,
		"classes_ready": classes_ready,
		"students_count": students_cnt,
		"classes_count": classes_cnt,
		"active_year_name": str(active_ay.get("name") or "2026-2027"),
		"school_name": school_nm,
		"is_fresh_install": (not inst_customized and students_cnt == 0 and classes_cnt == 0),
		"done_pillars": done_pillars,
		"progress_pct": progress_pct,
	}


def ensure_existing_install_migrated(ctx_hooks: dict[str, Any]) -> bool:
	"""
	Önceki sürümden güncellenen ve içeride zaten öğrencisi, sınıfı veya özelleştirilmiş kurum adı
	bulunan okulları otomatik olarak 'kurulumu tamamlanmış' işaretler; mevcut kullanıcıları yormaz.
	"""
	cfg = ctx_hooks["get_app_settings"]()
	if str(cfg.get("onboarding_completed", "0")).strip() == "1":
		return True
	if str(cfg.get("onboarding_started", "0")).strip() == "1":
		return False
	if ui.session_state.get("_onboarding_wizard_active"):
		return False

	status = get_onboarding_status(ctx_hooks)
	if not status["is_fresh_install"]:
		ctx_hooks["save_app_settings"]({
			"onboarding_completed": "1",
			"onboarding_completed_at": datetime.now().isoformat(timespec="seconds"),
		})
		return True
	return False


def should_auto_open_onboarding(ctx_hooks: dict[str, Any]) -> bool:
	"""
	Uygulama açılışında İlk Kurulum Sihirbazının otomatik pop-up olarak açılıp açılmayacağını belirler.
	Headless birim testlerinde (_force_test_auto_onboarding açık değilse) yan etki üretmez.
	"""
	force_test = bool(ui.session_state.get("_force_test_auto_onboarding")) or (
		os.environ.get("REVIR_FORCE_AUTO_ONBOARDING") == "1"
	)
	if ("unittest" in sys.modules or os.environ.get("REVIR_DISABLE_AUTO_ONBOARDING") == "1") and not force_test:
		return False

	if ui.session_state.get("_onboarding_auto_shown_session"):
		return False

	if ensure_existing_install_migrated(ctx_hooks):
		return False

	cfg = ctx_hooks["get_app_settings"]()
	if str(cfg.get("onboarding_completed", "0")).strip() == "1":
		return False
	if str(cfg.get("onboarding_dismissed", "0")).strip() == "1":
		return False
	return True


def on_onboarding_dialog_dismiss() -> None:
	"""Kullanıcı sağ üstteki ✖ düğmesiyle pencereyi kapattığında aynı oturumda tekrar zorla açılmasını önler."""
	ui.session_state["_onboarding_auto_shown_session"] = True
	ui.session_state["_onboarding_wizard_active"] = False


def _emit_wizard_styles() -> None:
	ui.markdown(
		"""<style>
.revir-ob-hero {
	background: linear-gradient(135deg, rgba(13, 148, 136, 0.13) 0%, rgba(37, 99, 235, 0.09) 100%);
	border: 1px solid var(--border);
	border-left: 4px solid var(--teal, #0d9488);
	border-radius: 12px;
	padding: 12px 16px;
	margin-bottom: 10px;
}
.revir-ob-hero-title {
	font-size: 16px;
	font-weight: 800;
	color: var(--text-heading);
	margin: 0 0 3px 0;
}
.revir-ob-hero-sub {
	font-size: 13px;
	color: var(--text-muted);
	margin: 0;
	line-height: 1.45;
}
.revir-ob-prog-track {
	width: 100%;
	height: 7px;
	background: rgba(148, 163, 184, 0.22);
	border-radius: 999px;
	overflow: hidden;
	margin: 8px 0 10px 0;
}
.revir-ob-prog-fill {
	height: 100%;
	background: linear-gradient(90deg, #0d9488 0%, #2563eb 100%);
	border-radius: 999px;
	transition: width 0.25s ease;
}
.revir-ob-pill {
	display: inline-flex;
	align-items: center;
	gap: 5px;
	padding: 3px 10px;
	border-radius: 999px;
	font-size: 12px;
	font-weight: 700;
	border: 1px solid var(--border);
	background: var(--bg-card);
	color: var(--text-main);
	margin-right: 6px;
	margin-bottom: 4px;
}
.revir-ob-pill.ok {
	background: rgba(22, 163, 74, 0.12);
	color: #15803d;
	border-color: rgba(22, 163, 74, 0.32);
}
.revir-ob-pill.ai {
	background: rgba(37, 99, 235, 0.12);
	color: #1d4ed8;
	border-color: rgba(37, 99, 235, 0.32);
}
.revir-ob-step-box {
	background: var(--bg-card);
	border: 1px solid var(--border);
	border-radius: 12px;
	padding: 12px 14px;
	margin-bottom: 10px;
}
</style>""",
		unsafe_allow_html=True,
	)


def _set_step(step_num: int) -> None:
	ui.session_state["ob_wizard_step"] = max(1, min(4, int(step_num)))


def _render_backup_restore_panel(ctx_hooks: dict[str, Any], cfg: dict[str, str]) -> None:
	"""Üst kısımda açılabilen '📦 Yedekten Hızlı Kur (.zip / .db)' paneli."""
	show_bkp = bool(ui.session_state.get("ob_show_backup_restore", False))
	with ui.expander(
		"📦 Eski Bilgisayardan mı Taşınıyorsunuz? — Yedekten Tek Tıkla Kur (.zip / .db)",
		expanded=show_bkp,
	):
		ui.caption(
			"Daha önce alınmış tam sistem yedeğiniz (`.zip`) veya veritabanı yedeğiniz (`.db`) varsa "
			"4 adımı tek tek doldurmadan tüm kurum ayarlarınızı, dönemlerinizi, sınıflarınızı ve öğrenci kayıtlarınızı "
			"doğrudan geri yükleyebilirsiniz."
		)
		cur_bkp_pre_rst = str(cfg.get("auto_backup_before_restore", "1")).strip() != "0"
		b_col1, b_col2 = ui.columns([1.8, 1.2], gap="medium")
		with b_col1:
			up_bkp = ui.file_uploader(
				"📤 Yedek Dosyası Seçin (.zip veya .db)",
				type=["zip", "db", "sqlite", "sqlite3"],
				key="ob_restore_backup_uploader",
			)
			if up_bkp is not None:
				conf_up = ui.checkbox(
					f"`{up_bkp.name}` yedeğinin geri yüklenmesini ve mevcut boş veritabanının üzerine yazılmasını onaylıyorum",
					value=True,
					key="ob_chk_confirm_file_restore",
				)
				if ui.button(
					"🚀 Seçili Yedeği Şimdi Kur ve Sihirbazı Tamamla",
					type="primary",
					disabled=not conf_up,
					use_container_width=True,
					key="ob_btn_exec_file_restore",
				):
					raw_data = up_bkp.getvalue()
					fname_low = (up_bkp.name or "").lower()
					try:
						if fname_low.endswith(".zip"):
							rst_stats = ctx_hooks["restore_full_system_backup_zip_bytes"](
								raw_data,
								create_safety_backup=cur_bkp_pre_rst,
							)
							ctx_hooks["save_app_settings"]({
								"onboarding_completed": "1",
								"onboarding_dismissed": "0",
								"onboarding_completed_at": datetime.now().isoformat(timespec="seconds"),
							})
							ctx_hooks["clear_all_data_caches"]()
							ui.session_state["_onboarding_flash_banner"] = (
								f"✅ ZIP yedeği başarıyla kuruldu! ({rst_stats.get('dbs_restored', 0)} veritabanı, "
								f"{rst_stats.get('json_files_restored', 0)} kişi dosyası, {rst_stats.get('docs_restored', 0)} evrak)"
							)
							ui.session_state["_onboarding_wizard_active"] = False
							ui.close_dialog(all_dialogs=True)
							ui.rerun()
						elif raw_data[:15] == b"SQLite format 3":
							curr_db = ctx_hooks["get_current_db_path"]()
							ctx_hooks["restore_sqlite_database_safely"](
								raw_data,
								curr_db,
								create_safety_backup=cur_bkp_pre_rst,
							)
							ctx_hooks["save_app_settings"]({
								"onboarding_completed": "1",
								"onboarding_dismissed": "0",
								"onboarding_completed_at": datetime.now().isoformat(timespec="seconds"),
							})
							ctx_hooks["clear_all_data_caches"]()
							ui.session_state["_onboarding_flash_banner"] = (
								f"✅ `{up_bkp.name}` veritabanı yedeği bütünlük kontrolünden geçti ve başarıyla kuruldu!"
							)
							ui.session_state["_onboarding_wizard_active"] = False
							ui.close_dialog(all_dialogs=True)
							ui.rerun()
						else:
							ui.error("Geçersiz yedek dosyası! Lütfen geçerli bir Revir Defteri `.zip` veya SQLite3 `.db` dosyası seçin.")
					except Exception as exc:
						ui.error(f"Yedek geri yükleme hatası: {exc}")

		with b_col2:
			local_bkps = ctx_hooks["list_auto_backups"]() or []
			if local_bkps:
				ui.markdown("###### 🗂️ Klasördeki Otomatik Yedekler")
				bkp_map = {
					f"{r.get('name') or r.get('file_name') or Path(r['path']).name} ({r.get('modified_at', '')})": r["path"]
					for r in local_bkps[:15]
				}
				sel_lbl = ui.selectbox(
					"Yerel Yedek Seçin",
					list(bkp_map.keys()),
					key="ob_sel_local_auto_bkp",
					label_visibility="collapsed",
				)
				if ui.button(
					"⏪ Yerel Yedeği Geri Yükle",
					type="secondary",
					use_container_width=True,
					key="ob_btn_restore_local_auto_bkp",
				):
					try:
						sel_p = Path(bkp_map[sel_lbl])
						if ctx_hooks["restore_auto_backup_file"](sel_p):
							ctx_hooks["save_app_settings"]({
								"onboarding_completed": "1",
								"onboarding_dismissed": "0",
								"onboarding_completed_at": datetime.now().isoformat(timespec="seconds"),
							})
							ctx_hooks["clear_all_data_caches"]()
							ui.session_state["_onboarding_flash_banner"] = f"✅ `{sel_p.name}` yerel yedeği başarıyla geri yüklendi!"
							ui.session_state["_onboarding_wizard_active"] = False
							ui.close_dialog(all_dialogs=True)
							ui.rerun()
					except Exception as exc_l:
						ui.error(f"Yerel yedek yüklenemedi: {exc_l}")
			else:
				ui.info(
					"💡 **İpucu:** Eski bilgisayarınızdaki Revir Defteri'nde **⚙️ Ayarlar → 💾 Veri & Sistem** "
					"bölümünden **Tam Sistem Yedeği (.zip)** indirip buraya yükleyebilirsiniz."
				)


def _render_step_1_institution_and_location(ctx_hooks: dict[str, Any], cfg: dict[str, str]) -> None:
	ui.markdown("#### 1️⃣ Kurum, Yetkililer ve İl / İlçe Konum Ayarları")
	ui.caption(
		"Yan menüde, resmi sağlık raporlarında, veli bilgilendirme belgelerinde ve yeni öğrenci kayıtlarında "
		"kullanılacak temel kurum ve konum bilgilerinizi girin."
	)

	cur_school = cfg.get("school_name", "Okul / Kurum Reviri")
	disp_school = "" if _tr_lower(cur_school) in DEFAULT_SCHOOL_PLACEHOLDERS else cur_school
	cur_princ = cfg.get("principal_name", "Okul Müdürü")
	disp_princ = "" if _tr_lower(cur_princ) in DEFAULT_PRINCIPAL_PLACEHOLDERS else cur_princ
	cur_nurse = cfg.get("nurse_name", "Okul Revir Sorumlusu")
	disp_nurse = "" if _tr_lower(cur_nurse) in DEFAULT_NURSE_PLACEHOLDERS else cur_nurse

	col_inst, col_loc = ui.columns([1.25, 1.0], gap="medium")
	with col_inst:
		with ui.container(border=True):
			ui.markdown("##### 🏛️ Kurum ve Yetkili Bilgileri")
			in_school = ui.text_input(
				"🏫 Kurum / Okul Adı *",
				value=disp_school,
				placeholder="Örn: Atatürk İlkokulu / Cumhuriyet Anadolu Lisesi",
				key="ob_inp_school_name",
			)
			p_c1, p_c2 = ui.columns(2)
			with p_c1:
				in_nurse = ui.text_input(
					"👩‍⚕️ Hemşire / Revir Sorumlusu Adı",
					value=disp_nurse,
					placeholder="Örn: Hemşire Ayşe Demir",
					key="ob_inp_nurse_name",
				)
			with p_c2:
				in_princ = ui.text_input(
					"👔 Okul Müdürü Adı",
					value=disp_princ,
					placeholder="Örn: Ahmet Yılmaz",
					key="ob_inp_principal_name",
				)
			h_c1, h_c2 = ui.columns([1.35, 1.0])
			with h_c1:
				in_top = ui.text_input(
					"🏛️ Resmi Üst Antet Başlığı",
					value=cfg.get("institution_top_header", "T.C. MİLLÎ EĞİTİM BAKANLIĞI"),
					key="ob_inp_inst_top",
				)
			with h_c2:
				in_phone = ui.text_input(
					"📞 Kurum / Revir Telefonu",
					value=cfg.get("institution_phone", ""),
					placeholder="Örn: 0312 000 00 00",
					key="ob_inp_inst_phone",
				)

			det_grade, det_lbl, _ = infer_school_tier_from_name(in_school)
			if det_grade and det_lbl:
				ui.info(f"🎓 Okul adından **{det_lbl}** otomatik algılandı — Dönem ve Sınıf adımları buna göre hazırlandı.")

	with col_loc:
		with ui.container(border=True):
			ui.markdown("##### 📍 İl ve İlçe Konum Ayarları")
			ui.caption("Öğrenci kayıtlarında, resmi antetlerde ve takvim/vakit hesaplarında varsayılan konum olarak kullanılır.")
			country_opts = list(ctx_hooks.get("country_options") or ["Türkiye"])
			cur_country = cfg.get("default_country", "Türkiye")
			c_idx = country_opts.index(cur_country) if cur_country in country_opts else 0
			sel_country = ui.selectbox("🌍 Ülke", country_opts, index=c_idx, key="ob_sel_country")

			if sel_country == "Türkiye":
				provinces = ctx_hooks["get_tr_provinces"]() or ["Ankara"]
				cur_prov = cfg.get("default_province", "Ankara")
				p_idx = provinces.index(cur_prov) if cur_prov in provinces else 0
				sel_prov = ui.selectbox("🏙️ İl", provinces, index=p_idx, key="ob_sel_prov")

				districts = ctx_hooks["get_tr_districts"](sel_prov) or ["Merkez"]
				cur_dist = cfg.get("default_district", "Merkez")
				d_idx = districts.index(cur_dist) if cur_dist in districts else 0
				sel_dist = ui.selectbox("🏘️ İlçe", districts, index=d_idx, key="ob_sel_dist")

				villages = ctx_hooks["get_tr_villages"](sel_prov, sel_dist) or []
				vil_opts = ["İlçe Merkezi / Belirtilmedi", *villages]
				cur_vil = cfg.get("default_village", "")
				v_idx = vil_opts.index(cur_vil) if cur_vil in vil_opts else 0
				sel_vil_raw = ui.selectbox("🏡 Mahalle / Köy (İsteğe Bağlı)", vil_opts, index=v_idx, key="ob_sel_vil")
				sel_vil = "" if sel_vil_raw == "İlçe Merkezi / Belirtilmedi" else sel_vil_raw
			else:
				sel_prov = ui.text_input("🏙️ İl / Eyalet", value=cfg.get("default_province", ""), key="ob_txt_prov")
				sel_dist = ui.text_input("🏘️ İlçe / Şehir", value=cfg.get("default_district", ""), key="ob_txt_dist")
				sel_vil = ui.text_input("🏡 Mahalle / Köy", value=cfg.get("default_village", ""), key="ob_txt_vil")

	nav_c1, nav_c2 = ui.columns([1.0, 2.2])
	with nav_c1:
		if ui.button("Şimdilik Kapat (Sonra Devam Et)", type="secondary", use_container_width=True, key="ob_btn_close_s1"):
			ui.session_state["_onboarding_auto_shown_session"] = True
			ui.session_state["_onboarding_wizard_active"] = False
			ui.close_dialog(all_dialogs=True)
			ui.rerun()
	with nav_c2:
		if ui.button(
			"💾 Kurum & Konum Bilgilerini Kaydet ve 2. Adıma Geç (Yapay Zekâ) ▶",
			type="primary",
			use_container_width=True,
			key="ob_btn_save_step1",
		):
			final_school = (in_school or "").strip() or "Okul / Kurum Reviri"
			final_nurse = (in_nurse or "").strip() or "Okul Revir Sorumlusu"
			final_princ = (in_princ or "").strip() or "Okul Müdürü"
			updates: dict[str, str] = {
				"onboarding_started": "1",
				"school_name": final_school,
				"nurse_name": final_nurse,
				"principal_name": final_princ,
				"institution_top_header": (in_top or "").strip() or "T.C. MİLLÎ EĞİTİM BAKANLIĞI",
				"institution_phone": (in_phone or "").strip(),
				"default_country": sel_country,
				"default_province": (sel_prov or "").strip(),
				"default_district": (sel_dist or "").strip(),
				"default_village": (sel_vil or "").strip(),
			}
			inferred_g, _, _ = infer_school_tier_from_name(final_school)
			if inferred_g in (4, 8, 12):
				updates["graduation_grade_level"] = str(inferred_g)
				ui.session_state["ob_ay_grad_grade"] = inferred_g
				ui.session_state["ay_graduation_grade_select"] = inferred_g

			ctx_hooks["save_app_settings"](updates)
			for _stale_k in (
				"cfg_school_name",
				"cfg_nurse_name",
				"cfg_principal_name",
				"cfg_inst_top",
				"cfg_inst_phone",
				"cfg_def_country",
				"cfg_def_prov",
				"cfg_def_dist",
				"cfg_def_vil",
			):
				ui.session_state.pop(_stale_k, None)
			try:
				ctx_hooks["sync_nurse_and_principal_everywhere"](final_nurse, final_princ)
			except Exception:
				pass
			ctx_hooks["clear_all_data_caches"]()
			ui.session_state["_ob_step_flash"] = "✅ Kurum, müdür, hemşire ve il/ilçe ayarları kaydedildi!"
			_set_step(2)
			ui.rerun(scope="fragment")


def _render_step_2_gemini_ai_setup(ctx_hooks: dict[str, Any], cfg: dict[str, str]) -> None:
	app_dir: Path = ctx_hooks["app_dir"]
	guide_pdf: Path = ctx_hooks["resolve_bundled_asset"]("gemini_api_anahtari_kilavuzu.pdf")

	ui.markdown("#### 2️⃣ Yapay Zekâ (Klinik Asistan / Gemini API) Kurulumu")
	ui.caption(
		"Google AI Studio üzerinden ücretsiz alacağınız API anahtarını burada etkinleştirdiğinizde, "
		"**bir sonraki Dönem Ayarları ve Sınıf / e-Okul Kurulumu adımlarında Yapay Zekâ size doğrudan yardımcı olur** "
		"(ayrıca klinik triyaj, büyüme yorumu, tahlil okuma ve evrak asistanı aktifleşir)."
	)

	cur_key = gai.get_api_key(cfg, app_dir)
	cur_enabled = str(cfg.get("gemini_enabled", "1")).strip() != "0"
	cur_float = str(cfg.get("gemini_floating_chat", "1")).strip() != "0"
	cur_strict = str(cfg.get("gemini_strict_kvkk_pdf", "0")).strip() == "1"
	cur_model = str(cfg.get("gemini_model") or "gemini-3-flash-preview").strip()
	cur_model = getattr(gai, "_LEGACY_MODEL_MAP", {}).get(cur_model, cur_model)
	if cur_model not in gai.GEMINI_MODEL_OPTIONS:
		cur_model = "gemini-3-flash-preview"

	col_guide, col_key = ui.columns([1.08, 1.22], gap="medium")

	with col_guide:
		with ui.container(border=True):
			ui.markdown("##### 📘 1. API Anahtarı Nasıl Alınır? (PDF & Link)")
			ui.caption(
				"Google hesabınızla AI Studio sayfasına girip **1 dakika içinde ücretsiz** API anahtarı oluşturabilirsiniz. "
				"Nasıl yapılacağını adım adım ekran görüntüleriyle anlatan Türkçe PDF kılavuz aşağıdadır:"
			)
			ui.link_button(
				"🌐 Google AI Studio API Anahtarı Sayfasını Aç ↗",
				"https://aistudio.google.com/app/apikey",
				type="primary",
				use_container_width=True,
				help="Tarayıcınızda https://aistudio.google.com/app/apikey sayfasını açar.",
			)
			ui.caption("🔗 Ana Sayfa: `https://aistudio.google.com/welcome` · Doğrudan Anahtar: `https://aistudio.google.com/app/apikey`")

			g_b1, g_b2 = ui.columns([1.35, 0.95])
			with g_b1:
				show_pdf_now = bool(ui.session_state.get("ob_show_guide_pdf_inline", False))
				toggle_lbl = "📕 Kılavuz PDF'yi Gizle" if show_pdf_now else "📖 Kılavuz PDF'yi Ekranda Göster (A4)"
				if ui.button(
					toggle_lbl,
					type="secondary",
					disabled=not guide_pdf.exists(),
					use_container_width=True,
					key="ob_btn_toggle_guide_pdf",
				):
					ui.session_state["ob_show_guide_pdf_inline"] = not show_pdf_now
					ui.rerun(scope="fragment")
			with g_b2:
				if guide_pdf.exists():
					ui.download_button(
						"📥 PDF İndir",
						data=lambda _p=guide_pdf: _p.read_bytes(),
						file_name="Gemini_API_Anahtari_Nasil_Alinir_Kilavuzu.pdf",
						mime="application/pdf",
						type="secondary",
						use_container_width=True,
						key="ob_dl_gemini_guide_pdf",
					)
				else:
					ui.warning("Kılavuz PDF bulunamadı.")

	with col_key:
		with ui.container(border=True):
			ui.markdown("##### 🔑 2. API Anahtarını Yapıştırın ve Etkinleştirin")
			if cur_key and cur_enabled:
				ui.success("🟢 **Yapay Zekâ Şu Anda Aktif!** Dönem ve Sınıf adımlarında AI yardımcıları kullanıma hazır.")

			api_inp = ui.text_input(
				"🔑 Google Gemini API Anahtarı",
				value=cur_key,
				type="password",
				placeholder="AIzaSy... anahtarınızı buraya yapıştırın",
				help="Anahtarınız yalnızca bu bilgisayarda yerel olarak saklanır; dış sunuculara veya GitHub'a asla yüklenmez.",
				key="ob_inp_gemini_api_key",
			)
			sel_model = ui.selectbox(
				"🧠 Tercih Edilen Yapay Zekâ Modeli",
				options=gai.GEMINI_MODEL_OPTIONS,
				index=gai.GEMINI_MODEL_OPTIONS.index(cur_model),
				format_func=lambda m: gai.GEMINI_MODEL_LABELS.get(m, m),
				key="ob_sel_gemini_model",
			)
			t_c1, t_c2 = ui.columns(2)
			with t_c1:
				flt_tog = ui.checkbox("💬 Sağ altta sohbet asistanı (Ctrl+J)", value=cur_float, key="ob_chk_gemini_float")
			with t_c2:
				str_tog = ui.checkbox("🔒 Katı KVKK PDF maskeleme", value=cur_strict, key="ob_chk_gemini_strict_pdf")

			test_res_msg = ui.session_state.get("_ob_ai_test_result")
			if isinstance(test_res_msg, tuple):
				ok_t, txt_t = test_res_msg
				if ok_t:
					ui.success(txt_t)
				else:
					ui.error(txt_t)

			act_b1, act_b2 = ui.columns([1.3, 1.0])
			with act_b1:
				if ui.button(
					"🔌 Test Et, Etkinleştir ve Kaydet",
					type="primary",
					use_container_width=True,
					key="ob_btn_test_and_save_ai",
				):
					clean_k = (api_inp or "").strip()
					if not clean_k:
						ui.session_state["_ob_ai_test_result"] = (False, "⚠️ Lütfen önce Google AI Studio'dan aldığınız API anahtarını kutuya yapıştırın.")
						ui.rerun(scope="fragment")
					else:
						with ui.spinner("Gemini API bağlantısı doğrulanıyor..."):
							ok_conn, msg_conn, used_m = gai.test_gemini_connection(clean_k, sel_model)
						ctx_hooks["save_app_settings"]({
							"onboarding_started": "1",
							"gemini_enabled": "1",
							"gemini_floating_chat": "1" if flt_tog else "0",
							"gemini_strict_kvkk_pdf": "1" if str_tog else "0",
							"gemini_model": sel_model,
							"gemini_api_key": clean_k,
						})
						gai.save_local_api_key(clean_k, app_dir)
						for _stale_ai_k in (
							"cfg_gemini_enabled_toggle",
							"cfg_gemini_floating_toggle",
							"cfg_gemini_strict_kvkk_pdf_toggle",
							"cfg_gemini_api_key_inp",
							"cfg_gemini_model_sel",
						):
							ui.session_state.pop(_stale_ai_k, None)
						ctx_hooks["clear_all_data_caches"]()
						ctx_hooks["sync_floating_chat_ui"]()
						if ok_conn:
							ui.session_state["_ob_ai_test_result"] = (
								True,
								f"✅ Bağlantı Başarılı ({used_m})! Yapay zekâ etkinleştirildi; Dönem ve Sınıf adımlarında AI desteği açıldı.",
							)
						else:
							ui.session_state["_ob_ai_test_result"] = (
								False,
								f"⚠️ Anahtar kaydedildi ancak test yanıtı alınamadı: {msg_conn} (MEB/Fatih ağındaysanız sertifika engeli olabilir; yine de devam edebilirsiniz.)",
							)
						ui.rerun(scope="fragment")
			with act_b2:
				if ui.button(
					"💾 Anahtarı Kaydet & İleri ▶",
					type="secondary",
					use_container_width=True,
					key="ob_btn_save_ai_next",
				):
					clean_k = (api_inp or "").strip()
					ctx_hooks["save_app_settings"]({
						"onboarding_started": "1",
						"gemini_enabled": "1" if clean_k else ("1" if cur_enabled else "0"),
						"gemini_floating_chat": "1" if flt_tog else "0",
						"gemini_strict_kvkk_pdf": "1" if str_tog else "0",
						"gemini_model": sel_model,
						"gemini_api_key": clean_k,
					})
					if clean_k:
						gai.save_local_api_key(clean_k, app_dir)
					ctx_hooks["clear_all_data_caches"]()
					ctx_hooks["sync_floating_chat_ui"]()
					ui.session_state["_ob_step_flash"] = (
						"🤖 Yapay zekâ ayarları kaydedildi! Şimdi dönem tarihlerini yapay zekâ yardımıyla oluşturabilirsiniz."
						if clean_k
						else "ℹ️ Yapay zekâ adımı geçildi; dönem ayarlarını çevrimdışı MEB takvimiyle yapabilirsiniz."
					)
					_set_step(3)
					ui.rerun(scope="fragment")

	if bool(ui.session_state.get("ob_show_guide_pdf_inline", False)) and guide_pdf.exists():
		with ui.container(border=True):
			try:
				num_pg, a4_html = ctx_hooks["render_gemini_api_guide_a4_html"](str(guide_pdf))
				ui.caption(f"📑 **Gemini API Anahtarı Alma Görsel Kılavuzu** ({num_pg} Sayfa A4 Önizleme):")
				ui.markdown(a4_html, unsafe_allow_html=True)
			except Exception as exc_pdf:
				ui.error(f"Kılavuz PDF önizlenemedi: {exc_pdf}")

	nav1, nav2, nav3 = ui.columns([1.0, 1.2, 1.6])
	with nav1:
		if ui.button("◀ 1. Adıma Dön (Kurum)", type="secondary", use_container_width=True, key="ob_btn_back_s2"):
			_set_step(1)
			ui.rerun(scope="fragment")
	with nav2:
		if ui.button("API Girmeden Çevrimdışı Devam Et ▶", type="secondary", use_container_width=True, key="ob_btn_skip_s2"):
			_set_step(3)
			ui.rerun(scope="fragment")
	with nav3:
		if ui.button("3. Adıma Geç: Dönem Ayarları ▶", type="primary", use_container_width=True, key="ob_btn_next_s2"):
			clean_k = (ui.session_state.get("ob_inp_gemini_api_key") or "").strip()
			if clean_k and clean_k != cur_key:
				ctx_hooks["save_app_settings"]({
					"onboarding_started": "1",
					"gemini_enabled": "1",
					"gemini_model": sel_model,
					"gemini_api_key": clean_k,
				})
				gai.save_local_api_key(clean_k, app_dir)
				ctx_hooks["clear_all_data_caches"]()
				ctx_hooks["sync_floating_chat_ui"]()
			_set_step(3)
			ui.rerun(scope="fragment")


def _render_step_3_academic_period(ctx_hooks: dict[str, Any], cfg: dict[str, str]) -> None:
	active_ay = ctx_hooks["get_active_academic_year"]()
	all_years = ctx_hooks["get_all_academic_years"]() or [active_ay]
	ai_on, ai_key, ai_model = ctx_hooks["get_active_gemini_config"]()
	school_nm = str(cfg.get("school_name") or "").strip()

	ui.markdown("#### 3️⃣ Eğitim-Öğretim Yılı ve Dönem / Tatil Takvimi Ayarları")
	ui.caption(
		"Çalışacağınız aktif eğitim-öğretim yılını, 1. ve 2. dönem ara tatillerini, yarıyıl (sömestr) tatilini ve "
		"okulunuzun mezuniyet sınıf kademesini belirleyin. Kaydettiğinizde tatiller **📅 Okul Takvimi**ne otomatik işlenir."
	)

	def_breaks = school_calendar.get_default_meb_academic_break_dates(
		str(active_ay.get("name") or "2026-2027"),
		str(active_ay.get("start_date") or ""),
		str(active_ay.get("end_date") or ""),
	)

	# Yapay Zekâ / MEB Otomatik Dönem Yardımcısı Kartı
	with ui.container(border=True):
		if ai_on and ai_key:
			ui.markdown("##### 🤖 Yapay Zekâ Dönem & MEB Çalışma Takvimi Asistanı *(Aktif)*")
			ui.caption(
				f"Kurum adınıza (**{html.escape(school_nm or 'Okulunuz')}**) ve seçtiğiniz eğitim yılına göre MEB açılış, "
				"1./2. ara tatil, sömestr, kapanış tarihlerini ve mezuniyet sınıf seviyesini tek tıkla doldurabilir veya özel talimat verebilirsiniz:"
			)
			ai_p1, ai_p2 = ui.columns([2.1, 1.25], vertical_alignment="bottom")
			with ai_p1:
				ai_period_note = ui.text_input(
					"💬 Yapay Zekâya Özel Dönem Notu (İsteğe Bağlı)",
					placeholder="Örn: 2026-2027 MEB resmi takvimine göre ayarla (veya 'Özel okuluz, 1 Eylül açılış 18 Haziran kapanış')",
					key="ob_inp_ai_period_note",
				)
			with ai_p2:
				if ui.button(
					"✨ Yapay Zekâ ile Dönem Tarihlerini Doldur",
					type="primary",
					use_container_width=True,
					key="ob_btn_ai_fill_period",
				):
					target_ay_nm = str(ui.session_state.get("ob_ay_name") or active_ay.get("name") or "2026-2027").strip()
					with ui.spinner(f"Gemini AI ({ai_model}) '{target_ay_nm}' dönem ve tatil takvimini hazırlıyor..."):
						ok_ai, res_ai, used_m = gai.generate_meb_academic_calendar_dates_with_ai(
							api_key=ai_key,
							model=ai_model,
							academic_year_name=target_ay_nm,
							custom_note=ai_period_note,
							school_name=school_nm,
						)
					filled = res_ai if ok_ai else dict(
						school_calendar.get_default_meb_academic_break_dates(target_ay_nm)
					)
					if filled.get("academic_year_name"):
						ui.session_state["ob_ay_name"] = str(filled["academic_year_name"]).strip()
					ui.session_state["ob_ay_start"] = _safe_iso_date(filled.get("start_date"))
					ui.session_state["ob_ay_end"] = _safe_iso_date(filled.get("end_date"))
					ui.session_state["ob_ay_b1_start"] = _safe_iso_date(filled.get("break1_start"))
					ui.session_state["ob_ay_b1_end"] = _safe_iso_date(filled.get("break1_end"))
					ui.session_state["ob_ay_sem_start"] = _safe_iso_date(filled.get("semester_start"))
					ui.session_state["ob_ay_sem_end"] = _safe_iso_date(filled.get("semester_end"))
					ui.session_state["ob_ay_b2_start"] = _safe_iso_date(filled.get("break2_start"))
					ui.session_state["ob_ay_b2_end"] = _safe_iso_date(filled.get("break2_end"))
					grad_sug = str(filled.get("graduation_grade") or "").strip()
					if grad_sug in {"4", "8", "12"}:
						ui.session_state["ob_ay_grad_grade"] = int(grad_sug)
					if ok_ai:
						ui.session_state["_ob_period_ai_summary"] = f"🤖 **Gemini ({used_m}):** {filled.get('summary', 'Tarihler dolduruldu.')}"
					else:
						ui.session_state["_ob_period_ai_summary"] = (
							f"ℹ️ AI yanıtı alınamadı ({res_ai.get('error', '')}); yerleşik MEB takvim motoruyla tarihler otomatik dolduruldu."
						)
					ui.rerun(scope="fragment")
		else:
			off_c1, off_c2, off_c3 = ui.columns([1.8, 1.1, 1.0], vertical_alignment="center")
			with off_c1:
				ui.markdown("##### 📅 Hızlı MEB Dönem Takvimi Doldurucu")
				ui.caption("Seçili eğitim yılı için standart MEB açılış, ara tatil, sömestr ve kapanış tarihlerini tek tıkla getirir.")
			with off_c2:
				if ui.button(
					"📅 MEB Tarihlerini Otomatik Doldur",
					type="secondary",
					use_container_width=True,
					key="ob_btn_offline_fill_period",
				):
					target_ay_nm = str(ui.session_state.get("ob_ay_name") or active_ay.get("name") or "2026-2027").strip()
					fb = school_calendar.get_default_meb_academic_break_dates(target_ay_nm)
					ui.session_state["ob_ay_start"] = _safe_iso_date(fb.get("start_date"))
					ui.session_state["ob_ay_end"] = _safe_iso_date(fb.get("end_date"))
					ui.session_state["ob_ay_b1_start"] = _safe_iso_date(fb.get("break1_start"))
					ui.session_state["ob_ay_b1_end"] = _safe_iso_date(fb.get("break1_end"))
					ui.session_state["ob_ay_sem_start"] = _safe_iso_date(fb.get("semester_start"))
					ui.session_state["ob_ay_sem_end"] = _safe_iso_date(fb.get("semester_end"))
					ui.session_state["ob_ay_b2_start"] = _safe_iso_date(fb.get("break2_start"))
					ui.session_state["ob_ay_b2_end"] = _safe_iso_date(fb.get("break2_end"))
					ui.session_state["_ob_period_ai_summary"] = f"✅ `{target_ay_nm}` MEB standart dönem ve tatil tarihleri dolduruldu."
					ui.rerun(scope="fragment")
			with off_c3:
				if ui.button("🤖 AI Aktifleştir (Adım 2)", type="secondary", use_container_width=True, key="ob_btn_jump_ai_from_s3"):
					_set_step(2)
					ui.rerun(scope="fragment")

		ai_sum = ui.session_state.get("_ob_period_ai_summary")
		if ai_sum:
			ui.info(ai_sum)

	# Dönem ve Tatil Alanları
	inferred_g, _, _ = infer_school_tier_from_name(school_nm)
	try:
		saved_grad = int(cfg.get("graduation_grade_level") or (inferred_g if inferred_g else 4))
		saved_grad = max(1, min(12, saved_grad))
	except Exception:
		saved_grad = inferred_g or 4

	grad_labels = {
		4: "4. Sınıf (İlkokul Mezuniyeti)",
		8: "8. Sınıf (Ortaokul Mezuniyeti)",
		12: "12. Sınıf (Lise Mezuniyeti)",
	}
	grad_opts = list(range(1, 13))

	with ui.container(border=True):
		r1_c1, r1_c2, r1_c3, r1_c4 = ui.columns([1.25, 1.05, 1.05, 1.35])
		with r1_c1:
			ay_name_inp = ui.text_input(
				"🎓 Aktif Eğitim-Öğretim Yılı",
				value=str(active_ay.get("name") or "2026-2027"),
				placeholder="Örn: 2026-2027",
				key="ob_ay_name",
			)
		with r1_c2:
			ay_start_inp = ui.date_input(
				"🟢 Okul Açılış (1. Dönem)",
				value=_safe_iso_date(active_ay.get("start_date") or def_breaks["start_date"]),
				key="ob_ay_start",
			)
		with r1_c3:
			ay_end_inp = ui.date_input(
				"🏁 Okul Kapanış (2. Dönem)",
				value=_safe_iso_date(active_ay.get("end_date") or def_breaks["end_date"]),
				key="ob_ay_end",
			)
		with r1_c4:
			sel_grad = ui.selectbox(
				"🎓 Mezuniyet Sınıf Seviyesi",
				grad_opts,
				index=grad_opts.index(saved_grad),
				format_func=lambda lvl: grad_labels.get(lvl, f"{lvl}. Sınıf"),
				key="ob_ay_grad_grade",
			)

		b_col1, b_col2, b_col3 = ui.columns(3, gap="medium")
		with b_col1:
			ui.markdown("###### 🍂 1. Dönem Ara Tatili")
			b1_s = ui.date_input(
				"Başlangıç",
				value=_safe_iso_date(cfg.get("ay_break1_start") or def_breaks["break1_start"]),
				key="ob_ay_b1_start",
			)
			b1_e = ui.date_input(
				"Bitiş",
				value=_safe_iso_date(cfg.get("ay_break1_end") or def_breaks["break1_end"]),
				key="ob_ay_b1_end",
			)
		with b_col2:
			ui.markdown("###### ❄️ Yarıyıl (Sömestr) Tatili")
			sem_s = ui.date_input(
				"Başlangıç",
				value=_safe_iso_date(cfg.get("ay_semester_start") or def_breaks["semester_start"]),
				key="ob_ay_sem_start",
			)
			sem_e = ui.date_input(
				"Bitiş",
				value=_safe_iso_date(cfg.get("ay_semester_end") or def_breaks["semester_end"]),
				key="ob_ay_sem_end",
			)
		with b_col3:
			ui.markdown("###### 🌸 2. Dönem Ara Tatili")
			b2_s = ui.date_input(
				"Başlangıç",
				value=_safe_iso_date(cfg.get("ay_break2_start") or def_breaks["break2_start"]),
				key="ob_ay_b2_start",
			)
			b2_e = ui.date_input(
				"Bitiş",
				value=_safe_iso_date(cfg.get("ay_break2_end") or def_breaks["break2_end"]),
				key="ob_ay_b2_end",
			)

		sync_cal_chk = ui.checkbox(
			"📅 Dönem başlangıç/bitiş, ara tatil ve yarıyıl tatil tarihlerini Okul Takvimine otomatik işle",
			value=True,
			key="ob_chk_sync_ay_to_calendar",
		)

	nav1, nav2 = ui.columns([1.0, 2.2])
	with nav1:
		if ui.button("◀ 2. Adıma Dön (Yapay Zekâ)", type="secondary", use_container_width=True, key="ob_btn_back_s3"):
			_set_step(2)
			ui.rerun(scope="fragment")
	with nav2:
		if ui.button(
			"💾 Dönem Ayarlarını Kaydet ve 4. Adıma Geç (Sınıflar & e-Okul PDF) ▶",
			type="primary",
			use_container_width=True,
			key="ob_btn_save_step3",
		):
			clean_ay_nm = (ay_name_inp or "").strip() or str(active_ay.get("name") or "2026-2027")
			sd_iso = _safe_iso_date(ay_start_inp).isoformat()
			ed_iso = _safe_iso_date(ay_end_inp).isoformat()
			b1s_iso = _safe_iso_date(b1_s).isoformat()
			b1e_iso = _safe_iso_date(b1_e).isoformat()
			sems_iso = _safe_iso_date(sem_s).isoformat()
			seme_iso = _safe_iso_date(sem_e).isoformat()
			b2s_iso = _safe_iso_date(b2_s).isoformat()
			b2e_iso = _safe_iso_date(b2_e).isoformat()

			if ed_iso < sd_iso:
				ui.error("Okul kapanış tarihi açılış tarihinden önce olamaz!")
				return

			# İsim başka bir kayıtlı yıla aitse ona geçip güncelle; mevcut yılsa yerinde güncelle
			existing_match = next((y for y in all_years if str(y.get("name") or "").strip() == clean_ay_nm), None)
			with ctx_hooks["connect_db"]() as _c_chk:
				cur_stu_cnt = int(_c_chk.execute("SELECT COUNT(*) FROM students").fetchone()[0] or 0)

			if existing_match is not None:
				target_id = int(existing_match["id"])
				if target_id != int(active_ay["id"]):
					ctx_hooks["set_active_academic_year"](target_id)
				ctx_hooks["update_academic_year"](target_id, clean_ay_nm, sd_iso, ed_iso)
			elif cur_stu_cnt == 0:
				# İlk kurulumda boş aktif yılı doğrudan kullanıcının istediği dönem adıyla güncelle
				ctx_hooks["update_academic_year"](int(active_ay["id"]), clean_ay_nm, sd_iso, ed_iso)
			else:
				new_id = ctx_hooks["create_academic_year"](
					clean_ay_nm,
					sd_iso,
					ed_iso,
					student_policy="fresh",
					graduation_grade=int(sel_grad),
				)
				ctx_hooks["set_active_academic_year"](new_id)

			ctx_hooks["save_app_settings"]({
				"onboarding_started": "1",
				"onboarding_period_configured": "1",
				"graduation_grade_level": str(int(sel_grad)),
				"ay_break1_start": b1s_iso,
				"ay_break1_end": b1e_iso,
				"ay_semester_start": sems_iso,
				"ay_semester_end": seme_iso,
				"ay_break2_start": b2s_iso,
				"ay_break2_end": b2e_iso,
			})
			ui.session_state["ay_graduation_grade_select"] = int(sel_grad)
			for _stale_ay_k in (
				"ay_edit_start_date",
				"ay_edit_end_date",
				"ay_break1_start",
				"ay_break1_end",
				"ay_semester_start",
				"ay_semester_end",
				"ay_break2_start",
				"ay_break2_end",
				"ay_active_year_radio",
			):
				ui.session_state.pop(_stale_ay_k, None)

			if sync_cal_chk:
				try:
					school_calendar.sync_academic_year_breaks_to_calendar(
						ctx_hooks["connect_db"],
						academic_year_name=clean_ay_nm,
						start_date=sd_iso,
						end_date=ed_iso,
						break1_start=b1s_iso,
						break1_end=b1e_iso,
						semester_start=sems_iso,
						semester_end=seme_iso,
						break2_start=b2s_iso,
						break2_end=b2e_iso,
					)
				except Exception:
					pass

			ctx_hooks["clear_all_data_caches"]()
			ui.session_state["_ob_step_flash"] = f"✅ `{clean_ay_nm}` eğitim-öğretim yılı ve tatil takvimi kaydedildi!"
			_set_step(4)
			ui.rerun(scope="fragment")


def _commit_ai_parsed_classes_and_students(
	ctx_hooks: dict[str, Any],
	classes_rows: list[dict[str, Any]],
	students_rows: list[dict[str, Any]],
) -> tuple[int, int]:
	"""Yapay zekâ önizleme tablosundan onaylanan sınıf ve öğrencileri veritabanına yazar."""
	c_added = 0
	s_added = 0
	with ctx_hooks["connect_db"]() as conn:
		for rc in classes_rows:
			cn = str(rc.get("Sınıf / Şube") or rc.get("name") or "").strip()
			tn = str(rc.get("Sınıf Öğretmeni") or rc.get("teacher_name") or "").strip() or None
			if cn and cn != "Sivil / Diğer":
				ex = conn.execute("SELECT id FROM classes WHERE name=?", (cn,)).fetchone()
				if not ex:
					conn.execute("INSERT OR IGNORE INTO classes(name, teacher_name) VALUES (?, ?)", (cn, tn))
					c_added += 1
				elif tn:
					conn.execute("UPDATE classes SET teacher_name=? WHERE id=?", (tn, ex["id"]))

		for rs in students_rows:
			fnm = str(rs.get("Adı Soyadı") or rs.get("full_name") or "").strip()
			if not fnm:
				continue
			scn = str(rs.get("Sınıf") or rs.get("class_name") or "Sınıf Belirtilmedi").strip() or "Sınıf Belirtilmedi"
			sno = str(rs.get("Okul No") or rs.get("student_no") or "").strip() or None
			sex_v = str(rs.get("Cinsiyet") or rs.get("sex") or "").strip().upper()[:1] or None
			if sex_v not in {"K", "E"}:
				sex_v = None
			dob_v = str(rs.get("Doğum Tarihi") or rs.get("birth_date") or "").strip()[:10] or None
			ptype = str(rs.get("person_type") or "Öğrenci").strip() or "Öğrenci"

			conn.execute("INSERT OR IGNORE INTO classes(name) VALUES (?)", (scn,))
			cid_row = conn.execute("SELECT id FROM classes WHERE name=?", (scn,)).fetchone()
			cid_val = cid_row["id"] if cid_row else None
			ex_s = conn.execute(
				"SELECT id FROM students WHERE lower(full_name)=lower(?) AND COALESCE(class_id,0)=COALESCE(?,0)",
				(fnm, cid_val),
			).fetchone()
			if not ex_s:
				conn.execute(
					"INSERT INTO students(class_id, person_type, student_no, full_name, sex, birth_date) VALUES (?, ?, ?, ?, ?, ?)",
					(cid_val, ptype, sno, fnm, sex_v, dob_v),
				)
				s_added += 1

	ctx_hooks["clear_all_data_caches"]()
	return c_added, s_added


def _render_step_4_classes_and_eokul(ctx_hooks: dict[str, Any], cfg: dict[str, str]) -> None:
	ai_on, ai_key, ai_model = ctx_hooks["get_active_gemini_config"]()
	school_nm = str(cfg.get("school_name") or "").strip()

	with ctx_hooks["connect_db"]() as conn:
		cls_df = pd.read_sql_query(
			"""SELECT c.name AS Sinif_Adi, COALESCE(c.teacher_name, '—') AS Ogretmen_Adi, COUNT(s.id) AS Ogrenci_Sayisi
			   FROM classes c LEFT JOIN students s ON s.class_id = c.id
			   WHERE c.name NOT IN ('Sivil / Diğer', 'Sınıf Belirtilmedi')
			   GROUP BY c.id, c.name, c.teacher_name ORDER BY c.name""",
			conn,
		)
		total_students_db = int(
			conn.execute("SELECT COUNT(*) FROM students WHERE COALESCE(person_type, 'Öğrenci') = 'Öğrenci'").fetchone()[0]
			or 0
		)

	ui.markdown("#### 4️⃣ Sınıflar ve Öğrenci Listesi Kurulumu (e-Okul PDF + Yapay Zekâ)")
	ui.caption(
		"e-Okul'dan aldığınız **öğrenci, sınıf ve doğum tarihlerinin bulunduğu PDF** (veya Excel) dosyasını yükleyerek "
		"tüm şubeleri ve öğrencileri tek tıkla oluşturabilir ya da **Yapay Zekâ Asistanı** ile konuşarak/belge okutarak "
		"sınıf yapınızı saniyeler içinde kurabilirsiniz."
	)

	tab_eokul, tab_ai, tab_tpl = ui.tabs(
		[
			"📑 e-Okul PDF / Excel ile Kur (Önerilen)",
			"🤖 Yapay Zekâ ile Sınıf & Liste Asistanı" + (" (Aktif)" if ai_on else ""),
			"⚡ Hazır Kademe Şablonu / Manuel Sınıf",
		],
		orientation="segmented",
	)

	# ------------------------------------------------------------------
	# SEKME 1: e-OKUL ŞUBE DOĞUM TARİHLERİ PDF / EXCEL YÜKLEME
	# ------------------------------------------------------------------
	with tab_eokul:
		with ui.expander("💡 e-Okul'dan Öğrenci Sınıf & Doğum Tarihi PDF'si Nasıl Alınır?", expanded=False):
			ui.markdown(
				"1. **e-Okul Kurum İşlemleri** → **Öğrenci İşlemleri** → **Raporlar** ekranını açın.\n"
				"2. Rapor listesinden **\"Şube Doğum Tarihleri ve Yaş\"** (veya *Şube Öğrenci Doğum Tarihleri Listesi*) raporunu seçin.\n"
				"3. Tüm sınıf/şubeleri kapsayacak şekilde açıp üstteki dışa aktarma simgesinden **PDF (`.pdf`)** veya **Excel Yalnızca Veri (`.xlsx` / `.xls`)** olarak kaydedin.\n"
				"4. İndirdiğiniz dosyayı aşağıdaki kutuya yükleyin; sistem şubeleri, öğretmenleri, numaraları, cinsiyet ve doğum tarihlerini otomatik kuracaktır."
			)

		up_c1, up_c2 = ui.columns([2.25, 1.05], vertical_alignment="bottom")
		with up_c1:
			eokul_up = ui.file_uploader(
				"📤 e-Okul Öğrenci Sınıf ve Doğum Tarihleri PDF / Excel Dosyası (.pdf, .xlsx, .xls)",
				type=["pdf", "xlsx", "xls"],
				key="ob_eokul_pdf_uploader",
			)
		with up_c2:
			ui.download_button(
				"📄 Örnek e-Okul Şablonu (.xlsx)",
				data=lambda: ctx_hooks["make_eokul_dogum_ve_yas_template"](),
				file_name="e_okul_sube_dogum_ve_yas_sablonu.xlsx",
				mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
				type="secondary",
				use_container_width=True,
				key="ob_dl_eokul_template_xlsx",
			)

		if eokul_up is not None:
			raw_eokul_bytes = eokul_up.getvalue()
			parsed_eokul: list[dict[str, Any]] = []
			parse_err_txt = ""
			try:
				parsed_eokul = ctx_hooks["parse_eokul_dob_and_age_data"](raw_eokul_bytes, eokul_up.name)
			except Exception as exc_eo:
				parse_err_txt = str(exc_eo)

			tot_eo_stu = sum(len(c.get("students") or []) for c in parsed_eokul)
			tot_eo_tch = sum(1 for c in parsed_eokul if c.get("teacher_name"))

			if parsed_eokul and tot_eo_stu > 0:
				ui.success(
					f"✅ **`{eokul_up.name}`** ayrıştırıldı: **{len(parsed_eokul)} Şube**, "
					f"**{tot_eo_tch} Sınıf Öğretmeni** ve **{tot_eo_stu} Öğrenci** (doğum tarihleriyle birlikte) hazır!"
				)
				for idx_c, c_obj in enumerate(parsed_eokul[:12]):
					with ui.expander(
						f"🏫 {c_obj['class_name']} · 👩‍🏫 {c_obj.get('teacher_name') or '—'} ({len(c_obj['students'])} Öğrenci)",
						expanded=(idx_c == 0),
					):
						if c_obj["students"]:
							ui.dataframe(
								pd.DataFrame([
									{
										"Okul No": s.get("student_no"),
										"Adı Soyadı": s.get("full_name"),
										"Cinsiyet": s.get("sex"),
										"Doğum Tarihi": s.get("birth_date"),
									}
									for s in c_obj["students"]
								]),
								hide_index=True,
								use_container_width=True,
								height=185,
							)
				if len(parsed_eokul) > 12:
					ui.caption(f"… ve {len(parsed_eokul) - 12} şube daha içe aktarılmaya hazır.")

				if ui.button(
					f"🚀 {len(parsed_eokul)} Şubeyi ve {tot_eo_stu} Öğrenciyi Şimdi Sisteme Aktar",
					type="primary",
					use_container_width=True,
					key="ob_btn_commit_eokul_pdf",
				):
					c_add, s_add, s_upd = ctx_hooks["import_eokul_classes_and_students"](parsed_eokul)
					ctx_hooks["clear_all_data_caches"]()
					ui.session_state["_ob_step_flash"] = (
						f"🎉 e-Okul aktarımı tamamlandı! {c_add} şube açıldı, {s_add} yeni öğrenci eklendi"
						+ (f", {s_upd} öğrenci güncellendi." if s_upd else ".")
					)
					ui.rerun(scope="fragment")
			else:
				if parse_err_txt:
					ui.warning(f"⚠️ Standart e-Okul doğum tarihi şablonu olarak okunamadı: {parse_err_txt}")
				else:
					ui.warning("⚠️ Yüklenen dosyada standart e-Okul 'Şube Doğum Tarihleri ve Yaş' tablosu tespit edilemedi.")

				if ai_on and ai_key:
					ui.info(
						"🤖 **Yapay Zekâ Kurtarıcı Hazır!** Yüklediğiniz PDF farklı bir e-Okul raporu veya taranmış liste ise "
						"aşağıdaki düğmeyle Gemini Yapay Zekâ'ya okutup sınıfları ve öğrencileri otomatik çıkarabilirsiniz:"
					)
					if ui.button(
						f"🤖 `{eokul_up.name}` Belgesini Yapay Zekâ ile Çözümle ve Önizle",
						type="primary",
						use_container_width=True,
						key="ob_btn_ai_rescue_eokul_pdf",
					):
						with ui.spinner("Gemini Yapay Zekâ PDF içindeki sınıf ve öğrenci listesini çözümlüyor..."):
							ok_ar, ar_res, used_ar = gai.parse_classes_and_students_with_gemini(
								api_key=ai_key,
								model=ai_model,
								instruction_text="Ekli e-Okul veya öğrenci listesi belgesindeki tüm sınıfları, sınıf öğretmenlerini, öğrenci ad-soyad, okul no, cinsiyet ve doğum tarihlerini eksiksiz çıkar.",
								file_bytes=raw_eokul_bytes,
								file_name=eokul_up.name,
								existing_classes=[str(r["Sinif_Adi"]) for _, r in cls_df.iterrows()],
								school_name=school_nm,
							)
						if ok_ar:
							ui.session_state["ob_ai_cls_preview"] = {"res": ar_res, "model": used_ar}
							ui.rerun(scope="fragment")
						else:
							ui.error(f"Yapay zekâ belge okuma hatası: {ar_res.get('error')}")
				else:
					ui.caption("💡 İpucu: 2. Adımdan Yapay Zekâ API anahtarını etkinleştirirseniz standart dışı PDF ve fotoğraf listelerini de yapay zekâ ile okutabilirsiniz.")

	# ------------------------------------------------------------------
	# SEKME 2: YAPAY ZEKÂ İLE SINIF & ÖĞRENCİ KURULUM ASİSTANI
	# ------------------------------------------------------------------
	with tab_ai:
		if not (ai_on and ai_key):
			ui.warning(
				"🤖 Yapay Zekâ Sınıf Asistanını kullanmak için önce **2. Adım (Yapay Zekâ API)** bölümünden "
				"ücretsiz Gemini API anahtarınızı etkinleştirin."
			)
			if ui.button("🔑 2. Adıma Git ve Yapay Zekâyı Etkinleştir", type="primary", key="ob_btn_goto_s2_from_s4"):
				_set_step(2)
				ui.rerun(scope="fragment")
		else:
			_, det_tier_lbl, _ = infer_school_tier_from_name(school_nm)
			ui.caption(
				"Doğal Türkçe ile sınıf yapınızı tarif edin (örn. *'1'den 4'e kadar A, B, C şubeleri ve 2 anasınıfı oluştur'*) "
				"veya elinizdeki herhangi bir PDF, Excel, Word ya da fotoğraf listesini yükleyin."
			)
			ai_c1, ai_c2 = ui.columns([2.0, 1.15], vertical_alignment="bottom")
			with ai_c1:
				ai_cls_prompt = ui.text_input(
					"💬 Yapay Zekâya Sınıf / Şube Kurulum Talimatı",
					placeholder="Örn: 1'den 4'e kadar A, B, C şubeleri ve Anasınıfı-A aç (veya boş bırakıp okul adına göre önerdirin)",
					key="ob_inp_ai_cls_prompt",
				)
			with ai_c2:
				if ui.button(
					"⚡ Okul Adına Göre Otomatik Şube Öner",
					type="secondary",
					use_container_width=True,
					key="ob_btn_ai_suggest_from_school",
					help=f"'{school_nm or 'Okulunuz'}' adına göre uygun sınıf/şube kademelerini yapay zekâya hazırlatır.",
				):
					auto_inst = (
						f"Okul adı '{school_nm}'. {det_tier_lbl + ' kademesine uygun olarak her sınıf seviyesinden A, B, C şubelerini (ilkokulsa Anasınıfı-A dahil) oluştur.' if det_tier_lbl else 'Okul kademesine uygun standart A, B, C şubelerini öner.'}"
					)
					with ui.spinner("Gemini okul kademenize uygun şube yapısını hazırlıyor..."):
						ok_as, as_res, used_as = gai.parse_classes_and_students_with_gemini(
							api_key=ai_key,
							model=ai_model,
							instruction_text=auto_inst,
							existing_classes=[str(r["Sinif_Adi"]) for _, r in cls_df.iterrows()],
							school_name=school_nm,
						)
					if ok_as:
						ui.session_state["ob_ai_cls_preview"] = {"res": as_res, "model": used_as}
						ui.rerun(scope="fragment")
					else:
						ui.error(f"Gemini öneri hatası: {as_res.get('error')}")

			ai_any_file = ui.file_uploader(
				"📎 İsteğe Bağlı Sınıf / Öğrenci Listesi Belgesi (PDF, Fotoğraf, Excel, Word, CSV)",
				type=["pdf", "png", "jpg", "jpeg", "webp", "xlsx", "xls", "csv", "docx"],
				key="ob_ai_any_cls_uploader",
			)
			if ui.button(
				"✨ Yapay Zekâ ile Sınıfları / Öğrencileri Hazırla (Önizleme)",
				type="primary",
				use_container_width=True,
				key="ob_btn_ai_parse_classes",
			):
				if not (ai_cls_prompt or "").strip() and ai_any_file is None and _tr_lower(school_nm) in DEFAULT_SCHOOL_PLACEHOLDERS:
					ui.warning("Lütfen bir talimat yazın, belge yükleyin veya 1. adımda okul adınızı belirtin.")
				else:
					fb_a = ai_any_file.getvalue() if ai_any_file is not None else None
					fn_a = ai_any_file.name if ai_any_file is not None else ""
					with ui.spinner("Gemini sınıf ve öğrenci yapısını çözümlüyor..."):
						ok_ap, ap_res, used_ap = gai.parse_classes_and_students_with_gemini(
							api_key=ai_key,
							model=ai_model,
							instruction_text=ai_cls_prompt,
							file_bytes=fb_a,
							file_name=fn_a,
							existing_classes=[str(r["Sinif_Adi"]) for _, r in cls_df.iterrows()],
							school_name=school_nm,
						)
					if ok_ap:
						ui.session_state["ob_ai_cls_preview"] = {"res": ap_res, "model": used_ap}
						ui.rerun(scope="fragment")
					else:
						ui.error(f"Gemini ayrıştırma hatası: {ap_res.get('error')}")

	# Ortak Yapay Zekâ Önizleme & Düzenlenebilir Onay Paneli (Hem e-Okul AI Kurtarıcı hem Sekme 2 için)
	ai_prev = ui.session_state.get("ob_ai_cls_preview")
	if isinstance(ai_prev, dict):
		with ui.container(border=True):
			res_d = ai_prev.get("res") or {}
			p_cls = res_d.get("classes") or []
			p_stu = res_d.get("students") or []
			ui.info(f"🤖 **Yapay Zekâ Önizlemesi ({ai_prev.get('model', '')}):** {res_d.get('summary', '')}")

			ed_cls_df = pd.DataFrame()
			ed_stu_df = pd.DataFrame()
			if p_cls:
				ui.markdown("###### 🏫 Oluşturulacak Sınıflar (Kaydetmeden önce hücreleri düzenleyebilirsiniz)")
				ed_cls_df = ui.data_editor(
					pd.DataFrame(p_cls).rename(columns={"name": "Sınıf / Şube", "teacher_name": "Sınıf Öğretmeni"}),
					num_rows="dynamic",
					use_container_width=True,
					key="ob_ai_cls_data_editor",
				)
			if p_stu:
				ui.markdown(f"###### 👥 Tespit Edilen Öğrenciler ({len(p_stu)} Kişi)")
				ed_stu_df = ui.data_editor(
					pd.DataFrame(p_stu).rename(columns={
						"full_name": "Adı Soyadı",
						"class_name": "Sınıf",
						"student_no": "Okul No",
						"sex": "Cinsiyet",
						"birth_date": "Doğum Tarihi",
					}),
					num_rows="dynamic",
					use_container_width=True,
					key="ob_ai_stu_data_editor",
				)

			cm_b1, cm_b2 = ui.columns([1.8, 1.0])
			with cm_b1:
				if ui.button(
					f"✅ Onayla ve Sisteme Kaydet ({len(ed_cls_df)} Sınıf" + (f", {len(ed_stu_df)} Öğrenci)" if not ed_stu_df.empty else ")"),
					type="primary",
					use_container_width=True,
					key="ob_btn_commit_ai_preview",
				):
					c_rows = ed_cls_df.to_dict("records") if not ed_cls_df.empty else []
					s_rows = ed_stu_df.to_dict("records") if not ed_stu_df.empty else []
					c_added, s_added = _commit_ai_parsed_classes_and_students(ctx_hooks, c_rows, s_rows)
					ui.session_state.pop("ob_ai_cls_preview", None)
					ui.session_state["_ob_step_flash"] = (
						f"🎉 Yapay zekâ ile {c_added} yeni sınıf"
						+ (f" ve {s_added} öğrenci" if s_added else "")
						+ " başarıyla oluşturuldu!"
					)
					ui.rerun(scope="fragment")
			with cm_b2:
				if ui.button("✖ Önizlemeyi Kapat", type="secondary", use_container_width=True, key="ob_btn_clear_ai_preview"):
					ui.session_state.pop("ob_ai_cls_preview", None)
					ui.rerun(scope="fragment")

	# ------------------------------------------------------------------
	# SEKME 3: ÇEVRİMDIŞI HAZIR KADEME ŞABLONU VE MANUEL EKLEME
	# ------------------------------------------------------------------
	with tab_tpl:
		all_tpls = ctx_hooks["get_all_class_templates"]() or {}
		tpl_names = list(all_tpls.keys())
		_, _, tpl_hint = infer_school_tier_from_name(school_nm)
		def_tpl_idx = 0
		if tpl_hint:
			for idx_t, t_nm in enumerate(tpl_names):
				if _tr_ascii(tpl_hint) in _tr_ascii(t_nm):
					def_tpl_idx = idx_t
					break

		t_col1, t_col2 = ui.columns(2, gap="medium")
		with t_col1:
			with ui.container(border=True):
				ui.markdown("##### 📦 Hazır Okul Kademesi Şablonu")
				if tpl_names:
					picked_tpl = ui.selectbox("Okul Türü Şablonu", tpl_names, index=def_tpl_idx, key="ob_sel_cls_template")
					tpl_list = all_tpls.get(picked_tpl, [])
					if tpl_list:
						ui.caption("Şubeler: " + ", ".join(tpl_list[:18]) + (" …" if len(tpl_list) > 18 else ""))
					if ui.button("➕ Şablon Sınıflarını Ekle", type="primary", use_container_width=True, key="ob_btn_apply_cls_tpl"):
						added_cnt, _ = ctx_hooks["apply_class_template"](tpl_list, clear_empty=False)
						ctx_hooks["clear_all_data_caches"]()
						ui.session_state["_ob_step_flash"] = f"✅ `{picked_tpl}` şablonundan {added_cnt} yeni sınıf oluşturuldu."
						ui.rerun(scope="fragment")
		with t_col2:
			with ui.container(border=True):
				ui.markdown("##### ✍️ Manuel Hızlı Sınıf / Şube Aç")
				man_cls = ui.text_input(
					"Sınıf Adları (virgülle çoklu yazabilirsiniz)",
					placeholder="Örn: 1-A, 1-B, 2-A, 2-B, Anasınıfı",
					key="ob_inp_manual_classes",
				)
				man_tch = ui.text_input(
					"Sınıf Öğretmeni (Opsiyonel)",
					placeholder="Tek sınıf ekliyorsanız öğretmen adı",
					key="ob_inp_manual_teacher",
				)
				if ui.button("➕ Sınıfları Oluştur", type="secondary", use_container_width=True, key="ob_btn_add_manual_cls"):
					parts = [p.strip() for p in (man_cls or "").split(",") if p.strip() and p.strip() != "Sivil / Diğer"]
					if parts:
						with ctx_hooks["connect_db"]() as conn:
							for p in parts:
								conn.execute(
									"INSERT OR IGNORE INTO classes(name, teacher_name) VALUES (?, ?)",
									(p, (man_tch or "").strip() or None),
								)
						ctx_hooks["clear_all_data_caches"]()
						ui.session_state["_ob_step_flash"] = f"✅ {len(parts)} sınıf eklendi."
						ui.rerun(scope="fragment")
					else:
						ui.warning("Lütfen en az bir sınıf adı yazın.")

	# Mevcut Kayıtlı Sınıflar & Kurulum Özeti Alt Kartı
	with ui.container(border=True):
		sum_c1, sum_c2 = ui.columns([1.5, 1.5], vertical_alignment="center")
		with sum_c1:
			ui.markdown(
				f"##### 📊 Şu Anda Kayıtlı Kadro: **{len(cls_df)} Şube** · **{total_students_db} Öğrenci**"
			)
			if not cls_df.empty:
				preview_chips = ", ".join(
					f"{r['Sinif_Adi']} ({r['Ogrenci_Sayisi']})" for _, r in cls_df.head(14).iterrows()
				)
				if len(cls_df) > 14:
					preview_chips += f" … (+{len(cls_df) - 14} şube)"
				ui.caption(f"🏫 Açılan Şubeler: {preview_chips}")
			else:
				ui.caption("Henüz sınıf eklenmedi. İsterseniz e-Okul PDF'sini daha sonra **⚙️ Ayarlar → 💾 Veri & Sistem** içinden de yükleyebilirsiniz.")
		with sum_c2:
			dont_show_again = ui.checkbox(
				"Kurulum sihirbazını başlangıçta bir daha otomatik gösterme",
				value=True,
				key="ob_chk_mark_completed_final",
			)

	f_c1, f_c2 = ui.columns([1.0, 2.2])
	with f_c1:
		if ui.button("◀ 3. Adıma Dön (Dönem)", type="secondary", use_container_width=True, key="ob_btn_back_s4"):
			_set_step(3)
			ui.rerun(scope="fragment")
	with f_c2:
		if ui.button(
			"🎉 Kurulumu Tamamla ve Revir Defteri'ni Kullanmaya Başla",
			type="primary",
			use_container_width=True,
			key="ob_btn_finish_onboarding",
		):
			ctx_hooks["save_app_settings"]({
				"onboarding_completed": "1" if dont_show_again else "0",
				"onboarding_dismissed": "1" if dont_show_again else "0",
				"onboarding_completed_at": datetime.now().isoformat(timespec="seconds"),
			})
			ctx_hooks["clear_all_data_caches"]()
			ui.session_state["_onboarding_auto_shown_session"] = True
			ui.session_state["_onboarding_wizard_active"] = False
			ui.session_state["_onboarding_flash_banner"] = (
				f"🎉 Hoş geldiniz! Kurulum ayarlarınız hazır ({len(cls_df)} şube, {total_students_db} öğrenci). "
				"İstediğiniz zaman ⚙️ Ayarlar menüsünden sihirbazı tekrar açabilirsiniz."
			)
			ui.close_dialog(all_dialogs=True)
			ui.rerun()


def render_onboarding_wizard_body(ctx_hooks: dict[str, Any]) -> None:
	"""@ui.dialog içerisinden çağrılan ana İlk Kurulum Sihirbazı gövdesi."""
	ui.session_state["_onboarding_wizard_active"] = True
	ui.session_state["_onboarding_auto_shown_session"] = True

	_emit_wizard_styles()

	cfg = ctx_hooks["get_app_settings"]()
	status = get_onboarding_status(ctx_hooks)
	cur_step = int(ui.session_state.get("ob_wizard_step") or 1)
	cur_step = max(1, min(4, cur_step))
	ui.session_state["ob_wizard_step"] = cur_step

	step_pct = int(cur_step * 25)
	school_badge = html.escape(status["school_name"] if status["inst_ready"] else "Kurum Bekleniyor")
	ai_badge_cls = "revir-ob-pill ai" if status["ai_ready"] else "revir-ob-pill"
	ai_badge_txt = "🤖 Yapay Zekâ Aktif" if status["ai_ready"] else "⚪ Yapay Zekâ Opsiyonel"
	ay_badge_txt = html.escape(status["active_year_name"])
	cls_badge_cls = "revir-ob-pill ok" if status["classes_ready"] else "revir-ob-pill"
	cls_badge_txt = f"🏫 {status['classes_count']} Şube · {status['students_count']} Öğrenci"

	ui.markdown(
		f"""<div class="revir-ob-hero">
			<div class="revir-ob-hero-title">👋 Okul Revir Defteri Hızlı Kurulum Sihirbazına Hoş Geldiniz</div>
			<p class="revir-ob-hero-sub">
				Programı hemen kullanmaya başlamak için <b>Kurum &amp; İl/İlçe</b>, <b>Yapay Zekâ API</b>,
				<b>Dönem Takvimi</b> ve <b>e-Okul Sınıf/Öğrenci</b> ayarlarınızı tek ekrandan tamamlayın veya mevcut yedeğinizi yükleyin.
			</p>
			<div class="revir-ob-prog-track"><div class="revir-ob-prog-fill" style="width:{step_pct}%;"></div></div>
			<div>
				<span class="revir-ob-pill {'ok' if status['inst_ready'] else ''}">🏛️ {school_badge}</span>
				<span class="{ai_badge_cls}">{ai_badge_txt}</span>
				<span class="revir-ob-pill {'ok' if status['period_ready'] else ''}">📅 Dönem: {ay_badge_txt}</span>
				<span class="{cls_badge_cls}">{cls_badge_txt}</span>
			</div>
		</div>""",
		unsafe_allow_html=True,
	)

	# Üst Yedekten Kur Kısayolu
	_render_backup_restore_panel(ctx_hooks, cfg)

	# Tıklanabilir 4 Adımlı Gezinme Çubuğu
	step_cols = ui.columns(4, gap="small")
	step_done_flags = {
		1: status["inst_ready"],
		2: status["ai_ready"],
		3: status["period_ready"],
		4: status["classes_ready"],
	}
	for idx, (s_num, s_ico, s_title, _s_sub) in enumerate(WIZARD_STEPS):
		with step_cols[idx]:
			prefix = "✅" if (step_done_flags.get(s_num) and cur_step != s_num) else s_ico
			btn_lbl = f"{prefix} {s_num}. {s_title}"
			if ui.button(
				btn_lbl,
				type="primary" if cur_step == s_num else "secondary",
				use_container_width=True,
				key=f"ob_step_tab_btn_{s_num}",
			):
				_set_step(s_num)
				ui.rerun(scope="fragment")

	flash_msg = ui.session_state.pop("_ob_step_flash", None)
	if flash_msg:
		ui.success(flash_msg)

	if cur_step == 1:
		_render_step_1_institution_and_location(ctx_hooks, cfg)
	elif cur_step == 2:
		_render_step_2_gemini_ai_setup(ctx_hooks, cfg)
	elif cur_step == 3:
		_render_step_3_academic_period(ctx_hooks, cfg)
	else:
		_render_step_4_classes_and_eokul(ctx_hooks, cfg)
