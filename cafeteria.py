"""
Revir Defteri - Yemekhane Yönetimi Modülü (cafeteria.py)

Özellikler:
1. Yemekler Bankası & Malzeme / Kalori / Türk Gıda Kodeksi 14 Alerjen Motoru
2. İş Günü & Resmi Tatil Takvimine Bağlı Öğün Bazlı Aylık/Haftalık Menü Planlayıcı
3. İmzalı Resmi A4 (Word .docx & Yazdırılabilir HTML/PDF) Menü Çıktısı + Diyabet Menüsü Senkronizasyonu
4. Gelen Ürünler, Fatura / İrsaliye, Birim & Aylık / Toplam Gider Muhasebesi
5. Yemek Yiyen Abone Takibi, İş Günü × Öğün Ücreti Tahakkuku, Getiren İsimli Tahsilat & Okul Kasa Teslimi
"""
from __future__ import annotations

import base64
import calendar
import csv
import html
import io
import json
import re
import sqlite3
from datetime import date, datetime, timedelta
from pathlib import Path
from typing import Any, Callable

import pandas as pd

import food_library_service as fls
import gemini_assistant as gai
import insulin_diabetes as idm
import revir_ui as ui


# ==============================================================================
# 1. SABİTLER & STANDART ETİKETLER
# ==============================================================================

TR_MONTH_NAMES: dict[int, str] = {
	1: "Ocak", 2: "Şubat", 3: "Mart", 4: "Nisan",
	5: "Mayıs", 6: "Haziran", 7: "Temmuz", 8: "Ağustos",
	9: "Eylül", 10: "Ekim", 11: "Kasım", 12: "Aralık",
}

TR_WEEKDAYS_SHORT: dict[int, str] = {
	0: "Pazartesi", 1: "Salı", 2: "Çarşamba", 3: "Perşembe",
	4: "Cuma", 5: "Cumartesi", 6: "Pazar",
}

TR_WEEKDAYS_ABBR: dict[int, str] = {
	0: "Pzt", 1: "Sal", 2: "Çar", 3: "Per",
	4: "Cum", 5: "Cmt", 6: "Paz",
}

MEAL_SLOTS: list[str] = [
	"Sabah Kahvaltısı",
	"Kuşluk Ara Öğünü",
	"Brunch",
	"Öğle Yemeği",
	"İkindi Ara Öğünü",
	"Akşam Yemeği",
	"Gece Ara Öğünü",
]

RAMAZAN_EXTRA_SLOTS: list[str] = ["İftar", "Sahur"]
ALL_MEAL_SLOTS: list[str] = MEAL_SLOTS + RAMAZAN_EXTRA_SLOTS

DIABETES_MEAL_TYPE_OPTIONS: list[str] = [
	"Kahvaltı",
	"Öğle Yemeği",
	"İkindi / Ara Öğün",
	"Akşam Yemeği",
	"Sahur / Gece",
]

MEB_CALORIE_BAND_PRESETS: dict[str, tuple[float, float]] = {
	"Serbest (Hedef Bandı Yok)": (0.0, 0.0),
	"Anaokulu / Kreş (350–480 kcal)": (350.0, 480.0),
	"İlkokul (520–680 kcal)": (520.0, 680.0),
	"Ortaokul (620–780 kcal)": (620.0, 780.0),
	"Lise / Pansiyon (720–920 kcal)": (720.0, 920.0),
}

A4_MEAL_PAGE_MODES: dict[str, str] = {
	"combined": "📄 Tüm Öğünler Yan Yana Tek Sayfada (Birleşik)",
	"per_meal_page": "📑 Her Öğüne Ait Ayrı A4 Sayfası (Öğün Başına Tam Sayfa)",
	"auto_2_per_page": "📐 Akıllı Sığdırma (Sayfa Başına En Fazla 2 Öğün)",
}

A4_ORIENTATION_MODES: dict[str, str] = {
	"auto": "Otomatik (Tek Öğün Dikey · Çoklu/Izgara Yatay)",
	"portrait": "Dikey A4 (210×297 mm)",
	"landscape": "Yatay A4 (297×210 mm)",
}

A4_WEEK_LIST_MODES: dict[str, str] = {
	"flat": "⬇️ Düz Yukarıdan Aşağıya İnen Liste",
	"grouped_weeks": "🗂️ Hafta Hafta Ayrılmış Listeler",
	"page_per_week": "📄 Her Hafta Ayrı A4 Sayfasında",
}

DISH_CATEGORIES: list[str] = [
	"Çorba",
	"Ana Yemek",
	"Pilav / Makarna / Börek",
	"Salata / Meze / Yoğurt",
	"Kahvaltılık",
	"Tatlı / Meyve",
	"İçecek",
	"Ekmek / Diğer",
]

INGREDIENT_UNITS: list[str] = [
	"g", "ml", "adet", "yemek kaşığı", "çay kaşığı", "su bardağı", "porsiyon",
]

PURCHASE_CATEGORIES: list[str] = [
	"Sebze & Meyve",
	"Et / Tavuk / Balık",
	"Süt & Kahvaltılık",
	"Bakliyat & Kuru Gıda",
	"Yağ & Baharat",
	"Unlu Mamul & Ekmek",
	"İçecek",
	"Temizlik & Mutfak Sarf",
	"Diğer",
]

PURCHASE_UNITS: list[str] = [
	"kg", "g", "litre", "ml", "adet", "koli", "paket", "bağ", "teneke", "çuval", "toplu",
]

_PURCHASE_UNIT_MAP: dict[str, str] = {
	"kg": "kg",
	"kilo": "kg",
	"kilogram": "kg",
	"g": "g",
	"gr": "g",
	"gram": "g",
	"l": "litre",
	"lt": "litre",
	"litre": "litre",
	"ml": "ml",
	"adet": "adet",
	"ad": "adet",
	"koli": "koli",
	"paket": "paket",
	"pkt": "paket",
	"bag": "bağ",
	"bağ": "bağ",
	"demet": "bağ",
	"teneke": "teneke",
	"cuval": "çuval",
	"çuval": "çuval",
	"toplu": "toplu",
}


def _normalize_purchase_unit(raw_u: Any) -> str:
	u_s = _tr_fold(str(raw_u or "").strip())
	return _PURCHASE_UNIT_MAP.get(u_s, str(raw_u or "").strip().lower() or "kg")


def infer_purchase_category(item_name: str, fallback: str = "Diğer") -> str:
	"""Ürün/malzeme adından Türkçe kategori grubunu (Sebze & Meyve, Et/Tavuk, Yağ & Baharat vb.) otomatik tahmin eder."""
	nf = _tr_fold(item_name)
	if not nf:
		return fallback if fallback in PURCHASE_CATEGORIES else "Diğer"

	# Bileşik ve istisnai ifadeler önce kontrol edilir (ör. 'sarımsak tozu', 'domates salçası', 'meyve suyu')
	compound_rules: list[tuple[tuple[str, ...], str]] = [
		(("meyve suyu", "nektar", "bardak su", "madensuyu", "maden suyu", "icme suyu", "gazoz", "icecek"), "İçecek"),
		(("salca", "salca", "ketcap", "mayonez", "sirke", "soya sos", "nar eksi", "aci sos", "sarimsak tozu", "zerdecal", "sumak", "susam", "baharat", "kimyon", "karabiber", "pul biber", "kekik", "nane kurusu", "zeytinyag", "aycicek yag", "sivi yag", "tuz"), "Yağ & Baharat"),
		(("tavuk", "baget", "bonfile", "pirzola", "gogus", "kulbasti", "sotelik", "kiyma", "kusbasi", "kirmizi et", "dana", "kuzu", "sucuk", "koftelik", "kavurma", "salam", "sosis", "balik", "hamsi", "alabalik"), "Et / Tavuk / Balık"),
		(("suzme yogurt", "cebel suzme", "yogurt", "sut", "tereyag", "teremyag", "kasar", "peynir", "lor", "krema", "kaymak", "yumurta", "zeytin", "recel", "bal", "tahin", "pekmez"), "Süt & Kahvaltılık"),
		(("tarhana", "vanilin", "kabartma", "kakao", "pirinc", "bulgur", "makarna", "sehriye", "mercimek", "nohut", "fasulye", "barbunya", "konserve", "garnitur", "donuk misir", "kozlenmis", "seker", "findik", "ceviz", "badem", "kuru uzum", "un "), "Bakliyat & Kuru Gıda"),
		(("ekmek", "yufka", "simit", "pogaca", "borek", "lavas", "galeta"), "Unlu Mamul & Ekmek"),
		(("deterjan", "camasir", "bulasik", "pecete", "havlu kagit", "cop poset", "strech", "folyo", "eldiven", "sabun", "temizlik"), "Temizlik & Mutfak Sarf"),
		(("patates", "donuk patates", "sogan", "sarimsak", "domates", "salatalik", "biber", "kapya", "patlican", "kabak", "havuc", "ispanak", "marul", "lahana", "karnabahar", "brokoli", "maydanoz", "nane", "yesillik", "roka", "dereotu", "limon", "elma", "muz", "armut", "mandalina", "portakal", "karpuz", "kavun", "cilek", "kiraz", "erik", "uzum", "ayva", "nar", "bezelye"), "Sebze & Meyve"),
	]
	padded = f" {nf} "
	for keys, cat in compound_rules:
		for kw in keys:
			if kw == "un ":
				if padded.startswith(" un ") or " un " in padded or nf == "un" or nf.endswith(" un") or "(un" in nf or "/un" in nf or "/ un" in nf:
					return cat
			elif kw in nf:
				return cat
	# Tekil 'et' kelimesi (sadece tam kelime olarak)
	if re.search(r"\bet\b", nf):
		return "Et / Tavuk / Balık"
	if nf in {"un", "un (10kg)"} or nf.startswith("un ("):
		return "Bakliyat & Kuru Gıda"
	return fallback if fallback in PURCHASE_CATEGORIES else "Diğer"


def infer_canonical_product_and_pack(
	item_name: str,
	quantity: float,
	unit_type: str,
) -> tuple[str, float, str]:
	"""
	Ürün adını standart ana gıda/ihale grubuna eşler ve adındaki ambalaj ölçüsünden (5 Lt, 10kg, 500gr vb.)
	net tüketim miktarı + birimi hesaplar.
	"""
	raw_nm = str(item_name or "").strip()
	nf = _tr_fold(raw_nm)
	qty_v = max(0.0, _safe_float(quantity, 0.0))
	u_norm = _normalize_purchase_unit(unit_type)

	# 1. Standart Ana Gıda / İhale Kalemi Eşleştirmesi
	canonical = ""
	canon_rules: list[tuple[tuple[str, ...], str]] = [
		(("kirmizi et", "kusbasi", "kiyma", "dana", "kuzu"), "Kırmızı Et (Kıyma / Kuşbaşı)"),
		(("toros bonfile", "tavuk", "baget", "kulbasti", "sotelik", "pirzola", "gogus"), "Beyaz Et (Tavuk)"),
		(("sucuk", "koftelik"), "Şarküteri / Sucuk"),
		(("aycicek", "sivi yag"), "Sıvı Yağ (Ayçiçek)"),
		(("zeytinyag",), "Zeytinyağı"),
		(("tereyag",), "Tereyağı"),
		(("teremyag",), "Margarin (Teremyağ)"),
		(("yogurt", "cebel suzme", "suzme"), "Yoğurt & Süzme Yoğurt"),
		(("sut",), "Süt"),
		(("kasar", "peynir", "lor"), "Peynir & Kaşar"),
		(("yumurta",), "Yumurta"),
		(("pirinc",), "Pirinç"),
		(("bulgur",), "Bulgur"),
		(("makarna", "sehriye"), "Makarna & Şehriye"),
		(("mercimek",), "Kırmızı Mercimek"),
		(("salca",), "Domates & Biber Salçası"),
		(("seker",), "Şeker"),
		(("ekmek",), "Ekmek"),
		(("yufka",), "Yufka"),
		(("donuk patates",), "Donuk Patates"),
		(("patates",), "Patates (Taze)"),
		(("sogan",), "Soğan"),
		(("domates",), "Domates"),
		(("kapya", "dolma biber", "yesil biber"), "Biber Çeşitleri"),
		(("salatalik",), "Salatalık"),
		(("havuc",), "Havuç"),
		(("patlican",), "Patlıcan"),
		(("kabak",), "Kabak"),
		(("marul",), "Marul"),
		(("mor lahana", "lahana"), "Lahana / Mor Lahana"),
		(("maydanoz",), "Maydanoz"),
		(("limon",), "Limon"),
		(("muz",), "Muz"),
		(("elma",), "Elma"),
		(("mandalina",), "Mandalina"),
		(("portakal",), "Portakal"),
		(("armut",), "Armut"),
		(("karpuz",), "Karpuz"),
		(("bardak su",), "Bardak Su"),
		(("meyve suyu",), "Meyve Suyu"),
	]
	# "Süt Mısır" / "Közlenmiş Biber" istisnalarını önden ayır
	if "donuk misir" in nf:
		canonical = "Donuk Mısır"
	elif "kozlenmis" in nf:
		canonical = "Közlenmiş Biber"
	elif "sarimsak tozu" in nf:
		canonical = "Sarımsak Tozu"
	elif "biber" in nf and "salca" not in nf and "kozlenmis" not in nf:
		canonical = "Biber Çeşitleri"
	else:
		for keys, label in canon_rules:
			if any(k in nf for k in keys):
				canonical = label
				break
	if not canonical:
		if re.search(r"\bet\b", nf):
			canonical = "Kırmızı Et (Kıyma / Kuşbaşı)"
		elif re.search(r"\bun\b", nf):
			canonical = "Un"
		else:
			# Ambalaj bilgisini temizleyerek sade ürün adı üret
			cleaned = re.sub(r"\(\s*\d+(?:[.,]\d+)?\s*(?:kg|gr|g|lt|litre|l|ml|'lü|'lu|'li)\s*\)", "", raw_nm, flags=re.I)
			cleaned = re.sub(r"\b\d+(?:[.,]\d+)?\s*(?:kg|gr|g|lt|litre|l|ml)\b", "", cleaned, flags=re.I)
			canonical = re.sub(r"\s+", " ", cleaned).strip(" /-,") or raw_nm

	# 2. Ambalaj / Net Ölçü Çıkarımı
	if u_norm == "kg":
		return canonical, round(qty_v, 3), "kg"
	if u_norm == "g":
		return canonical, round(qty_v / 1000.0, 3), "kg"
	if u_norm == "litre":
		return canonical, round(qty_v, 3), "litre"
	if u_norm == "ml":
		return canonical, round(qty_v / 1000.0, 3), "litre"

	# Adet/Koli/Paket içinde açık ağırlık veya hacim varsa (örn. '5 Lt', '10kg', '500gr', '1lt', '2.5kg', '200ml')
	m_pack = re.search(r"(\d+(?:[.,]\d+)?)\s*(kg|kilo|gr|g|litre|lt|ml|l)\b", nf)
	if m_pack:
		val = _safe_float(m_pack.group(1), 0.0)
		pu = m_pack.group(2)
		if val > 0:
			if pu in ("kg", "kilo"):
				return canonical, round(qty_v * val, 3), "kg"
			if pu in ("gr", "g"):
				return canonical, round((qty_v * val) / 1000.0, 3), "kg"
			if pu in ("litre", "lt", "l"):
				return canonical, round(qty_v * val, 3), "litre"
			if pu == "ml":
				return canonical, round((qty_v * val) / 1000.0, 3), "litre"

	# Çoklu koli/paket sayısı (ör. "Süt (24'lü)", "15'li Vanilin")
	m_multi = re.search(r"(\d+)\s*['’]?\s*(?:li|lu|lü)\b", nf)
	if m_multi and u_norm in ("koli", "paket", "adet"):
		cnt_p = int(m_multi.group(1))
		if cnt_p > 1 and "sut" in nf and u_norm == "koli":
			return canonical, round(qty_v * cnt_p, 3), "adet"

	return canonical, round(qty_v, 3), u_norm

DINER_ROLE_TYPES: list[str] = [
	"Öğrenci",
	"Öğretmen",
	"Personel",
	"Burslu / Ücretsiz",
	"Misafir",
	"Veli",
	"Yönetici / İdare",
	"Memur",
	"Sözleşmeli / İŞKUR / Hizmetli",
	"Stajyer",
]

CAFETERIA_FEE_GROUP_CATALOG: dict[str, list[str]] = {
	"🎓 Öğrenciler": ["Öğrenci"],
	"👩‍🏫 Öğretmenler": [
		"Öğretmen",
		"Sınıf Öğretmeni",
		"Okul Öncesi Öğretmeni",
		"Özel Eğitim Öğretmeni",
		"Rehberlik / PDR Öğretmeni",
		"Türkçe Öğretmeni",
		"Türk Dili ve Edebiyatı Öğretmeni",
		"Matematik Öğretmeni",
		"İlköğretim Matematik Öğretmeni",
		"Fen Bilimleri Öğretmeni",
		"Fizik Öğretmeni",
		"Kimya Öğretmeni",
		"Biyoloji Öğretmeni",
		"Sosyal Bilgiler Öğretmeni",
		"Tarih Öğretmeni",
		"Coğrafya Öğretmeni",
		"Felsefe Öğretmeni",
		"İngilizce Öğretmeni",
		"Almanca Öğretmeni",
		"Arapça Öğretmeni",
		"Din Kültürü ve Ahlak Bilgisi Öğretmeni",
		"Meslek Dersleri Öğretmeni",
		"Bilişim Teknolojileri Öğretmeni",
		"Beden Eğitimi Öğretmeni",
		"Görsel Sanatlar Öğretmeni",
		"Müzik Öğretmeni",
		"Teknoloji ve Tasarım Öğretmeni",
		"Ücretli Öğretmen",
		"Usta Öğretici",
	],
	"🏫 Okul & Yurt Yönetimi": [
		"Müdür",
		"Müdür Başyardımcısı",
		"Müdür Yardımcısı",
		"Yurt Müdürü",
		"Yurt Müdür Yardımcısı",
		"Yurt Yönetim Memuru",
		"Belletici / Belletmen",
		"Atölye / Bölüm Şefi",
		"Yönetici / İdare",
	],
	"🧑‍💼 Memur, İdari & Teknik Kadro": [
		"Personel",
		"Memur",
		"VHKİ Memuru",
		"Bilgisayar İşletmeni",
		"Mutemet",
		"Ayniyat / Ambar Memuru",
		"Sekreter / Büro Memuru",
		"Kütüphane Memuru",
		"Teknisyen / Tekniker",
		"Sağlık Personeli / Hemşire",
		"Diyetisyen",
		"Kaloriferci",
		"Şoför",
	],
	"👷 Sözleşmeli, İŞKUR, Hizmetli & Stajyer": [
		"Sözleşmeli Personel",
		"İŞKUR Personeli",
		"Sözleşmeli / İŞKUR / Hizmetli",
		"Hizmetli",
		"Güvenlik Personeli",
		"Aşçı / Mutfak Personeli",
		"Stajyer",
	],
	"👨‍👩‍👧 Veliler & Misafirler": [
		"Veli",
		"Misafir",
		"Ziyaretçi / Diğer",
	],
}

ALL_CAFETERIA_FEE_GROUPS: list[str] = list(CAFETERIA_FEE_GROUP_CATALOG.keys())
ALL_CAFETERIA_FEE_TITLES: list[str] = [
	ttl for grp_titles in CAFETERIA_FEE_GROUP_CATALOG.values() for ttl in grp_titles
]
_TITLE_TO_FEE_GROUP_FOLD: dict[str, str] = {
	re.sub(r"\s+", " ", ttl.lower().translate(str.maketrans("çğıöşüâîû", "cgiosuaiu"))).strip(): grp
	for grp, grp_titles in CAFETERIA_FEE_GROUP_CATALOG.items()
	for ttl in grp_titles
}


def _parse_str_list_setting(raw_val: Any) -> list[str]:
	txt = str(raw_val or "").strip()
	if not txt:
		return []
	if txt.startswith("["):
		try:
			parsed = json.loads(txt)
			if isinstance(parsed, list):
				return [str(x).strip() for x in parsed if str(x).strip()]
		except Exception:
			pass
	return [p.strip() for p in re.split(r"[\n,|;]+", txt) if p.strip()]


def resolve_diner_role_group_and_title(
	record: dict[str, Any] | None = None,
	*,
	role_type: str = "",
	role_title: str = "",
	person_type: str = "",
	notes: str = "",
) -> tuple[str, str]:
	"""Kişi/abone kaydından (Ana Tahsilat Grubu, Meslek/Ünvan) ikilisini tutarlı biçimde çıkarır."""
	rec = record or {}
	r_type = str(role_type or rec.get("role_type") or "").strip()
	r_title = str(role_title or rec.get("role_title") or "").strip()
	p_type = str(person_type or rec.get("revir_person_type") or rec.get("person_type") or "").strip()
	r_notes = str(notes or rec.get("revir_notes") or "").strip()

	eff_title = r_title
	if (not eff_title or eff_title in ("Personel", "Sivil / diğer kişi")) and r_notes:
		eff_title = r_notes
	if not eff_title:
		if r_type and r_type not in ("Burslu / Ücretsiz",):
			eff_title = r_type
		elif p_type and "renci" in p_type.lower():
			eff_title = "Öğrenci"
		elif p_type and p_type != "Sivil / diğer kişi":
			eff_title = p_type
		else:
			eff_title = "Personel"

	tf = _tr_fold(eff_title)
	if tf in _TITLE_TO_FEE_GROUP_FOLD:
		return _TITLE_TO_FEE_GROUP_FOLD[tf], eff_title
	if "ogrenci" in tf or (r_type == "Burslu / Ücretsiz" and (not p_type or "ogrenci" in _tr_fold(p_type))):
		return "🎓 Öğrenciler", eff_title
	if "veli" in tf or "misafir" in tf or "ziyaretci" in tf:
		return "👨‍👩‍👧 Veliler & Misafirler", eff_title
	if any(k in tf for k in ("mudur", "bellet", "idare", "sef")):
		return "🏫 Okul & Yurt Yönetimi", eff_title
	if any(k in tf for k in ("ogretmen", "ogretici", "pdr", "rehber")):
		return "👩‍🏫 Öğretmenler", eff_title
	if any(k in tf for k in ("iskur", "sozlesmeli", "hizmetli", "stajyer", "guvenlik", "asci", "mutfak")):
		return "👷 Sözleşmeli, İŞKUR, Hizmetli & Stajyer", eff_title
	if any(k in tf for k in ("memur", "vhki", "isletmen", "mutemet", "ayniyat", "sekreter", "kutuphane", "teknis", "teknik", "saglik", "hemsire", "diyetisyen", "kalorifer", "sofor", "personel")):
		return "🧑‍💼 Memur, İdari & Teknik Kadro", eff_title
	if r_type in _TITLE_TO_FEE_GROUP_FOLD:
		return _TITLE_TO_FEE_GROUP_FOLD[r_type] if r_type in _TITLE_TO_FEE_GROUP_FOLD else _TITLE_TO_FEE_GROUP_FOLD.get(_tr_fold(r_type), "🧑‍💼 Memur, İdari & Teknik Kadro"), eff_title
	if _tr_fold(r_type) in _TITLE_TO_FEE_GROUP_FOLD:
		return _TITLE_TO_FEE_GROUP_FOLD[_tr_fold(r_type)], eff_title
	if p_type and "ogrenci" not in _tr_fold(p_type):
		return "🧑‍💼 Memur, İdari & Teknik Kadro", eff_title
	return "🎓 Öğrenciler", eff_title


def parse_fee_collection_policy(app_cfg: dict[str, str] | None = None) -> dict[str, Any]:
	"""Yemekhane Ayarları'ndan tahsilat yetkisi verilen grup, ünvan ve tarife kurallarını çözümler."""
	cfg = app_cfg or {}
	configured = str(cfg.get("cafeteria_fee_scope_configured") or "").strip() == "1"
	custom_titles = _parse_str_list_setting(cfg.get("cafeteria_fee_custom_titles"))

	if configured:
		raw_groups = _parse_str_list_setting(cfg.get("cafeteria_fee_groups"))
		eligible_groups = [g for g in raw_groups if g in CAFETERIA_FEE_GROUP_CATALOG]
	else:
		eligible_groups = list(ALL_CAFETERIA_FEE_GROUPS)

	included_titles = _parse_str_list_setting(cfg.get("cafeteria_fee_included_titles"))
	excluded_titles = _parse_str_list_setting(cfg.get("cafeteria_fee_excluded_titles"))

	# Özel eklenen ünvanlar seçenek havuzuna eklenir; açıkça hariç tutulmadıkça seçili gruba veya ek ünvana katılabilir
	available_titles = list(dict.fromkeys([*ALL_CAFETERIA_FEE_TITLES, *custom_titles]))
	include_guardians = str(cfg.get("cafeteria_include_student_guardians") or "1").strip() != "0"

	stu_p = max(0.0, _safe_float(cfg.get("cafeteria_default_meal_price"), 75.0))
	stf_p = max(0.0, _safe_float(cfg.get("cafeteria_default_staff_price"), 90.0))
	gst_p = max(0.0, _safe_float(cfg.get("cafeteria_default_guest_price"), stf_p))

	return {
		"configured": configured,
		"eligible_groups": eligible_groups,
		"eligible_groups_set": set(eligible_groups),
		"included_titles": included_titles,
		"included_titles_fold": {_tr_fold(t) for t in included_titles if t},
		"excluded_titles": excluded_titles,
		"excluded_titles_fold": {_tr_fold(t) for t in excluded_titles if t},
		"custom_titles": custom_titles,
		"available_titles": available_titles,
		"include_student_guardians": include_guardians,
		"student_price": stu_p,
		"staff_price": stf_p,
		"guest_price": gst_p,
	}


def is_diner_fee_eligible(diner_or_record: dict[str, Any], policy: dict[str, Any]) -> bool:
	"""Verilen kişinin Ayarlar'da seçili grup/meslek/ünvan kapsamında ücret tahsilatına açık olup olmadığını döndürür."""
	if bool(diner_or_record.get("fee_exempt")) or str(diner_or_record.get("role_type") or "").strip() == "Burslu / Ücretsiz":
		return False
	grp, eff_title = resolve_diner_role_group_and_title(diner_or_record)
	if not policy.get("configured"):
		return True
	t_fold = _tr_fold(eff_title)
	if t_fold in (policy.get("excluded_titles_fold") or set()):
		return False
	if t_fold in (policy.get("included_titles_fold") or set()):
		return True
	return grp in (policy.get("eligible_groups_set") or set())

TR_ALLERGEN_OPTIONS: list[str] = [
	"",
	"Gluten (Buğday/Arpa)",
	"Süt ve Süt Ürünleri (Laktoz)",
	"Yumurta",
	"Yer Fıstığı",
	"Sert Kabuklu Yemişler",
	"Soya",
	"Balık",
	"Kabuklular",
	"Yumuşakçalar",
	"Susam",
	"Hardal",
	"Kereviz",
	"Acı Bakla",
	"Sülfit",
]

ALLERGEN_BADGE_MAP: dict[str, str] = {
	"Gluten (Buğday/Arpa)": "🌾 Gluten",
	"Süt ve Süt Ürünleri (Laktoz)": "🥛 Süt/Laktoz",
	"Yumurta": "🥚 Yumurta",
	"Yer Fıstığı": "🥜 Yer Fıstığı",
	"Sert Kabuklu Yemişler": "🌰 Kuruyemiş",
	"Soya": "🫘 Soya",
	"Balık": "🐟 Balık",
	"Kabuklular": "🦐 Kabuklu",
	"Yumuşakçalar": "🐚 Yumuşakça",
	"Susam": "⚪ Susam",
	"Hardal": "🟡 Hardal",
	"Kereviz": "🥬 Kereviz",
	"Acı Bakla": "🌱 Acı Bakla",
	"Sülfit": "⚗️ Sülfit",
}

_ALLERGEN_SYNONYMS: dict[str, tuple[str, ...]] = {
	"Gluten (Buğday/Arpa)": ("gluten", "buğday", "bugday", "arpa", "çölyak", "colyak", "un"),
	"Süt ve Süt Ürünleri (Laktoz)": ("süt", "sut", "laktoz", "yoğurt", "yogurt", "peynir", "kazein", "süt ürünü"),
	"Yumurta": ("yumurta", "egg"),
	"Yer Fıstığı": ("yer fıstığı", "yer fistigi", "fıstık", "fistik"),
	"Sert Kabuklu Yemişler": ("ceviz", "fındık", "findik", "badem", "antep", "kuruyemiş", "kaju"),
	"Soya": ("soya",),
	"Balık": ("balık", "balik", "ton", "somon"),
	"Kabuklular": ("karides", "kabuklu"),
	"Yumuşakçalar": ("midye", "yumuşakça"),
	"Susam": ("susam", "tahin"),
	"Hardal": ("hardal",),
	"Kereviz": ("kereviz",),
	"Acı Bakla": ("acı bakla", "lupen", "lüpen"),
	"Sülfit": ("sülfit", "sulfit", "kükürt"),
}


def _tr_fold(val: Any) -> str:
	s = re.sub(r"\s+", " ", str(val or "").replace("\xa0", " ")).strip()
	return s.replace("İ", "i").replace("I", "ı").lower().replace("\u0307", "").translate(str.maketrans("çğıöşü", "cgiosu"))


def parse_tr_number(val: Any, default: float = 0.0, *, tr_thousands: bool = True) -> float:
	"""Türkçe/uluslararası sayı biçimlerini ('4.480', '11.600,50', '2.5') güvenle float'a çevirir."""
	if val is None or (isinstance(val, float) and pd.isna(val)):
		return default
	if isinstance(val, (int, float)) and not isinstance(val, bool):
		return float(val)
	s = re.sub(r"[₺\s]", "", str(val).replace("TL", "").replace("tl", "")).strip()
	if not s or s.lower() in {"nan", "none", "<na>", "-", "—"}:
		return default
	if "." in s and "," in s:
		if s.rfind(",") > s.rfind("."):
			s = s.replace(".", "").replace(",", ".")
		else:
			s = s.replace(",", "")
	elif "," in s:
		if s.count(",") > 1 or (tr_thousands and re.match(r"^-?[1-9]\d{0,2}(?:,\d{3})+$", s)):
			s = s.replace(",", "")
		else:
			s = s.replace(",", ".")
	elif "." in s:
		if s.count(".") > 1 or (tr_thousands and re.match(r"^-?[1-9]\d{0,2}(?:\.\d{3})+$", s)):
			s = s.replace(".", "")
	try:
		return float(s)
	except Exception:
		m = re.search(r"-?\d+(?:\.\d+)?", s)
		return float(m.group(0)) if m else default


def _safe_float(val: Any, default: float = 0.0) -> float:
	return parse_tr_number(val, default, tr_thousands=True)


def _normalize_allergen_label(raw: Any) -> str:
	txt = str(raw or "").strip()
	if not txt or txt.lower() in {"yok", "none", "nan", "-"}:
		return ""
	if txt in ALLERGEN_BADGE_MAP:
		return txt
	f_txt = _tr_fold(txt)
	for canon, syns in _ALLERGEN_SYNONYMS.items():
		if _tr_fold(canon) == f_txt or any(_tr_fold(sy) in f_txt for sy in syns):
			return canon
	return txt


def format_allergen_badge(allergen: str) -> str:
	canon = _normalize_allergen_label(allergen)
	return ALLERGEN_BADGE_MAP.get(canon, f"⚠️ {canon}" if canon else "")


_MEAL_TIME_SETTING_KEYS: dict[str, tuple[str, str]] = {
	"Sabah Kahvaltısı": ("cafeteria_time_breakfast", "08:00 - 08:45"),
	"Kuşluk Ara Öğünü": ("cafeteria_time_midmorning", "10:15 - 10:35"),
	"Brunch": ("cafeteria_time_brunch", "10:30 - 11:30"),
	"Öğle Yemeği": ("cafeteria_time_lunch", "12:00 - 13:00"),
	"İkindi Ara Öğünü": ("cafeteria_time_snack", "15:00 - 15:30"),
	"Akşam Yemeği": ("cafeteria_time_dinner", "18:30 - 19:30"),
	"Gece Ara Öğünü": ("cafeteria_time_nightsnack", "21:00 - 21:30"),
}


def resolve_province_name(raw_prov: str | None, fallback: str = "Ankara") -> str:
	"""Verilen il adını 81 il koordinat sözlüğünde Türkçe karakter uyumlu olarak eşler."""
	clean = re.sub(r"\s+", " ", str(raw_prov or "").strip())
	try:
		import school_calendar as scal
		coords = scal.TR_PROVINCE_COORDS
	except Exception:
		return clean or fallback
	if not clean:
		return fallback if fallback in coords else "Ankara"
	if clean in coords:
		return clean
	f_clean = _tr_fold(clean)
	for k in coords:
		if _tr_fold(k) == f_clean:
			return k
	return fallback if fallback in coords else "Ankara"


def get_ramazan_times_for_dates(
	connect_db_fn: Callable[[], sqlite3.Connection] | None,
	province: str,
	date_isos: list[str],
) -> dict[str, dict[str, str]]:
	"""Seçili il ve tarih listesi için Sahur (İmsak) ve İftar (Akşam) saatlerini döndürür."""
	prov = resolve_province_name(province)
	out: dict[str, dict[str, str]] = {}
	if not date_isos:
		return out
	try:
		import school_calendar as scal
	except Exception:
		return out

	use_online_probe = True
	for dt_s in date_isos:
		d_iso = str(dt_s)[:10]
		try:
			d_obj = date.fromisoformat(d_iso)
		except Exception:
			continue
		if use_online_probe:
			pt = scal.get_prayer_times_for_province(prov, d_obj, connect_db_fn)
			if "Yerleşik" in str(pt.get("source") or ""):
				use_online_probe = False
		else:
			pt = scal._compute_offline_prayer_times(prov, d_obj)
		out[d_iso] = {
			"sahur": str(pt.get("İmsak") or ""),
			"iftar": str(pt.get("Akşam") or ""),
			"source": str(pt.get("source") or ""),
			"hijri": scal.gregorian_to_hijri_str(d_obj) if hasattr(scal, "gregorian_to_hijri_str") else "",
		}
	return out


def _load_app_cfg_from_db(connect_db_fn: Callable[[], sqlite3.Connection] | None) -> dict[str, str]:
	cfg: dict[str, str] = {}
	if not callable(connect_db_fn):
		return cfg
	try:
		with connect_db_fn() as conn:
			for sr in conn.execute("SELECT key, value FROM app_settings WHERE key LIKE 'cafeteria_%' OR key IN ('default_province', 'school_name', 'institution_top_header')").fetchall():
				cfg[str(sr["key"])] = str(sr["value"])
	except Exception:
		pass
	return cfg


def parse_custom_meal_slots_config(app_cfg: dict[str, str] | None = None) -> dict[str, Any]:
	"""Yemekhane ayarlarındaki yeniden adlandırılmış varsayılan öğünleri, özel oluşturulan öğünleri ve saatlerini çözümler."""
	cfg = app_cfg or {}
	renames: dict[str, str] = {}
	try:
		raw_ren = json.loads(str(cfg.get("cafeteria_slot_renames_json") or "{}"))
		if isinstance(raw_ren, dict):
			for k, v in raw_ren.items():
				ks, vs = str(k or "").strip(), str(v or "").strip()
				if ks in ALL_MEAL_SLOTS and vs and vs != ks:
					renames[ks] = vs
	except Exception:
		pass

	custom_slots: list[dict[str, Any]] = []
	seen_custom_fold: set[str] = set()
	try:
		raw_cust = json.loads(str(cfg.get("cafeteria_custom_slots_json") or "[]"))
		if isinstance(raw_cust, list):
			for item in raw_cust:
				if isinstance(item, str):
					nm = item.strip()
					tm, d_sl, ram_only = "", "İkindi / Ara Öğün", False
				elif isinstance(item, dict):
					nm = str(item.get("name") or "").strip()
					tm = str(item.get("time") or "").strip()
					d_sl = str(item.get("diabetes_slot") or "İkindi / Ara Öğün").strip() or "İkindi / Ara Öğün"
					ram_only = bool(item.get("ramazan_only"))
				else:
					continue
				if not nm:
					continue
				nf = _tr_fold(nm)
				if nf in seen_custom_fold:
					continue
				seen_custom_fold.add(nf)
				custom_slots.append({
					"name": nm,
					"time": tm,
					"diabetes_slot": d_sl if d_sl in DIABETES_MEAL_TYPE_OPTIONS else "İkindi / Ara Öğün",
					"ramazan_only": ram_only,
				})
	except Exception:
		pass

	extra_times: dict[str, str] = {}
	try:
		raw_tm = json.loads(str(cfg.get("cafeteria_slot_times_json") or "{}"))
		if isinstance(raw_tm, dict):
			for k, v in raw_tm.items():
				ks, vs = str(k or "").strip(), str(v or "").strip()
				if ks and vs:
					extra_times[ks] = vs
	except Exception:
		pass

	reverse_renames = {v: k for k, v in renames.items()}
	diab_map: dict[str, str] = {
		"Sabah Kahvaltısı": "Kahvaltı",
		"Kuşluk Ara Öğünü": "İkindi / Ara Öğün",
		"Brunch": "Kahvaltı",
		"Öğle Yemeği": "Öğle Yemeği",
		"İkindi Ara Öğünü": "İkindi / Ara Öğün",
		"Akşam Yemeği": "Akşam Yemeği",
		"Gece Ara Öğünü": "Sahur / Gece",
		"İftar": "Akşam Yemeği",
		"Sahur": "Sahur / Gece",
	}
	for orig_k, new_lbl in renames.items():
		if orig_k in diab_map:
			diab_map[new_lbl] = diab_map[orig_k]
	for cs in custom_slots:
		diab_map[cs["name"]] = cs["diabetes_slot"]

	return {
		"renames": renames,
		"reverse_renames": reverse_renames,
		"custom_slots": custom_slots,
		"extra_times": extra_times,
		"diabetes_slot_map": diab_map,
	}


def parse_service_schedule_from_cfg(app_cfg: dict[str, str] | None = None) -> dict[str, Any]:
	"""Yemekhane ayarlarından haftalık hizmet günü, günlük öğün sayısı, aktif/özel öğünler, saatler ve Ramazan modunu çözümler."""
	cfg = app_cfg or {}
	ramazan_mode = str(cfg.get("cafeteria_ramazan_mode") or "0").strip() == "1"
	raw_prov = str(cfg.get("cafeteria_ramazan_province") or "").strip() or str(cfg.get("default_province") or "Ankara").strip()
	ramazan_province = resolve_province_name(raw_prov)

	raw_wd = str(cfg.get("cafeteria_service_weekdays") or "0,1,2,3,4").strip()
	wds: set[int] = set()
	for tok in raw_wd.split(","):
		t = tok.strip()
		if t.isdigit() and 0 <= int(t) <= 6:
			wds.add(int(t))
	if not wds:
		wds = {0, 1, 2, 3, 4}

	try:
		days_pw = max(1, min(7, int(float(str(cfg.get("cafeteria_service_days_per_week") or len(wds))))))
	except Exception:
		days_pw = len(wds)

	slot_cfg = parse_custom_meal_slots_config(cfg)
	renames = slot_cfg["renames"]
	custom_slots = slot_cfg["custom_slots"]
	extra_times = slot_cfg["extra_times"]

	if not renames and not custom_slots:
		valid_pool = list(ALL_MEAL_SLOTS) if ramazan_mode else list(MEAL_SLOTS)
	else:
		base_list = ALL_MEAL_SLOTS if ramazan_mode else MEAL_SLOTS
		valid_pool = []
		seen_vp: set[str] = set()
		for base_sl in base_list:
			disp_sl = renames.get(base_sl, base_sl)
			if _tr_fold(disp_sl) not in seen_vp:
				seen_vp.add(_tr_fold(disp_sl))
				valid_pool.append(disp_sl)
		for cs in custom_slots:
			if cs.get("ramazan_only") and not ramazan_mode:
				continue
			if _tr_fold(cs["name"]) not in seen_vp:
				seen_vp.add(_tr_fold(cs["name"]))
				valid_pool.append(cs["name"])

	raw_active_tokens = [s.strip() for s in str(cfg.get("cafeteria_active_meal_slots") or "").split(",") if s.strip()]
	raw_slots: list[str] = []
	for tok_s in raw_active_tokens:
		mapped_s = renames.get(tok_s, tok_s)
		if mapped_s in valid_pool and mapped_s not in raw_slots:
			raw_slots.append(mapped_s)

	try:
		meals_pd = max(1, min(10, int(float(str(cfg.get("cafeteria_meals_per_day") or (len(raw_slots) or 1))))))
	except Exception:
		meals_pd = len(raw_slots) or 1

	lunch_lbl = renames.get("Öğle Yemeği", "Öğle Yemeği")
	bkf_lbl = renames.get("Sabah Kahvaltısı", "Sabah Kahvaltısı")
	snk_lbl = renames.get("İkindi Ara Öğünü", "İkindi Ara Öğünü")
	din_lbl = renames.get("Akşam Yemeği", "Akşam Yemeği")
	if not raw_slots:
		if meals_pd == 1:
			raw_slots = [lunch_lbl] if lunch_lbl in valid_pool else valid_pool[:1]
		elif meals_pd == 2:
			cand2 = [x for x in (bkf_lbl, lunch_lbl) if x in valid_pool]
			raw_slots = cand2 if len(cand2) == 2 else valid_pool[:2]
		elif meals_pd == 3:
			cand3 = [x for x in (bkf_lbl, lunch_lbl, snk_lbl) if x in valid_pool]
			raw_slots = cand3 if len(cand3) == 3 else valid_pool[:3]
		elif meals_pd == 4:
			cand4 = [x for x in (bkf_lbl, lunch_lbl, snk_lbl, din_lbl) if x in valid_pool]
			raw_slots = cand4 if len(cand4) == 4 else valid_pool[:4]
		else:
			raw_slots = valid_pool[:min(meals_pd, len(valid_pool))]

	meal_times: dict[str, str] = {}
	for orig_sl, (cfg_k, def_v) in _MEAL_TIME_SETTING_KEYS.items():
		tm_val = str(cfg.get(cfg_k) or def_v).strip() or def_v
		meal_times[orig_sl] = tm_val
		disp_sl = renames.get(orig_sl, orig_sl)
		meal_times[disp_sl] = extra_times.get(disp_sl, tm_val)
	if ramazan_mode:
		iftar_lbl = renames.get("İftar", "İftar")
		sahur_lbl = renames.get("Sahur", "Sahur")
		meal_times["İftar"] = f"{ramazan_province} İftar Vakti"
		meal_times["Sahur"] = f"{ramazan_province} İmsak Vakti"
		meal_times[iftar_lbl] = extra_times.get(iftar_lbl, meal_times["İftar"])
		meal_times[sahur_lbl] = extra_times.get(sahur_lbl, meal_times["Sahur"])
	for cs in custom_slots:
		c_nm = cs["name"]
		meal_times[c_nm] = extra_times.get(c_nm, cs.get("time") or "")
	for k_tm, v_tm in extra_times.items():
		if v_tm:
			meal_times[k_tm] = v_tm

	return {
		"days_per_week": days_pw,
		"weekdays_set": wds,
		"weekday_names": [TR_WEEKDAYS_SHORT[i] for i in sorted(wds)],
		"meals_per_day": meals_pd,
		"active_meal_slots": raw_slots,
		"available_slots": valid_pool,
		"meal_times": meal_times,
		"ramazan_mode": ramazan_mode,
		"ramazan_province": ramazan_province,
		"slot_renames": renames,
		"custom_slots": custom_slots,
		"diabetes_slot_map": slot_cfg["diabetes_slot_map"],
	}


def rename_meal_slot(
	connect_db_fn: Callable[[], sqlite3.Connection],
	save_cfg_fn: Callable[[dict[str, str]], None] | None,
	app_cfg: dict[str, str] | None,
	old_name: str,
	new_name: str,
	*,
	new_time: str | None = None,
) -> dict[str, Any]:
	"""Mevcut (varsayılan veya özel) bir öğünün adını/saatini değiştirir ve planlanmış tüm menü kayıtlarını yeni ada taşır."""
	old_s = re.sub(r"\s+", " ", str(old_name or "").replace(",", " ").strip())
	new_s = re.sub(r"\s+", " ", str(new_name or "").replace(",", " ").strip())
	if not old_s or not new_s:
		return {"ok": False, "error": "Öğün adı boş olamaz."}

	cfg = dict(app_cfg or _load_app_cfg_from_db(connect_db_fn))
	slot_cfg = parse_custom_meal_slots_config(cfg)
	renames = dict(slot_cfg["renames"])
	rev_renames = slot_cfg["reverse_renames"]
	custom_slots = [dict(c) for c in slot_cfg["custom_slots"]]
	extra_times = dict(slot_cfg["extra_times"])
	sched = parse_service_schedule_from_cfg(cfg)

	# Çakışma kontrolü (aynı öğünün sadece saat/büyük-küçük harf güncellemesi hariç)
	if _tr_fold(old_s) != _tr_fold(new_s):
		all_known = set(_tr_fold(x) for x in sched["available_slots"])
		for orig_b in ALL_MEAL_SLOTS:
			disp_b = renames.get(orig_b, orig_b)
			all_known.add(_tr_fold(disp_b))
		if _tr_fold(new_s) in all_known:
			return {"ok": False, "error": f"“{new_s}” adında başka bir öğün zaten mevcut."}

	updates_to_save: dict[str, str] = {}
	canon_orig = old_s if old_s in ALL_MEAL_SLOTS else rev_renames.get(old_s, "")
	if canon_orig:
		if new_s == canon_orig:
			renames.pop(canon_orig, None)
		else:
			renames[canon_orig] = new_s
		updates_to_save["cafeteria_slot_renames_json"] = json.dumps(renames, ensure_ascii=False)
		if new_time is not None and canon_orig in _MEAL_TIME_SETTING_KEYS:
			cfg_key_t, def_t = _MEAL_TIME_SETTING_KEYS[canon_orig]
			updates_to_save[cfg_key_t] = str(new_time).strip() or def_t
	else:
		found_c = False
		for cs in custom_slots:
			if _tr_fold(cs["name"]) == _tr_fold(old_s):
				cs["name"] = new_s
				if new_time is not None:
					cs["time"] = str(new_time).strip()
				found_c = True
				break
		if not found_c:
			return {"ok": False, "error": f"“{old_s}” öğünü bulunamadı."}
		updates_to_save["cafeteria_custom_slots_json"] = json.dumps(custom_slots, ensure_ascii=False)

	old_extra_t = extra_times.pop(old_s, None)
	if new_time is not None:
		clean_nt = str(new_time).strip()
		if clean_nt:
			extra_times[new_s] = clean_nt
		else:
			extra_times.pop(new_s, None)
	elif old_extra_t:
		extra_times[new_s] = old_extra_t
	updates_to_save["cafeteria_slot_times_json"] = json.dumps(extra_times, ensure_ascii=False)

	active_now = [new_s if _tr_fold(s) == _tr_fold(old_s) else s for s in sched["active_meal_slots"]]
	active_dedup = list(dict.fromkeys(active_now))
	updates_to_save["cafeteria_active_meal_slots"] = ",".join(active_dedup)
	updates_to_save["cafeteria_meals_per_day"] = str(max(1, len(active_dedup)))

	migrated = 0
	if old_s != new_s:
		with connect_db_fn() as conn:
			ensure_cafeteria_tables(conn)
			rows = conn.execute(
				"SELECT id, plan_date FROM cafeteria_menu_plans WHERE meal_slot=?",
				(old_s,),
			).fetchall()
			for r in rows:
				conflict = conn.execute(
					"SELECT id FROM cafeteria_menu_plans WHERE plan_date=? AND meal_slot=?",
					(str(r["plan_date"]), new_s),
				).fetchone()
				if conflict:
					conn.execute("DELETE FROM cafeteria_menu_plans WHERE id=?", (int(r["id"]),))
				else:
					conn.execute(
						"UPDATE cafeteria_menu_plans SET meal_slot=? WHERE id=?",
						(new_s, int(r["id"])),
					)
					migrated += 1

	if callable(save_cfg_fn):
		save_cfg_fn(updates_to_save)
	else:
		with connect_db_fn() as conn:
			for k_u, v_u in updates_to_save.items():
				conn.execute(
					"INSERT INTO app_settings(key, value) VALUES (?, ?) ON CONFLICT(key) DO UPDATE SET value=excluded.value",
					(k_u, v_u),
				)
	return {"ok": True, "old_name": old_s, "new_name": new_s, "migrated_plans": migrated}


def add_custom_meal_slot(
	connect_db_fn: Callable[[], sqlite3.Connection],
	save_cfg_fn: Callable[[dict[str, str]], None] | None,
	app_cfg: dict[str, str] | None,
	slot_name: str,
	*,
	meal_time: str = "",
	diabetes_slot: str = "İkindi / Ara Öğün",
	ramazan_only: bool = False,
	activate: bool = True,
) -> dict[str, Any]:
	"""Kullanıcının kendi belirlediği yeni bir özel öğün oluşturur ve isteğe bağlı olarak aktif öğünlere ekler."""
	nm = re.sub(r"\s+", " ", str(slot_name or "").replace(",", " ").strip())
	if not nm:
		return {"ok": False, "error": "Lütfen yeni öğün için geçerli bir ad girin."}

	cfg = dict(app_cfg or _load_app_cfg_from_db(connect_db_fn))
	slot_cfg = parse_custom_meal_slots_config(cfg)
	renames = slot_cfg["renames"]
	custom_slots = [dict(c) for c in slot_cfg["custom_slots"]]
	extra_times = dict(slot_cfg["extra_times"])
	sched = parse_service_schedule_from_cfg(cfg)

	existing_folds = {_tr_fold(renames.get(b, b)) for b in ALL_MEAL_SLOTS} | {_tr_fold(c["name"]) for c in custom_slots}
	if _tr_fold(nm) in existing_folds:
		return {"ok": False, "error": f"“{nm}” adında bir öğün zaten kayıtlı."}

	clean_tm = str(meal_time or "").strip()
	d_slot = diabetes_slot if diabetes_slot in DIABETES_MEAL_TYPE_OPTIONS else "İkindi / Ara Öğün"
	custom_slots.append({
		"name": nm,
		"time": clean_tm,
		"diabetes_slot": d_slot,
		"ramazan_only": bool(ramazan_only),
	})
	if clean_tm:
		extra_times[nm] = clean_tm

	active_now = list(sched["active_meal_slots"])
	if activate and nm not in active_now:
		active_now.append(nm)

	updates = {
		"cafeteria_custom_slots_json": json.dumps(custom_slots, ensure_ascii=False),
		"cafeteria_slot_times_json": json.dumps(extra_times, ensure_ascii=False),
		"cafeteria_active_meal_slots": ",".join(active_now),
		"cafeteria_meals_per_day": str(max(1, len(active_now))),
	}
	if callable(save_cfg_fn):
		save_cfg_fn(updates)
	else:
		with connect_db_fn() as conn:
			for k_u, v_u in updates.items():
				conn.execute(
					"INSERT INTO app_settings(key, value) VALUES (?, ?) ON CONFLICT(key) DO UPDATE SET value=excluded.value",
					(k_u, v_u),
				)
	return {"ok": True, "slot_name": nm, "active_meal_slots": active_now}


def delete_custom_meal_slot(
	connect_db_fn: Callable[[], sqlite3.Connection],
	save_cfg_fn: Callable[[dict[str, str]], None] | None,
	app_cfg: dict[str, str] | None,
	slot_name: str,
	*,
	delete_plans: bool = False,
) -> dict[str, Any]:
	"""Kullanıcı tarafından eklenmiş özel bir öğünü kaldırır."""
	target = str(slot_name or "").strip()
	if not target:
		return {"ok": False, "error": "Silinecek öğün seçilmedi."}
	cfg = dict(app_cfg or _load_app_cfg_from_db(connect_db_fn))
	slot_cfg = parse_custom_meal_slots_config(cfg)
	custom_slots = [dict(c) for c in slot_cfg["custom_slots"]]
	new_custom = [c for c in custom_slots if _tr_fold(c["name"]) != _tr_fold(target)]
	if len(new_custom) == len(custom_slots):
		return {"ok": False, "error": "Yalnızca özel oluşturulan öğünler silinebilir; standart öğünlerin adını değiştirebilir veya pasife alabilirsiniz."}

	extra_times = dict(slot_cfg["extra_times"])
	for k_e in list(extra_times.keys()):
		if _tr_fold(k_e) == _tr_fold(target):
			extra_times.pop(k_e, None)

	sched = parse_service_schedule_from_cfg(cfg)
	active_now = [s for s in sched["active_meal_slots"] if _tr_fold(s) != _tr_fold(target)]
	if not active_now:
		lunch_lbl = slot_cfg["renames"].get("Öğle Yemeği", "Öğle Yemeği")
		active_now = [lunch_lbl]

	deleted_plans = 0
	if delete_plans:
		with connect_db_fn() as conn:
			ensure_cafeteria_tables(conn)
			cur = conn.execute("DELETE FROM cafeteria_menu_plans WHERE meal_slot=?", (target,))
			deleted_plans = int(cur.rowcount or 0)

	updates = {
		"cafeteria_custom_slots_json": json.dumps(new_custom, ensure_ascii=False),
		"cafeteria_slot_times_json": json.dumps(extra_times, ensure_ascii=False),
		"cafeteria_active_meal_slots": ",".join(active_now),
		"cafeteria_meals_per_day": str(max(1, len(active_now))),
	}
	if callable(save_cfg_fn):
		save_cfg_fn(updates)
	else:
		with connect_db_fn() as conn:
			for k_u, v_u in updates.items():
				conn.execute(
					"INSERT INTO app_settings(key, value) VALUES (?, ?) ON CONFLICT(key) DO UPDATE SET value=excluded.value",
					(k_u, v_u),
				)
	return {"ok": True, "deleted_plans": deleted_plans, "active_meal_slots": active_now}


def reset_default_meal_slot_names(
	connect_db_fn: Callable[[], sqlite3.Connection],
	save_cfg_fn: Callable[[dict[str, str]], None] | None,
	app_cfg: dict[str, str] | None,
) -> int:
	"""Yeniden adlandırılmış standart öğünleri varsayılan adlarına döndürür ve planlı kayıtları geri taşır."""
	cfg = dict(app_cfg or _load_app_cfg_from_db(connect_db_fn))
	slot_cfg = parse_custom_meal_slots_config(cfg)
	renames = dict(slot_cfg["renames"])
	if not renames:
		return 0
	migrated_tot = 0
	for orig_nm, cur_nm in list(renames.items()):
		res = rename_meal_slot(connect_db_fn, save_cfg_fn, cfg, cur_nm, orig_nm)
		if res.get("ok"):
			migrated_tot += int(res.get("migrated_plans") or 0)
		cfg = dict(_load_app_cfg_from_db(connect_db_fn) or cfg)
		cfg["cafeteria_slot_renames_json"] = json.dumps(
			{k: v for k, v in renames.items() if k != orig_nm}, ensure_ascii=False
		)
	return migrated_tot


# ==============================================================================
# 2. VERİTABANI ŞEMASI (8 TABLO — İDEMPOTENT)
# ==============================================================================

def ensure_cafeteria_tables(connection: sqlite3.Connection) -> None:
	"""Yemekhane yemekler, malzemeler, menü planları, alım faturaları ve kasa tablolarını oluşturur."""
	connection.executescript(
		"""
		CREATE TABLE IF NOT EXISTS cafeteria_dishes (
			id INTEGER PRIMARY KEY AUTOINCREMENT,
			name TEXT UNIQUE NOT NULL,
			category TEXT NOT NULL DEFAULT 'Ana Yemek',
			portion_g REAL NOT NULL DEFAULT 250.0,
			total_kcal REAL NOT NULL DEFAULT 0.0,
			carbs_g REAL NOT NULL DEFAULT 0.0,
			protein_g REAL NOT NULL DEFAULT 0.0,
			fat_g REAL NOT NULL DEFAULT 0.0,
			allergens_json TEXT NOT NULL DEFAULT '[]',
			recipe_notes TEXT DEFAULT '',
			source TEXT NOT NULL DEFAULT 'manual',
			created_at TEXT NOT NULL,
			updated_at TEXT NOT NULL
		);
		CREATE TABLE IF NOT EXISTS cafeteria_dish_ingredients (
			id INTEGER PRIMARY KEY AUTOINCREMENT,
			dish_id INTEGER NOT NULL REFERENCES cafeteria_dishes(id) ON DELETE CASCADE,
			ingredient_name TEXT NOT NULL,
			amount REAL NOT NULL DEFAULT 0.0,
			unit TEXT NOT NULL DEFAULT 'g',
			kcal_portion REAL NOT NULL DEFAULT 0.0,
			carbs_portion_g REAL NOT NULL DEFAULT 0.0,
			allergen_tag TEXT DEFAULT '',
			sort_order INTEGER NOT NULL DEFAULT 0
		);
		CREATE INDEX IF NOT EXISTS idx_caf_ing_dish ON cafeteria_dish_ingredients(dish_id);

		CREATE TABLE IF NOT EXISTS cafeteria_menu_plans (
			id INTEGER PRIMARY KEY AUTOINCREMENT,
			year_month TEXT NOT NULL,
			plan_date TEXT NOT NULL,
			meal_slot TEXT NOT NULL DEFAULT 'Öğle Yemeği',
			dish_ids_json TEXT NOT NULL DEFAULT '[]',
			custom_items_json TEXT NOT NULL DEFAULT '[]',
			total_kcal REAL NOT NULL DEFAULT 0.0,
			total_carbs_g REAL NOT NULL DEFAULT 0.0,
			allergens_json TEXT NOT NULL DEFAULT '[]',
			notes TEXT DEFAULT '',
			synced_to_diabetes INTEGER NOT NULL DEFAULT 0,
			updated_at TEXT NOT NULL,
			UNIQUE(plan_date, meal_slot)
		);
		CREATE INDEX IF NOT EXISTS idx_caf_menu_ym_date ON cafeteria_menu_plans(year_month, plan_date);

		CREATE TABLE IF NOT EXISTS cafeteria_purchases (
			id INTEGER PRIMARY KEY AUTOINCREMENT,
			invoice_date TEXT NOT NULL,
			year_month TEXT NOT NULL,
			invoice_no TEXT DEFAULT '',
			supplier_name TEXT DEFAULT '',
			category TEXT NOT NULL DEFAULT 'Diğer',
			subtotal_amount REAL NOT NULL DEFAULT 0.0,
			vat_amount REAL NOT NULL DEFAULT 0.0,
			total_amount REAL NOT NULL DEFAULT 0.0,
			payment_status TEXT NOT NULL DEFAULT 'Ödendi',
			document_name TEXT DEFAULT '',
			notes TEXT DEFAULT '',
			created_at TEXT NOT NULL
		);
		CREATE INDEX IF NOT EXISTS idx_caf_purch_ym_date ON cafeteria_purchases(year_month, invoice_date);

		CREATE TABLE IF NOT EXISTS cafeteria_purchase_items (
			id INTEGER PRIMARY KEY AUTOINCREMENT,
			purchase_id INTEGER NOT NULL REFERENCES cafeteria_purchases(id) ON DELETE CASCADE,
			item_name TEXT NOT NULL,
			category TEXT NOT NULL DEFAULT 'Diğer',
			quantity REAL NOT NULL DEFAULT 1.0,
			unit_type TEXT NOT NULL DEFAULT 'kg',
			unit_price REAL NOT NULL DEFAULT 0.0,
			vat_rate REAL NOT NULL DEFAULT 0.0,
			line_total REAL NOT NULL DEFAULT 0.0,
			expiry_date TEXT DEFAULT '',
			notes TEXT DEFAULT ''
		);
		CREATE INDEX IF NOT EXISTS idx_caf_pitem_purch ON cafeteria_purchase_items(purchase_id);

		CREATE TABLE IF NOT EXISTS cafeteria_diners (
			id INTEGER PRIMARY KEY AUTOINCREMENT,
			student_id INTEGER REFERENCES students(id) ON DELETE SET NULL,
			full_name TEXT NOT NULL,
			role_type TEXT NOT NULL DEFAULT 'Öğrenci',
			class_or_dept TEXT DEFAULT '',
			daily_meals_count INTEGER NOT NULL DEFAULT 1,
			fee_exempt INTEGER NOT NULL DEFAULT 0,
			allergies_override TEXT DEFAULT '',
			is_active INTEGER NOT NULL DEFAULT 1,
			start_date TEXT DEFAULT '',
			end_date TEXT DEFAULT '',
			notes TEXT DEFAULT '',
			UNIQUE(student_id)
		);

		CREATE TABLE IF NOT EXISTS cafeteria_monthly_fees (
			id INTEGER PRIMARY KEY AUTOINCREMENT,
			year_month TEXT NOT NULL,
			diner_id INTEGER NOT NULL REFERENCES cafeteria_diners(id) ON DELETE CASCADE,
			workdays_in_month INTEGER NOT NULL DEFAULT 20,
			planned_days INTEGER NOT NULL DEFAULT 20,
			meals_per_day INTEGER NOT NULL DEFAULT 1,
			unit_meal_price REAL NOT NULL DEFAULT 0.0,
			discount_or_adjustment REAL NOT NULL DEFAULT 0.0,
			expected_amount REAL NOT NULL DEFAULT 0.0,
			note TEXT DEFAULT '',
			updated_at TEXT NOT NULL,
			UNIQUE(year_month, diner_id)
		);
		CREATE INDEX IF NOT EXISTS idx_caf_fees_ym ON cafeteria_monthly_fees(year_month);

		CREATE TABLE IF NOT EXISTS cafeteria_cash_ledger (
			id INTEGER PRIMARY KEY AUTOINCREMENT,
			tx_date TEXT NOT NULL,
			year_month TEXT NOT NULL,
			tx_type TEXT NOT NULL DEFAULT 'IN_PAYMENT',
			diner_id INTEGER REFERENCES cafeteria_diners(id) ON DELETE SET NULL,
			for_person_name TEXT DEFAULT '',
			delivered_by_name TEXT DEFAULT '',
			received_by_name TEXT DEFAULT '',
			amount REAL NOT NULL DEFAULT 0.0,
			payment_method TEXT NOT NULL DEFAULT 'Nakit',
			receipt_no TEXT DEFAULT '',
			notes TEXT DEFAULT '',
			created_at TEXT NOT NULL
		);
		CREATE INDEX IF NOT EXISTS idx_caf_cash_ym_date ON cafeteria_cash_ledger(year_month, tx_date);

		CREATE TABLE IF NOT EXISTS cafeteria_food_library_cache (
			cache_key TEXT PRIMARY KEY,
			source TEXT NOT NULL,
			query_text TEXT NOT NULL,
			response_json TEXT NOT NULL,
			fetched_at TEXT NOT NULL
		);

		CREATE TABLE IF NOT EXISTS cafeteria_period_locks (
			year_month TEXT PRIMARY KEY,
			is_locked INTEGER NOT NULL DEFAULT 1,
			locked_by TEXT DEFAULT '',
			lock_note TEXT DEFAULT '',
			locked_at TEXT NOT NULL
		);
		"""
	)
	diner_cols = {row["name"] for row in connection.execute("PRAGMA table_info(cafeteria_diners)")}
	if "end_date" not in diner_cols:
		connection.execute("ALTER TABLE cafeteria_diners ADD COLUMN end_date TEXT DEFAULT ''")
	if "role_title" not in diner_cols:
		connection.execute("ALTER TABLE cafeteria_diners ADD COLUMN role_title TEXT DEFAULT ''")
	fee_cols = {row["name"] for row in connection.execute("PRAGMA table_info(cafeteria_monthly_fees)")}
	if "carry_forward_debt" not in fee_cols:
		connection.execute("ALTER TABLE cafeteria_monthly_fees ADD COLUMN carry_forward_debt REAL NOT NULL DEFAULT 0.0")
	purch_cols = {row["name"] for row in connection.execute("PRAGMA table_info(cafeteria_purchases)")}
	if "invoice_name" not in purch_cols:
		connection.execute("ALTER TABLE cafeteria_purchases ADD COLUMN invoice_name TEXT DEFAULT ''")
	if "discount_amount" not in purch_cols:
		connection.execute("ALTER TABLE cafeteria_purchases ADD COLUMN discount_amount REAL NOT NULL DEFAULT 0.0")
	pitem_cols = {row["name"] for row in connection.execute("PRAGMA table_info(cafeteria_purchase_items)")}
	if "canonical_name" not in pitem_cols:
		connection.execute("ALTER TABLE cafeteria_purchase_items ADD COLUMN canonical_name TEXT DEFAULT ''")
	if "net_qty" not in pitem_cols:
		connection.execute("ALTER TABLE cafeteria_purchase_items ADD COLUMN net_qty REAL NOT NULL DEFAULT 0.0")
	if "net_unit" not in pitem_cols:
		connection.execute("ALTER TABLE cafeteria_purchase_items ADD COLUMN net_unit TEXT DEFAULT ''")
	if "discount_pct" not in pitem_cols:
		connection.execute("ALTER TABLE cafeteria_purchase_items ADD COLUMN discount_pct REAL NOT NULL DEFAULT 0.0")
	mplan_cols = {row["name"] for row in connection.execute("PRAGMA table_info(cafeteria_menu_plans)")}
	if "alt_menu_note" not in mplan_cols:
		connection.execute("ALTER TABLE cafeteria_menu_plans ADD COLUMN alt_menu_note TEXT DEFAULT ''")
	if "planned_portions" not in mplan_cols:
		connection.execute("ALTER TABLE cafeteria_menu_plans ADD COLUMN planned_portions INTEGER NOT NULL DEFAULT 0")
	dish_cols = {row["name"] for row in connection.execute("PRAGMA table_info(cafeteria_dishes)")}
	if "external_food_id" not in dish_cols:
		connection.execute("ALTER TABLE cafeteria_dishes ADD COLUMN external_food_id TEXT DEFAULT ''")
	if "kcal_100g" not in dish_cols:
		connection.execute("ALTER TABLE cafeteria_dishes ADD COLUMN kcal_100g REAL NOT NULL DEFAULT 0.0")
	if "carbs_100g" not in dish_cols:
		connection.execute("ALTER TABLE cafeteria_dishes ADD COLUMN carbs_100g REAL NOT NULL DEFAULT 0.0")
	if "protein_100g" not in dish_cols:
		connection.execute("ALTER TABLE cafeteria_dishes ADD COLUMN protein_100g REAL NOT NULL DEFAULT 0.0")
	if "fat_100g" not in dish_cols:
		connection.execute("ALTER TABLE cafeteria_dishes ADD COLUMN fat_100g REAL NOT NULL DEFAULT 0.0")
	if "brand_or_origin" not in dish_cols:
		connection.execute("ALTER TABLE cafeteria_dishes ADD COLUMN brand_or_origin TEXT DEFAULT ''")


# ==============================================================================
# 3. BÖLÜM 1: YEMEKLER BANKASI, MALZEMELER, KALORİ & ALERJEN MOTORU
# ==============================================================================

def compute_dish_nutrition_from_ingredients(ingredients: list[dict[str, Any]]) -> tuple[float, float, list[str]]:
	"""Malzeme satırlarından porsiyon toplam kalorisini, karbonhidratını ve benzersiz alerjenleri hesaplar."""
	tot_kcal = 0.0
	tot_carb = 0.0
	allergens: list[str] = []
	seen_al: set[str] = set()
	for ing in ingredients or []:
		if not isinstance(ing, dict):
			continue
		name = str(ing.get("ingredient_name") or ing.get("name") or "").strip()
		if not name:
			continue
		tot_kcal += max(0.0, _safe_float(ing.get("kcal_portion"), 0.0))
		tot_carb += max(0.0, _safe_float(ing.get("carbs_portion_g"), 0.0))
		al = _normalize_allergen_label(ing.get("allergen_tag") or "")
		if al and al not in seen_al:
			seen_al.add(al)
			allergens.append(al)
	return round(tot_kcal, 1), round(tot_carb, 1), allergens


def scale_edited_ingredients(
	baseline_rows: list[dict[str, Any]],
	edited_df: pd.DataFrame,
	*,
	auto_scale_nutrition: bool = True,
) -> list[dict[str, Any]]:
	"""
	Düzenlenen malzeme tablosunda kullanıcının yalnızca miktarı (amount) değiştirmesi hâlinde
	baz kalori ve karbonhidrat değerlerini oranlayarak günceller; doğrudan kalori yazılmışsa korur.
	"""
	base_by_idx = {i: r for i, r in enumerate(baseline_rows or [])}
	base_by_name = {_tr_fold(r.get("ingredient_name")): r for r in (baseline_rows or []) if r.get("ingredient_name")}
	out: list[dict[str, Any]] = []
	if edited_df is None or edited_df.empty:
		return out

	for r_idx, row in edited_df.iterrows():
		ing_name = str(row.get("Malzeme") or row.get("ingredient_name") or "").strip()
		if not ing_name or ing_name.lower() in {"nan", "none"}:
			continue
		amt = max(0.0, _safe_float(row.get("Miktar", row.get("amount")), 0.0))
		unit = str(row.get("Birim") or row.get("unit") or "g").strip() or "g"
		kcal = max(0.0, _safe_float(row.get("Kalori (kcal)", row.get("kcal_portion")), 0.0))
		carb = max(0.0, _safe_float(row.get("Karb (g)", row.get("carbs_portion_g")), 0.0))
		al_raw = row.get("Alerjen") if "Alerjen" in row else row.get("allergen_tag")
		al_tag = _normalize_allergen_label(al_raw)

		if auto_scale_nutrition:
			orig = base_by_name.get(_tr_fold(ing_name)) or base_by_idx.get(r_idx)
			if isinstance(orig, dict):
				old_amt = _safe_float(orig.get("amount"), 0.0)
				old_kcal = _safe_float(orig.get("kcal_portion"), 0.0)
				old_carb = _safe_float(orig.get("carbs_portion_g"), 0.0)
				old_unit = str(orig.get("unit") or "g").strip()
				if old_amt > 0 and amt > 0 and unit == old_unit and abs(amt - old_amt) > 1e-6:
					# Kullanıcı kaloriyi ayrıca elle değiştirmediyse oranla
					if abs(kcal - old_kcal) < 0.05 and old_kcal > 0:
						kcal = round(old_kcal * (amt / old_amt), 1)
					if abs(carb - old_carb) < 0.05 and old_carb > 0:
						carb = round(old_carb * (amt / old_amt), 1)

		out.append({
			"ingredient_name": ing_name,
			"amount": round(amt, 2),
			"unit": unit,
			"kcal_portion": round(kcal, 1),
			"carbs_portion_g": round(carb, 1),
			"allergen_tag": al_tag,
		})
	return out


def upsert_dish_with_ingredients(
	connect_db_fn: Callable[[], sqlite3.Connection],
	*,
	dish_id: int | None = None,
	name: str,
	category: str = "Ana Yemek",
	portion_g: float = 250.0,
	ingredients: list[dict[str, Any]] | None = None,
	protein_g: float = 0.0,
	fat_g: float = 0.0,
	manual_kcal: float | None = None,
	manual_carbs_g: float | None = None,
	extra_allergens: list[str] | None = None,
	recipe_notes: str = "",
	source: str = "manual",
) -> int:
	"""Yemeği ve malzeme kalemlerini kaydeder; toplam kalori ve alerjen listesini hesaplar."""
	clean_name = re.sub(r"\s+", " ", str(name or "").strip())
	if not clean_name:
		raise ValueError("Yemek adı boş bırakılamaz.")
	ing_list = ingredients or []
	calc_kcal, calc_carb, calc_allergens = compute_dish_nutrition_from_ingredients(ing_list)
	final_kcal = round(float(manual_kcal), 1) if (manual_kcal is not None and not ing_list) else (calc_kcal if ing_list else round(float(manual_kcal or 0.0), 1))
	final_carb = round(float(manual_carbs_g), 1) if (manual_carbs_g is not None and not ing_list) else (calc_carb if ing_list else round(float(manual_carbs_g or 0.0), 1))

	all_allergens = list(calc_allergens)
	for ea in (extra_allergens or []):
		norm_ea = _normalize_allergen_label(ea)
		if norm_ea and norm_ea not in all_allergens:
			all_allergens.append(norm_ea)

	now_iso = datetime.now().isoformat(timespec="minutes")
	with connect_db_fn() as conn:
		ensure_cafeteria_tables(conn)
		existing = None
		if dish_id is not None:
			existing = conn.execute("SELECT id FROM cafeteria_dishes WHERE id=?", (int(dish_id),)).fetchone()
		if existing is None:
			existing = conn.execute(
				"SELECT id FROM cafeteria_dishes WHERE lower(trim(name))=lower(trim(?))",
				(clean_name,),
			).fetchone()

		if existing:
			target_id = int(existing["id"])
			conn.execute(
				"""UPDATE cafeteria_dishes
				   SET name=?, category=?, portion_g=?, total_kcal=?, carbs_g=?, protein_g=?, fat_g=?,
				       allergens_json=?, recipe_notes=?, source=?, updated_at=?
				   WHERE id=?""",
				(
					clean_name,
					str(category or "Ana Yemek"),
					max(0.0, float(portion_g or 0.0)),
					final_kcal,
					final_carb,
					max(0.0, float(protein_g or 0.0)),
					max(0.0, float(fat_g or 0.0)),
					json.dumps(all_allergens, ensure_ascii=False),
					str(recipe_notes or "").strip(),
					str(source or "manual"),
					now_iso,
					target_id,
				),
			)
			conn.execute("DELETE FROM cafeteria_dish_ingredients WHERE dish_id=?", (target_id,))
		else:
			cur = conn.execute(
				"""INSERT INTO cafeteria_dishes(
					name, category, portion_g, total_kcal, carbs_g, protein_g, fat_g,
					allergens_json, recipe_notes, source, created_at, updated_at
				) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)""",
				(
					clean_name,
					str(category or "Ana Yemek"),
					max(0.0, float(portion_g or 0.0)),
					final_kcal,
					final_carb,
					max(0.0, float(protein_g or 0.0)),
					max(0.0, float(fat_g or 0.0)),
					json.dumps(all_allergens, ensure_ascii=False),
					str(recipe_notes or "").strip(),
					str(source or "manual"),
					now_iso,
					now_iso,
				),
			)
			target_id = int(cur.lastrowid)

		for idx, ing in enumerate(ing_list):
			if not isinstance(ing, dict):
				continue
			iname = str(ing.get("ingredient_name") or ing.get("name") or "").strip()
			if not iname:
				continue
			conn.execute(
				"""INSERT INTO cafeteria_dish_ingredients(
					dish_id, ingredient_name, amount, unit, kcal_portion, carbs_portion_g, allergen_tag, sort_order
				) VALUES (?, ?, ?, ?, ?, ?, ?, ?)""",
				(
					target_id,
					iname,
					max(0.0, _safe_float(ing.get("amount"), 0.0)),
					str(ing.get("unit") or "g").strip() or "g",
					max(0.0, _safe_float(ing.get("kcal_portion"), 0.0)),
					max(0.0, _safe_float(ing.get("carbs_portion_g"), 0.0)),
					_normalize_allergen_label(ing.get("allergen_tag") or ""),
					idx,
				),
			)
	recalculate_menu_plans_for_dish(connect_db_fn, target_id)
	return target_id


def parse_custom_dish_entries(raw_text: str) -> list[dict[str, Any]]:
	"""
	Serbest metin yemek satırlarını ayrıştırır (köşeli parantez içindeki virgülleri korur).
	Örnek: 'Tam Buğday Ekmek [130 kcal, 24g karb, gluten], Mevsim Salata'
	"""
	out: list[dict[str, Any]] = []
	for part in re.split(r",(?![^\[]*\])", str(raw_text or "")):
		chunk = part.strip()
		if not chunk:
			continue
		kcal_v, carb_v, al_v = 0.0, 0.0, ""
		m = re.search(r"\[([^\]]+)\]\s*$", chunk)
		name_clean = chunk
		if m:
			name_clean = chunk[:m.start()].strip()
			meta_s = m.group(1)
			mk = re.search(r"(\d+(?:[.,]\d+)?)\s*kcal", meta_s, flags=re.IGNORECASE)
			mc = re.search(r"(\d+(?:[.,]\d+)?)\s*g?\s*karb", meta_s, flags=re.IGNORECASE)
			if mk:
				kcal_v = round(_safe_float(mk.group(1), 0.0), 1)
			if mc:
				carb_v = round(_safe_float(mc.group(1), 0.0), 1)
			rem = re.sub(r"\d+(?:[.,]\d+)?\s*(?:kcal|g?\s*karb\w*)", "", meta_s, flags=re.IGNORECASE)
			for tok in re.split(r"[;|/]+", rem):
				tok_n = _normalize_allergen_label(tok.strip(" ,."))
				if tok_n in ALLERGEN_BADGE_MAP:
					al_v = tok_n
					break
		if name_clean:
			out.append({"name": name_clean, "kcal": kcal_v, "carbs_g": carb_v, "allergen": al_v})
	return out


def upsert_quick_dish_from_plan_item(
	connect_db_fn: Callable[[], sqlite3.Connection],
	item: dict[str, Any],
	*,
	category: str = "Ana Yemek",
) -> int | None:
	"""Menü planında veya AI çıktısında geçen yeni yemeği bankada yoksa temel besin değerleriyle ekler."""
	nm = re.sub(r"\s+", " ", str(item.get("name") or "").strip())
	if not nm:
		return None
	with connect_db_fn() as conn:
		ensure_cafeteria_tables(conn)
		ex = conn.execute("SELECT id FROM cafeteria_dishes WHERE lower(trim(name))=lower(trim(?))", (nm,)).fetchone()
		if ex:
			return int(ex["id"])
	kcal = max(0.0, _safe_float(item.get("kcal"), 0.0))
	carb = max(0.0, _safe_float(item.get("carbs_g"), 0.0))
	al_raw = str(item.get("allergen") or "")
	extras = [_normalize_allergen_label(a) for a in re.split(r"[,;/]+", al_raw) if _normalize_allergen_label(a)]
	return upsert_dish_with_ingredients(
		connect_db_fn,
		name=nm,
		category=category,
		portion_g=250.0,
		ingredients=[],
		manual_kcal=kcal,
		manual_carbs_g=carb,
		extra_allergens=extras,
		recipe_notes="Menü planından otomatik eklendi",
		source="ai",
	)


def infer_dish_category_from_name(dish_name: str, meal_slot: str = "") -> str:
	"""Yemek adı ve öğün bilgisinden Yemekler Bankası kategorisini tahmin eder."""
	nf = _tr_fold(dish_name)
	sf = _tr_fold(meal_slot)
	if any(w in nf for w in ("corba", "tarhana", "ezogelin", "yayla", "mercimek corba", "brokoli corba", "domates corba")):
		return "Çorba"
	if any(w in nf for w in ("ayran", "komposto", "hosaf", "salgam", "meyve suyu", "limonata", "kefir", "sut ", " sut")):
		return "İçecek"
	if any(w in nf for w in ("salata", "cacik", "yogurt", "piyaz", "ezme", "haydari", "tursu", "coban", "mevsim", "kisir")):
		return "Salata / Meze / Yoğurt"
	if any(w in nf for w in ("pilav", "bulgur", "makarna", "spagetti", "eriste", "borek", "manti", "kuskus", "sehriye", "su boregi")):
		return "Pilav / Makarna / Börek"
	if any(w in nf for w in ("tatli", "sutlac", "revani", "baklava", "irmik", "puding", "asure", "kemalpasa", "sekerpare", "helva", "elma", "muz", "mandalina", "portakal", "uzum", "armut", "karpuz", "kavun", "cilek", "kiraz", "seftali", "erik", "meyve")):
		return "Tatlı / Meyve"
	if any(w in nf for w in ("ekmek", "lavas", "pide", "roll", "bazlama", "galeta")):
		return "Ekmek / Diğer"
	if any(w in sf for w in ("kahvalti", "sahur", "kusluk")) or any(w in nf for w in ("peynir", "zeytin", "recel", "bal", "omlet", "menemen", "haslanmis yumurta", "simit", "pogaca", "acma")):
		return "Kahvaltılık"
	return "Ana Yemek"


def register_missing_dish_to_bank(
	connect_db_fn: Callable[[], sqlite3.Connection],
	item: dict[str, Any] | str,
	*,
	meal_slot: str = "",
	is_ai_on: bool = False,
	api_key: str = "",
	model: str = "",
) -> tuple[int, bool, bool]:
	"""Menüye girilen yeni yemeği Yemekler Bankasında arar; yoksa kaydedip AI açıksa malzeme/besin bilgilerini otomatik doldurur.
	Dönüş: (dish_id, yeni_olusturuldu_mu, ai_ile_dolduruldu_mu)
	"""
	if isinstance(item, dict):
		nm = str(item.get("name") or "").strip()
		hint_kcal = max(0.0, _safe_float(item.get("kcal"), 0.0))
		hint_carb = max(0.0, _safe_float(item.get("carbs_g"), 0.0))
		al_raw = str(item.get("allergen") or "")
	else:
		nm = str(item or "").strip()
		hint_kcal, hint_carb, al_raw = 0.0, 0.0, ""
	if not nm:
		return 0, False, False

	target_fold = _tr_fold(nm)
	with connect_db_fn() as conn:
		ensure_cafeteria_tables(conn)
		ex = conn.execute("SELECT id, name FROM cafeteria_dishes").fetchall()
		for r in ex:
			if _tr_fold(r["name"]) == target_fold:
				return int(r["id"]), False, False

	cat = infer_dish_category_from_name(nm, meal_slot=meal_slot)
	extra_als = [_normalize_allergen_label(a) for a in re.split(r"[,;/]+", al_raw) if _normalize_allergen_label(a)]

	if is_ai_on and str(api_key or "").strip():
		try:
			ok_ai, res_ai, _used_m = gai.generate_dish_ingredients_and_nutrition_with_gemini(
				api_key=api_key,
				model=model,
				dish_name=nm,
				category=cat,
				extra_notes=f"{meal_slot} menüsünden otomatik eklendi" if meal_slot else "",
			)
			if ok_ai and isinstance(res_ai, dict):
				ings_ai = res_ai.get("ingredients") or []
				port_g = max(20.0, _safe_float(res_ai.get("portion_g"), 250.0))
				prot_g = max(0.0, _safe_float(res_ai.get("protein_g"), 0.0))
				fat_g = max(0.0, _safe_float(res_ai.get("fat_g"), 0.0))
				rec_n = str(res_ai.get("recipe_notes") or "Menü planından AI ile otomatik oluşturuldu").strip()
				new_id = upsert_dish_with_ingredients(
					connect_db_fn,
					name=nm,
					category=cat,
					portion_g=port_g,
					ingredients=ings_ai,
					manual_kcal=hint_kcal,
					manual_carbs_g=hint_carb,
					protein_g=prot_g,
					fat_g=fat_g,
					extra_allergens=extra_als,
					recipe_notes=rec_n,
					source="ai",
				)
				return int(new_id), True, True
		except Exception:
			pass

	new_id = upsert_dish_with_ingredients(
		connect_db_fn,
		name=nm,
		category=cat,
		portion_g=250.0,
		ingredients=[],
		manual_kcal=hint_kcal,
		manual_carbs_g=hint_carb,
		extra_allergens=extra_als,
		recipe_notes="Menü planından otomatik eklendi",
		source="manual",
	)
	return int(new_id), True, False


def get_all_dishes(connect_db_fn: Callable[[], sqlite3.Connection]) -> list[dict[str, Any]]:
	with connect_db_fn() as conn:
		ensure_cafeteria_tables(conn)
		rows = conn.execute("SELECT * FROM cafeteria_dishes ORDER BY category ASC, name ASC").fetchall()
		ing_rows = conn.execute("SELECT * FROM cafeteria_dish_ingredients ORDER BY dish_id ASC, sort_order ASC, id ASC").fetchall()

	ings_by_dish: dict[int, list[dict[str, Any]]] = {}
	for ir in ing_rows:
		d_ir = dict(ir)
		ings_by_dish.setdefault(int(d_ir["dish_id"]), []).append(d_ir)

	out: list[dict[str, Any]] = []
	for r in rows:
		d = dict(r)
		try:
			d["allergens"] = json.loads(d.get("allergens_json") or "[]")
		except Exception:
			d["allergens"] = []
		d["ingredients"] = ings_by_dish.get(int(d["id"]), [])
		out.append(d)
	out.sort(key=lambda item: ui.tr_alpha_sort_key(item.get("name")))
	return out


def find_existing_cafeteria_dish(
	connect_db_fn: Callable[[], sqlite3.Connection],
	dish_name: str,
	external_food_id: str = "",
) -> dict[str, Any] | None:
	"""Yemekhane listesinde aynı harici kimlik (external_food_id) veya Türkçe duyarsız aynı adla kayıtlı yemek var mı kontrol eder."""
	clean_nm = re.sub(r"\s+", " ", str(dish_name or "").strip())
	ext_id = str(external_food_id or "").strip()
	target_fold = _tr_fold(clean_nm)
	with connect_db_fn() as conn:
		ensure_cafeteria_tables(conn)
		rows = conn.execute("SELECT * FROM cafeteria_dishes").fetchall()
	if ext_id:
		for r in rows:
			d = dict(r)
			if str(d.get("external_food_id") or "").strip() == ext_id:
				try:
					d["allergens"] = json.loads(d.get("allergens_json") or "[]")
				except Exception:
					d["allergens"] = []
				return d
	if target_fold:
		for r in rows:
			d = dict(r)
			if _tr_fold(d.get("name")) == target_fold:
				try:
					d["allergens"] = json.loads(d.get("allergens_json") or "[]")
				except Exception:
					d["allergens"] = []
				return d
	return None


def import_library_food_to_cafeteria(
	connect_db_fn: Callable[[], sqlite3.Connection],
	library_item: dict[str, Any],
	*,
	portion_g: float,
	category: str = "",
	custom_name: str = "",
	extra_allergens: list[str] | None = None,
	overwrite_existing: bool = False,
) -> dict[str, Any]:
	"""Yemek Kütüphanesinden seçilen yemeği porsiyon gramajına göre oranlayarak cafeteria_dishes tablosuna kaydeder."""
	final_name = re.sub(r"\s+", " ", str(custom_name or library_item.get("name") or "").strip())
	if not final_name:
		return {"ok": False, "status": "invalid", "error": "Yemek adı boş bırakılamaz.", "dish_id": 0}

	ext_id = str(library_item.get("external_id") or "").strip()
	existing = find_existing_cafeteria_dish(connect_db_fn, final_name, ext_id)
	if existing is not None and not overwrite_existing:
		return {
			"ok": False,
			"status": "duplicate",
			"existing_dish": existing,
			"dish_id": int(existing["id"]),
			"error": f"'{existing['name']}' adlı yemek zaten Yemekhane Listesinde kayıtlı.",
		}

	eff_portion = max(1.0, round(_safe_float(portion_g, 100.0), 1))
	factor = eff_portion / 100.0
	k100 = max(0.0, _safe_float(library_item.get("kcal_100g"), 0.0))
	c100 = max(0.0, _safe_float(library_item.get("carbs_100g"), 0.0))
	p100 = max(0.0, _safe_float(library_item.get("protein_100g"), 0.0))
	f100 = max(0.0, _safe_float(library_item.get("fat_100g"), 0.0))

	tot_kcal = round(k100 * factor, 1)
	tot_carb = round(c100 * factor, 1)
	tot_prot = round(p100 * factor, 1)
	tot_fat = round(f100 * factor, 1)

	merged_allergens: list[str] = []
	seen_als: set[str] = set()
	raw_als = list(library_item.get("allergens") or []) if extra_allergens is None else list(extra_allergens)
	for al_raw in raw_als:
		norm_al = _normalize_allergen_label(al_raw)
		if norm_al and norm_al not in seen_als:
			seen_als.add(norm_al)
			merged_allergens.append(norm_al)

	eff_cat = str(category or "").strip()
	if eff_cat not in DISH_CATEGORIES:
		eff_cat = infer_dish_category_from_name(final_name)

	src_code = str(library_item.get("source_code") or "library_local").strip()
	src_label = str(library_item.get("source_label") or "Yemek Kütüphanesi").strip()
	brand_s = str(library_item.get("brand_or_origin") or "").strip()
	notes_s = (
		f"Kaynak: {src_label}"
		+ (f" ({brand_s})" if brand_s else "")
		+ f" · 100g baz: {k100:g} kcal, {c100:g}g Karb, {p100:g}g Prot, {f100:g}g Yağ"
	)

	saved_id = upsert_dish_with_ingredients(
		connect_db_fn,
		dish_id=int(existing["id"]) if existing is not None else None,
		name=final_name,
		category=eff_cat,
		portion_g=eff_portion,
		ingredients=[],
		protein_g=tot_prot,
		fat_g=tot_fat,
		manual_kcal=tot_kcal,
		manual_carbs_g=tot_carb,
		extra_allergens=merged_allergens,
		recipe_notes=notes_s,
		source=src_code,
	)

	with connect_db_fn() as conn:
		ensure_cafeteria_tables(conn)
		conn.execute(
			"""UPDATE cafeteria_dishes
			   SET external_food_id=?, kcal_100g=?, carbs_100g=?, protein_100g=?, fat_g=?, fat_100g=?, brand_or_origin=?
			   WHERE id=?""",
			(ext_id, round(k100, 1), round(c100, 1), round(p100, 1), tot_fat, round(f100, 1), brand_s, int(saved_id)),
		)

	return {
		"ok": True,
		"status": "updated" if existing is not None else "inserted",
		"dish_id": int(saved_id),
		"name": final_name,
		"portion_g": eff_portion,
		"total_kcal": tot_kcal,
		"carbs_g": tot_carb,
		"protein_g": tot_prot,
		"fat_g": tot_fat,
		"allergens": merged_allergens,
	}


def delete_dish_by_id(connect_db_fn: Callable[[], sqlite3.Connection], dish_id: int) -> None:
	with connect_db_fn() as conn:
		ensure_cafeteria_tables(conn)
		conn.execute("DELETE FROM cafeteria_dishes WHERE id=?", (int(dish_id),))


def match_allergens_against_school(
	connect_db_fn: Callable[[], sqlite3.Connection],
	allergens: list[str],
) -> list[dict[str, str]]:
	"""Verilen alerjen listesini revir alerji/çölyak/kronik/özel diyet profilleri ve yemekhane aboneleriyle çapraz eşler."""
	norm_als = [_normalize_allergen_label(a) for a in (allergens or []) if _normalize_allergen_label(a)]
	if not norm_als:
		return []

	hits: list[dict[str, str]] = []
	seen_keys: set[tuple[str, str]] = set()
	with connect_db_fn() as conn:
		ensure_cafeteria_tables(conn)
		try:
			stu_rows = conn.execute(
				"""SELECT s.id, s.full_name, COALESCE(c.name, '—') AS class_name,
				          TRIM(
				              COALESCE(hp.allergies, '') || ' ' ||
				              COALESCE(hp.chronic_conditions, '') || ' ' ||
				              COALESCE(hp.dietary_swallowing_notes, '')
				          ) AS combined_risk,
				          COALESCE(hp.allergies, '') AS allergies,
				          COALESCE(hp.chronic_conditions, '') AS chronic_conditions,
				          COALESCE(hp.dietary_swallowing_notes, '') AS dietary_swallowing_notes
				   FROM students s
				   JOIN health_profiles hp ON hp.student_id = s.id
				   LEFT JOIN classes c ON c.id = s.class_id
				   WHERE TRIM(COALESCE(hp.allergies, '') || COALESCE(hp.chronic_conditions, '') || COALESCE(hp.dietary_swallowing_notes, '')) != ''"""
			).fetchall()
		except Exception:
			stu_rows = []
		try:
			diner_rows = conn.execute(
				"""SELECT id, full_name, COALESCE(class_or_dept, role_type) AS class_name,
				          allergies_override AS combined_risk
				   FROM cafeteria_diners
				   WHERE is_active=1 AND TRIM(COALESCE(allergies_override, '')) != ''"""
			).fetchall()
		except Exception:
			diner_rows = []

	def _scan(rows_in: list[Any], src_label: str) -> None:
		for r in rows_in:
			al_txt = _tr_fold(r["combined_risk"])
			if not al_txt or al_txt in {"yok", "bilinmiyor", "-"}:
				continue
			matched_als: list[str] = []
			for al in norm_als:
				syns = _ALLERGEN_SYNONYMS.get(al, (_tr_fold(al),))
				if any(_tr_fold(sy) in al_txt for sy in syns):
					matched_als.append(al)
			if matched_als:
				key = (str(r["full_name"]), ", ".join(matched_als))
				if key not in seen_keys:
					seen_keys.add(key)
					raw_detail = str(r["combined_risk"]).strip()
					hits.append({
						"full_name": str(r["full_name"]),
						"class_name": str(r["class_name"] or "—"),
						"allergies": raw_detail,
						"matched": ", ".join(matched_als),
						"source_type": src_label,
					})

	_scan(stu_rows, "Revir Profili")
	_scan(diner_rows, "Yemekhane Abone")
	return hits


def get_diabetic_students_for_menu(connect_db_fn: Callable[[], sqlite3.Connection]) -> list[dict[str, Any]]:
	"""Okuldaki aktif Tip 1 / takipli diyabet öğrencilerini döndürür."""
	with connect_db_fn() as conn:
		try:
			rows = conn.execute(
				"""SELECT s.id, s.full_name, COALESCE(c.name, '—') AS class_name,
				          dp.diabetes_type, dp.icr_lunch
				   FROM students s
				   JOIN diabetes_profiles dp ON dp.student_id = s.id
				   LEFT JOIN classes c ON c.id = s.class_id
				   WHERE COALESCE(dp.is_diabetic, 0) = 1
				   ORDER BY c.name ASC, s.full_name ASC"""
			).fetchall()
			return [dict(r) for r in rows]
		except Exception:
			return []


def get_clinical_nutrition_risk_summary(
	connect_db_fn: Callable[[], sqlite3.Connection],
	*,
	mask_fn: Callable[[Any, str], str] | None = None,
) -> dict[str, Any]:
	"""AI güvenlik denetimi ve planlayıcı için KVKK-uyumlu klinik beslenme risk özeti çıkarır."""
	allergic_hits = match_allergens_against_school(connect_db_fn, [a for a in TR_ALLERGEN_OPTIONS if a])
	diabetic_list = get_diabetic_students_for_menu(connect_db_fn)
	swallow_notes: list[dict[str, str]] = []
	with connect_db_fn() as conn:
		try:
			rows = conn.execute(
				"""SELECT s.full_name, COALESCE(c.name, '—') AS class_name, hp.dietary_swallowing_notes
				   FROM students s
				   JOIN health_profiles hp ON hp.student_id = s.id
				   LEFT JOIN classes c ON c.id = s.class_id
				   WHERE TRIM(COALESCE(hp.dietary_swallowing_notes, '')) != ''"""
			).fetchall()
			for r in rows:
				nm = mask_fn(r["full_name"], "name") if callable(mask_fn) else f"{str(r['full_name']).split()[0][0]}***"
				swallow_notes.append({"person": nm, "class": str(r["class_name"]), "note": str(r["dietary_swallowing_notes"])})
		except Exception:
			pass
	return {
		"allergic_or_celiac_count": len(allergic_hits),
		"allergic_or_celiac_groups": sorted({m.strip() for h in allergic_hits for m in h["matched"].split(",") if m.strip()}),
		"allergic_sample_classes": [f"{h['class_name']} ({h['matched']})" for h in allergic_hits[:20]],
		"diabetic_student_count": len(diabetic_list),
		"diabetic_classes": [d["class_name"] for d in diabetic_list[:20]],
		"special_diet_notes": swallow_notes[:15],
	}


# ==============================================================================
# 4. BÖLÜM 2: İŞ GÜNLERİ, ÖĞÜN BAZLI MENÜ PLANLAYICI & A4 ÇIKTI MOTORU
# ==============================================================================

def get_month_workdays_info(
	connect_db_fn: Callable[[], sqlite3.Connection],
	year_month: str,
	*,
	include_weekends: bool = False,
	treat_half_day_as_workday: bool = True,
	service_weekdays: set[int] | None = None,
) -> list[dict[str, Any]]:
	"""Seçili ayın günlerini okul takvimindeki tatillere ve yemekhane haftalık çalışma günlerine göre sınıflandırır."""
	ym_clean = str(year_month or date.today().strftime("%Y-%m"))[:7]
	yy, mm = [int(x) for x in ym_clean.split("-")]
	try:
		import school_calendar as scal
		scal.ensure_year_builtin_holidays_seeded(yy, connect_db_fn)
	except Exception:
		pass

	events_by_date: dict[str, list[dict[str, Any]]] = {}
	cfg_map: dict[str, str] = {}
	with connect_db_fn() as conn:
		ensure_cafeteria_tables(conn)
		try:
			rows = conn.execute(
				"SELECT event_date, title, category, is_civil_holiday, is_half_day FROM calendar_events WHERE event_date LIKE ?",
				(f"{ym_clean}-%",),
			).fetchall()
			for r in rows:
				d_k = str(r["event_date"])[:10]
				events_by_date.setdefault(d_k, []).append(dict(r))
		except Exception:
			pass
		try:
			for s_r in conn.execute("SELECT key, value FROM app_settings WHERE key LIKE 'cafeteria_%'").fetchall():
				cfg_map[str(s_r["key"])] = str(s_r["value"])
		except Exception:
			pass

	active_wds = set(service_weekdays) if service_weekdays is not None else parse_service_schedule_from_cfg(cfg_map)["weekdays_set"]

	_, num_days = calendar.monthrange(yy, mm)
	out: list[dict[str, Any]] = []
	for d_num in range(1, num_days + 1):
		d_obj = date(yy, mm, d_num)
		d_iso = d_obj.isoformat()
		wd = d_obj.weekday()
		is_wknd = wd >= 5
		evs = events_by_date.get(d_iso, [])
		full_hol_titles = [
			str(e.get("title") or "Resmi Tatil")
			for e in evs
			if (bool(e.get("is_civil_holiday")) and not bool(e.get("is_half_day")))
			or str(e.get("category") or "") == "secim_idari_tatil"
		]
		half_titles = [str(e.get("title") or "Yarım Gün") for e in evs if bool(e.get("is_half_day"))]
		is_holiday = bool(full_hol_titles)
		is_half = bool(half_titles)
		is_service_day = include_weekends or (wd in active_wds)
		is_work = is_service_day and (not is_holiday) and (treat_half_day_as_workday or not is_half)
		out.append({
			"date_iso": d_iso,
			"day_num": d_num,
			"weekday": wd,
			"weekday_name": TR_WEEKDAYS_SHORT.get(wd, ""),
			"iso_week": d_obj.isocalendar()[1],
			"is_weekend": is_wknd,
			"is_holiday": is_holiday,
			"is_half_day": is_half,
			"holiday_title": ", ".join(full_hol_titles or half_titles),
			"is_workday": is_work,
		})
	return out


_DIABETES_SLOT_MAP: dict[str, str] = {
	"Sabah Kahvaltısı": "Kahvaltı",
	"Kuşluk Ara Öğünü": "İkindi / Ara Öğün",
	"Brunch": "Kahvaltı",
	"Öğle Yemeği": "Öğle Yemeği",
	"İkindi Ara Öğünü": "İkindi / Ara Öğün",
	"Akşam Yemeği": "Akşam Yemeği",
	"Gece Ara Öğünü": "Sahur / Gece",
	"İftar": "Akşam Yemeği",
	"Sahur": "Sahur / Gece",
}


def _resolve_diabetes_slot_type(
	connect_db_fn: Callable[[], sqlite3.Connection] | None,
	meal_slot: str,
) -> str:
	slot_s = str(meal_slot or "Öğle Yemeği").strip() or "Öğle Yemeği"
	if slot_s in _DIABETES_SLOT_MAP:
		return _DIABETES_SLOT_MAP[slot_s]
	cfg = _load_app_cfg_from_db(connect_db_fn)
	d_map = parse_custom_meal_slots_config(cfg).get("diabetes_slot_map") or {}
	return str(d_map.get(slot_s) or _DIABETES_SLOT_MAP.get(slot_s, slot_s))


def _delete_synced_diabetes_slot(
	connect_db_fn: Callable[[], sqlite3.Connection],
	plan_date: str,
	meal_slot: str | None = None,
) -> None:
	"""Yemekhaneden senkronize edilmiş diyabet okul menüsü kaydını güvenle siler."""
	p_dt = str(plan_date).strip()[:10]
	with connect_db_fn() as conn:
		try:
			idm.ensure_diabetes_tables(conn)
			if meal_slot:
				m_type = _resolve_diabetes_slot_type(connect_db_fn, meal_slot)
				conn.execute(
					"DELETE FROM school_meal_menus WHERE menu_date=? AND meal_type=? AND source_note LIKE 'Yemekhane%'",
					(p_dt, m_type),
				)
			else:
				conn.execute(
					"DELETE FROM school_meal_menus WHERE menu_date=? AND source_note LIKE 'Yemekhane%'",
					(p_dt,),
				)
		except Exception:
			pass


def _compute_menu_slot_totals(
	conn: sqlite3.Connection,
	d_ids: list[int],
	cust: list[dict[str, Any]],
) -> tuple[float, float, list[str], list[dict[str, Any]]]:
	"""Yemek ID'leri ve serbest öğelerden toplam kalori, karbonhidrat, alerjen ve diyabet öğelerini hesaplar."""
	tot_kcal = 0.0
	tot_carb = 0.0
	allergens: list[str] = []
	seen_al: set[str] = set()
	diabetes_items: list[dict[str, Any]] = []

	if d_ids:
		ph = ",".join("?" for _ in d_ids)
		d_rows = conn.execute(f"SELECT * FROM cafeteria_dishes WHERE id IN ({ph})", d_ids).fetchall()
		by_id = {int(r["id"]): dict(r) for r in d_rows}
		for did in d_ids:
			dr = by_id.get(did)
			if not dr:
				continue
			tot_kcal += _safe_float(dr.get("total_kcal"), 0.0)
			tot_carb += _safe_float(dr.get("carbs_g"), 0.0)
			diabetes_items.append({
				"name": str(dr["name"]),
				"portion": f"{_safe_float(dr.get('portion_g'), 250.0):g}g ({_safe_float(dr.get('total_kcal'), 0.0):g} kcal)",
				"carbs_g": round(_safe_float(dr.get("carbs_g"), 0.0), 1),
			})
			try:
				for a in json.loads(dr.get("allergens_json") or "[]"):
					na = _normalize_allergen_label(a)
					if na and na not in seen_al:
						seen_al.add(na)
						allergens.append(na)
			except Exception:
				pass

	for ci in cust:
		ck = max(0.0, _safe_float(ci.get("kcal"), 0.0))
		cc = max(0.0, _safe_float(ci.get("carbs_g"), 0.0))
		tot_kcal += ck
		tot_carb += cc
		diabetes_items.append({
			"name": str(ci.get("name") or "").strip(),
			"portion": str(ci.get("portion") or "1 porsiyon"),
			"carbs_g": round(cc, 1),
		})
		na = _normalize_allergen_label(ci.get("allergen"))
		if na and na not in seen_al:
			seen_al.add(na)
			allergens.append(na)

	return round(tot_kcal, 1), round(tot_carb, 1), allergens, diabetes_items


def recalculate_menu_plans_for_dish(
	connect_db_fn: Callable[[], sqlite3.Connection],
	dish_id: int,
) -> int:
	"""Bir yemek güncellendiğinde o yemeği içeren tüm planlı menülerin kalori/karb/alerjen özetini yeniler."""
	to_resync: list[tuple[str, str, list[dict[str, Any]]]] = []
	updated = 0
	with connect_db_fn() as conn:
		ensure_cafeteria_tables(conn)
		rows = conn.execute("SELECT * FROM cafeteria_menu_plans").fetchall()
		now_iso = datetime.now().isoformat(timespec="minutes")
		for r in rows:
			try:
				d_ids = [int(x) for x in json.loads(r["dish_ids_json"] or "[]")]
			except Exception:
				d_ids = []
			if int(dish_id) not in d_ids:
				continue
			try:
				cust = json.loads(r["custom_items_json"] or "[]")
			except Exception:
				cust = []
			tot_k, tot_c, als, diab_items = _compute_menu_slot_totals(conn, d_ids, cust)
			conn.execute(
				"""UPDATE cafeteria_menu_plans
				   SET total_kcal=?, total_carbs_g=?, allergens_json=?, updated_at=?
				   WHERE id=?""",
				(tot_k, tot_c, json.dumps(als, ensure_ascii=False), now_iso, int(r["id"])),
			)
			updated += 1
			if r["synced_to_diabetes"] and diab_items:
				to_resync.append((str(r["plan_date"])[:10], str(r["meal_slot"]), diab_items))

	for p_date, slot, diab_items in to_resync:
		idm.upsert_school_meal_menu(
			connect_db_fn,
			p_date,
			_resolve_diabetes_slot_type(connect_db_fn, slot),
			diab_items,
			source_note="Yemekhane Planı Senkronizasyonu",
		)
	return updated


def resolve_default_meal_portions(
	connect_db_fn: Callable[[], sqlite3.Connection],
	app_cfg: dict[str, Any] | None = None,
) -> int:
	"""Varsayılan günlük porsiyon / kişi sayısını ayarlardan veya aktif abone sayısından çözümler."""
	if isinstance(app_cfg, dict):
		raw_p = str(app_cfg.get("cafeteria_default_portions") or "").strip()
		if raw_p.isdigit() and int(raw_p) > 0:
			return int(raw_p)
	else:
		try:
			with connect_db_fn() as conn:
				r = conn.execute("SELECT value FROM app_settings WHERE key='cafeteria_default_portions'").fetchone()
				if r and str(r[0] or "").strip().isdigit() and int(str(r[0]).strip()) > 0:
					return int(str(r[0]).strip())
		except Exception:
			pass
	return max(1, len(get_diners(connect_db_fn, active_only=True)))


def upsert_menu_plan_slot(
	connect_db_fn: Callable[[], sqlite3.Connection],
	*,
	plan_date: str,
	meal_slot: str = "Öğle Yemeği",
	dish_ids: list[int] | None = None,
	custom_items: list[dict[str, Any]] | None = None,
	notes: str = "",
	alt_menu_note: str | None = None,
	planned_portions: int | None = None,
	sync_to_diabetes: bool = False,
) -> dict[str, Any]:
	"""Belirli tarih ve öğün slotuna yemek listesini kaydeder; boşsa slottaki kaydı ve bağlı diyabet kaydını temizler."""
	p_date = str(plan_date).strip()[:10]
	ym = p_date[:7]
	slot = str(meal_slot or "Öğle Yemeği").strip() or "Öğle Yemeği"
	d_ids = [int(x) for x in (dish_ids or []) if str(x).isdigit()]
	cust = [c for c in (custom_items or []) if isinstance(c, dict) and str(c.get("name") or "").strip()]

	if not d_ids and not cust:
		delete_menu_plan_slot(connect_db_fn, p_date, slot)
		return {"plan_date": p_date, "meal_slot": slot, "total_kcal": 0.0, "total_carbs_g": 0.0, "allergens": [], "items": [], "alt_menu_note": "", "planned_portions": 0}

	with connect_db_fn() as conn:
		ensure_cafeteria_tables(conn)
		tot_kcal, tot_carb, allergens, diabetes_items = _compute_menu_slot_totals(conn, d_ids, cust)
		ex_row = conn.execute(
			"SELECT alt_menu_note, planned_portions FROM cafeteria_menu_plans WHERE plan_date=? AND meal_slot=?",
			(p_date, slot),
		).fetchone()
		if alt_menu_note is None:
			eff_alt_note = str(ex_row["alt_menu_note"] or "").strip() if ex_row else ""
		else:
			eff_alt_note = str(alt_menu_note or "").strip()
		if planned_portions is None:
			eff_portions = max(0, int(ex_row["planned_portions"] or 0)) if ex_row else 0
		else:
			eff_portions = max(0, int(planned_portions))
		now_iso = datetime.now().isoformat(timespec="minutes")
		conn.execute(
			"""INSERT INTO cafeteria_menu_plans(
				year_month, plan_date, meal_slot, dish_ids_json, custom_items_json,
				total_kcal, total_carbs_g, allergens_json, notes, alt_menu_note, planned_portions, synced_to_diabetes, updated_at
			) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
			ON CONFLICT(plan_date, meal_slot) DO UPDATE SET
				year_month=excluded.year_month,
				dish_ids_json=excluded.dish_ids_json,
				custom_items_json=excluded.custom_items_json,
				total_kcal=excluded.total_kcal,
				total_carbs_g=excluded.total_carbs_g,
				allergens_json=excluded.allergens_json,
				notes=excluded.notes,
				alt_menu_note=excluded.alt_menu_note,
				planned_portions=excluded.planned_portions,
				synced_to_diabetes=excluded.synced_to_diabetes,
				updated_at=excluded.updated_at""",
			(
				ym, p_date, slot,
				json.dumps(d_ids),
				json.dumps(cust, ensure_ascii=False),
				tot_kcal, tot_carb,
				json.dumps(allergens, ensure_ascii=False),
				str(notes or "").strip(),
				eff_alt_note,
				eff_portions,
				1 if sync_to_diabetes else 0,
				now_iso,
			),
		)

	if sync_to_diabetes and diabetes_items:
		idm.upsert_school_meal_menu(
			connect_db_fn,
			p_date,
			_resolve_diabetes_slot_type(connect_db_fn, slot),
			diabetes_items,
			source_note="Yemekhane Planı Senkronizasyonu",
		)

	return {
		"plan_date": p_date,
		"meal_slot": slot,
		"total_kcal": tot_kcal,
		"total_carbs_g": tot_carb,
		"allergens": allergens,
		"items": diabetes_items,
		"alt_menu_note": eff_alt_note,
		"planned_portions": eff_portions,
	}


def get_menu_plans_for_month(connect_db_fn: Callable[[], sqlite3.Connection], year_month: str) -> dict[tuple[str, str], dict[str, Any]]:
	"""Ayın planlanmış tüm öğünlerini {(plan_date, meal_slot): kayıt} sözlüğü olarak döndürür."""
	ym = str(year_month or date.today().strftime("%Y-%m"))[:7]
	with connect_db_fn() as conn:
		ensure_cafeteria_tables(conn)
		rows = conn.execute(
			"SELECT * FROM cafeteria_menu_plans WHERE year_month=? ORDER BY plan_date ASC, meal_slot ASC",
			(ym,),
		).fetchall()
		dishes_map = {
			int(dr["id"]): dict(dr)
			for dr in conn.execute("SELECT id, name, category, portion_g, total_kcal, carbs_g, allergens_json FROM cafeteria_dishes").fetchall()
		}

	out: dict[tuple[str, str], dict[str, Any]] = {}
	for r in rows:
		d = dict(r)
		try:
			d_ids = json.loads(d.get("dish_ids_json") or "[]")
		except Exception:
			d_ids = []
		try:
			cust = json.loads(d.get("custom_items_json") or "[]")
		except Exception:
			cust = []
		try:
			als = json.loads(d.get("allergens_json") or "[]")
		except Exception:
			als = []
		dish_objs = [dishes_map[int(x)] for x in d_ids if int(x) in dishes_map]
		dish_names = [str(x["name"]) for x in dish_objs] + [str(c.get("name")) for c in cust if isinstance(c, dict) and c.get("name")]
		dish_details: list[dict[str, Any]] = []
		for xo in dish_objs:
			try:
				xo_als = json.loads(xo.get("allergens_json") or "[]")
			except Exception:
				xo_als = []
			dish_details.append({
				"id": int(xo["id"]),
				"name": str(xo["name"]),
				"category": str(xo.get("category") or "Ana Yemek"),
				"portion_g": _safe_float(xo.get("portion_g"), 250.0),
				"kcal": round(_safe_float(xo.get("total_kcal"), 0.0), 1),
				"carbs_g": round(_safe_float(xo.get("carbs_g"), 0.0), 1),
				"allergens": [str(a) for a in xo_als if a],
			})
		for c in cust:
			if isinstance(c, dict) and c.get("name"):
				c_al = _normalize_allergen_label(c.get("allergen"))
				dish_details.append({
					"id": None,
					"name": str(c["name"]),
					"category": "Ekmek / Diğer",
					"portion_g": 0.0,
					"kcal": round(_safe_float(c.get("kcal"), 0.0), 1),
					"carbs_g": round(_safe_float(c.get("carbs_g"), 0.0), 1),
					"allergens": [c_al] if c_al else [],
				})
		d["dish_ids"] = d_ids
		d["custom_items"] = cust
		d["allergens"] = als
		d["dish_names"] = dish_names
		d["dish_details"] = dish_details
		d["alt_menu_note"] = str(d.get("alt_menu_note") or "").strip()
		d["planned_portions"] = max(0, int(d.get("planned_portions") or 0))
		out[(str(d["plan_date"])[:10], str(d["meal_slot"]))] = d
	return out


def sync_cafeteria_month_to_diabetes(connect_db_fn: Callable[[], sqlite3.Connection], year_month: str) -> int:
	"""Seçili aydaki tüm yemekhane menülerini İnsülin & Diyabet Yönetimi `school_meal_menus` tablosuna aktarır."""
	plans = get_menu_plans_for_month(connect_db_fn, year_month)
	all_dishes = {d["id"]: d for d in get_all_dishes(connect_db_fn)}
	synced_cnt = 0
	for (p_date, slot), rec in plans.items():
		items_for_diab: list[dict[str, Any]] = []
		for did in rec.get("dish_ids") or []:
			dr = all_dishes.get(int(did))
			if dr:
				items_for_diab.append({
					"name": dr["name"],
					"portion": f"{_safe_float(dr.get('portion_g'), 250.0):g}g ({_safe_float(dr.get('total_kcal'), 0.0):g} kcal)",
					"carbs_g": round(_safe_float(dr.get("carbs_g"), 0.0), 1),
				})
		for ci in rec.get("custom_items") or []:
			if isinstance(ci, dict) and ci.get("name"):
				items_for_diab.append({
					"name": str(ci["name"]),
					"portion": str(ci.get("portion") or "1 porsiyon"),
					"carbs_g": round(_safe_float(ci.get("carbs_g"), 0.0), 1),
				})
		if items_for_diab:
			idm.upsert_school_meal_menu(
				connect_db_fn,
				p_date,
				_resolve_diabetes_slot_type(connect_db_fn, slot),
				items_for_diab,
				source_note="Yemekhane Planı Senkronizasyonu",
			)
			with connect_db_fn() as conn:
				conn.execute(
					"UPDATE cafeteria_menu_plans SET synced_to_diabetes=1 WHERE plan_date=? AND meal_slot=?",
					(p_date, slot),
				)
			synced_cnt += 1
	return synced_cnt


def delete_menu_plan_slot(connect_db_fn: Callable[[], sqlite3.Connection], plan_date: str, meal_slot: str | None = None) -> int:
	p_dt = str(plan_date).strip()[:10]
	with connect_db_fn() as conn:
		ensure_cafeteria_tables(conn)
		if meal_slot:
			cur = conn.execute("DELETE FROM cafeteria_menu_plans WHERE plan_date=? AND meal_slot=?", (p_dt, meal_slot))
		else:
			cur = conn.execute("DELETE FROM cafeteria_menu_plans WHERE plan_date=?", (p_dt,))
		deleted = int(cur.rowcount or 0)
	_delete_synced_diabetes_slot(connect_db_fn, p_dt, meal_slot)
	return deleted


def copy_menu_plans(
	connect_db_fn: Callable[[], sqlite3.Connection],
	*,
	date_pairs: list[tuple[str, str]],
	meal_slots: list[str] | None = None,
	overwrite: bool = True,
	sync_to_diabetes: bool = False,
) -> int:
	"""Verilen (kaynak_tarih, hedef_tarih) çiftleri arasında planlı öğünleri kopyalar."""
	if not date_pairs:
		return 0
	src_dates = sorted({str(s)[:10] for s, _ in date_pairs if s})
	if not src_dates:
		return 0
	ph = ",".join("?" for _ in src_dates)
	with connect_db_fn() as conn:
		ensure_cafeteria_tables(conn)
		src_rows = conn.execute(
			f"SELECT * FROM cafeteria_menu_plans WHERE plan_date IN ({ph})",
			src_dates,
		).fetchall()
		by_src: dict[str, list[dict[str, Any]]] = {}
		for r in src_rows:
			by_src.setdefault(str(r["plan_date"])[:10], []).append(dict(r))

		tgt_dates = sorted({str(t)[:10] for _, t in date_pairs if t})
		existing_tgt: set[tuple[str, str]] = set()
		if not overwrite and tgt_dates:
			tph = ",".join("?" for _ in tgt_dates)
			for er in conn.execute(f"SELECT plan_date, meal_slot FROM cafeteria_menu_plans WHERE plan_date IN ({tph})", tgt_dates).fetchall():
				existing_tgt.add((str(er["plan_date"])[:10], str(er["meal_slot"])))

	copied = 0
	for s_dt, t_dt in date_pairs:
		s_iso, t_iso = str(s_dt)[:10], str(t_dt)[:10]
		for src_rec in by_src.get(s_iso, []):
			sl = str(src_rec["meal_slot"])
			if meal_slots and sl not in meal_slots:
				continue
			if (not overwrite) and ((t_iso, sl) in existing_tgt):
				continue
			try:
				d_ids = json.loads(src_rec.get("dish_ids_json") or "[]")
			except Exception:
				d_ids = []
			try:
				cust = json.loads(src_rec.get("custom_items_json") or "[]")
			except Exception:
				cust = []
			upsert_menu_plan_slot(
				connect_db_fn,
				plan_date=t_iso,
				meal_slot=sl,
				dish_ids=d_ids,
				custom_items=cust,
				notes=str(src_rec.get("notes") or ""),
				alt_menu_note=str(src_rec.get("alt_menu_note") or ""),
				planned_portions=int(src_rec.get("planned_portions") or 0),
				sync_to_diabetes=sync_to_diabetes,
			)
			copied += 1
	return copied


def copy_month_menu_aligned(
	connect_db_fn: Callable[[], sqlite3.Connection],
	src_ym: str,
	tgt_ym: str,
	*,
	meal_slots: list[str] | None = None,
	overwrite: bool = False,
	include_weekends: bool = False,
	sync_to_diabetes: bool = False,
) -> dict[str, Any]:
	"""Kaynak ayın planlı günlerini hedef ayın iş günlerine hafta günü hizalı (k. Pazartesi -> k. Pazartesi; eksikse döngüsel) kopyalar."""
	src_days = [d for d in get_month_workdays_info(connect_db_fn, src_ym, include_weekends=include_weekends) if d.get("is_workday")]
	tgt_days = [d for d in get_month_workdays_info(connect_db_fn, tgt_ym, include_weekends=include_weekends) if d.get("is_workday")]
	src_plans = get_menu_plans_for_month(connect_db_fn, src_ym)
	planned_src_dates = {dt for (dt, sl) in src_plans.keys() if (not meal_slots or sl in meal_slots)}
	src_by_wd: dict[int, list[str]] = {}
	for d in src_days:
		if d["date_iso"] in planned_src_dates:
			src_by_wd.setdefault(int(d["weekday"]), []).append(d["date_iso"])
	# Eğer bazı iş günleri için eşleşen hafta günü yoksa sıradaki planlı günlerden yedek havuz hazırla
	fallback_dates = sorted(planned_src_dates)
	pairs: list[tuple[str, str]] = []
	unmatched = 0
	seen_idx: dict[int, int] = {}
	fb_idx = 0
	for d in tgt_days:
		wd = int(d["weekday"])
		k = seen_idx.get(wd, 0)
		seen_idx[wd] = k + 1
		lst = src_by_wd.get(wd) or []
		if lst:
			src_iso = lst[k % len(lst)]
		elif fallback_dates:
			src_iso = fallback_dates[fb_idx % len(fallback_dates)]
			fb_idx += 1
		else:
			unmatched += 1
			continue
		if src_iso != d["date_iso"]:
			pairs.append((src_iso, d["date_iso"]))
	copied = (
		copy_menu_plans(
			connect_db_fn,
			date_pairs=pairs,
			meal_slots=meal_slots,
			overwrite=overwrite,
			sync_to_diabetes=sync_to_diabetes,
		)
		if pairs
		else 0
	)
	return {
		"copied": copied,
		"pairs": len(pairs),
		"unmatched_days": unmatched,
		"target_days": len(tgt_days),
		"source_planned_days": len(planned_src_dates),
	}


CAFETERIA_AI_PLAN_RULES_KEY = "cafeteria_ai_plan_rules_json"


def parse_ai_auto_plan_rules(app_cfg: dict[str, str] | None = None) -> dict[str, Any]:
	"""`app_settings` içindeki AI otomatik menü planlama kurallarını ayrıştırır."""
	cfg = app_cfg or {}
	raw = str(cfg.get(CAFETERIA_AI_PLAN_RULES_KEY) or "").strip()
	parsed: dict[str, Any] = {}
	if raw:
		try:
			val = json.loads(raw)
			if isinstance(val, dict):
				parsed = val
		except Exception:
			parsed = {}
	gen_rules = str(parsed.get("general_rules") or "").strip()
	raw_slot_rules = parsed.get("slot_rules")
	slot_rules: dict[str, str] = {}
	if isinstance(raw_slot_rules, dict):
		for k, v in raw_slot_rules.items():
			ks = str(k or "").strip()
			vs = str(v or "").strip()
			if ks and vs:
				slot_rules[ks] = vs
	only_empty = bool(parsed.get("only_empty_slots", False))
	bank_only = bool(parsed.get("bank_only", False))
	has_any_rule = bool(gen_rules or slot_rules or only_empty or bank_only)
	return {
		"general_rules": gen_rules,
		"slot_rules": slot_rules,
		"only_empty_slots": only_empty,
		"bank_only": bank_only,
		"has_active_rules": has_any_rule,
	}


def save_ai_auto_plan_rules(
	connect_db_fn: Callable[[], sqlite3.Connection],
	save_cfg_fn: Callable[[dict[str, str]], None] | None,
	rules_payload: dict[str, Any],
) -> dict[str, Any]:
	"""AI otomatik menü planlama kurallarını `app_settings` tablosuna kalıcı olarak kaydeder."""
	clean_slot_rules: dict[str, str] = {}
	for k, v in (rules_payload.get("slot_rules") or {}).items():
		ks = str(k or "").strip()
		vs = str(v or "").strip()
		if ks and vs:
			clean_slot_rules[ks] = vs
	clean_obj = {
		"general_rules": str(rules_payload.get("general_rules") or "").strip(),
		"slot_rules": clean_slot_rules,
		"only_empty_slots": bool(rules_payload.get("only_empty_slots", False)),
		"bank_only": bool(rules_payload.get("bank_only", False)),
	}
	json_str = json.dumps(clean_obj, ensure_ascii=False)
	updates = {CAFETERIA_AI_PLAN_RULES_KEY: json_str}
	if callable(save_cfg_fn):
		save_cfg_fn(updates)
	else:
		with connect_db_fn() as conn:
			conn.execute(
				"INSERT INTO app_settings(key, value) VALUES (?, ?) ON CONFLICT(key) DO UPDATE SET value=excluded.value",
				(CAFETERIA_AI_PLAN_RULES_KEY, json_str),
			)
	return parse_ai_auto_plan_rules(updates)


def build_ai_auto_plan_instruction(
	rules_cfg: dict[str, Any] | None,
	active_slots: list[str] | None = None,
) -> str:
	"""Genel ve öğün bazlı kullanıcı kurallarını Gemini AI promptuna uygun tek metne derler."""
	if not isinstance(rules_cfg, dict):
		return ""
	parts: list[str] = []
	gen_txt = str(rules_cfg.get("general_rules") or "").strip()
	if gen_txt:
		parts.append(f"Genel Hazırlama Kuralları: {gen_txt}")
	slot_rules = rules_cfg.get("slot_rules") or {}
	if isinstance(slot_rules, dict) and slot_rules:
		act_folds = {_tr_fold(s): s for s in (active_slots or []) if str(s).strip()}
		slot_lines: list[str] = []
		for sl_k, sl_rule in slot_rules.items():
			rule_s = str(sl_rule or "").strip()
			if not rule_s:
				continue
			kf = _tr_fold(sl_k)
			if act_folds and kf not in act_folds:
				continue
			disp_sl = act_folds.get(kf, sl_k)
			slot_lines.append(f"- [{disp_sl}]: {rule_s}")
		if slot_lines:
			parts.append("Öğün Bazlı Özel Kurallar:\n" + "\n".join(slot_lines))
	if rules_cfg.get("bank_only"):
		parts.append(
			"KESİN BANKA KURALI: Yalnızca [KAYITLI YEMEKLER BANKASI] listesindeki yemek adlarını birebir kullan; bankada bulunmayan yeni yemek uydurma."
		)
	return "\n".join(parts).strip()


def _match_slot_to_active(raw_slot: Any, active_slots: list[str]) -> str:
	"""Modelden gelen `meal_slot` değerini aktif öğün listesine güvenli şekilde eşler; eşleşmezse boş döndürür."""
	if not active_slots:
		return ""
	s = str(raw_slot or "").strip()
	if not s:
		return active_slots[0] if len(active_slots) == 1 else ""
	if s in active_slots:
		return s
	sf = _tr_fold(s)
	for cs in active_slots:
		if _tr_fold(cs) == sf:
			return cs
	for cs in active_slots:
		cf = _tr_fold(cs)
		if sf and cf and (sf in cf or cf in sf):
			return cs
	s_toks = [
		t for t in re.split(r"[^a-z0-9]+", sf)
		if len(t) >= 3 and t not in ("ogun", "ogunu", "yemek", "yemegi", "menusu", "menu", "saati")
	]
	if s_toks:
		for cs in active_slots:
			cf = _tr_fold(cs)
			if any(t in cf for t in s_toks):
				return cs
	if any(tag in sf for tag in ("ikindi", "ara", "kusluk", "beslenme", "etut", "gece")):
		for cs in active_slots:
			if any(tag in _tr_fold(cs) for tag in ("ikindi", "ara", "kusluk", "beslenme", "etut", "gece")):
				return cs
	elif any(tag in sf for tag in ("kahvalti", "sabah")):
		for cs in active_slots:
			cf = _tr_fold(cs)
			if ("kahvalti" in cf or "sabah" in cf) and "ikindi" not in cf:
				return cs
	elif "sahur" in sf:
		for cs in active_slots:
			if "sahur" in _tr_fold(cs):
				return cs
	elif "iftar" in sf:
		for cs in active_slots:
			if "iftar" in _tr_fold(cs):
				return cs
	elif "ogle" in sf:
		for cs in active_slots:
			if "ogle" in _tr_fold(cs):
				return cs
	elif "aksam" in sf:
		for cs in active_slots:
			if "aksam" in _tr_fold(cs):
				return cs
	return active_slots[0] if len(active_slots) == 1 else ""


def _extract_banned_keywords_from_rules(rule_text: str) -> list[str]:
	"""Kullanıcı kurallarındaki 'X olmasın / X kullanılmasın / X yasak / X hariç' ifadelerinden yasaklı kelimeleri çıkarır."""
	if not rule_text:
		return []
	folded = _tr_fold(rule_text)
	banned: list[str] = []
	for m in re.finditer(r"([a-z0-9\s]{3,35}?)\s+(?:olmasin|kullanilmasin|verilmesin|yasak|haric|istemiyorum)", folded):
		phrase = m.group(1).strip()
		parts = [p.strip() for p in re.split(r"\b(?:ve|veya|ile)\b|[,;/]", phrase) if len(p.strip()) >= 3]
		for tok in parts[-3:]:
			clean_tok = re.sub(r"^(?:hic|kesinlikle|asla|menude|ogunlerde|haftada)\s+", "", tok).strip()
			if len(clean_tok) >= 3 and clean_tok not in banned:
				banned.append(clean_tok)
	return banned


def _pick_bank_dishes_for_slot(
	dishes: list[dict[str, Any]],
	slot_name: str,
	step_i: int,
	rule_text: str = "",
) -> list[int]:
	"""Öğünün niteliğine (kahvaltı / ara öğün / ana öğün) ve yasaklı kelime kurallarına göre Yemekler Bankasından dengeli seçim yapar."""
	if not dishes:
		return []
	banned_kw = _extract_banned_keywords_from_rules(rule_text)
	filtered = [
		d for d in dishes
		if not any(
			bk in _tr_fold(str(d.get("name") or "")) or bk in _tr_fold(" ".join(d.get("allergens") or []))
			for bk in banned_kw
		)
	] or list(dishes)

	by_cat: dict[str, list[int]] = {}
	for d in filtered:
		by_cat.setdefault(str(d.get("category") or "Ana Yemek"), []).append(int(d["id"]))
	all_ids = [int(d["id"]) for d in filtered]
	sf = _tr_fold(slot_name)
	chosen: list[int] = []

	is_breakfast = any(k in sf for k in ("kahvalti", "sabah", "sahur")) and "ikindi" not in sf
	is_snack = any(k in sf for k in ("ikindi", "ara", "kusluk", "beslenme", "atistirma", "etut", "gece"))

	if is_breakfast:
		k_pool = by_cat.get("Kahvaltılık") or []
		for off in range(min(3, len(k_pool))):
			did = k_pool[(step_i + off) % len(k_pool)]
			if did not in chosen:
				chosen.append(did)
		if not chosen and by_cat.get("Çorba"):
			chosen.append(by_cat["Çorba"][step_i % len(by_cat["Çorba"])])
		if by_cat.get("İçecek"):
			did_dr = by_cat["İçecek"][step_i % len(by_cat["İçecek"])]
			if did_dr not in chosen:
				chosen.append(did_dr)
		elif by_cat.get("Tatlı / Meyve"):
			did_fr = by_cat["Tatlı / Meyve"][step_i % len(by_cat["Tatlı / Meyve"])]
			if did_fr not in chosen:
				chosen.append(did_fr)
	elif is_snack:
		snack_main = (
			(by_cat.get("Kahvaltılık") or [])
			+ (by_cat.get("Tatlı / Meyve") or [])
			+ (by_cat.get("Pilav / Makarna / Börek") or [])
		)
		if snack_main:
			chosen.append(snack_main[step_i % len(snack_main)])
		snack_comp = (by_cat.get("İçecek") or []) + (by_cat.get("Salata / Meze / Yoğurt") or []) + (by_cat.get("Tatlı / Meyve") or [])
		for off in range(len(snack_comp)):
			did_c = snack_comp[(step_i + off) % len(snack_comp)]
			if did_c not in chosen:
				chosen.append(did_c)
				break
	else:
		for cat_key in ("Çorba", "Ana Yemek", "Pilav / Makarna / Börek"):
			pool = by_cat.get(cat_key) or []
			if pool:
				did = pool[step_i % len(pool)]
				if did not in chosen:
					chosen.append(did)
		side_pool = (by_cat.get("Salata / Meze / Yoğurt") or []) + (by_cat.get("Tatlı / Meyve") or []) + (by_cat.get("İçecek") or [])
		if side_pool:
			did_s = side_pool[step_i % len(side_pool)]
			if did_s not in chosen:
				chosen.append(did_s)

	if not chosen and all_ids:
		target_cnt = 2 if is_snack else 3
		for off in range(min(target_cnt, len(all_ids))):
			did = all_ids[(step_i + off) % len(all_ids)]
			if did not in chosen:
				chosen.append(did)
	return chosen


def auto_plan_menu_from_dishes_bank(
	connect_db_fn: Callable[[], sqlite3.Connection],
	*,
	year_month: str,
	target_workdays: list[dict[str, Any]],
	active_slots: list[str],
	is_ai_on: bool = False,
	api_key: str = "",
	model: str = "",
	planned_portions: int = 0,
	sync_to_diabetes: bool = True,
	custom_instruction: str = "",
	kcal_band: tuple[float, float] = (0.0, 0.0),
	only_empty_slots: bool = False,
	bank_only: bool = False,
	slot_rules: dict[str, str] | None = None,
) -> dict[str, Any]:
	"""Yemekler Bankasındaki yemekleri inceleyerek (Gemini AI aktifse AI ile, değilse akıllı dengeli rotasyonla)
	seçili iş günleri ve TÜM aktif/eklenmiş öğünler için tek tıkla menü planlar ve doğrudan takvime kaydeder.
	"""
	clean_slots = [str(s).strip() for s in (active_slots or []) if str(s).strip()]
	if not target_workdays or not clean_slots:
		return {"ok": False, "error": "Planlanacak aktif iş günü veya öğün bulunamadı.", "saved_slots": 0}

	existing_month_plans = get_menu_plans_for_month(connect_db_fn, year_month)
	target_dates_ordered = [str(w["date_iso"])[:10] for w in target_workdays if w.get("date_iso")]
	valid_dates = set(target_dates_ordered)
	existing_filled_pairs: set[tuple[str, str]] = {
		(dt_k, sl_k)
		for (dt_k, sl_k), rec in existing_month_plans.items()
		if rec.get("dish_ids")
	}

	required_pairs: list[tuple[str, str]] = [
		(dt_iso, sl)
		for dt_iso in target_dates_ordered
		for sl in clean_slots
		if not (only_empty_slots and (dt_iso, sl) in existing_filled_pairs)
	]
	if not required_pairs:
		return {
			"ok": True,
			"mode": "kept_existing",
			"model": "Mevcut Dolu Öğünler Korundu",
			"saved_slots": 0,
			"new_dishes": 0,
		}

	dishes = get_all_dishes(connect_db_fn)
	by_name: dict[str, int] = {_tr_fold(d["name"]): int(d["id"]) for d in dishes}
	eff_p = max(0, int(planned_portions or 0))
	slots_needing_plan = list(dict.fromkeys(sl for _, sl in required_pairs))
	dates_needing_plan_set = {dt for dt, _ in required_pairs}
	workdays_for_ai = [w for w in target_workdays if str(w.get("date_iso") or "")[:10] in dates_needing_plan_set]

	if is_ai_on and str(api_key or "").strip():
		bank_compact = [
			{
				"id": int(d["id"]),
				"name": d["name"],
				"category": d["category"],
				"kcal": d["total_kcal"],
				"carbs_g": d.get("carbs_g", 0.0),
				"allergens": d.get("allergens") or [],
			}
			for d in dishes
		]
		band_hint = (
			f"Ana öğün başına hedef enerji aralığı: {kcal_band[0]:g}-{kcal_band[1]:g} kcal. "
			if (kcal_band and kcal_band[0] > 0 and kcal_band[1] > 0)
			else ""
		)
		if bank_only and bank_compact:
			bank_rule = (
				"YALNIZCA [KAYITLI YEMEKLER BANKASI] listesindeki mevcut yemekleri kullan (banka dışından yeni yemek ekleme); "
				"her öğüne kendi niteliğine uygun dengeli çeşit seç ve aynı hafta içinde ana yemekleri tekrar etme.\n"
			)
		elif bank_compact:
			bank_rule = (
				"ÖNCELİKLE [KAYITLI YEMEKLER BANKASI] listesindeki mevcut yemekleri kullanarak her öğüne niteliğine uygun dengeli menü oluştur; "
				"aynı hafta içinde ana yemekleri tekrar etme.\n"
			)
		else:
			bank_rule = "Her öğüne kendi niteliğine uygun dengeli okul menüsü oluştur; aynı hafta içinde ana yemekleri tekrar etme.\n"

		inst_full = (band_hint + bank_rule + str(custom_instruction or "").strip()).strip()
		existing_ctx = [
			{"date": r["plan_date"], "slot": r["meal_slot"], "dishes": r.get("dish_names") or []}
			for (dt_k, sl_k), r in existing_month_plans.items()
			if r.get("dish_names") and (only_empty_slots or dt_k not in valid_dates)
		]

		def _resolve_plan_dish_ids(raw_dishes_list: list[Any], slot_nm: str) -> tuple[list[int], int]:
			d_ids_out: list[int] = []
			added_cnt = 0
			for raw_d in (raw_dishes_list or []):
				d_name_s = str(raw_d.get("name") if isinstance(raw_d, dict) else raw_d or "").strip()
				if not d_name_s:
					continue
				dfold = _tr_fold(d_name_s)
				found_id = by_name.get(dfold)
				if not found_id and bank_only and by_name:
					for b_fold, b_id in by_name.items():
						if dfold and b_fold and (dfold in b_fold or b_fold in dfold):
							found_id = b_id
							break
				if found_id:
					if found_id not in d_ids_out:
						d_ids_out.append(found_id)
				elif not bank_only:
					new_id, created, _ = register_missing_dish_to_bank(
						connect_db_fn,
						raw_d if isinstance(raw_d, dict) else {"name": d_name_s},
						meal_slot=slot_nm,
						is_ai_on=False,
					)
					if new_id > 0:
						by_name[dfold] = new_id
						if new_id not in d_ids_out:
							d_ids_out.append(new_id)
						if created:
							added_cnt += 1
			return d_ids_out, added_cnt

		ok_gm, res_gm, used_gm = gai.generate_monthly_cafeteria_menu_with_gemini(
			api_key=api_key,
			model=model,
			year_month=year_month,
			workdays_list=[{"date": w["date_iso"], "weekday": w.get("weekday_name", "")} for w in workdays_for_ai],
			meal_slots=slots_needing_plan,
			available_dishes=bank_compact,
			custom_instruction=inst_full,
			existing_plans_context=existing_ctx if existing_ctx else None,
		)
		if ok_gm and isinstance(res_gm, dict) and res_gm.get("plans"):
			saved_n = 0
			new_bank_n = 0
			saved_pairs_ai: set[tuple[str, str]] = set()
			for item in res_gm["plans"]:
				p_dt = str(item.get("plan_date") or "")[:10]
				if p_dt not in valid_dates:
					continue
				sl_nm = _match_slot_to_active(item.get("meal_slot"), clean_slots)
				if not sl_nm:
					continue
				if only_empty_slots and (p_dt, sl_nm) in existing_filled_pairs:
					continue
				d_ids_p, add_c = _resolve_plan_dish_ids(item.get("dishes") or [], sl_nm)
				new_bank_n += add_c
				if d_ids_p:
					upsert_menu_plan_slot(
						connect_db_fn,
						plan_date=p_dt,
						meal_slot=sl_nm,
						dish_ids=d_ids_p,
						planned_portions=eff_p if eff_p > 0 else None,
						sync_to_diabetes=sync_to_diabetes,
					)
					saved_pairs_ai.add((p_dt, sl_nm))
					saved_n += 1

			# Çoklu öğün seçiliyken AI bazı öğünleri (örn. eklenen 2./3. veya özel öğünü) atladıysa hedefli tamamla
			if len(slots_needing_plan) > 1 and saved_pairs_ai:
				ai_touched_slots = {sl for _, sl in saved_pairs_ai}
				completely_missed_slots = [sl for sl in slots_needing_plan if sl not in ai_touched_slots]
				if completely_missed_slots:
					ok_gm2, res_gm2, _ = gai.generate_monthly_cafeteria_menu_with_gemini(
						api_key=api_key,
						model=model,
						year_month=year_month,
						workdays_list=[{"date": w["date_iso"], "weekday": w.get("weekday_name", "")} for w in workdays_for_ai],
						meal_slots=completely_missed_slots,
						available_dishes=bank_compact,
						custom_instruction=inst_full,
						existing_plans_context=existing_ctx if existing_ctx else None,
					)
					if ok_gm2 and isinstance(res_gm2, dict) and res_gm2.get("plans"):
						for item2 in res_gm2["plans"]:
							p_dt2 = str(item2.get("plan_date") or "")[:10]
							if p_dt2 not in valid_dates:
								continue
							sl_nm2 = _match_slot_to_active(item2.get("meal_slot"), completely_missed_slots)
							if not sl_nm2 or (p_dt2, sl_nm2) in saved_pairs_ai:
								continue
							if only_empty_slots and (p_dt2, sl_nm2) in existing_filled_pairs:
								continue
							d_ids_p2, add_c2 = _resolve_plan_dish_ids(item2.get("dishes") or [], sl_nm2)
							new_bank_n += add_c2
							if d_ids_p2:
								upsert_menu_plan_slot(
									connect_db_fn,
									plan_date=p_dt2,
									meal_slot=sl_nm2,
									dish_ids=d_ids_p2,
									planned_portions=eff_p if eff_p > 0 else None,
									sync_to_diabetes=sync_to_diabetes,
								)
								saved_pairs_ai.add((p_dt2, sl_nm2))
								saved_n += 1

				# Hala boş kalan (tarih, öğün) çiftlerini Yemekler Bankasından öğün tipine göre tamamla
				refreshed_dishes = get_all_dishes(connect_db_fn)
				if refreshed_dishes:
					ai_dates_touched = {dt for dt, _ in saved_pairs_ai}
					fill_step = 0
					for req_dt, req_sl in required_pairs:
						if (req_dt, req_sl) in saved_pairs_ai or req_dt not in ai_dates_touched:
							continue
						sl_rule_txt = ""
						if isinstance(slot_rules, dict):
							for sk, sv in slot_rules.items():
								if _tr_fold(sk) == _tr_fold(req_sl):
									sl_rule_txt = str(sv or "")
									break
						fallback_ids = _pick_bank_dishes_for_slot(
							refreshed_dishes,
							req_sl,
							fill_step,
							rule_text=f"{custom_instruction}\n{sl_rule_txt}",
						)
						fill_step += 1
						if fallback_ids:
							upsert_menu_plan_slot(
								connect_db_fn,
								plan_date=req_dt,
								meal_slot=req_sl,
								dish_ids=fallback_ids,
								planned_portions=eff_p if eff_p > 0 else None,
								sync_to_diabetes=sync_to_diabetes,
							)
							saved_pairs_ai.add((req_dt, req_sl))
							saved_n += 1

			if saved_n > 0:
				return {
					"ok": True,
					"mode": "ai",
					"model": used_gm,
					"saved_slots": saved_n,
					"new_dishes": new_bank_n,
				}
			if not bank_only:
				return {"ok": False, "error": "AI yanıtından geçerli gün/öğün eşleşmesi çıkarılamadı.", "saved_slots": 0}
		if not dishes:
			return {"ok": False, "error": str((res_gm or {}).get("error") or "AI menü oluşturamadı."), "saved_slots": 0}

	# Yemekler Bankasından yerel dengeli rotasyon (AI kapalıyken veya çevrimdışı yedek olarak)
	if not dishes:
		return {
			"ok": False,
			"error": "Yemekler Bankasında kayıtlı yemek bulunamadı ve Gemini AI aktif değil. Lütfen Yemekler Bankasına yemek ekleyin veya Ayarlar'dan Gemini API anahtarını açın.",
			"saved_slots": 0,
		}

	saved_n = 0
	step_i = 0
	for p_dt, sl in required_pairs:
		sl_rule_txt = ""
		if isinstance(slot_rules, dict):
			for sk, sv in slot_rules.items():
				if _tr_fold(sk) == _tr_fold(sl):
					sl_rule_txt = str(sv or "")
					break
		chosen = _pick_bank_dishes_for_slot(
			dishes,
			sl,
			step_i,
			rule_text=f"{custom_instruction}\n{sl_rule_txt}",
		)
		if chosen:
			upsert_menu_plan_slot(
				connect_db_fn,
				plan_date=p_dt,
				meal_slot=sl,
				dish_ids=chosen,
				planned_portions=eff_p if eff_p > 0 else None,
				sync_to_diabetes=sync_to_diabetes,
			)
			saved_n += 1
		step_i += 1
	return {"ok": True, "mode": "bank_rotation", "model": "Yemekler Bankası Akıllı Rotasyon", "saved_slots": saved_n, "new_dishes": 0}


def swap_menu_plan_days(
	connect_db_fn: Callable[[], sqlite3.Connection],
	date_a: str,
	date_b: str,
	*,
	meal_slots: list[str] | None = None,
	sync_to_diabetes: bool = False,
) -> int:
	"""İki iş gününün planlı öğünlerini (ve ikame/not bilgilerini) karşılıklı takas eder."""
	da, db = str(date_a or "").strip()[:10], str(date_b or "").strip()[:10]
	if not da or not db or da == db:
		return 0
	with connect_db_fn() as conn:
		ensure_cafeteria_tables(conn)
		rows = conn.execute(
			"SELECT * FROM cafeteria_menu_plans WHERE plan_date IN (?, ?)",
			(da, db),
		).fetchall()
	recs_a = {str(r["meal_slot"]): dict(r) for r in rows if str(r["plan_date"])[:10] == da}
	recs_b = {str(r["meal_slot"]): dict(r) for r in rows if str(r["plan_date"])[:10] == db}
	target_slots = meal_slots or sorted(set(recs_a.keys()) | set(recs_b.keys()))
	swapped = 0

	def _apply_rec(tgt_dt: str, slot_nm: str, rec_in: dict[str, Any] | None) -> None:
		if not rec_in:
			delete_menu_plan_slot(connect_db_fn, tgt_dt, slot_nm)
			return
		try:
			d_ids = json.loads(rec_in.get("dish_ids_json") or "[]")
		except Exception:
			d_ids = []
		try:
			cust = json.loads(rec_in.get("custom_items_json") or "[]")
		except Exception:
			cust = []
		upsert_menu_plan_slot(
			connect_db_fn,
			plan_date=tgt_dt,
			meal_slot=slot_nm,
			dish_ids=d_ids,
			custom_items=cust,
			notes=str(rec_in.get("notes") or ""),
			alt_menu_note=str(rec_in.get("alt_menu_note") or ""),
			sync_to_diabetes=sync_to_diabetes,
		)

	for sl in target_slots:
		ra, rb = recs_a.get(sl), recs_b.get(sl)
		if not ra and not rb:
			continue
		_apply_rec(da, sl, rb)
		_apply_rec(db, sl, ra)
		swapped += 1
	return swapped


def get_menu_rotation_templates(app_cfg: dict[str, str] | None) -> dict[str, dict[str, Any]]:
	raw = str((app_cfg or {}).get("cafeteria_menu_templates_json") or "{}")
	try:
		parsed = json.loads(raw)
		return parsed if isinstance(parsed, dict) else {}
	except Exception:
		return {}


def save_menu_rotation_template(
	connect_db_fn: Callable[[], sqlite3.Connection],
	save_cfg_fn: Callable[[dict[str, str]], None] | None,
	app_cfg: dict[str, str] | None,
	*,
	template_name: str,
	source_ym: str,
	meal_slots: list[str] | None = None,
	include_weekends: bool = False,
) -> dict[str, Any]:
	"""Seçili ayın planlı iş günlerini hafta günü sırasıyla yeniden kullanılabilir döngüsel şablon olarak kaydeder."""
	t_nm = re.sub(r"\s+", " ", str(template_name or "").strip())
	if not t_nm:
		return {"ok": False, "error": "Lütfen şablon için bir ad yazın."}
	days = [d for d in get_month_workdays_info(connect_db_fn, source_ym, include_weekends=include_weekends) if d.get("is_workday")]
	plans = get_menu_plans_for_month(connect_db_fn, source_ym)
	by_wd: dict[str, list[dict[str, Any]]] = {}
	saved_slots_cnt = 0
	for d in days:
		d_iso = d["date_iso"]
		wd_key = str(int(d["weekday"]))
		day_slots: dict[str, Any] = {}
		for (p_dt, sl), rec in plans.items():
			if p_dt != d_iso:
				continue
			if meal_slots and sl not in meal_slots:
				continue
			if rec.get("dish_ids") or rec.get("custom_items"):
				day_slots[sl] = {
					"dish_ids": list(rec.get("dish_ids") or []),
					"custom_items": list(rec.get("custom_items") or []),
					"alt_menu_note": str(rec.get("alt_menu_note") or ""),
				}
				saved_slots_cnt += 1
		if day_slots:
			by_wd.setdefault(wd_key, []).append(day_slots)
	if saved_slots_cnt == 0:
		return {"ok": False, "error": "Seçili ayda şablona kaydedilecek planlı öğün bulunamadı."}
	cfg = dict(app_cfg or _load_app_cfg_from_db(connect_db_fn))
	tmpls = get_menu_rotation_templates(cfg)
	tmpls[t_nm] = {
		"source_ym": source_ym,
		"created_at": datetime.now().isoformat(timespec="minutes"),
		"slots_count": saved_slots_cnt,
		"by_weekday": by_wd,
	}
	payload = {"cafeteria_menu_templates_json": json.dumps(tmpls, ensure_ascii=False)}
	if callable(save_cfg_fn):
		save_cfg_fn(payload)
	else:
		with connect_db_fn() as conn:
			conn.execute(
				"INSERT INTO app_settings(key, value) VALUES ('cafeteria_menu_templates_json', ?) ON CONFLICT(key) DO UPDATE SET value=excluded.value",
				(payload["cafeteria_menu_templates_json"],),
			)
	return {"ok": True, "template_name": t_nm, "slots_count": saved_slots_cnt}


def apply_menu_rotation_template(
	connect_db_fn: Callable[[], sqlite3.Connection],
	app_cfg: dict[str, str] | None,
	*,
	template_name: str,
	target_ym: str,
	overwrite: bool = False,
	include_weekends: bool = False,
	sync_to_diabetes: bool = False,
) -> dict[str, Any]:
	"""Kayıtlı döngüsel menü şablonunu hedef ayın iş günlerine hafta günü hizalı olarak uygular."""
	cfg = dict(app_cfg or _load_app_cfg_from_db(connect_db_fn))
	tmpls = get_menu_rotation_templates(cfg)
	tmpl = tmpls.get(template_name)
	if not isinstance(tmpl, dict) or not isinstance(tmpl.get("by_weekday"), dict):
		return {"ok": False, "error": "Şablon bulunamadı."}
	by_wd = tmpl["by_weekday"]
	tgt_days = [d for d in get_month_workdays_info(connect_db_fn, target_ym, include_weekends=include_weekends) if d.get("is_workday")]
	existing = get_menu_plans_for_month(connect_db_fn, target_ym)
	valid_dish_ids = {int(d["id"]) for d in get_all_dishes(connect_db_fn)}
	seen_wd: dict[str, int] = {}
	applied = 0
	for d in tgt_days:
		wd_k = str(int(d["weekday"]))
		seq = seen_wd.get(wd_k, 0)
		seen_wd[wd_k] = seq + 1
		wd_list = by_wd.get(wd_k) or []
		if not wd_list:
			continue
		day_pack = wd_list[seq % len(wd_list)]
		if not isinstance(day_pack, dict):
			continue
		for sl, s_data in day_pack.items():
			if (not overwrite) and ((d["date_iso"], sl) in existing):
				continue
			d_ids = [int(x) for x in (s_data.get("dish_ids") or []) if int(x) in valid_dish_ids]
			cust = s_data.get("custom_items") or []
			if d_ids or cust:
				upsert_menu_plan_slot(
					connect_db_fn,
					plan_date=d["date_iso"],
					meal_slot=sl,
					dish_ids=d_ids,
					custom_items=cust,
					alt_menu_note=str(s_data.get("alt_menu_note") or ""),
					sync_to_diabetes=sync_to_diabetes,
				)
				applied += 1
	return {"ok": True, "applied": applied}


def delete_menu_rotation_template(
	connect_db_fn: Callable[[], sqlite3.Connection],
	save_cfg_fn: Callable[[dict[str, str]], None] | None,
	app_cfg: dict[str, str] | None,
	template_name: str,
) -> bool:
	cfg = dict(app_cfg or _load_app_cfg_from_db(connect_db_fn))
	tmpls = get_menu_rotation_templates(cfg)
	if template_name not in tmpls:
		return False
	tmpls.pop(template_name, None)
	val = json.dumps(tmpls, ensure_ascii=False)
	if callable(save_cfg_fn):
		save_cfg_fn({"cafeteria_menu_templates_json": val})
	else:
		with connect_db_fn() as conn:
			conn.execute(
				"INSERT INTO app_settings(key, value) VALUES ('cafeteria_menu_templates_json', ?) ON CONFLICT(key) DO UPDATE SET value=excluded.value",
				(val,),
			)
	return True


def evaluate_menu_nutrition_rules(
	plans: dict[tuple[str, str], dict[str, Any]],
	workdays: list[dict[str, Any]],
	*,
	active_slots: list[str] | None = None,
	kcal_band: tuple[float, float] = (0.0, 0.0),
) -> dict[str, Any]:
	"""AI kapalıyken de sıfır gecikmeyle çalışan yerel MEB beslenme dengesi, tekrar sıklığı ve kalori bandı denetçisi."""
	warnings: list[dict[str, str]] = []
	dish_freq: dict[str, int] = {}
	cat_counts: dict[str, int] = {
		"Çorba": 0,
		"Kurubaklagil": 0,
		"Et / Tavuk / Balık": 0,
		"Sebze Yemeği": 0,
		"Pilav / Makarna / Börek": 0,
		"Salata / Yoğurt": 0,
		"Tatlı / Meyve": 0,
	}
	legume_kw = ("mercimek", "nohut", "fasulye", "barbunya", "börülce", "borulce", "bakla", "bezelye")
	meat_kw = ("et", "köfte", "kofte", "tavuk", "balık", "balik", "kıyma", "kiyma", "kuşbaşı", "kusbasi", "hindi", "kebap", "tas kebabı", "sote")
	pastry_carb_kw = ("pilav", "makarna", "börek", "borek", "erişte", "eriste", "mantı", "manti", "poğaça", "pogaca", "kızartma", "kizartma", "patates")

	wd_by_iso = {d["date_iso"]: d for d in workdays}
	week_dish_seen: dict[int, dict[str, str]] = {}
	prev_day_had_heavy_carb = False
	prev_day_iso = ""

	min_k, max_k = kcal_band
	ordered_dates = [d["date_iso"] for d in workdays]
	for d_iso in ordered_dates:
		d_meta = wd_by_iso[d_iso]
		iwk = int(d_meta.get("iso_week", 0))
		day_heavy_carb = False
		slots_iter = active_slots or sorted({sl for (dt, sl) in plans.keys() if dt == d_iso})
		for sl in slots_iter:
			rec = plans.get((d_iso, sl))
			if not rec or not rec.get("dish_names"):
				continue
			kv = _safe_float(rec.get("total_kcal"), 0.0)
			cv = _safe_float(rec.get("total_carbs_g"), 0.0)
			if min_k > 0 and max_k > 0 and kv > 0:
				# Kalori bandını ana öğünlerde (veya tek öğün düzeninde) kontrol et
				if len(slots_iter) == 1 or any(k in _tr_fold(sl) for k in ("ogle", "iftar", "aksam")):
					if kv < min_k:
						warnings.append({
							"Tarih": d_iso,
							"Öğün": sl,
							"Seviye": "🟡 Düşük Kalori",
							"Kural": "MEB Kalori Bandı",
							"Detay": f"{kv:g} kcal (Hedef alt sınır: {min_k:g} kcal)",
						})
					elif kv > max_k:
						warnings.append({
							"Tarih": d_iso,
							"Öğün": sl,
							"Seviye": "🟠 Yüksek Kalori",
							"Kural": "MEB Kalori Bandı",
							"Detay": f"{kv:g} kcal (Hedef üst sınır: {max_k:g} kcal)",
						})

			details = rec.get("dish_details") or [{"name": nm, "category": ""} for nm in (rec.get("dish_names") or [])]
			slot_carb_dishes: list[str] = []
			for det in details:
				nm = str(det.get("name") or "").strip()
				if not nm:
					continue
				nf = _tr_fold(nm)
				cat = str(det.get("category") or "")
				dish_freq[nm] = dish_freq.get(nm, 0) + 1

				wk_map = week_dish_seen.setdefault(iwk, {})
				if nf in wk_map and wk_map[nf] != d_iso and "ekmek" not in nf and "su" != nf:
					warnings.append({
						"Tarih": d_iso,
						"Öğün": sl,
						"Seviye": "🟡 Haftalık Tekrar",
						"Kural": "Aynı Haftada Tekrar",
						"Detay": f"“{nm}” aynı hafta içinde ({wk_map[nf]} ve {d_iso}) tekrarlandı.",
					})
				else:
					wk_map[nf] = d_iso

				if cat == "Çorba" or "corba" in nf or "çorba" in nm.lower():
					cat_counts["Çorba"] += 1
				elif any(k in nf for k in legume_kw):
					cat_counts["Kurubaklagil"] += 1
				elif any(k in nf for k in meat_kw):
					cat_counts["Et / Tavuk / Balık"] += 1
				elif cat == "Pilav / Makarna / Börek" or any(k in nf for k in pastry_carb_kw):
					cat_counts["Pilav / Makarna / Börek"] += 1
				elif cat == "Salata / Meze / Yoğurt" or any(k in nf for k in ("salata", "cacik", "cacık", "yogurt", "yoğurt", "ayran", "piyaz")):
					cat_counts["Salata / Yoğurt"] += 1
				elif cat == "Tatlı / Meyve" or any(k in nf for k in ("meyve", "elma", "muz", "portakal", "mandalina", "komposto", "tatli", "sütlaç", "sutlac")):
					cat_counts["Tatlı / Meyve"] += 1
				elif cat == "Ana Yemek":
					cat_counts["Sebze Yemeği"] += 1

				if (cat == "Pilav / Makarna / Börek" or any(k in nf for k in pastry_carb_kw)) and "corba" not in nf:
					slot_carb_dishes.append(nm)
					day_heavy_carb = True

			if len(slot_carb_dishes) >= 2 or (len(slot_carb_dishes) >= 1 and cv >= 105.0):
				warnings.append({
					"Tarih": d_iso,
					"Öğün": sl,
					"Seviye": "🟠 Çift Karbonhidrat",
					"Kural": "Öğün Karbonhidrat Yoğunluğu",
					"Detay": f"Aynı öğünde yoğun karbonhidrat birleşimi ({', '.join(slot_carb_dishes)} · {cv:g}g Karb.)",
				})

		if day_heavy_carb and prev_day_had_heavy_carb and ("börek" in " ".join(rec.get("dish_names") or [] if (rec := plans.get((d_iso, slots_iter[0]))) else []).lower()):
			warnings.append({
				"Tarih": d_iso,
				"Öğün": slots_iter[0],
				"Seviye": "🟡 Ardışık Hamur İşi",
				"Kural": "Ardışık Gün Dengesi",
				"Detay": f"{prev_day_iso} sonrası üst üste hamur işi / yoğun karbonhidrat.",
			})
		prev_day_had_heavy_carb = day_heavy_carb
		prev_day_iso = d_iso

	for nm_f, cnt_f in dish_freq.items():
		if cnt_f >= 5 and "ekmek" not in _tr_fold(nm_f):
			warnings.append({
				"Tarih": "Ay Geneli",
				"Öğün": "Tüm Öğünler",
				"Seviye": "🟡 Aylık Sıklık",
				"Kural": "Aylık Tekrar Sınırı",
				"Detay": f"“{nm_f}” bu ay {cnt_f} kez planlanmış (çeşitlilik için ≤4 önerilir).",
			})

	deduct = min(55, len(warnings) * 6)
	score = max(40, 100 - deduct) if plans else 0
	return {
		"score": score,
		"warnings": warnings,
		"category_counts": cat_counts,
		"dish_frequency": dish_freq,
	}


def build_planned_menu_columnar_rows(
	workdays: list[dict[str, Any]],
	plans: dict[tuple[str, str], dict[str, Any]],
	active_slots: list[str],
	*,
	meal_times: dict[str, str] | None = None,
	ramazan_mode: bool = False,
	ramazan_times: dict[str, dict[str, str]] | None = None,
) -> list[dict[str, Any]]:
	"""Planlanmış menü özetini her öğünün yemek, kalori, karbonhidrat ve alerjeni kendi sütunu altında kalacak ve Ramazan saatleri tarihin altında yazacak biçimde üretir."""
	m_times = meal_times or {}
	r_times = ramazan_times or {}
	rows: list[dict[str, Any]] = []
	for d in workdays:
		d_iso = d["date_iso"]
		if not any(plans.get((d_iso, sl)) and plans[(d_iso, sl)].get("dish_names") for sl in active_slots):
			continue
		yy, mm = d_iso[:4], d_iso[5:7]
		dt_cell = f"{d['day_num']:02d}.{mm}.{yy} {d['weekday_name']}"
		rt_d = r_times.get(d_iso) if ramazan_mode else None
		if rt_d and (rt_d.get("sahur") or rt_d.get("iftar")):
			dt_cell += f"\n🌙 Sahur: {rt_d.get('sahur', '—')} · 🌅 İftar: {rt_d.get('iftar', '—')}"
		row_dict: dict[str, Any] = {"Tarih / Gün": dt_cell}
		for sl in active_slots:
			t_s = m_times.get(sl, "")
			col_hdr = f"{sl} ({t_s})" if t_s else sl
			rec = plans.get((d_iso, sl))
			if rec and rec.get("dish_names"):
				kv = _safe_float(rec.get("total_kcal"), 0.0)
				cv = _safe_float(rec.get("total_carbs_g"), 0.0)
				als = ", ".join(rec.get("allergens") or []) or "Alerjen: Yok"
				alt_n = f" | 🥗 İkame: {rec['alt_menu_note']}" if rec.get("alt_menu_note") else ""
				row_dict[col_hdr] = f"{' · '.join(rec['dish_names'])}\n🔥 {kv:g} kcal · 🍞 {cv:g}g Karb. · ⚠️ {als}{alt_n}"
			else:
				row_dict[col_hdr] = "—"
		rows.append(row_dict)
	return rows


def _day_iso_year_week(d: dict[str, Any]) -> tuple[int, int]:
	d_iso = str(d.get("date_iso") or "").strip()[:10]
	if d_iso:
		try:
			iso_cal = date.fromisoformat(d_iso).isocalendar()
			return (int(iso_cal[0]), int(iso_cal[1]))
		except Exception:
			pass
	return (int(d.get("iso_year") or 0), int(d.get("iso_week") or 0))


def _group_month_days_by_week(days_info: list[dict[str, Any]]) -> list[list[dict[str, Any]]]:
	weeks: list[list[dict[str, Any]]] = []
	cur: list[dict[str, Any]] = []
	cur_wk: tuple[int, int] | None = None
	for d in days_info:
		if not d.get("is_workday"):
			continue
		wk = _day_iso_year_week(d)
		if cur_wk is None or wk != cur_wk:
			if cur:
				weeks.append(cur)
			cur = [d]
			cur_wk = wk
		else:
			cur.append(d)
	if cur:
		weeks.append(cur)
	return weeks


def _decode_school_logo_bytes(school_meta: dict[str, str] | None) -> bytes | None:
	"""Ayarlardaki base64 okul logosunu çözümler; yoksa None döndürür."""
	raw = str((school_meta or {}).get("cafeteria_school_logo_b64") or "").strip()
	if not raw:
		return None
	if "," in raw and raw.startswith("data:"):
		raw = raw.split(",", 1)[1]
	try:
		b = base64.b64decode(raw, validate=False)
		return b if len(b) > 64 else None
	except Exception:
		return None


def _build_weekly_grid_rows(days_list: list[dict[str, Any]], include_weekends: bool) -> list[dict[int, dict[str, Any]]]:
	"""Gün listesini Pazartesi..Cuma (veya Pazar) sütunlu haftalık satır sözlüklerine dönüştürür."""
	max_wd = 6 if include_weekends else 4
	rows: list[dict[int, dict[str, Any]]] = []
	cur: dict[int, dict[str, Any]] = {}
	cur_wk: tuple[int, int] | None = None
	for d in days_list:
		wd = int(d.get("weekday", 0))
		if wd > max_wd:
			continue
		wk = _day_iso_year_week(d)
		if cur_wk is None or wk != cur_wk:
			if cur:
				rows.append(cur)
			cur = {wd: d}
			cur_wk = wk
		else:
			cur[wd] = d
	if cur:
		rows.append(cur)
	return rows


DEFAULT_MENU_COLOR_TONE: str = "Çok Açık Pastel (Varsayılan)"

MENU_COLOR_TONE_PRESETS: dict[str, tuple[float, float]] = {
	"Beyaz / Renksiz": (0.0, 0.04),
	"Ultra Açık Pastel": (0.03, 0.10),
	"Çok Açık Pastel (Varsayılan)": (0.05, 0.16),
	"Yumuşak Pastel": (0.09, 0.24),
	"Orta Ton Pastel": (0.14, 0.34),
	"Belirgin Ton": (0.20, 0.45),
}

_MENU_WEEK_BASE_COLORS: list[dict[str, str]] = [
	{"short": "Sarı", "base": "#FACC15", "accent": "#CA8A04", "date_fg": "#713F12"},
	{"short": "Turuncu", "base": "#FB923C", "accent": "#EA580C", "date_fg": "#9A3412"},
	{"short": "Yeşil", "base": "#4ADE80", "accent": "#16A34A", "date_fg": "#14532D"},
	{"short": "Mavi", "base": "#60A5FA", "accent": "#2563EB", "date_fg": "#1E3A8A"},
	{"short": "Mor", "base": "#A78BFA", "accent": "#7C3AED", "date_fg": "#4C1D95"},
	{"short": "Gül", "base": "#FB7185", "accent": "#E11D48", "date_fg": "#881337"},
]


def _hex_to_rgb_tuple(hex_color: str) -> tuple[int, int, int]:
	h = str(hex_color or "0F172A").strip().lstrip("#")
	if len(h) != 6:
		return (15, 23, 42)
	try:
		return (int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))
	except Exception:
		return (15, 23, 42)


def _blend_hex_with_white(base_hex: str, ratio: float) -> str:
	r_clamped = max(0.0, min(1.0, float(ratio)))
	br, bg, bb = _hex_to_rgb_tuple(base_hex)
	nr = int(round(255.0 * (1.0 - r_clamped) + br * r_clamped))
	ng = int(round(255.0 * (1.0 - r_clamped) + bg * r_clamped))
	nb = int(round(255.0 * (1.0 - r_clamped) + bb * r_clamped))
	return f"#{nr:02X}{ng:02X}{nb:02X}"


def get_week_palette_pair(week_idx: int, color_tone: str | None = None) -> dict[str, str]:
	"""Verilen hafta sırası ve renk tonu ayarına göre açık/koyu arka plan + vurgu renklerini üretir."""
	tone_name = str(color_tone or DEFAULT_MENU_COLOR_TONE).strip()
	light_r, dark_r = MENU_COLOR_TONE_PRESETS.get(tone_name, MENU_COLOR_TONE_PRESETS[DEFAULT_MENU_COLOR_TONE])
	base_cfg = _MENU_WEEK_BASE_COLORS[max(0, int(week_idx)) % len(_MENU_WEEK_BASE_COLORS)]
	is_monochrome = (tone_name == "Beyaz / Renksiz")
	if is_monochrome:
		light_hex = "#FFFFFF"
		dark_hex = "#F8FAFC"
		accent_hex = "#94A3B8"
		date_fg_hex = "#0F766E"
	else:
		light_hex = _blend_hex_with_white(base_cfg["base"], light_r)
		dark_hex = _blend_hex_with_white(base_cfg["base"], dark_r)
		accent_hex = base_cfg["accent"]
		date_fg_hex = base_cfg["date_fg"]
	return {
		"short": base_cfg["short"],
		"light": light_hex,
		"dark": dark_hex,
		"accent": accent_hex,
		"date_fg": date_fg_hex,
	}


def _build_week_day_style_map(
	days_list: list[dict[str, Any]],
	*,
	start_week_idx: int = 0,
	color_tone: str | None = None,
) -> tuple[dict[str, dict[str, Any]], list[dict[str, Any]]]:
	"""Her hafta için ayrı renk tonu ve ardışık günlerde açık/koyu ton üretir."""
	style_by_iso: dict[str, dict[str, Any]] = {}
	legend_weeks: list[dict[str, Any]] = []
	seen_weeks: set[int] = set()
	prev_wk_key: tuple[int, int] | None = None
	cur_wk_pos = -1
	day_seq_in_week = 0

	ordered_days = sorted(days_list or [], key=lambda x: str(x.get("date_iso") or ""))
	for d in ordered_days:
		d_iso = str(d.get("date_iso") or "")[:10]
		if not d_iso:
			continue
		try:
			iso_cal = date.fromisoformat(d_iso).isocalendar()
			wk_key = (int(iso_cal[0]), int(iso_cal[1]))
		except Exception:
			wk_key = (0, int(d.get("iso_week") or 0))
		if prev_wk_key is None or wk_key != prev_wk_key:
			cur_wk_pos += 1
			prev_wk_key = wk_key
			day_seq_in_week = 0
		else:
			day_seq_in_week += 1

		if d.get("month_week_idx") is not None:
			eff_wk_idx = max(0, int(d["month_week_idx"]))
		else:
			eff_wk_idx = max(0, int(start_week_idx) + cur_wk_pos)
		pal = get_week_palette_pair(eff_wk_idx, color_tone=color_tone)
		is_dark = (day_seq_in_week % 2 == 1)
		bg_hex = pal["dark"] if is_dark else pal["light"]
		week_num = eff_wk_idx + 1
		style_by_iso[d_iso] = {
			"week_num": week_num,
			"palette_short": pal["short"],
			"tone": "dark" if is_dark else "light",
			"bg_hex": bg_hex,
			"bg_word": bg_hex.lstrip("#").upper(),
			"light_hex": pal["light"],
			"dark_hex": pal["dark"],
			"accent_hex": pal["accent"],
			"accent_word": pal["accent"].lstrip("#").upper(),
			"date_fg_hex": pal["date_fg"],
			"date_fg_rgb": _hex_to_rgb_tuple(pal["date_fg"]),
		}
		if week_num not in seen_weeks:
			seen_weeks.add(week_num)
			legend_weeks.append({
				"week_num": week_num,
				"label": f"{week_num}. Hafta ({pal['short']})",
				"light": pal["light"],
				"dark": pal["dark"],
				"accent": pal["accent"],
				"date_fg": pal["date_fg"],
			})
	return style_by_iso, legend_weeks


def resolve_menu_signer_slots(app_cfg: dict[str, str] | None = None) -> list[tuple[str, str]]:
	"""Yemekhane ayarlarındaki 3 imza yuvasını (Sol, Orta, Sağ) döndürür; kullanıcı özelleştirdikten sonra silinen slotu hemşire/müdür adıyla ezmez."""
	cfg = app_cfg or {}
	s1_r = str(cfg["cafeteria_sig1_role"] if "cafeteria_sig1_role" in cfg else "Hazırlayan (Revir / Diyetisyen)").strip()
	s2_r = str(cfg["cafeteria_sig2_role"] if "cafeteria_sig2_role" in cfg else "Yemekhane Sorumlusu").strip()
	s3_r = str(cfg["cafeteria_sig3_role"] if "cafeteria_sig3_role" in cfg else "Okul Müdürü (Onay)").strip()
	s1_raw = str(cfg.get("cafeteria_sig1_name") or "").strip()
	s2_raw = str(cfg.get("cafeteria_sig2_name") or "").strip()
	s3_raw = str(cfg.get("cafeteria_sig3_name") or "").strip()
	is_custom = (
		str(cfg.get("cafeteria_sigs_customized") or "0").strip() == "1"
		or bool(s1_raw or s2_raw or s3_raw)
	)
	if not is_custom:
		s1_raw = str(cfg.get("nurse_name") or "").strip()
		s3_raw = str(cfg.get("principal_name") or "").strip()
	return [(s1_r, s1_raw), (s2_r, s2_raw), (s3_r, s3_raw)]


def _normalize_signers_for_render(
	signers: list[tuple[str, str]] | None,
	meta: dict[str, str] | None,
) -> tuple[list[tuple[str, str]], bool]:
	"""İmzacı listesini ve varsa yalnızca en sağdaki imzacının sağa yaslanma bilgisini döndürür."""
	raw_slots = list(signers) if signers is not None else resolve_menu_signer_slots(meta)
	indexed = [(idx, str(r or "").strip(), str(p or "").strip()) for idx, (r, p) in enumerate(raw_slots) if (str(r or "").strip() or str(p or "").strip())]
	if not indexed:
		m = meta or {}
		if str(m.get("cafeteria_sigs_customized") or "0").strip() == "1":
			return [], False
		return [
			("Hazırlayan", str(m.get("nurse_name") or "").strip() or "........................"),
			("Onay / Okul Müdürü", str(m.get("principal_name") or "").strip() or "........................"),
		], False
	right_only = (len(raw_slots) >= 3 and len(indexed) == 1 and indexed[0][0] == len(raw_slots) - 1)
	return [(r, p) for _, r, p in indexed], right_only


def resolve_menu_signers_for_print(app_cfg: dict[str, str] | None = None) -> list[tuple[str, str]]:
	"""A4 HTML/Word baskısı için konumunu koruyarak 3 imzacı yuvasını döndürür."""
	return resolve_menu_signer_slots(app_cfg)


def _extract_meal_display_parts(
	rec: dict[str, Any],
	*,
	show_kcal: bool,
	show_carbs: bool,
	show_allergens: bool,
	show_per_dish_nutrition: bool = False,
	show_alt_note: bool = True,
) -> dict[str, Any]:
	"""Öğün yemeklerini yan yana ve kendi sütunu altında kalori + karbonhidrat + alerjen (+ opsiyonel kalem bazlı besin / ikame) bilgilerini döndürür."""
	details = rec.get("dish_details") or []
	if show_per_dish_nutrition and details:
		seg_names: list[str] = []
		for det in details:
			nm_s = str(det.get("name") or "").strip()
			if not nm_s:
				continue
			dk = _safe_float(det.get("kcal"), 0.0)
			dc = _safe_float(det.get("carbs_g"), 0.0)
			sub_p: list[str] = []
			if show_kcal and dk > 0:
				sub_p.append(f"{dk:g} kcal")
			if show_carbs and (dc > 0 or dk > 0):
				sub_p.append(f"{dc:g}g K")
			seg_names.append(f"{nm_s} ({', '.join(sub_p)})" if sub_p else nm_s)
		dishes_inline = " · ".join(seg_names)
	else:
		names = [str(nm).strip() for nm in (rec.get("dish_names") or []) if str(nm).strip()]
		dishes_inline = " · ".join(names)
	kv = _safe_float(rec.get("total_kcal"), 0.0)
	cv = _safe_float(rec.get("total_carbs_g"), 0.0)
	als = [str(a).strip() for a in (rec.get("allergens") or []) if str(a).strip()]
	alt_note = str(rec.get("alt_menu_note") or "").strip() if show_alt_note else ""
	return {
		"dishes_inline": dishes_inline,
		"kv": kv,
		"cv": cv,
		"als": als,
		"alt_note": alt_note,
		"has_kcal": bool(show_kcal and kv > 0),
		"has_carbs": bool(show_carbs and (cv > 0 or kv > 0)),
		"show_allergens": bool(show_allergens),
	}


def _split_slots_into_a4_pages(
	slots: list[str],
	plans: dict[tuple[str, str], dict[str, Any]],
	raw_days: list[dict[str, Any]],
	meal_page_mode: str,
	skip_empty_days: bool,
) -> list[dict[str, Any]]:
	"""Çoklu öğünleri kullanıcı tercihine göre tek birleşik sayfaya, her öğüne ayrı A4 sayfasına veya 2'şerli A4 sayfalarına böler."""
	clean_slots = [s for s in slots if s] or ["Öğle Yemeği"]
	mode = str(meal_page_mode or "combined").strip()
	if mode == "combined" or mode not in A4_MEAL_PAGE_MODES or len(clean_slots) <= 1:
		chunks = [clean_slots]
	elif mode == "per_meal_page":
		chunks = [[sl] for sl in clean_slots]
	else:  # auto_2_per_page
		chunks = [clean_slots[i : i + 2] for i in range(0, len(clean_slots), 2)]

	pages: list[dict[str, Any]] = []
	for ch_slots in chunks:
		if skip_empty_days:
			ch_days = [
				d for d in raw_days
				if any(plans.get((d["date_iso"], sl)) and plans[(d["date_iso"], sl)].get("dish_names") for sl in ch_slots)
			]
		else:
			ch_days = list(raw_days)
		ch_meal_cnt = sum(
			1 for d in ch_days for sl in ch_slots
			if plans.get((d["date_iso"], sl)) and plans[(d["date_iso"], sl)].get("dish_names")
		)
		if ch_meal_cnt == 0 and len(chunks) > 1:
			continue
		pages.append({
			"slots": ch_slots,
			"days": ch_days,
			"meal_count": ch_meal_cnt,
		})

	if not pages:
		pages.append({"slots": clean_slots[:1] if mode == "per_meal_page" else clean_slots, "days": [], "meal_count": 0})
	return pages


def _group_days_into_week_blocks(
	days_seq: list[dict[str, Any]],
	day_styles: dict[str, dict[str, Any]],
	plans: dict[tuple[str, str], dict[str, Any]],
	slots: list[str],
	yy: int,
	mm: int,
) -> list[dict[str, Any]]:
	"""Gün dizisini ISO hafta bloklarına ayırır; hafta başlığı, tarih aralığı, öğün sayısı ve vurgu renklerini döndürür."""
	blocks: list[list[dict[str, Any]]] = []
	cur_days: list[dict[str, Any]] = []
	cur_key: tuple[int, int] | None = None
	for d in days_seq:
		d_iso = str(d.get("date_iso") or "")[:10]
		if not d_iso:
			continue
		try:
			ic = date.fromisoformat(d_iso).isocalendar()
			wk_k = (int(ic[0]), int(ic[1]))
		except Exception:
			wk_k = (0, int(d.get("iso_week") or 0))
		if cur_key is None or wk_k != cur_key:
			if cur_days:
				blocks.append(cur_days)
			cur_days = [d]
			cur_key = wk_k
		else:
			cur_days.append(d)
	if cur_days:
		blocks.append(cur_days)

	out: list[dict[str, Any]] = []
	for idx_b, b_days in enumerate(blocks):
		d0, d1 = b_days[0], b_days[-1]
		st0 = day_styles.get(d0["date_iso"], {})
		wk_num = int(st0.get("week_num") or (idx_b + 1))
		rng_tr = f"{d0['day_num']:02d}.{mm:02d}.{yy} – {d1['day_num']:02d}.{mm:02d}.{yy}"
		m_cnt = sum(
			1 for d in b_days for sl in slots
			if plans.get((d["date_iso"], sl)) and plans[(d["date_iso"], sl)].get("dish_names")
		)
		l_hex = str(st0.get("light_hex") or "#F8FAFC")
		a_hex = str(st0.get("accent_hex") or "#0F766E")
		out.append({
			"week_num": wk_num,
			"days": b_days,
			"range_tr": rng_tr,
			"range_iso": f"{d0['date_iso']} – {d1['date_iso']}",
			"meal_count": m_cnt,
			"header_title": f"{wk_num}. HAFTA ({rng_tr})",
			"light_hex": l_hex,
			"light_word": l_hex.lstrip("#").upper(),
			"accent_hex": a_hex,
			"accent_word": a_hex.lstrip("#").upper(),
			"date_fg_hex": str(st0.get("date_fg_hex") or "#0F172A"),
			"date_fg_rgb": st0.get("date_fg_rgb", (15, 23, 42)),
		})
	return out


def _resolve_cafeteria_school_title(meta: dict[str, str] | None) -> str:
	raw_nm = str((meta or {}).get("school_name") or "").strip()
	if not raw_nm or raw_nm == "Okul / Kurum Reviri":
		return "Okul / Kurum Yemekhanesi"
	return raw_nm


def _prepare_a4_menu_context(
	connect_db_fn: Callable[[], sqlite3.Connection],
	*,
	year_month: str,
	scope: str,
	week_index: int,
	active_slots: list[str] | None,
	include_weekends: bool,
	skip_empty_days: bool,
	school_meta: dict[str, str] | None,
	color_tone: str | None = None,
	meal_page_mode: str = "combined",
	selected_week_indices: list[int] | None = None,
	week_list_mode: str = "flat",
) -> dict[str, Any]:
	"""A4 HTML, Word, PDF ve JPG çıktıları için hafta filtresi, liste gruplama düzeni, çoklu öğün sayfa gruplaması ve renkleri hazırlar."""
	ym = str(year_month or date.today().strftime("%Y-%m"))[:7]
	yy, mm = [int(x) for x in ym.split("-")]
	month_title = f"{TR_MONTH_NAMES.get(mm, mm)} {yy}"
	meta = dict(school_meta or {})
	if not meta:
		try:
			with connect_db_fn() as conn:
				for sr in conn.execute("SELECT key, value FROM app_settings").fetchall():
					meta[str(sr["key"])] = str(sr["value"])
		except Exception:
			pass

	sched = parse_service_schedule_from_cfg(meta)
	slots = [s for s in (active_slots or sched["active_meal_slots"] or ["Öğle Yemeği"]) if s]
	meal_times = sched["meal_times"]
	days_info = get_month_workdays_info(connect_db_fn, ym, include_weekends=include_weekends)
	plans = get_menu_plans_for_month(connect_db_fn, ym)

	weeks = _group_month_days_by_week(days_info)
	week_idx_by_iso = {d["date_iso"]: w_i for w_i, wk in enumerate(weeks) for d in wk}
	clean_wk_idxs: list[int] | None = None
	if selected_week_indices is not None and weeks:
		parsed_idxs: set[int] = set()
		for raw_i in selected_week_indices:
			try:
				idx_val = int(raw_i)
			except Exception:
				continue
			if 0 <= idx_val < len(weeks):
				parsed_idxs.add(idx_val)
		clean_wk_idxs = sorted(parsed_idxs)
		if clean_wk_idxs:
			safe_idx = clean_wk_idxs[0]
			raw_days = [{**d, "month_week_idx": w_i} for w_i in clean_wk_idxs for d in weeks[w_i]]
			range_txt = f"{raw_days[0]['date_iso']} – {raw_days[-1]['date_iso']}" if len(clean_wk_idxs) == 1 else ""
		else:
			safe_idx = 0
			raw_days = []
			range_txt = ""
	elif scope == "weekly" and weeks:
		safe_idx = max(0, min(week_index, len(weeks) - 1))
		raw_days = weeks[safe_idx]
		range_txt = f"{raw_days[0]['date_iso']} – {raw_days[-1]['date_iso']}"
	else:
		safe_idx = 0
		raw_days = [d for d in days_info if d.get("is_workday")]
		range_txt = ""

	if skip_empty_days:
		target_days = [
			d for d in raw_days
			if any(plans.get((d["date_iso"], sl)) and plans[(d["date_iso"], sl)].get("dish_names") for sl in slots)
		]
	else:
		target_days = raw_days

	planned_meal_count = sum(
		1 for d in target_days for sl in slots
		if plans.get((d["date_iso"], sl)) and plans[(d["date_iso"], sl)].get("dish_names")
	)
	if clean_wk_idxs is not None and weeks:
		if len(clean_wk_idxs) == len(weeks):
			base_scope_prefix = f"{month_title} Aylık Yemek Menüsü"
			scope_label = f"{base_scope_prefix} ({planned_meal_count} Öğün)"
		elif len(clean_wk_idxs) == 1:
			w_only = clean_wk_idxs[0]
			base_scope_prefix = f"{w_only + 1}. Hafta Yemek Menüsü"
			scope_label = f"{base_scope_prefix} ({range_txt} · {planned_meal_count} Öğün)"
		elif len(clean_wk_idxs) >= 2:
			wk_nums_txt = ", ".join(f"{i + 1}." for i in clean_wk_idxs[:-1]) + f" ve {clean_wk_idxs[-1] + 1}. Hafta"
			base_scope_prefix = f"{month_title} Yemek Menüsü — {wk_nums_txt}"
			scope_label = f"{base_scope_prefix} ({planned_meal_count} Öğün)"
		else:
			base_scope_prefix = f"{month_title} Seçili Haftalar Menüsü"
			scope_label = f"{base_scope_prefix} (0 Öğün)"
	elif scope == "weekly" and weeks:
		base_scope_prefix = f"{safe_idx + 1}. Hafta Yemek Menüsü"
		scope_label = f"{base_scope_prefix} ({range_txt} · {planned_meal_count} Öğün)"
	else:
		base_scope_prefix = f"{month_title} Aylık Yemek Menüsü"
		scope_label = f"{base_scope_prefix} ({planned_meal_count} Öğün)"

	eff_page_mode = str(meal_page_mode or meta.get("cafeteria_a4_meal_page_mode") or "combined").strip()
	if eff_page_mode not in A4_MEAL_PAGE_MODES:
		eff_page_mode = "combined"
	eff_week_list_mode = str(week_list_mode or meta.get("cafeteria_a4_week_list_mode") or "flat").strip()
	if eff_week_list_mode not in A4_WEEK_LIST_MODES:
		eff_week_list_mode = "flat"

	eff_tone = str(color_tone or meta.get("cafeteria_menu_color_tone") or DEFAULT_MENU_COLOR_TONE).strip()
	start_wk_for_styles = safe_idx if ((scope == "weekly" or (clean_wk_idxs and len(clean_wk_idxs) == 1)) and weeks) else 0

	slot_page_groups = _split_slots_into_a4_pages(slots, plans, raw_days, eff_page_mode, skip_empty_days)
	slot_multi_page = len(slot_page_groups) > 1
	if eff_week_list_mode == "page_per_week":
		page_groups: list[dict[str, Any]] = []
		for spg in slot_page_groups:
			spg_styles, _ = _build_week_day_style_map(
				spg["days"],
				start_week_idx=start_wk_for_styles,
				color_tone=eff_tone,
			)
			wk_blocks = _group_days_into_week_blocks(spg["days"], spg_styles, plans, spg["slots"], yy, mm)
			if wk_blocks:
				for wb in wk_blocks:
					page_groups.append({
						"slots": spg["slots"],
						"days": wb["days"],
						"meal_count": wb["meal_count"],
						"week_idx": max(0, int(wb["week_num"]) - 1),
						"week_sub_label": f"{wb['week_num']}. Hafta ({wb['range_tr']})",
					})
			else:
				page_groups.append(spg)
	else:
		page_groups = slot_page_groups

	days_names_s = ", ".join(TR_WEEKDAYS_ABBR.get(wd, "") for wd in sorted(sched["weekdays_set"]))
	slot_times_parts = [f"{sl}: {meal_times.get(sl, '')}" if meal_times.get(sl) else sl for sl in slots]
	schedule_line = f"Haftalık Hizmet: {sched['days_per_week']} Gün ({days_names_s}) · Günlük {len(slots)} Öğün · " + " | ".join(slot_times_parts)
	ramazan_times: dict[str, dict[str, str]] = {}
	if sched["ramazan_mode"]:
		ramazan_times = get_ramazan_times_for_dates(connect_db_fn, sched["ramazan_province"], [d["date_iso"] for d in raw_days])
		schedule_line += f" · 🌙 Ramazan Modu ({sched['ramazan_province']} İftar & Sahur Saatleri)"
	eff_wknds = include_weekends or any(wd >= 5 for wd in sched["weekdays_set"])
	day_styles, _ = _build_week_day_style_map(
		target_days,
		start_week_idx=start_wk_for_styles,
		color_tone=eff_tone,
	)

	return {
		"ym": ym,
		"yy": yy,
		"mm": mm,
		"month_title": month_title,
		"slots": slots,
		"meal_times": meal_times,
		"plans": plans,
		"raw_days": raw_days,
		"target_days": target_days,
		"page_groups": page_groups,
		"slot_multi_page": slot_multi_page,
		"meal_page_mode": eff_page_mode,
		"week_list_mode": eff_week_list_mode,
		"selected_week_indices": clean_wk_idxs,
		"start_wk_for_styles": start_wk_for_styles,
		"base_scope_prefix": base_scope_prefix,
		"range_txt": range_txt,
		"safe_idx": safe_idx,
		"weeks_present": bool(weeks),
		"eff_tone": eff_tone,
		"scope_label": scope_label,
		"schedule_line": schedule_line,
		"days_names_short": days_names_s,
		"meta": meta,
		"sched": sched,
		"eff_wknds": eff_wknds,
		"ramazan_mode": sched["ramazan_mode"],
		"ramazan_province": sched["ramazan_province"],
		"ramazan_times": ramazan_times,
		"day_styles": day_styles,
	}


def _render_html_meal_cell(
	rec: dict[str, Any],
	*,
	show_kcal: bool,
	show_carbs: bool,
	show_allergens: bool,
	show_per_dish_nutrition: bool = False,
) -> str:
	parts = _extract_meal_display_parts(
		rec,
		show_kcal=show_kcal,
		show_carbs=show_carbs,
		show_allergens=show_allergens,
		show_per_dish_nutrition=show_per_dish_nutrition,
	)
	dishes_html = f"<div class='dishes'>{html.escape(parts['dishes_inline'])}</div>"
	meta_bits: list[str] = []
	if parts["has_kcal"]:
		meta_bits.append(f"<span class='meta-pill kcal-pill'>{parts['kv']:g} kcal</span>")
	if parts["has_carbs"]:
		meta_bits.append(f"<span class='meta-pill carb-pill'>{parts['cv']:g} g Karb.</span>")
	if parts["show_allergens"]:
		if parts["als"]:
			al_str = " · ".join(format_allergen_badge(a) for a in parts["als"])
			meta_bits.append(f"<span class='meta-pill al-pill'>{html.escape(al_str)}</span>")
		else:
			meta_bits.append("<span class='meta-quiet-ok'>Alerjen: Yok</span>")
	if parts["alt_note"]:
		meta_bits.append(f"<span class='meta-pill alt-pill'>İkame: {html.escape(parts['alt_note'])}</span>")
	meta_div = f"<div class='cell-meta'>{' '.join(meta_bits)}</div>" if meta_bits else ""
	return f"<div class='meal-col-box'>{dishes_html}{meta_div}</div>"


def build_menu_a4_html(
	connect_db_fn: Callable[[], sqlite3.Connection],
	*,
	year_month: str,
	scope: str = "monthly",
	week_index: int = 0,
	active_slots: list[str] | None = None,
	show_kcal: bool = True,
	show_carbs: bool = True,
	show_allergens: bool = True,
	include_weekends: bool = False,
	layout_mode: str = "standard",
	skip_empty_days: bool = True,
	signers: list[tuple[str, str]] | None = None,
	school_meta: dict[str, str] | None = None,
	color_tone: str | None = None,
	meal_page_mode: str = "combined",
	page_orientation: str = "auto",
	show_per_dish_nutrition: bool = False,
	show_daily_total_col: bool = False,
	selected_week_indices: list[int] | None = None,
	week_list_mode: str = "flat",
) -> str:
	"""Aylık, haftalık veya seçili çoklu haftaları düz liste, hafta hafta ayrılmış bloklar veya hafta başına ayrı A4 sayfası olarak HTML üretir."""
	ctx_p = _prepare_a4_menu_context(
		connect_db_fn,
		year_month=year_month,
		scope=scope,
		week_index=week_index,
		active_slots=active_slots,
		include_weekends=include_weekends,
		skip_empty_days=skip_empty_days,
		school_meta=school_meta,
		color_tone=color_tone,
		meal_page_mode=meal_page_mode,
		selected_week_indices=selected_week_indices,
		week_list_mode=week_list_mode,
	)
	yy, mm = ctx_p["yy"], ctx_p["mm"]
	meal_times = ctx_p["meal_times"]
	plans = ctx_p["plans"]
	page_groups = ctx_p["page_groups"]
	scope_label = ctx_p["scope_label"]
	meta = ctx_p["meta"]
	sched = ctx_p["sched"]
	eff_wknds = ctx_p["eff_wknds"]
	ramazan_mode = bool(ctx_p.get("ramazan_mode"))
	ramazan_times = ctx_p.get("ramazan_times") or {}
	eff_week_list_mode = ctx_p["week_list_mode"]
	slot_multi_page = bool(ctx_p.get("slot_multi_page"))

	inst_top = html.escape(meta.get("institution_top_header") or "T.C. MİLLÎ EĞİTİM BAKANLIĞI")
	school_nm = html.escape(_resolve_cafeteria_school_title(meta))
	custom_board_note = str(meta.get("cafeteria_board_note") or "").strip()
	footer_note = html.escape(
		custom_board_note
		or "* Gıda alerjisi veya özel beslenme gereksinimi (Çölyak, Tip 1 Diyabet vb.) bulunan öğrencilerimiz için okul reviri ile koordineli alternatif sunum uygulanmaktadır."
	)
	logo_bytes = _decode_school_logo_bytes(meta)
	logo_img_html = ""
	if logo_bytes:
		b64_s = base64.b64encode(logo_bytes).decode("ascii")
		mime_l = "image/png" if logo_bytes[:4] == b"\x89PNG" else "image/jpeg"
		logo_img_html = f"<img src='data:{mime_l};base64,{b64_s}' style='height:42px;max-width:86px;object-fit:contain;margin-bottom:2px;' alt='Okul Logosu'><br>"

	sig_list, sig_right_only = _normalize_signers_for_render(signers, meta)
	sig_box_style = "margin-left:auto;flex:0 0 34%;max-width:34%;" if sig_right_only else ""
	sig_html = "".join(
		f"<div class='sig-box' style='{sig_box_style}'><div class='sig-role'>{html.escape(str(role))}</div>"
		f"<div class='sig-name'>{html.escape(str(person)) if str(person or '').strip() else '&nbsp;'}</div>"
		f"<div class='sig-line'>İmza / Tarih</div></div>"
		for role, person in sig_list
	)

	is_compact = (layout_mode == "compact_one_page")
	is_grid = (layout_mode == "weekly_grid")
	max_slots_on_any_page = max(len(pg["slots"]) for pg in page_groups)
	dense_cols = (not is_grid) and max_slots_on_any_page >= 3
	single_week_each_page = (
		scope == "weekly"
		or eff_week_list_mode == "page_per_week"
		or (ctx_p["selected_week_indices"] is not None and len(ctx_p["selected_week_indices"]) == 1)
	)

	orient_req = str(page_orientation or meta.get("cafeteria_a4_orientation") or "auto").strip().lower()
	if orient_req in ("portrait", "landscape"):
		page_orient = orient_req
	else:
		page_orient = "landscape" if (is_grid or (max_slots_on_any_page >= 2 and not single_week_each_page)) else "portrait"
	page_w = "297mm" if page_orient == "landscape" else "210mm"
	tbl_font = "8.8px" if is_compact else ("9.2px" if dense_cols else ("9.6px" if is_grid else "10.5px"))
	cell_pad = "2.2px 4.5px" if is_compact else ("3px 5px" if (dense_cols or page_orient == "landscape") else "4px 6px")
	sig_top = "6px" if is_compact else "8px"

	days_names_s = ctx_p["days_names_short"]
	sheets_html: list[str] = []
	multi_page = len(page_groups) > 1
	show_row_wk_badge = (eff_week_list_mode == "flat" and not single_week_each_page)

	def _build_grid_rows_html(seq_days: list[dict[str, Any]], wd_cols: list[int], pg_slots: list[str], pg_styles: dict[str, dict[str, Any]]) -> list[str]:
		grid_weeks = _build_weekly_grid_rows(seq_days, eff_wknds or any(w >= 5 for w in wd_cols))
		out_rows: list[str] = []
		for wk_dict in grid_weeks:
			tds = []
			for wd in wd_cols:
				d = wk_dict.get(wd)
				if not d:
					tds.append("<td class='empty-cell'><div class='cell-keep'>—</div></td>")
					continue
				d_iso = d["date_iso"]
				st = pg_styles.get(d_iso, {})
				bg_hex = st.get("bg_hex", "#FEF9C3")
				acc_hex = st.get("accent_hex", "#CA8A04")
				fg_hex = st.get("date_fg_hex", "#0F172A")
				wk_num = st.get("week_num", 1)
				rt_d = ramazan_times.get(d_iso) if ramazan_mode else None
				ram_sub = (
					f"<div class='ram-date-sub'>🌙 Sahur: <b>{html.escape(rt_d['sahur'])}</b> · 🌅 İftar: <b>{html.escape(rt_d['iftar'])}</b></div>"
					if rt_d
					else ""
				)
				grid_wk_tag = (
					f" <span class='wk-tag' style='border-color:{acc_hex};color:{fg_hex};'>{wk_num}. Hft</span>"
					if show_row_wk_badge
					else ""
				)
				cell_parts = [
					f"<div class='grid-dt' style='color:{fg_hex};border-bottom-color:{acc_hex};'>"
					f"<div>{d['day_num']:02d}.{mm:02d}.{yy}{grid_wk_tag}</div>"
					f"{ram_sub}</div>"
				]
				for sl in pg_slots:
					rec = plans.get((d_iso, sl))
					if rec and rec.get("dish_names"):
						sl_hdr = f"<div class='grid-sl'>{html.escape(sl)}</div>" if len(pg_slots) > 1 else ""
						cell_parts.append(
							f"<div class='grid-slot-block'>{sl_hdr}"
							+ _render_html_meal_cell(
								rec,
								show_kcal=show_kcal,
								show_carbs=show_carbs,
								show_allergens=show_allergens,
								show_per_dish_nutrition=show_per_dish_nutrition,
							)
							+ "</div>"
						)
					else:
						cell_parts.append("<div class='empty-cell'>—</div>")
				tds.append(f"<td style='background:{bg_hex};border-top:3px solid {acc_hex};'><div class='cell-keep'>{''.join(cell_parts)}</div></td>")
			out_rows.append(f"<tr>{''.join(tds)}</tr>")
		return out_rows

	def _build_list_rows_html(seq_days: list[dict[str, Any]], pg_slots: list[str], pg_styles: dict[str, dict[str, Any]]) -> list[str]:
		out_rows: list[str] = []
		for d in seq_days:
			d_iso = d["date_iso"]
			st = pg_styles.get(d_iso, {})
			bg_hex = st.get("bg_hex", "#FEF9C3")
			acc_hex = st.get("accent_hex", "#CA8A04")
			fg_hex = st.get("date_fg_hex", "#0F172A")
			wk_num = st.get("week_num", 1)
			rt_d = ramazan_times.get(d_iso) if ramazan_mode else None
			ram_line = (
				f"<div class='ram-date-sub'>🌙 Sahur: {html.escape(rt_d['sahur'])} · 🌅 İftar: {html.escape(rt_d['iftar'])}</div>"
				if (rt_d and is_compact)
				else (
					f"<div class='ram-date-sub'>🌙 Sahur: <b>{html.escape(rt_d['sahur'])}</b><br>🌅 İftar: <b>{html.escape(rt_d['iftar'])}</b></div>"
					if rt_d
					else ""
				)
			)
			wk_badge = f" <span class='wk-tag' style='border-color:{acc_hex};color:{fg_hex};'>{wk_num}. Hft</span>" if show_row_wk_badge else ""
			dt_tr = (
				f"<div class='cell-keep'>"
				f"<div class='dt-main'>{d['day_num']:02d}.{mm:02d}.{yy}</div>"
				f"<div class='dt-sub'><small style='color:{fg_hex};'>{html.escape(d['weekday_name'])}</small>{wk_badge}</div>"
				f"{ram_line}</div>"
			)
			day_kcal = 0.0
			day_carbs = 0.0
			cells = [f"<td class='col-date' style='background:{bg_hex};color:{fg_hex};border-left:4px solid {acc_hex};'>{dt_tr}</td>"]
			for sl in pg_slots:
				rec = plans.get((d_iso, sl))
				if rec and rec.get("dish_names"):
					day_kcal += _safe_float(rec.get("total_kcal"), 0.0)
					day_carbs += _safe_float(rec.get("total_carbs_g"), 0.0)
					inner_h = _render_html_meal_cell(
						rec,
						show_kcal=show_kcal,
						show_carbs=show_carbs,
						show_allergens=show_allergens,
						show_per_dish_nutrition=show_per_dish_nutrition,
					)
					cells.append(f"<td class='col-meal' style='background:{bg_hex};'><div class='cell-keep'>{inner_h}</div></td>")
				else:
					cells.append(f"<td class='col-meal empty-cell' style='background:{bg_hex};'><div class='cell-keep'>—</div></td>")
			if show_daily_total_col and (show_kcal or show_carbs) and len(pg_slots) > 1:
				tot_parts = []
				if show_kcal and day_kcal > 0:
					tot_parts.append(f"<b>{day_kcal:g} kcal</b>")
				if show_carbs and (day_carbs > 0 or day_kcal > 0):
					tot_parts.append(f"<small style='color:#1e40af;font-weight:700;'>{day_carbs:g} g Karb.</small>")
				tot_txt = "<br>".join(tot_parts) if tot_parts else "—"
				cells.append(f"<td class='col-tot' style='background:{bg_hex};color:{fg_hex};'><div class='cell-keep'>{tot_txt}</div></td>")
			out_rows.append(f"<tr>{''.join(cells)}</tr>")
		return out_rows

	col_dt_w = "102px" if ramazan_mode else ("74px" if is_compact else "82px")

	for pg_idx, pg in enumerate(page_groups):
		pg_slots = pg["slots"]
		pg_days = pg["days"]
		pg_cnt = pg["meal_count"]
		wk_sub_lbl = str(pg.get("week_sub_label") or "").strip()
		pg_start_wk = int(pg.get("week_idx", ctx_p["start_wk_for_styles"]))
		pg_styles, _ = _build_week_day_style_map(
			pg_days,
			start_week_idx=pg_start_wk,
			color_tone=ctx_p["eff_tone"],
		)
		for d_pg in pg_days:
			d_iso_pg = d_pg["date_iso"]
			if d_iso_pg in ctx_p["day_styles"]:
				pg_styles[d_iso_pg] = ctx_p["day_styles"][d_iso_pg]

		if wk_sub_lbl:
			slots_part = f" · {' & '.join(pg_slots)}" if slot_multi_page else ""
			pg_title = f"{ctx_p['month_title']} Yemek Menüsü — {wk_sub_lbl}{slots_part} ({pg_cnt} Öğün)"
			pg_slot_times = [f"{sl}: {meal_times.get(sl, '')}" if meal_times.get(sl) else sl for sl in pg_slots]
			pg_sched = f"Haftalık Hizmet: {sched['days_per_week']} Gün ({days_names_s}) · Sayfa ({pg_idx + 1}/{len(page_groups)}) · " + " | ".join(pg_slot_times)
			if ramazan_mode:
				pg_sched += f" · 🌙 Ramazan Modu ({ctx_p['ramazan_province']} İftar & Sahur Saatleri)"
		elif multi_page:
			slots_title_str = " & ".join(pg_slots)
			rng_part = f"{ctx_p['range_txt']} · " if ctx_p["range_txt"] else ""
			pg_title = f"{ctx_p['base_scope_prefix']} — {slots_title_str} ({rng_part}{pg_cnt} Öğün)"
			pg_slot_times = [f"{sl}: {meal_times.get(sl, '')}" if meal_times.get(sl) else sl for sl in pg_slots]
			pg_sched = f"Haftalık Hizmet: {sched['days_per_week']} Gün ({days_names_s}) · Öğün ({pg_idx + 1}/{len(page_groups)}): " + " | ".join(pg_slot_times)
			if ramazan_mode:
				pg_sched += f" · 🌙 Ramazan Modu ({ctx_p['ramazan_province']} İftar & Sahur Saatleri)"
		else:
			pg_title = scope_label
			pg_sched = ctx_p["schedule_line"]

		has_tot_col = bool(show_daily_total_col and (show_kcal or show_carbs) and len(pg_slots) > 1)
		if is_grid:
			wd_cols = sorted({int(d["weekday"]) for d in pg_days}) or [0, 1, 2, 3, 4]
			hdr_cols = [f"<th>{TR_WEEKDAYS_SHORT[wd]}</th>" for wd in wd_cols]
			list_colgroup_html = ""
		else:
			wd_cols = []
			hdr_cols = ["<th class='col-date'>Tarih / Gün</th>"] + [
				f"<th class='col-meal'>{html.escape(sl)}" + (f"<br><small style='font-weight:500;opacity:.92'>{html.escape(meal_times[sl])}</small>" if meal_times.get(sl) else "") + "</th>"
				for sl in pg_slots
			]
			if has_tot_col:
				hdr_cols.append("<th class='col-tot'>Günlük Toplam</th>")
			list_colgroup_html = (
				"<colgroup>"
				f"<col class='col-date-spec' style='width:{col_dt_w};'>"
				+ "".join("<col class='col-meal-spec'>" for _ in pg_slots)
				+ ("<col class='col-tot-spec' style='width:78px;'>" if has_tot_col else "")
				+ "</colgroup>"
			)

		if eff_week_list_mode == "grouped_weeks" and pg_days:
			wk_blocks = _group_days_into_week_blocks(pg_days, pg_styles, plans, pg_slots, yy, mm)
			group_sections: list[str] = []
			for wb in wk_blocks:
				if is_grid:
					b_wd_cols = sorted({int(d["weekday"]) for d in wb["days"]}) or wd_cols or [0, 1, 2, 3, 4]
					b_hdr_cols = [f"<th>{TR_WEEKDAYS_SHORT[wd]}</th>" for wd in b_wd_cols]
					b_rows = _build_grid_rows_html(wb["days"], b_wd_cols, pg_slots, pg_styles)
					b_colgroup = ""
				else:
					b_hdr_cols = hdr_cols
					b_rows = _build_list_rows_html(wb["days"], pg_slots, pg_styles)
					b_colgroup = list_colgroup_html
				group_sections.append(
					f"<div class='week-group-block'>"
					f"<div class='week-group-hdr' style='background:{wb['light_hex']};border-left:5px solid {wb['accent_hex']};color:{wb['date_fg_hex']};'>"
					f"<span class='week-group-title'><span class='wk-dot' style='background:{wb['accent_hex']};'></span>{html.escape(wb['header_title'])}</span>"
					f"<span class='week-group-sub'>{len(wb['days'])} Gün · {wb['meal_count']} Öğün</span>"
					f"</div>"
					f"<table>{b_colgroup}<thead><tr>{''.join(b_hdr_cols)}</tr></thead><tbody>{''.join(b_rows)}</tbody></table>"
					f"</div>"
				)
			body_tables_html = "".join(group_sections)
		else:
			rows_html = _build_grid_rows_html(pg_days, wd_cols, pg_slots, pg_styles) if is_grid else _build_list_rows_html(pg_days, pg_slots, pg_styles)
			tbody_inner = (
				"".join(rows_html)
				if rows_html
				else f"<tr><td colspan='{max(2, len(hdr_cols))}' class='empty-cell'><div class='cell-keep'>Bu dönem için öğün girilmiş gün bulunamadı.</div></td></tr>"
			)
			body_tables_html = (
				f"<table>{list_colgroup_html}"
				f"<thead><tr>{''.join(hdr_cols)}</tr></thead>"
				f"<tbody>{tbody_inner}</tbody>"
				f"</table>"
			)

		sheets_html.append(
			f"""<div class='a4-sheet'>
  <div class='antet'>
    {logo_img_html}
    <div class='antet-top'>{inst_top}</div>
    <div class='antet-school'>{school_nm}</div>
    <div class='antet-title'>{html.escape(pg_title)}</div>
    <div class='antet-sched'>{html.escape(pg_sched)}</div>
  </div>
  {body_tables_html}
  <div class='doc-footer'>
    <div class='note-line'>{footer_note}</div>
    <div class='sig-row'>{sig_html}</div>
  </div>
</div>"""
		)

	pg_badge = f" · {len(sheets_html)} A4 Sayfa" if multi_page else ""
	orient_lbl = "Yatay A4" if page_orient == "landscape" else "Dikey A4"
	print_sheet_pad = "5mm 7mm" if is_compact else "7.5mm 9.5mm"
	sheet_pad = "6mm 8mm" if is_compact else "9mm 11mm"
	wk_font = "7.8px" if is_compact else "8.2px"
	ram_font = "7.8px" if is_compact else "8.5px"
	tbl_layout = "fixed"
	dish_lh = "1.2" if is_compact else "1.3"
	pill_font = "7.8px" if (is_compact or dense_cols) else "8.4px"
	wk_grp_gap = "5px" if is_compact else "7px"
	sheets_joined = "".join(sheets_html)
	return f"""<!DOCTYPE html>
<html>
<head>
<meta charset='utf-8'>
<title>{html.escape(scope_label)}</title>
<style>
@page {{ size: A4 {page_orient}; margin: 0mm; }}
* {{ box-sizing: border-box; -webkit-print-color-adjust: exact !important; print-color-adjust: exact !important; }}
body {{ font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, Arial, sans-serif; color: #0f172a; background: #f1f5f9; margin: 0; padding: 12px; }}
.topbar {{ position: sticky; top: 0; z-index: 20; max-width: {page_w}; margin: 0 auto 12px auto; padding: 8px 12px; background: rgba(255,255,255,0.94); backdrop-filter: blur(8px); border: 1px solid #cbd5e1; border-radius: 10px; box-shadow: 0 4px 14px rgba(15,23,42,0.06); display: flex; flex-wrap: wrap; justify-content: space-between; align-items: center; gap: 8px; }}
.topbar-meta {{ display: flex; flex-direction: column; gap: 1px; }}
.topbar-title {{ font-weight: 800; font-size: 12.5px; color: #0f172a; }}
.topbar-sub {{ font-size: 11px; color: #475569; font-weight: 500; }}
.topbar-actions {{ display: flex; flex-wrap: wrap; align-items: center; gap: 6px; }}
.zoom-grp {{ display: inline-flex; background: #f1f5f9; border: 1px solid #cbd5e1; border-radius: 7px; padding: 2px; gap: 2px; }}
.zoom-btn {{ border: none; background: transparent; color: #475569; font-size: 11px; font-weight: 700; padding: 4px 8px; border-radius: 5px; cursor: pointer; }}
.zoom-btn:hover {{ color: #0f172a; background: rgba(255,255,255,0.7); }}
.zoom-btn.active {{ background: #fff; color: #0f766e; box-shadow: 0 1px 3px rgba(15,23,42,0.1); }}
.btn-pdf {{ padding: 7px 11px; background: #be123c; color: #fff; border: none; border-radius: 7px; font-size: 11.5px; font-weight: 700; cursor: pointer; transition: background .15s; }}
.btn-pdf:hover {{ background: #e11d48; }}
.btn-jpg {{ padding: 7px 11px; background: #0369a1; color: #fff; border: none; border-radius: 7px; font-size: 11.5px; font-weight: 700; cursor: pointer; transition: background .15s; }}
.btn-jpg:hover {{ background: #0284c7; }}
.btn-print {{ padding: 7px 14px; background: #0f766e; color: #fff; border: none; border-radius: 7px; font-size: 12px; font-weight: 700; cursor: pointer; transition: background .15s; }}
.btn-print:hover {{ background: #0d9488; }}
#a4-stage {{ transform-origin: top center; }}
.a4-sheet {{ width: min(100%, {page_w}); margin: 0 auto 16px auto; padding: {sheet_pad}; background: #fff; border: 1px solid #cbd5e1; border-radius: 4px; box-shadow: 0 10px 28px rgba(15,23,42,.10); }}
.antet {{ text-align: center; border-bottom: 1.5px solid #0f766e; padding-bottom: 4px; margin-bottom: 6px; page-break-after: avoid; break-after: avoid; }}
.antet-top {{ font-size: 9.5px; font-weight: 600; color: #64748b; letter-spacing: .6px; }}
.antet-school {{ font-size: 13.5px; font-weight: 800; color: #0f766e; margin-top: 1px; }}
.antet-title {{ font-size: 13px; font-weight: 800; color: #0f172a; margin-top: 1px; }}
.antet-sched {{ font-size: 9.2px; color: #475569; margin-top: 2px; }}
.week-group-block {{ margin-bottom: {wk_grp_gap}; page-break-inside: avoid !important; break-inside: avoid !important; }}
.week-group-block:last-of-type {{ margin-bottom: 0; }}
.week-group-hdr {{ display: flex; justify-content: space-between; align-items: center; padding: 3px 8px; border: 1px solid #94a3b8; border-bottom: none; border-radius: 5px 5px 0 0; font-size: 10px; font-weight: 800; page-break-after: avoid !important; break-after: avoid !important; }}
.week-group-title {{ letter-spacing: .2px; display: inline-flex; align-items: center; }}
.wk-dot {{ display: inline-block; width: 7px; height: 7px; border-radius: 50%; margin-right: 6px; flex-shrink: 0; }}
.week-group-sub {{ font-size: 9px; font-weight: 700; opacity: .88; }}
.wk-tag {{ display: inline-block; font-size: {wk_font}; font-weight: 700; background: rgba(255,255,255,0.85); border: 1px solid #94a3b8; border-radius: 3px; padding: 0 3px; margin-left: 3px; vertical-align: middle; }}
.ram-date-sub {{ margin-top: 2px; padding-top: 2px; border-top: 1px dashed rgba(15,118,110,0.32); font-size: {ram_font}; color: #0f766e; font-weight: 600; line-height: 1.25; white-space: normal; }}
table {{ width: 100%; border-collapse: collapse; font-size: {tbl_font}; table-layout: {tbl_layout}; }}
thead {{ display: table-header-group; }}
tr, td, .cell-keep, .grid-slot-block, .meal-col-box {{ page-break-inside: avoid !important; break-inside: avoid !important; }}
th, td {{ border: 1px solid #94a3b8; padding: {cell_pad}; vertical-align: top; text-align: left; color: #0f172a; word-wrap: break-word; }}
th {{ background: #0f766e; color: #fff; font-weight: 700; text-align: center; padding: 3.5px 5px; }}
.col-date {{ width: {col_dt_w}; min-width: {col_dt_w}; max-width: {col_dt_w}; font-weight: 700; white-space: nowrap; overflow: hidden; }}
.dt-main {{ line-height: 1.2; }}
.dt-sub {{ display: flex; flex-wrap: wrap; align-items: center; gap: 2px; line-height: 1.2; }}
.col-tot {{ width: 78px; min-width: 78px; max-width: 78px; text-align: center; vertical-align: middle; }}
.grid-dt {{ font-weight: 800; border-bottom: 1px solid rgba(148,163,184,0.65); margin-bottom: 3px; padding-bottom: 2px; font-size: 9.5px; }}
.grid-slot-block {{ padding: 2px 0; border-bottom: 1px dotted rgba(148,163,184,0.45); }}
.grid-slot-block:last-child {{ border-bottom: none; padding-bottom: 0; }}
.grid-sl {{ font-weight: 700; color: #0f766e; font-size: 8.8px; margin-bottom: 1px; letter-spacing: .1px; }}
.meal-col-box {{ display: flex; flex-direction: column; gap: 2px; }}
.dishes {{ font-weight: 650; color: #0f172a; line-height: {dish_lh}; }}
.cell-meta {{ margin-top: 1.5px; padding-top: 1.5px; border-top: 1px dashed rgba(148,163,184,0.38); display: flex; flex-wrap: wrap; gap: 2.5px; align-items: center; }}
.meta-pill {{ display: inline-block; background: rgba(255,255,255,0.78); border: 1px solid rgba(148,163,184,0.35); border-radius: 3px; padding: 0.5px 4px; font-size: {pill_font}; font-weight: 600; line-height: 1.2; }}
.kcal-pill {{ color: #9a3412; background: rgba(255,247,237,0.86); border-color: rgba(251,146,60,0.42); }}
.carb-pill {{ color: #1e40af; background: rgba(239,246,255,0.86); border-color: rgba(96,165,250,0.42); }}
.al-pill {{ color: #991b1b; background: rgba(254,242,242,0.92); border-color: rgba(248,113,113,0.45); }}
.meta-quiet-ok {{ display: inline-block; font-size: {pill_font}; color: #64748b; font-weight: 500; padding: 0 2px; line-height: 1.2; }}
.alt-pill {{ color: #0f766e; border-color: rgba(45,212,191,0.5); background: rgba(240,253,250,0.92); }}
.empty-cell {{ text-align: center; color: #94a3b8; background: #f8fafc; }}
.doc-footer {{ margin-top: 5px; page-break-inside: avoid !important; break-inside: avoid !important; page-break-before: avoid; break-before: avoid; }}
.note-line {{ margin-top: 0; font-size: 8.8px; color: #475569; font-style: italic; }}
.sig-row {{ margin-top: {sig_top}; display: flex; justify-content: space-around; gap: 18px; page-break-inside: avoid !important; break-inside: avoid !important; }}
.sig-box {{ flex: 1; text-align: center; border-top: 1px solid #94a3b8; padding-top: 4px; font-size: 10px; }}
.sig-role {{ font-weight: 700; color: #1e293b; }}
.sig-name {{ font-weight: 600; color: #0f766e; margin-top: 1px; min-height: 13px; }}
.sig-line {{ font-size: 8.8px; color: #64748b; margin-top: 10px; }}
@media print {{
  @page {{ size: A4 {page_orient}; margin: 0mm; }}
  .topbar {{ display: none !important; }}
  #a4-stage {{ zoom: 1 !important; }}
  html, body {{ background: #fff !important; margin: 0 !important; padding: 0 !important; }}
  .a4-sheet {{
    width: 100% !important;
    border: none !important;
    border-radius: 0 !important;
    box-shadow: none !important;
    margin: 0 !important;
    padding: {print_sheet_pad} !important;
    -webkit-box-decoration-break: clone;
    box-decoration-break: clone;
  }}
  .a4-sheet + .a4-sheet {{ page-break-before: always; break-before: page; }}
}}
</style>
</head>
<body>
<div class='topbar'>
  <div class='topbar-meta'>
    <span class='topbar-title'>🍽️ A4 Menü Önizleme ({html.escape(scope_label)}{html.escape(pg_badge)})</span>
    <span class='topbar-sub'>📐 {orient_lbl} · {len(sheets_html)} Sayfa · Renkli Kurumsal Antet</span>
  </div>
  <div class='topbar-actions'>
    <div class='zoom-grp' title='Önizleme Ölçeği'>
      <button type='button' class='zoom-btn' onclick="setA4Zoom('0.8', this)">%80</button>
      <button type='button' class='zoom-btn' onclick="setA4Zoom('0.9', this)">%90</button>
      <button type='button' class='zoom-btn active' onclick="setA4Zoom('1', this)">%100</button>
    </div>
    <button type='button' class='btn-pdf' onclick='saveA4AsPdf()' title='Tarayıcı üst/alt bilgisi olmadan doğrudan resmi A4 PDF indir'>📄 PDF İndir</button>
    <button type='button' class='btn-jpg' onclick='saveA4AsJpg()' title='A4 Menü Önizlemesini yüksek çözünürlüklü JPG ekran fotoğrafı olarak kaydet'>📸 JPG Kaydet</button>
    <button type='button' class='btn-print' onclick='window.print()'>🖨️ A4 Yazdır</button>
  </div>
</div>
<div id='a4-stage'>
{sheets_joined}
</div>
<script>
function setA4Zoom(z, btn) {{
  var st = document.getElementById('a4-stage');
  if (st) st.style.zoom = z;
  var bs = document.querySelectorAll('.zoom-btn');
  for (var i = 0; i < bs.length; i++) bs[i].classList.remove('active');
  if (btn) btn.classList.add('active');
}}
function saveA4AsPdf() {{
  try {{
    if (window.parent && window.parent !== window && window.parent.document) {{
      var pdfBtn = window.parent.document.querySelector('button[onclick*=".pdf"]');
      if (pdfBtn) {{ pdfBtn.click(); return; }}
    }}
  }} catch (e) {{}}
  window.print();
}}
function saveA4AsJpg() {{
  try {{
    if (window.parent && window.parent !== window && window.parent.document) {{
      var dlBtn = window.parent.document.querySelector('button[onclick*=".jpg"]');
      if (dlBtn) {{ dlBtn.click(); return; }}
    }}
  }} catch (e) {{}}
  window.print();
}}
</script>
</body>
</html>"""


def _ensure_docx_mod():
	import docx
	from docx.enum.section import WD_ORIENT
	from docx.enum.table import WD_TABLE_ALIGNMENT
	from docx.enum.text import WD_ALIGN_PARAGRAPH
	from docx.oxml import OxmlElement, parse_xml
	from docx.oxml.ns import nsdecls, qn
	from docx.shared import Cm, Pt, RGBColor
	return {
		"docx": docx,
		"WD_ORIENT": WD_ORIENT,
		"WD_TABLE_ALIGNMENT": WD_TABLE_ALIGNMENT,
		"WD_ALIGN_PARAGRAPH": WD_ALIGN_PARAGRAPH,
		"OxmlElement": OxmlElement,
		"parse_xml": parse_xml,
		"nsdecls": nsdecls,
		"qn": qn,
		"Cm": Cm,
		"Pt": Pt,
		"RGBColor": RGBColor,
	}


def _style_docx_cell(
	dx: dict[str, Any],
	cell: Any,
	bg_hex: str,
	compact: bool = False,
	left_accent_hex: str = "",
	top_accent_hex: str = "",
) -> None:
	tcPr = cell._tc.get_or_add_tcPr()
	if left_accent_hex or top_accent_hex:
		b_parts = []
		if top_accent_hex:
			b_parts.append(f'<w:top w:val="single" w:sz="18" w:space="0" w:color="{top_accent_hex}"/>')
		if left_accent_hex:
			b_parts.append(f'<w:left w:val="single" w:sz="18" w:space="0" w:color="{left_accent_hex}"/>')
		tcPr.append(dx["parse_xml"](f'<w:tcBorders {dx["nsdecls"]("w")}>{"".join(b_parts)}</w:tcBorders>'))
	shading = dx["parse_xml"](f'<w:shd {dx["nsdecls"]("w")} w:fill="{bg_hex}"/>')
	tcPr.append(shading)
	if compact:
		mar = dx["parse_xml"](
			f'<w:tcMar {dx["nsdecls"]("w")}>'
			'<w:top w:w="28" w:type="dxa"/><w:bottom w:w="28" w:type="dxa"/>'
			'<w:left w:w="70" w:type="dxa"/><w:right w:w="70" w:type="dxa"/>'
			'</w:tcMar>'
		)
		tcPr.append(mar)


def build_menu_a4_docx(
	connect_db_fn: Callable[[], sqlite3.Connection],
	*,
	year_month: str,
	scope: str = "monthly",
	week_index: int = 0,
	active_slots: list[str] | None = None,
	show_kcal: bool = True,
	show_carbs: bool = True,
	show_allergens: bool = True,
	include_weekends: bool = False,
	layout_mode: str = "standard",
	skip_empty_days: bool = True,
	signers: list[tuple[str, str]] | None = None,
	school_meta: dict[str, str] | None = None,
	color_tone: str | None = None,
	meal_page_mode: str = "combined",
	page_orientation: str = "auto",
	show_per_dish_nutrition: bool = False,
	show_daily_total_col: bool = False,
	selected_week_indices: list[int] | None = None,
	week_list_mode: str = "flat",
) -> bytes:
	"""Aylık, haftalık veya seçili çoklu haftaları düz liste, hafta hafta ayrılmış bloklar veya hafta başına ayrı A4 sayfası olarak Word (.docx) üretir."""
	dx = _ensure_docx_mod()
	docx = dx["docx"]
	Cm, Pt, RGBColor = dx["Cm"], dx["Pt"], dx["RGBColor"]

	ctx_p = _prepare_a4_menu_context(
		connect_db_fn,
		year_month=year_month,
		scope=scope,
		week_index=week_index,
		active_slots=active_slots,
		include_weekends=include_weekends,
		skip_empty_days=skip_empty_days,
		school_meta=school_meta,
		color_tone=color_tone,
		meal_page_mode=meal_page_mode,
		selected_week_indices=selected_week_indices,
		week_list_mode=week_list_mode,
	)
	yy, mm = ctx_p["yy"], ctx_p["mm"]
	meal_times = ctx_p["meal_times"]
	plans = ctx_p["plans"]
	page_groups = ctx_p["page_groups"]
	scope_label = ctx_p["scope_label"]
	meta = ctx_p["meta"]
	sched = ctx_p["sched"]
	eff_wknds = ctx_p["eff_wknds"]
	ramazan_mode = bool(ctx_p.get("ramazan_mode"))
	ramazan_times = ctx_p.get("ramazan_times") or {}
	eff_week_list_mode = ctx_p["week_list_mode"]
	slot_multi_page = bool(ctx_p.get("slot_multi_page"))

	inst_top = meta.get("institution_top_header") or "T.C. MİLLÎ EĞİTİM BAKANLIĞI"
	school_nm = _resolve_cafeteria_school_title(meta)
	custom_board_note = str(meta.get("cafeteria_board_note") or "").strip()

	is_compact = (layout_mode == "compact_one_page")
	is_grid = (layout_mode == "weekly_grid")
	max_slots_on_any_page = max(len(pg["slots"]) for pg in page_groups)
	single_week_each_page = (
		scope == "weekly"
		or eff_week_list_mode == "page_per_week"
		or (ctx_p["selected_week_indices"] is not None and len(ctx_p["selected_week_indices"]) == 1)
	)

	orient_req = str(page_orientation or meta.get("cafeteria_a4_orientation") or "auto").strip().lower()
	if orient_req in ("portrait", "landscape"):
		is_landscape = (orient_req == "landscape")
	else:
		is_landscape = is_grid or (max_slots_on_any_page >= 2 and not single_week_each_page)

	doc = docx.Document()
	sec = doc.sections[0]
	sec.orientation = dx["WD_ORIENT"].LANDSCAPE if is_landscape else dx["WD_ORIENT"].PORTRAIT
	sec.page_width = Cm(29.7 if is_landscape else 21.0)
	sec.page_height = Cm(21.0 if is_landscape else 29.7)
	sec.top_margin = Cm(0.65 if is_compact else 0.9)
	sec.bottom_margin = Cm(0.65 if is_compact else 0.9)
	sec.left_margin = Cm(0.85 if is_compact else 1.0)
	sec.right_margin = Cm(0.85 if is_compact else 1.0)

	logo_bytes = _decode_school_logo_bytes(meta)
	sig_list, sig_right_only = _normalize_signers_for_render(signers, meta)
	days_names_s = ctx_p["days_names_short"]
	multi_page = len(page_groups) > 1
	show_row_wk_badge = (eff_week_list_mode == "flat" and not single_week_each_page)

	def _make_borders_xml() -> Any:
		return dx["parse_xml"](
			f'<w:tblBorders {dx["nsdecls"]("w")}>'
			'<w:top w:val="single" w:sz="4" w:space="0" w:color="94A3B8"/>'
			'<w:left w:val="single" w:sz="4" w:space="0" w:color="94A3B8"/>'
			'<w:bottom w:val="single" w:sz="4" w:space="0" w:color="94A3B8"/>'
			'<w:right w:val="single" w:sz="4" w:space="0" w:color="94A3B8"/>'
			'<w:insideH w:val="single" w:sz="4" w:space="0" w:color="94A3B8"/>'
			'<w:insideV w:val="single" w:sz="4" w:space="0" w:color="94A3B8"/>'
			'</w:tblBorders>'
		)

	def _lock_row_split(row_obj: Any, *, is_header: bool = False) -> None:
		trPr = row_obj._tr.get_or_add_trPr()
		trPr.append(dx["parse_xml"](f'<w:cantSplit {dx["nsdecls"]("w")}/>'))
		if is_header:
			trPr.append(dx["parse_xml"](f'<w:tblHeader {dx["nsdecls"]("w")}/>'))

	def _render_hdr(tbl_obj: Any, headers: list[str]) -> None:
		tbl_obj._tbl.tblPr.append(_make_borders_xml())
		_lock_row_split(tbl_obj.rows[0], is_header=True)
		for ci, h_txt in enumerate(headers):
			c = tbl_obj.cell(0, ci)
			_style_docx_cell(dx, c, "0F766E", compact=is_compact)
			p = c.paragraphs[0]
			p.alignment = dx["WD_ALIGN_PARAGRAPH"].CENTER
			p.paragraph_format.space_after = Pt(0)
			rr = p.add_run(h_txt)
			rr.font.name = "Calibri"
			rr.font.size = Pt(8.0 if is_compact else 9.0)
			rr.bold = True
			rr.font.color.rgb = RGBColor(255, 255, 255)

	body_fsz = 7.3 if is_compact else (7.9 if max_slots_on_any_page >= 3 else 8.5)
	meta_fsz = 6.6 if is_compact else (7.0 if max_slots_on_any_page >= 3 else 7.6)

	def _append_docx_meal_runs(cp: Any, rec: dict[str, Any], *, trailing_nl: bool = False) -> None:
		parts = _extract_meal_display_parts(
			rec,
			show_kcal=show_kcal,
			show_carbs=show_carbs,
			show_allergens=show_allergens,
			show_per_dish_nutrition=show_per_dish_nutrition,
		)
		r_d = cp.add_run(parts["dishes_inline"])
		r_d.font.name = "Calibri"
		r_d.font.size = Pt(body_fsz)
		r_d.bold = True
		r_d.font.color.rgb = RGBColor(15, 23, 42)

		seg_runs: list[tuple[str, Any, bool]] = []
		if parts["has_kcal"]:
			seg_runs.append((f"Kalori: {parts['kv']:g} kcal", RGBColor(146, 64, 14), True))
		if parts["has_carbs"]:
			seg_runs.append((f"Karb.: {parts['cv']:g} g", RGBColor(30, 64, 175), True))
		if parts["show_allergens"]:
			if parts["als"]:
				seg_runs.append(("Alerjen: " + ", ".join(parts["als"]), RGBColor(153, 27, 27), True))
			else:
				seg_runs.append(("Alerjen: Yok", RGBColor(22, 101, 52), False))
		if parts["alt_note"]:
			seg_runs.append((f"İkame: {parts['alt_note']}", RGBColor(15, 118, 110), True))
		if seg_runs:
			cp.add_run("\n")
			for si_r, (txt_r, col_r, b_r) in enumerate(seg_runs):
				if si_r > 0:
					r_sep = cp.add_run("  |  ")
					r_sep.font.name = "Calibri"
					r_sep.font.size = Pt(meta_fsz)
					r_sep.font.color.rgb = RGBColor(71, 85, 105)
				rm = cp.add_run(txt_r)
				rm.font.name = "Calibri"
				rm.font.size = Pt(meta_fsz)
				rm.bold = b_r
				rm.font.color.rgb = col_r
		if trailing_nl:
			cp.add_run("\n")

	def _render_docx_grid_table(seq_days: list[dict[str, Any]], pg_slots: list[str], pg_styles: dict[str, dict[str, Any]]) -> None:
		wd_cols = sorted({int(d["weekday"]) for d in seq_days}) or [0, 1, 2, 3, 4]
		cols_hdr = [TR_WEEKDAYS_SHORT[wd] for wd in wd_cols]
		grid_weeks = _build_weekly_grid_rows(seq_days, eff_wknds or any(w >= 5 for w in wd_cols))
		tbl = doc.add_table(rows=max(1, len(grid_weeks)) + 1, cols=len(cols_hdr))
		tbl.alignment = dx["WD_TABLE_ALIGNMENT"].CENTER
		tbl.autofit = True
		_render_hdr(tbl, cols_hdr)
		for ri, wk_dict in enumerate(grid_weeks, start=1):
			_lock_row_split(tbl.rows[ri])
			for ci, wd in enumerate(wd_cols):
				cell = tbl.cell(ri, ci)
				cp = cell.paragraphs[0]
				cp.paragraph_format.space_after = Pt(0)
				d = wk_dict.get(wd)
				if not d:
					_style_docx_cell(dx, cell, "F8FAFC", compact=is_compact)
					cp.add_run("—").font.size = Pt(body_fsz)
					continue
				d_iso = d["date_iso"]
				st = pg_styles.get(d_iso, {})
				bg_w = st.get("bg_word", "FEF9C3")
				acc_w = st.get("accent_word", "CA8A04")
				fg_rgb = RGBColor(*st.get("date_fg_rgb", (15, 23, 42)))
				wk_num = st.get("week_num", 1)
				_style_docx_cell(dx, cell, bg_w, compact=is_compact, top_accent_hex=acc_w)
				rt_d = ramazan_times.get(d_iso) if ramazan_mode else None
				ram_g = f"\n🌙 Sahur: {rt_d['sahur']} · 🌅 İftar: {rt_d['iftar']}\n" if rt_d else "\n"
				wk_part_g = f" ({wk_num}. Hft)" if show_row_wk_badge else ""
				rd = cp.add_run(f"{d['day_num']:02d}.{mm:02d}.{yy}{wk_part_g}{ram_g}")
				rd.font.name = "Calibri"
				rd.font.size = Pt(body_fsz)
				rd.bold = True
				rd.font.color.rgb = fg_rgb
				active_recs = [(sl, plans.get((d_iso, sl))) for sl in pg_slots]
				for idx_sl, (sl, rec) in enumerate(active_recs):
					if rec and rec.get("dish_names"):
						if len(pg_slots) > 1:
							rs = cp.add_run(f"[{sl}]\n")
							rs.font.size = Pt(meta_fsz)
							rs.bold = True
							rs.font.color.rgb = fg_rgb
						_append_docx_meal_runs(cp, rec, trailing_nl=(idx_sl < len(active_recs) - 1))

	def _render_docx_list_table(seq_days: list[dict[str, Any]], pg_slots: list[str], pg_styles: dict[str, dict[str, Any]]) -> None:
		slot_hdrs = [
			f"{sl}\n({meal_times[sl]})" if meal_times.get(sl) else sl
			for sl in pg_slots
		]
		show_tot_col = show_daily_total_col and (show_kcal or show_carbs) and len(pg_slots) > 1
		cols_hdr = ["Tarih / Gün"] + slot_hdrs + (["Günlük Toplam"] if show_tot_col else [])
		tbl = doc.add_table(rows=len(seq_days) + 1, cols=len(cols_hdr))
		tbl.alignment = dx["WD_TABLE_ALIGNMENT"].CENTER
		tbl.autofit = False
		avail_page_cm = (29.7 if is_landscape else 21.0) - (1.7 if is_compact else 2.0)
		dt_col_cm = 2.55 if ramazan_mode else (1.95 if is_compact else 2.15)
		tot_col_cm = 2.05 if show_tot_col else 0.0
		meal_col_cm = max(2.2, (avail_page_cm - dt_col_cm - tot_col_cm) / max(1, len(pg_slots)))
		col_cm_list = [dt_col_cm] + [meal_col_cm] * len(pg_slots) + ([tot_col_cm] if show_tot_col else [])
		for ci_w, w_cm_v in enumerate(col_cm_list):
			tbl.columns[ci_w].width = Cm(w_cm_v)
		_render_hdr(tbl, cols_hdr)
		for ci_w, w_cm_v in enumerate(col_cm_list):
			tbl.cell(0, ci_w).width = Cm(w_cm_v)

		for ri, d in enumerate(seq_days, start=1):
			_lock_row_split(tbl.rows[ri])
			d_iso = d["date_iso"]
			st = pg_styles.get(d_iso, {})
			bg_w = st.get("bg_word", "FEF9C3")
			acc_w = st.get("accent_word", "CA8A04")
			fg_rgb = RGBColor(*st.get("date_fg_rgb", (15, 23, 42)))
			wk_num = st.get("week_num", 1)
			rt_d = ramazan_times.get(d_iso) if ramazan_mode else None

			c0 = tbl.cell(ri, 0)
			c0.width = Cm(dt_col_cm)
			_style_docx_cell(dx, c0, bg_w, compact=is_compact, left_accent_hex=acc_w)
			p0 = c0.paragraphs[0]
			p0.paragraph_format.space_after = Pt(0)
			ram_txt = (
				f"\n🌙 Sahur: {rt_d['sahur']} · 🌅 İftar: {rt_d['iftar']}"
				if (rt_d and is_compact)
				else (f"\n🌙 Sahur: {rt_d['sahur']}\n🌅 İftar: {rt_d['iftar']}" if rt_d else "")
			)
			wd_short_s = TR_WEEKDAYS_ABBR.get(int(d.get("weekday", 0)), d["weekday_name"][:3])
			wk_sfx_compact = f" ({wk_num}.H)" if show_row_wk_badge else ""
			wk_sfx_std = f" · {wk_num}.H" if show_row_wk_badge else ""
			dt_lbl = (
				f"{d['day_num']:02d}.{mm:02d} {wd_short_s}{wk_sfx_compact}"
				if is_compact
				else f"{d['day_num']:02d}.{mm:02d}.{yy}\n{d['weekday_name']}{wk_sfx_std}"
			) + ram_txt
			r0 = p0.add_run(dt_lbl)
			r0.font.name = "Calibri"
			r0.font.size = Pt(body_fsz)
			r0.bold = True
			r0.font.color.rgb = fg_rgb

			day_kcal = 0.0
			day_carbs = 0.0
			for si, sl in enumerate(pg_slots, start=1):
				cell = tbl.cell(ri, si)
				cell.width = Cm(meal_col_cm)
				_style_docx_cell(dx, cell, bg_w, compact=is_compact)
				cp = cell.paragraphs[0]
				cp.paragraph_format.space_after = Pt(0)
				rec = plans.get((d_iso, sl))
				if rec and rec.get("dish_names"):
					day_kcal += _safe_float(rec.get("total_kcal"), 0.0)
					day_carbs += _safe_float(rec.get("total_carbs_g"), 0.0)
					_append_docx_meal_runs(cp, rec, trailing_nl=False)
				else:
					r_e = cp.add_run("—")
					r_e.font.size = Pt(body_fsz)

			if show_tot_col:
				ct = tbl.cell(ri, len(pg_slots) + 1)
				ct.width = Cm(tot_col_cm)
				_style_docx_cell(dx, ct, bg_w, compact=is_compact)
				pt = ct.paragraphs[0]
				pt.alignment = dx["WD_ALIGN_PARAGRAPH"].CENTER
				pt.paragraph_format.space_after = Pt(0)
				tot_lines: list[str] = []
				if show_kcal and day_kcal > 0:
					tot_lines.append(f"{day_kcal:g} kcal")
				if show_carbs and (day_carbs > 0 or day_kcal > 0):
					tot_lines.append(f"Karb: {day_carbs:g} g")
				rt = pt.add_run("\n".join(tot_lines) if tot_lines else "—")
				rt.font.name = "Calibri"
				rt.font.size = Pt(body_fsz)
				rt.bold = True
				rt.font.color.rgb = fg_rgb

	for pg_idx, pg in enumerate(page_groups):
		if pg_idx > 0:
			doc.add_page_break()
		pg_slots = pg["slots"]
		pg_days = pg["days"]
		pg_cnt = pg["meal_count"]
		wk_sub_lbl = str(pg.get("week_sub_label") or "").strip()
		pg_start_wk = int(pg.get("week_idx", ctx_p["start_wk_for_styles"]))
		pg_styles, _ = _build_week_day_style_map(
			pg_days,
			start_week_idx=pg_start_wk,
			color_tone=ctx_p["eff_tone"],
		)
		for d_pg in pg_days:
			d_iso_pg = d_pg["date_iso"]
			if d_iso_pg in ctx_p["day_styles"]:
				pg_styles[d_iso_pg] = ctx_p["day_styles"][d_iso_pg]

		if wk_sub_lbl:
			slots_part = f" · {' & '.join(pg_slots)}" if slot_multi_page else ""
			pg_title = f"{ctx_p['month_title']} Yemek Menüsü — {wk_sub_lbl}{slots_part} ({pg_cnt} Öğün)"
			pg_slot_times = [f"{sl}: {meal_times.get(sl, '')}" if meal_times.get(sl) else sl for sl in pg_slots]
			pg_sched = f"Haftalık Hizmet: {sched['days_per_week']} Gün ({days_names_s}) · Sayfa ({pg_idx + 1}/{len(page_groups)}) · " + " | ".join(pg_slot_times)
			if ramazan_mode:
				pg_sched += f" · 🌙 Ramazan Modu ({ctx_p['ramazan_province']} İftar & Sahur Saatleri)"
		elif multi_page:
			slots_title_str = " & ".join(pg_slots)
			rng_part = f"{ctx_p['range_txt']} · " if ctx_p["range_txt"] else ""
			pg_title = f"{ctx_p['base_scope_prefix']} — {slots_title_str} ({rng_part}{pg_cnt} Öğün)"
			pg_slot_times = [f"{sl}: {meal_times.get(sl, '')}" if meal_times.get(sl) else sl for sl in pg_slots]
			pg_sched = f"Haftalık Hizmet: {sched['days_per_week']} Gün ({days_names_s}) · Öğün ({pg_idx + 1}/{len(page_groups)}): " + " | ".join(pg_slot_times)
			if ramazan_mode:
				pg_sched += f" · 🌙 Ramazan Modu ({ctx_p['ramazan_province']} İftar & Sahur Saatleri)"
		else:
			pg_title = scope_label
			pg_sched = ctx_p["schedule_line"]

		if logo_bytes:
			try:
				p_lg = doc.add_paragraph()
				p_lg.alignment = dx["WD_ALIGN_PARAGRAPH"].CENTER
				p_lg.paragraph_format.space_before = Pt(0)
				p_lg.paragraph_format.space_after = Pt(2)
				p_lg.add_run().add_picture(io.BytesIO(logo_bytes), height=Cm(1.3))
			except Exception:
				pass

		for txt_line, fsz, bold_f, rgb_c in [
			(inst_top, 8.5 if is_compact else 9.5, False, RGBColor(100, 116, 139)),
			(school_nm.upper(), 11.0 if is_compact else 12.5, True, RGBColor(15, 118, 110)),
			(pg_title, 10.0 if is_compact else 11.0, True, RGBColor(30, 41, 59)),
			(pg_sched, 7.8 if is_compact else 8.5, False, RGBColor(71, 85, 105)),
		]:
			p = doc.add_paragraph()
			p.alignment = dx["WD_ALIGN_PARAGRAPH"].CENTER
			p.paragraph_format.space_before = Pt(0)
			p.paragraph_format.space_after = Pt(1.5 if is_compact else 2)
			p.paragraph_format.keep_with_next = True
			r = p.add_run(txt_line)
			r.font.name = "Calibri"
			r.font.size = Pt(fsz)
			r.bold = bold_f
			r.font.color.rgb = rgb_c

		if not pg_days:
			p_emp = doc.add_paragraph()
			p_emp.alignment = dx["WD_ALIGN_PARAGRAPH"].CENTER
			r_emp = p_emp.add_run("Bu dönem için henüz öğün girilmiş gün bulunmamaktadır.")
			r_emp.font.size = Pt(9.5)
			r_emp.font.color.rgb = RGBColor(100, 116, 139)
		elif eff_week_list_mode == "grouped_weeks":
			wk_blocks = _group_days_into_week_blocks(pg_days, pg_styles, plans, pg_slots, yy, mm)
			for idx_wb, wb in enumerate(wk_blocks):
				p_wh = doc.add_paragraph()
				p_wh.paragraph_format.space_before = Pt(2 if idx_wb == 0 else (5 if is_compact else 7))
				p_wh.paragraph_format.space_after = Pt(1.5)
				p_wh.paragraph_format.keep_with_next = True
				r_wh = p_wh.add_run(f"▪ {wb['header_title']}  ·  {len(wb['days'])} Gün · {wb['meal_count']} Öğün")
				r_wh.font.name = "Calibri"
				r_wh.font.size = Pt(8.5 if is_compact else 9.5)
				r_wh.bold = True
				r_wh.font.color.rgb = RGBColor(*wb["date_fg_rgb"])
				if is_grid:
					_render_docx_grid_table(wb["days"], pg_slots, pg_styles)
				else:
					_render_docx_list_table(wb["days"], pg_slots, pg_styles)
		elif is_grid:
			_render_docx_grid_table(pg_days, pg_slots, pg_styles)
		else:
			_render_docx_list_table(pg_days, pg_slots, pg_styles)

		if custom_board_note:
			p_note = doc.add_paragraph()
			p_note.paragraph_format.space_before = Pt(4)
			p_note.paragraph_format.space_after = Pt(2)
			p_note.paragraph_format.keep_with_next = True
			rn = p_note.add_run(custom_board_note)
			rn.font.size = Pt(7.5 if is_compact else 8.5)
			rn.font.color.rgb = RGBColor(71, 85, 105)

		if sig_list:
			p_sp = doc.add_paragraph()
			p_sp.paragraph_format.space_before = Pt(4 if is_compact else 8)
			p_sp.paragraph_format.space_after = Pt(0)
			p_sp.paragraph_format.keep_with_next = True
			sig_tbl = doc.add_table(rows=1, cols=2 if sig_right_only else len(sig_list))
			sig_tbl.alignment = dx["WD_TABLE_ALIGNMENT"].CENTER
			_lock_row_split(sig_tbl.rows[0])
			render_pairs = [("", ""), sig_list[0]] if sig_right_only else sig_list
			for idx, (role_lbl, p_name) in enumerate(render_pairs):
				if not (role_lbl or p_name):
					continue
				sc = sig_tbl.cell(0, idx)
				sp = sc.paragraphs[0]
				sp.alignment = dx["WD_ALIGN_PARAGRAPH"].CENTER
				sr1 = sp.add_run(f"{role_lbl}\n")
				sr1.font.name = "Calibri"
				sr1.font.size = Pt(8.5 if is_compact else 9.5)
				sr1.bold = True
				clean_p_name = str(p_name or "").strip()
				sr2 = sp.add_run(f"{clean_p_name if clean_p_name else ' '}\n\nİmza / Tarih")
				sr2.font.name = "Calibri"
				sr2.font.size = Pt(8.0 if is_compact else 8.5)
				sr2.font.color.rgb = RGBColor(71, 85, 105)

	buf = io.BytesIO()
	doc.save(buf)
	return buf.getvalue()


_A4_PIL_FONT_CACHE: dict[tuple[int, bool], Any] = {}


def _load_a4_pil_font(size_px: int, bold: bool = False) -> Any:
	"""A4 JPG çıktısı için Türkçe karakter destekli sistem TrueType yazı tipini önbellekli yükler."""
	from PIL import ImageFont

	key = (max(8, int(size_px)), bool(bold))
	if key in _A4_PIL_FONT_CACHE:
		return _A4_PIL_FONT_CACHE[key]

	if bold:
		candidates = [
			"/System/Library/Fonts/Supplemental/Arial Bold.ttf",
			"/System/Library/Fonts/Supplemental/Tahoma Bold.ttf",
			"/System/Library/Fonts/Supplemental/Verdana Bold.ttf",
			"C:/Windows/Fonts/segoeuib.ttf",
			"C:/Windows/Fonts/arialbd.ttf",
			"C:/Windows/Fonts/calibrib.ttf",
			"C:/Windows/Fonts/tahomabd.ttf",
			"/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf",
			"/usr/share/fonts/truetype/liberation/LiberationSans-Bold.ttf",
		]
	else:
		candidates = [
			"/System/Library/Fonts/Supplemental/Arial.ttf",
			"/System/Library/Fonts/Supplemental/Tahoma.ttf",
			"/System/Library/Fonts/Supplemental/Verdana.ttf",
			"/Library/Fonts/Arial.ttf",
			"C:/Windows/Fonts/segoeui.ttf",
			"C:/Windows/Fonts/arial.ttf",
			"C:/Windows/Fonts/calibri.ttf",
			"C:/Windows/Fonts/tahoma.ttf",
			"/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
			"/usr/share/fonts/truetype/liberation/LiberationSans-Regular.ttf",
		]

	font_obj = None
	for fp in candidates:
		try:
			if Path(fp).is_file():
				font_obj = ImageFont.truetype(fp, key[0])
				break
		except Exception:
			continue
	if font_obj is None:
		font_obj = ImageFont.load_default()
	_A4_PIL_FONT_CACHE[key] = font_obj
	return font_obj


def _clean_pil_text(raw: Any) -> str:
	"""Standart TTF yazı tiplerinde kutu (□) olarak görünebilecek renkli emojileri temizler, Türkçe karakterleri korur."""
	s = str(raw or "").replace("\ufe0f", "").replace("\u200d", "")
	cleaned = "".join(ch for ch in s if ord(ch) <= 0xFFFF and ch not in ("\r",))
	return re.sub(r" {2,}", " ", cleaned).strip()


def _pil_text_size(draw: Any, text: str, font: Any) -> tuple[int, int]:
	if not text:
		return (0, 0)
	try:
		b = draw.textbbox((0, 0), text, font=font)
		return (max(0, int(b[2] - b[0])), max(0, int(b[3] - b[1])))
	except Exception:
		return (len(text) * 8, 16)


def _wrap_pil_lines(draw: Any, text: str, font: Any, max_width: int) -> list[str]:
	"""Metni verilen piksel genişliğine sığacak şekilde kelime ve satır sonlarına göre böler."""
	max_w = max(32, int(max_width))
	out_lines: list[str] = []
	for raw_para in str(text or "").split("\n"):
		para = _clean_pil_text(raw_para)
		if not para:
			continue
		words = para.split(" ")
		cur = ""
		for w in words:
			if not w:
				continue
			cand = f"{cur} {w}".strip() if cur else w
			cw, _ = _pil_text_size(draw, cand, font)
			if cw <= max_w:
				cur = cand
			else:
				if cur:
					out_lines.append(cur)
				ww, _ = _pil_text_size(draw, w, font)
				if ww <= max_w:
					cur = w
				else:
					chunk = ""
					for ch in w:
						if _pil_text_size(draw, chunk + ch, font)[0] <= max_w or not chunk:
							chunk += ch
						else:
							out_lines.append(chunk)
							chunk = ch
					cur = chunk
		if cur:
			out_lines.append(cur)
	return out_lines or [""]


def _render_menu_a4_pil_pages(
	connect_db_fn: Callable[[], sqlite3.Connection],
	*,
	year_month: str,
	scope: str = "monthly",
	week_index: int = 0,
	active_slots: list[str] | None = None,
	show_kcal: bool = True,
	show_carbs: bool = True,
	show_allergens: bool = True,
	include_weekends: bool = False,
	layout_mode: str = "standard",
	skip_empty_days: bool = True,
	signers: list[tuple[str, str]] | None = None,
	school_meta: dict[str, str] | None = None,
	color_tone: str | None = None,
	meal_page_mode: str = "combined",
	page_orientation: str = "auto",
	show_per_dish_nutrition: bool = False,
	show_daily_total_col: bool = False,
	selected_week_indices: list[int] | None = None,
	week_list_mode: str = "flat",
	paginate_for_a4: bool = False,
) -> tuple[list[Any], int]:
	"""A4 Menü sayfalarını yüksek çözünürlüklü PIL.Image listesi olarak üretir (JPG ve doğrudan A4 PDF için ortak motor)."""
	from PIL import Image, ImageDraw

	ctx_p = _prepare_a4_menu_context(
		connect_db_fn,
		year_month=year_month,
		scope=scope,
		week_index=week_index,
		active_slots=active_slots,
		include_weekends=include_weekends,
		skip_empty_days=skip_empty_days,
		school_meta=school_meta,
		color_tone=color_tone,
		meal_page_mode=meal_page_mode,
		selected_week_indices=selected_week_indices,
		week_list_mode=week_list_mode,
	)
	yy, mm = ctx_p["yy"], ctx_p["mm"]
	meal_times = ctx_p["meal_times"]
	plans = ctx_p["plans"]
	page_groups = ctx_p["page_groups"]
	scope_label = ctx_p["scope_label"]
	meta = ctx_p["meta"]
	sched = ctx_p["sched"]
	eff_wknds = ctx_p["eff_wknds"]
	ramazan_mode = bool(ctx_p.get("ramazan_mode"))
	ramazan_times = ctx_p.get("ramazan_times") or {}
	eff_week_list_mode = ctx_p["week_list_mode"]
	slot_multi_page = bool(ctx_p.get("slot_multi_page"))

	inst_top = _clean_pil_text(meta.get("institution_top_header") or "T.C. MİLLÎ EĞİTİM BAKANLIĞI")
	school_nm = _clean_pil_text(_resolve_cafeteria_school_title(meta))
	custom_board_note = _clean_pil_text(meta.get("cafeteria_board_note") or "")
	footer_note = (
		custom_board_note
		or "* Gıda alerjisi veya özel beslenme gereksinimi (Çölyak, Tip 1 Diyabet vb.) bulunan öğrencilerimiz için okul reviri ile koordineli alternatif sunum uygulanmaktadır."
	)
	logo_bytes = _decode_school_logo_bytes(meta)
	logo_pil = None
	if logo_bytes:
		try:
			lg = Image.open(io.BytesIO(logo_bytes)).convert("RGBA")
			lg.thumbnail((150, 74), Image.Resampling.LANCZOS)
			logo_pil = lg
		except Exception:
			logo_pil = None

	sig_list, sig_right_only = _normalize_signers_for_render(signers, meta)

	is_compact = (layout_mode == "compact_one_page")
	is_grid = (layout_mode == "weekly_grid")
	max_slots_on_any_page = max(len(pg["slots"]) for pg in page_groups)
	dense_cols = (not is_grid) and max_slots_on_any_page >= 3
	single_week_each_page = (
		scope == "weekly"
		or eff_week_list_mode == "page_per_week"
		or (ctx_p["selected_week_indices"] is not None and len(ctx_p["selected_week_indices"]) == 1)
	)

	orient_req = str(page_orientation or meta.get("cafeteria_a4_orientation") or "auto").strip().lower()
	if orient_req in ("portrait", "landscape"):
		is_landscape = (orient_req == "landscape")
	else:
		is_landscape = is_grid or (max_slots_on_any_page >= 2 and not single_week_each_page)

	sheet_w = 1754 if is_landscape else 1240
	min_sheet_h = 1240 if is_landscape else 1754
	pad_x = 46 if is_compact else 64
	pad_y = 36 if is_compact else 50
	inner_w = sheet_w - 2 * pad_x
	show_row_wk_badge = (eff_week_list_mode == "flat" and not single_week_each_page)

	f_inst = _load_a4_pil_font(15 if is_compact else 16, bold=False)
	f_school = _load_a4_pil_font(22 if is_compact else 24, bold=True)
	f_title = _load_a4_pil_font(18 if is_compact else 20, bold=True)
	f_sched = _load_a4_pil_font(13 if is_compact else 14, bold=False)
	f_wk_hdr = _load_a4_pil_font(15 if is_compact else 17, bold=True)
	f_wk_sub = _load_a4_pil_font(13 if is_compact else 14, bold=True)
	f_th = _load_a4_pil_font(14 if (is_compact or dense_cols) else 16, bold=True)
	f_th_sub = _load_a4_pil_font(12 if (is_compact or dense_cols) else 13, bold=False)
	f_dt = _load_a4_pil_font(13 if is_compact else 15, bold=True)
	f_dt_sub = _load_a4_pil_font(12 if is_compact else 13, bold=False)
	f_wk_tag = _load_a4_pil_font(11 if is_compact else 12, bold=True)
	f_dish = _load_a4_pil_font(13 if (is_compact or dense_cols) else 15, bold=True)
	f_pill = _load_a4_pil_font(11 if (is_compact or dense_cols) else 12, bold=True)
	f_note = _load_a4_pil_font(12 if is_compact else 13, bold=False)
	f_sig_r = _load_a4_pil_font(14 if is_compact else 15, bold=True)
	f_sig_n = _load_a4_pil_font(14 if is_compact else 15, bold=True)
	f_sig_l = _load_a4_pil_font(12 if is_compact else 13, bold=False)

	cell_px = 8 if is_compact else 10
	cell_py = 5 if is_compact else 7
	line_gap = 3 if is_compact else 4
	pill_h = 18 if (is_compact or dense_cols) else 20

	scratch = Image.new("RGB", (64, 64), (255, 255, 255))
	s_draw = ImageDraw.Draw(scratch)

	def _build_meal_pills(rec: dict[str, Any]) -> tuple[str, list[dict[str, Any]]]:
		parts = _extract_meal_display_parts(
			rec,
			show_kcal=show_kcal,
			show_carbs=show_carbs,
			show_allergens=show_allergens,
			show_per_dish_nutrition=show_per_dish_nutrition,
		)
		pills: list[dict[str, Any]] = []
		if parts["has_kcal"]:
			pills.append({"text": f"{parts['kv']:g} kcal", "fg": (154, 52, 18), "bg": (255, 247, 237), "bd": (253, 186, 116)})
		if parts["has_carbs"]:
			pills.append({"text": f"{parts['cv']:g} g Karb.", "fg": (30, 64, 175), "bg": (239, 246, 255), "bd": (147, 197, 253)})
		if parts["show_allergens"]:
			if parts["als"]:
				al_clean = " · ".join(_clean_pil_text(a) for a in parts["als"])
				pills.append({"text": al_clean, "fg": (153, 27, 27), "bg": (254, 242, 242), "bd": (252, 165, 165)})
			else:
				pills.append({"text": "Alerjen: Yok", "fg": (100, 116, 139), "bg": (248, 250, 252), "bd": (226, 232, 240)})
		if parts["alt_note"]:
			pills.append({"text": f"İkame: {_clean_pil_text(parts['alt_note'])}", "fg": (15, 118, 110), "bg": (240, 253, 250), "bd": (94, 234, 212)})
		return _clean_pil_text(parts["dishes_inline"]), pills

	def _layout_pills(pills: list[dict[str, Any]], avail_w: int) -> tuple[list[list[dict[str, Any]]], int]:
		if not pills:
			return [], 0
		rows_p: list[list[dict[str, Any]]] = []
		cur_r: list[dict[str, Any]] = []
		cur_w = 0
		for p in pills:
			txt = p["text"]
			tw, _ = _pil_text_size(s_draw, txt, f_pill)
			pw = min(avail_w, tw + 12)
			item = {**p, "w": pw}
			if cur_r and cur_w + 4 + pw > avail_w:
				rows_p.append(cur_r)
				cur_r = [item]
				cur_w = pw
			else:
				cur_w = (cur_w + 4 + pw) if cur_r else pw
				cur_r.append(item)
		if cur_r:
			rows_p.append(cur_r)
		tot_h = 5 + len(rows_p) * pill_h + max(0, len(rows_p) - 1) * 3
		return rows_p, tot_h

	def _draw_meal_box(draw_obj: Any, x0: int, y0: int, col_w: int, dish_lines: list[str], pill_rows: list[list[dict[str, Any]]]) -> int:
		cy = y0
		dish_line_h = _pil_text_size(draw_obj, "Ay", f_dish)[1] + line_gap
		for dl in dish_lines:
			draw_obj.text((x0, cy), dl, font=f_dish, fill=(15, 23, 42))
			cy += dish_line_h
		if pill_rows:
			cy += 2
			for sx in range(x0, x0 + col_w - 2, 8):
				draw_obj.line([(sx, cy), (min(x0 + col_w - 2, sx + 4), cy)], fill=(195, 205, 218), width=1)
			cy += 4
			for pr in pill_rows:
				px = x0
				for p_it in pr:
					pw = p_it["w"]
					draw_obj.rounded_rectangle([px, cy, px + pw, cy + pill_h], radius=4, fill=p_it["bg"], outline=p_it["bd"], width=1)
					txt_fit = p_it["text"]
					while len(txt_fit) > 4 and _pil_text_size(draw_obj, txt_fit, f_pill)[0] > pw - 8:
						txt_fit = txt_fit[:-2] + "…"
					_, th_p = _pil_text_size(draw_obj, txt_fit, f_pill)
					draw_obj.text((px + 5, cy + max(1, (pill_h - th_p) // 2 - 1)), txt_fit, font=f_pill, fill=p_it["fg"])
					px += pw + 4
				cy += pill_h + 3
		return cy

	days_names_s = ctx_p["days_names_short"]
	multi_page = len(page_groups) > 1
	sheet_images: list[Any] = []

	for pg_idx, pg in enumerate(page_groups):
		pg_slots = pg["slots"]
		pg_days = pg["days"]
		pg_cnt = pg["meal_count"]
		wk_sub_lbl = _clean_pil_text(pg.get("week_sub_label") or "")
		pg_start_wk = int(pg.get("week_idx", ctx_p["start_wk_for_styles"]))
		pg_styles, _ = _build_week_day_style_map(
			pg_days,
			start_week_idx=pg_start_wk,
			color_tone=ctx_p["eff_tone"],
		)
		for d_pg in pg_days:
			d_iso_pg = d_pg["date_iso"]
			if d_iso_pg in ctx_p["day_styles"]:
				pg_styles[d_iso_pg] = ctx_p["day_styles"][d_iso_pg]
		if wk_sub_lbl:
			slots_part = f" · {' & '.join(pg_slots)}" if slot_multi_page else ""
			pg_title = _clean_pil_text(f"{ctx_p['month_title']} Yemek Menüsü — {wk_sub_lbl}{slots_part} ({pg_cnt} Öğün)")
			pg_slot_times = [f"{sl}: {meal_times.get(sl, '')}" if meal_times.get(sl) else sl for sl in pg_slots]
			pg_sched = f"Haftalık Hizmet: {sched['days_per_week']} Gün ({days_names_s}) · Sayfa ({pg_idx + 1}/{len(page_groups)}) · " + " | ".join(pg_slot_times)
			if ramazan_mode:
				pg_sched += f" · Ramazan Modu ({ctx_p['ramazan_province']} İftar & Sahur Saatleri)"
		elif multi_page:
			slots_title_str = " & ".join(pg_slots)
			rng_part = f"{ctx_p['range_txt']} · " if ctx_p["range_txt"] else ""
			pg_title = _clean_pil_text(f"{ctx_p['base_scope_prefix']} — {slots_title_str} ({rng_part}{pg_cnt} Öğün)")
			pg_slot_times = [f"{sl}: {meal_times.get(sl, '')}" if meal_times.get(sl) else sl for sl in pg_slots]
			pg_sched = f"Haftalık Hizmet: {sched['days_per_week']} Gün ({days_names_s}) · Öğün ({pg_idx + 1}/{len(page_groups)}): " + " | ".join(pg_slot_times)
			if ramazan_mode:
				pg_sched += f" · Ramazan Modu ({ctx_p['ramazan_province']} İftar & Sahur Saatleri)"
		else:
			pg_title = _clean_pil_text(scope_label)
			pg_sched = _clean_pil_text(ctx_p["schedule_line"])

		# Önce içerik yüksekliğini hesaplamak için çizim planı oluştur
		antet_h = (logo_pil.height + 8 if logo_pil else 0) + 98

		def _measure_and_draw_table(target_draw: Any | None, start_y: int, seq_days: list[dict[str, Any]], grid_mode: bool) -> int:
			cur_y = start_y
			dish_lh = _pil_text_size(s_draw, "Ay", f_dish)[1] + line_gap
			dt_lh = _pil_text_size(s_draw, "Ay", f_dt)[1] + 3
			dts_lh = _pil_text_size(s_draw, "Ay", f_dt_sub)[1] + 2

			if not seq_days:
				hdr_h = 38
				emp_h = 52
				if target_draw is not None:
					target_draw.rectangle([pad_x, cur_y, pad_x + inner_w, cur_y + hdr_h], fill=(15, 118, 110), outline=(148, 163, 184), width=1)
					ht_w, ht_h = _pil_text_size(target_draw, "Menü Tablosu", f_th)
					target_draw.text((pad_x + (inner_w - ht_w) // 2, cur_y + (hdr_h - ht_h) // 2), "Menü Tablosu", font=f_th, fill=(255, 255, 255))
					target_draw.rectangle([pad_x, cur_y + hdr_h, pad_x + inner_w, cur_y + hdr_h + emp_h], fill=(248, 250, 252), outline=(148, 163, 184), width=1)
					msg = "Bu dönem için öğün girilmiş gün bulunamadı."
					mw, mh = _pil_text_size(target_draw, msg, f_note)
					target_draw.text((pad_x + (inner_w - mw) // 2, cur_y + hdr_h + (emp_h - mh) // 2), msg, font=f_note, fill=(100, 116, 139))
				return cur_y + hdr_h + emp_h

			if grid_mode:
				wd_cols = sorted({int(d["weekday"]) for d in seq_days}) or [0, 1, 2, 3, 4]
				n_cols = len(wd_cols)
				col_widths = [inner_w // n_cols] * n_cols
				col_widths[-1] = inner_w - sum(col_widths[:-1])
				hdr_h = 36
				if target_draw is not None:
					cx = pad_x
					for ci, wd in enumerate(wd_cols):
						cw = col_widths[ci]
						target_draw.rectangle([cx, cur_y, cx + cw, cur_y + hdr_h], fill=(15, 118, 110), outline=(148, 163, 184), width=1)
						lbl = TR_WEEKDAYS_SHORT[wd]
						lw, lh = _pil_text_size(target_draw, lbl, f_th)
						target_draw.text((cx + (cw - lw) // 2, cur_y + (hdr_h - lh) // 2), lbl, font=f_th, fill=(255, 255, 255))
						cx += cw
				cur_y += hdr_h

				grid_weeks = _build_weekly_grid_rows(seq_days, eff_wknds or any(w >= 5 for w in wd_cols))
				sl_lh = _pil_text_size(s_draw, "Ay", f_dt_sub)[1] + 3
				for wk_dict in grid_weeks:
					cell_layouts: list[dict[str, Any] | None] = []
					row_h = 62
					for ci, wd in enumerate(wd_cols):
						cw = col_widths[ci]
						avail_w = max(40, cw - 2 * cell_px)
						d = wk_dict.get(wd)
						if not d:
							cell_layouts.append(None)
							continue
						d_iso = d["date_iso"]
						st = pg_styles.get(d_iso, {})
						rt_d = ramazan_times.get(d_iso) if ramazan_mode else None
						ram_txt = f"Sahur: {rt_d['sahur']} · İftar: {rt_d['iftar']}" if rt_d else ""
						ram_lines = _wrap_pil_lines(s_draw, ram_txt, f_dt_sub, avail_w) if ram_txt else []
						ch = cell_py * 2 + dt_lh + 6 + (len(ram_lines) * dts_lh if ram_lines else 0)
						slot_blocks = []
						for sl in pg_slots:
							rec = plans.get((d_iso, sl))
							if rec and rec.get("dish_names"):
								sl_hdr = f"{sl}" if len(pg_slots) > 1 else ""
								d_str, pills = _build_meal_pills(rec)
								d_lines = _wrap_pil_lines(s_draw, d_str, f_dish, avail_w)
								p_rows, p_h = _layout_pills(pills, avail_w)
								bh = (sl_lh if sl_hdr else 0) + len(d_lines) * dish_lh + p_h + 5
								slot_blocks.append({"hdr": sl_hdr, "d_lines": d_lines, "p_rows": p_rows, "empty": False})
								ch += bh
							else:
								slot_blocks.append({"empty": True})
								ch += dish_lh + 4
						row_h = max(row_h, ch)
						cell_layouts.append({
							"d": d,
							"st": st,
							"ram_lines": ram_lines,
							"slot_blocks": slot_blocks,
						})

					if target_draw is not None:
						cx = pad_x
						for ci, cl in enumerate(cell_layouts):
							cw = col_widths[ci]
							avail_w = max(40, cw - 2 * cell_px)
							if cl is None:
								target_draw.rectangle([cx, cur_y, cx + cw, cur_y + row_h], fill=(248, 250, 252), outline=(148, 163, 184), width=1)
								ew, eh = _pil_text_size(target_draw, "—", f_dish)
								target_draw.text((cx + (cw - ew) // 2, cur_y + (row_h - eh) // 2), "—", font=f_dish, fill=(148, 163, 184))
							else:
								d = cl["d"]
								st = cl["st"]
								bg_rgb = _hex_to_rgb_tuple(st.get("bg_hex", "#FEF9C3"))
								acc_rgb = _hex_to_rgb_tuple(st.get("accent_hex", "#CA8A04"))
								fg_rgb = st.get("date_fg_rgb", (15, 23, 42))
								wk_num = st.get("week_num", 1)
								target_draw.rectangle([cx, cur_y, cx + cw, cur_y + row_h], fill=bg_rgb, outline=(148, 163, 184), width=1)
								target_draw.rectangle([cx + 1, cur_y + 1, cx + cw - 1, cur_y + 4], fill=acc_rgb)
								ty = cur_y + cell_py + 2
								dt_s = f"{d['day_num']:02d}.{mm:02d}.{yy}" + (f" ({wk_num}. Hft)" if show_row_wk_badge else "")
								target_draw.text((cx + cell_px, ty), dt_s, font=f_dt, fill=fg_rgb)
								ty += dt_lh
								for rl in cl["ram_lines"]:
									target_draw.text((cx + cell_px, ty), rl, font=f_dt_sub, fill=(15, 118, 110))
									ty += dts_lh
								target_draw.line([(cx + cell_px, ty + 1), (cx + cw - cell_px, ty + 1)], fill=acc_rgb, width=1)
								ty += 5
								for sb in cl["slot_blocks"]:
									if sb.get("empty"):
										target_draw.text((cx + cell_px, ty), "—", font=f_dish, fill=(100, 116, 139))
										ty += dish_lh + 4
									else:
										if sb["hdr"]:
											target_draw.text((cx + cell_px, ty), _clean_pil_text(sb["hdr"]), font=f_dt_sub, fill=(15, 118, 110))
											ty += sl_lh
										ty = _draw_meal_box(target_draw, cx + cell_px, ty, avail_w, sb["d_lines"], sb["p_rows"]) + 4
							cx += cw
					cur_y += row_h
				return cur_y

			# Liste modu (standard / compact_one_page)
			show_tot_col = show_daily_total_col and (show_kcal or show_carbs) and len(pg_slots) > 1
			dt_col_w = 138 if ramazan_mode else (98 if is_compact else 110)
			tot_col_w = 112 if show_tot_col else 0
			rem_w = max(120, inner_w - dt_col_w - tot_col_w)
			slot_ws = [rem_w // max(1, len(pg_slots))] * len(pg_slots)
			if slot_ws:
				slot_ws[-1] = rem_w - sum(slot_ws[:-1])
			col_widths = [dt_col_w] + slot_ws + ([tot_col_w] if show_tot_col else [])

			has_any_slot_time = any(bool(meal_times.get(sl)) for sl in pg_slots)
			hdr_h = 46 if has_any_slot_time else 36
			if target_draw is not None:
				cx = pad_x
				hdr_items = [("Tarih / Gün", "")] + [(sl, str(meal_times.get(sl) or "")) for sl in pg_slots] + ([("Günlük Toplam", "")] if show_tot_col else [])
				for ci, (h_main, h_sub) in enumerate(hdr_items):
					cw = col_widths[ci]
					target_draw.rectangle([cx, cur_y, cx + cw, cur_y + hdr_h], fill=(15, 118, 110), outline=(148, 163, 184), width=1)
					hm_c = _clean_pil_text(h_main)
					mw, mh = _pil_text_size(target_draw, hm_c, f_th)
					if h_sub:
						hs_c = _clean_pil_text(h_sub)
						sw, sh = _pil_text_size(target_draw, hs_c, f_th_sub)
						tot_th = mh + 2 + sh
						hy = cur_y + max(3, (hdr_h - tot_th) // 2)
						target_draw.text((cx + (cw - mw) // 2, hy), hm_c, font=f_th, fill=(255, 255, 255))
						target_draw.text((cx + (cw - sw) // 2, hy + mh + 2), hs_c, font=f_th_sub, fill=(226, 232, 240))
					else:
						target_draw.text((cx + (cw - mw) // 2, cur_y + (hdr_h - mh) // 2), hm_c, font=f_th, fill=(255, 255, 255))
					cx += cw
			cur_y += hdr_h

			for d in seq_days:
				d_iso = d["date_iso"]
				st = pg_styles.get(d_iso, {})
				bg_rgb = _hex_to_rgb_tuple(st.get("bg_hex", "#FEF9C3"))
				acc_rgb = _hex_to_rgb_tuple(st.get("accent_hex", "#CA8A04"))
				fg_rgb = st.get("date_fg_rgb", (15, 23, 42))
				wk_num = st.get("week_num", 1)
				rt_d = ramazan_times.get(d_iso) if ramazan_mode else None
				ram_lines: list[str] = []
				if rt_d:
					if is_compact:
						ram_lines = _wrap_pil_lines(s_draw, f"Sahur: {rt_d['sahur']} · İftar: {rt_d['iftar']}", f_dt_sub, dt_col_w - 2 * cell_px - 4)
					else:
						ram_lines = [f"Sahur: {rt_d['sahur']}", f"İftar: {rt_d['iftar']}"]

				dt_h = cell_py * 2 + dt_lh + dts_lh + (len(ram_lines) * dts_lh + 4 if ram_lines else 0)
				slot_layouts = []
				day_kcal = 0.0
				day_carbs = 0.0
				row_h = max(38 if is_compact else 46, dt_h)

				for si, sl in enumerate(pg_slots):
					sw = slot_ws[si]
					avail_sw = max(44, sw - 2 * cell_px)
					rec = plans.get((d_iso, sl))
					if rec and rec.get("dish_names"):
						day_kcal += _safe_float(rec.get("total_kcal"), 0.0)
						day_carbs += _safe_float(rec.get("total_carbs_g"), 0.0)
						d_str, pills = _build_meal_pills(rec)
						d_lines = _wrap_pil_lines(s_draw, d_str, f_dish, avail_sw)
						p_rows, p_h = _layout_pills(pills, avail_sw)
						sh = cell_py * 2 + len(d_lines) * dish_lh + p_h
						row_h = max(row_h, sh)
						slot_layouts.append({"empty": False, "d_lines": d_lines, "p_rows": p_rows, "avail_w": avail_sw})
					else:
						slot_layouts.append({"empty": True, "avail_w": avail_sw})

				if target_draw is not None:
					# Tarih sütunu
					cx = pad_x
					target_draw.rectangle([cx, cur_y, cx + dt_col_w, cur_y + row_h], fill=bg_rgb, outline=(148, 163, 184), width=1)
					target_draw.rectangle([cx + 1, cur_y + 1, cx + 5, cur_y + row_h - 1], fill=acc_rgb)
					tx = cx + cell_px + 4
					ty = cur_y + cell_py
					dt_main = f"{d['day_num']:02d}.{mm:02d}.{yy}"
					target_draw.text((tx, ty), dt_main, font=f_dt, fill=fg_rgb)
					ty += dt_lh
					wd_txt_draw = _clean_pil_text(d["weekday_name"])
					if show_row_wk_badge:
						wk_txt = f"{wk_num}.H"
						wtw, wth = _pil_text_size(target_draw, wk_txt, f_wk_tag)
						wd_w, _ = _pil_text_size(target_draw, wd_txt_draw, f_dt_sub)
						if tx + wd_w + 5 + wtw + 6 >= cx + dt_col_w - 3:
							wd_txt_draw = TR_WEEKDAYS_ABBR.get(int(d.get("weekday", 0)), wd_txt_draw[:3])
							wd_w, _ = _pil_text_size(target_draw, wd_txt_draw, f_dt_sub)
						target_draw.text((tx, ty), wd_txt_draw, font=f_dt_sub, fill=fg_rgb)
						bx = tx + wd_w + 4
						if bx + wtw + 6 < cx + dt_col_w - 2:
							target_draw.rounded_rectangle([bx, ty, bx + wtw + 6, ty + wth + 3], radius=3, fill=(255, 255, 255), outline=acc_rgb, width=1)
							target_draw.text((bx + 3, ty + 1), wk_txt, font=f_wk_tag, fill=fg_rgb)
					else:
						target_draw.text((tx, ty), wd_txt_draw, font=f_dt_sub, fill=fg_rgb)
					ty += dts_lh
					if ram_lines:
						ty += 2
						for rl in ram_lines:
							target_draw.text((tx, ty), rl, font=f_dt_sub, fill=(15, 118, 110))
							ty += dts_lh
					cx += dt_col_w

					# Öğün sütunları
					for si, sl_lay in enumerate(slot_layouts):
						sw = slot_ws[si]
						fill_c = (248, 250, 252) if sl_lay["empty"] else bg_rgb
						target_draw.rectangle([cx, cur_y, cx + sw, cur_y + row_h], fill=fill_c, outline=(148, 163, 184), width=1)
						if sl_lay["empty"]:
							ew, eh = _pil_text_size(target_draw, "—", f_dish)
							target_draw.text((cx + (sw - ew) // 2, cur_y + (row_h - eh) // 2), "—", font=f_dish, fill=(148, 163, 184))
						else:
							_draw_meal_box(target_draw, cx + cell_px, cur_y + cell_py, sl_lay["avail_w"], sl_lay["d_lines"], sl_lay["p_rows"])
						cx += sw

					if show_tot_col:
						target_draw.rectangle([cx, cur_y, cx + tot_col_w, cur_y + row_h], fill=bg_rgb, outline=(148, 163, 184), width=1)
						t_lines = []
						if show_kcal and day_kcal > 0:
							t_lines.append((f"{day_kcal:g} kcal", fg_rgb, f_dt))
						if show_carbs and (day_carbs > 0 or day_kcal > 0):
							t_lines.append((f"{day_carbs:g} g Karb.", (30, 64, 175), f_dt_sub))
						if not t_lines:
							t_lines.append(("—", (100, 116, 139), f_dt))
						tot_lh_sum = len(t_lines) * dt_lh
						ty_t = cur_y + max(cell_py, (row_h - tot_lh_sum) // 2)
						for tl_s, tl_c, tl_f in t_lines:
							tw_t, _ = _pil_text_size(target_draw, tl_s, tl_f)
							target_draw.text((cx + (tot_col_w - tw_t) // 2, ty_t), tl_s, font=tl_f, fill=tl_c)
							ty_t += dt_lh

				cur_y += row_h
			return cur_y

		def _measure_and_draw_days_subset(target_draw: Any | None, start_y: int, sub_days: list[dict[str, Any]]) -> int:
			cur_y = start_y
			if eff_week_list_mode == "grouped_weeks" and sub_days:
				wk_blocks = _group_days_into_week_blocks(sub_days, pg_styles, plans, pg_slots, yy, mm)
				grp_gap = 10 if is_compact else 14
				hdr_bar_h = 28 if is_compact else 32
				for idx_wb, wb in enumerate(wk_blocks):
					if idx_wb > 0:
						cur_y += grp_gap
					if target_draw is not None:
						l_rgb = _hex_to_rgb_tuple(wb["light_hex"])
						a_rgb = _hex_to_rgb_tuple(wb["accent_hex"])
						fg_rgb = wb["date_fg_rgb"]
						target_draw.rectangle([pad_x, cur_y, pad_x + inner_w, cur_y + hdr_bar_h], fill=l_rgb, outline=(148, 163, 184), width=1)
						target_draw.rectangle([pad_x + 1, cur_y + 1, pad_x + 7, cur_y + hdr_bar_h - 1], fill=a_rgb)
						wt_s = _clean_pil_text(wb["header_title"])
						ws_s = f"{len(wb['days'])} Gün · {wb['meal_count']} Öğün"
						_, wth = _pil_text_size(target_draw, wt_s, f_wk_hdr)
						wsw, wsh = _pil_text_size(target_draw, ws_s, f_wk_sub)
						target_draw.text((pad_x + 15, cur_y + (hdr_bar_h - wth) // 2), wt_s, font=f_wk_hdr, fill=fg_rgb)
						target_draw.text((pad_x + inner_w - wsw - 12, cur_y + (hdr_bar_h - wsh) // 2), ws_s, font=f_wk_sub, fill=fg_rgb)
					cur_y += hdr_bar_h
					cur_y = _measure_and_draw_table(target_draw, cur_y, wb["days"], is_grid)
				return cur_y
			return _measure_and_draw_table(target_draw, cur_y, sub_days, is_grid)

		note_lines = _wrap_pil_lines(s_draw, footer_note, f_note, inner_w)
		note_h = len(note_lines) * (_pil_text_size(s_draw, "Ay", f_note)[1] + 3) + 10
		sig_h = (84 if is_compact else 98) if sig_list else 10

		# A4 PDF modunda satır veya hafta ortasından bölünmeden ve yetim imza sayfası oluşmadan alt sayfalara ayır
		sub_day_chunks: list[list[dict[str, Any]]] = [pg_days]
		if paginate_for_a4 and pg_days:
			full_end = _measure_and_draw_days_subset(None, pad_y + antet_h, pg_days)
			if full_end + note_h + sig_h + pad_y > min_sheet_h:
				if eff_week_list_mode == "grouped_weeks" or is_grid:
					wk_units = [wb["days"] for wb in _group_days_into_week_blocks(pg_days, pg_styles, plans, pg_slots, yy, mm)]
				else:
					wk_units = [[d_one] for d_one in pg_days]
				built_chunks: list[list[dict[str, Any]]] = []
				cur_units: list[list[dict[str, Any]]] = []
				for u_days in wk_units:
					cand_days = [x for grp in (cur_units + [u_days]) for x in grp]
					cand_end = _measure_and_draw_days_subset(None, pad_y + antet_h, cand_days)
					if cur_units and (cand_end + pad_y > min_sheet_h):
						built_chunks.append([x for grp in cur_units for x in grp])
						cur_units = [u_days]
					else:
						cur_units.append(u_days)
				if cur_units:
					built_chunks.append([x for grp in cur_units for x in grp])
				# Son sayfada dipnot + imza sığmıyorsa son birimi yeni sayfaya imzalarla birlikte taşı (yetim imza olmasın!)
				if built_chunks:
					last_days = built_chunks[-1]
					last_end = _measure_and_draw_days_subset(None, pad_y + antet_h, last_days)
					if last_end + note_h + sig_h + pad_y > min_sheet_h and len(last_days) > 1:
						if eff_week_list_mode == "grouped_weeks" or is_grid:
							last_wks = [wb["days"] for wb in _group_days_into_week_blocks(last_days, pg_styles, plans, pg_slots, yy, mm)]
							if len(last_wks) > 1:
								built_chunks[-1] = [x for grp in last_wks[:-1] for x in grp]
								built_chunks.append(last_wks[-1])
						else:
							keep_n = min(2, len(last_days) - 1)
							built_chunks[-1] = last_days[:-keep_n]
							built_chunks.append(last_days[-keep_n:])
					sub_day_chunks = built_chunks

		for sub_idx, chunk_days in enumerate(sub_day_chunks):
			is_last_chunk = (sub_idx == len(sub_day_chunks) - 1)
			measured_tables_end = _measure_and_draw_days_subset(None, pad_y + antet_h, chunk_days)
			tail_h = (note_h + sig_h) if is_last_chunk else 8
			natural_h = measured_tables_end + tail_h + pad_y
			sheet_h = max(min_sheet_h, natural_h)

			sheet_img = Image.new("RGB", (sheet_w, sheet_h), (255, 255, 255))
			draw = ImageDraw.Draw(sheet_img)

			ay = pad_y
			if logo_pil is not None and sub_idx == 0:
				lx = (sheet_w - logo_pil.width) // 2
				sheet_img.paste(logo_pil, (lx, ay), logo_pil)
				ay += logo_pil.height + 6

			sub_pg_title = pg_title if len(sub_day_chunks) == 1 else f"{pg_title} — Bölüm {sub_idx + 1}/{len(sub_day_chunks)}"
			ant_rows = (
				[
					(inst_top, f_inst, (100, 116, 139), 4),
					(school_nm.upper(), f_school, (15, 118, 110), 4),
					(sub_pg_title, f_title, (30, 41, 59), 4),
					(pg_sched, f_sched, (71, 85, 105), 8),
				]
				if sub_idx == 0
				else [
					(f"{school_nm.upper()} · {sub_pg_title}", f_title, (15, 118, 110), 4),
					(pg_sched, f_sched, (71, 85, 105), 8),
				]
			)
			for ant_txt, ant_font, ant_col, after_sp in ant_rows:
				for ln_a in _wrap_pil_lines(draw, ant_txt, ant_font, inner_w):
					aw, ah = _pil_text_size(draw, ln_a, ant_font)
					draw.text(((sheet_w - aw) // 2, ay), ln_a, font=ant_font, fill=ant_col)
					ay += ah + 2
				ay += after_sp - 2

			draw.line([(pad_x, ay), (pad_x + inner_w, ay)], fill=(15, 118, 110), width=3)
			ay += 12

			after_tbl_y = _measure_and_draw_days_subset(draw, ay, chunk_days)

			if is_last_chunk:
				ny = after_tbl_y + 8
				note_lh = _pil_text_size(draw, "Ay", f_note)[1] + 3
				for nl in note_lines:
					draw.text((pad_x, ny), nl, font=f_note, fill=(71, 85, 105))
					ny += note_lh

				if sig_list:
					sig_y = max(ny + (12 if is_compact else 18), sheet_h - pad_y - 72)
					if sig_y + 68 > sheet_h - 14:
						sig_y = ny + 12
					if sig_right_only:
						bw = int(inner_w * 0.34)
						boxes = [(pad_x + inner_w - bw, bw, sig_list[0][0], sig_list[0][1])]
					else:
						gap_s = 28
						n_s = len(sig_list)
						bw = (inner_w - gap_s * max(0, n_s - 1)) // max(1, n_s)
						boxes = [
							(pad_x + i_s * (bw + gap_s), bw, r_s, p_s)
							for i_s, (r_s, p_s) in enumerate(sig_list)
						]
					for bx_s, bw_s, role_s, per_s in boxes:
						draw.line([(bx_s, sig_y), (bx_s + bw_s, sig_y)], fill=(148, 163, 184), width=2)
						r_clean = _clean_pil_text(role_s)
						p_clean = _clean_pil_text(per_s) if str(per_s or "").strip() else ""
						rw, rh = _pil_text_size(draw, r_clean, f_sig_r)
						pw, ph = _pil_text_size(draw, p_clean or "Ay", f_sig_n)
						iw, _ = _pil_text_size(draw, "İmza / Tarih", f_sig_l)
						draw.text((bx_s + (bw_s - rw) // 2, sig_y + 6), r_clean, font=f_sig_r, fill=(30, 41, 59))
						if p_clean:
							draw.text((bx_s + (bw_s - pw) // 2, sig_y + 6 + rh + 3), p_clean, font=f_sig_n, fill=(15, 118, 110))
						draw.text((bx_s + (bw_s - iw) // 2, sig_y + 6 + rh + ph + 14), "İmza / Tarih", font=f_sig_l, fill=(100, 116, 139))

			sheet_images.append(sheet_img)

	return sheet_images, sheet_w


def build_menu_a4_jpg(
	connect_db_fn: Callable[[], sqlite3.Connection],
	**kwargs: Any,
) -> bytes:
	"""A4 Menü Önizleme görünümünü %100 çevrimdışı, yüksek çözünürlüklü kurumsal JPG ekran görüntüsü olarak üretir."""
	from PIL import Image, ImageDraw

	sheet_images, sheet_w = _render_menu_a4_pil_pages(connect_db_fn, paginate_for_a4=False, **kwargs)
	stage_pad = 24
	sheet_gap = 28
	total_w = sheet_w + 2 * stage_pad
	total_h = 2 * stage_pad + sum(im.height for im in sheet_images) + sheet_gap * max(0, len(sheet_images) - 1)
	canvas = Image.new("RGB", (total_w, total_h), (241, 245, 249))
	c_draw = ImageDraw.Draw(canvas)

	cy_stage = stage_pad
	for im in sheet_images:
		c_draw.rectangle(
			[stage_pad + 5, cy_stage + 6, stage_pad + im.width + 5, cy_stage + im.height + 6],
			fill=(216, 224, 234),
		)
		canvas.paste(im, (stage_pad, cy_stage))
		c_draw.rectangle(
			[stage_pad, cy_stage, stage_pad + im.width - 1, cy_stage + im.height - 1],
			outline=(203, 213, 225),
			width=2,
		)
		cy_stage += im.height + sheet_gap

	out_buf = io.BytesIO()
	canvas.save(out_buf, format="JPEG", quality=93, subsampling=0, optimize=True)
	return out_buf.getvalue()


def build_menu_a4_pdf(
	connect_db_fn: Callable[[], sqlite3.Connection],
	**kwargs: Any,
) -> bytes:
	"""Tarayıcı URL/tarih üst-alt bilgisi olmadan, satır bölünmesiz ve yetim imza sayfası içermeyen doğrudan A4 PDF üretir."""
	sheet_images, _ = _render_menu_a4_pil_pages(connect_db_fn, paginate_for_a4=True, **kwargs)
	if not sheet_images:
		from PIL import Image
		sheet_images = [Image.new("RGB", (1240, 1754), (255, 255, 255))]
	rgb_pages = [im.convert("RGB") for im in sheet_images]
	pdf_buf = io.BytesIO()
	rgb_pages[0].save(
		pdf_buf,
		format="PDF",
		resolution=150.0,
		save_all=True,
		append_images=rgb_pages[1:],
	)
	return pdf_buf.getvalue()


# ==============================================================================
# 5. BÖLÜM 3: GELEN ÜRÜN, FATURA & GİDER MUHASEBESİ
# ==============================================================================

def _format_tr_date(iso_s: Any) -> str:
	s = str(iso_s or "").strip()[:10]
	if re.match(r"^\d{4}-\d{2}-\d{2}$", s):
		return f"{s[8:10]}.{s[5:7]}.{s[:4]}"
	return s


def get_cafeteria_period_lock(
	connect_db_fn: Callable[[], sqlite3.Connection],
	year_month: str,
) -> dict[str, Any] | None:
	"""Seçili yemekhane ayı kilitliyse kilit bilgisini, açıksa None döndürür."""
	ym = str(year_month or "").strip()[:7]
	if not ym:
		return None
	with connect_db_fn() as conn:
		ensure_cafeteria_tables(conn)
		row = conn.execute(
			"SELECT year_month, is_locked, locked_by, lock_note, locked_at FROM cafeteria_period_locks WHERE year_month=?",
			(ym,),
		).fetchone()
		if row and int(row["is_locked"] or 0) == 1:
			return dict(row)
	return None


def is_cafeteria_period_locked(
	connect_db_fn: Callable[[], sqlite3.Connection],
	year_month: str,
) -> bool:
	return get_cafeteria_period_lock(connect_db_fn, year_month) is not None


def set_cafeteria_period_lock(
	connect_db_fn: Callable[[], sqlite3.Connection],
	year_month: str,
	locked: bool,
	*,
	locked_by: str = "",
	note: str = "",
) -> dict[str, Any]:
	"""Yemekhane ay/dönem kilidini kapatır (kilitler) veya açar."""
	ym = str(year_month or date.today().strftime("%Y-%m")).strip()[:7]
	now_iso = datetime.now().isoformat(timespec="minutes")
	with connect_db_fn() as conn:
		ensure_cafeteria_tables(conn)
		if locked:
			conn.execute(
				"""INSERT INTO cafeteria_period_locks(year_month, is_locked, locked_by, lock_note, locked_at)
				   VALUES (?, 1, ?, ?, ?)
				   ON CONFLICT(year_month) DO UPDATE SET
					   is_locked=1,
					   locked_by=excluded.locked_by,
					   lock_note=excluded.lock_note,
					   locked_at=excluded.locked_at""",
				(ym, str(locked_by or "Yönetici").strip(), str(note or "").strip(), now_iso),
			)
		else:
			conn.execute("DELETE FROM cafeteria_period_locks WHERE year_month=?", (ym,))
	return {"year_month": ym, "is_locked": bool(locked), "locked_at": now_iso}


def _assert_period_unlocked_conn(conn: sqlite3.Connection, year_month: str) -> None:
	ym = str(year_month or "").strip()[:7]
	if not ym:
		return
	row = conn.execute(
		"SELECT is_locked, locked_by, locked_at FROM cafeteria_period_locks WHERE year_month=?",
		(ym,),
	).fetchone()
	if row and int(row["is_locked"] or 0) == 1:
		raise ValueError(
			f"🔒 {_fmt_ym(ym)} dönemi kilitlidir. Fatura, ücret veya kasa değişikliği yapmak için önce dönem kilidini açın."
		)


def upsert_purchase_invoice(
	connect_db_fn: Callable[[], sqlite3.Connection],
	*,
	purchase_id: int | None = None,
	invoice_date: str,
	invoice_name: str = "",
	invoice_no: str = "",
	supplier_name: str = "",
	category: str = "Diğer",
	items: list[dict[str, Any]] | None = None,
	payment_status: str = "Ödendi",
	discount_amount: float = 0.0,
	document_name: str = "",
	notes: str = "",
) -> int:
	"""Fatura başlığını (fatura adı = tarih veya özel ad), iskontoyu ve alt ürün kalemlerini kaydeder (kasa defterinden bağımsızdır)."""
	inv_dt = str(invoice_date or date.today().isoformat()).strip()[:10]
	inv_nm = str(invoice_name or "").strip() or _format_tr_date(inv_dt)
	ym = inv_dt[:7]
	inv_disc = round(max(0.0, _safe_float(discount_amount, 0.0)), 2)
	clean_items: list[dict[str, Any]] = []
	subtotal = 0.0
	vat_tot = 0.0
	for it in (items or []):
		if not isinstance(it, dict):
			continue
		nm = str(it.get("item_name") or it.get("Malın Cinsi") or it.get("Ürün Adı") or "").strip()
		if not nm:
			continue
		qty = max(0.0, _safe_float(it.get("quantity", it.get("Miktar")), 1.0))
		unit = _normalize_purchase_unit(
			it.get("unit_type") or it.get("Birim") or it.get("Miktar Çeşidi") or it.get("Miktar Cinsi") or "kg"
		)
		u_price = max(0.0, _safe_float(it.get("unit_price", it.get("Birim Fiyat (₺)", it.get("Birim Fiyatı"))), 0.0))
		v_rate = max(0.0, _safe_float(it.get("vat_rate", it.get("KDV (%)")), 0.0))
		disc_pct = max(0.0, min(100.0, _safe_float(it.get("discount_pct", it.get("İskonto (%)")), 0.0)))
		disc_item_tl = max(0.0, _safe_float(it.get("discount_amount", it.get("İskonto (₺)")), 0.0))
		explicit_line = _safe_float(
			it.get("line_total", it.get("Tutar", it.get("Tutar (₺)", it.get("Toplam Tutar (₺)", -1.0)))),
			-1.0,
		)
		price_src = str(it.get("_price_source") or "").strip().lower()

		if (price_src == "total" and explicit_line >= 0) or (u_price <= 0 and explicit_line >= 0):
			line_t = round(explicit_line, 2)
			base_est = line_t / (1.0 + v_rate / 100.0) if v_rate > 0 else line_t
			if qty > 0 and u_price <= 0 and base_est > 0:
				u_price = base_est / qty
			subtotal += base_est
			vat_tot += max(0.0, line_t - base_est)
		elif qty > 0 and u_price > 0:
			gross_base = qty * u_price
			net_base = max(0.0, gross_base * (1.0 - disc_pct / 100.0) - disc_item_tl)
			v_amt = net_base * (v_rate / 100.0)
			line_t = round(net_base + v_amt, 2)
			subtotal += net_base
			vat_tot += v_amt
		else:
			line_t = 0.0

		raw_cat = str(it.get("category") or it.get("Kategori") or "").strip()
		if raw_cat in PURCHASE_CATEGORIES and raw_cat != "Diğer":
			item_cat = raw_cat
		else:
			item_cat = infer_purchase_category(nm, fallback=raw_cat or category or "Diğer")

		canon_explicit = str(it.get("canonical_name") or "").strip()
		auto_canon, auto_nq, auto_nu = infer_canonical_product_and_pack(nm, qty, unit)
		canon_nm = canon_explicit or auto_canon
		net_q = _safe_float(it.get("net_qty"), 0.0)
		net_u = str(it.get("net_unit") or "").strip()
		if net_q <= 0 or not net_u:
			net_q, net_u = auto_nq, auto_nu

		clean_items.append({
			"item_name": nm,
			"category": item_cat,
			"quantity": round(qty, 3),
			"unit_type": unit,
			"unit_price": round(u_price, 2),
			"vat_rate": round(v_rate, 1),
			"discount_pct": round(disc_pct, 2),
			"line_total": line_t,
			"expiry_date": str(it.get("expiry_date") or it.get("SKT") or it.get("SKT (Ops.)") or "").strip()[:10],
			"notes": str(it.get("notes") or it.get("Not") or "").strip(),
			"canonical_name": canon_nm,
			"net_qty": round(net_q, 3),
			"net_unit": net_u,
		})

	# Fatura kategorisi 'Diğer' veya 'Otomatik' ise kalem harcamalarına göre akıllı ata
	hdr_cat = str(category or "").strip()
	if (not hdr_cat or hdr_cat in ("Diğer", "Otomatik")) and clean_items:
		cat_totals: dict[str, float] = {}
		for ci in clean_items:
			cat_totals[ci["category"]] = cat_totals.get(ci["category"], 0.0) + max(ci["line_total"], 0.01)
		if cat_totals:
			hdr_cat = max(cat_totals.items(), key=lambda kv: kv[1])[0]
	if hdr_cat not in PURCHASE_CATEGORIES:
		hdr_cat = "Diğer"

	tot_amt = round(max(0.0, subtotal + vat_tot - inv_disc), 2)
	subtotal = round(subtotal, 2)
	vat_tot = round(vat_tot, 2)
	now_iso = datetime.now().isoformat(timespec="minutes")

	with connect_db_fn() as conn:
		ensure_cafeteria_tables(conn)
		_assert_period_unlocked_conn(conn, ym)
		existing_p = (
			conn.execute("SELECT id, year_month FROM cafeteria_purchases WHERE id=?", (int(purchase_id),)).fetchone()
			if purchase_id is not None
			else None
		)
		if existing_p is not None:
			if str(existing_p["year_month"] or "")[:7] != ym:
				_assert_period_unlocked_conn(conn, str(existing_p["year_month"] or ""))
			pid = int(purchase_id)
			conn.execute(
				"""UPDATE cafeteria_purchases
				   SET invoice_date=?, year_month=?, invoice_name=?, invoice_no=?, supplier_name=?, category=?,
				       subtotal_amount=?, vat_amount=?, discount_amount=?, total_amount=?, payment_status=?, document_name=?, notes=?
				   WHERE id=?""",
				(inv_dt, ym, inv_nm, invoice_no.strip(), supplier_name.strip(), hdr_cat, subtotal, vat_tot, inv_disc, tot_amt, payment_status, document_name, notes.strip(), pid),
			)
			conn.execute("DELETE FROM cafeteria_purchase_items WHERE purchase_id=?", (pid,))
		else:
			cur = conn.execute(
				"""INSERT INTO cafeteria_purchases(
					invoice_date, year_month, invoice_name, invoice_no, supplier_name, category,
					subtotal_amount, vat_amount, discount_amount, total_amount, payment_status, document_name, notes, created_at
				) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)""",
				(inv_dt, ym, inv_nm, invoice_no.strip(), supplier_name.strip(), hdr_cat, subtotal, vat_tot, inv_disc, tot_amt, payment_status, document_name, notes.strip(), now_iso),
			)
			pid = int(cur.lastrowid)

		for ci in clean_items:
			conn.execute(
				"""INSERT INTO cafeteria_purchase_items(
					purchase_id, item_name, category, quantity, unit_type, unit_price, vat_rate, discount_pct, line_total, expiry_date, notes,
					canonical_name, net_qty, net_unit
				) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)""",
				(
					pid, ci["item_name"], ci["category"], ci["quantity"], ci["unit_type"], ci["unit_price"],
					ci["vat_rate"], ci["discount_pct"], ci["line_total"], ci["expiry_date"], ci["notes"],
					ci["canonical_name"], ci["net_qty"], ci["net_unit"],
				),
			)
	return pid


def _enrich_purchase_item_unit_cost(it: dict[str, Any]) -> dict[str, Any]:
	"""Fatura kalemine KDV dahil birim maliyet, ana gıda grubu ve net tüketim ölçüsünü ekler."""
	q_v = max(0.0, _safe_float(it.get("quantity"), 0.0))
	up_v = max(0.0, _safe_float(it.get("unit_price"), 0.0))
	vr_v = max(0.0, _safe_float(it.get("vat_rate"), 0.0))
	lt_v = max(0.0, _safe_float(it.get("line_total"), 0.0))
	if lt_v <= 0 and q_v > 0 and up_v > 0:
		lt_v = round(q_v * up_v * (1.0 + vr_v / 100.0), 2)
		it["line_total"] = lt_v
	u_cost = round(lt_v / q_v, 2) if q_v > 0 else round(up_v * (1.0 + vr_v / 100.0), 2)
	it["unit_cost"] = u_cost
	if not str(it.get("canonical_name") or "").strip() or _safe_float(it.get("net_qty"), 0.0) <= 0 or not str(it.get("net_unit") or "").strip():
		c_nm, n_q, n_u = infer_canonical_product_and_pack(str(it.get("item_name") or ""), q_v, str(it.get("unit_type") or "kg"))
		if not str(it.get("canonical_name") or "").strip():
			it["canonical_name"] = c_nm
		if _safe_float(it.get("net_qty"), 0.0) <= 0:
			it["net_qty"] = n_q
		if not str(it.get("net_unit") or "").strip():
			it["net_unit"] = n_u
	nq_val = _safe_float(it.get("net_qty"), 0.0)
	it["net_unit_cost"] = round(lt_v / nq_val, 2) if nq_val > 0 else u_cost
	return it


def get_purchases_and_items(
	connect_db_fn: Callable[[], sqlite3.Connection],
	*,
	year_month: str | None = None,
	start_date: str | None = None,
	end_date: str | None = None,
	category: str | None = None,
	payment_status: str | None = None,
	query_text: str = "",
) -> tuple[list[dict[str, Any]], list[dict[str, Any]]]:
	"""Fatura tarihine göre sıralı faturalar ve alt kalem listesini (birim maliyet & fatura adı dahil) döndürür."""
	where_bits = ["1=1"]
	params: list[Any] = []
	if year_month and year_month != "Tümü":
		where_bits.append("p.year_month = ?")
		params.append(str(year_month)[:7])
	if start_date:
		where_bits.append("p.invoice_date >= ?")
		params.append(str(start_date)[:10])
	if end_date:
		where_bits.append("p.invoice_date <= ?")
		params.append(str(end_date)[:10])
	if payment_status and payment_status != "Tümü":
		where_bits.append("p.payment_status = ?")
		params.append(payment_status)

	w_sql = " AND ".join(where_bits)
	has_cat_flt = bool(category and category != "Tümü")
	with connect_db_fn() as conn:
		ensure_cafeteria_tables(conn)
		p_rows = conn.execute(
			f"SELECT * FROM cafeteria_purchases p WHERE {w_sql} ORDER BY p.invoice_date DESC, p.id DESC",
			params,
		).fetchall()
		if has_cat_flt:
			i_rows = conn.execute(
				f"""SELECT pi.*, p.invoice_date, p.invoice_name, p.invoice_no, p.supplier_name
					FROM cafeteria_purchase_items pi
					JOIN cafeteria_purchases p ON p.id = pi.purchase_id
					WHERE {w_sql} AND pi.category = ?
					ORDER BY p.invoice_date DESC, pi.id DESC""",
				[*params, category],
			).fetchall()
		else:
			i_rows = conn.execute(
				f"""SELECT pi.*, p.invoice_date, p.invoice_name, p.invoice_no, p.supplier_name
					FROM cafeteria_purchase_items pi
					JOIN cafeteria_purchases p ON p.id = pi.purchase_id
					WHERE {w_sql}
					ORDER BY p.invoice_date DESC, pi.id DESC""",
				params,
			).fetchall()

	purchases = [dict(r) for r in p_rows]
	items = [_enrich_purchase_item_unit_cost(dict(r)) for r in i_rows]
	all_items_by_pid: dict[int, list[dict[str, Any]]] = {}
	for it in items:
		all_items_by_pid.setdefault(int(it["purchase_id"]), []).append(it)

	if has_cat_flt:
		cat_pids = set(all_items_by_pid.keys())
		purchases = [pr for pr in purchases if pr["id"] in cat_pids or pr.get("category") == category]

	qf = _tr_fold(query_text)
	if qf:
		items = [
			it for it in items
			if qf in _tr_fold(it.get("item_name"))
			or qf in _tr_fold(it.get("canonical_name"))
			or qf in _tr_fold(it.get("supplier_name"))
			or qf in _tr_fold(it.get("invoice_no"))
			or qf in _tr_fold(it.get("invoice_name"))
		]
		matching_pids = {it["purchase_id"] for it in items}
		purchases = [
			pr for pr in purchases
			if pr["id"] in matching_pids
			or qf in _tr_fold(pr.get("supplier_name"))
			or qf in _tr_fold(pr.get("invoice_no"))
			or qf in _tr_fold(pr.get("invoice_name"))
		]

	for pr in purchases:
		pid_i = int(pr["id"])
		pr["invoice_name"] = str(pr.get("invoice_name") or "").strip() or _format_tr_date(pr.get("invoice_date"))
		pr_items = sorted(all_items_by_pid.get(pid_i, []), key=lambda x: int(x.get("id") or 0))
		pr["items"] = pr_items
		pr["item_count"] = len(pr_items)
		parts_s = []
		for pit in pr_items[:4]:
			q_v = _safe_float(pit.get("quantity"), 0.0)
			u_v = str(pit.get("unit_type") or "")
			uc_v = _safe_float(pit.get("unit_cost"), _safe_float(pit.get("unit_price"), 0.0))
			lt_v = _safe_float(pit.get("line_total"), 0.0)
			parts_s.append(f"{pit['item_name']} ({q_v:g} {u_v} · {lt_v:g} ₺ · Birim: {uc_v:g} ₺/{u_v})")
		if len(pr_items) > 4:
			parts_s.append(f"+{len(pr_items) - 4} kalem")
		pr["items_summary"] = ", ".join(parts_s) if parts_s else "—"
	return purchases, items


def get_expense_summary_stats(connect_db_fn: Callable[[], sqlite3.Connection], year_month: str) -> dict[str, Any]:
	ym = str(year_month or date.today().strftime("%Y-%m"))[:7]
	yy = ym[:4]
	with connect_db_fn() as conn:
		ensure_cafeteria_tables(conn)
		m_row = conn.execute(
			"""SELECT COALESCE(SUM(total_amount),0) AS tot,
			          COUNT(*) AS cnt,
			          COALESCE(SUM(CASE WHEN payment_status='Vadeli / Bekliyor' THEN total_amount ELSE 0 END), 0) AS pending_tot,
			          COALESCE(SUM(CASE WHEN payment_status='Vadeli / Bekliyor' THEN 1 ELSE 0 END), 0) AS pending_cnt
			   FROM cafeteria_purchases WHERE year_month=?""",
			(ym,),
		).fetchone()
		y_row = conn.execute(
			"SELECT COALESCE(SUM(total_amount),0) AS tot FROM cafeteria_purchases WHERE substr(year_month,1,4)=?",
			(yy,),
		).fetchone()
		all_row = conn.execute(
			"""SELECT COALESCE(SUM(total_amount),0) AS tot,
			          COALESCE(SUM(CASE WHEN payment_status='Vadeli / Bekliyor' THEN total_amount ELSE 0 END), 0) AS all_pending
			   FROM cafeteria_purchases"""
		).fetchone()
		cat_rows = conn.execute(
			"""SELECT pi.category AS cat, COALESCE(SUM(pi.line_total),0) AS tot
			   FROM cafeteria_purchase_items pi
			   JOIN cafeteria_purchases p ON p.id = pi.purchase_id
			   WHERE p.year_month=?
			   GROUP BY pi.category
			   ORDER BY tot DESC""",
			(ym,),
		).fetchall()
	m_tot = round(float(m_row["tot"] or 0.0), 2)
	m_pend = round(float(m_row["pending_tot"] or 0.0), 2)
	return {
		"month_total": m_tot,
		"month_paid_total": round(max(0.0, m_tot - m_pend), 2),
		"month_pending_total": m_pend,
		"month_pending_count": int(m_row["pending_cnt"] or 0),
		"month_invoice_count": int(m_row["cnt"] or 0),
		"year_total": round(float(y_row["tot"] or 0.0), 2),
		"all_time_total": round(float(all_row["tot"] or 0.0), 2),
		"all_pending_total": round(float(all_row["all_pending"] or 0.0), 2),
		"by_category": {str(r["cat"]): round(float(r["tot"] or 0.0), 2) for r in cat_rows},
	}


def get_purchase_by_id(connect_db_fn: Callable[[], sqlite3.Connection], purchase_id: int) -> dict[str, Any] | None:
	with connect_db_fn() as conn:
		ensure_cafeteria_tables(conn)
		p = conn.execute("SELECT * FROM cafeteria_purchases WHERE id=?", (int(purchase_id),)).fetchone()
		if not p:
			return None
		d = dict(p)
		d["invoice_name"] = str(d.get("invoice_name") or "").strip() or _format_tr_date(d.get("invoice_date"))
		d["items"] = [
			_enrich_purchase_item_unit_cost(dict(r))
			for r in conn.execute("SELECT * FROM cafeteria_purchase_items WHERE purchase_id=? ORDER BY id ASC", (int(purchase_id),)).fetchall()
		]
		return d


def update_purchase_payment_status(
	connect_db_fn: Callable[[], sqlite3.Connection],
	purchase_id: int,
	payment_status: str = "Ödendi",
) -> None:
	with connect_db_fn() as conn:
		ensure_cafeteria_tables(conn)
		prow = conn.execute("SELECT year_month FROM cafeteria_purchases WHERE id=?", (int(purchase_id),)).fetchone()
		if prow:
			_assert_period_unlocked_conn(conn, str(prow["year_month"] or ""))
		conn.execute(
			"UPDATE cafeteria_purchases SET payment_status=? WHERE id=?",
			(str(payment_status or "Ödendi"), int(purchase_id)),
		)


def get_expiring_purchase_items(
	connect_db_fn: Callable[[], sqlite3.Connection],
	*,
	within_days: int = 30,
	include_expired: bool = True,
) -> list[dict[str, Any]]:
	"""Fatura kalemlerinde SKT (expiry_date) yaklaşan veya süresi geçmiş mutfak ürünlerini listeler."""
	today_d = date.today()
	with connect_db_fn() as conn:
		ensure_cafeteria_tables(conn)
		rows = conn.execute(
			"""SELECT pi.id, pi.item_name, pi.category, pi.quantity, pi.unit_type, pi.expiry_date,
			          p.invoice_date, p.supplier_name
			   FROM cafeteria_purchase_items pi
			   JOIN cafeteria_purchases p ON p.id = pi.purchase_id
			   WHERE TRIM(COALESCE(pi.expiry_date, '')) != ''
			   ORDER BY pi.expiry_date ASC"""
		).fetchall()
	out: list[dict[str, Any]] = []
	for r in rows:
		exp_s = str(r["expiry_date"] or "")[:10]
		try:
			exp_d = date.fromisoformat(exp_s)
		except Exception:
			continue
		days_left = (exp_d - today_d).days
		if days_left < 0 and not include_expired:
			continue
		if days_left <= within_days:
			d = dict(r)
			d["days_left"] = days_left
			d["urgency"] = "🔴 Tarihi Geçmiş" if days_left < 0 else ("🟠 Kritik (<=7 gün)" if days_left <= 7 else "🟡 Yaklaşıyor")
			out.append(d)
	return out


def _normalize_to_purchase_unit(amount: float, ing_unit: str, purch_unit: str) -> float | None:
	"""Malzeme miktarını faturadaki birim cinsine ölçekler; uyumsuz birimse None döndürür."""
	iu = _tr_fold(ing_unit)
	pu = _tr_fold(purch_unit)
	if iu == pu:
		return amount
	weight_to_kg = {"g": 0.001, "gr": 0.001, "kg": 1.0, "yemek kasigi": 0.015, "cay kasigi": 0.005, "su bardagi": 0.2}
	vol_to_l = {"ml": 0.001, "l": 1.0, "lt": 1.0, "litre": 1.0, "su bardagi": 0.2, "yemek kasigi": 0.015}
	if pu == "kg" and iu in weight_to_kg:
		return amount * weight_to_kg[iu]
	if pu == "g" and iu in weight_to_kg:
		return amount * weight_to_kg[iu] * 1000.0
	if pu in ("litre", "lt", "l") and iu in vol_to_l:
		return amount * vol_to_l[iu]
	if pu == "ml" and iu in vol_to_l:
		return amount * vol_to_l[iu] * 1000.0
	return None


def _get_latest_purchase_prices_map(connect_db_fn: Callable[[], sqlite3.Connection]) -> dict[str, dict[str, Any]]:
	with connect_db_fn() as conn:
		ensure_cafeteria_tables(conn)
		rows = conn.execute(
			"""SELECT pi.item_name, pi.unit_type, pi.unit_price, pi.vat_rate, p.invoice_date
			   FROM cafeteria_purchase_items pi
			   JOIN cafeteria_purchases p ON p.id = pi.purchase_id
			   WHERE pi.unit_price > 0
			   ORDER BY p.invoice_date DESC, pi.id DESC"""
		).fetchall()
	out: dict[str, dict[str, Any]] = {}
	for r in rows:
		k = _tr_fold(r["item_name"])
		if k and k not in out:
			d = dict(r)
			d["eff_unit_price"] = round(float(d["unit_price"]) * (1.0 + float(d.get("vat_rate") or 0.0) / 100.0), 4)
			out[k] = d
	return out


def get_ingredient_price_inflation(connect_db_fn: Callable[[], sqlite3.Connection]) -> list[dict[str, Any]]:
	"""Aynı ürünün son fatura fiyatı ile bir önceki faturadaki fiyatını karşılaştırır."""
	with connect_db_fn() as conn:
		ensure_cafeteria_tables(conn)
		rows = conn.execute(
			"""SELECT pi.item_name, pi.unit_type, pi.unit_price, p.invoice_date, p.supplier_name
			   FROM cafeteria_purchase_items pi
			   JOIN cafeteria_purchases p ON p.id = pi.purchase_id
			   WHERE pi.unit_price > 0
			   ORDER BY p.invoice_date DESC, pi.id DESC"""
		).fetchall()
	grouped: dict[tuple[str, str], list[dict[str, Any]]] = {}
	for r in rows:
		key = (_tr_fold(r["item_name"]), _tr_fold(r["unit_type"]))
		grouped.setdefault(key, []).append(dict(r))

	changes: list[dict[str, Any]] = []
	for (_, _), lst in grouped.items():
		if len(lst) < 2:
			continue
		latest, prev = lst[0], lst[1]
		p_new, p_old = float(latest["unit_price"]), float(prev["unit_price"])
		if p_old <= 0 or abs(p_new - p_old) < 0.01:
			continue
		pct = round(((p_new - p_old) / p_old) * 100.0, 1)
		changes.append({
			"item_name": latest["item_name"],
			"unit_type": latest["unit_type"],
			"prev_price": round(p_old, 2),
			"prev_date": prev["invoice_date"],
			"latest_price": round(p_new, 2),
			"latest_date": latest["invoice_date"],
			"pct_change": pct,
		})
	changes.sort(key=lambda x: abs(x["pct_change"]), reverse=True)
	return changes


def estimate_dish_portion_cost(
	connect_db_fn: Callable[[], sqlite3.Connection],
	dish_id: int,
) -> dict[str, Any]:
	"""Son ürün faturalarındaki birim fiyatlara göre 1 öğrenci porsiyonunun tahmini maliyetini (₺) hesaplar."""
	prices = _get_latest_purchase_prices_map(connect_db_fn)
	with connect_db_fn() as conn:
		ensure_cafeteria_tables(conn)
		ings = conn.execute(
			"SELECT * FROM cafeteria_dish_ingredients WHERE dish_id=? ORDER BY sort_order ASC",
			(int(dish_id),),
		).fetchall()
	total_cost = 0.0
	matched = 0
	unmatched: list[str] = []
	for ing in ings:
		nm = str(ing["ingredient_name"] or "")
		nf = _tr_fold(nm)
		p_rec = prices.get(nf)
		if not p_rec:
			for pk, pv in prices.items():
				if (nf in pk or pk in nf) and len(nf) >= 3:
					p_rec = pv
					break
		if not p_rec:
			unmatched.append(nm)
			continue
		conv = _normalize_to_purchase_unit(float(ing["amount"] or 0.0), str(ing["unit"] or "g"), str(p_rec["unit_type"]))
		if conv is None:
			unmatched.append(f"{nm} ({ing['unit']}/{p_rec['unit_type']})")
			continue
		total_cost += conv * float(p_rec["eff_unit_price"])
		matched += 1
	return {
		"estimated_cost_tl": round(total_cost, 2),
		"matched_count": matched,
		"total_ingredients": len(ings),
		"unmatched": unmatched,
	}


def estimate_all_dishes_cost_map(connect_db_fn: Callable[[], sqlite3.Connection]) -> dict[int, float]:
	"""Tüm yemekler için son fatura birim fiyatlarına göre 1 porsiyon tahmini maliyet haritasını {dish_id: tl} tek sorguda üretir."""
	prices = _get_latest_purchase_prices_map(connect_db_fn)
	if not prices:
		return {}
	with connect_db_fn() as conn:
		ensure_cafeteria_tables(conn)
		rows = conn.execute("SELECT dish_id, ingredient_name, amount, unit FROM cafeteria_dish_ingredients").fetchall()
	out: dict[int, float] = {}
	for r in rows:
		did = int(r["dish_id"])
		nm = str(r["ingredient_name"] or "")
		nf = _tr_fold(nm)
		p_rec = prices.get(nf)
		if not p_rec and len(nf) >= 3:
			for pk, pv in prices.items():
				if nf in pk or pk in nf:
					p_rec = pv
					break
		if not p_rec:
			continue
		conv = _normalize_to_purchase_unit(float(r["amount"] or 0.0), str(r["unit"] or "g"), str(p_rec["unit_type"]))
		if conv is not None and conv > 0:
			out[did] = round(out.get(did, 0.0) + conv * float(p_rec["eff_unit_price"]), 2)
	return out


def match_expiring_stock_to_dishes(
	connect_db_fn: Callable[[], sqlite3.Connection],
	*,
	within_days: int = 14,
) -> list[dict[str, Any]]:
	"""SKT'si yaklaşan mutfak alım kalemlerini Yemekler Bankası reçeteleriyle eşleyerek israf önleyici yemek önerileri döndürür."""
	expiring = get_expiring_purchase_items(connect_db_fn, within_days=within_days)
	if not expiring:
		return []
	with connect_db_fn() as conn:
		ensure_cafeteria_tables(conn)
		ing_rows = conn.execute(
			"""SELECT d.id AS dish_id, d.name AS dish_name, i.ingredient_name
			   FROM cafeteria_dish_ingredients i
			   JOIN cafeteria_dishes d ON d.id = i.dish_id"""
		).fetchall()
	suggestions: list[dict[str, Any]] = []
	for exp in expiring:
		it_nm = str(exp.get("item_name") or "").strip()
		nf = _tr_fold(it_nm)
		if not nf or len(nf) < 3:
			continue
		matched_dishes: list[str] = []
		for ir in ing_rows:
			inf = _tr_fold(str(ir["ingredient_name"] or ""))
			if inf and (nf in inf or inf in nf):
				dnm = str(ir["dish_name"])
				if dnm not in matched_dishes:
					matched_dishes.append(dnm)
		suggestions.append({
			"item_name": it_nm,
			"expiry_date": str(exp.get("expiry_date") or ""),
			"days_left": int(exp.get("days_left") or 0),
			"quantity": exp.get("quantity"),
			"unit_type": exp.get("unit_type"),
			"suggested_dishes": matched_dishes[:5],
		})
	return suggestions


def build_allergy_kitchen_prep_docx(
	connect_db_fn: Callable[[], sqlite3.Connection],
	year_month: str,
	*,
	school_meta: dict[str, str] | None = None,
	mask_fn: Callable[[Any, str], str] | None = None,
) -> bytes:
	"""Seçili ayda alerji/çölyak çakışması bulunan günler ve planlanan alternatif (ikame) tepsiler için Mutfak Hazırlık Fişi (.docx) üretir."""
	dx = _ensure_docx_mod()
	docx, Cm, Pt, RGBColor = dx["docx"], dx["Cm"], dx["Pt"], dx["RGBColor"]
	meta = dict(school_meta or _load_app_cfg_from_db(connect_db_fn))
	sched = parse_service_schedule_from_cfg(meta)
	plans = get_menu_plans_for_month(connect_db_fn, year_month)
	days = [d for d in get_month_workdays_info(connect_db_fn, year_month) if d.get("is_workday")]

	doc = docx.Document()
	sec = doc.sections[0]
	sec.top_margin = Cm(1.0)
	sec.bottom_margin = Cm(1.0)
	sec.left_margin = Cm(1.2)
	sec.right_margin = Cm(1.2)

	school_nm = str(meta.get("school_name") or "Okul / Kurum Yemekhanesi").strip()
	p_h = doc.add_paragraph()
	p_h.alignment = dx["WD_ALIGN_PARAGRAPH"].CENTER
	r_h = p_h.add_run(f"{school_nm.upper()}\n{_fmt_ym(year_month)} ÖZEL DİYET, ÇÖLYAK & ALERJİ MUTFAK HAZIRLIK FİŞİ")
	r_h.bold = True
	r_h.font.size = Pt(11.5)
	r_h.font.color.rgb = RGBColor(15, 118, 110)

	conflict_rows: list[tuple[str, str, str, str, str]] = []
	for d in days:
		d_iso = d["date_iso"]
		for sl in sched["active_meal_slots"]:
			rec = plans.get((d_iso, sl))
			if not rec or not rec.get("dish_names"):
				continue
			als = rec.get("allergens") or []
			hits = match_allergens_against_school(connect_db_fn, als) if als else []
			if not hits and not rec.get("alt_menu_note"):
				continue
			ppl_str = ", ".join(
				f"{(mask_fn(h['full_name'], 'name') if callable(mask_fn) else h['full_name'])} ({h['class_name']} - {h['matched']})"
				for h in hits[:8]
			) or "Özel diyet notu mevcut"
			conflict_rows.append((
				f"{d['day_num']:02d}.{year_month[5:7]}.{year_month[:4]} {d['weekday_name']}",
				sl,
				" · ".join(rec["dish_names"]) + (f" [{', '.join(als)}]" if als else ""),
				ppl_str,
				rec.get("alt_menu_note") or "Revir ile koordineli güvenli ikame porsiyon hazırlanacak.",
			))

	if not conflict_rows:
		p_ok = doc.add_paragraph("Bu dönemde planlı menülerde kayıtlı öğrenci alerji/çölyak çakışması tespit edilmemiştir.")
		p_ok.runs[0].font.size = Pt(9.5)
	else:
		tbl = doc.add_table(rows=len(conflict_rows) + 1, cols=5)
		tbl.autofit = True
		hdrs = ["Tarih / Gün", "Öğün", "Standart Menü & Alerjen", "Etkilenen Öğrenci / Sınıf", "Hazırlanacak İkame Öğün"]
		for ci, h_lbl in enumerate(hdrs):
			c = tbl.cell(0, ci)
			_style_docx_cell(dx, c, "0F766E")
			rr = c.paragraphs[0].add_run(h_lbl)
			rr.bold = True
			rr.font.size = Pt(8.5)
			rr.font.color.rgb = RGBColor(255, 255, 255)
		for ri, row_t in enumerate(conflict_rows, start=1):
			bg = "FFFBEB" if ri % 2 == 1 else "FFFFFF"
			for ci, val_s in enumerate(row_t):
				c = tbl.cell(ri, ci)
				_style_docx_cell(dx, c, bg)
				rr = c.paragraphs[0].add_run(val_s)
				rr.font.size = Pt(8.0)
				if ci in (0, 4):
					rr.bold = True

	buf = io.BytesIO()
	doc.save(buf)
	return buf.getvalue()



def _aggregate_ingredients_for_dates(
	plans: dict[tuple[str, str], dict[str, Any]],
	dishes_map: dict[int, dict[str, Any]],
	prices: dict[str, dict[str, Any]],
	target_dates: set[str],
	*,
	default_portions: int,
	use_slot_portions: bool = True,
) -> tuple[list[dict[str, Any]], float, int, list[int]]:
	agg: dict[tuple[str, str], dict[str, Any]] = {}
	meals_cnt = 0
	used_portions: list[int] = []
	for (p_dt, _sl), rec in plans.items():
		if p_dt not in target_dates:
			continue
		dish_ids_slot = rec.get("dish_ids") or []
		if not dish_ids_slot:
			continue
		slot_p = int(rec.get("planned_portions") or 0) if use_slot_portions else 0
		eff_cnt = slot_p if slot_p > 0 else max(1, int(default_portions))
		meals_cnt += 1
		used_portions.append(eff_cnt)
		for did in dish_ids_slot:
			dish = dishes_map.get(int(did))
			if not dish:
				continue
			for ing in (dish.get("ingredients") or []):
				nm = str(ing.get("ingredient_name") or "").strip()
				u = str(ing.get("unit") or "g").strip()
				amt_tot = _safe_float(ing.get("amount"), 0.0) * eff_cnt
				if not nm or amt_tot <= 0:
					continue
				target_u = "kg" if _tr_fold(u) in {"g", "gr", "kg"} else ("litre" if _tr_fold(u) in {"ml", "l", "lt", "litre"} else u)
				norm_amt = _normalize_to_purchase_unit(amt_tot, u, target_u)
				if norm_amt is None:
					norm_amt = amt_tot
					target_u = u
				k = (_tr_fold(nm), _tr_fold(target_u))
				if k not in agg:
					agg[k] = {"Malzeme / Ürün": nm, "Toplam Miktar": 0.0, "Birim": target_u, "Öğün Kullanımı": 0}
				agg[k]["Toplam Miktar"] += norm_amt
				agg[k]["Öğün Kullanımı"] += 1

	rows_out: list[dict[str, Any]] = []
	est_total_tl = 0.0
	for (_, _), item in sorted(agg.items(), key=lambda x: ui.tr_alpha_sort_key(x[1]["Malzeme / Ürün"])):
		qty = round(float(item["Toplam Miktar"]), 2)
		nf = _tr_fold(item["Malzeme / Ürün"])
		p_rec = prices.get(nf)
		if not p_rec:
			for pk, pv in prices.items():
				if (nf in pk or pk in nf) and len(nf) >= 3:
					p_rec = pv
					break
		unit_p = 0.0
		line_est = 0.0
		if p_rec:
			conv_p = _normalize_to_purchase_unit(qty, item["Birim"], str(p_rec["unit_type"]))
			if conv_p is not None:
				unit_p = round(float(p_rec["eff_unit_price"]), 2)
				line_est = round(conv_p * float(p_rec["eff_unit_price"]), 2)
				est_total_tl += line_est
		rows_out.append({
			"Malzeme / Ürün": item["Malzeme / Ürün"],
			"Toplam İhtiyaç": qty,
			"Birim": item["Birim"],
			"Kullanıldığı Öğün": int(item["Öğün Kullanımı"]),
			"Son Fatura Birim Fiyatı (₺)": unit_p if unit_p > 0 else None,
			"Tahmini Maliyet (₺)": line_est if line_est > 0 else None,
		})
	return rows_out, round(est_total_tl, 2), meals_cnt, used_portions


def build_menu_shopping_list(
	connect_db_fn: Callable[[], sqlite3.Connection],
	year_month: str,
	*,
	scope: str = "monthly",
	week_index: int = 0,
	diner_count: int | None = None,
	include_weekends: bool = False,
	use_slot_portions: bool = True,
) -> dict[str, Any]:
	"""Planlı menü × öğün kişi sayısı formülüyle hem toplam hem hafta hafta ayrıştırılmış malzeme ihtiyaç listesi oluşturur."""
	ym = str(year_month or date.today().strftime("%Y-%m"))[:7]
	plans = get_menu_plans_for_month(connect_db_fn, ym)
	has_wknd_plans = any(
		date.fromisoformat(p_dt).weekday() >= 5
		for (p_dt, _sl) in plans.keys()
		if len(p_dt) == 10
	)
	days_info = get_month_workdays_info(connect_db_fn, ym, include_weekends=(include_weekends or has_wknd_plans))
	dishes_map = {d["id"]: d for d in get_all_dishes(connect_db_fn)}
	prices = _get_latest_purchase_prices_map(connect_db_fn)

	if diner_count is None:
		d_cnt = resolve_default_meal_portions(connect_db_fn)
	else:
		d_cnt = max(1, int(diner_count))

	wks = _group_month_days_by_week(days_info)
	m_name = TR_MONTH_NAMES.get(int(ym[5:7]), ym[5:7])
	weeks_breakdown: list[dict[str, Any]] = []
	for w_idx, w_days in enumerate(wks):
		w_dates = {d["date_iso"] for d in w_days}
		w_items, w_est, w_meals, w_ports = _aggregate_ingredients_for_dates(
			plans,
			dishes_map,
			prices,
			w_dates,
			default_portions=d_cnt,
			use_slot_portions=use_slot_portions,
		)
		if w_ports:
			p_min, p_max = min(w_ports), max(w_ports)
			p_lbl = f"{p_min} Kişilik" if p_min == p_max else f"{p_min}–{p_max} Kişilik"
		else:
			p_lbl = f"{d_cnt} Kişilik"
		weeks_breakdown.append({
			"week_index": w_idx,
			"week_num": w_idx + 1,
			"week_label": f"{w_idx + 1}. Hafta ({w_days[0]['day_num']:02d}–{w_days[-1]['day_num']:02d} {m_name})",
			"start_date": w_days[0]["date_iso"],
			"end_date": w_days[-1]["date_iso"],
			"planned_meals_count": w_meals,
			"portions_label": p_lbl,
			"items": w_items,
			"estimated_total_tl": w_est,
		})

	if scope == "weekly":
		safe_i = max(0, min(week_index, len(wks) - 1)) if wks else 0
		target_dates = {d["date_iso"] for d in wks[safe_i]} if wks else set()
	else:
		target_dates = {d["date_iso"] for d in days_info if d.get("is_workday")} | {p_dt for (p_dt, _s) in plans.keys()}

	rows_out, est_total_tl, tot_meals, tot_ports = _aggregate_ingredients_for_dates(
		plans,
		dishes_map,
		prices,
		target_dates,
		default_portions=d_cnt,
		use_slot_portions=use_slot_portions,
	)
	if tot_ports:
		t_min, t_max = min(tot_ports), max(tot_ports)
		tot_p_lbl = f"{t_min} Kişilik" if t_min == t_max else f"{t_min}–{t_max} Kişilik"
	else:
		tot_p_lbl = f"{d_cnt} Kişilik"

	return {
		"diner_count": d_cnt,
		"portions_label": tot_p_lbl,
		"planned_meals_count": tot_meals,
		"items": rows_out,
		"estimated_total_tl": est_total_tl,
		"weeks": weeks_breakdown,
	}


def build_shopping_list_excel(shopping_data: dict[str, Any], year_month: str) -> bytes:
	"""Hem Aylık Toplam hem de 1. Hafta, 2. Hafta... ayrı sipariş sayfaları içeren Excel çalışma kitabı üretir."""
	df_all = pd.DataFrame(shopping_data.get("items") or [{"Bilgi": "Seçili dönemde malzemeli yemek planı bulunamadı"}])
	buf = io.BytesIO()
	with pd.ExcelWriter(buf, engine="openpyxl") as writer:
		df_all.to_excel(writer, sheet_name=f"Aylik_Toplam_{year_month}"[:31], index=False)
		for wk in (shopping_data.get("weeks") or []):
			w_num = int(wk.get("week_num") or 1)
			w_items = wk.get("items") or [{"Bilgi": f"{wk.get('week_label')}: Malzemeli planlı öğün bulunamadı"}]
			df_wk = pd.DataFrame(w_items)
			sh_nm = f"{w_num}_Hafta_{wk.get('start_date', '')[8:10]}_{wk.get('end_date', '')[8:10]}"[:31]
			df_wk.to_excel(writer, sheet_name=sh_nm, index=False)
	return buf.getvalue()


def delete_purchase_by_id(connect_db_fn: Callable[[], sqlite3.Connection], purchase_id: int) -> None:
	with connect_db_fn() as conn:
		ensure_cafeteria_tables(conn)
		prow = conn.execute("SELECT year_month FROM cafeteria_purchases WHERE id=?", (int(purchase_id),)).fetchone()
		if prow:
			_assert_period_unlocked_conn(conn, str(prow["year_month"] or ""))
		conn.execute("DELETE FROM cafeteria_purchases WHERE id=?", (int(purchase_id),))


PURCHASE_STAT_VIEWS: list[str] = [
	"📦 Ürün Bazlı Harcama, Miktar & Fiyat Özeti",
	"🗂️ Kategori Bazlı Gider Dağılımı",
	"🏪 Tedarikçi / Firma Karşılaştırması",
	"📅 Aylık Harcama & Gider Trendi",
	"📈 Ürün Birim Fiyat Değişimi (Enflasyon)",
	"🔎 Seçili Ürün Alım & Fiyat Geçmişi",
	"📆 Aylık Ortalama Kullanım & Ana Gıda İstatistiği",
	"📋 Sipariş Planlayıcı & Yıllık İhale Miktar Tahmini",
]


def compute_purchase_analytics(
	connect_db_fn: Callable[[], sqlite3.Connection],
	*,
	year_month: str | None = "Tümü",
	start_date: str | None = None,
	end_date: str | None = None,
	category: str | None = "Tümü",
	query_text: str = "",
	product_name: str = "",
) -> dict[str, Any]:
	"""Fatura ve kalem verilerinden seçilebilir ürün, kategori, ana gıda grubu, aylık ortalama tüketim ve fiyat istatistiklerini hesaplar."""
	purchases, items = get_purchases_and_items(
		connect_db_fn,
		year_month=year_month,
		start_date=start_date,
		end_date=end_date,
		category=category,
		query_text=query_text,
	)

	total_spend = round(sum(_safe_float(pr.get("total_amount"), 0.0) for pr in purchases), 2)
	subtotal_tl = round(sum(_safe_float(pr.get("subtotal_amount"), 0.0) for pr in purchases), 2)
	vat_tl = round(sum(_safe_float(pr.get("vat_amount"), 0.0) for pr in purchases), 2)
	pending_tl = round(sum(_safe_float(pr.get("total_amount"), 0.0) for pr in purchases if pr.get("payment_status") == "Vadeli / Bekliyor"), 2)
	paid_tl = round(max(0.0, total_spend - pending_tl), 2)
	inv_cnt = len(purchases)
	avg_inv_tl = round(total_spend / inv_cnt, 2) if inv_cnt > 0 else 0.0

	active_months_set = {
		str(pr.get("year_month") or str(pr.get("invoice_date") or "")[:7])[:7]
		for pr in purchases
		if str(pr.get("year_month") or pr.get("invoice_date") or "").strip()
	}
	active_months_n = max(1, len(active_months_set))
	inv_dates = sorted(str(pr.get("invoice_date") or "")[:10] for pr in purchases if pr.get("invoice_date"))

	# 1. Ürün Bazlı + Ana Gıda Grubu (İhale/Tüketim) + Ay×Kategori Matrisi Gruplama
	prod_groups: dict[tuple[str, str], dict[str, Any]] = {}
	canon_groups: dict[tuple[str, str], dict[str, Any]] = {}
	cat_groups: dict[str, dict[str, Any]] = {}
	month_cat_spend: dict[str, dict[str, float]] = {}
	sup_groups: dict[str, dict[str, Any]] = {}
	month_groups: dict[str, dict[str, Any]] = {}
	inf_groups: dict[tuple[str, str], list[dict[str, Any]]] = {}

	total_items_spend = 0.0
	for it in items:
		nm = str(it.get("item_name") or "").strip()
		if not nm:
			continue
		u_tp = _normalize_purchase_unit(it.get("unit_type") or "kg")
		cat_s = str(it.get("category") or "").strip()
		if cat_s not in PURCHASE_CATEGORIES or cat_s == "Diğer":
			cat_s = infer_purchase_category(nm, fallback=cat_s or "Diğer")
		qty = _safe_float(it.get("quantity"), 0.0)
		u_pr = _safe_float(it.get("unit_price"), 0.0)
		l_tot = _safe_float(it.get("line_total"), 0.0)
		u_cost = _safe_float(it.get("unit_cost"), round(l_tot / qty, 2) if qty > 0 else u_pr)
		c_nm = str(it.get("canonical_name") or "").strip()
		n_qty = _safe_float(it.get("net_qty"), 0.0)
		n_unit = str(it.get("net_unit") or "").strip()
		if not c_nm or n_qty <= 0 or not n_unit:
			c_nm, n_qty, n_unit = infer_canonical_product_and_pack(nm, qty, u_tp)
		n_u_cost = round(l_tot / n_qty, 2) if (n_qty > 0 and l_tot > 0) else u_cost
		pid = int(it.get("purchase_id") or 0)
		inv_dt = str(it.get("invoice_date") or "")[:10]
		ym_it = inv_dt[:7]
		total_items_spend += l_tot

		pk = (_tr_fold(nm), _tr_fold(u_tp))
		if pk not in prod_groups:
			prod_groups[pk] = {
				"item_name": nm,
				"category": cat_s,
				"unit_type": u_tp,
				"pids": set(),
				"total_qty": 0.0,
				"total_spend": 0.0,
				"weighted_num": 0.0,
				"unit_prices": [],
				"unit_costs": [],
				"latest_date": inv_dt,
				"latest_price": u_pr,
				"latest_cost": u_cost,
			}
		pg = prod_groups[pk]
		pg["pids"].add(pid)
		pg["total_qty"] += qty
		pg["total_spend"] += l_tot
		if u_pr > 0:
			pg["weighted_num"] += qty * u_pr
			pg["unit_prices"].append(u_pr)
			inf_groups.setdefault(pk, []).append(it)
		if u_cost > 0:
			pg["unit_costs"].append(u_cost)
		if (inv_dt >= pg["latest_date"]) and (u_pr > 0 or u_cost > 0):
			pg["latest_date"] = inv_dt
			if u_pr > 0:
				pg["latest_price"] = u_pr
			if u_cost > 0:
				pg["latest_cost"] = u_cost

		ck = (_tr_fold(c_nm), _tr_fold(n_unit))
		if ck not in canon_groups:
			canon_groups[ck] = {
				"canonical_name": c_nm,
				"cat_spend": {},
				"net_unit": n_unit,
				"pids": set(),
				"months": set(),
				"total_net_qty": 0.0,
				"total_spend": 0.0,
				"latest_date": inv_dt,
				"latest_net_cost": n_u_cost,
				"raw_names": set(),
			}
		cg = canon_groups[ck]
		cg["pids"].add(pid)
		if ym_it:
			cg["months"].add(ym_it)
		cg["total_net_qty"] += n_qty
		cg["total_spend"] += l_tot
		cg["cat_spend"][cat_s] = cg["cat_spend"].get(cat_s, 0.0) + max(l_tot, 0.01)
		cg["raw_names"].add(nm)
		if inv_dt >= cg["latest_date"] and n_u_cost > 0:
			cg["latest_date"] = inv_dt
			cg["latest_net_cost"] = n_u_cost

		if cat_s not in cat_groups:
			cat_groups[cat_s] = {"count": 0, "products": set(), "spend": 0.0}
		cat_groups[cat_s]["count"] += 1
		cat_groups[cat_s]["products"].add(_tr_fold(nm))
		cat_groups[cat_s]["spend"] += l_tot

		if ym_it:
			month_cat_spend.setdefault(ym_it, {})
			month_cat_spend[ym_it][cat_s] = month_cat_spend[ym_it].get(cat_s, 0.0) + l_tot

	product_summary: list[dict[str, Any]] = []
	for pg in prod_groups.values():
		up_list = pg["unit_prices"]
		uc_list = pg["unit_costs"]
		tq = pg["total_qty"]
		avg_p = round(pg["weighted_num"] / tq, 2) if (tq > 0 and pg["weighted_num"] > 0) else (round(sum(up_list) / len(up_list), 2) if up_list else 0.0)
		ts = round(pg["total_spend"], 2)
		avg_cost = round(ts / tq, 2) if (tq > 0 and ts > 0) else (round(sum(uc_list) / len(uc_list), 2) if uc_list else avg_p)
		product_summary.append({
			"Ürün Adı": pg["item_name"],
			"Kategori": pg["category"],
			"Birim": pg["unit_type"],
			"Alım Sayısı": len(pg["pids"]),
			"Toplam Miktar": round(tq, 2),
			"Aylık Ort. Miktar": round(tq / active_months_n, 2),
			"Ort. Birim Fiyat (₺)": avg_p,
			"Ort. Birim Maliyet (₺)": avg_cost,
			"Son Birim Maliyet (₺)": round(pg["latest_cost"], 2),
			"Min Fiyat (₺)": round(min(up_list), 2) if up_list else 0.0,
			"Max Fiyat (₺)": round(max(up_list), 2) if up_list else 0.0,
			"Son Birim Fiyat (₺)": round(pg["latest_price"], 2),
			"Toplam Harcama (₺)": ts,
			"Pay (%)": round((ts / total_items_spend) * 100.0, 1) if total_items_spend > 0 else 0.0,
		})
	product_summary.sort(key=lambda x: (-x["Toplam Harcama (₺)"], -x["Alım Sayısı"], x["Ürün Adı"]))

	canonical_summary: list[dict[str, Any]] = []
	for cg in canon_groups.values():
		tq_n = cg["total_net_qty"]
		ts_n = round(cg["total_spend"], 2)
		m_avg_qty = round(tq_n / active_months_n, 2)
		w_avg_qty = round(m_avg_qty / 4.33, 2)
		avg_nc = round(ts_n / tq_n, 2) if (tq_n > 0 and ts_n > 0) else round(cg["latest_net_cost"], 2)
		top_cat_c = max(cg["cat_spend"].items(), key=lambda kv: kv[1])[0] if cg["cat_spend"] else "Diğer"
		raw_preview = ", ".join(sorted(cg["raw_names"])[:4]) + ("…" if len(cg["raw_names"]) > 4 else "")
		canonical_summary.append({
			"Ana Gıda / İhale Kalemi": cg["canonical_name"],
			"Kategori": top_cat_c,
			"Net Birim": cg["net_unit"],
			"Alım Sayısı": len(cg["pids"]),
			"Alım Ayı": len(cg["months"]),
			"Toplam Net Miktar": round(tq_n, 2),
			"Aylık Ort. Miktar": m_avg_qty,
			"Haftalık Ort. Miktar": w_avg_qty,
			"Ort. Birim Maliyet (₺)": avg_nc,
			"Son Birim Maliyet (₺)": round(cg["latest_net_cost"] or avg_nc, 2),
			"Aylık Ort. Harcama (₺)": round(ts_n / active_months_n, 2),
			"Toplam Harcama (₺)": ts_n,
			"Pay (%)": round((ts_n / total_items_spend) * 100.0, 1) if total_items_spend > 0 else 0.0,
			"İçerdiği Kalemler": raw_preview,
		})
	canonical_summary.sort(key=lambda x: (-x["Toplam Harcama (₺)"], x["Ana Gıda / İhale Kalemi"]))

	category_summary = [
		{
			"Kategori": c_nm,
			"Kalem Sayısı": cd["count"],
			"Farklı Ürün": len(cd["products"]),
			"Toplam Harcama (₺)": round(cd["spend"], 2),
			"Aylık Ort. (₺)": round(cd["spend"] / active_months_n, 2),
			"Pay (%)": round((cd["spend"] / total_items_spend) * 100.0, 1) if total_items_spend > 0 else 0.0,
		}
		for c_nm, cd in cat_groups.items()
	]
	category_summary.sort(key=lambda x: (-x["Toplam Harcama (₺)"], x["Kategori"]))

	used_cats_sorted = [c["Kategori"] for c in category_summary]
	month_category_matrix: list[dict[str, Any]] = []
	for ym_k in sorted(month_cat_spend.keys()):
		cd_m = month_cat_spend[ym_k]
		row_m: dict[str, Any] = {"Ay": ym_k, "Dönem": _fmt_ym(ym_k)}
		tot_m = 0.0
		for cat_k in used_cats_sorted:
			v_mc = round(cd_m.get(cat_k, 0.0), 2)
			row_m[cat_k] = v_mc
			tot_m += v_mc
		row_m["Toplam (₺)"] = round(tot_m, 2)
		month_category_matrix.append(row_m)

	for pr in purchases:
		sup_nm = str(pr.get("supplier_name") or "").strip() or "Tedarikçi Belirtilmemiş"
		sup_k = _tr_fold(sup_nm)
		if sup_k not in sup_groups:
			sup_groups[sup_k] = {"name": sup_nm, "inv_cnt": 0, "item_cnt": 0, "paid": 0.0, "pend": 0.0, "tot": 0.0}
		sg = sup_groups[sup_k]
		amt = _safe_float(pr.get("total_amount"), 0.0)
		sg["inv_cnt"] += 1
		sg["item_cnt"] += int(pr.get("item_count") or len(pr.get("items") or []))
		sg["tot"] += amt
		if pr.get("payment_status") == "Vadeli / Bekliyor":
			sg["pend"] += amt
		else:
			sg["paid"] += amt

		ym_k = str(pr.get("year_month") or str(pr.get("invoice_date") or "")[:7])[:7]
		if ym_k:
			if ym_k not in month_groups:
				month_groups[ym_k] = {"inv_cnt": 0, "item_cnt": 0, "paid": 0.0, "pend": 0.0, "tot": 0.0}
			mg = month_groups[ym_k]
			mg["inv_cnt"] += 1
			mg["item_cnt"] += int(pr.get("item_count") or len(pr.get("items") or []))
			mg["tot"] += amt
			if pr.get("payment_status") == "Vadeli / Bekliyor":
				mg["pend"] += amt
			else:
				mg["paid"] += amt

	supplier_summary = [
		{
			"Tedarikçi / Firma": sg["name"],
			"Fatura Sayısı": sg["inv_cnt"],
			"Kalem Sayısı": sg["item_cnt"],
			"Ödenen (₺)": round(sg["paid"], 2),
			"Vadeli (₺)": round(sg["pend"], 2),
			"Toplam Harcama (₺)": round(sg["tot"], 2),
			"Ort. Fatura (₺)": round(sg["tot"] / sg["inv_cnt"], 2) if sg["inv_cnt"] > 0 else 0.0,
		}
		for sg in sup_groups.values()
	]
	supplier_summary.sort(key=lambda x: (-x["Toplam Harcama (₺)"], x["Tedarikçi / Firma"]))

	monthly_trend = [
		{
			"Ay": ym_k,
			"Dönem": _fmt_ym(ym_k),
			"Fatura Sayısı": mg["inv_cnt"],
			"Kalem Sayısı": mg["item_cnt"],
			"Ödenen (₺)": round(mg["paid"], 2),
			"Vadeli (₺)": round(mg["pend"], 2),
			"Toplam Harcama (₺)": round(mg["tot"], 2),
		}
		for ym_k, mg in sorted(month_groups.items())
	]

	price_changes: list[dict[str, Any]] = []
	for (_, _), lst in inf_groups.items():
		if len(lst) < 2:
			continue
		lst_ord = sorted(lst, key=lambda x: (str(x.get("invoice_date") or ""), int(x.get("id") or 0)), reverse=True)
		latest, prev = lst_ord[0], lst_ord[1]
		p_new, p_old = _safe_float(latest.get("unit_price"), 0.0), _safe_float(prev.get("unit_price"), 0.0)
		if p_old <= 0 or abs(p_new - p_old) < 0.01:
			continue
		pct = round(((p_new - p_old) / p_old) * 100.0, 1)
		price_changes.append({
			"Ürün": latest["item_name"],
			"Birim": latest["unit_type"],
			"Önceki Fiyat (₺)": round(p_old, 2),
			"Önceki Tarih": prev.get("invoice_date") or "",
			"Son Fiyat (₺)": round(p_new, 2),
			"Son Tarih": latest.get("invoice_date") or "",
			"Değişim (%)": pct,
		})
	price_changes.sort(key=lambda x: abs(x["Değişim (%)"]), reverse=True)

	product_options = sorted({str(it.get("item_name") or "").strip() for it in items if str(it.get("item_name") or "").strip()})
	chosen_prod = str(product_name or "").strip() or (product_summary[0]["Ürün Adı"] if product_summary else "")
	chosen_fold = _tr_fold(chosen_prod)
	product_history = [
		{
			"Tarih": it.get("invoice_date") or "",
			"Fatura Adı": str(it.get("invoice_name") or "").strip() or _format_tr_date(it.get("invoice_date")),
			"Fatura No": it.get("invoice_no") or "—",
			"Tedarikçi": it.get("supplier_name") or "—",
			"Miktar": it.get("quantity") or 0.0,
			"Birim": it.get("unit_type") or "",
			"Birim Fiyat (₺)": it.get("unit_price") or 0.0,
			"KDV (%)": it.get("vat_rate") or 0.0,
			"Birim Maliyet (₺)": it.get("unit_cost") or 0.0,
			"Toplam (₺)": it.get("line_total") or 0.0,
		}
		for it in sorted(items, key=lambda x: (str(x.get("invoice_date") or ""), int(x.get("id") or 0)))
		if chosen_fold and _tr_fold(it.get("item_name")) == chosen_fold
	]

	return {
		"summary": {
			"invoice_count": inv_cnt,
			"item_row_count": len(items),
			"distinct_products": len({r["Ürün Adı"] for r in product_summary}),
			"distinct_canonical": len(canonical_summary),
			"distinct_suppliers": len(supplier_summary),
			"active_months": active_months_n,
			"subtotal_tl": subtotal_tl,
			"vat_tl": vat_tl,
			"total_spend_tl": total_spend,
			"paid_total_tl": paid_tl,
			"pending_total_tl": pending_tl,
			"avg_invoice_tl": avg_inv_tl,
			"top_product_name": product_summary[0]["Ürün Adı"] if product_summary else "—",
			"top_product_spend": product_summary[0]["Toplam Harcama (₺)"] if product_summary else 0.0,
			"top_supplier_name": supplier_summary[0]["Tedarikçi / Firma"] if supplier_summary else "—",
			"top_supplier_spend": supplier_summary[0]["Toplam Harcama (₺)"] if supplier_summary else 0.0,
			"category_totals": {r["Kategori"]: r["Toplam Harcama (₺)"] for r in category_summary},
		},
		"period_meta": {
			"active_months": active_months_n,
			"months": sorted(active_months_set),
			"min_date": inv_dates[0] if inv_dates else "",
			"max_date": inv_dates[-1] if inv_dates else "",
		},
		"product_summary": product_summary,
		"canonical_summary": canonical_summary,
		"category_summary": category_summary,
		"month_category_matrix": month_category_matrix,
		"supplier_summary": supplier_summary,
		"monthly_trend": monthly_trend,
		"price_changes": price_changes,
		"product_options": product_options,
		"selected_product": chosen_prod,
		"product_history": product_history,
	}


def build_procurement_and_tender_plan(
	analytics: dict[str, Any],
	*,
	period_months: float = 12.0,
	qty_margin_pct: float = 10.0,
	price_inflation_pct: float = 0.0,
	category_filter: str = "Tümü",
	use_canonical: bool = True,
) -> dict[str, Any]:
	"""
	Geçmiş fatura tüketim ortalamalarına göre haftalık/aylık sipariş planı veya
	9 / 12 aylık yıllık ihale teknik miktar & yaklaşık maliyet cetveli oluşturur.
	"""
	pm_val = max(0.1, float(period_months or 12.0))
	qm = float(qty_margin_pct or 0.0)
	pi = float(price_inflation_pct or 0.0)
	src_rows = analytics.get("canonical_summary" if use_canonical else "product_summary") or []
	active_months_n = int((analytics.get("summary") or {}).get("active_months") or 1)

	plan_rows: list[dict[str, Any]] = []
	cat_budgets: dict[str, float] = {}
	tot_budget = 0.0

	for r in src_rows:
		cat_r = str(r.get("Kategori") or "Diğer")
		if category_filter and category_filter != "Tümü" and cat_r != category_filter:
			continue
		name_r = str(r.get("Ana Gıda / İhale Kalemi") or r.get("Ürün Adı") or "").strip()
		unit_r = str(r.get("Net Birim") or r.get("Birim") or "kg").strip()
		m_avg = _safe_float(r.get("Aylık Ort. Miktar"), 0.0)
		w_avg = round(m_avg / 4.33, 2)
		latest_cost = _safe_float(r.get("Son Birim Maliyet (₺)"), _safe_float(r.get("Ort. Birim Maliyet (₺)"), 0.0))

		base_need = round(m_avg * pm_val, 2)
		target_qty = round(base_need * (1.0 + qm / 100.0), 2)
		target_up = round(latest_cost * (1.0 + pi / 100.0), 2)
		est_budget = round(target_qty * target_up, 2)
		qty_9m = round(m_avg * 9.0 * (1.0 + qm / 100.0), 2)
		qty_12m = round(m_avg * 12.0 * (1.0 + qm / 100.0), 2)

		tot_budget += est_budget
		cat_budgets[cat_r] = round(cat_budgets.get(cat_r, 0.0) + est_budget, 2)
		plan_rows.append({
			"Gıda Kalemi / Ürün": name_r,
			"Kategori": cat_r,
			"Birim": unit_r,
			"Aylık Ort. Tüketim": m_avg,
			"Haftalık Ort.": w_avg,
			"Dönem Baz İhtiyacı": base_need,
			f"Sipariş / İhale (+%{qm:g})": target_qty,
			"9 Aylık Eğitim (Marjlı)": qty_9m,
			"12 Aylık Yıllık (Marjlı)": qty_12m,
			"Hedef Birim Fiyat (₺)": target_up,
			"Tahmini Tutar (₺)": est_budget,
		})

	by_cat = [
		{"Kategori": k, "Tahmini Bütçe (₺)": v, "Pay (%)": round((v / tot_budget) * 100.0, 1) if tot_budget > 0 else 0.0}
		for k, v in sorted(cat_budgets.items(), key=lambda kv: -kv[1])
	]
	headline_lines = [
		f"**{pr['Gıda Kalemi / Ürün']}**: Aylık ort. `{pr['Aylık Ort. Tüketim']:g} {pr['Birim']}` · "
		f"9 Aylık Eğitim: `{pr['9 Aylık Eğitim (Marjlı)']:g} {pr['Birim']}` · "
		f"12 Aylık İhale: `{pr['12 Aylık Yıllık (Marjlı)']:g} {pr['Birim']}` (~{pr['Tahmini Tutar (₺)']:,.0f} ₺)"
		for pr in plan_rows[:8]
	]
	return {
		"rows": plan_rows,
		"by_category": by_cat,
		"headline_lines": headline_lines,
		"summary": {
			"active_months": active_months_n,
			"period_months": pm_val,
			"qty_margin_pct": qm,
			"price_inflation_pct": pi,
			"item_count": len(plan_rows),
			"total_budget_tl": round(tot_budget, 2),
		},
	}


def build_tender_and_order_plan_excel(
	plan_data: dict[str, Any],
	period_label: str = "",
	school_meta: dict[str, str] | None = None,
) -> bytes:
	"""Sipariş planı ve yıllık ihale miktar/yaklaşık maliyet cetvelini kurumsal 2 sekmeli Excel (.xlsx) olarak üretir."""
	import openpyxl
	from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
	from openpyxl.utils import get_column_letter

	wb = openpyxl.Workbook()
	ws1 = wb.active
	ws1.title = "Siparis_ve_Ihale_Cetveli"
	school_up = _tr_upper(str((school_meta or {}).get("school_name") or "OKUL / KURUM YEMEKHANESİ").strip())
	rows = plan_data.get("rows") or []
	headers = list(rows[0].keys()) if rows else [
		"Gıda Kalemi / Ürün", "Kategori", "Birim", "Aylık Ort. Tüketim",
		"Dönem Baz İhtiyacı", "Sipariş / İhale", "9 Aylık Eğitim (Marjlı)", "12 Aylık Yıllık (Marjlı)",
		"Hedef Birim Fiyat (₺)", "Tahmini Tutar (₺)",
	]
	_apply_school_sheet_banner(ws1, school_up, f"SİPARİŞ PLANI VE YILLIK İHALE MİKTAR CETVELİ — {_tr_upper(period_label or '12 AYLIK')}", len(headers))
	hdr_fill = PatternFill("solid", fgColor="0F766E")
	hdr_font = Font(color="FFFFFF", bold=True, size=9.5)
	thin = Side(style="thin", color="94A3B8")
	brd = Border(left=thin, right=thin, top=thin, bottom=thin)

	for ci, hl in enumerate(headers, start=1):
		c = ws1.cell(row=4, column=ci, value=hl)
		c.fill = hdr_fill
		c.font = hdr_font
		c.border = brd
		c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

	r_idx = 5
	for r in rows:
		for ci, k in enumerate(headers, start=1):
			cc = ws1.cell(row=r_idx, column=ci, value=r.get(k))
			cc.border = brd
			if ci >= 4:
				cc.number_format = "#,##0.00"
		r_idx += 1

	sm = plan_data.get("summary") or {}
	ws1.cell(row=r_idx, column=1, value="TOPLAM YAKLAŞIK MALİYET (₺)").font = Font(bold=True)
	tot_c = ws1.cell(row=r_idx, column=len(headers), value=float(sm.get("total_budget_tl") or 0.0))
	tot_c.font = Font(bold=True, color="0F766E")
	tot_c.number_format = "#,##0.00"
	for ci in range(1, len(headers) + 1):
		ws1.column_dimensions[get_column_letter(ci)].width = 26 if ci <= 2 else 17

	ws2 = wb.create_sheet("Kategori_Butce_Ozeti")
	_apply_school_sheet_banner(ws2, school_up, "KATEGORİ BAZLI İHALE / SİPARİŞ BÜTÇE ÖZETİ", 3)
	for ci, hl in enumerate(["Kategori", "Tahmini Bütçe (₺)", "Pay (%)"], start=1):
		c = ws2.cell(row=4, column=ci, value=hl)
		c.fill = hdr_fill
		c.font = hdr_font
		c.border = brd
	for ri2, cr in enumerate(plan_data.get("by_category") or [], start=5):
		ws2.cell(row=ri2, column=1, value=cr["Kategori"]).border = brd
		c2 = ws2.cell(row=ri2, column=2, value=cr["Tahmini Bütçe (₺)"])
		c2.border = brd
		c2.number_format = "#,##0.00"
		ws2.cell(row=ri2, column=3, value=cr["Pay (%)"]).border = brd
	ws2.column_dimensions["A"].width = 28
	ws2.column_dimensions["B"].width = 20
	ws2.column_dimensions["C"].width = 14

	buf = io.BytesIO()
	wb.save(buf)
	return buf.getvalue()


def build_tender_summary_docx(
	plan_data: dict[str, Any],
	period_label: str = "",
	school_meta: dict[str, str] | None = None,
) -> bytes:
	"""İhale veya dönemsel satın alma planı için resmi A4 Word (.docx) yaklaşık miktar & bütçe raporu üretir."""
	import docx
	from docx.enum.text import WD_ALIGN_PARAGRAPH
	from docx.shared import Cm, Pt, RGBColor

	doc = docx.Document()
	sec = doc.sections[0]
	sec.top_margin, sec.bottom_margin = Cm(1.4), Cm(1.4)
	sec.left_margin, sec.right_margin = Cm(1.5), Cm(1.5)

	meta = dict(school_meta or {})
	school_up = _tr_upper(str(meta.get("school_name") or "OKUL / KURUM YEMEKHANESİ").strip())
	p_hd = doc.add_paragraph()
	p_hd.alignment = WD_ALIGN_PARAGRAPH.CENTER
	r1 = p_hd.add_run(f"{school_up}\n")
	r1.bold = True
	r1.font.size = Pt(13)
	r1.font.color.rgb = RGBColor(15, 118, 110)
	r2 = p_hd.add_run(f"SİPARİŞ PLANI VE YILLIK İHALE İHTİYAÇ MİKTARI CETVELİ ({_tr_upper(period_label or '12 AYLIK')})")
	r2.bold = True
	r2.font.size = Pt(10.5)

	sm = plan_data.get("summary") or {}
	doc.add_paragraph(
		f"Baz Alınan Geçmiş Ay Sayısı: {sm.get('active_months', 1)} ay · "
		f"Planlama Süresi: {sm.get('period_months', 12):g} ay · "
		f"Güvenlik Payı: +%{sm.get('qty_margin_pct', 0):g} · "
		f"Fiyat Artış Payı: +%{sm.get('price_inflation_pct', 0):g} · "
		f"Toplam Yaklaşık Maliyet: {float(sm.get('total_budget_tl') or 0.0):,.2f} ₺"
	).runs[0].font.size = Pt(9.5)

	rows = plan_data.get("rows") or []
	if rows:
		cols = list(rows[0].keys())
		show_cols = [c for c in cols if c not in ("Dönem Baz İhtiyacı",)]
		tbl = doc.add_table(rows=1, cols=len(show_cols))
		tbl.style = "Table Grid"
		for idx, c_lbl in enumerate(show_cols):
			run = tbl.rows[0].cells[idx].paragraphs[0].add_run(c_lbl)
			run.bold = True
			run.font.size = Pt(8)
		for row_d in rows:
			cells = tbl.add_row().cells
			for idx, c_lbl in enumerate(show_cols):
				val = row_d.get(c_lbl, "")
				txt = f"{val:,.2f}" if isinstance(val, (int, float)) and "Tutar" in c_lbl else str(val)
				run = cells[idx].paragraphs[0].add_run(txt)
				run.font.size = Pt(8)

	buf = io.BytesIO()
	doc.save(buf)
	return buf.getvalue()



def build_purchase_analytics_excel(analytics: dict[str, Any], period_label: str = "") -> bytes:
	"""Seçilen dönemdeki fatura ve ürün istatistiklerini çok sekmeli Excel (.xlsx) dosyası olarak üretir."""
	sm = analytics.get("summary") or {}
	df_kpi = pd.DataFrame([
		{"Gösterge": "Analiz Dönemi", "Değer": period_label or "Tüm Tarihler"},
		{"Gösterge": "Toplam Fatura Sayısı", "Değer": sm.get("invoice_count", 0)},
		{"Gösterge": "Toplam Ürün Kalemi Satırı", "Değer": sm.get("item_row_count", 0)},
		{"Gösterge": "Farklı Ürün Çeşidi", "Değer": sm.get("distinct_products", 0)},
		{"Gösterge": "Ana Gıda / İhale Grubu Sayısı", "Değer": sm.get("distinct_canonical", 0)},
		{"Gösterge": "Aktif Alım Ayı", "Değer": sm.get("active_months", 1)},
		{"Gösterge": "Tedarikçi Sayısı", "Değer": sm.get("distinct_suppliers", 0)},
		{"Gösterge": "Toplam Harcama (₺)", "Değer": sm.get("total_spend_tl", 0.0)},
		{"Gösterge": "Ortalama Fatura Tutarı (₺)", "Değer": sm.get("avg_invoice_tl", 0.0)},
		{"Gösterge": "En Çok Harcanan Ürün", "Değer": f"{sm.get('top_product_name', '—')} ({sm.get('top_product_spend', 0.0):,.2f} ₺)"},
	])
	df_prod = pd.DataFrame(analytics.get("product_summary") or [{"Bilgi": "Ürün verisi yok"}])
	df_canon = pd.DataFrame(analytics.get("canonical_summary") or [{"Bilgi": "Ana gıda grubu verisi yok"}])
	df_cat = pd.DataFrame(analytics.get("category_summary") or [{"Bilgi": "Kategori verisi yok"}])
	df_mc = pd.DataFrame(analytics.get("month_category_matrix") or [{"Bilgi": "Aylık kategori matrisi yok"}])
	df_sup = pd.DataFrame(analytics.get("supplier_summary") or [{"Bilgi": "Tedarikçi verisi yok"}])
	df_mon = pd.DataFrame(analytics.get("monthly_trend") or [{"Bilgi": "Aylık trend verisi yok"}])
	df_inf = pd.DataFrame(analytics.get("price_changes") or [{"Bilgi": "Fiyat değişimi verisi yok"}])

	buf = io.BytesIO()
	with pd.ExcelWriter(buf, engine="openpyxl") as writer:
		df_kpi.to_excel(writer, sheet_name="Ozet_KPI", index=False)
		df_prod.to_excel(writer, sheet_name="Urun_Bazli", index=False)
		df_cat.to_excel(writer, sheet_name="Kategori_Bazli", index=False)
		df_sup.to_excel(writer, sheet_name="Tedarikci_Analizi", index=False)
		df_mon.to_excel(writer, sheet_name="Aylik_Trend", index=False)
		df_inf.to_excel(writer, sheet_name="Fiyat_Degisimi", index=False)
	return buf.getvalue()


def get_purchase_available_months(connect_db_fn: Callable[[], sqlite3.Connection]) -> list[str]:
	"""Kayıtlı fatura bulunan tüm ayları (YYYY-MM) azalan sırada döndürür."""
	months: list[str] = []
	try:
		with connect_db_fn() as conn:
			ensure_cafeteria_tables(conn)
			rows = conn.execute(
				"SELECT DISTINCT year_month FROM cafeteria_purchases WHERE TRIM(COALESCE(year_month, '')) != '' ORDER BY year_month DESC"
			).fetchall()
			for r in rows:
				ym_s = str(r[0] or "").strip()[:7]
				if re.match(r"^\d{4}-\d{2}$", ym_s) and ym_s not in months:
					months.append(ym_s)
	except Exception:
		pass
	return months


def _parse_flexible_date_iso(raw_val: Any) -> str:
	"""DD.MM.YYYY, DD / MM / YYYY, DD.MM.YY, YYYY-MM-DD veya metin içi tarihi YYYY-AA-GG stringine çevirir."""
	if raw_val is None:
		return ""
	if isinstance(raw_val, datetime):
		return raw_val.date().isoformat()
	if isinstance(raw_val, date):
		return raw_val.isoformat()
	s = str(raw_val).strip()
	if not s or s.lower() in {"nan", "none", "nat", "-"}:
		return ""
	s_norm = re.sub(r"\s*([./-])\s*", r"\1", s)
	m_iso = re.search(r"\b(\d{4})-(\d{1,2})-(\d{1,2})\b", s_norm)
	if m_iso:
		try:
			return date(int(m_iso.group(1)), int(m_iso.group(2)), int(m_iso.group(3))).isoformat()
		except Exception:
			pass
	m_tr = re.search(r"\b(\d{1,2})[./-](\d{1,2})[./-](\d{2,4})\b", s_norm)
	if m_tr:
		try:
			dd, mm, yy = int(m_tr.group(1)), int(m_tr.group(2)), int(m_tr.group(3))
			if yy < 100:
				yy += 2000
			return date(yy, mm, dd).isoformat()
		except Exception:
			return ""
	return ""


def _read_tabular_sheets_with_names(file_bytes: bytes, file_name: str = "") -> list[tuple[str, list[list[str]]]]:
	"""Excel (.xlsx) sekmelerini sekme adıyla birlikte veya CSV/TSV/Pipe metnini satır listeleri olarak okur."""
	fn = str(file_name or "").lower()
	is_csv = fn.endswith(".csv") or (not fn.endswith(".xlsx") and not file_bytes[:2] == b"PK")
	if not is_csv:
		try:
			import openpyxl
			wb = openpyxl.load_workbook(io.BytesIO(file_bytes), data_only=True)
			try:
				sheets: list[tuple[str, list[list[str]]]] = []
				for ws in wb.worksheets:
					rows_s = [
						["" if v is None else (v.strftime("%d.%m.%Y") if isinstance(v, (date, datetime)) else str(v).strip()) for v in row]
						for row in ws.iter_rows(values_only=True)
					]
					if rows_s:
						sheets.append((str(ws.title or "").strip(), rows_s))
				if sheets:
					return sheets
			finally:
				wb.close()
		except Exception:
			pass
	# CSV / metin geri dönüşümü
	for enc in ("utf-8-sig", "utf-8", "cp1254", "latin-1"):
		try:
			txt = file_bytes.decode(enc)
			break
		except Exception:
			txt = ""
	if not txt:
		return []
	sample_lines = [ln for ln in txt.splitlines()[:15] if ln.strip()]
	delim = ","
	if sample_lines:
		first_chunk = "\n".join(sample_lines)
		pipe_n = first_chunk.count("|")
		semi_n = first_chunk.count(";")
		tab_n = first_chunk.count("\t")
		comma_n = first_chunk.count(",")
		if pipe_n >= 2 and pipe_n >= max(semi_n, tab_n, comma_n):
			delim = "|"
		elif tab_n > semi_n and tab_n > comma_n:
			delim = "\t"
		elif semi_n >= comma_n and semi_n > 0:
			delim = ";"
	rows_c = [[str(c or "").strip() for c in r] for r in csv.reader(io.StringIO(txt), delimiter=delim)]
	return [("", rows_c)] if rows_c else []


def _read_tabular_sheets_from_bytes(file_bytes: bytes, file_name: str = "") -> list[list[list[str]]]:
	"""Excel (.xlsx) çalışma kitabının sayfalarını veya CSV metnini satır listeleri olarak okur."""
	return [rows for _, rows in _read_tabular_sheets_with_names(file_bytes, file_name)]


def _apply_school_sheet_banner(ws: Any, school_title: str, subtitle: str, col_count: int) -> None:
	"""Verilen OpenPyXL çalışma sayfasının ilk 3 satırına kurumsal başlık antetini yazar."""
	from openpyxl.styles import Alignment, Font, PatternFill
	max_c = max(2, col_count)
	ws.cell(row=1, column=1, value=school_title)
	ws.cell(row=2, column=1, value=subtitle)
	ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_c)
	ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max_c)
	b_fill = PatternFill("solid", fgColor="0F766E")
	s_fill = PatternFill("solid", fgColor="F0FDFA")
	ws.cell(row=1, column=1).font = Font(color="FFFFFF", bold=True, size=12)
	ws.cell(row=1, column=1).fill = b_fill
	ws.cell(row=1, column=1).alignment = Alignment(horizontal="center", vertical="center")
	ws.cell(row=2, column=1).font = Font(color="0F766E", bold=True, size=10.5)
	ws.cell(row=2, column=1).fill = s_fill
	ws.cell(row=2, column=1).alignment = Alignment(horizontal="center", vertical="center")


def _write_school_signers_to_ws(ws: Any, start_row: int, target_col: int, signers: list[tuple[str, str]]) -> None:
	"""Kurumsal Excel sayfalarının altına isim ve ünvan imza bloklarını yazar."""
	from openpyxl.styles import Alignment, Font
	active = [(r, p) for r, p in signers if (r or p)]
	if not active:
		return
	if len(active) == 1:
		col_positions = [max(1, target_col)]
	else:
		step = max(1, (max(len(active), target_col) - 1) // max(1, len(active) - 1))
		col_positions = [1 + idx * step for idx in range(len(active))]
	for (r_lbl, p_nm), c_idx in zip(active, col_positions):
		c1 = ws.cell(row=start_row, column=c_idx, value=p_nm or "........................")
		c2 = ws.cell(row=start_row + 1, column=c_idx, value=r_lbl)
		c1.font = Font(bold=True, size=10, color="0F172A")
		c2.font = Font(italic=True, size=9.5, color="475569")
		c1.alignment = Alignment(horizontal="center")
		c2.alignment = Alignment(horizontal="center")


def _tr_upper(txt: Any) -> str:
	return str(txt or "").replace("i", "İ").replace("ı", "I").upper()


def build_school_menu_workbook_excel(
	connect_db_fn: Callable[[], sqlite3.Connection],
	year_month: str,
	*,
	school_meta: dict[str, str] | None = None,
) -> bytes:
	"""Resmi kurum başlığı, 1./2./3.+ çeşit sütunları, Kalori/Alerjen Bilgi Tablosu ve Menü Analizi içeren 3 sekmeli Excel (.xlsx) üretir."""
	import openpyxl
	from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
	from openpyxl.utils import get_column_letter

	ym = str(year_month or date.today().strftime("%Y-%m"))[:7]
	yy, mm = [int(x) for x in ym.split("-")]
	month_up = _tr_upper(TR_MONTH_NAMES.get(mm, str(mm)))

	meta = dict(school_meta or {})
	if not meta:
		try:
			with connect_db_fn() as conn:
				for sr in conn.execute("SELECT key, value FROM app_settings").fetchall():
					meta[str(sr["key"])] = str(sr["value"])
		except Exception:
			pass

	school_up = _tr_upper(str(meta.get("school_name") or "OKUL / KURUM YEMEKHANESİ").strip())
	sched = parse_service_schedule_from_cfg(meta)
	slots = sched["active_meal_slots"] or ["Öğle Yemeği"]
	plans = get_menu_plans_for_month(connect_db_fn, ym)
	days_info = get_month_workdays_info(connect_db_fn, ym, include_weekends=any(wd >= 5 for wd in sched["weekdays_set"]))
	dishes = get_all_dishes(connect_db_fn)

	planned_entries: list[tuple[dict[str, Any], str, dict[str, Any]]] = []
	for d in days_info:
		for sl in slots:
			rec = plans.get((d["date_iso"], sl))
			if rec and rec.get("dish_names"):
				planned_entries.append((d, sl, rec))

	ram_xl_map = (
		get_ramazan_times_for_dates(connect_db_fn, sched["ramazan_province"], [d["date_iso"] for d, _, _ in planned_entries])
		if sched["ramazan_mode"] and planned_entries
		else {}
	)

	wb = openpyxl.Workbook()
	ws1 = wb.active
	ws1.title = "Yemek_Listesi"

	max_dishes = max([3] + [len(r.get("dish_names") or []) for _, _, r in planned_entries])
	multi_slot = len(slots) > 1
	if multi_slot:
		headers1 = ["Hafta", "Tarih / Gün"]
		for sl in slots:
			headers1.extend([f"{sl} — Yemekler", f"{sl} — Kalori & Karb.", f"{sl} — Alerjen"])
	else:
		headers1 = (
			["Hafta", "Tarih", "Gün"]
			+ [f"{i}. Çeşit" for i in range(1, max_dishes + 1)]
			+ ["Tahmini Enerji (kcal)", "Karbonhidrat (g)", "Günlük Alerjen Notu"]
		)
	_apply_school_sheet_banner(ws1, school_up, f"{month_up} {yy} YEMEK LİSTESİ", len(headers1))

	hdr_fill = PatternFill("solid", fgColor="0F766E")
	hdr_font = Font(color="FFFFFF", bold=True, size=10)
	thin = Side(style="thin", color="94A3B8")
	brd = Border(left=thin, right=thin, top=thin, bottom=thin)
	for ci, h_lbl in enumerate(headers1, start=1):
		hc = ws1.cell(row=4, column=ci, value=h_lbl)
		hc.fill = hdr_fill
		hc.font = hdr_font
		hc.border = brd
		hc.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

	# Hafta aralığı etiketleri (ör: "1. Hafta (2-6 Kasım)")
	week_bounds: dict[int, list[int]] = {}
	for d, _, _ in planned_entries:
		week_bounds.setdefault(int(d["iso_week"]), []).append(int(d["day_num"]))
	ordered_wks = list(dict.fromkeys(int(d["iso_week"]) for d, _, _ in planned_entries))
	wk_label_map: dict[int, str] = {}
	for wi, iwk in enumerate(ordered_wks, start=1):
		nums = week_bounds[iwk]
		d_rng = f"{min(nums)}-{max(nums)} {TR_MONTH_NAMES[mm]}" if min(nums) != max(nums) else f"{min(nums)} {TR_MONTH_NAMES[mm]}"
		wk_label_map[iwk] = f"{wi}. Hafta ({d_rng})"

	unique_planned_days: list[dict[str, Any]] = []
	seen_p_iso: set[str] = set()
	for d, _, _ in planned_entries:
		if d["date_iso"] not in seen_p_iso:
			seen_p_iso.add(d["date_iso"])
			unique_planned_days.append(d)

	day_styles, _ = _build_week_day_style_map(
		unique_planned_days,
		color_tone=meta.get("cafeteria_menu_color_tone"),
	)

	def _short_allergen_list(als: list[str]) -> str:
		out_a = []
		for a in als:
			if "Gluten" in a:
				out_a.append("Gluten")
			elif "Süt" in a:
				out_a.append("Süt Ürünü")
			else:
				out_a.append(a)
		return ", ".join(dict.fromkeys(out_a))

	cur_row = 5
	wk_energy_totals: dict[str, list[float]] = {}
	kcal_vals: list[float] = []
	if multi_slot:
		for d in unique_planned_days:
			d_iso = d["date_iso"]
			wk_txt = wk_label_map.get(int(d["iso_week"]), "1. Hafta")
			rt_x = ram_xl_map.get(d_iso)
			ram_sub_xl = f"\nSahur: {rt_x['sahur']} · İftar: {rt_x['iftar']}" if rt_x else ""
			dt_val_xl = f"{d['day_num']:02d}.{mm:02d}.{yy} {d['weekday_name']}{ram_sub_xl}"
			row_vals: list[Any] = [wk_txt, dt_val_xl]
			day_tot_k = 0.0
			for sl in slots:
				rec = plans.get((d_iso, sl))
				if rec and rec.get("dish_names"):
					kv = round(_safe_float(rec.get("total_kcal"), 0.0), 1)
					cv = round(_safe_float(rec.get("total_carbs_g"), 0.0), 1)
					day_tot_k += kv
					row_vals.extend([
						" · ".join(rec.get("dish_names") or []),
						f"{kv:g} kcal / {cv:g}g Karb." if (kv > 0 or cv > 0) else "—",
						_short_allergen_list(rec.get("allergens") or []) or "Yok",
					])
				else:
					row_vals.extend(["—", "—", "—"])
			if day_tot_k > 0:
				kcal_vals.append(day_tot_k)
				wk_energy_totals.setdefault(wk_txt, []).append(day_tot_k)
			else:
				wk_energy_totals.setdefault(wk_txt, [])
			st = day_styles.get(d_iso, {})
			r_fill = PatternFill("solid", fgColor=st.get("bg_word", "FFFFFF"))
			for ci, rv in enumerate(row_vals, start=1):
				cc = ws1.cell(row=cur_row, column=ci, value=rv)
				cc.fill = r_fill
				cc.border = brd
				cc.font = Font(color=st.get("date_fg_hex", "0F172A").lstrip("#"), bold=(ci <= 2), size=9.5)
				cc.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
			cur_row += 1
	else:
		for d, sl, rec in planned_entries:
			wk_txt = wk_label_map.get(int(d["iso_week"]), "1. Hafta")
			kv = round(_safe_float(rec.get("total_kcal"), 0.0), 1)
			cv = round(_safe_float(rec.get("total_carbs_g"), 0.0), 1)
			if kv > 0:
				kcal_vals.append(kv)
				wk_energy_totals.setdefault(wk_txt, []).append(kv)
			else:
				wk_energy_totals.setdefault(wk_txt, [])
			d_names = list(rec.get("dish_names") or [])
			d_padded = [d_names[i] if i < len(d_names) else "" for i in range(max_dishes)]
			rt_x = ram_xl_map.get(d["date_iso"])
			dt_str_1 = f"{d['day_num']:02d}.{mm:02d}.{yy}" + (f"\nSahur: {rt_x['sahur']} · İftar: {rt_x['iftar']}" if rt_x else "")
			row_vals = (
				[wk_txt, dt_str_1, d["weekday_name"]]
				+ d_padded
				+ [kv if kv > 0 else "", cv if cv > 0 else "", _short_allergen_list(rec.get("allergens") or [])]
			)
			st = day_styles.get(d["date_iso"], {})
			r_fill = PatternFill("solid", fgColor=st.get("bg_word", "FFFFFF"))
			for ci, rv in enumerate(row_vals, start=1):
				cc = ws1.cell(row=cur_row, column=ci, value=rv)
				cc.fill = r_fill
				cc.border = brd
				cc.font = Font(color=st.get("date_fg_hex", "0F172A").lstrip("#"), bold=(ci <= 2), size=10)
				cc.alignment = Alignment(horizontal="center" if ci in (2, len(headers1) - 2, len(headers1) - 1) else "left", vertical="center", wrap_text=bool(rt_x and ci == 2))
			cur_row += 1

	avg_kcal = round(sum(kcal_vals) / len(kcal_vals), 1) if kcal_vals else 0.0
	ws1.cell(row=cur_row, column=1, value="Aylık Ortalama Günlük Enerji (Ekmek Hariç)").font = Font(bold=True, size=10)
	e_col_idx = len(headers1) - 2
	ws1.cell(row=cur_row, column=e_col_idx, value=avg_kcal).font = Font(bold=True, color="0F766E")
	ws1.cell(row=cur_row, column=len(headers1), value=str(meta.get("cafeteria_board_note") or "Standart 1 dilim ekmek: +70-80 kcal")).font = Font(italic=True, size=9, color="475569")
	_write_school_signers_to_ws(ws1, cur_row + 2, max(2, len(headers1) - 2), resolve_menu_signers_for_print(meta))

	for ci in range(1, len(headers1) + 1):
		ws1.column_dimensions[get_column_letter(ci)].width = 22 if ci in (1, len(headers1)) else 18

	# Sheet 2: YEMEK KALORİ VE ALERJEN BİLGİ TABLOSU
	ws2 = wb.create_sheet("Kalori_ve_Alerjen_Tablosu")
	headers2 = ["Kategori", "Yemek / Ürün Adı", "Ort. Kalori (kcal)", "Karbonhidrat (g)", "Kalori / Porsiyon Notu", "Alerjen Detayı", "Gluten", "Süt Ürünü", "Yumurta"]
	_apply_school_sheet_banner(ws2, "YEMEK KALORİ VE ALERJEN BİLGİ TABLOSU", f"{meta.get('school_name') or 'Kurum Yemekhanesi'} — {TR_MONTH_NAMES.get(mm, mm)} {yy} Referans Değerleri", len(headers2))
	for ci, h2 in enumerate(headers2, start=1):
		hc = ws2.cell(row=4, column=ci, value=h2)
		hc.fill = hdr_fill
		hc.font = hdr_font
		hc.border = brd
	for ri2, dish in enumerate(dishes, start=5):
		als = dish.get("allergens") or []
		al_f = " ".join(_tr_fold(a) for a in als)
		row2 = [
			dish.get("category") or "Ana Yemek",
			dish.get("name") or "",
			round(_safe_float(dish.get("total_kcal"), 0.0), 1),
			round(_safe_float(dish.get("carbs_g"), 0.0), 1),
			f"~{round(_safe_float(dish.get('total_kcal'), 0.0)):g} kcal",
			", ".join(als) if als else "Yok",
			"Var" if "gluten" in al_f else "Yok",
			"Var" if ("sut" in al_f or "laktoz" in al_f) else "Yok",
			"Var" if "yumurta" in al_f else "Yok",
		]
		for ci, rv in enumerate(row2, start=1):
			c2 = ws2.cell(row=ri2, column=ci, value=rv)
			c2.border = brd
	for ci in range(1, len(headers2) + 1):
		ws2.column_dimensions[get_column_letter(ci)].width = 26 if ci in (2, 6) else 16

	# Sheet 3: MENÜ ÖZETİ VE KALORİ ANALİZİ
	ws3 = wb.create_sheet("Menu_Ozeti_ve_Analiz")
	_apply_school_sheet_banner(ws3, f"{month_up} {yy} MENÜ ÖZETİ VE KALORİ ANALİZİ", school_up, 4)
	ws3.cell(row=4, column=1, value="Haftalık Enerji Özeti (Ekmek Hariç)").font = Font(bold=True, size=10.5)
	for ci, h3 in enumerate(["Hafta", "Gün Sayısı", "Ortalama (kcal)", "Toplam (kcal)"], start=1):
		hc = ws3.cell(row=5, column=ci, value=h3)
		hc.fill = hdr_fill
		hc.font = hdr_font
		hc.border = brd
	r3 = 6
	for wk_l, klist in wk_energy_totals.items():
		ws3.cell(row=r3, column=1, value=wk_l).border = brd
		ws3.cell(row=r3, column=2, value=len(klist)).border = brd
		ws3.cell(row=r3, column=3, value=round(sum(klist) / len(klist), 1) if klist else 0.0).border = brd
		ws3.cell(row=r3, column=4, value=round(sum(klist), 1)).border = brd
		r3 += 1

	r3 += 1
	ws3.cell(row=r3, column=1, value="Genel İstatistikler").font = Font(bold=True, size=10.5)
	r3 += 1
	glu_cnt = sum(1 for d in dishes if any("gluten" in _tr_fold(a) for a in (d.get("allergens") or [])))
	mlk_cnt = sum(1 for d in dishes if any("sut" in _tr_fold(a) or "laktoz" in _tr_fold(a) for a in (d.get("allergens") or [])))
	egg_cnt = sum(1 for d in dishes if any("yumurta" in _tr_fold(a) for a in (d.get("allergens") or [])))
	for st_k, st_v in [
		("Toplam Yemek Günü", len({d["date_iso"] for d, _, _ in planned_entries})),
		("Günlük Ortalama Enerji (kcal)", avg_kcal),
		("En Yüksek Günlük Enerji (kcal)", max(kcal_vals) if kcal_vals else 0.0),
		("En Düşük Günlük Enerji (kcal)", min(kcal_vals) if kcal_vals else 0.0),
		("Gluten İçeren Yemek Sayısı (Tablo)", glu_cnt),
		("Süt Ürünü İçeren Yemek Sayısı (Tablo)", mlk_cnt),
		("Yumurta İçeren Yemek Sayısı (Tablo)", egg_cnt),
	]:
		ws3.cell(row=r3, column=1, value=st_k).border = brd
		ws3.cell(row=r3, column=2, value=st_v).border = brd
		r3 += 1
	for ci in range(1, 5):
		ws3.column_dimensions[get_column_letter(ci)].width = 34 if ci == 1 else 18

	buf = io.BytesIO()
	wb.save(buf)
	return buf.getvalue()


def _map_excel_dish_category(raw_cat: str, dish_name: str = "") -> str:
	cf = _tr_fold(raw_cat)
	nf = _tr_fold(dish_name)
	if "corba" in cf or "corbasi" in nf:
		return "Çorba"
	if any(w in cf for w in ("ana yemek", "etli", "sebze")):
		return "Ana Yemek"
	if any(w in nf for w in ("makarna", "pilav", "borek")):
		return "Pilav / Makarna / Börek"
	if any(w in nf for w in ("ayran", "yogurt", "komposto", "cacik")):
		return "İçecek / Komposto"
	if any(w in nf for w in ("salata", "kisir")):
		return "Salata / Meze"
	if any(w in nf for w in ("meyve", "tatli", "elma", "mandalina")):
		return "Meyve / Tatlı"
	if "yardimci" in cf or "ekmek" in cf:
		return "Pilav / Makarna / Börek"
	return "Ana Yemek"


def import_school_menu_from_excel_or_csv(
	connect_db_fn: Callable[[], sqlite3.Connection],
	file_bytes: bytes,
	file_name: str = "",
	*,
	default_slot: str = "Öğle Yemeği",
	sync_to_diabetes: bool = True,
) -> dict[str, Any]:
	"""Karaman Okulu 3 tablolu Yemek Listesi (.xlsx / .csv) şablonunu okuyarak yemekleri ve aylık planı veritabanına aktarır."""
	sheets = _read_tabular_sheets_from_bytes(file_bytes, file_name)
	if not sheets:
		return {"dishes_upserted": 0, "plans_saved": 0, "error": "Dosya okunamadı veya boş."}

	ref_dishes: dict[str, dict[str, Any]] = {}
	menu_rows_parsed: list[dict[str, Any]] = []

	for sheet_rows in sheets:
		ri = 0
		while ri < len(sheet_rows):
			row = sheet_rows[ri]
			folded = [_tr_fold(c) for c in row]
			# 1. Yemek Kalori & Alerjen Referans Tablosu başlığı algılama
			if any("yemek / urun" in c or c == "yemek adi" or "urun adi" in c for c in folded) and any("kalori" in c for c in folded):
				col_idx = {c: idx for idx, c in enumerate(folded)}
				c_cat = next((i for k, i in col_idx.items() if "kategori" in k), -1)
				c_nm = next((i for k, i in col_idx.items() if "yemek" in k or "urun adi" in k), -1)
				c_kcal = next((i for k, i in col_idx.items() if "ort. kalori" in k or k.startswith("kalori")), -1)
				c_carb = next((i for k, i in col_idx.items() if "karbonhidrat" in k or "karb" in k), -1)
				c_al_det = next((i for k, i in col_idx.items() if "alerjen detay" in k), -1)
				c_glu = next((i for k, i in col_idx.items() if k == "gluten"), -1)
				c_mlk = next((i for k, i in col_idx.items() if "sut" in k), -1)
				c_egg = next((i for k, i in col_idx.items() if "yumurta" in k), -1)
				ri += 1
				while ri < len(sheet_rows):
					rr = sheet_rows[ri]
					rf = [_tr_fold(x) for x in rr]
					if not any(rf):
						ri += 1
						continue
					if any("ozeti" in x or "istatistik" in x or ("tarih" in x and "1. cesit" in rf) for x in rf):
						ri -= 1
						break
					d_nm = str(rr[c_nm] if 0 <= c_nm < len(rr) else "").strip()
					if not d_nm or _tr_fold(d_nm) in {"kategori", "genel istatistikler"}:
						ri += 1
						continue
					als: list[str] = []
					if 0 <= c_glu < len(rr) and _tr_fold(rr[c_glu]) == "var":
						als.append("Gluten (Buğday/Arpa)")
					if 0 <= c_mlk < len(rr) and _tr_fold(rr[c_mlk]) == "var":
						als.append("Süt ve Süt Ürünleri (Laktoz)")
					if 0 <= c_egg < len(rr) and _tr_fold(rr[c_egg]) == "var":
						als.append("Yumurta")
					if not als and 0 <= c_al_det < len(rr):
						det_s = str(rr[c_al_det] or "")
						if "gluten" in _tr_fold(det_s):
							als.append("Gluten (Buğday/Arpa)")
						if "sut" in _tr_fold(det_s):
							als.append("Süt ve Süt Ürünleri (Laktoz)")
						if "yumurta" in _tr_fold(det_s):
							als.append("Yumurta")
					cat_raw = str(rr[c_cat] if 0 <= c_cat < len(rr) else "").strip()
					kcal_v = max(0.0, _safe_float(rr[c_kcal] if 0 <= c_kcal < len(rr) else 0.0, 0.0))
					carb_v = max(0.0, _safe_float(rr[c_carb] if 0 <= c_carb < len(rr) else 0.0, 0.0))
					ref_dishes[_tr_fold(d_nm)] = {
						"name": d_nm,
						"category": _map_excel_dish_category(cat_raw, d_nm),
						"kcal": kcal_v,
						"carbs_g": carb_v,
						"allergens": als,
						"notes": str(rr[c_al_det] if 0 <= c_al_det < len(rr) else "").strip(),
					}
					ri += 1
			# 2. Günlük Yemek Listesi başlığı algılama
			elif any("tarih" in c for c in folded) and any("cesit" in c or "yemekler" in c for c in folded):
				c_dt = next((i for i, k in enumerate(folded) if "tarih" in k), -1)
				c_sl = next((i for i, k in enumerate(folded) if k == "ogun"), -1)
				dish_cols = [i for i, k in enumerate(folded) if "cesit" in k or "yemekler" in k]
				c_en = next((i for i, k in enumerate(folded) if "enerji" in k or "kalori" in k), -1)
				c_al = next((i for i, k in enumerate(folded) if "alerjen" in k), -1)
				ri += 1
				while ri < len(sheet_rows):
					rr = sheet_rows[ri]
					rf = [_tr_fold(x) for x in rr]
					if any("aylik ortalama" in x or "kalori ve alerjen bilgi" in x for x in rf):
						break
					dt_iso = _parse_flexible_date_iso(rr[c_dt] if 0 <= c_dt < len(rr) else "")
					if dt_iso:
						d_list = []
						for dc in dish_cols:
							if 0 <= dc < len(rr) and str(rr[dc] or "").strip():
								for part in re.split(r"\s*[·•]\s*", str(rr[dc]).strip()):
									if part.strip():
										d_list.append(part.strip())
						if d_list:
							sl_v = str(rr[c_sl] if 0 <= c_sl < len(rr) else "").strip() or default_slot
							en_v = max(0.0, _safe_float(rr[c_en] if 0 <= c_en < len(rr) else 0.0, 0.0))
							al_v = str(rr[c_al] if 0 <= c_al < len(rr) else "").strip()
							menu_rows_parsed.append({
								"plan_date": dt_iso,
								"meal_slot": sl_v,
								"dishes": d_list,
								"energy": en_v,
								"allergen_note": al_v,
							})
					ri += 1
			ri += 1

	existing = {_tr_fold(d["name"]): int(d["id"]) for d in get_all_dishes(connect_db_fn)}
	upserted_cnt = 0
	for rf_k, rd in ref_dishes.items():
		ings = []
		if rd["allergens"]:
			per_k = round(rd["kcal"] / len(rd["allergens"]), 1) if rd["kcal"] > 0 else 0.0
			per_c = round(rd["carbs_g"] / len(rd["allergens"]), 1) if rd["carbs_g"] > 0 else 0.0
			for idx_a, al_tag in enumerate(rd["allergens"]):
				ings.append({
					"ingredient_name": f"{rd['name']} ({al_tag.split()[0]})" if idx_a > 0 else rd["name"],
					"amount": 1.0,
					"unit": "porsiyon",
					"kcal_portion": per_k,
					"carbs_portion_g": per_c,
					"allergen_tag": al_tag,
				})
		else:
			ings.append({
				"ingredient_name": rd["name"],
				"amount": 1.0,
				"unit": "porsiyon",
				"kcal_portion": rd["kcal"],
				"carbs_portion_g": rd["carbs_g"],
				"allergen_tag": "",
			})
		did = upsert_dish_with_ingredients(
			connect_db_fn,
			dish_id=existing.get(rf_k),
			name=rd["name"],
			category=rd["category"],
			portion_g=250.0,
			ingredients=ings,
			recipe_notes=rd["notes"],
			source="excel_import",
		)
		existing[rf_k] = did
		upserted_cnt += 1

	plans_cnt = 0
	for mr in menu_rows_parsed:
		d_ids: list[int] = []
		for dnm in mr["dishes"]:
			dk = _tr_fold(dnm)
			if dk not in existing:
				per_d_k = round(mr["energy"] / max(1, len(mr["dishes"])), 1) if mr["energy"] > 0 else 0.0
				existing[dk] = upsert_dish_with_ingredients(
					connect_db_fn,
					name=dnm,
					category=_map_excel_dish_category("", dnm),
					portion_g=250.0,
					ingredients=[{
						"ingredient_name": dnm,
						"amount": 1.0,
						"unit": "porsiyon",
						"kcal_portion": per_d_k,
						"carbs_portion_g": 0.0,
						"allergen_tag": "",
					}],
					source="excel_import",
				)
				upserted_cnt += 1
			d_ids.append(existing[dk])
		if d_ids:
			upsert_menu_plan_slot(
				connect_db_fn,
				plan_date=mr["plan_date"],
				meal_slot=mr["meal_slot"],
				dish_ids=d_ids,
				sync_to_diabetes=sync_to_diabetes,
			)
			plans_cnt += 1

	return {"dishes_upserted": upserted_cnt, "plans_saved": plans_cnt}


def build_purchase_invoice_template_excel(
	connect_db_fn: Callable[[], sqlite3.Connection] | None = None,
	*,
	year_month: str = "",
	school_meta: dict[str, str] | None = None,
	purchase_id: int | None = None,
) -> bytes:
	"""Karaman Okulu resmi Excel şablonu düzeninde (Kurum antetli, formüllü Birim Maliyet ve özet analiz sekmeli) fatura Excel (.xlsx) üretir."""
	import openpyxl
	from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
	from openpyxl.utils import get_column_letter

	meta = dict(school_meta or {})
	if not meta and callable(connect_db_fn):
		try:
			with connect_db_fn() as conn:
				for sr in conn.execute("SELECT key, value FROM app_settings").fetchall():
					meta[str(sr["key"])] = str(sr["value"])
		except Exception:
			pass
	school_up = _tr_upper(str(meta.get("school_name") or "OKUL / KURUM YEMEKHANESİ").strip())

	wb = openpyxl.Workbook()
	ws1 = wb.active
	ws1.title = "Fatura_Giris_Sablonu"
	headers = [
		"Fatura Tarihi",
		"Fatura No",
		"Tedarikçi / Firma",
		"Ödeme Durumu",
		"Ürün Adı",
		"Kategori",
		"Miktar",
		"Miktar Cinsi",
		"Birim Fiyat (₺)",
		"KDV (%)",
		"Toplam Tutar (₺)",
		"Birim Maliyet (KDV Dahil ₺)",
		"SKT (Ops.)",
		"Not",
	]
	_apply_school_sheet_banner(ws1, school_up, "GELEN ÜRÜN VE FATURA GİRİŞ ŞABLONU (BİRİM MALİYET HESAPLAMALI)", len(headers))
	ws1.cell(row=3, column=1, value="💡 Kullanım: Tablodaki sütunları doldurup Yemekhane > Gelen Ürün & Giderler bölümünden içe aktarabilirsiniz. Toplam Tutar ve Birim Maliyet formülle otomatik hesaplanır.").font = Font(italic=True, size=9, color="475569")

	hdr_fill = PatternFill("solid", fgColor="0F766E")
	hdr_font = Font(color="FFFFFF", bold=True, size=9.5)
	thin = Side(style="thin", color="94A3B8")
	brd = Border(left=thin, right=thin, top=thin, bottom=thin)
	for ci, hl in enumerate(headers, start=1):
		hc = ws1.cell(row=4, column=ci, value=hl)
		hc.fill = hdr_fill
		hc.font = hdr_font
		hc.border = brd
		hc.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

	rows_seed: list[dict[str, Any]] = []
	if callable(connect_db_fn):
		if purchase_id is not None:
			p_one = get_purchase_by_id(connect_db_fn, int(purchase_id))
			if p_one:
				for it in (p_one.get("items") or []):
					rows_seed.append({**it, "invoice_date": p_one["invoice_date"], "invoice_no": p_one.get("invoice_no") or "", "supplier_name": p_one.get("supplier_name") or "", "payment_status": p_one.get("payment_status") or "Ödendi"})
		else:
			p_list, it_list = get_purchases_and_items(connect_db_fn, year_month=year_month or "Tümü")
			p_status_map = {int(pr["id"]): pr.get("payment_status") or "Ödendi" for pr in p_list}
			for it in it_list[:200]:
				rows_seed.append({**it, "payment_status": p_status_map.get(int(it.get("purchase_id") or 0), "Ödendi")})

	if not rows_seed:
		today_tr = date.today().strftime("%d.%m.%Y")
		rows_seed = [
			{"invoice_date": today_tr, "invoice_no": "FTR-2026-001", "supplier_name": "Örnek Gıda Ltd.", "payment_status": "Ödendi", "item_name": "Kırmızı Mercimek", "category": "Bakliyat & Kuru Gıda", "quantity": 25.0, "unit_type": "kg", "unit_price": 60.0, "vat_rate": 1.0, "expiry_date": "", "notes": "Örnek satır"},
			{"invoice_date": today_tr, "invoice_no": "FTR-2026-001", "supplier_name": "Örnek Gıda Ltd.", "payment_status": "Ödendi", "item_name": "Ayçiçek Yağı", "category": "Yağ & Baharat", "quantity": 10.0, "unit_type": "litre", "unit_price": 85.0, "vat_rate": 1.0, "expiry_date": "", "notes": "Örnek satır"},
			{"invoice_date": today_tr, "invoice_no": "FTR-2026-002", "supplier_name": "Merkez Mandıra", "payment_status": "Vadeli / Bekliyor", "item_name": "Yoğurt", "category": "Süt & Kahvaltılık", "quantity": 15.0, "unit_type": "kg", "unit_price": 45.0, "vat_rate": 1.0, "expiry_date": "", "notes": "Örnek satır"},
		]

	r_idx = 5
	for rs in rows_seed:
		dt_iso = _parse_flexible_date_iso(rs.get("invoice_date"))
		dt_tr = f"{dt_iso[8:10]}.{dt_iso[5:7]}.{dt_iso[:4]}" if len(dt_iso) == 10 else str(rs.get("invoice_date") or "")
		vals = [
			dt_tr,
			str(rs.get("invoice_no") or ""),
			str(rs.get("supplier_name") or ""),
			str(rs.get("payment_status") or "Ödendi"),
			str(rs.get("item_name") or ""),
			str(rs.get("category") or "Diğer"),
			_safe_float(rs.get("quantity"), 1.0),
			str(rs.get("unit_type") or "kg"),
			_safe_float(rs.get("unit_price"), 0.0),
			_safe_float(rs.get("vat_rate"), 1.0),
			f"=ROUND(G{r_idx}*I{r_idx}*(1+J{r_idx}/100),2)",
			f"=IF(G{r_idx}>0,ROUND(K{r_idx}/G{r_idx},2),0)",
			str(rs.get("expiry_date") or ""),
			str(rs.get("notes") or ""),
		]
		bg_c = "FFFFFF" if r_idx % 2 == 1 else "F8FAFC"
		r_fill = PatternFill("solid", fgColor=bg_c)
		for ci, rv in enumerate(vals, start=1):
			cc = ws1.cell(row=r_idx, column=ci, value=rv)
			cc.fill = r_fill
			cc.border = brd
			if ci in (9, 11, 12):
				cc.number_format = "#,##0.00"
		r_idx += 1

	ws1.cell(row=r_idx, column=1, value="FATURA / LİSTE GENEL TOPLAMI").font = Font(bold=True, size=10)
	tot_c = ws1.cell(row=r_idx, column=11, value=f"=SUM(K5:K{r_idx - 1})")
	tot_c.font = Font(bold=True, color="0F766E")
	tot_c.number_format = "#,##0.00"
	_write_school_signers_to_ws(ws1, r_idx + 2, len(headers) - 2, resolve_menu_signers_for_print(meta))

	for ci in range(1, len(headers) + 1):
		ws1.column_dimensions[get_column_letter(ci)].width = 24 if ci in (3, 5, 6) else 15

	# Sheet 2 & Sheet 3 (analitik varsa gerçek, yoksa şablon başlıkları)
	an = compute_purchase_analytics(connect_db_fn, year_month=year_month or "Tümü") if callable(connect_db_fn) else None
	ws2 = wb.create_sheet("Urun_Birim_Maliyet_Referans")
	h2 = ["Ürün Adı", "Kategori", "Miktar Cinsi", "Alım Sayısı", "Toplam Miktar", "Ort. Birim Fiyat (₺)", "Ort. Birim Maliyet (₺)", "Son Birim Maliyet (₺)", "Toplam Harcama (₺)"]
	_apply_school_sheet_banner(ws2, "ÜRÜN BAZLI BİRİM MALİYET VE HARCAMA TABLOSU", school_up, len(h2))
	for ci, hl in enumerate(h2, start=1):
		c = ws2.cell(row=4, column=ci, value=hl)
		c.fill = hdr_fill
		c.font = hdr_font
		c.border = brd
	for ri2, pr_r in enumerate((an or {}).get("product_summary") or [], start=5):
		for ci, kv_k in enumerate(["Ürün Adı", "Kategori", "Birim", "Alım Sayısı", "Toplam Miktar", "Ort. Birim Fiyat (₺)", "Ort. Birim Maliyet (₺)", "Son Birim Maliyet (₺)", "Toplam Harcama (₺)"], start=1):
			c = ws2.cell(row=ri2, column=ci, value=pr_r.get(kv_k))
			c.border = brd
	for ci in range(1, len(h2) + 1):
		ws2.column_dimensions[get_column_letter(ci)].width = 22 if ci <= 2 else 17

	ws3 = wb.create_sheet("Fatura_Ozeti_ve_Analiz")
	_apply_school_sheet_banner(ws3, "FATURA VE ÜRÜN HARCAMA ANALİZİ", school_up, 5)
	ws3.cell(row=4, column=1, value="Genel Fatura & Maliyet Özeti").font = Font(bold=True, size=10.5)
	sm = (an or {}).get("summary") or {}
	for ri3, (sk, sv) in enumerate([
		("Fatura Sayısı", sm.get("invoice_count", 0)),
		("Toplam Kalem Satırı", sm.get("item_row_count", 0)),
		("Farklı Ürün Çeşidi", sm.get("distinct_products", 0)),
		("Toplam Harcama (₺)", sm.get("total_spend_tl", 0.0)),
		("Ortalama Fatura Tutarı (₺)", sm.get("avg_invoice_tl", 0.0)),
		("En Yüksek Harcamalı Ürün", sm.get("top_product_name", "—")),
	], start=5):
		ws3.cell(row=ri3, column=1, value=sk).border = brd
		ws3.cell(row=ri3, column=2, value=sv).border = brd
	# Kurumsal haftalık / fatura bazlı toplam gider özeti tablosu
	if callable(connect_db_fn):
		p_sum_list, _ = get_purchases_and_items(connect_db_fn, year_month=year_month or "Tümü")
		if p_sum_list:
			ws3.cell(row=12, column=1, value="Tüm Faturaların / Tarihlerin Gider Özeti").font = Font(bold=True, size=10.5)
			for ci, hl in enumerate(["Fatura Adı / Tarihi", "Tarih", "Fiş / Fatura No", "Kalem Sayısı", "Toplam Harcama (₺)"], start=1):
				ch = ws3.cell(row=13, column=ci, value=hl)
				ch.fill = hdr_fill
				ch.font = hdr_font
				ch.border = brd
			ri_s = 14
			for ps_r in reversed(p_sum_list):
				ws3.cell(row=ri_s, column=1, value=ps_r.get("invoice_name") or _format_tr_date(ps_r.get("invoice_date"))).border = brd
				ws3.cell(row=ri_s, column=2, value=_format_tr_date(ps_r.get("invoice_date"))).border = brd
				ws3.cell(row=ri_s, column=3, value=ps_r.get("invoice_no") or "—").border = brd
				ws3.cell(row=ri_s, column=4, value=int(ps_r.get("item_count") or 0)).border = brd
				c_tot = ws3.cell(row=ri_s, column=5, value=round(_safe_float(ps_r.get("total_amount"), 0.0), 2))
				c_tot.border = brd
				c_tot.number_format = "#,##0.00"
				ri_s += 1
			ws3.cell(row=ri_s, column=1, value="GENEL TOPLAM").font = Font(bold=True)
			c_gt = ws3.cell(row=ri_s, column=5, value=f"=SUM(E14:E{ri_s - 1})")
			c_gt.font = Font(bold=True, color="0F766E")
			c_gt.number_format = "#,##0.00"
	for ci, w in enumerate((30, 22, 18, 16, 22), start=1):
		ws3.column_dimensions[get_column_letter(ci)].width = w

	buf = io.BytesIO()
	wb.save(buf)
	return buf.getvalue()


def _is_purchase_header_row(folded: list[str]) -> bool:
	has_item_col = any(
		c in {"urun adi", "urun", "malin cinsi", "urun / malin cinsi"} or "malzeme" in c or "malin cinsi" in c
		for c in folded
	)
	has_qty_or_price = any("miktar" in c or "fiyat" in c or "tutar" in c for c in folded)
	return bool(has_item_col and has_qty_or_price)


def parse_purchase_invoices_from_excel_or_csv(
	file_bytes: bytes,
	file_name: str = "",
	*,
	group_mode: str = "date",
) -> list[dict[str, Any]]:
	"""
	Excel (.xlsx) sekmelerini (sekme adı = tarih / fatura adı) veya çok bloklu CSV fatura tablolarını okuyarak
	fatura başlığı, otomatik kategori, net miktar ve kalem listelerine dönüştürür.
	group_mode='date' -> aynı tarih/sekmedeki tüm fişleri tek faturada toplar (ör. '16.11.2026').
	group_mode='receipt' -> '16.11.2026 · Fiş-001' biçiminde fiş bazlı ayırır.
	"""
	named_sheets = _read_tabular_sheets_with_names(file_bytes, file_name)
	grouped: dict[tuple[str, ...], dict[str, Any]] = {}
	generic_sheet_names = {
		"", "sheet1", "sheet2", "sheet3", "sayfa1", "sayfa2",
		"fatura_giris_sablonu", "urun_birim_maliyet_referans", "fatura_ozeti_ve_analiz",
	}

	for sheet_title, sheet_rows in named_sheets:
		sheet_dt_iso = _parse_flexible_date_iso(sheet_title)
		sheet_title_clean = str(sheet_title or "").strip()
		use_sheet_name = bool(sheet_title_clean and _tr_fold(sheet_title_clean) not in generic_sheet_names)

		ri = 0
		while ri < len(sheet_rows):
			row = sheet_rows[ri]
			folded = [_tr_fold(c) for c in row]
			if not _is_purchase_header_row(folded):
				ri += 1
				continue

			base_folded = [re.sub(r"\s*\([^)]*\)", "", c).strip() for c in folded]
			c_dt = next((i for i, k in enumerate(base_folded) if "fatura tarihi" in k or k == "tarih"), -1)
			c_nm_inv = next((i for i, k in enumerate(base_folded) if "fatura adi" in k), -1)
			c_no = next((i for i, k in enumerate(base_folded) if "fatura no" in k or "fis/fatura" in k or "fis no" in k or k == "fis"), -1)
			c_sup = next((i for i, k in enumerate(base_folded) if "tedarikci" in k or "firma" in k), -1)
			c_st = next((i for i, k in enumerate(base_folded) if "odeme" in k or k == "durum"), -1)
			c_nm = next((i for i, k in enumerate(base_folded) if k in {"urun adi", "urun", "malin cinsi"} or "malin cinsi" in k or "malzeme" in k), -1)
			c_cat = next((i for i, k in enumerate(base_folded) if "kategori" in k), -1)
			c_qty = next((i for i, k in enumerate(base_folded) if k == "miktar"), -1)
			c_unit = next((i for i, k in enumerate(base_folded) if "miktar cins" in k or "miktar cesid" in k or k == "birim"), -1)
			c_up = next((i for i, k in enumerate(base_folded) if "birim fiyat" in k), -1)
			c_vat = next((i for i, k in enumerate(base_folded) if k == "kdv" or "kdv oran" in k or k.startswith("kdv ")), -1)
			c_tot = next((i for i, k in enumerate(base_folded) if "toplam tutar" in k or "satir toplam" in k or k.startswith("tutar") or "bizden alinan" in k), -1)
			c_ucost = next((i for i, k in enumerate(base_folded) if "birim maliyet" in k), -1)
			c_skt = next((i for i, k in enumerate(base_folded) if k.startswith("skt")), -1)
			c_note = next((i for i, k in enumerate(base_folded) if k == "not"), -1)

			sub_idx = ri + 1
			while sub_idx < len(sheet_rows):
				r_sub = sheet_rows[sub_idx]
				rf = [_tr_fold(x) for x in r_sub]
				if not any(rf):
					sub_idx += 1
					continue
				# Bir başka tablo başlığına gelindiyse mevcut bloğu kapatıp dış döngünün o satırı almasını sağla
				if _is_purchase_header_row(rf):
					break
				if any(
					"genel toplami" in x or x == "genel toplam" or "haftalik toplam" in x
					or "fatura / liste genel toplami" in x
					for x in rf
				):
					sub_idx += 1
					break

				nm_s = str(r_sub[c_nm] if 0 <= c_nm < len(r_sub) else "").strip()
				if not nm_s or _tr_fold(nm_s) in {"urun adi", "malin cinsi", "genel toplami", "genel toplam"}:
					sub_idx += 1
					continue

				dt_iso = _parse_flexible_date_iso(r_sub[c_dt] if 0 <= c_dt < len(r_sub) else "") or sheet_dt_iso or date.today().isoformat()
				inv_no_s = str(r_sub[c_no] if 0 <= c_no < len(r_sub) else "").strip()
				sup_s = str(r_sub[c_sup] if 0 <= c_sup < len(r_sub) else "").strip()
				explicit_inv_nm = str(r_sub[c_nm_inv] if 0 <= c_nm_inv < len(r_sub) else "").strip()
				st_raw = str(r_sub[c_st] if 0 <= c_st < len(r_sub) else "").strip()
				st_s = "Vadeli / Bekliyor" if "vadeli" in _tr_fold(st_raw) or "bekliyor" in _tr_fold(st_raw) else "Ödendi"

				cat_raw = str(r_sub[c_cat] if 0 <= c_cat < len(r_sub) else "").strip()
				cat_s = cat_raw if (cat_raw in PURCHASE_CATEGORIES and cat_raw != "Diğer") else infer_purchase_category(nm_s, fallback=cat_raw or "Diğer")

				qty_v = max(0.0, _safe_float(r_sub[c_qty] if 0 <= c_qty < len(r_sub) else 1.0, 1.0))
				unit_s = _normalize_purchase_unit(r_sub[c_unit] if 0 <= c_unit < len(r_sub) else "kg")
				up_raw = str(r_sub[c_up] if 0 <= c_up < len(r_sub) else "").strip()
				tot_raw = str(r_sub[c_tot] if 0 <= c_tot < len(r_sub) else "").strip()
				uc_raw = str(r_sub[c_ucost] if 0 <= c_ucost < len(r_sub) else "").strip()
				up_v = max(0.0, _safe_float(up_raw, 0.0)) if not up_raw.startswith("=") else 0.0
				tot_v = max(0.0, _safe_float(tot_raw, -1.0)) if (tot_raw and not tot_raw.startswith("=")) else -1.0
				uc_v = max(0.0, _safe_float(uc_raw, 0.0)) if (uc_raw and not uc_raw.startswith("=")) else 0.0
				# KDV sütunu Excel'de yoksa varsayılan 0% kabul edilir (tutarlar birebir korunur)
				vat_v = max(0.0, _safe_float(r_sub[c_vat] if 0 <= c_vat < len(r_sub) else 0.0, 0.0))
				if up_v <= 0 and tot_v < 0 and uc_v > 0 and qty_v > 0:
					tot_v = round(uc_v * qty_v, 2)
				if tot_v < 0 and up_v >= 0 and qty_v >= 0 and c_tot >= 0:
					# Tutar kolonu var ama boş bırakıldıysa up*qty kullan
					tot_v = round(qty_v * up_v * (1.0 + vat_v / 100.0), 2)
				skt_iso = _parse_flexible_date_iso(r_sub[c_skt] if 0 <= c_skt < len(r_sub) else "")
				note_s = str(r_sub[c_note] if 0 <= c_note < len(r_sub) else "").strip()

				base_inv_name = explicit_inv_nm or (sheet_title_clean if use_sheet_name else _format_tr_date(dt_iso))
				if group_mode == "receipt":
					final_inv_name = f"{base_inv_name} · {inv_no_s}" if (inv_no_s and inv_no_s not in base_inv_name) else base_inv_name
					gk = (dt_iso, inv_no_s, sup_s, final_inv_name)
				else:
					final_inv_name = base_inv_name
					gk = (dt_iso, sup_s, final_inv_name)

				if gk not in grouped:
					grouped[gk] = {
						"invoice_date": dt_iso,
						"invoice_name": final_inv_name,
						"invoice_no": inv_no_s,
						"_receipt_nos": [],
						"supplier_name": sup_s,
						"category": cat_s,
						"payment_status": st_s,
						"items": [],
					}
				if inv_no_s and inv_no_s not in grouped[gk]["_receipt_nos"]:
					grouped[gk]["_receipt_nos"].append(inv_no_s)
				item_note = note_s
				if group_mode == "date" and inv_no_s and inv_no_s not in item_note:
					item_note = f"{inv_no_s} · {note_s}" if note_s else inv_no_s

				canon_nm, n_q, n_u = infer_canonical_product_and_pack(nm_s, qty_v, unit_s)
				item_d: dict[str, Any] = {
					"item_name": nm_s,
					"category": cat_s,
					"quantity": qty_v,
					"unit_type": unit_s,
					"unit_price": up_v,
					"vat_rate": vat_v,
					"expiry_date": skt_iso,
					"notes": item_note,
					"canonical_name": canon_nm,
					"net_qty": n_q,
					"net_unit": n_u,
				}
				if tot_v >= 0:
					item_d["line_total"] = tot_v
				grouped[gk]["items"].append(item_d)
				sub_idx += 1

			ri = sub_idx

	out_list: list[dict[str, Any]] = []
	for g_rec in grouped.values():
		r_nos = g_rec.pop("_receipt_nos", [])
		if r_nos and group_mode == "date":
			g_rec["invoice_no"] = ", ".join(r_nos)
		# Fatura üst kategorisini kalem harcama ağırlığına göre belirle
		cat_w: dict[str, float] = {}
		for it in g_rec["items"]:
			amt_i = _safe_float(it.get("line_total"), _safe_float(it.get("quantity"), 0.0) * _safe_float(it.get("unit_price"), 0.0))
			cat_w[it["category"]] = cat_w.get(it["category"], 0.0) + max(amt_i, 0.01)
		if cat_w:
			g_rec["category"] = max(cat_w.items(), key=lambda kv: kv[1])[0]
		out_list.append(g_rec)
	return out_list


def _infer_unit_from_item_text(item_name: str, explicit_unit: str = "", default_unit: str = "kg") -> str:
	"""Ürün adı veya açık birim sütunundan en uygun satın alma birimini ('teneke', 'koli', 'paket', 'adet', 'kg', 'litre') belirler."""
	u_exp = str(explicit_unit or "").strip()
	if u_exp:
		return _normalize_purchase_unit(u_exp)
	nf = _tr_fold(item_name)
	if re.search(r"\bteneke\b|\(\s*teneke\s*\)", nf):
		return "teneke"
	if re.search(r"\bkoli\b|\(\s*koli\s*\)", nf):
		return "koli"
	if re.search(r"\bcuval\b|\(\s*cuval\s*\)", nf):
		return "çuval"
	if re.search(r"\bbag\b|\bdemet\b", nf):
		return "bağ"
	if re.search(r"\b(?:adet|ad)\b|\(\s*adet\s*\)", nf):
		return "adet"
	if re.search(r"\b(?:paket|pkt)\b|\d+\s*['’]?\s*(?:li|lu|lü)\b", nf):
		return "paket"
	# "Zeytinyağı (5 Lt)", "Şeker (5 kg)", "Donuk Mısır (2.5 kg)" gibi ambalajlı adlarda birim 'paket' olmalıdır
	if re.search(r"\(\s*\d+(?:[.,]\d+)?\s*(?:kg|gr|g|lt|litre|l|ml)\s*\)", nf):
		return "paket"
	if re.search(r"\b\d+(?:[.,]\d+)?\s*(?:kg|gr|g|lt|litre|l|ml)\b", nf) and not re.search(r"\b(?:kg|lt)\s*$", nf):
		return "paket"
	return default_unit


def _split_invoice_text_cells(line_str: str) -> list[str]:
	raw = str(line_str or "").strip()
	if not raw:
		return []
	if "|" in raw:
		parts = [c.strip() for c in raw.split("|")]
		if len(parts) >= 3 and parts[0] == "" and parts[-1] == "":
			parts = parts[1:-1]
		return parts
	if "\t" in raw:
		return [c.strip() for c in raw.split("\t")]
	if ";" in raw:
		return [c.strip() for c in raw.split(";")]
	return []


def _clean_invoice_meta_val(val: str) -> str:
	s = str(val or "").strip()
	if not s or re.fullmatch(r"[.\-—_:]+", s):
		return ""
	return s


def parse_purchase_invoices_from_text(
	raw_text: str,
	*,
	default_date: str | None = None,
	default_supplier: str = "",
	file_name: str = "",
) -> list[dict[str, Any]]:
	"""
	Yapıştırılan fatura / sipariş fişi metinlerini (ör. 'Belge Türü: Sipariş Fişi', 'Tarih: 11.09.2026',
	'Miktar | Malın Cinsi | Fiyat | Tutar', Markdown tabloları veya serbest satır listeleri) yerel olarak ayrıştırır.
	Metinde birden fazla fatura başlığı varsa her birini ayrı fatura başlığı olarak döndürür.
	"""
	txt = str(raw_text or "").replace("\r\n", "\n").replace("\r", "\n").strip()
	if not txt:
		return []

	fallback_dt = _parse_flexible_date_iso(default_date) or date.today().isoformat()
	lines = txt.splitlines()
	blocks: list[dict[str, Any]] = []

	def _new_block() -> dict[str, Any]:
		return {
			"doc_type": "",
			"invoice_date": "",
			"invoice_name": "",
			"invoice_no": "",
			"supplier_name": str(default_supplier or "").strip(),
			"payment_status": "Ödendi",
			"items": [],
		}

	cur = _new_block()
	col_map: dict[str, int] | None = None

	def _flush_cur() -> None:
		nonlocal cur, col_map
		if cur["items"]:
			blocks.append(cur)
		cur = _new_block()
		col_map = None

	for raw_line in lines:
		line = raw_line.strip()
		if not line:
			continue
		# Markdown tablo ayırıcı satırını atla: | --- | --- |
		if re.fullmatch(r"[\s|:\-]+", line) and "-" in line:
			continue

		cells = _split_invoice_text_cells(line)
		if cells:
			folded_cells = [_tr_fold(c) for c in cells]
			if _is_purchase_header_row(folded_cells):
				if cur["items"] and col_map is not None:
					_flush_cur()
				base_f = [re.sub(r"\s*\([^)]*\)", "", c).strip() for c in folded_cells]
				col_map = {
					"qty": next((i for i, k in enumerate(base_f) if k == "miktar"), -1),
					"unit": next((i for i, k in enumerate(base_f) if k in {"birim", "miktar cinsi", "miktar cesidi"}), -1),
					"name": next((i for i, k in enumerate(base_f) if k in {"malin cinsi", "urun adi", "urun"} or "malin cinsi" in k or "malzeme" in k or "urun adi" in k), -1),
					"cat": next((i for i, k in enumerate(base_f) if "kategori" in k), -1),
					"price": next((i for i, k in enumerate(base_f) if k in {"fiyat", "birim fiyat", "birim fiyati"} or "birim fiyat" in k or k.startswith("fiyat")), -1),
					"vat": next((i for i, k in enumerate(base_f) if k == "kdv" or "kdv" in k), -1),
					"total": next((i for i, k in enumerate(base_f) if k == "tutar" or "toplam tutar" in k or "satir toplam" in k or "bizden alinan" in k or k.startswith("tutar")), -1),
					"skt": next((i for i, k in enumerate(base_f) if k.startswith("skt")), -1),
					"note": next((i for i, k in enumerate(base_f) if k == "not" or "aciklama" in k), -1),
				}
				continue

			if col_map is not None and len(cells) >= 2:
				if any(k in _tr_fold(line) for k in ("genel toplam", "ara toplam", "toplam kdv", "fatura toplami")):
					continue
				nm_idx = col_map["name"]
				if nm_idx < 0 or nm_idx >= len(cells):
					continue
				nm_raw = cells[nm_idx].strip()
				if not nm_raw or _tr_fold(nm_raw) in {"malin cinsi", "urun adi", "toplam", "genel toplam"}:
					continue

				q_idx, u_idx, p_idx, t_idx = col_map["qty"], col_map["unit"], col_map["price"], col_map["total"]
				q_raw = cells[q_idx].strip() if 0 <= q_idx < len(cells) else "1"
				u_raw = cells[u_idx].strip() if 0 <= u_idx < len(cells) else ""
				# Sipariş Fişi tablolarında MİKTAR kolonu boş bırakılıp sayı BİRİM kolonuna (ör. '2', '4kg', '7.5') yazılabiliyor
				if not q_raw and u_raw:
					m_qu = re.match(r"^\s*(\d+(?:[.,]\d+)?)\s*([a-zA-ZçğıöşüÇĞİÖŞÜ]*)\s*$", u_raw)
					if m_qu:
						q_raw = m_qu.group(1)
						u_raw = m_qu.group(2) or ""
				p_raw = cells[p_idx].strip() if 0 <= p_idx < len(cells) else ""
				t_raw = cells[t_idx].strip() if 0 <= t_idx < len(cells) else ""
				vr_v = max(0.0, parse_tr_number(cells[col_map["vat"]], 0.0, tr_thousands=False)) if 0 <= col_map["vat"] < len(cells) else 0.0
				cat_raw = cells[col_map["cat"]].strip() if 0 <= col_map["cat"] < len(cells) else ""
				skt_iso = _parse_flexible_date_iso(cells[col_map["skt"]]) if 0 <= col_map["skt"] < len(cells) else ""
				note_s = cells[col_map["note"]].strip() if 0 <= col_map["note"] < len(cells) else ""

				up_v = max(0.0, parse_tr_number(p_raw, 0.0, tr_thousands=True))
				tot_v = parse_tr_number(t_raw, -1.0, tr_thousands=True) if t_raw else -1.0
				q_dec = max(0.0, parse_tr_number(q_raw, 1.0, tr_thousands=False))
				q_th = max(0.0, parse_tr_number(q_raw, 1.0, tr_thousands=True))
				if q_dec != q_th and up_v > 0 and tot_v > 0:
					qty_v = q_th if abs(q_th * up_v - tot_v) < abs(q_dec * up_v - tot_v) else q_dec
				else:
					qty_v = q_dec

				if tot_v < 0 and up_v > 0 and qty_v > 0:
					tot_v = round(qty_v * up_v * (1.0 + vr_v / 100.0), 2)
				elif up_v <= 0 and tot_v > 0 and qty_v > 0:
					up_v = round((tot_v / (1.0 + vr_v / 100.0)) / qty_v, 2)

				unit_s = _infer_unit_from_item_text(nm_raw, explicit_unit=u_raw, default_unit="kg")
				cat_s = cat_raw if (cat_raw in PURCHASE_CATEGORIES and cat_raw != "Diğer") else infer_purchase_category(nm_raw, fallback=cat_raw or "Diğer")
				canon_nm, n_q, n_u = infer_canonical_product_and_pack(nm_raw, qty_v, unit_s)
				item_d: dict[str, Any] = {
					"item_name": nm_raw,
					"category": cat_s,
					"quantity": round(qty_v, 3),
					"unit_type": unit_s,
					"unit_price": round(up_v, 2),
					"vat_rate": round(vr_v, 1),
					"expiry_date": skt_iso,
					"notes": note_s,
					"canonical_name": canon_nm,
					"net_qty": n_q,
					"net_unit": n_u,
				}
				if tot_v >= 0:
					item_d["line_total"] = round(tot_v, 2)
				cur["items"].append(item_d)
				continue

		# Başlık / metadata satırları
		m_kv = re.match(r"^(?:[-*•]\s*)?([^:：]{2,36})\s*[:：]\s*(.+)$", line)
		if m_kv:
			k_fold = _tr_fold(m_kv.group(1))
			v_clean = _clean_invoice_meta_val(m_kv.group(2))
			if k_fold in {"belge turu", "belge tipi", "fis turu", "fatura turu"}:
				if cur["items"]:
					_flush_cur()
				if v_clean:
					cur["doc_type"] = v_clean
				continue
			if k_fold in {"tarih", "fatura tarihi", "fis tarihi", "duzenleme tarihi"}:
				parsed_dt = _parse_flexible_date_iso(m_kv.group(2))
				if parsed_dt:
					if cur["items"] and cur["invoice_date"] and cur["invoice_date"] != parsed_dt:
						_flush_cur()
					cur["invoice_date"] = parsed_dt
				continue
			if k_fold in {"fatura adi", "baslik", "fatura basligi"} and v_clean:
				cur["invoice_name"] = v_clean
				continue
			if k_fold in {"fis no", "fatura no", "belge no", "no"} and v_clean:
				cur["invoice_no"] = v_clean
				continue
			if k_fold in {"tedarikci", "firma", "sayin", "satici"} and v_clean:
				cur["supplier_name"] = v_clean
				continue
			if k_fold in {"odeme", "odeme durumu", "durum"} and v_clean:
				if "vadeli" in _tr_fold(v_clean) or "bekliyor" in _tr_fold(v_clean):
					cur["payment_status"] = "Vadeli / Bekliyor"
				continue

		# Başlıkta tek satırda tarih/tedarikçi varsa yakala (örn: "15.11.2026 Özkan Gıda No:124 - ...")
		if not cur["invoice_date"] and not cur["items"]:
			dt_inline = _parse_flexible_date_iso(line)
			if dt_inline:
				cur["invoice_date"] = dt_inline
		if not cur["invoice_no"] and not cur["items"]:
			m_no = re.search(r"\b(?:No|Fiş\s*No|Fatura\s*No)\s*[:#.]?\s*([A-Za-z0-9\-/]{2,})", line, re.I)
			if m_no:
				cur["invoice_no"] = m_no.group(1).strip()

		# Serbest metin ürün kalemi fallback: "20 kg pirinç 55 TL/kg, 10 L sıvıyağ 65 TL/L" veya satır içi kalemler
		if " - " in line and not cells:
			segments = [seg.strip() for seg in line.split(" - ", 1)[1].split(",") if seg.strip()]
		elif "," in line and re.search(r"\d+\s*(?:kg|g|gr|l|lt|litre|adet|koli|paket|teneke|çuval|bağ)\b", line, re.I):
			segments = [seg.strip() for seg in line.split(",") if seg.strip()]
		else:
			segments = [line]

		for seg in segments:
			m_free = re.match(
				r"^(?:[-*•]\s*)?(\d+(?:[.,]\d+)?)\s*(kg|kilo|gr|g|litre|lt|l|ml|adet|ad|koli|paket|pkt|bağ|bag|teneke|çuval|cuval)\s+([A-Za-zÇĞİÖŞÜçğıöşü0-9'’/().\-\s]{2,}?)\s+(\d[\d.,]*)\s*(?:TL|₺)?(?:/[A-Za-zÇĞİÖŞÜçğıöşü]+)?(?:\s+(\d[\d.,]*)\s*(?:TL|₺)?)?$",
				seg,
				re.I,
			)
			if not m_free:
				continue
			qty_v = max(0.0, parse_tr_number(m_free.group(1), 1.0, tr_thousands=False))
			unit_s = _normalize_purchase_unit(m_free.group(2))
			nm_raw = m_free.group(3).strip(" -·")
			up_v = max(0.0, parse_tr_number(m_free.group(4), 0.0, tr_thousands=True))
			tot_v = parse_tr_number(m_free.group(5), -1.0, tr_thousands=True) if m_free.group(5) else round(qty_v * up_v, 2)
			cat_s = infer_purchase_category(nm_raw)
			canon_nm, n_q, n_u = infer_canonical_product_and_pack(nm_raw, qty_v, unit_s)
			cur["items"].append({
				"item_name": nm_raw,
				"category": cat_s,
				"quantity": round(qty_v, 3),
				"unit_type": unit_s,
				"unit_price": round(up_v, 2),
				"vat_rate": 0.0,
				"expiry_date": "",
				"notes": "",
				"canonical_name": canon_nm,
				"net_qty": n_q,
				"net_unit": n_u,
				"line_total": round(tot_v, 2),
			})

	_flush_cur()

	# Başlık adı ve kategori ağırlıklarını son hale getir
	out: list[dict[str, Any]] = []
	file_stem = Path(file_name).stem.strip() if file_name else ""
	for blk in blocks:
		dt_iso = blk["invoice_date"] or _parse_flexible_date_iso(file_stem) or fallback_dt
		dt_tr = _format_tr_date(dt_iso)
		inv_nm = blk["invoice_name"]
		if not inv_nm:
			if blk["doc_type"]:
				inv_nm = f"{dt_tr} · {blk['doc_type']}"
			elif blk["supplier_name"]:
				inv_nm = f"{dt_tr} · {blk['supplier_name']}"
			else:
				inv_nm = dt_tr

		cat_w: dict[str, float] = {}
		for it in blk["items"]:
			amt_i = _safe_float(it.get("line_total"), _safe_float(it.get("quantity"), 0.0) * _safe_float(it.get("unit_price"), 0.0))
			cat_w[it["category"]] = cat_w.get(it["category"], 0.0) + max(amt_i, 0.01)
		top_cat = max(cat_w.items(), key=lambda kv: kv[1])[0] if cat_w else "Diğer"

		out.append({
			"invoice_date": dt_iso,
			"invoice_name": inv_nm,
			"document_type": blk["doc_type"],
			"invoice_no": blk["invoice_no"],
			"supplier_name": blk["supplier_name"],
			"category": top_cat,
			"payment_status": blk["payment_status"],
			"document_name": file_name,
			"items": blk["items"],
		})
	return out


# ==============================================================================
# 6. BÖLÜM 4: YEMEK YİYENLER, ÖĞÜN ÜCRETİ TAHAKKUKU & KASA MUHASEBESİ
# ==============================================================================

def upsert_diner(
	connect_db_fn: Callable[[], sqlite3.Connection],
	*,
	diner_id: int | None = None,
	student_id: int | None = None,
	full_name: str,
	role_type: str = "Öğrenci",
	role_title: str = "",
	class_or_dept: str = "",
	daily_meals_count: int = 1,
	fee_exempt: bool = False,
	allergies_override: str = "",
	is_active: bool = True,
	notes: str = "",
) -> int:
	fn = re.sub(r"\s+", " ", str(full_name or "").strip())
	if not fn:
		raise ValueError("Kişi adı boş bırakılamaz.")
	ex_int = 1 if (fee_exempt or role_type == "Burslu / Ücretsiz") else 0
	act_int = 1 if is_active else 0
	meals_n = max(1, min(3, int(daily_meals_count or 1)))
	sid_val = int(student_id) if student_id else None
	rt_clean = str(role_type or "Öğrenci").strip() or "Öğrenci"
	title_clean = str(role_title or "").strip() or (rt_clean if rt_clean != "Burslu / Ücretsiz" else "Öğrenci")

	with connect_db_fn() as conn:
		ensure_cafeteria_tables(conn)
		existing = None
		if diner_id is not None:
			existing = conn.execute("SELECT id FROM cafeteria_diners WHERE id=?", (int(diner_id),)).fetchone()
		elif sid_val is not None:
			existing = conn.execute("SELECT id FROM cafeteria_diners WHERE student_id=?", (sid_val,)).fetchone()
		if existing:
			did = int(existing["id"])
			conn.execute(
				"""UPDATE cafeteria_diners
				   SET student_id=?, full_name=?, role_type=?, role_title=?, class_or_dept=?, daily_meals_count=?,
				       fee_exempt=?, allergies_override=?, is_active=?, notes=?
				   WHERE id=?""",
				(sid_val, fn, rt_clean, title_clean, class_or_dept, meals_n, ex_int, allergies_override.strip(), act_int, notes.strip(), did),
			)
			return did
		cur = conn.execute(
			"""INSERT INTO cafeteria_diners(
				student_id, full_name, role_type, role_title, class_or_dept, daily_meals_count,
				fee_exempt, allergies_override, is_active, start_date, notes
			) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)""",
			(sid_val, fn, rt_clean, title_clean, class_or_dept, meals_n, ex_int, allergies_override.strip(), act_int, date.today().isoformat(), notes.strip()),
		)
		return int(cur.lastrowid)


def _map_school_person_role(person_type: str, revir_notes: str) -> tuple[str, str]:
	"""Öğrenci/Yetişkin kaydından yemekhane `role_type` ve ayrıntılı `role_title` çıkarır."""
	ptype = str(person_type or "Öğrenci").strip()
	if "renci" in ptype.lower():
		return "Öğrenci", "Öğrenci"
	grp, eff_title = resolve_diner_role_group_and_title(person_type=ptype, notes=revir_notes)
	if grp == "👩‍🏫 Öğretmenler":
		r_type = "Öğretmen"
	elif grp == "👨‍👩‍👧 Veliler & Misafirler":
		r_type = "Veli" if "veli" in _tr_fold(eff_title) else "Misafir"
	elif grp == "🏫 Okul & Yurt Yönetimi":
		r_type = "Yönetici / İdare"
	else:
		r_type = "Personel"
	return r_type, eff_title


def import_school_people_as_diners(
	connect_db_fn: Callable[[], sqlite3.Connection],
	person_ids: list[int],
	*,
	daily_meals_count: int = 1,
) -> int:
	"""Revir veritabanındaki öğrenci/personel kayıtlarını gerçek meslek/ünvan bilgisiyle yemek yiyenler listesine bağlar."""
	added = 0
	if not person_ids:
		return 0
	with connect_db_fn() as conn:
		ensure_cafeteria_tables(conn)
		ph = ",".join("?" for _ in person_ids)
		rows = conn.execute(
			f"""SELECT s.id, s.full_name, s.person_type, COALESCE(s.notes, '') AS revir_notes,
					   COALESCE(c.name, '—') AS class_name,
					   COALESCE(hp.allergies, '') AS allergies
				FROM students s
				LEFT JOIN classes c ON c.id = s.class_id
				LEFT JOIN health_profiles hp ON hp.student_id = s.id
				WHERE s.id IN ({ph})""",
			[int(x) for x in person_ids],
		).fetchall()
		for r in rows:
			role, role_title = _map_school_person_role(str(r["person_type"] or "Öğrenci"), str(r["revir_notes"] or ""))
			dept_lbl = str(r["class_name"] or "—")
			if dept_lbl in ("—", "Sivil / Diğer") and role_title and role_title != "Öğrenci":
				dept_lbl = role_title
			exists = conn.execute("SELECT id, role_title FROM cafeteria_diners WHERE student_id=?", (int(r["id"]),)).fetchone()
			if exists:
				new_rt = str(exists["role_title"] or "").strip() or role_title
				conn.execute(
					"UPDATE cafeteria_diners SET is_active=1, role_type=?, role_title=? WHERE id=?",
					(role, new_rt, int(exists["id"])),
				)
				continue
			conn.execute(
				"""INSERT INTO cafeteria_diners(
					student_id, full_name, role_type, role_title, class_or_dept, daily_meals_count,
					fee_exempt, allergies_override, is_active, start_date, notes
				) VALUES (?, ?, ?, ?, ?, ?, 0, ?, 1, ?, '')""",
				(int(r["id"]), r["full_name"], role, role_title, dept_lbl, max(1, int(daily_meals_count)), r["allergies"], date.today().isoformat()),
			)
			added += 1
	return added


def get_diners(connect_db_fn: Callable[[], sqlite3.Connection], active_only: bool = True) -> list[dict[str, Any]]:
	with connect_db_fn() as conn:
		ensure_cafeteria_tables(conn)
		sql = """SELECT d.*, COALESCE(hp.allergies, '') AS revir_allergies,
						COALESCE(s.person_type, '') AS revir_person_type,
						COALESCE(s.notes, '') AS revir_notes,
						COALESCE(s.guardian_name, '') AS guardian_name,
						COALESCE(s.guardian_phone, '') AS guardian_phone
				 FROM cafeteria_diners d
				 LEFT JOIN students s ON s.id = d.student_id
				 LEFT JOIN health_profiles hp ON hp.student_id = d.student_id"""
		if active_only:
			sql += " WHERE d.is_active=1"
		sql += " ORDER BY d.class_or_dept ASC, d.full_name ASC"
		out: list[dict[str, Any]] = []
		for r in conn.execute(sql).fetchall():
			item = dict(r)
			grp, eff_title = resolve_diner_role_group_and_title(item)
			item["fee_group"] = grp
			item["effective_role_title"] = eff_title
			if not str(item.get("role_title") or "").strip():
				item["role_title"] = eff_title
			out.append(item)
		out.sort(key=lambda x: ui.tr_alpha_sort_key(x.get("full_name")))
		return out


def get_fee_collection_candidates(
	connect_db_fn: Callable[[], sqlite3.Connection],
	app_cfg: dict[str, str] | None = None,
	*,
	group_filter: str = "Tümü",
	balances: list[dict[str, Any]] | None = None,
) -> list[dict[str, Any]]:
	"""
	Ayarlar'da ücret tahsilatına açılan grup/meslek/ünvanlara uyan aktif aboneleri ve
	henüz yemek listesine eklenmemiş okul/veli kayıtlarını birleşik biçimde döndürür.
	"""
	policy = parse_fee_collection_policy(app_cfg)
	bal_by_did = {int(b["diner_id"]): b for b in (balances or []) if b.get("diner_id") is not None}
	diners = get_diners(connect_db_fn, active_only=True)
	linked_sids: set[int] = set()
	active_name_fold: set[str] = set()
	candidates: list[dict[str, Any]] = []

	for d in diners:
		if d.get("student_id"):
			linked_sids.add(int(d["student_id"]))
		active_name_fold.add(_tr_fold(d.get("full_name")))
		if not is_diner_fee_eligible(d, policy):
			continue
		grp = str(d.get("fee_group") or "🧑‍💼 Memur, İdari & Teknik Kadro")
		if group_filter and group_filter != "Tümü" and grp != group_filter:
			continue
		did = int(d["id"])
		b = bal_by_did.get(did) or {}
		candidates.append({
			"candidate_key": f"diner:{did}",
			"source_kind": "diner",
			"diner_id": did,
			"student_id": d.get("student_id"),
			"full_name": str(d["full_name"]),
			"fee_group": grp,
			"role_title": str(d.get("effective_role_title") or d.get("role_title") or d.get("role_type") or ""),
			"class_or_dept": str(d.get("class_or_dept") or ""),
			"guardian_name": str(d.get("guardian_name") or ""),
			"expected_amount": float(b.get("expected_amount") or 0.0),
			"paid_amount": float(b.get("paid_amount") or 0.0),
			"remaining_amount": float(b.get("remaining_amount") or 0.0),
			"status_label": str(b.get("status_label") or "Tahakkuk Yok"),
		})

	with connect_db_fn() as conn:
		ensure_cafeteria_tables(conn)
		all_sids_in_caf = {
			int(r["student_id"])
			for r in conn.execute("SELECT student_id FROM cafeteria_diners WHERE student_id IS NOT NULL").fetchall()
		}
		stu_rows = conn.execute(
			"""SELECT s.id, s.full_name, s.person_type, COALESCE(s.notes, '') AS revir_notes,
					  COALESCE(s.guardian_name, '') AS guardian_name,
					  COALESCE(c.name, '—') AS class_name
			   FROM students s
			   LEFT JOIN classes c ON c.id = s.class_id
			   ORDER BY s.person_type ASC, c.name ASC, s.full_name ASC"""
		).fetchall()

	seen_guardians: set[str] = set()
	for sr in stu_rows:
		sid = int(sr["id"])
		ptype = str(sr["person_type"] or "Öğrenci")
		notes = str(sr["revir_notes"] or "")
		cls_nm = str(sr["class_name"] or "—")
		g_name = re.sub(r"\s+", " ", str(sr["guardian_name"] or "").strip())

		if sid not in all_sids_in_caf and sid not in linked_sids:
			r_type, eff_title = _map_school_person_role(ptype, notes)
			probe = {
				"full_name": sr["full_name"],
				"role_type": r_type,
				"role_title": eff_title,
				"revir_person_type": ptype,
				"revir_notes": notes,
				"fee_exempt": 0,
			}
			grp, eff_title = resolve_diner_role_group_and_title(probe)
			if is_diner_fee_eligible(probe, policy) and (not group_filter or group_filter == "Tümü" or grp == group_filter):
				dept = cls_nm if cls_nm not in ("—", "Sivil / Diğer") else eff_title
				candidates.append({
					"candidate_key": f"school:{sid}",
					"source_kind": "school_person",
					"diner_id": None,
					"student_id": sid,
					"full_name": str(sr["full_name"]),
					"fee_group": grp,
					"role_title": eff_title,
					"class_or_dept": dept,
					"guardian_name": g_name,
					"expected_amount": 0.0,
					"paid_amount": 0.0,
					"remaining_amount": 0.0,
					"status_label": "Rehber · Yeni Abone",
				})

		if g_name and policy.get("include_student_guardians"):
			g_probe = {"full_name": g_name, "role_type": "Veli", "role_title": "Veli", "fee_exempt": 0}
			g_fold = _tr_fold(g_name)
			if (
				g_fold not in active_name_fold
				and g_fold not in seen_guardians
				and is_diner_fee_eligible(g_probe, policy)
				and (not group_filter or group_filter == "Tümü" or group_filter == "👨‍👩‍👧 Veliler & Misafirler")
			):
				seen_guardians.add(g_fold)
				candidates.append({
					"candidate_key": f"guardian:{sid}",
					"source_kind": "student_guardian",
					"diner_id": None,
					"student_id": sid,
					"full_name": g_name,
					"fee_group": "👨‍👩‍👧 Veliler & Misafirler",
					"role_title": "Veli",
					"class_or_dept": f"Veli ({sr['full_name']} · {cls_nm})",
					"guardian_name": g_name,
					"expected_amount": 0.0,
					"paid_amount": 0.0,
					"remaining_amount": 0.0,
					"status_label": "Öğrenci Velisi",
				})

	candidates.sort(key=lambda c: (0 if c["source_kind"] == "diner" else 1, -c["remaining_amount"], _tr_fold(c["full_name"])))
	return candidates


def deactivate_diner_by_id(connect_db_fn: Callable[[], sqlite3.Connection], diner_id: int, end_date: str = "") -> None:
	"""Aboneyi geçmiş tahakkuk ve kasa kayıtlarını silmeden pasife alır."""
	e_dt = str(end_date or date.today().isoformat()).strip()[:10]
	with connect_db_fn() as conn:
		ensure_cafeteria_tables(conn)
		conn.execute(
			"UPDATE cafeteria_diners SET is_active=0, end_date=? WHERE id=?",
			(e_dt, int(diner_id)),
		)


def reactivate_diner_by_id(connect_db_fn: Callable[[], sqlite3.Connection], diner_id: int) -> None:
	"""Pasif yemekhane abonesini yeniden aktif listeye alır."""
	with connect_db_fn() as conn:
		ensure_cafeteria_tables(conn)
		conn.execute(
			"UPDATE cafeteria_diners SET is_active=1, end_date='' WHERE id=?",
			(int(diner_id),),
		)


def delete_diner_by_id(connect_db_fn: Callable[[], sqlite3.Connection], diner_id: int, *, force: bool = False) -> None:
	with connect_db_fn() as conn:
		ensure_cafeteria_tables(conn)
		if not force:
			has_fees = conn.execute("SELECT 1 FROM cafeteria_monthly_fees WHERE diner_id=? LIMIT 1", (int(diner_id),)).fetchone()
			has_cash = conn.execute("SELECT 1 FROM cafeteria_cash_ledger WHERE diner_id=? LIMIT 1", (int(diner_id),)).fetchone()
			if has_fees or has_cash:
				raise ValueError("Bu abonenin geçmiş tahakkuk veya tahsilat kayıtları bulunuyor; geçmişi korumak için 'Pasife Al' kullanın.")
		conn.execute("DELETE FROM cafeteria_diners WHERE id=?", (int(diner_id),))


def generate_or_refresh_monthly_fees(
	connect_db_fn: Callable[[], sqlite3.Connection],
	year_month: str,
	*,
	student_meal_price: float,
	staff_meal_price: float | None = None,
	guest_meal_price: float | None = None,
	workdays_override: int | None = None,
	reset_planned_days: bool = False,
) -> int:
	"""
	Seçili ayın iş günü sayısı × günlük öğün × öğün ücreti + devreden bakiye - indirim formülüyle
	aktif yemek yiyenlerin aylık ücret tahakkuklarını hesaplar ve günceller.
	"""
	ym = str(year_month or date.today().strftime("%Y-%m"))[:7]
	if workdays_override is not None:
		workdays = max(0, int(workdays_override))
	else:
		days_info = get_month_workdays_info(connect_db_fn, ym)
		workdays = sum(1 for d in days_info if d.get("is_workday"))

	stu_p = max(0.0, float(student_meal_price or 0.0))
	stf_p = max(0.0, float(staff_meal_price)) if staff_meal_price is not None else stu_p
	gst_p = max(0.0, float(guest_meal_price)) if guest_meal_price is not None else (stu_p if staff_meal_price is None else stf_p)
	diners = get_diners(connect_db_fn, active_only=True)
	now_iso = datetime.now().isoformat(timespec="minutes")
	count = 0

	with connect_db_fn() as conn:
		ensure_cafeteria_tables(conn)
		_assert_period_unlocked_conn(conn, ym)
		for dn in diners:
			did = int(dn["id"])
			is_exempt = bool(dn.get("fee_exempt")) or dn.get("role_type") == "Burslu / Ücretsiz"
			grp = dn.get("fee_group") or resolve_diner_role_group_and_title(dn)[0]
			if is_exempt:
				unit_p = 0.0
			elif grp == "🎓 Öğrenciler":
				unit_p = stu_p
			elif grp == "👨‍👩‍👧 Veliler & Misafirler":
				unit_p = stu_p if (dn.get("role_type") == "Misafir" and guest_meal_price is None) else gst_p
			else:
				unit_p = stf_p
			cur_row = conn.execute(
				"SELECT * FROM cafeteria_monthly_fees WHERE year_month=? AND diner_id=?",
				(ym, did),
			).fetchone()
			meals_pd = int(cur_row["meals_per_day"]) if (cur_row and not reset_planned_days) else int(dn.get("daily_meals_count") or 1)
			p_days = workdays if (cur_row is None or reset_planned_days) else int(cur_row["planned_days"])
			disc = float(cur_row["discount_or_adjustment"]) if cur_row else 0.0
			carry = float(cur_row["carry_forward_debt"] or 0.0) if cur_row and "carry_forward_debt" in cur_row.keys() else 0.0
			exp_amt = 0.0 if is_exempt else max(0.0, round(p_days * meals_pd * unit_p + carry - disc, 2))
			conn.execute(
				"""INSERT INTO cafeteria_monthly_fees(
					year_month, diner_id, workdays_in_month, planned_days, meals_per_day,
					unit_meal_price, discount_or_adjustment, carry_forward_debt, expected_amount, note, updated_at
				) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
				ON CONFLICT(year_month, diner_id) DO UPDATE SET
					workdays_in_month=excluded.workdays_in_month,
					planned_days=excluded.planned_days,
					meals_per_day=excluded.meals_per_day,
					unit_meal_price=excluded.unit_meal_price,
					discount_or_adjustment=excluded.discount_or_adjustment,
					carry_forward_debt=excluded.carry_forward_debt,
					expected_amount=excluded.expected_amount,
					updated_at=excluded.updated_at""",
				(ym, did, workdays, p_days, meals_pd, unit_p, disc, carry, exp_amt, (cur_row["note"] if cur_row else ""), now_iso),
			)
			count += 1
	return count


def update_monthly_fee_row(
	connect_db_fn: Callable[[], sqlite3.Connection],
	fee_id: int,
	*,
	planned_days: int,
	meals_per_day: int,
	unit_meal_price: float,
	discount_or_adjustment: float = 0.0,
	carry_forward_debt: float | None = None,
	note: str = "",
) -> None:
	p_days = max(0, int(planned_days))
	mpd = max(1, min(3, int(meals_per_day)))
	up = max(0.0, float(unit_meal_price))
	disc = float(discount_or_adjustment or 0.0)
	now_iso = datetime.now().isoformat(timespec="minutes")
	with connect_db_fn() as conn:
		ensure_cafeteria_tables(conn)
		r_existing = conn.execute("SELECT year_month, carry_forward_debt, note FROM cafeteria_monthly_fees WHERE id=?", (int(fee_id),)).fetchone()
		if r_existing:
			_assert_period_unlocked_conn(conn, str(r_existing["year_month"] or ""))
		if carry_forward_debt is None:
			cf_val = float(r_existing["carry_forward_debt"] or 0.0) if r_existing else 0.0
			cur_note = note.strip() or (str(r_existing["note"] or "") if r_existing else "")
		else:
			cf_val = float(carry_forward_debt or 0.0)
			cur_note = note.strip()
		exp_amt = max(0.0, round(p_days * mpd * up + cf_val - disc, 2))
		conn.execute(
			"""UPDATE cafeteria_monthly_fees
			   SET planned_days=?, meals_per_day=?, unit_meal_price=?, discount_or_adjustment=?,
			       carry_forward_debt=?, expected_amount=?, note=?, updated_at=?
			   WHERE id=?""",
			(p_days, mpd, up, disc, cf_val, exp_amt, cur_note, now_iso, int(fee_id)),
		)


def carry_forward_unpaid_balances(
	connect_db_fn: Callable[[], sqlite3.Connection],
	from_year_month: str,
	to_year_month: str,
) -> int:
	"""Önceki ayda ödenmeyen kalan borcu (veya fazla ödemeyi) hedef ayın `carry_forward_debt` sütununa aktarır."""
	prev_summary = get_cash_summary_and_diner_balances(connect_db_fn, from_year_month)
	prev_bal_by_did = {
		int(b["diner_id"]): round(float(b["expected_amount"]) - float(b["paid_amount"]), 2)
		for b in prev_summary["balances"]
	}
	if not prev_bal_by_did:
		return 0
	to_ym = str(to_year_month)[:7]
	now_iso = datetime.now().isoformat(timespec="minutes")
	updated = 0
	with connect_db_fn() as conn:
		ensure_cafeteria_tables(conn)
		_assert_period_unlocked_conn(conn, to_ym)
		rows = conn.execute("SELECT * FROM cafeteria_monthly_fees WHERE year_month=?", (to_ym,)).fetchall()
		for r in rows:
			did = int(r["diner_id"])
			if did not in prev_bal_by_did:
				continue
			cf = prev_bal_by_did[did]
			exp_amt = max(0.0, round(float(r["planned_days"]) * float(r["meals_per_day"]) * float(r["unit_meal_price"]) + cf - float(r["discount_or_adjustment"]), 2))
			conn.execute(
				"UPDATE cafeteria_monthly_fees SET carry_forward_debt=?, expected_amount=?, updated_at=? WHERE id=?",
				(cf, exp_amt, now_iso, int(r["id"])),
			)
			updated += 1
	return updated


def record_cash_transaction(
	connect_db_fn: Callable[[], sqlite3.Connection],
	*,
	tx_date: str,
	tx_type: str,
	amount: float,
	diner_id: int | None = None,
	for_person_name: str = "",
	delivered_by_name: str = "",
	received_by_name: str = "",
	payment_method: str = "Nakit",
	receipt_no: str = "",
	notes: str = "",
	year_month: str | None = None,
) -> int:
	"""
	Kasa defterine hareket ekler:
	- `IN_PAYMENT`: Tahsilat (getiren isim + öğrenci/kişi + miktar kasaya girer)
	- `OUT_SCHOOL_HANDOVER`: Kasadan okula teslim edilen para (kasadan çıkar)
	- `OUT_REFUND_OR_PETTY`: İade veya kasadan harcama (kasadan çıkar)
	"""
	amt = round(max(0.0, float(amount or 0.0)), 2)
	if amt <= 0:
		raise ValueError("Tutar 0'dan büyük olmalıdır.")
	dt_s = str(tx_date or date.today().isoformat()).strip()[:10]
	ym = str(year_month or dt_s[:7])[:7]
	valid_types = {"IN_PAYMENT", "OUT_SCHOOL_HANDOVER", "OUT_REFUND_OR_PETTY"}
	t_type = tx_type if tx_type in valid_types else "IN_PAYMENT"
	now_iso = datetime.now().isoformat(timespec="minutes")

	with connect_db_fn() as conn:
		ensure_cafeteria_tables(conn)
		_assert_period_unlocked_conn(conn, ym)
		for_nm = str(for_person_name or "").strip()
		if diner_id and not for_nm:
			dn = conn.execute("SELECT full_name FROM cafeteria_diners WHERE id=?", (int(diner_id),)).fetchone()
			if dn:
				for_nm = str(dn["full_name"])
		cur = conn.execute(
			"""INSERT INTO cafeteria_cash_ledger(
				tx_date, year_month, tx_type, diner_id, for_person_name,
				delivered_by_name, received_by_name, amount, payment_method, receipt_no, notes, created_at
			) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)""",
			(
				dt_s, ym, t_type, int(diner_id) if diner_id else None, for_nm,
				str(delivered_by_name or "").strip(), str(received_by_name or "").strip(),
				amt, str(payment_method or "Nakit").strip(), str(receipt_no or "").strip(),
				str(notes or "").strip(), now_iso,
			),
		)
		return int(cur.lastrowid)


def delete_cash_transaction(connect_db_fn: Callable[[], sqlite3.Connection], tx_id: int) -> None:
	with connect_db_fn() as conn:
		ensure_cafeteria_tables(conn)
		trow = conn.execute("SELECT year_month FROM cafeteria_cash_ledger WHERE id=?", (int(tx_id),)).fetchone()
		if trow:
			_assert_period_unlocked_conn(conn, str(trow["year_month"] or ""))
		conn.execute("DELETE FROM cafeteria_cash_ledger WHERE id=?", (int(tx_id),))


def record_bulk_sibling_payments(
	connect_db_fn: Callable[[], sqlite3.Connection],
	*,
	tx_date: str,
	delivered_by_name: str,
	allocations: list[dict[str, Any]],
	payment_method: str = "Nakit",
	receipt_no: str = "",
	notes: str = "",
	year_month: str | None = None,
) -> list[int]:
	"""Tek kişinin (ör. veli) birden fazla öğrenci için getirdiği ödemeyi kasa defterine kalem kalem işler."""
	created_ids: list[int] = []
	for alloc in (allocations or []):
		if not isinstance(alloc, dict):
			continue
		amt = round(max(0.0, _safe_float(alloc.get("amount"), 0.0)), 2)
		if amt <= 0:
			continue
		did = alloc.get("diner_id")
		tx_id = record_cash_transaction(
			connect_db_fn,
			tx_date=tx_date,
			tx_type="IN_PAYMENT",
			amount=amt,
			diner_id=int(did) if did else None,
			for_person_name=str(alloc.get("for_person_name") or ""),
			delivered_by_name=delivered_by_name,
			payment_method=payment_method,
			receipt_no=receipt_no,
			notes=str(alloc.get("notes") or notes or "Toplu / Kardeş Tahsilatı").strip(),
			year_month=year_month,
		)
		created_ids.append(tx_id)
	return created_ids


def get_cash_summary_and_diner_balances(
	connect_db_fn: Callable[[], sqlite3.Connection],
	year_month: str,
) -> dict[str, Any]:
	"""Seçili ay tahakkuk/bakiye çizelgesi (son getiren dahil) ile hem aylık hem tüm zamanlar kasa net bakiyesini döndürür."""
	ym = str(year_month or date.today().strftime("%Y-%m"))[:7]
	with connect_db_fn() as conn:
		ensure_cafeteria_tables(conn)
		fee_rows = conn.execute(
			"""SELECT f.*, d.full_name, d.role_type, COALESCE(d.role_title, '') AS role_title,
					  d.class_or_dept, d.fee_exempt,
					  COALESCE(s.person_type, '') AS revir_person_type,
					  COALESCE(s.notes, '') AS revir_notes,
					  COALESCE(s.guardian_name, '') AS guardian_name
			   FROM cafeteria_monthly_fees f
			   JOIN cafeteria_diners d ON d.id = f.diner_id
			   LEFT JOIN students s ON s.id = d.student_id
			   WHERE f.year_month=?
			   ORDER BY d.class_or_dept ASC, d.full_name ASC""",
			(ym,),
		).fetchall()
		paid_rows = conn.execute(
			"""SELECT diner_id, COALESCE(SUM(amount), 0) AS paid
			   FROM cafeteria_cash_ledger
			   WHERE year_month=? AND tx_type='IN_PAYMENT' AND diner_id IS NOT NULL
			   GROUP BY diner_id""",
			(ym,),
		).fetchall()
		paid_map = {int(r["diner_id"]): float(r["paid"] or 0.0) for r in paid_rows}

		month_tx = [
			dict(r)
			for r in conn.execute(
				"SELECT * FROM cafeteria_cash_ledger WHERE year_month=? ORDER BY tx_date DESC, id DESC",
				(ym,),
			).fetchall()
		]
		all_tx_sums = conn.execute(
			"""SELECT
				COALESCE(SUM(CASE WHEN tx_type='IN_PAYMENT' THEN amount ELSE 0 END), 0) AS tot_in,
				COALESCE(SUM(CASE WHEN tx_type='OUT_SCHOOL_HANDOVER' THEN amount ELSE 0 END), 0) AS tot_handover,
				COALESCE(SUM(CASE WHEN tx_type='OUT_REFUND_OR_PETTY' THEN amount ELSE 0 END), 0) AS tot_other_out
			   FROM cafeteria_cash_ledger"""
		).fetchone()

	last_pay_info: dict[int, tuple[str, str]] = {}
	for t in month_tx:
		if t.get("tx_type") == "IN_PAYMENT" and t.get("diner_id"):
			did_k = int(t["diner_id"])
			if did_k not in last_pay_info:
				last_pay_info[did_k] = (str(t.get("delivered_by_name") or ""), str(t.get("tx_date") or ""))

	balances: list[dict[str, Any]] = []
	month_expected = 0.0
	month_paid_matched = 0.0
	for fr in fee_rows:
		d = dict(fr)
		did = int(d["diner_id"])
		exp = round(float(d.get("expected_amount") or 0.0), 2)
		paid = round(paid_map.get(did, 0.0), 2)
		rem = round(exp - paid, 2)
		if d.get("fee_exempt") or d.get("role_type") == "Burslu / Ücretsiz" or exp == 0:
			st = "Muaf / Burslu"
		elif paid >= exp:
			st = "🟢 Ödendi"
		elif paid > 0:
			st = "🟡 Kısmi Ödeme"
		else:
			st = "🔴 Ödenmedi"
		d["paid_amount"] = paid
		d["remaining_amount"] = max(0.0, rem)
		d["status_label"] = st
		d["carry_forward_debt"] = round(float(d.get("carry_forward_debt") or 0.0), 2)
		grp_b, title_b = resolve_diner_role_group_and_title(d)
		d["fee_group"] = grp_b
		d["effective_role_title"] = title_b
		lp = last_pay_info.get(did, ("", ""))
		d["last_delivered_by"] = lp[0]
		d["last_payment_date"] = lp[1]
		balances.append(d)
		month_expected += exp
		month_paid_matched += paid

	balances.sort(key=lambda x: ui.tr_alpha_sort_key(x.get("full_name")))

	m_in = sum(float(t["amount"] or 0.0) for t in month_tx if t["tx_type"] == "IN_PAYMENT")
	m_hand = sum(float(t["amount"] or 0.0) for t in month_tx if t["tx_type"] == "OUT_SCHOOL_HANDOVER")
	m_out_other = sum(float(t["amount"] or 0.0) for t in month_tx if t["tx_type"] == "OUT_REFUND_OR_PETTY")

	tot_in = float(all_tx_sums["tot_in"] or 0.0)
	tot_hand = float(all_tx_sums["tot_handover"] or 0.0)
	tot_other = float(all_tx_sums["tot_other_out"] or 0.0)
	vault_balance = round(tot_in - tot_hand - tot_other, 2)

	return {
		"balances": balances,
		"month_transactions": month_tx,
		"month_expected": round(month_expected, 2),
		"month_collected": round(m_in, 2),
		"month_handover": round(m_hand, 2),
		"month_other_out": round(m_out_other, 2),
		"month_net": round(m_in - m_hand - m_out_other, 2),
		"month_remaining": round(max(0.0, month_expected - month_paid_matched), 2),
		"vault_total_in": round(tot_in, 2),
		"vault_total_handover": round(tot_hand, 2),
		"vault_total_other_out": round(tot_other, 2),
		"vault_balance": vault_balance,
	}


def build_payment_receipt_docx(
	connect_db_fn: Callable[[], sqlite3.Connection],
	*,
	tx_id: int,
	school_meta: dict[str, str] | None = None,
) -> bytes:
	"""Tekil bir ücret tahsilatı (`IN_PAYMENT`) için resmi Yemekhane Tahsilat Alındı Makbuzu (.docx) üretir."""
	dx = _ensure_docx_mod()
	docx = dx["docx"]
	Cm, Pt, RGBColor = dx["Cm"], dx["Pt"], dx["RGBColor"]
	with connect_db_fn() as conn:
		ensure_cafeteria_tables(conn)
		tx_r = conn.execute("SELECT * FROM cafeteria_cash_ledger WHERE id=?", (int(tx_id),)).fetchone()
		if not tx_r:
			raise ValueError(f"Tahsilat kaydı bulunamadı (#{tx_id}).")
		tx = dict(tx_r)
	ym = str(tx.get("year_month") or date.today().strftime("%Y-%m"))[:7]
	cash = get_cash_summary_and_diner_balances(connect_db_fn, ym)
	rem_bal = None
	if tx.get("diner_id"):
		for b in cash["balances"]:
			if int(b["diner_id"]) == int(tx["diner_id"]):
				rem_bal = b["remaining_amount"]
				break

	meta = school_meta or {}
	doc = docx.Document()
	for s in doc.sections:
		s.top_margin = Cm(1.4)
		s.bottom_margin = Cm(1.4)
		s.left_margin = Cm(1.6)
		s.right_margin = Cm(1.6)

	for txt_l, fsz, bf, col in [
		(meta.get("institution_top_header") or "T.C. MİLLÎ EĞİTİM BAKANLIĞI", 9.5, False, RGBColor(100, 116, 139)),
		((meta.get("school_name") or "OKUL YEMEKHANESİ").upper(), 12.5, True, RGBColor(15, 118, 110)),
		(f"YEMEKHANE ÜCRET TAHSİLAT ALINDI MAKBUZU (Kayıt #{int(tx_id)})", 11.0, True, RGBColor(30, 41, 59)),
	]:
		p = doc.add_paragraph()
		p.alignment = dx["WD_ALIGN_PARAGRAPH"].CENTER
		p.paragraph_format.space_after = Pt(2)
		rr = p.add_run(txt_l)
		rr.font.name = "Calibri"
		rr.font.size = Pt(fsz)
		rr.bold = bf
		rr.font.color.rgb = col

	kv = [
		("Makbuz / Kayıt Tarihi", str(tx.get("tx_date") or "")),
		("Dönem", _fmt_ym(ym)),
		("Kimin Adına (Öğrenci / Abone)", str(tx.get("for_person_name") or "—")),
		("Ücreti Getiren / Ödeyen İsim", str(tx.get("delivered_by_name") or "—")),
		("Tahsil Edilen Tutar", f"{float(tx.get('amount') or 0.0):,.2f} ₺"),
		("Ödeme Yöntemi", str(tx.get("payment_method") or "Nakit")),
		("Makbuz / Açıklama", f"{tx.get('receipt_no') or ''} {tx.get('notes') or ''}".strip() or "—"),
	]
	if rem_bal is not None:
		kv.append(("Bu Ödeme Sonrası Dönem Kalanı", f"{float(rem_bal):,.2f} ₺"))

	tbl = doc.add_table(rows=len(kv), cols=2)
	tbl.alignment = dx["WD_TABLE_ALIGNMENT"].CENTER
	for ri, (k, v) in enumerate(kv):
		c1, c2 = tbl.cell(ri, 0), tbl.cell(ri, 1)
		_style_docx_cell(dx, c1, "F1F5F9")
		_style_docx_cell(dx, c2, "FFFFFF")
		r1 = c1.paragraphs[0].add_run(k)
		r1.bold = True
		r1.font.size = Pt(9.5)
		r2 = c2.paragraphs[0].add_run(v)
		r2.font.size = Pt(9.5)

	p_sp = doc.add_paragraph()
	p_sp.paragraph_format.space_before = Pt(18)
	stbl = doc.add_table(rows=1, cols=2)
	stbl.alignment = dx["WD_TABLE_ALIGNMENT"].CENTER
	for ci, (r_l, nm_l) in enumerate([
		("Ödemeyi Yapan / Getiren", str(tx.get("delivered_by_name") or "........................")),
		("Tahsil Eden Yetkili", str(tx.get("received_by_name") or meta.get("nurse_name") or "........................")),
	]):
		sc = stbl.cell(0, ci)
		sp = sc.paragraphs[0]
		sp.alignment = dx["WD_ALIGN_PARAGRAPH"].CENTER
		sr1 = sp.add_run(f"{r_l}\n")
		sr1.bold = True
		sr1.font.size = Pt(9.5)
		sr2 = sp.add_run(f"{nm_l}\n\nİmza / Tarih")
		sr2.font.size = Pt(8.5)

	buf = io.BytesIO()
	doc.save(buf)
	return buf.getvalue()



def get_budget_and_pnl_summary(
	connect_db_fn: Callable[[], sqlite3.Connection],
	year_month: str,
) -> dict[str, Any]:
	"""Seçili ay ve tüm zamanlar için yemekhane Aidat Geliri vs Fatura/Mutfak Gideri bütçe denkliğini hesaplar."""
	ym = str(year_month or date.today().strftime("%Y-%m"))[:7]
	cash = get_cash_summary_and_diner_balances(connect_db_fn, ym)
	exp = get_expense_summary_stats(connect_db_fn, ym)
	month_net_cash_vs_exp = round(cash["month_collected"] - exp["month_total"], 2)
	month_net_accrual_vs_exp = round(cash["month_expected"] - exp["month_total"], 2)
	all_net_vs_exp = round(cash["vault_total_in"] - exp["all_time_total"], 2)
	coll_rate = round((cash["month_collected"] / cash["month_expected"] * 100.0), 1) if cash["month_expected"] > 0 else 0.0
	return {
		"year_month": ym,
		"month_expected": cash["month_expected"],
		"month_collected": cash["month_collected"],
		"collection_rate_pct": coll_rate,
		"month_expenses": exp["month_total"],
		"month_paid_expenses": exp["month_paid_total"],
		"month_pending_expenses": exp["month_pending_total"],
		"month_net_cash_vs_exp": month_net_cash_vs_exp,
		"month_net_accrual_vs_exp": month_net_accrual_vs_exp,
		"all_time_collected": cash["vault_total_in"],
		"all_time_expenses": exp["all_time_total"],
		"all_time_net_vs_exp": all_net_vs_exp,
		"vault_balance": cash["vault_balance"],
		"by_expense_category": exp["by_category"],
	}


def build_cash_handover_docx(
	connect_db_fn: Callable[[], sqlite3.Connection],
	*,
	year_month: str,
	school_meta: dict[str, str] | None = None,
	deliverer_name: str = "",
	receiver_name: str = "",
) -> bytes:
	"""Seçili ayın yemekhane kasa tahsilatı ve okula teslim tutanağını Word (.docx) olarak üretir."""
	dx = _ensure_docx_mod()
	docx = dx["docx"]
	Cm, Pt, RGBColor = dx["Cm"], dx["Pt"], dx["RGBColor"]
	summary = get_cash_summary_and_diner_balances(connect_db_fn, year_month)
	yy, mm = [int(x) for x in str(year_month)[:7].split("-")]
	m_lbl = f"{TR_MONTH_NAMES.get(mm, mm)} {yy}"
	meta = school_meta or {}

	doc = docx.Document()
	for s in doc.sections:
		s.top_margin = Cm(1.3)
		s.bottom_margin = Cm(1.3)
		s.left_margin = Cm(1.4)
		s.right_margin = Cm(1.4)

	for txt_l, fsz, bf, col in [
		(meta.get("institution_top_header") or "T.C. MİLLÎ EĞİTİM BAKANLIĞI", 10, False, RGBColor(100, 116, 139)),
		((meta.get("school_name") or "OKUL YEMEKHANESİ").upper(), 13, True, RGBColor(15, 118, 110)),
		(f"{m_lbl} YEMEKHANE TAHSİLAT VE OKULA KASA TESLİM TUTANAĞI", 11.5, True, RGBColor(30, 41, 59)),
	]:
		p = doc.add_paragraph()
		p.alignment = dx["WD_ALIGN_PARAGRAPH"].CENTER
		p.paragraph_format.space_after = Pt(2)
		r = p.add_run(txt_l)
		r.font.name = "Calibri"
		r.font.size = Pt(fsz)
		r.bold = bf
		r.font.color.rgb = col

	kv_rows = [
		("Dönem", m_lbl),
		("Aylık Beklenen Toplam Aidat", f"{summary['month_expected']:,.2f} ₺"),
		("Dönem Tahsilatı (Kasaya Giren)", f"{summary['month_collected']:,.2f} ₺"),
		("Dönem Okula Teslim Edilen", f"{summary['month_handover']:,.2f} ₺"),
		("Kalan Bekleyen Aidat", f"{summary['month_remaining']:,.2f} ₺"),
		("Güncel Kasa Mevcudu (Tüm Dönemler Net)", f"{summary['vault_balance']:,.2f} ₺"),
	]
	kv_tbl = doc.add_table(rows=len(kv_rows), cols=2)
	kv_tbl.alignment = dx["WD_TABLE_ALIGNMENT"].CENTER
	for idx, (k, v) in enumerate(kv_rows):
		c1, c2 = kv_tbl.cell(idx, 0), kv_tbl.cell(idx, 1)
		_style_docx_cell(dx, c1, "F1F5F9")
		_style_docx_cell(dx, c2, "FFFFFF")
		r1 = c1.paragraphs[0].add_run(k)
		r1.bold = True
		r1.font.size = Pt(9.5)
		r2 = c2.paragraphs[0].add_run(v)
		r2.font.size = Pt(9.5)

	txs = summary["month_transactions"]
	if txs:
		p_t = doc.add_paragraph()
		p_t.paragraph_format.space_before = Pt(10)
		rt = p_t.add_run("Dönem İçi Kasa ve Teslim Hareketleri")
		rt.bold = True
		rt.font.color.rgb = RGBColor(15, 118, 110)

		t_tbl = doc.add_table(rows=len(txs) + 1, cols=6)
		hdrs = ["Tarih", "İşlem Türü", "Kimin Adına", "Getiren / Teslim Alan", "Yöntem / Makbuz", "Tutar (₺)"]
		for ci, h_txt in enumerate(hdrs):
			hc = t_tbl.cell(0, ci)
			_style_docx_cell(dx, hc, "0F766E")
			rr = hc.paragraphs[0].add_run(h_txt)
			rr.bold = True
			rr.font.size = Pt(8.5)
			rr.font.color.rgb = RGBColor(255, 255, 255)
		kind_lbls = {
			"IN_PAYMENT": "Tahsilat (+)",
			"OUT_SCHOOL_HANDOVER": "Okula Teslim (-)",
			"OUT_REFUND_OR_PETTY": "İade/Harcama (-)",
		}
		for ri, tx in enumerate(txs, start=1):
			vals = [
				str(tx.get("tx_date") or ""),
				kind_lbls.get(tx.get("tx_type"), tx.get("tx_type")),
				str(tx.get("for_person_name") or "—"),
				str(tx.get("delivered_by_name") or tx.get("received_by_name") or "—"),
				f"{tx.get('payment_method') or 'Nakit'} {('· ' + tx['receipt_no']) if tx.get('receipt_no') else ''}".strip(),
				f"{float(tx.get('amount') or 0.0):,.2f} ₺",
			]
			for ci, vv in enumerate(vals):
				cc = t_tbl.cell(ri, ci)
				_style_docx_cell(dx, cc, "FFFFFF" if ri % 2 == 1 else "F8FAFC")
				rr = cc.paragraphs[0].add_run(vv)
				rr.font.size = Pt(8.5)

	p_sp = doc.add_paragraph()
	p_sp.paragraph_format.space_before = Pt(16)
	stbl = doc.add_table(rows=1, cols=2)
	stbl.alignment = dx["WD_TABLE_ALIGNMENT"].CENTER
	for ci, (r_lbl, p_nm) in enumerate([
		("Teslim Eden (Yemekhane / Revir Sorumlusu)", deliverer_name or meta.get("nurse_name") or "........................"),
		("Teslim Alan (Okul İdaresi / Müdürü)", receiver_name or meta.get("principal_name") or "........................"),
	]):
		sc = stbl.cell(0, ci)
		sp = sc.paragraphs[0]
		sp.alignment = dx["WD_ALIGN_PARAGRAPH"].CENTER
		sr1 = sp.add_run(f"{r_lbl}\n")
		sr1.bold = True
		sr1.font.size = Pt(9.5)
		sr2 = sp.add_run(f"{p_nm}\n\nİmza / Tarih")
		sr2.font.size = Pt(8.5)

	buf = io.BytesIO()
	doc.save(buf)
	return buf.getvalue()



def build_cafeteria_full_workbook_excel(connect_db_fn: Callable[[], sqlite3.Connection], year_month: str) -> bytes:
	"""Seçili ay için Yemekler, Aylık Menü, Faturalar/Giderler ve Aidat/Kasa çalışma kitabını (.xlsx) üretir."""
	ym = str(year_month or date.today().strftime("%Y-%m"))[:7]
	dishes = get_all_dishes(connect_db_fn)
	plans = get_menu_plans_for_month(connect_db_fn, ym)
	purchases, items = get_purchases_and_items(connect_db_fn, year_month=ym)
	cash = get_cash_summary_and_diner_balances(connect_db_fn, ym)
	app_cfg_xl: dict[str, str] = {}
	try:
		with connect_db_fn() as conn:
			for sr in conn.execute("SELECT key, value FROM app_settings").fetchall():
				app_cfg_xl[str(sr["key"])] = str(sr["value"])
	except Exception:
		pass
	sched_xl = parse_service_schedule_from_cfg(app_cfg_xl)
	ram_xl = get_ramazan_times_for_dates(connect_db_fn, sched_xl["ramazan_province"], [r["plan_date"] for r in plans.values()]) if sched_xl["ramazan_mode"] else {}

	df_dishes = pd.DataFrame([
		{
			"Yemek Adı": d["name"],
			"Kategori": d["category"],
			"Porsiyon (g)": d["portion_g"],
			"Kalori (kcal)": d["total_kcal"],
			"Karbonhidrat (g)": d["carbs_g"],
			"Alerjenler": ", ".join(d.get("allergens") or []),
		}
		for d in dishes
	]) if dishes else pd.DataFrame([{"Bilgi": "Kayıtlı yemek yok"}])

	df_menu = pd.DataFrame([
		{
			"Tarih": rec["plan_date"],
			"Öğün": rec["meal_slot"],
			**({
				"Sahur (İmsak)": ram_xl.get(rec["plan_date"], {}).get("sahur", ""),
				"İftar": ram_xl.get(rec["plan_date"], {}).get("iftar", ""),
			} if sched_xl["ramazan_mode"] else {}),
			"Yemekler": " · ".join(rec.get("dish_names") or []),
			"Kalori (kcal)": rec["total_kcal"],
			"Karbonhidrat (g)": rec["total_carbs_g"],
			"Alerjen Uyarısı": ", ".join(rec.get("allergens") or []) or "Alerjen: Yok",
		}
		for rec in plans.values()
	]) if plans else pd.DataFrame([{"Bilgi": f"{ym} ayı menüsü boş"}])

	df_items = pd.DataFrame([
		{
			"Fatura Tarihi": it["invoice_date"],
			"Fatura No": it.get("invoice_no") or "",
			"Tedarikçi": it.get("supplier_name") or "",
			"Ürün Adı": it["item_name"],
			"Kategori": it["category"],
			"Miktar": it["quantity"],
			"Birim": it["unit_type"],
			"Birim Fiyat (₺)": it["unit_price"],
			"KDV (%)": it["vat_rate"],
			"Tutar (₺)": it["line_total"],
		}
		for it in items
	]) if items else pd.DataFrame([{"Bilgi": f"{ym} ayı ürün/fatura kaydı yok"}])

	df_fees = pd.DataFrame([
		{
			"Ad Soyad": b["full_name"],
			"Statü": b["role_type"],
			"Sınıf/Birim": b.get("class_or_dept") or "",
			"İş Günü": b["planned_days"],
			"Günlük Öğün": b["meals_per_day"],
			"Öğün Ücreti (₺)": b["unit_meal_price"],
			"Devreden (₺)": b.get("carry_forward_debt", 0.0),
			"Beklenen (₺)": b["expected_amount"],
			"Ödenen (₺)": b["paid_amount"],
			"Kalan (₺)": b["remaining_amount"],
			"Son Getiren": b.get("last_delivered_by") or "",
			"Durum": b["status_label"],
		}
		for b in cash["balances"]
	]) if cash["balances"] else pd.DataFrame([{"Bilgi": f"{ym} ayı abone aidat kaydı yok"}])

	df_cash = pd.DataFrame([
		{
			"Tarih": t["tx_date"],
			"Tür": t["tx_type"],
			"Kimin Adına": t.get("for_person_name") or "",
			"Getiren / Teslim Alan": t.get("delivered_by_name") or t.get("received_by_name") or "",
			"Tutar (₺)": t["amount"],
			"Yöntem": t["payment_method"],
			"Makbuz/Not": f"{t.get('receipt_no') or ''} {t.get('notes') or ''}".strip(),
		}
		for t in cash["month_transactions"]
	]) if cash["month_transactions"] else pd.DataFrame([{"Bilgi": f"{ym} ayı kasa hareketi yok"}])

	buf = io.BytesIO()
	with pd.ExcelWriter(buf, engine="openpyxl") as writer:
		df_menu.to_excel(writer, sheet_name="Aylik_Menu", index=False)
		df_dishes.to_excel(writer, sheet_name="Yemekler_Bankasi", index=False)
		df_items.to_excel(writer, sheet_name="Gelen_Urun_Gider", index=False)
		df_fees.to_excel(writer, sheet_name="Abone_Aidat", index=False)
		df_cash.to_excel(writer, sheet_name="Kasa_Defteri", index=False)
		if plans:
			try:
				from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
				ws_m = writer.sheets["Aylik_Menu"]
				unique_dates = [{"date_iso": d_i} for d_i in sorted({str(r["plan_date"])[:10] for r in plans.values()})]
				xl_styles, _ = _build_week_day_style_map(
					unique_dates,
					color_tone=app_cfg_xl.get("cafeteria_menu_color_tone"),
				)
				hdr_fill = PatternFill("solid", fgColor="0F766E")
				hdr_font = Font(color="FFFFFF", bold=True)
				thin_side = Side(style="thin", color="94A3B8")
				cell_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
				for ci in range(1, ws_m.max_column + 1):
					hc = ws_m.cell(row=1, column=ci)
					hc.fill = hdr_fill
					hc.font = hdr_font
					hc.border = cell_border
					hc.alignment = Alignment(horizontal="center", vertical="center")
				for ri in range(2, ws_m.max_row + 1):
					d_val = str(ws_m.cell(row=ri, column=1).value or "")[:10]
					st_xl = xl_styles.get(d_val)
					if not st_xl:
						continue
					r_fill = PatternFill("solid", fgColor=st_xl["bg_word"])
					r_font = Font(color="0F172A")
					for ci in range(1, ws_m.max_column + 1):
						cc = ws_m.cell(row=ri, column=ci)
						cc.fill = r_fill
						cc.font = Font(color=st_xl["date_fg_hex"].lstrip("#"), bold=True) if ci == 1 else r_font
						cc.border = cell_border
			except Exception:
				pass
	return buf.getvalue()


# ==============================================================================
# 7. UI SAYFA BİLEŞENLERİ (5 SEKME)
# ==============================================================================

def _month_options(connect_db_fn: Callable[[], sqlite3.Connection] | None = None) -> tuple[list[str], str]:
	today = date.today()
	opts_set: set[str] = set()
	for off in range(-4, 8):
		tot = today.year * 12 + (today.month - 1) + off
		yy, mm = divmod(tot, 12)
		opts_set.add(f"{yy:04d}-{mm + 1:02d}")
	if callable(connect_db_fn):
		try:
			with connect_db_fn() as conn:
				for tbl in ("cafeteria_menu_plans", "cafeteria_purchases", "cafeteria_monthly_fees", "cafeteria_cash_ledger"):
					for r in conn.execute(f"SELECT DISTINCT year_month FROM {tbl} WHERE TRIM(COALESCE(year_month, '')) != ''").fetchall():
						ym_s = str(r[0] or "")[:7]
						if re.match(r"^\d{4}-\d{2}$", ym_s):
							opts_set.add(ym_s)
		except Exception:
			pass
	cur = f"{today.year:04d}-{today.month:02d}"
	return sorted(opts_set), cur


def _fmt_ym(ym_s: str) -> str:
	try:
		yy, mm = ym_s.split("-")
		return f"{TR_MONTH_NAMES.get(int(mm), mm)} {yy}"
	except Exception:
		return ym_s


def _get_dish_planned_usages(connect_db_fn: Callable[[], sqlite3.Connection], dish_id: int) -> list[dict[str, str]]:
	"""Verilen yemeğin planlı menülerde geçtiği tarih ve öğünleri döndürür."""
	out: list[dict[str, str]] = []
	with connect_db_fn() as conn:
		ensure_cafeteria_tables(conn)
		rows = conn.execute(
			"SELECT plan_date, meal_slot, year_month, dish_ids_json FROM cafeteria_menu_plans ORDER BY plan_date ASC, meal_slot ASC"
		).fetchall()
		for r in rows:
			try:
				d_ids = [int(x) for x in json.loads(r["dish_ids_json"] or "[]")]
			except Exception:
				d_ids = []
			if int(dish_id) in d_ids:
				out.append({"Tarih": str(r["plan_date"]), "Öğün": str(r["meal_slot"]), "Dönem": str(r["year_month"])})
	return out


def _render_dish_editor_body(
	ctx_api: dict[str, Any],
	*,
	editing_dish: dict[str, Any] | None,
	key_prefix: str,
	in_dialog: bool = False,
) -> None:
	"""Yemek adı, makro besinler, AI malzeme çözücü, ölçeklenebilir malzeme tablosu ve alerji/menü etki bölümlerini çizer."""
	connect_db_fn = ctx_api["connect_db"]
	is_on, api_key, model = ctx_api["_get_active_gemini_config"]()
	mask_fn = ctx_api.get("mask_kvkk_value") or (lambda v, *_a, **_kw: str(v or ""))

	sel_sig = f"id:{editing_dish['id']}" if editing_dish else "new"
	sig_k = f"{key_prefix}_loaded_sig"
	draft_k = f"{key_prefix}_edit_draft"
	if ui.session_state.get(sig_k) != sel_sig:
		ui.session_state[sig_k] = sel_sig
		if editing_dish:
			ui.session_state[f"{key_prefix}_name"] = editing_dish["name"]
			ui.session_state[f"{key_prefix}_cat"] = editing_dish["category"] if editing_dish["category"] in DISH_CATEGORIES else DISH_CATEGORIES[1]
			ui.session_state[f"{key_prefix}_port"] = float(editing_dish.get("portion_g") or 250.0)
			ui.session_state[f"{key_prefix}_prot"] = float(editing_dish.get("protein_g") or 0.0)
			ui.session_state[f"{key_prefix}_fat"] = float(editing_dish.get("fat_g") or 0.0)
			ui.session_state[f"{key_prefix}_rec"] = str(editing_dish.get("recipe_notes") or "")
			ui.session_state[f"{key_prefix}_ex_als"] = [a for a in (editing_dish.get("allergens") or []) if a in ALLERGEN_BADGE_MAP]
			ui.session_state[draft_k] = [dict(x) for x in (editing_dish.get("ingredients") or [])]
		else:
			ui.session_state[f"{key_prefix}_name"] = ""
			ui.session_state[f"{key_prefix}_cat"] = DISH_CATEGORIES[1]
			ui.session_state[f"{key_prefix}_port"] = 250.0
			ui.session_state[f"{key_prefix}_prot"] = 0.0
			ui.session_state[f"{key_prefix}_fat"] = 0.0
			ui.session_state[f"{key_prefix}_rec"] = ""
			ui.session_state[f"{key_prefix}_ex_als"] = []
			ui.session_state[draft_k] = []

	# Bölüm 1: Temel Kimlik & Porsiyon
	if in_dialog:
		ui.markdown("##### 1️⃣ Temel Yemek Bilgileri & Porsiyon")
	dc1, dc2, dc3, dc4, dc5 = ui.columns([2.0, 1.3, 0.85, 0.85, 0.85])
	with dc1:
		d_name = ui.text_input("Yemek Adı*", placeholder="Örn: Mercimek Çorbası, İzmir Köfte", key=f"{key_prefix}_name")
	with dc2:
		d_cat = ui.selectbox("Kategori", DISH_CATEGORIES, key=f"{key_prefix}_cat")
	with dc3:
		d_port = ui.number_input("Porsiyon (g)", min_value=20.0, step=10.0, key=f"{key_prefix}_port")
	with dc4:
		d_prot = ui.number_input("Protein (g)", min_value=0.0, step=1.0, key=f"{key_prefix}_prot")
	with dc5:
		d_fat = ui.number_input("Yağ (g)", min_value=0.0, step=1.0, key=f"{key_prefix}_fat")

	# Bölüm 2: AI Malzeme & Besin Çözümleyici
	if in_dialog:
		ui.markdown("##### 2️⃣ Yapay Zekâ Reçete & Malzeme Çözümleyici")
	ai_c1, ai_c2 = ui.columns([2.2, 1.3], vertical_alignment="center")
	with ai_c1:
		ai_note = ui.text_input("AI Reçete İpucu (Opsiyonel)", placeholder="Örn: İlkokul porsiyonu, tereyağlı, glütensiz", key=f"{key_prefix}_ai_note")
	with ai_c2:
		if ui.button("✨ Yapay Zekâ ile Malzeme, Kalori & Alerjen Çıkar", disabled=not is_on, type="primary" if is_on else "secondary", use_container_width=True, key=f"{key_prefix}_btn_ai"):
			if not str(d_name or "").strip():
				ui.warning("Lütfen önce yemek adını yazın.")
			else:
				with ui.spinner(f"Gemini AI '{d_name}' için 1 porsiyon malzeme ve besin analizini çıkarıyor..."):
					ok_d, res_d, used_m = gai.generate_dish_ingredients_and_nutrition_with_gemini(
						api_key=api_key, model=model, dish_name=d_name, category=d_cat, extra_notes=ai_note
					)
				if ok_d:
					ui.session_state[draft_k] = res_d.get("ingredients") or []
					if res_d.get("portion_g"):
						ui.session_state[f"{key_prefix}_port"] = float(res_d["portion_g"])
					if res_d.get("protein_g") is not None:
						ui.session_state[f"{key_prefix}_prot"] = float(res_d.get("protein_g") or 0.0)
					if res_d.get("fat_g") is not None:
						ui.session_state[f"{key_prefix}_fat"] = float(res_d.get("fat_g") or 0.0)
					if res_d.get("recipe_notes"):
						ui.session_state[f"{key_prefix}_rec"] = str(res_d["recipe_notes"])
					ui.success(f"✅ {len(ui.session_state[draft_k])} malzeme Gemini ({used_m}) ile hazırlandı! Tablodan dilediğiniz gibi düzenleyebilirsiniz.")
					ui.rerun(scope="fragment")
				else:
					ui.error(f"AI hatası: {(res_d or {}).get('error', 'Yanıt alınamadı')}")

	# Bölüm 3: Malzeme Listesi & Otomatik Miktar Oranlama
	if in_dialog:
		ui.markdown("##### 3️⃣ Malzeme Listesi & Otomatik Kalori Oranlama")
	draft_ings: list[dict[str, Any]] = ui.session_state.get(draft_k) or []
	auto_scale = ui.checkbox("⚖️ Malzeme miktarını değiştirdiğimde kaloriyi oranla (AI kapalıyken de çalışır)", value=True, key=f"{key_prefix}_autoscale")
	df_ing_in = pd.DataFrame([
		{
			"Malzeme": x.get("ingredient_name") or "",
			"Miktar": _safe_float(x.get("amount"), 0.0),
			"Birim": x.get("unit") if x.get("unit") in INGREDIENT_UNITS else "g",
			"Kalori (kcal)": _safe_float(x.get("kcal_portion"), 0.0),
			"Karb (g)": _safe_float(x.get("carbs_portion_g"), 0.0),
			"Alerjen": _normalize_allergen_label(x.get("allergen_tag") or ""),
		}
		for x in draft_ings
	]) if draft_ings else pd.DataFrame(columns=["Malzeme", "Miktar", "Birim", "Kalori (kcal)", "Karb (g)", "Alerjen"])

	ed_ing_df = ui.data_editor(
		df_ing_in,
		num_rows="dynamic",
		use_container_width=True,
		hide_index=True,
		key=f"{key_prefix}_ing_editor_{sel_sig}",
		column_config={
			"Malzeme": ui.column_config.TextColumn("Malzeme Adı", required=True),
			"Miktar": ui.column_config.NumberColumn("Miktar", min_value=0.0, step=5.0),
			"Birim": ui.column_config.SelectboxColumn("Birim", options=INGREDIENT_UNITS),
			"Kalori (kcal)": ui.column_config.NumberColumn("Kalori (kcal)", min_value=0.0, step=1.0),
			"Karb (g)": ui.column_config.NumberColumn("Karb (g)", min_value=0.0, step=0.5),
			"Alerjen": ui.column_config.SelectboxColumn("Alerjen Uyarısı", options=TR_ALLERGEN_OPTIONS),
		},
	)

	scaled_ings = scale_edited_ingredients(draft_ings, ed_ing_df, auto_scale_nutrition=auto_scale)
	tot_k, tot_c, dish_allergens = compute_dish_nutrition_from_ingredients(scaled_ings)
	extra_als = ui.multiselect(
		"Ek Manuel Alerjen Etiketleri (Malzeme dışı / Eser miktar)",
		[a for a in TR_ALLERGEN_OPTIONS if a],
		key=f"{key_prefix}_ex_als",
	)
	merged_allergens = list(dish_allergens)
	for ea in (extra_als or []):
		if ea and ea not in merged_allergens:
			merged_allergens.append(ea)
	al_badges = " · ".join(format_allergen_badge(a) for a in merged_allergens) if merged_allergens else "Belirgin 14 temel alerjen yok"

	# Bölüm 4: Besin Özeti, Revir Çapraz Güvenliği & Menü Kullanımı
	if in_dialog:
		ui.markdown("##### 4️⃣ Besin Özeti, Alerjen Çakışması & Menü Kullanımı")
	m1, m2, m3, m4 = ui.columns(4)
	m1.metric("Porsiyon Kalorisi", f"{tot_k:g} kcal")
	m2.metric("Karbonhidrat", f"{tot_c:g} g")
	m3.metric("Protein / Yağ", f"{d_prot:g}g / {d_fat:g}g")
	m4.metric("Alerjen Türü", f"{len(merged_allergens)} tür")
	if merged_allergens:
		ui.warning(f"⚠️ **Yemek Alerjen Uyarısı:** {al_badges}")
		stu_hits = match_allergens_against_school(connect_db_fn, merged_allergens)
		if stu_hits:
			hit_txt = ", ".join(f"{mask_fn(h['full_name'], 'name')} ({h['class_name']} - {h['matched']})" for h in stu_hits[:8])
			ui.error(f"🚨 **Okulda Çakışan Alerjik / Çölyaklı / Özel Diyet Kişi ({len(stu_hits)}):** {hit_txt}")
	else:
		ui.info(f"🟢 {al_badges}")

	if in_dialog and editing_dish:
		usages = _get_dish_planned_usages(connect_db_fn, int(editing_dish["id"]))
		if usages:
			with ui.expander(f"📅 Bu Yemeğin Kullanıldığı Planlı Öğünler ({len(usages)}) — Kaydedince Kalori/Alerjen Otomatik Güncellenir"):
				ui.dataframe(pd.DataFrame(usages), hide_index=True, use_container_width=True)

	# Bölüm 5: Tarif / Pişirme Notu & İşlemler
	if in_dialog:
		ui.markdown("##### 5️⃣ Tarif / Servis Notu & Kayıt İşlemleri")
	d_rec = ui.text_input("Tarif / Pişirme Notu", key=f"{key_prefix}_rec", placeholder="Kısa hazırlık veya servis notu...")

	if in_dialog and editing_dish:
		b1, b2, b3, b4 = ui.columns([1.8, 1.3, 1.0, 0.8])
		with b1:
			if ui.button("💾 Değişiklikleri Kaydet", type="primary", use_container_width=True, key=f"{key_prefix}_btn_save"):
				try:
					saved_id = upsert_dish_with_ingredients(
						connect_db_fn,
						dish_id=int(editing_dish["id"]),
						name=d_name,
						category=d_cat,
						portion_g=d_port,
						ingredients=scaled_ings,
						protein_g=d_prot,
						fat_g=d_fat,
						extra_allergens=extra_als,
						recipe_notes=d_rec,
						source="ai" if is_on else str(editing_dish.get("source") or "manual"),
					)
					ui.session_state[sig_k] = None
					ui.session_state["caf_dish_loaded_sig"] = None
					ui.session_state["caf_dish_toast"] = f"✅ '{d_name}' (#{saved_id}) güncellendi ve bağlı menüler yenilendi ({tot_k:g} kcal)."
					ui.close_dialog(all_dialogs=True)
					ui.rerun()
				except Exception as exc:
					ui.error(str(exc))
		with b2:
			if ui.button("📑 Kopyasını Oluştur", type="secondary", use_container_width=True, key=f"{key_prefix}_btn_clone"):
				try:
					clone_name = f"{str(d_name).strip()} (Kopya)"
					new_id = upsert_dish_with_ingredients(
						connect_db_fn,
						name=clone_name,
						category=d_cat,
						portion_g=d_port,
						ingredients=scaled_ings,
						protein_g=d_prot,
						fat_g=d_fat,
						extra_allergens=extra_als,
						recipe_notes=d_rec,
						source="manual",
					)
					ui.session_state["caf_dish_toast"] = f"✅ '{clone_name}' (#{new_id}) yeni yemek olarak çoğaltıldı."
					ui.close_dialog(all_dialogs=True)
					ui.rerun()
				except Exception as exc:
					ui.error(str(exc))
		with b3:
			if ui.button("🗑️ Sil", type="secondary", use_container_width=True, key=f"{key_prefix}_btn_del"):
				delete_dish_by_id(connect_db_fn, int(editing_dish["id"]))
				ui.session_state[sig_k] = None
				ui.session_state["caf_dish_toast"] = f"🗑️ '{editing_dish['name']}' yemekler bankasından silindi."
				ui.close_dialog(all_dialogs=True)
				ui.rerun()
		with b4:
			if ui.button("Kapat", use_container_width=True, key=f"{key_prefix}_btn_close"):
				ui.close_dialog(all_dialogs=True)
				ui.rerun()
	else:
		if ui.button("💾 Yemeği ve Malzemelerini Kaydet / Güncelle", type="primary", use_container_width=True, key=f"{key_prefix}_btn_save"):
			try:
				saved_id = upsert_dish_with_ingredients(
					connect_db_fn,
					dish_id=int(editing_dish["id"]) if editing_dish else None,
					name=d_name,
					category=d_cat,
					portion_g=d_port,
					ingredients=scaled_ings,
					protein_g=d_prot,
					fat_g=d_fat,
					extra_allergens=extra_als,
					recipe_notes=d_rec,
					source="ai" if is_on else "manual",
				)
				ui.session_state[draft_k] = scaled_ings
				ui.session_state[sig_k] = None
				ui.success(f"✅ '{d_name}' (#{saved_id}) yemekler bankasına kaydedildi ve bağlı menüler güncellendi ({tot_k:g} kcal).")
				ui.rerun()
			except Exception as exc:
				ui.error(str(exc))


@ui.dialog("🍽️ Yemek Detayı, Malzeme & Besin Düzenleyici", width="large")
def open_dish_editor_dialog(ctx_api: dict[str, Any], dish_id: int) -> None:
	"""Tablodan adına tıklanan veya menüde sağ tıklanan yemeğin tüm bilgilerini düzenlemek için açılan pop-up pencere."""
	dishes = get_all_dishes(ctx_api["connect_db"])
	target = next((d for d in dishes if int(d["id"]) == int(dish_id)), None)
	if not target:
		ui.warning("Seçilen yemek bulunamadı.")
		if ui.button("Kapat", key="caf_dlg_missing_close"):
			ui.close_dialog(all_dialogs=True)
		return
	src_lbl = "🤖 Gemini AI Destekli" if target.get("source") == "ai" else "✍️ Manuel / Kurum Reçetesi"
	ui.caption(f"Kayıt #{int(target['id'])} · Kaynak: {src_lbl} · Son Güncelleme: {target.get('updated_at') or '—'}")
	_render_dish_editor_body(ctx_api, editing_dish=target, key_prefix="caf_dlg_d", in_dialog=True)


def seed_default_meb_dishes_to_bank(
	connect_db_fn: Callable[[], sqlite3.Connection],
	*,
	force_missing: bool = False,
) -> int:
	"""MEB Menü Planlama Rehberi (Tablo 1.4, Tablo 1.5 ve III. Grup) standart yemeklerini Yemekler Bankasına varsayılan olarak ekler."""
	seed_flag_key = "cafeteria_default_meb_dishes_v1"
	now_iso = datetime.now().isoformat(timespec="minutes")
	added_count = 0

	with connect_db_fn() as conn:
		ensure_cafeteria_tables(conn)
		if not force_missing:
			try:
				row_f = conn.execute("SELECT value FROM app_settings WHERE key=?", (seed_flag_key,)).fetchone()
				if row_f and str(row_f["value"] or "").strip() == "1":
					return 0
			except Exception:
				pass

		existing_rows = conn.execute("SELECT name, external_food_id FROM cafeteria_dishes").fetchall()
		existing_folds = {_tr_fold(r["name"]) for r in existing_rows if r["name"]}
		existing_ext = {str(r["external_food_id"] or "").strip() for r in existing_rows if str(r["external_food_id"] or "").strip()}

		for it in fls.load_local_tr_foods():
			if not it.get("default_in_bank", True):
				continue
			nm = str(it.get("name") or "").strip()
			ext_id = str(it.get("external_id") or "").strip()
			nm_f = _tr_fold(nm)
			if not nm or nm_f in existing_folds or (ext_id and ext_id in existing_ext):
				continue

			port_g = max(1.0, round(_safe_float(it.get("default_portion_g"), 200.0), 1))
			factor = port_g / 100.0
			k100 = max(0.0, _safe_float(it.get("kcal_100g"), 0.0))
			c100 = max(0.0, _safe_float(it.get("carbs_100g"), 0.0))
			p100 = max(0.0, _safe_float(it.get("protein_100g"), 0.0))
			f100 = max(0.0, _safe_float(it.get("fat_100g"), 0.0))
			tot_kcal = round(k100 * factor, 1)
			tot_carb = round(c100 * factor, 1)
			tot_prot = round(p100 * factor, 1)
			tot_fat = round(f100 * factor, 1)

			cat_s = str(it.get("category_hint") or "Ana Yemek").strip()
			if cat_s not in DISH_CATEGORIES:
				cat_s = infer_dish_category_from_name(nm)

			als_norm: list[str] = []
			for al_r in (it.get("allergens") or []):
				na = _normalize_allergen_label(al_r)
				if na and na not in als_norm:
					als_norm.append(na)

			m_grp = str(it.get("menu_group") or "").strip()
			s_grp = str(it.get("sub_group") or "").strip()
			ing_sum = str(it.get("ingredients_summary") or "").strip()
			notes_parts = [p for p in (f"{m_grp} — {s_grp}".strip(" —"), ing_sum) if p]
			notes_s = " · ".join(notes_parts)

			conn.execute(
				"""INSERT INTO cafeteria_dishes(
					name, category, portion_g, total_kcal, carbs_g, protein_g, fat_g,
					allergens_json, recipe_notes, source, created_at, updated_at,
					external_food_id, kcal_100g, carbs_100g, protein_100g, fat_100g, brand_or_origin
				) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)""",
				(
					nm,
					cat_s,
					port_g,
					tot_kcal,
					tot_carb,
					tot_prot,
					tot_fat,
					json.dumps(als_norm, ensure_ascii=False),
					notes_s,
					"default_meb",
					now_iso,
					now_iso,
					ext_id,
					round(k100, 1),
					round(c100, 1),
					round(p100, 1),
					round(f100, 1),
					f"{m_grp} · {s_grp}".strip(" ·"),
				),
			)
			existing_folds.add(nm_f)
			if ext_id:
				existing_ext.add(ext_id)
			added_count += 1

		try:
			conn.execute(
				"INSERT INTO app_settings(key, value) VALUES (?, '1') ON CONFLICT(key) DO UPDATE SET value='1'",
				(seed_flag_key,),
			)
		except Exception:
			pass

	return added_count


def _render_tab_dishes(ctx_api: dict[str, Any]) -> None:
	connect_db_fn = ctx_api["connect_db"]
	is_on, api_key, model = ctx_api["_get_active_gemini_config"]()
	seed_default_meb_dishes_to_bank(connect_db_fn, force_missing=False)

	ui.markdown("### 🍲 Kayıtlı Yemekler Bankası, AI Malzeme/Kalori & Alerjen Çözümleyici")
	ui.caption("Yeni yemek ekleyin veya aşağıdaki **Kayıtlı Yemekler Listesi** tablosunda yemek adına tıklayarak pop-up düzenleme ekranını açın.")
	if ui.session_state.get("caf_dish_toast"):
		ui.success(ui.session_state.pop("caf_dish_toast"))

	dishes = get_all_dishes(connect_db_fn)
	dish_map = {f"{d['name']} ({d['category']} · {d['total_kcal']:g} kcal)": d for d in dishes}

	top_c1, top_c2, top_c3 = ui.columns([2.0, 1.0, 1.05], vertical_alignment="bottom")
	with top_c1:
		edit_choices = ["➕ Yeni Yemek Ekle"] + list(dish_map.keys())
		picked_lbl = ui.selectbox("Düzenlenecek veya Eklenecek Yemek", edit_choices, key="caf_dish_picker")
	editing_dish = dish_map.get(picked_lbl) if picked_lbl != "➕ Yeni Yemek Ekle" else None
	with top_c2:
		if editing_dish and ui.button("🪟 Seçili Yemeği Pop-up'ta Aç", type="secondary", use_container_width=True, key="caf_btn_open_popup_dish"):
			open_dish_editor_dialog(ctx_api, int(editing_dish["id"]))
	with top_c3:
		if ui.button(
			"📥 Standart Yemekleri Tamamla",
			type="secondary",
			use_container_width=True,
			key="caf_btn_restore_meb_dishes",
			help="MEB Beslenme Rehberi I., II. ve III. Grup standart yemeklerinden eksik olanları Yemekler Bankasına ekler.",
		):
			restored_n = seed_default_meb_dishes_to_bank(connect_db_fn, force_missing=True)
			if callable(ctx_api.get("clear_all_data_caches")):
				ctx_api["clear_all_data_caches"]()
			ui.session_state["caf_dish_toast"] = (
				f"✅ {restored_n} eksik standart yemek Yemekler Bankasına eklendi."
				if restored_n > 0
				else "ℹ️ Tüm standart grup yemekleri zaten Yemekler Bankasında kayıtlı."
			)
			ui.rerun()

	with ui.container(border=True):
		_render_dish_editor_body(ctx_api, editing_dish=editing_dish, key_prefix="caf_d", in_dialog=False)

	if dishes:
		missing_dishes = [d for d in dishes if not (d.get("ingredients") or []) or float(d.get("total_kcal") or 0) <= 0]
		if is_on and missing_dishes:
			with ui.expander(f"✨ Malzeme / Kalorisi Eksik {len(missing_dishes)} Yemeği AI ile Toplu Tamamla (Önizlemeli)"):
				if ui.button("🤖 Eksik Yemekleri Analiz Et", key="caf_btn_batch_enrich"):
					payload_in = [{"id": d["id"], "name": d["name"], "category": d["category"]} for d in missing_dishes[:15]]
					with ui.spinner("Gemini AI eksik yemeklerin malzemelerini ve kalorilerini çıkarıyor..."):
						ok_be, res_be, used_be = gai.batch_enrich_dishes_with_gemini(api_key=api_key, model=model, dishes_to_enrich=payload_in)
					if ok_be and res_be.get("enriched_dishes"):
						ui.session_state["caf_ai_batch_dishes_prev"] = res_be["enriched_dishes"]
						ui.success(f"✅ {len(res_be['enriched_dishes'])} yemek analiz edildi ({used_be}).")
					else:
						ui.error(f"Toplu AI hatası: {(res_be or {}).get('error', 'Yanıt alınamadı')}")
				b_prev = ui.session_state.get("caf_ai_batch_dishes_prev")
				if isinstance(b_prev, list) and b_prev:
					ui.dataframe(pd.DataFrame([
						{"Yemek": x.get("name"), "Porsiyon (g)": x.get("portion_g"), "Malzeme Sayısı": len(x.get("ingredients") or [])}
						for x in b_prev
					]), hide_index=True, use_container_width=True)
					if ui.button("✅ Onayla ve Tümünü Yemekler Bankasına Kaydet", type="primary", key="caf_btn_commit_batch_dishes"):
						for x in b_prev:
							if x.get("name"):
								upsert_dish_with_ingredients(
									connect_db_fn,
									dish_id=int(x["id"]) if str(x.get("id") or "").isdigit() else None,
									name=str(x["name"]),
									category=str(x.get("category") or "Ana Yemek"),
									portion_g=_safe_float(x.get("portion_g"), 250.0),
									ingredients=x.get("ingredients") or [],
									recipe_notes=str(x.get("recipe_notes") or ""),
									source="ai",
								)
						ui.session_state.pop("caf_ai_batch_dishes_prev", None)
						ui.success(f"✅ {len(b_prev)} yemek bankaya işlendi.")
						ui.rerun()

		ui.markdown("---")
		ui.markdown(f"##### 📚 Kayıtlı Yemekler Listesi ({len(dishes)})")
		ui.caption("💡 Pop-up düzenleme ekranını açmak için tablodaki **Yemek Adı** hücresine tıklayın.")
		df_list = pd.DataFrame([
			{
				"id": int(d["id"]),
				"Yemek Adı": d["name"],
				"Kategori": d["category"],
				"Porsiyon (g)": d["portion_g"],
				"Kalori (kcal)": d["total_kcal"],
				"Karb (g)": d["carbs_g"],
				"Malzeme Sayısı": len(d.get("ingredients") or []),
				"Alerjen Uyarısı": " · ".join(format_allergen_badge(a) for a in (d.get("allergens") or [])) or "—",
			}
			for d in dishes
		])
		tbl_ev = ui.dataframe(
			df_list,
			hide_index=True,
			use_container_width=True,
			on_select="rerun",
			selection_mode=["single-row", "single-cell"],
			key="caf_dishes_list_tbl",
			column_config={
				"id": None,
				"Yemek Adı": ui.column_config.TextColumn("Yemek Adı", help="Detay, malzeme, kalori ve alerjen düzenlemek için tıklayın"),
			},
		)
		sel_cells = getattr(tbl_ev.selection, "cells", []) or []
		clicked_dish_row = None
		for c in sel_cells:
			c_row = c[0] if isinstance(c, (tuple, list)) else (c.get("row") if isinstance(c, dict) else None)
			c_col = c[1] if isinstance(c, (tuple, list)) else (c.get("column") if isinstance(c, dict) else None)
			if c_col == "Yemek Adı" and c_row is not None and 0 <= int(c_row) < len(df_list):
				clicked_dish_row = int(c_row)
				break
		if clicked_dish_row is not None:
			clicked_did = int(df_list.iloc[clicked_dish_row]["id"])
			ui.clear_dataframe_selection("caf_dishes_list_tbl")
			open_dish_editor_dialog(ctx_api, clicked_did)


def _render_tab_food_library(ctx_api: dict[str, Any]) -> None:
	"""📚 %100 Yerel Türk Mutfağı & MEB Beslenme Rehberi Yemek Kütüphanesi ve Yemekhane Listesine aktarım sekmesi."""
	connect_db_fn = ctx_api["connect_db"]
	mask_fn = ctx_api.get("mask_kvkk_value") or (lambda v, *_: str(v or ""))

	all_local_catalog = fls.load_local_tr_foods()

	ui.markdown(f"### 📚 Türk Mutfağı & MEB Beslenme Rehberi Yemek Kütüphanesi ({len(all_local_catalog)} Kayıt)")
	ui.caption(
		"MEB / Kurum Beslenme Planlama Rehberi **I. Grup (1. Kap)**, **II. Grup (2. Kap)**, **III. Grup (Salata, Komposto, Meyve, Tatlı)** "
		"ve kahvaltılık Türk yemeklerinin tamamı çevrimdışı olarak dahildir. Yemek adını yazarken açılan **tahmin ön gösteriminden** seçebilir veya filtreleyip tek tıkla Yemekhane Listesine ekleyebilirsiniz."
	)

	if ui.session_state.get("caf_flib_flash_ok"):
		ui.success(ui.session_state.pop("caf_flib_flash_ok"))

	suggest_options = [
		{
			"value": it["name"],
			"sub": f"{it.get('sub_group') or it['category_hint']} · {it['kcal_100g']:g} kcal/100g",
		}
		for it in all_local_catalog
	]

	with ui.form("caf_food_lib_search_form", clear_on_submit=False, border=True):
		sf_c1, sf_c2, sf_c3 = ui.columns([2.6, 0.85, 0.75], vertical_alignment="bottom")
		with sf_c1:
			q_text = ui.text_input(
				"🔎 Yemek veya Besin Adı",
				placeholder="Yemek adı yazmaya başlayın (örn: Kuzu, Köfte, Tarhana, Zeytinyağlı, Sütlaç, Komposto)...",
				key="caf_flib_query",
				suggestions=suggest_options,
				help="Yazmaya başladığınızda tahmin edilen yemeklerin ön gösterimi otomatik açılır; listeden tıklayarak doğrudan seçebilirsiniz.",
			)
		with sf_c2:
			submitted = ui.form_submit_button("🔍 Kütüphanede Ara", type="primary", use_container_width=True)
		with sf_c3:
			reset_clicked = ui.form_submit_button("↺ Tümünü Göster", type="secondary", use_container_width=True)

	if reset_clicked:
		ui.session_state["caf_flib_query"] = ""
		q_text = ""

	if "caf_flib_results" not in ui.session_state or submitted or reset_clicked:
		q_clean = "" if reset_clicked else str(q_text or "").strip()
		res_s = fls.search_food_library(connect_db_fn, q_clean, limit=500)
		ui.session_state["caf_flib_results"] = res_s.get("items") or []
		if q_clean and res_s.get("items"):
			first_it = res_s["items"][0]
			ui.session_state["caf_flib_picked_lbl"] = f"{first_it['name']} — {first_it.get('sub_group') or first_it['category_hint']} ({first_it['kcal_100g']:g} kcal/100g)"

	all_results: list[dict[str, Any]] = list(ui.session_state.get("caf_flib_results") or [])
	if not all_results:
		ui.info("Aradığınız ifadeye uygun yemek veya besin bulunamadı. '↺ Tümünü Göster' butonuna basarak tüm yerel yemekleri listeleyebilirsiniz.")
		return

	flt_c1, flt_c2, flt_c3 = ui.columns(3)
	with flt_c1:
		grp_opts = ["Tümü"] + [g for g in fls.MENU_GROUP_ORDER if any(x.get("menu_group") == g for x in all_results)]
		flt_grp = ui.selectbox("🗂️ Menü Grubu (Kap)", grp_opts, key="caf_flib_flt_grp")
	with flt_c2:
		sub_pool = [
			str(x.get("sub_group") or "")
			for x in all_results
			if x.get("sub_group") and (flt_grp == "Tümü" or x.get("menu_group") == flt_grp)
		]
		sub_opts = ["Tümü"] + list(dict.fromkeys(sub_pool))
		if ui.session_state.get("caf_flib_flt_sub") not in sub_opts:
			ui.session_state["caf_flib_flt_sub"] = "Tümü"
		flt_sub = ui.selectbox("🍲 Yemek Alt Grubu", sub_opts, key="caf_flib_flt_sub")
	with flt_c3:
		flt_cat = ui.selectbox("📂 Kategori Filtresi", ["Tümü"] + DISH_CATEGORIES, key="caf_flib_flt_cat")

	filtered_items = [
		it for it in all_results
		if (flt_grp == "Tümü" or it.get("menu_group") == flt_grp)
		and (flt_sub == "Tümü" or it.get("sub_group") == flt_sub)
		and (flt_cat == "Tümü" or it.get("category_hint") == flt_cat)
	]
	if not filtered_items:
		ui.info("Seçili grup/kategori filtresine uyan kayıt bulunamadı.")
		return

	existing_dishes = get_all_dishes(connect_db_fn)
	existing_folds = {_tr_fold(d.get("name")) for d in existing_dishes}
	existing_ext_ids = {str(d.get("external_food_id") or "").strip() for d in existing_dishes if str(d.get("external_food_id") or "").strip()}

	ui.caption(f"📋 Toplam **{len(filtered_items)}** yerel Türk yemeği/besini gösteriliyor (Satıra tıklayarak aşağıda detayını açabilirsiniz).")

	df_lib = pd.DataFrame([
		{
			"ext_id": str(it.get("external_id") or ""),
			"Yemek / Besin Adı": str(it.get("name") or ""),
			"Alt Grup": str(it.get("sub_group") or ""),
			"Kategori": str(it.get("category_hint") or ""),
			"Porsiyon (g)": float(it.get("default_portion_g") or 100.0),
			"100g Kalori (kcal)": float(it.get("kcal_100g") or 0.0),
			"100g Karb (g)": float(it.get("carbs_100g") or 0.0),
			"100g Protein (g)": float(it.get("protein_100g") or 0.0),
			"100g Yağ (g)": float(it.get("fat_100g") or 0.0),
			"Alerjenler": " · ".join(format_allergen_badge(a) for a in (it.get("allergens") or [])) or "—",
			"Yemekhane Durumu": (
				"✅ Kayıtlı"
				if (str(it.get("external_id") or "").strip() in existing_ext_ids or _tr_fold(it.get("name")) in existing_folds)
				else "➕ Eklenebilir"
			),
		}
		for it in filtered_items
	])

	tbl_ev = ui.dataframe(
		df_lib,
		hide_index=True,
		use_container_width=True,
		on_select="rerun",
		selection_mode="single-row",
		key="caf_flib_table",
		column_config={"ext_id": None},
	)

	item_labels = [f"{it['name']} — {it.get('sub_group') or it['category_hint']} ({it['kcal_100g']:g} kcal/100g)" for it in filtered_items]
	sel_rows = getattr(tbl_ev.selection, "rows", []) or []
	if sel_rows and 0 <= int(sel_rows[0]) < len(item_labels):
		ui.session_state["caf_flib_picked_lbl"] = item_labels[int(sel_rows[0])]
		ui.clear_dataframe_selection("caf_flib_table")

	if ui.session_state.get("caf_flib_picked_lbl") not in item_labels:
		ui.session_state["caf_flib_picked_lbl"] = item_labels[0]

	picked_lbl = ui.selectbox(
		"🍽️ Detayını İncelemek İstediğiniz Yemeği Seçin",
		item_labels,
		key="caf_flib_picked_lbl",
	)
	sel_idx = item_labels.index(picked_lbl) if picked_lbl in item_labels else 0
	sel_item = filtered_items[sel_idx]
	ext_key = re.sub(r"[^a-zA-Z0-9_]", "_", str(sel_item.get("external_id") or "item"))[:40]

	with ui.container(border=True):
		ui.markdown(f"#### 🍽️ {html.escape(sel_item['name'])}")
		grp_info = f"{sel_item.get('menu_group') or ''} · {sel_item.get('sub_group') or sel_item['category_hint']}".strip(" ·")
		ui.caption(f"🇹🇷 Yerel Türk Mutfağı & Kurum Beslenme Rehberi · {grp_info}")
		if sel_item.get("ingredients_summary"):
			ui.caption(f"🧾 **Standart İçerik / Malzemeler:** {sel_item['ingredients_summary']}")

		ed_c1, ed_c2, ed_c3 = ui.columns([1.8, 1.2, 1.0])
		with ed_c1:
			custom_dish_name = ui.text_input(
				"📝 Yemekhane Listesine Kaydedilecek Ad",
				value=sel_item["name"],
				key=f"caf_flib_name_{ext_key}",
			)
		with ed_c2:
			cat_idx = DISH_CATEGORIES.index(sel_item["category_hint"]) if sel_item.get("category_hint") in DISH_CATEGORIES else 1
			picked_cat = ui.selectbox("📂 Kategori", DISH_CATEGORIES, index=cat_idx, key=f"caf_flib_cat_{ext_key}")
		with ed_c3:
			portion_val = ui.number_input(
				"⚖️ Yemekhane Porsiyon Gramajı (g)",
				min_value=5.0,
				max_value=2000.0,
				value=float(sel_item.get("default_portion_g") or 200.0),
				step=10.0,
				key=f"caf_flib_port_{ext_key}",
			)

		factor = max(0.0, float(portion_val or 100.0)) / 100.0
		m_kcal = round(float(sel_item.get("kcal_100g") or 0.0) * factor, 1)
		m_carb = round(float(sel_item.get("carbs_100g") or 0.0) * factor, 1)
		m_prot = round(float(sel_item.get("protein_100g") or 0.0) * factor, 1)
		m_fat = round(float(sel_item.get("fat_100g") or 0.0) * factor, 1)

		mc1, mc2, mc3, mc4 = ui.columns(4)
		with mc1:
			ui.metric("🔥 Kalori", f"{m_kcal:g} kcal", delta=f"100g'da {sel_item['kcal_100g']:g} kcal", delta_color="off")
		with mc2:
			ui.metric("🥖 Karbonhidrat", f"{m_carb:g} g", delta=f"100g'da {sel_item['carbs_100g']:g} g", delta_color="off")
		with mc3:
			ui.metric("🥩 Protein", f"{m_prot:g} g", delta=f"100g'da {sel_item['protein_100g']:g} g", delta_color="off")
		with mc4:
			ui.metric("🫒 Yağ", f"{m_fat:g} g", delta=f"100g'da {sel_item['fat_100g']:g} g", delta_color="off")

		valid_tr_als = [a for a in TR_ALLERGEN_OPTIONS if a]
		def_als = [a for a in (sel_item.get("allergens") or []) if a in valid_tr_als]
		edited_als = ui.multiselect(
			"⚠️ Alerjen Etiketleri (Düzenlenebilir)",
			valid_tr_als,
			default=def_als,
			key=f"caf_flib_als_{ext_key}",
		)
		if edited_als:
			badges_s = " · ".join(format_allergen_badge(a) for a in edited_als)
			ui.markdown(f"**Tespit Edilen Alerjenler:** {badges_s}")
			school_hits = match_allergens_against_school(connect_db_fn, edited_als)
			if school_hits:
				hit_names = ", ".join(mask_fn(h.get("full_name") or "", "name") for h in school_hits[:4])
				ui.warning(f"🚨 Okulda bu alerjen(ler)e duyarlı **{len(school_hits)}** kişi kayıtlı: {hit_names}")
		else:
			ui.caption("✅ Bilinen 14 Ana Alerjen Tespit Edilmedi")

		existing_match = find_existing_cafeteria_dish(connect_db_fn, custom_dish_name, sel_item["external_id"])
		if existing_match is None:
			if ui.button("➕ Yemekhane Listesine Ekle", type="primary", use_container_width=True, key=f"caf_flib_btn_add_{ext_key}"):
				res_imp = import_library_food_to_cafeteria(
					connect_db_fn,
					sel_item,
					portion_g=portion_val,
					category=picked_cat,
					custom_name=custom_dish_name,
					extra_allergens=edited_als,
					overwrite_existing=False,
				)
				if res_imp.get("ok"):
					if callable(ctx_api.get("clear_all_data_caches")):
						ctx_api["clear_all_data_caches"]()
					ui.session_state["caf_flib_flash_ok"] = (
						f"✅ '{res_imp['name']}' ({res_imp['portion_g']:g}g · {res_imp['total_kcal']:g} kcal · {res_imp['carbs_g']:g}g Karb) Yemekhane Listesine eklendi!"
					)
					ui.toast(f"✅ {res_imp['name']} yemekhane listesine eklendi.")
					ui.rerun()
				else:
					ui.error(str(res_imp.get("error") or "Kayıt eklenemedi."))
		else:
			ui.info(
				f"ℹ️ Bu yemek Yemekhane Listesinde zaten kayıtlı: **{existing_match['name']}** "
				f"({existing_match['portion_g']:g}g · {existing_match['total_kcal']:g} kcal · {existing_match['carbs_g']:g}g Karb)."
			)
			ov_c1, ov_c2 = ui.columns([1.4, 1.0], vertical_alignment="center")
			with ov_c1:
				overwrite_chk = ui.checkbox(
					"Mevcut yemekhane kaydının besin ve porsiyon değerlerini bu kayıtla güncelle",
					value=False,
					key=f"caf_flib_ovw_{ext_key}",
				)
			with ov_c2:
				if ui.button(
					"🔄 Mevcut Yemekhane Kaydını Güncelle",
					type="secondary",
					disabled=not overwrite_chk,
					use_container_width=True,
					key=f"caf_flib_btn_upd_{ext_key}",
				):
					res_upd = import_library_food_to_cafeteria(
						connect_db_fn,
						sel_item,
						portion_g=portion_val,
						category=picked_cat,
						custom_name=custom_dish_name,
						extra_allergens=edited_als,
						overwrite_existing=True,
					)
					if res_upd.get("ok"):
						if callable(ctx_api.get("clear_all_data_caches")):
							ctx_api["clear_all_data_caches"]()
						ui.session_state["caf_flib_flash_ok"] = (
							f"✅ '{res_upd['name']}' ({res_upd['portion_g']:g}g · {res_upd['total_kcal']:g} kcal) güncellendi!"
						)
						ui.toast(f"🔄 {res_upd['name']} güncellendi.")
						ui.rerun()
					else:
						ui.error(str(res_upd.get("error") or "Kayıt güncellenemedi."))


def _render_meal_slot_manager_expander(
	ctx_api: dict[str, Any],
	app_cfg: dict[str, str],
	sched: dict[str, Any],
	*,
	key_prefix: str = "caf_mp",
	expanded: bool = False,
) -> None:
	"""Öğün adlarını değiştirme, saat düzenleme ve özel öğün oluşturma/silme paneli."""
	connect_db_fn = ctx_api["connect_db"]
	save_cfg_fn = ctx_api.get("save_app_settings")
	kp = str(key_prefix or "caf_mp")

	all_manageable_slots = list(sched["available_slots"])
	for cs in sched.get("custom_slots") or []:
		if cs["name"] not in all_manageable_slots:
			all_manageable_slots.append(cs["name"])

	with ui.expander("🍽️ Öğün Yönetimi: Öğün Adlarını Değiştir & Kendi Özel Öğününüzü Oluşturun", expanded=expanded):
		ui.caption(
			"Mevcut öğünlerin adını/saatini kurumunuza göre değiştirebilir (planlanmış menüler yeni ada otomatik taşınır) "
			"veya kendi özel öğünlerinizi (ör. Kuşluk Beslenmesi, Gece Etüt Ara Öğünü, Özel Diyet Tepsisi) ekleyebilirsiniz."
		)
		sm_l, sm_r = ui.columns(2)
		with sm_l:
			ui.markdown("**✏️ Mevcut Öğünün Adını / Saatini Değiştir**")
			target_sl = ui.selectbox(
				"Düzenlenecek Öğün",
				all_manageable_slots or ["Öğle Yemeği"],
				key=f"{kp}_ren_target",
			)
			cur_tm_val = sched["meal_times"].get(target_sl, "")
			rn_c1, rn_c2 = ui.columns([1.4, 1.0])
			with rn_c1:
				new_sl_nm = ui.text_input(
					"Yeni Öğün Adı",
					value=target_sl,
					placeholder="Örn: Kuşluk Kahvaltısı veya Beslenme Saati",
					key=f"{kp}_ren_new_name",
				)
			with rn_c2:
				new_sl_tm = ui.text_input(
					"Servis Saati",
					value=cur_tm_val,
					placeholder="Örn: 10:15 - 10:35",
					key=f"{kp}_ren_new_time",
				)
			if ui.button("✏️ Öğün Adını & Saatini Güncelle", type="primary", use_container_width=True, key=f"{kp}_btn_do_rename"):
				res_rn = rename_meal_slot(
					connect_db_fn,
					save_cfg_fn,
					app_cfg,
					target_sl,
					new_sl_nm,
					new_time=new_sl_tm,
				)
				if not res_rn.get("ok"):
					ui.error(str(res_rn.get("error") or "Öğün güncellenemedi."))
				else:
					ui.session_state.pop("caf_menu_active_slots", None)
					ui.session_state.pop(f"{kp}_ren_new_name", None)
					if callable(ctx_api.get("clear_all_data_caches")):
						ctx_api["clear_all_data_caches"]()
					mig_n = int(res_rn.get("migrated_plans") or 0)
					mig_txt = f" ({mig_n} planlı öğün yeni ada aktarıldı)" if mig_n > 0 else ""
					ui.success(f"✅ “{res_rn['old_name']}” → “{res_rn['new_name']}” güncellendi{mig_txt}.")
					ui.rerun()
			if sched.get("slot_renames"):
				ren_summary = ", ".join(f"{k} → {v}" for k, v in sched["slot_renames"].items())
				ui.caption(f"🔄 Özelleştirilmiş standart adlar: {ren_summary}")
				if ui.button("↺ Standart Öğün İsimlerini Varsayılana Döndür", key=f"{kp}_btn_reset_renames", use_container_width=True):
					reset_default_meal_slot_names(connect_db_fn, save_cfg_fn, app_cfg)
					ui.session_state.pop("caf_menu_active_slots", None)
					if callable(ctx_api.get("clear_all_data_caches")):
						ctx_api["clear_all_data_caches"]()
					ui.success("✅ Standart öğün adları varsayılan isimlerine döndürüldü.")
					ui.rerun()

		with sm_r:
			ui.markdown("**➕ Kendi Özel Öğününüzü Oluşturun**")
			ad_c1, ad_c2 = ui.columns([1.4, 1.0])
			with ad_c1:
				cust_nm_in = ui.text_input(
					"Yeni Özel Öğün Adı",
					placeholder="Örn: Kuşluk Ara Öğünü, Gece Etüdü, Diyet Menü",
					key=f"{kp}_add_cust_name",
				)
			with ad_c2:
				cust_tm_in = ui.text_input(
					"Öğün Saati (Opsiyonel)",
					placeholder="Örn: 10:15 - 10:30",
					key=f"{kp}_add_cust_time",
				)
			ad_c3, ad_c4 = ui.columns([1.4, 1.0], vertical_alignment="center")
			with ad_c3:
				cust_diab_in = ui.selectbox(
					"Diyabet Eşleştirme Grubu",
					DIABETES_MEAL_TYPE_OPTIONS,
					index=2,
					key=f"{kp}_add_cust_diab",
				)
			with ad_c4:
				cust_ram_only = ui.checkbox("Yalnız Ramazan Modunda", value=False, key=f"{kp}_add_cust_ram")
			if ui.button("➕ Özel Öğün Ekle ve Aktifleştir", type="primary", use_container_width=True, key=f"{kp}_btn_add_cust"):
				res_ad = add_custom_meal_slot(
					connect_db_fn,
					save_cfg_fn,
					app_cfg,
					cust_nm_in,
					meal_time=cust_tm_in,
					diabetes_slot=cust_diab_in,
					ramazan_only=cust_ram_only,
					activate=True,
				)
				if not res_ad.get("ok"):
					ui.warning(str(res_ad.get("error") or "Özel öğün eklenemedi."))
				else:
					ui.session_state.pop("caf_menu_active_slots", None)
					ui.session_state.pop(f"{kp}_add_cust_name", None)
					ui.session_state.pop(f"{kp}_add_cust_time", None)
					if callable(ctx_api.get("clear_all_data_caches")):
						ctx_api["clear_all_data_caches"]()
					ui.success(f"✅ “{res_ad['slot_name']}” özel öğünü oluşturuldu ve planlamaya açıldı.")
					ui.rerun()

			custom_list = sched.get("custom_slots") or []
			if custom_list:
				del_c1, del_c2, del_c3 = ui.columns([1.5, 0.9, 1.0], vertical_alignment="center")
				with del_c1:
					del_pick = ui.selectbox(
						"Kayıtlı Özel Öğünler",
						[c["name"] for c in custom_list],
						key=f"{kp}_del_cust_pick",
					)
				with del_c2:
					del_plans_chk = ui.checkbox("Planları da sil", value=False, key=f"{kp}_del_cust_plans")
				with del_c3:
					if ui.button("🗑️ Özel Öğünü Sil", type="secondary", use_container_width=True, key=f"{kp}_btn_del_cust"):
						res_dl = delete_custom_meal_slot(
							connect_db_fn, save_cfg_fn, app_cfg, del_pick, delete_plans=del_plans_chk
						)
						if res_dl.get("ok"):
							ui.session_state.pop("caf_menu_active_slots", None)
							if callable(ctx_api.get("clear_all_data_caches")):
								ctx_api["clear_all_data_caches"]()
							ui.success(f"“{del_pick}” özel öğünü kaldırıldı.")
							ui.rerun()
						else:
							ui.warning(str(res_dl.get("error") or ""))


def _render_menu_shopping_calculator_section(
	connect_db_fn: Callable[[], sqlite3.Connection],
	sel_ym: str,
	*,
	app_cfg: dict[str, Any] | None = None,
	save_cfg_fn: Callable | None = None,
	clear_caches_fn: Callable | None = None,
	include_weekends: bool = False,
	key_prefix: str = "caf_shop",
) -> None:
	"""Menüdeki yemek reçetelerini öğün kişi sayısıyla çarpan ve hafta hafta malzeme ihtiyaçlarını ayıran ortak panel."""
	def_cnt = resolve_default_meal_portions(connect_db_fn, app_cfg)

	def _sync_calc_portions() -> None:
		val_p = max(1, int(ui.session_state.get(f"{key_prefix}_cnt") or def_cnt))
		if callable(save_cfg_fn):
			save_cfg_fn({"cafeteria_default_portions": str(val_p)})
			if callable(clear_caches_fn):
				clear_caches_fn()
		ui.session_state["caf_def_portions_inp"] = val_p

	hc1, hc2, hc3 = ui.columns([1.15, 1.45, 1.25], vertical_alignment="bottom")
	with hc1:
		sh_cnt = ui.number_input(
			"👥 Varsayılan Kişi / Porsiyon Sayısı",
			min_value=1,
			step=5,
			value=def_cnt,
			key=f"{key_prefix}_cnt",
			on_change=_sync_calc_portions,
			help="Özel kişi sayısı girilmemiş öğünler bu sayıyla çarpılır; menüde öğün bazlı özel kişi sayısı girilenler kendi kişi sayısıyla çarpılır.",
		)
	with hc2:
		use_slot_p = ui.checkbox(
			"🎯 Öğün Bazlı Özel Kişi Sayılarını Kullan",
			value=True,
			key=f"{key_prefix}_use_slot_p",
			help="Açıkken menüde belirli bir gün/öğün için farklı kişi sayısı yazılmışsa o öğün kendi kişi sayısıyla çarpılır.",
		)
	shop_res = build_menu_shopping_list(
		connect_db_fn,
		sel_ym,
		scope="monthly",
		diner_count=int(sh_cnt or def_cnt),
		include_weekends=include_weekends,
		use_slot_portions=bool(use_slot_p),
	)
	with hc3:
		ui.download_button(
			"📥 Tüm Haftalar Ayrı Sayfalı İndir (.xlsx)",
			data=lambda: build_shopping_list_excel(shop_res, sel_ym),
			file_name=f"Yemekhane_Haftalik_Malzeme_Ihtiyaci_{sel_ym}.xlsx",
			mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
			type="primary",
			use_container_width=True,
			key=f"{key_prefix}_dl_all_xlsx",
		)

	wks_list = shop_res.get("weeks") or []
	active_wks_cnt = sum(1 for w in wks_list if w.get("items"))

	k1, k2, k3, k4 = ui.columns(4)
	k1.metric("Porsiyon Çarpanı", str(shop_res.get("portions_label") or f"{shop_res['diner_count']} Kişilik"))
	k2.metric("Planlı Öğün Sayısı", f"{shop_res.get('planned_meals_count', 0)} öğün")
	k3.metric("Malzemeli Hafta", f"{active_wks_cnt} / {len(wks_list)} hafta")
	k4.metric("Aylık Tahmini Maliyet", f"{shop_res['estimated_total_tl']:,.2f} ₺")

	if not shop_res["items"]:
		ui.info(
			"Seçili ayın menüsünde henüz reçete malzemesi tanımlı yemek bulunamadı. "
			"Haftalık Menü Planla sekmesinden yemek seçebilir veya yemeğe sağ tıklayıp **✏️ Yemeği Düzenle** penceresinden malzeme reçetesi çıkarabilirsiniz."
		)
		return

	wk_tab_titles = [f"🗓️ {w['week_label']}" for w in wks_list] + [f"📊 Aylık Toplam ({_fmt_ym(sel_ym)})"]
	wk_tabs = ui.tabs(wk_tab_titles, lazy=False)

	for idx_w, wk_data in enumerate(wks_list):
		with wk_tabs[idx_w]:
			if wk_data["items"]:
				wc1, wc2 = ui.columns([3.0, 1.2], vertical_alignment="center")
				with wc1:
					ui.caption(
						f"📌 **{wk_data['week_label']}** · **{wk_data['planned_meals_count']} planlı öğün** · "
						f"**{wk_data['portions_label']}** · Tahmini Haftalık Tutar: **{wk_data['estimated_total_tl']:,.2f} ₺**"
					)
				with wc2:
					_wk_snap = dict(wk_data)
					ui.download_button(
						f"📥 {_wk_snap['week_num']}. Hafta Sipariş (.xlsx)",
						data=lambda w=_wk_snap: build_shopping_list_excel({"items": w["items"], "weeks": []}, f"{sel_ym}_H{w['week_num']}"),
						file_name=f"Malzeme_Ihtiyaci_{sel_ym}_{_wk_snap['week_num']}_Hafta.xlsx",
						mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
						use_container_width=True,
						key=f"{key_prefix}_dl_w{idx_w}",
					)
				ui.dataframe(pd.DataFrame(wk_data["items"]), hide_index=True, use_container_width=True)
			else:
				ui.caption(f"ℹ️ **{wk_data['week_label']}** için malzemeli yemek planı bulunmuyor.")

	with wk_tabs[-1]:
		ui.caption(
			f"📊 **{_fmt_ym(sel_ym)} Aylık Birleştirilmiş Toplam İhtiyaç** · "
			f"**{shop_res.get('planned_meals_count', 0)} öğün** · **{shop_res.get('portions_label')}** · "
			f"Toplam Tahmini Maliyet: **{shop_res['estimated_total_tl']:,.2f} ₺**"
		)
		ui.dataframe(pd.DataFrame(shop_res["items"]), hide_index=True, use_container_width=True)


def _slot_rule_widget_key(slot_name: str) -> str:
	slug = re.sub(r"[^a-z0-9]+", "_", _tr_fold(str(slot_name or ""))).strip("_")
	return f"caf_ai_rule_sl_{slug or 'slot'}"


@ui.dialog("⚙️ AI Otomatik Menü Planlama Kuralları", width="large")
def open_ai_auto_plan_rules_dialog(
	ctx_api: dict[str, Any],
	app_cfg: dict[str, str],
	active_slots: list[str],
	avail_slots: list[str],
) -> None:
	"""`✨ AI Otomatik Planla` düğmesinin tüm öğünleri hazırlarken uyacağı genel ve öğün bazlı kuralları yöneten pencere."""
	connect_db_fn = ctx_api["connect_db"]
	save_cfg_fn = ctx_api.get("save_app_settings")
	live_cfg = {**(app_cfg or {}), **_load_app_cfg_from_db(connect_db_fn)}
	rules_now = parse_ai_auto_plan_rules(live_cfg)

	slot_pool = list(dict.fromkeys([*(active_slots or []), *(avail_slots or [])]))
	saved_slot_folds = {_tr_fold(k): v for k, v in (rules_now.get("slot_rules") or {}).items()}

	fp_sig = json.dumps(rules_now, ensure_ascii=False, sort_keys=True)
	if ui.session_state.get("caf_ai_rules_dlg_fp") != fp_sig:
		ui.session_state["caf_ai_rules_dlg_fp"] = fp_sig
		ui.session_state["caf_ai_rule_general_inp"] = rules_now["general_rules"]
		ui.session_state["caf_ai_rule_only_empty"] = bool(rules_now["only_empty_slots"])
		ui.session_state["caf_ai_rule_bank_only"] = bool(rules_now["bank_only"])
		for sl_nm in slot_pool:
			ui.session_state[_slot_rule_widget_key(sl_nm)] = saved_slot_folds.get(_tr_fold(sl_nm), "")

	ui.caption(
		"💡 Buraya yazdığınız kurallar kalıcı olarak kaydedilir. **✨ AI Otomatik Planla** düğmesine bastığınızda "
		"seçili tüm öğünler (sonradan eklediğiniz özel öğünler dahil) bu kurallara göre hazırlanır."
	)

	gen_val = ui.text_area(
		"📋 Genel Menü Hazırlama Kuralları & Dikkat Edilecek Hususlar",
		value=rules_now["general_rules"],
		height=100,
		key="caf_ai_rule_general_inp",
		placeholder=(
			"Örn: Haftada en az 2 gün etli yemek, 1 gün kurubaklagil, 1 gün tavuk olsun. "
			"Cuma günleri sütlü tatlı verilsin. Kızartma ve işlenmiş şarküteri ürünü olmasın. "
			"Yer fıstığı ve susam kesinlikle kullanılmasın..."
		),
	)

	if slot_pool:
		ui.markdown("**🍽️ Öğün Bazlı Özel Kurallar (İsteğe Bağlı)**")
		ui.caption("Her öğünün (kahvaltı, öğle, ikindi, akşam veya eklediğiniz özel öğünler) nasıl hazırlanacağını ayrı ayrı belirtebilirsiniz.")
		sl_cols = ui.columns(2)
		slot_inputs: dict[str, str] = {}
		for idx_s, sl_nm in enumerate(slot_pool):
			is_act_badge = " (Aktif)" if sl_nm in (active_slots or []) else ""
			sf_hint = _tr_fold(sl_nm)
			if any(k in sf_hint for k in ("kahvalti", "sabah", "sahur")) and "ikindi" not in sf_hint:
				ph_txt = "Örn: Peynir, zeytin, yumurta + süt veya ıhlamur olsun"
			elif any(k in sf_hint for k in ("ikindi", "ara", "kusluk", "beslenme", "etut", "gece")):
				ph_txt = "Örn: Mevsim meyvesi + ayran/süt veya ev yapımı poğaça/kek"
			else:
				ph_txt = "Örn: Çorba + Ana Yemek + Pilav/Makarna + Salata/Yoğurt"
			with sl_cols[idx_s % 2]:
				slot_inputs[sl_nm] = ui.text_input(
					f"🍴 {sl_nm}{is_act_badge}",
					value=saved_slot_folds.get(_tr_fold(sl_nm), ""),
					placeholder=ph_txt,
					key=_slot_rule_widget_key(sl_nm),
				)
	else:
		slot_inputs = {}

	opt_c1, opt_c2 = ui.columns(2)
	with opt_c1:
		only_empty_val = ui.checkbox(
			"🛡️ Dolu öğünleri koru (yalnızca boş öğünlere yemek gir)",
			value=bool(rules_now["only_empty_slots"]),
			key="caf_ai_rule_only_empty",
			help="Açık olduğunda daha önce yemek girilmiş öğünlere dokunulmaz; yalnızca sonradan eklenen veya boş kalan öğünler doldurulur.",
		)
	with opt_c2:
		bank_only_val = ui.checkbox(
			"📚 Yalnızca Yemekler Bankasındaki yemekleri kullan",
			value=bool(rules_now["bank_only"]),
			key="caf_ai_rule_bank_only",
			help="Açık olduğunda AI yeni yemek adı önermez; sadece Yemekler Bankasında kayıtlı mevcut yemeklerden seçim yapar.",
		)

	btn_c1, btn_c2, btn_c3 = ui.columns([1.4, 1.0, 0.8])
	with btn_c1:
		if ui.button("💾 Kuralları Kaydet", type="primary", use_container_width=True, key="caf_btn_save_ai_plan_rules"):
			save_ai_auto_plan_rules(
				connect_db_fn,
				save_cfg_fn,
				{
					"general_rules": gen_val,
					"slot_rules": slot_inputs,
					"only_empty_slots": only_empty_val,
					"bank_only": bank_only_val,
				},
			)
			ui.session_state.pop("caf_ai_rules_dlg_fp", None)
			if callable(ctx_api.get("clear_all_data_caches")):
				ctx_api["clear_all_data_caches"]()
			ui.session_state["caf_autosave_notice"] = "✅ AI otomatik menü planlama kuralları kaydedildi."
			ui.close_dialog()
			ui.rerun()
	with btn_c2:
		if ui.button("🧹 Kuralları Temizle", type="secondary", use_container_width=True, key="caf_btn_clear_ai_plan_rules"):
			save_ai_auto_plan_rules(
				connect_db_fn,
				save_cfg_fn,
				{"general_rules": "", "slot_rules": {}, "only_empty_slots": False, "bank_only": False},
			)
			ui.session_state.pop("caf_ai_rules_dlg_fp", None)
			if callable(ctx_api.get("clear_all_data_caches")):
				ctx_api["clear_all_data_caches"]()
			ui.session_state["caf_autosave_notice"] = "🧹 AI menü planlama kuralları sıfırlandı."
			ui.close_dialog()
			ui.rerun()
	with btn_c3:
		if ui.button("✖ Kapat", use_container_width=True, key="caf_btn_close_ai_plan_rules"):
			ui.close_dialog()


def _render_tab_menu_planner(
	ctx_api: dict[str, Any],
	sel_ym: str,
	app_cfg: dict[str, str],
	month_options: list[str] | None = None,
) -> None:
	connect_db_fn = ctx_api["connect_db"]
	save_cfg_fn = ctx_api.get("save_app_settings")
	app_cfg = {**(app_cfg or {}), **_load_app_cfg_from_db(connect_db_fn)}
	if month_options is None:
		month_options, _ = _month_options(connect_db_fn)
	ui.session_state["caf_global_sel_ym"] = sel_ym
	is_on, api_key, model = ctx_api["_get_active_gemini_config"]()
	mask_fn = ctx_api.get("mask_kvkk_value") or (lambda v, *_a, **_kw: str(v or ""))

	if ui.session_state.get("caf_dish_toast"):
		ui.success(ui.session_state.pop("caf_dish_toast"))
	if ui.session_state.get("caf_autosave_notice"):
		ui.info(ui.session_state.pop("caf_autosave_notice"))

	dishes = get_all_dishes(connect_db_fn)
	id_to_dish_lbl = {int(d["id"]): f"{d['name']} ({d['total_kcal']:g} kcal)" for d in dishes}
	dish_lbl_to_id = {v: k for k, v in id_to_dish_lbl.items()}
	all_dish_ids = [int(d["id"]) for d in dishes]
	default_portions = resolve_default_meal_portions(connect_db_fn, app_cfg)

	sched = parse_service_schedule_from_cfg(app_cfg)
	avail_slots = sched["available_slots"]
	cur_ss_slots = ui.session_state.get("caf_menu_active_slots")
	if isinstance(cur_ss_slots, list):
		valid_ss = [s for s in cur_ss_slots if s in avail_slots]
		if valid_ss != cur_ss_slots:
			if valid_ss:
				ui.session_state["caf_menu_active_slots"] = valid_ss
			else:
				ui.session_state.pop("caf_menu_active_slots", None)

	band_keys = list(MEB_CALORIE_BAND_PRESETS.keys())
	saved_band = str(app_cfg.get("cafeteria_meb_kcal_band") or band_keys[0])
	if saved_band not in MEB_CALORIE_BAND_PRESETS:
		saved_band = band_keys[0]

	# --- 1. MİNİMALİST TEK SATIR BAĞLAM & DÖNEM ÇUBUĞU ---
	top_c1, top_c2, top_c3, top_c4, top_c5 = ui.columns([1.05, 1.75, 1.25, 0.72, 0.78], vertical_alignment="center")
	with top_c1:
		ui.selectbox(
			"📅 Aktif Ay",
			month_options,
			index=month_options.index(sel_ym) if sel_ym in month_options else 0,
			format_func=_fmt_ym,
			key="caf_global_sel_ym",
		)
	with top_c2:
		active_slots = ui.multiselect(
			"🍽️ Planlanacak Öğünler",
			avail_slots,
			default=[s for s in sched["active_meal_slots"] if s in avail_slots] or avail_slots[:1] or ["Öğle Yemeği"],
			key="caf_menu_active_slots",
		) or sched["active_meal_slots"]
	with top_c3:
		sel_kcal_band_lbl = ui.selectbox(
			"🎯 MEB Kalori Hedefi",
			band_keys,
			index=band_keys.index(saved_band),
			key="caf_menu_kcal_band",
		)
	with top_c4:
		inc_wknd = ui.checkbox(
			"Hafta Sonu",
			value=any(wd >= 5 for wd in sched["weekdays_set"]),
			key="caf_menu_inc_wknd",
			help="Hafta sonu günlerini de menü planlamasına dahil et",
		)
	with top_c5:
		auto_sync_diab = ui.checkbox(
			"💉 Diyabet Eşitle",
			value=True,
			key="caf_menu_auto_sync_diab",
			help="Kaydedilen menü karbonhidratlarını İnsülin & Diyabet modülüyle otomatik eşitle",
		)

	kcal_band_tuple = MEB_CALORIE_BAND_PRESETS.get(sel_kcal_band_lbl, (0.0, 0.0))

	days_info = get_month_workdays_info(connect_db_fn, sel_ym, include_weekends=inc_wknd)
	workdays = [d for d in days_info if d.get("is_workday")]
	holidays_in_month = [d for d in days_info if d.get("is_holiday")]
	plans = get_menu_plans_for_month(connect_db_fn, sel_ym)
	cost_map = estimate_all_dishes_cost_map(connect_db_fn)
	ram_times_planner = (
		get_ramazan_times_for_dates(connect_db_fn, sched["ramazan_province"], [d["date_iso"] for d in workdays])
		if sched["ramazan_mode"]
		else {}
	)
	local_eval = evaluate_menu_nutrition_rules(plans, workdays, active_slots=active_slots, kcal_band=kcal_band_tuple) if plans else None

	planned_workday_cnt = len([w for w in workdays if any(p[0] == w["date_iso"] and plans[p].get("dish_names") for p in plans.keys())])
	unplanned_workdays = max(0, len(workdays) - planned_workday_cnt)
	pct_done = int(round(100.0 * planned_workday_cnt / max(1, len(workdays)))) if workdays else 0
	prog_color = "#10b981" if unplanned_workdays == 0 and workdays else "#0d9488"

	slot_costs_month: list[float] = []
	if cost_map and plans:
		for _pr in plans.values():
			_sc = sum(cost_map.get(int(did), 0.0) for did in (_pr.get("dish_ids") or []))
			if _sc > 0:
				slot_costs_month.append(_sc)

	# --- 2. MİNİMALİST DURUM & İLERLEME ŞERİDİ (MİKRO ROZETLER) ---
	pill_style_base = (
		"display:inline-flex;align-items:center;gap:4px;padding:3px 9px;border-radius:999px;"
		"font-size:12px;font-weight:600;border:1px solid rgba(148,163,184,0.32);background:rgba(255,255,255,0.65);"
	)
	strip_pills: list[str] = []
	if unplanned_workdays > 0:
		strip_pills.append(
			f"<span style='{pill_style_base}color:#b45309;border-color:rgba(245,158,11,0.45);background:rgba(254,243,199,0.55);'>"
			f"⚠️ {unplanned_workdays} Boş İş Günü</span>"
		)
	elif workdays:
		strip_pills.append(
			f"<span style='{pill_style_base}color:#047857;border-color:rgba(16,185,129,0.45);background:rgba(209,250,229,0.55);'>"
			f"✅ Tüm İş Günleri Planlandı</span>"
		)
	if local_eval:
		sc_num = int(local_eval.get("score") or 0)
		strip_pills.append(f"<span style='{pill_style_base}'>🛡️ Denge: <b>{sc_num}/100</b></span>")
	if slot_costs_month:
		avg_plate_tl = sum(slot_costs_month) / len(slot_costs_month)
		strip_pills.append(f"<span style='{pill_style_base}'>💰 Ort. Tabak: <b>~{avg_plate_tl:.2f} ₺</b></span>")
	if sched["ramazan_mode"]:
		ram_prov_esc = html.escape(str(sched["ramazan_province"]))
		strip_pills.append(
			f"<span style='{pill_style_base}color:#0f766e;border-color:rgba(13,148,136,0.4);background:rgba(204,251,241,0.5);'>"
			f"🌙 Ramazan Modu ({ram_prov_esc})</span>"
		)
	if holidays_in_month:
		hol_tip = html.escape(", ".join(f"{h['day_num']} {h['holiday_title']}" for h in holidays_in_month[:4]), quote=True)
		strip_pills.append(f"<span style='{pill_style_base}' title='{hol_tip}'>🎌 {len(holidays_in_month)} Resmi Tatil</span>")

	slot_times_short = " · ".join(
		f"{html.escape(sl)}" + (f" ({html.escape(sched['meal_times'][sl])})" if sched["meal_times"].get(sl) else "")
		for sl in active_slots
	)
	pills_joined = "".join(strip_pills)
	ym_label_esc = html.escape(_fmt_ym(sel_ym))
	ui.markdown(
		f"<div style='display:flex;flex-wrap:wrap;align-items:center;justify-content:space-between;gap:10px;"
		f"padding:8px 14px;margin:2px 0 6px 0;border-radius:10px;border:1px solid rgba(148,163,184,0.28);"
		f"background:rgba(15,118,110,0.04);'>"
		f"<div style='display:flex;flex-wrap:wrap;align-items:center;gap:10px;'>"
		f"<span style='font-weight:800;font-size:13.5px;'>🗓️ {ym_label_esc}</span>"
		f"<div style='display:inline-flex;align-items:center;gap:7px;' title='Aylık İş Günü Planlama İlerlemesi'>"
		f"<div style='width:76px;height:7px;border-radius:99px;background:rgba(148,163,184,0.25);overflow:hidden;'>"
		f"<div style='width:{pct_done}%;height:100%;background:{prog_color};border-radius:99px;'></div></div>"
		f"<span style='font-size:12px;font-weight:700;'>{planned_workday_cnt}/{len(workdays)} gün (%{pct_done})</span>"
		f"</div>"
		f"<span style='font-size:11.5px;opacity:0.78;'>🍽️ {slot_times_short}</span>"
		f"</div>"
		f"<div style='display:flex;flex-wrap:wrap;align-items:center;gap:6px;'>{pills_joined}</div>"
		f"</div>",
		unsafe_allow_html=True,
	)

	# Kompakt SKT & Besin Güvenliği Uyarı Satırı (yalnızca ilgili kayıt varsa tek satırda görünür)
	alert_notes: list[str] = []
	expiring_matches = match_expiring_stock_to_dishes(connect_db_fn, within_days=14)
	if expiring_matches:
		exp_bits = []
		for em in expiring_matches[:3]:
			sug_txt = ", ".join(em["suggested_dishes"][:2])
			d_sug = f" → _{sug_txt}_" if sug_txt else ""
			exp_bits.append(f"**{em['item_name']}** ({em['days_left']}g){d_sug}")
		alert_notes.append("📦 **SKT / Sıfır Atık Stok Önerisi:** " + " · ".join(exp_bits))

	try:
		with connect_db_fn() as _aconn:
			_allergy_stu_cnt = int(
				_aconn.execute(
					"SELECT COUNT(*) FROM health_profiles WHERE allergies IS NOT NULL AND trim(allergies) != ''"
				).fetchone()[0]
			)
		_planned_allergens: set[str] = set()
		for _pv in plans.values():
			for _alg in (_pv.get("allergens") or []):
				if str(_alg).strip():
					_planned_allergens.add(str(_alg).strip())
		if _allergy_stu_cnt > 0 and _planned_allergens:
			al_short = ", ".join(sorted(_planned_allergens)[:5])
			alert_notes.append(f"🥜 **Besin Güvenliği:** {_allergy_stu_cnt} alerjik kayıt · Menüdeki alerjenler: {al_short}")
	except Exception:
		pass

	if alert_notes:
		ui.caption(" &nbsp;|&nbsp; ".join(alert_notes))

	weeks = _group_month_days_by_week(days_info)
	if not weeks:
		ui.warning("Seçilen ay için aktif iş günü bulunamadı.")
		return

	wk_labels = [f"{i + 1}. Hafta ({w[0]['day_num']} – {w[-1]['day_num']} {TR_MONTH_NAMES[int(sel_ym[5:7])]})" for i, w in enumerate(weeks)]
	if ui.session_state.get("caf_menu_week_month") != sel_ym or ui.session_state.get("caf_menu_wk_pick") not in wk_labels:
		ui.session_state["caf_menu_week_month"] = sel_ym
		ui.session_state["caf_menu_wk_pick"] = wk_labels[0]

	cur_wk_lbl = str(ui.session_state.get("caf_menu_wk_pick") or wk_labels[0])
	wk_idx = wk_labels.index(cur_wk_lbl) if cur_wk_lbl in wk_labels else 0

	tot_planned_meals_cnt = sum(
		1 for d in workdays for sl in active_slots
		if plans.get((d["date_iso"], sl)) and plans[(d["date_iso"], sl)].get("dish_names")
	)

	def _on_default_portions_change() -> None:
		new_def = max(1, int(ui.session_state.get("caf_def_portions_inp") or default_portions))
		if callable(save_cfg_fn):
			save_cfg_fn({"cafeteria_default_portions": str(new_def)})
			if callable(ctx_api.get("clear_all_data_caches")):
				ctx_api["clear_all_data_caches"]()
		else:
			with connect_db_fn() as conn:
				conn.execute(
					"INSERT INTO app_settings(key, value) VALUES('cafeteria_default_portions', ?) ON CONFLICT(key) DO UPDATE SET value=excluded.value",
					(str(new_def),),
				)
		ui.session_state["caf_shop_cnt"] = new_def
		for (p_d, p_s), p_rec in plans.items():
			if int(p_rec.get("planned_portions") or 0) == 0:
				ui.session_state[f"caf_port_{p_d}_{p_s}"] = new_def

	def _autosave_menu_slot(d_iso_cb: str, sl_cb: str) -> None:
		raw_sel = ui.session_state.get(f"caf_ms_{d_iso_cb}_{sl_cb}") or []
		chosen_ids: list[int] = []
		for v in raw_sel:
			if isinstance(v, int) or str(v).isdigit():
				v_i = int(v)
				if v_i not in chosen_ids:
					chosen_ids.append(v_i)
			elif v in dish_lbl_to_id and dish_lbl_to_id[v] not in chosen_ids:
				chosen_ids.append(dish_lbl_to_id[v])

		ex_raw = str(ui.session_state.get(f"caf_ex_{d_iso_cb}_{sl_cb}") or "").strip()
		created_notices: list[str] = []
		if ex_raw:
			entries = parse_custom_dish_entries(ex_raw)
			for ent in entries:
				d_id_new, was_created, ai_filled = register_missing_dish_to_bank(
					connect_db_fn,
					ent,
					meal_slot=sl_cb,
					is_ai_on=is_on,
					api_key=api_key,
					model=model,
				)
				if d_id_new > 0 and d_id_new not in chosen_ids:
					chosen_ids.append(d_id_new)
				if was_created:
					tag = "Gemini AI reçete/besin analiziyle" if ai_filled else "temel kayıt olarak"
					created_notices.append(f"'{ent.get('name')}' ({tag})")
			ui.session_state[f"caf_ex_{d_iso_cb}_{sl_cb}"] = ""
			ui.session_state[f"caf_ms_{d_iso_cb}_{sl_cb}"] = list(chosen_ids)
			if created_notices:
				ui.session_state["caf_autosave_notice"] = (
					"✨ Yemekler Bankasına eklendi ve menüye otomatik kaydedildi: " + ", ".join(created_notices)
				)

		cur_def_p = max(1, int(ui.session_state.get("caf_def_portions_inp") or default_portions))
		raw_port = ui.session_state.get(f"caf_port_{d_iso_cb}_{sl_cb}")
		port_i = max(1, int(raw_port)) if (raw_port is not None and str(raw_port).strip() != "") else cur_def_p
		eff_port_save = 0 if port_i == cur_def_p else port_i
		alt_val_s = ui.session_state.get(f"caf_alt_{d_iso_cb}_{sl_cb}")

		upsert_menu_plan_slot(
			connect_db_fn,
			plan_date=d_iso_cb,
			meal_slot=sl_cb,
			dish_ids=chosen_ids,
			custom_items=[],
			alt_menu_note=str(alt_val_s).strip() if alt_val_s is not None else None,
			planned_portions=eff_port_save,
			sync_to_diabetes=auto_sync_diab,
		)

	def _open_dish_from_chip(dish_opt: Any) -> None:
		d_id_target = int(dish_opt) if (isinstance(dish_opt, int) or str(dish_opt).isdigit()) else dish_lbl_to_id.get(str(dish_opt), 0)
		if d_id_target > 0:
			ui.session_state["caf_dlg_d_loaded_sig"] = None
			open_dish_editor_dialog(ctx_api, d_id_target)

	# --- 3. ODAKLI MİNİMALİST ÇALIŞMA MODLARI (SIFIR GECİKMELİ İSTEMCİ SEKMELERİ) ---
	shop_tab_lbl = "🧺 Malzeme İhtiyaç Hesabı"
	a4_studio_tab_lbl = "🖨️ A4 Çıktı & Canlı Önizleme"
	mp_tabs = ui.tabs(
		[
			"✏️ Haftalık Menü Planla",
			shop_tab_lbl,
			a4_studio_tab_lbl,
			"✨ AI, Şablon & Araçlar",
		],
		lazy=False,
	)

	# =========================================================================
	# ALT SEKME 1: HAFTALIK MENÜ PLANLA (OTOMATİK KAYIT & SAĞ TIK DÜZENLEME)
	# =========================================================================
	with mp_tabs[0]:
		ai_rules_cfg = parse_ai_auto_plan_rules(app_cfg)
		bar_c1, bar_c2, bar_c3, bar_c4, bar_c5, bar_c5_cfg, bar_c6, bar_c7 = ui.columns(
			[0.88, 1.44, 0.88, 0.86, 1.22, 0.44, 0.96, 0.88], vertical_alignment="bottom"
		)
		with bar_c1:
			if ui.button(
				"◀ Önceki Hafta",
				key="caf_btn_prev_wk_top",
				disabled=(wk_idx <= 0),
				use_container_width=True,
				help="Bir önceki haftaya geç",
			):
				ui.session_state["caf_menu_wk_pick"] = wk_labels[wk_idx - 1]
				ui.rerun()
		with bar_c2:
			picked_wk_lbl = ui.selectbox(
				"🗓️ Düzenlenecek Haftayı Seçin",
				wk_labels,
				key="caf_menu_wk_pick",
				placeholder="Düzenlenecek Haftayı Seçin",
			)
			wk_idx = wk_labels.index(picked_wk_lbl) if picked_wk_lbl in wk_labels else 0
		with bar_c3:
			if ui.button(
				"Sonraki Hafta ▶",
				key="caf_btn_next_wk_top",
				disabled=(wk_idx >= len(weeks) - 1),
				use_container_width=True,
				help="Bir sonraki haftaya geç",
			):
				ui.session_state["caf_menu_wk_pick"] = wk_labels[wk_idx + 1]
				ui.rerun()
		with bar_c4:
			ui.number_input(
				"👥 Kaç Kişilik",
				min_value=1,
				step=5,
				value=default_portions,
				key="caf_def_portions_inp",
				on_change=_on_default_portions_change,
				help="Varsayılan yemek porsiyon/kişi sayısı. Malzeme İhtiyaç Hesabı bu sayıya (veya öğün bazlı özel kişi sayısına) göre çarpar.",
			)
		with bar_c5:
			if ui.button(
				"✨ AI Otomatik Planla",
				type="primary",
				use_container_width=True,
				key="caf_btn_oneclick_ai_wk",
				help=(
					"Yemekler Bankasındaki yemekleri ve ⚙️ planlama kurallarınızı dikkate alarak "
					"seçili haftadaki TÜM aktif öğünleri tek tıkla dengeli biçimde oluşturur ve otomatik kaydeder."
				),
			):
				wk_workdays = [d for d in weeks[wk_idx] if d.get("is_workday")] or list(weeks[wk_idx])
				cur_def_p = max(1, int(ui.session_state.get("caf_def_portions_inp") or default_portions))
				live_rules = parse_ai_auto_plan_rules({**app_cfg, **_load_app_cfg_from_db(connect_db_fn)})
				compiled_rules_inst = build_ai_auto_plan_instruction(live_rules, active_slots=active_slots)
				with ui.spinner("Yemekler Bankası ve kurallarınız inceleniyor, tüm öğünler için dengeli menü oluşturuluyor..."):
					res_ap = auto_plan_menu_from_dishes_bank(
						connect_db_fn,
						year_month=sel_ym,
						target_workdays=wk_workdays,
						active_slots=active_slots,
						is_ai_on=is_on,
						api_key=api_key,
						model=model,
						planned_portions=0,
						sync_to_diabetes=auto_sync_diab,
						custom_instruction=compiled_rules_inst,
						kcal_band=kcal_band_tuple,
						only_empty_slots=bool(live_rules.get("only_empty_slots")),
						bank_only=bool(live_rules.get("bank_only")),
						slot_rules=live_rules.get("slot_rules") or {},
					)
				if res_ap.get("ok"):
					for d_clr in wk_workdays:
						for sl_clr in active_slots:
							ui.session_state.pop(f"caf_ms_{d_clr['date_iso']}_{sl_clr}", None)
							ui.session_state.pop(f"caf_ex_{d_clr['date_iso']}_{sl_clr}", None)
					extra_b = f" · +{res_ap['new_dishes']} yeni yemek bankaya eklendi" if res_ap.get("new_dishes") else ""
					rule_b = " · ⚙️ Kurallar uygulandı" if live_rules.get("has_active_rules") else ""
					ui.session_state["caf_autosave_notice"] = (
						f"✨ {wk_labels[wk_idx]} için {res_ap['saved_slots']} öğün ({res_ap['model']}) otomatik planlandı ({cur_def_p} kişilik){extra_b}{rule_b}."
					)
					ui.rerun()
				else:
					ui.error(str(res_ap.get("error") or "Otomatik planlama tamamlanamadı."))
		with bar_c5_cfg:
			rules_btn_lbl = "⚙️●" if ai_rules_cfg["has_active_rules"] else "⚙️"
			rules_btn_help = (
				"⚙️ AI Planlama Kuralları (Aktif kural kayıtlı — düzenlemek için tıklayın)"
				if ai_rules_cfg["has_active_rules"]
				else "⚙️ Öğünler hazırlanırken dikkat edilecek kuralları belirlemek için tıklayın"
			)
			if ui.button(
				rules_btn_lbl,
				type="secondary",
				use_container_width=True,
				key="caf_btn_ai_plan_rules_dlg",
				help=rules_btn_help,
			):
				open_ai_auto_plan_rules_dialog(ctx_api, app_cfg, active_slots, avail_slots)
		with bar_c6:
			if wk_idx > 0 and ui.button("📋 Önceki Haftadan", type="secondary", use_container_width=True, key="caf_btn_copy_prev_wk"):
				pairs = [(s["date_iso"], t["date_iso"]) for s, t in zip(weeks[wk_idx - 1], weeks[wk_idx])]
				c_cnt = copy_menu_plans(connect_db_fn, date_pairs=pairs, meal_slots=active_slots, overwrite=True, sync_to_diabetes=auto_sync_diab)
				for _s_d, t_d in pairs:
					for sl_clr in active_slots:
						ui.session_state.pop(f"caf_ms_{t_d}_{sl_clr}", None)
				ui.success(f"✅ {c_cnt} öğün önceki haftadan kopyalandı.")
				ui.rerun()
			elif wk_idx == 0 and ui.button("📆 Geçen Aydan", type="secondary", use_container_width=True, key="caf_btn_copy_prev_mo"):
				yy_i, mm_i = int(sel_ym[:4]), int(sel_ym[5:7])
				pm_y, pm_m = (yy_i - 1, 12) if mm_i == 1 else (yy_i, mm_i - 1)
				res_pm_cp = copy_month_menu_aligned(
					connect_db_fn,
					f"{pm_y:04d}-{pm_m:02d}",
					sel_ym,
					meal_slots=active_slots,
					overwrite=False,
					include_weekends=inc_wknd,
					sync_to_diabetes=auto_sync_diab,
				)
				ui.success(f"✅ Geçen aydan hafta günü hizalı {res_pm_cp['copied']} öğün bu aya dağıtıldı.")
				ui.rerun()
		with bar_c7:
			if ui.button("🖨️ A4 Çıktı", type="secondary", use_container_width=True, key="caf_btn_jump_a4_studio"):
				ui.session_state["_force_tab_label"] = a4_studio_tab_lbl
				ui.rerun()

		ui.caption(
			"⚡ **Otomatik Kayıt Aktif:** Seçtiğiniz yemekler, kişi sayıları ve yeni eklediğiniz yemekler başka bir yere tıkladığınızda anında kaydedilir. "
			"Seçili bir yemeğin üzerine **sağ tıklayarak (`✏️ Yemeği Düzenle`)** Yemekler Bankası düzenleme penceresini açabilirsiniz."
		)

		diab_stus = get_diabetic_students_for_menu(connect_db_fn)
		icr_vals = [float(s["icr_lunch"]) for s in diab_stus if _safe_float(s.get("icr_lunch"), 0.0) > 0]

		for d in weeks[wk_idx]:
			d_iso = d["date_iso"]
			half_badge = f" · ⏳ {d['holiday_title']}" if d.get("is_half_day") else ""
			rt_day = ram_times_planner.get(d_iso)
			filled_slots_cnt = sum(1 for sl in active_slots if plans.get((d_iso, sl)) and plans[(d_iso, sl)].get("dish_names"))
			day_has_any = filled_slots_cnt > 0
			status_dot = "🟢" if filled_slots_cnt >= len(active_slots) else ("🟡" if day_has_any else "⚪")

			day_pre_kcal = sum(_safe_float((plans.get((d_iso, sl)) or {}).get("total_kcal"), 0.0) for sl in active_slots)
			day_pre_cost = sum(
				sum(cost_map.get(int(did), 0.0) for did in ((plans.get((d_iso, sl)) or {}).get("dish_ids") or []))
				for sl in active_slots
			)
			hdr_tot_badge = ""
			if day_pre_kcal > 0:
				cost_hdr_bit = f" · ~{day_pre_cost:.2f} ₺" if day_pre_cost > 0 else ""
				hdr_tot_badge = (
					f"<span style='margin-left:8px;padding:2px 8px;border-radius:99px;font-size:11.5px;font-weight:700;"
					f"background:rgba(15,118,110,0.10);color:#0f766e;'>{day_pre_kcal:g} kcal{cost_hdr_bit}</span>"
				)

			with ui.container(border=True):
				dh_l, dh_r = ui.columns([4.5, 0.75], vertical_alignment="center")
				with dh_l:
					ram_sub_card = ""
					if rt_day:
						sh_esc = html.escape(rt_day["sahur"])
						if_esc = html.escape(rt_day["iftar"])
						ram_sub_card = (
							f"<span style='margin-left:10px;font-size:12px;color:#0f766e;font-weight:700;'>"
							f"🌙 Sahur: {sh_esc} · 🌅 İftar: {if_esc}</span>"
						)
					wd_esc = html.escape(d["weekday_name"])
					hb_esc = html.escape(half_badge)
					ui.markdown(
						f"<div style='display:flex;flex-wrap:wrap;align-items:center;gap:4px;'>"
						f"<span style='font-size:14px;font-weight:800;'>{status_dot} {d['day_num']:02d}.{sel_ym[5:7]}.{sel_ym[:4]} — {wd_esc}</span>"
						f"<span style='font-size:12px;opacity:0.8;'>{hb_esc}</span>{hdr_tot_badge}{ram_sub_card}</div>",
						unsafe_allow_html=True,
					)
				with dh_r:
					if day_has_any and ui.button("🗑️ Temizle", key=f"caf_clr_day_{d_iso}", use_container_width=True, help="Bu günün planlı öğünlerini temizle"):
						delete_menu_plan_slot(connect_db_fn, d_iso, None)
						for sl_c in active_slots:
							ui.session_state.pop(f"caf_ms_{d_iso}_{sl_c}", None)
							ui.session_state.pop(f"caf_ex_{d_iso}_{sl_c}", None)
							ui.session_state.pop(f"caf_port_{d_iso}_{sl_c}", None)
							ui.session_state.pop(f"caf_alt_{d_iso}_{sl_c}", None)
						ui.rerun()

				for sl in active_slots:
					rec = plans.get((d_iso, sl))
					cur_ids = [int(x) for x in (rec.get("dish_ids") or []) if int(x) in id_to_dish_lbl] if rec else []
					if rec:
						cust_parts = []
						for c in (rec.get("custom_items") or []):
							if c.get("name"):
								meta_b = []
								if _safe_float(c.get("kcal"), 0.0) > 0:
									meta_b.append(f"{_safe_float(c['kcal']):g} kcal")
								if _safe_float(c.get("carbs_g"), 0.0) > 0:
									meta_b.append(f"{_safe_float(c['carbs_g']):g}g karb")
								if c.get("allergen"):
									meta_b.append(str(c["allergen"]))
								cust_parts.append(f"{c['name']} [{', '.join(meta_b)}]" if meta_b else str(c["name"]))
						cur_cust_str = ", ".join(cust_parts)
					else:
						cur_cust_str = ""

					slot_saved_p = int(rec.get("planned_portions") or 0) if rec else 0
					eff_slot_port = slot_saved_p if slot_saved_p > 0 else default_portions

					# DB tek doğruluk kaynağıdır: seçim ve kişi sayısını her çizimde DB ile senkron tut
					ui.session_state[f"caf_ms_{d_iso}_{sl}"] = list(cur_ids)
					ui.session_state[f"caf_ex_{d_iso}_{sl}"] = cur_cust_str
					ui.session_state[f"caf_port_{d_iso}_{sl}"] = eff_slot_port

					sl_tm_hint = f" ({sched['meal_times'][sl]})" if sched["meal_times"].get(sl) else ""
					sc1, sc2, sc3 = ui.columns([2.45, 1.35, 0.65], vertical_alignment="bottom")
					with sc1:
						ui.multiselect(
							f"🍽️ {sl}{sl_tm_hint}",
							all_dish_ids,
							default=cur_ids,
							format_func=lambda did: id_to_dish_lbl.get(int(did), str(did)),
							placeholder="Yemek seçin... (Seçili yemeğe sağ tık → Düzenle)",
							key=f"caf_ms_{d_iso}_{sl}",
							on_change=_autosave_menu_slot,
							args=(d_iso, sl),
							on_chip_context=_open_dish_from_chip,
							chip_context_label="✏️ Yemeği Düzenle",
						)
					with sc2:
						ui.text_input(
							f"+ Yeni Yemek / Ek Kalem ({sl})",
							value=cur_cust_str,
							placeholder="Bankada olmayan yemeği yazıp çıkın (AI ile eklenir)...",
							key=f"caf_ex_{d_iso}_{sl}",
							on_change=_autosave_menu_slot,
							args=(d_iso, sl),
							help="Buraya yazdığınız yeni yemek otomatik olarak Yemekler Bankasına kaydedilir ve Gemini AI açıksa malzeme/kalori bilgileri doldurulur.",
						)
					with sc3:
						ui.number_input(
							"👥 Kişi Sayısı",
							min_value=1,
							step=5,
							value=eff_slot_port,
							key=f"caf_port_{d_iso}_{sl}",
							on_change=_autosave_menu_slot,
							args=(d_iso, sl),
							help="Bu öğünün kaç kişilik çıkacağı (Malzeme İhtiyaç Hesabında reçete miktarları bu sayıyla çarpılır).",
						)

					if rec and rec.get("dish_names"):
						kv = _safe_float(rec.get("total_kcal"), 0.0)
						cgv = _safe_float(rec.get("total_carbs_g"), 0.0)
						als = rec.get("allergens") or []
						hits = match_allergens_against_school(connect_db_fn, als) if als else []

						mp_tag = "display:inline-block;padding:2px 8px;border-radius:6px;font-size:11.5px;font-weight:600;border:1px solid rgba(148,163,184,0.3);"
						row_badges = [
							f"<span style='{mp_tag}color:#92400e;background:rgba(254,243,199,0.55);border-color:rgba(245,158,11,0.4);'>🔥 {kv:g} kcal</span>",
							f"<span style='{mp_tag}color:#1e40af;background:rgba(219,234,254,0.55);border-color:rgba(96,165,250,0.4);'>🥖 {cgv:g} g Karb</span>",
						]

						if kcal_band_tuple[0] > 0 and kcal_band_tuple[1] > 0 and kv > 0 and (len(active_slots) == 1 or any(k in _tr_fold(sl) for k in ("ogle", "iftar", "aksam"))):
							if kv < kcal_band_tuple[0]:
								row_badges.append(f"<span style='{mp_tag}color:#b45309;'>🟡 Hedef Altı ({kcal_band_tuple[0]:g}–{kcal_band_tuple[1]:g})</span>")
							elif kv > kcal_band_tuple[1]:
								row_badges.append(f"<span style='{mp_tag}color:#c2410c;'>🟠 Hedef Üstü ({kcal_band_tuple[0]:g}–{kcal_band_tuple[1]:g})</span>")
							else:
								row_badges.append(f"<span style='{mp_tag}color:#047857;background:rgba(209,250,229,0.5);border-color:rgba(16,185,129,0.4);'>🟢 MEB Bandında</span>")

						row_badges.append(f"<span style='{mp_tag}color:#0f766e;background:rgba(204,251,241,0.45);'>👥 {eff_slot_port} Kişilik</span>")
						sl_cost = sum(cost_map.get(int(did), 0.0) for did in (rec.get("dish_ids") or []))
						if sl_cost > 0:
							row_badges.append(f"<span style='{mp_tag}'>💰 ~{sl_cost:.2f} ₺/tabak (~{sl_cost * eff_slot_port:,.0f} ₺)</span>")

						if als:
							al_esc = html.escape(", ".join(als))
							row_badges.append(f"<span style='{mp_tag}color:#991b1b;background:rgba(254,226,226,0.55);border-color:rgba(248,113,113,0.45);'>⚠️ {al_esc}</span>")

						if hits:
							hit_names = html.escape(", ".join(mask_fn(h["full_name"], "name") for h in hits[:3]))
							row_badges.append(
								f"<span style='{mp_tag}color:#991b1b;background:rgba(254,202,202,0.7);border-color:#ef4444;font-weight:700;'>"
								f"🚨 {len(hits)} Alerji/Çölyak Çakışması: {hit_names}</span>"
							)

						if diab_stus and cgv > 0:
							if icr_vals:
								u_min = round(cgv / max(icr_vals), 1)
								u_max = round(cgv / min(icr_vals), 1)
								u_txt = f"~{u_min:g}U" if abs(u_max - u_min) < 0.2 else f"~{u_min:g}–{u_max:g}U"
								row_badges.append(f"<span style='{mp_tag}color:#0369a1;'>💉 Diyabet ({len(diab_stus)} öğr.): {u_txt}</span>")
							elif cgv >= 85.0:
								row_badges.append(f"<span style='{mp_tag}color:#0369a1;'>💙 Yüksek Karb ({len(diab_stus)} diyabetli öğrenci)</span>")

						badges_html = "".join(row_badges)
						ui.markdown(
							f"<div style='display:flex;flex-wrap:wrap;gap:5px;margin:2px 0 6px 0;'>{badges_html}</div>",
							unsafe_allow_html=True,
						)

						if hits or rec.get("alt_menu_note"):
							ui.session_state[f"caf_alt_{d_iso}_{sl}"] = str(rec.get("alt_menu_note") or "")
							ui.text_input(
								f"🥗 Alerji / Çölyak İkame Tepsi Notu ({sl})",
								value=str(rec.get("alt_menu_note") or ""),
								placeholder="Örn: Çölyaklı öğrenciler için Karabuğday Pilavı + Izgara Tavuk (otomatik kaydedilir)",
								key=f"caf_alt_{d_iso}_{sl}",
								on_change=_autosave_menu_slot,
								args=(d_iso, sl),
							)

		# Alt Hafta Gezgini
		bnav_l, bnav_c, bnav_r = ui.columns([1.05, 2.3, 1.05], vertical_alignment="center")
		with bnav_l:
			if ui.button(
				"◀ Önceki Hafta",
				key="caf_btn_prev_wk_bot",
				disabled=(wk_idx <= 0),
				use_container_width=True,
				help="Bir önceki haftaya geç",
			):
				ui.session_state["caf_menu_wk_pick"] = wk_labels[wk_idx - 1]
				ui.rerun()
		with bnav_c:
			wk_cur_esc = html.escape(wk_labels[wk_idx])
			ui.markdown(
				f"<div style='text-align:center;font-weight:700;font-size:12.5px;padding:6px 10px;border-radius:8px;"
				f"background:rgba(15,118,110,0.06);border:1px solid rgba(15,118,110,0.2);'>"
				f"🗓️ {wk_cur_esc} &nbsp;·&nbsp; ({wk_idx + 1} / {len(weeks)})</div>",
				unsafe_allow_html=True,
			)
		with bnav_r:
			if ui.button(
				"Sonraki Hafta ▶",
				key="caf_btn_next_wk_bot",
				disabled=(wk_idx >= len(weeks) - 1),
				use_container_width=True,
				help="Bir sonraki haftaya geç",
			):
				ui.session_state["caf_menu_wk_pick"] = wk_labels[wk_idx + 1]
				ui.rerun()

	# =========================================================================
	# ALT SEKME 2: HAFTA HAFTA MALZEME İHTİYAÇ & SİPARİŞ HESAPLAYICI
	# =========================================================================
	with mp_tabs[1]:
		_render_menu_shopping_calculator_section(
			connect_db_fn,
			sel_ym,
			app_cfg=app_cfg,
			save_cfg_fn=save_cfg_fn,
			clear_caches_fn=ctx_api.get("clear_all_data_caches"),
			include_weekends=inc_wknd,
			key_prefix="caf_mp_shop",
		)

	# =========================================================================
	# ALT SEKME 3: A4 ÇIKTI & CANLI ÖNİZLEME STÜDYOSU (SOL AYAR + SAĞ KAĞIT)
	# =========================================================================
	with mp_tabs[2]:
		all_wk_indices = list(range(len(weeks)))
		wk_sel_state_key = f"caf_print_sel_weeks_{sel_ym}"
		if wk_sel_state_key not in ui.session_state:
			ui.session_state[wk_sel_state_key] = list(all_wk_indices)
		else:
			cur_raw_wks = ui.session_state.get(wk_sel_state_key) or []
			sanitized_wks = [int(x) for x in cur_raw_wks if (isinstance(x, int) or str(x).isdigit()) and 0 <= int(x) < len(weeks)]
			if sanitized_wks != cur_raw_wks:
				ui.session_state[wk_sel_state_key] = sanitized_wks

		st_left, st_right = ui.columns([1.08, 2.12], vertical_alignment="top")
		with st_left:
			with ui.container(border=True):
				ui.markdown("##### 🎛️ A4 Görünüm & Sayfa Düzeni")
				qk_w1, qk_w2 = ui.columns(2)
				with qk_w1:
					if ui.button(
						"📅 Tüm Haftaları Seç",
						key="caf_btn_print_all_wks",
						use_container_width=True,
						help="Ayın tüm haftalarını A4 çıktısına dahil et",
					):
						ui.session_state[wk_sel_state_key] = list(all_wk_indices)
						ui.rerun()
				with qk_w2:
					if ui.button(
						f"📍 Sadece {wk_idx + 1}. Hafta",
						key="caf_btn_print_cur_wk",
						use_container_width=True,
						help="Yalnızca planlayıcıda açık olan aktif haftayı seç",
					):
						ui.session_state[wk_sel_state_key] = [wk_idx]
						ui.rerun()

				picked_wk_raw = ui.multiselect(
					"🗓️ Çıktıya Alınacak Haftalar",
					all_wk_indices,
					default=list(ui.session_state.get(wk_sel_state_key) or all_wk_indices),
					format_func=lambda idx: wk_labels[int(idx)] if 0 <= int(idx) < len(wk_labels) else f"{int(idx) + 1}. Hafta",
					placeholder="Çıktıda yer alacak haftaları seçin...",
					key=wk_sel_state_key,
					help="İstediğiniz bir veya birden fazla haftayı seçerek yalnızca o haftaların A4 menü çıktısını alabilirsiniz.",
				)
				chosen_wk_idxs = sorted({
					int(x) for x in (picked_wk_raw or [])
					if (isinstance(x, int) or str(x).isdigit()) and 0 <= int(x) < len(weeks)
				})
				if not chosen_wk_idxs:
					ui.warning("⚠️ Çıktı için en az bir hafta seçiniz.")

				wk_list_keys = list(A4_WEEK_LIST_MODES.keys())
				def_wlm = str(app_cfg.get("cafeteria_a4_week_list_mode") or "flat")
				if def_wlm not in A4_WEEK_LIST_MODES:
					def_wlm = "flat"
				pr_week_list_mode = ui.radio(
					"📋 Liste Görünüm Şekli",
					wk_list_keys,
					index=wk_list_keys.index(def_wlm),
					format_func=lambda k: A4_WEEK_LIST_MODES[k],
					key="caf_print_week_list_mode",
					help="Menünün düz yukarıdan aşağıya tek tablo halinde mi, hafta hafta ayrılmış bloklar halinde mi yoksa her haftanın ayrı bir A4 sayfasında mı görüneceğini belirler.",
				)

				pr_layout_lbl = ui.selectbox(
					"A4 Tablo Şablonu",
					["Standart Liste", "Tek A4 Sayfaya Sığdır (Kompakt)", "Haftalık Tablo Izgarası (Pzt-Cum)"],
					key="caf_print_layout",
				)

				pg_c1, pg_c2 = ui.columns(2)
				with pg_c1:
					orient_keys = list(A4_ORIENTATION_MODES.keys())
					pr_orient = ui.selectbox(
						"📐 Kağıt Yönü",
						orient_keys,
						index=0,
						format_func=lambda k: A4_ORIENTATION_MODES[k],
						key="caf_print_orient",
					)
				with pg_c2:
					page_mode_keys = list(A4_MEAL_PAGE_MODES.keys())
					def_pm = str(app_cfg.get("cafeteria_a4_meal_page_mode") or "combined")
					if def_pm not in A4_MEAL_PAGE_MODES:
						def_pm = "combined"
					pr_page_mode = ui.selectbox(
						"📑 Çoklu Öğün Planı",
						page_mode_keys,
						index=page_mode_keys.index(def_pm),
						format_func=lambda k: A4_MEAL_PAGE_MODES[k],
						key="caf_print_meal_page_mode",
					)

				if len(active_slots) >= 3 and pr_page_mode == "combined":
					ui.info(
						f"💡 **Sayfa Sığdırma Önerisi:** **{len(active_slots)} öğün** tek sayfada yan yana seçili. "
						"Daha ferah sütunlar için **Çoklu Öğün Planı** kutusundan *Her Öğüne Ayrı A4* veya *Sayfa Başına 2 Öğün* seçebilirsiniz."
					)

				ui.markdown("**🏷️ Kağıtta Gösterilecek Bilgiler**")
				chk_r1a, chk_r1b = ui.columns(2)
				with chk_r1a:
					pr_kcal = ui.checkbox("Kalori (kcal) Göster", value=True, key="caf_print_kcal")
					pr_al = ui.checkbox("Alerjen Uyarısı Göster", value=True, key="caf_print_al")
				with chk_r1b:
					pr_carb = ui.checkbox("Karbonhidrat (g) Göster", value=True, key="caf_print_carbs")
					pr_per_dish = ui.checkbox("Yemek Bazlı Kalori Detayı", value=False, key="caf_print_per_dish")

			is_all_weeks = (len(chosen_wk_idxs) == len(weeks))
			eff_sel_weeks: list[int] | None = None if is_all_weeks else chosen_wk_idxs
			if is_all_weeks:
				scope_code = "monthly"
				eff_wk_single = wk_idx
				file_scope_slug = "aylik"
			elif len(chosen_wk_idxs) == 1:
				scope_code = "weekly"
				eff_wk_single = chosen_wk_idxs[0]
				file_scope_slug = f"hafta_{eff_wk_single + 1}"
			elif chosen_wk_idxs:
				scope_code = "monthly"
				eff_wk_single = chosen_wk_idxs[0]
				file_scope_slug = "hafta_" + "_".join(str(i + 1) for i in chosen_wk_idxs)
			else:
				scope_code = "monthly"
				eff_wk_single = wk_idx
				file_scope_slug = "secili_haftalar"

			layout_code = "compact_one_page" if "Kompakt" in pr_layout_lbl else ("weekly_grid" if "Izgarası" in pr_layout_lbl else "standard")
			signers = resolve_menu_signers_for_print(app_cfg)

			common_a4_kwargs: dict[str, Any] = {
				"year_month": sel_ym,
				"scope": scope_code,
				"week_index": eff_wk_single,
				"active_slots": active_slots,
				"show_kcal": pr_kcal,
				"show_carbs": pr_carb,
				"show_allergens": pr_al,
				"include_weekends": inc_wknd,
				"layout_mode": layout_code,
				"signers": signers,
				"school_meta": app_cfg,
				"meal_page_mode": pr_page_mode,
				"page_orientation": pr_orient,
				"show_per_dish_nutrition": pr_per_dish,
				"selected_week_indices": eff_sel_weeks,
				"week_list_mode": pr_week_list_mode,
			}

			a4_html = build_menu_a4_html(connect_db_fn, **common_a4_kwargs)

			with ui.container(border=True):
				ui.markdown("##### 📥 Resmi Çıktılar & İndirme")
				ui.download_button(
					"📝 A4 Resmi Menü İndir (.docx)",
					data=lambda: build_menu_a4_docx(connect_db_fn, **common_a4_kwargs),
					file_name=f"Yemekhane_Menu_{sel_ym}_{file_scope_slug}.docx",
					mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
					type="primary",
					use_container_width=True,
					key="caf_dl_menu_docx",
				)
				ui.download_button(
					"📄 A4 Resmi Menü İndir (.pdf)",
					data=lambda: build_menu_a4_pdf(connect_db_fn, **common_a4_kwargs),
					file_name=f"Yemekhane_Menu_{sel_ym}_{file_scope_slug}.pdf",
					mime="application/pdf",
					use_container_width=True,
					key="caf_dl_menu_pdf",
					help="Tarayıcı adres/tarih üst bilgisi olmadan, satırları sayfa ortasından bölmeyen temiz A4 PDF üretir.",
				)
				ui.download_button(
					"📸 A4 Önizlemeyi Ekran Fotoğrafı Kaydet (.jpg)",
					data=lambda: build_menu_a4_jpg(connect_db_fn, **common_a4_kwargs),
					file_name=f"Yemekhane_Menu_Onizleme_{sel_ym}_{file_scope_slug}.jpg",
					mime="image/jpeg",
					use_container_width=True,
					key="caf_dl_menu_jpg",
					help="A4 menü önizlemesindeki görünümü yüksek çözünürlüklü JPG görseli olarak kaydeder (WhatsApp, okul panosu veya web sitesi paylaşımı için idealdir).",
				)
				dl_sub1, dl_sub2 = ui.columns(2)
				with dl_sub1:
					ui.download_button(
						"🖨️ A4 HTML (.html)",
						data=a4_html.encode("utf-8"),
						file_name=f"Yemekhane_Menu_{sel_ym}_{file_scope_slug}.html",
						mime="text/html",
						use_container_width=True,
						key="caf_dl_menu_html",
					)
				with dl_sub2:
					ui.download_button(
						"📊 3 Sekmeli Menü Excel",
						data=lambda: build_school_menu_workbook_excel(connect_db_fn, sel_ym, school_meta=app_cfg),
						file_name=f"Yemekhane_Menu_{sel_ym}_3Sekme.xlsx",
						mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
						use_container_width=True,
						key="caf_dl_menu_xlsx",
					)

				ui.markdown("**🍳 Mutfak & Özel Diyet Fişleri**")
				ex_m1, ex_m2 = ui.columns(2)
				with ex_m1:
					ui.download_button(
						"🛒 Malzeme İhtiyaç (.xlsx)",
						data=lambda: build_shopping_list_excel(build_menu_shopping_list(connect_db_fn, sel_ym), sel_ym),
						file_name=f"Mutfak_Malzeme_Ihtiyac_{sel_ym}.xlsx",
						mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
						use_container_width=True,
						key="caf_mp_dl_shop_xlsx",
					)
				with ex_m2:
					ui.download_button(
						"🥗 Özel Diyet & Alerji (.docx)",
						data=lambda: build_allergy_kitchen_prep_docx(connect_db_fn, sel_ym, school_meta=app_cfg, mask_fn=mask_fn),
						file_name=f"Ozel_Diyet_Alerji_Mutfak_Fisi_{sel_ym}.docx",
						mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
						use_container_width=True,
						key="caf_mp_dl_allergy_docx",
					)

				sig_preview_names = [f"{r}: {p}" for r, p in signers if str(p or "").strip()]
				if sig_preview_names:
					ui.caption("✍️ **İmza Bloğu:** " + " · ".join(sig_preview_names))

		with st_right:
			prv_bar_l, prv_bar_r = ui.columns([1.65, 1.0], vertical_alignment="center")
			with prv_bar_l:
				sel_wk_cnt_lbl = "Tüm Ay" if is_all_weeks else f"{len(chosen_wk_idxs)} Hafta Seçili"
				ui.caption(f"👁️ **Canlı A4 Menü Önizleme** · {sel_wk_cnt_lbl} · {A4_WEEK_LIST_MODES.get(pr_week_list_mode, '')}")
			with prv_bar_r:
				ui.download_button(
					"📸 Önizlemeyi JPG Olarak Kaydet (.jpg)",
					data=lambda: build_menu_a4_jpg(connect_db_fn, **common_a4_kwargs),
					file_name=f"Yemekhane_Menu_Onizleme_{sel_ym}_{file_scope_slug}.jpg",
					mime="image/jpeg",
					use_container_width=True,
					key="caf_dl_menu_jpg_top",
					help="Sağdaki A4 menü önizleme görünümünü doğrudan JPG fotoğrafı olarak bilgisayarınıza kaydeder.",
				)
			ui.components.v1.html(a4_html, height=730, scrolling=True)

	# =========================================================================
	# ALT SEKME 4: AKILLI ARAÇLAR, ŞABLONLAR, DENETÇİ & ÖĞÜN YÖNETİMİ
	# =========================================================================
	with mp_tabs[3]:
		# Kart 1: AI Tasarımcı & Dosya / Excel İçe Aktarma
		with ui.container(border=True):
			ui.markdown("##### 🤖 Otomatik Menü Oluşturma & Dosyadan / Excel'den İçe Aktarma")
			if not is_on:
				ui.caption("ℹ️ Gemini AI kapalı; sağ taraftan kurumsal Excel/CSV menü şablonu yükleyebilir veya alttaki kopyalama/şablon araçlarını kullanabilirsiniz.")
			ai_col_l, ai_col_r = ui.columns(2)
			with ai_col_l:
				if is_on:
					ai_menu_inst = ui.text_input(
						"✨ Gemini AI Menü Tercihi",
						placeholder="Örn: Haftada 2 gün kurubaklagil, 1 gün tavuk/balık, dengeli kalori",
						key="caf_ai_menu_inst",
					)
					ai_opt1, ai_opt2 = ui.columns([1.35, 1.0], vertical_alignment="center")
					with ai_opt1:
						ai_only_empty = ui.checkbox(
							"📅 Yalnızca Boş İş Günlerini Doldur",
							value=False,
							key="caf_ai_only_empty_days",
							help="İşaretlenirse dolu günler korunur, yalnızca boş iş günlerine AI menü üretilir.",
						)
					with ai_opt2:
						ai_max_budget = ui.number_input(
							"Maks. Tabak Bütçesi (₺)",
							min_value=0.0,
							step=5.0,
							value=0.0,
							key="caf_ai_max_plate_tl",
						)
					if ui.button("✨ İş Günlerine AI Menü Tasarla (Önizlemeli)", type="primary", use_container_width=True, key="caf_btn_ai_gen_menu"):
						fully_planned_dates_set = {
							w["date_iso"]
							for w in workdays
							if active_slots and all(plans.get((w["date_iso"], sl), {}).get("dish_ids") for sl in active_slots)
						}
						target_wds = (
							[w for w in workdays if w["date_iso"] not in fully_planned_dates_set]
							if ai_only_empty
							else list(workdays)
						)
						if not target_wds:
							ui.info("Seçili ayda doldurulacak boş iş günü / öğün kalmadı.")
						else:
							bank_compact = [
								{"id": d["id"], "name": d["name"], "category": d["category"], "kcal": d["total_kcal"], "allergens": d.get("allergens") or []}
								for d in dishes
							]
							existing_ctx = [
								{"date": r["plan_date"], "slot": r["meal_slot"], "dishes": r.get("dish_names") or []}
								for r in plans.values()
								if r.get("dish_names")
							] if ai_only_empty else None
							saved_rules_inst = build_ai_auto_plan_instruction(parse_ai_auto_plan_rules(app_cfg), active_slots=active_slots)
							merged_ai_inst = "\n".join(x for x in (saved_rules_inst, str(ai_menu_inst or "").strip()) if x).strip()
							with ui.spinner("Gemini AI mevsimsel ve besin dengeli menü oluşturuyor..."):
								ok_gm, res_gm, used_gm = gai.generate_monthly_cafeteria_menu_with_gemini(
									api_key=api_key,
									model=model,
									year_month=sel_ym,
									workdays_list=[{"date": w["date_iso"], "weekday": w["weekday_name"]} for w in target_wds],
									meal_slots=active_slots,
									available_dishes=bank_compact,
									custom_instruction=merged_ai_inst,
									existing_plans_context=existing_ctx,
									max_plate_budget_tl=float(ai_max_budget or 0.0),
								)
							if ok_gm and res_gm.get("plans"):
								filtered_plans = [
									pl_item for pl_item in res_gm["plans"]
									if not (
										ai_only_empty
										and plans.get(
											(
												str(pl_item.get("plan_date") or "")[:10],
												_match_slot_to_active(pl_item.get("meal_slot"), active_slots) or str(pl_item.get("meal_slot") or ""),
											),
											{},
										).get("dish_ids")
									)
								]
								ui.session_state["caf_ai_menu_preview"] = {"plans": filtered_plans or res_gm["plans"], "note": f"{len(filtered_plans or res_gm['plans'])} öğün planı ({used_gm}) hazırlandı."}
							else:
								ui.error(f"AI menü hatası: {(res_gm or {}).get('error', 'Yanıt alınamadı')}")

					ui.markdown("---")
					up_mfile = ui.file_uploader(
						"📎 PDF / Word / Görsel Yemek Listesini AI ile Oku",
						type=["pdf", "docx", "xlsx", "xls", "png", "jpg", "jpeg", "txt"],
						key="caf_ai_menu_file",
					)
					paste_mtxt = ui.text_area(
						"Veya Menü Metni Yapıştır",
						height=62,
						key="caf_ai_menu_paste",
						placeholder="02.11.2026 Öğle: Mercimek Çorbası, Etli Nohut...",
					)
					if ui.button("📥 Belgedeki Menüyü AI ile Oku", use_container_width=True, key="caf_btn_ai_parse_menu"):
						fb = up_mfile.getvalue() if up_mfile is not None else None
						fn = up_mfile.name if up_mfile is not None else ""
						strict_pdf = str(app_cfg.get("gemini_strict_kvkk_pdf", "0")).strip() == "1"
						if fb is None and not (paste_mtxt or "").strip():
							ui.warning("Lütfen önce bir dosya yükleyin veya menü metnini yapıştırın.")
						else:
							with ui.spinner("Gemini AI belgeyi iş günlerine ayrıştırıyor..."):
								ok_pm, res_pm, used_pm = gai.parse_cafeteria_menu_or_payments_text_with_gemini(
									api_key=api_key,
									model=model,
									task_mode="menu",
									workdays_list=[w["date_iso"] for w in workdays],
									meal_slots=active_slots,
									raw_text=paste_mtxt,
									file_bytes=fb,
									file_name=fn,
									strict_kvkk_pdf=strict_pdf,
								)
							if ok_pm and res_pm.get("plans"):
								ui.session_state["caf_ai_menu_preview"] = {"plans": res_pm["plans"], "note": f"{len(res_pm['plans'])} öğün belgeden çıkarıldı ({used_pm})."}
							else:
								ui.error(f"Menü okuma hatası: {(res_pm or {}).get('error', 'Satır bulunamadı')}")
				else:
					ui.info("🤖 AI destekli otomatik menü tasarımı ve PDF/görsel okuma için Ayarlar → Yapay Zeka bölümünden Gemini API anahtarını etkinleştirebilirsiniz.")

			with ai_col_r:
				ui.markdown("**📥 Excel / CSV Şablonundan Menü & Kalori Tablosu İçe Aktar**")
				ui.caption("Kurum antetli 3 sekmeli Yemek Listesi (.xlsx) veya aynı düzendeki (.csv) şablonunu doğrudan takvime ve Yemekler Bankasına aktarır.")
				up_menu_xl = ui.file_uploader(
					"Menü Excel (.xlsx) veya CSV (.csv) Dosyası Seçin",
					type=["xlsx", "csv"],
					key="caf_menu_import_file",
				)
				if ui.button("✅ Excel / CSV Menüyü İçe Aktar", type="primary", use_container_width=True, key="caf_btn_import_menu_xlsx"):
					if up_menu_xl is None:
						ui.warning("Lütfen önce .xlsx veya .csv formatında menü dosyası seçin.")
					else:
						def_slot_imp = active_slots[0] if active_slots else "Öğle Yemeği"
						res_imp = import_school_menu_from_excel_or_csv(
							connect_db_fn,
							up_menu_xl.getvalue(),
							up_menu_xl.name,
							default_slot=def_slot_imp,
							sync_to_diabetes=bool(auto_sync_diab),
						)
						if res_imp.get("error"):
							ui.error(str(res_imp["error"]))
						else:
							ui.success(
								f"✅ İçe aktarma tamamlandı: {res_imp.get('plans_saved', 0)} gün/öğün planı "
								f"ve {res_imp.get('dishes_upserted', 0)} yemek kalemi güncellendi."
							)
							ui.rerun()

			prev_m = ui.session_state.get("caf_ai_menu_preview")
			if isinstance(prev_m, dict) and prev_m.get("plans"):
				ui.success(f"🤖 **Önizleme:** {prev_m.get('note')}")
				prev_rows = []
				for pl_it in prev_m["plans"][:40]:
					d_nms = [
						(str(x.get("name") or "").strip() if isinstance(x, dict) else str(x or "").strip())
						for x in (pl_it.get("dishes") or [])
					]
					prev_rows.append({
						"Tarih": str(pl_it.get("plan_date") or "")[:10],
						"Öğün": str(pl_it.get("meal_slot") or ""),
						"Yemekler": ", ".join(nm for nm in d_nms if nm),
					})
				ui.dataframe(pd.DataFrame(prev_rows), hide_index=True, use_container_width=True)
				save_new_bank = ui.checkbox("✨ Bankada olmayan yeni yemekleri Yemekler Bankasına da otomatik kaydet", value=True, key="caf_ai_menu_save_bank")
				pm1, pm2 = ui.columns(2)
				with pm1:
					if ui.button("✅ Onayla ve AI Menüsünü Takvime İşle", type="primary", use_container_width=True, key="caf_btn_commit_ai_menu"):
						by_name = {_tr_fold(d["name"]): int(d["id"]) for d in dishes}
						applied_n = 0
						for item in prev_m["plans"]:
							p_dt = str(item.get("plan_date") or "")[:10]
							sl_nm = _match_slot_to_active(item.get("meal_slot"), active_slots) or str(item.get("meal_slot") or active_slots[0])
							d_ids_p: list[int] = []
							cust_p: list[dict[str, Any]] = []
							for raw_dnm in (item.get("dishes") or []):
								if isinstance(raw_dnm, dict):
									dnm_s = str(raw_dnm.get("name") or "").strip()
									k_c = _safe_float(raw_dnm.get("kcal"), 0.0)
									c_c = _safe_float(raw_dnm.get("carbs_g"), 0.0)
									al_c = str(raw_dnm.get("allergen") or "")
								else:
									dnm_s = str(raw_dnm or "").strip()
									k_c, c_c, al_c = 0.0, 0.0, ""
								if not dnm_s:
									continue
								found_id = by_name.get(_tr_fold(dnm_s))
								if found_id:
									d_ids_p.append(found_id)
								elif save_new_bank:
									new_id, _cr, _ai = register_missing_dish_to_bank(
										connect_db_fn,
										{"name": dnm_s, "kcal": k_c, "carbs_g": c_c, "allergen": al_c},
										meal_slot=sl_nm,
										is_ai_on=False,
									)
									if new_id:
										by_name[_tr_fold(dnm_s)] = new_id
										d_ids_p.append(new_id)
								else:
									cust_p.append({"name": dnm_s, "kcal": k_c, "carbs_g": c_c, "allergen": al_c})
							if p_dt and (d_ids_p or cust_p):
								upsert_menu_plan_slot(
									connect_db_fn,
									plan_date=p_dt,
									meal_slot=sl_nm,
									dish_ids=d_ids_p,
									custom_items=cust_p,
									sync_to_diabetes=auto_sync_diab,
								)
								ui.session_state.pop(f"caf_ms_{p_dt}_{sl_nm}", None)
								ui.session_state.pop(f"caf_ex_{p_dt}_{sl_nm}", None)
								applied_n += 1
						ui.session_state.pop("caf_ai_menu_preview", None)
						ui.success(f"✅ {applied_n} öğün planı kaydedildi.")
						ui.rerun()
				with pm2:
					if ui.button("✖ Önizlemeyi İptal Et", use_container_width=True, key="caf_btn_cancel_ai_menu"):
						ui.session_state.pop("caf_ai_menu_preview", None)
						ui.rerun()

		# Kart 2: Hizalı Kopyalama, Gün Takası & Döngüsel Şablonlar
		with ui.container(border=True):
			ui.markdown("##### 🔄 Hizalı Kopyalama, Gün Takası & Döngüsel Şablonlar")
			tl1, tl2 = ui.columns(2)
			with tl1:
				ui.markdown("**📆 Başka Aydan Hafta-Günü Hizalı Kopyala (Pzt → Pzt)**")
				src_ym_choices = [m for m in month_options if m != sel_ym]
				cp_c1, cp_c2, cp_c3 = ui.columns([1.3, 1.0, 1.0], vertical_alignment="bottom")
				with cp_c1:
					src_ym_pick = ui.selectbox("Kaynak Ay", src_ym_choices or [sel_ym], format_func=_fmt_ym, key="caf_aligned_cp_src")
				with cp_c2:
					cp_ow = ui.checkbox("Dolu günleri ez", value=False, key="caf_aligned_cp_ow")
				with cp_c3:
					if ui.button("📋 Hizalı Kopyala", use_container_width=True, key="caf_btn_aligned_cp"):
						res_acp = copy_month_menu_aligned(
							connect_db_fn,
							src_ym_pick,
							sel_ym,
							meal_slots=active_slots,
							overwrite=cp_ow,
							include_weekends=inc_wknd,
							sync_to_diabetes=auto_sync_diab,
						)
						ui.success(f"✅ {_fmt_ym(src_ym_pick)} ayından hafta günü hizalı {res_acp['copied']} öğün kopyalandı.")
						ui.rerun()

				if len(workdays) >= 2:
					ui.markdown("**⇄ İki İş Gününün Menüsünü Takas Et**")
					wd_lbl_map = {f"{d['day_num']:02d}.{sel_ym[5:7]}.{sel_ym[:4]} ({d['weekday_name']})": d["date_iso"] for d in workdays}
					wd_lbl_keys = list(wd_lbl_map.keys())
					sw_c1, sw_c2, sw_c3 = ui.columns([1.2, 1.2, 0.9], vertical_alignment="bottom")
					with sw_c1:
						sw_a = ui.selectbox("1. Gün", wd_lbl_keys, index=0, key="caf_swap_day_a")
					with sw_c2:
						sw_b = ui.selectbox("2. Gün", wd_lbl_keys, index=min(1, len(wd_lbl_keys) - 1), key="caf_swap_day_b")
					with sw_c3:
						if ui.button("⇄ Takas Et", use_container_width=True, key="caf_btn_swap_days"):
							sw_cnt = swap_menu_plan_days(
								connect_db_fn, wd_lbl_map[sw_a], wd_lbl_map[sw_b], meal_slots=active_slots, sync_to_diabetes=auto_sync_diab
							)
							ui.success(f"✅ {sw_cnt} öğün karşılıklı takas edildi.")
							ui.rerun()

			with tl2:
				ui.markdown("**🗂️ Döngüsel Menü Şablonu (Kaydet / Uygula)**")
				tmpls = get_menu_rotation_templates(app_cfg)
				tm_c1, tm_c2 = ui.columns([1.55, 1.05], vertical_alignment="bottom")
				with tm_c1:
					new_tmpl_nm = ui.text_input("Şablon Adı", placeholder="Örn: Kış 4 Haftalık Menü", key="caf_tmpl_new_nm")
				with tm_c2:
					if ui.button("💾 Şablon Kaydet", use_container_width=True, key="caf_btn_save_tmpl"):
						r_st = save_menu_rotation_template(
							connect_db_fn, save_cfg_fn, app_cfg, template_name=new_tmpl_nm, source_ym=sel_ym, meal_slots=active_slots, include_weekends=inc_wknd
						)
						if r_st.get("ok"):
							if callable(ctx_api.get("clear_all_data_caches")):
								ctx_api["clear_all_data_caches"]()
							ui.success(f"✅ “{r_st['template_name']}” şablonu kaydedildi ({r_st['slots_count']} öğün).")
							ui.rerun()
						else:
							ui.warning(str(r_st.get("error") or ""))
				if tmpls:
					ap_c1, ap_c2, ap_c3 = ui.columns([1.5, 0.95, 0.75], vertical_alignment="bottom")
					with ap_c1:
						pick_tmpl = ui.selectbox("Kayıtlı Şablonlar", list(tmpls.keys()), key="caf_tmpl_pick")
					with ap_c2:
						if ui.button("▶ Aya Uygula", type="primary", use_container_width=True, key="caf_btn_apply_tmpl"):
							r_ap = apply_menu_rotation_template(
								connect_db_fn, app_cfg, template_name=pick_tmpl, target_ym=sel_ym, overwrite=False, include_weekends=inc_wknd, sync_to_diabetes=auto_sync_diab
							)
							ui.success(f"✅ Şablondan {r_ap.get('applied', 0)} boş öğün dolduruldu.")
							ui.rerun()
					with ap_c3:
						if ui.button("🗑️ Sil", use_container_width=True, key="caf_btn_del_tmpl"):
							delete_menu_rotation_template(connect_db_fn, save_cfg_fn, app_cfg, pick_tmpl)
							if callable(ctx_api.get("clear_all_data_caches")):
								ctx_api["clear_all_data_caches"]()
							ui.rerun()

				ui.markdown("**💉 Diyabet Senkronizasyonu**")
				if ui.button("💉 Tüm Ayı Diyabet Modülüne Eşitle", type="secondary", use_container_width=True, key="caf_btn_sync_diab_all"):
					cnt_s = sync_cafeteria_month_to_diabetes(connect_db_fn, sel_ym)
					ui.success(f"✅ {cnt_s} öğün İnsülin & Diyabet Yönetimi modülüyle eşitlendi.")

		# Beslenme Kalite Karnesi & AI Klinik Güvenlik Denetçisi
		if plans:
			with ui.expander("🛡️ Beslenme Kalite Karnesi, Tekrar Kuralları & AI Klinik Denetçi (Alerji · Çölyak · Diyabet)", expanded=False):
				if local_eval:
					ev_c1, ev_c2 = ui.columns([0.9, 2.5], vertical_alignment="center")
					with ev_c1:
						ui.metric("Yerel Denge & Çeşitlilik", f"{local_eval['score']} / 100")
					with ev_c2:
						cat_str = " · ".join(f"**{k}:** {v}" for k, v in local_eval["category_counts"].items() if v > 0)
						ui.caption(f"🥗 **Aylık Besin Grubu Dağılımı:** {cat_str or 'Henüz veri yok'}")
					if local_eval["warnings"]:
						ui.dataframe(pd.DataFrame(local_eval["warnings"][:20]), hide_index=True, use_container_width=True)
					else:
						ui.success("✅ Haftalık tekrar, çift yoğun karbonhidrat veya seçili MEB kalori bandı sapması tespit edilmedi.")

				if is_on:
					ui.markdown("---")
					if ui.button("🔍 Seçili Ay Menüsünü Gemini AI ile Klinik Risklere Göre Denetle", key="caf_btn_ai_audit_menu"):
						risk_ctx = get_clinical_nutrition_risk_summary(connect_db_fn, mask_fn=mask_fn)
						plan_sum = [
							{
								"plan_date": r["plan_date"],
								"meal_slot": r["meal_slot"],
								"dishes": r.get("dish_names") or [],
								"total_kcal": r.get("total_kcal"),
								"total_carbs_g": r.get("total_carbs_g"),
								"allergens": r.get("allergens") or [],
							}
							for r in plans.values()
						]
						dish_comp = [{"name": d["name"], "category": d["category"], "kcal": d["total_kcal"], "allergens": d.get("allergens") or []} for d in dishes]
						with ui.spinner("Gemini AI planlı menüyü alerji, çölyak ve diyabet güvenliği açısından denetliyor..."):
							ok_au, res_au, used_au = gai.audit_cafeteria_menu_with_gemini(
								api_key=api_key,
								model=model,
								year_month=sel_ym,
								planned_menu_summary=plan_sum,
								clinical_risk_summary=risk_ctx,
								available_dishes=dish_comp,
							)
						if ok_au:
							ui.session_state["caf_ai_menu_audit"] = res_au
							ui.success(f"✅ Güvenlik denetimi tamamlandı ({used_au}).")
						else:
							ui.error(f"Denetim hatası: {(res_au or {}).get('error', 'Yanıt alınamadı')}")

					au_res = ui.session_state.get("caf_ai_menu_audit")
					if isinstance(au_res, dict) and au_res.get("overall_summary"):
						ui.metric("AI Beslenme & Klinik Uyum Skoru", f"{au_res.get('balance_score', '—')} / 100")
						ui.info(str(au_res["overall_summary"]))
						findings = au_res.get("risk_findings") or []
						if findings:
							ui.dataframe(pd.DataFrame(findings), hide_index=True, use_container_width=True)
							actionable_f = [
								f for f in findings
								if isinstance(f, dict) and str(f.get("plan_date") or "").strip() and str(f.get("recommended_alternative") or "").strip()
							]
							if actionable_f:
								af_c1, af_c2 = ui.columns([2.2, 1.0], vertical_alignment="bottom")
								af_opts = {
									f"{f.get('plan_date')} ({f.get('meal_slot') or active_slots[0]}) → İkame: {str(f.get('recommended_alternative'))[:55]}": f
									for f in actionable_f
								}
								with af_c1:
									picked_af_k = ui.selectbox("AI İkame / Düzeltme Önerisi Seç", list(af_opts.keys()), key="caf_ai_audit_fix_sel")
								with af_c2:
									if ui.button("🔄 İkame Notuna İşle", use_container_width=True, key="caf_btn_apply_audit_alt"):
										chosen_f = af_opts[picked_af_k]
										f_dt = str(chosen_f.get("plan_date"))[:10]
										f_sl = str(chosen_f.get("meal_slot") or active_slots[0])
										ex_r = plans.get((f_dt, f_sl))
										if ex_r:
											upsert_menu_plan_slot(
												connect_db_fn,
												plan_date=f_dt,
												meal_slot=f_sl,
												dish_ids=ex_r.get("dish_ids") or [],
												custom_items=ex_r.get("custom_items") or [],
												notes=str(ex_r.get("notes") or ""),
												alt_menu_note=str(chosen_f.get("recommended_alternative") or ""),
												sync_to_diabetes=auto_sync_diab,
											)
											ui.success(f"✅ {f_dt} ({f_sl}) için AI ikame önerisi kaydedildi.")
											ui.rerun()
						for wn in (au_res.get("weekly_nutrition_notes") or []):
							ui.caption(f"• {wn}")

		# Öğün Yönetimi (Öğün Adı Değiştirme & Özel Öğün Oluşturma)
		_render_meal_slot_manager_expander(ctx_api, app_cfg, sched, key_prefix="caf_mp", expanded=False)

		# Sütunlu Tablo Özeti (İsteğe Bağlı Başvuru Görünümü)
		planned_col_rows = build_planned_menu_columnar_rows(
			workdays,
			plans,
			active_slots,
			meal_times=sched["meal_times"],
			ramazan_mode=sched["ramazan_mode"],
			ramazan_times=ram_times_planner,
		)
		with ui.expander(f"📋 Planlanmış Menü Tablo Özeti ({tot_planned_meals_cnt} Öğün)", expanded=False):
			if planned_col_rows:
				ui.dataframe(pd.DataFrame(planned_col_rows), hide_index=True, use_container_width=True)
			else:
				ui.caption("Seçili ay için henüz öğün girilmiş gün bulunmuyor.")


def _calc_live_invoice_details(
	rows_in: list[dict[str, Any]],
	*,
	price_mode: str = "auto",
	editor_state: dict[str, Any] | None = None,
	base_len: int = 0,
) -> tuple[list[dict[str, Any]], float, float, float, int]:
	"""Fatura satırlarından ara toplam, KDV, genel toplam, birim fiyat ve birim maliyet (KDV dahil) hesaplar."""
	ed_st = editor_state if isinstance(editor_state, dict) else {}
	edited_map = ed_st.get("edited_rows") or {}
	deleted_set = {int(d) for d in (ed_st.get("deleted_rows") or []) if str(d).isdigit()}
	added_list = list(ed_st.get("added_rows") or [])
	kept_base = [i for i in range(max(base_len, len(rows_in))) if i not in deleted_set]

	detail_rows: list[dict[str, Any]] = []
	sub_v, vat_v, tot_sum, valid_n = 0.0, 0.0, 0.0, 0
	for vis_idx, x in enumerate(rows_in):
		nm_x = str(x.get("Ürün Adı") or "").strip()
		if not nm_x:
			continue
		q_x = max(0.0, _safe_float(x.get("Miktar"), 0.0))
		unit_x = _normalize_purchase_unit(x.get("Miktar Çeşidi") or x.get("Miktar Cinsi") or "kg")
		vr_x = max(0.0, _safe_float(x.get("KDV (%)"), 0.0))
		p_raw = max(0.0, _safe_float(x.get("Birim Fiyat (₺)"), 0.0))
		tot_raw = max(0.0, _safe_float(x.get("Toplam Tutar (₺)"), 0.0))

		if price_mode == "total":
			use_total = True
		elif price_mode == "unit":
			use_total = False
		else:
			if vis_idx < len(kept_base) and base_len > 0:
				b_pos = kept_base[vis_idx]
				r_edits = edited_map.get(b_pos) or edited_map.get(str(b_pos)) or {}
				if "Toplam Tutar (₺)" in r_edits and "Birim Fiyat (₺)" not in r_edits:
					use_total = True
				elif "Birim Fiyat (₺)" in r_edits and "Toplam Tutar (₺)" not in r_edits:
					use_total = False
				elif "Miktar" in r_edits and p_raw > 0:
					use_total = False
				else:
					use_total = bool(tot_raw > 0 and p_raw <= 0) or (tot_raw >= 0 and abs(tot_raw - q_x * p_raw * (1.0 + vr_x / 100.0)) > 0.05)
			else:
				a_idx = max(0, vis_idx - len(kept_base)) if base_len > 0 else vis_idx
				a_ed = added_list[a_idx] if a_idx < len(added_list) and isinstance(added_list[a_idx], dict) else {}
				use_total = bool(_safe_float(a_ed.get("Toplam Tutar (₺)"), 0.0) > 0 and _safe_float(a_ed.get("Birim Fiyat (₺)"), 0.0) <= 0) or (tot_raw > 0 and p_raw <= 0)

		if use_total:
			tot_line = tot_raw
			b_x = tot_line / (1.0 + vr_x / 100.0) if vr_x > 0 else tot_line
			vat_line = max(0.0, tot_line - b_x)
			p_x = (b_x / q_x) if q_x > 0 else 0.0
		else:
			p_x = p_raw
			b_x = q_x * p_x
			vat_line = b_x * (vr_x / 100.0)
			tot_line = b_x + vat_line

		unit_cost = (tot_line / q_x) if q_x > 0 else (p_x * (1.0 + vr_x / 100.0))
		raw_cat_x = str(x.get("Kategori") or "").strip()
		cat_x = raw_cat_x if (raw_cat_x in PURCHASE_CATEGORIES and raw_cat_x != "Diğer") else infer_purchase_category(nm_x, fallback=raw_cat_x or "Diğer")
		canon_x, net_q_x, net_u_x = infer_canonical_product_and_pack(nm_x, q_x, unit_x)

		sub_v += b_x
		vat_v += vat_line
		tot_sum += tot_line
		valid_n += 1
		detail_rows.append({
			"Malın Cinsi": nm_x,
			"Ana Gıda Grubu": canon_x,
			"Kategori": cat_x,
			"Miktar": round(q_x, 3),
			"Miktar Cinsi": unit_x,
			"Bizden Alınan Tutar (₺)": round(tot_line, 2),
			"Birim Fiyat (KDV Hariç ₺)": round(p_x, 2),
			"KDV (%)": round(vr_x, 1),
			"Birim Maliyet (KDV Dahil ₺)": round(unit_cost, 2),
			"Net Eşdeğer": f"{net_q_x:g} {net_u_x}",
			"_save_item": {
				"item_name": nm_x,
				"category": cat_x,
				"quantity": round(q_x, 3),
				"unit_type": unit_x,
				"unit_price": round(p_x, 2),
				"vat_rate": round(vr_x, 1),
				"line_total": round(tot_line, 2),
				"_price_source": "total" if use_total else "unit",
				"expiry_date": str(x.get("SKT (Ops.)") or "").strip()[:10],
				"notes": str(x.get("Not") or "").strip(),
				"canonical_name": canon_x,
				"net_qty": net_q_x,
				"net_unit": net_u_x,
			},
		})
	return detail_rows, round(sub_v, 2), round(vat_v, 2), round(tot_sum, 2), valid_n


def _calc_live_invoice_totals(rows_in: list[dict[str, Any]]) -> tuple[float, float, float, int]:
	_, sub_v, vat_v, tot_v, valid_n = _calc_live_invoice_details(rows_in, price_mode="unit")
	return sub_v, vat_v, tot_v, valid_n


def _render_invoice_editor_body(
	ctx_api: dict[str, Any],
	*,
	editing_purchase: dict[str, Any] | None,
	key_prefix: str,
	in_dialog: bool,
) -> None:
	"""Fatura adını (varsayılan tarih), kalemlerini, bizden alınan tutarı ve hesaplanan birim fiyatını düzenleme formu."""
	connect_db_fn = ctx_api["connect_db"]
	editing_pid = int(editing_purchase["id"]) if editing_purchase else None
	p_sig = f"pid:{editing_pid}" if editing_pid else "new"
	sig_key = f"{key_prefix}_loaded_sig"
	pm_key = f"{key_prefix}_price_mode"
	prev_pm_key = f"{key_prefix}_prev_price_mode"
	last_auto_nm_key = f"{key_prefix}_last_auto_inv_name"

	if ui.session_state.get(sig_key) != p_sig:
		ui.session_state[sig_key] = p_sig
		ui.session_state.pop(f"{key_prefix}_items_editor", None)
		ui.session_state[prev_pm_key] = None
		if editing_purchase:
			try:
				dt_init = date.fromisoformat(str(editing_purchase["invoice_date"])[:10])
			except Exception:
				dt_init = date.today()
			ui.session_state[f"{key_prefix}_date"] = dt_init
			inv_nm_loaded = str(editing_purchase.get("invoice_name") or "").strip() or _format_tr_date(dt_init.isoformat())
			ui.session_state[f"{key_prefix}_name"] = inv_nm_loaded
			ui.session_state[last_auto_nm_key] = _format_tr_date(dt_init.isoformat())
			ui.session_state[f"{key_prefix}_no"] = str(editing_purchase.get("invoice_no") or "")
			ui.session_state[f"{key_prefix}_sup"] = str(editing_purchase.get("supplier_name") or "")
			if editing_purchase.get("category") in PURCHASE_CATEGORIES:
				ui.session_state[f"{key_prefix}_cat"] = editing_purchase["category"]
			ui.session_state[f"{key_prefix}_st"] = (
				editing_purchase.get("payment_status")
				if editing_purchase.get("payment_status") in ("Ödendi", "Vadeli / Bekliyor")
				else "Ödendi"
			)
			ui.session_state[f"{key_prefix}_notes"] = str(editing_purchase.get("notes") or "")
			ui.session_state[f"{key_prefix}_disc"] = float(_safe_float(editing_purchase.get("discount_amount"), 0.0))
			ui.session_state[f"{key_prefix}_items_draft"] = [dict(r) for r in (editing_purchase.get("items") or [])]
		else:
			dt_def = ui.session_state.get(f"{key_prefix}_date") or date.today()
			dt_tr_def = _format_tr_date(dt_def.isoformat() if isinstance(dt_def, date) else str(dt_def))
			cur_nm_existing = str(ui.session_state.get(f"{key_prefix}_name") or "").strip()
			ui.session_state[f"{key_prefix}_name"] = cur_nm_existing or dt_tr_def
			ui.session_state[last_auto_nm_key] = dt_tr_def
			if f"{key_prefix}_no" not in ui.session_state:
				ui.session_state[f"{key_prefix}_no"] = ""
			if f"{key_prefix}_sup" not in ui.session_state:
				ui.session_state[f"{key_prefix}_sup"] = ""
			if f"{key_prefix}_notes" not in ui.session_state:
				ui.session_state[f"{key_prefix}_notes"] = ""
			if f"{key_prefix}_disc" not in ui.session_state:
				ui.session_state[f"{key_prefix}_disc"] = 0.0
			if f"{key_prefix}_st" not in ui.session_state:
				ui.session_state[f"{key_prefix}_st"] = "Ödendi"

	fc0, fc1, fc2, fc3, fc4, fc5 = ui.columns([1.15, 0.95, 0.9, 1.15, 1.05, 0.9])
	inv_dt = fc1.date_input("Fatura Tarihi", value=date.today(), key=f"{key_prefix}_date")
	dt_tr_cur = _format_tr_date(inv_dt.isoformat())
	prev_auto = ui.session_state.get(last_auto_nm_key) or ""
	cur_nm_state = str(ui.session_state.get(f"{key_prefix}_name") or "").strip()
	if not cur_nm_state or cur_nm_state == prev_auto:
		ui.session_state[f"{key_prefix}_name"] = dt_tr_cur
	ui.session_state[last_auto_nm_key] = dt_tr_cur

	inv_name = fc0.text_input("Fatura Adı (Tarih)", key=f"{key_prefix}_name", placeholder="Örn: 16.11.2026")
	inv_no = fc2.text_input("Fiş / Fatura No", key=f"{key_prefix}_no", placeholder="Örn: Fiş-001")
	inv_sup = fc3.text_input("Tedarikçi (Opsiyonel)", key=f"{key_prefix}_sup", placeholder="Örn: Hal / Kasap / Market")
	inv_cat = fc4.selectbox("Fatura Kategorisi", ["Otomatik"] + PURCHASE_CATEGORIES, key=f"{key_prefix}_cat")
	inv_st = fc5.selectbox("Ödeme Durumu", ["Ödendi", "Vadeli / Bekliyor"], key=f"{key_prefix}_st")

	pm_lbl = ui.radio(
		"Fiyat Hesaplama Yöntemi",
		[
			"Otomatik (Bizden Alınan Tutar veya Birim Fiyat Gir)",
			"Toplam Tutardan Birim Maliyet Hesapla",
			"Birim Fiyattan Toplam Tutar Hesapla",
		],
		horizontal=True,
		key=pm_key,
	)
	if "Toplam Tutardan" in str(pm_lbl or ""):
		pm_code = "total"
	elif "Birim Fiyattan" in str(pm_lbl or ""):
		pm_code = "unit"
	else:
		pm_code = "auto"

	if ui.session_state.get(prev_pm_key) not in (None, pm_code):
		ui.session_state.pop(f"{key_prefix}_items_editor", None)
	ui.session_state[prev_pm_key] = pm_code

	cat_opts_ed = ["Otomatik"] + PURCHASE_CATEGORIES
	draft_pi = ui.session_state.get(f"{key_prefix}_items_draft") or [
		{"item_name": "", "category": "Otomatik", "quantity": 1.0, "unit_type": "kg", "unit_price": 0.0, "line_total": 0.0, "vat_rate": 0.0, "expiry_date": "", "notes": ""}
	]

	def _draft_row_line_total(r: dict[str, Any]) -> float:
		lt_e = _safe_float(r.get("line_total"), -1.0)
		if lt_e >= 0:
			return round(lt_e, 2)
		q_e = max(0.0, _safe_float(r.get("quantity"), 1.0))
		u_e = max(0.0, _safe_float(r.get("unit_price"), 0.0))
		v_e = max(0.0, _safe_float(r.get("vat_rate"), 0.0))
		return round(q_e * u_e * (1.0 + v_e / 100.0), 2)

	def _draft_unit(r: dict[str, Any]) -> str:
		u_n = _normalize_purchase_unit(r.get("unit_type") or "kg")
		return u_n if u_n in PURCHASE_UNITS else "kg"

	def _draft_cat(r: dict[str, Any]) -> str:
		rc = str(r.get("category") or "").strip()
		if rc in PURCHASE_CATEGORIES and rc != "Diğer":
			return rc
		nm_r = str(r.get("item_name") or "").strip()
		if nm_r:
			return infer_purchase_category(nm_r, fallback=inv_cat if inv_cat in PURCHASE_CATEGORIES else "Diğer")
		return "Otomatik"

	if pm_code == "total":
		df_pi = pd.DataFrame([
			{
				"Ürün Adı": str(r.get("item_name") or ""),
				"Kategori": _draft_cat(r),
				"Miktar": _safe_float(r.get("quantity"), 1.0),
				"Miktar Çeşidi": _draft_unit(r),
				"Toplam Tutar (₺)": _draft_row_line_total(r),
				"KDV (%)": _safe_float(r.get("vat_rate"), 0.0),
				"SKT (Ops.)": str(r.get("expiry_date") or ""),
				"Not": str(r.get("notes") or ""),
			}
			for r in draft_pi
		])
		col_cfg = {
			"Ürün Adı": ui.column_config.TextColumn("Malın Cinsi", required=True),
			"Kategori": ui.column_config.SelectboxColumn("Kategori", options=cat_opts_ed),
			"Miktar": ui.column_config.NumberColumn("Miktar", min_value=0.0, step=1.0),
			"Miktar Çeşidi": ui.column_config.SelectboxColumn("Birim", options=PURCHASE_UNITS),
			"Toplam Tutar (₺)": ui.column_config.NumberColumn("Bizden Alınan Tutar (₺)", min_value=0.0, step=10.0),
			"KDV (%)": ui.column_config.NumberColumn("KDV (%)", min_value=0.0, step=1.0),
			"SKT (Ops.)": ui.column_config.TextColumn("SKT"),
			"Not": ui.column_config.TextColumn("Fiş / Not"),
		}
	elif pm_code == "unit":
		df_pi = pd.DataFrame([
			{
				"Ürün Adı": str(r.get("item_name") or ""),
				"Kategori": _draft_cat(r),
				"Miktar": _safe_float(r.get("quantity"), 1.0),
				"Miktar Çeşidi": _draft_unit(r),
				"Birim Fiyat (₺)": _safe_float(r.get("unit_price"), 0.0),
				"KDV (%)": _safe_float(r.get("vat_rate"), 0.0),
				"SKT (Ops.)": str(r.get("expiry_date") or ""),
				"Not": str(r.get("notes") or ""),
			}
			for r in draft_pi
		])
		col_cfg = {
			"Ürün Adı": ui.column_config.TextColumn("Malın Cinsi", required=True),
			"Kategori": ui.column_config.SelectboxColumn("Kategori", options=cat_opts_ed),
			"Miktar": ui.column_config.NumberColumn("Miktar", min_value=0.0, step=1.0),
			"Miktar Çeşidi": ui.column_config.SelectboxColumn("Birim", options=PURCHASE_UNITS),
			"Birim Fiyat (₺)": ui.column_config.NumberColumn("Birim Fiyat (₺)", min_value=0.0, step=1.0),
			"KDV (%)": ui.column_config.NumberColumn("KDV (%)", min_value=0.0, step=1.0),
			"SKT (Ops.)": ui.column_config.TextColumn("SKT"),
			"Not": ui.column_config.TextColumn("Fiş / Not"),
		}
	else:
		df_pi = pd.DataFrame([
			{
				"Ürün Adı": str(r.get("item_name") or ""),
				"Kategori": _draft_cat(r),
				"Miktar": _safe_float(r.get("quantity"), 1.0),
				"Miktar Çeşidi": _draft_unit(r),
				"Birim Fiyat (₺)": _safe_float(r.get("unit_price"), 0.0),
				"Toplam Tutar (₺)": _draft_row_line_total(r),
				"KDV (%)": _safe_float(r.get("vat_rate"), 0.0),
				"SKT (Ops.)": str(r.get("expiry_date") or ""),
				"Not": str(r.get("notes") or ""),
			}
			for r in draft_pi
		])
		col_cfg = {
			"Ürün Adı": ui.column_config.TextColumn("Malın Cinsi", required=True),
			"Kategori": ui.column_config.SelectboxColumn("Kategori", options=cat_opts_ed),
			"Miktar": ui.column_config.NumberColumn("Miktar", min_value=0.0, step=1.0),
			"Miktar Çeşidi": ui.column_config.SelectboxColumn("Birim", options=PURCHASE_UNITS),
			"Birim Fiyat (₺)": ui.column_config.NumberColumn("Birim Fiyatı (₺)", min_value=0.0, step=1.0),
			"Toplam Tutar (₺)": ui.column_config.NumberColumn("Bizden Alınan Tutar (₺)", min_value=0.0, step=10.0),
			"KDV (%)": ui.column_config.NumberColumn("KDV (%)", min_value=0.0, step=1.0),
			"SKT (Ops.)": ui.column_config.TextColumn("SKT"),
			"Not": ui.column_config.TextColumn("Fiş / Not"),
		}

	ui.caption("💡 Örnek: **Malın Cinsi:** `Et`, **Miktar:** `3`, **Birim:** `kg` yazıp karşısına **Bizden Alınan Tutar:** `3600` girerseniz program altta **Birim Fiyat: 1.200 ₺/kg** hesaplar; birim fiyat girerseniz toplam tutarı hesaplar.")
	ed_pi = ui.data_editor(
		df_pi,
		num_rows="dynamic",
		hide_index=True,
		use_container_width=True,
		key=f"{key_prefix}_items_editor",
		column_config=col_cfg,
	)
	nt_c1, nt_c2 = ui.columns([2.6, 1.0])
	inv_notes = nt_c1.text_input("Fatura Notu (Opsiyonel)", key=f"{key_prefix}_notes")
	inv_disc_tl = float(
		nt_c2.number_input("Fatura İskontosu (₺)", min_value=0.0, step=10.0, key=f"{key_prefix}_disc") or 0.0
	)

	live_rows = ed_pi.to_dict("records")
	ed_state_live = ui.session_state.get(f"{key_prefix}_items_editor")
	detail_rows, sub_v, vat_v, tot_v_raw, cnt_v = _calc_live_invoice_details(
		live_rows,
		price_mode=pm_code,
		editor_state=ed_state_live,
		base_len=len(df_pi),
	)
	tot_v = round(max(0.0, tot_v_raw - inv_disc_tl), 2)
	m1, m2, m3, m4 = ui.columns(4)
	m1.metric("Geçerli Kalem", f"{cnt_v} ürün")
	m2.metric("Ara Toplam (KDV Hariç)", f"{sub_v:,.2f} ₺")
	m3.metric("Toplam KDV", f"{vat_v:,.2f} ₺")
	m4.metric("Fatura Genel Toplamı", f"{tot_v:,.2f} ₺")

	if detail_rows:
		ui.markdown("###### 📊 Kalem Bazlı Birim Maliyet & Fiyat Özeti (Program Hesaplaması)")
		df_preview = pd.DataFrame([{k: v for k, v in dr.items() if not k.startswith("_")} for dr in detail_rows])
		ui.dataframe(df_preview, hide_index=True, use_container_width=True)

	ab1, ab2 = ui.columns([1.1, 2.2], vertical_alignment="center")
	with ab1:
		if ui.button("➕ Yeni Ürün Satırı Ekle", key=f"{key_prefix}_btn_add_row", use_container_width=True):
			cur_draft = [dr["_save_item"] for dr in detail_rows]
			cur_draft.append({"item_name": "", "category": "Otomatik", "quantity": 1.0, "unit_type": "kg", "unit_price": 0.0, "line_total": 0.0, "vat_rate": 0.0, "expiry_date": "", "notes": ""})
			ui.session_state[f"{key_prefix}_items_draft"] = cur_draft
			ui.session_state.pop(f"{key_prefix}_items_editor", None)
			ui.rerun(scope="fragment" if in_dialog else "app")

	with ab2:
		btn_lbl_p = "💾 Fatura Değişikliklerini Güncelle" if editing_pid else "💾 Faturayı ve Ürün Kalemlerini Kaydet"
		if ui.button(btn_lbl_p, type="primary", use_container_width=True, key=f"{key_prefix}_btn_save_inv"):
			save_items = [dr["_save_item"] for dr in detail_rows]
			if not save_items:
				ui.warning("Lütfen tabloya en az 1 ürün satırı girin.")
			else:
				try:
					pid = upsert_purchase_invoice(
						connect_db_fn,
						purchase_id=editing_pid,
						invoice_date=inv_dt.isoformat(),
						invoice_name=inv_name,
						invoice_no=inv_no,
						supplier_name=inv_sup,
						category=inv_cat,
						items=save_items,
						payment_status=inv_st,
						discount_amount=inv_disc_tl,
						notes=inv_notes,
					)
					for _clr_s in ("items_draft", "items_editor", "name", "no", "sup", "notes", "disc", "st"):
						ui.session_state.pop(f"{key_prefix}_{_clr_s}", None)
					ui.session_state[sig_key] = None
					ui.session_state[prev_pm_key] = None
					ui.session_state["caf_inv_loaded_sig"] = None
					if not in_dialog:
						ui.session_state["caf_purch_scope_flt"] = "Tüm Faturalar"
					ui.session_state["caf_inv_toast"] = f"✅ '{inv_name or _format_tr_date(inv_dt.isoformat())}' faturası (#{pid}) ve {len(save_items)} ürün kalemi kaydedildi."
					if in_dialog:
						ui.close_dialog(all_dialogs=True)
					ui.rerun()
				except ValueError as exc:
					ui.warning(str(exc))

	if in_dialog and editing_pid:
		is_pending_inv = (editing_purchase or {}).get("payment_status") == "Vadeli / Bekliyor"
		if is_pending_inv:
			u1, u2, u3, u4 = ui.columns(4)
		else:
			u2, u3, u4 = ui.columns(3)
			u1 = None
		if u1 is not None:
			with u1:
				if ui.button("✅ Ödendi İşaretle", key=f"{key_prefix}_btn_mark_paid", type="primary", use_container_width=True):
					try:
						update_purchase_payment_status(connect_db_fn, editing_pid, "Ödendi")
						ui.session_state[sig_key] = None
						ui.session_state["caf_inv_loaded_sig"] = None
						ui.session_state["caf_inv_toast"] = f"✅ Fatura (#{editing_pid}) 'Ödendi' olarak işaretlendi."
						ui.close_dialog(all_dialogs=True)
						ui.rerun()
					except ValueError as exc:
						ui.warning(str(exc))
		with u2:
			ui.download_button(
				"📥 Faturayı Excel İndir (.xlsx)",
				data=lambda: build_purchase_invoice_template_excel(connect_db_fn, purchase_id=editing_pid),
				file_name=f"Fatura_{editing_pid}_{(inv_name or inv_no or 'Detay').replace('/', '-')}.xlsx",
				mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
				key=f"{key_prefix}_btn_dl_xlsx",
				use_container_width=True,
			)
		with u3:
			if ui.button("🗑️ Faturayı Sil", key=f"{key_prefix}_btn_del_inv", use_container_width=True):
				try:
					delete_purchase_by_id(connect_db_fn, editing_pid)
					ui.session_state[sig_key] = None
					ui.session_state["caf_inv_loaded_sig"] = None
					ui.session_state["caf_inv_toast"] = f"🗑️ Fatura (#{editing_pid}) ve bağlı kalemleri silindi."
					ui.close_dialog(all_dialogs=True)
					ui.rerun()
				except ValueError as exc:
					ui.warning(str(exc))
		with u4:
			if ui.button("✖ Kapat", key=f"{key_prefix}_btn_close_inv", use_container_width=True):
				ui.close_dialog(all_dialogs=True)


@ui.dialog("🧾 Fatura Detayı, Ürünler, Miktar & Birim Maliyet Düzenleyici", width="large")
def open_invoice_editor_dialog(ctx_api: dict[str, Any], purchase_id: int) -> None:
	"""Tablodan tıklanan faturanın içindeki ürün, miktar cinsi, tutar ve hesaplanan birim fiyatını görüntüleme/düzenleme penceresi."""
	target = get_purchase_by_id(ctx_api["connect_db"], int(purchase_id))
	if not target:
		ui.warning("Seçilen fatura bulunamadı.")
		if ui.button("Kapat", key="caf_dlg_inv_missing_close"):
			ui.close_dialog(all_dialogs=True)
		return
	it_cnt = len(target.get("items") or [])
	tot_tl = float(target.get("total_amount") or 0)
	st_lbl = target.get("payment_status") or "Ödendi"
	inv_nm_s = target.get("invoice_name") or _format_tr_date(target.get("invoice_date"))
	ui.caption(
		f"Fatura Adı: **{inv_nm_s}** (#{int(target['id'])}) · Tarih: {target.get('invoice_date') or '—'} · "
		f"Fiş/No: {target.get('invoice_no') or '—'} · Tedarikçi: {target.get('supplier_name') or '—'} · "
		f"Durum: {st_lbl} · Kayıtlı Kalem: {it_cnt} · Toplam Tutar: {tot_tl:,.2f} ₺"
	)
	_render_invoice_editor_body(ctx_api, editing_purchase=target, key_prefix="caf_dlg_i", in_dialog=True)


def _normalize_parsed_invoice_bundle(
	raw_invs: list[dict[str, Any]],
	*,
	source_label: str = "",
	default_date: str | None = None,
	default_supplier: str = "",
) -> list[dict[str, Any]]:
	"""Okunan ham fatura sözlüklerini tek biçimli, eksiksiz ve matematiksel tutarlı fatura başlıklarına dönüştürür."""
	fb_dt = _parse_flexible_date_iso(default_date) or date.today().isoformat()
	fb_sup = str(default_supplier or "").strip()
	normalized: list[dict[str, Any]] = []
	for raw in raw_invs:
		if not isinstance(raw, dict):
			continue
		dt_iso = _parse_flexible_date_iso(raw.get("invoice_date")) or fb_dt
		dt_tr = _format_tr_date(dt_iso)
		doc_type = str(raw.get("document_type") or "").strip()
		sup_s = str(raw.get("supplier_name") or "").strip() or fb_sup
		inv_no = str(raw.get("invoice_no") or "").strip()
		if inv_no and re.fullmatch(r"[.\-—_:]+", inv_no):
			inv_no = ""
		if sup_s and re.fullmatch(r"[.\-—_:]+", sup_s):
			sup_s = ""

		clean_items: list[dict[str, Any]] = []
		for it in (raw.get("items") or []):
			if not isinstance(it, dict):
				continue
			nm = str(it.get("item_name") or it.get("Malın Cinsi") or it.get("Ürün Adı") or "").strip()
			if not nm:
				continue
			q_v = max(0.0, parse_tr_number(it.get("quantity", it.get("Miktar")), 1.0, tr_thousands=False))
			u_s = _infer_unit_from_item_text(nm, explicit_unit=str(it.get("unit_type") or it.get("Birim") or ""), default_unit="kg")
			up_v = max(0.0, parse_tr_number(it.get("unit_price", it.get("Birim Fiyat (₺)")), 0.0, tr_thousands=True))
			vr_v = max(0.0, parse_tr_number(it.get("vat_rate", it.get("KDV (%)")), 0.0, tr_thousands=False))
			lt_raw = it.get("line_total", it.get("Tutar"))
			lt_v = parse_tr_number(lt_raw, -1.0, tr_thousands=True) if lt_raw not in (None, "") else -1.0
			if lt_v < 0 and q_v > 0 and up_v > 0:
				lt_v = round(q_v * up_v * (1.0 + vr_v / 100.0), 2)
			elif up_v <= 0 and lt_v > 0 and q_v > 0:
				up_v = round((lt_v / (1.0 + vr_v / 100.0)) / q_v, 2)
			cat_raw = str(it.get("category") or "").strip()
			cat_s = cat_raw if (cat_raw in PURCHASE_CATEGORIES and cat_raw != "Diğer") else infer_purchase_category(nm, fallback=cat_raw or "Diğer")
			canon_nm, n_q, n_u = infer_canonical_product_and_pack(nm, q_v, u_s)
			it_clean: dict[str, Any] = {
				"item_name": nm,
				"category": cat_s,
				"quantity": round(q_v, 3),
				"unit_type": u_s,
				"unit_price": round(up_v, 2),
				"vat_rate": round(vr_v, 1),
				"expiry_date": _parse_flexible_date_iso(it.get("expiry_date")),
				"notes": str(it.get("notes") or "").strip(),
				"canonical_name": canon_nm,
				"net_qty": n_q,
				"net_unit": n_u,
			}
			if lt_v >= 0:
				it_clean["line_total"] = round(lt_v, 2)
			clean_items.append(it_clean)

		if not clean_items:
			continue

		cat_w: dict[str, float] = {}
		tot_amt = 0.0
		for ci in clean_items:
			lt_c = _safe_float(ci.get("line_total"), ci["quantity"] * ci["unit_price"])
			tot_amt += max(0.0, lt_c)
			cat_w[ci["category"]] = cat_w.get(ci["category"], 0.0) + max(lt_c, 0.01)
		top_cat = str(raw.get("category") or "").strip()
		if top_cat not in PURCHASE_CATEGORIES or top_cat == "Diğer":
			top_cat = max(cat_w.items(), key=lambda kv: kv[1])[0] if cat_w else "Diğer"

		inv_nm = str(raw.get("invoice_name") or "").strip()
		if not inv_nm:
			if doc_type:
				inv_nm = f"{dt_tr} · {doc_type}"
			elif sup_s:
				inv_nm = f"{dt_tr} · {sup_s}"
			else:
				inv_nm = dt_tr

		normalized.append({
			"invoice_date": dt_iso,
			"invoice_name": inv_nm,
			"document_type": doc_type,
			"invoice_no": inv_no,
			"supplier_name": sup_s,
			"category": top_cat,
			"payment_status": "Vadeli / Bekliyor" if "vadeli" in _tr_fold(raw.get("payment_status")) else "Ödendi",
			"document_name": str(raw.get("document_name") or source_label or "").strip(),
			"source_label": source_label or str(raw.get("document_name") or "Fatura"),
			"total_preview": round(tot_amt, 2),
			"items": clean_items,
		})
	return normalized


def _parse_uploaded_invoice_sources(
	*,
	raw_text: str = "",
	uploaded_files: list[tuple[str, bytes]] | None = None,
	default_date: str | None = None,
	default_supplier: str = "",
	is_gemini_on: bool = False,
	api_key: str = "",
	model: str = "",
	strict_kvkk_pdf: bool = False,
	gemini_parse_fn: Callable[..., tuple[bool, dict[str, Any], str]] | None = None,
) -> tuple[list[dict[str, Any]], list[str]]:
	"""
	Yapıştırılan metin ile tekli/çoklu yüklenen PDF, görsel, Word, Excel, CSV veya TXT faturalarını okur.
	Dönüş: (ayrıştırılmış_faturalar_listesi, hata_veya_uyarı_mesajları)
	"""
	parsed_all: list[dict[str, Any]] = []
	errors: list[str] = []
	ai_parser = gemini_parse_fn

	def _run_gemini_on_input(fb: bytes | None, fn: str, txt_s: str, label: str) -> None:
		if not is_gemini_on:
			errors.append(
				f"**{label}**: Taranmış/görsel PDF veya serbest belge için **Ayarlar > Yapay Zekâ (Gemini API)** anahtarını "
				f"etkinleştirin ya da fatura metnini doğrudan yukarıdaki kutuya yapıştırın."
			)
			return
		if ai_parser is None:
			errors.append(f"**{label}**: Gemini ayrıştırıcı fonksiyonu yüklenemedi.")
			return
		ok_iv, iv_data, used_iv = ai_parser(
			api_key=api_key,
			model=model,
			file_bytes=fb,
			file_name=fn,
			raw_text=txt_s,
			strict_kvkk_pdf=strict_kvkk_pdf,
		)
		if ok_iv and isinstance(iv_data, dict):
			sub_invs = iv_data.get("invoices") if isinstance(iv_data.get("invoices"), list) else [iv_data]
			norm_invs = _normalize_parsed_invoice_bundle(
				sub_invs,
				source_label=f"{label} ({used_iv})",
				default_date=default_date,
				default_supplier=default_supplier,
			)
			if norm_invs:
				parsed_all.extend(norm_invs)
				return
		errors.append(f"**{label}**: {(iv_data or {}).get('error', 'Fatura kalemi ayrıştırılamadı.')}")

	txt_clean = str(raw_text or "").strip()
	if txt_clean:
		local_from_txt = parse_purchase_invoices_from_text(
			txt_clean,
			default_date=default_date,
			default_supplier=default_supplier,
			file_name="Metin Girişi",
		)
		if local_from_txt:
			parsed_all.extend(
				_normalize_parsed_invoice_bundle(
					local_from_txt,
					source_label="Yapıştırılan Metin",
					default_date=default_date,
					default_supplier=default_supplier,
				)
			)
		else:
			_run_gemini_on_input(None, "", txt_clean, "Yapıştırılan Metin")

	for f_name, f_bytes in (uploaded_files or []):
		if not f_bytes:
			continue
		low = str(f_name or "").lower()
		if low.endswith((".xlsx", ".xls", ".csv")):
			xl_invs = parse_purchase_invoices_from_excel_or_csv(f_bytes, f_name, group_mode="date")
			if not xl_invs and low.endswith(".csv"):
				for enc in ("utf-8-sig", "utf-8", "cp1254", "latin-1"):
					try:
						xl_invs = parse_purchase_invoices_from_text(
							f_bytes.decode(enc),
							default_date=default_date,
							default_supplier=default_supplier,
							file_name=f_name,
						)
						break
					except Exception:
						continue
			norm_xl = _normalize_parsed_invoice_bundle(
				xl_invs,
				source_label=f_name,
				default_date=default_date,
				default_supplier=default_supplier,
			)
			if norm_xl:
				parsed_all.extend(norm_xl)
			else:
				errors.append(f"**{f_name}**: Tablo veya ürün kalemi bulunamadı.")
		elif low.endswith((".txt", ".md")):
			decoded = ""
			for enc in ("utf-8-sig", "utf-8", "cp1254", "latin-1"):
				try:
					decoded = f_bytes.decode(enc)
					break
				except Exception:
					continue
			local_f = parse_purchase_invoices_from_text(
				decoded,
				default_date=default_date,
				default_supplier=default_supplier,
				file_name=f_name,
			)
			if local_f:
				parsed_all.extend(
					_normalize_parsed_invoice_bundle(
						local_f,
						source_label=f_name,
						default_date=default_date,
						default_supplier=default_supplier,
					)
				)
			else:
				_run_gemini_on_input(None, f_name, decoded, f_name)
		elif low.endswith(".docx"):
			doc_text = ""
			try:
				import docx as _docx
				d = _docx.Document(io.BytesIO(f_bytes))
				chunks = [p.text.strip() for p in d.paragraphs if p.text.strip()]
				for tbl in d.tables:
					for row in tbl.rows:
						chunks.append(" | ".join(c.text.strip() for c in row.cells))
				doc_text = "\n".join(chunks)
			except Exception as exc:
				errors.append(f"**{f_name}**: Word dosyası açılamadı ({exc}).")
				continue
			local_d = parse_purchase_invoices_from_text(
				doc_text,
				default_date=default_date,
				default_supplier=default_supplier,
				file_name=f_name,
			)
			if local_d:
				parsed_all.extend(
					_normalize_parsed_invoice_bundle(
						local_d,
						source_label=f_name,
						default_date=default_date,
						default_supplier=default_supplier,
					)
				)
			else:
				_run_gemini_on_input(None, f_name, doc_text, f_name)
		elif low.endswith(".pdf"):
			pdf_txt = ""
			try:
				import pymupdf
				with pymupdf.open(stream=f_bytes, filetype="pdf") as pdf_doc:
					pdf_txt = "\n".join((pg.get_text("text") or "").strip() for pg in pdf_doc).strip()
			except Exception:
				pdf_txt = ""
			local_pdf = []
			if len(re.sub(r"\s+", "", pdf_txt)) >= 40:
				local_pdf = parse_purchase_invoices_from_text(
					pdf_txt,
					default_date=default_date,
					default_supplier=default_supplier,
					file_name=f_name,
				)
			if local_pdf:
				parsed_all.extend(
					_normalize_parsed_invoice_bundle(
						local_pdf,
						source_label=f_name,
						default_date=default_date,
						default_supplier=default_supplier,
					)
				)
			else:
				_run_gemini_on_input(f_bytes, f_name, "", f_name)
		else:
			_run_gemini_on_input(f_bytes, f_name, "", f_name)

	return parsed_all, errors


def _load_invoice_draft_into_manual_form(p_rec: dict[str, Any], toast_msg: str) -> None:
	"""Tek bir okunan veya şablondan aktarılan faturayı 'Yeni Manuel Fatura' formuna yükleyip o sekmeye geçer."""
	ui.session_state["caf_inv_loaded_sig"] = "new"
	ui.session_state["caf_inv_prev_price_mode"] = None
	ui.session_state.pop("caf_inv_items_editor", None)
	try:
		dt_obj = date.fromisoformat(str(p_rec.get("invoice_date") or "")[:10])
	except Exception:
		dt_obj = date.today()
	dt_tr = _format_tr_date(dt_obj.isoformat())
	ui.session_state["caf_inv_date"] = dt_obj
	ui.session_state["caf_inv_last_auto_inv_name"] = dt_tr
	ui.session_state["caf_inv_name"] = str(p_rec.get("invoice_name") or dt_tr)
	ui.session_state["caf_inv_no"] = str(p_rec.get("invoice_no") or "")
	ui.session_state["caf_inv_sup"] = str(p_rec.get("supplier_name") or "")
	if p_rec.get("category") in PURCHASE_CATEGORIES:
		ui.session_state["caf_inv_cat"] = p_rec["category"]
	else:
		ui.session_state["caf_inv_cat"] = "Otomatik"
	ui.session_state["caf_inv_st"] = p_rec.get("payment_status") if p_rec.get("payment_status") in ("Ödendi", "Vadeli / Bekliyor") else "Ödendi"
	ui.session_state["caf_inv_notes"] = str(p_rec.get("notes") or "")
	ui.session_state["caf_inv_items_draft"] = [dict(it) for it in (p_rec.get("items") or [])]
	ui.session_state["caf_inv_toast"] = toast_msg
	ui.session_state["_force_tab_label"] = "✍️ Yeni Manuel Fatura"


def _render_purchase_statistics_section(
	connect_db_fn: Callable[[], sqlite3.Connection],
	sel_ym: str,
	school_meta: dict[str, str] | None = None,
) -> None:
	"""Fatura ve kalem istatistiklerini tek pencerede sunar; kullanıcı tümünü veya ay ay seçip görmek istediği istatistiği kutucuktan seçer."""
	ui.markdown("---")
	with ui.container(border=True):
		ui.markdown("#### 📊 Fatura & Tüketim İstatistikleri (Tek Pencere · Ay Ay veya Tüm Dönem)")
		ui.caption("Dönem kutucuğundan **Tüm Faturalar** veya istediğiniz **Ay**'ı, istatistik kutucuğundan görmek istediğiniz **tek istatistiği** seçin.")

		db_months = get_purchase_available_months(connect_db_fn)
		if sel_ym and re.match(r"^\d{4}-\d{2}$", sel_ym) and sel_ym not in db_months:
			db_months = sorted([*db_months, sel_ym], reverse=True)
		scope_options = ["Tüm Faturalar (Genel Toplam)"] + [f"{ym} — {_fmt_ym(ym)}" for ym in db_months] + ["Özel Tarih Aralığı"]

		sc1, sc2, sc3, sc4 = ui.columns([1.15, 1.45, 0.95, 1.05])
		stat_scope = sc1.selectbox("Analiz Dönemi (Tümü / Ay Ay)", scope_options, key="caf_stat_scope")
		selected_stat_view = sc2.selectbox("Görmek İstediğiniz İstatistik", PURCHASE_STAT_VIEWS, key="caf_stat_view_pick")
		stat_cat = sc3.selectbox("Kategori", ["Tümü"] + PURCHASE_CATEGORIES, key="caf_stat_cat")
		stat_q = sc4.text_input("Ürün / Tedarikçi Ara", key="caf_stat_q")

		sd_arg: str | None = None
		ed_arg: str | None = None
		ym_arg = "Tümü"
		m_ym_pick = re.match(r"^(\d{4}-\d{2})\b", str(stat_scope or "").strip())
		if m_ym_pick:
			ym_arg = m_ym_pick.group(1)
		elif "Seçili Ay" in str(stat_scope or ""):
			ym_arg = sel_ym
		elif stat_scope == "Özel Tarih Aralığı":
			dc1, dc2 = ui.columns(2)
			sd_d = dc1.date_input("Başlangıç Tarihi", value=date.today().replace(day=1), key="caf_stat_sd")
			ed_d = dc2.date_input("Bitiş Tarihi", value=date.today(), key="caf_stat_ed")
			sd_arg = sd_d.isoformat()
			ed_arg = ed_d.isoformat()

		sel_prod_name = str(ui.session_state.get("caf_stat_prod_pick") or "")
		analytics = compute_purchase_analytics(
			connect_db_fn,
			year_month=ym_arg,
			start_date=sd_arg,
			end_date=ed_arg,
			category=stat_cat,
			query_text=stat_q,
			product_name=sel_prod_name,
		)
		sm = analytics["summary"]
		if sm["invoice_count"] == 0:
			ui.info("Seçilen analiz döneminde henüz fatura verisi bulunmuyor.")
			return

		sk1, sk2, sk3, sk4, sk5 = ui.columns(5)
		sk1.metric("Fatura Sayısı", f"{sm['invoice_count']}", delta=f"{sm.get('active_months', 1)} aktif ay")
		sk2.metric("Toplam Kalem", f"{sm['item_row_count']}", delta=f"{sm.get('distinct_canonical', sm['distinct_products'])} ana kalem")
		sk3.metric("Farklı Ürün Çeşidi", f"{sm['distinct_products']}")
		sk4.metric("Toplam Harcama", f"{sm['total_spend_tl']:,.2f} ₺")
		sk5.metric("Ortalama Fatura", f"{sm['avg_invoice_tl']:,.2f} ₺")

		ct_map = sm.get("category_totals") or {}
		tot_sp_safe = max(1.0, float(sm.get("total_spend_tl") or 0.0))
		if ct_map:
			cg1, cg2, cg3, cg4 = ui.columns(4)
			veg_v = float(ct_map.get("Sebze & Meyve", 0.0))
			meat_v = float(ct_map.get("Et / Tavuk / Balık", 0.0))
			dairy_v = float(ct_map.get("Süt & Kahvaltılık", 0.0))
			dry_oil_v = float(ct_map.get("Bakliyat & Kuru Gıda", 0.0)) + float(ct_map.get("Yağ & Baharat", 0.0))
			cg1.metric("🥦 Sebze & Meyve", f"{veg_v:,.2f} ₺", delta=f"Pay: %{(veg_v / tot_sp_safe) * 100:.1f}")
			cg2.metric("🥩 Et / Tavuk / Balık", f"{meat_v:,.2f} ₺", delta=f"Pay: %{(meat_v / tot_sp_safe) * 100:.1f}")
			cg3.metric("🥛 Süt & Kahvaltılık", f"{dairy_v:,.2f} ₺", delta=f"Pay: %{(dairy_v / tot_sp_safe) * 100:.1f}")
			cg4.metric("🌾 Bakliyat & Yağ/Baharat", f"{dry_oil_v:,.2f} ₺", delta=f"Pay: %{(dry_oil_v / tot_sp_safe) * 100:.1f}")

		ui.caption(
			f"🏆 **En Yüksek Harcamalı Ürün:** `{sm['top_product_name']}` ({sm['top_product_spend']:,.2f} ₺)  ·  "
			f"🏪 **En Çok Çalışılan Tedarikçi:** `{sm['top_supplier_name']}` ({sm['top_supplier_spend']:,.2f} ₺)"
		)
		ui.markdown("---")
		ui.markdown(f"##### {selected_stat_view}")

		if selected_stat_view == PURCHASE_STAT_VIEWS[0]:
			if analytics["product_summary"]:
				ui.dataframe(pd.DataFrame(analytics["product_summary"]), hide_index=True, use_container_width=True)
				top_prod_chart = {f"{r['Ürün Adı']} ({r['Birim']})": r["Toplam Harcama (₺)"] for r in analytics["product_summary"][:10]}
				if top_prod_chart:
					ui.bar_chart(top_prod_chart, height=220, color="#0f766e")
			else:
				ui.info("Bu filtrede ürün özeti bulunamadı.")

		elif selected_stat_view == PURCHASE_STAT_VIEWS[1]:
			if analytics["category_summary"]:
				cs1, cs2 = ui.columns([1.3, 1.0], vertical_alignment="center")
				with cs1:
					ui.dataframe(pd.DataFrame(analytics["category_summary"]), hide_index=True, use_container_width=True)
				with cs2:
					cat_chart = {r["Kategori"]: r["Toplam Harcama (₺)"] for r in analytics["category_summary"]}
					if cat_chart:
						ui.bar_chart(cat_chart, height=220, color="#ea580c")
				if analytics.get("month_category_matrix"):
					ui.caption("📅 **Ay × Gıda Grubu Harcama Dağılımı**")
					ui.dataframe(pd.DataFrame(analytics["month_category_matrix"]), hide_index=True, use_container_width=True)
			else:
				ui.info("Kategori dağılımı verisi yok.")

		elif selected_stat_view == PURCHASE_STAT_VIEWS[2]:
			if analytics["supplier_summary"]:
				ss1, ss2 = ui.columns([1.3, 1.0], vertical_alignment="center")
				with ss1:
					ui.dataframe(pd.DataFrame(analytics["supplier_summary"]), hide_index=True, use_container_width=True)
				with ss2:
					sup_chart = {r["Tedarikçi / Firma"]: r["Toplam Harcama (₺)"] for r in analytics["supplier_summary"][:8]}
					if sup_chart:
						ui.bar_chart(sup_chart, height=220, color="#2563eb")
			else:
				ui.info("Tedarikçi verisi yok.")

		elif selected_stat_view == PURCHASE_STAT_VIEWS[3]:
			if analytics["monthly_trend"]:
				ms1, ms2 = ui.columns([1.3, 1.0], vertical_alignment="center")
				with ms1:
					ui.dataframe(pd.DataFrame(analytics["monthly_trend"]), hide_index=True, use_container_width=True)
				with ms2:
					mon_chart = {r["Dönem"]: r["Toplam Harcama (₺)"] for r in analytics["monthly_trend"]}
					if mon_chart:
						ui.bar_chart(mon_chart, height=220, color="#7c3aed")
			else:
				ui.info("Aylık trend verisi bulunamadı.")

		elif selected_stat_view == PURCHASE_STAT_VIEWS[4]:
			if analytics["price_changes"]:
				ui.dataframe(
					pd.DataFrame([
						{**c, "Değişim (%)": f"{'+' if c['Değişim (%)'] > 0 else ''}{c['Değişim (%)']}%"}
						for c in analytics["price_changes"]
					]),
					hide_index=True,
					use_container_width=True,
				)
			else:
				ui.caption("Birim fiyat değişimi hesaplamak için aynı ürün adına ait en az 2 fatura girişi gerekir.")

		elif selected_stat_view == PURCHASE_STAT_VIEWS[5]:
			if analytics["product_options"]:
				picked_p = ui.selectbox("Alım ve Fiyat Geçmişi İncelenecek Ürün", analytics["product_options"], key="caf_stat_prod_pick")
				if picked_p != analytics["selected_product"]:
					analytics = compute_purchase_analytics(
						connect_db_fn,
						year_month=ym_arg,
						start_date=sd_arg,
						end_date=ed_arg,
						category=stat_cat,
						query_text=stat_q,
						product_name=picked_p,
					)
				hist_rows = analytics["product_history"]
				if hist_rows:
					ui.dataframe(pd.DataFrame(hist_rows), hide_index=True, use_container_width=True)
					hist_chart = {f"{r['Tarih']} ({r['Fatura Adı']})": r["Birim Fiyat (₺)"] for r in hist_rows}
					ui.bar_chart(hist_chart, height=200, color="#ca8a04")
			else:
				ui.info("İncelenecek ürün geçmişi bulunamadı.")

		elif len(PURCHASE_STAT_VIEWS) > 6 and selected_stat_view == PURCHASE_STAT_VIEWS[6]:
			if analytics.get("canonical_summary"):
				cm_opt = ui.radio(
					"Gruplama Düzeyi",
					["Ana Gıda / İhale Grubu (Kırmızı Et, Sıvı Yağ, Pirinç, Yoğurt vb.)", "Tekil Ürün Adına Göre"],
					horizontal=True,
					key="caf_stat_canon_mode",
				)
				use_c = "Ana Gıda" in str(cm_opt or "")
				rows_avg = analytics["canonical_summary"] if use_c else analytics["product_summary"]
				ui.caption(
					f"📌 Geçmiş **{sm.get('active_months', 1)} aktif ay** verisi esas alınarak net birim "
					f"cinsinden **Aylık ve Haftalık Ortalama Tüketim** hesaplanmıştır."
				)
				ui.dataframe(pd.DataFrame(rows_avg), hide_index=True, use_container_width=True)
				top_m_chart = {
					f"{r.get('Ana Gıda / İhale Kalemi') or r.get('Ürün Adı')} ({r.get('Net Birim') or r.get('Birim')})": r.get("Aylık Ort. Harcama (₺)", r.get("Toplam Harcama (₺)", 0.0))
					for r in rows_avg[:10]
				}
				if top_m_chart:
					ui.bar_chart(top_m_chart, height=220, color="#0d9488")
			else:
				ui.info("Aylık ortalama kullanım hesaplanacak veri bulunamadı.")

		elif len(PURCHASE_STAT_VIEWS) > 7 and selected_stat_view == PURCHASE_STAT_VIEWS[7]:
			if analytics.get("canonical_summary"):
				tp1, tp2, tp3, tp4 = ui.columns([1.3, 1.0, 1.0, 1.1])
				t_per_lbl = tp1.selectbox(
					"Sipariş / İhale Dönemi",
					["12 Aylık (Tam Yıl İhale)", "9 Aylık (Eğitim Öğretim Yılı)", "1 Aylık Sipariş Planı", "1 Haftalık Sipariş Planı"],
					key="caf_tender_period",
				)
				t_margin = tp2.number_input("Miktar Güvenlik Payı (%)", min_value=0.0, max_value=100.0, step=5.0, value=10.0, key="caf_tender_margin")
				t_inf = tp3.number_input("Tahmini Fiyat Artışı (%)", min_value=0.0, max_value=200.0, step=5.0, value=0.0, key="caf_tender_inf")
				t_cat = tp4.selectbox("İhale Grup Filtresi", ["Tümü"] + PURCHASE_CATEGORIES, key="caf_tender_cat")

				if "9 Aylık" in t_per_lbl:
					pm_f = 9.0
				elif "1 Aylık" in t_per_lbl:
					pm_f = 1.0
				elif "1 Haftalık" in t_per_lbl:
					pm_f = 0.25
				else:
					pm_f = 12.0

				plan_res = build_procurement_and_tender_plan(
					analytics,
					period_months=pm_f,
					qty_margin_pct=float(t_margin or 0.0),
					price_inflation_pct=float(t_inf or 0.0),
					category_filter=t_cat,
					use_canonical=True,
				)
				psm = plan_res["summary"]
				tm1, tm2, tm3 = ui.columns(3)
				tm1.metric("Planlanan Gıda Kalemi", f"{psm['item_count']} kalem")
				tm2.metric("Dönem Toplam Tahmini Maliyet", f"{psm['total_budget_tl']:,.2f} ₺", delta=f"+%{psm['qty_margin_pct']:g} miktar paylı")
				tm3.metric("Baz Alınan Geçmiş Veri", f"{psm['active_months']} aktif ay")
				if plan_res["headline_lines"]:
					with ui.expander("📝 Özet İhale & Sipariş İhtiyaç Özeti (İlk 8 Temel Gıda Kalemi)", expanded=True):
						for hl in plan_res["headline_lines"]:
							ui.markdown(f"- {hl}")
				if plan_res["rows"]:
					ui.dataframe(pd.DataFrame(plan_res["rows"]), hide_index=True, use_container_width=True)
					td1, td2 = ui.columns(2)
					with td1:
						ui.download_button(
							"📥 Sipariş & Yıllık İhale Cetveli İndir (.xlsx)",
							data=lambda pr_snap=plan_res, lbl_snap=t_per_lbl: build_tender_and_order_plan_excel(pr_snap, lbl_snap, school_meta=school_meta),
							file_name=f"Yemekhane_Ihale_Siparis_Cetveli_{ym_arg if ym_arg != 'Tümü' else sel_ym}.xlsx",
							mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
							key="caf_dl_tender_xlsx",
							use_container_width=True,
						)
					with td2:
						ui.download_button(
							"📝 Resmi İhale Miktar & Maliyet Özeti İndir (.docx)",
							data=lambda pr_snap=plan_res, lbl_snap=t_per_lbl: build_tender_summary_docx(pr_snap, lbl_snap, school_meta=school_meta),
							file_name=f"Yemekhane_Ihale_Ozeti_{ym_arg if ym_arg != 'Tümü' else sel_ym}.docx",
							mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
							key="caf_dl_tender_docx",
							use_container_width=True,
						)

		ui.download_button(
			"📥 Seçili Dönem Fatura & Ürün İstatistiklerini İndir (.xlsx)",
			data=lambda an_snap=analytics, sc_snap=stat_scope: build_purchase_analytics_excel(an_snap, sc_snap),
			file_name=f"Yemekhane_Fatura_Istatistikleri_{ym_arg if ym_arg != 'Tümü' else 'Tumu'}.xlsx",
			mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
			key="caf_dl_purch_analytics_xlsx",
		)


def _render_tab_purchases_and_expenses(ctx_api: dict[str, Any], sel_ym: str, app_cfg: dict[str, str]) -> None:
	connect_db_fn = ctx_api["connect_db"]

	hdr_c, btn_add_c, btn_list_c = ui.columns([2.4, 0.95, 1.25], vertical_alignment="center")
	with hdr_c:
		ui.markdown("### 🚚 Gelen Ürünler, Fatura Kayıtları, Birim Maliyet & Gider Takibi")
	with btn_add_c:
		if ui.button("➕ Fatura Ekle", key="caf_btn_open_add_inv_dlg", type="primary", use_container_width=True):
			open_add_invoice_dialog(ctx_api, sel_ym, app_cfg)
	with btn_list_c:
		if ui.button("🧾 Kayıtlı Faturaları Göster", key="caf_btn_open_saved_invs_dlg", use_container_width=True):
			open_saved_invoices_dialog(ctx_api, sel_ym, app_cfg)

	if ui.session_state.get("caf_inv_toast"):
		ui.success(ui.session_state.pop("caf_inv_toast"))

	stats = get_expense_summary_stats(connect_db_fn, sel_ym)

	k1, k2, k3, k4, k5 = ui.columns(5)
	k1.metric(f"{_fmt_ym(sel_ym)} Gideri", f"{stats['month_total']:,.2f} ₺", delta=f"{stats['month_invoice_count']} fatura")
	k2.metric("Vadeli / Bekleyen Borç", f"{stats['month_pending_total']:,.2f} ₺", delta=f"{stats['month_pending_count']} vadeli" if stats["month_pending_count"] else "Borç Yok")
	k3.metric(f"{sel_ym[:4]} Yılı Toplam Gider", f"{stats['year_total']:,.2f} ₺")
	k4.metric("Genel Toplam Gider", f"{stats['all_time_total']:,.2f} ₺")
	top_cat = max(stats["by_category"].items(), key=lambda x: x[1])[0] if stats["by_category"] else "—"
	k5.metric("En Yüksek Gider Kalemi", top_cat)

	# SKT Yaklaşan / Tarihi Geçen Gıda Uyarı Bandı
	expiring = get_expiring_purchase_items(connect_db_fn, within_days=30, include_expired=True)
	if expiring:
		with ui.expander(f"⏳ SKT Takip Uyarısı: {len(expiring)} Gelen Mutfak Ürününde Son Kullanma Tarihi Yaklaşıyor/Geçmiş", expanded=True):
			df_skt = pd.DataFrame([
				{
					"Durum": e["urgency"],
					"SKT": e["expiry_date"],
					"Kalan Gün": e["days_left"],
					"Ürün Adı": e["item_name"],
					"Miktar": f"{e['quantity']} {e['unit_type']}",
					"Tedarikçi": e.get("supplier_name") or "—",
					"Fatura Tarihi": e["invoice_date"],
				}
				for e in expiring
			])
			ui.dataframe(df_skt, hide_index=True, use_container_width=True)

	# Tek Pencerede Kutucuktan Seçilebilir İstatistik Paneli
	_render_purchase_statistics_section(connect_db_fn, sel_ym, school_meta=app_cfg)

	# Menüye Göre Hafta Hafta Satın Alma / Malzeme İhtiyaç Listesi
	ui.markdown("---")
	with ui.expander("🧺 Planlı Menüye Göre Hafta Hafta Malzeme İhtiyaç & Sipariş Hesaplayıcı", expanded=False):
		_render_menu_shopping_calculator_section(
			connect_db_fn,
			sel_ym,
			app_cfg=app_cfg,
			save_cfg_fn=ctx_api.get("save_app_settings"),
			clear_caches_fn=ctx_api.get("clear_all_data_caches"),
			key_prefix="caf_purch_shop",
		)


@ui.dialog("➕ Fatura Ekle", width="large")
def open_add_invoice_dialog(ctx_api: dict[str, Any], sel_ym: str, app_cfg: dict[str, str]) -> None:
	connect_db_fn = ctx_api["connect_db"]
	is_on, api_key, model = ctx_api["_get_active_gemini_config"]()
	ui.caption("💡 Yeni manuel fatura girebilir, Excel/CSV şablonu yükleyebilir veya fiş/fatura okuyucu ile otomatik aktarabilirsiniz.")

	# Yeni Fatura Girişi (Manuel / Excel Şablonu / Akıllı Metin & Çoklu Belge Okuyucu)
	inv_entry_tabs = [
		"✍️ Yeni Manuel Fatura",
		"📤 Excel / CSV Şablonundan Yükle",
		"📄 Fiş / Fatura Okuyucu (Metin, PDF, Görsel)",
	]
	t_inv_handles = ui.tabs(inv_entry_tabs)

	with t_inv_handles[0]:
		with ui.container(border=True):
			ui.markdown("##### ➕ Yeni Gelen Ürün / Fatura Girişi")
			ui.caption("💡 İster **Birim Fiyat** ister **Toplam Tutar** girin; KDV dahil **Birim Maliyet** kalem bazında otomatik hesaplanır. Kayıtlı bir faturayı düzenlemek için aşağıdaki fatura başlıklarından düzenleye basın.")
			_render_invoice_editor_body(ctx_api, editing_purchase=None, key_prefix="caf_inv", in_dialog=False)

	with t_inv_handles[1]:
		with ui.container(border=True):
			ui.markdown("##### 📤 Resmi 3 Sekmeli Excel / CSV Fatura Şablonu İle Giriş")
			xc1, xc2 = ui.columns([1.25, 1.75], vertical_alignment="center")
			with xc1:
				ui.download_button(
					"📥 Resmi Fatura Excel Şablonu İndir (.xlsx)",
					data=lambda: build_purchase_invoice_template_excel(connect_db_fn, year_month=sel_ym, school_meta=app_cfg),
					file_name=f"Yemekhane_Fatura_Sablonu_{sel_ym}.xlsx",
					mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
					key="caf_dl_inv_tmpl_xlsx",
					use_container_width=True,
				)
			with xc2:
				ui.caption(
					"Kurum antetli şablonda **Fatura_Giris_Sablonu** (formüllü Satır Toplamı ve Birim Maliyet), "
					"**Urun_Birim_Maliyet_Referans** ve **Fatura_Ozeti_ve_Analiz** sekmeleri bulunur. "
					"Doldurduğunuz `.xlsx` veya `.csv` dosyasını aşağıdan yükleyin:"
				)
			up_inv_xl = ui.file_uploader(
				"Doldurulmuş Fatura Excel (.xlsx) veya CSV (.csv) Dosyası (Sekme adı = Fatura Adı/Tarihi)",
				type=["xlsx", "csv"],
				key="caf_inv_excel_up",
			)
			xl_grp_lbl = ui.radio(
				"Aynı Tarihteki Fişleri Gruplama",
				["Tarih / Sekme Adına Göre Tek Fatura (Örn: 16.11.2026)", "Tarih + Fiş No Bazlı Ayır (Örn: 16.11.2026 · Fiş-001)"],
				horizontal=True,
				key="caf_xl_group_mode",
			)
			xl_grp_mode = "receipt" if "Fiş No" in str(xl_grp_lbl or "") else "date"
			if up_inv_xl is not None:
				parsed_xl_invs = parse_purchase_invoices_from_excel_or_csv(
					up_inv_xl.getvalue(),
					up_inv_xl.name,
					group_mode=xl_grp_mode,
				)
				if not parsed_xl_invs:
					ui.warning("Dosyada fatura kalemi bulunamadı. Tabloda en azından 'Malın Cinsi' / 'Ürün Adı' ile 'Miktar' veya 'Birim Fiyatı / Tutar' sütunları yer almalıdır.")
				else:
					prev_rows: list[dict[str, Any]] = []
					for p_inv in parsed_xl_invs:
						for it in p_inv.get("items") or []:
							q_v = max(0.0, _safe_float(it.get("quantity"), 0.0))
							up_v = max(0.0, _safe_float(it.get("unit_price"), 0.0))
							vr_v = max(0.0, _safe_float(it.get("vat_rate"), 0.0))
							lt_raw = it.get("line_total")
							tot_v = max(0.0, _safe_float(lt_raw, -1.0)) if lt_raw is not None else -1.0
							if tot_v < 0:
								tot_v = round(q_v * up_v * (1.0 + vr_v / 100.0), 2)
							if up_v <= 0 and tot_v > 0 and q_v > 0:
								up_v = round((tot_v / (1.0 + vr_v / 100.0)) / q_v, 2)
							uc_v = round((tot_v / q_v) if q_v > 0 else 0.0, 2)
							prev_rows.append({
								"Fatura Adı": p_inv.get("invoice_name") or _format_tr_date(p_inv["invoice_date"]),
								"Fatura Tarihi": p_inv["invoice_date"],
								"Fiş / No": p_inv.get("invoice_no") or "—",
								"Kategori (Oto.)": it.get("category") or "Diğer",
								"Malın Cinsi": it.get("item_name") or "",
								"Miktar": q_v,
								"Birim": it.get("unit_type") or "kg",
								"Birim Fiyatı (₺)": up_v,
								"Bizden Alınan Tutar (₺)": tot_v,
								"Hesaplanan Birim Maliyet (₺)": uc_v,
								"Net Ölçü": f"{_safe_float(it.get('net_qty'), q_v):g} {it.get('net_unit') or it.get('unit_type') or 'kg'}",
							})
					tot_xl_sum = round(sum(float(r["Bizden Alınan Tutar (₺)"] or 0.0) for r in prev_rows), 2)
					ui.success(f"📄 **{len(parsed_xl_invs)} fatura**, toplam **{len(prev_rows)} ürün kalemi** algılandı · Genel Toplam: **{tot_xl_sum:,.2f} ₺**.")
					if prev_rows:
						ui.dataframe(pd.DataFrame(prev_rows), hide_index=True, use_container_width=True)
					xb_cols = ui.columns(2 if len(parsed_xl_invs) == 1 else 1)
					with xb_cols[0]:
						if ui.button(
							f"✅ Onayla ve Faturalara Kaydet ({len(parsed_xl_invs)} Fatura)",
							type="primary",
							use_container_width=True,
							key="caf_btn_save_xl_invs",
						):
							saved_pids: list[int] = []
							for p_inv in parsed_xl_invs:
								its_p = [it for it in (p_inv.get("items") or []) if str(it.get("item_name") or "").strip()]
								if not its_p:
									continue
								pid_xl = upsert_purchase_invoice(
									connect_db_fn,
									invoice_date=p_inv["invoice_date"],
									invoice_name=p_inv.get("invoice_name") or "",
									invoice_no=p_inv.get("invoice_no") or "",
									supplier_name=p_inv.get("supplier_name") or "",
									category=p_inv.get("category") or "Diğer",
									items=its_p,
									payment_status=p_inv.get("payment_status") or "Ödendi",
								)
								saved_pids.append(pid_xl)
							ui.session_state["caf_inv_loaded_sig"] = None
							ui.session_state["caf_inv_toast"] = f"✅ Excel/CSV'den {len(saved_pids)} fatura ({len(prev_rows)} kalem · {tot_xl_sum:,.2f} ₺) kaydedildi."
							ui.rerun()
					if len(parsed_xl_invs) == 1:
						with xb_cols[1]:
							if ui.button(
								"📋 Faturayı Manuel Forma Aktar",
								type="secondary",
								use_container_width=True,
								key="caf_btn_fill_form_from_xl",
							):
								_load_invoice_draft_into_manual_form(
									parsed_xl_invs[0],
									"✅ Fatura satırları 'Yeni Manuel Fatura' sekmesine aktarıldı; kontrol edip kaydedebilirsiniz.",
								)
								ui.rerun()

	with t_inv_handles[2]:
		with ui.container(border=True):
			ui.markdown("##### 📄 Fiş / Fatura Metin & Çoklu Belge Okuyucu")
			ui.caption(
				"📌 `Belge Türü: Sipariş Fişi / Tarih: 11.09.2026 / Miktar | Malın Cinsi | Fiyat | Tutar` biçimindeki metinleri "
				"(API anahtarı gerekmeden) veya el yazısı/tarama **PDF, Fotoğraf, Word, Excel, TXT** dosyalarını aynı anda yükleyip "
				"ayrı başlıklar hâlinde önizleyip tek tuşla kaydedebilirsiniz."
			)
			up_inv_multi = ui.file_uploader(
				"Fatura / Sipariş Fişi Dosyaları (Çoklu PDF, Fotoğraf, Excel, Word, TXT Seçebilirsiniz)",
				type=["pdf", "png", "jpg", "jpeg", "webp", "txt", "md", "csv", "xlsx", "docx"],
				accept_multiple_files=True,
				key="caf_ai_inv_files",
			)
			txt_inv = ui.text_area(
				"Veya Fatura / Sipariş Fişi Metnini Yapıştırın (Tekli veya Birden Fazla Fatura)",
				height=190,
				placeholder="Belge Türü: Sipariş Fişi\nTarih: 11.09.2026\n\nMiktar | Malın Cinsi | Fiyat | Tutar\n1 | Zerdeçal | 280 | 280\n8 | Ayçiçek Yağı (Teneke) | 560 | 4.480",
				key="caf_ai_inv_txt",
			)
			fb1, fb2 = ui.columns(2)
			def_parse_dt = fb1.date_input("Belgede Tarih Yoksa Varsayılan Tarih", value=date.today(), key="caf_ai_def_date")
			def_parse_sup = fb2.text_input("Varsayılan Tedarikçi (Opsiyonel)", placeholder="Örn: Özkan Gıda / Hal", key="caf_ai_def_sup")

			if ui.button("✨ Faturayı / Dosyaları Oku ve Önizle", type="primary", use_container_width=True, key="caf_btn_ai_parse_inv"):
				file_pairs: list[tuple[str, bytes]] = []
				for uf in (up_inv_multi or []):
					if uf is not None:
						try:
							file_pairs.append((uf.name, uf.getvalue()))
						except Exception:
							pass
				if not str(txt_inv or "").strip() and not file_pairs:
					ui.warning("Lütfen okumak için fatura metni yapıştırın veya en az bir dosya seçin.")
				else:
					strict_pdf = str(app_cfg.get("gemini_strict_kvkk_pdf", "0")).strip() == "1"
					with ui.spinner("Faturalar, ürün satırları, miktarlar ve Türkçe tutarlar ayrıştırılıyor..."):
						new_parsed, parse_errs = _parse_uploaded_invoice_sources(
							raw_text=txt_inv,
							uploaded_files=file_pairs,
							default_date=def_parse_dt.isoformat() if isinstance(def_parse_dt, date) else None,
							default_supplier=def_parse_sup,
							is_gemini_on=is_on,
							api_key=api_key,
							model=model,
							strict_kvkk_pdf=strict_pdf,
							gemini_parse_fn=gai.parse_cafeteria_invoice_with_gemini,
						)
					ui.session_state["caf_parsed_invs_queue"] = new_parsed
					ui.session_state["caf_parsed_invs_errors"] = parse_errs
					ui.session_state["_force_tab_label"] = inv_entry_tabs[2]
					ui.rerun()

			for p_err in (ui.session_state.get("caf_parsed_invs_errors") or []):
				ui.error(p_err)

			queued_invs = ui.session_state.get("caf_parsed_invs_queue") or []
			if queued_invs:
				q_total_tl = sum(float(inv.get("total_preview") or 0.0) for inv in queued_invs)
				q_total_items = sum(len(inv.get("items") or []) for inv in queued_invs)
				ui.success(f"🧾 **{len(queued_invs)} fatura**, toplam **{q_total_items} ürün kalemi** okundu · Genel Toplam: **{q_total_tl:,.2f} ₺**.")
				qa1, qa2 = ui.columns([2.2, 1.0])
				with qa1:
					if ui.button(
						f"✅ Okunan Tüm Faturaları Ayrı Başlıklarla Kaydet ({len(queued_invs)} Fatura)",
						type="primary",
						use_container_width=True,
						key="caf_btn_save_parsed_queue",
					):
						saved_pids_q: list[int] = []
						for p_inv in queued_invs:
							if not p_inv.get("items"):
								continue
							pid_q = upsert_purchase_invoice(
								connect_db_fn,
								invoice_date=p_inv["invoice_date"],
								invoice_name=p_inv.get("invoice_name") or "",
								invoice_no=p_inv.get("invoice_no") or "",
								supplier_name=p_inv.get("supplier_name") or "",
								category=p_inv.get("category") or "Diğer",
								items=p_inv["items"],
								payment_status=p_inv.get("payment_status") or "Ödendi",
								document_name=p_inv.get("document_name") or "",
							)
							saved_pids_q.append(pid_q)
						ui.session_state.pop("caf_parsed_invs_queue", None)
						ui.session_state.pop("caf_parsed_invs_errors", None)
						ui.session_state["caf_ai_inv_txt"] = ""
						ui.session_state["caf_purch_scope_flt"] = "Tüm Faturalar"
						ui.session_state["caf_inv_toast"] = (
							f"✅ {len(saved_pids_q)} fatura ({q_total_items} ürün kalemi · {q_total_tl:,.2f} ₺) "
							f"ayrı başlıklar halinde kaydedildi!"
						)
						ui.rerun()
				with qa2:
					if ui.button("🗑️ Önizlemeyi Temizle", key="caf_btn_clear_parsed_queue", use_container_width=True):
						ui.session_state.pop("caf_parsed_invs_queue", None)
						ui.session_state.pop("caf_parsed_invs_errors", None)
						ui.session_state["_force_tab_label"] = inv_entry_tabs[2]
						ui.rerun()

				for q_idx, q_inv in enumerate(queued_invs):
					q_its = q_inv.get("items") or []
					q_nm = q_inv.get("invoice_name") or _format_tr_date(q_inv.get("invoice_date"))
					q_sup = f" · {q_inv['supplier_name']}" if q_inv.get("supplier_name") else ""
					q_src = f" [{q_inv['source_label']}]" if q_inv.get("source_label") else ""
					with ui.expander(
						f"🧾 Önizleme #{q_idx + 1}: {q_nm}{q_sup}{q_src} — {len(q_its)} kalem · {float(q_inv.get('total_preview') or 0.0):,.2f} ₺",
						expanded=(q_idx == 0),
					):
						df_qp = pd.DataFrame([
							{
								"Malın Cinsi": it["item_name"],
								"Kategori": it.get("category") or "Diğer",
								"Miktar": it["quantity"],
								"Birim": it.get("unit_type") or "kg",
								"Birim Fiyatı (₺)": it.get("unit_price") or 0.0,
								"Bizden Alınan Tutar (₺)": _safe_float(it.get("line_total"), it["quantity"] * _safe_float(it.get("unit_price"), 0.0)),
							}
							for it in q_its
						])
						ui.dataframe(df_qp, hide_index=True, use_container_width=True)
						if ui.button(
							"📋 Bu Faturayı Manuel Forma Aktar ve Düzenle",
							key=f"caf_btn_fill_parsed_{q_idx}",
							type="secondary",
						):
							_load_invoice_draft_into_manual_form(
								q_inv,
								f"✅ '{q_nm}' faturası Manuel Forma aktarıldı; kontrol edip kaydedebilirsiniz.",
							)
							ui.rerun()

@ui.dialog("🧾 Kayıtlı Faturalar ve Dönem Yönetimi", width="large")
def open_saved_invoices_dialog(ctx_api: dict[str, Any], sel_ym: str, app_cfg: dict[str, str]) -> None:
	connect_db_fn = ctx_api["connect_db"]
	ui.caption("💡 Faturaları döneme, kategoriye veya ödeme durumuna göre filtreleyin; faturayı düzenleyerek ait olduğu **Fatura Dönemi / Tarih** bilgisini güncelleyin.")

	# Fatura Tarihine, Kategoriye ve Ödeme Durumuna Göre Ayrı Başlıklarda Faturalar
	avail_months_flt = get_purchase_available_months(connect_db_fn)
	if sel_ym and re.match(r"^\d{4}-\d{2}$", sel_ym) and sel_ym not in avail_months_flt:
		avail_months_flt = sorted([*avail_months_flt, sel_ym], reverse=True)
	list_scope_opts = ["Tüm Faturalar"] + [f"{ym} — {_fmt_ym(ym)}" for ym in avail_months_flt]

	fl1, fl2, fl3, fl4 = ui.columns([1.15, 1.15, 1.0, 1.3])
	scope_opt = fl1.selectbox("Fatura Dönemi", list_scope_opts, key="caf_purch_scope_flt")
	cat_flt = fl2.selectbox("Kategori Filtresi", ["Tümü"] + PURCHASE_CATEGORIES, key="caf_purch_cat_flt")
	inv_st_flt = fl3.selectbox("Ödeme Durumu", ["Tümü", "Ödendi", "Vadeli / Bekliyor"], key="caf_purch_st_flt")
	q_flt = fl4.text_input("Ürün / Tedarikçi / Fatura Adı / No Ara", key="caf_purch_q_flt")

	m_lst_ym = re.match(r"^(\d{4}-\d{2})\b", str(scope_opt or "").strip())
	ym_arg = m_lst_ym.group(1) if m_lst_ym else (sel_ym if "Seçili Ay" in str(scope_opt or "") else "Tümü")
	st_arg = None if inv_st_flt == "Tümü" else inv_st_flt
	purchases, items = get_purchases_and_items(
		connect_db_fn,
		year_month=ym_arg,
		category=cat_flt,
		query_text=q_flt,
		payment_status=st_arg,
	)

	if purchases:
		sum_visible_tl = sum(float(pr.get("total_amount") or 0.0) for pr in purchases)
		ui.markdown(f"##### 🧾 Kayıtlı Faturalar — Her Fatura Kendi Başlığında ({len(purchases)} fatura · Toplam: {sum_visible_tl:,.2f} ₺)")
		ui.caption("💡 Her faturanın başlığını açarak o faturaya ait **tüm alınan ürünleri, miktarları ve fiyatları** ayrı ayrı görebilir, faturayı düzenleyebilir veya Excel'e aktarabilirsiniz.")

		for p_idx, pr in enumerate(purchases):
			pid_i = int(pr["id"])
			inv_nm_h = str(pr.get("invoice_name") or "").strip() or _format_tr_date(pr.get("invoice_date"))
			inv_dt_h = _format_tr_date(pr.get("invoice_date"))
			sup_h = str(pr.get("supplier_name") or "").strip()
			no_h = str(pr.get("invoice_no") or "").strip()
			st_h = str(pr.get("payment_status") or "Ödendi")
			tot_h = round(_safe_float(pr.get("total_amount"), 0.0), 2)
			sub_h = round(_safe_float(pr.get("subtotal_amount"), tot_h), 2)
			vat_h = round(_safe_float(pr.get("vat_amount"), 0.0), 2)
			pr_items = pr.get("items") or []

			meta_parts = [inv_nm_h]
			if inv_dt_h and inv_dt_h not in inv_nm_h:
				meta_parts.append(inv_dt_h)
			if sup_h and sup_h not in inv_nm_h:
				meta_parts.append(sup_h)
			if no_h:
				meta_parts.append(f"No: {no_h}")
			hdr_label = f"🧾 {' · '.join(meta_parts)} (#{pid_i}) — {len(pr_items)} ürün · {tot_h:,.2f} ₺ · {st_h}"

			with ui.expander(hdr_label, expanded=(p_idx == 0)):
				ui.caption(
					f"📅 **Tarih:** {inv_dt_h or pr.get('invoice_date')}  ·  "
					f"🗂️ **Kategori:** {pr.get('category') or 'Diğer'}  ·  "
					f"🏪 **Tedarikçi:** {sup_h or '—'}  ·  "
					f"💳 **Durum:** {st_h}  ·  "
					f"💰 **Ara Toplam:** {sub_h:,.2f} ₺ · **KDV:** {vat_h:,.2f} ₺ · **Genel Toplam:** {tot_h:,.2f} ₺"
				)
				if pr_items:
					df_one_inv = pd.DataFrame([
						{
							"#": i_idx + 1,
							"Malın Cinsi": it["item_name"],
							"Ana Gıda Grubu": it.get("canonical_name") or it["item_name"],
							"Kategori": it.get("category") or "Diğer",
							"Miktar": it["quantity"],
							"Birim": it.get("unit_type") or "kg",
							"Birim Fiyatı (₺)": round(_safe_float(it.get("unit_price"), 0.0), 2),
							"KDV (%)": round(_safe_float(it.get("vat_rate"), 0.0), 1),
							"Birim Maliyet (KDV Dahil ₺)": round(_safe_float(it.get("unit_cost"), 0.0), 2),
							"Bizden Alınan Tutar (₺)": round(_safe_float(it.get("line_total"), 0.0), 2),
						}
						for i_idx, it in enumerate(pr_items)
					])
					ui.dataframe(df_one_inv, hide_index=True, use_container_width=True)
				else:
					ui.info("Bu faturada kayıtlı ürün kalemi bulunmuyor.")

				act_cols = ui.columns(4 if st_h == "Vadeli / Bekliyor" else 3)
				with act_cols[0]:
					if ui.button("✏️ Faturayı Düzenle", key=f"caf_inv_card_edit_{pid_i}", use_container_width=True):
						open_invoice_editor_dialog(ctx_api, pid_i)
				if st_h == "Vadeli / Bekliyor":
					with act_cols[1]:
						if ui.button("✅ Ödendi İşaretle", key=f"caf_inv_card_paid_{pid_i}", type="primary", use_container_width=True):
							try:
								update_purchase_payment_status(connect_db_fn, pid_i, "Ödendi")
								ui.session_state["caf_inv_loaded_sig"] = None
								ui.session_state["caf_inv_toast"] = f"✅ Fatura (#{pid_i}) 'Ödendi' olarak işaretlendi."
								ui.rerun()
							except ValueError as exc:
								ui.warning(str(exc))
					dl_col, del_col = act_cols[2], act_cols[3]
				else:
					dl_col, del_col = act_cols[1], act_cols[2]
				with dl_col:
					ui.download_button(
						"📥 Excel İndir (.xlsx)",
						data=lambda pid_snap=pid_i: build_purchase_invoice_template_excel(connect_db_fn, purchase_id=pid_snap),
						file_name=f"Fatura_{pid_i}_{inv_nm_h.replace('/', '-').replace('·', '-')}.xlsx",
						mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
						key=f"caf_inv_card_xlsx_{pid_i}",
						use_container_width=True,
					)
				with del_col:
					if ui.button("🗑️ Faturayı Sil", key=f"caf_inv_card_del_{pid_i}", use_container_width=True):
						try:
							delete_purchase_by_id(connect_db_fn, pid_i)
							ui.session_state["caf_inv_loaded_sig"] = None
							ui.session_state["caf_inv_toast"] = f"🗑️ '{inv_nm_h}' faturası (#{pid_i}) silindi."
							ui.rerun()
						except ValueError as exc:
							ui.warning(str(exc))

		# Kompakt toplu özet ve tıklanabilir hızlı seçim tablosu
		with ui.expander(f"📋 Tüm Faturalar Toplu Özet Tablosu ({len(purchases)} fatura)", expanded=False):
			df_show_invs = pd.DataFrame([
				{
					"id": int(pr["id"]),
					"Fatura Adı": pr.get("invoice_name") or _format_tr_date(pr["invoice_date"]),
					"Fatura Tarihi": pr["invoice_date"],
					"Fatura No": pr.get("invoice_no") or "—",
					"Tedarikçi": pr.get("supplier_name") or "—",
					"Kategori": pr.get("category") or "Diğer",
					"Kalem Sayısı": int(pr.get("item_count") or len(pr.get("items") or [])),
					"Alınan Ürünler, Miktarlar & Birim Maliyetler": pr.get("items_summary") or "—",
					"Toplam Tutar (₺)": round(_safe_float(pr.get("total_amount"), 0.0), 2),
					"Durum": pr.get("payment_status") or "Ödendi",
				}
				for pr in purchases
			])
			tbl_inv_ev = ui.dataframe(
				df_show_invs,
				hide_index=True,
				use_container_width=True,
				on_select="rerun",
				selection_mode=["single-row", "single-cell"],
				key="caf_invoices_list_tbl",
				column_config={
					"id": None,
					"Alınan Ürünler, Miktarlar & Birim Maliyetler": ui.column_config.TextColumn(
						"Alınan Ürünler, Miktarlar & Birim Maliyetler",
						help="Fatura içindeki ürünleri ve birim maliyetleri görüntülemek / düzenlemek için satıra tıklayın",
					),
				},
			)
			inv_rows_sel = getattr(tbl_inv_ev.selection, "rows", []) or []
			inv_cells_sel = getattr(tbl_inv_ev.selection, "cells", []) or []
			clicked_inv_row = None
			if inv_rows_sel:
				try:
					r0 = int(inv_rows_sel[0])
					if 0 <= r0 < len(df_show_invs):
						clicked_inv_row = r0
				except Exception:
					pass
			if clicked_inv_row is None:
				for c in inv_cells_sel:
					c_row = c[0] if isinstance(c, (tuple, list)) else (c.get("row") if isinstance(c, dict) else None)
					if c_row is not None and 0 <= int(c_row) < len(df_show_invs):
						clicked_inv_row = int(c_row)
						break
			if clicked_inv_row is not None:
				clicked_pid = int(df_show_invs.iloc[clicked_inv_row]["id"])
				ui.clear_dataframe_selection("caf_invoices_list_tbl")
				open_invoice_editor_dialog(ctx_api, clicked_pid)
	else:
		ui.info("Seçilen filtrede kayıtlı fatura bulunamadı.")

	if purchases:
		with ui.expander(f"🗑️ Fatura Kaydı Sil ({len(purchases)} fatura)"):
			p_opts = {
				f"#{pr['id']} — {pr['invoice_date']} · {pr.get('supplier_name') or 'Tedarikçi Yok'} · {float(pr.get('total_amount') or 0):,.2f} ₺": int(pr["id"])
				for pr in purchases
			}
			sel_del_p = ui.selectbox("Silinecek Fatura", list(p_opts.keys()), key="caf_del_p_sel")
			if ui.button("Seçili Faturayı Sil", key="caf_del_p_btn", type="secondary"):
				try:
					delete_purchase_by_id(connect_db_fn, p_opts[sel_del_p])
					ui.session_state["caf_inv_loaded_sig"] = None
					ui.success("Fatura ve bağlı ürün kalemleri silindi.")
					ui.rerun()
				except ValueError as exc:
					ui.warning(str(exc))


def _render_tab_diners_and_cash(ctx_api: dict[str, Any], sel_ym: str, app_cfg: dict[str, str]) -> None:
	connect_db_fn = ctx_api["connect_db"]
	mask_fn = ctx_api["mask_kvkk_value"]
	is_on, api_key, model = ctx_api["_get_active_gemini_config"]()

	ui.markdown("### 💵 Ücret Tahsilatı, Kasa Muhasebesi & Yemek Yiyenler")
	cash = get_cash_summary_and_diner_balances(connect_db_fn, sel_ym)
	policy = parse_fee_collection_policy(app_cfg)
	def_meals_cnt = parse_service_schedule_from_cfg(app_cfg)["meals_per_day"]
	period_lock = get_cafeteria_period_lock(connect_db_fn, sel_ym)
	manager_lbl = str(app_cfg.get("principal_name") or app_cfg.get("nurse_name") or "Okul Yönetimi").strip()

	lk_c1, lk_c2 = ui.columns([3.4, 1.2], vertical_alignment="center")
	with lk_c1:
		if period_lock:
			ui.markdown(
				f"<div style='background:var(--card-bg);border:1px solid var(--line);border-left:4px solid #f59e0b;border-radius:10px;padding:8px 12px;font-size:13px;color:var(--text-main);'>"
				f"🔒 <b>{_fmt_ym(sel_ym)} Dönemi Kilitli</b> — Kapatıldı: {html.escape(str(period_lock.get('locked_at') or ''))} · "
				f"Yetkili: <b>{html.escape(str(period_lock.get('locked_by') or manager_lbl))}</b>. Bu döneme ait fatura, ücret ve kasa kayıtları korunmaktadır.</div>",
				unsafe_allow_html=True,
			)
		else:
			ui.markdown(
				f"<div style='background:var(--card-bg);border:1px solid var(--line);border-left:4px solid var(--teal);border-radius:10px;padding:8px 12px;font-size:13px;color:var(--text-muted);'>"
				f"🔓 <b>{_fmt_ym(sel_ym)} Dönemi Açık</b> — Ay sonu kasa teslimi tamamlandığında dönemi sağdaki butonla kilitleyebilirsiniz.</div>",
				unsafe_allow_html=True,
			)
	with lk_c2:
		if period_lock:
			if ui.button("🔓 Dönem Kilidini Aç", key=f"caf_btn_unlock_period_{sel_ym}", type="secondary", use_container_width=True):
				set_cafeteria_period_lock(connect_db_fn, sel_ym, False, locked_by=manager_lbl)
				ui.toast(f"🔓 {_fmt_ym(sel_ym)} dönem kilidi açıldı.")
				ui.rerun()
		else:
			if ui.button("🔒 Dönemi Kapat / Kilitle", key=f"caf_btn_lock_period_{sel_ym}", type="secondary", use_container_width=True):
				set_cafeteria_period_lock(connect_db_fn, sel_ym, True, locked_by=manager_lbl)
				ui.toast(f"🔒 {_fmt_ym(sel_ym)} dönemi kilitlendi.")
				ui.rerun()

	# Üst Kasa & Tahakkuk KPI Kartları
	c1, c2, c3, c4, c5 = ui.columns(5)
	c1.metric("Aylık Beklenen", f"{cash['month_expected']:,.2f} ₺")
	c2.metric("Ay İçi Tahsilat (+)", f"{cash['month_collected']:,.2f} ₺")
	c3.metric("Kalan Aidat", f"{cash['month_remaining']:,.2f} ₺")
	c4.metric("Okula Teslim (-)", f"{cash['vault_total_handover']:,.2f} ₺")
	c5.metric("💵 Şu An Kasadaki Para", f"{cash['vault_balance']:,.2f} ₺", delta=f"Toplam Giren: {cash['vault_total_in']:,.2f} ₺")

	# 1. Tahsilat Öncelikli Sekme Düzeni (İlk Açılışta Ücret Tahsilatı & Kasa Gelir)
	t_cash, t_diners, t_fees, t_budget = ui.tabs([
		"💵 Ücret Tahsilatı & Kasa",
		"🧑‍🎓 Yemek Yiyenler & Aboneler",
		"🧮 Aylık Hesap (İş Günü × Öğün & Devir)",
		"📊 Gelir–Gider Bütçe & Rapor",
	])

	diners = get_diners(connect_db_fn, active_only=True)
	all_diners_inc_inactive = get_diners(connect_db_fn, active_only=False)
	inactive_diners = [d for d in all_diners_inc_inactive if not d.get("is_active")]

	with t_cash:
		# Aktif Tahsilat Grupları Bilgi Şeridi & Hızlı Grup Filtresi
		pol_badges = (
			" · ".join(f"**{g}**" for g in policy["eligible_groups"])
			if policy["eligible_groups"]
			else "⚠️ Hiçbir ana grup seçili değil (yalnız ek ünvanlar)"
		)
		extra_inc_note = f" | ➕ Ek Ünvan: {', '.join(policy['included_titles'])}" if policy["included_titles"] else ""
		extra_exc_note = f" | ⛔ Hariç: {', '.join(policy['excluded_titles'])}" if policy["excluded_titles"] else ""
		ui.caption(f"🎯 **Ücret Tahsilatına Açık Gruplar:** {pol_badges}{extra_inc_note}{extra_exc_note}")

		pf1, pf2, pf3 = ui.columns([1.4, 1.8, 1.1], vertical_alignment="center")
		grp_filter_opts = ["Tümü", *policy["eligible_groups"]]
		sel_cash_grp = pf1.selectbox("Grup Filtresi", grp_filter_opts, key="caf_cash_grp_flt")
		cash_q_raw = pf2.text_input("Tahsilat Listesinde Ara (Ad / Ünvan / Sınıf / Veli)", key="caf_cash_q_flt", placeholder="İsim, sınıf veya ünvan yazın...")
		with pf3:
			ui.markdown("<div style='height:18px'></div>", unsafe_allow_html=True)
			if ui.button("⚙️ Tahsilat Gruplarını Ayarla ↗", key="caf_goto_fee_cfg_btn", use_container_width=True):
				ui.session_state["_force_tab_label"] = "⚙️ Yemekhane Ayarları & Excel"
				ui.rerun()

		all_candidates = get_fee_collection_candidates(
			connect_db_fn,
			app_cfg,
			group_filter=sel_cash_grp,
			balances=cash["balances"],
		)
		cash_q_fold = _tr_fold(cash_q_raw)
		if cash_q_fold:
			candidates = [
				c for c in all_candidates
				if cash_q_fold in _tr_fold(c.get("full_name"))
				or cash_q_fold in _tr_fold(c.get("role_title"))
				or cash_q_fold in _tr_fold(c.get("class_or_dept"))
				or cash_q_fold in _tr_fold(c.get("guardian_name"))
				or cash_q_fold in _tr_fold(c.get("fee_group"))
			]
		else:
			candidates = all_candidates

		cand_map: dict[str, dict[str, Any]] = {}
		for c in candidates:
			nm_m = mask_fn(c["full_name"], "name")
			role_s = c["role_title"]
			cls_s = f" · {c['class_or_dept']}" if c["class_or_dept"] and c["class_or_dept"] != role_s else ""
			if c["source_kind"] == "diner":
				if c["remaining_amount"] > 0:
					st_s = f" · Kalan: {c['remaining_amount']:,.0f} ₺"
				else:
					st_s = f" · {c['status_label']}"
			else:
				st_s = f" · [{c['status_label']}]"
			lbl_base = f"{nm_m} ({role_s}{cls_s}{st_s})"
			lbl = lbl_base if lbl_base not in cand_map else f"{lbl_base} #{c['candidate_key']}"
			cand_map[lbl] = c

		def _materialize_candidate_diner_id(cand: dict[str, Any]) -> int | None:
			if cand["source_kind"] == "diner" and cand.get("diner_id"):
				return int(cand["diner_id"])
			if cand["source_kind"] == "school_person" and cand.get("student_id"):
				sid_i = int(cand["student_id"])
				import_school_people_as_diners(connect_db_fn, [sid_i], daily_meals_count=def_meals_cnt)
				with connect_db_fn() as _mc:
					r_d = _mc.execute("SELECT id FROM cafeteria_diners WHERE student_id=?", (sid_i,)).fetchone()
					return int(r_d["id"]) if r_d else None
			if cand["source_kind"] == "student_guardian":
				return upsert_diner(
					connect_db_fn,
					full_name=str(cand["full_name"]),
					role_type="Veli",
					role_title="Veli",
					class_or_dept=str(cand.get("class_or_dept") or "Veli"),
					daily_meals_count=def_meals_cnt,
					fee_exempt=False,
				)
			return None

		pay_col, out_col = ui.columns(2)
		with pay_col:
			with ui.container(border=True):
				ui.markdown("##### 💰 Ücret Tahsilatı Al (Kasaya Giren)")
				empty_cand_lbl = "— Seçili Tahsilat Gruplarında Kişi Bulunamadı —"
				p_cand_lbl = ui.selectbox(
					"Kimin Adına Ödeniyor* (Ayarlarda Seçili Gruplar)",
					list(cand_map.keys()) or [empty_cand_lbl],
					key="caf_pay_diner",
				)
				sel_cand = cand_map.get(p_cand_lbl)
				if sel_cand:
					ck_now = sel_cand["candidate_key"]
					if ui.session_state.get("_caf_pay_prev_ck") != ck_now:
						ui.session_state["_caf_pay_prev_ck"] = ck_now
						ui.session_state["caf_pay_amt"] = round(float(sel_cand.get("remaining_amount") or 0.0), 2)
						if sel_cand.get("guardian_name") and sel_cand["source_kind"] != "student_guardian":
							ui.session_state["caf_pay_deliv"] = str(sel_cand["guardian_name"])
						elif sel_cand["fee_group"] != "🎓 Öğrenciler":
							ui.session_state["caf_pay_deliv"] = str(sel_cand["full_name"])
						else:
							ui.session_state["caf_pay_deliv"] = ""

					rem_txt = (
						f"Beklenen: **{sel_cand['expected_amount']:,.2f} ₺** · "
						f"Ödenen: **{sel_cand['paid_amount']:,.2f} ₺** · "
						f"Kalan: **{sel_cand['remaining_amount']:,.2f} ₺**"
						if sel_cand["expected_amount"] > 0
						else f"Durum: **{sel_cand['status_label']}** (Tahsilat alınınca otomatik abone kaydedilir)"
					)
					ui.info(f"**{sel_cand['fee_group']}** · Ünvan/Sınıf: **{sel_cand['role_title']}** — {rem_txt}")

				with ui.form("caf_form_in_pay", clear_on_submit=True):
					p_deliv = ui.text_input("Ücreti Getiren İsim*", placeholder="Örn: Veli Fatma Demir veya Öğrt. Ayşe", key="caf_pay_deliv")
					pc1, pc2, pc3 = ui.columns(3)
					p_amt = pc1.number_input("Verilen Miktar (₺)*", min_value=0.0, step=50.0, value=0.0, key="caf_pay_amt")
					p_meth = pc2.selectbox("Yöntem", ["Nakit", "IBAN / Havale", "Kart"], key="caf_pay_meth")
					p_dt = pc3.date_input("Tarih", value=date.today(), key="caf_pay_dt")
					p_note = ui.text_input("Makbuz No / Not", key="caf_pay_note")
					if ui.form_submit_button("✅ Tahsilatı Kasaya İşle", type="primary", use_container_width=True, disabled=sel_cand is None):
						try:
							did_p = _materialize_candidate_diner_id(sel_cand) if sel_cand else None
							record_cash_transaction(
								connect_db_fn,
								tx_date=p_dt.isoformat(),
								tx_type="IN_PAYMENT",
								amount=float(p_amt),
								diner_id=did_p,
								for_person_name=str(sel_cand["full_name"]) if sel_cand else "",
								delivered_by_name=p_deliv,
								payment_method=p_meth,
								notes=p_note,
								year_month=sel_ym,
							)
							ui.session_state.pop("_caf_pay_prev_ck", None)
							ui.success(f"✅ {float(p_amt):,.2f} ₺ tahsilat kasaya kaydedildi.")
							ui.rerun()
						except Exception as exc:
							ui.error(str(exc))

		with out_col:
			with ui.container(border=True):
				ui.markdown("##### 🏛️ Okula Teslim / Kasadan Çıkan Para")
				ui.caption(f"💵 Güncel Kasa Mevcudu: **{cash['vault_balance']:,.2f} ₺** · Dönem Okula Teslim: **{cash['month_handover']:,.2f} ₺**")
				with ui.form("caf_form_out_hand", clear_on_submit=True):
					o_kind = ui.selectbox("Çıkış Türü", ["Okula Teslim Edilen (OUT_SCHOOL_HANDOVER)", "İade / Kasa Harcaması (OUT_REFUND_OR_PETTY)"], key="caf_out_kind")
					o_recv = ui.text_input("Teslim Alan Yetkili / Açıklama*", placeholder="Örn: Okul Müdürü / Müd. Yrd.", key="caf_out_recv")
					oc1, oc2, oc3 = ui.columns(3)
					o_amt = oc1.number_input("Teslim / Çıkan Tutar (₺)*", min_value=0.0, step=100.0, value=0.0, key="caf_out_amt")
					o_rec_no = oc2.text_input("Tutanak / Makbuz No", key="caf_out_rec")
					o_dt = oc3.date_input("Tarih", value=date.today(), key="caf_out_dt")
					o_note = ui.text_input("Not", key="caf_out_note")
					if ui.form_submit_button("📤 Kasadan Çıkışı Kaydet", type="secondary", use_container_width=True):
						try:
							t_code = "OUT_SCHOOL_HANDOVER" if "OUT_SCHOOL_HANDOVER" in o_kind else "OUT_REFUND_OR_PETTY"
							record_cash_transaction(
								connect_db_fn,
								tx_date=o_dt.isoformat(),
								tx_type=t_code,
								amount=float(o_amt),
								for_person_name="Okul İdaresi / Kasa Teslimi" if t_code == "OUT_SCHOOL_HANDOVER" else "İade / Harcama",
								received_by_name=o_recv,
								receipt_no=o_rec_no,
								notes=o_note,
								year_month=sel_ym,
							)
							ui.success(f"✅ {float(o_amt):,.2f} ₺ kasadan çıkış kaydedildi.")
							ui.rerun()
						except Exception as exc:
							ui.error(str(exc))

		if cand_map:
			with ui.expander("👨‍👩‍👧‍👦 Toplu / Kardeş Ödemesi Dağıt (Yalnız İzinli Gruplar → Birden Fazla Kişi)"):
				bc1, bc2, bc3 = ui.columns(3)
				b_deliv = bc1.text_input("Ücreti Getiren Veli / İsim*", key="caf_bulk_deliv", placeholder="Örn: Veli Ahmet Kaya")
				b_meth = bc2.selectbox("Ödeme Yöntemi", ["Nakit", "IBAN / Havale", "Kart"], key="caf_bulk_meth")
				b_dt = bc3.date_input("Ödeme Tarihi", value=date.today(), key="caf_bulk_dt")
				b_sel = ui.multiselect("Ödeme Dağıtılacak Kişiler*", list(cand_map.keys()), key="caf_bulk_diners")
				if b_sel:
					df_alloc = pd.DataFrame([
						{
							"cand_key": cand_map[lbl]["candidate_key"],
							"Kişi": lbl,
							"Dağıtılacak Tutar (₺)": cand_map[lbl]["remaining_amount"],
							"Not": "",
						}
						for lbl in b_sel
					])
					ed_alloc = ui.data_editor(
						df_alloc,
						hide_index=True,
						use_container_width=True,
						key="caf_bulk_alloc_ed",
						column_config={"cand_key": None, "Kişi": ui.column_config.TextColumn("Kişi", disabled=True)},
					)
					if ui.button("✅ Toplu / Kardeş Tahsilatlarını Kaydet", type="primary", key="caf_btn_bulk_pay"):
						cand_by_key = {c["candidate_key"]: c for c in candidates}
						alloc_rows = []
						for _, r in ed_alloc.iterrows():
							c_obj = cand_by_key.get(str(r["cand_key"]))
							did_m = _materialize_candidate_diner_id(c_obj) if c_obj else None
							alloc_rows.append({
								"diner_id": did_m,
								"for_person_name": str(c_obj["full_name"]) if c_obj else "",
								"amount": float(r["Dağıtılacak Tutar (₺)"] or 0),
								"notes": str(r.get("Not") or ""),
							})
						try:
							ids_new = record_bulk_sibling_payments(
								connect_db_fn,
								tx_date=b_dt.isoformat(),
								delivered_by_name=b_deliv,
								allocations=alloc_rows,
								payment_method=b_meth,
								year_month=sel_ym,
							)
							ui.success(f"✅ {len(ids_new)} kişi için toplu tahsilat kaydedildi.")
							ui.rerun()
						except ValueError as exc:
							ui.warning(str(exc))

		if is_on and all_candidates:
			with ui.expander("🤖 Gemini AI ile Toplu Ödeme Mesajı / Listesi Oku (Önizlemeli)"):
				pay_msg_txt = ui.text_area("Öğretmen / Veli Ödeme Mesajı veya Listesi", height=80, placeholder="Örn: Ali Yılmaz'ın annesi Fatma 1500 TL nakit getirdi, Ece Demir IBAN 1500 TL...", key="caf_ai_pay_txt")
				if ui.button("✨ Ödeme Listesini Ayrıştır", key="caf_btn_ai_parse_pay"):
					strict_pdf = str(app_cfg.get("gemini_strict_kvkk_pdf", "0")).strip() == "1"
					with ui.spinner("Gemini AI ödeme satırlarını çözümlüyor..."):
						ok_p, res_p, used_p = gai.parse_cafeteria_menu_or_payments_text_with_gemini(
							api_key=api_key,
							model=model,
							task_mode="payments",
							workdays_list=[],
							raw_text=pay_msg_txt,
							strict_kvkk_pdf=strict_pdf,
						)
					if ok_p and res_p.get("payments"):
						ui.session_state["caf_ai_pay_preview"] = res_p["payments"]
						ui.success(f"✅ {len(res_p['payments'])} ödeme satırı bulundu ({used_p}).")
					else:
						ui.error(f"Ödeme metni okunamadı: {(res_p or {}).get('error', 'Satır yok')}")

				pay_prev = ui.session_state.get("caf_ai_pay_preview")
				if isinstance(pay_prev, list) and pay_prev:
					ui.dataframe(pd.DataFrame(pay_prev), hide_index=True, use_container_width=True)
					if ui.button("✅ Onayla ve Ayrıştırılan Ödemeleri Kasaya İşle", type="primary", key="caf_btn_commit_ai_pay"):
						by_nm = {_tr_fold(c["full_name"]): c for c in all_candidates}
						ins_c = 0
						for it in pay_prev:
							p_nm = str(it.get("for_person_name") or "").strip()
							c_match = by_nm.get(_tr_fold(p_nm))
							did_m = _materialize_candidate_diner_id(c_match) if c_match else None
							amt_m = _safe_float(it.get("amount"), 0.0)
							if amt_m > 0:
								record_cash_transaction(
									connect_db_fn,
									tx_date=str(it.get("tx_date") or date.today().isoformat())[:10],
									tx_type="IN_PAYMENT",
									amount=amt_m,
									diner_id=did_m,
									for_person_name=p_nm,
									delivered_by_name=str(it.get("delivered_by_name") or ""),
									payment_method=str(it.get("payment_method") or "Nakit"),
									notes=str(it.get("notes") or "AI Liste Aktarımı"),
									year_month=sel_ym,
								)
								ins_c += 1
						ui.session_state.pop("caf_ai_pay_preview", None)
						ui.success(f"✅ {ins_c} tahsilat kasaya işlendi.")
						ui.rerun()

		# Kasa Hareketleri Filtreleme, Makbuz & Teslim Tutanağı
		txs = cash["month_transactions"]
		ui.markdown(f"##### 📜 {_fmt_ym(sel_ym)} Kasa Hareketleri ({len(txs)})")
		if txs:
			kf1, kf2 = ui.columns([1.2, 2.0])
			tx_kind_flt = kf1.selectbox("İşlem Türü Filtresi", ["Tümü", "🟢 Yalnızca Tahsilatlar", "🔵 Okula Teslimler", "🟠 İade/Harcamalar"], key="caf_tx_kind_flt")
			tx_q_flt = _tr_fold(kf2.text_input("Getiren / Öğrenci / Makbuz Ara", key="caf_tx_q_flt"))
			txs_flt = []
			for t in txs:
				if "Tahsilat" in tx_kind_flt and t["tx_type"] != "IN_PAYMENT":
					continue
				if "Teslim" in tx_kind_flt and t["tx_type"] != "OUT_SCHOOL_HANDOVER":
					continue
				if "İade" in tx_kind_flt and t["tx_type"] != "OUT_REFUND_OR_PETTY":
					continue
				if tx_q_flt and not (
					tx_q_flt in _tr_fold(t.get("for_person_name"))
					or tx_q_flt in _tr_fold(t.get("delivered_by_name"))
					or tx_q_flt in _tr_fold(t.get("received_by_name"))
					or tx_q_flt in _tr_fold(t.get("receipt_no"))
					or tx_q_flt in _tr_fold(t.get("notes"))
				):
					continue
				txs_flt.append(t)

			kind_tr = {
				"IN_PAYMENT": "🟢 Tahsilat (+Kasaya)",
				"OUT_SCHOOL_HANDOVER": "🔵 Okula Teslim (-Kasadan)",
				"OUT_REFUND_OR_PETTY": "🟠 İade/Harcama (-Kasadan)",
			}
			df_tx = pd.DataFrame([
				{
					"ID": int(t["id"]),
					"Tarih": t["tx_date"],
					"İşlem": kind_tr.get(t["tx_type"], t["tx_type"]),
					"Kimin Adına": mask_fn(t.get("for_person_name") or "—", "name"),
					"Ücreti Getiren / Teslim Alan": mask_fn(t.get("delivered_by_name") or t.get("received_by_name") or "—", "name"),
					"Tutar (₺)": float(t.get("amount") or 0.0),
					"Yöntem": t.get("payment_method") or "Nakit",
					"Makbuz/Not": f"{t.get('receipt_no') or ''} {t.get('notes') or ''}".strip() or "—",
				}
				for t in txs_flt
			]) if txs_flt else pd.DataFrame([{"Bilgi": "Filtreye uyan kasa hareketi bulunamadı."}])
			ui.dataframe(df_tx, hide_index=True, use_container_width=True)

			tx_dl1, tx_dl2, tx_dl3 = ui.columns(3)
			with tx_dl1:
				ui.download_button(
					"📝 Okula Kasa Teslim Tutanağı (.docx)",
					data=lambda: build_cash_handover_docx(connect_db_fn, year_month=sel_ym, school_meta=app_cfg),
					file_name=f"Yemekhane_Kasa_Teslim_Tutanagi_{sel_ym}.docx",
					mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
					type="primary",
					use_container_width=True,
					key="caf_dl_cash_docx",
				)
			with tx_dl2:
				in_txs = [t for t in txs if t["tx_type"] == "IN_PAYMENT"]
				if in_txs:
					rcpt_map = {f"#{int(t['id'])} — {mask_fn(t.get('for_person_name') or '', 'name')} · {float(t['amount']):,.0f} ₺": int(t["id"]) for t in in_txs}
					sel_rcpt = ui.selectbox("Tahsilat Makbuzu Seç", list(rcpt_map.keys()), key="caf_rcpt_sel")
					sel_rcpt_id = rcpt_map[sel_rcpt]
					ui.download_button(
						"🧾 Bireysel Tahsilat Makbuzu İndir (.docx)",
						data=lambda tid=sel_rcpt_id: build_payment_receipt_docx(connect_db_fn, tx_id=tid, school_meta=app_cfg),
						file_name=f"Yemekhane_Makbuz_{sel_rcpt_id}.docx",
						mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
						use_container_width=True,
						key="caf_dl_rcpt_docx",
					)
			with tx_dl3:
				with ui.expander("🗑️ Yanlış Girilen Kasa Hareketini Sil"):
					tx_opts = {f"#{int(t['id'])} — {t['tx_date']} · {float(t['amount']):,.2f} ₺ ({t.get('for_person_name') or ''})": int(t["id"]) for t in txs}
					s_tx = ui.selectbox("Silinecek Kasa Kaydı", list(tx_opts.keys()), key="caf_del_tx_sel")
					if ui.button("Kasa Kaydını Sil", key="caf_del_tx_btn"):
						try:
							delete_cash_transaction(connect_db_fn, tx_opts[s_tx])
							ui.success("Kasa kaydı silindi.")
							ui.rerun()
						except ValueError as exc:
							ui.warning(str(exc))
		else:
			ui.caption("Bu dönem için henüz tahsilat veya teslim kaydı yok.")

	with t_diners:
		with ui.expander("➕ Revirden Öğrenci / Öğretmen / Personel / Veli Bağla veya Yeni Ekle", expanded=not bool(diners)):
			ac1, ac2 = ui.columns(2)
			with ac1:
				with connect_db_fn() as conn:
					stu_all = conn.execute(
						"""SELECT s.id, s.full_name, s.person_type, COALESCE(s.notes, '') AS revir_notes,
								  COALESCE(c.name, '—') AS cls
						   FROM students s LEFT JOIN classes c ON c.id=s.class_id
						   ORDER BY s.person_type, c.name, s.full_name"""
					).fetchall()
				linked_sids = {int(d["student_id"]) for d in all_diners_inc_inactive if d.get("student_id")}
				link_grp_flt = ui.selectbox("Kişi Grubu Filtresi", ["Tümü", *ALL_CAFETERIA_FEE_GROUPS], key="caf_link_grp_flt")
				link_opts: dict[str, int] = {}
				for r in stu_all:
					sid_i = int(r["id"])
					if sid_i in linked_sids:
						continue
					_, eff_t = _map_school_person_role(str(r["person_type"] or "Öğrenci"), str(r["revir_notes"] or ""))
					grp_r, eff_t = resolve_diner_role_group_and_title(person_type=str(r["person_type"] or ""), notes=str(r["revir_notes"] or ""))
					if link_grp_flt != "Tümü" and grp_r != link_grp_flt:
						continue
					dept_txt = r["cls"] if r["cls"] not in ("—", "Sivil / Diğer") else eff_t
					link_opts[f"{mask_fn(r['full_name'], 'name')} · {eff_t} ({dept_txt})"] = sid_i

				picked_links = ui.multiselect("Kayıtlı Kişi Seç (Öğrenci / Öğretmen / İdare / Personel / Veli)", list(link_opts.keys()), key="caf_link_stu_ms")
				link_meals = ui.number_input("Günlük Öğün Sayısı", min_value=1, max_value=3, value=def_meals_cnt, key="caf_link_meals")
				if ui.button("📥 Seçilenleri Yemek Listesine Ekle", type="primary", use_container_width=True, disabled=not picked_links, key="caf_btn_link_stu"):
					cnt_add = import_school_people_as_diners(connect_db_fn, [link_opts[k] for k in picked_links], daily_meals_count=int(link_meals))
					ui.success(f"✅ {cnt_add} kişi yemek yiyenler listesine eklendi.")
					ui.rerun()
			with ac2:
				with ui.form("caf_form_add_diner", clear_on_submit=True):
					fn_new = ui.text_input("Serbest Kişi Adı Soyadı*")
					r_new = ui.selectbox("Ana Statü", DINER_ROLE_TYPES)
					t_new = ui.selectbox("Meslek Grubu / Ünvan", ["(Statü ile Aynı)", *policy["available_titles"]])
					d_new = ui.text_input("Sınıf / Bölüm", placeholder="Örn: 3-A, Mutfak veya Veli")
					m_new = ui.number_input("Günlük Öğün", min_value=1, max_value=3, value=def_meals_cnt)
					ex_new = ui.checkbox("Ücretsiz / Burslu")
					if ui.form_submit_button("➕ Listeye Ekle", use_container_width=True):
						if not clean_name_valid(fn_new):
							ui.warning("Ad soyad yazın.")
						else:
							final_title = r_new if t_new == "(Statü ile Aynı)" else t_new
							upsert_diner(
								connect_db_fn,
								full_name=fn_new,
								role_type=r_new,
								role_title=final_title,
								class_or_dept=d_new,
								daily_meals_count=int(m_new),
								fee_exempt=ex_new,
							)
							ui.success(f"✅ {fn_new} ({final_title}) yemek listesine eklendi.")
							ui.rerun()

		if diners:
			df_din = pd.DataFrame([
				{
					"Ad Soyad": mask_fn(d["full_name"], "name"),
					"Ana Grup": d.get("fee_group") or "—",
					"Ünvan / Meslek": d.get("effective_role_title") or d.get("role_title") or d["role_type"],
					"Sınıf/Birim": d.get("class_or_dept") or "—",
					"Günlük Öğün": d["daily_meals_count"],
					"Tahsilat Durumu": (
						"🟡 Muaf (Burslu)"
						if (d.get("fee_exempt") or d["role_type"] == "Burslu / Ücretsiz")
						else ("✅ Tahsilata Açık" if is_diner_fee_eligible(d, policy) else "⛔ Ayar Dışı")
					),
					"Bilinen Alerji": d.get("revir_allergies") or d.get("allergies_override") or "—",
				}
				for d in diners
			])
			ui.dataframe(df_din, hide_index=True, use_container_width=True)
			with ui.expander("⏸️ Aboneyi Pasife Al (Geçmişi Korur) / Kalıcı Sil"):
				d_del_map = {f"#{d['id']} — {mask_fn(d['full_name'], 'name')} ({d.get('effective_role_title') or d['role_type']})": int(d["id"]) for d in diners}
				sel_dd = ui.selectbox("İşlem Yapılacak Abone", list(d_del_map.keys()), key="caf_del_diner_sel")
				d_act1, d_act2 = ui.columns(2)
				with d_act1:
					if ui.button("⏸️ Aboneliği Pasife Al (Önerilen)", type="primary", use_container_width=True, key="caf_deact_diner_btn"):
						deactivate_diner_by_id(connect_db_fn, d_del_map[sel_dd])
						ui.success("Abone pasife alındı; önceki ay tahakkuk ve tahsilat geçmişi korundu.")
						ui.rerun()
				with d_act2:
					if ui.button("🗑️ Kaydı Kalıcı Sil (Hareketsizler)", type="secondary", use_container_width=True, key="caf_del_diner_btn"):
						try:
							delete_diner_by_id(connect_db_fn, d_del_map[sel_dd], force=False)
							ui.success("Abone kalıcı olarak silindi.")
							ui.rerun()
						except Exception as exc:
							ui.warning(str(exc))

		if inactive_diners:
			with ui.expander(f"♻️ Pasif / Ayrılan Aboneler ({len(inactive_diners)})"):
				in_opts = {f"#{d['id']} — {mask_fn(d['full_name'], 'name')} (Bitiş: {d.get('end_date') or '—'})": int(d["id"]) for d in inactive_diners}
				sel_react = ui.selectbox("Tekrar Aktifleştirilecek Kişi", list(in_opts.keys()), key="caf_react_sel")
				if ui.button("▶ Tekrar Aktif Listeye Al", key="caf_react_btn"):
					reactivate_diner_by_id(connect_db_fn, in_opts[sel_react])
					ui.success("Abone yeniden aktifleştirildi.")
					ui.rerun()

	with t_fees:
		days_info = get_month_workdays_info(connect_db_fn, sel_ym)
		auto_wd = sum(1 for d in days_info if d.get("is_workday"))
		fc1, fc2, fc3, fc4, fc5, fc6 = ui.columns([1.1, 1.1, 1.1, 0.9, 1.1, 1.1])
		stu_price = fc1.number_input("Öğrenci Öğün (₺)", min_value=0.0, step=5.0, value=policy["student_price"], key="caf_fee_stu_p")
		stf_price = fc2.number_input("Öğretmen/Personel Öğün (₺)", min_value=0.0, step=5.0, value=policy["staff_price"], key="caf_fee_stf_p")
		gst_price = fc3.number_input("Veli/Misafir Öğün (₺)", min_value=0.0, step=5.0, value=policy["guest_price"], key="caf_fee_gst_p")
		wd_override = fc4.number_input("İş Günü", min_value=0, max_value=31, value=auto_wd, key="caf_fee_wd_inp")
		with fc5:
			ui.markdown("<div style='height:18px'></div>", unsafe_allow_html=True)
			if ui.button("🧮 Ücretleri Hesapla", type="primary", use_container_width=True, key="caf_btn_calc_fees"):
				try:
					n_f = generate_or_refresh_monthly_fees(
						connect_db_fn,
						sel_ym,
						student_meal_price=float(stu_price),
						staff_meal_price=float(stf_price),
						guest_meal_price=float(gst_price),
						workdays_override=int(wd_override),
					)
					ui.success(f"✅ {n_f} kişi için {int(wd_override)} iş günü üzerinden {_fmt_ym(sel_ym)} ücretleri hesaplandı.")
					ui.rerun()
				except ValueError as exc:
					ui.warning(str(exc))
		with fc6:
			ui.markdown("<div style='height:18px'></div>", unsafe_allow_html=True)
			if ui.button("📲 Önceki Aydan Devir", type="secondary", use_container_width=True, key="caf_btn_carry_fwd", disabled=not bool(cash["balances"])):
				try:
					yy_f, mm_f = int(sel_ym[:4]), int(sel_ym[5:7])
					py_f, pm_f = (yy_f - 1, 12) if mm_f == 1 else (yy_f, mm_f - 1)
					prev_ym_s = f"{py_f:04d}-{pm_f:02d}"
					cf_n = carry_forward_unpaid_balances(connect_db_fn, prev_ym_s, sel_ym)
					ui.success(f"✅ {_fmt_ym(prev_ym_s)} döneminden {cf_n} kişinin kalan bakiyesi devredildi.")
					ui.rerun()
				except ValueError as exc:
					ui.warning(str(exc))

		if cash["balances"]:
			df_bal = pd.DataFrame([
				{
					"fee_id": int(b["id"]),
					"Ad Soyad": mask_fn(b["full_name"], "name"),
					"Ünvan / Meslek": b.get("effective_role_title") or b["role_type"],
					"Sınıf/Birim": b.get("class_or_dept") or "—",
					"Planlı Gün": int(b["planned_days"]),
					"Günlük Öğün": int(b["meals_per_day"]),
					"Öğün (₺)": float(b["unit_meal_price"]),
					"Devreden (₺)": float(b.get("carry_forward_debt") or 0.0),
					"İndirim (₺)": float(b["discount_or_adjustment"]),
					"Beklenen (₺)": float(b["expected_amount"]),
					"Ödenen (₺)": float(b["paid_amount"]),
					"Kalan (₺)": float(b["remaining_amount"]),
					"Son Getiren": mask_fn(b.get("last_delivered_by") or "—", "name") if b.get("last_delivered_by") else "—",
					"Durum": b["status_label"],
				}
				for b in cash["balances"]
			])
			ed_bal = ui.data_editor(
				df_bal,
				hide_index=True,
				use_container_width=True,
				key="caf_fees_editor",
				column_config={
					"fee_id": None,
					"Ad Soyad": ui.column_config.TextColumn("Ad Soyad", disabled=True),
					"Ünvan / Meslek": ui.column_config.TextColumn("Ünvan / Meslek", disabled=True),
					"Sınıf/Birim": ui.column_config.TextColumn("Sınıf/Birim", disabled=True),
					"Planlı Gün": ui.column_config.NumberColumn("Katılım Günü", min_value=0, max_value=31, step=1),
					"Günlük Öğün": ui.column_config.NumberColumn("Öğün", min_value=1, max_value=10, step=1),
					"Öğün (₺)": ui.column_config.NumberColumn("Öğün (₺)", min_value=0.0, step=5.0),
					"Devreden (₺)": ui.column_config.NumberColumn("Devreden (₺)", step=10.0),
					"İndirim (₺)": ui.column_config.NumberColumn("İndirim (₺)", step=10.0),
					"Beklenen (₺)": ui.column_config.NumberColumn("Beklenen (₺)", disabled=True),
					"Ödenen (₺)": ui.column_config.NumberColumn("Ödenen (₺)", disabled=True),
					"Kalan (₺)": ui.column_config.NumberColumn("Kalan (₺)", disabled=True),
					"Son Getiren": ui.column_config.TextColumn("Son Getiren", disabled=True),
					"Durum": ui.column_config.TextColumn("Durum", disabled=True),
				},
			)
			if ui.button("💾 Gün / Devir / Ücret Düzeltmelerini Kaydet", type="secondary", use_container_width=True, key="caf_btn_save_fee_edits"):
				try:
					for _, r_f in ed_bal.iterrows():
						update_monthly_fee_row(
							connect_db_fn,
							int(r_f["fee_id"]),
							planned_days=int(r_f["Planlı Gün"]),
							meals_per_day=int(r_f["Günlük Öğün"]),
							unit_meal_price=float(r_f["Öğün (₺)"]),
							discount_or_adjustment=float(r_f["İndirim (₺)"]),
							carry_forward_debt=float(r_f["Devreden (₺)"]),
						)
					ui.success("✅ Kişi bazlı katılım günü, devir ve ücret düzeltmeleri güncellendi.")
					ui.rerun()
				except ValueError as exc:
					ui.warning(str(exc))
		else:
			ui.info(f"{_fmt_ym(sel_ym)} için henüz aylık aidat oluşturulmamış. '🧑‍🎓 Yemek Yiyenler & Aboneler' sekmesinden kişi ekleyin veya doğrudan '🧮 Ücretleri Hesapla' butonuna basın.")

	with t_budget:
		pnl = get_budget_and_pnl_summary(connect_db_fn, sel_ym)
		ui.markdown(f"#### 📊 {_fmt_ym(sel_ym)} ve Genel Yemekhane Gelir – Gider Bütçe Dengesi")
		b1, b2, b3, b4 = ui.columns(4)
		b1.metric("Tahsil Edilen Gelir", f"{pnl['month_collected']:,.2f} ₺", delta=f"Tahsilat Oranı: %{pnl['collection_rate_pct']}")
		b2.metric("Mutfak / Ürün Gideri", f"{pnl['month_expenses']:,.2f} ₺", delta=f"Vadeli: {pnl['month_pending_expenses']:,.2f} ₺" if pnl["month_pending_expenses"] else "Tamamı Ödendi")
		b3.metric("Aylık Net Fark (Gelir - Gider)", f"{pnl['month_net_cash_vs_exp']:,.2f} ₺")
		b4.metric("Genel Tüm Zamanlar Net Bütçe", f"{pnl['all_time_net_vs_exp']:,.2f} ₺")

		ui.bar_chart({
			"Aylık Beklenen Aidat": pnl["month_expected"],
			"Aylık Tahsilat": pnl["month_collected"],
			"Aylık Fatura Gideri": pnl["month_expenses"],
		})

		if is_on:
			with ui.expander("🤖 Gemini AI Mali Analiz, Enflasyon Uyarısı & KVKK-Uyumlu Veli Hatırlatma Şablonu"):
				if ui.button("✨ Aylık Bütçe & Fiyat Artışlarını AI ile Analiz Et", type="primary", key="caf_btn_ai_fin"):
					unpaid_s = [
						{"class_or_dept": b.get("class_or_dept"), "role": b.get("effective_role_title") or b["role_type"], "remaining_tl": b["remaining_amount"], "status": b["status_label"]}
						for b in cash["balances"]
						if float(b.get("remaining_amount") or 0) > 0
					]
					inf_s = get_ingredient_price_inflation(connect_db_fn)
					with ui.spinner("Gemini AI gelir-gider dengesi ve fiyat trendlerini yorumluyor..."):
						ok_f, res_f, used_f = gai.analyze_cafeteria_finances_and_inflation_with_gemini(
							api_key=api_key,
							model=model,
							year_month=sel_ym,
							budget_summary=pnl,
							price_changes=inf_s,
							unpaid_summary=unpaid_s,
						)
					if ok_f:
						ui.session_state["caf_ai_fin_res"] = res_f
						ui.success(f"✅ Mali analiz tamamlandı ({used_f}).")
					else:
						ui.error(f"AI analiz hatası: {(res_f or {}).get('error', 'Yanıt alınamadı')}")

				f_res = ui.session_state.get("caf_ai_fin_res")
				if isinstance(f_res, dict) and f_res.get("executive_summary"):
					ui.info(str(f_res["executive_summary"]))
					for al_f in (f_res.get("inflation_alerts") or []):
						ui.warning(f"📈 {al_f}")
					for cs_f in (f_res.get("cost_saving_actions") or []):
						ui.caption(f"💡 {cs_f}")
					if f_res.get("parent_reminder_template"):
						ui.text_area("📩 Örnek Veli Aidat Hatırlatma Mesajı (Kopyalanabilir)", value=str(f_res["parent_reminder_template"]), height=100, key="caf_ai_rem_tmpl")


def render_cafeteria_settings_panel(ctx_api: dict[str, Any], app_cfg: dict[str, str], *, key_prefix: str = "caf") -> None:
	"""Merkezi Ayarlar ve Yemekhane sayfasında paylaşılan Yemekhane ayar paneli."""
	connect_db_fn = ctx_api["connect_db"]
	save_cfg_fn = ctx_api.get("save_app_settings")
	sched = parse_service_schedule_from_cfg(app_cfg)
	kp = str(key_prefix or "caf").strip() or "caf"

	with ui.container(border=True):
		ui.markdown("#### 🍽️ Çalışma Düzeni, Öğün Saatleri, Ramazan Modu & İmzalar")
		try:
			import school_calendar as scal
			all_prov_names = sorted(scal.TR_PROVINCE_COORDS.keys())
		except Exception:
			all_prov_names = ["Ankara", "İstanbul", "İzmir"]
		auto_prov_lbl = f"Kurum İli (Otomatik - {resolve_province_name(app_cfg.get('default_province') or 'Ankara')})"
		prov_choices = [auto_prov_lbl] + all_prov_names
		cur_ram_prov = str(app_cfg.get("cafeteria_ramazan_province") or "").strip()
		cur_prov_val = cur_ram_prov if cur_ram_prov in all_prov_names else auto_prov_lbl

		with ui.form(f"{kp}_form_settings"):
			wd_name_to_idx = {TR_WEEKDAYS_SHORT[i]: i for i in range(7)}
			default_wd_names = [TR_WEEKDAYS_SHORT[i] for i in sorted(sched["weekdays_set"])]

			hs1, hs2 = ui.columns([1.0, 2.2])
			days_pw_in = hs1.number_input("Haftada Kaç Gün Yemek Çıkıyor?", min_value=1, max_value=7, step=1, value=sched["days_per_week"], key=f"{kp}_days_pw")
			sel_wds_in = hs2.multiselect("Yemek Çıkan Günler", list(wd_name_to_idx.keys()), default=default_wd_names, key=f"{kp}_wds")

			hs3, hs4 = ui.columns([1.0, 2.2])
			cfg_slot_pool = list(dict.fromkeys(list(sched["available_slots"]) + [s for s in ALL_MEAL_SLOTS if s not in sched.get("slot_renames", {})]))
			meals_pd_in = hs3.number_input("Günde Kaç Öğün Yemek Çıkıyor?", min_value=1, max_value=10, step=1, value=sched["meals_per_day"], key=f"{kp}_meals_pd")
			sel_slots_in = hs4.multiselect(
				"Aktif Yemek Öğünleri (Özel öğünleriniz ve Ramazan İftar/Sahur dahil)",
				cfg_slot_pool,
				default=[s for s in sched["active_meal_slots"] if s in cfg_slot_pool],
				key=f"{kp}_slots",
			)

			bkf_disp = sched.get("slot_renames", {}).get("Sabah Kahvaltısı", "Sabah Kahvaltısı")
			lun_disp = sched.get("slot_renames", {}).get("Öğle Yemeği", "Öğle Yemeği")
			snk_disp = sched.get("slot_renames", {}).get("İkindi Ara Öğünü", "İkindi Ara Öğünü")
			din_disp = sched.get("slot_renames", {}).get("Akşam Yemeği", "Akşam Yemeği")
			std_time_inputs: dict[str, tuple[str, str, str]] = {}
			std_items = list(_MEAL_TIME_SETTING_KEYS.items())
			tm_cols = ui.columns(3)
			for idx_tm, (orig_sl_k, (cfg_tm_k, def_tm_v)) in enumerate(std_items):
				disp_sl_k = sched.get("slot_renames", {}).get(orig_sl_k, orig_sl_k)
				cur_tm_s = sched["meal_times"].get(disp_sl_k, def_tm_v)
				inp_val = tm_cols[idx_tm % 3].text_input(
					f"{disp_sl_k} Saati",
					value=cur_tm_s,
					placeholder=def_tm_v,
					key=f"{kp}_tm_{cfg_tm_k}",
				)
				std_time_inputs[orig_sl_k] = (cfg_tm_k, def_tm_v, inp_val)

			rm1, rm2 = ui.columns([1.5, 1.5], vertical_alignment="center")
			ram_on_in = rm1.checkbox("🌙 Ramazan Modu Aktif (Menüye İl Bazlı İftar ve Sahur Saatlerini İşle)", value=sched["ramazan_mode"], key=f"{kp}_ram_on")
			ram_prov_in = rm2.selectbox("İftar & Sahur İçin İl Seçimi", prov_choices, index=prov_choices.index(cur_prov_val) if cur_prov_val in prov_choices else 0, key=f"{kp}_ram_prov")

			if sched["ramazan_mode"]:
				today_rt = get_ramazan_times_for_dates(connect_db_fn, sched["ramazan_province"], [date.today().isoformat()]).get(date.today().isoformat(), {})
				if today_rt:
					ui.info(f"🌙 **{sched['ramazan_province']} Bugünkü Vakitler ({date.today().isoformat()}):** Sahur (İmsak): **{today_rt.get('sahur')}** · İftar (Akşam): **{today_rt.get('iftar')}** _({today_rt.get('source')})_")

			ui.markdown("---")
			(s1_def_r, s1_def_n), (s2_def_r, s2_def_n), (s3_def_r, s3_def_n) = resolve_menu_signer_slots(app_cfg)
			tone_choices = list(MENU_COLOR_TONE_PRESETS.keys())
			cur_tone = str(app_cfg.get("cafeteria_menu_color_tone") or DEFAULT_MENU_COLOR_TONE).strip()
			if cur_tone not in MENU_COLOR_TONE_PRESETS:
				cur_tone = DEFAULT_MENU_COLOR_TONE

			cfg_fp = json.dumps([s1_def_r, s1_def_n, s2_def_r, s2_def_n, s3_def_r, s3_def_n, cur_tone], ensure_ascii=False)
			if ui.session_state.get(f"{kp}_cfg_form_fp") != cfg_fp:
				ui.session_state[f"{kp}_cfg_form_fp"] = cfg_fp
				ui.session_state[f"{kp}_cfg_s1_r"] = s1_def_r
				ui.session_state[f"{kp}_cfg_s1_n"] = s1_def_n
				ui.session_state[f"{kp}_cfg_s2_r"] = s2_def_r
				ui.session_state[f"{kp}_cfg_s2_n"] = s2_def_n
				ui.session_state[f"{kp}_cfg_s3_r"] = s3_def_r
				ui.session_state[f"{kp}_cfg_s3_n"] = s3_def_n
				ui.session_state[f"{kp}_cfg_menu_tone"] = cur_tone

			ct1, ct2, ct3 = ui.columns([1.2, 0.9, 0.9], vertical_alignment="center")
			tone_in = ct1.selectbox("🎨 Menü Çıktısı Renk Tonu", tone_choices, index=tone_choices.index(cur_tone), key=f"{kp}_cfg_menu_tone")
			def_stu_p = ct2.number_input("Varsayılan Öğrenci Öğün Ücreti (₺)", min_value=0.0, step=5.0, value=_safe_float(app_cfg.get("cafeteria_default_meal_price"), 75.0), key=f"{kp}_def_stu_p")
			def_stf_p = ct3.number_input("Varsayılan Öğretmen/Personel Öğün Ücreti (₺)", min_value=0.0, step=5.0, value=_safe_float(app_cfg.get("cafeteria_default_staff_price"), 90.0), key=f"{kp}_def_stf_p")

			# Seçili renk tonunun canlı mini önizlemesi
			sw_items = []
			for wk_i in range(4):
				pal_w = get_week_palette_pair(wk_i, color_tone=tone_in)
				sw_items.append(
					f"<span style='display:inline-flex;align-items:center;gap:3px;font-size:11px;padding:2px 6px;border:1px solid #cbd5e1;border-radius:5px;'>"
					f"<span style='width:12px;height:12px;border-radius:2px;background:{pal_w['light']};border:1px solid #94a3b8;'></span>"
					f"<span style='width:12px;height:12px;border-radius:2px;background:{pal_w['dark']};border:1px solid #94a3b8;'></span>"
					f"{wk_i + 1}. Hft</span>"
				)
			ui.markdown(f"<div style='display:flex;flex-wrap:wrap;gap:6px;margin:-4px 0 6px 0;'>{''.join(sw_items)}</div>", unsafe_allow_html=True)

			sg1, sg2, sg3 = ui.columns(3)
			s1_r = sg1.text_input("1. İmzacı Ünvan (Sol)", value=s1_def_r, key=f"{kp}_cfg_s1_r")
			s1_n = sg1.text_input("1. İmzacı Ad Soyad (Sol)", value=s1_def_n, key=f"{kp}_cfg_s1_n")
			s2_r = sg2.text_input("2. İmzacı Ünvan (Orta — boş bırakılırsa 2 imza)", value=s2_def_r, key=f"{kp}_cfg_s2_r")
			s2_n = sg2.text_input("2. İmzacı Ad Soyad (Orta)", value=s2_def_n, key=f"{kp}_cfg_s2_n")
			s3_r = sg3.text_input("3. İmzacı Ünvan (Sağ)", value=s3_def_r, key=f"{kp}_cfg_s3_r")
			s3_n = sg3.text_input("3. İmzacı Ad Soyad (Sağ)", value=s3_def_n, key=f"{kp}_cfg_s3_n")
			b_note_in = ui.text_input(
				"A4 Menü Alt Bilgi Notu (Opsiyonel — boş bırakılırsa standart alerji/revir uyarısı yazılır)",
				value=app_cfg.get("cafeteria_board_note", ""),
				placeholder="* Gıda alerjisi / özel diyeti olan öğrencilerimiz için revirle koordineli sunum yapılır.",
				key=f"{kp}_b_note",
			)

			if ui.form_submit_button("💾 Yemekhane Ayarlarını Kaydet", type="primary", use_container_width=True) and callable(save_cfg_fn):
				picked_wd_idxs = sorted(wd_name_to_idx[n] for n in sel_wds_in if n in wd_name_to_idx)
				if set(picked_wd_idxs) != sched["weekdays_set"] and picked_wd_idxs:
					chosen_wd_idxs = picked_wd_idxs
					final_days_pw = len(chosen_wd_idxs)
				elif int(days_pw_in) != sched["days_per_week"] or not picked_wd_idxs:
					final_days_pw = max(1, min(7, int(days_pw_in)))
					chosen_wd_idxs = list(range(final_days_pw))
				else:
					chosen_wd_idxs = picked_wd_idxs
					final_days_pw = len(chosen_wd_idxs)

				picked_slots = [s for s in sel_slots_in if s in cfg_slot_pool]
				if picked_slots != sched["active_meal_slots"] and picked_slots:
					chosen_slots = picked_slots
					final_meals_pd = len(chosen_slots)
				elif int(meals_pd_in) != sched["meals_per_day"] or not picked_slots:
					final_meals_pd = max(1, min(10, int(meals_pd_in)))
					if final_meals_pd == 1:
						chosen_slots = [lun_disp]
					elif final_meals_pd == 2:
						chosen_slots = [bkf_disp, lun_disp]
					elif final_meals_pd == 3:
						chosen_slots = [bkf_disp, lun_disp, snk_disp]
					elif final_meals_pd == 4:
						chosen_slots = [bkf_disp, lun_disp, snk_disp, din_disp]
					else:
						chosen_slots = cfg_slot_pool[:final_meals_pd]
				else:
					chosen_slots = picked_slots
					final_meals_pd = len(chosen_slots)

				prov_to_save = "" if ram_prov_in == auto_prov_lbl else ram_prov_in
				extra_tm_upd = dict(parse_custom_meal_slots_config(app_cfg).get("extra_times") or {})
				tm_cfg_updates: dict[str, str] = {}
				for orig_sl_k, (cfg_tm_k, def_tm_v, inp_val) in std_time_inputs.items():
					clean_tm_v = str(inp_val or "").strip() or def_tm_v
					tm_cfg_updates[cfg_tm_k] = clean_tm_v
					disp_sl_k = sched.get("slot_renames", {}).get(orig_sl_k, orig_sl_k)
					if disp_sl_k != orig_sl_k:
						extra_tm_upd[disp_sl_k] = clean_tm_v
				save_cfg_fn({
					"cafeteria_service_days_per_week": str(final_days_pw),
					"cafeteria_service_weekdays": ",".join(str(i) for i in chosen_wd_idxs),
					"cafeteria_meals_per_day": str(final_meals_pd),
					"cafeteria_active_meal_slots": ",".join(chosen_slots),
					**tm_cfg_updates,
					"cafeteria_slot_times_json": json.dumps(extra_tm_upd, ensure_ascii=False),
					"cafeteria_ramazan_mode": "1" if ram_on_in else "0",
					"cafeteria_ramazan_province": prov_to_save,
					"cafeteria_menu_color_tone": tone_in,
					"cafeteria_default_meal_price": str(def_stu_p),
					"cafeteria_default_staff_price": str(def_stf_p),
					"cafeteria_sig1_role": s1_r.strip(),
					"cafeteria_sig1_name": s1_n.strip(),
					"cafeteria_sig2_role": s2_r.strip(),
					"cafeteria_sig2_name": s2_n.strip(),
					"cafeteria_sig3_role": s3_r.strip(),
					"cafeteria_sig3_name": s3_n.strip(),
					"cafeteria_sigs_customized": "1",
					"cafeteria_board_note": b_note_in.strip(),
				})
				ui.session_state.pop("caf_menu_active_slots", None)
				ui.session_state.pop("caf_cfg_form_fp", None)
				ui.session_state.pop("cfg_caf_cfg_form_fp", None)
				if callable(ctx_api.get("clear_all_data_caches")):
					ctx_api["clear_all_data_caches"]()
				ui.success("✅ Yemekhane çalışma düzeni, Ramazan modu, renk tonu, yemek saatleri ve imza ayarları kaydedildi.")
				ui.rerun()

	_render_meal_slot_manager_expander(ctx_api, app_cfg, sched, key_prefix=f"{kp}_slotmgr", expanded=False)

	fee_policy = parse_fee_collection_policy(app_cfg)
	with ui.container(border=True):
		ui.markdown("#### 💰 Ücret Tahsilatı Yapılacak Gruplar, Meslek Grupları & Ünvanlar")
		ui.caption("Ücret Tahsilatı ekranında hangi grup, meslek ve ünvanların isimlerinin listeleneceğini seçin. Seçilmeyen grup ve muaf/hariç ünvanlar tahsilat ekranında gösterilmez.")

		fp_c1, fp_c2, fp_c3 = ui.columns(3)
		with fp_c1:
			if ui.button("🌐 Tüm Okul Gruplarından Al", key=f"{kp}_fee_preset_all", use_container_width=True) and callable(save_cfg_fn):
				save_cfg_fn({
					"cafeteria_fee_scope_configured": "1",
					"cafeteria_fee_groups": json.dumps(ALL_CAFETERIA_FEE_GROUPS, ensure_ascii=False),
					"cafeteria_fee_included_titles": "[]",
					"cafeteria_fee_excluded_titles": "[]",
				})
				ui.session_state.pop(f"{kp}_fee_policy_fp", None)
				if callable(ctx_api.get("clear_all_data_caches")):
					ctx_api["clear_all_data_caches"]()
				ui.success("✅ Tüm okul grupları tahsilat kapsamına alındı.")
				ui.rerun()
		with fp_c2:
			if ui.button("🎓👩‍🏫 Yalnız Öğrenci + Öğretmen", key=f"{kp}_fee_preset_stu_tch", use_container_width=True) and callable(save_cfg_fn):
				save_cfg_fn({
					"cafeteria_fee_scope_configured": "1",
					"cafeteria_fee_groups": json.dumps(["🎓 Öğrenciler", "👩‍🏫 Öğretmenler"], ensure_ascii=False),
					"cafeteria_fee_included_titles": "[]",
					"cafeteria_fee_excluded_titles": "[]",
				})
				ui.session_state.pop(f"{kp}_fee_policy_fp", None)
				if callable(ctx_api.get("clear_all_data_caches")):
					ctx_api["clear_all_data_caches"]()
				ui.success("✅ Tahsilat kapsamı yalnızca Öğrenciler ve Öğretmenler olarak ayarlandı.")
				ui.rerun()
		with fp_c3:
			if ui.button("🎓 Yalnızca Öğrenciler", key=f"{kp}_fee_preset_stu", use_container_width=True) and callable(save_cfg_fn):
				save_cfg_fn({
					"cafeteria_fee_scope_configured": "1",
					"cafeteria_fee_groups": json.dumps(["🎓 Öğrenciler"], ensure_ascii=False),
					"cafeteria_fee_included_titles": "[]",
					"cafeteria_fee_excluded_titles": "[]",
				})
				ui.session_state.pop(f"{kp}_fee_policy_fp", None)
				if callable(ctx_api.get("clear_all_data_caches")):
					ctx_api["clear_all_data_caches"]()
				ui.success("✅ Tahsilat kapsamı yalnızca Öğrenciler olarak ayarlandı.")
				ui.rerun()

		pol_fp = json.dumps([
			fee_policy["eligible_groups"],
			fee_policy["included_titles"],
			fee_policy["excluded_titles"],
			fee_policy["custom_titles"],
			fee_policy["include_student_guardians"],
			fee_policy["student_price"],
			fee_policy["staff_price"],
			fee_policy["guest_price"],
		], ensure_ascii=False)
		if ui.session_state.get(f"{kp}_fee_policy_fp") != pol_fp:
			ui.session_state[f"{kp}_fee_policy_fp"] = pol_fp
			ui.session_state[f"{kp}_fee_groups"] = list(fee_policy["eligible_groups"])
			ui.session_state[f"{kp}_fee_inc_titles"] = list(fee_policy["included_titles"])
			ui.session_state[f"{kp}_fee_exc_titles"] = list(fee_policy["excluded_titles"])
			ui.session_state[f"{kp}_fee_custom_titles"] = ", ".join(fee_policy["custom_titles"])
			ui.session_state[f"{kp}_fee_inc_guard"] = bool(fee_policy["include_student_guardians"])

		with ui.form(f"{kp}_form_fee_policy"):
			sel_fee_groups = ui.multiselect(
				"Ücret Tahsil Edilecek Ana Gruplar (Öğrenciler, Öğretmenler, İdare, Memur, Personel, Veliler)",
				ALL_CAFETERIA_FEE_GROUPS,
				default=fee_policy["eligible_groups"],
				key=f"{kp}_fee_groups",
			)
			tt1, tt2 = ui.columns(2)
			with tt1:
				sel_inc_titles = ui.multiselect(
					"➕ Ek Olarak Dahil Edilecek Meslek / Ünvanlar",
					fee_policy["available_titles"],
					default=[t for t in fee_policy["included_titles"] if t in fee_policy["available_titles"]],
					key=f"{kp}_fee_inc_titles",
					help="Ana grubu seçili olmasa bile ücreti alınacak tekil meslek ve ünvanlar (ör. yalnız Müdür Yardımcısı veya Hizmetli).",
				)
			with tt2:
				sel_exc_titles = ui.multiselect(
					"⛔ Hariç / Ücretsiz Tutulacak Meslek / Ünvanlar",
					fee_policy["available_titles"],
					default=[t for t in fee_policy["excluded_titles"] if t in fee_policy["available_titles"]],
					key=f"{kp}_fee_exc_titles",
					help="Ana grubu seçili olduğu halde tahsilat dışında bırakılacak ünvanlar (ör. Stajyer, Aşçı / Mutfak Personeli).",
				)

			custom_titles_in = ui.text_input(
				"🏷️ Özel Meslek / Ünvan Ekle (Virgülle ayırın)",
				value=", ".join(fee_policy["custom_titles"]),
				placeholder="Örn: Etüt Öğretmeni, Rehber Öğrenci Velisi, Özel Şoför",
				key=f"{kp}_fee_custom_titles",
			)
			pr1, pr2, pr3 = ui.columns(3)
			fp_stu_p = pr1.number_input("Öğrenci Öğün Ücreti (₺)", min_value=0.0, step=5.0, value=fee_policy["student_price"], key=f"{kp}_fp_stu_p")
			fp_stf_p = pr2.number_input("Öğretmen / Yönetim / Personel Öğün (₺)", min_value=0.0, step=5.0, value=fee_policy["staff_price"], key=f"{kp}_fp_stf_p")
			fp_gst_p = pr3.number_input("Veli / Misafir Öğün Ücreti (₺)", min_value=0.0, step=5.0, value=fee_policy["guest_price"], key=f"{kp}_fp_gst_p")

			inc_guard_chk = ui.checkbox(
				"👨‍👩‍👧 'Veliler & Misafirler' grubu açıkken öğrenci kayıtlarındaki Veli Adı kişilerini tahsilat listesine dahil et",
				value=fee_policy["include_student_guardians"],
				key=f"{kp}_fee_inc_guard",
			)

			if ui.form_submit_button("💾 Tahsilat Gruplarını & Ünvan Ayarlarını Kaydet", type="primary", use_container_width=True) and callable(save_cfg_fn):
				clean_custom = _parse_str_list_setting(custom_titles_in)
				save_cfg_fn({
					"cafeteria_fee_scope_configured": "1",
					"cafeteria_fee_groups": json.dumps(list(sel_fee_groups), ensure_ascii=False),
					"cafeteria_fee_included_titles": json.dumps(list(sel_inc_titles), ensure_ascii=False),
					"cafeteria_fee_excluded_titles": json.dumps(list(sel_exc_titles), ensure_ascii=False),
					"cafeteria_fee_custom_titles": ", ".join(clean_custom),
					"cafeteria_include_student_guardians": "1" if inc_guard_chk else "0",
					"cafeteria_default_meal_price": str(fp_stu_p),
					"cafeteria_default_staff_price": str(fp_stf_p),
					"cafeteria_default_guest_price": str(fp_gst_p),
				})
				ui.session_state.pop(f"{kp}_fee_policy_fp", None)
				ui.session_state.pop("caf_cfg_form_fp", None)
				ui.session_state.pop("cfg_caf_cfg_form_fp", None)
				if callable(ctx_api.get("clear_all_data_caches")):
					ctx_api["clear_all_data_caches"]()
				ui.success("✅ Ücret tahsilatı yapılacak gruplar, meslek/ünvan filtreleri ve tarifeler kaydedildi.")
				ui.rerun()

		with ui.expander("📋 Kayıtlı Grup → Meslek / Ünvan Kataloğu", expanded=False):
			for grp_lbl, grp_items in CAFETERIA_FEE_GROUP_CATALOG.items():
				ui.caption(f"**{grp_lbl}:** {', '.join(grp_items)}")

	with ui.expander("🏫 A4 Menü İçin Resmi Okul Logosu / Mühür Yükle (PNG/JPG)", expanded=False):
		has_logo = bool(str(app_cfg.get("cafeteria_school_logo_b64") or "").strip())
		if has_logo:
			ui.info("✅ Kayıtlı okul logosu mevcut (A4 Word ve HTML çıktılarında otomatik gösterilir).")
		up_logo = ui.file_uploader("Logo Dosyası Seç (.png, .jpg)", type=["png", "jpg", "jpeg"], key=f"{kp}_logo_up")
		lg_c1, lg_c2 = ui.columns(2)
		with lg_c1:
			if ui.button("🖼️ Logoyu Kaydet", disabled=up_logo is None, use_container_width=True, key=f"{kp}_btn_save_logo") and callable(save_cfg_fn) and up_logo is not None:
				b64_logo = base64.b64encode(up_logo.getvalue()).decode("ascii")
				save_cfg_fn({"cafeteria_school_logo_b64": b64_logo})
				if callable(ctx_api.get("clear_all_data_caches")):
					ctx_api["clear_all_data_caches"]()
				ui.success("✅ Okul logosu kaydedildi.")
				ui.rerun()
		with lg_c2:
			if has_logo and ui.button("🗑️ Logoyu Kaldır", type="secondary", use_container_width=True, key=f"{kp}_btn_del_logo") and callable(save_cfg_fn):
				save_cfg_fn({"cafeteria_school_logo_b64": ""})
				if callable(ctx_api.get("clear_all_data_caches")):
					ctx_api["clear_all_data_caches"]()
				ui.success("Logo kaldırıldı.")
				ui.rerun()


def _render_tab_settings_and_exports(ctx_api: dict[str, Any], sel_ym: str, app_cfg: dict[str, str]) -> None:
	connect_db_fn = ctx_api["connect_db"]
	ui.markdown("### ⚙️ Yemekhane Ayarları & Toplu Excel Çıktısı")
	render_cafeteria_settings_panel(ctx_api, app_cfg, key_prefix="caf")

	ui.markdown("---")
	ui.download_button(
		f"📊 {_fmt_ym(sel_ym)} Tüm Yemekhane Çalışma Kitabını İndir (.xlsx)",
		data=lambda: build_cafeteria_full_workbook_excel(connect_db_fn, sel_ym),
		file_name=f"Yemekhane_Tam_Rapor_{sel_ym}.xlsx",
		mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
		type="primary",
		use_container_width=True,
		key="caf_dl_full_xlsx",
	)


def clean_name_valid(val: Any) -> bool:
	return bool(str(val or "").strip())


def render_cafeteria_management_page(ctx_api: dict[str, Any]) -> None:
	"""🍽️ Yemekhane Yönetimi ana sayfasını 6 sekme ile oluşturur ve standart yemekleri varsayılan olarak hazırlar."""
	connect_db_fn = ctx_api["connect_db"]
	with connect_db_fn() as conn:
		ensure_cafeteria_tables(conn)
	seed_default_meb_dishes_to_bank(connect_db_fn, force_missing=False)

	app_cfg = ctx_api["get_app_settings"]()
	ym_opts, cur_ym = _month_options(connect_db_fn)
	sel_ym = ui.session_state.get("caf_global_sel_ym", cur_ym)
	if sel_ym not in ym_opts:
		sel_ym = cur_ym
		ui.session_state["caf_global_sel_ym"] = sel_ym

	ui.markdown("## 🍽️ Yemekhane, Menü Planlama, Gider & Kasa Yönetimi")
	ui.caption("Yemekler bankası (AI malzeme/kalori/alerjen), iş günü bazlı öğün planı, imzalı A4 çıktı, gelen ürün/fatura giderleri ve öğrenci/kasa muhasebesi.")

	tabs = ui.tabs([
		"🗓️ Menü Planlayıcı & A4 Çıktı",
		"🍲 Yemekler Bankası & AI Malzeme",
		"📚 Yemek Kütüphanesi",
		"🚚 Gelen Ürün & Giderler",
		"💵 Yemek Yiyenler & Kasa",
		"⚙️ Yemekhane Ayarları & Excel",
	], lazy=True)
	tabs.render(0, lambda: _render_tab_menu_planner(ctx_api, sel_ym, app_cfg, ym_opts))
	tabs.render(1, lambda: _render_tab_dishes(ctx_api))
	tabs.render(2, lambda: _render_tab_food_library(ctx_api))
	tabs.render(3, lambda: _render_tab_purchases_and_expenses(ctx_api, sel_ym, app_cfg))
	tabs.render(4, lambda: _render_tab_diners_and_cash(ctx_api, sel_ym, app_cfg))
	tabs.render(5, lambda: _render_tab_settings_and_exports(ctx_api, sel_ym, app_cfg))
