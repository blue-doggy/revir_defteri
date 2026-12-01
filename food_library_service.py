"""
Revir Defteri - Çoklu Kaynak Yemek ve Besin Kütüphanesi Servisi (food_library_service.py)

Kaynaklar:
1. Yerel Türk Mutfağı & Okul Yemekhanesi Standart Reçete Veri Seti (+ opsiyonel tr_food_library.json / .csv)
2. Open Food Facts API (User-Agent korumalı, güvenli None kontrollü)
3. USDA FoodData Central API (nutrientId 1008/1005/1003/1004 ayrıştırıcısı)
"""
from __future__ import annotations

import csv
import json
import os
import re
import sqlite3
import ssl
import urllib.error
import urllib.parse
import urllib.request
from datetime import datetime
from pathlib import Path
from typing import Any, Callable


API_ALLERGEN_TO_TR_MAP: dict[str, str] = {
	"en:gluten": "Gluten (Buğday/Arpa)",
	"en:wheat": "Gluten (Buğday/Arpa)",
	"en:barley": "Gluten (Buğday/Arpa)",
	"en:rye": "Gluten (Buğday/Arpa)",
	"en:oats": "Gluten (Buğday/Arpa)",
	"en:spelt": "Gluten (Buğday/Arpa)",
	"tr:gluten": "Gluten (Buğday/Arpa)",
	"en:milk": "Süt ve Süt Ürünleri (Laktoz)",
	"en:lactose": "Süt ve Süt Ürünleri (Laktoz)",
	"en:dairy": "Süt ve Süt Ürünleri (Laktoz)",
	"en:whey": "Süt ve Süt Ürünleri (Laktoz)",
	"en:casein": "Süt ve Süt Ürünleri (Laktoz)",
	"tr:sut": "Süt ve Süt Ürünleri (Laktoz)",
	"en:eggs": "Yumurta",
	"en:egg": "Yumurta",
	"tr:yumurta": "Yumurta",
	"en:peanuts": "Yer Fıstığı",
	"en:peanut": "Yer Fıstığı",
	"tr:yer-fistigi": "Yer Fıstığı",
	"en:nuts": "Sert Kabuklu Yemişler",
	"en:tree-nuts": "Sert Kabuklu Yemişler",
	"en:hazelnuts": "Sert Kabuklu Yemişler",
	"en:walnuts": "Sert Kabuklu Yemişler",
	"en:almonds": "Sert Kabuklu Yemişler",
	"en:pistachios": "Sert Kabuklu Yemişler",
	"en:cashews": "Sert Kabuklu Yemişler",
	"en:pecans": "Sert Kabuklu Yemişler",
	"en:soybeans": "Soya",
	"en:soy": "Soya",
	"en:soya": "Soya",
	"en:fish": "Balık",
	"en:crustaceans": "Kabuklular",
	"en:shrimp": "Kabuklular",
	"en:molluscs": "Yumuşakçalar",
	"en:sesame-seeds": "Susam",
	"en:sesame": "Susam",
	"en:mustard": "Hardal",
	"en:celery": "Kereviz",
	"en:lupin": "Acı Bakla",
	"en:sulphur-dioxide-and-sulphites": "Sülfit",
	"en:sulfites": "Sülfit",
	"en:sulphites": "Sülfit",
}

_INGREDIENT_ALLERGEN_KEYWORDS: list[tuple[str, tuple[str, ...]]] = [
	("Gluten (Buğday/Arpa)", ("wheat", "gluten", "barley", "rye", "spelt", "semolina", "buğday", "bugday", "arpa", "un ", "unu", "makarna", "şehriye", "sehriye", "bulgur", "yufka", "ekmek")),
	("Süt ve Süt Ürünleri (Laktoz)", ("milk", "dairy", "lactose", "cheese", "butter", "yogurt", "yoghurt", "whey", "casein", "cream", "süt", "sut", "peynir", "yoğurt", "yogurt", "tereyağ", "tereyag", "krema", "kaşar", "kasar", "ayran")),
	("Yumurta", ("egg", "eggs", "albumin", "yumurta")),
	("Yer Fıstığı", ("peanut", "peanuts", "yer fıstığı", "yer fistigi")),
	("Sert Kabuklu Yemişler", ("hazelnut", "walnut", "almond", "pistachio", "cashew", "pecan", "tree nut", "fındık", "findik", "ceviz", "badem", "antep", "kaju")),
	("Soya", ("soy", "soya", "soybean", "lecithin", "soya")),
	("Balık", ("fish", "salmon", "tuna", "cod", "anchovy", "balık", "balik", "ton", "somon", "hamsi")),
	("Kabuklular", ("shrimp", "prawn", "crab", "lobster", "crustacean", "karides")),
	("Yumuşakçalar", ("mussel", "clam", "squid", "octopus", "mollusc", "midye")),
	("Susam", ("sesame", "tahini", "susam", "tahin")),
	("Hardal", ("mustard", "hardal")),
	("Kereviz", ("celery", "celeriac", "kereviz")),
	("Acı Bakla", ("lupin", "lupine", "acı bakla")),
	("Sülfit", ("sulfite", "sulphite", "sulphur dioxide", "sulfur dioxide", "sülfit", "sulfit")),
]

SOURCE_LABELS: dict[str, str] = {
	"local": "🇹🇷 Yerel Türk Yemekleri",
	"off": "🌍 Open Food Facts",
	"usda": "🔬 USDA FoodData Central",
}


def _tr_fold(val: Any) -> str:
	s = re.sub(r"\s+", " ", str(val or "").replace("\xa0", " ")).strip()
	return s.replace("İ", "i").replace("I", "ı").lower().replace("\u0307", "").translate(str.maketrans("çğıöşü", "cgiosu"))


def _safe_float(val: Any, default: float = 0.0) -> float:
	if val is None:
		return default
	if isinstance(val, (int, float)) and not isinstance(val, bool):
		return float(val)
	s = str(val).strip().replace(",", ".")
	if not s:
		return default
	try:
		return float(s)
	except Exception:
		m = re.search(r"-?\d+(?:\.\d+)?", s)
		return float(m.group(0)) if m else default


def _infer_category_hint(name: str) -> str:
	nf = _tr_fold(name)
	if any(w in nf for w in ("corba", "soup", "broth")):
		return "Çorba"
	if any(w in nf for w in ("pilav", "bulgur", "makarna", "pasta", "borek", "noodle", "rice", "spaghetti")):
		return "Pilav / Makarna / Börek"
	if any(w in nf for w in ("salata", "salad", "cacik", "yogurt", "yoghurt", "meze")):
		return "Salata / Meze / Yoğurt"
	if any(w in nf for w in ("ayran", "komposto", "sut", "milk", "juice", "drink", "beverage")):
		return "İçecek"
	if any(w in nf for w in ("sutlac", "helva", "tatli", "pudding", "dessert", "cake", "cookie", "meyve", "apple", "banana")):
		return "Tatlı / Meyve"
	if any(w in nf for w in ("ekmek", "bread", "baguette", "roll", "toast")):
		return "Ekmek / Diğer"
	if any(w in nf for w in ("peynir", "yumurta", "cheese", "egg", "zeytin", "olive", "omlet", "kahvalti")):
		return "Kahvaltılık"
	return "Ana Yemek"


def translate_and_extract_allergens(raw_tags: list[Any] | None, ingredients_text: str = "") -> list[str]:
	"""API'lerden gelen İngilizce/Türkçe alerjen etiketlerini ve içindekiler metnini standart Türkçe 14 alerjene çevirir."""
	out: list[str] = []
	seen: set[str] = set()

	def _add(lbl: str) -> None:
		if lbl and lbl not in seen:
			seen.add(lbl)
			out.append(lbl)

	for raw in (raw_tags or []):
		tag = str(raw or "").strip().lower()
		if not tag:
			continue
		if tag in API_ALLERGEN_TO_TR_MAP:
			_add(API_ALLERGEN_TO_TR_MAP[tag])
			continue
		tail = tag.split(":")[-1].strip()
		if f"en:{tail}" in API_ALLERGEN_TO_TR_MAP:
			_add(API_ALLERGEN_TO_TR_MAP[f"en:{tail}"])
			continue
		for tr_lbl, kws in _INGREDIENT_ALLERGEN_KEYWORDS:
			if any(kw.strip() in tail for kw in kws):
				_add(tr_lbl)

	ing_low = f" {str(ingredients_text or '').lower()} "
	if ing_low.strip():
		for tr_lbl, kws in _INGREDIENT_ALLERGEN_KEYWORDS:
			for kw in kws:
				if kw in ing_low:
					_add(tr_lbl)
					break
	return out


BUILTIN_TR_FOOD_LIBRARY: list[dict[str, Any]] = [
	{"external_id": "tr:mercimek_corbasi", "name": "Mercimek Çorbası", "category_hint": "Çorba", "default_portion_g": 250.0, "kcal_100g": 56.0, "carbs_100g": 8.4, "protein_100g": 3.1, "fat_100g": 1.1, "allergens": [], "ingredients_summary": "Kırmızı mercimek, soğan, havuç, patates, sıvı yağ, tuz"},
	{"external_id": "tr:ezogelin_corbasi", "name": "Ezogelin Çorbası", "category_hint": "Çorba", "default_portion_g": 250.0, "kcal_100g": 62.0, "carbs_100g": 9.8, "protein_100g": 3.0, "fat_100g": 1.2, "allergens": ["Gluten (Buğday/Arpa)"], "ingredients_summary": "Kırmızı mercimek, bulgur, pirinç, domates salçası, soğan, nane"},
	{"external_id": "tr:tarhana_corbasi", "name": "Tarhana Çorbası", "category_hint": "Çorba", "default_portion_g": 250.0, "kcal_100g": 68.0, "carbs_100g": 10.5, "protein_100g": 2.4, "fat_100g": 1.8, "allergens": ["Gluten (Buğday/Arpa)", "Süt ve Süt Ürünleri (Laktoz)"], "ingredients_summary": "Ev tarhanası (buğday unu, yoğurt), tereyağı, domates salçası"},
	{"external_id": "tr:yayla_corbasi", "name": "Yayla Çorbası", "category_hint": "Çorba", "default_portion_g": 250.0, "kcal_100g": 58.0, "carbs_100g": 7.6, "protein_100g": 2.5, "fat_100g": 1.9, "allergens": ["Süt ve Süt Ürünleri (Laktoz)", "Yumurta", "Gluten (Buğday/Arpa)"], "ingredients_summary": "Yoğurt, pirinç, yumurta sarısı, un, tereyağı, nane"},
	{"external_id": "tr:domates_corbasi", "name": "Domates Çorbası", "category_hint": "Çorba", "default_portion_g": 250.0, "kcal_100g": 52.0, "carbs_100g": 7.2, "protein_100g": 1.4, "fat_100g": 1.9, "allergens": ["Gluten (Buğday/Arpa)", "Süt ve Süt Ürünleri (Laktoz)"], "ingredients_summary": "Domates, un, tereyağı, süt, kaşar peyniri"},
	{"external_id": "tr:tavuk_suyu_corba", "name": "Şehriyeli Tavuk Suyu Çorba", "category_hint": "Çorba", "default_portion_g": 250.0, "kcal_100g": 54.0, "carbs_100g": 6.4, "protein_100g": 3.8, "fat_100g": 1.5, "allergens": ["Gluten (Buğday/Arpa)"], "ingredients_summary": "Tavuk suyu, tel şehriye, haşlanmış tavuk eti, limon"},
	{"external_id": "tr:kuru_fasulye_etli", "name": "Etli Kuru Fasulye", "category_hint": "Ana Yemek", "default_portion_g": 250.0, "kcal_100g": 138.0, "carbs_100g": 15.2, "protein_100g": 8.6, "fat_100g": 4.4, "allergens": [], "ingredients_summary": "Kuru fasulye, dana kuşbaşı, soğan, domates salçası, sıvı yağ"},
	{"external_id": "tr:etli_nohut", "name": "Etli Nohut Yemeği", "category_hint": "Ana Yemek", "default_portion_g": 250.0, "kcal_100g": 145.0, "carbs_100g": 16.0, "protein_100g": 8.4, "fat_100g": 5.0, "allergens": [], "ingredients_summary": "Nohut, dana kuşbaşı, soğan, salça, sıvı yağ"},
	{"external_id": "tr:izmir_kofte", "name": "İzmir Köfte", "category_hint": "Ana Yemek", "default_portion_g": 240.0, "kcal_100g": 168.0, "carbs_100g": 9.5, "protein_100g": 11.2, "fat_100g": 9.4, "allergens": ["Gluten (Buğday/Arpa)", "Yumurta"], "ingredients_summary": "Dana kıyma, patates, galeta unu, yumurta, domates sosu"},
	{"external_id": "tr:orman_kebabi", "name": "Orman Kebabı", "category_hint": "Ana Yemek", "default_portion_g": 240.0, "kcal_100g": 152.0, "carbs_100g": 8.8, "protein_100g": 11.5, "fat_100g": 7.8, "allergens": [], "ingredients_summary": "Dana kuşbaşı, bezelye, havuç, patates, soğan, kekik"},
	{"external_id": "tr:tavuk_sote", "name": "Sebzeli Tavuk Sote", "category_hint": "Ana Yemek", "default_portion_g": 220.0, "kcal_100g": 142.0, "carbs_100g": 4.2, "protein_100g": 16.5, "fat_100g": 6.4, "allergens": [], "ingredients_summary": "Tavuk göğüs/but, kapya biber, yeşil biber, domates, soğan"},
	{"external_id": "tr:firin_tavuk_baget", "name": "Fırında Tavuk Baget & Patates", "category_hint": "Ana Yemek", "default_portion_g": 240.0, "kcal_100g": 164.0, "carbs_100g": 10.2, "protein_100g": 14.8, "fat_100g": 7.1, "allergens": [], "ingredients_summary": "Tavuk baget, patates, zeytinyağı, kekik, salça"},
	{"external_id": "tr:karniyarik", "name": "Karnıyarık", "category_hint": "Ana Yemek", "default_portion_g": 220.0, "kcal_100g": 148.0, "carbs_100g": 7.4, "protein_100g": 7.8, "fat_100g": 9.6, "allergens": [], "ingredients_summary": "Patlıcan, dana kıyma, soğan, domates, yeşil biber, maydanoz"},
	{"external_id": "tr:kiymali_ispanak", "name": "Kıymalı Ispanak", "category_hint": "Ana Yemek", "default_portion_g": 220.0, "kcal_100g": 92.0, "carbs_100g": 5.1, "protein_100g": 6.4, "fat_100g": 4.9, "allergens": [], "ingredients_summary": "Ispanak, dana kıyma, pirinç, soğan, domates salçası"},
	{"external_id": "tr:zeytinyagli_taze_fasulye", "name": "Zeytinyağlı Taze Fasulye", "category_hint": "Ana Yemek", "default_portion_g": 200.0, "kcal_100g": 78.0, "carbs_100g": 7.9, "protein_100g": 1.8, "fat_100g": 4.3, "allergens": [], "ingredients_summary": "Taze fasulye, domates, soğan, zeytinyağı"},
	{"external_id": "tr:kiymali_bezelye", "name": "Kıymalı Bezelye", "category_hint": "Ana Yemek", "default_portion_g": 220.0, "kcal_100g": 116.0, "carbs_100g": 10.8, "protein_100g": 7.2, "fat_100g": 4.8, "allergens": [], "ingredients_summary": "Bezelye, dana kıyma, havuç, patates, soğan, salça"},
	{"external_id": "tr:tas_kebabi", "name": "Tas Kebabı", "category_hint": "Ana Yemek", "default_portion_g": 220.0, "kcal_100g": 176.0, "carbs_100g": 4.5, "protein_100g": 15.6, "fat_100g": 10.4, "allergens": [], "ingredients_summary": "Dana kuşbaşı, arpacık soğan, sarımsak, domates salçası"},
	{"external_id": "tr:pirinc_pilavi", "name": "Tereyağlı Pirinç Pilavı", "category_hint": "Pilav / Makarna / Börek", "default_portion_g": 180.0, "kcal_100g": 162.0, "carbs_100g": 28.4, "protein_100g": 3.0, "fat_100g": 3.9, "allergens": ["Süt ve Süt Ürünleri (Laktoz)", "Gluten (Buğday/Arpa)"], "ingredients_summary": "Baldo pirinç, arpa şehriye, tereyağı, tuz"},
	{"external_id": "tr:bulgur_pilavi", "name": "Domatesli Bulgur Pilavı", "category_hint": "Pilav / Makarna / Börek", "default_portion_g": 180.0, "kcal_100g": 134.0, "carbs_100g": 23.6, "protein_100g": 3.8, "fat_100g": 2.6, "allergens": ["Gluten (Buğday/Arpa)"], "ingredients_summary": "Pilavlık bulgur, domates, yeşil biber, soğan, sıvı yağ"},
	{"external_id": "tr:firin_makarna", "name": "Peynirli Fırın Makarna", "category_hint": "Pilav / Makarna / Börek", "default_portion_g": 200.0, "kcal_100g": 178.0, "carbs_100g": 23.2, "protein_100g": 7.4, "fat_100g": 6.1, "allergens": ["Gluten (Buğday/Arpa)", "Süt ve Süt Ürünleri (Laktoz)", "Yumurta"], "ingredients_summary": "Makarna, süt, beyaz peynir, kaşar peyniri, yumurta, tereyağı"},
	{"external_id": "tr:domates_soslu_makarna", "name": "Domates Soslu Makarna", "category_hint": "Pilav / Makarna / Börek", "default_portion_g": 200.0, "kcal_100g": 144.0, "carbs_100g": 26.8, "protein_100g": 4.4, "fat_100g": 2.1, "allergens": ["Gluten (Buğday/Arpa)"], "ingredients_summary": "Makarna, domates sosu, zeytinyağı, fesleğen"},
	{"external_id": "tr:peynirli_su_boregi", "name": "Peynirli Su Böreği", "category_hint": "Pilav / Makarna / Börek", "default_portion_g": 160.0, "kcal_100g": 258.0, "carbs_100g": 26.5, "protein_100g": 9.8, "fat_100g": 12.4, "allergens": ["Gluten (Buğday/Arpa)", "Süt ve Süt Ürünleri (Laktoz)", "Yumurta"], "ingredients_summary": "Buğday unu, yumurta, beyaz peynir, tereyağı, maydanoz"},
	{"external_id": "tr:mevsim_salata", "name": "Mevsim Salata", "category_hint": "Salata / Meze / Yoğurt", "default_portion_g": 150.0, "kcal_100g": 38.0, "carbs_100g": 4.6, "protein_100g": 1.2, "fat_100g": 1.6, "allergens": [], "ingredients_summary": "Marul, havuç, kırmızı lahana, domates, zeytinyağı, limon"},
	{"external_id": "tr:coban_salata", "name": "Çoban Salata", "category_hint": "Salata / Meze / Yoğurt", "default_portion_g": 150.0, "kcal_100g": 42.0, "carbs_100g": 4.9, "protein_100g": 1.1, "fat_100g": 2.0, "allergens": [], "ingredients_summary": "Domates, salatalık, yeşil biber, soğan, maydanoz, zeytinyağı"},
	{"external_id": "tr:cacik", "name": "Cacık", "category_hint": "Salata / Meze / Yoğurt", "default_portion_g": 180.0, "kcal_100g": 46.0, "carbs_100g": 3.8, "protein_100g": 2.4, "fat_100g": 2.3, "allergens": ["Süt ve Süt Ürünleri (Laktoz)"], "ingredients_summary": "Yoğurt, salatalık, sarımsak, kuru nane, zeytinyağı"},
	{"external_id": "tr:yogurt_tam_yagli", "name": "Yoğurt (Tam Yağlı)", "category_hint": "Salata / Meze / Yoğurt", "default_portion_g": 150.0, "kcal_100g": 64.0, "carbs_100g": 4.7, "protein_100g": 3.6, "fat_100g": 3.4, "allergens": ["Süt ve Süt Ürünleri (Laktoz)"], "ingredients_summary": "Pastörize inek sütü, yoğurt kültürü"},
	{"external_id": "tr:ayran", "name": "Ayran", "category_hint": "İçecek", "default_portion_g": 200.0, "kcal_100g": 37.0, "carbs_100g": 2.8, "protein_100g": 2.0, "fat_100g": 1.9, "allergens": ["Süt ve Süt Ürünleri (Laktoz)"], "ingredients_summary": "Yoğurt, su, tuz"},
	{"external_id": "tr:firin_sutlac", "name": "Fırın Sütlaç", "category_hint": "Tatlı / Meyve", "default_portion_g": 180.0, "kcal_100g": 136.0, "carbs_100g": 22.8, "protein_100g": 3.4, "fat_100g": 3.3, "allergens": ["Süt ve Süt Ürünleri (Laktoz)"], "ingredients_summary": "Süt, pirinç, toz şeker, pirinç nişastası"},
	{"external_id": "tr:irmik_helvasi", "name": "İrmik Helvası", "category_hint": "Tatlı / Meyve", "default_portion_g": 120.0, "kcal_100g": 286.0, "carbs_100g": 42.0, "protein_100g": 4.5, "fat_100g": 11.0, "allergens": ["Gluten (Buğday/Arpa)", "Süt ve Süt Ürünleri (Laktoz)"], "ingredients_summary": "İrmik, tereyağı, süt, toz şeker"},
	{"external_id": "tr:elma_kompostosu", "name": "Elma / Şeftali Kompostosu", "category_hint": "Tatlı / Meyve", "default_portion_g": 200.0, "kcal_100g": 54.0, "carbs_100g": 13.4, "protein_100g": 0.2, "fat_100g": 0.1, "allergens": [], "ingredients_summary": "Elma, şeftali, su, toz şeker, tarçın"},
	{"external_id": "tr:tam_bugday_ekmek", "name": "Tam Buğday Ekmeği", "category_hint": "Ekmek / Diğer", "default_portion_g": 50.0, "kcal_100g": 247.0, "carbs_100g": 45.2, "protein_100g": 9.6, "fat_100g": 2.2, "allergens": ["Gluten (Buğday/Arpa)"], "ingredients_summary": "Tam buğday unu, su, maya, tuz"},
	{"external_id": "tr:haslanmis_yumurta", "name": "Haşlanmış Yumurta", "category_hint": "Kahvaltılık", "default_portion_g": 60.0, "kcal_100g": 155.0, "carbs_100g": 1.1, "protein_100g": 12.6, "fat_100g": 10.6, "allergens": ["Yumurta"], "ingredients_summary": "Tavuk yumurtası"},
	{"external_id": "tr:beyaz_peynir", "name": "Beyaz Peynir (Tam Yağlı)", "category_hint": "Kahvaltılık", "default_portion_g": 50.0, "kcal_100g": 264.0, "carbs_100g": 2.2, "protein_100g": 17.5, "fat_100g": 20.5, "allergens": ["Süt ve Süt Ürünleri (Laktoz)"], "ingredients_summary": "Pastörize süt, peynir mayası, tuz"},
]


def _normalize_item(raw: dict[str, Any], *, source_code: str, source_label: str, brand_or_origin: str) -> dict[str, Any]:
	name_s = re.sub(r"\s+", " ", str(raw.get("name") or "").strip())
	als = raw.get("allergens") or []
	return {
		"external_id": str(raw.get("external_id") or f"{source_code}:{_tr_fold(name_s)}"),
		"name": name_s,
		"brand_or_origin": str(raw.get("brand_or_origin") or brand_or_origin or "").strip(),
		"category_hint": str(raw.get("category_hint") or _infer_category_hint(name_s)),
		"default_portion_g": max(1.0, round(_safe_float(raw.get("default_portion_g"), 100.0), 1)),
		"kcal_100g": max(0.0, round(_safe_float(raw.get("kcal_100g"), 0.0), 1)),
		"carbs_100g": max(0.0, round(_safe_float(raw.get("carbs_100g"), 0.0), 1)),
		"protein_100g": max(0.0, round(_safe_float(raw.get("protein_100g"), 0.0), 1)),
		"fat_100g": max(0.0, round(_safe_float(raw.get("fat_100g"), 0.0), 1)),
		"allergens": [str(a) for a in als if str(a).strip()],
		"ingredients_summary": str(raw.get("ingredients_summary") or "").strip(),
		"source_code": source_code,
		"source_label": source_label,
	}


def load_local_tr_foods() -> list[dict[str, Any]]:
	"""Yerleşik Türk yemekleri veri setini ve varsa kök dizindeki tr_food_library.json / .csv dosyasını yükler."""
	items: list[dict[str, Any]] = [
		_normalize_item(
			it,
			source_code="library_local",
			source_label=SOURCE_LABELS["local"],
			brand_or_origin="Türk Mutfağı Standart Reçete",
		)
		for it in BUILTIN_TR_FOOD_LIBRARY
	]
	seen_ids = {x["external_id"] for x in items}
	base_dir = Path(__file__).resolve().parent

	json_p = base_dir / "tr_food_library.json"
	if json_p.is_file():
		try:
			loaded = json.loads(json_p.read_text(encoding="utf-8"))
			if isinstance(loaded, list):
				for row in loaded:
					if isinstance(row, dict) and row.get("name"):
						norm = _normalize_item(row, source_code="library_local", source_label=SOURCE_LABELS["local"], brand_or_origin="Yerel JSON Veri Seti")
						if norm["external_id"] not in seen_ids:
							seen_ids.add(norm["external_id"])
							items.append(norm)
		except Exception:
			pass

	csv_p = base_dir / "tr_food_library.csv"
	if csv_p.is_file():
		try:
			with csv_p.open("r", encoding="utf-8-sig", newline="") as fh:
				for row in csv.DictReader(fh):
					if row.get("name"):
						als_raw = [x.strip() for x in re.split(r"[,;|]+", str(row.get("allergens") or "")) if x.strip()]
						row_d = {**row, "allergens": translate_and_extract_allergens(als_raw, "")}
						norm = _normalize_item(row_d, source_code="library_local", source_label=SOURCE_LABELS["local"], brand_or_origin="Yerel CSV Veri Seti")
						if norm["external_id"] not in seen_ids:
							seen_ids.add(norm["external_id"])
							items.append(norm)
		except Exception:
			pass

	return items


def search_local_tr_foods(query: str, limit: int = 40) -> list[dict[str, Any]]:
	all_items = load_local_tr_foods()
	q_fold = _tr_fold(query)
	if not q_fold:
		return all_items[:limit]
	q_words = [w for w in q_fold.split(" ") if w]
	scored: list[tuple[int, dict[str, Any]]] = []
	for it in all_items:
		hay = _tr_fold(f"{it['name']} {it['category_hint']} {it['ingredients_summary']}")
		if q_fold in hay:
			scored.append((0 if _tr_fold(it["name"]).startswith(q_fold) else 1, it))
		elif all(w in hay for w in q_words):
			scored.append((2, it))
	scored.sort(key=lambda pair: (pair[0], _tr_fold(pair[1]["name"])))
	return [pair[1] for pair in scored[:limit]]


def _build_ssl_context() -> ssl.SSLContext:
	try:
		import truststore
		return truststore.SSLContext(ssl.PROTOCOL_TLS_CLIENT)
	except Exception:
		return ssl.create_default_context()


def _http_get_json(url: str, *, headers: dict[str, str], timeout: int = 8) -> Any:
	req = urllib.request.Request(url, headers=headers, method="GET")
	ctx = _build_ssl_context()
	with urllib.request.urlopen(req, timeout=timeout, context=ctx) as resp:
		raw = resp.read().decode("utf-8", errors="replace")
		return json.loads(raw)


def _read_cache(connect_db_fn: Callable[[], sqlite3.Connection] | None, source: str, query: str) -> list[dict[str, Any]] | None:
	if connect_db_fn is None:
		return None
	c_key = f"{source}:{_tr_fold(query)}"
	try:
		with connect_db_fn() as conn:
			row = conn.execute(
				"SELECT response_json FROM cafeteria_food_library_cache WHERE cache_key=?",
				(c_key,),
			).fetchone()
			if row and row["response_json"]:
				parsed = json.loads(row["response_json"])
				if isinstance(parsed, list):
					return parsed
	except Exception:
		return None
	return None


def _write_cache(connect_db_fn: Callable[[], sqlite3.Connection] | None, source: str, query: str, items: list[dict[str, Any]]) -> None:
	if connect_db_fn is None:
		return
	c_key = f"{source}:{_tr_fold(query)}"
	now_s = datetime.now().isoformat(timespec="minutes")
	try:
		with connect_db_fn() as conn:
			conn.execute(
				"""INSERT OR REPLACE INTO cafeteria_food_library_cache(cache_key, source, query_text, response_json, fetched_at)
				   VALUES (?, ?, ?, ?, ?)""",
				(c_key, source, str(query or ""), json.dumps(items, ensure_ascii=False), now_s),
			)
	except Exception:
		pass


def _extract_usda_nutrient(nutrients: list[dict[str, Any]], ids: tuple[int, ...], numbers: tuple[str, ...]) -> float:
	for n in nutrients:
		if not isinstance(n, dict):
			continue
		nid = n.get("nutrientId")
		nnum = str(n.get("nutrientNumber") or "").strip()
		if (nid is not None and int(_safe_float(nid, -1)) in ids) or (nnum and nnum in numbers):
			val = n.get("value")
			if val is None:
				val = n.get("amount")
			if val is not None:
				return max(0.0, _safe_float(val, 0.0))
	return 0.0


def search_usda_foods(
	query: str,
	*,
	api_key: str = "",
	limit: int = 15,
	connect_db_fn: Callable[[], sqlite3.Connection] | None = None,
) -> tuple[list[dict[str, Any]], str | None]:
	"""USDA FoodData Central API üzerinden besin arar (nutrientId 1008/1005/1003/1004)."""
	q = str(query or "").strip()
	if len(q) < 2:
		return [], None

	cached = _read_cache(connect_db_fn, "usda", q)
	if cached is not None:
		return cached[:limit], None

	eff_key = str(api_key or os.environ.get("USDA_FDC_API_KEY") or "DEMO_KEY").strip() or "DEMO_KEY"
	qs = urllib.parse.urlencode({"api_key": eff_key, "query": q, "pageSize": min(max(1, limit), 25)})
	url = f"https://api.nal.usda.gov/fdc/v1/foods/search?{qs}"
	headers = {"User-Agent": "OkulRevirDefteri/1.56", "Accept": "application/json"}

	try:
		data = _http_get_json(url, headers=headers, timeout=8)
	except urllib.error.HTTPError as exc:
		if exc.code == 429:
			return [], "USDA FoodData Central API istek limiti doldu (HTTP 429). Kendi ücretsiz API anahtarınızı girebilir veya biraz sonra tekrar deneyebilirsiniz."
		return [], f"USDA FoodData Central servisi hata döndürdü (HTTP {exc.code})."
	except (urllib.error.URLError, TimeoutError, OSError):
		return [], "USDA FoodData Central servisine şu an ulaşılamadı (internet bağlantısı veya okul ağı engeli)."
	except Exception:
		return [], "USDA FoodData Central yanıtı okunamadı."

	foods = data.get("foods") if isinstance(data, dict) else []
	if not isinstance(foods, list):
		return [], None

	results: list[dict[str, Any]] = []
	for food in foods:
		if not isinstance(food, dict):
			continue
		desc = str(food.get("description") or "").strip()
		if not desc:
			continue
		nutrients = food.get("foodNutrients") if isinstance(food.get("foodNutrients"), list) else []
		kcal = _extract_usda_nutrient(nutrients, (1008,), ("208",))
		if kcal <= 0.0:
			for n in nutrients:
				if isinstance(n, dict) and n.get("nutrientId") in (2047, 2048) and str(n.get("unitName") or "").upper() == "KCAL":
					kcal = max(0.0, _safe_float(n.get("value") if n.get("value") is not None else n.get("amount"), 0.0))
					if kcal > 0.0:
						break
		carbs = _extract_usda_nutrient(nutrients, (1005,), ("205",))
		prot = _extract_usda_nutrient(nutrients, (1003,), ("203",))
		fat = _extract_usda_nutrient(nutrients, (1004,), ("204",))

		srv_unit = str(food.get("servingSizeUnit") or "").strip().lower()
		srv_val = _safe_float(food.get("servingSize"), 0.0)
		def_port = srv_val if (srv_val > 0 and srv_unit in ("g", "gr", "gram", "ml")) else 100.0

		ing_raw = str(food.get("ingredients") or "").strip()
		als = translate_and_extract_allergens([], f"{desc} {ing_raw}")
		brand = str(food.get("brandOwner") or food.get("foodCategory") or "USDA FoodData Central").strip()

		results.append(_normalize_item(
			{
				"external_id": f"usda:{food.get('fdcId') or _tr_fold(desc)}",
				"name": desc.title() if desc.isupper() else desc,
				"brand_or_origin": brand,
				"category_hint": _infer_category_hint(desc),
				"default_portion_g": def_port,
				"kcal_100g": kcal,
				"carbs_100g": carbs,
				"protein_100g": prot,
				"fat_100g": fat,
				"allergens": als,
				"ingredients_summary": ing_raw,
			},
			source_code="library_usda",
			source_label=SOURCE_LABELS["usda"],
			brand_or_origin="USDA FoodData Central",
		))

	_write_cache(connect_db_fn, "usda", q, results)
	return results[:limit], None


def search_openfoodfacts_foods(
	query: str,
	*,
	limit: int = 15,
	connect_db_fn: Callable[[], sqlite3.Connection] | None = None,
) -> tuple[list[dict[str, Any]], str | None]:
	"""Open Food Facts API üzerinden ürün/yemek arar (özel User-Agent ve güvenli None kontrolleri ile)."""
	q = str(query or "").strip()
	if len(q) < 2:
		return [], None

	cached = _read_cache(connect_db_fn, "off", q)
	if cached is not None:
		return cached[:limit], None

	url = (
		f"https://world.openfoodfacts.org/cgi/search.pl"
		f"?search_terms={urllib.parse.quote_plus(q)}"
		f"&search_simple=1&action=process&json=1&page_size={min(max(1, limit), 25)}"
	)
	headers = {
		"User-Agent": "OkulRevirDefteri/1.56 (SchoolInfirmaryCafeteria; +https://localhost)",
		"Accept": "application/json",
	}

	try:
		data = _http_get_json(url, headers=headers, timeout=8)
	except urllib.error.HTTPError as exc:
		if exc.code == 429:
			return [], "Open Food Facts API hız sınırına ulaşıldı (HTTP 429); lütfen kısa süre sonra tekrar deneyin."
		return [], f"Open Food Facts servisi hata döndürdü (HTTP {exc.code})."
	except (urllib.error.URLError, TimeoutError, OSError):
		return [], "Open Food Facts servisine şu an ulaşılamadı (internet bağlantısı veya zaman aşımı); yerel kütüphane sonuçları gösteriliyor."
	except Exception:
		return [], "Open Food Facts yanıtı okunamadı."

	products = data.get("products") if isinstance(data, dict) else []
	if not isinstance(products, list):
		return [], None

	results: list[dict[str, Any]] = []
	for prod in products:
		if not isinstance(prod, dict):
			continue
		name_s = str(
			prod.get("product_name_tr")
			or prod.get("product_name")
			or prod.get("generic_name_tr")
			or prod.get("generic_name")
			or ""
		).strip()
		if not name_s:
			continue

		nutr = prod.get("nutriments") if isinstance(prod.get("nutriments"), dict) else {}
		kcal_raw = nutr.get("energy-kcal_100g")
		if kcal_raw is None:
			kcal_raw = nutr.get("energy-kcal")
		if kcal_raw is None and nutr.get("energy-kj_100g") is not None:
			kcal = round(_safe_float(nutr.get("energy-kj_100g"), 0.0) / 4.184, 1)
		else:
			kcal = _safe_float(kcal_raw, 0.0)

		carbs = _safe_float(nutr.get("carbohydrates_100g"), 0.0)
		prot = _safe_float(nutr.get("proteins_100g"), 0.0)
		fat = _safe_float(nutr.get("fat_100g"), 0.0)

		raw_tags = prod.get("allergens_tags") if isinstance(prod.get("allergens_tags"), list) else []
		extra_al_str = str(prod.get("allergens") or "")
		if extra_al_str:
			raw_tags = list(raw_tags) + [t.strip() for t in extra_al_str.split(",") if t.strip()]
		ing_txt = str(prod.get("ingredients_text_tr") or prod.get("ingredients_text") or "").strip()
		als = translate_and_extract_allergens(raw_tags, ing_txt)

		srv_q = _safe_float(prod.get("serving_quantity"), 0.0)
		def_port = srv_q if srv_q > 0 else 100.0
		code_s = str(prod.get("code") or _tr_fold(name_s)).strip()
		brand_s = str(prod.get("brands") or "Open Food Facts").strip()

		results.append(_normalize_item(
			{
				"external_id": f"off:{code_s}",
				"name": name_s,
				"brand_or_origin": brand_s,
				"category_hint": _infer_category_hint(name_s),
				"default_portion_g": def_port,
				"kcal_100g": kcal,
				"carbs_100g": carbs,
				"protein_100g": prot,
				"fat_100g": fat,
				"allergens": als,
				"ingredients_summary": ing_txt,
			},
			source_code="library_off",
			source_label=SOURCE_LABELS["off"],
			brand_or_origin="Open Food Facts",
		))

	_write_cache(connect_db_fn, "off", q, results)
	return results[:limit], None


def search_food_library(
	connect_db_fn: Callable[[], sqlite3.Connection] | None,
	query: str,
	*,
	sources: list[str] | None = None,
	usda_api_key: str = "",
	limit_per_source: int = 20,
) -> dict[str, Any]:
	"""Yerel Türk yemekleri, Open Food Facts ve USDA kaynaklarını hata korumalı olarak birleştirip döndürür."""
	sel_sources = [s for s in (sources or ["local", "off", "usda"]) if s in ("local", "off", "usda")]
	if not sel_sources:
		sel_sources = ["local"]

	combined: list[dict[str, Any]] = []
	warnings: list[str] = []
	counts: dict[str, int] = {"local": 0, "off": 0, "usda": 0}

	if "local" in sel_sources:
		loc_items = search_local_tr_foods(query, limit=max(limit_per_source, 35))
		combined.extend(loc_items)
		counts["local"] = len(loc_items)

	if "off" in sel_sources:
		off_items, off_warn = search_openfoodfacts_foods(query, limit=limit_per_source, connect_db_fn=connect_db_fn)
		combined.extend(off_items)
		counts["off"] = len(off_items)
		if off_warn:
			warnings.append(off_warn)

	if "usda" in sel_sources:
		usda_items, usda_warn = search_usda_foods(query, api_key=usda_api_key, limit=limit_per_source, connect_db_fn=connect_db_fn)
		combined.extend(usda_items)
		counts["usda"] = len(usda_items)
		if usda_warn:
			warnings.append(usda_warn)

	return {
		"ok": True,
		"items": combined,
		"warnings": warnings,
		"counts": counts,
	}
