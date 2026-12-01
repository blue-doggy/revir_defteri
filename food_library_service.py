"""
Revir Defteri - %100 Yerel Türk Mutfağı & MEB Kurum Beslenme Rehberi Yemek Kütüphanesi Servisi (food_library_service.py)

Özellikler:
- Yabancı API bağımlılığı yoktur; %100 çevrimdışı ve anlık çalışır.
- MEB / Kurum Beslenme Planlama Rehberi Tablo 1.4 (I. Grup - 1. Kap), Tablo 1.5 (II. Grup - 2. Kap),
  III. Grup (Salata, Komposto/Hoşaf, Meyveler, Hamur/Sütlü/Helva/Meyveli Tatlılar, Diğerleri) ve
  Temel Kahvaltılık/Ekmek besinlerinin tamamını içerir (+ opsiyonel yerel tr_food_library.json / .csv desteği).
"""
from __future__ import annotations

import csv
import json
import re
import sqlite3
from pathlib import Path
from typing import Any, Callable


SOURCE_LABELS: dict[str, str] = {
	"local": "🇹🇷 Yerel Türk Mutfağı & Kurum Beslenme Rehberi",
}

MENU_GROUP_ORDER: list[str] = [
	"I. Grup (1. Kap - Ana Yemekler)",
	"II. Grup (2. Kap - Çorba, Pilav, Makarna, Börek & Zeytinyağlılar)",
	"III. Grup (3. Kap - Salata, Komposto, Meyve, Tatlı & Diğerleri)",
	"Kahvaltılık & Ekmek Grubu",
]

_GLUTEN = "Gluten (Buğday/Arpa)"
_MILK = "Süt ve Süt Ürünleri (Laktoz)"
_EGG = "Yumurta"
_NUTS = "Sert Kabuklu Yemişler"
_FISH = "Balık"
_SESAME = "Susam"
_CELERY = "Kereviz"


def _tr_fold(val: Any) -> str:
	s = re.sub(r"\s+", " ", str(val or "").replace("\xa0", " ")).strip()
	return (
		s.replace("İ", "i")
		.replace("I", "ı")
		.lower()
		.replace("\u0307", "")
		.replace("â", "a")
		.replace("î", "i")
		.replace("û", "u")
		.translate(str.maketrans("çğıöşü", "cgiosu"))
	)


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


def _slug_id(name: str) -> str:
	folded = _tr_fold(name)
	slug = re.sub(r"[^a-z0-9]+", "_", folded).strip("_")
	return f"tr:{slug or 'yemek'}"


def _item(
	name: str,
	menu_group: str,
	sub_group: str,
	category_hint: str,
	portion_g: float,
	kcal_100g: float,
	carbs_100g: float,
	protein_100g: float,
	fat_100g: float,
	allergens: list[str],
	ingredients_summary: str,
	*,
	default_in_bank: bool = True,
) -> dict[str, Any]:
	return {
		"external_id": _slug_id(name),
		"name": name,
		"menu_group": menu_group,
		"sub_group": sub_group,
		"category_hint": category_hint,
		"default_portion_g": float(portion_g),
		"kcal_100g": float(kcal_100g),
		"carbs_100g": float(carbs_100g),
		"protein_100g": float(protein_100g),
		"fat_100g": float(fat_100g),
		"allergens": list(allergens),
		"ingredients_summary": ingredients_summary,
		"default_in_bank": bool(default_in_bank),
	}


_G1 = MENU_GROUP_ORDER[0]
_G2 = MENU_GROUP_ORDER[1]
_G3 = MENU_GROUP_ORDER[2]
_G4 = MENU_GROUP_ORDER[3]

# ==============================================================================
# YEREL TÜRK MUTFAĞI & KURUM BESLENME REHBERİ TAM VERİ SETİ (161 KALEM)
# ==============================================================================
BUILTIN_TR_FOOD_LIBRARY: list[dict[str, Any]] = [
	# --- TABLO 1.4: I. GRUP YEMEKLER (1. KAP) ---
	# 1. Büyük Parça Et Yemekleri
	_item("Kuzu / Koyun Haşlama", _G1, "Büyük Parça Et Yemekleri", "Ana Yemek", 250, 165, 5.2, 16.4, 8.6, [], "Kemikli/parça kuzu eti, patates, havuç, arpacık soğan, tuz"),
	_item("Kuzu / Koyun Kapama", _G1, "Büyük Parça Et Yemekleri", "Ana Yemek", 240, 178, 3.8, 17.2, 10.4, [], "Parça kuzu eti, taze soğan, marul/yeşillik, tereyağı/sıvı yağ"),
	_item("Kuzu / Koyun Kızartma", _G1, "Büyük Parça Et Yemekleri", "Ana Yemek", 200, 224, 1.5, 20.8, 14.8, [], "Fırınlanmış parça kuzu eti, kekik, sarımsak, zeytinyağı"),
	_item("Söğüş Et", _G1, "Büyük Parça Et Yemekleri", "Ana Yemek", 160, 186, 0.5, 24.5, 9.6, [], "Haşlanmış yağsız dana/kuzu eti, kimyon, kekik"),
	_item("Rosto", _G1, "Büyük Parça Et Yemekleri", "Ana Yemek", 200, 192, 4.4, 21.6, 9.8, [_GLUTEN], "Dana nuar/kontrfile rosto, domates sosu, havuç, un, soğan"),

	# 2. Küçük Parça Et Yemekleri
	_item("İslim Kebabı", _G1, "Küçük Parça Et Yemekleri", "Ana Yemek", 240, 168, 6.2, 12.4, 10.2, [], "Kuşbaşı et, patlıcan dilimleri, domates, yeşil biber, salça sosu"),
	_item("Ankara Tava", _G1, "Küçük Parça Et Yemekleri", "Ana Yemek", 240, 184, 18.6, 12.2, 6.8, [_GLUTEN, _MILK], "Kuşbaşı et, arpa şehriye, domates, sivri biber, tereyağı"),
	_item("Şehriyeli Güveç", _G1, "Küçük Parça Et Yemekleri", "Ana Yemek", 240, 172, 16.8, 11.6, 6.4, [_GLUTEN, _MILK], "Kuşbaşı dana eti, arpa şehriye, domates, biber, tereyağı"),
	_item("Bahçıvan Kebap", _G1, "Küçük Parça Et Yemekleri", "Ana Yemek", 250, 146, 8.4, 12.0, 7.1, [], "Kuşbaşı et, bezelye, havuç, patates, arpacık soğan, domates"),
	_item("Orman Kebap", _G1, "Küçük Parça Et Yemekleri", "Ana Yemek", 250, 152, 8.8, 11.8, 7.6, [], "Dana kuşbaşı, bezelye, havuç, patates, soğan, kekik"),
	_item("Tas Kebap", _G1, "Küçük Parça Et Yemekleri", "Ana Yemek", 220, 176, 4.8, 15.6, 10.4, [], "Dana kuşbaşı, arpacık soğan, sarımsak, salça, patates"),
	_item("Çiftlik Kebap", _G1, "Küçük Parça Et Yemekleri", "Ana Yemek", 250, 158, 7.9, 12.4, 8.5, [], "Dana kuşbaşı, kızarmış patlıcan/havuç/patates, bezelye, domates sos"),
	_item("Patlıcan Kebap", _G1, "Küçük Parça Et Yemekleri", "Ana Yemek", 240, 164, 5.6, 12.8, 9.9, [], "Parça et/köfte, kemer patlıcan, domates, sivri biber"),
	_item("Macar Gulaş", _G1, "Küçük Parça Et Yemekleri", "Ana Yemek", 230, 162, 5.8, 15.2, 8.6, [_GLUTEN], "Dana kuşbaşı, soğan, tatlı toz kırmızı biber, sarımsak, az un, salça"),
	_item("Çoban Kavurma", _G1, "Küçük Parça Et Yemekleri", "Ana Yemek", 220, 188, 4.2, 16.8, 11.4, [], "Kuşbaşı et, arpacık soğan, yeşil biber, domates, kekik"),

	# 3. Köfteler
	_item("Kadınbudu Köfte", _G1, "Köfteler", "Ana Yemek", 200, 218, 14.2, 12.6, 12.4, [_GLUTEN, _EGG], "Dana kıyma, haşlanmış pirinç, soğan, yumurta, buğday unu"),
	_item("Dalyan Köfte", _G1, "Köfteler", "Ana Yemek", 220, 194, 9.2, 14.8, 10.8, [_GLUTEN, _EGG], "Dana kıyma, haşlanmış yumurta, bezelye, havuç, galeta unu, salça sos"),
	_item("İzmir Köfte", _G1, "Köfteler", "Ana Yemek", 240, 168, 9.5, 11.4, 9.4, [_GLUTEN, _EGG], "Dana kıyma, elma dilim patates, galeta unu, yumurta, domates sosu"),
	_item("Terbiyeli Köfte", _G1, "Köfteler", "Ana Yemek", 250, 142, 8.6, 10.8, 7.2, [_GLUTEN, _EGG, _MILK], "Sulu misket köfte, pirinç, havuç, patates, yoğurt-yumurta-un terbiyesi"),
	_item("Fırın Köfte", _G1, "Köfteler", "Ana Yemek", 200, 198, 7.8, 15.6, 11.5, [_GLUTEN, _EGG], "Dana kıyma, kuru ekmek içi/galeta unu, soğan, yumurta, kimyon"),
	_item("Çiftlik Köfte", _G1, "Köfteler", "Ana Yemek", 240, 166, 8.8, 12.2, 9.1, [_GLUTEN, _EGG], "Yuvarlak dana köfte, bezelye, havuç, patates, domates sosu"),

	# 4. Etli Sebze Yemekleri
	_item("Etli Türlü (Yaz – Kış)", _G1, "Etli Sebze Yemekleri", "Ana Yemek", 250, 112, 7.4, 7.8, 5.6, [], "Kuşbaşı et, patlıcan, kabak, taze fasulye/patates, havuç, domates"),
	_item("Etli Bamya", _G1, "Etli Sebze Yemekleri", "Ana Yemek", 240, 106, 6.8, 7.6, 5.2, [], "Taze/kuru bamya, kuşbaşı et, domates, soğan, limon suyu"),
	_item("Etli Taze Fasulye", _G1, "Etli Sebze Yemekleri", "Ana Yemek", 240, 108, 6.6, 7.4, 5.6, [], "Taze fasulye, kuşbaşı dana eti, domates, soğan, sıvı yağ"),
	_item("Hünkârbeğendi", _G1, "Etli Sebze Yemekleri", "Ana Yemek", 250, 174, 9.6, 12.8, 9.4, [_GLUTEN, _MILK], "Tas kebabı eti, közlenmiş patlıcan, süt, un, tereyağı, kaşar peyniri"),
	_item("Sebzeli Güveç", _G1, "Etli Sebze Yemekleri", "Ana Yemek", 250, 118, 7.8, 8.2, 5.9, [], "Kuşbaşı et, patlıcan, kabak, biber, patates, domates, sarımsak"),
	_item("Patlıcan Musakka", _G1, "Etli Sebze Yemekleri", "Ana Yemek", 240, 144, 6.8, 7.6, 9.6, [], "Dilim patlıcan, dana kıyma, soğan, domates, yeşil biber"),
	_item("Karnıyarık", _G1, "Etli Sebze Yemekleri", "Ana Yemek", 220, 148, 7.4, 7.8, 9.6, [], "Bütün patlıcan, dana kıyma, soğan, domates, sivri biber, maydanoz"),
	_item("Patates Oturtma", _G1, "Etli Sebze Yemekleri", "Ana Yemek", 240, 154, 13.6, 8.2, 7.4, [], "Halka patates, kavrulmuş dana kıyma, soğan, salça sosu"),
	_item("Kıymalı Ispanak", _G1, "Etli Sebze Yemekleri", "Ana Yemek", 220, 92, 5.1, 6.4, 4.9, [], "Ispanak, dana kıyma, pirinç, soğan, domates salçası"),
	_item("Kıymalı Bezelye", _G1, "Etli Sebze Yemekleri", "Ana Yemek", 220, 116, 10.8, 7.2, 4.8, [], "Yeşil bezelye, dana kıyma, havuç, patates, soğan, salça"),
	_item("Kıymalı Karnabahar", _G1, "Etli Sebze Yemekleri", "Ana Yemek", 220, 96, 5.4, 6.8, 5.1, [], "Karnabahar, dana kıyma, havuç, soğan, domates salçası"),

	# 5. Tavuklar
	_item("Haşlama Tavuk", _G1, "Tavuklar", "Ana Yemek", 250, 134, 5.8, 15.4, 5.2, [], "Tavuk baget/kalça, patates, havuç, soğan, karabiber"),
	_item("Fırında Tavuk", _G1, "Tavuklar", "Ana Yemek", 240, 164, 8.4, 15.8, 7.4, [_MILK], "Fırınlanmış tavuk but/göğüs, patates, yoğurtlu salça sosu, kekik"),
	_item("Tavuk Yahni", _G1, "Tavuklar", "Ana Yemek", 240, 138, 5.4, 15.2, 6.0, [], "Parça tavuk eti, arpacık soğan, sarımsak, domates salçası"),
	_item("Sebzeli Tavuk", _G1, "Tavuklar", "Ana Yemek", 240, 136, 5.8, 15.6, 5.6, [], "Kuşbaşı tavuk, kabak, havuç, kapya/yeşil biber, domates"),
	_item("Tavuk Kızartma", _G1, "Tavuklar", "Ana Yemek", 200, 206, 4.6, 18.4, 12.6, [_GLUTEN], "Panelenmiş/fırınlanmış çıtır tavuk parçaları, baharat"),

	# 6. Etli Kurubaklagil Yemekleri
	_item("Etli Nohut", _G1, "Etli Kurubaklagil Yemekleri", "Ana Yemek", 250, 145, 16.0, 8.4, 5.0, [], "Nohut, dana kuşbaşı, soğan, domates/biber salçası, sıvı yağ"),
	_item("Etli Kuru Fasulye", _G1, "Etli Kurubaklagil Yemekleri", "Ana Yemek", 250, 138, 15.2, 8.6, 4.4, [], "Kuru fasulye, dana kuşbaşı, soğan, domates salçası, sıvı yağ"),
	_item("Etli Barbunya", _G1, "Etli Kurubaklagil Yemekleri", "Ana Yemek", 240, 136, 14.8, 8.0, 4.8, [], "Barbunya fasulyesi, kuşbaşı et, havuç, soğan, salça"),

	# 7. Balıklar
	_item("Fırında Balık", _G1, "Balıklar", "Ana Yemek", 200, 158, 2.4, 19.6, 7.6, [_FISH], "Fırınlanmış mevsim balığı (palamut/uskumru/çipura), soğan, limon, defne"),
	_item("Balık Buğulama", _G1, "Balıklar", "Ana Yemek", 220, 136, 3.6, 18.2, 5.4, [_FISH, _CELERY], "Mevsim balığı fileto, domates, limon, kereviz sapı, maydanoz, zeytinyağı"),
	_item("Balık Tava", _G1, "Balıklar", "Ana Yemek", 180, 212, 8.8, 18.4, 11.4, [_FISH, _GLUTEN], "Mısır/buğday ununa bulanmış tava mevsim balığı (hamsi/mezgit/istavrit)"),

	# 8. Yumurta Yemekleri
	_item("Ispanaklı Yumurta", _G1, "Yumurta Yemekleri", "Kahvaltılık", 180, 114, 3.8, 7.8, 7.4, [_EGG], "Taze ıspanak, yumurta, kuru soğan, zeytinyağı"),
	_item("Kıymalı Yumurta", _G1, "Yumurta Yemekleri", "Kahvaltılık", 160, 188, 1.4, 14.6, 13.8, [_EGG, _MILK], "Kavrulmuş dana kıyma, yumurta, tereyağı"),
	_item("Menemen", _G1, "Yumurta Yemekleri", "Kahvaltılık", 180, 108, 4.6, 6.2, 7.2, [_EGG], "Domates, yeşil biber, yumurta, zeytinyağı"),
	_item("Omlet", _G1, "Yumurta Yemekleri", "Kahvaltılık", 140, 172, 1.2, 12.4, 13.0, [_EGG, _MILK], "Yumurta, süt/beyaz peynir, tereyağı"),

	# 9. Etli Dolma ve Sarmalar
	_item("Etli Kabak Dolma", _G1, "Etli Dolma ve Sarmalar", "Ana Yemek", 240, 118, 9.6, 6.8, 5.8, [], "Kabak, dana kıyma, pirinç, soğan, dereotu, salça"),
	_item("Etli Biber Dolma", _G1, "Etli Dolma ve Sarmalar", "Ana Yemek", 240, 124, 10.8, 6.9, 5.8, [], "Dolmalık biber, dana kıyma, pirinç, soğan, domates, nane"),
	_item("Etli Domates Dolma", _G1, "Etli Dolma ve Sarmalar", "Ana Yemek", 240, 114, 9.8, 6.4, 5.4, [], "Bütün domates, dana kıyma, pirinç, soğan, maydanoz"),
	_item("Etli Patlıcan Dolma", _G1, "Etli Dolma ve Sarmalar", "Ana Yemek", 240, 128, 10.4, 7.0, 6.4, [], "Kemer/kuru patlıcan, dana kıyma, pirinç, salça, sumak"),
	_item("Etli Karışık Dolma", _G1, "Etli Dolma ve Sarmalar", "Ana Yemek", 250, 124, 10.4, 6.8, 6.0, [], "Biber, kabak ve patlıcan dolması, kıymalı-pirinçli iç harç"),
	_item("Etli Lahana Sarma", _G1, "Etli Dolma ve Sarmalar", "Ana Yemek", 220, 132, 11.6, 7.2, 6.2, [], "Beyaz lahana yaprağı, dana kıyma, pirinç, soğan, kimyon, salça"),
	_item("Etli Yaprak Sarma", _G1, "Etli Dolma ve Sarmalar", "Ana Yemek", 200, 146, 13.2, 7.8, 6.8, [], "Asma yaprağı, dana kıyma, pirinç, soğan, nane, zeytinyağı"),

	# --- TABLO 1.5: II. GRUP YEMEKLER (2. KAP) ---
	# 10. Çorbalar
	_item("Tarhana Çorba", _G2, "Çorbalar", "Çorba", 250, 68, 10.5, 2.4, 1.8, [_GLUTEN, _MILK], "Geleneksel tarhana (buğday unu, yoğurt), tereyağı, salça, nane"),
	_item("Yayla Çorba", _G2, "Çorbalar", "Çorba", 250, 58, 7.6, 2.5, 1.9, [_MILK, _EGG, _GLUTEN], "Yoğurt, pirinç, yumurta sarısı, un, tereyağı, kuru nane"),
	_item("Mercimek Çorba", _G2, "Çorbalar", "Çorba", 250, 56, 8.4, 3.1, 1.1, [], "Kırmızı mercimek, soğan, havuç, patates, sıvı yağ"),
	_item("Sebze Çorba", _G2, "Çorbalar", "Çorba", 250, 44, 6.2, 1.4, 1.5, [_CELERY], "Kabak, havuç, patates, pırasa/kereviz sapı, zeytinyağı"),
	_item("Düğün Çorba", _G2, "Çorbalar", "Çorba", 250, 74, 5.8, 4.6, 3.6, [_GLUTEN, _EGG, _MILK], "Tiftik kuzu/dana eti, un, yoğurt, yumurta sarısı, tereyağı, pul biber"),
	_item("Domates Çorba", _G2, "Çorbalar", "Çorba", 250, 52, 7.2, 1.6, 1.9, [_GLUTEN, _MILK], "Olgun domates, buğday unu, süt, tereyağı, kaşar peyniri"),
	_item("Ezogelin Çorba", _G2, "Çorbalar", "Çorba", 250, 62, 9.8, 3.0, 1.2, [_GLUTEN], "Kırmızı mercimek, bulgur, pirinç, salça, soğan, nane"),
	_item("Mantar Çorba", _G2, "Çorbalar", "Çorba", 250, 60, 6.4, 2.2, 2.8, [_GLUTEN, _MILK], "Kültür mantarı, un, süt/krema, tereyağı, karabiber"),
	_item("Pirinç Çorba", _G2, "Çorbalar", "Çorba", 250, 50, 8.6, 1.4, 1.2, [_MILK], "Kırık pirinç, et/tavuk suyu, domates/tereyağı, maydanoz"),

	# 11. Börekler
	_item("Kıymalı Tepsi Böreği", _G2, "Börekler", "Pilav / Makarna / Börek", 160, 268, 25.4, 10.6, 13.6, [_GLUTEN, _MILK, _EGG], "Yufka, kavrulmuş dana kıyma, soğan, süt, yumurta, sıvı yağ"),
	_item("Ispanaklı Börek", _G2, "Börekler", "Pilav / Makarna / Börek", 160, 236, 26.2, 7.8, 10.8, [_GLUTEN, _MILK, _EGG], "Yufka, ıspanak, lor/beyaz peynir, soğan, süt, yumurta"),
	_item("Talaş Böreği", _G2, "Börekler", "Pilav / Makarna / Börek", 160, 284, 24.8, 10.4, 15.6, [_GLUTEN, _MILK, _EGG], "Milföy/yufka, kuşbaşı et, bezelye, havuç, yumurta sarısı"),
	_item("Milföy Börek", _G2, "Börekler", "Pilav / Makarna / Börek", 140, 312, 28.6, 7.4, 18.4, [_GLUTEN, _MILK, _EGG], "Milföy hamuru, beyaz peynir, maydanoz, yumurta sarısı"),
	_item("Su Böreği", _G2, "Börekler", "Pilav / Makarna / Börek", 160, 258, 26.5, 9.8, 12.4, [_GLUTEN, _MILK, _EGG], "El açması haşlanmış hamur, beyaz peynir, tereyağı, yumurta"),
	_item("Bohça Böreği", _G2, "Börekler", "Pilav / Makarna / Börek", 160, 262, 25.8, 9.6, 13.2, [_GLUTEN, _MILK, _EGG], "Yufka, tavuklu/etli bezelyeli iç harç, süt, yumurta"),

	# 12. Pilavlar
	_item("Pirinç Pilavı", _G2, "Pilavlar", "Pilav / Makarna / Börek", 180, 158, 28.6, 2.9, 3.6, [_MILK], "Baldo pirinç, tereyağı, sıvı yağ, sıcak su, tuz"),
	_item("Şehriyeli Pirinç Pilavı", _G2, "Pilavlar", "Pilav / Makarna / Börek", 180, 162, 28.8, 3.1, 3.8, [_GLUTEN, _MILK], "Baldo pirinç, arpa/tel şehriye, tereyağı, tuz"),
	_item("Domatesli Pirinç Pilavı", _G2, "Pilavlar", "Pilav / Makarna / Börek", 180, 148, 26.8, 2.8, 3.4, [_MILK], "Pirinç, rendelenmiş domates, tereyağı/zeytinyağı"),
	_item("İç Pilav", _G2, "Pilavlar", "Pilav / Makarna / Börek", 180, 186, 29.4, 3.8, 5.8, [_NUTS, _MILK], "Pirinç, kuş üzümü, çam fıstığı, soğan, yenibahar, tereyağı"),
	_item("Bulgur Pilavı", _G2, "Pilavlar", "Pilav / Makarna / Börek", 180, 134, 23.6, 3.8, 2.6, [_GLUTEN], "Pilavlık bulgur, domates, yeşil biber, soğan, sıvı yağ"),
	_item("Nohutlu Pilav", _G2, "Pilavlar", "Pilav / Makarna / Börek", 190, 166, 27.8, 4.8, 3.8, [_MILK], "Baldo pirinç, haşlanmış nohut, tereyağı, et/tavuk suyu"),

	# 13. Zeytinyağlı Dolma ve Sarmalar
	_item("Zeytinyağlı Biber Dolma", _G2, "Zeytinyağlı Dolma ve Sarmalar", "Ana Yemek", 200, 134, 18.6, 2.6, 5.4, [_NUTS], "Dolmalık biber, pirinç, soğan, zeytinyağı, kuş üzümü/fıstık, nane"),
	_item("Zeytinyağlı Patlıcan Dolma", _G2, "Zeytinyağlı Dolma ve Sarmalar", "Ana Yemek", 200, 138, 18.4, 2.6, 5.8, [], "Patlıcan, pirinç, bol soğan, zeytinyağı, nar ekşisi/sumak, nane"),
	_item("Zeytinyağlı Lahana Sarma", _G2, "Zeytinyağlı Dolma ve Sarmalar", "Ana Yemek", 180, 136, 19.2, 2.8, 5.2, [], "Beyaz lahana yaprağı, pirinç, soğan, zeytinyağı, tarçın/yenibahar"),
	_item("Zeytinyağlı Yaprak Sarma", _G2, "Zeytinyağlı Dolma ve Sarmalar", "Ana Yemek", 160, 156, 21.4, 3.1, 6.4, [_NUTS], "Asma yaprağı, pirinç, zeytinyağı, soğan, kuş üzümü, çam fıstığı, limon"),

	# 14. Zeytinyağlı Kurubaklagil Yemekleri
	_item("Zeytinyağlı Barbunya", _G2, "Zeytinyağlı Kurubaklagil Yemekleri", "Ana Yemek", 200, 142, 17.8, 6.2, 5.0, [], "Barbunya, havuç, patates, kuru soğan, sarımsak, zeytinyağı"),
	_item("Zeytinyağlı Kuru Fasulye (Pilaki)", _G2, "Zeytinyağlı Kurubaklagil Yemekleri", "Ana Yemek", 200, 138, 18.2, 6.4, 4.6, [], "Beyaz kuru fasulye, havuç, patates, soğan, sarımsak, zeytinyağı, maydanoz"),

	# 15. Zeytinyağlı Sebze Yemekleri & Kızartmalar
	_item("Zeytinyağlı Bakla", _G2, "Zeytinyağlı Sebze Yemekleri", "Ana Yemek", 200, 88, 9.4, 3.2, 4.1, [_GLUTEN], "Taze bakla, soğan, dereotu, zeytinyağı, az unlu limonlu su"),
	_item("Zeytinyağlı Pırasa", _G2, "Zeytinyağlı Sebze Yemekleri", "Ana Yemek", 200, 82, 9.8, 1.6, 4.0, [], "Pırasa, havuç, pirinç, zeytinyağı, limon suyu"),
	_item("Zeytinyağlı Taze Fasulye", _G2, "Zeytinyağlı Sebze Yemekleri", "Ana Yemek", 200, 78, 7.9, 1.8, 4.3, [], "Çalı/ayşe kadın fasulye, domates, kuru soğan, zeytinyağı"),
	_item("Zeytinyağlı Enginar", _G2, "Zeytinyağlı Sebze Yemekleri", "Ana Yemek", 200, 94, 10.6, 2.8, 4.4, [], "Çanak enginar, bezelye, havuç, patates, dereotu, zeytinyağı"),
	_item("İmambayıldı", _G2, "Zeytinyağlı Sebze Yemekleri", "Ana Yemek", 200, 132, 8.6, 1.9, 9.8, [], "Kemer patlıcan, bol kuru soğan, sarımsak, domates, zeytinyağı"),
	_item("Karnabahar Kızartma", _G2, "Zeytinyağlı Sebze Yemekleri", "Ana Yemek", 180, 146, 9.8, 4.2, 9.8, [_GLUTEN, _EGG, _MILK], "Haşlanmış karnabahar, un-yumurta-süt sosu, bitkisel yağ, yoğurt eşliğinde"),
	_item("Biber Kızartma", _G2, "Zeytinyağlı Sebze Yemekleri", "Ana Yemek", 160, 138, 8.2, 2.0, 10.6, [], "Çarliston/sivri biber, domates-sarımsak sosu, zeytinyağı"),
	_item("Karışık Kızartma", _G2, "Zeytinyağlı Sebze Yemekleri", "Ana Yemek", 180, 162, 13.4, 2.4, 11.0, [], "Patlıcan, kabak, patates, yeşil biber, domates sosu"),

	# 16. Makarnalar
	_item("Fırın Makarna", _G2, "Makarnalar", "Pilav / Makarna / Börek", 200, 178, 23.2, 7.4, 6.1, [_GLUTEN, _MILK, _EGG], "Fırın makarna, beşamel sos (süt, un, tereyağı), kaşar/beyaz peynir, yumurta"),
	_item("Peynirli Makarna", _G2, "Makarnalar", "Pilav / Makarna / Börek", 200, 164, 25.4, 6.8, 4.0, [_GLUTEN, _MILK], "Makarna, beyaz peynir/lor, maydanoz, tereyağı"),
	_item("Soslu Makarna", _G2, "Makarnalar", "Pilav / Makarna / Börek", 200, 144, 26.8, 4.4, 2.2, [_GLUTEN], "Makarna, domates-fesleğen sosu, zeytinyağı"),

	# --- III. GRUP YEMEKLER (3. KAP — SALATA, KOMPOSTO, MEYVE, DİĞER, TATLI) ---
	# 17. Salatalar
	_item("Domates Salata", _G3, "Salatalar", "Salata / Meze / Yoğurt", 150, 38, 4.4, 1.0, 1.8, [], "Domates, kırmızı soğan, maydanoz, zeytinyağı, limon"),
	_item("Havuç Salata", _G3, "Salatalar", "Salata / Meze / Yoğurt", 140, 56, 7.8, 1.0, 2.2, [], "Rendelenmiş havuç, zeytinyağı, limon suyu, maydanoz"),
	_item("Karışık Salata", _G3, "Salatalar", "Salata / Meze / Yoğurt", 150, 40, 4.8, 1.2, 1.8, [], "Marul, havuç, mor lahana, salatalık, domates, zeytinyağı, limon"),
	_item("Çoban Salata", _G3, "Salatalar", "Salata / Meze / Yoğurt", 150, 42, 4.9, 1.1, 2.0, [], "Domates, salatalık, yeşil biber, kuru soğan, maydanoz, zeytinyağı"),
	_item("Patates Salata", _G3, "Salatalar", "Salata / Meze / Yoğurt", 180, 108, 16.8, 2.1, 3.6, [], "Haşlanmış patates, taze soğan, maydanoz, zeytinyağı, limon, sumak"),
	_item("Patlıcan Salata", _G3, "Salatalar", "Salata / Meze / Yoğurt", 160, 74, 6.2, 1.4, 4.8, [], "Közlenmiş patlıcan, köz kapya biber, sarımsak, zeytinyağı, limon"),

	# 18. Komposto ve Hoşaflar
	_item("Çilek Komposto", _G3, "Komposto ve Hoşaflar", "İçecek", 200, 52, 12.8, 0.3, 0.1, [], "Taze çilek, su, az toz şeker"),
	_item("Vişne Komposto", _G3, "Komposto ve Hoşaflar", "İçecek", 200, 58, 14.2, 0.4, 0.1, [], "Vişne, su, toz şeker, karanfil"),
	_item("Ayva Komposto", _G3, "Komposto ve Hoşaflar", "İçecek", 200, 56, 13.8, 0.2, 0.1, [], "Ayva dilimleri, su, toz şeker, çubuk tarçın, karanfil"),
	_item("Şeftali Komposto", _G3, "Komposto ve Hoşaflar", "İçecek", 200, 54, 13.2, 0.4, 0.1, [], "Şeftali, su, toz şeker"),
	_item("Kayısı Komposto", _G3, "Komposto ve Hoşaflar", "İçecek", 200, 56, 13.6, 0.5, 0.1, [], "Taze kayısı, su, toz şeker"),
	_item("Kuru Kayısı Hoşafı", _G3, "Komposto ve Hoşaflar", "İçecek", 200, 76, 18.4, 0.8, 0.1, [], "Gün kurusu/kuru kayısı, su, az şeker"),
	_item("Kuru Erik Hoşafı", _G3, "Komposto ve Hoşaflar", "İçecek", 200, 74, 18.0, 0.6, 0.1, [], "Kuru mürdüm eriği, su, tarçın, az şeker"),

	# 19. Meyveler ("Tüm meyveler" — Mevsim & Tekil Meyveler)
	_item("Mevsim Meyvesi", _G3, "Meyveler", "Tatlı / Meyve", 160, 54, 13.2, 0.6, 0.2, [], "Mevsime uygun taze porsiyon meyve"),
	_item("Elma", _G3, "Meyveler", "Tatlı / Meyve", 150, 52, 13.8, 0.3, 0.2, [], "Taze elma"),
	_item("Muz", _G3, "Meyveler", "Tatlı / Meyve", 130, 89, 22.8, 1.1, 0.3, [], "Taze muz"),
	_item("Portakal", _G3, "Meyveler", "Tatlı / Meyve", 160, 47, 11.8, 0.9, 0.1, [], "Taze portakal"),
	_item("Mandalina", _G3, "Meyveler", "Tatlı / Meyve", 150, 53, 13.3, 0.8, 0.3, [], "Taze mandalina"),
	_item("Armut", _G3, "Meyveler", "Tatlı / Meyve", 160, 57, 15.2, 0.4, 0.1, [], "Taze armut"),
	_item("Üzüm", _G3, "Meyveler", "Tatlı / Meyve", 150, 69, 18.1, 0.7, 0.2, [], "Taze çekirdeksiz üzüm"),
	_item("Çilek", _G3, "Meyveler", "Tatlı / Meyve", 150, 32, 7.7, 0.7, 0.3, [], "Taze çilek"),
	_item("Şeftali", _G3, "Meyveler", "Tatlı / Meyve", 160, 39, 9.5, 0.9, 0.3, [], "Taze şeftali"),
	_item("Kayısı", _G3, "Meyveler", "Tatlı / Meyve", 140, 48, 11.1, 1.4, 0.4, [], "Taze kayısı"),
	_item("Kiraz", _G3, "Meyveler", "Tatlı / Meyve", 140, 63, 16.0, 1.1, 0.2, [], "Taze kiraz"),
	_item("Erik", _G3, "Meyveler", "Tatlı / Meyve", 140, 46, 11.4, 0.7, 0.3, [], "Taze erik"),
	_item("Karpuz", _G3, "Meyveler", "Tatlı / Meyve", 220, 30, 7.6, 0.6, 0.2, [], "Dilim taze karpuz"),
	_item("Kavun", _G3, "Meyveler", "Tatlı / Meyve", 200, 34, 8.2, 0.8, 0.2, [], "Dilim taze kavun"),
	_item("Nar", _G3, "Meyveler", "Tatlı / Meyve", 140, 83, 18.7, 1.7, 1.2, [], "Ayıklanmış taze nar"),
	_item("Ayva", _G3, "Meyveler", "Tatlı / Meyve", 150, 57, 15.3, 0.4, 0.1, [], "Taze ayva"),
	_item("İncir", _G3, "Meyveler", "Tatlı / Meyve", 130, 74, 19.2, 0.8, 0.3, [], "Taze incir"),
	_item("Kivi", _G3, "Meyveler", "Tatlı / Meyve", 130, 61, 14.7, 1.1, 0.5, [], "Taze kivi"),

	# 20. Diğerleri
	_item("Yoğurt", _G3, "Diğerleri", "Salata / Meze / Yoğurt", 150, 64, 4.7, 3.6, 3.4, [_MILK], "Pastörize tam yağlı yoğurt"),
	_item("Cacık", _G3, "Diğerleri", "Salata / Meze / Yoğurt", 180, 46, 3.8, 2.4, 2.3, [_MILK], "Yoğurt, salatalık, kuru nane, sarımsak, zeytinyağı"),
	_item("Ayran", _G3, "Diğerleri", "İçecek", 200, 37, 2.8, 2.0, 1.9, [_MILK], "Yoğurt, su, tuz"),
	_item("Fasulye Piyazı", _G3, "Diğerleri", "Salata / Meze / Yoğurt", 160, 134, 16.4, 7.2, 4.4, [_EGG], "Haşlanmış kuru fasulye, kuru soğan, maydanoz, haşlanmış yumurta, zeytinyağı, sirke"),

	# 21. Hamur Tatlıları
	_item("Kadayıf", _G3, "Hamur Tatlıları", "Tatlı / Meyve", 120, 318, 46.2, 5.2, 12.6, [_GLUTEN, _NUTS, _MILK], "Tel kadayıf, ceviz içi, tereyağı, şerbet"),
	_item("Lokma Tatlısı", _G3, "Hamur Tatlıları", "Tatlı / Meyve", 110, 326, 48.4, 4.4, 12.8, [_GLUTEN, _EGG], "Mayalı buğday unu hamuru, şerbet, tarçın"),
	_item("Şekerpare", _G3, "Hamur Tatlıları", "Tatlı / Meyve", 110, 334, 47.6, 4.8, 13.8, [_GLUTEN, _EGG, _MILK, _NUTS], "Un, irmik, tereyağı, yumurta, fındık, şerbet"),
	_item("Revani", _G3, "Hamur Tatlıları", "Tatlı / Meyve", 120, 278, 43.2, 5.4, 9.2, [_GLUTEN, _EGG, _MILK], "İrmik, un, yoğurt, yumurta, limon kabuğu, şerbet"),
	_item("Yoğurt Tatlısı", _G3, "Hamur Tatlıları", "Tatlı / Meyve", 120, 268, 41.8, 5.6, 8.8, [_GLUTEN, _EGG, _MILK], "Yoğurt, yumurta, un, irmik, şerbet"),
	_item("Kemalpaşa Tatlısı", _G3, "Hamur Tatlıları", "Tatlı / Meyve", 120, 292, 45.4, 6.2, 9.4, [_GLUTEN, _MILK, _EGG], "Tuzsuz peynirli Kemalpaşa hamuru, şerbet"),
	_item("Baklava", _G3, "Hamur Tatlıları", "Tatlı / Meyve", 100, 412, 49.6, 6.4, 21.0, [_GLUTEN, _NUTS, _MILK], "İnce baklava yufkası, ceviz/antep fıstığı, sade yağ, şerbet"),

	# 22. Sütlü Tatlılar
	_item("Muhallebi", _G3, "Sütlü Tatlılar", "Tatlı / Meyve", 180, 124, 19.6, 3.4, 3.5, [_MILK], "Süt, pirinç unu/nişasta, toz şeker, tarçın"),
	_item("Sütlaç", _G3, "Sütlü Tatlılar", "Tatlı / Meyve", 180, 132, 22.2, 3.4, 3.2, [_MILK], "Süt, kırık pirinç, toz şeker, pirinç unu"),
	_item("Fırın Sütlaç", _G3, "Sütlü Tatlılar", "Tatlı / Meyve", 180, 138, 22.8, 3.6, 3.5, [_MILK, _EGG], "Süt, pirinç, toz şeker, nişasta, yumurta sarısı"),
	_item("Keşkül", _G3, "Sütlü Tatlılar", "Tatlı / Meyve", 170, 158, 20.8, 4.6, 6.2, [_MILK, _NUTS], "Süt, toz badem/hindistan cevizi, pirinç unu, şeker"),
	_item("Kazandibi", _G3, "Sütlü Tatlılar", "Tatlı / Meyve", 160, 148, 24.6, 3.5, 3.8, [_MILK], "Süt, pirinç unu, nişasta, karamelize şeker"),
	_item("Sup", _G3, "Sütlü Tatlılar", "Tatlı / Meyve", 170, 154, 23.4, 3.8, 5.0, [_MILK, _EGG, _GLUTEN], "Süt, kakao, un/nişasta, yumurta sarısı, şeker (Supangle)"),

	# 23. Helvalar
	_item("İrmik Helva", _G3, "Helvalar", "Tatlı / Meyve", 120, 286, 42.0, 4.5, 11.0, [_GLUTEN, _MILK], "İrmik, tereyağı, süt, toz şeker"),
	_item("Un Helva", _G3, "Helvalar", "Tatlı / Meyve", 110, 312, 43.6, 4.2, 13.4, [_GLUTEN, _MILK], "Buğday unu, tereyağı/sıvı yağ, süt/su, şeker"),
	_item("Tahin Helva", _G3, "Helvalar", "Tatlı / Meyve", 60, 516, 41.2, 12.8, 33.4, [_SESAME], "Susam tahini, şeker, çöven ekstraktı"),

	# 24. Meyveli Tatlılar
	_item("Ayva Tatlısı", _G3, "Meyveli Tatlılar", "Tatlı / Meyve", 160, 154, 34.8, 0.6, 1.4, [], "Ayva, toz şeker, karanfil, tarçın"),
	_item("İncir Tatlısı", _G3, "Meyveli Tatlılar", "Tatlı / Meyve", 130, 218, 41.6, 3.4, 4.6, [_NUTS], "Kuru incir, ceviz içi, tarçın, su, az şeker"),
	_item("Meyve Salatası", _G3, "Meyveli Tatlılar", "Tatlı / Meyve", 170, 62, 14.8, 0.8, 0.3, [], "Muz, elma, portakal, çilek, kivi küpleri"),
	_item("Kabak Tatlısı", _G3, "Meyveli Tatlılar", "Tatlı / Meyve", 160, 148, 31.4, 1.4, 2.2, [_NUTS], "Bal kabağı, toz şeker, ceviz içi"),

	# 25. Diğer Tatlılar
	_item("Aşure", _G3, "Diğer Tatlılar", "Tatlı / Meyve", 180, 168, 31.2, 3.8, 3.2, [_GLUTEN, _NUTS], "Aşurelik buğday, nohut, fasulye, kuru kayısı, incir, üzüm, ceviz/fındık"),
	_item("Pelte", _G3, "Diğer Tatlılar", "Tatlı / Meyve", 160, 98, 23.6, 0.3, 0.2, [], "Nişasta, meyve suyu/su, toz şeker"),

	# --- KAHVALTILIK & EKMEK GRUBU (EK YEREL BESİNLER) ---
	_item("Tam Buğday Ekmeği", _G4, "Ekmek ve Unlu Mamuller", "Ekmek / Diğer", 50, 247, 45.2, 9.6, 2.2, [_GLUTEN], "Tam buğday unu, su, maya, tuz", default_in_bank=False),
	_item("Beyaz Ekmek", _G4, "Ekmek ve Unlu Mamuller", "Ekmek / Diğer", 50, 264, 51.4, 8.4, 1.8, [_GLUTEN], "Buğday unu, su, maya, tuz", default_in_bank=False),
	_item("Haşlanmış Yumurta", _G4, "Kahvaltılıklar", "Kahvaltılık", 60, 155, 1.1, 12.6, 10.6, [_EGG], "Haşlanmış tavuk yumurtası", default_in_bank=False),
	_item("Beyaz Peynir", _G4, "Kahvaltılıklar", "Kahvaltılık", 50, 264, 2.2, 17.5, 20.5, [_MILK], "Pastörize tam yağlı beyaz peynir", default_in_bank=False),
	_item("Kaşar Peyniri", _G4, "Kahvaltılıklar", "Kahvaltılık", 40, 338, 1.8, 24.6, 25.8, [_MILK], "Tam yağlı taze kaşar peyniri", default_in_bank=False),
	_item("Siyah Zeytin", _G4, "Kahvaltılıklar", "Kahvaltılık", 30, 234, 3.8, 1.4, 23.2, [], "Salamura siyah zeytin", default_in_bank=False),
	_item("Yeşil Zeytin", _G4, "Kahvaltılıklar", "Kahvaltılık", 30, 145, 3.8, 1.0, 14.2, [], "Salamura yeşil zeytin", default_in_bank=False),
	_item("Süzme Çiçek Balı", _G4, "Kahvaltılıklar", "Kahvaltılık", 20, 304, 82.4, 0.3, 0.0, [], "Doğal çiçek balı", default_in_bank=False),
	_item("Üzüm Pekmezi", _G4, "Kahvaltılıklar", "Kahvaltılık", 20, 290, 71.2, 0.8, 0.1, [], "Geleneksel üzüm pekmezi", default_in_bank=False),
	_item("Tahin - Pekmez", _G4, "Kahvaltılıklar", "Kahvaltılık", 30, 442, 42.6, 9.2, 26.4, [_SESAME], "Susam tahini ve üzüm pekmezi karışımı", default_in_bank=False),
	_item("Simit", _G4, "Ekmek ve Unlu Mamuller", "Kahvaltılık", 100, 316, 56.4, 9.8, 5.8, [_GLUTEN, _SESAME], "Buğday unu, kavrulmuş susam, pekmez, maya", default_in_bank=False),
	_item("Peynirli Poğaça", _G4, "Ekmek ve Unlu Mamuller", "Kahvaltılık", 80, 328, 39.2, 8.4, 15.2, [_GLUTEN, _MILK, _EGG], "Buğday unu, yoğurt, tereyağı, yumurta, beyaz peynir", default_in_bank=False),
]


def _normalize_item(raw: dict[str, Any], *, brand_or_origin: str = "Türk Mutfağı & MEB Beslenme Rehberi") -> dict[str, Any]:
	name_s = re.sub(r"\s+", " ", str(raw.get("name") or "").strip())
	als = raw.get("allergens") or []
	m_grp = str(raw.get("menu_group") or _G1).strip()
	s_grp = str(raw.get("sub_group") or raw.get("category_hint") or "Genel").strip()
	return {
		"external_id": str(raw.get("external_id") or _slug_id(name_s)),
		"name": name_s,
		"menu_group": m_grp,
		"sub_group": s_grp,
		"brand_or_origin": str(raw.get("brand_or_origin") or f"{m_grp} · {s_grp}" or brand_or_origin).strip(),
		"category_hint": str(raw.get("category_hint") or "Ana Yemek").strip(),
		"default_portion_g": max(1.0, round(_safe_float(raw.get("default_portion_g"), 200.0), 1)),
		"kcal_100g": max(0.0, round(_safe_float(raw.get("kcal_100g"), 0.0), 1)),
		"carbs_100g": max(0.0, round(_safe_float(raw.get("carbs_100g"), 0.0), 1)),
		"protein_100g": max(0.0, round(_safe_float(raw.get("protein_100g"), 0.0), 1)),
		"fat_100g": max(0.0, round(_safe_float(raw.get("fat_100g"), 0.0), 1)),
		"allergens": [str(a) for a in als if str(a).strip()],
		"ingredients_summary": str(raw.get("ingredients_summary") or "").strip(),
		"default_in_bank": bool(raw.get("default_in_bank", True)),
		"source_code": "library_local",
		"source_label": SOURCE_LABELS["local"],
	}


def load_local_tr_foods() -> list[dict[str, Any]]:
	"""Yerleşik Türk yemekleri veri setinin tamamını ve varsa tr_food_library.json / .csv dosyasını eksiksiz yükler."""
	items: list[dict[str, Any]] = [_normalize_item(it) for it in BUILTIN_TR_FOOD_LIBRARY]
	seen_ids = {x["external_id"] for x in items}
	base_dir = Path(__file__).resolve().parent

	json_p = base_dir / "tr_food_library.json"
	if json_p.is_file():
		try:
			loaded = json.loads(json_p.read_text(encoding="utf-8"))
			if isinstance(loaded, list):
				for row in loaded:
					if isinstance(row, dict) and row.get("name"):
						norm = _normalize_item(row, brand_or_origin="Yerel JSON Veri Seti")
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
						norm = _normalize_item({**row, "allergens": als_raw}, brand_or_origin="Yerel CSV Veri Seti")
						if norm["external_id"] not in seen_ids:
							seen_ids.add(norm["external_id"])
							items.append(norm)
		except Exception:
			pass

	return items


def search_local_tr_foods(
	query: str = "",
	*,
	menu_group: str = "",
	sub_group: str = "",
	category: str = "",
	limit: int = 500,
) -> list[dict[str, Any]]:
	"""Yerel Türk yemekleri kütüphanesinde arama ve filtreleme yapar; sorgu boşsa tüm veri setini eksiksiz döndürür."""
	all_items = load_local_tr_foods()
	if menu_group and menu_group != "Tümü":
		all_items = [it for it in all_items if it.get("menu_group") == menu_group]
	if sub_group and sub_group != "Tümü":
		all_items = [it for it in all_items if it.get("sub_group") == sub_group]
	if category and category != "Tümü":
		all_items = [it for it in all_items if it.get("category_hint") == category]

	q_fold = _tr_fold(query)
	if not q_fold:
		return all_items[: max(1, int(limit))]

	q_words = [w for w in q_fold.split(" ") if w]
	scored: list[tuple[int, dict[str, Any]]] = []
	for it in all_items:
		nm_f = _tr_fold(it["name"])
		hay = _tr_fold(f"{it['name']} {it['menu_group']} {it['sub_group']} {it['category_hint']} {it['ingredients_summary']}")
		if nm_f == q_fold:
			scored.append((0, it))
		elif nm_f.startswith(q_fold):
			scored.append((1, it))
		elif q_fold in nm_f:
			scored.append((2, it))
		elif q_fold in hay:
			scored.append((3, it))
		elif all(w in hay for w in q_words):
			scored.append((4, it))
	scored.sort(key=lambda pair: (pair[0], _tr_fold(pair[1]["name"])))
	return [pair[1] for pair in scored[: max(1, int(limit))]]


def search_food_library(
	connect_db_fn: Callable[[], sqlite3.Connection] | None,
	query: str = "",
	*,
	menu_group: str = "",
	sub_group: str = "",
	category: str = "",
	limit: int = 500,
) -> dict[str, Any]:
	"""Yalnızca yerel Türk mutfağı veri setinden tüm veriyi dahil ederek arama yapar (harici yabancı API kullanılmaz)."""
	_ = connect_db_fn
	loc_items = search_local_tr_foods(
		query,
		menu_group=menu_group,
		sub_group=sub_group,
		category=category,
		limit=limit,
	)
	return {
		"ok": True,
		"items": loc_items,
		"warnings": [],
		"counts": {"local": len(loc_items)},
	}
