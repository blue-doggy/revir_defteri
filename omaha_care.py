"""
Okul Revir Defteri — Türkçe Omaha Sistemi, Özel Şablon Yöneticisi ve Veri Katmanı (omaha_care.py)

Lisans Notu:
Omaha Sistemi (The Omaha System, 2005 revizyonu) terminolojisi kamu malıdır (public domain).
Bu modüldeki tüm Türkçe veri yapıları, veritabanı şeması, CRUD işlemleri ve klinik öneri
kuralları hiçbir üçüncü parti AGPL/GPL kod tabanından kopyalanmadan sıfırdan geliştirilmiştir.
"""
from __future__ import annotations

import html as html_lib
import io
import json
import re
import sqlite3
from datetime import date, datetime
from typing import Any, Callable

import pandas as pd
import gemini_assistant as gai
import revir_ui as ui


# ==============================================================================
# 1. OMAHA SİSTEMİ TÜRKÇE REFERANS VERİ SETİ (4 ALAN · 42 PROBLEM · 75+1 HEDEF · BDD)
# ==============================================================================

OMAHA_DOMAINS: dict[str, dict[str, str]] = {
	"I": {
		"code": "I",
		"name": "Çevresel Alan",
		"description": "Bireyin, ailenin ve okul/ev çevresinin maddi kaynakları ile fiziksel ortam koşulları.",
	},
	"II": {
		"code": "II",
		"name": "Psikososyal Alan",
		"description": "Davranış, duygu, iletişim, ilişkiler ve gelişimsel örüntüler.",
	},
	"III": {
		"code": "III",
		"name": "Fizyolojik Alan",
		"description": "Yaşamı sürdüren organ sistemleri ve bedensel işlevler.",
	},
	"IV": {
		"code": "IV",
		"name": "Sağlıkla İlgili Davranışlar Alanı",
		"description": "Sağlığı koruma, geliştirme, iyileşme ve tedaviye uyum davranışları.",
	},
}

OMAHA_MODIFIERS_SCOPE: list[str] = ["Birey", "Aile", "Toplum"]
OMAHA_MODIFIERS_STATUS: list[str] = ["Mevcut", "Potansiyel", "Sağlığı Geliştirme"]

OMAHA_EVAL_STAGES: list[str] = ["Giriş", "Ara İzlem", "Çıkış"]

OMAHA_PLAN_STATUS_OPTIONS: list[str] = [
	"Aktif - İzlemde",
	"Taslak - Uzman İncelemesi Gerekli",
	"Ara Değerlendirme Yapıldı",
	"Tamamlandı - Hedefe Ulaşıldı",
	"İptal / İhtiyaç Kalmadı",
]

OMAHA_INTERVENTION_CATEGORIES: list[str] = [
	"Sağlık Eğitimi, Rehberlik ve Danışmanlık",
	"Tedavi ve İşlemler",
	"Vaka Yönetimi",
	"İzlem / Sürveyans",
]

TEMPLATE_TYPE_OPTIONS: list[str] = ["Omaha", "NANDA-I", "Özel Form"]
TEMPLATE_FIELD_TYPES: list[str] = ["Kısa Metin", "Uzun Metin", "Seçenek Listesi", "Onay Kutusu"]

OMAHA_BDD_RUBRIC: dict[str, dict[int, str]] = {
	"knowledge": {
		1: "1 - Hiç bilgisi yok",
		2: "2 - Çok az bilgisi var",
		3: "3 - Temel düzeyde bilgisi var",
		4: "4 - Yeterli bilgisi var",
		5: "5 - Tam / Üst düzey bilgisi var",
	},
	"behavior": {
		1: "1 - Uygun değil",
		2: "2 - Nadiren uygun",
		3: "3 - Tutarsız / Bazen uygun",
		4: "4 - Genellikle uygun",
		5: "5 - Her zaman uygun",
	},
	"status": {
		1: "1 - Çok şiddetli belirti/bulgu",
		2: "2 - Şiddetli belirti/bulgu",
		3: "3 - Orta düzeyde belirti/bulgu",
		4: "4 - Çok az belirti/bulgu",
		5: "5 - Belirti/bulgu yok",
	},
}


def _prob(
	code: str,
	domain_code: str,
	name: str,
	signs: tuple[str, ...],
	*,
	school_priority: bool = False,
) -> dict[str, Any]:
	return {
		"code": code,
		"domain_code": domain_code,
		"domain_name": OMAHA_DOMAINS[domain_code]["name"],
		"name": name,
		"is_school_priority": bool(school_priority),
		"signs_symptoms": list(signs),
	}


# Tam 42 Standart Omaha Problemi (01..42)
OMAHA_PROBLEMS: list[dict[str, Any]] = [
	# --- ALAN I: ÇEVRESEL ALAN (01..04) ---
	_prob(
		"01", "I", "Gelir",
		(
			"Düşük veya yetersiz hane geliri",
			"Sağlık güvencesi veya sosyal destek eksikliği",
			"Temel beslenme, giyim veya okul gereçlerini karşılamada güçlük",
			"İlaç veya tıbbi malzeme temininde ekonomik zorluk",
			"Mali kaynakları yönetmede güçlük",
		),
	),
	_prob(
		"02", "I", "Sanitasyon / Çevre Hijyeni",
		(
			"Kirli veya sağlıksız yaşam/çalışma alanı",
			"Yetersiz su temini veya atık giderimi",
			"Haşere, kemirgen veya vektör varlığı",
			"Uygunsuz gıda saklama veya hazırlama koşulları",
			"Yetersiz havalandırma veya kötü koku",
			"Enfeksiyon bulaş riski taşıyan ortak kullanım alanları",
		),
	),
	_prob(
		"03", "I", "Konut / Barınma",
		(
			"Yapısal olarak güvensiz konut",
			"Yetersiz ısınma, soğutma veya aydınlatma",
			"Kalabalık veya mahremiyeti olmayan barınma ortamı",
			"Dik merdivenler veya düşme tehlikesi oluşturan engeller",
			"Sık taşınma veya barınma güvencesizliği",
		),
	),
	_prob(
		"04", "I", "Komşuluk / Okul ve İşyeri Güvenliği",
		(
			"Fiziksel yaralanma tehlikesi barındıran okul bahçesi/koridor/atölye",
			"Trafik ve okul servisi güvenliği riskleri",
			"Şiddet, akran zorbalığı veya suç oranının yüksekliği",
			"Hava, gürültü veya kimyasal kirlilik maruziyeti",
			"Afet ve acil durum güvenlik önlemlerinin yetersizliği",
		),
	),

	# --- ALAN II: PSİKOSOSYAL ALAN (05..16) ---
	_prob(
		"05", "II", "Toplum Kaynaklarıyla İletişim",
		(
			"Sağlık, rehberlik ve sosyal destek hizmetlerini tanımama",
			"Randevu alma veya sağlık kurumuna başvuruda güçlük",
			"Dil, kültür veya iletişim engeli",
			"Okul-aile-sağlık kurumu koordinasyonunda kopukluk",
			"Ulaşım veya erişim kısıtlılığı",
		),
		school_priority=True,
	),
	_prob(
		"06", "II", "Sosyal Temas",
		(
			"Sınırlı sosyal etkileşim ve arkadaş çevresi",
			"Sınıf içi etkinliklerden uzak durma / yalnız kalma",
			"Akran grubundan dışlanma hissi",
			"Sosyal ortamlarda aşırı çekingenlik",
		),
	),
	_prob(
		"07", "II", "Rol Değişimi",
		(
			"Okula başlama veya okul/sınıf değişikliğine uyum güçlüğü",
			"Aile yapısındaki değişime (boşanma, kardeş doğumu, kayıp) uyum sorunu",
			"Yeni tanı konulan kronik hastalık rolünü kabullenmede güçlük",
			"Ergenlik dönemi rol beklentilerinde çatışma",
		),
	),
	_prob(
		"08", "II", "Kişilerarası İlişkiler",
		(
			"Akranlarla veya öğretmenlerle sık tartışma/çatışma",
			"İlişkileri sürdürmede güçlük",
			"Empati ve paylaşma becerilerinde yetersizlik",
			"Aile içi iletişim gerginliği",
			"Öfke patlamaları veya sözel saldırganlık",
		),
	),
	_prob(
		"09", "II", "Maneviyat",
		(
			"Anlam, umut veya değer çatışması ifade etme",
			"Hastalığı veya yaşadığı durumu kabullenmede manevi sıkıntı",
			"Kültürel/manevi uygulamalardan kopukluk hissi",
		),
	),
	_prob(
		"10", "II", "Yas / Kayıp",
		(
			"Yakın kaybı sonrası yoğun üzüntü veya ağlama nöbetleri",
			"Kayıp gerçeğini inkâr etme veya kabullenememe",
			"Suçluluk, içe kapanma veya okul başarısında ani düşüş",
			"Normal yas sürecinin uzaması",
		),
	),
	_prob(
		"11", "II", "Ruh Sağlığı",
		(
			"Üzüntü, umutsuzluk veya isteksizlik hali",
			"Sınav kaygısı, okul fobisi veya yoğun endişe/anksiyete",
			"Somatik yakınmalar (stres kaynaklı tekrarlayan karın/baş ağrısı)",
			"Dikkat dağınıklığı, aşırı hareketlilik veya dürtüsellik",
			"Duygudurum dalgalanmaları ve huzursuzluk",
			"Kendine zarar verme düşüncesi veya riskli davranış",
			"Düşük benlik saygısı",
		),
		school_priority=True,
	),
	_prob(
		"12", "II", "Cinsellik",
		(
			"Ergenlik ve üreme sağlığı değişimleri hakkında bilgi eksikliği",
			"Beden algısı ve mahremiyet sınırlarıyla ilgili kaygı",
			"Yaşa uygun olmayan cinsel içerikli söylem veya davranış",
		),
	),
	_prob(
		"13", "II", "Bakım Verme / Ebeveynlik",
		(
			"Çocuğun fiziksel veya duygusal bakım gereksinimlerini karşılamada güçlük",
			"Kronik hastalığı olan çocuğun okul/ev bakımında ebeveyn tükenmişliği",
			"Gelişimsel döneme uygun olmayan ebeveyn beklentileri",
			"Sağlık kontrolleri ve tedavi takibinde aile aksaması",
		),
	),
	_prob(
		"14", "II", "İhmal",
		(
			"Mevsime uygun olmayan giyim veya süreğen ağır hijyen eksikliği",
			"Beslenme yetersizliği veya okula sürekli aç gelme",
			"Gerekli tıbbi muayene, gözlük veya ilaç tedavisinin geciktirilmesi",
			"Sürekli devamsızlık veya gözetimsiz bırakılma",
			"Duygusal gereksinimlere duyarsızlık bulguları",
		),
		school_priority=True,
	),
	_prob(
		"15", "II", "İstismar",
		(
			"Açıklanamayan morluk, yanık, kesi veya tekrarlayan fiziksel yaralanmalar",
			"Yetişkin veya akran temasında aşırı korku, irkilme ve savunmacı tutum",
			"Sözel aşağılanma, tehdit veya siber/akran zorbalığına maruz kalma",
			"Ani davranış değişikliği, içe kapanma veya travma belirtileri",
		),
		school_priority=True,
	),
	_prob(
		"16", "II", "Büyüme ve Gelişme",
		(
			"Yaşa göre boy, kilo veya BKİ persantil değerlerinde sapma (<5p veya >95p)",
			"Büyüme eğrisinde aşağı veya yukarı yönlü kanal kayması",
			"Yaşa uygun ince/kaba motor veya bilişsel gelişim geriliği",
			"Sosyal ve özbakım becerilerinde yaşıtlarının gerisinde kalma",
		),
		school_priority=True,
	),

	# --- ALAN III: FİZYOLOJİK ALAN (17..34) ---
	_prob(
		"17", "III", "İşitme",
		(
			"Normal konuşma sesini duymada güçlük veya sık tekrarlatma",
			"Okul işitme taramasında şüpheli/anormal sonuç",
			"Kulak ağrısı, dolgunluk, çınlama veya kulak akıntısı",
			"İşitme cihazı kullanımında veya bakımında uyumsuzluk",
			"Sınıfta sese yönelmeme veya yüksek sesle konuşma",
		),
		school_priority=True,
	),
	_prob(
		"18", "III", "Görme",
		(
			"Tahtayı veya yakını net görememe, gözlerini kısarak bakma",
			"Okul görme taramasında keskinlik kaybı (<10/10)",
			"Şaşılık, göz kayması veya göz tembelliği (ambliyopi) öyküsü",
			"Gözde kızarıklık, sulanma, kaşıntı veya göz yorgunluğu baş ağrısı",
			"Önerilen gözlüğü düzenli kullanmama",
		),
		school_priority=True,
	),
	_prob(
		"19", "III", "Konuşma ve Dil",
		(
			"Kekemelik, artikülasyon bozukluğu veya anlaşılması güç konuşma",
			"Yaşına uygun cümle kurmada ve kelime dağarcığında gecikme",
			"Yönerge anlamada veya kendini sözel ifade etmede güçlük",
			"Ses kısıklığı veya ses tonu bozukluğu",
		),
	),
	_prob(
		"20", "III", "Ağız Sağlığı",
		(
			"Diş çürüğü, kırık diş veya eksik dişler",
			"Diş ağrısı veya sıcak/soğuk hassasiyeti",
			"Diş eti kızarıklığı, şişliği veya fırçalarken kanama",
			"Ağız içi aft, yara veya ağız kokusu (halitozis)",
			"Ortodontik aparey/tel kaynaklı mukozal tahriş",
		),
		school_priority=True,
	),
	_prob(
		"21", "III", "Biliş",
		(
			"Bellek, odaklanma veya problem çözme güçlüğü",
			"Zaman, yer veya durum oryantasyonunda azalma",
			"Öğrenme güçlüğü veya ders yönergelerini takipte zorlanma",
			"Kafa travması sonrası geçici konfüzyon/sersemlik",
		),
	),
	_prob(
		"22", "III", "Ağrı",
		(
			"Sözel olarak ağrı veya sızı ifadesi (baş, karın, kas-iskelet, dismenore)",
			"Yüz buruşturma, solukluk, terleme veya ağrıyan bölgeyi koruma postürü",
			"Ağrı nedeniyle derse devam edememe ve huzursuzluk",
			"Taşikardi veya vital bulgularda ağrıya bağlı değişim",
		),
		school_priority=True,
	),
	_prob(
		"23", "III", "Bilinç",
		(
			"Baş dönmesi, göz kararması veya senkop (bayılma / bayılma hissi)",
			"Uyaranlara yanıtta azalma, uyku hali veya letarji",
			"Epileptik nöbet / konvülsiyon veya nöbet sonrası postiktal uyku hali",
		),
	),
	_prob(
		"24", "III", "Cilt",
		(
			"Sıyrık, kesi, laserasyon, ezik veya morluk (ekimoz)",
			"Kızarıklık, ürtiker, alerjik döküntü veya egzama/atopik dermatit",
			"Kaşıntı, böcek ısırığı veya saç derisinde pediküloz (bit/sirke)",
			"Birinci/ikinci derece yanık veya güneş yanığı",
			"Yara yerinde akıntı, şişlik veya gecikmiş iyileşme",
		),
		school_priority=True,
	),
	_prob(
		"25", "III", "Nöromüsküler / İskelet İşlevi",
		(
			"Burkulma, incinme, şişlik veya eklem hareket açıklığında kısıtlılık",
			"Kas güçsüzlüğü, kramp veya koordinasyon/denge güçlüğü",
			"Skolyoz, kifoz veya duruş (postür) bozukluğu bulgusu",
			"Yürüme güçlüğü, atel/ortez/tekerlekli sandalye kullanım gereksinimi",
			"Kırık şüphesi, deformite veya ekstremite üzerine basamama",
		),
		school_priority=True,
	),
	_prob(
		"26", "III", "Solunum",
		(
			"Nefes darlığı (dispne), hızlı solunum veya eforla tıkanma",
			"Hırıltılı solunum (wheezing) veya astım atağı bulguları",
			"Kuru veya balgamlı öksürük, burun tıkanıklığı/akıntısı",
			"Oksijen satürasyonunda (SpO2) düşüş (<%95)",
			"Alerjik rinit veya bronkospazm tetikleyicilerine duyarlılık",
		),
		school_priority=True,
	),
	_prob(
		"27", "III", "Dolaşım",
		(
			"Kan basıncı (tansiyon) yüksekliği veya ortostatik hipotansiyon",
			"Çarpıntı (taşikardi), bradikardi veya düzensiz nabız",
			"Burun kanaması (epistaksis)",
			"Soğuk, soluk veya siyanoze ekstremiteler",
			"Bilinen doğumsal kalp hastalığı/üfürüm nedeniyle efor kısıtlılığı",
		),
	),
	_prob(
		"28", "III", "Sindirim - Hidrasyon",
		(
			"Bulantı, kusma veya iştahsızlık",
			"Mide yanması, reflü veya hazımsızlık yakınması",
			"Yetersiz sıvı alımı, ağız kuruluğu veya dehidratasyon bulguları",
			"Çölyak veya laktoz intoleransına bağlı sindirim rahatsızlığı",
		),
	),
	_prob(
		"29", "III", "Bağırsak İşlevi",
		(
			"İshal (diyare) veya artmış bağırsak sesleri/kramp",
			"Kabızlık (konstipasyon) veya dışkılama güçlüğü",
			"Karın şişkinliği ve gaz sancısı",
			"Dışkı kaçırma (enkoprezis)",
		),
	),
	_prob(
		"30", "III", "Üriner İşlev",
		(
			"İdrar yaparken yanma, ağrı (dizüri) veya sık idrara çıkma",
			"İdrar kaçırma (enürezis) veya acil idrar hissi",
			"Koyu renkli veya kötü kokulu idrar",
		),
	),
	_prob(
		"31", "III", "Üreme İşlevi",
		(
			"Şiddetli adet sancısı (dismenore) veya düzensiz menstrüasyon",
			"Menstrüel hijyen yönetimi konusunda destek gereksinimi",
			"Genital bölgede tahriş, ağrı veya akıntı yakınması",
		),
	),
	_prob(
		"32", "III", "Gebelik",
		(
			"Gebelik izlemi veya prenatal bakım gereksinimi (yetişkin personel)",
			"Gebeliğe bağlı bulantı, yorgunluk veya ödem",
			"Çalışma ortamı ergonomik ve enfeksiyon risklerinden korunma ihtiyacı",
		),
	),
	_prob(
		"33", "III", "Doğum Sonrası",
		(
			"Doğum sonrası iyileşme ve emzirme/süt sağma desteği gereksinimi (personel)",
			"Yorgunluk, meme hassasiyeti veya duygudurum değişimleri",
			"Doğum sonrası işe dönüş sürecinde çalışma ve dinlenme düzeni uyumu ihtiyacı",
		),
	),
	_prob(
		"34", "III", "Bulaşıcı / Enfeksiyöz Durum",
		(
			"Yüksek ateş (>=37.8 °C), titreme veya halsizlik",
			"Boğaz ağrısı, tonsillit veya üst solunum yolu enfeksiyonu bulguları",
			"Döküntülü veya bulaşıcı çocukluk çağı hastalığı şüphesi (suçiçeği, el-ayak-ağız, kızıl vb.)",
			"Konjonktivit, akut gastroenterit veya influenza/viral salgın teması",
			"Eksik bağışıklama / aşı takvimi gecikmesi",
		),
		school_priority=True,
	),

	# --- ALAN IV: SAĞLIKLA İLGİLİ DAVRANIŞLAR ALANI (35..42) ---
	_prob(
		"35", "IV", "Beslenme",
		(
			"Yaş ve aktiviteye göre aşırı kalori/paketli gıda tüketimi (fazla kilo/obezite)",
			"Kahvaltı atlama, öğün düzensizliği veya yetersiz protein/sebze alımı",
			"Gıda alerjisi (süt, yumurta, kuruyemiş vb.) veya Çölyak glütensiz diyet gereksinimi",
			"Tip 1 Diyabet karbonhidrat sayımı ve ara öğün dengesi ihtiyacı",
			"Demir veya vitamin eksikliğine bağlı beslenme yetersizliği",
		),
		school_priority=True,
	),
	_prob(
		"36", "IV", "Uyku ve Dinlenme Örüntüsü",
		(
			"Gece geç uyuma (ekran maruziyeti) ve yetersiz uyku süresi",
			"Ders sırasında uyuklama, sabah uyanmada güçlük ve gün içi yorgunluk",
			"Uykuya dalmada güçlük veya sık gece uyanmaları",
		),
	),
	_prob(
		"37", "IV", "Fiziksel Aktivite",
		(
			"Hareketsiz (sedanter) yaşam tarzı ve uzun ekran süresi",
			"Yaşına uygun düzenli spor/egzersiz alışkanlığının olmaması",
			"Kronik hastalık veya ortopedik durum nedeniyle uyarlanmış beden eğitimi ihtiyacı",
			"Fiziksel aktivite sırasında çabuk yorulma",
		),
		school_priority=True,
	),
	_prob(
		"38", "IV", "Kişisel Bakım / Hijyen",
		(
			"Yetersiz el yıkama alışkanlığı (tuvalet sonrası / yemek öncesi)",
			"Düzensiz diş fırçalama ve ağız bakımı",
			"Saç, tırnak ve beden temizliğinde eksiklik",
			"Terleme sonrası kıyafet/hijyen yönetiminde yetersizlik",
		),
	),
	_prob(
		"39", "IV", "Madde Kullanımı",
		(
			"Tütün, elektronik sigara veya pasif duman maruziyeti",
			"Aşırı kafein / enerji içeceği tüketimi",
			"Zararlı veya bağımlılık yapıcı madde deneme riski",
		),
	),
	_prob(
		"40", "IV", "Aile Planlaması",
		(
			"Üreme sağlığı ve aile planlaması danışmanlığı gereksinimi (yetişkin)",
			"Yöntem kullanımı hakkında bilgi eksikliği",
			"Uygun sağlık kuruluşuna veya danışmanlık birimine yönlendirme ihtiyacı",
		),
	),
	_prob(
		"41", "IV", "Sağlık Bakımı Gözetimi",
		(
			"Periyodik okul sağlığı taraması veya uzman kontrol randevusuna gitmeme",
			"Sevk edilen uzman hekim (göz, KBB, kardiyoloji, endokrinoloji) sonucunu getirmeme",
			"Önerilen koruyucu sağlık planını sürdürmede aksama",
		),
	),
	_prob(
		"42", "IV", "İlaç Rejimi",
		(
			"Reçeteli düzenli ilacı (insülin, inhaler, antiepileptik vb.) zamanında veya doğru dozda almama",
			"Okulda acil ilaç bulundurmama (adrenalin oto-enjektörü, kurtarıcı inhaler, glukagon)",
			"İlaç uygulama tekniğinde (inhaler/spacer, insülin kalemi) hata",
			"Veli ilaç onam formu veya güncel hekim reçetesinin eksikliği",
			"İlaç yan etkilerini veya saklama koşullarını (soğuk zincir) bilmeme",
		),
		school_priority=True,
	),
]

OMAHA_PROBLEMS_BY_CODE: dict[str, dict[str, Any]] = {p["code"]: p for p in OMAHA_PROBLEMS}


# Tam 75 Standart Omaha Girişim Odak/Hedefi + 76 (Diğer)
OMAHA_TARGETS: list[dict[str, str]] = [
	{"code": "01", "name": "Anatomi / Fizyoloji"},
	{"code": "02", "name": "Öfke Yönetimi"},
	{"code": "03", "name": "Davranış Değişikliği"},
	{"code": "04", "name": "Mesane Bakımı"},
	{"code": "05", "name": "Bağlanma / Aile-Çocuk İlişkisi"},
	{"code": "06", "name": "Bağırsak Bakımı"},
	{"code": "07", "name": "Solunum Bakımı (İnhaler / Nebül / Egzersiz)"},
	{"code": "08", "name": "Bakım Verme / Ebeveynlik Becerileri"},
	{"code": "09", "name": "Alçı / Atel Bakımı"},
	{"code": "10", "name": "İletişim"},
	{"code": "11", "name": "Toplum Hizmetleri / Okul Dışı Kaynaklar"},
	{"code": "12", "name": "Bakımın Sürekliliği"},
	{"code": "13", "name": "Baş Etme Becerileri"},
	{"code": "14", "name": "Gündüz Bakımı / Eğitim Ortamı Düzenlemesi"},
	{"code": "15", "name": "Gelişimsel Bakım ve Tarama"},
	{"code": "16", "name": "Beslenme ve Diyet Yönetimi"},
	{"code": "17", "name": "Disiplin / Olumlu Davranış Desteği"},
	{"code": "18", "name": "Pansuman Değişimi / Yara Örtüsü"},
	{"code": "19", "name": "Dayanıklı Tıbbi Ekipman / Cihaz (Glukometre, Nebülizatör vb.)"},
	{"code": "20", "name": "Eğitim / Okul Başarısı ve Devam Desteği"},
	{"code": "21", "name": "İstihdam / Çalışma Koşulları"},
	{"code": "22", "name": "Yaşam Sonu Bakımı"},
	{"code": "23", "name": "Çevre Düzenlemesi / Ergonomi ve Hijyen"},
	{"code": "24", "name": "Egzersiz / Fiziksel Aktivite Planı"},
	{"code": "25", "name": "Aile Planlaması Bakımı"},
	{"code": "26", "name": "Besleme / Yutma ve Öğün Desteği"},
	{"code": "27", "name": "Mali Kaynaklar / Sosyal Yardım Yönlendirmesi"},
	{"code": "28", "name": "Gıda Güvenliği ve Alerjen Kontrolü"},
	{"code": "29", "name": "Ayak Bakımı"},
	{"code": "30", "name": "Yürüme ve Hareket Eğitimi"},
	{"code": "31", "name": "Genetik Danışmanlık Yönlendirmesi"},
	{"code": "32", "name": "Büyüme ve Gelişme İzlemi (Boy / Kilo / Persantil)"},
	{"code": "33", "name": "Ev / Yaşam Ortamı Değerlendirmesi"},
	{"code": "34", "name": "Ev İdaresi"},
	{"code": "35", "name": "Konut / Barınma Desteği"},
	{"code": "36", "name": "Enfeksiyon Önlemleri (El Hijyeni / İzolasyon)"},
	{"code": "37", "name": "Sağlık ve Tıbbi Bakım Etkileşimi"},
	{"code": "38", "name": "Tercüman / İletişim Desteği"},
	{"code": "39", "name": "Laboratuvar Bulguları İzlemi"},
	{"code": "40", "name": "Hukuki / Çocuk Koruma Bildirim Süreci"},
	{"code": "41", "name": "Tıbbi / Diş Bakımı (Uzman Hekim Sevk ve Takibi)"},
	{"code": "42", "name": "İlaç Uygulaması"},
	{"code": "43", "name": "İlaç Koordinasyonu ve Reçete/Onam Kontrolü"},
	{"code": "44", "name": "İlaç Etkisi ve Yan Etki İzlemi"},
	{"code": "45", "name": "İlaç Hazırlama ve Saklama (Soğuk Zincir / Acil Kit)"},
	{"code": "46", "name": "Hareketlilik / Transfer Desteği"},
	{"code": "47", "name": "Hemşirelik Bakımı ve İlk Yardım"},
	{"code": "48", "name": "Besin Takviyeleri / Vitamin-Mineral Desteği"},
	{"code": "49", "name": "Mesleki / Ergonomik Terapi Desteği"},
	{"code": "50", "name": "Ostomi / Kateter Bakımı"},
	{"code": "51", "name": "Diğer Toplum Kaynakları"},
	{"code": "52", "name": "Ağrı ve Rahatlatma Önlemleri (Soğuk/Sıcak Uygulama, İstirahat)"},
	{"code": "53", "name": "Ebeveynlik / Veli Rehberliği"},
	{"code": "54", "name": "Kişisel Bakım ve Beden Hijyeni"},
	{"code": "55", "name": "Fizik Tedavi / Postür Egzersizleri"},
	{"code": "56", "name": "Pozisyon Verme (Yarı Oturur / Koma Pozisyonu vb.)"},
	{"code": "57", "name": "Dinlenme ve Uyku Düzeni"},
	{"code": "58", "name": "Güvenlik ve Acil Eylem Protokolü (Nöbet / Anafilaksi / Hipoglisemi)"},
	{"code": "59", "name": "Tarama Prosedürleri (Görme, İşitme, Skolyoz, Pediküloz, Ağız-Diş)"},
	{"code": "60", "name": "Hastalık / Yaralanma Bakımı"},
	{"code": "61", "name": "Belirti ve Bulgular (Vital Bulgu / Semptom Takibi)"},
	{"code": "62", "name": "Cilt Bakımı"},
	{"code": "63", "name": "Sosyal Hizmet / Rehberlik Servisi (PDR) İşbirliği"},
	{"code": "64", "name": "Manevi Bakım"},
	{"code": "65", "name": "Örnek Toplama / Hızlı Test (Kan Şekeri Ölçümü vb.)"},
	{"code": "66", "name": "Konuşma ve Dil Terapisi Yönlendirmesi"},
	{"code": "67", "name": "Uyarıcı / Gelişimsel Destek"},
	{"code": "68", "name": "Stres Yönetimi ve Gevşeme Teknikleri"},
	{"code": "69", "name": "Madde Kullanımını Önleme / Bırakma"},
	{"code": "70", "name": "Malzeme ve İlk Yardım Ekipmanı"},
	{"code": "71", "name": "Destek Grubu / Akran Desteği"},
	{"code": "72", "name": "Destek Sistemi (Aile - Öğretmen - Revir İşbirliği)"},
	{"code": "73", "name": "Ulaşım / Güvenli Nakil (112 / Veli Teslimi)"},
	{"code": "74", "name": "Sağlam Çocuk / Koruyucu Bağışıklama (Aşı Takibi)"},
	{"code": "75", "name": "Yara Bakımı"},
	{"code": "76", "name": "Diğer (Okula / Vakaya Özgü Harici Odak)"},
]

OMAHA_TARGETS_BY_CODE: dict[str, dict[str, str]] = {t["code"]: t for t in OMAHA_TARGETS}


def _tr_fold(text: Any) -> str:
	raw = str(text or "").strip()
	if not raw:
		return ""
	tr_map = str.maketrans({
		"İ": "i", "I": "i", "ı": "i",
		"Ğ": "g", "ğ": "g",
		"Ü": "u", "ü": "u",
		"Ş": "s", "ş": "s",
		"Ö": "o", "ö": "o",
		"Ç": "c", "ç": "c",
		"Â": "a", "â": "a",
		"Î": "i", "î": "i",
		"Û": "u", "û": "u",
	})
	return re.sub(r"\s+", " ", raw.translate(tr_map).lower()).strip()


def clamp_bdd_score(val: Any, default: int = 3) -> int:
	try:
		iv = int(float(val))
	except Exception:
		iv = int(default)
	return max(1, min(5, iv))


def format_bdd_progress_badge(evaluations: list[dict[str, Any]]) -> str:
	"""Giriş -> son değerlendirme arasındaki BDD (Bilgi, Davranış, Durum) puan gelişimini özet rozet metnine çevirir."""
	if not evaluations:
		return "BDD Puanı Girilmedi"
	first = evaluations[0]
	k1 = clamp_bdd_score(first.get("knowledge_score"), 3)
	b1 = clamp_bdd_score(first.get("behavior_score"), 3)
	s1 = clamp_bdd_score(first.get("status_score"), 3)
	if len(evaluations) == 1:
		st_lbl = str(first.get("eval_stage") or "Giriş")
		return f"Bilgi: {k1} | Davranış: {b1} | Durum: {s1} ({st_lbl})"
	last = evaluations[-1]
	k2 = clamp_bdd_score(last.get("knowledge_score"), k1)
	b2 = clamp_bdd_score(last.get("behavior_score"), b1)
	s2 = clamp_bdd_score(last.get("status_score"), s1)
	return f"Bilgi: {k1}→{k2} | Davranış: {b1}→{b2} | Durum: {s1}→{s2}"


def get_omaha_problems(*, school_priority_only: bool = False, domain_code: str = "", search_query: str = "") -> list[dict[str, Any]]:
	"""Omaha problemlerini öncelik, alan ve Türkçe arama metnine göre filtreleyerek döndürür."""
	items = list(OMAHA_PROBLEMS)
	if school_priority_only:
		items = [p for p in items if p.get("is_school_priority")]
	if domain_code and domain_code in OMAHA_DOMAINS:
		items = [p for p in items if p["domain_code"] == domain_code]
	q = _tr_fold(search_query)
	if q:
		filtered: list[dict[str, Any]] = []
		for p in items:
			hay = _tr_fold(f"{p['code']} {p['name']} {p['domain_name']} {' '.join(p['signs_symptoms'])}")
			if q in hay:
				filtered.append(p)
		items = filtered
	return items


# ==============================================================================
# 2. VERİTABANI ŞEMASI (5 TABLO) VE GÜVENLİ MİGRASYON
# ==============================================================================

DEFAULT_STARTER_TEMPLATES: list[dict[str, Any]] = [
	{
		"title": "Astım & İnhaler Okul İzlem Şablonu",
		"template_type": "Özel Form",
		"category_tag": "Solunum / Astım",
		"description": "Astım tanılı öğrencilerin tetikleyici, kurtarıcı inhaler ve beden eğitimi uyum takibi.",
		"schema_fields": [
			{"key": "tetikleyiciler", "label": "Bilinen Tetikleyiciler", "type": "Kısa Metin", "options": []},
			{"key": "inhaler_yeri", "label": "Kurtarıcı İnhaler Bulunduğu Yer", "type": "Seçenek Listesi", "options": ["Öğrencinin Çantasında", "Revir Kilitli Dolabında", "Sınıf Öğretmeninde", "Hem Öğrencide Hem Revirde"]},
			{"key": "spacer_uyumu", "label": "İnhaler / Spacer Kullanım Tekniği Doğrulandı", "type": "Onay Kutusu", "options": []},
			{"key": "acil_eylem", "label": "Atak Anında Okul İçi Müdahale ve Sevk Adımları", "type": "Uzun Metin", "options": []},
		],
	},
	{
		"title": "Tip 1 Diyabet Okul Güvenlik Şablonu",
		"template_type": "Özel Form",
		"category_tag": "Endokrin / Diyabet",
		"description": "Hipoglisemi/hiperglisemi eşikleri, sensör/glukometre kontrolü ve acil glukagon protokolü.",
		"schema_fields": [
			{"key": "hedef_aralik", "label": "Hedef Kan Şekeri Aralığı (mg/dL)", "type": "Kısa Metin", "options": []},
			{"key": "olcum_yontemi", "label": "İzlem Yöntemi", "type": "Seçenek Listesi", "options": ["CGM Sensör + Glukometre", "Parmak Ucu Glukometre", "İnsülin Pompası + CGM"]},
			{"key": "hipo_kiti_hazir", "label": "Sınıfta ve Revirde Meyve Suyu / Glukagon Kiti Hazır", "type": "Onay Kutusu", "options": []},
			{"key": "mudahale_plani", "label": "Hipoglisemi (<70 mg/dL) ve Hiperglisemi (>250 mg/dL) Eylem Notu", "type": "Uzun Metin", "options": []},
		],
	},
	{
		"title": "Besin Alerjisi & Anafilaksi Eylem Şablonu",
		"template_type": "Özel Form",
		"category_tag": "Alerji / Anafilaksi",
		"description": "Ciddi besin/arı alerjisi olan öğrencilerde yemekhane önlemleri ve adrenalin oto-enjektör planı.",
		"schema_fields": [
			{"key": "alerjen_maddeler", "label": "Kesin Kaçınılacak Alerjenler", "type": "Kısa Metin", "options": []},
			{"key": "oto_enjektor", "label": "Adrenalin Oto-Enjektör Durumu", "type": "Seçenek Listesi", "options": ["Revirde Mevcut", "Öğrencinin Yanında", "Reçete Bekleniyor", "Hekim Gerek Görmedi"]},
			{"key": "yemekhane_bildirimi", "label": "Yemekhane ve Sınıf Öğretmeni Bilgilendirildi", "type": "Onay Kutusu", "options": []},
			{"key": "reaksiyon_adimlari", "label": "Ürtiker / Solunum Sıkıntısı Anında Acil Müdahale Planı", "type": "Uzun Metin", "options": []},
		],
	},
]


def ensure_omaha_and_template_tables(connection: sqlite3.Connection) -> None:
	"""Omaha bakım planları, 4 kategorili girişimler, BDD değerlendirmeleri ve kişisel şablon tablolarını oluşturur."""
	connection.executescript(
		"""
		CREATE TABLE IF NOT EXISTS omaha_care_plans (
			id INTEGER PRIMARY KEY AUTOINCREMENT,
			student_id INTEGER NOT NULL REFERENCES students(id) ON DELETE CASCADE,
			visit_id INTEGER REFERENCES visits(id) ON DELETE SET NULL,
			domain_code TEXT NOT NULL,
			domain_name TEXT NOT NULL,
			problem_code TEXT NOT NULL,
			problem_name TEXT NOT NULL,
			scope_modifier TEXT NOT NULL DEFAULT 'Birey',
			status_modifier TEXT NOT NULL DEFAULT 'Mevcut',
			signs_selected_json TEXT NOT NULL DEFAULT '[]',
			signs_custom_json TEXT NOT NULL DEFAULT '[]',
			clinical_summary TEXT DEFAULT '',
			plan_status TEXT NOT NULL DEFAULT 'Aktif - İzlemde',
			reviewed_by TEXT DEFAULT '',
			created_at TEXT NOT NULL,
			updated_at TEXT NOT NULL
		);
		CREATE INDEX IF NOT EXISTS idx_omaha_cp_student ON omaha_care_plans(student_id, created_at DESC);

		CREATE TABLE IF NOT EXISTS omaha_plan_interventions (
			id INTEGER PRIMARY KEY AUTOINCREMENT,
			plan_id INTEGER NOT NULL REFERENCES omaha_care_plans(id) ON DELETE CASCADE,
			category TEXT NOT NULL,
			target_code TEXT DEFAULT '',
			target_name TEXT NOT NULL,
			custom_detail TEXT DEFAULT '',
			is_custom INTEGER NOT NULL DEFAULT 0,
			sort_order INTEGER NOT NULL DEFAULT 0
		);
		CREATE INDEX IF NOT EXISTS idx_omaha_int_plan ON omaha_plan_interventions(plan_id, sort_order);

		CREATE TABLE IF NOT EXISTS omaha_plan_evaluations (
			id INTEGER PRIMARY KEY AUTOINCREMENT,
			plan_id INTEGER NOT NULL REFERENCES omaha_care_plans(id) ON DELETE CASCADE,
			eval_stage TEXT NOT NULL DEFAULT 'Giriş',
			eval_date TEXT NOT NULL,
			knowledge_score INTEGER NOT NULL CHECK(knowledge_score BETWEEN 1 AND 5),
			behavior_score INTEGER NOT NULL CHECK(behavior_score BETWEEN 1 AND 5),
			status_score INTEGER NOT NULL CHECK(status_score BETWEEN 1 AND 5),
			eval_note TEXT DEFAULT '',
			evaluated_by TEXT DEFAULT ''
		);
		CREATE INDEX IF NOT EXISTS idx_omaha_eval_plan ON omaha_plan_evaluations(plan_id, id ASC);

		CREATE TABLE IF NOT EXISTS care_plan_templates (
			id INTEGER PRIMARY KEY AUTOINCREMENT,
			title TEXT NOT NULL UNIQUE,
			template_type TEXT NOT NULL DEFAULT 'Özel Form',
			category_tag TEXT DEFAULT 'Genel',
			description TEXT DEFAULT '',
			schema_fields_json TEXT NOT NULL DEFAULT '[]',
			default_values_json TEXT NOT NULL DEFAULT '{}',
			created_by TEXT DEFAULT '',
			created_at TEXT NOT NULL,
			updated_at TEXT NOT NULL
		);

		CREATE TABLE IF NOT EXISTS custom_template_records (
			id INTEGER PRIMARY KEY AUTOINCREMENT,
			student_id INTEGER NOT NULL REFERENCES students(id) ON DELETE CASCADE,
			template_id INTEGER REFERENCES care_plan_templates(id) ON DELETE SET NULL,
			visit_id INTEGER REFERENCES visits(id) ON DELETE SET NULL,
			template_title TEXT NOT NULL,
			schema_snapshot_json TEXT NOT NULL DEFAULT '[]',
			field_values_json TEXT NOT NULL DEFAULT '{}',
			extra_notes TEXT DEFAULT '',
			record_status TEXT NOT NULL DEFAULT 'Aktif - İzlemde',
			reviewed_by TEXT DEFAULT '',
			created_at TEXT NOT NULL,
			updated_at TEXT NOT NULL
		);
		CREATE INDEX IF NOT EXISTS idx_cust_tpl_student ON custom_template_records(student_id, created_at DESC);
		"""
	)

	# İleride eklenecek sütunlar için güvenli PRAGMA kontrolü
	omaha_cols = {r[1] for r in connection.execute("PRAGMA table_info(omaha_care_plans)").fetchall()}
	for col_nm, col_def in (
		("clinical_summary", "TEXT DEFAULT ''"),
		("plan_status", "TEXT NOT NULL DEFAULT 'Aktif - İzlemde'"),
		("reviewed_by", "TEXT DEFAULT ''"),
	):
		if col_nm not in omaha_cols:
			connection.execute(f"ALTER TABLE omaha_care_plans ADD COLUMN {col_nm} {col_def}")

	seed_default_care_templates(connection)


def seed_default_care_templates(connection: sqlite3.Connection) -> int:
	"""İlk kurulumda 3 adet düzenlenebilir/silinebilir başlangıç okul sağlığı şablonunu tek seferlik ekler."""
	flag_key = "omaha_starter_templates_v1"
	has_settings = connection.execute(
		"SELECT 1 FROM sqlite_master WHERE type='table' AND name='app_settings'"
	).fetchone()
	if has_settings:
		row_f = connection.execute("SELECT value FROM app_settings WHERE key=?", (flag_key,)).fetchone()
		if row_f and str(row_f[0] or "").strip() == "1":
			return 0

	now_iso = datetime.now().isoformat(timespec="minutes")
	inserted = 0
	for tpl in DEFAULT_STARTER_TEMPLATES:
		exists = connection.execute("SELECT 1 FROM care_plan_templates WHERE title=?", (tpl["title"],)).fetchone()
		if exists:
			continue
		connection.execute(
			"""INSERT INTO care_plan_templates(
				title, template_type, category_tag, description,
				schema_fields_json, default_values_json, created_by, created_at, updated_at
			) VALUES (?, ?, ?, ?, ?, '{}', 'Sistem Başlangıç Şablonu', ?, ?)""",
			(
				tpl["title"],
				tpl["template_type"],
				tpl["category_tag"],
				tpl["description"],
				json.dumps(tpl["schema_fields"], ensure_ascii=False),
				now_iso,
				now_iso,
			),
		)
		inserted += 1

	if has_settings:
		connection.execute(
			"INSERT INTO app_settings(key, value) VALUES (?, '1') ON CONFLICT(key) DO UPDATE SET value='1'",
			(flag_key,),
		)
	return inserted


# ==============================================================================
# 3. OMAHA BAKIM PLANI, GİRİŞİM VE BDD DEĞERLENDİRME CRUD MOTORU
# ==============================================================================

def _clean_str_list(items: list[Any] | None) -> list[str]:
	out: list[str] = []
	seen: set[str] = set()
	for raw in (items or []):
		val = re.sub(r"\s+", " ", str(raw or "").strip())
		if not val:
			continue
		fk = _tr_fold(val)
		if fk not in seen:
			seen.add(fk)
			out.append(val)
	return out


def save_omaha_care_plan(
	connect_db_fn: Callable[[], sqlite3.Connection],
	*,
	student_id: int,
	problem_code: str,
	scope_modifier: str = "Birey",
	status_modifier: str = "Mevcut",
	signs_selected: list[str] | None = None,
	signs_custom: list[str] | None = None,
	interventions: list[dict[str, Any]] | None = None,
	initial_bdd: dict[str, Any] | None = None,
	clinical_summary: str = "",
	plan_status: str = "Aktif - İzlemde",
	reviewed_by: str = "",
	visit_id: int | None = None,
	plan_id: int | None = None,
) -> int:
	"""
	Omaha bakım planını, 4 kategorili girişim satırlarını ve başlangıç BDD değerlendirmesini
	atomik olarak kaydeder veya günceller; kaydedilen plan_id değerini döndürür.
	"""
	p_code = str(problem_code or "").strip().zfill(2)
	prob = OMAHA_PROBLEMS_BY_CODE.get(p_code)
	if prob is None:
		raise ValueError(f"Geçersiz Omaha problem kodu: {problem_code!r}")

	eff_scope = scope_modifier if scope_modifier in OMAHA_MODIFIERS_SCOPE else "Birey"
	eff_status = status_modifier if status_modifier in OMAHA_MODIFIERS_STATUS else "Mevcut"
	eff_plan_stat = plan_status if plan_status in OMAHA_PLAN_STATUS_OPTIONS else "Aktif - İzlemde"
	clean_sel_signs = _clean_str_list(signs_selected)
	clean_cus_signs = _clean_str_list(signs_custom)
	now_iso = datetime.now().isoformat(timespec="minutes")

	with connect_db_fn() as conn:
		ensure_omaha_and_template_tables(conn)
		if plan_id is not None:
			conn.execute(
				"""UPDATE omaha_care_plans
				   SET visit_id=?, domain_code=?, domain_name=?, problem_code=?, problem_name=?,
				       scope_modifier=?, status_modifier=?, signs_selected_json=?, signs_custom_json=?,
				       clinical_summary=?, plan_status=?, reviewed_by=?, updated_at=?
				   WHERE id=? AND student_id=?""",
				(
					int(visit_id) if visit_id else None,
					prob["domain_code"],
					prob["domain_name"],
					prob["code"],
					prob["name"],
					eff_scope,
					eff_status,
					json.dumps(clean_sel_signs, ensure_ascii=False),
					json.dumps(clean_cus_signs, ensure_ascii=False),
					str(clinical_summary or "").strip(),
					eff_plan_stat,
					str(reviewed_by or "").strip(),
					now_iso,
					int(plan_id),
					int(student_id),
				),
			)
			target_plan_id = int(plan_id)
			conn.execute("DELETE FROM omaha_plan_interventions WHERE plan_id=?", (target_plan_id,))
		else:
			cur = conn.execute(
				"""INSERT INTO omaha_care_plans(
					student_id, visit_id, domain_code, domain_name, problem_code, problem_name,
					scope_modifier, status_modifier, signs_selected_json, signs_custom_json,
					clinical_summary, plan_status, reviewed_by, created_at, updated_at
				) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)""",
				(
					int(student_id),
					int(visit_id) if visit_id else None,
					prob["domain_code"],
					prob["domain_name"],
					prob["code"],
					prob["name"],
					eff_scope,
					eff_status,
					json.dumps(clean_sel_signs, ensure_ascii=False),
					json.dumps(clean_cus_signs, ensure_ascii=False),
					str(clinical_summary or "").strip(),
					eff_plan_stat,
					str(reviewed_by or "").strip(),
					now_iso,
					now_iso,
				),
			)
			target_plan_id = int(cur.lastrowid)

		for idx, item in enumerate(interventions or []):
			if not isinstance(item, dict):
				continue
			cat = str(item.get("category") or "").strip()
			if cat not in OMAHA_INTERVENTION_CATEGORIES:
				cat = OMAHA_INTERVENTION_CATEGORIES[0]
			t_code = str(item.get("target_code") or "").strip()
			if t_code and t_code.isdigit():
				t_code = t_code.zfill(2)
			t_obj = OMAHA_TARGETS_BY_CODE.get(t_code)
			t_name = str(item.get("target_name") or (t_obj["name"] if t_obj else "")).strip()
			c_detail = str(item.get("custom_detail") or "").strip()
			if not t_name and c_detail:
				t_code = t_code or "76"
				t_name = c_detail
			if not t_name:
				continue
			is_cust = 1 if (bool(item.get("is_custom")) or t_code == "76" or t_code not in OMAHA_TARGETS_BY_CODE) else 0
			conn.execute(
				"""INSERT INTO omaha_plan_interventions(
					plan_id, category, target_code, target_name, custom_detail, is_custom, sort_order
				) VALUES (?, ?, ?, ?, ?, ?, ?)""",
				(target_plan_id, cat, t_code, t_name, c_detail, is_cust, idx),
			)

		if initial_bdd is not None and plan_id is None:
			st_val = str(initial_bdd.get("eval_stage") or "Giriş")
			if st_val not in OMAHA_EVAL_STAGES:
				st_val = "Giriş"
			conn.execute(
				"""INSERT INTO omaha_plan_evaluations(
					plan_id, eval_stage, eval_date, knowledge_score, behavior_score, status_score, eval_note, evaluated_by
				) VALUES (?, ?, ?, ?, ?, ?, ?, ?)""",
				(
					target_plan_id,
					st_val,
					str(initial_bdd.get("eval_date") or now_iso),
					clamp_bdd_score(initial_bdd.get("knowledge_score", initial_bdd.get("knowledge", 3))),
					clamp_bdd_score(initial_bdd.get("behavior_score", initial_bdd.get("behavior", 3))),
					clamp_bdd_score(initial_bdd.get("status_score", initial_bdd.get("status", 3))),
					str(initial_bdd.get("eval_note") or "").strip(),
					str(initial_bdd.get("evaluated_by") or reviewed_by or "").strip(),
				),
			)

	return target_plan_id


def add_omaha_evaluation(
	connect_db_fn: Callable[[], sqlite3.Connection],
	*,
	plan_id: int,
	eval_stage: str,
	knowledge_score: int,
	behavior_score: int,
	status_score: int,
	eval_note: str = "",
	evaluated_by: str = "",
	eval_date: str = "",
) -> int:
	"""Mevcut Omaha planına Ara İzlem veya Çıkış BDD (1-5 Likert) puanlaması ekler."""
	eff_stage = eval_stage if eval_stage in OMAHA_EVAL_STAGES else "Ara İzlem"
	now_iso = str(eval_date or datetime.now().isoformat(timespec="minutes"))
	with connect_db_fn() as conn:
		ensure_omaha_and_template_tables(conn)
		cur = conn.execute(
			"""INSERT INTO omaha_plan_evaluations(
				plan_id, eval_stage, eval_date, knowledge_score, behavior_score, status_score, eval_note, evaluated_by
			) VALUES (?, ?, ?, ?, ?, ?, ?, ?)""",
			(
				int(plan_id),
				eff_stage,
				now_iso,
				clamp_bdd_score(knowledge_score),
				clamp_bdd_score(behavior_score),
				clamp_bdd_score(status_score),
				str(eval_note or "").strip(),
				str(evaluated_by or "").strip(),
			),
		)
		if eff_stage == "Çıkış":
			conn.execute(
				"UPDATE omaha_care_plans SET plan_status='Tamamlandı - Hedefe Ulaşıldı', updated_at=? WHERE id=?",
				(now_iso, int(plan_id)),
			)
		else:
			conn.execute("UPDATE omaha_care_plans SET updated_at=? WHERE id=?", (now_iso, int(plan_id)))
		return int(cur.lastrowid)


def update_omaha_plan_status(
	connect_db_fn: Callable[[], sqlite3.Connection],
	plan_id: int,
	new_status: str,
) -> None:
	eff = new_status if new_status in OMAHA_PLAN_STATUS_OPTIONS else "Aktif - İzlemde"
	with connect_db_fn() as conn:
		ensure_omaha_and_template_tables(conn)
		conn.execute(
			"UPDATE omaha_care_plans SET plan_status=?, updated_at=? WHERE id=?",
			(eff, datetime.now().isoformat(timespec="minutes"), int(plan_id)),
		)


def delete_omaha_care_plan(
	connect_db_fn: Callable[[], sqlite3.Connection],
	plan_id: int,
	student_id: int | None = None,
) -> None:
	with connect_db_fn() as conn:
		ensure_omaha_and_template_tables(conn)
		if student_id is not None:
			conn.execute("DELETE FROM omaha_care_plans WHERE id=? AND student_id=?", (int(plan_id), int(student_id)))
		else:
			conn.execute("DELETE FROM omaha_care_plans WHERE id=?", (int(plan_id),))


def _hydrate_omaha_plan_rows(conn: sqlite3.Connection, plan_rows: list[sqlite3.Row]) -> list[dict[str, Any]]:
	if not plan_rows:
		return []
	plan_ids = [int(r["id"]) for r in plan_rows]
	ph = ",".join("?" for _ in plan_ids)

	int_rows = conn.execute(
		f"SELECT * FROM omaha_plan_interventions WHERE plan_id IN ({ph}) ORDER BY sort_order ASC, id ASC",
		plan_ids,
	).fetchall()
	eval_rows = conn.execute(
		f"SELECT * FROM omaha_plan_evaluations WHERE plan_id IN ({ph}) ORDER BY id ASC",
		plan_ids,
	).fetchall()

	ints_by_plan: dict[int, list[dict[str, Any]]] = {}
	for ir in int_rows:
		d_ir = dict(ir)
		ints_by_plan.setdefault(int(d_ir["plan_id"]), []).append(d_ir)

	evals_by_plan: dict[int, list[dict[str, Any]]] = {}
	for er in eval_rows:
		d_er = dict(er)
		evals_by_plan.setdefault(int(d_er["plan_id"]), []).append(d_er)

	result: list[dict[str, Any]] = []
	for pr in plan_rows:
		d = dict(pr)
		pid = int(d["id"])
		try:
			d["signs_selected"] = json.loads(d.get("signs_selected_json") or "[]")
		except Exception:
			d["signs_selected"] = []
		try:
			d["signs_custom"] = json.loads(d.get("signs_custom_json") or "[]")
		except Exception:
			d["signs_custom"] = []
		d["interventions"] = ints_by_plan.get(pid, [])
		d["evaluations"] = evals_by_plan.get(pid, [])
		d["bdd_badge"] = format_bdd_progress_badge(d["evaluations"])
		result.append(d)
	return result


def get_student_omaha_plans(
	connect_db_fn: Callable[[], sqlite3.Connection],
	student_id: int,
) -> list[dict[str, Any]]:
	with connect_db_fn() as conn:
		ensure_omaha_and_template_tables(conn)
		rows = conn.execute(
			"SELECT * FROM omaha_care_plans WHERE student_id=? ORDER BY created_at DESC, id DESC",
			(int(student_id),),
		).fetchall()
		return _hydrate_omaha_plan_rows(conn, rows)


def get_omaha_plan_detail(
	connect_db_fn: Callable[[], sqlite3.Connection],
	plan_id: int,
) -> dict[str, Any] | None:
	with connect_db_fn() as conn:
		ensure_omaha_and_template_tables(conn)
		rows = conn.execute("SELECT * FROM omaha_care_plans WHERE id=?", (int(plan_id),)).fetchall()
		hydrated = _hydrate_omaha_plan_rows(conn, rows)
		return hydrated[0] if hydrated else None


def get_school_active_omaha_plans(
	connect_db_fn: Callable[[], sqlite3.Connection],
	limit: int = 50,
) -> list[dict[str, Any]]:
	with connect_db_fn() as conn:
		ensure_omaha_and_template_tables(conn)
		rows = conn.execute(
			"""SELECT op.*, s.full_name, COALESCE(c.name, 'Sınıfsız') AS class_name
			   FROM omaha_care_plans op
			   JOIN students s ON s.id = op.student_id
			   LEFT JOIN classes c ON c.id = s.class_id
			   WHERE COALESCE(op.plan_status, '') NOT LIKE 'Tamamlandı%'
			     AND COALESCE(op.plan_status, '') NOT LIKE 'İptal%'
			   ORDER BY op.id DESC LIMIT ?""",
			(max(1, int(limit)),),
		).fetchall()
		return _hydrate_omaha_plan_rows(conn, rows)


# ==============================================================================
# 4. KİŞİSEL ŞABLON YÖNETİCİSİ VE UYGULANMIŞ ŞABLON KAYITLARI CRUD MOTORU
# ==============================================================================

def normalize_template_schema_fields(raw_fields: list[dict[str, Any]] | None) -> list[dict[str, Any]]:
	"""Dinamik şablon alan tanımlarını doğrular ve benzersiz alan anahtarlarıyla normalize eder."""
	normalized: list[dict[str, Any]] = []
	used_keys: set[str] = set()
	for idx, f in enumerate(raw_fields or [], start=1):
		if not isinstance(f, dict):
			continue
		lbl = re.sub(r"\s+", " ", str(f.get("label") or f.get("Alan Adı") or "").strip())
		if not lbl:
			continue
		f_type = str(f.get("type") or f.get("Alan Türü") or "Kısa Metin").strip()
		if f_type not in TEMPLATE_FIELD_TYPES:
			f_type = "Kısa Metin"
		raw_opts = f.get("options") if "options" in f else f.get("Seçenekler")
		if isinstance(raw_opts, str):
			opts = [o.strip() for o in re.split(r"[,;\n]+", raw_opts) if o.strip()]
		elif isinstance(raw_opts, list):
			opts = [str(o).strip() for o in raw_opts if str(o).strip()]
		else:
			opts = []
		base_key = re.sub(r"[^a-z0-9_]+", "_", _tr_fold(f.get("key") or lbl)).strip("_") or f"alan_{idx}"
		key = base_key
		seq = 2
		while key in used_keys:
			key = f"{base_key}_{seq}"
			seq += 1
		used_keys.add(key)
		normalized.append({
			"key": key,
			"label": lbl,
			"type": f_type,
			"options": opts,
		})
	return normalized


def save_care_plan_template(
	connect_db_fn: Callable[[], sqlite3.Connection],
	*,
	title: str,
	template_type: str = "Özel Form",
	category_tag: str = "Genel",
	description: str = "",
	schema_fields: list[dict[str, Any]] | None = None,
	default_values: dict[str, Any] | None = None,
	created_by: str = "",
	template_id: int | None = None,
) -> int:
	clean_title = re.sub(r"\s+", " ", str(title or "").strip())
	if not clean_title:
		raise ValueError("Şablon adı boş bırakılamaz.")
	eff_type = template_type if template_type in TEMPLATE_TYPE_OPTIONS else "Özel Form"
	norm_fields = normalize_template_schema_fields(schema_fields) if eff_type == "Özel Form" else list(schema_fields or [])
	def_vals = dict(default_values or {})
	now_iso = datetime.now().isoformat(timespec="minutes")

	with connect_db_fn() as conn:
		ensure_omaha_and_template_tables(conn)
		if template_id is not None:
			conn.execute(
				"""UPDATE care_plan_templates
				   SET title=?, template_type=?, category_tag=?, description=?,
				       schema_fields_json=?, default_values_json=?, created_by=?, updated_at=?
				   WHERE id=?""",
				(
					clean_title,
					eff_type,
					str(category_tag or "Genel").strip() or "Genel",
					str(description or "").strip(),
					json.dumps(norm_fields, ensure_ascii=False),
					json.dumps(def_vals, ensure_ascii=False),
					str(created_by or "").strip(),
					now_iso,
					int(template_id),
				),
			)
			return int(template_id)

		existing = conn.execute(
			"SELECT id FROM care_plan_templates WHERE lower(trim(title))=lower(trim(?))",
			(clean_title,),
		).fetchone()
		if existing:
			tid = int(existing["id"])
			conn.execute(
				"""UPDATE care_plan_templates
				   SET template_type=?, category_tag=?, description=?,
				       schema_fields_json=?, default_values_json=?, created_by=?, updated_at=?
				   WHERE id=?""",
				(
					eff_type,
					str(category_tag or "Genel").strip() or "Genel",
					str(description or "").strip(),
					json.dumps(norm_fields, ensure_ascii=False),
					json.dumps(def_vals, ensure_ascii=False),
					str(created_by or "").strip(),
					now_iso,
					tid,
				),
			)
			return tid

		cur = conn.execute(
			"""INSERT INTO care_plan_templates(
				title, template_type, category_tag, description,
				schema_fields_json, default_values_json, created_by, created_at, updated_at
			) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)""",
			(
				clean_title,
				eff_type,
				str(category_tag or "Genel").strip() or "Genel",
				str(description or "").strip(),
				json.dumps(norm_fields, ensure_ascii=False),
				json.dumps(def_vals, ensure_ascii=False),
				str(created_by or "").strip(),
				now_iso,
				now_iso,
			),
		)
		return int(cur.lastrowid)


def _hydrate_template_row(row: sqlite3.Row) -> dict[str, Any]:
	d = dict(row)
	try:
		d["schema_fields"] = json.loads(d.get("schema_fields_json") or "[]")
	except Exception:
		d["schema_fields"] = []
	try:
		d["default_values"] = json.loads(d.get("default_values_json") or "{}")
	except Exception:
		d["default_values"] = {}
	return d


def get_care_plan_templates_db(
	connect_db_fn: Callable[[], sqlite3.Connection],
	*,
	template_type: str = "",
) -> list[dict[str, Any]]:
	with connect_db_fn() as conn:
		ensure_omaha_and_template_tables(conn)
		if template_type and template_type in TEMPLATE_TYPE_OPTIONS:
			rows = conn.execute(
				"SELECT * FROM care_plan_templates WHERE template_type=? ORDER BY title ASC",
				(template_type,),
			).fetchall()
		else:
			rows = conn.execute("SELECT * FROM care_plan_templates ORDER BY title ASC").fetchall()
		return [_hydrate_template_row(r) for r in rows]


def get_care_plan_template_by_id(
	connect_db_fn: Callable[[], sqlite3.Connection],
	template_id: int,
) -> dict[str, Any] | None:
	with connect_db_fn() as conn:
		ensure_omaha_and_template_tables(conn)
		row = conn.execute("SELECT * FROM care_plan_templates WHERE id=?", (int(template_id),)).fetchone()
		return _hydrate_template_row(row) if row else None


def delete_care_plan_template(
	connect_db_fn: Callable[[], sqlite3.Connection],
	template_id: int,
) -> None:
	with connect_db_fn() as conn:
		ensure_omaha_and_template_tables(conn)
		conn.execute("DELETE FROM care_plan_templates WHERE id=?", (int(template_id),))


def save_custom_template_record(
	connect_db_fn: Callable[[], sqlite3.Connection],
	*,
	student_id: int,
	template_title: str,
	schema_snapshot: list[dict[str, Any]],
	field_values: dict[str, Any],
	extra_notes: str = "",
	record_status: str = "Aktif - İzlemde",
	reviewed_by: str = "",
	template_id: int | None = None,
	visit_id: int | None = None,
	record_id: int | None = None,
) -> int:
	clean_title = re.sub(r"\s+", " ", str(template_title or "").strip()) or "Özel Bakım Formu"
	now_iso = datetime.now().isoformat(timespec="minutes")
	with connect_db_fn() as conn:
		ensure_omaha_and_template_tables(conn)
		if record_id is not None:
			conn.execute(
				"""UPDATE custom_template_records
				   SET template_id=?, visit_id=?, template_title=?, schema_snapshot_json=?,
				       field_values_json=?, extra_notes=?, record_status=?, reviewed_by=?, updated_at=?
				   WHERE id=? AND student_id=?""",
				(
					int(template_id) if template_id else None,
					int(visit_id) if visit_id else None,
					clean_title,
					json.dumps(schema_snapshot or [], ensure_ascii=False),
					json.dumps(field_values or {}, ensure_ascii=False),
					str(extra_notes or "").strip(),
					str(record_status or "Aktif - İzlemde"),
					str(reviewed_by or "").strip(),
					now_iso,
					int(record_id),
					int(student_id),
				),
			)
			return int(record_id)

		cur = conn.execute(
			"""INSERT INTO custom_template_records(
				student_id, template_id, visit_id, template_title, schema_snapshot_json,
				field_values_json, extra_notes, record_status, reviewed_by, created_at, updated_at
			) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)""",
			(
				int(student_id),
				int(template_id) if template_id else None,
				int(visit_id) if visit_id else None,
				clean_title,
				json.dumps(schema_snapshot or [], ensure_ascii=False),
				json.dumps(field_values or {}, ensure_ascii=False),
				str(extra_notes or "").strip(),
				str(record_status or "Aktif - İzlemde"),
				str(reviewed_by or "").strip(),
				now_iso,
				now_iso,
			),
		)
		return int(cur.lastrowid)


def get_student_custom_template_records(
	connect_db_fn: Callable[[], sqlite3.Connection],
	student_id: int,
) -> list[dict[str, Any]]:
	with connect_db_fn() as conn:
		ensure_omaha_and_template_tables(conn)
		rows = conn.execute(
			"SELECT * FROM custom_template_records WHERE student_id=? ORDER BY created_at DESC, id DESC",
			(int(student_id),),
		).fetchall()
	out: list[dict[str, Any]] = []
	for r in rows:
		d = dict(r)
		try:
			d["schema_snapshot"] = json.loads(d.get("schema_snapshot_json") or "[]")
		except Exception:
			d["schema_snapshot"] = []
		try:
			d["field_values"] = json.loads(d.get("field_values_json") or "{}")
		except Exception:
			d["field_values"] = {}
		out.append(d)
	return out


def delete_custom_template_record(
	connect_db_fn: Callable[[], sqlite3.Connection],
	record_id: int,
	student_id: int | None = None,
) -> None:
	with connect_db_fn() as conn:
		ensure_omaha_and_template_tables(conn)
		if student_id is not None:
			conn.execute("DELETE FROM custom_template_records WHERE id=? AND student_id=?", (int(record_id), int(student_id)))
		else:
			conn.execute("DELETE FROM custom_template_records WHERE id=?", (int(record_id),))


# ==============================================================================
# 5. SAĞLIK PROFİLİ, PERSANTİL VE REVİR BAŞVURULARINDAN AKILLI PROBLEM ÖNERİCİ
# ==============================================================================

def suggest_omaha_problems_from_profile(
	connect_db_fn: Callable[[], sqlite3.Connection],
	student_id: int,
	*,
	latest_measurements_fn: Callable[[int], dict[str, Any]] | None = None,
	max_suggestions: int = 5,
) -> list[dict[str, Any]]:
	"""
	Öğrencinin kronik hastalık, alerji, düzenli ilaç, tarama, persantil (<5p / >95p) ve son revir
	başvurusu kayıtlarını çevrimdışı analiz ederek tıklanabilir Omaha problem önerileri üretir.
	"""
	suggestions: list[dict[str, Any]] = []
	seen_codes: set[str] = set()

	def _push(code: str, reason: str, status_mod: str = "Mevcut", hints: list[str] | None = None) -> None:
		if code in seen_codes or len(suggestions) >= max_suggestions:
			return
		prob = OMAHA_PROBLEMS_BY_CODE.get(code)
		if not prob:
			return
		seen_codes.add(code)
		valid_hints = [h for h in (hints or []) if h in prob["signs_symptoms"]]
		suggestions.append({
			"problem_code": prob["code"],
			"problem_name": prob["name"],
			"domain_code": prob["domain_code"],
			"domain_name": prob["domain_name"],
			"reason": reason,
			"suggested_status": status_mod,
			"matched_signs": valid_hints,
		})

	with connect_db_fn() as conn:
		hp = conn.execute("SELECT * FROM health_profiles WHERE student_id=?", (int(student_id),)).fetchone()
		last_visit = conn.execute(
			"SELECT id, visit_date, complaint, symptoms, observation FROM visits WHERE student_id=? ORDER BY visit_date DESC, visit_time DESC, id DESC LIMIT 1",
			(int(student_id),),
		).fetchone()
		active_meds_cnt = 0
		if conn.execute("SELECT 1 FROM sqlite_master WHERE type='table' AND name='student_medications'").fetchone():
			active_meds_cnt = int(
				conn.execute("SELECT COUNT(*) FROM student_medications WHERE student_id=? AND status='Aktif'", (int(student_id),)).fetchone()[0]
			)
		is_diabetic = False
		if conn.execute("SELECT 1 FROM sqlite_master WHERE type='table' AND name='diabetes_profiles'").fetchone():
			d_row = conn.execute("SELECT is_diabetic FROM diabetes_profiles WHERE student_id=?", (int(student_id),)).fetchone()
			is_diabetic = bool(d_row and d_row[0])

	hp_dict = dict(hp) if hp else {}
	chronic_f = _tr_fold(hp_dict.get("chronic_conditions"))
	allergy_f = _tr_fold(hp_dict.get("allergies"))
	meds_f = _tr_fold(hp_dict.get("medications"))
	diet_f = _tr_fold(hp_dict.get("dietary_swallowing_notes"))
	seiz_f = _tr_fold(hp_dict.get("seizure_emergency_protocol"))

	# 1. Kronik hastalık, diyabet, ilaç ve alerji kuralları
	if any(k in chronic_f for k in ("astim", "brons", "solunum", "alerjik rinit", "wheezing")):
		_push("26", "Kronik profil: Astım / Solunum hassasiyeti", "Mevcut", ["Hırıltılı solunum (wheezing) veya astım atağı bulguları"])
	if is_diabetic or any(k in chronic_f for k in ("diyabet", "tip 1", "insulin")):
		_push("35", "Kronik profil: Tip 1 Diyabet beslenme & karbonhidrat dengesi", "Mevcut", ["Tip 1 Diyabet karbonhidrat sayımı ve ara öğün dengesi ihtiyacı"])
		_push("42", "Kronik profil: İnsülin / düzenli ilaç rejimi takibi", "Mevcut", ["Reçeteli düzenli ilacı (insülin, inhaler, antiepileptik vb.) zamanında veya doğru dozda almama"])
	if any(k in allergy_f for k in ("besin", "sut", "yumurta", "fistik", "kuruyemis", "gluten", "colyak")) or "colyak" in chronic_f or "gluten" in diet_f:
		_push("35", "Sağlık profili: Besin alerjisi / Çölyak özel diyet", "Potansiyel", ["Gıda alerjisi (süt, yumurta, kuruyemiş vb.) veya Çölyak glütensiz diyet gereksinimi"])
	elif allergy_f and allergy_f not in ("yok", "bilinmiyor", "-"):
		_push("24", "Sağlık profili: Kayıtlı alerji öyküsü", "Potansiyel", ["Kızarıklık, ürtiker, alerjik döküntü veya egzama/atopik dermatit"])
	if any(k in chronic_f for k in ("epilepsi", "nobet", "konvulziyon")) or seiz_f:
		_push("23", "Kronik profil: Epilepsi / Nöbet güvenlik protokolü", "Potansiyel", ["Epileptik nöbet / konvülsiyon veya nöbet sonrası postiktal uyku hali"])
	if any(k in chronic_f for k in ("skolyoz", "ortopedi", "serebral", "kas")):
		_push("25", "Kronik profil: Kas-iskelet / Ortopedik izlem", "Mevcut", ["Skolyoz, kifoz veya duruş (postür) bozukluğu bulgusu"])
	if active_meds_cnt > 0 or (meds_f and meds_f not in ("yok", "kullanmiyor", "-")):
		_push("42", "Aktif/düzenli ilaç kullanım kaydı mevcut", "Mevcut")

	# 2. Persantil ve Büyüme Sapmaları (<5p veya >95p)
	if callable(latest_measurements_fn):
		try:
			ant = latest_measurements_fn(int(student_id)) or {}
		except Exception:
			ant = {}
		if ant.get("has_data"):
			bmi_ev = ant.get("bmi_eval") or {}
			h_ev = ant.get("height_eval") or {}
			w_ev = ant.get("weight_eval") or {}
			bmi_p = bmi_ev.get("percentile")
			h_p = h_ev.get("percentile")
			w_p = w_ev.get("percentile")
			if bmi_p is not None and float(bmi_p) >= 95.0:
				_push("35", f"BKİ Persantili yüksek (%{float(bmi_p):.1f}p >= 95p)", "Mevcut", ["Yaş ve aktiviteye göre aşırı kalori/paketli gıda tüketimi (fazla kilo/obezite)"])
				_push("37", "BKİ >=95p için fiziksel aktivite desteği", "Sağlığı Geliştirme")
			elif (bmi_p is not None and float(bmi_p) <= 5.0) or (h_p is not None and float(h_p) <= 5.0) or (w_p is not None and float(w_p) <= 5.0):
				_push("16", "Büyüme eğrisinde <5. persantil sapması", "Mevcut", ["Yaşa göre boy, kilo veya BKİ persantil değerlerinde sapma (<5p veya >95p)"])

	# 3. Okul Taraması Bulguları (Görme / İşitme / Saç)
	vis_txt = _tr_fold(f"{hp_dict.get('vision_right') or ''} {hp_dict.get('vision_left') or ''} {hp_dict.get('wears_glasses') or ''}")
	if any(k in vis_txt for k in ("bozuk", "dusuk", "onerildi", "tembelligi", "sasilik", "kullanmiyor ama")):
		_push("18", "Tarama bulgusu: Görme / Gözlük takibi", "Mevcut", ["Okul görme taramasında keskinlik kaybı (<10/10)"])
	hear_txt = _tr_fold(f"{hp_dict.get('hearing_right') or ''} {hp_dict.get('hearing_left') or ''}")
	if any(k in hear_txt for k in ("kayip", "az", "supheli", "cihaz", "duymuyor")):
		_push("17", "Tarama bulgusu: İşitme izlemi", "Mevcut", ["Okul işitme taramasında şüpheli/anormal sonuç"])
	hair_txt = _tr_fold(hp_dict.get("hair_screening"))
	if any(k in hair_txt for k in ("bit", "sirke", "pedikuloz")):
		_push("24", "Tarama bulgusu: Saç derisi / Pediküloz takibi", "Mevcut", ["Kaşıntı, böcek ısırığı veya saç derisinde pediküloz (bit/sirke)"])

	# 4. Son Revir Başvurusu Şikayeti
	if last_visit:
		v_txt = _tr_fold(f"{last_visit['complaint'] or ''} {last_visit['symptoms'] or ''} {last_visit['observation'] or ''}")
		v_dt = str(last_visit["visit_date"] or "")[:10]
		if any(k in v_txt for k in ("ates", "bogaz", "enfeksiyon", "grip", "dokuntu", "bulasici")):
			_push("34", f"Son revir başvurusu ({v_dt}): Ateş / Enfeksiyon bulgusu", "Mevcut")
		if any(k in v_txt for k in ("agri", "sanci", "migren")):
			_push("22", f"Son revir başvurusu ({v_dt}): Ağrı yakınması", "Mevcut", ["Sözel olarak ağrı veya sızı ifadesi (baş, karın, kas-iskelet, dismenore)"])
		if any(k in v_txt for k in ("kesi", "siyrik", "yara", "yanik", "kanama")):
			_push("24", f"Son revir başvurusu ({v_dt}): Cilt / Yara bakımı", "Mevcut", ["Sıyrık, kesi, laserasyon, ezik veya morluk (ekimoz)"])
		if any(k in v_txt for k in ("burkulma", "incinme", "travma", "dusme", "kirik")):
			_push("25", f"Son revir başvurusu ({v_dt}): Kas-iskelet travması", "Mevcut", ["Burkulma, incinme, şişlik veya eklem hareket açıklığında kısıtlılık"])
		if any(k in v_txt for k in ("dis ", "disi", "dis eti", "curuk")):
			_push("20", f"Son revir başvurusu ({v_dt}): Ağız ve diş yakınması", "Mevcut")
		if any(k in v_txt for k in ("kaygi", "anksiyete", "panik", "aglama", "stres")):
			_push("11", f"Son revir başvurusu ({v_dt}): Anksiyete / Stres bulgusu", "Mevcut")

	return suggestions[:max_suggestions]


# ==============================================================================
# 5B. KVKK KORUMALI GEMINI AI YARDIMCILARI (SERBEST METİNDEN DOLDURMA & NOTLAR)
# ==============================================================================

_OFFLINE_AI_WARNING_MSG = (
	"ℹ️ Gemini AI çevrimdışı veya API anahtarı tanımlı değil. Çevrimdışı modda tüm Omaha ve Şablon "
	"özelliklerini eksiksiz kullanabilir; yapay zekâ desteği için **Ayarlar > Yapay Zekâ & KVKK** "
	"bölümünden API anahtarı ekleyebilirsiniz."
)


def _match_omaha_category(raw_cat: Any) -> str:
	cf = _tr_fold(raw_cat)
	if "tedavi" in cf or "islem" in cf:
		return OMAHA_INTERVENTION_CATEGORIES[1]
	if "vaka" in cf or "koordinasyon" in cf or "sevk" in cf:
		return OMAHA_INTERVENTION_CATEGORIES[2]
	if "izlem" in cf or "surveyans" in cf or "takip" in cf:
		return OMAHA_INTERVENTION_CATEGORIES[3]
	return OMAHA_INTERVENTION_CATEGORIES[0]


def _normalize_ai_intervention_item(raw_item: Any) -> dict[str, Any] | None:
	if not isinstance(raw_item, dict):
		return None
	cat = _match_omaha_category(raw_item.get("category"))
	raw_code = re.sub(r"\D+", "", str(raw_item.get("target_code") or ""))
	t_code = raw_code.zfill(2) if raw_code else ""
	raw_tname = re.sub(r"\s+", " ", str(raw_item.get("target_name") or "").strip())
	raw_det = re.sub(r"\s+", " ", str(raw_item.get("custom_detail") or raw_item.get("detail") or "").strip())

	# 01..75 standart hedef eşleştirme; eşleşmezse 76 (Diğer / Harici) olarak yönlendir
	if t_code in OMAHA_TARGETS_BY_CODE and t_code != "76":
		t_obj = OMAHA_TARGETS_BY_CODE[t_code]
		return {
			"category": cat,
			"target_code": t_obj["code"],
			"target_name": t_obj["name"],
			"custom_detail": raw_det,
			"is_custom": False,
		}

	if raw_tname:
		fold_tname = _tr_fold(raw_tname)
		for cand_t in OMAHA_TARGETS:
			if cand_t["code"] == "76":
				continue
			cand_f = _tr_fold(cand_t["name"])
			if fold_tname == cand_f or (len(fold_tname) >= 5 and (fold_tname in cand_f or cand_f in fold_tname)):
				return {
					"category": cat,
					"target_code": cand_t["code"],
					"target_name": cand_t["name"],
					"custom_detail": raw_det,
					"is_custom": False,
				}

	custom_label = raw_det or raw_tname
	if not custom_label:
		return None
	if raw_tname and raw_det and _tr_fold(raw_tname) != _tr_fold(raw_det) and _tr_fold(raw_tname) not in ("diger", "other"):
		custom_label = f"{raw_tname}: {raw_det}"
	return {
		"category": cat,
		"target_code": "76",
		"target_name": custom_label,
		"custom_detail": "",
		"is_custom": True,
	}


def _normalize_ai_omaha_draft(parsed: dict[str, Any]) -> dict[str, Any]:
	"""Gemini'den dönen Omaha JSON taslağını doğrular; eşleşmeyen belirti ve girişimleri harici alanlara yönlendirir."""
	raw_pcode = re.sub(r"\D+", "", str(parsed.get("problem_code") or ""))
	p_code = raw_pcode.zfill(2) if raw_pcode else ""
	if p_code not in OMAHA_PROBLEMS_BY_CODE:
		raw_pname = _tr_fold(parsed.get("problem_name"))
		p_code = "22"
		if raw_pname:
			for cp in OMAHA_PROBLEMS:
				if raw_pname == _tr_fold(cp["name"]) or raw_pname in _tr_fold(cp["name"]):
					p_code = cp["code"]
					break

	prob = OMAHA_PROBLEMS_BY_CODE[p_code]
	raw_scope = str(parsed.get("scope_modifier") or "Birey").strip()
	scope_mod = raw_scope if raw_scope in OMAHA_MODIFIERS_SCOPE else "Birey"

	raw_stat = _tr_fold(parsed.get("status_modifier"))
	if "potansiyel" in raw_stat or "risk" in raw_stat:
		status_mod = "Potansiyel"
	elif "gelistirme" in raw_stat:
		status_mod = "Sağlığı Geliştirme"
	else:
		status_mod = "Mevcut"

	# Belirtileri standart listeyle eşleştir; eşleşmeyenleri signs_custom içine yönlendir
	std_map = {_tr_fold(s): s for s in prob["signs_symptoms"]}
	candidate_signs: list[str] = []
	for key_s in ("signs_selected", "signs", "symptoms"):
		val_s = parsed.get(key_s)
		if isinstance(val_s, list):
			candidate_signs.extend(str(x).strip() for x in val_s if str(x).strip())
		elif isinstance(val_s, str) and val_s.strip():
			candidate_signs.extend(x.strip() for x in re.split(r"[\n;]+", val_s) if x.strip())

	explicit_custom: list[str] = []
	val_cs = parsed.get("signs_custom")
	if isinstance(val_cs, list):
		explicit_custom.extend(str(x).strip() for x in val_cs if str(x).strip())
	elif isinstance(val_cs, str) and val_cs.strip():
		explicit_custom.extend(x.strip() for x in re.split(r"[\n;]+", val_cs) if x.strip())

	matched_std: list[str] = []
	routed_custom: list[str] = []
	for item_s in candidate_signs:
		clean_s = re.sub(r"^[•\-\*\s]+", "", item_s).strip()
		if not clean_s:
			continue
		fs = _tr_fold(clean_s)
		if fs in std_map:
			off_s = std_map[fs]
			if off_s not in matched_std:
				matched_std.append(off_s)
			continue
		found_sub = None
		for off_f, off_orig in std_map.items():
			if len(fs) >= 6 and (fs in off_f or off_f in fs):
				found_sub = off_orig
				break
		if found_sub:
			if found_sub not in matched_std:
				matched_std.append(found_sub)
		else:
			routed_custom.append(clean_s)

	for ecs in explicit_custom:
		clean_ecs = re.sub(r"^[•\-\*\s]+", "", ecs).strip()
		if clean_ecs:
			routed_custom.append(clean_ecs)

	norm_ints: list[dict[str, Any]] = []
	raw_ints = parsed.get("interventions")
	if isinstance(raw_ints, list):
		for ri in raw_ints:
			ni = _normalize_ai_intervention_item(ri)
			if ni is not None:
				norm_ints.append(ni)

	bdd_obj = parsed.get("initial_bdd") if isinstance(parsed.get("initial_bdd"), dict) else {}
	bdd_k = clamp_bdd_score(parsed.get("bdd_k", bdd_obj.get("knowledge_score", 3)))
	bdd_b = clamp_bdd_score(parsed.get("bdd_b", bdd_obj.get("behavior_score", 3)))
	bdd_s = clamp_bdd_score(parsed.get("bdd_s", bdd_obj.get("status_score", 3)))

	return {
		"problem_code": p_code,
		"scope_modifier": scope_mod,
		"status_modifier": status_mod,
		"signs_selected": _clean_str_list(matched_std),
		"signs_custom": _clean_str_list(routed_custom),
		"interventions": norm_ints,
		"clinical_summary": re.sub(r"\s+", " ", str(parsed.get("clinical_summary") or "").strip()),
		"plan_status": "Aktif - İzlemde",
		"bdd_k": bdd_k,
		"bdd_b": bdd_b,
		"bdd_s": bdd_s,
	}


def parse_omaha_plan_from_free_text_ai(
	*,
	api_key: str,
	model: str = "gemini-3-flash-preview",
	free_text: str = "",
	anon_context: str = "",
	sensitive_names: list[str] | None = None,
) -> tuple[bool, dict[str, Any], str]:
	"""
	Serbest metin klinik notunu KVKK anonimleştirmesiyle analiz ederek Omaha Sistemi taslak sözlüğüne
	dönüştürür. Doğrudan veritabanına yazmaz; hemşire onayı için form durumunu doldurmak üzere kullanılır.
	"""
	clean_key = (api_key or "").strip()
	if not clean_key:
		return False, {"error": _OFFLINE_AI_WARNING_MSG}, ""

	safe_note = gai.anonymize_free_text(str(free_text or "").strip(), sensitive_names)
	safe_ctx = gai.anonymize_free_text(str(anon_context or "").strip(), sensitive_names)
	if not safe_note and not safe_ctx:
		return False, {"error": "Analiz için lütfen kısa bir klinik gözlem yazın."}, ""

	prob_catalog = " | ".join(f"{p['code']}:{p['name']}" for p in OMAHA_PROBLEMS)
	target_catalog = " | ".join(f"{t['code']}:{t['name']}" for t in OMAHA_TARGETS)
	school_signs_ref = "\n".join(
		f"[{p['code']}] {p['name']} standart belirtileri: " + "; ".join(p["signs_symptoms"])
		for p in OMAHA_PROBLEMS
		if p.get("is_school_priority")
	)

	prompt = f"""Bir okul sağlığı hemşiresi karar destek asistanı olarak aşağıdaki anonim öğrenci bilgisi ve serbest klinik gözlem notunu Türkçe Omaha Sistemi (Problem Sınıflama + Girişim Şeması + BDD 1-5 Likert) yapısına dönüştür.

[ANONİM ÖĞRENCİ PROFİLİ]: {safe_ctx or 'Ek profil bilgisi yok'}
[SERBEST KLİNİK NOT / GÖZLEM]: {safe_note or 'Profil verilerine dayalı okul içi bakım planı oluştur'}

[42 OMAHA PROBLEM KODU]: {prob_catalog}
[OKUL ÖNCELİKLİ STANDART BELİRTİLER]:
{school_signs_ref}
[4 GİRİŞİM KATEGORİSİ]: {', '.join(OMAHA_INTERVENTION_CATEGORIES)}
[76 GİRİŞİM HEDEF KODU]: {target_catalog}

Kurallar:
1. En uygun tek Omaha problem_code ("01".."42") değerini seç.
2. Belirtiler standart listedeki ifadeyle eşleşiyorsa "signs_selected" içine birebir yaz; standart listede olmayan ama metinde geçen özel bulguları "signs_custom" içine yaz.
3. Okul revirinde uygulanabilir 2 ila 4 girişim üret; standart hedefe uymayan özel girişimlerde target_code="76" kullan.
4. Başlangıç BDD (1=en düşük/şiddetli, 5=tam bilgi/uyum/bulgu yok) puanlarını 1-5 arası tam sayı ver.

Yanıtı YALNIZCA aşağıdaki JSON şemasıyla Türkçe döndür:
{{
  "problem_code": "26",
  "scope_modifier": "Birey",
  "status_modifier": "Mevcut",
  "signs_selected": ["Standart listeden eşleşen belirti"],
  "signs_custom": ["Varsa standart listede olmayan vakaya özgü harici belirti"],
  "interventions": [
    {{
      "category": "Sağlık Eğitimi, Rehberlik ve Danışmanlık",
      "target_code": "07",
      "target_name": "Solunum Bakımı (İnhaler / Nebül / Egzersiz)",
      "custom_detail": "Okul içi somut uygulama detayı"
    }}
  ],
  "bdd_k": 3,
  "bdd_b": 3,
  "bdd_s": 3,
  "clinical_summary": "1-2 cümlelik kısa klinik izlem özeti"
}}"""

	ok, raw, used_model = gai.call_gemini(prompt, api_key=clean_key, model=model, expect_json=True)
	if not ok:
		return False, {"error": raw}, used_model
	parsed = gai._parse_json_response(raw)
	if not parsed:
		return False, {"error": "Yapay zekâ çıktısı Omaha JSON şemasına dönüştürülemedi."}, used_model
	return True, _normalize_ai_omaha_draft(parsed), used_model


def suggest_extra_omaha_interventions_ai(
	*,
	api_key: str,
	model: str = "gemini-3-flash-preview",
	problem_code: str,
	scope_modifier: str = "Birey",
	status_modifier: str = "Mevcut",
	signs: list[str] | None = None,
	existing_interventions: list[dict[str, Any]] | None = None,
	anon_context: str = "",
	sensitive_names: list[str] | None = None,
) -> tuple[bool, list[dict[str, Any]], str, str]:
	"""Seçili Omaha problemi ve belirtiler için okul revirine uygun 3 ek girişim önerir."""
	clean_key = (api_key or "").strip()
	if not clean_key:
		return False, [], _OFFLINE_AI_WARNING_MSG, ""

	prob = OMAHA_PROBLEMS_BY_CODE.get(str(problem_code or "22").zfill(2), OMAHA_PROBLEMS[0])
	safe_ctx = gai.anonymize_free_text(str(anon_context or ""), sensitive_names)
	safe_signs = gai.anonymize_free_text("; ".join(signs or []), sensitive_names)
	existing_txt = gai.anonymize_free_text(
		"; ".join(
			f"{it.get('category')}: [{it.get('target_code')}] {it.get('target_name')} ({it.get('custom_detail') or ''})"
			for it in (existing_interventions or [])
		),
		sensitive_names,
	)
	target_catalog = " | ".join(f"{t['code']}:{t['name']}" for t in OMAHA_TARGETS)

	prompt = f"""Okul sağlığı hemşiresi için seçili Omaha bakım planına mevcut girişimleri tekrar etmeyen 3 somut EK GİRİŞİM öner.

[OMAHA PROBLEMİ]: [{prob['code']}] {prob['name']} ({prob['domain_name']}) — {scope_modifier} / {status_modifier}
[SEÇİLİ BELİRTİLER]: {safe_signs or 'Belirtilmedi'}
[MEVCUT GİRİŞİMLER]: {existing_txt or 'Henüz eklenmedi'}
[ANONİM ÖĞRENCİ PROFİLİ]: {safe_ctx or 'Ek profil yok'}
[4 GİRİŞİM KATEGORİSİ]: {', '.join(OMAHA_INTERVENTION_CATEGORIES)}
[76 HEDEF KODU]: {target_catalog}

Yanıtı YALNIZCA aşağıdaki JSON şemasıyla Türkçe döndür:
{{
  "rationale": "Önerilerin kısa klinik gerekçesi (1 cümle)",
  "interventions": [
    {{
      "category": "İzlem / Sürveyans",
      "target_code": "61",
      "target_name": "Belirti ve Bulgular (Vital Bulgu / Semptom Takibi)",
      "custom_detail": "Okulda uygulanacak net adım"
    }}
  ]
}}"""

	ok, raw, used_model = gai.call_gemini(prompt, api_key=clean_key, model=model, expect_json=True)
	if not ok:
		return False, [], raw, used_model
	parsed = gai._parse_json_response(raw, list_key="interventions")
	raw_list = parsed.get("interventions") if isinstance(parsed, dict) else None
	norm_list: list[dict[str, Any]] = []
	for item in (raw_list or []):
		ni = _normalize_ai_intervention_item(item)
		if ni is not None:
			norm_list.append(ni)
	if not norm_list:
		return False, [], "Ek girişim önerisi ayrıştırılamadı.", used_model
	rationale = str(parsed.get("rationale") or "Seçili Omaha problemine yönelik tamamlayıcı girişim önerileri.")
	return True, norm_list, rationale, used_model


def fill_custom_template_from_text_ai(
	*,
	api_key: str,
	model: str = "gemini-3-flash-preview",
	template_title: str,
	schema_fields: list[dict[str, Any]],
	free_text: str,
	anon_context: str = "",
	sensitive_names: list[str] | None = None,
) -> tuple[bool, dict[str, Any], str]:
	"""
	Serbest metni KVKK korumalı olarak analiz edip kullanıcının özel şablon alanlarına
	(Kısa Metin, Uzun Metin, Seçenek Listesi, Onay Kutusu + Ek Not) eşleştirir.
	"""
	clean_key = (api_key or "").strip()
	if not clean_key:
		return False, {"error": _OFFLINE_AI_WARNING_MSG}, ""
	if not schema_fields:
		return False, {"error": "Şablonda doldurulacak tanımlı alan bulunamadı."}, ""

	safe_note = gai.anonymize_free_text(str(free_text or "").strip(), sensitive_names)
	safe_ctx = gai.anonymize_free_text(str(anon_context or "").strip(), sensitive_names)
	if not safe_note and not safe_ctx:
		return False, {"error": "Şablonu doldurmak için lütfen kısa bir gözlem metni girin."}, ""

	fields_spec = json.dumps(
		[
			{
				"key": f.get("key"),
				"label": f.get("label"),
				"type": f.get("type"),
				"options": f.get("options") or [],
			}
			for f in schema_fields
		],
		ensure_ascii=False,
	)

	prompt = f"""Okul reviri özel izlem şablonunu aşağıdaki anonim öğrenci profili ve serbest klinik nota göre Türkçe doldur.

[ŞABLON ADI]: {template_title}
[ŞABLON ALAN ŞEMASI]: {fields_spec}
[ANONİM PROFİL]: {safe_ctx or 'Ek profil yok'}
[SERBEST NOT]: {safe_note}

Kurallar:
- "Onay Kutusu" türündeki alanlar için yalnızca true veya false döndür.
- "Seçenek Listesi" türündeki alanlar için mümkünse options listesindeki seçeneklerden birebir birini seç.
- Alanlara sığmayan önemli detayları "extra_notes" içine özetle.

Yanıtı YALNIZCA aşağıdaki JSON şemasıyla döndür:
{{
  "field_values": {{
    "alan_key": "değer"
  }},
  "extra_notes": "Varsa öğrenciye özgü ek klinik izlem notu"
}}"""

	ok, raw, used_model = gai.call_gemini(prompt, api_key=clean_key, model=model, expect_json=True)
	if not ok:
		return False, {"error": raw}, used_model
	parsed = gai._parse_json_response(raw)
	if not parsed:
		return False, {"error": "Şablon alanları JSON olarak ayrıştırılamadı."}, used_model

	raw_fv = parsed.get("field_values") if isinstance(parsed.get("field_values"), dict) else parsed
	clean_fv: dict[str, Any] = {}
	overflow_notes: list[str] = []

	for fld in schema_fields:
		fk = str(fld.get("key") or "")
		fl = str(fld.get("label") or fk)
		ft = str(fld.get("type") or "Kısa Metin")
		fopts = [str(o).strip() for o in (fld.get("options") or []) if str(o).strip()]
		val = raw_fv.get(fk)
		if val is None and fl in raw_fv:
			val = raw_fv.get(fl)

		if ft == "Onay Kutusu":
			if isinstance(val, bool):
				clean_fv[fk] = val
			else:
				vf = _tr_fold(val)
				clean_fv[fk] = vf in ("true", "1", "evet", "var", "onay", "dogrulandi", "tamam", "yes")
		elif ft == "Seçenek Listesi":
			eff_opts = fopts if fopts else ["Belirtilmedi"]
			raw_str = str(val or "").strip()
			matched_opt = None
			if raw_str in eff_opts:
				matched_opt = raw_str
			elif raw_str:
				rf = _tr_fold(raw_str)
				for cand_o in eff_opts:
					cf = _tr_fold(cand_o)
					if rf == cf or (len(rf) >= 3 and (rf in cf or cf in rf)):
						matched_opt = cand_o
						break
			if matched_opt is not None:
				clean_fv[fk] = matched_opt
			else:
				clean_fv[fk] = eff_opts[0]
				if raw_str:
					overflow_notes.append(f"{fl}: {raw_str}")
		else:
			if isinstance(val, list):
				clean_fv[fk] = ", ".join(str(x).strip() for x in val if str(x).strip())
			elif val is None:
				clean_fv[fk] = ""
			else:
				clean_fv[fk] = str(val).strip()

	base_extra = str(parsed.get("extra_notes") or "").strip()
	if overflow_notes:
		ov_txt = "; ".join(overflow_notes)
		base_extra = f"{base_extra}\nEk Eşleşme Notu: {ov_txt}".strip() if base_extra else ov_txt

	return True, {"field_values": clean_fv, "extra_notes": base_extra}, used_model


def generate_care_stakeholder_notes_ai(
	*,
	api_key: str,
	model: str = "gemini-3-flash-preview",
	plan_kind: str = "Omaha",
	plan_summary_text: str,
	anon_context: str = "",
	school_name: str = "Okul Reviri",
	nurse_name: str = "Okul Revir Sorumlusu",
	sensitive_names: list[str] | None = None,
) -> tuple[bool, dict[str, str], str]:
	"""Bakım planından veya özel şablondan KVKK uyumlu Veli ve Öğretmen bilgilendirme taslakları üretir."""
	clean_key = (api_key or "").strip()
	if not clean_key:
		return False, {"error": _OFFLINE_AI_WARNING_MSG}, ""

	safe_plan = gai.anonymize_free_text(str(plan_summary_text or "").strip(), sensitive_names)
	safe_ctx = gai.anonymize_free_text(str(anon_context or "").strip(), sensitive_names)

	prompt = f"""Okul sağlığı hemşiresi adına aşağıdaki {plan_kind} bakım/izlem planı için iki ayrı kısa, nazik ve uygulanabilir bilgilendirme metni üret:

[KURUM]: {school_name} — {nurse_name}
[ANONİM ÖĞRENCİ PROFİLİ]: {safe_ctx or 'Belirtilmedi'}
[BAKIM / İZLEM PLANI ÖZETİ]:
{safe_plan}

Kurallar:
1. "guardian_note": Veliye yönelik güven verici, net, ev-okul işbirliğini anlatan kısa mesaj ([ÖĞRENCİ_ADI] yer tutucusunu kullan, tıbbi tanı koyma iddiası taşımasın).
2. "teacher_note": Sınıf/branş öğretmenine yönelik, öğrencinin özel tıbbi mahremiyetini zedelemeden yalnızca ders/teneffüs/beden eğitimi sırasında dikkat edilecek pratik gözlem ve hangi durumda revire yönlendirileceğini anlatan kısa not ([ÖĞRENCİ_ADI] yer tutucusunu kullan).

Yanıtı YALNIZCA aşağıdaki JSON şemasıyla Türkçe döndür:
{{
  "guardian_note": "Sayın Velimiz, ...",
  "teacher_note": "Değerli Öğretmenimiz, ..."
}}"""

	ok, raw, used_model = gai.call_gemini(prompt, api_key=clean_key, model=model, expect_json=True)
	if not ok:
		return False, {"error": raw}, used_model
	parsed = gai._parse_json_response(raw)
	if not parsed or (not parsed.get("guardian_note") and not parsed.get("teacher_note")):
		return False, {"error": "Bilgilendirme notu JSON olarak ayrıştırılamadı."}, used_model
	return (
		True,
		{
			"guardian_note": str(parsed.get("guardian_note") or "").strip(),
			"teacher_note": str(parsed.get("teacher_note") or "").strip(),
		},
		used_model,
	)


# ==============================================================================
# 6. MİNİMALİST OMAHA SİSTEMİ ARAYÜZÜ VE MOD SEÇİCİ (revir_ui)
# ==============================================================================

CARE_PLAN_MODE_OPTIONS: list[str] = ["🩺 NANDA-I", "🌐 Omaha Sistemi", "⭐ Şablonlarım"]
_PROBLEM_FILTER_SCHOOL = "⭐ Okul Öncelikli (16)"
_PROBLEM_FILTER_ALL = "🌐 Tüm 42 Problem"


def _format_problem_option(code: str) -> str:
	p = OMAHA_PROBLEMS_BY_CODE.get(str(code or "").zfill(2))
	if not p:
		return str(code)
	star = " ★" if p.get("is_school_priority") else ""
	return f"[{p['code']}] {p['name']} — {p['domain_name']}{star}"


def _format_target_option(code: str) -> str:
	t = OMAHA_TARGETS_BY_CODE.get(str(code or "").zfill(2))
	if not t:
		return str(code)
	return f"{t['code']} · {t['name']}"


def _load_recent_student_visits(
	connect_db_fn: Callable[[], sqlite3.Connection],
	student_id: int,
	limit: int = 12,
) -> tuple[list[str], dict[str, int | None]]:
	default_lbl = "-- Bağımsız Plan (Revir Başvurusu Seçilmedi) --"
	labels = [default_lbl]
	mapping: dict[str, int | None] = {default_lbl: None}
	try:
		with connect_db_fn() as conn:
			rows = conn.execute(
				"""SELECT id, visit_date, visit_time, complaint
				   FROM visits WHERE student_id=?
				   ORDER BY visit_date DESC, visit_time DESC, id DESC LIMIT ?""",
				(int(student_id), max(1, int(limit))),
			).fetchall()
		for r in rows:
			vid = int(r["id"])
			vdt = str(r["visit_date"] or "")[:10]
			vtm = str(r["visit_time"] or "")[:5]
			cmp_txt = str(r["complaint"] or "Başvuru")[:42]
			lbl = f"{vdt} {vtm} · {cmp_txt} (#{vid})".strip()
			labels.append(lbl)
			mapping[lbl] = vid
	except Exception:
		pass
	return labels, mapping


def _reset_omaha_editor_state(prefix: str, person_id: int, default_nurse: str) -> None:
	base = f"{prefix}_omh_{person_id}"
	for suffix in (
		"edit_id",
		"signs_sel",
		"custom_signs_list",
		"custom_signs_ms",
		"new_custom_sign",
		"interventions_buf",
		"int_detail",
		"summary",
		"visit_sel",
	):
		ui.session_state.pop(f"{base}_{suffix}", None)
	ui.session_state[f"{base}_scope"] = "Birey"
	ui.session_state[f"{base}_status"] = "Mevcut"
	ui.session_state[f"{base}_plan_stat"] = "Aktif - İzlemde"
	ui.session_state[f"{base}_rev"] = default_nurse
	ui.session_state[f"{base}_bdd_k"] = 3
	ui.session_state[f"{base}_bdd_b"] = 3
	ui.session_state[f"{base}_bdd_s"] = 3


def _populate_omaha_editor_from_plan(
	prefix: str,
	person_id: int,
	plan: dict[str, Any],
	visit_labels: list[str],
	visit_map: dict[str, int | None],
) -> None:
	base = f"{prefix}_omh_{person_id}"
	p_code = str(plan.get("problem_code") or "22").zfill(2)
	prob = OMAHA_PROBLEMS_BY_CODE.get(p_code)
	if prob and not prob.get("is_school_priority"):
		ui.session_state[f"{base}_fmode"] = _PROBLEM_FILTER_ALL
	ui.session_state[f"{base}_dom"] = "ALL"
	ui.session_state[f"{base}_q"] = ""
	ui.session_state[f"{base}_edit_id"] = int(plan["id"])
	ui.session_state[f"{base}_prob"] = p_code
	ui.session_state[f"{base}_scope"] = str(plan.get("scope_modifier") or "Birey")
	ui.session_state[f"{base}_status"] = str(plan.get("status_modifier") or "Mevcut")
	ui.session_state[f"{base}_signs_sel"] = list(plan.get("signs_selected") or [])
	cus_signs = list(plan.get("signs_custom") or [])
	ui.session_state[f"{base}_custom_signs_list"] = cus_signs
	ui.session_state[f"{base}_custom_signs_ms"] = list(cus_signs)
	ui.session_state[f"{base}_interventions_buf"] = [
		{
			"category": str(it.get("category") or OMAHA_INTERVENTION_CATEGORIES[0]),
			"target_code": str(it.get("target_code") or ""),
			"target_name": str(it.get("target_name") or ""),
			"custom_detail": str(it.get("custom_detail") or ""),
			"is_custom": bool(it.get("is_custom")),
		}
		for it in (plan.get("interventions") or [])
	]
	ui.session_state[f"{base}_summary"] = str(plan.get("clinical_summary") or "")
	ui.session_state[f"{base}_plan_stat"] = str(plan.get("plan_status") or "Aktif - İzlemde")
	ui.session_state[f"{base}_rev"] = str(plan.get("reviewed_by") or "")
	vid = plan.get("visit_id")
	matched_lbl = visit_labels[0] if visit_labels else ""
	if vid is not None:
		for lbl, m_id in visit_map.items():
			if m_id == int(vid):
				matched_lbl = lbl
				break
	if matched_lbl:
		ui.session_state[f"{base}_visit_sel"] = matched_lbl


def _resolve_ai_bundle(
	ai_bundle_fn: Callable[[int], dict[str, Any]] | None,
	person_id: int,
	default_nurse: str,
) -> dict[str, Any]:
	bundle: dict[str, Any] = {}
	if callable(ai_bundle_fn):
		try:
			bundle = dict(ai_bundle_fn(int(person_id)) or {})
		except Exception:
			bundle = {}
	api_key = str(bundle.get("api_key") or gai.get_api_key() or "").strip()
	enabled = bool(bundle.get("enabled")) if "enabled" in bundle else bool(api_key)
	if not api_key:
		enabled = False
	return {
		"enabled": enabled,
		"api_key": api_key,
		"model": str(bundle.get("model") or "gemini-3-flash-preview"),
		"anon_context": str(bundle.get("anon_context") or ""),
		"sensitive_names": list(bundle.get("sensitive_names") or []),
		"school_name": str(bundle.get("school_name") or "Okul Reviri"),
		"nurse_name": str(bundle.get("nurse_name") or default_nurse or "Okul Revir Sorumlusu"),
		"display_student_name": str(bundle.get("display_student_name") or "Öğrencimiz"),
	}


def _personalize_stakeholder_placeholder(text: str, display_name: str) -> str:
	target = str(display_name or "Öğrencimiz").strip() or "Öğrencimiz"
	out = str(text or "")
	for token in ("[ÖĞRENCİ_ADI]", "[Öğrenci Adı]", "[OGRENCI_ADI]", "[Öğrenci]"):
		out = out.replace(token, target)
	return out


def render_omaha_care_plan_section(
	connect_db_fn: Callable[[], sqlite3.Connection],
	person_id: int,
	*,
	prefix: str = "cp",
	default_nurse: str = "Okul Revir Sorumlusu",
	latest_measurements_fn: Callable[[int], dict[str, Any]] | None = None,
	on_after_mutation_fn: Callable[[int], None] | None = None,
	show_active_plans: bool = True,
	mask_medical_fn: Callable[[str], str] | None = None,
	ai_bundle_fn: Callable[[int], dict[str, Any]] | None = None,
) -> None:
	"""
	Minimalist, Dark Mode / Liquid Glass uyumlu Türkçe Omaha Sistemi bakım planı oluşturma,
	4 kategorili girişim seçimi ve BDD (1-5 Likert) Giriş -> Ara İzlem -> Çıkış izlem arayüzü.
	"""
	base = f"{prefix}_omh_{person_id}"
	k_fmode = f"{base}_fmode"
	k_dom = f"{base}_dom"
	k_q = f"{base}_q"
	k_prob = f"{base}_prob"
	k_scope = f"{base}_scope"
	k_status = f"{base}_status"
	k_signs_sel = f"{base}_signs_sel"
	k_cus_list = f"{base}_custom_signs_list"
	k_cus_ms = f"{base}_custom_signs_ms"
	k_new_sign = f"{base}_new_custom_sign"
	k_int_buf = f"{base}_interventions_buf"
	k_int_cat = f"{base}_int_cat"
	k_int_tgt = f"{base}_int_tgt"
	k_int_det = f"{base}_int_detail"
	k_bdd_k = f"{base}_bdd_k"
	k_bdd_b = f"{base}_bdd_b"
	k_bdd_s = f"{base}_bdd_s"
	k_visit = f"{base}_visit_sel"
	k_rev = f"{base}_rev"
	k_pstat = f"{base}_plan_stat"
	k_summary = f"{base}_summary"
	k_edit_id = f"{base}_edit_id"

	if k_fmode not in ui.session_state:
		ui.session_state[k_fmode] = _PROBLEM_FILTER_SCHOOL
	if k_dom not in ui.session_state:
		ui.session_state[k_dom] = "ALL"
	if k_q not in ui.session_state:
		ui.session_state[k_q] = ""
	if k_scope not in ui.session_state:
		ui.session_state[k_scope] = "Birey"
	if k_status not in ui.session_state:
		ui.session_state[k_status] = "Mevcut"
	if k_cus_list not in ui.session_state:
		ui.session_state[k_cus_list] = []
	if k_int_buf not in ui.session_state:
		ui.session_state[k_int_buf] = []
	if k_rev not in ui.session_state or not ui.session_state[k_rev]:
		ui.session_state[k_rev] = default_nurse
	if k_pstat not in ui.session_state:
		ui.session_state[k_pstat] = "Aktif - İzlemde"
	if k_bdd_k not in ui.session_state:
		ui.session_state[k_bdd_k] = 3
	if k_bdd_b not in ui.session_state:
		ui.session_state[k_bdd_b] = 3
	if k_bdd_s not in ui.session_state:
		ui.session_state[k_bdd_s] = 3

	visit_labels, visit_map = _load_recent_student_visits(connect_db_fn, person_id)
	edit_plan_id: int | None = ui.session_state.get(k_edit_id)

	# --- A. Tek Satırlık Akıllı Profil & Revir Öneri Şeridi ---
	suggestions = suggest_omaha_problems_from_profile(
		connect_db_fn,
		person_id,
		latest_measurements_fn=latest_measurements_fn,
		max_suggestions=4,
	)
	if suggestions:
		reasons_line = " · ".join(
			f"[{s['problem_code']}] {s['reason']}" for s in suggestions
		)
		safe_reasons = html_lib.escape(reasons_line)
		ui.markdown(
			f"<div style='background:var(--card-bg); border:1px solid var(--line); border-left:3px solid var(--teal); "
			f"border-radius:10px; padding:7px 12px; margin-bottom:6px; font-size:12.5px; color:var(--text-muted);'>"
			f"<b style='color:var(--teal);'>💡 Akıllı Profil Önerisi:</b> {safe_reasons}</div>",
			unsafe_allow_html=True,
		)
		sug_cols = ui.columns(len(suggestions))
		for idx, sug in enumerate(suggestions):
			with sug_cols[idx]:
				btn_lbl = f"⚡ [{sug['problem_code']}] {sug['problem_name']}"
				if ui.button(
					btn_lbl,
					key=f"{base}_sug_btn_{sug['problem_code']}",
					help=f"{sug['reason']} ({sug['suggested_status']})",
					use_container_width=True,
				):
					p_obj = OMAHA_PROBLEMS_BY_CODE.get(sug["problem_code"])
					if p_obj and not p_obj.get("is_school_priority"):
						ui.session_state[k_fmode] = _PROBLEM_FILTER_ALL
					ui.session_state[k_dom] = "ALL"
					ui.session_state[k_q] = ""
					ui.session_state[k_prob] = sug["problem_code"]
					ui.session_state[k_status] = sug["suggested_status"]
					if sug.get("matched_signs"):
						ui.session_state[k_signs_sel] = list(sug["matched_signs"])
					if not str(ui.session_state.get(k_summary) or "").strip():
						ui.session_state[k_summary] = sug["reason"]
					ui.rerun(scope="fragment")

	# --- B. Omaha Bakım Planı Oluşturma / Düzenleme Formu ---
	ai_info = _resolve_ai_bundle(ai_bundle_fn, person_id, default_nurse)
	k_ai_txt = f"{base}_ai_freetext"
	k_ai_msg = f"{base}_ai_status_msg"
	k_ai_sug_ints = f"{base}_ai_extra_ints"
	k_ai_notes = f"{base}_ai_stakeholder_notes"
	has_omh_ai_state = bool(
		ui.session_state.get(k_ai_msg)
		or ui.session_state.get(k_ai_sug_ints)
		or ui.session_state.get(k_ai_notes)
	)

	exp_title = (
		f"✏️ Omaha Bakım Planını Düzenle (#{edit_plan_id})"
		if edit_plan_id is not None
		else "➕ Yeni Omaha Bakım Planı Oluştur"
	)
	with ui.expander(exp_title, expanded=True):
		with ui.expander(
			"✨ Yapay Zeka Desteği (Yazıdan AI ile Doldur · Ek Girişim Öner · Veli/Öğretmen Notu)",
			expanded=has_omh_ai_state,
		):
			if not ai_info["enabled"]:
				ui.warning(_OFFLINE_AI_WARNING_MSG)
			ai_free_inp = ui.text_area(
				"Serbest Klinik Gözlem / Revir Notu (KVKK Korumalı — İsim/TC/Telefon Otomatik Maskelenir)",
				key=k_ai_txt,
				height=68,
				placeholder="Örn: Öğrenci beden eğitimi dersinde hırıltılı solunum ve öksürükle revire geldi, çantasında kurtarıcı inhaler yoktu...",
			)
			ai_b1, ai_b2, ai_b3 = ui.columns([1.45, 1.2, 1.65])
			with ai_b1:
				click_ai_fill = ui.button(
					"✨ Yazıdan AI ile Doldur",
					key=f"{base}_ai_fill_btn",
					type="primary",
					use_container_width=True,
				)
			with ai_b2:
				click_ai_extra = ui.button(
					"💡 Ek Girişim Öner",
					key=f"{base}_ai_sug_int_btn",
					use_container_width=True,
				)
			with ai_b3:
				click_ai_notes = ui.button(
					"👨‍👩‍👧 Veli / Öğretmen Bilgilendirme Notu Üret",
					key=f"{base}_ai_notes_btn",
					use_container_width=True,
				)

			if click_ai_fill:
				if not ai_info["enabled"]:
					ui.session_state[k_ai_msg] = ("warn", _OFFLINE_AI_WARNING_MSG)
				else:
					with ui.spinner("Gemini AI klinik gözlemi Omaha Sistemi alanlarına dönüştürüyor..."):
						ok_ai, draft_ai, used_m = parse_omaha_plan_from_free_text_ai(
							api_key=ai_info["api_key"],
							model=ai_info["model"],
							free_text=ai_free_inp,
							anon_context=ai_info["anon_context"],
							sensitive_names=ai_info["sensitive_names"],
						)
					if ok_ai:
						apply_omaha_template_to_editor_state(prefix, person_id, draft_ai)
						ui.session_state[k_ai_msg] = (
							"ok",
							f"✅ Omaha taslağı Gemini AI ({used_m}) ile aşağıdaki form alanlarına dolduruldu. Lütfen kontrol edip **💾 Omaha Bakım Planını Kaydet** butonuna basın.",
						)
						ui.rerun(scope="fragment")
					else:
						ui.session_state[k_ai_msg] = ("err", str(draft_ai.get("error") or "AI yanıtı alınamadı."))

			if click_ai_extra:
				if not ai_info["enabled"]:
					ui.session_state[k_ai_msg] = ("warn", _OFFLINE_AI_WARNING_MSG)
				else:
					cur_pcode = str(ui.session_state.get(k_prob) or "22").zfill(2)
					cur_signs_all = list(ui.session_state.get(k_signs_sel) or []) + list(ui.session_state.get(k_cus_list) or [])
					cur_ints_all = list(ui.session_state.get(k_int_buf) or [])
					with ui.spinner("Gemini AI seçili Omaha problemine uygun ek girişimler hazırlıyor..."):
						ok_ex, ex_list, ex_msg, used_m = suggest_extra_omaha_interventions_ai(
							api_key=ai_info["api_key"],
							model=ai_info["model"],
							problem_code=cur_pcode,
							scope_modifier=str(ui.session_state.get(k_scope) or "Birey"),
							status_modifier=str(ui.session_state.get(k_status) or "Mevcut"),
							signs=cur_signs_all,
							existing_interventions=cur_ints_all,
							anon_context=ai_info["anon_context"],
							sensitive_names=ai_info["sensitive_names"],
						)
					if ok_ex:
						ui.session_state[k_ai_sug_ints] = {"items": ex_list, "rationale": ex_msg, "model": used_m}
						ui.session_state.pop(k_ai_msg, None)
					else:
						ui.session_state[k_ai_msg] = ("err", ex_msg)

			if click_ai_notes:
				if not ai_info["enabled"]:
					ui.session_state[k_ai_msg] = ("warn", _OFFLINE_AI_WARNING_MSG)
				else:
					cur_pcode = str(ui.session_state.get(k_prob) or "22").zfill(2)
					p_meta = OMAHA_PROBLEMS_BY_CODE.get(cur_pcode, OMAHA_PROBLEMS[0])
					cur_signs_all = list(ui.session_state.get(k_signs_sel) or []) + list(ui.session_state.get(k_cus_list) or [])
					cur_ints_all = list(ui.session_state.get(k_int_buf) or [])
					plan_txt = (
						f"Omaha Problemi: [{p_meta['code']}] {p_meta['name']} ({ui.session_state.get(k_scope)} / {ui.session_state.get(k_status)})\n"
						f"Belirtiler: {', '.join(cur_signs_all) or 'Belirtilmedi'}\n"
						f"Planlanan Girişimler: "
						+ ("; ".join(f"{i.get('category')} - {i.get('target_name')} ({i.get('custom_detail') or ''})" for i in cur_ints_all) or "Belirtilmedi")
						+ f"\nKlinik Özet / Not: {ui.session_state.get(k_summary) or ai_free_inp or ''}"
					)
					with ui.spinner("Gemini AI veli ve öğretmen bilgilendirme taslaklarını hazırlıyor..."):
						ok_nt, nt_data, used_m = generate_care_stakeholder_notes_ai(
							api_key=ai_info["api_key"],
							model=ai_info["model"],
							plan_kind="Omaha Sistemi",
							plan_summary_text=plan_txt,
							anon_context=ai_info["anon_context"],
							school_name=ai_info["school_name"],
							nurse_name=ai_info["nurse_name"],
							sensitive_names=ai_info["sensitive_names"],
						)
					if ok_nt:
						g_txt = _personalize_stakeholder_placeholder(nt_data.get("guardian_note", ""), ai_info["display_student_name"])
						t_txt = _personalize_stakeholder_placeholder(nt_data.get("teacher_note", ""), ai_info["display_student_name"])
						ui.session_state[k_ai_notes] = {"guardian": g_txt, "teacher": t_txt, "model": used_m}
						ui.session_state[f"{base}_ai_g_txa"] = g_txt
						ui.session_state[f"{base}_ai_t_txa"] = t_txt
						ui.session_state.pop(k_ai_msg, None)
					else:
						ui.session_state[k_ai_msg] = ("err", str(nt_data.get("error") or "Bilgilendirme notu üretilemedi."))

			saved_msg = ui.session_state.get(k_ai_msg)
			if isinstance(saved_msg, tuple) and len(saved_msg) == 2:
				m_kind, m_body = saved_msg
				if m_kind == "ok":
					ui.info(m_body)
				elif m_kind == "warn":
					ui.warning(m_body)
				else:
					ui.error(f"Gemini AI uyarısı: {m_body}")

			saved_extra = ui.session_state.get(k_ai_sug_ints)
			if isinstance(saved_extra, dict) and saved_extra.get("items"):
				ui.caption(f"💡 **Önerilen Ek Girişimler ({saved_extra.get('model') or 'Gemini'}):** {saved_extra.get('rationale') or ''}")
				ex_items: list[dict[str, Any]] = list(saved_extra["items"])
				for ex_i, ex_it in enumerate(ex_items):
					ec1, ec2 = ui.columns([4.8, 0.9], vertical_alignment="center")
					with ec1:
						det_p = f" — {ex_it['custom_detail']}" if ex_it.get("custom_detail") else ""
						ui.markdown(f"- **{ex_it['category']}** · `[{ex_it['target_code']}]` {ex_it['target_name']}{det_p}")
					with ec2:
						if ui.button("➕ Ekle", key=f"{base}_ai_pick_ex_{ex_i}", use_container_width=True):
							buf_cur = list(ui.session_state.get(k_int_buf) or [])
							buf_cur.append(dict(ex_it))
							ui.session_state[k_int_buf] = buf_cur
							ex_items.pop(ex_i)
							if ex_items:
								ui.session_state[k_ai_sug_ints] = {**saved_extra, "items": ex_items}
							else:
								ui.session_state.pop(k_ai_sug_ints, None)
							ui.rerun(scope="fragment")
				ea1, ea2 = ui.columns([2.5, 1.2])
				with ea1:
					if ui.button("➕ Tüm Önerileri Girişimlere Aktar", key=f"{base}_ai_add_all_ex", use_container_width=True):
						buf_cur = list(ui.session_state.get(k_int_buf) or [])
						buf_cur.extend(dict(x) for x in ex_items)
						ui.session_state[k_int_buf] = buf_cur
						ui.session_state.pop(k_ai_sug_ints, None)
						ui.rerun(scope="fragment")
				with ea2:
					if ui.button("✖️ Önerileri Kapat", key=f"{base}_ai_cls_ex", use_container_width=True):
						ui.session_state.pop(k_ai_sug_ints, None)
						ui.rerun(scope="fragment")

			saved_notes = ui.session_state.get(k_ai_notes)
			if isinstance(saved_notes, dict):
				nc1, nc2 = ui.columns(2)
				with nc1:
					ui.text_area("📨 Veli Bilgilendirme Notu Taslağı", height=105, key=f"{base}_ai_g_txa")
				with nc2:
					ui.text_area("🏫 Öğretmen Bilgilendirme Notu Taslağı", height=105, key=f"{base}_ai_t_txa")
				if ui.button("✖️ Bilgilendirme Taslaklarını Kapat", key=f"{base}_ai_cls_notes"):
					ui.session_state.pop(k_ai_notes, None)
					ui.session_state.pop(f"{base}_ai_g_txa", None)
					ui.session_state.pop(f"{base}_ai_t_txa", None)
					ui.rerun(scope="fragment")

			ui.render_clinical_support_notice("ai_ocr")

		# 1. Problem Sınıflama ve Düzenleyiciler
		ui.markdown("##### 1. 🌐 Problem Sınıflama ve Düzenleyiciler")
		f_c1, f_c2, f_c3 = ui.columns([1.35, 1.45, 1.7])
		with f_c1:
			filter_mode = ui.selectbox(
				"Problem Havuzu",
				[_PROBLEM_FILTER_SCHOOL, _PROBLEM_FILTER_ALL],
				key=k_fmode,
			)
		with f_c2:
			dom_opts = ["ALL", "I", "II", "III", "IV"]
			dom_fmt = lambda dc: "Tüm Alanlar (I–IV)" if dc == "ALL" else f"{dc} · {OMAHA_DOMAINS[dc]['name']}"
			dom_sel = ui.selectbox("Omaha Alanı", dom_opts, format_func=dom_fmt, key=k_dom)
		with f_c3:
			search_q = ui.text_input(
				"Problem veya Belirti Ara",
				key=k_q,
				placeholder="Örn: astım, ağrı, diyabet, görme, ateş...",
			)

		# Arama yazıldığında 42 problemin tamamında ara
		only_prio = (filter_mode == _PROBLEM_FILTER_SCHOOL) and not bool(str(search_q or "").strip())
		eff_dom = "" if dom_sel == "ALL" else dom_sel
		filtered_probs = get_omaha_problems(
			school_priority_only=only_prio,
			domain_code=eff_dom,
			search_query=search_q,
		)
		if not filtered_probs:
			ui.caption("⚠️ Arama kriterine uyan problem bulunamadı; okul öncelikli liste gösteriliyor.")
			filtered_probs = get_omaha_problems(school_priority_only=True)

		prob_codes = [p["code"] for p in filtered_probs]
		p_c1, p_c2, p_c3 = ui.columns([2.4, 1.0, 1.2])
		with p_c1:
			sel_prob_code = ui.selectbox(
				"Omaha Problemi",
				prob_codes,
				format_func=_format_problem_option,
				key=k_prob,
			)
		with p_c2:
			sel_scope = ui.selectbox("Düzey", OMAHA_MODIFIERS_SCOPE, key=k_scope)
		with p_c3:
			sel_status = ui.selectbox("Durum", OMAHA_MODIFIERS_STATUS, key=k_status)

		active_prob = OMAHA_PROBLEMS_BY_CODE.get(str(sel_prob_code or "22").zfill(2), OMAHA_PROBLEMS[0])

		# 2. Belirti ve Bulgular
		ui.markdown("##### 2. 🔍 Belirti ve Bulgular")
		if sel_status == "Sağlığı Geliştirme":
			ui.caption("ℹ️ 'Sağlığı Geliştirme' durumunda standart belirti seçimi zorunlu değildir; isteğe bağlı seçebilir veya harici gözlem ekleyebilirsiniz.")

		selected_std_signs = ui.multiselect(
			f"Standart Belirti / Bulgular — [{active_prob['code']}] {active_prob['name']}",
			active_prob["signs_symptoms"],
			key=k_signs_sel,
			placeholder="Listeden bir veya birden fazla belirti/bulgu seçin...",
		)

		cs_c1, cs_c2 = ui.columns([3.4, 1.0], vertical_alignment="bottom")
		with cs_c1:
			new_custom_sign = ui.text_input(
				"+ Listede Olmayan Harici Belirti / Bulgu Yaz",
				key=k_new_sign,
				placeholder="Standart listede yer almayan vakaya özgü bulguyu yazıp ekleyin...",
			)
		with cs_c2:
			if ui.button("➕ Belirti Ekle", key=f"{base}_add_csign_btn", use_container_width=True):
				clean_cs = re.sub(r"\s+", " ", str(new_custom_sign or "").strip())
				if clean_cs:
					cur_cs = list(ui.session_state.get(k_cus_list) or [])
					if _tr_fold(clean_cs) not in {_tr_fold(x) for x in cur_cs}:
						cur_cs.append(clean_cs)
					ui.session_state[k_cus_list] = cur_cs
					ui.session_state[k_cus_ms] = list(cur_cs)
					ui.session_state[k_new_sign] = ""
					ui.rerun(scope="fragment")

		cur_custom_pool: list[str] = list(ui.session_state.get(k_cus_list) or [])
		if cur_custom_pool:
			kept_custom_signs = ui.multiselect(
				"Eklenen Harici Belirti / Bulgular (Kaldırmak için × tıklayın)",
				cur_custom_pool,
				default=cur_custom_pool,
				key=k_cus_ms,
			)
			if len(kept_custom_signs) != len(cur_custom_pool):
				ui.session_state[k_cus_list] = list(kept_custom_signs)
				cur_custom_pool = list(kept_custom_signs)

		# 3. Girişim Şeması (4 Kategori x 75+1 Odak)
		ui.markdown("##### 3. 🛠️ Girişim Şeması (4 Kategori & 75 Odak + Harici Girişim)")
		target_codes = [t["code"] for t in OMAHA_TARGETS]
		i_c1, i_c2, i_c3, i_c4 = ui.columns([1.55, 1.75, 1.5, 0.7], vertical_alignment="bottom")
		with i_c1:
			picked_cat = ui.selectbox("Girişim Kategorisi", OMAHA_INTERVENTION_CATEGORIES, key=k_int_cat)
		with i_c2:
			picked_tgt_code = ui.selectbox(
				"Standart Odak / Hedef (01–76)",
				target_codes,
				format_func=_format_target_option,
				key=k_int_tgt,
			)
		with i_c3:
			picked_detail = ui.text_input(
				"Özgü Detay veya Harici Girişim",
				key=k_int_det,
				placeholder="Uygulama notu veya '76 · Diğer' harici madde...",
			)
		with i_c4:
			if ui.button("➕ Ekle", key=f"{base}_add_int_btn", use_container_width=True):
				clean_det = re.sub(r"\s+", " ", str(picked_detail or "").strip())
				tgt_obj = OMAHA_TARGETS_BY_CODE.get(str(picked_tgt_code or "01").zfill(2), OMAHA_TARGETS[0])
				is_other = tgt_obj["code"] == "76"
				if is_other and not clean_det:
					ui.warning("'76 · Diğer' seçildiğinde lütfen yan alana harici girişim metnini yazın.")
				else:
					buf = list(ui.session_state.get(k_int_buf) or [])
					buf.append({
						"category": picked_cat,
						"target_code": tgt_obj["code"],
						"target_name": clean_det if is_other else tgt_obj["name"],
						"custom_detail": "" if is_other else clean_det,
						"is_custom": is_other,
					})
					ui.session_state[k_int_buf] = buf
					ui.session_state[k_int_det] = ""
					ui.rerun(scope="fragment")

		planned_ints: list[dict[str, Any]] = list(ui.session_state.get(k_int_buf) or [])
		if planned_ints:
			for idx_int, it in enumerate(planned_ints):
				r_c1, r_c2 = ui.columns([5.2, 0.6], vertical_alignment="center")
				with r_c1:
					cat_s = html_lib.escape(str(it.get("category") or ""))
					t_code_s = html_lib.escape(str(it.get("target_code") or ""))
					t_name_s = html_lib.escape(str(it.get("target_name") or ""))
					det_raw = str(it.get("custom_detail") or "").strip()
					det_html = f" — <span style='color:var(--text-muted);'>{html_lib.escape(det_raw)}</span>" if det_raw else ""
					cust_tag = (
						" <span style='font-size:11px; padding:1px 6px; border-radius:8px; border:1px solid var(--teal); color:var(--teal);'>Harici</span>"
						if it.get("is_custom")
						else ""
					)
					ui.markdown(
						f"<div style='background:var(--card-bg); border:1px solid var(--line); border-radius:8px; padding:6px 10px; font-size:13px;'>"
						f"<b style='color:var(--teal);'>{cat_s}</b> · <span>[{t_code_s}] {t_name_s}</span>{cust_tag}{det_html}</div>",
						unsafe_allow_html=True,
					)
				with r_c2:
					if ui.button("✕", key=f"{base}_rm_int_{idx_int}", help="Bu girişimi kaldır", use_container_width=True):
						planned_ints.pop(idx_int)
						ui.session_state[k_int_buf] = planned_ints
						ui.rerun(scope="fragment")
		else:
			ui.caption("Henüz girişim eklenmedi. Yukarıdan kategori ve odak seçip **➕ Ekle** butonuna basın.")

		# 4. Sonuç Değerlendirme Ölçeği (BDD 1-5 Likert) & Kayıt
		ui.markdown("##### 4. 📊 Sonuç Değerlendirme Ölçeği — BDD (1–5 Likert)")
		score_opts = [1, 2, 3, 4, 5]
		if edit_plan_id is None:
			b_c1, b_c2, b_c3 = ui.columns(3)
			with b_c1:
				val_bdd_k = ui.selectbox(
					"Bilgi (Giriş Puanı)",
					score_opts,
					format_func=lambda s: OMAHA_BDD_RUBRIC["knowledge"][int(s)],
					key=k_bdd_k,
				)
			with b_c2:
				val_bdd_b = ui.selectbox(
					"Davranış (Giriş Puanı)",
					score_opts,
					format_func=lambda s: OMAHA_BDD_RUBRIC["behavior"][int(s)],
					key=k_bdd_b,
				)
			with b_c3:
				val_bdd_s = ui.selectbox(
					"Durum (Giriş Puanı)",
					score_opts,
					format_func=lambda s: OMAHA_BDD_RUBRIC["status"][int(s)],
					key=k_bdd_s,
				)
		else:
			val_bdd_k = int(ui.session_state.get(k_bdd_k, 3))
			val_bdd_b = int(ui.session_state.get(k_bdd_b, 3))
			val_bdd_s = int(ui.session_state.get(k_bdd_s, 3))
			ui.caption("ℹ️ Düzenleme modunda mevcut BDD geçmişi korunur; yeni **Ara İzlem** veya **Çıkış** puanlarını aşağıdaki plan kartından ekleyebilirsiniz.")

		m_c1, m_c2, m_c3 = ui.columns([1.6, 1.3, 1.2])
		with m_c1:
			sel_visit_lbl = ui.selectbox("İlişkili Revir Başvurusu (İsteğe Bağlı)", visit_labels, key=k_visit)
		with m_c2:
			val_rev = ui.text_input("Sorumlu Sağlık Personeli", key=k_rev, placeholder=default_nurse)
		with m_c3:
			val_pstat = ui.selectbox("Plan Durumu", OMAHA_PLAN_STATUS_OPTIONS, key=k_pstat)

		val_summary = ui.text_input(
			"Kısa Klinik Özet / İzlem Notu (İsteğe Bağlı)",
			key=k_summary,
			placeholder="Örn: Beden eğitimi öncesi inhaler kontrolü ve sınıf öğretmeni bilgilendirmesi...",
		)

		act_cols = ui.columns([3.0, 1.0]) if edit_plan_id is not None else [None]
		save_clicked = False
		if edit_plan_id is not None:
			with act_cols[0]:
				save_clicked = ui.button(
					"💾 Omaha Bakım Planını Güncelle",
					type="primary",
					use_container_width=True,
					key=f"{base}_save_btn",
				)
			with act_cols[1]:
				if ui.button("✖️ İptal", type="secondary", use_container_width=True, key=f"{base}_cancel_edit_btn"):
					_reset_omaha_editor_state(prefix, person_id, default_nurse)
					ui.rerun(scope="fragment")
		else:
			save_clicked = ui.button(
				"💾 Omaha Bakım Planını Kaydet",
				type="primary",
				use_container_width=True,
				key=f"{base}_save_btn",
			)

		# Doldurulmuş Omaha planını kişisel şablon olarak kaydetme şeridi
		st_c1, st_c2 = ui.columns([3.0, 1.3], vertical_alignment="bottom")
		with st_c1:
			tpl_save_title = ui.text_input(
				"Şablon Adı (Tekrar Kullanmak İçin)",
				key=f"{base}_save_tpl_title",
				placeholder=f"Örn: [{active_prob['code']}] {active_prob['name']} ({sel_scope}) İzlem Şablonu",
			)
		with st_c2:
			if ui.button("⭐ Bunu Şablon Olarak Kaydet", key=f"{base}_save_as_tpl_btn", use_container_width=True):
				eff_tpl_title = re.sub(r"\s+", " ", str(tpl_save_title or "").strip())
				if not eff_tpl_title:
					eff_tpl_title = f"[{active_prob['code']}] {active_prob['name']} ({sel_scope} · {sel_status}) Omaha Şablonu"
				save_care_plan_template(
					connect_db_fn,
					title=eff_tpl_title,
					template_type="Omaha",
					category_tag=active_prob["domain_name"],
					description=f"[{active_prob['code']}] {active_prob['name']} — {sel_scope} / {sel_status}",
					schema_fields=[],
					default_values={
						"problem_code": active_prob["code"],
						"scope_modifier": sel_scope,
						"status_modifier": sel_status,
						"signs_selected": list(selected_std_signs or []),
						"signs_custom": list(ui.session_state.get(k_cus_list) or []),
						"interventions": list(ui.session_state.get(k_int_buf) or []),
						"clinical_summary": str(val_summary or "").strip(),
						"plan_status": val_pstat,
						"bdd_k": int(val_bdd_k),
						"bdd_b": int(val_bdd_b),
						"bdd_s": int(val_bdd_s),
					},
					created_by=str(val_rev or default_nurse).strip(),
				)
				ui.session_state[f"{base}_save_tpl_title"] = ""
				ui.success(f"'{eff_tpl_title}' kişisel şablonlara kaydedildi.")
				ui.rerun(scope="fragment")

		if save_clicked:
			# Sağlığı Geliştirme dışındaki Mevcut durumda en az 1 belirti veya girişim uyarısı/kontrolü
			final_custom_signs = list(ui.session_state.get(k_cus_list) or [])
			final_ints = list(ui.session_state.get(k_int_buf) or [])
			if sel_status == "Mevcut" and not selected_std_signs and not final_custom_signs:
				ui.error("'Mevcut' durumdaki bir Omaha problemi için lütfen en az bir standart veya harici belirti/bulgu seçin.")
			else:
				linked_vid = visit_map.get(sel_visit_lbl)
				init_bdd_payload = (
					{
						"eval_stage": "Giriş",
						"knowledge_score": int(val_bdd_k),
						"behavior_score": int(val_bdd_b),
						"status_score": int(val_bdd_s),
						"eval_note": str(val_summary or "").strip(),
						"evaluated_by": str(val_rev or default_nurse).strip(),
					}
					if edit_plan_id is None
					else None
				)
				save_omaha_care_plan(
					connect_db_fn,
					student_id=person_id,
					problem_code=active_prob["code"],
					scope_modifier=sel_scope,
					status_modifier=sel_status,
					signs_selected=list(selected_std_signs or []),
					signs_custom=final_custom_signs,
					interventions=final_ints,
					initial_bdd=init_bdd_payload,
					clinical_summary=str(val_summary or "").strip(),
					plan_status=val_pstat,
					reviewed_by=str(val_rev or default_nurse).strip(),
					visit_id=linked_vid,
					plan_id=edit_plan_id,
				)
				if callable(on_after_mutation_fn):
					on_after_mutation_fn(person_id)
				_reset_omaha_editor_state(prefix, person_id, default_nurse)
				ui.success("Omaha bakım planı başarıyla kaydedildi.")
				ui.rerun(scope="fragment")

	# --- C. Kayıtlı Omaha Bakım Planları ve BDD Gelişim Takibi ---
	if not show_active_plans:
		return

	saved_plans = get_student_omaha_plans(connect_db_fn, person_id)
	ui.markdown("##### 📑 Kayıtlı Omaha Bakım Planları")
	if not saved_plans:
		ui.caption("Kişiye ait henüz kayıtlı bir Omaha bakım planı bulunmuyor.")
		return

	for pl in saved_plans:
		pid = int(pl["id"])
		p_stat = str(pl.get("plan_status") or "Aktif - İzlemde")
		bdd_badge = str(pl.get("bdd_badge") or "BDD Puanı Girilmedi")
		p_title = (
			f"🌐 {str(pl.get('created_at') or '')[:10]} · [{pl['problem_code']}] {pl['problem_name']} "
			f"({pl['scope_modifier']} · {pl['status_modifier']}) — {bdd_badge} [{p_stat}]"
		)
		with ui.expander(p_title, expanded=False):
			safe_dom = html_lib.escape(f"{pl['domain_code']} · {pl['domain_name']}")
			safe_mod = html_lib.escape(f"{pl['scope_modifier']} · {pl['status_modifier']}")
			safe_stat = html_lib.escape(p_stat)
			safe_bdd = html_lib.escape(bdd_badge)
			safe_rev = html_lib.escape(str(pl.get("reviewed_by") or "Belirtilmedi"))
			safe_dt = html_lib.escape(str(pl.get("updated_at") or pl.get("created_at") or ""))
			vid_info = f" · Başvuru #{pl['visit_id']}" if pl.get("visit_id") else ""

			hdr_c1, hdr_c2, hdr_c3, hdr_c4, hdr_c5 = ui.columns([2.4, 0.85, 0.85, 0.7, 0.65], vertical_alignment="center")
			with hdr_c1:
				ui.markdown(
					f"<div style='display:flex; flex-wrap:wrap; gap:6px; align-items:center; font-size:12.5px;'>"
					f"<span style='background:var(--mint); color:var(--teal); border:1px solid var(--teal); padding:2px 9px; border-radius:999px; font-weight:600;'>● {safe_stat}</span>"
					f"<span style='background:var(--card-bg); color:var(--text-main); border:1px solid var(--line); padding:2px 9px; border-radius:999px;'>{safe_dom} · {safe_mod}</span>"
					f"<span style='background:var(--card-bg); color:var(--teal); border:1px solid var(--line); padding:2px 9px; border-radius:999px; font-weight:600;'>📊 {safe_bdd}</span>"
					f"<span style='color:var(--text-muted);'>Son Güncelleme: {safe_dt} · Sorumlu: <b>{safe_rev}</b>{html_lib.escape(vid_info)}</span>"
					f"</div>",
					unsafe_allow_html=True,
				)
			with hdr_c2:
				ui.download_button(
					"🖨️ Word (.docx)",
					data=lambda _pl=dict(pl): build_unified_care_plan_docx(
						mode="omaha",
						student=fetch_student_export_meta(connect_db_fn, person_id),
						plan_data=_pl,
						app_settings=fetch_app_export_settings(connect_db_fn),
					),
					file_name=_safe_docx_filename("Omaha_Bakim_Plani", f"Kisi_{person_id}", pid),
					mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
					key=f"{base}_docx_pl_{pid}",
					use_container_width=True,
				)
			with hdr_c3:
				if ui.button("⭐ Şablon Yap", key=f"{base}_tpl_pl_{pid}", help="Bu Omaha planını kişisel şablonlara kaydet", use_container_width=True):
					first_ev = (pl.get("evaluations") or [{}])[0]
					card_tpl_title = f"[{pl['problem_code']}] {pl['problem_name']} ({pl['scope_modifier']}) Şablonu #{pid}"
					save_care_plan_template(
						connect_db_fn,
						title=card_tpl_title,
						template_type="Omaha",
						category_tag=str(pl.get("domain_name") or "Omaha"),
						description=str(pl.get("clinical_summary") or f"[{pl['problem_code']}] {pl['problem_name']}"),
						schema_fields=[],
						default_values={
							"problem_code": str(pl["problem_code"]),
							"scope_modifier": str(pl.get("scope_modifier") or "Birey"),
							"status_modifier": str(pl.get("status_modifier") or "Mevcut"),
							"signs_selected": list(pl.get("signs_selected") or []),
							"signs_custom": list(pl.get("signs_custom") or []),
							"interventions": [
								{
									"category": str(it.get("category") or OMAHA_INTERVENTION_CATEGORIES[0]),
									"target_code": str(it.get("target_code") or ""),
									"target_name": str(it.get("target_name") or ""),
									"custom_detail": str(it.get("custom_detail") or ""),
									"is_custom": bool(it.get("is_custom")),
								}
								for it in (pl.get("interventions") or [])
							],
							"clinical_summary": str(pl.get("clinical_summary") or ""),
							"plan_status": "Aktif - İzlemde",
							"bdd_k": clamp_bdd_score(first_ev.get("knowledge_score", 3)),
							"bdd_b": clamp_bdd_score(first_ev.get("behavior_score", 3)),
							"bdd_s": clamp_bdd_score(first_ev.get("status_score", 3)),
						},
						created_by=str(pl.get("reviewed_by") or default_nurse),
					)
					ui.success(f"'{card_tpl_title}' şablonlarım bölümüne kaydedildi.")
					ui.rerun(scope="fragment")
			with hdr_c4:
				if ui.button("✏️ Düzenle", key=f"{base}_edit_pl_{pid}", use_container_width=True):
					_populate_omaha_editor_from_plan(prefix, person_id, pl, visit_labels, visit_map)
					ui.rerun(scope="fragment")
			with hdr_c5:
				if ui.button("🗑️ Sil", key=f"{base}_del_pl_{pid}", use_container_width=True):
					delete_omaha_care_plan(connect_db_fn, pid, student_id=person_id)
					if callable(on_after_mutation_fn):
						on_after_mutation_fn(person_id)
					if ui.session_state.get(k_edit_id) == pid:
						_reset_omaha_editor_state(prefix, person_id, default_nurse)
					ui.warning("Omaha bakım planı silindi.")
					ui.rerun(scope="fragment")

			if pl.get("clinical_summary"):
				sum_txt = str(pl["clinical_summary"])
				if callable(mask_medical_fn):
					sum_txt = mask_medical_fn(sum_txt)
				ui.caption(f"📝 **Klinik Özet:** {sum_txt}")

			col_l, col_r = ui.columns(2)
			with col_l:
				with ui.container(border=True):
					ui.markdown("**🔍 Belirti ve Bulgular**")
					std_s = list(pl.get("signs_selected") or [])
					cus_s = list(pl.get("signs_custom") or [])
					if not std_s and not cus_s:
						ui.caption("Belirti/bulgu işaretlenmemiş (Sağlığı Geliştirme / Potansiyel).")
					else:
						lines_s = [f"- {s}" for s in std_s] + [f"- *(Harici)* {s}" for s in cus_s]
						body_s = "\n".join(lines_s)
						if callable(mask_medical_fn):
							body_s = mask_medical_fn(body_s)
						ui.markdown(body_s)

			with col_r:
				with ui.container(border=True):
					ui.markdown("**🛠️ Planlanan Girişimler (4 Kategori)**")
					ints_list = list(pl.get("interventions") or [])
					if not ints_list:
						ui.caption("Kayıtlı girişim bulunmuyor.")
					else:
						by_cat: dict[str, list[str]] = {}
						for it in ints_list:
							cat_k = str(it.get("category") or "Diğer")
							tag = " *(Harici)*" if it.get("is_custom") else ""
							det_s = f" — {it['custom_detail']}" if it.get("custom_detail") else ""
							code_p = f"[{it['target_code']}] " if it.get("target_code") else ""
							by_cat.setdefault(cat_k, []).append(f"  - {code_p}{it.get('target_name') or ''}{tag}{det_s}")
						md_chunks = []
						for cat_nm in OMAHA_INTERVENTION_CATEGORIES:
							if cat_nm in by_cat:
								md_chunks.append(f"- **{cat_nm}**\n" + "\n".join(by_cat[cat_nm]))
						out_int_md = "\n".join(md_chunks)
						if callable(mask_medical_fn):
							out_int_md = mask_medical_fn(out_int_md)
						ui.markdown(out_int_md)

			# BDD Değerlendirme Geçmişi & Yeni Ara İzlem / Çıkış Ekleme
			with ui.container(border=True):
				ui.markdown("**📊 Sonuç Değerlendirme Ölçeği (BDD: Giriş → Ara İzlem → Çıkış)**")
				eval_list = list(pl.get("evaluations") or [])
				if eval_list:
					ev_rows = [
						{
							"Aşama": str(ev.get("eval_stage") or ""),
							"Tarih": str(ev.get("eval_date") or "")[:16].replace("T", " "),
							"Bilgi (1-5)": OMAHA_BDD_RUBRIC["knowledge"].get(int(ev["knowledge_score"]), str(ev["knowledge_score"])),
							"Davranış (1-5)": OMAHA_BDD_RUBRIC["behavior"].get(int(ev["behavior_score"]), str(ev["behavior_score"])),
							"Durum (1-5)": OMAHA_BDD_RUBRIC["status"].get(int(ev["status_score"]), str(ev["status_score"])),
							"İzlem Notu": str(ev.get("eval_note") or "—"),
							"Değerlendiren": str(ev.get("evaluated_by") or "—"),
						}
						for ev in eval_list
					]
					ui.dataframe(pd.DataFrame(ev_rows), use_container_width=True, hide_index=True)

				ev_c1, ev_c2, ev_c3, ev_c4, ev_c5, ev_c6 = ui.columns([1.05, 1.0, 1.0, 1.0, 1.35, 0.9], vertical_alignment="bottom")
				score_5 = [1, 2, 3, 4, 5]
				last_ev = eval_list[-1] if eval_list else {}
				def_k = clamp_bdd_score(last_ev.get("knowledge_score", 3))
				def_b = clamp_bdd_score(last_ev.get("behavior_score", 3))
				def_s = clamp_bdd_score(last_ev.get("status_score", 3))
				with ev_c1:
					n_stage = ui.selectbox("Yeni Aşama", ["Ara İzlem", "Çıkış"], key=f"{base}_ev_stg_{pid}")
				with ev_c2:
					n_k = ui.selectbox(
						"Bilgi",
						score_5,
						index=score_5.index(def_k),
						format_func=lambda s: OMAHA_BDD_RUBRIC["knowledge"][int(s)],
						key=f"{base}_ev_k_{pid}",
					)
				with ev_c3:
					n_b = ui.selectbox(
						"Davranış",
						score_5,
						index=score_5.index(def_b),
						format_func=lambda s: OMAHA_BDD_RUBRIC["behavior"][int(s)],
						key=f"{base}_ev_b_{pid}",
					)
				with ev_c4:
					n_s = ui.selectbox(
						"Durum",
						score_5,
						index=score_5.index(def_s),
						format_func=lambda s: OMAHA_BDD_RUBRIC["status"][int(s)],
						key=f"{base}_ev_s_{pid}",
					)
				with ev_c5:
					n_note = ui.text_input("İzlem Notu", key=f"{base}_ev_nt_{pid}", placeholder="Kısa değerlendirme notu...")
				with ev_c6:
					if ui.button("📈 Puan Ekle", key=f"{base}_ev_add_{pid}", type="primary", use_container_width=True):
						add_omaha_evaluation(
							connect_db_fn,
							plan_id=pid,
							eval_stage=n_stage,
							knowledge_score=int(n_k),
							behavior_score=int(n_b),
							status_score=int(n_s),
							eval_note=str(n_note or "").strip(),
							evaluated_by=str(ui.session_state.get(k_rev) or default_nurse).strip(),
						)
						ui.session_state.pop(f"{base}_ev_nt_{pid}", None)
						if callable(on_after_mutation_fn):
							on_after_mutation_fn(person_id)
						ui.success(f"{n_stage} BDD puanlaması kaydedildi.")
						ui.rerun(scope="fragment")

			# Kayıtlı Omaha kartı üzerinden tek tıkla Veli / Öğretmen Bilgilendirme Notu (AI)
			k_card_nt = f"{base}_card_notes_{pid}"
			if ui.button("👨‍👩‍👧 Veli / Öğretmen Bilgilendirme Notu Üret (AI)", key=f"{base}_card_ai_notes_btn_{pid}"):
				if not ai_info["enabled"]:
					ui.session_state[k_card_nt] = {"error": _OFFLINE_AI_WARNING_MSG}
				else:
					c_signs = list(pl.get("signs_selected") or []) + list(pl.get("signs_custom") or [])
					c_ints = list(pl.get("interventions") or [])
					c_summary = (
						f"Omaha Problemi: [{pl['problem_code']}] {pl['problem_name']} ({pl['scope_modifier']} / {pl['status_modifier']})\n"
						f"BDD Gelişimi: {bdd_badge}\n"
						f"Belirtiler: {', '.join(c_signs) or 'Belirtilmedi'}\n"
						f"Girişimler: "
						+ ("; ".join(f"{i.get('category')}: {i.get('target_name')} ({i.get('custom_detail') or ''})" for i in c_ints) or "Belirtilmedi")
						+ f"\nKlinik Özet: {pl.get('clinical_summary') or ''}"
					)
					with ui.spinner("Gemini AI veli ve öğretmen bilgilendirme notlarını hazırlıyor..."):
						ok_cn, cn_data, used_cm = generate_care_stakeholder_notes_ai(
							api_key=ai_info["api_key"],
							model=ai_info["model"],
							plan_kind="Omaha Sistemi",
							plan_summary_text=c_summary,
							anon_context=ai_info["anon_context"],
							school_name=ai_info["school_name"],
							nurse_name=ai_info["nurse_name"],
							sensitive_names=ai_info["sensitive_names"],
						)
					if ok_cn:
						cg = _personalize_stakeholder_placeholder(cn_data.get("guardian_note", ""), ai_info["display_student_name"])
						ct = _personalize_stakeholder_placeholder(cn_data.get("teacher_note", ""), ai_info["display_student_name"])
						ui.session_state[k_card_nt] = {"guardian": cg, "teacher": ct, "model": used_cm}
						ui.session_state[f"{base}_cg_txa_{pid}"] = cg
						ui.session_state[f"{base}_ct_txa_{pid}"] = ct
					else:
						ui.session_state[k_card_nt] = {"error": str(cn_data.get("error") or "Bilgilendirme notu üretilemedi.")}

			card_nt_state = ui.session_state.get(k_card_nt)
			if isinstance(card_nt_state, dict):
				if card_nt_state.get("error"):
					ui.warning(str(card_nt_state["error"]))
				else:
					cnc1, cnc2 = ui.columns(2)
					with cnc1:
						ui.text_area("📨 Veli Bilgilendirme Notu Taslağı", height=100, key=f"{base}_cg_txa_{pid}")
					with cnc2:
						ui.text_area("🏫 Öğretmen Bilgilendirme Notu Taslağı", height=100, key=f"{base}_ct_txa_{pid}")
				ui.render_clinical_support_notice("ai_ocr")


def apply_omaha_template_to_editor_state(
	prefix: str,
	person_id: int,
	default_values: dict[str, Any],
) -> None:
	"""Kayıtlı bir 'Omaha' şablonunun varsayılan değerlerini Omaha formunun oturum durumuna yükler."""
	base = f"{prefix}_omh_{person_id}"
	p_code = str(default_values.get("problem_code") or "22").zfill(2)
	prob = OMAHA_PROBLEMS_BY_CODE.get(p_code)
	if prob and not prob.get("is_school_priority"):
		ui.session_state[f"{base}_fmode"] = _PROBLEM_FILTER_ALL
	ui.session_state[f"{base}_dom"] = "ALL"
	ui.session_state[f"{base}_q"] = ""
	ui.session_state.pop(f"{base}_edit_id", None)
	ui.session_state[f"{base}_prob"] = p_code
	ui.session_state[f"{base}_scope"] = str(default_values.get("scope_modifier") or "Birey")
	ui.session_state[f"{base}_status"] = str(default_values.get("status_modifier") or "Mevcut")
	ui.session_state[f"{base}_signs_sel"] = list(default_values.get("signs_selected") or [])
	cus_s = list(default_values.get("signs_custom") or [])
	ui.session_state[f"{base}_custom_signs_list"] = cus_s
	ui.session_state[f"{base}_custom_signs_ms"] = list(cus_s)
	ui.session_state[f"{base}_interventions_buf"] = [
		dict(it) for it in (default_values.get("interventions") or []) if isinstance(it, dict)
	]
	ui.session_state[f"{base}_summary"] = str(default_values.get("clinical_summary") or "")
	ui.session_state[f"{base}_plan_stat"] = str(default_values.get("plan_status") or "Aktif - İzlemde")
	ui.session_state[f"{base}_bdd_k"] = clamp_bdd_score(default_values.get("bdd_k", 3))
	ui.session_state[f"{base}_bdd_b"] = clamp_bdd_score(default_values.get("bdd_b", 3))
	ui.session_state[f"{base}_bdd_s"] = clamp_bdd_score(default_values.get("bdd_s", 3))
	ui.session_state.pop(f"{prefix}_tplm_{person_id}_rec_edit_id", None)
	ui.session_state[f"{prefix}_care_mode_{person_id}"] = "🌐 Omaha Sistemi"


def apply_nanda_template_to_editor_state(
	prefix: str,
	person_id: int,
	default_values: dict[str, Any],
	*,
	compiled_facts: str = "",
) -> None:
	"""Kayıtlı bir 'NANDA-I' şablonunun değerlerini NANDA-I formunun oturum durumuna yükler."""
	ui.session_state[f"{prefix}_diag_{person_id}"] = str(default_values.get("diagnosis") or default_values.get("nursing_diagnosis") or "")
	tpl_facts = str(default_values.get("observed_facts") or "").strip()
	if compiled_facts and tpl_facts:
		ui.session_state[f"{prefix}_facts_{person_id}"] = f"{compiled_facts.strip()}\n\n[Şablon Klinik Olgusu]: {tpl_facts}"
	elif tpl_facts:
		ui.session_state[f"{prefix}_facts_{person_id}"] = tpl_facts
	elif compiled_facts:
		ui.session_state[f"{prefix}_facts_{person_id}"] = compiled_facts
	ui.session_state[f"{prefix}_goals_{person_id}"] = str(default_values.get("goals") or "")
	ui.session_state[f"{prefix}_interv_{person_id}"] = str(default_values.get("interventions") or "")
	ui.session_state[f"{prefix}_mon_{person_id}"] = str(default_values.get("monitoring") or "")
	ui.session_state[f"{prefix}_esc_{person_id}"] = str(default_values.get("escalation") or "")
	ui.session_state[f"{prefix}_stat_{person_id}"] = str(default_values.get("status") or "Aktif - İzlemde")
	if compiled_facts:
		ui.session_state[f"{prefix}_facts_last_auto_{person_id}"] = compiled_facts
	ui.session_state.pop(f"{prefix}_tplm_{person_id}_rec_edit_id", None)
	ui.session_state[f"{prefix}_care_mode_{person_id}"] = "🩺 NANDA-I"


def _reset_template_builder_state(tbase: str) -> None:
	for sfx in (
		"bld_edit_id",
		"bld_title",
		"bld_cat",
		"bld_desc",
		"bld_fields",
		"new_flbl",
		"new_fopts",
	):
		ui.session_state.pop(f"{tbase}_{sfx}", None)
	ui.session_state[f"{tbase}_new_ftype"] = TEMPLATE_FIELD_TYPES[0]


def render_personal_templates_manager(
	connect_db_fn: Callable[[], sqlite3.Connection],
	person_id: int,
	*,
	prefix: str = "cp",
	default_nurse: str = "Okul Revir Sorumlusu",
	compiled_facts_fn: Callable[[int], str] | None = None,
	on_after_mutation_fn: Callable[[int], None] | None = None,
	show_active_plans: bool = True,
	mask_medical_fn: Callable[[str], str] | None = None,
	ai_bundle_fn: Callable[[int], dict[str, Any]] | None = None,
) -> None:
	"""
	Faz 3 Kişisel Şablon Yöneticisi ('⭐ Şablonlarım'):
	- Kayıtlı 'Özel Form', 'Omaha' ve 'NANDA-I' şablonlarını seçip öğrenciye uygulama veya ilgili forma aktarma
	- Dinamik alan şeması oluşturucu (Kısa Metin, Uzun Metin, Seçenek Listesi, Onay Kutusu) ile yeni şablon üretme/düzenleme/silme
	- Öğrenciye uygulanmış özel şablon kayıtlarını ek notlarla görüntüleme, düzenleme ve silme
	"""
	tbase = f"{prefix}_tplm_{person_id}"
	focus_key = f"{tbase}_focus"  # "use" veya "build"
	focus_mode = str(ui.session_state.get(focus_key) or "use")

	templates = get_care_plan_templates_db(connect_db_fn)
	tpl_by_id = {int(t["id"]): t for t in templates}
	visit_labels, visit_map = _load_recent_student_visits(connect_db_fn, person_id)

	# --- 1. ŞABLON KULLAN VE ÖĞRENCİYE UYGULA ---
	with ui.expander("📋 Şablon Kullan ve Kişiye Uygula", expanded=(focus_mode != "build")):
		if not templates:
			ui.caption("Henüz kayıtlı şablon bulunmuyor. Aşağıdaki **➕ Yeni Özel Şablon Oluştur** bölümünden kendi şablonunuzu ekleyebilirsiniz.")
		else:
			tpl_ids = [int(t["id"]) for t in templates]
			k_sel_tid = f"{tbase}_sel_tid"
			if k_sel_tid not in ui.session_state or ui.session_state[k_sel_tid] not in tpl_by_id:
				ui.session_state[k_sel_tid] = tpl_ids[0]

			def _fmt_tpl(tid: int) -> str:
				tobj = tpl_by_id.get(int(tid))
				if not tobj:
					return str(tid)
				cat_lbl = f" · {tobj['category_tag']}" if tobj.get("category_tag") else ""
				return f"[{tobj['template_type']}] {tobj['title']}{cat_lbl}"

			sel_c1, sel_c2, sel_c3 = ui.columns([3.1, 0.95, 0.85], vertical_alignment="bottom")
			with sel_c1:
				picked_tid = int(
					ui.selectbox(
						"Uygulanacak Şablonu Seçin",
						tpl_ids,
						format_func=_fmt_tpl,
						key=k_sel_tid,
					)
				)
			active_tpl = tpl_by_id.get(picked_tid, templates[0])
			with sel_c2:
				if ui.button(
					"✏️ Şablonu Düzenle",
					key=f"{tbase}_edit_tpl_btn",
					disabled=(active_tpl["template_type"] != "Özel Form"),
					help="Özel form şablonunun alanlarını aşağıdaki düzenleyiciye yükler",
					use_container_width=True,
				):
					ui.session_state[f"{tbase}_bld_edit_id"] = int(active_tpl["id"])
					ui.session_state[f"{tbase}_bld_title"] = str(active_tpl["title"])
					ui.session_state[f"{tbase}_bld_cat"] = str(active_tpl.get("category_tag") or "Genel")
					ui.session_state[f"{tbase}_bld_desc"] = str(active_tpl.get("description") or "")
					ui.session_state[f"{tbase}_bld_fields"] = [dict(f) for f in (active_tpl.get("schema_fields") or [])]
					ui.session_state[focus_key] = "build"
					ui.rerun(scope="fragment")
			with sel_c3:
				if ui.button("🗑️ Şablonu Sil", key=f"{tbase}_del_tpl_btn", use_container_width=True):
					deleted_title = active_tpl["title"]
					delete_care_plan_template(connect_db_fn, int(active_tpl["id"]))
					ui.session_state.pop(k_sel_tid, None)
					if ui.session_state.get(f"{tbase}_bld_edit_id") == int(active_tpl["id"]):
						_reset_template_builder_state(tbase)
					ui.warning(f"'{deleted_title}' şablonu silindi.")
					ui.rerun(scope="fragment")

			if active_tpl.get("description"):
				ui.caption(f"ℹ️ {active_tpl['description']}")

			t_type = str(active_tpl.get("template_type") or "Özel Form")
			if t_type == "Omaha":
				defs = dict(active_tpl.get("default_values") or {})
				p_cd = str(defs.get("problem_code") or "22").zfill(2)
				p_nm = OMAHA_PROBLEMS_BY_CODE.get(p_cd, {}).get("name", p_cd)
				s_cnt = len(defs.get("signs_selected") or []) + len(defs.get("signs_custom") or [])
				i_cnt = len(defs.get("interventions") or [])
				ui.markdown(
					f"<div style='background:var(--card-bg); border:1px solid var(--line); border-radius:8px; padding:8px 12px; font-size:13px; margin-bottom:8px;'>"
					f"<b style='color:var(--teal);'>🌐 Omaha Şablon Özeti:</b> [{html_lib.escape(p_cd)}] {html_lib.escape(p_nm)} · "
					f"{html_lib.escape(str(defs.get('scope_modifier') or 'Birey'))} / {html_lib.escape(str(defs.get('status_modifier') or 'Mevcut'))} · "
					f"{s_cnt} belirti · {i_cnt} girişim</div>",
					unsafe_allow_html=True,
				)
				if ui.button("🚀 Bu Şablonu Omaha Formuna Aktar", type="primary", use_container_width=True, key=f"{tbase}_apply_omh_tpl"):
					apply_omaha_template_to_editor_state(prefix, person_id, defs)
					ui.success(f"'{active_tpl['title']}' Omaha formuna aktarıldı; kontrol edip kaydedebilirsiniz.")
					ui.rerun(scope="fragment")

			elif t_type == "NANDA-I":
				defs = dict(active_tpl.get("default_values") or {})
				diag_preview = str(defs.get("diagnosis") or defs.get("nursing_diagnosis") or "—")[:120]
				ui.markdown(
					f"<div style='background:var(--card-bg); border:1px solid var(--line); border-radius:8px; padding:8px 12px; font-size:13px; margin-bottom:8px;'>"
					f"<b style='color:var(--teal);'>🩺 NANDA-I Şablon Özeti:</b> {html_lib.escape(diag_preview)}</div>",
					unsafe_allow_html=True,
				)
				if ui.button("🚀 Bu Şablonu NANDA-I Formuna Aktar", type="primary", use_container_width=True, key=f"{tbase}_apply_nanda_tpl"):
					c_facts = compiled_facts_fn(person_id) if callable(compiled_facts_fn) else ""
					apply_nanda_template_to_editor_state(prefix, person_id, defs, compiled_facts=c_facts)
					ui.success(f"'{active_tpl['title']}' NANDA-I formuna aktarıldı; kontrol edip kaydedebilirsiniz.")
					ui.rerun(scope="fragment")

			else:
				# Dinamik 'Özel Form' Uygulama Ekranı
				edit_rec_id: int | None = ui.session_state.get(f"{tbase}_rec_edit_id")
				if edit_rec_id is not None:
					schema_fields = list(ui.session_state.get(f"{tbase}_rec_edit_schema") or active_tpl.get("schema_fields") or [])
					eff_form_title = str(ui.session_state.get(f"{tbase}_rec_edit_title") or active_tpl["title"])
					ui.caption(f"✏️ **Düzenlenen Kayıt:** #{edit_rec_id} · {eff_form_title}")
				else:
					schema_fields = list(active_tpl.get("schema_fields") or [])
					eff_form_title = str(active_tpl["title"])

				tpl_ai_info = _resolve_ai_bundle(ai_bundle_fn, person_id, default_nurse)
				k_tai_txt = f"{tbase}_ai_freetext"
				k_tai_msg = f"{tbase}_ai_msg"
				k_tai_notes = f"{tbase}_ai_notes"
				w_prefix_active = f"{tbase}_fv_{picked_tid if edit_rec_id is None else f'edit_{edit_rec_id}'}"
				has_tpl_ai_state = bool(ui.session_state.get(k_tai_msg) or ui.session_state.get(k_tai_notes))

				with ui.expander(
					"✨ Yazıdan Şablonu AI ile Doldur & Veli/Öğretmen Notu (KVKK Korumalı)",
					expanded=has_tpl_ai_state,
				):
					if not tpl_ai_info["enabled"]:
						ui.warning(_OFFLINE_AI_WARNING_MSG)
					tpl_free_inp = ui.text_area(
						"Serbest Klinik Gözlem / Not (Şablon Alanlarına Otomatik Eşleştirilir)",
						key=k_tai_txt,
						height=66,
						placeholder="Örn: Öğrencinin soğuk hava ve toz tetikleyicisi var, kurtarıcı inhaleri revir dolabında, spacer tekniği doğrulandı...",
					)
					tb1, tb2 = ui.columns(2)
					with tb1:
						click_tpl_ai_fill = ui.button(
							"✨ Yazıdan Şablonu AI ile Doldur",
							key=f"{tbase}_ai_fill_btn",
							type="primary",
							use_container_width=True,
						)
					with tb2:
						click_tpl_ai_notes = ui.button(
							"👨‍👩‍👧 Veli / Öğretmen Bilgilendirme Notu Üret",
							key=f"{tbase}_ai_notes_btn",
							use_container_width=True,
						)

					if click_tpl_ai_fill:
						if not tpl_ai_info["enabled"]:
							ui.session_state[k_tai_msg] = ("warn", _OFFLINE_AI_WARNING_MSG)
						else:
							with ui.spinner("Gemini AI serbest metni şablon alanlarına yerleştiriyor..."):
								ok_tf, tf_data, used_tm = fill_custom_template_from_text_ai(
									api_key=tpl_ai_info["api_key"],
									model=tpl_ai_info["model"],
									template_title=eff_form_title,
									schema_fields=schema_fields,
									free_text=tpl_free_inp,
									anon_context=tpl_ai_info["anon_context"],
									sensitive_names=tpl_ai_info["sensitive_names"],
								)
							if ok_tf:
								for fld in schema_fields:
									fk = str(fld.get("key") or "")
									if fk in tf_data["field_values"]:
										ui.session_state[f"{w_prefix_active}_{fk}"] = tf_data["field_values"][fk]
								if tf_data.get("extra_notes"):
									ui.session_state[f"{tbase}_rec_extra"] = str(tf_data["extra_notes"])
								ui.session_state[k_tai_msg] = (
									"ok",
									f"✅ Şablon alanları Gemini AI ({used_tm}) ile dolduruldu. Lütfen kontrol edip **💾 Şablon Kaydını Öğrenciye Kaydet** butonuna basın.",
								)
								ui.rerun(scope="fragment")
							else:
								ui.session_state[k_tai_msg] = ("err", str(tf_data.get("error") or "Şablon AI ile doldurulamadı."))

					if click_tpl_ai_notes:
						if not tpl_ai_info["enabled"]:
							ui.session_state[k_tai_msg] = ("warn", _OFFLINE_AI_WARNING_MSG)
						else:
							summary_lines = [f"Şablon: {eff_form_title}"]
							for fld in schema_fields:
								fk = str(fld.get("key") or "")
								fl = str(fld.get("label") or fk)
								cur_v = ui.session_state.get(f"{w_prefix_active}_{fk}", "")
								if isinstance(cur_v, bool):
									cur_v = "Evet" if cur_v else "Hayır"
								summary_lines.append(f"- {fl}: {cur_v}")
							if ui.session_state.get(f"{tbase}_rec_extra"):
								summary_lines.append(f"Ek Not: {ui.session_state.get(f'{tbase}_rec_extra')}")
							elif tpl_free_inp:
								summary_lines.append(f"Gözlem Notu: {tpl_free_inp}")
							with ui.spinner("Gemini AI veli ve öğretmen bilgilendirme notlarını hazırlıyor..."):
								ok_tn, tn_data, used_tnm = generate_care_stakeholder_notes_ai(
									api_key=tpl_ai_info["api_key"],
									model=tpl_ai_info["model"],
									plan_kind=f"Özel İzlem Şablonu ({eff_form_title})",
									plan_summary_text="\n".join(summary_lines),
									anon_context=tpl_ai_info["anon_context"],
									school_name=tpl_ai_info["school_name"],
									nurse_name=tpl_ai_info["nurse_name"],
									sensitive_names=tpl_ai_info["sensitive_names"],
								)
							if ok_tn:
								tg = _personalize_stakeholder_placeholder(tn_data.get("guardian_note", ""), tpl_ai_info["display_student_name"])
								tt = _personalize_stakeholder_placeholder(tn_data.get("teacher_note", ""), tpl_ai_info["display_student_name"])
								ui.session_state[k_tai_notes] = {"guardian": tg, "teacher": tt, "model": used_tnm}
								ui.session_state[f"{tbase}_ai_g_txa"] = tg
								ui.session_state[f"{tbase}_ai_t_txa"] = tt
								ui.session_state.pop(k_tai_msg, None)
							else:
								ui.session_state[k_tai_msg] = ("err", str(tn_data.get("error") or "Bilgilendirme notu üretilemedi."))

					t_msg = ui.session_state.get(k_tai_msg)
					if isinstance(t_msg, tuple) and len(t_msg) == 2:
						tk, tbody = t_msg
						if tk == "ok":
							ui.info(tbody)
						elif tk == "warn":
							ui.warning(tbody)
						else:
							ui.error(f"Gemini AI uyarısı: {tbody}")

					t_notes = ui.session_state.get(k_tai_notes)
					if isinstance(t_notes, dict):
						tnc1, tnc2 = ui.columns(2)
						with tnc1:
							ui.text_area("📨 Veli Bilgilendirme Notu Taslağı", height=100, key=f"{tbase}_ai_g_txa")
						with tnc2:
							ui.text_area("🏫 Öğretmen Bilgilendirme Notu Taslağı", height=100, key=f"{tbase}_ai_t_txa")
						if ui.button("✖️ Taslakları Kapat", key=f"{tbase}_ai_cls_notes"):
							ui.session_state.pop(k_tai_notes, None)
							ui.session_state.pop(f"{tbase}_ai_g_txa", None)
							ui.session_state.pop(f"{tbase}_ai_t_txa", None)
							ui.rerun(scope="fragment")

					ui.render_clinical_support_notice("ai_ocr")

				collected_values: dict[str, Any] = {}
				for fld in schema_fields:
					fk = str(fld.get("key") or "")
					fl = str(fld.get("label") or fk)
					ft = str(fld.get("type") or "Kısa Metin")
					fopts = [str(o) for o in (fld.get("options") or []) if str(o).strip()]
					w_key = f"{tbase}_fv_{picked_tid if edit_rec_id is None else f'edit_{edit_rec_id}'}_{fk}"
					if ft == "Uzun Metin":
						collected_values[fk] = ui.text_area(fl, height=76, key=w_key)
					elif ft == "Seçenek Listesi":
						eff_opts = fopts if fopts else ["Belirtilmedi"]
						collected_values[fk] = ui.selectbox(fl, eff_opts, key=w_key)
					elif ft == "Onay Kutusu":
						collected_values[fk] = bool(ui.checkbox(fl, key=w_key))
					else:
						collected_values[fk] = ui.text_input(fl, key=w_key)

				k_rec_extra = f"{tbase}_rec_extra"
				k_rec_visit = f"{tbase}_rec_visit"
				k_rec_rev = f"{tbase}_rec_rev"
				k_rec_stat = f"{tbase}_rec_stat"
				if k_rec_rev not in ui.session_state or not ui.session_state[k_rec_rev]:
					ui.session_state[k_rec_rev] = default_nurse
				if k_rec_stat not in ui.session_state:
					ui.session_state[k_rec_stat] = "Aktif - İzlemde"

				extra_val = ui.text_area(
					"Ek Klinik Not / Öğrenciye Özgü Açıklama (İsteğe Bağlı)",
					height=68,
					key=k_rec_extra,
					placeholder="Şablon alanlarına ek olarak öğrenciye, veliye veya öğretmene özel takip notu...",
				)
				rc1, rc2, rc3 = ui.columns([1.6, 1.3, 1.2])
				with rc1:
					rec_visit_lbl = ui.selectbox("İlişkili Revir Başvurusu (İsteğe Bağlı)", visit_labels, key=k_rec_visit)
				with rc2:
					rec_rev_val = ui.text_input("Sorumlu Sağlık Personeli", key=k_rec_rev, placeholder=default_nurse)
				with rc3:
					rec_stat_val = ui.selectbox("Kayıt Durumu", OMAHA_PLAN_STATUS_OPTIONS, key=k_rec_stat)

				if edit_rec_id is not None:
					b_c1, b_c2 = ui.columns([3.0, 1.0])
					with b_c1:
						rec_save_clicked = ui.button("💾 Şablon Kaydını Güncelle", type="primary", use_container_width=True, key=f"{tbase}_save_rec_btn")
					with b_c2:
						if ui.button("✖️ İptal", use_container_width=True, key=f"{tbase}_cancel_rec_edit"):
							for k_cl in list(ui.session_state.keys()):
								if str(k_cl).startswith(f"{tbase}_fv_edit_"):
									ui.session_state.pop(k_cl, None)
							for sfx in ("rec_edit_id", "rec_edit_schema", "rec_edit_title", "rec_extra", "rec_visit"):
								ui.session_state.pop(f"{tbase}_{sfx}", None)
							ui.rerun(scope="fragment")
				else:
					rec_save_clicked = ui.button("💾 Şablon Kaydını Öğrenciye Kaydet", type="primary", use_container_width=True, key=f"{tbase}_save_rec_btn")

				if rec_save_clicked:
					save_custom_template_record(
						connect_db_fn,
						student_id=person_id,
						template_id=int(active_tpl["id"]) if edit_rec_id is None else ui.session_state.get(f"{tbase}_rec_edit_tpl_id"),
						visit_id=visit_map.get(rec_visit_lbl),
						template_title=eff_form_title,
						schema_snapshot=schema_fields,
						field_values=collected_values,
						extra_notes=str(extra_val or "").strip(),
						record_status=str(rec_stat_val or "Aktif - İzlemde"),
						reviewed_by=str(rec_rev_val or default_nurse).strip(),
						record_id=edit_rec_id,
					)
					if callable(on_after_mutation_fn):
						on_after_mutation_fn(person_id)
					prefix_clean = f"{tbase}_fv_{picked_tid}_" if edit_rec_id is None else f"{tbase}_fv_edit_{edit_rec_id}_"
					for k_cl in list(ui.session_state.keys()):
						if str(k_cl).startswith(prefix_clean):
							ui.session_state.pop(k_cl, None)
					for sfx in ("rec_edit_id", "rec_edit_tpl_id", "rec_edit_schema", "rec_edit_title", "rec_extra", "rec_visit"):
						ui.session_state.pop(f"{tbase}_{sfx}", None)
					ui.success("Özel şablon kaydı öğrenci dosyasına kaydedildi.")
					ui.rerun(scope="fragment")

	# --- 2. YENİ ÖZEL ŞABLON OLUŞTUR / DÜZENLE (DİNAMİK ALAN ŞEMASI) ---
	bld_edit_id: int | None = ui.session_state.get(f"{tbase}_bld_edit_id")
	bld_exp_title = (
		f"✏️ Özel Şablonu Düzenle (#{bld_edit_id})"
		if bld_edit_id is not None
		else "➕ Yeni Özel Şablon Oluştur (Kendi Başlıklarınızı Belirleyin)"
	)
	with ui.expander(bld_exp_title, expanded=(focus_mode == "build" or bld_edit_id is not None)):
		k_bt = f"{tbase}_bld_title"
		k_bc = f"{tbase}_bld_cat"
		k_bd = f"{tbase}_bld_desc"
		k_bf = f"{tbase}_bld_fields"
		if k_bf not in ui.session_state:
			ui.session_state[k_bf] = []
		if f"{tbase}_new_ftype" not in ui.session_state:
			ui.session_state[f"{tbase}_new_ftype"] = TEMPLATE_FIELD_TYPES[0]

		m1, m2 = ui.columns([2.4, 1.4])
		with m1:
			b_title = ui.text_input("Şablon Adı", key=k_bt, placeholder="Örn: Epilepsi Nöbet İzlem Formu")
		with m2:
			b_cat = ui.text_input("Kategori Etiketi", key=k_bc, placeholder="Örn: Nöroloji / Kronik İzlem")
		b_desc = ui.text_input("Kısa Açıklama (İsteğe Bağlı)", key=k_bd, placeholder="Bu şablonun kullanım amacı...")

		ui.markdown("###### 🧩 Şablon Alanları (Kısa Metin · Uzun Metin · Seçenek Listesi · Onay Kutusu)")
		fa1, fa2, fa3, fa4 = ui.columns([1.8, 1.3, 1.7, 0.8], vertical_alignment="bottom")
		with fa1:
			new_flbl = ui.text_input("Alan Başlığı", key=f"{tbase}_new_flbl", placeholder="Örn: Nöbet Süresi veya Tetikleyici")
		with fa2:
			new_ftype = ui.selectbox("Alan Türü", TEMPLATE_FIELD_TYPES, key=f"{tbase}_new_ftype")
		with fa3:
			new_fopts = ui.text_input(
				"Seçenekler (Virgülle)",
				key=f"{tbase}_new_fopts",
				placeholder="Sadece 'Seçenek Listesi' için: Hafif, Orta, Şiddetli",
				disabled=(new_ftype != "Seçenek Listesi"),
			)
		with fa4:
			if ui.button("➕ Alan Ekle", key=f"{tbase}_add_fld_btn", use_container_width=True):
				clean_lbl = re.sub(r"\s+", " ", str(new_flbl or "").strip())
				if not clean_lbl:
					ui.warning("Lütfen eklenecek alanın başlığını yazın.")
				else:
					cur_flds = list(ui.session_state.get(k_bf) or [])
					opts_parsed = (
						[o.strip() for o in re.split(r"[,;\n]+", str(new_fopts or "")) if o.strip()]
						if new_ftype == "Seçenek Listesi"
						else []
					)
					cur_flds.append({
						"label": clean_lbl,
						"type": new_ftype,
						"options": opts_parsed,
					})
					ui.session_state[k_bf] = normalize_template_schema_fields(cur_flds)
					ui.session_state[f"{tbase}_new_flbl"] = ""
					ui.session_state[f"{tbase}_new_fopts"] = ""
					ui.rerun(scope="fragment")

		cur_schema_list: list[dict[str, Any]] = list(ui.session_state.get(k_bf) or [])
		if cur_schema_list:
			for f_idx, fld in enumerate(cur_schema_list):
				fc1, fc2, fc3, fc4 = ui.columns([4.4, 0.45, 0.45, 0.5], vertical_alignment="center")
				with fc1:
					opts_info = (
						f" — <span style='color:var(--text-muted);'>[{html_lib.escape(', '.join(fld.get('options') or []))}]</span>"
						if fld.get("options")
						else ""
					)
					ui.markdown(
						f"<div style='background:var(--card-bg); border:1px solid var(--line); border-radius:8px; padding:5px 10px; font-size:13px;'>"
						f"<b>{f_idx + 1}. {html_lib.escape(str(fld.get('label') or ''))}</b> · "
						f"<span style='color:var(--teal);'>{html_lib.escape(str(fld.get('type') or 'Kısa Metin'))}</span>{opts_info}</div>",
						unsafe_allow_html=True,
					)
				with fc2:
					if ui.button("↑", key=f"{tbase}_fup_{f_idx}", disabled=(f_idx == 0), use_container_width=True):
						cur_schema_list[f_idx - 1], cur_schema_list[f_idx] = cur_schema_list[f_idx], cur_schema_list[f_idx - 1]
						ui.session_state[k_bf] = cur_schema_list
						ui.rerun(scope="fragment")
				with fc3:
					if ui.button("↓", key=f"{tbase}_fdn_{f_idx}", disabled=(f_idx == len(cur_schema_list) - 1), use_container_width=True):
						cur_schema_list[f_idx + 1], cur_schema_list[f_idx] = cur_schema_list[f_idx], cur_schema_list[f_idx + 1]
						ui.session_state[k_bf] = cur_schema_list
						ui.rerun(scope="fragment")
				with fc4:
					if ui.button("✕", key=f"{tbase}_frm_{f_idx}", use_container_width=True):
						cur_schema_list.pop(f_idx)
						ui.session_state[k_bf] = cur_schema_list
						ui.rerun(scope="fragment")
		else:
			ui.caption("Henüz alan eklenmedi. Yukarıdan alan başlığı ve türünü seçip **➕ Alan Ekle** butonuna basın.")

		sb1, sb2 = ui.columns([3.0, 1.1])
		with sb1:
			save_tpl_lbl = "💾 Şablon Değişikliklerini Güncelle" if bld_edit_id is not None else "💾 Yeni Özel Şablonu Kaydet"
			save_tpl_clicked = ui.button(save_tpl_lbl, type="primary", use_container_width=True, key=f"{tbase}_save_tpl_btn")
		with sb2:
			if ui.button("🔄 Formu Temizle", use_container_width=True, key=f"{tbase}_reset_bld_btn"):
				_reset_template_builder_state(tbase)
				ui.session_state[focus_key] = "use"
				ui.rerun(scope="fragment")

		if save_tpl_clicked:
			clean_bt = re.sub(r"\s+", " ", str(b_title or "").strip())
			norm_flds = normalize_template_schema_fields(cur_schema_list)
			if not clean_bt:
				ui.error("Lütfen şablon adını girin.")
			elif not norm_flds:
				ui.error("Lütfen şablona en az bir alan ekleyin.")
			else:
				new_tid = save_care_plan_template(
					connect_db_fn,
					title=clean_bt,
					template_type="Özel Form",
					category_tag=str(b_cat or "Genel").strip() or "Genel",
					description=str(b_desc or "").strip(),
					schema_fields=norm_flds,
					default_values={},
					created_by=default_nurse,
					template_id=bld_edit_id,
				)
				_reset_template_builder_state(tbase)
				ui.session_state[f"{tbase}_sel_tid"] = int(new_tid)
				ui.session_state[focus_key] = "use"
				ui.success(f"'{clean_bt}' şablonu kaydedildi ve kullanıma hazır.")
				ui.rerun(scope="fragment")

	# --- 3. ÖĞRENCİYE UYGULANMIŞ ÖZEL ŞABLON KAYITLARI ---
	if not show_active_plans:
		return

	records = get_student_custom_template_records(connect_db_fn, person_id)
	ui.markdown("##### 📑 Öğrenciye Uygulanmış Özel Şablon Kayıtları")
	if not records:
		ui.caption("Bu kişiye uygulanmış özel şablon kaydı bulunmuyor.")
		return

	for rec in records:
		rid = int(rec["id"])
		r_stat = str(rec.get("record_status") or "Aktif - İzlemde")
		r_title = f"📋 {str(rec.get('created_at') or '')[:10]} · {rec['template_title']} [{r_stat}]"
		with ui.expander(r_title, expanded=False):
			rh1, rh2, rh3, rh4 = ui.columns([2.7, 0.9, 0.75, 0.7], vertical_alignment="center")
			with rh1:
				safe_rstat = html_lib.escape(r_stat)
				safe_rrev = html_lib.escape(str(rec.get("reviewed_by") or "Belirtilmedi"))
				safe_rdt = html_lib.escape(str(rec.get("updated_at") or rec.get("created_at") or ""))
				r_vid = f" · Başvuru #{rec['visit_id']}" if rec.get("visit_id") else ""
				ui.markdown(
					f"<div style='display:flex; flex-wrap:wrap; gap:6px; align-items:center; font-size:12.5px;'>"
					f"<span style='background:var(--mint); color:var(--teal); border:1px solid var(--teal); padding:2px 9px; border-radius:999px; font-weight:600;'>● {safe_rstat}</span>"
					f"<span style='color:var(--text-muted);'>Tarih: {safe_rdt} · Sorumlu: <b>{safe_rrev}</b>{html_lib.escape(r_vid)}</span>"
					f"</div>",
					unsafe_allow_html=True,
				)
			with rh2:
				ui.download_button(
					"🖨️ Word (.docx)",
					data=lambda _rec=dict(rec): build_unified_care_plan_docx(
						mode="template",
						student=fetch_student_export_meta(connect_db_fn, person_id),
						plan_data=_rec,
						app_settings=fetch_app_export_settings(connect_db_fn),
					),
					file_name=_safe_docx_filename("Ozel_Sablon_Kaydi", f"Kisi_{person_id}", rid),
					mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
					key=f"{prefix}_docx_ctrec_{rid}",
					use_container_width=True,
				)
			with rh3:
				if ui.button("✏️ Düzenle", key=f"{prefix}_edit_ctrec_{rid}", use_container_width=True):
					snap_e = list(rec.get("schema_snapshot") or [])
					fvals_e = dict(rec.get("field_values") or {})
					ui.session_state[f"{tbase}_rec_edit_id"] = rid
					ui.session_state[f"{tbase}_rec_edit_tpl_id"] = rec.get("template_id")
					ui.session_state[f"{tbase}_rec_edit_schema"] = snap_e
					ui.session_state[f"{tbase}_rec_edit_title"] = str(rec.get("template_title") or "Özel Form")
					if rec.get("template_id") and int(rec["template_id"]) in tpl_by_id:
						ui.session_state[f"{tbase}_sel_tid"] = int(rec["template_id"])
					for fld in snap_e:
						fk = str(fld.get("key") or "")
						ui.session_state[f"{tbase}_fv_edit_{rid}_{fk}"] = fvals_e.get(fk, False if fld.get("type") == "Onay Kutusu" else "")
					ui.session_state[f"{tbase}_rec_extra"] = str(rec.get("extra_notes") or "")
					ui.session_state[f"{tbase}_rec_rev"] = str(rec.get("reviewed_by") or default_nurse)
					ui.session_state[f"{tbase}_rec_stat"] = r_stat
					ui.session_state[focus_key] = "use"
					ui.rerun(scope="fragment")
			with rh4:
				if ui.button("🗑️ Sil", key=f"{prefix}_del_ctrec_{rid}", use_container_width=True):
					delete_custom_template_record(connect_db_fn, rid, student_id=person_id)
					if callable(on_after_mutation_fn):
						on_after_mutation_fn(person_id)
					ui.warning("Şablon kaydı silindi.")
					ui.rerun(scope="fragment")

			with ui.container(border=True):
				f_vals = dict(rec.get("field_values") or {})
				snap = list(rec.get("schema_snapshot") or [])
				lines_md: list[str] = []
				for fld in snap:
					fk = str(fld.get("key") or "")
					fl = str(fld.get("label") or fk)
					fv = f_vals.get(fk, "—")
					if isinstance(fv, bool):
						fv = "Evet" if fv else "Hayır"
					val_txt = str(fv) if fv not in ("", None) else "—"
					if callable(mask_medical_fn):
						val_txt = mask_medical_fn(val_txt)
					lines_md.append(f"- **{fl}:** {val_txt}")
				if lines_md:
					ui.markdown("\n".join(lines_md))
				if rec.get("extra_notes"):
					ex_txt = str(rec["extra_notes"])
					if callable(mask_medical_fn):
						ex_txt = mask_medical_fn(ex_txt)
					ui.caption(f"📝 **Ek Klinik Not:** {ex_txt}")


def render_templates_preview_section(
	connect_db_fn: Callable[[], sqlite3.Connection],
	person_id: int,
	*,
	prefix: str = "cp",
	on_after_mutation_fn: Callable[[int], None] | None = None,
) -> None:
	"""Geriye dönük uyumluluk sarmalayıcısı: tam Kişisel Şablon Yöneticisi'ni çalıştırır."""
	render_personal_templates_manager(
		connect_db_fn,
		person_id,
		prefix=prefix,
		on_after_mutation_fn=on_after_mutation_fn,
	)


# ==============================================================================
# 7. BİRLEŞİK RESMİ WORD (.DOCX) BAKIM PLANI ÇIKTISI VE RAPOR TABLOLARI
# ==============================================================================

def _safe_docx_filename(prefix_tag: str, student_name: str, item_id: int | str) -> str:
	slug_stu = re.sub(r"[^a-zA-Z0-9_]+", "_", _tr_fold(student_name)).strip("_") or "ogrenci"
	slug_pre = re.sub(r"[^a-zA-Z0-9_]+", "_", str(prefix_tag or "Bakim_Plani")).strip("_")
	return f"{slug_pre}_{slug_stu}_{item_id}.docx"


def fetch_student_export_meta(
	connect_db_fn: Callable[[], sqlite3.Connection],
	student_id: int,
) -> dict[str, Any]:
	try:
		with connect_db_fn() as conn:
			row = conn.execute(
				"""SELECT s.id, s.full_name, s.student_no, s.person_type, s.sex, s.birth_date,
				          COALESCE(c.name, 'Sınıfsız') AS class_name
				   FROM students s
				   LEFT JOIN classes c ON c.id = s.class_id
				   WHERE s.id=?""",
				(int(student_id),),
			).fetchone()
		return dict(row) if row else {"id": int(student_id), "full_name": f"Kişi #{student_id}"}
	except Exception:
		return {"id": int(student_id), "full_name": f"Kişi #{student_id}"}


def fetch_app_export_settings(
	connect_db_fn: Callable[[], sqlite3.Connection],
) -> dict[str, Any]:
	cfg: dict[str, Any] = {}
	try:
		with connect_db_fn() as conn:
			if conn.execute("SELECT 1 FROM sqlite_master WHERE type='table' AND name='app_settings'").fetchone():
				for r in conn.execute("SELECT key, value FROM app_settings").fetchall():
					cfg[str(r[0])] = r[1]
	except Exception:
		pass
	return cfg


def _set_docx_cell_bg_and_padding(cell: Any, fill_hex: str, *, parse_xml_fn: Any, nsdecls_fn: Any) -> None:
	tc_pr = cell._tc.get_or_add_tcPr()
	if fill_hex:
		shd = parse_xml_fn(f'<w:shd {nsdecls_fn("w")} w:fill="{fill_hex}"/>')
		tc_pr.append(shd)
	tc_mar = parse_xml_fn(
		f'<w:tcMar {nsdecls_fn("w")}>'
		f'<w:top w:w="70" w:type="dxa"/><w:bottom w:w="70" w:type="dxa"/>'
		f'<w:left w:w="105" w:type="dxa"/><w:right w:w="105" w:type="dxa"/>'
		f'</w:tcMar>'
	)
	tc_pr.append(tc_mar)


def _set_docx_table_borders(table: Any, color_hex: str = "CBD5E1", sz: str = "4", *, parse_xml_fn: Any, nsdecls_fn: Any) -> None:
	tbl_pr = table._tbl.tblPr
	borders = parse_xml_fn(
		f'<w:tblBorders {nsdecls_fn("w")}>'
		f'<w:top w:val="single" w:sz="{sz}" w:space="0" w:color="{color_hex}"/>'
		f'<w:bottom w:val="single" w:sz="{sz}" w:space="0" w:color="{color_hex}"/>'
		f'<w:left w:val="single" w:sz="{sz}" w:space="0" w:color="{color_hex}"/>'
		f'<w:right w:val="single" w:sz="{sz}" w:space="0" w:color="{color_hex}"/>'
		f'<w:insideH w:val="single" w:sz="{sz}" w:space="0" w:color="{color_hex}"/>'
		f'<w:insideV w:val="single" w:sz="{sz}" w:space="0" w:color="{color_hex}"/>'
		f'</w:tblBorders>'
	)
	tbl_pr.append(borders)


def build_unified_care_plan_docx(
	*,
	mode: str,
	student: dict[str, Any] | sqlite3.Row | None,
	plan_data: dict[str, Any] | sqlite3.Row,
	app_settings: dict[str, Any] | None = None,
) -> bytes:
	"""
	NANDA-I ('nanda'), Omaha Sistemi ('omaha') ve Kişisel Özel Şablon ('template') kayıtları için
	kurumsal antetli, imza bloklu ve yasal karar destek dipnotlu resmi Word (.docx) belgesi üretir.
	"""
	import docx
	from docx.enum.section import WD_ORIENT
	from docx.enum.table import WD_TABLE_ALIGNMENT
	from docx.enum.text import WD_ALIGN_PARAGRAPH
	from docx.oxml import parse_xml
	from docx.oxml.ns import nsdecls
	from docx.shared import Cm, Pt, RGBColor

	cfg = dict(app_settings or {})
	stu = dict(student) if student is not None else {}
	pdata = dict(plan_data) if plan_data is not None else {}
	norm_mode = str(mode or "omaha").strip().lower()

	inst_top = str(cfg.get("institution_top_header") or "T.C. MİLLÎ EĞİTİM BAKANLIĞI").strip()
	inst_school = str(cfg.get("school_name") or "").strip()
	inst_nurse = str(pdata.get("reviewed_by") or cfg.get("nurse_name") or "Okul Revir Sorumlusu").strip()
	inst_princ = str(cfg.get("principal_name") or "Okul Müdürü").strip()

	doc = docx.Document()
	sec = doc.sections[0]
	sec.orientation = WD_ORIENT.PORTRAIT
	sec.page_width = Cm(21.0)
	sec.page_height = Cm(29.7)
	sec.top_margin = Cm(1.5)
	sec.bottom_margin = Cm(1.5)
	sec.left_margin = Cm(1.5)
	sec.right_margin = Cm(1.5)

	# 1. Kurumsal Antet Başlığı
	p_top = doc.add_paragraph()
	p_top.alignment = WD_ALIGN_PARAGRAPH.CENTER
	p_top.paragraph_format.space_before = Pt(2)
	p_top.paragraph_format.space_after = Pt(1)
	top_line = f"{inst_top} · {inst_school}" if inst_school else inst_top
	r_top = p_top.add_run(top_line)
	r_top.font.name = "Calibri"
	r_top.font.size = Pt(10)
	r_top.font.color.rgb = RGBColor(100, 116, 139)

	if norm_mode == "nanda":
		doc_title = "NANDA-I HEMŞİRELİK BAKIM VE İZLEM PLANI"
	elif norm_mode in ("template", "custom_template", "ozel"):
		tpl_t = str(pdata.get("template_title") or "ÖZEL İZLEM FORMU").replace("i", "İ").replace("ı", "I").upper()
		doc_title = f"OKUL SAĞLIĞI ÖZEL İZLEM VE BAKIM FORMU — {tpl_t}"
	else:
		doc_title = "OMAHA SİSTEMİ HEMŞİRELİK BAKIM VE BDD İZLEM PLANI"

	p_ttl = doc.add_paragraph()
	p_ttl.alignment = WD_ALIGN_PARAGRAPH.CENTER
	p_ttl.paragraph_format.space_before = Pt(2)
	p_ttl.paragraph_format.space_after = Pt(2)
	r_ttl = p_ttl.add_run(doc_title)
	r_ttl.font.name = "Calibri"
	r_ttl.font.size = Pt(13)
	r_ttl.bold = True
	r_ttl.font.color.rgb = RGBColor(15, 118, 110)

	rec_dt = str(pdata.get("created_at") or date.today().isoformat())[:16].replace("T", " ")
	p_sub = doc.add_paragraph()
	p_sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
	p_sub.paragraph_format.space_before = Pt(0)
	p_sub.paragraph_format.space_after = Pt(6)
	r_sub = p_sub.add_run(f"Belge Düzenleme Tarihi: {date.today().strftime('%d.%m.%Y')} · Kayıt Tarihi: {rec_dt}")
	r_sub.font.name = "Calibri"
	r_sub.font.size = Pt(8.8)
	r_sub.font.color.rgb = RGBColor(100, 116, 139)

	# 2. Öğrenci / Kişi Kimlik Kutusu (2x3)
	sex_raw = str(stu.get("sex") or "").upper()
	sex_lbl = "Kız" if sex_raw == "K" else ("Erkek" if sex_raw == "E" else "Belirtilmedi")
	id_tbl = doc.add_table(rows=2, cols=3)
	id_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
	_set_docx_table_borders(id_tbl, "CBD5E1", "4", parse_xml_fn=parse_xml, nsdecls_fn=nsdecls)
	id_grid = [
		[
			("Adı Soyadı", str(stu.get("full_name") or "—")),
			("Sınıf / Şube", str(stu.get("class_name") or "—")),
			("Okul No", str(stu.get("student_no") or "—")),
		],
		[
			("Kayıt Türü", str(stu.get("person_type") or "Öğrenci")),
			("Cinsiyet", sex_lbl),
			("Doğum Tarihi", str(stu.get("birth_date") or "—")),
		],
	]
	for ri, r_items in enumerate(id_grid):
		for ci, (k_lbl, v_val) in enumerate(r_items):
			c = id_tbl.cell(ri, ci)
			_set_docx_cell_bg_and_padding(c, "F8FAFC", parse_xml_fn=parse_xml, nsdecls_fn=nsdecls)
			cp = c.paragraphs[0]
			cp.paragraph_format.space_after = Pt(0)
			rk = cp.add_run(f"{k_lbl}: ")
			rk.font.name = "Calibri"
			rk.font.size = Pt(9)
			rk.font.color.rgb = RGBColor(100, 116, 139)
			rv = cp.add_run(v_val)
			rv.font.name = "Calibri"
			rv.font.size = Pt(9)
			rv.bold = True
			rv.font.color.rgb = RGBColor(15, 23, 42)

	def _add_sec_heading(title_txt: str) -> None:
		ph = doc.add_paragraph()
		ph.paragraph_format.space_before = Pt(9)
		ph.paragraph_format.space_after = Pt(3)
		rh = ph.add_run(title_txt)
		rh.font.name = "Calibri"
		rh.font.size = Pt(10.5)
		rh.bold = True
		rh.font.color.rgb = RGBColor(15, 118, 110)

	def _add_kv_table(rows_kv: list[tuple[str, str]]) -> None:
		tbl = doc.add_table(rows=len(rows_kv), cols=2)
		tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
		_set_docx_table_borders(tbl, "CBD5E1", "4", parse_xml_fn=parse_xml, nsdecls_fn=nsdecls)
		for idx_r, (k_txt, v_txt) in enumerate(rows_kv):
			c0, c1 = tbl.cell(idx_r, 0), tbl.cell(idx_r, 1)
			c0.width = Cm(5.2)
			c1.width = Cm(12.8)
			_set_docx_cell_bg_and_padding(c0, "F0FDFA", parse_xml_fn=parse_xml, nsdecls_fn=nsdecls)
			_set_docx_cell_bg_and_padding(c1, "FFFFFF", parse_xml_fn=parse_xml, nsdecls_fn=nsdecls)
			p0, p1 = c0.paragraphs[0], c1.paragraphs[0]
			p0.paragraph_format.space_after = Pt(0)
			p1.paragraph_format.space_after = Pt(0)
			r0 = p0.add_run(str(k_txt))
			r0.font.name = "Calibri"
			r0.font.size = Pt(9.2)
			r0.bold = True
			r0.font.color.rgb = RGBColor(15, 118, 110)
			r1 = p1.add_run(str(v_txt or "—"))
			r1.font.name = "Calibri"
			r1.font.size = Pt(9.2)
			r1.font.color.rgb = RGBColor(30, 41, 59)

	# 3. Moda Özgü Klinik Gövde
	if norm_mode == "nanda":
		_add_sec_heading("1. NANDA-I Hemşirelik Bakım Planı Detayları")
		_add_kv_table([
			("Hemşirelik Tanısı (NANDA-I)", str(pdata.get("nursing_diagnosis") or pdata.get("diagnosis") or "—")),
			("Gözlenen Olgular ve Bulgular", str(pdata.get("observed_facts") or "—")),
			("Bakım Hedefleri (NOC)", str(pdata.get("goals") or "—")),
			("Hemşirelik Girişimleri (NIC)", str(pdata.get("interventions") or "—")),
			("İzlem ve Değerlendirme Sıklığı", str(pdata.get("monitoring") or "—")),
			("Yönlendirme / Acil Sevk Kriteri", str(pdata.get("escalation") or "—")),
			("Plan Durumu ve Sorumlu", f"{pdata.get('status') or 'Aktif - İzlemde'} · {inst_nurse}"),
		])

	elif norm_mode in ("template", "custom_template", "ozel"):
		_add_sec_heading(f"1. Şablon Alanları ve Klinik Kayıt ({pdata.get('template_title') or 'Özel Form'})")
		snap_list = list(pdata.get("schema_snapshot") or [])
		if not snap_list and pdata.get("schema_snapshot_json"):
			try:
				snap_list = json.loads(str(pdata["schema_snapshot_json"]))
			except Exception:
				snap_list = []
		fv_map = dict(pdata.get("field_values") or {})
		if not fv_map and pdata.get("field_values_json"):
			try:
				fv_map = json.loads(str(pdata["field_values_json"]))
			except Exception:
				fv_map = {}

		kv_items: list[tuple[str, str]] = []
		for fld in snap_list:
			fk = str(fld.get("key") or "")
			fl = str(fld.get("label") or fk)
			raw_v = fv_map.get(fk, "")
			if isinstance(raw_v, bool):
				disp_v = "Evet ✔" if raw_v else "Hayır ✖"
			else:
				disp_v = str(raw_v).strip() or "—"
			kv_items.append((fl, disp_v))
		if pdata.get("extra_notes"):
			kv_items.append(("Ek Klinik Not / Açıklama", str(pdata["extra_notes"])))
		kv_items.append(("Kayıt Durumu ve Sorumlu", f"{pdata.get('record_status') or 'Aktif - İzlemde'} · {inst_nurse}"))
		_add_kv_table(kv_items)

	else:
		# Omaha Sistemi Resmi 3 Bölümlü Tablo (Problem + 4 Kategorili Girişim Matrisi + BDD 1-5 Tablosu)
		_add_sec_heading("1. Omaha Problem Sınıflama ve Belirti / Bulgular")
		std_signs = list(pdata.get("signs_selected") or [])
		cus_signs = list(pdata.get("signs_custom") or [])
		signs_lines = [f"• {s}" for s in std_signs] + [f"• [Harici Bulgu] {s}" for s in cus_signs]
		bdd_summary = str(pdata.get("bdd_badge") or format_bdd_progress_badge(list(pdata.get("evaluations") or [])))
		_add_kv_table([
			("Omaha Alanı", f"{pdata.get('domain_code') or '—'} · {pdata.get('domain_name') or '—'}"),
			("Omaha Problemi", f"[{pdata.get('problem_code') or '—'}] {pdata.get('problem_name') or '—'}"),
			("Düzenleyiciler (Düzey / Durum)", f"{pdata.get('scope_modifier') or 'Birey'} · {pdata.get('status_modifier') or 'Mevcut'}"),
			("Gözlenen Belirti ve Bulgular", "\n".join(signs_lines) if signs_lines else "Belirti işaretlenmedi (Potansiyel / Sağlığı Geliştirme)"),
			("Klinik İzlem Özeti", str(pdata.get("clinical_summary") or "—")),
			("BDD Gelişim Özeti ve Plan Durumu", f"{bdd_summary} · {pdata.get('plan_status') or 'Aktif - İzlemde'}"),
		])

		_add_sec_heading("2. Omaha Girişim Şeması (4 Kategori Matrisi)")
		ints_data = list(pdata.get("interventions") or [])
		if not ints_data:
			_add_kv_table([("Planlanan Girişimler", "Henüz girişim satırı eklenmemiştir.")])
		else:
			it_tbl = doc.add_table(rows=len(ints_data) + 1, cols=3)
			it_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
			_set_docx_table_borders(it_tbl, "CBD5E1", "4", parse_xml_fn=parse_xml, nsdecls_fn=nsdecls)
			headers_it = ("Girişim Kategorisi", "Odak / Hedef (01–76)", "Okul İçi Uygulama Detayı")
			for hi, htxt in enumerate(headers_it):
				hc = it_tbl.cell(0, hi)
				_set_docx_cell_bg_and_padding(hc, "0F766E", parse_xml_fn=parse_xml, nsdecls_fn=nsdecls)
				hp_p = hc.paragraphs[0]
				hp_p.paragraph_format.space_after = Pt(0)
				hr = hp_p.add_run(htxt)
				hr.font.name = "Calibri"
				hr.font.size = Pt(9)
				hr.bold = True
				hr.font.color.rgb = RGBColor(255, 255, 255)
			for r_idx, it_row in enumerate(ints_data, start=1):
				bg_r = "FFFFFF" if r_idx % 2 == 1 else "F8FAFC"
				tag_c = " (Harici)" if it_row.get("is_custom") else ""
				t_disp = f"[{it_row.get('target_code') or '76'}] {it_row.get('target_name') or '—'}{tag_c}"
				vals_it = (
					str(it_row.get("category") or "—"),
					t_disp,
					str(it_row.get("custom_detail") or "Standart protokol uygulaması"),
				)
				for c_idx, v_str in enumerate(vals_it):
					cc = it_tbl.cell(r_idx, c_idx)
					_set_docx_cell_bg_and_padding(cc, bg_r, parse_xml_fn=parse_xml, nsdecls_fn=nsdecls)
					cp_i = cc.paragraphs[0]
					cp_i.paragraph_format.space_after = Pt(0)
					cr = cp_i.add_run(v_str)
					cr.font.name = "Calibri"
					cr.font.size = Pt(8.8)
					cr.font.color.rgb = RGBColor(30, 41, 59)

		_add_sec_heading("3. Problem Sonuç Değerlendirme Ölçeği — BDD (1–5 Likert)")
		evals_data = list(pdata.get("evaluations") or [])
		if not evals_data:
			_add_kv_table([("BDD Değerlendirme Kaydı", "Henüz BDD puanlaması girilmemiştir.")])
		else:
			ev_tbl = doc.add_table(rows=len(evals_data) + 1, cols=6)
			ev_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
			_set_docx_table_borders(ev_tbl, "CBD5E1", "4", parse_xml_fn=parse_xml, nsdecls_fn=nsdecls)
			headers_ev = ("Aşama", "Tarih", "Bilgi (1–5)", "Davranış (1–5)", "Durum (1–5)", "İzlem Notu / Değerlendiren")
			for hi, htxt in enumerate(headers_ev):
				hc = ev_tbl.cell(0, hi)
				_set_docx_cell_bg_and_padding(hc, "0F766E", parse_xml_fn=parse_xml, nsdecls_fn=nsdecls)
				hp_p = hc.paragraphs[0]
				hp_p.paragraph_format.space_after = Pt(0)
				hr = hp_p.add_run(htxt)
				hr.font.name = "Calibri"
				hr.font.size = Pt(8.8)
				hr.bold = True
				hr.font.color.rgb = RGBColor(255, 255, 255)
			for r_idx, ev_row in enumerate(evals_data, start=1):
				bg_r = "FFFFFF" if r_idx % 2 == 1 else "F8FAFC"
				ks = clamp_bdd_score(ev_row.get("knowledge_score", 3))
				bs = clamp_bdd_score(ev_row.get("behavior_score", 3))
				ss = clamp_bdd_score(ev_row.get("status_score", 3))
				note_ev = str(ev_row.get("eval_note") or "").strip()
				by_ev = str(ev_row.get("evaluated_by") or "").strip()
				note_by = " · ".join(x for x in (note_ev, by_ev) if x) or "—"
				vals_ev = (
					str(ev_row.get("eval_stage") or "Giriş"),
					str(ev_row.get("eval_date") or "")[:16].replace("T", " "),
					OMAHA_BDD_RUBRIC["knowledge"].get(ks, str(ks)),
					OMAHA_BDD_RUBRIC["behavior"].get(bs, str(bs)),
					OMAHA_BDD_RUBRIC["status"].get(ss, str(ss)),
					note_by,
				)
				for c_idx, v_str in enumerate(vals_ev):
					cc = ev_tbl.cell(r_idx, c_idx)
					_set_docx_cell_bg_and_padding(cc, bg_r, parse_xml_fn=parse_xml, nsdecls_fn=nsdecls)
					cp_e = cc.paragraphs[0]
					cp_e.paragraph_format.space_after = Pt(0)
					cr = cp_e.add_run(v_str)
					cr.font.name = "Calibri"
					cr.font.size = Pt(8.5)
					cr.font.color.rgb = RGBColor(30, 41, 59)

	# 4. Resmi İmza Bloğu
	p_sp = doc.add_paragraph()
	p_sp.paragraph_format.space_after = Pt(8)
	sig_tbl = doc.add_table(rows=1, cols=3)
	sig_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
	sig_cols = (
		f"{inst_nurse}\nOkul Revir Sorumlusu\n\n(İmza / Kaşe)",
		"Veli Bilgilendirme Onayı\n\n\n(Tarih / İmza)",
		f"{inst_princ}\nOkul Müdürü\n\n(Mühür / İmza)",
	)
	for s_idx, s_txt in enumerate(sig_cols):
		sc = sig_tbl.cell(0, s_idx)
		_set_docx_cell_bg_and_padding(sc, "", parse_xml_fn=parse_xml, nsdecls_fn=nsdecls)
		sp = sc.paragraphs[0]
		sp.alignment = WD_ALIGN_PARAGRAPH.CENTER
		sr = sp.add_run(s_txt)
		sr.font.name = "Calibri"
		sr.font.size = Pt(9)
		sr.font.color.rgb = RGBColor(30, 41, 59)

	# 5. Zorunlu Yasal ve Mesleki Karar Destek Dipnotu (report_footer)
	p_ft = doc.add_paragraph()
	p_ft.alignment = WD_ALIGN_PARAGRAPH.CENTER
	p_ft.paragraph_format.space_before = Pt(8)
	p_ft.paragraph_format.space_after = Pt(2)
	r_ft = p_ft.add_run(ui.CLINICAL_SUPPORT_NOTICES.get("report_footer", ""))
	r_ft.font.name = "Calibri"
	r_ft.font.size = Pt(7.5)
	r_ft.font.color.rgb = RGBColor(148, 163, 184)

	buf = io.BytesIO()
	doc.save(buf)
	return buf.getvalue()


def build_student_omaha_plans_summary_df(
	connect_db_fn: Callable[[], sqlite3.Connection],
	student_id: int,
) -> pd.DataFrame:
	"""Kapsamlı öğrenci sağlık raporuna eklenecek Omaha bakım planları özet tablosunu üretir."""
	plans = get_student_omaha_plans(connect_db_fn, student_id)
	cols = ["Tarih", "Omaha_Problemi", "Düzenleyici", "Belirtiler", "Girişimler_4_Kategori", "BDD_Gelişimi", "Durum", "Sorumlu"]
	if not plans:
		return pd.DataFrame(columns=cols)
	rows: list[dict[str, str]] = []
	for pl in plans:
		signs_all = list(pl.get("signs_selected") or []) + [f"(Harici) {s}" for s in (pl.get("signs_custom") or [])]
		ints_all = [
			f"{it.get('category')}: [{it.get('target_code')}] {it.get('target_name')}"
			+ (f" ({it['custom_detail']})" if it.get("custom_detail") else "")
			for it in (pl.get("interventions") or [])
		]
		rows.append({
			"Tarih": str(pl.get("created_at") or "")[:16].replace("T", " "),
			"Omaha_Problemi": f"[{pl['problem_code']}] {pl['problem_name']} ({pl['domain_name']})",
			"Düzenleyici": f"{pl.get('scope_modifier') or 'Birey'} · {pl.get('status_modifier') or 'Mevcut'}",
			"Belirtiler": "; ".join(signs_all) or "—",
			"Girişimler_4_Kategori": "; ".join(ints_all) or "—",
			"BDD_Gelişimi": str(pl.get("bdd_badge") or "—"),
			"Durum": str(pl.get("plan_status") or "Aktif - İzlemde"),
			"Sorumlu": str(pl.get("reviewed_by") or "—"),
		})
	return pd.DataFrame(rows, columns=cols)


def build_student_custom_templates_summary_df(
	connect_db_fn: Callable[[], sqlite3.Connection],
	student_id: int,
) -> pd.DataFrame:
	"""Kapsamlı öğrenci sağlık raporuna eklenecek özel şablon kayıtları özet tablosunu üretir."""
	recs = get_student_custom_template_records(connect_db_fn, student_id)
	cols = ["Tarih", "Şablon_Adı", "Form_Alanları", "Ek_Not", "Durum", "Sorumlu"]
	if not recs:
		return pd.DataFrame(columns=cols)
	rows: list[dict[str, str]] = []
	for rec in recs:
		fv = dict(rec.get("field_values") or {})
		snap = list(rec.get("schema_snapshot") or [])
		kv_bits: list[str] = []
		for fld in snap:
			fk = str(fld.get("key") or "")
			fl = str(fld.get("label") or fk)
			val = fv.get(fk, "")
			if isinstance(val, bool):
				val = "Evet" if val else "Hayır"
			if val not in ("", None):
				kv_bits.append(f"{fl}: {val}")
		rows.append({
			"Tarih": str(rec.get("created_at") or "")[:16].replace("T", " "),
			"Şablon_Adı": str(rec.get("template_title") or "Özel Form"),
			"Form_Alanları": " | ".join(kv_bits) or "—",
			"Ek_Not": str(rec.get("extra_notes") or "—"),
			"Durum": str(rec.get("record_status") or "Aktif - İzlemde"),
			"Sorumlu": str(rec.get("reviewed_by") or "—"),
		})
	return pd.DataFrame(rows, columns=cols)


