"""
Okul Revir Defteri — Türkçe Omaha Sistemi, Özel Şablon Yöneticisi ve Veri Katmanı (omaha_care.py)

Lisans Notu:
Omaha Sistemi (The Omaha System, 2005 revizyonu) terminolojisi kamu malıdır (public domain).
Bu modüldeki tüm Türkçe veri yapıları, veritabanı şeması, CRUD işlemleri ve klinik öneri
kuralları hiçbir üçüncü parti AGPL/GPL kod tabanından kopyalanmadan sıfırdan geliştirilmiştir.
"""
from __future__ import annotations

import json
import re
import sqlite3
from datetime import datetime
from typing import Any, Callable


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
