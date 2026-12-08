# -*- coding: utf-8 -*-
"""Faz 3 bakım planı şablon arındırması, yemekhane KDV/iskonto hesabı ve dönem kilidi testleri."""
from __future__ import annotations

import sys
import unittest
from pathlib import Path

PROJECT_ROOT = Path(__file__).resolve().parent.parent
if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))

import cafeteria as caf
import persantil as app
import revir_ui as ui
from tests.db_test_helper import isolated_real_db


class TestPhase3LogicAndPeriodLocks(unittest.TestCase):
    def setUp(self) -> None:
        self.ctx = isolated_real_db()
        self.tmp_p, self.db_p, self.connect = self.ctx.__enter__()
        ui.reset_session()

    def tearDown(self) -> None:
        ui.reset_session()
        self.ctx.__exit__(None, None, None)

    def test_nanda_template_sanitizes_personal_facts_and_autorefreshes_unmodified_facts(self) -> None:
        with self.connect() as conn:
            conn.execute("INSERT OR IGNORE INTO classes(name) VALUES ('4-A')")
            cid = conn.execute("SELECT id FROM classes WHERE name='4-A'").fetchone()["id"]
            sid = int(
                conn.execute(
                    "INSERT INTO students(class_id, person_type, student_no, full_name, sex, birth_date) VALUES (?, 'Öğrenci', '404', 'Klinik Olgu Öğrencisi', 'K', '2016-05-10')",
                    (cid,),
                ).lastrowid
            )

        # 1. İlk açılışta sağlık profili boşken NANDA-I editörü varsayılan metni yazar
        ui.run_action_headless(lambda: app.render_nanda_care_plan_editor(sid, prefix="cp"))
        self.assertIn("Henüz doğrulanmış sağlık profili", ui.session_state[f"cp_facts_{sid}"])

        # 2. Aynı oturumda sağlık profiline alerji eklendiğinde k_facts otomatik güncellenmeli
        with self.connect() as conn:
            conn.execute(
                "INSERT INTO health_profiles(student_id, allergies, chronic_conditions, updated_at) VALUES (?, 'Yer fıstığı anafilaksisi', 'Bronşiyal Astım', '2026-11-01T10:00')",
                (sid,),
            )
        app.clear_all_data_caches()
        ui.run_action_headless(lambda: app.render_nanda_care_plan_editor(sid, prefix="cp"))
        self.assertIn("Yer fıstığı anafilaksisi", ui.session_state[f"cp_facts_{sid}"])

        # 3. Şablon olarak kaydedilirken kişisel alerji/boy-kilo satırları arındırılmalı, genel protokol korunmalı
        compiled = app.compile_person_clinical_facts(sid)
        mixed_facts = f"{compiled}\n\n[Klinik Protokol Olgusu]: Egzersiz sonrası hışıltı ve öksürük takibi yapılmalıdır."
        cleaned = app.sanitize_nanda_facts_for_template(mixed_facts, compiled)
        self.assertEqual(cleaned, "Egzersiz sonrası hışıltı ve öksürük takibi yapılmalıdır.")
        self.assertNotIn("Yer fıstığı", cleaned)

        # Protokol etiketi olmasa bile kişisel satırlar temizlenmeli
        cleaned_raw = app.sanitize_nanda_facts_for_template(
            compiled + "\nOkul ortamında tetikleyici toz maruziyeti gözlemlenebilir.",
            compiled,
        )
        self.assertEqual(cleaned_raw, "Okul ortamında tetikleyici toz maruziyeti gözlemlenebilir.")
        self.assertNotIn("Yer fıstığı", cleaned_raw)

    def test_care_plan_hub_clears_stale_edit_locks_on_student_or_tab_switch(self) -> None:
        with self.connect() as conn:
            conn.execute("INSERT OR IGNORE INTO classes(name) VALUES ('5-B')")
            cid = conn.execute("SELECT id FROM classes WHERE name='5-B'").fetchone()["id"]
            s1 = int(conn.execute("INSERT INTO students(class_id, person_type, full_name) VALUES (?, 'Öğrenci', 'Öğrenci Bir')", (cid,)).lastrowid)
            s2 = int(conn.execute("INSERT INTO students(class_id, person_type, full_name) VALUES (?, 'Öğrenci', 'Öğrenci İki')", (cid,)).lastrowid)

        ui.session_state[f"cp_care_mode_{s1}"] = "🌐 Omaha Sistemi"
        ui.session_state[f"cp_omh_{s1}_edit_id"] = 42
        ui.run_action_headless(lambda: app.render_care_plan_mode_hub(s1, prefix="cp"))
        self.assertEqual(ui.session_state.get(f"cp_omh_{s1}_edit_id"), 42)

        # Başka bir sekmeye geçildiğinde terk edilen sekmedeki edit kilidi temizlenmeli
        ui.session_state[f"cp_care_mode_{s1}"] = "🩺 NANDA-I"
        ui.run_action_headless(lambda: app.render_care_plan_mode_hub(s1, prefix="cp"))
        self.assertIsNone(ui.session_state.get(f"cp_omh_{s1}_edit_id"))

        # Başka öğrenciye geçildiğinde önceki öğrencinin şablon düzenleme kilidi temizlenmeli
        ui.session_state[f"cp_tplm_{s1}_rec_edit_id"] = 99
        ui.run_action_headless(lambda: app.render_care_plan_mode_hub(s2, prefix="cp"))
        self.assertIsNone(ui.session_state.get(f"cp_tplm_{s1}_rec_edit_id"))

    def test_invoice_kdv_discount_recalculation_and_cash_independence(self) -> None:
        # 1. KDV'li fatura oluştur; kasa defterine dokunmamalı (faturalar kasadan düşmez)
        caf.record_cash_transaction(
            self.connect,
            tx_date="2026-11-03",
            tx_type="IN_PAYMENT",
            amount=3000.0,
            for_person_name="Aidat Öğrencisi",
            delivered_by_name="Veli",
        )
        cash_before = caf.get_cash_summary_and_diner_balances(self.connect, "2026-11")["vault_balance"]
        self.assertAlmostEqual(cash_before, 3000.0, places=2)

        pid = caf.upsert_purchase_invoice(
            self.connect,
            invoice_date="2026-11-05",
            invoice_no="FTR-KDV-1",
            supplier_name="Gıda Toptan",
            payment_status="Ödendi",
            discount_amount=50.0,
            items=[
                {
                    "item_name": "Ayçiçek Yağı",
                    "quantity": 10.0,
                    "unit_type": "litre",
                    "unit_price": 100.0,
                    "vat_rate": 10.0,
                    "discount_pct": 10.0,
                }
            ],
        )
        # 10 * 100 = 1000 -> %10 satır iskontosu = 900 -> %10 KDV = 90 -> 990 - 50 fatura iskontosu = 940.0
        loaded = caf.get_purchase_by_id(self.connect, pid)
        self.assertIsNotNone(loaded)
        self.assertAlmostEqual(loaded["subtotal_amount"], 900.0, places=2)
        self.assertAlmostEqual(loaded["vat_amount"], 90.0, places=2)
        self.assertAlmostEqual(loaded["total_amount"], 940.0, places=2)

        # Kasa bakiyesi değişmemiş olmalı!
        cash_after = caf.get_cash_summary_and_diner_balances(self.connect, "2026-11")["vault_balance"]
        self.assertAlmostEqual(cash_after, 3000.0, places=2)

        # 2. Mevcut satır sözlüğünde eski line_total (990.0) dururken miktar 20'ye çıkarıldığında eski line_total hesabı ezmemeli!
        edited_items = [dict(it) for it in loaded["items"]]
        edited_items[0]["quantity"] = 20.0
        edited_items[0]["discount_pct"] = 0.0
        caf.upsert_purchase_invoice(
            self.connect,
            purchase_id=pid,
            invoice_date="2026-11-05",
            invoice_no="FTR-KDV-1",
            supplier_name="Gıda Toptan",
            discount_amount=0.0,
            items=edited_items,
        )
        reloaded = caf.get_purchase_by_id(self.connect, pid)
        # 20 * 100 * 1.10 = 2200.0
        self.assertAlmostEqual(reloaded["items"][0]["line_total"], 2200.0, places=2)
        self.assertAlmostEqual(reloaded["total_amount"], 2200.0, places=2)

    def test_manager_period_lock_blocks_and_unlocks_mutations(self) -> None:
        ym = "2026-10"
        pid = caf.upsert_purchase_invoice(
            self.connect,
            invoice_date="2026-10-10",
            supplier_name="Kasap",
            items=[{"item_name": "Kuşbaşı Et", "quantity": 5.0, "unit_type": "kg", "unit_price": 500.0}],
        )
        tx_id = caf.record_cash_transaction(
            self.connect,
            tx_date="2026-10-11",
            tx_type="IN_PAYMENT",
            amount=1200.0,
            for_person_name="Öğrenci",
        )

        # Dönemi kilitle
        caf.set_cafeteria_period_lock(self.connect, ym, True, locked_by="Okul Müdürü")
        self.assertTrue(caf.is_cafeteria_period_locked(self.connect, ym))

        with self.assertRaises(ValueError):
            caf.upsert_purchase_invoice(
                self.connect,
                invoice_date="2026-10-15",
                items=[{"item_name": "Ekmek", "quantity": 10.0, "unit_type": "adet", "unit_price": 10.0}],
            )
        with self.assertRaises(ValueError):
            caf.delete_purchase_by_id(self.connect, pid)
        with self.assertRaises(ValueError):
            caf.record_cash_transaction(
                self.connect,
                tx_date="2026-10-16",
                tx_type="IN_PAYMENT",
                amount=500.0,
            )
        with self.assertRaises(ValueError):
            caf.delete_cash_transaction(self.connect, tx_id)
        with self.assertRaises(ValueError):
            caf.generate_or_refresh_monthly_fees(self.connect, ym, student_meal_price=80.0)

        # Dönem kilidini aç -> işlemler tekrar yapılabilmeli
        caf.set_cafeteria_period_lock(self.connect, ym, False, locked_by="Okul Müdürü")
        self.assertFalse(caf.is_cafeteria_period_locked(self.connect, ym))
        caf.delete_purchase_by_id(self.connect, pid)
        self.assertIsNone(caf.get_purchase_by_id(self.connect, pid))

    def test_year_boundary_iso_week_grouping(self) -> None:
        days = [
            {"date_iso": "2025-12-26", "weekday": 4, "iso_week": 52, "is_workday": True},
            {"date_iso": "2026-12-28", "weekday": 0, "iso_week": 53, "is_workday": True},
            {"date_iso": "2026-12-21", "weekday": 0, "iso_week": 52, "is_workday": True},
        ]
        # Farklı yıllardaki 52. haftalar birbirine karışmamalı
        ordered = [days[0], days[2]]
        grouped = caf._group_month_days_by_week(ordered)
        self.assertEqual(len(grouped), 2)
        grid_rows = caf._build_weekly_grid_rows(ordered, include_weekends=False)
        self.assertEqual(len(grid_rows), 2)


if __name__ == "__main__":
    unittest.main()
