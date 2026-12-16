# -*- coding: utf-8 -*-
"""Faz 1 kritik çalışma zamanı hataları ve veri bütünlüğü doğrulama testleri."""
from __future__ import annotations

import contextlib
import io
import json
import math
import shutil
import sqlite3
import sys
import tempfile
import unittest
import zipfile
from pathlib import Path
from unittest import mock

PROJECT_ROOT = Path(__file__).resolve().parent.parent
if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))

import insulin_diabetes as idm
import medication_prospectus as mprosp
import omaha_care as ocare
import persantil as app
import revir_ui as ui
import school_calendar as scal
import school_dormitory as sdorm
from tests.db_test_helper import isolated_real_db


class TestPhase1Integrity(unittest.TestCase):
    def setUp(self) -> None:
        self.ctx = isolated_real_db()
        self.tmp_p, self.db_p, self.connect = self.ctx.__enter__()
        ui.reset_session()

    def tearDown(self) -> None:
        ui.reset_session()
        self.ctx.__exit__(None, None, None)

    def test_ui_toast_survives_immediate_rerun(self) -> None:
        state = {"clicked": False}

        def _sample_app() -> None:
            if not state["clicked"]:
                state["clicked"] = True
                ui.toast("Besin kütüphanesinden eklendi.", icon="✅")
                ui.rerun()
            ui.markdown("Hazır")

        res = ui.run_action_headless(_sample_app)
        self.assertIsInstance(res.get("toasts"), list)
        self.assertEqual(len(res["toasts"]), 1)
        self.assertIn("Besin kütüphanesinden eklendi.", res["toasts"][0]["text"])
        self.assertTrue(res["toasts"][0]["text"].startswith("✅"))

    def test_lms_value_at_z_and_ceiling_bounds(self) -> None:
        val_zero = app.get_lms_value_at_z(0.0, 18.0, 0.12, 2.0)
        val_tiny = app.get_lms_value_at_z(1e-12, 18.0, 0.12, 2.0)
        self.assertTrue(isinstance(val_zero, float) and math.isfinite(val_zero) and val_zero > 0)
        self.assertLess(abs(val_zero - val_tiny), 1e-4)

        # 1 + l*s*z <= 0 olduğunda complex veya ZeroDivisionError fırlatmamalı
        val_extreme = app.get_lms_value_at_z(-2.5, 17.5, 0.18, 4.0)
        self.assertIsInstance(val_extreme, float)
        self.assertNotIsInstance(val_extreme, complex)
        self.assertTrue(math.isfinite(val_extreme) and val_extreme > 0)
        self.assertIsInstance(round(val_extreme, 2), float)

        # WHO yaş tavanı dışında boy/VKİ None dönmeli, baş çevresi 60 ay tavan kuralını korumalı
        self.assertIsNone(app.get_lms_row("height", "E", -1))
        self.assertIsNone(app.get_lms_row("height", "E", 229))
        self.assertIsNotNone(app.get_lms_row("head_circ", "K", 72))

    def test_tabip_sync_closes_corrupt_sqlite_handle(self) -> None:
        buf = io.BytesIO()
        with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
            zf.writestr("broken.db", b"NOT_A_VALID_SQLITE_BINARY_PAYLOAD")
        fake_zip = buf.getvalue()

        class _FakeResp(io.BytesIO):
            def __enter__(self):
                return self

            def __exit__(self, *args):
                self.close()

        with tempfile.TemporaryDirectory() as tdir:
            tpath = Path(tdir)
            with mock.patch("urllib.request.urlopen", return_value=_FakeResp(fake_zip)):
                ok, _msg, cnt = mprosp.sync_tabip_catalog_from_github(target_dir=tpath, timeout=3)
            self.assertFalse(ok)
            self.assertEqual(cnt, 0)
            self.assertEqual(list(tpath.rglob("_tabip_sync_tmp.db")), [])

    def test_transfer_students_never_overwrites_existing_student_with_same_id(self) -> None:
        with self.connect() as conn:
            conn.execute("INSERT OR IGNORE INTO classes(name) VALUES ('5-A')")
            cid_5a = conn.execute("SELECT id FROM classes WHERE name='5-A'").fetchone()["id"]
            cur = conn.execute(
                "INSERT INTO students(class_id, person_type, student_no, full_name, sex, birth_date) VALUES (?, 'Öğrenci', '101', 'Mevcut Öğrenci', 'K', '2015-04-10')",
                (cid_5a,),
            )
            existing_sid = int(cur.lastrowid)
            conn.execute(
                "INSERT INTO visits(student_id, visit_date, visit_time, complaint) VALUES (?, '2026-10-12', '10:30', 'Baş ağrısı')",
                (existing_sid,),
            )

        src_rel = "egitim_yillari/2025_2026_kaynak"
        src_dir = self.tmp_p / src_rel
        (src_dir / "kisi_verileri").mkdir(parents=True, exist_ok=True)
        src_db = src_dir / "revir_defteri.db"

        with app.connect_master_db() as mconn:
            app._ensure_master_academic_years_table(mconn)
            y_cur = mconn.execute(
                "INSERT INTO academic_years(name, start_date, end_date, folder_name, is_active) VALUES ('2025-2026', '2025-09-01', '2026-06-20', ?, 0)",
                (src_rel,),
            )
            src_year_id = int(y_cur.lastrowid)

        shutil.copy2(self.db_p, src_db)
        with contextlib.closing(sqlite3.connect(src_db)) as sconn:
            with sconn:
                sconn.execute("DELETE FROM visits")
                sconn.execute("DELETE FROM students")
                sconn.execute("INSERT OR IGNORE INTO classes(name) VALUES ('6-B')")
                scid = sconn.execute("SELECT id FROM classes WHERE name='6-B'").fetchone()[0]
                sconn.execute(
                    """INSERT INTO students(id, class_id, person_type, student_no, full_name, sex, birth_date, has_disability)
                       VALUES (?, ?, 'Öğrenci', '999', 'Aktarılan Farklı Öğrenci', 'E', '2014-02-20', 1)""",
                    (existing_sid, scid),
                )
                sconn.execute(
                    "INSERT INTO health_profiles(student_id, allergies, updated_at) VALUES (?, 'Arı sokması', '2026-05-01T10:00')",
                    (existing_sid,),
                )

        app._ACTIVE_YEAR_CACHE.clear()
        cnt = app.transfer_students_from_year(src_year_id, [existing_sid])
        self.assertEqual(cnt, 1)

        with self.connect() as conn:
            orig = conn.execute("SELECT * FROM students WHERE id=?", (existing_sid,)).fetchone()
            self.assertIsNotNone(orig)
            self.assertEqual(orig["full_name"], "Mevcut Öğrenci")
            visit_cnt = conn.execute("SELECT COUNT(*) FROM visits WHERE student_id=?", (existing_sid,)).fetchone()[0]
            self.assertEqual(visit_cnt, 1)

            transferred = conn.execute(
                "SELECT * FROM students WHERE full_name='Aktarılan Farklı Öğrenci'"
            ).fetchone()
            self.assertIsNotNone(transferred)
            self.assertNotEqual(int(transferred["id"]), existing_sid)
            self.assertEqual(int(transferred["has_disability"]), 1)
            hp_tr = conn.execute(
                "SELECT allergies FROM health_profiles WHERE student_id=?",
                (int(transferred["id"]),),
            ).fetchone()
            self.assertIsNotNone(hp_tr)
            self.assertEqual(hp_tr["allergies"], "Arı sokması")

    def test_person_json_roundtrip_omaha_templates_and_diabetes(self) -> None:
        with self.connect() as conn:
            ocare.ensure_omaha_and_template_tables(conn)
            idm.ensure_diabetes_tables(conn)
            conn.execute("INSERT OR IGNORE INTO classes(name) VALUES ('7-A')")
            cid = conn.execute("SELECT id FROM classes WHERE name='7-A'").fetchone()["id"]
            cur = conn.execute(
                """INSERT INTO students(class_id, person_type, student_no, full_name, sex, birth_date, has_disability)
                   VALUES (?, 'Öğrenci', '707', 'Zeynep Yedek Test', 'K', '2013-09-15', 1)""",
                (cid,),
            )
            sid = int(cur.lastrowid)

        plan_id = ocare.save_omaha_care_plan(
            app.connect_db,
            student_id=sid,
            problem_code="27",
            scope_modifier="Birey",
            status_modifier="Mevcut",
            signs_selected=["Büyüme/kilo persantilinde sapma"],
            signs_custom=["Öğle öğünü atlama"],
            interventions=[
                {"category": "İzlem / Sürveyans", "target_code": "10", "target_name": "Beslenme", "custom_detail": "Haftalık tartı"}
            ],
            initial_bdd={"knowledge": 2, "behavior": 2, "status": 3, "eval_note": "Başlangıç"},
            clinical_summary="Beslenme izlemi",
            reviewed_by="Hemşire Ayşe",
        )
        self.assertGreater(plan_id, 0)

        tpls = ocare.get_care_plan_templates_db(app.connect_db, template_type="Özel Form")
        self.assertTrue(len(tpls) >= 1)
        rec_id = ocare.save_custom_template_record(
            app.connect_db,
            student_id=sid,
            template_id=int(tpls[0]["id"]),
            template_title=tpls[0]["title"],
            schema_snapshot=tpls[0]["schema_fields"],
            field_values={"tetikleyici": "Polen"},
            extra_notes="İnhaler çantada",
            reviewed_by="Hemşire Ayşe",
        )
        self.assertGreater(rec_id, 0)

        with self.connect() as conn:
            conn.execute(
                """INSERT INTO diabetes_profiles(student_id, is_diabetic, diabetes_type, insulin_brand, icr_lunch, isf, updated_at)
                   VALUES (?, 1, 'Tip 1 Diyabet (T1DM)', 'Humalog', 12.5, 45.0, '2026-11-01T09:00')""",
                (sid,),
            )
            conn.execute(
                """INSERT INTO insulin_bolus_logs(
                    student_id, log_date, log_time, meal_type, bg_mg_dl, total_carbs_g,
                    icr_used, isf_used, calculated_dose_units, applied_dose_units, created_at
                ) VALUES (?, '2026-11-02', '12:15', 'Öğle Yemeği', 185.0, 48.0, 12.5, 45.0, 5.0, 5.0, '2026-11-02T12:15')""",
                (sid,),
            )

        jpath = app.save_person_data_file(sid)
        saved_data = json.loads(jpath.read_text(encoding="utf-8"))
        self.assertEqual(len(saved_data["omaha_care_plans"]), 1)
        self.assertEqual(len(saved_data["custom_template_records"]), 1)
        self.assertEqual(saved_data["diabetes_profile"]["insulin_brand"], "Humalog")
        self.assertEqual(len(saved_data["insulin_bolus_logs"]), 1)

        with self.connect() as conn:
            conn.execute("DELETE FROM omaha_care_plans WHERE student_id=?", (sid,))
            conn.execute("DELETE FROM custom_template_records WHERE student_id=?", (sid,))
            conn.execute("DELETE FROM diabetes_profiles WHERE student_id=?", (sid,))
            conn.execute("DELETE FROM insulin_bolus_logs WHERE student_id=?", (sid,))
            conn.execute("UPDATE students SET has_disability=0 WHERE id=?", (sid,))

        app.apply_person_data_file_to_db(sid, saved_data)

        restored_om = ocare.get_student_omaha_plans(app.connect_db, sid)
        self.assertEqual(len(restored_om), 1)
        self.assertEqual(len(restored_om[0]["interventions"]), 1)
        self.assertEqual(len(restored_om[0]["evaluations"]), 1)

        restored_ct = ocare.get_student_custom_template_records(app.connect_db, sid)
        self.assertEqual(len(restored_ct), 1)
        self.assertEqual(restored_ct[0]["field_values"].get("tetikleyici"), "Polen")

        with self.connect() as conn:
            dp_after = conn.execute("SELECT insulin_brand, icr_lunch FROM diabetes_profiles WHERE student_id=?", (sid,)).fetchone()
            self.assertIsNotNone(dp_after)
            self.assertEqual(dp_after["insulin_brand"], "Humalog")
            self.assertEqual(float(dp_after["icr_lunch"]), 12.5)
            bl_cnt = conn.execute("SELECT COUNT(*) FROM insulin_bolus_logs WHERE student_id=?", (sid,)).fetchone()[0]
            self.assertEqual(bl_cnt, 1)
            dis_after = conn.execute("SELECT has_disability FROM students WHERE id=?", (sid,)).fetchone()[0]
            self.assertEqual(int(dis_after), 1)

    def test_dormitory_and_calendar_tables_in_year_policies(self) -> None:
        with self.connect() as conn:
            sdorm.ensure_dormitory_tables(conn)
            scal._ensure_calendar_leaf_states_table(conn)
            conn.execute("INSERT OR IGNORE INTO classes(name) VALUES ('9-A'), ('12-A')")
            cid_9 = conn.execute("SELECT id FROM classes WHERE name='9-A'").fetchone()["id"]
            cid_12 = conn.execute("SELECT id FROM classes WHERE name='12-A'").fetchone()["id"]
            s9 = int(conn.execute(
                "INSERT INTO students(class_id, person_type, student_no, full_name) VALUES (?, 'Öğrenci', '901', 'Alt Sınıf Yatılı')",
                (cid_9,),
            ).lastrowid)
            s12 = int(conn.execute(
                "INSERT INTO students(class_id, person_type, student_no, full_name) VALUES (?, 'Öğrenci', '1201', 'Mezun Yatılı')",
                (cid_12,),
            ).lastrowid)

            r9 = int(conn.execute(
                "INSERT INTO dorm_residents(student_id, full_name, class_name, room_no, bed_bunk_no, created_at, updated_at) VALUES (?, 'Alt Sınıf Yatılı', '9-A', '101', 'Yatak-1', '2026-09-01', '2026-09-01')",
                (s9,),
            ).lastrowid)
            conn.execute(
                "INSERT INTO dorm_residents(student_id, full_name, class_name, room_no, bed_bunk_no, created_at, updated_at) VALUES (?, 'Mezun Yatılı', '12-A', '202', 'Yatak-2', '2026-09-01', '2026-09-01')",
                (s12,),
            )
            sch_id = int(conn.execute(
                "INSERT INTO dorm_med_schedules(resident_id, medication_name, slot_label, created_at) VALUES (?, 'Levotiron', '07:30 Sabah (Kahvaltı Öncesi/Sonrası)', '2026-09-01')",
                (r9,),
            ).lastrowid)
            conn.execute(
                "INSERT INTO dorm_med_dose_logs(schedule_id, resident_id, dose_date, slot_label, given_time) VALUES (?, ?, '2026-10-01', '07:30 Sabah (Kahvaltı Öncesi/Sonrası)', '07:30')",
                (sch_id, r9),
            )
            conn.execute(
                "INSERT INTO dorm_food_samples(sample_date, meal_slot, sampled_dishes, retention_until_iso, created_at) VALUES ('2026-10-01', 'Öğle Yemeği', 'Mercimek', '2026-10-04T12:15', '2026-10-01')"
            )
            conn.execute(
                """INSERT INTO calendar_leaf_item_states(state_key, item_date, item_kind, title, state, updated_at)
                   VALUES ('item_1', '2026-10-01', 'note', 'Kontrol', 'completed', '2026-10-01T09:00')"""
            )

        prom_id = app.create_academic_year("2027-2028 Terfi", "2027-09-01", "2028-06-20", student_policy="promote", graduation_grade=12)
        with app.connect_master_db() as mconn:
            prom_folder = mconn.execute("SELECT folder_name FROM academic_years WHERE id=?", (prom_id,)).fetchone()[0]
        prom_db = self.tmp_p / prom_folder / "revir_defteri.db"
        with contextlib.closing(sqlite3.connect(prom_db)) as pconn:
            res_rows = pconn.execute("SELECT full_name, class_name FROM dorm_residents").fetchall()
            self.assertEqual(res_rows, [("Alt Sınıf Yatılı", "10-A")])
            self.assertEqual(pconn.execute("SELECT COUNT(*) FROM dorm_med_schedules").fetchone()[0], 1)
            self.assertEqual(pconn.execute("SELECT COUNT(*) FROM dorm_med_dose_logs").fetchone()[0], 0)
            self.assertEqual(pconn.execute("SELECT COUNT(*) FROM dorm_food_samples").fetchone()[0], 0)
            self.assertEqual(pconn.execute("SELECT COUNT(*) FROM calendar_leaf_item_states").fetchone()[0], 0)

        fresh_id = app.create_academic_year("2028-2029 Temiz", "2028-09-01", "2029-06-20", student_policy="fresh")
        with app.connect_master_db() as mconn:
            fresh_folder = mconn.execute("SELECT folder_name FROM academic_years WHERE id=?", (fresh_id,)).fetchone()[0]
        fresh_db = self.tmp_p / fresh_folder / "revir_defteri.db"
        with contextlib.closing(sqlite3.connect(fresh_db)) as fconn:
            self.assertEqual(fconn.execute("SELECT COUNT(*) FROM dorm_residents").fetchone()[0], 0)
            self.assertEqual(fconn.execute("SELECT COUNT(*) FROM dorm_med_schedules").fetchone()[0], 0)
            self.assertEqual(fconn.execute("SELECT COUNT(*) FROM dorm_food_samples").fetchone()[0], 0)


if __name__ == "__main__":
    unittest.main()
