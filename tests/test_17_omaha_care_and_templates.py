"""Unit tests for Faz 1: Omaha System reference dataset, 5 SQLite tables, CRUD engine, smart suggestions, and academic year isolation."""
from __future__ import annotations

import io
import json
import sqlite3
import unittest
from unittest import mock

import docx
import gemini_assistant as gai
import omaha_care as ocare
import persantil
import revir_ui
from tests.db_test_helper import isolated_real_db


class TestOmahaCareAndTemplatesPhase1(unittest.TestCase):
    def test_01_omaha_reference_dataset_completeness(self) -> None:
        self.assertEqual(len(ocare.OMAHA_DOMAINS), 4)
        domain_codes = list(ocare.OMAHA_DOMAINS.keys())
        self.assertEqual(domain_codes, ["I", "II", "III", "IV"])

        self.assertEqual(len(ocare.OMAHA_PROBLEMS), 42)
        expected_codes = [f"{i:02d}" for i in range(1, 43)]
        self.assertEqual([p["code"] for p in ocare.OMAHA_PROBLEMS], expected_codes)

        school_prio = ocare.get_omaha_problems(school_priority_only=True)
        self.assertGreaterEqual(len(school_prio), 15)
        self.assertLessEqual(len(school_prio), 18)

        for prob in ocare.OMAHA_PROBLEMS:
            self.assertIn(prob["domain_code"], domain_codes)
            self.assertTrue(prob["name"])
            self.assertIsInstance(prob["signs_symptoms"], list)
            self.assertGreaterEqual(len(prob["signs_symptoms"]), 3)

        # Search and filter
        res_search = ocare.get_omaha_problems(search_query="astım")
        self.assertTrue(any(p["code"] == "26" for p in res_search))
        phys_only = ocare.get_omaha_problems(domain_code="III")
        self.assertEqual(len(phys_only), 18)

        # Modifiers, categories, targets, BDD rubric
        self.assertEqual(list(ocare.OMAHA_MODIFIERS_SCOPE), ["Birey", "Aile", "Toplum"])
        self.assertEqual(set(ocare.OMAHA_MODIFIERS_STATUS), {"Sağlığı Geliştirme", "Potansiyel", "Mevcut"})
        self.assertEqual(len(ocare.OMAHA_INTERVENTION_CATEGORIES), 4)
        self.assertEqual(len(ocare.OMAHA_TARGETS), 76)
        self.assertEqual(ocare.OMAHA_TARGETS[0]["code"], "01")
        self.assertEqual(ocare.OMAHA_TARGETS[74]["code"], "75")
        self.assertEqual(ocare.OMAHA_TARGETS[75]["code"], "76")

        for dim in ("knowledge", "behavior", "status"):
            self.assertIn(dim, ocare.OMAHA_BDD_RUBRIC)
            self.assertEqual(set(ocare.OMAHA_BDD_RUBRIC[dim].keys()), {1, 2, 3, 4, 5})

        badge = ocare.format_bdd_progress_badge([
            {"knowledge_score": 2, "behavior_score": 2, "status_score": 3},
            {"knowledge_score": 4, "behavior_score": 4, "status_score": 5},
        ])
        self.assertEqual(badge, "Bilgi: 2→4 | Davranış: 2→4 | Durum: 3→5")

    def test_02_sqlite_tables_and_idempotent_starter_templates(self) -> None:
        with isolated_real_db() as (_tmp, _db_p, connect_fn):
            with connect_fn() as conn:
                tables = {
                    r[0]
                    for r in conn.execute(
                        "SELECT name FROM sqlite_master WHERE type='table'"
                    ).fetchall()
                }
                for tbl in (
                    "omaha_care_plans",
                    "omaha_plan_interventions",
                    "omaha_plan_evaluations",
                    "care_plan_templates",
                    "custom_template_records",
                ):
                    self.assertIn(tbl, tables)

            templates = ocare.get_care_plan_templates_db(connect_fn)
            self.assertEqual(len(templates), 3)

            # Deleting one starter template must NOT cause it to come back on re-init
            ocare.delete_care_plan_template(connect_fn, templates[0]["id"])
            with connect_fn() as conn:
                ocare.ensure_omaha_and_template_tables(conn)
            templates_after = ocare.get_care_plan_templates_db(connect_fn)
            self.assertEqual(len(templates_after), 2)

    def test_03_omaha_care_plan_crud_interventions_and_bdd_progression(self) -> None:
        with isolated_real_db() as (_tmp, _db_p, connect_fn):
            with connect_fn() as conn:
                cid = int(conn.execute("INSERT INTO classes(name) VALUES ('5-A')").lastrowid)
                sid = int(
                    conn.execute(
                        """INSERT INTO students(class_id, person_type, student_no, full_name, sex, birth_date)
                           VALUES (?, 'Öğrenci', '205', 'Zeynep Kaya', 'K', '2015-05-10')""",
                        (cid,),
                    ).lastrowid
                )
                vid = int(
                    conn.execute(
                        """INSERT INTO visits(student_id, visit_date, visit_time, complaint, symptoms, action)
                           VALUES (?, '2026-10-12', '10:30', 'Nefes darlığı', 'Hırıltı', 'İnhaler uygulandı')""",
                        (sid,),
                    ).lastrowid
                )

            plan_id = ocare.save_omaha_care_plan(
                connect_fn,
                student_id=sid,
                visit_id=vid,
                problem_code="26",
                scope_modifier="Birey",
                status_modifier="Mevcut",
                signs_selected=["Hırıltılı solunum (wheezing) veya astım atağı bulguları"],
                signs_custom=["Beden eğitimi dersinde soğuk havada öksürük artışı"],
                interventions=[
                    {
                        "category": "Sağlık Eğitimi, Rehberlik ve Danışmanlık",
                        "target_code": "07",
                        "custom_detail": "Spacer ile inhaler kullanım tekniği gösterildi",
                    },
                    {
                        "category": "Vaka Yönetimi",
                        "target_code": "76",
                        "custom_detail": "Beden eğitimi öğretmenine egzersiz öncesi ısınma bilgi notu iletildi",
                        "is_custom": True,
                    },
                ],
                initial_bdd={
                    "eval_stage": "Giriş",
                    "knowledge_score": 2,
                    "behavior_score": 2,
                    "status_score": 3,
                    "eval_note": "İnhaler tekniğinde eksik var",
                },
                clinical_summary="Egzersizle tetiklenen astım izlemi",
                reviewed_by="Hemşire Ayşe Demir",
            )

            detail = ocare.get_omaha_plan_detail(connect_fn, plan_id)
            self.assertIsNotNone(detail)
            assert detail is not None
            self.assertEqual(detail["domain_code"], "III")
            self.assertEqual(detail["problem_name"], "Solunum")
            self.assertEqual(len(detail["signs_selected"]), 1)
            self.assertEqual(len(detail["signs_custom"]), 1)
            self.assertEqual(len(detail["interventions"]), 2)
            self.assertEqual(
                detail["interventions"][0]["target_name"],
                "Solunum Bakımı (İnhaler / Nebül / Egzersiz)",
            )
            self.assertEqual(detail["interventions"][1]["is_custom"], 1)
            self.assertEqual(detail["bdd_badge"], "Bilgi: 2 | Davranış: 2 | Durum: 3 (Giriş)")

            active_school = ocare.get_school_active_omaha_plans(connect_fn)
            self.assertEqual(len(active_school), 1)
            self.assertEqual(active_school[0]["full_name"], "Zeynep Kaya")

            # Add interim & discharge evaluations
            ocare.add_omaha_evaluation(
                connect_fn,
                plan_id=plan_id,
                eval_stage="Ara İzlem",
                knowledge_score=3,
                behavior_score=4,
                status_score=4,
                eval_note="Teknik düzeldi",
            )
            ocare.add_omaha_evaluation(
                connect_fn,
                plan_id=plan_id,
                eval_stage="Çıkış",
                knowledge_score=5,
                behavior_score=5,
                status_score=5,
                eval_note="Hedefe tam ulaşıldı",
            )

            updated = ocare.get_omaha_plan_detail(connect_fn, plan_id)
            assert updated is not None
            self.assertEqual(len(updated["evaluations"]), 3)
            self.assertEqual(updated["bdd_badge"], "Bilgi: 2→5 | Davranış: 2→5 | Durum: 3→5")
            self.assertEqual(updated["plan_status"], "Tamamlandı - Hedefe Ulaşıldı")
            self.assertEqual(len(ocare.get_school_active_omaha_plans(connect_fn)), 0)

            # Delete plan cascades interventions & evaluations
            ocare.delete_omaha_care_plan(connect_fn, plan_id, student_id=sid)
            self.assertIsNone(ocare.get_omaha_plan_detail(connect_fn, plan_id))
            with connect_fn() as conn:
                self.assertEqual(
                    conn.execute("SELECT COUNT(*) FROM omaha_plan_interventions").fetchone()[0], 0
                )
                self.assertEqual(
                    conn.execute("SELECT COUNT(*) FROM omaha_plan_evaluations").fetchone()[0], 0
                )

    def test_04_personal_templates_and_custom_template_records(self) -> None:
        with isolated_real_db() as (_tmp, _db_p, connect_fn):
            with connect_fn() as conn:
                cid = int(conn.execute("INSERT INTO classes(name) VALUES ('3-B')").lastrowid)
                sid = int(
                    conn.execute(
                        """INSERT INTO students(class_id, person_type, student_no, full_name, sex, birth_date)
                           VALUES (?, 'Öğrenci', '112', 'Mert Arslan', 'E', '2017-09-01')""",
                        (cid,),
                    ).lastrowid
                )

            tpl_id = ocare.save_care_plan_template(
                connect_fn,
                title="Epilepsi Nöbet Eylem Şablonu",
                template_type="Özel Form",
                category_tag="Nöroloji",
                description="Nöbet anı müdahale kontrol listesi",
                schema_fields=[
                    {"label": "Nöbet Türü", "type": "Seçenek Listesi", "options": "Jeneralize, Absans, Fokal"},
                    {"label": "Acil İlaç Protokolü", "type": "Uzun Metin"},
                    {"label": "Veli Bilgilendirildi", "type": "Onay Kutusu"},
                ],
                created_by="Hemşire",
            )
            tpl = ocare.get_care_plan_template_by_id(connect_fn, tpl_id)
            assert tpl is not None
            self.assertEqual(len(tpl["schema_fields"]), 3)
            self.assertEqual(tpl["schema_fields"][0]["options"], ["Jeneralize", "Absans", "Fokal"])

            rec_id = ocare.save_custom_template_record(
                connect_fn,
                student_id=sid,
                template_id=tpl_id,
                template_title=tpl["title"],
                schema_snapshot=tpl["schema_fields"],
                field_values={
                    tpl["schema_fields"][0]["key"]: "Absans",
                    tpl["schema_fields"][1]["key"]: "5 dk aşarsa 112 aranır",
                    tpl["schema_fields"][2]["key"]: True,
                },
                extra_notes="Sınıf öğretmenine kopya verildi.",
            )

            # Even if parent template is deleted, student record retains snapshot & title
            ocare.delete_care_plan_template(connect_fn, tpl_id)
            recs = ocare.get_student_custom_template_records(connect_fn, sid)
            self.assertEqual(len(recs), 1)
            self.assertEqual(recs[0]["id"], rec_id)
            self.assertIsNone(recs[0]["template_id"])
            self.assertEqual(recs[0]["template_title"], "Epilepsi Nöbet Eylem Şablonu")
            self.assertEqual(len(recs[0]["schema_snapshot"]), 3)

            ocare.delete_custom_template_record(connect_fn, rec_id, student_id=sid)
            self.assertEqual(len(ocare.get_student_custom_template_records(connect_fn, sid)), 0)

    def test_05_smart_profile_percentile_and_visit_suggestions(self) -> None:
        with isolated_real_db() as (_tmp, _db_p, connect_fn):
            with connect_fn() as conn:
                cid = int(conn.execute("INSERT INTO classes(name) VALUES ('6-C')").lastrowid)
                sid = int(
                    conn.execute(
                        """INSERT INTO students(class_id, person_type, student_no, full_name, sex, birth_date)
                           VALUES (?, 'Öğrenci', '410', 'Elif Yıldız', 'K', '2014-02-20')""",
                        (cid,),
                    ).lastrowid
                )
                conn.execute(
                    """INSERT INTO health_profiles(student_id, chronic_conditions, allergies, vision_right, updated_at)
                       VALUES (?, 'Bronşiyal Astım', 'Fıstık alerjisi', 'Görme düşük - gözlük önerildi', '2026-10-10')""",
                    (sid,),
                )
                conn.execute(
                    """INSERT INTO visits(student_id, visit_date, visit_time, complaint, symptoms, action)
                       VALUES (?, '2026-10-15', '11:00', 'Şiddetli baş ağrısı', 'Ağrı ve halsizlik', 'Dinlendirildi')""",
                    (sid,),
                )

            fake_meas = lambda _sid: {
                "has_data": True,
                "bmi_eval": {"percentile": 97.4},
                "height_eval": {"percentile": 52.0},
                "weight_eval": {"percentile": 96.0},
            }
            suggestions = ocare.suggest_omaha_problems_from_profile(
                connect_fn,
                sid,
                latest_measurements_fn=fake_meas,
                max_suggestions=6,
            )
            codes = [s["problem_code"] for s in suggestions]
            self.assertIn("26", codes)  # Solunum (Astım)
            self.assertIn("35", codes)  # Beslenme (Fıstık alerjisi / BKİ >=95p)
            self.assertIn("18", codes)  # Görme
            self.assertIn("22", codes)  # Ağrı (Son revir başvurusu)

    def test_06_academic_year_fresh_policy_clears_records_but_keeps_templates(self) -> None:
        with isolated_real_db() as (tmp_p, _db_p, connect_fn):
            (tmp_p / "egitim_yillari").mkdir(parents=True, exist_ok=True)
            with connect_fn() as conn:
                cid = int(conn.execute("INSERT INTO classes(name) VALUES ('4-A')").lastrowid)
                sid = int(
                    conn.execute(
                        """INSERT INTO students(class_id, person_type, student_no, full_name, sex, birth_date)
                           VALUES (?, 'Öğrenci', '100', 'Can Öz', 'E', '2016-01-10')""",
                        (cid,),
                    ).lastrowid
                )
            ocare.save_omaha_care_plan(
                connect_fn,
                student_id=sid,
                problem_code="22",
                initial_bdd={"knowledge_score": 2, "behavior_score": 3, "status_score": 2},
            )
            tpl_id = ocare.save_care_plan_template(
                connect_fn,
                title="Kalıcı Kurum Şablonu",
                template_type="Özel Form",
                schema_fields=[{"label": "Not", "type": "Kısa Metin"}],
            )
            ocare.save_custom_template_record(
                connect_fn,
                student_id=sid,
                template_id=tpl_id,
                template_title="Kalıcı Kurum Şablonu",
                schema_snapshot=[{"key": "not", "label": "Not", "type": "Kısa Metin", "options": []}],
                field_values={"not": "Test"},
            )

            persantil.create_academic_year(
                "2027-2028 Test Yılı",
                "2027-09-01",
                "2028-06-30",
                student_policy="fresh",
            )
            year_dbs = list((tmp_p / "egitim_yillari").rglob("revir_defteri.db"))
            self.assertEqual(len(year_dbs), 1)

            y_conn = sqlite3.connect(year_dbs[0])
            try:
                fk_errors = y_conn.execute("PRAGMA foreign_key_check").fetchall()
                self.assertEqual(fk_errors, [])
                for cleared_tbl in (
                    "omaha_care_plans",
                    "omaha_plan_interventions",
                    "omaha_plan_evaluations",
                    "custom_template_records",
                    "students",
                ):
                    cnt = y_conn.execute(f"SELECT COUNT(*) FROM {cleared_tbl}").fetchone()[0]
                    self.assertEqual(cnt, 0, f"{cleared_tbl} should be empty in fresh academic year")
                kept_tpls = y_conn.execute("SELECT COUNT(*) FROM care_plan_templates").fetchone()[0]
                self.assertGreaterEqual(kept_tpls, 4)  # 3 starter + 1 custom template preserved
            finally:
                y_conn.close()


class TestOmahaCarePhase2UI(unittest.TestCase):
    def test_01_mode_hub_renders_nanda_omaha_and_templates_cleanly(self) -> None:
        with isolated_real_db() as (_tmp, _db_p, connect_fn):
            with connect_fn() as conn:
                cid = int(conn.execute("INSERT INTO classes(name) VALUES ('7-A')").lastrowid)
                sid = int(
                    conn.execute(
                        """INSERT INTO students(class_id, person_type, student_no, full_name, sex, birth_date)
                           VALUES (?, 'Öğrenci', '701', 'Deniz Aydın', 'K', '2013-04-12')""",
                        (cid,),
                    ).lastrowid
                )
                conn.execute(
                    """INSERT INTO health_profiles(student_id, chronic_conditions, allergies, updated_at)
                       VALUES (?, 'Bronşiyal Astım', 'Süt alerjisi', '2026-10-12')""",
                    (sid,),
                )
            persantil.clear_all_data_caches()
            revir_ui.reset_session()

            # 1) Default NANDA-I mode
            out_nanda = revir_ui.run_action_headless(
                lambda: persantil.render_care_plan_mode_hub(sid, prefix="main_hp")
            )
            self.assertNotIn("Çalışma Zamanı Hatası", out_nanda["main_html"])
            self.assertIn("Hemşirelik Tanısı (NANDA-I)", out_nanda["main_html"])
            self.assertIn("🌐 Omaha Sistemi", out_nanda["main_html"])
            self.assertIn("⭐ Şablonlarım", out_nanda["main_html"])

            # 2) Omaha mode + Smart Profile Suggestion click
            revir_ui.session_state[f"main_hp_care_mode_{sid}"] = "🌐 Omaha Sistemi"
            out_omaha = revir_ui.run_action_headless(
                lambda: persantil.render_care_plan_mode_hub(sid, prefix="main_hp")
            )
            self.assertNotIn("Çalışma Zamanı Hatası", out_omaha["main_html"])
            self.assertIn("Akıllı Profil Önerisi", out_omaha["main_html"])
            self.assertIn("Yeni Omaha Bakım Planı Oluştur", out_omaha["main_html"])

            # Click smart suggestion chip for #26 Solunum
            base = f"main_hp_omh_{sid}"
            out_sug = revir_ui.run_action_headless(
                lambda: persantil.render_care_plan_mode_hub(sid, prefix="main_hp"),
                {"action": "click", "key": f"{base}_sug_btn_26"},
            )
            self.assertNotIn("Çalışma Zamanı Hatası", out_sug["main_html"])
            self.assertEqual(revir_ui.session_state.get(f"{base}_prob"), "26")
            self.assertEqual(revir_ui.session_state.get(f"{base}_status"), "Mevcut")
            self.assertGreaterEqual(len(revir_ui.session_state.get(f"{base}_signs_sel") or []), 1)

            # 3) Add custom sign, add standard + custom (76) interventions, and save via UI
            revir_ui.session_state[f"{base}_new_custom_sign"] = "Soğuk havada kuru öksürük"
            revir_ui.run_action_headless(
                lambda: persantil.render_care_plan_mode_hub(sid, prefix="main_hp"),
                {"action": "click", "key": f"{base}_add_csign_btn"},
            )
            self.assertIn("Soğuk havada kuru öksürük", revir_ui.session_state.get(f"{base}_custom_signs_list") or [])

            revir_ui.session_state[f"{base}_int_cat"] = "Tedavi ve İşlemler"
            revir_ui.session_state[f"{base}_int_tgt"] = "07"
            revir_ui.session_state[f"{base}_int_detail"] = "Kurtarıcı inhaler 2 puf kontrolü"
            revir_ui.run_action_headless(
                lambda: persantil.render_care_plan_mode_hub(sid, prefix="main_hp"),
                {"action": "click", "key": f"{base}_add_int_btn"},
            )

            revir_ui.session_state[f"{base}_int_cat"] = "Vaka Yönetimi"
            revir_ui.session_state[f"{base}_int_tgt"] = "76"
            revir_ui.session_state[f"{base}_int_detail"] = "Beden eğitimi öğretmeni ile ortak protokol"
            revir_ui.run_action_headless(
                lambda: persantil.render_care_plan_mode_hub(sid, prefix="main_hp"),
                {"action": "click", "key": f"{base}_add_int_btn"},
            )
            self.assertEqual(len(revir_ui.session_state.get(f"{base}_interventions_buf") or []), 2)

            revir_ui.session_state[f"{base}_bdd_k"] = 2
            revir_ui.session_state[f"{base}_bdd_b"] = 2
            revir_ui.session_state[f"{base}_bdd_s"] = 3
            out_saved = revir_ui.run_action_headless(
                lambda: persantil.render_care_plan_mode_hub(sid, prefix="main_hp"),
                {"action": "click", "key": f"{base}_save_btn"},
            )
            self.assertNotIn("Çalışma Zamanı Hatası", out_saved["main_html"])
            self.assertIn("Bilgi: 2 | Davranış: 2 | Durum: 3 (Giriş)", out_saved["main_html"])

            plans = ocare.get_student_omaha_plans(connect_fn, sid)
            self.assertEqual(len(plans), 1)
            pid = plans[0]["id"]

            # 4) School-wide active Omaha navigator on main Health Profile & Plan page
            persantil.set_active_person(sid)
            out_main_page = revir_ui.run_action_headless(persantil.render_health_profile_and_plan)
            self.assertNotIn("Çalışma Zamanı Hatası", out_main_page["main_html"])
            self.assertIn("Okul Geneli Aktif / Takipteki Omaha Bakım Planları", out_main_page["main_html"])

            # 5) Add Çıkış BDD evaluation via UI button -> updates badge to 2->5 and completes plan
            revir_ui.session_state[f"{base}_ev_stg_{pid}"] = "Çıkış"
            revir_ui.session_state[f"{base}_ev_k_{pid}"] = 5
            revir_ui.session_state[f"{base}_ev_b_{pid}"] = 4
            revir_ui.session_state[f"{base}_ev_s_{pid}"] = 5
            revir_ui.session_state[f"{base}_ev_nt_{pid}"] = "İnhaler uyumu tam"
            out_eval = revir_ui.run_action_headless(
                lambda: persantil.render_care_plan_mode_hub(sid, prefix="main_hp"),
                {"action": "click", "key": f"{base}_ev_add_{pid}"},
            )
            self.assertNotIn("Çalışma Zamanı Hatası", out_eval["main_html"])
            self.assertIn("Bilgi: 2→5 | Davranış: 2→4 | Durum: 3→5", out_eval["main_html"])

            # 6) Şablonlarım tab renders starter templates cleanly
            revir_ui.session_state[f"main_hp_care_mode_{sid}"] = "⭐ Şablonlarım"
            out_tpl = revir_ui.run_action_headless(
                lambda: persantil.render_care_plan_mode_hub(sid, prefix="main_hp")
            )
            self.assertNotIn("Çalışma Zamanı Hatası", out_tpl["main_html"])
            self.assertIn("Astım &amp; İnhaler Okul İzlem Şablonu", out_tpl["main_html"])


class TestOmahaCarePhase3TemplatesUI(unittest.TestCase):
    def test_01_template_builder_apply_and_save_as_template_flows(self) -> None:
        with isolated_real_db() as (_tmp, _db_p, connect_fn):
            with connect_fn() as conn:
                cid = int(conn.execute("INSERT INTO classes(name) VALUES ('8-A')").lastrowid)
                sid = int(
                    conn.execute(
                        """INSERT INTO students(class_id, person_type, student_no, full_name, sex, birth_date)
                           VALUES (?, 'Öğrenci', '801', 'Bora Demir', 'E', '2012-06-15')""",
                        (cid,),
                    ).lastrowid
                )
            persantil.clear_all_data_caches()
            revir_ui.reset_session()

            tbase = f"main_hp_tplm_{sid}"

            # 1) Click top toolbar "➕ Yeni Şablon Oluştur"
            out_new = revir_ui.run_action_headless(
                lambda: persantil.render_care_plan_mode_hub(sid, prefix="main_hp"),
                {"action": "click", "key": f"main_hp_tb_new_tpl_{sid}"},
            )
            self.assertNotIn("Çalışma Zamanı Hatası", out_new["main_html"])
            self.assertEqual(revir_ui.session_state.get(f"main_hp_care_mode_{sid}"), "⭐ Şablonlarım")
            self.assertEqual(revir_ui.session_state.get(f"{tbase}_focus"), "build")

            # 2) Build a 3-field custom template via UI buttons
            revir_ui.session_state[f"{tbase}_bld_title"] = "Skolyoz Postür İzlem Formu"
            revir_ui.session_state[f"{tbase}_bld_cat"] = "Ortopedi"
            revir_ui.session_state[f"{tbase}_bld_desc"] = "Okul skolyoz taraması takip şablonu"

            revir_ui.session_state[f"{tbase}_new_flbl"] = "Adams Testi Bulgusu"
            revir_ui.session_state[f"{tbase}_new_ftype"] = "Seçenek Listesi"
            revir_ui.session_state[f"{tbase}_new_fopts"] = "Normal, Asimetri Şüphesi, Ortopedi Sevki"
            revir_ui.run_action_headless(
                lambda: persantil.render_care_plan_mode_hub(sid, prefix="main_hp"),
                {"action": "click", "key": f"{tbase}_add_fld_btn"},
            )

            revir_ui.session_state[f"{tbase}_new_flbl"] = "Çanta Ağırlık Kontrolü Yapıldı"
            revir_ui.session_state[f"{tbase}_new_ftype"] = "Onay Kutusu"
            revir_ui.run_action_headless(
                lambda: persantil.render_care_plan_mode_hub(sid, prefix="main_hp"),
                {"action": "click", "key": f"{tbase}_add_fld_btn"},
            )
            self.assertEqual(len(revir_ui.session_state.get(f"{tbase}_bld_fields") or []), 2)

            out_saved_tpl = revir_ui.run_action_headless(
                lambda: persantil.render_care_plan_mode_hub(sid, prefix="main_hp"),
                {"action": "click", "key": f"{tbase}_save_tpl_btn"},
            )
            self.assertNotIn("Çalışma Zamanı Hatası", out_saved_tpl["main_html"])
            new_tid = int(revir_ui.session_state[f"{tbase}_sel_tid"])
            saved_tpl = ocare.get_care_plan_template_by_id(connect_fn, new_tid)
            assert saved_tpl is not None
            self.assertEqual(saved_tpl["title"], "Skolyoz Postür İzlem Formu")

            # 3) Fill and apply the custom template to the student + extra note
            k0 = saved_tpl["schema_fields"][0]["key"]
            k1 = saved_tpl["schema_fields"][1]["key"]
            revir_ui.session_state[f"{tbase}_fv_{new_tid}_{k0}"] = "Asimetri Şüphesi"
            revir_ui.session_state[f"{tbase}_fv_{new_tid}_{k1}"] = True
            revir_ui.session_state[f"{tbase}_rec_extra"] = "Veliye ortopedi muayenesi bilgi notu gönderildi."
            out_rec = revir_ui.run_action_headless(
                lambda: persantil.render_care_plan_mode_hub(sid, prefix="main_hp"),
                {"action": "click", "key": f"{tbase}_save_rec_btn"},
            )
            self.assertNotIn("Çalışma Zamanı Hatası", out_rec["main_html"])
            recs = ocare.get_student_custom_template_records(connect_fn, sid)
            self.assertEqual(len(recs), 1)
            self.assertEqual(recs[0]["field_values"][k0], "Asimetri Şüphesi")
            self.assertTrue(recs[0]["field_values"][k1])
            self.assertIn("ortopedi", recs[0]["extra_notes"])

            # 4) Save filled NANDA-I form as personal template & re-apply from Şablonlarım
            revir_ui.session_state[f"main_hp_care_mode_{sid}"] = "🩺 NANDA-I"
            revir_ui.session_state[f"main_hp_diag_{sid}"] = "Fiziksel Mobilitede Bozulma Riski"
            revir_ui.session_state[f"main_hp_goals_{sid}"] = "Doğru postür alışkanlığı kazanması"
            revir_ui.session_state[f"main_hp_interv_{sid}"] = "Ergonomi eğitimi"
            revir_ui.session_state[f"main_hp_nanda_tpl_title_{sid}"] = "Postür NANDA Şablonum"
            out_nt = revir_ui.run_action_headless(
                lambda: persantil.render_care_plan_mode_hub(sid, prefix="main_hp"),
                {"action": "click", "key": f"main_hp_save_nanda_tpl_btn_{sid}"},
            )
            self.assertNotIn("Çalışma Zamanı Hatası", out_nt["main_html"])
            nanda_tpls = ocare.get_care_plan_templates_db(connect_fn, template_type="NANDA-I")
            self.assertEqual(len(nanda_tpls), 1)
            self.assertEqual(nanda_tpls[0]["title"], "Postür NANDA Şablonum")

            # Clear NANDA diag, go to Şablonlarım, select NANDA template, and transfer back to NANDA-I
            revir_ui.session_state[f"main_hp_diag_{sid}"] = ""
            revir_ui.session_state[f"main_hp_care_mode_{sid}"] = "⭐ Şablonlarım"
            revir_ui.session_state[f"{tbase}_sel_tid"] = int(nanda_tpls[0]["id"])
            out_apply_nt = revir_ui.run_action_headless(
                lambda: persantil.render_care_plan_mode_hub(sid, prefix="main_hp"),
                {"action": "click", "key": f"{tbase}_apply_nanda_tpl"},
            )
            self.assertNotIn("Çalışma Zamanı Hatası", out_apply_nt["main_html"])
            self.assertEqual(revir_ui.session_state.get(f"main_hp_care_mode_{sid}"), "🩺 NANDA-I")
            self.assertEqual(
                revir_ui.session_state.get(f"main_hp_diag_{sid}"),
                "Fiziksel Mobilitede Bozulma Riski",
            )

            # 5) Save filled Omaha form as personal template & re-apply from Şablonlarım
            obase = f"main_hp_omh_{sid}"
            revir_ui.session_state[f"main_hp_care_mode_{sid}"] = "🌐 Omaha Sistemi"
            revir_ui.session_state[f"{obase}_prob"] = "25"
            revir_ui.session_state[f"{obase}_scope"] = "Birey"
            revir_ui.session_state[f"{obase}_status"] = "Potansiyel"
            revir_ui.session_state[f"{obase}_save_tpl_title"] = "Skolyoz Omaha Şablonum"
            out_ot = revir_ui.run_action_headless(
                lambda: persantil.render_care_plan_mode_hub(sid, prefix="main_hp"),
                {"action": "click", "key": f"{obase}_save_as_tpl_btn"},
            )
            self.assertNotIn("Çalışma Zamanı Hatası", out_ot["main_html"])
            omaha_tpls = ocare.get_care_plan_templates_db(connect_fn, template_type="Omaha")
            self.assertEqual(len(omaha_tpls), 1)

            revir_ui.session_state[f"{obase}_prob"] = "22"
            revir_ui.session_state[f"main_hp_care_mode_{sid}"] = "⭐ Şablonlarım"
            revir_ui.session_state[f"{tbase}_sel_tid"] = int(omaha_tpls[0]["id"])
            out_apply_ot = revir_ui.run_action_headless(
                lambda: persantil.render_care_plan_mode_hub(sid, prefix="main_hp"),
                {"action": "click", "key": f"{tbase}_apply_omh_tpl"},
            )
            self.assertNotIn("Çalışma Zamanı Hatası", out_apply_ot["main_html"])
            self.assertEqual(revir_ui.session_state.get(f"main_hp_care_mode_{sid}"), "🌐 Omaha Sistemi")
            self.assertEqual(revir_ui.session_state.get(f"{obase}_prob"), "25")
            self.assertEqual(revir_ui.session_state.get(f"{obase}_status"), "Potansiyel")


class TestOmahaCarePhase4GeminiAI(unittest.TestCase):
    def test_01_offline_graceful_fallback_and_mandatory_ai_ocr_notice(self) -> None:
        with isolated_real_db() as (_tmp, _db_p, connect_fn):
            with connect_fn() as conn:
                cid = int(conn.execute("INSERT INTO classes(name) VALUES ('5-B')").lastrowid)
                sid = int(
                    conn.execute(
                        """INSERT INTO students(class_id, person_type, student_no, full_name, sex, birth_date)
                           VALUES (?, 'Öğrenci', '502', 'Selin Acar', 'K', '2015-03-22')""",
                        (cid,),
                    ).lastrowid
                )
            persantil.clear_all_data_caches()
            revir_ui.reset_session()

            with mock.patch.object(persantil, "_get_active_gemini_config", return_value=(False, "", "gemini-3-flash-preview")):
                obase = f"main_hp_omh_{sid}"
                revir_ui.session_state[f"main_hp_care_mode_{sid}"] = "🌐 Omaha Sistemi"
                out_off = revir_ui.run_action_headless(
                    lambda: persantil.render_care_plan_mode_hub(sid, prefix="main_hp"),
                    {"action": "click", "key": f"{obase}_ai_fill_btn"},
                )
                self.assertNotIn("Çalışma Zamanı Hatası", out_off["main_html"])
                self.assertIn("Gemini AI çevrimdışı veya API anahtarı tanımlı değil", out_off["main_html"])
                self.assertIn("Yapay Zeka Karar Destek Sınırı", out_off["main_html"])

                tbase = f"main_hp_tplm_{sid}"
                revir_ui.session_state[f"main_hp_care_mode_{sid}"] = "⭐ Şablonlarım"
                out_toff = revir_ui.run_action_headless(
                    lambda: persantil.render_care_plan_mode_hub(sid, prefix="main_hp"),
                    {"action": "click", "key": f"{tbase}_ai_fill_btn"},
                )
                self.assertNotIn("Çalışma Zamanı Hatası", out_toff["main_html"])
                self.assertIn("Gemini AI çevrimdışı veya API anahtarı tanımlı değil", out_toff["main_html"])
                self.assertIn("Yapay Zeka Karar Destek Sınırı", out_toff["main_html"])

    def test_02_kvkk_anonymization_omaha_autofill_extra_interventions_and_notes(self) -> None:
        with isolated_real_db() as (_tmp, _db_p, connect_fn):
            with connect_fn() as conn:
                cid = int(conn.execute("INSERT INTO classes(name) VALUES ('6-A')").lastrowid)
                sid = int(
                    conn.execute(
                        """INSERT INTO students(class_id, person_type, student_no, full_name, sex, birth_date, guardian_name, guardian_phone)
                           VALUES (?, 'Öğrenci', '615', 'Zeynep Kaya', 'K', '2014-08-19', 'Fatma Kaya', '0532 444 55 66')""",
                        (cid,),
                    ).lastrowid
                )
            persantil.clear_all_data_caches()
            revir_ui.reset_session()

            captured_prompts: list[str] = []

            def _fake_gemini(prompt: str, **kwargs):
                captured_prompts.append(prompt)
                if "EK GİRİŞİM öner" in prompt:
                    return True, json.dumps({
                        "rationale": "Egzersiz kaynaklı bronkospazm önlemi",
                        "interventions": [
                            {
                                "category": "İzlem / Sürveyans",
                                "target_code": "61",
                                "target_name": "Belirti ve Bulgular (Vital Bulgu / Semptom Takibi)",
                                "custom_detail": "SpO2 ve solunum hızı takibi",
                            }
                        ],
                    }, ensure_ascii=False), "gemini-3-flash-preview"
                if "guardian_note" in prompt:
                    return True, json.dumps({
                        "guardian_note": "Sayın Velimiz, [ÖĞRENCİ_ADI] için revirde solunum izlemi planlanmıştır.",
                        "teacher_note": "Değerli Öğretmenimiz, [ÖĞRENCİ_ADI] koşu sonrası öksürürse revire yönlendiriniz.",
                    }, ensure_ascii=False), "gemini-3-flash-preview"
                # Default: Omaha free-text auto-fill response
                return True, json.dumps({
                    "problem_code": "26",
                    "scope_modifier": "Birey",
                    "status_modifier": "Mevcut",
                    "signs_selected": [
                        "Hırıltılı solunum (wheezing) veya astım atağı bulguları",
                        "Merdiven çıkarken vakaya özgü kuru öksürük",
                    ],
                    "signs_custom": ["Soğuk teneffüs havasında göğüste sıkışma"],
                    "interventions": [
                        {
                            "category": "Tedavi ve İşlemler",
                            "target_code": "07",
                            "target_name": "Solunum Bakımı (İnhaler / Nebül / Egzersiz)",
                            "custom_detail": "Spacer ile 2 puf inhaler kontrolü",
                        },
                        {
                            "category": "Vaka Yönetimi",
                            "target_code": "99",
                            "target_name": "Sınıf penceresi polen filtresi kontrolü",
                            "custom_detail": "",
                        },
                    ],
                    "bdd_k": 2,
                    "bdd_b": 3,
                    "bdd_s": 2,
                    "clinical_summary": "Egzersizle tetiklenen solunum sıkıntısı izlemi",
                }, ensure_ascii=False), "gemini-3-flash-preview"

            obase = f"main_hp_omh_{sid}"
            revir_ui.session_state[f"main_hp_care_mode_{sid}"] = "🌐 Omaha Sistemi"
            revir_ui.session_state[f"{obase}_ai_freetext"] = (
                "Zeynep Kaya (TC: 12345678901, Veli Fatma Kaya 0532 444 55 66) beden eğitimi dersinde hırıltı yaşadı."
            )

            with (
                mock.patch.object(persantil, "_get_active_gemini_config", return_value=(True, "FAKE_KEY", "gemini-3-flash-preview")),
                mock.patch.object(gai, "call_gemini", side_effect=_fake_gemini),
            ):
                # 1) ✨ Yazıdan AI ile Doldur -> KVKK check + unmatched routing + zero auto-save
                out_fill = revir_ui.run_action_headless(
                    lambda: persantil.render_care_plan_mode_hub(sid, prefix="main_hp"),
                    {"action": "click", "key": f"{obase}_ai_fill_btn"},
                )
                self.assertNotIn("Çalışma Zamanı Hatası", out_fill["main_html"])
                self.assertEqual(len(captured_prompts), 1)
                sent_prompt = captured_prompts[0]
                for pii in ("Zeynep", "Kaya", "Fatma", "12345678901", "0532 444 55 66"):
                    self.assertNotIn(pii, sent_prompt)

                # Must NOT auto-save to DB before nurse confirmation
                self.assertEqual(len(ocare.get_student_omaha_plans(connect_fn, sid)), 0)
                self.assertEqual(revir_ui.session_state.get(f"{obase}_prob"), "26")
                self.assertIn(
                    "Hırıltılı solunum (wheezing) veya astım atağı bulguları",
                    revir_ui.session_state.get(f"{obase}_signs_sel") or [],
                )
                # Unmatched sign routed to custom_signs_list!
                cus_signs = revir_ui.session_state.get(f"{obase}_custom_signs_list") or []
                self.assertIn("Merdiven çıkarken vakaya özgü kuru öksürük", cus_signs)
                self.assertIn("Soğuk teneffüs havasında göğüste sıkışma", cus_signs)
                # Unmatched intervention target 99 routed to 76 (is_custom=True)!
                ints_buf = revir_ui.session_state.get(f"{obase}_interventions_buf") or []
                self.assertEqual(len(ints_buf), 2)
                self.assertEqual(ints_buf[1]["target_code"], "76")
                self.assertTrue(ints_buf[1]["is_custom"])

                # 2) 💡 Ek Girişim Öner + ➕ Tüm Önerileri Girişimlere Aktar
                out_ex = revir_ui.run_action_headless(
                    lambda: persantil.render_care_plan_mode_hub(sid, prefix="main_hp"),
                    {"action": "click", "key": f"{obase}_ai_sug_int_btn"},
                )
                self.assertNotIn("Çalışma Zamanı Hatası", out_ex["main_html"])
                self.assertIn("SpO2 ve solunum hızı takibi", out_ex["main_html"])
                revir_ui.run_action_headless(
                    lambda: persantil.render_care_plan_mode_hub(sid, prefix="main_hp"),
                    {"action": "click", "key": f"{obase}_ai_add_all_ex"},
                )
                self.assertEqual(len(revir_ui.session_state.get(f"{obase}_interventions_buf") or []), 3)

                # 3) 👨‍👩‍👧 Veli / Öğretmen Bilgilendirme Notu Üret
                out_nt = revir_ui.run_action_headless(
                    lambda: persantil.render_care_plan_mode_hub(sid, prefix="main_hp"),
                    {"action": "click", "key": f"{obase}_ai_notes_btn"},
                )
                self.assertNotIn("Çalışma Zamanı Hatası", out_nt["main_html"])
                self.assertIn("Zeynep Kaya için revirde solunum izlemi", revir_ui.session_state.get(f"{obase}_ai_g_txa") or "")
                self.assertIn("koşu sonrası öksürürse", revir_ui.session_state.get(f"{obase}_ai_t_txa") or "")
                self.assertIn("Yapay Zeka Karar Destek Sınırı", out_nt["main_html"])

    def test_03_custom_template_ai_autofill_maps_dynamic_schema_without_autosave(self) -> None:
        with isolated_real_db() as (_tmp, _db_p, connect_fn):
            with connect_fn() as conn:
                cid = int(conn.execute("INSERT INTO classes(name) VALUES ('4-C')").lastrowid)
                sid = int(
                    conn.execute(
                        """INSERT INTO students(class_id, person_type, student_no, full_name, sex, birth_date)
                           VALUES (?, 'Öğrenci', '409', 'Kerem Yıldırım', 'E', '2016-11-03')""",
                        (cid,),
                    ).lastrowid
                )
            persantil.clear_all_data_caches()
            revir_ui.reset_session()

            templates = ocare.get_care_plan_templates_db(connect_fn)
            astim_tpl = next(t for t in templates if "Astım" in t["title"])
            astim_tid = int(astim_tpl["id"])

            tbase = f"main_hp_tplm_{sid}"
            revir_ui.session_state[f"main_hp_care_mode_{sid}"] = "⭐ Şablonlarım"
            revir_ui.session_state[f"{tbase}_sel_tid"] = astim_tid
            revir_ui.session_state[f"{tbase}_ai_freetext"] = (
                "Kerem Yıldırım polen ve soğuk havada tıkanıyor, inhaleri revir kilitli dolabında, spacer doğrulandı."
            )

            fake_tpl_json = json.dumps({
                "field_values": {
                    "tetikleyiciler": "Polen ve soğuk hava",
                    "inhaler_yeri": "Revir Kilitli Dolabında",
                    "spacer_uyumu": True,
                    "acil_eylem": "2 puf salbutamol sonrası veli bilgilendirilir",
                },
                "extra_notes": "Beden eğitimi öncesi ısınma önerildi.",
            }, ensure_ascii=False)

            with (
                mock.patch.object(persantil, "_get_active_gemini_config", return_value=(True, "FAKE_KEY", "gemini-3-flash-preview")),
                mock.patch.object(gai, "call_gemini", return_value=(True, fake_tpl_json, "gemini-3-flash-preview")) as mocked_call,
            ):
                out_tf = revir_ui.run_action_headless(
                    lambda: persantil.render_care_plan_mode_hub(sid, prefix="main_hp"),
                    {"action": "click", "key": f"{tbase}_ai_fill_btn"},
                )
                self.assertNotIn("Çalışma Zamanı Hatası", out_tf["main_html"])
                sent_tpl_prompt = mocked_call.call_args[0][0]
                self.assertNotIn("Kerem", sent_tpl_prompt)
                self.assertNotIn("Yıldırım", sent_tpl_prompt)

                # Pre-filled in session_state, NOT auto-saved in DB
                self.assertEqual(len(ocare.get_student_custom_template_records(connect_fn, sid)), 0)
                self.assertEqual(revir_ui.session_state.get(f"{tbase}_fv_{astim_tid}_tetikleyiciler"), "Polen ve soğuk hava")
                self.assertEqual(revir_ui.session_state.get(f"{tbase}_fv_{astim_tid}_inhaler_yeri"), "Revir Kilitli Dolabında")
                self.assertTrue(revir_ui.session_state.get(f"{tbase}_fv_{astim_tid}_spacer_uyumu"))
                self.assertIn("ısınma", revir_ui.session_state.get(f"{tbase}_rec_extra") or "")
                self.assertIn("Yapay Zeka Karar Destek Sınırı", out_tf["main_html"])


def _extract_all_docx_text(raw_bytes: bytes) -> str:
    d = docx.Document(io.BytesIO(raw_bytes))
    chunks = [p.text for p in d.paragraphs if p.text]
    for tbl in d.tables:
        for row in tbl.rows:
            for cell in row.cells:
                if cell.text:
                    chunks.append(cell.text)
    return "\n".join(chunks)


class TestOmahaCarePhase5DocxExports(unittest.TestCase):
    def test_01_unified_docx_exporter_for_nanda_omaha_and_custom_template(self) -> None:
        student_meta = {
            "id": 42,
            "full_name": "Ayşe Çağlar",
            "class_name": "5-A",
            "student_no": "512",
            "person_type": "Öğrenci",
            "sex": "K",
            "birth_date": "2015-04-18",
        }
        app_cfg = {
            "institution_top_header": "T.C. MİLLÎ EĞİTİM BAKANLIĞI",
            "school_name": "Atatürk Ortaokulu",
            "nurse_name": "Hemşire Gülşen Öz",
            "principal_name": "Müdür Kemal Bey",
        }

        # 1) NANDA-I .docx
        nanda_bytes = ocare.build_unified_care_plan_docx(
            mode="nanda",
            student=student_meta,
            plan_data={
                "created_at": "2026-10-20T09:30",
                "nursing_diagnosis": "Hava Yolu Temizliğinde Etkisizlik Riski",
                "observed_facts": "Egzersiz sonrası hırıltı",
                "goals": "SpO2 >= %96 kalması",
                "interventions": "Spacer ile inhaler eğitimi",
                "monitoring": "Haftalık solunum değerlendirmesi",
                "escalation": "SpO2 <%92 ise 112 Acil",
                "status": "Aktif - İzlemde",
            },
            app_settings=app_cfg,
        )
        nanda_txt = _extract_all_docx_text(nanda_bytes)
        self.assertIn("Atatürk Ortaokulu", nanda_txt)
        self.assertIn("NANDA-I HEMŞİRELİK BAKIM VE İZLEM PLANI", nanda_txt)
        self.assertIn("Ayşe Çağlar", nanda_txt)
        self.assertIn("Hava Yolu Temizliğinde Etkisizlik Riski", nanda_txt)
        self.assertIn("Hemşire Gülşen Öz", nanda_txt)
        self.assertIn("Müdür Kemal Bey", nanda_txt)
        self.assertIn(revir_ui.CLINICAL_SUPPORT_NOTICES["report_footer"], nanda_txt)

        # 2) Omaha .docx (4-category matrix + BDD progress table)
        omaha_bytes = ocare.build_unified_care_plan_docx(
            mode="omaha",
            student=student_meta,
            plan_data={
                "created_at": "2026-10-20T10:00",
                "domain_code": "III",
                "domain_name": "Fizyolojik Alan",
                "problem_code": "26",
                "problem_name": "Solunum",
                "scope_modifier": "Birey",
                "status_modifier": "Mevcut",
                "signs_selected": ["Hırıltılı solunum (wheezing) veya astım atağı bulguları"],
                "signs_custom": ["Teneffüste soğuk hava öksürüğü"],
                "clinical_summary": "Astım okul takip planı",
                "plan_status": "Tamamlandı - Hedefe Ulaşıldı",
                "interventions": [
                    {
                        "category": "Tedavi ve İşlemler",
                        "target_code": "07",
                        "target_name": "Solunum Bakımı (İnhaler / Nebül / Egzersiz)",
                        "custom_detail": "2 puf kurtarıcı inhaler",
                        "is_custom": False,
                    },
                    {
                        "category": "Vaka Yönetimi",
                        "target_code": "76",
                        "target_name": "Beden eğitimi ısınma protokolü",
                        "custom_detail": "",
                        "is_custom": True,
                    },
                ],
                "evaluations": [
                    {"eval_stage": "Giriş", "eval_date": "2026-10-20", "knowledge_score": 2, "behavior_score": 2, "status_score": 3, "eval_note": "İlk kayıt", "evaluated_by": "Hemşire Gülşen Öz"},
                    {"eval_stage": "Çıkış", "eval_date": "2026-11-20", "knowledge_score": 5, "behavior_score": 4, "status_score": 5, "eval_note": "Tam uyum", "evaluated_by": "Hemşire Gülşen Öz"},
                ],
            },
            app_settings=app_cfg,
        )
        omaha_txt = _extract_all_docx_text(omaha_bytes)
        self.assertIn("OMAHA SİSTEMİ HEMŞİRELİK BAKIM VE BDD İZLEM PLANI", omaha_txt)
        self.assertIn("[26] Solunum", omaha_txt)
        self.assertIn("[Harici Bulgu] Teneffüste soğuk hava öksürüğü", omaha_txt)
        self.assertIn("Tedavi ve İşlemler", omaha_txt)
        self.assertIn("Beden eğitimi ısınma protokolü (Harici)", omaha_txt)
        self.assertIn("Bilgi: 2→5 | Davranış: 2→4 | Durum: 3→5", omaha_txt)
        self.assertIn(revir_ui.CLINICAL_SUPPORT_NOTICES["report_footer"], omaha_txt)

        # 3) Custom Template .docx
        tpl_bytes = ocare.build_unified_care_plan_docx(
            mode="template",
            student=student_meta,
            plan_data={
                "created_at": "2026-10-21T11:15",
                "template_title": "Tip 1 Diyabet Okul Güvenlik Şablonu",
                "schema_snapshot": [
                    {"key": "hedef_aralik", "label": "Hedef Kan Şekeri Aralığı (mg/dL)", "type": "Kısa Metin"},
                    {"key": "hipo_kiti_hazir", "label": "Glukagon Kiti Hazır", "type": "Onay Kutusu"},
                ],
                "field_values": {
                    "hedef_aralik": "80 - 150 mg/dL",
                    "hipo_kiti_hazir": True,
                },
                "extra_notes": "Sınıf öğretmeni meyve suyu çekmecesini biliyor.",
                "record_status": "Aktif - İzlemde",
            },
            app_settings=app_cfg,
        )
        tpl_txt = _extract_all_docx_text(tpl_bytes)
        self.assertIn("TİP 1 DİYABET OKUL GÜVENLİK ŞABLONU", tpl_txt)
        self.assertIn("80 - 150 mg/dL", tpl_txt)
        self.assertIn("Evet ✔", tpl_txt)
        self.assertIn("Sınıf öğretmeni meyve suyu çekmecesini biliyor.", tpl_txt)
        self.assertIn(revir_ui.CLINICAL_SUPPORT_NOTICES["report_footer"], tpl_txt)

    def test_02_card_download_buttons_and_comprehensive_student_report_integration(self) -> None:
        with isolated_real_db() as (_tmp, _db_p, connect_fn):
            with connect_fn() as conn:
                cid = int(conn.execute("INSERT INTO classes(name) VALUES ('6-B')").lastrowid)
                sid = int(
                    conn.execute(
                        """INSERT INTO students(class_id, person_type, student_no, full_name, sex, birth_date)
                           VALUES (?, 'Öğrenci', '620', 'Ece Şahin', 'K', '2014-05-09')""",
                        (cid,),
                    ).lastrowid
                )
                conn.execute(
                    """INSERT INTO care_plans(student_id, created_at, reviewed_by, nursing_diagnosis, goals, interventions, status)
                       VALUES (?, '2026-10-18T09:00', 'Hemşire', 'Akut Ağrı (NANDA)', 'Ağrı kontrolü', 'Soğuk uygulama', 'Aktif - İzlemde')""",
                    (sid,),
                )
            ocare.save_omaha_care_plan(
                connect_fn,
                student_id=sid,
                problem_code="22",
                signs_selected=["Sözel olarak ağrı veya sızı ifadesi (baş, karın, kas-iskelet, dismenore)"],
                interventions=[
                    {"category": "Tedavi ve İşlemler", "target_code": "52", "custom_detail": "15 dk dinlenme"},
                ],
                initial_bdd={"knowledge_score": 3, "behavior_score": 3, "status_score": 2},
                reviewed_by="Hemşire",
            )
            ocare.save_custom_template_record(
                connect_fn,
                student_id=sid,
                template_title="Migren Takip Formu",
                schema_snapshot=[{"key": "tetikleyici", "label": "Tetikleyici", "type": "Kısa Metin", "options": []}],
                field_values={"tetikleyici": "Parlak ışık ve uykusuzluk"},
                extra_notes="Sessiz odada dinlendirildi.",
                reviewed_by="Hemşire",
            )
            persantil.clear_all_data_caches()
            revir_ui.reset_session()

            # Check Word (.docx) buttons appear in all 3 modes
            for mode_lbl in ("🩺 NANDA-I", "🌐 Omaha Sistemi", "⭐ Şablonlarım"):
                revir_ui.session_state[f"main_hp_care_mode_{sid}"] = mode_lbl
                out_m = revir_ui.run_action_headless(
                    lambda: persantil.render_care_plan_mode_hub(sid, prefix="main_hp")
                )
                self.assertNotIn("Çalışma Zamanı Hatası", out_m["main_html"])
                self.assertIn("Word (.docx)", out_m["main_html"])

            # Comprehensive student report (.docx & HTML) includes NANDA-I + Omaha + Custom Template
            rep_docx_bytes = persantil.build_student_report_docx(sid)
            rep_txt = _extract_all_docx_text(rep_docx_bytes)
            self.assertIn("Akut Ağrı (NANDA)", rep_txt)
            self.assertIn("Omaha Sistemi Bakım ve BDD İzlem Planları", rep_txt)
            self.assertIn("[22] Ağrı", rep_txt)
            self.assertIn("Özel İzlem Şablonu Kayıtları", rep_txt)
            self.assertIn("Migren Takip Formu", rep_txt)
            self.assertIn("Parlak ışık ve uykusuzluk", rep_txt)

            stu_obj = persantil.get_person_by_id(sid)
            rep_html = persantil.build_student_report_section_html(
                stu_obj, "T.C. MEB", "Test Okulu", "Hemşire", "Müdür"
            )
            self.assertIn("Omaha Sistemi Bakım ve BDD İzlem Planları", rep_html)
            self.assertIn("Migren Takip Formu", rep_html)


if __name__ == "__main__":
    unittest.main()
