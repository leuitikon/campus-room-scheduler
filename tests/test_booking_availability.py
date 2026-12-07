import os
import sqlite3
import tempfile
import unittest
from contextlib import contextmanager
from datetime import date, timedelta
from io import BytesIO
from unittest.mock import patch

import app as scheduler
from openpyxl import load_workbook


class BookingAvailabilityTests(unittest.TestCase):
    def setUp(self):
        self.temp_dir = tempfile.TemporaryDirectory()
        self.original_db_name = scheduler.DB_NAME
        self.original_get_db = scheduler.get_db
        self.original_testing = scheduler.app.config["TESTING"]
        scheduler.DB_NAME = os.path.join(self.temp_dir.name, "test.db")

        @contextmanager
        def closing_test_db():
            conn = sqlite3.connect(scheduler.DB_NAME)
            conn.row_factory = sqlite3.Row
            try:
                yield conn
                conn.commit()
            except Exception:
                conn.rollback()
                raise
            finally:
                conn.close()

        scheduler.get_db = closing_test_db
        scheduler.app.config["TESTING"] = True
        scheduler.init_db()
        self.client = scheduler.app.test_client()
        with self.client.session_transaction() as session:
            session["user_id"] = 1
            session["username"] = "12345"
            session["name"] = "Professor"
            session["role"] = "professor"

        with scheduler.get_db() as conn:
            self.room_id = conn.execute("SELECT id FROM rooms LIMIT 1").fetchone()["id"]

        self.selected_date = (date.today() + timedelta(days=14)).isoformat()

    def tearDown(self):
        scheduler.DB_NAME = self.original_db_name
        scheduler.get_db = self.original_get_db
        scheduler.app.config["TESTING"] = self.original_testing
        self.temp_dir.cleanup()

    def test_availability_reflects_bookings_added_after_page_load(self):
        url = f"/booking_availability/{self.room_id}?date={self.selected_date}"
        initial_response = self.client.get(url)
        self.assertEqual(initial_response.status_code, 200)
        self.assertEqual(initial_response.get_json()["occupied_shifts"], [])

        with scheduler.get_db() as conn:
            conn.execute(
                """INSERT INTO bookings
                   (room_id, date, shift, schedule_code, schedule_label, professor_id, professor_name, subject)
                   VALUES (?, ?, ?, ?, ?, ?, ?, ?)""",
                (self.room_id, self.selected_date, "Evening", "evening_3",
                 "Evening schedule", "12345", "Professor", "Course")
            )

        updated_response = self.client.get(url)
        self.assertEqual(updated_response.status_code, 200)
        self.assertEqual(updated_response.get_json()["occupied_shifts"], ["Evening"])

    def test_availability_rejects_invalid_date(self):
        response = self.client.get(f"/booking_availability/{self.room_id}?date=not-a-date")
        self.assertEqual(response.status_code, 400)

    def test_existing_booking_subjects_are_migrated_to_professor_assignments(self):
        with scheduler.get_db() as conn:
            conn.execute("DROP TABLE professor_subjects")
            conn.execute(
                """INSERT INTO bookings
                   (room_id, date, shift, schedule_code, schedule_label, professor_id, professor_name, subject)
                   VALUES (?, ?, ?, ?, ?, ?, ?, ?)""",
                (self.room_id, self.selected_date, "Morning", "morning_3",
                 "Morning schedule", "12345", "Professor", "Legacy Course")
            )

        scheduler.init_db()

        with scheduler.get_db() as conn:
            subjects = conn.execute(
                "SELECT subject FROM professor_subjects WHERE professor_username = '12345'"
            ).fetchall()
            self.assertEqual([row["subject"] for row in subjects], ["Legacy Course"])

    def test_booking_form_renders_shift_metadata(self):
        response = self.client.get(f"/?date={self.selected_date}")
        self.assertEqual(response.status_code, 200)
        self.assertIn(b'data-shift="Evening"', response.data)
        self.assertIn(b"No subjects are assigned yet.", response.data)

    def test_professor_can_download_only_their_upcoming_schedule_pdf(self):
        past_date = (date.today() - timedelta(days=14)).isoformat()
        with scheduler.get_db() as conn:
            for booking_date, professor_id, subject in [
                (self.selected_date, "12345", "My Upcoming Course"),
                (past_date, "12345", "My Past Course"),
                (self.selected_date, "67890", "Other Professor Course"),
            ]:
                conn.execute(
                    """INSERT INTO bookings
                       (room_id, date, shift, schedule_code, schedule_label,
                        professor_id, professor_name, subject)
                       VALUES (?, ?, ?, ?, ?, ?, ?, ?)""",
                    (self.room_id, booking_date, "Evening", "evening_3",
                     "Evening schedule", professor_id, "Professor", subject)
                )

        response = self.client.get("/my_schedule.pdf?lang=en")

        self.assertEqual(response.status_code, 200)
        self.assertEqual(response.mimetype, "application/pdf")
        self.assertIn("attachment; filename=", response.headers["Content-Disposition"])
        self.assertTrue(response.data.startswith(b"%PDF"))
        self.assertIn(b"My Upcoming Course", response.data)
        self.assertNotIn(b"My Past Course", response.data)
        self.assertNotIn(b"Other Professor Course", response.data)

    def test_my_bookings_modal_has_pdf_button_for_professors_only(self):
        professor_page = self.client.get("/")
        self.assertEqual(professor_page.status_code, 200)
        self.assertIn(b"Download Class Schedule PDF", professor_page.data)
        self.assertIn(b"downloadMySchedulePdf()", professor_page.data)

        with self.client.session_transaction() as session:
            session["user_id"] = 1
            session["username"] = "admin"
            session["name"] = "Administrator"
            session["role"] = "admin"

        admin_page = self.client.get("/")
        self.assertEqual(admin_page.status_code, 200)
        self.assertNotIn(b"Download Class Schedule PDF", admin_page.data)

    def test_admin_analytics_can_filter_bookings_by_month(self):
        first_month = date.today().replace(day=1)
        next_month = (first_month + timedelta(days=32)).replace(day=1)
        first_date = first_month.isoformat()
        next_date = next_month.isoformat()

        with scheduler.get_db() as conn:
            for booking_date, subject in [
                (first_date, "This Month"),
                (next_date, "Next Month"),
            ]:
                conn.execute(
                    """INSERT INTO bookings
                       (room_id, date, shift, schedule_code, schedule_label,
                        professor_id, professor_name, subject)
                       VALUES (?, ?, ?, ?, ?, ?, ?, ?)""",
                    (self.room_id, booking_date, "Morning", "morning_3",
                     "Morning schedule", "12345", "Professor", subject)
                )

        with self.client.session_transaction() as session:
            session["role"] = "admin"
            session["username"] = "admin"
            session["name"] = "Administrator"

        response = self.client.get(f"/admin?analysis_month={first_month:%m}")

        self.assertEqual(response.status_code, 200)
        self.assertIn(f'<option value="{first_month:%m}" selected>{first_month.strftime("%B")}</option>'.encode(), response.data)
        self.assertIn(b"All Months", response.data)
        self.assertNotIn(b"Leave blank to include all months", response.data)
        self.assertIn(b'<span>Bookings in Scope</span><strong>1</strong>', response.data)

    def test_admin_analytics_rejects_invalid_month_filter(self):
        with self.client.session_transaction() as session:
            session["role"] = "admin"
            session["username"] = "admin"

        response = self.client.get("/admin?analysis_month=13")
        self.assertEqual(response.status_code, 400)

    def test_language_toggle_and_custom_file_picker_render(self):
        pages = [self.client.get("/login"), self.client.get("/")]
        with self.client.session_transaction() as session:
            session["user_id"] = 1
            session["username"] = "admin"
            session["name"] = "Administrator"
            session["role"] = "admin"
        pages.append(self.client.get("/admin"))

        for response in pages:
            self.assertEqual(response.status_code, 200)
            self.assertIn(b'id="btn-language"', response.data)
            self.assertIn(b"site-language.js", response.data)

        self.assertIn(b'class="file-input-native"', pages[-1].data)
        self.assertIn(b"Choose file", pages[-1].data)
        self.assertIn(b'href="/admin/import_template/users"', pages[-1].data)
        self.assertIn(b'href="/admin/import_template/rooms"', pages[-1].data)
        self.assertIn(b'name="email"', pages[-1].data)
        self.assertIn(b'name="send_email" value="1"', pages[-1].data)
        self.assertIn(b".import-box form { margin-top: auto; }", pages[-1].data)
        self.assertEqual(pages[-1].data.count(b">Import example</a>"), 2)
        self.assertIn(b"subjects with commas", pages[-1].data)
        self.assertIn(b"Separate multiple resources with commas", pages[-1].data)
        language_script = self.client.get("/static/site-language.js")
        self.assertEqual(language_script.status_code, 200)
        self.assertIn(b"Portugu\xc3\xaas", language_script.data)
        language_script.close()

    def test_user_import_template_uses_temporary_password_header_and_imports_it(self):
        with self.client.session_transaction() as session:
            session["user_id"] = 1
            session["username"] = "admin"
            session["name"] = "Administrator"
            session["role"] = "admin"

        template_response = self.client.get("/admin/import_template/users")
        workbook = load_workbook(BytesIO(template_response.data), read_only=True, data_only=True)
        try:
            headers = next(workbook.active.iter_rows(values_only=True))
            self.assertEqual(
                headers,
                ("name", "username", "email", "temporary password", "role", "subjects")
            )
            example_row = next(workbook.active.iter_rows(min_row=2, values_only=True))
            self.assertEqual(example_row[2], "robert.taylor@example.com")
            self.assertEqual(example_row[5], "Database Systems, Python Programming")
        finally:
            workbook.close()

        import_response = self.client.post(
            "/admin/bulk_import",
            data={
                "import_type": "users",
                "file": (
                    BytesIO(
                        b"name,username,email,temporary password,role,subjects\n"
                        b'Prof. Test,54321,test.professor@example.com,Temporary123!,professor,"Database Systems, Python Programming"\n'
                    ),
                    "users.csv",
                ),
            },
            content_type="multipart/form-data"
        )
        self.assertEqual(import_response.status_code, 302)

        with scheduler.get_db() as conn:
            user = conn.execute(
                "SELECT username, password, email FROM users WHERE username = '54321'"
            ).fetchone()
            self.assertIsNotNone(user)
            self.assertEqual(user["password"], "Temporary123!")
            self.assertEqual(user["email"], "test.professor@example.com")
            subjects = conn.execute(
                "SELECT subject FROM professor_subjects WHERE professor_username = '54321' ORDER BY subject"
            ).fetchall()
            self.assertEqual(
                [row["subject"] for row in subjects],
                ["Database Systems", "Python Programming"]
            )

        legacy_csv_import = self.client.post(
            "/admin/bulk_import",
            data={
                "import_type": "users",
                "file": (
                    BytesIO(b"name,username,email,temporary password,role\nProf. Legacy,54323,legacy@example.com,Temp123!,professor\n"),
                    "legacy-users.csv",
                ),
            },
            content_type="multipart/form-data"
        )
        self.assertEqual(legacy_csv_import.status_code, 302)
        with scheduler.get_db() as conn:
            legacy_user = conn.execute(
                "SELECT username, email FROM users WHERE username = '54323'"
            ).fetchone()
            self.assertIsNotNone(legacy_user)
            self.assertEqual(legacy_user["email"], "legacy@example.com")

        missing_email_import = self.client.post(
            "/admin/bulk_import",
            data={
                "import_type": "users",
                "file": (
                    BytesIO(b"name,username,temporary password,role\nProf. No Email,54324,Temp123!,professor\n"),
                    "missing-email.csv",
                ),
            },
            content_type="multipart/form-data"
        )
        self.assertEqual(missing_email_import.status_code, 302)
        with scheduler.get_db() as conn:
            missing_email_user = conn.execute(
                "SELECT 1 FROM users WHERE username = '54324'"
            ).fetchone()
            self.assertIsNone(missing_email_user)

    def test_room_import_example_has_required_columns(self):
        with self.client.session_transaction() as session:
            session["user_id"] = 1
            session["username"] = "admin"
            session["name"] = "Administrator"
            session["role"] = "admin"

        template_response = self.client.get("/admin/import_template/rooms")
        workbook = load_workbook(BytesIO(template_response.data), read_only=True, data_only=True)
        try:
            headers = next(workbook.active.iter_rows(values_only=True))
            self.assertEqual(headers, ("name", "block", "capacity", "pc_specs", "wifi", "resources"))
        finally:
            workbook.close()

    def test_export_report_contains_only_reporting_sheets(self):
        with self.client.session_transaction() as session:
            session["user_id"] = 1
            session["username"] = "admin"
            session["name"] = "Administrator"
            session["role"] = "admin"

        with scheduler.get_db() as conn:
            conn.execute(
                "UPDATE users SET email = ? WHERE username = ?",
                ("carlos@example.com", "12345")
            )
            conn.execute(
                """INSERT INTO bookings
                   (room_id, date, shift, schedule_code, schedule_label,
                    professor_id, professor_name, subject)
                   VALUES (?, ?, ?, ?, ?, ?, ?, ?)""",
                (self.room_id, self.selected_date, "Morning", "morning_3",
                 "Morning schedule", "12345", "Prof. Carlos Mendes", "Course")
            )

        report_response = self.client.get("/admin/export_report")
        workbook = load_workbook(BytesIO(report_response.data), read_only=True, data_only=True)
        try:
            self.assertEqual(
                workbook.sheetnames,
                [
                    "Usage & Idleness Metrics",
                    "Complete Booking History",
                    "Professor Directory",
                    "IT Support Tickets",
                    "System Audit Logs"
                ]
            )
            booking_headers = next(
                workbook["Complete Booking History"].iter_rows(min_row=2, values_only=True)
            )
            self.assertIn("Professor Email", booking_headers)
            booking_row = next(
                workbook["Complete Booking History"].iter_rows(min_row=3, values_only=True)
            )
            self.assertEqual(booking_row[8], "carlos@example.com")
            headers = next(
                workbook["Professor Directory"].iter_rows(min_row=2, values_only=True)
            )
            self.assertEqual(headers, ("Professor", "ID / Username", "Email", "Subjects"))
            professor = next(
                row for row in workbook["Professor Directory"].iter_rows(min_row=3, values_only=True)
                if row[1] == "12345"
            )
            self.assertEqual(professor[2], "carlos@example.com")
        finally:
            workbook.close()

    def test_existing_database_migrates_user_email_column(self):
        with scheduler.get_db() as conn:
            conn.execute("ALTER TABLE users DROP COLUMN email")

        scheduler.init_db()

        with scheduler.get_db() as conn:
            columns = {
                row["name"] for row in conn.execute("PRAGMA table_info(users)").fetchall()
            }
            self.assertIn("email", columns)
            professor = conn.execute(
                "SELECT email FROM users WHERE username = '12345'"
            ).fetchone()
            self.assertEqual(professor["email"], "")

    def test_admin_can_update_professor_email(self):
        with self.client.session_transaction() as session:
            session["user_id"] = 1
            session["username"] = "admin"
            session["name"] = "Administrator"
            session["role"] = "admin"

        professor_id = 2
        response = self.client.post(
            f"/admin/update_user_email/{professor_id}",
            data={"email": "professor@example.com"}
        )
        self.assertEqual(response.status_code, 302)

        with scheduler.get_db() as conn:
            email = conn.execute(
                "SELECT email FROM users WHERE id = ?",
                (professor_id,)
            ).fetchone()["email"]
            self.assertEqual(email, "professor@example.com")

        empty_email_response = self.client.post(
            f"/admin/update_user_email/{professor_id}",
            data={"email": ""}
        )
        self.assertEqual(empty_email_response.status_code, 302)
        with scheduler.get_db() as conn:
            email = conn.execute(
                "SELECT email FROM users WHERE id = ?",
                (professor_id,)
            ).fetchone()["email"]
            self.assertEqual(email, "professor@example.com")

        missing_email_user_response = self.client.post(
            "/admin/new_user",
            data={
                "name": "Professor Without Email",
                "username": "54325",
                "password": "Temporary123!",
                "role": "professor",
                "email": "",
            }
        )
        self.assertEqual(missing_email_user_response.status_code, 302)
        with scheduler.get_db() as conn:
            missing_email_user = conn.execute(
                "SELECT 1 FROM users WHERE username = '54325'"
            ).fetchone()
            self.assertIsNone(missing_email_user)

    def test_announcement_can_send_separate_emails_to_all_professors(self):
        with scheduler.get_db() as conn:
            conn.execute("UPDATE users SET email = ? WHERE username = ?", ("carlos@example.com", "12345"))
            conn.execute("UPDATE users SET email = ? WHERE username = ?", ("ana@example.com", "67890"))

        with self.client.session_transaction() as session:
            session["user_id"] = 1
            session["username"] = "admin"
            session["name"] = "Administrator"
            session["role"] = "admin"

        recipients = [
            {"name": "Prof. Ana Souza", "email": "ana@example.com"},
            {"name": "Prof. Carlos Mendes", "email": "carlos@example.com"},
        ]
        with patch.object(scheduler, "send_announcement_emails", return_value=(2, [])) as send_email:
            response = self.client.post(
                "/admin/send_alert",
                data={
                    "recipient": "ALL",
                    "title": "Schedule update",
                    "message": "Please review the new schedule.",
                    "send_email": "1",
                }
            )

        self.assertEqual(response.status_code, 302)
        send_email.assert_called_once_with(recipients, "Schedule update", "Please review the new schedule.")

    def test_smtp_email_is_sent_with_tls_and_expected_content(self):
        smtp_server = unittest.mock.MagicMock()
        smtp_server.__enter__.return_value = smtp_server
        smtp_server.send_message.return_value = {}

        with (
            patch.object(scheduler, "SMTP_HOST", "smtp.example.test"),
            patch.object(scheduler, "SMTP_PORT", "587"),
            patch.object(scheduler, "SMTP_USERNAME", "sender@example.test"),
            patch.object(scheduler, "SMTP_PASSWORD", "test-password"),
            patch.object(scheduler, "SMTP_FROM_EMAIL", "sender@example.test"),
            patch.object(scheduler, "SMTP_USE_TLS", "true"),
            patch.object(scheduler.smtplib, "SMTP", return_value=smtp_server) as smtp,
        ):
            sent, failures = scheduler.send_announcement_emails(
                [{"name": "Professor", "email": "professor@example.test"}],
                "Alert title",
                "Alert details",
            )

        self.assertEqual(sent, 1)
        self.assertEqual(failures, [])
        smtp.assert_called_once_with("smtp.example.test", 587, timeout=20)
        smtp_server.starttls.assert_called_once_with()
        smtp_server.login.assert_called_once_with("sender@example.test", "test-password")
        sent_message = smtp_server.send_message.call_args.args[0]
        self.assertEqual(sent_message["To"], "professor@example.test")
        self.assertEqual(sent_message["Subject"], "Alert title")
        self.assertIn("Alert details", sent_message.get_content())

    def test_email_alert_without_smtp_configuration_reports_email_was_not_sent(self):
        with scheduler.get_db() as conn:
            conn.execute("UPDATE users SET email = ? WHERE username = ?", ("carlos@example.com", "12345"))

        with self.client.session_transaction() as session:
            session["user_id"] = 1
            session["username"] = "admin"
            session["name"] = "Administrator"
            session["role"] = "admin"

        with patch.object(scheduler, "SMTP_HOST", ""), patch.object(scheduler, "SMTP_FROM_EMAIL", ""):
            response = self.client.post(
                "/admin/send_alert",
                data={
                    "recipient": "12345",
                    "title": "Test",
                    "message": "Test body",
                    "send_email": "1",
                }
            )

        self.assertEqual(response.status_code, 302)
        admin_page = self.client.get("/admin")
        self.assertIn(b"SMTP_HOST and SMTP_FROM_EMAIL", admin_page.data)
        self.assertIn(b"In-app alert sent", admin_page.data)

    def test_professor_can_only_book_assigned_subjects(self):
        with scheduler.get_db() as conn:
            conn.execute(
                "INSERT INTO professor_subjects (professor_username, subject) VALUES (?, ?)",
                ("12345", "Calculus")
            )

        page = self.client.get(f"/?date={self.selected_date}")
        self.assertIn(b'name="subject"', page.data)
        self.assertIn(b'value="Calculus">Calculus</option>', page.data)

        booking_data = {
            "room_id": self.room_id,
            "booking_date": self.selected_date,
            "schedule_code": "morning_3",
            "subject": "calculus",
        }
        rejected = self.client.post("/book", data=booking_data)
        self.assertEqual(rejected.status_code, 302)

        with scheduler.get_db() as conn:
            self.assertEqual(conn.execute("SELECT COUNT(*) FROM bookings").fetchone()[0], 0)

        booking_data["subject"] = "Calculus"
        accepted = self.client.post("/book", data=booking_data)
        self.assertEqual(accepted.status_code, 302)

        with scheduler.get_db() as conn:
            booking = conn.execute("SELECT subject FROM bookings").fetchone()
            self.assertEqual(booking["subject"], "Calculus")

    def test_only_admin_can_assign_professor_subjects(self):
        with scheduler.get_db() as conn:
            professor_id = conn.execute(
                "SELECT id FROM users WHERE username = '12345'"
            ).fetchone()["id"]

        denied = self.client.post(
            f"/admin/professor_subjects/{professor_id}",
            data={"subjects": "Biology"}
        )
        self.assertEqual(denied.status_code, 302)

        with scheduler.get_db() as conn:
            self.assertEqual(
                conn.execute(
                    "SELECT COUNT(*) FROM professor_subjects WHERE professor_username = '12345'"
                ).fetchone()[0],
                0
            )

        with self.client.session_transaction() as session:
            session["user_id"] = 1
            session["username"] = "admin"
            session["name"] = "Administrator"
            session["role"] = "admin"

        saved = self.client.post(
            f"/admin/professor_subjects/{professor_id}",
            data={"subjects": "Biology\nChemistry\nbiology"}
        )
        self.assertEqual(saved.status_code, 302)

        admin_page = self.client.get("/admin")
        self.assertIn(
            b'placeholder="e.g., Database Systems&#10;Python Programming"',
            admin_page.data
        )

        with scheduler.get_db() as conn:
            subjects = conn.execute(
                "SELECT subject FROM professor_subjects WHERE professor_username = '12345' ORDER BY subject"
            ).fetchall()
            self.assertEqual([row["subject"] for row in subjects], ["Biology", "Chemistry"])

        with self.client.session_transaction() as session:
            session["user_id"] = 2
            session["username"] = "12345"
            session["name"] = "Professor"
            session["role"] = "professor"

        page = self.client.get(f"/?date={self.selected_date}")
        self.assertIn(b'value="Biology">Biology</option>', page.data)
        self.assertIn(b'value="Chemistry">Chemistry</option>', page.data)
        self.assertIn(b'Secretariat Requests', page.data)

        language_script = self.client.get("/static/site-language.js")
        try:
            self.assertIn(
                b'"e.g., Database Systems\\nPython Programming": "ex.: Banco de Dados\\nPrograma\xc3\xa7\xc3\xa3o Python"',
                language_script.data
            )
        finally:
            language_script.close()

    def test_secretariat_request_notifies_admin_and_can_be_resolved(self):
        response = self.client.post(
            "/request_secretariat",
            data={
                "return_date": self.selected_date,
                "request_type": "add_subject",
                "subject": "Biology",
                "message": "Please add this subject to my list.",
            }
        )
        self.assertEqual(response.status_code, 302)

        with scheduler.get_db() as conn:
            professor_request = conn.execute(
                "SELECT * FROM professor_requests WHERE professor_id = '12345'"
            ).fetchone()
            self.assertEqual(professor_request["status"], "Pending")
            admin_notification = conn.execute(
                "SELECT * FROM notifications WHERE recipient_username = 'admin' ORDER BY id DESC LIMIT 1"
            ).fetchone()
            self.assertEqual(admin_notification["title"], "📨 Subject assignment request")
            self.assertNotIn("Subject assignment request", admin_notification["message"])
            self.assertIn("Biology", admin_notification["message"])

        with self.client.session_transaction() as session:
            session["user_id"] = 1
            session["username"] = "admin"
            session["name"] = "Administrator"
            session["role"] = "admin"

        admin_page = self.client.get("/admin")
        self.assertIn(b"Secretariat Requests", admin_page.data)
        self.assertIn(b"Subject assignment request", admin_page.data)
        self.assertIn(b"Mark as read", admin_page.data)
        self.assertIn(b"Biology", admin_page.data)

        resolved = self.client.post(
            f"/admin/professor_request_status/{professor_request['id']}",
            data={"action": "resolve"}
        )
        self.assertEqual(resolved.status_code, 302)

        with scheduler.get_db() as conn:
            status = conn.execute(
                "SELECT status FROM professor_requests WHERE id = ?",
                (professor_request["id"],)
            ).fetchone()["status"]
            professor_notification = conn.execute(
                "SELECT * FROM notifications WHERE recipient_username = '12345' ORDER BY id DESC LIMIT 1"
            ).fetchone()
            self.assertEqual(status, "Resolved")
            self.assertIn("resolved", professor_notification["message"])

    def test_secretariat_other_option_has_portuguese_translation(self):
        page = self.client.get("/")
        language_script = self.client.get("/static/site-language.js")
        try:
            self.assertIn(b'<option value="adjustment">Other</option>', page.data)
            self.assertIn(b'"Other": "Outro"', language_script.data)
            expected_translation = (
                '"\U0001f4e8 Account adjustment request": '
                '"\U0001f4e8 Solicita\u00e7\u00e3o de ajuste cadastral"'
            )
            self.assertIn(expected_translation.encode("utf-8"), language_script.data)
        finally:
            language_script.close()

    def test_account_adjustment_notification_has_separate_translatable_title(self):
        response = self.client.post(
            "/request_secretariat",
            data={
                "return_date": self.selected_date,
                "request_type": "adjustment",
                "subject": "",
                "message": "Please update my account details.",
            }
        )
        self.assertEqual(response.status_code, 302)

        with scheduler.get_db() as conn:
            notification = conn.execute(
                "SELECT title, message FROM notifications WHERE recipient_username = 'admin' ORDER BY id DESC LIMIT 1"
            ).fetchone()
            self.assertEqual(notification["title"], "📨 Account adjustment request")
            self.assertIn("Please update my account details.", notification["message"])
            self.assertNotIn("Account adjustment request", notification["message"])

        with self.client.session_transaction() as session:
            session["user_id"] = 1
            session["username"] = "admin"
            session["name"] = "Administrator"
            session["role"] = "admin"

        admin_page = self.client.get("/admin")
        self.assertIn(b"Account adjustment request", admin_page.data)


if __name__ == "__main__":
    unittest.main()
