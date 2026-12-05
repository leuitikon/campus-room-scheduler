import os
import sqlite3
import tempfile
import unittest
from contextlib import contextmanager
from datetime import date, timedelta

import app as scheduler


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

    def test_booking_form_renders_shift_metadata(self):
        response = self.client.get(f"/?date={self.selected_date}")
        self.assertEqual(response.status_code, 200)
        self.assertIn(b'data-shift="Evening"', response.data)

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
        language_script = self.client.get("/static/site-language.js")
        self.assertEqual(language_script.status_code, 200)
        self.assertIn(b"Portugu\xc3\xaas", language_script.data)
        language_script.close()


if __name__ == "__main__":
    unittest.main()
