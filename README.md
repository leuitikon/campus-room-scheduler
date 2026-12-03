# Campus Room Scheduler

[🇺🇸 English](#english) | [🇧🇷 Português](#português)

---

## English

Web system built for my university to manage classroom and lab bookings without scheduling conflicts between professors, while centralizing room alerts and IT requests. Developed combining AI-assisted coding (vibe coding) with my own programming and database knowledge.

### Screenshots

**Login**
![Login Screen](docs/login_image.png)

**Professor Portal**
![Professor Dashboard](docs/professor_image_1.png)

**Admin / IT Panel**
![Admin Dashboard 1](docs/admin_image_1.png)
![Admin Dashboard 2](docs/admin_image_2.png)
![Admin Dashboard 3](docs/admin_image_3.png)

### Features

**Professors**
* Search rooms by date, block, floor, capacity, and installed software/hardware.
* Book single or 2-week recurring shifts (automatically blocks overlapping schedules and past timeslots).
* Report technical issues or request software installations for any room.
* View announcements and maintenance alerts sent by Administration/IT.

**Administration & IT**
* View professor dashboards and monitor all daily and weekly bookings.
* Check room usage percentages and idle shifts.
* Send announcements, restrict rooms under maintenance (auto-notifying affected professors), and resolve IT tickets.
* Bulk-import users/rooms via `.xlsx`/`.csv` and export a 4-sheet `.xlsx` report for a weekly overview.

### Tech Stack & Libraries

* **External:** `Flask`, `OpenPyXL`
* **Python Standard Library:** `sqlite3`, `datetime`, `csv`, `io`, `json`, `re`, `unicodedata`, `os`, `functools`
* **Front-End:** HTML, CSS (Light/Dark mode), JavaScript

### How to Run

```bash
git clone https://github.com/leuitikon/campus-room-scheduler.git
cd campus-room-scheduler
python -m venv .venv
.venv\Scripts\activate  # Linux/macOS: source .venv/bin/activate
pip install -r requirements.txt
python app.py
