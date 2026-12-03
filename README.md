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

1. **Download the project:**
   * Click the green **`<> Code`** button at the top of this page and select **`Download ZIP`**, then extract the folder (or run `git clone https://github.com/leuitikon/campus-room-scheduler.git`).
2. **Open a terminal inside the project folder and run:**
   ```bash
   python -m venv .venv
   .venv\Scripts\activate  # Linux/macOS: source .venv/bin/activate
   pip install -r requirements.txt
   python app.py
   ```
   *(On Windows, if `python` is not recognized, try replacing `python` with `py`.)*

Open `http://127.0.0.1:5000` in your browser. The SQLite database (`rooms.db`) is created automatically on first run.

### Demo Accounts

| Role | Username / ID | Password |
| :--- | :--- | :--- |
| Admin / IT | `admin` | `admin123` |
| Professor | `12345` | `prof123` |
| Professor | `67890` | `prof123` |

---

## Português

Sistema web feito para a minha faculdade para reservar salas e laboratórios sem gerar conflitos entre professores, além de centralizar avisos e chamados de TI. Desenvolvido unindo vibe coding com meus próprios conhecimentos de programação e banco de dados.

### Telas

**Login**
![Tela de Login](docs/login_image.png)

**Portal do Professor**
![Painel do Professor](docs/professor_image_1.png)

**Painel Admin / TI**
![Painel Administrativo 1](docs/admin_image_1.png)
![Painel Administrativo 2](docs/admin_image_2.png)
![Painel Administrativo 3](docs/admin_image_3.png)

### Funcionalidades

**Professores**
* Filtrar salas por data, bloco, andar, capacidade e softwares/equipamentos instalados.
* Reservar turnos avulsos ou recorrentes por 2 semanas (bloqueia conflitos e horários passados).
* Relatar problemas nas salas ou pedir instalação de softwares para a TI.
* Visualizar avisos e alertas de manutenção enviados pela Administração/TI.

**Administração e TI**
* Visualizar os painéis dos professores e acompanhar todas as reservas diárias/semanais.
* Checar a porcentagem de uso de cada sala e turnos ociosos.
* Enviar avisos, bloquear salas em manutenção (notificando os professores afetados) e resolver chamados de TI.
* Importar usuários/salas em lote via `.xlsx`/`.csv` e exportar relatórios em Excel (`.xlsx`) para ter uma visão geral da semana.

### Bibliotecas Utilizadas

* **Externas:** `Flask`, `OpenPyXL`
* **Nativas do Python:** `sqlite3`, `datetime`, `csv`, `io`, `json`, `re`, `unicodedata`, `os`, `functools`
* **Front-End:** HTML, CSS (Modo Claro/Escuro), JavaScript

### Como Rodar

1. **Baixe o projeto:**
   * Clique no botão verde **`<> Code`** no topo desta página e escolha **`Download ZIP`**, depois extraia a pasta (ou execute `git clone https://github.com/leuitikon/campus-room-scheduler.git`).
2. **Abra o terminal dentro da pasta extraída e execute:**
   ```bash
   python -m venv .venv
   .venv\Scripts\activate  # Linux/macOS: source .venv/bin/activate
   pip install -r requirements.txt
   python app.py
   ```
   *(No Windows, se o comando `python` não for reconhecido, substitua `python` por `py`.)*

Acesse `http://127.0.0.1:5000` no navegador. O banco SQLite (`rooms.db`) é gerado automaticamente na primeira execução.
### Contas de Teste

| Perfil | Usuário / ID | Senha |
| :--- | :--- | :--- |
| Admin / TI | `admin` | `admin123` |
| Professor | `12345` | `prof123` |
| Professor | `67890` | `prof123` |
