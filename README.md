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
* Switch the interface between English and Brazilian Portuguese.

### Tech Stack & Libraries

* **External:** `Flask`, `OpenPyXL`
* **Python Standard Library:** `sqlite3`, `datetime`, `csv`, `io`, `json`, `re`, `unicodedata`, `os`, `functools`
* **Front-End:** HTML, CSS (Light/Dark mode), JavaScript

### How to Run

**Option 1: Windows Executable (No Python required)**
1. Go to the [**Releases**](https://github.com/leuitikon/campus-room-scheduler/releases) page on the right sidebar and download `CampusRoomScheduler.exe`.
2. Double-click the file to run it (if Windows SmartScreen shows a warning, click **More info** > **Run anyway**).
3. Your browser will open automatically at `http://127.0.0.1:5000` and create the local database (`rooms.db`).

**Option 2: Run from Source Code (PyCharm / VS Code)**
1. Click **`<> Code`** > **`Download ZIP`** and extract the folder.
2. Open the folder in **PyCharm** or **VS Code** (accept creating a `.venv` if prompted).
3. In the editor's terminal, run:
   ```bash
   pip install -r requirements.txt
   python app.py
   ```
4. Open `http://127.0.0.1:5000` in your browser.
### Demo Accounts

| Role | Username / ID | Password |
| :--- | :--- | :--- |
| Admin / IT | `admin` | `admin123` |
| Professor | `12345` | `prof123` |
| Professor | `67890` | `prof123` |

---

## Português

Sistema web feito para a minha faculdade para reservar salas e laboratórios sem gerar conflitos entre professores, além de centralizar avisos e chamados de TI. Desenvolvido unindo vibe coding com meus próprios conhecimentos de programação e banco de dados.

### Telas em português brasileiro

**Login**
![Tela de login em português brasileiro](docs/login_image_ptbr.png)

**Portal do Professor**
![Painel do professor em português brasileiro](docs/professor_image_ptbr.png)

**Painel Admin / TI**
![Painel administrativo em português brasileiro](docs/admin_image_1_ptbr.png)
![Gerenciamento de salas em português brasileiro](docs/admin_image_2_ptbr.png)
![Usuários, comunicados e auditoria em português brasileiro](docs/admin_image_3_ptbr.png)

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
* Alternar a interface entre inglês e português brasileiro.

### Bibliotecas Utilizadas

* **Externas:** `Flask`, `OpenPyXL`
* **Nativas do Python:** `sqlite3`, `datetime`, `csv`, `io`, `json`, `re`, `unicodedata`, `os`, `functools`
* **Front-End:** HTML, CSS (Modo Claro/Escuro), JavaScript

### Como Rodar

**Opção 1: Executável Windows (Não precisa ter Python instalado)**
1. Acesse a aba [**Releases**](https://github.com/leuitikon/campus-room-scheduler/releases) no menu direito desta página e baixe o arquivo `CampusRoomScheduler.exe`.
2. Dê dois cliques no arquivo para abrir (se o Windows SmartScreen exibir um aviso, clique em **Mais informações** > **Executar assim mesmo**).
3. O navegador abrirá automaticamente em `http://127.0.0.1:5000` e criará o banco de dados local (`rooms.db`).

**Opção 2: Rodar pelo Código-Fonte (PyCharm / VS Code)**
1. Clique em **`<> Code`** > **`Download ZIP`** e extraia a pasta.
2. Abra a pasta no **PyCharm** ou **VS Code** (aceite criar o ambiente `.venv` se aparecer o aviso).
3. No terminal do editor, execute:
   ```bash
   pip install -r requirements.txt
   python app.py
   ```
4. Acesse `http://127.0.0.1:5000` no navegador.

| Perfil | Usuário / ID | Senha |
| :--- | :--- | :--- |
| Admin / TI | `admin` | `admin123` |
| Professor | `12345` | `prof123` |
| Professor | `67890` | `prof123` |
