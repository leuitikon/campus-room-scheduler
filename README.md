# Campus Room Scheduler

[🇺🇸 English](#english) | [🇧🇷 Português](#português)

[Histórico de versões / Version history](CHANGELOG.md)

---

## English

Web system built for my university to manage classroom and lab bookings without scheduling conflicts between professors, while centralizing room alerts and IT requests. Developed combining AI-assisted coding (vibe coding) with my own programming and database knowledge.

### Screenshots

**Login**
![Login Screen](docs/login_image.png)

**Professor Portal**
![Professor Dashboard](docs/professor_image_1.png)

**Bookings**
![Professor booking screen and My Bookings modal](docs/booking_image.png)

**Admin / IT Panel**
![Admin Dashboard 1](docs/admin_image_1_v49.png)
![Admin Dashboard 2](docs/admin_image_2.png)
![Admin Dashboard 3](docs/admin_image_3_v49.png)

### Features

**Professors**
* Search rooms by date, block, floor, capacity, and installed software/hardware.
* Book single or 2-week recurring shifts (automatically blocks overlapping schedules and past timeslots).
* Choose from subjects assigned by Administration and request subject or account changes through the secretariat.
* Report technical issues or request software installations for any room.
* View announcements and maintenance alerts sent by Administration/IT.
* Download a PDF of upcoming bookings from the My Bookings window.

**Administration & IT**
* View professor dashboards and monitor all daily and weekly bookings.
* Assign subjects to professors and review their secretariat requests.
* Check room usage percentages and idle shifts, with analytics filterable by month.
* Send in-app announcements with an optional email copy, restrict rooms under maintenance (auto-notifying affected professors), and resolve IT tickets.
* Require professor email addresses, bulk-import them with professor records, and export a 5-sheet `.xlsx` report including a professor directory.
* Bulk-import professors with comma-separated subjects and rooms with comma-separated resources via `.xlsx`/`.csv` examples beside each form.
* Switch the interface between English and Brazilian Portuguese.

### Tech Stack & Libraries

* **External:** `Flask`, `OpenPyXL`, `ReportLab`
* **Python Standard Library:** `sqlite3`, `datetime`, `csv`, `io`, `json`, `re`, `unicodedata`, `os`, `sys`, `threading`, `webbrowser`, `functools`, `smtplib`, `email`
* **Front-End:** HTML, CSS (Light/Dark mode), JavaScript

### How to Run

**Option 1: Windows Executable (No Python required)**
1. Go to the [**Releases**](https://github.com/leuitikon/campus-room-scheduler/releases) page on the right sidebar and download `CampusRoomScheduler.exe`.
2. Double-click the file to run it (if Windows SmartScreen shows a warning, click **More info** > **Run anyway**).
3. Your browser will open automatically at `http://127.0.0.1:5000` and create the local database (`rooms.db`) beside the executable.

**Option 2: Run from Source Code (PyCharm / VS Code)**
1. Click **`<> Code`** > **`Download ZIP`** and extract the folder.
2. Open the folder in **PyCharm** or **VS Code** (accept creating a `.venv` if prompted).
3. In the editor's terminal, run:
   ```bash
   pip install -r requirements.txt
   ```
   Email delivery is optional and requires an SMTP provider. Set these environment variables before starting the app; `SMTP_HOST`, `SMTP_FROM_EMAIL`, username, and password are blank by default:
   ```powershell
   $env:SMTP_HOST = ""
   $env:SMTP_PORT = "587"
   $env:SMTP_USERNAME = ""
   $env:SMTP_PASSWORD = ""
   $env:SMTP_FROM_EMAIL = ""
   $env:SMTP_USE_TLS = "true"
   python app.py
   ```
   Use credentials from a test SMTP provider or your authorized mail account. Do not commit real credentials.
4. Open `http://127.0.0.1:5000` in your browser.

**Option 3: Build the Windows executable**
1. From a Windows terminal in the project folder, install the app and build dependencies:
   ```powershell
   python -m pip install -r requirements.txt
   python -m pip install pyinstaller
   ```
2. Package the app, templates, and static files:
   ```powershell
   python -m PyInstaller --noconfirm --clean --onefile --name CampusRoomScheduler --add-data "templates;templates" --add-data "static;static" app.py
   ```
3. Find `CampusRoomScheduler.exe` in `dist`. The executable creates `rooms.db` beside itself on first launch; do not include a development database in the build.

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

**Reservas**
![Tela de reservas do professor e modal Minhas Reservas](docs/booking_image_ptbr.png)

**Painel Admin / TI**
![Painel administrativo em português brasileiro](docs/admin_image_1_ptbr_v49.png)
![Gerenciamento de salas em português brasileiro](docs/admin_image_2_ptbr.png)
![Usuários, comunicados e auditoria em português brasileiro](docs/admin_image_3_ptbr_v49.png)

### Funcionalidades

**Professores**
* Filtrar salas por data, bloco, andar, capacidade e softwares/equipamentos instalados.
* Reservar turnos avulsos ou recorrentes por 2 semanas (bloqueia conflitos e horários passados).
* Escolher disciplinas cadastradas pela Administração e solicitar alterações cadastrais à secretaria.
* Relatar problemas nas salas ou pedir instalação de softwares para a TI.
* Visualizar avisos e alertas de manutenção enviados pela Administração/TI.

**Administração e TI**
* Visualizar os painéis dos professores e acompanhar todas as reservas diárias/semanais.
* Cadastrar disciplinas para cada professor e acompanhar solicitações enviadas à secretaria.
* Checar a porcentagem de uso de cada sala e turnos ociosos.
* Enviar avisos no sistema com cópia opcional por e-mail, bloquear salas em manutenção (notificando os professores afetados) e resolver chamados de TI.
* Exigir e importar e-mails dos professores e exportar um relatório de 5 abas, incluindo o diretório de professores.
* Importar professores com disciplinas separadas por vírgula e salas com recursos separados por vírgula usando exemplos `.xlsx` ao lado de cada formulário.
* Alternar a interface entre inglês e português brasileiro.

### Bibliotecas Utilizadas

* **Externas:** `Flask`, `OpenPyXL`, `ReportLab`
* **Nativas do Python:** `sqlite3`, `datetime`, `csv`, `io`, `json`, `re`, `unicodedata`, `os`, `sys`, `threading`, `webbrowser`, `functools`, `smtplib`, `email`
* **Front-End:** HTML, CSS (Modo Claro/Escuro), JavaScript

### Como Rodar

**Opção 1: Executável Windows (Não precisa ter Python instalado)**
1. Acesse a aba [**Releases**](https://github.com/leuitikon/campus-room-scheduler/releases) no menu direito desta página e baixe o arquivo `CampusRoomScheduler.exe`.
2. Dê dois cliques no arquivo para abrir (se o Windows SmartScreen exibir um aviso, clique em **Mais informações** > **Executar assim mesmo**).
3. O navegador abrirá automaticamente em `http://127.0.0.1:5000` e criará o banco de dados local (`rooms.db`) ao lado do executável.

**Opção 2: Rodar pelo Código-Fonte (PyCharm / VS Code)**
1. Clique em **`<> Code`** > **`Download ZIP`** e extraia a pasta.
2. Abra a pasta no **PyCharm** ou **VS Code** (aceite criar o ambiente `.venv` se aparecer o aviso).
3. No terminal do editor, execute:
   ```bash
   pip install -r requirements.txt
   ```
   O envio por e-mail é opcional e precisa de um provedor SMTP. Configure estas variáveis antes de iniciar; `SMTP_HOST`, `SMTP_FROM_EMAIL`, usuário e senha ficam vazios por padrão:
   ```powershell
   $env:SMTP_HOST = ""
   $env:SMTP_PORT = "587"
   $env:SMTP_USERNAME = ""
   $env:SMTP_PASSWORD = ""
   $env:SMTP_FROM_EMAIL = ""
   $env:SMTP_USE_TLS = "true"
   python app.py
   ```
   Use as credenciais de um provedor SMTP de testes ou de uma conta de e-mail autorizada. Não envie credenciais reais ao repositório.
4. Acesse `http://127.0.0.1:5000` no navegador.

**Opção 3: Gerar o executável para Windows**
1. Em um terminal do Windows aberto na pasta do projeto, instale o aplicativo e as dependências de build:
   ```powershell
   python -m pip install -r requirements.txt
   python -m pip install pyinstaller
   ```
2. Empacote o aplicativo, os templates e os arquivos estáticos:
   ```powershell
   python -m PyInstaller --noconfirm --clean --onefile --name CampusRoomScheduler --add-data "templates;templates" --add-data "static;static" app.py
   ```
3. Encontre `CampusRoomScheduler.exe` dentro de `dist`. Na primeira execução, o executável cria `rooms.db` ao lado dele; não inclua um banco de desenvolvimento no build.

| Perfil | Usuário / ID | Senha |
| :--- | :--- | :--- |
| Admin / TI | `admin` | `admin123` |
| Professor | `12345` | `prof123` |
| Professor | `67890` | `prof123` |
