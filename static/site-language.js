(function () {
    const translations = {
        "Login - Classroom & Lab Booking System": "Entrar - Sistema de Reserva de Salas e Laboratórios",
        "Admin Panel - Room & IT Management": "Painel Administrativo - Salas e TI",
        "Room & Lab Search and Booking - Faculty Portal": "Busca e Reserva de Salas e Laboratórios - Portal Acadêmico",
        "🌙 Dark Mode": "🌙 Modo Escuro",
        "☀️ Light Mode": "☀️ Modo Claro",
        "Admin Panel": "Painel administrativo",
        "📊 Export Excel (.xlsx)": "📊 Exportar Excel (.xlsx)",
        "🔑 Change Password": "🔑 Alterar senha",
        "🏫 Room Search / Booking": "🏫 Buscar / reservar salas",
        "Logout": "Sair",
        "📥 Bulk Import (Excel .xlsx or .csv)": "📥 Importação em lote (Excel .xlsx ou .csv)",
        "⬇️ Download Users Template (.xlsx)": "⬇️ Baixar modelo de usuários (.xlsx)",
        "⬇️ Download Rooms Template (.xlsx)": "⬇️ Baixar modelo de salas (.xlsx)",
        "Import Professors / Users": "Importar professores / usuários",
        "Columns:": "Colunas:",
        "Import Users Spreadsheet": "Importar planilha de usuários",
        "Email": "E-mail",
        "email": "e-mail",
        "Save email": "Salvar e-mail",
        "Also send this alert by email": "Também enviar este alerta por e-mail",
        "Professor Email": "E-mail do professor",
        "Professor Directory": "Diretório de professores",
        "Import Rooms / Laboratories": "Importar salas / laboratórios",
        "Import Rooms Spreadsheet": "Importar planilha de salas",
        "📈 Room Utilization & Idleness Metrics": "📈 Uso e ociosidade das salas",
        "Shift": "Turno",
        "All Shifts": "Todos os turnos",
        "Morning": "Manhã",
        "Afternoon": "Tarde",
        "Evening": "Noite",
        "Block": "Bloco",
        "All Blocks": "Todos os blocos",
        "Floor": "Andar",
        "All Floors": "Todos os andares",
        "Month": "Mês",
        "All Months": "Todos os meses",
        "January": "Janeiro",
        "February": "Fevereiro",
        "March": "Março",
        "April": "Abril",
        "May": "Maio",
        "June": "Junho",
        "July": "Julho",
        "August": "Agosto",
        "September": "Setembro",
        "October": "Outubro",
        "November": "Novembro",
        "December": "Dezembro",
        "Update Analytics": "Atualizar análise",
        "Bookings in Scope": "Reservas no período",
        "Utilized Rooms": "Salas utilizadas",
        "Idle Rooms": "Salas ociosas",
        "Least Used Shift": "Turno menos utilizado",
        "Room": "Sala",
        "Block / Floor": "Bloco / andar",
        "Bookings": "Reservas",
        "Share %": "Participação %",
        "Classification": "Classificação",
        "📅 Daily Bookings": "📅 Reservas do dia",
        "View Date": "Ver data",
        "Schedule": "Horário",
        "Professor": "Professor",
        "Subject": "Disciplina",
        "Action": "Ação",
        "Cancel": "Cancelar",
        "No bookings recorded for this date.": "Nenhuma reserva registrada para esta data.",
        "🛠️ IT Support Tickets & Requests": "🛠️ Chamados e solicitações de TI",
        "Room / Date": "Sala / data",
        "Request": "Solicitação",
        "Status": "Status",
        "Actions": "Ações",
        "Pending": "Pendente",
        "Resolved": "Resolvido",
        "Resolve": "Resolver",
        "Delete": "Excluir",
        "No open technical tickets.": "Não há chamados técnicos abertos.",
        "🏫 Room & Laboratory Management": "🏫 Gerenciamento de salas e laboratórios",
        "Room Name": "Nome da sala",
        "Capacity": "Capacidade",
        "seats": "lugares",
        "Hardware / PCs": "Equipamentos / computadores",
        "Wi-Fi / Network": "Wi-Fi / rede",
        "Software (comma-separated)": "Software (separado por vírgulas)",
        "+ Add Room": "+ Adicionar sala",
        "Room / Block": "Sala / bloco",
        "Specs": "Especificações",
        "Software & Resources": "Software e recursos",
        "Maintenance": "Manutenção",
        "Cap.:": "Cap.:",
        "New resource...": "Novo recurso...",
        "Restricted": "Interditada",
        "Release Room": "Liberar sala",
        "Restriction reason...": "Motivo da interdição...",
        "Restrict": "Interditar",
        "Edit": "Editar",
        "Delete this room and all its bookings?": "Excluir esta sala e todas as suas reservas?",
        "👥 Registered Users": "👥 Usuários cadastrados",
        "Full name": "Nome completo",
        "Faculty ID / Username": "Matrícula / nome de usuário",
        "Initial password": "Senha inicial",
        "temporary password": "senha temporária",
        "Professor": "Professor",
        "Administrator": "Administrador",
        "+ Add User": "+ Adicionar usuário",
        "Name": "Nome",
        "ID / Username": "Matrícula / usuário",
        "Role": "Função",
        "Admin": "Admin",
        "Remove": "Remover",
        "Protected": "Protegido",
        "📢 Send Announcement / Alert": "📢 Enviar comunicado / alerta",
        "Recipient": "Destinatário",
        "All Professors": "Todos os professores",
        "Alert Title": "Título do alerta",
        "Message": "Mensagem",
        "Send Alert": "Enviar alerta",
        "🛡️ System Audit Trail Logs": "🛡️ Registro de auditoria do sistema",
        "Filter logs by actor, category, or details...": "Filtrar registros por responsável, categoria ou detalhes...",
        "Timestamp": "Data e hora",
        "Actor": "Responsável",
        "Category": "Categoria",
        "Details": "Detalhes",
        "No administrative actions recorded yet.": "Nenhuma ação administrativa registrada.",
        "Edit Room": "Editar sala",
        "Save Changes": "Salvar alterações",
        "🔑 Change My Password": "🔑 Alterar minha senha",
        "Current Password": "Senha atual",
        "New Password": "Nova senha",
        "Confirm New Password": "Confirmar nova senha",
        "Save New Password": "Salvar nova senha",
        "Room Booking": "Reserva de salas",
        "Academic & Administrative Portal Access": "Acesso ao portal acadêmico e administrativo",
        "Faculty ID (Professor) or Username (Admin)": "Matrícula (professor) ou usuário (administrador)",
        "e.g., 12345 or admin": "ex.: 12345 ou admin",
        "Password": "Senha",
        "Enter your password": "Digite sua senha",
        "Sign In": "Entrar",
        "Default demo accounts:": "Contas de demonstração:",
        "Professor:": "Professor:",
        "Password:": "Senha:",
        "Administrator:": "Administrador:",
        "Logged in as:": "Conectado como:",
        "🔔 Notifications": "🔔 Notificações",
        "My Bookings": "Minhas reservas",
        "📄 Download Class Schedule PDF": "📄 Baixar PDF da programação de aulas",
        "My IT Tickets": "Meus chamados de TI",
        "Secretariat Requests": "Solicitações à secretaria",
        "🔑 Change Password": "🔑 Alterar senha",
        "Attention,": "Atenção,",
        "A room where you have a scheduled class has been restricted by IT/Administration.": "Uma sala com aula agendada foi interditada pela equipe de TI/administração.",
        "View Details in Notification Center": "Ver detalhes na central de notificações",
        "Room & Lab Search and Booking": "Busca e reserva de salas e laboratórios",
        "Viewing:": "Exibindo:",
        "Total Rooms": "Total de salas",
        "Available Today": "Disponíveis hoje",
        "Daily Occupancy": "Ocupação do dia",
        "Class Date": "Data da aula",
        "Block / Building": "Bloco / edifício",
        "All Blocks": "Todos os blocos",
        "Room / Lab": "Sala / laboratório",
        "All Rooms / Labs": "Todas as salas / laboratórios",
        "Software or Equipment": "Software ou equipamento",
        "e.g., vscode, MySQL...": "ex.: vscode, MySQL...",
        "Minimum Capacity": "Capacidade mínima",
        "e.g., 30": "ex.: 30",
        "Day of Week:": "Dia da semana:",
        "View Full Week (Mon to Sat)": "Ver semana completa (seg. a sáb.)",
        "Show only available rooms on this date": "Mostrar somente salas disponíveis nesta data",
        "Show only booked rooms on this date": "Mostrar somente salas reservadas nesta data",
        "Clear Filters": "Limpar filtros",
        "Filter Rooms": "Filtrar salas",
        "Weekly Room Availability & Schedule Overview (Monday to Saturday)": "Disponibilidade e horários da semana (segunda a sábado)",
        "Under Maintenance": "Em manutenção",
        "Available": "Disponível",
        "Room Restricted by IT:": "Sala interditada pela equipe de TI:",
        "Capacity:": "Capacidade:",
        "Hardware:": "Equipamentos:",
        "Wi-Fi / Network:": "Wi-Fi / rede:",
        "Request Software / Report Issue to IT": "Solicitar software / informar problema à TI",
        "No classes scheduled on this day.": "Nenhuma aula agendada para este dia.",
        "Room Unavailable (Under Maintenance)": "Sala indisponível (em manutenção)",
        "Day of Week to Book": "Dia da semana da reserva",
        "Shift & Duration (45 min/class)": "Turno e duração (45 min/aula)",
        "Select an assigned subject...": "Selecione uma disciplina cadastrada...",
        "No subjects are assigned yet. Submit a request to the secretariat to add one.": "Ainda não há disciplinas cadastradas. Envie uma solicitação à secretaria para adicionar uma.",
        "Request type": "Tipo de solicitação",
        "Add a subject to my list": "Adicionar uma disciplina à minha lista",
        "Other": "Outro",
        "Other account adjustment": "Outro ajuste cadastral",
        "Subject to add": "Disciplina a adicionar",
        "(required for subject requests)": "(obrigatória para solicitações de disciplina)",
        "Describe the change you need": "Descreva a alteração necessária",
        "Send Request to Secretariat": "Enviar solicitação à secretaria",
        "My Requests": "Minhas solicitações",
        "Add subject": "Adicionar disciplina",
        "Other adjustment": "Outro ajuste",
        "You have not sent any requests yet.": "Você ainda não enviou solicitações.",
        "Subjects": "Disciplinas",
        "(one per line)": "(uma por linha)",
        "e.g., Database Systems\nPython Programming": "ex.: Banco de Dados\nProgramação Python",
        "Save subjects": "Salvar disciplinas",
        "📨 Secretariat Requests": "📨 Solicitações à secretaria",
        "No secretariat requests yet.": "Nenhuma solicitação à secretaria.",
        "Subject:": "Disciplina:",
        "📨 Subject assignment request": "📨 Solicitação para cadastro de disciplina",
        "📨 Account adjustment request": "📨 Solicitação de ajuste cadastral",
        "Subject assignment request": "Solicitação para cadastrar disciplina",
        "Account adjustment request": "Solicitação de ajuste cadastral",
        "Only professors can submit secretariat requests.": "Somente professores podem enviar solicitações à secretaria.",
        "Please select a valid request type.": "Selecione um tipo de solicitação válido.",
        "Please provide a message (up to 2000 characters) and a subject up to 120 characters.": "Informe uma mensagem (até 2000 caracteres) e uma disciplina com até 120 caracteres.",
        "Enter the subject you would like added.": "Informe a disciplina que deseja adicionar.",
        "Request sent to academic administration. Track it under 'Secretariat Requests'.": "Solicitação enviada à secretaria. Acompanhe em 'Solicitações à secretaria'.",
        "Subjects can only be assigned to an existing professor.": "Só é possível atribuir disciplinas a um professor existente.",
        "The subject list is too long. Use one subject per line.": "A lista de disciplinas é muito longa. Use uma disciplina por linha.",
        "Each subject must be 120 characters or fewer.": "Cada disciplina deve ter no máximo 120 caracteres.",
        "Secretariat request not found.": "Solicitação à secretaria não encontrada.",
        "Secretariat request deleted.": "Solicitação à secretaria excluída.",
        "Secretariat request marked as resolved.": "Solicitação à secretaria marcada como resolvida.",
        "This secretariat request is already resolved.": "Esta solicitação à secretaria já foi resolvida.",
        "Please choose a valid request action.": "Escolha uma ação válida para a solicitação.",
        "Select shift and number of classes...": "Selecione o turno e a quantidade de aulas...",
        "Morning — 3 classes (08:00 - 10:30)": "Manhã — 3 aulas (08:00 - 10:30)",
        "Morning — 4 classes (08:00 - 11:15)": "Manhã — 4 aulas (08:00 - 11:15)",
        "Afternoon — 3 classes (13:30 - 16:00)": "Tarde — 3 aulas (13:30 - 16:00)",
        "Afternoon — 4 classes (13:30 - 16:45)": "Tarde — 4 aulas (13:30 - 16:45)",
        "Evening — 3 classes (19:00 - 22:00)": "Noite — 3 aulas (19:00 - 22:00)",
        "Evening — 4 classes (19:00 - 22:45)": "Noite — 4 aulas (19:00 - 22:45)",
        "Morning — 3 classes (08:00 - 10:30) — [Shift already booked]": "Manhã — 3 aulas (08:00 - 10:30) — [Turno já reservado]",
        "Morning — 4 classes (08:00 - 11:15) — [Shift already booked]": "Manhã — 4 aulas (08:00 - 11:15) — [Turno já reservado]",
        "Afternoon — 3 classes (13:30 - 16:00) — [Shift already booked]": "Tarde — 3 aulas (13:30 - 16:00) — [Turno já reservado]",
        "Afternoon — 4 classes (13:30 - 16:45) — [Shift already booked]": "Tarde — 4 aulas (13:30 - 16:45) — [Turno já reservado]",
        "Evening — 3 classes (19:00 - 22:00) — [Shift already booked]": "Noite — 3 aulas (19:00 - 22:00) — [Turno já reservado]",
        "Evening — 4 classes (19:00 - 22:45) — [Shift already booked]": "Noite — 4 aulas (19:00 - 22:45) — [Turno já reservado]",
        "Morning — 3 classes (08:00 - 10:30) — [Time has passed]": "Manhã — 3 aulas (08:00 - 10:30) — [Horário encerrado]",
        "Morning — 4 classes (08:00 - 11:15) — [Time has passed]": "Manhã — 4 aulas (08:00 - 11:15) — [Horário encerrado]",
        "Afternoon — 3 classes (13:30 - 16:00) — [Time has passed]": "Tarde — 3 aulas (13:30 - 16:00) — [Horário encerrado]",
        "Afternoon — 4 classes (13:30 - 16:45) — [Time has passed]": "Tarde — 4 aulas (13:30 - 16:45) — [Horário encerrado]",
        "Evening — 3 classes (19:00 - 22:00) — [Time has passed]": "Noite — 3 aulas (19:00 - 22:00) — [Horário encerrado]",
        "Evening — 4 classes (19:00 - 22:45) — [Time has passed]": "Noite — 4 aulas (19:00 - 22:45) — [Horário encerrado]",
        "Book for next week as well (2 consecutive weeks)": "Reservar também para a próxima semana (2 semanas consecutivas)",
        "Course / Subject Name": "Nome da disciplina",
        "e.g., Database Systems, Python Programming...": "ex.: Banco de Dados, Programação Python...",
        "Confirm Booking under ID": "Confirmar reserva para a matrícula",
        "No rooms found matching these filters.": "Nenhuma sala encontrada com esses filtros.",
        "🔔 Notification Center & History": "🔔 Central de notificações e histórico",
        "All": "Todas",
        "Unread": "Não lidas",
        "Restrictions & Notices": "Restrições e avisos",
        "Mark all as read": "Marcar todas como lidas",
        "Read": "Lida",
        "✓ Read (History)": "✓ Lida (histórico)",
        "New": "Nova",
        "Mark as read": "Marcar como lida",
        "No notifications in your history yet.": "Você ainda não tem notificações no histórico.",
        "My IT Support Tickets & Requests": "Meus chamados e solicitações de TI",
        "You do not have any scheduled bookings yet.": "Você ainda não tem reservas agendadas.",
        "Pending": "Pendente",
        "You have not submitted any requests to IT yet.": "Você ainda não enviou solicitações para a equipe de TI.",
        "IT Support Channel": "Canal de suporte de TI",
        "Request Type": "Tipo de solicitação",
        "Software Installation": "Instalação de software",
        "Technical Issue": "Problema técnico",
        "Software or Issue Summary": "Resumo do software ou problema",
        "Details for the IT Team": "Detalhes para a equipe de TI",
        "Submit Request to IT": "Enviar solicitação para TI",
        "Choose file": "Selecionar arquivo",
        "No file selected": "Nenhum arquivo selecionado",
        "Checking availability...": "Verificando disponibilidade...",
        "Availability could not be refreshed. Change the date to try again.": "Não foi possível atualizar a disponibilidade. Altere a data e tente novamente.",
        "Shift already booked": "Turno já reservado",
        "Time has passed": "Horário encerrado",
        "Booking 2 weeks:": "Reserva por 2 semanas:",
        "Single day only:": "Somente neste dia:",
        "and next": "e na próxima",
        "Monday": "segunda-feira",
        "Tuesday": "terça-feira",
        "Wednesday": "quarta-feira",
        "Thursday": "quinta-feira",
        "Friday": "sexta-feira",
        "Saturday": "sábado",
        "Sunday": "domingo",
        "Mon": "Seg",
        "Tue": "Ter",
        "Wed": "Qua",
        "Thu": "Qui",
        "Fri": "Sex",
        "Sat": "Sáb",
        "Sun": "Dom",
        "Please log in to access the system.": "Faça login para acessar o sistema.",
        "Restricted access: only administrators can access this area.": "Acesso restrito: somente administradores podem acessar esta área.",
        "Invalid ID/Username or password.": "Matrícula/usuário ou senha inválidos.",
        "Please fill in all fields to change your password.": "Preencha todos os campos para alterar sua senha.",
        "New password and confirmation do not match.": "A nova senha e a confirmação não correspondem.",
        "The new password must be at least 4 characters long.": "A nova senha deve ter pelo menos 4 caracteres.",
        "The new password must be different from your current password.": "A nova senha deve ser diferente da senha atual.",
        "Current password is incorrect.": "A senha atual está incorreta.",
        "Your password has been updated successfully!": "Sua senha foi alterada com sucesso!",
        "Please select a valid schedule and enter the course/subject name.": "Selecione um horário válido e informe o nome da disciplina.",
        "Room not found.": "Sala não encontrada.",
        "Booking canceled successfully.": "Reserva cancelada com sucesso.",
        "You do not have permission to cancel another professor's booking.": "Você não tem permissão para cancelar a reserva de outro professor.",
        "Please fill in all fields for the IT support request.": "Preencha todos os campos da solicitação de suporte de TI.",
        "Please select an .xlsx or .csv file to import.": "Selecione um arquivo .xlsx ou .csv para importar.",
        "Invalid template type.": "Tipo de modelo inválido.",
        "Please fill in all required fields for the new room.": "Preencha todos os campos obrigatórios para a nova sala.",
        "Please fill in Full Name, ID/Username, and Password to register the user.": "Preencha nome completo, matrícula/usuário e senha para cadastrar a pessoa.",
        "Ticket removed.": "Chamado removido.",
        "Room and its bookings were removed.": "Sala e suas reservas foram removidas.",
        "No bookings scheduled": "Sem reservas agendadas",
        "Morning (08:00 - 10:30) booked": "Manhã (08:00 - 10:30) reservada",
        "Morning (08:00 - 11:15) booked": "Manhã (08:00 - 11:15) reservada",
        "Afternoon (13:30 - 16:00) booked": "Tarde (13:30 - 16:00) reservada",
        "Afternoon (13:30 - 16:45) booked": "Tarde (13:30 - 16:45) reservada",
        "Evening (19:00 - 22:00) booked": "Noite (19:00 - 22:00) reservada",
        "Evening (19:00 - 22:45) booked": "Noite (19:00 - 22:45) reservada",
        "Unused (0%)": "Ociosa (0%)",
        "Most Booked": "Mais reservada",
        "Least Booked": "Menos reservada",
        "Moderate Usage": "Uso moderado",
        "Booking blocked:": "Reserva bloqueada:",
        "Schedule expired:": "Horário expirado:",
        "Conflict in ": "Conflito em ",
        "2-week recurring booking confirmed in ": "Reserva recorrente de 2 semanas confirmada em ",
        "Booking confirmed in ": "Reserva confirmada em ",
        "Request sent to IT (": "Solicitação enviada à equipe de TI (",
        "Error reading spreadsheet:": "Erro ao ler a planilha:",
        "Alert sent successfully to ": "Alerta enviado com sucesso para ",
        "Invalid user headers. Required columns:": "Cabeçalhos de usuário inválidos. Colunas obrigatórias:",
        "Invalid room headers. Required columns:": "Cabeçalhos de sala inválidos. Colunas obrigatórias:",
        "Blue Block": "Bloco Azul",
        "Red Block": "Bloco Vermelho",
        "Beige Block": "Bloco Bege",
        "Ground Floor": "Térreo",
        "1st Floor": "1º andar",
        "2nd Floor": "2º andar",
        "Schedule on": "Horário de",
        "Please enter both a title and a message for the alert.": "Informe o título e a mensagem do alerta."
    };

    const alertPrefixes = [
        ["2-week recurring booking confirmed in ", "Reserva recorrente de 2 semanas confirmada em "],
        ["Booking confirmed in ", "Reserva confirmada em "],
        ["Booking blocked:", "Reserva bloqueada:"],
        ["Schedule expired:", "Horário expirado:"],
        ["Conflict in ", "Conflito em "],
        ["Request sent to IT (", "Solicitação enviada à equipe de TI ("],
        ["Error reading spreadsheet:", "Erro ao ler a planilha:"],
        ["Alert sent successfully to ", "Alerta enviado com sucesso para "],
        ["Invalid user headers. Required columns:", "Cabeçalhos de usuário inválidos. Colunas obrigatórias:"],
        ["Invalid room headers. Required columns:", "Cabeçalhos de sala inválidos. Colunas obrigatórias:"]
    ];

    const reverseTranslations = Object.fromEntries(
        Object.entries(translations).map(([english, portuguese]) => [portuguese, english])
    );
    const languageKey = "room_system_language";
    let language = localStorage.getItem(languageKey) === "pt" ? "pt" : "en";

    function translateText(text) {
        const dictionary = language === "pt" ? translations : reverseTranslations;
        return dictionary[text] || text;
    }

    function translateAlertText(text) {
        const prefixes = language === "pt"
            ? alertPrefixes
            : alertPrefixes.map(([english, portuguese]) => [portuguese, english]);
        for (const [source, target] of prefixes) {
            if (text.startsWith(source)) return `${target}${text.slice(source.length)}`;
        }
        return translateText(text);
    }

    function translatePage() {
        document.documentElement.lang = language === "pt" ? "pt-BR" : "en";
        document.title = translateText(document.title);

        document.querySelectorAll("[data-en][data-pt]").forEach(element => {
            const label = language === "pt" ? element.dataset.pt : element.dataset.en;
            if (element.textContent !== label) element.textContent = label;
        });

        const walker = document.createTreeWalker(document.body, NodeFilter.SHOW_TEXT);
        let node;
        while ((node = walker.nextNode())) {
            if (node.parentElement.closest("script, style, textarea, code, pre")) continue;
            const original = node.nodeValue;
            const trimmed = original.trim();
            if (!trimmed) continue;

            const translated = node.parentElement.closest(".alert")
                ? translateAlertText(trimmed)
                : translateText(trimmed);
            if (translated !== trimmed) {
                const start = original.indexOf(trimmed);
                node.nodeValue = `${original.slice(0, start)}${translated}${original.slice(start + trimmed.length)}`;
            }
        }

        document.querySelectorAll("[placeholder], [title], [aria-label]").forEach(element => {
            ["placeholder", "title", "aria-label"].forEach(attribute => {
                if (element.hasAttribute(attribute)) {
                    element.setAttribute(attribute, translateText(element.getAttribute(attribute)));
                }
            });
        });

        document.querySelectorAll(".select-booking-day option[data-day]").forEach(option => {
            const label = `${translateText(option.dataset.day)} (${option.dataset.shortDate})`;
            if (option.textContent !== label) option.textContent = label;
        });

        document.querySelectorAll(".analysis-filter-description").forEach(element => {
            const label = element.textContent.split(" • ").map(part => {
                const match = part.match(/^([^:]+): (.*)$/);
                return match
                    ? `${translateText(match[1])}: ${translateText(match[2])}`
                    : translateText(part);
            }).join(" • ");
            if (element.textContent !== label) element.textContent = label;
        });

        document.querySelectorAll(".booking-status-label").forEach(element => {
            const current = element.textContent.trim();
            const sourceSuffix = language === "pt" ? " booked" : " reservados";
            if (!current.endsWith(sourceSuffix)) return;

            const shifts = current.slice(0, -sourceSuffix.length).split(", ").map(shift => {
                const match = shift.match(/^([^()]+) (\(.+\))$/);
                return match ? `${translateText(match[1])} ${match[2]}` : shift;
            });
            const suffix = language === "pt" ? " reservados" : " booked";
            const label = `${shifts.join(", ")}${suffix}`;
            if (element.textContent !== label) element.textContent = label;
        });

        const languageButton = document.getElementById("btn-language");
        if (languageButton) {
            const label = language === "pt" ? "English" : "Português";
            if (languageButton.textContent !== label) languageButton.textContent = label;
            languageButton.setAttribute("aria-label", language === "pt" ? "Mudar para inglês" : "Switch to Portuguese");
        }

        document.querySelectorAll(".file-input-native").forEach(input => {
            const fileName = input.parentElement.querySelector(".file-name");
            const label = translateText("No file selected");
            if (fileName && input.files.length === 0 && fileName.textContent !== label) {
                fileName.textContent = label;
            }
        });
    }

    window.siteTranslateText = translateText;
    window.toggleSiteLanguage = function () {
        language = language === "pt" ? "en" : "pt";
        localStorage.setItem(languageKey, language);
        translatePage();
        document.dispatchEvent(new CustomEvent("site-language-changed"));
    };

    document.addEventListener("change", event => {
        if (!event.target.matches(".file-input-native")) return;
        const fileName = event.target.parentElement.querySelector(".file-name");
        if (fileName) {
            fileName.textContent = event.target.files.length
                ? event.target.files[0].name
                : translateText("No file selected");
        }
    });

    translatePage();
    new MutationObserver(translatePage).observe(document.body, {
        childList: true,
        characterData: true,
        subtree: true
    });
})();
