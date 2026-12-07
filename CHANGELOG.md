# Version History / Histórico de Versões

[English](#english) | [Português (Brasil)](#português-brasil)

## English

> Entries through v4.5 record the project's previously supplied history. Versions v4.6–v4.9 describe changes saved in this workspace and do not represent a published release.

### v1.0 — System Foundation, Authentication, and Booking Engine

Initial web application replacing manual room scheduling with a centralized database and conflict prevention.

- **Relational database (`salas.db`):** created the user, room, and booking tables. Users have administrator or professor roles; bookings store the room, ISO date, shift, schedule, professor ID, name, and subject. Added initial test accounts `admin`, `12345`, and `67890`.
- **Room catalog and floor detection:** automatically registered nine rooms across the Blue, Red, and Beige buildings, including capacity, hardware, Wi-Fi, and JSON-formatted resources. `obter_andar()` detects the ground, first, or second floor from the room number.
- **Schedule and conflict prevention (`HORARIOS_OPCOES`):** modeled morning, afternoon, and evening shifts with three or four 45-minute classes. The `/reservar` route prevents duplicate bookings for the same room, date, and shift.
- **Access control:** added the login page (`templates/login.html`) and `@login_required` and `@admin_required` decorators to protect professor and administrative routes.

### v1.5 — Smart Filters, Weekly View, and Professor Experience

Expanded the professor interface (`templates/index.html`) to make it easier to find rooms suited to each class.

- **Normalized search (`normalizar_texto`):** ignores accents, spaces, hyphens, and punctuation when searching software and equipment; supports multiple terms and `<datalist>` suggestions.
- **Cascading filters (`CATALOGO_SALAS`):** dynamically synchronizes building, floor, and room filters, with minimum capacity and date availability options.
- **Weekday navigation and weekly view:** provides Monday-to-Saturday shortcuts calculated from the selected date (`obter_dias_semana_da_data`) and a `visao_semanal=1` matrix showing room availability across the week.
- **Two-week recurring bookings:** can also book the following week, with a JavaScript date preview (`somarSeteDias`) and conflict validation for both dates before saving.
- **“My Bookings” modal:** lets professors view and cancel their bookings. Professor IDs are shown only to administrators.

### v2.0 — Full Administration Panel and Direct IT Support

Introduced the administration center (`templates/admin.html`) and a technical support channel between professors and IT.

- **Room and resource management:** forms to create and edit room names, buildings, capacity, hardware, and Wi-Fi; dynamic software and equipment tags through `/admin/adicionar_recurso` and `/admin/remover_recurso`. Deleting a room also removes its related bookings and tickets.
- **IT support tickets (`chamados_ti`):** professors can request software installation or report a technical issue. Administrators can resolve or delete tickets.
- **Booking oversight:** administrators can filter all bookings by date, view professor IDs, and cancel any booking.

### v2.5 — Maintenance Mode, Ticket Tracking, and User Management

Completed the operational workflow between administration, IT, and professors.

- **Room maintenance mode:** added `em_manutencao` and `motivo_manutencao` columns with automatic `PRAGMA table_info` / `ALTER TABLE` migration for existing databases.
- **Visual and booking restrictions:** rooms under maintenance are highlighted in amber with an explanatory banner, and booking is disabled. Administrators can restrict or reopen rooms from room management or a pending IT ticket.
- **“My IT Tickets”:** professors can view their request history and current status in a dedicated modal.
- **User management:** `/admin/novo_usuario` and `/admin/excluir_usuario` allow administrators to create and remove professor or administrator accounts while protecting the primary admin account and the logged-in user.

### v3.0 — Multi-Sheet Excel Reports (`.xlsx`)

Replaced basic CSV export with a formatted Excel workbook containing three worksheets.

- **Usage and idle-room indicators:** room, building, floor, capacity, operational status, booking totals, selection percentage, hardware, Wi-Fi, and resources.
- **Complete booking history:** date, weekday, room, building, shift, schedule, professor, ID, and subject.
- **IT tickets and requests:** software requests and technical issues with their status.
- **Automatic formatting (`preencher_aba_excel`):** title banner, styled blue headers, zebra striping, borders, frozen pane at `A3`, AutoFilter, and automatic column sizing.

### v3.5 — Filtered Usage Analytics and Notification Center

Added more detailed management analytics and persistent messaging and alerts.

- **Filtered analytics:** filter by shift, building, and floor; calculate room selection percentages and classify rooms as Most Selected, Intermediate Use, Least Selected, or Not Selected (0%). Includes the overall used-versus-idle rate.
- **Notification center (`notificacoes`):** stores individual or global (`TODOS`) messages with per-user read status.
- **Maintenance alerts:** when a room is restricted, future bookings are checked and affected professors receive an urgent notification; professors are also notified when the room reopens.
- **IT notifications:** professors involved are notified when an IT ticket is completed.
- **Booking attempt history:** successful and rejected bookings (conflict or maintenance) are recorded with date and time.
- **Administrative announcements:** `/admin/enviar_alerta` sends announcements to everyone or to a specific professor ID.
- **Asynchronous read status:** notification tabs filter all, unread, maintenance and announcements, or bookings. Endpoints mark one or all notifications as read without reloading the page.

### v3.6 — Administration UI Refinements and IDE Compatibility

- **Administrative labels:** simplified room creation and editing labels.
- **Dynamic HTML attributes:** moved Jinja expressions out of `<option>` and `style=""` attributes into `data-selected` and `data-width` attributes initialized by JavaScript, avoiding false HTML5/CSS3 syntax warnings in PyCharm.

### v4.0 — Final Updates

- **Reserved-room filter:** added `apenas_reservadas`, which automatically switches off `apenas_livres` and is preserved during weekday navigation and in the weekly grid.
- **Expired schedule blocking:** added backend validation (`horario_ja_passou()`) and frontend validation (`horarioJaPassouJS`) for past dates and shifts whose start time has passed.
- **Consolidated application modules:** authentication, smart search, weekly view, recurring bookings, notifications, IT support, maintenance, administration, analytics, Excel reports, and light/dark themes.

### v4.5 — Languages, Validation, and Booking Availability

- **English and Portuguese:** added Portuguese and English interface languages.
- **Minimum capacity:** prevented negative values; the minimum is now one.
- **Date-aware availability:** changing the date filter refreshes the selected room's current bookings and marks occupied shifts, instead of relying on stale page data.
- **Server-side validation:** the backend continues to reject conflicting booking attempts.

### v4.6 — Guided Imports and Spreadsheet Reports

- **Examples beside import forms:** added spreadsheet example downloads for importing professors/users and rooms/labs.
- **Import templates:** organized columns to match the expected formats; the user template includes a temporary password and professor subjects.
- **Professor imports:** supports comma-separated subjects in `.xlsx` and `.csv` files while retaining compatibility with previously accepted formats.
- **Room imports:** supports comma-separated resources and provides a matching template.
- **Separate import and export areas:** import examples are located beside their forms, not mixed with report exports.
- **Administrative notifications:** refined English and Portuguese translations.

### v4.7 — Professor Schedule PDF

- **PDF download in “My Bookings”:** added a button inside the professor's bookings modal.
- **Authenticated PDF:** includes upcoming bookings for the signed-in professor only, with subject, room/building, professor, shift, date, and schedule.
- **Language support:** headings, weekdays, and dates follow the selected interface language.
- **Library:** added ReportLab to `requirements.txt`.

### v4.8 — Monthly Analytics

- **Monthly administration filter:** lets administrators review bookings, room usage, and the least-used shift by month.
- **“All Months” option:** selected by default to retain the full historical view; month names appear in a dropdown.
- **Consistent filters:** preserves the selected month when refreshing analytics and includes it in the report description.

### v4.9 — Professor Emails and SMTP Announcements

- **User email addresses:** added email fields to create and update professor accounts; valid addresses are required for new accounts and imports.
- **Database migration:** adds the email column to existing databases without removing existing data. Existing professors remain without an address until administration adds one.
- **Imports and examples:** the user spreadsheet template includes an `email` column, and imports reject missing or invalid addresses.
- **Excel export:** added a professor directory and professor email addresses in booking history, for five worksheets total.
- **Email announcements:** added an optional email copy for announcements to a selected professor or all professors. Each message is sent separately to avoid exposing other recipients' addresses.
- **SMTP configuration:** host, port, username, password, sender, and TLS are configured through environment variables. Host, username, password, and sender default to blank; no test service or credentials are embedded in the code.
- **Windows executable:** opens the local app in a browser, keeps `rooms.db` beside the executable, and runs without Flask's debug reloader by default. The development database is not bundled.
- **Explicit delivery failures:** in-app announcements remain recorded if SMTP is unconfigured or delivery fails, and the admin panel reports that the email was not sent.
- **Visual refinements:** email fields match other form controls; file selectors and buttons in the import forms are aligned despite help-text height differences.

## Português (Brasil)

> As entradas até a v4.5 registram o histórico anterior fornecido para o projeto. As versões v4.6–v4.9 descrevem alterações salvas neste workspace e não representam uma release publicada.

### v1.0 — Fundação do Sistema, Autenticação e Motor de Reservas

Aplicação web inicial que substitui o agendamento manual de salas por um banco de dados centralizado com prevenção de conflitos.

- **Banco de dados relacional (`salas.db`):** criação das tabelas de usuários, salas e reservas. Usuários têm perfil de administrador ou professor; reservas guardam sala, data ISO, turno, horário, matrícula, nome e disciplina. Inclusão das contas de teste iniciais `admin`, `12345` e `67890`.
- **Catálogo e identificação de andares:** cadastro automático de nove ambientes entre os blocos Azul, Vermelho e Bege, incluindo capacidade, hardware, Wi-Fi e recursos em JSON. A função `obter_andar()` identifica o Térreo, 1º ou 2º Andar pela numeração da sala.
- **Grade horária e prevenção de conflitos (`HORARIOS_OPCOES`):** modelagem dos turnos Manhã, Tarde e Noturno, com opções de três ou quatro aulas de 45 minutos. A rota `/reservar` impede reservas duplicadas para a mesma sala, data e turno.
- **Controle de acesso:** criação da tela de login (`templates/login.html`) e dos decoradores `@login_required` e `@admin_required` para proteger as rotas de professores e administradores.

### v1.5 — Filtros Inteligentes, Visão Semanal e Experiência do Professor

Expansão da interface do professor (`templates/index.html`) para facilitar a busca de salas adequadas para cada aula.

- **Busca normalizada (`normalizar_texto`):** ignora acentos, espaços, hífens e pontuação ao pesquisar softwares e equipamentos; aceita vários termos e oferece sugestões via `<datalist>`.
- **Filtros em cascata (`CATALOGO_SALAS`):** sincronização dinâmica dos filtros de bloco, andar e sala, com opções de capacidade mínima e disponibilidade na data.
- **Navegação semanal:** atalhos de segunda a sábado calculados a partir da data selecionada (`obter_dias_semana_da_data`) e matriz `visao_semanal=1` com a disponibilidade das salas ao longo da semana.
- **Reserva recorrente por duas semanas:** permite reservar também para a semana seguinte, com prévia de datas em JavaScript (`somarSeteDias`) e validação de conflitos para as duas datas antes de salvar.
- **Modal “Minhas Reservas”:** permite ao professor consultar e cancelar suas reservas. A matrícula fica visível apenas para administradores.

### v2.0 — Painel Administrativo Completo e Canal Direto com a TI

Criação do painel administrativo (`templates/admin.html`) e de um canal de suporte técnico entre professores e TI.

- **Gerenciamento de salas e recursos:** formulários para cadastrar e editar nome, bloco, capacidade, hardware e Wi-Fi; gerenciamento dinâmico de tags de softwares e equipamentos pelas rotas `/admin/adicionar_recurso` e `/admin/remover_recurso`. A exclusão de uma sala também remove reservas e chamados vinculados.
- **Chamados de TI (`chamados_ti`):** professores podem solicitar a instalação de um software ou relatar problemas técnicos. Administradores podem concluir ou excluir chamados.
- **Controle de reservas:** administradores podem filtrar reservas por data, visualizar a matrícula do professor e cancelar qualquer reserva.

### v2.5 — Modo “Em Manutenção”, Acompanhamento de Chamados e Gestão de Usuários

Conclusão do fluxo operacional entre Administração, TI e professores.

- **Modo de manutenção:** inclusão das colunas `em_manutencao` e `motivo_manutencao`, com migração automática via `PRAGMA table_info` / `ALTER TABLE` para preservar bancos existentes.
- **Bloqueio visual e funcional:** salas em manutenção recebem destaque âmbar e um banner explicativo, e não podem ser reservadas. Administradores podem interditar ou liberar salas pelo gerenciamento ou por um chamado pendente de TI.
- **“Meus Chamados TI”:** professores podem consultar o histórico de solicitações e o status atual em um modal dedicado.
- **Gestão de usuários:** as rotas `/admin/novo_usuario` e `/admin/excluir_usuario` permitem criar e excluir contas de professores ou administradores, protegendo a conta principal de admin e o usuário conectado.

### v3.0 — Relatórios Excel Multi-Abas (`.xlsx`)

Substituição da exportação simples em CSV por uma pasta de trabalho Excel formatada com três planilhas.

- **Indicadores de uso e ociosidade:** sala, bloco, andar, capacidade, status operacional, total de reservas, percentual de escolha, hardware, Wi-Fi e recursos.
- **Histórico completo de reservas:** data, dia da semana, sala, bloco, turno, horário, professor, matrícula e disciplina.
- **Chamados e solicitações da TI:** pedidos de software e ocorrências técnicas com seus status.
- **Formatação automática (`preencher_aba_excel`):** banner de título, cabeçalho azul estilizado, linhas zebradas, bordas, painel congelado em `A3`, AutoFiltro e largura automática das colunas.

### v3.5 — Indicadores por Filtro e Central de Notificações

Inclusão de indicadores gerenciais mais detalhados e de um histórico persistente de mensagens e alertas.

- **Indicadores filtrados:** filtros por turno, bloco e andar; cálculo do percentual de escolha e classificação das salas como Mais Escolhida, Uso Intermediário, Menos Escolhida ou Não Escolhida (0%). Inclui o percentual geral de salas utilizadas e ociosas.
- **Central de notificações (`notificacoes`):** armazena mensagens individuais ou globais (`TODOS`), com controle de leitura por usuário.
- **Alertas de manutenção:** ao interditar uma sala, as reservas futuras são verificadas e os professores afetados recebem um aviso urgente; eles também são notificados quando a sala é liberada.
- **Notificações da TI:** professores envolvidos recebem um aviso quando um chamado é concluído.
- **Histórico de tentativas de reserva:** reservas confirmadas e recusadas por conflito ou manutenção são registradas com data e hora.
- **Comunicados administrativos:** a rota `/admin/enviar_alerta` envia avisos para todos ou para uma matrícula específica.
- **Leitura assíncrona:** filtros de notificações para todas, não lidas, interdições e avisos ou reservas. Endpoints permitem marcar uma ou todas como lidas sem recarregar a página.

### v3.6 — Refinamentos da Interface Administrativa e Compatibilidade com IDEs

- **Rótulos administrativos:** simplificação dos textos de criação e edição de salas.
- **Atributos dinâmicos no HTML:** remoção de expressões Jinja de atributos `<option>` e `style=""`, substituídas por `data-selected` e `data-width` inicializados via JavaScript, evitando falsos alertas de sintaxe HTML5/CSS3 no PyCharm.

### v4.0 — Últimas Atualizações

- **Filtro de salas reservadas:** inclusão de `apenas_reservadas`, que desativa automaticamente `apenas_livres` e é preservado na navegação por dias da semana e na grade semanal.
- **Bloqueio de horários expirados:** validação no back-end (`horario_ja_passou()`) e no front-end (`horarioJaPassouJS`) para datas passadas e turnos cujo horário de início já passou.
- **Módulos consolidados:** autenticação, busca inteligente, visão semanal, reservas recorrentes, notificações, chamados de TI, manutenção, administração, analytics, relatórios Excel e temas claro/escuro.

### v4.5 — Idiomas, Validações e Disponibilidade das Reservas

- **Português e inglês:** inclusão das duas opções de idioma na interface.
- **Capacidade mínima:** correção para impedir valores negativos; o mínimo agora é um.
- **Disponibilidade por data:** ao mudar o filtro de data, o formulário atualiza as reservas da sala e mostra os turnos ocupados, em vez de depender de dados antigos carregados na página.
- **Validação no servidor:** o back-end continua recusando tentativas de reserva conflitantes.

### v4.6 — Importação Assistida e Relatórios de Planilhas

- **Exemplos junto aos formulários:** inclusão de downloads de planilhas de exemplo para importar professores/usuários e salas/laboratórios.
- **Modelos de importação:** colunas organizadas conforme os formatos esperados; o modelo de usuários inclui senha temporária e disciplinas dos professores.
- **Importação de professores:** suporte a disciplinas separadas por vírgula em arquivos `.xlsx` e `.csv`, mantendo compatibilidade com os formatos aceitos anteriormente.
- **Importação de salas:** suporte a recursos separados por vírgula e disponibilização do modelo correspondente.
- **Separação entre importar e exportar:** os exemplos ficam junto aos respectivos formulários, sem misturar com a exportação de relatórios.
- **Notificações administrativas:** refinamento das traduções em português e inglês.

### v4.7 — PDF da Programação do Professor

- **Download de PDF em “Minhas Reservas”:** inclusão de um botão dentro do modal de reservas do professor.
- **PDF autenticado:** contém somente as próximas reservas do professor conectado, com disciplina, sala/bloco, professor, turno, data e horário.
- **Idioma:** títulos, dias da semana e datas acompanham o idioma selecionado na interface.
- **Biblioteca:** inclusão do ReportLab em `requirements.txt`.

### v4.8 — Analytics por Mês

- **Filtro mensal administrativo:** permite consultar reservas, uso das salas e turno menos utilizado por mês.
- **Opção “All Months”:** padrão que mantém o histórico completo; os meses são exibidos em uma lista suspensa.
- **Filtros consistentes:** preserva o mês selecionado ao atualizar os indicadores e o informa na descrição do relatório.

### v4.9 — E-mails dos Professores e Comunicados por SMTP

- **E-mail de usuário:** inclusão de campos de e-mail no cadastro e na atualização de professores; novos cadastros e importações exigem endereço válido.
- **Migração do banco:** adiciona a coluna de e-mail em bancos existentes sem apagar os dados anteriores. Professores já cadastrados ficam sem endereço até a Administração preencher o campo.
- **Importação e exemplo:** o modelo de usuários inclui a coluna `email`, e importações sem endereço válido são recusadas.
- **Exportação Excel:** inclusão do diretório de professores e do e-mail no histórico de reservas, totalizando cinco planilhas.
- **Comunicados por e-mail:** opção para enviar uma cópia por e-mail ao professor selecionado ou a todos. Cada mensagem é enviada separadamente, sem expor os endereços dos demais destinatários.
- **Configuração SMTP:** host, porta, usuário, senha, remetente e TLS são definidos por variáveis de ambiente. Host, usuário, senha e remetente ficam vazios por padrão; não há serviço ou credenciais de teste embutidos no código.
- **Executável para Windows:** abre o aplicativo local no navegador, mantém o `rooms.db` ao lado do executável e, por padrão, não usa o recarregador de depuração do Flask. O banco de desenvolvimento não é empacotado.
- **Falhas de entrega explícitas:** o comunicado no sistema continua registrado se o SMTP não estiver configurado ou se o envio falhar; o painel informa que o e-mail não foi enviado.
- **Refinamentos visuais:** campos de e-mail seguem o estilo dos demais controles; seletores de arquivo e botões dos formulários de importação ficam alinhados mesmo com textos de ajuda de alturas diferentes.
