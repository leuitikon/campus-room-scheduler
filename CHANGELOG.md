# Histórico de versões

> As entradas até a v4.5 registram o histórico anterior fornecido para o projeto. As entradas v4.6 a v4.9 documentam as atualizações salvas neste workspace; elas ainda não representam uma release publicada.

## v1.0 — Fundação do Sistema, Autenticação e Motor de Reservas

Estruturação inicial da aplicação web, substituindo controles manuais por um banco centralizado com prevenção de conflitos.

- **Banco de dados relacional (`salas.db`):** criação das tabelas de usuários, salas e reservas. Usuários têm perfil de administrador ou professor; reservas guardam sala, data ISO, turno, horário, matrícula, nome e disciplina. Carga inicial das contas de teste `admin`, `12345` e `67890`.
- **Catálogo e identificação de andares:** cadastro automático de nove ambientes entre os blocos Azul, Vermelho e Bege, com capacidade, hardware, Wi-Fi e recursos em JSON. A função `obter_andar()` identifica Térreo, 1º ou 2º Andar pela numeração da sala.
- **Grade horária e conflitos (`HORARIOS_OPCOES`):** turnos Manhã, Tarde e Noturno, com opções de três ou quatro aulas de 45 minutos. A rota `/reservar` impede duas reservas para a mesma sala, data e turno.
- **Controle de acesso:** tela de login em `templates/login.html` e decoradores `@login_required` e `@admin_required` para separar permissões de professores e administradores.

## v1.5 — Filtros Inteligentes, Visão Semanal e Experiência do Professor

Evolução da interface do professor em `templates/index.html` para agilizar a busca por salas compatíveis com cada aula.

- **Busca normalizada (`normalizar_texto`):** remoção de acentos, espaços, hífens e pontuação na pesquisa de softwares e equipamentos, permitindo buscar variações como “vscode” e “VS Code” e múltiplos termos; autocompletar via `<datalist>`.
- **Filtros em cascata (`CATALOGO_SALAS`):** sincronização dinâmica dos filtros de Bloco, Andar e Sala, além de capacidade mínima e opção para exibir somente salas disponíveis na data.
- **Navegação semanal:** atalhos rápidos de segunda a sábado calculados a partir da data selecionada (`obter_dias_semana_da_data`) e modo `visao_semanal=1` com uma matriz de disponibilidade das salas filtradas.
- **Reserva recorrente por duas semanas:** opção para reservar também na semana seguinte, com pré-visualização dinâmica em JavaScript (`somarSeteDias`) e validação de conflitos nas duas datas antes de gravar.
- **Modal “Minhas Reservas”:** consulta e cancelamento das próprias reservas; a matrícula do professor fica restrita à visualização administrativa.

## v2.0 — Painel Administrativo Completo e Canal Direto com a TI

Criação da central de gestão em `templates/admin.html` e abertura de um canal técnico entre docentes e suporte.

- **CRUD de salas e recursos:** formulários para cadastrar e editar nome, bloco, capacidade, hardware e Wi-Fi; gerenciamento dinâmico de tags de softwares e equipamentos nas rotas `/admin/adicionar_recurso` e `/admin/remover_recurso`. A exclusão de sala remove reservas e chamados vinculados.
- **Chamados de TI (`chamados_ti`):** solicitações de instalação de software ou reporte de problema técnico, listadas no painel administrativo com ações para concluir ou excluir.
- **Controle geral de reservas:** tabela administrativa filtrável por data, com matrícula do professor e opção para cancelar reservas.

## v2.5 — Modo “Em Manutenção”, Acompanhamento de Chamados e Gestão de Usuários

Fechamento do ciclo operacional entre Administração, TI e professores.

- **Manutenção de salas:** campos `em_manutencao` e `motivo_manutencao`, com migração automática via `PRAGMA table_info` e `ALTER TABLE` para preservar bancos existentes.
- **Bloqueio visual e funcional:** salas interditadas recebem destaque âmbar e banner explicativo do motivo; a reserva fica desabilitada. Administradores podem interditar ou liberar salas pelo gerenciamento ou diretamente pela linha de um chamado.
- **“Meus Chamados TI”:** botão e modal para o professor acompanhar o histórico de solicitações e status atualizado.
- **Usuários:** rotas `/admin/novo_usuario` e `/admin/excluir_usuario` para cadastrar e remover usuários, protegendo a conta principal de admin e a conta ativa.

## v3.0 — Exportação de Relatório Excel Multi-Abas (`.xlsx`)

Substituição da exportação simples em CSV por uma pasta de trabalho Excel estruturada e formatada com `openpyxl`.

- **Indicador de Uso e Ociosidade:** salas, bloco, andar, capacidade, status operacional, reservas, percentual de escolha, hardware, Wi-Fi e recursos.
- **Histórico Completo de Reservas:** data, dia da semana, sala, bloco, turno, horário, professor, matrícula e disciplina.
- **Chamados e Solicitações da TI:** pedidos de software e ocorrências técnicas com status.
- **Formatação automática (`preencher_aba_excel`):** banner de título, cabeçalho azul, linhas zebradas, bordas, painel congelado em `A3`, AutoFiltro e largura automática das colunas.

## v3.5 — Diagnóstico Percentual por Filtro e Central de Notificações

Adição de indicadores gerenciais mais granulares e histórico de mensagens e alertas.

- **Indicadores por filtro:** recortes por turno, bloco e andar; percentuais de uso e categorias de salas Mais Escolhida, Uso Intermediário, Menos Escolhida e Não Escolhida (0%), além da taxa consolidada de salas utilizadas e ociosas.
- **Central de notificações (`notificacoes`):** mensagens individuais ou globais, com controle de leitura por usuário.
- **Alertas de manutenção:** ao interditar uma sala, as reservas futuras são verificadas e os professores afetados recebem um aviso urgente; ao liberar, também recebem notificação.
- **Notificações da TI:** professores envolvidos são avisados quando um chamado é concluído.
- **Tentativas de reserva:** registro de reservas confirmadas ou recusadas por conflito/manutenção, com data e hora.
- **Comunicados administrativos:** formulário `/admin/enviar_alerta` para avisos globais ou direcionados a uma matrícula.
- **Leitura assíncrona:** abas para todas, não lidas, interdições/avisos e reservas; endpoints para marcar uma ou todas as notificações como lidas sem recarregar a página.

## v3.6 — Refinamentos de Interface Administrativa e Compatibilidade de IDE

- **Rótulos administrativos:** simplificação dos textos de criação e edição de salas.
- **Atributos dinâmicos:** uso de atributos `data-selected` e `data-width` inicializados por JavaScript em lugar de expressões Jinja em atributos HTML/CSS.

## v4.0 — Últimas Atualizações

- **Filtro de salas reservadas:** opção `apenas_reservadas`, alternada automaticamente sem conflitar com `apenas_livres` e preservada na navegação semanal.
- **Bloqueio de horários expirados:** validação no back-end (`horario_ja_passou()`) e no JavaScript (`horarioJaPassouJS`) para datas passadas e turnos cujo horário de início já passou.
- **Consolidação dos módulos:** autenticação, busca inteligente, visão semanal, reservas recorrentes, notificações, chamados de TI, manutenção, painel administrativo, analytics, exportação Excel e temas claro/escuro.

## v4.5 — Idiomas, Validações e Disponibilidade das Reservas

- **Interface em português e inglês.**
- **Capacidade mínima:** correção para impedir valores negativos; mínimo de uma vaga.
- **Disponibilidade por data:** ao mudar o filtro de data, o formulário consulta as reservas atuais da sala e mostra os turnos já ocupados, em vez de depender de dados antigos carregados na página.
- **Validação preservada no servidor:** uma tentativa conflitante continua sendo recusada no back-end.

## v4.6 — Importação Assistida e Relatórios de Planilhas

- **Exemplos ao lado dos formulários:** botões de download de planilha de exemplo para importar professores/usuários e salas/laboratórios.
- **Templates de importação:** colunas organizadas conforme o formato esperado; o template de usuários inclui senha temporária e disciplinas dos professores.
- **Importação de professores:** suporte a disciplinas separadas por vírgula nos arquivos `.xlsx` e `.csv`, mantendo compatibilidade com os formatos anteriores aceitos.
- **Importação de salas:** suporte a recursos separados por vírgula e template correspondente.
- **Separação das funções:** os exemplos de importação ficam junto dos formulários, não misturados com a exportação de relatórios.
- **Notificações administrativas:** refinamento das traduções para português e inglês.

## v4.7 — PDF da Programação do Professor

- **“Download Class Schedule PDF” em “My Bookings”:** botão dentro do modal de reservas do professor.
- **PDF autenticado:** inclui as próximas aulas do professor conectado, com disciplina, sala/bloco, professor, turno, data e horário; não inclui dados de outros professores.
- **Idioma:** cabeçalhos, dias da semana e datas acompanham o idioma selecionado.
- **Biblioteca:** inclusão de `ReportLab` em `requirements.txt`.

## v4.8 — Analytics por Mês

- **Filtro de mês nos indicadores administrativos:** permite consultar reservas, uso de salas e turno menos utilizado por mês.
- **Opção “All Months”:** padrão que mantém o recorte histórico completo; as opções de mês estão em uma lista suspensa.
- **Consistência dos filtros:** a seleção é preservada ao atualizar os indicadores e a descrição do recorte informa o mês selecionado.

## v4.9 — E-mails dos Professores e Comunicados por SMTP

- **E-mail de usuário:** cadastro e atualização de endereço de e-mail; e-mail válido obrigatório em novos cadastros e importações.
- **Migração de banco:** adiciona a coluna de e-mail em bancos existentes sem apagar os dados anteriores; professores já cadastrados ficam sem endereço até a Administração preencher esse campo.
- **Importação e exemplo:** o modelo de usuários inclui a coluna `email`; importações sem endereço válido são recusadas.
- **Exportação:** o relatório Excel inclui o diretório de professores e também o e-mail do professor no histórico de reservas, totalizando cinco abas.
- **Comunicados por e-mail:** caixa opcional para enviar um comunicado ao professor escolhido ou a todos os professores. Cada mensagem é enviada individualmente, sem expor os demais endereços.
- **SMTP configurável:** host, porta, usuário, senha, remetente e TLS são configurados por variáveis de ambiente. Os valores de usuário, senha, host e remetente ficam vazios por padrão; nenhum serviço ou credencial de teste está embutido.
- **Falhas explícitas:** o aviso dentro do sistema continua sendo registrado se o SMTP não estiver configurado ou falhar; o painel informa que o e-mail não foi enviado.
- **Refinamentos visuais:** campos de e-mail seguem o estilo dos demais controles; os formulários de importação alinham os seletores de arquivo e botões, mesmo com textos de ajuda de alturas diferentes.
