Automador de Relatórios de

Produtividade 📊

Script em Python desenvolvido para automatizar a extração mensal de métricas e indicadores

consolidados de uma base de dados corporativa SQL Server, gerando relatórios em planilhas

Excel (.xlsx) e realizando o disparo automatizado por e-mail via servidor SMTP externo.

🚀 Funcionalidades

● Cálculo de Período Dinâmico: Identifica automaticamente o primeiro e o último dia do

mês anterior para realizar a query de consolidação sem intervenção humana ou

necessidade de alterar o código manualmente.

● Otimização de Performance: Query estruturada utilizando filtragem direta por CAST

(preservando índices do banco) e diretivas WITH(NOLOCK) para evitar concorrência e

travamentos em tabelas operacionais volumosas.

● Segurança de Credenciais: Isolamento completo de dados sensíveis (IPs, portas, logins

e senhas) através de variáveis de ambiente (.env).

● Automação Pontual: Desenvolvido sob medida para rodar em segundo plano utilizando

o Agendador de Tarefas do Windows (Task Scheduler).

🛠️ Pré-requisitos

Antes de implantar o script, certifique-se de possuir instalado no ambiente:

1\. Python 3.x

2\. Microsoft ODBC Driver 17 ou 18 for SQL Server (conector nativo do sistema operacional)

3\. Dependências do Python:

pip install pandas sqlalchemy pyodbc openpyxl python-dotenv

⚙️ Configuração Local

1\. Clone este repositório para o seu diretório de projetos local.

2\. Na raiz do projeto, duplique o arquivo .env.example e renomeie-o para .env.

3\. Abra o arquivo .env gerado e preencha com as credenciais válidas do banco de dados e

as configurações do seu servidor SMTP (recomenda-se o uso de chaves/senhas de

aplicativo exclusivas para automação).

🏃 Como Executar

Para validar a integridade da conexão, extração e recebimento do e-mail, execute

manualmente pelo terminal:

python produtividade.py

⏰ Configurando o Agendador de Tarefas (Windows)

Para que o processo rode de forma 100% autônoma todo início de mês:

1\. Abra o Agendador de Tarefas do Windows.

2\. No menu de Ações, selecione Criar Tarefa Básica...

3\. Defina o disparador para Mensalmente, selecionando todos os meses e marcando o Dia

1 (sugere-se configurar para um horário na madrugada, ex: 02:00).

4\. Na aba de Ação, selecione Iniciar um programa:

○ Programa/script: py

○ Adicione argumentos: "C:\\Caminho\\Do\\Seu\\Projeto\\exportar\_enviar.py"

○ Iniciar em: C:\\Caminho\\Do\\Seu\\Projeto

5\. Finalize a criação e, nas propriedades da tarefa, marque as opções "Executar estando

o usuário conectado ou não" e "Executar com privilégios mais altos".

