import os
import smtplib
import pandas as pd
from datetime import datetime, date
from sqlalchemy import create_engine
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.mime.base import MIMEBase
from email import encoders
from dotenv import load_dotenv

# Carrega as variáveis de ambiente do arquivo .env
load_dotenv()

# ==========================================
# CÁLCULO DINÂMICO DO MÊS ANTERIOR
# ==========================================
hoje = datetime.now()

if hoje.month == 1:
    mes_passado = 12
    ano_mes_passado = hoje.year - 1
else:
    mes_passado = hoje.month - 1
    ano_mes_passado = hoje.year

data_inicio_busca = f"{ano_mes_passado}-{mes_passado:02d}-01 00:00:00"

primeiro_dia_mes_atual = date(hoje.year, hoje.month, 1)
datetime_mes_atual = datetime.combine(primeiro_dia_mes_atual, datetime.min.time())
data_fim_busca = (datetime_mes_atual - pd.Timedelta(seconds=1)).strftime('%Y-%m-%d 23:59:59')

print(f"[{datetime.now()}] Período de extração calculado automaticamente: {data_inicio_busca} até {data_fim_busca}")

# ==========================================
# 1. CONFIGURAÇÕES DE CONEXÃO (SQL SERVER VIA ENV)
# ==========================================
SERVER = os.getenv('DB_SERVER')
DATABASE = os.getenv('DB_DATABASE')
USERNAME = os.getenv('DB_USERNAME')
PASSWORD = os.getenv('DB_PASSWORD')

# String de conexão configurada para o Driver 18 do SQL Server
ENGINE_URL = f"mssql+pyodbc://{USERNAME}:{PASSWORD}@{SERVER}/{DATABASE}?driver=ODBC+Driver+18+for+SQL+Server&TrustServerCertificate=yes&Encrypt=no"

# ==========================================
# 2. CONFIGURAÇÕES DE SAÍDA E EMAIL (VIA ENV)
# ==========================================
NOME_ARQUIVO = f'relatorio_produtividade_{ano_mes_passado}_{mes_passado:02d}.xlsx'
PASTA_DESTINO = os.getenv('OUTPUT_FOLDER', 'D:/Documentos')
CAMINHO_EXCEL = os.path.join(PASTA_DESTINO, NOME_ARQUIVO)

SMTP_SERVER = os.getenv('SMTP_SERVER')
SMTP_PORT = int(os.getenv('SMTP_PORT', 587))

EMAIL_REMETENTE = os.getenv('EMAIL_REMETENTE')
EMAIL_SENHA = os.getenv('EMAIL_SENHA')
EMAIL_DESTINATARIO = os.getenv('EMAIL_DESTINATARIO')

# ==========================================
# 3. CONSULTA SQL (GENÉRICA)
# ==========================================
QUERY_SQL = f"""
SET DATEFORMAT ymd;
SELECT 
      f.filial_nome AS FILIAL
    , r.regiao_nome AS REGIAO
    , CASE 
        WHEN ISDATE(v.venda_data) = 1 THEN CONVERT(VARCHAR(10), CAST(v.venda_data AS DATETIME), 103)
        ELSE NULL 
      END AS Data_Registro
    , c.categoria_nome AS CATEGORIA_PRODUTO
    , p.produto_nome AS PRODUTO
    , u.usuario_login AS OPERADOR
    , COUNT(v.venda_id) AS Total_Pedidos
    , SUM(v.venda_quantidade) AS Quantidade_Vendida
    , SUM(v.venda_valor_total) AS Faturamento_Total
    , COUNT(DISTINCT v.cliente_id) AS Clientes_Unicos
FROM EMPRESA.DBO.TB_VENDAS v WITH(NOLOCK) 
    INNER JOIN EMPRESA.DBO.TB_PRODUTOS p WITH(NOLOCK) ON p.produto_id = v.produto_id
    INNER JOIN EMPRESA.DBO.TB_CATEGORIAS c WITH(NOLOCK) ON c.categoria_id = p.categoria_id
    INNER JOIN EMPRESA.DBO.TB_FILIAIS f WITH(NOLOCK) ON f.filial_id = v.filial_id
    INNER JOIN EMPRESA.DBO.TB_REGIOES r WITH(NOLOCK) ON r.regiao_id = f.regiao_id
    LEFT JOIN EMPRESA.DBO.TB_USUARIOS u WITH(NOLOCK) ON u.usuario_id = v.usuario_id
WHERE c.categoria_id <> 999 
  AND u.usuario_status = 'ATIVO'
  AND v.venda_data >= CAST('{data_inicio_busca}' AS DATETIME)
  AND v.venda_data <= CAST('{data_fim_busca}' AS DATETIME)
GROUP BY 
      f.filial_nome, r.regiao_nome, v.venda_data, c.categoria_nome, p.produto_nome, u.usuario_login
ORDER BY 
      f.filial_nome, Faturamento_Total DESC;
"""

def enviar_email(caminho_anexo, nome_anexo):
    print(f"[{datetime.now()}] Configurando envio do e-mail...")
    msg = MIMEMultipart()
    msg['From'] = EMAIL_REMETENTE
    msg['To'] = EMAIL_DESTINATARIO
    msg['Subject'] = f'Relatório Mensal de Produtividade/Vendas - Referência {mes_passado:02d}/{ano_mes_passado}'
    
    corpo_email = f"""
    <html>
      <body>
        <p>Olá,</p>
        <p>Segue em anexo o relatório consolidado automatizado referente ao período de <b>{mes_passado:02d}/{ano_mes_passado}</b>.</p>
        <p>Intervalo extraído: de {data_inicio_busca} até {data_fim_busca}.</p>
        <br>
        <p><i>Este é um envio automatizado realizado via script Python.</i></p>
      </body>
    </html>
    """
    msg.attach(MIMEText(corpo_email, 'html'))
    
    try:
        print(f"[{datetime.now()}] Carregando arquivo anexo...")
        with open(caminho_anexo, "rb") as anexo:
            part = MIMEBase("application", "octet-stream")
            part.set_payload(anexo.read())
            
        encoders.encode_base64(part)
        part.add_header("Content-Disposition", f"attachment; filename={nome_anexo}")
        msg.attach(part)
        
        print(f"[{datetime.now()}] Autenticando com o servidor SMTP...")
        server = smtplib.SMTP(SMTP_SERVER, SMTP_PORT)
        server.starttls()  
        server.login(EMAIL_REMETENTE, EMAIL_SENHA)
        
        print(f"[{datetime.now()}] Enviando e-mail para {EMAIL_DESTINATARIO}...")
        server.sendmail(EMAIL_REMETENTE, EMAIL_DESTINATARIO, msg.as_string())
        server.quit()
        print(f"[{datetime.now()}] Sucesso! E-mail enviado.")
    except Exception as e:
        print(f"[{datetime.now()}] Falha crítica ao enviar o e-mail: {str(e)}")

def executar_e_exportar():
    try:
        print(f"[{datetime.now()}] Conectando ao banco de dados SQL Server...")
        engine = create_engine(ENGINE_URL)
        
        print(f"[{datetime.now()}] Executando a consulta (Aguarde)...")
        df = pd.read_sql_query(QUERY_SQL, engine)
        print(f"[{datetime.now()}] Consulta concluída! Total de registros: {len(df)}")
        
        os.makedirs(os.path.dirname(CAMINHO_EXCEL), exist_ok=True)
        
        print(f"[{datetime.now()}] Exportando dados para Excel (.xlsx)...")
        df.to_excel(CAMINHO_EXCEL, index=False, engine='openpyxl')
        print(f"[{datetime.now()}] Planilha salva localmente em: {CAMINHO_EXCEL}")
        
        enviar_email(CAMINHO_EXCEL, NOME_ARQUIVO)
        
    except Exception as e:
        print(f"[{datetime.now()}] Falha crítica na execução: {str(e)}")

if __name__ == "__main__":
    executar_e_exportar()