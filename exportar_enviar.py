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

# Define as strings de data no padrão ISO para o SQL Server usar os índices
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
NOME_ARQUIVO = f'produtividade_atendimentos_{ano_mes_passado}_{mes_passado:02d}.xlsx'
PASTA_DESTINO = os.getenv('OUTPUT_FOLDER', 'D:/Documentos')
CAMINHO_EXCEL = os.path.join(PASTA_DESTINO, NOME_ARQUIVO)

SMTP_SERVER = os.getenv('SMTP_SERVER')
SMTP_PORT = int(os.getenv('SMTP_PORT', 587))

EMAIL_REMETENTE = os.getenv('EMAIL_REMETENTE')
EMAIL_SENHA = os.getenv('EMAIL_SENHA')
EMAIL_DESTINATARIO = os.getenv('EMAIL_DESTINATARIO')

# ==========================================
# 3. CONSULTA SQL (SUA QUERY COMPLETA E ORIGINAL)
# ==========================================
QUERY_SQL = f"""
SET DATEFORMAT dmy;
SELECT 
      tb.usau_Descricao AS ESTABELECIMENTO
    , m.nome AS MUNICIPIO
    , u.uni_nome_regiao AS REGIAO
    , CASE 
        WHEN ISDATE(t1.hor_data) = 1 THEN CONVERT(VARCHAR(10), CAST(t1.hor_data AS DATETIME), 103)
        ELSE NULL 
      END AS Data_Atendimento
    , CASE 
        WHEN T8.ESP_ID_PAI IS NULL THEN T8.ESP_NOME 
        ELSE T8.ESP_NOME + ' (' + ISNULL(T20.ESP_NOME, '') + ') ' 
      END AS ESPECIALIDADE
    , T3.epccl_Tipo AS TIPO
    , t6.usu_Login AS LOGIN
    , vw.pes_postograd AS P_GRAD
    , T6.PROF_NOME AS PROFISSIONAL
    , T10.PRC_DESCRICAO AS PROCEDIMENTO
    , ar.area_descri AS AREA
    , COUNT(DISTINCT t1.hor_id) - COUNT(DISTINCT CASE WHEN T1.BLO_ID IS NULL AND T1.hor_atendimentoExtra IS NOT NULL THEN T1.HOR_ID END) AS gerados
    , (COUNT(DISTINCT t1.hor_id) 
       - COUNT(DISTINCT CASE WHEN T1.BLO_ID IS NOT NULL THEN T1.HOR_ID END) 
       - COUNT(DISTINCT CASE WHEN T1.BLO_ID IS NULL AND T1.hor_atendimentoExtra IS NOT NULL THEN T1.HOR_ID END)
      ) AS ofertados
    , COUNT(DISTINCT CASE WHEN T1.BEN_ID IS NOT NULL AND T1.BLO_ID IS NULL AND T1.hor_atendimentoExtra IS NULL THEN T1.HOR_ID END) AS agendados
    , COUNT(DISTINCT CASE WHEN t1.ben_id IS NOT NULL AND t1.hor_comparecimento = 1 AND T1.BLO_ID IS NULL THEN T1.HOR_ID END) AS realizados
    , COUNT(DISTINCT CASE WHEN T1.BEN_ID IS NOT NULL AND T1.HOR_COMPARECIMENTO = 0 AND T1.BLO_ID IS NULL THEN T1.HOR_ID END) 
      + COUNT(DISTINCT CASE WHEN T1.BEN_ID IS NOT NULL AND T1.HOR_DESISTENCIA IS NOT NULL AND T1.BLO_ID IS NULL THEN T1.HOR_ID END) AS faltosos
    , COUNT(DISTINCT CASE WHEN T1.BLO_ID IS NOT NULL THEN T1.HOR_ID END) AS bloqueados
    , COUNT(DISTINCT CASE WHEN T1.BEN_ID IS NOT NULL AND T1.BLO_ID IS NULL AND T1.hor_atendimentoExtra IS NOT NULL THEN T1.HOR_ID END) AS demandaLivre 
FROM SAUDE.DBO.SAU_MRC_HORARIO T1 WITH(NOLOCK) 
    INNER JOIN SAUDE.DBO.SAU_MRC_ESP_CORPO_CLINICO T3 WITH(NOLOCK) ON (T3.EPCCL_ID = T1.EPCCL_ID ) 
    INNER JOIN SAUDE.DBO.SAU_MRC_CORPOCLINICO T4 WITH(NOLOCK) ON (T4.CCL_ID = T3.CCL_ID ) 
    INNER JOIN SAUDE.DBO.SAU_REDE T5 WITH(NOLOCK) ON (T5.RD_ID = T4.RD_ID  ) 
    INNER JOIN SAUDE.DBO.SAU_PROFISSIONAL T6 WITH(NOLOCK) ON (T6.PROF_ID = T4.PROF_ID ) 
    INNER JOIN SAUDE.DBO.SAU_MRC_ESPECIALIDADEREDE T7 WITH(NOLOCK) ON (T7.ESPRD_ID = T3.ESPRD_ID  ) 
    INNER JOIN SAUDE.DBO.SAU_ESPECIALIDADE T8 WITH(NOLOCK) ON (T8.ESP_ID = T7.ESP_ID ) 
    INNER JOIN SAUDE.DBO.SAU_MRC_PROCEDIMENTO_REDE T9 WITH(NOLOCK) ON ((T9.PRCRD_ID = ISNULL(T1.prcrd_Real ,T1.PRCRD_ID) ) ) 
    INNER JOIN SAUDE.DBO.SAU_PROCEDIMENTO T10 WITH(NOLOCK) ON (T10.PRC_ID = T9.PRC_ID ) 
    INNER JOIN REIPM.dbo.TB_SAUDE_MG_Unidade_Saude AS tb WITH (NOLOCK) ON tb.usau_Cod = T5.usau_Cod 
    LEFT JOIN reipm.dbo.tbz_sm_unidades_geral u WITH(NOLOCK) ON tb.usau_unicod = u.uni_cod 
    LEFT JOIN reipm.dbo.tbz_ibge_municipio m WITH(NOLOCK) ON m.cod_municipio = u.uni_cod_municipio 
    LEFT JOIN reipm.dbo.vw_sisseg_pessoal vw WITH(NOLOCK) ON vw.pes_nrpol = T6.usu_login 
    LEFT JOIN saude.dbo.SAU_AREA AS ar WITH (NOLOCK) ON ar.area_Id = T8.esp_Area 
    LEFT JOIN SAUDE.DBO.SAU_ESPECIALIDADE T20 WITH(NOLOCK) ON T20.esp_Id = T8.esp_Id_Pai
WHERE T8.esp_id <> 326 
  AND T6.PROF_ID <> 1530
  AND T1.HOR_DATA >= CAST('{data_inicio_busca}' AS DATETIME)
  AND T1.HOR_DATA <= CAST('{data_fim_busca}' AS DATETIME)
GROUP BY 
      tb.usau_Descricao , m.nome , u.uni_nome_regiao , ar.area_descri , T8.ESP_ID_PAI
    , T8.ESP_ID , T8.ESP_NOME , t1.hor_data , T6.PROF_ID , T6.PROF_NOME
    , T6.usu_Login , vw.pes_postograd , t3.epccl_tipo , T9.PRCRD_ID , T10.PRC_DESCRICAO , T20.ESP_NOME
ORDER BY 
      tb.usau_Descricao , T6.PROF_NOME , t1.hor_data;
"""

# ==========================================
# 4. FUNÇÕES DO SISTEMA
# ==========================================
def enviar_email(caminho_anexo, nome_anexo):
    print(f"[{datetime.now()}] Configurando os dados de envio do e-mail...")
    msg = MIMEMultipart()
    msg['From'] = EMAIL_REMETENTE
    msg['To'] = EMAIL_DESTINATARIO
    msg['Subject'] = f'Relatório Mensal de Produtividade Médica - Referência {mes_passado:02d}/{ano_mes_passado}'
    
    corpo_email = f"""
    <html>
      <body>
        <p>Olá,</p>
        <p>Segue em anexo o relatório consolidado de produtividade médica referente ao mês de <b>{mes_passado:02d}/{ano_mes_passado}</b>.</p>
        <p>Período extraído: de {data_inicio_busca} até {data_fim_busca}.</p>
        <br>
        <p><i>Este é um envio automatizado realizado via script Python. Por favor, não responda a este e-mail.</i></p>
      </body>
    </html>
    """
    msg.attach(MIMEText(corpo_email, 'html'))
    
    try:
        print(f"[{datetime.now()}] Carregando o arquivo anexo...")
        with open(caminho_anexo, "rb") as anexo:
            part = MIMEBase("application", "octet-stream")
            part.set_payload(anexo.read())
            
        encoders.encode_base64(part)
        part.add_header("Content-Disposition", f"attachment; filename={nome_anexo}")
        msg.attach(part)
        
        print(f"[{datetime.now()}] Autenticando com o servidor SMTP Mailcow...")
        server = smtplib.SMTP(SMTP_SERVER, SMTP_PORT)
        server.starttls()  
        server.login(EMAIL_REMETENTE, EMAIL_SENHA)
        
        print(f"[{datetime.now()}] Enviando e-mail para {EMAIL_DESTINATARIO}...")
        server.sendmail(EMAIL_REMETENTE, EMAIL_DESTINATARIO, msg.as_string())
        server.quit()
        print(f"[{datetime.now()}] Sucesso! E-mail enviado com o relatório em anexo.")
    except Exception as e:
        print(f"[{datetime.now()}] Falha crítica ao enviar o e-mail: {str(e)}")

def executar_e_exportar():
    try:
        print(f"[{datetime.now()}] Conectando ao banco de dados SQL Server...")
        engine = create_engine(ENGINE_URL)
        
        print(f"[{datetime.now()}] Executando a consulta de produtividade (Aguarde)...")
        df = pd.read_sql_query(QUERY_SQL, engine)
        print(f"[{datetime.now()}] Consulta concluída com sucesso! Total de registros retornados: {len(df)}")
        
        os.makedirs(os.path.dirname(CAMINHO_EXCEL), exist_ok=True)
        
        print(f"[{datetime.now()}] Exportando os dados estruturados para o formato Excel (.xlsx)...")
        df.to_excel(CAMINHO_EXCEL, index=False, engine='openpyxl')
        print(f"[{datetime.now()}] Planilha salva localmente em: {CAMINHO_EXCEL}")
        
        enviar_email(CAMINHO_EXCEL, NOME_ARQUIVO)
        
    except Exception as e:
        print(f"[{datetime.now()}] Falha crítica na execução geral do processo: {str(e)}")

if __name__ == "__main__":
    executar_e_exportar()