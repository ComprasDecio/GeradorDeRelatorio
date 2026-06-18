import pandas as pd
from sqlalchemy import create_engine, text
import urllib.parse
import uvicorn
import webbrowser
import threading
import os
import pyodbc
from fastapi import FastAPI
from fastapi.responses import HTMLResponse
from fastapi.middleware.cors import CORSMiddleware
from pydantic import BaseModel

# --- CONFIGURAÇÃO DO BANCO DE DADOS ---
SERVER = ''
DATABASE = ''
USERNAME = ''
PASSWORD = ''

conn_str = f'Driver={{ODBC Driver 18 for SQL Server}};Server=tcp:{SERVER},1433;Database={DATABASE};UID={USERNAME};PWD={PASSWORD};Authentication=ActiveDirectoryPassword;Encrypt=yes;TrustServerCertificate=no;Connection Timeout=30;'
params_url = urllib.parse.quote_plus(conn_str)
engine = create_engine(f'mssql+pyodbc:///?odbc_connect={params_url}')

# --- FUNÇÃO DE CONSULTA ---
def gerar_relatorio_compras(dt_inicio: str, dt_fim: str, fornecedor: str, tipo_consulta: str):
    tipo_consulta = tipo_consulta.upper().strip().replace(' ', '')
    
    if tipo_consulta == 'SELLIN':
        query = text('''
        SELECT
            Unidade,
            dta_emissao,
            nro_nota,
            desc_destinac,
            destinacao,
            cli_for,
            nom_cli_for,
            des_grupo,
            des_subgrupo,
            categoria,
            cod_produto,
            des_produto,
            vlr_total,
            qtd_itens
        FROM dbo.vw_FIN_P2P_Notas_Entrada
        WHERE dta_emissao BETWEEN :dt_inicio AND :dt_fim
        AND cli_for = :fornecedor
        ''')
    elif tipo_consulta == 'SELLOUT':
        query = text('''
        WITH dicionario AS (
            SELECT DISTINCT cod_produto
            FROM dbo.vw_FIN_P2P_Notas_Entrada
            WHERE cli_for = :fornecedor
            AND origem = 'PROTHEUS'
        )
        SELECT
            v.Unidade,
            v.dt_cupom,
            v.cod_item,
            v.des_item,
            v.des_grupo_item,
            v.des_subgrupo_item,
            v.categoria_item,
            v.val_bruto_item,
            v.qtd_itens
        FROM dbo.vw_RelatorioGeral_Vendas v
        INNER JOIN dicionario d ON v.cod_item = d.cod_produto
        WHERE v.dt_cupom BETWEEN :dt_inicio AND :dt_fim
        ''')
    else:
        return {'status': 'erro', 'mensagem': "Tipo de consulta inválido. Use 'Sell In' ou 'Sell Out'."}

    parametros = {
        'dt_inicio': dt_inicio,
        'dt_fim': dt_fim,
        'fornecedor': fornecedor
    }

    try:
        # Executa a query no banco de dados e joga para um DataFrame do Pandas
        df = pd.read_sql_query(query, engine, params=parametros)
        
        if df.empty:
            return {'status': 'erro', 'mensagem': 'Nenhum dado encontrado para os filtros informados.'}
        
        # Cria a pasta na Área de Trabalho do usuário para salvar o arquivo
        desktop_path = os.path.join(os.path.expanduser("~"), "Desktop")
        filename = f"Relatorio_{tipo_consulta}_{fornecedor}.xlsx"
        full_path = os.path.join(desktop_path, filename)
        
        # Salva em Excel
        df.to_excel(full_path, index=False)
        return {'status': 'sucesso', 'mensagem': f'Relatório gerado com sucesso na sua Área de Trabalho: {filename}'}
        
    except Exception as e:
        return {'status': 'erro', 'mensagem': f'Erro ao acessar o banco de dados: {str(e)}'}

# --- DESIGN DA INTERFACE INTERNA (HTML) ---
HTML_PAGE = '''<!DOCTYPE html>
<html lang="pt-BR">
<head>
<meta charset="UTF-8"/>
<meta name="viewport" content="width=device-width, initial-scale=1.0"/>
<title>Relatórios de Compras</title>
<link rel="stylesheet" href="https://cdn.jsdelivr.net/npm/@tabler/icons-webfont@latest/tabler-icons.min.css"/>
<style>
  @import url('https://fonts.googleapis.com/css2?family=Sora:wght@400;500;600&family=JetBrains+Mono:wght@400;500&display=swap');
  *, *::before, *::after { box-sizing: border-box; margin: 0; padding: 0; }
  :root {
    --bg: #f5f5f3; --surface: #ffffff; --border: rgba(0,0,0,0.1); --border-strong: rgba(0,0,0,0.2);
    --text: #1a1a1a; --text-muted: #666; --text-hint: #999; --accent: #534AB7; --accent-dark: #3C3489;
    --accent-light: #EEEDFE; --success-bg: #EAF3DE; --success-border: #97C459; --success-text: #27500A;
    --error-bg: #FCEBEB; --error-border: #F09595; --error-text: #791F1F; --radius: 10px; --radius-sm: 7px;
  }
  body { font-family: 'Sora', sans-serif; background: var(--bg); color: var(--text); min-height: 100vh; display: flex; align-items: flex-start; justify-content: center; padding: 3rem 1rem 4rem; }
  .container { width: 100%; max-width: 520px; }
  .header { margin-bottom: 2rem; }
  .header-tag { display: inline-flex; align-items: center; gap: 6px; font-size: 11px; font-weight: 500; letter-spacing: 0.08em; text-transform: uppercase; color: var(--text-muted); border: 0.5px solid var(--border-strong); border-radius: 99px; padding: 4px 12px; margin-bottom: 14px; background: var(--surface); }
  .header h1 { font-size: 24px; font-weight: 600; color: var(--text); line-height: 1.3; }
  .header p { font-size: 14px; color: var(--text-muted); margin-top: 6px; line-height: 1.6; }
  .card { background: var(--surface); border: 0.5px solid var(--border); border-radius: var(--radius); padding: 1.25rem 1.5rem; margin-bottom: 12px; }
  .card-title { font-size: 11px; font-weight: 500; color: var(--text-hint); text-transform: uppercase; letter-spacing: 0.07em; margin-bottom: 1rem; display: flex; align-items: center; gap: 6px; }
  .field-group { display: grid; grid-template-columns: 1fr 1fr; gap: 12px; }
  .field { display: flex; flex-direction: column; gap: 6px; }
  label { font-size: 13px; font-weight: 500; color: var(--text-muted); }
  input[type="date"], input[type="text"] { height: 42px; border-radius: var(--radius-sm); border: 0.5px solid var(--border-strong); background: var(--bg); color: var(--text); font-family: 'JetBrains Mono', monospace; font-size: 13px; padding: 0 12px; outline: none; width: 100%; }
  input:focus { border-color: var(--accent); box-shadow: 0 0 0 3px rgba(83,74,183,0.12); }
  .tipo-grid { display: grid; grid-template-columns: 1fr 1fr; gap: 10px; }
  .tipo-btn { display: flex; flex-direction: column; align-items: center; gap: 6px; padding: 16px 12px; border-radius: var(--radius-sm); border: 0.5px solid var(--border-strong); background: var(--bg); cursor: pointer; transition: all 0.15s; font-family: 'Sora', sans-serif; }
  .tipo-btn:hover { border-color: var(--accent); background: var(--accent-light); }
  .tipo-btn.active { border: 2px solid var(--accent); background: var(--accent-light); }
  .tipo-icon { font-size: 22px; color: var(--text-hint); }
  .tipo-btn.active .tipo-icon, .tipo-btn:hover .tipo-icon { color: var(--accent); }
  .tipo-label { font-size: 14px; font-weight: 500; color: var(--text); }
  .tipo-desc { font-size: 11px; color: var(--text-hint); text-align: center; line-height: 1.4; }
  .tip { font-size: 12px; color: var(--text-hint); display: flex; align-items: center; gap: 5px; margin-top: 10px; }
  .btn-submit { width: 100%; height: 48px; background: var(--accent); color: white; border: none; border-radius: var(--radius); font-family: 'Sora', sans-serif; font-size: 15px; font-weight: 500; cursor: pointer; display: flex; align-items: center; justify-content: center; gap: 8px; margin-top: 4px; }
  .btn-submit:hover { background: var(--accent-dark); transform: translateY(-1px); }
  .btn-submit:disabled { background: #ccc; cursor: not-allowed; }
  .status-box { margin-top: 12px; border-radius: var(--radius-sm); padding: 14px 16px; font-size: 13px; line-height: 1.6; display: none; align-items: flex-start; gap: 10px; }
  .status-box.success { display: flex; background: var(--success-bg); border: 0.5px solid var(--success-border); color: var(--success-text); }
  .status-box.error   { display: flex; background: var(--error-bg);   border: 0.5px solid var(--error-border);   color: var(--error-text); }
  .status-box.loading { display: flex; background: var(--surface);    border: 0.5px solid var(--border);          color: var(--text-muted); }
  .spinner { width: 16px; height: 16px; border: 2px solid #ddd; border-top-color: var(--accent); border-radius: 50%; animation: spin 0.7s linear infinite; }
  @keyframes spin { to { transform: rotate(360deg); } }
</style>
</head>
<body>
<div class="container">
  <div class="header">
    <div class="header-tag"><i class="ti ti-chart-bar"></i> Portal de Relatórios</div>
    <h1>Gerar relatório</h1>
    <p>Preencha os campos abaixo para exportar os dados do fornecedor.</p>
  </div>
  <div class="card">
    <div class="card-title"><i class="ti ti-calendar"></i> Período da consulta</div>
    <div class="field-group">
      <div class="field"><label for="dt_inicio">Data início</label><input type="date" id="dt_inicio"/></div>
      <div class="field"><label for="dt_fim">Data fim</label><input type="date" id="dt_fim"/></div>
    </div>
  </div>
  <div class="card">
    <div class="card-title"><i class="ti ti-building-store"></i> Fornecedor</div>
    <div class="field"><label for="fornecedor">Código do fornecedor</label><input type="text" id="fornecedor" placeholder="Ex: 003350" maxlength="20"/></div>
  </div>
  <div class="card">
    <div class="card-title"><i class="ti ti-file-description"></i> Tipo de relatório</div>
    <div class="tipo-grid">
      <button class="tipo-btn active" id="btn-sellin" onclick="selectTipo('SELL IN')"><i class="ti ti-arrow-down-circle tipo-icon"></i><span class="tipo-label">Sell In</span></button>
      <button class="tipo-btn" id="btn-sellout" onclick="selectTipo('SELL OUT')"><i class="ti ti-arrow-up-circle tipo-icon"></i><span class="tipo-label">Sell Out</span></button>
    </div>
  </div>
  <button class="btn-submit" id="btn-gerar" onclick="gerarRelatorio()"><i class="ti ti-file-download"></i> Gerar relatório</button>
  <div class="status-box loading" id="status-loading"><div class="spinner"></div><span>Consultando banco de dados, aguarde...</span></div>
  <div class="status-box success" id="status-success"><i class="ti ti-circle-check"></i><span id="msg-success"></span></div>
  <div class="status-box error" id="status-error"><i class="ti ti-alert-circle"></i><span id="msg-error"></span></div>
</div>
<script>
  let tipoSelecionado = 'SELL IN';
  const hoje = new Date().toISOString().split('T')[0];
  const primeiroDia = new Date(new Date().getFullYear(), new Date().getMonth(), 1).toISOString().split('T')[0];
  document.getElementById('dt_inicio').value = primeiroDia;
  document.getElementById('dt_fim').value = hoje;

  function selectTipo(tipo) {
    tipoSelecionado = tipo;
    document.getElementById('btn-sellin').classList.toggle('active', tipo === 'SELL IN');
    document.getElementById('btn-sellout').classList.toggle('active', tipo === 'SELL OUT');
  }

  function showStatus(type, msg) {
    ['loading','success','error'].forEach(t => document.getElementById('status-' + t).style.display = 'none');
    if (type === 'success') {
      document.getElementById('msg-success').textContent = msg;
      document.getElementById('status-success').style.display = 'flex';
    } else if (type === 'error') {
      document.getElementById('msg-error').textContent = msg;
      document.getElementById('status-error').style.display = 'flex';
    } else if (type === 'loading') {
      document.getElementById('status-loading').style.display = 'flex';
    }
  }

  async function gerarRelatorio() {
    const dtInicio  = document.getElementById('dt_inicio').value;
    const dtFim     = document.getElementById('dt_fim').value;
    const fornecedor = document.getElementById('fornecedor').value.trim();

    if (!dtInicio || !dtFim || !fornecedor) { showStatus('error', 'Preencha todos os campos.'); return; }

    const btn = document.getElementById('btn-gerar');
    btn.disabled = true;
    showStatus('loading');

    try {
      const res = await fetch('/relatorio', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ dt_inicio: dtInicio, dt_fim: dtFim, fornecedor, tipo_consulta: tipoSelecionado })
      });
      const data = await res.json();
      showStatus(data.status === 'sucesso' ? 'success' : 'error', data.mensagem);
    } catch (e) {
      showStatus('error', 'Não foi possível conectar ao servidor.');
    } finally {
      btn.disabled = false;
    }
  }
</script>
</body>
</html>'''

# --- API FASTAPI ---
app = FastAPI()

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_methods=["*"],
    allow_headers=["*"]
)

class RelatorioRequest(BaseModel):
    dt_inicio: str
    dt_fim: str
    fornecedor: str
    tipo_consulta: str

@app.get("/", response_class=HTMLResponse)
def index():
    return HTML_PAGE

@app.post("/relatorio")
def endpoint_relatorio(req: RelatorioRequest):
    return gerar_relatorio_compras(req.dt_inicio, req.dt_fim, req.fornecedor, req.tipo_consulta)

def abrir_navegador():
    webbrowser.open('http://localhost:8000')

if __name__ == '__main__':
    # Abre o navegador automaticamente após 1.5 segundos
    threading.Timer(1.5, abrir_navegador).start()
    uvicorn.run(app, host='127.0.0.1', port=8000, log_config=None)