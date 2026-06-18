# Portal de Relatórios de Compras (Sell In / Sell Out) 📊

Uma aplicação web local desenvolvida em Python para automatizar a extração e análise de dados de compras e vendas de fornecedores. O sistema conta com um backend robusto em FastAPI e uma interface de usuário minimalista e responsiva em HTML/CSS.

---

## 🚀 Funcionalidades

* **Extração Automatizada:** Realiza consultas diretas no banco de dados SQL Server utilizando cláusulas otimizadas.
* **Tipos de Relatório:**
  * **Sell In:** Analisa as notas fiscais de entrada (`dbo.vw_FIN_P2P_Notas_Entrada`) para o fornecedor selecionado no período informado.
  * **Sell Out:** Cruza o histórico do fornecedor com o relatório geral de vendas (`dbo.vw_RelatorioGeral_Vendas`) para identificar a saída dos produtos mapeados.
* **Interface Web Nativa:** Painel intuitivo construído com estilização moderna e ícones interativos.
* **Automação de Inicialização:** O sistema inicia o servidor local e abre o navegador automaticamente no endereço correto.
* **Exportação Direta:** Gera relatórios formatados em planilhas `.xlsx` (Excel) e os salva direto na **Área de Trabalho (Desktop)** do usuário.

---

## 🛠️ Tecnologias Utilizadas

* **Backend:** Python 3.x, FastAPI, Uvicorn
* **Manipulação de Dados:** Pandas, SQLAlchemy, PyODBC
* **Banco de Dados:** SQL Server (via ODBC Driver 18)
* **Frontend:** HTML5, CSS3 (Variáveis nativas, Flexbox/Grid), JavaScript (Async/Fetch API)

---

## 📋 Pré-requisitos e Dependências

Antes de executar o projeto, você precisará ter o **ODBC Driver 18 for SQL Server** instalado no sistema operacional e as bibliotecas Python listadas abaixo.

### 1. Instalar Dependências do Python

Recomenda-se utilizar um ambiente virtual (`venv`). Instale os pacotes necessários executando:

```bash
pip install pandas sqlalchemy pyodbc fastapi uvicorn pydantic openpyxl
