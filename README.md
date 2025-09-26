# MapSec Identity — RBAC & IGA (com UI)

Automatize revisões de acesso em **minutos**, com clareza e segurança.  
Este projeto combina **FastAPI** (back-end) + **HTML/CSS/JS** (front-end) para:

- **RBAC** – gerar permissões por papéis a partir de *grupos de usuário* + *base de dados*.
- **IGA** – apoiar revisão de risco removendo acessos críticos, destacando riscos e gerando um Excel pronto para auditoria.

A saída já vem **formatada**: cabeçalho congelado, colunas ajustadas, **Tabela** com listras, **bordas finas** e **quebra de linha** em colunas longas. Regras de **crítico/suspeito** (vermelho/amarelo) são preservadas.

---

## ✨ Principais recursos

- Interface moderna, responsiva e com **logs em tempo real**.
- Upload de planilhas e **validações com modal (overlay)**.
- Dois fluxos:
  - **RBAC:** `grupos_usuario.xlsx` + `dados_sistema.xlsx` → `acessos_mapeados.xlsx`
  - **IGA:** `acessos_mapeados.xlsx` (revisado) + `dados_sistema.xlsx` → `grupos_das_telas_uxc.xlsx`
- Saída Excel **estilizada** (tabelas, largura de colunas, wrap, bordas).
- Destaques visuais: **crítico (vermelho)** e **suspeito (amarelo)**.
- Contagem de **“acessos críticos removidos”** exposta em log (header `X-IGA-Removed`).

---

## 🧱 Arquitetura

/automacao
├─ app.py # API FastAPI + estilização de Excel
├─ gerar_acessos.py # Core do fluxo RBAC
├─ gerar_grupos_telas_uxc.py # Core do fluxo IGA
├─ static/
│ ├─ index.html # UI (HTML, CSS e JS)
│ ├─ secshield.png # Favicon e logo
│ └─ ... (outros assets)
└─ (arquivos .xlsx de entrada/saída são temporários)

markdown
Copiar código

### Endpoints
- `POST /analyze/rbac` — arquivos: `grupos_usuario` (xlsx) e `dados_sistema` (xlsx)  
- `POST /analyze/iga` — arquivos: `acessos_mapeados` (xlsx) e `dados_sistema` (xlsx)  
- `GET /` — UI  
- `GET /static/*` — assets

---

## 📦 Requisitos

- **Python 3.10+** (testado também em 3.13)

Bibliotecas:
- `fastapi`
- `uvicorn[standard]`
- `python-multipart` (upload)
- `pandas`
- `openpyxl`
- `numpy` (dep. do pandas)

> Dica: use um **ambiente virtual (venv)** para isolar dependências.

---

## 🛠️ Instalação

1) **Clonar / copiar** o projeto para uma pasta (ex.: `automacao/`).

2) **Criar e ativar** um ambiente virtual  
**Windows (PowerShell):**
```powershell
py -m venv .venv
.venv\Scripts\Activate.ps1
macOS / Linux:

bash
Copiar código
python3 -m venv .venv
source .venv/bin/activate
Instalar dependências

bash
Copiar código
pip install -U pip
pip install fastapi "uvicorn[standard]" python-multipart pandas openpyxl numpy
Ou via requirements.txt:

txt
Copiar código
fastapi>=0.110
uvicorn[standard]>=0.22
python-multipart>=0.0.9
pandas>=2.0
openpyxl>=3.1
numpy>=1.24
bash
Copiar código
pip install -r requirements.txt
🚀 Como executar
Na pasta do projeto (onde está app.py):

bash
Copiar código
uvicorn app:app --reload
ou:

bash
Copiar código
python -m uvicorn app:app --reload --host 0.0.0.0 --port 8000
Abra: http://127.0.0.1:8000

📄 Estrutura dos arquivos de entrada
1) grupos_usuario.xlsx (RBAC)
Planilha com os grupos que um usuário/cargo possui.

coluna	exemplo	obs
sistema_grupo	uxc, active directory, studio...	minúsculo/normalizado ajuda
nome_grupo	admin users	
link_grupo (opt)	https://...	opcional

O código já normaliza texto (trim/lower).

2) dados_sistema.xlsx (RBAC & IGA)
Banco de dados com referência de todos os grupos/descrições.

Abas (nomes exatos):

banco-de-dados-uxc — ex.: nome_tela, nome_grupo, tela_ativa, grupo_ativo

descricao-grupos-uxc — nome_grupo, descricao_grupo

grupos-criticos — sistema_grupo, nome_grupo, responsavel_grupo (col. C), responsavel_substituto_grupo (col. D) ← preenche substituto_grupo

banco-de-dados-ad — nome_grupo_ad, descricao_grupo_ad

banco-de-dados-studio — nome_grupo_studio, descricao_grupo_studio

banco-de-dados-devops — nome_grupo_devops, descricao_grupo_devops

Se sua planilha antiga tiver responsável/substituto combinados (com /), o back-end faz fallback.

3) acessos_mapeados.xlsx (IGA)
Planilha revisada pelo analista:

telas_uxc — nome_tela, necessario

acessos_geral — linhas com grupos (marcados para sair/ficar)

O IGA compara com dados_sistema.xlsx, remove acessos críticos quando aplicável e gera a planilha final (log: “Acessos críticos removidos: N”).

🧭 Como usar a UI
Acesse http://127.0.0.1:8000.

Escolha o fluxo no seletor:

RBAC → envie grupos_usuario.xlsx e dados_sistema.xlsx.

IGA → envie acessos_mapeados.xlsx e dados_sistema.xlsx.

Clique Iniciar análise.

Acompanhe os logs.

Clique Baixar resultado.

Estilização automática do Excel (saída)
Cabeçalho congelado (A2)

Conversão para Tabela com listras (estilo neutro)

Largura das colunas ajustada

Wrap em colunas longas (descrições, observações…)

Bordas finas em todo o intervalo

Regras visuais de crítico (vermelho) e suspeito (amarelo) preservadas

Cabeçalho e colunas A e E centralizados (↔ e ↕); conteúdo centralizado verticalmente

🔐 Segurança (padrões adotados)
CORS restrito a localhost.

Limite/tipo de upload (.xlsx, até 20 MB, stream em blocos).

Sem stack trace no cliente (erros detalhados só no console).

Lock ao usar chdir (evita condição de corrida).

Security headers (CSP compatível com JS inline, X-Frame-Options, NoSniff, Referrer-Policy, HSTS).

API Key (opcional p/ publicar)
Defina MAPSEC_API_KEY no ambiente para exigir o header X-API-Key:

bash
Copiar código
# Exemplo (Linux/macOS)
export MAPSEC_API_KEY="um_segredo_forte"
uvicorn app:app
🔎 Solução de problemas
500 Internal Server Error ao enviar arquivos
Verifique os nomes das abas em dados_sistema.xlsx e as colunas obrigatórias. Use .xlsx (não .xls/.csv).

“Arquivo de saída não gerado”
A função pode não ter produzido o .xlsx (dados inconsistentes, abas vazias).

Substituto não preenchido
Confirme grupos-criticos e a coluna responsavel_substituto_grupo (col. D).
Se combinado com /, o back-end divide e preenche.

Módulos faltando
pip install -r requirements.txt

Porta ocupada
uvicorn app:app --reload --port 8001

👤 Autor
Ielris Marques — uxcodestudio.com.br

📜 Licença
MIT License

sql
Copiar código
Copyright (c) 2025 Ielris Marques

Permission is hereby granted, free of charge, to any person obtaining a copy
of this software and associated documentation files (the "Software"), to deal
in the Software without restriction, including without limitation the rights 
to use, copy, modify, merge, publish, distribute, sublicense, and/or sell 
copies of the Software, and to permit persons to whom the Software is 
furnished to do so, subject to the following conditions:

The above copyright notice and this permission notice shall be included in 
all copies or substantial portions of the Software.

THE SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR 
IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY, 
FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT. IN NO EVENT SHALL THE 
AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER 
LIABILITY, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING 
FROM, OUT OF OR IN CONNECTION WITH THE SOFTWARE OR THE USE OR OTHER 
DEALINGS IN THE SOFTWARE.