# Dicionário de Dados – PostgreSQL

Script em Python que **varre todos os schemas de usuário** de um banco **PostgreSQL** e gera o dicionário de dados em **DOCX** (Word) e **HTML** (abre no navegador), no formato de tabela:

`Atributo | Descrição | Domínio | Tamanho | P | F | Null`

---

## ✨ Recursos

- Leitura **somente SELECT** do catálogo do PostgreSQL (não altera nada no banco).
- Detecta **PostGIS** (se instalado) e detalha `geometry` com **tipo/SRID**.
- Inclui tabelas, tabelas particionadas, **foreign tables** e, opcionalmente, **views** e **materialized views**.
- Exporta **DOCX** e **HTML** com **sumário** e **busca** (client-side).

---

## 📦 Requisitos

- **Python** 3.8+
- Banco **PostgreSQL** acessível
- Pacotes Python:
  - `psycopg2-binary`
  - `python-docx`

### Instalação dos pacotes  

pip install -r requirements.txt

---

## 🚀 Uso rápido

Na pasta do projeto, rode:  

python gerar_dicionario.py  


O script perguntará:

1. **Host**, **Porta**, **Banco (dbname)**, **Usuário**, **Senha**  
2. Se deseja **incluir views** e **materialized views**  
3. Os nomes dos arquivos de saída (**.docx** e **.html**)

Os arquivos são gerados na pasta atual (ex.: `dicionario_meubanco.docx` e `dicionario_meubanco.html`).

> Por padrão, o repositório ignora `.docx` e `.html` (artefatos gerados).

---

## 🔎 O que significa cada coluna

- **Atributo** — nome da coluna  
- **Descrição** — comentário da coluna (`COMMENT ON COLUMN`), se houver  
- **Domínio** — tipo formatado (ex.: `integer`, `varchar(50)`, `geometry POLYGON(4674)`)  
- **Tamanho** — para `varchar/char` (comprimento) e `numeric` (precisão, escala)  
- **P** — `X` se faz parte da **PK**  
- **F** — `X` se é **FK**  
- **Null** — `X` se **aceita nulos**

---

## 🧠 Como funciona (resumo técnico)

- Consulta `pg_namespace`, `pg_class`, `pg_attribute`, `pg_description`, `pg_constraint`.  
- Tipos exibidos via `format_type(atttypid, atttypmod)`.  
- Se **PostGIS** existir (`pg_extension.extname='postgis'`), usa  
  `postgis_typmod_type()` e `postgis_typmod_srid()` **qualificados** pelo schema da extensão.  
- A ordem das colunas segue a ordem física (`attnum`).

---

## 🗂️ Estrutura do repositório

.  
├── gerar_dicionario.py # Script principal (interativo)  
├── requirements.txt # Dependências Python  
└── .gitignore # Ignora artefatos .docx/.html e caches  

---

## 🗺️ Roadmap (idéias futuras)

- Filtro por schemas específicos  
- Seção de **índices** e **constraints**  
- Exportação **CSV/Excel/PDF**  
- Templates customizáveis (logo, cores, cabeçalho/rodapé)

---

## 🤝 Contribuindo

Sugestões e PRs são bem-vindos!  
Abra uma **issue** descrevendo a melhoria/bug com exemplos e versões.

---





