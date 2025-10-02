#!/usr/bin/env python3
# -*- coding: utf-8 -*-

"""
Gerador de Dicionário de Dados (PostgreSQL) — interativo

- Pergunta dados de conexão no terminal
- Varre automaticamente TODOS os schemas de usuário (exclui pg_catalog, information_schema, pg_toast, pg_temp_*)
- Tabelas/visões/materialized views (opcional)
- Colunas: nome, comentário, tipo/domínio, tamanho, PK, FK, nulidade, default
- PostGIS: detecta extensão e qualifica funções (postgis_typmod_type/srid) no schema correto
- Saídas: DOCX (Atributo | Descrição | Domínio | Tamanho | P | F | Null) e HTML (página com sumário e busca)

Uso:
    pip install psycopg2-binary python-docx
    python gerar_dicionario.py
"""

import getpass
from collections import defaultdict

import psycopg2
from psycopg2.extras import DictCursor
from psycopg2 import sql as _sql

# DOCX é opcional: se python-docx não estiver instalado, ainda dá para gerar HTML
try:
    from docx import Document
    from docx.enum.text import WD_ALIGN_PARAGRAPH
except Exception:
    Document = None


# =========================
# Helpers de prompt
# =========================
def ask(msg, default=None, required=False):
    prompt = f"{msg}"
    if default is not None:
        prompt += f" [{default}]"
    prompt += ": "
    while True:
        v = input(prompt).strip()
        if v:
            return v
        if default is not None and not v:
            return default
        if not required:
            return ""
        print("Campo obrigatório.")


def ask_bool(msg, default=False):
    d = "s" if default else "n"
    v = input(f"{msg} (s/n) [{d}]: ").strip().lower()
    if not v:
        return default
    return v in ("s", "sim", "y", "yes")


# =========================
# Conexão
# =========================
def open_conn(host, port, db, user, pwd):
    conn = psycopg2.connect(
        host=host, port=port, dbname=db, user=user, password=pwd
    )
    # Só SELECTs — autocommit evita transação abortada por exceções pontuais
    conn.autocommit = True
    return conn


# =========================
# Descoberta de schemas
# =========================
def get_user_schemas(conn):
    sql = """
    SELECT nspname
      FROM pg_namespace
     WHERE nspname NOT IN ('pg_catalog','information_schema','pg_toast')
       AND nspname NOT LIKE 'pg_temp_%'
       AND nspname NOT LIKE 'pg_toast_temp_%'
  ORDER BY nspname;
    """
    with conn.cursor() as cur:
        cur.execute(sql)
        return [r[0] for r in cur.fetchall()]


# =========================
# Metadados
# =========================
def get_tables(conn, schemas, incluir_views=True):
    relkinds = ["r", "p", "f"]   # table, partitioned table, foreign table
    if incluir_views:
        relkinds += ["v", "m"]   # view, materialized view
    sql = """
    SELECT n.nspname  AS schema,
           c.relname  AS table_name,
           c.relkind  AS kind,
           obj_description(c.oid, 'pg_class') AS table_comment
      FROM pg_class c
      JOIN pg_namespace n ON n.oid = c.relnamespace
     WHERE n.nspname = ANY(%s)
       AND c.relkind = ANY(%s)
     ORDER BY n.nspname, c.relname;
    """
    with conn.cursor(cursor_factory=DictCursor) as cur:
        cur.execute(sql, (schemas, relkinds))
        return cur.fetchall()


def get_columns(conn, schemas):
    # Metadados base das colunas
    sql_cols = """
    SELECT n.nspname AS schema,
           c.relname AS table_name,
           a.attname AS column_name,
           a.attnum  AS attnum,
           pg_catalog.format_type(a.atttypid, a.atttypmod) AS formatted_type,
           d.description AS column_comment,
           NOT a.attnotnull AS is_nullable,
           pg_get_expr(ad.adbin, ad.adrelid) AS column_default,
           ic.data_type,
           ic.character_maximum_length,
           ic.numeric_precision,
           ic.numeric_scale,
           a.atttypid::regtype::text AS udt_name,
           a.atttypmod
      FROM pg_attribute a
      JOIN pg_class c       ON a.attrelid = c.oid
      JOIN pg_namespace n   ON c.relnamespace = n.oid
 LEFT JOIN pg_description d ON d.objoid = a.attrelid AND d.objsubid = a.attnum
 LEFT JOIN pg_attrdef ad    ON ad.adrelid = a.attrelid AND ad.adnum = a.attnum
 LEFT JOIN information_schema.columns ic
        ON ic.table_schema = n.nspname
       AND ic.table_name   = c.relname
       AND ic.column_name  = a.attname
     WHERE n.nspname = ANY(%s)
       AND a.attnum > 0 AND NOT a.attisdropped
       AND c.relkind IN ('r','p','v','m','f')
  ORDER BY n.nspname, c.relname, a.attnum;
    """
    with conn.cursor(cursor_factory=DictCursor) as cur:
        cur.execute(sql_cols, (schemas,))
        cols = cur.fetchall()

    # Detalhar GEOMETRY (PostGIS), se a extensão existir
    geom_details = {}
    try:
        with conn.cursor(cursor_factory=DictCursor) as cur:
            cur.execute("""
                SELECT extnamespace::regnamespace::text
                FROM pg_extension
                WHERE extname = 'postgis'
            """)
            row = cur.fetchone()
            if row:
                ext_schema = row[0]  # ex.: 'public' ou 'postgis'
                q = _sql.SQL("""
                    SELECT n.nspname AS schema,
                           c.relname AS table_name,
                           a.attname AS column_name,
                           {ext}.postgis_typmod_type(a.atttypmod) AS geom_type,
                           {ext}.postgis_typmod_srid(a.atttypmod) AS srid
                      FROM pg_attribute a
                      JOIN pg_class c     ON a.attrelid = c.oid
                      JOIN pg_namespace n ON c.relnamespace = n.oid
                     WHERE n.nspname = ANY(%s)
                       AND a.atttypid = 'geometry'::regtype
                       AND a.attnum > 0 AND NOT a.attisdropped
                       AND c.relkind IN ('r','p','v','m','f');
                """).format(ext=_sql.Identifier(ext_schema))
                cur.execute(q, (schemas,))
                for r in cur.fetchall():
                    key = (r["schema"], r["table_name"], r["column_name"])
                    if r["geom_type"]:
                        geom_details[key] = (
                            f"{r['geom_type']}({r['srid']})" if r["srid"] else r["geom_type"]
                        )
    except Exception:
        # autocommit já evita travar a transação, mas deixo por segurança
        try:
            conn.rollback()
        except Exception:
            pass

    # Aplicar detalhes de geometria sobre o resultado base
    out = []
    for r in cols:
        key = (r["schema"], r["table_name"], r["column_name"])
        if r["udt_name"] == "geometry" and key in geom_details:
            r = dict(r)
            r["formatted_type"] = f"geometry {geom_details[key]}"
        out.append(r)
    return out


def get_pk_flags(conn, schemas):
    sql = """
    SELECT n.nspname AS schema,
           c.relname AS table_name,
           a.attname AS column_name
      FROM pg_constraint co
      JOIN pg_class c       ON co.conrelid = c.oid
      JOIN pg_namespace n   ON n.oid = c.relnamespace
      JOIN unnest(co.conkey) AS colnum(attnum) ON TRUE
      JOIN pg_attribute a   ON a.attrelid = c.oid AND a.attnum = colnum.attnum
     WHERE co.contype = 'p'
       AND n.nspname = ANY(%s);
    """
    with conn.cursor(cursor_factory=DictCursor) as cur:
        cur.execute(sql, (schemas,))
        return {(r["schema"], r["table_name"], r["column_name"]) for r in cur.fetchall()}


def get_fk_flags(conn, schemas):
    sql = """
    SELECT n.nspname AS schema,
           c.relname AS table_name,
           a.attname AS column_name,
           n2.nspname AS ref_schema,
           c2.relname AS ref_table
      FROM pg_constraint co
      JOIN pg_class c       ON co.conrelid = c.oid
      JOIN pg_namespace n   ON n.oid = c.relnamespace
      JOIN unnest(co.conkey) AS colnum(attnum) ON TRUE
      JOIN pg_attribute a   ON a.attrelid = c.oid AND a.attnum = colnum.attnum
      JOIN pg_class c2      ON co.confrelid = c2.oid
      JOIN pg_namespace n2  ON n2.oid = c2.relnamespace
     WHERE co.contype = 'f'
       AND n.nspname = ANY(%s);
    """
    with conn.cursor(cursor_factory=DictCursor) as cur:
        cur.execute(sql, (schemas,))
        return {(r["schema"], r["table_name"], r["column_name"]): (r["ref_schema"], r["ref_table"])
                for r in cur.fetchall()}


def size_str(row):
    # Tamanho para VARCHAR/CHAR/NUMERIC
    if row["character_maximum_length"]:
        return str(row["character_maximum_length"])
    if row["numeric_precision"]:
        if row["numeric_scale"] is not None:
            return f"{row['numeric_precision']},{row['numeric_scale']}"
        return str(row["numeric_precision"])
    return ""


def build_model(tables, columns, pks, fks):
    """
    model[schema][tabela] = {
        comment, kind, columns: [ ... {name, comment, domain, size, is_pk, is_fk, nullable, default, attnum} ]
    }
    """
    model = defaultdict(dict)
    for t in tables:
        model[t["schema"]][t["table_name"]] = {
            "comment": t["table_comment"] or "",
            "kind": t["kind"],
            "columns": [],
        }
    for c in columns:
        key = (c["schema"], c["table_name"], c["column_name"])
        col = {
            "name": c["column_name"],
            "comment": (c["column_comment"] or "").strip(),
            "domain": c["formatted_type"],
            "size": size_str(c),
            "is_pk": key in pks,
            "is_fk": key in fks,
            "nullable": bool(c["is_nullable"]),
            "default": c["column_default"],
            "attnum": c["attnum"],
        }
        if c["schema"] in model and c["table_name"] in model[c["schema"]]:
            model[c["schema"]][c["table_name"]]["columns"].append(col)

    # Ordem física (attnum)
    for sch in model:
        for tb in model[sch]:
            model[sch][tb]["columns"].sort(key=lambda r: r["attnum"])
    return model


# =========================
# Export DOCX
# =========================
def export_docx(model, titulo, dbname, out_path):
    if Document is None:
        raise RuntimeError("python-docx não está instalado. Rode: pip install python-docx")

    doc = Document()
    h = doc.add_heading(f"{titulo} — {dbname}", level=0)
    h.alignment = WD_ALIGN_PARAGRAPH.CENTER
    doc.add_paragraph("Este documento lista entidades (tabelas/visões) e seus atributos por schema.")

    for schema in sorted(model.keys()):
        doc.add_heading(f"Schema: {schema}", level=1)

        for table in sorted(model[schema].keys()):
            tinfo = model[schema][table]
            doc.add_heading(f"Entidade: {table.upper()}", level=2)
            doc.add_paragraph(tinfo["comment"] or "—")

            tbl = doc.add_table(rows=1, cols=7)
            try:
                tbl.style = "Light Grid Accent 1"
            except Exception:
                tbl.style = "Table Grid"

            hdr = ["Atributo", "Descrição", "Domínio", "Tamanho", "P", "F", "Null"]
            for i, txt in enumerate(hdr):
                run = tbl.rows[0].cells[i].paragraphs[0].add_run(txt)
                run.bold = True

            for col in tinfo["columns"]:
                row = tbl.add_row().cells
                row[0].text = col["name"]
                row[1].text = col["comment"] or ""
                row[2].text = col["domain"]
                row[3].text = col["size"] or ""
                row[4].text = "X" if col["is_pk"] else ""
                row[5].text = "X" if col["is_fk"] else ""
                row[6].text = "X" if col["nullable"] else ""

            doc.add_paragraph()

    doc.save(out_path)


# =========================
# Export HTML
# =========================
def export_html(model, dbname, out_path):
    import html, datetime
    def esc(s):
        return html.escape("" if s is None else str(s))

    now = datetime.datetime.now().strftime("%d/%m/%Y %H:%M")
    parts = []
    parts.append('<!DOCTYPE html>')
    parts.append('<html lang="pt-br"><head>')
    parts.append('<meta charset="utf-8">')
    parts.append('<meta name="viewport" content="width=device-width,initial-scale=1">')
    parts.append(f"<title>Dicionário de Dados — {esc(dbname)}</title>")
    parts.append("""
<style>
:root{--line:#e5e7eb;--muted:#6b7280;--accent:#eef2ff;--bg:#ffffff;}
*{box-sizing:border-box}
body{font-family:system-ui,-apple-system,Segoe UI,Roboto,Arial,sans-serif;margin:24px;line-height:1.35;background:var(--bg)}
header{position:sticky;top:0;background:var(--bg);padding:8px 0 12px;margin-bottom:16px;border-bottom:1px solid var(--line);z-index:2}
h1{margin:0 0 6px 0;font-size:28px}
.meta{color:var(--muted);font-size:13px;margin-bottom:8px}
#q{width:100%;max-width:520px;padding:10px 12px;border:1px solid var(--line);border-radius:10px;font-size:15px}
nav#toc{background:#fafafa;border:1px solid var(--line);border-radius:12px;padding:12px;margin:16px 0 24px}
nav#toc h2{margin:0 0 8px 0;font-size:16px}
nav#toc ul{margin:0;padding-left:20px}
section.entity{margin:12px 0 28px}
details>summary{cursor:pointer;font-weight:600;margin:8px 0}
table{width:100%;border-collapse:collapse;margin:8px 0 24px;border:1px solid var(--line)}
th,td{border:1px solid var(--line);padding:6px 8px;vertical-align:top}
th{background:var(--accent);position:sticky;top:56px;z-index:1}
td.c{text-align:center;width:50px}
.comment{color:#111;margin:2px 0 8px 0}
.badge{display:inline-block;padding:2px 8px;border-radius:999px;background:#f3f4f6;color:#374151;font-size:12px;margin-left:6px}
.schema-title{margin-top:24px}
small.mono{font-family:ui-monospace,SFMono-Regular,Menlo,Consolas,monospace;color:var(--muted)}
</style>
""")
    parts.append("</head><body>")

    # Header + busca
    parts.append(f"<header><h1>Dicionário de Dados — {esc(dbname)}</h1>")
    parts.append(f"<div class='meta'>Gerado em {esc(now)}</div>")
    parts.append("<input id='q' type='search' placeholder='Pesquisar (schema, tabela, coluna...)' autofocus>")
    parts.append("</header>")

    # Sumário
    parts.append("<nav id='toc'><h2>Sumário</h2><ul>")
    for schema in sorted(model.keys()):
        sid = f"schema_{schema}".replace(' ','_')
        parts.append(f"<li><a href='#{esc(sid)}'>{esc(schema)}</a><ul>")
        for table in sorted(model[schema].keys()):
            tid = f"t_{schema}_{table}".replace(' ','_')
            parts.append(f"<li><a href='#{esc(tid)}'>{esc(table)}</a></li>")
        parts.append("</ul></li>")
    parts.append("</ul></nav>")

    # Conteúdo
    for schema in sorted(model.keys()):
        sid = f"schema_{schema}".replace(' ','_')
        parts.append(f"<h2 class='schema-title' id='{esc(sid)}'>Schema: {esc(schema)}</h2>")

        for table in sorted(model[schema].keys()):
            tinfo = model[schema][table]
            tid = f"t_{schema}_{table}".replace(' ','_')
            parts.append(f"<section class='entity' id='{esc(tid)}'>")
            parts.append(f"<details open><summary>Entidade: {esc(table)}"
                         f"<span class='badge'>{'view' if tinfo['kind'] in ('v','m') else 'table'}</span>"
                         "</summary>")
            parts.append(f"<p class='comment'>{esc(tinfo['comment'] or '—')}</p>")

            parts.append("<table><thead><tr>"
                         "<th>Atributo</th><th>Descrição</th><th>Domínio</th>"
                         "<th>Tamanho</th><th>P</th><th>F</th><th>Null</th>"
                         "</tr></thead><tbody>")
            for col in tinfo["columns"]:
                xP = 'X' if col["is_pk"] else ''
                xF = 'X' if col["is_fk"] else ''
                xN = 'X' if col["nullable"] else ''
                parts.append(
                    "<tr>"
                    f"<td>{esc(col['name'])}</td>"
                    f"<td>{esc(col['comment'])}</td>"
                    f"<td><small class='mono'>{esc(col['domain'])}</small></td>"
                    f"<td>{esc(col['size'] or '')}</td>"
                    f"<td class='c'>{xP}</td>"
                    f"<td class='c'>{xF}</td>"
                    f"<td class='c'>{xN}</td>"
                    "</tr>"
                )
            parts.append("</tbody></table></details></section>")

    # Busca simples (client-side)
    parts.append("""
<script>
const q = document.getElementById('q');
q.addEventListener('input', () => {
  const s = q.value.toLowerCase();
  document.querySelectorAll('section.entity').forEach(sec => {
    const show = sec.textContent.toLowerCase().includes(s);
    sec.style.display = show ? '' : 'none';
  });
});
</script>
""")

    parts.append("</body></html>")
    with open(out_path, "w", encoding="utf-8") as f:
        f.write("".join(parts))


# =========================
# Main
# =========================
def main():
    print("=== Gerador de Dicionário de Dados (PostgreSQL) ===\n")
    host = ask("Host", "127.0.0.1")
    port = ask("Porta", "5432")
    db   = ask("Banco (dbname)", required=True)
    user = ask("Usuário", required=True)
    pwd  = getpass.getpass("Senha: ")

    incluir_views = ask_bool("Incluir views e materialized views?", True)

    out_docx = ask("Arquivo DOCX de saída (vazio para não gerar)", f"dicionario_{db}.docx")
    out_html = ask("Arquivo HTML de saída (vazio para não gerar)", f"dicionario_{db}.html")

    conn = open_conn(host, port, db, user, pwd)
    try:
        schemas = get_user_schemas(conn)
        if not schemas:
            print("Nenhum schema de usuário encontrado.")
            return
        print(f"Schemas detectados ({len(schemas)}): {', '.join(schemas)}")

        print("Coletando metadados...")
        tables  = get_tables(conn, schemas, incluir_views)
        columns = get_columns(conn, schemas)
        pks     = get_pk_flags(conn, schemas)
        fks     = get_fk_flags(conn, schemas)

        model = build_model(tables, columns, pks, fks)

        if out_docx:
            print(f"Gerando DOCX: {out_docx}")
            export_docx(model, "Dicionário de Dados", db, out_docx)
            print("DOCX gerado.")

        if out_html:
            print(f"Gerando HTML: {out_html}")
            export_html(model, db, out_html)
            print("HTML gerado.")

        print("\nConcluído.")
    finally:
        conn.close()


if __name__ == "__main__":
    main()
