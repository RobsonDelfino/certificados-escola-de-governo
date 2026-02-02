import re
import io
import json
import zipfile
import hmac
import hashlib
from datetime import datetime, date

import pandas as pd
import streamlit as st
import requests

from pypdf import PdfReader, PdfWriter
from reportlab.pdfgen import canvas
from reportlab.platypus import Paragraph
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.enums import TA_JUSTIFY
from xml.sax.saxutils import escape as html_escape


LAYOUT_PATH = "layout.json"

def format_cpf(cpf11: str) -> str:
    c = only_digits(cpf11)
    if len(c) != 11:
        return c
    return f"{c[:3]}.{c[3:6]}.{c[6:9]}-{c[9:]}"


def only_digits(v: str) -> str:
    return re.sub(r"\D", "", str(v or "")).strip()


def parse_date_to_iso(v) -> str:
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return ""
    if isinstance(v, (pd.Timestamp, datetime)):
        return v.date().isoformat()
    if isinstance(v, date):
        return v.isoformat()

    s = str(v).strip()
    if not s:
        return ""

    for fmt in ("%Y-%m-%d", "%d/%m/%Y", "%d-%m-%Y"):
        try:
            return datetime.strptime(s, fmt).date().isoformat()
        except ValueError:
            pass
    return ""


def format_date_br(iso_str: str) -> str:
    s = (iso_str or "").strip()
    if not s:
        return ""
    for fmt in ("%Y-%m-%d", "%d/%m/%Y", "%d-%m-%Y"):
        try:
            d = datetime.strptime(s, fmt).date()
            return d.strftime("%d/%m/%Y")
        except ValueError:
            pass
    return s


def sha256_hex(s: str) -> str:
    return hashlib.sha256(s.encode("utf-8")).hexdigest()


def admin_check(user: str, pwd: str) -> bool:
    admin_user = st.secrets.get("admin_user", "")
    admin_salt = st.secrets.get("admin_salt", "")
    admin_hash = st.secrets.get("admin_hash", "")

    if not admin_user or not admin_salt or not admin_hash:
        return True

    if user != admin_user:
        return False

    calc = sha256_hex(admin_salt + pwd)
    return hmac.compare_digest(calc, admin_hash)


def load_layout() -> dict:
    with open(LAYOUT_PATH, "r", encoding="utf-8") as f:
        return json.load(f)


def api_get(action: str, params: dict) -> dict:
    url = st.secrets["apps_script_url"]
    p = {"action": action}
    p.update(params or {})

    r = requests.get(url, params=p, timeout=30, allow_redirects=True)

    # tenta JSON
    try:
        return r.json()
    except Exception:
        snippet = (r.text or "")[:800].replace("\n", " ").replace("\r", " ")
        ct = (r.headers.get("content-type") or "")
        raise RuntimeError(
            f"Resposta nao-JSON do Apps Script para action={action}. "
            f"HTTP={r.status_code} content-type={ct}. Inicio: {snippet}"
        )



def api_post(payload: dict) -> dict:
    url = st.secrets["apps_script_url"]
    r = requests.post(url, json=payload, timeout=60)
    r.raise_for_status()
    return r.json()


def api_validate(code: str) -> dict:
    return api_get("validate", {"code": code})


def api_list_by_cpf_dn(cpf11: str, dn_iso: str) -> dict:
    token = st.secrets.get("apps_token", "")
    return api_get("list", {"cpf": cpf11, "dn": dn_iso, "token": token})


def api_append_batch(rows: list[dict]) -> dict:
    token = st.secrets.get("apps_token", "")
    payload = {"action": "append_batch", "token": token, "rows": rows}
    return api_post(payload)


def api_update(id_certificado: int, patch: dict) -> dict:
    token = st.secrets.get("apps_token", "")
    payload = {"action": "update", "token": token, "id_certificado": id_certificado, "patch": patch}
    return api_post(payload)


def api_soft_delete(id_certificado: int) -> dict:
    token = st.secrets.get("apps_token", "")
    payload = {"action": "soft_delete", "token": token, "id_certificado": id_certificado}
    return api_post(payload)


def api_admin_list() -> dict:
    token = st.secrets.get("apps_token", "")
    return api_get("admin_list", {"token": token, "include_excluidos": "1"})


COLUNAS_UPLOAD = [
    "nome",
    "cpf",
    "data_nascimento",
    "curso",
    "data_conclusao",
    "carga_horaria",
    "ementa",
]


def template_upload_bytes() -> bytes:
    df = pd.DataFrame([{c: "" for c in COLUNAS_UPLOAD}])
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as w:
        df.to_excel(w, index=False, sheet_name="upload_certificados")
    return buf.getvalue()


def normalize_upload_df(df: pd.DataFrame) -> pd.DataFrame:
    missing = [c for c in COLUNAS_UPLOAD if c not in df.columns]
    if missing:
        raise ValueError("Faltam colunas no XLSX: " + ", ".join(missing))

    d = df[COLUNAS_UPLOAD].copy()

    d["cpf"] = d["cpf"].astype(str).apply(only_digits)
    d["data_nascimento"] = d["data_nascimento"].apply(parse_date_to_iso)
    d["data_conclusao"] = d["data_conclusao"].apply(parse_date_to_iso)

    bad_cpf = d["cpf"].str.len().ne(11)
    if bad_cpf.any():
        raise ValueError(f"CPF inválido (não tem 11 dígitos) em {int(bad_cpf.sum())} linha(s).")

    bad_dn = d["data_nascimento"].astype(str).str.len().ne(10)
    if bad_dn.any():
        raise ValueError(f"data_nascimento inválida em {int(bad_dn.sum())} linha(s). Use YYYY-MM-DD ou DD/MM/AAAA.")

    for c in ["nome", "curso"]:
        bad = d[c].astype(str).str.strip().eq("")
        if bad.any():
            raise ValueError(f"Campo obrigatório vazio ({c}) em {int(bad.sum())} linha(s).")

    d["carga_horaria"] = d["carga_horaria"].astype(str).fillna("")
    d["ementa"] = d["ementa"].astype(str).fillna("")
    return d


def paragraph_in_box(
    c: canvas.Canvas,
    text: str,
    x: float, y: float, w: float, h: float,
    font_name: str, font_size: int, leading: int,
    min_size: int = 8,
    draw_box: bool = False
) -> None:
    t = (text or "").strip().replace("\n", "<br/>")
    if not t:
        t = " "

    if draw_box:
        c.rect(x, y, w, h)

    base = ParagraphStyle(
        "p",
        fontName=font_name,
        fontSize=font_size,
        leading=leading,
        alignment=TA_JUSTIFY,
    )

    for fs in range(font_size, min_size - 1, -1):
        style = ParagraphStyle("p_try", parent=base, fontSize=fs, leading=max(fs + 2, 10))
        p = Paragraph(t, style)
        _, ph = p.wrap(w, h)
        if ph <= h:
            p.drawOn(c, x, y + (h - ph))
            return

    style = ParagraphStyle("p_min", parent=base, fontSize=min_size, leading=max(min_size + 2, 10))
    p = Paragraph(t, style)
    _, ph = p.wrap(w, h)
    p.drawOn(c, x, y + (h - min(ph, h)))


def overlay_front(page_w: float, page_h: float, row: dict, layout: dict) -> bytes:
    buf = io.BytesIO()
    c = canvas.Canvas(buf, pagesize=(page_w, page_h))
    front = layout["front"]

    name_cfg = front["name"]
    c.setFont(name_cfg["font"], int(name_cfg["size"]))
    c.drawCentredString(float(name_cfg["x"]), float(name_cfg["y"]), str(row.get("nome", "")).strip())

    cpf_fmt = html_escape(format_cpf(str(row.get("cpf", ""))))

    curso_raw = str(row.get("curso", "")).strip()
    curso = html_escape(curso_raw)

    ch = html_escape(str(row.get("carga_horaria", "")).strip())
    dc_br = html_escape(format_date_br(str(row.get("data_conclusao", "")).strip()))

    texto = f"inscrito(a) no CPF {cpf_fmt}, pela conclusão do curso <b>{curso}</b>, com carga horária de {ch} horas, concluído em {dc_br}."

    box = front["details_box"]
    paragraph_in_box(
        c, texto,
        float(box["x"]), float(box["y"]),
        float(box["w"]), float(box["h"]),
        box["font"], int(box["size"]), int(box["leading"]),
        min_size=9,
        draw_box=False,
    )

    cod = str(row.get("cod_validacao", "")).strip()
    code_cfg = front["code"]
    c.setFont(code_cfg["font"], int(code_cfg["size"]))
    c.drawString(float(code_cfg["x"]), float(code_cfg["y"]), f"Código de validação: {cod}")

    app_base_url = st.secrets.get("app_base_url", "").strip()
    if app_base_url:
        url = app_base_url.rstrip("/") + "/?code=" + cod
        url_cfg = front["url"]
        c.setFont(url_cfg["font"], int(url_cfg["size"]))
        c.drawString(float(url_cfg["x"]), float(url_cfg["y"]), url)

    c.showPage()
    c.save()
    return buf.getvalue()


def overlay_back(page_w: float, page_h: float, row: dict, layout: dict) -> bytes:
    buf = io.BytesIO()
    c = canvas.Canvas(buf, pagesize=(page_w, page_h))

    back_cfg = layout.get("back", {})
    e_box = back_cfg["ementa_box"]

    paragraph_in_box(
        c,
        str(row.get("ementa", "")),
        float(e_box["x"]), float(e_box["y"]),
        float(e_box["w"]), float(e_box["h"]),
        e_box["font"], int(e_box["size"]), int(e_box["leading"]),
        min_size=int(e_box.get("min_size", 8)),
        draw_box=False,
    )

    code_cfg = back_cfg.get("code") or layout["front"]["code"]
    cod = str(row.get("cod_validacao", "")).strip()
    c.setFont(code_cfg["font"], int(code_cfg["size"]))
    c.drawString(float(code_cfg["x"]), float(code_cfg["y"]), f"Código de validação: {cod}")

    c.showPage()
    c.save()
    return buf.getvalue()


def generate_pdf_2pages(row: dict) -> bytes:
    layout = load_layout()
    template_path = layout["template_pdf_path"]

    reader = PdfReader(template_path)
    if len(reader.pages) < 2:
        raise ValueError("O template PDF precisa ter 2 páginas (frente e verso).")

    p1 = reader.pages[0]
    w1, h1 = float(p1.mediabox.width), float(p1.mediabox.height)
    o1 = PdfReader(io.BytesIO(overlay_front(w1, h1, row, layout))).pages[0]
    p1.merge_page(o1)

    p2 = reader.pages[1]
    w2, h2 = float(p2.mediabox.width), float(p2.mediabox.height)
    o2 = PdfReader(io.BytesIO(overlay_back(w2, h2, row, layout))).pages[0]
    p2.merge_page(o2)

    writer = PdfWriter()
    writer.add_page(p1)
    writer.add_page(p2)

    out = io.BytesIO()
    writer.write(out)
    return out.getvalue()


def show_validation_block(where_key: str = "validacao_login"):
    st.write("Validar certificado")
    with st.form(where_key):
        code = st.text_input("Código de validação", value="")
        ok = st.form_submit_button("Validar")
    if not ok:
        return

    code = (code or "").strip()
    if not code:
        st.error("Informe o código.")
        return

    try:
        res = api_validate(code)
    except Exception as e:
        st.error(f"Falha ao consultar validação: {e}")
        return

    if res.get("ok") and res.get("valid"):
        data = res.get("data", {})
        out = [
            ("nome", data.get("nome", "")),
            ("cpf", data.get("cpf", "")),
            ("curso", data.get("curso", "")),
            ("data_conclusao", data.get("data_conclusao", "")),
            ("carga_horaria", data.get("carga_horaria", "")),
        ]
        st.table(pd.DataFrame(out, columns=["campo", "valor"]))

    else:
        st.write("Não encontrado ou inválido.")


def page_login_usuario():
    st.write("Acessar certificados")

    if "user_logged" not in st.session_state:
        st.session_state["user_logged"] = False
        st.session_state["user_rows"] = []
        st.session_state["user_cpf"] = ""
        st.session_state["user_dn"] = ""

    if st.session_state["user_logged"]:
        col1, col2 = st.columns([3, 1])
        with col1:
            st.write("Usuário autenticado.")
            st.write("CPF:", st.session_state["user_cpf"])
            st.write("Data de nascimento:", st.session_state["user_dn"])
        with col2:
            if st.button("Sair"):
                st.session_state["user_logged"] = False
                st.session_state["user_rows"] = []
                st.session_state["user_cpf"] = ""
                st.session_state["user_dn"] = ""
                st.rerun()

        rows = st.session_state["user_rows"]
        st.write("Certificados encontrados:", len(rows))

        zip_buf = io.BytesIO()
        with zipfile.ZipFile(zip_buf, "w", compression=zipfile.ZIP_DEFLATED) as z:
            for row in rows:
                idc = str(row.get("id_certificado", "CERT"))
                curso = re.sub(r"[^\w\- ]+", "", str(row.get("curso", "curso"))).strip().replace(" ", "_")
                fname = f"{idc}_{curso}.pdf"

                pdf_bytes = generate_pdf_2pages(row)

                st.download_button(
                    label=f"Baixar PDF id {idc} ({row.get('curso','')})",
                    data=pdf_bytes,
                    file_name=fname,
                    mime="application/pdf",
                )
                z.writestr(fname, pdf_bytes)

        st.download_button(
            label="Baixar tudo em ZIP",
            data=zip_buf.getvalue(),
            file_name="certificados.zip",
            mime="application/zip",
        )

        st.divider()
        show_validation_block("validacao_dentro_login")
        return

    with st.form("form_login"):
        cpf = st.text_input("CPF")
        dn = st.date_input(
            "Data de nascimento",
            value=None,
            format="DD/MM/YYYY",
            min_value=date(1900, 1, 1),
            max_value=date.today(),
        )
        entrar = st.form_submit_button("Entrar")

    if entrar:
        cpf11 = only_digits(cpf)
        if len(cpf11) != 11 or dn is None:
            st.error("Informe CPF e data de nascimento.")
            return

        try:
            res = api_list_by_cpf_dn(cpf11, dn.isoformat())
        except Exception as e:
            st.error(f"Falha ao consultar: {e}")
            return

        if not res.get("ok"):
            st.error(f"Falha na busca: {res.get('error', 'erro desconhecido')}")
            return

        rows = res.get("rows", [])
        if not rows:
            st.error("CPF e data de nascimento não encontrados ou sem certificados ativos.")
            return

        st.session_state["user_logged"] = True
        st.session_state["user_rows"] = rows
        st.session_state["user_cpf"] = cpf11
        st.session_state["user_dn"] = dn.strftime("%d/%m/%Y")
        st.rerun()

    st.divider()
    show_validation_block("validacao_login")


def page_validar_publico():
    st.write("Validação pública de certificado")
    show_validation_block("validacao_publica_tab")


import math
from datetime import date

def page_admin():
    st.write("Admin")

    if "admin_ok" not in st.session_state:
        st.session_state["admin_ok"] = False

    if not st.session_state["admin_ok"]:
        with st.form("form_admin_login"):
            u = st.text_input("Usuário admin")
            p = st.text_input("Senha admin", type="password")
            ok = st.form_submit_button("Entrar")
        if ok:
            if admin_check(u, p):
                st.session_state["admin_ok"] = True
                st.rerun()
            else:
                st.error("Acesso negado.")
        return

    c1, c2 = st.columns([3, 1])
    with c1:
        st.write("Acesso admin liberado.")
    with c2:
        if st.button("Sair do admin"):
            st.session_state["admin_ok"] = False
            for k in ["admin_all_rows", "admin_page", "admin_selected_id", "admin_filters_sig"]:
                st.session_state.pop(k, None)
            st.rerun()

    st.write("Importação em lote (XLSX)")

    st.download_button(
        label="Baixar planilha padrão de upload",
        data=template_upload_bytes(),
        file_name="template_upload_certificados.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )

    up = st.file_uploader("Enviar XLSX preenchido", type=["xlsx"], accept_multiple_files=False)
    if up is not None and st.button("Importar para a base"):
        try:
            df = pd.read_excel(up, dtype=str)
            dfn = normalize_upload_df(df)
            rows = dfn.to_dict(orient="records")
            res = api_append_batch(rows)
        except Exception as e:
            st.error(f"Falha na importação: {e}")
            return

        st.write("Importação concluída. Itens inseridos:", len(res.get("appended", [])))
        st.session_state.pop("admin_all_rows", None)  # força recarregar lista

    st.divider()
    st.write("Certificados cadastrados")

    a1, a2 = st.columns([2, 1])
    with a1:
        if st.button("Atualizar lista"):
            st.session_state.pop("admin_all_rows", None)
            st.session_state.pop("admin_selected_id", None)
    with a2:
        pass

    if "admin_all_rows" not in st.session_state:
        try:
            res = api_admin_list()
        except Exception as e:
            st.error(f"Falha ao carregar lista: {e}")
            return
        if not res.get("ok"):
            st.error(f"Falha ao carregar lista: {res.get('error', 'erro desconhecido')}")
            return
        st.session_state["admin_all_rows"] = res.get("rows", [])

    all_rows = st.session_state.get("admin_all_rows", [])
    if not all_rows:
        st.info("Nenhum certificado encontrado na base.")
        return

    df_all = pd.DataFrame(all_rows)

    # garante colunas
    for col in ["id_certificado", "cod_validacao", "nome", "cpf", "data_nascimento", "curso",
                "data_conclusao", "carga_horaria", "status", "ementa"]:
        if col not in df_all.columns:
            df_all[col] = ""

    # prepara data_conclusao como date para filtro
    dc = pd.to_datetime(df_all["data_conclusao"], errors="coerce")
    df_all["_dc_date"] = dc.dt.date

    # limites do filtro de data
    min_dc = df_all["_dc_date"].dropna().min()
    max_dc = df_all["_dc_date"].dropna().max()
    if pd.isna(min_dc) or min_dc is None:
        min_dc = date(2000, 1, 1)
    if pd.isna(max_dc) or max_dc is None:
        max_dc = date.today()

    # filtros
    f_status, f_cpf, f_nome, f_curso = st.columns([2, 2, 3, 3])  # mais espaço para status
    with f_status:
        filtro_status = st.selectbox("status", ["TODOS", "ATIVO", "EXCLUIDO"], index=0, key="f_status")
    with f_cpf:
        filtro_cpf = st.text_input("cpf (contém)", key="f_cpf")
    with f_nome:
        filtro_nome = st.text_input("nome (contém)", key="f_nome")
    with f_curso:
        filtro_curso = st.text_input("curso (contém)", key="f_curso")

    d1, d2 = st.columns([1, 1])
    with d1:
        data_ini = st.date_input(
            "data conclusão inicial",
            value=min_dc,
            min_value=min_dc,
            max_value=max_dc,
            format="DD/MM/YYYY",
            key="f_dt_ini",
        )
    with d2:
        data_fim = st.date_input(
            "data conclusão final",
            value=max_dc,
            min_value=min_dc,
            max_value=max_dc,
            format="DD/MM/YYYY",
            key="f_dt_fim",
        )

    # assinatura para resetar paginação quando filtro muda
    filters_sig = (filtro_status, filtro_cpf, filtro_nome, filtro_curso, str(data_ini), str(data_fim))
    if st.session_state.get("admin_filters_sig") != filters_sig:
        st.session_state["admin_filters_sig"] = filters_sig
        st.session_state["admin_page"] = 1
        st.session_state.pop("admin_selected_id", None)

    df = df_all.copy()

    if filtro_status != "TODOS":
        df = df[df["status"].astype(str).str.upper().eq(filtro_status)]

    if filtro_cpf.strip():
        cpf_digits = only_digits(filtro_cpf)
        if cpf_digits:
            df = df[df["cpf"].astype(str).apply(only_digits).str.contains(cpf_digits, na=False)]

    if filtro_nome.strip():
        s = filtro_nome.strip().lower()
        df = df[df["nome"].astype(str).str.lower().str.contains(s, na=False)]

    if filtro_curso.strip():
        s = filtro_curso.strip().lower()
        df = df[df["curso"].astype(str).str.lower().str.contains(s, na=False)]

    # filtro por intervalo de data_conclusao
    if data_ini and data_fim:
        ini = data_ini
        fim = data_fim
        if ini > fim:
            ini, fim = fim, ini
        df = df[(df["_dc_date"].notna()) & (df["_dc_date"] >= ini) & (df["_dc_date"] <= fim)]

    # ordena por id numérico desc quando possível
    df["_idnum"] = pd.to_numeric(df["id_certificado"], errors="coerce")
    df = df.sort_values(by="_idnum", ascending=False, na_position="last").drop(columns=["_idnum"])

    st.write("Itens filtrados:", len(df))

    # paginação (até 300)
    if "admin_page" not in st.session_state:
        st.session_state["admin_page"] = 1

    pcol1, pcol2, pcol3, pcol4 = st.columns([2, 1, 1, 1])
    with pcol1:
        page_size = st.selectbox("itens por página", [25, 50, 100, 200, 300], index=2, key="page_size")
    total_pages = max(1, math.ceil(len(df) / page_size))
    st.session_state["admin_page"] = max(1, min(st.session_state["admin_page"], total_pages))

    with pcol2:
        if st.button("Anterior", disabled=st.session_state["admin_page"] <= 1):
            st.session_state["admin_page"] -= 1
            st.session_state.pop("admin_selected_id", None)
            st.rerun()
    with pcol3:
        st.write(f"Página {st.session_state['admin_page']} de {total_pages}")
    with pcol4:
        if st.button("Próxima", disabled=st.session_state["admin_page"] >= total_pages):
            st.session_state["admin_page"] += 1
            st.session_state.pop("admin_selected_id", None)
            st.rerun()

    start = (st.session_state["admin_page"] - 1) * page_size
    end = start + page_size
    df_page = df.iloc[start:end].reset_index(drop=True)

    # tabela sem id_certificado e sem cod_validacao
    cols_show = ["nome", "cpf", "data_nascimento", "curso", "data_conclusao", "carga_horaria", "status"]
    df_table = df_page[cols_show].copy()

    # clique na linha para selecionar (abre edição/exclusão)
    # precisa de streamlit com seleção em dataframe
    try:
        ev = st.dataframe(
            df_table,
            use_container_width=True,
            height=420,
            hide_index=True,
            on_select="rerun",
            selection_mode="single-row",
            key=f"tbl_{st.session_state['admin_page']}",
        )
        sel = getattr(ev, "selection", None)
        if sel and sel.rows:
            row_idx = sel.rows[0]
            rid = df_page.loc[row_idx, "id_certificado"]
            st.session_state["admin_selected_id"] = str(rid).strip()
    except TypeError:
        st.error("Sua versão do Streamlit não suporta clique/seleção em tabela. Atualize o Streamlit para usar edição por clique.")
        return

    selected_id = st.session_state.get("admin_selected_id")
    if not selected_id:
        st.info("Clique em uma linha da tabela para abrir edição/exclusão.")
        return

    # carrega registro selecionado (na base completa)
    sel_df = df_all[df_all["id_certificado"].astype(str).str.strip().eq(str(selected_id))]
    if sel_df.empty:
        st.error("Registro selecionado não encontrado. Atualize a lista.")
        return
    row = sel_df.iloc[0].to_dict()

    st.divider()
    st.write("Edição do certificado selecionado")

    with st.form("form_edit_selected"):
        nome = st.text_input("nome", value=str(row.get("nome", "")))
        curso = st.text_input("curso", value=str(row.get("curso", "")))
        data_conclusao = st.text_input("data_conclusao (YYYY-MM-DD)", value=str(row.get("data_conclusao", "")))
        carga_horaria = st.text_input("carga_horaria", value=str(row.get("carga_horaria", "")))
        ementa = st.text_area("ementa", value=str(row.get("ementa", "")), height=200)
        status = st.selectbox("status", ["ATIVO", "EXCLUIDO"], index=0 if str(row.get("status","ATIVO")).upper()=="ATIVO" else 1)

        salvar = st.form_submit_button("Salvar alterações")

    if salvar:
        patch = {
            "nome": nome,
            "curso": curso,
            "data_conclusao": data_conclusao.strip(),
            "carga_horaria": carga_horaria,
            "ementa": ementa,
            "status": status,
        }
        try:
            api_update(int(selected_id), patch)
        except Exception as e:
            st.error(f"Falha ao salvar: {e}")
            return

        st.success("Alterações salvas.")
        st.session_state.pop("admin_all_rows", None)
        st.session_state.pop("admin_selected_id", None)
        st.rerun()

    st.divider()
    confirm = st.checkbox("Confirmo a exclusão (status = EXCLUIDO)")
    if st.button("Excluir certificado selecionado", disabled=not confirm):
        try:
            api_soft_delete(int(selected_id))
        except Exception as e:
            st.error(f"Falha ao excluir: {e}")
            return

        st.success("Certificado excluído (status = EXCLUIDO).")
        st.session_state.pop("admin_all_rows", None)
        st.session_state.pop("admin_selected_id", None)
        st.rerun()


def main():
    st.set_page_config(page_title="Certificados", layout="centered")

    st.title("Escola de Governo - Criciúma")

    tab1, tab2 = st.tabs(["Acessar certificados", "Admin"])
    with tab1:
        page_login_usuario()  # essa página já chama show_validation_block no final
    with tab2:
        page_admin()


if __name__ == "__main__":
    main()
