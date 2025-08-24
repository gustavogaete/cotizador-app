# -*- coding: utf-8 -*-
import streamlit as st
import yaml
import streamlit_authenticator as stauth
from pathlib import Path
import os
import sqlite3, time

def _render_empresa_section():
    st.header("Selecciona la Empresa que Emite la Cotización")
    emp_keys = list(EMPRESAS.keys())
    current_emp = st.session_state.get("empresa_emisora", (emp_keys[0] if emp_keys else ""))
    emp_index = emp_keys.index(current_emp) if current_emp in emp_keys else 0
    empresa_sel = st.selectbox("Empresa emisora", emp_keys, index=emp_index, key="empresa_emisora")
    emp = EMPRESAS.get(empresa_sel, {})
    st.markdown(f"<div style='background:#F0F2F6;padding:0.6rem 0.9rem;border-radius:10px;'><strong>{emp.get('razon','')}</strong><br>"
                f"RUT: {emp.get('rut','')}<br>"
                f"{emp.get('giro','')}<br>"
                f"{emp.get('direccion','')}<br>"
                f"Fono: {emp.get('fono','')} · Mail: {emp.get('mail','')}</div>", unsafe_allow_html=True)

APP_VERSION = "v7.7.19"
IVA_RATE = 19

# --- AUTENTICACIÓN ---
CONFIG_PATH = Path(__file__).resolve().parent / "users.yaml"
if not CONFIG_PATH.exists():
    st.error(f"No se encontró {CONFIG_PATH.name}. Asegúrate de colocarlo junto a este .py")
    st.stop()

with open(CONFIG_PATH, "r", encoding="utf-8") as f:
    config = yaml.safe_load(f)


authenticator = stauth.Authenticate(
    config["credentials"],
    config["cookie"]["name"],
    config["cookie"]["key"],
    config["cookie"]["expiry_days"],
)

fields = {
    "Form name": "Ingreso",
    "Username": "Usuario",
    "Password": "Clave",
    "Login": "Entrar",
}

name, auth_status, username = authenticator.login(fields=fields, location="main")

if auth_status is False:
    st.error("Usuario/clave incorrectos")
    st.stop()
elif auth_status is None:
    st.info("Ingrese sus credenciales")
    st.stop()

authenticator.logout("Cerrar sesión", "sidebar", key="logout_btn")
st.sidebar.markdown(f"**Sesión:** {name} (`{username}`)")
CURRENT_USER = username or "anon"

# --- RUTAS POR USUARIO (multi-tenant) ---
import os
from pathlib import Path
BASE_DATA_ROOT = Path.home() / "COTIZADOR_DATA" / CURRENT_USER
for sub in ["PDF", "EXCEL", "COUNTER"]:
    (BASE_DATA_ROOT / sub).mkdir(parents=True, exist_ok=True)

PDF_DIR     = str(BASE_DATA_ROOT / "PDF")
EXCEL_DIR   = str(BASE_DATA_ROOT / "EXCEL")
COUNTER_DIR = str(BASE_DATA_ROOT / "COUNTER")
CLIENTS_DB_PATH = str(BASE_DATA_ROOT / "clientes.db")

# DB de clientes aislada por usuario
CLIENTS_DB_PATH = str(BASE_DATA_ROOT / "clientes.db")

from costeo_helpers_v3 import (
    _layout_costeo_sheet as apply_costeo_layout,
    _keep_only_cliente_costeo as keep_only_cliente_costeo,
)

def _clients_db():
    os.makedirs(os.path.dirname(CLIENTS_DB_PATH), exist_ok=True)
    conn = sqlite3.connect(CLIENTS_DB_PATH, check_same_thread=False)
    conn.execute("""CREATE TABLE IF NOT EXISTS clients (
        rut TEXT PRIMARY KEY,
        razon TEXT NOT NULL,
        giro TEXT,
        direccion TEXT,
        fono TEXT,
        email TEXT,
        created_at REAL,
        updated_at REAL
    )""")
    return conn

def save_client_from_state():
    rut = (st.session_state.get("cli_rut","") or "").strip().upper()
    razon = (st.session_state.get("cli_razon","") or "").strip().upper()
    if not rut or not razon:
        return False, "RUT y Razón social son obligatorios"
    giro = (st.session_state.get("cli_giro","") or "").strip()
    direccion = (st.session_state.get("cli_dir","") or "").strip()
    fono = (st.session_state.get("cli_fono","") or "").strip()
    email = (st.session_state.get("cli_email","") or "").strip()
    now = time.time()
    conn = _clients_db()
    with conn:
        conn.execute("""INSERT INTO clients(rut,razon,giro,direccion,fono,email,created_at,updated_at)
                        VALUES(?,?,?,?,?,?,?,?)
                        ON CONFLICT(rut) DO UPDATE SET
                          razon=excluded.razon,
                          giro=excluded.giro,
                          direccion=excluded.direccion,
                          fono=excluded.fono,
                          email=excluded.email,
                          updated_at=excluded.updated_at""",
                     (rut, razon, giro, direccion, fono, email, now, now))
    return True, "Cliente guardado/actualizado"

def search_clients(q):
    q = (q or "").strip().upper()
    if not q:
        return []
    conn = _clients_db()
    like = f"%{q}%"
    rows = conn.execute(
        "SELECT rut, razon, giro, direccion, fono, email FROM clients WHERE rut LIKE ? OR razon LIKE ? ORDER BY updated_at DESC",
        (like, like)
    ).fetchall()
    cols = ["rut","razon","giro","direccion","fono","email"]
    return [dict(zip(cols, r)) for r in rows]

def schedule_apply_client(record:dict):
    # Cargar un cliente seleccionado: programar valores y relanzar ANTES de instanciar widgets
    st.session_state["__preload_client"] = record
    st.rerun()
import pandas as pd
import os, re
from datetime import datetime


def _apply_preloaded_client():
    rec = st.session_state.pop("__preload_client", None)
    if rec:
        st.session_state["cli_razon"] = rec.get("razon","")
        st.session_state["cli_rut"] = rec.get("rut","")
        st.session_state["cli_giro"] = rec.get("giro","")
        st.session_state["cli_dir"] = rec.get("direccion","")
        st.session_state["cli_fono"] = rec.get("fono","")
        st.session_state["cli_email"] = rec.get("email","")
PREVIEW_OFFSET_PX = 140

# === DATOS EMPRESAS ===

EMPRESAS = {
    "MARVISA SPA": {
        "rut": "77.548.525-6",
        "giro": "COMERCIO AL POR MENOR DE COMPUTADORES, EQUIPOS PERIFERICOS Y ARTICULOS PARA OFICINA",
        "fono": "+56 9 73893787 (WhatsApp)",
        "direccion": "NEMESIO VICUÑA 2231 - PUENTE ALTO",
        "mail": "marvisaspa@gmail.com",
        "web": "",
        "pago": {
            "tipo":"TRANSFERENCIA ELECTRÓNICA (PAGO A 30 DÍAS)",
            "banco":"BCI",
            "titular":"MARVISA SPA",
            "rut":"77.548.525-6",
            "cta":"26329807",
            "correo":"marvisaspa@gmail.com"
        }
    },
    "TECNO MASTER SPA": {
        "rut": "77.259.879-3",
        "giro": "VENTA AL POR MENOR DE COMPUTADORES, EQUIPOS PERIFERICOS E INSUMOS PARA OFICINA",
        "fono": "+56 9 61629270 (WhatsApp)",
        "direccion": "NEMESIO VICUÑA 2231 - PUENTE ALTO",
        "mail": "contacto@tecno-master.cl",
        "web": "www.tecno-master.cl",
        "pago": {
            "tipo":"TRANSFERENCIA ELECTRÓNICA",
            "banco":"BCI",
            "titular":"TECNO MASTER SPA",
            "rut":"77.259.879-3",
            "cta":"00000000",
            "correo":"contacto@tecno-master.cl"
        }
    }
}
# --- Default empresa emisora ---
try:
    _emp_keys = list(EMPRESAS.keys())
    if _emp_keys:
        st.session_state.setdefault("empresa_emisora", _emp_keys[0])
except Exception:
    pass

ORIGEN_OPCIONES = ["—","COMPRA ÁGIL","LICITACIÓN","TRATO DIRECTO","CORREO ELECTRÓNICO","OTRO"]

# NUEVO: Términos de pago (lista base)
PAY_TERMS = [
    "Pago inmediato",
    "15 días",
    "21 días",
    "30 días",
    "45 días",
    "Fin del siguiente mes",
    "10 días después del fin del siguiente mes",
    "30% ahora, el resto en 60 días",
]

# === UTILIDADES GENERALES ===
def format_miles(n:int)->str:
    try: return f"{int(n):,}".replace(",", ".")
    except: return "0"

def ensure_item_defaults(idx:int):
    st.session_state.setdefault(f"tmp_unidad_{idx}", 1)
    st.session_state.setdefault(f"tmp_precio_{idx}", 0)
    st.session_state.setdefault(f"tmp_tipo_{idx}", "")
    st.session_state.setdefault(f"tmp_modelo_{idx}", "")
    st.session_state.setdefault(f"tmp_pn_{idx}", "")
    st.session_state.setdefault(f"tmp_prov_{idx}", "")

def renumerar_etiquetas_lineas():
    n=1
    for it in st.session_state.get("items",[]):
        for ln in it.get("lineas",[]):
            ln["ITEM"]=f"ITEM {n}"; n+=1

def get_all_labels(items):
    labels=[]
    for it in items:
        for l in it.get("lineas",[]):
            lab=str(l.get("ITEM","ITEM"))
            if lab not in labels: labels.append(lab)
    return labels

def compute_shipping_alloc(items, ship_cost:int, mode:str, sel_label:str):
    n=len(items); alloc={i:0 for i in range(n)}
    if ship_cost<=0 or n==0: return alloc
    if mode=="Sumar a un ítem específico":
        target_idx=None
        for i,it in enumerate(items):
            if any(str(l.get("ITEM",""))==str(sel_label) for l in it.get("lineas",[])):
                target_idx=i; break
        if target_idx is None:
            for i,it in enumerate(items):
                if it.get("lineas"): target_idx=i; break
        if target_idx is not None: alloc[target_idx]=int(ship_cost)
        return alloc
    active=[i for i,it in enumerate(items) if it.get("lineas")]
    m=len(active)
    if m==0: return alloc
    share=ship_cost//m
    for i in active[:-1]: alloc[i]=share
    alloc[active[-1]]=ship_cost - share*(m-1)
    return alloc

def _safe_filename(s:str)->str:
    s=(s or "").strip()
    s=re.sub(r"[^\w\s\-\.]","",s,flags=re.UNICODE)
    s=re.sub(r"\s+","_",s)
    return s[:80] if s else ""

def _next_correlativo(year:int)->str:
    if not os.path.exists(COUNTER_DIR):
        os.makedirs(COUNTER_DIR, exist_ok=True)
    path=os.path.join(COUNTER_DIR, f"correlativo_{year}.txt")
    n=0
    try:
        if os.path.exists(path):
            with open(path,"r",encoding="utf-8") as f:
                n=int(f.read().strip() or "0")
    except: n=0
    n+=1
    try:
        with open(path,"w",encoding="utf-8") as f: f.write(str(n))
    except: pass
    return f"COT{n:02d}_{year}"

def get_correlativo()->str:
    year=datetime.now().year
    if st.session_state.get("_correl_year")!=year or "_correl_str" not in st.session_state:
        st.session_state["_correl_str"]=_next_correlativo(year)
        st.session_state["_correl_year"]=year
    return st.session_state["_correl_str"]

def get_filename_base_current()->str:
    correl=get_correlativo()
    razon=_safe_filename(st.session_state.get("cli_razon","")) or "CLIENTE"
    idsol=_safe_filename(st.session_state.get("cli_id","")) or "SIN_ID"
    return f"{correl} — {idsol} — {razon}"


def reset_cotizacion_state(keep_empresa=True):
    """Reinicia la cotización y fuerza un nuevo correlativo, sin cerrar la app.
    Evita StreamlitAPIException eliminando claves de widgets (pop) y relanzando la app.
    """
    # recordar empresa actual
    empresa_actual = st.session_state.get("empresa_emisora")

    # limpiar claves temporales de trabajo
    for k in list(st.session_state.keys()):
        if k.startswith(("tmp_", "pct_", "elim_", "dup_", "reset_inputs_")):
            st.session_state.pop(k, None)

    # reiniciar editor de ítems (estructura propia, no widget)
    st.session_state["items"] = [{"nombre": "ITEM", "porcentaje_venta": 10.0, "lineas": []}]
    st.session_state["reset_inputs_0"] = True

    # 🔑 widgets: eliminar claves para que se creen con valores por defecto en el próximo run
    widget_keys = [
        "ship_cost", "ship_mode", "ship_item_label",
        "ship_show_free", "ship_show_breakdown",
        "ship_item_name", "ship_item_desc",
        "cli_razon","cli_rut","cli_giro","cli_dir","cli_fono",
        "cli_email","cli_id","cli_vigencia",
        "cli_origen","pay_terms"
    ]
    for k in widget_keys:
        st.session_state.pop(k, None)

    # mantener (o no) la empresa seleccionada
    if not keep_empresa:
        st.session_state.pop("empresa_emisora", None)
    # si keep_empresa=True, no tocamos esa clave

    # forzar nuevo correlativo para el siguiente run
    st.session_state.pop("_correl_str", None)
    st.session_state.pop("_correl_year", None)

    # relanzar la app (sustituye experimental_rerun)
    st.rerun()
def build_client_dict_from_state()->dict:
    return {
        "RAZÓN SOCIAL":st.session_state.get("cli_razon",""),
        "RUT N°":st.session_state.get("cli_rut",""),
        "GIRO/ACTIVIDAD":st.session_state.get("cli_giro",""),
        "DIRECCIÓN":st.session_state.get("cli_dir",""),
        "FONO":st.session_state.get("cli_fono",""),
        "CORREO ELECTRÓNICO":st.session_state.get("cli_email",""),
        "ID SOLICITUD":st.session_state.get("cli_id",""),
        "ORIGEN DE LA SOLICITUD":"" if st.session_state.get("cli_origen","—")=="—" else st.session_state.get("cli_origen","—"),
        "FECHA DE VIGENCIA":st.session_state.get("cli_vigencia",""),
    }

def h(x:str)->str:
    x = "" if x is None else str(x)
    x = (x.replace("&","&amp;").replace("<","&lt;").replace(">","&gt;")
           .replace('"',"&quot;").replace("'","&#39;"))
    return x

def nl2br(x:str)->str:
    return h(x).replace("\n","<br/>")

def build_preview_table_data(all_items, iva_rate:int, shipping_alloc, ship_cost:int,
                             show_free_label:bool, ship_mode:str, ship_item_label:str,
                             ship_item_name:str, ship_item_desc:str):
    factor=1+iva_rate/100.0
    rows=[]
    for idx,item in enumerate(all_items):
        lines=item.get("lineas",[])
        if not lines: continue

        per_line=[]
        for r in lines:
            unidad=int(r["UNIDAD"]); total_guardado=int(r["VALOR VENTA"])
            punit_neto=int(round((total_guardado/max(1,unidad))/factor))
            total_neto=punit_neto*unidad
            per_line.append({
                "ITEM_LBL":str(r.get("ITEM","ITEM")),
                "UNIDAD":unidad,
                "TIPO":str(r["TIPO"]).strip(),
                "MODELO":str(r["MODELO"]).strip(),
                "PUNIT_NETO":punit_neto,
                "TOTAL_NETO":total_neto
            })
        despacho_total_editor=int(shipping_alloc.get(idx,0))
        despacho_neto_editor=int(round(despacho_total_editor/factor)) if despacho_total_editor else 0
        if ship_cost>0 and show_free_label and per_line:
            if ship_mode=="Sumar a un ítem específico":
                cand_idx=[i for i,L in enumerate(per_line) if L["ITEM_LBL"]==str(ship_item_label)]
                if not cand_idx: cand_idx=[0]
            else:
                cand_idx=list(range(len(per_line)))
            weights=[per_line[i]["TOTAL_NETO"] for i in cand_idx] or [1]
            total_w=sum(weights) if sum(weights)>0 else 1
            base=[(despacho_neto_editor*w)//total_w for w in weights]
            if base: base[-1]+= (despacho_neto_editor - sum(base))
            for k,i_line in enumerate(cand_idx):
                add_neto = base[k]
                if add_neto<=0: continue
                L=per_line[i_line]
                new_total=L["TOTAL_NETO"]=L["TOTAL_NETO"]+add_neto
                L["PUNIT_NETO"]=int(round(new_total/max(1,L["UNIDAD"])))

        for L in per_line:
            articulo = (h(L['TIPO']) if not L['MODELO'] else f"{h(L['TIPO'])}<br/><span style='color:#666'>{h(L['MODELO'])}</span>")
            rows.append([str(L["UNIDAD"]), articulo, f"$ {format_miles(L['PUNIT_NETO'])}", f"$ {format_miles(L['TOTAL_NETO'])}"])

    if ship_cost>0 and not show_free_label:
        ship_neto=int(round(ship_cost/(1+iva_rate/100.)))
        articulo = nl2br(ship_item_name if not ship_item_desc.strip() else f"{ship_item_name}\n{ship_item_desc}")
        rows.append(["1", articulo, f"$ {format_miles(ship_neto)}", f"$ {format_miles(ship_neto)}"])
    return rows

def compute_totales_neto_bruto(all_items, iva_rate:int, shipping_alloc, ship_cost:int, show_free_label:bool):
    factor=1+iva_rate/100.0; total_neto=0; total_bruto_guardado=0
    for idx,item in enumerate(all_items):
        lines=item.get("lineas",[])
        if not lines: continue
        for r in lines:
            unidad=int(r["UNIDAD"]); total_guardado=int(r["VALOR VENTA"])
            punit_neto=int(round((total_guardado/max(1,unidad))/factor))
            total_neto += punit_neto*unidad; total_bruto_guardado += total_guardado
        if show_free_label:
            despacho_total_editor=int(shipping_alloc.get(idx,0))
            total_neto += int(round(despacho_total_editor/factor))
    total_bruto = total_bruto_guardado + int(ship_cost)
    iva = max(0, total_bruto - total_neto)
    return total_neto, iva, total_bruto

def _lazy_import_reportlab():
    try:
        from reportlab.lib.pagesizes import A4
        from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer
        from reportlab.lib import colors
        from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
        from reportlab.platypus.flowables import HRFlowable
        return {"A4":A4,"SimpleDocTemplate":SimpleDocTemplate,"Table":Table,"TableStyle":TableStyle,
                "Paragraph":Paragraph,"Spacer":Spacer,"colors":colors,
                "getSampleStyleSheet":getSampleStyleSheet,"ParagraphStyle":ParagraphStyle,
                "HRFlowable":HRFlowable}
    except Exception as e:
        return {"error": e}

def export_pdf(filename_base:str, empresa:str, client_info:dict, rows_table:list[list[str]],
               tot_neto:int, tot_iva:int, tot_bruto:int, origen:str, fecha_str:str,
               show_free_label:bool=True, pay_terms:str=""):
    lib=_lazy_import_reportlab()
    if "error" in lib:
        st.error("Para exportar a PDF instala ReportLab: pip install reportlab"); return None
    A4=lib["A4"]; Table=lib["Table"]; TableStyle=lib["TableStyle"]; colors=lib["colors"]
    Paragraph=lib["Paragraph"]; Spacer=lib["Spacer"]; getS=lib["getSampleStyleSheet"]; ParagraphStyle=lib["ParagraphStyle"]; SimpleDocTemplate=lib["SimpleDocTemplate"]; HRFlowable=lib["HRFlowable"]
    if not os.path.exists(PDF_DIR): os.makedirs(PDF_DIR, exist_ok=True)

    doc=SimpleDocTemplate(os.path.join(PDF_DIR, f"{filename_base}.pdf"),
                          pagesize=A4, leftMargin=28, rightMargin=28,
                          topMargin=24, bottomMargin=24)
    W=doc.width
    CONTENT_PAD=6

    styles=getS()
    if "HeaderSmall" not in styles: styles.add(ParagraphStyle(name="HeaderSmall", fontSize=9, leading=11, spaceBefore=0, spaceAfter=0))
    if "HeaderXS" not in styles: styles.add(ParagraphStyle(name="HeaderXS", fontSize=8, leading=10, spaceBefore=0, spaceAfter=0))
    if "HeaderXSRight" not in styles: styles.add(ParagraphStyle(name="HeaderXSRight", fontSize=8, leading=10, alignment=2, spaceBefore=0, spaceAfter=0))
    if "HeaderBoldX" not in styles: styles.add(ParagraphStyle(name="HeaderBoldX", fontSize=10, leading=12, spaceAfter=2, spaceBefore=0))
    if "TitleCenter" not in styles: styles.add(ParagraphStyle(name="TitleCenter", fontSize=16, leading=18, alignment=1, spaceBefore=6, spaceAfter=2))
    if "Cell" not in styles: styles.add(ParagraphStyle(name="Cell", fontSize=10, leading=12))
    if "HeaderSmallRight" not in styles: styles.add(ParagraphStyle(name="HeaderSmallRight", fontSize=9, leading=11, alignment=2, spaceBefore=0, spaceAfter=0))
    if "DateCenter" not in styles: styles.add(ParagraphStyle(name="DateCenter", fontSize=9, leading=11, alignment=1, spaceBefore=0, spaceAfter=6))

    def _p(html: str):
        html = html.replace("<span style='color:#666'>", "<font color='#666666'>") \
                   .replace('<span style="color:#666">', '<font color="#666666">') \
                   .replace("</span>", "</font>")
        return Paragraph(html, styles["Cell"])

    story=[]

    # ====== ANCHOS COLUMNA ENCABEZADO ======
    LEFT_COL_RATIO  = 0.62
    RIGHT_COL_RATIO = 0.38
    left_w  = LEFT_COL_RATIO  * W
    right_w = RIGHT_COL_RATIO * W

    # ====== EMPRESA (IZQUIERDA) ======
    emp = EMPRESAS.get(empresa, {})
    emp_html = (
        f"<b>{h(empresa)}</b><br/>"
        f"RUT: {h(emp.get('rut',''))}<br/>"
        f"{h(emp.get('giro',''))}<br/>"
        f"{h(emp.get('direccion',''))}<br/>"
        f"FONO: {h(emp.get('fono',''))}<br/>"
        f"{h(emp.get('mail',''))}"
    )
    emp_tbl = Table([[Paragraph(emp_html, styles["HeaderXS"])]], colWidths=[left_w])
    emp_tbl.setStyle(TableStyle([
        ("LEFTPADDING",(0,0),(-1,-1),0),
        ("RIGHTPADDING",(0,0),(-1,-1),0),
        ("TOPPADDING",(0,0),(-1,-1),0),
        ("BOTTOMPADDING",(0,0),(-1,-1),2),
    ]))

    # ====== DATOS CLIENTE (DERECHA) / ID-ORIGEN (IZQUIERDA) ======
    idsol   = client_info.get("ID SOLICITUD", "")
    vigencia_str = (client_info.get("FECHA DE VIGENCIA", "") or "").strip()

    origen_txt = origen if origen and origen!="—" else ""

    razon_c = (client_info.get("RAZÓN SOCIAL", "") or "").strip()
    rut_cli = (client_info.get("RUT N°", "") or "").strip()
    giro    = (client_info.get("GIRO/ACTIVIDAD", "") or "").strip()
    direc   = (client_info.get("DIRECCIÓN", "") or "").strip()
    fono    = (client_info.get("FONO", "") or "").strip()
    correo  = (client_info.get("CORREO ELECTRÓNICO", "") or "").strip()

    left_lines = []
    if idsol:      left_lines.append(f"<b>ID:</b> {h(idsol)}")
    if origen_txt: left_lines.append(f"<b>{h(origen_txt)}</b>")
    left_html = "<br/>".join(left_lines)

    right_lines = []
    if razon_c: right_lines.append(f"<b>{h(razon_c)}</b>")
    if rut_cli:  right_lines.append(f"RUT N°: {h(rut_cli)}")
    if giro:     right_lines.append(h(giro))
    if direc:    right_lines.append(h(direc))
    if fono:     right_lines.append(h(fono))
    if correo:   right_lines.append(h(correo))
    right_html = "<br/>".join(right_lines)

    # ====== CAJA COTIZACIÓN (DERECHA) ======
    correl_n = ""
    try:
        correl_str = get_correlativo()
        import re as _re
        m = _re.search(r"COT(\d+)_", correl_str)
        if m: correl_n = m.group(1)
    except Exception:
        pass

    box_rows = [
        [Paragraph("<b>COTIZACIÓN</b>", styles["HeaderXSRight"]), ""],
        [Paragraph("N°:", styles["HeaderXS"]), Paragraph(f"N° {correl_n}", styles["HeaderXSRight"])],
        [Paragraph("Fecha de emisión:", styles["HeaderXS"]), Paragraph(h(fecha_str), styles["HeaderXSRight"])],
        
    ]
    # 👉 usa el ancho total de la columna derecha
    box = Table(box_rows, colWidths=[0.5*right_w, 0.5*right_w])
    box.setStyle(TableStyle([
        ("SPAN",(0,0),(1,0)),
        ("BACKGROUND",(0,0),(-1,0), colors.whitesmoke),
        ("BOX",(0,0),(-1,-1), 1, colors.black),
        ("INNERGRID",(0,1),(-1,-1), 0.25, colors.black),
        ("LEFTPADDING",(0,0),(-1,-1),4),
        ("RIGHTPADDING",(0,0),(-1,-1),0),
        ("TOPPADDING",(0,0),(-1,-1),0),
        ("BOTTOMPADDING",(0,0),(-1,-1),2),
    ]))

    # ====== FILA: EMPRESA (IZQ) | BOX (DER) ======
    header_pair = Table([[emp_tbl, box]], colWidths=[left_w, right_w])
    header_pair.setStyle(TableStyle([
        ("LEFTPADDING",(0,0),(-1,-1),0),
        ("RIGHTPADDING",(0,0),(-1,-1),0),
        ("TOPPADDING",(0,0),(-1,-1),0),
        ("BOTTOMPADDING",(0,0),(-1,-1),0),
        ("VALIGN",(0,0),(-1,-1),"TOP"),
    ]))
    story.append(header_pair)

    # Línea separadora bajo el header (opcional, como lo tienes ahora)
    story.append(HRFlowable(width=W, thickness=1, color=colors.black))

    # ====== FILA: ID/ORIGEN (IZQ) | CLIENTE (DER) ======
    info_pair = Table([
        [Paragraph(left_html, styles["HeaderXS"]),
         Paragraph(right_html, styles["HeaderXSRight"])]
    ], colWidths=[left_w, right_w])
    info_pair.setStyle(TableStyle([
        ("LEFTPADDING",(0,0),(0,-1),0),
        ("RIGHTPADDING",(0,0),(0,-1),0),
        ("LEFTPADDING",(1,0),(1,-1),0),
        ("RIGHTPADDING",(1,0),(1,-1),0),
        ("ALIGN",(1,0),(1,-1),"RIGHT"),
        ("TOPPADDING",(0,0),(-1,-1),2),
        ("BOTTOMPADDING",(0,0),(-1,-1),4),
        ("VALIGN",(0,0),(-1,-1),"TOP"),
    ]))
    story.append(info_pair)

    # ID + Origen (full width, below the header)
    story.append(Spacer(0,2))
    data=[["UNIDAD","ARTICULO","P/UNIT.","TOTAL"]]
    for unidad, articulo_html, punit_str, total_str in rows_table:
        data.append([unidad, _p(articulo_html), punit_str, total_str])

    items_tbl = Table(data, colWidths=[0.11*W, 0.54*W, 0.17*W, 0.18*W], repeatRows=1)
    items_tbl.setStyle(TableStyle([
        ("BACKGROUND",(0,0),(-1,0),lib["colors"].black),
        ("TEXTCOLOR",(0,0),(-1,0),lib["colors"].whitesmoke),
        ("FONTNAME",(0,0),(-1,0),"Helvetica-Bold"),
        ("ALIGN",(0,0),(-1,0),"CENTER"),
        ("GRID",(0,0),(-1,-1),0.25,lib["colors"].lightgrey),
        ("ALIGN",(0,1),(0,-1),"CENTER"),
        ("ALIGN",(2,1),(3,-1),"RIGHT"),
        ("VALIGN",(0,1),(-1,-1),"TOP"),
        ("LEFTPADDING",(0,0),(-1,-1),CONTENT_PAD),
        ("RIGHTPADDING",(0,0),(-1,-1),CONTENT_PAD),
        ("TOPPADDING",(0,0),(-1,-1),4),
        ("BOTTOMPADDING",(0,0),(-1,-1),4),
    ]))
    story.append(items_tbl)
    story.append(Spacer(1, 8))

    tot_data=[["TOTAL NETO",f"$ {format_miles(tot_neto)}"],
              [f"{IVA_RATE}% IVA",f"$ {format_miles(tot_iva)}"],
              ["VALOR TOTAL",f"$ {format_miles(tot_bruto)}"]]
    tot_tbl=Table(tot_data, colWidths=[0.70*W, 0.30*W])
    tot_tbl.setStyle(TableStyle([
        ("BACKGROUND",(0,0),(-1,-1),lib["colors"].grey),
        ("FONTNAME",(0,0),(-1,-1),"Helvetica-Bold"),
        ("ALIGN",(0,0),(0,-1),"RIGHT"),
        ("ALIGN",(1,0),(1,-1),"RIGHT"),
        ("LEFTPADDING",(0,0),(0,-1),0),
        ("RIGHTPADDING",(0,0),(0,-1),8),
        ("LEFTPADDING",(1,0),(1,-1),0),
        ("RIGHTPADDING",(1,0),(1,-1),8),
        ("TOPPADDING",(0,0),(-1,-1),6),
        ("BOTTOMPADDING",(0,0),(-1,-1),6),
    ]))
    story.append(tot_tbl)
    story.append(Spacer(1, 6))
    if pay_terms:
        fp_tbl = Table([[Paragraph(f"Formas de Pago: <b>{h(pay_terms)}</b>", styles["HeaderXS"]) ]], colWidths=[W])
        fp_tbl.setStyle(TableStyle([
            ("LEFTPADDING",(0,0),(-1,-1),0), ("RIGHTPADDING",(0,0),(-1,-1),0),
            ("TOPPADDING",(0,0),(-1,-1),0), ("BOTTOMPADDING",(0,0),(-1,-1),0),
        ]))
        story.append(fp_tbl)
        story.append(Spacer(1, 8))
    # --- DATOS BANCARIOS alineados a la izquierda ---
    bank = EMPRESAS.get(empresa, {}).get('pago', {})
    if bank:
        bank_lines = []
        titular = h(bank.get('titular','')).strip()
        if titular:
            bank_lines.append(f"NOMBRE: {titular}")
        rutb = h(bank.get('rut','')).strip()
        if rutb:
            bank_lines.append(f"RUT: {rutb}")
        banco = h(bank.get('banco','')).strip()
        if banco.upper() == 'BCI':
            banco = 'BCI (BANCO CREDITO E INVERSIONES)'
        if banco:
            bank_lines.append(f"BANCO: {banco}")
        tipo = bank.get('tipo','').strip() or 'CUENTA CORRIENTE'
        bank_lines.append(f"TIPO: {tipo.upper()}")
        cta = h(bank.get('cta','')).strip()
        if cta:
            bank_lines.append(f"N° CUENTA: {cta}")
        correo = h(bank.get('correo','')).strip()
        if correo:
            bank_lines.append(f"CORREO: {correo}")
        bank_title = Table([[Paragraph('<b>DATOS BANCARIOS</b>', styles['HeaderSmall'])]], colWidths=[W])
        bank_title.setStyle(TableStyle([
            ('LEFTPADDING',(0,0),(-1,-1),0),('RIGHTPADDING',(0,0),(-1,-1),0),
            ('TOPPADDING',(0,0),(-1,-1),0),('BOTTOMPADDING',(0,0),(-1,-1),0),
        ]))
        story.append(bank_title)
        bank_tbl = Table([[Paragraph('<br/>'.join(bank_lines), styles['HeaderSmall'])]], colWidths=[W])

        story.append(bank_tbl)

        # --- NUEVO: Aviso de validez/stock al final (tras datos bancarios) ---
        # 'vigencia_str' ya se calculó arriba como: vigencia_str = (client_info.get("FECHA DE VIGENCIA","") or "").strip()

        story.append(Spacer(1, 10))

        foot_rows = []
        if vigencia_str:
            foot_rows.append([Paragraph(f"Validez de la cotización: <b>{h(vigencia_str)}</b>.", styles["HeaderXS"])])

        foot_rows.append([Paragraph(
            "La presente cotización no reserva stock; si posterior a la fecha desea efectuar la compra, se sugiere consultar disponibilidad.",
            styles["HeaderXS"]
        )])
        foot_tbl = Table(foot_rows, colWidths=[W])
        foot_tbl.setStyle(TableStyle([
            ("LEFTPADDING",(0,0),(-1,-1),0),
            ("RIGHTPADDING",(0,0),(-1,-1),0),
            ("TOPPADDING",(0,0),(-1,-1),0),
            ("BOTTOMPADDING",(0,0),(-1,-1),0),
        ]))
        story.append(foot_tbl)


    doc.build(story)
    return os.path.join(PDF_DIR, f"{filename_base}.pdf")

# --- ESTADO INICIAL UI ---
if "items" not in st.session_state: st.session_state["items"]=[{"nombre":"ITEM","porcentaje_venta":10.0,"lineas":[]}]
st.session_state.setdefault("ship_cost", 0)
st.session_state.setdefault("ship_mode", "Proporcional entre ítems")
st.session_state.setdefault("ship_item_label", "")
st.session_state.setdefault("ship_show_free", True)
st.session_state.setdefault("ship_show_breakdown", True)
st.session_state.setdefault("ship_item_name", "FLETE")
st.session_state.setdefault("ship_item_desc", "DESPACHO\nTransporte terrestre")
for k in ["cli_razon","cli_rut","cli_giro","cli_dir","cli_fono","cli_email","cli_id","cli_vigencia"]: st.session_state.setdefault(k, "")
st.session_state.setdefault("cli_origen", ORIGEN_OPCIONES[0])
st.session_state.setdefault("pay_terms", PAY_TERMS[0])
st.session_state.setdefault("pay_terms", PAY_TERMS[0])

_apply_preloaded_client()
# === UI ===
st.title("Cotizador Profesional")

st.markdown("""
<style>
/* Ampliar el ancho máximo del contenido central */
.block-container {max-width: 1920px !important; padding-left: 0.2rem; padding-right: 0.2rem;}
/* Suavizar separación interna de columnas para ganar algo de ancho útil */
div[data-testid="column"] {padding-left: 0.2rem; padding-right: 0.2rem;}
</style>
""", unsafe_allow_html=True)

left_col, right_col = st.columns([12,8], gap="small")

with left_col:
    
    
    # ========== DATOS DEL CLIENTE ==========
    with st.expander("🧑‍💼 Datos del Cliente", expanded=True):

        # --- Buscador de clientes (opcional) ---
        sc1, sc2, sc3, sc4 = st.columns([2.5, 0.9, 1.1, 1])
        q_cli = sc1.text_input("Buscar cliente (RUT o Razón social)", key="cli_search_q",
                               placeholder="77.123.456-7 / ACME SPA")
        if sc2.button("Buscar", key="cli_btn_search"):
            st.session_state["cli_search_results"] = search_clients(q_cli)

        results = st.session_state.get("cli_search_results", [])
        if results:
            opciones = [f"{r['rut']} — {r['razon']}" for r in results]
            idx_sel = sc3.selectbox(" ", options=list(range(len(results))),
                                    format_func=lambda i: opciones[i],
                                    label_visibility="collapsed")
            if sc4.button("Cargar", key="cli_btn_apply"):
                schedule_apply_client(results[idx_sel])

        st.divider()

        # --- Formulario del cliente (PRIMER nivel de columnas, permitido) ---
        c1, c2 = st.columns(2)

        with c1:
            st.text_input("1) RAZÓN SOCIAL", key="cli_razon")
            st.text_input("2) RUT N°", key="cli_rut")
            st.text_input("3) GIRO/ACTIVIDAD", key="cli_giro")
            st.text_input("4) DIRECCIÓN", key="cli_dir")
            st.text_input("FONO", key="cli_fono")
            st.text_input("CORREO ELECTRÓNICO", key="cli_email")

        with c2:          
            st.text_input("5) ID SOLICITUD", key="cli_id")
            st.selectbox("8) ORIGEN / MENÚ DE OPCIONES", ORIGEN_OPCIONES, key="cli_origen")
            st.text_input("9) FECHA DE VIGENCIA", key="cli_vigencia", placeholder="Ej: 30-09-2025")
            st.selectbox("10) TÉRMINOS DE PAGO", PAY_TERMS, key="pay_terms")

        # --- Botones en SEGUNDO grupo de columnas (mismo nivel, no anidado en c1/c2) ---
        cols_save = st.columns([1, 1, 2])

        with cols_save[0]:
            if st.button("💾 Guardar/Actualizar cliente", use_container_width=True, key="btn_save_cliente"):
                ok, msg = save_client_from_state()
                if ok:
                    st.success(msg)
                else:
                    st.warning(msg)

        with cols_save[1]:
            if st.button("🧹 Nuevo cliente", use_container_width=True, key="btn_nuevo_cliente"):
                schedule_apply_client({"rut":"", "razon":"", "giro":"", "direccion":"", "fono":"", "email":""})

    # -------------- FIN expander “Datos del Cliente” --------------
    # A PARTIR DE AQUÍ, NADA debe quedar anidado dentro de ese expander.

    # ========== ÍTEMS ==========
    with st.expander("ITEM", expanded=False):
        for idx, item in enumerate(st.session_state.get("items", [])):
            # defaults y claves temporales
            ensure_item_defaults(idx)
            unidad_key = f"tmp_unidad_{idx}"
            tipo_key   = f"tmp_tipo_{idx}"
            precio_key = f"tmp_precio_{idx}"
            modelo_key = f"tmp_modelo_{idx}"
            pn_key     = f"tmp_pn_{idx}"
            prov_key   = f"tmp_prov_{idx}"
            pct_key    = f"pct_{idx}"

            st.session_state.setdefault(pct_key, float(item.get("porcentaje_venta", 0.0)))
            st.session_state.setdefault(unidad_key, 1)
            st.session_state.setdefault(tipo_key, "")
            st.session_state.setdefault(precio_key, 0)
            st.session_state.setdefault(modelo_key, "")
            st.session_state.setdefault(pn_key, "")
            st.session_state.setdefault(prov_key, "")

            # margen
            pct = st.number_input("% de venta (margen del ítem)", min_value=0.0, max_value=100.0,
                                  key=pct_key, format="%.2f")
            st.session_state["items"][idx]["porcentaje_venta"] = pct

            st.markdown("### Agregar línea/producto")
            a1, a2, a3 = st.columns([1, 2, 2])
            with a1:
                unidad = st.number_input("Unidad", min_value=1, step=1, key=unidad_key, format="%d")
            with a2:
                tipo_producto = st.text_input("Tipo de Producto", key=tipo_key,
                                              value=st.session_state.get(tipo_key, ""))
            with a3:
                precio_costo = st.number_input("Precio costo (CLP, BRUTO)", min_value=0, step=100,
                                               key=precio_key, format="%d")

            b1, b2 = st.columns([2, 2])
            with b1:
                modelo = st.text_input("Modelo", key=modelo_key,
                                       value=st.session_state.get(modelo_key, ""))
            with b2:
                st.text_input("Part Number (opcional)", key=pn_key,
                              value=st.session_state.get(pn_key, ""))

            st.text_input("Proveedor (opcional)", key=prov_key, value=st.session_state.get(prov_key, ""))

            total_costo   = int(unidad) * int(precio_costo)
            margen_total  = int(round(total_costo * float(pct) / 100)) if total_costo else 0
            valor_venta   = total_costo + margen_total

            m1, m2, m3 = st.columns(3)
            with m1:
                st.metric("Costo total (BRUTO)", f"$ {format_miles(total_costo)}")
            with m2:
                st.metric("Margen estimado (BRUTO)", f"$ {format_miles(margen_total)}", f"{pct:.2f}%")
            with m3:
                st.metric("Valor de venta (guardado, BRUTO)", f"$ {format_miles(valor_venta)}")

            if st.button("Agregar línea", key=f"btn_agregar_linea_{idx}"):
                if str(tipo_producto).strip() and str(modelo).strip() and int(valor_venta) > 0 and int(unidad) > 0:
                    next_idx = 1 + sum(len(it.get("lineas", [])) for it in st.session_state["items"])
                    st.session_state["items"][idx]["lineas"].append({
                        "ITEM": f"ITEM {next_idx}",
                        "UNIDAD": int(unidad),
                        "TIPO": str(tipo_producto).strip(),
                        "MODELO": str(modelo).strip(),
                        "PN": str(st.session_state.get(pn_key, "")).strip(),
                        "PROVEEDOR": str(st.session_state.get(prov_key, "")).strip(),
                        "VALOR VENTA": int(valor_venta),
                        "COSTO_UNIT": int(precio_costo)
                    })
                    renumerar_etiquetas_lineas()
                    st.session_state[f"reset_inputs_{idx}"] = True
                    st.rerun()
                else:
                    st.warning("Completa: Tipo de Producto, Modelo y asegúrate de tener un Valor de venta > 0.")


                    # Tabla de líneas y acciones
                    df_left = pd.DataFrame(st.session_state["items"][idx]["lineas"])
                    if not df_left.empty:
                        cols = st.columns(3)
                        with cols[0]:
                            elim_idx = st.number_input(f"Eliminar línea N° (1..{len(df_left)})", min_value=1, max_value=len(df_left), value=1, key=f"elim_{idx}", format="%d")
                            if st.button("Eliminar línea seleccionada - ITEM", key=f"btn_elim_linea_{idx}"):
                                st.session_state["items"][idx]["lineas"].pop(int(elim_idx) - 1)
                                renumerar_etiquetas_lineas(); st.rerun()
                        with cols[1]:
                            dup_idx = st.number_input(f"Duplicar línea N° (1..{len(df_left)})", min_value=1, max_value=len(df_left), value=1, key=f"dup_{idx}", format="%d")
                            if st.button("Duplicar línea", key=f"btn_dup_linea_{idx}"):
                                ln = st.session_state["items"][idx]["lineas"][int(dup_idx) - 1].copy()
                                st.session_state["items"][idx]["lineas"].append(ln); renumerar_etiquetas_lineas(); st.rerun()
                        with cols[2]:
                            if st.button(f"❌ Eliminar este ITEM", key=f"btn_elim_item_{idx}"):
                                st.session_state["items"].pop(idx)
                                if not st.session_state["items"]:
                                    st.session_state["items"] = [{"nombre":"ITEM","porcentaje_venta":10.0,"lineas":[]}]
                                renumerar_etiquetas_lineas(); st.rerun()
                    else:
                        # No hay líneas; permitir eliminar el ITEM igualmente
                        if st.button(f"❌ Eliminar este ITEM", key=f"btn_elim_item_{idx}"):
                            st.session_state["items"].pop(idx)
                            if not st.session_state["items"]:
                                st.session_state["items"] = [{"nombre":"ITEM","porcentaje_venta":10.0,"lineas":[]}]
                            renumerar_etiquetas_lineas(); st.rerun()
        st.markdown("---")
        st.markdown("---")
        st.markdown("### Despacho (oculto al cliente)")
        ui_show_ship = st.toggle("Mostrar/Ocultar opciones de despacho", value=False, key="ui_show_ship")
        with st.container():
            if ui_show_ship:
                c_ship1, c_ship2 = st.columns([1.4, 2.6])
                with c_ship1:
                    ship_cost = st.number_input("Costo real de despacho (BRUTO)", min_value=0, step=1000, key="ship_cost", format="%d")
                with c_ship2:
                    ship_mode = st.selectbox("¿Cómo incluirlo en el costo?", ["Proporcional entre ítems","Sumar a un ítem específico"], key="ship_mode")
                    if ship_mode == "Sumar a un ítem específico":
                        labels = get_all_labels(st.session_state["items"])
                        if labels:
                            if not st.session_state.get("ship_item_label") or st.session_state["ship_item_label"] not in labels:
                                st.session_state["ship_item_label"] = labels[0]
                            sel = st.selectbox("Ítem destino (por etiqueta)", labels, index=labels.index(st.session_state["ship_item_label"]))
                            st.session_state["ship_item_label"] = sel
                        else:
                            st.info("Aún no hay ítems con líneas para seleccionar.")
                st.text_input("Nombre del ítem de flete", key="ship_item_name")
                st.text_area("Descripción del flete (opcional)", key="ship_item_desc", height=60)
                st.checkbox("Mostrar en cotización: Despacho $0 (Gratis)", key="ship_show_free")
                st.checkbox("Mostrar detalle interno del reparto", key="ship_show_breakdown")

        st.markdown("## Exportar")
        fname_base_live=get_filename_base_current(); st.caption(f"Nombre dinámico (compartido Excel/PDF): **{fname_base_live}**")
        col_x, col_p, col_r = st.columns([1.2,1.2,1])
    with col_x:
        if st.button("📤 Exportar a Excel", key="btn_export_xlsx"):
            # Ruta de salida
            out_xlsx = os.path.join(EXCEL_DIR, f"{get_filename_base_current()}.xlsx")

            # ---------- CLIENTE ----------
            datos_cliente_df = pd.DataFrame([
                {"Campo":"Razón Social","Valor": st.session_state.get("cli_razon","")},
                {"Campo":"RUT","Valor": st.session_state.get("cli_rut","")},
                {"Campo":"Giro/Actividad","Valor": st.session_state.get("cli_giro","")},
                {"Campo":"Dirección","Valor": st.session_state.get("cli_dir","")},
                {"Campo":"Fono","Valor": st.session_state.get("cli_fono","")},
                {"Campo":"Correo","Valor": st.session_state.get("cli_email","")},
                {"Campo":"ID Solicitud","Valor": st.session_state.get("cli_id","")},
                {"Campo":"Origen","Valor": st.session_state.get("cli_origen","")},
                {"Campo":"Fecha de vigencia","Valor": st.session_state.get("cli_vigencia","")},
                {"Campo":"Términos de pago","Valor": st.session_state.get("pay_terms","")},
            ])

            # ---------- COSTEO (datos crudos) ----------
            rows_costeo = []
            for _idx, _it in enumerate(st.session_state.get("items", [])):
                _pct = float(_it.get("porcentaje_venta", 0.0) or 0.0)
                for _ln in _it.get("lineas", []):
                    rows_costeo.append({
                        "ITEM": _ln.get("ITEM",""),
                        "UNIDAD": int(_ln.get("UNIDAD",0) or 0),
                        "TIPO": _ln.get("TIPO",""),
                        "MODELO": _ln.get("MODELO",""),
                        "PART_NUMBER": _ln.get("PN",""),
                        "PROVEEDOR": _ln.get("PROVEEDOR",""),
                        "PRECIO_COMPRA_BRUTO": int(_ln.get("COSTO_UNIT",0) or 0),
                        "%_MARGEN": _pct,
                        "VALOR_OFERTA_BRUTO": int(_ln.get("VALOR VENTA",0) or 0),
                    })

            _ship_cost = int(st.session_state.get("ship_cost", 0) or 0)
            if _ship_cost > 0:
                rows_costeo.append({
                    "ITEM": "DESPACHO",
                    "UNIDAD": 1,
                    "TIPO": (st.session_state.get("ship_item_name", "FLETE") or "FLETE"),
                    "MODELO": (st.session_state.get("ship_item_desc","") or "").replace("\n", " / "),
                    "PART_NUMBER": "",
                    "PROVEEDOR": "",
                    "PRECIO_COMPRA_BRUTO": _ship_cost,
                    "%_MARGEN": 0,
                    "VALOR_OFERTA_BRUTO": 0,
                })

            columnas_costeo = [
                "ITEM","UNIDAD","TIPO","MODELO","PART_NUMBER",
                "PROVEEDOR","PRECIO_COMPRA_BRUTO","%_MARGEN","VALOR_OFERTA_BRUTO"
            ]
            costeo_df = pd.DataFrame(rows_costeo, columns=columnas_costeo)

            with pd.ExcelWriter(out_xlsx, engine="openpyxl") as writer:
                datos_cliente_df.to_excel(writer, sheet_name="CLIENTE", index=False)
                costeo_df.to_excel(writer, sheet_name="COSTEO", index=False)

            try:
                apply_costeo_layout(out_xlsx, rows_costeo)
                keep_only_cliente_costeo(out_xlsx)
                st.success(f"Excel generado en: {out_xlsx}")
            except Exception as e:
                st.warning("No se pudo aplicar el layout de COSTEO")
                st.exception(e)


        with col_p:
            if st.button("📄 Exportar a PDF", key="btn_export_pdf"):
                renumerar_etiquetas_lineas()
                ship_alloc=compute_shipping_alloc(st.session_state["items"], int(st.session_state["ship_cost"]), st.session_state["ship_mode"], st.session_state.get("ship_item_label",""))
                rows=build_preview_table_data(st.session_state["items"], IVA_RATE, ship_alloc, int(st.session_state["ship_cost"]), bool(st.session_state["ship_show_free"]), st.session_state["ship_mode"], st.session_state.get("ship_item_label",""), st.session_state.get("ship_item_name","FLETE"), st.session_state.get("ship_item_desc",""))
                tot_neto, tot_iva, tot_bruto = compute_totales_neto_bruto(st.session_state["items"], IVA_RATE, ship_alloc, int(st.session_state["ship_cost"]), bool(st.session_state["ship_show_free"]))
                out = export_pdf(get_filename_base_current(), st.session_state["empresa_emisora"], build_client_dict_from_state(), rows, tot_neto, tot_iva, tot_bruto, st.session_state.get("cli_origen","—"), datetime.now().strftime("%d-%m-%Y"), show_free_label=bool(st.session_state["ship_show_free"]), pay_terms=st.session_state.get("pay_terms",""))
                if out: st.success(f"PDF generado: {out}")
                else: st.warning("No se pudo generar el PDF (ver error arriba).")

        with col_r:
            if st.button("🔄 Nuevo correlativo", help="Genera un nuevo COTNN_AAAA"):
                reset_cotizacion_state(keep_empresa=True)

        # Ajustes UI opcionales


        ui_adj_show = st.checkbox("Ajustar alineación del preview", value=False, key="ui_adj_show")


        if ui_adj_show:


            st.session_state['ui_preview_spacer'] = st.slider("Altura de alineación del preview (px)", 0, 600, int(st.session_state.get('ui_preview_spacer', 280)))
with right_col:
    RIGHT_PREVIEW_TOP_SPACER_PX = int(st.session_state.get('ui_preview_spacer', 280))
    st.markdown(f"<div style='height:{RIGHT_PREVIEW_TOP_SPACER_PX}px'></div>", unsafe_allow_html=True)
    renumerar_etiquetas_lineas()
    ship_alloc=compute_shipping_alloc(st.session_state["items"], int(st.session_state["ship_cost"]), st.session_state["ship_mode"], st.session_state.get("ship_item_label",""))
    factor2=1+IVA_RATE/100.0

    def client_card(info:dict)->str:
        order=["RAZÓN SOCIAL","RUT N°","GIRO/ACTIVIDAD","DIRECCIÓN","FONO","CORREO ELECTRÓNICO","ID SOLICITUD","ORIGEN DE LA SOLICITUD","FECHA DE VIGENCIA","TÉRMINOS DE PAGO"]
        rows=[]
        for k in order:
            v=str(info.get(k,"") or "").strip()
            if v: rows.append((k,v))
        if not rows: return ""
        body="<div style='border:1.5px solid #0f0f0f;border-radius:12px;padding:12px 14px;margin:0 0 14px 0;background:#fafafa;max-width:100%'><table style='width:100%;border-collapse:collapse'>"
        for k,v in rows:
            body+=f"<tr><td style='font-weight:800;width:200px;white-space:nowrap;padding:4px 6px'>{h(k)}:</td><td style='padding:4px 6px'>{h(v)}</td></tr>"
        body+="</table></div>"; return body

    css = """
    <style>
      .sticky-preview{position:sticky; top:__TOP__px;}
      .preview-card{background:#fff;border:1px solid #e6e8ef;border-radius:14px;padding:16px 18px;margin:0 0 22px 0;box-shadow:0 2px 6px rgba(0,0,0,.06)}
      .inv-date{text-align:center;font-weight:700;margin:4px 0 12px 0}
      .inv-table{width:100%;border-collapse:collapse;table-layout:fixed}
      .inv-table thead th{background:#0f0f0f;color:#ff7f27;padding:10px 10px;font-weight:800;text-transform:uppercase;border-bottom:2px solid #0f0f0f;font-size:.94rem}
      .inv-table td{padding:12px 10px;border-bottom:1px solid #e7e7e7;vertical-align:top}
      .right{text-align:right;white-space:nowrap}
      .col-item{width:80px} .col-qty{width:72px} .col-pu{width:160px} .col-total{width:160px}
      .inv-table thead th.col-pu, .inv-table thead th.col-total{text-align:right;}
      td.item-cell, td.qty{padding-left:6px; padding-right:6px; font-size:.92rem}
      td.qty{text-align:center; font-weight:800}
      .art-name{font-weight:800;text-decoration:underline}
      .art-model{color:#666;font-size:.95rem;margin-top:4px}
      .sum-band{margin-top:14px;background:#cfcfcf;padding:12px 14px;font-weight:800;border-radius:12px}
      .sum-row{display:flex;justify-content:flex-end;gap:22px;margin:6px 0}
      .sum-lab{min-width:180px;text-align:right} .sum-val{min-width:160px;text-align:right}
      .note-free{margin:8px 0 0 0;border:1px dashed #c8ccd4;padding:10px 12px;border-radius:10px;text-align:center;color:#555;font-size:.9rem}
      .marg-card{margin-top:10px;border:1px dashed #c8ccd4;background:#fff;border-radius:12px;padding:12px 14px}
      .marg-hdr{font-weight:800;margin-bottom:8px}
      .marg-row{display:flex;justify-content:space-between;padding:4px 0}
      .marg-row .lab{color:#333} .marg-row .val{font-weight:800}
      .marg-total{margin-top:8px;background:#f1f3f7;padding:10px 12px;border-radius:10px;font-weight:900;display:flex;justify-content:space-between}
      .marg-final{margin-top:10px;text-align:center;font-weight:900}
    </style>
    """.replace("__TOP__", str(PREVIEW_OFFSET_PX))

    fecha = datetime.now().strftime("%d-%m-%Y"); body = "<div class='sticky-preview'>" + client_card(build_client_dict_from_state())
    total_lineas = sum(len(it.get("lineas", [])) for it in st.session_state["items"]); last_idx = len(st.session_state["items"]) - 1

    for idx,item in enumerate(st.session_state["items"]):
        lines=item.get("lineas",[])
        if not lines: continue
        per_line=[]
        for r in lines:
            unidad=int(r["UNIDAD"]); total_guardado=int(r["VALOR VENTA"])
            punit_neto=int(round((total_guardado/max(1,unidad))/factor2)); total_neto=punit_neto*unidad
            per_line.append({"ITEM_LBL":str(r.get("ITEM","ITEM")),"UNIDAD":unidad,"TIPO":str(r["TIPO"]).strip(),"MODELO":str(r["MODELO"]).strip(),"PUNIT_NETO":punit_neto,"TOTAL_NETO":total_neto,"COSTO_UNIT":int(r.get("COSTO_UNIT",0))})

        # === NUEVO: Reparto del despacho "Gratis" dentro de las filas (vista previa) ===
        despacho_total_editor = int(ship_alloc.get(idx, 0))  # BRUTO asignado al ITEM idx
        despacho_neto_editor  = int(round(despacho_total_editor / factor2)) if despacho_total_editor else 0

        if int(st.session_state.get('ship_cost', 0)) > 0 and bool(st.session_state.get('ship_show_free', True)) and per_line:
            # ¿Repartir a un ítem específico o a todas las líneas?
            if st.session_state.get('ship_mode', 'Proporcional entre ítems') == "Sumar a un ítem específico":
                cand_idx = [i for i, L in enumerate(per_line) if L["ITEM_LBL"] == str(st.session_state.get('ship_item_label', ''))]
                if not cand_idx:  # respaldo por si la etiqueta no aparece
                    cand_idx = [0]
            else:
                cand_idx = list(range(len(per_line)))

            # Proporción por TOTAL_NETO (para que sea proporcional al valor)
            weights = [per_line[i]["TOTAL_NETO"] for i in cand_idx] or [1]
            total_w = sum(weights) if sum(weights) > 0 else 1

            # División entera + ajuste del residuo a la última línea
            base = [(despacho_neto_editor * w) // total_w for w in weights]
            if base:
                base[-1] += (despacho_neto_editor - sum(base))

            # Aplicar a las líneas
            for k, i_line in enumerate(cand_idx):
                add_neto = base[k]
                if add_neto <= 0:
                    continue
                L = per_line[i_line]
                L["TOTAL_NETO"] += add_neto
                L["PUNIT_NETO"] = int(round(L["TOTAL_NETO"] / max(1, L["UNIDAD"])))
        rows_html=[]

        for L in per_line:
            label=h(L["ITEM_LBL"] if L["ITEM_LBL"] else "ITEM")
            rows_html.append(f"<tr><td class='item-cell'>{label}</td><td class='qty'>{format_miles(L['UNIDAD'])}</td><td><div class='art-name'>{h(L['TIPO'])}</div><div class='art-model'>{h(L['MODELO'])}</div></td><td class='right'>$ {format_miles(L['PUNIT_NETO'])}</td><td class='right'>$ {format_miles(L['TOTAL_NETO'])}</td></tr>")
        add_ship_row = int(st.session_state['ship_cost'])>0 and not bool(st.session_state['ship_show_free']) and idx==last_idx
        if add_ship_row:
            ship_neto=int(round(int(st.session_state['ship_cost'])/factor2))
            etiqueta=f"ITEM {total_lineas+1}"; _name=st.session_state.get('ship_item_name','FLETE'); _desc=st.session_state.get('ship_item_desc','')
            rows_html.append(f"<tr><td class='item-cell'>{h(etiqueta)}</td><td class='qty'>1</td><td><div class='art-name'>{h(_name)}</div><div class='art-model'>{nl2br(_desc)}</div></td><td class='right'>$ {format_miles(ship_neto)}</td><td class='right'>$ {format_miles(ship_neto)}</td></tr>")
        total_neto_editor=sum(L['TOTAL_NETO'] for L in per_line)
        if add_ship_row: total_neto_editor += int(round(int(st.session_state['ship_cost'])/factor2))
        val_bruto_visible=int(round(total_neto_editor*factor2)); iva_monto=max(0, val_bruto_visible - total_neto_editor)
        body += ("<div class='preview-card'><div class='inv-date'>"+fecha+"</div><table class='inv-table'><thead><tr><th class='col-item'>ITEM</th><th class='col-qty'>UNIDAD</th><th>ARTICULO</th><th class='col-pu'>P/UNIT.</th><th class='col-total'>TOTAL</th></tr></thead><tbody>"+ "".join(rows_html)+"</tbody></table><div class='sum-band'><div class='sum-row'><div class='sum-lab'>TOTAL NETO</div><div class='sum-val'>$ "+format_miles(total_neto_editor)+"</div></div><div class='sum-row'><div class='sum-lab'>"+str(IVA_RATE)+"% IVA</div><div class='sum-val'>$ "+format_miles(iva_monto)+"</div></div><div class='sum-row'><div class='sum-lab'>VALOR TOTAL</div><div class='sum-val'>$ "+format_miles(val_bruto_visible)+"</div></div></div>")
        if int(st.session_state['ship_cost'])>0 and bool(st.session_state['ship_show_free']):
            body += "<div class='note-free'>Despacho &nbsp;$ 0 (Gratis) · <i>Incluido en los valores de las filas</i></div>"
        body += "</div>"
    margen_total_bruto=0
    for it in st.session_state["items"]:
        for ln in it.get("lineas",[]):
            u=int(ln.get("UNIDAD",0)); vv=int(ln.get("VALOR VENTA",0)); cu=int(ln.get("COSTO_UNIT",0)); margen_total_bruto += (vv - cu*u)
    despacho_bruto=int(st.session_state.get("ship_cost",0))
    nota_despacho = ("Gratis al cliente · incluido en los valores de las filas" if bool(st.session_state.get("ship_show_free",True)) else "Mostrado como ítem FLETE")
    body += ("<div class='marg-card'><div class='marg-hdr'>Resumen de margen (BRUTO)</div>"+
             f"<div class='marg-row'><div class='lab'>Margen total de ítems</div><div class='val'>$ {format_miles(margen_total_bruto)}</div></div>"+
             f"<div class='marg-row'><div class='lab'>Costo de despacho</div><div class='val'>$ {format_miles(despacho_bruto)}</div></div>"+
             f"<div style='color:#666; font-size:.88rem; margin-top:-4px'>({h(nota_despacho)} · <b>no se descuenta del margen</b>)</div>"+
             f"<div class='marg-total'><div>Margen final de la cotización</div><div>$ {format_miles(margen_total_bruto)}</div></div>"+
             f"<div class='marg-final'>CON ESTA COTIZACIÓN ESTÁS GENERANDO UN MARGEN DE GANANCIA DE: <span style='text-decoration:underline'>$ {format_miles(margen_total_bruto)}</span></div>"+
             "</div>")
    body += "</div>"
    st.markdown(css + body, unsafe_allow_html=True)


def _layout_costeo_sheet(xlsx_path, rows_costeo):
    """
    Reconstruye la hoja COSTEO con el layout de cálculo solicitado:
    - Tabla izquierda: ITEM..PROVEEDOR
    - Bloque derecho: DATOS COMPRA ACTUAL (PRECIO UNT. ACTUAL, TOTAL, PROVEEDOR ACTUAL)
    - Fila 9: total oferta inicial (sumatoria G)
    - Fila 9 (K): total compra actual (sumatoria K)
    - Fila 12..15: Gastos (ENVÍO/OTROS y TOTAL)
    - Fila 18 (K): MARGEN = (G9 - K9) - K15
    """
    try:
        from openpyxl import load_workbook
        from openpyxl.styles import Font, Alignment, PatternFill
        from openpyxl.utils import get_column_letter
    except Exception:
        return

    wb = load_workbook(xlsx_path)
    if "COSTEO" in wb.sheetnames:
        ws = wb["COSTEO"]
        # Limpiar
        for row in ws["A1":"L200"]:
            for cell in row:
                cell.value = None
                cell.number_format = "General"
                cell.font = Font(bold=False)
                cell.alignment = Alignment(horizontal="left", vertical="center")
    else:
        ws = wb.create_sheet("COSTEO", 0)

    # Encabezados de bloques
    ws["A1"].value = "DATOS OFERTA"; ws["A1"].font = Font(bold=True)
    ws["J1"].value = "DATOS COMPRA ACTUAL"; ws["J1"].font = Font(bold=True)

    # Fila de títulos
    headers_left = ["ITEM","UNIDAD","TIPO","MODELO","PART_NUMBER","PRECIO_COMPRA_BRUTO","VALOR_OFERTA_BRUTO","%_MARGEN","PROVEEDOR"]
    for col, h in enumerate(headers_left, start=1):
        cell = ws.cell(2, col)
        cell.value = h
        cell.font = Font(bold=True)
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.fill = PatternFill("solid", fgColor="D9D9D9")

    headers_right = ["PRECIO UNT. ACTUAL","TOTAL","PROVEEDOR ACTUAL"]
    for i, h in enumerate(headers_right, start=10):  # J=10
        cell = ws.cell(2, i)
        cell.value = h
        cell.font = Font(bold=True)
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.fill = PatternFill("solid", fgColor="D9D9D9")

    # Escribir filas de datos a partir de la 3
    cur = 3
    last_non_ship_row = None
    for r in rows_costeo:
        is_ship = (str(r.get("TIPO","")).strip().upper() in {"FLETE","DESPACHO"}) or (str(r.get("ITEM","")).strip().upper()=="DESPACHO")
        ws.cell(cur, 1).value = r.get("ITEM","")
        ws.cell(cur, 2).value = int(r.get("UNIDAD",0) or 0)
        ws.cell(cur, 3).value = r.get("TIPO","")
        ws.cell(cur, 4).value = r.get("MODELO","")
        ws.cell(cur, 5).value = r.get("PART_NUMBER","")
        # precios
        ws.cell(cur, 6).value = int(r.get("PRECIO_COMPRA_BRUTO",0) or 0)
        ws.cell(cur, 6).number_format = '_ "$"* #,##0_ ;_ "$"* \\-#,##0_ ;_ "$"* "-"_ ;_ @_ '
        ws.cell(cur, 7).value = int(r.get("VALOR_OFERTA_BRUTO",0) or 0)
        ws.cell(cur, 7).number_format = '_ "$"* #,##0_ ;_ "$"* \\-#,##0_ ;_ "$"* "-"_ ;_ @_ '
        ws.cell(cur, 8).value = float(r.get("%_MARGEN",0) or 0)
        ws.cell(cur, 9).value = r.get("PROVEEDOR","")

        # Bloque derecho: PRECIO UNT. ACTUAL (J), TOTAL (K), PROVEEDOR ACTUAL (L)
        j = 10
        if not is_ship:
            ws.cell(cur, j).number_format = '_ "$"* #,##0_ ;_ "$"* \\-#,##0_ ;_ "$"* "-"_ ;_ @_ '
            ws.cell(cur, j+1).value = f"=(J{cur})*B{cur}"
            ws.cell(cur, j+1).number_format = '_ "$"* #,##0_ ;_ "$"* \\-#,##0_ ;_ "$"* "-"_ ;_ @_ '
            last_non_ship_row = cur
        else:
            # Para DESPACHO no se usa compra actual
            pass
        cur += 1

    last_row = cur-1
    # Totales
    ws["F9"].value = "TOTAL OFERTA INICIAL"; ws["F9"].font = Font(bold=True)
    ws["G9"].value = f"=SUM(G3:G{last_row})"; ws["G9"].number_format = '_ "$"* #,##0_ ;_ "$"* \\-#,##0_ ;_ "$"* "-"_ ;_ @_ '
    ws["L9"].value = "VALOR OFERTA FINAL"; ws["L9"].font = Font(bold=True)
    if last_non_ship_row and last_non_ship_row >= 3:
        ws["K9"].value = f"=SUM(K3:K{last_non_ship_row})"; ws["K9"].number_format = '_ "$"* #,##0_ ;_ "$"* \\-#,##0_ ;_ "$"* "-"_ ;_ @_ '

    # Gastos
    ws["L12"].value = "GASTOS"; ws["L12"].font = Font(bold=True)
    ws["L13"].value = "ENVÍO"
    ws["L14"].value = "OTROS"
    ws["K13"].number_format = '_ "$"* #,##0_ ;_ "$"* \\-#,##0_ ;_ "$"* "-"_ ;_ @_ '
    ws["K14"].number_format = '_ "$"* #,##0_ ;_ "$"* \\-#,##0_ ;_ "$"* "-"_ ;_ @_ '
    ws["K15"].value = "=SUM(K13:K14)"; ws["K15"].number_format = '_ "$"* #,##0_ ;_ "$"* \\-#,##0_ ;_ "$"* "-"_ ;_ @_ '

    # Margen final
    ws["L18"].value = "MARGEN "; ws["L18"].font = Font(bold=True)
    ws["K18"].value = "=(G9-K9)-K15"; ws["K18"].number_format = '_ "$"* #,##0_ ;_ "$"* \\-#,##0_ ;_ "$"* "-"_ ;_ @_ '

    # Anchos aproximados
    widths = [10,10,12,40,18,18,18,10,22,16,16,22]
    for i,w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w

    wb.save(xlsx_path)


def _layout_costeo_sheet(xlsx_path, rows_costeo):
    try:
        from openpyxl import load_workbook
        from openpyxl.styles import Font, Alignment, PatternFill, Protection
        from openpyxl.utils import get_column_letter
    except Exception:
        return

    wb = load_workbook(xlsx_path)
    if "COSTEO" in wb.sheetnames:
        ws = wb["COSTEO"]
        for row in ws["A1":"L200"]:
            for cell in row:
                cell.value = None
                cell.number_format = "General"
                cell.font = Font(bold=False)
                cell.alignment = Alignment(horizontal="left", vertical="center")
                cell.protection = Protection(locked=True)
    else:
        ws = wb.create_sheet("COSTEO", 0)

    grey = PatternFill("solid", fgColor="D9D9D9")
    money_fmt = '_ "$"* #,##0_ ;_ "$"* \\-#,##0_ ;_ "$"* "-"_ ;_ @_ '

    ws["I1"].value = "DATOS OFERTA"; ws["I1"].font = Font(bold=True)
    ws["J1"].value = "DATOS COMPRA ACTUAL"; ws["J1"].font = Font(bold=True)

    headers_left = ["ITEM","UNIDAD","TIPO","MODELO","PART_NUMBER",
                    "PRECIO_COMPRA_BRUTO","VALOR_OFERTA_BRUTO","%_MARGEN","PROVEEDOR"]
    for col, h in enumerate(headers_left, start=1):
        c = ws.cell(2, col); c.value = h
        c.font = Font(bold=True); c.alignment = Alignment(horizontal="center", vertical="center"); c.fill = grey
        c.protection = Protection(locked=True)

    headers_right = ["PRECIO UNT. ACTUAL","TOTAL","PROVEEDOR ACTUAL"]
    for i, h in enumerate(headers_right, start=10):
        c = ws.cell(2, i); c.value = h
        c.font = Font(bold=True); c.alignment = Alignment(horizontal="center", vertical="center"); c.fill = grey
        c.protection = Protection(locked=True)

    cur = 3
    last_non_ship_row = None
    ship_value = 0
    for r in rows_costeo:
        is_ship = (str(r.get("TIPO","")).strip().upper() in {"FLETE","DESPACHO"}) or \
                  (str(r.get("ITEM","")).strip().upper()=="DESPACHO")

        ws.cell(cur, 1).value = r.get("ITEM","")
        ws.cell(cur, 2).value = int(r.get("UNIDAD",0) or 0)
        ws.cell(cur, 3).value = r.get("TIPO","")
        ws.cell(cur, 4).value = r.get("MODELO","")
        ws.cell(cur, 5).value = r.get("PART_NUMBER","")
        ws.cell(cur, 9).value  = r.get("PROVEEDOR","")

        ws.cell(cur, 6).value = int(r.get("PRECIO_COMPRA_BRUTO",0) or 0)
        ws.cell(cur, 6).number_format = money_fmt
        ws.cell(cur, 7).value = int(r.get("VALOR_OFERTA_BRUTO",0) or 0)
        ws.cell(cur, 7).number_format = money_fmt
        ws.cell(cur, 8).value = float(r.get("%_MARGEN",0) or 0)

        if not is_ship:
            ws.cell(cur, 10).number_format = money_fmt
            ws.cell(cur, 11).value = f"=(J{cur})*B{cur}"
            ws.cell(cur, 11).number_format = money_fmt
            last_non_ship_row = cur
        else:
            ship_value += int(r.get("PRECIO_COMPRA_BRUTO",0) or 0)

        ws.cell(cur, 10).protection = Protection(locked=False)
        ws.cell(cur, 12).protection = Protection(locked=False)
        cur += 1

    last_row = cur - 1

    ws["F9"].value = "TOTAL OFERTA INICIAL"; ws["F9"].font = Font(bold=True); ws["F9"].fill = grey
    ws["G9"].value = f"=SUM(G3:G{last_row})"; ws["G9"].number_format = money_fmt; ws["G9"].fill = grey

    ws["L9"].value = "VALOR OFERTA FINAL"; ws["L9"].font = Font(bold=True); ws["L9"].fill = grey
    if last_non_ship_row and last_non_ship_row >= 3:
        ws["K9"].value = f"=SUM(K3:K{last_non_ship_row})"
        ws["K9"].number_format = money_fmt; ws["K9"].fill = grey

    ws["L12"].value = "GASTOS"; ws["L12"].font = Font(bold=True)
    ws["L13"].value = "ENVÍO";  ws["K13"].value = ship_value; ws["K13"].number_format = money_fmt
    ws["L14"].value = "OTROS";  ws["K14"].number_format = money_fmt
    ws["K15"].value = "=SUM(K13:K14)"; ws["K15"].number_format = money_fmt

    ws["L18"].value = "MARGEN"; ws["L18"].font = Font(bold=True)
    ws["K18"].value = "=(G9-K9)-K15"; ws["K18"].number_format = money_fmt

    widths = [10,10,12,40,18,18,18,10,22,16,16,22]
    for i,w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w

    ws.protection.sheet = True
    ws["K13"].protection = Protection(locked=False)
    ws["K14"].protection = Protection(locked=False)

    wb.save(xlsx_path)
