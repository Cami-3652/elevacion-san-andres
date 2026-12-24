import streamlit as st
import pandas as pd
import openpyxl
import re

st.set_page_config(page_title="Elevación - Marcha Blanca", layout="wide", page_icon="🏗️")

try:
    from streamlit_autorefresh import st_autorefresh
    st_autorefresh(interval=10000, key="auto_refresh_cloud")
except:
    pass

st.markdown("""
<style>
.top-bar{background:linear-gradient(90deg,#0F2A44 0%,#1A4A7A 100%);padding:18px 22px;border-radius:14px;color:white}
.top-bar h1{margin:0;font-size:26px;font-weight:800}
.top-bar p{margin:4px 0 0 0;opacity:.85}
.kpi{background:white;border-radius:12px;padding:14px;border:1px solid #E5E7EB;text-align:center}
.kpi-num{font-size:24px;font-weight:800}
.kpi-lab{font-size:11px;color:#6B7280;text-transform:uppercase}
.tabla-wrap{overflow-x:auto; background:white; border-radius:12px; border:1px solid #E5E7EB; padding:12px;}
table.elev{border-collapse:separate; border-spacing:4px; width:100%; table-layout:fixed;}
table.elev th{font-size:12px; color:#374151; padding:6px 0; text-align:center; font-weight:800;}
table.elev td{padding:0; text-align:center;}
td.piso{background:#0F2A44; color:white; font-weight:800; font-size:13px; border-radius:7px; width:78px; min-width:78px; height:36px;}
td.celda{height:36px; border-radius:6px; font-weight:800; font-size:13px; color:white;}
.ley{display:flex; gap:10px; flex-wrap:wrap; margin:12px 0}
.ley div{padding:8px 14px;border-radius:8px;font-weight:700;font-size:13px;color:white}
.edit-box{background:#FFF7ED; border:1px solid #FDBA74; border-radius:12px; padding:16px;}
</style>
""", unsafe_allow_html=True)

COLORES = {"RECIBIDO CONFORME":"#00B050","CON FALLAS":"#FF0000","ENTREGADO POR SC / AVANCE":"#FFD700","SIN REVISAR":"#E5E7EB","NO EXISTE":"#000000"}
SIMBOLO = {"RECIBIDO CONFORME":"✓","CON FALLAS":"✕","ENTREGADO POR SC / AVANCE":"◐","SIN REVISAR":"","NO EXISTE":"—"}

def color_a_estado(rgb):
    if not rgb: return "SIN REVISAR"
    rgb = str(rgb).upper()
    if rgb in ("FF000000","00000000","000000"): return "NO EXISTE"
    if "00B050" in rgb: return "RECIBIDO CONFORME"
    if "FF0000" in rgb: return "CON FALLAS"
    if "FFFF00" in rgb: return "ENTREGADO POR SC / AVANCE"
    return "SIN REVISAR"

def limpiar_piso(valor):
    if valor is None: return None
    txt = str(valor).strip().upper()
    if any(p in txt for p in ["CARGA","CON","ENTRE","RECE","FICHA","TOTAL","OBS","PISO R"]): return None
    m = re.fullmatch(r"(PISO\s*)?(\d+)(\.0)?", txt)
    if not m: return None
    num = int(m.group(2))
    return num if 1 <= num <= 20 else None

def cargar(file):
    wb = openpyxl.load_workbook(file, data_only=True)
    regs = []
    for hoja in wb.sheetnames:
        ws = wb[hoja]
        hr = None
        for row in ws.iter_rows(min_row=1, max_row=100):
            for c in row:
                if c.value and "SUPERVISOR" in str(c.value):
                    hr = c.row; break
            if hr: break
        if not hr: continue
        for r in range(hr+1, ws.max_row+1):
            piso_num = limpiar_piso(ws.cell(row=r, column=3).value)
            if piso_num is None: continue
            for idx, col in enumerate(range(4,25), start=1):
                cell = ws.cell(row=r, column=col)
                try: rgb = cell.fill.fgColor.rgb if cell.fill and cell.fill.fgColor else None
                except: rgb = None
                regs.append({"Partida": hoja.strip(), "Piso": piso_num, "Depto": idx, "Estado": color_a_estado(rgb)})
    return pd.DataFrame(regs)

st.sidebar.header("📂 1. Sube tu Excel")
archivo = st.sidebar.file_uploader("Control De Registros Marcha Blanca", type=["xlsx"])

if archivo is None:
    st.markdown('<div class="top-bar"><h1>🏗️ ELEVACIÓN - Marcha Blanca</h1><p>Obra SAN ANDRÉS • Sube el Excel en la barra de la izquierda para ver la elevación</p></div>', unsafe_allow_html=True)
    st.info("👈 Sube tu archivo Excel para empezar. En Streamlit Cloud no se lee desde tu PC, hay que subirlo aquí.")
    st.stop()

df_base = cargar(archivo)

st.sidebar.header("🏗️ 2. Ver Elevación")
partida = st.sidebar.selectbox("PARTIDA / Actividad", sorted(df_base["Partida"].astype(str).unique(), key=str))
ver_solo = st.sidebar.selectbox("Resaltar", ["TODOS","Solo CON FALLAS","Solo RECIBIDO","Solo SIN REVISAR","Solo NO EXISTE"])

st.markdown(f'<div class="top-bar"><h1>🏗️ ELEVACIÓN - {partida}</h1><p>Marcha Blanca • Obra SAN ANDRÉS • 1 cuadro = 1 Depto en 1 Piso</p></div>', unsafe_allow_html=True)

if "ediciones" not in st.session_state:
    st.session_state.ediciones = {}

df = df_base.copy()
for (p, piso, dpto), nuevo in st.session_state.ediciones.items():
    df.loc[(df["Partida"]==p) & (df["Piso"]==piso) & (df["Depto"]==dpto), "Estado"] = nuevo

df_p = df[df["Partida"]==partida].copy()

st.markdown('<div class="ley"><div style="background:#00B050">🟢 RECIBIDO</div><div style="background:#FF0000">🔴 FALLA</div><div style="background:#FFD700;color:#422006">🟡 ENTREGADO / AVANCE</div><div style="background:#D9D9D9;color:#374151">⬜ SIN REVISAR</div><div style="background:#000000">⬛ NO EXISTE</div></div>', unsafe_allow_html=True)

total=len(df_p); conf=(df_p["Estado"]=="RECIBIDO CONFORME").sum(); fall=(df_p["Estado"]=="CON FALLAS").sum(); entr=(df_p["Estado"]=="ENTREGADO POR SC / AVANCE").sum(); noex=(df_p["Estado"]=="NO EXISTE").sum()
den=total-noex; avance=round(conf/den*100,1) if den else 0

k1,k2,k3,k4,k5,k6=st.columns(6)
for col,num,lab,color in [(k1,total,"Total","#0F2A44"),(k2,conf,"🟢 Conforme","#00B050"),(k3,fall,"🔴 Fallas","#FF0000"),(k4,entr,"🟡 Entregado","#CA8A04"),(k5,noex,"⬛ No Existe","#000000"),(k6,f"{avance}%","% Avance","#0F2A44")]:
    with col: st.markdown(f'<div class="kpi"><div class="kpi-num" style="color:{color}">{num}</div><div class="kpi-lab">{lab}</div></div>', unsafe_allow_html=True)

pivot=df_p.pivot_table(index="Piso",columns="Depto",values="Estado",aggfunc="first").sort_index(ascending=False)
html=['<div class="tabla-wrap"><table class="elev"><thead><tr><th style="width:78px">PISO</th>']
for d in range(1,22): html.append(f'<th>{d}</th>')
html.append('</tr></thead><tbody>')
for piso,fila in pivot.iterrows():
    html.append(f'<tr><td class="piso">PISO {piso}</td>')
    for d in range(1,22):
        estado=fila.get(d,"SIN REVISAR"); op="1"
        if ver_solo=="Solo CON FALLAS" and estado!="CON FALLAS": op="0.2"
        if ver_solo=="Solo RECIBIDO" and estado!="RECIBIDO CONFORME": op="0.2"
        if ver_solo=="Solo SIN REVISAR" and estado!="SIN REVISAR": op="0.2"
        if ver_solo=="Solo NO EXISTE" and estado!="NO EXISTE": op="0.2"
        txt="white" if estado in ["RECIBIDO CONFORME","CON FALLAS","NO EXISTE"] else "#422006" if estado=="ENTREGADO POR SC / AVANCE" else "#9CA3AF"
        html.append(f'<td><div class="celda" title="Piso {piso} Depto {d} {estado}" style="background:{COLORES.get(estado)};color:{txt};opacity:{op}">{SIMBOLO.get(estado,"")}</div></td>')
    html.append('</tr>')
html.append('</tbody></table></div>')
st.markdown("".join(html), unsafe_allow_html=True)

st.divider()
st.markdown('<div class="edit-box">', unsafe_allow_html=True)
st.subheader("✏️ Editar color de celda")
c1,c2,c3,c4=st.columns([1,1,1.5,1])
with c1: piso_edit=st.selectbox("PISO",sorted(df_p["Piso"].unique(),reverse=True))
with c2: depto_edit=st.selectbox("DEPTO",list(range(1,22)))
with c3: nuevo_estado=st.selectbox("Nuevo color",list(COLORES.keys()),format_func=lambda x:{"RECIBIDO CONFORME":"🟢 VERDE","CON FALLAS":"🔴 ROJO","ENTREGADO POR SC / AVANCE":"🟡 AMARILLO","SIN REVISAR":"⬜ GRIS","NO EXISTE":"⬛ NEGRO"}[x])
with c4:
    st.write("‎")
    if st.button("💾 Pintar celda",use_container_width=True,type="primary"):
        st.session_state.ediciones[(partida,piso_edit,depto_edit)]=nuevo_estado; st.rerun()
st.markdown('</div>', unsafe_allow_html=True)