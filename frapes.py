# -*- coding: utf-8 -*-
"""
Frappés POS · sistema de ventas, inventario y contabilidad básica.
Ejecutar:  streamlit run frapes.py
"""
import os
import uuid
from datetime import date, datetime, timedelta

import pandas as pd
import plotly.graph_objects as go
import streamlit as st

import db
from db import (CATEGORIAS, CATEGORIAS_GASTO, T_DET, T_GAS, T_MOV, T_PROD,
                T_VENTAS, NegocioError, ahora)
from reporte_excel import generar_excel

st.set_page_config(page_title="Frappés POS", page_icon="🥤", layout="wide",
                   initial_sidebar_state="expanded")


def secreto(nombre, defecto=None):
    try:
        return st.secrets[nombre]
    except Exception:
        return os.environ.get(nombre, defecto)


NEGOCIO = secreto("NEGOCIO", "Frappés POS")

# =====================================================================
# ESTILO
# =====================================================================
CSS = """
<style>
@import url('https://fonts.googleapis.com/css2?family=DM+Sans:wght@400;500;700&family=Fraunces:opsz,wght@9..144,600;9..144,800&display=swap');
:root{
  --bg:#17110e; --panel:#241a15; --panel2:#2e2119; --linea:#3d2d23;
  --texto:#f4ebe0; --suave:#b8a898;
  --matcha:#a6d15a; --caramelo:#e0a458; --frutilla:#e0567f; --hielo:#7fd1c7;
}
html, body, [class*="css"], .stApp { font-family:'DM Sans', sans-serif; }
h1, h2, h3, .marca, .k-v { font-family:'Fraunces', serif !important; letter-spacing:-.01em; }
.block-container { padding-top: 2.2rem; max-width: 1500px; }
section[data-testid="stSidebar"] { background: var(--panel); border-right:1px solid var(--linea); }

/* ---- marca y encabezados */
.marca { font-size:1.65rem; font-weight:800; color:var(--texto); margin:.2rem 0 .1rem; }
.marca span { color:var(--matcha); }
.pagehead h1 { font-size:2.3rem; margin:0; line-height:1.1; font-weight:800; }
.pagehead p  { color:var(--suave); margin:.25rem 0 .7rem; }
.hilo { display:block; height:3px; width:96px; border-radius:3px;
  background:linear-gradient(90deg,var(--matcha),var(--caramelo),var(--frutilla),var(--matcha));
  background-size:300% 100%; animation:corre 6s linear infinite; margin-bottom:1.1rem; }
@keyframes corre { to { background-position:300% 0; } }

/* ---- KPIs: la entrada escalonada es el único movimiento "de carga" */
.kpis { display:grid; grid-template-columns:repeat(auto-fit,minmax(190px,1fr)); gap:14px; margin:.2rem 0 1.3rem; }
.kpi { background:var(--panel); border:1px solid var(--linea); border-left:4px solid var(--c,var(--matcha));
  border-radius:14px; padding:14px 16px; transition:transform .18s ease, border-color .18s ease, box-shadow .18s ease;
  animation:entra .5s cubic-bezier(.2,.7,.2,1) both; animation-delay:calc(var(--i)*70ms); }
.kpi:hover { transform:translateY(-3px); box-shadow:0 10px 24px rgba(0,0,0,.35); border-color:var(--c,var(--matcha)); }
.k-l { color:var(--suave); font-size:.86rem; }
.k-v { font-size:1.75rem; font-weight:800; color:var(--texto); margin:.1rem 0; white-space:nowrap; }
.k-s { font-size:.8rem; color:var(--suave); }
.k-s.sube { color:var(--matcha); } .k-s.baja { color:var(--frutilla); }
@keyframes entra { from { opacity:0; transform:translateY(14px); } to { opacity:1; transform:none; } }

/* ---- tarjetas de producto y stock */
div[data-testid="stVerticalBlockBorderWrapper"] { border-radius:14px; transition:border-color .18s ease, background .18s ease; }
div[data-testid="stVerticalBlockBorderWrapper"]:hover { border-color:rgba(166,209,90,.55); }
.p-nombre { font-weight:700; font-size:1.02rem; line-height:1.2; min-height:2.4em; }
.p-precio { font-family:'Fraunces',serif; font-size:1.5rem; font-weight:800; color:var(--matcha); }
.p-cat { color:var(--suave); font-size:.78rem; }
.barra { height:7px; background:#3a2b22; border-radius:6px; overflow:hidden; margin:.45rem 0 .15rem; }
.barra > span { display:block; height:100%; width:var(--p); border-radius:6px; background:var(--matcha);
  animation:llena .9s cubic-bezier(.2,.7,.2,1) both; }
.barra > span.bajo { background:var(--caramelo); } .barra > span.cero { background:var(--frutilla); }
@keyframes llena { from { width:0; } to { width:var(--p); } }
.stock-t { color:var(--suave); font-size:.78rem; }

/* ---- carrito */
.total-box { background:linear-gradient(135deg,#2e2119,#241a15); border:1px solid var(--linea); border-radius:14px;
  padding:12px 16px; margin:.6rem 0; display:flex; justify-content:space-between; align-items:baseline; }
.total-box b { font-family:'Fraunces',serif; font-size:2rem; color:var(--matcha); }
.vacio { border:1.5px dashed var(--linea); border-radius:14px; padding:26px 12px; text-align:center; color:var(--suave); }
.linea-item { font-size:.95rem; line-height:1.25; }
.linea-item small { color:var(--suave); }

/* ---- estado de conexión */
.pill { display:inline-flex; align-items:center; gap:8px; padding:6px 12px; border-radius:99px; font-size:.82rem;
  background:var(--panel2); border:1px solid var(--linea); }
.pill i { width:9px; height:9px; border-radius:50%; background:var(--matcha); animation:pulso 2s ease-in-out infinite; }
.pill.off i { background:var(--frutilla); animation-duration:.9s; }
.pill.loc i { background:var(--caramelo); }
@keyframes pulso { 0%,100% { box-shadow:0 0 0 0 rgba(166,209,90,.55);} 50% { box-shadow:0 0 0 7px rgba(166,209,90,0);} }

/* ---- botones */
.stButton > button, .stDownloadButton > button, div[data-testid="stFormSubmitButton"] > button {
  border-radius:10px; font-weight:700; transition:transform .12s ease, box-shadow .12s ease; }
.stButton > button:hover, .stDownloadButton > button:hover { transform:translateY(-1px); }
.stButton > button:active { transform:scale(.97); }
button[kind="primary"], button[data-testid="stBaseButton-primary"] { color:#1b2a05 !important; }
.ticket { font-family:ui-monospace,Menlo,Consolas,monospace; white-space:pre; background:#fffdf7; color:#2b2118;
  padding:14px 16px; border-radius:8px; font-size:.82rem; line-height:1.35; overflow-x:auto; }

@media (prefers-reduced-motion: reduce) { *, *::before, *::after { animation:none !important; transition:none !important; } }
</style>
"""
st.markdown(CSS, unsafe_allow_html=True)

C_MATCHA, C_CARAMELO, C_FRUTILLA, C_HIELO = "#a6d15a", "#e0a458", "#e0567f", "#7fd1c7"
SECUENCIA = [C_MATCHA, C_CARAMELO, C_FRUTILLA, C_HIELO, "#b79cf0", "#f2d16b", "#7aa6ff"]
DIAS = ["Lun", "Mar", "Mié", "Jue", "Vie", "Sáb", "Dom"]
DIAS_LARGO = ["Lunes", "Martes", "Miércoles", "Jueves", "Viernes", "Sábado", "Domingo"]


def bs(x):
    return f"Bs. {x:,.2f}"


def estilo(fig, alto=340, leyenda=True):
    fig.update_layout(
        template="plotly_dark", paper_bgcolor="rgba(0,0,0,0)", plot_bgcolor="rgba(0,0,0,0)",
        font=dict(family="DM Sans, sans-serif", color="#f4ebe0"), height=alto,
        margin=dict(l=8, r=8, t=44, b=8), colorway=SECUENCIA, showlegend=leyenda,
        legend=dict(orientation="h", y=-0.18, x=0), title=dict(font=dict(size=15), x=0.01),
        hoverlabel=dict(bgcolor="#2e2119", font_size=13), transition=dict(duration=450))
    fig.update_xaxes(gridcolor="rgba(255,255,255,.06)", zeroline=False)
    fig.update_yaxes(gridcolor="rgba(255,255,255,.06)", zeroline=False)
    return fig


def grafico(fig, alto=340, leyenda=True):
    st.plotly_chart(estilo(fig, alto, leyenda), width="stretch", config={"displayModeBar": False})


def encabezado(titulo, sub=""):
    st.markdown(f'<div class="pagehead"><h1>{titulo}</h1><p>{sub}</p><span class="hilo"></span></div>',
                unsafe_allow_html=True)


def tarjetas(items):
    """items: (etiqueta, valor, detalle, color, clase_detalle)"""
    html = ""
    for i, (et, val, det, col, cl) in enumerate(items):
        html += (f'<div class="kpi" style="--i:{i};--c:{col}"><div class="k-l">{et}</div>'
                 f'<div class="k-v">{val}</div><div class="k-s {cl}">{det}</div></div>')
    grid = ' style="grid-template-columns:repeat(3,1fr)"' if len(items) == 6 else ""
    st.markdown(f'<div class="kpis"{grid}>{html}</div>', unsafe_allow_html=True)


def delta(actual, previo):
    if previo in (0, None) or pd.isna(previo):
        return "", ""
    p = (actual - previo) / abs(previo) * 100
    return (f"▲ {p:.1f}% vs. período anterior", "sube") if p >= 0 else (f"▼ {abs(p):.1f}% vs. período anterior", "baja")


# =====================================================================
# ACCESO (PIN opcional)
# =====================================================================
PIN = secreto("APP_PIN")
if PIN and not st.session_state.get("auth"):
    _, centro, _ = st.columns([1, 1, 1])
    with centro:
        st.markdown(f'<div class="marca" style="margin-top:18vh">🥤 {NEGOCIO}</div>', unsafe_allow_html=True)
        st.caption("Ingresa tu PIN para continuar.")
        with st.form("login"):
            pin = st.text_input("PIN", type="password", label_visibility="collapsed", placeholder="PIN")
            if st.form_submit_button("Entrar", type="primary", width="stretch"):
                if pin == str(PIN):
                    st.session_state.auth = True
                    st.rerun()
                st.error("PIN incorrecto.")
    st.stop()

# =====================================================================
# CONEXIÓN
# =====================================================================


@st.cache_resource(show_spinner=False)
def motor():
    return db.crear_motor(secreto("DATABASE_URL"))


eng, MODO = motor()
ONLINE = db.hay_conexion(eng)
ERROR_INICIO = ""
if ONLINE and not st.session_state.get("esquema_ok"):
    try:
        db.crear_esquema(eng)
        db.sembrar_si_vacio(eng)
        st.session_state.esquema_ok = True
    except Exception as e:  # noqa: BLE001
        ONLINE, ERROR_INICIO = False, str(e)
st.session_state.online = ONLINE

if ONLINE:
    sincronizadas, conflictos = db.sincronizar_pendientes(eng)
    if sincronizadas:
        st.toast(f"✅ {sincronizadas} venta(s) pendientes se sincronizaron.")
PENDIENTES = db.leer_pendientes()


def aviso_sin_conexion():
    st.warning("Sin conexión a la base de datos. Puedes seguir vendiendo en **Vender**: "
               "las ventas quedan guardadas en este equipo y se envían solas cuando vuelva el internet.")
    if ERROR_INICIO:
        st.caption(f"Detalle técnico: {ERROR_INICIO}")


# =====================================================================
# MENÚ LATERAL
# =====================================================================
PAGINAS = ["🛒 Vender", "📊 Panel", "📦 Inventario", "🧾 Ventas", "💸 Gastos",
           "📤 Reportes Excel", "🗄️ Datos y respaldo"]

with st.sidebar:
    st.markdown(f'<div class="marca">🥤 {NEGOCIO.split()[0]} <span>{" ".join(NEGOCIO.split()[1:])}</span></div>',
                unsafe_allow_html=True)
    if ONLINE:
        clase, texto = ("pill", "Conectado · nube") if MODO == "nube" else ("pill loc", "Base local en este equipo")
    else:
        clase, texto = "pill off", "Sin conexión"
    st.markdown(f'<span class="{clase}"><i></i>{texto}</span>', unsafe_allow_html=True)
    if PENDIENTES:
        st.markdown(f"<div style='margin-top:8px;color:{C_CARAMELO};font-size:.85rem'>"
                    f"⏳ {len(PENDIENTES)} venta(s) en cola de envío</div>", unsafe_allow_html=True)
    st.write("")
    pagina = st.radio("Módulo", PAGINAS, label_visibility="collapsed", key="nav")
    st.divider()
    f = ahora()
    st.caption(f"{DIAS_LARGO[f.weekday()]} {f:%d/%m/%Y} · {f:%H:%M} · Bolivia")
    if PIN and st.button("Cerrar sesión", width="stretch"):
        st.session_state.auth = False
        st.rerun()


# =====================================================================
# VENDER
# =====================================================================
def productos_actuales(solo_activos=True):
    if ONLINE:
        df = db.leer_productos(eng, solo_activos=solo_activos)
    else:
        df = db.productos_en_cache()
        if solo_activos and not df.empty:
            df = df[df.activo.astype(bool)]
    return df


def agregar(nombre, tope):
    c = st.session_state.carrito
    if c.get(nombre, 0) < tope:
        c[nombre] = c.get(nombre, 0) + 1


def quitar(nombre):
    c = st.session_state.carrito
    c[nombre] = c.get(nombre, 0) - 1
    if c[nombre] <= 0:
        c.pop(nombre, None)


def borrar(nombre):
    st.session_state.carrito.pop(nombre, None)


def vaciar():
    st.session_state.carrito = {}


def confirmar_venta():
    s = st.session_state
    if not s.carrito:
        return
    prod = productos_actuales(False).set_index("nombre")
    items = [dict(producto=n, categoria=prod.loc[n, "categoria"], cantidad=int(q),
                  precio=float(prod.loc[n, "precio"]), costo=float(prod.loc[n, "costo"]))
             for n, q in s.carrito.items() if n in prod.index]
    total = sum(i["cantidad"] * i["precio"] for i in items)
    t = ahora()
    cab = dict(fecha=t.strftime("%Y-%m-%d"), hora=t.strftime("%H:%M:%S"),
               cliente=(s.get("cliente") or "").strip() or "Mostrador",
               modalidad=s.get("modalidad", "Para llevar"), pago=s.get("pago", "Efectivo"),
               notas=(s.get("notas") or "").strip())
    uid = uuid.uuid4().hex
    try:
        if not s.get("online", True):
            raise OSError("sin conexión")
        vid = db.registrar_venta(eng, cab, items, uid)
        s.msg = ("ok", f"Venta #{vid} registrada por {bs(total)}.")
        s.ultima = vid
    except NegocioError as e:
        s.msg = ("error", str(e))
        return
    except db.ERRORES_CONEXION:
        db.encolar_venta(cab, items, uid)
        s.msg = ("warn", f"Sin conexión: la venta de {bs(total)} quedó guardada en este equipo "
                         "y se enviará sola cuando vuelva el internet.")
    s.carrito = {}
    s.cliente = ""
    s.notas = ""
    s.recibido = 0.0


def ticket_texto(v, dets):
    ancho = 34
    L = [NEGOCIO.center(ancho), "-" * ancho,
         f"Pedido #{v['id']}   {v['fecha']} {str(v['hora'])[:5]}",
         f"Cliente: {v['cliente']}", f"{v['modalidad']} · {v['pago']}", "-" * ancho]
    for d in dets:
        L.append(f"{d['cantidad']} x {d['producto']}"[:ancho])
        L.append(f"{'':>6}{d['precio']:>7.2f} c/u{d['subtotal']:>14.2f}"[:ancho + 2])
    L += ["-" * ancho, f"{'TOTAL Bs.':<20}{v['total']:>14.2f}", "", "¡Gracias por tu compra!".center(ancho)]
    return "\n".join(L)


def mostrar_mensaje():
    msg = st.session_state.pop("msg", None)
    if msg:
        tipo, texto = msg
        {"ok": st.success, "warn": st.warning, "error": st.error}[tipo](texto)


def pagina_vender():
    encabezado("Vender", "Toca un producto para agregarlo al pedido.")
    mostrar_mensaje()
    if not ONLINE:
        aviso_sin_conexion()
    prod = productos_actuales()
    if prod.empty:
        st.info("Todavía no hay productos. Crea el primero en **Inventario → Productos**.")
        return
    s = st.session_state
    s.setdefault("carrito", {})
    s.setdefault("modalidad", "Para llevar")
    s.setdefault("pago", "Efectivo")

    izq, der = st.columns([1.75, 1], gap="large")

    with izq:
        b1, b2 = st.columns([1.3, 2])
        q = b1.text_input("Buscar", placeholder="Buscar producto…", label_visibility="collapsed")
        cats = ["Todas"] + sorted(prod.categoria.unique())
        cat = b2.radio("Categoría", cats, horizontal=True, label_visibility="collapsed", key="cat_pos")
        vista = prod.copy()
        if q:
            vista = vista[vista.nombre.str.contains(q, case=False, regex=False)]
        if cat != "Todas":
            vista = vista[vista.categoria == cat]
        if vista.empty:
            st.info("No hay productos con ese filtro.")
        cols = st.columns(3)
        for i, p in enumerate(vista.itertuples(index=False)):
            en = s.carrito.get(p.nombre, 0)
            libre = int(p.stock) - en
            with cols[i % 3]:
                with st.container(border=True):
                    pct = min(100, max(3, int(p.stock / max(p.stock_min * 4, 1) * 100))) if p.stock > 0 else 0
                    tono = "cero" if p.stock <= 0 else ("bajo" if p.stock <= p.stock_min else "")
                    quedan = "Agotado" if p.stock <= 0 else f"Quedan {int(p.stock)}"
                    st.markdown(
                        f'<div class="p-cat">{p.categoria}</div><div class="p-nombre">{p.nombre}</div>'
                        f'<div class="p-precio">{bs(p.precio)}</div>'
                        f'<div class="barra"><span class="{tono}" style="--p:{pct}%"></span></div>'
                        f'<div class="stock-t">{quedan}' + (f' · en pedido: {en}' if en else '') + '</div>',
                        unsafe_allow_html=True)
                    st.button("＋ Agregar", key=f"add_{p.nombre}", on_click=agregar,
                              args=(p.nombre, int(p.stock)), disabled=libre <= 0,
                              width="stretch", type="primary" if en == 0 else "secondary")

    with der:
        precios = prod.set_index("nombre")
        carrito = {n: q for n, q in s.carrito.items() if n in precios.index}
        s.carrito = carrito
        n_items = sum(carrito.values())
        st.markdown(f"### Pedido ({n_items})" if n_items else "### Pedido")
        if not carrito:
            st.markdown('<div class="vacio">El pedido está vacío.<br>Elige un producto de la izquierda.</div>',
                        unsafe_allow_html=True)
        total = 0.0
        for n, q in carrito.items():
            pr = float(precios.loc[n, "precio"])
            total += pr * q
            a, b, c, d = st.columns([3.2, 1, 1, 1], vertical_alignment="center")
            a.markdown(f'<div class="linea-item"><b>{n}</b><br><small>{q} × {pr:.2f} = {pr*q:.2f}</small></div>',
                       unsafe_allow_html=True)
            b.button("−", key=f"m_{n}", on_click=quitar, args=(n,), width="stretch")
            c.button("＋", key=f"p_{n}", on_click=agregar, args=(n, int(precios.loc[n, "stock"])),
                     disabled=q >= int(precios.loc[n, "stock"]), width="stretch")
            d.button("✕", key=f"x_{n}", on_click=borrar, args=(n,), width="stretch")
        if carrito:
            st.markdown(f'<div class="total-box"><span>Total a cobrar</span><b>{bs(total)}</b></div>',
                        unsafe_allow_html=True)
            st.text_input("Cliente (opcional)", key="cliente", placeholder="Mostrador")
            m1, m2 = st.columns(2)
            m1.radio("Modalidad", ["Para llevar", "Para comer aquí"], key="modalidad")
            m2.selectbox("Pago", ["Efectivo", "QR / Transferencia", "Tarjeta"], key="pago")
            if s.pago == "Efectivo":
                rec = st.number_input("Recibe del cliente (Bs.)", min_value=0.0, step=5.0, key="recibido")
                if rec:
                    if rec >= total:
                        st.info(f"Cambio a devolver: **{bs(rec - total)}**")
                    else:
                        st.warning(f"Faltan {bs(total - rec)}")
            st.text_input("Notas de preparación", key="notas", placeholder="Sin azúcar, extra hielo…")
            st.button("Confirmar venta", type="primary", width="stretch", on_click=confirmar_venta)
            st.button("Vaciar pedido", width="stretch", on_click=vaciar)

    # última venta y recientes
    if ONLINE:
        st.divider()
        ventas = db.leer(eng, T_VENTAS)
        if "ultima" in s and not ventas.empty:
            v = ventas[ventas.id == s.ultima]
            if not v.empty:
                dets = db.leer(eng, T_DET)
                dets = dets[dets.venta_id == s.ultima].to_dict("records")
                with st.expander(f"🧾 Ticket de la venta #{s.ultima}", expanded=True):
                    txt = ticket_texto(v.iloc[0].to_dict(), dets)
                    st.markdown(f'<div class="ticket">{txt}</div>', unsafe_allow_html=True)
                    st.download_button("Descargar ticket", txt, file_name=f"ticket_{s.ultima}.txt",
                                       key="dl_ticket_ultimo")
        st.markdown("#### Últimas ventas")
        if ventas.empty:
            st.caption("Aún no hay ventas. La primera aparecerá aquí.")
        else:
            rec = ventas.sort_values("id", ascending=False).head(8)
            st.dataframe(rec[["id", "fecha", "hora", "cliente", "pago", "total", "estado"]].rename(columns={
                "id": "Pedido", "fecha": "Fecha", "hora": "Hora", "cliente": "Cliente", "pago": "Pago",
                "total": "Total (Bs.)", "estado": "Estado"}), hide_index=True, width="stretch")


# =====================================================================
# PANEL
# =====================================================================
def elegir_periodo(clave, opciones=("Hoy", "7 días", "30 días", "Este mes", "Todo", "Personalizado"),
                   defecto="30 días", primera=None):
    hoy = ahora().date()
    op = st.radio("Período", opciones, horizontal=True, label_visibility="collapsed",
                  key=f"per_{clave}", index=opciones.index(defecto))
    if op == "Hoy":
        return hoy, hoy, op
    if op == "7 días":
        return hoy - timedelta(days=6), hoy, op
    if op == "30 días":
        return hoy - timedelta(days=29), hoy, op
    if op == "Este mes":
        return hoy.replace(day=1), hoy, op
    if op == "Todo":
        return (primera or hoy), hoy, op
    r = st.date_input("Rango", value=(hoy - timedelta(days=29), hoy), key=f"rng_{clave}", format="DD/MM/YYYY")
    if isinstance(r, (list, tuple)) and len(r) == 2:
        return r[0], r[1], op
    return hoy, hoy, op


def resumen(comp, det_ok, gas, d1, d2):
    a, b = d1.strftime("%Y-%m-%d"), d2.strftime("%Y-%m-%d")
    v = comp[(comp.fecha >= a) & (comp.fecha <= b)]
    g = gas[(gas.fecha >= a) & (gas.fecha <= b)]
    d = det_ok[(det_ok.fecha >= a) & (det_ok.fecha <= b)]
    ing, cos, gas_t = v.total.sum(), v.costo.sum(), g.monto.sum()
    return dict(v=v, d=d, g=g, ingresos=ing, costos=cos, bruta=ing - cos, gastos=gas_t,
                neta=ing - cos - gas_t, pedidos=len(v), unidades=int(d.cantidad.sum()),
                ticket=(ing / len(v)) if len(v) else 0.0)


def pagina_panel():
    encabezado("Panel", "Cómo va el negocio, de un vistazo.")
    if not ONLINE:
        aviso_sin_conexion()
        return
    ventas, det, gas = db.leer(eng, T_VENTAS), db.leer(eng, T_DET), db.leer(eng, T_GAS)
    prod = db.leer_productos(eng)
    comp = ventas[ventas.estado == "Completada"]
    det_ok = det.merge(comp[["id", "fecha", "pago"]], left_on="venta_id", right_on="id", suffixes=("", "_v"))
    primera = datetime.strptime(comp.fecha.min(), "%Y-%m-%d").date() if not comp.empty else None
    d1, d2, op = elegir_periodo("panel", primera=primera)
    if d1 > d2:
        st.error("La fecha inicial no puede ser posterior a la final.")
        return
    R = resumen(comp, det_ok, gas, d1, d2)
    n = (d2 - d1).days + 1
    P = resumen(comp, det_ok, gas, d1 - timedelta(days=n), d1 - timedelta(days=1)) if op != "Todo" else None

    def dl(k):
        return delta(R[k], P[k]) if P else ("", "")

    di, ci = dl("ingresos")
    du, cu = dl("neta")
    dp, cp = dl("pedidos")
    margen = (R["neta"] / R["ingresos"] * 100) if R["ingresos"] else 0
    tarjetas([
        ("Ingresos", bs(R["ingresos"]), di or "ventas completadas", C_MATCHA, ci),
        ("Utilidad bruta", bs(R["bruta"]), f"Costo de lo vendido: {bs(R['costos'])}", C_HIELO, ""),
        ("Gastos", bs(R["gastos"]), f"{len(R['g'])} registro(s)", C_FRUTILLA, ""),
        ("Utilidad neta", bs(R["neta"]), du or f"Margen neto {margen:.1f}%", C_CARAMELO, cu),
        ("Pedidos", f"{R['pedidos']:,}", dp or f"{R['unidades']} unidades", "#b79cf0", cp),
        ("Ticket promedio", bs(R["ticket"]), "por pedido", C_HIELO, ""),
    ])
    if R["pedidos"] == 0:
        st.info("No hay ventas en este período. Prueba con otro rango o registra una venta en **Vender**.")
    else:
        v, d = R["v"].copy(), R["d"].copy()
        v["f"] = pd.to_datetime(v.fecha)
        mensual = n > 62
        if mensual:
            v["k"] = v.f.dt.to_period("M").dt.to_timestamp()
            serie = v.groupby("k").agg(ingresos=("total", "sum"), utilidad=("ganancia", "sum"))
            idx = pd.date_range(d1.replace(day=1), d2, freq="MS")
        else:
            v["k"] = v.f
            serie = v.groupby("k").agg(ingresos=("total", "sum"), utilidad=("ganancia", "sum"))
            idx = pd.date_range(d1, d2, freq="D")
        serie = serie.reindex(idx, fill_value=0)

        fig = go.Figure()
        fig.add_trace(go.Scatter(x=serie.index, y=serie.ingresos, name="Ingresos", mode="lines+markers",
                                 line=dict(color=C_MATCHA, width=3, shape="spline"), fill="tozeroy",
                                 fillcolor="rgba(166,209,90,.12)"))
        fig.add_trace(go.Scatter(x=serie.index, y=serie.utilidad, name="Utilidad", mode="lines+markers",
                                 line=dict(color=C_CARAMELO, width=3, shape="spline")))
        fig.update_layout(title="Ingresos y utilidad por " + ("mes" if mensual else "día"))
        fig.update_yaxes(tickprefix="Bs. ")
        grafico(fig, 360)

        g1, g2 = st.columns(2)
        top = d.groupby("producto").subtotal.sum().sort_values()
        f1 = go.Figure(go.Bar(x=top.values, y=top.index, orientation="h", marker_color=C_MATCHA,
                              text=[f"{x:,.0f}" for x in top.values], textposition="outside"))
        f1.update_layout(title="Ingresos por producto (Bs.)")
        with g1:
            grafico(f1, 340, False)
        pago = v.groupby("pago").total.sum()
        f2 = go.Figure(go.Pie(labels=pago.index, values=pago.values, hole=.55,
                              marker=dict(colors=SECUENCIA, line=dict(color="#17110e", width=2)),
                              textinfo="percent+label"))
        f2.update_layout(title="Cómo pagan tus clientes")
        with g2:
            grafico(f2, 340, False)

        g3, g4 = st.columns(2)
        cat = d.groupby("categoria").subtotal.sum()
        f3 = go.Figure(go.Pie(labels=cat.index, values=cat.values, hole=.55,
                              marker=dict(colors=SECUENCIA[1:], line=dict(color="#17110e", width=2)),
                              textinfo="percent+label"))
        f3.update_layout(title="Ventas por categoría")
        with g3:
            grafico(f3, 320, False)
        mod = v.groupby("modalidad").total.sum()
        f4 = go.Figure(go.Bar(x=mod.index, y=mod.values, marker_color=[C_HIELO, C_FRUTILLA][:len(mod)],
                              text=[bs(x) for x in mod.values], textposition="outside"))
        f4.update_layout(title="Para llevar vs. para comer aquí")
        with g4:
            grafico(f4, 320, False)

        g5, g6 = st.columns(2)
        horas = v.hora.str[:2].astype(int).value_counts().reindex(range(24), fill_value=0).sort_index()
        f5 = go.Figure(go.Bar(x=[f"{h:02d}h" for h in horas.index], y=horas.values, marker_color=C_HIELO))
        f5.update_layout(title="¿A qué hora se vende más?")
        with g5:
            grafico(f5, 320, False)
        dias = v.f.dt.dayofweek.value_counts().reindex(range(7), fill_value=0).sort_index()
        f6 = go.Figure(go.Bar(x=DIAS, y=dias.values, marker_color=C_FRUTILLA, text=dias.values,
                              textposition="outside"))
        f6.update_layout(title="¿Qué días se vende más?")
        with g6:
            grafico(f6, 320, False)

        st.markdown("#### Rentabilidad por producto")
        t = d.groupby("producto").agg(Unidades=("cantidad", "sum"), Ingresos=("subtotal", "sum"),
                                      Costos=("costo_total", "sum")).reset_index()
        t["Utilidad"] = t.Ingresos - t.Costos
        t["Margen"] = t.Utilidad / t.Ingresos
        t["Participación"] = t.Ingresos / t.Ingresos.sum()
        t = t.sort_values("Ingresos", ascending=False).rename(columns={"producto": "Producto"})
        st.dataframe(t, hide_index=True, width="stretch", column_config={
            "Ingresos": st.column_config.NumberColumn(format="Bs. %.2f"),
            "Costos": st.column_config.NumberColumn(format="Bs. %.2f"),
            "Utilidad": st.column_config.NumberColumn(format="Bs. %.2f"),
            "Margen": st.column_config.ProgressColumn(format="percent", min_value=0, max_value=1),
            "Participación": st.column_config.ProgressColumn(format="percent", min_value=0, max_value=1)})

    alertas = prod[prod.stock <= prod.stock_min]
    if len(alertas):
        st.markdown("#### Para reponer")
        a = alertas.assign(Estado=lambda x: x.stock.map(lambda s_: "🔴 Agotado" if s_ <= 0 else "🟠 Stock bajo"))
        st.dataframe(a[["nombre", "categoria", "stock", "stock_min", "Estado"]].rename(columns={
            "nombre": "Producto", "categoria": "Categoría", "stock": "Stock", "stock_min": "Mínimo"}),
            hide_index=True, width="stretch")


# =====================================================================
# INVENTARIO
# =====================================================================
def pagina_inventario():
    encabezado("Inventario", "Existencias, reposición, mermas y cuánto ha bajado cada producto.")
    if not ONLINE:
        aviso_sin_conexion()
        return
    mostrar_mensaje()
    prod = db.leer_productos(eng)
    mov = db.leer(eng, T_MOV)
    t1, t2, t3, t4, t5 = st.tabs(["Existencias", "Reponer o ajustar", "Productos", "Kardex", "Reducción de stock"])

    with t1:
        if prod.empty:
            st.info("No hay productos todavía. Crea uno en la pestaña **Productos**.")
        else:
            act = prod[prod.activo]
            agot = int((act.stock <= 0).sum())
            bajo = int(((act.stock > 0) & (act.stock <= act.stock_min)).sum())
            tarjetas([
                ("Valor a costo", bs((act.stock * act.costo).sum()), "lo que invertiste en stock", C_CARAMELO, ""),
                ("Valor a precio de venta", bs((act.stock * act.precio).sum()), "si lo vendes todo", C_MATCHA, ""),
                ("Productos activos", f"{len(act)}", f"{len(prod) - len(act)} inactivo(s)", C_HIELO, ""),
                ("Stock bajo", f"{bajo}", "por debajo del mínimo", C_CARAMELO, "baja" if bajo else ""),
                ("Agotados", f"{agot}", "sin unidades", C_FRUTILLA, "baja" if agot else ""),
            ])
            vista = prod.assign(
                Estado=prod.apply(lambda r: "🔴 Agotado" if r.stock <= 0 else
                                  ("🟠 Stock bajo" if r.stock <= r.stock_min else "🟢 OK"), axis=1),
                Margen=lambda x: (x.precio - x.costo) / x.precio.where(x.precio > 0, 1),
                Valor=lambda x: x.stock * x.costo,
                Activo=lambda x: x.activo.map({True: "Sí", False: "No"}))
            vista = vista[["nombre", "categoria", "stock", "stock_min", "Estado", "costo", "precio", "Margen", "Valor", "Activo"]]
            st.dataframe(vista.rename(columns={
                "nombre": "Producto", "categoria": "Categoría", "stock": "Stock", "stock_min": "Mínimo",
                "costo": "Costo", "precio": "Precio"}), hide_index=True, width="stretch",
                column_config={
                    "Stock": st.column_config.ProgressColumn(format="%d", min_value=0,
                                                              max_value=int(max(prod.stock.max(), 1))),
                    "Costo": st.column_config.NumberColumn(format="Bs. %.2f"),
                    "Precio": st.column_config.NumberColumn(format="Bs. %.2f"),
                    "Margen": st.column_config.ProgressColumn(format="percent", min_value=0, max_value=1),
                    "Valor": st.column_config.NumberColumn("Valor a costo", format="Bs. %.2f")})

    with t2:
        if prod.empty:
            st.info("Primero crea un producto.")
        else:
            with st.form("form_mov", clear_on_submit=True):
                c1, c2 = st.columns([2, 1])
                nombre = c1.selectbox("Producto", prod.nombre.tolist())
                tipo = c2.radio("Qué pasó", ["Entrada", "Merma", "Ajuste"],
                                captions=["Compré / repuse", "Se perdió o venció", "Conteo físico"])
                c3, c4 = st.columns([1, 2])
                cant = c3.number_input("Cantidad (en Ajuste: el stock real que contaste)", min_value=0, step=1)
                motivo = c4.text_input("Motivo", placeholder="Compra a proveedor, derrame, conteo del domingo…")
                if st.form_submit_button("Guardar movimiento", type="primary"):
                    try:
                        db.mover_stock(eng, nombre, tipo, int(cant), motivo)
                        st.session_state.msg = ("ok", f"Movimiento guardado: {tipo.lower()} de {nombre}.")
                        st.rerun()
                    except NegocioError as e:
                        st.error(str(e))
            st.caption("Las ventas descuentan el stock solas; no hace falta registrarlas aquí. "
                       "Cada movimiento queda en el Kardex y no se puede borrar.")

    with t3:
        a, b = st.columns(2, gap="large")
        with a:
            st.markdown("##### Nuevo producto")
            with st.form("form_nuevo", clear_on_submit=True):
                nom = st.text_input("Nombre")
                cat = st.selectbox("Categoría", CATEGORIAS)
                c1, c2 = st.columns(2)
                pre = c1.number_input("Precio de venta (Bs.)", min_value=0.0, value=20.0, step=0.5)
                cos = c2.number_input("Costo (Bs.)", min_value=0.0, value=7.0, step=0.5)
                c3, c4 = st.columns(2)
                stk = c3.number_input("Stock inicial", min_value=0, value=20, step=1)
                mn = c4.number_input("Stock mínimo (alerta)", min_value=0, value=5, step=1)
                if st.form_submit_button("Crear producto", type="primary"):
                    try:
                        db.crear_producto(eng, nom, cat, pre, cos, stk, mn)
                        st.session_state.msg = ("ok", f"Producto «{nom.strip()}» creado.")
                        st.rerun()
                    except NegocioError as e:
                        st.error(str(e))
        with b:
            st.markdown("##### Editar producto")
            if prod.empty:
                st.caption("Aún no hay productos para editar.")
            else:
                sel = st.selectbox("Producto", prod.nombre.tolist(), key="ed_sel")
                p = prod[prod.nombre == sel].iloc[0]
                with st.form(f"form_edit_{sel}"):
                    cat = st.selectbox("Categoría", CATEGORIAS,
                                       index=CATEGORIAS.index(p.categoria) if p.categoria in CATEGORIAS else 0)
                    c1, c2 = st.columns(2)
                    pre = c1.number_input("Precio (Bs.)", min_value=0.0, value=float(p.precio), step=0.5)
                    cos = c2.number_input("Costo (Bs.)", min_value=0.0, value=float(p.costo), step=0.5)
                    mn = st.number_input("Stock mínimo (alerta)", min_value=0, value=int(p.stock_min), step=1)
                    act = st.checkbox("Activo (se muestra en Vender)", value=bool(p.activo))
                    st.caption(f"Stock actual: {int(p.stock)}. Para cambiarlo usa «Reponer o ajustar».")
                    if st.form_submit_button("Guardar cambios", type="primary"):
                        db.editar_producto(eng, sel, cat, pre, cos, mn, act)
                        st.session_state.msg = ("ok", f"«{sel}» actualizado. Las ventas pasadas no cambian.")
                        st.rerun()

    with t4:
        if mov.empty:
            st.info("Aún no hay movimientos.")
        else:
            f1, f2, f3 = st.columns(3)
            ps = f1.multiselect("Producto", sorted(mov.producto.unique()))
            ts = f2.multiselect("Tipo", db.TIPOS_MOV)
            rg = f3.date_input("Fechas", value=(), format="DD/MM/YYYY", key="kardex_f")
            m = mov.sort_values("id", ascending=False)
            if ps:
                m = m[m.producto.isin(ps)]
            if ts:
                m = m[m.tipo.isin(ts)]
            if isinstance(rg, (list, tuple)) and len(rg) == 2:
                m = m[(m.fecha >= rg[0].strftime("%Y-%m-%d")) & (m.fecha <= rg[1].strftime("%Y-%m-%d"))]
            st.dataframe(m[["fecha", "hora", "producto", "tipo", "cantidad", "stock_resultante", "motivo", "referencia"]]
                         .rename(columns={"fecha": "Fecha", "hora": "Hora", "producto": "Producto", "tipo": "Tipo",
                                          "cantidad": "Cantidad", "stock_resultante": "Stock resultante",
                                          "motivo": "Motivo", "referencia": "Ref."}),
                         hide_index=True, width="stretch")

    with t5:
        if prod.empty or mov.empty:
            st.info("Cuando haya movimientos de stock verás aquí cuánto bajó cada producto.")
        else:
            d1, d2, _ = elegir_periodo("red", ("7 días", "30 días", "Este mes", "Personalizado"))
            r = db.calcular_reduccion(prod, mov, d1.strftime("%Y-%m-%d"), d2.strftime("%Y-%m-%d"))
            base = (r.stock_inicio + r.entradas).sum()
            tarjetas([
                ("Unidades vendidas (netas)", f"{int(r.ventas.sum()):,}", "ventas menos anulaciones", C_MATCHA, ""),
                ("Mermas y ajustes", f"{int(r.mermas.sum()):,}", "unidades perdidas o corregidas", C_FRUTILLA, ""),
                ("Reducción total", f"{int(r.reduccion.sum()):,}", "unidades que salieron", C_CARAMELO, ""),
                ("Reducción sobre lo disponible", f"{(r.reduccion.sum() / base * 100) if base else 0:.1f}%",
                 "de lo que había al inicio + entradas", C_HIELO, ""),
            ])
            fig = go.Figure()
            fig.add_bar(y=r.producto, x=r.stock_inicio, name="Stock al inicio", orientation="h", marker_color=C_CARAMELO)
            fig.add_bar(y=r.producto, x=r.stock_cierre, name="Stock al cierre", orientation="h", marker_color=C_MATCHA)
            fig.update_layout(title="Stock: inicio vs. cierre del período", barmode="group")
            fig.update_yaxes(autorange="reversed")
            grafico(fig, max(300, 70 * len(r)))
            c1, c2 = st.columns(2)
            f2 = go.Figure()
            f2.add_bar(x=r.producto, y=r.ventas, name="Ventas netas", marker_color=C_MATCHA)
            f2.add_bar(x=r.producto, y=r.mermas, name="Mermas y ajustes", marker_color=C_FRUTILLA)
            f2.update_layout(title="¿Por qué salió el stock?", barmode="stack")
            with c1:
                grafico(f2, 340)
            f3 = go.Figure(go.Bar(x=r.producto, y=r.pct_reduccion * 100, marker_color=C_HIELO,
                                  text=[f"{x*100:.0f}%" for x in r.pct_reduccion], textposition="outside"))
            f3.update_layout(title="% de reducción por producto")
            f3.update_yaxes(ticksuffix="%")
            with c2:
                grafico(f3, 340, False)
            st.dataframe(r[["producto", "categoria", "stock_inicio", "entradas", "ventas", "mermas",
                            "stock_cierre", "reduccion", "pct_reduccion", "stock_actual", "estado"]].rename(columns={
                "producto": "Producto", "categoria": "Categoría", "stock_inicio": "Stock inicio",
                "entradas": "Entradas", "ventas": "Ventas netas", "mermas": "Mermas y ajustes",
                "stock_cierre": "Stock cierre", "reduccion": "Reducción", "pct_reduccion": "% reducción",
                "stock_actual": "Stock actual", "estado": "Estado"}), hide_index=True, width="stretch",
                column_config={"% reducción": st.column_config.ProgressColumn(format="percent", min_value=0, max_value=1)})


# =====================================================================
# VENTAS
# =====================================================================
def pagina_ventas():
    encabezado("Ventas", "Historial completo. Las ventas no se borran: se anulan y el stock vuelve.")
    if not ONLINE:
        aviso_sin_conexion()
        return
    mostrar_mensaje()
    ventas = db.leer(eng, T_VENTAS)
    if ventas.empty:
        st.info("Todavía no hay ventas. Registra la primera en **Vender**.")
        return
    primera = datetime.strptime(ventas.fecha.min(), "%Y-%m-%d").date()
    d1, d2, _ = elegir_periodo("ventas", primera=primera, defecto="30 días")
    f1, f2, f3 = st.columns(3)
    est = f1.multiselect("Estado", ["Completada", "Anulada"], default=["Completada", "Anulada"])
    pag = f2.multiselect("Pago", sorted(ventas.pago.dropna().unique()))
    txt = f3.text_input("Cliente", placeholder="Buscar por nombre…")
    v = ventas[(ventas.fecha >= d1.strftime("%Y-%m-%d")) & (ventas.fecha <= d2.strftime("%Y-%m-%d"))
               & ventas.estado.isin(est)]
    if pag:
        v = v[v.pago.isin(pag)]
    if txt:
        v = v[v.cliente.str.contains(txt, case=False, regex=False)]
    v = v.sort_values("id", ascending=False)
    ok = v[v.estado == "Completada"]
    tarjetas([("Pedidos", f"{len(ok):,}", f"{len(v) - len(ok)} anulado(s)", C_HIELO, ""),
              ("Ingresos", bs(ok.total.sum()), "completadas", C_MATCHA, ""),
              ("Utilidad bruta", bs(ok.ganancia.sum()), "ingresos − costo", C_CARAMELO, "")])
    st.dataframe(v[["id", "fecha", "hora", "cliente", "modalidad", "pago", "total", "costo", "ganancia", "estado"]]
                 .rename(columns={"id": "Pedido", "fecha": "Fecha", "hora": "Hora", "cliente": "Cliente",
                                  "modalidad": "Modalidad", "pago": "Pago", "total": "Total", "costo": "Costo",
                                  "ganancia": "Utilidad", "estado": "Estado"}),
                 hide_index=True, width="stretch",
                 column_config={k: st.column_config.NumberColumn(format="Bs. %.2f") for k in ["Total", "Costo", "Utilidad"]})

    if v.empty:
        return
    st.markdown("#### Detalle de un pedido")
    ids = v.id.tolist()
    sel = st.selectbox("Pedido", ids, format_func=lambda i: f"#{i} · {v[v.id == i].iloc[0].fecha} · "
                       f"{v[v.id == i].iloc[0].cliente} · {bs(v[v.id == i].iloc[0].total)}")
    fila = v[v.id == sel].iloc[0]
    dets = db.leer(eng, T_DET)
    dets = dets[dets.venta_id == sel]
    a, b = st.columns([1, 1], gap="large")
    with a:
        txt = ticket_texto(fila.to_dict(), dets.to_dict("records"))
        st.markdown(f'<div class="ticket">{txt}</div>', unsafe_allow_html=True)
        st.download_button("Descargar ticket", txt, file_name=f"ticket_{sel}.txt", key="dl_ticket_hist")
    with b:
        if fila.estado == "Anulada":
            st.warning(f"Anulada el {fila.anulada_en}. Motivo: {fila.motivo_anulacion}")
        else:
            with st.form("form_anular"):
                st.markdown("**Anular este pedido**")
                st.caption("El stock de los productos vuelve al inventario y el pedido deja de sumar en los reportes.")
                mot = st.text_input("Motivo (obligatorio)")
                conf = st.checkbox("Confirmo que quiero anular este pedido")
                if st.form_submit_button("Anular pedido"):
                    if not conf:
                        st.warning("Marca la casilla de confirmación.")
                    else:
                        try:
                            db.anular_venta(eng, int(sel), mot)
                            st.session_state.msg = ("ok", f"Pedido #{sel} anulado y stock devuelto.")
                            st.rerun()
                        except NegocioError as e:
                            st.error(str(e))


# =====================================================================
# GASTOS
# =====================================================================
def pagina_gastos():
    encabezado("Gastos", "Alquiler, insumos, sueldos… para que la utilidad neta sea real.")
    if not ONLINE:
        aviso_sin_conexion()
        return
    mostrar_mensaje()
    gas = db.leer(eng, T_GAS)
    with st.form("form_gasto", clear_on_submit=True):
        c1, c2, c3, c4 = st.columns([1, 2, 1.3, 1])
        fecha = c1.date_input("Fecha", value=ahora().date(), format="DD/MM/YYYY")
        concepto = c2.text_input("Concepto", placeholder="Compra de leche, alquiler de diciembre…")
        categoria = c3.selectbox("Categoría", CATEGORIAS_GASTO)
        monto = c4.number_input("Monto (Bs.)", min_value=0.0, step=5.0)
        if st.form_submit_button("Registrar gasto", type="primary"):
            try:
                db.registrar_gasto(eng, fecha, concepto, categoria, monto)
                st.session_state.msg = ("ok", "Gasto registrado.")
                st.rerun()
            except NegocioError as e:
                st.error(str(e))
    if gas.empty:
        st.info("Aún no registraste gastos.")
        return
    gas["mes"] = gas.fecha.str[:7]
    mes_act = ahora().strftime("%Y-%m")
    tarjetas([("Gastos de este mes", bs(gas[gas.mes == mes_act].monto.sum()), mes_act, C_FRUTILLA, ""),
              ("Gastos acumulados", bs(gas.monto.sum()), f"{len(gas)} registros", C_CARAMELO, "")])
    c1, c2 = st.columns(2)
    por_cat = gas.groupby("categoria").monto.sum()
    f1 = go.Figure(go.Pie(labels=por_cat.index, values=por_cat.values, hole=.55,
                          marker=dict(colors=SECUENCIA, line=dict(color="#17110e", width=2)), textinfo="percent+label"))
    f1.update_layout(title="Gastos por categoría")
    with c1:
        grafico(f1, 320, False)
    por_mes = gas.groupby("mes").monto.sum()
    f2 = go.Figure(go.Bar(x=por_mes.index, y=por_mes.values, marker_color=C_FRUTILLA,
                          text=[f"{x:,.0f}" for x in por_mes.values], textposition="outside"))
    f2.update_layout(title="Gastos por mes (Bs.)")
    with c2:
        grafico(f2, 320, False)
    st.dataframe(gas.sort_values(["fecha", "id"], ascending=False)[["id", "fecha", "concepto", "categoria", "monto"]]
                 .rename(columns={"id": "N°", "fecha": "Fecha", "concepto": "Concepto", "categoria": "Categoría",
                                  "monto": "Monto"}), hide_index=True, width="stretch",
                 column_config={"Monto": st.column_config.NumberColumn(format="Bs. %.2f")})
    with st.expander("Eliminar un gasto registrado por error"):
        gid = st.selectbox("Gasto", gas.sort_values("id", ascending=False).id.tolist(),
                           format_func=lambda i: f"N° {i} · {gas[gas.id == i].iloc[0].fecha} · "
                           f"{gas[gas.id == i].iloc[0].concepto} · {bs(gas[gas.id == i].iloc[0].monto)}")
        if st.checkbox("Confirmo eliminar este gasto") and st.button("Eliminar gasto"):
            db.eliminar_gasto(eng, gid)
            st.session_state.msg = ("ok", "Gasto eliminado.")
            st.rerun()


# =====================================================================
# REPORTES EXCEL
# =====================================================================
def cargar_todo():
    return (db.leer(eng, T_VENTAS), db.leer(eng, T_DET), db.leer_productos(eng),
            db.leer(eng, T_MOV), db.leer(eng, T_GAS))


def pagina_reportes():
    encabezado("Reportes Excel", "Un libro con dashboards, gráficos, cuentas detalladas e inventario.")
    if not ONLINE:
        aviso_sin_conexion()
        return
    ventas = db.leer(eng, T_VENTAS)
    primera = datetime.strptime(ventas.fecha.min(), "%Y-%m-%d").date() if not ventas.empty else None
    d1, d2, _ = elegir_periodo("excel", primera=primera, defecto="30 días")
    if d1 > d2:
        st.error("La fecha inicial no puede ser posterior a la final.")
        return
    st.markdown("""
**Qué incluye el archivo**
- **Dashboard Ventas**: ingresos, costos, utilidad, gastos, margen, ticket promedio y 6 gráficos (líneas, barras, circular, anillo y columnas).
- **Cuentas**: un renglón por pedido, con utilidad acumulada. **Detalle**: un renglón por producto vendido.
- **Dashboard Inventario**: stock al inicio y cierre, entradas, ventas, mermas, cuánto bajó cada producto y %. Las fechas amarillas son editables.
- **Inventario**, **Kardex** y **Gastos** con todos los datos.
""")
    if st.button("Generar Excel", type="primary"):
        with st.spinner("Armando dashboards y gráficos…"):
            st.session_state.xlsx = generar_excel(*cargar_todo(), d1, d2, NEGOCIO)
            st.session_state.xlsx_nombre = f"{NEGOCIO.replace(' ', '_')}_{d1:%Y%m%d}_{d2:%Y%m%d}.xlsx"
    if "xlsx" in st.session_state:
        st.success("Listo. Descárgalo y ábrelo en Excel.")
        st.download_button("⬇ Descargar Excel", st.session_state.xlsx, file_name=st.session_state.xlsx_nombre,
                           mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                           type="primary")


# =====================================================================
# DATOS Y RESPALDO
# =====================================================================
def pagina_datos():
    encabezado("Datos y respaldo", "Dónde viven tus datos y cómo no perderlos.")
    mostrar_mensaje()
    if MODO == "nube":
        st.success("Tus datos están en una base de datos en la nube. Sobreviven a reinicios y a cortes de internet.")
    else:
        st.warning("Estás usando la base **local** (SQLite). Funciona sin internet en tu computadora. "
                   "Si publicas la app en Streamlit Cloud, esos archivos se borran al reiniciar: "
                   "configura `DATABASE_URL` (guía abajo).")
    if ONLINE:
        n = [db.leer(eng, t).shape[0] for t in (T_PROD, T_VENTAS, T_MOV, T_GAS)]
        tarjetas([("Productos", str(n[0]), "", C_MATCHA, ""), ("Ventas", str(n[1]), "", C_HIELO, ""),
                  ("Movimientos de stock", str(n[2]), "", C_CARAMELO, ""), ("Gastos", str(n[3]), "", C_FRUTILLA, "")])
    else:
        aviso_sin_conexion()

    st.markdown("#### Ventas en cola (sin enviar)")
    pend = db.leer_pendientes()
    if not pend:
        st.caption("No hay ventas pendientes. Todo está sincronizado.")
    else:
        st.dataframe(pd.DataFrame([{"Fecha": p["cab"]["fecha"], "Hora": p["cab"]["hora"], "Cliente": p["cab"]["cliente"],
                                    "Total": sum(i["cantidad"] * i["precio"] for i in p["items"]),
                                    "Problema": p.get("error") or "Esperando conexión"} for p in pend]),
                     hide_index=True, width="stretch")
        if ONLINE and st.button("Reintentar envío ahora"):
            ok, conf = db.sincronizar_pendientes(eng)
            st.session_state.msg = ("ok", f"{ok} enviada(s), {conf} con conflicto.")
            st.rerun()

    if ONLINE:
        st.markdown("#### Respaldo completo")
        st.caption("Descarga todo tu historial en Excel. Guarda una copia fuera de este equipo cada semana.")
        if st.button("Preparar respaldo"):
            ventas = db.leer(eng, T_VENTAS)
            primera = datetime.strptime(ventas.fecha.min(), "%Y-%m-%d").date() if not ventas.empty else ahora().date()
            st.session_state.respaldo = generar_excel(*cargar_todo(), primera, ahora().date(), NEGOCIO)
        if "respaldo" in st.session_state:
            st.download_button("⬇ Descargar respaldo", st.session_state.respaldo,
                               file_name=f"respaldo_{ahora():%Y%m%d_%H%M}.xlsx",
                               mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

        st.markdown("#### Traer datos del sistema anterior")
        st.caption("Sube tu `frappes_database.xlsx` (hojas Inventario y Ventas). Los pedidos ya importados no se duplican.")
        up = st.file_uploader("Archivo Excel", type=["xlsx"], label_visibility="collapsed")
        if up is not None and st.button("Importar"):
            try:
                r = db.importar_excel_antiguo(eng, up)
                st.session_state.msg = ("ok", f"Importado: {r['productos']} producto(s), {r['ventas']} venta(s); "
                                              f"{r['omitidas']} omitida(s).")
                st.rerun()
            except Exception as e:  # noqa: BLE001
                st.error(f"No se pudo leer el archivo: {e}")

    with st.expander("Guía: base de datos en la nube gratis (Supabase), 5 minutos"):
        st.markdown("""
1. Crea una cuenta en **supabase.com** y un proyecto nuevo. Guarda la contraseña de la base de datos.
2. En el proyecto: **Connect → Connection string → Session pooler**. Copia la URL (empieza con `postgresql://`).
3. En Streamlit Cloud: tu app → **Settings → Secrets** y pega:
   ```
   DATABASE_URL = "postgresql://usuario:CLAVE@host:5432/postgres"
   APP_PIN = "1234"
   ```
4. Reinicia la app. Las tablas se crean solas. Entra a esta página e importa tu Excel anterior.
""")
    with st.expander("¿Qué pasa si se corta el internet?"):
        st.markdown("""
- **Lo ya guardado no se pierde**: vive en la base de datos, no en el navegador.
- **Si el corte ocurre mientras vendes**: la venta queda guardada en este equipo y se envía sola al volver la conexión (sin duplicarse).
- **Si se corta el internet de la tienda y la app está en la nube**, la página puede no abrir. Para operar siempre, corre la app en la computadora de la tienda (`streamlit run frapes.py`, sin `DATABASE_URL`): usa SQLite local y no necesita internet.
""")


# =====================================================================
# ENRUTADOR
# =====================================================================
{
    "🛒 Vender": pagina_vender,
    "📊 Panel": pagina_panel,
    "📦 Inventario": pagina_inventario,
    "🧾 Ventas": pagina_ventas,
    "💸 Gastos": pagina_gastos,
    "📤 Reportes Excel": pagina_reportes,
    "🗄️ Datos y respaldo": pagina_datos,
}[pagina]()
