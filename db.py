# -*- coding: utf-8 -*-
"""
Capa de datos de Frappés POS.

- Con DATABASE_URL (PostgreSQL / Supabase / Neon) los datos viven en la nube
  y sobreviven a reinicios de Streamlit Cloud.
- Sin DATABASE_URL usa SQLite local (frappes.db, modo WAL), que funciona
  sin internet cuando la app corre en la computadora de la tienda.
- Cada venta es una transacción atómica: descuenta stock, guarda el detalle
  y registra el movimiento de kardex, o no hace nada.
- Si se corta la conexión, las ventas se guardan en una cola local
  (pendientes_ventas.json) y se sincronizan solas al volver el internet.
"""
import json
import uuid
from datetime import datetime
from pathlib import Path
from zoneinfo import ZoneInfo

import pandas as pd
from sqlalchemy import (
    Boolean, Column, Float, Integer, MetaData, String, Table, Text,
    create_engine, event, insert, select, text, update, delete, func,
)
from sqlalchemy.exc import OperationalError, InterfaceError

TZ = ZoneInfo("America/La_Paz")
BASE_DIR = Path(__file__).resolve().parent
PEND_FILE = BASE_DIR / "pendientes_ventas.json"
CACHE_FILE = BASE_DIR / "cache_productos.json"

CATEGORIAS = ["Frappés", "Extras", "Bebidas", "Postres", "Otros"]
TIPOS_MOV = ["Inicial", "Entrada", "Venta", "Anulación", "Merma", "Ajuste"]

INVENTARIO_INICIAL = {
    "Frappé Clásico Café": ("Frappés", 20.0, 7.0, 50, 10),
    "Frappé Oreo Deluxe": ("Frappés", 25.0, 9.0, 40, 10),
    "Frappé Caramel Macchiato": ("Frappés", 24.0, 8.5, 30, 8),
    "Frappé Matcha Premium": ("Frappés", 28.0, 10.0, 25, 8),
    "Bobas de Tapioca": ("Extras", 5.0, 1.5, 100, 20),
    "Bobas Explosivas Frutilla": ("Extras", 6.0, 2.0, 80, 20),
    "Chantilly Extra": ("Extras", 3.0, 1.0, 60, 15),
}


class NegocioError(Exception):
    """Error de reglas del negocio (stock insuficiente, venta ya anulada...)."""


def ahora():
    return datetime.now(TZ)


# ---------------------------------------------------------------- esquema
md = MetaData()

T_PROD = Table(
    "productos", md,
    Column("nombre", String(120), primary_key=True),
    Column("categoria", String(40), nullable=False, default="Frappés"),
    Column("precio", Float, nullable=False, default=0),
    Column("costo", Float, nullable=False, default=0),
    Column("stock", Integer, nullable=False, default=0),
    Column("stock_min", Integer, nullable=False, default=5),
    Column("activo", Boolean, nullable=False, default=True),
)

T_VENTAS = Table(
    "ventas", md,
    Column("id", Integer, primary_key=True, autoincrement=True),
    Column("uid", String(40), unique=True),
    Column("fecha", String(10), index=True),
    Column("hora", String(8)),
    Column("cliente", String(120)),
    Column("modalidad", String(40)),
    Column("pago", String(40)),
    Column("notas", Text),
    Column("total", Float, nullable=False, default=0),
    Column("costo", Float, nullable=False, default=0),
    Column("ganancia", Float, nullable=False, default=0),
    Column("estado", String(20), nullable=False, default="Completada"),
    Column("motivo_anulacion", Text),
    Column("anulada_en", String(20)),
)

T_DET = Table(
    "venta_detalle", md,
    Column("id", Integer, primary_key=True, autoincrement=True),
    Column("venta_id", Integer, index=True, nullable=False),
    Column("producto", String(120), nullable=False),
    Column("categoria", String(40)),
    Column("cantidad", Integer, nullable=False),
    Column("precio", Float, nullable=False),
    Column("costo", Float, nullable=False),
    Column("subtotal", Float, nullable=False),
    Column("costo_total", Float, nullable=False),
    Column("ganancia", Float, nullable=False),
)

T_MOV = Table(
    "movimientos", md,
    Column("id", Integer, primary_key=True, autoincrement=True),
    Column("fecha", String(10), index=True),
    Column("hora", String(8)),
    Column("producto", String(120), index=True),
    Column("tipo", String(20)),
    Column("cantidad", Integer, nullable=False),          # con signo
    Column("stock_resultante", Integer),
    Column("motivo", Text),
    Column("referencia", String(40)),
)

T_GAS = Table(
    "gastos", md,
    Column("id", Integer, primary_key=True, autoincrement=True),
    Column("fecha", String(10), index=True),
    Column("concepto", String(160), nullable=False),
    Column("categoria", String(40)),
    Column("monto", Float, nullable=False),
    Column("notas", Text),
)

CATEGORIAS_GASTO = [
    "Insumos", "Alquiler", "Servicios básicos", "Sueldos",
    "Marketing", "Mantenimiento", "Impuestos", "Otros",
]


# ---------------------------------------------------------------- motor
def normalizar_url(url: str) -> str:
    url = url.strip()
    if url.startswith("postgres://"):
        return "postgresql+psycopg2://" + url[len("postgres://"):]
    if url.startswith("postgresql://"):
        return "postgresql+psycopg2://" + url[len("postgresql://"):]
    return url


def crear_motor(url: str | None = None, ruta_sqlite: Path | None = None):
    """Devuelve (engine, modo) donde modo es 'nube' o 'local'."""
    if url:
        eng = create_engine(
            normalizar_url(url),
            pool_pre_ping=True,
            pool_recycle=280,
            connect_args={"connect_timeout": 8},
        )
        return eng, "nube"

    ruta = ruta_sqlite or (BASE_DIR / "frappes.db")
    eng = create_engine(
        f"sqlite:///{ruta}",
        connect_args={"check_same_thread": False, "timeout": 20},
    )

    @event.listens_for(eng, "connect")
    def _pragmas(dbapi_con, _):
        cur = dbapi_con.cursor()
        cur.execute("PRAGMA journal_mode=WAL")     # no se corrompe si se corta la luz
        cur.execute("PRAGMA synchronous=FULL")
        cur.close()

    return eng, "local"


ERRORES_CONEXION = (OperationalError, InterfaceError, TimeoutError, OSError)


def hay_conexion(eng) -> bool:
    try:
        with eng.connect() as c:
            c.execute(text("SELECT 1"))
        return True
    except Exception:
        return False


def crear_esquema(eng):
    md.create_all(eng)


def sembrar_si_vacio(eng):
    with eng.begin() as c:
        n = c.execute(select(func.count()).select_from(T_PROD)).scalar()
        if n:
            return
        f = ahora()
        for nombre, (cat, precio, costo, stock, minimo) in INVENTARIO_INICIAL.items():
            c.execute(insert(T_PROD).values(
                nombre=nombre, categoria=cat, precio=precio, costo=costo,
                stock=stock, stock_min=minimo, activo=True))
            _mov(c, nombre, "Inicial", stock, "Stock inicial", "", f)


# ---------------------------------------------------------------- lectura
def leer(eng, tabla) -> pd.DataFrame:
    with eng.connect() as c:
        return pd.read_sql(select(tabla), c)


def leer_productos(eng, solo_activos=False) -> pd.DataFrame:
    q = select(T_PROD).order_by(T_PROD.c.categoria, T_PROD.c.nombre)
    if solo_activos:
        q = q.where(T_PROD.c.activo.is_(True))
    with eng.connect() as c:
        df = pd.read_sql(q, c)
    try:
        CACHE_FILE.write_text(df.to_json(orient="records", force_ascii=False))
    except OSError:
        pass
    return df


def productos_en_cache() -> pd.DataFrame:
    try:
        return pd.DataFrame(json.loads(CACHE_FILE.read_text()))
    except Exception:
        return pd.DataFrame(columns=[c.name for c in T_PROD.columns])


# ---------------------------------------------------------------- movimientos
def _mov(c, producto, tipo, delta, motivo, ref, f=None):
    f = f or ahora()
    stock = c.execute(
        select(T_PROD.c.stock).where(T_PROD.c.nombre == producto)
    ).scalar()
    c.execute(insert(T_MOV).values(
        fecha=f.strftime("%Y-%m-%d"), hora=f.strftime("%H:%M:%S"),
        producto=producto, tipo=tipo, cantidad=int(delta),
        stock_resultante=stock, motivo=motivo, referencia=str(ref)))


# ---------------------------------------------------------------- ventas
def registrar_venta(eng, cab: dict, items: list[dict], uid: str | None = None) -> int:
    """
    cab:   fecha, hora, cliente, modalidad, pago, notas
    items: producto, categoria, cantidad, precio, costo
    Atómica e idempotente (si el uid ya existe, devuelve esa venta).
    """
    if not items:
        raise NegocioError("El carrito está vacío.")
    uid = uid or uuid.uuid4().hex

    det = []
    for it in items:
        q = int(it["cantidad"])
        sub = round(q * float(it["precio"]), 2)
        ct = round(q * float(it["costo"]), 2)
        det.append(dict(
            producto=it["producto"], categoria=it.get("categoria", ""),
            cantidad=q, precio=float(it["precio"]), costo=float(it["costo"]),
            subtotal=sub, costo_total=ct, ganancia=round(sub - ct, 2)))
    total = round(sum(d["subtotal"] for d in det), 2)
    costo = round(sum(d["costo_total"] for d in det), 2)

    with eng.begin() as c:
        previa = c.execute(
            select(T_VENTAS.c.id).where(T_VENTAS.c.uid == uid)).scalar()
        if previa:
            return int(previa)

        res = c.execute(insert(T_VENTAS).values(
            uid=uid, fecha=cab["fecha"], hora=cab["hora"],
            cliente=cab.get("cliente") or "Mostrador",
            modalidad=cab.get("modalidad", ""), pago=cab.get("pago", ""),
            notas=cab.get("notas", ""), total=total, costo=costo,
            ganancia=round(total - costo, 2), estado="Completada"))
        vid = int(res.inserted_primary_key[0])

        f = datetime.strptime(f"{cab['fecha']} {cab['hora']}", "%Y-%m-%d %H:%M:%S")
        for d in det:
            r = c.execute(
                update(T_PROD)
                .where(T_PROD.c.nombre == d["producto"],
                       T_PROD.c.stock >= d["cantidad"])
                .values(stock=T_PROD.c.stock - d["cantidad"]))
            if r.rowcount != 1:
                raise NegocioError(f"Stock insuficiente de «{d['producto']}».")
            c.execute(insert(T_DET).values(venta_id=vid, **d))
            _mov(c, d["producto"], "Venta", -d["cantidad"],
                 f"Venta #{vid}", f"V{vid}", f)
    return vid


def anular_venta(eng, venta_id: int, motivo: str):
    if not motivo.strip():
        raise NegocioError("Escribe el motivo de la anulación.")
    with eng.begin() as c:
        v = c.execute(select(T_VENTAS).where(T_VENTAS.c.id == venta_id)).mappings().first()
        if not v:
            raise NegocioError("La venta no existe.")
        if v["estado"] != "Completada":
            raise NegocioError("Esa venta ya estaba anulada.")
        for d in c.execute(select(T_DET).where(T_DET.c.venta_id == venta_id)).mappings():
            c.execute(update(T_PROD).where(T_PROD.c.nombre == d["producto"])
                      .values(stock=T_PROD.c.stock + d["cantidad"]))
            _mov(c, d["producto"], "Anulación", d["cantidad"],
                 f"Anulación venta #{venta_id}: {motivo.strip()}", f"V{venta_id}")
        c.execute(update(T_VENTAS).where(T_VENTAS.c.id == venta_id).values(
            estado="Anulada", motivo_anulacion=motivo.strip(),
            anulada_en=ahora().strftime("%Y-%m-%d %H:%M:%S")))


# ---------------------------------------------------------------- inventario
def mover_stock(eng, producto: str, tipo: str, valor: int, motivo: str = ""):
    """
    tipo 'Entrada' -> suma `valor`
    tipo 'Merma'   -> resta `valor`
    tipo 'Ajuste'  -> deja el stock exactamente en `valor` (conteo físico)
    """
    valor = int(valor)
    with eng.begin() as c:
        actual = c.execute(select(T_PROD.c.stock)
                           .where(T_PROD.c.nombre == producto)).scalar()
        if actual is None:
            raise NegocioError("El producto no existe.")
        if tipo == "Entrada":
            delta = valor
        elif tipo == "Merma":
            delta = -valor
        elif tipo == "Ajuste":
            delta = valor - actual
        else:
            raise NegocioError("Tipo de movimiento no válido.")
        if actual + delta < 0:
            raise NegocioError(f"No hay stock suficiente (disponible: {actual}).")
        if delta == 0:
            raise NegocioError("El movimiento no cambia el stock.")
        c.execute(update(T_PROD).where(T_PROD.c.nombre == producto)
                  .values(stock=T_PROD.c.stock + delta))
        _mov(c, producto, tipo, delta, motivo or tipo, "")


def crear_producto(eng, nombre, categoria, precio, costo, stock, stock_min):
    nombre = nombre.strip()
    if not nombre:
        raise NegocioError("Escribe el nombre del producto.")
    with eng.begin() as c:
        if c.execute(select(T_PROD.c.nombre).where(T_PROD.c.nombre == nombre)).first():
            raise NegocioError("Ya existe un producto con ese nombre.")
        c.execute(insert(T_PROD).values(
            nombre=nombre, categoria=categoria, precio=float(precio),
            costo=float(costo), stock=int(stock), stock_min=int(stock_min),
            activo=True))
        if int(stock) > 0:
            _mov(c, nombre, "Inicial", int(stock), "Stock inicial", "")


def editar_producto(eng, nombre, categoria, precio, costo, stock_min, activo):
    with eng.begin() as c:
        c.execute(update(T_PROD).where(T_PROD.c.nombre == nombre).values(
            categoria=categoria, precio=float(precio), costo=float(costo),
            stock_min=int(stock_min), activo=bool(activo)))


# ---------------------------------------------------------------- gastos
def registrar_gasto(eng, fecha, concepto, categoria, monto, notas=""):
    if not concepto.strip():
        raise NegocioError("Escribe el concepto del gasto.")
    if float(monto) <= 0:
        raise NegocioError("El monto debe ser mayor a cero.")
    with eng.begin() as c:
        c.execute(insert(T_GAS).values(
            fecha=str(fecha), concepto=concepto.strip(), categoria=categoria,
            monto=float(monto), notas=notas))


def eliminar_gasto(eng, gasto_id: int):
    with eng.begin() as c:
        c.execute(delete(T_GAS).where(T_GAS.c.id == int(gasto_id)))


# ---------------------------------------------------------------- cola sin conexión
def leer_pendientes() -> list[dict]:
    try:
        return json.loads(PEND_FILE.read_text())
    except Exception:
        return []


def guardar_pendientes(lista: list[dict]):
    tmp = PEND_FILE.with_suffix(".tmp")
    tmp.write_text(json.dumps(lista, ensure_ascii=False, indent=1))
    tmp.replace(PEND_FILE)


def encolar_venta(cab, items, uid):
    lista = leer_pendientes()
    if not any(p["uid"] == uid for p in lista):
        lista.append(dict(uid=uid, cab=cab, items=items, error=""))
        guardar_pendientes(lista)


def sincronizar_pendientes(eng) -> tuple[int, int]:
    """Devuelve (sincronizadas, con_conflicto). Se detiene si no hay conexión."""
    lista = leer_pendientes()
    if not lista:
        return 0, 0
    ok, resto = 0, []
    sin_red = False
    for p in lista:
        if sin_red:
            resto.append(p)
            continue
        try:
            registrar_venta(eng, p["cab"], p["items"], p["uid"])
            ok += 1
        except NegocioError as e:
            p["error"] = str(e)
            resto.append(p)
        except ERRORES_CONEXION:
            sin_red = True
            resto.append(p)
    guardar_pendientes(resto)
    return ok, sum(1 for p in resto if p.get("error"))


# ---------------------------------------------------------------- reducción de stock
def calcular_reduccion(prod: pd.DataFrame, mov: pd.DataFrame, d1: str, d2: str) -> pd.DataFrame:
    """Stock al inicio y cierre del periodo, entradas, ventas, mermas y % de reducción."""
    filas = []
    for _, p in prod.iterrows():
        m = mov[mov.producto == p.nombre] if not mov.empty else mov
        if m.empty:
            posterior = periodo = m
        else:
            posterior = m[m.fecha >= d1]
            periodo = m[(m.fecha >= d1) & (m.fecha <= d2)]
        stock_ini = int(p.stock - (posterior.cantidad.sum() if len(posterior) else 0))
        entradas = int(periodo[periodo.tipo.isin(["Entrada", "Inicial"])].cantidad.sum()) if len(periodo) else 0
        ventas = int(-periodo[periodo.tipo.isin(["Venta", "Anulación"])].cantidad.sum()) if len(periodo) else 0
        mermas = int(-periodo[periodo.tipo.isin(["Merma", "Ajuste"])].cantidad.sum()) if len(periodo) else 0
        base = stock_ini + entradas
        reduccion = ventas + mermas
        if p.stock <= 0:
            estado = "Agotado"
        elif p.stock <= p.stock_min:
            estado = "Stock bajo"
        else:
            estado = "OK"
        filas.append(dict(
            producto=p.nombre, categoria=p.categoria, stock_inicio=stock_ini,
            entradas=entradas, ventas=ventas, mermas=mermas,
            stock_cierre=stock_ini + entradas - ventas - mermas,
            reduccion=reduccion,
            pct_reduccion=(reduccion / base) if base > 0 else 0.0,
            stock_actual=int(p.stock), stock_min=int(p.stock_min),
            estado=estado, costo=float(p.costo), precio=float(p.precio),
            valor_costo=float(p.stock * p.costo)))
    return pd.DataFrame(filas)


# ---------------------------------------------------------------- migración desde tu Excel anterior
def importar_excel_antiguo(eng, archivo) -> dict:
    """Importa frappes_database.xlsx (hojas Inventario y Ventas) del sistema anterior."""
    xls = pd.ExcelFile(archivo)
    res = dict(productos=0, ventas=0, omitidas=0)

    with eng.begin() as c:
        if "Inventario" in xls.sheet_names:
            df = pd.read_excel(xls, "Inventario").fillna(0)
            for _, r in df.iterrows():
                nombre = str(r.get("Producto", "")).strip()
                if not nombre or nombre.lower() == "nan":
                    continue
                if c.execute(select(T_PROD.c.nombre).where(T_PROD.c.nombre == nombre)).first():
                    c.execute(update(T_PROD).where(T_PROD.c.nombre == nombre).values(
                        categoria=str(r.get("Categoria", "Frappés")),
                        precio=float(r.get("Precio", 0)), costo=float(r.get("Costo", 0)),
                        stock=int(float(r.get("Stock", 0)))))
                else:
                    stock = int(float(r.get("Stock", 0)))
                    c.execute(insert(T_PROD).values(
                        nombre=nombre, categoria=str(r.get("Categoria", "Frappés")),
                        precio=float(r.get("Precio", 0)), costo=float(r.get("Costo", 0)),
                        stock=stock, stock_min=5, activo=True))
                    if stock:
                        _mov(c, nombre, "Inicial", stock, "Importado del Excel anterior", "")
                res["productos"] += 1

        if "Ventas" in xls.sheet_names:
            df = pd.read_excel(xls, "Ventas")
            for _, r in df.iterrows():
                try:
                    uid = f"import-{int(r['ID'])}"
                    if c.execute(select(T_VENTAS.c.id).where(T_VENTAS.c.uid == uid)).first():
                        res["omitidas"] += 1
                        continue
                    raw = r.get("Detalles_JSON", "[]")
                    detalles = json.loads(raw if isinstance(raw, str) else "[]")
                    vid = c.execute(insert(T_VENTAS).values(
                        uid=uid, fecha=str(r["Fecha"])[:10], hora=str(r["Hora"]),
                        cliente=str(r["Cliente"]), modalidad=str(r["Modalidad"]),
                        pago=str(r["Metodo_Pago"]), notas=str(r.get("Notas", "")),
                        total=float(r["Total_Venta"]), costo=float(r["Costo_Total"]),
                        ganancia=float(r["Ganancia_Neta"]), estado=str(r["Estado"]),
                    )).inserted_primary_key[0]
                    for d in detalles:
                        c.execute(insert(T_DET).values(
                            venta_id=vid, producto=d["producto"],
                            categoria=d.get("categoria", ""), cantidad=int(d["cantidad"]),
                            precio=float(d["precio"]), costo=float(d["costo"]),
                            subtotal=float(d["subtotal"]),
                            costo_total=float(d["costo_total"]),
                            ganancia=float(d["ganancia_item"])))
                    res["ventas"] += 1
                except (ValueError, TypeError, KeyError, json.JSONDecodeError):
                    res["omitidas"] += 1
    return res
