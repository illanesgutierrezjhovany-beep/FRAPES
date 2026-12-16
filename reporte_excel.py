# -*- coding: utf-8 -*-
"""
Reporte Excel de Frappés POS.

Hojas:
  1. Dashboard Ventas      KPIs + 6 gráficos (líneas, barras, circular, anillo, columnas)
  2. Cuentas               un renglón por pedido, con utilidad acumulada
  3. Detalle               un renglón por producto vendido
  4. Dashboard Inventario  stock inicio/cierre, reducción, % de reducción (fechas editables)
  5. Inventario            existencias, estado y valor
  6. Kardex                todos los movimientos de stock
  7. Gastos                egresos del negocio

Los totales son fórmulas (SUMIFS/COUNTIFS) sobre las hojas de datos, así que si
corriges o agregas filas en Excel, los dashboards se recalculan.
"""
import io
from datetime import date, datetime, timedelta

import pandas as pd
import xlsxwriter
from xlsxwriter.utility import xl_rowcol_to_cell, xl_col_to_name

from db import calcular_reduccion

# paleta (café, matcha, caramelo, frutilla, hielo)
CAFE = "#3B2B22"
CAFE_CLARO = "#6B4E3D"
CREMA = "#FBF6EF"
MATCHA = "#7FA83A"
CARAMELO = "#C98A3B"
FRUTILLA = "#C2456B"
HIELO = "#3A9D91"
GRIS = "#8A7F76"
PALETA = [MATCHA, CARAMELO, FRUTILLA, HIELO, CAFE_CLARO, "#9B7EDE", "#E3B23C", "#5B8DEF"]

FMT_BS = '"Bs." #,##0.00;[Red]-"Bs." #,##0.00;"Bs." 0.00'
FMT_INT = "#,##0;[Red]-#,##0;0"
FMT_PCT = "0.0%"
DIAS = ["Lun", "Mar", "Mié", "Jue", "Vie", "Sáb", "Dom"]
RANGO = "Cuentas!$B:$B"


def _fecha(s):
    return datetime.strptime(str(s)[:10], "%Y-%m-%d")


def _periodos(desde: date, hasta: date):
    """Días si el rango es corto; meses si es largo."""
    filas = []
    if (hasta - desde).days <= 62:
        d = desde
        while d <= hasta:
            filas.append((datetime(d.year, d.month, d.day), datetime(d.year, d.month, d.day), "dd/mm"))
            d += timedelta(days=1)
    else:
        d = date(desde.year, desde.month, 1)
        while d <= hasta:
            nxt = date(d.year + (d.month == 12), (d.month % 12) + 1, 1)
            ini = max(d, desde)
            fin = min(nxt - timedelta(days=1), hasta)
            filas.append((datetime(ini.year, ini.month, ini.day),
                          datetime(fin.year, fin.month, fin.day), "mmm yy"))
            d = nxt
    return filas


def generar_excel(ventas, det, prod, mov, gas, desde: date, hasta: date,
                  negocio: str = "Frappés POS") -> bytes:
    d1, d2 = desde.strftime("%Y-%m-%d"), hasta.strftime("%Y-%m-%d")
    generado = datetime.now().strftime("%d/%m/%Y %H:%M")

    ventas = ventas.sort_values("id").reset_index(drop=True) if not ventas.empty else ventas
    det_v = det.merge(ventas[["id", "fecha", "estado"]], left_on="venta_id",
                      right_on="id", suffixes=("", "_v")) if not det.empty else det
    v_ok = ventas[(ventas.estado == "Completada") & (ventas.fecha >= d1) & (ventas.fecha <= d2)] \
        if not ventas.empty else ventas
    det_ok = det_v[(det_v.estado == "Completada") & (det_v.fecha >= d1) & (det_v.fecha <= d2)] \
        if not det_v.empty else det_v
    gas_p = gas[(gas.fecha >= d1) & (gas.fecha <= d2)] if not gas.empty else gas

    out = io.BytesIO()
    wb = xlsxwriter.Workbook(out, {"in_memory": True, "default_date_format": "dd/mm/yyyy"})
    wb.formats[0].set_font_name("Arial")
    wb.formats[0].set_font_size(10)
    wb.set_properties({"title": f"{negocio} - Reporte", "author": negocio,
                       "comments": "Generado por Frappés POS"})

    _cache = {}

    def F(**kw):
        key = tuple(sorted(kw.items()))
        if key not in _cache:
            base = {"font_name": "Arial", "font_size": 10, "valign": "vcenter"}
            base.update(kw)
            _cache[key] = wb.add_format(base)
        return _cache[key]

    f_head = F(bold=True, font_color="#FFFFFF", bg_color=CAFE, align="center",
               border=1, border_color=CAFE, text_wrap=True)
    f_txt = F(border=1, border_color="#E6DCCF")
    f_date = F(num_format="dd/mm/yyyy", border=1, border_color="#E6DCCF", align="center")
    f_int = F(num_format=FMT_INT, border=1, border_color="#E6DCCF")
    f_bs = F(num_format=FMT_BS, border=1, border_color="#E6DCCF")
    f_pct = F(num_format=FMT_PCT, border=1, border_color="#E6DCCF")
    f_center = F(border=1, border_color="#E6DCCF", align="center")
    f_title = F(bold=True, font_size=22, font_color=CAFE, bg_color=CREMA)
    f_sub = F(italic=True, font_color=GRIS, bg_color=CREMA)
    f_bg = F(bg_color=CREMA)
    f_sec = F(bold=True, font_size=12, font_color=CAFE)
    f_lbl = F(bold=True, font_color=CAFE_CLARO, bg_color=CREMA, align="right")
    f_in = F(num_format="dd/mm/yyyy", font_color="#0000FF", bg_color="#FFF8CC",
             border=1, border_color=CARAMELO, align="center", bold=True)
    f_note = F(italic=True, font_color=GRIS, font_size=9)

    def kpi(ws, row, col, label, formula, value, numfmt, color):
        fl = F(bold=True, font_color="#FFFFFF", bg_color=color, align="center",
               border=2, border_color=CREMA)
        fv = F(bold=True, font_size=20, font_color=CAFE, bg_color="#FFFFFF",
               align="center", num_format=numfmt, border=2, border_color=CREMA)
        ws.merge_range(row, col, row, col + 3, label, fl)
        ws.merge_range(row + 1, col, row + 1, col + 3, "", fv)
        ws.write_formula(row + 1, col, formula, fv, value)
        ws.set_row(row, 20)
        ws.set_row(row + 1, 38)
        return xl_rowcol_to_cell(row + 1, col, row_abs=True, col_abs=True)

    # ------------------------------------------------------------------
    # crear hojas en el orden en que se verán
    ws_dv = wb.add_worksheet("Dashboard Ventas")
    ws_cu = wb.add_worksheet("Cuentas")
    ws_de = wb.add_worksheet("Detalle")
    ws_di = wb.add_worksheet("Dashboard Inventario")
    ws_in = wb.add_worksheet("Inventario")
    ws_ka = wb.add_worksheet("Kardex")
    ws_ga = wb.add_worksheet("Gastos")
    for w, c in [(ws_dv, MATCHA), (ws_cu, CARAMELO), (ws_de, CARAMELO),
                 (ws_di, HIELO), (ws_in, HIELO), (ws_ka, HIELO), (ws_ga, FRUTILLA)]:
        w.set_tab_color(c)
        w.set_landscape()
        w.set_paper(9)
        w.fit_to_pages(1, 0)       # al imprimir o guardar en PDF, entra a lo ancho de la hoja

    # ================================================================== CUENTAS
    cols = ["ID", "Fecha", "Hora", "Hora (0-23)", "Cliente", "Modalidad", "Método de pago",
            "Total (Bs.)", "Costo (Bs.)", "Utilidad (Bs.)", "Estado",
            "Utilidad acumulada (Bs.)", "Día (1=Lun)", "Notas"]
    for j, h in enumerate(cols):
        ws_cu.write(0, j, h, f_head)
    ws_cu.set_row(0, 30)
    acumulado = 0.0
    for i, v in enumerate(ventas.itertuples(index=False) if not ventas.empty else [], start=1):
        r = i + 1
        ok = v.estado == "Completada"
        acumulado += (v.total - v.costo) if ok else 0
        fecha = _fecha(v.fecha)
        ws_cu.write_number(i, 0, v.id, f_center)
        ws_cu.write_datetime(i, 1, fecha, f_date)
        ws_cu.write(i, 2, v.hora, f_center)
        ws_cu.write_number(i, 3, int(str(v.hora)[:2] or 0), f_center)
        ws_cu.write(i, 4, v.cliente, f_txt)
        ws_cu.write(i, 5, v.modalidad, f_txt)
        ws_cu.write(i, 6, v.pago, f_txt)
        ws_cu.write_number(i, 7, v.total, f_bs)
        ws_cu.write_number(i, 8, v.costo, f_bs)
        ws_cu.write_formula(i, 9, f"=H{r}-I{r}", f_bs, v.total - v.costo)
        ws_cu.write(i, 10, v.estado, f_center)
        prev = f"L{r-1}+" if i > 1 else ""
        ws_cu.write_formula(i, 11, f'={prev}IF(K{r}="Completada",J{r},0)', f_bs, acumulado)
        ws_cu.write_formula(i, 12, f"=WEEKDAY(B{r},2)", f_center, fecha.isoweekday())
        ws_cu.write(i, 13, v.notas or "", f_txt)
    n_cu = len(ventas)
    for j, w in enumerate([8, 12, 10, 11, 22, 16, 20, 14, 14, 14, 13, 18, 11, 30]):
        ws_cu.set_column(j, j, w)
    ws_cu.freeze_panes(1, 0)
    ws_cu.autofilter(0, 0, max(n_cu, 1), len(cols) - 1)
    ws_cu.conditional_format(1, 0, max(n_cu, 1), len(cols) - 1, {
        "type": "formula", "criteria": '=$K2="Anulada"',
        "format": wb.add_format({"font_color": "#9A9A9A", "font_strikeout": True})})

    # ================================================================== DETALLE
    cols = ["ID Pedido", "Fecha", "Producto", "Categoría", "Cantidad", "Precio unit. (Bs.)",
            "Costo unit. (Bs.)", "Ingreso (Bs.)", "Costo (Bs.)", "Utilidad (Bs.)", "Estado"]
    for j, h in enumerate(cols):
        ws_de.write(0, j, h, f_head)
    ws_de.set_row(0, 30)
    n_de = 0
    if not det_v.empty:
        for i, d in enumerate(det_v.sort_values(["venta_id", "id"]).itertuples(index=False), start=1):
            r = i + 1
            n_de = i
            ws_de.write_number(i, 0, d.venta_id, f_center)
            ws_de.write_datetime(i, 1, _fecha(d.fecha), f_date)
            ws_de.write(i, 2, d.producto, f_txt)
            ws_de.write(i, 3, d.categoria, f_txt)
            ws_de.write_number(i, 4, d.cantidad, f_int)
            ws_de.write_number(i, 5, d.precio, f_bs)
            ws_de.write_number(i, 6, d.costo, f_bs)
            ws_de.write_formula(i, 7, f"=E{r}*F{r}", f_bs, d.cantidad * d.precio)
            ws_de.write_formula(i, 8, f"=E{r}*G{r}", f_bs, d.cantidad * d.costo)
            ws_de.write_formula(i, 9, f"=H{r}-I{r}", f_bs, d.cantidad * (d.precio - d.costo))
            ws_de.write(i, 10, d.estado, f_center)
    for j, w in enumerate([10, 12, 28, 14, 10, 16, 16, 14, 14, 14, 13]):
        ws_de.set_column(j, j, w)
    ws_de.freeze_panes(1, 0)
    ws_de.autofilter(0, 0, max(n_de, 1), len(cols) - 1)
    ws_de.conditional_format(1, 0, max(n_de, 1), len(cols) - 1, {
        "type": "formula", "criteria": '=$K2="Anulada"',
        "format": wb.add_format({"font_color": "#9A9A9A", "font_strikeout": True})})

    # ================================================================== INVENTARIO
    cols = ["Producto", "Categoría", "Precio (Bs.)", "Costo (Bs.)", "Stock", "Stock mínimo",
            "Estado", "Valor a costo (Bs.)", "Valor a precio (Bs.)", "Margen unit. (Bs.)", "Activo"]
    for j, h in enumerate(cols):
        ws_in.write(0, j, h, f_head)
    ws_in.set_row(0, 30)
    for i, p in enumerate(prod.itertuples(index=False), start=1):
        r = i + 1
        est = "Agotado" if p.stock <= 0 else ("Stock bajo" if p.stock <= p.stock_min else "OK")
        ws_in.write(i, 0, p.nombre, f_txt)
        ws_in.write(i, 1, p.categoria, f_txt)
        ws_in.write_number(i, 2, p.precio, f_bs)
        ws_in.write_number(i, 3, p.costo, f_bs)
        ws_in.write_number(i, 4, p.stock, f_int)
        ws_in.write_number(i, 5, p.stock_min, f_int)
        ws_in.write_formula(i, 6, f'=IF(E{r}=0,"Agotado",IF(E{r}<=F{r},"Stock bajo","OK"))', f_center, est)
        ws_in.write_formula(i, 7, f"=E{r}*D{r}", f_bs, p.stock * p.costo)
        ws_in.write_formula(i, 8, f"=E{r}*C{r}", f_bs, p.stock * p.precio)
        ws_in.write_formula(i, 9, f"=C{r}-D{r}", f_bs, p.precio - p.costo)
        ws_in.write(i, 10, "Sí" if p.activo else "No", f_center)
    n_in = len(prod)
    for j, w in enumerate([28, 14, 13, 13, 9, 13, 13, 18, 18, 16, 9]):
        ws_in.set_column(j, j, w)
    ws_in.freeze_panes(1, 1)
    ws_in.autofilter(0, 0, max(n_in, 1), len(cols) - 1)
    _estado_fmt(wb, ws_in, 1, 6, max(n_in, 1), 6)
    ws_in.conditional_format(1, 4, max(n_in, 1), 4, {"type": "data_bar", "bar_color": MATCHA,
                                                     "bar_solid": True})

    # ================================================================== KARDEX
    cols = ["Fecha", "Hora", "Producto", "Tipo", "Cantidad", "Stock resultante", "Motivo", "Referencia"]
    for j, h in enumerate(cols):
        ws_ka.write(0, j, h, f_head)
    ws_ka.set_row(0, 30)
    n_ka = 0
    if not mov.empty:
        for i, m in enumerate(mov.sort_values("id").itertuples(index=False), start=1):
            n_ka = i
            ws_ka.write_datetime(i, 0, _fecha(m.fecha), f_date)
            ws_ka.write(i, 1, m.hora, f_center)
            ws_ka.write(i, 2, m.producto, f_txt)
            ws_ka.write(i, 3, m.tipo, f_center)
            ws_ka.write_number(i, 4, m.cantidad, f_int)
            ws_ka.write_number(i, 5, m.stock_resultante or 0, f_int)
            ws_ka.write(i, 6, m.motivo or "", f_txt)
            ws_ka.write(i, 7, m.referencia or "", f_center)
    for j, w in enumerate([12, 10, 28, 12, 10, 16, 42, 12]):
        ws_ka.set_column(j, j, w)
    ws_ka.freeze_panes(1, 0)
    ws_ka.autofilter(0, 0, max(n_ka, 1), len(cols) - 1)

    # ================================================================== GASTOS
    cols = ["Fecha", "Concepto", "Categoría", "Monto (Bs.)", "Notas"]
    for j, h in enumerate(cols):
        ws_ga.write(0, j, h, f_head)
    ws_ga.set_row(0, 30)
    n_ga = 0
    if not gas.empty:
        for i, g in enumerate(gas.sort_values(["fecha", "id"]).itertuples(index=False), start=1):
            n_ga = i
            ws_ga.write_datetime(i, 0, _fecha(g.fecha), f_date)
            ws_ga.write(i, 1, g.concepto, f_txt)
            ws_ga.write(i, 2, g.categoria or "", f_txt)
            ws_ga.write_number(i, 3, g.monto, f_bs)
            ws_ga.write(i, 4, g.notas or "", f_txt)
    for j, w in enumerate([12, 34, 20, 16, 34]):
        ws_ga.set_column(j, j, w)
    ws_ga.freeze_panes(1, 0)
    ws_ga.autofilter(0, 0, max(n_ga, 1), len(cols) - 1)

    # ================================================================== DASHBOARD VENTAS
    ws = ws_dv
    ws.hide_gridlines(2)
    ws.set_column(0, 25, 11)
    for r in range(0, 140):
        ws.set_row(r, None, f_bg)
    ws.set_column(0, 25, 11, f_bg)
    ws.merge_range(0, 0, 0, 15, f"{negocio} · Panel de ventas", f_title)
    ws.set_row(0, 38)
    ws.merge_range(1, 0, 1, 15, f"Generado el {generado}. Cifras de pedidos Completados; "
                                f"los anulados no suman.", f_sub)
    ws.write(2, 1, "Desde", f_lbl)
    ws.write_datetime(2, 2, datetime(desde.year, desde.month, desde.day), F(
        num_format="dd/mm/yyyy", bold=True, align="center", bg_color="#FFFFFF",
        border=1, border_color=CARAMELO))
    ws.write(2, 4, "Hasta", f_lbl)
    ws.write_datetime(2, 5, datetime(hasta.year, hasta.month, hasta.day), F(
        num_format="dd/mm/yyyy", bold=True, align="center", bg_color="#FFFFFF",
        border=1, border_color=CARAMELO))
    DESDE, HASTA = "$C$3", "$F$3"
    crit = f'Cuentas!$K:$K,"Completada",Cuentas!$B:$B,">="&{DESDE},Cuentas!$B:$B,"<="&{HASTA}'

    ing = float(v_ok.total.sum()) if not v_ok.empty else 0.0
    cos = float(v_ok.costo.sum()) if not v_ok.empty else 0.0
    gas_t = float(gas_p.monto.sum()) if not gas_p.empty else 0.0
    ped = len(v_ok)
    bruta, neta = ing - cos, ing - cos - gas_t

    c_ing = kpi(ws, 4, 0, "Ingresos", f"=SUMIFS(Cuentas!$H:$H,{crit})", ing, FMT_BS, MATCHA)
    c_cos = kpi(ws, 4, 4, "Costo de lo vendido", f"=SUMIFS(Cuentas!$I:$I,{crit})", cos, FMT_BS, CARAMELO)
    c_bru = kpi(ws, 4, 8, "Utilidad bruta", f"={c_ing}-{c_cos}", bruta, FMT_BS, HIELO)
    c_gas = kpi(ws, 4, 12, "Gastos del período",
                f'=SUMIFS(Gastos!$D:$D,Gastos!$A:$A,">="&{DESDE},Gastos!$A:$A,"<="&{HASTA})',
                gas_t, FMT_BS, FRUTILLA)
    c_net = kpi(ws, 7, 0, "Utilidad neta", f"={c_bru}-{c_gas}", neta, FMT_BS, CAFE)
    kpi(ws, 7, 4, "Margen neto", f"=IF({c_ing}=0,0,{c_net}/{c_ing})",
        (neta / ing) if ing else 0, FMT_PCT, CAFE_CLARO)
    c_ped = kpi(ws, 7, 8, "Pedidos", f'=COUNTIFS({crit})', ped, FMT_INT, HIELO)
    kpi(ws, 7, 12, "Ticket promedio", f"=IF({c_ped}=0,0,{c_ing}/{c_ped})",
        (ing / ped) if ped else 0, FMT_BS, MATCHA)

    # ---- tablas de datos (alimentan los gráficos)
    T0 = 61
    ws.write(T0 - 2, 0, "Datos del panel (alimentan los gráficos; se recalculan solos)", f_sec)

    # 1) por período
    periodos = _periodos(desde, hasta)
    for j, h in enumerate(["Inicio", "Fin", "Ingresos (Bs.)", "Utilidad (Bs.)", "Pedidos"]):
        ws.write(T0, j, h, f_head)
    per_vals = []
    for i, (ini, fin, nf) in enumerate(periodos, start=1):
        r = T0 + i
        rr = r + 1
        sel = v_ok[(v_ok.fecha >= ini.strftime("%Y-%m-%d")) & (v_ok.fecha <= fin.strftime("%Y-%m-%d"))] \
            if not v_ok.empty else v_ok
        vi = float(sel.total.sum()) if len(sel) else 0.0
        vu = float(sel.ganancia.sum()) if len(sel) else 0.0
        cond = f'Cuentas!$K:$K,"Completada",Cuentas!$B:$B,">="&$A{rr},Cuentas!$B:$B,"<="&$B{rr}'
        ws.write_datetime(r, 0, ini, F(num_format=nf, border=1, border_color="#E6DCCF", align="center"))
        ws.write_datetime(r, 1, fin, F(num_format=nf, border=1, border_color="#E6DCCF", align="center"))
        ws.write_formula(r, 2, f"=SUMIFS(Cuentas!$H:$H,{cond})", f_bs, vi)
        ws.write_formula(r, 3, f"=SUMIFS(Cuentas!$J:$J,{cond})", f_bs, vu)
        ws.write_formula(r, 4, f"=COUNTIFS({cond})", f_int, len(sel))
        per_vals.append(nf)
    n_per = len(periodos)
    nf_x = per_vals[0] if per_vals else "dd/mm"

    # 2) por producto
    for j, h in enumerate(["Producto", "Categoría", "Unidades", "Ingresos (Bs.)",
                           "Costos (Bs.)", "Utilidad (Bs.)", "Margen"]):
        ws.write(T0, 6 + j, h, f_head)
    cat_de = prod.set_index("nombre").categoria.to_dict() if not prod.empty else {}
    agg = {}
    if not det_ok.empty:
        g = det_ok.groupby("producto").agg(u=("cantidad", "sum"), i=("subtotal", "sum"),
                                           c=("costo_total", "sum"))
        agg = g.to_dict("index")
    nombres = sorted(set(list(cat_de.keys()) + list(agg.keys())),
                     key=lambda n: -agg.get(n, {"i": 0})["i"])
    critd = f'Detalle!$K:$K,"Completada",Detalle!$B:$B,">="&{DESDE},Detalle!$B:$B,"<="&{HASTA}'
    for i, n in enumerate(nombres, start=1):
        r = T0 + i
        rr = r + 1
        a = agg.get(n, {"u": 0, "i": 0.0, "c": 0.0})
        ws.write(r, 6, n, f_txt)
        ws.write(r, 7, cat_de.get(n, ""), f_txt)
        ws.write_formula(r, 8, f"=SUMIFS(Detalle!$E:$E,Detalle!$C:$C,$G{rr},{critd})", f_int, a["u"])
        ws.write_formula(r, 9, f"=SUMIFS(Detalle!$H:$H,Detalle!$C:$C,$G{rr},{critd})", f_bs, a["i"])
        ws.write_formula(r, 10, f"=SUMIFS(Detalle!$I:$I,Detalle!$C:$C,$G{rr},{critd})", f_bs, a["c"])
        ws.write_formula(r, 11, f"=J{rr}-K{rr}", f_bs, a["i"] - a["c"])
        ws.write_formula(r, 12, f"=IF(J{rr}=0,0,L{rr}/J{rr})", f_pct,
                         (a["i"] - a["c"]) / a["i"] if a["i"] else 0)
    n_prd = len(nombres)

    # 3) por método de pago
    metodos = sorted(set(["Efectivo", "QR / Transferencia", "Tarjeta"]) |
                     set(v_ok.pago.dropna().unique() if not v_ok.empty else []))
    P0 = T0
    for j, h in enumerate(["Método de pago", "Ingresos (Bs.)", "Pedidos"]):
        ws.write(P0, 14 + j, h, f_head)
    for i, m in enumerate(metodos, start=1):
        r = P0 + i
        rr = r + 1
        sel = v_ok[v_ok.pago == m] if not v_ok.empty else v_ok
        ws.write(r, 14, m, f_txt)
        ws.write_formula(r, 15, f"=SUMIFS(Cuentas!$H:$H,Cuentas!$G:$G,$O{rr},{crit})", f_bs,
                         float(sel.total.sum()) if len(sel) else 0.0)
        ws.write_formula(r, 16, f"=COUNTIFS(Cuentas!$G:$G,$O{rr},{crit})", f_int, len(sel))

    # 4) por categoría
    C0 = P0 + len(metodos) + 3
    for j, h in enumerate(["Categoría", "Ingresos (Bs.)", "Unidades"]):
        ws.write(C0, 14 + j, h, f_head)
    cats = sorted(set(cat_de.values()))
    for i, c in enumerate(cats, start=1):
        r = C0 + i
        rr = r + 1
        sel = det_ok[det_ok.categoria == c] if not det_ok.empty else det_ok
        ws.write(r, 14, c, f_txt)
        ws.write_formula(r, 15, f"=SUMIFS(Detalle!$H:$H,Detalle!$D:$D,$O{rr},{critd})", f_bs,
                         float(sel.subtotal.sum()) if len(sel) else 0.0)
        ws.write_formula(r, 16, f"=SUMIFS(Detalle!$E:$E,Detalle!$D:$D,$O{rr},{critd})", f_int,
                         int(sel.cantidad.sum()) if len(sel) else 0)

    # 5) por día de la semana
    W0 = C0 + len(cats) + 3
    for j, h in enumerate(["Día", "Nº", "Pedidos"]):
        ws.write(W0, 14 + j, h, f_head)
    wk = v_ok.assign(d=pd.to_datetime(v_ok.fecha).dt.dayofweek + 1) if not v_ok.empty else v_ok
    for k in range(7):
        r = W0 + 1 + k
        rr = r + 1
        ws.write(r, 14, DIAS[k], f_txt)
        ws.write_number(r, 15, k + 1, f_center)
        ws.write_formula(r, 16, f"=COUNTIFS(Cuentas!$M:$M,$P{rr},{crit})", f_int,
                         int((wk.d == k + 1).sum()) if not v_ok.empty else 0)

    # 6) por hora
    for j, h in enumerate(["Hora", "Pedidos"]):
        ws.write(T0, 19 + j, h, f_head)
    hh = v_ok.assign(h=v_ok.hora.str[:2].astype(int)) if not v_ok.empty else v_ok
    for k in range(24):
        r = T0 + 1 + k
        rr = r + 1
        ws.write_number(r, 19, k, F(num_format='00"h"', border=1, border_color="#E6DCCF", align="center"))
        ws.write_formula(r, 20, f"=COUNTIFS(Cuentas!$D:$D,$T{rr},{crit})", f_int,
                         int((hh.h == k).sum()) if not v_ok.empty else 0)

    ws.set_column(6, 6, 26)
    ws.set_column(14, 14, 20)

    # ---- gráficos
    def ref(c1, r1, c2, r2):
        return ["Dashboard Ventas", r1, c1, r2, c2]

    def estilo(ch, titulo, w=640, h=300, legend="bottom"):
        ch.set_title({"name": titulo, "name_font": {"name": "Arial", "size": 12, "color": CAFE}})
        ch.set_size({"width": w, "height": h})
        ch.set_chartarea({"border": {"color": "#E6DCCF"}, "fill": {"color": "#FFFFFF"}})
        ch.set_plotarea({"fill": {"color": "#FFFFFF"}})
        if legend:
            ch.set_legend({"position": legend, "font": {"name": "Arial", "size": 9}})
        else:
            ch.set_legend({"none": True})

    ws.write(9, 0, "Gráficos", f_sec)
    if ped == 0:
        ws.merge_range(11, 0, 14, 15, "No hay pedidos Completados en este período todavía.",
                       F(italic=True, font_color=GRIS, bg_color="#FFFFFF", align="center",
                         border=1, border_color="#E6DCCF"))
    else:
        r1, r2 = T0 + 1, T0 + n_per
        # a) líneas ingresos vs utilidad
        ch = wb.add_chart({"type": "line"})
        ch.add_series({"name": "Ingresos", "categories": ref(0, r1, 0, r2), "values": ref(2, r1, 2, r2),
                       "line": {"color": MATCHA, "width": 2.5}, "marker": {"type": "circle", "size": 5,
                       "fill": {"color": MATCHA}, "border": {"color": MATCHA}}})
        ch.add_series({"name": "Utilidad", "categories": ref(0, r1, 0, r2), "values": ref(3, r1, 3, r2),
                       "line": {"color": CARAMELO, "width": 2.5}, "marker": {"type": "diamond", "size": 6,
                       "fill": {"color": CARAMELO}, "border": {"color": CARAMELO}}})
        estilo(ch, "Ingresos y utilidad por " + ("día" if nf_x == "dd/mm" else "mes"))
        ch.set_x_axis({"num_format": nf_x, "num_font": {"name": "Arial", "size": 9, "rotation": -45}})
        ch.set_y_axis({"num_format": '#,##0', "major_gridlines": {"visible": True, "line": {"color": "#EEE5D8"}}})
        ws.insert_chart(10, 0, ch)

        # b) barras horizontales por producto (ingresos)
        p1, p2 = T0 + 1, T0 + n_prd
        ch = wb.add_chart({"type": "bar"})
        ch.add_series({"name": "Ingresos", "categories": ref(6, p1, 6, p2), "values": ref(9, p1, 9, p2),
                       "fill": {"color": MATCHA}, "gap": 60,
                       "data_labels": {"value": True, "num_format": '#,##0', "font": {"size": 9}}})
        estilo(ch, "Ingresos por producto (Bs.)", legend=None)
        ch.set_y_axis({"reverse": True})
        ch.set_x_axis({"num_format": '#,##0', "major_gridlines": {"visible": True, "line": {"color": "#EEE5D8"}}})
        ws.insert_chart(10, 8, ch)

        # c) circular por método de pago
        ch = wb.add_chart({"type": "pie"})
        ch.add_series({"name": "Métodos de pago", "categories": ref(14, P0 + 1, 14, P0 + len(metodos)),
                       "values": ref(15, P0 + 1, 15, P0 + len(metodos)),
                       "points": [{"fill": {"color": PALETA[i % len(PALETA)]}} for i in range(len(metodos))],
                       "data_labels": {"percentage": True, "category": True, "separator": "\n",
                                       "position": "outside_end", "leader_lines": True,
                                       "font": {"size": 9}}})
        estilo(ch, "Cómo pagan tus clientes", legend=None)
        ws.insert_chart(26, 0, ch)

        # d) anillo por categoría
        ch = wb.add_chart({"type": "doughnut"})
        ch.add_series({"name": "Categorías", "categories": ref(14, C0 + 1, 14, C0 + len(cats)),
                       "values": ref(15, C0 + 1, 15, C0 + len(cats)),
                       "points": [{"fill": {"color": PALETA[(i + 1) % len(PALETA)]}} for i in range(len(cats))],
                       "data_labels": {"percentage": True, "font": {"size": 9, "color": "#FFFFFF", "bold": True}}})
        estilo(ch, "Ventas por categoría")
        ch.set_hole_size(55)
        ws.insert_chart(26, 8, ch)

        # e) columnas por hora
        ch = wb.add_chart({"type": "column"})
        ch.add_series({"name": "Pedidos", "categories": ref(19, T0 + 1, 19, T0 + 24),
                       "values": ref(20, T0 + 1, 20, T0 + 24), "fill": {"color": HIELO}, "gap": 40})
        estilo(ch, "¿A qué hora se vende más?", legend=None)
        ch.set_x_axis({"num_format": '00"h"'})
        ch.set_y_axis({"major_gridlines": {"visible": True, "line": {"color": "#EEE5D8"}}})
        ws.insert_chart(42, 0, ch)

        # f) columnas por día de la semana
        ch = wb.add_chart({"type": "column"})
        ch.add_series({"name": "Pedidos", "categories": ref(14, W0 + 1, 14, W0 + 7),
                       "values": ref(16, W0 + 1, 16, W0 + 7), "fill": {"color": FRUTILLA}, "gap": 50,
                       "data_labels": {"value": True, "font": {"size": 9}}})
        estilo(ch, "¿Qué días se vende más?", legend=None)
        ch.set_y_axis({"major_gridlines": {"visible": True, "line": {"color": "#EEE5D8"}}})
        ws.insert_chart(42, 8, ch)

    # ================================================================== DASHBOARD INVENTARIO
    ws = ws_di
    ws.hide_gridlines(2)
    for r in range(0, 140):
        ws.set_row(r, None, f_bg)
    ws.set_column(0, 25, 12, f_bg)
    ws.merge_range(0, 0, 0, 15, f"{negocio} · Panel de inventario", f_title)
    ws.set_row(0, 38)
    ws.merge_range(1, 0, 1, 15, "¿Cuánto bajó cada producto? Cambia las fechas amarillas y todo se recalcula.", f_sub)
    ws.write(2, 1, "Desde", f_lbl)
    ws.write_datetime(2, 2, datetime(desde.year, desde.month, desde.day), f_in)
    ws.write(2, 4, "Hasta", f_lbl)
    ws.write_datetime(2, 5, datetime(hasta.year, hasta.month, hasta.day), f_in)
    ws.write(2, 7, "Celdas amarillas con letra azul = datos que puedes editar.", f_note)
    D, H = "$C$3", "$F$3"

    red = calcular_reduccion(prod, mov, d1, d2) if not prod.empty else pd.DataFrame()
    n_t = len(red)
    TI = 45                      # fila (0-index) de encabezados de la tabla
    first, last = TI + 2, TI + 1 + n_t     # filas Excel (1-index) de datos
    t_row = lambda i: TI + 1 + i          # 0-index de la fila i

    def col_sum(letra):
        return f"SUM({letra}{first}:{letra}{last})" if n_t else "0"

    tot = lambda c: float(red[c].sum()) if n_t else 0.0
    kpi(ws, 4, 0, "Valor del inventario (a costo)", "=SUM(Inventario!$H:$H)", tot("valor_costo"), FMT_BS, CAFE)
    kpi(ws, 4, 4, "Valor a precio de venta", "=SUM(Inventario!$I:$I)",
        float((prod.stock * prod.precio).sum()) if n_t else 0.0, FMT_BS, MATCHA)
    kpi(ws, 4, 8, "Productos activos", '=COUNTIF(Inventario!$K:$K,"Sí")',
        int(prod.activo.sum()) if n_t else 0, FMT_INT, HIELO)
    kpi(ws, 4, 12, "Con stock bajo", '=COUNTIF(Inventario!$G:$G,"Stock bajo")',
        int((red.estado == "Stock bajo").sum()) if n_t else 0, FMT_INT, CARAMELO)
    kpi(ws, 7, 0, "Agotados", '=COUNTIF(Inventario!$G:$G,"Agotado")',
        int((red.estado == "Agotado").sum()) if n_t else 0, FMT_INT, FRUTILLA)
    kpi(ws, 7, 4, "Unidades vendidas (netas)", f"={col_sum('E')}", tot("ventas"), FMT_INT, MATCHA)
    kpi(ws, 7, 8, "Reducción total (unid.)", f"={col_sum('H')}", tot("reduccion"), FMT_INT, CAFE_CLARO)
    base = tot("stock_inicio") + tot("entradas")
    kpi(ws, 7, 12, "Reducción sobre lo disponible",
        f"=IF(({col_sum('C')}+{col_sum('D')})=0,0,{col_sum('H')}/({col_sum('C')}+{col_sum('D')}))",
        (tot("reduccion") / base) if base else 0, FMT_PCT, HIELO)

    ws.write(9, 0, "Gráficos", f_sec)
    ws.write(TI - 1, 0, "Detalle por producto en el período", f_sec)
    heads = ["Producto", "Categoría", "Stock al inicio", "Entradas", "Ventas netas",
             "Mermas y ajustes", "Stock al cierre", "Reducción (unid.)", "% de reducción",
             "Stock actual", "Stock mínimo", "Estado", "Valor a costo (Bs.)"]
    for j, h in enumerate(heads):
        ws.write(TI, j, h, f_head)
    ws.set_row(TI, 32)
    kd = lambda tipo: (f'SUMIFS(Kardex!$E:$E,Kardex!$C:$C,$A{{r}},Kardex!$D:$D,"{tipo}",'
                       f'Kardex!$A:$A,">="&{D},Kardex!$A:$A,"<="&{H})')
    for i, x in enumerate(red.itertuples(index=False) if n_t else []):
        r0 = t_row(i)
        r = r0 + 1
        K = lambda tipo: kd(tipo).replace("{r}", str(r))
        ws.write(r0, 0, x.producto, f_txt)
        ws.write(r0, 1, x.categoria, f_txt)
        ws.write_formula(r0, 2, f'=J{r}-SUMIFS(Kardex!$E:$E,Kardex!$C:$C,$A{r},Kardex!$A:$A,">="&{D})',
                         f_int, x.stock_inicio)
        ws.write_formula(r0, 3, f'={K("Entrada")}+{K("Inicial")}', f_int, x.entradas)
        ws.write_formula(r0, 4, f'=-({K("Venta")}+{K("Anulación")})', f_int, x.ventas)
        ws.write_formula(r0, 5, f'=-({K("Merma")}+{K("Ajuste")})', f_int, x.mermas)
        ws.write_formula(r0, 6, f"=C{r}+D{r}-E{r}-F{r}", f_int, x.stock_cierre)
        ws.write_formula(r0, 7, f"=E{r}+F{r}", f_int, x.reduccion)
        ws.write_formula(r0, 8, f"=IF(C{r}+D{r}=0,0,H{r}/(C{r}+D{r}))", f_pct, x.pct_reduccion)
        ws.write_formula(r0, 9, f"=INDEX(Inventario!$E:$E,MATCH($A{r},Inventario!$A:$A,0))", f_int, x.stock_actual)
        ws.write_formula(r0, 10, f"=INDEX(Inventario!$F:$F,MATCH($A{r},Inventario!$A:$A,0))", f_int, x.stock_min)
        ws.write_formula(r0, 11, f'=IF(J{r}=0,"Agotado",IF(J{r}<=K{r},"Stock bajo","OK"))', f_center, x.estado)
        ws.write_formula(r0, 12, f"=J{r}*INDEX(Inventario!$D:$D,MATCH($A{r},Inventario!$A:$A,0))", f_bs, x.valor_costo)
    if n_t:
        rt = t_row(n_t)
        ft = F(bold=True, bg_color="#EFE4D3", border=1, border_color="#E6DCCF", num_format=FMT_INT)
        fb = F(bold=True, bg_color="#EFE4D3", border=1, border_color="#E6DCCF", num_format=FMT_BS)
        fp = F(bold=True, bg_color="#EFE4D3", border=1, border_color="#E6DCCF", num_format=FMT_PCT)
        ws.write(rt, 0, "TOTAL", F(bold=True, bg_color="#EFE4D3", border=1, border_color="#E6DCCF"))
        ws.write(rt, 1, "", ft)
        for j, key in [(2, "stock_inicio"), (3, "entradas"), (4, "ventas"), (5, "mermas"),
                       (6, "stock_cierre"), (7, "reduccion"), (9, "stock_actual")]:
            L = xl_col_to_name(j)
            ws.write_formula(rt, j, f"=SUM({L}{first}:{L}{last})", ft, tot(key))
        ws.write_formula(rt, 8, f"=IF(C{rt+1}+D{rt+1}=0,0,H{rt+1}/(C{rt+1}+D{rt+1}))", fp,
                         (tot("reduccion") / base) if base else 0)
        ws.write(rt, 10, "", ft)
        ws.write(rt, 11, "", ft)
        ws.write_formula(rt, 12, f"=SUM(M{first}:M{last})", fb, tot("valor_costo"))
        _estado_fmt(wb, ws, t_row(0), 11, t_row(n_t - 1), 11)
        ws.conditional_format(t_row(0), 8, t_row(n_t - 1), 8,
                              {"type": "data_bar", "bar_color": FRUTILLA, "bar_solid": True})
        ws.conditional_format(t_row(0), 9, t_row(n_t - 1), 9,
                              {"type": "data_bar", "bar_color": MATCHA, "bar_solid": True})
    ws.set_column(0, 0, 28)
    ws.set_column(1, 1, 14)

    if n_t:
        def refi(c1, c2, r1=None, r2=None):
            return ["Dashboard Inventario", t_row(0) if r1 is None else r1, c1,
                    t_row(n_t - 1) if r2 is None else r2, c2]

        ch = wb.add_chart({"type": "bar"})
        ch.add_series({"name": "Stock al inicio", "categories": refi(0, 0), "values": refi(2, 2),
                       "fill": {"color": CARAMELO}, "gap": 50})
        ch.add_series({"name": "Stock al cierre", "categories": refi(0, 0), "values": refi(6, 6),
                       "fill": {"color": MATCHA}})
        estilo(ch, "Stock: inicio vs. cierre del período")
        ch.set_y_axis({"reverse": True})
        ch.set_x_axis({"major_gridlines": {"visible": True, "line": {"color": "#EEE5D8"}}})
        ws.insert_chart(10, 0, ch)

        col = wb.add_chart({"type": "column"})
        col.add_series({"name": "Reducción (unid.)", "categories": refi(0, 0), "values": refi(7, 7),
                        "fill": {"color": FRUTILLA}, "gap": 60,
                        "data_labels": {"value": True, "font": {"size": 9}}})
        lin = wb.add_chart({"type": "line"})
        lin.add_series({"name": "% de reducción", "categories": refi(0, 0), "values": refi(8, 8),
                        "y2_axis": True, "line": {"color": CAFE, "width": 2.25},
                        "marker": {"type": "circle", "size": 6, "fill": {"color": CAFE},
                                   "border": {"color": CAFE}}})
        col.combine(lin)
        estilo(col, "Cuánto bajó cada producto")
        col.set_y_axis({"major_gridlines": {"visible": True, "line": {"color": "#EEE5D8"}}})
        lin.set_y2_axis({"num_format": "0%"})
        ws.insert_chart(10, 8, col)

        ch = wb.add_chart({"type": "column", "subtype": "stacked"})
        ch.add_series({"name": "Ventas netas", "categories": refi(0, 0), "values": refi(4, 4),
                       "fill": {"color": MATCHA}, "gap": 55})
        ch.add_series({"name": "Mermas y ajustes", "categories": refi(0, 0), "values": refi(5, 5),
                       "fill": {"color": FRUTILLA}})
        estilo(ch, "¿Por qué salió el stock?")
        ch.set_y_axis({"major_gridlines": {"visible": True, "line": {"color": "#EEE5D8"}}})
        ws.insert_chart(26, 0, ch)

        ch = wb.add_chart({"type": "doughnut"})
        ch.add_series({"name": "Valor a costo", "categories": refi(0, 0), "values": refi(12, 12),
                       "points": [{"fill": {"color": PALETA[i % len(PALETA)]}} for i in range(n_t)],
                       "data_labels": {"percentage": True, "font": {"size": 9, "color": "#FFFFFF", "bold": True}}})
        estilo(ch, "¿Dónde está el dinero en inventario?")
        ch.set_hole_size(50)
        ws.insert_chart(26, 8, ch)

    ws_dv.activate()
    wb.close()
    return out.getvalue()


def _estado_fmt(wb, ws, r1, c1, r2, c2):
    for texto, fondo, letra in [("Agotado", "#F8D7DE", "#9B1C3B"),
                                ("Stock bajo", "#FCE9C7", "#8A5A00"),
                                ("OK", "#DCF0C4", "#3C6A0E")]:
        ws.conditional_format(r1, c1, r2, c2, {
            "type": "cell", "criteria": "==", "value": f'"{texto}"',
            "format": wb.add_format({"bg_color": fondo, "font_color": letra, "bold": True})})
