"""Presentación mensual de KPI de planta (PPTX) generada desde los datos del programa.

Diseño equivalente a «KPI_Planta_Octubre.pptx»: fondo blanco, formas decorativas en las esquinas,
tablas con encabezado azul marino y gráficos nativos (editables en PowerPoint).
"""
import datetime as dt
import io

from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION, XL_LABEL_POSITION
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.oxml.ns import qn
from pptx.util import Emu, Pt
from lxml import etree

MESES = ["Enero", "Febrero", "Marzo", "Abril", "Mayo", "Junio", "Julio", "Agosto", "Septiembre", "Octubre",
         "Noviembre", "Diciembre"]
NAVY, BAND, ZEBRA, GRIS = "1F3A5F", "D9E1F2", "F2F2F2", "595959"
TEAL, AZUL, NARANJA, ROJO = "2E6F8E", "0F9ED5", "E97132", "C0504D"
FUENTE = "Arial"


def _rgb(h):
    return RGBColor.from_string(h)


def _fn(v, dec=0, suf=""):
    if v is None:
        return "—"
    s = f"{v:,.{dec}f}".replace(",", "X").replace(".", ",").replace("X", ".")
    return s + suf


def _fd(f):
    return f.strftime("%d-%m-%y") if f else "—"


# ----------------------------------------------------------------------------- bloques de diapositiva
def _decorar(sl):
    """Formas translúcidas de las esquinas (mismo motivo de la plantilla de octubre)."""
    def forma(tipo, x, y, w, h, color, rot=0, flip=False):
        s = sl.shapes.add_shape(tipo, Emu(x), Emu(y), Emu(w), Emu(h))
        s.fill.solid()
        s.fill.fore_color.rgb = _rgb(color)
        s.line.fill.background()
        s.rotation = rot
        sf = s.fill._xPr.find(qn("a:solidFill"))[0]
        a = etree.SubElement(sf, qn("a:alpha"))
        a.set("val", "30000")
        if flip:
            s._element.spPr.find(qn("a:xfrm")).set("flipH", "1")
        s.shadow.inherit = False
        return s
    forma(MSO_SHAPE.RIGHT_TRIANGLE, -376156, -253670, 1827638, 1376989, "156082", rot=0)
    forma(MSO_SHAPE.RECTANGLE, 891641, 422146, 645368, 645368, "156082", rot=315)
    forma(MSO_SHAPE.RECTANGLE, 10043482, 655140, 687472, 687472, "0F9ED5", rot=315)
    forma(MSO_SHAPE.RIGHT_TRIANGLE, 9356643, 0, 2835357, 1480837, "0F9ED5", rot=180, flip=True)
    forma(MSO_SHAPE.ISOSCELES_TRIANGLE, 7976344, 6115501, 1494513, 742499, "156082")
    forma(MSO_SHAPE.ISOSCELES_TRIANGLE, 7604080, 6453143, 814903, 404857, "156082")


def _diapo(prs, titulo):
    sl = prs.slides.add_slide(prs.slide_layouts[6])
    _decorar(sl)
    tb = sl.shapes.add_textbox(Emu(0), Emu(330000), prs.slide_width, Emu(600000))
    p = tb.text_frame.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    r = p.add_run()
    r.text = titulo
    r.font.size = Pt(32)
    r.font.name = FUENTE
    r.font.color.rgb = _rgb("000000")
    return sl


def _celda(c, txt, tam=9, bold=False, color=GRIS, fondo="FFFFFF", al="l"):
    c.fill.solid()
    c.fill.fore_color.rgb = _rgb(fondo)
    c.vertical_anchor = MSO_ANCHOR.MIDDLE
    c.margin_top = c.margin_bottom = Emu(20000)
    tf = c.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.alignment = {"l": PP_ALIGN.LEFT, "c": PP_ALIGN.CENTER, "r": PP_ALIGN.RIGHT}[al]
    r = p.add_run()
    r.text = str(txt)
    r.font.size = Pt(tam)
    r.font.bold = bold
    r.font.name = FUENTE
    r.font.color.rgb = _rgb(color)


def _tabla(sl, x, y, w, anchos, encab, filas, titulo=None, tam=9, alto=256032, alinea=None, titulo_color=NAVY,
           titulo_fondo=BAND, negrita_col0=False):
    """Tabla con barra de título (celeste), encabezado azul marino y filas cebradas."""
    n = len(anchos)
    nf = len(filas) + 1 + (1 if titulo else 0)
    gf = sl.shapes.add_table(nf, n, Emu(x), Emu(y), Emu(w), Emu(alto * nf))
    tbl = gf.table
    tblPr = tbl._tbl.tblPr
    for k in ("firstRow", "bandRow"):
        tblPr.set(k, "0")
    tot = sum(anchos)
    for i, a in enumerate(anchos):
        tbl.columns[i].width = Emu(int(w * a / tot))
    alinea = alinea or ["l"] + ["c"] * (n - 1)
    f0 = 0
    if titulo:
        tbl.cell(0, 0).merge(tbl.cell(0, n - 1))
        _celda(tbl.cell(0, 0), titulo, tam + 1, True, titulo_color, titulo_fondo, "c")
        f0 = 1
    for j, e in enumerate(encab):
        _celda(tbl.cell(f0, j), e, tam, True, "FFFFFF", NAVY, "c")
    for i, fila in enumerate(filas):
        fondo = "FFFFFF" if i % 2 == 0 else ZEBRA
        for j, v in enumerate(fila):
            _celda(tbl.cell(f0 + 1 + i, j), v, tam, bold=(j == 1 and n <= 4) or (negrita_col0 and j == 0),
                   fondo=fondo, al=alinea[j])
    for r in tbl.rows:
        r.height = Emu(alto)
    return gf


def _nota(sl, x, y, w, h, txt, tam=10):
    tb = sl.shapes.add_textbox(Emu(x), Emu(y), Emu(w), Emu(h))
    tb.text_frame.word_wrap = True
    p = tb.text_frame.paragraphs[0]
    r = p.add_run()
    r.text = txt
    r.font.size = Pt(tam)
    r.font.name = FUENTE
    r.font.color.rgb = _rgb("404040")


def _estilo_grafico(ch, leyenda=True, tam=9):
    ch.font.size = Pt(tam)
    ch.font.name = FUENTE
    ch.has_legend = leyenda
    if leyenda:
        ch.legend.position = XL_LEGEND_POSITION.TOP
        ch.legend.include_in_layout = False
    ch.value_axis.major_gridlines.format.line.color.rgb = _rgb("D9D9D9")
    ch.value_axis.format.line.fill.background()


def _colorear(serie, color):
    serie.format.fill.solid()
    serie.format.fill.fore_color.rgb = _rgb(color)


# ----------------------------------------------------------------------------- cálculos auxiliares
def _periodo(R):
    f = R.K.get("ultimo_dia")
    d0 = min([x["fecha"] for x in R.dias] or [f]) if f else None
    return d0, f


def _turno_txt(R, primero):
    ts = [t for t in R.turnos if t["molido"] > 0]
    if not ts:
        return "—"
    t = ts[0] if primero else ts[-1]
    return f"{t['fecha'].day:02d}·{t['turno']}"


def _solubles(R):
    """Recuperación de Cu soluble por balance de masa (CuS filtrado / CuS alimentado) y Ag ponderada del filtrado."""
    cus_f = sum(l["dry"] * l["cus"] / 100000.0 for l in R.lotes if l.get("cus") is not None and l.get("dry") is not None
                and l.get("cut"))
    cus_a = sum(t["molido"] * t["cab_cus"] / 100.0 for t in R.turnos if t["molido"] > 0 and t.get("cab_cus") is not None)
    rec_s = cus_f / cus_a * 100 if cus_a >= 1 else None
    pa = [(l["dry"], l["ag"]) for l in R.lotes if l.get("ag") is not None and l.get("dry")]
    ag = sum(a * b for a, b in pa) / sum(a for a, _ in pa) if pa else None
    return rec_s, ag


# ----------------------------------------------------------------------------- generador
def generar(R, ruta, etiqueta_mes=None):
    """Escribe la presentación del mes en `ruta`. R = resultado de calcular() con el mes ya seleccionado."""
    K, pl = R.K, R.plan
    prs = Presentation()
    prs.slide_width, prs.slide_height = Emu(12192000), Emu(6858000)
    d0, d1 = _periodo(R)
    mes_txt = etiqueta_mes or (MESES[d1.month - 1] if d1 else "")
    rango = f"{d0.day:02d}-{d1.day:02d} {mes_txt}" if d0 and d1 else mes_txt
    rec_s, ag_filt = _solubles(R)
    mol = K["molido"]
    cab, cus, cin = K.get("cab"), K.get("cab_cus"), K.get("cab_in")

    # 1 · KPI planta
    sl = _diapo(prs, f"KPI Planta {rango}")
    ini, fin = _turno_txt(R, True), _turno_txt(R, False)
    per = ["Período (día·turno inicial → final)", ini, fin]
    sol_pct = (cus / cab * 100) if cab and cus is not None else None
    _tabla(sl, 2560320, 900000, 5760719, [3.3, 1.3, 1.1], ["Indicador", "Valor", "Unidad"], [
        ("Tonelaje alimentado", _fn(mol, 0), "t"),
        ("Ley Cu total (pond.)", _fn(cab, 2), "% CuT"),
        ("Ley Cu soluble (pond.)", _fn(cus, 2), "% CuS"),
        ("Ley Cu insoluble (pond.)", _fn(cin, 2), "% CuI"),
        ("% alimentación soluble", _fn(sol_pct, 1), "%"),
        ("% alimentación insoluble", _fn(100 - sol_pct if sol_pct is not None else None, 1), "%"),
        ("Agua de mar consumida", _fn(K.get("agua_m3"), 0), "m³"),
        ("Agua de mar turno A / turno B", f"{_fn(K.get('agua_ta'), 0)} / {_fn(K.get('agua_tb'), 0)}", "m³"),
        ("Agua de mar por tonelada molida", _fn(K.get("agua_m3t"), 2), "m³/t"),
    ], titulo=f"1 · ALIMENTACIÓN A PLANTA (Molino 04) · {ini} → {fin}", alto=250000)
    _tabla(sl, 274320, 3720000, 5486399, [3.3, 1.3, 1.1], ["Indicador", "Valor", "Unidad"], [
        ("Tonelaje filtrado húmedo", _fn(K.get("wet"), 1), "t"),
        ("Tonelaje filtrado seco", _fn(K.get("dry"), 1), "t"),
        ("Humedad del filtrado", _fn(K.get("hum"), 1), "%"),
        ("Ley ponderada filtrado CuT", _fn(K.get("conc"), 2), "% CuT"),
        ("Ley ponderada filtrado Ag", _fn(ag_filt, 1), "g/t Ag"),
    ], titulo="2 · MATERIAL FILTRADO (concentrado)", alto=250000)
    _tabla(sl, 5943600, 3720000, 5486399, [3.3, 1.3, 1.1], ["Indicador", "Valor", "Unidad"], [
        ("Recuperación Cu total (balance de masa)", _fn(K.get("rec_bm"), 1), "%"),
        ("Recuperación Cu total (por leyes)", _fn(K.get("rec_leyes"), 1), "%"),
        ("Recuperación Cu soluble", _fn(rec_s, 1), "%"),
        ("Recuperación Cu insoluble (balance de masa)", _fn(K.get("rec_in_bm"), 1), "%"),
        ("Recuperación Cu insoluble (por leyes)", _fn(K.get("rec_in_leyes"), 1), "%"),
    ], titulo="3 · RECUPERACIONES", alto=250000)
    _nota(sl, 274320, 5500000, 11000000, 500000,
          "Recuperación por balance de masa = Cu fino filtrado / Cu fino alimentado. Cu insoluble = CuT − CuS. "
          "Ley de alimentación ponderada por tonelaje molido con ley.", 9)

    # 2 · Avance MTD vs plan
    sl = _diapo(prs, f"Avance del Mes (MTD) vs Plan · {mes_txt}")
    frac = K["dias_transc"] / pl["dias"] if pl["dias"] else 1
    pf = lambda v: v * frac
    cu_fino = K.get("cu_filt")
    dmt = K.get("dry")
    av = lambda r, p: _fn(r / p * 100, 0, "%") if (r is not None and p) else "—"
    filas = [
        ("Alimentación molienda (t)", _fn(pl["molienda"], 0), _fn(pf(pl["molienda"]), 0), _fn(mol, 0), av(mol, pf(pl["molienda"]))),
        ("Ley de alimentación CuT (%)", _fn(pl["ley"], 2), _fn(pl["ley"], 2), _fn(cab, 2), av(cab, pl["ley"])),
        ("Recuperación (%)", _fn(pl["rec"], 2), _fn(pl["rec"], 2), _fn(K.get("rec_bm"), 2), av(K.get("rec_bm"), pl["rec"])),
        ("Cobre fino (t)", _fn(K["cu_plan"], 0), _fn(pf(K["cu_plan"]), 0), _fn(cu_fino, 0), av(cu_fino, pf(K["cu_plan"]))),
        ("Concentrado filtrado DMT (t)", _fn(K["dmt_plan"], 0), _fn(pf(K["dmt_plan"]), 0), _fn(dmt, 0), av(dmt, pf(K["dmt_plan"]))),
        ("Ley de concentrado (%)", _fn(pl["ley_conc"], 2), _fn(pl["ley_conc"], 2), _fn(K.get("conc"), 2), av(K.get("conc"), pl["ley_conc"])),
    ]
    _tabla(sl, 1463040, 1300000, 9235440, [3, 1.5, 1.7, 1.5, 1.4],
           ["Indicador", "Plan del mes", f"Plan a la fecha ({K['dias_transc']}/{pl['dias']} d)", "Real", "% de avance"], filas,
           titulo=f"RESUMEN MTD · {rango}", tam=11, alto=380000)
    _nota(sl, 1463040, 4300000, 9235440, 1200000,
          f"Plan del mes: {_fn(pl['molienda'], 0)} t · ley {_fn(pl['ley'], 2)}% · recuperación {_fn(pl['rec'], 0)}% · "
          f"ley concentrado {_fn(pl['ley_conc'], 0)}%. «Plan a la fecha» prorratea tonelaje, cobre fino y DMT por los días "
          f"transcurridos ({K['dias_transc']} de {pl['dias']}); ley, recuperación y ley de concentrado se comparan directo. "
          f"Cobre fino y DMT reales sobre filtrado con ley.", 10)

    # 3 · Mineral recepcionado
    rec = getattr(R, "rec", {"hay": False})
    sl = _diapo(prs, "Mineral Recepcionado")
    if rec["hay"] and rec.get("dias"):
        P = rec["dias"]
        cd = CategoryChartData()
        cd.categories = [f"{r['fecha'].day:02d}" for r in P]
        cd.add_series("Mina · Hefaistos (t)", [round(r["mina"], 0) for r in P])
        cd.add_series("Otros productores (t)", [round(r["otros"], 0) for r in P])
        if any(r["esp"] for r in P):
            cd.add_series("Especial · derrames y barridos (t)", [round(r["esp"], 0) for r in P])
        gf = sl.shapes.add_chart(XL_CHART_TYPE.COLUMN_STACKED, Emu(457200), Emu(1371600), Emu(6766560), Emu(4389120), cd)
        ch = gf.chart
        _estilo_grafico(ch)
        ch.has_title = True
        ch.chart_title.text_frame.text = "Mineral recibido por día (t húmedas)"
        ch.chart_title.text_frame.paragraphs[0].runs[0].font.size = Pt(11)
        for s, c in zip(ch.plots[0].series, (TEAL, NARANJA, "7F7F7F")):
            _colorear(s, c)
        ch.plots[0].gap_width = 40
        k = rec["kpi"]
        recibido = (k["hef"] or 0) + (k["otros"] or 0)
        otros_mat = mol - recibido if mol else None
        _tabla(sl, 7498079, 1500000, 4480558, [2.6, 1.0, 0.6], ["Indicador", "Valor", "Unidad"], [
            ("Total mineral recepcionado (mina)", _fn(recibido, 0), "t"),
            ("   Hefaistos", _fn(k["hef"], 0), "t"),
            ("   Otros productores", _fn(k["otros"], 0), "t"),
            ("   Especial (derrames y barridos)", _fn(k["esp"], 0), "t"),
            ("Alimentación a molienda", _fn(mol, 0), "t"),
            ("Otros materiales alimentados", _fn(otros_mat, 0) if otros_mat is not None and otros_mat >= 0 else "—", "t"),
            ("% aporte otros materiales", _fn(otros_mat / mol * 100, 1) if otros_mat and otros_mat > 0 and mol else "—", "%"),
        ], titulo=f"MINERAL RECEPCIONADO · {mes_txt.upper()}", alto=300000)
        _nota(sl, 7498079, 4650000, 4480558, 900000,
              "Recepcionado en t húmedas (Recepción y lotes de chancado). Otros materiales alimentados = molido − "
              "recepcionado de mina (cálculo derivado, no medido).", 9)
    else:
        _nota(sl, 1000000, 2500000, 10000000, 600000, "Sin datos de recepción cargados para este mes.", 14)

    # 4 · Leyes de lotes
    sl = _diapo(prs, "Leyes Lotes Chancado")
    lotes = [l for l in R.lotes if l.get("cut")]
    if lotes:
        cd = CategoryChartData()
        cd.categories = [f"{l['fecha'].day:02d}{l['turno']}" for l in lotes]
        cd.add_series("Ley CuT concentrado (%)", [round(l["cut"], 2) for l in lotes])
        gf = sl.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Emu(900000), Emu(1300000), Emu(10400000), Emu(4300000), cd)
        ch = gf.chart
        _estilo_grafico(ch, leyenda=False)
        ch.has_title = True
        ch.chart_title.text_frame.text = f"Ley CuT del concentrado por lote (%) · objetivo {_fn(pl['ley_conc'], 0)}%"
        ch.chart_title.text_frame.paragraphs[0].runs[0].font.size = Pt(11)
        s = ch.plots[0].series[0]
        _colorear(s, TEAL)
        for i, l in enumerate(lotes):          # lotes bajo el objetivo en naranja
            if l["cut"] < pl["ley_conc"]:
                pt = s.points[i]
                pt.format.fill.solid()
                pt.format.fill.fore_color.rgb = _rgb(NARANJA)
        pl_ = ch.plots[0]
        pl_.gap_width = 40
        pl_.has_data_labels = True
        pl_.data_labels.font.size = Pt(8)
        pl_.data_labels.number_format = "0.0"
        pl_.data_labels.number_format_is_linked = False
        pl_.data_labels.position = XL_LABEL_POSITION.OUTSIDE_END
        _nota(sl, 900000, 5700000, 10400000, 500000,
              f"{K.get('lotes_bajo_obj', 0)} de {K.get('lotes_con_ley', 0)} lotes con ley bajo el objetivo de "
              f"{_fn(pl['ley_conc'], 0)}% CuT (en naranja). Etiqueta = día y turno del lote.", 10)
    else:
        _nota(sl, 1000000, 2500000, 10000000, 600000, "Sin lotes con ley para este mes.", 14)

    # 5 · Alimentación planta por turno
    sl = _diapo(prs, "Alimentación Planta")
    ts = [t for t in R.turnos if t["molido"] > 0 and t.get("cab")]
    if ts:
        cd = CategoryChartData()
        cd.categories = [f"{t['fecha'].day:02d}{t['turno']}" for t in ts]
        cd.add_series("Cabeza CuT (%)", [round(t["cab"], 2) for t in ts])
        cd.add_series("Cabeza Cu insoluble (%)", [round(t["cab_in"], 2) if t.get("cab_in") is not None else None for t in ts])
        gf = sl.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Emu(700000), Emu(1250000), Emu(10800000), Emu(3500000), cd)
        ch = gf.chart
        _estilo_grafico(ch)
        ch.has_title = True
        ch.chart_title.text_frame.text = "Ley de alimentación por turno: CuT y Cu insoluble (%)"
        ch.chart_title.text_frame.paragraphs[0].runs[0].font.size = Pt(11)
        _colorear(ch.plots[0].series[0], TEAL)
        _colorear(ch.plots[0].series[1], NARANJA)
        ch.plots[0].gap_width = 40
        _nota(sl, 700000, 4900000, 10800000, 700000,
              f"Ley de cabeza CuT por turno (muestreo de metro de correa). Promedio del mes {_fn(cab, 2)}% "
              f"vs plan {_fn(pl['ley'], 2)}%. Cu insoluble = CuT − CuS; promedio del mes {_fn(cin, 2)}%. {len(ts)} turnos con ley.", 10)
    else:
        _nota(sl, 1000000, 2500000, 10000000, 600000, "Sin leyes de cabeza para este mes.", 14)

    # 5b · Tonelaje filtrado por turno
    por_t = {}
    for l in R.lotes:
        k = (l["fecha"], l["turno"])
        z = por_t.setdefault(k, dict(wet=0.0, dry=0.0, cu=0.0, cus=0.0, dl=0.0))
        z["wet"] += l["wet"] / 1000.0 if l.get("wet") else 0.0
        if l.get("dry") is not None:
            z["dry"] += l["dry"] / 1000.0
            if l.get("cut"):
                z["cu"] += l["dry"] * l["cut"]
                z["dl"] += l["dry"]
                if l.get("cus") is not None:
                    z["cus"] += l["dry"] * l["cus"]
    ks = sorted(por_t)
    sl = _diapo(prs, "Tonelaje Filtrado por Turno")
    if ks:
        cd = CategoryChartData()
        cd.categories = [f"{f.day:02d}{t}" for f, t in ks]
        cd.add_series("Filtrado húmedo (t)", [round(por_t[k]["wet"], 1) for k in ks])
        cd.add_series("Filtrado seco (t)", [round(por_t[k]["dry"], 1) for k in ks])
        gf = sl.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Emu(700000), Emu(1250000), Emu(10800000), Emu(3900000), cd)
        ch = gf.chart
        _estilo_grafico(ch)
        ch.has_title = True
        ch.chart_title.text_frame.text = "Concentrado filtrado por turno (t)"
        ch.chart_title.text_frame.paragraphs[0].runs[0].font.size = Pt(11)
        _colorear(ch.plots[0].series[0], "7F9DB5")
        _colorear(ch.plots[0].series[1], TEAL)
        ch.plots[0].gap_width = 40
        _nota(sl, 700000, 5300000, 10800000, 600000,
              f"Total del mes: {_fn(sum(z['wet'] for z in por_t.values()), 1)} t húmedas · "
              f"{_fn(sum(z['dry'] for z in por_t.values()), 1)} t secas en {len(ks)} turnos con filtrado "
              "(Filtrado V-S humedad, por turno del lote).", 10)
    else:
        _nota(sl, 1000000, 2500000, 10000000, 600000, "Sin filtrado registrado para este mes.", 14)

    # 5c · Leyes de concentrado filtrado por turno
    sl = _diapo(prs, "Leyes Concentrado Filtrado")
    kl = [k for k in ks if por_t[k]["dl"] > 0]
    if kl:
        cd = CategoryChartData()
        cd.categories = [f"{f.day:02d}{t}" for f, t in kl]
        cd.add_series("Cu total (%)", [round(por_t[k]["cu"] / por_t[k]["dl"], 2) for k in kl])
        cd.add_series("Cu soluble (%)", [round(por_t[k]["cus"] / por_t[k]["dl"], 2) if por_t[k]["cus"] else None for k in kl])
        cd.add_series("Cu insoluble (%)", [round((por_t[k]["cu"] - por_t[k]["cus"]) / por_t[k]["dl"], 2) if por_t[k]["cus"] else None
                                            for k in kl])
        gf = sl.shapes.add_chart(XL_CHART_TYPE.LINE_MARKERS, Emu(700000), Emu(1250000), Emu(10800000), Emu(3900000), cd)
        ch = gf.chart
        _estilo_grafico(ch)
        ch.has_title = True
        ch.chart_title.text_frame.text = "Ley del concentrado filtrado por turno (%, ponderada por tonelaje seco)"
        ch.chart_title.text_frame.paragraphs[0].runs[0].font.size = Pt(11)
        for s, c in zip(ch.plots[0].series, (TEAL, "7F7F7F", NARANJA)):
            s.format.line.color.rgb = _rgb(c)
            s.format.line.width = Pt(2)
            s.smooth = False
            s.marker.format.fill.solid()
            s.marker.format.fill.fore_color.rgb = _rgb(c)
        _nota(sl, 700000, 5300000, 10800000, 600000,
              f"Promedio del mes: CuT {_fn(K.get('conc'), 2)}% · CuI {_fn(K.get('conc_in'), 2)}% (objetivo CuT "
              f"{_fn(pl['ley_conc'], 0)}%). Cu insoluble = CuT − CuS. Turnos sin CuS quedan sin punto de soluble/insoluble.", 10)
    else:
        _nota(sl, 1000000, 2500000, 10000000, 600000, "Sin leyes de concentrado filtrado para este mes.", 14)

    # 6 · Detenciones molienda
    sl = _diapo(prs, "Detenciones Molienda")
    det = R.det
    tot_h = sum(e["horas"] for e in det)
    filas = [(_fd(e["fecha"]), e["turno"], e["ini"], e["fin"], _fn(e["horas"], 2), e["causa"], e["detalle"]) for e in det]
    maxf = 16
    resto = max(len(filas) - maxf, 0)
    filas = filas[:maxf]
    if resto:
        filas.append(("…", "", "", "", "", "", f"{resto} eventos más (no caben en la lámina)"))
    filas.append(("TOTAL MOLIENDA", "", "", "", _fn(tot_h, 2), "", ""))
    _tabla(sl, 500000, 1150000, 11200000, [0.9, 0.5, 0.6, 0.6, 0.8, 1.1, 6.2],
           ["Fecha", "Turno", "Inicio", "Fin", "Duración [h]", "Causa", "Detalle"], filas,
           titulo=f"DETENCIONES DE MOLIENDA · {len(det)} eventos ≥ 1 h", tam=7, alto=262000,
           alinea=["c", "c", "c", "c", "c", "l", "l"], titulo_color="FFFFFF", titulo_fondo=ROJO)

    # 7 · Pareto
    sl = _diapo(prs, "Pareto Detenciones Molienda")
    par = R.pareto
    if par:
        import matplotlib
        matplotlib.use("Agg")
        import matplotlib.pyplot as plt
        fig, ax = plt.subplots(figsize=(8.4, 3.4), dpi=170)
        horas = [p["horas"] for p in par]
        tot = sum(horas)
        acum = []
        a = 0
        for h in horas:
            a += h
            acum.append(a / tot * 100)
        x = range(len(par))
        ax.bar(x, horas, color="#4472C4", width=0.55)
        for i, h in enumerate(horas):
            ax.text(i, h, _fn(h, 1), ha="center", va="bottom", fontsize=8)
        ax.set_xticks(list(x))
        ax.set_xticklabels([p["causa"] for p in par], fontsize=9)
        ax.set_ylabel("Horas")
        ax.set_ylim(0, max(horas) * 1.15)
        ax.grid(axis="y", color="#D9D9D9", linewidth=0.6)
        for s in ("top", "right"):
            ax.spines[s].set_visible(False)
        a2 = ax.twinx()
        a2.plot(list(x), acum, color="#ED7D31", marker="o")
        a2.set_ylim(0, 105)
        a2.set_ylabel("% acumulado")
        a2.spines["top"].set_visible(False)
        ax.set_title("Pareto Molienda ≥ 1 h", fontsize=10, color="#404040")
        buf = io.BytesIO()
        fig.tight_layout()
        fig.savefig(buf, format="png")
        plt.close(fig)
        buf.seek(0)
        sl.shapes.add_picture(buf, Emu(2103120), Emu(1150000), Emu(7955279), Emu(3220000))
        acum_t = 0
        filas = []
        for p in par:
            acum_t += p["horas"]
            filas.append((p["causa"], _fn(p["horas"], 2), str(p["n"]), _fn(p["horas"] / tot * 100, 1, "%"),
                          _fn(acum_t / tot * 100, 1, "%")))
        filas.append(("TOTAL", _fn(tot, 2), str(sum(p["n"] for p in par)), "", ""))
        _tabla(sl, 1463040, 4450000, 9235439, [2.6, 1, 1, 1, 1], ["Causa", "Horas", "N° eventos", "% Horas", "% Acumulado"],
               filas, titulo=f"MOLIENDA · {len(det)} eventos ≥ 1 h · {_fn(tot, 1)} h detenidas", tam=9, alto=235000)
    else:
        _nota(sl, 1000000, 2500000, 10000000, 600000, "Sin detenciones de molienda ≥ 1 h en el mes.", 14)

    # 8 · Agua de mar
    sl = _diapo(prs, "Agua de Mar Consumida")
    D = [r for r in R.dias if r["agua_ta"] + r["agua_tb"] > 0 or r["mol_ta"] + r["mol_tb"] > 0]
    if D and K.get("agua_m3"):
        cd = CategoryChartData()
        cd.categories = [f"{r['fecha'].day:02d}" for r in D]
        cd.add_series("TA (m³)", [round(r["agua_ta"], 0) for r in D])
        cd.add_series("TB (m³)", [round(r["agua_tb"], 0) for r in D])
        gf = sl.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Emu(457200), Emu(1371600), Emu(6766560), Emu(4389120), cd)
        ch = gf.chart
        _estilo_grafico(ch)
        ch.has_title = True
        ch.chart_title.text_frame.text = "Agua de mar consumida por turno y día (m³)"
        ch.chart_title.text_frame.paragraphs[0].runs[0].font.size = Pt(11)
        for s, c in zip(ch.plots[0].series, (TEAL, NARANJA)):
            _colorear(s, c)
        ch.plots[0].gap_width = 40
        dias_ag = [r for r in D if r["agua_ta"] + r["agua_tb"] > 0]
        mx = max(dias_ag, key=lambda r: r["agua_ta"] + r["agua_tb"])
        ta = sum(r["agua_ta"] for r in D)
        tb = sum(r["agua_tb"] for r in D)
        _tabla(sl, 7498079, 1500000, 4480558, [2.6, 1.0, 0.6], ["Indicador", "Valor", "Unidad"], [
            ("Consumo total del mes", _fn(K["agua_m3"], 0), "m³"),
            ("   Turno A", _fn(ta, 0), "m³"),
            ("   Turno B", _fn(tb, 0), "m³"),
            ("Consumo por tonelada molida (total)", _fn(K.get("agua_m3t"), 2), "m³/t"),
            ("   Turno A", _fn(K.get("agua_m3t_ta"), 2), "m³/t"),
            ("   Turno B", _fn(K.get("agua_m3t_tb"), 2), "m³/t"),
            ("Días con consumo registrado", str(K.get("agua_dias", 0)), "días"),
            ("Promedio diario (días con consumo)", _fn(K["agua_m3"] / max(len(dias_ag), 1), 0), "m³/día"),
            (f"Máximo diario ({_fd(mx['fecha'])})", _fn(mx["agua_ta"] + mx["agua_tb"], 0), "m³"),
        ], titulo=f"AGUA DE MAR · {mes_txt.upper()}", alto=300000)
        _nota(sl, 7498079, 5100000, 4480558, 900000,
              "Fuente: Reporte Jefe de Turno (consumo por turno). m³/t = consumo / molido de los días con consumo.", 9)
    else:
        _nota(sl, 1000000, 2500000, 10000000, 600000, "Sin consumo de agua de mar registrado para este mes.", 14)

    prs.save(ruta)
    return ruta
