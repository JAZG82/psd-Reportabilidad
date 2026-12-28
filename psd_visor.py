"""Exportación de datos para el visor web (iPad completo, iPhone resumen).

Genera un archivo JSON con, por pestaña, los gráficos del programa (SVG, una versión ancha para iPad/Mac y, en las
pestañas del resumen, otra angosta para iPhone) y sus tablas. El visor solo muestra: no calcula ni lee planillas.
"""
import datetime as dt
import io
import json

import matplotlib
import matplotlib.backends.backend_svg
import psd_cristal
from PySide6.QtCore import Qt

FORMATO = 1
# pestañas que se ven en el iPhone (resumen) y alto por gráfico apilado en esa versión angosta
TELEFONO = {"resumen": 3.4, "leyes": 3.0, "rec": 3.2, "filt": 2.9}
ANCHO_TABLET = 10.5
ANCHO_TELEFONO = 5.8


def _svg(fig, ancho, alto):
    """SVG de la figura con el tamaño pedido (texto como texto: archivo liviano)."""
    viejo = fig.get_size_inches().copy()
    try:
        fig.set_size_inches(ancho, alto, forward=False)
        buf = io.StringIO()
        # el visor (pestañas claras/oscuras propias) recibe el SVG con fondo liso, sin la malla de cristal
        with matplotlib.rc_context({"svg.fonttype": "none", "svg.hashsalt": "psd"}), psd_cristal.modo_plano(fig):
            fig.savefig(buf, format="svg", facecolor=fig.get_facecolor())
        txt = buf.getvalue()
    finally:
        fig.set_size_inches(viejo[0], viejo[1], forward=False)
    i = txt.find("<svg")
    return txt[i:] if i >= 0 else txt


def _tabla(t):
    """Contenido de un QTableWidget: cabeceras, filas de texto y color de fondo de fila (si lo tiene)."""
    if t is None or t.columnCount() == 0:
        return None
    cab = [(t.horizontalHeaderItem(j).text() if t.horizontalHeaderItem(j) else "") for j in range(t.columnCount())]
    filas, colores = [], []
    for i in range(t.rowCount()):
        fila, color = [], None
        for j in range(t.columnCount()):
            it = t.item(i, j)
            fila.append(it.text() if it else "")
            if it and j == 0 and it.background().style() != Qt.NoBrush:
                color = it.background().color().name()
        filas.append(fila)
        colores.append(color)
    return {"cab": cab, "filas": filas, "colores": colores}


def _n_ejes(fig):
    """Cantidad de gráficos apilados (un eje gemelo cuenta como el mismo)."""
    pos = set()
    for ax in fig.axes:
        p = ax.get_subplotspec()
        pos.add((p.rowspan.start, p.rowspan.stop, p.colspan.start, p.colspan.stop) if p else id(ax))
    return max(len(pos), 1)


def construir(v):
    """Arma el diccionario del visor a partir de la ventana (sin tocar lo que se ve en pantalla al terminar)."""
    R = v.R
    paginas = []
    for clave in v.p:
        pg = v.p[clave]
        titulo = v.tabs.tabText(v.tabs.indexOf(pg))
        paginas.append((clave, titulo, pg))
    funciones = {"resumen": v.pg_resumen, "oper": v.pg_oper, "agua": v.pg_agua, "recep": v.pg_recep, "lotes": v.pg_lotes,
                 "acopio": v.pg_acopio, "leyes": v.pg_leyes, "rec": v.pg_rec, "filt": v.pg_filt, "p80": v.pg_p80,
                 "reac": v.pg_reac, "det": v.pg_det, "par": v.pg_par, "conc": v.pg_conc, "comp": v.pg_comp}
    tabs = []
    for clave, titulo, pg in paginas:
        fn_ = funciones.get(clave)
        if fn_ is None:
            continue
        entrada = {"id": clave, "titulo": titulo, "telefono": clave in TELEFONO, "fig": None, "fig_tel": None, "tablas": []}
        if pg.fig is not None:
            orig = pg.fig.get_size_inches().copy()
            sel = pg._sel
            pg._apilar = False                                    # el visor usa su propia disposición
            try:
                pg._sel = None                                    # todos los gráficos, no solo los elegidos
                if fn_:
                    pg.fig.set_size_inches(ANCHO_TABLET, orig[1] if orig[1] > 3 else 5.2, forward=False)
                    fn_(R)
                    pg.fig.set_size_inches(ANCHO_TABLET, max(orig[1], 3.0), forward=False)
                entrada["fig"] = _svg(pg.fig, ANCHO_TABLET, max(pg.fig.get_size_inches()[1], 3.0))
                if clave in TELEFONO and fn_:
                    n = _n_ejes(pg.fig)
                    pg.fig.set_size_inches(ANCHO_TELEFONO, TELEFONO[clave] * n, forward=False)
                    fn_(R)
                    entrada["fig_tel"] = _svg(pg.fig, ANCHO_TELEFONO, TELEFONO[clave] * n)
            finally:
                pg._sel = sel
                pg._apilar = True
                pg.fig.set_size_inches(orig[0], orig[1], forward=False)
        for t in (pg.tabla, getattr(pg, "tabla2", None)):
            tb = _tabla(t)
            if tb:
                entrada["tablas"].append(tb)
        tabs.append(entrada)
    return tabs


def exportar(v, ruta):
    """Escribe el archivo del visor. Devuelve (cantidad de pestañas, bytes). Al terminar redibuja la pantalla normal."""
    try:
        tabs = construir(v)
    finally:
        v.refrescar()                                         # vuelve a dibujar con el tamaño de la ventana
    d = v.datos
    mes = v.cb_mes.currentText() if hasattr(v, "cb_mes") else ""
    datos = {
        "formato": FORMATO,
        "programa": getattr(__import__("psd_version"), "VERSION", ""),
        "generado": dt.datetime.now().strftime("%Y-%m-%d %H:%M"),
        "mes": mes,
        "fuentes": dict(d.fuentes) if hasattr(d, "fuentes") else {},
        "tabs": tabs,
    }
    txt = json.dumps(datos, ensure_ascii=False, separators=(",", ":"))
    with open(ruta, "w", encoding="utf-8") as fh:
        fh.write(txt)
    return len(tabs), len(txt.encode("utf-8"))
