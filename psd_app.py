"""PSD Reportabilidad — programa de escritorio.

Carga las planillas de la planta y muestra parámetros de operación, leyes,
recuperaciones, filtrado, P80 y reactivos como tablas y gráficos.
Uso:  python psd_app.py [archivo.xlsx ...]
"""
import os
import re
import sys
import datetime as dt

from PySide6.QtCore import Qt, QTimer, QSettings, QUrl, QDate, QThread, Signal, QEventLoop
from PySide6.QtGui import QColor, QFont, QDesktopServices, QAction
from PySide6.QtWidgets import (
    QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout, QTabWidget, QComboBox,
    QPushButton, QLabel, QFileDialog, QTableWidget, QTableWidgetItem,
    QDoubleSpinBox, QSpinBox, QMessageBox, QSplitter, QAbstractItemView,
    QHeaderView, QFrame, QDialog, QPlainTextEdit, QLineEdit, QDateEdit, QToolButton, QMenu, QScrollArea)

import matplotlib
matplotlib.use("QtAgg")
from matplotlib.figure import Figure
from matplotlib.patches import Patch
from matplotlib.lines import Line2D
from matplotlib.backends.backend_qtagg import (
    FigureCanvasQTAgg as Canvas, NavigationToolbar2QT as Toolbar)

import psd_core as core
try:
    from psd_version import VERSION
except Exception:
    VERSION = "desarrollo"

# ------------------------------------------------------------------ estilo
# Tema oscuro. Paleta categórica validada contra la superficie (validate_palette, modo dark).
BLUE, ORANGE, AQUA, YELLOW = "#3a8ae6", "#e8622c", "#17a673", "#f2b632"
MAGENTA, GREEN, VIOLET, RED = "#d9648f", "#2fbf71", "#7a68e8", "#ef5350"
INK, INK2, GRID, SURFACE, PLAN = "#f2f2f0", "#c9c8c3", "#3d3d3a", "#1a1a19", "#a8a7a2"
BLUE_LIGHT, ORANGE_LIGHT = "#8db8f0", "#f0a47f"
# estados (fondo, letra) — semáforo único del programa
ESTADO_ALTA = ("#c62828", "#ffeb3b")    # rojo con letras amarillas
ESTADO_MEDIA = ("#fdd835", "#000000")   # amarillo con letras negras
ESTADO_CERRADO = ("#ffffff", "#000000") # blanco con letras negras
FONDO_FILA = {"#fde8d8": ESTADO_ALTA, "#fff3cf": ESTADO_MEDIA}
# entidad -> color fijo en toda la aplicación
C_CAB, C_CONC, C_REL, C_REC = BLUE, ORANGE, AQUA, VIOLET
C_TA, C_TB = BLUE, ORANGE

matplotlib.rcParams.update({
    "figure.dpi": 100, "figure.facecolor": SURFACE, "axes.facecolor": SURFACE,
    "axes.edgecolor": GRID, "axes.labelcolor": INK2, "axes.titlecolor": INK,
    "axes.titlesize": 10, "axes.titleweight": "semibold", "axes.titlelocation": "left",
    "axes.labelsize": 8.5, "xtick.color": INK2, "ytick.color": INK2,
    "xtick.labelsize": 8, "ytick.labelsize": 8, "text.color": INK,
    "axes.spines.top": False, "axes.spines.right": False,
    "axes.grid": True, "grid.color": GRID, "grid.linewidth": 0.8,
    "axes.axisbelow": True, "legend.frameon": False, "legend.fontsize": 8,
    "lines.linewidth": 1.8,
})


def fn(v, n=1, suf=""):
    """Número con formato chileno (miles con punto, decimales con coma)."""
    if v is None:
        return "—"
    s = f"{v:,.{n}f}".replace(",", "X").replace(".", ",").replace("X", ".")
    return s + suf


def fd(d):
    return d.strftime("%d-%m-%y") if d else "—"


# ----------------------------------------------------------- hover en gráficos
class Hover:
    """Etiqueta con los valores del turno (posición X) bajo el cursor, no solo del punto exacto.

    Varias llamadas sobre el mismo eje suman sus puntos; ejes gemelos (misma zona) se funden en una sola etiqueta."""

    def __init__(self, canvas, ax, pts):
        import numpy as np
        self._np = np
        self.canvas, self.ax = canvas, ax
        pts = [p for p in pts if p[1] is not None]
        prev = getattr(ax, "_psd_hover", None)
        if prev is not None and prev.canvas is canvas:
            prev.listas.append(pts)
            prev._flat = None
            self.ann = None
            return
        self.listas = [pts]
        self._flat = None
        ax._psd_hover = self
        self.ann = ax.annotate(
            "", xy=(0, 0), xytext=(12, 12), textcoords="offset points", fontsize=8,
            bbox=dict(boxstyle="round,pad=0.35", fc="#2b2b29", ec="#6b6a65"), zorder=20)
        self.ann.set_visible(False)
        if not getattr(canvas, "_psd_hov", False):
            canvas._psd_hov = True
            canvas._psd_ultimo = None
            canvas.mpl_connect("motion_notify_event", lambda ev, c=canvas: _hover_mover(c, ev))
            canvas.mpl_connect("figure_leave_event", lambda ev, c=canvas: _hover_ocultar(c))

    def _puntos(self):
        if self._flat is None:
            self._flat = [p for l in self.listas for p in l]
        return self._flat

    def cerca(self, ev):
        """(ancla_x, ancla_y, [textos]) del turno más cercano en X al cursor, o None."""
        np = self._np
        pts = self._puntos()
        if not pts:
            return None
        xy = self.ax.transData.transform(np.array([(p[0], p[1]) for p in pts], dtype=float))
        dx = np.abs(xy[:, 0] - ev.x)
        ux = np.unique(np.round(xy[:, 0]))
        gap = float(np.min(np.diff(ux))) if len(ux) > 1 else 50.0
        tol = min(max(gap / 2 + 1, 10.0), 45.0)
        k = int(np.argmin(dx))
        if dx[k] > tol:
            return None
        grupo = [j for j in range(len(pts)) if abs(xy[j, 0] - xy[k, 0]) <= 3]
        a = min(grupo, key=lambda j: abs(xy[j, 1] - ev.y))
        textos = []
        for j in grupo:
            if pts[j][2] not in textos:
                textos.append(pts[j][2])
        return pts[a][0], pts[a][1], textos


def _unir_textos(textos):
    """Une etiquetas del mismo turno: la primera línea (fecha y turno) se muestra una sola vez."""
    cab = textos[0].split("\n")[0]
    lineas = [cab]
    for t in textos:
        ls = t.split("\n")
        for j, l in enumerate(ls):
            if j == 0 and l == cab:
                continue
            if l not in lineas:
                lineas.append(l)
    return "\n".join(lineas)


def _hover_ocultar(canvas):
    cambio = False
    for ax in canvas.figure.axes:
        h = getattr(ax, "_psd_hover", None)
        if h is not None and h.ann is not None and h.ann.get_visible():
            h.ann.set_visible(False)
            cambio = True
    canvas._psd_ultimo = None
    if cambio:
        canvas.draw_idle()


def _hover_mover(canvas, ev):
    if ev.x is None or ev.y is None:
        return
    zonas = {}
    for ax in canvas.figure.axes:
        h = getattr(ax, "_psd_hover", None)
        if h is None or not ax.get_visible() or not ax.bbox.contains(ev.x, ev.y):
            continue
        r = h.cerca(ev)
        if r:
            clave = tuple(round(v) for v in ax.bbox.bounds)
            zonas.setdefault(clave, []).append((h, r))
    elegido = None
    if zonas:
        lista = next(iter(zonas.values()))
        textos = [t for _, r in lista for t in r[2]]
        h, r = lista[-1]                      # el eje de más arriba (gemelo) lleva la etiqueta
        elegido = (h, r, _unir_textos(textos))
    estado = None if elegido is None else (id(elegido[0]), elegido[1][0], elegido[2])
    if estado == canvas._psd_ultimo:
        return
    canvas._psd_ultimo = estado
    for ax in canvas.figure.axes:
        h = getattr(ax, "_psd_hover", None)
        if h is not None and h.ann is not None and (elegido is None or h is not elegido[0]):
            h.ann.set_visible(False)
    if elegido is not None:
        h, r, txt = elegido
        h.ann.xy = (r[0], r[1])
        h.ann.set_text(txt)
        px = h.ax.transData.transform((r[0], r[1]))[0]
        derecha = px > h.ax.bbox.x1 - 190
        h.ann.xyann = (-12, 12) if derecha else (12, 12)
        h.ann.set_ha("right" if derecha else "left")
        h.ann.set_visible(True)
    canvas.draw_idle()


def _letras_turno(ax, pos, letras, tam=6.5):
    """Letras de turno (A/B) bajo cada barra/punto; las fechas quedan en el eje mayor, más abajo."""
    ax.set_xticks(pos, minor=True)
    ax.set_xticklabels(letras, minor=True)
    ax.tick_params(axis="x", which="minor", labelsize=tam, length=0, pad=1)
    ax.tick_params(axis="x", which="major", length=0, pad=9)


def eje_turnos(ax, filas, cada=1):
    """Eje por turno: letra del turno bajo cada punto y la fecha centrada en el par TA/TB del día."""
    n = len(filas)
    ticks, labels = [], []
    for i, r in enumerate(filas):
        if r["turno"] == "TA" and (cada <= 1 or r["fecha"].day % cada == 1):
            par = i + 1 < n and filas[i + 1]["turno"] == "TB" and filas[i + 1]["fecha"] == r["fecha"]
            ticks.append(i + (0.5 if par else 0))
            labels.append(r["fecha"].strftime("%d-%m"))
    ax.set_xticks(ticks)
    ax.set_xticklabels(labels)
    if len(labels) > 16:   # todas las fechas: si no caben en horizontal, se giran
        ax.tick_params(axis="x", which="major", labelrotation=90, labelsize=7)
    if n <= 72:
        _letras_turno(ax, list(range(n)), [r["turno"][-1] for r in filas])
    ax.set_xlim(-1, n)


def a_turnos(dias):
    """Expande las filas diarias a una fila por turno (TA y TB) para graficar con fecha + turno en el eje."""
    out = []
    for r in dias:
        for t in ("ta", "tb"):
            out.append(dict(fecha=r["fecha"], turno=t.upper(), mol=r["mol_" + t], h=r["h_" + t], agua=r["agua_" + t],
                            chanc=r.get("chanc_" + t)))
    return out


def eje_dias(ax, dias, cada=1, grupo=None):
    """Eje por día. Con grupo=ancho de barra (barras TA|TB lado a lado) se rotula A y B bajo cada barra."""
    ticks = [i for i, r in enumerate(dias) if cada <= 1 or r["fecha"].day % cada == 1]
    ax.set_xticks(ticks)
    ax.set_xticklabels([dias[i]["fecha"].strftime("%d-%m") for i in ticks])
    if len(ticks) > 16:
        ax.tick_params(axis="x", which="major", labelrotation=90, labelsize=7)
    ax.set_xlim(-0.8, len(dias) - 0.2)
    if grupo and len(dias) <= 36:
        pos, let = [], []
        for i in range(len(dias)):
            pos += [i - grupo / 2, i + grupo / 2]
            let += ["A", "B"]
        _letras_turno(ax, pos, let, 6)


def linea_plan(ax, y, texto, abajo=False):
    ax.axhline(y, color=PLAN, lw=1.2, ls=(0, (5, 3)), zorder=1)
    ax.annotate(texto, xy=(1, y), xycoords=("axes fraction", "data"), xytext=(-3, -3 if abajo else 3),
                textcoords="offset points", ha="right", va="top" if abajo else "bottom", fontsize=8, color=INK2)


NAN = float("nan")


def con_huecos(tv, clave, ok=None):
    """Serie por turno con NaN donde no hay dato, para que la línea no una turnos no consecutivos."""
    out = []
    for r in tv:
        v = r[clave]
        out.append(v if (v is not None and v > 0 and (ok is None or ok(r))) else NAN)
    return out


def filas_con_datos(tv, claves):
    return [r for r in tv if r["molido"] > 0 or any(r[k] for k in claves)]


# ------------------------------------------------------------- página genérica
class MenuPersistente(QMenu):
    """Menú que no se cierra al marcar/desmarcar una opción (para elegir varios gráficos seguidos)."""

    def mouseReleaseEvent(self, e):
        a = self.actionAt(e.pos())
        if a is not None and a.isCheckable():
            a.trigger()
            return
        super().mouseReleaseEvent(e)


class _Lienzo(Canvas):
    """Lienzo que deja pasar la rueda del ratón al área con desplazamiento."""

    def wheelEvent(self, e):
        e.ignore()


class _Apilado:
    """Mismo trato que un QSplitter (addWidget, setSizes…), pero apilando en una columna con desplazamiento."""

    def __init__(self, vl):
        self.vl = vl
        vl.addStretch(1)

    def addWidget(self, w):
        self.vl.insertWidget(self.vl.count() - 1, w)

    def setSizes(self, *a):
        pass

    def setStretchFactor(self, *a):
        pass


class Pagina(QWidget):
    """Gráfico arriba (con barra de herramientas) y tabla abajo."""

    def __init__(self, alto_fig=5.2, con_fig=True, reparto=(3, 2), estirar_ultima=False):
        super().__init__()
        self.reparto = reparto
        self.estirar_ultima = estirar_ultima
        self._ajustada = False
        lay = QVBoxLayout(self)
        lay.setContentsMargins(6, 6, 6, 6)
        self._apilar = True        # gráficos uno bajo otro, a todo el ancho, con desplazamiento vertical
        self._fijar_alto = True
        self.alto_graf = 360       # píxeles por gráfico en pantalla
        self.fig = None
        if con_fig:
            self.fig = Figure(figsize=(10, alto_fig), constrained_layout=True)
            self.canvas = _Lienzo(self.fig)
            barra = QHBoxLayout()
            barra.setContentsMargins(0, 0, 0, 0)
            barra.addWidget(Toolbar(self.canvas, self), 1)
            self.btn_graf = QToolButton()
            self.btn_graf.setText("Gráficos ▾")
            self.btn_graf.setToolTip("Elegir qué gráficos ver (uno solo, varios, todos o ninguno). Al imprimir se usa esta selección.")
            self.btn_graf.setPopupMode(QToolButton.InstantPopup)
            self.menu_graf = MenuPersistente(self.btn_graf)
            self.btn_graf.setMenu(self.menu_graf)
            barra.addWidget(self.btn_graf)
            lay.addLayout(barra)
            self.scroll = QScrollArea()
            self.scroll.setWidgetResizable(True)
            self.scroll.setFrameShape(QFrame.NoFrame)
            interior = QWidget()
            self._vl = QVBoxLayout(interior)
            self._vl.setContentsMargins(0, 0, 0, 0)
            self._vl.setSpacing(8)
            self._vl.addWidget(self.canvas)
            self.scroll.setWidget(interior)
            lay.addWidget(self.scroll, 1)
            self.split = _Apilado(self._vl)
            self._sel = None          # None = todos; si no, conjunto de claves de gráficos visibles (vacío = ninguno)
            self._grupos = []
        else:
            self.split = QSplitter(Qt.Vertical)
            lay.addWidget(self.split)
        self.tabla = QTableWidget()
        self.tabla.setEditTriggers(QAbstractItemView.NoEditTriggers)
        self.tabla.setAlternatingRowColors(True)
        self.tabla.verticalHeader().setVisible(False)
        self.split.addWidget(self.tabla)
        self.split.setStretchFactor(0, reparto[0])
        self.split.setStretchFactor(1, reparto[1])

    def agregar_tabla(self):
        """Segunda tabla bajo la primera (p. ej. resumen del Pareto y listado de eventos)."""
        t = QTableWidget()
        t.setEditTriggers(QAbstractItemView.NoEditTriggers)
        t.setAlternatingRowColors(True)
        t.verticalHeader().setVisible(False)
        self.split.addWidget(t)
        self.tabla2 = t
        return t

    def ajustar(self):
        if self.fig is None or self._ajustada or self.height() < 200:
            return
        h = self.height()
        if len(self.reparto) == 3:
            a, b, c = self.reparto
            self.split.setSizes([h * a // (a + b + c), h * b // (a + b + c), h * c // (a + b + c)])
        else:
            a, b = self.reparto
            self.split.setSizes([h * a // (a + b), h * b // (a + b)])
        self._ajustada = True

    def llenar(self, cabeceras, filas, colores=None, ancho_col=None, tabla=None, estirar=None):
        t = tabla if tabla is not None else self.tabla
        t.setSortingEnabled(False)
        t.clear()
        t.setColumnCount(len(cabeceras))
        t.setRowCount(len(filas))
        t.setHorizontalHeaderLabels(cabeceras)
        for i, fila in enumerate(filas):
            for j, v in enumerate(fila):
                it = QTableWidgetItem(v if isinstance(v, str) else str(v))
                it.setTextAlignment((Qt.AlignRight if j > 0 and _es_num(v) else Qt.AlignLeft) | Qt.AlignVCenter)
                if colores and colores[i]:
                    bg, fg = FONDO_FILA.get(colores[i], (colores[i], "#000000"))
                    it.setBackground(QColor(bg))
                    it.setForeground(QColor(fg))
                t.setItem(i, j, it)
        t.resizeColumnsToContents()
        t.horizontalHeader().setSectionResizeMode(QHeaderView.Interactive)
        t.horizontalHeader().setStretchLastSection(self.estirar_ultima if estirar is None else estirar)
        if self.fig is not None:       # en la página con desplazamiento, la tabla mide lo que necesita
            t.setFixedHeight(int(min(1000, max(90, t.horizontalHeader().height() + 28 +
                                                len(filas) * t.verticalHeader().defaultSectionSize()))))

    def limpiar(self):
        if self.fig is not None:
            self.fig.clear()
            try:
                self.fig.set_layout_engine("constrained")
            except Exception:
                pass

    # -- selección de gráficos ------------------------------------------------
    @staticmethod
    def _k(titulo):
        """Clave estable del gráfico: no cambia con la unidad (mm/min ↔ g/ton) ni con los números o fechas del título
        (p. ej. «90,5 h en 25 evento(s)» o «entre el 01-12-26 y el 22-12-26»)."""
        t = re.sub(r"\((mm/min|g/ton)\)", "(u)", titulo)
        if re.fullmatch(r"\s*Gráfico \d+\s*", t):
            return t
        return re.sub(r"\d[\d.,:/\-]*", "#", t)

    def _detectar_grupos(self):
        """Agrupa los ejes por posición (un eje gemelo comparte posición con su principal)."""
        grupos = {}
        for ax in self.fig.axes:
            p = ax.get_subplotspec()
            clave = (p.rowspan.start, p.rowspan.stop, p.colspan.start, p.colspan.stop, id(p.get_gridspec())) if p else id(ax)
            grupos.setdefault(clave, []).append(ax)
        res = []
        for i, axs in enumerate(grupos.values(), 1):
            tit = ""
            for ax in axs:
                tit = ax.get_title() or ax.get_title("left") or ax.get_title("right")
                if tit:
                    break
            res.append((tit.strip() or f"Gráfico {i}", axs))
        return res

    def _marcar(self, titulo, marcado):
        todos = [self._k(t) for t, _ in self._grupos]
        cur = set(todos) if self._sel is None else set(self._sel)
        (cur.add if marcado else cur.discard)(self._k(titulo))
        self._sel = None if len(cur) == len(todos) else cur
        self._aplicar_seleccion()
        self._rehacer_menu()
        self.canvas.draw_idle()

    def _mostrar_todos(self):
        self._sel = None
        self._aplicar_seleccion()
        self._rehacer_menu()
        self.canvas.draw_idle()

    def _ninguno(self):
        self._sel = set()
        self._aplicar_seleccion()
        self._rehacer_menu()
        self.canvas.draw_idle()

    def _rehacer_menu(self):
        m = self.menu_graf
        m.clear()
        a = QAction("Mostrar todos", m)
        a.setCheckable(True)
        a.setChecked(self._sel is None)
        a.triggered.connect(lambda _=False: self._mostrar_todos())
        m.addAction(a)
        n = QAction("Deseleccionar todos", m)
        n.setCheckable(True)
        n.setChecked(self._sel is not None and not self._sel)
        n.triggered.connect(lambda _=False: self._ninguno())
        m.addAction(n)
        m.addSeparator()
        for t, _ in self._grupos:
            ac = QAction(t, m)
            ac.setCheckable(True)
            ac.setChecked(self._sel is None or self._k(t) in self._sel)
            ac.triggered.connect(lambda chk=False, t=t, ac=ac: self._marcar(t, ac.isChecked()))
            m.addAction(ac)
        self.btn_graf.setText("Gráficos ▾" if self._sel is None else f"Gráficos ({len(self._sel)}) ▾")

    def seleccion_activa(self):
        return self._sel is not None

    def _aplicar_seleccion(self):
        import math
        fig = self.fig
        if not self._apilar and self._sel is None:
            try:
                fig.set_layout_engine("constrained")
            except Exception:
                pass
            for _, axs in self._grupos:
                for ax in axs:
                    ax.set_visible(True)
                    ax.set_in_layout(True)
            return
        vis = [(t, axs) for t, axs in self._grupos if self._sel is None or self._k(t) in self._sel]
        for t, axs in self._grupos:
            mostrar = self._sel is None or self._k(t) in self._sel
            for ax in axs:
                ax.set_visible(mostrar)
        try:
            fig.set_layout_engine("none")
        except Exception:
            pass
        n = len(vis)
        if self._apilar and self._fijar_alto:
            self.canvas.setFixedHeight(max(n, 1) * self.alto_graf + 6 if n else 80)
        cols = 1 if (self._apilar or n == 1) else 2
        filas = math.ceil(n / cols) if n else 1
        for k, (t, axs) in enumerate(vis):
            r, c = divmod(k, cols)
            w, h = 1 / cols, 1 / filas
            x0, y0 = c * w, 1 - (r + 1) * h
            if self._apilar:
                pos = [x0 + 0.06 * w, y0 + 0.19 * h, 0.89 * w, 0.64 * h]
            else:
                pos = [x0 + 0.075 * w, y0 + 0.17 * h, 0.89 * w - 0.01, 0.70 * h]
            for ax in axs:
                ax.set_position(pos)
                ax.tick_params(axis="x", labelbottom=True) if ax is axs[0] else None
                if ax is axs[0]:
                    ax.tick_params(axis="y", labelleft=True)
            if self._apilar:      # rótulos largos del eje Y (p. ej. barras horizontales): correr el margen izquierdo
                try:
                    rend = fig.canvas.get_renderer()
                    bb = axs[0].yaxis.get_tightbbox(rend)
                    if bb is not None and bb.x0 < 6:
                        ex = (6 - bb.x0) / fig.bbox.width
                        for ax in axs:
                            ax.set_position([pos[0] + ex, pos[1], pos[2] - ex, pos[3]])
                except Exception:
                    pass

    def dibujar(self):
        if self.fig is not None:
            self._grupos = self._detectar_grupos()
            if self._sel:
                claves = {self._k(g) for g, _ in self._grupos}
                self._sel = {t for t in self._sel if t in claves} or None
            self._aplicar_seleccion()
            self._rehacer_menu()
            self.canvas.draw_idle()


def _es_num(v):
    if not isinstance(v, str):
        return True
    s = v.replace(".", "").replace(",", "").replace("-", "").replace("+", "").replace("%", "").strip()
    return s.isdigit()


CAB_DET = ["Área", "Fecha", "Turno", "Inicio", "Fin", "Duración (h)", "Horas contadas (h)", "Causa", "Subcausa", "Coincidencia", "Detalle"]


def _fila_det(e):
    co = f"{fn(e['coincide'], 2)} h ya contadas en molienda" if e["coincide"] > 0.005 else ""
    return (e["area"], fd(e["fecha"]), e["turno"], e["ini"], e["fin"], fn(e["horas"], 2), fn(e["horas_cont"], 2), e["causa"], e.get("subcausa", ""), co, e["detalle"])


COLOR_CAUSA = {"Mecánica": ORANGE, "Eléctrica": YELLOW, "Operacional": BLUE, "Detención programada": "#8a8a85",
               "Ambiental": AQUA, "Suministro / Logística": "#8e6bd1", "Otros": "#c9c8c2"}


def vacio(ax, msg="Sin datos cargados para este gráfico"):
    ax.text(0.5, 0.5, msg, transform=ax.transAxes, ha="center", va="center", color=INK2)
    ax.set_xticks([])
    ax.set_yticks([])
    ax.grid(False)


# ---------------------------------------------------------------- ventana
LIMITE_MB_ARCHIVO = 40          # planillas más pesadas se omiten con aviso
LIMITE_MEMORIA_GB = 3.0         # si la lectura supera esto se aborta ese archivo


def _rss_gb():
    try:
        import resource
        v = resource.getrusage(resource.RUSAGE_SELF).ru_maxrss
        return v / (1024 ** 3 if sys.platform == "darwin" else 1024 ** 2)
    except Exception:
        return 0.0


def _log_carga(txt):
    try:
        d = os.path.join(os.path.expanduser("~"), ".psd_reportabilidad")
        os.makedirs(d, exist_ok=True)
        with open(os.path.join(d, "carga.log"), "a", encoding="utf-8") as fh:
            fh.write(dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S ") + txt + "\n")
    except Exception:
        pass


class _Abortar(BaseException):
    """Se inyecta en el hilo de lectura para cortarla (no es Exception: los try/except de openpyxl no la atrapan)."""


class _HiloCarga(QThread):
    """Lee las planillas en segundo plano para que la ventana no se congele."""
    progreso = Signal(int, str)

    def __init__(self, datos, rutas, parent=None):
        super().__init__(parent)
        self.datos, self.rutas = datos, rutas
        self.ok, self.err = [], []
        self.cancelar = False
        self.tid = None

    def run(self):
        import threading, time
        self.tid = threading.get_ident()
        for i, r in enumerate(self.rutas):
            if self.cancelar:
                break
            nombre = os.path.basename(r)
            self.progreso.emit(i, nombre)
            t0 = time.time()
            try:
                mb = os.path.getsize(r) / 1e6
                if mb > LIMITE_MB_ARCHIVO:
                    raise ValueError(f"pesa {mb:.0f} MB (límite {LIMITE_MB_ARCHIVO} MB); no se leyó")
                _log_carga(f"leyendo {r} ({mb:.1f} MB)")
                self.ok.append((r, self.datos.cargar(r)))
                _log_carga(f"  ok en {time.time() - t0:.1f} s")
            except BaseException as ex:
                self.err.append(f"{nombre}: " + ("lectura cortada por exceso de memoria" if isinstance(ex, _Abortar)
                                                 else (str(ex) or type(ex).__name__)))
                _log_carga(f"  ERROR {type(ex).__name__}: {ex}")


class Ventana(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle(f"PSD · Reportabilidad — Planta Santo Domingo · versión {VERSION}")
        self.resize(1360, 860)
        self.setMinimumSize(520, 380)
        self.setAcceptDrops(True)
        self.datos = core.Datos()
        self.R = None

        central = QWidget()
        self.setCentralWidget(central)
        root = QVBoxLayout(central)

        # barra superior: menú Opciones + «Actualizar desde origen» siempre visible
        top = QHBoxLayout()
        self.btn_opc = QToolButton()
        self.btn_opc.setText("Opciones ▾")
        self.btn_opc.setPopupMode(QToolButton.InstantPopup)
        self.btn_opc.setToolTip("Abrir, exportar, datos compartidos, limpiar, imprimir y versión")
        m = QMenu(self.btn_opc)
        self.btn_opc.setMenu(m)

        def accion(menu, texto, fn_, tip=None):
            ac = menu.addAction(texto)
            ac.triggered.connect(lambda _=False: fn_())
            if tip:
                ac.setToolTip(tip)
                ac.setStatusTip(tip)
            return ac

        mn = m.addMenu("Abrir")
        accion(mn, "Abrir archivos…", self.abrir)
        accion(mn, "Abrir carpeta…", self.abrir_carpeta)
        accion(mn, "Carpetas de origen…", self.configurar_origenes,
               "Defina una vez la carpeta (p. ej. sincronizada con SharePoint) donde está cada tipo de planilla")
        mn = m.addMenu("Exportar")
        accion(mn, "Excel…", self.exportar)
        accion(mn, "Resumen en PDF (elegir contenido)…", self.exportar_pdf,
               "Elija qué pestañas, gráficos y tablas incluir; genera un PDF horizontal")
        accion(mn, "Datos para el visor (iPad / iPhone)…", self.exportar_visor,
               "Genera el archivo que abre el visor web en iPad (completo) e iPhone (resumen)")
        self.btn_ppt = accion(mn, "Exportar presentación (PPTX)…", self.exportar_ppt,
                              "Genera la presentación mensual de KPI de planta del mes seleccionado")
        mn = m.addMenu("Metalurgia")
        self.btn_pend = accion(mn, "Pendientes para metalurgistas…", self.pendientes)
        mn = m.addMenu("Datos compartidos")
        accion(mn, "Carpeta compartida…", self.elegir_carpeta_compartida,
               "Carpeta de SharePoint/OneDrive donde se guardan los últimos datos y el seguimiento")
        accion(mn, "Cargar datos compartidos", lambda: self.cargar_compartidos(True))
        accion(mn, "Generar bases mensuales", self.generar_bases,
               "Reparte lo cargado por mes y crea/actualiza una base por mes en la carpeta compartida")
        accion(mn, "Guardar reportes en carpeta compartida", self.guardar_reportes_compartida,
               "Deja el Excel y la presentación PPTX del mes seleccionado en la carpeta compartida (Reportes/AAAA-MM)")
        m.addSeparator()
        accion(m, "Limpiar", self.limpiar)
        accion(m, "Imprimir / PDF…", self.imprimir, "Imprime la pestaña actual (gráficos y tabla) o la guarda como PDF")
        m.addSeparator()
        accion(m, f"Versión {VERSION}", self.acerca_de, "Acerca de este programa")
        top.addWidget(self.btn_opc)
        b = QPushButton("Actualizar desde origen")
        b.setToolTip("Carga las planillas nuevas o modificadas de las carpetas de origen")
        b.clicked.connect(lambda: self.actualizar_origen(True))
        top.addWidget(b)
        top.addSpacing(14)
        self.lbl_fuentes = QLabel()
        top.addWidget(self.lbl_fuentes, 1)
        root.addWidget(self._barra(top))

        # barra de plan
        pl = QHBoxLayout()
        pl.addWidget(QLabel("<b>Mes</b>"))
        self.cb_mes = QComboBox()
        self.cb_mes.setMinimumWidth(150)
        self.cb_mes.setToolTip("Mes que se está observando")
        self.cb_mes.currentIndexChanged.connect(self._cambio_mes)
        pl.addWidget(self.cb_mes)
        pl.addSpacing(12)
        self.lbl_plan = QLabel("<b>Plan del mes</b>")
        pl.addWidget(self.lbl_plan)
        self.planes = {}               # "AAAA-MM" -> plan de ese mes
        self._cargando_plan = False
        self.sp = {}
        for clave, rot, vmin, vmax, dec, val, suf in (
                ("molienda", "Molienda", 0, 200000, 0, 21300, " t"),
                ("ley", "Ley cabeza", 0, 10, 2, 1.14, " %"),
                ("rec", "Recuperación", 0, 100, 1, 77, " %"),
                ("ley_conc", "Ley concentrado", 0, 40, 1, 23, " %"),
                ("rec_in_min", "Rec. Cu insoluble: desde", 0, 100, 1, 0, " %"),
                ("rec_in_max", "hasta", 0, 100, 1, 0, " %")):
            pl.addWidget(QLabel(rot))
            s = QDoubleSpinBox()
            s.setRange(vmin, vmax)
            s.setDecimals(dec)
            if clave.startswith("rec_in"):
                s.setSpecialValueText("—")
                s.setToolTip("Plan mensual de recuperación del Cu insoluble (CuT − CuS). Rango: desde–hasta. "
                             "Valor exacto: use solo uno de los dos (o el mismo en ambos). «—» = sin plan")
            s.setValue(val)
            s.setSuffix(suf)
            s.setGroupSeparatorShown(True)
            s.valueChanged.connect(self._plan_editado)
            pl.addWidget(s)
            self.sp[clave] = s
        pl.addWidget(QLabel("Días del mes"))
        s = QSpinBox()
        s.setRange(28, 31)
        s.setValue(30)
        s.valueChanged.connect(self._plan_editado)
        pl.addWidget(s)
        self.sp["dias"] = s
        pl.addStretch(1)
        root.addWidget(self._barra(pl))

        # pestañas
        self.tabs = QTabWidget()
        root.addWidget(self.tabs, 1)
        self.p = {}
        for clave, titulo, kw in (
                ("resumen", "Resumen", {"alto_fig": 3.4, "reparto": (2, 3), "estirar_ultima": True}), ("oper", "Operación", {"alto_fig": 6.2}), ("agua", "Agua de mar", {"alto_fig": 12.0, "reparto": (4, 2, 2)}),
                ("recep", "Recepción", {"alto_fig": 6.2}), ("lotes", "Lotes", {"alto_fig": 3.6, "reparto": (2, 3), "estirar_ultima": True}),
                ("acopio", "Acopio", {"alto_fig": 6.2}),
                ("leyes", "Leyes", {"alto_fig": 6.2}), ("rec", "Recuperación", {}),
                ("filt", "Filtrado", {"alto_fig": 8.4}), ("p80", "P80", {"alto_fig": 6.2}),
                ("reac", "Reactivos", {"alto_fig": 10.0}),
                ("det", "Detenciones", {"con_fig": False, "estirar_ultima": True}),
                ("par", "Pareto detenciones", {"alto_fig": 8.6, "reparto": (4, 2, 3), "estirar_ultima": True}),
                ("conc", "Conciliación", {"con_fig": False, "estirar_ultima": True}),
                ("comp", "Comparación de meses", {"alto_fig": 6.4, "reparto": (3, 2)})):
            pg = Pagina(**kw)
            self.p[clave] = pg
            self.tabs.addTab(pg, titulo)
        self.cb_reac_u = QComboBox()
        self.cb_reac_u.addItems(["mm/min (como se reporta)", "g/ton (g de reactivo por t molida)"])
        self.cb_reac_u.setToolTip("g/ton = flujo (mm/min = cc/min) × g/cc × 60 × horas de molino del turno / toneladas molidas del turno.\n"
                                  + "\n".join(f"{k}: {v[0]} g/cc — {v[1]}" for k, v in core.REAC_G_POR_CC.items()))
        self.cb_reac_u.currentIndexChanged.connect(lambda _: self.pg_reac(self.R) if getattr(self, "R", None) else None)
        fila_r = QHBoxLayout()
        fila_r.setContentsMargins(6, 4, 6, 0)
        fila_r.addWidget(QLabel("<b>Reactivos en</b>"))
        fila_r.addWidget(self.cb_reac_u)
        fila_r.addStretch(1)
        self.p["reac"].layout().insertLayout(0, fila_r)
        self.p["agua"].agregar_tabla()
        fila_a = QHBoxLayout()
        fila_a.setContentsMargins(6, 4, 6, 0)
        fila_a.addWidget(QLabel("<b>Sólidos alimentación flotación Rougher (Marcy)</b> — balance semanal:"))
        self.sp_sol = []
        for rot, val in zip(("mín", "medio", "máx"), core.SOLIDOS_FLOT):
            fila_a.addWidget(QLabel(rot))
            sp_ = QDoubleSpinBox()
            sp_.setRange(15, 70)
            sp_.setDecimals(1)
            sp_.setSingleStep(0.5)
            sp_.setSuffix(" %")
            sp_.setValue(val * 100)
            sp_.setToolTip("% de sólidos en masa. Rango medido en Marcy: 34–37 %. Recuperada máxima con el mínimo, mínima con el máximo.")
            sp_.valueChanged.connect(lambda _: self.pg_agua(self.R) if getattr(self, "R", None) else None)
            fila_a.addWidget(sp_)
            self.sp_sol.append(sp_)
        fila_a.addStretch(1)
        self.p["agua"].layout().insertLayout(0, fila_a)
        self.cb_rec = QComboBox()
        self.cb_rec.addItems(["Día (mes en curso)", "Semana", "Mes"])
        self.cb_rec.currentIndexChanged.connect(lambda _: self.pg_recep(self.R) if getattr(self, "R", None) else None)
        fila = QHBoxLayout()
        fila.setContentsMargins(6, 4, 6, 0)
        fila.addWidget(QLabel("<b>Ver recepción por</b>"))
        fila.addWidget(self.cb_rec)
        fila.addStretch(1)
        self.p["recep"].layout().insertLayout(0, fila)
        # filtros de las pestañas de detenciones: área y duración mínima
        self.p["par"].agregar_tabla()
        self.f_det = {}
        for clave, minimo in (("det", 0.0), ("par", 1.0)):
            cb = QComboBox()
            cb.addItems(["Molienda y flotación", "Molienda", "Flotación"])
            sp = QDoubleSpinBox()
            sp.setRange(0.0, 24.0)
            sp.setDecimals(2)
            sp.setSingleStep(0.25)
            sp.setValue(minimo)
            sp.setSuffix(" h")
            self.f_det[clave] = (cb, sp)
            cb.currentIndexChanged.connect(lambda _: self._refrescar_det())
            sp.valueChanged.connect(lambda _: self._refrescar_det())
            fl = QHBoxLayout()
            fl.setContentsMargins(6, 4, 6, 0)
            fl.addWidget(QLabel("<b>Área</b>"))
            fl.addWidget(cb)
            fl.addSpacing(12)
            fl.addWidget(QLabel("<b>Duración mínima por evento</b>"))
            fl.addWidget(sp)
            fl.addStretch(1)
            self.p[clave].layout().insertLayout(0, fl)
        self.tabs.currentChanged.connect(lambda _: self._ajustar_actual())
        self.tabs.currentChanged.connect(lambda _: self._comp_si_visible())
        self._comp_sucio = True
        self.lbl_cob = QLabel()
        self.lbl_cob.setWordWrap(True)
        self.lbl_cob.setContentsMargins(6, 6, 6, 6)
        self.p["conc"].layout().insertWidget(0, self.lbl_cob)
        self._mes_manual = False
        self._leer_planes_local()
        self.refrescar()
        QTimer.singleShot(600, self._auto_compartidos)

    def _barra(self, lay):
        """Envuelve una fila de controles en un área con desplazamiento horizontal: la ventana puede achicarse libremente."""
        from PySide6.QtWidgets import QScrollArea, QFrame
        cont = QWidget()
        cont.setLayout(lay)
        lay.setContentsMargins(0, 0, 0, 0)
        sa = QScrollArea()
        sa.setWidget(cont)
        sa.setWidgetResizable(True)
        sa.setFrameShape(QFrame.NoFrame)
        sa.setVerticalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        sa.setHorizontalScrollBarPolicy(Qt.ScrollBarAsNeeded)
        sa.setMinimumWidth(200)
        sa.setFixedHeight(cont.sizeHint().height() + 14)
        return sa

    def _ajustar_actual(self):
        pg = self.tabs.currentWidget()
        if isinstance(pg, Pagina):
            pg.ajustar()

    def showEvent(self, e):
        super().showEvent(e)
        QTimer.singleShot(0, self._ajustar_actual)

    # -- archivos -------------------------------------------------------------
    def dragEnterEvent(self, e):
        if e.mimeData().hasUrls():
            e.acceptProposedAction()

    def dropEvent(self, e):
        self.cargar([u.toLocalFile() for u in e.mimeData().urls()])

    def abrir(self):
        rutas, _ = QFileDialog.getOpenFileNames(self, "Seleccione las planillas", "", "Excel (*.xlsx *.xlsm)")
        if rutas:
            self.cargar(rutas)

    def abrir_carpeta(self):
        c = QFileDialog.getExistingDirectory(self, "Seleccione la carpeta con las planillas")
        if c:
            self.cargar([os.path.join(c, f) for f in sorted(os.listdir(c))
                         if f.lower().endswith((".xlsx", ".xlsm")) and not f.startswith("~$")])

    # -- Carpetas de origen (una por tipo de planilla) --------------------------
    def _origenes(self):
        import json
        try:
            o = json.loads(str(self._c().value("origenes", "{}")) or "{}")
        except Exception:
            o = {}
        return {t: c for t, c in o.items() if t in core.NOMBRES and c}

    def configurar_origenes(self):
        import json
        from PySide6.QtWidgets import QDialog, QGridLayout, QLineEdit, QDialogButtonBox
        dlg = QDialog(self)
        dlg.setWindowTitle("Carpetas de origen")
        dlg.resize(760, 300)
        v = QVBoxLayout(dlg)
        v.addWidget(QLabel(
            "Indique la carpeta donde está cada tipo de planilla (puede ser una carpeta de SharePoint sincronizada con OneDrive).\n"
            "Log y Recepción: se usa el archivo más reciente. Jefe de Turno, Control de Muestras, P80 y Filtrado: se leen todos los "
            "archivos de la carpeta (un mes por archivo, o varios).\n"
            "Se buscan también en todas las subcarpetas (se omiten «Borrado», los archivos de más de 200 días y los no "
            "descargados de OneDrive).\nPuede indicar la misma carpeta raíz en todos los tipos: cada planilla se reconoce por su contenido."))
        g = QGridLayout()
        v.addLayout(g)
        act = self._origenes()
        edits = {}
        for i, (t, nombre) in enumerate(core.NOMBRES.items()):
            g.addWidget(QLabel(nombre), i, 0)
            e = QLineEdit(act.get(t, ""))
            e.setPlaceholderText("(sin definir)")
            g.addWidget(e, i, 1)
            edits[t] = e
            b = QPushButton("Examinar…")

            def elegir(_=False, e=e, nombre=nombre):
                d = QFileDialog.getExistingDirectory(self, f"Carpeta de {nombre}", e.text() or os.path.expanduser("~"))
                if d:
                    e.setText(d)
            b.clicked.connect(elegir)
            g.addWidget(b, i, 2)
        bb = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        bb.accepted.connect(dlg.accept)
        bb.rejected.connect(dlg.reject)
        v.addWidget(bb)
        if dlg.exec() != QDialog.Accepted:
            return
        nuevo = {t: e.text().strip() for t, e in edits.items() if e.text().strip()}
        self._c().setValue("origenes", json.dumps(nuevo))
        self.__dict__["_vistos"] = {}
        if nuevo and QMessageBox.question(self, "Carpetas de origen", "Guardado. ¿Cargar ahora las planillas de esas carpetas?") == QMessageBox.Yes:
            self.actualizar_origen(True)

    @staticmethod
    def _planillas_de(carpeta, dias=200):
        """Planillas .xlsx/.xlsm de la carpeta y TODAS sus subcarpetas, de la más reciente a la más antigua.
        Se omiten carpetas ocultas o «Borrado», archivos temporales, los modificados hace más de `dias` días y los
        que están solo en la nube (no descargados: abrirlos los bajaría uno por uno)."""
        import time
        limite = time.time() - dias * 86400
        out = []
        for raiz, subs, archivos in os.walk(carpeta):
            subs[:] = [d for d in subs if not d.startswith(".") and d.lower() not in ("borrado", "papelera", "__macosx")]
            for f in archivos:
                if not f.lower().endswith((".xlsx", ".xlsm")) or f.startswith(("~$", ".")):
                    continue
                r = os.path.join(raiz, f)
                try:
                    st = os.stat(r)
                except OSError:
                    continue
                if st.st_mtime < limite or (st.st_size > 0 and getattr(st, "st_blocks", 1) == 0):
                    continue
                out.append((st.st_mtime, r))
        return [r for _m, r in sorted(out, reverse=True)]

    def actualizar_origen(self, avisar=True):
        org = self._origenes()
        if not org:
            if avisar:
                QMessageBox.information(self, "Carpetas de origen", "Primero defina las carpetas con «Carpetas de origen…».")
            return False
        vistos = self.__dict__.setdefault("_vistos", {})
        problemas, pendientes = [], []          # pendientes: (ruta, tipo esperado, mtime)
        QApplication.setOverrideCursor(Qt.WaitCursor)
        try:
            for tipo, carpeta in org.items():
                if not os.path.isdir(carpeta):
                    problemas.append(f"{core.NOMBRES[tipo]}: la carpeta no existe o no está disponible ({carpeta})")
                    continue
                fs = self._planillas_de(carpeta)
                tipos = self.__dict__.setdefault("_tipos", {})      # (ruta, mtime) -> tipo | None: no reabrir lo ya clasificado
                elegidos, revisados = [], 0
                for r in fs:
                    mt = os.path.getmtime(r)
                    if vistos.get(r) == mt:
                        if tipo not in core.MENSUALES:
                            break                      # el más reciente ya está cargado
                        continue
                    if (r, mt) in tipos:
                        t = tipos[(r, mt)]
                    else:
                        revisados += 1
                        if revisados > 150:
                            problemas.append(f"{core.NOMBRES[tipo]}: demasiadas planillas bajo la carpeta; se revisaron las 150 más recientes")
                            break
                        try:
                            t, _h = core.tipo_de_archivo(r)   # apertura liviana
                        except Exception as ex:
                            tipos[(r, mt)] = None
                            problemas.append(f"{os.path.basename(r)}: no se pudo abrir ({ex})")
                            continue
                        tipos[(r, mt)] = t
                    if t != tipo:
                        continue                           # no es de este tipo: se ignora sin leerla
                    elegidos.append((r, tipo, mt))
                    if tipo not in core.MENSUALES:
                        break                              # Log / Recepción: solo la más reciente
                if not elegidos and not any(vistos.get(r) for r in fs):
                    problemas.append(f"{core.NOMBRES[tipo]}: no hay planillas de este tipo en {carpeta}")
                pendientes += sorted(elegidos, key=lambda x: x[2])
        finally:
            QApplication.restoreOverrideCursor()
        if len(pendientes) > 25 and avisar and QMessageBox.question(
                self, "Carpetas de origen",
                f"Hay {len(pendientes)} planillas por leer; puede tardar varios minutos. ¿Continuar?") != QMessageBox.Yes:
            return True
        cargados, errores = self._leer([p[0] for p in pendientes], "Leyendo planillas de las carpetas de origen…")
        ok = {r for r, _ in cargados}
        for r, _t, mt in pendientes:
            if r in ok:
                vistos[r] = mt
        problemas += errores
        nuevos = len(cargados)
        self._comp_sucio = True
        self.refrescar()
        if problemas and avisar:
            QMessageBox.warning(self, "Carpetas de origen", "\n".join(problemas))
        if cargados:
            self.publicar(cargados)
        self.statusBar().showMessage(
            f"Origen: {nuevos} planilla(s) nueva(s) o modificada(s) cargada(s)" if nuevos else "Origen: sin cambios desde la última carga")
        return bool(org)

    # -- Datos compartidos ---------------------------------------------------
    def carpeta_compartida(self):
        cfg = self.__dict__.setdefault("_cfg", QSettings("LuxMinerals", "PSD_Reportabilidad", self))
        return str(cfg.value("carpeta_seguimiento", "")) or None

    def elegir_carpeta_compartida(self):
        cfg = self.__dict__.setdefault("_cfg", QSettings("LuxMinerals", "PSD_Reportabilidad", self))
        d = QFileDialog.getExistingDirectory(
            self, "Carpeta compartida (biblioteca de SharePoint sincronizada con OneDrive)",
            self.carpeta_compartida() or os.path.expanduser("~"))
        if not d:
            return
        cfg.setValue("carpeta_seguimiento", d)
        if core.datos_compartidos(d):
            self.cargar_compartidos(True)
        else:
            QMessageBox.information(self, "Carpeta compartida",
                                    "Carpeta configurada. Aún no hay datos publicados: al cargar planillas "
                                    "se publicarán aquí para que los demás usuarios las vean.")

    def cargar_compartidos(self, avisar=False):
        carpeta = self.carpeta_compartida()
        if not carpeta:
            if avisar:
                QMessageBox.information(self, "Datos compartidos",
                                        "Primero elija la carpeta compartida (botón «Carpeta compartida…»).")
            return
        comp = {t: v for t, v in core.datos_compartidos(carpeta).items() if t not in core.MENSUALES}
        bases = core.bases_compartidas(carpeta)
        if not comp and not bases:
            if avisar:
                QMessageBox.information(self, "Datos compartidos", "La carpeta no tiene datos publicados todavía.")
            return
        self.cargar([r for r, _ in comp.values()], publicar=False)
        for tipo, (_, m) in comp.items():  # mostrar el nombre original del archivo
            if tipo in self.datos.fuentes:
                self.datos.fuentes[tipo] = f"{m.get('archivo', tipo)} (compartido)"
        planes, metas = core.cargar_bases(self.datos, carpeta)
        if planes:
            self.planes.update(planes)
            self._guardar_planes_local()
        self._comp_sucio = True
        self.refrescar()
        todas = [m for _, m in comp.values()] + [m for _, m in metas]
        ult = max(todas, key=lambda x: x.get("cargado", ""), default={})
        c = ult.get("cargado", "")
        self.statusBar().showMessage(
            f"Datos compartidos cargados ({len(bases)} meses con base). Última carga: {ult.get('por', '?')} · "
            f"{c[8:10]}-{c[5:7]}-{c[2:4]} {c[11:16]}")

    def _auto_compartidos(self):
        if not self.datos.fuentes and self._origenes():
            self.actualizar_origen(False)      # primero las carpetas de origen propias
            return
        if not self.datos.fuentes and self.carpeta_compartida():
            self.cargar_compartidos(False)

    def publicar(self, cargados):
        carpeta = self.carpeta_compartida()
        if not carpeta or not cargados:
            return
        pub = []
        for ruta, tipo in cargados:
            try:
                if tipo in core.MENSUALES:   # una base por mes: se reparte el archivo por fecha
                    ms = core.publicar_bases(self.datos, carpeta, tipo, os.path.basename(ruta), self.planes,
                                             self.datos.ult_meses.get(tipo))
                    if ms:
                        pub.append(f"{core.NOMBRES[tipo]} ({len(ms)} mes{'es' if len(ms) != 1 else ''})")
                    continue
                est, ex = core.publicar_datos(carpeta, ruta, tipo)
                if est == "mas_nuevo":
                    c = ex.get("cargado", "")
                    r = QMessageBox.question(
                        self, "Datos compartidos",
                        f"Lo compartido de «{core.NOMBRES[tipo]}» es MÁS RECIENTE que este archivo "
                        f"({ex.get('archivo')}, cargado por {ex.get('por')} el {c[8:10]}-{c[5:7]}-{c[2:4]}).\n\n"
                        "¿Reemplazar los datos compartidos con el archivo que acaba de abrir?")
                    if r == QMessageBox.Yes:
                        est, _ = core.publicar_datos(carpeta, ruta, tipo, forzar=True)
                if est == "publicado":
                    pub.append(core.NOMBRES[tipo])
            except Exception as ex:
                QMessageBox.warning(self, "Datos compartidos", f"No se pudo publicar {os.path.basename(ruta)}:\n{ex}")
        if pub:
            self.statusBar().showMessage("Publicado en la carpeta compartida: " + ", ".join(pub))

    def _leer(self, rutas, titulo="Leyendo planillas…"):
        """Carga `rutas` en segundo plano con barra de progreso. Devuelve (cargados, errores)."""
        import ctypes
        from PySide6.QtWidgets import QProgressDialog
        if not rutas:
            return [], []
        hilo = _HiloCarga(self.datos, rutas, self)
        dlg = QProgressDialog(titulo, "Cancelar", 0, len(rutas), self)
        dlg.setWindowTitle("Cargando")
        dlg.setWindowModality(Qt.WindowModal)
        dlg.setMinimumDuration(400)
        dlg.setMinimumWidth(460)
        bucle = QEventLoop()

        def avance(i, nombre):
            dlg.setValue(i)
            dlg.setLabelText(f"{titulo}\n{i + 1} de {len(rutas)}: {nombre}")

        def cancelar():
            hilo.cancelar = True

        excedida = []

        def vigilar():                      # hilo vigilante (no depende del bucle de Qt)
            import time
            while hilo.isRunning() and not excedida:
                if hilo.tid and _rss_gb() > LIMITE_MEMORIA_GB:
                    excedida.append(1)      # corta la lectura del archivo en curso
                    ctypes.pythonapi.PyThreadState_SetAsyncExc(ctypes.c_ulong(hilo.tid), ctypes.py_object(_Abortar))
                time.sleep(0.25)

        hilo.progreso.connect(avance)
        hilo.finished.connect(bucle.quit)
        dlg.canceled.connect(cancelar)
        import threading
        hilo.start()
        threading.Thread(target=vigilar, daemon=True).start()
        bucle.exec()
        hilo.wait()
        dlg.close()
        errores = list(hilo.err)
        if excedida:
            errores.append("Se cortó la lectura porque el programa superó "
                           f"{LIMITE_MEMORIA_GB:.1f} GB de memoria; revise el último archivo (ver ~/.psd_reportabilidad/carga.log).")
        return hilo.ok, errores

    def cargar(self, rutas, publicar=True):
        rutas = [r for r in rutas if r.lower().endswith((".xlsx", ".xlsm"))]
        cargados, errores = self._leer(rutas)
        self.refrescar()
        if errores:
            QMessageBox.warning(self, "Archivos no cargados", "\n".join(errores))
        if publicar:
            self.publicar(cargados)

    def limpiar(self):
        self.__dict__["_vistos"] = {}
        self.datos = core.Datos()
        self._mes_manual = False
        self._comp_sucio = True
        self.refrescar()

    # -- meses y plan por mes ---------------------------------------------------
    def _c(self):
        return self.__dict__.setdefault("_cfg", QSettings("LuxMinerals", "PSD_Reportabilidad", self))

    def _leer_planes_local(self):
        import json
        try:
            self.planes = json.loads(str(self._c().value("planes_mes", "{}")) or "{}")
        except Exception:
            self.planes = {}

    def _guardar_planes_local(self):
        import json
        self._c().setValue("planes_mes", json.dumps(self.planes))

    def plan_de(self, ym):
        """Plan guardado del mes; si no tiene, hereda el del mes anterior con plan (sin guardarlo)."""
        import calendar
        k = core.clave_mes(ym)

        def lim(p):
            p = dict(p)
            if "rec_in" in p:                     # formato anterior: un solo valor
                v = p.pop("rec_in")
                p.setdefault("rec_in_min", v)
                p.setdefault("rec_in_max", v)
            return p
        if k in self.planes:
            return dict(core.PLAN_DEFECTO, **lim(self.planes[k]))
        prev = [m for m in self.planes if m < k]
        p = dict(core.PLAN_DEFECTO, **(lim(self.planes[max(prev)]) if prev else {}))
        p["rec_in_min"] = p["rec_in_max"] = 0.0    # el plan del insoluble no se hereda: se define cada mes
        p["dias"] = calendar.monthrange(*ym)[1]
        return p

    def _poner_plan_ui(self, ym):
        self._cargando_plan = True
        try:
            p = self.plan_de(ym) if ym else dict(core.PLAN_DEFECTO)
            for k, sp in self.sp.items():
                sp.blockSignals(True)
                sp.setValue(p[k])
                sp.blockSignals(False)
            self.lbl_plan.setText(f"<b>Plan de {core.nombre_mes(ym)}</b>" if ym else "<b>Plan del mes</b>")
        finally:
            self._cargando_plan = False

    def _sync_mes(self):
        d = self.datos
        meses = d.meses_disponibles()
        if not getattr(self, "_mes_manual", False) or d.mes_sel not in meses:
            self._mes_manual = False
            d.mes_sel = None
            d.consolidar()
            objetivo = d.mes if d.mes in meses else (meses[-1] if meses else None)
        else:
            objetivo = d.mes_sel
        d.mes_sel = objetivo if self._mes_manual else None
        cb = self.cb_mes
        cb.blockSignals(True)
        if [cb.itemData(i) for i in range(cb.count())] != meses:
            cb.clear()
            for m in meses:
                cb.addItem(core.nombre_mes(m).capitalize(), m)
        if objetivo is not None:
            cb.setCurrentIndex(meses.index(objetivo))
        cb.setEnabled(bool(meses))
        cb.blockSignals(False)
        if objetivo != getattr(self, "_mes_ui", "x"):
            self._mes_ui = objetivo
            self._poner_plan_ui(objetivo)

    def _cambio_mes(self, _i):
        ym = self.cb_mes.currentData()
        if ym is None:
            return
        self._mes_manual = True
        self.datos.mes_sel = ym
        self._mes_ui = ym
        self._poner_plan_ui(ym)
        self.refrescar()

    def _plan_editado(self, *_):
        if not hasattr(self, "p") or self._cargando_plan:
            return
        ym = self.cb_mes.currentData()
        if ym is not None:
            self.planes[core.clave_mes(ym)] = self.plan()
            self._guardar_planes_local()
            carpeta = self.carpeta_compartida()
            if carpeta:
                t = self.__dict__.get("_t_plan")
                if t is None:
                    t = self._t_plan = QTimer(self)
                    t.setSingleShot(True)
                    t.timeout.connect(self._publicar_plan)
                self._plan_pend = ym
                t.start(900)
        self.refrescar()

    def _publicar_plan(self):
        carpeta, ym = self.carpeta_compartida(), self.__dict__.get("_plan_pend")
        if carpeta and ym:
            try:
                core.guardar_plan_base(carpeta, ym, self.planes[core.clave_mes(ym)])
            except Exception as ex:
                self.statusBar().showMessage(f"No se pudo guardar el plan en la carpeta compartida: {ex}")

    def generar_bases(self):
        carpeta = self.carpeta_compartida()
        if not carpeta:
            self.elegir_carpeta_compartida()
            carpeta = self.carpeta_compartida()
            if not carpeta:
                return
        d = self.datos
        tipos = [t for t in core.MENSUALES if t in d.fuentes]
        if not tipos:
            QMessageBox.information(self, "Bases mensuales",
                                    "Aún no hay datos cargados (Jefe de Turno, Control de Muestras, P80 o Filtrado).")
            return
        meses = set()
        try:
            for t in tipos:
                nombre = d.fuentes[t].replace(" (compartido)", "")
                meses |= set(core.publicar_bases(d, carpeta, t, nombre, self.planes))
        except Exception as ex:
            QMessageBox.warning(self, "Bases mensuales", f"No se pudieron generar las bases:\n{ex}")
            return
        QMessageBox.information(
            self, "Bases mensuales",
            f"Se generó/actualizó una base por mes en la carpeta compartida ({len(meses)} meses):\n" +
            ", ".join(core.clave_mes(m) for m in sorted(meses)))

    # -- refresco general -------------------------------------------------------
    def plan(self):
        return dict(molienda=self.sp["molienda"].value(), ley=self.sp["ley"].value(),
                    rec=self.sp["rec"].value(), ley_conc=self.sp["ley_conc"].value(), rec_in_min=self.sp["rec_in_min"].value(), rec_in_max=self.sp["rec_in_max"].value(),
                    dias=self.sp["dias"].value())

    def refrescar(self, *_):
        if not hasattr(self, "p"):
            return
        d = self.datos
        self._sync_mes()
        partes = []
        for k, nombre in core.NOMBRES.items():
            partes.append(f"<span style='color:{'#4ade80' if k in d.fuentes else '#8a8984'}'>"
                          f"{'●' if k in d.fuentes else '○'} {nombre}</span>")
        self.lbl_fuentes.setText("&nbsp;&nbsp;".join(partes))
        self.R = core.calcular(d, self.plan())
        R = self.R
        for fn_ in (self.pg_resumen, self.pg_oper, self.pg_agua, self.pg_recep, self.pg_lotes, self.pg_acopio, self.pg_leyes, self.pg_rec,
                    self.pg_filt, self.pg_p80, self.pg_reac, self.pg_det, self.pg_par, self.pg_conc):
            fn_(R)
        self._comp_sucio = True
        self._comp_si_visible()

    def _comp_si_visible(self):
        if self.tabs.currentWidget() is self.p["comp"] and self._comp_sucio and self.datos.meses_disponibles():
            self._comp_sucio = False
            self.pg_comp()
        elif self.tabs.currentWidget() is self.p["comp"] and not self.datos.meses_disponibles():
            self.pg_comp()

    def pg_comp(self, *_):
        pg, d = self.p["comp"], self.datos
        pg.limpiar()
        meses = d.meses_disponibles()
        sel = d.mes_sel
        filas, datos = [], []
        av = lambda real, plan_: real / plan_ * 100 if (plan_ and real is not None) else None
        try:
            for ym in meses:
                d.mes_sel = ym
                Rm = core.calcular(d, self.plan_de(ym))
                K, pl = Rm.K, Rm.plan
                hay_m = K["molido"] > 0
                rg = core.rango_plan_in(pl)
                datos.append(dict(
                    mes=core.MESES[ym[1] - 1] + "-" + str(ym[0])[2:],
                    molido=K["molido"] if hay_m else None, p_molido=pl["molienda"],
                    dry=K["dry"] or None, p_dry=K["dmt_plan"],
                    cu=K["cu_filt"] or None, p_cu=K["cu_plan"],
                    cab=K["cab"], cab_in=K["cab_in"],
                    rec=K["rec_bm"], rec_in=K["rec_in_bm"], p_rec=pl["rec"], p_rec_in=rg))
                filas.append((core.nombre_mes(ym).capitalize(), f"{K['dias_transc']} de {pl['dias']}",
                              fn(K["molido"], 0) if hay_m else "", fn(pl["molienda"], 0), fn(av(K["molido"], pl["molienda"]), 1, " %") if hay_m else "",
                              fn(K["cab"], 3), fn(pl["ley"], 2),
                              fn(K["dry"], 1) if K["dry"] else "", fn(K["dmt_plan"], 1), fn(av(K["dry"], K["dmt_plan"]), 1, " %") if K["dry"] else "",
                              fn(K["conc"], 2), fn(pl["ley_conc"], 1),
                              fn(K["cu_filt"], 1) if K["cu_filt"] else "", fn(K["cu_plan"], 1), fn(av(K["cu_filt"], K["cu_plan"]), 1, " %") if K["cu_filt"] else "",
                              fn(K["rec_bm"], 1), fn(K["rec_leyes"], 1), fn(pl["rec"], 1), fn(K["rec_in_bm"], 1),
                              core.texto_plan_in(pl)))
        finally:
            d.mes_sel = sel
            d.consolidar()
        pg.llenar(["Mes", "Días con registro", "Molienda (t)", "Plan molienda", "Avance", "Ley cab. CuT %", "Plan ley cab.",
                   "Conc. seco (DMT)", "Plan DMT", "Avance", "Ley conc. filtrado %", "Plan ley conc.",
                   "Cu fino filtrado (t)", "Plan Cu fino", "Avance", "Rec. balance %", "Rec. leyes %", "Plan rec. %", "Rec. Cu insoluble (balance) %", "Plan rec. Cu insoluble %"], filas)
        if not datos:
            vacio(pg.fig.add_subplot(111), "Cargue datos de uno o más meses para compararlos")
            pg.dibujar()
            return
        import numpy as np
        gs = pg.fig.add_gridspec(2, 6)
        paneles = [pg.fig.add_subplot(gs[0, 0:2]), pg.fig.add_subplot(gs[0, 2:4]), pg.fig.add_subplot(gs[0, 4:6]),
                   pg.fig.add_subplot(gs[1, 0:3]), pg.fig.add_subplot(gs[1, 3:6])]
        x = np.arange(len(datos))
        nombres = [r["mes"] for r in datos]
        etiquetar = len(datos) <= 10

        def barras(ax, claves, colores, etiquetas, titulo, dec, ylab=None, planes=None, ymin=None):
            n = len(claves)
            w = 0.8 / n
            for k, (cl, col, et) in enumerate(zip(claves, colores, etiquetas)):
                xs = x + (k - (n - 1) / 2) * w
                vals = [r[cl] for r in datos]
                ax.bar(xs, [v or 0 for v in vals], w * 0.92, color=col, label=et if n > 1 else None)
                if etiquetar:
                    for xi, v in zip(xs, vals):
                        if v:
                            ax.text(xi, v, f"{v:,.{dec}f}".replace(",", " ").replace(".", ","), ha="center", va="bottom",
                                    fontsize=6.5, color=INK2)
                if planes and planes[k]:
                    for xi, r in zip(xs, datos):
                        p = r[planes[k]]
                        if p and r[cl]:          # el plan solo se marca en meses con dato real
                            ax.hlines(p, xi - w * 0.46, xi + w * 0.46, color=PLAN, lw=1.6)
            ax.set_xticks(x)
            ax.set_xticklabels(nombres, fontsize=8)
            ax.set_title(titulo, fontsize=9)
            if ylab:
                ax.set_ylabel(ylab, fontsize=8)
            if ymin is not None:
                ax.set_ylim(bottom=ymin)
            ax.grid(axis="x", visible=False)
            if n > 1:
                ax.legend(fontsize=7.5, loc="upper left", ncol=2)

        barras(paneles[0], ["molido"], [BLUE], ["Molienda"], "Molienda (t)", 0, planes=["p_molido"])
        barras(paneles[1], ["dry"], [ORANGE], ["Concentrado seco"], "Concentrado seco producido (DMT)", 0, planes=["p_dry"])
        barras(paneles[2], ["cu"], [AQUA], ["Cu fino"], "Cu fino filtrado (t)", 0, planes=["p_cu"])
        barras(paneles[3], ["cab", "cab_in"], [C_REC, ORANGE], ["CuT", "Cu insoluble"],
               "Ley de alimentación a molienda (%)", 2)
        barras(paneles[4], ["rec", "rec_in"], [C_REC, ORANGE], ["CuT", "Cu insoluble"],
               "Recuperación por balance de masa (%)", 1, planes=["p_rec", None], ymin=50)
        # plan de recuperación del insoluble (rango o valor exacto) sobre sus barras
        w = 0.4
        for xi, r in zip(x, datos):
            rg = r["p_rec_in"]
            if rg and r["rec_in"]:
                if rg[0] == rg[1]:
                    paneles[4].hlines(rg[0], xi, xi + w * 0.92, color=PLAN, lw=1.6)
                else:
                    paneles[4].fill_between([xi, xi + w * 0.92], rg[0], rg[1], color=PLAN, alpha=0.35, lw=0)
        paneles[4].plot([], [], color=PLAN, lw=1.6, label="Plan")
        paneles[4].legend(fontsize=7.5, loc="upper left", ncol=3)
        pg.fig.suptitle("Comparación de meses  ·  marca gris = plan de cada mes", fontsize=9, color=INK2)
        pg.dibujar()

    # turnos con datos hasta el último día registrado
    def turnos_vis(self, R):
        u = R.K["ultimo_dia"]
        return [r for r in R.turnos if u and r["fecha"] <= u]

    def dias_vis(self, R):
        u = R.K["ultimo_dia"]
        return [r for r in R.dias if u and r["fecha"] <= u]

    # -- Resumen --------------------------------------------------------------
    @staticmethod
    def _nota_bm_excl(K):
        if not K.get("bm_excl_n"):
            return ""
        return (f" · se excluyen {K['bm_excl_n']} lotes ({fn(K['bm_excl_cu'], 1)} t Cu) filtrados después del "
                f"{fd(K['bm_excl_desde'])}, sin molienda reportada")

    def _filas_recepcion(self, R):
        rec = getattr(R, "rec", {"hay": False})
        if not rec.get("hay") or not rec.get("kpi"):
            return []
        k = rec["kpi"]
        prod = k["hef"] + k["otros"]
        otros = f" + {fn(k['otros'], 0)} de {', '.join(k['productores'])}" if k["otros"] else ""
        return [
            ("Mineral recibido de productores (t húmedas)", fn(prod, 0), "", "",
             f"Hefaistos {fn(k['hef'], 0)}{otros}; {k['camiones']} camiones"),
            ("Mineral especial recibido (t húmedas)", fn(k["esp"], 0), "", "", "recuperado de derrames y barridos de cancha"),
            ("Ley CuT del mineral recibido (%)", fn(k["ley"], 2), fn(R.plan["ley"], 2),
             fn(k["ley"] / R.plan["ley"] * 100, 0, " %") if (k["ley"] and R.plan["ley"]) else "",
             f"ponderada por secas; {fn(k['wet_sin_ley'], 0)} t húmedas sin ley"),
        ]

    def pg_resumen(self, R):
        pg, K, pl = self.p["resumen"], R.K, R.plan
        pg.limpiar()
        t_trans = K["dias_transc"] / pl["dias"] * 100 if pl["dias"] else None

        def av(real, plan_):
            return real / plan_ * 100 if (plan_ and real is not None) else None
        cu_alim_plan = pl["molienda"] * pl["ley"] / 100
        filas = [
            ("Tiempo transcurrido del mes", f"{K['dias_transc']} de {pl['dias']} días", "", fn(t_trans, 1, " %"),
             "hasta el último día con registro"),
            ("Agua de mar consumida (m³)", fn(K.get("agua_m3"), 0), "", "", f"Reporte Jefe de Turno · {K.get('agua_dias', 0)} días con consumo"),
            ("Agua de mar (m³/t molida)", fn(K.get("agua_m3t"), 3), "", "", "consumo / molido de los días con consumo"),
            ("Molienda (t)", fn(K["molido"], 0), fn(pl["molienda"], 0), fn(av(K["molido"], pl["molienda"]), 1, " %"),
             f"{K['n_turnos_molino']} turnos con molino operando"),
            ("Horas molino (h)", fn(K["horas"], 1), "", "", "Reporte Jefe de Turno"),
            ("Rate molino (t/h)", fn(K["rate"], 1), "", "", "molido / horas operadas"),
        ] + self._filas_recepcion(R) + [
            ("Ley cabeza CuT (%)", fn(K["cab"], 3), fn(pl["ley"], 2), fn(av(K["cab"], pl["ley"]), 0, " %"),
             f"ponderada por molido, {K['n_con_ley']} turnos con ley"),
            ("Ley cabeza CuS (%)", fn(K["cab_cus"], 3), "", "", "cobre soluble en alimentación"),
            ("Cu soluble en alimentación (% del Cu total)", fn(K["pct_cus_alim"], 1, " %"), "", "",
             f"{fn(K['cu_s_alim'], 1)} t Cu soluble de {fn(K['cu_t_sub'], 1)} t Cu (CuS/CuT del Log, ponderado por molido); "
             f"{K['n_cab_in']} de {K['n_con_ley']} turnos con ley; turnos sin CuS o CuT no entran"),
            ("Cu insoluble en alimentación (% del Cu total)", fn(K["pct_cui_alim"], 1, " %"), "", "",
             f"{fn(K['cu_in_alim'], 1)} t Cu insoluble (CuT − CuS); suma 100 % con el soluble; ley CuT de esos turnos {fn(K['cab_t_sub'], 3)} % "
             f"= CuS {fn(K['cab_s_sub'], 3)} % + CuI {fn(K['cab_in'], 3)} %"),
            ("Cu fino alimentado (t)", fn(K["cu_alim"], 1), fn(cu_alim_plan, 1), "", "solo turnos con ley de cabeza"),
            ("Concentrado filtrado seco (DMT)", fn(K["dry"], 1), fn(K["dmt_plan"], 1), fn(av(K["dry"], K["dmt_plan"]), 1, " %"),
             "plan = Cu fino plan / ley de concentrado"),
            ("Concentrado filtrado húmedo (t)", fn(K["wet"], 1), "", "", f"humedad ponderada {fn(K['hum'], 2, ' %')}"),
            ("Ley concentrado filtrado CuT (%)", fn(K["conc"], 2), fn(pl["ley_conc"], 1), fn(av(K["conc"], pl["ley_conc"]), 0, " %"),
             f"{K['lotes_bajo_obj']} de {K['lotes_con_ley']} lotes bajo el objetivo"),
            ("Cu fino filtrado (t)", fn(K["cu_filt"], 1), fn(K["cu_plan"], 1), fn(av(K["cu_filt"], K["cu_plan"]), 1, " %"),
             f"solo lotes con ley; {fn(K['dry_sin_ley'], 1)} t secas sin ley"),
            ("Rec CuT balance de masa (%)", fn(K["rec_bm"], 1), fn(pl["rec"], 1),
             (("+" if K["rec_bm"] - pl["rec"] >= 0 else "") + fn(K["rec_bm"] - pl["rec"], 1, " pp")) if K["rec_bm"] else "",
             "acumulado del periodo; sesgo a la baja por lotes sin ley" + self._nota_bm_excl(K)),
            ("Rec CuT por leyes (%)", fn(K["rec_leyes"], 1), fn(pl["rec"], 1),
             (("+" if K["rec_leyes"] - pl["rec"] >= 0 else "") + fn(K["rec_leyes"] - pl["rec"], 1, " pp")) if K["rec_leyes"] else "",
             f"dos productos, ponderada por molido, {K['n_rec']} turnos"),
            ("Ley cabeza Cu insoluble (%)", fn(K["cab_in"], 3), "", "",
             f"CuT − CuS del Log, ponderada por molido; {K['n_cab_in']} turnos con CuS"),
            ("Ley concentrado filtrado Cu insoluble (%)", fn(K["conc_in"], 2), "", "",
             f"CuT − CuS; {K['lotes_in']} de {K['lotes_in_de']} lotes con CuS"),
            ("Rec CuS balance de masa (%)", fn(K["rec_s_bm"], 1), "", "",
             "Cu soluble filtrado / alimentado (CuS del Log), acumulado; mismos turnos y lotes que CuI" + self._nota_bm_excl(K)),
            ("Rec CuI balance de masa (%)", fn(K["rec_in_bm"], 1), core.texto_plan_in(pl),
             core.evaluar_plan_in(K["rec_in_bm"], pl),
             "Cu insoluble filtrado / alimentado, acumulado; sesgo a la baja por lotes sin ley" + self._nota_bm_excl(K)),
            ("Rec CuI por leyes (%)", fn(K["rec_in_leyes"], 1), core.texto_plan_in(pl),
             core.evaluar_plan_in(K["rec_in_leyes"], pl),
             f"dos productos con CuT − CuS, {K['n_rec_in']} turnos"),
        ]
        # Orden lógico por etapa del proceso: avance → recepción → alimentación (molienda y leyes de cabeza)
        # → recuperaciones → concentrado. Cada bloque lleva una fila de título.
        etapas = (
            ("AVANCE DEL MES", ("Tiempo transcurrido del mes",)),
            ("RECEPCIÓN DE MINERAL", ("Mineral recibido de productores (t húmedas)", "Mineral especial recibido (t húmedas)",
                                      "Ley CuT del mineral recibido (%)")),
            ("ALIMENTACIÓN A PLANTA", ("Molienda (t)", "Horas molino (h)", "Rate molino (t/h)",
                                       "Agua de mar consumida (m³)",
                                       "Agua de mar (m³/t molida)", "Ley cabeza CuT (%)", "Ley cabeza CuS (%)",
                                       "Ley cabeza Cu insoluble (%)",
                                       "Cu soluble en alimentación (% del Cu total)", "Cu insoluble en alimentación (% del Cu total)",
                                       "Cu fino alimentado (t)")),
            ("RECUPERACIONES", ("Rec CuT balance de masa (%)", "Rec CuI balance de masa (%)", "Rec CuS balance de masa (%)",
                                "Rec CuT por leyes (%)", "Rec CuI por leyes (%)")),
            ("CONCENTRADO", ("Concentrado filtrado seco (DMT)", "Concentrado filtrado húmedo (t)",
                             "Ley concentrado filtrado CuT (%)", "Ley concentrado filtrado Cu insoluble (%)",
                             "Cu fino filtrado (t)")),
        )
        por_rotulo = {f[0]: f for f in filas}
        ordenadas, colores_r, usados = [], [], set()
        for titulo, rotulos in etapas:
            bloque = [por_rotulo[r] for r in rotulos if r in por_rotulo]
            if not bloque:
                continue
            ordenadas.append((titulo, "", "", "", ""))
            colores_r.append("#dce6f1")
            for f in bloque:
                ordenadas.append(f)
                colores_r.append(None)
                usados.add(f[0])
        resto = [f for f in filas if f[0] not in usados]      # cualquier indicador nuevo no listado: al final, sin perderse
        if resto:
            ordenadas.append(("OTROS", "", "", "", ""))
            colores_r.append("#dce6f1")
            for f in resto:
                ordenadas.append(f)
                colores_r.append(None)
        filas = ordenadas
        pg.llenar(["Indicador", "Real", "Plan", "Avance / diferencia", "Nota"], filas, colores_r)
        for i, f in enumerate(filas):
            if colores_r[i] == "#dce6f1":
                for j in range(5):
                    it = pg.tabla.item(i, j)
                    if it is not None:
                        ft = it.font()
                        ft.setBold(True)
                        it.setFont(ft)
        pg.tabla.setColumnWidth(0, 270)
        ax = pg.fig.add_subplot(111)
        if K["molido"] == 0 and K["dry"] == 0:
            vacio(ax, "Cargue Log de Muestras, Control Muestras y Reporte de Jefe de Turno")
            pg.dibujar()
            return
        nombres = ["Molienda", "Concentrado seco (DMT)", "Cu fino filtrado"]
        vals = [av(K["molido"], pl["molienda"]), av(K["dry"], K["dmt_plan"]), av(K["cu_filt"], K["cu_plan"])]
        colores = [BLUE, ORANGE, AQUA]
        y = range(len(nombres))
        ax.barh(list(y), [v or 0 for v in vals], color=colores, height=0.55)
        for i, v in enumerate(vals):
            ax.text((v or 0) + 1.2, i, fn(v, 1, " %"), va="center", fontsize=9, color=INK)
        ax.set_yticks(list(y))
        ax.set_yticklabels(nombres)
        ax.invert_yaxis()
        ax.set_xlim(0, max(110, max(v or 0 for v in vals) + 15))
        if t_trans:
            ax.axvline(t_trans, color=PLAN, lw=1.3, ls=(0, (5, 3)))
            ax.annotate(f"Tiempo transcurrido {fn(t_trans, 0, ' %')}", xy=(t_trans, 1), xycoords=("data", "axes fraction"),
                        xytext=(4, -2), textcoords="offset points", va="top", fontsize=8, color=INK2)
        ax.set_title("Avance del mes contra plan (%)")
        ax.grid(axis="y", visible=False)
        pg.dibujar()

    # -- Operación ------------------------------------------------------------
    def pg_oper(self, R):
        pg = self.p["oper"]
        pg.limpiar()
        dias = self.dias_vis(R)
        axs = pg.fig.subplots(2, 2)
        if not dias:
            for a in axs.flat:
                vacio(a)
            pg.llenar([], [])
            pg.dibujar()
            return
        tv = a_turnos(dias)
        x = list(range(len(tv)))
        col = [C_TA if r["turno"] == "TA" else C_TB for r in tv]
        plan_t = R.plan["molienda"] / R.plan["dias"] / 2
        a = axs[0][0]
        a.bar(x, [r["mol"] for r in tv], color=col, width=0.72)
        linea_plan(a, plan_t, f"Plan {fn(plan_t, 0)} t/turno")
        a.set_title("Molienda por turno (t)")
        eje_turnos(a, tv)
        Hover(pg.canvas, a, [(i, r["mol"], f"{fd(r['fecha'])} {r['turno']}\n{fn(r['mol'], 0)} t") for i, r in enumerate(tv)])
        a = axs[0][1]
        a.bar(x, [r["h"] for r in tv], color=col, width=0.72)
        linea_plan(a, 12, "12 h")
        a.set_title("Horas de molino operando por turno (h)")
        eje_turnos(a, tv)
        Hover(pg.canvas, a, [(i, r["h"], f"{fd(r['fecha'])} {r['turno']}\n{fn(r['h'], 1)} h") for i, r in enumerate(tv)])
        a = axs[1][0]
        rate = [(r["mol"] / r["h"]) if r["h"] > 0 else None for r in tv]
        a.plot([i for i, v in enumerate(rate) if v], [v for v in rate if v], color=BLUE, marker="o", ms=4)
        a.set_title("Rate de molienda por turno (t/h)")
        eje_turnos(a, tv)
        Hover(pg.canvas, a, [(i, v, f"{fd(tv[i]['fecha'])} {tv[i]['turno']}\n{fn(v, 1)} t/h") for i, v in enumerate(rate) if v])
        a = axs[1][1]
        ch_ = [r["chanc"] or 0 for r in tv]
        a.bar(x, ch_, color=col, width=0.72)
        a.set_title("Alimentación a chancado por turno (t)")
        eje_turnos(a, tv)
        Hover(pg.canvas, a, [(i, v, f"{fd(tv[i]['fecha'])} {tv[i]['turno']}\n{fn(v, 0)} t") for i, v in enumerate(ch_) if v])
        filas = []
        for r in dias:
            h = r["h_ta"] + r["h_tb"]
            ag = r["agua_ta"] + r["agua_tb"]
            rt = lambda ag_, m_: fn(ag_ / m_, 3) if ag_ and m_ > 0 else "—"
            filas.append((fd(r["fecha"]), fn(r["mol_ta"], 0), fn(r["mol_tb"], 0), fn(r["mol_ta"] + r["mol_tb"], 0),
                          fn(r["h_ta"], 1), fn(r["h_tb"], 1), fn((r["mol_ta"] + r["mol_tb"]) / h if h else None, 1),
                          fn(r["chanc"], 0) if r["chanc"] is not None else "—",
                          fn(r["agua_ta"], 0) if r["agua_ta"] else "—", fn(r["agua_tb"], 0) if r["agua_tb"] else "—",
                          fn(ag, 0) if ag else "—", rt(r["agua_ta"], r["mol_ta"]), rt(r["agua_tb"], r["mol_tb"])))
        pg.llenar(["Fecha", "Molido TA (t)", "Molido TB (t)", "Molido día (t)", "Horas TA", "Horas TB",
                   "Rate (t/h)", "Chancado (t)", "Agua TA (m³)", "Agua TB (m³)", "Agua total (m³)", "m³/t TA", "m³/t TB"], filas)
        pg.dibujar()

    # -- Agua de mar por turno ----------------------------------------------------
    def pg_agua(self, R):
        pg = self.p["agua"]
        pg.limpiar()
        dias = self.dias_vis(R)
        gs = pg.fig.add_gridspec(3, 2)
        axs = [[pg.fig.add_subplot(gs[0, 0]), pg.fig.add_subplot(gs[0, 1])], [pg.fig.add_subplot(gs[1, 0]), pg.fig.add_subplot(gs[1, 1])]]
        ax_sem = pg.fig.add_subplot(gs[2, :])
        if not dias or not any(r["agua_ta"] + r["agua_tb"] for r in dias):
            pg.fig.delaxes(ax_sem)
            if getattr(pg, "tabla2", None) is not None:
                pg.llenar([], [], tabla=pg.tabla2)
            for a in (axs[0][0], axs[0][1], axs[1][0], axs[1][1]):
                vacio(a, "Sin consumo de agua de mar en el Reporte Jefe de Turno" if a is axs[0][0] else "")
            pg.llenar([], [])
            pg.dibujar()
            return
        tv = a_turnos(dias)
        x = list(range(len(tv)))
        col = [C_TA if r["turno"] == "TA" else C_TB for r in tv]
        a = axs[0][0]
        a.bar(x, [r["agua"] for r in tv], color=col, width=0.72)
        a.set_title("Consumo de agua de mar por turno (m³)")
        eje_turnos(a, tv)
        Hover(pg.canvas, a, [(i, r["agua"], f"{fd(r['fecha'])} {r['turno']}\n{fn(r['agua'], 0)} m³") for i, r in enumerate(tv)])
        a = axs[0][1]
        rat = [(r["agua"] / r["mol"]) if r["mol"] > 0 and r["agua"] > 0 else None for r in tv]
        a.plot([i for i, v in enumerate(rat) if v], [v for v in rat if v], color=BLUE, marker="o", ms=4)
        a.set_title("m³ de agua por tonelada molida por turno (m³/t)")
        eje_turnos(a, tv)
        Hover(pg.canvas, a, [(i, v, f"{fd(tv[i]['fecha'])} {tv[i]['turno']}\n{fn(v, 3)} m³/t") for i, v in enumerate(rat) if v])
        a = axs[1][0]
        ac, s_ = [], 0.0
        for r in tv:
            s_ += r["agua"]
            ac.append(s_)
        a.plot(x, ac, color=AQUA, marker="o", ms=3)
        a.set_title("Consumo acumulado del mes (m³)")
        eje_turnos(a, tv)
        Hover(pg.canvas, a, [(i, v, f"{fd(tv[i]['fecha'])} {tv[i]['turno']}\nacumulado {fn(v, 0)} m³") for i, v in enumerate(ac)])
        a = axs[1][1]
        rh = [(r["agua"] / r["h"]) if r["h"] > 0 and r["agua"] > 0 else None for r in tv]
        a.plot([i for i, v in enumerate(rh) if v], [v for v in rh if v], color=BLUE, marker="o", ms=4)
        a.set_title("m³ de agua por hora de molino operando por turno (m³/h)")
        eje_turnos(a, tv)
        Hover(pg.canvas, a, [(i, v, f"{fd(tv[i]['fecha'])} {tv[i]['turno']}\n{fn(v, 1)} m³/h") for i, v in enumerate(rh) if v])
        filas, ca, cb = [], 0.0, 0.0
        for r in dias:
            ca += r["agua_ta"]
            cb += r["agua_tb"]
            q = lambda ag_, d_: fn(ag_ / d_, 3) if ag_ and d_ > 0 else "—"
            h = lambda ag_, d_: fn(ag_ / d_, 1) if ag_ and d_ > 0 else "—"
            filas.append((fd(r["fecha"]), fn(r["mol_ta"], 0), fn(r["mol_tb"], 0), fn(r["h_ta"], 1), fn(r["h_tb"], 1),
                          fn(r["agua_ta"], 0) if r["agua_ta"] else "—", fn(r["agua_tb"], 0) if r["agua_tb"] else "—",
                          fn(r["agua_ta"] + r["agua_tb"], 0) if r["agua_ta"] + r["agua_tb"] else "—",
                          q(r["agua_ta"], r["mol_ta"]), q(r["agua_tb"], r["mol_tb"]),
                          h(r["agua_ta"], r["h_ta"]), h(r["agua_tb"], r["h_tb"]), fn(ca, 0), fn(cb, 0)))
        K = R.K
        filas.append(("TOTAL / PROMEDIO", "", "", "", "", fn(K.get("agua_ta"), 0), fn(K.get("agua_tb"), 0), fn(K.get("agua_m3"), 0),
                      fn(K.get("agua_m3t_ta"), 3), fn(K.get("agua_m3t_tb"), 3), "", "", "", ""))
        pg.llenar(["Fecha", "Molido TA (t)", "Molido TB (t)", "Horas TA", "Horas TB", "Agua TA (m³)", "Agua TB (m³)",
                   "Agua total (m³)", "m³/t TA", "m³/t TB", "m³/h TA", "m³/h TB", "Acum. TA (m³)", "Acum. TB (m³)"], filas)
        self._agua_semanal(R, dias, ax_sem)
        pg.dibujar()

    def _agua_semanal(self, R, dias, a):
        """Balance semanal: mar medido + agua recuperada (no-mar) con rango por % de sólidos de flotación."""
        pg = self.p["agua"]
        sol = tuple(sp_.value() / 100 for sp_ in self.sp_sol)
        sem = core.balance_agua_semanal(dias, core.humedad_ponderada_lotes(getattr(R, "rec", None)), sol)
        x = list(range(len(sem)))
        etq = [f"{w['desde'].day:02d}-{w['desde'].month:02d}" + ("\n(parcial)" if w["parcial"] else "") for w in sem]
        ok = [w for w in sem if not w["insuficiente"]]
        top, hov = [], []
        for i, w in enumerate(sem):
            if w["insuficiente"]:
                a.text(i, 0.02, "dato\ninsuficiente", ha="center", va="bottom", fontsize=7.5, color=INK2, transform=a.get_xaxis_transform())
                hov.append((i, 0.0, f"Semana {fd(w['desde'])} – {fd(w['hasta'])}\ndato insuficiente ({w['turnos_op']} turnos con molino)"))
                top.append(None)
                continue
            mar_t, rec = w["mar_t"], w["rec_t_med"]
            a.bar(i, mar_t, color=BLUE, width=0.6, label="Agua de mar medida" if i == sem.index(ok[0]) else None)
            a.bar(i, rec, bottom=mar_t if rec >= 0 else 0, color=AQUA, width=0.6,
                  label="Recuperada media (no mar)" if i == sem.index(ok[0]) else None)
            y = mar_t + rec if rec >= 0 else 0
            a.errorbar(i, y, yerr=[[max(w["rec_t_med"] - w["rec_t_min"], 0)], [max(w["rec_t_max"] - w["rec_t_med"], 0)]],
                       color=INK, capsize=4, lw=1.2, label="Rango sólidos %.0f–%.0f %%" % (sol[0] * 100, sol[-1] * 100) if i == sem.index(ok[0]) else None)
            top.append(max(w["rec_t_max"], rec) + (mar_t if w["rec_t_max"] >= 0 else 0))
            hov.append((i, y, f"Semana {fd(w['desde'])} – {fd(w['hasta'])}{' (parcial)' if w['parcial'] else ''}\n"
                              f"{fn(w['t_secas'], 0)} t secas · mar {fn(w['mar'], 0)} m³ = {fn(w['mar_t'], 2)} m³/t\n"
                              f"recuperada {fn(w['rec_min'], 0)} a {fn(w['rec_max'], 0)} m³ (media {fn(w['rec_med'], 0)})\n"
                              f"= {fn(w['rec_t_min'], 2)} a {fn(w['rec_t_max'], 2)} m³/t"))
        fs = [i for i, w in enumerate(sem) if w["fs"]]
        if fs:
            ymax = max([t for t in top if t is not None] or [1])
            a.plot(fs, [ymax * 1.10] * len(fs), "v", color=RED, ms=8, ls="none", label="Mención F/S bomba tranque en Novedades (revisar)")
            for i in fs:
                txt = "\n".join(f"{f.day:02d}-{f.month:02d} {t[:110]}" for f, ts in sem[i]["fs"] for t in ts[:1])
                hov.append((i, ymax * 1.10, f"Semana {fd(sem[i]['desde'])}: mención en Novedades, revisar\n{txt}"))
        a.axhline(0, color=GRID, lw=1)
        a.set_xticks(x)
        a.set_xticklabels(etq, fontsize=7.5)
        a.set_ylabel("m³ por t seca molida")
        a.set_title("Balance semanal de agua: mar medido + recuperada (no mar) (m³/t seca)")
        a.set_xlim(-0.6, max(len(sem) - 0.4, 0.6))
        if ok:
            a.set_ylim(top=max([t for t in top if t is not None] or [1]) * 1.5)
            a.legend(loc="upper left", ncol=2, fontsize=7.5)
        a.text(0.995, 1.02, "Recuperada = agua que no es mar (depósito de relaves + otras fuentes); estimación con sólidos %.0f–%.0f %%" % (sol[0] * 100, sol[-1] * 100),
               transform=a.transAxes, ha="right", va="bottom", fontsize=7.5, color=INK2, style="italic")
        Hover(pg.canvas, a, hov)
        # tabla semanal
        rng = lambda lo, hi, n: f"{fn(lo, n)} – {fn(hi, n)}" if lo is not None else "—"
        filas = []
        for w in sem:
            ins = w["insuficiente"]
            fsd = ", ".join(f"{f.day:02d}" for f, _ in w["fs"])
            filas.append((f"{fd(w['desde'])} – {fd(w['hasta'])}" + (" (parcial)" if w["parcial"] else ""), w["dias"], w["turnos_op"],
                          fn(w["t_secas"], 0), fn(w["mar"], 0), "—" if ins else fn(w["mar_t"], 2),
                          "—" if ins else rng(w["req_lo"] / w["t_secas"], w["req_hi"] / w["t_secas"], 2),
                          "—" if ins else rng(w["rec_min"], w["rec_max"], 0),
                          "—" if ins else rng(w["rec_t_min"], w["rec_t_max"], 2),
                          ("días " + fsd) if fsd else "—", "; ".join(w["obs"])))
        pg.llenar(["Semana", "Días", "Turnos con molino", "t secas", "Mar (m³)", "Mar (m³/t)", "Requerida (m³/t)",
                   "Recuperada (m³)", "Recuperada (m³/t)", "Menciones F/S (Novedades)", "Observación"], filas, tabla=pg.tabla2, estirar=True)
        for i, w in enumerate(sem):
            if w["fs"]:
                it = pg.tabla2.item(i, 9)
                if it:
                    it.setToolTip("\n".join(f"{f:%d-%m} {t}" for f, ts in w["fs"] for t in ts))
        for i, w in enumerate(sem):
            if w["obs"]:
                it = pg.tabla2.item(i, 10)
                if it:
                    it.setToolTip("\n".join(w["obs"]))

    # -- Recepción de mineral -----------------------------------------------------
    def pg_recep(self, R):
        pg = self.p["recep"]
        pg.limpiar()
        rec = getattr(R, "rec", {"hay": False})
        a1, a2 = pg.fig.subplots(2, 1)
        if not rec["hay"]:
            vacio(a1, "Cargue el archivo «Recepción y lotes de chancado»")
            vacio(a2, "")
            pg.llenar([], [])
            pg.dibujar()
            return
        modo = self.cb_rec.currentIndex()
        plan_ley = R.plan["ley"]
        if modo == 0:
            P = rec["dias"]
            x = list(range(len(P)))
            base = [0.0] * len(P)
            for clave, nombre, color in (("mina", "Mina · Hefaistos", BLUE), ("otros", "Mina · otros productores", AQUA),
                                         ("esp", "Especial · derrames y barridos", VIOLET)):
                v = [r[clave] for r in P]
                if not any(v):
                    continue
                a1.bar(x, v, bottom=base, color=color, width=0.72, edgecolor=SURFACE, linewidth=1, label=nombre)
                base = [b + y for b, y in zip(base, v)]
            a1.set_title("Mineral recibido por día (t húmedas)")
            a1.legend(loc="upper left", ncols=3)
            a1.set_ylim(0, max(base) * 1.25 if base else 1)
            eje_dias(a1, P)
            Hover(pg.canvas, a1, [(i, base[i], f"{fd(r['fecha'])}\ntotal {fn(base[i], 0)} t · {r['camiones']} camiones\n"
                                              f"Hefaistos {fn(r['mina'], 0)} · otros {fn(r['otros'], 0)} · especial {fn(r['esp'], 0)}")
                                  for i, r in enumerate(P)])
            a2.plot(x, [r["acum_rec"] for r in P], color=BLUE, marker="o", ms=3.5, label="Recibido acumulado")
            a2.plot(x, [r["acum_mol"] for r in P], color=ORANGE, marker="o", ms=3.5, label="Molido acumulado")
            a2.set_title("Recibido y molido acumulados del mes (t)")
            a2.legend(loc="upper left", ncols=2)
            eje_dias(a2, P)
            Hover(pg.canvas, a2, [(i, r["acum_rec"], f"{fd(r['fecha'])}\nrecibido {fn(r['acum_rec'], 0)} t\nmolido {fn(r['acum_mol'], 0)} t")
                                  for i, r in enumerate(P)])
            filas = [(fd(r["fecha"]), str(r["camiones"]), fn(r["mina"] + r["otros"] + r["esp"], 1), fn(r["mina"], 1),
                      fn(r["otros"], 1), fn(r["esp"], 1),
                      fn(r["todo"]["dry"] or None, 1), fn(r["todo"]["ley"], 2),
                      fn(r["todo"]["cu"] if r["todo"]["ley"] else None, 2), fn(r["acum_rec"], 0))
                     for r in reversed(P)]
            pg.llenar(["Fecha", "Camiones", "Húmedas (t)", "Hefaistos (t)", "Otros prod. (t)", "Especial (t)", "Secas (t)", "CuT % pond.",
                       "Cu fino (t)", "Recibido acum. (t)"], filas)
        else:
            P = rec["semanas"][-26:] if modo == 1 else rec["meses"]
            x = list(range(len(P)))
            etq = [fd(r["clave"]) if modo == 1 else r["etiqueta"] for r in P]
            a1.bar(x, [r["wet"] for r in P], color=BLUE, width=0.72)
            a1.set_title("Mineral recibido por " + ("semana, desde el lunes (t húmedas)" if modo == 1 else "mes (t húmedas)"))
            ticks = x if len(x) <= 14 else x[::2]
            for a in (a1, a2):
                a.set_xticks(ticks)
                a.set_xticklabels([etq[i] for i in ticks], rotation=0 if modo == 2 else 45, ha="center" if modo == 2 else "right")
                a.set_xlim(-0.8, len(P) - 0.2)
            Hover(pg.canvas, a1, [(i, r["wet"], f"{etq[i]}\n{fn(r['wet'], 0)} t · {r['camiones']} camiones") for i, r in enumerate(P)])
            ys = [r["ley"] if r["ley"] else NAN for r in P]
            a2.plot(x, ys, color=C_CAB, marker="o", ms=4.5, mec=SURFACE, mew=1)
            linea_plan(a2, plan_ley, f"Plan {fn(plan_ley, 2)} %")
            a2.set_title("Ley CuT ponderada por toneladas secas (%, solo lotes con ley y humedad)")
            Hover(pg.canvas, a2, [(i, v, f"{etq[i]}\nCuT {fn(v, 2)} %") for i, v in enumerate(ys) if v == v])
            filas = [(etq[i], str(r["camiones"]), fn(r["wet"], 1), fn(r["dry"] or None, 1), fn(r["ley"], 2),
                      fn(r["cu"] if r["ley"] else None, 2), fn(r["wet_sin_ley"], 1)) for i, r in reversed(list(enumerate(P)))]
            pg.llenar(["Período", "Camiones", "Húmedas (t)", "Secas (t)", "CuT % pond.", "Cu fino (t)", "Húmedas sin ley (t)"], filas)
        pg.dibujar()

    # -- Lotes recibidos -------------------------------------------------------------
    def pg_lotes(self, R):
        pg = self.p["lotes"]
        pg.limpiar()
        rec = getattr(R, "rec", {"hay": False})
        ax = pg.fig.subplots(1, 1)
        if not rec["hay"]:
            vacio(ax, "Cargue el archivo «Recepción y lotes de chancado»")
            pg.llenar([], [])
            pg.dibujar()
            return
        L = sorted(rec["lotes"], key=lambda l: (l["fecha"] or l["fecha_ult"], l["lote"]))
        x = list(range(len(L)))
        con = [(i, l) for i, l in enumerate(L) if l["cut"]]
        col = [VIOLET if l["clase"] == "Especial" else (BLUE if l["productor"] == "Hefaistos" else AQUA) for _, l in con]
        ax.bar([i for i, _ in con], [l["cut"] for _, l in con], color=col, width=0.72)
        sin = [i for i, l in enumerate(L) if not l["cut"]]
        if sin:
            ax.plot(sin, [0.04] * len(sin), "x", color=RED, ms=6, label=f"Sin ley en el Log ({len(sin)}): se marcan con una cruz roja")
            top = max([l["cut"] for _, l in con] + [R.plan["ley"]]) * 1.22
            ax.set_ylim(0, top)
            ax.legend(loc="upper right")
        linea_plan(ax, R.plan["ley"], f"Plan {fn(R.plan['ley'], 2)} %")
        ax.set_title("Ley CuT por lote recibido en el mes (%) · azul Hefaistos, verde otros productores, violeta especial")
        ax.set_xticks(x[::2] if len(x) > 30 else x)
        ax.set_xticklabels([L[i]["lote"].replace("Lote ", "") .replace("Especial ", "E") for i in (x[::2] if len(x) > 30 else x)],
                           fontsize=7)
        ax.set_xlim(-0.8, len(L) - 0.2)
        Hover(pg.canvas, ax, [(i, l["cut"], f"{l['lote']} · {fd(l['fecha'])}\nCuT {fn(l['cut'], 2)} % · {fn(l['wet'], 0)} t")
                              for i, l in con])
        filas, colores = [], []
        for l in rec["lotes"]:
            filas.append((l["lote"], l["productor"], l["met"] or "—", fd(l["fecha"]),
                          str(l["camiones"]) if l["camiones"] else "—", fn(l["wet"], 2), fn(l["hum"], 2), fn(l["dry"], 2),
                          fn(l["cut"], 2), fn(l["cus"], 2), fn(l["ag"], 1), l["estado"] or l["tipo"] or "", l["coment"] or ""))
            colores.append("#fde8d8" if not l["cut"] else (None if l["cut"] >= R.plan["ley"] else "#fff3cf"))
        pg.llenar(["Lote", "Productor / origen", "N° Met", "Fecha", "Camiones", "Húmedas (t)", "Humedad %", "Secas (t)",
                   "CuT %", "CuS %", "Ag g/t", "Estado / tipo", "Observación"], filas, colores)
        pg.dibujar()

    # -- Acopio (stock reportado por el Jefe de Turno) ---------------------------------
    def pg_acopio(self, R):
        pg = self.p["acopio"]
        pg.limpiar()
        rec = getattr(R, "rec", {"hay": False})
        a1, ac_, am_, a2 = pg.fig.subplots(4, 1)
        st = rec.get("stock") or []
        if not st:
            vacio(a1, "Sin stock reportado: cargue el Reporte de Jefe de Turno")
            vacio(ac_, "")
            vacio(am_, "")
            vacio(a2, "")
            pg.llenar([], [])
            pg.dibujar()
            return
        x = list(range(len(st)))
        base = [0.0] * len(st)
        for clave, nombre, color in (("pila_mina", "Pila molienda · mina", BLUE), ("pila_esp", "Pila molienda · especial", VIOLET),
                                     ("cancha_mina", "Cancha chancado · mina", BLUE_LIGHT), ("cancha_esp", "Cancha chancado · especial", MAGENTA)):
            v = [r[clave] for r in st]
            a1.bar(x, v, bottom=base, color=color, width=0.72, edgecolor=SURFACE, linewidth=0.8, label=nombre)
            base = [b + y for b, y in zip(base, v)]
        a1.set_title("Stock de mineral reportado por turno (t) y tonelaje alimentado a molienda (t/turno)")
        eje_turnos(a1, st, 3)
        # molienda por turno en el mismo gráfico: eje derecho propio (el stock es ~100 veces mayor que un turno de molienda)
        mol = {(r["fecha"], r["turno"]): r["molido"] for r in R.turnos}
        ym = [mol.get((r["fecha"], r["turno"])) for r in st]
        ym = [v if (v is not None and v > 0) else NAN for v in ym]
        b1 = a1.twinx()
        b1.grid(False)
        b1.spines["right"].set_visible(True)
        b1.plot(x, ym, color=YELLOW, marker="o", ms=4, mec=SURFACE, mew=1, lw=1.6, zorder=5)
        b1.set_ylabel("Molienda (t/turno)", color=YELLOW)
        b1.tick_params(axis="y", colors=YELLOW)
        b1.set_ylim(0, max([v for v in ym if v == v] or [1]) * 1.25)
        h = [Patch(color=c, label=n) for c, n in ((BLUE, "Pila molienda · mina"), (VIOLET, "Pila molienda · especial"),
                                                  (BLUE_LIGHT, "Cancha chancado · mina"), (MAGENTA, "Cancha chancado · especial"))]
        h.append(Line2D([0], [0], color=YELLOW, marker="o", ms=4, label="Molienda (t/turno, eje derecho)"))
        a1.set_ylim(0, max(r["total"] for r in st) * 1.3)      # espacio para la leyenda sobre las barras
        a1.legend(handles=h, loc="upper left", ncols=3)
        Hover(pg.canvas, a1, [(i, r["total"], f"{fd(r['fecha'])} {r['turno']}\ntotal {fn(r['total'], 0)} t\npila {fn(r['pila_mina'] + r['pila_esp'], 0)} · cancha {fn(r['cancha_mina'] + r['cancha_esp'], 0)}"
                                              + (f"\nmolienda {fn(ym[i], 0)} t" if ym[i] == ym[i] else ""))
                              for i, r in enumerate(st)])
        # stock de chancado (cancha mina + especial) y de molienda (pila mina + especial), por turno
        for a_, tit, parte in ((ac_, "Stock de chancado por turno (t): cancha mina + especial", (("cancha_mina", "Cancha chancado · mina", BLUE_LIGHT), ("cancha_esp", "Cancha chancado · especial", MAGENTA))),
                               (am_, "Stock de molienda por turno (t): pila mina + especial · molienda alimentada (t/turno, eje derecho)", (("pila_mina", "Pila molienda · mina", BLUE), ("pila_esp", "Pila molienda · especial", VIOLET)))):
            bs = [0.0] * len(st)
            for clave, nombre, color in parte:
                v = [r[clave] for r in st]
                a_.bar(x, v, bottom=bs, color=color, width=0.72, edgecolor=SURFACE, linewidth=0.8, label=nombre)
                bs = [b + y for b, y in zip(bs, v)]
            a_.set_title(tit)
            eje_turnos(a_, st, 3)
            a_.set_ylim(0, max(bs) * 1.3 if max(bs) > 0 else 1)
            hv = []
            for i, r in enumerate(st):
                tx = f"{fd(r['fecha'])} {r['turno']}\ntotal {fn(bs[i], 0)} t" + "".join(f"\n{n} {fn(r[c], 0)} t" for c, n, _ in parte)
                if a_ is am_ and ym[i] == ym[i]:
                    tx += f"\nmolienda alimentada {fn(ym[i], 0)} t"
                hv.append((i, bs[i], tx))
            Hover(pg.canvas, a_, hv)
            hh = [Patch(color=c, label=n) for _, n, c in parte]
            if a_ is am_:
                b2 = a_.twinx()
                b2.grid(False)
                b2.spines["right"].set_visible(True)
                b2.plot(x, ym, color=YELLOW, marker="o", ms=4, mec=SURFACE, mew=1, lw=1.6, zorder=5)
                b2.set_ylabel("Molienda (t/turno)", color=YELLOW)
                b2.tick_params(axis="y", colors=YELLOW)
                b2.set_ylim(0, max([v for v in ym if v == v] or [1]) * 1.25)
                hh.append(Line2D([0], [0], color=YELLOW, marker="o", ms=4, label="Molienda (t/turno, eje derecho)"))
            a_.legend(handles=hh, loc="upper left", ncols=3)
        # variación del stock vs recibido − molido (orientativo)
        dias = rec["dias"]
        por_dia = {}
        for r in st:
            por_dia[r["fecha"]] = r["total"]          # el último turno del día (TB) manda
        f0 = min(por_dia)
        d0 = next(r for r in dias if r["fecha"] == f0)
        con_mol = [r["fecha"] for r in R.dias if r["mol_ta"] + r["mol_tb"] > 0]
        f_mol = max(con_mol) if con_mol else f0
        esp, rep, dd = [], [], []
        for r in dias:
            if r["fecha"] in por_dia and f0 <= r["fecha"] <= f_mol:
                dd.append(r)
                esp.append((r["acum_rec"] - d0["acum_rec"]) - (r["acum_mol"] - d0["acum_mol"]))
                rep.append(por_dia[r["fecha"]] - por_dia[f0])
        xx = list(range(len(dd)))
        a2.plot(xx, esp, color=ORANGE, marker="o", ms=3.5, label="Esperada: recibido − molido")
        a2.plot(xx, rep, color=BLUE, marker="o", ms=3.5, label="Reportada: variación del stock")
        a2.axhline(0, color=PLAN, lw=1)
        a2.legend(loc="lower right", bbox_to_anchor=(1.0, 1.0), ncols=2)
        a2.set_title(f"Variación del stock entre el {fd(f0)} y el {fd(f_mol)}, último día con molienda cargada (t) · orientativa")
        eje_dias(a2, dd)
        Hover(pg.canvas, a2, [(i, rep[i], f"{fd(dd[i]['fecha'])}\nreportada {fn(rep[i], 0)} t\nesperada {fn(esp[i], 0)} t") for i in xx])
        filas = [(fd(r["fecha"]), r["turno"], fn(r["cancha_mina"], 1), r["txt"]["cancha_mina"], fn(r["cancha_esp"], 1), r["txt"]["cancha_esp"],
                  fn(r["pila_mina"], 1), r["txt"]["pila_mina"], fn(r["pila_esp"], 1), r["txt"]["pila_esp"], fn(r["total"], 1))
                 for r in reversed(st)]
        pg.llenar(["Fecha", "Turno", "Cancha mina (t)", "Lotes", "Cancha especial (t)", "Lotes", "Pila mina (t)", "Lotes",
                   "Pila especial (t)", "Lotes", "Total (t)"], filas)
        pg.dibujar()

    # -- Leyes ----------------------------------------------------------------
    def pg_leyes(self, R):
        pg = self.p["leyes"]
        pg.limpiar()
        tv = self.turnos_vis(R)
        axs = pg.fig.subplots(3, 1, sharex=True)
        if not tv:
            for a in axs:
                vacio(a)
            pg.llenar([], [])
            pg.dibujar()
            return
        cfg = (("cab", "Ley de cabeza CuT (%)", C_CAB, R.plan["ley"], f"Plan {fn(R.plan['ley'], 2)} %", 2),
               ("conc", "Ley de concentrado de flotación (Cleaner) CuT (%)", C_CONC, R.plan["ley_conc"], f"Plan {fn(R.plan['ley_conc'], 1)} %", 1),
               ("rel", "Ley de relave CuT (%)", C_REL, None, "", 2))
        for a, (k, titulo, col, plan_, txt, dec) in zip(axs, cfg):
            ok = (lambda r: not (r["cab"] and r["rel"] is not None and r["rel"] >= r["cab"])) if k == "rel" else None
            ys = con_huecos(tv, k, ok)
            a.plot(range(len(tv)), ys, color=col, marker="o", ms=4.5, mfc=col, mec=SURFACE, mew=1)
            if plan_:
                linea_plan(a, plan_, txt)
            a.set_title(titulo)
            Hover(pg.canvas, a, [(i, v, f"{fd(tv[i]['fecha'])} {tv[i]['turno']}\n{fn(v, 2)} %")
                                 for i, v in enumerate(ys) if v == v])
        eje_turnos(axs[2], tv)
        anom = [r for r in tv if r["cab"] and r["rel"] is not None and r["rel"] >= r["cab"]]
        if anom:
            axs[2].annotate(f"{len(anom)} relave(s) anómalo(s) no graficado(s)", xy=(0.01, 0.92),
                            xycoords="axes fraction", fontsize=8, color=INK2)
        tt = filas_con_datos(tv, ("cab", "conc", "rel"))
        filas = [(fd(r["fecha"]), r["turno"], fn(r["molido"], 0), fn(r["cab"], 2), fn(r["cab_cus"], 2),
                  fn(r["conc"], 2), fn(r["rel"], 2)) for r in tt]
        colores = ["#fde8d8" if (r["cab"] and r["rel"] is not None and r["rel"] >= r["cab"]) else None for r in tt]
        pg.llenar(["Fecha", "Turno", "Molido (t)", "Cabeza CuT %", "Cabeza CuS %", "Conc. flotación CuT %", "Relave CuT %"],
                  filas, colores)
        pg.dibujar()

    # -- Recuperación -----------------------------------------------------------
    def pg_rec(self, R):
        pg = self.p["rec"]
        pg.limpiar()
        tv, dias = self.turnos_vis(R), self.dias_vis(R)
        a1, a2, a3 = pg.fig.subplots(3, 1)
        ys1 = con_huecos(tv, "rec")
        if any(v == v for v in ys1):
            a1.plot(range(len(tv)), ys1, color=C_REC, marker="o", ms=4.5, mec=SURFACE, mew=1, lw=1.4)
            linea_plan(a1, R.plan["rec"], f"Plan {fn(R.plan['rec'], 0)} %", abajo=True)
            a1.set_ylim(60, 100)
            Hover(pg.canvas, a1, [(i, v, f"{fd(tv[i]['fecha'])} {tv[i]['turno']}\n{fn(v, 1)} %")
                                  for i, v in enumerate(ys1) if v == v])
            eje_turnos(a1, tv)
        else:
            vacio(a1)
        a1.set_title("Recuperación por leyes, por turno (%)")
        ys = [(i, r["rec_acum"]) for i, r in enumerate(dias) if r["rec_acum"]]
        if ys:
            a2.plot([i for i, _ in ys], [v for _, v in ys], color=C_REC, marker="o", ms=4, mec=SURFACE, mew=1)
            linea_plan(a2, R.plan["rec"], f"Plan {fn(R.plan['rec'], 0)} %", abajo=True)
            Hover(pg.canvas, a2, [(i, v, f"{fd(dias[i]['fecha'])}\nacumulada {fn(v, 1)} %") for i, v in ys])
            rg = core.rango_plan_in(R.plan)
            if rg:
                if rg[0] == rg[1]:
                    a2.axhline(rg[0], color=ORANGE, lw=1.0, ls=(0, (2, 2)), alpha=0.8)
                else:
                    a2.axhspan(rg[0], rg[1], color=ORANGE, alpha=0.15, lw=0)
            yi = [(i, r["rec_in_acum"]) for i, r in enumerate(dias) if r.get("rec_in_acum")]
            if yi:
                a2.plot([i for i, _ in yi], [v for _, v in yi], color=ORANGE, marker="s", ms=3.5, mec=SURFACE, mew=1,
                        lw=1.2, ls=(0, (4, 2)), label="Cu insoluble")
                a2.plot([], [], color=C_REC, marker="o", ms=4, label="Cu total")
                a2.legend(loc="lower right", fontsize=8)
                Hover(pg.canvas, a2, [(i, v, f"{fd(dias[i]['fecha'])}\ninsoluble acum. {fn(v, 1)} %") for i, v in yi])
            eje_dias(a2, dias)
        else:
            vacio(a2)
        a2.set_title("Recuperación acumulada, balance de masa (%)  ·  Cu total y Cu insoluble (CuT − CuS)")
        # balance de masa por turno: Cu fino filtrado del turno / Cu fino alimentado del turno (indicativo: el filtrado se desfasa de la molienda)
        yt, yi = con_huecos(tv, "rec_bm"), con_huecos(tv, "rec_in_bm")
        if any(v == v for v in yt) or any(v == v for v in yi):
            xs = range(len(tv))
            a3.plot(xs, yt, color=C_REC, marker="o", ms=4.5, mec=SURFACE, mew=1, lw=1.2, label="Cu total (CuT)")
            a3.plot(xs, yi, color=ORANGE, marker="s", ms=4, mec=SURFACE, mew=1, lw=1.2, ls=(0, (4, 2)), label="Cu insoluble (CuI)")
            a3.legend(loc="upper left", ncols=2)
            Hover(pg.canvas, a3, [(i, v, f"{fd(tv[i]['fecha'])} {tv[i]['turno']}\nCuT balance de masa {fn(v, 1)} %") for i, v in enumerate(yt) if v == v])
            Hover(pg.canvas, a3, [(i, v, f"{fd(tv[i]['fecha'])} {tv[i]['turno']}\nCuI balance de masa {fn(v, 1)} %") for i, v in enumerate(yi) if v == v])
            eje_turnos(a3, tv)
        else:
            vacio(a3, "Sin turnos con lotes filtrados y leyes del Log")
        a3.set_title("Recuperación por balance de masa, por turno (%) · indicativa: Cu filtrado del turno / Cu alimentado del turno")
        filas = []
        for r in filas_con_datos(tv, ("cab", "conc", "rel")):
            rr = r["rec"]
            nota = "—"
            if rr is None and r["cab"] and r["rel"] is not None and r["rel"] >= r["cab"]:
                nota = "relave anómalo"
            filas.append((fd(r["fecha"]), r["turno"], fn(r["molido"], 0), fn(r["cab"], 2), fn(r["conc"], 2),
                          fn(r["rel"], 2), fn(rr, 1) if rr else nota,
                          fn(r["cab_in"], 2), fn(r["conc_in"], 2), fn(r["rel_in"], 2), fn(r["rec_in"], 1),
                          fn(r["rec_bm"], 1) if r["rec_bm"] is not None else "sin dato",
                          fn(r["rec_in_bm"], 1) if r["rec_in_bm"] is not None else "sin dato"))
        pg.llenar(["Fecha", "Turno", "Molido (t)", "Cabeza %", "Conc. flotación %", "Relave %", "Rec. leyes %",
                   "Cabeza CuIn %", "Conc. flotación CuIn %", "Relave CuIn %", "Rec. CuIn leyes %",
                   "Rec. CuT balance masa %", "Rec. CuI balance masa %"], filas)
        pg.dibujar()

    # -- Filtrado ---------------------------------------------------------------
    def pg_filt(self, R):
        pg = self.p["filt"]
        pg.limpiar()
        dias = [r for r in self.dias_vis(R)]
        a1, a2, a3 = pg.fig.subplots(3, 1)
        if not R.lotes:
            vacio(a1)
            vacio(a2)
            vacio(a3)
            pg.llenar([], [])
            pg.dibujar()
            return
        # por turno (TA/TB), con el turno que trae cada lote
        tv = self.turnos_vis(R)
        agg = {}
        for l in R.lotes:
            k = (l["fecha"], l["turno"])
            z = agg.setdefault(k, dict(wet=0.0, dry=0.0, cu=0.0, n=0, pt=0.0, st=0.0))
            z["n"] += 1
            z["wet"] += (l["wet"] or 0) / 1000.0
            if l["dry"] is not None:
                z["dry"] += l["dry"] / 1000.0
                if l["cut"]:
                    z["cu"] += l["dry"] * l["cut"] / 100000.0
                    z["pt"] += l["dry"]                       # peso seco con CuT, para la ley ponderada del turno
                    z["st"] += l["dry"] * l["cut"]
        x = list(range(len(tv)))
        v = [agg.get((r["fecha"], r["turno"]), dict(wet=0.0, dry=0.0, cu=0.0, n=0, pt=0.0, st=0.0)) for r in tv]
        col = [C_TA if r["turno"] == "TA" else C_TB for r in tv]
        claro = [BLUE_LIGHT if r["turno"] == "TA" else ORANGE_LIGHT for r in tv]
        sec = [z["dry"] for z in v]
        agua = [max(z["wet"] - z["dry"], 0) for z in v]
        a1.bar(x, sec, color=col, width=0.8)
        a1.bar(x, agua, bottom=sec, color=claro, width=0.8, edgecolor=SURFACE, linewidth=0.6)
        a1.set_title("Concentrado filtrado por turno (t): seco + humedad")
        a1.legend(handles=[Patch(color=C_TA, label="TA seco"), Patch(color=BLUE_LIGHT, label="TA humedad"),
                           Patch(color=C_TB, label="TB seco"), Patch(color=ORANGE_LIGHT, label="TB humedad")],
                  loc="upper left", ncols=4)
        eje_turnos(a1, tv)
        Hover(pg.canvas, a1, [(i, z["wet"], f"{fd(r['fecha'])} {r['turno']}\nhúmedo {fn(z['wet'], 2)} t\nseco {fn(z['dry'], 2)} t"
                                f"\nhumedad {fn(z['wet'] - z['dry'], 2)} t\n{z['n']} lote(s)")
                              for i, (r, z) in enumerate(zip(tv, v)) if z["n"]])
        a2.bar(x, [z["cu"] for z in v], color=col, width=0.8)
        a2.set_title("Cu fino filtrado por turno (t, solo lotes con ley)")
        a2.legend(handles=[Patch(color=C_TA, label="TA"), Patch(color=C_TB, label="TB")], loc="upper left", ncols=2)
        eje_turnos(a2, tv)
        Hover(pg.canvas, a2, [(i, z["cu"], f"{fd(r['fecha'])} {r['turno']}\n{fn(z['cu'], 2)} t Cu")
                              for i, (r, z) in enumerate(zip(tv, v)) if z["n"]])
        # ley CuT del concentrado filtrado por turno, ponderada por tonelaje seco de los lotes con ley
        lt = [z["st"] / z["pt"] if z["pt"] else NAN for z in v]
        if any(y == y for y in lt):
            a3.plot(x, lt, color=C_CONC, marker="o", ms=4.5, mec=SURFACE, mew=1, lw=1.4)
            linea_plan(a3, R.plan["ley_conc"], f"Plan {fn(R.plan['ley_conc'], 1)} %")
            vals = [y for y in lt if y == y]
            a3.set_ylim(max(0, min(min(vals), R.plan["ley_conc"]) - 3), max(max(vals), R.plan["ley_conc"]) + 3)
            Hover(pg.canvas, a3, [(i, y, f"{fd(r['fecha'])} {r['turno']}\nCuT {fn(y, 2)} %\n{fn(z['pt'] / 1000, 2)} t secas con ley")
                                  for i, (r, z, y) in enumerate(zip(tv, v, lt)) if y == y])
        else:
            vacio(a3)
        a3.set_title("Ley CuT del concentrado filtrado por turno (%, ponderada por t secas)")
        eje_turnos(a3, tv)
        usados = {(r["fecha"], r["turno"]) for r in tv}
        fuera = [l for l in R.lotes if (l["fecha"], l["turno"]) not in usados]
        if fuera:
            t_f = sum((l["dry"] if l["dry"] is not None else (l["wet"] or 0)) for l in fuera) / 1000.0
            a1.annotate(f"{len(fuera)} lote(s) sin turno válido, no graficados ({fn(t_f, 1)} t)", xy=(1, 1),
                        xycoords="axes fraction", xytext=(-4, -4), textcoords="offset points", ha="right", va="top",
                        fontsize=8, color=YELLOW)
        filas, colores = [], []
        for l in sorted(R.lotes, key=lambda z: (z["fecha"], z["turno"])):
            filas.append((l["met"], fd(l["fecha"]), l["turno"], fn(l["wet"] / 1000, 2), fn(l["hum"], 2),
                          fn(l["dry"] / 1000 if l["dry"] is not None else None, 2), fn(l["cut"], 2),
                          fn(l["cus"], 2), fn(l["ag"], 1)))
            colores.append("#fde8d8" if not l["cut"] else (None if l["cut"] >= R.plan["ley_conc"] else "#fff3cf"))
        pg.llenar(["Lote", "Fecha", "Turno", "Húmedo (t)", "Humedad %", "Seco (t)", "CuT %", "CuS %", "Ag g/t"],
                  filas, colores)
        pg.dibujar()

    def exportar_visor(self):
        import psd_visor
        mes = self.cb_mes.currentText().replace(" ", "_") if hasattr(self, "cb_mes") else "mes"
        ruta, _ = QFileDialog.getSaveFileName(self, "Datos para el visor", f"psd_visor_{mes}.json", "Datos del visor (*.json)")
        if not ruta:
            return
        try:
            n, b = psd_visor.exportar(self, ruta)
        except Exception as e:                         # noqa: BLE001 - se informa al usuario, no se cierra el programa
            QMessageBox.warning(self, "Visor", f"No se pudo generar el archivo.\n{e}")
            return
        QMessageBox.information(self, "Visor", f"Listo: {n} pestañas, {b / 1e6:.1f} MB.\nÁbrelo desde el visor en el iPad o iPhone.")

    # -- Detenciones de molienda y flotación -----------------------------------
    def _refrescar_det(self):
        if getattr(self, "R", None):
            self.pg_det(self.R)
            self.pg_par(self.R)

    def _eventos_det(self, R, clave):
        """Eventos del mes filtrados por el área y la duración mínima de la pestaña `clave`."""
        cb, sp = self.f_det[clave]
        area = ("Molienda", "Flotación") if cb.currentIndex() == 0 else (cb.currentText(),)
        mini = sp.value() - 1e-9
        ev = [dict(e) for e in getattr(R, "eventos", []) if e["area"] in area and e["horas"] >= mini]
        return core.contar_horas_unicas(ev)      # lo que se traslapa entre molienda y flotación se cuenta una sola vez

    def pg_det(self, R):
        pg = self.p["det"]
        ev = self._eventos_det(R, "det")
        filas, colores = [], []
        for e in ev:
            filas.append(_fila_det(e))
            colores.append("#fff3cf" if e["horas"] >= 8 else None)
        if ev:
            filas.append(("TOTAL", "", "", "", "", fn(sum(e["horas"] for e in ev), 2), fn(sum(e["horas_cont"] for e in ev), 2), "", "", "",
                          f"{len(ev)} evento(s)"))
            colores.append(None)
        pg.llenar(CAB_DET, filas, colores)

    def pg_par(self, R):
        pg = self.p["par"]
        pg.limpiar()
        ev = self._eventos_det(R, "par")
        ax, ax_s = pg.fig.subplots(2, 1, gridspec_kw={"height_ratios": [1, 1]})
        causas, subs = {}, {}
        for e in ev:
            if e["horas_cont"] <= 0:
                continue                      # evento ya contado por molienda
            z = causas.setdefault(e["causa"], dict(Molienda=0.0, Flotación=0.0, n=0))
            z[e["area"]] += e["horas_cont"]
            z["n"] += 1
            zs = subs.setdefault((e["causa"], e.get("subcausa") or "Sin subcausa"), dict(h=0.0, n=0))
            zs["h"] += e["horas_cont"]
            zs["n"] += 1
        orden = sorted(causas, key=lambda c: -(causas[c]["Molienda"] + causas[c]["Flotación"]))
        tot = sum(causas[c]["Molienda"] + causas[c]["Flotación"] for c in orden)
        if not orden:
            vacio(ax, "Sin detenciones con este filtro")
            vacio(ax_s, "")
            pg.llenar([], [])
            pg.llenar([], [], tabla=pg.tabla2)
            pg.dibujar()
            return
        x = list(range(len(orden)))
        hm = [causas[c]["Molienda"] for c in orden]
        hf = [causas[c]["Flotación"] for c in orden]
        ax.bar(x, hm, color=C_TA, width=0.6, label="Molienda")
        ax.bar(x, hf, bottom=hm, color=AQUA, width=0.6, label="Flotación", edgecolor=SURFACE, linewidth=0.6)
        acum, a_ = [], 0.0
        for m_, f_ in zip(hm, hf):
            a_ += m_ + f_
            acum.append(a_ / tot * 100)
        for i, (m_, f_) in enumerate(zip(hm, hf)):
            ax.text(i, m_ + f_, fn(m_ + f_, 1), ha="center", va="bottom", fontsize=8, color=INK)
        ax.set_xticks(x)
        ax.set_xticklabels(orden)
        ax.set_ylabel("Horas")
        ax.set_ylim(0, max(m_ + f_ for m_, f_ in zip(hm, hf)) * 1.18)
        ax.legend(loc="upper right")
        a2 = ax.twinx()
        a2.plot(x, acum, color=ORANGE, marker="o", ms=4.5, mec=SURFACE, mew=1)
        a2.set_ylim(0, 105)
        a2.set_ylabel("% acumulado")
        ax.set_title(f"Pareto de detenciones por causa (h, sin repetir lo que coincide entre áreas): {fn(tot, 1)} h en "
                     f"{sum(causas[c]['n'] for c in orden)} evento(s)")
        Hover(pg.canvas, ax, [(i, hm[i] + hf[i], f"{c}\n{fn(hm[i] + hf[i], 2)} h · {causas[c]['n']} evento(s)\n"
                                                f"Molienda {fn(hm[i], 2)} h · Flotación {fn(hf[i], 2)} h\nacumulado {fn(acum[i], 1)} %")
                              for i, c in enumerate(orden)])
        # segundo nivel: subcausas (barras verticales por horas, color de su causa; hover por barra)
        lst = sorted(subs.items(), key=lambda kv: -kv[1]["h"])
        top = lst[:14]
        xs = list(range(len(top)))
        ax_s.bar(xs, [v["h"] for _, v in top], color=[COLOR_CAUSA.get(k[0], INK2) for k, _ in top], width=0.6)
        for i, (k, v) in enumerate(top):
            ax_s.text(i, v["h"], fn(v["h"], 1), ha="center", va="bottom", fontsize=8, color=INK)
        ax_s.set_xticks(xs)
        import textwrap
        ax_s.set_xticklabels(["\n".join(textwrap.wrap(k[1], 15)) for k, _ in top], fontsize=7.5)
        ax_s.set_ylabel("Horas")
        ax_s.set_ylim(0, max(v["h"] for _, v in top) * 1.18)
        ax_s.set_title("Subcausas (color = causa)" + (f" · {len(top)} mayores de {len(lst)}" if len(lst) > len(top) else ""))
        from matplotlib.patches import Patch
        ax_s.legend(handles=[Patch(color=COLOR_CAUSA.get(c, INK2), label=c) for c in orden], loc="upper right", fontsize=8)
        Hover(pg.canvas, ax_s, [(i, v["h"], f"{k[0]} · {k[1]}\n{fn(v['h'], 2)} h · {v['n']} evento(s)\n{fn(v['h'] / tot * 100, 1)} % del total")
                                for i, (k, v) in enumerate(top)])
        filas, a_ = [], 0.0
        for c in orden:
            z = causas[c]
            h_ = z["Molienda"] + z["Flotación"]
            a_ += h_
            filas.append((c, fn(h_, 2), fn(z["Molienda"], 2), fn(z["Flotación"], 2), str(z["n"]),
                          fn(h_ / tot * 100, 1, " %"), fn(a_ / tot * 100, 1, " %")))
            for (cc, sc), v in sorted((kv for kv in subs.items() if kv[0][0] == c), key=lambda kv: -kv[1]["h"]):
                filas.append(("      ↳ " + sc, fn(v["h"], 2), "", "", str(v["n"]), fn(v["h"] / tot * 100, 1, " %"), ""))
        filas.append(("TOTAL", fn(tot, 2), fn(sum(hm), 2), fn(sum(hf), 2), str(sum(causas[c]["n"] for c in orden)), "100,0 %", ""))
        pg.llenar(["Causa / subcausa", "Horas", "Horas molienda", "Horas flotación", "N° eventos", "% horas", "% acumulado"], filas, estirar=False)
        pg.llenar(CAB_DET, [_fila_det(e) for e in ev], tabla=pg.tabla2)
        pg.dibujar()

    # -- P80 --------------------------------------------------------------------
    def pg_p80(self, R):
        pg, d = self.p["p80"], self.datos
        pg.limpiar()
        axs = pg.fig.subplots(4, 1)
        filas = []
        rel = list(R.p80_rel)
        ro = list(R.p80_ro)
        cn = list(R.p80_cn)

        def serie(a, lista, clave, color, titulo, objetivo=None, txt=""):
            pts = [(i, p[clave]) for i, p in enumerate(lista) if p[clave] is not None]
            if pts:
                a.plot([i for i, _ in pts], [v for _, v in pts], color=color, marker="o", ms=4.5, mec=SURFACE, mew=1)
                Hover(pg.canvas, a, [(i, v, f"{fd(lista[i]['fecha'])} {lista[i]['turno']}\n{fn(v, 1)}") for i, v in pts])
                if objetivo:
                    linea_plan(a, objetivo, txt)
                eje_turnos(a, lista, 3)
            else:
                vacio(a)
            a.set_title(titulo)
        obj_ro = next((p["obj"] for p in ro if p["obj"]), 130)
        serie(axs[0], ro, "p80", BLUE, "P80 rougher (µm)", obj_ro, f"Objetivo {fn(obj_ro, 0)} µm")
        serie(axs[1], cn, "p80", ORANGE, "P80 concentrado (µm)")
        serie(axs[2], cn, "m100", ORANGE, "% pasante malla 100 en concentrado", 95, "Objetivo 95 %")
        serie(axs[3], rel, "p80", AQUA, "P80 relave (µm)")          # sin objetivo: el 130 de la hoja Relave es copia de Rougher
        for p in ro:
            filas.append(("Rougher", fd(p["fecha"]), p["turno"], p["p80_txt"] if p["p80"] is None else fn(p["p80"], 1),
                          fn(p["p50"], 1) if p["p50"] else "< 44", fn(p["m100"], 1), "—"))
        for p in cn:
            filas.append(("Concentrado", fd(p["fecha"]), p["turno"], p["p80_txt"] if p["p80"] is None else fn(p["p80"], 1),
                          fn(p["p50"], 1) if p["p50"] else "< 44", fn(p["m100"], 1), str(p["id"] or "—")))
        for p in rel:
            filas.append(("Relave", fd(p["fecha"]), p["turno"], p["p80_txt"] if p["p80"] is None else fn(p["p80"], 1),
                          fn(p["p50"], 1) if p["p50"] else "< 44", fn(p["m100"], 1), "—"))
        pg.llenar(["Muestra", "Fecha", "Turno", "P80 (µm)", "P50 (µm)", "% pas. M100", "ID"], filas)
        pg.dibujar()

    # -- Reactivos --------------------------------------------------------------
    def pg_reac(self, R):
        pg = self.p["reac"]
        pg.limpiar()
        tv = self.turnos_vis(R)
        gt = self.cb_reac_u.currentIndex() == 1                 # g/ton en vez de mm/min
        if gt:                                                  # una copia por turno con la dosis ya convertida
            tv = [dict(r, **{k: core.g_por_ton(r, k) for k in core.REAC_G_POR_CC}) for r in tv]
        u = "g/ton" if gt else "mm/min"
        axs = pg.fig.subplots(5, 2)
        cfg = (("mibc", f"MIBC ({u})"), ("pac", f"Xantato / PAC ({u})"), ("pq733", f"PQ 733 ({u})"),
               ("pq510", f"PQ 510 ({u})"), ("dowf", f"Downfroath 250 ({u})"), ("nash", "Nivel de espuma de Rougher #1 (valor reportado)"),
               ("colchon", "Colchón de espuma cleaner (cm)"), ("m100", "% bajo malla 100 en molino 04"), ("bolas", "Adición de bolas por turno (c/u)"),
               ("bolas_kgt", "Consumo de bolas (kg/ton)"))
        for a, (k, titulo) in zip(axs.flat, cfg):
            ys = con_huecos(tv, k)
            if any(v == v for v in ys):
                if k == "bolas":                                  # adiciones discretas: barras, no línea
                    a.bar(range(len(tv)), [v if v == v else 0 for v in ys], color=BLUE, width=0.7)
                else:
                    a.plot(range(len(tv)), ys, color=BLUE, marker="o", ms=4, mec=SURFACE, mew=1)
                Hover(pg.canvas, a, [(i, v, f"{fd(tv[i]['fecha'])} {tv[i]['turno']}\n{fn(v, 1)}")
                                     for i, v in enumerate(ys) if v == v])
                eje_turnos(a, tv, 3)
            else:
                vacio(a, "Sin datos en los archivos cargados")
            a.set_title(titulo)
        for a in axs.flat[len(cfg):]:
            a.remove()
        claves = ("mibc", "pac", "pq733", "pq510", "dowf", "nash", "colchon", "m100", "bolas", "bolas_kgt")
        filas = [(fd(r["fecha"]), r["turno"]) + tuple(fn(r[k], 2 if k == "bolas_kgt" else 1) for k in claves)
                 for r in filas_con_datos(tv, claves)]
        pg.llenar(["Fecha", "Turno"] + [f"{n} ({u})" for n in ("MIBC", "Xantato", "PQ 733", "PQ 510", "Downfroath")] + ["Espuma Rougher #1", "Colchón", "% < M100", "Bolas (c/u)", "Bolas kg/ton"], filas)
        pg.dibujar()

    # -- Conciliación -----------------------------------------------------------
    def pg_conc(self, R):
        pg = self.p["conc"]
        c = R.cobertura
        self.lbl_cob.setText(
            "<b>Cobertura de datos</b><br>"
            f"Turnos con molino operando: {c['turnos_molino']} · con ley de cabeza: {c['con_ley']} · "
            f"con recuperación por leyes: {c['rec']}<br>"
            f"Lotes de concentrado: {c['lotes']} · con ley: {c['lotes_con_ley']}<br>"
            "<span style='color:#c9c8c3'>El programa no estima leyes: lo que falta aparece como pendiente.</span>")
        col = {"alta": "#fde8d8", "media": "#fff3cf", "baja": None}
        filas = [({"alta": "Alta", "media": "Media", "baja": "Baja"}[g], tema, det) for g, tema, det in R.issues]
        pg.llenar(["Gravedad", "Tema", "Detalle"], filas, [col[g] for g, _, _ in R.issues])
        pg.tabla.setColumnWidth(0, 80)
        pg.tabla.setColumnWidth(1, 260)

    # -- Exportar ---------------------------------------------------------------
    def pendientes(self):
        while self._pendientes() == 2:  # 2 = recargar / cambió la carpeta
            pass

    def _pendientes(self):
        if self.R is None:
            QMessageBox.information(self, "Pendientes", "Cargue archivos primero.")
            return
        hoy = dt.date.today()
        prox = core.proximo_miercoles(hoy)
        aviso = ("HOY es miércoles: corresponde enviar el listado." if prox == hoy
                 else f"Próximo envío: miércoles {fd(prox)}.")
        cfg = self.__dict__.setdefault("_cfg", QSettings("LuxMinerals", "PSD_Reportabilidad", self))
        carpeta = str(cfg.value("carpeta_seguimiento", "")) or None
        seg = core.sincronizar_seguimiento(core.cargar_seguimiento(carpeta), self.R.issues)
        dlg = QDialog(self)
        dlg.setWindowTitle("Pendientes para metalurgistas")
        dlg.resize(1100, 720)
        lay = QVBoxLayout(dlg)
        lay.addWidget(QLabel(f"<b>{aviso}</b> Complete estado, responsable y fecha de cierre; "
                             "se guardan solos y se conservan entre semanas."))
        fc = QHBoxLayout()
        lbl_c = QLabel()
        lbl_c.setTextInteractionFlags(Qt.TextSelectableByMouse)
        lbl_ult = QLabel()
        def refrescar_info():
            m, p = core.ultima_actualizacion(seg)
            lbl_c.setText("Carpeta del seguimiento: " + (carpeta or core.carpeta_seguimiento_defecto() + "  (solo este computador)"))
            lbl_ult.setText(f"Última actualización: {p} · {m[8:10]}-{m[5:7]}-{m[2:4]} {m[11:16]}" if m else "Última actualización: —")
        refrescar_info()
        bcar = QPushButton("Elegir carpeta compartida…")
        def elegir():
            d = QFileDialog.getExistingDirectory(dlg, "Carpeta compartida (p. ej. biblioteca de SharePoint sincronizada con OneDrive)",
                                                 carpeta or os.path.expanduser("~"))
            if d:
                cfg.setValue("carpeta_seguimiento", d)
                dlg.done(2)
        bcar.clicked.connect(elegir)
        brec = QPushButton("Recargar")
        brec.clicked.connect(lambda: dlg.done(2))
        fc.addWidget(lbl_c, 1)
        fc.addWidget(bcar)
        fc.addWidget(brec)
        lay.addLayout(fc)
        lay.addWidget(lbl_ult)
        fd_ = QHBoxLayout()
        fd_.addWidget(QLabel("Para:"))
        le = QLineEdit(str(cfg.value("destinatarios", "")))
        le.setPlaceholderText("correo1@empresa.cl; correo2@empresa.cl")
        fd_.addWidget(le, 1)
        lay.addLayout(fd_)

        tabs = QTabWidget()
        lay.addWidget(tabs, 1)
        # --- Pestaña 1: seguimiento -----------------------------------------
        filas = [(g, t, d) for g, t, d in self.R.issues]
        abiertos = {t for _, t, _ in filas}
        cerrados = [t for t, e in seg.items() if t not in abiertos and e.get("modificado")]
        cerrados.sort(key=lambda t: seg[t]["modificado"], reverse=True)
        filas += [("", t, "Ya no se detecta con los archivos cargados.") for t in cerrados[:20]]
        tb = QTableWidget(len(filas), 8)
        tb.setHorizontalHeaderLabels(["Prioridad", "Pendiente", "Detalle", "Estado",
                                      "Responsable", "Fecha de cierre", "Comentario", "Modificado"])
        tb.setWordWrap(True)
        tb.verticalHeader().setVisible(False)
        tb.setSelectionMode(QAbstractItemView.NoSelection)
        hh = tb.horizontalHeader()
        for c, w in ((0, 80), (1, 200), (3, 110), (4, 140), (5, 130), (6, 180), (7, 120)):
            tb.setColumnWidth(c, w)
        hh.setSectionResizeMode(2, QHeaderView.Stretch)
        ed = QPlainTextEdit()
        ed.setFont(QFont("Menlo" if sys.platform == "darwin" else "Consolas", 10))

        avisado = []
        def guardar_seg():
            try:
                core.guardar_seguimiento(seg, carpeta)
            except Exception as ex:
                if not avisado:
                    avisado.append(1)
                    QMessageBox.warning(dlg, "Seguimiento",
                                        f"No se pudo guardar en la carpeta del seguimiento:\n{ex}")
            refrescar_info()

        prios = [g for g, _, _ in filas]
        # (fondo, letra) por prioridad; sin prioridad = ya no se detecta
        ESTILO = {"alta": ESTADO_ALTA, "media": ESTADO_MEDIA,
                  "baja": ("#2b2b2b", "#ffffff"), "": ESTADO_CERRADO}
        tb.setStyleSheet("QTableWidget{background:#2b2b2b;color:#ffffff;gridline-color:#555555;}"
                         "QHeaderView::section{background:#3a3a3a;color:#ffffff;padding:4px;border:1px solid #555555;}")

        def pintar(r, tema):
            e = seg[tema]
            cierre = core._cierre_dt(e.get("cierre", ""))
            venc = bool(cierre and cierre < hoy and e.get("estado") != "Cerrado")
            bg, fg = ESTILO[prios[r]]
            if e.get("estado") == "Cerrado":
                bg, fg = ESTADO_CERRADO
            for c in (0, 1, 2):
                it = tb.item(r, c)
                if it:
                    it.setBackground(QColor(bg))
                    it.setForeground(QColor(fg))
                    f_ = it.font()
                    f_.setBold(venc and c == 1)
                    it.setFont(f_)
                    if c == 1:
                        it.setText(("⚠ " if venc else "") + tema)
            css = (f"QComboBox,QLineEdit,QDateEdit,QLabel{{background:{bg};color:{fg};"
                   f"border:1px solid #777777;padding:2px;}}"
                   "QComboBox QAbstractItemView{background:#2b2b2b;color:#ffffff;}"
                   f"QLineEdit[placeholderText]{{color:{fg};}}")
            for c in (3, 4, 5, 6, 7):
                w = tb.cellWidget(r, c)
                if w:
                    w.setStyleSheet(css)

        for r, (g, tema, det) in enumerate(filas):
            e = seg[tema]
            for c, txt in ((0, {"alta": "Alta", "media": "Media", "baja": "Baja"}.get(g, "—")),
                           (1, tema), (2, str(det))):
                it = QTableWidgetItem(txt)
                it.setFlags(Qt.ItemIsEnabled)
                tb.setItem(r, c, it)
            cbe = QComboBox()
            cbe.addItems(core.ESTADOS)
            cbe.setCurrentText(e.get("estado", "Pendiente"))
            tb.setCellWidget(r, 3, cbe)
            lr = QLineEdit(e.get("responsable", ""))
            lr.setPlaceholderText("Nombre")
            tb.setCellWidget(r, 4, lr)
            de = QDateEdit()
            de.setCalendarPopup(True)
            de.setDisplayFormat("dd-MM-yy")
            de.setMinimumDate(QDate(2000, 1, 1))
            de.setSpecialValueText("—")
            cd = core._cierre_dt(e.get("cierre", ""))
            de.setDate(QDate(cd.year, cd.month, cd.day) if cd else QDate(2000, 1, 1))
            tb.setCellWidget(r, 5, de)
            lc = QLineEdit(e.get("comentario", ""))
            tb.setCellWidget(r, 6, lc)
            lm = QLabel()
            tb.setCellWidget(r, 7, lm)
            def info_mod(tema=tema, lm=lm):
                e = seg[tema]
                m = e.get("modificado", "")
                lm.setText(f"{e.get('por', '')}\n{m[8:10]}-{m[5:7]}-{m[2:4]} {m[11:16]}" if m else "")
            info_mod()

            def mk(tema=tema, r=r, cbe=cbe, lr=lr, de=de, lc=lc, info_mod=info_mod):
                def f(*_):
                    e = seg[tema]
                    e["estado"] = cbe.currentText()
                    e["responsable"] = lr.text().strip()
                    qd = de.date()
                    e["cierre"] = "" if qd == QDate(2000, 1, 1) else qd.toString("yyyy-MM-dd")
                    e["comentario"] = lc.text().strip()
                    e["modificado"] = core.ahora_iso()
                    e["por"] = core.usuario_actual()
                    guardar_seg()
                    info_mod()
                    pintar(r, tema)
                    ed.setPlainText(core.mensaje_pendientes(self.R, hoy, seg))
                return f
            f = mk()
            cbe.currentTextChanged.connect(f)
            lr.editingFinished.connect(f)
            de.dateChanged.connect(f)
            lc.editingFinished.connect(f)
            pintar(r, tema)
        tb.resizeRowsToContents()
        for r in range(tb.rowCount()):
            tb.setRowHeight(r, max(tb.rowHeight(r), 34))
        tabs.addTab(tb, "Seguimiento")
        tabs.addTab(ed, "Mensaje")

        def regenerar(i):
            if i == 1:
                for w in dlg.findChildren(QLineEdit):
                    w.editingFinished.emit()  # confirma ediciones en curso
                ed.setPlainText(core.mensaje_pendientes(self.R, hoy, seg))
        tabs.currentChanged.connect(regenerar)
        ed.setPlainText(core.mensaje_pendientes(self.R, hoy, seg))

        fila = QHBoxLayout()
        bc = QPushButton("Copiar mensaje")
        bc.clicked.connect(lambda: QApplication.clipboard().setText(ed.toPlainText()))
        bg = QPushButton("Guardar .txt…")
        def guardar():
            ruta, _ = QFileDialog.getSaveFileName(
                dlg, "Guardar listado", f"Pendientes_PSD_{hoy.strftime('%d-%m-%y')}.txt", "Texto (*.txt)")
            if ruta:
                with open(ruta, "w", encoding="utf-8") as fh:
                    fh.write(ed.toPlainText())
        bg.clicked.connect(guardar)
        cb_cli = QComboBox()
        if sys.platform == "darwin":
            cb_cli.addItem("Outlook", "outlook")
            cb_cli.addItem("Mail (Mac)", "mail")
        else:
            cb_cli.addItem("Outlook", "outlook")
        cb_cli.addItem("Predeterminado del sistema", "predeterminado")
        i0 = cb_cli.findData(str(cfg.value("cliente_correo", "outlook")))
        cb_cli.setCurrentIndex(max(i0, 0))
        bm = QPushButton("Enviar por correo…")
        def enviar():
            from urllib.parse import quote
            cfg.setValue("destinatarios", le.text().strip())
            ed.setPlainText(core.mensaje_pendientes(self.R, hoy, seg))  # siempre con lo último
            texto = ed.toPlainText()
            asunto = f"Pendientes de datos PSD – corte {fd(self.R.K.get('ultimo_dia'))}"
            para = ",".join(x.strip() for x in le.text().replace(";", ",").split(",") if x.strip())
            QApplication.clipboard().setText(texto)  # respaldo
            cli = cb_cli.currentData()
            cfg.setValue("cliente_correo", cli)
            metodo = core.crear_borrador_correo(para, asunto, texto, cli) if cli != "predeterminado" else ""
            if metodo:
                return
            if cli != "predeterminado":
                QMessageBox.information(
                    dlg, "Correo", f"No se pudo abrir {cb_cli.currentText()}. "
                    "Se abrirá el correo predeterminado; el listado queda copiado: péguelo con Ctrl+V / Cmd+V.")
            cuerpo = texto
            if len(quote(texto)) > 1800:  # límite práctico de mailto
                cuerpo = "(Pegue aquí el listado: Ctrl+V / Cmd+V. Ya está copiado.)"
            url = f"mailto:{quote(para, safe='@,')}?subject={quote(asunto)}&body={quote(cuerpo)}"
            QDesktopServices.openUrl(QUrl(url))
        bm.clicked.connect(enviar)
        bx = QPushButton("Cerrar")
        bx.clicked.connect(dlg.accept)
        for w in (bc, bg):
            fila.addWidget(w)
        fila.addWidget(QLabel("Enviar con:"))
        fila.addWidget(cb_cli)
        fila.addWidget(bm)
        fila.addStretch(1)
        fila.addWidget(bx)
        lay.addLayout(fila)
        dlg.exec()
        dlg.deleteLater()

    def acerca_de(self):
        QMessageBox.information(
            self, "Acerca de",
            f"PSD · Reportabilidad — Planta Santo Domingo\n\nVersión: {VERSION}\n"
            "Las versiones numeradas (v22, v23, …) coinciden con los Releases de GitHub.\n"
            "«desarrollo» = ejecutado desde el código fuente (python psd_app.py).")

    def _png_grafico(self, pg, clave, ancho=11.0, alto=4.3, dpi=130):
        """PNG de un solo gráfico de la página (el resto oculto), con el aspecto de la pantalla."""
        import io
        fig = pg.fig
        viejo = fig.get_size_inches().copy()
        sel, fijar = pg._sel, pg._fijar_alto
        try:
            pg._sel, pg._fijar_alto = {clave}, False
            fig.set_size_inches(ancho, alto, forward=False)
            pg._aplicar_seleccion()
            buf = io.BytesIO()
            fig.savefig(buf, format="png", dpi=dpi, facecolor=fig.get_facecolor())
            return buf.getvalue()
        finally:
            pg._sel, pg._fijar_alto = sel, fijar
            fig.set_size_inches(viejo[0], viejo[1], forward=False)

    def exportar_pdf(self):
        """Resumen en PDF horizontal: el usuario marca pestañas, gráficos y tablas."""
        if not self.R:
            QMessageBox.information(self, "Resumen PDF", "Cargue primero los datos del mes.")
            return
        import json
        from PySide6.QtWidgets import QTreeWidget, QTreeWidgetItem, QDialogButtonBox
        self.pg_comp()
        nombres = {id(v): k for k, v in self.p.items()}
        dlg = QDialog(self)
        dlg.setWindowTitle("Resumen en PDF — qué incluir")
        dlg.resize(560, 640)
        lay = QVBoxLayout(dlg)
        lay.addWidget(QLabel("Marque las pestañas, gráficos y tablas que irán en el PDF.\n"
                             "En Resumen → Tabla puede elegir sección por sección o indicador por indicador.\n"
                             "Por defecto va la pestaña Resumen completa; marque más si los necesita."))
        arbol = QTreeWidget()
        arbol.setHeaderHidden(True)
        lay.addWidget(arbol, 1)
        for i in range(self.tabs.count()):
            pg = self.tabs.widget(i)
            clave = nombres.get(id(pg))
            if clave is None:
                continue
            raiz = QTreeWidgetItem(arbol, [self.tabs.tabText(i)])
            raiz.setFlags(raiz.flags() | Qt.ItemIsUserCheckable | Qt.ItemIsAutoTristate)
            raiz.setData(0, Qt.UserRole, clave)
            marcado = Qt.Checked if clave == "resumen" else Qt.Unchecked
            n = 0
            if pg.fig is not None:
                for t, _ in pg._grupos:
                    h = QTreeWidgetItem(raiz, [f"Gráfico: {t}"])
                    h.setFlags(h.flags() | Qt.ItemIsUserCheckable)
                    h.setCheckState(0, marcado)
                    h.setData(0, Qt.UserRole, ("g", pg._k(t)))
                    n += 1
            for tb, nom in ((pg.tabla, "Tabla"), (getattr(pg, "tabla2", None), "Tabla 2")):
                if tb is not None and tb.columnCount():
                    h = QTreeWidgetItem(raiz, [nom])
                    h.setFlags(h.flags() | Qt.ItemIsUserCheckable)
                    h.setCheckState(0, marcado)
                    h.setData(0, Qt.UserRole, ("t", tb))
                    n += 1
                    if clave == "resumen" and tb is pg.tabla:
                        # filas elegibles: los títulos de sección (fila sin valor) agrupan a los indicadores que siguen
                        h.setFlags(h.flags() | Qt.ItemIsAutoTristate)
                        sec = h
                        for i in range(tb.rowCount()):
                            nombre = tb.item(i, 0).text() if tb.item(i, 0) else ""
                            vacia = not any(tb.item(i, j) and tb.item(i, j).text().strip() for j in range(1, tb.columnCount()))
                            if vacia:
                                sec = QTreeWidgetItem(h, [nombre])
                                sec.setFlags(sec.flags() | Qt.ItemIsUserCheckable | Qt.ItemIsAutoTristate)
                                sec.setCheckState(0, marcado)
                                sec.setData(0, Qt.UserRole, ("fila", i))
                            else:
                                f = QTreeWidgetItem(sec, [nombre])
                                f.setFlags(f.flags() | Qt.ItemIsUserCheckable)
                                f.setCheckState(0, marcado)
                                f.setData(0, Qt.UserRole, ("fila", i))
                        h.setExpanded(False)
            if not n:
                arbol.takeTopLevelItem(arbol.indexOfTopLevelItem(raiz))
                continue
            raiz.setCheckState(0, marcado)
            raiz.setExpanded(clave == "resumen")
        fila = QHBoxLayout()
        b1, b2 = QPushButton("Marcar todo"), QPushButton("Desmarcar todo")
        def todo(est):
            for j in range(arbol.topLevelItemCount()):
                arbol.topLevelItem(j).setCheckState(0, est)
        b1.clicked.connect(lambda: todo(Qt.Checked))
        b2.clicked.connect(lambda: todo(Qt.Unchecked))
        fila.addWidget(b1)
        fila.addWidget(b2)
        fila.addStretch(1)
        b3, b4 = QPushButton("Guardar como preferida"), QPushButton("Cargar preferida")
        b3.setToolTip("Guarda lo que está marcado (por nombre de pestaña, gráfico, tabla e indicador) para la próxima vez")
        b4.setToolTip("Vuelve a marcar la selección guardada como preferida")
        fila.addWidget(b3)
        fila.addWidget(b4)
        lay.addLayout(fila)

        def hojas(it=None):
            """Ítems sin hijos (lo elegible de verdad) con su identificador estable: nombres, no posiciones."""
            res = []
            def rec_(x, ruta):
                if x.childCount() == 0:
                    res.append((ruta, x))
                for q in range(x.childCount()):
                    c = x.child(q)
                    nom = c.text(0)
                    if nom.startswith("Gráfico: "):          # título dependiente de datos: clave normalizada
                        nom = "Gráfico: " + Pagina._k(nom[9:])
                    rec_(c, ruta + "/" + nom)
            for j in range(arbol.topLevelItemCount()):
                r_ = arbol.topLevelItem(j)
                rec_(r_, str(r_.data(0, Qt.UserRole)))
            return res

        def guardar_pref():
            marcadas = [ruta for ruta, it in hojas() if it.checkState(0) == Qt.Checked]
            todas = [ruta for ruta, _ in hojas()]
            self._c().setValue("pdf_preferida", json.dumps(dict(marcadas=marcadas, todas=todas), ensure_ascii=False))
            QMessageBox.information(dlg, "Preferida", f"Selección guardada como preferida ({len(marcadas)} elementos).")

        def cargar_pref(avisar=True):
            crudo = self._c().value("pdf_preferida", "")
            try:
                cr = json.loads(crudo) if crudo else None
                if isinstance(cr, list):                       # formato antiguo: solo las marcadas
                    cr = dict(marcadas=cr, todas=None)
                guardadas = set(cr["marcadas"]) if cr else None
                universo = set(cr["todas"]) if cr and cr.get("todas") else None
            except Exception:
                guardadas = universo = None
            if guardadas is None:
                if avisar:
                    QMessageBox.information(dlg, "Preferida", "Todavía no hay una selección preferida guardada.")
                return False
            nuevos = 0
            for ruta, it in hojas():
                it.setCheckState(0, Qt.Checked if ruta in guardadas else Qt.Unchecked)
                if universo is not None and ruta not in universo:
                    nuevos += 1
            self._pref_nuevos = nuevos
            return True
        b3.clicked.connect(guardar_pref)
        b4.clicked.connect(lambda: cargar_pref(True))
        if cargar_pref(False):
            n_ = getattr(self, "_pref_nuevos", 0)
            lay.insertWidget(1, QLabel("Se cargó la selección preferida (puede cambiarla; «Marcar todo» / «Desmarcar todo» la reemplazan)."
                                       + (f"\n{n_} elementos nuevos sin marcar (no existían cuando la guardó)." if n_ else "")))
        bb = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        bb.button(QDialogButtonBox.Ok).setText("Generar PDF…")
        bb.accepted.connect(dlg.accept)
        bb.rejected.connect(dlg.reject)
        lay.addWidget(bb)
        if dlg.exec() != QDialog.Accepted:
            return
        elegidos = []
        for j in range(arbol.topLevelItemCount()):
            raiz = arbol.topLevelItem(j)
            gs, ts = [], []
            for k in range(raiz.childCount()):
                h = raiz.child(k)
                tipo, v = h.data(0, Qt.UserRole)
                if tipo == "t" and h.childCount():          # tabla con filas elegibles (Resumen)
                    filas = []
                    def reunir(it):
                        for q in range(it.childCount()):
                            c = it.child(q)
                            if c.childCount():
                                reunir(c)
                            elif c.checkState(0) == Qt.Checked:
                                filas.append(c.data(0, Qt.UserRole)[1])
                    reunir(h)
                    # un título de sección va si alguna de sus filas va
                    tit = [h.child(q) for q in range(h.childCount()) if h.child(q).childCount()]
                    for sc in tit:
                        if sc.checkState(0) != Qt.Unchecked:
                            filas.append(sc.data(0, Qt.UserRole)[1])
                    if filas:
                        ts.append((v, sorted(set(filas))))
                elif h.checkState(0) == Qt.Checked:
                    (gs if tipo == "g" else ts).append(v)
            if gs or ts:
                elegidos.append((raiz.data(0, Qt.UserRole), raiz.text(0), gs, ts))
        if not elegidos:
            QMessageBox.information(self, "Resumen PDF", "No marcó nada para incluir.")
            return
        ym = self.datos.mes
        ruta, _ = QFileDialog.getSaveFileName(
            self, "Guardar resumen PDF", "PSD_Resumen" + (f"_{core.clave_mes(ym)}" if ym else "") + ".pdf", "PDF (*.pdf)")
        if not ruta:
            return
        self.generar_pdf(ruta, elegidos)
        QMessageBox.information(self, "Resumen PDF", f"PDF guardado en:\n{ruta}")

    def generar_pdf(self, ruta, elegidos):
        """elegidos: [(clave_pagina, titulo_pestaña, [claves de gráficos], [tablas])]."""
        import base64
        from PySide6.QtGui import QTextDocument, QPageLayout
        from PySide6.QtPrintSupport import QPrinter
        mes = core.clave_mes(self.datos.mes) if getattr(self.datos, "mes", None) else "todos los datos"
        html = ["<h1>PSD · Reportabilidad — Planta Santo Domingo</h1>"
                f"<p>Mes: {mes} · versión {VERSION} · {dt.datetime.now():%d-%m-%y %H:%M}</p>"]
        QApplication.setOverrideCursor(Qt.WaitCursor)
        try:
            for n, (clave, titulo, gs, ts) in enumerate(elegidos):
                pg = self.p[clave]
                html.append(f'<h2 style="page-break-before:{"always" if n else "auto"}">{titulo}</h2>')
                for g in gs:
                    png = self._png_grafico(pg, g)
                    html.append('<p><img src="data:image/png;base64,' + base64.b64encode(png).decode() +
                                '" width="1000"></p>')
                for t in ts:
                    solo = None
                    if isinstance(t, tuple):
                        t, solo = t
                    html.append('<table border="1" cellspacing="0" cellpadding="3" style="font-size:8pt"><tr>' +
                                "".join(f"<th>{t.horizontalHeaderItem(j).text()}</th>" for j in range(t.columnCount())) + "</tr>")
                    for i in range(t.rowCount()):
                        if solo is not None and i not in solo:
                            continue
                        html.append("<tr>" + "".join(
                            f"<td>{t.item(i, j).text() if t.item(i, j) else ''}</td>" for j in range(t.columnCount())) + "</tr>")
                    html.append("</table><p></p>")
            pr = QPrinter(QPrinter.HighResolution)
            pr.setOutputFormat(QPrinter.PdfFormat)
            pr.setOutputFileName(ruta)
            pr.setPageOrientation(QPageLayout.Landscape)
            doc = QTextDocument()
            doc.setHtml("".join(html))
            doc.print_(pr)
        finally:
            QApplication.restoreOverrideCursor()
            self.refrescar()

    def imprimir(self):
        """Imprime (o guarda como PDF) la pestaña actual: título, gráficos y tabla."""
        import base64
        import io
        from PySide6.QtGui import QTextDocument, QPageLayout
        from PySide6.QtPrintSupport import QPrinter, QPrintDialog
        pg = self.tabs.currentWidget()
        if not hasattr(pg, "fig"):
            return
        titulo = self.tabs.tabText(self.tabs.currentIndex())
        mes = core.clave_mes(self.datos.mes) if getattr(self.datos, "mes", None) else "todos los datos"
        html = [f"<h2>PSD · Reportabilidad — {titulo}</h2><p>Mes: {mes} · versión {VERSION} · "
                f"{dt.datetime.now():%d-%m-%y %H:%M}</p>"]
        try:
            buf = io.BytesIO()
            pg.fig.savefig(buf, format="png", dpi=130, facecolor="white")
            html.append('<p><img src="data:image/png;base64,' + base64.b64encode(buf.getvalue()).decode() +
                        '" width="1000"></p>')
        except Exception:
            pass
        t = getattr(pg, "tabla", None)
        if getattr(pg, "seleccion_activa", lambda: False)():
            t = None   # con gráficos elegidos se imprime solo la selección
        if t is not None and t.columnCount():
            html.append('<table border="1" cellspacing="0" cellpadding="3" style="font-size:8pt"><tr>' +
                        "".join(f"<th>{t.horizontalHeaderItem(j).text()}</th>" for j in range(t.columnCount())) + "</tr>")
            for i in range(t.rowCount()):
                html.append("<tr>" + "".join(
                    f"<td>{t.item(i, j).text() if t.item(i, j) else ''}</td>" for j in range(t.columnCount())) + "</tr>")
            html.append("</table>")
        pr = QPrinter(QPrinter.HighResolution)
        pr.setPageOrientation(QPageLayout.Landscape)
        dlg = QPrintDialog(pr, self)
        dlg.setWindowTitle("Imprimir / guardar como PDF")
        if dlg.exec() != QPrintDialog.Accepted:
            return
        doc = QTextDocument()
        doc.setHtml("".join(html))
        doc.print_(pr)

    def exportar_ppt(self, ruta=None):
        if not self.R:
            QMessageBox.information(self, "Presentación", "Cargue primero los datos del mes.")
            return False
        ym = self.datos.mes
        avisar = not isinstance(ruta, str)   # clicked(bool) llega como ruta=False
        if avisar:
            nombre = "KPI_Planta" + (f"_{core.clave_mes(ym)}" if ym else "") + ".pptx"
            ruta, _ = QFileDialog.getSaveFileName(self, "Guardar presentación", nombre, "PowerPoint (*.pptx)")
            if not ruta:
                return False
        try:
            import psd_pptx
            meses = ["Enero", "Febrero", "Marzo", "Abril", "Mayo", "Junio", "Julio", "Agosto", "Septiembre",
                     "Octubre", "Noviembre", "Diciembre"]
            psd_pptx.generar(self.R, ruta, meses[ym[1] - 1] if ym else None)
        except Exception as e:
            QMessageBox.warning(self, "Presentación", f"No se pudo generar la presentación:\n{e}")
            return False
        if avisar:
            QMessageBox.information(self, "Presentación", f"Presentación guardada en:\n{ruta}")
        return True

    def guardar_reportes_compartida(self):
        """Guarda el Excel y la presentación del mes seleccionado en la carpeta compartida (Reportes/AAAA-MM)."""
        if not self.R:
            QMessageBox.information(self, "Guardar reportes", "Cargue primero los datos del mes.")
            return
        carpeta = self.carpeta_compartida()
        if not carpeta:
            self.elegir_carpeta_compartida()
            carpeta = self.carpeta_compartida()
            if not carpeta:
                return
        ym = self.datos.mes
        clave = core.clave_mes(ym) if ym else "todos"
        dest = os.path.join(carpeta, "Reportes", clave)
        try:
            os.makedirs(dest, exist_ok=True)
            x = os.path.join(dest, f"PSD_Reportabilidad_{clave}.xlsx")
            p = os.path.join(dest, f"KPI_Planta_{clave}.pptx")
            self.exportar(x)
            ok = self.exportar_ppt(p)
        except Exception as ex:
            QMessageBox.warning(self, "Guardar reportes", f"No se pudo guardar en la carpeta compartida:\n{ex}")
            return
        QMessageBox.information(
            self, "Guardar reportes",
            f"Guardado en la carpeta compartida:\n{dest}\n\n• {os.path.basename(x)}\n" +
            (f"• {os.path.basename(p)}" if ok else "• (la presentación no se pudo generar)") +
            "\n\nSi ya existían archivos del mes, se reemplazaron.")

    def exportar(self, ruta=None):
        if not self.R:
            return
        if not isinstance(ruta, str):      # clicked(bool) llega como ruta=False
            ruta, _ = QFileDialog.getSaveFileName(self, "Guardar informe",
                "PSD_Reportabilidad" + (f"_{core.clave_mes(self.datos.mes)}" if self.datos.mes else "") + ".xlsx", "Excel (*.xlsx)")
            if not ruta:
                return
            avisar = True
        else:
            avisar = False
        from openpyxl import Workbook
        self.pg_comp()
        R, K = self.R, self.R.K
        wb = Workbook()
        ws = wb.active
        ws.title = "Resumen"
        pg = self.p["resumen"].tabla
        ws.append([pg.horizontalHeaderItem(j).text() for j in range(pg.columnCount())])
        for i in range(pg.rowCount()):
            ws.append([pg.item(i, j).text() for j in range(pg.columnCount())])
        for nombre, pagina in (("Operación", "oper"), ("Agua de mar", "agua"), ("Recepción", "recep"), ("Lotes recibidos", "lotes"), ("Acopio", "acopio"), ("Leyes", "leyes"), ("Recuperación", "rec"),
                               ("Filtrado lotes", "filt"), ("P80", "p80"), ("Reactivos", "reac"), ("Conciliación", "conc"), ("Comparación de meses", "comp")):
            t = self.p[pagina].tabla
            if t.columnCount() == 0:
                continue
            w = wb.create_sheet(nombre)
            w.append([t.horizontalHeaderItem(j).text() for j in range(t.columnCount())])
            for i in range(t.rowCount()):
                w.append([t.item(i, j).text() for j in range(t.columnCount())])
            t2 = getattr(self.p[pagina], "tabla2", None)
            if pagina == "agua" and t2 is not None and t2.columnCount():
                w2 = wb.create_sheet("Agua semanal")
                w2.append([t2.horizontalHeaderItem(j).text() for j in range(t2.columnCount())])
                for i in range(t2.rowCount()):
                    w2.append([t2.item(i, j).text() if t2.item(i, j) else "" for j in range(t2.columnCount())])
        wb.save(ruta)
        if avisar:
            QMessageBox.information(self, "Exportado", f"Informe guardado en:\n{ruta}")


def aplicar_tema(app):
    """Tema oscuro para toda la ventana (Fusion + paleta)."""
    from PySide6.QtGui import QPalette
    app.setStyle("Fusion")
    p = QPalette()
    c = QColor
    for rol, col in ((QPalette.Window, "#232322"), (QPalette.WindowText, "#f2f2f0"),
                     (QPalette.Base, "#1a1a19"), (QPalette.AlternateBase, "#242423"),
                     (QPalette.Text, "#f2f2f0"), (QPalette.Button, "#2f2f2d"),
                     (QPalette.ButtonText, "#f2f2f0"), (QPalette.BrightText, "#ffeb3b"),
                     (QPalette.Highlight, "#3a8ae6"), (QPalette.HighlightedText, "#ffffff"),
                     (QPalette.ToolTipBase, "#2b2b29"), (QPalette.ToolTipText, "#f2f2f0"),
                     (QPalette.PlaceholderText, "#8a8984"), (QPalette.Link, "#7fb2f0"),
                     (QPalette.Light, "#4a4a47"), (QPalette.Midlight, "#3a3a38"),
                     (QPalette.Dark, "#151514"), (QPalette.Mid, "#2a2a28"), (QPalette.Shadow, "#000000")):
        p.setColor(rol, c(col))
    for rol in (QPalette.WindowText, QPalette.Text, QPalette.ButtonText):
        p.setColor(QPalette.Disabled, rol, c("#7a7975"))
    app.setPalette(p)
    app.setStyleSheet("QToolTip{background:#2b2b29;color:#f2f2f0;border:1px solid #6b6a65;}"
                      "QHeaderView::section{background:#2f2f2d;color:#f2f2f0;padding:4px;"
                      "border:1px solid #3d3d3a;}"
                      "QTableView{gridline-color:#3d3d3a;}")


def main(argv):
    app = QApplication(argv)
    aplicar_tema(app)
    f = app.font()
    f.setPointSize(10)
    app.setFont(f)
    v = Ventana()
    v.show()
    archivos = [a for a in argv[1:] if os.path.isfile(a)]
    if archivos:
        v.cargar(archivos)
    return app.exec()


if __name__ == "__main__":
    sys.exit(main(sys.argv))
