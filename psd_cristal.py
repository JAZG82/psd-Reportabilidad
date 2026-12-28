"""Estilo «cristal» (glassmorphism sobre malla de degradados verdes) y leyendas fuera del área de trazado.

- `aplicar(estilo)`: fija el estilo global ("cristal", "sutil" o "clasico") y los rcParams que dependen de él.
  Hay que llamarlo ANTES de crear/redibujar las figuras (los ejes toman el color de fondo al crearse).
- `preparar(fig, apilado)`: se llama tras dibujar los gráficos de una página: saca las leyendas del área de
  trazado (siempre, en cualquier estilo) y, en estilo cristal, instala el lienzo de fondo.
- `FondoCristal`: artista de figura (zorder muy bajo) que pinta la malla de degradados (cacheada por tamaño) y un
  panel redondeado translúcido con borde luminoso detrás de cada gráfico. Se dibuja al renderizar, así sigue el
  tamaño, el scroll y las exportaciones (PNG/PDF) sin código extra.
"""
import contextlib

import matplotlib
import matplotlib.axes
import numpy as np
from matplotlib.artist import Artist
from matplotlib.patches import FancyBboxPatch
from matplotlib.transforms import IdentityTransform, offset_copy

ESTILOS = {"cristal": "Cristal", "sutil": "Cristal sutil", "clasico": "Clásico"}
ESTILO = "cristal"

# (intensidad de la malla, opacidad del panel) por variante de cristal
_PARAM = {"cristal": dict(malla=1.0, panel=0.52), "sutil": dict(malla=0.55, panel=0.68)}

FONDO_BASE = "#04150f"      # color de la figura bajo la malla (y respaldo si no se pudiera pintar la imagen)
SURFACE_CLASICO = "#1a1a19"
GRID_CLASICO = "#3d3d3a"


def activo():
    return ESTILO in _PARAM


def aplicar(estilo):
    """Fija el estilo y los rcParams asociados. Devuelve el estilo efectivo."""
    global ESTILO
    ESTILO = estilo if estilo in ESTILOS else "cristal"
    rc = matplotlib.rcParams
    if activo():
        rc.update({"figure.facecolor": FONDO_BASE, "axes.facecolor": "none", "axes.edgecolor": "#79a896",
                   "grid.color": "#dffff0", "grid.alpha": 0.13, "savefig.facecolor": FONDO_BASE})
    else:
        rc.update({"figure.facecolor": SURFACE_CLASICO, "axes.facecolor": SURFACE_CLASICO, "axes.edgecolor": GRID_CLASICO,
                   "grid.color": GRID_CLASICO, "grid.alpha": 1.0, "savefig.facecolor": "auto"})
    return ESTILO


# ------------------------------------------------------------------ malla de degradados
_cache = {}

# focos (x, y relativos al mosaico, color RGB, radio relativo, peso): oscuros → esmeralda → verde azulado
_FOCOS = [
    (0.10, 0.12, (0.02, 0.30, 0.20), 0.55, 1.00),
    (0.88, 0.20, (0.00, 0.40, 0.36), 0.50, 0.95),
    (0.45, 0.45, (0.03, 0.46, 0.27), 0.60, 0.85),
    (0.12, 0.78, (0.05, 0.36, 0.30), 0.55, 0.90),
    (0.92, 0.85, (0.12, 0.50, 0.30), 0.45, 0.80),
    (0.60, 0.98, (0.00, 0.28, 0.30), 0.50, 0.90),
]


def malla(w, h, intensidad=1.0):
    """Imagen RGBA uint8 (h×w, fila 0 = arriba) con la malla de degradados; se cachea por tamaño."""
    w, h = max(int(w), 2), max(int(h), 2)
    # se genera en tamaños «escalonados» y se recorta: al redimensionar la ventana no se regenera en cada píxel
    qw, qh = -(-w // 192) * 192, -(-h // 384) * 384
    clave = (qw, qh, round(intensidad, 2))
    if clave in _cache:
        return _cache[clave][:h, :w]
    w0, h0 = w, h
    w, h = qw, qh
    esc = 8
    lw, lh = max(w // esc, 2) + 1, max(h // esc, 2) + 1
    xs = (np.arange(lw) * esc)[None, :].astype(np.float32)
    ys = (np.arange(lh) * esc)[:, None].astype(np.float32)
    mosaico = max(900.0, w * 0.55)            # el patrón se repite hacia abajo en lienzos altos
    base = np.array((0.012, 0.075, 0.055), np.float32)
    col = np.zeros((lh, lw, 3), np.float32) + base
    peso = np.zeros((lh, lw), np.float32)
    k0 = int(-1)
    for k in range(k0, int(h // mosaico) + 2):
        for fx, fy, rgb, rad, p in _FOCOS:
            cx, cy = fx * w, (k + fy) * mosaico
            r = rad * max(w * 0.8, mosaico * 0.9)
            g = np.exp(-(((xs - cx) ** 2 + (ys - cy) ** 2) / (2 * (r * 0.5) ** 2))).astype(np.float32) * p
            col += g[..., None] * (np.array(rgb, np.float32) - base) * intensidad * 0.9
            peso += g
    col = np.clip(col, 0, 1)
    # ampliar a tamaño completo (interpolación bilineal separable)
    xi = np.linspace(0, lw - 1.001, w, dtype=np.float32)
    yi = np.linspace(0, lh - 1.001, h, dtype=np.float32)
    x0 = xi.astype(np.int32)
    fx_ = (xi - x0)[None, :, None]
    t = col[:, x0, :] * (1 - fx_) + col[:, x0 + 1, :] * fx_
    y0 = yi.astype(np.int32)
    fy_ = (yi - y0)[:, None, None]
    full = t[y0] * (1 - fy_) + t[y0 + 1] * fy_
    rng = np.random.default_rng(7)
    full += (rng.random((h, w, 1), dtype=np.float32) - 0.5) * (1.6 / 255)    # evita bandas de color
    out = np.empty((h, w, 4), np.uint8)
    out[..., :3] = np.clip(full * 255 + 0.5, 0, 255).astype(np.uint8)
    out[..., 3] = 255
    if len(_cache) >= 3:
        _cache.pop(next(iter(_cache)))
    _cache[clave] = out
    return out[:h0, :w0]


_brillo = {}


def _brillo_img(w, h):
    """Degradado blanco translúcido (más claro arriba-izquierda) para el brillo del cristal; cacheado."""
    w, h = max(int(w), 2), max(int(h), 2)
    if (w, h) in _brillo:
        return _brillo[(w, h)]
    u = np.linspace(0, 1, w, dtype=np.float32)[None, :]
    v = np.linspace(0, 1, h, dtype=np.float32)[:, None]
    a = np.clip(1 - (v * 1.6 + u * 0.35), 0, 1) ** 1.6 * 0.10
    img = np.empty((h, w, 4), np.uint8)
    img[..., :3] = 255
    img[..., 3] = (a * 255).astype(np.uint8)
    if len(_brillo) >= 24:
        _brillo.pop(next(iter(_brillo)))
    _brillo[(w, h)] = img
    return img


# ------------------------------------------------------------------ artista de fondo
def _grupos(fig):
    """Ejes visibles agrupados por posición (un eje gemelo comparte posición con el principal)."""
    g = {}
    for ax in fig.axes:
        if not ax.get_visible():
            continue
        p = ax.get_subplotspec()
        k = (p.rowspan.start, p.rowspan.stop, p.colspan.start, p.colspan.stop, id(p.get_gridspec())) if p else id(ax)
        g.setdefault(k, []).append(ax)
    return list(g.values())


class FondoCristal(Artist):
    """Malla de degradados + panel de cristal redondeado detrás de cada gráfico visible."""

    def __init__(self, apilado=True):
        super().__init__()
        self.set_zorder(-100)
        self.apilado = apilado
        self.plano = False          # True: sin imágenes (exportaciones vectoriales ligeras)

    def draw(self, renderer):
        fig = self.figure
        if not self.get_visible() or fig is None or not activo():
            return
        prm = _PARAM[ESTILO]
        W, H = fig.bbox.width, fig.bbox.height
        esc = fig.dpi / 100.0
        gc = renderer.new_gc()
        if not self.plano:
            try:
                renderer.draw_image(gc, 0, 0, malla(round(W), round(H), prm["malla"])[::-1])
            except Exception:
                pass
        gc.restore()
        grupos = _grupos(fig)
        clave = (round(W), round(H), tuple((id(ax), tuple(round(v, 4) for v in ax.get_position().bounds), getattr(ax, "_psd_leg_pt", 0))
                                            for axs in grupos for ax in axs))
        if getattr(self, "_clave", None) == clave:       # el cuadro de cada panel solo se recalcula si cambió el diseño
            cajas = [list(c) for c in self._cajas]
        else:
            cajas = []
            for axs in grupos:
                bbs = []
                for ax in axs:
                    try:
                        bb = ax.get_tightbbox(renderer)
                    except Exception:
                        bb = None
                    if bb is not None and bb.width > 0:
                        bbs.append(bb)
                if not bbs:
                    continue
                cajas.append([min(b.x0 for b in bbs), min(b.y0 for b in bbs), max(b.x1 for b in bbs), max(b.y1 for b in bbs)])
            self._clave, self._cajas = clave, [list(c) for c in cajas]
        if not cajas:
            return
        mx, my = 9 * esc, 8 * esc
        if self.apilado and len(cajas) > 0:
            lx0 = min(c[0] for c in cajas); lx1 = max(c[2] for c in cajas)
            for c in cajas:
                c[0], c[2] = lx0, lx1
        rad = 16 * esc
        for x0, y0, x1, y1 in cajas:
            x0 = max(x0 - mx, 5 * esc); x1 = min(x1 + mx, W - 5 * esc)
            y0 = max(y0 - my, 3 * esc); y1 = min(y1 + my, H - 3 * esc)
            w, h = x1 - x0, y1 - y0
            if w < 10 or h < 10:
                continue
            self._panel(renderer, x0, y0, w, h, rad, esc, prm["panel"])

    def _panel(self, renderer, x, y, w, h, rad, esc, opac):
        fig = self.figure
        tr = IdentityTransform()

        def parche(dx, dy, ww, hh, r, **kw):
            p = FancyBboxPatch((x + dx, y + dy), ww, hh, boxstyle=f"round,pad=0,rounding_size={r}",
                               transform=tr, **kw)
            p.set_figure(fig)
            return p

        # sombra suave (dos capas)
        for d, a in ((5, 0.10), (2.5, 0.12)):
            parche(0, -d * esc, w, h, rad, fc=(0, 0.04, 0.02, a), ec="none", lw=0).draw(renderer)
        # cuerpo del cristal (verde muy oscuro translúcido: asegura contraste del texto)
        cuerpo = parche(0, 0, w, h, rad, fc=(0.02, 0.10, 0.075, opac), ec="none", lw=0)
        cuerpo.draw(renderer)
        # brillo: degradado blanco recortado al panel
        if not self.plano:
            try:
                gc = renderer.new_gc()
                from matplotlib.transforms import TransformedPatchPath
                gc.set_clip_path(TransformedPatchPath(cuerpo))
                gh = int(min(h, 140 * esc))
                renderer.draw_image(gc, x, y + h - gh, _brillo_img(int(w), gh)[::-1])
                gc.restore()
            except Exception:
                pass
        # borde luminoso: línea exterior clara + línea interior tenue
        parche(0, 0, w, h, rad, fc="none", ec=(0.78, 1.0, 0.90, 0.34), lw=1.1 * esc).draw(renderer)
        i = 1.6 * esc
        parche(i, i, w - 2 * i, h - 2 * i, max(rad - i, 2), fc="none", ec=(1, 1, 1, 0.06), lw=0.8 * esc).draw(renderer)


def instalar(fig, apilado=True):
    """Añade (una sola vez por figura) el fondo de cristal; lo quita en estilo clásico."""
    ex = [a for a in fig.artists if isinstance(a, FondoCristal)]
    if not activo():
        for a in ex:
            a.remove()
        return
    if ex:
        ex[0].apilado = apilado
        return
    a = FondoCristal(apilado)
    fig.add_artist(a)
    a.set_zorder(-100)
    fig.set_facecolor(FONDO_BASE)


# ------------------------------------------------------------------ leyendas fuera del gráfico
_legend_orig = matplotlib.axes.Axes.legend


def _legend_registrada(self, *a, **k):
    """Axes.legend que recuerda con qué argumentos se creó (para poder reordenarla en columnas sin perder handles)."""
    leg = _legend_orig(self, *a, **k)
    if leg is not None:
        base = {x: y for x, y in k.items() if x not in ("loc", "bbox_to_anchor", "ncol", "ncols", "bbox_transform")}
        leg._psd_base = (a, base)
    return leg


matplotlib.axes.Axes.legend = _legend_registrada


def _renderer(fig):
    try:
        return fig.canvas.get_renderer()
    except Exception:
        from matplotlib.backends.backend_agg import FigureCanvasAgg
        return FigureCanvasAgg(fig).get_renderer()


def _ancho_pt(leg, rend, dpi):
    return leg.get_window_extent(rend).width * 72 / dpi


def _reflujo(ax, leg, rend, ancho):
    """Reordena la leyenda en tantas columnas como quepan en `ancho` puntos (lo más horizontal posible)."""
    base = getattr(leg, "_psd_base", None)
    if base is None:
        return leg
    if getattr(leg, "_psd_ancho", None) == round(ancho):
        return leg
    n = len(leg.texts)
    dpi = ax.figure.dpi
    nuevo = leg
    for nc in range(max(n, 1), 0, -1):
        a, k = base
        nuevo = _legend_orig(ax, *a, ncols=nc, **k)
        nuevo._psd_base = base
        if _ancho_pt(nuevo, rend, dpi) <= ancho:
            break
    nuevo._psd_ancho = round(ancho)
    return nuevo


def sacar_leyendas(fig, apilado=True):
    """Mueve las leyendas de cada gráfico a una banda sobre el área de trazado (bajo el título), en filas que quepan
    en el ancho disponible, y sube el título lo necesario. Guarda en `ax._psd_leg_pt` los puntos que ocupan las
    leyendas (para que el diseño manual reserve espacio). Devuelve True si cambió el espacio reservado. Idempotente."""
    try:
        rend = _renderer(fig)
    except Exception:
        return False
    dpi = fig.dpi
    ancho = fig.get_figwidth() * 72 * (0.84 if apilado else 0.40)
    cambio = False
    for axs in _grupos(fig):
        legs = []
        for ax in axs:
            leg = ax.get_legend()
            if leg is not None and leg.get_visible():
                legs.append((ax, _reflujo(ax, leg, rend, ancho)))
        desp = 0.0                      # puntos acumulados hacia arriba
        medidas = [(l.get_window_extent(rend).width * 72 / dpi, l.get_window_extent(rend).height * 72 / dpi) for _, l in legs]
        misma_fila = len(legs) == 2 and medidas[0][0] + medidas[1][0] + 18 <= ancho
        for k, (ax, leg) in enumerate(legs):
            w, h = medidas[k]
            if misma_fila and k == 1:
                tr = offset_copy(ax.transAxes, fig=fig, x=2, y=2, units="points")
                leg.set_loc("lower right")
                leg.set_bbox_to_anchor((1, 1), transform=tr)
            else:
                tr = offset_copy(ax.transAxes, fig=fig, x=-2, y=desp + 2, units="points")
                leg.set_loc("lower left")
                leg.set_bbox_to_anchor((0, 1), transform=tr)
                desp += h + 1
            leg.set_in_layout(True)
        total = desp
        for ax in axs:
            if abs(getattr(ax, "_psd_leg_pt", -1) - total) > 0.5:
                cambio = True
            ax._psd_leg_pt = total
            if total > 0:
                try:
                    ax._set_title_offset_trans(float(total + 8))
                except Exception:
                    pass
    return cambio


def preparar(fig, apilado=True, al_cambiar=None):
    """Tras dibujar los gráficos de una página. `al_cambiar()` se llama si, al cambiar el ancho de la figura, las
    leyendas necesitan otro espacio (la página recalcula su diseño)."""
    sacar_leyendas(fig, apilado)
    instalar(fig, apilado)
    fig._psd_cb = (apilado, al_cambiar)
    canvas = fig.canvas
    if canvas is not None and not getattr(canvas, "_psd_resize_cn", False):
        canvas._psd_resize_cn = True

        def al_redimensionar(ev, fig=fig):
            apil, cb = getattr(fig, "_psd_cb", (True, None))
            if sacar_leyendas(fig, apil) and cb is not None:
                cb()

        canvas.mpl_connect("resize_event", al_redimensionar)


@contextlib.contextmanager
def modo_plano(fig):
    """Dibuja la figura con el aspecto clásico (fondo liso oscuro) durante una exportación (p. ej. SVG del visor)."""
    ocultos = [a for a in fig.artists if isinstance(a, FondoCristal)]
    fc = fig.get_facecolor()
    parches = [(ax, ax.patch.get_visible(), ax.patch.get_facecolor()) for ax in fig.axes]
    try:
        for a in ocultos:
            a.set_visible(False)
        fig.set_facecolor(SURFACE_CLASICO)
        for ax in fig.axes:
            ax.patch.set_visible(True)
            ax.patch.set_facecolor(SURFACE_CLASICO)
        yield
    finally:
        for a in ocultos:
            a.set_visible(True)
        fig.set_facecolor(fc)
        for ax, v, c in parches:
            ax.patch.set_visible(v)
            ax.patch.set_facecolor(c)
