"""Núcleo de lectura y cálculo de PSD Analisis Corrientes.

Lee las planillas de la planta (Log de Muestras, Control Muestras, Reporte Jefe de Turno,
P80, Filtrado oficial) y calcula balance, leyes, recuperaciones y conciliación.
No inventa datos: lo que no está en las planillas queda vacío (None).
"""
import datetime as dt
import re
import unicodedata
from collections import defaultdict
from openpyxl import load_workbook

TURNOS = ("TA", "TB")


# ----------------------------------------------------------------- utilidades
def num(v):
    if isinstance(v, bool) or v is None:
        return None
    if isinstance(v, (int, float)):
        return float(v)
    if isinstance(v, str):
        s = v.strip().replace(",", ".")
        try:
            return float(s)
        except ValueError:
            return None
    return None


def fecha(v):
    if isinstance(v, dt.datetime):
        return v.date()
    if isinstance(v, dt.date):
        return v
    if isinstance(v, str):
        try:
            return dt.date.fromisoformat(v.strip()[:10])
        except ValueError:
            return None
    return None


def turno(v):
    if v is None:
        return None
    s = str(v).strip().upper()
    if s in ("A", "TA"):
        return "TA"
    if s in ("B", "TB"):
        return "TB"
    return None


def fx(v, n=1):
    """Número con coma decimal y punto de miles."""
    return f"{v:,.{n}f}".replace(",", "X").replace(".", ",").replace("X", ".")


def fmt_fecha(d):
    return d.strftime("%d-%m-%y")


def tipo_archivo(wb):
    n = set(wb.sheetnames)
    if "Registro-Lotes" in n:
        return "recepcion"
    if "Log Muestras" in n:
        return "log"
    if "Ingresar Datos" in n:
        return "control"
    if {"R(1)", "RESUMEN"} <= n:
        return "jefe"
    if {"Concentrado", "Rouger"} <= n:
        return "p80"
    if "CONC FILTRADO" in n:
        return "oficial"
    return None


def tipo_de_archivo(ruta):
    """(tipo, nombres de hojas) abriendo el libro en modo liviano; no lee las celdas (rápido incluso en archivos grandes)."""
    wb = load_workbook(ruta, read_only=True)
    try:
        return tipo_archivo(wb), list(wb.sheetnames)
    finally:
        wb.close()


NOMBRES = {
    "log": "Log de Muestras (leyes)",
    "control": "Control Muestras (asignación)",
    "jefe": "Reporte Jefe de Turno",
    "recepcion": "Recepción y lotes de chancado",
    "p80": "P80 granulometría",
    "oficial": "Filtrado oficial (V-S humedad)",
}


# ------------------------------------------------------------------- datos
RE_MET = re.compile(r"MET[-\s]*(\d+)")


RE_LOTE = re.compile(r"LOTE\s*(\d+)")


def _t(v):
    """Toneladas: las hojas antiguas están en kg y las recientes en t."""
    if v is None:
        return None
    return v / 1000.0 if abs(v) > 1000 else v


def _fecha_valida(v):
    if isinstance(v, dt.datetime):
        v = v.date()
    return v if isinstance(v, dt.date) and v.year >= 2025 else None


def leer_registro(ws):
    """Registro-Lotes: cada lote ocupa un bloque Bruto / Tara / NETO con una fila de fechas por camión.
    Hay varias disposiciones (kg antigua, t reciente y, desde el lote ~270, con una fila extra «Pat Camion» entre la
    fecha y el bruto: el rótulo del lote queda dos filas sobre «Bruto»); se detecta por la fila 'Bruto'."""
    maxc = 60
    rows = list(ws.iter_rows(min_row=1, max_row=ws.max_row, max_col=maxc, values_only=True))
    lotes, camiones = {}, []
    for i, r in enumerate(rows):
        if not (isinstance(r[4], str) and r[4].strip().lower() == "bruto") or i + 2 >= len(rows):
            continue
        rt, rn = rows[i + 1], rows[i + 2]
        if not (str(rt[4]).strip().lower() == "tara" and str(rn[4]).strip().lower() == "neto"):
            continue
        k_lote = next((k for k in (i, i - 1, i - 2) if k >= 0 and isinstance(rows[k][0], str) and RE_LOTE.search(rows[k][0].upper())), None)
        if k_lote is None:
            continue
        n = int(RE_LOTE.search(rows[k_lote][0].upper()).group(1))
        k_fecha = next((k for k in (i - 1, i - 2, i - 3)
                        if k >= 0 and any(isinstance(x, dt.datetime) for x in rows[k][5:])), None)
        fechas = rows[k_fecha][5:] if k_fecha is not None else []
        est, tipo = rows[k_lote][3], rows[k_lote][2]
        lotes[n] = dict(lote=n, estado=est if isinstance(est, str) else None,
                        tipo=tipo if isinstance(tipo, str) else None)
        for j in range(5, maxc):
            b, ta, ne = num(r[j]), num(rt[j]), num(rn[j])
            if not b and not ne:
                continue
            f = fechas[j - 5] if j - 5 < len(fechas) else None
            camiones.append(dict(lote=n, n=j - 4, fecha=_fecha_valida(f), bruto=_t(b), tara=_t(ta), neto=_t(ne)))
    return lotes, camiones


MENSUALES = ("jefe", "control", "p80", "oficial")


def _ym(f):
    return (f.year, f.month)


def _semana(f):
    return f - dt.timedelta(days=f.weekday())


# --- balance semanal de agua (agua recuperada del depósito = agua que no es mar) -------------------
SOLIDOS_FLOT = (0.34, 0.355, 0.37)   # % sólidos (fracción masa) alimentación flotación Rougher (Marcy): mín, medio, máx. EDITABLE
AGUA_MAR_M3H = 410.0                 # m³ de agua de mar = 410 × horas de bomba (medido varias veces; es volumen, no caudal)
MIN_TURNOS_AGUA = 3                  # menos turnos con molino operando => «dato insuficiente»
RE_FS_TRANQUE = re.compile(r"tranque|recuperaci[oó]n", re.I)
RE_FS_ESTADO = re.compile(r"\bf\s*/\s*s\b|fuera\s+de\s+servicio|sin\s+impulsi[oó]n|baja\s+impulsi[oó]n", re.I)


def detecta_fs_tranque(linea):
    """Mención de bomba de tranque/recuperación fuera de servicio en una línea de Novedades (puede ser falso positivo)."""
    return bool(RE_FS_TRANQUE.search(linea) and RE_FS_ESTADO.search(linea))


def agua_requerida(t_secas, s):
    """m³ de agua de la pulpa a s sólidos (fracción masa): t_secas·(1−s)/s."""
    return t_secas * (1 - s) / s


def balance_agua_semanal(dias, humedad_lotes=None, solidos=SOLIDOS_FLOT, min_turnos=MIN_TURNOS_AGUA):
    """Balance semanal (lunes–domingo) de agua por diferencia.

    dias: filas de R.dias (fecha, mol_ta/tb [t secas], agua_ta/tb [m³ mar], opcional fs_tranque).
    humedad_lotes: callable(lunes, domingo) -> (H fracción base húmeda | None, texto origen) o None.
    solidos: (mín, medio, máx) fracción. Recuperada = requerida − mar − humedad; rango: S máx → mínimo, S mín → máximo."""
    s_lo, s_md, s_hi = sorted(solidos)
    semanas = defaultdict(list)
    for r in dias:
        semanas[_semana(r["fecha"])].append(r)
    res = []
    for lun in sorted(semanas):
        rs = sorted(semanas[lun], key=lambda r: r["fecha"])
        dom = lun + dt.timedelta(days=6)
        turnos_op = [(r["fecha"], t) for r in rs for t in ("ta", "tb") if r["mol_" + t] > 0]
        t_sec = sum(r["mol_" + t] for r in rs for t in ("ta", "tb") if r["mol_" + t] > 0)
        mar = sum(r["agua_ta"] + r["agua_tb"] for r in rs)
        mar_sin_mol = sum(r["agua_" + t] for r in rs for t in ("ta", "tb") if r["mol_" + t] <= 0)
        mar0 = [(f, t.upper()) for f, t in turnos_op if next(r for r in rs if r["fecha"] == f)["agua_" + t] <= 0]
        fs = [(r["fecha"], r["fs_tranque"]) for r in rs if r.get("fs_tranque")]
        parcial = len({r["fecha"] for r in rs}) < 7
        H, h_txt = (humedad_lotes(lun, dom) if humedad_lotes else (None, "sin datos de Recepción"))
        fila = dict(lunes=lun, domingo=dom, desde=rs[0]["fecha"], hasta=rs[-1]["fecha"], dias=len({r["fecha"] for r in rs}), parcial=parcial, turnos_op=len(turnos_op),
                    t_secas=t_sec, mar=mar, mar_sin_molienda=mar_sin_mol, turnos_mar0=mar0, fs=fs,
                    humedad=H or 0.0, humedad_origen=h_txt, insuficiente=len(turnos_op) < min_turnos,
                    s=(s_lo, s_md, s_hi), obs=[])
        if fila["insuficiente"] or t_sec <= 0:
            fila["insuficiente"] = True
            fila["obs"].append(f"dato insuficiente (< {min_turnos} turnos con molino operando)")
            for k in ("mar_t", "req_lo", "req_md", "req_hi", "rec_min", "rec_med", "rec_max", "rec_t_min", "rec_t_med", "rec_t_max", "hum_m3"):
                fila[k] = None
        else:
            h = H or 0.0
            hum = t_sec * h / (1 - h)
            fila["hum_m3"] = hum
            fila["mar_t"] = mar / t_sec
            fila["req_hi"], fila["req_md"], fila["req_lo"] = (agua_requerida(t_sec, s) for s in (s_lo, s_md, s_hi))  # req_hi: S bajo -> más agua
            fila["rec_max"] = fila["req_hi"] - mar - hum
            fila["rec_med"] = fila["req_md"] - mar - hum
            fila["rec_min"] = fila["req_lo"] - mar - hum
            for a, b in (("t_min", "rec_min"), ("t_med", "rec_med"), ("t_max", "rec_max")):
                fila["rec_" + a] = fila[b] / t_sec
            if fila["rec_med"] < 0:
                fila["obs"].append("recuperada media negativa: el mar medido excede lo requerido (revisar horas de bomba / sólidos)")
        if parcial:
            fila["obs"].append(f"semana parcial ({fila['dias']} días)")
        if mar0:
            fila["obs"].append("mar = 0 con molino operando en " + ", ".join(f"{f.day:02d}-{f.month:02d} {t}" for f, t in mar0))
        if mar_sin_mol > 0:
            fila["obs"].append(f"incluye {mar_sin_mol:.0f} m³ de mar en turnos sin molienda")
        if not H:
            fila["obs"].append("humedad del mineral: " + h_txt + " (se usa 0)")
        if fs:
            fila["obs"].append(f"mención en Novedades de bomba tranque/recuperación F/S ({len(fs)} día(s)), revisar")
        res.append(fila)
    return res


def humedad_ponderada_lotes(rec):
    """Devuelve callable(lunes, domingo) -> (H, origen): %H de lotes de mineral recibidos, ponderada por peso húmedo;
    usa los lotes de la semana (por fecha) y, si no hay, los del mes."""
    lotes = [l for l in (rec or {}).get("lotes_todos", []) if l.get("hum") is not None and l.get("wet")]
    mes = [l for l in (rec or {}).get("lotes", []) if l.get("hum") is not None and l.get("wet")]

    def pond(ls):
        w = sum(l["wet"] for l in ls)
        return sum(l["wet"] * l["hum"] for l in ls) / w / 100.0 if w else None

    def f(lun, dom):
        sem = [l for l in lotes if l.get("fecha") and lun <= l["fecha"] <= dom]
        if sem and pond(sem) is not None:
            return pond(sem), f"{len(sem)} lotes de la semana"
        if mes and pond(mes) is not None:
            return pond(mes), f"{len(mes)} lotes del mes (sin lotes esa semana)"
        return None, "sin lotes con humedad en Recepción"
    return f


# Reactivos de flotación: el Reporte Jefe de Turno da el flujo en mm/min y 1 mm = 1 cc (cm³) por minuto.
# g por cc de lo dosificado: densidad (HDS, valor medio del rango) o, para el xantato, la concentración preparada.
REAC_G_POR_CC = {
    "mibc": (0.808, "MIBC puro, GE 0,808 (HDS)"),
    "pac": (0.075, "Xantato PAX en solución, 75 g/L"),
    "pq733": (1.085, "PQ C733 sin diluir, GE 1,07–1,10 (HDS, valor medio)"),
    "pq510": (1.11, "PQ C510 sin diluir, GE 1,10–1,12 (HDS, valor medio)"),
    "dowf": (0.95, "Dowfroth 250 sin diluir, GE típico 0,95 (la HDS no lo informa)"),
}


def g_por_ton(r, clave):
    """Dosis en g/t molida del turno: flujo (mm/min = cc/min) × g/cc × 60 × horas de molino operando / toneladas molidas.
    None si falta el flujo, las horas o el tonelaje."""
    v, h, t = r.get(clave), r.get("horas"), r.get("molido")
    if not v or v <= 0 or not h or h <= 0 or not t or t <= 0:
        return None
    return v * REAC_G_POR_CC[clave][0] * 60.0 * h / t


# ---- Clasificación de detenciones: causa y subcausa por palabras clave del «Detalle» ----
CAUSAS_DET = ("Mecánica", "Eléctrica", "Operacional", "Detención programada", "Ambiental", "Suministro / Logística", "Otros")

def _norm_det(txt):
    t = unicodedata.normalize("NFD", str(txt or "").lower())
    return " ".join("".join(c for c in t if unicodedata.category(c) != "Mn").split())

# Dentro de cada causa se toma la primera subcausa que coincida (más específica primero). (G) = genérica, validar.
REGLAS_DET = {
 "Ambiental": [
  ("Tormenta eléctrica", [r"tormenta electric\w*", r"relampag\w*", r"\brayos?\b", r"descarga atmosferic\w*"]),
  ("Lluvia",             [r"lluv\w*", r"llovizn\w*", r"lluvisn\w*", r"\bchubasco"]),
  ("Viento / camanchaca (G)", [r"\bviento", r"camanchaca", r"neblina", r"temporal\b", r"marejada"]),
 ],
 "Detención programada": [
  ("Parada de planta",   [r"parada de planta", r"parada programad\w*", r"preparacion para parada"]),
  ("Mantención programada", [r"programad\w*"]),
  ("Mantención de equipos de planta", [r"mantenimiento equipos", r"mantencion equipos"]),
 ],
 "Suministro / Logística": [
  ("Combustible / petróleo", [r"suministro (de )?(petroleo|combustible|diesel)", r"(petroleo|combustible|diesel)\b.*(suministro|falta|camion)", r"falta de (petroleo|combustible|diesel)", r"contingencia suministro"]),
  ("Insumos (reactivos, cal, bolas) (G)", [r"(suministro|falta|quiebre de stock) (de )?(reactivo|cal|bolas|insumo)\w*"]),
  ("Agua (G)", [r"(suministro|falta|corte) (de )?agua"]),
 ],
 "Eléctrica": [
  ("Generadores",        [r"generador\w*", r"\bgrupo electrogeno"]),
  ("Partidores",         [r"partidor\w*", r"arrancador\w*", r"soft ?starter"]),
  ("VDF / variador de frecuencia", [r"\bvdf\b", r"\bvfd\b", r"variador\w*"]),
  ("Iluminación",        [r"iluminacion", r"alumbrado", r"\bfocos?\b", r"torre de luz"]),
  ("Corto circuito",     [r"corto ?circuito"]),
  ("Contactor",          [r"contactor\w*", r"contractor\w*"]),
  ("Corte de energía / apagón", [r"corte de (energia|luz|poder|suministro electrico)", r"apagon", r"black ?out", r"falla de red", r"sin energia"]),
  ("Sistema de control / programación (PLC)", [r"sistema de control", r"\bplc\b", r"programacion", r"protecc\w*", r"\bdisparo", r"tablero\w*", r"interruptor\w*", r"\bbreaker"]),
  ("Motor eléctrico",    [r"motor electric\w*", r"falla de motor", r"\bmotor\b", r"energizacion"]),
 ],
 "Mecánica": [
  ("Corte de perno",     [r"perno\w*"]),
  ("Levantador / revestimiento de molino", [r"levantador\w*", r"lifter\w*", r"coraza", r"revestimiento (de )?(molino|casco|mol)", r"revestimiento\b(?!.*\bb(om)?ba)", r"liner\w*"]),
  ("Fuga de bomba",      [r"fuga\w* (de |en )?bomba", r"fuga\w* (de |en )?bba"]),
  ("Ajuste de sello / empaquetadura", [r"ajuste de sello", r"\bsello\w*", r"empaquetadura\w*", r"prensa ?estopa"]),
  ("Fuga de aceite",     [r"fuga\w* (de )?aceite", r"derrame de aceite"]),
  ("Relleno de aceite / lubricación", [r"relleno de aceite", r"relleno aceite", r"bajo aceite", r"\baceite\b", r"lubric\w*", r"\bengrase\w*"]),
  ("Falla de bomba (impulsor/succión/embanque)", [r"\bbomba\b", r"\bbba\b", r"bombas", r"impulsor\w*", r"succion", r"embanca\w*"]),
  ("Rodamiento / descanso", [r"rodamiento\w*", r"descanso\w*", r"cojinete\w*"]),
  ("Correa / polea / transmisión", [r"\bcorreas? de transmision", r"centrar correa", r"\bpolea\w*", r"\bcorreas?\b", r"\brodillo\w*"]),
  ("Fuga / acople / línea / ducto", [r"\bfuga\w*", r"acople\w*", r"\blinea de alimentacion", r"\bducto\w*", r"\bcodo\b", r"\bvalvula\w*", r"\bcilindro", r"\brotura\b"]),
  ("Puesta en marcha / reposición", [r"puesta en (marcha|operacion)", r"reposicion", r"\binstalacion"]),
 ],
 "Operacional": [
  ("Muestreo / control de correa", [r"muestr\w*", r"metro de correa", r"toma de metro", r"peso (de )?correa"]),
  ("Embanque / atollo", [r"embanque", r"atoll?o", r"atoche", r"\batasco"]),
  ("Sin alimentación / falta de mineral", [r"sin stock", r"falta de mineral", r"sin mineral", r"sin alimentacion"]),
  ("Exceso de carga / aseo", [r"exceso de carga", r"\baseo\b"]),
  ("Ajuste de tonelaje / control", [r"ajuste de tonelaje", r"tonelaje"]),
  ("Compresor de aire (sin detalle)", [r"compresor\w*"]),
 ],
}
# Subcausas mecánicas/eléctricas demasiado genéricas para imponerse a una etiqueta «Operacional» declarada.
SIN_PRIORIDAD = {"Motor eléctrico", "Correa / polea / transmisión", "Fuga / acople / línea / ducto", "Puesta en marcha / reposición",
                 "Falla de bomba (impulsor/succión/embanque)"}
ETIQUETAS_DET = (("Mecánica", r"mecanic\w*"), ("Eléctrica", r"electric\w*"), ("Operacional", r"operacional|opoeracional|\boperacion\b"))
ORDEN_SIN_ETIQUETA = ("Eléctrica", "Operacional", "Mecánica", "Otros")
_MUESTREO = re.compile(r"muestr\w*|metro de correa|toma de metro|peso (de )?correa")
_COMP_MEC = re.compile(r"aceite|correa|rodamiento")
_COMP_ELEC = re.compile(r"motor|programacion|\bplc\b|variador|\bvdf\b")
_COMP_DET = {c: [(s, [re.compile(k) for k in ks]) for s, ks in lst] for c, lst in REGLAS_DET.items()}

def _sub_det(causa, t, prioritaria=False):
    for s, kws in _COMP_DET[causa]:
        if prioritaria and s in SIN_PRIORIDAD:
            continue
        if any(k.search(t) for k in kws):
            return s
    return None

def clasificar_detalle(texto):
    """-> (causa, subcausa) del «Detalle» de una detención. Prioridad:
    1 Ambiental (gana a todo) · 2 Muestreo/metro de correa = Operacional (aunque diga «programada») · 3 Programada ·
    4 Suministro/Logística · 5 compresor según «apellido» · 6 subcausa mecánica/eléctrica específica gana a la etiqueta
    «Operacional» declarada · 7 etiqueta declarada (la primera del texto) · 8 sin etiqueta: Eléctrica, Operacional, Mecánica, Otros."""
    t = _norm_det(texto)
    if not t:
        return ("Otros", "Sin detalle")
    s = _sub_det("Ambiental", t)
    if s:
        return ("Ambiental", s)
    if _MUESTREO.search(t):
        return ("Operacional", "Muestreo / control de correa")
    for causa in ("Detención programada", "Suministro / Logística"):
        s = _sub_det(causa, t)
        if s:
            return (causa, s)
    pos = [(m.start(), c) for c, p in ETIQUETAS_DET for m in [re.search(p, t)] if m]
    etiqueta = min(pos)[1] if pos else None
    if etiqueta in (None, "Operacional"):
        if "compresor" in t:
            if _COMP_MEC.search(t):
                return ("Mecánica", _sub_det("Mecánica", t) or "Compresor de aire (mecánico)")
            if _COMP_ELEC.search(t):
                return ("Eléctrica", _sub_det("Eléctrica", t) or "Compresor de aire (eléctrico)")
            return ("Operacional", "Compresor de aire (sin detalle)")
        for causa in ("Eléctrica", "Mecánica"):
            s = _sub_det(causa, t, prioritaria=True)
            if s:
                return (causa, s)
    if etiqueta:
        return (etiqueta, _sub_det(etiqueta, t) or "General / sin detalle")
    for causa in ORDEN_SIN_ETIQUETA:
        s = _sub_det(causa, t) if causa != "Otros" else None
        if s:
            return (causa, s)
    return ("Otros", "Sin clasificar")



class Datos:
    def __init__(self):
        self.turnos = defaultdict(dict)   # (fecha, 'TA'|'TB') -> campos
        self.dias = defaultdict(dict)     # fecha -> campos diarios (jefe de turno)
        self.lotes = []                   # lotes de concentrado (filtrado oficial + ley del Log)
        self.log = {}                     # N° Met -> {cut, cus, ag}
        self.rep_multiples = []
        self.asignacion = []              # Control Muestras: turno -> N° Met por corriente
        self.codigos_raros = []
        self.dups_control = []
        self.avisos_cons = []
        self.mes = None
        self.mes_sel = None               # mes elegido por el usuario (None = el más reciente con molienda)
        self.log_txt = {}                 # ID de muestra (texto) -> ley, para códigos antiguos que no son Met-N
        self.log_en_recepcion = False     # las leyes salen de la copia del Log dentro del archivo de recepción
        self.reg_lotes = {}               # lotes de Registro-Lotes (mina)
        self.reg_camiones = []            # camiones: lote, fecha, bruto, tara, neto
        self.rec_terceros = {}            # lotes de otros productores (hoja %)
        self.rec_resumen = {}             # N° lote -> MET, toneladas, %H, comentario (hoja RESUMEN)
        self.interno = []                 # lotes especiales (hoja Mineral Interno)
        self.rec_lotes = []
        self.rec_regs = []
        self.rec_alertas = []
        self.oficial = []                 # lotes oficiales (filtrado V-S humedad)
        self.p80_ro = []                  # P80 rougher
        self.p80_cn = []                  # P80 concentrado
        self.p80_rel = []                 # P80 relave
        self.fuentes = {}                 # tipo -> nombre de archivo
        self.ult_meses = {}               # tipo -> meses que trajo el último archivo cargado de ese tipo
        self.avisos = []

    # -- carga ---------------------------------------------------------------
    def cargar(self, ruta):
        tipo, hojas = tipo_de_archivo(ruta)           # apertura liviana: no lee el contenido
        if tipo is None:
            raise ValueError("No reconozco este archivo: hojas = " + ", ".join(hojas[:6]))
        wb = load_workbook(ruta, data_only=True, read_only=False)
        if tipo in MENSUALES:
            t = Datos()                      # se lee aparte y se fusiona POR MES: no borra los demás meses
            {"control": t._control, "jefe": t._jefe, "p80": t._p80, "oficial": t._oficial}[tipo](wb)
            self._fusionar(t, tipo)
            self.ult_meses[tipo] = meses_de_tipo(t, tipo)
        else:
            {"log": self._log, "recepcion": self._recepcion}[tipo](wb)
        self.fuentes[tipo] = ruta.replace("\\", "/").split("/")[-1]
        return tipo

    # -- meses ---------------------------------------------------------------
    def _fusionar(self, t, tipo):
        """Incorpora lo leído en `t`; los meses que trae el archivo REEMPLAZAN a los ya cargados (sin duplicar)."""
        ok = lambda f: f is not None and f.year >= 2020
        if tipo == "jefe":
            # Solo cuentan los meses con datos reales: una plantilla vacía (p. ej. «… BASE.xlsx») más nueva que el
            # archivo del mes NO debe borrar lo ya cargado.
            con_datos = lambda x: any(isinstance(v, (int, float)) and v > 0 for v in x.values())
            meses = {_ym(f) for (f, _), x in t.turnos.items() if ok(f) and con_datos(x)} | \
                    {_ym(f) for f, x in t.dias.items() if ok(f) and con_datos(x)}
            t.turnos = defaultdict(dict, {k: v for k, v in t.turnos.items() if _ym(k[0]) in meses})
            t.dias = defaultdict(dict, {k: v for k, v in t.dias.items() if _ym(k) in meses})
            for k in [k for k in self.turnos if _ym(k[0]) in meses]:
                del self.turnos[k]
            for k in [k for k in self.dias if _ym(k) in meses]:
                del self.dias[k]
            for k, v in t.turnos.items():
                if ok(k[0]):
                    self.turnos[k].update(v)
            for k, v in t.dias.items():
                if ok(k):
                    self.dias[k].update(v)
        elif tipo == "control":
            meses = {_ym(a["fecha"]) for a in t.asignacion if ok(a["fecha"])}
            self.asignacion = [a for a in self.asignacion if _ym(a["fecha"]) not in meses] + \
                              [a for a in t.asignacion if ok(a["fecha"])]
            self.codigos_raros = [c for c in self.codigos_raros if _ym(c[0]) not in meses] + \
                                 [c for c in t.codigos_raros if ok(c[0])]
            self.dups_control = [c for c in self.dups_control if _ym(c[0]) not in meses] + \
                                [c for c in getattr(t, "dups_control", []) if ok(c[0])]
        else:
            for att in (("p80_ro", "p80_cn", "p80_rel") if tipo == "p80" else ("oficial",)):
                nuevo = [x for x in getattr(t, att) if ok(x["fecha"])]
                meses = {_ym(x["fecha"]) for x in nuevo}
                setattr(self, att, [x for x in getattr(self, att) if _ym(x["fecha"]) not in meses] + nuevo)

    def meses_disponibles(self):
        """Meses (año, mes) con datos de turnos, muestras, filtrado o P80, del más antiguo al más reciente."""
        m = set()
        for (f, t), x in self.turnos.items():
            if x.get("molido_jt") and f.year >= 2020:
                m.add(_ym(f))
        for a in self.asignacion:
            if any(a[k] for k in ("cab", "conc", "rel")):
                m.add(_ym(a["fecha"]))
        m |= _filtrar_oficial(self.oficial)
        for lst in (self.p80_ro, self.p80_cn, self.p80_rel):
            for p in lst:
                m.add(_ym(p["fecha"]))
        return sorted(m)

    # -- Reporte Jefe de Turno ---------------------------------------------
    def _jefe(self, wb):
        ws = wb["R(1)"]
        fechas_dia = {}
        for r in range(3, ws.max_row + 1):
            d = fecha(ws.cell(r, 1).value)
            if d is None:
                if r > 5:
                    break
                continue
            fechas_dia[d.day] = d
            dia = self.dias[d]
            dia["filt_ta"] = num(ws.cell(r, 2).value) or 0.0
            dia["filt_tb"] = num(ws.cell(r, 3).value) or 0.0
            dia["agua_ta"] = num(ws.cell(r, 27).value) or 0.0
            dia["agua_tb"] = num(ws.cell(r, 28).value) or 0.0
            dia["agua_tot"] = num(ws.cell(r, 29).value)
            for t, cm, ch in (("TA", 12, 20), ("TB", 13, 21)):
                self.turnos[(d, t)]["molido_jt"] = num(ws.cell(r, cm).value) or 0.0
                self.turnos[(d, t)]["horas_molino"] = num(ws.cell(r, ch).value) or 0.0
        self._jefe_hojas_diarias(wb)
        ws = wb["RESUMEN"]
        for r in range(5, 40):
            n = num(ws.cell(r, 1).value)
            if n is None or int(n) not in fechas_dia:
                continue
            dia = self.dias[fechas_dia[int(n)]]
            dia["chanc_ta"] = num(ws.cell(r, 2).value) or 0.0
            dia["chanc_tb"] = num(ws.cell(r, 3).value) or 0.0
            dia["chanc_h_ta"] = num(ws.cell(r, 5).value) or 0.0
            dia["chanc_h_tb"] = num(ws.cell(r, 6).value) or 0.0

    CAUSAS = CAUSAS_DET
    clasificar = staticmethod(lambda txt: clasificar_detalle(txt))

    @staticmethod
    def causa_detencion(txt):
        """Clasifica la causa por palabras del «Detalle» (orden: programada, mecánica, eléctrica, operacional, otros)."""
        t = unicodedata.normalize("NFD", str(txt or "").lower())
        t = "".join(c for c in t if unicodedata.category(c) != "Mn")
        if "programad" in t:
            return "Detención programada"
        if "mecanic" in t:
            return "Mecánica"
        if "electric" in t:
            return "Eléctrica"
        if "operacional" in t or "opoeracional" in t or "muestr" in t:
            return "Operacional"
        return "Otros"

    def _jefe_detenciones(self, ws, d):
        """Detenciones de la hoja diaria. Bloques «Inicio / Fin / Hora Detención / Detalle» en orden:
        Chancado TA y TB (1.º y 2.º), MOLIENDA TA y TB (3.º y 4.º), FLOTACIÓN TA y TB (5.º y 6.º)."""
        hs = [r for r in range(1, min(ws.max_row, 260) + 1) if str(ws.cell(r, 3).value or "").strip() == "Inicio"]
        hh = lambda v: v.strftime("%H:%M") if hasattr(v, "strftime") else (str(v) if v else "")
        for clave, bloques in (("det_mol", (("TA", 2), ("TB", 3))), ("det_flo", (("TA", 4), ("TB", 5)))):
            for turno, k in bloques:
                if k >= len(hs):
                    continue
                r0 = hs[k]
                lista = []
                for r in range(r0 + 1, r0 + 10):
                    if str(ws.cell(r, 4).value or "").upper().startswith("TOTAL"):
                        break
                    e = ws.cell(r, 5).value
                    if isinstance(e, dt.timedelta):
                        h = e.total_seconds() / 3600.0
                    elif isinstance(e, dt.time):
                        h = e.hour + e.minute / 60.0 + e.second / 3600.0
                    else:
                        h = num(e) or 0.0
                        h = h * 24 if 0 < h < 1 else h
                    if h <= 0:
                        continue
                    det = str(ws.cell(r, 6).value or "").strip()
                    lista.append([hh(ws.cell(r, 3).value), hh(ws.cell(r, 4).value), round(h, 3), det, self.causa_detencion(det)])
                if lista:
                    self.turnos[(d, turno)][clave] = lista

    # -- Hojas diarias (1)…(30): reactivos y -#100 por turno (promedio de las lecturas) --
    ALIAS_REAC = (("dowf", ("downfroath", "dowfroath", "downfroth", "dowfroth")),
                  ("mibc", ("mibc",)),
                  ("pac", ("xantato", "pax", "pac ", "socol", "solcol")),
                  ("pq510", ("510",)),
                  ("pq733", ("733",)),
                  ("nash", ("nash", "nahs", "rougher #1", "rougher#1", "rougher 1")),   # desde dic-26: «Colchon Espuma ROUGHER #1»
                  ("colchon", ("colch",)),
                  ("m100_molino", ("-#100 molino 04",)))

    def _jefe_bolas(self, ws, d):
        """Bolas del Reporte Jefe de Turno, TA (col E) y TB (col F). Un 0 es 'no se agregó'.
        Formato antiguo: «Adición bolas Molino c/u» (rótulo en col D). Formato nuevo (desde dic-26): «Bolas adicionadas» [N°]
        y «Kg/ton bola adicionada» (rótulo en col C); «Bolas a adicionar» es el plan y no se usa."""
        cant, kgt = None, None
        for r in range(15, min(ws.max_row, 40) + 1):
            for c in (3, 4):
                t = " ".join(str(ws.cell(r, c).value or "").lower().split())
                if not t or "bola" not in t:
                    continue
                if t.startswith("kg/ton"):
                    kgt = kgt or r
                elif "a adicionar" in t:
                    continue
                elif cant is None:
                    cant = r
        for fila, clave in ((cant, "bolas"), (kgt, "bolas_kgt")):
            if fila is None:
                continue
            for turno, col in (("TA", 5), ("TB", 6)):
                v = num(ws.cell(fila, col).value)
                if v is not None:
                    self.turnos[(d, turno)][clave] = v

    STOCK_ETIQ = (("mina cancha", "cancha_mina"), ("especial cancha", "cancha_esp"),
                  ("mina pila", "pila_mina"), ("especial pila", "pila_esp"))

    def _jefe_stock(self, ws, d):
        """Bloque 'STOCK MINERALES TA/TB': lotes y toneladas en cancha de chancado y pila de molienda."""
        turno_act = None
        for r in range(170, min(ws.max_row, 215) + 1):
            k = ws.cell(r, 11).value
            if not isinstance(k, str):
                continue
            kk = k.strip().lower()
            if kk.startswith("stock minerales"):
                turno_act = "TA" if kk.endswith("ta") else ("TB" if kk.endswith("tb") else None)
                continue
            if turno_act is None:
                continue
            clave = next((c for et, c in self.STOCK_ETIQ if et in " ".join(kk.split())), None)
            if clave is None:
                continue
            x = self.turnos[(d, turno_act)]
            x["stk_" + clave] = num(ws.cell(r, 15).value)
            lot = ws.cell(r, 14).value
            x["stk_txt_" + clave] = "" if lot is None else str(lot).strip()

    def _jefe_hojas_diarias(self, wb):
        for nombre in wb.sheetnames:
            if not re.fullmatch(r"\(\d+\)", nombre):
                continue
            ws = wb[nombre]
            d = None
            for r in range(1, 15):
                if str(ws.cell(r, 3).value or "").strip().lower() == "fecha":
                    d = fecha(ws.cell(r, 4).value)
                    break
            if d is None:
                continue
            self._jefe_stock(ws, d)
            self._jefe_detenciones(ws, d)
            self._jefe_bolas(ws, d)
            self._jefe_novedades(ws, d)
            turno_act, col_act = None, None
            for r in range(15, min(ws.max_row, 160) + 1):
                for c in (5, 7):
                    v = ws.cell(r, c).value
                    if isinstance(v, str) and v.strip() in ("TA", "TB"):
                        turno_act, col_act = v.strip(), c
                if str(ws.cell(r, 3).value or "").strip() == "Inicio":
                    turno_act = None
                if turno_act is None or col_act is None:
                    continue
                etiqueta = ws.cell(r, col_act).value
                if not isinstance(etiqueta, str):
                    continue
                e = etiqueta.strip().lower() + " "
                clave = next((k for k, als in self.ALIAS_REAC if any(a in e for a in als)), None)
                if clave is None:
                    continue
                vals = [num(ws.cell(r, c).value) for c in range(col_act + 2, col_act + 9)]
                vals = [v for v in vals if v is not None]
                if vals:
                    self.turnos[(d, turno_act)][clave] = sum(vals) / len(vals)

    def _jefe_novedades(self, ws, d):
        """Novedades (texto libre, col. C): líneas que mencionan la bomba de tranque/recuperación fuera de servicio.
        Se guarda en dias[d]["fs_tranque"] como lista de «TA: texto». Es solo una mención: puede haber falsos positivos."""
        turno, hits = None, []
        for r in range(100, min(ws.max_row, 260) + 1):
            v = ws.cell(r, 3).value
            if not isinstance(v, str):
                continue
            m = re.match(r"\s*novedades\s+(ta|tb)\b", v, re.I)
            if m:
                turno = m.group(1).upper()
                continue
            if re.match(r"\s*equipos\s+m[oó]viles", v, re.I):
                break
            if turno is None:
                continue
            for linea in v.split("\n"):
                if detecta_fs_tranque(linea):
                    hits.append(f"{turno}: {linea.strip()}")
            if str(v).strip() in ("TA", "TB"):
                turno = None
        if hits:
            self.dias[d]["fs_tranque"] = hits
        else:
            self.dias[d].pop("fs_tranque", None)

    # -- Recepción de mineral y lotes de chancado -----------------------------------
    def _recepcion(self, wb):
        self.reg_lotes, self.reg_camiones = leer_registro(wb["Registro-Lotes"])
        self.rec_resumen = {}
        if "RESUMEN" in wb.sheetnames:
            for r in wb["RESUMEN"].iter_rows(min_row=4, values_only=True):
                if len(r) > 11 and isinstance(r[1], str) and RE_LOTE.search(r[1].upper()):
                    self.rec_resumen[int(RE_LOTE.search(r[1].upper()).group(1))] = dict(
                        met=str(r[0]).strip() if r[0] is not None else None, ton=num(r[2]),
                        hum=num(r[3]), coment=r[11] if isinstance(r[11], str) else None)
        self.rec_terceros = {}
        if "%" in wb.sheetnames:
            for r in wb["%"].iter_rows(min_row=3, values_only=True):
                if len(r) > 11 and isinstance(r[1], str) and RE_LOTE.search(r[1].upper()) and r[11]:
                    self.rec_terceros[int(RE_LOTE.search(r[1].upper()).group(1))] = dict(
                        met=str(r[0]).strip() if r[0] else None, ton=num(r[2]), hum=num(r[3]),
                        productor=str(r[11]).strip())
        self.interno = []
        if "Mineral Interno" in wb.sheetnames:
            for r in wb["Mineral Interno"].iter_rows(min_row=6, values_only=True):
                f = _fecha_valida(r[1]) if len(r) > 11 else None
                if f and num(r[5]):
                    self.interno.append(dict(fecha=f, met=str(r[2]).strip() if r[2] else None, lote=r[3], estado=r[4],
                                             wet=num(r[5]), hum=num(r[6]), coment=r[11]))
        if not self.log and "Log Muestras" in wb.sheetnames:
            self._log(wb)                       # copia del Log dentro del archivo, solo si no se cargó el Log
            self.log_en_recepcion = True

    # -- Log de Muestras: leyes por N° Met (la repetición "Rep" tiene prioridad) ----
    def _log(self, wb):
        ws = wb["Log Muestras"]
        simples, reps = {}, defaultdict(list)
        self.log_txt = {}
        self.log_en_recepcion = False
        for row in ws.iter_rows(min_row=4, values_only=True):
            if len(row) < 42 or row[1] is None:
                continue
            m = RE_MET.search(str(row[1]).upper())
            if not m:
                if "REP" not in str(row[1]).upper():
                    self.log_txt[str(row[1]).strip().upper()] = dict(cut=num(row[39]), cus=num(row[40]), ag=num(row[41]))
                continue
            n = int(m.group(1))
            v = dict(cut=num(row[39]), cus=num(row[40]), ag=num(row[41]))
            if "REP" in str(row[1]).upper():
                reps[n].append(v)
            else:
                simples[n] = v
        self.log = {}
        self.rep_multiples = []
        for n in set(simples) | set(reps):
            v = dict(simples.get(n, {}))
            if len(reps.get(n, [])) == 1:
                for k, val in reps[n][0].items():
                    if val is not None:
                        v[k] = val
            elif len(reps.get(n, [])) > 1:
                self.rep_multiples.append(n)      # regla: no elegir sola, se informa
            self.log[n] = v

    # -- Control de Muestras: qué Met corresponde a cada turno y corriente --------
    def _control(self, wb):
        ws = wb["Ingresar Datos"]
        self.asignacion = []
        self.codigos_raros = []
        self.dups_control = []
        ncols = min(ws.max_column, 40)
        nombres = {}
        for c in range(4, ncols + 1):
            h = " ".join(str(ws.cell(3, c).value or "").split())
            nombres[c] = h or f"columna {c}"
        nombres_proc = {nombres[c] for c in range(4, min(14, ncols + 1))}
        for r in range(5, ws.max_row + 1):
            d, t = fecha(ws.cell(r, 2).value), turno(ws.cell(r, 3).value)
            if not d or not t:
                continue
            vistos = {}
            for c in range(4, ncols + 1):
                vv = ws.cell(r, c).value
                if vv in (None, "", "\xa0"):
                    continue
                m_ = RE_MET.search(str(vv).upper())
                if m_:
                    vistos.setdefault(int(m_.group(1)), []).append(nombres[c])
            for n_, cols_ in vistos.items():
                # solo se avisa si el código está en una corriente del proceso (cols. D..M) y también en otra distinta
                if len(set(cols_)) > 1 and any(nm in nombres_proc for nm in cols_):
                    self.dups_control.append((d, t, n_, sorted(set(cols_))))
            reg = dict(fecha=d, turno=t)
            for clave, col in (("cab", 4), ("conc", 9), ("rel", 13)):
                v = ws.cell(r, col).value
                if v in (None, "", "\xa0"):
                    reg[clave] = None
                    continue
                m = RE_MET.search(str(v).upper())
                if m:
                    reg[clave] = int(m.group(1))
                else:
                    reg[clave] = None
                    self.codigos_raros.append((d, t, clave, str(v)))
            self.asignacion.append(reg)

    def consolidar(self):
        """Junta Log + Control (+ filtrado oficial) en turnos y lotes. Idempotente."""
        self.avisos_cons = []
        fechas = [f for (f, t) in self.turnos if self.turnos[(f, t)].get("molido_jt")]
        base = max(fechas) if fechas else None
        if base is None and self.asignacion:
            base = max(a["fecha"] for a in self.asignacion if any(a[k] for k in ("cab", "conc", "rel")))
        if base is None:
            fr = [c["fecha"] for c in self.reg_camiones if c["fecha"]] + [i["fecha"] for i in self.interno]
            base = max(fr) if fr else None
        self.mes = (base.year, base.month) if base else None
        if self.mes_sel and self.mes_sel in self.meses_disponibles():
            self.mes = self.mes_sel
        enmes = lambda f: self.mes is None or (f.year, f.month) == self.mes
        for x in self.turnos.values():
            for k in ("cab_cut", "cab_cus", "conc_cut", "conc_cus", "rel_cut", "rel_cus",
                      "met_cab", "met_conc", "met_rel"):
                x.pop(k, None)
        for a in self.asignacion:
            if not enmes(a["fecha"]):
                continue
            x = self.turnos[(a["fecha"], a["turno"])]
            for clave, pre in (("cab", "cab"), ("conc", "conc"), ("rel", "rel")):
                n = a[clave]
                if n is None:
                    continue
                x["met_" + clave] = n
                v = self.log.get(n)
                if v is None or v.get("cut") is None:
                    self.avisos_cons.append((a["fecha"], a["turno"], clave, n))
                    continue
                x[pre + "_cut"] = v["cut"]
                x[pre + "_cus"] = v.get("cus")
        # lotes de concentrado: tonelaje oficial + ley del Log por N° Met
        self.usados = {a[k] for a in self.asignacion if enmes(a["fecha"]) for k in ("cab", "conc", "rel") if a[k]}
        self.raros_mes = [c for c in self.codigos_raros if enmes(c[0])]
        self.dups_mes = [c for c in getattr(self, "dups_control", []) if enmes(c[0])]
        self.lotes = []
        for o in self.oficial:
            if not enmes(o["fecha"]):
                continue
            m = RE_MET.search(str(o["met"]).upper())
            n = int(m.group(1)) if m else None
            if n is not None:
                self.usados.add(n)
            v = self.log.get(n, {}) if n is not None else {}
            hum = o["hum"] * 100 if (o["hum"] is not None and o["hum"] <= 1) else o["hum"]
            dry = o["dry"] if o["dry"] else (o["wet"] * (1 - hum / 100) if hum is not None else None)
            self.lotes.append(dict(met=str(o["met"]).strip(), fecha=o["fecha"], turno=o["turno"],
                                   wet=o["wet"], hum=hum, dry=dry,
                                   cut=v.get("cut"), cus=v.get("cus"), ag=v.get("ag")))

        self._consolidar_recepcion()

    def _ley_de(self, codigo):
        if not codigo:
            return {}
        up = str(codigo).strip().upper()
        m = RE_MET.search(up)
        if m:
            return self.log.get(int(m.group(1)), {})
        return self.log_txt.get(up, {})

    def _consolidar_recepcion(self):
        """Lotes recibidos (mina: camión a camión; especial: hoja Mineral Interno) con la ley del Log."""
        self.rec_lotes, self.rec_regs, self.rec_alertas = [], [], []
        por_lote = defaultdict(list)
        for c in self.reg_camiones:
            por_lote[c["lote"]].append(c)
        for n, info in sorted(self.reg_lotes.items()):
            cs = por_lote.get(n, [])
            netos = []
            for c in cs:
                ne = c["neto"]
                if c["bruto"] and c["tara"] is not None and ne is not None and abs(c["bruto"] - c["tara"] - ne) > 0.05:
                    self.rec_alertas.append(("neto", n, c["n"], c["fecha"], c["bruto"], c["tara"], ne))
                if ne is None and c["bruto"] and c["tara"] is not None:
                    ne = c["bruto"] - c["tara"]
                netos.append(ne or 0.0)
            wet = sum(netos)
            if wet <= 0:
                continue
            ter = self.rec_terceros.get(n)
            res = dict(self.rec_resumen.get(n, {}))
            if ter:
                for k in ("met", "hum"):
                    if res.get(k) is None:
                        res[k] = ter.get(k)
            productor = ter["productor"] if ter else "Hefaistos"
            hum = res.get("hum")
            hum = hum * 100 if (hum is not None and hum <= 1) else hum
            ley = self._ley_de(res.get("met"))
            fechas = [c["fecha"] for c in cs if c["fecha"]]
            lote = dict(lote=f"Lote {n:03d}", clase="Mina", productor=productor, n=n, met=res.get("met"), wet=wet, hum=hum,
                        dry=wet * (1 - hum / 100) if hum is not None else None,
                        cut=ley.get("cut"), cus=ley.get("cus"), ag=ley.get("ag"),
                        fecha=min(fechas) if fechas else None, fecha_ult=max(fechas) if fechas else None,
                        camiones=len(cs), sin_fecha=sum(1 for c in cs if not c["fecha"]),
                        estado=info["estado"], tipo=info["tipo"], coment=res.get("coment"),
                        ton_resumen=res.get("ton"))
            self.rec_lotes.append(lote)
            for c, ne in zip(cs, netos):
                if c["fecha"] and ne > 0:
                    self.rec_regs.append(dict(fecha=c["fecha"], clase="Mina", productor=productor, wet=ne, hum=hum,
                                              cut=lote["cut"], lote=lote["lote"], camion=1))
        for it in self.interno:
            ley = self._ley_de(it["met"])
            hum = it["hum"] * 100 if (it["hum"] is not None and it["hum"] <= 1) else it["hum"]
            lote = dict(lote=f"Especial {it['lote']}", clase="Especial", productor="Recuperado (derrames y barridos)", n=None, met=it["met"], wet=it["wet"], hum=hum,
                        dry=it["wet"] * (1 - hum / 100) if hum is not None else None,
                        cut=ley.get("cut"), cus=ley.get("cus"), ag=ley.get("ag"),
                        fecha=it["fecha"], fecha_ult=it["fecha"], camiones=None, sin_fecha=0,
                        estado=it["estado"], tipo="Especial", coment=it["coment"], ton_resumen=None)
            self.rec_lotes.append(lote)
            self.rec_regs.append(dict(fecha=it["fecha"], clase="Especial", productor="Recuperado (derrames y barridos)", wet=it["wet"], hum=hum,
                                      cut=lote["cut"], lote=lote["lote"], camion=0))

    # -- P80 -----------------------------------------------------------------
    def _p80(self, wb):
        ws = wb["Concentrado"]
        for r in range(4, ws.max_row + 1):
            d, t = fecha(ws.cell(r, 2).value), turno(ws.cell(r, 3).value)
            p80 = ws.cell(r, 41).value
            if d and t and p80 not in (None, ""):
                self.p80_cn.append(dict(fecha=d, turno=t, id=ws.cell(r, 1).value,
                                        p80=num(p80), p80_txt=str(p80),
                                        p50=num(ws.cell(r, 42).value),
                                        m100=num(ws.cell(r, 43).value)))
        ws = wb["Rouger"]
        for r in range(4, ws.max_row + 1):
            d, t = fecha(ws.cell(r, 1).value), turno(ws.cell(r, 2).value)
            p80 = ws.cell(r, 40).value
            if d and t and p80 not in (None, ""):
                self.p80_ro.append(dict(fecha=d, turno=t,
                                        p80=num(p80), p80_txt=str(p80),
                                        p50=num(ws.cell(r, 41).value),
                                        m100=num(ws.cell(r, 42).value),
                                        obj=num(ws.cell(r, 43).value)))
        if "Relave" in wb.sheetnames:                      # misma disposición de columnas que Rouger
            ws = wb["Relave"]
            for r in range(4, ws.max_row + 1):
                d, t = fecha(ws.cell(r, 1).value), turno(ws.cell(r, 2).value)
                p80 = ws.cell(r, 40).value
                if d and t and p80 not in (None, ""):
                    self.p80_rel.append(dict(fecha=d, turno=t, p80=num(p80), p80_txt=str(p80),
                                             p50=num(ws.cell(r, 41).value), m100=num(ws.cell(r, 42).value),
                                             obj=num(ws.cell(r, 43).value)))

    # -- Filtrado oficial ------------------------------------------------------
    def _oficial(self, wb):
        ws = wb["CONC FILTRADO"]
        for r in range(4, ws.max_row + 1):
            d, t = fecha(ws.cell(r, 2).value), turno(ws.cell(r, 3).value)
            wet = num(ws.cell(r, 6).value)
            if d and t and wet and wet > 0:
                self.oficial.append(dict(
                    fecha=d, turno=t, met=str(ws.cell(r, 5).value).strip(),
                    wet=wet, hum=num(ws.cell(r, 7).value), dry=num(ws.cell(r, 8).value)))



MESES = ["ene", "feb", "mar", "abr", "may", "jun", "jul", "ago", "sep", "oct", "nov", "dic"]


def _agr(regs):
    wet = sum(r["wet"] for r in regs)
    ok = [r for r in regs if r["hum"] is not None and r["cut"]]
    sec = lambda r: r["wet"] * (1 - r["hum"] / 100)
    dry_ok = sum(sec(r) for r in ok)
    cu = sum(sec(r) * r["cut"] / 100 for r in ok)
    return dict(camiones=sum(r["camion"] for r in regs), wet=wet,
                dry=sum(sec(r) for r in regs if r["hum"] is not None),
                wet_sin_ley=sum(r["wet"] for r in regs if not r["cut"]),
                cu=cu, ley=cu / dry_ok * 100 if dry_ok else None, dry_con_ley=dry_ok)


def calcular_recepcion(d, R):
    """Recepción de mineral: por día, semana y mes; lotes con ley; stock reportado por el Jefe de Turno."""
    rec = dict(hay=bool(d.rec_lotes), alertas=[])
    R.rec = rec
    if not d.rec_lotes:
        return
    mes = d.mes
    enmes = lambda f: f is not None and (mes is None or (f.year, f.month) == mes)
    regs_mes = [r for r in d.rec_regs if enmes(r["fecha"])]
    # --- por día del mes (hasta el último día con recepción o molienda)
    ultimos = [r["fecha"] for r in regs_mes] + ([R.K["ultimo_dia"]] if R.K.get("ultimo_dia") else [])
    dias = []
    if mes and ultimos:
        f0, f1 = dt.date(mes[0], mes[1], 1), max(ultimos)
        mol = {x["fecha"]: x["mol_ta"] + x["mol_tb"] for x in R.dias}
        acum_r = acum_m = 0.0
        f = f0
        while f <= f1:
            dm = _agr([r for r in regs_mes if r["fecha"] == f and r["clase"] == "Mina" and r["productor"] == "Hefaistos"])
            do = _agr([r for r in regs_mes if r["fecha"] == f and r["clase"] == "Mina" and r["productor"] != "Hefaistos"])
            de = _agr([r for r in regs_mes if r["fecha"] == f and r["clase"] == "Especial"])
            acum_r += dm["wet"] + do["wet"] + de["wet"]
            acum_m += mol.get(f, 0.0)
            dias.append(dict(fecha=f, mina=dm["wet"], otros=do["wet"], esp=de["wet"], camiones=dm["camiones"] + do["camiones"],
                             todo=_agr([r for r in regs_mes if r["fecha"] == f]), acum_rec=acum_r, acum_mol=acum_m))
            f += dt.timedelta(days=1)
    rec["dias"] = dias
    # --- semanas y meses (toda la historia con fecha)
    sem, mes_h = defaultdict(list), defaultdict(list)
    for r in d.rec_regs:
        sem[_semana(r["fecha"])].append(r)
        mes_h[(r["fecha"].year, r["fecha"].month)].append(r)
    rec["semanas"] = [dict(clave=k, **_agr(v)) for k, v in sorted(sem.items())]
    rec["meses"] = [dict(clave=k, etiqueta=f"{MESES[k[1] - 1]}-{str(k[0])[2:]}", **_agr(v)) for k, v in sorted(mes_h.items())]
    rec["kpi"] = _agr(regs_mes)
    rec["kpi"]["lotes"] = len({r["lote"] for r in regs_mes})
    rec["kpi"]["hef"] = sum(r["wet"] for r in regs_mes if r["clase"] == "Mina" and r["productor"] == "Hefaistos")
    rec["kpi"]["otros"] = sum(r["wet"] for r in regs_mes if r["clase"] == "Mina" and r["productor"] != "Hefaistos")
    rec["kpi"]["esp"] = sum(r["wet"] for r in regs_mes if r["clase"] == "Especial")
    rec["kpi"]["productores"] = sorted({r["productor"] for r in regs_mes if r["clase"] == "Mina" and r["productor"] != "Hefaistos"})
    rec["kpi"]["total_wet"] = sum(r["wet"] for r in d.rec_regs)
    # --- lotes del mes (tabla)
    lotes = [l for l in d.rec_lotes if enmes(l["fecha"]) or enmes(l["fecha_ult"])]
    rec["lotes"] = sorted(lotes, key=lambda l: (l["fecha"] or dt.date(1970, 1, 1), l["lote"]), reverse=True)
    rec["lotes_todos"] = sorted(d.rec_lotes, key=lambda l: (l["fecha"] or dt.date(1970, 1, 1), l["lote"]))
    # --- stock reportado por el Jefe de Turno
    stock = []
    for (f, t), x in sorted(d.turnos.items()):
        if not enmes(f):
            continue
        vals = [x.get("stk_" + k) for k in ("cancha_mina", "cancha_esp", "pila_mina", "pila_esp")]
        if all(v is None for v in vals):
            continue
        stock.append(dict(fecha=f, turno=t, cancha_mina=vals[0] or 0.0, cancha_esp=vals[1] or 0.0,
                          pila_mina=vals[2] or 0.0, pila_esp=vals[3] or 0.0,
                          total=sum(v or 0.0 for v in vals),
                          txt={k: x.get("stk_txt_" + k, "") for k in ("cancha_mina", "cancha_esp", "pila_mina", "pila_esp")}))
    rec["stock"] = stock
    # --- conciliación de recepción
    nm = lambda f_: f_ is not None
    sin_ley = [l for l in lotes if not l["cut"]]
    if sin_ley:
        t = sum(l["wet"] for l in sin_ley)
        R.issues.append(("media", "Lotes recibidos sin ley en el Log",
                         f"{len(sin_ley)} lotes ({fx(t)} t húmedas): " + ", ".join(l["lote"] for l in sorted(sin_ley, key=lambda z: z["lote"]))))
    sin_met = [l for l in lotes if l["clase"] == "Mina" and not l["met"]]
    if sin_met:
        R.issues.append(("media", "Lotes recibidos sin N° Met asignado",
                         ", ".join(l["lote"] for l in sin_met) + " (aún sin muestra en la hoja RESUMEN)"))
    sin_hum = [l for l in lotes if l["hum"] is None]
    if sin_hum:
        R.issues.append(("baja", "Lotes sin humedad",
                         "No se calcula toneladas secas ni fino: " + ", ".join(l["lote"] for l in sin_hum)))
    if d.reg_lotes:
        n_max = max(d.reg_lotes)
        sin_f = defaultdict(list)
        for c_ in d.reg_camiones:
            if c_["fecha"] is None and c_["lote"] >= n_max - 100:
                sin_f[c_["lote"]].append(c_)
        if sin_f:
            tt = sum((c_["neto"] or 0) for v in sin_f.values() for c_ in v)
            nc = sum(len(v) for v in sin_f.values())
            prod = lambda n_: d.rec_terceros[n_]["productor"] if n_ in d.rec_terceros else None
            R.issues.append(("alta", "Camiones sin fecha de recepción en Registro-Lotes",
                             f"{nc} camiones ({fx(tt)} t) no entran en la recepción por día, semana ni mes. Lotes: "
                             + ", ".join(f"{n_:03d} ({len(v)})" + (f" {prod(n_)}" if prod(n_) else "") for n_, v in sorted(sin_f.items()))))
    for tipo, n, cam, f, b, ta, ne in d.rec_alertas:
        if f is None or enmes(f):
            lote = next((l for l in lotes if l["n"] == n), None)
            if f is None and lote is None:
                continue
            R.issues.append(("alta", "Neto ≠ bruto − tara",
                             f"Lote {n:03d} camión {cam}: bruto {fx(b, 2)} − tara {fx(ta, 2)} = {fx(b - ta, 2)} t, pero el neto dice {fx(ne, 2)} t"))
    for l in lotes:
        if l["clase"] == "Mina" and l["ton_resumen"] is not None and abs(l["ton_resumen"] - l["wet"]) > 0.5:
            R.issues.append(("media", "Registro-Lotes ≠ RESUMEN",
                             f"{l['lote']}: camiones suman {fx(l['wet'], 2)} t, RESUMEN dice {fx(l['ton_resumen'], 2)} t"))
    if d.log_en_recepcion:
        R.issues.append(("media", "Leyes tomadas de la copia del Log en el archivo de recepción",
                         "Cargue el Log de Muestras actual: la copia puede estar desactualizada"))


# ---------------------------------------------------------------- cálculo
CAB_MAX_CUT = 5.0   # %CuT: una ley de alimentación sobre este valor se considera fuera de rango
PLAN_DEFECTO = dict(molienda=21300.0, ley=1.14, rec=77.0, ley_conc=23.0, dias=30, rec_in_min=0.0, rec_in_max=0.0)   # 0 = sin plan


def rango_plan_in(plan):
    """(mín, máx) del plan de recuperación del Cu insoluble; None si no hay plan. Un solo valor = exacto (mín = máx)."""
    a, b = plan.get("rec_in_min") or 0.0, plan.get("rec_in_max") or 0.0
    if a <= 0 and b <= 0:
        return None
    a, b = (a or b), (b or a)
    return (min(a, b), max(a, b))


def texto_plan_in(plan):
    r = rango_plan_in(plan)
    if not r:
        return ""
    return f"{r[0]:.1f}".replace(".", ",") if r[0] == r[1] else f"{r[0]:.0f}–{r[1]:.0f}".replace(".", ",") if r[0] % 1 == 0 and r[1] % 1 == 0 else f"{r[0]:.1f}–{r[1]:.1f}".replace(".", ",")


def evaluar_plan_in(valor, plan):
    """Texto de la diferencia contra el plan del Cu insoluble ('' si no hay plan o valor)."""
    r = rango_plan_in(plan)
    if not r or valor is None:
        return ""
    lo, hi = r
    if lo == hi:
        d = valor - lo
        return ("+" if d >= 0 else "") + f"{d:.1f}".replace(".", ",") + " pp"
    if valor < lo:
        return f"{lo - valor:.1f}".replace(".", ",") + " pp bajo el rango"
    if valor > hi:
        return "+" + f"{valor - hi:.1f}".replace(".", ",") + " pp sobre el rango"
    return "dentro del rango"


def insoluble(cut, cus):
    """Cu insoluble (%) = CuT − CuS. None si falta algún dato o CuS > CuT (inconsistente)."""
    if cut is None or cus is None or cus > cut:
        return None
    return cut - cus


def rec_dos_productos(cab, conc, rel):
    """Recuperación (%) por leyes, fórmula de dos productos. None si no es válida."""
    if None in (cab, conc, rel) or cab <= 0 or conc <= 0 or rel < 0:
        return None
    if not (conc > cab > rel):
        return None
    r = conc * (cab - rel) / (cab * (conc - rel)) * 100.0
    return r if 0 < r <= 100 else None


class Resultado:
    pass


def _hm(txt):
    """«HH:MM» -> minutos desde las 00:00 (None si no hay hora)."""
    try:
        h, m = str(txt).split(":")[:2]
        return int(h) * 60 + int(m)
    except (ValueError, AttributeError):
        return None


def _intervalo(e):
    """Intervalo (inicio, fin) del evento en minutos desde el inicio de su turno (TA 20:00, TB 08:00); None sin hora."""
    ini = _hm(e["ini"])
    if ini is None:
        return None
    base = 20 * 60 if e["turno"] == "TA" else 8 * 60
    ini = (ini - base) % 1440
    return ini, ini + e["horas"] * 60.0


def _union_min(ints):
    """Minutos cubiertos por una lista de intervalos (sin contar dos veces lo que se traslapa)."""
    tot, fin = 0.0, None
    for a, b in sorted(ints):
        if fin is None or a > fin:
            tot += b - a
            fin = b
        elif b > fin:
            tot += b - fin
            fin = b
    return tot


def contar_horas_unicas(eventos):
    """Agrega a cada evento `horas_cont`: las horas que aporta sin repetir lo ya contado por otra área en el mismo turno.
    Una detención de molienda suele detener también flotación y se registra en ambas hojas; la hora de planta detenida
    se cuenta una sola vez. Molienda manda: a flotación solo se le cuenta lo que no traslapa con molienda."""
    por_turno = {}
    for e in eventos:
        e["horas_cont"] = e["horas"]
        e["coincide"] = 0.0
        por_turno.setdefault((e["fecha"], e["turno"]), []).append(e)
    for evs in por_turno.values():
        mol = [e for e in evs if e["area"] == "Molienda"]
        for e in evs:
            if e["area"] == "Molienda" or not mol:
                continue
            it = _intervalo(e)
            ims = [_intervalo(m) for m in mol]
            if it is not None and all(i is not None for i in ims):
                ya = _union_min(ims)
                con = _union_min(ims + [it]) - ya          # minutos nuevos que aporta flotación
                solape = max(0.0, e["horas"] - con / 60.0)
            else:                                           # sin horas de inicio: se compara por duración
                solape = min(e["horas"], sum(m["horas"] for m in mol))
            e["coincide"] = round(min(solape, e["horas"]), 4)
            e["horas_cont"] = round(max(e["horas"] - e["coincide"], 0.0), 4)
            if e["horas_cont"] < 0.02:                      # redondeo de minutos: queda totalmente cubierto
                e["horas_cont"], e["coincide"] = 0.0, e["horas"]
    return eventos


def calcular(d, plan=None):
    plan = dict(PLAN_DEFECTO, **(plan or {}))
    R = Resultado()
    R.plan = plan
    R.issues = []  # (gravedad, tema, detalle)
    usa_jefe = "jefe" in d.fuentes
    d.consolidar()

    # --- turnos
    filas = []
    for (f, t), x in sorted(d.turnos.items()):
        molido = x.get("molido_jt")
        if d.mes and (f.year, f.month) != d.mes:
            continue
        cab, conc, rel = x.get("cab_cut"), x.get("conc_cut"), x.get("rel_cut")
        cab_cus_x = x.get("cab_cus")
        cab_anom = cab is not None and cab > CAB_MAX_CUT
        if cab_anom:
            n_met = x.get("met_cab")
            R.issues.append(("alta", "Ley de cabeza fuera de rango",
                             f"{fmt_fecha(f)} {t}: cabeza {fx(cab, 2)} % CuT"
                             + (f" (Met-{n_met})" if n_met else "")
                             + f" > {fx(CAB_MAX_CUT, 1)} %; no se grafica ni entra a promedios. "
                               "Revisar el código Met asignado a la alimentación"))
            cab, cab_cus_x = None, None
        rec = rec_dos_productos(cab, conc, rel)
        cab_in = insoluble(cab, cab_cus_x)
        conc_in = insoluble(conc, x.get("conc_cus"))
        rel_in = insoluble(rel, x.get("rel_cus"))
        rec_in = rec_dos_productos(cab_in, conc_in, rel_in)
        if cab and rel is not None and rel >= cab:
            R.issues.append(("alta", "Relave anómalo",
                             f"{fmt_fecha(f)} {t}: relave {fx(rel, 2)} % ≥ cabeza {fx(cab, 2)} % (revisar códigos Met imputados)"))
        if (molido or 0) > 0 and not cab and not cab_anom and "log" in d.fuentes:
            R.issues.append(("media", "Molienda sin ley de cabeza",
                             f"{fmt_fecha(f)} {t}: {fx(molido, 0)} t molidas sin ley de cabeza"))
        filas.append(dict(fecha=f, turno=t, molido=molido or 0.0,
                          horas=x.get("horas_molino"), cab=cab, cab_cus=cab_cus_x,
                          conc=conc, rel=rel, rec=rec, cab_in=cab_in, conc_in=conc_in, rel_in=rel_in, rec_in=rec_in,
                          m100=x.get("m100_molino"), mibc=x.get("mibc"), pac=x.get("pac"),
                          pq733=x.get("pq733"), pq510=x.get("pq510"), dowf=x.get("dowf"),
                          nash=x.get("nash"), colchon=x.get("colchon"), bolas=x.get("bolas"), bolas_kgt=x.get("bolas_kgt")))
    R.turnos = filas
    for f, t, clave, n in d.avisos_cons:
        nom = {"cab": "cabeza", "conc": "concentrado", "rel": "relave"}[clave]
        R.issues.append(("alta", "Muestra sin ley en el Log",
                         f"{fmt_fecha(f)} {t}: Met-{n} ({nom}) asignada en Control Muestras pero sin CuT en el Log"))
    for f, t, n_, cols_ in d.dups_mes:
        R.issues.append(("alta", "Código de muestra duplicado en Control Muestras",
                         f"{fmt_fecha(f)} {t}: Met-{n_} está ingresado en {len(cols_)} corrientes del mismo turno "
                         f"({' / '.join(cols_)}); solo una puede ser correcta"))
    for f, t, clave, v in d.raros_mes:
        R.issues.append(("media", "Código no reconocido en Control Muestras",
                         f"{fmt_fecha(f)} {t} ({clave}): «{v}»"))
    rep_m = sorted(n for n in d.rep_multiples if n in d.usados)
    if rep_m:
        R.issues.append(("alta", "Más de una repetición (Rep) para la misma muestra",
                         "Se usó la ley simple; defina cuál Rep corresponde: "
                         + ", ".join(f"Met-{n}" for n in rep_m)))

    # --- lotes de concentrado
    lotes = d.lotes
    R.lotes = lotes
    wet = sum(l["wet"] for l in lotes) / 1000.0
    dry = sum(l["dry"] for l in lotes if l["dry"] is not None) / 1000.0
    con_ley = [l for l in lotes if l["cut"] and l["dry"] is not None]
    sin_ley = [l for l in lotes if not l["cut"]]
    cu_filt = sum(l["dry"] * l["cut"] / 100.0 for l in con_ley) / 1000.0
    dry_con_ley = sum(l["dry"] for l in con_ley) / 1000.0
    R.sin_ley = sin_ley
    # --- balance de masa POR TURNO (CuT y CuI): Cu fino filtrado del turno / Cu fino alimentado del turno.
    # Los lotes se asignan al turno que trae el Log/Filtrado (el filtrado es por lotes y se desfasa de la molienda:
    # dato indicativo, muy ruidoso por turno). Sin dato si no hay lotes ese turno, si algún lote del turno no tiene ley
    # (CuT, o CuS para CuI) o si la alimentación del turno no tiene ley de cabeza. Nunca se estima.
    agg_t = {}
    for l in lotes:
        z = agg_t.setdefault((l["fecha"], l["turno"]), dict(n=0, cu=0.0, cu_in=0.0, sin_cut=0, sin_cus=0))
        z["n"] += 1
        if l["dry"] is None or not l["cut"]:
            z["sin_cut"] += 1
            z["sin_cus"] += 1
            continue
        z["cu"] += l["dry"] * l["cut"] / 100000.0
        i_ = insoluble(l["cut"], l["cus"])
        if i_ is None:
            z["sin_cus"] += 1
        else:
            z["cu_in"] += l["dry"] * i_ / 100000.0
    for r in filas:
        z = agg_t.get((r["fecha"], r["turno"]))
        r["rec_bm"] = r["rec_in_bm"] = r["cu_filt_t"] = r["cu_in_filt_t"] = None
        if not z or r["molido"] <= 0:
            continue
        if r["cab"] and not z["sin_cut"]:
            r["cu_filt_t"] = z["cu"]
            r["rec_bm"] = z["cu"] / (r["molido"] * r["cab"] / 100.0) * 100
        if r["cab_in"] and not z["sin_cus"]:
            r["cu_in_filt_t"] = z["cu_in"]
            r["rec_in_bm"] = z["cu_in"] / (r["molido"] * r["cab_in"] / 100.0) * 100
    if sin_ley:
        t_sin = sum(l["dry"] or l["wet"] for l in sin_ley) / 1000.0
        R.issues.append(("alta", "Lotes sin ley",
                         f"{len(sin_ley)} lotes ({fx(t_sin)} t secas, {fx(t_sin / dry * 100)} % del filtrado) sin ley en el Log: "
                         + ", ".join(l['met'] for l in sin_ley)))

    # --- alimentación
    con_cab = [r for r in filas if r["molido"] > 0 and r["cab"]]
    molido_tot = sum(r["molido"] for r in filas)
    molido_cab = sum(r["molido"] for r in con_cab)
    cu_alim = sum(r["molido"] * r["cab"] / 100.0 for r in con_cab)
    con_cus = [r for r in con_cab if r["cab_cus"] is not None]
    rec_ok = [r for r in filas if r["rec"] and r["molido"] > 0]
    # Balance de masa: solo cuentan los lotes filtrados entre el primer y el último día con molienda y ley de cabeza
    # (+1 día por el desfase del filtrado). Lotes fuera de ese rango (p. ej. días sin molienda reportada) no tienen
    # alimentación contra la cual compararse y inflarían la recuperación.
    f_mol = sorted({r["fecha"] for r in con_cab})
    f_ini, f_fin = (f_mol[0], f_mol[-1] + dt.timedelta(days=1)) if f_mol else (None, None)
    en_rango = lambda l: f_ini is not None and l["fecha"] is not None and f_ini <= l["fecha"] <= f_fin
    K_excl = [l for l in lotes if not en_rango(l)]

    # Cu insoluble (CuT − CuS): mismo balance de masa que el Cu total, solo con turnos/lotes que tienen CuS
    con_in = [r for r in filas if r["molido"] > 0 and r["cab_in"] is not None]
    cu_in_alim = sum(r["molido"] * r["cab_in"] / 100.0 for r in con_in)
    lotes_in = [l for l in lotes if l["dry"] is not None and insoluble(l["cut"], l["cus"]) is not None]
    dry_in = sum(l["dry"] for l in lotes_in) / 1000.0
    cu_in_filt = sum(l["dry"] * insoluble(l["cut"], l["cus"]) / 100.0 for l in lotes_in) / 1000.0
    rec_in_ok = [r for r in filas if r["rec_in"] and r["molido"] > 0]
    cu_filt_bm = sum(l["dry"] * l["cut"] / 100.0 for l in con_ley if en_rango(l)) / 1000.0
    cu_in_filt_bm = sum(l["dry"] * insoluble(l["cut"], l["cus"]) / 100.0 for l in lotes_in if en_rango(l)) / 1000.0
    excl_cu = sum(l["dry"] * l["cut"] / 100.0 for l in K_excl if l["dry"] is not None and l["cut"]) / 1000.0
    K = {}
    K["bm_excl_n"], K["bm_excl_cu"] = len(K_excl), excl_cu
    K["bm_excl_desde"] = f_fin
    K["bm_excl_lotes"] = [l["met"] for l in K_excl]
    if K_excl and f_fin:
        R.issues.append(("alta", "Lotes filtrados fuera del balance de masa",
                         f"{len(K_excl)} lotes / {fx(excl_cu, 1)} t Cu filtrados en días sin molienda reportada "
                         f"(después del {fmt_fecha(f_fin)}): excluidos del balance de masa; revise el Reporte Jefe de Turno "
                         f"o es inventario del circuito"))
    K["molido"] = molido_tot
    K["molido_con_ley"] = molido_cab
    K["horas"] = sum(r["horas"] or 0 for r in filas)
    K["rate"] = molido_tot / K["horas"] if K["horas"] else None
    K["cab"] = cu_alim / molido_cab * 100 if molido_cab else None
    K["cab_cus"] = (sum(r["molido"] * r["cab_cus"] for r in con_cus) / sum(r["molido"] for r in con_cus)
                    if con_cus else None)
    K["cu_alim"] = cu_alim
    K["wet"], K["dry"] = wet, dry
    K["hum"] = (1 - dry / wet) * 100 if wet else None
    K["conc"] = (sum(l["dry"] * l["cut"] for l in con_ley) / 1000.0 / dry_con_ley) if dry_con_ley else None
    K["cu_filt"] = cu_filt
    K["dry_sin_ley"] = dry - dry_con_ley
    K["rec_bm"] = cu_filt_bm / cu_alim * 100 if cu_alim else None
    K["rec_leyes"] = (sum(r["rec"] * r["molido"] for r in rec_ok) / sum(r["molido"] for r in rec_ok)
                      if rec_ok else None)
    K["n_rec"] = len(rec_ok)
    K["cab_in"] = cu_in_alim / sum(r["molido"] for r in con_in) * 100 if con_in else None
    K["conc_in"] = cu_in_filt / dry_in * 100 if dry_in else None
    K["cu_in_alim"], K["cu_in_filt"] = cu_in_alim, cu_in_filt
    K["rec_in_bm"] = cu_in_filt_bm / cu_in_alim * 100 if cu_in_alim else None
    K["rec_in_leyes"] = (sum(r["rec_in"] * r["molido"] for r in rec_in_ok) / sum(r["molido"] for r in rec_in_ok)
                         if rec_in_ok else None)
    K["n_rec_in"] = len(rec_in_ok)
    # Cu soluble (CuS): mismo balance de masa y mismos turnos/lotes que el Cu insoluble (así CuT = CuS + CuI)
    cu_s_alim = sum(r["molido"] * r["cab_cus"] / 100.0 for r in con_in)
    cu_s_filt = sum(l["dry"] * l["cus"] / 100.0 for l in lotes_in if en_rango(l)) / 1000.0
    K["cu_s_alim"], K["cu_s_filt"] = cu_s_alim, cu_s_filt
    # Distribución del Cu de la alimentación (solo turnos con CuT y CuS del Log; sin ellos no entra): soluble + insoluble = 100 %
    cu_t_sub = sum(r["molido"] * r["cab"] / 100.0 for r in con_in)
    mol_sub = sum(r["molido"] for r in con_in)
    K["cu_t_sub"], K["mol_sub"] = cu_t_sub, mol_sub
    K["pct_cus_alim"] = cu_s_alim / cu_t_sub * 100 if cu_t_sub else None
    K["pct_cui_alim"] = cu_in_alim / cu_t_sub * 100 if cu_t_sub else None
    K["cab_t_sub"] = cu_t_sub / mol_sub * 100 if mol_sub else None      # ley CuT de esos mismos turnos
    K["cab_s_sub"] = cu_s_alim / mol_sub * 100 if mol_sub else None
    K["rec_s_bm"] = cu_s_filt / cu_s_alim * 100 if cu_s_alim else None
    K["n_cab_in"] = len(con_in)
    K["lotes_in"] = len(lotes_in)
    K["lotes_in_de"] = len(con_ley)
    K["n_turnos_molino"] = sum(1 for r in filas if r["molido"] > 0)
    K["n_con_ley"] = len(con_cab)
    K["lotes_bajo_obj"] = sum(1 for l in con_ley if l["cut"] < plan["ley_conc"])
    K["lotes_con_ley"] = len(con_ley)

    # --- plan
    cu_plan = plan["molienda"] * plan["ley"] / 100 * plan["rec"] / 100
    K["cu_plan"] = cu_plan
    K["dmt_plan"] = cu_plan / (plan["ley_conc"] / 100)
    fechas = [f for f in {r["fecha"] for r in filas if r["molido"] > 0}] + \
             [l["fecha"] for l in lotes]
    K["ultimo_dia"] = max(fechas) if fechas else None
    K["dias_transc"] = K["ultimo_dia"].day if K["ultimo_dia"] else 0
    R.K = K

    # --- series diarias
    dias = sorted({r["fecha"] for r in filas} | {l["fecha"] for l in lotes} | {f for f in d.dias if d.mes is None or _ym(f) == d.mes})
    D = []
    cum_cu_alim = cum_cu_filt = cum_in_alim = cum_in_filt = 0.0
    for f in dias:
        ta = next((r for r in filas if r["fecha"] == f and r["turno"] == "TA"), None)
        tb = next((r for r in filas if r["fecha"] == f and r["turno"] == "TB"), None)
        cu_a = sum(r["molido"] * r["cab"] / 100 for r in (ta, tb) if r and r["molido"] > 0 and r["cab"])
        ls = [l for l in lotes if l["fecha"] == f]
        cu_f = sum(l["dry"] * l["cut"] / 100000.0 for l in ls if l["cut"] and l["dry"] is not None)
        cu_ia = sum(r["molido"] * r["cab_in"] / 100 for r in (ta, tb) if r and r["molido"] > 0 and r["cab_in"] is not None)
        cu_if = sum(l["dry"] * insoluble(l["cut"], l["cus"]) / 100000.0 for l in ls
                    if l["dry"] is not None and insoluble(l["cut"], l["cus"]) is not None)
        cum_in_alim += cu_ia
        cum_in_filt += sum(l["dry"] * insoluble(l["cut"], l["cus"]) / 100000.0 for l in ls
                           if l["dry"] is not None and insoluble(l["cut"], l["cus"]) is not None and en_rango(l))
        cum_cu_alim += cu_a
        cum_cu_filt += sum(l["dry"] * l["cut"] / 100000.0 for l in ls if l["cut"] and l["dry"] is not None and en_rango(l))
        dj = d.dias.get(f, {})
        D.append(dict(
            fecha=f,
            mol_ta=ta["molido"] if ta else 0.0, mol_tb=tb["molido"] if tb else 0.0,
            h_ta=(ta or {}).get("horas") or 0.0, h_tb=(tb or {}).get("horas") or 0.0,
            chanc_ta=(dj.get("chanc_ta") or 0.0) if dj else None, chanc_tb=(dj.get("chanc_tb") or 0.0) if dj else None,
            chanc=(dj.get("chanc_ta", 0) or 0) + (dj.get("chanc_tb", 0) or 0) if dj else None,
            wet=sum(l["wet"] for l in ls) / 1000.0,
            dry=sum(l["dry"] for l in ls if l["dry"] is not None) / 1000.0,
            wet_jt=(dj.get("filt_ta", 0) + dj.get("filt_tb", 0)) if "filt_ta" in dj else None,
            agua_ta=dj.get("agua_ta", 0.0) or 0.0, agua_tb=dj.get("agua_tb", 0.0) or 0.0,
            fs_tranque=dj.get("fs_tranque") or [],
            cu_filt=cu_f, cu_alim=cu_a,
            rec_acum=(cum_cu_filt / cum_cu_alim * 100) if cum_cu_alim >= 10 else None,
            rec_in_acum=(cum_in_filt / cum_in_alim * 100) if cum_in_alim >= 5 else None))
    R.dias = D
    # --- detenciones de molienda >= 1 h (Jefe de Turno) y Pareto por causa
    ev = []
    for (f, t), x in sorted(d.turnos.items()):
        if d.mes is not None and _ym(f) != d.mes:
            continue
        for ini, fin, h, det, _causa_guardada in x.get("det_mol", []):
            c_, sc_ = clasificar_detalle(det)       # causa/subcausa se recalculan del Detalle (la causa guardada se ignora)
            ev.append(dict(fecha=f, turno=t, ini=ini, fin=fin, horas=h, detalle=det, causa=c_, subcausa=sc_))
    R.det_todas = ev
    R.det = [e for e in ev if e["horas"] >= 1.0]
    # todas las detenciones de molienda y flotación (para las pestañas Detenciones y Pareto)
    R.eventos = [dict(e, area="Molienda") for e in ev]
    for (f, t), x in sorted(d.turnos.items()):
        if d.mes is not None and _ym(f) != d.mes:
            continue
        for ini, fin, h, det, _causa_guardada in x.get("det_flo", []):
            c_, sc_ = clasificar_detalle(det)
            R.eventos.append(dict(fecha=f, turno=t, ini=ini, fin=fin, horas=h, detalle=det, causa=c_, subcausa=sc_, area="Flotación"))
    R.eventos.sort(key=lambda e: (e["fecha"], e["turno"], e["ini"]))
    contar_horas_unicas(R.eventos)
    par = {c: dict(causa=c, horas=0.0, n=0) for c in Datos.CAUSAS}
    for e in R.det:
        par[e["causa"]]["horas"] += e["horas"]
        par[e["causa"]]["n"] += 1
    R.pareto = sorted((v for v in par.values() if v["n"]), key=lambda v: -v["horas"])

    # --- agua de mar consumida (m3, Reporte Jefe de Turno R(1) col. 27-29)
    # m3/t solo con días en que hubo agua Y molienda (evita agua sin tonelaje, p. ej. 24-nov)
    ag = sum(r["agua_ta"] + r["agua_tb"] for r in D)
    ag_m = sum(r["agua_ta"] + r["agua_tb"] for r in D if r["mol_ta"] + r["mol_tb"] > 0)
    mol_ag = sum(r["mol_ta"] + r["mol_tb"] for r in D if r["agua_ta"] + r["agua_tb"] > 0)
    R.K["agua_m3"] = ag
    R.K["agua_m3t"] = (ag_m / mol_ag) if mol_ag > 0 else None
    for t in ("ta", "tb"):
        a_t = sum(r["agua_" + t] for r in D)
        a_tm = sum(r["agua_" + t] for r in D if r["mol_" + t] > 0)
        m_t = sum(r["mol_" + t] for r in D if r["agua_" + t] > 0)
        R.K["agua_" + t] = a_t
        R.K["agua_m3t_" + t] = (a_tm / m_t) if m_t > 0 else None
    R.K["agua_dias"] = sum(1 for r in D if r["agua_ta"] + r["agua_tb"] > 0)

    # --- conciliación Jefe de Turno vs lotes (húmedo por día)
    if usa_jefe and lotes:
        for r in D:
            if r["wet_jt"] is not None and abs(r["wet_jt"] - r["wet"]) > 0.5:
                R.issues.append(("baja", "Filtrado: Jefe de Turno ≠ oficial (se usa el oficial)",
                                 f"{fmt_fecha(r['fecha'])}: Jefe de Turno {fx(r['wet_jt'], 2)} t vs Filtrado V-S humedad {fx(r['wet'], 2)} t húmedas"))
    # --- P80
    mm = lambda l: [p for p in l if d.mes is None or _ym(p["fecha"]) == d.mes]
    R.p80_ro, R.p80_cn, R.p80_rel = mm(d.p80_ro), mm(d.p80_cn), mm(d.p80_rel)
    for nombre, lista in (("rougher", R.p80_ro), ("concentrado", R.p80_cn), ("relave", R.p80_rel)):
        fuera = [p for p in lista if p["p80"] is None]
        if fuera:
            R.issues.append(("baja", f"P80 {nombre} fuera de rango",
                             f"{len(fuera)} de {len(lista)} muestras con P80 fuera de mallas (< 44 o > 278 µm): no se grafican"))
    # --- cobertura
    R.cobertura = dict(
        turnos_molino=K["n_turnos_molino"], con_ley=K["n_con_ley"],
        rec=K["n_rec"], lotes=len(lotes), lotes_con_ley=len(con_ley))
    calcular_recepcion(d, R)
    orden = {"alta": 0, "media": 1, "baja": 2}
    R.issues.sort(key=lambda x: orden[x[0]])
    return R


def proximo_miercoles(hoy=None):
    """Miércoles de envío: hoy si es miércoles, si no el próximo."""
    hoy = hoy or dt.date.today()
    return hoy + dt.timedelta(days=(2 - hoy.weekday()) % 7)


ESTADOS = ["Pendiente", "En proceso", "Cerrado"]
NOMBRE_SEG = "seguimiento_pendientes.json"


def carpeta_seguimiento_defecto():
    import os
    return os.path.join(os.path.expanduser("~"), ".psd_reportabilidad")


def ruta_seguimiento(carpeta=None):
    import os
    return os.path.join(carpeta or carpeta_seguimiento_defecto(), NOMBRE_SEG)


def usuario_actual():
    import getpass
    try:
        return getpass.getuser()
    except Exception:
        return "?"


def ahora_iso():
    return dt.datetime.now().replace(microsecond=0).isoformat(sep=" ")


def _leer_json(ruta):
    import json
    try:
        with open(ruta, encoding="utf-8") as fh:
            d = json.load(fh)
        return d if isinstance(d, dict) else {}
    except Exception:
        return {}


def fusionar_seguimiento(base, otro, gana_empate=False):
    """Por cada pendiente gana la ficha con la modificación más reciente."""
    for t, e in otro.items():
        if not isinstance(e, dict):
            continue
        mo, mb = e.get("modificado", ""), base.get(t, {}).get("modificado", "")
        if t not in base or mo > mb or (gana_empate and mo == mb):
            base[t] = dict(e)
    return base


def cargar_seguimiento(carpeta=None):
    """Lee el archivo común y las copias de conflicto que OneDrive/SharePoint
    genere (seguimiento_pendientes*.json), y las fusiona."""
    import glob, os
    carpeta = carpeta or carpeta_seguimiento_defecto()
    seg = {}
    for ruta in sorted(glob.glob(os.path.join(carpeta, "seguimiento_pendientes*.json"))):
        fusionar_seguimiento(seg, _leer_json(ruta))
    return seg


def guardar_seguimiento(seg, carpeta=None):
    """Relee el archivo común, fusiona (gana lo más reciente) y escribe.
    Solo se guardan fichas editadas por una persona. Actualiza `seg` en memoria."""
    import json, os
    carpeta = carpeta or carpeta_seguimiento_defecto()
    os.makedirs(carpeta, exist_ok=True)
    disco = cargar_seguimiento(carpeta)
    fusionar_seguimiento(disco, {t: e for t, e in seg.items() if e.get("modificado")}, gana_empate=True)
    ruta = ruta_seguimiento(carpeta)
    tmp = ruta + ".tmp"
    with open(tmp, "w", encoding="utf-8") as fh:
        json.dump(disco, fh, ensure_ascii=False, indent=1)
    os.replace(tmp, ruta)
    for t, e in disco.items():
        seg[t] = e
    return seg


def sincronizar_seguimiento(seg, issues):
    """Agrega en memoria fichas por defecto a los pendientes nuevos (no se guardan
    hasta que alguien las edita)."""
    for _, t, _ in issues:
        seg.setdefault(t, {"estado": "Pendiente", "responsable": "", "cierre": "",
                           "comentario": "", "modificado": "", "por": ""})
    return seg


def ultima_actualizacion(seg):
    """(fecha-hora, usuario) de la última modificación hecha por alguien."""
    mod = [(e["modificado"], e.get("por", "")) for e in seg.values() if e.get("modificado")]
    return max(mod) if mod else ("", "")


def _f(d):
    return d.strftime("%d-%m-%y") if d else "—"


def _cierre_dt(txt):
    try:
        return dt.date.fromisoformat(txt) if txt else None
    except ValueError:
        return None


def mensaje_pendientes(R, hoy=None, seg=None):
    """Texto semanal para metalurgistas con pendientes, estado, responsable y cierre."""
    hoy = hoy or dt.date.today()
    seg = seg or {}
    corte = R.K.get("ultimo_dia")
    nom = {"alta": "ALTA (corregir esta semana)", "media": "MEDIA", "baja": "BAJA (informativo)"}
    L = ["Pendientes de datos – Planta Santo Domingo",
         f"Emitido: {_f(hoy)}   |   Corte de datos: {_f(corte)}", ""]
    if not R.issues:
        L.append("Sin pendientes detectados con los archivos cargados.")
    n = faltan = vencidos = 0
    for g in ("alta", "media", "baja"):
        its = [i for i in R.issues if i[0] == g]
        if not its:
            continue
        L.append(f"— Prioridad {nom[g]} —")
        for _, tema, det in its:
            n += 1
            e = seg.get(tema, {})
            cierre = _cierre_dt(e.get("cierre", ""))
            venc = bool(cierre and cierre < hoy and e.get("estado") != "Cerrado")
            vencidos += venc
            if not e.get("responsable") or not cierre:
                faltan += 1
            L.append(f"{n}. {tema}")
            for ln in str(det).splitlines():
                L.append(f"   {ln}")
            L.append(f"   Estado: {e.get('estado', 'Pendiente')}   |   Responsable: {e.get('responsable') or '—'}"
                     f"   |   Cierre: {_f(cierre)}{'  (VENCIDO)' if venc else ''}")
            if e.get("comentario"):
                L.append(f"   Comentario: {e['comentario']}")
        L.append("")
    detectados = {i[1] for i in R.issues}
    cerr = [(t, e) for t, e in seg.items()
            if t not in detectados and e.get("modificado") and e.get("estado") == "Cerrado"
            and (hoy - dt.date.fromisoformat(e["modificado"][:10])).days <= 14]
    sin_det = [(t, e) for t, e in seg.items()
               if t not in detectados and e.get("modificado") and e.get("estado") != "Cerrado"]
    if sin_det:
        L.append("— Dejaron de detectarse en los datos (confirmar cierre) —")
        for t, e in sin_det:
            L.append(f"• {t}  (estado: {e.get('estado')}; responsable: {e.get('responsable') or '—'})")
        L.append("")
    if cerr:
        L.append("— Cerrados en los últimos 14 días —")
        for t, e in cerr:
            L.append(f"• {t}  (cerrado el {e['modificado'][8:10]}-{e['modificado'][5:7]}-{e['modificado'][2:4]}; "
                     f"responsable: {e.get('responsable') or '—'})")
        L.append("")
    if n:
        L.append(f"Resumen: {n} abiertos, {vencidos} vencidos, {faltan} sin responsable o fecha de cierre.")
    if faltan:
        L.append("Se solicita indicar responsable y fecha de cierre en los puntos que no los tienen.")
    L.append("Los puntos se vuelven a evaluar al cargar los archivos actualizados.")
    return "\n".join(L)


# ---------------------------------------------------------------------------
# Envío por correo: crea el borrador con el listado COMPLETO en el cuerpo
# ---------------------------------------------------------------------------
def _html_cuerpo(txt):
    import html
    out = []
    for ln in txt.split("\n"):
        e = html.escape(ln)
        n = len(e) - len(e.lstrip(" "))
        out.append("&nbsp;" * n + e[n:])
    return "<div style=\"font-family:Menlo,Consolas,monospace;font-size:12px\">" + "<br>".join(out) + "</div>"


_AS_OUTLOOK = '''on run argv
  set AppleScript's text item delimiters to ","
  set addrs to text items of (item 3 of argv)
  set AppleScript's text item delimiters to ""
  tell application "Microsoft Outlook"
    set m to make new outgoing message with properties {subject:(item 1 of argv), content:(item 2 of argv)}
    repeat with a in addrs
      if (a as text) is not "" then make new recipient at m with properties {email address:{address:(a as text)}}
    end repeat
    open m
    activate
  end tell
end run'''

_AS_MAIL = '''on run argv
  set AppleScript's text item delimiters to ","
  set addrs to text items of (item 3 of argv)
  set AppleScript's text item delimiters to ""
  tell application "Mail"
    set m to make new outgoing message with properties {subject:(item 1 of argv), content:(item 2 of argv), visible:true}
    repeat with a in addrs
      if (a as text) is not "" then
        tell m to make new to recipient at end of to recipients with properties {address:(a as text)}
      end if
    end repeat
    activate
  end tell
end run'''

_PS_OUTLOOK = ('$o = New-Object -ComObject Outlook.Application; $m = $o.CreateItem(0); '
               '$m.Subject = $env:PSD_ASUNTO; $m.To = $env:PSD_PARA; $m.Body = $env:PSD_CUERPO; $m.Display()')


def crear_borrador_correo(para, asunto, cuerpo, cliente="auto"):
    """Abre un correo nuevo con el texto completo en el cuerpo.
    cliente: auto | outlook | mail | predeterminado (este último no intenta nada aquí).
    Devuelve el método usado: 'outlook', 'mail', 'outlook-win' o '' si no se pudo
    (en ese caso el llamador usa mailto + portapapeles)."""
    import os, subprocess, sys
    dest = ",".join(x.strip() for x in para.replace(";", ",").split(",") if x.strip())
    try:
        if sys.platform == "darwin":
            if cliente in ("auto", "outlook") and os.path.isdir("/Applications/Microsoft Outlook.app"):
                r = subprocess.run(["osascript", "-e", _AS_OUTLOOK, asunto, _html_cuerpo(cuerpo), dest],
                                   capture_output=True, timeout=40)
                if r.returncode == 0:
                    return "outlook"
            if cliente in ("auto", "mail"):
                r = subprocess.run(["osascript", "-e", _AS_MAIL, asunto, cuerpo, dest],
                                   capture_output=True, timeout=40)
                if r.returncode == 0:
                    return "mail"
        elif sys.platform.startswith("win") and cliente in ("auto", "outlook"):
            env = dict(os.environ, PSD_ASUNTO=asunto, PSD_PARA=dest.replace(",", ";"), PSD_CUERPO=cuerpo)
            r = subprocess.run(["powershell", "-NoProfile", "-Command", _PS_OUTLOOK],
                               env=env, capture_output=True, timeout=40)
            if r.returncode == 0:
                return "outlook-win"
    except Exception:
        pass
    return ""


# ---------------------------------------------------------------------------
# Datos compartidos: última versión de cada planilla en la carpeta común
# ---------------------------------------------------------------------------
def carpeta_datos(carpeta):
    import os
    return os.path.join(carpeta, "datos")


def leer_meta_datos(carpeta):
    import os
    return _leer_json(os.path.join(carpeta_datos(carpeta), "meta.json"))


def datos_compartidos(carpeta):
    """{tipo: (ruta_xlsx, meta)} de lo publicado en la carpeta común."""
    import os
    meta = leer_meta_datos(carpeta)
    out = {}
    for tipo, m in meta.items():
        r = os.path.join(carpeta_datos(carpeta), f"{tipo}.xlsx")
        if os.path.isfile(r) and tipo in NOMBRES:
            out[tipo] = (r, m)
    return out


def publicar_datos(carpeta, ruta, tipo, forzar=False):
    """Copia la planilla a la carpeta común. Devuelve (estado, meta_existente) con
    estado: 'publicado' | 'igual' (ya estaba esa misma versión) | 'mas_nuevo'
    (lo compartido es más reciente que el archivo local y no se forzó)."""
    import os, shutil, json
    d = carpeta_datos(carpeta)
    os.makedirs(d, exist_ok=True)
    mt = os.path.getmtime(ruta)
    meta = leer_meta_datos(carpeta)
    ex = meta.get(tipo)
    if ex and abs(ex.get("mtime", 0) - mt) < 1 and ex.get("tam") == os.path.getsize(ruta):
        return "igual", ex
    if ex and ex.get("mtime", 0) > mt + 1 and not forzar:
        return "mas_nuevo", ex
    dest = os.path.join(d, f"{tipo}.xlsx")
    tmp = dest + ".tmp"
    shutil.copyfile(ruta, tmp)
    os.replace(tmp, dest)
    meta = leer_meta_datos(carpeta)  # releer por si otro publicó otro tipo en el intervalo
    meta[tipo] = {"archivo": os.path.basename(ruta), "por": usuario_actual(), "cargado": ahora_iso(),
                  "mtime": mt, "tam": os.path.getsize(ruta)}
    mp = os.path.join(d, "meta.json")
    with open(mp + ".tmp", "w", encoding="utf-8") as fh:
        json.dump(meta, fh, ensure_ascii=False, indent=1)
    os.replace(mp + ".tmp", mp)
    return "publicado", None


# ---------------------------------------------------------------- bases mensuales
# Una base por mes en <carpeta compartida>/bases/AAAA-MM.json. Cada tipo de archivo mensual
# (jefe, control, p80, oficial) ocupa su propia sección, así que dos personas que suben
# archivos distintos del mismo mes no se pisan. El plan del mes va en la misma base.
def _json_default(o):
    if isinstance(o, dt.datetime):
        return {"__dt": o.isoformat()}
    if isinstance(o, dt.date):
        return {"__d": o.isoformat()}
    raise TypeError(type(o))


def _json_hook(o):
    if "__d" in o:
        return dt.date.fromisoformat(o["__d"])
    if "__dt" in o:
        return dt.datetime.fromisoformat(o["__dt"])
    return o


def clave_mes(ym):
    return f"{ym[0]:04d}-{ym[1]:02d}"


def mes_de_clave(txt):
    a, b = txt.split("-")
    return int(a), int(b)


def nombre_mes(ym):
    n = ["enero", "febrero", "marzo", "abril", "mayo", "junio", "julio", "agosto",
         "septiembre", "octubre", "noviembre", "diciembre"][ym[1] - 1]
    return f"{n} {ym[0]}"


def meses_de_tipo(d, tipo):
    if tipo == "jefe":
        cons = ("cab_cut", "cab_cus", "conc_cut", "conc_cus", "rel_cut", "rel_cus", "met_cab", "met_conc", "met_rel")
        return sorted({_ym(f) for (f, _), x in d.turnos.items()
                       if f.year >= 2020 and any(k not in cons for k in x)} | {_ym(f) for f in d.dias if f.year >= 2020})
    if tipo == "control":
        return sorted({_ym(a["fecha"]) for a in d.asignacion
                       if a["fecha"].year >= 2020 and any(a[k] for k in ("cab", "conc", "rel"))})
    if tipo == "p80":
        return sorted({_ym(p["fecha"]) for p in d.p80_ro + d.p80_cn + d.p80_rel})
    return sorted(_filtrar_oficial(d.oficial))


def _filtrar_oficial(oficial, minimo=1.0):
    """Meses del filtrado oficial con al menos `minimo` t húmedas (descarta filas sueltas con fecha errónea)."""
    tot = defaultdict(float)
    for o in oficial:
        if o["fecha"].year >= 2020:
            tot[_ym(o["fecha"])] += o["wet"] or 0
    return {m for m, v in tot.items() if v >= minimo}


def seccion_mes(d, tipo, ym):
    """Lo que el tipo de archivo `tipo` aporta al mes `ym`, en estructuras simples (serializables)."""
    en = lambda f: _ym(f) == ym
    if tipo == "jefe":
        cons = ("cab_cut", "cab_cus", "conc_cut", "conc_cus", "rel_cut", "rel_cus", "met_cab", "met_conc", "met_rel")
        ts = []
        for (f, t), x in d.turnos.items():
            y = {k: v for k, v in x.items() if k not in cons}
            if en(f) and y:
                ts.append([f, t, y])
        return dict(turnos=ts, dias=[[f, dict(x)] for f, x in d.dias.items() if en(f)])
    if tipo == "control":
        return dict(asignacion=[dict(a) for a in d.asignacion if en(a["fecha"])],
                    raros=[list(c) for c in d.codigos_raros if en(c[0])],
                    dups=[[c[0], c[1], c[2], list(c[3])] for c in d.dups_control if en(c[0])])
    if tipo == "p80":
        return dict(p80_ro=[p for p in d.p80_ro if en(p["fecha"])], p80_cn=[p for p in d.p80_cn if en(p["fecha"])],
                    p80_rel=[p for p in d.p80_rel if en(p["fecha"])])
    return dict(oficial=[o for o in d.oficial if en(o["fecha"])])


def _aplicar_seccion(d, tipo, sec):
    t = Datos()
    if tipo == "jefe":
        for f, tu, x in sec.get("turnos", []):
            t.turnos[(f, tu)].update(x)
        for f, x in sec.get("dias", []):
            t.dias[f].update(x)
    elif tipo == "control":
        t.asignacion = sec.get("asignacion", [])
        t.codigos_raros = [tuple(c) for c in sec.get("raros", [])]
        t.dups_control = [(c[0], c[1], c[2], list(c[3])) for c in sec.get("dups", [])]
    elif tipo == "p80":
        t.p80_ro, t.p80_cn = sec.get("p80_ro", []), sec.get("p80_cn", [])
        t.p80_rel = sec.get("p80_rel", [])
    else:
        t.oficial = sec.get("oficial", [])
    d._fusionar(t, tipo)


def carpeta_bases(carpeta):
    import os
    return os.path.join(carpeta, "bases")


def _ruta_base(carpeta, ym):
    import os
    return os.path.join(carpeta_bases(carpeta), clave_mes(ym) + ".json")


def leer_base(carpeta, ym):
    import os, json
    r = _ruta_base(carpeta, ym)
    if not os.path.isfile(r):
        return {}
    try:
        with open(r, encoding="utf-8") as fh:
            return json.load(fh, object_hook=_json_hook)
    except Exception:
        return {}


def _escribir_base(carpeta, ym, base):
    import os, json
    os.makedirs(carpeta_bases(carpeta), exist_ok=True)
    r = _ruta_base(carpeta, ym)
    with open(r + ".tmp", "w", encoding="utf-8") as fh:
        json.dump(base, fh, ensure_ascii=False, default=_json_default)
    os.replace(r + ".tmp", r)


def publicar_bases(d, carpeta, tipo, archivo="", planes=None, meses=None):
    """Reparte lo cargado de `tipo` por mes y actualiza solo esa sección en la base de cada mes.
    Devuelve la lista de meses escritos."""
    out = []
    for ym in (meses if meses is not None else meses_de_tipo(d, tipo)):
        base = leer_base(carpeta, ym)
        base.setdefault("secciones", {})[tipo] = seccion_mes(d, tipo, ym)
        base.setdefault("meta", {})[tipo] = {"archivo": archivo, "por": usuario_actual(), "cargado": ahora_iso()}
        if planes and clave_mes(ym) in planes:
            base["plan"] = planes[clave_mes(ym)]
        _escribir_base(carpeta, ym, base)
        out.append(ym)
    return out


def guardar_plan_base(carpeta, ym, plan):
    base = leer_base(carpeta, ym)
    if not base:
        return
    base["plan"] = dict(plan)
    base["plan_por"] = usuario_actual()
    _escribir_base(carpeta, ym, base)


def bases_compartidas(carpeta):
    """{(año, mes): meta} de las bases publicadas."""
    import os
    r = carpeta_bases(carpeta)
    out = {}
    if os.path.isdir(r):
        for f in sorted(os.listdir(r)):
            if f.endswith(".json") and len(f) == 12:
                try:
                    ym = mes_de_clave(f[:7])
                except ValueError:
                    continue
                out[ym] = leer_base(carpeta, ym).get("meta", {})
    return out


def cargar_bases(d, carpeta, meses=None):
    """Carga en `d` las bases publicadas (todas, o solo `meses`). Devuelve ({mes: plan}, [(tipo, meta)])."""
    planes, metas = {}, []
    for ym in bases_compartidas(carpeta):
        if meses and ym not in meses:
            continue
        base = leer_base(carpeta, ym)
        for tipo, sec in base.get("secciones", {}).items():
            if tipo in MENSUALES:
                _aplicar_seccion(d, tipo, sec)
                m = base.get("meta", {}).get(tipo, {})
                metas.append((tipo, m))
                d.fuentes[tipo] = f"{m.get('archivo') or tipo} (compartido)"
        if base.get("plan"):
            planes[clave_mes(ym)] = base["plan"]
    return planes, metas
