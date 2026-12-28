"""Pruebas del balance semanal de agua: python3 test_agua_semanal.py"""
import datetime as dt
import psd_core as c

D = dt.date


def dia(f, mta=0.0, mtb=0.0, ata=0.0, atb=0.0, fs=None):
    return dict(fecha=f, mol_ta=mta, mol_tb=mtb, agua_ta=ata, agua_tb=atb, fs_tranque=fs or [])


def cerca(a, b, tol=1e-6):
    assert abs(a - b) <= tol, (a, b)


def semana_completa():
    # lunes 2026-12-07 a domingo 13: 7 días × 2 turnos × 400 t; mar 500 m³/turno
    ds = [dia(D(2026, 12, 7) + dt.timedelta(days=i), 400, 400, 500, 500) for i in range(7)]
    w = c.balance_agua_semanal(ds, lambda a, b: (0.01, "test"))[0]
    assert not w["parcial"] and w["turnos_op"] == 14 and not w["insuficiente"]
    cerca(w["t_secas"], 5600)
    cerca(w["mar"], 7000)
    cerca(w["mar_t"], 1.25)
    cerca(w["hum_m3"], 5600 * 0.01 / 0.99)
    cerca(w["req_md"], 5600 * (1 - .355) / .355)
    cerca(w["rec_med"], w["req_md"] - 7000 - w["hum_m3"])
    assert w["rec_min"] < w["rec_med"] < w["rec_max"]           # S=37 % -> mínimo, S=34 % -> máximo
    cerca(w["rec_max"], 5600 * (1 - .34) / .34 - 7000 - w["hum_m3"])
    cerca(w["rec_min"], 5600 * (1 - .37) / .37 - 7000 - w["hum_m3"])


def semana_parcial_y_insuficiente():
    ds = [dia(D(2026, 12, 1), 400, 400, 100, 100), dia(D(2026, 12, 2), 0, 300, 0, 100)]     # mar mmismo lunes 30-nov
    w = c.balance_agua_semanal(ds)[0]
    assert w["parcial"] and w["turnos_op"] == 3 and not w["insuficiente"]
    cerca(w["t_secas"], 1100)
    assert w["humedad"] == 0 and any("humedad" in o for o in w["obs"])
    ds = [dia(D(2026, 12, 1), 400, 400, 100, 100)]
    w = c.balance_agua_semanal(ds)[0]
    assert w["insuficiente"] and w["rec_med"] is None and any("insuficiente" in o for o in w["obs"])


def sin_molienda():
    ds = [dia(D(2026, 12, 7) + dt.timedelta(days=i), 0, 0, 50, 0) for i in range(7)]
    w = c.balance_agua_semanal(ds)[0]
    assert w["insuficiente"] and w["t_secas"] == 0 and w["rec_t_med"] is None


def mar_cero_y_negativo():
    ds = [dia(D(2026, 12, 7) + dt.timedelta(days=i), 400, 400, 0 if i == 0 else 2000, 2000) for i in range(7)]
    w = c.balance_agua_semanal(ds)[0]
    assert w["turnos_mar0"] == [(D(2026, 12, 7), "TA")]
    assert w["rec_med"] < 0 and any("negativa" in o for o in w["obs"])


def solidos_extremos():
    ds = [dia(D(2026, 12, 7) + dt.timedelta(days=i), 400, 400, 500, 500) for i in range(7)]
    for s in ((0.10, 0.50, 0.90), (0.34, 0.34, 0.34)):
        w = c.balance_agua_semanal(ds, solidos=s)[0]
        assert w["rec_min"] <= w["rec_med"] <= w["rec_max"]
    cerca(w["rec_max"], w["rec_min"])
    # orden de entrada indiferente
    a = c.balance_agua_semanal(ds, solidos=(0.37, 0.355, 0.34))[0]
    b = c.balance_agua_semanal(ds, solidos=(0.34, 0.355, 0.37))[0]
    cerca(a["rec_max"], b["rec_max"])


def semana_con_mar_en_turno_sin_molienda():
    ds = [dia(D(2026, 12, 7) + dt.timedelta(days=i), 400, 0 if i == 3 else 400, 500, 500) for i in range(7)]
    w = c.balance_agua_semanal(ds)[0]
    cerca(w["mar_sin_molienda"], 500)
    assert any("turnos sin molienda" in o for o in w["obs"])


def detecta_fs():
    si = ["08:00 Bomba de impulsión agua de Tranque f/s", "Bomba de tranque F/S.", "Se cortan correas bomba de recuperacion de agua, F/S",
          "08:00 bomba Tranque sin impulsión", "Bba agua Tranque f/s por baja impulsión", "bomba de recuperación fuera de servicio"]
    no = ["Bomba agua Tranque operando normal", "Bomba de rajo F/S", "Bomba agua mar F/S", "11:00 bomba Tranque e/s descargando a Piscina", "Sin novedad"]
    for t in si:
        assert c.detecta_fs_tranque(t), t
    for t in no:
        assert not c.detecta_fs_tranque(t), t


def humedad_lotes():
    rec = dict(lotes_todos=[dict(fecha=D(2026, 12, 8), wet=1000, hum=1.0), dict(fecha=D(2026, 12, 9), wet=3000, hum=2.0),
                            dict(fecha=D(2026, 11, 1), wet=1000, hum=5.0)],
               lotes=[dict(fecha=D(2026, 12, 8), wet=1000, hum=1.0), dict(fecha=D(2026, 12, 9), wet=3000, hum=2.0)])
    f = c.humedad_ponderada_lotes(rec)
    h, t = f(D(2026, 12, 7), D(2026, 12, 13))
    cerca(h, 0.0175)
    assert "semana" in t
    h, t = f(D(2026, 12, 14), D(2026, 12, 20))
    cerca(h, 0.0175)
    assert "mes" in t
    assert c.humedad_ponderada_lotes({})(D(2026, 12, 7), D(2026, 12, 13))[0] is None


if __name__ == "__main__":
    for f in (semana_completa, semana_parcial_y_insuficiente, sin_molienda, mar_cero_y_negativo, solidos_extremos,
              semana_con_mar_en_turno_sin_molienda, detecta_fs, humedad_lotes):
        f()
        print("ok", f.__name__)
