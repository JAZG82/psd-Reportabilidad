"""Pruebas del Resumen (CuS balance de masa) y del balance de masa por turno; usa los archivos reales si están: python3 test_resumen_rec.py"""
import os, sys
import psd_core as c

U = "/mnt/user-data/uploads/"
O = U + "Operaciones - Documentos/"
RUTAS = [U + "fd28b46b-Reporte_Jefe_Turno_PSD_-_NOVIEMBRE.xlsx",
         O + "Control Operaciones PSD/Reporte jefe Turno/Reporte Jefe Turno PSD - DICIEMBRE.xlsx",
         O + "Planillas Turno/CONTROL_MUESTRAS_PLANTA.xlsx", O + "Planillas Turno/Recepción y Lotes Chancado.xlsx",
         O + "Metalurgia/Filtrado V-S humedad.xlsx"]


def main():
    if not all(os.path.exists(r) for r in RUTAS):
        print("archivos reales no disponibles: se omite")
        return
    d = c.Datos()
    for r in RUTAS:
        d.cargar(r)
    for mes in ((2026, 11), (2026, 12)):
        d.mes_sel = mes
        R = c.calcular(d)
        K = R.K
        assert d.mes == mes
        # CuT = CuS + CuI en el balance de masa (mismos turnos/lotes): fino alimentado y filtrado
        if K["cu_in_alim"]:
            assert K["rec_s_bm"] is not None and K["cu_s_alim"] > 0
            assert abs(K["cu_s_filt"] / K["cu_s_alim"] * 100 - K["rec_s_bm"]) < 1e-9
        n = 0
        for r in R.turnos:
            for k in ("rec_bm", "rec_in_bm"):
                assert k in r
            if r["rec_bm"] is not None:
                n += 1
                assert r["molido"] > 0 and r["cab"] and r["cu_filt_t"] is not None
            else:
                assert r["cu_filt_t"] is None            # nunca se estima
            if r["molido"] <= 0 or not r["cab"]:
                assert r["rec_bm"] is None
        # lotes fuera del rango con molienda no entran al balance de masa; los totales de Cu filtrado no cambian
        fm = sorted({r["fecha"] for r in R.turnos if r["molido"] > 0 and r["cab"]})
        fin = fm[-1] + __import__("datetime").timedelta(days=1)
        dentro = [l for l in R.lotes if l["fecha"] and fm[0] <= l["fecha"] <= fin and l["cut"] and l["dry"] is not None]
        cu_dentro = sum(l["dry"] * l["cut"] / 100 for l in dentro) / 1000
        assert abs(K["rec_bm"] - cu_dentro / K["cu_alim"] * 100) < 1e-9
        for k in ("rec_bm", "rec_in_bm", "rec_s_bm"):
            assert K[k] is None or K[k] <= 100, (mes, k, K[k])
        if mes == (2026, 11):
            assert K["bm_excl_n"] > 0 and any(i[1].startswith("Lotes filtrados fuera") for i in R.issues)
            assert K["cu_filt"] > cu_dentro                       # el total filtrado sigue incluyendo todo
        if mes == (2026, 12):
            assert abs(K["rec_bm"] - 73.07) < 0.05 and abs(K["rec_in_bm"] - 76.35) < 0.05 and abs(K["rec_s_bm"] - 24.23) < 0.05
        # distribución soluble/insoluble de la alimentación: suman 100 % y las leyes cuadran (mismos turnos)
        assert abs(K["pct_cus_alim"] + K["pct_cui_alim"] - 100) < 1e-9
        assert abs(K["cab_s_sub"] + K["cab_in"] - K["cab_t_sub"]) < 1e-9
        assert 0 <= K["pct_cus_alim"] <= 100
        # solo turnos con CuT y CuS: recomputo independiente
        ts = [r for r in R.turnos if r["molido"] > 0 and r["cab"] and r["cab_cus"] is not None and r["cab_cus"] <= r["cab"]]
        assert abs(K["mol_sub"] - sum(r["molido"] for r in ts)) < 1e-6
        print(mes, "% soluble/insoluble alimentación:", round(K["pct_cus_alim"], 1), round(K["pct_cui_alim"], 1),
              "| CuT/CuS/CuI turnos con CuS:", round(K["cab_t_sub"], 3), round(K["cab_s_sub"], 3), round(K["cab_in"], 3), "| n", K["n_cab_in"])
        print(mes, "bm CuT/CuI/CuS:", round(K["rec_bm"], 1), round(K["rec_in_bm"], 1), round(K["rec_s_bm"], 1), "excluidos:", K["bm_excl_n"], round(K["bm_excl_cu"], 1))
        print(mes, "turnos con rec_bm:", n, "rec_s_bm:", round(K["rec_s_bm"], 1))
    print("OK")


main()


def test_clave_graficos():
    import re
    from psd_app import Pagina
    a = Pagina._k("Pareto de detenciones por causa (h, sin repetir lo que coincide entre áreas): 90,5 h en 25 evento(s)")
    b = Pagina._k("Pareto de detenciones por causa (h, sin repetir lo que coincide entre áreas): 12,0 h en 7 evento(s)")
    assert a == b
    assert Pagina._k("Variación del stock entre el 01-12-26 y el 22-12-26, último día") == Pagina._k("Variación del stock entre el 01-11-26 y el 18-11-26, último día")
    assert Pagina._k("MIBC (mm/min)") == Pagina._k("MIBC (g/ton)")
    assert Pagina._k("Gráfico 3") == "Gráfico 3"


if os.environ.get("QT_QPA_PLATFORM"):
    test_clave_graficos()
    print("claves OK")
