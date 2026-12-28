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
        print(mes, "turnos con rec_bm:", n, "rec_s_bm:", round(K["rec_s_bm"], 1))
    print("OK")


main()
