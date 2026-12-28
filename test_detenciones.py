"""Pruebas de la clasificación de detenciones: python3 test_detenciones.py"""
import psd_core

clasificar = psd_core.clasificar_detalle

TESTS = [
 ("Detención por falla eléctrica en sistema de control motor M04.", ("Eléctrica", "Sistema de control / programación (PLC)")),
 ("Detención por falla electrica.", ("Eléctrica", "General / sin detalle")),
 ("F/S detencion electrica ,detencion de generador por lluvisna solo se logra dar partida a generador N° 6 3/4 de combustible", ("Ambiental", "Lluvia")),
 ("Detención por tormenta eléctrica", ("Ambiental", "Tormenta eléctrica")),
 ("Detención eléctrica por relámpagos", ("Ambiental", "Tormenta eléctrica")),
 ("Eléctrica, falla en Generador 1 de Sala 4 detiene área flotación y Blower", ("Eléctrica", "Generadores")),
 ("Detención eléctrica, falla de VDF", ("Eléctrica", "VDF / variador de frecuencia")),
 ("Detención eléctrica, cambio de contractor", ("Eléctrica", "Contactor")),
 ("Detención eléctrica por corto circuito en partidor", ("Eléctrica", "Partidores")),
 ("Detención mecanica, se cortan pernos (2) de acople ceramico de aire a M04.", ("Mecánica", "Corte de perno")),
 ("Detención mecanica, Instalación de ultimos Lifters y Linea de alimentación a Mol04", ("Mecánica", "Levantador / revestimiento de molino")),
 ("Detención mecanica, Relleno de aceite reductor CT09", ("Mecánica", "Relleno de aceite / lubricación")),
 ("Detención mecanica, fuga de aceite en reductor", ("Mecánica", "Fuga de aceite")),
 ("Detención mecánica por fuga de bomba 35", ("Mecánica", "Fuga de bomba")),
 ("Detención mecanica, ajuste de sello bomba 20", ("Mecánica", "Ajuste de sello / empaquetadura")),
 ("Detención mecanica, falla bomba N° 43, linea entre cajón y bomba embancada", ("Mecánica", "Falla de bomba (impulsor/succión/embanque)")),
 ("Detención mecanica por reposición de rodamiento junto con  línea de alimentación de aire de motor M-04.", ("Mecánica", "Rodamiento / descanso")),
 ("Detención mecanica, Mol04 en mtto programado y puesta en marcha", ("Detención programada", "Mantención programada")),
 ("Detención mecánica programada cambio de revestimiento", ("Detención programada", "Mantención programada")),
 ("Detención mantención, Preparación para Parada de planta", ("Detención programada", "Parada de planta")),
 ("Detención operacional, toma de muestra metro correa", ("Operacional", "Muestreo / control de correa")),
 ("Detención  opoeracional por muestra correa 9", ("Operacional", "Muestreo / control de correa")),
 ("Cortes muestra correa 9", ("Operacional", "Muestreo / control de correa")),
 ("Operacion, Control peso correa", ("Operacional", "Muestreo / control de correa")),
 ("Detención operacional, Atollo alimentación Mol04", ("Operacional", "Embanque / atollo")),
 ("Detención de Molino por embanque en Tee de alimentación, bolas y carga", ("Operacional", "Embanque / atollo")),
 ("Detención operacional, sin stock de mineral para alimentar molino.", ("Operacional", "Sin alimentación / falta de mineral")),
 ("Detención por Contingencia suministro petróleo", ("Suministro / Logística", "Combustible / petróleo")),
 ("Corte de carga por cambio de correas de transmision agitador 7,  2do banco Rougher, limpieza tunel correa 7.", ("Mecánica", "Correa / polea / transmisión")),
 ("Detención programada, Toma de muestra metro correa", ("Operacional", "Muestreo / control de correa")),
 ("Detención operacional, Chequeo de coraza de Mol04 por lifters salidos", ("Mecánica", "Levantador / revestimiento de molino")),
 ("Detención operacional por caída de compresor de aire", ("Operacional", "Compresor de aire (sin detalle)")),
 ("Detención operacional, compresor con bajo aceite", ("Mecánica", "Relleno de aceite / lubricación")),
 ("Detención operacional, compresor rodamiento", ("Mecánica", "Rodamiento / descanso")),
 ("Detención operacional, compresor falla de motor", ("Eléctrica", "Motor eléctrico")),
 ("Detención operacional, compresor falla de programación", ("Eléctrica", "Sistema de control / programación (PLC)")),
 ("Detención por apagón en planta", ("Eléctrica", "Corte de energía / apagón")),
 ("Detención por corte de energía por lluvia", ("Ambiental", "Lluvia")),
 ("Detención eléctrica por tormenta eléctrica y generador", ("Ambiental", "Tormenta eléctrica")),
 ("Detención operacional, falla de generadores", ("Eléctrica", "Generadores")),
 ("Detención operacional, exceso de carga bajo CT07 lo que detiene la correa, se realiza aseo.", ("Operacional", "Exceso de carga / aseo")),
 ("Detención por falta de combustible", ("Suministro / Logística", "Combustible / petróleo")),
 ("", ("Otros", "Sin detalle")),
 ("algo raro sin palabras conocidas", ("Otros", "Sin clasificar")),
]


fallos = [(x, e, clasificar(x)) for x, e in TESTS if clasificar(x) != e]
for f in fallos:
    print("FALLA:", f)
print(f"{len(TESTS) - len(fallos)}/{len(TESTS)} tests OK")
raise SystemExit(1 if fallos else 0)
