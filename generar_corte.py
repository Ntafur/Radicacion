# -*- coding: utf-8 -*-
"""
generar_corte.py — LaCardio · Ciclo Económico Interno
=======================================================
Genera un CORTE de cargue a partir del plano consolidado.

El plano (radicacion_plano.txt) es acumulativo: crece todo el día con las
corridas de conversión. Servinte NO debe recibir el plano completo (volvería
a cargar lo ya cargado), sino solo el DELTA: las líneas que entraron al plano
desde el corte anterior.

Cada ejecución:
  1. Lee el plano consolidado (formato |factura|radicado|fecha AAAA/MM/DD,
     cada línea inicia con pipe; se toleran planos históricos sin él).
  2. Lee el control de cortes (claves factura|radicado ya incluidas en
     cortes anteriores).
  3. Escribe SOLO las líneas nuevas en:
         <cortes>\\corte_AAAA-MM-DD_HHMM.txt
  4. Registra esas claves en el control (no volverán a salir en otro corte).
  5. Actualiza <cortes>\\ultimo_corte.txt con la RUTA COMPLETA del corte
     generado — es el archivo que tu flujo desktop de Servinte debe leer
     para saber qué cargar.

Si no hay líneas nuevas, NO genera archivo ni toca el puntero.

Líneas malformadas del plano (p. ej. una línea a medio escribir porque la
conversión estaba agregando en ese instante) se ignoran SIN registrarlas:
saldrán completas en el siguiente corte. El proceso es autocorrectivo.

Uso:
    python generar_corte.py ^
        --plano   "...\\planos generados\\plano\\radicacion_plano.txt" ^
        --cortes  "...\\planos generados\\plano\\cortes"

Opcionales: --control y --puntero (por defecto viven dentro de --cortes).

Códigos de salida (mismo contrato que el conversor):
  0 = corte generado con registros
  1 = sin novedad (no se generó archivo)
  2 = error fatal
"""

import argparse
import json
import os
import re
import sys
from datetime import datetime

# Línea válida del plano: |factura(8 díg)|radicado(no vacío)|AAAA/MM/DD
# El pipe inicial es opcional para tolerar planos históricos sin él;
# el corte SIEMPRE se escribe con el pipe inicial.
PATRON_LINEA = re.compile(r"^\|?(\d{8})\|([^|\s][^|]*)\|(\d{4}/\d{2}/\d{2})\s*$")


def cargar_claves(ruta):
    claves = set()
    if ruta and os.path.exists(ruta):
        with open(ruta, encoding="utf-8") as f:
            for linea in f:
                linea = linea.strip()
                if linea:
                    claves.add(linea)
    return claves


def main():
    ap = argparse.ArgumentParser(description="Plano consolidado → corte delta para cargue en Servinte")
    ap.add_argument("--plano", required=True, help="Plano consolidado acumulativo")
    ap.add_argument("--cortes", required=True, help="Carpeta donde se escriben los cortes")
    ap.add_argument("--control", default=None,
                    help="Archivo de claves ya cortadas (default: <cortes>\\control_cortes.txt)")
    ap.add_argument("--puntero", default=None,
                    help="Archivo con la ruta del último corte (default: <cortes>\\ultimo_corte.txt)")
    args = ap.parse_args()

    control = args.control or os.path.join(args.cortes, "control_cortes.txt")
    puntero = args.puntero or os.path.join(args.cortes, "ultimo_corte.txt")

    try:
        os.makedirs(args.cortes, exist_ok=True)
    except OSError as e:
        print(json.dumps({"estado": "ERROR", "mensaje": f"No se pudo crear {args.cortes}: {e}"}))
        sys.exit(2)

    if not os.path.exists(args.plano):
        # Aún no ha corrido ninguna conversión: no es un error, solo no hay nada.
        print(json.dumps({"estado": "SIN_NOVEDAD",
                          "mensaje": f"El plano no existe todavía: {args.plano}",
                          "registros_corte": 0}))
        sys.exit(1)

    ya_cortadas = cargar_claves(control)

    delta, vistas, malformadas = [], set(), 0
    with open(args.plano, encoding="utf-8") as f:
        for linea in f:
            linea = linea.rstrip("\n").rstrip("\r")
            if not linea.strip():
                continue
            m = PATRON_LINEA.match(linea)
            if not m:
                malformadas += 1     # quedará para el próximo corte
                continue
            clave = f"{m.group(1)}|{m.group(2)}"
            if clave in ya_cortadas or clave in vistas:
                continue
            vistas.add(clave)
            # Normalizar: el corte siempre sale con el pipe inicial
            delta.append((clave, f"|{m.group(1)}|{m.group(2)}|{m.group(3)}"))

    if not delta:
        print(json.dumps({"estado": "SIN_NOVEDAD", "registros_corte": 0,
                          "lineas_malformadas": malformadas}, ensure_ascii=False))
        sys.exit(1)

    nombre = f"corte_{datetime.now().strftime('%Y-%m-%d_%H%M')}.txt"
    ruta_corte = os.path.join(args.cortes, nombre)
    # Si por alguna razón ya existe (dos corridas el mismo minuto), versionar
    k = 1
    while os.path.exists(ruta_corte):
        ruta_corte = os.path.join(args.cortes, nombre.replace(".txt", f"_{k}.txt"))
        k += 1

    try:
        # Orden importante: 1) corte, 2) control, 3) puntero.
        # Así el puntero solo apunta a cortes completos y contabilizados.
        with open(ruta_corte, "w", encoding="utf-8", newline="") as f:
            f.write("\n".join(l for _, l in delta) + "\n")
        with open(control, "a", encoding="utf-8", newline="") as f:
            f.write("\n".join(c for c, _ in delta) + "\n")
        with open(puntero, "w", encoding="utf-8", newline="") as f:
            f.write(os.path.abspath(ruta_corte))
    except PermissionError as e:
        print(json.dumps({"estado": "ERROR",
                          "mensaje": f"Archivo bloqueado (¿abierto en Excel/Notepad?): {e}"}))
        sys.exit(2)

    print(json.dumps({
        "estado": "OK",
        "registros_corte": len(delta),
        "corte": os.path.abspath(ruta_corte),
        "lineas_malformadas": malformadas,
    }, ensure_ascii=False))
    sys.exit(0)


if __name__ == "__main__":
    main()
