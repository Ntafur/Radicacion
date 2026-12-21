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

Fecha de la relación de envío (--relacion):
  Una factura no puede quedar radicada ANTES de la fecha de su relación de
  envío. Con --relacion (Excel de relaciones de envío exportado de Servinte,
  columnas n_factura y fec_envio) cada línea del corte se valida:
    - fecha del plano >= fecha de envío : sale igual.
    - fecha del plano <  fecha de envío : sale con la fecha de envío.
    - factura que no está en el Excel   : NO sale ni se registra en el
      control; se lista en <cortes>\\pendientes_relacion.txt y saldrá en el
      primer corte en que el Excel ya la incluya.
  Si la factura está en varias relaciones se toma la fecha más reciente.
  El plano consolidado NO se modifica: conserva la fecha del certificado.
  Si el Excel falta, está bloqueado o no trae las columnas, el proceso
  termina con código 2 sin generar corte (nunca corta sin validar).

Líneas malformadas del plano (p. ej. una línea a medio escribir porque la
conversión estaba agregando en ese instante) se ignoran SIN registrarlas:
saldrán completas en el siguiente corte. El proceso es autocorrectivo.

Uso:
    python generar_corte.py ^
        --plano   "...\\planos generados\\plano\\radicacion_plano.txt" ^
        --cortes  "...\\planos generados\\plano\\cortes"

Opcionales: --relacion (ver arriba), --control y --puntero (estos dos por
defecto viven dentro de --cortes). --relacion requiere openpyxl.

Códigos de salida (mismo contrato que el conversor):
  0 = corte generado con registros
  1 = sin novedad (no se generó archivo; puede haber facturas pendientes
      de relación de envío: ver "pendientes_relacion" en el resumen)
  2 = error fatal
"""

import argparse
import json
import os
import re
import sys
from datetime import date, datetime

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


def _fecha_envio(valor):
    """Celda fec_envio -> 'AAAA/MM/DD' o None. Acepta fecha real de Excel o
    texto AAAA/MM/DD o DD/MM/AAAA (con '-' o '/', con o sin hora)."""
    if isinstance(valor, (datetime, date)):
        return valor.strftime("%Y/%m/%d")
    s = str(valor or "").strip().replace("T", " ").split(" ")[0].replace("-", "/")
    for formato in ("%Y/%m/%d", "%d/%m/%Y"):
        try:
            return datetime.strptime(s, formato).strftime("%Y/%m/%d")
        except ValueError:
            pass
    return None


def cargar_relacion(ruta):
    """Lee el Excel de relaciones de envío -> {factura: 'AAAA/MM/DD'}.
    Si una factura está en varias relaciones queda la fecha más reciente.
    Lanza ValueError si ninguna hoja trae las columnas o no hay datos."""
    import openpyxl  # solo se necesita cuando se usa --relacion

    fechas = {}
    wb = openpyxl.load_workbook(ruta, read_only=True, data_only=True)
    try:
        for ws in wb.worksheets:
            filas = ws.iter_rows(values_only=True)
            encabezado = [str(c or "").strip().lower() for c in next(filas, ())]
            if "n_factura" not in encabezado or "fec_envio" not in encabezado:
                continue
            i_fact, i_fec = encabezado.index("n_factura"), encabezado.index("fec_envio")
            for fila in filas:
                if len(fila) <= max(i_fact, i_fec):
                    continue
                factura = re.sub(r"\.0$", "", str(fila[i_fact] or "").strip())
                fecha = _fecha_envio(fila[i_fec])
                if re.fullmatch(r"\d{8}", factura) and fecha:
                    fechas[factura] = max(fecha, fechas.get(factura, ""))
    finally:
        wb.close()
    if not fechas:
        raise ValueError("no se encontraron facturas con las columnas n_factura y fec_envio")
    return fechas


def main():
    ap = argparse.ArgumentParser(description="Plano consolidado → corte delta para cargue en Servinte")
    ap.add_argument("--plano", required=True, help="Plano consolidado acumulativo")
    ap.add_argument("--cortes", required=True, help="Carpeta donde se escriben los cortes")
    ap.add_argument("--control", default=None,
                    help="Archivo de claves ya cortadas (default: <cortes>\\control_cortes.txt)")
    ap.add_argument("--puntero", default=None,
                    help="Archivo con la ruta del último corte (default: <cortes>\\ultimo_corte.txt)")
    ap.add_argument("--relacion", default=None,
                    help="Excel de relaciones de envío: garantiza fecha >= fecha de envío")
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

    relacion = None
    if args.relacion:
        try:
            relacion = cargar_relacion(args.relacion)
        except Exception as e:
            print(json.dumps({"estado": "ERROR",
                              "mensaje": f"No se pudo leer la relación de envío {args.relacion}: {e}"},
                             ensure_ascii=False))
            sys.exit(2)

    ya_cortadas = cargar_claves(control)

    delta, vistas, malformadas = [], set(), 0
    ajustadas, pendientes = 0, []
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
            fecha = m.group(3)
            if relacion is not None:
                fecha_envio = relacion.get(m.group(1))
                if fecha_envio is None:
                    pendientes.append(f"|{clave}|{fecha}")  # sin registrar: se reintenta
                    continue
                if fecha < fecha_envio:
                    fecha = fecha_envio
                    ajustadas += 1
            # Normalizar: el corte siempre sale con el pipe inicial
            delta.append((clave, f"|{clave}|{fecha}"))

    resumen_relacion = {}
    if relacion is not None:
        resumen_relacion = {"fechas_ajustadas": ajustadas,
                            "pendientes_relacion": len(pendientes)}
        # Foto de las pendientes de ESTA corrida (queda vacío si no hay)
        try:
            with open(os.path.join(args.cortes, "pendientes_relacion.txt"), "w",
                      encoding="utf-8", newline="") as f:
                f.write("".join(p + "\n" for p in pendientes))
        except PermissionError:
            pass  # es solo informativo: no debe frenar el corte

    if not delta:
        print(json.dumps({"estado": "SIN_NOVEDAD", "registros_corte": 0,
                          "lineas_malformadas": malformadas, **resumen_relacion},
                         ensure_ascii=False))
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
        **resumen_relacion,
    }, ensure_ascii=False))
    sys.exit(0)


if __name__ == "__main__":
    main()
