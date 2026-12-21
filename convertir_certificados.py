# -*- coding: utf-8 -*-
"""
convertir_certificados.py — LaCardio · Ciclo Económico Interno
================================================================
Convierte certificados/formatos de radicación de las EPS (PDF, CSV, XLS,
XLSX) a un ARCHIVO PLANO acumulativo en formato TXT, delimitado por pipe.
Cada línea INICIA con un pipe:

    |numero_factura|id_radicacion|fecha_radicacion

(ejemplo:  |11369708|A005522587|2026/07/09 )
con la fecha SIEMPRE normalizada a AAAA/MM/DD.

Reglas de extracción heredadas de la app de validación v5 (10 convenios),
OMITIENDO todo lo relativo a la relación de envío de Servinte: aquí no se
cruza contra nada, solo se extrae factura + radicado + fecha del certificado.

Convenios soportados (detección automática por CONTENIDO, no por nombre):
  PDF : Nueva EPS (FMED) · Allianz · AZV/Activa (actas) · Mutual Ser ·
        Sanitas (iQ) · Suramericana (pre-radicados)
  XLSX: Famisanar (Historial de Facturas) · Capital Salud (Facturas Radicadas)
  XLS : Compensar (tablaEnvios1)
  CSV : Colmédica (reporte ';')

Uso (pensado para ser invocado desde Power Automate Desktop):

    python convertir_certificados.py ^
        --entrada  "C:\\Radicacion\\Entrantes" ^
        --salida   "C:\\Radicacion\\radicacion_plano.txt" ^
        --procesados "C:\\Radicacion\\Procesados" ^
        --log      "C:\\Radicacion\\log_conversion.csv" ^
        [--fecha AAAA/MM/DD]

--fecha: fecha de radicación de RESPALDO para convenios cuyo formato no
trae fecha (SURA, y Nueva EPS/Allianz si el PDF no la imprime). Si no se
pasa, se usa la fecha de modificación del archivo y se marca en el log.

Los archivos procesados se ARCHIVAN clasificados en subcarpetas:
    <procesados>\\<Entidad>\\<Año>\\<Mes>\\
El año y el mes salen de la fecha de radicación del primer registro del
archivo (o de la fecha de respaldo si el formato no trae fecha). El archivo
plano y el log siguen siendo ÚNICOS y acumulativos (no se separan).

Códigos de salida (para bifurcar en PAD):
  0 = procesó al menos un registro nuevo
  1 = corrió bien pero no había nada nuevo que agregar
  2 = error fatal (carpeta inexistente, TXT bloqueado, etc.)

Al final imprime en stdout UNA línea JSON con el resumen (para capturarla
como salida en PAD con "Run DOS command" → %CommandOutput%).
"""

import argparse
import csv
import io
import json
import os
import re
import shutil
import sys
import unicodedata
from datetime import datetime, date

import pdfplumber
import openpyxl
import xlrd

# ===========================================================================
# UTILIDADES
# ===========================================================================

def _normalizar(s):
    """minúsculas, sin tildes, sin espacios — para comparar encabezados."""
    s = unicodedata.normalize("NFD", str(s))
    s = "".join(c for c in s if unicodedata.category(c) != "Mn")
    return re.sub(r"\s+", "", s.lower())


def normalizar_fecha(valor, formato_us=False):
    """Devuelve la fecha como 'AAAA/MM/DD' o None si no se puede interpretar.

    Acepta:
      - datetime / date (celdas Excel con data_only=True)
      - 'dd/mm/aaaa' o 'dd-mm-aaaa'  (formato colombiano — por defecto)
      - 'm/d/aaaa'                    (formato US — AZV; formato_us=True)
      - 'aaaa-mm-dd' / 'aaaa/mm/dd'  (ISO)
      - 'dd/mm/aaaa hh:mm...'        (se descarta la hora)
    """
    if valor is None:
        return None
    if isinstance(valor, datetime):
        return valor.strftime("%Y/%m/%d")
    if isinstance(valor, date):
        return valor.strftime("%Y/%m/%d")

    s = str(valor).strip()
    if not s:
        return None
    s = s.replace("T", " ").split()[0]  # descartar hora ('... hh:mm:ss' o ISO con 'T')
    s = s.replace("-", "/")

    m = re.fullmatch(r"(\d{4})/(\d{1,2})/(\d{1,2})", s)      # ISO aaaa/mm/dd
    if m:
        a, mm, dd = m.groups()
        return f"{a}/{int(mm):02d}/{int(dd):02d}"

    m = re.fullmatch(r"(\d{1,2})/(\d{1,2})/(\d{4})", s)       # dd/mm o m/d
    if m:
        p1, p2, a = (int(m.group(1)), int(m.group(2)), m.group(3))
        if formato_us:
            mes, dia = p1, p2
        else:
            dia, mes = p1, p2
        # Autocorrección si el orden asumido es imposible (mes > 12)
        if mes > 12 and dia <= 12:
            dia, mes = mes, dia
        if not (1 <= mes <= 12 and 1 <= dia <= 31):
            return None
        return f"{a}/{mes:02d}/{dia:02d}"
    return None


def corregir_fecha_futura(fecha_str):
    """Una fecha de radicación NUNCA puede ser futura. Si lo es, se asume
    inversión día/mes (formatos US no detectados) y se intenta el intercambio;
    si tampoco resulta plausible, devuelve (None, aviso) para usar respaldo.
    Devuelve (fecha_corregida | fecha_original | None, aviso | '')."""
    if not fecha_str:
        return fecha_str, ""
    try:
        f = datetime.strptime(fecha_str, "%Y/%m/%d").date()
    except ValueError:
        return None, "fecha ilegible"
    hoy = date.today()
    if f <= hoy:
        return fecha_str, ""
    a, m, d = fecha_str.split("/")
    if int(m) <= 12 and int(d) <= 12 and m != d:
        try:
            g = date(int(a), int(d), int(m))
            if g <= hoy:
                return g.strftime("%Y/%m/%d"), f"fecha futura {fecha_str} corregida a {g.strftime('%Y/%m/%d')} (inversión día/mes)"
        except ValueError:
            pass
    return None, f"fecha futura {fecha_str} descartada"


def _texto_pdf(file_bytes):
    texto = ""
    with pdfplumber.open(io.BytesIO(file_bytes)) as pdf:
        for page in pdf.pages:
            texto += (page.extract_text() or "") + "\n"
    return texto


# ===========================================================================
# EXTRACTORES — cada uno devuelve una lista de dicts:
#   {"factura": str, "radicado": str, "fecha": 'AAAA/MM/DD' | None}
# Los convenios que traen estado solo emiten los estados efectivamente
# radicados (misma regla de la app v5). Se omite todo lo de valores/totales
# porque el archivo plano no los necesita.
# ===========================================================================

def extraer_nueva_eps(fb):
    """NUEVA EPS (PDF 'Certificado de Radicación', FMED).
    Fecha del encabezado 'Fecha radicación: M/D/AAAA hh:mm:ss AM/PM'
    en FORMATO US (mes/día) -> se convierte a AAAA/MM/DD.
    Filas de factura: 'FMED#### 8díg ...' (radicado = número FMED).
    Corta en 'FACTURAS NO RADICADAS' / '- SOPORTES'."""
    regs, stop = [], False
    fecha_doc = None
    with pdfplumber.open(io.BytesIO(fb)) as pdf:
        for page in pdf.pages:
            t = page.extract_text() or ""
            if fecha_doc is None:
                # La etiqueta puede venir con o sin tilde; la hora se descarta.
                mf = re.search(
                    r"Fecha\s+radicaci[oó]n\s*:?\s*(\d{1,2}/\d{1,2}/\d{4})",
                    t, re.IGNORECASE)
                if not mf:
                    mf = re.search(
                        r"FECHA\s+(?:DE\s+)?RADICA\w*\s*:?\s*(\d{1,2}[/-]\d{1,2}[/-]\d{4})",
                        t, re.IGNORECASE)
                if mf:
                    # Formato US (M/D/AAAA), igual que en el portal Nueva EPS.
                    fecha_doc = normalizar_fecha(mf.group(1), formato_us=True)
            for linea in t.split("\n"):
                if "FACTURAS NO RADICADAS" in linea or "- SOPORTES" in linea:
                    stop = True
                m = re.match(r"^(FMED\d+)\s+(\d{8})\b", linea)
                if not m:
                    # variante: la factura puede ir antes del FMED
                    m2 = re.match(r"^(\d{8})\s+(FMED\d+)\b", linea)
                    if m2 and not stop:
                        regs.append({"factura": m2.group(1), "radicado": m2.group(2),
                                     "fecha": fecha_doc})
                    continue
                if not stop:
                    regs.append({"factura": m.group(2), "radicado": m.group(1),
                                 "fecha": fecha_doc})
    for r in regs:
        r["fecha"] = r["fecha"] or fecha_doc
    return regs

def extraer_allianz(fb):
    """ALLIANZ (PDF individual, uno por factura; texto puede venir SIN
    espacios). Radicado = No. del certificado; Factura = 'Factura No. 8díg'.
    Fecha: 'Fecha de radicación: dd/mm/aaaa' o primera dd/mm/aaaa del texto."""
    t = _texto_pdf(fb)
    m_cert = re.search(r"Certificado\s*de\s*radicaci[oó]n\s*de\s*factura\s*No\.?\s*(\d+)", t, re.IGNORECASE)
    m_fact = re.search(r"Factura\s*No\.?\s*(\d{8})", t, re.IGNORECASE)
    mf = re.search(r"Fecha\s*(?:de)?\s*radicaci[oó]n\s*:?\s*(\d{1,2}[/-]\d{1,2}[/-]\d{4})", t, re.IGNORECASE)
    if not mf:
        mf = re.search(r"(\d{1,2}/\d{1,2}/\d{4})", t)
    fecha = normalizar_fecha(mf.group(1)) if mf else None
    if not m_fact:
        return []
    return [{"factura": m_fact.group(1),
             "radicado": m_cert.group(1) if m_cert else "",
             "fecha": fecha}]


def extraer_azv(fb):
    """AZV / ACTIVA (PDF 'Acta de Radicación'; puede haber varias actas —
    se procesan archivo por archivo). El número de acta puede venir partido
    en dos líneas: se reconstruye. Fila:
      '8díg SI|NO n ADJ SI|NO M/D/AAAA $valor'  → fecha en FORMATO US.
    Radicado = número de acta (compartido por todas las facturas del acta)."""
    t = _texto_pdf(fb)
    acta = None
    lineas = t.split("\n")
    for i, linea in enumerate(lineas):
        m_acta = re.search(r"Acta\s*de\s*Radicaci[oó]n\s*:?\s*(\d+)", linea, re.IGNORECASE)
        if m_acta:
            acta = m_acta.group(1)
            # El número puede venir partido: la línea siguiente trae SOLO
            # el fragmento restante (1-3 dígitos). Nunca absorber una fila
            # de factura (8 dígitos + más contenido).
            if i + 1 < len(lineas):
                frag = lineas[i + 1].strip()
                if re.fullmatch(r"\d{1,3}", frag):
                    acta += frag
            break
    regs = []
    for linea in t.split("\n"):
        m = re.match(r"^\s*(\d{8})\s+(?:SI|NO)\s+\d+\s+\S+\s+(?:SI|NO)\s+"
                     r"(\d{1,2}/\d{1,2}/\d{4})\s+\$?\s*[\d,]+(?:\.\d{2})?\s*$", linea)
        if m:
            regs.append({"factura": m.group(1), "radicado": acta or "",
                         "fecha": normalizar_fecha(m.group(2), formato_us=True)})
    return regs


def extraer_mutual_ser(fb):
    """MUTUAL SER (PDF 'Formato de recibo de facturas'). Fila:
      'ITEM 8díg VALOR dd/mm/aaaa dd/mm/aaaa RECIBO'
    La 2ª fecha es la FECHA DE RADICACIÓN RIPS. Radicado = Nº de recibo."""
    regs = []
    with pdfplumber.open(io.BytesIO(fb)) as pdf:
        for page in pdf.pages:
            for linea in (page.extract_text() or "").split("\n"):
                m = re.match(r"^\s*\d{1,4}\s+(\d{8})\s+\d+\s+"
                             r"\d{2}/\d{2}/\d{4}\s+(\d{2}/\d{2}/\d{4})\s+(\d+)\s*$", linea)
                if m:
                    regs.append({"factura": m.group(1), "radicado": m.group(3),
                                 "fecha": normalizar_fecha(m.group(2))})
    return regs


def extraer_sanitas_excel(fb):
    """SANITAS en Excel (.xlsx hoja 'Reporte'). Columnas: Consecutivo /
    Número de Factura / Valor Factura / Fecha de Cargue / Radicado IQ / NUR /
    Fecha Radicación / IdUniqueBH / Radicado EPS / ... / Estado / ...
    Radicado = 'Radicado EPS' (si falta, 'Radicado IQ'); Factura = 'Número de
    Factura'; Fecha = 'Fecha Radicación'. Solo estados Radicada / Procesada."""
    def _txt(v):
        if isinstance(v, float) and v.is_integer():
            return str(int(v))
        return "" if v is None else str(v).strip()

    regs = []
    wb = openpyxl.load_workbook(io.BytesIO(fb), read_only=True, data_only=True)
    try:
        for ws in wb.worksheets:
            cols, header_row = None, None
            for i, row in enumerate(ws.iter_rows(min_row=1, max_row=10, values_only=True), start=1):
                cells = [_normalizar(c) if c is not None else "" for c in row]
                cand = _buscar_columnas(cells, {
                    "fact":    lambda c: "numerodefactura" in c,
                    "rad_eps": lambda c: "radicadoeps" in c,
                    "rad_iq":  lambda c: "radicadoiq" in c,
                    "est":     lambda c: c == "estado",
                    "fec":     lambda c: "fecharadicacion" in c,
                })
                if cand["fact"] is not None and (cand["rad_eps"] is not None or cand["rad_iq"] is not None):
                    cols, header_row = cand, i
                    break
            if header_row is None:
                continue
            for row in ws.iter_rows(min_row=header_row + 1, values_only=True):
                fact = re.sub(r"\D", "", _txt(row[cols["fact"]])) if cols["fact"] < len(row) else ""
                if not re.fullmatch(r"\d{8}", fact):
                    continue
                est = row[cols["est"]] if cols["est"] is not None and cols["est"] < len(row) else None
                if est and str(est).strip().upper() not in ("RADICADA", "PROCESADA"):
                    continue
                rad = ""
                if cols["rad_eps"] is not None and cols["rad_eps"] < len(row):
                    rad = _txt(row[cols["rad_eps"]])
                if not rad and cols["rad_iq"] is not None and cols["rad_iq"] < len(row):
                    rad = _txt(row[cols["rad_iq"]])
                fec = row[cols["fec"]] if cols["fec"] is not None and cols["fec"] < len(row) else None
                regs.append({"factura": fact, "radicado": rad, "fecha": normalizar_fecha(fec)})
            if regs:
                break
    finally:
        wb.close()
    return regs


def extraer_sanitas(fb):
    """SANITAS / iQ (PDF 'Certificación de Recepción'). Fila principal:
      'n 8díg valor dd/mm/aaaa IQVxxx NURxxx dd/mm/aaaa [RAD_EPS] ... ESTADO dd/mm/aaaa'
    La fecha tras el NUR es la FECHA DE RADICACIÓN. Radicado = RADICADO EPS;
    si falta, se reconstruye el IQ con el sufijo de la línea de continuación.
    Solo estados 'RADICADA' y 'PROCESADA'."""
    lineas = _texto_pdf(fb).split("\n")
    fila = re.compile(
        r"^\s*\d{1,4}\s+(\d{8})\s+\d+\s+\d{2}/\d{2}/\d{4}\s+"
        r"(IQV\d+)\s+NUR\d+\s+(\d{2}/\d{2}/\d{4})\s+"
        r"(?:(\d{6,12})\s+)?"
        r".*?\s([A-Za-zÁÉÍÓÚáéíóúñÑ]+)\s+\d{2}/\d{2}/\d{4}\s*$")
    continuacion = re.compile(r"^\s*\d{2}:\d{2}:\d{2}\s+(\d+)\s+\d+\s+\d{2}:\d{2}:\d{2}")
    regs, pendiente = [], None
    for linea in lineas:
        m = fila.match(linea)
        if m:
            fact, iq_frag, f_rad, rad_eps, estado = m.groups()
            if estado.strip().upper() not in ("RADICADA", "PROCESADA"):
                pendiente = None
                continue
            regs.append({"factura": fact, "radicado": rad_eps or iq_frag,
                         "fecha": normalizar_fecha(f_rad)})
            pendiente = regs[-1] if not rad_eps else None
            continue
        if pendiente:
            mc = continuacion.match(linea)
            if mc:
                pendiente["radicado"] += mc.group(1)   # IQV... + sufijo
            pendiente = None
    return regs


def extraer_sura(fb):
    """SURAMERICANA (PDF 'Cuentas pre-radicados'). Línea:
      'NIT__8díg.pdf_000026380875_Factura'
    Radicado = número tras 'factura.pdf_' SIN ceros a la izquierda.
    El formato NO trae fecha → se marca None (usa el respaldo)."""
    t = _texto_pdf(fb)
    regs = []
    for m in re.finditer(r"__(\d{8})\.pdf_0*(\d+)_", t, re.IGNORECASE):
        regs.append({"factura": m.group(1), "radicado": m.group(2), "fecha": None})
    return regs


def extraer_coosalud(fb):
    """COOSALUD (PDF 'ACTA RADICACION', generado por Nexus 360). La fecha de
    radicación sale del número de acta del encabezado
    'RAD-<n>_AAAAMMDD_HHMMSS' y es compartida por todas las facturas del acta
    (la 'Fecha Factura' de cada fila viene en 0000-00-00). Fila del listado:
      'IdCuenta NumeroFactura 0000-00-00 00:00:00 $ ... $ ... $ valor'
    Radicado = 'Id Cuenta' (1ª columna); Factura = 'Numero Factura' (2ª)."""
    t = _texto_pdf(fb)
    fecha_rad = None
    m = re.search(r"RAD-\d+_(\d{4})(\d{2})(\d{2})_\d{6}", t)
    if m:
        fecha_rad = f"{m.group(1)}/{m.group(2)}/{m.group(3)}"
    regs = []
    for linea in t.split("\n"):
        toks = linea.split()
        if (len(toks) >= 3 and toks[0].isdigit()
                and re.fullmatch(r"\d{6,12}", toks[1])
                and re.fullmatch(r"\d{4}-\d{2}-\d{2}", toks[2])):
            regs.append({"factura": toks[1], "radicado": toks[0], "fecha": fecha_rad})
    return regs


def extraer_uptc(fb):
    """UPTC (PDF de la plataforma SGA-EPS, 'REGISTRO ARCHIVOS RIPS'). La tabla
    'Relacion de archivos por factura' tiene como ÚLTIMAS tres columnas
    'id  NUMERO_FACTURA  FECHA_FACTURA'. Radicado = 'id'; Factura =
    'NUMERO_FACTURA'.
    El formato NO expone una fecha de radicación legible (FECHA_FACTURA es solo
    el período AAAA-MM de la factura, no la radicación), así que —igual que
    SURA— la fecha se deja en None y se usa la de respaldo (fecha del correo)."""
    t = _texto_pdf(fb)
    regs = []
    for linea in t.split("\n"):
        toks = linea.split()
        if (len(toks) >= 4 and toks[0].isdigit()
                and re.fullmatch(r"\d{4}-\d{2}(?:-\d{2})?", toks[-1])
                and re.fullmatch(r"\d{6,12}", toks[-2]) and toks[-3].isdigit()):
            regs.append({"factura": toks[-2], "radicado": toks[-3], "fecha": None})
    return regs



def extraer_activa_digital(fb):
    """COLSANITAS / AXA COLPATRIA (y otras aseguradoras vía Activa IT):
    PDF 'Acta Radicación Digital'. Bloques por factura:
        Factura: 8díg / N° Único de Radicación: alfanum /
        Estado cargue: Aceptado: Radicada [y asociada a facturación
        electrónica] exitosamente
    Solo se emiten facturas ACEPTADAS-RADICADAS (cubre ambas variantes del
    texto). Fecha = 'Fecha radicación:' del encabezado del acta."""
    t = _texto_pdf(fb)
    mf = re.search(r"Fecha\s+radicaci[oó]n\s*:\s*(\d{1,2}/\d{1,2}/\d{4})", t, re.IGNORECASE)
    fecha = normalizar_fecha(mf.group(1)) if mf else None
    regs = []
    for bloque in re.split(r"Factura\s*:\s*", t)[1:]:
        m_fact = re.match(r"(\d{8})", bloque)
        if not m_fact:
            continue
        m_rad = re.search(r"nico\s+de\s+Radicaci[oó]n\s*:\s*([A-Za-z0-9]+)", bloque)
        m_est = re.search(r"Estado\s+cargue\s*:\s*(.*?)(?:RIPS\s*:|CUV\s*:|Soportes|\Z)",
                          bloque, re.IGNORECASE | re.DOTALL)
        estado = re.sub(r"\s+", " ", m_est.group(1)).strip().lower() if m_est else ""
        if "aceptado" not in estado or "radicada" not in estado:
            continue
        regs.append({"factura": m_fact.group(1),
                     "radicado": m_rad.group(1) if m_rad else "",
                     "fecha": fecha})
    return regs


def extraer_emssanar(fb):
    """EMSSANAR (PDF 'Comprobante Radicacion de la Factura', ripslink).
    Un comprobante por factura. Fila del detalle:
        aaaa-mm-dd hh:mm NUMERO_UNICO(20+ díg) NIT factura(8 díg)
    Radicado = Número único de radicación; fecha = Fecha del Registro."""
    t = _texto_pdf(fb)
    regs = []
    for m in re.finditer(r"(\d{4}-\d{2}-\d{2})\s+\d{1,2}:\d{2}\s+(\d{20,})\s+\d{9}\s+(\d{8})\b", t):
        regs.append({"factura": m.group(3), "radicado": m.group(2),
                     "fecha": normalizar_fecha(m.group(1))})
    if not regs:  # respaldo por si la fila cambia de forma
        m_t = re.search(r"Comprobante\s+Radicacion\s+de\s+la\s+Factura\s+N[°o]?\s*(\d{8})",
                        t, re.IGNORECASE)
        m_u = re.search(r"\b(\d{20,})\b", t)
        m_f = re.search(r"\b(\d{4}-\d{2}-\d{2})\b", t)
        if m_t:
            regs.append({"factura": m_t.group(1),
                         "radicado": m_u.group(1) if m_u else "",
                         "fecha": normalizar_fecha(m_f.group(1)) if m_f else None})
    return regs


def extraer_fomag(fb):
    """FOMAG (.xlsx reporte). Columnas con guion bajo: numero_factura /
    fecha_radicacion / id_radicado_factura. Los estados del reporte son de
    AUDITORÍA (no de radicación), así que no filtran: si la fila trae
    id_radicado y fecha_radicacion, la factura quedó radicada."""
    regs = []
    wb = openpyxl.load_workbook(io.BytesIO(fb), read_only=True, data_only=True)
    try:
        for ws in wb.worksheets:
            cols, header_row = None, None
            for i, row in enumerate(ws.iter_rows(min_row=1, max_row=10, values_only=True), start=1):
                cells = [_normalizar(c) if c is not None else "" for c in row]
                cand = _buscar_columnas(cells, {
                    "fact": lambda c: c == "numero_factura",
                    "rad":  lambda c: c == "id_radicado_factura",
                    "fec":  lambda c: c == "fecha_radicacion",
                })
                if cand["fact"] is not None and cand["rad"] is not None:
                    cols, header_row = cand, i
                    break
            if header_row is None:
                continue
            for row in ws.iter_rows(min_row=header_row + 1, values_only=True):
                fact = row[cols["fact"]] if cols["fact"] < len(row) else None
                if fact is None:
                    continue
                fact = re.sub(r"\D", "", str(fact))
                if not re.fullmatch(r"\d{8}", fact):
                    continue
                rad = row[cols["rad"]] if cols["rad"] < len(row) else None
                if isinstance(rad, float) and rad.is_integer():
                    rad = int(rad)
                fec = row[cols["fec"]] if cols["fec"] is not None and cols["fec"] < len(row) else None
                regs.append({"factura": fact,
                             "radicado": str(rad) if rad not in (None, "") else "",
                             "fecha": normalizar_fecha(fec)})
            if regs:
                break
    finally:
        wb.close()
    return regs


def _buscar_columnas(cells_norm, mapa):
    """Dado un dict {clave: funcion_match(celda_normalizada)} devuelve
    {clave: indice|None} para una fila de encabezados normalizada."""
    out = {k: None for k in mapa}
    for j, c in enumerate(cells_norm):
        for k, fn in mapa.items():
            if out[k] is None and fn(c):
                out[k] = j
    return out


def extraer_famisanar(fb):
    """FAMISANAR (.xlsx 'Historial de Facturas'). Columnas: Identificador /
    Fecha de Creación / NIT / Factura / Número Radicado / Estado / CUFE / CUV.
    Solo estado PROCESADA. Fecha = 'Fecha de Creación' (fecha en que la EPS
    registró la radicación)."""
    regs = []
    wb = openpyxl.load_workbook(io.BytesIO(fb), read_only=True, data_only=True)
    try:
        for ws in wb.worksheets:
            cols, header_row = None, None
            for i, row in enumerate(ws.iter_rows(min_row=1, max_row=10, values_only=True), start=1):
                cells = [_normalizar(c) if c is not None else "" for c in row]
                cand = _buscar_columnas(cells, {
                    "fact": lambda c: c == "factura",
                    "rad":  lambda c: "radicado" in c,
                    "est":  lambda c: c == "estado",
                    "fec":  lambda c: "fecha" in c,
                })
                if cand["fact"] is not None and cand["rad"] is not None:
                    cols, header_row = cand, i
                    break
            if header_row is None:
                continue
            for row in ws.iter_rows(min_row=header_row + 1, values_only=True):
                fact = row[cols["fact"]] if cols["fact"] < len(row) else None
                if fact is None:
                    continue
                fact = re.sub(r"\D", "", str(fact))
                if not re.fullmatch(r"\d{8}", fact):
                    continue
                est = row[cols["est"]] if cols["est"] is not None and cols["est"] < len(row) else None
                if est and str(est).strip().upper() != "PROCESADA":
                    continue
                rad = row[cols["rad"]] if cols["rad"] < len(row) else None
                fec = row[cols["fec"]] if cols["fec"] is not None and cols["fec"] < len(row) else None
                regs.append({"factura": fact,
                             "radicado": str(rad) if rad is not None else "",
                             "fecha": normalizar_fecha(fec)})
            if regs:
                break
    finally:
        wb.close()
    return regs


def extraer_ecopetrol(fb):
    """ECOPETROL (.xlsx 'ListadoFacturasSinDocs'). Columnas: Id VIM /
    Número factura / Nombre prestador / relacion de envio. Radicado = 'Id VIM';
    Factura = 'Número factura'. El archivo NO trae fecha ni estado, así que
    —igual que SURA/UPTC— la fecha se deja en None y se usa la de respaldo."""
    def _txt(v):
        if isinstance(v, float) and v.is_integer():
            return str(int(v))
        return "" if v is None else str(v).strip()

    regs = []
    wb = openpyxl.load_workbook(io.BytesIO(fb), read_only=True, data_only=True)
    try:
        for ws in wb.worksheets:
            cols, header_row = None, None
            for i, row in enumerate(ws.iter_rows(min_row=1, max_row=10, values_only=True), start=1):
                cells = [_normalizar(c) if c is not None else "" for c in row]
                cand = _buscar_columnas(cells, {
                    "rad":  lambda c: c == "idvim",
                    "fact": lambda c: "numerofactura" in c or c == "factura",
                })
                if cand["rad"] is not None and cand["fact"] is not None:
                    cols, header_row = cand, i
                    break
            if header_row is None:
                continue
            for row in ws.iter_rows(min_row=header_row + 1, values_only=True):
                fact = _txt(row[cols["fact"]]) if cols["fact"] < len(row) else ""
                fact = re.sub(r"\D", "", fact)
                if not re.fullmatch(r"\d{8}", fact):
                    continue
                rad = _txt(row[cols["rad"]]) if cols["rad"] < len(row) else ""
                regs.append({"factura": fact, "radicado": rad, "fecha": None})
            if regs:
                break
    finally:
        wb.close()
    return regs


def extraer_compensar(fb):
    """COMPENSAR (.xls, hoja tablaEnvios1). Columnas: ... Número / Estado /
    No. de Radicado / Fecha y hora de radicación. Solo 'FACTURA RADICADA'."""
    regs = []
    wb = xlrd.open_workbook(file_contents=fb)
    for ws in wb.sheets():
        cols, header_row = None, None
        for i in range(min(10, ws.nrows)):
            cells = [_normalizar(ws.cell_value(i, j)) for j in range(ws.ncols)]
            cand = _buscar_columnas(cells, {
                "fact": lambda c: c == "numero",
                "est":  lambda c: c == "estado",
                "rad":  lambda c: "radicado" in c and "fecha" not in c,
                "fec":  lambda c: "fecha" in c and "radica" in c,
            })
            if cand["fact"] is not None and cand["rad"] is not None:
                cols, header_row = cand, i
                break
        if header_row is None:
            continue
        for i in range(header_row + 1, ws.nrows):
            fact = ws.cell_value(i, cols["fact"])
            if fact in ("", None):
                continue
            fact = re.sub(r"\D", "", str(int(fact)) if isinstance(fact, float) else str(fact))
            if not re.fullmatch(r"\d{8}", fact):
                continue
            est = ws.cell_value(i, cols["est"]) if cols["est"] is not None else None
            if est and str(est).strip().upper() != "FACTURA RADICADA":
                continue
            rad = ws.cell_value(i, cols["rad"])
            fec = ws.cell_value(i, cols["fec"]) if cols["fec"] is not None else None
            if isinstance(fec, float):   # fecha serial de Excel (BIFF)
                try:
                    fec = xlrd.xldate_as_datetime(fec, wb.datemode)
                except Exception:
                    fec = None
            regs.append({"factura": fact,
                         "radicado": str(int(rad)) if isinstance(rad, float) else (str(rad) if rad else ""),
                         "fecha": normalizar_fecha(fec)})
        if regs:
            break
    return regs


def extraer_capital(fb):
    """CAPITAL SALUD (.xlsx 'Facturas Radicadas'). Columnas: ID / ... /
    Número de factura / ... / Fecha de radicación / ... / Estado.
    Radicado = ID. Solo estado 'RADICADO'."""
    regs = []
    wb = openpyxl.load_workbook(io.BytesIO(fb), read_only=True, data_only=True)
    try:
        for ws in wb.worksheets:
            cols, header_row = None, None
            for i, row in enumerate(ws.iter_rows(min_row=1, max_row=10, values_only=True), start=1):
                cells = [_normalizar(c) if c is not None else "" for c in row]
                cand = _buscar_columnas(cells, {
                    "rad":  lambda c: c == "id",
                    "fact": lambda c: "numerodefactura" in c,
                    "est":  lambda c: c == "estado",
                    "fec":  lambda c: "fechaderadicacion" in c,
                })
                if cand["fact"] is not None and cand["rad"] is not None:
                    cols, header_row = cand, i
                    break
            if header_row is None:
                continue
            for row in ws.iter_rows(min_row=header_row + 1, values_only=True):
                fact = row[cols["fact"]] if cols["fact"] < len(row) else None
                if fact is None:
                    continue
                fact = re.sub(r"\D", "", str(fact))
                if not re.fullmatch(r"\d{8}", fact):
                    continue
                est = row[cols["est"]] if cols["est"] is not None and cols["est"] < len(row) else None
                if est and str(est).strip().upper() != "RADICADO":
                    continue
                rad = row[cols["rad"]] if cols["rad"] < len(row) else None
                fec = row[cols["fec"]] if cols["fec"] is not None and cols["fec"] < len(row) else None
                regs.append({"factura": fact,
                             "radicado": str(rad) if rad is not None else "",
                             "fecha": normalizar_fecha(fec)})
            if regs:
                break
    finally:
        wb.close()
    return regs


def extraer_colmedica(fb):
    """COLMÉDICA (CSV ';'). Columnas por nombre: 'Numero Factura' /
    'Numero del radicado' (COL...) / 'Estado del radicado' ('Cargado') /
    fecha (columna que contenga 'fecha' y 'radicad'; si no, cualquier 'fecha')."""
    texto = None
    for enc in ("utf-8-sig", "latin-1"):
        try:
            texto = fb.decode(enc)
            break
        except UnicodeDecodeError:
            continue
    if texto is None:
        return []
    primera = texto.splitlines()[0] if texto.splitlines() else ""
    delim = ";" if primera.count(";") >= primera.count(",") else ","
    rows = list(csv.reader(io.StringIO(texto), delimiter=delim))

    cols, header_idx = None, None
    for i, row in enumerate(rows[:10]):
        norm = [_normalizar(c) for c in row]
        cand = _buscar_columnas(norm, {
            "fact": lambda c: c == "numerofactura",
            "rad":  lambda c: "numerodelradicado" in c,
            "est":  lambda c: "estadodelradicado" in c,
            "fec":  lambda c: "fecha" in c and "radicad" in c,
            "fec2": lambda c: "fecha" in c,
        })
        if cand["fact"] is not None and cand["rad"] is not None:
            cols, header_idx = cand, i
            break
    if header_idx is None:
        return []
    col_fec = cols["fec"] if cols["fec"] is not None else cols["fec2"]

    regs = []
    for row in rows[header_idx + 1:]:
        if len(row) <= cols["fact"]:
            continue
        fact = re.sub(r"\D", "", row[cols["fact"]])
        if not re.fullmatch(r"\d{8}", fact):
            continue
        est = row[cols["est"]].strip().upper() if cols["est"] is not None and len(row) > cols["est"] else None
        if est and est != "CARGADO":
            continue
        rad = row[cols["rad"]].strip() if len(row) > cols["rad"] else ""
        fec = row[col_fec].strip() if col_fec is not None and len(row) > col_fec else None
        regs.append({"factura": fact, "radicado": rad, "fecha": normalizar_fecha(fec)})
    return regs


def extraer_coomeva(fb):
    """COOMEVA (.xlsx hoja 'Reporte'). Columnas: Consecutivo / Número
    Reclamación / Estado / Fecha Estado / Nro Radicado IQ / Fecha Recepción /
    Nit IPS / ... Solo estado 'Radicada'. Radicado = 'Nro Radicado IQ';
    Factura = 'Número Reclamación'; Fecha = 'Fecha Recepción'."""
    def _txt(v):
        if isinstance(v, float) and v.is_integer():
            return str(int(v))
        return "" if v is None else str(v).strip()

    regs = []
    wb = openpyxl.load_workbook(io.BytesIO(fb), read_only=True, data_only=True)
    try:
        for ws in wb.worksheets:
            cols, header_row = None, None
            for i, row in enumerate(ws.iter_rows(min_row=1, max_row=10, values_only=True), start=1):
                cells = [_normalizar(c) if c is not None else "" for c in row]
                cand = _buscar_columnas(cells, {
                    "rad":  lambda c: "nroradicadoiq" in c,
                    "fact": lambda c: "numeroreclamacion" in c,
                    "est":  lambda c: c == "estado",
                    "fec":  lambda c: "fecharecepcion" in c,
                })
                if cand["rad"] is not None and cand["fact"] is not None:
                    cols, header_row = cand, i
                    break
            if header_row is None:
                continue
            for row in ws.iter_rows(min_row=header_row + 1, values_only=True):
                fact = re.sub(r"\D", "", _txt(row[cols["fact"]])) if cols["fact"] < len(row) else ""
                if not re.fullmatch(r"\d{8}", fact):
                    continue
                est = row[cols["est"]] if cols["est"] is not None and cols["est"] < len(row) else None
                if est and str(est).strip().upper() != "RADICADA":
                    continue
                rad = _txt(row[cols["rad"]]) if cols["rad"] < len(row) else ""
                fec = row[cols["fec"]] if cols["fec"] is not None and cols["fec"] < len(row) else None
                regs.append({"factura": fact, "radicado": rad, "fecha": normalizar_fecha(fec)})
            if regs:
                break
    finally:
        wb.close()
    return regs


def extraer_sanitas_excel(fb):
    """SANITAS (.xlsx hoja 'Reporte'). Columnas: Número de Factura /
    Radicado IQ / NUR / Fecha Radicación / Radicado EPS / Estado / DocumentType.
    Radicado = 'Radicado EPS' si viene, si no 'Radicado IQ'.
    Fecha = 'Fecha Radicación'. Solo estados 'Radicada' y 'Procesada'."""
    def _txt(v):
        if isinstance(v, float) and v.is_integer():
            return str(int(v))
        return "" if v is None else str(v).strip()

    regs = []
    wb = openpyxl.load_workbook(io.BytesIO(fb), read_only=True, data_only=True)
    try:
        for ws in wb.worksheets:
            cols, header_row = None, None
            for i, row in enumerate(ws.iter_rows(min_row=1, max_row=10, values_only=True), start=1):
                cells = [_normalizar(c) if c is not None else "" for c in row]
                cand = _buscar_columnas(cells, {
                    "fact":    lambda c: "numerodefactura" in c,
                    "rad_iq":  lambda c: c == "radicadoiq",
                    "rad_eps": lambda c: c == "radicadoeps",
                    "est":     lambda c: c == "estado",
                    "fec":     lambda c: "fecharadicacion" in c,
                })
                if cand["fact"] is not None and cand["rad_iq"] is not None:
                    cols, header_row = cand, i
                    break
            if header_row is None:
                continue
            for row in ws.iter_rows(min_row=header_row + 1, values_only=True):
                fact = re.sub(r"\D", "", _txt(row[cols["fact"]])) if cols["fact"] < len(row) else ""
                if not re.fullmatch(r"\d{8}", fact):
                    continue
                est = row[cols["est"]] if cols["est"] is not None and cols["est"] < len(row) else None
                if est and str(est).strip().upper() not in ("RADICADA", "PROCESADA"):
                    continue
                rad_eps = _txt(row[cols["rad_eps"]]) if cols["rad_eps"] is not None and cols["rad_eps"] < len(row) else ""
                rad_iq = _txt(row[cols["rad_iq"]]) if cols["rad_iq"] < len(row) else ""
                rad = rad_eps or rad_iq
                fec = row[cols["fec"]] if cols["fec"] is not None and cols["fec"] < len(row) else None
                regs.append({"factura": fact, "radicado": rad, "fecha": normalizar_fecha(fec)})
            if regs:
                break
    finally:
        wb.close()
    return regs


def extraer_aliansalud(fb):
    """ALIANSALUD (CSV ';', export 'Resultado de la radicación'). Se cruzan solo
    los estados 'En Proceso' y 'Cargado' del campo 'Estado del radicado'.
    Radicado = 'Numero del radicado' (COL...); Factura = 'Numero Factura'.
    El formato NO trae fecha de radicación (solo 'Fecha Factura', que es la de
    la factura), así que la fecha se deja en None y se usa la de respaldo.
    Se distingue de Colmédica por columnas propias (ANEXOS TIPIFICADOS / Valor
    Bonos UDP), presentes en Aliansalud y ausentes en Colmédica."""
    texto = None
    for enc in ("utf-8-sig", "latin-1"):
        try:
            texto = fb.decode(enc)
            break
        except UnicodeDecodeError:
            continue
    if texto is None:
        return []
    primera = texto.splitlines()[0] if texto.splitlines() else ""
    delim = ";" if primera.count(";") >= primera.count(",") else ","
    rows = list(csv.reader(io.StringIO(texto), delimiter=delim))

    cols, header_idx = None, None
    for i, row in enumerate(rows[:10]):
        norm = [_normalizar(c) for c in row]
        cand = _buscar_columnas(norm, {
            "fact": lambda c: c == "numerofactura",
            "rad":  lambda c: "numerodelradicado" in c,
            "est":  lambda c: "estadodelradicado" in c,
        })
        if cand["fact"] is not None and cand["rad"] is not None:
            cols, header_idx = cand, i
            break
    if header_idx is None:
        return []

    validos = {"EN PROCESO", "CARGADO"}
    regs = []
    for row in rows[header_idx + 1:]:
        if len(row) <= cols["fact"]:
            continue
        fact = re.sub(r"\D", "", row[cols["fact"]])
        if not re.fullmatch(r"\d{8}", fact):
            continue
        est = " ".join(row[cols["est"]].split()).upper() \
            if cols["est"] is not None and len(row) > cols["est"] else ""
        if est and est not in validos:
            continue
        rad = row[cols["rad"]].strip() if len(row) > cols["rad"] else ""
        regs.append({"factura": fact, "radicado": rad, "fecha": None})
    return regs


# ===========================================================================
# DETECCIÓN AUTOMÁTICA DE CONVENIO (idéntica a la app v5: por contenido)
# ===========================================================================

def _detectar_pdf(fb):
    try:
        with pdfplumber.open(io.BytesIO(fb)) as pdf:
            t = _normalizar(pdf.pages[0].extract_text() or "")
    except Exception:
        t = ""
    if "coosalud" in t:
        return "coosalud_pdf"
    if "numdocumentoidobligado" in t or "registroarchivosrips" in t:
        return "uptc_pdf"
    if "mutualser" in t or "formatoderecibodefacturas" in t:
        return "mutual_ser_pdf"
    if "actaderadicacion" in t:
        return "azv_pdf"
    if "actaradicaciondigital" in t:
        if "colsanitas" in t:
            return "colsanitas_pdf"
        if "axacolpatria" in t:
            return "axa_pdf"
        return "activa_digital_pdf"
    if "comprobanteradicaciondelafactura" in t:
        return "emssanar_pdf"
    if "facturaelectronicadeventa" in t or ("cufe:" in t and "totalapagar" in t):
        return "factura_venta"
    if "cuentaspre-radicados" in t or "cuentaspreradicados" in t:
        return "sura_pdf"
    if ("sanitas" in t and "colsanitas" not in t) or "certificacionderecepcion" in t:
        return "sanitas_pdf"
    if "allianz" in t or "certificadoderadicaciondefactura" in t:
        return "allianz_pdf"
    if "fmed" in t or "nuevaeps" in t:
        return "nueva_eps_pdf"
    return "desconocido"


def _detectar_xlsx(fb):
    try:
        wb = openpyxl.load_workbook(io.BytesIO(fb), read_only=True, data_only=True)
    except Exception:
        return "desconocido"
    try:
        for ws in wb.worksheets:
            for row in ws.iter_rows(min_row=1, max_row=10, values_only=True):
                cells = {_normalizar(c) for c in row if c is not None}
                if any("numerodefactura" in c for c in cells) and \
                   any("totalfacturado" in c for c in cells):
                    return "capital_excel"
                if any("nroradicadoiq" in c for c in cells):
                    return "coomeva_excel"
                if any("radicadoeps" in c for c in cells) or \
                   (any("radicadoiq" in c for c in cells) and any("nur" == c for c in cells)):
                    return "sanitas_excel"
                if any(c == "radicadoiq" for c in cells) and \
                   any("numerodefactura" in c for c in cells):
                    return "sanitas_excel"
                if any(c == "idvim" for c in cells) and \
                   any("factura" in c for c in cells):
                    return "ecopetrol_excel"
                if "id_radicado_factura" in cells:
                    return "fomag_excel"
                if "factura" in cells and any(c == "numeroradicado" for c in cells) \
                   and any(c == "cufe" for c in cells):
                    return "famisanar_excel"
    finally:
        wb.close()
    return "desconocido"


def _detectar_texto(fb):
    texto = None
    for enc in ("utf-8-sig", "latin-1"):
        try:
            texto = fb.decode(enc)
            break
        except UnicodeDecodeError:
            continue
    if texto is None:
        return "desconocido"
    cabecera = _normalizar("\n".join(texto.splitlines()[:5]))
    if "numerodelradicado" in cabecera and \
       ("anexostipificados" in cabecera or "valorbonosudp" in cabecera):
        return "aliansalud_csv"
    if "numerodelradicado" in cabecera and "numerofactura" in cabecera:
        return "colmedica_csv"
    return "desconocido"


def detectar_tipo(filename, fb):
    # Planillas manuales de analistas: el nombre empieza por "AF" (no son
    # certificados de radicación; se archivan aparte sin extraer datos).
    base = os.path.basename(filename or "").lstrip()
    if re.match(r"(?i)^af", base):
        return "planilla_af"
    # Planillas manuales de los analistas: el nombre empieza por "AF".
    # No son certificados de radicación -> se archivan aparte, sin extraer.
    base = os.path.basename(filename or "").strip().lower()
    if base.startswith("af"):
        return "af_manual"
    if fb[:4] == b"%PDF":
        return _detectar_pdf(fb)
    if fb[:4] == b"PK\x03\x04":
        return _detectar_xlsx(fb)
    if fb[:4] == b"\xd0\xcf\x11\xe0":
        return "compensar_excel"
    nombre = (filename or "").lower()
    if nombre.endswith((".csv", ".txt")):
        return _detectar_texto(fb)
    if nombre.endswith((".xlsx", ".xlsm")):
        return "famisanar_excel"
    if nombre.endswith(".xls"):
        return "compensar_excel"
    return "desconocido"


EXTRACTORES = {
    "nueva_eps_pdf": extraer_nueva_eps,
    "colsanitas_pdf": extraer_activa_digital,
    "axa_pdf": extraer_activa_digital,
    "activa_digital_pdf": extraer_activa_digital,
    "emssanar_pdf": extraer_emssanar,
    "fomag_excel": extraer_fomag,
    "factura_venta": lambda fb: [],
    "sanitas_excel": extraer_sanitas_excel,
    "planilla_af": lambda fb: [],
    "sanitas_excel": extraer_sanitas_excel,
    "af_manual": lambda fb: [],
    "allianz_pdf": extraer_allianz,
    "azv_pdf": extraer_azv,
    "mutual_ser_pdf": extraer_mutual_ser,
    "sanitas_pdf": extraer_sanitas,
    "sura_pdf": extraer_sura,
    "famisanar_excel": extraer_famisanar,
    "compensar_excel": extraer_compensar,
    "capital_excel": extraer_capital,
    "colmedica_csv": extraer_colmedica,
    "coosalud_pdf": extraer_coosalud,
    "uptc_pdf": extraer_uptc,
    "ecopetrol_excel": extraer_ecopetrol,
    "coomeva_excel": extraer_coomeva,
    "aliansalud_csv": extraer_aliansalud,
}

ETIQUETAS = {
    "nueva_eps_pdf": "Nueva EPS", "colsanitas_pdf": "Colsanitas",
    "axa_pdf": "AXA Colpatria", "activa_digital_pdf": "Activa Digital",
    "emssanar_pdf": "Emssanar", "fomag_excel": "FOMAG",
    "factura_venta": "Facturas FV",
    "sanitas_excel": "Sanitas", "planilla_af": "AF",
    "sanitas_excel": "Sanitas",
    "af_manual": "AF", "allianz_pdf": "Allianz", "azv_pdf": "AZV/Activa",
    "mutual_ser_pdf": "Mutual Ser", "sanitas_pdf": "Sanitas", "sura_pdf": "SURA",
    "famisanar_excel": "Famisanar", "compensar_excel": "Compensar",
    "capital_excel": "Capital Salud", "colmedica_csv": "Colmédica",
    "coosalud_pdf": "Coosalud", "uptc_pdf": "UPTC",
    "ecopetrol_excel": "Ecopetrol",
    "coomeva_excel": "Coomeva", "aliansalud_csv": "Aliansalud",
}

EXTENSIONES = (".pdf", ".csv", ".xls", ".xlsx", ".xlsm")


# ===========================================================================
# ARCHIVO PLANO ACUMULATIVO
# ===========================================================================

def cargar_existentes(ruta_txt):
    """Claves factura|radicado ya presentes en el plano (para no duplicar)."""
    claves = set()
    if os.path.exists(ruta_txt):
        with open(ruta_txt, encoding="utf-8") as f:
            for linea in f:
                linea = linea.rstrip("\n").rstrip("\r")
                # Tolerar planos históricos SIN el pipe inicial
                if linea.startswith("|"):
                    linea = linea[1:]
                partes = linea.split("|")
                if len(partes) >= 2 and partes[0].isdigit():
                    claves.add(f"{partes[0]}|{partes[1]}")
    return claves


def _sanear_carpeta(nombre):
    """Quita caracteres no válidos para nombres de carpeta en Windows
    (< > : " / \\ | ? *) y los reemplaza por un guion. Ej: 'AZV/Activa'
    -> 'AZV-Activa'."""
    limpio = re.sub(r'[<>:"/\\|?*]', "-", str(nombre))
    return limpio.strip().rstrip(".") or "SinNombre"


def _anio_mes_dia(fecha_str):
    """De una fecha 'AAAA/MM/DD' devuelve la tupla ('AAAA', 'MM', 'DD').
    Si no se puede interpretar, devuelve (None, None, None)."""
    m = re.match(r"(\d{4})/(\d{2})/(\d{2})", fecha_str or "")
    if m:
        return m.group(1), m.group(2), m.group(3)
    return None, None, None


def main():
    ap = argparse.ArgumentParser(description="Certificados EPS → archivo plano factura|radicado|fecha")
    ap.add_argument("--entrada", required=True, help="Carpeta con los soportes a convertir")
    ap.add_argument("--salida", required=True, help="Archivo plano TXT acumulativo")
    ap.add_argument("--procesados", default=None, help="Carpeta a donde mover los archivos ya convertidos")
    ap.add_argument("--log", default=None, help="CSV de trazabilidad por archivo")
    ap.add_argument("--fecha", default=None, help="Fecha de radicación de respaldo AAAA/MM/DD")
    args = ap.parse_args()

    if not os.path.isdir(args.entrada):
        print(json.dumps({"estado": "ERROR", "mensaje": f"No existe la carpeta {args.entrada}"}))
        sys.exit(2)

    fecha_respaldo_cli = normalizar_fecha(args.fecha) if args.fecha else None
    if args.fecha and not fecha_respaldo_cli:
        print(json.dumps({"estado": "ERROR", "mensaje": f"--fecha inválida: {args.fecha}"}))
        sys.exit(2)

    # Crear las carpetas del plano y del log si no existen (autosuficiencia)
    for ruta_padre in {os.path.dirname(os.path.abspath(args.salida)),
                       os.path.dirname(os.path.abspath(args.log)) if args.log else None}:
        if ruta_padre:
            os.makedirs(ruta_padre, exist_ok=True)

    existentes = cargar_existentes(args.salida)
    nuevos, log_rows = [], []
    # Archivos propios del proceso que NUNCA deben ingerirse como certificados
    # (importante cuando el plano/log viven en la misma carpeta de entrada):
    propios = {os.path.abspath(args.salida).lower()}
    if args.log:
        propios.add(os.path.abspath(args.log).lower())
    archivos = sorted(
        f for f in os.listdir(args.entrada)
        if f.lower().endswith(EXTENSIONES)
        and os.path.isfile(os.path.join(args.entrada, f))
        and os.path.abspath(os.path.join(args.entrada, f)).lower() not in propios
    )

    for nombre in archivos:
        ruta = os.path.join(args.entrada, nombre)
        estado_arch, convenio, n_regs, n_nuevos, aviso = "OK", "desconocido", 0, 0, ""
        regs, fecha_mtime = [], None
        try:
            fecha_mtime = datetime.fromtimestamp(os.path.getmtime(ruta)).strftime("%Y/%m/%d")
            with open(ruta, "rb") as f:
                fb = f.read()
            convenio = detectar_tipo(nombre, fb)
            if convenio == "desconocido":
                estado_arch, aviso = "NO_RECONOCIDO", "Formato no coincide con ningún convenio"
            elif convenio == "factura_venta":
                estado_arch = "SOPORTE"
                aviso = "Factura electrónica de venta (soporte, no certificado): solo se archiva"
            elif convenio == "planilla_af":
                estado_arch = "SOPORTE"
                aviso = "Planilla manual AF (no es certificado de radicación): solo se archiva"
            elif convenio == "af_manual":
                estado_arch = "SOPORTE"
                aviso = "Planilla manual del analista (nombre inicia por AF): solo se archiva"
            else:
                regs = EXTRACTORES[convenio](fb)
                n_regs = len(regs)
                if n_regs == 0:
                    estado_arch, aviso = "SIN_REGISTROS", "Se detectó el convenio pero no se extrajo ninguna fila"
                for r in regs:
                    if r["fecha"]:
                        r["fecha"], aviso_f = corregir_fecha_futura(r["fecha"])
                        if aviso_f and aviso_f not in aviso:
                            aviso = (aviso + "; " if aviso else "") + aviso_f
                    if not r["fecha"]:
                        r["fecha"] = fecha_respaldo_cli or fecha_mtime
                        aviso = (aviso + "; " if aviso else "") + \
                                ("fecha de respaldo (--fecha)" if fecha_respaldo_cli
                                 else "fecha de respaldo (fecha del archivo)")
                    if not r["radicado"]:
                        continue  # sin ID de radicación no sirve para el cargue
                    clave = f"{r['factura']}|{r['radicado']}"
                    if clave in existentes:
                        continue
                    existentes.add(clave)
                    nuevos.append(f"|{r['factura']}|{r['radicado']}|{r['fecha']}")
                    n_nuevos += 1
        except Exception as e:
            estado_arch, aviso = "ERROR", str(e)

        log_rows.append([datetime.now().strftime("%Y/%m/%d %H:%M:%S"), nombre,
                         ETIQUETAS.get(convenio, convenio), estado_arch,
                         n_regs, n_nuevos, aviso])

        # Mover el archivo procesado, clasificándolo en:
        #     <procesados>\<Entidad>\<Año>\<Mes>\
        # El año/mes salen de la fecha de radicación del PRIMER registro; si el
        # archivo se reconoció pero no dio registros (SIN_REGISTROS) se usa la
        # fecha de respaldo. Los NO_RECONOCIDOS van a la carpeta 'OTROS' (para
        # revisión manual). Los ERROR quedan en entrada para reintentar en la
        # siguiente corrida (p. ej. archivos aún sincronizándose).
        if args.procesados and estado_arch in ("OK", "SIN_REGISTROS", "NO_RECONOCIDO", "SOPORTE"):
            if estado_arch == "NO_RECONOCIDO":
                etiqueta = "OTROS"
                fecha_clasif = fecha_respaldo_cli or fecha_mtime
            else:
                etiqueta = _sanear_carpeta(ETIQUETAS.get(convenio, convenio))
                fecha_clasif = regs[0]["fecha"] if regs else (fecha_respaldo_cli or fecha_mtime)
            anio, mes, dia = _anio_mes_dia(fecha_clasif)
            if anio and mes:
                carpeta_destino = os.path.join(args.procesados, etiqueta, anio, mes, dia)
            else:
                carpeta_destino = os.path.join(args.procesados, etiqueta, "SinFecha")
            os.makedirs(carpeta_destino, exist_ok=True)
            destino = os.path.join(carpeta_destino, nombre)
            base, ext = os.path.splitext(nombre)
            k = 1
            while os.path.exists(destino):
                destino = os.path.join(carpeta_destino, f"{base}_{k}{ext}")
                k += 1
            shutil.move(ruta, destino)

    # Append atómico al plano (solo si hay líneas nuevas)
    if nuevos:
        try:
            with open(args.salida, "a", encoding="utf-8", newline="") as f:
                f.write("\n".join(nuevos) + "\n")
        except PermissionError:
            print(json.dumps({"estado": "ERROR",
                              "mensaje": f"{args.salida} está bloqueado (¿abierto en Excel/Notepad?)"}))
            sys.exit(2)

    if args.log:
        nuevo_log = not os.path.exists(args.log)
        with open(args.log, "a", encoding="utf-8-sig", newline="") as f:
            w = csv.writer(f, delimiter=";")
            if nuevo_log:
                w.writerow(["fecha_proceso", "archivo", "convenio", "estado",
                            "registros_extraidos", "registros_nuevos", "aviso"])
            w.writerows(log_rows)

    resumen = {
        "estado": "OK" if nuevos else "SIN_NOVEDAD",
        "archivos_procesados": len(archivos),
        "registros_nuevos": len(nuevos),
        "no_reconocidos": sum(1 for r in log_rows if r[3] == "NO_RECONOCIDO"),
        "errores": sum(1 for r in log_rows if r[3] == "ERROR"),
        "plano": os.path.abspath(args.salida),
    }
    print(json.dumps(resumen, ensure_ascii=False))
    sys.exit(0 if nuevos else 1)


if __name__ == "__main__":
    main()
