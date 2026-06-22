#!/usr/bin/env python3
"""
Script para ordenar y limpiar el archivo de credenciales.
Lee 'CREDENCIALES RECEPCIONADOS (1).xlsx' y genera 'CREDENCIALES_ORDENADO.xlsx'
con cada tabla separada en su propia hoja, datos normalizados y una hoja resumen.
"""
import re
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from collections import Counter

ORIGEN = "CREDENCIALES RECEPCIONADOS (1).xlsx"
DESTINO = "CREDENCIALES_ORDENADO.xlsx"

# ---------- Helpers de normalización ----------
CIUDADES = {
    "SCZ": "SANTA CRUZ", "SANTA CRUZ": "SANTA CRUZ",
    "CBBA": "COCHABAMBA", "COCHABAMBA": "COCHABAMBA",
    "LP": "LA PAZ", "LA PAZ": "LA PAZ",
    "TRJ": "TARIJA", "TARIJA": "TARIJA",
    "ORU": "ORURO", "ORURO": "ORURO",
    "SUC": "SUCRE", "SUCRE": "SUCRE",
}

def limpiar(v):
    if v is None:
        return ""
    if isinstance(v, str):
        return re.sub(r"\s+", " ", v).strip()
    return v

def norm_ciudad(v):
    c = limpiar(v).upper()
    return CIUDADES.get(c, c)

def norm_estado(v):
    e = limpiar(v).upper()
    return e

def titulo(v):
    """Convierte nombres a Mayúscula Inicial conservando acentos."""
    v = limpiar(v)
    if not v:
        return ""
    return v.title()

def extraer_bex(v):
    """Extrae código BEX-XXXX de un texto."""
    v = limpiar(v)
    m = re.search(r"BEX[-\s]?(\d+)", v.upper())
    return f"BEX-{m.group(1)}" if m else ""

# ---------- Estilos ----------
AZUL = "1F4E78"
AZUL_CLARO = "DDEBF7"
GRIS = "F2F2F2"
VERDE = "C6EFCE"
AMBAR = "FFEB9C"
ROJO = "FFC7CE"

thin = Side(style="thin", color="BFBFBF")
BORDE = Border(left=thin, right=thin, top=thin, bottom=thin)

def estilo_header(ws, ncols, fila=1):
    for c in range(1, ncols + 1):
        cell = ws.cell(row=fila, column=c)
        cell.font = Font(bold=True, color="FFFFFF", size=11)
        cell.fill = PatternFill("solid", fgColor=AZUL)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = BORDE

def aplicar_zebra_y_borde(ws, nrows, ncols, fila_inicio=2):
    for r in range(fila_inicio, nrows + 1):
        for c in range(1, ncols + 1):
            cell = ws.cell(row=r, column=c)
            cell.border = BORDE
            cell.alignment = Alignment(vertical="center", horizontal=cell.alignment.horizontal or "left")
            if r % 2 == 0:
                cell.fill = PatternFill("solid", fgColor=GRIS)

def autoancho(ws, anchos):
    for i, w in enumerate(anchos, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w

# ====================================================================
wb_src = openpyxl.load_workbook(ORIGEN, data_only=True)
wb = openpyxl.Workbook()
wb.remove(wb.active)

incidencias = []  # (Hoja, Fila/Item, Descripción)

# ====================================================================
# HOJA 1: CREDENCIALES ASIGNADAS
# ====================================================================
src = wb_src["CREDENCIALES"]
rows = list(src.iter_rows(values_only=True))[1:]
personas = []
for idx, r in enumerate(rows, start=2):
    if not any(c is not None for c in r):
        continue
    nombre = limpiar(r[2])
    if not nombre:
        continue
    ciudad = norm_ciudad(r[0])
    supervisor = limpiar(r[1])
    estado = norm_estado(r[3])
    cred_ant = limpiar(r[4])
    if "SIN CRED" in cred_ant.upper() or cred_ant.upper() == "SIN ASIGNAR":
        cred_ant = ""
    cred_nueva = extraer_bex(r[6])
    qr_raw = limpiar(r[7]).upper()
    sistema = limpiar(r[8])
    obs = limpiar(r[5])

    # En sistema
    cred_sistema = extraer_bex(sistema)
    activada = "SÍ" if cred_sistema else "NO"

    # QR
    if qr_raw == "SI":
        en_qr = "SÍ"
    elif qr_raw == "":
        en_qr = "NO"
    else:
        en_qr = "REVISAR"
        if qr_raw not in ("CREDENCIAL VACIO",):
            obs = (obs + " | " if obs else "") + f"QR: {limpiar(r[7])}"

    # Credencial vigente (preferir la nueva si existe)
    cred_vigente = cred_nueva or cred_ant

    # Validaciones / incidencias
    if estado not in ("ACTIVO", "INACTIVO", "SUPERVISOR"):
        incidencias.append(("Credenciales Asignadas", nombre, f"Estado no estándar: '{estado}'"))
    if estado == "ACTIVO" and not cred_vigente:
        incidencias.append(("Credenciales Asignadas", nombre, "Persona ACTIVA sin credencial asignada"))

    personas.append({
        "ciudad": ciudad, "supervisor": supervisor, "nombre": nombre,
        "estado": estado, "cred_vigente": cred_vigente, "cred_anterior": cred_ant,
        "cred_nueva": cred_nueva, "activada": activada, "cred_sistema": cred_sistema,
        "en_qr": en_qr, "obs": obs,
    })

# Orden: Ciudad -> Supervisor -> Nombre
personas.sort(key=lambda x: (x["ciudad"], x["supervisor"], x["nombre"]))

ws = wb.create_sheet("Credenciales Asignadas")
headers = ["N°", "Ciudad", "Supervisor", "Nombres y Apellidos", "Estado",
           "Credencial Vigente", "Credencial Anterior", "Credencial Nueva",
           "Activada en Sistema", "En File QR", "Observación"]
ws.append(headers)
for i, p in enumerate(personas, start=1):
    ws.append([i, p["ciudad"], p["supervisor"], p["nombre"], p["estado"],
               p["cred_vigente"], p["cred_anterior"], p["cred_nueva"],
               p["activada"], p["en_qr"], p["obs"]])
estilo_header(ws, len(headers))
aplicar_zebra_y_borde(ws, ws.max_row, len(headers))
# Resaltar estado
for r in range(2, ws.max_row + 1):
    est = ws.cell(row=r, column=5)
    if est.value == "ACTIVO":
        est.fill = PatternFill("solid", fgColor=VERDE)
    elif est.value == "INACTIVO":
        est.fill = PatternFill("solid", fgColor=ROJO)
    elif est.value == "SUPERVISOR":
        est.fill = PatternFill("solid", fgColor=AMBAR)
    # credencial vigente vacía -> ambar
    cv = ws.cell(row=r, column=6)
    if not cv.value:
        cv.fill = PatternFill("solid", fgColor=AMBAR)
    qr = ws.cell(row=r, column=10)
    if qr.value == "REVISAR":
        qr.fill = PatternFill("solid", fgColor=AMBAR)
autoancho(ws, [5, 13, 32, 36, 11, 16, 16, 15, 16, 11, 40])
ws.freeze_panes = "A2"
ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{ws.max_row}"

# ====================================================================
# HOJA 2: CREDENCIALES ENTREGADAS
# ====================================================================
src = wb_src["CREDENCIALES ENTREGADOS"]
rows = list(src.iter_rows(values_only=True))[1:]
entregas = []
for r in rows:
    if not r[4]:
        continue
    entregas.append({
        "regional": norm_ciudad(r[1]),
        "supervisor": limpiar(r[2]),
        "afiliador": limpiar(r[3]),
        "credencial": extraer_bex(r[4]) or limpiar(r[4]),
        "fecha": r[5],
        "qr": "SÍ" if limpiar(r[6]).upper() == "SI" else limpiar(r[6]),
    })
entregas.sort(key=lambda x: (x["regional"], x["fecha"] or 0, x["credencial"]))

ws = wb.create_sheet("Credenciales Entregadas")
headers = ["N°", "Regional", "Supervisor", "Afiliador", "Credencial", "Fecha de Entrega", "QR Separado"]
ws.append(headers)
for i, e in enumerate(entregas, start=1):
    fecha = e["fecha"]
    fecha_str = fecha.strftime("%d/%m/%Y") if hasattr(fecha, "strftime") else (fecha or "")
    ws.append([i, e["regional"], e["supervisor"], e["afiliador"], e["credencial"], fecha_str, e["qr"]])
    if e["afiliador"].upper() == "POR ASIGNAR":
        incidencias.append(("Credenciales Entregadas", e["credencial"], "Afiliador POR ASIGNAR (pendiente)"))
estilo_header(ws, len(headers))
aplicar_zebra_y_borde(ws, ws.max_row, len(headers))
for r in range(2, ws.max_row + 1):
    af = ws.cell(row=r, column=4)
    if str(af.value).upper() == "POR ASIGNAR":
        af.fill = PatternFill("solid", fgColor=AMBAR)
autoancho(ws, [5, 14, 28, 24, 14, 16, 13])
ws.freeze_panes = "A2"
ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{ws.max_row}"

# ====================================================================
# HOJAS 3 y 4: INVENTARIO (separar nuevo y antiguo)
# ====================================================================
src = wb_src["INVENTARIO"]
rows = list(src.iter_rows(values_only=True))

# Inventario NUEVO: cols 3-6 (N°, credencial, código, Estado)
ws = wb.create_sheet("Inventario Nuevo")
headers = ["N°", "Tipo Credencial", "Código", "Estado"]
ws.append(headers)
n = 0
for r in rows[1:]:
    if r[5]:  # código BEX
        n += 1
        ws.append([n, limpiar(r[4]), extraer_bex(r[5]) or limpiar(r[5]), limpiar(r[6]).title()])
estilo_header(ws, len(headers))
aplicar_zebra_y_borde(ws, ws.max_row, len(headers))
autoancho(ws, [6, 18, 14, 16])
ws.freeze_panes = "A2"
ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{ws.max_row}"
total_inv_nuevo = n

# Inventario ANTIGUO: cols 10-13
ws = wb.create_sheet("Inventario Antiguo")
headers = ["N°", "Tipo Credencial", "Código", "Estado", "Asignado a"]
ws.append(headers)
n = 0
for r in rows[1:]:
    if r[12]:  # código BEX antiguo
        n += 1
        estado_raw = limpiar(r[13])
        asignado = ""
        estado_limpio = estado_raw
        if "-" in estado_raw:
            partes = estado_raw.split("-", 1)
            estado_limpio = partes[0].strip().title()
            asignado = partes[1].strip().title()
        else:
            estado_limpio = estado_raw.title()
        ws.append([n, limpiar(r[11]), extraer_bex(r[12]) or limpiar(r[12]), estado_limpio, asignado])
estilo_header(ws, len(headers))
aplicar_zebra_y_borde(ws, ws.max_row, len(headers))
autoancho(ws, [6, 18, 14, 16, 36])
ws.freeze_panes = "A2"
ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{ws.max_row}"
total_inv_antiguo = n

# Material recepcionado (cols 0-2)
ws = wb.create_sheet("Material Recepcionado")
headers = ["Ciudad / Lote", "Material Recepcionado", "Cantidad"]
ws.append(headers)
for r in rows[1:]:
    if r[1] and limpiar(r[1]).upper() != "MATERIAL RECEPCIONADO":
        ws.append([limpiar(r[0]), limpiar(r[1]), r[2]])
estilo_header(ws, len(headers))
aplicar_zebra_y_borde(ws, ws.max_row, len(headers))
autoancho(ws, [16, 28, 12])

# ====================================================================
# HOJA RESUMEN (al inicio)
# ====================================================================
ws = wb.create_sheet("Resumen", 0)
ws.sheet_view.showGridLines = False

def t(cell, text, size=11, bold=False, color="000000", fill=None, align="left"):
    c = ws[cell]
    c.value = text
    c.font = Font(bold=bold, size=size, color=color)
    if fill:
        c.fill = PatternFill("solid", fgColor=fill)
    c.alignment = Alignment(horizontal=align, vertical="center")

t("B2", "GESTIÓN DE CREDENCIALES — RESUMEN", size=16, bold=True, color=AZUL)
t("B3", "Documento ordenado y normalizado automáticamente", size=10, color="808080")

# Estadísticas credenciales asignadas
ciudades = Counter(p["ciudad"] for p in personas)
estados = Counter(p["estado"] for p in personas)
con_cred = sum(1 for p in personas if p["cred_vigente"])
sin_cred = len(personas) - con_cred
activadas = sum(1 for p in personas if p["activada"] == "SÍ")

fila = 5
t(f"B{fila}", "CREDENCIALES ASIGNADAS (PERSONAS)", bold=True, color="FFFFFF", fill=AZUL)
ws.merge_cells(f"B{fila}:C{fila}")
fila += 1
metricas = [
    ("Total de personas", len(personas)),
    ("Activos", estados.get("ACTIVO", 0)),
    ("Inactivos", estados.get("INACTIVO", 0)),
    ("Supervisores (estado especial)", estados.get("SUPERVISOR", 0)),
    ("Con credencial vigente", con_cred),
    ("Sin credencial asignada", sin_cred),
    ("Activadas en sistema", activadas),
]
for k, v in metricas:
    t(f"B{fila}", k)
    t(f"C{fila}", v, bold=True, align="center")
    fila += 1

fila += 1
t(f"B{fila}", "DISTRIBUCIÓN POR CIUDAD", bold=True, color="FFFFFF", fill=AZUL)
ws.merge_cells(f"B{fila}:C{fila}")
fila += 1
for ciudad, cnt in sorted(ciudades.items(), key=lambda x: -x[1]):
    t(f"B{fila}", ciudad)
    t(f"C{fila}", cnt, bold=True, align="center")
    fila += 1

# Columna derecha: otras tablas
fila2 = 5
t(f"E{fila2}", "OTRAS TABLAS", bold=True, color="FFFFFF", fill=AZUL)
ws.merge_cells(f"E{fila2}:F{fila2}")
fila2 += 1
otras = [
    ("Credenciales entregadas", len(entregas)),
    ("Inventario nuevo (unidades)", total_inv_nuevo),
    ("Inventario antiguo (unidades)", total_inv_antiguo),
    ("Incidencias detectadas", len(incidencias)),
]
for k, v in otras:
    t(f"E{fila2}", k)
    t(f"F{fila2}", v, bold=True, align="center")
    fila2 += 1

autoancho(ws, [3, 34, 14, 4, 32, 14])

# ====================================================================
# HOJA INCIDENCIAS
# ====================================================================
ws = wb.create_sheet("Incidencias")
headers = ["N°", "Hoja", "Registro", "Descripción de la incidencia"]
ws.append(headers)
for i, (hoja, reg, desc) in enumerate(incidencias, start=1):
    ws.append([i, hoja, reg, desc])
estilo_header(ws, len(headers))
aplicar_zebra_y_borde(ws, ws.max_row, len(headers))
autoancho(ws, [5, 26, 36, 50])
ws.freeze_panes = "A2"
if ws.max_row > 1:
    ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{ws.max_row}"

# ====================================================================
wb.save(DESTINO)
print(f"Archivo generado: {DESTINO}")
print(f"Hojas: {wb.sheetnames}")
print(f"Personas: {len(personas)} | Entregas: {len(entregas)} | "
      f"Inv nuevo: {total_inv_nuevo} | Inv antiguo: {total_inv_antiguo} | "
      f"Incidencias: {len(incidencias)}")
