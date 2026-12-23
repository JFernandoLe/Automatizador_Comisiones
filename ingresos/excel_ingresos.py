import shutil
from copy import copy
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.formatting.rule import FormatObject, IconSet, Rule
from openpyxl.styles import Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.table import Table, TableStyleInfo

from ingresos.fuentes import (
    CONCEPTO_ANP,
    CONCEPTO_APOYO,
    CONCEPTO_BONO,
    CONCEPTO_COMISION,
    CONCEPTO_CONVENIO,
    CONCEPTO_PRIMA,
    COLUMNAS_DATOS,
    INI_PRIMER,
    INI_RENOV,
)

HOJA_TABLERO = "Filtro Ingresos vs Ventas"
HOJA_PROMOTOR = "Filtro Promotor Ingresos"
MESES_NOMBRE = (
    "ENERO",
    "FEBRERO",
    "MARZO",
    "ABRIL",
    "MAYO",
    "JUNIO",
    "JULIO",
    "AGOSTO",
    "SEPTIEMBRE",
    "OCTUBRE",
    "NOVIEMBRE",
    "DICIEMBRE",
)

COLUMNAS_MES_H1 = (
    ("D", 1, -1),
    ("E", 2, -1),
    ("F", 3, -1),
    ("H", 1, 0),
    ("I", 2, 0),
    ("J", 3, 0),
    ("N", 4, -1),
    ("O", 5, -1),
    ("P", 6, -1),
    ("R", 4, 0),
    ("S", 5, 0),
    ("T", 6, 0),
    ("X", 7, -1),
    ("Y", 8, -1),
    ("Z", 9, -1),
    ("AB", 7, 0),
    ("AC", 8, 0),
    ("AD", 9, 0),
    ("AH", 10, -1),
    ("AI", 11, -1),
    ("AJ", 12, -1),
    ("AL", 10, 0),
    ("AM", 11, 0),
    ("AN", 12, 0),
)

# Columnas de cada trimestre (+ separador izquierdo). Se ocultan si el corte
# aún no alcanza ese trimestre: ene→solo 1Q; nov→1Q..4Q.
# AG queda fuera del 4Q a propósito: es el separador permanente antes de YTD
# cuando el 4Q está oculto. Con 4Q visible, AQ es el separador entre AP y el YTD.
TRIMESTRES_H1 = (
    (1, ("D", "E", "F", "G", "H", "I", "J", "K", "L")),
    (2, ("M", "N", "O", "P", "Q", "R", "S", "T", "U", "V")),
    (3, ("W", "X", "Y", "Z", "AA", "AB", "AC", "AD", "AE", "AF")),
    (4, ("AH", "AI", "AJ", "AK", "AL", "AM", "AN", "AO", "AP", "AQ")),
)

# Filas separadoras sin concepto en C: no deben llevar fórmulas YTD.
FILAS_SEPARADOR_H1 = (12, 20, 24, 32, 36, 40, 44)

HOJA1_HOJAS = {
    10: (CONCEPTO_ANP, "VIDA", None),
    11: (CONCEPTO_ANP, "GMM", None),
    15: (CONCEPTO_PRIMA, "VIDA", INI_PRIMER),
    16: (CONCEPTO_PRIMA, "VIDA", INI_RENOV),
    18: (CONCEPTO_PRIMA, "GMM", INI_PRIMER),
    19: (CONCEPTO_PRIMA, "GMM", INI_RENOV),
    27: (CONCEPTO_COMISION, "VIDA", INI_PRIMER),
    28: (CONCEPTO_COMISION, "VIDA", INI_RENOV),
    30: (CONCEPTO_COMISION, "GMM", INI_PRIMER),
    31: (CONCEPTO_COMISION, "GMM", INI_RENOV),
    38: (CONCEPTO_APOYO, "VIDA", None),
    39: (CONCEPTO_APOYO, "GMM", None),
    42: (CONCEPTO_CONVENIO, "VIDA", None),
    43: (CONCEPTO_CONVENIO, "GMM", None),
    47: (CONCEPTO_BONO, "VIDA", INI_PRIMER),
    48: (CONCEPTO_BONO, "VIDA", INI_RENOV),
    50: (CONCEPTO_BONO, "GMM", INI_PRIMER),
    51: (CONCEPTO_BONO, "GMM", INI_RENOV),
}

HOJA1_PADRES = {
    9: (10, 11),
    14: (15, 16),
    17: (18, 19),
    13: (14, 17),
    26: (27, 28),
    29: (30, 31),
    25: (26, 29),
    37: (38, 39),
    41: (42, 43),
    46: (47, 48),
    49: (50, 51),
    45: (46, 49),
    34: (38, 42, 46),
    35: (39, 43, 49),
    33: (34, 35),
    22: (26, 34),
    23: (29, 35),
    21: (22, 23),
}

# YTD AR/AS/AT viven en la plantilla (=SUM de totales de trimestre).
# AQ queda libre como separador entre el crecimiento del 4Q y el YTD.
# Solo se actualiza el encabezado; no se reescriben las fórmulas de datos.

# (fila, concepto, ramo, ini, prima_fila)
HOJA2_BLOQUES = (
    {
        "anio_ant2": "E",
        "anio_ant1": "F",
        "ytd_ant1": "M",
        "ytd_act": "N",
        "ratio_ant2": "J",
        "ratio_ant1": "K",
        "ratio_ytd_ant1": "R",
        "ratio_ytd_act": "S",
        "filas": {
            9: (CONCEPTO_COMISION, None, None, 14),
            10: (CONCEPTO_BONO, None, None, 14),
            11: (CONCEPTO_APOYO, None, None, 14),
            14: (CONCEPTO_PRIMA, None, None, None),
            17: (CONCEPTO_COMISION, None, INI_PRIMER, 21),
            18: (CONCEPTO_BONO, None, INI_PRIMER, 21),
            21: (CONCEPTO_PRIMA, None, INI_PRIMER, None),
            24: (CONCEPTO_COMISION, None, INI_RENOV, 28),
            25: (CONCEPTO_BONO, None, INI_RENOV, 28),
            28: (CONCEPTO_PRIMA, None, INI_RENOV, None),
        },
        "padres": {12: (9, 10, 11), 19: (17, 18), 26: (24, 25)},
    },
    {
        "anio_ant2": "V",
        "anio_ant1": "W",
        "ytd_ant1": "AD",
        "ytd_act": "AE",
        "ratio_ant2": "AA",
        "ratio_ant1": "AB",
        "ratio_ytd_ant1": "AI",
        "ratio_ytd_act": "AJ",
        "filas": {
            9: (CONCEPTO_COMISION, "VIDA", None, 14),
            10: (CONCEPTO_BONO, "VIDA", None, 14),
            14: (CONCEPTO_PRIMA, "VIDA", None, None),
            17: (CONCEPTO_COMISION, "VIDA", INI_PRIMER, 21),
            18: (CONCEPTO_BONO, "VIDA", INI_PRIMER, 21),
            21: (CONCEPTO_PRIMA, "VIDA", INI_PRIMER, None),
            24: (CONCEPTO_COMISION, "VIDA", INI_RENOV, 28),
            25: (CONCEPTO_BONO, "VIDA", INI_RENOV, 28),
            28: (CONCEPTO_PRIMA, "VIDA", INI_RENOV, None),
        },
        "padres": {12: (9, 10), 19: (17, 18), 26: (24, 25)},
    },
    {
        "anio_ant2": "AM",
        "anio_ant1": "AN",
        "ytd_ant1": "AU",
        "ytd_act": "AV",
        "ratio_ant2": "AR",
        "ratio_ant1": "AS",
        "ratio_ytd_ant1": "AZ",
        "ratio_ytd_act": "BA",
        "filas": {
            9: (CONCEPTO_COMISION, "GMM", None, 14),
            10: (CONCEPTO_BONO, "GMM", None, 14),
            14: (CONCEPTO_PRIMA, "GMM", None, None),
            17: (CONCEPTO_COMISION, "GMM", INI_PRIMER, 21),
            18: (CONCEPTO_BONO, "GMM", INI_PRIMER, 21),
            21: (CONCEPTO_PRIMA, "GMM", INI_PRIMER, None),
            24: (CONCEPTO_COMISION, "GMM", INI_RENOV, 28),
            25: (CONCEPTO_BONO, "GMM", INI_RENOV, 28),
            28: (CONCEPTO_PRIMA, "GMM", INI_RENOV, None),
        },
        "padres": {12: (9, 10), 19: (17, 18), 26: (24, 25)},
    },
)

PROMOTOR_CELDA = f"'{HOJA_TABLERO}'!$C$3"
FUENTE_GMM_PRIMER = "GMM Primer Año"
FUENTE_GMM_RENOV = "GMM Renovacion"
FORMATO_MONTO = '"$"#,##0.0'
FORMATO_PORCENTAJE = "0%"
FILAS_DATOS_H1 = range(9, 52)
COLUMNAS_MONTO_H1 = (
    "D",
    "E",
    "F",
    "G",
    "H",
    "I",
    "J",
    "K",
    "N",
    "O",
    "P",
    "Q",
    "R",
    "S",
    "T",
    "U",
    "X",
    "Y",
    "Z",
    "AA",
    "AB",
    "AC",
    "AD",
    "AE",
    "AH",
    "AI",
    "AJ",
    "AK",
    "AL",
    "AM",
    "AN",
    "AO",
    "AR",
    "AS",
)
COLUMNAS_CRECIMIENTO_H1 = ("L", "V", "AF", "AP", "AT")
FILAS_DATOS_H2 = (9, 10, 11, 12, 14, 17, 18, 19, 21, 24, 25, 26, 28)
RANGOS_ICONOS_H2 = ((9, 14), (17, 21), (24, 28))
COLUMNAS_MONTO_H2 = (
    "E",
    "F",
    "M",
    "N",
    "V",
    "W",
    "AD",
    "AE",
    "AM",
    "AN",
    "AU",
    "AV",
)
COLUMNAS_CRECIMIENTO_H2 = ("H", "P", "Y", "AG", "AP", "AX")
COLUMNAS_RATIO_H2 = (
    "J",
    "K",
    "R",
    "S",
    "AA",
    "AB",
    "AI",
    "AJ",
    "AR",
    "AS",
    "AZ",
    "BA",
)
CELDAS_VACIAS_H2 = (
    "V11",
    "W11",
    "Y11",
    "AA11",
    "AB11",
    "AD11",
    "AE11",
    "AG11",
    "AI11",
    "AJ11",
    "AM11",
    "AN11",
    "AP11",
    "AR11",
    "AS11",
    "AU11",
    "AV11",
    "AX11",
    "AZ11",
    "BA11",
)


def _formula_suma(anio_expr, mes_expr, concepto, ramo, ini_ren, fuente=None):
    partes = [
        "Datos[Monto]",
        f"Datos[Año],{anio_expr}",
    ]
    if mes_expr:
        partes.append(f"Datos[Mes],{mes_expr}")
    partes.append(f'Datos[Concepto],"{concepto}"')
    if ramo:
        partes.append(f'Datos[Ramo],"{ramo}"')
    if ini_ren:
        partes.append(f'Datos[Ini_Ren],"{ini_ren}"')
    if fuente:
        partes.append(f'Datos[Fuente],"{fuente}"')
    filtros = ",".join(partes)
    filtros_prom = f"{filtros},Datos[Promotoria],{PROMOTOR_CELDA}"
    cuerpo = (
        f'IF({PROMOTOR_CELDA}="TOTAL",SUMIFS({filtros}),SUMIFS({filtros_prom}))'
    )
    return f"=IFERROR({cuerpo}/1000000,0)"


def _formula_bono_primer_promotor(anio_expr, mes_expr, ramo, con_convenio=False):
    """Bono 1er año en Filtro Promotor (Ini_Ren Primer Año).

    FY: BONO 1ER + CONVENIO (sin filtrar Nueva clasif = Bonos).
    YTD: solo BONO 1ER — los convenios son casi todos Vida y si se suman
    aquí el YTD Vida 1er deja de cuadrar (GMM sí cuadra porque no tiene).
    """
    bono = _formula_suma(anio_expr, mes_expr, CONCEPTO_BONO, ramo, INI_PRIMER)
    if not con_convenio:
        return bono
    convenio = _formula_suma(anio_expr, mes_expr, CONCEPTO_CONVENIO, ramo, None)[1:]
    return f"=IFERROR(({bono[1:]})+({convenio}),0)"


def _fuente_prima_promotor(concepto, ramo, ini):
    if concepto != CONCEPTO_PRIMA or ramo != "GMM":
        return None
    if ini == INI_PRIMER:
        return FUENTE_GMM_PRIMER
    if ini == INI_RENOV:
        return FUENTE_GMM_RENOV
    return None


def _anio_param(offset):
    if offset == 0:
        return "Parametros!$B$1"
    if offset == -1:
        return "Parametros!$B$4"
    return "Parametros!$B$5"


def _escribir_parametros(wb, anio, mes_corte, nivel="promotor"):
    if "Parametros" in wb.sheetnames:
        del wb["Parametros"]
    ws = wb.create_sheet("Parametros", 0)
    ws["A1"] = "Año actual"
    ws["B1"] = int(anio)
    ws["A2"] = "Mes corte"
    ws["B2"] = int(mes_corte)
    etiqueta = "Agente" if nivel == "agente" else "Promotor"
    ws["A3"] = f"{etiqueta} (se elige en la hoja de filtro)"
    ws["A4"] = "Año anterior"
    ws["B4"] = "=B1-1"
    ws["A5"] = "Hace dos años"
    ws["B5"] = "=B1-2"
    ws["A6"] = "Nivel"
    ws["B6"] = etiqueta
    ws["C1"] = "Cambie el año o el mes de corte; las tablas se recalculan."
    ws.column_dimensions["A"].width = 28
    ws.column_dimensions["B"].width = 14
    ws.column_dimensions["C"].width = 54


def _a_clave_promotor(valor):
    if valor is None:
        return None
    try:
        if pd_isna(valor):
            return None
    except (TypeError, ValueError):
        pass
    try:
        return int(float(str(valor).strip()))
    except (TypeError, ValueError):
        texto = str(valor).strip()
        return texto or None


def _hojas_dist(ruta_dist, hojas_dist):
    hojas = [hoja for hoja in (hojas_dist or []) if hoja]
    if hojas:
        return hojas
    from servicios.excel import obtener_hojas

    return list(obtener_hojas(ruta_dist))


def _columna_nombre_dist(df):
    """Columna J. Si la primera fila trae un encabezado Nombre, usa esa."""
    if df.shape[1] < 1:
        return None
    for indice in range(df.shape[1]):
        texto = str(df.iat[0, indice]).strip().upper()
        if texto == "NOMBRE" or texto.startswith("NOMBRE "):
            return indice
    if df.shape[1] > 9:
        return 9
    return None


def _mapa_nombres_desde_dist(ruta_dist, hojas_dist, nivel="promotor"):
    """Nombres desde Distribución Comercial.

    Promotor: clave en columna B, nombre en columna J.
    Agente: clave en columna A, nombre en columna J.
    Si no hay hojas marcadas, se leen todas las del archivo.
    """
    if not ruta_dist:
        return {}
    from servicios.excel import leer_hojas_seleccionadas

    try:
        hojas = _hojas_dist(ruta_dist, hojas_dist)
        if not hojas:
            return {}
        df = leer_hojas_seleccionadas(ruta_dist, hojas, header=None)
    except Exception:
        return {}
    if df is None or df.empty:
        return {}
    col_nombre = _columna_nombre_dist(df)
    col_clave = 0 if nivel == "agente" else 1
    if col_nombre is None or df.shape[1] <= col_clave:
        return {}
    mapa = {}
    for pos in range(len(df)):
        clave = _a_clave_promotor(df.iat[pos, col_clave])
        if clave is None:
            continue
        nombre = df.iat[pos, col_nombre]
        if nombre is None or (isinstance(nombre, float) and pd_isna(nombre)):
            continue
        texto = str(nombre).strip()
        if not texto or texto.upper() in {"NAN", "NONE", "NOMBRE"}:
            continue
        mapa.setdefault(clave, texto)
        mapa.setdefault(str(clave), texto)
    return mapa


def _filas_promotores(claves, nombres=None, nivel="promotor"):
    """Misma lista que la hoja Promotores: TOTAL y luego las claves."""
    etiqueta_total = (
        "Todos los agentes" if nivel == "agente" else "Todos los promotores"
    )
    filas = [("TOTAL", etiqueta_total)]
    nombres = nombres or {}
    unicos = []
    vistos = set()
    for clave in claves:
        if clave in vistos or clave is None:
            continue
        vistos.add(clave)
        unicos.append(clave)
    for clave in sorted(unicos, key=lambda valor: (str(type(valor)), str(valor))):
        clave_busqueda = _a_clave_promotor(clave)
        nombre = nombres.get(clave_busqueda) or nombres.get(clave) or ""
        filas.append((clave, nombre))
    return filas


def _escribir_promotores(wb, claves, nombres=None, nivel="promotor"):
    if "Promotores" in wb.sheetnames:
        del wb["Promotores"]
    ws = wb.create_sheet("Promotores", 1)
    ws["A1"] = "Clave"
    ws["B1"] = "Nombre"
    filas = _filas_promotores(claves, nombres=nombres, nivel=nivel)
    for offset, (clave, nombre) in enumerate(filas):
        ws.cell(row=2 + offset, column=1, value=clave)
        if nombre:
            ws.cell(row=2 + offset, column=2, value=nombre)
    ultima = max(2, 1 + len(filas))
    tabla = Table(displayName="Promotores", ref=f"A1:B{ultima}")
    tabla.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
    ws.add_table(tabla)
    ws.column_dimensions["A"].width = 18
    ws.column_dimensions["B"].width = 28
    return ultima


def _escribir_datos(wb, df):
    if "Datos" in wb.sheetnames:
        del wb["Datos"]
    ws = wb.create_sheet("Datos", 2)
    ws.append(list(COLUMNAS_DATOS))
    if df is None or df.empty:
        ws.append([0, 1, None, "TOTAL", None, "TOTAL", "ANP", "VIDA", None, 0, None])
        ultima = 2
    else:
        trabajo = df[COLUMNAS_DATOS].copy()
        for fila in trabajo.itertuples(index=False, name=None):
            ws.append([None if pd_isna(valor) else valor for valor in fila])
        ultima = 1 + len(trabajo)
    letra = get_column_letter(len(COLUMNAS_DATOS))
    tabla = Table(displayName="Datos", ref=f"A1:{letra}{ultima}")
    tabla.tableStyleInfo = TableStyleInfo(name="TableStyleMedium9", showRowStripes=True)
    ws.add_table(tabla)
    anchos = (10, 8, 12, 14, 14, 14, 14, 10, 16, 16, 22)
    for letra_col, ancho in zip("ABCDEFGHIJK", anchos):
        ws.column_dimensions[letra_col].width = ancho


def _exportar_libro_dashboard(ruta_salida, df_datos, claves, nombres, nivel):
    """Libro aparte con las mismas hojas Datos y Promotores del reporte."""
    base = Path(ruta_salida)
    ruta = base.with_name(f"{base.stem} - Dashboard.xlsx")
    wb = Workbook()
    _escribir_promotores(wb, claves, nombres=nombres, nivel=nivel)
    _escribir_datos(wb, df_datos)
    if "Sheet" in wb.sheetnames:
        del wb["Sheet"]
    wb.active = wb.sheetnames.index("Datos")
    wb.save(ruta)
    return (str(ruta),)


def pd_isna(valor):
    if valor is None:
        return True
    try:
        import pandas as pd

        return bool(pd.isna(valor))
    except (TypeError, ValueError):
        return False


def _trimestres_visibles(mes_corte):
    """1=ene-mar … 4=oct-dic. Con corte enero solo se ve 1Q."""
    mes = max(1, min(12, int(mes_corte)))
    return (mes - 1) // 3 + 1


def _aplicar_visibilidad_trimestres(ws, mes_corte):
    visibles = _trimestres_visibles(mes_corte)
    for numero, columnas in TRIMESTRES_H1:
        ocultar = numero > visibles
        for col in columnas:
            ws.column_dimensions[col].hidden = ocultar


def _limpiar_ytd_separadores(ws):
    """Quita sumas de filas en blanco entre bloques (4Q y YTD)."""
    for fila in FILAS_SEPARADOR_H1:
        for col in ("AK", "AO", "AP", "AR", "AS", "AT"):
            ws[f"{col}{fila}"] = None


def _copiar_estilo_celda(origen, destino):
    destino.font = copy(origen.font)
    destino.fill = copy(origen.fill)
    destino.border = copy(origen.border)
    destino.alignment = copy(origen.alignment)
    destino.number_format = origen.number_format


def _aplicar_estilo_4q(ws):
    """Copia el formato del 3Q al 4Q: meses, 2025, 2026 y crecimiento."""
    pares = (
        ("X", "AH"),
        ("Y", "AI"),
        ("Z", "AJ"),
        ("AA", "AK"),
        ("AB", "AL"),
        ("AC", "AM"),
        ("AD", "AN"),
        ("AE", "AO"),
        ("AF", "AP"),
    )
    for fila in range(7, 52):
        for origen, destino in pares:
            _copiar_estilo_celda(ws[f"{origen}{fila}"], ws[f"{destino}{fila}"])


def _aplicar_tablero(ws, anio, mes_corte, nivel="promotor"):
    lista = ",".join(f'"{nombre}"' for nombre in MESES_NOMBRE)
    ytd_mes = f'=CONCATENATE("YTD ",CHOOSE(Parametros!$B$2,{lista}))'
    ws["B1"] = ytd_mes
    # Encabezado YTD (AR7:AT7); 4Q queda en AH7:AP7 y AQ es el separador.
    # Las fórmulas YTD de datos se dejan como en la plantilla.
    ws["AR7"] = ytd_mes
    ws["AH7"] = "4Q"
    ws["C3"] = "TOTAL"
    total_label = "Todos los agentes" if nivel == "agente" else "Todos los promotores"
    ws["C4"] = (
        f'=IF(C3="TOTAL","{total_label}",'
        'IFERROR(VLOOKUP(C3,Promotores!A:B,2,FALSE),"")'
        ")"
    )
    ws["G8"] = "=Parametros!$B$4"
    ws["K8"] = "=Parametros!$B$1"
    ws["Q8"] = "=Parametros!$B$4"
    ws["U8"] = "=Parametros!$B$1"
    ws["AA8"] = "=Parametros!$B$4"
    ws["AE8"] = "=Parametros!$B$1"
    ws["AK8"] = "=Parametros!$B$4"
    ws["AO8"] = "=Parametros!$B$1"
    ws["AR8"] = "=Parametros!$B$4"
    ws["AS8"] = "=Parametros!$B$1"

    for fila, (concepto, ramo, ini) in HOJA1_HOJAS.items():
        for col, mes, offset in COLUMNAS_MES_H1:
            # Meses posteriores al corte quedan en 0.
            if int(mes) > int(mes_corte):
                ws[f"{col}{fila}"] = 0
            else:
                ws[f"{col}{fila}"] = _formula_suma(
                    _anio_param(offset), mes, concepto, ramo, ini
                )
            ws[f"{col}{fila}"].number_format = FORMATO_MONTO

    # Solo meses: el YTD de la plantilla ya suma G/Q/AA/AK.
    columnas_padre = [col for col, _mes, _off in COLUMNAS_MES_H1]
    for fila, hijos in HOJA1_PADRES.items():
        for col in columnas_padre:
            ws[f"{col}{fila}"] = "=" + "+".join(f"{col}{hijo}" for hijo in hijos)
            ws[f"{col}{fila}"].number_format = FORMATO_MONTO

    _aplicar_estilo_4q(ws)
    _limpiar_ytd_separadores(ws)
    _aplicar_visibilidad_trimestres(ws, mes_corte)
    # Separador AG siempre visible entre el último trimestre mostrado y YTD.
    ws.column_dimensions["AG"].hidden = False
    _formatear_tablero(ws)

    etiqueta = "Agente" if nivel == "agente" else "Promotor"
    dv = DataValidation(
        type="list",
        formula1='INDIRECT("Promotores[Clave]")',
        allow_blank=False,
        showDropDown=False,
    )
    dv.error = f"Seleccione un {etiqueta.lower()} de la lista o TOTAL."
    dv.errorTitle = etiqueta
    dv.prompt = f"{etiqueta} o TOTAL"
    dv.promptTitle = "Filtro"
    ws.add_data_validation(dv)
    dv.add("C3")


def _regla_kpi_crecimiento():
    iconos = IconSet(
        iconSet="3TrafficLights1",
        showValue=True,
        reverse=False,
        percent=False,
        cfvo=[
            FormatObject(type="num", val=-1e12),
            FormatObject(type="num", val=0, gte=True),
            FormatObject(type="num", val=0, gte=True),
        ],
    )
    return Rule(type="iconSet", iconSet=iconos)


def _centrar_hoja(ws):
    for fila in ws.iter_rows(
        min_row=1,
        max_row=ws.max_row,
        max_col=ws.max_column,
    ):
        for celda in fila:
            wrap = bool(celda.alignment.wrap_text) if celda.alignment else False
            celda.alignment = Alignment(
                horizontal="center",
                vertical="center",
                wrap_text=wrap,
            )


def _formatear_tablero(ws):
    for fila in FILAS_DATOS_H1:
        for col in COLUMNAS_MONTO_H1:
            ws[f"{col}{fila}"].number_format = FORMATO_MONTO
        for col in COLUMNAS_CRECIMIENTO_H1:
            ws[f"{col}{fila}"].number_format = FORMATO_PORCENTAJE
    for col in COLUMNAS_CRECIMIENTO_H1:
        ws.conditional_formatting.add(
            f"{col}{FILAS_DATOS_H1.start}:{col}{FILAS_DATOS_H1.stop - 1}",
            _regla_kpi_crecimiento(),
        )
    _centrar_hoja(ws)


def _aplicar_promotor(ws):
    lista = ",".join(f'"{nombre}"' for nombre in MESES_NOMBRE)
    ws["B1"] = f"=CONCATENATE(\"YTD \",CHOOSE(Parametros!$B$2,{lista}))"
    ws["C3"] = f"='{HOJA_TABLERO}'!C3"
    ws["C4"] = f"='{HOJA_TABLERO}'!C4"
    encabezados = (
        ("E8", "Parametros!$B$5"),
        ("F8", "Parametros!$B$4"),
        ("V8", "Parametros!$B$5"),
        ("W8", "Parametros!$B$4"),
        ("AM8", "Parametros!$B$5"),
        ("AN8", "Parametros!$B$4"),
        ("E16", "Parametros!$B$5"),
        ("F16", "Parametros!$B$4"),
        ("V16", "Parametros!$B$5"),
        ("W16", "Parametros!$B$4"),
        ("AM16", "Parametros!$B$5"),
        ("AN16", "Parametros!$B$4"),
        ("E23", "Parametros!$B$5"),
        ("F23", "Parametros!$B$4"),
        ("V23", "Parametros!$B$5"),
        ("W23", "Parametros!$B$4"),
        ("AM23", "Parametros!$B$5"),
        ("AN23", "Parametros!$B$4"),
    )
    for celda, formula in encabezados:
        ws[celda] = f"={formula}"
    ws["U16"] = "1er año"
    ws["AL16"] = "1er año"
    for prefijo, anio_celda in (
        ("M", "Parametros!$B$4"),
        ("N", "Parametros!$B$1"),
        ("AD", "Parametros!$B$4"),
        ("AE", "Parametros!$B$1"),
        ("AU", "Parametros!$B$4"),
        ("AV", "Parametros!$B$1"),
    ):
        for fila in (8, 16, 23):
            ws[f"{prefijo}{fila}"] = f'=CONCATENATE("YTD ",{anio_celda})'

    for bloque in HOJA2_BLOQUES:
        for fila, (concepto, ramo, ini, prima_fila) in bloque["filas"].items():
            fuente = _fuente_prima_promotor(concepto, ramo, ini)
            # Fila 18 = bono 1er año (solo Filtro Promotor).
            # FY: BONO 1ER + CONVENIO. YTD: solo BONO 1ER (Vida no debe
            # cargar convenios en el YTD; GMM ya cuadraba sin ellos).
            if fila == 18 and concepto == CONCEPTO_BONO and ini == INI_PRIMER:
                ws[f"{bloque['anio_ant2']}{fila}"] = _formula_bono_primer_promotor(
                    _anio_param(-2), None, ramo, con_convenio=True
                )
                ws[f"{bloque['anio_ant1']}{fila}"] = _formula_bono_primer_promotor(
                    _anio_param(-1), None, ramo, con_convenio=True
                )
                ws[f"{bloque['ytd_ant1']}{fila}"] = _formula_bono_primer_promotor(
                    _anio_param(-1),
                    '"<="&Parametros!$B$2',
                    ramo,
                    con_convenio=False,
                )
                ws[f"{bloque['ytd_act']}{fila}"] = _formula_bono_primer_promotor(
                    _anio_param(0),
                    '"<="&Parametros!$B$2',
                    ramo,
                    con_convenio=False,
                )
            else:
                ws[f"{bloque['anio_ant2']}{fila}"] = _formula_suma(
                    _anio_param(-2), None, concepto, ramo, ini, fuente
                )
                ws[f"{bloque['anio_ant1']}{fila}"] = _formula_suma(
                    _anio_param(-1), None, concepto, ramo, ini, fuente
                )
                ws[f"{bloque['ytd_ant1']}{fila}"] = _formula_suma(
                    _anio_param(-1),
                    '"<="&Parametros!$B$2',
                    concepto,
                    ramo,
                    ini,
                    fuente,
                )
                ws[f"{bloque['ytd_act']}{fila}"] = _formula_suma(
                    _anio_param(0),
                    '"<="&Parametros!$B$2',
                    concepto,
                    ramo,
                    ini,
                    fuente,
                )
            for col in (
                bloque["anio_ant2"],
                bloque["anio_ant1"],
                bloque["ytd_ant1"],
                bloque["ytd_act"],
            ):
                ws[f"{col}{fila}"].number_format = FORMATO_MONTO
            if prima_fila:
                ws[f"{bloque['ratio_ant2']}{fila}"] = (
                    f"=IFERROR({bloque['anio_ant2']}{fila}/{bloque['anio_ant2']}{prima_fila},0)"
                )
                ws[f"{bloque['ratio_ant1']}{fila}"] = (
                    f"=IFERROR({bloque['anio_ant1']}{fila}/{bloque['anio_ant1']}{prima_fila},0)"
                )
                ws[f"{bloque['ratio_ytd_ant1']}{fila}"] = (
                    f"=IFERROR({bloque['ytd_ant1']}{fila}/{bloque['ytd_ant1']}{prima_fila},0)"
                )
                ws[f"{bloque['ratio_ytd_act']}{fila}"] = (
                    f"=IFERROR({bloque['ytd_act']}{fila}/{bloque['ytd_act']}{prima_fila},0)"
                )
                for col in (
                    bloque["ratio_ant2"],
                    bloque["ratio_ant1"],
                    bloque["ratio_ytd_ant1"],
                    bloque["ratio_ytd_act"],
                ):
                    ws[f"{col}{fila}"].number_format = FORMATO_PORCENTAJE
        for fila, hijos in bloque["padres"].items():
            for col in (
                bloque["anio_ant2"],
                bloque["anio_ant1"],
                bloque["ytd_ant1"],
                bloque["ytd_act"],
            ):
                ws[f"{col}{fila}"] = "=" + "+".join(f"{col}{hijo}" for hijo in hijos)
                ws[f"{col}{fila}"].number_format = FORMATO_MONTO
            prima = 14 if fila == 12 else (21 if fila == 19 else 28)
            ws[f"{bloque['ratio_ant2']}{fila}"] = (
                f"=IFERROR({bloque['anio_ant2']}{fila}/{bloque['anio_ant2']}{prima},0)"
            )
            ws[f"{bloque['ratio_ant1']}{fila}"] = (
                f"=IFERROR({bloque['anio_ant1']}{fila}/{bloque['anio_ant1']}{prima},0)"
            )
            ws[f"{bloque['ratio_ytd_ant1']}{fila}"] = (
                f"=IFERROR({bloque['ytd_ant1']}{fila}/{bloque['ytd_ant1']}{prima},0)"
            )
            ws[f"{bloque['ratio_ytd_act']}{fila}"] = (
                f"=IFERROR({bloque['ytd_act']}{fila}/{bloque['ytd_act']}{prima},0)"
            )
            for col in (
                bloque["ratio_ant2"],
                bloque["ratio_ant1"],
                bloque["ratio_ytd_ant1"],
                bloque["ratio_ytd_act"],
            ):
                ws[f"{col}{fila}"].number_format = FORMATO_PORCENTAJE
    _llenar_totales_promotor(ws)
    _ajustar_presentacion_promotor(ws)
    _formatear_promotor(ws)


def _llenar_totales_promotor(ws):
    # E/F/M/N en filas 17/18/21/24/25/28 se dejan con el SUMIFS sin ramo de
    # _aplicar_promotor. Si se pisan con Vida+GMM se pierden montos sin ramo
    # y el FY de bono 1er año queda por debajo del real.
    zonas = (
        ("E", "F", "M", "N"),
        ("V", "W", "AD", "AE"),
        ("AM", "AN", "AU", "AV"),
    )
    for cols in zonas:
        for col in cols:
            ws[f"{col}9"] = f"={col}17+{col}24"
            ws[f"{col}10"] = f"={col}18+{col}25"
            # Prima Pagada «1er año + Renovación» = Prima 1er + Prima Renov.
            ws[f"{col}14"] = f"={col}21+{col}28"
            for fila in (9, 10, 14):
                ws[f"{col}{fila}"].number_format = FORMATO_MONTO
    # Total ingresos Vida/GMM = Comisión + Bono.
    for col in ("V", "W", "AD", "AE", "AM", "AN", "AU", "AV"):
        ws[f"{col}12"] = f"={col}9+{col}10"
        ws[f"{col}12"].number_format = FORMATO_MONTO
    # Total ingresos (producto Total) = Comisión + Bono + Apoyos Comerciales.
    for col in ("E", "F", "M", "N"):
        ws[f"{col}12"] = f"={col}9+{col}10+{col}11"
        ws[f"{col}12"].number_format = FORMATO_MONTO


def _ajustar_presentacion_promotor(ws):
    borde = Border(
        left=Side(style="thin"),
        right=Side(style="thin"),
        top=Side(style="thin"),
        bottom=Side(style="thin"),
    )
    for fila in (14, 21):
        for col in ("M", "N", "AD", "AE", "AU", "AV"):
            ws[f"{col}{fila}"].border = borde
    sin_borde = Border()
    for coord in CELDAS_VACIAS_H2:
        ws[coord].value = None
        ws[coord].border = sin_borde
        ws[coord].number_format = "General"


def _formatear_promotor(ws):
    vacias = set(CELDAS_VACIAS_H2)
    for fila in FILAS_DATOS_H2:
        for col in COLUMNAS_MONTO_H2:
            coord = f"{col}{fila}"
            if coord in vacias:
                continue
            ws[coord].number_format = FORMATO_MONTO
        for col in COLUMNAS_CRECIMIENTO_H2:
            coord = f"{col}{fila}"
            if coord in vacias:
                continue
            ws[coord].number_format = FORMATO_PORCENTAJE
        for col in COLUMNAS_RATIO_H2:
            coord = f"{col}{fila}"
            if coord in vacias:
                continue
            ws[coord].number_format = FORMATO_PORCENTAJE
    for col in COLUMNAS_CRECIMIENTO_H2:
        for inicio, fin in RANGOS_ICONOS_H2:
            ws.conditional_formatting.add(
                f"{col}{inicio}:{col}{fin}",
                _regla_kpi_crecimiento(),
            )
    _centrar_hoja(ws)


def llenar_plantilla(
    ruta_plantilla,
    ruta_salida,
    df_datos,
    anio,
    mes_corte,
    ruta_dist=None,
    hojas_dist=None,
    nivel="promotor",
):
    nivel = "agente" if (nivel or "").strip().lower() == "agente" else "promotor"
    shutil.copyfile(ruta_plantilla, ruta_salida)
    wb = load_workbook(ruta_salida)
    _escribir_parametros(wb, anio, mes_corte, nivel=nivel)
    claves = []
    if df_datos is not None and not df_datos.empty:
        claves = list(df_datos["Promotoria"].dropna().unique())
        if not claves:
            claves = list(df_datos["Promotor"].dropna().unique())
    nombres = _mapa_nombres_desde_dist(ruta_dist, hojas_dist, nivel=nivel)
    _escribir_promotores(wb, claves, nombres=nombres, nivel=nivel)
    _escribir_datos(wb, df_datos)
    if HOJA_TABLERO not in wb.sheetnames or HOJA_PROMOTOR not in wb.sheetnames:
        raise ValueError(
            "La plantilla no contiene las hojas Filtro Ingresos vs Ventas "
            "y Filtro Promotor Ingresos."
        )
    _aplicar_tablero(wb[HOJA_TABLERO], anio, mes_corte, nivel=nivel)
    _aplicar_promotor(wb[HOJA_PROMOTOR])
    for nombre in (HOJA_TABLERO, HOJA_PROMOTOR, "Parametros", "Promotores", "Datos"):
        if nombre in wb.sheetnames:
            wb[nombre].sheet_view.showGridLines = nombre in {"Parametros", "Promotores", "Datos"}
    wb.active = wb.sheetnames.index(HOJA_TABLERO)
    wb.save(ruta_salida)
    rutas_dashboard = _exportar_libro_dashboard(
        ruta_salida, df_datos, claves, nombres, nivel
    )
    return str(ruta_salida), rutas_dashboard
