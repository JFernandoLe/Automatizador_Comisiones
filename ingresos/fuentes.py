from datetime import datetime
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook

from fase2.transformaciones import (
    ANIOS_ATRAS_BASE_BONOS,
    COLUMNA_ANIO_BONO,
    COLUMNA_BASE_BONOS,
    COLUMNA_MES_BONO,
    CLASIF_APOYO,
    CLASIF_CONVENIO,
    INI_APOYO_COMERCIAL,
    PREFIJO_CONVENIO,
    fila_aviso_bonos,
    _figura_resumen,
    _ini_ren_resumen,
    _norm_nombre,
)

COLUMNAS_DATOS = [
    "Año",
    "Mes",
    "Conducto",
    "Promotor",
    "Clave",
    "Promotoria",
    "Concepto",
    "Ramo",
    "Ini_Ren",
    "Monto",
    "Fuente",
]

CONCEPTO_ANP = "ANP"
CONCEPTO_PRIMA = "PRIMA"
CONCEPTO_COMISION = "COMISION"
CONCEPTO_BONO = "BONO"
CONCEPTO_APOYO = "APOYO"
CONCEPTO_CONVENIO = "CONVENIO"

INI_PRIMER = "1ER AÑO"
INI_RENOV = "RENOVACION"
INI_OTROS = "OTROS CONCEPTOS"

MESES_NUM = {
    "ENERO": 1,
    "ENE": 1,
    "FEBRERO": 2,
    "FEB": 2,
    "MARZO": 3,
    "MAR": 3,
    "ABRIL": 4,
    "ABR": 4,
    "MAYO": 5,
    "JUNIO": 6,
    "JUN": 6,
    "JULIO": 7,
    "JUL": 7,
    "AGOSTO": 8,
    "AGO": 8,
    "SEPTIEMBRE": 9,
    "SEP": 9,
    "OCTUBRE": 10,
    "OCT": 10,
    "NOVIEMBRE": 11,
    "NOV": 11,
    "DICIEMBRE": 12,
    "DIC": 12,
}

MAPA_PRIMAS = (
    ("METPLUS", "GMM", INI_PRIMER),
    ("PRIMORDIAL1ER", "GMM", INI_PRIMER),
    ("PRIMORDIALRENOV", "GMM", INI_RENOV),
    ("GMMPRIMER", "GMM", INI_PRIMER),
    ("GMMRENOV", "GMM", INI_RENOV),
    ("VIDAPRIMER", "VIDA", INI_PRIMER),
    ("VIDARENOV", "VIDA", INI_RENOV),
)


def _avisar(actualizar_estado, texto, progreso=None):
    if actualizar_estado:
        actualizar_estado(texto, progreso)


def _a_entero(valor):
    try:
        return int(float(str(valor).strip()))
    except (TypeError, ValueError):
        return None


def _mes_desfasado(anio, mes):
    if mes is None:
        return anio, mes
    mes = int(mes)
    if mes <= 1:
        return (int(anio) - 1 if anio is not None else None), 12
    return anio, mes - 1


def _mes_bono(anio_pago, mes_pago, anio_base):
    """Los bonos se pagan un mes después; en el FY de anio_base, enero y febrero
    (ajuste anual) del año siguiente se asignan a diciembre de anio_base."""
    if (
        anio_base is not None
        and anio_pago is not None
        and mes_pago is not None
        and int(anio_pago) == int(anio_base) + 1
        and int(mes_pago) in (1, 2)
    ):
        return int(anio_base), 12
    return _mes_desfasado(anio_pago, mes_pago)


def _anio_base_bonos(valor, anio):
    """Devuelve (año base, si la fila trae la columna Base bonos)."""
    if anio is None:
        return None, False
    texto = "" if valor is None else str(valor).strip()
    for etiqueta, atras in ANIOS_ATRAS_BASE_BONOS.items():
        if _norm_nombre(texto) == _norm_nombre(etiqueta):
            return int(anio) - atras, True
    return int(anio), False


def _mes_numero(valor):
    entero = _a_entero(valor)
    if entero is not None and 1 <= entero <= 12:
        return entero
    texto = _norm_nombre(valor).replace(".", "")
    return MESES_NUM.get(texto)


def _ramo_atomico(valor):
    entero = _a_entero(valor)
    if entero == 300:
        return "GMM"
    if entero == 101:
        return "VIDA"
    texto = _norm_nombre(valor)
    if "GMM" in texto:
        return "GMM"
    if "VIDA" in texto:
        return "VIDA"
    return None


def _es_valor_catalogo_ramo(valor):
    texto = _norm_nombre(valor).replace(" ", "").replace(".", "").replace("-", "").replace("_", "")
    if texto in {"101", "300"}:
        return False
    return "1VIDA" in texto or "2GMM" in texto or texto in {"VIDA", "GMM"}


def _ramo(valor):
    if isinstance(valor, pd.Series):
        catalogo = None
        original = None
        for item in valor.tolist():
            ramo = _ramo_atomico(item)
            if not ramo:
                continue
            if _es_valor_catalogo_ramo(item):
                catalogo = ramo
            else:
                original = ramo
        return catalogo or original
    return _ramo_atomico(valor)


def _es_columna_ramo(nombre):
    compacto = _norm_nombre(nombre).replace(".", "").replace(" ", "").replace("_", "")
    if compacto == "RAMOCLASIF":
        return True
    if compacto == "RAMO":
        return True
    return compacto.startswith("RAMO") and compacto[4:].isdigit()


def _indices_ramo(columnas):
    return [indice for indice, nombre in enumerate(columnas) if _es_columna_ramo(nombre)]


def _items_celda(valor):
    if isinstance(valor, pd.Series):
        return valor.tolist()
    return [valor]


def _clasificar_ramos(valores):
    catalogos = []
    originales = []
    for valor in valores:
        for item in _items_celda(valor):
            ramo = _ramo_atomico(item)
            if not ramo:
                continue
            if _es_valor_catalogo_ramo(item):
                catalogos.append(ramo)
            else:
                originales.append(ramo)
    catalogo = catalogos[-1] if catalogos else None
    original = originales[-1] if originales else None
    return catalogo, original


def _ramo_fila_bonos(fila, col_catalogo=None, columnas_ramo=None):
    """Columna X (2GMM/1Vida) gana sobre la G (101/300)."""
    if columnas_ramo:
        valores = [fila.iloc[indice] if indice < len(fila) else None for indice in columnas_ramo]
    else:
        valores = [fila.iloc[indice] for indice in _indices_ramo(fila.index)]
    catalogo, original = _clasificar_ramos(valores)
    return catalogo or original


def _parsear_fecha_bono(valor):
    if valor is None:
        return None
    try:
        if pd.isna(valor):
            return None
    except (TypeError, ValueError):
        pass
    if isinstance(valor, datetime):
        return valor
    if isinstance(valor, pd.Timestamp):
        if pd.isna(valor):
            return None
        return valor.to_pydatetime()
    numero = None
    try:
        if not isinstance(valor, str):
            numero = float(valor)
    except (TypeError, ValueError):
        numero = None
    if numero is not None and 20000 <= numero <= 80000:
        fecha = pd.to_datetime(numero, unit="D", origin="1899-12-30", errors="coerce")
        if pd.notna(fecha):
            return fecha.to_pydatetime()
    fecha = pd.to_datetime(valor, errors="coerce", dayfirst=True)
    if pd.notna(fecha):
        anio = int(fecha.year)
        if 1990 <= anio <= 2100:
            return fecha.to_pydatetime()
    texto = str(valor).strip()
    for formato in ("%d/%m/%Y", "%d/%m/%y", "%d-%m-%Y", "%Y-%m-%d", "%d.%m.%Y"):
        try:
            return datetime.strptime(texto[:10], formato)
        except (TypeError, ValueError):
            continue
    return None


def _hojas_pagos_bonos(ruta):
    try:
        hojas = _hojas(ruta)
    except Exception:
        return []
    encontradas = []
    for hoja in hojas:
        compacto = _norm_nombre(hoja).replace(" ", "").replace("_", "")
        if compacto == "PAGOSDEBONOS" or compacto.startswith("PAGOSDEBONOS"):
            encontradas.append(hoja)
    return encontradas


def _hoja_pagos_bonos(ruta):
    hojas = _hojas_pagos_bonos(ruta)
    return hojas[0] if hojas else None


def _es_vacio_bono(valor):
    if valor is None:
        return True
    try:
        if pd.isna(valor):
            return True
    except (TypeError, ValueError):
        pass
    return str(valor).strip() == ""


# En Pagos_de_Bonos de CommiFlow: G = Ramo 101/300, X = Ramo 1Vida/2GMM.
COL_EXCEL_RAMO_G = 6
COL_EXCEL_RAMO_X = 23


def _recortar_tabla_bonos(df):
    if df is None or df.empty:
        return df
    ultimo_dato = None
    for indice, col in enumerate(df.columns):
        compacto = _norm_nombre(col).replace(".", "").replace(" ", "").replace("_", "")
        if compacto in {"VIDA", "GMM", "TOTALGENERAL"} and indice > COL_EXCEL_RAMO_X:
            break
        if compacto in {
            "IMPORTE",
            "PROMOTORIA",
            "PRIMA",
            "FECHA",
            "MES",
            "PROMAGTE",
            "INIREN",
            "RAMO",
            "RAMO1",
            "RAMOCLASIF",
            "CPTO",
            "NUEVACLASIF",
            "BASEBONOS",
            "ANOBONO",
            "MESBONO",
        } or (compacto.startswith("RAMO") and (len(compacto) == 4 or compacto[4:].isdigit())):
            ultimo_dato = indice
    if df.shape[1] > COL_EXCEL_RAMO_X:
        ultimo_dato = max(ultimo_dato or 0, COL_EXCEL_RAMO_X)
        if df.shape[1] > COL_EXCEL_RAMO_X + 1:
            ultimo_dato = max(ultimo_dato, COL_EXCEL_RAMO_X + 1)
    if ultimo_dato is None:
        return df
    return df.iloc[:, : ultimo_dato + 1]


def _anio_desde_nombre_hoja(hoja):
    texto = _norm_nombre(hoja)
    for token in texto.replace("_", " ").split():
        anio = _a_entero(token)
        if anio is not None and 1990 <= anio <= 2100:
            return anio
    return None


def _indice_columna(columnas, *nombres, ultima=True):
    objetivos = set()
    for nombre in nombres:
        compacto = _norm_nombre(nombre).replace(".", "").replace(" ", "").replace("_", "")
        objetivos.add(compacto)
    encontrado = None
    for indice, col in enumerate(columnas):
        compacto = _norm_nombre(col).replace(".", "").replace(" ", "").replace("_", "")
        if compacto in objetivos:
            encontrado = indice
            if not ultima:
                return indice
    return encontrado


def _valor_pos(df, fila, indice):
    if indice is None or indice < 0 or indice >= df.shape[1]:
        return None
    return df.iat[fila, indice]


def _es_agente(valor):
    figuras = [_figura_resumen(item) for item in _items_celda(valor)]
    if "PROMOTOR" in figuras:
        return False
    return any(figura in {"AGENTE", "AGENTE CVD"} for figura in figuras)


def _ini_tabla(valor):
    texto = _norm_nombre(valor)
    if "OTRO" in texto:
        return INI_OTROS
    if "RENOV" in texto or "CONSERV" in texto:
        return INI_RENOV
    if "1ER" in texto or "PRIMER" in texto:
        return INI_PRIMER
    return None


def _es_promotor(valor):
    return _figura_resumen(valor) == "PROMOTOR"


def _nivel_figura(nivel):
    texto = (nivel or "promotor").strip().lower()
    return "agente" if texto == "agente" else "promotor"


def _promotor(valor):
    entero = _a_entero(valor)
    if entero is not None:
        return entero
    texto = str(valor).strip()
    if not texto or texto.upper() in {"NAN", "NONE", "NAT", "N/A"}:
        return None
    return texto


def _completar_columnas(tabla):
    if tabla is None or tabla.empty:
        return pd.DataFrame(columns=COLUMNAS_DATOS)
    trabajo = tabla.copy()
    if "Promotoria" not in trabajo.columns:
        trabajo["Promotoria"] = trabajo.get("Promotor")
    if "Promotor" not in trabajo.columns:
        trabajo["Promotor"] = trabajo.get("Promotoria")
    for col in COLUMNAS_DATOS:
        if col not in trabajo.columns:
            trabajo[col] = None
    trabajo["Monto"] = pd.to_numeric(trabajo["Monto"], errors="coerce").fillna(0)
    trabajo["Año"] = trabajo["Año"].map(_a_entero)
    trabajo["Mes"] = trabajo["Mes"].map(_mes_numero)
    trabajo["Promotor"] = trabajo["Promotor"].map(_promotor)
    trabajo["Promotoria"] = trabajo["Promotoria"].map(_promotor)
    trabajo["Clave"] = trabajo["Clave"].map(_promotor)
    return trabajo[COLUMNAS_DATOS]


def _filas(registros, agrupar=True, exigir_promotor=True):
    if registros is None:
        return pd.DataFrame(columns=COLUMNAS_DATOS)
    if isinstance(registros, pd.DataFrame):
        if registros.empty:
            return pd.DataFrame(columns=COLUMNAS_DATOS)
        tabla = _completar_columnas(registros)
    else:
        if not registros:
            return pd.DataFrame(columns=COLUMNAS_DATOS)
        tabla = _completar_columnas(pd.DataFrame(registros))
    if agrupar:
        tabla = tabla[tabla["Monto"] != 0]
    tabla = tabla[tabla["Año"].notna() & tabla["Mes"].notna()]
    if exigir_promotor:
        tabla = tabla[tabla["Promotoria"].notna() | tabla["Promotor"].notna()]
    if tabla.empty:
        return pd.DataFrame(columns=COLUMNAS_DATOS)
    if not agrupar:
        return tabla.reset_index(drop=True)
    claves = [
        "Año",
        "Mes",
        "Conducto",
        "Promotor",
        "Clave",
        "Promotoria",
        "Concepto",
        "Ramo",
        "Ini_Ren",
        "Fuente",
    ]
    return tabla.groupby(claves, dropna=False, as_index=False)["Monto"].sum()


def _hojas(ruta):
    wb = load_workbook(ruta, read_only=True, data_only=True)
    try:
        return list(wb.sheetnames)
    finally:
        wb.close()


def _tiene_hoja(ruta, nombre):
    objetivo = _norm_nombre(nombre)
    return any(_norm_nombre(hoja) == objetivo for hoja in _hojas(ruta))


def leer_datos_existente(ruta):
    try:
        hojas = _hojas(ruta)
    except Exception:
        return pd.DataFrame(columns=COLUMNAS_DATOS)
    for hoja in hojas:
        if _norm_nombre(hoja) == "DATOS":
            df = pd.read_excel(ruta, sheet_name=hoja)
            columnas = {_norm_nombre(col): col for col in df.columns}
            faltantes = [
                col
                for col in ("AÑO", "MES", "PROMOTOR", "CONCEPTO", "RAMO", "MONTO")
                if col not in columnas
            ]
            if faltantes:
                return pd.DataFrame(columns=COLUMNAS_DATOS)
            ini = columnas.get("INI_REN") or columnas.get("INI REN")
            trabajo = pd.DataFrame(
                {
                    "Año": df[columnas["AÑO"]].map(_a_entero),
                    "Mes": df[columnas["MES"]].map(_mes_numero),
                    "Conducto": df[columnas["CONDUCTO"]] if "CONDUCTO" in columnas else None,
                    "Promotor": df[columnas["PROMOTOR"]].map(_promotor),
                    "Clave": df[columnas["CLAVE"]].map(_promotor) if "CLAVE" in columnas else None,
                    "Promotoria": df[
                        columnas.get("PROMOTORIA", columnas["PROMOTOR"])
                    ].map(_promotor),
                    "Concepto": df[columnas["CONCEPTO"]].map(
                        lambda valor: str(valor).strip().upper()
                    ),
                    "Ramo": df[columnas["RAMO"]].map(_ramo),
                    "Ini_Ren": (
                        df[ini].map(_ini_tabla)
                        if ini
                        else pd.Series([None] * len(df))
                    ),
                    "Monto": pd.to_numeric(df[columnas["MONTO"]], errors="coerce"),
                }
            )
            return _filas(trabajo, agrupar=False, exigir_promotor=False)
    return pd.DataFrame(columns=COLUMNAS_DATOS)


def extraer_comision_base(ruta, anio, nivel="promotor"):
    nivel = _nivel_figura(nivel)
    try:
        hojas = [
            hoja
            for hoja in _hojas(ruta)
            if _norm_nombre(hoja).startswith("COMISION BASE")
        ]
    except Exception:
        return pd.DataFrame(columns=COLUMNAS_DATOS)
    if not hojas:
        return pd.DataFrame(columns=COLUMNAS_DATOS)
    bloques = []
    for hoja in hojas:
        df = pd.read_excel(ruta, sheet_name=hoja)
        if df.empty:
            continue
        columnas = {_norm_nombre(col): col for col in df.columns}
        if "COMISION" not in columnas:
            continue
        nombre_hoja = _norm_nombre(hoja)
        if anio and ("HACE DOS" in nombre_hoja or "DOS ANOS" in nombre_hoja):
            anio_hoja = int(anio) - 2
        elif anio and "ANTERIOR" in nombre_hoja:
            anio_hoja = int(anio) - 1
        else:
            anio_hoja = anio
        if "AÑO" in columnas:
            anios_col = df[columnas["AÑO"]].map(_a_entero)
        else:
            anios_col = anio_hoja
        col_tipo_com = columnas.get("TIPO COMISION")
        col_tipo = columnas.get("TIPO")
        col_promotor = columnas.get("PROMOTOR")
        col_promotoria = columnas.get("PROMOTORIA")
        col_clave = columnas.get("CLAVE")
        col_conducto = columnas.get("CONDUCTO")
        col_mes = columnas.get("MES")
        trabajo = pd.DataFrame(
            {
                "Año": anios_col,
                "Mes": df[col_mes].map(_mes_numero) if col_mes else None,
                "Conducto": df[col_conducto] if col_conducto else None,
                "Promotor": df[col_promotor].map(_promotor) if col_promotor else None,
                "Clave": df[col_clave].map(_promotor) if col_clave else None,
                "Promotoria": (
                    df[col_promotoria].map(_promotor) if col_promotoria else None
                ),
                "Concepto": CONCEPTO_COMISION,
                "Ramo": df[col_tipo].map(_ramo) if col_tipo else None,
                "Ini_Ren": df[col_tipo_com].map(_ini_tabla) if col_tipo_com else None,
                "Monto": df[columnas["COMISION"]],
                "Fuente": "Comision Base",
            }
        )
        if col_conducto:
            if nivel == "agente":
                trabajo = trabajo[trabajo["Conducto"].map(_es_agente)].copy()
                # El filtro Excel sigue en Datos[Promotoria]; en modo agente
                # esa columna lleva la CLAVE del agente.
                trabajo["Promotor"] = trabajo["Clave"]
                trabajo["Promotoria"] = trabajo["Clave"]
            else:
                trabajo = trabajo[trabajo["Conducto"].map(_es_promotor)]
        bloques.append(trabajo)
    if not bloques:
        return pd.DataFrame(columns=COLUMNAS_DATOS)
    return _filas(pd.concat(bloques, ignore_index=True), agrupar=False, exigir_promotor=False)


def extraer_bonos(ruta, anio, avisos=None, nivel="promotor"):
    partes = [
        _extraer_bonos_hoja(ruta, hoja, anio, avisos=avisos, nivel=nivel)
        for hoja in _hojas_pagos_bonos(ruta)
    ]
    partes = [parte for parte in partes if parte is not None and not parte.empty]
    if not partes:
        return pd.DataFrame(columns=COLUMNAS_DATOS)
    return pd.concat(partes, ignore_index=True)


def _columna_completa(df, nombre):
    indice = _indice_columna(df.columns, nombre, ultima=False)
    if indice is None:
        return None
    return df.iloc[:, indice].tolist()


def _extraer_bonos_hoja(ruta, hoja, anio, avisos=None, nivel="promotor"):
    nivel = _nivel_figura(nivel)
    df = pd.read_excel(ruta, sheet_name=hoja)
    n_filas = len(df)
    bases = _columna_completa(df, COLUMNA_BASE_BONOS) or [None] * n_filas
    anios_asignados = _columna_completa(df, COLUMNA_ANIO_BONO)
    meses_asignados = _columna_completa(df, COLUMNA_MES_BONO)
    # Nueva clasif / Desc. Cpto del sheet completo (antes del recorte).
    clasifs = _columna_completa(df, "Nueva clasif")
    descs = None
    for indice, nombre in enumerate(df.columns):
        compacto = _norm_nombre(nombre).replace(".", "").replace(" ", "").replace("_", "")
        if ("DESC" in compacto and "CPTO" in compacto) or compacto == "DESCCONCEPTO":
            descs = df.iloc[:, indice].tolist()
            break
    anio_hoja = _anio_desde_nombre_hoja(hoja)
    df = _recortar_tabla_bonos(df)
    if df.empty:
        return pd.DataFrame(columns=COLUMNAS_DATOS)
    idx_importe = _indice_columna(df.columns, "Importe", ultima=False)
    idx_prom = _indice_columna(df.columns, "Promotoria")
    idx_prima = _indice_columna(df.columns, "Prima")
    idx_agente = _indice_columna(df.columns, "Agente")
    if idx_importe is None:
        return pd.DataFrame(columns=COLUMNAS_DATOS)
    if nivel == "agente":
        if idx_agente is None:
            return pd.DataFrame(columns=COLUMNAS_DATOS)
    elif idx_prom is None and idx_prima is None:
        return pd.DataFrame(columns=COLUMNAS_DATOS)
    idx_ini = _indice_columna(df.columns, "Ini_Ren")
    idx_clasif = _indice_columna(df.columns, "Nueva clasif")
    idx_desc = None
    for indice, nombre in enumerate(df.columns):
        compacto = _norm_nombre(nombre).replace(".", "").replace(" ", "").replace("_", "")
        if ("DESC" in compacto and "CPTO" in compacto) or compacto == "DESCCONCEPTO":
            idx_desc = indice
            break
    idx_fecha = _indice_columna(df.columns, "Fecha")
    idx_mes = _indice_columna(df.columns, "Mes", ultima=False)
    idx_figura = _indice_columna(df.columns, "Prom_Agte", "PromAgte")
    idx_ramo = _indices_ramo(df.columns)
    if df.shape[1] > COL_EXCEL_RAMO_X and COL_EXCEL_RAMO_X not in idx_ramo:
        idx_ramo.append(COL_EXCEL_RAMO_X)
    registros = []
    for pos in range(len(df)):
        figura = _valor_pos(df, pos, idx_figura)
        if _es_vacio_bono(figura) and _es_vacio_bono(_valor_pos(df, pos, idx_importe)):
            continue
        if nivel == "agente":
            # Solo figura AGENTE / AGENTE CVD; el resto no entra.
            if not _es_agente(figura):
                continue
        else:
            # Único filtro de figura: se omiten agentes; todo lo demás (promotor)
            # entra a Datos. Misma regla para 2024, 2025 y 2026.
            if _es_agente(figura):
                continue
            if not _es_promotor(figura):
                if avisos is not None:
                    avisos.append(fila_aviso_bonos(df, pos))
                continue
        valores_ramo = [_valor_pos(df, pos, indice) for indice in idx_ramo]
        if df.shape[1] > COL_EXCEL_RAMO_X:
            valores_ramo.append(_valor_pos(df, pos, COL_EXCEL_RAMO_X))
        catalogo, original = _clasificar_ramos(valores_ramo)
        ramo = catalogo or original
        ini_raw = _valor_pos(df, pos, idx_ini)
        desc = descs[pos] if descs is not None and pos < len(descs) else None
        if desc is None or _es_vacio_bono(desc):
            desc = _valor_pos(df, pos, idx_desc)
        clasif = None
        if clasifs is not None and pos < len(clasifs):
            clasif = clasifs[pos]
        if clasif is None or _es_vacio_bono(clasif):
            clasif = _valor_pos(df, pos, idx_clasif)
        clasif_n = "" if clasif is None or _es_vacio_bono(clasif) else _norm_nombre(clasif)
        resumido = _ini_ren_resumen(ini_raw)
        desc_n = _norm_nombre(desc) if desc is not None else ""
        # Clasificación para Datos / Filtro Ingresos vs Ventas.
        # En Filtro Promotor, bono 1er año NO filtra por Nueva clasif=Bonos:
        # suma BONO 1ER + CONVENIO (todo Ini_Ren Primer Año).
        if "CONVENIO" in clasif_n:
            concepto = CONCEPTO_CONVENIO
            ini = None
        elif "APOYO" in clasif_n:
            concepto = CONCEPTO_APOYO
            ini = None
        elif resumido in INI_APOYO_COMERCIAL:
            concepto = CONCEPTO_APOYO
            ini = None
        elif resumido == "Primer Año" and desc_n.startswith(PREFIJO_CONVENIO):
            concepto = CONCEPTO_CONVENIO
            ini = None
        else:
            concepto = CONCEPTO_BONO
            if resumido == "Primer Año":
                ini = INI_PRIMER
            elif resumido == "Conservación":
                ini = INI_RENOV
            else:
                ini = _ini_tabla(ini_raw)
                if ini == INI_OTROS:
                    ini = None

        anio_base, _con_base = _anio_base_bonos(bases[pos], anio)
        if anio_hoja is not None:
            anio_base = anio_hoja
        elif anio_base is None:
            anio_base = anio

        anio_fila = (
            _a_entero(anios_asignados[pos])
            if anios_asignados is not None and pos < len(anios_asignados)
            else None
        )
        mes = (
            _mes_numero(meses_asignados[pos])
            if meses_asignados is not None and pos < len(meses_asignados)
            else None
        )
        # Año/Mes bono del CommiFlow tal cual (ya traen el desfase). Solo si
        # faltan se calculan con Fecha/Mes.
        if anio_fila is None or mes is None:
            fecha = _parsear_fecha_bono(_valor_pos(df, pos, idx_fecha))
            anio_pago = int(fecha.year) if fecha is not None else None
            mes_pago = int(fecha.month) if fecha is not None else None
            if mes_pago is None:
                mes_pago = _mes_numero(_valor_pos(df, pos, idx_mes))
            if anio_pago is None:
                anio_pago = anio_hoja or anio_base or anio
            anio_calc, mes_calc = _mes_bono(anio_pago, mes_pago, anio_base)
            if anio_fila is None:
                anio_fila = anio_calc
            if mes is None:
                mes = mes_calc
        # La hoja Pagos_de_Bonos YYYY define el FY: todo lo de esa hoja cuenta
        # en ese año (como al sumar en CommiFlow filtrando la pestaña).
        if anio_hoja is not None:
            anio_fila = anio_hoja
        if anio_fila is None or mes is None:
            continue

        if nivel == "agente":
            clave_filtro = _promotor(_valor_pos(df, pos, idx_agente))
            conducto = "AGENTE"
        else:
            clave_filtro = _promotor(_valor_pos(df, pos, idx_prom))
            if clave_filtro is None:
                clave_filtro = _promotor(_valor_pos(df, pos, idx_prima))
            conducto = "PROMOTOR"
        if clave_filtro is None:
            continue
        registros.append(
            {
                "Año": anio_fila,
                "Mes": mes,
                "Conducto": conducto,
                "Promotor": clave_filtro,
                "Clave": clave_filtro if nivel == "agente" else None,
                "Promotoria": clave_filtro,
                "Concepto": concepto,
                "Ramo": ramo,
                "Ini_Ren": ini,
                "Monto": _valor_pos(df, pos, idx_importe),
                "Fuente": f"Pagos_de_Bonos {anio_fila}",
            }
        )
    return _filas(registros, exigir_promotor=False)


def _columna_anp(columnas, *nombres):
    for nombre in nombres:
        if nombre in columnas:
            return columnas[nombre]
    return None


def extraer_anp(ruta, nivel="promotor", avisos=None):
    """ANP desde la hoja Detalle del CommiFlow / Base ANP.

    Promotor: Clave_Promotor.
    Agente: Clave Agente (columna G del Detalle pagado original).
    """
    nivel = _nivel_figura(nivel)
    hojas = []
    try:
        hojas = _hojas(ruta)
    except Exception:
        return pd.DataFrame(columns=COLUMNAS_DATOS)
    nombre = None
    for hoja in hojas:
        normalizada = _norm_nombre(hoja)
        if normalizada == "DETALLE" or normalizada.startswith("DETALLE "):
            nombre = hoja
            break
    if nombre is None:
        return pd.DataFrame(columns=COLUMNAS_DATOS)
    df = pd.read_excel(ruta, sheet_name=nombre)
    if df.empty:
        return pd.DataFrame(columns=COLUMNAS_DATOS)
    columnas = {_norm_nombre(col): col for col in df.columns}
    if nivel == "agente":
        col_clave = _columna_anp(
            columnas, "CLAVE AGENTE", "CLAVE_AGENTE", "CLAVEAGENTE"
        )
        # Respaldo: columna G (índice 6) del Detalle pagado.
        if col_clave is None and df.shape[1] > 6:
            col_clave = df.columns[6]
    else:
        col_clave = _columna_anp(
            columnas, "CLAVE_PROMOTOR", "CLAVE PROMOTOR", "PROMOTOR"
        )
    col_anio = _columna_anp(
        columnas, "ANIO_PAGO", "ANO_PAGO", "AÑO_PAGO", "ANIO", "ANO", "AÑO"
    )
    col_mes = _columna_anp(columnas, "MES_PAGO", "MES")
    col_ramo = _columna_anp(columnas, "RAMO_ANP", "RAMO ANP", "RAMO")
    col_monto = _columna_anp(columnas, "PNA")
    if not all([col_clave, col_anio, col_mes, col_ramo, col_monto]):
        return pd.DataFrame(columns=COLUMNAS_DATOS)
    registros = []
    for _, fila in df.iterrows():
        ramo = _ramo(fila.get(col_ramo))
        if not ramo:
            continue
        clave = _promotor(fila.get(col_clave))
        if clave is None:
            continue
        registros.append(
            {
                "Año": _a_entero(fila.get(col_anio)),
                "Mes": _mes_numero(fila.get(col_mes)),
                "Conducto": "AGENTE" if nivel == "agente" else None,
                "Promotor": clave,
                "Clave": clave if nivel == "agente" else None,
                "Promotoria": clave,
                "Concepto": CONCEPTO_ANP,
                "Ramo": ramo,
                "Ini_Ren": None,
                "Monto": fila.get(col_monto),
                "Fuente": "ANP",
            }
        )
    return _filas(registros)


def _clave_titulo(titulo):
    texto = _norm_nombre(titulo)
    for sep in (" ", "-", "_", ".", "/"):
        texto = texto.replace(sep, "")
    return texto


def _mapear_titulo_prima(titulo):
    clave = _clave_titulo(titulo)
    for fragmento, ramo, ini in MAPA_PRIMAS:
        if fragmento in clave:
            return ramo, ini
    if "METPLUS" in clave:
        return "GMM", INI_PRIMER
    if "PRIMORDIAL" in clave:
        return "GMM", INI_RENOV if "RENOV" in clave else INI_PRIMER
    if "GMM" in clave:
        return "GMM", INI_RENOV if "RENOV" in clave else INI_PRIMER
    if "VIDA" in clave:
        return "VIDA", INI_RENOV if "RENOV" in clave else INI_PRIMER
    return None


def extraer_primas(ruta, nivel="promotor"):
    nivel = _nivel_figura(nivel)
    if not Path(ruta).exists():
        return pd.DataFrame(columns=COLUMNAS_DATOS)
    wb = load_workbook(ruta, data_only=True, read_only=True)
    if "Bases PP" not in wb.sheetnames:
        wb.close()
        return pd.DataFrame(columns=COLUMNAS_DATOS)
    ws = wb["Bases PP"]
    filas = list(ws.iter_rows(values_only=True))
    wb.close()
    if len(filas) < 3:
        return pd.DataFrame(columns=COLUMNAS_DATOS)
    encabezado = filas[1]
    # Layout Bases PP: [Año][Título/Promotor][Agente][1..12]
    objetivo = "AGENTE" if nivel == "agente" else "PROMOTOR"
    registros = []
    for indice, valor in enumerate(encabezado):
        if _norm_nombre(valor) != objetivo:
            continue
        if nivel == "agente":
            anio = _a_entero(filas[0][indice - 2] if indice >= 2 else None)
            titulo = filas[0][indice - 1] if indice >= 1 else None
            col_meses = indice + 1
        else:
            anio = _a_entero(filas[0][indice - 1] if indice else None)
            titulo = filas[0][indice] if indice < len(filas[0]) else None
            col_meses = indice + 2
        mapeo = _mapear_titulo_prima(titulo or "")
        if not mapeo or anio is None:
            continue
        ramo, ini = mapeo
        meses = {}
        col = col_meses
        while col < len(encabezado):
            mes = _a_entero(encabezado[col])
            if mes is None or not 1 <= mes <= 12:
                break
            meses[col] = mes
            col += 1
        for fila in filas[2:]:
            if indice >= len(fila):
                continue
            clave = _promotor(fila[indice])
            if clave is None:
                continue
            for col_mes, mes in meses.items():
                if col_mes >= len(fila):
                    continue
                registros.append(
                    {
                        "Año": anio,
                        "Mes": mes,
                        "Conducto": "AGENTE" if nivel == "agente" else None,
                        "Promotor": clave,
                        "Clave": clave if nivel == "agente" else None,
                        "Promotoria": clave,
                        "Concepto": CONCEPTO_PRIMA,
                        "Ramo": ramo,
                        "Ini_Ren": ini,
                        "Monto": fila[col_mes],
                        "Fuente": str(titulo).strip() if titulo else "Bases PP",
                    }
                )
    return _filas(registros)


def extraer_paquete(ruta, anio, actualizar_estado=None, avisos=None, nivel="promotor"):
    nivel = _nivel_figura(nivel)
    if not ruta or not Path(ruta).exists():
        return pd.DataFrame(columns=COLUMNAS_DATOS)
    _avisar(actualizar_estado, f"Leyendo {Path(ruta).name}...", 20)
    existente = leer_datos_existente(ruta)
    # Una hoja Datos ya consolidada suele ser de promotor; en modo agente
    # no se reutiliza para no mezclar granos.
    partes = []
    if nivel == "promotor" and not existente.empty:
        partes.append(existente)
    partes.append(extraer_comision_base(ruta, anio, nivel=nivel))
    partes.append(extraer_bonos(ruta, anio, avisos=avisos, nivel=nivel))
    partes.append(extraer_anp(ruta, nivel=nivel, avisos=avisos))
    partes.append(extraer_primas(ruta, nivel=nivel))
    partes = [parte for parte in partes if parte is not None and not parte.empty]
    if not partes:
        return pd.DataFrame(columns=COLUMNAS_DATOS)
    return _completar_columnas(pd.concat(partes, ignore_index=True))


def consolidar_datos(paquetes, actualizar_estado=None, avisos=None, nivel="promotor"):
    nivel = _nivel_figura(nivel)
    partes = []
    for anio, ruta in paquetes:
        if not ruta:
            continue
        partes.append(
            extraer_paquete(
                ruta, anio, actualizar_estado, avisos=avisos, nivel=nivel
            )
        )
    partes = [parte for parte in partes if not parte.empty]
    if not partes:
        return pd.DataFrame(columns=COLUMNAS_DATOS)
    return _completar_columnas(pd.concat(partes, ignore_index=True))
