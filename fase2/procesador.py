from pathlib import Path

import pandas as pd

from fase2.excel_salida import guardar_comision
from fase2.transformaciones import (
    ANIOS_ATRAS_BASE_BONOS,
    BASE_BONOS_ACTUAL,
    BASE_BONOS_ANTERIOR,
    BASE_BONOS_DOS_ANIOS,
    COLUMNA_ANIO_BONO,
    COLUMNA_BASE_BONOS,
    COLUMNA_MES_BONO,
    COLUMNAS_COMISION_BASE,
    NOMBRE_HOJA_BONOS,
    _buscar_columna_opcional,
    conservar_pagos_bonos,
    avisos_cpto_sin_catalogo,
    construir_comision_base,
    construir_pagos_bonos,
    construir_tabla_gmm,
    construir_tabla_vida,
    crear_clasif_map,
    crear_dist_map,
    crear_pfpm_map,
    _norm_nombre,
)
from ingresos.fuentes import _mes_bono, _mes_numero, _parsear_fecha_bono
from servicios.excel import leer_hojas_seleccionadas, obtener_hojas


def _avisar(actualizar_estado, texto, progreso):
    if actualizar_estado:
        actualizar_estado(texto, progreso)


def _es_parquet(ruta):
    return Path(ruta).suffix.lower() == ".parquet"


def leer_reporte(ruta, hojas=None):
    if not ruta:
        raise ValueError("Debe seleccionar el reporte de la fase 1.")
    if _es_parquet(ruta):
        return pd.read_parquet(ruta)
    if not hojas:
        raise ValueError("Debe seleccionar al menos una hoja del reporte.")
    return leer_hojas_seleccionadas(ruta, hojas)


def _hoja_pfpm(hojas):
    if not hojas:
        raise ValueError("Debe seleccionar la hoja PFPM del archivo de catálogos.")
    for hoja in hojas:
        if str(hoja).strip().upper() == "PFPM":
            return hoja
    raise ValueError("Debe seleccionar la hoja PFPM del archivo de catálogos.")


def cargar_pfpm(ruta_catalogos, hojas_catalogos):
    if not ruta_catalogos:
        raise ValueError("Debe seleccionar el archivo de catálogos.")
    hoja = _hoja_pfpm(hojas_catalogos)
    df = leer_hojas_seleccionadas(ruta_catalogos, [hoja])
    df = df.copy()
    df.columns = [str(col).strip().upper() for col in df.columns]
    faltantes = [
        col for col in ("AGENTE_ORIGINAL", "AGENTE_REPORTERIA") if col not in df.columns
    ]
    if faltantes:
        raise ValueError(
            "La hoja PFPM no contiene las columnas obligatorias: "
            + ", ".join(faltantes)
        )
    return crear_pfpm_map(df)


def cargar_distribucion(ruta, hojas):
    if not ruta:
        raise ValueError("Debe seleccionar el archivo Distribución Comercial.")
    if not hojas:
        raise ValueError("Debe seleccionar al menos una hoja de Distribución Comercial.")
    df = leer_hojas_seleccionadas(ruta, hojas)
    return crear_dist_map(df)


def leer_bonos(ruta, hojas, preferir_encabezado=1, etiqueta="Bonos"):
    if not ruta:
        raise ValueError(f"Debe seleccionar el archivo {etiqueta}.")
    if not hojas:
        raise ValueError(f"Debe seleccionar al menos una hoja de {etiqueta}.")
    # Bonos del año actual: encabezados en fila 2. Bases FY ya cruzadas:
    # a menudo vienen con encabezados en fila 1 (como Pagos_de_Bonos).
    orden = [preferir_encabezado] + [
        h for h in (0, 1) if h != preferir_encabezado
    ]
    ultimo = None
    for header in orden:
        df = leer_hojas_seleccionadas(ruta, hojas, header=header)
        ultimo = df
        if _buscar_columna_opcional(df, "Promotoria") is not None:
            return df
    return ultimo


def _mapear_columnas_comision_base(df):
    columnas = {_norm_nombre(col): col for col in df.columns}
    mapeo = {}
    for destino in COLUMNAS_COMISION_BASE:
        origen = columnas.get(_norm_nombre(destino))
        if origen is None:
            return None
        mapeo[destino] = origen
    return df.rename(columns={origen: destino for destino, origen in mapeo.items()})[
        COLUMNAS_COMISION_BASE
    ]


def leer_comision_base_externa(ruta, hojas=None, etiqueta="Base de comisiones FY"):
    if not ruta:
        return None
    try:
        disponibles = obtener_hojas(ruta)
    except Exception as error:
        raise ValueError(
            f"No se pudo leer la {etiqueta}: {error}"
        ) from error
    if not disponibles:
        raise ValueError(f"La {etiqueta} no tiene hojas.")
    if hojas:
        candidatas = [hoja for hoja in hojas if hoja in disponibles]
    else:
        candidatas = [
            hoja
            for hoja in disponibles
            if _norm_nombre(hoja).startswith("COMISION BASE")
            and "ANTERIOR" not in _norm_nombre(hoja)
        ]
        if not candidatas:
            candidatas = list(disponibles)
    bloques = []
    for hoja in candidatas:
        df = pd.read_excel(ruta, sheet_name=hoja)
        if df is None or df.empty:
            continue
        tabla = _mapear_columnas_comision_base(df)
        if tabla is None or tabla.empty:
            continue
        bloques.append(tabla)
    if not bloques:
        raise ValueError(
            f"La {etiqueta} no tiene la hoja "
            "Comision Base (Conducto, Mes, TIPO COMISIÓN, Tipo, PROMOTOR, "
            "CLAVE, COMISION, PROMOTORIA)."
        )
    return pd.concat(bloques, ignore_index=True)


def _anio_base_por_fechas(pagos):
    """Infiere el año FY. Un FY feb→feb tiene muchos pagos ene/feb del año
    siguiente; por eso se priorizan pagos de marzo a diciembre."""
    interior = [
        int(anio)
        for anio, mes in pagos
        if anio is not None and mes is not None and int(mes) >= 3
    ]
    if interior:
        return int(pd.Series(interior).mode().min())
    todos = [int(anio) for anio, _mes in pagos if anio is not None]
    if not todos:
        return None
    # Solo ene/feb: pertenecen al FY del año anterior.
    return int(pd.Series(todos).mode().min()) - 1


def separar_bonos_base(tabla, etiqueta, anio_actual=None):
    """Deja solo los bonos de enero a diciembre del año de esta base.

    El año base sale de anio_actual según la etiqueta (actual / anterior /
    hace dos años). Si no hay anio_actual, se infiere de las fechas (marzo a
    diciembre). Cada pago se asigna al mes anterior; enero y febrero del año
    siguiente van a diciembre del año base.
    """
    trabajo = tabla.copy()
    col_fecha = _buscar_columna_opcional(trabajo, "Fecha")
    col_mes = _buscar_columna_opcional(trabajo, "Mes")
    pagos = []
    for pos in range(len(trabajo)):
        fecha = (
            _parsear_fecha_bono(trabajo.iat[pos, trabajo.columns.get_loc(col_fecha)])
            if col_fecha is not None
            else None
        )
        if fecha is not None:
            pagos.append((int(fecha.year), int(fecha.month)))
            continue
        mes = (
            _mes_numero(trabajo.iat[pos, trabajo.columns.get_loc(col_mes)])
            if col_mes is not None
            else None
        )
        pagos.append((None, mes))

    atras = ANIOS_ATRAS_BASE_BONOS.get(etiqueta)
    if anio_actual is not None and atras is not None:
        anio_base = int(anio_actual) - int(atras)
    else:
        anio_base = _anio_base_por_fechas(pagos)
    trabajo[COLUMNA_BASE_BONOS] = etiqueta
    if anio_base is None:
        trabajo[COLUMNA_ANIO_BONO] = None
        trabajo[COLUMNA_MES_BONO] = None
        return trabajo, None

    anios, meses, conservar = [], [], []
    for anio_pago, mes_pago in pagos:
        if mes_pago is None:
            anios.append(None)
            meses.append(None)
            conservar.append(False)
            continue
        anio, mes = _mes_bono(
            anio_pago if anio_pago is not None else anio_base, mes_pago, anio_base
        )
        anios.append(anio)
        meses.append(mes)
        conservar.append(anio == anio_base)
    trabajo[COLUMNA_ANIO_BONO] = anios
    trabajo[COLUMNA_MES_BONO] = meses
    trabajo = trabajo[conservar].reset_index(drop=True)
    return trabajo, anio_base


def _nombre_hoja_bonos(anio_base, etiqueta):
    if anio_base is not None:
        return f"{NOMBRE_HOJA_BONOS} {anio_base}"
    sufijos = {
        BASE_BONOS_ACTUAL: "",
        BASE_BONOS_ANTERIOR: " Anterior",
        BASE_BONOS_DOS_ANIOS: " Hace dos años",
    }
    return NOMBRE_HOJA_BONOS + sufijos.get(etiqueta, "")


def cargar_clasificaciones(ruta, hojas):
    if not ruta:
        raise ValueError("Debe seleccionar el Catálogo de clasificaciones.")
    if not hojas:
        raise ValueError(
            "Debe seleccionar las hojas VIDA y GMM del Catálogo de clasificaciones."
        )
    df = leer_hojas_seleccionadas(ruta, hojas)
    return crear_clasif_map(df)


def generar_comision_fase2(
    ruta_vida,
    hojas_vida,
    ruta_gmm,
    hojas_gmm,
    ruta_dist,
    hojas_dist,
    ruta_catalogos,
    hojas_catalogos,
    ruta_bonos,
    hojas_bonos,
    ruta_clasif,
    hojas_clasif,
    combinaciones=None,
    actualizar_estado=None,
    ruta_salida="Comision.xlsx",
    ruta_bonos_anterior=None,
    hojas_bonos_anterior=None,
    ruta_comision_anterior=None,
    hojas_comision_anterior=None,
    ruta_bonos_dos_anios=None,
    hojas_bonos_dos_anios=None,
    ruta_comision_dos_anios=None,
    hojas_comision_dos_anios=None,
    anio_actual=None,
):
    _avisar(actualizar_estado, "Leyendo Reporte VIDA Final...", 6)
    df_vida = leer_reporte(ruta_vida, hojas_vida)
    _avisar(actualizar_estado, "Leyendo Reporte GMM Final...", 14)
    df_gmm = leer_reporte(ruta_gmm, hojas_gmm)
    _avisar(actualizar_estado, "Leyendo Distribución Comercial...", 24)
    dist_map = cargar_distribucion(ruta_dist, hojas_dist)
    _avisar(actualizar_estado, "Leyendo catálogo PFPM...", 32)
    pfpm_map = cargar_pfpm(ruta_catalogos, hojas_catalogos)
    _avisar(actualizar_estado, "Leyendo archivo Bonos...", 42)
    df_bonos = leer_bonos(ruta_bonos, hojas_bonos, etiqueta="Bonos")
    df_bonos_anterior = None
    if ruta_bonos_anterior:
        _avisar(actualizar_estado, "Leyendo Bonos FY del año anterior...", 47)
        df_bonos_anterior = leer_bonos(
            ruta_bonos_anterior,
            hojas_bonos_anterior,
            preferir_encabezado=0,
            etiqueta="Bonos FY del año anterior",
        )
    df_bonos_dos = None
    if ruta_bonos_dos_anios:
        _avisar(actualizar_estado, "Leyendo Bonos FY de hace dos años...", 49)
        df_bonos_dos = leer_bonos(
            ruta_bonos_dos_anios,
            hojas_bonos_dos_anios,
            preferir_encabezado=0,
            etiqueta="Bonos FY de hace dos años",
        )
    _avisar(actualizar_estado, "Leyendo Catálogo de clasificaciones...", 52)
    clasif_map = cargar_clasificaciones(ruta_clasif, hojas_clasif)

    _avisar(actualizar_estado, "Construyendo tabla VIDA...", 62)
    tabla_vida = construir_tabla_vida(df_vida, dist_map, pfpm_map)
    _avisar(actualizar_estado, "Construyendo tabla GMM...", 72)
    tabla_gmm = construir_tabla_gmm(df_gmm, dist_map, pfpm_map)
    _avisar(actualizar_estado, "Construyendo Comisión Base...", 78)
    tabla_base = construir_comision_base(df_vida, df_gmm, dist_map, pfpm_map)
    tabla_base_anterior = None
    if ruta_comision_anterior:
        _avisar(actualizar_estado, "Leyendo Comision Base FY del año anterior...", 81)
        tabla_base_anterior = leer_comision_base_externa(
            ruta_comision_anterior,
            hojas_comision_anterior,
            etiqueta="Base de comisiones FY del año anterior",
        )
    tabla_base_dos = None
    if ruta_comision_dos_anios:
        _avisar(actualizar_estado, "Leyendo Comision Base FY de hace dos años...", 82)
        tabla_base_dos = leer_comision_base_externa(
            ruta_comision_dos_anios,
            hojas_comision_dos_anios,
            etiqueta="Base de comisiones FY de hace dos años",
        )
    _avisar(actualizar_estado, "Procesando Pagos de Bonos...", 84)
    hojas_bonos = []
    avisos = []
    for df_origen, etiqueta in (
        (df_bonos, BASE_BONOS_ACTUAL),
        (df_bonos_anterior, BASE_BONOS_ANTERIOR),
        (df_bonos_dos, BASE_BONOS_DOS_ANIOS),
    ):
        if df_origen is None or (df_origen.empty and etiqueta != BASE_BONOS_ACTUAL):
            continue
        # Año actual: cruza Dist/PFPM/clasif. FY 2024/2025: ya vienen cruzados
        # hasta Ramo; se copian tal cual y solo se calcula Nueva clasif (+ mes).
        if etiqueta == BASE_BONOS_ACTUAL:
            tabla = construir_pagos_bonos(
                df_origen, dist_map, pfpm_map, clasif_map
            )
        else:
            tabla = conservar_pagos_bonos(df_origen)
        tabla, anio_base = separar_bonos_base(
            tabla, etiqueta, anio_actual=anio_actual
        )
        avisos.extend(avisos_cpto_sin_catalogo(tabla))
        hojas_bonos.append((_nombre_hoja_bonos(anio_base, etiqueta), tabla))
    tabla_bonos = hojas_bonos

    _avisar(actualizar_estado, "Generando Comision.xlsx...", 93)
    ruta = guardar_comision(
        tabla_vida,
        tabla_gmm,
        tabla_bonos,
        ruta_salida,
        combinaciones=combinaciones,
        df_base=tabla_base,
        df_base_anterior=tabla_base_anterior,
        df_base_dos_anios=tabla_base_dos,
    ) 
    _avisar(actualizar_estado, "Fase 2 generada", 100)
    print(
        f"VIDA filas: {len(tabla_vida):,} | GMM filas: {len(tabla_gmm):,} | "
        + " | ".join(f"{nombre}: {len(tabla):,}" for nombre, tabla in tabla_bonos)
    )
    print(f"Archivo generado: {ruta}")
    return ruta, avisos
