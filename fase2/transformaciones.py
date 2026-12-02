import pandas as pd

VALOR_NA = "N/A"

# Origen de cada fila de Pagos_de_Bonos y cuántos años antes del actual es su base.
COLUMNA_BASE_BONOS = "Base bonos"
BASE_BONOS_ACTUAL = "Año actual"
BASE_BONOS_ANTERIOR = "FY año anterior"
BASE_BONOS_DOS_ANIOS = "FY hace dos años"
ANIOS_ATRAS_BASE_BONOS = {
    BASE_BONOS_ACTUAL: 0,
    BASE_BONOS_ANTERIOR: 1,
    BASE_BONOS_DOS_ANIOS: 2,
}
# Año y mes de venta ya asignados (pago desfasado un mes; ene/feb del año
# siguiente van a diciembre de la base).
COLUMNA_ANIO_BONO = "Año bono"
COLUMNA_MES_BONO = "Mes bono"
NOMBRE_HOJA_BONOS = "Pagos_de_Bonos"

COL_CLAVE = "CLAVE CON CAMBIO DE PF A PM"
COL_PROMOTORIA = "PROMOTORIA"
COL_COMISION = "COMISION"
COL_TIPO_COM = "TIPO COMISIÓN"
COL_ROL = "COMO PROMOTOR / AGENTE"
COL_TIPO_PROD = "Tipo"
COL_MES = "MES"

ROLES_AGENTE = {"AGENTE", "AGENTES"}
ROLES_PROMOTOR = {"PROMOTOR"}
ROLES_IGNORAR = {"CLAVES DIRECTAS"}

TIPO_1ER = "1ER. AÑO"
TIPO_OTROS = "OTROS CONCEPTOS"
TIPO_RENOV = "RENOVACIÓN"

TIPOS_VIDA_AGENTE = (TIPO_1ER, TIPO_OTROS, TIPO_RENOV)
TIPOS_VIDA_PROMOTOR = (TIPO_1ER, TIPO_RENOV)
TIPOS_GMM_AGENTE = (TIPO_1ER, TIPO_OTROS, TIPO_RENOV)
TIPOS_GMM_PROMOTOR = (TIPO_1ER, TIPO_OTROS, TIPO_RENOV)

COLUMNAS_VIDA = [
    "prom",
    "Promotor",
    "Clave con PF",
    "AGENTE_1ER_META",
    "AGENTE_1ER_VIDA",
    "AGENTE_1ER_TOTAL",
    "AGENTE_OTROS_META",
    "AGENTE_OTROS_VIDA",
    "AGENTE_OTROS_TOTAL",
    "AGENTE_REN_META",
    "AGENTE_REN_VIDA",
    "AGENTE_REN_TOTAL",
    "AGENTE_TOTAL",
    "PROMOTOR_1ER_META",
    "PROMOTOR_1ER_VIDA",
    "PROMOTOR_1ER_TOTAL",
    "PROMOTOR_REN_META",
    "PROMOTOR_REN_VIDA",
    "PROMOTOR_REN_TOTAL",
    "PROMOTOR_TOTAL",
    "TOTAL_GENERAL",
]

COLUMNAS_GMM = [
    "prom",
    "Promotor",
    "Clave con PF a PM",
    "AGENTE_1ER",
    "AGENTE_OTROS",
    "AGENTE_REN",
    "AGENTE_TOTAL",
    "PROMOTOR_1ER",
    "PROMOTOR_OTROS",
    "PROMOTOR_REN",
    "PROMOTOR_TOTAL",
    "TOTAL_GENERAL",
]

COLUMNAS_COMISION_BASE = [
    "Conducto",
    "Mes",
    "TIPO COMISIÓN",
    "Tipo",
    "PROMOTOR",
    "CLAVE",
    "COMISION",
    "PROMOTORIA",
]


def _a_entero(valor):
    try:
        return int(float(str(valor).strip()))
    except (TypeError, ValueError):
        return None


def _es_vacio(valor):
    if valor is None:
        return True
    try:
        if pd.isna(valor):
            return True
    except (TypeError, ValueError):
        pass
    texto = str(valor).strip()
    return texto == "" or texto.upper() in {"NAN", "NONE", "NAT", "N/A"}


def _con_na(valor):
    return VALOR_NA if _es_vacio(valor) else valor


def _con_dimension_na(valores):
    valores = tuple(valores)
    if VALOR_NA in valores:
        return valores
    return valores + (VALOR_NA,)


def crear_pfpm_map(df_pfpm):
    mapa = {}
    for original, reporteria in zip(
        df_pfpm["AGENTE_ORIGINAL"], df_pfpm["AGENTE_REPORTERIA"]
    ):
        clave = _a_entero(original)
        valor = _a_entero(reporteria)
        if clave is not None and valor is not None:
            mapa[clave] = valor
    return mapa


REGIONES_DIST = {"CENTRO", "METRO", "NORTE", "SUR"}


def _es_region_dist(valor):
    texto = _norm_nombre(valor)
    if texto in REGIONES_DIST:
        return True
    partes = (
        texto.replace(",", " ")
        .replace("-", " ")
        .replace("/", " ")
        .split()
    )
    return any(parte in REGIONES_DIST for parte in partes)


def crear_dist_map(df_dist):
    if df_dist.shape[1] < 2:
        raise ValueError(
            "Distribución Comercial debe tener al menos dos columnas (A y B)."
        )
    tiene_c = df_dist.shape[1] >= 3
    preferido = {}
    fallback = {}
    for indice in range(len(df_dist)):
        clave = _a_entero(df_dist.iloc[indice, 0])
        if clave is None:
            continue
        destino = df_dist.iloc[indice, 1]
        valor = _a_entero(destino)
        valor = valor if valor is not None else destino
        if tiene_c and _es_region_dist(df_dist.iloc[indice, 2]):
            if clave not in preferido:
                preferido[clave] = valor
        else:
            fallback[clave] = valor
    mapa = dict(fallback)
    mapa.update(preferido)
    return mapa


def resolver_prom(promotoria, dist_map, pfpm_map):
    clave = _a_entero(promotoria)
    if clave is None or clave not in dist_map:
        return None
    dist_val = dist_map[clave]
    dist_int = _a_entero(dist_val)
    if dist_int is not None and dist_int in pfpm_map:
        return pfpm_map[dist_int]
    return dist_val


def _normalizar_rol(valor):
    texto = str(valor).strip().upper()
    if texto in ROLES_IGNORAR:
        return None
    if texto in ROLES_AGENTE:
        return "AGENTE"
    if texto in ROLES_PROMOTOR:
        return "PROMOTOR"
    return None


def _normalizar_tipo_com(valor):
    texto = (
        str(valor)
        .strip()
        .upper()
        .replace("Á", "A")
        .replace("É", "E")
        .replace("Í", "I")
        .replace("Ó", "O")
        .replace("Ú", "U")
    )
    if "1ER" in texto or "PRIMER" in texto:
        return TIPO_1ER
    if "OTRO" in texto:
        return TIPO_OTROS
    if "RENOV" in texto:
        return TIPO_RENOV
    return None


def _producto(valor):
    if "METALIFE" in str(valor).upper():
        return "META"
    return "VIDA"


def _clave_grupo(valor):
    entero = _a_entero(valor)
    return entero if entero is not None else str(valor).strip()


def _mes_texto(valor):
    if _es_vacio(valor):
        return ""
    return str(valor).strip().upper()


def _preparar_base(df, con_producto=False):
    faltantes = [
        col
        for col in (COL_CLAVE, COL_PROMOTORIA, COL_COMISION, COL_TIPO_COM, COL_ROL)
        if col not in df.columns
    ]
    if con_producto and COL_TIPO_PROD not in df.columns:
        faltantes.append(COL_TIPO_PROD)
    if faltantes:
        raise ValueError(
            "El reporte no contiene las columnas obligatorias: "
            + ", ".join(faltantes)
        )

    salida = pd.DataFrame()
    salida["PROMOTORIA"] = df[COL_PROMOTORIA].map(_clave_grupo)
    salida["CLAVE"] = df[COL_CLAVE].map(_clave_grupo)
    salida["COMISION"] = pd.to_numeric(df[COL_COMISION], errors="coerce").fillna(0)
    salida["ROL"] = df[COL_ROL].map(_normalizar_rol)
    salida["TIPO_COM"] = df[COL_TIPO_COM].map(_normalizar_tipo_com)
    if COL_MES in df.columns:
        salida["MES"] = df[COL_MES].map(_mes_texto)
    else:
        salida["MES"] = ""
    if con_producto:
        salida["PRODUCTO"] = df[COL_TIPO_PROD].map(_producto)
    salida = salida[salida["ROL"].notna() & salida["TIPO_COM"].notna()].copy()
    salida = salida[
        salida["PROMOTORIA"].astype(str).str.strip().ne("")
        & salida["CLAVE"].astype(str).str.strip().ne("")
    ]
    return salida


def _sumas_vida(base):
    agrupado = (
        base.groupby(
            ["PROMOTORIA", "CLAVE", "ROL", "TIPO_COM", "PRODUCTO"],
            dropna=False,
        )["COMISION"]
        .sum()
    )
    return agrupado


def _sumas_gmm(base):
    return (
        base.groupby(
            ["PROMOTORIA", "CLAVE", "ROL", "TIPO_COM"],
            dropna=False,
        )["COMISION"]
        .sum()
    )


def _pares(base):
    pares = (
        base[["PROMOTORIA", "CLAVE"]]
        .drop_duplicates()
        .sort_values(["PROMOTORIA", "CLAVE"])
    )
    return list(pares.itertuples(index=False, name=None))


def construir_tabla_vida(df, dist_map, pfpm_map):
    base = _preparar_base(df, con_producto=True)
    sumas = _sumas_vida(base)
    filas = []
    for promotoria, clave in _pares(base):
        def monto(rol, tipo, producto):
            clave_suma = (promotoria, clave, rol, tipo, producto)
            if clave_suma in sumas.index:
                return float(sumas.loc[clave_suma])
            return 0.0

        def trio(rol, tipo):
            meta = monto(rol, tipo, "META")
            vida = monto(rol, tipo, "VIDA")
            return meta, vida, meta + vida

        a1_m, a1_v, a1_t = trio("AGENTE", TIPO_1ER)
        ao_m, ao_v, ao_t = trio("AGENTE", TIPO_OTROS)
        ar_m, ar_v, ar_t = trio("AGENTE", TIPO_RENOV)
        agente_total = a1_t + ao_t + ar_t

        p1_m, p1_v, p1_t = trio("PROMOTOR", TIPO_1ER)
        pr_m, pr_v, pr_t = trio("PROMOTOR", TIPO_RENOV)
        promotor_total = p1_t + pr_t

        filas.append(
            {
                "prom": resolver_prom(promotoria, dist_map, pfpm_map),
                "Promotor": promotoria,
                "Clave con PF": clave,
                "AGENTE_1ER_META": a1_m,
                "AGENTE_1ER_VIDA": a1_v,
                "AGENTE_1ER_TOTAL": a1_t,
                "AGENTE_OTROS_META": ao_m,
                "AGENTE_OTROS_VIDA": ao_v,
                "AGENTE_OTROS_TOTAL": ao_t,
                "AGENTE_REN_META": ar_m,
                "AGENTE_REN_VIDA": ar_v,
                "AGENTE_REN_TOTAL": ar_t,
                "AGENTE_TOTAL": agente_total,
                "PROMOTOR_1ER_META": p1_m,
                "PROMOTOR_1ER_VIDA": p1_v,
                "PROMOTOR_1ER_TOTAL": p1_t,
                "PROMOTOR_REN_META": pr_m,
                "PROMOTOR_REN_VIDA": pr_v,
                "PROMOTOR_REN_TOTAL": pr_t,
                "PROMOTOR_TOTAL": promotor_total,
                "TOTAL_GENERAL": agente_total + promotor_total,
            }
        )

    if not filas:
        return pd.DataFrame(columns=COLUMNAS_VIDA)
    return pd.DataFrame(filas)[COLUMNAS_VIDA]


def construir_tabla_gmm(df, dist_map, pfpm_map):
    base = _preparar_base(df, con_producto=False)
    sumas = _sumas_gmm(base)
    filas = []
    for promotoria, clave in _pares(base):
        def monto(rol, tipo):
            clave_suma = (promotoria, clave, rol, tipo)
            if clave_suma in sumas.index:
                return float(sumas.loc[clave_suma])
            return 0.0

        a1 = monto("AGENTE", TIPO_1ER)
        ao = monto("AGENTE", TIPO_OTROS)
        ar = monto("AGENTE", TIPO_RENOV)
        agente_total = a1 + ao + ar
        p1 = monto("PROMOTOR", TIPO_1ER)
        po = monto("PROMOTOR", TIPO_OTROS)
        pr = monto("PROMOTOR", TIPO_RENOV)
        promotor_total = p1 + po + pr
        filas.append(
            {
                "prom": resolver_prom(promotoria, dist_map, pfpm_map),
                "Promotor": promotoria,
                "Clave con PF a PM": clave,
                "AGENTE_1ER": a1,
                "AGENTE_OTROS": ao,
                "AGENTE_REN": ar,
                "AGENTE_TOTAL": agente_total,
                "PROMOTOR_1ER": p1,
                "PROMOTOR_OTROS": po,
                "PROMOTOR_REN": pr,
                "PROMOTOR_TOTAL": promotor_total,
                "TOTAL_GENERAL": agente_total + promotor_total,
            }
        )

    if not filas:
        return pd.DataFrame(columns=COLUMNAS_GMM)
    return pd.DataFrame(filas)[COLUMNAS_GMM]


def construir_comision_base(df_vida, df_gmm, dist_map, pfpm_map):
    partes = []
    for df, tipo in ((df_vida, "VIDA"), (df_gmm, "GMM")):
        if df is None or df.empty:
            continue
        base = _preparar_base(df, con_producto=tipo == "VIDA")
        if base.empty:
            continue
        partes.append(
            pd.DataFrame(
                {
                    "Conducto": base["ROL"],
                    "Mes": base["MES"],
                    "TIPO COMISIÓN": base["TIPO_COM"],
                    "Tipo": tipo,
                    "PROMOTOR": base["PROMOTORIA"],
                    "CLAVE": base["CLAVE"],
                    "COMISION": base["COMISION"],
                    "PROMOTORIA": [
                        resolver_prom(promotoria, dist_map, pfpm_map)
                        for promotoria in base["PROMOTORIA"]
                    ],
                }
            )
        )
    if not partes:
        return pd.DataFrame(columns=COLUMNAS_COMISION_BASE)
    tabla = pd.concat(partes, ignore_index=True)
    claves = [
        "Conducto",
        "Mes",
        "TIPO COMISIÓN",
        "Tipo",
        "PROMOTOR",
        "CLAVE",
        "PROMOTORIA",
    ]
    return (
        tabla.groupby(claves, dropna=False, as_index=False)["COMISION"]
        .sum()
        .sort_values(["Mes", "CLAVE"], kind="mergesort")
        .reset_index(drop=True)[COLUMNAS_COMISION_BASE]
    )


def _norm_nombre(valor):
    return (
        str(valor)
        .strip()
        .upper()
        .replace("Á", "A")
        .replace("É", "E")
        .replace("Í", "I")
        .replace("Ó", "O")
        .replace("Ú", "U")
        .replace("Ñ", "N")
    )


def _buscar_columna(df, nombre, origen="Bonos"):
    objetivo = _norm_nombre(nombre)
    for col in df.columns:
        if _norm_nombre(col) == objetivo:
            return col
    raise ValueError(f"El archivo {origen} no contiene la columna '{nombre}'.")


def _buscar_columna_opcional(df, nombre):
    objetivo = _norm_nombre(nombre)
    for col in df.columns:
        if _norm_nombre(col) == objetivo:
            return col
    return None


def _buscar_columna_partes(df, *partes):
    objetivos = [_norm_nombre(parte).replace(".", "") for parte in partes]
    for col in df.columns:
        texto = _norm_nombre(col).replace(".", "").replace(" ", "")
        if all(parte.replace(" ", "") in texto for parte in objetivos):
            return col
    return None


def clasificar_nueva_clasif(ini_ren, desc_cpto):
    concepto = _ini_ren_resumen(ini_ren)
    if concepto in INI_APOYO_COMERCIAL:
        return CLASIF_APOYO
    if concepto == "Primer Año":
        desc = _norm_nombre(desc_cpto).replace("É", "E")
        if desc.startswith(PREFIJO_CONVENIO):
            return CLASIF_CONVENIO
    return CLASIF_BONO


def _clave_cc(valor):
    entero = _a_entero(valor)
    if entero is not None:
        return entero
    texto = str(valor).strip()
    if not texto or texto.upper() in {"NAN", "NONE", "NAT"}:
        return None
    return texto


def crear_clasif_map(df):
    col_cc = _buscar_columna(df, "CC", origen="Catálogo de clasificaciones")
    col_figura = _buscar_columna(df, "FIGURA", origen="Catálogo de clasificaciones")
    col_ini = _buscar_columna(df, "Ini_Ren", origen="Catálogo de clasificaciones")
    col_ramo = _buscar_columna(df, "Ramo", origen="Catálogo de clasificaciones")
    mapa = {}
    for _, fila in df.iterrows():
        clave = _clave_cc(fila[col_cc])
        if clave is None or clave in mapa:
            continue
        figura = fila[col_figura]
        ini_ren = fila[col_ini]
        ramo = fila[col_ramo]
        registro = {
            "FIGURA": None if pd.isna(figura) else figura,
            "INI_REN": None if pd.isna(ini_ren) else ini_ren,
            "RAMO": None if pd.isna(ramo) else ramo,
        }
        mapa[clave] = registro
        entero = _a_entero(clave)
        if entero is not None and entero not in mapa:
            mapa[entero] = registro
        texto = str(clave).strip()
        if texto not in mapa:
            mapa[texto] = registro
    return mapa


def _lookup_clasif(valor, clasif_map, campo):
    clave = _clave_cc(valor)
    if clave is None:
        return None
    registro = clasif_map.get(clave)
    if registro is None:
        entero = _a_entero(valor)
        registro = clasif_map.get(entero) if entero is not None else None
    if registro is None:
        return None
    return registro.get(campo)


def _es_nombre_ramo_bonos(nombre):
    compacto = (
        _norm_nombre(nombre)
        .replace(".", "")
        .replace(" ", "")
        .replace("_", "")
    )
    if compacto in {"RAMO", "RAMOCLASIF"}:
        return True
    # pandas renombra el 2.º Ramo como Ramo.1 / Ramo.2
    return compacto.startswith("RAMO") and compacto[4:].isdigit()


def _columna_ramo_bonos(df):
    """Prefiere Ramo_clasif; si hay varios 'Ramo', usa el último (columna X)."""
    col_clasif = None
    col_ramo = None
    for col in df.columns:
        compacto = (
            _norm_nombre(col)
            .replace(".", "")
            .replace(" ", "")
            .replace("_", "")
        )
        if compacto == "RAMOCLASIF":
            col_clasif = col
        elif _es_nombre_ramo_bonos(col):
            col_ramo = col
    return col_clasif or col_ramo


def _recortar_hasta_ramo(df):
    """Deja la tabla hasta la columna Ramo (X) y quita resúmenes a la derecha."""
    col_ramo = _columna_ramo_bonos(df)
    if col_ramo is None:
        return df
    indice = list(df.columns).index(col_ramo)
    return df.iloc[:, : indice + 1].copy()


def _agregar_nueva_clasif(salida):
    col_ini = _buscar_columna_opcional(salida, "Ini_Ren")
    if col_ini is None:
        raise ValueError(
            "La base de bonos FY debe traer la columna Ini_Ren "
            "(ya cruzada hasta Ramo)."
        )
    col_desc = _buscar_columna_partes(salida, "Desc", "Cpto") or _buscar_columna_opcional(
        salida, "DESCCONCEPTO"
    )
    if col_desc is None:
        desc = pd.Series([""] * len(salida), index=salida.index)
    else:
        desc = salida[col_desc]
    salida["Nueva clasif"] = [
        clasificar_nueva_clasif(ini, texto)
        for ini, texto in zip(salida[col_ini], desc)
    ]
    return salida


def conservar_pagos_bonos(df):
    """Copia una base FY tal cual (ya cruzada hasta Ramo).

    No vuelve a pasar Dist ni PFPM: Promotoria, Prima, Póliza, Prom_Agte,
    Ini_Ren y Ramo se conservan como vienen. Si el archivo ya trae
    «Nueva clasif» (aunque esté a la derecha de Ramo), se respeta;
    si no, se calcula.
    """
    if df is None or df.empty:
        return df.copy() if df is not None else pd.DataFrame()
    col_nueva = _buscar_columna_opcional(df, "Nueva clasif")
    nueva_vals = df[col_nueva].copy() if col_nueva is not None else None
    salida = _recortar_hasta_ramo(df)
    for nombre in ("Promotoria", "Prima", "Póliza", "Agente", "Cpto", "Prom_Agte"):
        _buscar_columna(salida, nombre, origen="Bonos FY")
    col_ramo = _columna_ramo_bonos(salida)
    if col_ramo is None:
        raise ValueError(
            "La base de bonos FY debe traer la columna Ramo "
            "(ya cruzada; normalmente la columna X)."
        )
    if col_ramo != "Ramo_clasif":
        salida["Ramo_clasif"] = salida[col_ramo]
    if nueva_vals is not None:
        salida["Nueva clasif"] = list(nueva_vals)
        return salida
    return _agregar_nueva_clasif(salida)


def construir_pagos_bonos(df, dist_map, pfpm_map, clasif_map):
    salida = df.copy()
    col_prom = _buscar_columna(salida, "Promotoria")
    col_prima = _buscar_columna(salida, "Prima")
    col_poliza = _buscar_columna(salida, "Póliza")
    col_cpto = _buscar_columna(salida, "Cpto")
    col_agente = _buscar_columna(salida, "Agente")
    original_prom = salida[col_prom].copy()

    def lookup_dist(valor):
        clave = _a_entero(valor)
        if clave is None or clave not in dist_map:
            return VALOR_NA
        return dist_map[clave]

    def lookup_pfpm(valor):
        if _es_vacio(valor) or valor == VALOR_NA:
            return VALOR_NA
        clave = _a_entero(valor)
        if clave is not None and clave in pfpm_map:
            return pfpm_map[clave]
        return valor

    polizas = original_prom.map(lookup_dist)
    salida[col_prima] = original_prom.map(_con_na)
    salida[col_poliza] = polizas
    salida[col_prom] = polizas.map(lookup_pfpm)
    salida[col_agente] = salida[col_agente].map(_con_na)
    salida["Prom_Agte"] = salida[col_cpto].map(
        lambda valor: _con_na(_lookup_clasif(valor, clasif_map, "FIGURA"))
    )
    salida["Ini_Ren"] = salida[col_cpto].map(
        lambda valor: _con_na(_lookup_clasif(valor, clasif_map, "INI_REN"))
    )
    salida["Ramo_clasif"] = salida[col_cpto].map(
        lambda valor: _con_na(_lookup_clasif(valor, clasif_map, "RAMO"))
    )
    return _agregar_nueva_clasif(salida)


def _valor_texto_aviso(valor):
    if valor is None:
        return ""
    try:
        if pd.isna(valor):
            return ""
    except (TypeError, ValueError):
        pass
    if isinstance(valor, pd.Timestamp):
        if pd.isna(valor):
            return ""
        return valor.strftime("%d/%m/%Y")
    return str(valor).strip()


def fila_aviso_bonos(df, pos):
    campos = []
    cpto = None
    for indice, nombre in enumerate(df.columns):
        valor = df.iat[pos, indice] if indice < df.shape[1] else None
        campos.append((str(nombre), valor))
        if _norm_nombre(nombre) == "CPTO":
            cpto = valor
    return {"cpto": cpto, "campos": campos}


def avisos_cpto_sin_catalogo(df):
    if df is None or df.empty or "Prom_Agte" not in df.columns:
        return []
    idx_figura = list(df.columns).index("Prom_Agte")
    avisos = []
    for pos in range(len(df)):
        if _figura_resumen(df.iat[pos, idx_figura]) is not None:
            continue
        avisos.append(fila_aviso_bonos(df, pos))
    return avisos


def texto_aviso_cpto_sin_catalogo(avisos):
    if not avisos:
        return ""
    grupos = []
    vistos = {}
    for aviso in avisos:
        clave = _clave_cc(aviso.get("cpto"))
        if clave is None:
            clave = _valor_texto_aviso(aviso.get("cpto")) or "(sin Cpto)"
        if clave not in vistos:
            vistos[clave] = len(grupos)
            grupos.append(
                {
                    "cpto": aviso.get("cpto"),
                    "cantidad": 0,
                    "campos": aviso.get("campos") or [],
                }
            )
        grupos[vistos[clave]]["cantidad"] += 1
    lineas = [
        "Estos conceptos no están en el Catálogo de clasificaciones "
        "(o no tienen FIGURA). No se tomaron como PROMOTOR.",
        "Agregue el CC en el catálogo con FIGURA, Ini_Ren y Ramo.",
        "",
    ]
    for grupo in grupos:
        cpto = _valor_texto_aviso(grupo["cpto"]) or "(sin Cpto)"
        extra = (
            f"  ({grupo['cantidad']} pagos con este Cpto)"
            if grupo["cantidad"] > 1
            else ""
        )
        lineas.append(f"Cpto: {cpto}{extra}")
        for nombre, valor in grupo["campos"]:
            lineas.append(f"  {nombre}: {_valor_texto_aviso(valor) or '(vacío)'}")
        lineas.append("")
    return "\n".join(lineas).strip()


CONCEPTOS_AGENTE = (
    "Arranque",
    "Campaña",
    "Conservación",
    "Incentivo",
    "Primer Año",
)
CONCEPTOS_AGENTE_CVD = ("Conservación", "Primer Año")
CONCEPTOS_PROMOTOR = (
    "Apoyo",
    "Campaña",
    "Conservación",
    "Oficina",
    "Primer Año",
)
ALIAS_INI_REN = {
    "ARRANQUE": "Arranque",
    "CAMPANA": "Campaña",
    "CONSERVACION": "Conservación",
    "RENOVACION": "Conservación",
    "RENOV": "Conservación",
    "INCENTIVO": "Incentivo",
    "PRIMER ANO": "Primer Año",
    "1ER ANO": "Primer Año",
    "1ER. ANO": "Primer Año",
    "APOYO": "Apoyo",
    "OFICINA": "Oficina",
}

INI_APOYO_COMERCIAL = {
    "Apoyo",
    "Arranque",
    "Campaña",
    "Incentivo",
    "Oficina",
}
PREFIJO_CONVENIO = "COMPENSACION EXTRAORDINARIA"
CLASIF_APOYO = "Apoyo Comercial"
CLASIF_CONVENIO = "Convenios"
CLASIF_BONO = "Bonos"


def _figura_resumen(valor):
    texto = _norm_nombre(valor)
    if "CVD" in texto:
        return "AGENTE CVD"
    if texto == "PROMOTOR" or texto.startswith("PROMOTOR"):
        return "PROMOTOR"
    if texto == "AGENTE" or texto.startswith("AGENTE"):
        return "AGENTE"
    return None


def _ini_ren_resumen(valor):
    texto = _norm_nombre(valor)
    return ALIAS_INI_REN.get(texto)


def _ramo_resumen(valor):
    entero = _a_entero(valor)
    if entero == 101:
        return "VIDA"
    if entero == 300:
        return "GMM"
    texto = _norm_nombre(valor)
    if "GMM" in texto:
        return "GMM"
    if "VIDA" in texto:
        return "VIDA"
    return None


def _monto_resumen(sumas, figura, concepto, ramo):
    clave = (figura, concepto, ramo)
    if clave in sumas.index:
        return float(sumas.loc[clave])
    return 0.0


def _fila_resumen(etiqueta, vida, gmm, seccion=False):
    return {
        "etiqueta": etiqueta,
        "seccion": seccion,
        "vida": vida,
        "gmm": gmm,
        "total": vida + gmm,
    }


def construir_tabla_principal_bonos(df):
    col_importe = _buscar_columna(df, "Importe")
    base = pd.DataFrame(
        {
            "FIGURA": df["Prom_Agte"].map(_figura_resumen),
            "CONCEPTO": df["Ini_Ren"].map(_ini_ren_resumen),
            "RAMO": df["Ramo_clasif"].map(_ramo_resumen),
            "IMPORTE": pd.to_numeric(df[col_importe], errors="coerce").fillna(0),
        }
    )
    base["FIGURA"] = base["FIGURA"].map(_con_na)
    base["CONCEPTO"] = base["CONCEPTO"].map(_con_na)
    base["RAMO"] = base["RAMO"].map(_con_na)
    if base.empty:
        sumas = pd.Series(dtype=float)
    else:
        sumas = base.groupby(
            ["FIGURA", "CONCEPTO", "RAMO"], dropna=False
        )["IMPORTE"].sum()

    filas = []
    bloques = (
        ("AGENTE", CONCEPTOS_AGENTE),
        ("AGENTE CVD", CONCEPTOS_AGENTE_CVD),
        ("PROMOTOR", CONCEPTOS_PROMOTOR),
    )
    contadas = {
        (figura, concepto, ramo)
        for figura, conceptos in bloques
        for concepto in conceptos
        for ramo in ("VIDA", "GMM")
    }
    total_vida = 0.0
    total_gmm = 0.0
    for figura, conceptos in bloques:
        sub_vida = 0.0
        sub_gmm = 0.0
        hijas = []
        for concepto in conceptos:
            vida = _monto_resumen(sumas, figura, concepto, "VIDA")
            gmm = _monto_resumen(sumas, figura, concepto, "GMM")
            sub_vida += vida
            sub_gmm += gmm
            hijas.append(_fila_resumen(concepto, vida, gmm))
        filas.append(_fila_resumen(figura, sub_vida, sub_gmm, seccion=True))
        filas.extend(hijas)
        total_vida += sub_vida
        total_gmm += sub_gmm
    na_vida = 0.0
    na_gmm = 0.0
    if not sumas.empty:
        for clave, monto in sumas.items():
            if clave in contadas:
                continue
            if clave[2] == "GMM":
                na_gmm += float(monto)
            else:
                na_vida += float(monto)
    if na_vida or na_gmm:
        filas.append(_fila_resumen(VALOR_NA, na_vida, na_gmm, seccion=True))
        total_vida += na_vida
        total_gmm += na_gmm
    filas.append(
        _fila_resumen("Total General", total_vida, total_gmm, seccion=True)
    )
    return filas


RAMOS2_DETALLE = ("1Vida", "2GMM")
FIGURAS_DETALLE = ("PROMOTOR", "AGENTE", "AGENTE CVD")
CONCEPTOS_DETALLE = (
    "Primer Año",
    "Conservación",
    "Campaña",
    "Apoyo",
    "Oficina",
    "Arranque",
    "Incentivo",
)


def _ramo2_etiqueta(valor):
    ramo = _ramo_resumen(valor)
    if ramo == "VIDA":
        return "1Vida"
    if ramo == "GMM":
        return "2GMM"
    return None


def _clave_detalle(valor):
    if _es_vacio(valor):
        return VALOR_NA
    entero = _a_entero(valor)
    if entero is not None:
        return entero
    texto = str(valor).strip()
    return texto if texto else VALOR_NA


def _ordenar_clave(valor):
    entero = _a_entero(valor)
    if entero is not None:
        return (0, entero)
    return (1, str(valor))


def construir_tablas_combinacion_bonos(df, figura, ramos=None, conceptos=None):
    ramos = tuple(ramos) if ramos else RAMOS2_DETALLE
    conceptos = tuple(conceptos) if conceptos else CONCEPTOS_DETALLE
    col_importe = _buscar_columna(df, "Importe")
    if figura in {"PROMOTOR", VALOR_NA}:
        col_clave = _buscar_columna(df, "Promotoria")
        nombre_clave = "Promotoria"
    else:
        col_clave = _buscar_columna(df, "Agente")
        nombre_clave = "Agente"

    trabajo = pd.DataFrame(
        {
            "Prom_Agte": df["Prom_Agte"].map(_figura_resumen).map(_con_na),
            "Ramo2": df["Ramo_clasif"].map(_ramo2_etiqueta).map(_con_na),
            "Ini_Ren": df["Ini_Ren"].map(_ini_ren_resumen).map(_con_na),
            "Clave": df[col_clave].map(_clave_detalle),
            "Importe": pd.to_numeric(df[col_importe], errors="coerce").fillna(0),
        }
    )
    trabajo = trabajo[
        (trabajo["Prom_Agte"] == figura)
        & trabajo["Ramo2"].isin(ramos)
        & trabajo["Ini_Ren"].isin(conceptos)
        & (trabajo["Importe"] != 0)
    ]
    tablas = []
    if trabajo.empty:
        return tablas

    sumas = trabajo.groupby(
        ["Ramo2", "Ini_Ren", "Clave"], dropna=False
    )["Importe"].sum()

    for ramo in ramos:
        for concepto in conceptos:
            filas = []
            if not sumas.empty:
                for clave, monto in sumas.items():
                    if clave[0] == ramo and clave[1] == concepto and float(monto) != 0:
                        filas.append({"clave": clave[2], "importe": float(monto)})
            filas.sort(key=lambda fila: _ordenar_clave(fila["clave"]))
            if not filas:
                continue
            tablas.append(
                {
                    "figura": figura,
                    "ramo2": ramo,
                    "ini_ren": concepto,
                    "nombre_clave": nombre_clave,
                    "filas": filas,
                }
            )
    return tablas


def construir_tablas_seleccionadas_bonos(df, figuras=None, ramos=None, conceptos=None):
    figuras = _con_dimension_na(figuras or ("PROMOTOR", "AGENTE"))
    ramos = _con_dimension_na(ramos or RAMOS2_DETALLE)
    conceptos = _con_dimension_na(conceptos or CONCEPTOS_DETALLE)
    tablas = []
    for figura in figuras:
        tablas.extend(
            construir_tablas_combinacion_bonos(df, figura, ramos, conceptos)
        )
    return tablas
