from pathlib import Path

from openpyxl import Workbook, load_workbook


def _copiar_hoja(origen, destino, titulo=None):
    """Copia valores y merges. Sin estilos: en hojas grandes (Comision/ANP)
    copiar fuente/borde por celda puede tardar muchos minutos y parece freeze.
    """
    nombre = titulo or origen.title
    existente = {hoja.title for hoja in destino.worksheets}
    base = nombre
    indice = 2
    while nombre in existente:
        nombre = f"{base} ({indice})"
        indice += 1
    nueva = destino.create_sheet(nombre)
    for fila in origen.iter_rows(values_only=False):
        for celda in fila:
            if celda.value is None:
                continue
            nueva.cell(row=celda.row, column=celda.column, value=celda.value)
    for rango in origen.merged_cells.ranges:
        nueva.merge_cells(str(rango))
    for letra, dim in origen.column_dimensions.items():
        if dim.width:
            nueva.column_dimensions[letra].width = dim.width
    return nueva


def consolidar_excels(rutas, ruta_salida):
    wb = Workbook()
    wb.remove(wb.active)
    total = len(rutas)
    for indice, ruta in enumerate(rutas, start=1):
        archivo = Path(ruta)
        if not archivo.exists():
            raise ValueError(f"No se encontró el archivo a consolidar: {archivo.name}")
        print(f"Consolidando ({indice}/{total}): {archivo.name}...")
        origen = load_workbook(archivo, read_only=False, data_only=False)
        for hoja in origen.worksheets:
            print(f"  · hoja {hoja.title} ({hoja.max_row} filas)")
            _copiar_hoja(hoja, wb)
        origen.close()
    if not wb.worksheets:
        raise ValueError("No hay hojas para consolidar.")
    Path(ruta_salida).parent.mkdir(parents=True, exist_ok=True)
    print(f"Guardando {ruta_salida}...")
    wb.save(ruta_salida)
    print("Consolidación terminada.")
    return str(ruta_salida)
