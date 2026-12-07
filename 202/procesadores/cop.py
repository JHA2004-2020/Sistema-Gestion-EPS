import pandas as pd
from openpyxl.utils import column_index_from_string
from pathlib import Path
from utils.excel_helpers import (
    ContextoPlantilla,
    limpiar_documento,
    formatear_fecha_str,
)


def procesar_cop_generico(
    nombre_eps, ruta_plantilla_in=None, ruta_plantilla_out=None, ruta_cop=None, ctx=None
):
    """
    Procesa el archivo COP.xlsx según la EPS indicada ('NUEVA EPS' o 'SAVIA').
    Retorna la cantidad de pacientes cruzados desde COP.
    """
    if ruta_cop is None:
        base_dir = Path(__file__).resolve().parent.parent
        ruta_cop = base_dir / "Insumos" / "COP.xlsx"
    else:
        ruta_cop = Path(ruta_cop)

    if not ruta_cop.exists():
        raise FileNotFoundError("No se encontró el archivo COP.xlsx en Insumos.")

    try:
        df_cop = pd.read_excel(ruta_cop, sheet_name=nombre_eps, skiprows=12, dtype=str)
    except Exception as e:
        raise ValueError(f"Error al leer la hoja '{nombre_eps}' en COP.xlsx: {e}")

    df_cop = df_cop.dropna(subset=[df_cop.columns[2]])

    cerrar_al_final = ctx is None
    if cerrar_al_final:
        ctx = ContextoPlantilla(ruta_plantilla_in)

    ws = ctx.ws

    dict_cop = {}
    for _, row in df_cop.iterrows():
        doc = limpiar_documento(row.iloc[2])
        if doc:
            calc_val = row.iloc[18]
            calc_final = (
                str(calc_val).strip()
                if pd.notnull(calc_val) and str(calc_val).strip().lower() != "nan"
                else None
            )

            dict_cop[doc] = {
                "fecha_bucal": row.iloc[11],
                "calculo": calc_final,
            }

    col_by = column_index_from_string("BY")
    col_cy = column_index_from_string("CY")

    cruzados = 0
    for doc, datos in dict_cop.items():
        fila_destino = ctx.obtener_o_crear_fila(doc, origen="COP.xlsx")
        cruzados += 1

        fec_str = formatear_fecha_str(datos["fecha_bucal"])
        if fec_str:
            ws.cell(row=fila_destino, column=col_by, value=fec_str)

        if datos["calculo"] is not None:
            ws.cell(row=fila_destino, column=col_cy, value=f"{datos['calculo']}")

    if cerrar_al_final:
        ctx.guardar_y_cerrar(ruta_plantilla_out or ruta_plantilla_in)

    return cruzados
