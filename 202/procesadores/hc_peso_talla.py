import pandas as pd
from openpyxl.utils import column_index_from_string
from pathlib import Path
from utils.excel_helpers import ContextoPlantilla, limpiar_documento, formatear_fecha_date


def _resolver_columnas_peso_talla(df_hc):
    """
    Resuelve las columnas del formato de Peso y Talla:
      - Columna A (índice 0): Fecha HC (fecha de peso y talla)
      - Columna B (índice 1): Codigo_KC (identificación del usuario)
      - Columna C (índice 2): Peso
      - Columna D (índice 3): qm1_talla_cm (talla)
    Prioriza coincidencia por encabezado normalizado y, si no coincide,
    usa la posición estándar del nuevo formato (A=Fecha, B=ID, C=Peso, D=Talla).
    """
    if len(df_hc.columns) < 4:
        raise ValueError(
            f"El archivo de Peso y Talla requiere al menos 4 columnas "
            f"(Fecha HC, Codigo_KC, Peso, qm1_talla_cm) y solo tiene {len(df_hc.columns)}."
        )

    mapa_cols = {str(c).strip().upper(): c for c in df_hc.columns}

    col_fecha_hc = next(
        (mapa_cols[k] for k in ("FECHA HC", "FECHA_HC", "FECHA") if k in mapa_cols),
        df_hc.columns[0],
    )
    col_doc = next(
        (
            mapa_cols[k]
            for k in ("CODIGO_KC", "IDENTIFICACION", "IDENTIFICACIÓN", "DOCUMENTO")
            if k in mapa_cols
        ),
        df_hc.columns[1],
    )
    col_peso = next(
        (mapa_cols[k] for k in ("PESO",) if k in mapa_cols),
        df_hc.columns[2],
    )
    col_talla = next(
        (mapa_cols[k] for k in ("QM1_TALLA_CM", "TALLA", "TALLA_CM") if k in mapa_cols),
        df_hc.columns[3],
    )

    return col_fecha_hc, col_doc, col_peso, col_talla


def _es_valor_valido(val):
    if val is None or pd.isnull(val):
        return False
    texto = str(val).strip()
    return texto != "" and texto.lower() not in ("nan", "nat", "none")


def procesar_informe_hc(ruta_plantilla=None, ruta_hc=None, ctx=None):
    """
    Módulo Automatizado PESO Y TALLA (antes INFORME HC)
    Cruza el Peso (AE), Fecha Peso (AD), Talla (AG) y Fecha Talla (AF)
    tomando el registro más reciente por paciente según Fecha HC.
    Formato esperado:
      - Columna A: Fecha HC
      - Columna B: Codigo_KC (Identificación)
      - Columna C: Peso
      - Columna D: qm1_talla_cm (Talla)
    Retorna la cantidad de pacientes a los que se les cruzó Peso/Talla.
    """
    ruta_path = Path(ruta_hc)
    if not ruta_path.exists():
        raise FileNotFoundError(f"No se encontró el archivo de Peso y Talla en: {ruta_hc}")

    if ruta_path.suffix.lower() == ".csv":
        df_hc = pd.read_csv(ruta_path)
    else:
        df_hc = pd.read_excel(ruta_path)

    col_fecha_hc, col_doc, col_peso, col_talla = _resolver_columnas_peso_talla(df_hc)

    df_hc = df_hc.copy()
    df_hc["_doc_limpio"] = df_hc[col_doc].apply(limpiar_documento)
    df_hc = df_hc.dropna(subset=["_doc_limpio"])
    df_hc["_fecha_ord"] = pd.to_datetime(df_hc[col_fecha_hc], errors="coerce")

    df_hc = df_hc.sort_values(by="_fecha_ord", ascending=False, na_position="last")
    df_hc_unico = df_hc.drop_duplicates(subset=["_doc_limpio"], keep="first")

    cerrar_al_final = ctx is None
    if cerrar_al_final:
        ctx = ContextoPlantilla(ruta_plantilla)

    ws = ctx.ws

    dict_hc = {}
    for _, row in df_hc_unico.iterrows():
        doc = row["_doc_limpio"]
        if doc:
            dict_hc[doc] = {
                "peso": row[col_peso],
                "talla": row[col_talla],
                "fecha": row[col_fecha_hc],
            }

    col_ad = column_index_from_string("AD")
    col_ae = column_index_from_string("AE")
    col_af = column_index_from_string("AF")
    col_ag = column_index_from_string("AG")

    cruzados = 0
    for doc_plantilla, r in ctx.indice_docs.items():
        if doc_plantilla in dict_hc:
            datos = dict_hc[doc_plantilla]
            fec_date = formatear_fecha_date(datos["fecha"])
            hubo_cruce = False

            if _es_valor_valido(datos["peso"]):
                ws.cell(row=r, column=col_ae, value=datos["peso"])
                if fec_date:
                    ws.cell(row=r, column=col_ad, value=fec_date)
                hubo_cruce = True

            if _es_valor_valido(datos["talla"]):
                ws.cell(row=r, column=col_ag, value=datos["talla"])
                if fec_date:
                    ws.cell(row=r, column=col_af, value=fec_date)
                hubo_cruce = True

            if hubo_cruce:
                cruzados += 1

    if cerrar_al_final:
        ctx.guardar_y_cerrar(ruta_plantilla)

    return cruzados
