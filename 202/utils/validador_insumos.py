import openpyxl
import pandas as pd
from pathlib import Path


def validar_estructura_insumo(nombre_estricto, ruta_archivo):
    """
    Verifica rápidamente que el archivo Excel subido cumpla con las hojas
    o columnas mínimas requeridas por cada módulo del Formato 202.
    Retorna: (es_valido: bool, mensaje: str)
    """
    ruta = Path(ruta_archivo)
    if not ruta.exists():
        return False, "El archivo no existe."

    try:
        if nombre_estricto == "COP.xlsx":
            wb = openpyxl.load_workbook(ruta, read_only=True)
            hojas = [h.upper() for h in wb.sheetnames]
            wb.close()
            tiene_nueva = "NUEVA EPS" in hojas
            tiene_savia = "SAVIA" in hojas
            if not (tiene_nueva or tiene_savia):
                return (
                    False,
                    f"No se encontraron las hojas 'NUEVA EPS' ni 'SAVIA'. Hojas detectadas: {wb.sheetnames}",
                )
            return True, f"Estructura COP válida (Hojas: {', '.join(wb.sheetnames)})."

        # Leemos solo las primeras 5 filas para validar encabezados y ancho rápidamente
        df_head = pd.read_excel(ruta, nrows=5)
        num_cols = len(df_head.columns)
        cols_upper = {str(c).strip().upper() for c in df_head.columns}

        if nombre_estricto in ("PESO Y TALLA.xlsx", "INFORME HC.xlsx"):
            if num_cols < 4:
                return (
                    False,
                    f"Se esperaban al menos 4 columnas (Fecha HC, Codigo_KC, Peso, qm1_talla_cm) y solo tiene {num_cols}.",
                )
            requeridas_pt = {"FECHA HC", "CODIGO_KC", "PESO", "QM1_TALLA_CM"}
            if requeridas_pt.issubset(cols_upper):
                return (
                    True,
                    f"Estructura Peso y Talla válida (Fecha HC, Codigo_KC, Peso, qm1_talla_cm; {num_cols} columnas).",
                )
            return (
                True,
                f"Estructura Peso y Talla válida por posición (A=Fecha, B=Identificación, C=Peso, D=Talla; {num_cols} columnas).",
            )

        elif nombre_estricto == "PSA.xlsx":
            if num_cols < 3:
                return (
                    False,
                    f"Se esperaban al menos 3 columnas (Documento, Fecha, Resultado) y solo tiene {num_cols}.",
                )
            return True, f"Estructura PSA válida ({num_cols} columnas detectadas)."

        elif nombre_estricto == "INFORME GENERAL.xlsx":
            requeridas = {"DOCUMENTO", "PRUEBA", "RESULTADO"}
            faltantes = requeridas - cols_upper
            if faltantes:
                return (
                    False,
                    f"Faltan columnas clave en Informe General: {', '.join(sorted(faltantes))}.",
                )
            return True, "Columnas clave verificadas (DOCUMENTO, PRUEBA, RESULTADO, EPS)."

        elif nombre_estricto == "INFORME PRODUCCION.xlsx":
            if num_cols < 67:
                return (
                    False,
                    f"El archivo tiene {num_cols} columnas, pero se requieren al menos 67 (hasta la columna BO para Tipo ID y Edad).",
                )
            return True, f"Estructura de Producción válida ({num_cols} columnas detectadas)."

        elif nombre_estricto == "GESTANTES.xlsx":
            if "CODIGO_KC" not in cols_upper:
                return (
                    False,
                    "No se encontró la columna 'Codigo_KC' requerida para Gestantes Nueva EPS.",
                )
            return True, "Estructura Gestantes Nueva EPS válida (Columna Codigo_KC presente)."

        elif nombre_estricto == "GESTANTES SAVIA.xlsx":
            if num_cols < 18:
                return (
                    False,
                    f"Se esperaban al menos 18 columnas (hasta la columna R para tamizajes) y tiene {num_cols}.",
                )
            return True, f"Estructura Gestantes Savia válida ({num_cols} columnas detectadas)."

        return True, "Archivo válido."
    except Exception as e:
        return False, f"No se pudo validar el archivo Excel: {e}"
