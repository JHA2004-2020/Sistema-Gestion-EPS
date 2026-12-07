import json
from pathlib import Path


def obtener_ruta_config(tipo_modulo, entidad):
    """
    Retorna la ruta del archivo JSON de autoguardado local en 202/Configuraciones/.
    tipo_modulo: 'general' o 'produccion'
    """
    base_dir = Path(__file__).resolve().parent.parent
    config_dir = base_dir / "Configuraciones"
    config_dir.mkdir(parents=True, exist_ok=True)
    ent_key = str(entidad).strip().upper().replace(" ", "_")
    return config_dir / f"filtros_informe_{tipo_modulo}_{ent_key}.json"


def cargar_config_local(tipo_modulo, entidad, valor_por_defecto):
    """
    Carga automáticamente la configuración JSON guardada en disco si existe.
    Si no existe o falla la lectura, retorna una copia de valor_por_defecto.
    """
    ruta = obtener_ruta_config(tipo_modulo, entidad)
    if ruta.exists():
        try:
            with open(ruta, "r", encoding="utf-8") as f:
                return json.load(f)
        except Exception:
            pass
    if isinstance(valor_por_defecto, dict):
        return {k: (list(v) if isinstance(v, list) else v) for k, v in valor_por_defecto.items()}
    return valor_por_defecto


def guardar_config_local(tipo_modulo, entidad, data):
    """
    Persiste automáticamente en disco la configuración actual del módulo y EPS.
    """
    ruta = obtener_ruta_config(tipo_modulo, entidad)
    try:
        with open(ruta, "w", encoding="utf-8") as f:
            json.dump(data, f, indent=4, ensure_ascii=False)
        return True
    except Exception:
        return False


def depurar_config_general_contra_archivo(config_dict, pruebas_unicas_archivo, entidad):
    """
    Elimina de la configuración de Informe General (sea autoguardada o recién importada
    desde un respaldo .json) aquellas pruebas que no existan en el archivo
    INFORME GENERAL.xlsx actual.
    Retorna: (config_depurada, lista_pruebas_eliminadas)
    """
    if not config_dict or not isinstance(config_dict, dict):
        return {}, []

    # Mapa normalizado -> nombre exacto en el Excel actual
    mapa_valido = {
        " ".join(str(p).upper().split()): str(p) for p in pruebas_unicas_archivo
    }

    config_limpia = {}
    eliminadas = []

    for prueba_key, val in config_dict.items():
        clave_norm = " ".join(str(prueba_key).upper().split())
        if clave_norm in mapa_valido and isinstance(val, dict):
            nombre_exacto = mapa_valido[clave_norm]
            config_limpia[nombre_exacto] = {
                "Posición Plantilla": str(val.get("Posición Plantilla", "AA")).strip(),
                "Columna Fecha Plantilla": str(val.get("Columna Fecha Plantilla", "")).strip(),
            }
        else:
            eliminadas.append(str(prueba_key))

    if eliminadas or config_limpia != config_dict:
        guardar_config_local("general", entidad, config_limpia)

    return config_limpia, eliminadas


def depurar_config_produccion_contra_archivo(config_prod, articulos_unicos_archivo, entidad):
    """
    Elimina de cada sección de la configuración de Informe de Producción (sea autoguardada
    o recién importada desde un respaldo .json) aquellos artículos/estudios que no existan
    en el archivo INFORME PRODUCCION.xlsx actual.
    Retorna: (config_depurada, lista_articulos_eliminados)
    """
    if not config_prod or not isinstance(config_prod, dict):
        return {}, []

    mapa_valido_norm = {
        " ".join(str(a).upper().split()): str(a).strip() for a in articulos_unicos_archivo
    }

    config_limpia = {}
    eliminados = []

    for seccion, lista_items in config_prod.items():
        if not isinstance(lista_items, list):
            config_limpia[seccion] = []
            continue

        nueva_lista = []
        vistos_en_seccion = set()
        for item in lista_items:
            if not isinstance(item, dict):
                continue
            nombre_filtro = str(item.get("filtro", "")).strip()
            filtro_norm = " ".join(nombre_filtro.upper().split())
            if filtro_norm in mapa_valido_norm:
                if filtro_norm not in vistos_en_seccion:
                    item_copia = dict(item)
                    item_copia["filtro"] = mapa_valido_norm[filtro_norm]
                    nueva_lista.append(item_copia)
                    vistos_en_seccion.add(filtro_norm)
            else:
                if nombre_filtro and nombre_filtro not in eliminados:
                    eliminados.append(nombre_filtro)
        config_limpia[seccion] = nueva_lista

    if eliminados or config_limpia != config_prod:
        guardar_config_local("produccion", entidad, config_limpia)

    return config_limpia, eliminados
