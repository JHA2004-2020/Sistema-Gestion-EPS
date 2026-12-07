import json
import pandas as pd
import streamlit as st
from procesadores.informe_general import cargar_informe_general
from utils.config_helpers import (
    cargar_config_local,
    guardar_config_local,
    depurar_config_general_contra_archivo,
)


def obtener_llaves_sesion_general(entidad):
    ent_key = str(entidad).strip().upper().replace(" ", "_")
    return (
        f"filtro_entidades_general_{ent_key}",
        f"config_dict_general_{ent_key}",
    )


def ejecutar_modulo_informe_general(entidad):
    entidad_upper = str(entidad).strip().upper()
    st.title(f"📊 Módulo Informe General - {entidad_upper}")
    st.markdown("---")

    df_general = cargar_informe_general()
    if df_general is None:
        st.warning(
            "⚠️ No se encontró el archivo 'INFORME GENERAL.xlsx' en la carpeta Insumos. "
            "Si deseas incluir este módulo, súbelo en 'Cargar Archivos'; de lo contrario, "
            "puedes ir a 'Consolidación Final' y este paso se omitirá automáticamente."
        )
        return

    df_general = df_general.copy()
    if "EPS" in df_general.columns:
        df_general["EPS"] = df_general["EPS"].astype(str).str.upper().str.strip()
        entidades_unicas = sorted(df_general["EPS"].dropna().unique())
    else:
        entidades_unicas = []
        df_general["EPS"] = "N/A"

    key_entidades, key_config = obtener_llaves_sesion_general(entidad_upper)
    key_aviso_dep = f"aviso_dep_general_{entidad_upper}"
    key_ver_json = f"ver_up_json_general_{entidad_upper}"

    if key_ver_json not in st.session_state:
        st.session_state[key_ver_json] = 0

    # ==========================================
    # 1. FILTRO DESPLEGABLE DE ENTIDAD
    # ==========================================
    st.subheader("🏢 1. Filtro de Entidades y Derivados")
    st.markdown("Selecciona los derivados de la entidad para el Informe General:")

    entidades_defecto = [e for e in entidades_unicas if entidad_upper in e]
    if key_entidades not in st.session_state:
        st.session_state[key_entidades] = entidades_defecto

    default_validos = [e for e in st.session_state[key_entidades] if e in entidades_unicas]

    entidades_seleccionadas = st.multiselect(
        "Despliega y selecciona las entidades:",
        options=entidades_unicas,
        default=default_validos,
        key=f"ms_entidades_general_{entidad_upper}",
    )
    st.session_state[key_entidades] = entidades_seleccionadas

    if entidades_seleccionadas:
        df_filtrado = df_general[df_general["EPS"].isin(entidades_seleccionadas)].copy()
        st.success(
            f"📊 Registros totales encontrados para las entidades seleccionadas: {len(df_filtrado)}"
        )
    else:
        st.warning(
            "⚠️ No has seleccionado entidades. El sistema usará la base completa (no recomendado)."
        )

    if "PRUEBA" in df_general.columns:
        pruebas_unicas = sorted(df_general["PRUEBA"].dropna().astype(str).unique())
    else:
        pruebas_unicas = []

    # Carga automática desde 202/Configuraciones/ si existe en disco
    if key_config not in st.session_state:
        st.session_state[key_config] = cargar_config_local("general", entidad_upper, {})

    # Depuración automática: solo conservamos las pruebas que realmente existen en el archivo actual
    config_depurada, pruebas_eliminadas = depurar_config_general_contra_archivo(
        st.session_state[key_config], pruebas_unicas, entidad_upper
    )
    st.session_state[key_config] = config_depurada
    config_actual = st.session_state[key_config]

    if pruebas_eliminadas:
        st.session_state[key_aviso_dep] = pruebas_eliminadas

    # ==========================================
    # BARRA LATERAL: AUTOGUARDADO Y RESPALDO JSON
    # ==========================================
    st.sidebar.header("💾 Gestión de Configuración")
    st.sidebar.caption("✨ Los cambios y respaldos `.json` se depuran contra el archivo actual.")

    json_str = json.dumps(config_actual, indent=4, ensure_ascii=False)
    st.sidebar.download_button(
        label="📥 Exportar respaldo (.json)",
        data=json_str,
        file_name=f"filtros_informe_general_{entidad_upper}.json",
        mime="application/json",
        use_container_width=True,
    )

    uploaded_config = st.sidebar.file_uploader(
        "📂 Importar configuración (.json)",
        type=["json"],
        key=f"up_json_general_{entidad_upper}_{st.session_state[key_ver_json]}",
    )
    if uploaded_config is not None:
        try:
            content = uploaded_config.getvalue()
            loaded_data = json.loads(content.decode("utf-8"))
            loaded_depurada, eliminadas_en_json = depurar_config_general_contra_archivo(
                loaded_data, pruebas_unicas, entidad_upper
            )
            st.session_state[key_config] = loaded_depurada
            guardar_config_local("general", entidad_upper, loaded_depurada)
            st.session_state[key_aviso_dep] = eliminadas_en_json
            st.session_state[f"exito_json_general_{entidad_upper}"] = len(loaded_depurada)
            st.session_state[key_ver_json] += 1
            st.rerun()
        except Exception as e:
            st.sidebar.error(f"Error al leer el archivo JSON: {e}")

    if st.session_state.get(f"exito_json_general_{entidad_upper}") is not None:
        n_cargadas = st.session_state.pop(f"exito_json_general_{entidad_upper}")
        st.sidebar.success(
            f"✅ Respaldo JSON aplicado ({n_cargadas} prueba(s) vigente(s) en el archivo actual)."
        )

    if st.session_state.get(key_aviso_dep):
        lista_elim = st.session_state.pop(key_aviso_dep)
        st.info(
            f"🧹 Se descartaron automáticamente **{len(lista_elim)}** filtro(s) "
            f"porque no existen en el archivo `INFORME GENERAL.xlsx` actual: "
            f"**{', '.join(lista_elim)}**"
        )

    st.markdown("---")
    st.subheader("📋 Configuración y Dinamización de Pruebas")

    col1, col2 = st.columns([1, 1.5])

    with col1:
        st.markdown("### 2. Agregar Prueba")
        st.markdown("Usa el buscador para filtrar y agregar pruebas:")

        pruebas_disponibles = [p for p in pruebas_unicas if p not in config_actual]
        prueba_a_agregar = st.selectbox(
            "🔍 Buscar y seleccionar prueba:",
            options=["-- Selecciona una prueba --"] + pruebas_disponibles,
            key=f"sel_agregar_prueba_{entidad_upper}",
        )

        if prueba_a_agregar != "-- Selecciona una prueba --":
            config_actual[prueba_a_agregar] = {
                "Posición Plantilla": "AA",
                "Columna Fecha Plantilla": "AA",
            }
            guardar_config_local("general", entidad_upper, config_actual)
            st.rerun()

    with col2:
        st.markdown("### 3. Tabla de Configuración, Prioridades y Destinos")
        st.markdown("Define columnas y ajusta la **prioridad (arriba = mayor prioridad)**:")

        if len(config_actual) > 0:
            keys_list = list(config_actual.keys())
            lista_tabla = [
                {
                    "Filtro": k,
                    "Posición Plantilla (Resultado)": config_actual[k]["Posición Plantilla"],
                    "Posición Plantilla (Fecha opcional)": config_actual[k].get(
                        "Columna Fecha Plantilla", ""
                    ),
                }
                for k in keys_list
            ]

            df_config = pd.DataFrame(lista_tabla)
            edited_df = st.data_editor(
                df_config,
                hide_index=True,
                use_container_width=True,
                key=f"editor_config_tabla_{entidad_upper}",
            )

            hubo_cambio_tabla = False
            for _, row in edited_df.iterrows():
                p_name = row["Filtro"]
                if p_name in config_actual:
                    nuevo_val = {
                        "Posición Plantilla": row["Posición Plantilla (Resultado)"],
                        "Columna Fecha Plantilla": row["Posición Plantilla (Fecha opcional)"],
                    }
                    if config_actual[p_name] != nuevo_val:
                        config_actual[p_name] = nuevo_val
                        hubo_cambio_tabla = True

            if hubo_cambio_tabla:
                guardar_config_local("general", entidad_upper, config_actual)

            st.markdown("---")
            st.markdown("### ↕️ Ajustar Prioridades (Subir / Bajar) o Eliminar")

            item_seleccionado = st.selectbox(
                "Selecciona una prueba para mover o borrar:",
                options=keys_list,
                key=f"select_gestionar_{entidad_upper}",
            )

            c_subir, c_bajar, c_borrar = st.columns(3)
            with c_subir:
                if st.button("⬆️ Subir Prioridad", use_container_width=True):
                    idx = keys_list.index(item_seleccionado)
                    if idx > 0:
                        keys_list[idx], keys_list[idx - 1] = keys_list[idx - 1], keys_list[idx]
                        st.session_state[key_config] = {k: config_actual[k] for k in keys_list}
                        guardar_config_local(
                            "general", entidad_upper, st.session_state[key_config]
                        )
                        st.rerun()
            with c_bajar:
                if st.button("⬇️ Bajar Prioridad", use_container_width=True):
                    idx = keys_list.index(item_seleccionado)
                    if idx < len(keys_list) - 1:
                        keys_list[idx], keys_list[idx + 1] = keys_list[idx + 1], keys_list[idx]
                        st.session_state[key_config] = {k: config_actual[k] for k in keys_list}
                        guardar_config_local(
                            "general", entidad_upper, st.session_state[key_config]
                        )
                        st.rerun()
            with c_borrar:
                if st.button("🗑️ Eliminar", type="secondary", use_container_width=True):
                    if item_seleccionado in config_actual:
                        del config_actual[item_seleccionado]
                        guardar_config_local("general", entidad_upper, config_actual)
                        st.rerun()
        else:
            st.info("No hay pruebas seleccionadas. Usa el buscador de la izquierda.")

    st.markdown("---")
    st.info(
        "💡 **Nota:** La ejecución de todos los módulos se realiza desde la sección **Consolidación Final**."
    )
