import streamlit as st
from pathlib import Path
from utils.validador_insumos import validar_estructura_insumo


ARCHIVOS_SISTEMA = [
    ("Plantilla.xlsx", "Plantilla Base (Fija del Sistema)", False),
    ("COP.xlsx", "Archivo COP", True),
    ("PESO Y TALLA.xlsx", "Peso y Talla (antes Informe HC)", True),
    ("PSA.xlsx", "Archivo PSA", True),
    ("INFORME GENERAL.xlsx", "Informe General", True),
    ("INFORME PRODUCCION.xlsx", "Informe de Producción", True),
    ("GESTANTES.xlsx", "Gestantes (Nueva EPS)", True),
    ("GESTANTES SAVIA.xlsx", "Gestantes (Savia Salud)", True),
]


def _render_cargador_con_eliminar(etiqueta_subida, nombre_estricto, key_base, insumos_dir):
    """
    Muestra el cargador de un archivo Excel junto con su indicador de estado actual
    y un botón para eliminarlo de la carpeta Insumos si ya está cargado.
    Usa una clave versionada para limpiar el file_uploader cuando se elimina el archivo.
    """
    ver_key = f"ver_{key_base}"
    if ver_key not in st.session_state:
        st.session_state[ver_key] = 0

    uploader_key = f"{key_base}_{st.session_state[ver_key]}"
    uploaded_file = st.file_uploader(etiqueta_subida, type=["xlsx"], key=uploader_key)

    ruta_destino = insumos_dir / nombre_estricto

    # Si el usuario acaba de seleccionar un archivo en el uploader, lo guardamos
    if uploaded_file is not None:
        if ruta_destino.exists():
            try:
                ruta_destino.unlink()
            except Exception as e:
                st.warning(f"No se pudo reemplazar el archivo anterior {nombre_estricto}: {e}")

        with open(ruta_destino, "wb") as f:
            f.write(uploaded_file.getbuffer())

        es_valido, msg_val = validar_estructura_insumo(nombre_estricto, ruta_destino)
        if es_valido:
            st.success(f"✅ Guardado como **{nombre_estricto}** — *{msg_val}*")
        else:
            st.warning(
                f"⚠️ Se guardó **{nombre_estricto}**, pero presenta alerta de estructura: **{msg_val}**"
            )

    # Si el archivo existe en disco, mostramos estado y botón para eliminarlo
    if ruta_destino.exists():
        c_info, c_del = st.columns([2.2, 1])
        with c_info:
            st.caption(f"🟢 Activo en sistema: `{nombre_estricto}`")
        with c_del:
            if st.button(
                "🗑️ Eliminar",
                key=f"btn_del_{key_base}",
                type="secondary",
                use_container_width=True,
                help=f"Elimina {nombre_estricto} de la carpeta Insumos",
            ):
                try:
                    ruta_destino.unlink()
                    st.session_state[ver_key] += 1
                    st.cache_data.clear()
                    st.rerun()
                except Exception as e:
                    st.error(f"No se pudo eliminar {nombre_estricto}: {e}")
    else:
        st.caption(f"⚪ `{nombre_estricto}` no cargado actualmente.")


def mostrar_centro_carga_global():
    """Muestra un panel único de carga y eliminación de archivos para todo el sistema."""
    st.title("📥 Centro de Carga Global de Insumos")
    st.markdown("---")
    st.info(
        "Sube aquí los archivos correspondientes al mes actual. "
        "Puedes reemplazar cualquier archivo subiendo uno nuevo o **eliminarlo** directamente con el botón `🗑️ Eliminar`."
    )

    base_dir = Path(__file__).resolve().parent.parent
    insumos_dir = base_dir / "Insumos"
    insumos_dir.mkdir(parents=True, exist_ok=True)

    col1, col2 = st.columns(2)

    with col1:
        st.markdown("#### Archivos Base y Cruzados")

        _render_cargador_con_eliminar(
            "Subir archivo COP", "COP.xlsx", "up_cop", insumos_dir
        )
        _render_cargador_con_eliminar(
            "Subir Peso y Talla (antes Informe HC)", "PESO Y TALLA.xlsx", "up_hc", insumos_dir
        )
        _render_cargador_con_eliminar(
            "Subir archivo PSA", "PSA.xlsx", "up_psa", insumos_dir
        )

    with col2:
        st.markdown("#### Informes Generales y EPS")

        _render_cargador_con_eliminar(
            "Subir INFORME GENERAL", "INFORME GENERAL.xlsx", "up_gral", insumos_dir
        )
        _render_cargador_con_eliminar(
            "Subir INFORME PRODUCCIÓN", "INFORME PRODUCCION.xlsx", "up_prod", insumos_dir
        )

    st.markdown("---")
    st.markdown("#### Archivos de Gestantes")
    st.markdown("Sube o elimina los archivos específicos de gestantes según la entidad a procesar:")

    col3, col4 = st.columns(2)
    with col3:
        _render_cargador_con_eliminar(
            "Subir Gestantes (NUEVA EPS)", "GESTANTES.xlsx", "up_gest_nueva", insumos_dir
        )
    with col4:
        _render_cargador_con_eliminar(
            "Subir Gestantes (SAVIA SALUD)", "GESTANTES SAVIA.xlsx", "up_gest_savia", insumos_dir
        )

    st.markdown("---")
    with st.expander("📋 Resumen general y limpieza rápida de carpeta Insumos", expanded=False):
        cols_estado = st.columns(4)
        archivos_borrables_existentes = []

        for idx, (archivo_nombre, descripcion, es_borrable) in enumerate(ARCHIVOS_SISTEMA):
            ruta_arch = insumos_dir / archivo_nombre
            existe = ruta_arch.exists()
            if existe and es_borrable:
                archivos_borrables_existentes.append(ruta_arch)
            icono = "🟢" if existe else "⚪"
            estado_txt = "Disponible" if existe else "No cargado"
            with cols_estado[idx % 4]:
                st.markdown(f"{icono} **{descripcion}**  \n`{archivo_nombre}` ({estado_txt})")

        if archivos_borrables_existentes:
            st.markdown("---")
            if st.button(
                "🗑️ Eliminar todos los insumos cargados (Conservar solo Plantilla.xlsx)",
                type="secondary",
                use_container_width=True,
                key="btn_eliminar_todos_insumos",
            ):
                for ruta_b in archivos_borrables_existentes:
                    try:
                        ruta_b.unlink()
                    except Exception:
                        pass
                for k in ["up_cop", "up_hc", "up_psa", "up_gral", "up_prod", "up_gest_nueva", "up_gest_savia"]:
                    st.session_state[f"ver_{k}"] = st.session_state.get(f"ver_{k}", 0) + 1
                st.cache_data.clear()
                st.rerun()
