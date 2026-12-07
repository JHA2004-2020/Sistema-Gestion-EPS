from pathlib import Path
import pandas as pd
import streamlit as st
from procesadores.informe_general import cargar_informe_general
from procesadores.informe_produccion import (
    cargar_informe_produccion,
    crear_config_produccion_vacia,
)
from procesadores.orquestador import ejecutar_consolidacion_completa
from utils.config_helpers import (
    cargar_config_local,
    depurar_config_general_contra_archivo,
    depurar_config_produccion_contra_archivo,
)
from vistas.vista_general import obtener_llaves_sesion_general
from vistas.vista_produccion import obtener_llaves_sesion_produccion


def ejecutar_vista_consolidacion(entidad):
    entidad_upper = str(entidad).strip().upper()
    st.title(f"🚀 Consolidación Final Formato 202 - {entidad_upper}")
    st.markdown("---")

    base_dir = Path(__file__).resolve().parent.parent
    insumos_dir = base_dir / "Insumos"

    key_ent_gral, key_cfg_gral = obtener_llaves_sesion_general(entidad_upper)
    key_ent_prod, key_cfg_prod = obtener_llaves_sesion_produccion(entidad_upper)
    key_resultado = f"resultado_consolidacion_{entidad_upper}"

    # Si el usuario entra directo a Consolidación, cargamos las configuraciones autoguardadas
    if key_cfg_gral not in st.session_state:
        st.session_state[key_cfg_gral] = cargar_config_local("general", entidad_upper, {})
    if key_cfg_prod not in st.session_state:
        st.session_state[key_cfg_prod] = cargar_config_local(
            "produccion", entidad_upper, crear_config_produccion_vacia()
        )

    # Depuramos contra los archivos actuales en caso de que el usuario haya subido insumos nuevos
    df_general = cargar_informe_general()
    if df_general is not None and "PRUEBA" in df_general.columns:
        pruebas_unicas = df_general["PRUEBA"].dropna().astype(str).unique()
        st.session_state[key_cfg_gral], _ = depurar_config_general_contra_archivo(
            st.session_state[key_cfg_gral], pruebas_unicas, entidad_upper
        )

    df_prod_check = cargar_informe_produccion()
    if df_prod_check is not None:
        col_art = df_prod_check.columns[14] if len(df_prod_check.columns) > 14 else "NOMBRE_ARTICULO"
        if col_art in df_prod_check.columns:
            articulos_unicos = df_prod_check[col_art].dropna().astype(str).str.strip().unique()
            st.session_state[key_cfg_prod], _ = depurar_config_produccion_contra_archivo(
                st.session_state[key_cfg_prod], articulos_unicos, entidad_upper
            )

    config_general = st.session_state.get(key_cfg_gral, {})
    entidades_general = st.session_state.get(key_ent_gral, [])

    config_prod = st.session_state.get(key_cfg_prod, crear_config_produccion_vacia())
    entidades_prod = st.session_state.get(key_ent_prod, [])
    total_filtros_prod = sum(len(v) for v in config_prod.values())

    col1, col2 = st.columns(2)
    with col1:
        st.markdown("#### 📊 Resumen Informe General")
        st.write(
            f"- **Entidades seleccionadas:** "
            f"{len(entidades_general) if entidades_general else 'Auto (Por nombre de EPS)'}"
        )
        st.write(f"- **Pruebas vigentes en el archivo:** {len(config_general)}")
        if not config_general:
            st.caption("⚠️ Puedes configurar o cargar el JSON en el módulo *Informe General*.")

    with col2:
        st.markdown("#### 🏭 Resumen Informe de Producción")
        st.write(
            f"- **Entidades seleccionadas:** "
            f"{len(entidades_prod) if entidades_prod else 'Auto (Por nombre de EPS)'}"
        )
        st.write(f"- **Filtros vigentes en las 7 secciones:** {total_filtros_prod}")
        if total_filtros_prod == 0:
            st.caption(
                "⚠️ Puedes configurar o cargar el JSON en el módulo *Informe de Producción*."
            )

    st.markdown("---")
    st.markdown(
        "Al ejecutar la consolidación se aplicarán en memoria (omitiendo automáticamente cualquier insumo que no esté cargado): "
        "**1. COP → 2. PSA → 3. Informe General → 4. Gestantes → "
        "5. Informe de Producción → 6. Peso y Talla → 7. Ajustes Demográficos**."
    )

    if st.button(
        "✨ Generar Plantilla Procesada Final",
        type="primary",
        use_container_width=True,
        key=f"btn_consolidar_vista_{entidad_upper}",
    ):
        with st.spinner("Consolidando todos los módulos disponibles..."):
            df_filtrado = None
            if df_general is not None:
                df_gral_copy = df_general.copy()
                if "EPS" in df_gral_copy.columns:
                    df_gral_copy["EPS"] = df_gral_copy["EPS"].astype(str).str.upper().str.strip()
                    if entidades_general:
                        df_filtrado = df_gral_copy[
                            df_gral_copy["EPS"].isin(entidades_general)
                        ].copy()
                    else:
                        df_filtrado = df_gral_copy[
                            df_gral_copy["EPS"].str.contains(entidad_upper, na=False)
                        ].copy()
                else:
                    df_filtrado = df_gral_copy

            ruta_final, auditoria = ejecutar_consolidacion_completa(
                entidad=entidad_upper,
                insumos_dir=insumos_dir,
                df_general_filtrado=df_filtrado,
                config_general=config_general,
                config_produccion=config_prod,
                entidades_produccion=entidades_prod,
            )

            # Guardamos en session_state para que no desaparezca al hacer clic en Descargar
            st.session_state[key_resultado] = {
                "ruta_final": str(ruta_final) if ruta_final else None,
                "auditoria": auditoria,
            }

    # =========================================================================
    # RENDERIZADO PERSISTENTE DEL RESULTADO (NO DESAPARECE AL DESCARGAR)
    # =========================================================================
    if key_resultado in st.session_state and st.session_state[key_resultado] is not None:
        res_guardado = st.session_state[key_resultado]
        ruta_final_str = res_guardado.get("ruta_final")
        auditoria = res_guardado.get("auditoria")

        if auditoria is not None:
            st.markdown("---")
            st.subheader("📝 Registro de Ejecución por Módulo")
            for tipo_msg, texto_msg in auditoria.get("logs", []):
                if tipo_msg == "write":
                    st.write(texto_msg)
                elif tipo_msg == "warning":
                    st.warning(texto_msg)
                elif tipo_msg == "error":
                    st.error(texto_msg)
                elif tipo_msg == "success":
                    st.success(texto_msg)

            st.markdown("---")
            st.subheader("📋 Reporte de Auditoría de la Consolidación")

            total_unicos = auditoria["total_pacientes_unicos"]
            sin_demo = auditoria["sin_demograficos"]
            con_demo = total_unicos - len(sin_demo)

            m1, m2, m3 = st.columns(3)
            m1.metric("👥 Total Pacientes Únicos", total_unicos)
            m2.metric("✅ Con Datos Demográficos", con_demo)
            m3.metric("⚠️ Sin Datos Demográficos", len(sin_demo))

            df_auditoria = pd.DataFrame(auditoria["modulos"])
            st.dataframe(df_auditoria, hide_index=True, use_container_width=True)

            if sin_demo:
                with st.expander(
                    f"🔍 Ver listado de {len(sin_demo)} documento(s) sin datos demográficos y su archivo de origen"
                ):
                    st.caption(
                        "Estos documentos no se encontraron en INFORME PRODUCCION.xlsx (o el archivo no fue cargado), "
                        "por lo que no cuentan con Tipo ID, Nombre, Sexo ni Fecha de Nacimiento:"
                    )
                    lineas_formateadas = [
                        f"{item['documento']} -> {item['origen']}" for item in sin_demo
                    ]
                    st.code("\n".join(lineas_formateadas), language="text")

        if ruta_final_str and Path(ruta_final_str).exists():
            st.markdown("---")
            with open(ruta_final_str, "rb") as file:
                st.download_button(
                    label="📥 Descargar Plantilla Final y Consolidada",
                    data=file,
                    file_name=f"Plantilla_Procesada_Final_{entidad_upper}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    type="primary",
                    use_container_width=True,
                    key=f"btn_download_final_{entidad_upper}",
                )
