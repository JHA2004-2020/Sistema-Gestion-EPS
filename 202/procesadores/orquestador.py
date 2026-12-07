from pathlib import Path
from utils.excel_helpers import crear_contexto_plantilla_limpia
from procesadores.cop import procesar_cop_generico
from procesadores.psa import procesar_psa
from procesadores.gestantes import procesar_gestantes_nueva_eps, procesar_gestantes_savia
from procesadores.informe_general import procesar_informe_general
from procesadores.informe_produccion import procesar_informe_produccion
from procesadores.hc_peso_talla import procesar_informe_hc
from procesadores.demograficos import procesar_ajustes_demograficos


def ejecutar_consolidacion_completa(
    entidad,
    insumos_dir,
    df_general_filtrado,
    config_general,
    config_produccion,
    entidades_produccion,
):
    """
    Orquesta en orden secuencial todos los módulos automáticos y manuales
    sobre una única instancia de Workbook en memoria (un solo ciclo de lectura/escritura).
    Si algún archivo de insumo no existe, omite ese paso sin detener el proceso.
    Retorna (ruta_plantilla_resultado, diccionario_auditoria).
    """
    insumos_dir = Path(insumos_dir)
    plantilla_original = insumos_dir / "Plantilla.xlsx"
    plantilla_resultado = insumos_dir / f"Plantilla_Procesada_{entidad}.xlsx"

    auditoria = {
        "total_pacientes_unicos": 0,
        "modulos": [],
        "sin_demograficos": [],
        "logs": [],
    }

    if not plantilla_original.exists():
        auditoria["logs"].append(
            ("error", "❌ No se encontró el archivo base 'Plantilla.xlsx' en la carpeta Insumos.")
        )
        return None, auditoria

    es_nueva_eps = entidad.upper() in ("NUEVA EPS", "NUEVA")

    # 1. Creamos y abrimos la plantilla limpia en memoria (se guardará 1 sola vez al final)
    ctx = crear_contexto_plantilla_limpia(plantilla_original, plantilla_resultado)

    # 2. Módulo Automático: COP
    ruta_cop = insumos_dir / "COP.xlsx"
    if ruta_cop.exists():
        try:
            hoja_cop = "NUEVA EPS" if es_nueva_eps else "SAVIA"
            n_cop = procesar_cop_generico(hoja_cop, ruta_cop=ruta_cop, ctx=ctx)
            auditoria["logs"].append(
                ("write", f"✅ Módulo **COP** procesado correctamente (**{n_cop}** pacientes).")
            )
            auditoria["modulos"].append(
                {
                    "Módulo": "1. COP (Salud Bucal)",
                    "Estado": "✅ Completado",
                    "Pacientes Cruzados": n_cop,
                }
            )
        except Exception as e:
            auditoria["logs"].append(("warning", f"⚠️ Aviso en COP: {e}"))
            auditoria["modulos"].append(
                {
                    "Módulo": "1. COP (Salud Bucal)",
                    "Estado": f"⚠️ Omitido ({e})",
                    "Pacientes Cruzados": 0,
                }
            )
    else:
        auditoria["logs"].append(
            ("warning", "⚠️ No se encontró el archivo COP.xlsx. Se omitió este paso.")
        )
        auditoria["modulos"].append(
            {
                "Módulo": "1. COP (Salud Bucal)",
                "Estado": "⚠️ Omitido (Sin archivo COP.xlsx)",
                "Pacientes Cruzados": 0,
            }
        )

    # 3. Módulo Automático: PSA
    ruta_psa = insumos_dir / "PSA.xlsx"
    if ruta_psa.exists():
        try:
            n_psa = procesar_psa(ruta_psa=ruta_psa, ctx=ctx)
            auditoria["logs"].append(
                ("write", f"✅ Módulo **PSA** cruzado correctamente (**{n_psa}** pacientes).")
            )
            auditoria["modulos"].append(
                {
                    "Módulo": "2. PSA (Antígeno Prostático)",
                    "Estado": "✅ Completado",
                    "Pacientes Cruzados": n_psa,
                }
            )
        except Exception as e:
            auditoria["logs"].append(("warning", f"⚠️ Aviso al procesar PSA: {e}"))
            auditoria["modulos"].append(
                {
                    "Módulo": "2. PSA (Antígeno Prostático)",
                    "Estado": f"⚠️ Omitido ({e})",
                    "Pacientes Cruzados": 0,
                }
            )
    else:
        auditoria["logs"].append(
            ("warning", "⚠️ No se encontró el archivo PSA.xlsx. Se omitió este paso.")
        )
        auditoria["modulos"].append(
            {
                "Módulo": "2. PSA (Antígeno Prostático)",
                "Estado": "⚠️ Omitido (Sin archivo PSA.xlsx)",
                "Pacientes Cruzados": 0,
            }
        )

    # 4. Módulo Manual: INFORME GENERAL
    ruta_general = insumos_dir / "INFORME GENERAL.xlsx"
    if not ruta_general.exists() or df_general_filtrado is None:
        auditoria["logs"].append(
            ("warning", "⚠️ No se encontró el archivo INFORME GENERAL.xlsx. Se omitió este paso.")
        )
        auditoria["modulos"].append(
            {
                "Módulo": "3. Informe General",
                "Estado": "⚠️ Omitido (Sin archivo INFORME GENERAL.xlsx)",
                "Pacientes Cruzados": 0,
            }
        )
    elif not config_general:
        auditoria["logs"].append(
            (
                "warning",
                "⚠️ No se cruzó Informe General (no hay pruebas configuradas para esta EPS). Se omitió este paso.",
            )
        )
        auditoria["modulos"].append(
            {
                "Módulo": "3. Informe General",
                "Estado": "⚠️ Omitido (Sin pruebas configuradas)",
                "Pacientes Cruzados": 0,
            }
        )
    else:
        try:
            n_gral = procesar_informe_general(df_general_filtrado, config_general, ctx=ctx)
            auditoria["logs"].append(
                (
                    "write",
                    f"✅ Módulo **INFORME GENERAL** procesado correctamente (**{n_gral}** pacientes con resultados).",
                )
            )
            auditoria["modulos"].append(
                {
                    "Módulo": "3. Informe General",
                    "Estado": "✅ Completado",
                    "Pacientes Cruzados": n_gral,
                }
            )
        except Exception as e:
            auditoria["logs"].append(("warning", f"⚠️ Aviso en Informe General: {e}"))
            auditoria["modulos"].append(
                {
                    "Módulo": "3. Informe General",
                    "Estado": f"⚠️ Omitido ({e})",
                    "Pacientes Cruzados": 0,
                }
            )

    # 5. Módulo Automático: GESTANTES
    nombre_archivo_gest = "GESTANTES.xlsx" if es_nueva_eps else "GESTANTES SAVIA.xlsx"
    ruta_gest = insumos_dir / nombre_archivo_gest
    if ruta_gest.exists():
        try:
            if es_nueva_eps:
                n_gest = procesar_gestantes_nueva_eps(ruta_gestantes=ruta_gest, ctx=ctx)
                auditoria["logs"].append(
                    (
                        "write",
                        f"✅ Módulo **GESTANTES NUEVA EPS** procesado correctamente (**{n_gest}** gestantes).",
                    )
                )
            else:
                n_gest = procesar_gestantes_savia(ruta_gestantes=ruta_gest, ctx=ctx)
                auditoria["logs"].append(
                    (
                        "write",
                        f"✅ Módulo **GESTANTES SAVIA SALUD** procesado correctamente (**{n_gest}** gestantes).",
                    )
                )
            auditoria["modulos"].append(
                {
                    "Módulo": "4. Gestantes",
                    "Estado": "✅ Completado",
                    "Pacientes Cruzados": n_gest,
                }
            )
        except Exception as e:
            auditoria["logs"].append(("warning", f"⚠️ Aviso en GESTANTES: {e}"))
            auditoria["modulos"].append(
                {
                    "Módulo": "4. Gestantes",
                    "Estado": f"⚠️ Omitido ({e})",
                    "Pacientes Cruzados": 0,
                }
            )
    else:
        auditoria["logs"].append(
            (
                "warning",
                f"⚠️ No se encontró el archivo {nombre_archivo_gest}. Se omitió este paso.",
            )
        )
        auditoria["modulos"].append(
            {
                "Módulo": "4. Gestantes",
                "Estado": f"⚠️ Omitido (Sin archivo {nombre_archivo_gest})",
                "Pacientes Cruzados": 0,
            }
        )

    # 6. Módulo Manual: INFORME DE PRODUCCIÓN
    ruta_produccion = insumos_dir / "INFORME PRODUCCION.xlsx"
    tiene_filtros_prod = config_produccion and any(
        len(lista) > 0 for lista in config_produccion.values()
    )
    if not ruta_produccion.exists():
        auditoria["logs"].append(
            (
                "warning",
                "⚠️ No se encontró el archivo INFORME PRODUCCION.xlsx. Se omitió el cruce de Producción.",
            )
        )
        auditoria["modulos"].append(
            {
                "Módulo": "5. Informe de Producción",
                "Estado": "⚠️ Omitido (Sin archivo INFORME PRODUCCION.xlsx)",
                "Pacientes Cruzados": 0,
            }
        )
    elif not tiene_filtros_prod:
        auditoria["logs"].append(
            (
                "warning",
                "⚠️ No se cruzó Informe de Producción (no hay filtros configurados para esta EPS). Se omitió este paso.",
            )
        )
        auditoria["modulos"].append(
            {
                "Módulo": "5. Informe de Producción",
                "Estado": "⚠️ Omitido (Sin filtros configurados)",
                "Pacientes Cruzados": 0,
            }
        )
    else:
        try:
            n_prod = procesar_informe_produccion(
                config_produccion,
                entidades_seleccionadas=entidades_produccion,
                entidad_sugerida=entidad,
                ctx=ctx,
            )
            auditoria["logs"].append(
                (
                    "write",
                    f"✅ Módulo **INFORME DE PRODUCCIÓN** cruzado correctamente (**{n_prod}** pacientes).",
                )
            )
            auditoria["modulos"].append(
                {
                    "Módulo": "5. Informe de Producción",
                    "Estado": "✅ Completado",
                    "Pacientes Cruzados": n_prod,
                }
            )
        except Exception as e:
            auditoria["logs"].append(("warning", f"⚠️ Aviso en Informe de Producción: {e}"))
            auditoria["modulos"].append(
                {
                    "Módulo": "5. Informe de Producción",
                    "Estado": f"⚠️ Omitido ({e})",
                    "Pacientes Cruzados": 0,
                }
            )

    # 7. Módulo Automático: PESO Y TALLA (antes INFORME HC)
    ruta_hc = insumos_dir / "PESO Y TALLA.xlsx"
    if not ruta_hc.exists():
        ruta_hc = insumos_dir / "INFORME HC.xlsx"

    if ruta_hc.exists():
        try:
            n_hc = procesar_informe_hc(ruta_hc=ruta_hc, ctx=ctx)
            auditoria["logs"].append(
                (
                    "write",
                    f"✅ Módulo **PESO Y TALLA** cruzado correctamente (**{n_hc}** pacientes).",
                )
            )
            auditoria["modulos"].append(
                {
                    "Módulo": "6. Peso y Talla",
                    "Estado": "✅ Completado",
                    "Pacientes Cruzados": n_hc,
                }
            )
        except Exception as e:
            auditoria["logs"].append(("warning", f"⚠️ Aviso al procesar Peso y Talla: {e}"))
            auditoria["modulos"].append(
                {
                    "Módulo": "6. Peso y Talla",
                    "Estado": f"⚠️ Omitido ({e})",
                    "Pacientes Cruzados": 0,
                }
            )
    else:
        auditoria["logs"].append(
            ("warning", "⚠️ No se encontró el archivo PESO Y TALLA.xlsx. Se omitió este paso.")
        )
        auditoria["modulos"].append(
            {
                "Módulo": "6. Peso y Talla",
                "Estado": "⚠️ Omitido (Sin archivo PESO Y TALLA.xlsx)",
                "Pacientes Cruzados": 0,
            }
        )

    # 8. Módulo Automático: AJUSTES DEMOGRÁFICOS
    if ruta_produccion.exists():
        try:
            n_demo, sin_demo = procesar_ajustes_demograficos(
                ruta_produccion=ruta_produccion, ctx=ctx
            )
            auditoria["sin_demograficos"] = sin_demo
            auditoria["logs"].append(
                (
                    "write",
                    f"✅ **AJUSTES DEMOGRÁFICOS** procesados correctamente (**{n_demo}** pacientes completados).",
                )
            )
            auditoria["modulos"].append(
                {
                    "Módulo": "7. Ajustes Demográficos",
                    "Estado": "✅ Completado",
                    "Pacientes Cruzados": n_demo,
                }
            )
        except Exception as e:
            auditoria["logs"].append(("warning", f"⚠️ Aviso al procesar Ajustes Demográficos: {e}"))
            auditoria["sin_demograficos"] = [
                {"documento": doc, "origen": ctx.obtener_origen_str(doc)}
                for doc in ctx.indice_docs
            ]
            auditoria["modulos"].append(
                {
                    "Módulo": "7. Ajustes Demográficos",
                    "Estado": f"⚠️ Omitido ({e})",
                    "Pacientes Cruzados": 0,
                }
            )
    else:
        auditoria["logs"].append(
            (
                "warning",
                "⚠️ No se encontró INFORME PRODUCCION.xlsx para Ajustes Demográficos. Se omitió este paso.",
            )
        )
        auditoria["sin_demograficos"] = [
            {"documento": doc, "origen": ctx.obtener_origen_str(doc)}
            for doc in ctx.indice_docs
        ]
        auditoria["modulos"].append(
            {
                "Módulo": "7. Ajustes Demográficos",
                "Estado": "⚠️ Omitido (Sin archivo INFORME PRODUCCION.xlsx)",
                "Pacientes Cruzados": 0,
            }
        )

    # Guardado único en disco al finalizar todos los módulos
    auditoria["total_pacientes_unicos"] = len(ctx.indice_docs)
    ctx.guardar_y_cerrar(plantilla_resultado)

    auditoria["logs"].append(("success", "🎉 ¡Proceso de consolidación finalizado con éxito!"))
    return plantilla_resultado, auditoria
