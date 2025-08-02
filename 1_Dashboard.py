
## !pip install xlsxwriter
## !pip install plotly

import pandas as pd
import streamlit as st
import plotly.express as px

# --- FASE 1 & 2 DENTRO DE UNA SOLA FUNCIÓN ---

# Etiquetamos esta función para poder controlar su memoria caché
@st.cache_data

def cargar_datos_excel():
    """Lee todas las hojas del archivo Excel y las devuelve como DataFrames."""
    archivo_excel = 'tesoreria.xlsx'
    df_saldos = pd.read_excel(archivo_excel, sheet_name='saldos')
    df_pagar = pd.read_excel(archivo_excel, sheet_name='cuentasxpagar')
    df_ingresos = pd.read_excel(archivo_excel, sheet_name='ingresos')
    return df_saldos, df_pagar, df_ingresos

def ejecutar_simulacion_optimizada():
    """Motor de simulación que ahora usa la función de carga de datos cacheados."""
    try:
        # Obtenemos los datos desde nuestra nueva función de carga
        df_saldos, df_pagar, df_ingresos = cargar_datos_excel()

        # --- LIMPIEZA DE DATOS (La lógica interna no cambia) ---
        def limpiar_datos(df, columnas_fecha=[], columnas_monto=[]):
            df.columns = df.columns.str.lower().str.strip()
            for col in columnas_fecha:
                if col in df.columns:
                    df[col] = pd.to_datetime(df[col], errors='coerce').dt.normalize()
            for col in columnas_monto:
                if col in df.columns:
                    df[col] = pd.to_numeric(df[col], errors='coerce')
            return df

        df_saldos = limpiar_datos(df_saldos, columnas_monto=['saldo_actual'])
        df_pagar = limpiar_datos(df_pagar, columnas_fecha=['fecha_vencimiento'], columnas_monto=['monto'])
        df_ingresos = limpiar_datos(df_ingresos, columnas_fecha=['fecha_estimada'], columnas_monto=['monto_esperado'])

        # --- El resto del motor de simulación continúa exactamente igual... ---
        saldos_por_cuenta = df_saldos.set_index('cod_cuenta')['saldo_actual'].to_dict()
        fecha_inicio = pd.to_datetime('today').normalize()
        
        todos_los_movimientos = []
        for _, ingreso in df_ingresos.iterrows():
            todos_los_movimientos.append({'fecha': ingreso['fecha_estimada'], 'tipo': 'INGRESO', 'concepto': ingreso['concepto'], 'monto': ingreso['monto_esperado'], 'cod_cuenta': ingreso['cod_cuenta']})
        for _, egreso in df_pagar.iterrows():
            todos_los_movimientos.append({'fecha': egreso['fecha_vencimiento'], 'tipo': 'EGRESO', 'concepto': egreso['concepto'], 'monto': egreso['monto']})
        
        df_movimientos = pd.DataFrame(todos_los_movimientos).sort_values(by='fecha')
        
        plan_de_pagos_final = []
        historial_saldos_diarios = []
        
        for fecha_actual in pd.date_range(start=fecha_inicio, end=df_movimientos['fecha'].max()):
            ingresos_del_dia = df_movimientos[(df_movimientos['fecha'] == fecha_actual) & (df_movimientos['tipo'] == 'INGRESO')]
            for _, ingreso in ingresos_del_dia.iterrows():
                cuenta_destino = ingreso['cod_cuenta']
                if cuenta_destino in saldos_por_cuenta:
                    saldos_por_cuenta[cuenta_destino] += ingreso['monto']
            
            total_efectivo = sum(saldos_por_cuenta.values())
            limite_por_cuenta = total_efectivo * 0.35
            cuentas_ordenadas_rebalanceo = sorted(saldos_por_cuenta.items(), key=lambda item: item[1], reverse=True)
            if len(cuentas_ordenadas_rebalanceo) > 1:
                cuenta_rica, saldo_rico = cuentas_ordenadas_rebalanceo[0]
                if saldo_rico > limite_por_cuenta:
                    exceso = saldo_rico - limite_por_cuenta
                    cuenta_pobre, _ = cuentas_ordenadas_rebalanceo[-1]
                    saldos_por_cuenta[cuenta_rica] -= exceso
                    saldos_por_cuenta[cuenta_pobre] += exceso
                    plan_de_pagos_final.append({'fecha': fecha_actual, 'concepto': f'Balanceo hacia {cuenta_pobre}', 'monto': exceso, 'tipo_movimiento': 'SALIDA', 'cuenta_afectada': cuenta_rica, 'estado': 'TRANSFERENCIA'})
                    plan_de_pagos_final.append({'fecha': fecha_actual, 'concepto': f'Balanceo desde {cuenta_rica}', 'monto': exceso, 'tipo_movimiento': 'ENTRADA', 'cuenta_afectada': cuenta_pobre, 'estado': 'TRANSFERENCIA'})

            egresos_del_dia = df_movimientos[(df_movimientos['fecha'] == fecha_actual) & (df_movimientos['tipo'] == 'EGRESO')]
            egresos_del_dia = egresos_del_dia.sort_values(by='monto', ascending=False)
            
            for _, egreso in egresos_del_dia.iterrows():
                monto_a_pagar = egreso['monto']
                pago_realizado = False
                
                cuentas_ordenadas = sorted(saldos_por_cuenta.items(), key=lambda item: item[1], reverse=True)
                for cuenta, saldo in cuentas_ordenadas:
                    if saldo >= monto_a_pagar:
                        saldos_por_cuenta[cuenta] -= monto_a_pagar
                        plan_de_pagos_final.append({'fecha': fecha_actual, 'concepto': egreso['concepto'], 'monto': monto_a_pagar, 'tipo_movimiento': 'SALIDA', 'cuenta_afectada': cuenta, 'estado': 'PAGADO'})
                        pago_realizado = True
                        break
                
                if pago_realizado: continue

                total_efectivo_actual = sum(saldos_por_cuenta.values())
                if total_efectivo_actual >= monto_a_pagar:
                    cuenta_destino_pago, saldo_destino = cuentas_ordenadas[0]
                    monto_necesario = monto_a_pagar - saldo_destino
                    
                    for cuenta_origen, saldo_origen in cuentas_ordenadas[1:]:
                        monto_a_transferir = min(monto_necesario, saldo_origen)
                        if monto_a_transferir > 0:
                            saldos_por_cuenta[cuenta_origen] -= monto_a_transferir
                            saldos_por_cuenta[cuenta_destino_pago] += monto_a_transferir
                            plan_de_pagos_final.append({'fecha': fecha_actual, 'concepto': f'Traslado para pago hacia {cuenta_destino_pago}', 'monto': monto_a_transferir, 'tipo_movimiento': 'SALIDA', 'cuenta_afectada': cuenta_origen, 'estado': 'TRANSFERENCIA'})
                            plan_de_pagos_final.append({'fecha': fecha_actual, 'concepto': f'Traslado para pago desde {cuenta_origen}', 'monto': monto_a_transferir, 'tipo_movimiento': 'ENTRADA', 'cuenta_afectada': cuenta_destino_pago, 'estado': 'TRANSFERENCIA'})
                            monto_necesario -= monto_a_transferir
                        if monto_necesario <= 0: break
                    
                    saldos_por_cuenta[cuenta_destino_pago] -= monto_a_pagar
                    plan_de_pagos_final.append({'fecha': fecha_actual, 'concepto': egreso['concepto'], 'monto': monto_a_pagar, 'tipo_movimiento': 'SALIDA', 'cuenta_afectada': cuenta_destino_pago, 'estado': 'PAGADO (CON TRASLADO)'})
                else:
                    plan_de_pagos_final.append({'fecha': fecha_actual, 'concepto': egreso['concepto'], 'monto': monto_a_pagar, 'tipo_movimiento': 'NINGUNO', 'cuenta_afectada': 'NINGUNA', 'estado': 'PENDIENTE (FONDOS INSUFICIENTES)'})

            saldos_de_cierre = saldos_por_cuenta.copy()
            saldos_de_cierre['fecha'] = fecha_actual
            historial_saldos_diarios.append(saldos_de_cierre)
            
        df_plan_pagos = pd.DataFrame(plan_de_pagos_final)
        df_historial_saldos = pd.DataFrame(historial_saldos_diarios)
        
        return df_plan_pagos, df_historial_saldos

    except Exception as e:
        st.error(f"❌ ERROR: Ocurrió un problema durante la simulación. Detalle: {e}")
        return None, None

# -----------------------------------------------------------------------------
# |||||||||||||| FASE 3- INTERFAZ STREAMLIT |||||||||||||||||||||||||||||||||||
# -----------------------------------------------------------------------------

st.set_page_config(page_title="Dashboard de Tesorería", layout="wide")
st.title("📊 Dashboard de Simulación de Tesorería")

# 1. Inicializar la memoria de la sesión (si no existe)
# Esto asegura que las variables persistan entre recargas.
if 'df_plan_pagos' not in st.session_state:
    st.session_state.df_plan_pagos = None
if 'df_historial_saldos' not in st.session_state:
    st.session_state.df_historial_saldos = None

# 2. Botón para ejecutar la simulación

# Cuando se presiona, ejecuta la simulación y guarda los resultados en la memoria.
if st.button("🚀 Ejecutar Simulación Optimizada", key="run_simulation"):
    with st.spinner('Realizando simulación optimizada...'):
        st.session_state.df_plan_pagos, st.session_state.df_historial_saldos = ejecutar_simulacion_optimizada()

# 3. Lógica de visualización
# Esta parte ahora se ejecuta siempre, leyendo los datos desde la memoria de sesión.
# Así, no depende de si el botón se ha presionado en esta recarga.
if st.session_state.df_plan_pagos is not None and not st.session_state.df_plan_pagos.empty:
    st.success("✅ ¡Simulación completada!")

# -------------- RESUMEN DE PAGOS ---------------------------------------------

                # --- Resumen y Detalle de Movimientos ---
    st.header("📊 Resumen Diario de Movimientos")
    st.info("Haz clic en una fila del resumen para ver el detalle de ese día a continuación.")
    
    df_plan_pagos = st.session_state.df_plan_pagos
    df_plan_pagos['fecha'] = pd.to_datetime(df_plan_pagos['fecha'])
    
    resumen_agrupado = df_plan_pagos.groupby(['fecha', 'tipo_movimiento'])['monto'].sum().unstack(fill_value=0)
    if 'ENTRADA' not in resumen_agrupado: resumen_agrupado['ENTRADA'] = 0
    if 'SALIDA' not in resumen_agrupado: resumen_agrupado['SALIDA'] = 0
    
    df_resumen_diario = resumen_agrupado[['ENTRADA', 'SALIDA']]
    df_resumen_diario['Flujo Neto'] = df_resumen_diario['ENTRADA'] - df_resumen_diario['SALIDA']
    df_resumen_diario.index.name = 'Fecha'
    
    evento = st.dataframe(
        df_resumen_diario.style.format("${:,.2f}"),
        on_select="rerun",
        selection_mode="single-row"
    )
    
    st.header("🔍 Detalle del Día Seleccionado")
    
    if evento.selection.rows:
        fila_seleccionada_idx = evento.selection.rows[0]
        fecha_seleccionada = df_resumen_diario.index[fila_seleccionada_idx]
        st.write(f"Mostrando todos los movimientos para el día **{fecha_seleccionada.strftime('%Y-%m-%d')}**")
        df_detalle_dia = df_plan_pagos[df_plan_pagos['fecha'] == fecha_seleccionada]
        st.dataframe(df_detalle_dia.style.format({'monto': "${:,.2f}"}))
    else:
        st.info("Selecciona una fila en la tabla de resumen para ver el detalle.")

        
# -------------- ALERTA PAGOS PENDIENTES --------------------------------------

        pagos_realmente_pendientes = df_plan_pagos[df_plan_pagos['estado'] == 'PENDIENTE (FONDOS INSUFICIENTES)']
        
        if not pagos_realmente_pendientes.empty:
            st.warning("⚠️ ¡Atención! Los siguientes pagos no pudieron ser cubiertos por falta de fondos suficientes en el total de las cuentas.")
            st.dataframe(pagos_realmente_pendientes.style.format({'monto': "${:,.2f}"}))

# -------------- RESUMEN DE SALDOS FINALES ------------------------------------

        st.header("🏦 Resumen de Saldos y Concentración")
        if df_historial_saldos is not None and not df_historial_saldos.empty:
            
            # 1. Obtenemos los saldos finales de la simulación
            saldos_finales = df_historial_saldos.iloc[-1].drop('fecha')
            
            # 2. Calculamos el total de efectivo en todas las cuentas
            total_efectivo = saldos_finales.sum()
            
            # 3. Creamos un nuevo DataFrame para mostrar el resumen
            df_resumen = pd.DataFrame(saldos_finales).reset_index()
            df_resumen.columns = ['Cuenta', 'Saldo Final']
            
            # 4. Calculamos y añadimos la columna de % de Concentración
            df_resumen['% Concentración'] = (df_resumen['Saldo Final'] / total_efectivo)
            
            # 5. Creamos y añadimos la fila con el Total General
            total_row = pd.DataFrame([{'Cuenta': 'TOTAL GENERAL', 'Saldo Final': total_efectivo, '% Concentración': 1.0}])
            df_resumen_final = pd.concat([df_resumen, total_row], ignore_index=True)
            
            # 6. Mostramos la tabla final con el formato de moneda y porcentaje
            st.dataframe(df_resumen_final.style.format({
                "Saldo Final": "${:,.2f}",
                "% Concentración": "{:.2%}"
            }))               
            
# --- Gráfico de evolución de saldos por cuenta ---

            st.header("🌊 Proyección de Saldos por Cuenta")
            df_grafico_saldos = df_historial_saldos.set_index('fecha')
            st.line_chart(df_grafico_saldos)

        # --- Botón de Descarga para el Plan de Pagos ---
        from io import BytesIO
        output = BytesIO()
        with pd.ExcelWriter(output, engine='xlsxwriter') as writer:
            df_plan_pagos.to_excel(writer, index=False, sheet_name='PlanDePagos')
        
        st.download_button(
            label="📥 Descargar Plan de Pagos en Excel",
            data=output.getvalue(),
            file_name="plan_de_pagos_sugerido.xlsx"
        )

    elif df_plan_pagos is not None:
        st.info("No hay datos para simular.")