import streamlit as st
import pandas as pd
import os

# Título de la página
st.set_page_config(page_title="Editor de Datos", layout="wide")
st.title("📝 Editor de Datos Financieros")
st.write("Aquí puedes modificar directamente los datos de ingresos, cuentas por pagar y saldos iniciales.")

# Ruta al archivo de Excel
archivo_excel = 'tesoreria.xlsx'

try:
    # Cargar todas las hojas del archivo Excel
    df_saldos = pd.read_excel(archivo_excel, sheet_name='saldos')
    df_pagar = pd.read_excel(archivo_excel, sheet_name='cuentasxpagar')
    df_ingresos = pd.read_excel(archivo_excel, sheet_name='ingresos')

    # --- Editor de Saldos ---
    st.subheader("Saldos Iniciales de Cuentas")
    # st.data_editor crea una tabla editable.
    # num_rows="dynamic" permite al usuario agregar y eliminar filas.
    edited_saldos = st.data_editor(df_saldos, num_rows="dynamic", key="saldos_editor")

    # --- Editor de Cuentas por Pagar ---
    st.subheader("Cuentas por Pagar")
    edited_pagar = st.data_editor(
    df_pagar,
    column_config={
        "fecha_vencimiento": st.column_config.DateColumn(
            "Fecha Vencimiento",
            format="YYYY-MM-DD",
        )
    },
    num_rows="dynamic",
    key="pagar_editor"
    )
    
    # --- Editor de Ingresos ---
    st.subheader("Ingresos Programados")
    edited_ingresos = st.data_editor(
    df_ingresos,
    column_config={
        "fecha_estimada": st.column_config.DateColumn(
            "Fecha Estimada",
            format="YYYY-MM-DD",
        )
    },
    num_rows="dynamic",
    key="ingresos_editor"
    )

    # --- Botón para Guardar Cambios ---
    if st.button("💾 Guardar Todos los Cambios", key="save_data"):
        with pd.ExcelWriter(archivo_excel, engine='xlsxwriter') as writer:
            edited_saldos.to_excel(writer, sheet_name='saldos', index=False)
            edited_pagar.to_excel(writer, sheet_name='cuentasxpagar', index=False)
            edited_ingresos.to_excel(writer, sheet_name='ingresos', index=False)
        
        st.cache_data.clear()
        
        st.success("✅ ¡Cambios guardados! Ahora puedes volver al Dashboard y ejecutar la simulación de nuevo.")

except FileNotFoundError:
    st.error(f"❌ ERROR: No se pudo encontrar el archivo '{archivo_excel}'. Asegúrate de que esté en la misma carpeta que tu script principal.")
except Exception as e:
    st.error(f"❌ Ocurrió un error al cargar los datos: {e}")

