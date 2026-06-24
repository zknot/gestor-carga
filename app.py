import streamlit as st
import pandas as pd
import re
import io

# 1. CONFIGURACIÓN INICIAL
st.set_page_config(
    layout="wide", 
    page_title="Gestor de Carga",
    initial_sidebar_state="collapsed"
)

st.title("🚛 Gestor de Carga: Filtros y Consolidación")

# 2. FUNCIONES DE APOYO
def extraer_datos(texto):
    """Limpia el nombre y extrae el número de cliente."""
    texto = str(texto)
    match = re.match(r'^(\d{2,4})\s-\s', texto)
    num_cliente = match.group(1) if match else "N/A"
    nombre = re.sub(r'^\d+\s-\s', '', texto)
    nombre = re.sub(r'\s-\s(Interior|AGREGADO|\d+)', '', nombre, flags=re.IGNORECASE)
    return pd.Series([num_cliente, nombre.strip()])

def obtener_deposito(id_doc):
    """Clasifica el pedido por depósito."""
    id_str = str(id_doc)
    if id_str.startswith('P1101'): return 'Depósito 1 (P1101)'
    if id_str.startswith('P2202'): return 'Depósito 2 (P2202)'
    return 'Otro'

# 3. INTERFAZ Y LÓGICA DE DATOS
uploaded_file = st.file_uploader("Sube tu archivo (Excel o CSV)", type=["xlsx", "csv"])

if uploaded_file:
    # Carga y Limpieza
    df = pd.read_excel(uploaded_file) if uploaded_file.name.endswith('.xlsx') else pd.read_csv(uploaded_file)
    df['Estado'] = df['Estado'].astype(str).str.upper().str.strip()
    
    # Procesamiento
    df[['Num.Cliente', 'Nombre_Limpio']] = df['Cliente'].apply(extraer_datos)
    df['Deposito'] = df['ID Documento'].apply(obtener_deposito)
    
    # Sidebar Filtros
    st.sidebar.header("Filtro de Estados")
    ESTADOS_MAESTROS = ["FACTURADO", "DESPACHADO", "PENDIENTE", "CANCELADO", "ENTREGADO", "REABIERTO", "TERMINADO CON FALTANTES", "INGRESADO"]
    
    seleccionados = [estado for estado in ESTADOS_MAESTROS if st.sidebar.checkbox(estado, value=True)]
    
    df_filtrado = df[df['Estado'].isin(seleccionados)].copy()
    
    if df_filtrado.empty:
        st.warning("No hay datos para mostrar con los filtros seleccionados.")
    else:
        # Agrupación
        df_filtrado['Detalle_Pedido'] = df_filtrado['ID Documento'].astype(str) + " (" + df_filtrado['Estado'].astype(str) + ")"
        df_agrupado = df_filtrado.groupby(['Num.Cliente', 'Nombre_Limpio'], as_index=False).agg({
            'Detalle_Pedido': lambda x: ' | '.join(x),
            'Cliente': 'count' 
        })
        df_agrupado.columns = ['Num.Cliente', 'Cliente', 'Pedidos (ID + Estado)', 'Total Cantidad']
        
        # Resumen
        st.write("---")
        st.subheader("📊 Resumen de la Carga")
        c1, c2, c3, c4 = st.columns(4)
        c1.metric("Clientes", len(df_agrupado))
        c2.metric("Total Pedidos", df_filtrado.shape[0])
        c3.metric("Depósito 1", df_filtrado[df_filtrado['Deposito'] == 'Depósito 1 (P1101)'].shape[0])
        c4.metric("Depósito 2", df_filtrado[df_filtrado['Deposito'] == 'Depósito 2 (P2202)'].shape[0])
        
        # Tabla Editable
    # 7. EXPORTACIÓN DE HOJA DE CARGA (SIEMPRE DISPONIBLE)
    st.write("---")
    st.subheader("📦 Gestión de Salida")
    
    # Preparamos el Excel "Limpio"
    buffer_carga = io.BytesIO()
    with pd.ExcelWriter(buffer_carga, engine='xlsxwriter') as writer:
        df_agrupado.to_excel(writer, index=False, sheet_name='Hoja_de_Carga')
        # Formato básico para que se vea limpio
        worksheet = writer.sheets['Hoja_de_Carga']
        worksheet.set_column('A:D', 20)

    st.download_button(
        label="🖨️ Descargar Hoja de Carga (Lista Limpia)",
        data=buffer_carga.getvalue(),
        file_name="Hoja_de_Carga_Completa.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )

    # 8. TABLA EDITABLE PARA FACTURACIÓN (INDEPENDIENTE)
   # 8. TABLA EDITABLE CON REMITOS
    st.write("---")
    st.write("### 📝 Gestión de Facturación y Remitos")
    
    # Aseguramos que las columnas de edición existan
    if 'Facturado' not in df_agrupado.columns:
        df_agrupado['Facturado'] = False
    if 'Remito' not in df_agrupado.columns:
        df_agrupado['Remito'] = "" # Inicializamos vacío
        
    df_editado = st.data_editor(
        df_agrupado,
        column_config={
            "Facturado": st.column_config.CheckboxColumn("Facturado", default=False),
            "Remito": st.column_config.TextColumn("Remito", help="Ingresa el número de remito aquí")
        },
        disabled=["Num.Cliente", "Cliente", "Pedidos (ID + Estado)", "Total Cantidad"],
        use_container_width=True
    )

    # Botón para exportar solo los seleccionados
    df_a_facturar = df_editado[df_editado['Facturado'] == True]
    
    if not df_a_facturar.empty:
        buffer_fact = io.BytesIO()
        with pd.ExcelWriter(buffer_fact, engine='xlsxwriter') as writer:
            # Ahora el Excel incluirá automáticamente la columna 'Remito' que editaste
            df_a_facturar.to_excel(writer, index=False, sheet_name='Facturacion')
            
        st.download_button(
            label="📥 Descargar Listado de Facturación (con Remitos)",
            data=buffer_fact.getvalue(),
            file_name="Listado_Facturacion.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )
    else:
        st.info("Marca los checkboxes y completa los remitos para habilitar la descarga.")