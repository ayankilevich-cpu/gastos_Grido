"""
Dashboard Interactivo de Gastos - GRIDO
========================================
Conecta con Google Drive para leer Facturas_Master.xlsx en tiempo real.
Ejecutar con: streamlit run Dashboard_gastos.py
"""

import os
import io
import streamlit as st
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
from datetime import datetime, timedelta
from typing import Optional

# =============================================================================
# CONFIGURACIÓN
# =============================================================================

# ID del archivo en Google Drive (Facturas_Master.xlsx)
# Para obtenerlo: abrí el archivo en Drive → clic derecho → "Obtener enlace" → el ID está en la URL
DRIVE_FILE_ID = "17dK228V4ysQgl6dJLqmYRFDhqiCe7L1H41bd8kW1UbY"  # <- Pegar el ID del archivo aquí

# Ruta local (fallback si no hay conexión a Drive)
LOCAL_EXCEL_PATH = "/Users/alejandroyankilevich/Documents/MASTER DATA SCIENCE/Clases/GRIDO/Gastos/Facturas_Master.xlsx"

# Archivo de ventas mensuales (editar manualmente o desde el dashboard)
VENTAS_CSV_PATH = "/Users/alejandroyankilevich/Documents/MASTER DATA SCIENCE/Clases/GRIDO/Gastos/ventas_mensuales.csv"

# Credenciales de Google (Service Account)
SERVICE_ACCOUNT_FILE = "/Users/alejandroyankilevich/Documents/MASTER DATA SCIENCE/Clases/GRIDO/pipeline_facturas/facturas-474410-21a6dcd9907a.json"

# =============================================================================
# CONEXIÓN A GOOGLE DRIVE
# =============================================================================

@st.cache_resource
def get_drive_service():
    """Inicializa el servicio de Google Drive con Service Account."""
    try:
        from google.oauth2 import service_account
        from googleapiclient.discovery import build
        
        SCOPES = ["https://www.googleapis.com/auth/drive.readonly"]
        
        if not os.path.exists(SERVICE_ACCOUNT_FILE):
            st.warning("⚠️ No se encontró archivo de credenciales. Usando archivo local.")
            return None
            
        creds = service_account.Credentials.from_service_account_file(
            SERVICE_ACCOUNT_FILE, scopes=SCOPES
        )
        return build("drive", "v3", credentials=creds)
    except Exception as e:
        st.warning(f"⚠️ Error al conectar con Drive: {e}")
        return None


def download_excel_from_drive(file_id: str) -> Optional[bytes]:
    """
    Descarga el archivo desde Google Drive.
    Soporta tanto archivos .xlsx nativos como Google Sheets (los exporta a Excel).
    """
    try:
        from googleapiclient.http import MediaIoBaseDownload
        
        drive = get_drive_service()
        if drive is None:
            return None
        
        # Primero, obtener metadata para saber el tipo de archivo
        file_metadata = drive.files().get(fileId=file_id, fields="mimeType,name").execute()
        mime_type = file_metadata.get("mimeType", "")
        file_name = file_metadata.get("name", "unknown")
        
        buffer = io.BytesIO()
        
        # Si es un Google Sheets, exportar como Excel
        if mime_type == "application/vnd.google-apps.spreadsheet":
            st.sidebar.info(f"📊 Exportando Google Sheet: {file_name}")
            request = drive.files().export_media(
                fileId=file_id,
                mimeType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )
        else:
            # Archivo binario normal (xlsx, xls, etc.)
            request = drive.files().get_media(fileId=file_id)
        
        downloader = MediaIoBaseDownload(buffer, request)
        
        done = False
        while not done:
            _, done = downloader.next_chunk()
        
        return buffer.getvalue()
    except Exception as e:
        st.warning(f"⚠️ Error al descargar de Drive: {e}")
        return None


@st.cache_data(ttl=300)  # Cache por 5 minutos
def load_data() -> pd.DataFrame:
    """
    Carga los datos desde Google Drive o archivo local.
    El cache se refresca cada 5 minutos.
    """
    df = None
    source = "local"
    
    # Intentar cargar desde Drive si hay ID configurado
    if DRIVE_FILE_ID:
        excel_bytes = download_excel_from_drive(DRIVE_FILE_ID)
        if excel_bytes:
            df = pd.read_excel(io.BytesIO(excel_bytes))
            source = "Google Drive"
    
    # Fallback a archivo local
    if df is None and os.path.exists(LOCAL_EXCEL_PATH):
        df = pd.read_excel(LOCAL_EXCEL_PATH)
        source = "archivo local"
    
    if df is None:
        st.error("❌ No se pudo cargar el archivo de datos.")
        return pd.DataFrame()
    
    # Normalizar columnas
    df = normalize_columns(df)
    
    st.sidebar.success(f"✓ Datos cargados desde {source}")
    st.sidebar.caption(f"Última actualización: {datetime.now().strftime('%H:%M:%S')}")
    
    return df


def normalize_columns(df: pd.DataFrame) -> pd.DataFrame:
    """Normaliza y prepara las columnas del DataFrame."""
    
    # Mapeo flexible de nombres de columnas (ajustar según tu Excel)
    column_mapping = {
        # Proveedor
        'Proveedor': 'proveedor',
        'PROVEEDOR': 'proveedor',
        'supplier_name': 'proveedor',
        'Nombre Proveedor': 'proveedor',
        
        # CUIT
        'CUIT': 'cuit',
        'cuit': 'cuit',
        'supplier_cuit': 'cuit',
        
        # Fecha
        'Fecha': 'fecha',
        'FECHA': 'fecha',
        'fecha_factura': 'fecha',
        'invoice_fecha': 'fecha',
        
        # Número de factura
        'Numero': 'numero_factura',
        'NUMERO': 'numero_factura',
        'Nro Factura': 'numero_factura',
        'invoice_numero': 'numero_factura',
        
        # Tipo de factura
        'Tipo': 'tipo_factura',
        'TIPO': 'tipo_factura',
        'invoice_tipo': 'tipo_factura',
        
        # Montos
        'Neto': 'neto',
        'NETO': 'neto',
        'amounts_neto': 'neto',
        
        'IVA': 'iva',
        'iva': 'iva',
        'amounts_iva': 'iva',
        
        'Total': 'total',
        'TOTAL': 'total',
        'amounts_total': 'total',
        
        # Categoría
        'Categoria': 'categoria',
        'CATEGORIA': 'categoria',
        'category_code': 'categoria',
        'Rubro': 'categoria',
    }
    
    # Renombrar columnas que existan
    for old_name, new_name in column_mapping.items():
        if old_name in df.columns and new_name not in df.columns:
            df = df.rename(columns={old_name: new_name})
    
    # Convertir fecha si existe
    if 'fecha' in df.columns:
        df['fecha'] = pd.to_datetime(df['fecha'], errors='coerce')
        df['año'] = df['fecha'].dt.year
        df['mes'] = df['fecha'].dt.month
        df['mes_nombre'] = df['fecha'].dt.strftime('%B')
        df['semana'] = df['fecha'].dt.isocalendar().week
    
    # Asegurar que los montos sean numéricos
    for col in ['neto', 'iva', 'total']:
        if col in df.columns:
            df[col] = pd.to_numeric(df[col], errors='coerce').fillna(0)
    
    return df


# =============================================================================
# VENTAS MENSUALES
# =============================================================================

def load_ventas() -> pd.DataFrame:
    """Carga los datos de ventas mensuales desde el CSV."""
    if os.path.exists(VENTAS_CSV_PATH):
        df = pd.read_csv(VENTAS_CSV_PATH)
        df['periodo'] = df['año'].astype(str) + '-' + df['mes'].astype(str).str.zfill(2)
        return df
    return pd.DataFrame(columns=['año', 'mes', 'venta_pesos', 'venta_kilos', 'periodo'])


def save_ventas(df: pd.DataFrame):
    """Guarda los datos de ventas mensuales en el CSV."""
    cols = ['año', 'mes', 'venta_pesos', 'venta_kilos']
    df[cols].to_csv(VENTAS_CSV_PATH, index=False)


def get_ventas_periodo(df_ventas: pd.DataFrame, año: int, mes: int) -> dict:
    """Obtiene las ventas de un período específico."""
    row = df_ventas[(df_ventas['año'] == año) & (df_ventas['mes'] == mes)]
    if len(row) > 0:
        return {
            'venta_pesos': row['venta_pesos'].values[0],
            'venta_kilos': row['venta_kilos'].values[0]
        }
    return {'venta_pesos': 0, 'venta_kilos': 0}


def calcular_metricas_ventas(df_gastos: pd.DataFrame, df_ventas: pd.DataFrame) -> pd.DataFrame:
    """
    Calcula métricas de participación de gastos sobre ventas por mes.
    """
    if 'fecha' not in df_gastos.columns:
        return pd.DataFrame()
    
    # Agrupar gastos por mes
    df_temp = df_gastos.copy()
    df_temp['año'] = df_temp['fecha'].dt.year
    df_temp['mes'] = df_temp['fecha'].dt.month
    
    gastos_mes = df_temp.groupby(['año', 'mes']).agg({
        'total': 'sum'
    }).reset_index()
    gastos_mes.columns = ['año', 'mes', 'total_gastos']
    
    # Merge con ventas
    df_merged = gastos_mes.merge(df_ventas[['año', 'mes', 'venta_pesos', 'venta_kilos']], 
                                  on=['año', 'mes'], how='left')
    df_merged = df_merged.fillna(0)
    
    # Calcular métricas
    df_merged['participacion_pct'] = (df_merged['total_gastos'] / df_merged['venta_pesos'] * 100).replace([float('inf'), float('-inf')], 0).fillna(0)
    df_merged['kg_promedio'] = (df_merged['venta_pesos'] / df_merged['venta_kilos']).replace([float('inf'), float('-inf')], 0).fillna(0)
    df_merged['gastos_en_kg'] = (df_merged['total_gastos'] / df_merged['kg_promedio']).replace([float('inf'), float('-inf')], 0).fillna(0)
    df_merged['periodo'] = df_merged['año'].astype(str) + '-' + df_merged['mes'].astype(str).str.zfill(2)
    
    return df_merged


# =============================================================================
# COMPONENTES DEL DASHBOARD
# =============================================================================

def show_kpis(df: pd.DataFrame, df_filtered: pd.DataFrame):
    """Muestra los KPIs principales."""
    
    col1, col2, col3, col4 = st.columns(4)
    
    total_gastos = df_filtered['total'].sum() if 'total' in df_filtered.columns else 0
    num_facturas = len(df_filtered)
    proveedores_unicos = df_filtered['proveedor'].nunique() if 'proveedor' in df_filtered.columns else 0
    promedio_factura = total_gastos / num_facturas if num_facturas > 0 else 0
    
    with col1:
        st.metric(
            label="💰 Total Gastos",
            value=f"${total_gastos:,.0f}",
        )
    
    with col2:
        st.metric(
            label="📄 Facturas",
            value=f"{num_facturas:,}",
        )
    
    with col3:
        st.metric(
            label="🏢 Proveedores",
            value=f"{proveedores_unicos:,}",
        )
    
    with col4:
        st.metric(
            label="📊 Promedio/Factura",
            value=f"${promedio_factura:,.0f}",
        )


def show_gastos_por_categoria(df: pd.DataFrame):
    """Gráfico de gastos por categoría."""
    
    if 'categoria' not in df.columns or 'total' not in df.columns:
        st.warning("No hay datos de categoría disponibles.")
        return
    
    gastos_cat = df.groupby('categoria')['total'].sum().sort_values(ascending=True)
    
    fig = px.bar(
        x=gastos_cat.values,
        y=gastos_cat.index,
        orientation='h',
        title='Gastos por Categoría',
        labels={'x': 'Total ($)', 'y': 'Categoría'},
        color=gastos_cat.values,
        color_continuous_scale='Blues'
    )
    fig.update_layout(showlegend=False, height=400)
    st.plotly_chart(fig, width="stretch")


def show_evolucion_temporal(df: pd.DataFrame):
    """Gráfico de evolución temporal de gastos."""
    
    if 'fecha' not in df.columns or 'total' not in df.columns:
        st.warning("No hay datos de fecha disponibles.")
        return
    
    df_temp = df.copy()
    df_temp['mes_año'] = df_temp['fecha'].dt.to_period('M').astype(str)
    gastos_mensuales = df_temp.groupby('mes_año')['total'].sum().reset_index()
    
    fig = px.line(
        gastos_mensuales,
        x='mes_año',
        y='total',
        title='Evolución Mensual de Gastos',
        labels={'mes_año': 'Mes', 'total': 'Total ($)'},
        markers=True
    )
    fig.update_layout(height=400)
    st.plotly_chart(fig, width="stretch")


def show_top_proveedores(df: pd.DataFrame, top_n: int = 10):
    """Tabla de top proveedores por gasto."""
    
    if 'proveedor' not in df.columns or 'total' not in df.columns:
        st.warning("No hay datos de proveedor disponibles.")
        return
    
    top_prov = df.groupby('proveedor').agg({
        'total': 'sum',
        'proveedor': 'count'
    }).rename(columns={'proveedor': 'facturas'})
    
    top_prov = top_prov.sort_values('total', ascending=False).head(top_n)
    top_prov['total'] = top_prov['total'].apply(lambda x: f"${x:,.0f}")
    
    st.dataframe(top_prov, width="stretch")


def show_distribucion_pie(df: pd.DataFrame):
    """Gráfico de torta de distribución por categoría."""
    
    if 'categoria' not in df.columns or 'total' not in df.columns:
        return
    
    gastos_cat = df.groupby('categoria')['total'].sum()
    
    fig = px.pie(
        values=gastos_cat.values,
        names=gastos_cat.index,
        title='Distribución de Gastos',
        hole=0.4
    )
    fig.update_layout(height=400)
    st.plotly_chart(fig, width="stretch")


def show_tabla_detalle(df: pd.DataFrame):
    """Tabla con detalle de facturas."""
    
    st.subheader("📋 Detalle de Facturas")
    
    # Columnas a mostrar (ajustar según las disponibles)
    cols_to_show = []
    for col in ['fecha', 'proveedor', 'tipo_factura', 'numero_factura', 'total', 'categoria']:
        if col in df.columns:
            cols_to_show.append(col)
    
    if cols_to_show:
        df_show = df[cols_to_show].copy()
        if 'total' in df_show.columns:
            df_show['total'] = df_show['total'].apply(lambda x: f"${x:,.0f}" if pd.notna(x) else "-")
        st.dataframe(df_show, width="stretch", height=400)
    else:
        st.dataframe(df, width="stretch", height=400)


def show_kpis_ventas(df_gastos: pd.DataFrame, df_ventas: pd.DataFrame, df_filtered: pd.DataFrame):
    """Muestra KPIs de participación sobre ventas."""
    
    # Calcular métricas del período filtrado
    if 'fecha' not in df_filtered.columns or df_ventas.empty:
        return
    
    df_metricas = calcular_metricas_ventas(df_filtered, df_ventas)
    
    if df_metricas.empty:
        return
    
    # Totales del período
    total_gastos = df_metricas['total_gastos'].sum()
    total_ventas = df_metricas['venta_pesos'].sum()
    total_kilos = df_metricas['venta_kilos'].sum()
    
    if total_ventas > 0:
        participacion = (total_gastos / total_ventas) * 100
        kg_promedio = total_ventas / total_kilos if total_kilos > 0 else 0
        gastos_en_kg = total_gastos / kg_promedio if kg_promedio > 0 else 0
    else:
        participacion = 0
        kg_promedio = 0
        gastos_en_kg = 0
    
    st.subheader("📊 Participación sobre Ventas")
    
    col1, col2, col3, col4 = st.columns(4)
    
    with col1:
        st.metric(
            label="💵 Venta Total ($)",
            value=f"${total_ventas:,.0f}",
        )
    
    with col2:
        st.metric(
            label="⚖️ Venta (Kgs)",
            value=f"{total_kilos:,.0f}",
        )
    
    with col3:
        st.metric(
            label="📈 Participación Gastos",
            value=f"{participacion:.2f}%",
            help="Gastos como % de la venta"
        )
    
    with col4:
        st.metric(
            label="🧊 Gastos en Kgs",
            value=f"{gastos_en_kg:,.0f}",
            help=f"Kgs equivalentes (${kg_promedio:,.0f}/kg)"
        )


def show_participacion_por_categoria(df_gastos: pd.DataFrame, df_ventas: pd.DataFrame):
    """Muestra la participación de cada categoría sobre las ventas."""
    
    if 'categoria' not in df_gastos.columns or 'fecha' not in df_gastos.columns:
        return
    
    # Calcular ventas totales del período
    df_temp = df_gastos.copy()
    df_temp['año'] = df_temp['fecha'].dt.year
    df_temp['mes'] = df_temp['fecha'].dt.month
    
    # Obtener períodos únicos en los gastos
    periodos = df_temp[['año', 'mes']].drop_duplicates()
    
    # Sumar ventas de esos períodos
    df_ventas_periodo = df_ventas.merge(periodos, on=['año', 'mes'], how='inner')
    total_ventas = df_ventas_periodo['venta_pesos'].sum()
    
    if total_ventas == 0:
        st.warning("No hay datos de ventas para el período seleccionado.")
        return
    
    # Gastos por categoría
    gastos_cat = df_gastos.groupby('categoria')['total'].sum().reset_index()
    gastos_cat['participacion_pct'] = (gastos_cat['total'] / total_ventas) * 100
    gastos_cat = gastos_cat.sort_values('participacion_pct', ascending=True)
    
    fig = px.bar(
        gastos_cat,
        x='participacion_pct',
        y='categoria',
        orientation='h',
        title=f'Participación por Categoría (% sobre ${total_ventas:,.0f} de venta)',
        labels={'participacion_pct': 'Participación (%)', 'categoria': 'Categoría'},
        color='participacion_pct',
        color_continuous_scale='Reds',
        text=gastos_cat['participacion_pct'].apply(lambda x: f'{x:.2f}%')
    )
    fig.update_traces(textposition='outside')
    fig.update_layout(showlegend=False, height=400)
    st.plotly_chart(fig, width="stretch")


def show_evolucion_participacion(df_gastos: pd.DataFrame, df_ventas: pd.DataFrame):
    """Muestra la evolución mensual de la participación."""
    
    df_metricas = calcular_metricas_ventas(df_gastos, df_ventas)
    
    if df_metricas.empty:
        return
    
    # Filtrar períodos con ventas
    df_plot = df_metricas[df_metricas['venta_pesos'] > 0].copy()
    
    if df_plot.empty:
        st.info("No hay datos de ventas cargados para mostrar la evolución.")
        return
    
    fig = go.Figure()
    
    # Barras para gastos y ventas
    fig.add_trace(go.Bar(
        x=df_plot['periodo'],
        y=df_plot['venta_pesos'],
        name='Ventas ($)',
        marker_color='#2ecc71',
        opacity=0.7
    ))
    
    fig.add_trace(go.Bar(
        x=df_plot['periodo'],
        y=df_plot['total_gastos'],
        name='Gastos ($)',
        marker_color='#e74c3c',
        opacity=0.7
    ))
    
    # Línea para participación
    fig.add_trace(go.Scatter(
        x=df_plot['periodo'],
        y=df_plot['participacion_pct'],
        name='Participación (%)',
        yaxis='y2',
        mode='lines+markers',
        marker=dict(size=10),
        line=dict(color='#3498db', width=3)
    ))
    
    fig.update_layout(
        title='Evolución: Ventas vs Gastos y Participación',
        xaxis_title='Período',
        yaxis=dict(title='Monto ($)', side='left'),
        yaxis2=dict(title='Participación (%)', side='right', overlaying='y', showgrid=False),
        barmode='group',
        height=450,
        legend=dict(orientation='h', yanchor='bottom', y=1.02, xanchor='right', x=1)
    )
    
    st.plotly_chart(fig, width="stretch")


def show_gestion_ventas(df_ventas: pd.DataFrame):
    """Sección para gestionar las ventas mensuales."""
    
    st.subheader("📝 Gestión de Ventas Mensuales")
    
    # =========================================================
    # CARGA RÁPIDA - Mes anterior (el que recién cerró)
    # =========================================================
    from datetime import date
    hoy = date.today()
    # Calcular mes anterior
    if hoy.month == 1:
        mes_cerrado = 12
        año_cerrado = hoy.year - 1
    else:
        mes_cerrado = hoy.month - 1
        año_cerrado = hoy.year
    
    nombres_meses = ['Enero', 'Febrero', 'Marzo', 'Abril', 'Mayo', 'Junio', 
                     'Julio', 'Agosto', 'Septiembre', 'Octubre', 'Noviembre', 'Diciembre']
    
    st.markdown(f"### ⚡ Carga Rápida - {nombres_meses[mes_cerrado-1]} {año_cerrado}")
    
    # Obtener valores actuales del mes cerrado
    venta_mes_cerrado = get_ventas_periodo(df_ventas, año_cerrado, mes_cerrado)
    
    col_rapida1, col_rapida2, col_rapida3 = st.columns([1, 1, 1])
    
    with col_rapida1:
        venta_pesos_rapida = st.number_input(
            "💵 Venta en Pesos ($)", 
            min_value=0, 
            value=int(venta_mes_cerrado['venta_pesos']),
            step=1000000,
            key="venta_pesos_rapida",
            help=f"Venta total de {nombres_meses[mes_cerrado-1]} {año_cerrado}"
        )
    
    with col_rapida2:
        venta_kilos_rapida = st.number_input(
            "⚖️ Venta en Kilos (kg)", 
            min_value=0, 
            value=int(venta_mes_cerrado['venta_kilos']),
            step=500,
            key="venta_kilos_rapida",
            help=f"Kilos vendidos en {nombres_meses[mes_cerrado-1]} {año_cerrado}"
        )
    
    with col_rapida3:
        st.markdown("<br>", unsafe_allow_html=True)
        if st.button("💾 Guardar Mes Cerrado", type="primary", use_container_width=True):
            # Actualizar o agregar
            mask = (df_ventas['año'] == año_cerrado) & (df_ventas['mes'] == mes_cerrado)
            if mask.any():
                df_ventas.loc[mask, 'venta_pesos'] = venta_pesos_rapida
                df_ventas.loc[mask, 'venta_kilos'] = venta_kilos_rapida
            else:
                new_row = pd.DataFrame({
                    'año': [año_cerrado], 
                    'mes': [mes_cerrado], 
                    'venta_pesos': [venta_pesos_rapida], 
                    'venta_kilos': [venta_kilos_rapida]
                })
                df_ventas = pd.concat([df_ventas, new_row], ignore_index=True)
            
            save_ventas(df_ventas)
            st.success(f"✓ Venta de {nombres_meses[mes_cerrado-1]} {año_cerrado} guardada!")
            st.rerun()
    
    # Mostrar kg promedio calculado
    if venta_pesos_rapida > 0 and venta_kilos_rapida > 0:
        kg_prom = venta_pesos_rapida / venta_kilos_rapida
        st.info(f"📊 Kg promedio calculado: **${kg_prom:,.0f}/kg**")
    
    st.markdown("---")
    
    # =========================================================
    # CARGA MANUAL - Otros meses
    # =========================================================
    st.markdown("### 📅 Cargar Otro Mes")
    
    col1, col2 = st.columns([1, 2])
    
    with col1:
        st.markdown("**Agregar/Editar Venta:**")
        
        año = st.selectbox("Año", options=list(range(2025, 2031)), index=0)
        mes = st.selectbox("Mes", options=list(range(1, 13)), format_func=lambda x: 
            ['Enero', 'Febrero', 'Marzo', 'Abril', 'Mayo', 'Junio', 
             'Julio', 'Agosto', 'Septiembre', 'Octubre', 'Noviembre', 'Diciembre'][x-1])
        
        # Obtener valores actuales
        venta_actual = get_ventas_periodo(df_ventas, año, mes)
        
        venta_pesos = st.number_input("Venta en Pesos ($)", 
                                       min_value=0, 
                                       value=int(venta_actual['venta_pesos']),
                                       step=100000)
        venta_kilos = st.number_input("Venta en Kilos (kg)", 
                                       min_value=0, 
                                       value=int(venta_actual['venta_kilos']),
                                       step=100)
        
        if st.button("💾 Guardar Venta"):
            # Actualizar o agregar
            mask = (df_ventas['año'] == año) & (df_ventas['mes'] == mes)
            if mask.any():
                df_ventas.loc[mask, 'venta_pesos'] = venta_pesos
                df_ventas.loc[mask, 'venta_kilos'] = venta_kilos
            else:
                new_row = pd.DataFrame({
                    'año': [año], 
                    'mes': [mes], 
                    'venta_pesos': [venta_pesos], 
                    'venta_kilos': [venta_kilos]
                })
                df_ventas = pd.concat([df_ventas, new_row], ignore_index=True)
            
            save_ventas(df_ventas)
            st.success(f"✓ Venta de {mes}/{año} guardada!")
            st.rerun()
    
    with col2:
        st.markdown("**Ventas Registradas:**")
        
        # Mostrar solo períodos con datos
        df_show = df_ventas[df_ventas['venta_pesos'] > 0].copy()
        
        if not df_show.empty:
            df_show = df_show.sort_values(['año', 'mes'], ascending=False)
            df_show['Período'] = df_show['año'].astype(str) + '-' + df_show['mes'].astype(str).str.zfill(2)
            df_show['Venta ($)'] = df_show['venta_pesos'].apply(lambda x: f"${x:,.0f}")
            df_show['Kilos'] = df_show['venta_kilos'].apply(lambda x: f"{x:,.0f}")
            df_show['$/Kg'] = (df_show['venta_pesos'] / df_show['venta_kilos']).apply(lambda x: f"${x:,.0f}" if x > 0 else "-")
            
            st.dataframe(
                df_show[['Período', 'Venta ($)', 'Kilos', '$/Kg']],
                width="stretch",
                height=300,
                hide_index=True
            )
        else:
            st.info("No hay ventas registradas. Agregá datos usando el formulario.")


# =============================================================================
# FILTROS
# =============================================================================

def apply_filters(df: pd.DataFrame) -> pd.DataFrame:
    """Aplica filtros desde el sidebar."""
    
    st.sidebar.header("🔍 Filtros")
    
    df_filtered = df.copy()
    
    # Filtro por fecha
    if 'fecha' in df.columns:
        st.sidebar.subheader("Período")
        min_date = df['fecha'].min()
        max_date = df['fecha'].max()
        
        if pd.notna(min_date) and pd.notna(max_date):
            date_range = st.sidebar.date_input(
                "Rango de fechas",
                value=(min_date, max_date),
                min_value=min_date,
                max_value=max_date
            )
            if len(date_range) == 2:
                df_filtered = df_filtered[
                    (df_filtered['fecha'] >= pd.Timestamp(date_range[0])) &
                    (df_filtered['fecha'] <= pd.Timestamp(date_range[1]))
                ]
    
    # Filtro por categoría
    if 'categoria' in df.columns:
        categorias = ['Todas'] + sorted(df['categoria'].dropna().unique().tolist())
        cat_selected = st.sidebar.selectbox("Categoría", categorias)
        if cat_selected != 'Todas':
            df_filtered = df_filtered[df_filtered['categoria'] == cat_selected]
    
    # Filtro por proveedor
    if 'proveedor' in df.columns:
        proveedores = ['Todos'] + sorted(df['proveedor'].dropna().unique().tolist())
        prov_selected = st.sidebar.selectbox("Proveedor", proveedores)
        if prov_selected != 'Todos':
            df_filtered = df_filtered[df_filtered['proveedor'] == prov_selected]
    
    # Filtro por monto
    if 'total' in df.columns:
        st.sidebar.subheader("Monto")
        min_monto = float(df['total'].min()) if pd.notna(df['total'].min()) else 0
        max_monto = float(df['total'].max()) if pd.notna(df['total'].max()) else 100000
        
        monto_range = st.sidebar.slider(
            "Rango de monto",
            min_value=min_monto,
            max_value=max_monto,
            value=(min_monto, max_monto),
            format="$%.0f"
        )
        df_filtered = df_filtered[
            (df_filtered['total'] >= monto_range[0]) &
            (df_filtered['total'] <= monto_range[1])
        ]
    
    return df_filtered


# =============================================================================
# MAIN
# =============================================================================

def main():
    st.set_page_config(
        page_title="Dashboard Gastos - GRIDO",
        page_icon="💰",
        layout="wide",
        initial_sidebar_state="expanded"
    )
    
    st.title("💰 Dashboard de Gastos - GRIDO")
    
    # Tabs principales
    tab1, tab2, tab3 = st.tabs(["📊 Dashboard", "📈 Análisis de Participación", "📝 Gestión de Ventas"])
    
    # Botón para refrescar datos
    if st.sidebar.button("🔄 Refrescar Datos"):
        st.cache_data.clear()
        st.rerun()
    
    # Cargar datos
    df = load_data()
    df_ventas = load_ventas()
    
    if df.empty:
        st.error("No hay datos para mostrar. Verifica la conexión con Drive o el archivo local.")
        st.stop()
    
    # Mostrar columnas disponibles (debug)
    with st.sidebar.expander("ℹ️ Columnas disponibles"):
        st.write(list(df.columns))
    
    # Aplicar filtros
    df_filtered = apply_filters(df)
    
    st.sidebar.markdown("---")
    st.sidebar.caption(f"Mostrando {len(df_filtered)} de {len(df)} registros")
    
    # =================================================================
    # TAB 1: Dashboard Principal
    # =================================================================
    with tab1:
        # KPIs
        show_kpis(df, df_filtered)
        
        st.markdown("---")
        
        # Gráficos
        col1, col2 = st.columns(2)
        
        with col1:
            show_gastos_por_categoria(df_filtered)
        
        with col2:
            show_distribucion_pie(df_filtered)
        
        # Evolución temporal
        show_evolucion_temporal(df_filtered)
        
        # Top proveedores
        col1, col2 = st.columns([2, 1])
        
        with col1:
            st.subheader("🏆 Top 10 Proveedores")
            show_top_proveedores(df_filtered, top_n=10)
        
        with col2:
            st.subheader("📈 Estadísticas")
            if 'total' in df_filtered.columns:
                st.write(df_filtered['total'].describe().to_frame().rename(columns={'total': 'Monto ($)'}))
        
        # Tabla de detalle
        st.markdown("---")
        show_tabla_detalle(df_filtered)
    
    # =================================================================
    # TAB 2: Análisis de Participación sobre Ventas
    # =================================================================
    with tab2:
        st.markdown("### Análisis de Gastos vs Ventas")
        st.info("💡 Los gastos se comparan contra las ventas del mismo período para calcular la participación.")
        
        # KPIs de ventas
        show_kpis_ventas(df, df_ventas, df_filtered)
        
        st.markdown("---")
        
        # Evolución de participación
        show_evolucion_participacion(df_filtered, df_ventas)
        
        st.markdown("---")
        
        # Participación por categoría
        show_participacion_por_categoria(df_filtered, df_ventas)
        
        # Tabla resumen mensual
        st.subheader("📋 Resumen Mensual")
        df_metricas = calcular_metricas_ventas(df_filtered, df_ventas)
        
        if not df_metricas.empty:
            df_show = df_metricas[df_metricas['venta_pesos'] > 0].copy()
            if not df_show.empty:
                df_show = df_show.sort_values('periodo', ascending=False)
                df_show['Período'] = df_show['periodo']
                df_show['Gastos'] = df_show['total_gastos'].apply(lambda x: f"${x:,.0f}")
                df_show['Ventas'] = df_show['venta_pesos'].apply(lambda x: f"${x:,.0f}")
                df_show['Participación'] = df_show['participacion_pct'].apply(lambda x: f"{x:.2f}%")
                df_show['Kg Promedio'] = df_show['kg_promedio'].apply(lambda x: f"${x:,.0f}")
                df_show['Gastos (Kg)'] = df_show['gastos_en_kg'].apply(lambda x: f"{x:,.0f}")
                
                st.dataframe(
                    df_show[['Período', 'Gastos', 'Ventas', 'Participación', 'Kg Promedio', 'Gastos (Kg)']],
                    width="stretch",
                    hide_index=True
                )
            else:
                st.warning("No hay ventas registradas para los períodos con gastos. Cargá las ventas en la pestaña 'Gestión de Ventas'.")
    
    # =================================================================
    # TAB 3: Gestión de Ventas
    # =================================================================
    with tab3:
        show_gestion_ventas(df_ventas)
    
    # Footer
    st.markdown("---")
    st.caption("Dashboard generado automáticamente desde Facturas_Master.xlsx | Ventas desde ventas_mensuales.csv")


if __name__ == "__main__":
    main()
