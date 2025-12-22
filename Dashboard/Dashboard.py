import streamlit as st
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import numpy as np
from datetime import date, time, timedelta
from plotly.subplots import make_subplots

# --- Configuración de la página y sesión ---
st.set_page_config(
    page_title="Dashboard de Reparaciones",
    layout="wide",
    initial_sidebar_state="expanded"
)

# Inicializar variables de sesión con valores por defecto
if 'goal_multiplier' not in st.session_state:
    st.session_state['goal_multiplier'] = 7  # Meta por día por reparador
if 'goal_multiplier_semana' not in st.session_state:
    st.session_state['goal_multiplier_semana'] = 42 # Meta por semana
if 'goal_multiplier_mes' not in st.session_state:
    st.session_state['goal_multiplier_mes'] = 164 # Meta por mes

# --- Título del Dashboard ---
st.title("Dashboard de Rendimiento de Reparaciones 🛠️")
st.markdown("Analiza la productividad de tu equipo y el estado de las unidades.")

# --- Carga de archivos y procesamiento ---
uploaded_file = st.file_uploader("Sube tu archivo Excel (Dashboard.xlsx)", type=["xlsx", "xls"])

if uploaded_file:
    xls = pd.ExcelFile(uploaded_file)
    sheets = xls.sheet_names
    
    st.success("Archivos cargados correctamente.")
    
    if 'data1' in sheets and 'data2' in sheets:
        df_data1 = pd.read_excel(xls, sheet_name='data1')
        df_data2 = pd.read_excel(xls, sheet_name='data2')
        
        df = pd.merge(df_data1, df_data2, on='Serial Number', how='outer', suffixes=('_data1', '_data2'))
        
        if 'Sales Price (USD$)' in df.columns:
            df['Sales Price'] = pd.to_numeric(df['Sales Price (USD$)'], errors='coerce')
        else:
            df['Sales Price'] = pd.to_numeric(df['Sales Price_data1'], errors='coerce')
            
        df['Repair Time'] = pd.to_datetime(df['Repair Time'], errors='coerce')
        df = df.dropna(subset=['Repair Time'])
        
        def get_shift(dt):
            hour = dt.hour
            minute = dt.minute
            current_time = time(hour, minute)

            if time(7, 0) <= current_time < time(15, 0):
                return 'Turno 1'
            elif time(15, 0) <= current_time < time(23, 0):
                return 'Turno 2'
            else:
                return 'Turno 3'
        
        def get_shift_date(row):
            if row['Turno'] == 'Turno 3' and row['Repair Time'].hour < 7:
                return row['Repair Time'].date() - timedelta(days=1)
            return row['Repair Time'].date()

        df['Turno'] = df['Repair Time'].apply(get_shift)
        
        df['Fecha de Turno'] = df.apply(get_shift_date, axis=1)
        df['Fecha de Turno'] = pd.to_datetime(df['Fecha de Turno'])

        df['BPY Status Agrupado'] = df['BPY Status'].replace(np.nan, 'N/A').astype(str).str.strip().str.upper()
        
        df['BPY Status Agrupado'] = df['BPY Status Agrupado'].apply(
            lambda x: 'PRE BPY' if 'PRE BPY' in x else (
                      'ACT BPY' if 'ACT BPY' in x else (
                      'No BPY'
            ))
        )
        
        st.session_state.reparador_options_list = sorted(df['Repair User'].unique().tolist())
        
        # --- Creación de Filtros en la barra lateral ---
        st.sidebar.header('Filtros')
        df_filtered = df.copy()

        # Nuevo: Opción de filtro de fecha
        date_selection_option = st.sidebar.radio(
            "Selecciona el rango de fechas",
            ('Seleccionar Rango', 'Última Semana')
        )
        
        if date_selection_option == 'Última Semana':
            end_date = date.today()
            start_date = end_date - timedelta(days=7)
            st.sidebar.write(f"Mostrando datos del {start_date} al {end_date}")
            df_filtered = df_filtered[(df_filtered['Fecha de Turno'].dt.date >= start_date) & (df_filtered['Fecha de Turno'].dt.date <= end_date)]
        else:
            if not df_filtered['Repair Time'].empty:
                min_date = df_filtered['Repair Time'].min().date()
                max_date = df_filtered['Repair Time'].max().date()
            else:
                min_date = date.today()
                max_date = date.today()

            date_range = st.sidebar.date_input(
                "Selecciona un rango de fechas",
                value=[min_date, max_date]
            )
            
            if date_range and len(date_range) == 2:
                start_date, end_date = sorted(date_range)
                df_filtered = df_filtered[(df_filtered['Fecha de Turno'].dt.date >= start_date) & (df_filtered['Fecha de Turno'].dt.date <= end_date)]

        turno_options = df_filtered['Turno'].unique().tolist()
        select_all_turnos = st.sidebar.checkbox("Seleccionar todos los Turnos", value=True)
        default_turnos = turno_options if select_all_turnos else []
        turno_filter = st.sidebar.multiselect(
            "Filtrar por Turno",
            options=turno_options,
            default=default_turnos
        )
        if not select_all_turnos and turno_filter:
            df_filtered = df_filtered[df_filtered['Turno'].isin(turno_filter)]

        lock_reparador_filter = st.sidebar.checkbox("Mantener lista de Reparadores estática", value=False)
        
        if not lock_reparador_filter:
            reparador_options_filtered = sorted(df_filtered['Repair User'].unique().tolist())
        else:
            reparador_options_filtered = st.session_state.reparador_options_list
        
        select_all_reparadores = st.sidebar.checkbox("Seleccionar todos los Reparadores", value=True)
        default_reparadores = reparador_options_filtered if select_all_reparadores else []

        reparador_filter = st.sidebar.multiselect(
            "Selecciona un Reparador (busca por nombre)",
            options=reparador_options_filtered,
            default=default_reparadores
        )
        if not select_all_reparadores and reparador_filter:
            df_filtered = df_filtered[df_filtered['Repair User'].isin(reparador_filter)]

        bpy_status_options_available = df_filtered['BPY Status Agrupado'].unique().tolist()
        default_bpy_status_values = ['PRE BPY', 'ACT BPY', 'No BPY']
        select_all_bpy = st.sidebar.checkbox("Seleccionar todos los BPY Status", value=True)
        default_bpy_status = bpy_status_options_available if select_all_bpy else [status for status in default_bpy_status_values if status in bpy_status_options_available]
        
        bpy_status_filter = st.sidebar.multiselect(
            "Filtrar por BPY Status",
            options=bpy_status_options_available,
            default=default_bpy_status
        )
        if not select_all_bpy and bpy_status_filter:
            df_filtered = df_filtered[df_filtered['BPY Status Agrupado'].isin(bpy_status_filter)]

        unit_status_options = df_filtered['Unit Status'].unique().tolist()
        default_unit_status_values = ['Completed', 'Processing']
        select_all_unit_status = st.sidebar.checkbox("Seleccionar todos los Estatus de Unidad", value=True)
        default_unit_status = unit_status_options if select_all_unit_status else [status for status in default_unit_status_values if status in unit_status_options]
        
        unit_status_filter = st.sidebar.multiselect(
            "Filtrar por Estatus de Unidad",
            options=unit_status_options,
            default=default_unit_status
        )
        if not select_all_unit_status and unit_status_filter:
            df_filtered = df_filtered[df_filtered['Unit Status'].isin(unit_status_filter)]
            
        if df_filtered.empty:
            st.warning("No hay datos que coincidan con los filtros seleccionados. Por favor, ajusta los filtros.")
        else:
            with st.expander("Indicadores Clave de Desempeño (KPIs) 📈", expanded=True):
                col1, col2, col3 = st.columns(3)
                total_unidades = df_filtered.shape[0]
                col1.metric("Unidades Reparadas", total_unidades)
                if 'Repair Aging' in df_filtered.columns:
                    avg_repair_aging = df_filtered['Repair Aging'].mean()
                    col2.metric("Tiempo Promedio de Reparación (hrs)", f"{avg_repair_aging:,.2f}")
                total_sales_value = df_filtered['Sales Price'].sum()
                col3.metric("Valor Total (USD$)", f"${total_sales_value:,.2f}")

            with st.expander("Reconocimiento 🏅"):
                st.markdown("---")
                st.header("Reconocimiento 🏅")
                col_rec_1, col_rec_2, col_rec_3 = st.columns(3)
                df_completed = df_filtered[df_filtered['Unit Status'] == 'Completed']
                if not df_completed.empty:
                    top_reparador_completed = df_completed['Repair User'].value_counts().idxmax()
                    top_count_completed = df_completed['Repair User'].value_counts().max()
                    col_rec_1.metric("Más Unidades Vendidas", f"{top_reparador_completed}", f"({top_count_completed} unidades)")
                else:
                    col_rec_1.metric("Más Unidades Vendidas", "No hay datos")
                df_bpy = df_filtered[df_filtered['BPY Status Agrupado'].isin(['PRE BPY', 'ACT BPY'])]
                if not df_bpy.empty:
                    top_reparador_bpy = df_bpy['Repair User'].value_counts().idxmax()
                    top_count_bpy = df_bpy['Repair User'].value_counts().max()
                    col_rec_2.metric("Más Unidades BPY", f"{top_reparador_bpy}", f"({top_count_bpy} unidades)")
                else:
                    col_rec_2.metric("Más Unidades BPY", "No hay datos")
                top_reparador_total = df_filtered['Repair User'].value_counts().idxmax()
                top_count_total = df_filtered['Repair User'].value_counts().max()
                col_rec_3.metric("Más Unidades Reparadas", f"{top_reparador_total}", f"({top_count_total} unidades)")

            with st.expander("Análisis de Desempeño General 📊"):
                st.markdown("---")
                st.header("Gráficos de Desempeño General 📊")
                
                time_granularity = st.radio(
                    "Selecciona la granularidad de la gráfica de rendimiento",
                    ('Por Día', 'Por Semana', 'Por Mes')
                )
                
                if time_granularity == 'Por Día':
                    df_to_plot = df_filtered.copy()
                    df_to_plot['TimePeriod'] = df_to_plot['Fecha de Turno']
                    period_title = 'Día'
                    goal_multiplier = st.session_state['goal_multiplier']
                elif time_granularity == 'Por Semana':
                    df_to_plot = df_filtered.copy()
                    df_to_plot['TimePeriod'] = df_to_plot['Fecha de Turno'].dt.to_period('W').astype(str)
                    period_title = 'Semana'
                    goal_multiplier = st.session_state['goal_multiplier_semana']
                else:
                    df_to_plot = df_filtered.copy()
                    df_to_plot['TimePeriod'] = df_to_plot['Fecha de Turno'].dt.to_period('M').astype(str)
                    period_title = 'Mes'
                    goal_multiplier = st.session_state['goal_multiplier_mes']

                daily_repairs = df_to_plot.groupby('TimePeriod').size().reset_index(name='Total')
                daily_repairs.columns = [period_title, 'Total']
                
                repairers_per_period = df_to_plot.groupby('TimePeriod')['Repair User'].nunique().reset_index()
                repairers_per_period.columns = [period_title, 'Num_Reparadores']
                daily_repairs = pd.merge(daily_repairs, repairers_per_period, on=period_title, how='left')
                daily_repairs['Num_Reparadores_Cap'] = daily_repairs['Num_Reparadores'].apply(lambda x: min(x, 12))
                daily_repairs['Meta_Dinamica'] = daily_repairs['Num_Reparadores_Cap'] * goal_multiplier
                daily_repairs['Porcentaje_Meta'] = (daily_repairs['Total'] / daily_repairs['Meta_Dinamica']) * 100
                daily_repairs['Porcentaje_Meta'] = daily_repairs['Porcentaje_Meta'].replace([np.inf, -np.inf], 0)
                
                avg_efficiency = daily_repairs['Porcentaje_Meta'].mean()
                if not np.isnan(avg_efficiency):
                    st.metric(f"Eficiencia Promedio de Meta ({period_title})", f"{avg_efficiency:,.2f}%")
                
                col_chart_1, col_chart_2 = st.columns(2)
                with col_chart_1:
                    st.subheader(f"Unidades Reparadas por {period_title} 📆")
                    
                    if daily_repairs.empty:
                        st.info(f"No hay suficientes datos para generar la gráfica por {period_title} con los filtros actuales.")
                    else:
                        fig_daily = make_subplots(specs=[[{"secondary_y": True}]])
                        
                        fig_daily.add_trace(go.Bar(
                            x=daily_repairs[period_title], 
                            y=daily_repairs['Total'],
                            name='Unidades Reparadas',
                            marker_color='#5B84B1',
                            text=daily_repairs['Total'],
                            textposition='auto'
                        ), secondary_y=False)
                        
                        fig_daily.add_trace(go.Scatter(
                            x=daily_repairs[period_title],
                            y=daily_repairs['Meta_Dinamica'],
                            mode='lines+markers',
                            name='Meta',
                            line=dict(color='red', width=2, dash='dash')
                        ), secondary_y=False)
                        
                        fig_daily.add_trace(go.Scatter(
                            x=daily_repairs[period_title],
                            y=daily_repairs['Porcentaje_Meta'],
                            mode='lines+markers+text',
                            name='Cumplimiento de Meta (%)',
                            line=dict(color='green', width=2, dash='dash'),
                            text=daily_repairs['Porcentaje_Meta'].apply(lambda x: f'{x:.1f}%'),
                            textposition='top center'
                        ), secondary_y=True)
                        
                        fig_daily.update_layout(
                            title=f'Tendencia de Unidades Reparadas vs. Meta ({time_granularity})',
                            xaxis_title=period_title,
                            template='plotly_white',
                            legend=dict(x=0.01, y=0.99)
                        )
                        fig_daily.update_yaxes(title_text="Total de Unidades", secondary_y=False)
                        fig_daily.update_yaxes(title_text="Porcentaje de Cumplimiento (%)", secondary_y=True, showgrid=False)
                        
                        st.plotly_chart(fig_daily, use_container_width=True)

                with col_chart_2:
                    st.subheader("Unidades Reparadas por Reparador 👤")
                    repairs_by_user = df_filtered['Repair User'].value_counts().reset_index()
                    repairs_by_user.columns = ['Reparador', 'Total']
                    fig_user = px.bar(repairs_by_user, x='Reparador', y='Total', title='Total de Unidades por Reparador', color='Total')
                    st.plotly_chart(fig_user, use_container_width=True)
                
                st.markdown("---")

                st.subheader(f"Comparativa de Meta y Cumplimiento por {period_title} 🎯")
                
                if daily_repairs.empty:
                    st.info(f"No hay suficientes datos para generar la gráfica por {period_title} con los filtros actuales.")
                else:
                    fig_combined = make_subplots(specs=[[{"secondary_y": True}]])
                    
                    fig_combined.add_trace(
                        go.Bar(
                            x=daily_repairs[period_title],
                            y=daily_repairs['Meta_Dinamica'],
                            name='Meta Dinámica',
                            marker_color='#5B84B1',
                            text=daily_repairs['Meta_Dinamica'].apply(lambda x: f'{int(x):,}'),
                            textposition='auto'
                        ),
                        secondary_y=False,
                    )
                    
                    fig_combined.add_trace(
                        go.Scatter(
                            x=daily_repairs[period_title],
                            y=daily_repairs['Porcentaje_Meta'],
                            name='Porcentaje de Cumplimiento',
                            mode='lines+markers',
                            marker=dict(color='#FC766A', size=8),
                            line=dict(color='#FC766A', width=3)
                        ),
                        secondary_y=True,
                    )
                    
                    fig_combined.update_layout(
                        title_text=f'Promedio de Meta Dinámica vs. Porcentaje de Cumplimiento por {period_title}',
                        xaxis_title=period_title,
                        template='plotly_white',
                        legend=dict(x=0.01, y=0.99)
                    )
                    
                    fig_combined.update_yaxes(title_text="Meta Dinámica", secondary_y=False, showgrid=False)
                    fig_combined.update_yaxes(title_text="Porcentaje de Cumplimiento (%)", secondary_y=True, tickformat=".2f", gridcolor='lightgrey', griddash='dot')
                    
                    st.plotly_chart(fig_combined, use_container_width=True)
                
                st.markdown("---")
                
                col_chart_3, col_chart_4 = st.columns(2)
                with col_chart_3:
                    st.subheader("Distribución por BPY Status 🔴")
                    bpy_status_counts = df_filtered['BPY Status Agrupado'].value_counts().reset_index()
                    bpy_status_counts.columns = ['BPY Status', 'Total']
                    
                    # Define un mapa de colores para BPY Status
                    bpy_colors = {
                        'PRE BPY': 'orange',
                        'ACT BPY': 'red',
                        'No BPY': 'gray'
                    }
                    
                    fig_bpy_pie = px.pie(
                        bpy_status_counts, 
                        values='Total', 
                        names='BPY Status', 
                        title='Distribución por Estatus BPY', 
                        hole=0.3,
                        color='BPY Status',
                        color_discrete_map=bpy_colors
                    )
                    st.plotly_chart(fig_bpy_pie, use_container_width=True)

                with col_chart_4:
                    st.subheader("Unidades por Estatus de Unidad ✅")
                    
                    unit_status_counts = df_filtered['Unit Status'].value_counts().reset_index()
                    unit_status_counts.columns = ['Estatus', 'Total']
                    total_units = unit_status_counts['Total'].sum()
                    unit_status_counts['Porcentaje'] = (unit_status_counts['Total'] / total_units) * 100
                    unit_status_counts['Texto'] = unit_status_counts['Porcentaje'].apply(lambda x: f'{x:.1f}%')
                    
                    # Define el mapa de colores para Unit Status
                    unit_colors = {
                        'Completed': 'green',
                        'Processing': 'lightblue',
                        # Puedes añadir más estados y colores aquí si los tienes
                    }

                    fig_unit_status = px.bar(
                        unit_status_counts,
                        x='Estatus',
                        y='Total',
                        title='Unidades por Estatus',
                        color='Estatus', # Usa esta columna para el mapeo de colores
                        color_discrete_map=unit_colors, # Aplica el mapa de colores
                        text='Texto'
                    )
                    
                    fig_unit_status.update_traces(
                        textposition='auto', 
                        textfont=dict(size=14, color='white')
                    )
                    
                    st.plotly_chart(fig_unit_status, use_container_width=True)

            with st.expander("Análisis de Rendimiento Individual por Reparador 🚀"):
                st.markdown("---")
                st.header("Análisis de Rendimiento Individual por Reparador 🚀")
                
                if 'reparador_options_list' in st.session_state:
                    individual_reparador_options = sorted(list(set(st.session_state['reparador_options_list'])))
                else:
                    individual_reparador_options = []

                if not individual_reparador_options:
                    st.info("No hay reparadores disponibles con los filtros actuales.")
                else:
                    individual_reparador = st.selectbox(
                        "Selecciona un Reparador para ver sus métricas individuales",
                        options=individual_reparador_options
                    )
                    if individual_reparador:
                        df_individual = df_filtered[df_filtered['Repair User'] == individual_reparador].copy()
                        st.subheader(f"Métricas Clave de {individual_reparador}")
                        col_ind_1, col_ind_2, col_ind_3 = st.columns(3)
                        total_unidades_ind = df_individual.shape[0]
                        col_ind_1.metric("Unidades Reparadas (Individual)", total_unidades_ind)
                        if 'Repair Aging' in df_individual.columns:
                            avg_repair_aging_ind = df_individual['Repair Aging'].mean()
                            col_ind_2.metric("Tiempo Promedio (Individual)", f"{avg_repair_aging_ind:,.2f} hrs")
                        total_sales_value_ind = df_individual['Sales Price'].sum()
                        col_ind_3.metric("Valor Total (Individual)", f"${total_sales_value_ind:,.2f}")
                        st.markdown("---")
                        st.subheader("Análisis de Unidades del Reparador Seleccionado")
                        col_ind_chart_1, col_ind_chart_2 = st.columns(2)
                        with col_ind_chart_1:
                            st.markdown("##### Estatus de Unidades")
                            unit_status_counts_ind = df_individual['Unit Status'].value_counts().reset_index()
                            unit_status_counts_ind.columns = ['Estatus', 'Total']
                            
                            fig_unit_status_ind = px.pie(
                                unit_status_counts_ind, 
                                values='Total', 
                                names='Estatus', 
                                title='Unidades por Estatus',
                                color='Estatus',
                                color_discrete_map=unit_colors # Usar el mismo mapa de colores
                            )
                            st.plotly_chart(fig_unit_status_ind, use_container_width=True)

                        with col_ind_chart_2:
                            st.markdown("##### Estatus BPY")
                            bpy_status_counts_ind = df_individual['BPY Status Agrupado'].value_counts().reset_index()
                            bpy_status_counts_ind.columns = ['BPY Status', 'Total']
                            
                            fig_bpy_pie_ind = px.pie(
                                bpy_status_counts_ind, 
                                values='Total', 
                                names='BPY Status', 
                                title='Distribución por Estatus BPY',
                                color='BPY Status',
                                color_discrete_map=bpy_colors # Usar el mismo mapa de colores
                            )
                            st.plotly_chart(fig_bpy_pie_ind, use_container_width=True)
                        st.markdown("---")
                        st.subheader(f"Rendimiento de {individual_reparador} a lo largo del tiempo")
                        individual_time_granularity = st.radio(
                            "Selecciona la granularidad para la gráfica de este reparador",
                            ('Por Día', 'Por Semana', 'Por Mes')
                        )

                        if individual_time_granularity == 'Por Día':
                            df_individual['TimePeriod'] = df_individual['Fecha de Turno']
                            period_title_ind = 'Día'
                            goal_value = st.session_state['goal_multiplier']
                        elif individual_time_granularity == 'Por Semana':
                            df_individual['TimePeriod'] = df_individual['Fecha de Turno'].dt.to_period('W').astype(str)
                            period_title_ind = 'Semana'
                            goal_value = st.session_state['goal_multiplier_semana']
                        else:
                            df_individual['TimePeriod'] = df_individual['Fecha de Turno'].dt.to_period('M').astype(str)
                            period_title_ind = 'Mes'
                            goal_value = st.session_state['goal_multiplier_mes']
                        
                        individual_repairs_by_period = df_individual.groupby('TimePeriod').size().reset_index(name='Total')
                        individual_repairs_by_period.columns = [period_title_ind, 'Total']
                        individual_repairs_by_period['Meta_Dinamica'] = goal_value

                        fig_individual = go.Figure()
                        fig_individual.add_trace(go.Bar(
                            x=individual_repairs_by_period[period_title_ind], 
                            y=individual_repairs_by_period['Total'], 
                            name='Unidades Reparadas',
                            marker_color='lightblue'
                        ))
                        fig_individual.add_trace(go.Scatter(
                            x=individual_repairs_by_period[period_title_ind],
                            y=individual_repairs_by_period['Meta_Dinamica'],
                            mode='lines',
                            name='Meta',
                            line=dict(color='red', width=2, dash='dash')
                        ))
                        fig_individual.update_layout(
                            title=f'Rendimiento de {individual_reparador} por {period_title_ind} vs. Meta',
                            xaxis_title=period_title_ind,
                            yaxis_title='Total de Unidades'
                        )
                        st.plotly_chart(fig_individual, use_container_width=True)
            
    else:
        st.error("No se encontraron las hojas 'data1' y 'data2'. Por favor, asegúrate de que tu archivo Excel contenga estas hojas.")