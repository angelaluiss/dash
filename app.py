import dash
from dash import dcc, html, Input, Output, State, dash_table, callback_context
from dash.dash_table.Format import Format, Scheme, Symbol
import plotly.express as px
import plotly.graph_objects as go
from data_manager import DataAnalyzer
import datetime
import numpy as np
import os

# 1. Inicializar
DEFAULT_BASE_DIR = r"C:\Users\angel\OneDrive\Escritorio\sjd"
SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
ENV_BASE_DIR = os.getenv("DASH_HOSPITAL_BASE_DIR")

BASE_DIR = DEFAULT_BASE_DIR
for candidate in [ENV_BASE_DIR, DEFAULT_BASE_DIR, SCRIPT_DIR]:
    if candidate and os.path.exists(os.path.join(candidate, "Agregado_con_precios.xlsx")):
        BASE_DIR = candidate
        break

ASSETS_DIR = os.path.join(BASE_DIR, "assets")

app = dash.Dash(
    __name__,
    suppress_callback_exceptions=True,
    assets_folder=ASSETS_DIR if os.path.isdir(ASSETS_DIR) else os.path.join(SCRIPT_DIR, "assets")
)
data_manager = DataAnalyzer(base_dir=BASE_DIR)

# 2. Configuración de Estilos
background_style = {
    'backgroundImage': 'linear-gradient(rgba(255, 255, 255, 0.9), rgba(255, 255, 255, 0.9)), url("/assets/logo.png")',
    'backgroundSize': 'cover',
    'backgroundPosition': 'center',
    'backgroundAttachment': 'fixed',
    'minHeight': '100vh',
    'padding': '20px'
}

TIME_OPTIONS = {
    "TIEMPO BLOQUE": "Tiempo Total en Bloque",
    "TIEMPO.Q": "Tiempo Total en Quirófano",
    "TIEMPO PREP": "Tiempo de Preparación/Anestesia",
    "TIEMPO INT.": "Tiempo de Intervención",
    "TIEMPO CIERRE": "Tiempo de Cierre/Recogida",
    "TIEMPO REC.": "Tiempo de Recuperación"
}

app.layout = html.Div([
    dcc.Location(id='url', refresh=False),
    html.Div(id='page-content', style={'fontFamily': 'Segoe UI, sans-serif'})
])

# --- HELPER: FILTRO DE AÑOS ---
def get_year_filter(page_id):
    years = data_manager.get_available_years()
    return html.Div([
        html.Label("Filtrar por Año:", style={'fontWeight': 'bold', 'color': '#2c3e50'}),
        dcc.Dropdown(
            id=f'year-filter-{page_id}',
            options=[{'label': str(y), 'value': y} for y in years],
            placeholder="Todos los años",
            clearable=True,
            style={'width': '150px'}
        )
    ], style={'position': 'absolute', 'top': '20px', 'right': '20px', 'zIndex': 1000})

# --- PÁGINAS ---

index_page = html.Div(style=background_style, children=[
    html.H1("Análisis de Desviaciones en Estancias y Tiempos Quirúrgicos", 
            style={'textAlign': 'center', 'color': '#2c3e50'}),
    html.Hr(),
    html.Div([
        dcc.Link(html.Button('⚠️ Calidad del Dato', className='menu-btn', style={'backgroundColor': '#c0392b', 'color': 'white', 'padding': '20px', 'margin': '10px', 'border': 'none', 'borderRadius': '5px', 'cursor': 'pointer', 'width': '250px'}), href='/calidad'),
        dcc.Link(html.Button('💰 Análisis Económico', className='menu-btn', style={'backgroundColor': '#f1c40f', 'color': '#2c3e50', 'padding': '20px', 'margin': '10px', 'border': 'none', 'borderRadius': '5px', 'cursor': 'pointer', 'width': '250px', 'fontWeight': 'bold'}), href='/economico'),
        dcc.Link(html.Button('⏱️ Desviación de Tiempos', className='menu-btn', style={'backgroundColor': '#2980b9', 'color': 'white', 'padding': '20px', 'margin': '10px', 'border': 'none', 'borderRadius': '5px', 'cursor': 'pointer', 'width': '250px'}), href='/desviacion'),
        dcc.Link(html.Button('📅 Ingreso vs Duración', className='menu-btn', style={'backgroundColor': '#8e44ad', 'color': 'white', 'padding': '20px', 'margin': '10px', 'border': 'none', 'borderRadius': '5px', 'cursor': 'pointer', 'width': '250px'}), href='/relacion'),
        dcc.Link(html.Button('🐢 Casos Muy Largos', className='menu-btn', style={'backgroundColor': '#d35400', 'color': 'white', 'padding': '20px', 'margin': '10px', 'border': 'none', 'borderRadius': '5px', 'cursor': 'pointer', 'width': '250px'}), href='/casos_largos'),
        dcc.Link(html.Button('🏥 Días de Ingreso', className='menu-btn', style={'backgroundColor': '#16a085', 'color': 'white', 'padding': '20px', 'margin': '10px', 'border': 'none', 'borderRadius': '5px', 'cursor': 'pointer', 'width': '250px'}), href='/dias_ingreso'),
        dcc.Link(html.Button('🔍 Tiempos Medios', className='menu-btn', style={'backgroundColor': '#2c3e50', 'color': 'white', 'padding': '20px', 'margin': '10px', 'border': 'none', 'borderRadius': '5px', 'cursor': 'pointer', 'width': '250px'}), href='/tiempos_medios'),
        dcc.Link(html.Button('⚙️ Utilización Quirófanos', className='menu-btn', style={'backgroundColor': '#7f8c8d', 'color': 'white', 'padding': '20px', 'margin': '10px', 'border': 'none', 'borderRadius': '5px', 'cursor': 'pointer', 'width': '250px'}), href='/utilizacion'),
        dcc.Link(html.Button('⏳ Tiempos Muertos', className='menu-btn', style={'backgroundColor': '#e74c3c', 'color': 'white', 'padding': '20px', 'margin': '10px', 'border': 'none', 'borderRadius': '5px', 'cursor': 'pointer', 'width': '250px'}), href='/tiempos_muertos'),
        dcc.Link(html.Button('🕰️ Retraso de Turnos', className='menu-btn', style={'backgroundColor': '#8e44ad', 'color': 'white', 'padding': '20px', 'margin': '10px', 'border': 'none', 'borderRadius': '5px', 'cursor': 'pointer', 'width': '250px'}), href='/retraso_turnos'),
        dcc.Link(html.Button('1️⃣ 2️⃣ 3️⃣ Secuencia Casos', className='menu-btn', style={'backgroundColor': '#2980b9', 'color': 'white', 'padding': '20px', 'margin': '10px', 'border': 'none', 'borderRadius': '5px', 'cursor': 'pointer', 'width': '250px'}), href='/secuencia_casos'),
        dcc.Link(html.Button('🔢 Capacidad (Casos/Turno)', className='menu-btn', style={'backgroundColor': '#27ae60', 'color': 'white', 'padding': '20px', 'margin': '10px', 'border': 'none', 'borderRadius': '5px', 'cursor': 'pointer', 'width': '250px'}), href='/capacidad_turnos'),
        dcc.Link(html.Button('🔥 Mapa de Calor', className='menu-btn', style={'backgroundColor': '#e67e22', 'color': 'white', 'padding': '20px', 'margin': '10px', 'border': 'none', 'borderRadius': '5px', 'cursor': 'pointer', 'width': '250px'}), href='/mapa_calor'),
        dcc.Link(html.Button('👥 Entidades y Cirujanos', className='menu-btn', style={'backgroundColor': '#5d6d7e', 'color': 'white', 'padding': '20px', 'margin': '10px', 'border': 'none', 'borderRadius': '5px', 'width': '250px'}), href='/comparativa'),
    ], style={'display': 'flex', 'justifyContent': 'center', 'flexWrap': 'wrap', 'marginTop': '50px', 'maxWidth': '1100px', 'margin': '50px auto'}),
])

# ... Layouts ...

def layout_economico():
    
    intervenciones = data_manager.get_interventions_with_multiple_entities()
    
    return html.Div(style={'maxWidth': '1400px', 'margin': '0 auto', 'padding': '20px', 'position': 'relative'}, children=[
        get_year_filter('economico'),
        dcc.Link("← Volver al Menú", href="/", style={'textDecoration': 'none', 'color': '#3498db', 'fontWeight': 'bold'}),
        html.H1("Análisis Económico y de Rentabilidad", style={'color': '#f39c12', 'marginTop': '20px'}),
        
        dcc.Tabs([
            # Pestaña 1: Coste Oportunidad
            dcc.Tab(label='1. Coste de Oportunidad', children=[
                html.Div(style={'padding': '20px'}, children=[
                    html.H3("💸 Coste de Oportunidad de Tiempos Muertos"),
                    html.P("Estimación de ingresos perdidos por inactividad del quirófano entre casos."),
                    dcc.Loading(html.Div(id='econ-tab1-content'))
                ])
            ]),
            
            # Pestaña 2: Pareto
            dcc.Tab(label='2. Concentración (Pareto)', children=[
                html.Div(style={'padding': '20px'}, children=[
                    html.H3("🐋 Curva ABC de Facturación"),
                    html.P("Identificación de las intervenciones que generan el 80% de los ingresos (Clase A)."),
                    dcc.Loading(html.Div(id='econ-tab2-content'))
                ])
            ]),
            
            # Pestaña 3: Rentabilidad Estancia
            dcc.Tab(label='3. Rentabilidad Estancia', children=[
                html.Div(style={'padding': '20px'}, children=[
                    html.H3("🏨 Rentabilidad Media Diaria (Hospitalización)"),
                    html.P("Análisis de cómo varía el ingreso medio diario según la duración de la estancia."),
                    dcc.Loading(html.Div(id='econ-tab3-content'))
                ])
            ]),
            
            # Pestaña 4: Dispersión Precios
            dcc.Tab(label='4. Dispersión Precios', children=[
                html.Div(style={'padding': '20px'}, children=[
                    html.H3("📊 Dispersión de Precios por Entidad"),
                    html.Label("Seleccione Intervención para comparar precios:", style={'fontWeight': 'bold'}),
                    dcc.Dropdown(
                        id='econ-intervention-selector',
                        options=[{'label': i, 'value': i} for i in intervenciones],
                        placeholder="Busque una intervención (Solo las que tienen >1 entidad)...",
                        style={'width': '60%', 'marginBottom': '20px'}
                    ),
                    dcc.Loading(html.Div(id='econ-tab4-content'))
                ])
            ]),

            # Pestaña 5: Dispersión por Servicio (NUEVA)
            dcc.Tab(label='5. Rentabilidad por Servicio', children=[
                html.Div(style={'padding': '20px'}, children=[
                    html.H3("🏥 Dispersión de Facturación por Servicio"),
                    html.P("Análisis de la distribución de importes facturados para identificar qué especialidades generan mayores ingresos por intervención y su variabilidad."),
                    dcc.Loading(html.Div(id='econ-tab5-content'))
                ])
            ])
        ])
    ])

def layout_mapa_calor():
    quirofanos = data_manager.get_unique_values('QUIRÓFANO')
    return html.Div(style={'maxWidth': '1200px', 'margin': '0 auto', 'padding': '20px', 'position': 'relative'}, children=[
        get_year_filter('mapa'),
        dcc.Link("← Volver al Menú", href="/", style={'textDecoration': 'none', 'color': '#3498db', 'fontWeight': 'bold'}),
        html.H1("Mapa de Calor: Carga de Trabajo", style={'color': '#e67e22', 'marginTop': '20px'}),
        html.Div(style={'backgroundColor': '#fcf3cf', 'padding': '20px', 'borderRadius': '8px', 'marginBottom': '30px', 'borderLeft': '5px solid #e67e22'}, children=[html.H3("¿Qué días/semanas están más cargados?", style={'marginTop': 0, 'color': '#d35400'}), html.P("Este mapa muestra la intensidad de uso (minutos totales de quirófano) distribuida por semana del año y día de la semana.")]),
        html.Label("Seleccione un Quirófano (Opcional):", style={'fontWeight': 'bold', 'fontSize': '16px'}),
        dcc.Dropdown(id='quirofano-selector-mapa', options=[{'label': q, 'value': q} for q in quirofanos], placeholder="Todos los Quirófanos", clearable=True, style={'width': '50%', 'marginBottom': '30px'}),
        dcc.Loading(html.Div(id='mapa-calor-container'))
    ])

def layout_capacidad_turnos():
    servicios = data_manager.get_services_list()
    return html.Div(style={'maxWidth': '1200px', 'margin': '0 auto', 'padding': '20px', 'position': 'relative'}, children=[
        get_year_filter('capacidad'),
        dcc.Link("← Volver al Menú", href="/", style={'textDecoration': 'none', 'color': '#3498db', 'fontWeight': 'bold'}),
        html.H1("¿Cuántos casos caben de media en cada quirófano-turno?", style={'color': '#27ae60', 'marginTop': '20px'}),
        html.Div(style={'backgroundColor': '#e9f7ef', 'padding': '20px', 'borderRadius': '8px', 'marginBottom': '30px', 'borderLeft': '5px solid #27ae60'}, children=[html.H3("Rendimiento Quirúrgico", style={'marginTop': 0, 'color': '#145a32'}), html.P("Este análisis calcula el promedio de intervenciones realizadas...")]),
        html.Label("Filtrar por Servicio (Opcional):", style={'fontWeight': 'bold', 'fontSize': '16px'}),
        dcc.Dropdown(id='service-selector-capacidad', options=[{'label': s, 'value': s} for s in servicios], placeholder="Mostrar todos (Resumen)", clearable=True, style={'width': '50%', 'marginBottom': '30px'}),
        html.Div(id='capacidad-turnos-container')
    ])

def layout_secuencia_casos():
    servicios = data_manager.get_services_list()
    return html.Div(style={'maxWidth': '1200px', 'margin': '0 auto', 'padding': '20px', 'position': 'relative'}, children=[
        get_year_filter('secuencia'),
        dcc.Link("← Volver al Menú", href="/", style={'textDecoration': 'none', 'color': '#3498db', 'fontWeight': 'bold'}),
        html.H1("Impacto del Orden del Caso en el Tiempo de Preparación", style={'color': '#1abc9c', 'marginTop': '20px'}),
        
        html.Div(style={'backgroundColor': '#e8f8f5', 'padding': '20px', 'borderRadius': '8px', 'marginBottom': '30px', 'borderLeft': '5px solid #1abc9c'}, children=[
            html.H3("¿Afecta el orden de la cirugía?", style={'marginTop': 0, 'color': '#0e6251'}),
            html.P("Este análisis evalúa si el tiempo de preparación varía según la posición del paciente en la lista quirúrgica del día."),
        ]),

        html.Label("Filtrar por Servicio (Opcional):", style={'fontWeight': 'bold', 'fontSize': '16px'}),
        dcc.Dropdown(
            id='service-selector-secuencia',
            options=[{'label': s, 'value': s} for s in servicios],
            placeholder="Todos los Servicios",
            clearable=True,
            style={'width': '50%', 'marginBottom': '30px'}
        ),

        dcc.Loading(html.Div(id='secuencia-casos-container'))
    ])

def layout_retraso_turnos():
    return html.Div(style={'maxWidth': '1200px', 'margin': '0 auto', 'padding': '20px', 'position': 'relative'}, children=[
        get_year_filter('retraso'),
        dcc.Link("← Volver al Menú", href="/", style={'textDecoration': 'none', 'color': '#3498db', 'fontWeight': 'bold'}),
        html.H1("Retraso del inicio en ambos turnos", style={'color': '#8e44ad', 'marginTop': '20px'}),
        html.Div(style={'backgroundColor': '#f4ecf7', 'padding': '20px', 'borderRadius': '8px', 'marginBottom': '30px', 'borderLeft': '5px solid #8e44ad'}, children=[html.H3("Metodología", style={'marginTop': 0, 'color': '#6c3483'}), html.P("Análisis de la primera intervención del bloque quirúrgico global para cada día.")]),
        html.Label("Seleccione Turno:", style={'fontWeight': 'bold', 'fontSize': '18px'}),
        dcc.Dropdown(id='turno-selector', options=[{'label': 'Mañana', 'value': 'MAÑANA'}, {'label': 'Tarde', 'value': 'TARDE'}], value='MAÑANA', clearable=False, style={'width': '50%', 'marginBottom': '30px'}),
        dcc.Loading(html.Div(id='retraso-main-container')),
        html.Hr(),
        html.Div(id='retraso-monthly-container')
    ])

def layout_tiempos_muertos():
    return html.Div(style={'maxWidth': '1400px', 'margin': '0 auto', 'padding': '20px', 'position': 'relative'}, children=[
        get_year_filter('muertos'),
        dcc.Link("← Volver al Menú", href="/", style={'textDecoration': 'none', 'color': '#3498db', 'fontWeight': 'bold'}),
        html.H1("Tiempos Muertos por Servicio y Quirófano", style={'color': '#e74c3c', 'marginTop': '20px'}),
        html.Div(style={'backgroundColor': '#fdedec', 'padding': '20px', 'borderRadius': '8px', 'marginBottom': '30px', 'borderLeft': '5px solid #e74c3c'}, children=[html.H3("Metodología", style={'marginTop': 0, 'color': '#c0392b'}), html.P("Tiempo entre salida de un paciente y entrada del siguiente en la misma sala.")]),
        dcc.Loading(html.Div(id='tiempos-muertos-container'))
    ])

def layout_utilizacion():
    return html.Div(style={'maxWidth': '1200px', 'margin': '0 auto', 'padding': '20px', 'position': 'relative'}, children=[
        get_year_filter('util'),
        dcc.Link("← Volver al Menú", href="/", style={'textDecoration': 'none', 'color': '#3498db', 'fontWeight': 'bold'}), 
        html.H1("Utilización de Quirófanos", style={'color': '#7f8c8d', 'marginTop': '20px'}), 
        html.Div(style={'backgroundColor': '#f2f4f4', 'padding': '20px', 'borderRadius': '8px', 'marginBottom': '30px', 'borderLeft': '5px solid #7f8c8d'}, children=[html.H3("Metodología", style={'marginTop': 0}), html.P("Las horas disponibles de quirófano son de 8:00 a 15:00 (Mañana) y de 15:00 a 22:00 (Tarde)."),]), 
        dcc.Loading(html.Div(id='utilizacion-main-container')),
        html.Hr(), 
        html.H3("2. Análisis por Día de la Semana"), 
        html.Label("Seleccione un día:", style={'fontWeight': 'bold'}), 
        dcc.Dropdown(id='dia-selector-util', options=[{'label': d, 'value': d} for d in ['Lunes', 'Martes', 'Miércoles', 'Jueves', 'Viernes']], value='Lunes', clearable=False, style={'width': '50%', 'marginBottom': '20px'}), 
        html.Div(id='utilizacion-dia-container')
    ])

def layout_tiempos_medios():
    servicios = data_manager.get_services_list()
    quirofanos = data_manager.get_unique_values('QUIRÓFANO')
    return html.Div(style={'maxWidth': '1200px', 'margin': '0 auto', 'padding': '20px'}, children=[
        dcc.Link("← Volver al Menú", href="/", style={'textDecoration': 'none', 'color': '#3498db', 'fontWeight': 'bold'}),
        html.H1("Tiempos Medios: Búsqueda Personalizada", style={'color': '#2c3e50', 'marginTop': '20px'}),
        html.P("Búsqueda personalizada de información sobre tiempos sujeta a filtros deseados.", style={'color': '#7f8c8d', 'marginBottom': '20px'}),
        html.Div(style={'backgroundColor': '#ecf0f1', 'padding': '25px', 'borderRadius': '10px', 'marginBottom': '30px'}, children=[
            html.Div(style={'display': 'flex', 'gap': '20px', 'marginBottom': '15px'}, children=[
                html.Div([html.Label("Cirujano (Contiene):"), dcc.Input(id='filter-cirujano', type='text', placeholder="Ej. Cirujano 1...", style={'width': '100%', 'padding': '8px'})], style={'flex': 1}),
                html.Div([html.Label("Intervención (Exacta):"), dcc.Input(id='filter-intervencion', type='text', placeholder="Ej. Tipo1...", style={'width': '100%', 'padding': '8px'})], style={'flex': 1}),
            ]),
            html.Div(style={'display': 'flex', 'gap': '20px', 'marginBottom': '15px'}, children=[
                html.Div([html.Label("Diagnóstico (Desc. o Código):"), dcc.Input(id='filter-diag', type='text', placeholder="Ej. Tipo1...", style={'width': '100%', 'padding': '8px'})], style={'flex': 1}),
                html.Div([html.Label("NHC (Exacto):"), dcc.Input(id='filter-nhc', type='text', placeholder="Ej. 123456", style={'width': '100%', 'padding': '8px'})], style={'flex': 1}),
            ]),
            html.Div(style={'display': 'flex', 'gap': '20px', 'marginBottom': '15px'}, children=[
                html.Div([html.Label("Servicio:"), dcc.Dropdown(id='filter-servicio', options=[{'label': s, 'value': s} for s in servicios], placeholder="Seleccione Servicio...")], style={'flex': 1}),
                html.Div([html.Label("Quirófano:"), dcc.Dropdown(id='filter-quirofano', options=[{'label': q, 'value': q} for q in quirofanos], placeholder="Seleccione Quirófano...")], style={'flex': 1}),
            ]),
            html.Div(style={'display': 'flex', 'gap': '20px', 'alignItems': 'flex-end'}, children=[
                html.Div([html.Label("Año:"), dcc.Input(id='filter-anio', type='number', placeholder="Ej. 2023", style={'padding': '8px'})]),
                html.Div([html.Label("Mes:"), dcc.Input(id='filter-mes', type='number', placeholder="1-12", min=1, max=12, style={'padding': '8px'})]),
                html.Button('🔍 BUSCAR', id='btn-buscar-tiempos', n_clicks=0, style={'backgroundColor': '#2c3e50', 'color': 'white', 'padding': '10px 30px', 'border': 'none', 'borderRadius': '5px', 'fontWeight': 'bold', 'cursor': 'pointer', 'marginLeft': 'auto'})
            ])
        ]),
        dcc.Loading(id="loading-results", type="default", children=[html.Div(id='tiempos-search-results')])
    ])

def layout_dias_ingreso():
    return html.Div(style={'maxWidth': '1400px', 'margin': '0 auto', 'padding': '20px', 'position': 'relative'}, children=[
        get_year_filter('ingreso'),
        dcc.Link("← Volver al Menú", href="/", style={'textDecoration': 'none', 'color': '#3498db', 'fontWeight': 'bold'}),
        html.H1("Intervenciones que dejan más días de ingreso", style={'color': '#16a085', 'marginTop': '20px'}),
        html.Div(style={'backgroundColor': '#e8f8f5', 'padding': '20px', 'borderRadius': '8px', 'borderLeft': '5px solid #16a085', 'marginBottom': '30px'}, children=[html.H3("Metodología", style={'marginTop': 0, 'color': '#0e6655'}), html.P("Para hacer un estudio sobre los días de ingreso 'reales'...", style={'fontSize': '1.1em'})]),
        dcc.Loading(html.Div(id='dias-ingreso-main-container')),
        html.Hr(),
        html.Div([html.H3("Análisis por Intervención (Top 15)", style={'color': '#0e6655'}), html.Label("Seleccione un servicio para ver el detalle:", style={'fontSize': '16px'}), dcc.Dropdown(id='service-dropdown-ingreso', options=[{'label': s, 'value': s} for s in data_manager.get_services_list()], placeholder="Seleccione Servicio...", style={'width': '50%', 'marginBottom': '20px'}), html.Div(id='dias-ingreso-detail-container')])
    ])

def layout_casos_largos():
    return html.Div(style={'maxWidth': '1200px', 'margin': '0 auto', 'padding': '20px', 'position': 'relative'}, children=[
        get_year_filter('largos'),
        dcc.Link("← Volver al Menú", href="/", style={'textDecoration': 'none', 'color': '#3498db', 'fontWeight': 'bold'}),
        html.H1("Análisis de Casos Muy Largos (> 10% Lento)", style={'color': '#d35400', 'marginTop': '20px'}),
        html.Div(style={'backgroundColor': '#fdf2e9', 'padding': '20px', 'borderRadius': '8px', 'borderLeft': '5px solid #d35400', 'marginBottom': '30px'}, children=[html.H3("Metodología", style={'marginTop': 0, 'color': '#a04000'}), html.P("Se considerarán 'casos muy largos' aquellos > percentil 90.", style={'fontSize': '1.1em'})]),
        html.H3("Intervenciones con más de 10-400 casos"),
        html.P("Haga clic en una celda para ver el detalle:", style={'fontStyle': 'italic', 'color': '#7f8c8d'}),
        dcc.Loading(html.Div(id='casos-largos-table-container')),
        html.Hr(),
        html.Div(id='long-cases-detail-container')
    ])


def layout_relacion():
    servicios = data_manager.get_services_list()
    return html.Div(style={'maxWidth': '1200px', 'margin': '0 auto', 'padding': '20px', 'position': 'relative'}, children=[
        get_year_filter('relacion'),
        dcc.Link("← Volver al Menú", href="/", style={'textDecoration': 'none', 'color': '#3498db', 'fontWeight': 'bold'}),
        html.H1("Relación entre días de ingreso y duración de intervención", style={'color': '#8e44ad', 'marginTop': '20px'}),
        html.Div(style={'backgroundColor': '#f4ecf7', 'padding': '25px', 'borderRadius': '8px', 'borderLeft': '5px solid #8e44ad', 'marginBottom': '30px'}, children=[html.H3("Metodología del Análisis", style={'marginTop': 0, 'color': '#6c3483'}), html.P("Análisis de correlación Z-Score Duración vs Días Estancia (0-60 días).", style={'lineHeight': '1.6', 'fontSize': '1.1em'})]),
        html.Hr(),
        html.Div([html.Label("Seleccione un Servicio:", style={'fontWeight': 'bold', 'fontSize': '18px', 'color': '#2c3e50'}), dcc.Dropdown(id='service-selector-relacion', options=[{'label': s, 'value': s} for s in servicios], placeholder="Busque o seleccione un servicio...", style={'width': '60%', 'marginTop': '10px'})], style={'padding': '20px', 'backgroundColor': '#fff', 'borderRadius': '10px', 'boxShadow': '0 2px 5px rgba(0,0,0,0.05)'}),
        html.Div(id='relacion-output-container', style={'marginTop': '30px'})
    ])


def layout_desviacion():
    return html.Div(style={'maxWidth': '1200px', 'margin': '0 auto', 'padding': '20px', 'position': 'relative'}, children=[
        get_year_filter('desviacion'),
        dcc.Link("← Volver al Menú", href="/", style={'textDecoration': 'none', 'color': '#3498db', 'fontWeight': 'bold'}),
        html.H1("Análisis de Desviación de Tiempos en Intervenciones Quirúrgicas", style={'color': '#2c3e50', 'marginTop': '20px'}),
        html.Div(style={'backgroundColor': '#f8f9fa', 'padding': '20px', 'borderRadius': '8px', 'borderLeft': '5px solid #2980b9'}, children=[html.H3("Clasificación y filtrado", style={'marginTop': 0}), html.Ul([html.Li("Agrupación por SERVICIO."), html.Li("Filtrado > 100 casos."), html.Li("Perforación (Drill-down).")])]),
        html.Hr(),
        html.Label("Seleccione el tipo de tiempo:", style={'fontWeight': 'bold', 'fontSize': '18px'}),
        dcc.Dropdown(id='time-selector', options=[{'label': v, 'value': k} for k, v in TIME_OPTIONS.items()], value='TIEMPO BLOQUE', clearable=False, style={'width': '50%', 'marginBottom': '20px'}),
        html.Div(id='analysis-container')
    ])

def layout_calidad():
    df_counts = data_manager.get_error_distribution()
    total = len(data_manager.df_full)
    errores = data_manager.df_full['error_registro'].sum() if not data_manager.df_full.empty else 0
    fig = {}
    if not df_counts.empty: fig = px.bar(df_counts, x='Frecuencia', y='Tipo de Error', orientation='h', title='Distribución de Errores', color='Frecuencia', color_continuous_scale='Reds')
    return html.Div(style={'padding': '40px'}, children=[dcc.Link("← Volver al Menú", href="/", style={'textDecoration': 'none', 'color': '#3498db'}), html.H2("Auditoría de Calidad del Dato"), html.Div(style={'display': 'flex', 'gap': '20px', 'marginBottom': '30px'}, children=[html.Div([html.H4("Total Registros"), html.H2(str(total))], style={'padding': '20px', 'border': '1px solid #ddd', 'borderRadius': '10px'}), html.Div([html.H4("Registros con Error"), html.H2(str(errores), style={'color': 'red'})], style={'padding': '20px', 'border': '1px solid red', 'borderRadius': '10px', 'backgroundColor': '#fff5f5'})]), dcc.Graph(figure=fig) if not df_counts.empty else html.P("Sin errores.")])

def layout_comparativa():
    return html.Div(style={'maxWidth': '1400px', 'margin': '0 auto', 'padding': '20px', 'position': 'relative'}, children=[
        get_year_filter('comparativa'),
        dcc.Link("← Volver al Menú", href="/", style={'textDecoration': 'none', 'color': '#3498db', 'fontWeight': 'bold'}),
        html.H1("Comparativa: Puntualidad y Eficiencia (datos anonimizados)", style={'color': '#5d6d7e', 'marginTop': '20px'}),
        
        html.Div(style={'backgroundColor': '#ebf5fb', 'padding': '20px', 'borderRadius': '8px', 'marginBottom': '30px', 'borderLeft': '5px solid #5d6d7e'}, children=[
            html.H3("Metodología", style={'marginTop': 0}),
            html.P("Este análisis compara el desempeño de las diferentes Entidades (Aseguradoras) y Cirujanos."),
            html.Ul([
                html.Li("Puntualidad: Retraso medio en el inicio de la PRIMERA intervención de la sesión (respecto a 8:00 o 15:00)."),
                html.Li("Tiempo Total: Duración media de todas las intervenciones realizadas.")
            ])
        ]),

        html.Label("Seleccione tipo de análisis:", style={'fontWeight': 'bold', 'fontSize': '18px'}),
        dcc.RadioItems(
            id='comparativa-type',
            options=[
                {'label': ' Por Entidad/Aseguradora', 'value': 'ENTIDAD'},
                {'label': ' Por Cirujano', 'value': 'CIRUJANO'}
            ],
            value='ENTIDAD',
            inline=True,
            style={'marginBottom': '30px', 'fontSize': '16px'}
        ),
        
        dcc.Loading(html.Div(id='comparativa-container'))
    ])

# --- CALLBACKS DE NAVEGACIÓN ---

@app.callback(Output('page-content', 'children'), [Input('url', 'pathname')])
def display_page(pathname):
    if pathname == '/desviacion': return layout_desviacion()
    elif pathname == '/calidad': return layout_calidad()
    elif pathname == '/relacion': return layout_relacion()
    elif pathname == '/casos_largos': return layout_casos_largos()
    elif pathname == '/dias_ingreso': return layout_dias_ingreso()
    elif pathname == '/tiempos_medios': return layout_tiempos_medios()
    elif pathname == '/utilizacion': return layout_utilizacion()
    elif pathname == '/tiempos_muertos': return layout_tiempos_muertos()
    elif pathname == '/retraso_turnos': return layout_retraso_turnos()
    elif pathname == '/secuencia_casos': return layout_secuencia_casos()
    elif pathname == '/capacidad_turnos': return layout_capacidad_turnos() 
    elif pathname == '/mapa_calor': return layout_mapa_calor()
    elif pathname == '/comparativa': return layout_comparativa()
    elif pathname == '/economico': return layout_economico()
    return index_page

# --- CALLBACKS: ANÁLISIS ECONÓMICO ---

# 1. Coste Oportunidad
@app.callback(Output('econ-tab1-content', 'children'), [Input('year-filter-economico', 'value')])
def update_econ_tab1(year):
    df_cost, avg_val = data_manager.get_opportunity_cost_data(year)
    if df_cost.empty: return html.Div("No hay datos de tiempos muertos significativos.")
    
    fig = px.bar(
        df_cost, x='QUIRÓFANO', y='Coste_Potencial_Perdido',
        title=f"Estimación de Ingresos Perdidos (Benchmark: {avg_val} €/min)",
        labels={'Coste_Potencial_Perdido': 'Euros (€)'},
        color='Coste_Potencial_Perdido', color_continuous_scale='Reds'
    )
    return html.Div([dcc.Graph(figure=fig)])

# 2. Pareto
@app.callback(Output('econ-tab2-content', 'children'), [Input('year-filter-economico', 'value')])
def update_econ_tab2(year):
    df_pareto = data_manager.get_pareto_data(year)
    if df_pareto.empty: return html.Div("No hay datos de facturación.")
    
    fig = px.bar(
        df_pareto, x='Intervención', y='Facturacion_Total', color='Clase',
        title="Top 50 Intervenciones por Facturación (Clasificación ABC)",
        color_discrete_map={'A (Top 80%)': '#2ecc71', 'B (Siguiente 15%)': '#f1c40f', 'C (Último 5%)': '#e74c3c'}
    )
    fig.update_layout(xaxis={'tickangle': 45})
    return html.Div([dcc.Graph(figure=fig)])

# 3. Rentabilidad Estancia
@app.callback(Output('econ-tab3-content', 'children'), [Input('year-filter-economico', 'value')])
def update_econ_tab3(year):
    df_trend = data_manager.get_daily_revenue_data(year)
    if df_trend.empty: return html.Div("No hay datos suficientes de estancia.")
    
    fig = px.scatter(
        df_trend, x='DIAS', y='INGRESO_DIARIO',
        title="Ingreso Medio Diario vs Duración Estancia",
        labels={'DIAS': 'Días de Estancia', 'INGRESO_DIARIO': 'Ingreso Diario (€)'},
        trendline="lowess"
    )
    return html.Div([dcc.Graph(figure=fig)])

# 4. Dispersión Precios
@app.callback(Output('econ-tab4-content', 'children'), [Input('econ-intervention-selector', 'value'), Input('year-filter-economico', 'value')])
def update_econ_tab4(intervention, year):
    if not intervention: return html.Div("Seleccione una intervención del desplegable.", style={'color': 'gray', 'fontStyle': 'italic'})
    df_price = data_manager.get_price_dispersion_data(intervention, year)
    if df_price.empty: return html.Div("No hay datos de facturación para esta intervención.", style={'color': 'red', 'fontWeight': 'bold'})
    
    fig = px.box(
        df_price, x='Entidad', y='Precio',
        title=f"Dispersión de Precios: {intervention}",
        color='Entidad'
    )
    return html.Div([dcc.Graph(figure=fig)])

# 5. Dispersión por Servicio 
@app.callback(
    Output('econ-tab5-content', 'children'), 
    [Input('year-filter-economico', 'value')]
)
def update_econ_tab5(year):
    df_disp = data_manager.get_service_price_dispersion_data(year)
    
    if df_disp.empty: 
        return html.Div("No hay datos de facturación asociados a los servicios para el periodo seleccionado.", style={'color': '#e74c3c', 'fontWeight': 'bold', 'padding': '20px'})
    
    # 1. Crear el Boxplot (Gráfico de Dispersión)
    # Ordenamos por la mediana para que visualmente tenga sentido en el gráfico
    orden_servicios = df_disp.groupby('Servicio')['Facturacion'].median().sort_values(ascending=False).index
    
    fig = px.box(
        df_disp, x='Servicio', y='Facturacion',
        title="Dispersión de Importes Facturados por Servicio",
        color='Servicio',
        category_orders={'Servicio': orden_servicios},
        labels={'Facturacion': 'Importe Facturado (€)', 'Servicio': 'Especialidad'}
    )
    fig.update_layout(xaxis={'tickangle': 45}, showlegend=False, height=600)
    
    # 2. Crear una Tabla Resumen de Rentabilidad
    df_summary = df_disp.groupby('Servicio')['Facturacion'].agg(['count', 'mean', 'median', 'sum']).reset_index()
    df_summary.columns = ['Servicio', 'Nº Intervenciones', 'Media (€)', 'Mediana (€)', 'Total Facturado (€)']
    
    # Ordenar por Media descendente y redondear
    df_summary = df_summary.sort_values(by='Media (€)', ascending=False).round(2)
    
    # Formateo de columnas para la tabla
    cols_format = []
    for col in df_summary.columns:
        if '€' in col:
            cols_format.append({"name": col, "id": col, "type": "numeric", "format": Format(scheme=Scheme.fixed, precision=2, symbol=Symbol.yes, symbol_suffix=' €')})
        else:
            cols_format.append({"name": col, "id": col})

    return html.Div([
        html.Div(dcc.Graph(figure=fig), style={'marginBottom': '40px'}),
        html.Hr(),
        html.H3("Resumen Económico por Servicio"),
        dash_table.DataTable(
            data=df_summary.to_dict('records'),
            columns=cols_format,
            style_as_list_view=True,
            style_header={'backgroundColor': '#f1c40f', 'fontWeight': 'bold', 'color': '#2c3e50'},
            style_cell={'padding': '12px', 'textAlign': 'center'},
            style_data_conditional=[{'if': {'row_index': 'odd'}, 'backgroundColor': 'rgb(248, 248, 248)'}],
            sort_action='native',
            page_size=15
        )
    ])

# --- OTROS CALLBACKS  ---

# 1. Utilización
@app.callback(Output('utilizacion-main-container', 'children'), [Input('year-filter-util', 'value')])
def update_utilizacion_main(year):
    df_resumen = data_manager.get_utilization_summary(year)
    fig_global = {}
    if not df_resumen.empty:
        fig_global = px.bar(
            df_resumen, x="QUIRÓFANO", y="Media %", color="TURNO", barmode="group",
            title="Utilización Media por Turno",
            color_discrete_map={"MAÑANA": "#f1c40f", "TARDE": "#2c3e50"}
        )
    return html.Div(style={'display': 'flex', 'flexWrap': 'wrap', 'gap': '20px'}, children=[html.Div(style={'flex': '1', 'minWidth': '400px'}, children=[dash_table.DataTable(data=df_resumen.to_dict('records'), columns=[{"name": i, "id": i} for i in df_resumen.columns], style_as_list_view=True, style_header={'fontWeight': 'bold', 'backgroundColor': '#bdc3c7'}, style_cell={'padding': '10px', 'textAlign': 'left'}, page_size=10)]), html.Div(dcc.Graph(figure=fig_global), style={'flex': '1', 'minWidth': '500px'})])

@app.callback(Output('utilizacion-dia-container', 'children'), [Input('dia-selector-util', 'value'), Input('year-filter-util', 'value')])
def update_utilizacion_dia(dia, year):
    if not dia: return html.Div()
    df_dia = data_manager.get_utilization_by_day(dia, year)
    if df_dia.empty: return html.Div(f"No hay datos para {dia}.", style={'color': 'red'})
    fig = px.bar(df_dia, x="QUIRÓFANO", y="Media %", color="TURNO", barmode="group", title=f"Utilización Media - {dia}", color_discrete_map={"MAÑANA": "#f1c40f", "TARDE": "#2c3e50"})
    fig.update_yaxes(range=[0, 100])
    return html.Div([dcc.Graph(figure=fig)])

# 2. Tiempos Medios (Ya tiene su propio filtro)
@app.callback(Output('tiempos-search-results', 'children'), [Input('btn-buscar-tiempos', 'n_clicks')], [State('filter-cirujano', 'value'), State('filter-intervencion', 'value'), State('filter-diag', 'value'), State('filter-nhc', 'value'), State('filter-servicio', 'value'), State('filter-quirofano', 'value'), State('filter-anio', 'value'), State('filter-mes', 'value')])
def update_tiempos_search(n_clicks, cirujano, intervencion, diag, nhc, servicio, quirofano, anio, mes):
    if n_clicks == 0: return html.Div()
    filters = {'cirujano': cirujano, 'intervencion': intervencion, 'diagnostico': diag, 'nhc': nhc, 'servicio': servicio, 'quirofano': quirofano, 'anio': anio, 'mes': mes}
    if not any(v for v in filters.values() if v is not None and str(v).strip() != ""): return html.Div("⚠️ Filtros vacíos.", style={'color': '#d35400'})
    df_resumen, count = data_manager.get_custom_filtered_stats(filters)
    if count == 0: return html.Div("❌ Sin resultados.", style={'textAlign': 'center', 'padding': '20px'})
    return html.Div([html.H3(f"Resultados ({count} encontrados)"), dash_table.DataTable(data=df_resumen.to_dict('records'), columns=[{"name": i, "id": i} for i in df_resumen.columns], style_as_list_view=True, style_header={'backgroundColor': '#2c3e50', 'color': 'white'}, style_cell={'padding': '12px'}, style_data_conditional=[{'if': {'row_index': 'odd'}, 'backgroundColor': 'rgb(240, 240, 240)'}])])

# 3. Días Ingreso
@app.callback(Output('dias-ingreso-main-container', 'children'), [Input('year-filter-ingreso', 'value')])
def update_dias_ingreso_main(year):
    df_resumen = data_manager.get_admission_service_summary(year)
    fig_resumen = {}
    if not df_resumen.empty:
        fig_resumen = px.bar(df_resumen, x='Media', y='SERVICIO', orientation='h', title='Media de Días de Ingreso por Servicio', color='Media', color_continuous_scale='Reds')
        fig_resumen.update_layout(yaxis={'categoryorder':'total ascending'}, height=max(400, len(df_resumen) * 30), margin=dict(l=150))
    return html.Div(style={'display': 'flex', 'flexWrap': 'wrap', 'gap': '20px'}, children=[
            html.Div(style={'flex': '1', 'minWidth': '400px'}, children=[html.H4("Estadísticas por Servicio"), dash_table.DataTable(data=df_resumen.to_dict('records'), columns=[{"name": i, "id": i} for i in df_resumen.columns], style_as_list_view=True, style_header={'fontWeight': 'bold', 'backgroundColor': '#a2d9ce'}, style_cell={'padding': '10px', 'textAlign': 'left'}, page_size=10)]),
            html.Div(dcc.Graph(figure=fig_resumen), style={'flex': '1', 'minWidth': '400px'})
        ])

@app.callback(Output('dias-ingreso-detail-container', 'children'), [Input('service-dropdown-ingreso', 'value'), Input('year-filter-ingreso', 'value')])
def update_dias_ingreso_detail(servicio, year):
    if not servicio: return html.Div("Seleccione un servicio.")
    resumen_interv, df_detail = data_manager.get_admission_service_details(servicio, top_n=15, year=year)
    if resumen_interv.empty: return html.Div(f"No hay datos.", style={'color': 'red'})
    num_items = len(resumen_interv)
    dynamic_height = max(400, 200 + (num_items * 40))
    fig_bar = px.bar(resumen_interv, x='Media', y='INTERVENCIÓN P.', orientation='h', title=f"Días medios - Top 15 ({servicio})", color='Media', color_continuous_scale='Reds')
    fig_bar.update_layout(height=dynamic_height, margin=dict(l=220))
    fig_box = px.box(df_detail, x="DIAS", y="INTERVENCIÓN P.", title=f"Distribución (Boxplot)", color="INTERVENCIÓN P.")
    fig_box.update_layout(showlegend=False, height=dynamic_height, margin=dict(l=220))
    return html.Div([html.H3(f"Top 15 Intervenciones en {servicio}"), dash_table.DataTable(data=resumen_interv.to_dict('records'), columns=[{"name": i, "id": i} for i in resumen_interv.columns], style_as_list_view=True, style_header={'backgroundColor': '#a9dfbf', 'fontWeight': 'bold'}, style_cell={'padding': '10px', 'textAlign': 'left'}, style_data_conditional=[{'if': {'row_index': 'odd'}, 'backgroundColor': 'rgb(248, 248, 248)'}]), html.Hr(), html.Div([dcc.Graph(figure=fig_bar), html.Div(dcc.Graph(figure=fig_box), style={'marginTop': '30px'})])])

# 4. Casos Largos
@app.callback(Output('casos-largos-table-container', 'children'), [Input('year-filter-largos', 'value')])
def update_casos_largos_table(year):
    df_resumen = data_manager.get_long_cases_summary(year)
    return dash_table.DataTable(id='long-cases-table', data=df_resumen.to_dict('records'), columns=[{"name": "Intervención", "id": "INTERVENCIÓN P."}, {"name": "Nº Casos", "id": "Casos"}, {"name": "Media (min)", "id": "Media_Min"}], style_as_list_view=True, style_cell={'padding': '10px', 'textAlign': 'left'}, style_header={'backgroundColor': '#e59866', 'fontWeight': 'bold', 'color': 'white'}, style_data_conditional=[{'if': {'row_index': 'odd'}, 'backgroundColor': 'rgb(248, 248, 248)'}, {'if': {'state': 'active'}, 'backgroundColor': '#fad7a0', 'border': '1px solid #d35400'}], page_size=10)

@app.callback(Output('long-cases-detail-container', 'children'), [Input('long-cases-table', 'active_cell'), Input('long-cases-table', 'data'), Input('year-filter-largos', 'value')])
def update_long_cases_details(active_cell, rows, year):
    if not active_cell: return html.Div("Seleccione una intervención.", style={'textAlign': 'center', 'color': '#7f8c8d'})
    intervention_name = active_cell.get('row_id') or (rows[active_cell['row']].get('INTERVENCIÓN P.') if rows else None)
    if not intervention_name: return html.Div("Error ID.")
    df_full_int, df_top_10, umbral = data_manager.get_long_cases_details(intervention_name, year)
    if df_full_int.empty: return html.Div("Error carga.")
    fig_hist = px.histogram(df_full_int, x="TIEMPO.Q", nbins=30, title="Distribución")
    fig_hist.add_vline(x=umbral, line_dash="dash", line_color="red")
    fig_box = px.box(df_full_int, x="TIEMPO.Q", title="Dispersión")
    fig_box.add_vline(x=umbral, line_dash="dash", line_color="red")
    return html.Div([html.H2(f"🏥 {intervention_name}"), html.Div([html.H4("Top 10 Lentos"), dash_table.DataTable(data=df_top_10.to_dict('records'), columns=[{"name": i, "id": i} for i in df_top_10.columns])]), html.Div([dcc.Graph(figure=fig_hist), dcc.Graph(figure=fig_box)])])

# 5. Relación
@app.callback(Output('relacion-output-container', 'children'), [Input('service-selector-relacion', 'value'), Input('year-filter-relacion', 'value')])
def update_relacion_analysis(servicio, year):
    if not servicio: return html.Div("Seleccione un servicio.")
    df_plot, stats = data_manager.get_admission_vs_duration_data(servicio, year)
    if df_plot.empty: return html.Div(f"No hay datos válidos.", style={'color': 'red'})
    fig = px.scatter(df_plot, x="Z_SCORE", y="DIAS", title=f'Análisis: {servicio}', opacity=0.5, template="plotly_white", labels={"Z_SCORE": "Variación", "DIAS": "Estancia"}, trendline="ols", trendline_color_override="red")
    fig.add_vline(x=0, line_dash="dash", line_color="black")
    s_val = stats.get('spearman', 0)
    return html.Div([dcc.Graph(figure=fig), html.Div([html.P(f"Spearman: {s_val:.4f}")])])

# 6. Desviación
@app.callback(Output('analysis-container', 'children'), [Input('time-selector', 'value'), Input('year-filter-desviacion', 'value')])
def update_analysis_view(selected_time_col, year):
    if not selected_time_col: return html.Div()
    titulo_time = TIME_OPTIONS[selected_time_col]
    df_filtered = data_manager.get_dispersion_stats(selected_time_col, min_cases=50, year=year).sort_values(by='IQR_Minutos', ascending=False)
    # Scatter global simplificado para rendimiento
    df_scatter = data_manager.df_analysis.copy()
    if year: df_scatter = df_scatter[df_scatter['FECHA'].dt.year == int(year)]
    if len(df_scatter) > 5000: df_scatter = df_scatter.sample(5000)
    fig_scatter = px.strip(df_scatter, x='SERVICIO', y=selected_time_col, title=f"Dispersión Global: {titulo_time}", color='SERVICIO', stripmode='overlay')
    return html.Div([html.H4("Top Servicios con Mayor Dispersión (IQR)"), dash_table.DataTable(data=df_filtered.to_dict('records'), columns=[{"name": i, "id": i} for i in df_filtered.columns]), dcc.Graph(figure=fig_scatter)])

# 7. Retraso Turnos
@app.callback(Output('retraso-main-container', 'children'), [Input('turno-selector', 'value'), Input('year-filter-retraso', 'value')])
def update_retraso_main(turno, year):
    if not turno: return html.Div()
    df_base = data_manager.get_shift_delay_base_data(turno, year)
    if df_base.empty: return html.Div(f"No hay datos.", style={'color': 'red', 'textAlign': 'center'})
    
    df_anual = data_manager.get_shift_delay_annual_stats(df_base)
    df_top_days = data_manager.get_shift_delay_top_days(df_base)
    df_services = data_manager.get_shift_delay_services_stats(df_base)
    
    fig_bar = px.bar(df_anual, x="AÑO", y="retraso_medio", title=f"Retraso medio anual - {turno}")
    fig_bar.add_hline(y=0, line_dash="dash")
    
    fig_serv = px.bar(df_services.head(15), x="retraso_medio", y="SERVICIO", orientation='h', title="Servicios que más retrasan")
    fig_serv.update_layout(yaxis={'categoryorder':'total ascending'})
    
    return html.Div([
        html.Div([html.H4("Resumen"), dash_table.DataTable(id='delay-annual-table', data=df_anual.to_dict('records'), columns=[{"name": "Año", "id": "AÑO"}, {"name": "Retraso (min)", "id": "retraso_medio"}, {"name": "Hora", "id": "hora_media_str"}], style_as_list_view=True, style_cell={'textAlign': 'center'})]),
        html.Div(dcc.Graph(figure=fig_bar)),
        html.Hr(),
        html.Div([
            html.Div([html.H4("Top 10 Días"), dash_table.DataTable(data=df_top_days.to_dict('records'), columns=[{"name": "Fecha", "id": "FECHA_STR"}, {"name": "Retraso", "id": "RETRASO"}])], style={'flex': 1}),
            html.Div(dcc.Graph(figure=fig_serv), style={'flex': 1})
        ], style={'display': 'flex', 'gap': '20px'})
    ])

@app.callback(Output('retraso-monthly-container', 'children'), [Input('delay-annual-table', 'active_cell')], [State('delay-annual-table', 'data'), State('turno-selector', 'value')])
def update_retraso_monthly(active_cell, table_data, turno):
    if not table_data or not turno: return html.Div()
    selected_year = None
    if active_cell:
        row = active_cell['row']
        if row < len(table_data): selected_year = table_data[row].get("AÑO")
    if not selected_year: return html.Div()
    df_base = data_manager.get_shift_delay_base_data(turno) # Base sin filtro para sacar mes correcto
    df_monthly = data_manager.get_shift_delay_monthly_stats(df_base, selected_year)
    if df_monthly.empty: return html.Div("Sin datos mensuales.")
    fig = px.bar(df_monthly, x='MES_NOMBRE', y='retraso_medio', title=f"Detalle Mensual {selected_year}")
    fig.add_hline(y=0, line_dash="dash")
    return html.Div([dcc.Graph(figure=fig)], style={'marginTop': '30px', 'backgroundColor': '#ebf5fb', 'padding': '20px'})

# 8. Tiempos Muertos
@app.callback(Output('tiempos-muertos-container', 'children'), [Input('year-filter-muertos', 'value')])
def update_tiempos_muertos(year):
    df_room_stats, df_usage, df_service_stats = data_manager.get_downtime_analysis(year)
    fig_bar_room = {}
    if not df_room_stats.empty:
        fig_bar_room = px.bar(df_room_stats, x='QUIRÓFANO', y='MEDIA_TIEMPO_MUERTO', title="Media de Tiempo Muerto (min)", color='MEDIA_TIEMPO_MUERTO', color_continuous_scale='Reds')
    fig_heatmap = {}
    if not df_usage.empty:
        pivot_uso = df_usage.pivot(index='SERVICIO', columns='QUIRÓFANO', values='porcentaje').fillna(0)
        fig_heatmap = px.imshow(pivot_uso, text_auto=".1f", aspect="auto", title="Mapa de Calor: % de Uso", color_continuous_scale="YlGnBu")
    fig_bar_serv = {}
    if not df_service_stats.empty:
        fig_bar_serv = px.bar(df_service_stats, x='MEDIA_TIEMPO_MUERTO', y='SERVICIO', orientation='h', title="Tiempos Muertos Medios por Servicio", color='MEDIA_TIEMPO_MUERTO', color_continuous_scale='OrRd')
        fig_bar_serv.update_layout(yaxis={'categoryorder':'total ascending'}, height=600)
    
    return html.Div([
        html.Div(style={'display': 'flex', 'flexWrap': 'wrap', 'gap': '20px', 'marginBottom': '40px'}, children=[html.Div(dcc.Graph(figure=fig_bar_room), style={'flex': '1', 'minWidth': '500px'}), html.Div(dcc.Graph(figure=fig_heatmap), style={'flex': '1', 'minWidth': '500px'})]),
        html.Hr(),
        html.Div([html.H3("Tiempos Muertos por Servicio"), dcc.Graph(figure=fig_bar_serv)])
    ])

# 9. Secuencia Casos
@app.callback(Output('secuencia-casos-container', 'children'), [Input('service-selector-secuencia', 'value'), Input('year-filter-secuencia', 'value')])
def update_secuencia_casos(service, year):
    df_seq, stats_seq = data_manager.get_case_order_analysis(service, year)
    if df_seq.empty: return html.Div("No hay datos suficientes.", style={'color': 'red', 'padding': '20px'})
    fig_line = px.line(stats_seq, x='ORDEN_CASO', y='Media', markers=True, title=f"Tendencia del Tiempo de Preparación Promedio{' (' + service + ')' if service else ''}")
    fig_box = px.box(df_seq, x='ORDEN_CASO', y='TIEMPO PREP', title=f"Dispersión")
    q95 = df_seq['TIEMPO PREP'].quantile(0.95)
    fig_box.update_yaxes(range=[0, q95 * 1.5])
    return html.Div([
        html.Div([html.Div(dcc.Graph(figure=fig_line), style={'flex': 1}), html.Div(dcc.Graph(figure=fig_box), style={'flex': 1})], style={'display': 'flex', 'gap': '20px'}),
        html.Hr(), html.H4("Datos Detallados"), dash_table.DataTable(data=stats_seq.to_dict('records'), columns=[{"name": i, "id": i} for i in stats_seq.columns])
    ])

# 10. Capacidad Turnos
@app.callback(Output('capacidad-turnos-container', 'children'), [Input('service-selector-capacidad', 'value'), Input('year-filter-capacidad', 'value')])
def update_capacidad_turnos(service, year):
    df_stats = data_manager.get_cases_per_session_analysis(service, year)
    if df_stats.empty: return html.Div("No hay datos disponibles.", style={'color': 'red', 'padding': '20px'})
    if not service:
        summary_plot = df_stats.groupby(['SERVICIO', 'TURNO'])['MEDIA_CASOS'].mean().reset_index()
        top_services = summary_plot.groupby('SERVICIO')['MEDIA_CASOS'].max().nlargest(20).index
        summary_plot = summary_plot[summary_plot['SERVICIO'].isin(top_services)]
        fig = px.bar(summary_plot, x='SERVICIO', y='MEDIA_CASOS', color='TURNO', barmode='group')
        return html.Div([dcc.Graph(figure=fig), html.Hr(), html.H4("Detalle Completo por Sala"), dash_table.DataTable(data=df_stats.to_dict('records'), columns=[{"name": i, "id": i} for i in df_stats.columns], page_size=15)])
    fig = px.bar(df_stats, x='QUIRÓFANO', y='MEDIA_CASOS', color='TURNO', barmode='group')
    pivot_data = df_stats.pivot(index='QUIRÓFANO', columns='TURNO', values='MEDIA_CASOS')
    fig_heat = px.imshow(pivot_data, text_auto=".1f", aspect="auto")
    return html.Div([html.Div([html.Div(dcc.Graph(figure=fig), style={'flex': 1}), html.Div(dcc.Graph(figure=fig_heat), style={'flex': 1})], style={'display': 'flex', 'gap': '20px'}), html.Hr(), html.H4(f"Estadísticas Detalladas - {service}"), dash_table.DataTable(data=df_stats.to_dict('records'), columns=[{"name": i, "id": i} for i in df_stats.columns])])

# 11. Mapa Calor
@app.callback(Output('mapa-calor-container', 'children'), [Input('quirofano-selector-mapa', 'value'), Input('year-filter-mapa', 'value')])
def update_mapa_calor(quirofano, year):
    df_map = data_manager.get_heatmap_load_data(quirofano, year)
    if df_map.empty: return html.Div("No hay datos suficientes.", style={'color': 'red', 'padding': '20px'})
    dias_orden = ['Lunes', 'Martes', 'Miércoles', 'Jueves', 'Viernes']
    fig = go.Figure(data=go.Heatmap(z=df_map['TIEMPO.Q'], x=df_map['SEMANA'], y=df_map['DIA_NOMBRE'], colorscale='Hot_r'))
    fig.update_layout(yaxis={'categoryorder': 'array', 'categoryarray': dias_orden[::-1]})
    return html.Div([dcc.Graph(figure=fig)])

# 12. Comparativa
@app.callback(Output('comparativa-container', 'children'), [Input('comparativa-type', 'value'), Input('year-filter-comparativa', 'value')])
def update_comparativa(target_type, year):
    df_stats = data_manager.get_entity_surgeon_comparison(target_type, year)
    
    if df_stats.empty:
        return html.Div("No hay datos suficientes para el análisis. Verifique la selección o los filtros.", style={'color': '#c0392b', 'padding': '20px', 'backgroundColor': '#fadbd8', 'borderRadius': '5px'})
    
    col_key = df_stats.columns[0]
    df_plot = df_stats.head(20) # Top 20 para limpieza visual
    
    # Gráfico 1: Puntualidad
    df_delay = df_plot.sort_values(by='Retraso_Medio_Inicio', ascending=True)
    fig_delay = px.bar(
        df_delay, x='Retraso_Medio_Inicio', y=col_key, orientation='h',
        title=f"Puntualidad Media (Retraso Inicio)",
        labels={'Retraso_Medio_Inicio': 'Minutos'},
        color='Retraso_Medio_Inicio', color_continuous_scale='RdYlGn_r'
    )
    fig_delay.add_vline(x=0, line_dash="dash", line_color="black")

    # Gráfico 2: Eficiencia/Duración
    df_dur = df_plot.sort_values(by='Duracion_Media', ascending=True)
    fig_dur = px.bar(
        df_dur, x='Duracion_Media', y=col_key, orientation='h',
        title=f"Duración Media Intervención",
        labels={'Duracion_Media': 'Minutos'},
        color='Duracion_Media', color_continuous_scale='Blues'
    )

    # Gráfico 3: Scatter
    fig_scatter = px.scatter(
        df_stats, x='Retraso_Medio_Inicio', y='Duracion_Media',
        hover_name=col_key, size='N_Total_Casos',
        title=f"Mapa de Posicionamiento: Puntualidad vs Duración",
        labels={'Retraso_Medio_Inicio': 'Retraso Inicio (min)', 'Duracion_Media': 'Duración Cirugía (min)'},
        color='N_Total_Casos'
    )
    fig_scatter.add_vline(x=0, line_dash="dash")

    return html.Div([
        html.Div([
            html.Div(dcc.Graph(figure=fig_delay), style={'flex': 1, 'minWidth': '400px'}),
            html.Div(dcc.Graph(figure=fig_dur), style={'flex': 1, 'minWidth': '400px'}),
        ], style={'display': 'flex', 'flexWrap': 'wrap', 'gap': '20px'}),
        html.Hr(),
        dcc.Graph(figure=fig_scatter),
        html.Hr(),
        html.H3("Datos Detallados"),
        dash_table.DataTable(
            data=df_stats.to_dict('records'),
            columns=[{"name": i, "id": i} for i in df_stats.columns],
            style_as_list_view=True,
            style_header={'fontWeight': 'bold', 'backgroundColor': '#d5dbdb'},
            style_cell={'textAlign': 'center', 'padding': '10px'},
            page_size=15,
            sort_action='native'
        )
    ])

server = app.server

if __name__ == "__main__":
    app.run_server(debug=False, host="0.0.0.0", port=8050)