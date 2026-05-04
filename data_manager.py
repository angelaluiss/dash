import pandas as pd
import numpy as np
import os

class DataAnalyzer:
    def __init__(self, base_dir=None):
        # Rutas locales:
        # - usa la carpeta que indicaste en tu PC
        # - si no existe, intenta usar la carpeta donde está este script
        # - también permite sobreescribirla con la variable de entorno DASH_HOSPITAL_BASE_DIR
        default_base_dir = r"C:\Users\angel\OneDrive\Escritorio\sjd"
        script_dir = os.path.dirname(os.path.abspath(__file__))
        env_base_dir = os.getenv("DASH_HOSPITAL_BASE_DIR")

        candidate_dirs = [base_dir, env_base_dir, default_base_dir, script_dir]
        candidate_dirs = [d for d in candidate_dirs if d]

        resolved_base_dir = default_base_dir
        for candidate in candidate_dirs:
            main_candidate = os.path.join(candidate, "Agregado_con_precios.xlsx")
            if os.path.exists(main_candidate):
                resolved_base_dir = candidate
                break

        self.base_dir = resolved_base_dir
        self.file_path_main = os.path.join(self.base_dir, "Agregado_con_precios.xlsx")
        self.file_path_refs = os.path.join(self.base_dir, "Libro1.xlsx")

        # DataFrames de estado
        self.df_full = pd.DataFrame()     
        self.df_clean = pd.DataFrame()    
        self.df_analysis = pd.DataFrame()
        self.df_entidades = pd.DataFrame() 
        
        # Ejecución secuencial
        self._load_reference_data() 
        self._load_raw_data()
        self._run_quality_audit()         
        self._prepare_deviation_analysis() 

    def _load_reference_data(self):
        try:
            if os.path.exists(self.file_path_refs):
                df_ent = pd.read_excel(self.file_path_refs, sheet_name='ENTIDADES')
                df_ent.columns = df_ent.columns.str.strip().str.upper()
                if 'CÓDIGO' in df_ent.columns and 'DESCRIPCIÓN' in df_ent.columns:
                    self.df_entidades = df_ent[['CÓDIGO', 'DESCRIPCIÓN']].copy()
                    self.df_entidades['CÓDIGO'] = self.df_entidades['CÓDIGO'].astype(str).str.strip()
            else:
                print(f"Aviso: No se encontró Libro1.xlsx en {self.file_path_refs}")
        except Exception as e:
            print(f"Error cargando referencias: {e}")

    def _load_raw_data(self):
        try:
            df = pd.read_excel(self.file_path_main, header=3)
            print(f"Datos cargados desde: {self.file_path_main}")
            df['FECHA'] = pd.to_datetime(df['FECHA'], errors='coerce')
            
            self.time_cols_raw = ["ENTRADA.BQ", "ENTRADA.Q", "INICIO INT.", "FIN.INT", "SALIDA.Q", "SALIDA.BQ"]
            for col in self.time_cols_raw:
                df[col] = pd.to_datetime(
                    df["FECHA"].dt.date.astype(str) + " " + df[col].astype(str),
                    errors="coerce"
                )
            if "F.ADM" in df.columns:
                df["F.ADM"] = pd.to_datetime(df["F.ADM"], errors="coerce", dayfirst=True)
            if "F.ALTA" in df.columns:
                df["F.ALTA"] = pd.to_datetime(df["F.ALTA"], errors="coerce", dayfirst=True)

            # Importes económicos
            cols_econ = ['Importe total facturación', 'Importe sin estancias']
            for col in cols_econ:
                if col in df.columns:
                    df[col] = pd.to_numeric(df[col], errors='coerce').fillna(0)
                else:
                    df[col] = 0.0

            self.df_raw = df
        except Exception as e:
            print(f"Error cargando datos: {e}")
            self.df_raw = pd.DataFrame()

    def _run_quality_audit(self):
        if self.df_raw.empty: return
        df = self.df_raw.copy()

        mask_entry = df["ENTRADA.BQ"] > df["ENTRADA.Q"]
        df.loc[mask_entry, "ENTRADA.Q"] += pd.Timedelta(days=1)
        mask_inicio = df["INICIO INT."] < df[["ENTRADA.Q", "ENTRADA.BQ"]].min(axis=1)
        df.loc[mask_inicio, "INICIO INT."] += pd.Timedelta(days=1)
        mask_fin = df["FIN.INT"] < df["INICIO INT."]
        df.loc[mask_fin, ["FIN.INT", "SALIDA.BQ", "SALIDA.Q"]] += pd.Timedelta(days=1)
        mask_salida = df["SALIDA.BQ"] < df["SALIDA.Q"]
        df.loc[mask_salida, "SALIDA.BQ"] += pd.Timedelta(days=1)

        entrada_q_temp = df["ENTRADA.Q"].fillna(df["INICIO INT."]).fillna(df["ENTRADA.BQ"])
        salida_q_temp = df["SALIDA.Q"].fillna(df["FIN.INT"]).fillna(df["SALIDA.BQ"])
        mask_midnight = salida_q_temp < entrada_q_temp
        salida_q_temp.loc[mask_midnight] += pd.Timedelta(days=1)
        df["_TIEMPO_CHECK"] = (salida_q_temp - entrada_q_temp).dt.total_seconds() / 60

        def clasificar_error(row):
            errores = []
            if any(pd.isnull(row[c]) for c in self.time_cols_raw): errores.append("Campos de tiempo nulos")
            if pd.notnull(row["ENTRADA.BQ"]) and pd.notnull(row["ENTRADA.Q"]) and row["ENTRADA.BQ"] > row["ENTRADA.Q"]: errores.append("ENTRADA.BQ posterior a ENTRADA.Q")
            entradas = [x for x in [row["ENTRADA.Q"], row["ENTRADA.BQ"]] if pd.notnull(x)]
            if pd.notnull(row["INICIO INT."]) and entradas and row["INICIO INT."] < max(entradas): errores.append("INICIO INT antes de alguna ENTRADA")
            if pd.notnull(row["FIN.INT"]) and pd.notnull(row["INICIO INT."]) and row["FIN.INT"] < row["INICIO INT."]: errores.append("FIN.INT antes de INICIO INT")
            salidas = [x for x in [row["SALIDA.Q"], row["SALIDA.BQ"]] if pd.notnull(x)]
            if pd.notnull(row["FIN.INT"]) and salidas and row["FIN.INT"] > max(salidas): errores.append("FIN.INT posterior a SALIDA")
            if pd.notnull(row["SALIDA.BQ"]) and pd.notnull(row["SALIDA.Q"]) and row["SALIDA.BQ"] < row["SALIDA.Q"]: errores.append("SALIDA.BQ anterior a SALIDA.Q")
            if pd.isnull(row["_TIEMPO_CHECK"]) or row["_TIEMPO_CHECK"] == 0: errores.append("Duración igual a 0 minutos")
            elif row["_TIEMPO_CHECK"] > 600: errores.append("Duración mayor a 600 minutos")
            return ", ".join(errores) if errores else None

        df["tipo_error"] = df.apply(clasificar_error, axis=1)
        df["error_registro"] = df["tipo_error"].notna()

        self.df_full = df.copy()
        self.df_clean = df[df["error_registro"] == False].copy().drop(columns=["_TIEMPO_CHECK"])
        print(f"Auditoría completada. Limpios: {len(self.df_clean)}")

    def _prepare_deviation_analysis(self):
        if self.df_clean.empty: return
        df = self.df_clean.copy()

        df['SALIDA.BQ FIXED'] = np.where(df['SALIDA.BQ'].notna(), df['SALIDA.BQ'], df[['SALIDA.Q', 'FIN.INT']].max(axis=1))
        df['ENTRADA.BQ FIXED'] = np.where(df['ENTRADA.BQ'].notna(), df['ENTRADA.BQ'], df[['ENTRADA.Q', 'INICIO INT.']].min(axis=1))
        mask_bq = df["SALIDA.BQ FIXED"] < df["ENTRADA.BQ FIXED"]
        df.loc[mask_bq, "SALIDA.BQ FIXED"] += pd.Timedelta(days=1)
        df["TIEMPO BLOQUE"] = (df["SALIDA.BQ FIXED"] - df["ENTRADA.BQ FIXED"]).dt.total_seconds() / 60

        df["ENTRADA.Q FIXED"] = df["ENTRADA.Q"].fillna(df["INICIO INT."]).fillna(df["ENTRADA.BQ"])
        df["SALIDA.Q FIXED"] = df["SALIDA.Q"].fillna(df["FIN.INT"]).fillna(df["SALIDA.BQ"])
        mask_q = df["SALIDA.Q FIXED"] < df["ENTRADA.Q FIXED"]
        df.loc[mask_q, "SALIDA.Q FIXED"] += pd.Timedelta(days=1)
        df["TIEMPO.Q"] = (df["SALIDA.Q FIXED"] - df["ENTRADA.Q FIXED"]).dt.total_seconds() / 60

        df["entrada_preparacion"] = np.where(df["ENTRADA.Q"].notna(), df["ENTRADA.Q"], df["ENTRADA.BQ"])
        tiempo_prep = (df["INICIO INT."] - df["entrada_preparacion"]).dt.total_seconds() / 60
        mask_neg_prep = tiempo_prep < 0
        df["TIEMPO PREP"] = tiempo_prep
        if mask_neg_prep.any():
            adjusted_inicio = df.loc[mask_neg_prep, "INICIO INT."] + pd.Timedelta(days=1)
            df.loc[mask_neg_prep, "TIEMPO PREP"] = (adjusted_inicio - df.loc[mask_neg_prep, "entrada_preparacion"]).dt.total_seconds() / 60
        df.loc[df["INICIO INT."].isna() | df["entrada_preparacion"].isna(), "TIEMPO PREP"] = np.nan

        df['INICIO INT. FIXED'] = np.where(df['INICIO INT.'].notna(), df["INICIO INT."], df[['ENTRADA.Q', 'ENTRADA.BQ']].max(axis=1))
        df['FIN.INT FIXED'] = np.where(df['FIN.INT'].notna(), df["FIN.INT"], df[['SALIDA.Q', 'SALIDA.BQ']].min(axis=1))
        mask_int = df["FIN.INT FIXED"] < df["INICIO INT. FIXED"]
        df.loc[mask_int, "FIN.INT FIXED"] += pd.Timedelta(days=1)
        df["TIEMPO INT."] = (df["FIN.INT FIXED"] - df["INICIO INT. FIXED"]).dt.total_seconds() / 60

        df["salida_cierre"] = np.where(df["SALIDA.Q"].notna(), df["SALIDA.Q"], df["SALIDA.BQ"])
        tiempo_cierre = (df["salida_cierre"] - df["FIN.INT"]).dt.total_seconds() / 60
        mask_neg_cierre = tiempo_cierre < 0
        df["TIEMPO CIERRE"] = tiempo_cierre
        if mask_neg_cierre.any():
            adjusted_salida = df.loc[mask_neg_cierre, "salida_cierre"] + pd.Timedelta(days=1)
            df.loc[mask_neg_cierre, "TIEMPO CIERRE"] = (adjusted_salida - df.loc[mask_neg_cierre, "FIN.INT"]).dt.total_seconds() / 60
        df.loc[df["FIN.INT"].isna() | df["salida_cierre"].isna(), "TIEMPO CIERRE"] = np.nan

        df["salida_ref_rec"] = np.where(df["SALIDA.Q"].notna(), df["SALIDA.Q"], df["FIN.INT"])
        tiempo_rec = (df["SALIDA.BQ"] - df["salida_ref_rec"]).dt.total_seconds() / 60
        mask_neg_rec = tiempo_rec < 0
        df["TIEMPO REC."] = tiempo_rec
        if mask_neg_rec.any():
            adjusted_salida_bq = df.loc[mask_neg_rec, "SALIDA.BQ"] + pd.Timedelta(days=1)
            df.loc[mask_neg_rec, "TIEMPO REC."] = (adjusted_salida_bq - df.loc[mask_neg_rec, "salida_ref_rec"]).dt.total_seconds() / 60
        df.loc[df["SALIDA.BQ"].isna() | df["salida_ref_rec"].isna(), "TIEMPO REC."] = np.nan

        # --- DEFINICIÓN DE MÁSCARAS ---
        campos_derivados = ["TIEMPO REC.", "TIEMPO CIERRE", "TIEMPO INT.", "TIEMPO PREP", "TIEMPO.Q", "TIEMPO BLOQUE"]
        mask_valid_nan = df[campos_derivados].notna().all(axis=1)
        mask_valid_duration = (df[campos_derivados] <= 600).all(axis=1)
        
        df_final = df[mask_valid_nan & mask_valid_duration].copy()
        # -------------------------------------------

        subset_dedup = ['FECHA', 'SERVICIO', 'INTERVENCIÓN P.', 'ENTRADA.Q']
        if 'NHC' in df_final.columns: subset_dedup.append('NHC')
        df_final = df_final.drop_duplicates(subset=subset_dedup)

        col_entidad = self._find_column(df_final, ['ENTIDAD', 'ASEGURADORA'])
        if col_entidad:
            df_final['ENTIDAD_KEY'] = df_final[col_entidad].astype(str).str.strip()
            if not self.df_entidades.empty:
                df_final = pd.merge(df_final, self.df_entidades, left_on='ENTIDAD_KEY', right_on='CÓDIGO', how='left')
            
            if 'DESCRIPCIÓN' not in df_final.columns:
                df_final['DESCRIPCIÓN'] = df_final[col_entidad].astype(str)
            else:
                df_final['DESCRIPCIÓN'] = df_final['DESCRIPCIÓN'].fillna(df_final[col_entidad].astype(str))
        else:
            df_final['DESCRIPCIÓN'] = 'Desconocido'
            
        df_final['TURNO'] = np.where(df_final['ENTRADA.Q FIXED'].dt.hour < 15, 'MAÑANA', 'TARDE')
        dias_map = {'Monday': 'Lunes', 'Tuesday': 'Martes', 'Wednesday': 'Miércoles', 'Thursday': 'Jueves', 'Friday': 'Viernes', 'Saturday': 'Sábado', 'Sunday': 'Domingo'}
        df_final['DIA_SEMANA'] = df_final['FECHA'].dt.day_name().map(dias_map)

        if 'INTERVENCIÓN P.' in df_final.columns:
            df_final['INTERVENCIÓN P.'] = df_final['INTERVENCIÓN P.'].astype(str).str.strip()

        self.df_analysis = df_final

    # --- HELPERS ---

    def _find_column(self, df, candidates):
        for cand in candidates:
            if cand in df.columns: return cand
        df_cols_upper = {c.upper(): c for c in df.columns}
        for cand in candidates:
            if cand.upper() in df_cols_upper: return df_cols_upper[cand.upper()]
        return None

    def _filter_by_year(self, df, year):
        if year is None: return df
        if df.empty or 'FECHA' not in df.columns: return df
        return df[df['FECHA'].dt.year == int(year)]

    def get_available_years(self):
        years = set()
        if not self.df_analysis.empty:
            years.update(self.df_analysis['FECHA'].dt.year.dropna().unique().astype(int))
        years.update([2023, 2024, 2025, 2026])
        return sorted(list(years))

    def get_error_distribution(self):
        if self.df_full.empty: return pd.DataFrame()
        errores_df = self.df_full[self.df_full["error_registro"] == True]["tipo_error"]
        all_errors = errores_df.str.split(", ").explode()
        if all_errors.empty: return pd.DataFrame()
        counts = all_errors.value_counts().reset_index()
        counts.columns = ['Tipo de Error', 'Frecuencia']
        return counts

    def get_services_list(self):
        if self.df_analysis.empty: return []
        servicios = self.df_analysis['SERVICIO'].dropna().unique()
        return sorted([str(s) for s in servicios])
    
    def get_unique_values(self, column):
        if self.df_analysis.empty: return []
        col_name = column if column in self.df_analysis.columns else self._find_column(self.df_analysis, [column])
        if not col_name: return []
        return sorted([str(v) for v in self.df_analysis[col_name].dropna().unique()])
    
    def get_interventions_list(self):
        if self.df_analysis.empty: return []
        interv = self.df_analysis['INTERVENCIÓN P.'].dropna().astype(str).str.strip().unique()
        return sorted([str(s) for s in interv])

    # --- Intervenciones con Múltiples Entidades ---
    def get_interventions_with_multiple_entities(self):
        """Retorna lista de intervenciones que tienen al menos 2 entidades diferentes."""
        if self.df_analysis.empty: return []
        df = self.df_analysis.copy()
        
        col_ent = 'DESCRIPCIÓN' if 'DESCRIPCIÓN' in df.columns else self._find_column(df, ['ENTIDAD', 'ASEGURADORA'])
        if not col_ent: return []

        if 'INTERVENCIÓN P.' in df.columns:
             df['INTERVENCIÓN P.'] = df['INTERVENCIÓN P.'].astype(str).str.strip()
        
        # Agrupar y contar entidades únicas
        counts = df.groupby('INTERVENCIÓN P.')[col_ent].nunique()
        multi_ent = counts[counts > 1].index.tolist()
        
        return sorted([str(s) for s in multi_ent])

    # --- FUNCIONES DE ANÁLISIS ECONÓMICO AVANZADO ---

    def get_opportunity_cost_data(self, year=None):
        if self.df_analysis.empty: return pd.DataFrame(), 0
        df = self._filter_by_year(self.df_analysis, year)
        
        total_revenue_q = df['Importe sin estancias'].sum()
        total_time_q = df['TIEMPO.Q'].sum()
        
        avg_value_per_minute = 0
        if total_time_q > 0:
            avg_value_per_minute = total_revenue_q / total_time_q
            
        col_quirofano = self._find_column(df, ['QUIRÓFANO', 'QUIROFANO', 'SALA'])
        if not col_quirofano: return pd.DataFrame(), 0
        
        df_sort = df.sort_values(by=[col_quirofano, 'FECHA', 'ENTRADA.Q FIXED'])
        df_sort['prev_salida'] = df_sort.groupby([col_quirofano, 'FECHA'])['SALIDA.Q FIXED'].shift(1)
        df_sort['TIEMPO_MUERTO'] = (df_sort['ENTRADA.Q FIXED'] - df_sort['prev_salida']).dt.total_seconds() / 60
        df_dt = df_sort[(df_sort['TIEMPO_MUERTO'] > 0) & (df_sort['TIEMPO_MUERTO'] < 120)].copy()
        
        df_dt['COSTE_OPORTUNIDAD'] = df_dt['TIEMPO_MUERTO'] * avg_value_per_minute
        
        summary = df_dt.groupby(col_quirofano).agg(
            Minutos_Perdidos=('TIEMPO_MUERTO', 'sum'),
            Coste_Potencial_Perdido=('COSTE_OPORTUNIDAD', 'sum')
        ).reset_index().sort_values('Coste_Potencial_Perdido', ascending=False)
        
        return summary.round(2), round(avg_value_per_minute, 2)

    def get_pareto_data(self, year=None):
        if self.df_analysis.empty: return pd.DataFrame()
        df = self._filter_by_year(self.df_analysis, year)
        
        df_pareto = df.groupby('INTERVENCIÓN P.')['Importe total facturación'].agg(['sum', 'count']).reset_index()
        df_pareto.columns = ['Intervención', 'Facturacion_Total', 'Num_Casos']
        df_pareto = df_pareto.sort_values(by='Facturacion_Total', ascending=False)
        
        total_global = df_pareto['Facturacion_Total'].sum()
        if total_global == 0: return pd.DataFrame()
        
        df_pareto['Acumulado_Pct'] = df_pareto['Facturacion_Total'].cumsum() / total_global * 100
        
        def classify_abc(pct):
            if pct <= 80: return 'A (Top 80%)'
            elif pct <= 95: return 'B (Siguiente 15%)'
            else: return 'C (Último 5%)'
            
        df_pareto['Clase'] = df_pareto['Acumulado_Pct'].apply(classify_abc)
        return df_pareto.head(50)

    def get_daily_revenue_data(self, year=None):
        if self.df_analysis.empty: return pd.DataFrame()
        df = self._filter_by_year(self.df_analysis, year)
        
        if 'DIAS' not in df.columns: 
            df["F.ADM"] = pd.to_datetime(df["F.ADM"], format="%d/%m/%y", errors="coerce", dayfirst=True)
            df["F.ALTA"] = pd.to_datetime(df["F.ALTA"], format="%d/%m/%y", errors="coerce", dayfirst=True)
            df["DIAS"] = (df["F.ALTA"] - df["F.ADM"]).dt.days
            
        df_stay = df[(df['DIAS'] > 0) & (df['DIAS'] <= 30)].copy()
        df_stay['INGRESO_HOSP'] = df_stay['Importe total facturación'] - df_stay['Importe sin estancias']
        df_stay['INGRESO_DIARIO'] = df_stay['INGRESO_HOSP'] / df_stay['DIAS']
        
        df_stay = df_stay[df_stay['INGRESO_DIARIO'] > 0]
        trend = df_stay.groupby('DIAS')['INGRESO_DIARIO'].median().reset_index()
        return trend.round(2)

    def get_price_dispersion_data(self, intervention_name, year=None):
        if self.df_analysis.empty or not intervention_name: return pd.DataFrame()
        df = self._filter_by_year(self.df_analysis, year)
        
        target_name = str(intervention_name).strip()
        df_int = df[df['INTERVENCIÓN P.'] == target_name].copy()
        
        if df_int.empty: return pd.DataFrame()
        
        col_ent = 'DESCRIPCIÓN' if 'DESCRIPCIÓN' in df.columns else self._find_column(df, ['ENTIDAD', 'ASEGURADORA'])
        if not col_ent: return pd.DataFrame()
        
        df_res = df_int[[col_ent, 'Importe total facturación']].copy()
        df_res.columns = ['Entidad', 'Precio']
        
        # Permitir precios 0 para visualización de datos faltantes/bajos
        df_res = df_res[df_res['Precio'] >= 0] 
        
        return df_res
    
    def get_service_price_dispersion_data(self, year=None):
        """Retorna los datos de facturación a nivel de servicio para análisis de dispersión."""
        if self.df_analysis.empty: return pd.DataFrame()
        
        df = self._filter_by_year(self.df_analysis, year)
        
        # Validar que existan las columnas necesarias
        if 'SERVICIO' not in df.columns or 'Importe total facturación' not in df.columns:
            return pd.DataFrame()
        
        df_res = df[['SERVICIO', 'Importe total facturación']].copy()
        df_res.columns = ['Servicio', 'Facturacion']
        
        # Limpiar datos: asegurar numéricos y descartar nulos/negativos
        df_res['Facturacion'] = pd.to_numeric(df_res['Facturacion'], errors='coerce')
        df_res = df_res.dropna(subset=['Facturacion'])
        df_res = df_res[df_res['Facturacion'] >= 0] 
        
        return df_res

    # --- MÉTODOS ANALÍTICOS ---
    
    def get_custom_filtered_stats(self, filters):
        if self.df_analysis.empty: return pd.DataFrame(), 0
        df = self.df_analysis.copy()
        if filters.get('cirujano'):
            col_cir = self._find_column(df, ['CIRUJANO', 'NOMBRE CIRUJANO', 'CIRUJANO PPAL'])
            if col_cir: df = df[df[col_cir].astype(str).str.contains(filters['cirujano'], case=False, na=False)]
        if filters.get('intervencion'):
            if 'INTERVENCIÓN P.' in df.columns: df = df[df['INTERVENCIÓN P.'] == filters['intervencion']]
        if filters.get('diagnostico'):
            col_diag = self._find_column(df, ['DIAGNÓSTICO.', 'DIAGNÓSTICO', 'DIAG.', 'DIAG'])
            if col_diag: df = df[df[col_diag].astype(str).str.contains(filters['diagnostico'], case=False, na=False)]
        if filters.get('servicio'): df = df[df['SERVICIO'] == filters['servicio']]
        if filters.get('quirofano'):
            col_q = self._find_column(df, ['QUIRÓFANO', 'QUIROFANO', 'SALA'])
            if col_q: df = df[df[col_q] == filters['quirofano']]
        if filters.get('nhc'): df = df[df['NHC'].astype(str) == str(filters['nhc'])]
        if filters.get('anio'):
            try: y = int(filters['anio']); df = df[df['FECHA'].dt.year == y]
            except: pass
        if filters.get('mes'):
            try: m = int(filters['mes']); df = df[df['FECHA'].dt.month == m]
            except: pass
        if df.empty: return pd.DataFrame(), 0
        cols_tiempos = ["TIEMPO BLOQUE", "TIEMPO.Q", "TIEMPO PREP", "TIEMPO INT.", "TIEMPO CIERRE", "TIEMPO REC."]
        cols_existentes = [c for c in cols_tiempos if c in df.columns]
        if not cols_existentes: return pd.DataFrame(), 0
        resumen = df[cols_existentes].agg(['mean', 'median', 'std', 'min', 'max', 'count']).T.reset_index()
        resumen.columns = ['Tipo de Tiempo', 'Media', 'Mediana', 'Desv. Std', 'Mín', 'Máx', 'Recuento']
        return resumen.round(1), len(df)

    def get_dispersion_stats(self, time_col, min_cases=0, year=None):
        if self.df_analysis.empty or time_col not in self.df_analysis.columns: return pd.DataFrame()
        df = self._filter_by_year(self.df_analysis, year)
        df_valid = df.drop_duplicates(subset=['FECHA', 'SERVICIO', 'INTERVENCIÓN P.', 'ENTRADA.Q'])
        df_valid = df_valid.dropna(subset=[time_col])
        def iqr_func(x): return x.quantile(0.75) - x.quantile(0.25)
        stats = df_valid.groupby('SERVICIO')[time_col].agg(
            Media_Minutos=('mean'), Desviacion_Estandar=('std'),
            IQR_Minutos=(iqr_func), Num_Intervenciones=('count')
        ).reset_index()
        if min_cases > 0: stats = stats[stats['Num_Intervenciones'] >= min_cases]
        return stats.round(1)

    def get_top_deviated_interventions(self, service, time_col, year=None):
        if self.df_analysis.empty or time_col not in self.df_analysis.columns: return pd.DataFrame()
        df = self._filter_by_year(self.df_analysis, year)
        df_clean_dedup = df.drop_duplicates(subset=['FECHA', 'SERVICIO', 'INTERVENCIÓN P.', 'ENTRADA.Q'])
        service_df = df_clean_dedup[df_clean_dedup["SERVICIO"] == service].dropna(subset=[time_col])
        if service_df.empty: return pd.DataFrame()
        service_mean = service_df[time_col].mean()
        interv_stats = service_df.groupby("INTERVENCIÓN P.")[time_col].agg(['mean', 'count']).reset_index()
        interv_stats = interv_stats[interv_stats['count'] > 1]
        interv_stats["VARIACIÓN ABS"] = abs(interv_stats["mean"] - service_mean)
        return interv_stats.sort_values(by="VARIACIÓN ABS", ascending=False).head(10).round(1)

    def get_admission_vs_duration_data(self, service, year=None):
        if self.df_raw.empty: return pd.DataFrame(), {}
        df = self._filter_by_year(self.df_raw, year).copy()
        df['INICIO INT. FIXED'] = np.where(df['INICIO INT.'].notna(), df["INICIO INT."], df[['ENTRADA.Q', 'ENTRADA.BQ']].max(axis=1))
        df['FIN.INT FIXED'] = np.where(df['FIN.INT'].notna(), df["FIN.INT"], df[['SALIDA.Q', 'SALIDA.BQ']].min(axis=1))
        mask_midnight_OR = df["FIN.INT FIXED"] < df["INICIO INT. FIXED"]
        df.loc[mask_midnight_OR, "FIN.INT FIXED"] += pd.Timedelta(days=1)
        df["TIEMPO INT."] = ((df["FIN.INT FIXED"] - df["INICIO INT. FIXED"]).dt.total_seconds() / 60)
        df["F.ADM"] = pd.to_datetime(df["F.ADM"], format="%d/%m/%y", errors="coerce", dayfirst=True)
        df["F.ALTA"] = pd.to_datetime(df["F.ALTA"], format="%d/%m/%y", errors="coerce", dayfirst=True)
        df = df.dropna(subset=["F.ADM", "F.ALTA", 'SERVICIO', 'INTERVENCIÓN P.', 'TIEMPO INT.'])
        df["DIAS"] = (df["F.ALTA"] - df["F.ADM"]).dt.days
        df = df[(df["DIAS"] >= 0) & (df["DIAS"] <= 60)]
        df = df.drop_duplicates(subset=['FECHA', 'SERVICIO', 'INTERVENCIÓN P.', 'ENTRADA.Q'])
        grupos = df.groupby(['SERVICIO', 'INTERVENCIÓN P.'])['TIEMPO INT.']
        df['media_intervencion'] = grupos.transform('mean')
        df['std_intervencion'] = grupos.transform('std')
        df['Z_SCORE'] = (df['TIEMPO INT.'] - df['media_intervencion']) / df['std_intervencion']
        df = df[(df['Z_SCORE'] > -3) & (df['Z_SCORE'] < 5)]
        df_servicio = df[df['SERVICIO'] == service].copy()
        if df_servicio.empty: return pd.DataFrame(), {}
        stats = {}
        stats['n'] = len(df_servicio)
        if stats['n'] > 1: stats['spearman'] = df_servicio[['Z_SCORE', 'DIAS']].corr(method='spearman').iloc[0, 1]
        else: stats['spearman'] = np.nan
        return df_servicio, stats

    def get_long_cases_summary(self, year=None):
        if self.df_analysis.empty: return pd.DataFrame()
        df = self._filter_by_year(self.df_analysis, year)
        df = df.dropna(subset=['TIEMPO.Q', 'INTERVENCIÓN P.'])
        summary = df.groupby('INTERVENCIÓN P.').agg(Casos=('TIEMPO.Q', 'count'), Media_Min=('TIEMPO.Q', 'mean')).reset_index()
        summary = summary[summary['Casos'] >= (10 if year else 400)].sort_values(by='Casos', ascending=False)
        summary['Media_Min'] = summary['Media_Min'].round(2)
        summary['id'] = summary['INTERVENCIÓN P.']
        return summary

    def get_long_cases_details(self, intervention_name, year=None):
        if self.df_analysis.empty: return pd.DataFrame(), pd.DataFrame(), 0
        df = self._filter_by_year(self.df_analysis, year)
        df_int = df[df['INTERVENCIÓN P.'] == intervention_name].copy()
        df_int = df_int.dropna(subset=['TIEMPO.Q'])
        if df_int.empty: return pd.DataFrame(), pd.DataFrame(), 0
        umbral_10 = df_int['TIEMPO.Q'].quantile(0.9)
        df_lentos = df_int[df_int['TIEMPO.Q'] > umbral_10].copy()
        cols_mostrar = ['ENTRADA.Q FIXED', 'SALIDA.Q FIXED', 'TIEMPO.Q']
        if 'NHC' in df_lentos.columns: cols_mostrar.insert(0, 'NHC')
        df_top_10 = df_lentos.sort_values(by='TIEMPO.Q', ascending=False).head(10)[cols_mostrar]
        for c in ['ENTRADA.Q FIXED', 'SALIDA.Q FIXED']:
             if c in df_top_10.columns: df_top_10[c] = df_top_10[c].dt.strftime('%d/%m %H:%M')
        return df_int, df_top_10, umbral_10

    def _get_admission_base_data(self, year=None):
        if self.df_raw.empty: return pd.DataFrame()
        df = self._filter_by_year(self.df_raw, year).copy()
        df["F.ADM"] = pd.to_datetime(df["F.ADM"], format="%d/%m/%y", errors="coerce")
        df["F.ALTA"] = pd.to_datetime(df["F.ALTA"], format="%d/%m/%y", errors="coerce")
        df = df.dropna(subset=["F.ADM", "F.ALTA"])
        df["DIAS"] = (df["F.ALTA"] - df["F.ADM"]).dt.days
        df = df[(df["DIAS"] >= 0) & (df["DIAS"] <= 60)]
        subset_dedup = ['FECHA', 'SERVICIO', 'INTERVENCIÓN P.', 'ENTRADA.Q']
        if 'NHC' in df.columns: subset_dedup.append('NHC')
        df = df.drop_duplicates(subset=subset_dedup)
        return df

    def get_admission_service_summary(self, year=None):
        df = self._get_admission_base_data(year)
        if df.empty: return pd.DataFrame()
        resumen = df.groupby("SERVICIO")["DIAS"].agg(
            Media="mean", Mediana="median", Desviacion="std", Max="max", Casos="count"
        ).sort_values("Media", ascending=False).reset_index()
        return resumen.round(1)

    def get_admission_service_details(self, service_name, top_n=15, year=None):
        df = self._get_admission_base_data(year)
        if df.empty: return pd.DataFrame(), pd.DataFrame()
        df_serv = df[df["SERVICIO"] == service_name].copy()
        if df_serv.empty: return pd.DataFrame(), pd.DataFrame()
        resumen_interv = df_serv.groupby("INTERVENCIÓN P.")["DIAS"].agg(
            Media="mean", Mediana="median", Max="max", Casos="count"
        ).sort_values("Casos", ascending=False).head(top_n).reset_index()
        resumen_interv = resumen_interv.round(1)
        top_list = resumen_interv["INTERVENCIÓN P."].unique()
        df_detail = df_serv[df_serv["INTERVENCIÓN P."].isin(top_list)].copy()
        return resumen_interv, df_detail

    def get_utilization_data(self, year=None):
        if self.df_analysis.empty: return pd.DataFrame()
        df = self._filter_by_year(self.df_analysis, year)
        col_quirofano = self._find_column(df, ['QUIRÓFANO', 'QUIROFANO', 'SALA'])
        if not col_quirofano: return pd.DataFrame()
        uso_quir = df.groupby(["FECHA", col_quirofano, "TURNO"], as_index=False)["TIEMPO.Q"].sum()
        uso_quir["disponible_min"] = 420 
        uso_quir["utilizacion_pct"] = (uso_quir["TIEMPO.Q"] / uso_quir["disponible_min"] * 100)
        dias_map = {'Monday': 'Lunes', 'Tuesday': 'Martes', 'Wednesday': 'Miércoles', 'Thursday': 'Jueves', 'Friday': 'Viernes', 'Saturday': 'Sábado', 'Sunday': 'Domingo'}
        uso_quir['DIA_SEMANA'] = uso_quir['FECHA'].dt.day_name().map(dias_map)
        uso_quir = uso_quir.rename(columns={col_quirofano: "QUIRÓFANO"})
        return uso_quir

    def get_utilization_summary(self, year=None):
        uso_quir = self.get_utilization_data(year)
        if uso_quir.empty: return pd.DataFrame()
        resumen = uso_quir.groupby(["QUIRÓFANO", "TURNO"])["utilizacion_pct"].agg(["mean", "std", "count"]).reset_index().rename(columns={"mean": "Media %", "std": "Desviación", "count": "Días analizados"}).sort_values(by="Media %", ascending=False)
        return resumen.round(1)

    def get_utilization_by_day(self, day_name, year=None):
        uso_quir = self.get_utilization_data(year)
        if uso_quir.empty: return pd.DataFrame()
        df_day = uso_quir[uso_quir['DIA_SEMANA'] == day_name].copy()
        if df_day.empty: return pd.DataFrame()
        resumen = df_day.groupby(["QUIRÓFANO", "TURNO"])["utilizacion_pct"].mean().reset_index()
        resumen = resumen.rename(columns={"utilizacion_pct": "Media %"}).sort_values("Media %", ascending=False)
        return resumen.round(1)

    def get_downtime_analysis(self, year=None):
        if self.df_analysis.empty: return pd.DataFrame(), pd.DataFrame(), pd.DataFrame()
        df = self._filter_by_year(self.df_analysis, year)
        col_quirofano = self._find_column(df, ['QUIRÓFANO', 'QUIROFANO', 'SALA'])
        if not col_quirofano: return pd.DataFrame(), pd.DataFrame(), pd.DataFrame()
        
        df = df.sort_values(by=[col_quirofano, 'FECHA', 'ENTRADA.Q FIXED'])
        df['prev_salida'] = df.groupby([col_quirofano, 'FECHA'])['SALIDA.Q FIXED'].shift(1)
        df['TIEMPO_MUERTO'] = (df['ENTRADA.Q FIXED'] - df['prev_salida']).dt.total_seconds() / 60
        df_dt = df[(df['TIEMPO_MUERTO'] > 0) & (df['TIEMPO_MUERTO'] < 180)].copy()
        
        df_room_stats = df_dt.groupby(col_quirofano)['TIEMPO_MUERTO'].mean().reset_index().sort_values(by='TIEMPO_MUERTO', ascending=True)
        df_room_stats.columns = ['QUIRÓFANO', 'MEDIA_TIEMPO_MUERTO']
        
        df_service_stats = df_dt.groupby('SERVICIO')['TIEMPO_MUERTO'].mean().reset_index().sort_values(by='TIEMPO_MUERTO', ascending=True)
        df_service_stats.columns = ['SERVICIO', 'MEDIA_TIEMPO_MUERTO']
        
        uso_serv_quir = df.groupby([col_quirofano, "SERVICIO"]).size().reset_index(name="n_intervenciones")
        uso_serv_quir["porcentaje"] = uso_serv_quir.groupby(col_quirofano)["n_intervenciones"].transform(lambda x: 100 * x / x.sum())
        uso_serv_quir = uso_serv_quir.rename(columns={col_quirofano: "QUIRÓFANO"})
        return df_room_stats.round(1), uso_serv_quir.round(1), df_service_stats.round(1)

    def get_shift_delay_base_data(self, shift, year=None):
        if self.df_analysis.empty: return pd.DataFrame()
        df = self._filter_by_year(self.df_analysis, year)
        df = df[df["TURNO"].str.upper() == shift.upper()].copy()
        if df.empty: return pd.DataFrame()
        idx_inicio = df.groupby("FECHA")["INICIO INT. FIXED"].idxmin()
        df_inicio = df.loc[idx_inicio].copy()
        target_hour = 8 if shift.upper() == "MAÑANA" else 15
        target_min = target_hour * 60
        df_inicio["hora_inicio_min"] = df_inicio["INICIO INT. FIXED"].dt.hour * 60 + df_inicio["INICIO INT. FIXED"].dt.minute
        df_inicio["retraso_min"] = df_inicio["hora_inicio_min"] - target_min
        df_inicio["AÑO"] = df_inicio["FECHA"].dt.year
        df_inicio["MES"] = df_inicio["FECHA"].dt.month
        mes_map = {1:'Enero', 2:'Febrero', 3:'Marzo', 4:'Abril', 5:'Mayo', 6:'Junio', 7:'Julio', 8:'Agosto', 9:'Septiembre', 10:'Octubre', 11:'Noviembre', 12:'Diciembre'}
        df_inicio["MES_NOMBRE"] = df_inicio["MES"].map(mes_map)
        return df_inicio

    def get_shift_delay_annual_stats(self, df_base):
        if df_base.empty: return pd.DataFrame()
        resumen = df_base.groupby("AÑO").agg(retraso_medio=("retraso_min", "mean"), hora_media_min=("hora_inicio_min", "mean")).reset_index().sort_values("AÑO")
        resumen["hora_media_str"] = resumen["hora_media_min"].apply(lambda x: f"{int(x//60):02d}:{int(x%60):02d}")
        return resumen.round(1)

    def get_shift_delay_monthly_stats(self, df_base, year_filter=None):
        if df_base.empty: return pd.DataFrame()
        df = df_base
        if year_filter:
            df = df_base[df_base['AÑO'] == int(year_filter)]
        resumen = df.groupby(["MES", "MES_NOMBRE"]).agg(retraso_medio=("retraso_min", "mean")).reset_index().sort_values("MES")
        return resumen.round(1)

    def get_shift_delay_top_days(self, df_base):
        if df_base.empty: return pd.DataFrame()
        top = df_base.nlargest(10, "retraso_min")[['FECHA', 'SERVICIO', 'retraso_min']].copy()
        top["FECHA_STR"] = top["FECHA"].dt.strftime('%d/%m/%Y')
        return top.rename(columns={"retraso_min": "RETRASO"})

    def get_shift_delay_services_stats(self, df_base):
        if df_base.empty: return pd.DataFrame()
        resumen = df_base.groupby("SERVICIO")["retraso_min"].agg(['mean', 'count']).reset_index()
        resumen = resumen[resumen['count'] > 5] 
        resumen = resumen.sort_values(by="mean", ascending=False).rename(columns={"mean": "retraso_medio"})
        return resumen.round(1)

    def get_case_order_analysis(self, service=None, year=None):
        if self.df_analysis.empty: return pd.DataFrame(), pd.DataFrame()
        df = self._filter_by_year(self.df_analysis, year)
        df = df.dropna(subset=['TIEMPO PREP', 'QUIRÓFANO', 'FECHA', 'ENTRADA.Q FIXED'])
        if service: df = df[df['SERVICIO'] == service]
        if df.empty: return pd.DataFrame(), pd.DataFrame()
        col_q = self._find_column(df, ['QUIRÓFANO', 'QUIROFANO', 'SALA'])
        if not col_q: return pd.DataFrame(), pd.DataFrame()
        df = df.sort_values(by=[col_q, 'FECHA', 'ENTRADA.Q FIXED'])
        df['ORDEN_CASO'] = df.groupby([col_q, 'FECHA']).cumcount() + 1
        df_filtered = df[df['ORDEN_CASO'] <= 8].copy()
        stats = df_filtered.groupby('ORDEN_CASO')['TIEMPO PREP'].agg(Media='mean', Mediana='median', Count='count').reset_index()
        return df_filtered, stats.round(1)

    def get_cases_per_session_analysis(self, service=None, year=None):
        if self.df_analysis.empty: return pd.DataFrame()
        df = self._filter_by_year(self.df_analysis, year)
        if service:
            df = df[df['SERVICIO'] == service]
        if df.empty: return pd.DataFrame()
        col_q = self._find_column(df, ['QUIRÓFANO', 'QUIROFANO', 'SALA'])
        if not col_q: return pd.DataFrame()
        cases_per_session = df.groupby(['FECHA', col_q, 'TURNO', 'SERVICIO']).size().reset_index(name='NUM_CASOS')
        stats = cases_per_session.groupby([col_q, 'TURNO', 'SERVICIO'])['NUM_CASOS'].agg(['mean', 'count', 'std']).reset_index()
        stats = stats.rename(columns={col_q: 'QUIRÓFANO', 'mean': 'MEDIA_CASOS', 'count': 'SESIONES_TOTALES', 'std': 'DESV_STD'})
        return stats.round(1)

    def get_heatmap_load_data(self, quirofano=None, year=None):
        if self.df_analysis.empty: return pd.DataFrame()
        df = self._filter_by_year(self.df_analysis, year)
        df['SEMANA'] = df['FECHA'].dt.isocalendar().week
        df['DIA_NUM'] = df['FECHA'].dt.dayofweek 
        df = df[df['DIA_NUM'] < 5]
        if df.empty: return pd.DataFrame()
        dias_map = {0: 'Lunes', 1: 'Martes', 2: 'Miércoles', 3: 'Jueves', 4: 'Viernes'}
        df['DIA_NOMBRE'] = df['DIA_NUM'].map(dias_map)
        if quirofano:
            col_q = self._find_column(df, ['QUIRÓFANO', 'QUIROFANO', 'SALA'])
            if col_q: df = df[df[col_q] == quirofano]
        heatmap_data = df.groupby(['SEMANA', 'DIA_NUM', 'DIA_NOMBRE'])['TIEMPO.Q'].sum().reset_index()
        return heatmap_data

    def get_entity_surgeon_comparison(self, target_type='ENTIDAD', year=None):
        if self.df_analysis.empty: return pd.DataFrame()
        df = self._filter_by_year(self.df_analysis, year)
        if target_type == 'ENTIDAD':
            if 'DESCRIPCIÓN' in df.columns and df['DESCRIPCIÓN'].nunique() > 1:
                col_group = 'DESCRIPCIÓN'
            else:
                col_group = self._find_column(df, ['ENTIDAD', 'ASEGURADORA'])
        else:
            col_group = self._find_column(df, ['CIRUJANO', 'NOMBRE CIRUJANO', 'CIRUJANO PPAL'])
        if not col_group or col_group not in df.columns: return pd.DataFrame()
        
        col_q = self._find_column(df, ['QUIRÓFANO', 'QUIROFANO'])
        if not col_q: return pd.DataFrame()
        
        idx_first = df.groupby(['FECHA', col_q])['INICIO INT. FIXED'].idxmin()
        df_starts = df.loc[idx_first].copy()
        target_h = np.where(df_starts['TURNO'] == 'MAÑANA', 8, 15)
        start_h = df_starts['INICIO INT. FIXED'].dt.hour + df_starts['INICIO INT. FIXED'].dt.minute/60
        df_starts['RETRASO'] = (start_h - target_h) * 60
        
        delay_stats = df_starts.groupby(col_group)['RETRASO'].agg(['mean', 'count']).reset_index()
        delay_stats.columns = [col_group, 'Retraso_Medio_Inicio', 'N_Inicios']

        duration_stats = df.groupby(col_group)['TIEMPO.Q'].agg(['mean', 'count', 'std']).reset_index()
        duration_stats.columns = [col_group, 'Duracion_Media', 'N_Total_Casos', 'Desv_Duracion']

        result = pd.merge(duration_stats, delay_stats, on=col_group, how='left')
        min_casos = 5 if year else 10
        result = result[result['N_Total_Casos'] >= min_casos].sort_values(by='N_Total_Casos', ascending=False)
        return result.round(1)
    
    # --- MÉTODO: ANÁLISIS ECONÓMICO ---
    def get_economic_analysis(self, year=None, service=None, entity=None):
        if self.df_analysis.empty: return {}, pd.DataFrame(), pd.DataFrame()
        
        df = self._filter_by_year(self.df_analysis, year)
        
        if service:
            df = df[df['SERVICIO'] == service]
        
        if entity:
            if 'DESCRIPCIÓN' in df.columns and df['DESCRIPCIÓN'].nunique() > 1:
                df = df[df['DESCRIPCIÓN'] == entity]
            else:
                col_ent = self._find_column(df, ['ENTIDAD', 'ASEGURADORA'])
                if col_ent: df = df[df[col_ent] == entity]

        if df.empty: return {}, pd.DataFrame(), pd.DataFrame()

        cols_econ = ['Importe total facturación', 'Importe sin estancias']
        if not all(col in df.columns for col in cols_econ):
            return {}, pd.DataFrame(), pd.DataFrame()

        col_group_ent = 'DESCRIPCIÓN' if 'DESCRIPCIÓN' in df.columns else self._find_column(df, ['ENTIDAD', 'ASEGURADORA'])
        
        if col_group_ent:
            df_entity = df.groupby(col_group_ent)[cols_econ].mean().reset_index()
            df_entity = df_entity.sort_values(by='Importe total facturación', ascending=False).head(20)
        else:
            df_entity = pd.DataFrame()

        df['INGRESO_ESTANCIA'] = df['Importe total facturación'] - df['Importe sin estancias']
        
        agg_funcs = {
            'Importe total facturación': 'mean', 
            'Importe sin estancias': 'mean',
            'INGRESO_ESTANCIA': 'mean',
            'TIEMPO.Q': 'mean',
            'ENTRADA.Q FIXED': 'count'
        }
        
        df_intervention = df.groupby('INTERVENCIÓN P.').agg(agg_funcs).reset_index()
        df_intervention.rename(columns={'ENTRADA.Q FIXED': 'NUM_CASOS'}, inplace=True)
        
        min_cases = 5 if year else 10
        df_intervention = df_intervention[df_intervention['NUM_CASOS'] >= min_cases]
        
        df_intervention['INGRESO_POR_MINUTO'] = np.where(
            df_intervention['TIEMPO.Q'] > 0, 
            df_intervention['Importe sin estancias'] / df_intervention['TIEMPO.Q'], 
            0
        )
        
        df_intervention_rev = df_intervention.sort_values(by='Importe total facturación', ascending=False).head(20)
        
        return df_entity.round(2), df_intervention_rev.round(2), df_intervention.round(2)