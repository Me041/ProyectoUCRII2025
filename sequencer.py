# sequencer.py
import pandas as pd
from tkinter import messagebox

def process_data_and_sequence_logic(app_instance):
    """Procesa, fusiona, calcula prioridad y asigna órdenes a máquinas específicas."""
    
    # MODIFICACIÓN 1: Ahora esperamos 3 archivos (Órdenes, Nacional, Exportación)
    if len(app_instance.loaded_files) != 3:
        raise ValueError("Debe cargar los 3 archivos Excel necesarios para el cálculo.")

    df_orders = app_instance.loaded_files['df_orders'].copy()
    df_nac = app_instance.loaded_files['df_nac'].copy()
    df_exp = app_instance.loaded_files['df_exp'].copy()
    
    # 1. Recolección y Validación de Máquinas Activas y Velocidades
    all_active_machines = {}
    active_groups = []
    for group, data in app_instance.machine_groups.items():
        count = data["count_var"].get()
        if count > 0:
            active_groups.append(group)
        
        for i in range(1, count + 1):
            machine_name = f"{group} M{i}"
            try:
                speed = data["speed_vars"][machine_name].get()
                if speed <= 0:
                    raise ValueError(f"La velocidad para {machine_name} debe ser positiva.")
                all_active_machines[machine_name] = speed
            except Exception:
                # Captura TclError y KeyError
                raise ValueError(f"Revise la velocidad ingresada para {machine_name}. Asegúrese de que es un número positivo.")


    if not all_active_machines:
        raise ValueError("Debe seleccionar y configurar al menos una máquina activa (con velocidad positiva).")
        
    # --- 2. PREPARACIÓN DE LA BASE DE ÓRDENES Y CÁLCULO DE TIEMPO BASE (P_i) ---
    required_cols_orders = ['empacadora', 'cantidadEmpacar', 'numeroOrden', 'codigoArticulo']
    missing = [col for col in required_cols_orders if col not in df_orders.columns]
    if missing:
         raise ValueError(f"El archivo BASE_ORDERS debe tener la columna clave 'codigoArticulo' para fusionar. Columnas faltantes (o mal nombradas): {', '.join(missing)}. Las columnas disponibles son: {', '.join(df_orders.columns)}")

    df_orders['codigoArticulo'] = df_orders['codigoArticulo'].astype(str)
        
    df_orders_filtered = df_orders[df_orders['empacadora'].isin(active_groups)].copy()
    if df_orders_filtered.empty:
        raise ValueError("No hay órdenes válidas para las máquinas seleccionadas en el archivo base.")
    
    def get_group_min_speed(group):
        group_speeds = [speed for name, speed in all_active_machines.items() if name.startswith(group)]
        # Usar 1.0 como velocidad si no hay máquinas activas para evitar ZeroDivisionError, aunque ya se valida arriba
        return min(group_speeds) if group_speeds else 1.0 
    
    df_orders_filtered['cantidadEmpacar'] = pd.to_numeric(df_orders_filtered['cantidadEmpacar'], errors='coerce')
    df_orders_filtered.dropna(subset=['cantidadEmpacar'], inplace=True)
    
    def calculate_time_base(row):
        group = row['empacadora']
        quantity = row['cantidadEmpacar']
        min_speed = get_group_min_speed(group)
        return quantity / min_speed
    
    df_orders_filtered['tiempo_proceso_min_base'] = df_orders_filtered.apply(calculate_time_base, axis=1)
    df_orders_filtered['priority_rank'] = 3 
    df_orders_filtered['priority_detail'] = "Baja (Stock >= 4 semanas)"
    
    df_merged = df_orders_filtered.copy()
    
    # --- 3. CÁLCULO DE PRIORITY RANK (R) ---
    
    # A. PRIORIDAD NACIONAL (RANK 2)
    col_nac_desc = 'Descripcion del producto'
    col_nac_stock = 'Semanas de inventario sumando lo programado'
    required_cols_nac = [col_nac_desc, col_nac_stock]
    
    missing = [col for col in required_cols_nac if col not in df_nac.columns]
    if missing:
        raise ValueError(f"El archivo PT_NACIONAL debe tener las columnas clave. Faltantes: {', '.join(missing)}. Encabezados disponibles en PT_NACIONAL: {', '.join(df_nac.columns)}")
        
    df_nac.rename(columns={col_nac_desc: 'codigoArticulo', col_nac_stock: 'Semanas_Stock'}, inplace=True)
    df_nac['codigoArticulo'] = df_nac['codigoArticulo'].astype(str)
    df_nac_stock = df_nac.drop_duplicates(subset=['codigoArticulo'], keep='first')
    df_nac_stock['Semanas_Stock'] = pd.to_numeric(df_nac_stock['Semanas_Stock'], errors='coerce')
    df_merged = pd.merge(df_merged, df_nac_stock[['codigoArticulo', 'Semanas_Stock']], on='codigoArticulo', how='left', suffixes=('_base', '_nac'))
    condition_nac = (df_merged['Semanas_Stock'] < 4) & (df_merged['Semanas_Stock'].notna())
    df_merged.loc[condition_nac, 'priority_rank'] = 2
    df_merged.loc[condition_nac, 'priority_detail'] = "Media (Stock < 4 semanas)"
    
    # B. PRIORIDAD EXPORTACIÓN (RANK 1) - Urgencia
    col_exp_art = 'Articulo'
    col_exp_fin = 'Finalizacion' 
    required_cols_exp = [col_exp_art, col_exp_fin]

    missing = [col for col in required_cols_exp if col not in df_exp.columns]
    if missing:
         raise ValueError(f"El archivo PT_EXPORT debe tener las columnas clave. Faltantes: {', '.join(missing)}. Encabezados disponibles en PT_EXPORT: {', '.join(df_exp.columns)}")

    df_exp.rename(columns={col_exp_art: 'codigoArticulo_exp', col_exp_fin: 'Fecha_Finalizacion_Exp'}, inplace=True)
    df_exp['codigoArticulo_exp'] = df_exp['codigoArticulo_exp'].astype(str)
    
    try:
        df_exp['Fecha_Finalizacion_Exp'] = pd.to_datetime(df_exp['Fecha_Finalizacion_Exp'])
    except Exception:
        raise ValueError("La columna 'Finalización' en PT_EXPORT debe ser un formato de fecha válido (YYYY-MM-DD).")

    try:
        today = pd.to_datetime(app_instance.today_var.get())
    except ValueError:
         raise ValueError("La 'Fecha Actual' ingresada en la GUI no tiene un formato válido (YYYY-MM-DD).")
         
    df_exp['Days_To_Dispatch'] = (df_exp['Fecha_Finalizacion_Exp'] - today).dt.days
    df_exp_urgency = df_exp.sort_values(by='Days_To_Dispatch', ascending=True).drop_duplicates(subset=['codigoArticulo_exp'], keep='first')
    
    df_merged = pd.merge(df_merged, df_exp_urgency[['codigoArticulo_exp', 'Days_To_Dispatch']], left_on='codigoArticulo', right_on='codigoArticulo_exp', how='left')
    df_merged.drop(columns=['codigoArticulo_exp'], inplace=True) 
    condition_exp = df_merged['Days_To_Dispatch'].notna()
    df_merged.loc[condition_exp, 'priority_rank'] = 1 
    df_merged.loc[condition_exp, 'priority_detail'] = "Alta (Despacho Exportación)"
    
    # 4. ORDENAMIENTO (Tiered SPT - Shortest Processing Time)
    df_final_sequence = df_merged.sort_values(
        by=['empacadora', 'priority_rank', 'tiempo_proceso_min_base'], 
        ascending=[True, True, True]
    )
    
    # --- 5. ASIGNACIÓN DINÁMICA DE ÓRDENES A MÁQUINAS ESPECÍFICAS (DESPACHO) ---
    
    machine_load = {name: 0.0 for name in all_active_machines.keys()}
    final_assigned_orders = []
    
    for index, row in df_final_sequence.iterrows():
        group = row['empacadora']
        quantity = row['cantidadEmpacar']
        
        # Filtrar solo máquinas que pertenecen al grupo (Ofertas o Cartomac)
        group_machines_loads = {
            name: load
            for name, load in machine_load.items()
            if name.startswith(group)
        }
        
        # Encontrar la máquina con la menor carga acumulada (más disponible)
        earliest_machine_name = min(group_machines_loads, key=group_machines_loads.get)
        specific_speed = all_active_machines[earliest_machine_name]
        process_time_real = quantity / specific_speed
        
        # Asignar la carga a la máquina
        machine_load[earliest_machine_name] += process_time_real
        
        new_row = row.copy()
        new_row['Maquina_Especifica'] = earliest_machine_name
        new_row['Velocidad_Usada'] = specific_speed
        new_row['Tiempo_Proceso_Real'] = process_time_real
        new_row['Tiempo_Acumulado_Fin'] = machine_load[earliest_machine_name]
        final_assigned_orders.append(new_row)

    df_final = pd.DataFrame(final_assigned_orders)
    
    # Ordenar el resultado final por máquina y tiempo de finalización
    df_final_sequence = df_final.sort_values(
        by=['Maquina_Especifica', 'Tiempo_Acumulado_Fin'], 
        ascending=[True, True]
    )
    
    # Retornar solo las columnas relevantes para el reporte
    return df_final_sequence[['Maquina_Especifica', 'numeroOrden', 'Tiempo_Proceso_Real', 'Tiempo_Acumulado_Fin', 'priority_rank', 'priority_detail', 'Velocidad_Usada', 'Days_To_Dispatch', 'Semanas_Stock']]