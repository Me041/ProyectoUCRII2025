# gui_config.py
import tkinter as tk
from tkinter import ttk, messagebox, filedialog

def setup_styles():
    """Configuración de estilos (Look and Feel) de la aplicación."""
    style = ttk.Style()
    style.theme_use('default') 
    
    # Estilos generales
    style.configure('TFrame', background='#f7f7f7') 
    style.configure('TLabel', font=('Segoe UI', 10), background='#f7f7f7')
    style.configure('TLabelframe', background='#f7f7f7') 
    style.configure('TLabelframe.Label', font=('Segoe UI', 12, 'bold'), foreground='#333333', background='#f7f7f7') 
    style.configure('TEntry', font=('Segoe UI', 10))
    
    # Estilo para los botones de acción principal (CALCULAR)
    style.configure('Calculo.TButton', 
                    font=('Segoe UI', 11, 'bold'), 
                    background='#007bff', 
                    foreground='white',
                    padding=[15, 8])
    style.map('Calculo.TButton', 
              background=[('active', '#0056b3')]) 

    # Estilo para el botón de exportación (GUARDAR)
    style.configure('Exportar.TButton', 
                    font=('Segoe UI', 11, 'bold'), 
                    background='#28a745', 
                    foreground='white',
                    padding=[15, 8])
    style.map('Exportar.TButton', 
              background=[('active', '#1e7e34')]) 


def create_layout(app):
    """Crea y posiciona todos los widgets de la GUI."""
    master = app.master

    # Marco principal
    main_frame = ttk.Frame(master, padding="15 15 15 15")
    main_frame.pack(fill=tk.BOTH, expand=True)
    
    # --- Título Principal ---
    ttk.Label(main_frame, text="Sistema de Secuenciamiento Híbrido", font=('Segoe UI', 16, 'bold'), background='#f7f7f7', foreground='#333333').pack(pady=(0, 15), anchor='w')

    # --- 1. Sección de Carga de Archivos ---
    file_frame = ttk.LabelFrame(main_frame, text="1. 📂 Carga de Archivos Excel", padding="15")
    file_frame.pack(fill='x', pady=10)
    
    # Iterar sobre los metadatos de archivos (ahora solo 3)
    for i, (key, meta) in enumerate(app.file_metadata.items()):
        ttk.Label(file_frame, text=f"{i+1}. {meta['label']}").grid(row=i, column=0, padx=10, pady=5, sticky='w')
        
        status = ttk.Label(file_frame, text="No cargado", foreground='red', font=('Segoe UI', 10, 'italic'))
        status.grid(row=i, column=2, padx=20, pady=5, sticky='w')
        app.status_labels[meta["df_key"]] = status
        
        ttk.Button(file_frame, text="Cargar Archivo", command=lambda k=key, d=meta["df_key"]: app.load_excel_data(k, d)).grid(row=i, column=1, padx=10, pady=5)

    # --- 2. Sección de Parámetros y Botones ---
    param_frame = ttk.LabelFrame(main_frame, text="2. ⚙️ Configuración de Máquinas y Parámetros", padding="15")
    param_frame.pack(fill='x', pady=10)
    
    config_frame = ttk.Frame(param_frame) 
    config_frame.grid(row=0, column=0, rowspan=3, sticky='nsw', padx=10, pady=5)
    
    # Configuración de Máquinas (Contador)
    machine_count_frame = ttk.LabelFrame(config_frame, text="Máquinas Activas por Grupo", padding="10")
    machine_count_frame.grid(row=0, column=0, padx=5, pady=5, sticky='n')

    for i, (group, data) in enumerate(app.machine_groups.items()):
        ttk.Label(machine_count_frame, text=f"Máquinas {group} (Max {data['max']}):").grid(row=i, column=0, padx=5, pady=2, sticky='w')
        
        spinbox = ttk.Spinbox(
            machine_count_frame, 
            from_=0, 
            to=data['max'], 
            textvariable=data['count_var'], 
            width=3, 
            command=app.update_speed_entries
        )
        spinbox.grid(row=i, column=1, padx=5, pady=2, sticky='w')
        data['count_var'].trace_add("write", lambda *args: app.update_speed_entries())

    # Frame para las velocidades individuales (Se actualiza dinámicamente)
    app.dynamic_speed_frame = ttk.LabelFrame(config_frame, text="Velocidades Individuales (uds/min)", padding="10")
    app.dynamic_speed_frame.grid(row=0, column=1, padx=10, pady=5, sticky='n')
    
    # Parámetros de Stock/Urgencia
    params_other_frame = ttk.LabelFrame(config_frame, text="Otros Parámetros", padding="10")
    params_other_frame.grid(row=1, column=0, columnspan=2, padx=5, pady=10, sticky='w')
    
    ttk.Label(params_other_frame, text="Umbral de Stock Nacional (Semanas):").grid(row=0, column=0, padx=5, pady=5, sticky='w')
    ttk.Label(params_other_frame, text="4", font=('Segoe UI', 10, 'bold')).grid(row=0, column=1, padx=5, pady=5, sticky='w')
    
    ttk.Label(params_other_frame, text="Fecha Actual para Urgencia (YYYY-MM-DD):").grid(row=1, column=0, padx=5, pady=5, sticky='w')
    ttk.Entry(params_other_frame, textvariable=app.today_var, width=15).grid(row=1, column=1, padx=5, pady=5, sticky='w')
    
    # Botones de Acción
    button_frame = ttk.Frame(param_frame)
    button_frame.grid(row=0, column=1, padx=20, pady=10, sticky='ne')
    
    # BOTÓN CALCULAR
    ttk.Button(button_frame, text="CALCULAR SECUENCIA ÓPTIMA", style='Calculo.TButton', command=app.calculate_sequence).pack(pady=10, fill='x')

    # BOTÓN EXPORTAR 
    app.export_button = ttk.Button(button_frame, text="💾 Exportar a Excel", style='Exportar.TButton', command=app.export_results_to_excel, state=tk.DISABLED)
    app.export_button.pack(pady=10, fill='x')


    # --- 3. Sección de Resultado ---
    result_frame = ttk.LabelFrame(main_frame, text="3. ✔️ Resultado Detallado del Secuenciamiento", padding="15")
    result_frame.pack(fill='both', expand=True, pady=10)
    
    app.result_text = tk.Text(result_frame, wrap=tk.WORD, height=15, font=('Courier New', 10), bd=1, relief=tk.SUNKEN)
    app.result_text.pack(fill='both', expand=True, padx=5, pady=5)
    app.result_text.insert(tk.END, "Cargue los 3 archivos, configure las máquinas y presione 'CALCULAR' para ver el secuenciamiento detallado.")