# data_handler.py
import pandas as pd
from tkinter import filedialog, messagebox

def load_excel_data_logic(app_instance, key, df_key):
    """Lógica modular para la carga, depuración y normalización de archivos."""
    filepath = filedialog.askopenfilename(defaultextension=".xlsx", filetypes=[("Excel files", "*.xlsx *.xls"), ("CSV files", "*.csv")])
    if not filepath: return
    
    try:
        is_csv = filepath.endswith('.csv')
        
        def read_file_with_encoding(path, header_row, is_csv_flag):
            if is_csv_flag:
                try:
                    return pd.read_csv(path, header=header_row, encoding='utf-8')
                except UnicodeDecodeError:
                    return pd.read_csv(path, header=header_row, encoding='latin-1')
            else:
                return pd.read_excel(path, header=header_row)

        df_raw = read_file_with_encoding(filepath, header_row=None, is_csv_flag=is_csv)
        
        valid_rows = df_raw.dropna(axis=0, how='all').index
        if valid_rows.empty:
            raise ValueError("El archivo está vacío o solo contiene metadatos sin valores.")
            
        first_valid_row = valid_rows[0]
        
        df = read_file_with_encoding(filepath, header_row=first_valid_row, is_csv_flag=is_csv)
        
        df = df.dropna(axis=1, how='all')
        df = df.dropna(axis=0, how='all')
        
        # NORMALIZACIÓN CRÍTICA AGRESIVA DE ENCABEZADOS
        df.columns = df.columns.astype(str).str.strip().str.replace(r'[\n\r]+', ' ', regex=True)
        df.columns = df.columns.str.normalize('NFKD') \
                                .str.replace(r'[^A-Za-z0-9\s]+', '', regex=True) \
                                .str.replace(r'\s+', ' ', regex=True) \
                                .str.strip() 

        app_instance.loaded_files[df_key] = df
        app_instance.status_labels[df_key].config(text=f"Cargado y Limpiado ({len(df)} filas)", foreground='green')
        
    except Exception as e:
        messagebox.showerror("Error de Archivo", f"Error al cargar {key}. Error: {e}")
        app_instance.status_labels[df_key].config(text="⚠️ Error", foreground='red')