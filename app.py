# app.py
import tkinter as tk
from tkinter import ttk, messagebox, filedialog
import pandas as pd 
from datetime import date
import re 
from typing import Dict, List, Tuple

# Importar los módulos de la aplicación
from gui_config import setup_styles, create_layout
from data_handler import load_excel_data_logic
from sequencer import process_data_and_sequence_logic

class HybridPrioritySequencingApp:
    def __init__(self, master):
        self.master = master
        master.title("🍝 Optimizador de Secuenciamiento Híbrido - Pastas Roma")
        master.geometry("1400x800") 
        master.resizable(True, True)

        self.loaded_files = {} 
        self.df_final_results = None 
        
        # 1. Definición de grupos de máquinas y máximos
        self.machine_groups = {
            "Ofertas": {"max": 3, "count_var": tk.IntVar(value=1), "speed_vars": {}},
            "Cartomac": {"max": 2, "count_var": tk.IntVar(value=1), "speed_vars": {}}
        }
        
        # 2. Definición de metadatos de archivos (3 necesarios)
        self.file_metadata = {
            "BASE_ORDERS": {"label": "Órdenes de Empaque (Base)", "df_key": "df_orders"},
            "PT_NACIONAL": {"label": "Producto Terminado Nacional", "df_key": "df_nac"},
            "PT_EXPORT": {"label": "Producto Terminado Exportación", "df_key": "df_exp"} # Se eliminó MATERIALES
        }
        
        # 3. Configuración inicial de la GUI
        setup_styles()
        self.status_labels = {} # Se inicializa antes de crear el layout
        
        # Variables para parámetros
        self.today_var = tk.StringVar(value=date.today().strftime("%Y-%m-%d"))

        create_layout(self)
        self.update_speed_entries() # Llamada inicial para poblar las entradas de velocidad

    def update_speed_entries(self):
        """
        Limpia y recrea dinámicamente las entradas de velocidad según 
        la cantidad de máquinas seleccionadas. (Se mantiene en la clase principal por la dependencia de tk.IntVar)
        """
        for widget in self.dynamic_speed_frame.winfo_children():
            widget.destroy()
            
        row_idx = 0
        for group, data in self.machine_groups.items():
            try:
                count = data["count_var"].get()
            except:
                count = 0
            
            current_vars = data["speed_vars"]
            new_vars = {}

            for i in range(1, count + 1):
                machine_name = f"{group} M{i}"
                # Intentar obtener la velocidad guardada, o usar 500 por defecto
                default_speed = current_vars.get(machine_name, tk.DoubleVar(value=500)).get() 
                new_var = tk.DoubleVar(value=default_speed)
                new_vars[machine_name] = new_var
                
                ttk.Label(self.dynamic_speed_frame, text=f"{machine_name}:").grid(row=row_idx, column=0, padx=5, pady=2, sticky='w')
                entry = ttk.Entry(self.dynamic_speed_frame, textvariable=new_var, width=10)
                entry.grid(row=row_idx, column=1, padx=5, pady=2, sticky='w')
                row_idx += 1
            
            data["speed_vars"] = new_vars

        if row_idx == 0:
            ttk.Label(self.dynamic_speed_frame, text="Seleccione máquinas para introducir velocidades.", font=('Segoe UI', 9, 'italic')).grid(row=0, column=0, columnspan=2, padx=5, pady=5)


    def load_excel_data(self, key, df_key):
        """Maneja la carga de archivos, utilizando la lógica del módulo data_handler."""
        load_excel_data_logic(self, key, df_key)


    def process_data_and_sequence(self):
        """Procesa, fusiona, calcula prioridad y asigna órdenes a máquinas específicas."""
        return process_data_and_sequence_logic(self)


    def calculate_sequence(self):
        """Muestra el resultado final en la GUI y guarda el DataFrame."""
        self.result_text.delete(1.0, tk.END)
        self.export_button.config(state=tk.DISABLED)
        self.df_final_results = None

        try:
            df_final = self.process_data_and_sequence()
            self.df_final_results = df_final
            self.export_button.config(state=tk.NORMAL)
            
            # --- Generación del output de texto (Display Logic) ---
            output = "✨ SECUENCIA ÓPTIMA SUGERIDA (Prioridad Híbrida - Tiered SPT y Despacho Dinámico):\n"
            
            for machine in sorted(df_final['Maquina_Especifica'].unique()):
                df_machine = df_final[df_final['Maquina_Especifica'] == machine]
                total_time = df_machine['Tiempo_Acumulado_Fin'].iloc[-1]
                
                output += f"\n======================================================\n"
                output += f"MÁQUINA: **{machine}** (Velocidad: {df_machine['Velocidad_Usada'].iloc[0]:.0f} uds/min)\n"
                output += f"Tiempo Total Asignado: {total_time:.2f} minutos ({total_time/60:.2f} horas)\n"
                output += f"======================================================\n"
                
                sequence_str = ' -> '.join(df_machine['numeroOrden'].astype(str).tolist())
                output += f"SECUENCIA DE INTRODUCCIÓN:\n   {sequence_str}\n\n"
                
                output += "DETALLE DE LA SECUENCIA (Orden - Rank - Tiempo Proceso - Fin):\n"
                
                for index, row in df_machine.iterrows():
                    rank_display = f"RANK {int(row['priority_rank'])}"
                    time_proc = f"{row['Tiempo_Proceso_Real']:.2f} min"
                    time_fin = f"{row['Tiempo_Acumulado_Fin']:.2f} min"
                    detail = row['priority_detail']
                    
                    output += f"   [{rank_display}] {row['numeroOrden']} (P: {time_proc} / Fin: {time_fin}) - {detail}\n"

            self.result_text.insert(tk.END, output)

        except ValueError as e:
            messagebox.showerror("Error de Cálculo o Clave", str(e))
            self.result_text.insert(tk.END, f"⚠️ ERROR DE CÁLCULO O CLAVE: {e}")
        except Exception as e:
            messagebox.showerror("Error General", f"Ocurrió un error inesperado: {e}")
            self.result_text.insert(tk.END, f"❌ ERROR INESPERADO: {e}")

    def export_results_to_excel(self):
        """Exporta el DataFrame de resultados a un archivo Excel seleccionado por el usuario."""
        if self.df_final_results is None:
            messagebox.showwarning("Advertencia", "No hay resultados para exportar. Ejecute el cálculo primero.")
            return

        filepath = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            filetypes=[("Excel files", "*.xlsx")],
            title="Guardar Secuenciamiento en Excel",
            initialfile=f"Secuenciamiento_Roma_{date.today().strftime('%Y%m%d')}.xlsx"
        )

        if not filepath:
            return 

        try:
            self.df_final_results.to_excel(filepath, index=False, sheet_name="Secuencia Optima")
            messagebox.showinfo("Éxito", f"Secuenciamiento exportado con éxito a:\n{filepath}")
        except Exception as e:
            messagebox.showerror("Error de Exportación", f"Error al guardar el archivo: {e}")


# --- Ejecución del Programa ---
if __name__ == '__main__':
    root = tk.Tk()
    app = HybridPrioritySequencingApp(root)
    root.mainloop()