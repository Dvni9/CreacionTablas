import os
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import pandas as pd
import openpyxl
from copy import copy
import datetime

class ExcelMergerApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Consolidador de Datos Sociograph - Cruce Exacto")
        self.root.geometry("700x450")
        self.root.minsize(650, 400)
        
        # Aplicar estilo ttk nativo de Windows
        self.style = ttk.Style()
        self.style.theme_use('vista')
        
        # Estilos visuales personalizados
        self.style.configure("TLabel", font=("Helvetica", 10))
        self.style.configure("Header.TLabel", font=("Helvetica", 15, "bold"), foreground="#1e3d59")
        self.style.configure("Sub.TLabel", font=("Helvetica", 9, "italic"), foreground="#555")
        self.style.configure("Status.TLabel", font=("Consolas", 10), foreground="#17b978")
        
        self.main_file_path = None
        self.available_years = ["Todos"]
        
        self.create_widgets()

    def create_widgets(self):
        # Contenedor principal con acolchado
        main_frame = ttk.Frame(self.root, padding="25")
        main_frame.pack(fill=tk.BOTH, expand=True)
        
        # Cabecera de la aplicación
        title_label = ttk.Label(main_frame, text="Consolidador y Cruce de Datos", style="Header.TLabel")
        title_label.pack(anchor=tk.W, pady=(0, 2))
        
        subtitle_label = ttk.Label(
            main_frame, 
            text="Genera el reporte final de la pestaña CRUCES de forma exacta y automatizada.", 
            style="Sub.TLabel"
        )
        subtitle_label.pack(anchor=tk.W, pady=(0, 25))
        
        # 1. Tarjeta de selección de archivo
        file_frame = ttk.LabelFrame(main_frame, text=" 1. Seleccionar archivo Excel principal (Excel Total) ", padding="15")
        file_frame.pack(fill=tk.X, pady=(0, 15))
        
        btn_seek = ttk.Button(file_frame, text="Buscar Excel...", command=self.load_main_file, width=18)
        btn_seek.pack(side=tk.LEFT, padx=(0, 15))
        
        self.file_label_var = tk.StringVar(value="Ningún archivo Excel seleccionado")
        file_lbl = ttk.Label(file_frame, textvariable=self.file_label_var, font=("Helvetica", 9, "bold"), foreground="#333", wraplength=420)
        file_lbl.pack(side=tk.LEFT, fill=tk.X, expand=True)
        
        # 2. Tarjeta de selección de filtros
        filter_frame = ttk.LabelFrame(main_frame, text=" 2. Configurar Filtros ", padding="15")
        filter_frame.pack(fill=tk.X, pady=(0, 25))
        
        ttk.Label(filter_frame, text="Seleccionar Año:").pack(side=tk.LEFT, padx=(0, 10))
        self.year_combo = ttk.Combobox(filter_frame, state="disabled", width=15)
        self.year_combo.pack(side=tk.LEFT)
        
        # 3. Consola de estado inferior y botón de acción
        bottom_frame = ttk.Frame(main_frame)
        bottom_frame.pack(fill=tk.X, side=tk.BOTTOM, pady=(10, 0))
        
        self.status_var = tk.StringVar(value="Esperando archivo...")
        status_label = ttk.Label(bottom_frame, textvariable=self.status_var, style="Status.TLabel")
        status_label.pack(side=tk.LEFT, fill=tk.X, expand=True)
        
        self.process_btn = ttk.Button(
            bottom_frame, 
            text="Generar Reporte Cruces", 
            command=self.process_data,
            state="disabled",
            width=25
        )
        self.process_btn.pack(side=tk.RIGHT)

    def load_main_file(self):
        file_path = filedialog.askopenfilename(
            title="Seleccionar Excel Total",
            filetypes=[("Archivos Excel", "*.xlsx *.xls *.xlsm")]
        )
        if not file_path:
            return
            
        self.status_var.set("Analizando estructura de pestañas...")
        self.root.update_idletasks()
        
        try:
            # Comprobar hojas del Excel
            xl = pd.ExcelFile(file_path)
            sheets = [s.lower().strip() for s in xl.sheet_names]
            
            required = ["oportinidades", "conteo comercial", "conteo comunicacion", "reuniones", "cruces"]
            missing = []
            
            def clean_sheet_name(s):
                return s.replace("á", "a").replace("é", "e").replace("í", "i").replace("ó", "o").replace("ú", "u")
                
            clean_sheets = [clean_sheet_name(s) for s in sheets]
            
            for req in required:
                if req not in clean_sheets:
                    missing.append(req)
            
            if missing:
                messagebox.showerror(
                    "Estructura del Excel No Compatible", 
                    f"El Excel no contiene las hojas necesarias.\nFaltan: {', '.join(missing)}\n\n"
                    f"Pestañas actuales: {xl.sheet_names}"
                )
                self.status_var.set("Error de estructura.")
                return
                
            self.main_file_path = file_path
            file_name = os.path.basename(file_path)
            self.file_label_var.set(file_name)
            
            # Cargar años dinámicamente
            self.load_years(xl)
            
            self.year_combo.config(state="readonly", values=self.available_years)
            self.year_combo.current(0) # "Todos" por defecto
            
            self.process_btn.config(state="normal")
            self.status_var.set("Archivo Excel cargado con éxito.")
            
        except Exception as e:
            messagebox.showerror("Error", f"Fallo al abrir el archivo:\n{str(e)}")
            self.status_var.set("Fallo de carga.")

    def find_and_set_header(self, df, target_keywords):
        for col in df.columns:
            col_str = str(col).lower().replace("ó", "o").replace("á", "a").strip()
            if any(kw.lower() in col_str for kw in target_keywords):
                return df
                
        for r_idx in range(len(df)):
            row_vals = [str(val).lower().replace("ó", "o").replace("á", "a").strip() for val in df.iloc[r_idx] if pd.notna(val)]
            if any(any(kw.lower() in val for kw in target_keywords) for val in row_vals):
                headers = list(df.iloc[r_idx])
                headers = [f"Col_{i}" if pd.isna(h) else h for i, h in enumerate(headers)]
                df.columns = headers
                df = df.iloc[r_idx + 1:].copy()
                return df
        return df

    def find_column_by_keywords(self, columns, keywords, exclude_keywords=[]):
        for col in columns:
            col_clean = str(col).lower().replace("ó", "o").replace("á", "a").replace("é", "e").strip()
            if all(kw.lower() in col_clean for kw in keywords) and not any(ex.lower() in col_clean for ex in exclude_keywords):
                return col
        for col in columns:
            col_clean = str(col).lower()
            if any(kw.lower() in col_clean for kw in keywords):
                return col
        return columns[0] if columns else None

    def load_years(self, xl):
        years = set()
        
        try:
            # 1. Leer columna de Oportunidades
            sheet_op = [s for s in xl.sheet_names if "oportinidades" in s.lower()][0]
            df_op = pd.read_excel(self.main_file_path, sheet_name=sheet_op)
            date_col = self.find_column_by_keywords(df_op.columns, ["fecha", "creacion"])
            dates_op = pd.to_datetime(df_op[date_col], errors='coerce')
            years.update(dates_op.dt.year.dropna().unique())
        except Exception:
            pass
            
        try:
            # 2. Leer columna de Reuniones
            sheet_re = [s for s in xl.sheet_names if "reuniones" in s.lower()][0]
            df_re = pd.read_excel(self.main_file_path, sheet_name=sheet_re)
            df_re = self.find_and_set_header(df_re, ["ORIGEN DETALLE", "FECHA REUNION"])
            date_col = self.find_column_by_keywords(df_re.columns, ["fecha", "reunion"])
            dates_re = pd.to_datetime(df_re[date_col], errors='coerce')
            years.update(dates_re.dt.year.dropna().unique())
        except Exception:
            pass
            
        years_sorted = sorted([int(y) for y in years], reverse=True)
        self.available_years = ["Todos"] + [str(y) for y in years_sorted]

    def clean_numeric_value(self, val):
        val = str(val).strip().replace("€", "").replace("$", "").replace(" ", "").replace("-", "0")
        if not val or val == "nan" or val == "":
            return 0.0
        
        has_comma = "," in val
        has_dot = "." in val
        
        if has_comma and has_dot:
            val = val.replace(".", "").replace(",", ".")
        elif has_comma:
            val = val.replace(",", ".")
            
        try:
            return float(val)
        except ValueError:
            return 0.0

    def get_correos_sum_for_year(self, df, year_filter):
        monthly_cols = []
        for col in df.columns:
            if isinstance(col, pd.Timestamp) or isinstance(col, datetime.date):
                monthly_cols.append(col)
            else:
                try:
                    parsed = pd.to_datetime(col, errors='raise')
                    monthly_cols.append(col)
                except Exception:
                    pass
                    
        if year_filter and year_filter != "Todos":
            cols_to_sum = []
            for col in monthly_cols:
                try:
                    col_dt = pd.to_datetime(col)
                    if col_dt.year == int(year_filter):
                        cols_to_sum.append(col)
                except Exception:
                    pass
        else:
            cols_to_sum = monthly_cols
            
        if cols_to_sum:
            return df[cols_to_sum].apply(pd.to_numeric, errors='coerce').fillna(0).sum(axis=1)
        else:
            fallback_col = "CONTEO" if "CONTEO" in df.columns else df.columns[-1]
            return df[fallback_col].apply(self.clean_numeric_value)

    def copy_cell_styles(self, src_cell, dst_cell):
        if src_cell.has_style:
            dst_cell.font = copy(src_cell.font)
            dst_cell.border = copy(src_cell.border)
            dst_cell.fill = copy(src_cell.fill)
            dst_cell.number_format = copy(src_cell.number_format)
            dst_cell.protection = copy(src_cell.protection)
            dst_cell.alignment = copy(src_cell.alignment)

    def process_data(self):
        if not self.main_file_path:
            return
            
        save_path = filedialog.asksaveasfilename(
            title="Guardar Excel consolidado como...",
            defaultextension=".xlsx",
            filetypes=[("Excel", "*.xlsx")]
        )
        if not save_path:
            return
            
        self.status_var.set("Procesando información y aplicando estilos...")
        self.root.update_idletasks()
        
        year_filter = self.year_combo.get()
        
        try:
            # 1. Cargar el libro original como plantilla
            wb = openpyxl.load_workbook(self.main_file_path)
            
            sheet_op = [s for s in wb.sheetnames if "oportinidades" in s.lower()][0]
            sheet_comm = [s for s in wb.sheetnames if "conteo comercial" in s.lower()][0]
            sheet_comms = [s for s in wb.sheetnames if "conteo comunicacion" in s.lower().replace("ó", "o")][0]
            sheet_re = [s for s in wb.sheetnames if "reuniones" in s.lower()][0]
            sheet_cruces = [s for s in wb.sheetnames if "cruces" in s.lower()][0]
            
            ws_cruces = wb[sheet_cruces]

            # 2. Guardar los estilos de la fila de datos
            # Ahora la tabla es solo C5:I5
            style_row_main = [ws_cruces.cell(row=5, column=c) for c in range(3, 10)]

            # 3. Limpiar celdas anteriores de la tabla (C5:I150)
            for r in range(5, 150):
                for c in range(3, 10):
                    ws_cruces.cell(row=r, column=c).value = None

            # --- 4. CÁLCULOS PANDAS ---
            
            # Correos Comercial
            df_comm = pd.read_excel(self.main_file_path, sheet_name=sheet_comm)
            df_comm = self.find_and_set_header(df_comm, ["ORIGEN DETALLE"])
            key_col_comm = self.find_column_by_keywords(df_comm.columns, ["origen", "detalle"])
            
            df_comm = df_comm.dropna(subset=[key_col_comm])
            df_comm["CORREOS"] = self.get_correos_sum_for_year(df_comm, year_filter)
            df_comm["DEPARTAMENTO"] = "Comercial"
            df_comm["ORIGEN"] = df_comm[key_col_comm].apply(
                lambda d: "Mantenimiento" if "mantenimiento" in str(d).lower() 
                else ("Comisionista" if "comisionista" in str(d).lower() else "Campaña")
            )
            if year_filter != "Todos":
                df_comm = df_comm[df_comm[key_col_comm].astype(str).str.contains(str(year_filter))]
            df_comm_grouped = df_comm.groupby(["DEPARTAMENTO", "ORIGEN", key_col_comm])["CORREOS"].sum().reset_index().rename(columns={key_col_comm: "ORIGEN DETALLE"})

            # Correos Comunicación
            df_comms = pd.read_excel(self.main_file_path, sheet_name=sheet_comms)
            df_comms = self.find_and_set_header(df_comms, ["MES", "TIPO"])
            key_col_comms = self.find_column_by_keywords(df_comms.columns, ["mes"])
            
            df_comms = df_comms.dropna(subset=[key_col_comms])
            df_comms["CORREOS"] = self.get_correos_sum_for_year(df_comms, year_filter)
            df_comms["DEPARTAMENTO"] = "Comunicación"
            df_comms["ORIGEN"] = "Comunicación"
            if year_filter != "Todos":
                df_comms = df_comms[df_comms[key_col_comms].astype(str).str.contains(str(year_filter))]
            df_comms_grouped = df_comms.groupby(["DEPARTAMENTO", "ORIGEN", key_col_comms])["CORREOS"].sum().reset_index().rename(columns={key_col_comms: "ORIGEN DETALLE"})

            correos_total = pd.concat([df_comm_grouped, df_comms_grouped], ignore_index=True)

            # Reuniones
            df_reun = pd.read_excel(self.main_file_path, sheet_name=sheet_re)
            df_reun = self.find_and_set_header(df_reun, ["ORIGEN DETALLE", "FECHA REUNION"])
            key_col_re = self.find_column_by_keywords(df_reun.columns, ["origen", "detalle"])
            date_col_re = self.find_column_by_keywords(df_reun.columns, ["fecha", "reunion"])
            
            df_reun = df_reun.dropna(subset=[key_col_re])
            df_reun["FECHA_DT"] = pd.to_datetime(df_reun[date_col_re], errors="coerce")
            if year_filter != "Todos":
                df_reun = df_reun[df_reun["FECHA_DT"].dt.year == int(year_filter)]
            reun_grouped = df_reun.groupby(key_col_re).size().reset_index(name="REUNIONES").rename(columns={key_col_re: "ORIGEN DETALLE"})

            # Oportunidades e Importes
            df_op = pd.read_excel(self.main_file_path, sheet_name=sheet_op)
            
            key_col_op = self.find_column_by_keywords(df_op.columns, ["origen", "detalle"], exclude_keywords=["cuenta"])
            val_col_op = self.find_column_by_keywords(df_op.columns, ["importe"])
            date_col_op = self.find_column_by_keywords(df_op.columns, ["fecha", "creacion"])
            name_col_op = self.find_column_by_keywords(df_op.columns, ["nombre", "oportunidad"])
            dept_col_op = self.find_column_by_keywords(df_op.columns, ["departamento"])
            orig_col_op = self.find_column_by_keywords(df_op.columns, ["origen", "contacto"])
            
            df_op = df_op.dropna(subset=[key_col_op])
            df_op["FECHA_DT"] = pd.to_datetime(df_op[date_col_op], errors="coerce")
            if year_filter != "Todos":
                df_op = df_op[df_op["FECHA_DT"].dt.year == int(year_filter)]
            df_op["_clean_importe"] = df_op[val_col_op].apply(self.clean_numeric_value)
            
            op_grouped = df_op.groupby(key_col_op).agg(
                OPORTUNIDADES_ACEPTADAS=(name_col_op, "count"),
                IMPORTE_ACEPTADAS=("_clean_importe", "sum")
            ).reset_index().rename(columns={key_col_op: "ORIGEN DETALLE"})

            # Cruzar datos
            final_df = pd.merge(correos_total, reun_grouped, on="ORIGEN DETALLE", how="outer")
            final_df = pd.merge(final_df, op_grouped, on="ORIGEN DETALLE", how="outer")
            
            num_cols = ["CORREOS", "REUNIONES", "OPORTUNIDADES_ACEPTADAS", "IMPORTE_ACEPTADAS"]
            final_df[num_cols] = final_df[num_cols].fillna(0)
            
            # Completar Origen y Departamento nulos
            for idx, row in final_df.iterrows():
                if pd.isna(row["DEPARTAMENTO"]) or row["DEPARTAMENTO"] == 0 or str(row["DEPARTAMENTO"]) == "nan":
                    op_rows = df_op[df_op[key_col_op] == row["ORIGEN DETALLE"]]
                    reun_rows = df_reun[df_reun[key_col_re] == row["ORIGEN DETALLE"]]
                    if not op_rows.empty:
                        final_df.at[idx, "DEPARTAMENTO"] = op_rows.iloc[0][dept_col_op]
                        final_df.at[idx, "ORIGEN"] = op_rows.iloc[0][orig_col_op]
                    elif not reun_rows.empty:
                        final_df.at[idx, "ORIGEN"] = reun_rows.iloc[0][self.find_column_by_keywords(df_reun.columns, ["origen"], exclude_keywords=["detalle"])]
                        asignado = str(reun_rows.iloc[0][self.find_column_by_keywords(df_reun.columns, ["asignado"])]).lower()
                        if "elena" in asignado or "carmen" in asignado or "alvaro" in asignado:
                            final_df.at[idx, "DEPARTAMENTO"] = "Comercial"
                        else:
                            final_df.at[idx, "DEPARTAMENTO"] = "Comunicación"
                    else:
                        final_df.at[idx, "DEPARTAMENTO"] = "Comercial"
                        final_df.at[idx, "ORIGEN"] = "Campaña"
            
            final_df = final_df[final_df["ORIGEN DETALLE"].astype(str).str.strip() != ""]
            final_df = final_df[final_df["ORIGEN DETALLE"].notna()]
            final_df = final_df.sort_values(by=["DEPARTAMENTO", "ORIGEN", "ORIGEN DETALLE"])

            # --- 5. ESCRITURA EN HOJA DE CÁLCULO ---
            
            # A. Tabla principal (C5 a I)
            current_row = 5
            for _, row in final_df.iterrows():
                ws_cruces.cell(row=current_row, column=3, value=row["DEPARTAMENTO"])
                ws_cruces.cell(row=current_row, column=4, value=row["ORIGEN"])
                ws_cruces.cell(row=current_row, column=5, value=row["ORIGEN DETALLE"])
                ws_cruces.cell(row=current_row, column=6, value=row["CORREOS"])
                ws_cruces.cell(row=current_row, column=7, value=row["REUNIONES"])
                ws_cruces.cell(row=current_row, column=8, value=row["OPORTUNIDADES_ACEPTADAS"] if row["OPORTUNIDADES_ACEPTADAS"] > 0 else None)
                ws_cruces.cell(row=current_row, column=9, value=row["IMPORTE_ACEPTADAS"] if row["IMPORTE_ACEPTADAS"] > 0 else None)
                
                # Replicar estilos de C5:I5
                for c_idx, cell_style in enumerate(style_row_main, 3):
                    self.copy_cell_styles(cell_style, ws_cruces.cell(row=current_row, column=c_idx))
                current_row += 1
                
            # Guardar libro modificado
            wb.save(save_path)
            wb.close()
            
            self.status_var.set("¡Proceso completado con éxito!")
            messagebox.showinfo("Cruce Completado", f"El cruce exacto y formateado se ha generado correctamente en:\n{save_path}")
            
        except Exception as e:
            messagebox.showerror("Error", f"Fallo durante el procesamiento:\n{str(e)}")
            self.status_var.set("Error de proceso.")

if __name__ == "__main__":
    root = tk.Tk()
    app = ExcelMergerApp(root)
    root.mainloop()
