import os
import json
import tkinter as tk
from tkinter import filedialog, messagebox, PhotoImage
from pathlib import Path
from main import main, configurar_variables, ExportarNombrePlaceholders

# ========================
# CONSTANTES Y RUTAS
# ========================
TEMP_CONFIG_PATH = Path.cwd() / "temp" / "config.json"
ASSETS_PATH = Path.cwd() / "assets"

# ========================
# FUNCIONES DE UTILIDAD
# ========================
def cargar_configuracion():
    if TEMP_CONFIG_PATH.exists():
        try:
            with open(TEMP_CONFIG_PATH, "r", encoding="utf-8") as file:
                return json.load(file)
        except Exception as e:
            print(f"[ERROR] No se pudo cargar configuración: {e}")
    return {}

def guardar_configuracion(config):
    TEMP_CONFIG_PATH.parent.mkdir(parents=True, exist_ok=True)
    try:
        with open(TEMP_CONFIG_PATH, "w", encoding="utf-8") as file:
            json.dump(config, file)
    except Exception as e:
        print(f"[ERROR] No se pudo guardar configuración: {e}")

def seleccionar_ruta(entry_widget, tipo):
    ruta = None
    if tipo == "file":
        ruta = filedialog.askopenfilename(filetypes=[("Archivos", "*.pptx;*.xlsx")])
    elif tipo == "folder":
        ruta = filedialog.askdirectory()
    if ruta:
        entry_widget.delete(0, tk.END)
        entry_widget.insert(0, ruta)

def verificar_sobrescritura(ruta):
    return not ruta.exists() or messagebox.askyesno(
        "Advertencia",
        f"El archivo {ruta} ya existe. ¿Desea sobrescribirlo?"
    )

def validar_rutas(*rutas):
    for ruta, tipo in rutas:
        if tipo == "file" and not ruta.is_file():
            messagebox.showerror("Error", f"El archivo no existe: {ruta}")
            return False
        if tipo == "dir" and not ruta.is_dir():
            messagebox.showerror("Error", f"La carpeta no existe: {ruta}")
            return False
    return True

# ========================
# FUNCIONES PRINCIPALES
# ========================
def ejecutar_presentacion(input_pptx, input_excel, output_path, output_file):
    pptx_path = Path(input_pptx)
    excel_path = Path(input_excel)
    output_dir = Path(output_path)

    if not all([input_pptx, input_excel, output_path, output_file]):
        messagebox.showerror("Error", "Todos los campos son obligatorios.")
        return

    if not validar_rutas((pptx_path, "file"), (excel_path, "file"), (output_dir, "dir")):
        return

    if not output_file.endswith(".pptx"):
        output_file += ".pptx"

    output_full_path = output_dir / output_file
    if not verificar_sobrescritura(output_full_path):
        return

    guardar_configuracion({
        "input_pptx": str(pptx_path),
        "input_excel": str(excel_path),
        "output_path": str(output_dir),
        "output_file": output_file
    })

    try:
        configurar_variables(str(pptx_path), str(excel_path), str(output_dir), output_file)
        main()
        messagebox.showinfo("Éxito", f"Presentación generada en:\n{output_full_path}")
    except Exception as e:
        messagebox.showerror("Error", f"Ocurrió un error: {e}")

def ejecutar_marcadores(input_pptx, output_path):
    pptx_path = Path(input_pptx)
    output_dir = Path(output_path)
    output_file = "Marcadores.pptx"
    output_full_path = output_dir / output_file

    if not all([input_pptx, output_path]):
        messagebox.showerror("Error", "La plantilla y la carpeta de salida son obligatorias.")
        return

    if not validar_rutas((pptx_path, "file"), (output_dir, "dir")):
        return

    if not verificar_sobrescritura(output_full_path):
        return

    guardar_configuracion({
        "input_pptx": str(pptx_path),
        "output_path": str(output_dir)
    })

    try:
        configurar_variables(str(pptx_path), None, str(output_dir), output_file)
        ExportarNombrePlaceholders(str(pptx_path), str(output_dir))
        messagebox.showinfo("Éxito", f"Marcadores generados en:\n{output_full_path}")
    except Exception as e:
        messagebox.showerror("Error", f"Ocurrió un error: {e}")

def exportar_lista_diseños(input_pptx, output_path):
    from main import listar_diseños
    import pandas as pd

    pptx_path = Path(input_pptx)
    output_dir = Path(output_path)
    output_file = output_dir / "Lista_Diseños.xlsx"

    if not all([input_pptx, output_path]):
        messagebox.showerror("Error", "La plantilla y la carpeta de salida son obligatorias.")
        return

    if not validar_rutas((pptx_path, "file"), (output_dir, "dir")):
        return

    if not verificar_sobrescritura(output_file):
        return

    try:
        lista_diseños = listar_diseños(str(pptx_path))
        pd.DataFrame({"Nombres de Diseños": lista_diseños}).to_excel(output_file, index=False)
        messagebox.showinfo("Éxito", f"Lista exportada en:\n{output_file}")
    except Exception as e:
        messagebox.showerror("Error", f"Ocurrió un error: {e}")

# ========================
# INTERFAZ GRÁFICA
# ========================
def main_gui():
    root = tk.Tk()
    root.title("Generador de Presentaciones PowerPoint")

    # Icono
    try:
        icon_image = PhotoImage(file=ASSETS_PATH / "logo.png")
        root.iconphoto(True, icon_image)
    except Exception as e:
        messagebox.showerror("Error", f"No se pudo cargar el icono: {e}")

    config = cargar_configuracion()

    # Marco principal de configuración
    frame_config = tk.LabelFrame(root, text="Configuración", padx=10, pady=10)
    frame_config.grid(row=0, column=0, padx=10, pady=10, sticky="ew")

    entradas = [
        ("Plantilla PowerPoint:", "input_pptx", "file"),
        ("Archivo Excel de Configuración:", "input_excel", "file"),
        ("Carpeta de Salida:", "output_path", "folder"),
        ("Nombre del Archivo de Salida:", "output_file", None)
    ]
    widgets = {}

    for idx, (label, key, tipo) in enumerate(entradas):
        tk.Label(frame_config, text=label).grid(row=idx, column=0, padx=5, pady=5, sticky="e")
        entry = tk.Entry(frame_config, width=50)
        entry.grid(row=idx, column=1, padx=5, pady=5)
        entry.insert(0, config.get(key, ""))

        if tipo:
            btn = tk.Button(
                frame_config,
                text="Seleccionar",
                font=("Arial", 9, "bold"),
                command=lambda e=entry, t=tipo: seleccionar_ruta(e, t)
            )
            btn.grid(row=idx, column=2, padx=5, pady=5)

        widgets[key] = entry

    # Marco para los botones de acción (usando grid y distribución equitativa)
    frame_botones = tk.LabelFrame(root, padx=10, pady=10)
    frame_botones.grid(row=1, column=0, padx=10, pady=(0, 10), sticky="ew")
    frame_botones.columnconfigure(0, weight=1)
    frame_botones.columnconfigure(1, weight=1)
    frame_botones.columnconfigure(2, weight=1)

    try:
        play_icon = PhotoImage(file=ASSETS_PATH / "play_icon.png")
        markers_icon = PhotoImage(file=ASSETS_PATH / "marcadores_icon.png")
        slides_icon = PhotoImage(file=ASSETS_PATH / "slides_icon.png")
    except Exception as e:
        messagebox.showerror("Error", f"No se pudieron cargar iconos: {e}")
        play_icon = markers_icon = slides_icon = None

    tk.Button(
        frame_botones,
        text=" Generar Lista de Diseños",
        image=slides_icon,
        compound="left",
        bg="lightblue",
        command=lambda: exportar_lista_diseños(
            widgets["input_pptx"].get(),
            widgets["output_path"].get()
        )
    ).grid(row=0, column=0, sticky="ew", padx=5)

    tk.Button(
        frame_botones,
        text=" Generar Marcadores",
        image=markers_icon,
        compound="left",
        bg="lightcoral",
        command=lambda: ejecutar_marcadores(
            widgets["input_pptx"].get(),
            widgets["output_path"].get()
        )
    ).grid(row=0, column=1, sticky="ew", padx=5)

    tk.Button(
        frame_botones,
        text=" Generar Nueva Presentación",
        image=play_icon,
        compound="left",
        bg="lightgreen",
        command=lambda: ejecutar_presentacion(
            widgets["input_pptx"].get(),
            widgets["input_excel"].get(),
            widgets["output_path"].get(),
            widgets["output_file"].get()
        )
    ).grid(row=0, column=2, sticky="ew", padx=5)

    root.mainloop()

if __name__ == "__main__":
    main_gui()
