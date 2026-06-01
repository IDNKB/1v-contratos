"""
Sistema Gestor de Contratos v2.2 - Tema ABDO (Ultra Rápido)
"""
import os
import sys

# --- PARCHE PARA PYINSTALLER SIN CONSOLA ---
if sys.stdout is None:
    sys.stdout = open(os.devnull, "w")
if sys.stderr is None:
    sys.stderr = open(os.devnull, "w")
# -------------------------------------------

import re
import threading
import time
import pythoncom
import win32com.client  # <--- NUEVO MOTOR DE ALTA VELOCIDAD
import customtkinter as ctk
from tkinter import messagebox, filedialog
from datetime import datetime
from docxtpl import DocxTemplate
from docx2pdf import convert
from openpyxl import load_workbook, Workbook
from openpyxl.utils.exceptions import InvalidFileException
from openpyxl.worksheet.table import Table, TableStyleInfo

CARPETA_WORD       = "contratos_generados/word/"
CARPETA_PDF        = "contratos_generados/pdf/"
ARCHIVO_LOG_MASTER = "registro_general_contratos.xlsx"
ARCHIVO_DIR        = "direcciones.txt"
ARCHIVO_PLANES     = "planes.txt"
LOG_ERRORES        = "errores.log"

PLANTILLAS = {
    "Natural - Persona":               "plantillas/natural__personas.docx",
    "Natural - Jurídica":              "plantillas/natural__juridica.docx",
    "Empresarial":                     "plantillas/empresarial.docx",
    "Exonerado - Inst. Gubernamental": "plantillas/exonerado_instituciones_gubernamentales.docx",
    "Exonerado - Unidad Educativa":    "plantillas/exonerado_unidades_educativas.docx",
}

PLANES_POR_TIPO = {
    "Natural - Persona":               "RESIDENCIAL",
    "Natural - Jurídica":              "RESIDENCIAL",
    "Empresarial":                     "EMPRESARIAL",
    "Exonerado - Inst. Gubernamental": "",
    "Exonerado - Unidad Educativa":    "",
}

PREFIJOS_POR_TIPO = {
    "Natural - Persona":               ["V-", "E-"],
    "Natural - Jurídica":              ["V-", "E-", "J-", "G-", "C-"],
    "Empresarial":                     ["V-", "J-"],
    "Exonerado - Inst. Gubernamental": ["G-", "J-"],
    "Exonerado - Unidad Educativa":    ["V-", "J-", "G-", ""] 
}

TIPOS_CON_PLAN = ["Natural - Persona", "Natural - Jurídica", "Empresarial"]

ENCABEZADOS_MASTER = [
    "N° Contrato", "Fecha", "Tipo de Contrato",
    "Nombre / Razón Social", "Cédula / RIF",
    "Dirección", "Plan", "Archivo Generado",
]

for _carpeta in (CARPETA_WORD, CARPETA_PDF, "plantillas"):
    os.makedirs(_carpeta, exist_ok=True)

def cargar_opciones_txt(ruta_archivo: str, mensaje_vacio: str) -> list[str]:
    if not os.path.exists(ruta_archivo):
        open(ruta_archivo, "w", encoding="utf-8").close()
        return [mensaje_vacio]
    with open(ruta_archivo, "r", encoding="utf-8") as f:
        opciones = [linea.strip() for linea in f if linea.strip()]
    return opciones if opciones else [mensaje_vacio]

opciones_direccion = cargar_opciones_txt(ARCHIVO_DIR, "Añade direcciones en direcciones.txt")
opciones_planes    = cargar_opciones_txt(ARCHIVO_PLANES, "Añade planes en planes.txt")

def _abrir_workbook_con_retry(ruta: str, intentos: int = 3, espera: float = 1.0) -> Workbook:
    for i in range(intentos):
        try:
            return load_workbook(ruta)
        except (PermissionError, InvalidFileException):
            if i < intentos - 1:
                time.sleep(espera)
            else:
                raise

def _inicializar_master_si_no_existe() -> None:
    if not os.path.exists(ARCHIVO_LOG_MASTER):
        wb = Workbook()
        ws = wb.active
        ws.append(ENCABEZADOS_MASTER)
        
        tab = Table(displayName="RegistroMaster", ref="A1:H1")
        style = TableStyleInfo(name="TableStyleMedium9", showRowStripes=True) 
        tab.tableStyleInfo = style
        ws.add_table(tab)
        
        for letra in "ABCDEFGH":
            ws.column_dimensions[letra].width = 22
            
        wb.save(ARCHIVO_LOG_MASTER)

def registrar_en_historial(
    num_contrato: str, fecha: str, tipo: str,
    nombre: str, identificacion: str,
    direccion: str, plan: str, archivo: str,
) -> None:
    _inicializar_master_si_no_existe()
    wb = _abrir_workbook_con_retry(ARCHIVO_LOG_MASTER)
    ws = wb.active
    ws.append([num_contrato, fecha, tipo, nombre, identificacion, direccion, plan, archivo])
    
    if "RegistroMaster" in ws.tables:
        ws.tables["RegistroMaster"].ref = f"A1:H{ws.max_row}"
        
    wb.save(ARCHIVO_LOG_MASTER)
    wb.close()

def limpiar_y_formatear_cedula(raw_cedula: str, tipo_contrato: str) -> str:
    if tipo_contrato == "Exonerado - Unidad Educativa" or not raw_cedula:
        return raw_cedula

    letras = "".join(re.findall(r'[a-zA-Z]', raw_cedula)).upper()
    prefijo = f"{letras[0]}-" if letras else ""
    
    numeros = re.sub(r'\D', '', raw_cedula)

    if tipo_contrato == "Natural - Persona":
        numeros = numeros[:8]
        if numeros:
            formateado = f"{int(numeros):,}".replace(",", ".")
            return f"{prefijo}{formateado}"
        return prefijo
        
    elif tipo_contrato in ["Natural - Jurídica", "Empresarial", "Exonerado - Inst. Gubernamental"]:
        numeros = numeros[:9]
        if len(numeros) > 8:
            formateado = f"{numeros[:8]}-{numeros[8:]}"
            return f"{prefijo}{formateado}"
        return f"{prefijo}{numeros}"
    
    return raw_cedula

# --- SE AGREGÓ word_app PARA REUTILIZAR LA SESIÓN DE WORD ---
def procesar_contrato(tipo_contrato: str, num_contrato: str, nombre: str, identificacion: str, direccion: str, plan_monto: str, word_app=None) -> str:
    ruta_plantilla = PLANTILLAS.get(tipo_contrato)
    if not ruta_plantilla:
        raise ValueError(f"Tipo de contrato desconocido: '{tipo_contrato}'")
    if not os.path.exists(ruta_plantilla):
        raise FileNotFoundError(
            f"Plantilla no encontrada: {ruta_plantilla}\n"
            "Verifica que el archivo .docx esté en la carpeta /plantillas."
        )

    if num_contrato.isdigit():
        num_fmt = num_contrato.zfill(4)
    else:
        num_fmt = num_contrato

    nombre_limpio   = re.sub(r'[\\/*?:"<>|]', "", nombre).strip()
    fecha_hoy       = datetime.now().strftime("%d/%m/%Y")
    nombre_archivo  = f"{num_fmt} - {nombre_limpio}"

    contexto = {
        "numero_contrato": num_fmt,
        "tipo_contrato":   tipo_contrato,
        "nombre_cliente":  nombre,
        "cedula_rif":      identificacion,
        "direccion":       direccion,
        "plan_monto":      plan_monto,
        "fecha":           fecha_hoy,
    }

    ruta_word = os.path.join(CARPETA_WORD, f"{nombre_archivo}.docx")
    ruta_pdf  = os.path.join(CARPETA_PDF,  f"{nombre_archivo}.pdf")

    doc = DocxTemplate(ruta_plantilla)
    doc.render(contexto)
    doc.save(ruta_word)

    # --- PROCESO DE PDF ULTRA RÁPIDO ---
    if word_app:
        try:
            # Convierte rutas relativas a absolutas (obligatorio para COM)
            ruta_word_abs = os.path.abspath(ruta_word)
            ruta_pdf_abs = os.path.abspath(ruta_pdf)
            
            wb_pdf = word_app.Documents.Open(ruta_word_abs)
            wb_pdf.SaveAs(ruta_pdf_abs, FileFormat=17) # 17 = wdFormatPDF
            wb_pdf.Close(0)
        except Exception as e:
            registrar_error_log(f"Fallo COM, usando fallback para PDF: {e}")
            convert(ruta_word, ruta_pdf)
    else:
        convert(ruta_word, ruta_pdf)
    # -----------------------------------

    registrar_en_historial(num_fmt, fecha_hoy, tipo_contrato, nombre, identificacion, direccion, plan_monto, nombre_archivo)
    return nombre_archivo

def registrar_error_log(mensaje: str) -> None:
    timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    with open(LOG_ERRORES, "a", encoding="utf-8") as f:
        f.write(f"[{timestamp}] {mensaje}\n")

# ---------------------------------------------------------------------------
# INTERFAZ GRÁFICA - TEMA ABDO SYSTEM
# ---------------------------------------------------------------------------
ctk.set_appearance_mode("Dark")

APP_BG = "#151923"
FRAME_BG = "#1E2330"
INPUT_BG = "#11151D"
BORDER_COLOR = "#2A3245"
TEXT_MAIN = "#E2E8F0"
TEXT_MUTED = "#94A3B8"
ACCENT_BLUE = "#4A8CFF"
ACCENT_BLUE_HOVER = "#366BCC"
ACCENT_GREEN = "#10B981"
ACCENT_GREEN_HOVER = "#059669"

app = ctk.CTk()
app.title("Sistema Gestor de Contratos v2.2")
app.geometry("580x730")
app.resizable(False, False)
app.configure(fg_color=APP_BG)

ctk.CTkLabel(app, text="Generador Automático de Contratos", font=ctk.CTkFont(size=20, weight="bold"), text_color=TEXT_MAIN).pack(pady=15)

tabview = ctk.CTkTabview(app, width=540, height=640, fg_color=FRAME_BG, 
                         segmented_button_fg_color=INPUT_BG, 
                         segmented_button_selected_color=ACCENT_BLUE,
                         segmented_button_selected_hover_color=ACCENT_BLUE_HOVER,
                         segmented_button_unselected_color=INPUT_BG,
                         text_color=TEXT_MAIN)
tabview.pack(padx=20, pady=5)

tab_individual = tabview.add("Carga Individual")
tab_masivo     = tabview.add("Carga Masiva (Excel)")

def create_label(parent, text):
    return ctk.CTkLabel(parent, text=text, anchor="w", text_color=TEXT_MUTED, font=ctk.CTkFont(weight="bold"))

def configure_input(widget):
    widget.configure(fg_color=INPUT_BG, border_color=BORDER_COLOR, text_color=TEXT_MAIN)

# ==========================================
# PESTAÑA: CARGA INDIVIDUAL
# ==========================================
create_label(tab_individual, "Tipo de Contrato:").pack(fill="x", padx=20, pady=(12, 0))

frame_tipos = ctk.CTkFrame(tab_individual, fg_color="transparent")
frame_tipos.pack(fill="x", padx=20, pady=(4, 8))

tipo_var = ctk.StringVar(value=list(PLANTILLAS.keys())[0])
combo_tipo_ind = ctk.CTkOptionMenu(tab_individual, values=list(PLANTILLAS.keys()))
combo_tipo_ind.set(list(PLANTILLAS.keys())[0])

create_label(tab_individual, "N° de Contrato:").pack(fill="x", padx=20)
entry_num_contrato = ctk.CTkEntry(tab_individual, placeholder_text="Ej: 0001")
configure_input(entry_num_contrato)
entry_num_contrato.pack(fill="x", padx=20, pady=(2, 6))

create_label(tab_individual, "Nombre Completo / Razón Social:").pack(fill="x", padx=20)
entry_nombre = ctk.CTkEntry(tab_individual, placeholder_text="Ej: Juan Pérez")
configure_input(entry_nombre)
entry_nombre.pack(fill="x", padx=20, pady=(2, 6))

create_label(tab_individual, "Cédula / RIF:").pack(fill="x", padx=20)
frame_id = ctk.CTkFrame(tab_individual, fg_color="transparent")
frame_id.pack(fill="x", padx=20, pady=(2, 6))

combo_id_prefix = ctk.CTkComboBox(frame_id, values=["V-", "E-"], width=75, 
                                  button_color=INPUT_BG, button_hover_color=BORDER_COLOR, dropdown_fg_color=FRAME_BG)
configure_input(combo_id_prefix)
combo_id_prefix.pack(side="left", padx=(0, 10))

id_num_var = ctk.StringVar()
entry_id_num = ctk.CTkEntry(frame_id, textvariable=id_num_var, placeholder_text="Ej: 33.308.271")
configure_input(entry_id_num)
entry_id_num.pack(side="left", fill="x", expand=True)

def formatear_cedula(*args):
    if getattr(formatear_cedula, 'is_formatting', False):
        return
    formatear_cedula.is_formatting = True

    tipo = combo_tipo_ind.get()
    raw_text = id_num_var.get()

    if tipo == "Exonerado - Unidad Educativa":
        formatear_cedula.is_formatting = False
        return

    numeros = re.sub(r'\D', '', raw_text)

    if tipo == "Natural - Persona":
        numeros = numeros[:8]
        if numeros:
            formateado = f"{int(numeros):,}".replace(",", ".")
        else:
            formateado = ""
        id_num_var.set(formateado)

    elif tipo in ["Natural - Jurídica", "Empresarial", "Exonerado - Inst. Gubernamental"]:
        numeros = numeros[:9]
        if len(numeros) > 8:
            formateado = f"{numeros[:8]}-{numeros[8:]}"
        else:
            formateado = numeros
        id_num_var.set(formateado)

    formatear_cedula.is_formatting = False

id_num_var.trace_add("write", formatear_cedula)

create_label(tab_individual, "Dirección:").pack(fill="x", padx=20)
combo_dir = ctk.CTkComboBox(tab_individual, values=opciones_direccion, 
                            button_color=INPUT_BG, button_hover_color=BORDER_COLOR, dropdown_fg_color=FRAME_BG)
configure_input(combo_dir)
combo_dir.set("")
combo_dir.pack(fill="x", padx=20, pady=(2, 6))

frame_plan_container = ctk.CTkFrame(tab_individual, fg_color="transparent")
frame_plan_container.pack(fill="x", padx=0, pady=(0, 0))

lbl_plan_titulo = create_label(frame_plan_container, "Plan / Monto (Editable):")
combo_plan = ctk.CTkComboBox(frame_plan_container, values=opciones_planes, 
                             button_color=INPUT_BG, button_hover_color=BORDER_COLOR, dropdown_fg_color=FRAME_BG)
configure_input(combo_plan)

def _thread_individual() -> None:
    pythoncom.CoInitialize()
    
    tipo         = combo_tipo_ind.get()
    num_contrato = entry_num_contrato.get().strip()
    nombre       = entry_nombre.get().strip()
    
    num_id = entry_id_num.get().strip()
    identi = f"{combo_id_prefix.get().strip()}{num_id}" if num_id else ""
    
    direc  = combo_dir.get().strip()
    plan   = combo_plan.get().strip() if tipo in TIPOS_CON_PLAN else ""

    if not all([num_contrato, tipo, nombre, identi, direc]):
        app.after(0, lambda: messagebox.showwarning("Faltan Datos", "Por favor completa todos los campos."))
        app.after(0, lambda: btn_generar.configure(state="normal", text="Generar Contrato"))
        pythoncom.CoUninitialize()
        return

    # Iniciar motor COM de Word
    word_app = None
    try:
        word_app = win32com.client.DispatchEx("Word.Application")
        word_app.Visible = False
        word_app.DisplayAlerts = False
    except:
        pass # Fallback activado

    try:
        nombre_archivo = procesar_contrato(tipo, num_contrato, nombre, identi, direc, plan, word_app)
        app.after(0, lambda: messagebox.showinfo("Contrato Generado", f"✅ Contrato guardado exitosamente:\n\n{nombre_archivo}"))
        app.after(0, _limpiar_formulario_individual)
    except Exception as e:
        msg = str(e)
        registrar_error_log(f"[Individual] {nombre} — {msg}")
        app.after(0, lambda: messagebox.showerror("Error al Generar", msg))
    finally:
        if word_app:
            try:
                word_app.Quit()
            except:
                pass
        app.after(0, lambda: btn_generar.configure(state="normal", text="Generar Contrato"))
        pythoncom.CoUninitialize()

def ejecutar_individual() -> None:
    btn_generar.configure(state="disabled", text="Generando…")
    threading.Thread(target=_thread_individual, daemon=True).start()

btn_generar = ctk.CTkButton(tab_individual, text="Generar Contrato", command=ejecutar_individual, height=42, 
                            fg_color=ACCENT_BLUE, hover_color=ACCENT_BLUE_HOVER, text_color="#FFFFFF", font=ctk.CTkFont(weight="bold"))
btn_generar.pack(fill="x", padx=20, pady=10)

def _actualizar_campos_dinamicos(tipo: str) -> None:
    prefijos = PREFIJOS_POR_TIPO.get(tipo, [""])
    combo_id_prefix.configure(values=prefijos)
    combo_id_prefix.set(prefijos[0] if prefijos else "")
    id_num_var.set("") 

    if tipo == "Natural - Persona":
        entry_id_num.configure(placeholder_text="Ej: 33.308.271")
    elif tipo in ["Natural - Jurídica", "Empresarial", "Exonerado - Inst. Gubernamental"]:
        entry_id_num.configure(placeholder_text="Ej: 12345678-9")
    else:
        entry_id_num.configure(placeholder_text="Ej: Escribir libremente")

    if tipo in TIPOS_CON_PLAN:
        lbl_plan_titulo.pack(fill="x", padx=20)
        combo_plan.pack(fill="x", padx=20, pady=(2, 6))
        plan_sugerido = PLANES_POR_TIPO.get(tipo, "")
        combo_plan.set(plan_sugerido if plan_sugerido else "")
    else:
        lbl_plan_titulo.pack_forget()
        combo_plan.pack_forget()
        combo_plan.set("")

def _limpiar_formulario_individual() -> None:
    entry_num_contrato.delete(0, ctk.END)
    entry_nombre.delete(0, ctk.END)
    id_num_var.set("") 
    combo_dir.set("")
    tipo_default = list(PLANTILLAS.keys())[0]
    _seleccionar_tipo(tipo_default)

def _seleccionar_tipo(tipo: str) -> None:
    tipo_var.set(tipo)
    combo_tipo_ind.set(tipo)
    for t, btn in botones_tipo.items():
        if t == tipo:
            btn.configure(fg_color=ACCENT_BLUE, text_color="#FFFFFF")
        else:
            btn.configure(fg_color=INPUT_BG, text_color=TEXT_MUTED)
    _actualizar_campos_dinamicos(tipo)

botones_tipo: dict[str, ctk.CTkButton] = {}
for tipo_nombre in PLANTILLAS.keys():
    b = ctk.CTkButton(frame_tipos, text=tipo_nombre, height=32, corner_radius=6, border_width=1, border_color=BORDER_COLOR, command=lambda t=tipo_nombre: _seleccionar_tipo(t))
    b.pack(fill="x", pady=3)
    botones_tipo[tipo_nombre] = b

_seleccionar_tipo(list(PLANTILLAS.keys())[0])

# ==========================================
# PESTAÑA: CARGA MASIVA
# ==========================================

def generar_y_abrir_plantilla():
    ruta_plantilla = "plantilla_carga_masiva.xlsx"
    if not os.path.exists(ruta_plantilla):
        wb = Workbook()
        ws = wb.active
        
        ws.append(["Nombre Completo", "Cédula / RIF (Incluir Prefijo)", "Dirección", "Plan", "Estatus"])
        ws.append(["", "", "", "", ""])
        ws.append(["", "", "", "", ""])
        
        tab = Table(displayName="CargaMasiva", ref="A1:E3")
        style = TableStyleInfo(name="TableStyleMedium15", showRowStripes=True)
        tab.tableStyleInfo = style
        ws.add_table(tab)
        
        for letra in "ABCDE":
            ws.column_dimensions[letra].width = 25
            
        wb.save(ruta_plantilla)
    
    try:
        os.startfile(ruta_plantilla)
    except Exception as e:
        messagebox.showerror("Error", f"No se pudo abrir el Excel automáticamente. Búscalo en la carpeta como '{ruta_plantilla}'.")

def _thread_masivo(tipo_lote: str, ruta_excel: str) -> None:
    pythoncom.CoInitialize()
    
    base_num = entry_num_contrato_masivo.get().strip()
    if not base_num:
        app.after(0, lambda: messagebox.showwarning("Faltan Datos", "Por favor indica el N° de Contrato Inicial."))
        app.after(0, lambda: btn_masivo.configure(state="normal", text="Cargar Excel y Procesar"))
        pythoncom.CoUninitialize()
        return
        
    is_numeric = base_num.isdigit()
    current_num = int(base_num) if is_numeric else None

    # Iniciar motor COM de Word (LA METRALLADORA)
    word_app = None
    try:
        word_app = win32com.client.DispatchEx("Word.Application")
        word_app.Visible = False
        word_app.DisplayAlerts = False
    except Exception as e:
        registrar_error_log(f"Fallo iniciando Word COM en lote: {e}")

    try:
        wb_clientes = load_workbook(ruta_excel)
        ws_clientes = wb_clientes.active

        filas = [
            row for row in ws_clientes.iter_rows(min_row=2, max_col=5, values_only=False)
            if row[0].value and row[1].value 
        ]
        total    = len(filas)
        exitosos = 0
        errores  = 0

        if total == 0:
            app.after(0, lambda: messagebox.showwarning("Sin datos", "El Excel no contiene filas válidas."))
            if word_app: word_app.Quit()
            pythoncom.CoUninitialize()
            return

        for i, row in enumerate(filas, start=1):
            
            if is_numeric:
                num_contrato_actual = str(current_num).zfill(4)
                current_num += 1
            else:
                num_contrato_actual = f"{base_num}-{i}"
            
            nombre           = str(row[0].value).strip()
            identi_cruda     = str(row[1].value).strip()
            
            identi_formateada = limpiar_y_formatear_cedula(identi_cruda, tipo_lote)
            
            direc            = str(row[2].value).strip() if row[2].value else ""
            
            plan_excel = str(row[3].value).strip() if row[3].value else PLANES_POR_TIPO.get(tipo_lote, "")
            if tipo_lote not in TIPOS_CON_PLAN:
                plan_excel = ""
                
            fila_excel = row[0].row

            try:
                # Se envía el contrato con el word_app abierto
                procesar_contrato(tipo_lote, num_contrato_actual, nombre, identi_formateada, direc, plan_excel, word_app)
                
                ws_clientes.cell(row=fila_excel, column=2, value=identi_formateada)
                ws_clientes.cell(row=fila_excel, column=5, value="✅ Procesado")
                exitosos += 1
            except Exception as e:
                ws_clientes.cell(row=fila_excel, column=5, value=f"❌ ERROR: {e}")
                registrar_error_log(f"[Masivo] {nombre} — {e}")
                errores += 1

            progreso = i / total
            app.after(0, lambda p=progreso: barra_progreso.set(p))
            app.after(0, lambda idx=i, tot=total: lbl_progreso.configure(text=f"Procesando {idx} de {tot}…"))

        wb_clientes.save(ruta_excel)
        app.after(0, lambda: messagebox.showinfo("Proceso Terminado", f"✅ Contratos creados: {exitosos}\n❌ Errores: {errores}\n\nTiempo récord alcanzado. Revisa tu carpeta."))

    except Exception as e:
        registrar_error_log(f"[Masivo - General] {e}")
        app.after(0, lambda: messagebox.showerror("Error General", str(e)))
    finally:
        # Cerrar el motor COM al finalizar TODO
        if word_app:
            try:
                word_app.Quit()
            except:
                pass
        app.after(0, lambda: btn_masivo.configure(state="normal", text="Cargar Excel y Procesar"))
        app.after(0, lambda: lbl_progreso.configure(text=""))
        app.after(0, lambda: barra_progreso.set(0))
        pythoncom.CoUninitialize()

def ejecutar_masivo() -> None:
    tipo_lote = tipo_masivo_var.get()
    if not tipo_lote:
        messagebox.showwarning("Tipo requerido", "Selecciona el tipo de contrato.")
        return
    ruta_excel = filedialog.askopenfilename(title="Seleccionar Excel de clientes", filetypes=[("Archivos Excel", "*.xlsx")])
    if not ruta_excel:
        return
    btn_masivo.configure(state="disabled", text="Procesando…")
    barra_progreso.set(0)
    lbl_progreso.configure(text="Iniciando…")
    threading.Thread(target=_thread_masivo, args=(tipo_lote, ruta_excel), daemon=True).start()

create_label(tab_masivo, "1. Selecciona el tipo de contrato para este lote:").pack(fill="x", padx=20, pady=(15, 4))

tipo_masivo_var = ctk.StringVar(value="")
frame_tipos_masivo = ctk.CTkFrame(tab_masivo, fg_color="transparent")
frame_tipos_masivo.pack(fill="x", padx=20, pady=(0, 5))

botones_masivo: dict[str, ctk.CTkButton] = {}
def _seleccionar_tipo_masivo(tipo: str) -> None:
    tipo_masivo_var.set(tipo)
    for t, btn in botones_masivo.items():
        if t == tipo:
            btn.configure(fg_color=ACCENT_GREEN, text_color="#FFFFFF", border_color=ACCENT_GREEN)
        else:
            btn.configure(fg_color=INPUT_BG, text_color=TEXT_MUTED, border_color=BORDER_COLOR)

for tipo_nombre in PLANTILLAS.keys():
    b = ctk.CTkButton(frame_tipos_masivo, text=tipo_nombre, height=32, corner_radius=6, border_width=1, hover_color=ACCENT_GREEN_HOVER, command=lambda t=tipo_nombre: _seleccionar_tipo_masivo(t))
    b.pack(fill="x", pady=3)
    botones_masivo[tipo_nombre] = b

create_label(tab_masivo, "2. N° de Contrato Inicial (Se sumará automáticamente):").pack(fill="x", padx=20, pady=(5, 4))
entry_num_contrato_masivo = ctk.CTkEntry(tab_masivo, placeholder_text="Ej: 0001")
configure_input(entry_num_contrato_masivo)
entry_num_contrato_masivo.pack(fill="x", padx=20, pady=(0, 10))

create_label(tab_masivo, "3. Prepara los datos de los clientes:\n\n  A: Nombre Completo\n  B: Cédula / RIF (El sistema la formateará al procesar)\n  C: Dirección\n  D: Plan (Opcional)\n  E: Estatus  ← Dejar en blanco").pack(fill="x", padx=20, pady=(0, 10))

btn_plantilla = ctk.CTkButton(tab_masivo, text="Abrir Excel para Llenar Datos", command=generar_y_abrir_plantilla, height=35, 
                              fg_color=ACCENT_BLUE, hover_color=ACCENT_BLUE_HOVER, font=ctk.CTkFont(weight="bold"))
btn_plantilla.pack(fill="x", padx=20, pady=(0, 10))

btn_masivo = ctk.CTkButton(tab_masivo, text="Cargar Excel y Procesar", command=ejecutar_masivo, height=46, 
                           fg_color=ACCENT_GREEN, hover_color=ACCENT_GREEN_HOVER, font=ctk.CTkFont(weight="bold"))
btn_masivo.pack(fill="x", padx=20, pady=4)

barra_progreso = ctk.CTkProgressBar(tab_masivo, progress_color=ACCENT_GREEN, fg_color=INPUT_BG)
barra_progreso.set(0)
barra_progreso.pack(fill="x", padx=20, pady=(12, 4))

lbl_progreso = ctk.CTkLabel(tab_masivo, text="", font=ctk.CTkFont(size=12), text_color=TEXT_MAIN)
lbl_progreso.pack()

app.mainloop()