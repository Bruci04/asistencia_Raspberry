import tkinter as tk
from tkinter import simpledialog, messagebox
import openpyxl
from openpyxl.utils import get_column_letter
from datetime import datetime
import subprocess
import os
import platform
try:
    from reportlab.pdfgen import canvas
    from reportlab.lib.pagesizes import letter, A4
    from PyPDF2 import PdfReader, PdfWriter, PageObject
except ImportError:
    messagebox.showerror("Error Crítico", "Faltan librerías necesarias.\nEjecuta: pip install reportlab PyPDF2")
    exit()

# CONFIGURACIÓN
EXCEL_FILE = 'asistencia_vertical.xlsx'
TEMP_EXCEL = 'temp_impresion.xlsx'
LOGO_FILE = 'logo_ceti.png'
PDF_DIR = os.getcwd()


# LÓGICA DE EXCEL

def filtrar_y_crear_excel(modo, valor=None):
    if not os.path.exists(EXCEL_FILE):
        messagebox.showerror("Error", f"No se encontró el archivo:\n{EXCEL_FILE}")
        return False

    print("Leyendo base de datos...")
    try:
        wb_origen = openpyxl.load_workbook(EXCEL_FILE)
        ws_origen = wb_origen.active

        wb_destino = openpyxl.Workbook()
        ws_destino = wb_destino.active
        ws_destino.title = "Reporte Filtrado"

        DATA_START_ROW = 6
        for row in range(1, DATA_START_ROW):
            for col in range(1, ws_origen.max_column + 1):
                cell_orig = ws_origen.cell(row=row, column=col)
                cell_dest = ws_destino.cell(row=row, column=col)
                cell_dest.value = cell_orig.value
                if cell_orig.has_style:
                    cell_dest.font = cell_orig.font.copy()
                    cell_dest.alignment = cell_orig.alignment.copy()

        try:
            ws_destino.merge_cells(start_row=4, start_column=1, end_row=4, end_column=6)
        except:
            pass

            # Filtrar Datos
        filas_copiadas = 0
        current_row_dest = DATA_START_ROW

        for row in range(DATA_START_ROW, ws_origen.max_row + 1):
            fecha_celda = ws_origen.cell(row=row, column=1).value

            if isinstance(fecha_celda, datetime):
                fecha_str = fecha_celda.strftime("%Y-%m-%d")
            else:
                fecha_str = str(fecha_celda).strip()

            copiar = False

            if modo == 'hoy':
                hoy = datetime.now().strftime("%Y-%m-%d")
                if fecha_str == hoy: copiar = True
            elif modo == 'fecha':
                if fecha_str == valor: copiar = True
            elif modo == 'semana':
                try:
                    fecha_dt = datetime.strptime(fecha_str, "%Y-%m-%d")
                    semana_dt = fecha_dt.isocalendar()[1]
                    if semana_dt == int(valor): copiar = True
                except:
                    pass

            if copiar:
                for col in range(1, ws_origen.max_column + 1):
                    c_orig = ws_origen.cell(row=row, column=col)
                    c_dest = ws_destino.cell(row=current_row_dest, column=col)
                    c_dest.value = c_orig.value
                    if c_orig.fill:
                        c_dest.fill = c_orig.fill.copy()
                    c_dest.alignment = openpyxl.styles.Alignment(horizontal='center')

                current_row_dest += 1
                filas_copiadas += 1

        if filas_copiadas == 0:
            messagebox.showwarning("Sin datos", "No se encontraron registros para el criterio seleccionado.")
            return False

        # --- AUTO-AJUSTAR ANCHO DE COLUMNAS ---
        print("Ajustando tamaño de celdas...")
        for col in ws_destino.columns:
            max_length = 0
            column = col[0].column_letter
            for cell in col:
                if cell.row < 5: continue
                try:
                    if len(str(cell.value)) > max_length:
                        max_length = len(str(cell.value))
                except:
                    pass
            adjusted_width = (max_length + 4)
            if adjusted_width < 10: adjusted_width = 10
            ws_destino.column_dimensions[column].width = adjusted_width

        wb_destino.save(TEMP_EXCEL)
        return True

    except Exception as e:
        messagebox.showerror("Error Excel", f"Ocurrió un error:\n{e}")
        return False


# LOGO

def crear_overlay_logo(output_filename):
    """Crea un PDF transparente que solo contiene el logo en la esquina."""
    if not os.path.exists(LOGO_FILE):
        print(f"Aviso: No se encontró '{LOGO_FILE}'. El PDF irá sin logo.")
        return False

    # TAMAÑO CARTA
    c = canvas.Canvas(output_filename, pagesize=letter)
    width, height = letter  # Dimensiones de la Hoja
    logo_width = 140  # Ancho
    logo_height = 80  # Alto
    pos_x = 200  # Margen izquierdo
    pos_y = height - logo_height - 30  # Margen superior

    try:
        c.drawImage(LOGO_FILE, pos_x, pos_y, width=logo_width, height=logo_height, mask='auto',
                    preserveAspectRatio=True)
        c.save()
        return True
    except Exception as e:
        print(f"Error al procesar imagen del logo: {e}")
        return False


def fusionar_logo_pdf(pdf_base, pdf_overlay, pdf_final):
    """Fusiona el reporte base con el overlay del logo."""
    try:
        reader_base = PdfReader(pdf_base)
        reader_overlay = PdfReader(pdf_overlay)
        writer = PdfWriter()

        # Primera pagina
        page_logo = reader_overlay.pages[0]

        # Recorremos las páginas del reporte base
        for i in range(len(reader_base.pages)):
            page_reporte = reader_base.pages[i]

            if i == 0:
                page_reporte.merge_page(page_logo)

            writer.add_page(page_reporte)

        with open(pdf_final, "wb") as f_out:
            writer.write(f_out)

        return True
    except Exception as e:
        messagebox.showerror("Error PDF", f"Falló la fusión del logo:\n{e}")
        return False


def imprimir_archivo(archivo_excel):
    print("Iniciando proceso de generación de PDF...")

    # Nombres de archivos temporales
    pdf_crudo = "temp_raw.pdf"
    pdf_overlay = "temp_overlay.pdf"
    pdf_final = archivo_excel.replace(".xlsx", ".pdf")

    sistema = platform.system()
    comando_office = "soffice"

    if sistema == "Windows":
        rutas_posibles = [
            r"C:\Program Files\LibreOffice\program\soffice.exe",
            r"C:\Program Files (x86)\LibreOffice\program\soffice.exe"
        ]
        for ruta in rutas_posibles:
            if os.path.exists(ruta):
                comando_office = ruta
                break

    try:
        # Convertir Excel a PDF "crudo" (sin logo aún)
        print("1. Convirtiendo Excel con LibreOffice...")
        cmd_pdf = [comando_office, "--headless", "--convert-to", "pdf", archivo_excel, "--outfile", pdf_crudo,
                   "--outdir", PDF_DIR]
        cmd_pdf_std = [comando_office, "--headless", "--convert-to", "pdf", archivo_excel, "--outdir", PDF_DIR]
        subprocess.run(cmd_pdf_std, check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)

        nombre_generado = archivo_excel.replace(".xlsx", ".pdf")
        if os.path.exists(nombre_generado):
            if os.path.exists(pdf_crudo): os.remove(pdf_crudo)
            os.rename(nombre_generado, pdf_crudo)
        else:
            raise Exception("LibreOffice no generó el PDF base.")

        # Crear y Fusionar el Logo
        print("2. Agregando logotipo...")
        tiene_logo = crear_overlay_logo(pdf_overlay)

        if tiene_logo:
            exito_fusion = fusionar_logo_pdf(pdf_crudo, pdf_overlay, pdf_final)
            if not exito_fusion:
                # Si falla la fusión, usamos el crudo como final
                os.rename(pdf_crudo, pdf_final)
        else:
            # Si no había imagen de logo, usamos el crudo como final
            os.rename(pdf_crudo, pdf_final)

        # Limpieza de temporales
        if os.path.exists(pdf_crudo): os.remove(pdf_crudo)
        if os.path.exists(pdf_overlay): os.remove(pdf_overlay)
        if os.path.exists(TEMP_EXCEL): os.remove(TEMP_EXCEL)

        if not os.path.exists(pdf_final):
            raise Exception("Error: No se generó el PDF final.")

        # VER E IMPRIMIR
        if sistema == "Windows":
            print(f"Abriendo PDF final: {pdf_final}")
            os.startfile(pdf_final)
            messagebox.showinfo("PDF Generado", "El PDF con logo se ha abierto para visualizar.")

        else:
            print(f"Enviando a impresora (Linux): {pdf_final}")
            cmd_print = ["lp", "-o", "fit-to-page", pdf_final]
            subprocess.run(cmd_print, check=True)
            messagebox.showinfo("Éxito", "¡Documento con logo enviado a la impresora!")

    except FileNotFoundError:
        messagebox.showerror("Error", "No se encontró LibreOffice.")
    except Exception as e:
        messagebox.showerror("Error Proceso", f"Error:\n{e}")
        # Limpieza de emergencia
        if os.path.exists(pdf_crudo): os.remove(pdf_crudo)
        if os.path.exists(pdf_overlay): os.remove(pdf_overlay)


# INTERFAZ GRÁFICA

def accion_hoy():
    if filtrar_y_crear_excel('hoy'):
        imprimir_archivo(TEMP_EXCEL)


def accion_fecha():
    fecha = simpledialog.askstring("Fecha", "Introduce la fecha (YYYY-MM-DD):")
    if fecha:
        if filtrar_y_crear_excel('fecha', fecha):
            imprimir_archivo(TEMP_EXCEL)


def accion_semana():
    semana = simpledialog.askinteger("Semana", "Introduce el número de semana (ej. 48):")
    if semana:
        if filtrar_y_crear_excel('semana', semana):
            imprimir_archivo(TEMP_EXCEL)


def abrir_menu_opciones():
    top = tk.Toplevel(root)
    top.title("Seleccionar")
    top.geometry("300x250")
    top.attributes('-topmost', True)

    lbl = tk.Label(top, text="¿Qué deseas imprimir?", font=("Arial", 12, "bold"))
    lbl.pack(pady=10)

    btn_hoy = tk.Button(top, text="Asistencia de HOY", font=("Arial", 11), bg="#d1e7dd",
                        command=lambda: [accion_hoy(), top.destroy()])
    btn_hoy.pack(fill="x", padx=20, pady=5)

    btn_fecha = tk.Button(top, text="Elegir FECHA", font=("Arial", 11),
                          command=lambda: [accion_fecha(), top.destroy()])
    btn_fecha.pack(fill="x", padx=20, pady=5)

    btn_sem = tk.Button(top, text="Elegir SEMANA", font=("Arial", 11),
                        command=lambda: [accion_semana(), top.destroy()])
    btn_sem.pack(fill="x", padx=20, pady=5)

    btn_cancel = tk.Button(top, text="Cancelar", command=top.destroy, bg="#f8d7da")
    btn_cancel.pack(pady=15)


root = tk.Tk()
root.title("Print")
root.geometry("180x60+50+50")
root.attributes('-topmost', True)
root.resizable(False, False)

btn_main = tk.Button(root, text="IMPRIMIR", font=("Arial", 12, "bold"), bg="orange", fg="white",
                     command=abrir_menu_opciones)
btn_main.pack(expand=True, fill="both")

root.mainloop()