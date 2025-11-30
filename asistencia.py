import cv2
import face_recognition
import numpy as np
import pickle
import os
import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from datetime import datetime, time as dt_time
import time
import multiprocessing as mp_proc
import random

# CONFIGURACIÓN
DATABASE_FILE = "encodings.pickle"
EXCEL_FILE = 'asistencia_vertical.xlsx'
TOLERANCIA_RECONOCIMIENTO = 0.5
CONFIRMATION_TIME = 2
PROCESS_EVERY_N_FRAMES = 10
TIMER_DE_SALIDA_MINUTOS = 50
TIMER_DE_SALIDA_SEGUNDOS = TIMER_DE_SALIDA_MINUTOS * 60

# CONFIGURACIÓN DE EXCEL
TITLE_FONT = Font(name='Arial', size=16, bold=True)
HEADER_FONT = Font(name='Arial', size=12, bold=True)
CENTERED_ALIGNMENT = Alignment(horizontal='center', vertical='center')
GREEN_FILL = PatternFill(start_color="C6E0B4", end_color="C6E0B4", fill_type="solid")
DATE_COLORS = [
    "FFFFCC", "CCEEFF", "DDFFDD", "FFDDCC", "E5CCFF", "FFDDEE",
    "FFF0B3", "B3E6FF", "D6F5D6", "FFD6B3", "DBC7FF", "FFC7E3"
]
INFO_ROW_START = 1
TITLE_ROW = 4
DATA_HEADER_ROW = 5

# COLUMNAS ACTUALIZADAS
COL_FECHA = 1
COL_REGISTRO = 2
COL_NOMBRE = 3
COL_ENTRADA = 4
COL_SALIDA = 5
COL_ASISTENCIA = 6


def initialize_excel():
    if not os.path.exists(EXCEL_FILE):
        print(f"\n--- Creando nuevo archivo de asistencia: {EXCEL_FILE} ---")
        info_escuela = input("Nombre de la Escuela: ")
        info_grupo = input("Nombre del Grupo: ")
        info_materia = input("Nombre de la Materia: ")
        print("---------------------------------------------")
        workbook = openpyxl.Workbook()
        sheet = workbook.active
        sheet.title = "Asistencia"
        sheet['A1'] = "Escuela:";
        sheet['B1'] = info_escuela
        sheet['A2'] = "Grupo:";
        sheet['B2'] = info_grupo
        sheet['A3'] = "Materia:";
        sheet['B3'] = info_materia

        sheet.merge_cells(start_row=TITLE_ROW, start_column=1, end_row=TITLE_ROW, end_column=COL_ASISTENCIA)
        title_cell = sheet['A4']
        title_cell.value = "Registro de Asistencia (Entrada/Salida)"
        title_cell.font = TITLE_FONT
        title_cell.alignment = CENTERED_ALIGNMENT

        headers = ["Fecha", "No. Registro", "Nombre", "Hora_Entrada", "Hora_Salida", "Asistencia"]
        for col_num, header_text in enumerate(headers, 1):
            cell = sheet.cell(row=DATA_HEADER_ROW, column=col_num)
            cell.value = header_text
            cell.font = HEADER_FONT
            cell.alignment = CENTERED_ALIGNMENT

            # Anchos
            if col_num == COL_FECHA:
                sheet.column_dimensions[cell.column_letter].width = 12
            elif col_num == COL_REGISTRO:
                sheet.column_dimensions[cell.column_letter].width = 15  # Nuevo
            elif col_num == COL_NOMBRE:
                sheet.column_dimensions[cell.column_letter].width = 30
            elif col_num == COL_ENTRADA:
                sheet.column_dimensions[cell.column_letter].width = 15
            elif col_num == COL_SALIDA:
                sheet.column_dimensions[cell.column_letter].width = 15
            elif col_num == COL_ASISTENCIA:
                sheet.column_dimensions[cell.column_letter].width = 12

        workbook.save(EXCEL_FILE)
        workbook.close()
    else:
        print(f"Archivo de asistencia existente encontrado: {EXCEL_FILE}")


def mark_attendance(name, person_session_log, person_id):
    """
    Marca asistencia recibiendo también el ID (matricula).
    """
    try:
        today_str = datetime.now().strftime("%Y-%m-%d")
        now_time = datetime.now()
        now_time_str = now_time.strftime("%H:%M:%S")

        workbook = openpyxl.load_workbook(EXCEL_FILE)
        sheet = workbook.active

        target_row = None
        for row in range(DATA_HEADER_ROW + 1, sheet.max_row + 1):
            if (sheet.cell(row=row, column=COL_FECHA).value == today_str and
                    sheet.cell(row=row, column=COL_NOMBRE).value == name):
                target_row = row
                break

        if target_row is None:
            new_row_num = sheet.max_row + 1
            current_date_cell = sheet.cell(row=new_row_num, column=COL_FECHA)
            current_date_cell.value = today_str
            prev_row_num = new_row_num - 1

            if prev_row_num > DATA_HEADER_ROW:
                prev_date_cell = sheet.cell(row=prev_row_num, column=COL_FECHA)
                prev_date_str = prev_date_cell.value
                if prev_date_str == today_str:
                    current_date_cell.fill = PatternFill(start_color=prev_date_cell.fill.start_color,
                                                         end_color=prev_date_cell.fill.end_color,
                                                         fill_type=prev_date_cell.fill.fill_type)
                else:
                    random_color_hex = random.choice(DATE_COLORS)
                    current_date_cell.fill = PatternFill(start_color=random_color_hex, end_color=random_color_hex,
                                                         fill_type="solid")
            else:
                random_color_hex = random.choice(DATE_COLORS)
                current_date_cell.fill = PatternFill(start_color=random_color_hex, end_color=random_color_hex,
                                                     fill_type="solid")

            # --- ESCRIBIR DATOS  ---
            sheet.cell(row=new_row_num, column=COL_REGISTRO).value = person_id
            sheet.cell(row=new_row_num, column=COL_REGISTRO).alignment = CENTERED_ALIGNMENT

            sheet.cell(row=new_row_num, column=COL_NOMBRE).value = name
            sheet.cell(row=new_row_num, column=COL_ENTRADA).value = now_time_str

            asistencia_cell = sheet.cell(row=new_row_num, column=COL_ASISTENCIA)
            asistencia_cell.value = 1
            asistencia_cell.fill = GREEN_FILL
            asistencia_cell.alignment = CENTERED_ALIGNMENT

            person_session_log['last_action'] = 'entrada'
            person_session_log['last_action_time'] = now_time

            workbook.save(EXCEL_FILE)
            print(f"ENTRADA REGISTRADA: {name} (ID: {person_id}) a las {now_time_str}")
            return "MARCADO_ENTRADA"
        else:
            if person_session_log.get('last_action') == 'salida':
                return "YA_SALIO"
            last_action_time = person_session_log.get('last_action_time')
            if not last_action_time:
                entrada_str = sheet.cell(row=target_row, column=COL_ENTRADA).value
                entrada_time = dt_time.fromisoformat(entrada_str)
                last_action_time = datetime.combine(datetime.now().date(), entrada_time)
                person_session_log['last_action_time'] = last_action_time

            time_diff_seconds = (now_time - last_action_time).total_seconds()

            if time_diff_seconds >= TIMER_DE_SALIDA_SEGUNDOS:
                cell_salida = sheet.cell(row=target_row, column=COL_SALIDA)
                if cell_salida.value is None:
                    cell_salida.value = now_time_str
                    person_session_log['last_action'] = 'salida'
                    person_session_log['last_action_time'] = now_time
                    workbook.save(EXCEL_FILE)
                    print(f"SALIDA REGISTRADA: {name} a las {now_time_str}")
                    return "MARCADO_SALIDA"
                else:
                    if person_session_log.get('last_action') != 'salida':
                        person_session_log['last_action'] = 'salida'
                        person_session_log['last_action_time'] = now_time
                    return "YA_SALIO"
            else:
                return "YA_PRESENTE"
    except Exception as e:
        print(f"Error al marcar asistencia para {name}: {e}");
        return "ERROR"


def cargar_base_de_datos_preparada():
    if not os.path.exists(DATABASE_FILE): print(f"Error: '{DATABASE_FILE}' no encontrado."); return [], [], {}
    with open(DATABASE_FILE, 'rb') as f:
        data = pickle.load(f)
    # Diccionarios
    known_face_encodings = []
    known_face_names = []
    person_ids = {}

    for nombre, valor in data.items():

        if isinstance(valor, dict):
            id_registro = valor["id"]
            encodings_lista = valor["encodings"]
        else:

            id_registro = "S/R"
            encodings_lista = valor

        person_ids[nombre] = id_registro  # Guardar en memoria

        for encoding in encodings_lista:
            known_face_encodings.append(encoding)
            known_face_names.append(nombre)

    print(f"Base de datos cargada: {len(data)} personas.")
    return known_face_encodings, known_face_names, person_ids


def worker_identificacion_facial(input_queue, output_queue, known_face_encodings, known_face_names):
    print("Proceso Worker (Identificación) iniciado.")

    while True:
        try:
            face_crop = input_queue.get()
            if face_crop is None: break

            h, w, _ = face_crop.shape
            face_bbox = [(0, w, h, 0)]
            encodings = face_recognition.face_encodings(face_crop, face_bbox)

            nombre = "Desconocido"
            if encodings:
                face_encoding = encodings[0]
                matches = face_recognition.compare_faces(known_face_encodings,
                                                         face_encoding,
                                                         tolerance=TOLERANCIA_RECONOCIMIENTO)
                if True in matches:
                    face_distances = face_recognition.face_distance(known_face_encodings, face_encoding)
                    best_match_index = np.argmin(face_distances)
                    if matches[best_match_index]:
                        nombre = known_face_names[best_match_index]

            output_queue.put(nombre)
        except Exception as e:
            print(f"Error en worker: {e}")
            output_queue.put("Desconocido")

    print("Proceso Worker terminado.")


def iniciar_reconocimiento_y_asistencia():
    initialize_excel()

    known_face_encodings, known_face_names, person_ids = cargar_base_de_datos_preparada()
    if not known_face_encodings: return

    input_queue = mp_proc.Queue(maxsize=1)
    output_queue = mp_proc.Queue(maxsize=1)

    worker_process = mp_proc.Process(
        target=worker_identificacion_facial,
        args=(input_queue, output_queue, known_face_encodings, known_face_names)
    )
    worker_process.daemon = True
    worker_process.start()

    cap = cv2.VideoCapture(0)
    if not cap.isOpened(): print("Error: No se pudo abrir la cámara."); return

    session_log = {}
    recognition_timers = {}
    display_message = ""
    message_timer_end = 0
    frame_counter = 0

    last_known_locations = []
    last_known_name = "Desconocido"
    current_person_name = "Desconocido"

    print("\nIniciando reconocimiento. Presiona 'q' para salir.")
    print("ADVERTENCIA: El video será lento debido al detector HOG en la Pi 3.")

    while True:
        ret, frame = cap.read()
        if not ret: break

        frame_pequeno = cv2.resize(frame, (0, 0), fx=0.25, fy=0.25)
        frame_rgb_pequeno = cv2.cvtColor(frame_pequeno, cv2.COLOR_BGR2RGB)

        if frame_counter % PROCESS_EVERY_N_FRAMES == 0:
            # Esta es la línea lenta que reemplaza a MediaPipe
            cajas_caras_pequenas = face_recognition.face_locations(frame_rgb_pequeno, model="hog")

            current_locations = []
            for (top, right, bottom, left) in cajas_caras_pequenas:
                top *= 4;
                right *= 4;
                bottom *= 4;
                left *= 4
                current_locations.append((top, right, bottom, left))

            last_known_locations = current_locations

            if current_locations and input_queue.empty():
                (top, right, bottom, left) = current_locations[0]

                pad_y = int((bottom - top) * 0.2);
                pad_x = int((right - left) * 0.2)
                top = max(0, top - pad_y);
                left = max(0, left - pad_x)
                bottom = min(frame.shape[0], bottom + pad_y)
                right = min(frame.shape[1], right + pad_x)

                face_crop = frame[top:bottom, left:right]

                if face_crop.size > 0:
                    input_queue.put(face_crop)

        frame_counter += 1

        try:
            nuevo_nombre = output_queue.get_nowait()
            last_known_name = nuevo_nombre
            current_person_name = nuevo_nombre
        except:
            pass

        if current_person_name != "Desconocido":
            if current_person_name not in recognition_timers:
                recognition_timers[current_person_name] = time.time()
            elapsed_time = time.time() - recognition_timers[current_person_name]
            if elapsed_time >= CONFIRMATION_TIME:
                if current_person_name not in session_log:
                    session_log[current_person_name] = {}
                person_log = session_log[current_person_name]
                if person_log.get('last_action') != 'salida':

                    pid = person_ids.get(current_person_name, "S/R")

                    status = mark_attendance(current_person_name, person_log, pid)

                    if status == "MARCADO_ENTRADA":
                        display_message = f"Entrada de {current_person_name} Registrada!"
                        message_timer_end = time.time() + 1
                    elif status == "MARCADO_SALIDA":
                        display_message = f"Salida de {current_person_name} Registrada!"
                        message_timer_end = time.time() + 1
                    elif status == "YA_PRESENTE":
                        time_since_last = (datetime.now() - person_log['last_action_time']).total_seconds()
                        min_restantes = int((TIMER_DE_SALIDA_SEGUNDOS - time_since_last) / 60)
                        display_message = f"{current_person_name} (Salida en {min_restantes} min)"
                        message_timer_end = time.time() + 1
                    elif status == "YA_SALIO":
                        display_message = f"{current_person_name} (Ya salio)"
                        message_timer_end = time.time() + 1

        for person_in_timer in list(recognition_timers.keys()):
            if person_in_timer != current_person_name:
                del recognition_timers[person_in_timer]

        for (top, right, bottom, left) in last_known_locations:
            color = (0, 255, 0) if last_known_name != "Desconocido" else (0, 0, 255)
            cv2.rectangle(frame, (left, top), (right, bottom), color, 2)
            (text_width, text_height), baseline = cv2.getTextSize(last_known_name, cv2.FONT_HERSHEY_DUPLEX, 1.0, 1)
            label_right = max(right, left + text_width + 12)
            cv2.rectangle(frame, (left, bottom - (text_height + baseline + 10)),
                          (label_right, bottom), color, cv2.FILLED)
            cv2.putText(frame, last_known_name, (left + 6, bottom - 6),
                        cv2.FONT_HERSHEY_DUPLEX, 1.0, (255, 255, 255), 1)

        if time.time() < message_timer_end:
            cv2.putText(frame, display_message, (50, 50), cv2.FONT_HERSHEY_SIMPLEX, 1, (0, 255, 0), 2)

        cv2.imshow('Sistema de Asistencia', frame)

        if cv2.waitKey(1) & 0xFF == ord('q'):
            break

    print("Cerrando...")
    input_queue.put(None)
    cap.release()
    cv2.destroyAllWindows()
    cv2.waitKey(1)


if __name__ == "__main__":
    mp_proc.freeze_support()
    iniciar_reconocimiento_y_asistencia()