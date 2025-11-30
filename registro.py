import cv2
import face_recognition
import pickle
import os

# --- CONFIGURACIÓN ---
DATABASE_FILE = "encodings.pickle"
ANGULOS_A_CAPTURAR = {
    "Frontal": "Mira al frente y presiona 's' (guardar)",
    "Izquierda": "Gira la cabeza a la IZQUIERDA y presiona 's'",
    "Derecha": "Gira la cabeza a la DERECHA y presiona 's'"
}


# BASE DE DATOS (pickle)
def cargar_base_de_datos():
    if os.path.exists(DATABASE_FILE):
        with open(DATABASE_FILE, 'rb') as f:
            return pickle.load(f)
    return {}


def guardar_base_de_datos(data):
    with open(DATABASE_FILE, 'wb') as f:
        pickle.dump(data, f)


# REGISTRO
def registrar_persona():
    base_de_datos = cargar_base_de_datos()

    nombre = input("Introduce el nombre COMPLETO del alumno a registrar: ").strip()
    if not nombre:
        print("Nombre no válido.")
        return

    # NÚMERO DE REGISTRO
    matricula = input("Introduce el NÚMERO DE REGISTRO (Matrícula): ").strip()
    if not matricula:
        matricula = "S/R" # Sin Registro si lo dejan vacío

    if nombre in base_de_datos:
        print(f"'{nombre}' ya existe. ¿Quieres SOBREESCRIBIR sus fotos? (s/n)")
        if input().lower() != 's':
            return

    # Diccionario
    base_de_datos[nombre] = {
        "id": matricula,
        "encodings": []
    }

    print(f"\nPreparando para registrar a: {nombre} (ID: {matricula})")
    cap = cv2.VideoCapture(0)
    if not cap.isOpened():
        print("Error: No se pudo abrir la cámara.")
        return

    for angulo, instruccion in ANGULOS_A_CAPTURAR.items():
        print(f"Instrucción: {instruccion}")
        capturado = False
        while not capturado:
            ret, frame = cap.read()
            if not ret: break

            frame_display = frame.copy()
            cv2.putText(frame_display, instruccion, (10, 30),
                        cv2.FONT_HERSHEY_SIMPLEX, 0.7, (0, 255, 0), 2)

            cv2.imshow('Registro Facial - Presiona "s" para guardar, "q" para salir', frame_display)

            key = cv2.waitKey(1) & 0xFF

            if key == ord('s'):
                frame_rgb = cv2.cvtColor(frame, cv2.COLOR_BGR2RGB)
                cajas = face_recognition.face_locations(frame_rgb, model='hog')

                if len(cajas) == 1:
                    encoding = face_recognition.face_encodings(frame_rgb, cajas)[0]
                    # Guardamos en la nueva estructura dentro de la lista 'encodings'
                    base_de_datos[nombre]["encodings"].append(encoding)
                    print(f"¡Captura de ángulo '{angulo}' para '{nombre}' guardada!")
                    capturado = True
                elif len(cajas) > 1:
                    print("Error: Se detectó más de una cara.")
                else:
                    print("Error: No se detectó ninguna cara.")

            elif key == ord('q'):
                print("Registro cancelado.")
                cap.release()
                cv2.destroyAllWindows()
                return

    guardar_base_de_datos(base_de_datos)
    print(f"\n¡Éxito! {nombre} ha sido registrado con {len(base_de_datos[nombre]['encodings'])} ángulos.")

    cap.release()
    cv2.destroyAllWindows()


if __name__ == "__main__":
    registrar_persona()