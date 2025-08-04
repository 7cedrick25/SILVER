
import streamlit as st
import pandas as pd
import os
import json
from datetime import date, datetime
from io import BytesIO
import xlsxwriter

USERS_FILE = "usuarios.json"
DATA_FILE = "registro_consumo.xlsx"

def cargar_usuarios():
    if os.path.exists(USERS_FILE):
        with open(USERS_FILE, "r") as f:
            return json.load(f)
    else:
        return {
            "admin": {"password": "1234", "role": "admin"},
        }

def guardar_usuarios(users):
    with open(USERS_FILE, "w") as f:
        json.dump(users, f)

def registrar_usuario(usuarios):
    st.subheader("🧾 Registro de nuevo usuario")
    nuevo_user = st.text_input("Nuevo nombre de usuario", key="registro_nombre")
    nueva_pass = st.text_input("Nueva contraseña", type="password", key="registro_contraseña")
    if st.button("Registrar usuario", key="registro_btn"):
        if nuevo_user in usuarios:
            st.warning("⚠️ Ese nombre de usuario ya existe.")
        elif nuevo_user == "" or nueva_pass == "":
            st.warning("❗ Debes completar ambos campos.")
        else:
            usuarios[nuevo_user] = {"password": nueva_pass, "role": "usuario"}
            guardar_usuarios(usuarios)
            st.success(f"✅ Usuario '{nuevo_user}' registrado con éxito.")

def cambiar_contrasenas_admin(usuarios):
    st.subheader("🔑 Cambiar contraseñas de usuarios")
    for user in usuarios:
        nueva = st.text_input(f"Nueva contraseña para '{user}'", type="password", key=f"cambio_{user}")
        if st.button(f"Actualizar '{user}'", key=f"btn_{user}"):
            usuarios[user]["password"] = nueva
            guardar_usuarios(usuarios)
            st.success(f"✅ Contraseña de '{user}' actualizada.")

def login(usuarios):
    st.title("🔐 Ingreso de Usuario")
    username = st.text_input("Usuario")
    password = st.text_input("Contraseña", type="password")
    if st.button("Ingresar"):
        if username in usuarios and usuarios[username]["password"] == password:
            st.session_state["logged_in"] = True
            st.session_state["user"] = username
            st.session_state["role"] = usuarios[username]["role"]
        else:
            st.error("❌ Usuario o contraseña incorrectos")

def guardar_datos(data):
    df = pd.DataFrame([data])
    if os.path.exists(DATA_FILE):
        existing_df = pd.read_excel(DATA_FILE)
        df = pd.concat([existing_df, df], ignore_index=True)
    df.to_excel(DATA_FILE, index=False)

def mostrar_datos_admin():
    st.subheader("📊 Datos registrados")
    if os.path.exists(DATA_FILE):
        df = pd.read_excel(DATA_FILE)
        st.dataframe(df)

        output = BytesIO()
        with pd.ExcelWriter(output, engine='xlsxwriter') as writer:
            df.to_excel(writer, index=False, sheet_name='Consumo')
        output.seek(0)

        st.download_button(
            label="📥 Descargar Excel",
            data=output,
            file_name="registro_consumo.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )

def app_formulario():
    st.markdown('<h1 style="color:gold;">📋 Registro de Consumo</h1>', unsafe_allow_html=True)

    if "form_data" not in st.session_state:
        st.session_state.form_data = {}

    fecha = st.date_input("Fecha", value=date.today(), key="fecha")
    maestro = st.text_input("Nombre del maestro", key="maestro")
    labor = st.text_input("Labor realizada", key="labor")
    guardia = st.radio("Guardia", ["Día", "Noche"], key="guardia")
    numero_disparos = st.number_input("Número de disparos", min_value=0, step=1, key="numero_disparos")

    fulminantes = st.number_input("Fulminantes (Unid.)", min_value=0, key="fulminantes")
    dinamita = st.number_input("Dinamita (Unid.)", min_value=0, key="dinamita")
    emulnor = st.number_input("Emulnor (Unid.)", min_value=0, key="emulnor")
    mecha = st.number_input("Mecha de seguridad (m)", min_value=0.0, key="mecha")
    nitrato = st.number_input("Nitrato (kg)", min_value=0.0, key="nitrato")
    petroleo = st.number_input("Petróleo (GL)", min_value=0.0, key="petroleo")

    st.markdown("**¿En qué se gastó el petróleo? (Máx. 2 opciones)**")
    opciones = ["COMPRESORA", "SCOOP", "VOLADURA", "CAMION", "CAMIONETA"]
    seleccion = []
    for op in opciones:
        if st.checkbox(op, key=f"check_{op}"):
            seleccion.append(op)

    if len(seleccion) > 2:
        st.error("❗ Solo puedes seleccionar hasta 2 opciones de uso del petróleo.")

    observaciones = st.text_area("Observaciones", key="observaciones")

    if "guardar_pendiente" not in st.session_state:
        st.session_state["guardar_pendiente"] = False

    if st.button("Guardar", key="btn_guardar"):
        if not maestro.strip() or not labor.strip():
            st.error("❗ Por favor, completa todos los campos obligatorios: 'Nombre del maestro' y 'Labor realizada'.")
        elif len(seleccion) > 2:
            st.error("❗ Corrige la selección de usos del petróleo antes de guardar.")
        else:
            st.session_state["guardar_pendiente"] = True

    if st.session_state["guardar_pendiente"]:
        st.warning("⚠️ ¿Estás seguro de guardar definitivamente?")
        confirmar = st.checkbox("Sí, deseo guardar los datos", key="confirm_guardar")
        if confirmar:
            datos = {
                "Fecha_registro": datetime.now().strftime("%Y-%m-%d"),
                "Hora_registro": datetime.now().strftime("%H:%M:%S"),
                "Fecha": fecha,
                "Maestro": maestro,
                "Labor": labor,
                "Guardia": guardia,
                "Numero_disparos": numero_disparos,
                "Fulminantes_Unid": fulminantes,
                "Dinamita_Unid": dinamita,
                "Emulnor_Unid": emulnor,
                "Mecha_m": mecha,
                "Nitrato_kg": nitrato,
                "Petroleo_GL": petroleo,
                "Usos_petroleo": ", ".join(seleccion),
                "Observaciones": observaciones,
                "Usuario": st.session_state.get("user", "")
            }
            guardar_datos(datos)
            st.success("✅ Datos guardados correctamente.")
            # Limpiar todos los campos
            for k in list(st.session_state.keys()):
                if k.startswith("check_") or k in [
                    "fecha", "maestro", "labor", "guardia", "numero_disparos",
                    "fulminantes", "dinamita", "emulnor", "mecha", "nitrato", "petroleo",
                    "observaciones", "confirm_guardar"
                ]:
                    del st.session_state[k]
            st.session_state["guardar_pendiente"] = False

def menu_admin(usuarios):
    st.sidebar.subheader("⚙️ Panel de Administración")
    opcion = st.sidebar.radio("Opciones:", ["Registrar consumo", "Ver datos", "Registrar usuario", "Cambiar contraseñas"])
    if opcion == "Registrar consumo":
        app_formulario()
    elif opcion == "Ver datos":
        mostrar_datos_admin()
    elif opcion == "Registrar usuario":
        registrar_usuario(usuarios)
    elif opcion == "Cambiar contraseñas":
        cambiar_contrasenas_admin(usuarios)

def main():
    usuarios = cargar_usuarios()
    if "logged_in" not in st.session_state:
        login(usuarios)
    elif st.session_state["logged_in"]:
        st.sidebar.markdown(f"👤 Usuario: **{st.session_state['user']}**")
        st.sidebar.markdown(f"🔑 Rol: **{st.session_state['role']}**")

        if st.session_state["role"] == "admin":
            menu_admin(usuarios)
        else:
            app_formulario()

if __name__ == "__main__":
    main()
