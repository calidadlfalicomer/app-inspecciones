import streamlit as st
import datetime
import pandas as pd
from sqlalchemy import create_engine, text
import uuid
import time
import re
import io

# --- 1. CONEXIÓN A LA BASE DE DATOS ---
db_url = "postgresql+psycopg2://postgres.gejkgyqrnmetjdguekvt:Alicomer2027%23@aws-0-us-west-2.pooler.supabase.com:5432/postgres"

# --- FUNCIONES AUXILIARES PARA PLANTILLAS EXCEL ---
def generar_excel_bytes(df_ejemplo):
    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine='openpyxl') as writer:
        df_ejemplo.to_excel(writer, index=False, sheet_name='Plantilla')
    return buffer.getvalue()

COLUMNAS_PREGUNTAS_HIGIENE = [
    "1_Manos_Limpias", "2_Pelo_Tomado_y_Cofia", "3_Uñas_Cortas_y_Sin_Esmalte",
    "4_Sin_Heridas_Ni_Cortes", "5_Uniforme_Limpio_y_Buen_Estado",
    "6_Lentes_Opticos_Buen_Estado", "7_Sin_Maquillaje_Barba_Pestañas",
    "8_Celular_Parlante_y/o_Audifonos", "9_Joyas_y_Accesorios",
    "10_Buen_Estado_Salud", "11_Consumo_de_Alimentos_y_bebidas"
]

# --- 2. MEMORIA DE SESIÓN ---
if 'autenticado' not in st.session_state:
    st.session_state['autenticado'] = False
if 'monitor_activo' not in st.session_state:
    st.session_state['monitor_activo'] = None
if 'planta_activa' not in st.session_state:
    st.session_state['planta_activa'] = None
if 'id_actual' not in st.session_state:
    st.session_state['id_actual'] = str(uuid.uuid4())
if 'llave_reinicio' not in st.session_state:
    st.session_state['llave_reinicio'] = 0

# --- 3. MENÚ LATERAL ---
st.sidebar.title("Sistema de Gestión")
menu = st.sidebar.radio(
    "Navegación:",
    ["📝 Formularios Operativos", "✅ Verificación Jefatura", "⚙️ Mantenedor de Personal"],
    key="menu_principal"
)


# ==========================================
# PANTALLA 1: MANTENEDOR DE PERSONAL Y MIGRACIÓN
# ==========================================
if menu == "⚙️ Mantenedor de Personal":
    st.title("⚙️ Mantenedor de Personal")

    st.info("⚠️ Acceso restringido a Jefatura de Calidad Corporativa.")
    admin_pass = st.text_input("Ingrese contraseña de administrador:", type="password")

    if admin_pass == "Calidad2026":
        st.success("Acceso concedido.")
        st.divider()

        st.subheader("Opción 1: Carga Masiva (Excel)")
        st.write("Sube la nómina oficial. **Debe contener 4 columnas exactas: Planta, Rol, Nombre, PIN**")
        st.write("*(Tip: Si un monitor revisa más de una instalación, ponle la palabra **AMBAS** en su Planta)*")
        archivo_subido = st.file_uploader("Cargar archivo Excel", type=["xlsx"])

        if archivo_subido is not None:
            try:
                df_personal = pd.read_excel(archivo_subido)
                if 'Nombre' in df_personal.columns:
                    df_personal['Nombre'] = df_personal['Nombre'].astype(str).str.upper().str.strip()

                st.dataframe(df_personal)

                if st.button("Reemplazar Base de Datos"):
                    engine = create_engine(db_url)
                    df_personal.to_sql('maestro_personal', engine, if_exists='replace', index=False)
                    st.cache_data.clear()
                    st.success("✅ ¡Base de datos reemplazada con éxito! Ahora es Multi-Planta y en MAYÚSCULAS.")
            except Exception as e:
                st.error(f"Error al procesar el archivo: {e}")

        st.divider()

        st.subheader("Opción 2: Migración de Historial (Desde AppSheet)")
        st.warning("⚠️ Asegúrate de haber agregado la columna 'Planta' a tu Excel antiguo antes de subirlo.")
        archivo_historico = st.file_uploader("Cargar Historial Excel (AppSheet)", type=["xlsx", "xls"], key="hist")

        if archivo_historico is not None:
            if st.button("Procesar y Migrar Datos", type="primary"):
                try:
                    df_hist = pd.read_excel(archivo_historico)

                    if 'Planta' not in df_hist.columns:
                        st.error("❌ El Excel no tiene la columna 'Planta'. Agrégala e inténtalo de nuevo.")
                    else:
                        with st.spinner("Traduciendo formato AppSheet a BD Relacional..."):
                            df_hist['nuevo_id_uuid'] = [str(uuid.uuid4()) for _ in range(len(df_hist))]

                            df_cab = pd.DataFrame()
                            df_cab['id_registro'] = df_hist['nuevo_id_uuid']
                            df_cab['planta'] = df_hist['Planta']
                            df_cab['fecha_hora'] = pd.to_datetime(df_hist['Fecha_y_Hora']).astype(str)
                            df_cab['monitor'] = df_hist['Monitor'].astype(str).str.strip().str.upper()
                            df_cab['trabajador_evaluado'] = df_hist['Trabajador_Evaluado'].astype(str).str.strip().str.upper()
                            df_cab['turno_final'] = df_hist['Turno_Final'].astype(str)
                            df_cab['area'] = df_hist['Area'].astype(str).str.strip().str.upper()

                            nombres_db = {
                                "1": "1_Manos_Limpias", "2": "2_Pelo_Tomado_y_Cofia",
                                "3": "3_Uñas_Cortas_y_Sin_Esmalte", "4": "4_Sin_Heridas_Ni_Cortes",
                                "5": "5_Uniforme_Limpio_y_Buen_Estado", "6": "6_Lentes_Opticos_Buen_Estado",
                                "7": "7_Sin_Maquillaje_Barba_Pestañas", "8": "8_Celular_Parlante_y/o_Audifonos",
                                "9": "9_Joyas_y_Accesorios", "10": "10_Buen_Estado_Salud",
                                "11": "11_Consumo_de_Alimentos_y_bebidas"
                            }

                            mapa_preguntas_inteligente = {}
                            for col in df_hist.columns:
                                match = re.match(r'^(\d+)', str(col).strip())
                                if match:
                                    numero_pregunta = match.group(1)
                                    if numero_pregunta in nombres_db:
                                        mapa_preguntas_inteligente[col] = nombres_db[numero_pregunta]

                            detalles = []
                            for idx, row in df_hist.iterrows():
                                id_reg = row['nuevo_id_uuid']
                                accion_gen = str(row.get('Accion_Correctiva', 'Ninguna'))
                                if accion_gen.strip().lower() in ['nan', 'none', '']:
                                    accion_gen = 'Ninguna'

                                for col_excel, param_db in mapa_preguntas_inteligente.items():
                                    if col_excel in row:
                                        evaluacion = str(row[col_excel]).strip().upper()
                                        if evaluacion not in ['CUMPLE', 'NO CUMPLE', 'NO APLICA']:
                                            evaluacion = 'CUMPLE'

                                        acc = accion_gen if evaluacion == 'NO CUMPLE' else 'Ninguna'
                                        detalles.append({
                                            'id_registro': id_reg,
                                            'parametro': param_db,
                                            'evaluacion': evaluacion,
                                            'accion_correctiva': acc
                                        })

                            df_det = pd.DataFrame(detalles)
                            engine = create_engine(db_url)
                            df_cab.to_sql('inspecciones_cabecera_v2', engine, if_exists='append', index=False)
                            df_det.to_sql('inspecciones_detalle_v2', engine, if_exists='append', index=False)

                            st.cache_data.clear()
                            st.success(f"✅ ¡Magnífico! Se migró el historial de {len(df_cab)} inspecciones a la nube.")

                except Exception as e:
                    st.error(f"❌ Ocurrió un error en la traducción: {e}")

        st.divider()

        st.subheader("Opción 3: Agregar Personal Manualmente")
        st.write("Agrega a un solo trabajador o monitor sin usar Excel.")

        with st.form("form_nuevo_personal"):
            col_m1, col_m2 = st.columns(2)
            with col_m1:
                nuevo_nombre = st.text_input("Nombre y Apellido*")
                nuevo_rol = st.selectbox("Rol*", ["Trabajador", "Monitor"])
            with col_m2:
                nueva_planta = st.selectbox("Planta*", ["La Florida", "Quilicura", "AMBAS"])
                nuevo_pin = st.text_input("PIN numérico (Solo para Monitores)", type="password")

            submit_manual = st.form_submit_button("Guardar en Base de Datos")

            if submit_manual:
                if len(nuevo_nombre.strip().split()) < 2:
                    st.error("⚠️ Operación rechazada: Debe ingresar Nombre y Apellido (al menos dos palabras).")
                elif nuevo_rol == "Monitor" and nuevo_pin.strip() == "":
                    st.error("⚠️ Si es Monitor, debe asignarle un PIN para que pueda iniciar sesión.")
                else:
                    nuevo_registro = pd.DataFrame([{
                        'Planta': nueva_planta,
                        'Rol': nuevo_rol,
                        'Nombre': nuevo_nombre.strip().upper(),
                        'PIN': nuevo_pin.strip() if nuevo_rol == "Monitor" else None
                    }])
                    try:
                        engine = create_engine(db_url)
                        nuevo_registro.to_sql('maestro_personal', engine, if_exists='append', index=False)
                        st.cache_data.clear()
                        st.success(f"✅ {nuevo_nombre.upper()} agregado correctamente como {nuevo_rol}.")
                    except Exception as e:
                        st.error(f"❌ Error al guardar: {e}")

        st.divider()

        st.subheader("Opción 4: Revocar Acceso a Monitores")
        try:
            engine = create_engine(db_url)
            df_monitores = pd.read_sql(
                """SELECT * FROM maestro_personal WHERE "Rol" = 'Monitor' ORDER BY "Nombre" """,
                engine
            )

            if not df_monitores.empty:
                opciones_eliminar = df_monitores['Nombre'] + " (" + df_monitores['Planta'] + ")"
                dict_eliminar = dict(zip(opciones_eliminar, df_monitores['Nombre']))

                usuario_a_eliminar = st.selectbox(
                    "Seleccione el monitor a dar de baja:",
                    opciones_eliminar.tolist(),
                    index=None,
                    placeholder="--- Busque y elija un monitor ---"
                )

                if usuario_a_eliminar:
                    nombre_real_borrar = dict_eliminar[usuario_a_eliminar]
                    st.warning(f"⚠️ ¿Estás seguro de eliminar al monitor **{nombre_real_borrar}**? Perderá su acceso.")

                    if st.button("🗑️ Revocar Acceso", type="primary"):
                        with engine.begin() as conn:
                            query = text("""DELETE FROM maestro_personal WHERE "Nombre" = :nombre AND "Rol" = 'Monitor'""")
                            conn.execute(query, {"nombre": nombre_real_borrar})
                        st.cache_data.clear()
                        st.success(f"✅ Acceso revocado correctamente para {nombre_real_borrar}.")
                        time.sleep(1.5)
                        st.rerun()
            else:
                st.info("No hay monitores registrados en la base de datos en este momento.")
        except Exception as e:
            st.error(f"Error al cargar la lista de monitores: {e}")

# ==========================================
# PANTALLA 2: FORMULARIOS OPERATIVOS (CENTRAL DE REGISTROS)
# ==========================================
elif menu == "📝 Formularios Operativos":

    @st.cache_data(ttl=60)
    def cargar_nombres_oficiales():
        try:
            engine = create_engine(db_url)
            df = pd.read_sql("SELECT * FROM maestro_personal", engine)
            mapeo_columnas = {}
            for col in df.columns:
                col_limpia = str(col).strip().lower()
                if col_limpia == 'planta':
                    mapeo_columnas[col] = 'Planta'
                elif col_limpia == 'rol':
                    mapeo_columnas[col] = 'Rol'
                elif col_limpia == 'nombre':
                    mapeo_columnas[col] = 'Nombre'
                elif col_limpia == 'pin':
                    mapeo_columnas[col] = 'PIN'
                else:
                    mapeo_columnas[col] = str(col).strip()
            df = df.rename(columns=mapeo_columnas)
            return df
        except Exception as e:
            st.error(f"🚨 ERROR AL CARGAR BD: {e}")
            return pd.DataFrame()

    df_personal = cargar_nombres_oficiales()

    if not st.session_state['autenticado']:
        st.title("🔒 Acceso de Monitores")
        st.write("Ingrese sus credenciales para iniciar una inspección.")

        if df_personal.empty or 'PIN' not in df_personal.columns or 'Planta' not in df_personal.columns:
            st.warning("⚠️ El sistema no está configurado aún. Vaya al Mantenedor y suba el Excel.")
        else:
            plantas_unicas = [p.title() for p in df_personal['Planta'].dropna().unique() if p.upper() != 'AMBAS']
            plantas_unicas = list(set(plantas_unicas))
            planta_login = st.selectbox(
                "🏢 1. Seleccione la Planta donde se encuentra:",
                plantas_unicas,
                index=None,
                placeholder="--- Elija la planta ---"
            )

            if planta_login:
                monitores_db = df_personal[df_personal['Rol'] == 'Monitor']
                monitores_filtrados = monitores_db[
                    (monitores_db['Planta'].str.upper() == planta_login.upper()) |
                    (monitores_db['Planta'].str.upper() == 'AMBAS')
                ]
                lista_monitores = monitores_filtrados['Nombre'].str.strip().drop_duplicates().sort_values().tolist()
                usuario_intento = st.selectbox(
                    "👤 2. Seleccione su usuario:",
                    lista_monitores,
                    index=None,
                    placeholder="--- Elija su nombre ---"
                )
                pin_intento = st.text_input("🔑 3. Ingrese su PIN numérico:", type="password")

                if st.button("Ingresar", type="primary"):
                    if usuario_intento is None:
                        st.error("Seleccione un usuario.")
                    else:
                        fila_monitor = monitores_filtrados[monitores_filtrados['Nombre'] == usuario_intento].iloc[0]
                        pin_real = fila_monitor['PIN']
                        planta_db = fila_monitor['Planta']

                        pin_real_str = str(pin_real).strip()
                        if pin_real_str.endswith('.0'):
                            pin_real_str = pin_real_str[:-2]

                        if str(pin_intento).strip() == pin_real_str:
                            st.session_state['autenticado'] = True
                            st.session_state['monitor_activo'] = usuario_intento
                            if str(planta_db).strip().upper() == "AMBAS":
                                st.session_state['planta_activa'] = planta_login
                            else:
                                st.session_state['planta_activa'] = str(planta_db).strip()
                            st.rerun()
                        else:
                            st.error("❌ PIN incorrecto.")

    else:
        st.sidebar.divider()
        st.sidebar.success(f"👤 Conectado: {st.session_state['monitor_activo']}")
        if st.sidebar.button("Cerrar Sesión"):
            st.session_state['autenticado'] = False
            st.session_state['monitor_activo'] = None
            st.session_state['planta_activa'] = None
            st.rerun()

        st.sidebar.divider()
        formulario_elegido = st.sidebar.radio(
            "📋 SELECCIONE CHECKLIST:",
            ["1. Higiene Personal (R.P-15.02)", "2. Limpieza Planta (R.P-20.05)"]
        )

        if formulario_elegido == "1. Higiene Personal (R.P-15.02)":
            st.title("Checklist de Higiene R.P-15.02")
            ahora_chile = pd.Timestamp.now(tz='America/Santiago')

            col1, col2 = st.columns(2)
            with col1:
                st.text_input("Fecha", ahora_chile.strftime("%d-%m-%Y"), disabled=True, key=f"f_{st.session_state['llave_reinicio']}")
            with col2:
                st.text_input("Hora de apertura", ahora_chile.strftime("%H:%M"), disabled=True, key=f"h_{st.session_state['llave_reinicio']}")

            col_p, col_m, col_t = st.columns([1, 1.5, 1.5])
            es_multiplanta = st.session_state['planta_activa'].upper() == "AMBAS"
            with col_p:
                if es_multiplanta:
                    plantas_reales = df_personal[df_personal['Planta'].str.upper() != 'AMBAS']['Planta'].dropna().unique().tolist()
                    planta_final = st.selectbox(
                        "Planta*",
                        plantas_reales,
                        index=None,
                        placeholder="-- Elija --",
                        key=f"sel_p_{st.session_state['llave_reinicio']}"
                    )
                else:
                    planta_final = st.session_state['planta_activa']
                    st.text_input("Planta*", planta_final, disabled=True)

            if planta_final:
                trabajadores_planta = df_personal[
                    (df_personal['Rol'] == 'Trabajador') &
                    (df_personal['Planta'].str.upper() == str(planta_final).upper())
                ]
                lista_trabajadores = trabajadores_planta['Nombre'].str.strip().drop_duplicates().sort_values().tolist()
            else:
                lista_trabajadores = []

            with col_m:
                monitor = st.text_input("Monitor*", st.session_state['monitor_activo'], disabled=True)
            with col_t:
                trabajador = st.selectbox(
                    "Trabajador Evaluado*",
                    lista_trabajadores,
                    index=None,
                    placeholder="--- Seleccione Trabajador ---",
                    key=f"sel_t_{st.session_state['llave_reinicio']}"
                )

            if planta_final:
                with st.expander("➕ ¿Falta personal? Agregar nuevo trabajador a la lista"):
                    col_n1, col_n2 = st.columns(2)
                    with col_n1:
                        nuevo_nombre_rapido = st.text_input("Nombre:")
                    with col_n2:
                        nuevo_apellido_rapido = st.text_input("Apellido:")

                    if st.button("Guardar y Actualizar Lista", type="secondary"):
                        if nuevo_nombre_rapido.strip() != "" and nuevo_apellido_rapido.strip() != "":
                            nombre_completo_rapido = f"{nuevo_nombre_rapido.strip()} {nuevo_apellido_rapido.strip()}".upper()
                            nuevo_registro = pd.DataFrame([{
                                'Planta': str(planta_final).title(),
                                'Rol': 'Trabajador',
                                'Nombre': nombre_completo_rapido,
                                'PIN': None
                            }])
                            try:
                                engine = create_engine(db_url)
                                nuevo_registro.to_sql('maestro_personal', engine, if_exists='append', index=False)
                                st.cache_data.clear()
                                st.success(f"✅ {nombre_completo_rapido} agregado. Actualizando...")
                                time.sleep(1)
                                st.rerun()
                            except Exception as e:
                                st.error(f"❌ Error al agregar: {e}")
                        else:
                            st.warning("⚠️ Debe ingresar Nombre y Apellido.")

            st.write("Turno*")
            col_t1, col_t2 = st.columns(2)
            with col_t1:
                turno_letra = st.radio("Turno Letra*", ["A", "B", "C"], horizontal=True, label_visibility="collapsed")
            with col_t2:
                turno_numero = st.radio("Turno Numero*", ["1", "2", "3"], horizontal=True, label_visibility="collapsed")
            area = st.radio(
                "Área*",
                ["Bodega MMPP", "Masas", "Corte", "Horno", "Envasado", "Aseo", "Dosis", "Jefatura", "Sala de lavado"],
                horizontal=True
            )

            st.divider()
            st.subheader("Evaluación de Parámetros")
            lista_acciones = [
                "1- Completar uniforme, cambiar", "2- Cortar, limpiar uñas, eliminar barniz",
                "3- Retirar, guardar joyas y/o accesorios", "4- Repetir lavado de manos y/o hábitos de higiene",
                "5- No ingresa a planta", "6- Se entrega mascarilla, enfermo",
                "7- Se entrega parche y guante para cubrir herida", "8- Afeitarse",
                "9- Quitar maquillaje", "10- Retirar alimento", "11- Capacitar"
            ]

            respuestas = {}
            acciones_seleccionadas = {}
            preguntas = COLUMNAS_PREGUNTAS_HIGIENE

            for i, pregunta in enumerate(preguntas, 1):
                if i == 6:
                    resp = st.radio(
                        f"{pregunta}*",
                        ["CUMPLE", "NO CUMPLE", "NO APLICA"],
                        horizontal=True,
                        index=2,
                        key=f"q{i}_{st.session_state['llave_reinicio']}"
                    )
                else:
                    resp = st.radio(
                        f"{pregunta}*",
                        ["CUMPLE", "NO CUMPLE"],
                        horizontal=True,
                        key=f"q{i}_{st.session_state['llave_reinicio']}"
                    )
                respuestas[f"q{i}"] = resp

                if resp == "NO CUMPLE":
                    acc = st.selectbox(
                        f"⚠️ Justifique la acción correctiva para el punto {i}:",
                        lista_acciones,
                        index=None,
                        placeholder="--- Elija una acción obligatoria ---",
                        key=f"acc_{i}_{st.session_state['llave_reinicio']}"
                    )
                    acciones_seleccionadas[f"q{i}"] = acc
                st.write("---")

            if st.button("Guardar Inspección", type="primary", key="btn_guardar"):
                if planta_final is None or trabajador is None or (None in acciones_seleccionadas.values()):
                    st.error("⚠️ Faltan datos o acciones correctivas por completar.")
                else:
                    turno_final = f"{turno_letra}{turno_numero}"
                    momento_exacto_guardado = pd.Timestamp.now(tz='America/Santiago').strftime("%Y-%m-%d %H:%M:%S")
                    nuevo_id = st.session_state['id_actual']

                    nuevo_registro_cabecera = pd.DataFrame([{
                        'id_registro': nuevo_id,
                        'planta': planta_final,
                        'fecha_hora': momento_exacto_guardado,
                        'monitor': monitor,
                        'trabajador_evaluado': trabajador,
                        'turno_final': turno_final,
                        'area': area
                    }])

                    detalles_lista = []
                    for i, pregunta in enumerate(preguntas, 1):
                        llave_pregunta = f"q{i}"
                        evaluacion_actual = respuestas[llave_pregunta]
                        accion = acciones_seleccionadas.get(llave_pregunta, "Ninguna")
                        detalles_lista.append({
                            'id_registro': nuevo_id,
                            'parametro': pregunta,
                            'evaluacion': evaluacion_actual,
                            'accion_correctiva': accion
                        })

                    df_detalles = pd.DataFrame(detalles_lista)
                    try:
                        with st.spinner("Guardando registro en la nube..."):
                            engine = create_engine(db_url)
                            nuevo_registro_cabecera.to_sql('inspecciones_cabecera_v2', engine, if_exists='append', index=False)
                            df_detalles.to_sql('inspecciones_detalle_v2', engine, if_exists='append', index=False)
                        st.success("✅ ¡Registro guardado exitosamente!")
                        st.session_state['id_actual'] = str(uuid.uuid4())
                        st.session_state['llave_reinicio'] += 1
                        time.sleep(1.5)
                        st.rerun()
                    except Exception as e:
                        if "UniqueViolation" not in str(e):
                            st.error(f"❌ Error al guardar en la base de datos: {e}")

        elif formulario_elegido == "2. Limpieza Planta (R.P-20.05)":
            st.title("Check Limpieza y Sanitización (R.P-20.05)")
            diccionario_limpieza = {
                "Masas": {
                    "Diario": ["Mesones", "Cuchillos y Raspas", "Balanzas"],
                    "Semanal": ["Pisos", "Muros", "Revolvedora", "Basurero"],
                    "Quincenal": ["Cámara"],
                    "Mensual": ["Cableado y Tubos PVC"],
                    "Semestral": ["Techos"]
                },
                "Corte": {
                    "Diario": ["Pisos", "Mesones", "Cuchillos y Raspas", "Balanzas"],
                    "Semanal": ["Muros", "Cableado y Tubos PVC", "Chabatera", "Ovilladora", "Basurero"],
                    "Semestral": ["Techos"]
                },
                "Horno": {
                    "Diario": ["Pisos", "Mesones", "Cuchillos"],
                    "Semanal": ["Muros", "Cableado y Tubos PVC", "Tunel / Abatidor", "Basurero"],
                    "Mensual": ["Hornos"],
                    "Semestral": ["Techo"]
                },
                "Envases": {
                    "Diario": ["Pisos", "Mesones", "Balanzas"],
                    "Semanal": ["Muros", "Cableado y Tubos PVC", "Basurero"],
                    "Semestral": ["Techos"]
                },
                "Dosificado": {
                    "Diario": ["Pisos", "Mesones", "Balanzas"],
                    "Semanal": ["Muros", "Cableado y Tubos PVC", "Basurero"],
                    "Semestral": ["Techos"]
                },
                "Bodega": {"Diario": ["Pisos"], "Semanal": ["Muros"]},
                "Cámara despacho": {
                    "Diario": ["Pisos"],
                    "Semanal": ["Muros", "Lamas", "Basurero"],
                    "Quincenal": ["Traspaleta"]
                },
                "Baños": {"Diario": ["Mujer", "Hombre"]},
                "Comedor": {"Diario": ["Comedor"]},
                "Area externa": {"Diario": ["Pasillo Entrada", "Calle Exterior Planta", "Sector Merma"]}
            }

            ahora_chile = pd.Timestamp.now(tz='America/Santiago')
            col1, col2 = st.columns(2)
            with col1:
                st.text_input("Fecha", ahora_chile.strftime("%d-%m-%Y"), disabled=True, key=f"f_limp_{st.session_state['llave_reinicio']}")
                es_multiplanta = st.session_state['planta_activa'].upper() == "AMBAS"
                if es_multiplanta:
                    plantas_reales = df_personal[df_personal['Planta'].str.upper() != 'AMBAS']['Planta'].dropna().unique().tolist()
                    planta_final_limpieza = st.selectbox(
                        "Planta*",
                        plantas_reales,
                        index=None,
                        placeholder="-- Elija --",
                        key=f"p_limp_{st.session_state['llave_reinicio']}"
                    )
                else:
                    planta_final_limpieza = st.session_state['planta_activa']
                    st.text_input("Planta*", planta_final_limpieza, disabled=True, key=f"p_limp_fijo_{st.session_state['llave_reinicio']}")
                sector_sel = st.selectbox(
                    "1. Sector a Inspeccionar*",
                    list(diccionario_limpieza.keys()),
                    index=None,
                    placeholder="Elija el sector...",
                    key=f"sec_{st.session_state['llave_reinicio']}"
                )

            with col2:
                st.text_input("Hora de apertura", ahora_chile.strftime("%H:%M"), disabled=True, key=f"h_limp_{st.session_state['llave_reinicio']}")
                st.text_input("Monitor*", st.session_state['monitor_activo'], disabled=True, key=f"mon_limp_{st.session_state['llave_reinicio']}")
                if sector_sel:
                    frecuencias_disponibles = list(diccionario_limpieza[sector_sel].keys())
                    frecuencia_sel = st.selectbox(
                        "2. Frecuencia (Tipo de Limpieza)*",
                        frecuencias_disponibles,
                        index=None,
                        placeholder="Elija frecuencia...",
                        key=f"freq_{st.session_state['llave_reinicio']}"
                    )
                else:
                    frecuencia_sel = None

            if sector_sel and frecuencia_sel:
                st.divider()
                st.subheader(f"Equipos a auditar: {sector_sel} ({frecuencia_sel})")
                equipos_a_evaluar = diccionario_limpieza[sector_sel][frecuencia_sel]
                lista_acciones_limpieza = [
                    "1- Volver a limpiar y sanitizar", "2- Capacitar al personal asignado",
                    "3- Revisión de procedimiento/metodología", "4- Reforzar procedimiento eventual"
                ]
                respuestas_limpieza = {}
                acciones_limpieza = {}
                for i, equipo in enumerate(equipos_a_evaluar, 1):
                    st.markdown(f"**{i}. {equipo}**")
                    resp = st.radio(
                        f"Evaluación {equipo}",
                        ["CUMPLE", "NO CUMPLE"],
                        horizontal=True,
                        key=f"eq_{equipo}_{st.session_state['llave_reinicio']}"
                    )
                    respuestas_limpieza[equipo] = resp
                    if resp == "NO CUMPLE":
                        acc = st.selectbox(
                            f"⚠️ Acción correctiva para {equipo}:",
                            lista_acciones_limpieza,
                            index=None,
                            placeholder="--- Elija una acción obligatoria ---",
                            key=f"acclimp_{equipo}_{st.session_state['llave_reinicio']}"
                        )
                        acciones_limpieza[equipo] = acc
                    st.write("---")

                if st.button("Guardar Inspección de Limpieza", type="primary", key="btn_guardar_limp"):
                    if planta_final_limpieza is None or ("NO CUMPLE" in respuestas_limpieza.values() and None in acciones_limpieza.values()):
                        st.error("⚠️ Faltan datos o acciones correctivas.")
                    else:
                        momento_exacto_guardado = pd.Timestamp.now(tz='America/Santiago').strftime("%Y-%m-%d %H:%M:%S")
                        nuevo_id_limpieza = st.session_state['id_actual']
                        nuevo_registro_cabecera = pd.DataFrame([{
                            'id_registro': nuevo_id_limpieza,
                            'planta': planta_final_limpieza,
                            'fecha_hora': momento_exacto_guardado,
                            'monitor': st.session_state['monitor_activo'],
                            'sector': sector_sel,
                            'frecuencia': frecuencia_sel,
                            'estado_verificacion': 'Pendiente',
                            'verificado_por': None,
                            'fecha_verificacion': None
                        }])
                        detalles_lista = []
                        for equipo in equipos_a_evaluar:
                            detalles_lista.append({
                                'id_registro': nuevo_id_limpieza,
                                'equipo': equipo,
                                'evaluacion': respuestas_limpieza[equipo],
                                'accion_correctiva': acciones_limpieza.get(equipo, "Ninguna")
                            })
                        df_detalles = pd.DataFrame(detalles_lista)
                        try:
                            with st.spinner("Guardando registro en la nube..."):
                                engine = create_engine(db_url)
                                nuevo_registro_cabecera.to_sql('limpieza_cabecera', engine, if_exists='append', index=False)
                                df_detalles.to_sql('limpieza_detalle', engine, if_exists='append', index=False)
                            st.success("✅ ¡Registro guardado exitosamente!")
                            st.session_state['id_actual'] = str(uuid.uuid4())
                            st.session_state['llave_reinicio'] += 1
                            time.sleep(1.5)
                            st.rerun()
                        except Exception as e:
                            if "UniqueViolation" not in str(e):
                                st.error(f"❌ Error al guardar en la base de datos: {e}")

# ==========================================
# PANTALLA 3: VERIFICACIÓN JEFATURA (JERARQUÍA, ALERTAS Y CARGA HISTÓRICA)
# ==========================================
elif menu == "✅ Verificación Jefatura":
    st.title("✅ Panel de Jefatura (R.P-20.05 / R.P-15.02)")
    col_perfil, col_pass = st.columns(2)
    with col_perfil:
        perfil_seleccionado = st.selectbox(
            "👤 Seleccione su Perfil:",
            [
                "--- Seleccione ---",
                "Lissette Dinamarca (La Florida)",
                "Lilian Rojas (Quilicura)",
                "Claudia Llaña (Corporativo)"
            ]
        )
    with col_pass:
        admin_pass = st.text_input("Ingrese su contraseña:", type="password", key="pass_jefatura")

    if perfil_seleccionado != "--- Seleccione ---" and admin_pass == "Calidad2026":
        if "Lissette" in perfil_seleccionado:
            planta_permitida, nombre_firma = "La Florida", "Lissette Dinamarca"
        elif "Lilian" in perfil_seleccionado:
            planta_permitida, nombre_firma = "Quilicura", "Lilian Rojas"
        else:
            planta_permitida, nombre_firma = "TODAS", "Claudia Llaña"

        st.success(f"Bienvenida, {nombre_firma}. Viendo datos de: {planta_permitida}")
        st.divider()

        es_jefa_planta = planta_permitida in ["La Florida", "Quilicura"]
        if es_jefa_planta:
            tab1, tab2, tab3 = st.tabs([
                "🚨 Alertas de Frecuencia",
                "✍️ Registros Pendientes por Firmar",
                "📅 Carga de Fechas Anteriores"
            ])
        else:
            tab1, tab2 = st.tabs([
                "🚨 Alertas de Frecuencia",
                "✍️ Registros Pendientes por Firmar"
            ])
            tab3 = None

        with tab1:
            st.subheader("Estado actual de limpieza por sector")
            try:
                engine = create_engine(db_url)
                query_alertas = "SELECT planta, sector, frecuencia, fecha_hora FROM limpieza_cabecera"
                if planta_permitida != "TODAS":
                    query_alertas += f" WHERE planta = '{planta_permitida}'"
                df_cab = pd.read_sql(query_alertas, engine)
                if df_cab.empty:
                    st.info(f"Aún no hay registros de limpieza para {planta_permitida}.")
                else:
                    df_cab['fecha_hora_dt'] = pd.to_datetime(df_cab['fecha_hora'])
                    ultima_limpieza = df_cab.groupby(['planta', 'sector', 'frecuencia'])['fecha_hora_dt'].max().reset_index()
                    ahora = pd.Timestamp.now(tz='America/Santiago').tz_localize(None)
                    ultima_limpieza['dias_transcurridos'] = (ahora - ultima_limpieza['fecha_hora_dt']).dt.days
                    limites = {"Diario": 1, "Semanal": 7, "Quincenal": 15, "Mensual": 30, "Semestral": 180}

                    def estado_alerta(row):
                        limite = limites.get(row['frecuencia'], 999)
                        dias = row['dias_transcurridos']
                        if dias > limite:
                            return "🔴 Atrasado"
                        elif dias == limite or dias == (limite - 1):
                            return "🟡 Por vencer"
                        else:
                            return "🟢 Al día"

                    ultima_limpieza['Estado'] = ultima_limpieza.apply(estado_alerta, axis=1)
                    ultima_limpieza['Última Limpieza'] = ultima_limpieza['fecha_hora_dt'].dt.strftime('%Y-%m-%d %H:%M')
                    cols_mostrar = ['planta', 'sector', 'frecuencia', 'Última Limpieza', 'dias_transcurridos', 'Estado']
                    df_ordenado = ultima_limpieza[cols_mostrar].sort_values(
                        ['Estado', 'dias_transcurridos'],
                        ascending=[True, False]
                    )
                    st.dataframe(df_ordenado, use_container_width=True)
            except Exception as e:
                st.error(f"Error cargando alertas: {e}")

        with tab2:
            st.subheader(f"Bandeja de Entrada: {planta_permitida}")
            try:
                engine = create_engine(db_url)
                query_pendientes = "SELECT * FROM limpieza_cabecera WHERE (estado_verificacion = 'Pendiente' OR estado_verificacion IS NULL)"
                if planta_permitida != "TODAS":
                    query_pendientes += f" AND planta = '{planta_permitida}'"
                df_pendientes = pd.read_sql(query_pendientes, engine)
                if df_pendientes.empty:
                    st.success("🎉 ¡Todo al día! No hay registros pendientes de verificación en su bandeja.")
                else:
                    df_pendientes = df_pendientes.sort_values('fecha_hora', ascending=False)
                    st.dataframe(
                        df_pendientes[['fecha_hora', 'planta', 'monitor', 'sector', 'frecuencia']],
                        use_container_width=True
                    )
                    st.write("---")
                    st.write("**Revisar y Firmar Registro**")
                    opciones_revision = df_pendientes['id_registro'].tolist()
                    nombres_revision = df_pendientes['fecha_hora'] + " | " + df_pendientes['planta'] + " | " + df_pendientes['sector']
                    dict_revision = dict(zip(opciones_revision, nombres_revision))
                    registro_sel = st.selectbox(
                        "Seleccione el registro a firmar:",
                        opciones_revision,
                        format_func=lambda x: dict_revision[x],
                        index=None,
                        placeholder="--- Elija inspección ---"
                    )

                    if registro_sel:
                        df_det = pd.read_sql(
                            f"SELECT equipo, evaluacion, accion_correctiva FROM limpieza_detalle WHERE id_registro = '{registro_sel}'",
                            engine
                        )
                        st.write("Detalle levantado por el monitor:")

                        def highlight_no_cumple(val):
                            return 'background-color: #ff4b4b' if val == 'NO CUMPLE' else ''

                        st.dataframe(df_det.style.map(highlight_no_cumple, subset=['evaluacion']), use_container_width=True)
                        if st.button(f"✍️ Firmar como: {nombre_firma}", type="primary"):
                            momento_aprobacion = pd.Timestamp.now(tz='America/Santiago').strftime("%Y-%m-%d %H:%M:%S")
                            with engine.begin() as conn:
                                query = text("""
                                    UPDATE limpieza_cabecera
                                    SET estado_verificacion = 'Verificado',
                                        verificado_por = :firma,
                                        fecha_verificacion = :fecha
                                    WHERE id_registro = :id_reg
                                """)
                                conn.execute(query, {
                                    "firma": nombre_firma,
                                    "fecha": momento_aprobacion,
                                    "id_reg": registro_sel
                                })
                            st.success("✅ Registro verificado y firmado correctamente.")
                            time.sleep(1.5)
                            st.rerun()
            except Exception as e:
                st.error(f"Error cargando registros pendientes: {e}")

        # --- PESTAÑA EXCLUSIVA PARA JEFAS DE CALIDAD DE PLANTA ---
        if es_jefa_planta and tab3 is not None:
            with tab3:
                st.subheader(f"📅 Carga de Registros de Fechas Anteriores — Planta {planta_permitida}")
                st.info(f"Todos los registros que subas aquí se asignarán automáticamente a **{planta_permitida}**.")

                tipo_carga = st.radio(
                    "Seleccione el tipo de registro a cargar:",
                    ["1. Higiene Personal (R.P-15.02)", "2. Limpieza Planta (R.P-20.05)"],
                    horizontal=True,
                    key="tipo_carga_historica"
                )
                st.divider()

                # SUB-OPCIÓN A: CARGA HISTÓRICA HIGIENE
                if tipo_carga == "1. Higiene Personal (R.P-15.02)":
                    cols_higiene_req = (
                        ["Fecha_y_Hora", "Monitor", "Trabajador_Evaluado", "Turno_Final", "Area"]
                        + COLUMNAS_PREGUNTAS_HIGIENE
                        + ["Accion_Correctiva"]
                    )
                    ejemplo_hig = pd.DataFrame([{
                        "Fecha_y_Hora": "2026-11-28 08:30",
                        "Monitor": "JUAN PEREZ",
                        "Trabajador_Evaluado": "MARIA GONZALEZ",
                        "Turno_Final": "A1",
                        "Area": "MASAS",
                        "1_Manos_Limpias": "CUMPLE",
                        "2_Pelo_Tomado_y_Cofia": "CUMPLE",
                        "3_Uñas_Cortas_y_Sin_Esmalte": "CUMPLE",
                        "4_Sin_Heridas_Ni_Cortes": "CUMPLE",
                        "5_Uniforme_Limpio_y_Buen_Estado": "CUMPLE",
                        "6_Lentes_Opticos_Buen_Estado": "NO APLICA",
                        "7_Sin_Maquillaje_Barba_Pestañas": "NO CUMPLE",
                        "8_Celular_Parlante_y/o_Audifonos": "CUMPLE",
                        "9_Joyas_y_Accesorios": "CUMPLE",
                        "10_Buen_Estado_Salud": "CUMPLE",
                        "11_Consumo_de_Alimentos_y_bebidas": "CUMPLE",
                        "Accion_Correctiva": "9- Quitar maquillaje"
                    }])

                    st.download_button(
                        label="⬇️ Descargar Plantilla Excel — Higiene (R.P-15.02)",
                        data=generar_excel_bytes(ejemplo_hig),
                        file_name=f"Plantilla_Higiene_{planta_permitida.replace(' ', '_')}.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                    )

                    archivo_hig = st.file_uploader("Subir Excel completado (Higiene):", type=["xlsx"], key="up_hig_hist")

                    if archivo_hig is not None:
                        try:
                            df_in = pd.read_excel(archivo_hig)
                            df_in.columns = [str(c).strip() for c in df_in.columns]
                            faltantes = [c for c in cols_higiene_req if c not in df_in.columns]

                            if faltantes:
                                msg_falt = ", ".join(faltantes)
                                st.error(f"❌ El archivo no coincide con la plantilla. Faltan: {msg_falt}")
                            elif df_in.empty:
                                st.warning("⚠️ El archivo está vacío.")
                            else:
                                errores = []
                                ahora_chile = pd.Timestamp.now(tz='America/Santiago').tz_localize(None)
                                fechas_parseadas = pd.to_datetime(df_in['Fecha_y_Hora'], dayfirst=True, errors='coerce')

                                for idx, row in df_in.iterrows():
                                    f_num = idx + 2
                                    if pd.isna(fechas_parseadas.iloc[idx]):
                                        errores.append(f"Fila {f_num}: Fecha_y_Hora inválida.")
                                    elif fechas_parseadas.iloc[idx] > ahora_chile:
                                        errores.append(f"Fila {f_num}: La fecha no puede ser futura.")

                                    trab = str(row['Trabajador_Evaluado']).strip()
                                    if trab.lower() in ['nan', 'none', ''] or len(trab.split()) < 2:
                                        errores.append(f"Fila {f_num}: Trabajador_Evaluado debe tener Nombre y Apellido.")

                                    for campo_txt in ['Monitor', 'Turno_Final', 'Area']:
                                        val_txt = str(row[campo_txt]).strip()
                                        if val_txt.lower() in ['nan', 'none', '']:
                                            errores.append(f"Fila {f_num}: {campo_txt} no puede estar vacío.")

                                    tiene_no_cumple = False
                                    for p in COLUMNAS_PREGUNTAS_HIGIENE:
                                        ev = str(row[p]).strip().upper()
                                        if ev not in ['CUMPLE', 'NO CUMPLE', 'NO APLICA']:
                                            errores.append(f"Fila {f_num}: Valor inválido en {p}.")
                                        if ev == 'NO CUMPLE':
                                            tiene_no_cumple = True

                                    acc_val = str(row['Accion_Correctiva']).strip()
                                    if tiene_no_cumple and acc_val.lower() in ['nan', 'none', '', 'ninguna']:
                                        errores.append(f"Fila {f_num}: Falta especificar Accion_Correctiva.")

                                if errores:
                                    st.error("❌ Se encontraron errores en el Excel. Corrígelos antes de subir:")
                                    for err in errores[:25]:
                                        st.write(f"- {err}")
                                    if len(errores) > 25:
                                        st.write(f"... y {len(errores) - 25} errores más.")
                                else:
                                    st.success(f"✅ Validación perfecta: {len(df_in)} registros listos para {planta_permitida}.")
                                    st.dataframe(df_in.head(10), use_container_width=True)

                                    if st.button("🚀 Cargar Registros de Higiene a la Base de Datos", type="primary", key="btn_subir_hig_hist"):
                                        with st.spinner("Guardando registros históricos en Supabase..."):
                                            ids_uuid = [str(uuid.uuid4()) for _ in range(len(df_in))]
                                            df_cab = pd.DataFrame({
                                                'id_registro': ids_uuid,
                                                'planta': planta_permitida,
                                                'fecha_hora': fechas_parseadas.dt.strftime('%Y-%m-%d %H:%M:%S'),
                                                'monitor': df_in['Monitor'].astype(str).str.strip().str.upper(),
                                                'trabajador_evaluado': df_in['Trabajador_Evaluado'].astype(str).str.strip().str.upper(),
                                                'turno_final': df_in['Turno_Final'].astype(str).str.strip().str.upper(),
                                                'area': df_in['Area'].astype(str).str.strip().str.upper()
                                            })

                                            detalles = []
                                            for idx, row in df_in.iterrows():
                                                id_reg = ids_uuid[idx]
                                                acc_gen = str(row['Accion_Correctiva']).strip()
                                                if acc_gen.lower() in ['nan', 'none', '']:
                                                    acc_gen = 'Ninguna'
                                                for p in COLUMNAS_PREGUNTAS_HIGIENE:
                                                    ev = str(row[p]).strip().upper()
                                                    detalles.append({
                                                        'id_registro': id_reg,
                                                        'parametro': p,
                                                        'evaluacion': ev,
                                                        'accion_correctiva': acc_gen if ev == 'NO CUMPLE' else 'Ninguna'
                                                    })

                                            df_det = pd.DataFrame(detalles)
                                            engine = create_engine(db_url)
                                            df_cab.to_sql('inspecciones_cabecera_v2', engine, if_exists='append', index=False)
                                            df_det.to_sql('inspecciones_detalle_v2', engine, if_exists='append', index=False)
                                            st.cache_data.clear()
                                        st.success(f"🎉 ¡Listo! Se cargaron {len(df_cab)} inspecciones de higiene a {planta_permitida}.")
                        except Exception as e:
                            st.error(f"❌ Error al leer o cargar el archivo: {e}")

                # SUB-OPCIÓN B: CARGA HISTÓRICA LIMPIEZA
                else:
                    cols_limp_req = ["Fecha_y_Hora", "Monitor", "Sector", "Frecuencia", "Equipo", "Evaluacion", "Accion_Correctiva"]
                    ejemplo_limp = pd.DataFrame([
                        {
                            "Fecha_y_Hora": "2026-11-28 14:00",
                            "Monitor": "JUAN PEREZ",
                            "Sector": "Masas",
                            "Frecuencia": "Diario",
                            "Equipo": "Mesones",
                            "Evaluacion": "CUMPLE",
                            "Accion_Correctiva": "Ninguna"
                        },
                        {
                            "Fecha_y_Hora": "2026-11-28 14:00",
                            "Monitor": "JUAN PEREZ",
                            "Sector": "Masas",
                            "Frecuencia": "Diario",
                            "Equipo": "Balanzas",
                            "Evaluacion": "NO CUMPLE",
                            "Accion_Correctiva": "1- Volver a limpiar y sanitizar"
                        }
                    ])

                    st.download_button(
                        label="⬇️ Descargar Plantilla Excel — Limpieza (R.P-20.05)",
                        data=generar_excel_bytes(ejemplo_limp),
                        file_name=f"Plantilla_Limpieza_{planta_permitida.replace(' ', '_')}.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                    )

                    archivo_limp = st.file_uploader("Subir Excel completado (Limpieza):", type=["xlsx"], key="up_limp_hist")

                    if archivo_limp is not None:
                        try:
                            df_in = pd.read_excel(archivo_limp)
                            df_in.columns = [str(c).strip() for c in df_in.columns]
                            faltantes = [c for c in cols_limp_req if c not in df_in.columns]

                            if faltantes:
                                msg_falt = ", ".join(faltantes)
                                st.error(f"❌ El archivo no coincide con la plantilla. Faltan: {msg_falt}")
                            elif df_in.empty:
                                st.warning("⚠️ El archivo está vacío.")
                            else:
                                errores = []
                                ahora_chile = pd.Timestamp.now(tz='America/Santiago').tz_localize(None)
                                fechas_parseadas = pd.to_datetime(df_in['Fecha_y_Hora'], dayfirst=True, errors='coerce')
                                frecuencias_validas = ["Diario", "Semanal", "Quincenal", "Mensual", "Semestral"]

                                for idx, row in df_in.iterrows():
                                    f_num = idx + 2
                                    if pd.isna(fechas_parseadas.iloc[idx]):
                                        errores.append(f"Fila {f_num}: Fecha_y_Hora inválida.")
                                    elif fechas_parseadas.iloc[idx] > ahora_chile:
                                        errores.append(f"Fila {f_num}: La fecha no puede ser futura.")

                                    for campo_txt in ['Monitor', 'Sector', 'Equipo']:
                                        if str(row[campo_txt]).strip().lower() in ['nan', 'none', '']:
                                            errores.append(f"Fila {f_num}: {campo_txt} no puede estar vacío.")

                                    freq_val = str(row['Frecuencia']).strip().capitalize()
                                    if freq_val not in frecuencias_validas:
                                        errores.append(f"Fila {f_num}: Frecuencia inválida.")

                                    ev = str(row['Evaluacion']).strip().upper()
                                    if ev not in ['CUMPLE', 'NO CUMPLE']:
                                        errores.append(f"Fila {f_num}: Evaluacion debe ser CUMPLE o NO CUMPLE.")

                                    acc_val = str(row['Accion_Correctiva']).strip()
                                    if ev == 'NO CUMPLE' and acc_val.lower() in ['nan', 'none', '', 'ninguna']:
                                        errores.append(f"Fila {f_num}: Falta especificar Accion_Correctiva.")

                                if errores:
                                    st.error("❌ Se encontraron errores en el Excel. Corrígelos antes de subir:")
                                    for err in errores[:25]:
                                        st.write(f"- {err}")
                                    if len(errores) > 25:
                                        st.write(f"... y {len(errores) - 25} errores más.")
                                else:
                                    st.success(f"✅ Validación perfecta: {len(df_in)} líneas listas para {planta_permitida}.")
                                    st.dataframe(df_in.head(10), use_container_width=True)

                                    if st.button("🚀 Cargar Registros de Limpieza a la Base de Datos", type="primary", key="btn_subir_limp_hist"):
                                        with st.spinner("Guardando registros de limpieza en Supabase..."):
                                            df_proc = df_in.copy()
                                            df_proc['fecha_str'] = fechas_parseadas.dt.strftime('%Y-%m-%d %H:%M:%S')
                                            df_proc['monitor_clean'] = df_proc['Monitor'].astype(str).str.strip().str.upper()
                                            df_proc['sector_clean'] = df_proc['Sector'].astype(str).str.strip()
                                            df_proc['freq_clean'] = df_proc['Frecuencia'].astype(str).str.strip().str.capitalize()

                                            momento_verif = pd.Timestamp.now(tz='America/Santiago').strftime("%Y-%m-%d %H:%M:%S")
                                            cabeceras = []
                                            detalles = []

                                            grupos = df_proc.groupby(['fecha_str', 'monitor_clean', 'sector_clean', 'freq_clean'])
                                            for (f_str, mon, sec, freq), grupo in grupos:
                                                id_reg = str(uuid.uuid4())
                                                cabeceras.append({
                                                    'id_registro': id_reg,
                                                    'planta': planta_permitida,
                                                    'fecha_hora': f_str,
                                                    'monitor': mon,
                                                    'sector': sec,
                                                    'frecuencia': freq,
                                                    'estado_verificacion': 'Verificado',
                                                    'verificado_por': nombre_firma,
                                                    'fecha_verificacion': momento_verif
                                                })
                                                for _, r in grupo.iterrows():
                                                    ev = str(r['Evaluacion']).strip().upper()
                                                    acc = str(r['Accion_Correctiva']).strip()
                                                    if acc.lower() in ['nan', 'none', ''] or ev == 'CUMPLE':
                                                        acc = 'Ninguna'
                                                    detalles.append({
                                                        'id_registro': id_reg,
                                                        'equipo': str(r['Equipo']).strip(),
                                                        'evaluacion': ev,
                                                        'accion_correctiva': acc
                                                    })

                                            engine = create_engine(db_url)
                                            pd.DataFrame(cabeceras).to_sql('limpieza_cabecera', engine, if_exists='append', index=False)
                                            pd.DataFrame(detalles).to_sql('limpieza_detalle', engine, if_exists='append', index=False)
                                            st.cache_data.clear()
                                        st.success(f"🎉 ¡Listo! Se cargaron {len(cabeceras)} inspecciones ({len(detalles)} equipos) a {planta_permitida}.")
                        except Exception as e:
                            st.error(f"❌ Error al leer o cargar el archivo: {e}")
