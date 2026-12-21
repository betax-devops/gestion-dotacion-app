import io
import pandas as pd
import streamlit as st
from datetime import date
from google.oauth2 import service_account
from googleapiclient.discovery import build
from googleapiclient.http import MediaIoBaseDownload

# --- CONFIGURACIÓN DE PÁGINA ---
st.set_page_config(page_title="Gestión de Dotación", layout="wide")


# --- MÓDULO DE AUTENTICACIÓN ---
def verificar_password():
    """Retorna True si el usuario ingresó la contraseña correcta."""
    if "autenticado" not in st.session_state:
        st.session_state.autenticado = False

    if st.session_state.autenticado:
        return True

    st.subheader("🔒 Acceso Restringido - Base CCP")

    try:
        correct_password = st.secrets["APP_PASSWORD"]
    except KeyError:
        st.error(
            "⚠️ La contraseña del sistema no está configurada en los Secrets de Streamlit."
        )
        return False

    password_ingresada = st.text_input(
        "Ingresa la contraseña de acceso:", type="password"
    )

    if st.button("Ingresar"):
        if password_ingresada == correct_password:
            st.session_state.autenticado = True
            st.rerun()
        else:
            st.error("Contraseña incorrecta")

    return False

# Bloquear la ejecución si el usuario no ingresó la contraseña
if not verificar_password():
    st.stop()


# --- FUNCIÓN PARA DESCARGAR Y CARGAR EXCEL DESDE GOOGLE DRIVE ---
@st.cache_data(ttl=300)  # Guarda en caché durante 5 minutos
def cargar_excel_desde_drive(nombre_archivo, sheet_name=0):
    # 1. Autenticación vía Service Account en Secrets
    creds = service_account.Credentials.from_service_account_info(
        st.secrets["gcp_service_account"],
        scopes=["https://www.googleapis.com/auth/drive.readonly"],
    )
    service = build("drive", "v3", credentials=creds)

    # 2. Buscar archivo en Google Drive por nombre
    query = f"name = '{nombre_archivo}' and trashed = false"
    results = service.files().list(q=query, fields="files(id, name)").execute()
    items = results.get("files", [])

    if not items:
        st.error(
            f"No se encontró el archivo '{nombre_archivo}' en Google Drive."
        )
        return None

    file_id = items[0]["id"]

    # 3. Descargar el archivo Excel a la memoria
    request = service.files().get_media(fileId=file_id)
    file_stream = io.BytesIO()
    downloader = MediaIoBaseDownload(file_stream, request)

    done = False
    while not done:
        _, done = downloader.next_chunk()

    file_stream.seek(0)

    # 4. Leer la hoja específica del Excel usando pandas y openpyxl
    return pd.read_excel(file_stream, sheet_name=sheet_name, engine="openpyxl")

# --- PANEL PRINCIPAL ---
st.title("📊 Base CCP - Control de Dotación")

BASECCP = "baseccp.xlsx"

# Cargar datos desde Google Drive
df_dotacion = cargar_excel_desde_drive(BASECCP, sheet_name = "dotacion")
df_celulares = cargar_excel_desde_drive(BASECCP, sheet_name = "celulares")
df_flota = cargar_excel_desde_drive(BASECCP, sheet_name = "flota")
df_catalogo = cargar_excel_desde_drive(BASECCP, sheet_name= "catalogo")
df_stock = cargar_excel_desde_drive(BASECCP, sheet_name= "stock")
df_historico = cargar_excel_desde_drive(BASECCP, sheet_name= "historico")

if "df_historico" not in st.session_state and df_historico is not None:
    st.session_state.df_historico = df_historico.copy()

# --- PESTAÑAS DE NAVEGACIÓN ---
tab_dotacion, tab_celulares, tab_flota, tab_hhepps = st.tabs(["👷🏻‍♂️ Dotacion", "📱 Celulares", "🚗 Flota", "🧰Herramientas y ⛑️EPPs"])

# --- DOTACION ---
with tab_dotacion:
    if df_dotacion is not None:
        st.subheader(
            "👷🏻‍♂️ Registro de Dotación",
            icon=":material/router:",
            divider="blue",
            anchor="puerto-24",
        )

        # --- RENOMBRAR COLUMNAS ---
        if "Business  Email Information Email Address" in df_dotacion.columns:
            df_dotacion.rename(
                columns={"Business  Email Information Email Address": "Email"},
                inplace=True,
            )

        # --- NORMALIZACIÓN Y CÁLCULO DE CAMPOS DERIVADOS ---
        if "Fecha_Nac" in df_dotacion.columns:
            fecha_nac_dt = pd.to_datetime(
                df_dotacion["Fecha_Nac"], errors="coerce"
            )
            df_dotacion["Fecha_Nac"] = fecha_nac_dt.dt.date

            hoy = date.today()
            df_dotacion["Edad"] = fecha_nac_dt.apply(
                lambda d: hoy.year
                - d.year
                - ((hoy.month, hoy.day) < (d.month, d.day))
                if pd.notnull(d)
                else None
            ).astype("Int64")

            df_dotacion["Cumpleaños"] = fecha_nac_dt.dt.month.astype("Int64")

        # --- SECCIÓN DE GESTIÓN INDIVIDUAL (BÚSQUEDA / AGREGAR / EDITAR / BORRAR) ---
        with st.expander("🛠️ **Gestión Individual de Técnico (Búsqueda / ABM)**", expanded=False):
            opcion_accion = st.radio(
                "Selecciona la acción:",
                ["🔍 Buscar / Editar", "➕ Agregar Nuevo Técnico", "🗑️ Eliminar Técnico"],
                horizontal=True,
            )

            lista_legajos = df_dotacion["Legajo"].dropna().unique().tolist() if "Legajo" in df_dotacion.columns else []

            # 1. BUSCAR / EDITAR REGISTRO POR LEGAJO
            if opcion_accion == "🔍 Buscar / Editar":
                legajo_sel = st.selectbox("Selecciona o busca por Legajo:", sorted(lista_legajos))
                
                if legajo_sel:
                    # Extraer fila seleccionada
                    fila_idx = df_dotacion[df_dotacion["Legajo"] == legajo_sel].index[0]
                    tecnico_info = df_dotacion.loc[fila_idx]

                    with st.form("form_editar_tecnico"):
                        st.markdown(f"**Editando Legajo:** `{legajo_sel}`")
                        col1, col2 = st.columns(2)
                        
                        with col1:
                            nom_edit = st.text_input("Apellido y Nombre", value=str(tecnico_info.get("Apellido y Nombre", "")))
                            dni_edit = st.text_input("DNI", value=str(tecnico_info.get("DNI", "")))
                            fnac_val = tecnico_info.get("Fecha_Nac")
                            fnac_edit = st.date_input(
                                "Fecha de Nacimiento",
                                value=fnac_val if isinstance(fnac_val, date) else date(1990, 1, 1)
                            )

                        with col2:
                            tec_edit = st.text_input("Técnico / Código", value=str(tecnico_info.get("Técnico", "")))
                            email_edit = st.text_input("Email", value=str(tecnico_info.get("Email", "")))
                            subtarea_edit = st.text_input("Subtarea", value=str(tecnico_info.get("Subtarea", "")))

                        btn_guardar = st.form_submit_button("💾 Guardar Cambios")

                        if btn_guardar:
                            # Actualizar datos en el DataFrame
                            df_dotacion.at[fila_idx, "Apellido y Nombre"] = nom_edit
                            df_dotacion.at[fila_idx, "DNI"] = dni_edit
                            df_dotacion.at[fila_idx, "Fecha_Nac"] = fnac_edit
                            df_dotacion.at[fila_idx, "Técnico"] = tec_edit
                            df_dotacion.at[fila_idx, "Email"] = email_edit
                            df_dotacion.at[fila_idx, "Subtarea"] = subtarea_edit
                            
                            st.success(f"¡Registro `{legajo_sel}` actualizado correctamente!")
                            st.rerun()

            # 2. AGREGAR NUEVO REGISTRO
            elif opcion_accion == "➕ Agregar Nuevo Técnico":
                with st.form("form_nuevo_tecnico"):
                    col1, col2 = st.columns(2)
                    with col1:
                        nuevo_legajo = st.text_input("Legajo *")
                        nuevo_nombre = st.text_input("Apellido y Nombre *")
                        nuevo_dni = st.text_input("DNI")
                        nueva_fnac = st.date_input("Fecha de Nacimiento", value=date(1995, 1, 1))

                    with col2:
                        nuevo_tec = st.text_input("Técnico / Código")
                        nuevo_email = st.text_input("Email")
                        nueva_subtarea = st.text_input("Subtarea")

                    btn_crear = st.form_submit_button("➕ Registrar Técnico")

                    if btn_crear:
                        if not nuevo_legajo or not nuevo_nombre:
                            st.error("El Legajo y Nombre son campos obligatorios.")
                        else:
                            nueva_fila = {
                                "Legajo": nuevo_legajo,
                                "Técnico": nuevo_tec,
                                "Apellido y Nombre": nuevo_nombre,
                                "Fecha_Nac": nueva_fnac,
                                "DNI": nuevo_dni,
                                "Email": nuevo_email,
                                "Subtarea": nueva_subtarea,
                            }
                            df_dotacion = pd.concat([df_dotacion, pd.DataFrame([nueva_fila])], ignore_index=True)
                            st.success(f"Técnico `{nuevo_nombre}` agregado correctamente.")
                            st.rerun()

            # 3. ELIMINAR REGISTRO
            elif opcion_accion == "🗑️ Eliminar Técnico":
                legajo_del = st.selectbox("Selecciona Legajo a eliminar:", sorted(lista_legajos), key="del_legajo")
                if legajo_del:
                    tecnico_del = df_dotacion[df_dotacion["Legajo"] == legajo_del]["Apellido y Nombre"].values[0]
                    st.warning(f"¿Confirmas eliminar a **{tecnico_del}** (Legajo `{legajo_del}`)?")
                    
                    if st.button("❌ Confirmar Eliminación"):
                        df_dotacion = df_dotacion[df_dotacion["Legajo"] != legajo_del].reset_index(drop=True)
                        st.success("Técnico eliminado del DataFrame.")
                        st.rerun()

        st.write(f"Total de registros cargados: **{len(df_dotacion)}**")

        # --- COLUMNAS Y TABLA GENERAL ---
        cols_deseadas_tecnicos = [
            "Legajo",
            "Técnico",
            "Apellido y Nombre",
            "Fecha_Nac",
            "Cumpleaños",
            "Edad",
            "DNI",
            "Email",
            "Subtarea",
            "Skill"
        ]
        cols_tecnicos = [col for col in cols_deseadas_tecnicos if col in df_dotacion.columns]

        st.dataframe(
            df_dotacion[cols_tecnicos],
            column_config={
                "Fecha_Nac": st.column_config.DateColumn(
                    "Fecha Nacimiento", format="DD/MM/YYYY"
                ),
                "Cumpleaños": st.column_config.NumberColumn(
                    "Mes Cumpleaños", format="%d"
                ),
                "Edad": st.column_config.NumberColumn(
                    "Edad", format="%d años"
                ),
            },
            use_container_width=True,
        )

# --- CELULARES ---
with tab_celulares:
    if df_celulares is not None:
        st.subheader("📱 Registro de Celulares")
        st.write(f"Total de registros cargados: **{len(df_celulares)}**")

        st.dataframe(df_celulares, use_container_width=True)


# --- FLOTA ---
with tab_flota:
    if df_flota is not None:
        st.subheader("🚗 Flota")
        st.write(f"Flota total de la Base: **{len(df_flota)}**")

        st.dataframe(df_flota, use_container_width=True)

# --- HERRAMIENTAS y EPPs---
with tab_hhepps:
    # Subsecciones
    tab_catalogo, tab_stock, tab_historico, tab_status = st.tabs(["📚 Catalogos", "📦 Stock", "📜 Historico", "🩺 Estado por Técnico"])

    with tab_catalogo:
        if df_catalogo is not None:
            st.subheader("📱 Registro de Catalogos")
            st.write(f"Total de registros de Catalogos: **{len(df_catalogo)}**")

            st.dataframe(df_catalogo, use_container_width=True)


    with tab_stock:
        if df_stock is not None:
            st.subheader("📱 Registro de Stock")
            st.write(f"Total de registros de Stock de Herramientas y EPPs: **{len(df_stock)}**")

            st.dataframe(df_stock, use_container_width=True)


    with tab_historico:
        st.subheader("📜 Registro Histórico de Entregas")

        hist_df = st.session_state.get("df_historico", df_historico)

        if hist_df is not None:
            # --- FORMULARIO DE ASIGNACIÓN ---
            with st.expander("➕ Asignar Herramienta o EPP a Técnico", expanded=True):
                # Preparar opciones de técnicos
                opciones_tec = []
                mapa_legajo = {}
                if df_dotacion is not None and "Legajo" in df_dotacion.columns:
                    col_nombre = next(
                        (c for c in ["Apellido y Nombre", "Nombre", "Técnico"] if c in df_dotacion.columns),
                        None,
                    )
                    for _, row in df_dotacion.dropna(subset=["Legajo"]).iterrows():
                        leg = str(row["Legajo"]).strip()
                        nom = str(row[col_nombre]).strip() if col_nombre and pd.notna(row[col_nombre]) else ""
                        label = f"{leg} - {nom}" if nom else leg
                        opciones_tec.append(label)
                        mapa_legajo[label] = leg
                    opciones_tec = sorted(set(opciones_tec))

                # Preparar opciones de catálogo
                opciones_item = []
                mapa_item = {}
                if df_catalogo is not None and not df_catalogo.empty:
                    col_id_item = next(
                        (c for c in ["id_item", "ID_Item", "ID", "Codigo", "Código"] if c in df_catalogo.columns),
                        df_catalogo.columns[0],
                    )
                    col_desc_item = next(
                        (c for c in ["nombre", "Nombre", "Nombre_Item", "Descripcion", "Descripción", "Herramienta"] if c in df_catalogo.columns),
                        None,
                    )
                    for _, row in df_catalogo.dropna(subset=[col_id_item]).iterrows():
                        item_id = str(row[col_id_item]).strip()
                        desc = str(row[col_desc_item]).strip() if col_desc_item and pd.notna(row[col_desc_item]) else ""
                        label = f"{item_id} - {desc}" if desc else item_id
                        opciones_item.append(label)
                        mapa_item[label] = item_id
                    opciones_item = sorted(set(opciones_item))

                with st.form("form_asignar_hhepp", clear_on_submit=True):
                    c1, c2, c3 = st.columns(3)
                    with c1:
                        tec_sel = st.selectbox("Técnico (Legajo)", opciones_tec) if opciones_tec else st.text_input("ID / Legajo Técnico")
                        fecha_entrega = st.date_input("Fecha de entrega", value=date.today())
                    with c2:
                        item_sel = st.selectbox("Herramienta / EPP", opciones_item) if opciones_item else st.text_input("ID Item")
                        cantidad = st.number_input("Cantidad", min_value=1, value=1, step=1)
                    with c3:
                        estado = st.selectbox("Estado", ["Nuevo", "Bueno", "Regular", "Recambio", "Baja"])
                        motivo = st.selectbox("Motivo", ["Entrega inicial", "Renovación", "Rotura", "Pérdida", "Ajuste"])

                    observacion = st.text_input("Observación (opcional)")
                    btn_asignar = st.form_submit_button("💾 Registrar asignación")

                    if btn_asignar:
                        legajo_final = mapa_legajo[tec_sel] if opciones_tec and tec_sel in mapa_legajo else str(tec_sel).strip()
                        item_final = mapa_item[item_sel] if opciones_item and item_sel in mapa_item else str(item_sel).strip()

                        if not legajo_final or not item_final:
                            st.error("Debes seleccionar un técnico y una herramienta/EPP.")
                        else:
                            # Respetar nombres de columnas existentes si ya tiene datos
                            col_tec_hist = "id_tecnico" if "id_tecnico" in hist_df.columns else ("Legajo" if "Legajo" in hist_df.columns else "id_tecnico")
                            col_item_hist = "id_item" if "id_item" in hist_df.columns else ("ID_Item" if "ID_Item" in hist_df.columns else "id_item")
                            col_fecha_hist = "fecha_entrega" if "fecha_entrega" in hist_df.columns else ("Fecha_Entrega" if "Fecha_Entrega" in hist_df.columns else "fecha_entrega")

                            nueva_asignacion = {
                                col_tec_hist: legajo_final,
                                col_item_hist: item_final,
                                col_fecha_hist: fecha_entrega,
                                "cantidad": cantidad,
                                "estado": estado,
                                "motivo": motivo,
                                "observacion": observacion,
                            }
                            # Solo conservar claves que existan o añadirlas si el df está vacío
                            if len(hist_df.columns) > 0:
                                fila_filtrada = {k: v for k, v in nueva_asignacion.items() if k in hist_df.columns}
                                # Si faltaba alguna clave clave, la agregamos igual
                                for k in (col_tec_hist, col_item_hist, col_fecha_hist):
                                    fila_filtrada[k] = nueva_asignacion[k]
                            else:
                                fila_filtrada = nueva_asignacion

                            st.session_state.df_historico = pd.concat(
                                [hist_df, pd.DataFrame([fila_filtrada])],
                                ignore_index=True,
                            )
                            st.success(f"Asignación registrada para el legajo `{legajo_final}` ({item_final}).")
                            st.rerun()

            hist_df = st.session_state.get("df_historico", hist_df)

            # --- FILTRO Y TABLA ---
            col_tec_hist = "id_tecnico" if "id_tecnico" in hist_df.columns else ("Legajo" if "Legajo" in hist_df.columns else None)
            filtro_tec = "Todos"
            if col_tec_hist:
                legajos_hist = ["Todos"] + sorted(hist_df[col_tec_hist].dropna().astype(str).str.strip().unique().tolist())
                filtro_tec = st.selectbox("Filtrar historial por técnico:", legajos_hist)

            df_hist_view = hist_df.copy()
            if col_tec_hist and filtro_tec != "Todos":
                df_hist_view = df_hist_view[df_hist_view[col_tec_hist].astype(str).str.strip() == filtro_tec]

            st.write(f"Total de registros de Entregas: **{len(df_hist_view)}**")
            st.dataframe(df_hist_view, use_container_width=True)

            # --- ELIMINAR REGISTRO MAL CARGADO ---
            if not df_hist_view.empty:
                with st.expander("🗑️ Eliminar registro del historial", expanded=False):
                    col_item_hist = next(
                        (c for c in ["id_item", "ID_Item", "item", "herramienta"] if c in hist_df.columns),
                        None,
                    )
                    col_fecha_hist = next(
                        (c for c in ["fecha_entrega", "Fecha_Entrega", "fecha"] if c in hist_df.columns),
                        None,
                    )

                    opciones_borrar = {}
                    for idx, row in df_hist_view.iterrows():
                        tec_val = row[col_tec_hist] if col_tec_hist else "-"
                        item_val = row[col_item_hist] if col_item_hist else "-"
                        fecha_val = row[col_fecha_hist] if col_fecha_hist else "-"
                        if pd.notna(fecha_val):
                            try:
                                fecha_val = pd.to_datetime(fecha_val).strftime("%d/%m/%Y")
                            except Exception:
                                pass
                        label = f"Fila #{idx} | Legajo: {tec_val} | Ítem: {item_val} | Fecha: {fecha_val}"
                        opciones_borrar[label] = idx

                    reg_sel = st.selectbox(
                        "Selecciona el registro a eliminar:",
                        options=list(opciones_borrar.keys()),
                        key="hist_borrar_sel",
                    )
                    confirmar_borrar = st.checkbox(
                        "Confirmo que quiero eliminar este movimiento",
                        key="hist_borrar_confirm",
                    )

                    if st.button("❌ Eliminar registro", disabled=not confirmar_borrar):
                        idx_real = opciones_borrar[reg_sel]
                        st.session_state.df_historico = (
                            st.session_state.df_historico.drop(index=idx_real)
                            .reset_index(drop=True)
                        )
                        st.success("Registro eliminado del historial en sesión.")
                        st.rerun()



    with tab_status:
        st.subheader("🩺 Estado y Última Entrega por Técnico")

        hist_df = st.session_state.get("df_historico", df_historico)

        if df_dotacion is None or "Legajo" not in df_dotacion.columns:
            st.warning("No se encontró la hoja `dotacion` o la columna `Legajo`.")
        elif hist_df is None or hist_df.empty:
            st.info("Todavía no hay registros en `historico` para calcular estados.")
        else:
            # --- 1. Selector de técnico ---
            col_nombre = next(
                (c for c in ["Apellido y Nombre", "Nombre", "Técnico"] if c in df_dotacion.columns),
                None,
            )
            opciones_tec = []
            mapa_legajo = {}
            for _, row in df_dotacion.dropna(subset=["Legajo"]).iterrows():
                leg = str(row["Legajo"]).strip()
                nom = str(row[col_nombre]).strip() if col_nombre and pd.notna(row[col_nombre]) else ""
                label = f"{leg} - {nom}" if nom else leg
                opciones_tec.append(label)
                mapa_legajo[label] = leg

            opciones_tec = sorted(set(opciones_tec))
            tec_sel = st.selectbox("Seleccionar técnico:", opciones_tec, key="status_tec_sel")
            legajo_sel = mapa_legajo[tec_sel]

            # --- 2. Detectar columnas de histórico ---
            col_tec_hist = next(
                (c for c in ["id_tecnico", "Legajo", "legajo"] if c in hist_df.columns),
                None,
            )
            col_item_hist = next(
                (c for c in ["id_item", "ID_Item", "item", "herramienta"] if c in hist_df.columns),
                None,
            )
            col_fecha_hist = next(
                (c for c in ["fecha_entrega", "Fecha_Entrega", "fecha"] if c in hist_df.columns),
                None,
            )
            col_estado_hist = next(
                (c for c in ["estado", "Estado"] if c in hist_df.columns),
                None,
            )

            if not (col_tec_hist and col_item_hist and col_fecha_hist):
                st.error("El histórico debe tener columnas de técnico, ítem y fecha de entrega.")
            else:
                h = hist_df.copy()
                h["_leg"] = h[col_tec_hist].astype(str).str.strip()
                h["_item"] = h[col_item_hist].astype(str).str.strip()
                h["_fecha"] = pd.to_datetime(h[col_fecha_hist], errors="coerce")

                h_tec = h[h["_leg"] == legajo_sel].copy()

                if h_tec.empty:
                    st.info(f"El técnico `{tec_sel}` no tiene entregas registradas todavía.")
                else:
                    # Ordenar para tomar la última entrega por ítem (desempata por orden de fila/id)
                    h_tec = h_tec.sort_values(["_fecha"], na_position="first")
                    ultimas = h_tec.groupby("_item", as_index=False).last()

                    # Cruzar con catálogo si está disponible
                    if df_catalogo is not None and not df_catalogo.empty:
                        col_id_cat = next(
                            (c for c in ["id_item", "ID_Item", "ID", "Codigo", "Código"] if c in df_catalogo.columns),
                            df_catalogo.columns[0],
                        )
                        cat = df_catalogo.copy()
                        cat["_item"] = cat[col_id_cat].astype(str).str.strip()

                        # Incluir ítems del catálogo sin entrega para detectar faltantes
                        estado_df = cat.merge(ultimas, on="_item", how="left")
                    else:
                        estado_df = ultimas.copy()

                    hoy = pd.Timestamp.today().normalize()
                    estado_df["Días desde entrega"] = (hoy - estado_df["_fecha"]).dt.days

                    # Calcular estado legible
                    col_est_src = col_estado_hist if col_estado_hist and col_estado_hist in estado_df.columns else None

                    def _estado_final(row):
                        if pd.isna(row["_fecha"]):
                            return "Sin entrega (Faltante)"
                        val = str(row[col_est_src]).strip() if col_est_src and pd.notna(row[col_est_src]) else "Registrado"
                        if val.lower() in {"baja", "perdida"}:
                            return f"{val} (Reponer)"
                        return val

                    estado_df["Estado actual"] = estado_df.apply(_estado_final, axis=1)
                    estado_df["Última entrega"] = estado_df["_fecha"].dt.strftime("%d/%m/%Y").fillna("-")

                    # Filtros rápidos
                    c_f1, c_f2 = st.columns(2)
                    with c_f1:
                        solo_faltantes = st.checkbox("Mostrar solo faltantes / a reponer", value=False)
                    with c_f2:
                        buscar_item = st.text_input("Filtrar por nombre o ID:", placeholder="Ej. multímetro, casco...")

                    if solo_faltantes:
                        estado_df = estado_df[
                            estado_df["Estado actual"].str.contains("Faltante|Reponer", case=False, na=False)
                        ]
                    if buscar_item.strip():
                        q = buscar_item.strip().lower()
                        mask = estado_df["_item"].str.lower().str.contains(q, na=False)
                        for col_desc in ["nombre", "Nombre", "Nombre_Item", "Descripcion", "Descripción", "tipo", "Tipo"]:
                            if col_desc in estado_df.columns:
                                mask = mask | estado_df[col_desc].astype(str).str.lower().str.contains(q, na=False)
                        estado_df = estado_df[mask]

                    # Métricas resumen
                    m1, m2, m3 = st.columns(3)
                    faltantes_cnt = estado_df["Estado actual"].str.contains("Faltante|Reponer", case=False, na=False).sum()
                    m1.metric("Ítems en vista", len(estado_df))
                    m2.metric("Con entrega registrada", int((~estado_df["_fecha"].isna()).sum()))
                    m3.metric("Faltantes / a reponer", int(faltantes_cnt))

                    # Columnas finales a mostrar
                    cols_mostrar = ["_item"]
                    for col_desc in ["tipo", "Tipo", "nombre", "Nombre", "Nombre_Item", "Descripcion", "Descripción"]:
                        if col_desc in estado_df.columns and col_desc not in cols_mostrar:
                            cols_mostrar.append(col_desc)
                    cols_mostrar += ["Estado actual", "Última entrega", "Días desde entrega"]

                    # Si hay vida útil en catálogo, sumar días restantes
                    col_vida = next((c for c in ["vida_util_dias", "Vida_Util_Dias"] if c in estado_df.columns), None)
                    if col_vida:
                        vida_num = pd.to_numeric(estado_df[col_vida], errors="coerce")
                        estado_df["Días restantes"] = vida_num - estado_df["Días desde entrega"]
                        cols_mostrar.append("Días restantes")

                    renombres = {"_item": "ID Ítem"}
                    st.dataframe(
                        estado_df[cols_mostrar].rename(columns=renombres),
                        use_container_width=True,
                        hide_index=True,
                    )


    
