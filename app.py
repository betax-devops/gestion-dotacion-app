from datetime import date, datetime
import io
from google.oauth2 import service_account
from googleapiclient.discovery import build
from googleapiclient.http import MediaIoBaseDownload, MediaIoBaseUpload
import pandas as pd
import streamlit as st

# --- CONFIGURACIÓN DE PÁGINA ---
st.set_page_config(page_title="Gestión de Dotación", layout="wide")

BASECCP = "baseccp.xlsx"
SCOPES_READ = ["https://www.googleapis.com/auth/drive.readonly"]
SCOPES_WRITE = ["https://www.googleapis.com/auth/drive"]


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


if not verificar_password():
    st.stop()


# --- FUNCIONES DE GOOGLE DRIVE ---
def _obtener_servicio_drive(scopes):
    creds = service_account.Credentials.from_service_account_info(
        st.secrets["gcp_service_account"],
        scopes=scopes,
    )
    return build("drive", "v3", credentials=creds)


def _obtener_file_id_drive(service, nombre_archivo: str):
    query = f"name = '{nombre_archivo}' and trashed = false"
    results = (
        service.files()
        .list(
            q=query,
            fields="files(id, name)",
            supportsAllDrives=True,
            includeItemsFromAllDrives=True,
        )
        .execute()
    )
    items = results.get("files", [])
    return items[0]["id"] if items else None


@st.cache_data(ttl=300)
def cargar_excel_desde_drive(nombre_archivo: str, sheet_name=0):
    service = _obtener_servicio_drive(SCOPES_READ)
    file_id = _obtener_file_id_drive(service, nombre_archivo)

    if not file_id:
        st.error(f"No se encontró el archivo '{nombre_archivo}' en Google Drive.")
        return None

    request = service.files().get_media(fileId=file_id)
    file_stream = io.BytesIO()
    downloader = MediaIoBaseDownload(file_stream, request)

    done = False
    while not done:
        _, done = downloader.next_chunk()

    file_stream.seek(0)
    return pd.read_excel(file_stream, sheet_name=sheet_name, engine="openpyxl")


def _limpiar_df_para_excel(df: pd.DataFrame) -> pd.DataFrame:
    df_limpio = df.copy()
    cols_aux = [c for c in df_limpio.columns if str(c).startswith("_")]
    if cols_aux:
        df_limpio = df_limpio.drop(columns=cols_aux)
    return df_limpio


def normalizar_df_para_streamlit(df: pd.DataFrame) -> pd.DataFrame:
    """Evita ArrowInvalid / ArrowTypeError por tipos mezclados en columnas."""
    if df is None or df.empty:
        return df

    out = df.copy()

    # 1. Normalizar columnas de fecha a datetime64 uniforme
    for col in out.columns:
        col_low = str(col).strip().lower()
        if "fecha" in col_low:
            out[col] = pd.to_datetime(out[col], errors="coerce")

    # 2. Normalizar IDs / legajos como texto limpio
    for col in ["id_tecnico", "Legajo", "legajo", "id_item", "ID_Item", "item"]:
        if col in out.columns:
            out[col] = out[col].where(out[col].notna(), "")
            out[col] = out[col].astype(str).str.strip()

    # 3. Cualquier columna object restante con tipos heterogéneos -> str
    for col in out.select_dtypes(include=["object"]).columns:
        tipos = {type(x) for x in out[col] if pd.notna(x)}
        if len(tipos) > 1:
            out[col] = out[col].where(out[col].notna(), "").astype(str)

    return out


def guardar_baseccp_en_drive(
    nombre_archivo: str,
    hojas: dict[str, pd.DataFrame],
    crear_backup: bool = False,
) -> tuple[bool, str]:
    try:
        service = _obtener_servicio_drive(SCOPES_WRITE)
        file_id = _obtener_file_id_drive(service, nombre_archivo)

        if not file_id:
            return False, f"No se encontró '{nombre_archivo}' en Google Drive."

        if crear_backup:
            stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            backup_name = f"backup_{stamp}_{nombre_archivo}"
            service.files().copy(
                fileId=file_id,
                body={"name": backup_name},
                supportsAllDrives=True,
            ).execute()

        buffer = io.BytesIO()
        with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
            for hoja, df in hojas.items():
                if df is not None:
                    _limpiar_df_para_excel(df).to_excel(
                        writer, sheet_name=hoja[:31], index=False
                    )
        buffer.seek(0)

        media = MediaIoBaseUpload(
            buffer,
            mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            resumable=True,
        )
        service.files().update(
            fileId=file_id,
            media_body=media,
            supportsAllDrives=True,
        ).execute()

        cargar_excel_desde_drive.clear()
        return True, "Cambios guardados en Google Drive."
    except Exception as e:
        return False, f"Error al guardar en Drive: {e}"


# --- HELPERS DE COLUMNAS ---
def _detectar_col(df: pd.DataFrame, candidatos: list[str], fallback=None):
    if df is None or df.empty:
        return fallback
    for col in candidatos:
        if col in df.columns:
            return col
    return fallback


# --- CABECERA ---
col_titulo, col_logout = st.columns([6, 1])
with col_titulo:
    st.title("📊 Base CCP - Control de Dotación")
with col_logout:
    st.write("")
    if st.button("Cerrar sesión"):
        st.session_state.autenticado = False
        st.rerun()

# --- CARGA INICIAL + SINCRONIZACIÓN CON SESSION_STATE ---
hojas_cfg = {
    "df_dotacion": "dotacion",
    "df_celulares": "celulares",
    "df_flota": "flota",
    "df_catalogo": "catalogo",
    "df_stock": "stock",
    "df_historico": "historico",
}

for key_state, sheet in hojas_cfg.items():
    if key_state not in st.session_state:
        df_loaded = cargar_excel_desde_drive(BASECCP, sheet_name=sheet)
        st.session_state[key_state] = (
            df_loaded.copy() if df_loaded is not None else None
        )

df_dotacion = st.session_state["df_dotacion"]
df_celulares = st.session_state["df_celulares"]
df_flota = st.session_state["df_flota"]
df_catalogo = st.session_state["df_catalogo"]
df_stock = st.session_state["df_stock"]
df_historico = st.session_state["df_historico"]

# --- PESTAÑAS PRINCIPALES ---
tab_dotacion, tab_celulares, tab_flota, tab_hhepps = st.tabs(
    [
        "👷🏻‍♂️ Dotación",
        "📱 Celulares",
        "🚗 Flota",
        "🧰 Herramientas y ⛑️ EPPs",
    ]
)

# --- DOTACIÓN ---
with tab_dotacion:
    if df_dotacion is not None:
        st.subheader(
            "👷🏻‍♂️ Registro de Dotación",
            icon=":material/router:",
            divider="blue",
            anchor="puerto-24",
        )

        if "Business  Email Information Email Address" in df_dotacion.columns:
            df_dotacion.rename(
                columns={"Business  Email Information Email Address": "Email"},
                inplace=True,
            )

        if "Fecha_Nac" in df_dotacion.columns:
            fecha_nac_dt = pd.to_datetime(
                df_dotacion["Fecha_Nac"], errors="coerce"
            )
            df_dotacion["Fecha_Nac"] = fecha_nac_dt.dt.date

            hoy = date.today()
            df_dotacion["Edad"] = fecha_nac_dt.apply(
                lambda d: (
                    hoy.year
                    - d.year
                    - ((hoy.month, hoy.day) < (d.month, d.day))
                    if pd.notnull(d)
                    else None
                )
            ).astype("Int64")
            df_dotacion["Cumpleaños"] = fecha_nac_dt.dt.month.astype("Int64")

        with st.expander(
            "🛠️ Gestión Individual de Técnico (Búsqueda / ABM)", expanded=False
        ):
            opcion_accion = st.radio(
                "Selecciona la acción:",
                [
                    "🔍 Buscar / Editar",
                    "➕ Agregar Nuevo Técnico",
                    "🗑️ Eliminar Técnico",
                ],
                horizontal=True,
            )

            lista_legajos = (
                df_dotacion["Legajo"].dropna().unique().tolist()
                if "Legajo" in df_dotacion.columns
                else []
            )

            if opcion_accion == "🔍 Buscar / Editar" and lista_legajos:
                legajo_sel = st.selectbox(
                    "Selecciona o busca por Legajo:", sorted(lista_legajos)
                )
                fila_idx = df_dotacion[
                    df_dotacion["Legajo"] == legajo_sel
                ].index[0]
                tecnico_info = df_dotacion.loc[fila_idx]

                with st.form("form_editar_tecnico"):
                    st.markdown(f"**Editando Legajo:** `{legajo_sel}`")
                    col1, col2 = st.columns(2)
                    with col1:
                        nom_edit = st.text_input(
                            "Apellido y Nombre",
                            value=str(
                                tecnico_info.get("Apellido y Nombre", "")
                            ),
                        )
                        dni_edit = st.text_input(
                            "DNI", value=str(tecnico_info.get("DNI", ""))
                        )
                        fnac_val = tecnico_info.get("Fecha_Nac")
                        fnac_edit = st.date_input(
                            "Fecha de Nacimiento",
                            value=(
                                fnac_val
                                if isinstance(fnac_val, date)
                                else date(1990, 1, 1)
                            ),
                        )
                    with col2:
                        tec_edit = st.text_input(
                            "Técnico / Código",
                            value=str(tecnico_info.get("Técnico", "")),
                        )
                        email_edit = st.text_input(
                            "Email", value=str(tecnico_info.get("Email", ""))
                        )
                        subtarea_edit = st.text_input(
                            "Subtarea",
                            value=str(tecnico_info.get("Subtarea", "")),
                        )

                    if st.form_submit_button("💾 Guardar Cambios"):
                        df_dotacion.at[fila_idx, "Apellido y Nombre"] = nom_edit
                        df_dotacion.at[fila_idx, "DNI"] = dni_edit
                        df_dotacion.at[fila_idx, "Fecha_Nac"] = fnac_edit
                        df_dotacion.at[fila_idx, "Técnico"] = tec_edit
                        df_dotacion.at[fila_idx, "Email"] = email_edit
                        df_dotacion.at[fila_idx, "Subtarea"] = subtarea_edit
                        st.session_state["df_dotacion"] = df_dotacion
                        st.success(f"Registro `{legajo_sel}` actualizado.")
                        st.rerun()

            elif opcion_accion == "➕ Agregar Nuevo Técnico":
                with st.form("form_nuevo_tecnico"):
                    col1, col2 = st.columns(2)
                    with col1:
                        nuevo_legajo = st.text_input("Legajo *")
                        nuevo_nombre = st.text_input("Apellido y Nombre *")
                        nuevo_dni = st.text_input("DNI")
                        nueva_fnac = st.date_input(
                            "Fecha de Nacimiento", value=date(1995, 1, 1)
                        )
                    with col2:
                        nuevo_tec = st.text_input("Técnico / Código")
                        nuevo_email = st.text_input("Email")
                        nueva_subtarea = st.text_input("Subtarea")

                    if st.form_submit_button("➕ Registrar Técnico"):
                        if not nuevo_legajo or not nuevo_nombre:
                            st.error("Legajo y Nombre son obligatorios.")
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
                            df_dotacion = pd.concat(
                                [df_dotacion, pd.DataFrame([nueva_fila])],
                                ignore_index=True,
                            )
                            st.session_state["df_dotacion"] = df_dotacion
                            st.success(f"Técnico `{nuevo_nombre}` agregado.")
                            st.rerun()

            elif opcion_accion == "🗑️ Eliminar Técnico" and lista_legajos:
                legajo_del = st.selectbox(
                    "Selecciona Legajo a eliminar:",
                    sorted(lista_legajos),
                    key="del_legajo",
                )
                tecnico_del = df_dotacion[df_dotacion["Legajo"] == legajo_del][
                    "Apellido y Nombre"
                ].values[0]
                st.warning(
                    f"¿Confirmas eliminar a **{tecnico_del}** (Legajo `{legajo_del}`)?"
                )
                if st.button("❌ Confirmar Eliminación"):
                    df_dotacion = df_dotacion[
                        df_dotacion["Legajo"] != legajo_del
                    ].reset_index(drop=True)
                    st.session_state["df_dotacion"] = df_dotacion
                    st.success("Técnico eliminado en sesión.")
                    st.rerun()

        st.write(f"Total de registros cargados: **{len(df_dotacion)}**")
        cols_deseadas = [
            "Legajo",
            "Técnico",
            "Apellido y Nombre",
            "Fecha_Nac",
            "Cumpleaños",
            "Edad",
            "DNI",
            "Email",
            "Subtarea",
            "Skill",
        ]
        cols_visibles = [c for c in cols_deseadas if c in df_dotacion.columns]
        st.dataframe(
            df_dotacion[cols_visibles],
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

# --- HERRAMIENTAS Y EPPs ---
with tab_hhepps:
    col_btn, col_chk, col_recarga = st.columns([2, 3, 2])
    with col_chk:
        hacer_backup = st.checkbox(
            "Crear respaldo antes de guardar",
            value=False,
            key="chk_backup_drive",
        )
    with col_btn:
        if st.button("☁️ Guardar cambios en Drive", type="primary"):
            hojas_a_guardar = {
                "dotacion": st.session_state.get("df_dotacion"),
                "celulares": st.session_state.get("df_celulares"),
                "flota": st.session_state.get("df_flota"),
                "catalogo": st.session_state.get("df_catalogo"),
                "stock": st.session_state.get("df_stock"),
                "historico": st.session_state.get("df_historico"),
            }
            ok, msg = guardar_baseccp_en_drive(
                BASECCP, hojas_a_guardar, crear_backup=hacer_backup
            )
            if ok:
                st.success(msg)
                st.rerun()
            else:
                st.error(msg)
    with col_recarga:
        if st.button("🔄 Recargar desde Drive"):
            cargar_excel_desde_drive.clear()
            for k in hojas_cfg:
                st.session_state.pop(k, None)
            st.rerun()

    tab_catalogo, tab_stock, tab_historico, tab_status = st.tabs(
        ["📚 Catálogo", "📦 Stock", "📜 Histórico", "🩺 Estado por Técnico"]
    )

    with tab_catalogo:
        if df_catalogo is not None:
            st.subheader("📚 Catálogo de Herramientas y EPPs")
            st.write(f"Total de registros: **{len(df_catalogo)}**")
            st.dataframe(
                normalizar_df_para_streamlit(df_catalogo),
                use_container_width=True,
                hide_index=True,
            )

    with tab_stock:
        if df_stock is not None:
            st.subheader("📦 Stock en Depósito")
            st.write(f"Total de registros: **{len(df_stock)}**")
            st.dataframe(
                normalizar_df_para_streamlit(df_stock),
                use_container_width=True,
                hide_index=True,
            )

    with tab_historico:
        st.subheader("📜 Registro Histórico de Entregas")
        hist_df = st.session_state.get("df_historico")

        if hist_df is not None:
            # Opciones de técnicos
            opciones_tec, mapa_legajo = [], {}
            if df_dotacion is not None and "Legajo" in df_dotacion.columns:
                col_nom = _detectar_col(
                    df_dotacion, ["Apellido y Nombre", "Nombre", "Técnico"]
                )
                for _, row in df_dotacion.dropna(subset=["Legajo"]).iterrows():
                    leg = str(row["Legajo"]).strip()
                    nom = (
                        str(row[col_nom]).strip()
                        if col_nom and pd.notna(row[col_nom])
                        else ""
                    )
                    label = f"{leg} - {nom}" if nom else leg
                    opciones_tec.append(label)
                    mapa_legajo[label] = leg
                opciones_tec = sorted(set(opciones_tec))

            # Opciones de catálogo
            opciones_item, mapa_item = [], {}
            if df_catalogo is not None and not df_catalogo.empty:
                col_id_cat = _detectar_col(
                    df_catalogo,
                    ["id_item", "ID_Item", "ID", "Codigo", "Código"],
                    df_catalogo.columns[0],
                )
                col_desc_cat = _detectar_col(
                    df_catalogo,
                    [
                        "nombre",
                        "Nombre",
                        "Nombre_Item",
                        "Descripcion",
                        "Descripción",
                        "Herramienta",
                    ],
                )
                for _, row in df_catalogo.dropna(
                    subset=[col_id_cat]
                ).iterrows():
                    item_id = str(row[col_id_cat]).strip()
                    desc = (
                        str(row[col_desc_cat]).strip()
                        if col_desc_cat and pd.notna(row[col_desc_cat])
                        else ""
                    )
                    label = f"{item_id} - {desc}" if desc else item_id
                    opciones_item.append(label)
                    mapa_item[label] = item_id
                opciones_item = sorted(set(opciones_item))

            with st.expander(
                "➕ Asignar Herramienta o EPP a Técnico", expanded=False
            ):
                with st.form("form_asignar_hhepp", clear_on_submit=True):
                    c1, c2, c3 = st.columns(3)
                    with c1:
                        tec_sel = (
                            st.selectbox("Técnico (Legajo)", opciones_tec)
                            if opciones_tec
                            else st.text_input("ID / Legajo Técnico")
                        )
                        fecha_entrega = st.date_input(
                            "Fecha de entrega", value=date.today()
                        )
                    with c2:
                        item_sel = (
                            st.selectbox("Herramienta / EPP", opciones_item)
                            if opciones_item
                            else st.text_input("ID Ítem")
                        )
                        cantidad = st.number_input(
                            "Cantidad", min_value=1, value=1, step=1
                        )
                    with c3:
                        estado = st.selectbox(
                            "Estado",
                            ["Nuevo", "Provisorio", "Recambio", "Baja"],
                        )
                        motivo = st.selectbox(
                            "Motivo",
                            [
                                "Entrega inicial",
                                "Renovación",
                                "Rotura",
                                "Pérdida",
                                "Ajuste",
                            ],
                        )
                    observacion = st.text_input("Observación (opcional)")

                    if st.form_submit_button("💾 Registrar asignación"):
                        legajo_final = (
                            mapa_legajo[tec_sel]
                            if opciones_tec and tec_sel in mapa_legajo
                            else str(tec_sel).strip()
                        )
                        item_final = (
                            mapa_item[item_sel]
                            if opciones_item and item_sel in mapa_item
                            else str(item_sel).strip()
                        )

                        if not legajo_final or not item_final:
                            st.error(
                                "Debes seleccionar un técnico y una herramienta/EPP."
                            )
                        else:
                            col_tec_h = _detectar_col(
                                hist_df,
                                ["id_tecnico", "Legajo", "legajo"],
                                "id_tecnico",
                            )
                            col_cat_h = detectar_col(
                                hist_df,
                                [catalogo]
                            )                            
                            col_item_h = _detectar_col(
                                hist_df,
                                ["id_item", "ID_Item", "item", "herramienta"],
                                "id_item",
                            )
                            col_fecha_h = _detectar_col(
                                hist_df,
                                ["fecha_entrega", "Fecha_Entrega", "fecha"],
                                "fecha_entrega",
                            )

                            nueva_fila = {
                                col_tec_h: str(legajo_final).strip(),
                                col_cat_h: str(catalogo_final).strip(),
                                col_item_h: str(item_final).strip(),
                                col_fecha_h: pd.Timestamp(fecha_entrega),
                                "cantidad": cantidad,
                                "estado": estado,
                                "motivo": motivo,
                                "observacion": observacion,
                            }
                            if len(hist_df.columns) > 0:
                                fila_filtrada = {
                                    k: v
                                    for k, v in nueva_fila.items()
                                    if k in hist_df.columns
                                }
                                for k in (col_tec_h, col_item_h, col_fecha_h):
                                    fila_filtrada[k] = nueva_fila[k]
                            else:
                                fila_filtrada = nueva_fila

                            nuevo_hist = pd.concat(
                                [hist_df, pd.DataFrame([fila_filtrada])],
                                ignore_index=True,
                            )
                            st.session_state["df_historico"] = nuevo_hist
                            st.success(
                                f"Asignación registrada para `{legajo_final}` ({item_final}). Recuerda guardar en Drive."
                            )
                            st.rerun()

            hist_df = st.session_state["df_historico"].reset_index(drop=True)
            st.session_state["df_historico"] = hist_df

            col_tec_h = _detectar_col(
                hist_df, ["id_tecnico", "Legajo", "legajo"]
            )
            col_cat_h = _detectar_col(
                hist_df, ["catalogo"]
            )
            col_item_h = _detectar_col(
                hist_df, ["id_item", "ID_Item", "item", "herramienta"]
            )
            col_fecha_h = _detectar_col(
                hist_df, ["fecha_entrega", "Fecha_Entrega", "fecha"]
            )

            filtro_tec = "Todos"
            if col_tec_h:
                legajos_hist = ["Todos"] + sorted(
                    hist_df[col_tec_h]
                    .dropna()
                    .astype(str)
                    .str.strip()
                    .unique()
                    .tolist()
                )
                filtro_tec = st.selectbox(
                    "Filtrar historial por técnico:", legajos_hist
                )

            df_hist_view = hist_df.copy()
            if col_tec_h and filtro_tec != "Todos":
                df_hist_view = df_hist_view[
                    df_hist_view[col_tec_h].astype(str).str.strip()
                    == filtro_tec
                ]

            st.write(f"Total de registros de Entregas: **{len(df_hist_view)}**")
            df_hist_show = normalizar_df_para_streamlit(df_hist_view)
            st.dataframe(
                df_hist_show,
                column_config=(
                    {
                        col_fecha_h: st.column_config.DateColumn(
                            "Fecha Entrega", format="DD/MM/YYYY"
                        )
                    }
                    if col_fecha_h and col_fecha_h in df_hist_show.columns
                    else None
                ),
                use_container_width=True,
            )

            # Borrado seguro de UN ÚNICO registro
            if not df_hist_view.empty:
                with st.expander(
                    "🗑️ Eliminar un registro específico", expanded=False
                ):
                    indices_visibles = [
                        int(i)
                        for i in df_hist_view.index
                        if i in hist_df.index
                    ]
                    opciones_borrar = {}
                    for idx in indices_visibles:
                        row = hist_df.loc[idx]
                        tec_val = row[col_tec_h] if col_tec_h else "-"
                        item_val = row[col_item_h] if col_item_h else "-"
                        fecha_val = row[col_fecha_h] if col_fecha_h else "-"
                        if pd.notna(fecha_val):
                            try:
                                fecha_val = pd.to_datetime(
                                    fecha_val
                                ).strftime("%d/%m/%Y")
                            except Exception:
                                pass
                        label = f"#{idx} | Legajo: {tec_val} | Ítem: {item_val} | Fecha: {fecha_val}"
                        opciones_borrar[label] = idx

                    reg_sel = st.selectbox(
                        "Elegí exactamente el movimiento a borrar:",
                        options=list(opciones_borrar.keys()),
                        key="hist_borrar_sel",
                    )
                    idx_real = opciones_borrar[reg_sel]

                    st.caption(
                        "Vista previa (solo se eliminará esta fila al guardar):"
                    )
                    st.dataframe(
                        normalizar_df_para_streamlit(hist_df.loc[[idx_real]]),
                        use_container_width=True,
                        hide_index=True,
                    )

                    confirmar_borrar = st.checkbox(
                        "Confirmo eliminar únicamente este registro",
                        key="hist_borrar_confirm",
                    )
                    if st.button(
                        "❌ Eliminar este registro",
                        disabled=not confirmar_borrar,
                    ):
                        antes = len(hist_df)
                        nuevo_df = hist_df.drop(index=[idx_real]).reset_index(
                            drop=True
                        )
                        if len(nuevo_df) == antes - 1:
                            st.session_state["df_historico"] = nuevo_df
                            st.success(
                                f"Registro #{idx_real} eliminado en sesión. Recuerda guardar en Drive."
                            )
                            st.rerun()
                        else:
                            st.error(
                                "Operación cancelada: no se detectó una única coincidencia."
                            )

    with tab_status:
        st.subheader("🩺 Estado y Última Entrega por Técnico")
        hist_df = st.session_state.get("df_historico")

        if df_dotacion is None or "Legajo" not in df_dotacion.columns:
            st.warning(
                "No se encontró la hoja `dotacion` o la columna `Legajo`."
            )
        elif hist_df is None or hist_df.empty:
            st.info("Todavía no hay registros en `historico`.")
        else:
            col_nom = _detectar_col(
                df_dotacion, ["Apellido y Nombre", "Nombre", "Técnico"]
            )
            opciones_tec, mapa_legajo = [], {}
            for _, row in df_dotacion.dropna(subset=["Legajo"]).iterrows():
                leg = str(row["Legajo"]).strip()
                nom = (
                    str(row[col_nom]).strip()
                    if col_nom and pd.notna(row[col_nom])
                    else ""
                )
                label = f"{leg} - {nom}" if nom else leg
                opciones_tec.append(label)
                mapa_legajo[label] = leg

            tec_sel = st.selectbox(
                "Seleccionar técnico:",
                sorted(set(opciones_tec)),
                key="status_tec_sel",
            )
            legajo_sel = mapa_legajo[tec_sel]

            col_tec_h = _detectar_col(hist_df, ["id_tecnico", "Legajo", "legajo"])
            col_item_h = _detectar_col(
                hist_df, ["id_item", "ID_Item", "item", "herramienta"]
            )
            col_fecha_h = _detectar_col(
                hist_df, ["fecha_entrega", "Fecha_Entrega", "fecha"]
            )
            col_estado_h = _detectar_col(hist_df, ["estado", "Estado"])

            if not (col_tec_h and col_item_h and col_fecha_h):
                st.error(
                    "El histórico debe tener columnas de técnico, ítem y fecha de entrega."
                )
            else:
                h = hist_df.copy()
                h["_leg"] = h[col_tec_h].astype(str).str.strip()
                h["_item"] = h[col_item_h].astype(str).str.strip()
                h["_fecha"] = pd.to_datetime(h[col_fecha_h], errors="coerce")

                h_tec = h[h["_leg"] == legajo_sel].sort_values(
                    ["_fecha"], na_position="first"
                )
                ultimas = h_tec.groupby("_item", as_index=False).last()

                if df_catalogo is not None and not df_catalogo.empty:
                    col_id_cat = _detectar_col(
                        df_catalogo,
                        ["id_item", "ID_Item", "ID", "Codigo", "Código"],
                        df_catalogo.columns[0],
                    )
                    cat = df_catalogo.copy()
                    cat["_item"] = cat[col_id_cat].astype(str).str.strip()
                    estado_df = cat.merge(ultimas, on="_item", how="left")
                else:
                    estado_df = ultimas.copy()

                hoy_ts = pd.Timestamp.today().normalize()
                estado_df["Días desde entrega"] = (
                    hoy_ts - estado_df["_fecha"]
                ).dt.days

                def _estado_final(row):
                    if pd.isna(row["_fecha"]):
                        return "Sin entrega (Faltante)"
                    val = (
                        str(row[col_estado_h]).strip()
                        if col_estado_h
                        and col_estado_h in row
                        and pd.notna(row[col_estado_h])
                        else "Registrado"
                    )
                    if val.lower() in {"baja", "perdida"}:
                        return f"{val} (Reponer)"
                    return val

                estado_df["Estado actual"] = estado_df.apply(
                    _estado_final, axis=1
                )
                estado_df["Última entrega"] = (
                    estado_df["_fecha"].dt.strftime("%d/%m/%Y").fillna("-")
                )

                c_f1, c_f2 = st.columns(2)
                with c_f1:
                    solo_faltantes = st.checkbox(
                        "Mostrar solo faltantes / a reponer", value=False
                    )
                with c_f2:
                    buscar_item = st.text_input(
                        "Filtrar por nombre o ID:",
                        placeholder="Ej. multímetro, casco...",
                    )

                if solo_faltantes:
                    estado_df = estado_df[
                        estado_df["Estado actual"].str.contains(
                            "Faltante|Reponer", case=False, na=False
                        )
                    ]
                if buscar_item.strip():
                    q = buscar_item.strip().lower()
                    mask = (
                        estado_df["_item"]
                        .str.lower()
                        .str.contains(q, na=False)
                    )
                    for col_desc in [
                        "nombre",
                        "Nombre",
                        "Nombre_Item",
                        "Descripcion",
                        "Descripción",
                        "tipo",
                        "Tipo",
                    ]:
                        if col_desc in estado_df.columns:
                            mask = (
                                mask
                                | estado_df[col_desc]
                                .astype(str)
                                .str.lower()
                                .str.contains(q, na=False)
                            )
                    estado_df = estado_df[mask]

                m1, m2, m3 = st.columns(3)
                faltantes_cnt = (
                    estado_df["Estado actual"]
                    .str.contains("Faltante|Reponer", case=False, na=False)
                    .sum()
                )
                m1.metric("Ítems en vista", len(estado_df))
                m2.metric(
                    "Con entrega registrada",
                    int((~estado_df["_fecha"].isna()).sum()),
                )
                m3.metric("Faltantes / a reponer", int(faltantes_cnt))

                cols_mostrar = ["_item"]
                for col_desc in [
                    "tipo",
                    "Tipo",
                    "nombre",
                    "Nombre",
                    "Nombre_Item",
                    "Descripcion",
                    "Descripción",
                ]:
                    if (
                        col_desc in estado_df.columns
                        and col_desc not in cols_mostrar
                    ):
                        cols_mostrar.append(col_desc)
                cols_mostrar += [
                    "Estado actual",
                    "Última entrega",
                    "Días desde entrega",
                ]

                col_vida = _detectar_col(
                    estado_df, ["vida_util_dias", "Vida_Util_Dias"]
                )
                if col_vida:
                    vida_num = pd.to_numeric(
                        estado_df[col_vida], errors="coerce"
                    )
                    estado_df["Días restantes"] = (
                        vida_num - estado_df["Días desde entrega"]
                    )
                    cols_mostrar.append("Días restantes")

                st.dataframe(
                    normalizar_df_para_streamlit(
                        estado_df[cols_mostrar].rename(
                            columns={"_item": "ID Ítem"}
                        )
                    ),
                    use_container_width=True,
                    hide_index=True,
                )
