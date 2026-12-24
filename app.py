import io
import json
import sqlite3
import zipfile
from datetime import date, datetime
from pathlib import Path

import pandas as pd
import streamlit as st

import sync_sheets

DB_PATH = Path("sistema_contable.db")
BACKUP_DIR = Path("backups")

st.set_page_config(
    page_title="Sistema Contable NIIF - Costa Rica",
    page_icon="📊",
    layout="wide",
)


@st.cache_resource(show_spinner=False)
def obtener_conexion_db(db_file: str) -> sqlite3.Connection:
    conn = sqlite3.connect(db_file, check_same_thread=False)
    conn.row_factory = sqlite3.Row
    return conn


def _tiene_secrets_sheets() -> bool:
    try:
        return sync_sheets._buscar_credenciales(st.secrets.to_dict()) is not None
    except Exception:
        return False


def _crear_zip_bytes(db_path: Path) -> bytes:
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
        if db_path.exists():
            zf.write(db_path, arcname=db_path.name)
        meta = {
            "generado": datetime.now().isoformat(timespec="seconds"),
            "archivo_db": db_path.name,
        }
        zf.writestr("metadata.json", json.dumps(meta, indent=2, ensure_ascii=False))
    buf.seek(0)
    return buf.getvalue()


def _cargar_empresas(conn: sqlite3.Connection) -> pd.DataFrame:
    return pd.read_sql_query(
        "SELECT * FROM empresas ORDER BY id DESC", conn
    )


def _cargar_catalogo(conn: sqlite3.Connection, empresa_id: int) -> pd.DataFrame:
    return pd.read_sql_query(
        "SELECT * FROM catalogo_cuentas WHERE empresa_id = ? ORDER BY codigo, id",
        conn,
        params=(empresa_id,),
    )


def _poblar_catalogo_desde_plantilla(conn: sqlite3.Connection, empresa_id: int) -> int:
    plantilla = pd.read_sql_query(
        "SELECT codigo, nombre, tipo, acepta_movimiento FROM plantilla_catalogo_cuentas",
        conn,
    )
    if plantilla.empty:
        cuentas_base = [
            ("1.1.01", "Caja General", "Activo", 1),
            ("1.1.02", "Bancos Moneda Nacional", "Activo", 1),
            ("1.1.03", "Cuentas por Cobrar", "Activo", 1),
            ("1.1.04", "IVA Crédito Fiscal", "Activo", 1),
            ("1.2.01", "Propiedad, Planta y Equipo", "Activo", 0),
            ("2.1.01", "Cuentas por Pagar", "Pasivo", 1),
            ("2.1.02", "IVA Débito Fiscal", "Pasivo", 1),
            ("2.1.03", "Retenciones por Pagar", "Pasivo", 1),
            ("3.1.01", "Capital Social", "Patrimonio", 1),
            ("3.1.02", "Resultados Acumulados", "Patrimonio", 1),
            ("4.1.01", "Ingresos por Servicios", "Ingreso", 1),
            ("5.1.01", "Gastos Operativos", "Gasto", 1),
            ("5.1.02", "Servicios Públicos y Mantenimiento", "Gasto", 1),
        ]
        cur = conn.cursor()
        for cod, nom, tip, mov in cuentas_base:
            cur.execute(
                """
                INSERT OR IGNORE INTO plantilla_catalogo_cuentas (codigo, nombre, tipo, acepta_movimiento)
                VALUES (?, ?, ?, ?)
                """,
                (cod, nom, tip, mov),
            )
        conn.commit()
        plantilla = pd.read_sql_query(
            "SELECT codigo, nombre, tipo, acepta_movimiento FROM plantilla_catalogo_cuentas",
            conn,
        )

    existentes = {
        r["codigo"]
        for r in conn.execute(
            "SELECT codigo FROM catalogo_cuentas WHERE empresa_id = ?", (empresa_id,)
        ).fetchall()
    }
    insertadas = 0
    cur = conn.cursor()
    for row in plantilla.itertuples(index=False):
        if row.codigo not in existentes:
            cur.execute(
                """
                INSERT INTO catalogo_cuentas (empresa_id, codigo, nombre, tipo, acepta_movimiento)
                VALUES (?, ?, ?, ?, ?)
                """,
                (empresa_id, row.codigo, row.nombre, row.tipo, int(row.acepta_movimiento)),
            )
            insertadas += 1
    conn.commit()
    return insertadas


def _sincronizar_subida_ui(conn: sqlite3.Connection, limpiar_cache: bool = False):
    ok, msg = sync_sheets.subir_bd_a_sheets(conn, forzar=True)
    st.session_state["ultimo_sync"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    st.session_state["estado_sync"] = "OK" if ok else "ERROR"
    if ok:
        st.success(f"[SUBIR] {msg}")
        if limpiar_cache:
            st.cache_data.clear()
            st.rerun()
    else:
        st.error(f"[SUBIR] {msg}")


def _sincronizar_bajada_ui(conn: sqlite3.Connection, forzar_recarga: bool = True):
    sync_sheets.forzar_refresco_desde_sheets(conn)
    st.session_state["ultimo_sync"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    st.session_state["estado_sync"] = "OK"
    st.success("[BAJAR] Sincronización completada.")
    st.cache_data.clear()
    if forzar_recarga:
        st.rerun()


conn = obtener_conexion_db(str(DB_PATH))
sync_sheets.inicializar_y_descargar_bd(conn)

# --- Barra lateral ---
st.sidebar.title("📊 Contabilidad NIIF CR")

modulos = [
    "🏢 Empresas y Catálogo",
    "💰 Saldos Iniciales",
    "📝 Asientos Contables",
    "📥 Importar desde Excel",
    "🏦 Conciliación Bancaria",
    "📑 Reportes Financieros NIIF",
    "📈 Análisis Financiero Integral",
    "🧾 Liquidación IVA (D-104)",
    "🏛️ Impuesto Renta (D-101)",
    "🛡️ Respaldos y Nube",
]

modulo_actual = st.sidebar.radio("Módulos:", modulos, key="modulo_activo")

df_empresas = _cargar_empresas(conn)
empresa_id_activa = None
if not df_empresas.empty:
    opciones_emp = {
        f"{r['razon_social']} ({r['cedula'] or 'S/C'})": int(r["id"])
        for _, r in df_empresas.iterrows()
    }
    etiqueta_sel = st.sidebar.selectbox(
        "Empresa activa:",
        list(opciones_emp.keys()),
        key="empresa_activa_selector",
    )
    empresa_id_activa = opciones_emp[etiqueta_sel]

st.sidebar.markdown("---")
col_sb1, col_sb2 = st.sidebar.columns(2)
with col_sb1:
    if st.button("⬇️ Nube", use_container_width=True, key="sb_bajar_nube"):
        _sincronizar_bajada_ui(conn)
with col_sb2:
    if st.button("⬆️ Subir", use_container_width=True, key="sb_subir_nube"):
        _sincronizar_subida_ui(conn, limpiar_cache=False)

# --- Módulos ---
if modulo_actual == "🏢 Empresas y Catálogo":
    st.header("🏢 Empresas y Catálogo de Cuentas")
    tab_emp, tab_cat, tab_plan = st.tabs(["Empresas", "Catálogo", "Plantilla"])

    with tab_emp:
        with st.form("form_empresa", clear_on_submit=True):
            tipo = st.selectbox("Tipo", ["Persona Jurídica", "Persona Física"])
            cedula = st.text_input("Cédula *")
            razon = st.text_input("Razón Social *")
            nombre_com = st.text_input("Nombre Comercial")
            rep = st.text_input("Representante Legal")
            act = st.text_input("Actividad Económica")
            inicio = st.text_input("Fecha Inicio Actividades (YYYY-MM-DD)", value=str(date.today()))
            guardar_emp = st.form_submit_button("💾 Guardar Empresa")

        if guardar_emp:
            if not cedula.strip() or not razon.strip():
                st.error("Cédula y Razón Social son obligatorias.")
            else:
                try:
                    cur = conn.cursor()
                    cur.execute(
                        """
                        INSERT INTO empresas (
                            tipo_contribuyente, cedula, razon_social, nombre_comercial,
                            representante_legal, actividad_economica, fecha_inicio_actividades, activa
                        ) VALUES (?, ?, ?, ?, ?, ?, ?, 1)
                        """,
                        (tipo, cedula.strip(), razon.strip(), nombre_com.strip(), rep.strip(), act.strip(), inicio.strip()),
                    )
                    conn.commit()
                    nueva_id = cur.lastrowid
                    _poblar_catalogo_desde_plantilla(conn, nueva_id)
                    ok, msg = sync_sheets.subir_bd_a_sheets(conn, forzar=True)
                    st.success(f"Empresa guardada. {msg}" if ok else f"Empresa guardada local. Aviso Sheets: {msg}")
                    st.rerun()
                except Exception as e:
                    st.error(f"Error guardando empresa: {e}")

        if not df_empresas.empty:
            st.dataframe(df_empresas, use_container_width=True, hide_index=True)

    with tab_cat:
        if empresa_id_activa is None:
            st.info("Primero registre una empresa.")
        else:
            if st.button("📋 Cargar cuentas base desde Plantilla"):
                n = _poblar_catalogo_desde_plantilla(conn, empresa_id_activa)
                ok, msg = sync_sheets.subir_bd_a_sheets(conn, forzar=True)
                st.success(f"Se agregaron {n} cuentas. {msg}" if ok else f"Se agregaron {n} cuentas local.")
                st.rerun()

            with st.form("form_cuenta", clear_on_submit=True):
                c1, c2, c3 = st.columns(3)
                codigo = c1.text_input("Código")
                nombre = c2.text_input("Nombre")
                tipo_cta = c3.selectbox("Tipo", ["Activo", "Pasivo", "Patrimonio", "Ingreso", "Gasto"])
                acepta_mov = st.checkbox("Acepta movimiento", value=True)
                if st.form_submit_button("➕ Agregar Cuenta"):
                    if codigo.strip() and nombre.strip():
                        conn.execute(
                            """
                            INSERT INTO catalogo_cuentas (empresa_id, codigo, nombre, tipo, acepta_movimiento)
                            VALUES (?, ?, ?, ?, ?)
                            """,
                            (empresa_id_activa, codigo.strip(), nombre.strip(), tipo_cta, int(acepta_mov)),
                        )
                        conn.commit()
                        sync_sheets.subir_bd_a_sheets(conn, forzar=True)
                        st.success("Cuenta agregada y sincronizada.")
                        st.rerun()
                    else:
                        st.error("Complete código y nombre.")

            st.dataframe(_cargar_catalogo(conn, empresa_id_activa), use_container_width=True, hide_index=True)

    with tab_plan:
        _poblar_catalogo_desde_plantilla(conn, empresa_id_activa or 0)
        df_plan = pd.read_sql_query(
            "SELECT * FROM plantilla_catalogo_cuentas ORDER BY codigo", conn
        )
        st.dataframe(df_plan, use_container_width=True, hide_index=True)

elif modulo_actual == "💰 Saldos Iniciales":
    st.header("💰 Saldos Iniciales")
    if empresa_id_activa is None:
        st.info("Seleccione o cree una empresa.")
    else:
        df_cta = _cargar_catalogo(conn, empresa_id_activa)
        if df_cta.empty:
            st.warning("La empresa no tiene cuentas en el catálogo.")
        else:
            mapa_cta = {f"{r['codigo']} - {r['nombre']}": int(r["id"]) for _, r in df_cta.iterrows()}
            with st.form("form_saldo_ini", clear_on_submit=True):
                cta_sel = st.selectbox("Cuenta", list(mapa_cta.keys()))
                fecha_ini = st.date_input("Fecha inicio", value=date(date.today().year, 1, 1))
                c1, c2 = st.columns(2)
                debe = c1.number_input("Debe", min_value=0.0, step=100.0)
                haber = c2.number_input("Haber", min_value=0.0, step=100.0)
                if st.form_submit_button("💾 Guardar Saldo Inicial"):
                    conn.execute(
                        """
                        INSERT INTO saldos_iniciales (empresa_id, cuenta_id, fecha_inicio, debe, haber)
                        VALUES (?, ?, ?, ?, ?)
                        """,
                        (empresa_id_activa, mapa_cta[cta_sel], str(fecha_ini), float(debe), float(haber)),
                    )
                    conn.commit()
                    ok, msg = sync_sheets.subir_bd_a_sheets(conn, forzar=True)
                    st.success(f"Saldo guardado. {msg}" if ok else f"Saldo guardado local. {msg}")
                    st.rerun()

        df_saldos = pd.read_sql_query(
            """
            SELECT s.id, c.codigo, c.nombre, s.fecha_inicio, s.debe, s.haber
            FROM saldos_iniciales s
            LEFT JOIN catalogo_cuentas c ON c.id = s.cuenta_id
            WHERE s.empresa_id = ?
            ORDER BY s.id DESC
            """,
            conn,
            params=(empresa_id_activa,),
        )
        st.dataframe(df_saldos, use_container_width=True, hide_index=True)

elif modulo_actual == "📝 Asientos Contables":
    st.header("📝 Asientos Contables")
    if empresa_id_activa is None:
        st.info("Seleccione o cree una empresa.")
    else:
        df_cta = _cargar_catalogo(conn, empresa_id_activa)
        mapa_cta = {f"{r['codigo']} - {r['nombre']}": int(r["id"]) for _, r in df_cta.iterrows()}

        with st.form("form_asiento", clear_on_submit=True):
            c1, c2, c3 = st.columns(3)
            fecha_as = c1.date_input("Fecha", value=date.today())
            tipo_as = c2.selectbox("Tipo", ["Diario", "Ingreso", "Egreso", "Ajuste"])
            comprobante = c3.text_input("N.º Comprobante")
            concepto = st.text_input("Concepto *")

            st.markdown("**Línea contable rápida**")
            l1, l2, l3 = st.columns(3)
            cta_debe = l1.selectbox("Cuenta Débito", list(mapa_cta.keys())) if mapa_cta else None
            cta_haber = l2.selectbox("Cuenta Crédito", list(mapa_cta.keys())) if mapa_cta else None
            monto = l3.number_input("Monto", min_value=0.0, step=100.0)

            if st.form_submit_button("💾 Registrar Asiento"):
                if not concepto.strip() or monto <= 0 or not cta_debe or not cta_haber:
                    st.error("Complete concepto, cuentas y un monto mayor que 0.")
                else:
                    num_actual = conn.execute(
                        "SELECT COALESCE(MAX(num_asiento), 0) + 1 FROM asientos_cabecera WHERE empresa_id = ?",
                        (empresa_id_activa,),
                    ).fetchone()[0]
                    periodo = fecha_as.strftime("%Y-%m")
                    cur = conn.cursor()
                    cur.execute(
                        """
                        INSERT INTO asientos_cabecera (
                            empresa_id, num_asiento, fecha, periodo, concepto, tipo_asiento,
                            fecha_registro, num_comprobante, usuario_creacion
                        ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
                        """,
                        (
                            empresa_id_activa,
                            int(num_actual),
                            str(fecha_as),
                            periodo,
                            concepto.strip(),
                            tipo_as,
                            datetime.now().isoformat(timespec="seconds"),
                            comprobante.strip(),
                            "Streamlit",
                        ),
                    )
                    asiento_id = cur.lastrowid
                    cur.execute(
                        "INSERT INTO asientos_detalle (asiento_id, cuenta_id, debe, haber, conciliado) VALUES (?, ?, ?, 0, 0)",
                        (asiento_id, mapa_cta[cta_debe], float(monto)),
                    )
                    cur.execute(
                        "INSERT INTO asientos_detalle (asiento_id, cuenta_id, debe, haber, conciliado) VALUES (?, ?, 0, ?, 0)",
                        (asiento_id, mapa_cta[cta_haber], float(monto)),
                    )
                    conn.commit()
                    ok, msg = sync_sheets.subir_bd_a_sheets(conn, forzar=True)
                    st.success(f"Asiento #{num_actual} registrado. {msg}" if ok else f"Asiento #{num_actual} guardado local. {msg}")
                    st.rerun()

        df_as = pd.read_sql_query(
            """
            SELECT ac.id, ac.num_asiento, ac.fecha, ac.periodo, ac.tipo_asiento, ac.concepto,
                   COALESCE(SUM(ad.debe), 0) AS total_debe,
                   COALESCE(SUM(ad.haber), 0) AS total_haber
            FROM asientos_cabecera ac
            LEFT JOIN asientos_detalle ad ON ad.asiento_id = ac.id
            WHERE ac.empresa_id = ?
            GROUP BY ac.id
            ORDER BY ac.num_asiento DESC
            """,
            conn,
            params=(empresa_id_activa,),
        )
        st.dataframe(df_as, use_container_width=True, hide_index=True)

elif modulo_actual == "📥 Importar desde Excel":
    st.header("📥 Importar desde Excel")
    archivo_xlsx = st.file_uploader("Seleccione archivo Excel (.xlsx)", type=["xlsx"])
    if archivo_xlsx is not None and empresa_id_activa is not None:
        df_imp = pd.read_excel(archivo_xlsx)
        st.dataframe(df_imp.head(20), use_container_width=True)
        st.info("Vista previa cargada. Valide columnas antes de registrar en asientos.")

elif modulo_actual == "🏦 Conciliación Bancaria":
    st.header("🏦 Conciliación Bancaria")
    df_conc = pd.read_sql_query(
        "SELECT * FROM conciliaciones_bancarias WHERE empresa_id = ? ORDER BY id DESC",
        conn,
        params=(empresa_id_activa or 0,),
    )
    st.dataframe(df_conc, use_container_width=True, hide_index=True)

elif modulo_actual == "📑 Reportes Financieros NIIF":
    st.header("📑 Reportes Financieros NIIF")
    if empresa_id_activa is None:
        st.info("Seleccione una empresa.")
    else:
        df_bal = pd.read_sql_query(
            """
            SELECT c.codigo, c.nombre, c.tipo,
                   COALESCE(SUM(ad.debe), 0) AS debe,
                   COALESCE(SUM(ad.haber), 0) AS haber
            FROM catalogo_cuentas c
            LEFT JOIN asientos_detalle ad ON ad.cuenta_id = c.id
            WHERE c.empresa_id = ?
            GROUP BY c.id
            ORDER BY c.codigo
            """,
            conn,
            params=(empresa_id_activa,),
        )
        st.dataframe(df_bal, use_container_width=True, hide_index=True)

elif modulo_actual == "📈 Análisis Financiero Integral":
    st.header("📈 Análisis Financiero Integral")
    st.info("Consolidado basado en la base sincronizada de la empresa activa.")

elif modulo_actual == "🧾 Liquidación IVA (D-104)":
    st.header("🧾 Liquidación IVA (D-104)")
    df_iva = pd.read_sql_query(
        "SELECT * FROM declaraciones_iva WHERE empresa_id = ? ORDER BY anio DESC, mes DESC",
        conn,
        params=(empresa_id_activa or 0,),
    )
    st.dataframe(df_iva, use_container_width=True, hide_index=True)

elif modulo_actual == "🏛️ Impuesto Renta (D-101)":
    st.header("🏛️ Impuesto Renta (D-101)")
    df_renta = pd.read_sql_query(
        "SELECT * FROM declaraciones_renta WHERE empresa_id = ? ORDER BY anio_fiscal DESC",
        conn,
        params=(empresa_id_activa or 0,),
    )
    st.dataframe(df_renta, use_container_width=True, hide_index=True)

elif modulo_actual == "🛡️ Respaldos y Nube":
    st.header("🛡️ Respaldos Locales y Sincronización en la Nube")

    m1, m2, m3 = st.columns(3)
    m1.metric("Secrets Sheets", "Sí" if _tiene_secrets_sheets() else "No")
    m2.metric("Último sync", st.session_state.get("ultimo_sync", "Pendiente"))
    m3.metric("Estado", st.session_state.get("estado_sync", "LISTO"))

    st.markdown("---")
    c_sub, c_todo = st.columns(2)
    with c_sub:
        if st.button("⬆️ Subir BD a la Nube Ahora", type="primary", use_container_width=True):
            _sincronizar_subida_ui(conn, limpiar_cache=False)
    with c_todo:
        if st.button("⚡ Sincronizar TODO (Subir + Limpiar Caché)", use_container_width=True):
            _sincronizar_subida_ui(conn, limpiar_cache=True)

    confirmar_bajada = st.checkbox("Confirmo sobrescribir BD local", value=False)
    if st.button("⬇️ Descargar desde la Nube", disabled=not confirmar_bajada):
        _sincronizar_bajada_ui(conn)

    st.markdown("---")
    st.subheader("Respaldo ZIP Local")

    zip_bytes = _crear_zip_bytes(DB_PATH)
    nombre_zip = f"backup_contable_{datetime.now().strftime('%Y%m%d_%H%M%S')}.zip"
    if st.button("💾 Crear Respaldo ZIP Ahora"):
        BACKUP_DIR.mkdir(exist_ok=True)
        (BACKUP_DIR / nombre_zip).write_bytes(zip_bytes)
        st.success(f"Respaldo guardado en {BACKUP_DIR / nombre_zip}")

    st.download_button(
        "📥 Descargar Respaldo ZIP",
        data=zip_bytes,
        file_name=nombre_zip,
        mime="application/zip",
    )

    st.markdown("### Restaurar respaldo ZIP desde la computadora")
    zip_subido = st.file_uploader(
        "Seleccione un archivo backup_contable_*.zip",
        type=["zip"],
        key="restaurar_zip_uploader",
    )

    if zip_subido is not None:
        if st.button("♻️ Restaurar base de datos desde ZIP", key="btn_restaurar_zip"):
            temp_zip = Path("_restore_temp.zip")
            try:
                temp_zip.write_bytes(zip_subido.getvalue())
                with zipfile.ZipFile(temp_zip, "r") as zf:
                    nombres_db = [n for n in zf.namelist() if n.endswith(".db")]
                    if not nombres_db:
                        st.error("El ZIP no contiene ningún archivo .db válido.")
                    else:
                        archivo_db = nombres_db[0]
                        DB_PATH.write_bytes(zf.read(archivo_db))
                        conn_nueva = obtener_conexion_db(str(DB_PATH))
                        ok, msg = sync_sheets.subir_bd_a_sheets(conn_nueva, forzar=True)
                        st.cache_resource.clear()
                        st.cache_data.clear()
                        st.session_state["sheets_descargado"] = True
                        st.session_state["ultimo_sync"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                        st.session_state["estado_sync"] = "OK" if ok else "PARCIAL"
                        st.success(
                            f"Base restaurada desde {archivo_db}. {msg if ok else 'Aviso Sheets: ' + msg}"
                        )
                        st.rerun()
            except Exception as e:
                st.error(f"Error al restaurar el ZIP: {e}")
            finally:
                if temp_zip.exists():
                    temp_zip.unlink()
