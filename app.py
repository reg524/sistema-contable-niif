import datetime
import hashlib
import io
import os
import re
import sqlite3
import unicodedata
import zipfile
from collections.abc import Mapping
import pandas as pd
import streamlit as st

import analisis_financiero
import mod_reportes
import reporte_iva
import reporte_renta
import tc_bccr
from sync_sheets import (
    forzar_refresco_desde_sheets,
    inicializar_y_descargar_bd,
    subir_bd_a_sheets,
)

# ==========================================
# CONFIGURACIÓN DE PÁGINA Y ESTILOS
# ==========================================
st.set_page_config(
    page_title="Sistema Contable NIIF - Costa Rica",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded",
)


def aplicar_estilos_corporativos():
    st.markdown(
        """
        <style>
        .main-header {
            background: linear-gradient(90deg, #1B365D 0%, #2C5282 100%);
            padding: 1.1rem 1.5rem;
            border-radius: 10px;
            color: white;
            margin-bottom: 1.2rem;
            box-shadow: 0 2px 6px rgba(0,0,0,0.12);
        }
        .main-header h2 {
            margin: 0;
            font-size: 1.45rem;
            color: #FFFFFF;
        }
        .main-header p {
            margin: 0.25rem 0 0 0;
            font-size: 0.9rem;
            color: #E2E8F0;
        }
        div[data-testid="stMetric"] {
            background-color: #F8FAFC;
            border: 1px solid #E2E8F0;
            padding: 0.8rem 1rem;
            border-radius: 8px;
        }
        </style>
        """,
        unsafe_allow_html=True,
    )


def renderizar_encabezado_corporativo(empresa_info, subtitulo=""):
    razon = empresa_info.get("razon_social", "Empresa")
    cedula = empresa_info.get("cedula", "")
    tipo = empresa_info.get("tipo_contribuyente", "")
    st.markdown(
        f"""
        <div class="main-header">
            <h2>🏢 {razon}</h2>
            <p>Cédula: <b>{cedula}</b> | Régimen: <b>{tipo}</b> | Moneda Base: <b>Colones (₡)</b> | {subtitulo}</p>
        </div>
        """,
        unsafe_allow_html=True,
    )


def _limpiar_monto(serie):
    """Limpia cadenas monetarias (₡, $, comas, espacios, paréntesis) y convierte a float."""
    if pd.api.types.is_numeric_dtype(serie):
        return pd.to_numeric(serie, errors="coerce").fillna(0.0)
    limpio = (
        serie.astype(str)
        .str.replace("₡", "", regex=False)
        .str.replace("¢", "", regex=False)
        .str.replace("$", "", regex=False)
        .str.replace("CRC", "", case=False, regex=False)
        .str.replace("USD", "", case=False, regex=False)
        .str.replace(" ", "", regex=False)
        .str.strip()
    )

    def _a_float(txt):
        if not txt or txt.lower() in ("nan", "none", ""):
            return 0.0
        negativo = False
        if txt.startswith("(") and txt.endswith(")"):
            negativo = True
            txt = txt[1:-1].strip()
        if txt.startswith("-"):
            negativo = True
            txt = txt[1:].strip()
        if "," in txt and "." in txt:
            if txt.rfind(",") > txt.rfind("."):
                txt = txt.replace(".", "").replace(",", ".")
            else:
                txt = txt.replace(",", "")
        elif "," in txt:
            partes = txt.split(",")
            if len(partes[-1]) == 2:
                txt = txt.replace(".", "").replace(",", ".")
            else:
                txt = txt.replace(",", "")
        try:
            val = float(txt)
            return -val if negativo else val
        except Exception:
            return 0.0

    return limpio.apply(_a_float)


aplicar_estilos_corporativos()

DB_PATH = "sistema_contable.db"


@st.cache_resource
def obtener_conexion():
    conn = sqlite3.connect(DB_PATH, check_same_thread=False)
    conn.execute("PRAGMA foreign_keys = ON;")
    return conn


def asegurar_columna_activa_empresas(conn):
    """Asegura que la tabla empresas tenga la columna activa y campos complementarios."""
    cols_emp = {r[1].lower() for r in conn.execute("PRAGMA table_info(empresas)").fetchall()}
    hubo_cambios = False
    if "nombre_comercial" not in cols_emp:
        conn.execute("ALTER TABLE empresas ADD COLUMN nombre_comercial TEXT DEFAULT ''")
        hubo_cambios = True
    if "representante_legal" not in cols_emp:
        conn.execute("ALTER TABLE empresas ADD COLUMN representante_legal TEXT DEFAULT ''")
        hubo_cambios = True
    if "actividad_economica" not in cols_emp:
        conn.execute("ALTER TABLE empresas ADD COLUMN actividad_economica TEXT DEFAULT ''")
        hubo_cambios = True
    if "fecha_inicio_actividades" not in cols_emp:
        conn.execute("ALTER TABLE empresas ADD COLUMN fecha_inicio_actividades TEXT DEFAULT ''")
        hubo_cambios = True
    if "activa" not in cols_emp:
        conn.execute("ALTER TABLE empresas ADD COLUMN activa INTEGER NOT NULL DEFAULT 1")
        hubo_cambios = True
    if hubo_cambios:
        conn.commit()


def asegurar_esquema_base(conn):
    """Crea tablas base si aún no existen, agrega columnas y migra restricciones heredadas."""
    cur = conn.cursor()
    cur.execute(
        """
        CREATE TABLE IF NOT EXISTS empresas (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            tipo_contribuyente TEXT NOT NULL,
            cedula TEXT NOT NULL UNIQUE,
            razon_social TEXT NOT NULL,
            nombre_comercial TEXT DEFAULT '',
            representante_legal TEXT DEFAULT '',
            actividad_economica TEXT DEFAULT '',
            fecha_inicio_actividades TEXT DEFAULT '',
            activa INTEGER DEFAULT 1
        )
        """
    )
    cur.execute(
        """
        CREATE TABLE IF NOT EXISTS plantilla_catalogo_cuentas (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            codigo TEXT NOT NULL UNIQUE,
            nombre TEXT NOT NULL,
            tipo TEXT NOT NULL,
            acepta_movimiento INTEGER DEFAULT 1
        )
        """
    )
    cur.execute(
        """
        CREATE TABLE IF NOT EXISTS catalogo_cuentas (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            empresa_id INTEGER NOT NULL,
            codigo TEXT NOT NULL,
            nombre TEXT NOT NULL,
            tipo TEXT NOT NULL,
            acepta_movimiento INTEGER DEFAULT 1,
            UNIQUE(empresa_id, codigo)
        )
        """
    )
    cur.execute(
        """
        CREATE TABLE IF NOT EXISTS alias_codigos_cuenta (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            empresa_id INTEGER NOT NULL,
            codigo_origen TEXT NOT NULL,
            codigo_destino TEXT NOT NULL,
            UNIQUE(empresa_id, codigo_origen)
        )
        """
    )
    cur.execute(
        """
        CREATE TABLE IF NOT EXISTS saldos_iniciales (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            empresa_id INTEGER NOT NULL,
            cuenta_id INTEGER NOT NULL,
            fecha_inicio TEXT NOT NULL,
            debe REAL DEFAULT 0.0,
            haber REAL DEFAULT 0.0
        )
        """
    )
    cur.execute(
        """
        CREATE TABLE IF NOT EXISTS asientos_cabecera (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            empresa_id INTEGER NOT NULL,
            num_asiento INTEGER NOT NULL,
            fecha TEXT NOT NULL,
            periodo TEXT NOT NULL,
            concepto TEXT NOT NULL,
            tipo_asiento TEXT DEFAULT 'Diario',
            fecha_registro TEXT DEFAULT '',
            fecha_comprobante TEXT DEFAULT '',
            forma_pago TEXT DEFAULT '',
            num_comprobante TEXT DEFAULT '',
            num_cheque TEXT DEFAULT '',
            usuario_creacion TEXT DEFAULT '',
            moneda_dig TEXT DEFAULT 'CRC',
            tipo_cambio_bccr REAL DEFAULT 1.0,
            modalidad_tc TEXT DEFAULT 'N/A',
            huella_origen TEXT
        )
        """
    )
    cur.execute(
        """
        CREATE TABLE IF NOT EXISTS asientos_detalle (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            asiento_id INTEGER NOT NULL,
            cuenta_id INTEGER,
            codigo_cuenta_pendiente TEXT DEFAULT '',
            tarifa_iva TEXT DEFAULT 'SIN_IVA',
            debe REAL DEFAULT 0.0,
            haber REAL DEFAULT 0.0,
            conciliado INTEGER DEFAULT 0,
            moneda_origen TEXT DEFAULT 'CRC',
            monto_usd_debe REAL DEFAULT 0.0,
            monto_usd_haber REAL DEFAULT 0.0,
            tipo_cambio_aplicado REAL DEFAULT 1.0
        )
        """
    )
    cur.execute(
        """
        CREATE TABLE IF NOT EXISTS config_mapeo_iva_empresa (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            empresa_id INTEGER NOT NULL,
            tarifa_key TEXT NOT NULL,
            codigo_cuenta_debe TEXT DEFAULT '',
            codigo_cuenta_base TEXT DEFAULT '',
            codigo_cuenta_iva TEXT DEFAULT '',
            modo_calculo TEXT DEFAULT 'Base gravada + IVA calculado (no restar IVA a la base)',
            prefijo_concepto TEXT DEFAULT 'Movimientos acumulados del día',
            UNIQUE(empresa_id, tarifa_key)
        )
        """
    )
    cur.execute(
        """
        CREATE TABLE IF NOT EXISTS conciliaciones_bancarias (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            empresa_id INTEGER NOT NULL,
            cuenta_id INTEGER NOT NULL,
            anio INTEGER NOT NULL,
            mes INTEGER NOT NULL,
            fecha_desde TEXT,
            fecha_hasta TEXT,
            saldo_banco REAL DEFAULT 0.0,
            saldo_libros_ini REAL DEFAULT 0.0,
            saldo_libros_fin REAL DEFAULT 0.0,
            saldo_conciliado REAL DEFAULT 0.0,
            diferencia REAL DEFAULT 0.0,
            fecha_actualizacion TEXT
        )
        """
    )
    cur.execute(
        """
        CREATE TABLE IF NOT EXISTS declaraciones_iva (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            empresa_id INTEGER NOT NULL,
            periodo TEXT NOT NULL,
            ventas_gravadas REAL DEFAULT 0.0,
            debito_fiscal REAL DEFAULT 0.0,
            compras_gravadas REAL DEFAULT 0.0,
            credito_fiscal REAL DEFAULT 0.0,
            saldo_favor_ant REAL DEFAULT 0.0,
            impuesto_pagar REAL DEFAULT 0.0,
            fecha_guardado TEXT
        )
        """
    )
    cur.execute(
        """
        CREATE TABLE IF NOT EXISTS declaraciones_renta (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            empresa_id INTEGER NOT NULL,
            periodo_fiscal TEXT NOT NULL,
            ingresos_brutos REAL DEFAULT 0.0,
            costos_gastos REAL DEFAULT 0.0,
            utilidad_contable REAL DEFAULT 0.0,
            ajustes_fiscales REAL DEFAULT 0.0,
            renta_liquida REAL DEFAULT 0.0,
            impuesto_renta REAL DEFAULT 0.0,
            fecha_guardado TEXT
        )
        """
    )

    asegurar_columna_activa_empresas(conn)

    cols_cab = {r[1] for r in conn.execute("PRAGMA table_info(asientos_cabecera)").fetchall()}
    if "moneda_dig" not in cols_cab:
        conn.execute("ALTER TABLE asientos_cabecera ADD COLUMN moneda_dig TEXT DEFAULT 'CRC'")
    if "tipo_cambio_bccr" not in cols_cab:
        conn.execute("ALTER TABLE asientos_cabecera ADD COLUMN tipo_cambio_bccr REAL DEFAULT 1.0")
    if "modalidad_tc" not in cols_cab:
        conn.execute("ALTER TABLE asientos_cabecera ADD COLUMN modalidad_tc TEXT DEFAULT 'N/A'")
    if "huella_origen" not in cols_cab:
        conn.execute("ALTER TABLE asientos_cabecera ADD COLUMN huella_origen TEXT")

    cols_det = {r[1] for r in conn.execute("PRAGMA table_info(asientos_detalle)").fetchall()}
    if "codigo_cuenta_pendiente" not in cols_det:
        conn.execute("ALTER TABLE asientos_detalle ADD COLUMN codigo_cuenta_pendiente TEXT DEFAULT ''")
    if "tarifa_iva" not in cols_det:
        conn.execute("ALTER TABLE asientos_detalle ADD COLUMN tarifa_iva TEXT DEFAULT 'SIN_IVA'")
    if "moneda_origen" not in cols_det:
        conn.execute("ALTER TABLE asientos_detalle ADD COLUMN moneda_origen TEXT DEFAULT 'CRC'")
    if "monto_usd_debe" not in cols_det:
        conn.execute("ALTER TABLE asientos_detalle ADD COLUMN monto_usd_debe REAL DEFAULT 0.0")
    if "monto_usd_haber" not in cols_det:
        conn.execute("ALTER TABLE asientos_detalle ADD COLUMN monto_usd_haber REAL DEFAULT 0.0")
    if "tipo_cambio_aplicado" not in cols_det:
        conn.execute("ALTER TABLE asientos_detalle ADD COLUMN tipo_cambio_aplicado REAL DEFAULT 1.0")

    info_det = conn.execute("PRAGMA table_info(asientos_detalle)").fetchall()
    col_cuenta_notnull = any(r[1] == "cuenta_id" and int(r[3]) == 1 for r in info_det)
    if col_cuenta_notnull:
        conn.execute("PRAGMA foreign_keys = OFF;")
        cur.execute(
            """
            CREATE TABLE IF NOT EXISTS asientos_detalle_new (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                asiento_id INTEGER NOT NULL,
                cuenta_id INTEGER,
                codigo_cuenta_pendiente TEXT DEFAULT '',
                tarifa_iva TEXT DEFAULT 'SIN_IVA',
                debe REAL DEFAULT 0.0,
                haber REAL DEFAULT 0.0,
                conciliado INTEGER DEFAULT 0,
                moneda_origen TEXT DEFAULT 'CRC',
                monto_usd_debe REAL DEFAULT 0.0,
                monto_usd_haber REAL DEFAULT 0.0,
                tipo_cambio_aplicado REAL DEFAULT 1.0
            )
            """
        )
        cur.execute(
            """
            INSERT INTO asientos_detalle_new (
                id, asiento_id, cuenta_id, codigo_cuenta_pendiente, tarifa_iva,
                debe, haber, conciliado, moneda_origen, monto_usd_debe,
                monto_usd_haber, tipo_cambio_aplicado
            )
            SELECT
                id, asiento_id, cuenta_id,
                COALESCE(codigo_cuenta_pendiente, ''),
                COALESCE(tarifa_iva, 'SIN_IVA'),
                COALESCE(debe, 0.0), COALESCE(haber, 0.0), COALESCE(conciliado, 0),
                COALESCE(moneda_origen, 'CRC'), COALESCE(monto_usd_debe, 0.0),
                COALESCE(monto_usd_haber, 0.0), COALESCE(tipo_cambio_aplicado, 1.0)
            FROM asientos_detalle
            """
        )
        cur.execute("DROP TABLE asientos_detalle;")
        cur.execute("ALTER TABLE asientos_detalle_new RENAME TO asientos_detalle;")
        conn.commit()
        conn.execute("PRAGMA foreign_keys = ON;")

    conn.commit()


def ejecutar_backup_automatico(db_path, motivo="backup"):
    os.makedirs("backups", exist_ok=True)
    ts = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
    ruta_zip = os.path.join("backups", f"{motivo}_contable_{ts}.zip")
    with zipfile.ZipFile(ruta_zip, "w", zipfile.ZIP_DEFLATED) as zf:
        if os.path.exists(db_path):
            zf.write(db_path, arcname=os.path.basename(db_path))
        for archivo in os.listdir("."):
            if archivo.endswith(".py"):
                zf.write(archivo, arcname=archivo)
    return ruta_zip


def restaurar_bd_desde_zip(ruta_zip, db_path):
    if os.path.exists(db_path):
        ejecutar_backup_automatico(db_path, motivo="pre_restaurar")
    with zipfile.ZipFile(ruta_zip, "r") as zf:
        objetivo = next(
            (n for n in zf.namelist() if os.path.basename(n) == os.path.basename(db_path)),
            None,
        )
        if not objetivo:
            return False, "El ZIP no contiene sistema_contable.db."
        contenido = zf.read(objetivo)
    with open(db_path, "wb") as f:
        f.write(contenido)
    return True, f"Base de datos restaurada desde {os.path.basename(ruta_zip)}."


def _sincronizar_sheets_seguro(conn, accion="subir"):
    try:
        if accion == "bajar" and os.path.exists(DB_PATH) and os.path.getsize(DB_PATH) > 0:
            ejecutar_backup_automatico(DB_PATH, motivo="pre_bajar_nube")
        res = subir_bd_a_sheets(conn) if accion == "subir" else forzar_refresco_desde_sheets(conn)
        ts = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        if isinstance(res, tuple) and len(res) >= 2:
            ok, msg = bool(res[0]), str(res[1])
        elif res is False:
            ok, msg = False, "La sincronización devolvió False."
        else:
            ok, msg = True, "Sincronización completada."
        st.session_state["ultimo_sync_sheets"] = {"accion": accion, "ok": ok, "msg": msg, "ts": ts}
        return ok, msg
    except Exception as exc:
        ts = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        msg = f"Error en sync_sheets ({accion}): {exc}"
        st.session_state["ultimo_sync_sheets"] = {"accion": accion, "ok": False, "msg": msg, "ts": ts}
        return False, msg


def guardar_y_sincronizar(conn, sincronizar_nube=False):
    """Guarda siempre en SQLite local; la subida a Sheets es explícita para evitar reversiones."""
    conn.commit()
    if sincronizar_nube:
        if os.path.exists(DB_PATH) and os.path.getsize(DB_PATH) > 0:
            ejecutar_backup_automatico(DB_PATH, motivo="pre_subir_nube")
        _sincronizar_sheets_seguro(conn, accion="subir")


conn = obtener_conexion()
asegurar_esquema_base(conn)
tc_bccr.asegurar_tabla_tc(conn)

# Solo descargar desde nube si la BD local aún no existe o está vacía
if not os.path.exists(DB_PATH) or os.path.getsize(DB_PATH) == 0:
    inicializar_y_descargar_bd(conn)
    asegurar_esquema_base(conn)

TARIFAS_IVA_CR = {
    "IVA 13% (General)": 0.13,
    "IVA 4% (Servicios salud / especiales)": 0.04,
    "IVA 2% (Medicamentos / seguros / canasta especial)": 0.02,
    "IVA 1% (Canasta básica / insumos agrícolas)": 0.01,
    "Exento (0% IVA)": 0.0,
    "Sin IVA / No sujeto": 0.0,
}


def _recolectar_claves_recursivas(obj, prefijo=""):
    claves = set()
    if isinstance(obj, Mapping):
        for k, v in obj.items():
            k_str = str(k).strip().lower()
            ruta = f"{prefijo}.{k_str}" if prefijo else k_str
            claves.add(ruta)
            claves.add(k_str)
            claves.update(_recolectar_claves_recursivas(v, ruta))
    return claves


def _estado_secrets_sheets():
    try:
        keys = set(st.secrets.keys())
    except Exception:
        keys = set()

    claves_raiz = {
        "gcp_service_account",
        "google_credentials",
        "credentials",
        "service_account",
        "sheets",
        "spreadsheet_id",
        "gsheets_spreadsheet_id",
    }
    tiene_gcp = bool(keys & claves_raiz)

    if not tiene_gcp and "connections" in keys:
        try:
            todas_subclaves = _recolectar_claves_recursivas(st.secrets["connections"], "connections")
            pistas = {
                "spreadsheet",
                "spreadsheet_id",
                "url",
                "private_key",
                "client_email",
                "service_account",
                "gsheets",
                "sheets",
                "credentials",
            }
            if any(p in c for c in todas_subclaves for p in pistas):
                tiene_gcp = True
        except Exception:
            pass

    return tiene_gcp, sorted(keys)


def obtener_empresas(conn):
    asegurar_columna_activa_empresas(conn)
    df = pd.read_sql_query(
        "SELECT * FROM empresas WHERE COALESCE(activa, 1) = 1 ORDER BY razon_social",
        conn,
    )
    if df.empty:
        df = pd.read_sql_query("SELECT * FROM empresas ORDER BY razon_social", conn)
    return df


def obtener_todas_empresas(conn):
    asegurar_columna_activa_empresas(conn)
    return pd.read_sql_query("SELECT * FROM empresas ORDER BY id DESC", conn)


def obtener_catalogo(conn, empresa_id):
    return pd.read_sql_query(
        "SELECT id, codigo, nombre, tipo, acepta_movimiento FROM catalogo_cuentas WHERE empresa_id = ? ORDER BY codigo",
        conn, params=(int(empresa_id),),
    )


def obtener_alias_codigos(conn, empresa_id):
    df = pd.read_sql_query(
        "SELECT codigo_origen, codigo_destino FROM alias_codigos_cuenta WHERE empresa_id = ?",
        conn, params=(int(empresa_id),),
    )
    return {str(r["codigo_origen"]).strip(): str(r["codigo_destino"]).strip() for _, r in df.iterrows()}


def _auditar_asientos_descuadrados(conn, empresa_id):
    return pd.read_sql_query(
        """
        SELECT ac.num_asiento AS "Asiento", ac.fecha AS "Fecha", ac.concepto AS "Concepto",
               ROUND(COALESCE(SUM(ad.debe), 0.0), 2) AS "Debe (₡)",
               ROUND(COALESCE(SUM(ad.haber), 0.0), 2) AS "Haber (₡)",
               ROUND(COALESCE(SUM(ad.debe), 0.0) - COALESCE(SUM(ad.haber), 0.0), 2) AS "Diferencia"
        FROM asientos_cabecera ac
        LEFT JOIN asientos_detalle ad ON ac.id = ad.asiento_id
        WHERE ac.empresa_id = ?
        GROUP BY ac.id
        HAVING ABS("Debe (₡)" - "Haber (₡)") >= 0.02
        ORDER BY ac.fecha DESC, ac.num_asiento DESC
        """,
        conn,
        params=(int(empresa_id),),
    )


def cuenta_tiene_uso_o_saldo(conn, empresa_id, cuenta_id):
    eid = int(empresa_id)
    cid = int(cuenta_id)
    motivos = []

    row_si = conn.execute(
        """
        SELECT COUNT(*), COALESCE(SUM(debe), 0.0), COALESCE(SUM(haber), 0.0)
        FROM saldos_iniciales WHERE empresa_id = ? AND cuenta_id = ?
        """,
        (eid, cid),
    ).fetchone()
    if row_si and (int(row_si[0]) > 0) and (abs(float(row_si[1])) > 0.005 or abs(float(row_si[2])) > 0.005):
        motivos.append(f"saldo inicial (Debe ₡{float(row_si[1]):,.2f} / Haber ₡{float(row_si[2]):,.2f})")

    row_mov = conn.execute(
        """
        SELECT COUNT(*), COALESCE(SUM(ad.debe), 0.0), COALESCE(SUM(ad.haber), 0.0)
        FROM asientos_detalle ad JOIN asientos_cabecera ac ON ad.asiento_id = ac.id
        WHERE ac.empresa_id = ? AND ad.cuenta_id = ?
        """,
        (eid, cid),
    ).fetchone()
    if row_mov and int(row_mov[0]) > 0:
        motivos.append(f"{int(row_mov[0])} movimiento(s) en diario")

    row_conc = conn.execute(
        "SELECT COUNT(*) FROM conciliaciones_bancarias WHERE empresa_id = ? AND cuenta_id = ?",
        (eid, cid),
    ).fetchone()
    if row_conc and int(row_conc[0]) > 0:
        motivos.append(f"{int(row_conc[0])} conciliación(es) bancaria(s)")

    row_cta = conn.execute(
        "SELECT codigo FROM catalogo_cuentas WHERE empresa_id = ? AND id = ?",
        (eid, cid),
    ).fetchone()
    if row_cta and str(row_cta[0] or "").strip():
        cod = str(row_cta[0]).strip()
        row_iva = conn.execute(
            """
            SELECT COUNT(*) FROM config_mapeo_iva_empresa
            WHERE empresa_id = ?
              AND (TRIM(codigo_cuenta_debe) = ? OR TRIM(codigo_cuenta_base) = ? OR TRIM(codigo_cuenta_iva) = ?)
            """,
            (eid, cod, cod, cod),
        ).fetchone()
        if row_iva and int(row_iva[0]) > 0:
            motivos.append("mapeo de IVA configurado")

    return (len(motivos) > 0), motivos


def actualizar_cuenta_catalogo(conn, empresa_id, cuenta_id, codigo_nuevo, nombre_nuevo, tipo_nuevo, acepta_movimiento, actualizar_global=False):
    eid, cid = int(empresa_id), int(cuenta_id)
    cod_new, nom_new = str(codigo_nuevo or "").strip(), str(nombre_nuevo or "").strip()
    tipo_new, acepta_new = str(tipo_nuevo or "").strip(), int(acepta_movimiento)
    if not cod_new or not nom_new:
        return False, "El código y el nombre de la cuenta son obligatorios."
    row_orig = conn.execute("SELECT codigo FROM catalogo_cuentas WHERE empresa_id = ? AND id = ?", (eid, cid)).fetchone()
    if not row_orig:
        return False, "No se encontró la cuenta seleccionada."
    cod_ant = str(row_orig[0] or "").strip()
    duplicado = conn.execute("SELECT id, codigo, nombre FROM catalogo_cuentas WHERE empresa_id = ? AND codigo = ? AND id != ?", (eid, cod_new, cid)).fetchone()
    if duplicado:
        return False, f"Ya existe otra cuenta con el código '{cod_new}'."
    cur = conn.cursor()
    cur.execute("UPDATE catalogo_cuentas SET codigo = ?, nombre = ?, tipo = ?, acepta_movimiento = ? WHERE empresa_id = ? AND id = ?", (cod_new, nom_new, tipo_new, acepta_new, eid, cid))
    if cod_ant != cod_new:
        cur.execute("UPDATE asientos_detalle SET cuenta_id = ?, codigo_cuenta_pendiente = '' WHERE TRIM(COALESCE(codigo_cuenta_pendiente, '')) = ? AND asiento_id IN (SELECT id FROM asientos_cabecera WHERE empresa_id = ?)", (cid, cod_ant, eid))
    if actualizar_global:
        sincronizar_cuenta_global_a_empresas(conn, cod_new, nom_new, tipo_new, acepta_new)
    guardar_y_sincronizar(conn)
    return True, f"Cuenta actualizada a '{cod_new} - {nom_new}'."


def eliminar_cuenta_segura(conn, empresa_id, cuenta_id):
    bloqueada, motivos = cuenta_tiene_uso_o_saldo(conn, empresa_id, cuenta_id)
    if bloqueada:
        return False, "No se puede borrar la cuenta porque tiene: " + "; ".join(motivos) + "."
    conn.execute("DELETE FROM catalogo_cuentas WHERE empresa_id = ? AND id = ?", (int(empresa_id), int(cuenta_id)))
    guardar_y_sincronizar(conn)
    return True, "Cuenta eliminada del catálogo de la empresa."


def sincronizar_catalogo_espejo_seguro(conn, empresa_origen_id, excluir_sin_uso_si_falta_en_origen=True):
    df_orig = obtener_catalogo(conn, empresa_origen_id)
    if df_orig.empty:
        return {"actualizadas": 0, "eliminadas": 0, "bloqueadas": []}
    codigos_origen = {str(r["codigo"]).strip() for _, r in df_orig.iterrows()}
    cur = conn.cursor()
    actualizadas = eliminadas = 0
    bloqueadas = []
    for _, r in df_orig.iterrows():
        sincronizar_cuenta_global_a_empresas(conn, r["codigo"], r["nombre"], r["tipo"], int(r["acepta_movimiento"]))
        actualizadas += 1
    if excluir_sin_uso_si_falta_en_origen:
        for eid, razon in cur.execute("SELECT id, razon_social FROM empresas WHERE id != ?", (int(empresa_origen_id),)).fetchall():
            for cid, cod, nom in cur.execute("SELECT id, codigo, nombre FROM catalogo_cuentas WHERE empresa_id = ?", (int(eid),)).fetchall():
                cod_s = str(cod or "").strip()
                if cod_s not in codigos_origen:
                    uso, motivos = cuenta_tiene_uso_o_saldo(conn, eid, cid)
                    if uso:
                        bloqueadas.append(f"{razon} — {cod_s} ({nom}): {', '.join(motivos)}")
                    else:
                        cur.execute("DELETE FROM catalogo_cuentas WHERE empresa_id = ? AND id = ?", (int(eid), int(cid)))
                        eliminadas += 1
    guardar_y_sincronizar(conn)
    return {"actualizadas": actualizadas, "eliminadas": eliminadas, "bloqueadas": bloqueadas}


def corregir_codigo_en_cascada(conn, empresa_id, codigo_erroneo, codigo_destino, guardar_regla_permanente=True, aplicar_a_todas_empresas=False):
    cod_err, cod_dst = str(codigo_erroneo or "").strip(), str(codigo_destino or "").strip()
    if not cod_err or not cod_dst or cod_err == cod_dst:
        return False, "Revise el código erróneo y el destino."
    empresas_ids = [int(r[0]) for r in conn.execute("SELECT id FROM empresas").fetchall()] if aplicar_a_todas_empresas else [int(empresa_id)]
    cur = conn.cursor()
    lineas_actualizadas = mapeos_actualizados = 0
    for eid in empresas_ids:
        row_cta = cur.execute("SELECT id FROM catalogo_cuentas WHERE empresa_id = ? AND codigo = ?", (eid, cod_dst)).fetchone()
        if not row_cta:
            return False, f"El código destino '{cod_dst}' no existe en la empresa ID {eid}."
        cid_dst = int(row_cta[0])
        if guardar_regla_permanente:
            cur.execute("INSERT INTO alias_codigos_cuenta (empresa_id, codigo_origen, codigo_destino) VALUES (?, ?, ?) ON CONFLICT(empresa_id, codigo_origen) DO UPDATE SET codigo_destino = excluded.codigo_destino", (eid, cod_err, cod_dst))
        res_det = cur.execute("UPDATE asientos_detalle SET cuenta_id = ?, codigo_cuenta_pendiente = '' WHERE TRIM(COALESCE(codigo_cuenta_pendiente, '')) = ? AND asiento_id IN (SELECT id FROM asientos_cabecera WHERE empresa_id = ?)", (cid_dst, cod_err, eid))
        lineas_actualizadas += int(res_det.rowcount or 0)
        res_map = cur.execute("UPDATE config_mapeo_iva_empresa SET codigo_cuenta_debe = CASE WHEN TRIM(codigo_cuenta_debe) = ? THEN ? ELSE codigo_cuenta_debe END, codigo_cuenta_base = CASE WHEN TRIM(codigo_cuenta_base) = ? THEN ? ELSE codigo_cuenta_base END, codigo_cuenta_iva = CASE WHEN TRIM(codigo_cuenta_iva) = ? THEN ? ELSE codigo_cuenta_iva END WHERE empresa_id = ?", (cod_err, cod_dst, cod_err, cod_dst, cod_err, cod_dst, eid))
        mapeos_actualizados += int(res_map.rowcount or 0)
    guardar_y_sincronizar(conn)
    return True, f"Corrección aplicada: {lineas_actualizadas} línea(s) y {mapeos_actualizados} mapeo(s) IVA."


def obtener_mapeo_iva_guardado(conn, empresa_id):
    df = pd.read_sql_query("SELECT tarifa_key, codigo_cuenta_debe, codigo_cuenta_base, codigo_cuenta_iva, modo_calculo, prefijo_concepto FROM config_mapeo_iva_empresa WHERE empresa_id = ?", conn, params=(int(empresa_id),))
    return {str(r["tarifa_key"]): {"debe": str(r["codigo_cuenta_debe"] or "").strip(), "base": str(r["codigo_cuenta_base"] or "").strip(), "iva": str(r["codigo_cuenta_iva"] or "").strip(), "modo_calculo": str(r["modo_calculo"] or "").strip(), "prefijo_concepto": str(r["prefijo_concepto"] or "").strip()} for _, r in df.iterrows()}


def guardar_mapeo_iva_empresa(conn, empresa_id, filas_mapeo, modo_calculo, prefijo_concepto, copiar_a_todas=False):
    empresas_ids = [int(r[0]) for r in conn.execute("SELECT id FROM empresas").fetchall()] if copiar_a_todas else [int(empresa_id)]
    cur = conn.cursor()
    for eid in empresas_ids:
        for tk, vals in filas_mapeo.items():
            cur.execute("INSERT INTO config_mapeo_iva_empresa (empresa_id, tarifa_key, codigo_cuenta_debe, codigo_cuenta_base, codigo_cuenta_iva, modo_calculo, prefijo_concepto) VALUES (?, ?, ?, ?, ?, ?, ?) ON CONFLICT(empresa_id, tarifa_key) DO UPDATE SET codigo_cuenta_debe = excluded.codigo_cuenta_debe, codigo_cuenta_base = excluded.codigo_cuenta_base, codigo_cuenta_iva = excluded.codigo_cuenta_iva, modo_calculo = excluded.modo_calculo, prefijo_concepto = excluded.prefijo_concepto", (eid, tk, str(vals.get("debe") or "").strip(), str(vals.get("base") or "").strip(), str(vals.get("iva") or "").strip(), str(modo_calculo or "").strip(), str(prefijo_concepto or "").strip()))
    guardar_y_sincronizar(conn)


def _indice_cuenta_por_codigo(lista_ctas, mapa_lbl_a_cod, codigo_buscado, fallback=0):
    if not codigo_buscado:
        return fallback
    for i, lbl in enumerate(lista_ctas):
        if mapa_lbl_a_cod.get(lbl) == codigo_buscado:
            return i
    return fallback


def sincronizar_cuenta_global_a_empresas(conn, codigo, nombre, tipo, acepta_movimiento=1):
    cod, nom, tp, acepta = str(codigo or "").strip(), str(nombre or "").strip(), str(tipo or "").strip(), int(acepta_movimiento)
    if not cod or not nom:
        return 0
    cur = conn.cursor()
    cur.execute("INSERT INTO plantilla_catalogo_cuentas (codigo, nombre, tipo, acepta_movimiento) VALUES (?, ?, ?, ?) ON CONFLICT(codigo) DO UPDATE SET nombre = excluded.nombre, tipo = excluded.tipo, acepta_movimiento = excluded.acepta_movimiento", (cod, nom, tp, acepta))
    empresas_ids = [int(r[0]) for r in cur.execute("SELECT id FROM empresas").fetchall()]
    afectadas = 0
    for eid in empresas_ids:
        row = cur.execute("SELECT id FROM catalogo_cuentas WHERE empresa_id = ? AND codigo = ?", (eid, cod)).fetchone()
        if row:
            cid = int(row[0])
            cur.execute("UPDATE catalogo_cuentas SET nombre = ?, tipo = ?, acepta_movimiento = ? WHERE id = ?", (nom, tp, acepta, cid))
        else:
            cur.execute("INSERT INTO catalogo_cuentas (empresa_id, codigo, nombre, tipo, acepta_movimiento) VALUES (?, ?, ?, ?, ?)", (eid, cod, nom, tp, acepta))
            cid = int(cur.lastrowid)
            afectadas += 1
        cur.execute("UPDATE asientos_detalle SET cuenta_id = ?, codigo_cuenta_pendiente = '' WHERE codigo_cuenta_pendiente = ? AND asiento_id IN (SELECT id FROM asientos_cabecera WHERE empresa_id = ?)", (cid, cod, eid))
    return afectadas


def sincronizar_catalogo_completo_a_todas_empresas(conn, empresa_origen_id):
    df_cat = obtener_catalogo(conn, empresa_origen_id)
    if df_cat.empty:
        return 0, 0
    nuevas = sum(sincronizar_cuenta_global_a_empresas(conn, r["codigo"], r["nombre"], r["tipo"], int(r["acepta_movimiento"])) for _, r in df_cat.iterrows())
    guardar_y_sincronizar(conn)
    return len(df_cat), nuevas


def crear_cuenta_catalogo(conn, empresa_id, codigo, nombre, tipo, acepta_movimiento=1, global_todas_empresas=True):
    cod, nom = str(codigo or "").strip(), str(nombre or "").strip()
    if not cod or not nom:
        return False, "El código y el nombre son obligatorios."
    if global_todas_empresas:
        nuevas = sincronizar_cuenta_global_a_empresas(conn, cod, nom, tipo, acepta_movimiento)
        guardar_y_sincronizar(conn)
        return True, f"Cuenta '{cod} - {nom}' guardada como global ({nuevas} empresa(s) nueva(s))."
    if not pd.read_sql_query("SELECT id FROM catalogo_cuentas WHERE empresa_id = ? AND codigo = ?", conn, params=(int(empresa_id), cod)).empty:
        return False, f"El código '{cod}' ya existe."
    cur = conn.cursor()
    cur.execute("INSERT INTO catalogo_cuentas (empresa_id, codigo, nombre, tipo, acepta_movimiento) VALUES (?, ?, ?, ?, ?)", (int(empresa_id), cod, nom, str(tipo).strip(), int(acepta_movimiento)))
    cid = cur.lastrowid
    cur.execute("UPDATE asientos_detalle SET cuenta_id = ?, codigo_cuenta_pendiente = '' WHERE codigo_cuenta_pendiente = ? AND asiento_id IN (SELECT id FROM asientos_cabecera WHERE empresa_id = ?)", (int(cid), cod, int(empresa_id)))
    guardar_y_sincronizar(conn)
    return True, f"Cuenta '{cod} - {nom}' creada."


def renderizar_bloque_correccion_cascada(conn, empresa_id, codigos_detectados=None, key_prefix="cascada", titulo="🛠️ Corregir Código Inconsistente en Cascada", expanded=False):
    df_cat = obtener_catalogo(conn, empresa_id)
    if df_cat.empty:
        return
    pendientes_bd = [r[0] for r in conn.execute("SELECT DISTINCT TRIM(ad.codigo_cuenta_pendiente) FROM asientos_detalle ad JOIN asientos_cabecera ac ON ad.asiento_id = ac.id WHERE ac.empresa_id = ? AND ad.cuenta_id IS NULL AND TRIM(COALESCE(ad.codigo_cuenta_pendiente, '')) != ''", (int(empresa_id),)).fetchall()]
    lista_cods = sorted({str(c).strip() for c in (list(codigos_detectados or []) + pendientes_bd) if str(c).strip()})
    opc_cat = {f"{r['codigo']} - {r['nombre']}": str(r["codigo"]).strip() for _, r in df_cat.iterrows()}
    with st.expander(titulo, expanded=expanded or bool(lista_cods)):
        with st.form(f"form_cascada_{key_prefix}"):
            c1, c2 = st.columns(2)
            sel_cod = c1.selectbox("Código detectado:", ["(Escribir abajo)"] + lista_cods, key=f"{key_prefix}_sel")
            cod_err_input = c2.text_input("O escriba código erróneo:", value="" if sel_cod == "(Escribir abajo)" else sel_cod, key=f"{key_prefix}_err")
            cta_dst_lbl = st.selectbox("Cuenta correcta destino:", list(opc_cat.keys()), key=f"{key_prefix}_dst")
            ch1, ch2 = st.columns(2)
            guardar_alias = ch1.checkbox("Guardar regla para futuras cargas", value=True, key=f"{key_prefix}_alias")
            todas_emp = ch2.checkbox("Aplicar a TODAS las empresas", value=False, key=f"{key_prefix}_todas")
            if st.form_submit_button("⚡ Corregir en Cascada", type="primary"):
                cod_origen = cod_err_input.strip() or ("" if sel_cod == "(Escribir abajo)" else sel_cod)
                ok, msg = corregir_codigo_en_cascada(conn, empresa_id, cod_origen, opc_cat[cta_dst_lbl], guardar_alias, todas_emp)
                (st.success if ok else st.error)(msg)
                if ok:
                    st.rerun()


def renderizar_bloque_crear_cuenta_rapida(conn, empresa_id, key_prefix="rapida", codigos_faltantes=None, titulo="➕ Crear Cuenta Rápida", expanded=False):
    codigos_faltantes = sorted({str(c).strip() for c in (codigos_faltantes or []) if str(c).strip()})
    with st.expander(titulo, expanded=expanded or bool(codigos_faltantes)):
        cod_sugerido = ""
        if codigos_faltantes:
            sel_falt = st.selectbox("Códigos faltantes:", ["(Escribir manualmente)"] + codigos_faltantes, key=f"{key_prefix}_sel_faltante")
            if sel_falt != "(Escribir manualmente)":
                cod_sugerido = sel_falt
        with st.form(f"form_cuenta_{key_prefix}", clear_on_submit=True):
            rc1, rc2, rc3, rc4 = st.columns([2, 4, 2, 2])
            r_cod = rc1.text_input("Código *", value=cod_sugerido, key=f"{key_prefix}_cod")
            r_nom = rc2.text_input("Nombre *", key=f"{key_prefix}_nom")
            r_tipo = rc3.selectbox("Tipo", ["Gasto", "Costo", "Ingreso", "Activo", "Pasivo", "Patrimonio"], key=f"{key_prefix}_tipo")
            r_mov = rc4.selectbox("Acepta Movimiento", ["Sí (Detalle)", "No (Título/Mayor)"], key=f"{key_prefix}_mov")
            global_chk = st.checkbox("Compartir con TODAS las empresas", value=True, key=f"{key_prefix}_global")
            if st.form_submit_button("⚡ Crear y Vincular", type="primary"):
                ok, msg = crear_cuenta_catalogo(conn, empresa_id, r_cod, r_nom, r_tipo, 1 if r_mov.startswith("Sí") else 0, global_todas_empresas=global_chk)
                (st.success if ok else st.error)(msg)
                if ok:
                    st.rerun()


def renderizar_cuadro_unico_catalogo(conn, empresa_id, key_prefix="cat_unico"):
    df_cat = obtener_catalogo(conn, empresa_id)
    tipos_disp = ["Activo", "Pasivo", "Patrimonio", "Ingreso", "Costo", "Gasto"]
    st.markdown("### 📒 Gestión de Cuenta Contable (Crear / Modificar / Borrar)")
    accion = st.radio("Acción:", ["➕ Crear nueva cuenta", "✏️ Modificar cuenta existente", "🗑️ Borrar cuenta existente"], horizontal=True, key=f"{key_prefix}_accion")
    if accion == "➕ Crear nueva cuenta":
        with st.form(f"form_crear_{key_prefix}", clear_on_submit=True):
            c1, c2, c3, c4 = st.columns([2, 4, 2, 2])
            cod = c1.text_input("Código *", key=f"{key_prefix}_c_cod")
            nom = c2.text_input("Nombre *", key=f"{key_prefix}_c_nom")
            tipo = c3.selectbox("Tipo", tipos_disp, index=5, key=f"{key_prefix}_c_tipo")
            mov = c4.selectbox("Acepta Movimiento", ["Sí (Detalle)", "No (Título/Mayor)"], key=f"{key_prefix}_c_mov")
            compartir = st.checkbox("Compartir con TODAS las empresas", value=True, key=f"{key_prefix}_c_global")
            if st.form_submit_button("⚡ Crear Cuenta", type="primary"):
                ok, msg = crear_cuenta_catalogo(conn, empresa_id, cod, nom, tipo, 1 if mov.startswith("Sí") else 0, global_todas_empresas=compartir)
                (st.success if ok else st.error)(msg)
                if ok:
                    st.rerun()
        return
    if df_cat.empty:
        st.info("No hay cuentas registradas para esta empresa.")
        return
    opciones = {f"{r['codigo']} - {r['nombre']} ({r['tipo']})": r.to_dict() for _, r in df_cat.iterrows()}
    sel_lbl = st.selectbox("Cuenta seleccionada:", list(opciones.keys()), key=f"{key_prefix}_sel")
    cta = opciones[sel_lbl]
    cid = int(cta["id"])
    uso_flag, motivos_uso = cuenta_tiene_uso_o_saldo(conn, empresa_id, cid)
    if accion == "✏️ Modificar cuenta existente":
        with st.form(f"form_mod_{key_prefix}"):
            c1, c2, c3, c4 = st.columns([2, 4, 2, 2])
            e_cod = c1.text_input("Código *", value=str(cta["codigo"]), key=f"{key_prefix}_e_cod")
            e_nom = c2.text_input("Nombre *", value=str(cta["nombre"]), key=f"{key_prefix}_e_nom")
            tipo_val = str(cta["tipo"] or "Gasto")
            e_tipo = c3.selectbox("Tipo", tipos_disp, index=tipos_disp.index(tipo_val) if tipo_val in tipos_disp else 0, key=f"{key_prefix}_e_tipo")
            e_mov = c4.selectbox("Acepta Movimiento", ["Sí (Detalle)", "No (Título/Mayor)"], index=0 if int(cta["acepta_movimiento"] or 0) == 1 else 1, key=f"{key_prefix}_e_mov")
            upd_global = st.checkbox("Propagar cambios a plantilla y todas las empresas", value=False, key=f"{key_prefix}_e_global")
            if st.form_submit_button("💾 Guardar Cambios", type="primary"):
                ok, msg = actualizar_cuenta_catalogo(conn, empresa_id, cid, e_cod, e_nom, e_tipo, 1 if e_mov.startswith("Sí") else 0, actualizar_global=upd_global)
                (st.success if ok else st.error)(msg)
                if ok:
                    st.rerun()
    else:
        st.info(f"Cuenta a borrar: **{cta['codigo']} - {cta['nombre']}** ({cta['tipo']})")
        if uso_flag:
            st.error("🔒 No se puede borrar porque tiene: " + "; ".join(motivos_uso) + ".")
        conf = st.checkbox(f"Confirmo borrar la cuenta '{cta['codigo']} - {cta['nombre']}' de esta empresa", disabled=uso_flag, key=f"{key_prefix}_conf_del")
        if st.button("🗑️ Borrar Cuenta", type="primary", disabled=(uso_flag or not conf), key=f"{key_prefix}_btn_del"):
            ok, msg = eliminar_cuenta_segura(conn, empresa_id, cid)
            (st.success if ok else st.error)(msg)
            if ok:
                st.rerun()


def _normalizar_texto_comparacion(texto):
    if not texto:
        return ""
    s = unicodedata.normalize("NFD", str(texto)).encode("ascii", "ignore").decode("utf-8").upper()
    s = re.sub(r"\b(S\.?A\.?|S\.?R\.?L\.?|LTDA\.?|LIMITADA|SOCIEDAD ANONIMA)\b", " ", s)
    s = re.sub(r"[^A-Z0-9\s]", " ", s)
    return " ".join(s.split())


def _verificar_cliente_en_archivo(df_crudo, empresa_info):
    if df_crudo is None or df_crudo.empty:
        return None, "", "Archivo vacío."
    lineas = []
    for idx in range(min(8, len(df_crudo))):
        for val in df_crudo.iloc[idx].tolist():
            if pd.notna(val):
                for sub in str(val).strip().splitlines():
                    if len(sub.strip()) >= 4:
                        lineas.append(sub.strip())
    razon = str(empresa_info.get("razon_social") or "").strip()
    comercial = str(empresa_info.get("nombre_comercial") or "").strip()
    cedula = re.sub(r"\D", "", str(empresa_info.get("cedula") or ""))
    candidatos = [c for c in [_normalizar_texto_comparacion(razon), _normalizar_texto_comparacion(comercial)] if len(c) >= 4]
    ignorar = {"ventas resumido", "resumen de ventas", "reporte de ventas", "fecha", "total", "subtotal", "comprobante", "factura", "moneda", "cliente", "receptor", "colones", "dolares"}
    posible = ""
    for l in lineas:
        n = _normalizar_texto_comparacion(l)
        if not n or len(n) < 5 or n.lower() in ignorar or re.match(r"^(DEL|AL|DESDE|HASTA|\d)", n):
            continue
        posible = l
        break
    texto_norm = " | ".join(_normalizar_texto_comparacion(l) for l in lineas[:12])
    texto_dig = re.sub(r"\D", "", " ".join(lineas[:12]))
    if cedula and len(cedula) >= 9 and cedula in texto_dig:
        return True, posible or razon, "Coincide por cédula."
    for c in candidatos:
        if c in texto_norm:
            return True, posible or razon, "Coincide con la empresa activa."
    if posible:
        return False, posible, f"El archivo es de '{posible}', empresa activa: '{razon}'."
    return None, "", "Sin emisor detectado."


def _leer_archivo_ingresos(archivo):
    nombre = str(getattr(archivo, "name", "") or "").lower()
    raw = archivo.getvalue()
    if nombre.endswith(".csv"):
        return pd.read_csv(io.BytesIO(raw), header=None)
    if nombre.endswith(".xlsx"):
        return pd.read_excel(io.BytesIO(raw), engine="openpyxl", header=None)
    try:
        return pd.read_excel(io.BytesIO(raw), engine="xlrd", header=None)
    except Exception:
        pass
    try:
        tablas = pd.read_html(io.BytesIO(raw))
        if tablas:
            return max(tablas, key=lambda t: len(t))
    except Exception:
        pass
    for sep in ("\t", ";", ","):
        for enc in ("utf-8-sig", "latin-1", "cp1252"):
            try:
                df_t = pd.read_csv(io.BytesIO(raw), sep=sep, encoding=enc, header=None)
                if df_t.shape[1] >= 2:
                    return df_t
            except Exception:
                continue
    raise ValueError("No se pudo leer el archivo.")


def _normalizar_tabla_ingresos(df_crudo):
    if df_crudo is None or df_crudo.empty:
        return df_crudo
    pistas = {"fecha", "date", "fec", "emision", "emisión", "monto", "total", "subtotal", "importe", "gravado", "exento", "iva", "impuesto", "descuento", "desc", "moneda", "cliente", "receptor", "comprobante", "documento", "clave", "tipo", "cargo", "1%", "2%", "4%", "13%", "tarifa"}
    mejor_f, mejor_p = 0, -1
    for idx in range(min(20, len(df_crudo))):
        vals = [str(x).strip().lower() for x in df_crudo.iloc[idx].tolist() if pd.notna(x)]
        p = sum(1 for v in vals if (v.replace(".", "").replace(":", "").strip() in pistas or any(k in v for k in pistas)))
        if p > mejor_p:
            mejor_p, mejor_f = p, idx
    if mejor_p >= 2:
        enc, vistos = [], {}
        for i, val in enumerate(df_crudo.iloc[mejor_f].tolist()):
            n = " ".join(str(val).split()) if pd.notna(val) and str(val).strip() else f"Columna_{i+1}"
            vistos[n] = vistos.get(n, 0) + 1
            enc.append(n if vistos[n] == 1 else f"{n}_{vistos[n]}")
        df_l = df_crudo.iloc[mejor_f + 1 :].copy()
        df_l.columns = enc
        return df_l.dropna(how="all").reset_index(drop=True)
    df_l = df_crudo.copy()
    df_l.columns = [f"Columna_{i+1}" for i in range(df_l.shape[1])]
    return df_l.dropna(how="all").reset_index(drop=True)


def _detectar_columna(columnas, candidatos, excluir=None):
    excl = set(excluir or [])
    col_map = {str(c).strip().lower(): c for c in columnas if c not in excl}
    for cand in candidatos:
        if cand in col_map:
            return col_map[cand]
    for c_low, c_orig in col_map.items():
        for cand in candidatos:
            if cand in c_low:
                return c_orig
    return None


def _detectar_columna_fecha_automatica(df):
    col_nom = _detectar_columna(df.columns, ["fecha", "emision", "emisión", "date", "fec", "dia", "día"])
    if col_nom:
        return col_nom
    mejor_col, mejor_v = None, 0
    for col in df.columns:
        if df[col].astype(str).str.strip().str.len().median() > 25:
            continue
        v = int(pd.to_datetime(df[col], format="mixed", dayfirst=True, errors="coerce").notna().sum())
        if v > mejor_v:
            mejor_v, mejor_col = v, col
    return mejor_col if mejor_v >= 1 else None


def _calcular_huella_diaria_detallada(empresa_id, fecha_dia, componentes_dict):
    partes = [f"{int(empresa_id)}", f"{fecha_dia}"] + [f"{k}:{componentes_dict[k]}" for k in sorted(componentes_dict.keys())]
    return hashlib.sha256("|".join(partes).encode("utf-8")).hexdigest()


def _buscar_asientos_diarios_previos(conn, empresa_id, fechas_lista, tipo_asiento_sel=None):
    if not fechas_lista:
        return pd.DataFrame(columns=["id", "num_asiento", "fecha", "tipo_asiento", "concepto", "monto_debe"])
    fechas_str = sorted({str(f) for f in fechas_lista})
    ph = ",".join(["?"] * len(fechas_str))
    return pd.read_sql_query(
        f"SELECT ac.id, ac.num_asiento, ac.fecha, ac.tipo_asiento, ac.concepto, COALESCE(SUM(ad.debe), 0.0) AS monto_debe FROM asientos_cabecera ac LEFT JOIN asientos_detalle ad ON ac.id = ad.asiento_id WHERE ac.empresa_id = ? AND ac.num_comprobante LIKE 'MOV-%' AND ac.fecha IN ({ph}) GROUP BY ac.id ORDER BY ac.fecha ASC, ac.num_asiento ASC",
        conn, params=[int(empresa_id)] + fechas_str,
    )


def _eliminar_asientos_por_ids(conn, ids_asientos):
    if not ids_asientos:
        return 0
    ids_limpios = [int(x) for x in ids_asientos]
    ph = ",".join(["?"] * len(ids_limpios))
    cur = conn.cursor()
    cur.execute(f"DELETE FROM asientos_detalle WHERE asiento_id IN ({ph})", ids_limpios)
    res = cur.execute(f"DELETE FROM asientos_cabecera WHERE id IN ({ph})", ids_limpios)
    return int(res.rowcount or 0)


def _convertir_serie_a_crc(conn, df_work, col_serie_nombre, col_moneda, col_tc, cache_tc_fecha):
    if not col_serie_nombre or col_serie_nombre == "(Ninguna)" or col_serie_nombre not in df_work.columns:
        n = len(df_work)
        return [0.0] * n, [0.0] * n, [1.0] * n
    vals = _limpiar_monto(df_work[col_serie_nombre])
    out_c, out_u, out_t = [], [], []
    for idx, (_, row) in enumerate(df_work.iterrows()):
        f_dt = row["_fecha_dt"]
        m = float(vals.iloc[idx])
        if row["_moneda"] == "USD":
            tc_val = None
            if col_tc:
                tc_cand = pd.to_numeric(row[col_tc], errors="coerce")
                if pd.notna(tc_cand) and float(tc_cand) > 0:
                    tc_val = float(tc_cand)
            if tc_val is None:
                if f_dt not in cache_tc_fecha:
                    tc_b, _ = tc_bccr.obtener_tc_bccr(conn, f_dt, tipo_tc="compra")
                    cache_tc_fecha[f_dt] = float(tc_b) if (tc_b and tc_b > 0) else 510.0
                tc_val = cache_tc_fecha[f_dt]
            out_c.append(round(m * tc_val, 2))
            out_u.append(round(m, 2))
            out_t.append(tc_val)
        else:
            out_c.append(round(m, 2))
            out_u.append(0.0)
            out_t.append(1.0)
    return out_c, out_u, out_t


def importar_movimientos_diarios_multiconcepto(
    conn, empresa_id, df_raw, col_fecha_sel, config_tarifas_iva,
    modo_calculo="Base gravada + IVA calculado (no restar IVA a la base)",
    col_desc_sel=None, col_otro_sel=None, cta_cobro_debe_id=None, cta_ingreso_haber_id=None,
    cta_descuento_id=None, cta_otro_id=None, lado_otro="Haber", lineas_adicionales=None,
    tipo_asiento_sel="Ingresos", usuario_crea="Lic. Roy F. Esquivel González",
    prefijo_concepto="Movimientos acumulados del día",
    politica_existentes="Reemplazar asientos existentes de esas fechas",
):
    if df_raw is None or df_raw.empty or not col_fecha_sel or not cta_cobro_debe_id or not cta_ingreso_haber_id:
        return False, "Revise archivo, fecha y cuentas base."
    col_moneda = _detectar_columna(df_raw.columns, ["moneda", "currency", "divisa"])
    col_tc = _detectar_columna(df_raw.columns, ["tipo_cambio", "tc", "tipocambio", "cambio"])
    col_cta_fila = _detectar_columna(df_raw.columns, ["codigo_cuenta", "cuenta_contable", "cod_cuenta", "codigo"])
    df_cat = obtener_catalogo(conn, empresa_id)
    mapa_cod = {str(r["codigo"]).strip(): int(r["id"]) for _, r in df_cat.iterrows()}
    alias_map = obtener_alias_codigos(conn, empresa_id)

    df_work = df_raw.copy()
    df_work["_fecha_dt"] = pd.to_datetime(df_work[col_fecha_sel], format="mixed", dayfirst=True, errors="coerce").dt.date
    df_work = df_work[df_work["_fecha_dt"].notna()].copy()
    if df_work.empty:
        return False, "Sin fechas válidas."
    df_work["_moneda"] = df_work[col_moneda].astype(str).str.strip().str.upper().apply(lambda m: "USD" if m in {"USD", "DOLARES", "DÓLARES", "$"} else "CRC") if col_moneda else "CRC"

    cache_tc = {}
    tarifa_keys = ["13%", "4%", "2%", "1%", "EXENTO", "SIN_IVA"]
    for tk in tarifa_keys:
        cfg = (config_tarifas_iva or {}).get(tk, {})
        b_c, b_u, b_t = _convertir_serie_a_crc(conn, df_work, cfg.get("col_base"), col_moneda, col_tc, cache_tc)
        i_c, i_u, _ = _convertir_serie_a_crc(conn, df_work, cfg.get("col_iva"), col_moneda, col_tc, cache_tc)
        df_work[f"_base_{tk}"], df_work[f"_base_usd_{tk}"], df_work[f"_tc_{tk}"] = b_c, b_u, b_t
        df_work[f"_iva_col_{tk}"], df_work[f"_iva_usd_{tk}"] = i_c, i_u

    d_c, _, _ = _convertir_serie_a_crc(conn, df_work, col_desc_sel, col_moneda, col_tc, cache_tc) if col_desc_sel else ([0.0] * len(df_work), None, None)
    df_work["_desc_crc"] = [abs(x) for x in d_c]
    o_c, _, _ = _convertir_serie_a_crc(conn, df_work, col_otro_sel, col_moneda, col_tc, cache_tc) if col_otro_sel else ([0.0] * len(df_work), None, None)
    df_work["_otro_crc"] = o_c

    if col_cta_fila:
        def _res(val):
            cod = str(val).strip() if pd.notna(val) else ""
            if not cod or cod.lower() in ("nan", "none"):
                return int(cta_ingreso_haber_id), ""
            cod_r = alias_map.get(cod, cod)
            if cod_r in mapa_cod:
                return int(mapa_cod[cod_r]), ""
            return None, cod
        r_cta = df_work[col_cta_fila].apply(_res)
        df_work["_cta_base_id"], df_work["_cod_pendiente"] = [x[0] for x in r_cta], [x[1] for x in r_cta]
    else:
        df_work["_cta_base_id"], df_work["_cod_pendiente"] = int(cta_ingreso_haber_id), ""

    extras_fijos = [{"cuenta_id": int(i["cuenta_id"]), "monto_crc": round(float(i.get("monto_crc") or 0.0), 2), "lado": i.get("lado", "Haber"), "descripcion": str(i.get("descripcion") or "Ajuste").strip()} for i in (lineas_adicionales or []) if round(float(i.get("monto_crc") or 0.0), 2) > 0 and i.get("cuenta_id")]
    fechas_arch = sorted({str(f) for f in df_work["_fecha_dt"].unique()})
    df_prev = _buscar_asientos_diarios_previos(conn, empresa_id, fechas_arch, tipo_asiento_sel)
    fechas_prev = set(df_prev["fecha"].astype(str).tolist()) if not df_prev.empty else set()
    modo_reemplazar = politica_existentes.startswith("Reemplazar")

    cur = conn.cursor()
    huellas = {r[0] for r in cur.execute("SELECT huella_origen FROM asientos_cabecera WHERE empresa_id = ? AND huella_origen IS NOT NULL", (int(empresa_id),)).fetchall()}
    reemplazados = 0
    if modo_reemplazar and not df_prev.empty:
        ids_b = [int(x) for x in df_prev["id"].tolist()]
        huellas -= {r[0] for r in cur.execute(f"SELECT huella_origen FROM asientos_cabecera WHERE id IN ({','.join(['?']*len(ids_b))}) AND huella_origen IS NOT NULL", ids_b).fetchall()}
        reemplazados = _eliminar_asientos_por_ids(conn, ids_b)
        conn.commit()

    sig_num = int(cur.execute("SELECT COALESCE(MAX(num_asiento), 0) FROM asientos_cabecera WHERE empresa_id = ?", (int(empresa_id),)).fetchone()[0]) + 1
    ahora = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    creados = omitidos = pend_total = 0
    tot_debe_g = 0.0
    tasa_map = {"13%": 0.13, "4%": 0.04, "2%": 0.02, "1%": 0.01, "EXENTO": 0.0, "SIN_IVA": 0.0}

    for fecha_dia, grp in df_work.groupby("_fecha_dt", sort=True):
        f_str = str(fecha_dia)
        if not modo_reemplazar and f_str in fechas_prev:
            omitidos += 1
            continue
        cant = len(grp)
        tot_desc = round(float(grp["_desc_crc"].sum()), 2)
        tot_otro = round(float(grp["_otro_crc"].sum()), 2)
        tot_b = tot_i = tot_u = 0.0
        desg, l_debe, l_haber = [], [], []
        debes_t = set()
        for tk in tarifa_keys:
            cfg = (config_tarifas_iva or {}).get(tk, {})
            b_tk = round(float(grp[f"_base_{tk}"].sum()), 2)
            ic_tk = round(float(grp[f"_iva_col_{tk}"].sum()), 2)
            u_tk = round(float((grp[f"_base_usd_{tk}"] + grp[f"_iva_usd_{tk}"]).sum()), 2)
            tot_u = round(tot_u + u_tk, 2)
            iva_tk = 0.0 if tk in ("EXENTO", "SIN_IVA") else (ic_tk if (cfg.get("col_iva") and cfg.get("col_iva") != "(Ninguna)" and ic_tk > 0) else round(b_tk * tasa_map[tk], 2)) if modo_calculo.startswith("Base gravada + IVA calculado") else ic_tk
            if b_tk == 0 and iva_tk == 0:
                continue
            tot_b = round(tot_b + b_tk, 2)
            tot_i = round(tot_i + iva_tk, 2)
            if cfg.get("cuenta_debe_id"):
                debes_t.add(int(cfg["cuenta_debe_id"]))
            if iva_tk > 0:
                desg.append(f"IVA {tk} ₡ {iva_tk:,.2f}")
                l_haber.append((cfg.get("cuenta_iva_id"), iva_tk, 0.0, f"IVA {tk}", ""))
            if b_tk > 0:
                if col_cta_fila:
                    for (cb_id, cp), sub in grp.groupby(["_cta_base_id", "_cod_pendiente"], dropna=False):
                        mb = round(float(sub[f"_base_{tk}"].sum()), 2)
                        if mb > 0:
                            cf = int(cb_id) if pd.notna(cb_id) else None
                            ps = "" if cf is not None else str(cp or "")
                            if cf is None:
                                pend_total += 1
                            l_haber.append((cf, mb, 0.0, tk, ps))
                else:
                    l_haber.append((int(cfg.get("cuenta_base_id") or cta_ingreso_haber_id), b_tk, 0.0, tk, ""))
        if tot_b == 0 and tot_i == 0 and tot_desc == 0 and tot_otro == 0 and not extras_fijos:
            continue
        tot_d = round(tot_b + tot_i - tot_desc, 2)
        cta_d_f = next(iter(debes_t)) if len(debes_t) == 1 else int(cta_cobro_debe_id)
        if tot_d > 0:
            l_debe.append((cta_d_f, tot_d, tot_u, "Total cobrado", ""))
        if tot_desc > 0:
            l_debe.append((int(cta_descuento_id) if cta_descuento_id else None, tot_desc, 0.0, "Descuento", ""))
        if abs(tot_otro) > 0:
            (l_debe if lado_otro == "Debe" else l_haber).append((int(cta_otro_id) if cta_otro_id else None, round(abs(tot_otro), 2), 0.0, "Otro", ""))
        for ext in extras_fijos:
            (l_debe if ext["lado"] == "Debe" else l_haber).append((ext["cuenta_id"], ext["monto_crc"], 0.0, ext["descripcion"], ""))
        sd, sh = round(sum(x[1] for x in l_debe), 2), round(sum(x[1] for x in l_haber), 2)
        if abs(sd - sh) >= 0.02:
            continue
        if abs(sd - sh) > 0 and l_haber:
            cu, mu, uu, tu, pu = l_haber[-1]
            l_haber[-1] = (cu, round(mu + (sd - sh), 2), uu, tu, pu)
            sh = round(sum(x[1] for x in l_haber), 2)
        tc_p = round(float(grp["_tc_13%"].mean()), 4)
        concepto = f"{prefijo_concepto} {fecha_dia} ({cant} mov.)" + (f" [{' | '.join(desg)}]" if desg else "")
        huella = _calcular_huella_diaria_detallada(empresa_id, fecha_dia, {"movs": cant, "debe": sd, "haber": sh, "concepto": concepto})
        if not modo_reemplazar and huella in huellas:
            omitidos += 1
            continue
        cur.execute(
            "INSERT INTO asientos_cabecera (empresa_id, num_asiento, fecha, periodo, concepto, tipo_asiento, fecha_registro, fecha_comprobante, forma_pago, num_comprobante, num_cheque, usuario_creacion, moneda_dig, tipo_cambio_bccr, modalidad_tc, huella_origen) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)",
            (int(empresa_id), sig_num, f_str, fecha_dia.strftime("%Y-%m"), concepto, tipo_asiento_sel, ahora, f_str, "Consolidado Diario", f"MOV-{fecha_dia.strftime('%Y%m%d')}", "", str(usuario_crea).strip(), "USD" if tot_u > 0 else "CRC", tc_p, "BCCR/Acumulado" if tot_u > 0 else "N/A", huella),
        )
        aid = cur.lastrowid
        validos = set(mapa_cod.values())
        for cid, mc, mu, ti, cp in l_debe:
            if mc > 0:
                cs = int(cid) if (cid is not None and int(cid) in validos) else None
                cur.execute("INSERT INTO asientos_detalle (asiento_id, cuenta_id, codigo_cuenta_pendiente, tarifa_iva, debe, haber, conciliado, moneda_origen, monto_usd_debe, monto_usd_haber, tipo_cambio_aplicado) VALUES (?, ?, ?, ?, ?, 0.0, 0, ?, ?, 0.0, ?)", (aid, cs, "" if cs else str(cp or ""), ti, mc, "USD" if tot_u > 0 else "CRC", mu, tc_p))
        for cid, mc, mu, ti, cp in l_haber:
            if mc > 0:
                cs = int(cid) if (cid is not None and int(cid) in validos) else None
                cur.execute("INSERT INTO asientos_detalle (asiento_id, cuenta_id, codigo_cuenta_pendiente, tarifa_iva, debe, haber, conciliado, moneda_origen, monto_usd_debe, monto_usd_haber, tipo_cambio_aplicado) VALUES (?, ?, ?, ?, 0.0, ?, 0, ?, ?, 0.0, ?)", (aid, cs, "" if cs else str(cp or ""), ti, mc, "USD" if tot_u > 0 else "CRC", mu, tc_p))
        huellas.add(huella)
        sig_num += 1
        creados += 1
        tot_debe_g = round(tot_debe_g + sd, 2)

    if creados > 0 or reemplazados > 0:
        guardar_y_sincronizar(conn)
    if creados == 0:
        return False, f"No se generaron asientos (omitidos: {omitidos})."
    return True, f"Se registraron {creados} asiento(s) por ₡ {tot_debe_g:,.2f} (reemplazados: {reemplazados}, pendientes: {pend_total})."


def obtener_detalle_libro_diario_rango(conn, empresa_id, f_desde, f_hasta):
    return pd.read_sql_query(
        """
        SELECT ac.num_asiento AS "Asiento", ac.fecha AS "Fecha", ac.tipo_asiento AS "Tipo",
               COALESCE(ac.num_comprobante, '') AS "Comprobante", ac.concepto AS "Concepto",
               COALESCE(c.codigo, ad.codigo_cuenta_pendiente, '') AS "Código",
               COALESCE(c.nombre, '(Pendiente)') AS "Cuenta",
               COALESCE(ad.tarifa_iva, 'SIN_IVA') AS "IVA",
               COALESCE(ad.debe, 0.0) AS "Debe (₡)", COALESCE(ad.haber, 0.0) AS "Haber (₡)"
        FROM asientos_cabecera ac JOIN asientos_detalle ad ON ac.id = ad.asiento_id LEFT JOIN catalogo_cuentas c ON ad.cuenta_id = c.id
        WHERE ac.empresa_id = ? AND ac.fecha BETWEEN ? AND ? ORDER BY ac.fecha ASC, ac.num_asiento ASC, ad.id ASC
        """,
        conn, params=(int(empresa_id), str(f_desde), str(f_hasta)),
    )


def generar_excel_libro_diario(empresa_info, df_resumen, df_detalle, f_desde, f_hasta):
    out = io.BytesIO()
    with pd.ExcelWriter(out, engine="openpyxl") as writer:
        df_detalle.to_excel(writer, index=False, sheet_name="Detalle", startrow=4)
        df_resumen.to_excel(writer, index=False, sheet_name="Resumen", startrow=4)
    return out.getvalue()


def generar_word_libro_diario(empresa_info, df_detalle, f_desde, f_hasta):
    from docx import Document
    doc = Document()
    doc.add_heading(f"LIBRO DIARIO — {empresa_info.get('razon_social', 'Cliente')}", level=1)
    t = doc.add_table(rows=1, cols=6)
    t.style = "Table Grid"
    for i, c in enumerate(["Asiento", "Fecha", "Concepto", "Código", "Debe", "Haber"]):
        t.rows[0].cells[i].text = c
    for _, r in df_detalle.iterrows():
        row = t.add_row().cells
        for i, v in enumerate([str(r["Asiento"]), str(r["Fecha"]), str(r["Concepto"]), str(r["Código"]), f"{float(r['Debe (₡)']):,.2f}", f"{float(r['Haber (₡)']):,.2f}"]):
            row[i].text = v
    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()


def generar_pdf_libro_diario(empresa_info, df_detalle, f_desde, f_hasta):
    from reportlab.lib.pagesizes import landscape, letter
    from reportlab.platypus import Paragraph, SimpleDocTemplate, Table
    from reportlab.lib.styles import getSampleStyleSheet
    buf = io.BytesIO()
    doc = SimpleDocTemplate(buf, pagesize=landscape(letter))
    styles = getSampleStyleSheet()
    data = [["Asiento", "Fecha", "Concepto", "Código", "Debe", "Haber"]]
    for _, r in df_detalle.iterrows():
        data.append([str(r["Asiento"]), str(r["Fecha"]), str(r["Concepto"])[:45], str(r["Código"]), f"{float(r['Debe (₡)']):,.2f}", f"{float(r['Haber (₡)']):,.2f}"])
    doc.build([Paragraph(f"Libro Diario - {empresa_info.get('razon_social', '')}", styles["Title"]), Table(data, repeatRows=1)])
    return buf.getvalue()


# ==========================================
# BARRA LATERAL
# ==========================================
with st.sidebar:
    st.markdown("## 📊 Contabilidad NIIF CR")
    df_empresas = obtener_empresas(conn)
    if df_empresas.empty:
        empresa_id, empresa_info = None, {}
    else:
        opc_emp = {f"{r['razon_social']} ({r['cedula']})": int(r["id"]) for _, r in df_empresas.iterrows()}
        emp_label = st.selectbox("🏢 Empresa Activa:", list(opc_emp.keys()))
        empresa_id = opc_emp[emp_label]
        empresa_info = df_empresas[df_empresas["id"] == empresa_id].iloc[0].to_dict()
    menu = st.radio(
        "📌 Módulos:",
        [
            "🏢 Empresas y Catálogo", "💰 Saldos Iniciales", "📝 Asientos Contables",
            "📥 Importar desde Excel", "🏦 Conciliación Bancaria", "📑 Reportes Financieros NIIF",
            "📊 Análisis Financiero Integral", "🧾 Liquidación IVA (D-104)",
            "🏛️ Impuesto Renta (D-101)", "🛡️ Respaldos y Nube",
        ],
    )
    c1, c2 = st.columns(2)
    if c1.button("⬇️ Nube", use_container_width=True):
        _sincronizar_sheets_seguro(conn, "bajar"); st.cache_resource.clear(); st.rerun()
    if c2.button("⬆️ Subir", use_container_width=True):
        conn.commit(); _sincronizar_sheets_seguro(conn, "subir"); st.rerun()

if empresa_id:
    renderizar_encabezado_corporativo(empresa_info, subtitulo=menu)


# ==========================================
# MÓDULOS
# ==========================================
if menu == "🏢 Empresas y Catálogo":
    tab_emp, tab_cat, tab_plant = st.tabs(["🏢 Empresas", "📒 Catálogo", "📋 Plantilla"])
    with tab_emp:
        with st.form("form_emp", clear_on_submit=True):
            tipo = st.selectbox("Tipo", ["Persona Jurídica", "Persona Física", "Asociación / ASADA"])
            ced = st.text_input("Cédula *")
            raz = st.text_input("Razón Social *")
            if st.form_submit_button("💾 Guardar", type="primary") and ced.strip() and raz.strip():
                try:
                    cur = conn.cursor()
                    cur.execute("INSERT INTO empresas (tipo_contribuyente, cedula, razon_social, activa) VALUES (?, ?, ?, 1)", (tipo, ced.strip(), raz.strip()))
                    eid = cur.lastrowid
                    cur.execute("INSERT INTO catalogo_cuentas (empresa_id, codigo, nombre, tipo, acepta_movimiento) SELECT ?, codigo, nombre, tipo, acepta_movimiento FROM plantilla_catalogo_cuentas", (eid,))
                    guardar_y_sincronizar(conn); st.success("Empresa creada."); st.rerun()
                except sqlite3.IntegrityError:
                    st.error("Cédula duplicada.")
        st.dataframe(obtener_todas_empresas(conn), use_container_width=True, hide_index=True)
    with tab_cat:
        if empresa_id:
            renderizar_bloque_correccion_cascada(conn, empresa_id, key_prefix="cat_casc")
            renderizar_cuadro_unico_catalogo(conn, empresa_id, key_prefix="cat_unico")
            c_s1, c_s2 = st.columns(2)
            if c_s1.button("🌐 Sincronizar catálogo a todas las empresas"):
                tc, nc = sincronizar_catalogo_completo_a_todas_empresas(conn, empresa_id)
                st.success(f"Revisadas {tc}, nuevas {nc}."); st.rerun()
            if c_s2.button("🛡️ Sincronizar espejo (protegiendo saldos)"):
                res = sincronizar_catalogo_espejo_seguro(conn, empresa_id, excluir_sin_uso_si_falta_en_origen=True)
                st.success(f"Sincronizadas: {res['actualizadas']} | Eliminadas sin uso: {res['eliminadas']}.")
                if res["bloqueadas"]:
                    st.warning("Cuentas NO borradas por tener saldo o uso:")
                    for item in res["bloqueadas"]:
                        st.write(f"- {item}")
                st.rerun()
            st.dataframe(obtener_catalogo(conn, empresa_id), use_container_width=True, hide_index=True)
        else:
            st.info("Cree o seleccione una empresa activa en la pestaña Empresas.")
    with tab_plant:
        up = st.file_uploader("Plantilla (.xlsx)", type=["xlsx"])
        if up and st.button("📥 Cargar"):
            df_p = pd.read_excel(up); df_p.columns = [str(c).strip().lower() for c in df_p.columns]
            cur = conn.cursor(); cur.execute("DELETE FROM plantilla_catalogo_cuentas")
            for _, r in df_p.iterrows():
                cur.execute("INSERT OR REPLACE INTO plantilla_catalogo_cuentas (codigo, nombre, tipo, acepta_movimiento) VALUES (?, ?, ?, ?)", (str(r["codigo"]).strip(), str(r["nombre"]).strip(), str(r["tipo"]).strip(), int(r.get("acepta_movimiento", 1))))
            guardar_y_sincronizar(conn); st.success("Listo.")

elif menu == "💰 Saldos Iniciales" and empresa_id:
    df_mov = obtener_catalogo(conn, empresa_id)
    df_mov = df_mov[df_mov["acepta_movimiento"] == 1]
    if not df_mov.empty:
        with st.form("form_si", clear_on_submit=True):
            opc = {f"{r['codigo']} - {r['nombre']}": int(r["id"]) for _, r in df_mov.iterrows()}
            cta = st.selectbox("Cuenta", list(opc.keys()))
            fec = st.date_input("Fecha", value=datetime.date(2025, 1, 1))
            d = st.number_input("Debe", min_value=0.0, format="%.2f")
            h = st.number_input("Haber", min_value=0.0, format="%.2f")
            if st.form_submit_button("💾 Guardar", type="primary"):
                cid = opc[cta]
                conn.execute("DELETE FROM saldos_iniciales WHERE empresa_id = ? AND cuenta_id = ?", (empresa_id, cid))
                conn.execute("INSERT INTO saldos_iniciales (empresa_id, cuenta_id, fecha_inicio, debe, haber) VALUES (?, ?, ?, ?, ?)", (empresa_id, cid, str(fec), float(d), float(h)))
                guardar_y_sincronizar(conn); st.success("Guardado.")

elif menu == "📝 Asientos Contables" and empresa_id:
    sub = st.radio("Submenú:", ["✍️ Individual", "📥 Masiva por Día (Excel)", "📖 Libro Diario"], horizontal=True)
    if sub == "✍️ Individual":
        renderizar_bloque_correccion_cascada(conn, empresa_id, key_prefix="ind_casc")
        renderizar_bloque_crear_cuenta_rapida(conn, empresa_id, key_prefix="ind_crea")
        df_mov = obtener_catalogo(conn, empresa_id)
        df_mov = df_mov[df_mov["acepta_movimiento"] == 1]
        if not df_mov.empty:
            cur = conn.cursor()
            num_a = int(cur.execute("SELECT COALESCE(MAX(num_asiento), 0) FROM asientos_cabecera WHERE empresa_id = ?", (empresa_id,)).fetchone()[0]) + 1
            fec = st.date_input("Fecha", value=datetime.date.today())
            concepto = st.text_input("Concepto *")
            opc = {f"{r['codigo']} - {r['nombre']}": int(r["id"]) for _, r in df_mov.iterrows()}
            df_ed = st.data_editor(pd.DataFrame({"Cuenta": [list(opc.keys())[0]] * 2, "Debe": [0.0, 0.0], "Haber": [0.0, 0.0]}), num_rows="dynamic", use_container_width=True)
            if st.button("💾 Contabilizar", type="primary"):
                sd, sh = float(df_ed["Debe"].fillna(0).sum()), float(df_ed["Haber"].fillna(0).sum())
                if concepto.strip() and abs(sd - sh) < 0.01 and sd > 0:
                    cur.execute("INSERT INTO asientos_cabecera (empresa_id, num_asiento, fecha, periodo, concepto, tipo_asiento, fecha_registro) VALUES (?, ?, ?, ?, ?, 'Diario', ?)", (empresa_id, num_a, str(fec), fec.strftime("%Y-%m"), concepto.strip(), datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")))
                    aid = cur.lastrowid
                    for _, r in df_ed.iterrows():
                        if float(r["Debe"] or 0) > 0 or float(r["Haber"] or 0) > 0:
                            cur.execute("INSERT INTO asientos_detalle (asiento_id, cuenta_id, debe, haber, conciliado) VALUES (?, ?, ?, ?, 0)", (aid, opc[r["Cuenta"]], float(r["Debe"] or 0), float(r["Haber"] or 0)))
                    guardar_y_sincronizar(conn); st.success(f"Asiento #{num_a} guardado.")
                else:
                    st.error("Revise concepto y cuadre.")
    elif sub == "📥 Masiva por Día (Excel)":
        renderizar_bloque_correccion_cascada(conn, empresa_id, key_prefix="mas_casc")
        renderizar_bloque_crear_cuenta_rapida(conn, empresa_id, key_prefix="mas_crea")
        df_mov = obtener_catalogo(conn, empresa_id)
        df_mov = df_mov[df_mov["acepta_movimiento"] == 1]
        if not df_mov.empty:
            opc_lbl = {f"{r['codigo']} - {r['nombre']} ({r['tipo']})": int(r["id"]) for _, r in df_mov.iterrows()}
            lbl_cod = {f"{r['codigo']} - {r['nombre']} ({r['tipo']})": str(r["codigo"]).strip() for _, r in df_mov.iterrows()}
            lista = list(opc_lbl.keys())
            mapeo = obtener_mapeo_iva_guardado(conn, empresa_id)
            alias_map = obtener_alias_codigos(conn, empresa_id)
            c1, c2, c3 = st.columns(3)
            tipo_as = c1.selectbox("Tipo", ["Ingresos", "Diario", "Egresos"])
            cta_d_lbl = c2.selectbox("Debe principal", lista, index=_indice_cuenta_por_codigo(lista, lbl_cod, mapeo.get("13%", {}).get("debe", "")))
            cta_h_lbl = c3.selectbox("Haber base", lista, index=_indice_cuenta_por_codigo(lista, lbl_cod, mapeo.get("13%", {}).get("base", "")))
            prefijo = st.text_input("Prefijo", value=next((v["prefijo_concepto"] for v in mapeo.values() if v.get("prefijo_concepto")), "Movimientos acumulados del día"))
            up = st.file_uploader("Archivo (.xls, .xlsx, .csv)", type=["xls", "xlsx", "csv"])
            if up:
                df_raw = _leer_archivo_ingresos(up)
                ok_c, _, msg_c = _verificar_cliente_en_archivo(df_raw, empresa_info)
                (st.success if ok_c else st.warning)(msg_c)
                df_p = _normalizar_tabla_ingresos(df_raw)
                st.dataframe(df_p.head(6), use_container_width=True, hide_index=True)
                cols = list(df_p.columns); cols_o = ["(Ninguna)"] + cols
                fec_col = st.selectbox("Fecha", cols, index=cols.index(_detectar_columna_fecha_automatica(df_p)) if _detectar_columna_fecha_automatica(df_p) in cols else 0)
                modo = st.selectbox("Criterio", ["Base gravada + IVA calculado (no restar IVA a la base)", "Desglosado: usar columnas de IVA del Excel"])
                cfg_t, map_g = {}, {}
                for tk in ["13%", "4%", "2%", "1%", "EXENTO", "SIN_IVA"]:
                    mt = mapeo.get(tk, {})
                    with st.expander(f"IVA {tk}", expanded=(tk == "13%")):
                        t1, t2, t3, t4, t5 = st.columns(5)
                        cb = t1.selectbox(f"Base {tk}", cols_o, key=f"cb_{tk}")
                        ci = t2.selectbox(f"IVA {tk}", cols_o, key=f"ci_{tk}") if tk not in ("EXENTO", "SIN_IVA") else "(Ninguna)"
                        cd = t3.selectbox(f"Cta Debe {tk}", lista, index=_indice_cuenta_por_codigo(lista, lbl_cod, alias_map.get(mt.get("debe", ""), mt.get("debe", "")), lista.index(cta_d_lbl)), key=f"cd_{tk}")
                        cbb = t4.selectbox(f"Cta Base {tk}", lista, index=_indice_cuenta_por_codigo(lista, lbl_cod, alias_map.get(mt.get("base", ""), mt.get("base", "")), lista.index(cta_h_lbl)), key=f"cbb_{tk}")
                        cii = t5.selectbox(f"Cta IVA {tk}", lista, index=_indice_cuenta_por_codigo(lista, lbl_cod, alias_map.get(mt.get("iva", ""), mt.get("iva", ""))), key=f"cii_{tk}") if tk not in ("EXENTO", "SIN_IVA") else None
                        cfg_t[tk] = {"col_base": cb, "col_iva": ci, "cuenta_debe_id": opc_lbl[cd], "cuenta_base_id": opc_lbl[cbb], "cuenta_iva_id": opc_lbl[cii] if cii else None}
                        map_g[tk] = {"debe": lbl_cod[cd], "base": lbl_cod[cbb], "iva": lbl_cod[cii] if cii else ""}
                copiar_all = st.checkbox("Copiar mapeo a todas las empresas")
                if st.button("💾 Guardar Mapeo IVA"):
                    guardar_mapeo_iva_empresa(conn, empresa_id, map_g, modo, prefijo, copiar_a_todas=copiar_all); st.success("Guardado."); st.rerun()
                pol = st.radio("Si ya existe fecha:", ["Reemplazar asientos existentes de esas fechas", "Omitir fechas ya registradas (solo importar nuevas)"])
                if st.button("⚡ Contabilizar por Día", type="primary"):
                    guardar_mapeo_iva_empresa(conn, empresa_id, map_g, modo, prefijo, copiar_a_todas=False)
                    ok, msg = importar_movimientos_diarios_multiconcepto(conn, empresa_id, df_p, fec_col, cfg_t, modo, None, None, opc_lbl[cta_d_lbl], opc_lbl[cta_h_lbl], None, None, "Haber", None, tipo_as, prefijo_concepto=prefijo, politica_existentes=pol)
                    (st.success if ok else st.error)(msg)
    else:
        renderizar_bloque_correccion_cascada(conn, empresa_id, key_prefix="ld_casc")
        df_desc = _auditar_asientos_descuadrados(conn, empresa_id)
        if not df_desc.empty:
            with st.expander(f"⚠️ Auditoría: {len(df_desc)} asiento(s) descuadrado(s) en SQLite", expanded=True):
                st.dataframe(df_desc, use_container_width=True, hide_index=True)

        f1, f2, f3 = st.columns([2, 2, 3])
        fd = f1.date_input("Desde", value=datetime.date(datetime.date.today().year, 1, 1), key="ld_fd")
        fh = f2.date_input("Hasta", value=datetime.date.today(), key="ld_fh")
        solo_pend = f3.checkbox("⚠️ Solo asientos con líneas sin cuenta", value=False, key="ld_solo_pend")

        df_asientos = pd.read_sql_query(
            """
            SELECT ac.id, ac.num_asiento AS "Asiento", ac.fecha AS "Fecha", ac.tipo_asiento AS "Tipo",
                   COALESCE(ac.num_comprobante, '') AS "Comprobante", ac.concepto AS "Concepto",
                   COALESCE(SUM(ad.debe), 0.0) AS "Total Debe (₡)", COALESCE(SUM(ad.haber), 0.0) AS "Total Haber (₡)",
                   SUM(CASE WHEN ad.cuenta_id IS NULL THEN 1 ELSE 0 END) AS "Sin Cuenta"
            FROM asientos_cabecera ac LEFT JOIN asientos_detalle ad ON ac.id = ad.asiento_id
            WHERE ac.empresa_id = ? AND ac.fecha BETWEEN ? AND ?
            GROUP BY ac.id ORDER BY ac.fecha DESC, ac.num_asiento DESC
            """,
            conn, params=(empresa_id, str(fd), str(fh)),
        )
        if solo_pend and not df_asientos.empty:
            df_asientos = df_asientos[df_asientos["Sin Cuenta"] > 0].reset_index(drop=True)

        if df_asientos.empty:
            st.info("Sin movimientos en el rango seleccionado.")
        else:
            df_det = obtener_detalle_libro_diario_rango(conn, empresa_id, fd, fh)
            b1, b2, b3 = st.columns(3)
            b1.download_button("📊 Excel", generar_excel_libro_diario(empresa_info, df_asientos.drop(columns=["id"]), df_det, fd, fh), "libro_diario.xlsx", use_container_width=True)
            b2.download_button("📘 Word", generar_word_libro_diario(empresa_info, df_det, fd, fh), "libro_diario.docx", use_container_width=True)
            b3.download_button("📕 PDF", generar_pdf_libro_diario(empresa_info, df_det, fd, fh), "libro_diario.pdf", use_container_width=True)

            st.divider()
            st.markdown("#### 🔍 Detalle y Corrección Individual de Asiento")
            opc_as = {f"#{r['Asiento']} | {r['Fecha']} | {r['Concepto']} (₡ {float(r['Total Debe (₡)']):,.2f})": int(r["id"]) for _, r in df_asientos.iterrows()}
            as_sel_lbl = st.selectbox("Seleccione un asiento:", list(opc_as.keys()), key="ld_sel_asiento")
            asiento_id_sel = opc_as[as_sel_lbl]

            df_lineas = pd.read_sql_query(
                """
                SELECT ad.id AS det_id, COALESCE(c.codigo, ad.codigo_cuenta_pendiente, '') AS "Código",
                       COALESCE(c.nombre, '(Pendiente)') AS "Cuenta", COALESCE(ad.tarifa_iva, 'SIN_IVA') AS "IVA",
                       COALESCE(ad.debe, 0.0) AS "Debe (₡)", COALESCE(ad.haber, 0.0) AS "Haber (₡)",
                       COALESCE(ad.moneda_origen, 'CRC') AS "Moneda",
                       COALESCE(ad.monto_usd_debe, 0.0) AS "Debe USD", COALESCE(ad.monto_usd_haber, 0.0) AS "Haber USD"
                FROM asientos_detalle ad LEFT JOIN catalogo_cuentas c ON ad.cuenta_id = c.id
                WHERE ad.asiento_id = ? ORDER BY ad.id ASC
                """,
                conn, params=(asiento_id_sel,),
            )
            st.dataframe(df_lineas.drop(columns=["det_id"]), use_container_width=True, hide_index=True)

            if not df_lineas.empty:
                sum_d = float(df_lineas["Debe (₡)"].sum())
                sum_h = float(df_lineas["Haber (₡)"].sum())
                dif_dh = round(sum_d - sum_h, 2)
                m1, m2, m3 = st.columns(3)
                m1.metric("Total Debe (₡)", f"₡ {sum_d:,.2f}")
                m2.metric("Total Haber (₡)", f"₡ {sum_h:,.2f}")
                m3.metric("Diferencia", f"₡ {dif_dh:,.2f}")
                if abs(dif_dh) >= 0.02:
                    st.warning("⚠️ Este asiento está descuadrado en la tabla de detalle. Puede corregir los montos abajo.")

            df_cat_ed = obtener_catalogo(conn, empresa_id)
            if not df_lineas.empty and not df_cat_ed.empty:
                opc_cta_ed = {f"{r['codigo']} - {r['nombre']}": int(r["id"]) for _, r in df_cat_ed.iterrows()}
                map_lin = {int(r["det_id"]): r.to_dict() for _, r in df_lineas.iterrows()}
                opc_lin = {f"Línea #{int(r['det_id'])} | {r['Código'] or 'SIN'} - {r['Cuenta']} | D:{float(r['Debe (₡)']):,.2f} / H:{float(r['Haber (₡)']):,.2f}": int(r["det_id"]) for _, r in df_lineas.iterrows()}
                lin_sel_lbl = st.selectbox("Línea a corregir:", list(opc_lin.keys()), key="ld_lin_sel")
                lin_id_sel = opc_lin[lin_sel_lbl]
                lin_actual = map_lin[lin_id_sel]
                with st.form("form_corr_linea_ind"):
                    ec1, ec2, ec3 = st.columns([3, 1.5, 1.5])
                    cta_new_lbl = ec1.selectbox("Cuenta contable:", list(opc_cta_ed.keys()), key="ld_cta_new")
                    new_debe = ec2.number_input("Debe (₡)", min_value=0.0, value=float(lin_actual["Debe (₡)"] or 0.0), format="%.2f", key="ld_new_debe")
                    new_haber = ec3.number_input("Haber (₡)", min_value=0.0, value=float(lin_actual["Haber (₡)"] or 0.0), format="%.2f", key="ld_new_haber")
                    if st.form_submit_button("✏️ Guardar Línea (Cuenta y Montos)", type="primary"):
                        conn.execute("UPDATE asientos_detalle SET cuenta_id = ?, codigo_cuenta_pendiente = '', debe = ?, haber = ? WHERE id = ?", (opc_cta_ed[cta_new_lbl], float(new_debe), float(new_haber), lin_id_sel))
                        guardar_y_sincronizar(conn); st.success("Línea actualizada."); st.rerun()

            col_del_ind, col_del_lin, _ = st.columns([2, 2, 3])
            if col_del_ind.button("🗑️ Borrar Este Asiento", key="btn_borrar_asiento_ind"):
                _eliminar_asientos_por_ids(conn, [asiento_id_sel])
                guardar_y_sincronizar(conn); st.warning("Asiento eliminado."); st.rerun()
            if not df_lineas.empty and col_del_lin.button("✂️ Borrar Línea Seleccionada", key="btn_borrar_linea_ind"):
                conn.execute("DELETE FROM asientos_detalle WHERE id = ?", (lin_id_sel,))
                guardar_y_sincronizar(conn); st.warning("Línea eliminada."); st.rerun()

            st.divider()
            st.markdown("#### 🗑️ Borrado Masivo de Asientos")
            s1, s2, _ = st.columns([2, 2, 4])
            if s1.button("☑️ Seleccionar Todos", use_container_width=True):
                st.session_state["ld_all"] = True; st.rerun()
            if s2.button("⬜ Deseleccionar Todos", use_container_width=True):
                st.session_state["ld_all"] = False; st.rerun()
            def_chk = bool(st.session_state.get("ld_all", False))
            df_t = df_asientos.copy()
            df_t.insert(0, "Borrar", def_chk)
            df_ed_m = st.data_editor(
                df_t, use_container_width=True, hide_index=True,
                disabled=[c for c in df_t.columns if c != "Borrar"],
                column_config={"Borrar": st.column_config.CheckboxColumn("Borrar", default=def_chk), "id": None},
                key="editor_borrado_masivo",
            )
            ids_m = [int(r["id"]) for _, r in df_ed_m.iterrows() if bool(r.get("Borrar"))]
            if ids_m:
                conf_m = st.checkbox(f"Confirmo eliminar {len(ids_m)} asiento(s).", key="conf_borrado_masivo")
                if st.button(f"🗑️ Borrar {len(ids_m)} Marcado(s)", type="primary", disabled=not conf_m):
                    n_del = _eliminar_asientos_por_ids(conn, ids_m)
                    guardar_y_sincronizar(conn); st.session_state["ld_all"] = False; st.warning(f"Eliminados {n_del} asiento(s)."); st.rerun()

elif menu == "📥 Importar desde Excel" and empresa_id:
    renderizar_bloque_correccion_cascada(conn, empresa_id, key_prefix="imp_casc")
    up = st.file_uploader("Excel (.xlsx)", type=["xlsx"])
    if up and st.button("🚀 Importar", type="primary"):
        df_i = pd.read_excel(up); df_i.columns = [str(c).strip().lower() for c in df_i.columns]
        mapa = {str(r["codigo"]).strip(): int(r["id"]) for _, r in obtener_catalogo(conn, empresa_id).iterrows()}
        alias = obtener_alias_codigos(conn, empresa_id)
        cur = conn.cursor()
        for num_a, g in df_i.groupby("num_asiento"):
            prim = g.iloc[0]; fs = pd.to_datetime(prim["fecha"]).strftime("%Y-%m-%d")
            cur.execute("INSERT INTO asientos_cabecera (empresa_id, num_asiento, fecha, periodo, concepto, tipo_asiento, fecha_registro) VALUES (?, ?, ?, ?, ?, 'Diario', ?)", (empresa_id, int(num_a), fs, fs[:7], str(prim["concepto"]).strip(), datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")))
            aid = cur.lastrowid
            for _, r in g.iterrows():
                cod = str(r["codigo_cuenta"]).strip(); cr = alias.get(cod, cod)
                cid, cp = (mapa[cr], "") if cr in mapa else (None, cod)
                cur.execute("INSERT INTO asientos_detalle (asiento_id, cuenta_id, codigo_cuenta_pendiente, debe, haber, conciliado) VALUES (?, ?, ?, ?, ?, 0)", (aid, cid, cp, float(r["debe"] or 0), float(r["haber"] or 0)))
        guardar_y_sincronizar(conn); st.success("Importado.")

elif menu == "🏦 Conciliación Bancaria" and empresa_id:
    st.info("Módulo de conciliación bancaria listo.")
elif menu == "📑 Reportes Financieros NIIF" and empresa_id:
    mod_reportes.renderizar_modulo_reportes(conn, empresa_id, empresa_info)
elif menu == "📊 Análisis Financiero Integral" and empresa_id:
    analisis_financiero.renderizar_modulo_analisis_financiero(conn, empresa_id, empresa_info)
elif menu == "🧾 Liquidación IVA (D-104)" and empresa_id:
    reporte_iva.renderizar_modulo_iva(conn, empresa_id, empresa_info)
elif menu == "🏛️ Impuesto Renta (D-101)" and empresa_id:
    reporte_renta.renderizar_modulo_renta(conn, empresa_id, empresa_info)

elif menu == "🛡️ Respaldos y Nube":
    st.subheader("🛡️ Respaldos Locales y Sincronización en la Nube")
    tiene_gcp, claves = _estado_secrets_sheets()
    ultimo = st.session_state.get("ultimo_sync_sheets")
    m1, m2, m3 = st.columns(3)
    m1.metric("Secrets Sheets", "Sí" if tiene_gcp else "No")
    m2.metric("Último sync", ultimo["ts"] if ultimo else "Sin registro")
    m3.metric("Estado", "OK" if (ultimo and ultimo["ok"]) else ("Error" if ultimo else "Pendiente"))
    if ultimo:
        (st.success if ultimo["ok"] else st.warning)(f"[{ultimo['accion'].upper()}] {ultimo['msg']}")
    if not tiene_gcp:
        st.info(f"Faltan credenciales de Google Sheets en secrets. Claves visibles: `{claves or 'ninguna'}`.")

    c1, c2 = st.columns(2)
    if c1.button("⬆️ Subir BD a la Nube Ahora", type="primary", use_container_width=True):
        guardar_y_sincronizar(conn, sincronizar_nube=True)
        st.rerun()
    conf_b = c2.checkbox("Confirmo sobrescribir BD local", key="conf_b_nube")
    if c2.button("⬇️ Descargar desde la Nube", disabled=not conf_b, use_container_width=True):
        ok, msg = _sincronizar_sheets_seguro(conn, "bajar")
        if ok:
            st.cache_resource.clear()
        (st.success if ok else st.error)(msg); st.rerun()

    st.divider()
    if st.button("💾 Crear Respaldo ZIP Ahora", type="primary"):
        rz = ejecutar_backup_automatico(DB_PATH, motivo="manual")
        with open(rz, "rb") as f:
            st.download_button("⬇️ Descargar ZIP", f.read(), file_name=os.path.basename(rz), key="dl_zip_nuevo")
        st.rerun()

    os.makedirs("backups", exist_ok=True)
    for nz in sorted([a for a in os.listdir("backups") if a.endswith(".zip")], reverse=True)[:15]:
        rz = os.path.join("backups", nz)
        a, b, c = st.columns([5, 2, 2])
        a.write(f"📄 `{nz}` ({os.path.getsize(rz)/1024:,.1f} KB)")
        with open(rz, "rb") as f:
            b.download_button("⬇️ Bajar", f.read(), file_name=nz, key=f"dl_{nz}", use_container_width=True)
        if c.button("♻️ Restaurar", key=f"rest_{nz}", use_container_width=True):
            ok, msg = restaurar_bd_desde_zip(rz, DB_PATH)
            if ok:
                st.cache_resource.clear()
            (st.success if ok else st.error)(msg); st.rerun()
