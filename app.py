import datetime
import hashlib
import io
import os
import re
import sqlite3
import unicodedata
import zipfile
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


def _parsear_fecha_segura(valor, por_defecto=datetime.date(2025, 1, 1)):
    if valor is None or (isinstance(valor, float) and pd.isna(valor)):
        return por_defecto
    texto = str(valor).strip()
    if not texto or texto.lower() in ("none", "nan", "nat"):
        return por_defecto
    try:
        dt = pd.to_datetime(texto, errors="coerce")
        if pd.isna(dt):
            return por_defecto
        return dt.date()
    except Exception:
        return por_defecto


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


def asegurar_esquema_base(conn):
    """Crea tablas base si aún no existen y agrega columnas multimoneda / anti-duplicados."""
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
            cuenta_id INTEGER NOT NULL,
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

    cols_cab = {
        r[1] for r in conn.execute("PRAGMA table_info(asientos_cabecera)").fetchall()
    }
    if "moneda_dig" not in cols_cab:
        conn.execute("ALTER TABLE asientos_cabecera ADD COLUMN moneda_dig TEXT DEFAULT 'CRC'")
    if "tipo_cambio_bccr" not in cols_cab:
        conn.execute("ALTER TABLE asientos_cabecera ADD COLUMN tipo_cambio_bccr REAL DEFAULT 1.0")
    if "modalidad_tc" not in cols_cab:
        conn.execute("ALTER TABLE asientos_cabecera ADD COLUMN modalidad_tc TEXT DEFAULT 'N/A'")
    if "huella_origen" not in cols_cab:
        conn.execute("ALTER TABLE asientos_cabecera ADD COLUMN huella_origen TEXT")

    cols_det = {
        r[1] for r in conn.execute("PRAGMA table_info(asientos_detalle)").fetchall()
    }
    if "moneda_origen" not in cols_det:
        conn.execute("ALTER TABLE asientos_detalle ADD COLUMN moneda_origen TEXT DEFAULT 'CRC'")
    if "monto_usd_debe" not in cols_det:
        conn.execute("ALTER TABLE asientos_detalle ADD COLUMN monto_usd_debe REAL DEFAULT 0.0")
    if "monto_usd_haber" not in cols_det:
        conn.execute("ALTER TABLE asientos_detalle ADD COLUMN monto_usd_haber REAL DEFAULT 0.0")
    if "tipo_cambio_aplicado" not in cols_det:
        conn.execute("ALTER TABLE asientos_detalle ADD COLUMN tipo_cambio_aplicado REAL DEFAULT 1.0")
    conn.commit()


conn = obtener_conexion()
inicializar_y_descargar_bd(conn)
asegurar_esquema_base(conn)
tc_bccr.asegurar_tabla_tc(conn)


def guardar_y_sincronizar(conn):
    conn.commit()
    subir_bd_a_sheets(conn)


def obtener_empresas(conn):
    return pd.read_sql_query(
        "SELECT * FROM empresas WHERE activa = 1 ORDER BY razon_social", conn
    )


def obtener_todas_empresas(conn):
    return pd.read_sql_query(
        "SELECT * FROM empresas ORDER BY id DESC", conn
    )


def _tabla_existe(conn, nombre_tabla):
    row = conn.execute(
        "SELECT name FROM sqlite_master WHERE type='table' AND name=?",
        (nombre_tabla,),
    ).fetchone()
    return row is not None


def eliminar_empresa_completa(conn, emp_id):
    """Elimina una empresa y sus registros asociados de forma segura."""
    emp_id = int(emp_id)
    cur = conn.cursor()

    if _tabla_existe(conn, "asientos_detalle") and _tabla_existe(conn, "asientos_cabecera"):
        cur.execute(
            """
            DELETE FROM asientos_detalle
            WHERE asiento_id IN (SELECT id FROM asientos_cabecera WHERE empresa_id = ?)
            """,
            (emp_id,),
        )
        cur.execute("DELETE FROM asientos_cabecera WHERE empresa_id = ?", (emp_id,))

    for tabla in [
        "saldos_iniciales",
        "conciliaciones_bancarias",
        "declaraciones_iva",
        "declaraciones_renta",
        "catalogo_cuentas",
    ]:
        if _tabla_existe(conn, tabla):
            cur.execute(f"DELETE FROM {tabla} WHERE empresa_id = ?", (emp_id,))

    cur.execute("DELETE FROM empresas WHERE id = ?", (emp_id,))
    guardar_y_sincronizar(conn)


def obtener_catalogo(conn, empresa_id):
    return pd.read_sql_query(
        """
        SELECT id, codigo, nombre, tipo, acepta_movimiento
        FROM catalogo_cuentas
        WHERE empresa_id = ?
        ORDER BY codigo
        """,
        conn,
        params=(int(empresa_id),),
    )


def crear_cuenta_catalogo(conn, empresa_id, codigo, nombre, tipo, acepta_movimiento=1):
    """Crea una cuenta contable validando duplicados por código en la empresa."""
    cod = str(codigo or "").strip()
    nom = str(nombre or "").strip()
    if not cod or not nom:
        return False, "El código y el nombre de la cuenta son obligatorios."

    existe = pd.read_sql_query(
        "SELECT id FROM catalogo_cuentas WHERE empresa_id = ? AND codigo = ?",
        conn,
        params=(int(empresa_id), cod),
    )
    if not existe.empty:
        return False, f"El código '{cod}' ya existe en esta empresa."

    conn.execute(
        """
        INSERT INTO catalogo_cuentas (empresa_id, codigo, nombre, tipo, acepta_movimiento)
        VALUES (?, ?, ?, ?, ?)
        """,
        (int(empresa_id), cod, nom, str(tipo).strip(), int(acepta_movimiento)),
    )
    guardar_y_sincronizar(conn)
    return True, f"Cuenta '{cod} - {nom}' creada correctamente."


def actualizar_cuenta_catalogo(conn, empresa_id, cuenta_id, codigo, nombre, tipo, acepta_movimiento):
    """Modifica los datos de una cuenta existente en la empresa."""
    cod = str(codigo or "").strip()
    nom = str(nombre or "").strip()
    if not cod or not nom:
        return False, "El código y el nombre de la cuenta son obligatorios."

    duplicado = pd.read_sql_query(
        "SELECT id FROM catalogo_cuentas WHERE empresa_id = ? AND codigo = ? AND id != ?",
        conn,
        params=(int(empresa_id), cod, int(cuenta_id)),
    )
    if not duplicado.empty:
        return False, f"Ya existe otra cuenta con el código '{cod}' en esta empresa."

    conn.execute(
        """
        UPDATE catalogo_cuentas
        SET codigo = ?, nombre = ?, tipo = ?, acepta_movimiento = ?
        WHERE id = ? AND empresa_id = ?
        """,
        (cod, nom, str(tipo).strip(), int(acepta_movimiento), int(cuenta_id), int(empresa_id)),
    )
    guardar_y_sincronizar(conn)
    return True, f"Cuenta '{cod} - {nom}' actualizada correctamente."


def eliminar_cuenta_catalogo(conn, empresa_id, cuenta_id):
    """Elimina una cuenta solo si no tiene asientos ni saldos iniciales asociados."""
    cid = int(cuenta_id)
    eid = int(empresa_id)

    en_asientos = conn.execute(
        """
        SELECT COUNT(*)
        FROM asientos_detalle ad
        JOIN asientos_cabecera ac ON ad.asiento_id = ac.id
        WHERE ac.empresa_id = ? AND ad.cuenta_id = ?
        """,
        (eid, cid),
    ).fetchone()[0]

    en_saldos = conn.execute(
        "SELECT COUNT(*) FROM saldos_iniciales WHERE empresa_id = ? AND cuenta_id = ?",
        (eid, cid),
    ).fetchone()[0]

    if en_asientos > 0 or en_saldos > 0:
        return (
            False,
            f"No se puede eliminar la cuenta porque tiene {en_asientos} línea(s) en asientos y {en_saldos} saldo(s) inicial(es).",
        )

    conn.execute(
        "DELETE FROM catalogo_cuentas WHERE id = ? AND empresa_id = ?",
        (cid, eid),
    )
    guardar_y_sincronizar(conn)
    return True, "Cuenta eliminada correctamente."


def _normalizar_texto_comparacion(texto):
    """Quita tildes, signos y sufijos societarios para comparar nombres de empresa/cliente."""
    if not texto:
        return ""
    s = unicodedata.normalize("NFD", str(texto)).encode("ascii", "ignore").decode("utf-8")
    s = s.upper()
    s = re.sub(r"\b(S\.?A\.?|S\.?R\.?L\.?|LTDA\.?|LIMITADA|SOCIEDAD ANONIMA)\b", " ", s)
    s = re.sub(r"[^A-Z0-9\s]", " ", s)
    s = " ".join(s.split())
    return s


def _verificar_cliente_en_archivo(df_crudo, empresa_info):
    """
    Extrae el encabezado superior del archivo Excel y verifica si corresponde
    al cliente/empresa activa seleccionada en el sistema.
    Retorna: (coincide: bool | None, nombre_detectado: str, detalle: str)
    """
    if df_crudo is None or df_crudo.empty:
        return None, "", "Archivo vacío."

    lineas_superiores = []
    for idx in range(min(8, len(df_crudo))):
        for val in df_crudo.iloc[idx].tolist():
            if pd.notna(val):
                txt = str(val).strip()
                if txt and not txt.lower().startswith("unnamed"):
                    for sublinea in txt.splitlines():
                        sub = sublinea.strip()
                        if sub and len(sub) >= 4:
                            lineas_superiores.append(sub)

    razon_act = str(empresa_info.get("razon_social") or "").strip()
    comercial_act = str(empresa_info.get("nombre_comercial") or "").strip()
    cedula_act = re.sub(r"\D", "", str(empresa_info.get("cedula") or ""))

    candidatos_empresa = [
        _normalizar_texto_comparacion(razon_act),
        _normalizar_texto_comparacion(comercial_act),
    ]
    candidatos_empresa = [c for c in candidatos_empresa if len(c) >= 4]

    ignorar_palabras = {
        "ventas resumido", "resumen de ventas", "reporte de ventas", "fecha", "total",
        "subtotal", "comprobante", "factura", "moneda", "cliente", "receptor", "colones", "dolares"
    }
    posible_nombre_archivo = ""
    for linea in lineas_superiores:
        norm = _normalizar_texto_comparacion(linea)
        if not norm or len(norm) < 5:
            continue
        if norm.lower() in ignorar_palabras:
            continue
        if re.match(r"^(DEL|AL|DESDE|HASTA|\d)", norm):
            continue
        posible_nombre_archivo = linea
        break

    texto_superior_norm = " | ".join(_normalizar_texto_comparacion(l) for l in lineas_superiores[:12])
    texto_superior_digitos = re.sub(r"\D", "", " ".join(lineas_superiores[:12]))

    if cedula_act and len(cedula_act) >= 9 and cedula_act in texto_superior_digitos:
        return True, posible_nombre_archivo or razon_act, "Coincide por número de cédula en el encabezado."

    for cand in candidatos_empresa:
        if cand in texto_superior_norm:
            return True, posible_nombre_archivo or razon_act, "Coincide con la empresa activa."
        tokens_emp = [t for t in cand.split() if len(t) >= 3]
        if len(tokens_emp) >= 2:
            coincidencias = sum(1 for t in tokens_emp if re.search(rf"\b{re.escape(t)}\b", texto_superior_norm))
            if coincidencias >= max(2, int(len(tokens_emp) * 0.75)):
                return True, posible_nombre_archivo or razon_act, "Coincide con el nombre de la empresa activa."

    if posible_nombre_archivo:
        return (
            False,
            posible_nombre_archivo,
            f"El archivo pertenece a '{posible_nombre_archivo}', pero la empresa activa es '{razon_act}'.",
        )

    return None, "", "No se detectó nombre de emisor en el encabezado del archivo."


def _leer_archivo_ingresos(archivo):
    """Lee archivos .xls, .xlsx o .csv (incluyendo .xls exportados como HTML/TSV)."""
    nombre = str(getattr(archivo, "name", "") or "").lower()
    raw_bytes = archivo.getvalue()

    if nombre.endswith(".csv"):
        return pd.read_csv(io.BytesIO(raw_bytes), header=None)

    if nombre.endswith(".xlsx"):
        return pd.read_excel(io.BytesIO(raw_bytes), engine="openpyxl", header=None)

    try:
        return pd.read_excel(io.BytesIO(raw_bytes), engine="xlrd", header=None)
    except Exception:
        pass

    try:
        tablas_html = pd.read_html(io.BytesIO(raw_bytes))
        if tablas_html:
            return max(tablas_html, key=lambda t: len(t))
    except Exception:
        pass

    for sep in ("\t", ";", ","):
        for enc in ("utf-8-sig", "latin-1", "cp1252"):
            try:
                df_txt = pd.read_csv(io.BytesIO(raw_bytes), sep=sep, encoding=enc, header=None)
                if df_txt.shape[1] >= 2:
                    return df_txt
            except Exception:
                continue

    raise ValueError(
        "No se pudo leer el archivo .xls. Verifique que tenga 'xlrd' instalado o guárdelo como .xlsx."
    )


def _normalizar_tabla_ingresos(df_crudo):
    """
    Detecta la fila real de encabezados en reportes exportados con títulos arriba
    y asigna nombres limpios a las columnas.
    """
    if df_crudo is None or df_crudo.empty:
        return df_crudo

    pistas_encabezado = {
        "fecha", "date", "fec", "emision", "emisión", "monto", "total",
        "subtotal", "importe", "gravado", "exento", "iva", "impuesto",
        "descuento", "desc", "moneda", "cliente", "receptor", "comprobante",
        "documento", "clave", "tipo", "cargo", "retencion", "retención", "propina"
    }

    mejor_fila = 0
    mejor_puntaje = -1
    max_buscar = min(20, len(df_crudo))

    for idx in range(max_buscar):
        fila_vals = [str(x).strip().lower() for x in df_crudo.iloc[idx].tolist() if pd.notna(x)]
        if not fila_vals:
            continue
        puntaje = 0
        for val in fila_vals:
            val_limpio = val.replace(".", "").replace(":", "").strip()
            if val_limpio in pistas_encabezado or any(p in val_limpio for p in pistas_encabezado):
                puntaje += 1
        if puntaje > mejor_puntaje:
            mejor_puntaje = puntaje
            mejor_fila = idx

    if mejor_puntaje >= 2:
        encabezados = []
        vistos = {}
        for i, val in enumerate(df_crudo.iloc[mejor_fila].tolist()):
            nombre_col = str(val).strip() if pd.notna(val) and str(val).strip() else f"Columna_{i+1}"
            nombre_col = " ".join(nombre_col.split())
            if nombre_col in vistos:
                vistos[nombre_col] += 1
                nombre_col = f"{nombre_col}_{vistos[nombre_col]}"
            else:
                vistos[nombre_col] = 1
            encabezados.append(nombre_col)

        df_limpio = df_crudo.iloc[mejor_fila + 1 :].copy()
        df_limpio.columns = encabezados
        df_limpio = df_limpio.dropna(how="all").reset_index(drop=True)
        return df_limpio

    df_limpio = df_crudo.copy()
    df_limpio.columns = [f"Columna_{i+1}" for i in range(df_limpio.shape[1])]
    df_limpio = df_limpio.dropna(how="all").reset_index(drop=True)
    return df_limpio


def _detectar_columna(columnas, candidatos, excluir=None):
    """Busca la primera columna coincidente en un DataFrame evitando falsos matches con 'total gravado'."""
    excl = set(excluir or [])
    col_map = {str(c).strip().lower(): c for c in columnas if c not in excl}
    for cand in candidatos:
        if cand in col_map:
            return col_map[cand]
    es_busqueda_iva = any(k in candidatos for k in ["iva", "impuesto", "imp", "tax", "13%", "13"])
    for c_low, c_orig in col_map.items():
        if es_busqueda_iva and "gravado" in c_low and "iva" not in c_low and "impuesto" not in c_low:
            continue
        for cand in candidatos:
            if cand in c_low:
                return c_orig
    return None


def _detectar_columna_fecha_automatica(df):
    """Detecta columna de fecha por nombre o por contenido con formato fecha."""
    col_nom = _detectar_columna(df.columns, ["fecha", "emision", "emisión", "date", "fec", "dia", "día"])
    if col_nom:
        return col_nom

    mejor_col = None
    mejor_validas = 0
    for col in df.columns:
        serie_str = df[col].astype(str).str.strip()
        if serie_str.str.len().median() > 25:
            continue
        fechas = pd.to_datetime(df[col], format="mixed", dayfirst=True, errors="coerce")
        validas = int(fechas.notna().sum())
        if validas > mejor_validas:
            mejor_validas = validas
            mejor_col = col
    return mejor_col if mejor_validas >= 1 else None


def _detectar_columna_monto_automatica(df, excluir_col=None):
    """Detecta columna de monto principal (priorizando 'total gravado') por nombre o contenido numérico."""
    excluir = [excluir_col] if excluir_col else []
    col_nom = _detectar_columna(
        df.columns,
        [
            "total gravado del 13%",
            "total gravado",
            "base gravada",
            "gravado",
            "subtotal",
            "base",
            "neto",
            "venta",
            "ventas",
            "ingreso",
            "ingresos",
            "monto",
            "importe",
            "total",
        ],
        excluir=excluir,
    )
    if col_nom:
        return col_nom

    mejor_col = None
    mejor_suma = -1.0
    for col in df.columns:
        if col in excluir:
            continue
        low = str(col).lower()
        if any(k in low for k in ["clave", "hora", "moneda", "estado", "tipo", "cedula", "cédula", "telefono", "teléfono", "iva", "impuesto", "descuento", "desc"]):
            continue
        vals = _limpiar_monto(df[col])
        positivos = vals[vals > 0]
        if len(positivos) >= 1:
            suma = float(positivos.sum())
            if suma > mejor_suma:
                mejor_suma = suma
                mejor_col = col
    return mejor_col


def _calcular_huella_diaria_detallada(empresa_id, fecha_dia, componentes_dict):
    """
    Genera una huella única basada en la empresa, fecha y desglose de componentes
    (cuentas, montos y cantidad de movimientos).
    """
    partes = [f"{int(empresa_id)}", f"{fecha_dia}"]
    for k in sorted(componentes_dict.keys()):
        partes.append(f"{k}:{componentes_dict[k]}")
    firma = "|".join(partes)
    return hashlib.sha256(firma.encode("utf-8")).hexdigest()


def _buscar_asientos_diarios_previos(conn, empresa_id, fechas_lista, tipo_asiento_sel=None):
    """
    Busca asientos diarios ya registrados para la empresa y fechas indicadas
    (correspondientes a importaciones diarias por comprobante MOV-YYYYMMDD).
    """
    if not fechas_lista:
        return pd.DataFrame(columns=["id", "num_asiento", "fecha", "tipo_asiento", "concepto", "monto_debe"])
    fechas_str = sorted({str(f) for f in fechas_lista})
    placeholders = ",".join(["?"] * len(fechas_str))
    params = [int(empresa_id)] + fechas_str
    return pd.read_sql_query(
        f"""
        SELECT ac.id, ac.num_asiento, ac.fecha, ac.tipo_asiento, ac.concepto,
               COALESCE(SUM(ad.debe), 0.0) AS monto_debe
        FROM asientos_cabecera ac
        LEFT JOIN asientos_detalle ad ON ac.id = ad.asiento_id
        WHERE ac.empresa_id = ?
          AND ac.num_comprobante LIKE 'MOV-%'
          AND ac.fecha IN ({placeholders})
        GROUP BY ac.id
        ORDER BY ac.fecha ASC, ac.num_asiento ASC
        """,
        conn,
        params=params,
    )


def _eliminar_asientos_por_ids(conn, ids_asientos):
    """Elimina detalle y cabecera de los asientos indicados."""
    if not ids_asientos:
        return 0
    ids_limpios = [int(x) for x in ids_asientos]
    placeholders = ",".join(["?"] * len(ids_limpios))
    cur = conn.cursor()
    cur.execute(f"DELETE FROM asientos_detalle WHERE asiento_id IN ({placeholders})", ids_limpios)
    res = cur.execute(f"DELETE FROM asientos_cabecera WHERE id IN ({placeholders})", ids_limpios)
    return int(res.rowcount or 0)


def _convertir_serie_a_crc(conn, df_work, col_serie_nombre, col_moneda, col_tc, cache_tc_fecha):
    """Convierte una serie numérica del Excel a Colones (₡) y retorna (lista_crc, lista_usd, lista_tc)."""
    if not col_serie_nombre or col_serie_nombre == "(Ninguna)" or col_serie_nombre not in df_work.columns:
        n = len(df_work)
        return [0.0] * n, [0.0] * n, [1.0] * n

    vals_orig = _limpiar_monto(df_work[col_serie_nombre])
    out_crc = []
    out_usd = []
    out_tc = []

    for idx, (_, row) in enumerate(df_work.iterrows()):
        f_dt = row["_fecha_dt"]
        m_orig = float(vals_orig.iloc[idx])
        mon = row["_moneda"]
        if mon == "USD":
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
            out_crc.append(round(m_orig * tc_val, 2))
            out_usd.append(round(m_orig, 2))
            out_tc.append(tc_val)
        else:
            out_crc.append(round(m_orig, 2))
            out_usd.append(0.0)
            out_tc.append(1.0)

    return out_crc, out_usd, out_tc


def importar_movimientos_diarios_multiconcepto(
    conn,
    empresa_id,
    df_raw,
    col_fecha_sel,
    col_principal_sel,
    modo_calculo="Base gravada + IVA 13% calculado (no restar IVA a la base)",
    col_iva_sel=None,
    col_desc_sel=None,
    col_otro_sel=None,
    col_total_sel=None,
    cta_cobro_debe_id=None,
    cta_ingreso_haber_id=None,
    cta_iva_id=None,
    cta_descuento_id=None,
    cta_otro_id=None,
    lado_otro="Haber",
    lineas_adicionales=None,
    tipo_asiento_sel="Ingresos",
    usuario_crea="Lic. Roy F. Esquivel González",
    prefijo_concepto="Movimientos acumulados del día",
    politica_existentes="Reemplazar asientos existentes de esas fechas",
    tasa_iva_calc=0.13,
):
    """
    Agrupa movimientos del Excel por día (fecha), construye asientos contables
    tomando la columna seleccionada como base gravada/principal, calculando el IVA
    (13% por defecto cuando corresponde) sin rebajarlo a la base y sin duplicar totales,
    valida partida doble y reemplaza o respeta fechas ya registradas.
    """
    if df_raw is None or df_raw.empty:
        return False, "El archivo no contiene filas de datos."

    if not col_fecha_sel or not col_principal_sel:
        return False, "Debe seleccionar las columnas de Fecha y Monto base / gravado."

    if not cta_cobro_debe_id or not cta_ingreso_haber_id:
        return False, "Debe seleccionar al menos la cuenta principal del Debe y la cuenta del Haber."

    col_moneda = _detectar_columna(df_raw.columns, ["moneda", "currency", "divisa"])
    col_tc = _detectar_columna(df_raw.columns, ["tipo_cambio", "tc", "tipocambio", "cambio"])
    col_cta_fila = _detectar_columna(
        df_raw.columns,
        ["codigo_cuenta", "cuenta_contable", "cod_cuenta", "codigo"],
    )

    df_cat = obtener_catalogo(conn, empresa_id)
    mapa_cod = {str(r["codigo"]).strip(): int(r["id"]) for _, r in df_cat.iterrows()}

    df_work = df_raw.copy()
    df_work["_fecha_dt"] = pd.to_datetime(
        df_work[col_fecha_sel], format="mixed", dayfirst=True, errors="coerce"
    ).dt.date
    df_work = df_work[df_work["_fecha_dt"].notna()].copy()
    if df_work.empty:
        return False, f"No se encontraron fechas válidas en la columna '{col_fecha_sel}'."

    if col_moneda:
        df_work["_moneda"] = (
            df_work[col_moneda]
            .astype(str)
            .str.strip()
            .str.upper()
            .apply(lambda m: "USD" if m in {"USD", "DOLARES", "DÓLARES", "$"} else "CRC")
        )
    else:
        df_work["_moneda"] = "CRC"

    cache_tc_fecha = {}
    p_crc, p_usd, p_tc = _convertir_serie_a_crc(
        conn, df_work, col_principal_sel, col_moneda, col_tc, cache_tc_fecha
    )
    df_work["_p_crc"] = p_crc
    df_work["_p_usd"] = p_usd
    df_work["_tc"] = p_tc

    tiene_col_iva = bool(col_iva_sel and col_iva_sel != "(Ninguna)")
    if tiene_col_iva:
        i_crc, i_usd, _ = _convertir_serie_a_crc(
            conn, df_work, col_iva_sel, col_moneda, col_tc, cache_tc_fecha
        )
    else:
        i_crc, i_usd = [0.0] * len(df_work), [0.0] * len(df_work)
    df_work["_iva_crc"] = i_crc
    df_work["_iva_usd"] = i_usd

    if col_desc_sel and col_desc_sel != "(Ninguna)":
        d_crc, d_usd, _ = _convertir_serie_a_crc(
            conn, df_work, col_desc_sel, col_moneda, col_tc, cache_tc_fecha
        )
    else:
        d_crc, d_usd = [0.0] * len(df_work), [0.0] * len(df_work)
    df_work["_desc_crc"] = [abs(x) for x in d_crc]
    df_work["_desc_usd"] = [abs(x) for x in d_usd]

    if col_otro_sel and col_otro_sel != "(Ninguna)":
        o_crc, o_usd, _ = _convertir_serie_a_crc(
            conn, df_work, col_otro_sel, col_moneda, col_tc, cache_tc_fecha
        )
    else:
        o_crc, o_usd = [0.0] * len(df_work), [0.0] * len(df_work)
    df_work["_otro_crc"] = o_crc
    df_work["_otro_usd"] = o_usd

    tiene_col_total = bool(col_total_sel and col_total_sel != "(Ninguna)")
    if tiene_col_total:
        t_crc, t_usd, _ = _convertir_serie_a_crc(
            conn, df_work, col_total_sel, col_moneda, col_tc, cache_tc_fecha
        )
    else:
        t_crc, t_usd = [0.0] * len(df_work), [0.0] * len(df_work)
    df_work["_tot_crc"] = t_crc
    df_work["_tot_usd"] = t_usd

    if col_cta_fila:
        df_work["_cta_base_id"] = (
            df_work[col_cta_fila]
            .astype(str)
            .str.strip()
            .apply(lambda c: mapa_cod.get(c, int(cta_ingreso_haber_id)))
        )
    else:
        df_work["_cta_base_id"] = int(cta_ingreso_haber_id)

    extras_fijos = []
    for item in lineas_adicionales or []:
        m_ext = round(float(item.get("monto_crc") or 0.0), 2)
        c_ext = item.get("cuenta_id")
        lado_ext = item.get("lado", "Haber")
        desc_ext = str(item.get("descripcion") or "Ajuste adicional").strip()
        if m_ext > 0 and c_ext:
            extras_fijos.append(
                {
                    "cuenta_id": int(c_ext),
                    "monto_crc": m_ext,
                    "lado": lado_ext,
                    "descripcion": desc_ext,
                }
            )

    fechas_en_archivo = sorted({str(f) for f in df_work["_fecha_dt"].unique()})
    df_previos = _buscar_asientos_diarios_previos(conn, empresa_id, fechas_en_archivo, tipo_asiento_sel)
    fechas_previas_set = set(df_previos["fecha"].astype(str).tolist()) if not df_previos.empty else set()
    modo_reemplazar = politica_existentes.startswith("Reemplazar")

    cur = conn.cursor()
    huellas_existentes = {
        r[0]
        for r in cur.execute(
            "SELECT huella_origen FROM asientos_cabecera WHERE empresa_id = ? AND huella_origen IS NOT NULL",
            (int(empresa_id),),
        ).fetchall()
    }

    asientos_reemplazados = 0
    if modo_reemplazar and not df_previos.empty:
        ids_a_borrar = [int(x) for x in df_previos["id"].tolist()]
        huellas_a_borrar = {
            r[0]
            for r in cur.execute(
                f"SELECT huella_origen FROM asientos_cabecera WHERE id IN ({','.join(['?']*len(ids_a_borrar))}) AND huella_origen IS NOT NULL",
                ids_a_borrar,
            ).fetchall()
        }
        huellas_existentes -= huellas_a_borrar
        asientos_reemplazados = _eliminar_asientos_por_ids(conn, ids_a_borrar)
        conn.commit()

    max_num = cur.execute(
        "SELECT COALESCE(MAX(num_asiento), 0) FROM asientos_cabecera WHERE empresa_id = ?",
        (int(empresa_id),),
    ).fetchone()[0]
    sig_num = int(max_num) + 1

    ahora_str = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    asientos_creados = 0
    asientos_omitidos = 0
    total_general_debe_crc = 0.0
    errores_dia = []

    for fecha_dia, grupo_dia in df_work.groupby("_fecha_dt", sort=True):
        fecha_str = str(fecha_dia)
        if not modo_reemplazar and fecha_str in fechas_previas_set:
            asientos_omitidos += 1
            continue

        cant_movs = len(grupo_dia)
        base_gravada = round(float(grupo_dia["_p_crc"].sum()), 2)
        tot_iva_col = round(float(grupo_dia["_iva_crc"].sum()), 2)
        tot_desc = round(float(grupo_dia["_desc_crc"].sum()), 2)
        tot_otro = round(float(grupo_dia["_otro_crc"].sum()), 2)
        tot_col_total = round(float(grupo_dia["_tot_crc"].sum()), 2)

        tot_usd_ref = round(
            float(
                (
                    grupo_dia["_tot_usd"]
                    if tiene_col_total
                    else (grupo_dia["_p_usd"] + grupo_dia["_iva_usd"] + grupo_dia["_otro_usd"])
                ).sum()
            ),
            2,
        )
        tc_prom = round(float(grupo_dia["_tc"].mean()), 4)

        if (
            base_gravada == 0
            and tot_iva_col == 0
            and tot_desc == 0
            and tot_otro == 0
            and tot_col_total == 0
            and not extras_fijos
        ):
            continue

        lineas_debe = []
        lineas_haber = []

        if modo_calculo.startswith("Base gravada + IVA 13% calculado"):
            tot_iva = (
                tot_iva_col
                if (tiene_col_iva and tot_iva_col > 0)
                else round(base_gravada * float(tasa_iva_calc), 2)
            )
            if tot_iva > 0 and not cta_iva_id:
                errores_dia.append(f"Día {fecha_dia}: hay IVA por ₡ {tot_iva:,.2f} pero no seleccionó cuenta de IVA.")
                continue
            if tot_desc > 0 and not cta_descuento_id:
                errores_dia.append(f"Día {fecha_dia}: hay descuentos por ₡ {tot_desc:,.2f} pero no seleccionó cuenta de Descuentos.")
                continue

            total_debe = round(base_gravada + tot_iva - tot_desc, 2)

            if total_debe > 0:
                lineas_debe.append((int(cta_cobro_debe_id), total_debe, tot_usd_ref, "Total cobrado/gravado + IVA"))
            if tot_desc > 0 and cta_descuento_id:
                lineas_debe.append((int(cta_descuento_id), tot_desc, 0.0, "Descuento"))

            if base_gravada > 0:
                for cta_b_id, sub_b in grupo_dia.groupby("_cta_base_id"):
                    m_b = round(float(sub_b["_p_crc"].sum()), 2)
                    if m_b > 0:
                        lineas_haber.append((int(cta_b_id), m_b, 0.0, "Base gravada"))

            if tot_iva > 0 and cta_iva_id:
                lineas_haber.append((int(cta_iva_id), tot_iva, 0.0, "IVA 13%"))

        elif modo_calculo.startswith("Desglosado: Venta/Base sin IVA"):
            tot_iva = tot_iva_col
            if tot_iva > 0 and not cta_iva_id:
                errores_dia.append(f"Día {fecha_dia}: hay IVA por ₡ {tot_iva:,.2f} pero no seleccionó cuenta de IVA.")
                continue
            if tot_desc > 0 and not cta_descuento_id:
                errores_dia.append(f"Día {fecha_dia}: hay descuentos por ₡ {tot_desc:,.2f} pero no seleccionó cuenta de Descuentos.")
                continue

            total_debe = round(base_gravada + tot_iva - tot_desc, 2)
            if total_debe > 0:
                lineas_debe.append((int(cta_cobro_debe_id), total_debe, tot_usd_ref, "Total a cobrar/recibir"))
            if tot_desc > 0 and cta_descuento_id:
                lineas_debe.append((int(cta_descuento_id), tot_desc, 0.0, "Descuento"))
            if base_gravada > 0:
                for cta_b_id, sub_b in grupo_dia.groupby("_cta_base_id"):
                    m_b = round(float(sub_b["_p_crc"].sum()), 2)
                    if m_b > 0:
                        lineas_haber.append((int(cta_b_id), m_b, 0.0, "Venta/Base sin IVA"))
            if tot_iva > 0 and cta_iva_id:
                lineas_haber.append((int(cta_iva_id), tot_iva, 0.0, "IVA"))

        else:
            tot_iva = 0.0
            if tot_desc > 0 and not cta_descuento_id:
                errores_dia.append(f"Día {fecha_dia}: hay descuentos por ₡ {tot_desc:,.2f} pero no seleccionó cuenta de Descuentos.")
                continue
            total_debe = round(base_gravada - tot_desc, 2)
            if total_debe > 0:
                lineas_debe.append((int(cta_cobro_debe_id), total_debe, tot_usd_ref, "Base sin IVA"))
            if tot_desc > 0 and cta_descuento_id:
                lineas_debe.append((int(cta_descuento_id), tot_desc, 0.0, "Descuento"))
            if base_gravada > 0:
                for cta_b_id, sub_b in grupo_dia.groupby("_cta_base_id"):
                    m_b = round(float(sub_b["_p_crc"].sum()), 2)
                    if m_b > 0:
                        lineas_haber.append((int(cta_b_id), m_b, 0.0, "Base"))

        if abs(tot_otro) > 0:
            if not cta_otro_id:
                errores_dia.append(f"Día {fecha_dia}: hay otro movimiento por ₡ {tot_otro:,.2f} pero no seleccionó cuenta.")
                continue
            m_o_abs = round(abs(tot_otro), 2)
            if lado_otro == "Debe":
                lineas_debe.append((int(cta_otro_id), m_o_abs, 0.0, "Otro movimiento"))
            else:
                lineas_haber.append((int(cta_otro_id), m_o_abs, 0.0, "Otro movimiento"))

        for ext in extras_fijos:
            if ext["lado"] == "Debe":
                lineas_debe.append((ext["cuenta_id"], ext["monto_crc"], 0.0, ext["descripcion"]))
            else:
                lineas_haber.append((ext["cuenta_id"], ext["monto_crc"], 0.0, ext["descripcion"]))

        suma_d = round(sum(x[1] for x in lineas_debe), 2)
        suma_h = round(sum(x[1] for x in lineas_haber), 2)

        if abs(suma_d - suma_h) >= 0.02:
            errores_dia.append(
                f"Día {fecha_dia}: descuadrado (Debe ₡ {suma_d:,.2f} vs Haber ₡ {suma_h:,.2f}). Revise cuentas/montos."
            )
            continue

        if abs(suma_d - suma_h) > 0 and lineas_haber:
            c_u, m_u, u_u, e_u = lineas_haber[-1]
            lineas_haber[-1] = (c_u, round(m_u + (suma_d - suma_h), 2), u_u, e_u)
            suma_h = round(sum(x[1] for x in lineas_haber), 2)

        comp_huella = {
            "movs": cant_movs,
            "debe": suma_d,
            "haber": suma_h,
            "iva": tot_iva,
            "desc": tot_desc,
            "otro": tot_otro,
            "lineas_d": [(x[0], x[1]) for x in lineas_debe],
            "lineas_h": [(x[0], x[1]) for x in lineas_haber],
        }
        huella = _calcular_huella_diaria_detallada(empresa_id, fecha_dia, comp_huella)
        if not modo_reemplazar and huella in huellas_existentes:
            asientos_omitidos += 1
            continue

        periodo_str = fecha_dia.strftime("%Y-%m")
        mon_cab = "USD" if tot_usd_ref > 0 else "CRC"

        detalles_texto = []
        if tot_iva > 0:
            detalles_texto.append(f"IVA ₡ {tot_iva:,.2f}")
        if tot_desc > 0:
            detalles_texto.append(f"Desc. ₡ {tot_desc:,.2f}")
        if abs(tot_otro) > 0:
            detalles_texto.append(f"Otro ₡ {tot_otro:,.2f}")
        for ext in extras_fijos:
            detalles_texto.append(f"{ext['descripcion']} ₡ {ext['monto_crc']:,.2f}")
        if tot_usd_ref > 0:
            detalles_texto.append(f"Ref. USD $ {tot_usd_ref:,.2f}")

        concepto_dia = f"{prefijo_concepto} {fecha_dia} ({cant_movs} mov.)"
        if detalles_texto:
            concepto_dia += " [" + " | ".join(detalles_texto) + "]"

        cur.execute(
            """
            INSERT INTO asientos_cabecera (
                empresa_id, num_asiento, fecha, periodo, concepto, tipo_asiento,
                fecha_registro, fecha_comprobante, forma_pago, num_comprobante,
                num_cheque, usuario_creacion, moneda_dig, tipo_cambio_bccr, modalidad_tc,
                huella_origen
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (
                int(empresa_id),
                sig_num,
                fecha_str,
                periodo_str,
                concepto_dia,
                tipo_asiento_sel,
                ahora_str,
                fecha_str,
                "Consolidado Diario",
                f"MOV-{fecha_dia.strftime('%Y%m%d')}",
                "",
                str(usuario_crea).strip(),
                mon_cab,
                tc_prom,
                "BCCR/Acumulado" if mon_cab == "USD" else "N/A",
                huella,
            ),
        )
        asiento_id = cur.lastrowid

        agg_debe = {}
        for c_id, m_c, m_u, _ in lineas_debe:
            agg_debe.setdefault(c_id, [0.0, 0.0])
            agg_debe[c_id][0] = round(agg_debe[c_id][0] + m_c, 2)
            agg_debe[c_id][1] = round(agg_debe[c_id][1] + m_u, 2)

        for c_id, (m_c, m_u) in agg_debe.items():
            if m_c > 0:
                cur.execute(
                    """
                    INSERT INTO asientos_detalle (
                        asiento_id, cuenta_id, debe, haber, conciliado,
                        moneda_origen, monto_usd_debe, monto_usd_haber, tipo_cambio_aplicado
                    ) VALUES (?, ?, ?, ?, 0, ?, ?, ?, ?)
                    """,
                    (asiento_id, int(c_id), m_c, 0.0, mon_cab, m_u, 0.0, tc_prom),
                )

        agg_haber = {}
        for c_id, m_c, m_u, _ in lineas_haber:
            agg_haber.setdefault(c_id, [0.0, 0.0])
            agg_haber[c_id][0] = round(agg_haber[c_id][0] + m_c, 2)
            agg_haber[c_id][1] = round(agg_haber[c_id][1] + m_u, 2)

        for c_id, (m_c, m_u) in agg_haber.items():
            if m_c > 0:
                cur.execute(
                    """
                    INSERT INTO asientos_detalle (
                        asiento_id, cuenta_id, debe, haber, conciliado,
                        moneda_origen, monto_usd_debe, monto_usd_haber, tipo_cambio_aplicado
                    ) VALUES (?, ?, ?, ?, 0, ?, ?, ?, ?)
                    """,
                    (asiento_id, int(c_id), 0.0, m_c, mon_cab, 0.0, m_u, tc_prom),
                )

        huellas_existentes.add(huella)
        sig_num += 1
        asientos_creados += 1
        total_general_debe_crc = round(total_general_debe_crc + suma_d, 2)

    if asientos_creados > 0 or asientos_reemplazados > 0:
        guardar_y_sincronizar(conn)

    if asientos_creados == 0 and errores_dia:
        return False, "No se contabilizaron asientos. Detalles: " + " ; ".join(errores_dia)

    if asientos_creados == 0 and asientos_omitidos > 0:
        return (
            False,
            f"No se crearon asientos nuevos: los {asientos_omitidos} día(s) del archivo ya estaban contabilizados y se omitieron.",
        )

    if asientos_creados == 0:
        return False, "No se generaron asientos diarios con los datos seleccionados."

    partes_msg = [
        f"Se registraron {asientos_creados} asiento(s) diario(s) por ₡ {total_general_debe_crc:,.2f}."
    ]
    if asientos_reemplazados > 0:
        partes_msg.append(
            f"Se reemplazaron {asientos_reemplazados} asiento(s) previo(s) de fechas ya cargadas anteriormente."
        )
    if asientos_omitidos > 0:
        partes_msg.append(f"Se omitieron {asientos_omitidos} día(s) ya registrados.")
    if errores_dia:
        partes_msg.append("Días con advertencias: " + " ; ".join(errores_dia))

    return True, " ".join(partes_msg)


# ==========================================
# EXPORTADORES DE LIBRO DIARIO (EXCEL, WORD, PDF)
# ==========================================
def obtener_detalle_libro_diario_rango(conn, empresa_id, f_desde, f_hasta):
    """Obtiene todas las líneas de asientos en un rango de fechas para reportes."""
    return pd.read_sql_query(
        """
        SELECT ac.num_asiento AS "Asiento",
               ac.fecha AS "Fecha",
               ac.tipo_asiento AS "Tipo",
               COALESCE(ac.num_comprobante, '') AS "Comprobante",
               ac.concepto AS "Concepto",
               c.codigo AS "Código",
               c.nombre AS "Cuenta",
               COALESCE(ad.debe, 0.0) AS "Debe (₡)",
               COALESCE(ad.haber, 0.0) AS "Haber (₡)"
        FROM asientos_cabecera ac
        JOIN asientos_detalle ad ON ac.id = ad.asiento_id
        JOIN catalogo_cuentas c ON ad.cuenta_id = c.id
        WHERE ac.empresa_id = ? AND ac.fecha BETWEEN ? AND ?
        ORDER BY ac.fecha ASC, ac.num_asiento ASC, ad.id ASC
        """,
        conn,
        params=(int(empresa_id), str(f_desde), str(f_hasta)),
    )


def generar_excel_libro_diario(empresa_info, df_resumen, df_detalle, f_desde, f_hasta):
    """Genera un archivo Excel (.xlsx) formateado con el Libro Diario del rango."""
    output = io.BytesIO()
    razon = str(empresa_info.get("razon_social") or "Cliente")
    cedula = str(empresa_info.get("cedula") or "")

    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df_detalle.to_excel(writer, index=False, sheet_name="Detalle Libro Diario", startrow=4)
        df_resumen.to_excel(writer, index=False, sheet_name="Resumen Asientos", startrow=4)

        wb = writer.book
        from openpyxl.styles import Alignment, Font, PatternFill

        fill_hdr = PatternFill(start_color="1B365D", end_color="1B365D", fill_type="solid")
        font_hdr = Font(color="FFFFFF", bold=True)
        font_title = Font(size=13, bold=True, color="1B365D")

        for ws_name, df_ref in [("Detalle Libro Diario", df_detalle), ("Resumen Asientos", df_resumen)]:
            ws = wb[ws_name]
            ws["A1"] = f"REPORTE DE LIBRO DIARIO — {razon}"
            ws["A1"].font = font_title
            ws["A2"] = f"Cédula: {cedula} | Período: Del {f_desde} al {f_hasta}"
            ws["A3"] = f"Generado: {datetime.datetime.now().strftime('%Y-%m-%d %H:%M')}"

            for col_idx in range(1, len(df_ref.columns) + 1):
                cell = ws.cell(row=5, column=col_idx)
                cell.fill = fill_hdr
                cell.font = font_hdr
                cell.alignment = Alignment(horizontal="center")

            fila_tot = 6 + len(df_ref)
            ws.cell(row=fila_tot, column=1, value="TOTALES").font = Font(bold=True)
            for idx_c, col_name in enumerate(df_ref.columns, start=1):
                if "(₡)" in str(col_name):
                    tot_val = float(pd.to_numeric(df_ref[col_name], errors="coerce").fillna(0).sum())
                    c_tot = ws.cell(row=fila_tot, column=idx_c, value=tot_val)
                    c_tot.font = Font(bold=True)
                    c_tot.number_format = "#,##0.00"
                    for r_i in range(6, fila_tot):
                        ws.cell(row=r_i, column=idx_c).number_format = "#,##0.00"

            for col in ws.columns:
                max_len = 0
                col_letter = col[0].column_letter
                for cell in col:
                    if cell.row >= 5 and cell.value is not None:
                        max_len = max(max_len, len(str(cell.value)))
                ws.column_dimensions[col_letter].width = min(max(max_len + 3, 12), 45)

    return output.getvalue()


def generar_word_libro_diario(empresa_info, df_detalle, f_desde, f_hasta):
    """Genera un documento Word (.docx) con el Libro Diario del cliente y rango de fechas."""
    from docx import Document
    from docx.enum.table import WD_TABLE_ALIGNMENT
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.shared import Inches, Pt, RGBColor

    doc = Document()
    for section in doc.sections:
        section.top_margin = Inches(0.6)
        section.bottom_margin = Inches(0.6)
        section.left_margin = Inches(0.5)
        section.right_margin = Inches(0.5)

    razon = str(empresa_info.get("razon_social") or "Cliente")
    cedula = str(empresa_info.get("cedula") or "")

    p_tit = doc.add_paragraph()
    p_tit.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r_tit = p_tit.add_run(f"LIBRO DIARIO GENERAL\n{razon}")
    r_tit.bold = True
    r_tit.font.size = Pt(14)
    r_tit.font.color.rgb = RGBColor(0x1B, 0x36, 0x5D)

    p_sub = doc.add_paragraph()
    p_sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r_sub = p_sub.add_run(
        f"Cédula: {cedula}  |  Rango de Fechas: Del {f_desde} al {f_hasta}\n"
        f"Expresado en Colones Costarricenses (₡)"
    )
    r_sub.font.size = Pt(9.5)

    cols = ["Asiento", "Fecha", "Comprobante", "Concepto", "Código", "Cuenta", "Debe (₡)", "Haber (₡)"]
    tabla = doc.add_table(rows=1, cols=len(cols))
    tabla.style = "Table Grid"
    tabla.alignment = WD_TABLE_ALIGNMENT.CENTER

    hdr_cells = tabla.rows[0].cells
    for i, titulo_col in enumerate(cols):
        hdr_cells[i].text = titulo_col
        for p in hdr_cells[i].paragraphs:
            for run in p.runs:
                run.bold = True
                run.font.size = Pt(8)

    tot_debe = 0.0
    tot_haber = 0.0
    for _, row in df_detalle.iterrows():
        d_val = float(row["Debe (₡)"])
        h_val = float(row["Haber (₡)"])
        tot_debe += d_val
        tot_haber += h_val

        row_cells = tabla.add_row().cells
        vals = [
            str(row["Asiento"]),
            str(row["Fecha"]),
            str(row["Comprobante"]),
            str(row["Concepto"]),
            str(row["Código"]),
            str(row["Cuenta"]),
            f"{d_val:,.2f}",
            f"{h_val:,.2f}",
        ]
        for i, v in enumerate(vals):
            row_cells[i].text = v
            for p in row_cells[i].paragraphs:
                if i >= 6:
                    p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
                for run in p.runs:
                    run.font.size = Pt(7.5)

    tot_cells = tabla.add_row().cells
    tot_cells[5].text = "TOTALES DEL PERÍODO (₡)"
    tot_cells[6].text = f"{tot_debe:,.2f}"
    tot_cells[7].text = f"{tot_haber:,.2f}"
    for i in (5, 6, 7):
        for p in tot_cells[i].paragraphs:
            if i >= 6:
                p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            for run in p.runs:
                run.bold = True
                run.font.size = Pt(8)

    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()


def generar_pdf_libro_diario(empresa_info, df_detalle, f_desde, f_hasta):
    """Genera un archivo PDF con el Libro Diario del cliente y rango de fechas."""
    from reportlab.lib import colors
    from reportlab.lib.pagesizes import letter, landscape
    from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
    from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

    buf = io.BytesIO()
    doc = SimpleDocTemplate(
        buf,
        pagesize=landscape(letter),
        leftMargin=24,
        rightMargin=24,
        topMargin=24,
        bottomMargin=24,
    )
    styles = getSampleStyleSheet()
    estilo_celda = ParagraphStyle("celda", parent=styles["Normal"], fontSize=7, leading=8.5)
    estilo_hdr = ParagraphStyle(
        "hdr", parent=styles["Normal"], fontSize=7.5, leading=9, textColor=colors.white, fontName="Helvetica-Bold"
    )

    razon = str(empresa_info.get("razon_social") or "Cliente")
    cedula = str(empresa_info.get("cedula") or "")

    elementos = [
        Paragraph(f"<b>LIBRO DIARIO GENERAL — {razon}</b>", styles["Title"]),
        Paragraph(
            f"Cédula: <b>{cedula}</b> | Rango de Fechas: <b>Del {f_desde} al {f_hasta}</b> | Moneda: Colones (₡)",
            styles["Normal"],
        ),
        Spacer(1, 10),
    ]

    data = [
        [
            Paragraph("Asiento", estilo_hdr),
            Paragraph("Fecha", estilo_hdr),
            Paragraph("Comprobante", estilo_hdr),
            Paragraph("Concepto", estilo_hdr),
            Paragraph("Código", estilo_hdr),
            Paragraph("Cuenta Contable", estilo_hdr),
            Paragraph("Debe (₡)", estilo_hdr),
            Paragraph("Haber (₡)", estilo_hdr),
        ]
    ]

    tot_debe = 0.0
    tot_haber = 0.0
    for _, row in df_detalle.iterrows():
        d_val = float(row["Debe (₡)"])
        h_val = float(row["Haber (₡)"])
        tot_debe += d_val
        tot_haber += h_val
        data.append(
            [
                Paragraph(str(row["Asiento"]), estilo_celda),
                Paragraph(str(row["Fecha"]), estilo_celda),
                Paragraph(str(row["Comprobante"]), estilo_celda),
                Paragraph(str(row["Concepto"]), estilo_celda),
                Paragraph(str(row["Código"]), estilo_celda),
                Paragraph(str(row["Cuenta"]), estilo_celda),
                Paragraph(f"{d_val:,.2f}", estilo_celda),
                Paragraph(f"{h_val:,.2f}", estilo_celda),
            ]
        )

    data.append(
        [
            "",
            "",
            "",
            "",
            "",
            Paragraph("<b>TOTALES (₡)</b>", estilo_celda),
            Paragraph(f"<b>{tot_debe:,.2f}</b>", estilo_celda),
            Paragraph(f"<b>{tot_haber:,.2f}</b>", estilo_celda),
        ]
    )

    col_widths = [42, 58, 72, 185, 58, 165, 80, 80]
    tabla = Table(data, colWidths=col_widths, repeatRows=1)
    tabla.setStyle(
        TableStyle(
            [
                ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1B365D")),
                ("GRID", (0, 0), (-1, -1), 0.4, colors.HexColor("#CBD5E1")),
                ("ROWBACKGROUNDS", (0, 1), (-1, -2), [colors.white, colors.HexColor("#F8FAFC")]),
                ("BACKGROUND", (0, -1), (-1, -1), colors.HexColor("#E2E8F0")),
                ("VALIGN", (0, 0), (-1, -1), "TOP"),
                ("ALIGN", (6, 1), (7, -1), "RIGHT"),
            ]
        )
    )
    elementos.append(tabla)
    doc.build(elementos)
    return buf.getvalue()


def ejecutar_backup_automatico(db_path):
    os.makedirs("backups", exist_ok=True)
    ts = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
    ruta_zip = os.path.join("backups", f"backup_contable_{ts}.zip")
    with zipfile.ZipFile(ruta_zip, "w", zipfile.ZIP_DEFLATED) as zf:
        if os.path.exists(db_path):
            zf.write(db_path, arcname=os.path.basename(db_path))
        for archivo in os.listdir("."):
            if archivo.endswith(".py"):
                zf.write(archivo, arcname=archivo)
    return ruta_zip


def restaurar_desde_backup(zip_file, db_path):
    try:
        with zipfile.ZipFile(zip_file, "r") as zf:
            nombres = zf.namelist()
            db_en_zip = [n for n in nombres if n.endswith(".db")]
            if not db_en_zip:
                return False, "El archivo ZIP no contiene ninguna base de datos (.db)."
            data_db = zf.read(db_en_zip[0])
            with open(db_path, "wb") as f_out:
                f_out.write(data_db)
        return True, "Base de datos restaurada correctamente desde el respaldo."
    except Exception as e:
        return False, f"Error al restaurar respaldo: {e}"


# ==========================================
# BARRA LATERAL (SELECTOR DE EMPRESA Y MENÚ)
# ==========================================
with st.sidebar:
    st.markdown("## 📊 Contabilidad NIIF CR")
    st.caption("Gestión Contable, Tributaria y Financiera")

    df_empresas = obtener_empresas(conn)
    if df_empresas.empty:
        st.warning("No hay empresas activas registradas. Cree una en 'Empresas y Catálogo'.")
        empresa_id = None
        empresa_info = {}
    else:
        opciones_emp = {
            f"{r['razon_social']} ({r['cedula']})": int(r["id"])
            for _, r in df_empresas.iterrows()
        }
        emp_label = st.selectbox("🏢 Empresa Activa:", list(opciones_emp.keys()))
        empresa_id = opciones_emp[emp_label]
        empresa_info = df_empresas[df_empresas["id"] == empresa_id].iloc[0].to_dict()

    st.divider()

    menu = st.radio(
        "📌 Módulos del Sistema:",
        [
            "🏢 Empresas y Catálogo",
            "💰 Saldos Iniciales",
            "📝 Asientos Contables",
            "📥 Importar desde Excel",
            "🏦 Conciliación Bancaria",
            "📑 Reportes Financieros NIIF",
            "📊 Análisis Financiero Integral",
            "🧾 Liquidación IVA (D-104)",
            "🏛️ Impuesto Renta (D-101)",
            "🛡️ Respaldos y Nube",
        ],
    )

    st.divider()
    col_sync1, col_sync2 = st.columns(2)
    with col_sync1:
        if st.button("⬇️ Nube", use_container_width=True, help="Descargar última versión desde Google Sheets"):
            forzar_refresco_desde_sheets(conn)
            st.toast("Base de datos sincronizada desde Google Sheets.", icon="✅")
            st.rerun()
    with col_sync2:
        if st.button("⬆️ Subir", use_container_width=True, help="Respaldar BD actual en Google Sheets"):
            subir_bd_a_sheets(conn)
            st.toast("Datos respaldados en Google Sheets.", icon="☁️")


# ==========================================
# ENCABEZADO CORPORATIVO
# ==========================================
if empresa_id:
    renderizar_encabezado_corporativo(
        empresa_info,
        subtitulo=f"Módulo Activo: {menu}",
    )
else:
    st.title("📊 Sistema Contable NIIF - Costa Rica")


# ==========================================
# 1. MÓDULO: EMPRESAS Y CATÁLOGO DE CUENTAS
# ==========================================
if menu == "🏢 Empresas y Catálogo":
    tab_emp, tab_cat, tab_plantilla = st.tabs(
        ["🏢 Gestión de Empresas", "📒 Catálogo de Cuentas", "📋 Plantilla Maestra"]
    )

    with tab_emp:
        st.subheader("Registrar Nueva Empresa / Contribuyente")
        with st.form("form_nueva_empresa", clear_on_submit=True):
            c1, c2, c3 = st.columns(3)
            tipo_contrib = c1.selectbox(
                "Tipo de Contribuyente",
                ["Persona Jurídica", "Persona Física", "Asociación / ASADA", "Régimen Simplificado"],
            )
            cedula = c2.text_input("Cédula Jurídica / Física *", placeholder="Ej: 3-101-123456")
            razon_social = c3.text_input("Razón Social / Nombre *", placeholder="Ej: Inversiones del Valle S.A.")

            c4, c5, c6 = st.columns(3)
            nombre_comercial = c4.text_input("Nombre Comercial")
            representante = c5.text_input("Representante Legal")
            fecha_inicio_act = c6.date_input("Fecha Inicio Actividades", value=datetime.date(2025, 1, 1))

            actividad = st.text_input("Actividad Económica (CIIU)")
            clonar_plantilla = st.checkbox("Copiar automáticamente la Plantilla Maestra de Cuentas", value=True)

            if st.form_submit_button("💾 Guardar Empresa", type="primary"):
                if not cedula.strip() or not razon_social.strip():
                    st.error("La cédula y la razón social son obligatorias.")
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
                            (
                                tipo_contrib,
                                cedula.strip(),
                                razon_social.strip(),
                                nombre_comercial.strip(),
                                representante.strip(),
                                actividad.strip(),
                                str(fecha_inicio_act),
                            ),
                        )
                        nueva_emp_id = cur.lastrowid
                        if clonar_plantilla:
                            cur.execute(
                                """
                                INSERT INTO catalogo_cuentas (empresa_id, codigo, nombre, tipo, acepta_movimiento)
                                SELECT ?, codigo, nombre, tipo, acepta_movimiento
                                FROM plantilla_catalogo_cuentas
                                """,
                                (nueva_emp_id,),
                            )
                        guardar_y_sincronizar(conn)
                        st.session_state["emp_editar_sel_id"] = int(nueva_emp_id)
                        st.success(f"Empresa '{razon_social}' creada correctamente.")
                        st.rerun()
                    except sqlite3.IntegrityError:
                        st.error("Ya existe una empresa registrada con esa cédula.")

        df_todas_emp = obtener_todas_empresas(conn)

        if not df_todas_emp.empty:
            st.divider()
            st.subheader("Empresas Registradas")
            st.dataframe(
                df_todas_emp[
                    [
                        "id",
                        "cedula",
                        "razon_social",
                        "nombre_comercial",
                        "tipo_contribuyente",
                        "representante_legal",
                        "fecha_inicio_actividades",
                        "activa",
                    ]
                ],
                use_container_width=True,
                hide_index=True,
            )

            st.divider()
            st.subheader("✏️ Modificar o 🗑️ Eliminar Empresa")

            ids_disponibles = [int(x) for x in df_todas_emp["id"].tolist()]
            default_id = st.session_state.get("emp_editar_sel_id", empresa_id or ids_disponibles[0])
            if default_id not in ids_disponibles:
                default_id = ids_disponibles[0]

            emp_sel_id = st.selectbox(
                "Seleccione la empresa a modificar o eliminar:",
                ids_disponibles,
                index=ids_disponibles.index(default_id),
                format_func=lambda x: (
                    f"[{x}] {df_todas_emp[df_todas_emp['id']==x]['razon_social'].values[0]} "
                    f"({df_todas_emp[df_todas_emp['id']==x]['cedula'].values[0]})"
                ),
                key="selector_gestion_empresa",
            )
            st.session_state["emp_editar_sel_id"] = int(emp_sel_id)
            emp_row = df_todas_emp[df_todas_emp["id"] == emp_sel_id].iloc[0]

            tipos_posibles = [
                "Persona Jurídica",
                "Persona Física",
                "Asociación / ASADA",
                "Régimen Simplificado",
            ]
            tipo_actual = str(emp_row.get("tipo_contribuyente") or tipos_posibles[0])
            if tipo_actual not in tipos_posibles:
                tipos_posibles.append(tipo_actual)

            fecha_act_dt = _parsear_fecha_segura(emp_row.get("fecha_inicio_actividades"))

            with st.form(f"form_editar_empresa_{emp_sel_id}"):
                e1, e2, e3 = st.columns(3)
                ed_tipo = e1.selectbox(
                    "Tipo de Contribuyente",
                    tipos_posibles,
                    index=tipos_posibles.index(tipo_actual),
                )
                ed_cedula = e2.text_input("Cédula Jurídica / Física *", value=str(emp_row.get("cedula") or ""))
                ed_razon = e3.text_input("Razón Social / Nombre *", value=str(emp_row.get("razon_social") or ""))

                e4, e5, e6 = st.columns(3)
                ed_nom_com = e4.text_input("Nombre Comercial", value=str(emp_row.get("nombre_comercial") or ""))
                ed_rep = e5.text_input("Representante Legal", value=str(emp_row.get("representante_legal") or ""))
                ed_fecha = e6.date_input("Fecha Inicio Actividades", value=fecha_act_dt)

                ea1, ea2 = st.columns([4, 1])
                ed_act_econ = ea1.text_input("Actividad Económica (CIIU)", value=str(emp_row.get("actividad_economica") or ""))
                ed_activa = ea2.checkbox("Empresa Activa", value=bool(int(emp_row.get("activa") or 0)))

                if st.form_submit_button("💾 Guardar Cambios de Empresa", type="primary"):
                    if not ed_cedula.strip() or not ed_razon.strip():
                        st.error("La cédula y la razón social son obligatorias.")
                    else:
                        try:
                            conn.execute(
                                """
                                UPDATE empresas
                                SET tipo_contribuyente = ?,
                                    cedula = ?,
                                    razon_social = ?,
                                    nombre_comercial = ?,
                                    representante_legal = ?,
                                    actividad_economica = ?,
                                    fecha_inicio_actividades = ?,
                                    activa = ?
                                WHERE id = ?
                                """,
                                (
                                    ed_tipo,
                                    ed_cedula.strip(),
                                    ed_razon.strip(),
                                    ed_nom_com.strip(),
                                    ed_rep.strip(),
                                    ed_act_econ.strip(),
                                    str(ed_fecha),
                                    1 if ed_activa else 0,
                                    int(emp_sel_id),
                                ),
                            )
                            guardar_y_sincronizar(conn)
                            st.success(f"Empresa '{ed_razon.strip()}' actualizada correctamente.")
                            st.rerun()
                        except sqlite3.IntegrityError:
                            st.error("Ya existe otra empresa registrada con esa cédula.")

            with st.expander(f"🗑️ Eliminar Empresa: {emp_row['razon_social']} (ID {emp_sel_id})"):
                st.warning(
                    "Esta acción eliminará permanentemente la empresa seleccionada y todos sus datos "
                    "contables asociados (catálogo de cuentas, saldos iniciales, asientos, conciliaciones y declaraciones)."
                )
                confirmar_borrado = st.checkbox(
                    f"Confirmo que deseo eliminar permanentemente a '{emp_row['razon_social']}'",
                    key=f"conf_borrar_emp_{emp_sel_id}",
                )
                if st.button(
                    "🗑️ Eliminar Empresa Permanentemente",
                    type="secondary",
                    disabled=not confirmar_borrado,
                    key=f"btn_borrar_emp_{emp_sel_id}",
                ):
                    eliminar_empresa_completa(conn, emp_sel_id)
                    st.session_state.pop("emp_editar_sel_id", None)
                    st.success("Empresa eliminada correctamente.")
                    st.rerun()

    with tab_cat:
        if not empresa_id:
            st.info("Seleccione o cree una empresa primero.")
        else:
            st.subheader(f"Catálogo de Cuentas — {empresa_info['razon_social']}")

            with st.form("form_nueva_cuenta", clear_on_submit=True):
                st.markdown("**➕ Crear Nueva Cuenta**")
                c1, c2, c3, c4 = st.columns([2, 4, 2, 2])
                cod_cta = c1.text_input("Código *", placeholder="Ej: 1.1.01.05")
                nom_cta = c2.text_input("Nombre de la Cuenta *", placeholder="Ej: Banco Nacional Colones")
                tipo_cta = c3.selectbox("Tipo *", ["Activo", "Pasivo", "Patrimonio", "Ingreso", "Costo", "Gasto"])
                acepta_mov = c4.selectbox("¿Acepta Movimiento?", ["Sí (Detalle)", "No (Título/Mayor)"])

                if st.form_submit_button("➕ Agregar Cuenta", type="primary"):
                    ok, msg = crear_cuenta_catalogo(
                        conn,
                        empresa_id,
                        cod_cta,
                        nom_cta,
                        tipo_cta,
                        1 if acepta_mov.startswith("Sí") else 0,
                    )
                    if ok:
                        st.success(msg)
                        st.rerun()
                    else:
                        st.error(msg)

            df_cat = obtener_catalogo(conn, empresa_id)
            if not df_cat.empty:
                st.dataframe(
                    df_cat,
                    use_container_width=True,
                    hide_index=True,
                    column_config={
                        "id": "ID",
                        "codigo": "Código",
                        "nombre": "Nombre de Cuenta",
                        "tipo": "Elemento NIIF",
                        "acepta_movimiento": st.column_config.CheckboxColumn("Movimiento"),
                    },
                )

                st.divider()
                st.markdown("**✏️ Modificar o 🗑️ Borrar Cuenta Existente**")
                ids_cta = [int(x) for x in df_cat["id"].tolist()]
                cta_edit_id = st.selectbox(
                    "Seleccione la cuenta a modificar o eliminar:",
                    ids_cta,
                    format_func=lambda x: (
                        f"{df_cat[df_cat['id']==x]['codigo'].values[0]} - "
                        f"{df_cat[df_cat['id']==x]['nombre'].values[0]} "
                        f"({df_cat[df_cat['id']==x]['tipo'].values[0]})"
                    ),
                    key="sel_cta_gestion",
                )
                cta_row = df_cat[df_cat["id"] == cta_edit_id].iloc[0]
                tipos_cta_disp = ["Activo", "Pasivo", "Patrimonio", "Ingreso", "Costo", "Gasto"]
                tipo_cta_act = str(cta_row["tipo"] or "Activo")
                if tipo_cta_act not in tipos_cta_disp:
                    tipos_cta_disp.append(tipo_cta_act)

                with st.form(f"form_editar_cuenta_{cta_edit_id}"):
                    ec1, ec2, ec3, ec4 = st.columns([2, 4, 2, 2])
                    ed_cod = ec1.text_input("Código *", value=str(cta_row["codigo"] or ""))
                    ed_nom = ec2.text_input("Nombre de la Cuenta *", value=str(cta_row["nombre"] or ""))
                    ed_tipo = ec3.selectbox("Tipo *", tipos_cta_disp, index=tipos_cta_disp.index(tipo_cta_act))
                    ed_mov = ec4.selectbox(
                        "¿Acepta Movimiento?",
                        ["Sí (Detalle)", "No (Título/Mayor)"],
                        index=0 if int(cta_row["acepta_movimiento"] or 0) == 1 else 1,
                    )

                    if st.form_submit_button("💾 Guardar Cambios de Cuenta", type="primary"):
                        ok, msg = actualizar_cuenta_catalogo(
                            conn,
                            empresa_id,
                            cta_edit_id,
                            ed_cod,
                            ed_nom,
                            ed_tipo,
                            1 if ed_mov.startswith("Sí") else 0,
                        )
                        if ok:
                            st.success(msg)
                            st.rerun()
                        else:
                            st.error(msg)

                with st.expander(f"🗑️ Borrar Cuenta: {cta_row['codigo']} - {cta_row['nombre']}"):
                    st.caption("Solo se pueden eliminar cuentas que no tengan asientos contables ni saldos iniciales.")
                    conf_cta = st.checkbox(
                        f"Confirmo borrar la cuenta '{cta_row['codigo']} - {cta_row['nombre']}'",
                        key=f"conf_cta_{cta_edit_id}",
                    )
                    if st.button(
                        "🗑️ Borrar Cuenta",
                        type="secondary",
                        disabled=not conf_cta,
                        key=f"btn_borrar_cta_{cta_edit_id}",
                    ):
                        ok, msg = eliminar_cuenta_catalogo(conn, empresa_id, cta_edit_id)
                        if ok:
                            st.success(msg)
                            st.rerun()
                        else:
                            st.error(msg)

    with tab_plantilla:
        st.subheader("Importar / Actualizar Plantilla Maestra desde Excel")
        st.caption("Columnas requeridas: codigo, nombre, tipo, acepta_movimiento (1 o 0)")
        archivo_plant = st.file_uploader("Seleccionar archivo Excel (.xlsx)", type=["xlsx"], key="up_plantilla")
        if archivo_plant and st.button("📥 Cargar Plantilla Maestra"):
            try:
                df_p = pd.read_excel(archivo_plant)
                df_p.columns = [str(c).strip().lower() for c in df_p.columns]
                req_cols = {"codigo", "nombre", "tipo"}
                if not req_cols.issubset(set(df_p.columns)):
                    st.error(f"Faltan columnas requeridas: {req_cols}")
                else:
                    if "acepta_movimiento" not in df_p.columns:
                        df_p["acepta_movimiento"] = 1
                    cur = conn.cursor()
                    cur.execute("DELETE FROM plantilla_catalogo_cuentas")
                    for _, r in df_p.iterrows():
                        cur.execute(
                            """
                            INSERT OR REPLACE INTO plantilla_catalogo_cuentas (codigo, nombre, tipo, acepta_movimiento)
                            VALUES (?, ?, ?, ?)
                            """,
                            (
                                str(r["codigo"]).strip(),
                                str(r["nombre"]).strip(),
                                str(r["tipo"]).strip(),
                                int(r["acepta_movimiento"]) if pd.notna(r["acepta_movimiento"]) else 1,
                            ),
                        )
                    guardar_y_sincronizar(conn)
                    st.success(f"Plantilla actualizada con {len(df_p)} cuentas.")
            except Exception as e:
                st.error(f"Error procesando plantilla: {e}")


# ==========================================
# 2. MÓDULO: SALDOS INICIALES
# ==========================================
elif menu == "💰 Saldos Iniciales":
    if not empresa_id:
        st.info("Seleccione una empresa en el panel izquierdo.")
    else:
        st.subheader("Registro de Saldos Iniciales de Apertura (en Colones ₡)")
        df_cat = obtener_catalogo(conn, empresa_id)
        df_mov = df_cat[df_cat["acepta_movimiento"] == 1].copy()

        if df_mov.empty:
            st.warning("Esta empresa no tiene cuentas de movimiento configuradas.")
        else:
            df_si = pd.read_sql_query(
                """
                SELECT si.id, c.codigo, c.nombre, c.tipo, si.fecha_inicio, si.debe, si.haber
                FROM saldos_iniciales si
                JOIN catalogo_cuentas c ON si.cuenta_id = c.id
                WHERE si.empresa_id = ?
                ORDER BY c.codigo
                """,
                conn,
                params=(empresa_id,),
            )

            with st.form("form_saldo_inicial", clear_on_submit=True):
                c1, c2, c3, c4 = st.columns([4, 2, 2, 2])
                opciones_cta = {
                    f"{r['codigo']} - {r['nombre']} ({r['tipo']})": int(r["id"])
                    for _, r in df_mov.iterrows()
                }
                cta_sel = c1.selectbox("Cuenta Contable", list(opciones_cta.keys()))
                fecha_si = c2.date_input("Fecha Apertura", value=datetime.date(2025, 1, 1))
                debe_si = c3.number_input("Saldo Debe (₡)", min_value=0.0, step=100.0, format="%.2f")
                haber_si = c4.number_input("Saldo Haber (₡)", min_value=0.0, step=100.0, format="%.2f")

                if st.form_submit_button("💾 Registrar / Actualizar Saldo Inicial", type="primary"):
                    if debe_si > 0 and haber_si > 0:
                        st.error("Ingrese el monto únicamente en Debe o únicamente en Haber, no en ambos.")
                    else:
                        cta_id_sel = opciones_cta[cta_sel]
                        conn.execute(
                            "DELETE FROM saldos_iniciales WHERE empresa_id = ? AND cuenta_id = ?",
                            (empresa_id, cta_id_sel),
                        )
                        if debe_si > 0 or haber_si > 0:
                            conn.execute(
                                """
                                INSERT INTO saldos_iniciales (empresa_id, cuenta_id, fecha_inicio, debe, haber)
                                VALUES (?, ?, ?, ?, ?)
                                """,
                                (empresa_id, cta_id_sel, str(fecha_si), float(debe_si), float(haber_si)),
                            )
                        guardar_y_sincronizar(conn)
                        st.success("Saldo inicial actualizado.")
                        st.rerun()

            if not df_si.empty:
                tot_debe = df_si["debe"].sum()
                tot_haber = df_si["haber"].sum()
                dif = round(tot_debe - tot_haber, 2)

                m1, m2, m3 = st.columns(3)
                m1.metric("Total Debe Apertura", f"₡ {tot_debe:,.2f}")
                m2.metric("Total Haber Apertura", f"₡ {tot_haber:,.2f}")
                m3.metric("Diferencia (Debe - Haber)", f"₡ {dif:,.2f}", delta="Cuadrado" if dif == 0 else "Descuadrado")

                st.dataframe(df_si, use_container_width=True, hide_index=True)


# ==========================================
# 3. MÓDULO: ASIENTOS CONTABLES (SUBMENÚS SEPARADOS)
# ==========================================
elif menu == "📝 Asientos Contables":
    if not empresa_id:
        st.info("Seleccione una empresa en el panel izquierdo.")
    else:
        submenu_asientos = st.radio(
            "📂 Submenú de Asientos Contables:",
            [
                "✍️ Digitar Asiento Individual",
                "📥 Contabilización Masiva por Día (Excel)",
                "📖 Consulta del Libro Diario",
            ],
            horizontal=True,
            key="submenu_asientos_contables",
        )
        st.divider()

        # ------------------------------------------
        # SUBMENÚ 1: DIGITAR ASIENTO INDIVIDUAL
        # ------------------------------------------
        if submenu_asientos == "✍️ Digitar Asiento Individual":
            st.subheader("✍️ Digitar Asiento Individual / Manual")

            with st.expander("➕ Crear Cuenta Rápida (sin ir a Catálogo de Cuentas)", expanded=False):
                with st.form("form_cuenta_rapida_asiento", clear_on_submit=True):
                    rc1, rc2, rc3, rc4 = st.columns([2, 4, 2, 2])
                    r_cod = rc1.text_input("Código Cuenta *", placeholder="Ej: 5.1.01.10")
                    r_nom = rc2.text_input("Nombre Cuenta *", placeholder="Ej: Combustibles y Lubricantes")
                    r_tipo = rc3.selectbox("Tipo NIIF *", ["Gasto", "Costo", "Ingreso", "Activo", "Pasivo", "Patrimonio"])
                    r_mov = rc4.selectbox("Acepta Movimiento", ["Sí (Detalle)", "No (Título/Mayor)"])

                    if st.form_submit_button("⚡ Crear y Habilitar en Asiento", type="primary"):
                        ok, msg = crear_cuenta_catalogo(
                            conn,
                            empresa_id,
                            r_cod,
                            r_nom,
                            r_tipo,
                            1 if r_mov.startswith("Sí") else 0,
                        )
                        if ok:
                            st.success(msg)
                            st.rerun()
                        else:
                            st.error(msg)

            df_cat = obtener_catalogo(conn, empresa_id)
            df_mov = df_cat[df_cat["acepta_movimiento"] == 1].copy()

            if df_mov.empty:
                st.warning("Configure primero al menos una cuenta de movimiento (puedes crearla arriba).")
            else:
                cur = conn.cursor()
                max_num = cur.execute(
                    "SELECT COALESCE(MAX(num_asiento), 0) FROM asientos_cabecera WHERE empresa_id = ?",
                    (empresa_id,),
                ).fetchone()[0]

                c1, c2, c3, c4 = st.columns(4)
                num_asiento = c1.number_input("N° Asiento", min_value=1, value=int(max_num) + 1, step=1)
                fecha_asiento = c2.date_input("Fecha Contable", value=datetime.date.today())
                tipo_asiento = c3.selectbox("Tipo de Asiento", ["Diario", "Ingresos", "Egresos", "Ajuste", "Cierre"])
                num_comp = c4.text_input("N° Comprobante / Factura", placeholder="Ej: FE-00125")

                st.markdown("#### 💱 Moneda de Digitación y Tipo de Cambio BCCR")
                m_c1, m_c2, m_c3, m_c4 = st.columns([2, 2, 2, 2])
                moneda_dig = m_c1.selectbox(
                    "Moneda a Digitar",
                    ["Colones (CRC)", "Dólares (USD)"],
                    key="asiento_moneda_dig",
                )
                es_usd = moneda_dig.startswith("Dólares")

                tipo_tc_sel = m_c2.selectbox(
                    "Tipo de Cambio BCCR",
                    ["Compra BCCR (317)", "Venta BCCR (318)", "Manual"],
                    index=1 if tipo_asiento in ["Egresos"] else 0,
                    key="asiento_tipo_tc",
                )

                modo_tc = "venta" if "318" in tipo_tc_sel else ("compra" if "317" in tipo_tc_sel else "manual")
                tc_sugerido, origen_tc = tc_bccr.obtener_tc_bccr(
                    conn,
                    fecha_asiento,
                    tipo_tc=modo_tc,
                    tc_manual_fallback=st.session_state.get("tc_guardado_manual", 510.0),
                )

                col_tc_btn, _ = m_c3.columns([1, 2])
                if col_tc_btn.button("🔄 BCCR", help="Consultar o actualizar tipo de cambio BCCR para la fecha"):
                    ind_code = "318" if modo_tc == "venta" else "317"
                    val_fresh, det_fresh = tc_bccr.consultar_tc_bccr_webservice(fecha_asiento, indicador=ind_code)
                    if val_fresh:
                        tc_bccr.guardar_tc_en_cache(conn, fecha_asiento, ind_code, val_fresh, fuente="BCCR")
                        st.session_state["tc_valor_actual"] = float(val_fresh)
                        st.toast(f"TC BCCR ({ind_code}) actualizado: ₡ {val_fresh:,.4f}", icon="✅")
                    else:
                        st.warning(det_fresh)

                valor_tc_default = float(
                    st.session_state.get(
                        "tc_valor_actual",
                        tc_sugerido if (tc_sugerido and tc_sugerido > 0) else 510.0,
                    )
                )
                if not es_usd and modo_tc != "manual":
                    valor_tc_default = float(tc_sugerido) if (tc_sugerido and tc_sugerido > 0) else 1.0

                tc_aplicado = m_c3.number_input(
                    "Tipo de Cambio (₡ / USD)",
                    min_value=0.0001,
                    value=valor_tc_default if es_usd else (valor_tc_default if valor_tc_default > 1 else 1.0),
                    step=0.05,
                    format="%.4f",
                    key="asiento_tc_valor",
                )
                if modo_tc == "manual" and es_usd:
                    st.session_state["tc_guardado_manual"] = float(tc_aplicado)
                    tc_bccr.guardar_tc_en_cache(
                        conn,
                        fecha_asiento,
                        "318" if "318" in tipo_tc_sel else "317",
                        float(tc_aplicado),
                        fuente="Manual",
                    )

                m_c4.caption(f"Estado TC: {origen_tc}")
                m_c4.info("Los libros y estados se contabilizan en **Colones (₡)**.")

                concepto = st.text_input(
                    "Concepto / Descripción General *",
                    placeholder="Ej: Venta con IVA y descuento o pago de factura en USD convertida a colones",
                )

                c5, c6, c7 = st.columns(3)
                forma_pago = c5.selectbox("Forma de Pago", ["Transferencia / SINPE", "Efectivo", "Cheque", "Tarjeta", "Crédito / N/A"])
                num_cheque = c6.text_input("N° Cheque / Referencia Bancaria")
                usuario_crea = c7.text_input("Elaborado por", value="Lic. Roy F. Esquivel González")

                st.markdown("#### Líneas del Asiento (Partida Doble)")
                opciones_cuentas = [f"{r['codigo']} - {r['nombre']}" for _, r in df_mov.iterrows()]
                mapa_cuentas = {f"{r['codigo']} - {r['nombre']}": int(r["id"]) for _, r in df_mov.iterrows()}

                if "lineas_asiento_df" not in st.session_state:
                    st.session_state["lineas_asiento_df"] = pd.DataFrame(
                        {
                            "Cuenta": [opciones_cuentas[0], opciones_cuentas[0]],
                            "Debe": [0.0, 0.0],
                            "Haber": [0.0, 0.0],
                        }
                    )
                else:
                    df_prev = st.session_state["lineas_asiento_df"].copy()
                    df_prev["Cuenta"] = df_prev["Cuenta"].apply(
                        lambda x: x if x in opciones_cuentas else opciones_cuentas[0]
                    )
                    st.session_state["lineas_asiento_df"] = df_prev

                etiqueta_debe = "Debe (USD $)" if es_usd else "Debe (₡)"
                etiqueta_haber = "Haber (USD $)" if es_usd else "Haber (₡)"

                df_editado = st.data_editor(
                    st.session_state["lineas_asiento_df"],
                    num_rows="dynamic",
                    use_container_width=True,
                    column_config={
                        "Cuenta": st.column_config.SelectboxColumn(
                            "Cuenta Contable", options=opciones_cuentas, required=True, width="large"
                        ),
                        "Debe": st.column_config.NumberColumn(etiqueta_debe, min_value=0.0, format="%.2f", default=0.0),
                        "Haber": st.column_config.NumberColumn(etiqueta_haber, min_value=0.0, format="%.2f", default=0.0),
                    },
                    key="editor_asientos",
                )

                factor_conv = float(tc_aplicado) if es_usd else 1.0
                tot_d_dig = float(df_editado["Debe"].fillna(0).sum())
                tot_h_dig = float(df_editado["Haber"].fillna(0).sum())
                dif_dig = round(tot_d_dig - tot_h_dig, 2)

                tot_d_crc = round(tot_d_dig * factor_conv, 2)
                tot_h_crc = round(tot_h_dig * factor_conv, 2)
                dif_crc = round(tot_d_crc - tot_h_crc, 2)

                if es_usd:
                    k1, k2, k3, k4 = st.columns(4)
                    k1.metric("Total Debe (USD)", f"$ {tot_d_dig:,.2f}")
                    k2.metric("Total Haber (USD)", f"$ {tot_h_dig:,.2f}")
                    k3.metric("Convertido Debe (₡)", f"₡ {tot_d_crc:,.2f}")
                    k4.metric("Convertido Haber (₡)", f"₡ {tot_h_crc:,.2f}")
                else:
                    k1, k2, k3 = st.columns(3)
                    k1.metric("Total Debe (₡)", f"₡ {tot_d_crc:,.2f}")
                    k2.metric("Total Haber (₡)", f"₡ {tot_h_crc:,.2f}")
                    k3.metric("Diferencia (₡)", f"₡ {dif_crc:,.2f}")

                if st.button("💾 Contabilizar Asiento", type="primary"):
                    lineas_validas = df_editado[
                        (df_editado["Debe"].fillna(0) > 0) | (df_editado["Haber"].fillna(0) > 0)
                    ]
                    if not concepto.strip():
                        st.error("Debe indicar el concepto del asiento.")
                    elif len(lineas_validas) < 2:
                        st.error("Un asiento contable requiere al menos 2 líneas con movimiento.")
                    elif es_usd and factor_conv <= 0:
                        st.error("Debe ingresar un tipo de cambio válido mayor a cero para convertir USD a colones.")
                    elif abs(dif_dig) >= 0.01:
                        st.error(
                            f"El asiento está descuadrado por {dif_dig:,.2f} "
                            f"{'USD' if es_usd else '₡'}. Debe = Haber."
                        )
                    else:
                        periodo_str = fecha_asiento.strftime("%Y-%m")
                        ahora_str = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                        moneda_cod = "USD" if es_usd else "CRC"
                        concepto_final = concepto.strip()
                        if es_usd and "(USD " not in concepto_final:
                            concepto_final = (
                                f"{concepto_final} [USD $ {tot_d_dig:,.2f} @ TC ₡ {factor_conv:,.4f}]"
                            )

                        cur.execute(
                            """
                            INSERT INTO asientos_cabecera (
                                empresa_id, num_asiento, fecha, periodo, concepto, tipo_asiento,
                                fecha_registro, fecha_comprobante, forma_pago, num_comprobante,
                                num_cheque, usuario_creacion, moneda_dig, tipo_cambio_bccr, modalidad_tc
                            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                            """,
                            (
                                empresa_id,
                                int(num_asiento),
                                str(fecha_asiento),
                                periodo_str,
                                concepto_final,
                                tipo_asiento,
                                ahora_str,
                                str(fecha_asiento),
                                forma_pago,
                                num_comp.strip(),
                                num_cheque.strip(),
                                usuario_crea.strip(),
                                moneda_cod,
                                float(factor_conv),
                                tipo_tc_sel if es_usd else "N/A",
                            ),
                        )
                        nuevo_asiento_id = cur.lastrowid
                        for _, linea in lineas_validas.iterrows():
                            cid = mapa_cuentas[linea["Cuenta"]]
                            d_dig = float(linea["Debe"] or 0.0)
                            h_dig = float(linea["Haber"] or 0.0)
                            d_crc = round(d_dig * factor_conv, 2)
                            h_crc = round(h_dig * factor_conv, 2)
                            d_usd = round(d_dig, 2) if es_usd else round(d_crc / factor_conv, 2) if factor_conv > 0 else 0.0
                            h_usd = round(h_dig, 2) if es_usd else round(h_crc / factor_conv, 2) if factor_conv > 0 else 0.0

                            cur.execute(
                                """
                                INSERT INTO asientos_detalle (
                                    asiento_id, cuenta_id, debe, haber, conciliado,
                                    moneda_origen, monto_usd_debe, monto_usd_haber, tipo_cambio_aplicado
                                ) VALUES (?, ?, ?, ?, 0, ?, ?, ?, ?)
                                """,
                                (
                                    nuevo_asiento_id,
                                    cid,
                                    d_crc,
                                    h_crc,
                                    moneda_cod,
                                    d_usd,
                                    h_usd,
                                    float(factor_conv),
                                ),
                            )

                        guardar_y_sincronizar(conn)
                        st.session_state.pop("lineas_asiento_df", None)
                        st.session_state.pop("tc_valor_actual", None)
                        st.success(
                            f"Asiento #{num_asiento} contabilizado en Colones (₡ {tot_d_crc:,.2f})"
                            + (f" desde USD $ {tot_d_dig:,.2f} (TC ₡ {factor_conv:,.4f})." if es_usd else ".")
                        )
                        st.rerun()

        # ------------------------------------------
        # SUBMENÚ 2: CONTABILIZACIÓN MASIVA POR DÍA (EXCEL)
        # ------------------------------------------
        elif submenu_asientos == "📥 Contabilización Masiva por Día (Excel)":
            st.subheader("📥 Contabilización Masiva por Día desde Excel")
            st.caption(
                "Sube el Excel del otro sistema: verifica el cliente, agrupa por **fecha (día)**, "
                "toma la columna de base/gravado sin restarle el IVA, calcula el **13% de IVA** "
                "(o usa la columna de IVA si existe), registra descuentos y otros movimientos, "
                "valida partida doble y avisa si las fechas ya fueron bajadas antes para reemplazarlas sin duplicados."
            )
            df_cat_ing = obtener_catalogo(conn, empresa_id)
            df_mov_ing = df_cat_ing[df_cat_ing["acepta_movimiento"] == 1].copy()

            if df_mov_ing.empty:
                st.warning("Configure primero al menos una cuenta de movimiento en el catálogo.")
            else:
                opc_todas_mov = {
                    f"{r['codigo']} - {r['nombre']} ({r['tipo']})": int(r["id"])
                    for _, r in df_mov_ing.iterrows()
                }
                ctas_ing_filtro = df_mov_ing[
                    df_mov_ing["tipo"].str.upper().str.contains("INGRESO")
                    | df_mov_ing["codigo"].astype(str).str.startswith("4")
                ]
                opc_haber_base = (
                    {
                        f"{r['codigo']} - {r['nombre']}": int(r["id"])
                        for _, r in ctas_ing_filtro.iterrows()
                    }
                    if not ctas_ing_filtro.empty
                    else opc_todas_mov
                )

                ic1, ic2, ic3, ic4 = st.columns(4)
                tipo_as_imp = ic1.selectbox(
                    "Tipo de Asiento:",
                    ["Ingresos", "Diario", "Egresos", "Ajuste"],
                    key="imp_dia_tipo_asiento",
                )
                cta_debe_imp_lbl = ic2.selectbox(
                    "Cuenta Principal al Debe (Caja/Banco/CxC):",
                    list(opc_todas_mov.keys()),
                    key="imp_dia_cta_debe",
                )
                cta_haber_imp_lbl = ic3.selectbox(
                    "Cuenta Base / Venta Gravada (Haber):",
                    list(opc_haber_base.keys()),
                    key="imp_dia_cta_haber",
                )
                prefijo_imp = ic4.text_input(
                    "Descripción / Prefijo diario:",
                    value="Movimientos acumulados del día",
                    key="imp_dia_prefijo",
                )

                archivo_imp_dia = st.file_uploader(
                    "Seleccionar archivo de movimientos (.xls, .xlsx o .csv)",
                    type=["xls", "xlsx", "csv"],
                    key="up_movimientos_acumulados_dia",
                )
                if archivo_imp_dia is not None:
                    try:
                        df_crudo_imp = _leer_archivo_ingresos(archivo_imp_dia)

                        coincide_cli, nom_arch_cli, msg_cli = _verificar_cliente_en_archivo(
                            df_crudo_imp, empresa_info
                        )
                        permitir_contabilizar = True
                        if coincide_cli is True:
                            st.success(f"✅ Verificación de cliente correcta: {msg_cli}")
                        elif coincide_cli is False:
                            st.error(
                                f"⛔ ALERTA DE CLIENTE DIFERENTE: {msg_cli} "
                                f"Verifique que no esté subiendo el archivo de otro cliente."
                            )
                            permitir_contabilizar = st.checkbox(
                                "Confirmo bajo mi responsabilidad que este archivo corresponde a la empresa activa",
                                key="forzar_cliente_diferente_imp",
                            )
                        else:
                            st.info(f"ℹ️ {msg_cli}")

                        df_imp_prev = _normalizar_tabla_ingresos(df_crudo_imp)
                        st.dataframe(df_imp_prev.head(8), use_container_width=True, hide_index=True)

                        cols_disp = list(df_imp_prev.columns)
                        cols_opcionales = ["(Ninguna)"] + cols_disp

                        fec_auto = _detectar_columna_fecha_automatica(df_imp_prev)
                        iva_auto = _detectar_columna(cols_disp, ["iva", "impuesto", "imp", "tax"])
                        desc_auto = _detectar_columna(cols_disp, ["descuento", "desc", "rebaja", "discount"])
                        otro_auto = _detectar_columna(cols_disp, ["otro", "cargo", "propina", "retencion", "retención", "ajuste"])
                        base_auto = _detectar_columna_monto_automatica(df_imp_prev, excluir_col=fec_auto)

                        st.markdown("**1. Columnas del Excel y criterio de cálculo**")
                        sc1, sc2, sc3, sc4 = st.columns(4)
                        col_fec_elegida = sc1.selectbox(
                            "Columna de Fecha:",
                            cols_disp,
                            index=cols_disp.index(fec_auto) if fec_auto in cols_disp else 0,
                            key="imp_dia_col_fecha",
                        )
                        idx_mto = cols_disp.index(base_auto) if base_auto in cols_disp else min(1, len(cols_disp) - 1)
                        col_mto_elegida = sc2.selectbox(
                            "Columna Base / Total Gravado (sin IVA):",
                            cols_disp,
                            index=idx_mto,
                            key="imp_dia_col_monto",
                        )
                        modo_calc_elegido = sc3.selectbox(
                            "Criterio de cálculo:",
                            [
                                "Base gravada + IVA 13% calculado (no restar IVA a la base)",
                                "Desglosado: Venta/Base sin IVA + columna IVA",
                                "Solo base sin IVA (0%)",
                            ],
                            key="imp_dia_modo_calc",
                        )
                        tasa_iva_pct = sc4.number_input(
                            "Tasa IVA (%):",
                            min_value=0.0,
                            max_value=100.0,
                            value=13.0,
                            step=0.5,
                            key="imp_dia_tasa_iva",
                        )

                        st.markdown("**2. Columnas opcionales (IVA, Descuentos, Otros movimientos) y sus cuentas**")
                        oc1, oc2, oc3 = st.columns(3)
                        col_iva_elegida = oc1.selectbox(
                            "Columna de IVA / Impuesto (si ya viene en Excel):",
                            cols_opcionales,
                            index=cols_opcionales.index(iva_auto) if iva_auto in cols_opcionales else 0,
                            key="imp_dia_col_iva",
                        )
                        col_desc_elegida = oc2.selectbox(
                            "Columna de Descuento (opcional):",
                            cols_opcionales,
                            index=cols_opcionales.index(desc_auto) if desc_auto in cols_opcionales else 0,
                            key="imp_dia_col_desc",
                        )
                        col_otro_elegida = oc3.selectbox(
                            "Columna de Otro Movimiento (opcional):",
                            cols_opcionales,
                            index=cols_opcionales.index(otro_auto) if otro_auto in cols_opcionales else 0,
                            key="imp_dia_col_otro",
                        )

                        lista_ctas_sel = list(opc_todas_mov.keys())
                        ct1, ct2, ct3 = st.columns(3)
                        cta_iva_lbl = ct1.selectbox(
                            "Cuenta Contable para IVA:",
                            lista_ctas_sel,
                            key="imp_dia_cta_iva",
                        )
                        cta_desc_lbl = ct2.selectbox(
                            "Cuenta Contable para Descuentos:",
                            lista_ctas_sel,
                            key="imp_dia_cta_desc",
                        )
                        cta_otro_lbl = ct3.selectbox(
                            "Cuenta Contable para Otro Movimiento:",
                            lista_ctas_sel,
                            key="imp_dia_cta_otro",
                        )
                        lado_otro_sel = st.radio(
                            "Lado contable de 'Otro Movimiento':",
                            ["Haber", "Debe"],
                            horizontal=True,
                            key="imp_dia_lado_otro",
                        )

                        st.markdown("**3. Otros movimientos o ajustes adicionales por día (opcional)**")
                        if "extras_imp_dia_df" not in st.session_state:
                            st.session_state["extras_imp_dia_df"] = pd.DataFrame(
                                columns=["Descripción", "Cuenta", "Lado", "Monto (₡)"]
                            )

                        df_prev_ext = st.session_state["extras_imp_dia_df"].copy()
                        df_prev_ext["Cuenta"] = df_prev_ext["Cuenta"].apply(
                            lambda x: x if x in lista_ctas_sel else lista_ctas_sel[0]
                        )
                        df_prev_ext["Lado"] = df_prev_ext["Lado"].apply(
                            lambda x: x if x in ["Debe", "Haber"] else "Haber"
                        )
                        df_prev_ext["Monto (₡)"] = pd.to_numeric(
                            df_prev_ext["Monto (₡)"], errors="coerce"
                        ).fillna(0.0)

                        df_ext_edit = st.data_editor(
                            df_prev_ext,
                            num_rows="dynamic",
                            use_container_width=True,
                            hide_index=True,
                            column_config={
                                "Descripción": st.column_config.TextColumn("Descripción del movimiento"),
                                "Cuenta": st.column_config.SelectboxColumn("Cuenta Contable", options=lista_ctas_sel),
                                "Lado": st.column_config.SelectboxColumn("Debe / Haber", options=["Debe", "Haber"]),
                                "Monto (₡)": st.column_config.NumberColumn("Monto por día (₡)", min_value=0.0, format="%.2f"),
                            },
                            key="editor_extras_imp_dia",
                        )

                        lineas_ext_payload = []
                        for _, r_ext in df_ext_edit.iterrows():
                            m_ext_val = float(r_ext.get("Monto (₡)") or 0.0)
                            c_ext_lbl = r_ext.get("Cuenta")
                            if m_ext_val > 0 and c_ext_lbl in opc_todas_mov:
                                lineas_ext_payload.append(
                                    {
                                        "descripcion": str(r_ext.get("Descripción") or "Movimiento adicional").strip(),
                                        "cuenta_id": opc_todas_mov[c_ext_lbl],
                                        "lado": r_ext.get("Lado") or "Haber",
                                        "monto_crc": m_ext_val,
                                    }
                                )

                        fechas_detectadas = (
                            pd.to_datetime(
                                df_imp_prev[col_fec_elegida], format="mixed", dayfirst=True, errors="coerce"
                            )
                            .dt.date.dropna()
                            .unique()
                            .tolist()
                        )
                        df_previos_archivo = _buscar_asientos_diarios_previos(
                            conn, empresa_id, fechas_detectadas, tipo_as_imp
                        )

                        politica_sel = "Reemplazar asientos existentes de esas fechas"
                        confirmar_reemplazo = True

                        if not df_previos_archivo.empty:
                            fechas_ya = sorted(df_previos_archivo["fecha"].astype(str).unique().tolist())
                            st.warning(
                                f"⚠️ **Advertencia — Registros ya bajados anteriormente:** "
                                f"Las transacciones/datos correspondientes a la(s) fecha(s) **{', '.join(fechas_ya)}** "
                                f"({len(df_previos_archivo)} asiento(s) diario(s)) ya fueron bajados y contabilizados en su oportunidad. "
                                f"Si continúa con el reemplazo, **reemplazarán a los asientos anteriores** de esas fechas para aplicar las modificaciones correctamente."
                            )
                            st.dataframe(
                                df_previos_archivo[["num_asiento", "fecha", "tipo_asiento", "concepto", "monto_debe"]].rename(
                                    columns={
                                        "num_asiento": "N° Asiento",
                                        "fecha": "Fecha",
                                        "tipo_asiento": "Tipo",
                                        "concepto": "Concepto Anterior",
                                        "monto_debe": "Monto Anterior (₡)",
                                    }
                                ),
                                use_container_width=True,
                                hide_index=True,
                            )
                            politica_sel = st.radio(
                                "¿Cómo desea proceder con las fechas ya registradas?",
                                [
                                    "Reemplazar asientos existentes de esas fechas",
                                    "Omitir fechas ya registradas (solo importar nuevas)",
                                ],
                                key="politica_reemplazo_imp_dia",
                            )
                            if politica_sel.startswith("Reemplazar"):
                                confirmar_reemplazo = st.checkbox(
                                    "Entiendo que los datos ya fueron bajados antes y confirmo reemplazar los asientos anteriores de esas fechas",
                                    value=True,
                                    key="conf_reemplazo_imp_dia",
                                )

                        if st.button(
                            "⚡ Acumular por Día y Contabilizar Asientos",
                            type="primary",
                            disabled=not (permitir_contabilizar and confirmar_reemplazo),
                            key="btn_imp_dia_multiconcepto",
                        ):
                            ok_i, msg_i = importar_movimientos_diarios_multiconcepto(
                                conn,
                                empresa_id,
                                df_imp_prev,
                                col_fecha_sel=col_fec_elegida,
                                col_principal_sel=col_mto_elegida,
                                modo_calculo=modo_calc_elegido,
                                col_iva_sel=col_iva_elegida,
                                col_desc_sel=col_desc_elegida,
                                col_otro_sel=col_otro_elegida,
                                col_total_sel="(Ninguna)",
                                cta_cobro_debe_id=opc_todas_mov[cta_debe_imp_lbl],
                                cta_ingreso_haber_id=opc_haber_base[cta_haber_imp_lbl],
                                cta_iva_id=opc_todas_mov[cta_iva_lbl],
                                cta_descuento_id=opc_todas_mov[cta_desc_lbl],
                                cta_otro_id=opc_todas_mov[cta_otro_lbl],
                                lado_otro=lado_otro_sel,
                                lineas_adicionales=lineas_ext_payload,
                                tipo_asiento_sel=tipo_as_imp,
                                prefijo_concepto=prefijo_imp,
                                politica_existentes=politica_sel,
                                tasa_iva_calc=float(tasa_iva_pct) / 100.0,
                            )
                            if ok_i:
                                st.success(msg_i)
                                st.rerun()
                            else:
                                st.error(msg_i)
                    except Exception as e:
                        st.error(f"Error al leer el archivo de movimientos: {e}")

        # ------------------------------------------
        # SUBMENÚ 3: CONSULTA DEL LIBRO DIARIO
        # ------------------------------------------
        elif submenu_asientos == "📖 Consulta del Libro Diario":
            st.subheader(f"📖 Consulta del Libro Diario — {empresa_info['razon_social']}")
            f1, f2 = st.columns(2)
            f_desde = f1.date_input("Desde", value=datetime.date(datetime.date.today().year, 1, 1), key="ld_desde")
            f_hasta = f2.date_input("Hasta", value=datetime.date.today(), key="ld_hasta")

            df_asientos = pd.read_sql_query(
                """
                SELECT ac.id, ac.num_asiento AS "Asiento", ac.fecha AS "Fecha", ac.tipo_asiento AS "Tipo",
                       COALESCE(ac.moneda_dig, 'CRC') AS "Moneda Dig.",
                       COALESCE(ac.tipo_cambio_bccr, 1.0) AS "TC BCCR",
                       ac.num_comprobante AS "Comprobante", ac.concepto AS "Concepto",
                       COALESCE(SUM(ad.debe), 0) AS "Total Debe (₡)",
                       COALESCE(SUM(ad.haber), 0) AS "Total Haber (₡)"
                FROM asientos_cabecera ac
                LEFT JOIN asientos_detalle ad ON ac.id = ad.asiento_id
                WHERE ac.empresa_id = ? AND ac.fecha BETWEEN ? AND ?
                GROUP BY ac.id
                ORDER BY ac.fecha DESC, ac.num_asiento DESC
                """,
                conn,
                params=(empresa_id, str(f_desde), str(f_hasta)),
            )

            if df_asientos.empty:
                st.info("No hay asientos en el rango seleccionado.")
            else:
                df_detalle_rango = obtener_detalle_libro_diario_rango(conn, empresa_id, f_desde, f_hasta)
                nombre_cli_archivo = re.sub(
                    r"[^A-Za-z0-9_-]+", "_", str(empresa_info.get("razon_social") or "Cliente")
                ).strip("_")
                base_filename = f"Libro_Diario_{nombre_cli_archivo}_{f_desde}_a_{f_hasta}"

                st.markdown("#### 📤 Descargar Reporte de Asientos por Cliente y Rango de Fechas")
                b1, b2, b3 = st.columns(3)
                with b1:
                    excel_bytes = generar_excel_libro_diario(
                        empresa_info,
                        df_asientos.drop(columns=["id"]),
                        df_detalle_rango,
                        f_desde,
                        f_hasta,
                    )
                    st.download_button(
                        label="📊 Descargar Excel (.xlsx)",
                        data=excel_bytes,
                        file_name=f"{base_filename}.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        use_container_width=True,
                    )
                with b2:
                    pdf_bytes = generar_pdf_libro_diario(
                        empresa_info,
                        df_detalle_rango,
                        f_desde,
                        f_hasta,
                    )
                    st.download_button(
                        label="📕 Descargar PDF (.pdf)",
                        data=pdf_bytes,
                        file_name=f"{base_filename}.pdf",
                        mime="application/pdf",
                        use_container_width=True,
                    )
                with b3:
                    word_bytes = generar_word_libro_diario(
                        empresa_info,
                        df_detalle_rango,
                        f_desde,
                        f_hasta,
                    )
                    st.download_button(
                        label="📘 Descargar Word (.docx)",
                        data=word_bytes,
                        file_name=f"{base_filename}.docx",
                        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                        use_container_width=True,
                    )

                st.divider()
                st.markdown("#### 🗑️ Asientos del Diario (Selección Múltiple para Borrar)")
                st.caption("Marque la casilla **Borrar** en los asientos que desee eliminar de forma masiva.")

                df_tabla_diario = df_asientos.copy()
                df_tabla_diario.insert(0, "Borrar", False)

                df_diario_editado = st.data_editor(
                    df_tabla_diario,
                    use_container_width=True,
                    hide_index=True,
                    disabled=[
                        "id",
                        "Asiento",
                        "Fecha",
                        "Tipo",
                        "Moneda Dig.",
                        "TC BCCR",
                        "Comprobante",
                        "Concepto",
                        "Total Debe (₡)",
                        "Total Haber (₡)",
                    ],
                    column_config={
                        "Borrar": st.column_config.CheckboxColumn("Borrar", default=False),
                        "id": None,
                    },
                    key="editor_borrado_masivo_diario",
                )

                ids_marcados = [
                    int(r["id"])
                    for _, r in df_diario_editado.iterrows()
                    if bool(r.get("Borrar"))
                ]
                if ids_marcados:
                    if st.button(
                        f"🗑️ Borrar {len(ids_marcados)} Asiento(s) Marcado(s)",
                        type="primary",
                        key="btn_borrar_masivo_diario",
                    ):
                        eliminados = _eliminar_asientos_por_ids(conn, ids_marcados)
                        guardar_y_sincronizar(conn)
                        st.warning(f"Se eliminaron {eliminados} asiento(s) del libro diario.")
                        st.rerun()

                st.divider()
                asiento_ver = st.selectbox(
                    "Ver detalle o eliminar asiento individual:",
                    df_asientos["id"].tolist(),
                    format_func=lambda x: (
                        f"Asiento #{df_asientos[df_asientos['id']==x]['Asiento'].values[0]} | "
                        f"{df_asientos[df_asientos['id']==x]['Fecha'].values[0]} - "
                        f"{df_asientos[df_asientos['id']==x]['Concepto'].values[0]}"
                    ),
                )
                if asiento_ver:
                    df_det = pd.read_sql_query(
                        """
                        SELECT c.codigo AS "Código", c.nombre AS "Cuenta",
                               COALESCE(ad.monto_usd_debe, 0) AS "Debe (USD)",
                               COALESCE(ad.monto_usd_haber, 0) AS "Haber (USD)",
                               COALESCE(ad.tipo_cambio_aplicado, 1.0) AS "TC",
                               ad.debe AS "Debe (₡)", ad.haber AS "Haber (₡)"
                        FROM asientos_detalle ad
                        JOIN catalogo_cuentas c ON ad.cuenta_id = c.id
                        WHERE ad.asiento_id = ?
                        """,
                        conn,
                        params=(int(asiento_ver),),
                    )
                    st.table(df_det)
                    if st.button("🗑️ Eliminar este Asiento", type="secondary"):
                        conn.execute("DELETE FROM asientos_detalle WHERE asiento_id = ?", (int(asiento_ver),))
                        conn.execute("DELETE FROM asientos_cabecera WHERE id = ?", (int(asiento_ver),))
                        guardar_y_sincronizar(conn)
                        st.warning("Asiento eliminado.")
                        st.rerun()


# ==========================================
# 4. MÓDULO: IMPORTACIÓN MASIVA DESDE EXCEL
# ==========================================
elif menu == "📥 Importar desde Excel":
    if not empresa_id:
        st.info("Seleccione una empresa en el panel izquierdo.")
    else:
        st.subheader("Importación Masiva de Asientos desde Excel (Convertidos a Colones ₡)")
        st.info(
            "El archivo Excel debe contener las columnas: "
            "`num_asiento`, `fecha`, `concepto`, `codigo_cuenta`, `debe`, `haber` "
            "(opcionales: `moneda` con `'CRC'` o `'USD'`, `tipo_cambio`, `tipo_asiento`, `num_comprobante`, `forma_pago`)."
        )
        archivo_excel = st.file_uploader("Subir archivo Excel (.xlsx)", type=["xlsx"], key="up_asientos")
        if archivo_excel:
            try:
                df_imp_prev_mas = pd.read_excel(archivo_excel)
                df_imp_prev_mas.columns = [str(c).strip().lower() for c in df_imp_prev_mas.columns]
                reemplazar_masivo = False
                confirmar_masivo = True

                if "num_asiento" in df_imp_prev_mas.columns:
                    nums_arch = sorted(
                        {int(x) for x in pd.to_numeric(df_imp_prev_mas["num_asiento"], errors="coerce").dropna().tolist()}
                    )
                    if nums_arch:
                        ph_n = ",".join(["?"] * len(nums_arch))
                        df_nums_ya = pd.read_sql_query(
                            f"""
                            SELECT id, num_asiento, fecha, concepto
                            FROM asientos_cabecera
                            WHERE empresa_id = ? AND num_asiento IN ({ph_n})
                            ORDER BY num_asiento ASC
                            """,
                            conn,
                            params=[int(empresa_id)] + nums_arch,
                        )
                        if not df_nums_ya.empty:
                            st.warning(
                                f"⚠️ **Advertencia — Números de asiento ya existentes:** "
                                f"Los asientos #{', #'.join(df_nums_ya['num_asiento'].astype(str).tolist())} ya existen en esta empresa. "
                                f"Si activa el reemplazo, **reemplazarán a los asientos anteriores** con el mismo número."
                            )
                            st.dataframe(df_nums_ya, use_container_width=True, hide_index=True)
                            reemplazar_masivo = st.checkbox(
                                "Reemplazar los asientos existentes con el mismo número de asiento",
                                value=True,
                                key="chk_reemplazar_masivo",
                            )
                            confirmar_masivo = reemplazar_masivo
            except Exception:
                confirmar_masivo = True
                reemplazar_masivo = False

            if st.button("🚀 Procesar e Importar Asientos", type="primary", disabled=not confirmar_masivo):
                try:
                    df_imp = pd.read_excel(archivo_excel)
                    df_imp.columns = [str(c).strip().lower() for c in df_imp.columns]
                    req = {"num_asiento", "fecha", "concepto", "codigo_cuenta", "debe", "haber"}
                    if not req.issubset(set(df_imp.columns)):
                        st.error(f"Faltan columnas obligatorias en el Excel: {req - set(df_imp.columns)}")
                    else:
                        df_cat = obtener_catalogo(conn, empresa_id)
                        mapa_cod = {str(r["codigo"]).strip(): int(r["id"]) for _, r in df_cat.iterrows()}
                        df_imp["codigo_cuenta"] = df_imp["codigo_cuenta"].astype(str).str.strip()
                        df_imp["debe"] = pd.to_numeric(df_imp["debe"], errors="coerce").fillna(0.0)
                        df_imp["haber"] = pd.to_numeric(df_imp["haber"], errors="coerce").fillna(0.0)

                        faltantes = set(df_imp["codigo_cuenta"]) - set(mapa_cod.keys())
                        if faltantes:
                            st.error(f"Códigos de cuenta inexistentes en el catálogo: {', '.join(sorted(faltantes))}")
                        else:
                            cur = conn.cursor()
                            insertados = 0
                            reemplazados = 0
                            for num_a, grupo in df_imp.groupby("num_asiento"):
                                dif_g = round(grupo["debe"].sum() - grupo["haber"].sum(), 2)
                                if abs(dif_g) >= 0.01:
                                    st.error(f"El asiento #{num_a} está descuadrado por {dif_g:,.2f}. Importación cancelada.")
                                    conn.rollback()
                                    st.stop()

                                existentes_mismo_num = cur.execute(
                                    "SELECT id FROM asientos_cabecera WHERE empresa_id = ? AND num_asiento = ?",
                                    (int(empresa_id), int(num_a)),
                                ).fetchall()
                                if existentes_mismo_num:
                                    if reemplazar_masivo:
                                        ids_prev = [int(r[0]) for r in existentes_mismo_num]
                                        reemplazados += _eliminar_asientos_por_ids(conn, ids_prev)
                                    else:
                                        continue

                                prim = grupo.iloc[0]
                                fecha_dt = pd.to_datetime(prim["fecha"]).date()
                                fecha_str = fecha_dt.strftime("%Y-%m-%d")
                                periodo_str = fecha_str[:7]
                                mon_fila = str(prim.get("moneda", "CRC")).strip().upper()
                                es_fila_usd = mon_fila in {"USD", "DOLARES", "DÓLARES", "$"}

                                if es_fila_usd:
                                    tc_fila = pd.to_numeric(prim.get("tipo_cambio", None), errors="coerce")
                                    if pd.notna(tc_fila) and float(tc_fila) > 0:
                                        tc_usado = float(tc_fila)
                                    else:
                                        tc_bccr_val, _ = tc_bccr.obtener_tc_bccr(conn, fecha_dt, tipo_tc="compra")
                                        tc_usado = float(tc_bccr_val) if tc_bccr_val else 510.0
                                else:
                                    tc_usado = 1.0

                                cur.execute(
                                    """
                                    INSERT INTO asientos_cabecera (
                                        empresa_id, num_asiento, fecha, periodo, concepto, tipo_asiento,
                                        fecha_registro, forma_pago, num_comprobante, usuario_creacion,
                                        moneda_dig, tipo_cambio_bccr, modalidad_tc
                                    ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                                    """,
                                    (
                                        empresa_id,
                                        int(num_a),
                                        fecha_str,
                                        periodo_str,
                                        str(prim["concepto"]).strip(),
                                        str(prim.get("tipo_asiento", "Diario")),
                                        datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                                        str(prim.get("forma_pago", "Transferencia / SINPE")),
                                        str(prim.get("num_comprobante", "")),
                                        "Importación Excel",
                                        "USD" if es_fila_usd else "CRC",
                                        tc_usado,
                                        "BCCR/Excel" if es_fila_usd else "N/A",
                                    ),
                                )
                                aid = cur.lastrowid
                                for _, r in grupo.iterrows():
                                    d_orig = float(r["debe"])
                                    h_orig = float(r["haber"])
                                    d_crc = round(d_orig * tc_usado, 2)
                                    h_crc = round(h_orig * tc_usado, 2)
                                    d_usd = round(d_orig, 2) if es_fila_usd else 0.0
                                    h_usd = round(h_orig, 2) if es_fila_usd else 0.0
                                    cur.execute(
                                        """
                                        INSERT INTO asientos_detalle (
                                            asiento_id, cuenta_id, debe, haber, conciliado,
                                            moneda_origen, monto_usd_debe, monto_usd_haber, tipo_cambio_aplicado
                                        ) VALUES (?, ?, ?, ?, 0, ?, ?, ?, ?)
                                        """,
                                        (
                                            aid,
                                            mapa_cod[r["codigo_cuenta"]],
                                            d_crc,
                                            h_crc,
                                            "USD" if es_fila_usd else "CRC",
                                            d_usd,
                                            h_usd,
                                            tc_usado,
                                        ),
                                    )
                                insertados += 1

                            guardar_y_sincronizar(conn)
                            msg_fin = f"Se importaron {insertados} asiento(s) contable(s) convertidos a Colones (₡)."
                            if reemplazados > 0:
                                msg_fin += f" Se reemplazaron {reemplazados} asiento(s) previo(s)."
                            st.success(msg_fin)
                except Exception as e:
                    conn.rollback()
                    st.error(f"Error durante la importación: {e}")


# ==========================================
# 5. MÓDULO: CONCILIACIÓN BANCARIA
# ==========================================
elif menu == "🏦 Conciliación Bancaria":
    if not empresa_id:
        st.info("Seleccione una empresa en el panel izquierdo.")
    else:
        st.subheader("Conciliación Bancaria Mensual (en Colones ₡)")
        df_cat = obtener_catalogo(conn, empresa_id)
        df_bancos = df_cat[
            (df_cat["acepta_movimiento"] == 1)
            & (
                df_cat["codigo"].str.startswith("1.1.01")
                | df_cat["nombre"].str.upper().str.contains("BANCO|CUENTA CORRIENTE|AHORRO|BNCR|BCR|BAC")
            )
        ]
        if df_bancos.empty:
            df_bancos = df_cat[df_cat["acepta_movimiento"] == 1]

        if df_bancos.empty:
            st.warning("No hay cuentas bancarias disponibles en el catálogo.")
        else:
            c1, c2, c3, c4 = st.columns([4, 2, 2, 2])
            opciones_bco = {f"{r['codigo']} - {r['nombre']}": int(r["id"]) for _, r in df_bancos.iterrows()}
            bco_sel = c1.selectbox("Cuenta Bancaria", list(opciones_bco.keys()))
            cta_bco_id = opciones_bco[bco_sel]
            anio_conc = c2.number_input("Año", min_value=2020, max_value=2035, value=datetime.date.today().year)
            mes_conc = c3.number_input("Mes", min_value=1, max_value=12, value=datetime.date.today().month)
            saldo_estado_bco = c4.number_input("Saldo según Estado de Cuenta Banco (₡)", value=0.0, format="%.2f")

            fecha_ini_mes = datetime.date(int(anio_conc), int(mes_conc), 1)
            if int(mes_conc) == 12:
                fecha_fin_mes = datetime.date(int(anio_conc), 12, 31)
            else:
                fecha_fin_mes = datetime.date(int(anio_conc), int(mes_conc) + 1, 1) - datetime.timedelta(days=1)

            si_row = pd.read_sql_query(
                "SELECT COALESCE(SUM(debe - haber), 0) AS s FROM saldos_iniciales WHERE empresa_id = ? AND cuenta_id = ?",
                conn,
                params=(empresa_id, cta_bco_id),
            ).iloc[0]["s"]

            mov_ant = pd.read_sql_query(
                """
                SELECT COALESCE(SUM(ad.debe - ad.haber), 0) AS s
                FROM asientos_detalle ad
                JOIN asientos_cabecera ac ON ad.asiento_id = ac.id
                WHERE ac.empresa_id = ? AND ad.cuenta_id = ? AND ac.fecha < ?
                """,
                conn,
                params=(empresa_id, cta_bco_id, str(fecha_ini_mes)),
            ).iloc[0]["s"]

            saldo_libros_ini = float(si_row) + float(mov_ant)

            df_movs_mes = pd.read_sql_query(
                """
                SELECT ad.id AS detalle_id, ac.fecha AS Fecha, ac.num_asiento AS Asiento,
                       ac.num_comprobante AS Documento, ac.concepto AS Concepto,
                       COALESCE(ad.debe, 0.0) AS Depósitos, COALESCE(ad.haber, 0.0) AS Retiros,
                       CAST(COALESCE(ad.conciliado, 0) AS INTEGER) AS Conciliado
                FROM asientos_detalle ad
                JOIN asientos_cabecera ac ON ad.asiento_id = ac.id
                WHERE ac.empresa_id = ? AND ad.cuenta_id = ? AND ac.fecha BETWEEN ? AND ?
                ORDER BY ac.fecha, ac.num_asiento
                """,
                conn,
                params=(empresa_id, cta_bco_id, str(fecha_ini_mes), str(fecha_fin_mes)),
            )

            if df_movs_mes.empty:
                df_movs_mes = pd.DataFrame(
                    columns=["detalle_id", "Fecha", "Asiento", "Documento", "Concepto", "Depósitos", "Retiros", "Conciliado"]
                )

            df_movs_mes["Depósitos"] = pd.to_numeric(df_movs_mes["Depósitos"], errors="coerce").fillna(0.0)
            df_movs_mes["Retiros"] = pd.to_numeric(df_movs_mes["Retiros"], errors="coerce").fillna(0.0)
            df_movs_mes["Conciliado"] = df_movs_mes["Conciliado"].astype(bool)

            saldo_libros_fin = saldo_libros_ini + float(
                df_movs_mes["Depósitos"].sum() - df_movs_mes["Retiros"].sum()
            )

            df_conc_edit = st.data_editor(
                df_movs_mes,
                use_container_width=True,
                hide_index=True,
                disabled=["detalle_id", "Fecha", "Asiento", "Documento", "Concepto", "Depósitos", "Retiros"],
                key="editor_conciliacion",
            )

            if df_conc_edit.empty:
                depositos_transito = 0.0
                cheques_transito = 0.0
            else:
                no_conc = df_conc_edit[~df_conc_edit["Conciliado"]]
                depositos_transito = float(pd.to_numeric(no_conc["Depósitos"], errors="coerce").fillna(0.0).sum())
                cheques_transito = float(pd.to_numeric(no_conc["Retiros"], errors="coerce").fillna(0.0).sum())

            saldo_conciliado = saldo_estado_bco + depositos_transito - cheques_transito
            diferencia_conc = round(saldo_conciliado - saldo_libros_fin, 2)

            k1, k2, k3, k4 = st.columns(4)
            k1.metric("Saldo Libros Final", f"₡ {saldo_libros_fin:,.2f}")
            k2.metric("Depósitos en Tránsito (+)", f"₡ {depositos_transito:,.2f}")
            k3.metric("Cheques/Pagos Tránsito (-)", f"₡ {cheques_transito:,.2f}")
            k4.metric("Diferencia Conciliación", f"₡ {diferencia_conc:,.2f}")

            if st.button("💾 Guardar Conciliación Bancaria", type="primary"):
                cur = conn.cursor()
                for _, row in df_conc_edit.iterrows():
                    cur.execute(
                        "UPDATE asientos_detalle SET conciliado = ? WHERE id = ?",
                        (1 if row["Conciliado"] else 0, int(row["detalle_id"])),
                    )
                cur.execute(
                    "DELETE FROM conciliaciones_bancarias WHERE empresa_id = ? AND cuenta_id = ? AND anio = ? AND mes = ?",
                    (empresa_id, cta_bco_id, int(anio_conc), int(mes_conc)),
                )
                cur.execute(
                    """
                    INSERT INTO conciliaciones_bancarias (
                        empresa_id, cuenta_id, anio, mes, fecha_desde, fecha_hasta,
                        saldo_banco, saldo_libros_ini, saldo_libros_fin, saldo_conciliado,
                        diferencia, fecha_actualizacion
                    ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                    """,
                    (
                        empresa_id,
                        cta_bco_id,
                        int(anio_conc),
                        int(mes_conc),
                        str(fecha_ini_mes),
                        str(fecha_fin_mes),
                        float(saldo_estado_bco),
                        float(saldo_libros_ini),
                        float(saldo_libros_fin),
                        float(saldo_conciliado),
                        float(diferencia_conc),
                        datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                    ),
                )
                guardar_y_sincronizar(conn)
                st.success("Conciliación bancaria guardada y sincronizada.")


# ==========================================
# 6. MÓDULO: REPORTES FINANCIEROS NIIF
# ==========================================
elif menu == "📑 Reportes Financieros NIIF":
    if not empresa_id:
        st.info("Seleccione una empresa en el panel izquierdo.")
    else:
        mod_reportes.renderizar_modulo_reportes(conn, empresa_id, empresa_info)


# ==========================================
# 7. MÓDULO: ANÁLISIS FINANCIERO INTEGRAL
# ==========================================
elif menu == "📊 Análisis Financiero Integral":
    if not empresa_id:
        st.info("Seleccione una empresa en el panel izquierdo.")
    else:
        analisis_financiero.renderizar_modulo_analisis_financiero(conn, empresa_id, empresa_info)


# ==========================================
# 8. MÓDULO: LIQUIDACIÓN IVA (D-104)
# ==========================================
elif menu == "🧾 Liquidación IVA (D-104)":
    if not empresa_id:
        st.info("Seleccione una empresa en el panel izquierdo.")
    else:
        reporte_iva.renderizar_modulo_iva(conn, empresa_id, empresa_info)


# ==========================================
# 9. MÓDULO: IMPUESTO SOBRE LA RENTA (D-101)
# ==========================================
elif menu == "🏛️ Impuesto Renta (D-101)":
    if not empresa_id:
        st.info("Seleccione una empresa en el panel izquierdo.")
    else:
        reporte_renta.renderizar_modulo_renta(conn, empresa_id, empresa_info)


# ==========================================
# 10. MÓDULO: RESPALDOS Y NUBE
# ==========================================
elif menu == "🛡️ Respaldos y Nube":
    st.subheader("Respaldo Integral y Sincronización")
    c1, c2 = st.columns(2)

    with c1:
        st.markdown("### 📦 Respaldo Local (.ZIP)")
        st.caption("Genera una copia comprimida de la base de datos SQLite y del código fuente.")
        if st.button("Crear Respaldo Ahora", type="primary"):
            ruta_zip = ejecutar_backup_automatico(DB_PATH)
            if ruta_zip and os.path.exists(ruta_zip):
                with open(ruta_zip, "rb") as f:
                    st.download_button(
                        label="⬇️ Descargar Respaldo (.ZIP)",
                        data=f.read(),
                        file_name=os.path.basename(ruta_zip),
                        mime="application/zip",
                    )
                st.success(f"Respaldo generado: {ruta_zip}")

        st.divider()
        st.markdown("### ♻️ Restaurar desde Respaldo (.ZIP)")
        zip_subido = st.file_uploader("Seleccionar archivo de respaldo (.zip)", type=["zip"])
        if zip_subido and st.button("⚠️ Restaurar Base de Datos"):
            ok, msg = restaurar_desde_backup(zip_subido, DB_PATH)
            if ok:
                st.cache_resource.clear()
                st.success(msg)
                st.rerun()
            else:
                st.error(msg)

    with c2:
        st.markdown("### ☁️ Sincronización con Google Sheets")
        st.caption("Hoja vinculada: `BD_Sistema_Contable`")
        if st.button("⬆️ Forzar Subida Completa a Google Sheets", use_container_width=True):
            st.session_state.pop("ultima_firma_sheets", None)
            subir_bd_a_sheets(conn)
            st.success("Todas las tablas fueron enviadas a Google Sheets.")

        if st.button("⬇️ Forzar Descarga desde Google Sheets", use_container_width=True):
            forzar_refresco_desde_sheets(conn)
            st.success("Base de datos local actualizada desde Google Sheets.")
            st.rerun()

        if os.path.exists(DB_PATH):
            with open(DB_PATH, "rb") as db_file:
                st.download_button(
                    label="💾 Descargar archivo SQLite directo (.db)",
                    data=db_file.read(),
                    file_name=f"sistema_contable_{datetime.date.today()}.db",
                    mime="application/octet-stream",
                    use_container_width=True,
                )
