import json
import re
import sqlite3
from typing import Any

import gspread
import pandas as pd
import streamlit as st
from google.oauth2.service_account import Credentials

TABLAS_ESQUEMA = {
    "empresas": """
        CREATE TABLE IF NOT EXISTS empresas (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            tipo_contribuyente TEXT DEFAULT 'Persona Jurídica',
            cedula TEXT UNIQUE,
            razon_social TEXT NOT NULL,
            nombre_comercial TEXT,
            representante_legal TEXT,
            actividad_economica TEXT,
            fecha_inicio_actividades TEXT,
            activa INTEGER DEFAULT 1
        )
    """,
    "catalogo_cuentas": """
        CREATE TABLE IF NOT EXISTS catalogo_cuentas (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            empresa_id INTEGER NOT NULL,
            codigo TEXT NOT NULL,
            nombre TEXT NOT NULL,
            tipo TEXT NOT NULL,
            acepta_movimiento INTEGER DEFAULT 1
        )
    """,
    "saldos_iniciales": """
        CREATE TABLE IF NOT EXISTS saldos_iniciales (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            empresa_id INTEGER NOT NULL,
            cuenta_id INTEGER NOT NULL,
            fecha_inicio TEXT NOT NULL,
            debe REAL DEFAULT 0.0,
            haber REAL DEFAULT 0.0
        )
    """,
    "asientos_cabecera": """
        CREATE TABLE IF NOT EXISTS asientos_cabecera (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            empresa_id INTEGER NOT NULL,
            num_asiento INTEGER NOT NULL,
            fecha TEXT NOT NULL,
            periodo TEXT NOT NULL,
            concepto TEXT NOT NULL,
            tipo_asiento TEXT DEFAULT 'Diario',
            fecha_registro TEXT,
            fecha_comprobante TEXT,
            clase TEXT,
            forma_pago TEXT,
            num_comprobante TEXT,
            detalle_comprobante TEXT,
            num_cheque TEXT,
            usuario_creacion TEXT
        )
    """,
    "asientos_detalle": """
        CREATE TABLE IF NOT EXISTS asientos_detalle (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            asiento_id INTEGER NOT NULL,
            cuenta_id INTEGER NOT NULL,
            debe REAL DEFAULT 0.0,
            haber REAL DEFAULT 0.0,
            conciliado INTEGER DEFAULT 0
        )
    """,
    "plantilla_catalogo_cuentas": """
        CREATE TABLE IF NOT EXISTS plantilla_catalogo_cuentas (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            codigo TEXT UNIQUE NOT NULL,
            nombre TEXT NOT NULL,
            tipo TEXT NOT NULL,
            acepta_movimiento INTEGER DEFAULT 1
        )
    """,
    "conciliaciones_bancarias": """
        CREATE TABLE IF NOT EXISTS conciliaciones_bancarias (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            empresa_id INTEGER NOT NULL,
            cuenta_id INTEGER NOT NULL,
            anio INTEGER NOT NULL,
            mes INTEGER NOT NULL,
            fecha_desde TEXT NOT NULL,
            fecha_hasta TEXT NOT NULL,
            saldo_banco REAL DEFAULT 0,
            saldo_libros_ini REAL DEFAULT 0,
            saldo_libros_fin REAL DEFAULT 0,
            saldo_conciliado REAL DEFAULT 0,
            diferencia REAL DEFAULT 0,
            detalle_libros_json TEXT,
            partidas_banco_json TEXT,
            observaciones TEXT,
            fecha_actualizacion TEXT
        )
    """,
    "declaraciones_iva": """
        CREATE TABLE IF NOT EXISTS declaraciones_iva (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            empresa_id INTEGER NOT NULL,
            anio INTEGER NOT NULL,
            mes INTEGER NOT NULL,
            fecha_desde TEXT NOT NULL,
            fecha_hasta TEXT NOT NULL,
            ventas_netas_gravadas REAL DEFAULT 0,
            ventas_exentas REAL DEFAULT 0,
            iva_debito REAL DEFAULT 0,
            compras_netas_gravadas REAL DEFAULT 0,
            compras_exentas REAL DEFAULT 0,
            iva_credito REAL DEFAULT 0,
            saldo_favor_anterior REAL DEFAULT 0,
            retenciones_iva REAL DEFAULT 0,
            impuesto_por_pagar REAL DEFAULT 0,
            saldo_favor_siguiente REAL DEFAULT 0,
            detalle_tarifas_json TEXT,
            observaciones TEXT,
            fecha_actualizacion TEXT
        )
    """,
    "declaraciones_renta": """
        CREATE TABLE IF NOT EXISTS declaraciones_renta (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            empresa_id INTEGER NOT NULL,
            anio_fiscal INTEGER NOT NULL,
            fecha_desde TEXT NOT NULL,
            fecha_hasta TEXT NOT NULL,
            regimen TEXT NOT NULL,
            ingresos_brutos REAL DEFAULT 0,
            costos_gastos_contables REAL DEFAULT 0,
            utilidad_contable REAL DEFAULT 0,
            gastos_no_deducibles REAL DEFAULT 0,
            ingresos_no_gravables REAL DEFAULT 0,
            renta_neta_imponible REAL DEFAULT 0,
            impuesto_determinado REAL DEFAULT 0,
            pagos_parciales REAL DEFAULT 0,
            retenciones_2pct REAL DEFAULT 0,
            creditos_fiscales REAL DEFAULT 0,
            impuesto_por_pagar REAL DEFAULT 0,
            saldo_favor REAL DEFAULT 0,
            detalle_ajustes_json TEXT,
            observaciones TEXT,
            fecha_actualizacion TEXT
        )
    """,
}

COLS_ENTERAS = {
    "id",
    "empresa_id",
    "cuenta_id",
    "asiento_id",
    "num_asiento",
    "acepta_movimiento",
    "activa",
    "conciliado",
    "anio",
    "mes",
    "anio_fiscal",
}

COLS_NUMERICAS = COLS_ENTERAS | {
    "debe",
    "haber",
    "saldo_banco",
    "saldo_libros_ini",
    "saldo_libros_fin",
    "saldo_conciliado",
    "diferencia",
    "ventas_netas_gravadas",
    "ventas_exentas",
    "iva_debito",
    "compras_netas_gravadas",
    "compras_exentas",
    "iva_credito",
    "saldo_favor_anterior",
    "retenciones_iva",
    "impuesto_por_pagar",
    "saldo_favor_siguiente",
    "ingresos_brutos",
    "costos_gastos_contables",
    "utilidad_contable",
    "gastos_no_deducibles",
    "ingresos_no_gravables",
    "renta_neta_imponible",
    "impuesto_determinado",
    "pagos_parciales",
    "retenciones_2pct",
    "creditos_fiscales",
    "saldo_favor",
}


def _buscar_credenciales(obj: Any) -> dict | None:
    if isinstance(obj, dict):
        if "private_key" in obj and "client_email" in obj:
            creds = dict(obj)
            pk = creds.get("private_key", "")
            if isinstance(pk, str) and "\\n" in pk:
                creds["private_key"] = pk.replace("\\n", "\n")
            return creds
        for v in obj.values():
            res = _buscar_credenciales(v)
            if res:
                return res
    return None


def _extraer_spreadsheet_ref(secrets_dict: dict) -> tuple[str | None, str]:
    for ruta in (
        ("connections", "gsheets", "spreadsheet"),
        ("gsheets", "spreadsheet"),
        ("gsheets_spreadsheet",),
        ("gsheets_url",),
    ):
        cur = secrets_dict
        ok = True
        for k in ruta:
            if isinstance(cur, dict) and k in cur:
                cur = cur[k]
            else:
                ok = False
                break
        if ok and isinstance(cur, str) and cur.strip():
            valor = cur.strip()
            match = re.search(r"/spreadsheets/d/([a-zA-Z0-9-_]+)", valor)
            if match:
                return match.group(1), "key"
            return valor, "url" if valor.startswith("http") else "key"
    return "BD_Sistema_Contable", "title"


@st.cache_resource(show_spinner=False)
def _obtener_cliente_gspread():
    try:
        secrets_dict = st.secrets.to_dict()
    except Exception:
        return None

    info_creds = _buscar_credenciales(secrets_dict)
    if not info_creds:
        return None

    creds = Credentials.from_service_account_info(
        info_creds,
        scopes=[
            "https://www.googleapis.com/auth/spreadsheets",
            "https://www.googleapis.com/auth/drive",
        ],
    )
    return gspread.authorize(creds)


def _conectar_sheets():
    client = _obtener_cliente_gspread()
    if client is None:
        return None

    try:
        secrets_dict = st.secrets.to_dict()
    except Exception:
        secrets_dict = {}

    ref, modo = _extraer_spreadsheet_ref(secrets_dict)
    if modo == "key":
        try:
            return client.open_by_key(ref)
        except Exception:
            return client.open("BD_Sistema_Contable")
    if modo == "url":
        return client.open_by_url(ref)
    return client.open(ref or "BD_Sistema_Contable")


def _asegurar_pestanas(sh, nombres_tablas: list[str]) -> set[str]:
    existentes = {ws.title for ws in sh.worksheets()}
    faltantes = [t for t in nombres_tablas if t not in existentes]
    for nombre in faltantes:
        try:
            sh.add_worksheet(title=nombre, rows=1000, cols=30)
            existentes.add(nombre)
        except Exception:
            pass
    return existentes


@st.cache_data(ttl=600, show_spinner=False)
def _leer_todas_las_hojas_cache() -> dict[str, pd.DataFrame] | None:
    sh = _conectar_sheets()
    if sh is None:
        return None

    tablas = list(TABLAS_ESQUEMA.keys())
    existentes = _asegurar_pestanas(sh, tablas)
    tablas_validas = [t for t in tablas if t in existentes]
    if not tablas_validas:
        return {}

    rangos = [f"'{t}'!A:AZ" for t in tablas_validas]
    resp = sh.values_batch_get(rangos)

    resultado: dict[str, pd.DataFrame] = {}
    for tabla, vr in zip(tablas_validas, resp.get("valueRanges", [])):
        filas = vr.get("values", [])
        if len(filas) > 1:
            headers = [str(h).strip() for h in filas[0] if str(h).strip()]
            n_cols = len(headers)
            if n_cols == 0:
                continue
            filas_norm = [
                (f + [""] * (n_cols - len(f)))[:n_cols]
                for f in filas[1:]
                if any(str(x).strip() != "" for x in f)
            ]
            if filas_norm:
                resultado[tabla] = pd.DataFrame(filas_norm, columns=headers)
    return resultado


def _asegurar_columnas_tabla(conn: sqlite3.Connection, tabla: str):
    cur = conn.cursor()
    info = cur.execute(f"PRAGMA table_info({tabla})").fetchall()
    if not info:
        cur.execute(TABLAS_ESQUEMA[tabla])
        return

    tiene_pk = any(col[5] == 1 for col in info)
    if not tiene_pk:
        cur.execute(f"ALTER TABLE {tabla} RENAME TO _tmp_{tabla}")
        cur.execute(TABLAS_ESQUEMA[tabla])
        cols_nuevas = [c[1] for c in cur.execute(f"PRAGMA table_info({tabla})").fetchall()]
        cols_viejas = [c[1] for c in info if c[1] in cols_nuevas]
        cols_str = ", ".join(cols_viejas)
        cur.execute(
            f"INSERT OR IGNORE INTO {tabla} ({cols_str}) SELECT {cols_str} FROM _tmp_{tabla}"
        )
        cur.execute(f"DROP TABLE _tmp_{tabla}")
    else:
        cols_existentes = {c[1] for c in info}
        if tabla == "asientos_detalle" and "conciliado" not in cols_existentes:
            cur.execute("ALTER TABLE asientos_detalle ADD COLUMN conciliado INTEGER DEFAULT 0")
        if tabla == "empresas" and "fecha_inicio_actividades" not in cols_existentes:
            cur.execute("ALTER TABLE empresas ADD COLUMN fecha_inicio_actividades TEXT")
        if tabla == "asientos_cabecera" and "usuario_creacion" not in cols_existentes:
            cur.execute("ALTER TABLE asientos_cabecera ADD COLUMN usuario_creacion TEXT")


def _normalizar_valor_celda(val: Any) -> Any:
    if val is None:
        return ""
    if isinstance(val, (dict, list)):
        return json.dumps(val, ensure_ascii=False)
    if pd.isna(val):
        return ""
    return val


def inicializar_y_descargar_bd(conn: sqlite3.Connection, forzar: bool = False):
    cur = conn.cursor()
    for tabla, ddl in TABLAS_ESQUEMA.items():
        cur.execute(ddl)
        _asegurar_columnas_tabla(conn, tabla)
    conn.commit()

    if not forzar and st.session_state.get("sheets_descargado", False):
        return

    try:
        datos_hojas = _leer_todas_las_hojas_cache()
        if datos_hojas is None:
            return

        # Orden respetando dependencias lógicas
        orden_tablas = [
            "empresas",
            "plantilla_catalogo_cuentas",
            "catalogo_cuentas",
            "saldos_iniciales",
            "asientos_cabecera",
            "asientos_detalle",
            "conciliaciones_bancarias",
            "declaraciones_iva",
            "declaraciones_renta",
        ]

        for tabla in orden_tablas:
            df = datos_hojas.get(tabla)
            if df is None or df.empty:
                continue
            try:
                cols_db = [
                    c[1]
                    for c in cur.execute(f"PRAGMA table_info({tabla})").fetchall()
                ]
                cols_validas = [c for c in df.columns if c in cols_db]
                if not cols_validas:
                    continue

                df_copia = df[cols_validas].copy()
                for col in cols_validas:
                    if col in COLS_ENTERAS:
                        df_copia[col] = (
                            pd.to_numeric(df_copia[col], errors="coerce")
                            .fillna(0)
                            .astype(int)
                        )
                    elif col in COLS_NUMERICAS:
                        df_copia[col] = pd.to_numeric(
                            df_copia[col], errors="coerce"
                        ).fillna(0.0)
                    else:
                        df_copia[col] = (
                            df_copia[col]
                            .fillna("")
                            .astype(str)
                            .replace({"None": "", "nan": "", "NaN": ""})
                        )

                cur.execute(f"DELETE FROM {tabla}")
                placeholders = ", ".join(["?"] * len(cols_validas))
                cols_sql = ", ".join(cols_validas)
                filas_sql = [tuple(row) for row in df_copia.itertuples(index=False, name=None)]
                if filas_sql:
                    cur.executemany(
                        f"INSERT OR REPLACE INTO {tabla} ({cols_sql}) VALUES ({placeholders})",
                        filas_sql,
                    )
            except Exception as e:
                st.warning(f"Aviso descargando '{tabla}': {e}")

        conn.commit()
        st.session_state["sheets_descargado"] = True
    except Exception as e:
        st.warning(f"Modo local activo (sin sincronizar con Sheets): {e}")


def subir_bd_a_sheets(conn: sqlite3.Connection, forzar: bool = True) -> tuple[bool, str]:
    try:
        sh = _conectar_sheets()
        if sh is None:
            return False, "No se pudo autenticar con Google Sheets (revise st.secrets)."

        tablas = list(TABLAS_ESQUEMA.keys())
        existentes = _asegurar_pestanas(sh, tablas)
        tablas_validas = [t for t in tablas if t in existentes]

        firma_actual = []
        datos_batch = []
        rangos_limpiar = []
        resumen_filas = []

        for tabla in tablas_validas:
            df = pd.read_sql_query(f"SELECT * FROM {tabla}", conn)
            headers = list(df.columns)
            filas_limpias = [
                [_normalizar_valor_celda(v) for v in row]
                for row in df.itertuples(index=False, name=None)
            ]
            valores = [headers] + filas_limpias if headers else []
            resumen_filas.append(f"{tabla}: {len(filas_limpias)}")
            firma_actual.append((tabla, len(filas_limpias), str(filas_limpias[-1]) if filas_limpias else ""))

            rangos_limpiar.append(f"'{tabla}'!A:AZ")
            if valores:
                datos_batch.append({"range": f"'{tabla}'!A1", "values": valores})

        firma_str = str(hash(tuple(firma_actual)))
        if not forzar and st.session_state.get("ultima_firma_sheets") == firma_str:
            return True, "Sin cambios detectados."

        if rangos_limpiar:
            sh.values_batch_clear({"ranges": rangos_limpiar})
        if datos_batch:
            sh.values_batch_update(
                {"valueInputOption": "USER_ENTERED", "data": datos_batch}
            )

        st.session_state["ultima_firma_sheets"] = firma_str
        _leer_todas_las_hojas_cache.clear()
        return True, "Sincronizado -> " + ", ".join(resumen_filas)
    except Exception as e:
        return False, f"Error subiendo a Sheets: {e}"


def forzar_refresco_desde_sheets(conn: sqlite3.Connection):
    _leer_todas_las_hojas_cache.clear()
    st.session_state["sheets_descargado"] = False
    st.session_state.pop("ultima_firma_sheets", None)
    inicializar_y_descargar_bd(conn, forzar=True)
