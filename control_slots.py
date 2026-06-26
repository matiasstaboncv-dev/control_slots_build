import customtkinter as ctk
import sqlite3
import pandas as pd
import os
import shutil
import subprocess
import sys
import tkinter as tk
import re
import hashlib
import threading
from datetime import datetime
from docx2pdf import convert
from tkinter import messagebox, simpledialog, Toplevel, filedialog
from CTkTable import *
from tkcalendar import Calendar

from docxtpl import DocxTemplate
from envio_informes import PanelEnvioInformes

# DPI awareness — tiene que ir ANTES de que tkinter cree cualquier ventana
try:
    import ctypes
    ctypes.windll.shcore.SetProcessDpiAwareness(2)  # PerMonitorV2
except Exception:
    try:
        ctypes.windll.user32.SetProcessDPIAware()
    except Exception:
        pass

# Precargar matplotlib para que PyInstaller lo incluya en el .exe
try:
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as _plt
    from matplotlib.figure import Figure as _Figure
    from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg as _FigCanvas
    del _plt, _Figure, _FigCanvas
except ImportError:
    pass

# =========================================================================
# FUNCIÓN DE RUTAS — compatible con .py normal Y con .exe de PyInstaller
# =========================================================================
# Cuando PyInstaller compila el .exe, extrae los archivos a una carpeta
# temporal (_MEIPASS) que se borra al cerrar. Para que el programa encuentre
# los archivos reales (DB, Excel, plantillas Word, imágenes) en la misma
# carpeta que el .exe, usamos sys.executable en vez de __file__.
#
# USO en todo el código:
#   ruta_app()               → carpeta donde está el .exe o el .py
#   ruta_app("archivo.xlsx") → ruta completa a un archivo en esa carpeta
# =========================================================================

def ruta_app(nombre_archivo=""):
    """
    Devuelve la ruta base de la aplicación, compatible con .py y .exe.

    - Corriendo como .py:  carpeta donde está control_slots.py
    - Corriendo como .exe: carpeta donde está control_slots.exe (NO la temp)
    """
    if getattr(sys, 'frozen', False):
        # Compilado con PyInstaller — usar la carpeta del .exe real
        base = os.path.dirname(sys.executable)
    else:
        # Script Python normal
        base = os.path.dirname(os.path.abspath(__file__))
    if nombre_archivo:
        return os.path.join(base, nombre_archivo)
    return base


ctk.set_appearance_mode("dark")
ctk.set_default_color_theme("blue")

# --- CONFIGURACIÓN DE TAREAS ---
SUBTIPOS = {
    "Correctivo": ["Billetero", "Monitor", "Botonería", "Placa CPU", "Fuente", "Cerradura", "Otros"],
    "Preventivo": ["Limpieza General", "Ajuste de Ópticos", "Soplado de Fuentes", "Revisión de Cableado"],
    "Reparación": ["Cambio de Pantalla", "Soldadura", "Cambio de Periférico", "Cambio de Componente"],
    "Limpieza": ["Exterior", "Interna", "Billetero solamente"]
}

# --- PARTES DE MÁQUINA PARA EL ORÁCULO ---
def _get_partes_db():
    """Carga la lista de partes desde la DB. Fallback a lista hardcodeada si falla."""
    try:
        conn = get_db_connection(); c = conn.cursor()
        c.execute("SELECT nombre, subtipos FROM oraculo_partes ORDER BY id")
        rows = c.fetchall(); conn.close()
        return [(r[0], r[1]) for r in rows]  # [(nombre, subtipos_csv), ...]
    except Exception:
        return [(p, "") for p in [
            "Monitor", "Botonera", "Impresora", "Aceptador de billetes",
            "Panel touch", "CPU", "Fuente", "Placa controladora",
            "Software", "Rodillo", "Plato físico", "Comunicación", "Otro"
        ]]

# Ruta absoluta a la DB — usa ruta_app() para funcionar tanto en .py como en .exe
DB_PATH = ruta_app("control_slots.db")

# ── CONFIGURACIÓN POSTGRESQL — 3 CASINOS ──────────────────────────
_PG_BASE = {
    "host":             "192.168.120.188",
    "port":             5432,
    "user":             "slots_user",
    "password":         "slots2026",
    "client_encoding":  "UTF8",
    "options":          "-c client_encoding=UTF8",
}
PG_CONFIGS = {
    "MDQ":  {**_PG_BASE, "dbname": "control_slots_db"},
    "PNM":  {**_PG_BASE, "dbname": "control_slots_pinamar"},
    "MTH":  {**_PG_BASE, "dbname": "control_slots_monte"},
}
PG_CONFIG = PG_CONFIGS["MDQ"]  # Por defecto MDQ

# Casino activo global — se cambia cuando el usuario selecciona casino
_casino_codigo_activo = "MDQ"

_USAR_POSTGRES = True  # Cambiar a False para volver a SQLite

def set_casino_activo(codigo):
    """Cambia el casino activo globalmente y limpia conexión anterior del pool."""
    global _casino_codigo_activo, PG_CONFIG
    if codigo in PG_CONFIGS:
        _casino_codigo_activo = codigo
        PG_CONFIG = PG_CONFIGS[codigo]

def get_db_connection():
    """
    Retorna conexión del pool PostgreSQL (reutiliza conexiones existentes).
    Fallback a SQLite si PostgreSQL no está disponible.
    """
    if _USAR_POSTGRES:
        try:
            return _get_pooled_connection(_casino_codigo_activo)
        except Exception as e:
            import tkinter.messagebox as _mb
            _mb.showwarning("Sin conexión al servidor",
                f"No se pudo conectar a PostgreSQL:\n{type(e).__name__}: {e}\n\n"
                f"Usando base de datos local (modo sin conexión).")
    # Fallback SQLite
    conn = sqlite3.connect(DB_PATH, timeout=30, check_same_thread=False)
    conn.execute("PRAGMA journal_mode=WAL")
    conn.execute("PRAGMA synchronous=NORMAL")
    conn.execute("PRAGMA temp_store=MEMORY")
    conn.execute("PRAGMA cache_size=-10000")
    conn.execute("PRAGMA foreign_keys=ON")
    return conn


def casino_filter(casino_id=0, tabla="", alias=""):
    """
    Con 3 BDs separadas por casino, no necesitamos filtrar por casino_id.
    La BD activa (get_db_connection) ya es el filtro.
    Esta función se mantiene por compatibilidad pero no filtra nada.
    """
    return "", []


# ── SISTEMA DE CACHÉ CON TTL ───────────────────────────────────────────────
import time as _time

_cache = {}  # {clave: {"data": ..., "ts": timestamp, "ttl": segundos}}

def cache_get(clave):
    """Retorna datos del caché si no expiraron, sino None."""
    entry = _cache.get(clave)
    if entry and (_time.time() - entry["ts"]) < entry["ttl"]:
        return entry["data"]
    return None

def cache_set(clave, data, ttl=20):
    """Guarda datos en caché con TTL en segundos."""
    _cache[clave] = {"data": data, "ts": _time.time(), "ttl": ttl}

def cache_invalidar(prefijo=""):
    """Invalida entradas del caché que empiecen con prefijo."""
    claves = [k for k in _cache if k.startswith(prefijo)]
    for k in claves:
        _cache.pop(k, None)


class _PGCursor:
    """Cursor wrapper que convierte ? → %s y AUTOINCREMENT → SERIAL."""
    def __init__(self, cur):
        self._cur = cur
        self.lastrowid = None
        self.description = None

    def _fix_sql(self, sql):
        import re
        # Escapar % dentro de strings LIKE antes de convertir ? → %s
        # Ej: LIKE '%texto%' → LIKE '%%texto%%'
        def _escape_like(m):
            return "LIKE '" + m.group(1).replace('%', '%%') + "'"
        sql = re.sub(r"LIKE\s+'([^']*)'", _escape_like, sql, flags=re.IGNORECASE)
        # ? → %s
        sql = sql.replace("?", "%s")
        # SQLite quirks → PostgreSQL
        sql = sql.replace("INTEGER PRIMARY KEY AUTOINCREMENT", "SERIAL PRIMARY KEY")
        sql = sql.replace("PRAGMA ", "-- PRAGMA ")
        return sql

    def execute(self, sql, params=()):
        sql = self._fix_sql(sql)
        # Convertir tipos para PostgreSQL
        if params:
            params = tuple(self._fix_param(p) for p in params)
        self._cur.execute(sql, params)
        self.description = self._cur.description
        try:
            if sql.strip().upper().startswith("INSERT"):
                self._cur.execute("SELECT lastval()")
                row = self._cur.fetchone()
                self.lastrowid = row[0] if row else None
        except Exception:
            self.lastrowid = None

    def _fix_param(self, p):
        """Preserva tipos nativos para PostgreSQL. NO convierte strings a int."""
        if p is None: return None
        if isinstance(p, bool): return p
        if isinstance(p, int): return p
        if isinstance(p, float): return p
        # Strings se mantienen como strings — PostgreSQL hace cast implícito cuando necesita
        return p

    def executemany(self, sql, params_list):
        sql = self._fix_sql(sql)
        params_list = [tuple(self._fix_param(p) for p in row) for row in params_list]
        self._cur.executemany(sql, params_list)

    def fetchone(self):
        return self._cur.fetchone()

    def fetchall(self):
        return self._cur.fetchall()

    def __iter__(self):
        return iter(self._cur)

    def close(self):
        self._cur.close()


class _PGWrapper:
    """Connection wrapper para PostgreSQL compatible con la API SQLite usada en el código."""
    def __init__(self, conn):
        self._conn = conn

    def cursor(self):
        return _PGCursor(self._conn.cursor())

    def execute(self, sql, params=()):
        cur = self.cursor()
        cur.execute(sql, params)
        return cur

    def commit(self):
        self._conn.commit()

    def rollback(self):
        self._conn.rollback()

    def close(self):
        # Con pool, no cerramos la conexión real — solo hacemos commit si hay cambios
        try:
            self._conn.commit()
        except:
            pass

    def __enter__(self):
        return self

    def __exit__(self, *args):
        try:
            self._conn.commit()
        except:
            pass


# ── CONNECTION POOL ────────────────────────────────────────────────────────
# Una conexión persistente por casino — se reutiliza en vez de abrir/cerrar
_pg_pool = {}  # {"MDQ": conn, "PNM": conn, "MTH": conn}

def _get_pooled_connection(codigo):
    """Retorna conexión del pool, reconectando si está caída."""
    global _pg_pool
    import psycopg2
    conn = _pg_pool.get(codigo)
    if conn is not None:
        try:
            # Verificar si la conexión sigue viva
            conn._conn.cursor().execute("SELECT 1")
            return conn
        except:
            _pg_pool.pop(codigo, None)
    # Crear nueva conexión
    config = PG_CONFIGS.get(codigo, PG_CONFIGS["MDQ"])
    raw = psycopg2.connect(**config, connect_timeout=5)
    raw.autocommit = False
    conn = _PGWrapper(raw)
    _pg_pool[codigo] = conn
    return conn


# =========================================================================
# CONFIGURACIÓN DE BACKUP
# =========================================================================
# Para cambiar la ruta de los backups, modificá esta sola línea.
# Ejemplos válidos:
#   BACKUP_DIR = "backups"                        # subcarpeta al lado del .exe (default actual)
#   BACKUP_DIR = "D:\\backups_app"                # disco local de la PC
#   BACKUP_DIR = "\\\\servidor\\backups_app"      # otra carpeta de red
BACKUP_DIR = "backups"

# Cantidad de backups a conservar (los más viejos se borran solos)
BACKUP_RETENCION = 7   # guarda los últimos 7 días, borra el más viejo


def _registrar_log_backup(mensaje):
    """
    Escribe un mensaje al archivo backup.log al lado del .exe.
    Como la app es GUI, los print() se pierden — el log es la única forma
    de enterarnos si un backup fallo.
    """
    try:
        log_path = os.path.join(BACKUP_DIR, "backup.log")
        os.makedirs(BACKUP_DIR, exist_ok=True)
        fecha = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        with open(log_path, "a", encoding="utf-8") as f:
            f.write(f"[{fecha}] {mensaje}\n")
    except Exception:
        # Si ni siquiera podemos loguear, no hay nada más que hacer.
        # Mejor que rompa silenciosamente y que la app siga corriendo.
        pass


# =========================================================================
# LOG DE ERRORES GENÉRICO
# =========================================================================
# Reemplaza los 'except: pass' silenciosos. Cuando algo falla en producción,
# en vez de "no pasa nada", queda registrado en 'errores.log' al lado del .exe.
# Si la app se comporta raro, mirá ese archivo.
#
# Uso:
#   try:
#       ... código que puede fallar ...
#   except Exception as e:
#       log_error("nombre_funcion", e)
# =========================================================================

ERROR_LOG_FILE = "errores.log"
ERROR_LOG_MAX_SIZE = 2 * 1024 * 1024  # 2 MB — si crece más, rota

def log_error(contexto, excepcion):
    """
    Registra un error en errores.log con fecha, función y mensaje.
    Nunca rompe la app: si falla el logueo, ignora silenciosamente.
    """
    try:
        # Rotación simple: si el log supera el tamaño máx, lo renombra como .old
        # (siempre mantenemos solo .log y .log.old, sin acumular más).
        if os.path.exists(ERROR_LOG_FILE) and os.path.getsize(ERROR_LOG_FILE) > ERROR_LOG_MAX_SIZE:
            try:
                old = ERROR_LOG_FILE + ".old"
                if os.path.exists(old):
                    os.remove(old)
                os.rename(ERROR_LOG_FILE, old)
            except Exception:
                pass  # si la rotación falla, seguimos escribiendo en el mismo

        fecha = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        tipo = type(excepcion).__name__
        mensaje = str(excepcion)
        with open(ERROR_LOG_FILE, "a", encoding="utf-8") as f:
            f.write(f"[{fecha}] [{contexto}] {tipo}: {mensaje}\n")
    except Exception:
        # Logueo no es crítico — si falla, la app sigue
        pass


def backup_automatico():
    """
    Backup automático. En PostgreSQL no aplica (PostgreSQL tiene su propio WAL).
    En SQLite hace backup diario.
    """
    if _USAR_POSTGRES:
        return  # PostgreSQL maneja su propia durabilidad
    try:
        # =========================
        # CARPETA DE BACKUPS
        # =========================
        os.makedirs(BACKUP_DIR, exist_ok=True)

        # =========================
        # NOMBRE Y CHEQUEO DIARIO
        # =========================
        fecha_hoy = datetime.now().strftime("%Y-%m-%d")
        backup_file = os.path.join(
            BACKUP_DIR,
            f"control_slots_{fecha_hoy}.db"
        )

        # Si ya hay backup del día, solo limpiamos viejos y salimos.
        if os.path.exists(backup_file):
            _limpiar_backups_viejos()
            return

        # =========================
        # BACKUP CONSISTENTE
        # (API .backup() de SQLite)
        # =========================
        origen = sqlite3.connect(DB_PATH, timeout=30)
        destino = sqlite3.connect(backup_file)
        try:
            with destino:
                origen.backup(destino)
        finally:
            origen.close()
            destino.close()

        # Verificación rápida: ¿el backup se puede abrir?
        try:
            test = sqlite3.connect(backup_file)
            test.execute("SELECT COUNT(*) FROM informes")
            test.close()
        except Exception as e:
            _registrar_log_backup(
                f"⚠️ BACKUP CREADO PERO NO ABRE — {backup_file} — {e}"
            )
            return

        _registrar_log_backup(f"✅ OK — {backup_file}")

        # =========================
        # LIMPIAR VIEJOS
        # =========================
        _limpiar_backups_viejos()

    except Exception as e:
        _registrar_log_backup(f"❌ ERROR — {e}")


def _limpiar_backups_viejos():
    """Mantiene solo los últimos BACKUP_RETENCION backups."""
    try:
        backups = sorted(
            [
                os.path.join(BACKUP_DIR, f)
                for f in os.listdir(BACKUP_DIR)
                if f.startswith("control_slots_") and f.endswith(".db")
            ],
            key=os.path.getmtime
        )
        while len(backups) > BACKUP_RETENCION:
            try:
                os.remove(backups[0])
                _registrar_log_backup(f"🗑 Borrado backup viejo — {backups[0]}")
            except Exception as e:
                _registrar_log_backup(f"⚠️ No se pudo borrar {backups[0]} — {e}")
            backups.pop(0)
    except Exception as e:
        _registrar_log_backup(f"⚠️ Error limpiando viejos — {e}")

def hash_password(password):
    """
    Genera hash SHA256 para passwords.
    """

    return hashlib.sha256(
        password.encode()
    ).hexdigest()

def inicializar_db():
    # En modo PostgreSQL las tablas ya fueron creadas por el script de migración
    if _USAR_POSTGRES:
        try:
            conn = get_db_connection()
            conn.commit()
            conn.close()
        except Exception as e:
            print(f"inicializar_db PostgreSQL: {e}")
        return
    # SQLite — crear tablas si no existen
    conn = get_db_connection()
    cursor = conn.cursor()
    cursor.execute('''CREATE TABLE IF NOT EXISTS informes (
        id INTEGER PRIMARY KEY AUTOINCREMENT, fecha TEXT, uid TEXT, fabricante TEXT, 
        modelo TEXT, juego TEXT, legajo TEXT, nombre_apellido TEXT, 
        tipo_tarea TEXT, subtipo TEXT, turno TEXT, sector TEXT, comentarios TEXT)''')
    
    cursor.execute('''CREATE TABLE IF NOT EXISTS fuera_servicio (
        id INTEGER PRIMARY KEY AUTOINCREMENT, uid TEXT, fabricante TEXT, modelo TEXT,
        fecha_entrada TEXT, area TEXT, motivo TEXT, legajo TEXT, tecnico TEXT, 
        estado TEXT DEFAULT 'Activo', fecha_alta TEXT, tecnico_alta TEXT, turno_alta TEXT)''')

    cursor.execute('''CREATE TABLE IF NOT EXISTS detalle_fs (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        fs_id INTEGER UNIQUE,
        estado_repuesto TEXT DEFAULT 'Sin gestión',
        notas TEXT,
        archivo_path TEXT)''')

    cursor.execute('''CREATE TABLE IF NOT EXISTS tecnicos (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        nombre TEXT UNIQUE,
        legajo TEXT,
        fecha_nacimiento TEXT DEFAULT '')''')

    cursor.execute('''CREATE TABLE IF NOT EXISTS usuarios (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        usuario TEXT UNIQUE,
        contrasena TEXT,
        rol TEXT DEFAULT 'tecnico',
        ver_estadisticas INTEGER DEFAULT 0)''')

    # Tabla sesiones activas (sesión única + timeout)
    cursor.execute('''CREATE TABLE IF NOT EXISTS sesiones_activas (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        usuario TEXT UNIQUE,
        ip TEXT DEFAULT '',
        ultimo_ping TEXT,
        timeout_minutos INTEGER DEFAULT 0
    )''')

    # Migraciones para DBs existentes
    for col_sql in [
        "ALTER TABLE tecnicos ADD COLUMN fecha_nacimiento TEXT DEFAULT ''",
        "ALTER TABLE usuarios ADD COLUMN ver_estadisticas INTEGER DEFAULT 0",
        "ALTER TABLE usuarios ADD COLUMN mail TEXT DEFAULT ''",
        "ALTER TABLE usuarios ADD COLUMN ver_historial_uid INTEGER DEFAULT 0",
    ]:
        try: cursor.execute(col_sql)
        except Exception: pass
    # Config mail servicio técnico
    cursor.execute("CREATE TABLE IF NOT EXISTS config_app (clave TEXT PRIMARY KEY, valor TEXT DEFAULT '')")
    cursor.execute("INSERT OR IGNORE INTO config_app (clave, valor) VALUES ('mail_serviciotecnico', '')")

    # Destinatarios de correo para pozos progresivos
    cursor.execute('''CREATE TABLE IF NOT EXISTS config_mails_pozos (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        tipo TEXT UNIQUE,
        mails TEXT DEFAULT ''
    )''')
    cursor.execute("INSERT OR IGNORE INTO config_mails_pozos (tipo, mails) VALUES ('pozos', '')")

    # ── Pozos Progresivos ────────────────────────────────────────────────
    cursor.execute('''CREATE TABLE IF NOT EXISTS pozos_config (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        nombre TEXT NOT NULL,
        maq INTEGER DEFAULT 0,
        uid TEXT DEFAULT '',
        sector TEXT DEFAULT '',
        orden INTEGER DEFAULT 0,
        activo INTEGER DEFAULT 1
    )''')

    cursor.execute('''CREATE TABLE IF NOT EXISTS pozos_registros (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        pozo_id INTEGER NOT NULL,
        fecha TEXT NOT NULL,
        valor REAL DEFAULT 0,
        usuario TEXT DEFAULT '',
        UNIQUE(pozo_id, fecha)
    )''')

    # Poblar pozos desde la plantilla si la tabla está vacía
    cursor.execute("SELECT COUNT(*) FROM pozos_config")
    if cursor.fetchone()[0] == 0:
        pozos_iniciales = [
            ("TRIPLE CHARM JOUNEY",8,"22300393","Restaurant Oval (3)",1),
            ("FU CAI TONG",4,"22300253","Restaurant Oval (3)",2),
            ("KRONOS / ZEUS (03)",6,"22300386","Restaurant Oval (3)",3),
            ("RISING ROCKETS",8,"22300766","Restaurant Oval (3)",4),
            ("LOTERIA (01)",8,"22300049","Restaurant Oval (3)",5),
            ("88 FORTUNES (02)",8,"22300141","Restaurant Oval (3)",6),
            ("LINK ZONE LOUNGE",12,"22300956","Restaurant Oval (3)",7),
            ("LEGENDARY SWORD",8,"22300037","Restaurant Oval (3)",8),
            ("BELL LINK",6,"22301096","Restaurant Oval (3)",9),
            ("CIRQUE DU SOLEIL (02)",3,"22300902","Restaurant Oval (3)",10),
            ("DANCING DRUMS",8,"22300482","Restaurant Oval (3)",11),
            ("COIN COLLECTOR (02)",6,"22301031","Restaurant Oval (3)",12),
            ("LOCK IT LINK (02)",8,"22300101","Restaurant Oval (3)",13),
            ("DRAGON SPIN (01)",3,"22300911","Restaurant Oval (3)",14),
            ("PINK PANTHER",8,"22300113","Restaurant Oval (3)",15),
            ("FU LAI CAI LAI (03)",6,"22300188","Restaurant Oval (3)",16),
            ("EGYPTIAN LINK",8,"22300047","Restaurant Oval (3)",17),
            ("DRAGON SPIN (02)",3,"22300914","Restaurant Oval (3)",18),
            ("TRIPLE FORTUNE LINK",4,"22300532","Barra Bar (2)",19),
            ("SOLAR LINK (01)",12,"22300640","Barra Bar (2)",20),
            ("LOCK IT LINK (03)",6,"22300540","Barra Bar (2)",21),
            ("QUICK HIT",6,"22300526","Barra Bar (2)",22),
            ("FU LAI CAI LAI (01)",8,"22301042","Barra Bar (2)",23),
            ("CASH CONNECTION",6,"22300993","Barra Bar (2)",24),
            ("MISTRESS OF OLYMPUS",8,"22300757","Barra Bar (2)",25),
            ("5 TREASURES (02)",8,"22300375","Barra Bar (2)",26),
            ("LOCK IT LINK (04)",6,"22300525","Barra Bar (2)",27),
            ("COIN COLLECTOR (01)",8,"22300302","Terraza (1)",28),
            ("LAZER LOCK",8,"22300834","Terraza (1)",29),
            ("KRONOS / ZEUS (02)",8,"22300460","Terraza (1)",30),
            ("LINK ME (02)",8,"22300121","Terraza (1)",31),
            ("MAGIC TRASURES",8,"22300735","Terraza (1)",32),
            ("88 FORTUNES (01)",8,"22300057","Terraza (1)",33),
            ("SAMURAI 888",8,"22300535","Terraza (1)",34),
            ("5 TREASURES (01)",8,"22300197","Terraza (1)",35),
            ("TIN FU WA",6,"22300853","Terraza (1)",36),
            ("QUICK HIT (2)",8,"22300196","Terraza (1)",37),
            ("MYSTERY OF THE LAMP",8,"22300802","Terraza (1)",38),
            ("LINK KING (02)",8,"22300811","Paris (4)",39),
            ("88 FORTUNES (04)",6,"22300777","Paris (4)",40),
            ("FU LAI CAI LAI (02)",8,"22301017","Paris (4)",41),
            ("LINK ZONE LOUNGE (2)",12,"22300795","Rivadavia (8)",42),
            ("LOTERIA (03)",6,"22300886","Rivadavia (8)",43),
            ("FU LAI CAI LAI (04)",6,"22300360","Rivadavia (8)",44),
            ("LOCK IT LINK (01)",8,"22300345","Rivadavia (8)",45),
            ("CHINESE LUXURY",6,"22301025","Rivadavia (8)",46),
            ("WILLY WONKA (01)",3,"22300872","Rivadavia (8)",47),
        ]
        cursor.executemany(
            "INSERT INTO pozos_config (nombre,maq,uid,sector,orden) VALUES (?,?,?,?,?)",
            pozos_iniciales)

    # ── Repuestos documentados (FS y Taller) ────────────────────────────
    cursor.execute('''CREATE TABLE IF NOT EXISTS fs_repuestos (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        fs_id INTEGER,
        taller_id INTEGER,
        uid TEXT,
        parte TEXT,
        nro_serie TEXT DEFAULT '',
        descripcion TEXT DEFAULT '',
        ruta_foto TEXT DEFAULT '',
        fecha TEXT,
        usuario TEXT,
        stock_item_id INTEGER DEFAULT 0
    )''')
    # Migración segura: agregar columna si ya existe la tabla sin ella
    try:
        cursor.execute("ALTER TABLE fs_repuestos ADD COLUMN stock_item_id INTEGER DEFAULT 0")
    except Exception:
        pass  # ya existe, ignorar

    # ── Taller ───────────────────────────────────────────────────────────
    cursor.execute('''CREATE TABLE IF NOT EXISTS maquinas_taller (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        uid TEXT NOT NULL,
        fabricante TEXT,
        modelo TEXT,
        fecha_baja TEXT,           -- fecha en que pasó al taller
        que_tiene TEXT DEFAULT '', -- descripción del problema
        que_le_falta TEXT DEFAULT '', -- piezas/repuestos que faltan
        que_se_compro TEXT DEFAULT '', -- qué se compró/pidió
        estado TEXT DEFAULT 'Activo', -- Activo | Devuelta_a_FS
        fecha_vuelta TEXT,         -- cuando vuelve a FS o servicio
        tecnico_baja TEXT,
        tecnico_vuelta TEXT
    )''')

    # Log de cambios en FS (trazabilidad: quién hizo qué y cuándo en cada FS)
    cursor.execute('''CREATE TABLE IF NOT EXISTS log_cambios_fs (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        fs_id INTEGER NOT NULL,
        uid TEXT,
        fecha TEXT,
        usuario TEXT,
        accion TEXT,  -- "Alta FS", "Cambio estado repuesto", "Nota agregada", etc.
        detalle TEXT
    )''')

    cursor.execute('''CREATE TABLE IF NOT EXISTS oraculo_fallas (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        uid TEXT,
        parte TEXT,
        subtipo TEXT DEFAULT '',
        descripcion TEXT,
        fecha TEXT,
        resuelto INTEGER DEFAULT 0
    )''')

    # Tabla de partes configurable (reemplaza la lista hardcodeada)
    # subtipos: lista separada por coma, vacío si no tiene subtipos
    cursor.execute('''CREATE TABLE IF NOT EXISTS oraculo_partes (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        nombre TEXT NOT NULL UNIQUE,
        subtipos TEXT DEFAULT ''
    )''')

    # Poblar partes por defecto si la tabla está vacía
    cursor.execute("SELECT COUNT(*) FROM oraculo_partes")
    if cursor.fetchone()[0] == 0:
        partes_default = [
            ("Monitor",               "Principal,Secundario,Tercero,Cuarto"),
            ("Botonera",              "Principal,Secundaria"),
            ("Impresora",             ""),
            ("Aceptador de billetes", ""),
            ("Panel touch",           "Principal,Secundario"),
            ("CPU",                   ""),
            ("Fuente",                ""),
            ("Placa controladora",    ""),
            ("Software",              ""),
            ("Rodillo",               ""),
            ("Plato físico",          ""),
            ("Comunicación",          ""),
            ("Otro",                  ""),
        ]
        cursor.executemany("INSERT INTO oraculo_partes (nombre, subtipos) VALUES (?,?)",
                           partes_default)

    # Migración: agregar columna subtipo si no existe
    try:
        cursor.execute("ALTER TABLE oraculo_fallas ADD COLUMN subtipo TEXT DEFAULT ''")
    except Exception:
        pass  # ya existe

    try:
        cursor.execute("ALTER TABLE fuera_servicio ADD COLUMN turno_entrada TEXT")
    except Exception:
        pass

    # =====================================
    # COLUMNAS ISO PARA MEJOR RENDIMIENTO
    # =====================================

    try:
        cursor.execute("""
            ALTER TABLE informes
            ADD COLUMN fecha_iso TEXT
        """)
    except Exception:
        pass

    try:
        cursor.execute("""
            ALTER TABLE fuera_servicio
            ADD COLUMN fecha_entrada_iso TEXT
        """)
    except Exception:
        pass

    try:
        cursor.execute("""
            ALTER TABLE fuera_servicio
            ADD COLUMN fecha_alta_iso TEXT
        """)
    except Exception:
        pass

    # =====================================
    # MIGRAR FECHAS VIEJAS A ISO
    # =====================================

    try:

        cursor.execute("""
            SELECT id, fecha
            FROM informes
            WHERE fecha IS NOT NULL
            AND fecha != ''
            AND (fecha_iso IS NULL OR fecha_iso = '')
        """)

        filas = cursor.fetchall()

        for fila in filas:

            try:

                fecha_original = fila[1]

                dt = datetime.strptime(
                    fecha_original,
                    "%d/%m/%Y"
                )

                fecha_iso = dt.strftime(
                    "%Y-%m-%d"
                )

                cursor.execute("""
                    UPDATE informes
                    SET fecha_iso=?
                    WHERE id=?
                """, (
                    fecha_iso,
                    fila[0]
                ))

            except Exception:
                pass

    except Exception as e:
        log_error("inicializar_db.migracion_informes", e)

    # =====================================

    try:

        cursor.execute("""
            SELECT id, fecha_entrada
            FROM fuera_servicio
            WHERE fecha_entrada IS NOT NULL
            AND fecha_entrada != ''
            AND (
                fecha_entrada_iso IS NULL
                OR fecha_entrada_iso = ''
            )
        """)

        filas = cursor.fetchall()

        for fila in filas:

            try:

                dt = datetime.strptime(
                    fila[1],
                    "%d/%m/%Y"
                )

                fecha_iso = dt.strftime(
                    "%Y-%m-%d"
                )

                cursor.execute("""
                    UPDATE fuera_servicio
                    SET fecha_entrada_iso=?
                    WHERE id=?
                """, (
                    fecha_iso,
                    fila[0]
                ))

            except Exception:
                pass

    except Exception as e:
        log_error("inicializar_db.migracion_fs", e)

    cursor.execute('''CREATE TABLE IF NOT EXISTS config_subtipos (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        tipo TEXT NOT NULL, subtipo TEXT NOT NULL,
        UNIQUE(tipo, subtipo))''')
    cursor.execute("SELECT COUNT(*) FROM config_subtipos")
    if cursor.fetchone()[0] == 0:
        for tipo, subs in SUBTIPOS.items():
            for s in subs:
                cursor.execute(
                    "INSERT OR IGNORE INTO config_subtipos (tipo,subtipo) VALUES (?,?)",
                    (tipo, s))
    
    cursor.execute(
        "INSERT OR IGNORE INTO usuarios (usuario, contrasena, rol) VALUES (?,?,?)",
        ("administrador", "stmdq223", "admin"))

    cursor.execute('''CREATE TABLE IF NOT EXISTS historial_notas (
        id              INTEGER PRIMARY KEY AUTOINCREMENT,
        numero          TEXT UNIQUE,
        tipo            TEXT,
        fecha_doc       TEXT,
        tecnico         TEXT,
        maquinas        TEXT,
        ruta_archivo    TEXT,
        fecha_creacion  TEXT)''')

    # =========================
    # TABLA DE AUDITORÍA
    # =========================
    # Registra todas las acciones importantes para poder rastrear
    # quién hizo qué y cuándo. Visible solo para admin y supervisor.
    cursor.execute('''CREATE TABLE IF NOT EXISTS auditoria (
        id              INTEGER PRIMARY KEY AUTOINCREMENT,
        fecha_hora      TEXT NOT NULL,
        fecha_iso       TEXT NOT NULL,
        usuario         TEXT,
        rol             TEXT,
        categoria       TEXT,
        accion          TEXT,
        detalle         TEXT)''')

    cursor.execute("CREATE INDEX IF NOT EXISTS idx_informes_uid ON informes(uid)")
    cursor.execute("CREATE INDEX IF NOT EXISTS idx_informes_fecha ON informes(fecha)")
    cursor.execute("CREATE INDEX IF NOT EXISTS idx_fs_uid ON fuera_servicio(uid)")
    cursor.execute("CREATE INDEX IF NOT EXISTS idx_informes_uid_fecha ON informes(uid, fecha)")

    cursor.execute("""
        CREATE INDEX IF NOT EXISTS idx_informes_turno
        ON informes(turno)
    """)

    cursor.execute("""
        CREATE INDEX IF NOT EXISTS idx_informes_tecnico
        ON informes(nombre_apellido)
    """)

    cursor.execute("""
        CREATE INDEX IF NOT EXISTS idx_fs_estado
        ON fuera_servicio(estado)
    """)

    # Índices para auditoría (acelera filtros)
    cursor.execute("CREATE INDEX IF NOT EXISTS idx_auditoria_fecha_iso ON auditoria(fecha_iso)")
    cursor.execute("CREATE INDEX IF NOT EXISTS idx_auditoria_usuario ON auditoria(usuario)")
    cursor.execute("CREATE INDEX IF NOT EXISTS idx_auditoria_categoria ON auditoria(categoria)")

    # ── Stock de Repuestos ───────────────────────────────────────────────
    cursor.execute('''CREATE TABLE IF NOT EXISTS stock_items (
        id               INTEGER PRIMARY KEY AUTOINCREMENT,
        descripcion      TEXT NOT NULL,
        tipo             TEXT DEFAULT '',
        marca            TEXT DEFAULT '',
        modelo           TEXT DEFAULT '',
        num_parte        TEXT DEFAULT '',
        num_serie        TEXT DEFAULT '',
        ubicacion        TEXT DEFAULT 'ESTANTE',
        estante          INTEGER DEFAULT 0,
        posicion         TEXT DEFAULT '',
        cajon            INTEGER DEFAULT 0,
        caja_num         INTEGER DEFAULT 0,
        estado           TEXT DEFAULT 'Nuevo',
        cantidad         INTEGER DEFAULT 1,
        stock_minimo     INTEGER DEFAULT 0,
        notas            TEXT DEFAULT '',
        fecha_ingreso    TEXT,
        usuario_ingreso  TEXT
    )''')

    cursor.execute('''CREATE TABLE IF NOT EXISTS stock_movimientos (
        id                  INTEGER PRIMARY KEY AUTOINCREMENT,
        item_id             INTEGER NOT NULL,
        tipo                TEXT,
        cantidad_cambio     INTEGER DEFAULT 0,
        cantidad_resultante INTEGER DEFAULT 0,
        motivo              TEXT DEFAULT '',
        referencia_tipo     TEXT DEFAULT '',
        referencia_id       INTEGER DEFAULT 0,
        uid_maquina         TEXT DEFAULT '',
        tecnico             TEXT DEFAULT '',
        fecha               TEXT,
        notas               TEXT DEFAULT ''
    )''')

    cursor.execute("CREATE INDEX IF NOT EXISTS idx_stock_items_tipo ON stock_items(tipo)")
    cursor.execute("CREATE INDEX IF NOT EXISTS idx_stock_mov_item ON stock_movimientos(item_id)")

    cursor.execute('''CREATE TABLE IF NOT EXISTS stock_catalogos (
        id        INTEGER PRIMARY KEY AUTOINCREMENT,
        categoria TEXT NOT NULL,
        valor     TEXT NOT NULL,
        orden     INTEGER DEFAULT 0,
        UNIQUE(categoria, valor)
    )''')

    # Poblar catálogo de tipos desde la lista hardcodeada si está vacío
    cursor.execute("SELECT COUNT(*) FROM stock_catalogos WHERE categoria='tipo'")
    if cursor.fetchone()[0] == 0:
        tipos_default = [
            "Monitor","Touch / iDeck","Placa ATX","Placa CPU","Placa LED",
            "Placa iDeck","Placa Botonera","Fuente","Backplane","Carcasa Monitor",
            "Cable ATX","Cable DVI","Cable de Video","Cable Power","Cable Plano",
            "Cable SATA","Cable COM","Cable de Impresora","Cable Touch",
            "CPU","Impresora","Validador","Stacker","Cerradura","Llave",
            "Protector Placa","Trafo","Switch Puerta","Repuesto Varios","Otro",
        ]
        for i, t in enumerate(tipos_default):
            cursor.execute(
                "INSERT OR IGNORE INTO stock_catalogos (categoria,valor,orden) VALUES (?,?,?)",
                ("tipo", t, i))

    cursor.execute("SELECT COUNT(*) FROM stock_catalogos WHERE categoria='marca'")
    if cursor.fetchone()[0] == 0:
        marcas_default = ["IGT","Konami","Aristocrat","Ainsworth","Scientific Games",
                          "AGS","Everi","Multimedia Games","Genérico"]
        for i, m in enumerate(marcas_default):
            cursor.execute(
                "INSERT OR IGNORE INTO stock_catalogos (categoria,valor,orden) VALUES (?,?,?)",
                ("marca", m, i))

    # ── Seguimiento de Máquinas ──────────────────────────────────────────
    cursor.execute('''CREATE TABLE IF NOT EXISTS seguimientos (
        id              INTEGER PRIMARY KEY AUTOINCREMENT,
        uid             TEXT NOT NULL,
        fabricante      TEXT DEFAULT '',
        modelo          TEXT DEFAULT '',
        sector          TEXT DEFAULT '',
        motivo          TEXT DEFAULT '',
        tipo            TEXT DEFAULT 'verificacion',
        prioridad       TEXT DEFAULT 'Media',
        informe_id      INTEGER DEFAULT 0,
        tecnico_origen  TEXT DEFAULT '',
        fecha_inicio    TEXT,
        fecha_iso       TEXT,
        dias_estimados  INTEGER DEFAULT 1,
        estado          TEXT DEFAULT 'activo',
        tecnico_cierre  TEXT DEFAULT '',
        fecha_cierre    TEXT,
        notas_cierre    TEXT DEFAULT ''
    )''')
    cursor.execute("CREATE INDEX IF NOT EXISTS idx_seg_uid    ON seguimientos(uid)")
    cursor.execute("CREATE INDEX IF NOT EXISTS idx_seg_estado ON seguimientos(estado)")

    # ── Pedidos de Repuestos ─────────────────────────────────────────────
    cursor.execute('''CREATE TABLE IF NOT EXISTS pedidos_repuestos (
        id               INTEGER PRIMARY KEY AUTOINCREMENT,
        descripcion      TEXT NOT NULL,
        cantidad         INTEGER DEFAULT 1,
        uids_maquinas    TEXT DEFAULT '',
        origen           TEXT DEFAULT 'Manual',
        origen_ref_id    INTEGER DEFAULT 0,
        estado           TEXT DEFAULT 'Presupuesto pedido',
        prioridad        TEXT DEFAULT 'Normal',
        proveedor_elegido TEXT DEFAULT '',
        monto_final      REAL DEFAULT 0,
        numero_factura   TEXT DEFAULT '',
        ruta_factura     TEXT DEFAULT '',
        observaciones    TEXT DEFAULT '',
        usuario_carga    TEXT DEFAULT '',
        fecha_carga      TEXT DEFAULT '',
        fecha_iso        TEXT DEFAULT '',
        stock_item_id    INTEGER DEFAULT 0,
        notas_rechazo    TEXT DEFAULT ''
    )''')

    cursor.execute('''CREATE TABLE IF NOT EXISTS pedidos_cotizaciones (
        id               INTEGER PRIMARY KEY AUTOINCREMENT,
        pedido_id        INTEGER NOT NULL,
        proveedor        TEXT DEFAULT '',
        monto            REAL DEFAULT 0,
        moneda           TEXT DEFAULT 'ARS',
        fecha            TEXT DEFAULT '',
        observaciones    TEXT DEFAULT '',
        ruta_archivo     TEXT DEFAULT '',
        elegida          INTEGER DEFAULT 0
    )''')

    cursor.execute('''CREATE TABLE IF NOT EXISTS pedidos_historial (
        id               INTEGER PRIMARY KEY AUTOINCREMENT,
        pedido_id        INTEGER NOT NULL,
        estado_anterior  TEXT DEFAULT '',
        estado_nuevo     TEXT DEFAULT '',
        usuario          TEXT DEFAULT '',
        fecha            TEXT DEFAULT '',
        notas            TEXT DEFAULT ''
    )''')

    cursor.execute("CREATE INDEX IF NOT EXISTS idx_ped_estado  ON pedidos_repuestos(estado)")
    cursor.execute("CREATE INDEX IF NOT EXISTS idx_ped_cot     ON pedidos_cotizaciones(pedido_id)")
    cursor.execute("CREATE INDEX IF NOT EXISTS idx_ped_hist    ON pedidos_historial(pedido_id)")

    # ── Tareas Programadas ────────────────────────────────────────────────
    cursor.execute('''CREATE TABLE IF NOT EXISTS tareas_programadas (
        id              INTEGER PRIMARY KEY AUTOINCREMENT,
        titulo          TEXT NOT NULL,
        descripcion     TEXT DEFAULT '',
        categoria       TEXT DEFAULT '',
        uid_refs        TEXT DEFAULT '',
        fechas          TEXT DEFAULT '',
        fecha_inicio    TEXT DEFAULT '',
        fecha_fin       TEXT DEFAULT '',
        turno_asignado  TEXT DEFAULT '',
        estado          TEXT DEFAULT 'Pendiente',
        creado_por      TEXT DEFAULT '',
        fecha_creacion  TEXT DEFAULT '',
        archivo_path    TEXT DEFAULT '',
        sector          TEXT DEFAULT '',
        marca           TEXT DEFAULT '',
        isla_refs       TEXT DEFAULT '',
        subtipo         TEXT DEFAULT '',
        turnos_csv      TEXT DEFAULT '',
        extras_json     TEXT DEFAULT ''
    )''')
    cursor.execute('''CREATE TABLE IF NOT EXISTS tareas_subtareas (
        id              INTEGER PRIMARY KEY AUTOINCREMENT,
        tarea_id        INTEGER NOT NULL,
        titulo          TEXT NOT NULL,
        descripcion     TEXT DEFAULT '',
        division_tipo   TEXT DEFAULT '',
        division_valor  TEXT DEFAULT '',
        estado          TEXT DEFAULT 'Pendiente',
        orden           INTEGER DEFAULT 0,
        dia             TEXT DEFAULT '',
        turnos_sub      TEXT DEFAULT ''
    )''')
    cursor.execute('''CREATE TABLE IF NOT EXISTS tareas_completadas (
        id              INTEGER PRIMARY KEY AUTOINCREMENT,
        tarea_id        INTEGER NOT NULL,
        subtarea_id     INTEGER DEFAULT NULL,
        legajos         TEXT DEFAULT '',
        nombres         TEXT DEFAULT '',
        observacion     TEXT DEFAULT '',
        fecha           TEXT DEFAULT '',
        fecha_iso       TEXT DEFAULT '',
        turno           TEXT DEFAULT '',
        hora            TEXT DEFAULT ''
    )''')
    cursor.execute('''CREATE TABLE IF NOT EXISTS tareas_cats_opciones (
        id        INTEGER PRIMARY KEY AUTOINCREMENT,
        categoria TEXT NOT NULL,
        opcion    TEXT NOT NULL,
        orden     INTEGER DEFAULT 0,
        activa    INTEGER DEFAULT 1
    )''')
    # Poblar defaults si la tabla está vacía
    cursor.execute("SELECT COUNT(*) FROM tareas_cats_opciones")
    if cursor.fetchone()[0] == 0:
        _defaults_cats = [
            ("Relevamiento", ["Billeteros","Impresoras","Contadores","General","Software","Hardware","Rosetea","Térmicas","Otro"]),
            ("Taller",       ["Reparación","Armado","Preparado","Inventario","Ordenar/Limpiar","Relevamiento","Otro"]),
            ("Rack",         ["Relevamiento","Ordenamiento","Limpieza","Cableado"]),
            ("Auditoría",    ["Rutinaria","Especial","Sorpresa"]),
            ("Actualización",["Firmware","Software","Juegos","Billeteros","Impresoras","Hardware"]),
            ("Otros",        ["Reunión","Capacitación","Administrativo","Otro"]),
        ]
        for cat, ops in _defaults_cats:
            for i, op in enumerate(ops):
                cursor.execute("INSERT INTO tareas_cats_opciones (categoria,opcion,orden,activa) VALUES (?,?,?,1)", (cat,op,i))

    cursor.execute("CREATE INDEX IF NOT EXISTS idx_tar_estado ON tareas_programadas(estado)")
    cursor.execute("CREATE INDEX IF NOT EXISTS idx_tar_turno  ON tareas_programadas(turno_asignado)")
    cursor.execute("CREATE INDEX IF NOT EXISTS idx_sub_tarea  ON tareas_subtareas(tarea_id)")
    cursor.execute("CREATE INDEX IF NOT EXISTS idx_comp_tarea ON tareas_completadas(tarea_id)")

    # ── Caja Chica ────────────────────────────────────────────────────────
    cursor.execute('''CREATE TABLE IF NOT EXISTS caja_chica_config (
        id              INTEGER PRIMARY KEY AUTOINCREMENT,
        monto_inicial   REAL DEFAULT 0,
        fecha_apertura  TEXT DEFAULT '',
        mes_anio        TEXT DEFAULT '',
        descripcion     TEXT DEFAULT '',
        activa          INTEGER DEFAULT 1,
        rendida         INTEGER DEFAULT 0,
        tipo_rendicion  TEXT DEFAULT ''
    )''')
    cursor.execute('''CREATE TABLE IF NOT EXISTS caja_chica_movimientos (
        id              INTEGER PRIMARY KEY AUTOINCREMENT,
        config_id       INTEGER NOT NULL,
        fecha           TEXT DEFAULT '',
        fecha_iso       TEXT DEFAULT '',
        descripcion     TEXT NOT NULL,
        categoria       TEXT DEFAULT '',
        monto           REAL DEFAULT 0,
        tipo            TEXT DEFAULT 'EGRESO',
        usuario         TEXT DEFAULT '',
        archivo_path    TEXT DEFAULT ''
    )''')
    cursor.execute("CREATE INDEX IF NOT EXISTS idx_caja_conf  ON caja_chica_movimientos(config_id)")
    cursor.execute("CREATE INDEX IF NOT EXISTS idx_caja_fecha ON caja_chica_movimientos(fecha_iso)")

    # Migraciones seguras
    for _col in ["sector TEXT DEFAULT ''","marca TEXT DEFAULT ''","isla_refs TEXT DEFAULT ''",
                 "subtipo TEXT DEFAULT ''","turnos_csv TEXT DEFAULT ''","extras_json TEXT DEFAULT ''",
                 "tecnicos_csv TEXT DEFAULT ''"]:
        try: cursor.execute(f"ALTER TABLE tareas_programadas ADD COLUMN {_col}")
        except: pass
    for _col in ["observacion TEXT DEFAULT ''","motivo_postergacion TEXT DEFAULT ''",
                 "postergada_por TEXT DEFAULT ''","fecha_postergacion TEXT DEFAULT ''"]:
        try: cursor.execute(f"ALTER TABLE tareas_programadas ADD COLUMN {_col}")
        except: pass
    for _col in ["dia TEXT DEFAULT ''","turnos_sub TEXT DEFAULT ''"]:
        try: cursor.execute(f"ALTER TABLE tareas_subtareas ADD COLUMN {_col}")
        except: pass

    # Tabla de archivos adjuntos para tareas y subtareas
    cursor.execute('''CREATE TABLE IF NOT EXISTS tareas_archivos (
        id              INTEGER PRIMARY KEY AUTOINCREMENT,
        tarea_id        INTEGER NOT NULL,
        subtarea_id     INTEGER DEFAULT NULL,
        nombre_original TEXT DEFAULT '',
        ruta_relativa   TEXT DEFAULT '',
        subido_por      TEXT DEFAULT '',
        fecha_subida    TEXT DEFAULT '',
        tipo            TEXT DEFAULT '',
        version         INTEGER DEFAULT 1
    )''')
    try: cursor.execute("ALTER TABLE informes ADD COLUMN tecnicos_csv TEXT DEFAULT ''")
    except: pass
    # Caja Chica
    try: cursor.execute("ALTER TABLE caja_chica_config ADD COLUMN monto_rendido REAL DEFAULT 0")
    except: pass
    try: cursor.execute("ALTER TABLE caja_chica_config ADD COLUMN obs_rendicion TEXT DEFAULT ''")
    except: pass
    try: cursor.execute("ALTER TABLE caja_chica_config ADD COLUMN excel_path TEXT DEFAULT ''")
    except: pass
    try: cursor.execute("ALTER TABLE tecnicos ADD COLUMN mail TEXT DEFAULT ''")
    except: pass
    for _col in ["proveedor TEXT DEFAULT ''","cuit TEXT DEFAULT ''","comprobante TEXT DEFAULT ''","iva REAL DEFAULT 0"]:
        try: cursor.execute(f"ALTER TABLE caja_chica_movimientos ADD COLUMN {_col}")
        except: pass

    conn.commit()
    conn.close()


def registrar_auditoria(usuario, rol, categoria, accion, detalle=""):
    """
    Registra una acción en la tabla de auditoría.

    Args:
        usuario:   nombre del usuario logueado (str)
        rol:       rol del usuario: 'admin', 'supervisor', 'tecnico' (str)
        categoria: 'Sesión', 'Informe', 'Fuera de Servicio', 'Documento'
        accion:    qué hizo: 'Crear', 'Editar', 'Borrar', 'Login', etc.
        detalle:   descripción libre con datos relevantes (uid, número, etc.)

    Esta función NUNCA debe romper la operación principal. Si falla la
    auditoría, lo registramos al log de backup pero seguimos adelante.
    """
    try:
        ahora = datetime.now()
        conn = get_db_connection()
        c = conn.cursor()
        c.execute("""INSERT INTO auditoria
            (fecha_hora, fecha_iso, usuario, rol, categoria, accion, detalle)
            VALUES (?,?,?,?,?,?,?)""",
            (ahora.strftime("%d/%m/%Y %H:%M:%S"),
             ahora.strftime("%Y-%m-%d %H:%M:%S"),
             usuario or "?", rol or "?",
             categoria or "?", accion or "?", detalle or ""))
        conn.commit()
        conn.close()
    except Exception as e:
        # No rompemos la operación principal si falla la auditoría
        try:
            _registrar_log_backup(f"⚠️ Auditoría falló — {e}")
        except Exception:
            pass


def cargar_subtipos_desde_db():
    global SUBTIPOS
    conn = get_db_connection(); c = conn.cursor()
    c.execute("SELECT tipo, subtipo FROM config_subtipos ORDER BY tipo, subtipo")
    rows = c.fetchall(); conn.close()
    nuevo = {}
    for tipo, sub in rows:
        nuevo.setdefault(tipo, []).append(sub)
    if nuevo:
        SUBTIPOS = nuevo


def _cargar_imagen_tk(ruta_archivo, ancho, alto):
    try:
        from PIL import Image, ImageTk
        img = Image.open(ruta_archivo).resize((ancho, alto), Image.LANCZOS)
        return ImageTk.PhotoImage(img)
    except Exception:
        return None


def _get_ip_local():
    try:
        import socket
        s = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
        s.connect(("8.8.8.8", 80))
        ip = s.getsockname()[0]
        s.close()
        return ip
    except:
        return "desconocida"

def registrar_sesion(usuario, timeout_minutos):
    try:
        conn = get_db_connection(); c = conn.cursor()
        ip = _get_ip_local()
        now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        if _USAR_POSTGRES:
            c.execute("""
                INSERT INTO sesiones_activas (usuario, ip, ultimo_ping, timeout_minutos)
                VALUES (%s, %s, %s, %s)
                ON CONFLICT (usuario) DO UPDATE SET ip=EXCLUDED.ip, ultimo_ping=EXCLUDED.ultimo_ping, timeout_minutos=EXCLUDED.timeout_minutos
            """, (usuario, ip, now, timeout_minutos))
        else:
            c.execute("INSERT OR REPLACE INTO sesiones_activas (usuario, ip, ultimo_ping, timeout_minutos) VALUES (?,?,?,?)",
                      (usuario, ip, now, timeout_minutos))
        conn.commit(); conn.close()
    except Exception as e:
        log_error("registrar_sesion", e)

def cerrar_sesion_db(usuario):
    try:
        conn = get_db_connection(); c = conn.cursor()
        if _USAR_POSTGRES:
            c.execute("DELETE FROM sesiones_activas WHERE usuario=%s", (usuario,))
        else:
            c.execute("DELETE FROM sesiones_activas WHERE usuario=?", (usuario,))
        conn.commit(); conn.close()
    except Exception as e:
        log_error("cerrar_sesion_db", e)

def ping_sesion(usuario):
    try:
        conn = get_db_connection(); c = conn.cursor()
        now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        if _USAR_POSTGRES:
            c.execute("UPDATE sesiones_activas SET ultimo_ping=%s WHERE usuario=%s", (now, usuario))
        else:
            c.execute("UPDATE sesiones_activas SET ultimo_ping=? WHERE usuario=?", (now, usuario))
        conn.commit(); conn.close()
    except:
        pass

def verificar_sesion_duplicada(usuario):
    """Retorna (True, ip) si el usuario ya tiene sesión activa en otra PC."""
    try:
        conn = get_db_connection(); c = conn.cursor()
        ip_actual = _get_ip_local()
        if _USAR_POSTGRES:
            c.execute("SELECT ip, ultimo_ping FROM sesiones_activas WHERE usuario=%s", (usuario,))
        else:
            c.execute("SELECT ip, ultimo_ping FROM sesiones_activas WHERE usuario=?", (usuario,))
        row = c.fetchone()
        conn.close()
        if row:
            ip_sesion, ultimo_ping = row
            if ultimo_ping:
                try:
                    dt = datetime.strptime(ultimo_ping, "%Y-%m-%d %H:%M:%S")
                    diff = (datetime.now() - dt).total_seconds() / 60
                    if diff > 10:
                        return False, None  # Sesión muerta, ignorar
                except:
                    pass
            if ip_sesion != ip_actual:
                return True, ip_sesion
        return False, None
    except:
        return False, None


def mostrar_login():
    resultado = {"usuario": None, "rol": None}
    root_login = ctk.CTk(); root_login.withdraw()

    win = Toplevel(root_login)
    win.title("Acceso al Sistema")
    win.resizable(False, False)
    win.configure(bg="#0d0d0d")
    win.attributes('-topmost', True)

    ruta = ruta_app()

    banner_tk = _cargar_imagen_tk(
        os.path.join(ruta, "banner_victoria.png"), 460, 160)
    if not banner_tk:
        for nombre in ["banner.png", "banner.jpg"]:
            banner_tk = _cargar_imagen_tk(os.path.join(ruta, nombre), 460, 140)
            if banner_tk: break

    win_h = 560 if banner_tk else 460
    win.geometry(f"460x{win_h}")
    win.update_idletasks()
    sw = win.winfo_screenwidth(); sh = win.winfo_screenheight()
    win.geometry(f"460x{win_h}+{(sw-460)//2}+{(sh-win_h)//2}")

    if banner_tk:
        lbl_b = ctk.CTkLabel(win, image=banner_tk, text="", bg_color="#0d0d0d")
        lbl_b.image = banner_tk
        lbl_b.pack(fill="x", padx=0, pady=0)
    else:
        ctk.CTkLabel(win, text="🎰  Casino Victoria — MDQ",
                     font=("Georgia", 16, "bold"),
                     text_color="#c9a84c", bg_color="#0d0d0d").pack(pady=18)

    ctk.CTkFrame(win, height=2, fg_color="#c9a84c").pack(fill="x")

    ctk.CTkLabel(win, text="La Biblia del Técnico",
                 font=("Georgia", 14, "bold"),
                 text_color="#c9a84c", bg_color="#0d0d0d").pack(pady=(10, 2))
    ctk.CTkLabel(win, text="Ingresá tus credenciales para continuar",
                 font=("Arial", 10), text_color="#8a7a5a",
                 bg_color="#0d0d0d").pack(pady=(0, 10))

    frm = ctk.CTkFrame(win, fg_color="#1a0a0a", corner_radius=12,
                       border_width=1, border_color="#c9a84c")
    frm.pack(padx=28, fill="x")

    ctk.CTkLabel(frm, text="Usuario", anchor="w",
                 font=("Arial", 11), text_color="#8a7a5a").pack(padx=16, pady=(12,2), anchor="w")
    ent_usr = ctk.CTkEntry(frm, placeholder_text="Nombre de usuario",
                           height=38, font=("Arial", 13),
                           fg_color="#0d0d0d", border_color="#c9a84c",
                           text_color="#f0e6c8")
    ent_usr.pack(padx=16, pady=(0,8), fill="x")

    ctk.CTkLabel(frm, text="Contraseña", anchor="w",
                 font=("Arial", 11), text_color="#8a7a5a").pack(padx=16, anchor="w")
    ent_pwd = ctk.CTkEntry(frm, placeholder_text="Contraseña", show="*",
                           height=38, font=("Arial", 13),
                           fg_color="#0d0d0d", border_color="#c9a84c",
                           text_color="#f0e6c8")
    ent_pwd.pack(padx=16, pady=(0,6), fill="x")

    lbl_err = ctk.CTkLabel(frm, text="", text_color="#ff4444", font=("Arial", 11))
    lbl_err.pack(pady=(0,6))

    # ── SELECTOR TIMEOUT ──────────────────────────────────────────
    frm_timeout = ctk.CTkFrame(win, fg_color="transparent")
    frm_timeout.pack(padx=28, pady=(8,0), fill="x")
    ctk.CTkLabel(frm_timeout, text="Cerrar sesión por inactividad:",
                 font=("Arial", 10), text_color="#8a7a5a").pack(side="left")
    timeout_var = ctk.StringVar(value="Nunca")
    timeout_opts = ctk.CTkOptionMenu(frm_timeout, values=["5 min", "10 min", "15 min", "20 min", "30 min", "Nunca"],
                                     variable=timeout_var, width=110,
                                     fg_color="#1a0a0a", button_color="#8b1a1a",
                                     dropdown_fg_color="#1a0a0a", text_color="#f0e6c8",
                                     font=("Arial", 11))
    timeout_opts.pack(side="right")

    def _timeout_a_minutos():
        v = timeout_var.get()
        if v == "Nunca": return 0
        return int(v.split()[0])

    def _login_exitoso(u, rol_db, ver_est_db, ver_hist_db, casino_codigo="MDQ"):
        resultado["usuario"] = u
        resultado["rol"] = rol_db
        resultado["ver_estadisticas"] = bool(ver_est_db)
        resultado["ver_historial_uid"] = bool(ver_hist_db)
        resultado["timeout_minutos"] = _timeout_a_minutos()
        resultado["casino_codigo"] = casino_codigo
        # Cambiar BD activa según casino del usuario
        set_casino_activo(casino_codigo)
        registrar_sesion(u, _timeout_a_minutos())
        registrar_auditoria(u, rol_db, "Sesión", "Login exitoso", f"Casino: {casino_codigo}")
        win.destroy()
        root_login.quit()

    def intentar(event=None):
        u = ent_usr.get().strip()
        p = ent_pwd.get().strip()

        if not u or not p:
            lbl_err.configure(text="Completá usuario y contraseña.")
            return

        conn2 = get_db_connection()
        c2 = conn2.cursor()

        # BUSCAR USUARIO — también trae casino_id
        if _USAR_POSTGRES:
            c2.execute("""SELECT contrasena, rol, ver_estadisticas, COALESCE(ver_historial_uid,0),
                         COALESCE(casino_id,1) FROM usuarios WHERE usuario=%s""", (u,))
        else:
            c2.execute("""SELECT contrasena, rol, ver_estadisticas, COALESCE(ver_historial_uid,0),
                         COALESCE(casino_id,1) FROM usuarios WHERE usuario=?""", (u,))

        row = c2.fetchone()

        if row:
            password_db = row[0]
            rol_db = row[1]
            ver_est_db = row[2] if len(row) > 2 else 0
            ver_hist_db = row[3] if len(row) > 3 else 0
            casino_id_db = row[4] if len(row) > 4 else 1

            # Mapear casino_id a código
            mapa_casino = {1: "MDQ", 2: "PNM", 3: "MTH"}
            casino_codigo = mapa_casino.get(casino_id_db, "MDQ")

            if password_db == hash_password(p) or password_db == p:
                if password_db == p:
                    nuevo_hash = hash_password(p)
                    if _USAR_POSTGRES:
                        c2.execute("UPDATE usuarios SET contrasena=%s WHERE usuario=%s", (nuevo_hash, u))
                    else:
                        c2.execute("UPDATE usuarios SET contrasena=? WHERE usuario=?", (nuevo_hash, u))
                    conn2.commit()

                conn2.close()

                # VERIFICAR SESIÓN DUPLICADA
                duplicada, ip_otra = verificar_sesion_duplicada(u)
                if duplicada:
                    resp = messagebox.askyesno(
                        "Sesión activa",
                        f"El usuario '{u}' ya está conectado desde {ip_otra}.\n\n¿Querés cerrar esa sesión y continuar acá?"
                    )
                    if resp:
                        cerrar_sesion_db(u)
                        _login_exitoso(u, rol_db, ver_est_db, ver_hist_db, casino_codigo)
                    return

                _login_exitoso(u, rol_db, ver_est_db, ver_hist_db, casino_codigo)
                return

        conn2.close()
        registrar_auditoria(u, "?", "Sesión", "Login fallido", "Usuario o contraseña incorrectos")
        lbl_err.configure(text="Usuario o contraseña incorrectos.")
        ent_pwd.delete(0, "end")

    ctk.CTkButton(frm, text="  Ingresar", height=42,
                  font=("Arial", 13, "bold"),
                  fg_color="#8b1a1a", hover_color="#a52020",
                  text_color="#c9a84c",
                  command=intentar).pack(padx=16, pady=(0,16), fill="x")

    ent_usr.bind("<Return>", lambda e: ent_pwd.focus())
    ent_pwd.bind("<Return>", intentar)
    win.protocol("WM_DELETE_WINDOW", lambda: root_login.quit())
    ent_usr.focus(); root_login.mainloop()
    try: root_login.destroy()
    except: pass
    return (resultado["usuario"], resultado["rol"],
            resultado.get("ver_estadisticas", False),
            resultado.get("ver_historial_uid", False),
            resultado.get("timeout_minutos", 0),
            resultado.get("casino_codigo", "MDQ"))


AUTOCORRECCIONES = {
    # Abreviaturas / jerga
    "qe": "que", "xq": "porque", "tb": "también", "tmb": "también",
    "aunq": "aunque", "cuand": "cuando", "dnd": "donde",
    "pq": "porque", "x": "por", "xa": "para", "xo": "pero",
    "q": "que", "k": "que", "d": "de", "dl": "del", "xfavor": "por favor",
    "porf": "por favor", "grac": "gracias", "ok": "OK",

    # Errores comunes sin tilde
    "maquina": "máquina", "maquinas": "máquinas",
    "tecnico": "técnico", "tecnicos": "técnicos",
    "electronico": "electrónico", "electronica": "electrónica",
    "reparacion": "reparación", "revision": "revisión",
    "conexion": "conexión", "configuracion": "configuración",
    "comunicacion": "comunicación", "actualizacion": "actualización",
    "instalacion": "instalación", "calibracion": "calibración",
    "verificacion": "verificación", "inspeccion": "inspección",
    "reposicion": "reposición", "intervencion": "intervención",
    "reemplazo": "reemplazo", "sustitucion": "sustitución",
    "correccion": "corrección", "deteccion": "detección",
    "proteccion": "protección", "obstruccion": "obstrucción",
    "presion": "presión", "tension": "tensión",
    "conclusion": "conclusión", "solucion": "solución",
    "atencion": "atención", "interrupcion": "interrupción",
    "programacion": "programación", "inicializacion": "inicialización",

    # Componentes de máquinas tragamonedas
    "billetero": "billetero", "billeteros": "billeteros",
    "canalizador": "canalizador", "canister": "canister",
    "hopper": "hopper", "hoppers": "hoppers",
    "validador": "validador", "validadores": "validadores",
    "botoneria": "botonería", "botoneras": "botoneras",
    "cerradura": "cerradura", "cerraduras": "cerraduras",
    "pantalla": "pantalla", "pantallas": "pantallas",
    "monitor": "monitor", "monitores": "monitores",
    "teclado": "teclado", "teclados": "teclados",
    "impresora": "impresora", "impresoras": "impresoras",
    "ticket": "ticket", "tickets": "tickets",
    "dispenser": "dispenser", "dispensers": "dispensers",
    "transformador": "transformador", "transformadores": "transformadores",
    "disyuntor": "disyuntor", "disyuntores": "disyuntores",
    "fuente": "fuente", "fuentes": "fuentes",
    "placa": "placa", "placas": "placas",
    "memoria": "memoria", "memorias": "memorias",
    "procesador": "procesador", "procesadores": "procesadores",
    "ventilador": "ventilador", "ventiladores": "ventiladores",
    "gabinete": "gabinete", "gabinetes": "gabinetes",
    "bisagra": "bisagra", "bisagras": "bisagras",
    "correa": "correa", "correas": "correas",
    "rodamiento": "rodamiento", "rodamientos": "rodamientos",
    "cableado": "cableado", "cableados": "cableados",
    "harness": "harness", "conector": "conector", "conectores": "conectores",
    "fusible": "fusible", "fusibles": "fusibles",
    "capacitor": "capacitor", "capacitores": "capacitores",
    "resistencia": "resistencia", "resistencias": "resistencias",
    "transistor": "transistor", "transistores": "transistores",
    "regulador": "regulador", "reguladores": "reguladores",
    "sensor": "sensor", "sensores": "sensores",

    # Fallas / estados comunes
    "falla": "falla", "fallas": "fallas",
    "error": "error", "errores": "errores",
    "cortocircuito": "cortocircuito", "cortocircuitos": "cortocircuitos",
    "sobrecalentamiento": "sobrecalentamiento",
    "recalentado": "recalentado", "quemado": "quemado", "quemada": "quemada",
    "trabado": "trabado", "trabada": "trabada",
    "bloqueado": "bloqueado", "bloqueada": "bloqueada",
    "desconectado": "desconectado", "desconectada": "desconectada",
    "cortado": "cortado", "cortada": "cortada",
    "roto": "roto", "rota": "rota",
    "dañado": "dañado", "dañada": "dañada",

    # Acciones técnicas
    "limpieza": "limpieza", "limpiar": "limpiar",
    "lubricacion": "lubricación", "lubricar": "lubricar",
    "ajuste": "ajuste", "ajustar": "ajustar",
    "cambio": "cambio", "cambiar": "cambiar",
    "reemplazo": "reemplazo", "reemplazar": "reemplazar",
    "programar": "programar", "reprogramar": "reprogramar",
    "testear": "testear", "testar": "testear",
    "formateo": "formateo", "formatear": "formatear",
    "reinicio": "reinicio", "reiniciar": "reiniciar",
    "reseteo": "reseteo", "resetear": "resetear",
    "descarga": "descarga", "descargar": "descargar",
    "actualizacion": "actualización", "actualizar": "actualizar",

    # Marcas y modelos (sin modificar — a modo de normalización)
    "aristocrat": "Aristocrat", "novomatic": "Novomatic",
    "igt": "IGT", "konami": "Konami", "wms": "WMS",
    "bally": "Bally", "ainsworth": "Ainsworth",
}

# ─────────────────────────────────────────────────────────────
# AUTOCORRECTOR CON PYSPELLCHECKER (opcional)
# Si pyspellchecker está instalado, se usa para detectar errores
# que no están en el diccionario fijo de AUTOCORRECCIONES.
# Si no está instalado, el programa funciona igual con el diccionario fijo.
# ─────────────────────────────────────────────────────────────

_spell_checker = None

def _inicializar_spell():
    """Inicializa pyspellchecker la primera vez que se necesita (lazy)."""
    global _spell_checker
    if _spell_checker is not None:
        return _spell_checker
    try:
        from spellchecker import SpellChecker
        _spell_checker = SpellChecker(language="es", distance=1)
        # Agregar vocabulario técnico propio al diccionario
        _spell_checker.word_frequency.load_words([
            "billetero", "billeteros", "canister", "hopper", "hoppers",
            "validador", "validadores", "botonería", "botoneras",
            "dispenser", "dispensers", "harness", "conector", "conectores",
            "ticket", "tickets", "gabinete", "gabinetes", "placa", "placas",
            "testear", "resetear", "formatear", "reprogramar",
            "cortocircuito", "sobrecalentamiento", "fusible", "fusibles",
            "capacitor", "transistor", "regulador", "reguladores",
            "uid", "UID", "fs", "FS", "ok", "OK",
            "IGT", "Aristocrat", "Novomatic", "Konami", "WMS", "Bally", "Ainsworth",
            # Nombres propios / siglas del casino
            "Victoria", "MDQ", "casino",
        ])
    except ImportError:
        _spell_checker = False  # marca que no está disponible
    return _spell_checker

def autocorregir_textbox(widget, event):
    """
    Corrector automático al presionar espacio o Enter.
    1. Primero busca en el diccionario fijo (AUTOCORRECCIONES)
    2. Si no está ahí y pyspellchecker está disponible, sugiere la corrección
       más probable solo si la confianza es alta (distancia 1, única sugerencia)
    """
    if event.keysym not in ("space", "Return"):
        return
    try:
        idx = widget.index("insert")
        line_num = idx.split(".")[0]
        linea = widget.get(f"{line_num}.0", f"{line_num}.end")
        palabras = linea.rstrip().split()
        if not palabras:
            return
        ultima_original = palabras[-1].rstrip(".,;:()")
        ultima = ultima_original.lower()

        # ── 1. Diccionario fijo ──────────────────────────────────────
        if ultima in AUTOCORRECCIONES:
            correccion = AUTOCORRECCIONES[ultima]
            col_fin = len(linea.rstrip())
            col_ini = col_fin - len(palabras[-1])
            widget.delete(f"{line_num}.{col_ini}", f"{line_num}.{col_fin}")
            widget.insert(f"{line_num}.{col_ini}", correccion)
            return

        # ── 2. pyspellchecker (si está disponible) ───────────────────
        spell = _inicializar_spell()
        if not spell:
            return
        # Solo corregir si la palabra está marcada como error
        # y si hay una única corrección clara (alta confianza)
        if ultima in spell:
            return  # palabra correcta, no tocar
        candidatos = spell.candidates(ultima)
        if not candidatos or len(candidatos) != 1:
            return  # sin sugerencia clara, no tocar
        correccion = candidatos.pop()
        # No corregir si la corrección es demasiado diferente (protección)
        if abs(len(correccion) - len(ultima)) > 3:
            return
        col_fin = len(linea.rstrip())
        col_ini = col_fin - len(palabras[-1])
        widget.delete(f"{line_num}.{col_ini}", f"{line_num}.{col_fin}")
        widget.insert(f"{line_num}.{col_ini}", correccion)

    except Exception as e:
        log_error("autocorregir_textbox", e)

class AppControl(ctk.CTk):

    C_BG       = "#0F0F12"
    C_SIDEBAR  = "#0D0D10"
    C_HEADER   = "#13131A"
    C_GOLD     = "#c9a84c"
    C_GOLD_L   = "#e8c96a"
    C_RED      = "#8b1a1a"
    C_RED_H    = "#a52020"
    C_CARD     = "#16161D"
    C_CARD_H   = "#1E1E2A"

    _PLANTILLA_CAJA_B64 = (
        "UEsDBBQACAgIADefvVwAAAAAAAAAAAAAAAAPAAAAeGwvd29ya2Jvb2sueG1sjVPbbtswDH3fV3hCXhPHzmVpEKfI0gYtsEvRdO1j"
        "IVt0rEaWDEnOZcP+fbQcp8lWFHuwJZIieUgeTi53ufA2oA1XMiJBp0s8kIliXK4i8uNh0R4Rz1gqGRVKQkT2YMjl9MNkq/Q6Vmrt"
        "ob80EcmsLca+b5IMcmo6qgCJllTpnFoU9co3hQbKTAZgc+GH3e7QzymXpI4w1v8TQ6UpT+BKJWUO0tZBNAhqEb3JeGHIdJJyAY91"
        "QR4tim80R9hzKhLiT4+w77QX02RdFgt8HZGUCgNYaKa23+MXSCxWRIUgHqMW5iovMEPMBbf75u1ZLGXRBfOhslI8ctiaV3slutA3"
        "SvOfSloqlolWQkTE6vKQFhFbnrxlWVYde6CxaZS7Jy6Z2kYEZ7U/uW/d9Ykzm+Ekh71Rv9HdAF9lNiKj4CIknqXxfdWxiAy66JZy"
        "baxL4qJQrGQDmK+SsCD/pCI3vOb0pOvsjXqhQYUUVbcMEzu+WLRsuOGxQMB6zNGgb1mvCvi3c3jiHL7j3H/LuXfi3HvHeeBKafAz"
        "SLkEVlHjXPLSUrpJHimRccbgVRSqmlGTEdtVQ3neCZl37jSX9nmGNCfeJkZaJMBKfaTX1LXqY2vWCset21Y/mPgnqadnEsLCRAnS"
        "lFvQjoSlxAEF1cQ0pF8Vw7gzbPbBfkR4kK9AWIoIO91uUNUOO/vFWHceFk4ovP+zdILHGuo1cxtHvFLziPz6NAyH89EwbIezoNcO"
        "gutB+3OvP2gvrhcLpNX8an6x+I3b56KO8ZvX8I3FpqzuIV3ukfi7ehNnDpKPr+q/Q+Y3+zL9A1BLBwjVhNJ7YgIAAJUEAABQSwME"
        "FAAICAgAN5+9XAAAAAAAAAAAAAAAABMAAAB4bC90aGVtZS90aGVtZTEueG1s3ZVNb9swDIbv+xWC7qviuAnSIE4xLAt2KLBDtt0Z"
        "mbbVSLIhqe3y76fITuKvocMwYOh8iUg9fEWKjL26/6EkeUZjRakTGt1MKEHNy1ToPKHfvm7fLyixDnQKstSY0CNaer9+t4KlK1Ah"
        "8eHaLiGhhXPVkjHLvRvsTVmh9ntZaRQ4b5qcpQZevKySbDqZzJkCoWkTb34nvswywXFT8ieF2tUiBiU4n7otRGUp0aB8jl8CSNfn"
        "JD9JPEXYk4NLs+Mh85p9EHuDrYD0EJ1+rMn3H6UhzyATOgkPZesVuwDSDbksPA3XAOlh+pretNYbcj29AADnvpTh2dEC4kncsC2o"
        "Xo7kEM/voMu39OMBD3GMPf34yt8O+IWne/q3V3424PndHb/cSQuql/MRfhpF2OEDVEihD6M3jmf6gmSl/DyKz2YRLPYNfqVYa3zq"
        "eO06w9SaIwWPpdl6IDTXz6gm7lhhBtxzH4wASUklHC+2oIQ8+hQp4QUYi84383Q0LBFaMRt8hO9PZAfavh7J7Z9Fsl7iSug3WsU1"
        "cdZuVGibahtCyp07SnywoUhbSpFuvTMYAbuMRVX4JQ2Kl53a6gT9cwU2LEvqrkVeEjqPZ6erg8q/aXxv/VJVaUKtzikBmfvPAXcm"
        "DHNlrNuALeoUwkl1h5RwaJr3k36byqx/OZhlyN0vPFfT79Uio7t/H2Zjme3z7f85v/3CWOdvywYf9rNn/RNQSwcI9rDxgh4CAADR"
        "CAAAUEsDBBQACAgIADefvVwAAAAAAAAAAAAAAAANAAAAeGwvc3R5bGVzLnhtbO1cXXObOBR931+hIZ192GkC+Ntb29nUHTr70uls"
        "05mdaTIZBWSbqZBYITd2f/1KyGDAxnEcu5EdyAPoSufqcLiSLhjSu5wFGPxALPIp6Rv2hWUARFzq+WTcN75eO+cdA0QcEg9iSlDf"
        "mKPIuBz81ov4HKMvE4Q4EB5I1DcmnId/mmbkTlAAowsaIiJqRpQFkIsiG5tRyBD0IgkKsFmzrJYZQJ8Ygx6ZBk7AI+DSKeF9o5ma"
        "gNr97QlurYYBlLsh9QSVj4ggBrFhrm3czDf+9ubNeW1oXd3egLO3Z2fWhWWVAFtF4LnTsaxbT2y//zel/N1boPaB2G5A0ToXW4nn"
        "9ornhtW9DUzP3ADq5EF3IHMmf6TncgfeFWpuzjfVXV7G1r/ugOzWXOg/6I0oWV4G2zaUZdCLfoIfEAuTUg0GSJWvmK+uwAgGPp4r"
        "Y9zGVMBTgnfy8CENQ8RCDDkCHymf+C54T7FXdFh7Hp9yeHdPdO5VBWdTJOv2xK6zBg0+QcbowxMUsg9zjv6eTjneyWHjY5wOm7qh"
        "DINeCDlHjDiiABbH1/NQjGIi5lLlJm73SOsxg3O71tweEFHse5LFeEgxZYCN7/uG4wwt+Sfd3BcqxOY4sf+Mz7S3eCfO8p4yT6wU"
        "yXk2jMQEPB+OKYH4a9g3RhBHyEhNH+gDSYyDHkYjLrph/ngi95yGkg3lnAbiIMFIIsrzbj2AeHUS13ciVpeku6JR9F00KSJF669m"
        "dXAia/se9NxsSNTF1o1nGDNuu4FZOVI1Xk98cSDCykUYf5H+/h2lsVWzhNvZaHX5J3FBZCkyJheHytOiAMMQzx0qncTDWxnex01y"
        "pivsj0mACg0/M8qRy+NsKDYPejBpCCaU+T+FazkNjBfZh0yeuO9KkzpdA3A04/9QDpUXwemBwfBaGNNr4xMv7ljURRPmk+/X1PHT"
        "aiFTmNIAmLrfkZeQnPiegGZamrNRQSlrqZO9q04LnkWhsuasUkl0HQ+ZWkWmhMzOY6siU5GpyFRkKjK7kGnUdVopG7ZWbBpasanp"
        "xKb7wmTMbPqukvlMHl9v7ZrHz0ar1LOEnsn92JL658i2vyt+1Ko1DqVaye3jk0VzRRvE9BKtWYXaDqq1lqrVsqrZW6v2pAcVmzVL"
        "wupJgaZ6OrBizaVi7ZI4exHF5EMyLUNMV8FWQ0wbyVqPz2WVZMc6kekomeZRpk2S0X48n60k2+YWQMeBqaNkzUqyrSTrHD7KTi/5"
        "Xy9aNZu97Gx2enF2PEuAjpJpnptpI9kvmM1Oemge6ub8pEXTfN18TZJVcVblZ0d0g655lG2Tna37afM1a7ZNmG2v2WuZz/Ybaa9F"
        "tf3G2gmPz1aJZjUdfqTT5UfNztrbgNzIrFfpWXmQdXTKNXQNsi30qt7Q2KRat1JtjwtANTYffUmjeq69bZDZx3+3eZg4Mxcv12Y+"
        "mUtftJXv2aZWID9h7Ruf5HfjOCPa/dTH3CeqZK4ChjQIYNLebuYA9VIA+GbdpqBWDtRaC5oyhog7TzHtHKaxCZPrq5PDtdfhPiMm"
        "L2AK6eYg6pPapZiisPy/BoP/AVBLBwgBJe2DlQQAABxBAABQSwMEFAAICAgAN5+9XAAAAAAAAAAAAAAAACMAAAB4bC93b3Jrc2hl"
        "ZXRzL19yZWxzL3NoZWV0MS54bWwucmVsc42PywrCMBBF935FmL1J60JEmnYjQrdSPyAk0zTYPEji6+/NRrHgwuXMvXOG03QPO5Mb"
        "xmS841DTCgg66ZVxmsN5OK530LWr5oSzyKWSJhMSKTcucZhyDnvGkpzQikR9QFeS0UcrchmjZkHIi9DINlW1ZfGbAe2CSXrFIfaq"
        "BjI8A/7D9uNoJB68vFp0+ccLpqK4F4+CFFFj5kDpe/cJa1qwwIoiWzi2L1BLBwjC1TGXqAAAABoBAABQSwMEFAAICAgAN5+9XAAA"
        "AAAAAAAAAAAAABgAAAB4bC93b3Jrc2hlZXRzL3NoZWV0MS54bWzFm11zmzwWx+/3U3h8tXsRG8SLgXH8TBPzNtNun9m0+8zsHTE4"
        "ZorBCyRp++lXQgiEjnCcjeP0IrX/OjpH/HSQj7C1/OPnPps8JWWVFvn1VJ0p00mSb4o4zR+up9+/eVfWdFLVUR5HWZEn19NfSTX9"
        "Y/W35XNR/qh2SVJPsIO8up7u6vrgzOfVZpfso2pWHJIct2yLch/V+G35MK8OZRLFTad9NkeKYs73UZpPqQenPMVHsd2mm2RdbB73"
        "SV5TJ2WSRTUefrVLDxXz9jM+yV9cRs/4Utl4uCGuaUvnT9WBv326KYuq2NazTbFvhwav0p7bg+v8WaL/z5Nq4Et9SslMIeZsvznl"
        "KvdR+ePxcIV9HzCp+zRL61/NBU9Xy8b/n+Vkm2Z1Un4pYjzJ2yirEtx2iB6Su6T+fmja62/Fn1i4ntblYzKdr5bztu9qGad4OsjA"
        "JmWyvZ5+Up1QV4lJY/HvNHmuuNeTalc8e3h8j1lUsWiN6Jdp/DnNk6oN0oj/Kp5viyzALHCa8g3/STA0JpTpww6P8HOyrTuXdXR/"
        "l2TJpk5ivt/XxzrDQe5+7e+LrHMQJ9voMavJEHC4omT6Ex7x9TQnODPssjiQELdJlpHrnE42xDbE/k19OvldFPu7TZRhSKqicO//"
        "2XQXVYLzc/SreGywtK3kzrovih9EIn4VMknNVRC+h4jche0oppMIq09JP5r+Pe06qf7bzkg/YcQx/5pNjddkDJ7qlgSm8Fca1zs8"
        "LrwuGLppLYwOE56UICHIcSuakYbfeDaY1PIvKOjPyVOS4Q7NgHgNR6DXNx8MYLXEUKvmL8GbRYeKTGDrdPNY1cW+HRmdol0ax0ku"
        "DdvE3Ec/8TDx/2ne/F/Vv8gUEdjUjabPaL6eNyRqQyJJSMx0cf6IWhtRk0XUZ7Z9/pB6G1KXczXM84c02pCG/CrfI6TZhjRlIbV3"
        "yZ5FG3Ihzx5knT+k1Ya0ZCHRTEfnD2m3IW1ZyMVM1ZuFiy4I9IM5qqPVsiyeJ2VzM9PAdO3oYpFFSAMjoKZskaKDBKMCl4bD42hd"
        "SHIzN86HgdtLxq90q1kPzxR7Q2J+okFpkhHhhgr4L3ZWYbOnlbKcPxFSwnDBQDlC7cp91pFqzcB0bmBqNzA6dGphdNdyKwpr6AMN"
        "fbjMgnXxRMGHPrShj0DsEnLCAKF+DKE9OzdBHYxcFwjqLTBikWOLLf7cjzo3N9rVjbmcb4dJQVHrImoqmFwwQ0DNLDrUouCLQiAK"
        "IScMyBoXTk4DoDUFtIaYnKKwhj4WAjFDTE5R8KEPS0hOsUtojCSneQyhdWZ+Jhi3LfAzj6ZmgMYS0xQxU2HRCa4oeKLgi0IgCiEn"
        "DCAujkBcnPEGHwS13pj8Yx+ro7NnwaVZmIYbaCIk9y21sHgnwgK/lsQR12+JibA8exITYR30JSbC6hVITIRbPpSYLOSfpfalZ8xu"
        "hmb3H/tUUJV+fWqVvjRYi53c1gT1t06raP29A5SgVbglqFUMcPuoyqXBkIhDMq3Co2ESxwb0c5kRR4dJHB4oBUziADFJQuhYofo+"
        "hFRASIWEVEhI7OcyI56QCgkBKWAST0gdJYQuTggBQggSQpCQ2M9lRjwhBAkBKWASTwiNEnprKf96QhogpEFCGiQk9nOhkccknhCQ"
        "AibxhLRRQkcr9XchpANCOiSkQ0JiPxcaeUziCQEpYBJPSB8l9NaK+/WEDEDIgIQMSEjs50Ijj0k8ISAFTOIJGaOEjhbU70LIBIRM"
        "SKiVTI5QK3E1MpMMDpEJEQEpYJLFITJHER0rl98H0QIgWkBEC3EVXoN+LjTymMQTAlLAJD6JFqOELl7bq7SKVXlEVEI8IgtmUWul"
        "cowsmEUWZASkgEl8FlmjjC5eTau0gEWIYwQLahVW1LCjC608tauhRza/qn3lq7Z8A+zD3sAmUGFNro4W5ejiRTlSQA62Ep+DzIrL"
        "QWbF5SBSQA4i5QW+SLnykTLCF/aGfJkNl79otKRHFy/pkcr4cltV4cHRTWuENI54K+kc8VYyOOKtxD3pQ+pLxFVMXB0jDnpLiKuQ"
        "+OgWAV18i4CQhLj4yIsZLTjiCOY4gsQRzHH0EnGEiaMx4qC3hDiCxEe3HOjiWw6kQeJIfErVGg1WFQ0S1+CqokHi2kvENUxcGyMO"
        "ekuIa5D46BYGXXwLg3QJcfE7m9ZoQFyHxHVIXIfE9ZeI65i4PkYc9JYQ1yHx0S0RuviWCBkS4kgkTo0Qv6oYkLgBVxUDEjdeIm5g"
        "4sYYcdBbQtyAxEe3WOjoFuv8X6ghupNB/ENrpIm8O6OeN5DWUHKh5DHJHuF99/3L3z3bwfPyjzHmJ3jwbccf9RCc4iGwnUDmYThb"
        "x3Z71gy907cjiG4cNFBl9V+0I/0dvmhvwyp8rojfv/ZGfa4AaQ0lF0oelHwoBVAKB9IQnf0x6GwJOkNEZ0N0QFpDyYWSByUfSgGU"
        "woE0/LWE8iHoWNgBOvGr6d6oQwelNZRcKHlQ8qEUQCkcSEN06segUyXoFiI6FaID0hpKLpQ8KPlQCqAUDqQhOvQx6JAEnbif7I16"
        "dEBaQ8mFkgclH0oBlMKBNESnfQw6TYJO3Bj2Rj06IK2h5ELJg5IPpQBK4UAaoju21bDPyWwY9mi9rb9cULy63tZoJarxv5bTxn4u"
        "d6w21c9emmomGxqYnbc+ZH/1UOjTbE078uuo3qbPaCCtoeRCyWPS4Cd6wr7TP8UoOMUoZEYGb4RGkuCtj+9fzd6C7DVxh9Ib9fCB"
        "tIaSCyWPScfhn2AUnGIUMiO4F9Te+i3Aq1HbEtRigd8b9aiBtIaSCyWPScdRn2AUnGIUMiOIWr/0A2tPpxXPYLzChsDXwZPoAErh"
        "QKJXNed+Db5Pyofm1EuFB/OY182TS06mx5JuNOe2mRhBX2uOJ9N9zQll+o3u3OoyP7rjyXRfd0KZfmM4t4bMj+F4Mt03nFCm35jO"
        "rSnzYzqeTPdNJ5Tpn5DpuEjeYjkhfcIBWmyH7KckLZrihLTsAC2qQ6phWQtyQvphCFrIZMhmA39wOeTzBbbgNd8h94Osj+WQZVHW"
        "Yjsu7TPvs2q1PJRpXn89NOcMJ7skIgckq+6WeOjPrYnKXdIXo0WZ/i7yOspuk7xOyv5U2lNS1umG16mbOT2D9yUqH1IcN2sOtykz"
        "1TYNtGD/rPbwm7SlLg5S/b6o8Z0tbdo1J+1Ik6GqlqoqSDMRUnT8AbotilreNO9OCz4eJofokJR36e+EHuvgDsQ1pwjZqbL2bXeO"
        "bDohLr6WTfS4eM6/7ZL8K2aD15wyxWiaY57X0yzKY+z0gMHdZ9Hmx6c8/muX1t3BxUlcRtwpwA2ewdtiTw6MVuQgXz6YivUhJdWx"
        "0k9Cr2yKQ0rmtElVisVrCEzidLvFE5XXXlpWfahO/hrH7lO/kK6WRRzTE4w4r7jX+CX1SOXuNR9stWxPqU5KJ8WpUYYxPc3XncFd"
        "/Q9QSwcIcQZ49h0KAADHOwAAUEsDBBQACAgIADefvVwAAAAAAAAAAAAAAAAYAAAAeGwvd29ya3NoZWV0cy9zaGVldDIueG1snVVN"
        "bxMxEL3zKyzf290NbWlREoRaAkiFIFKoxM1Zz2atej3GdpK2v56x9yNbyqHiZs9k37x5b8aZvrtvNNuB8wrNjBfHOWdgSpTKbGb8"
        "x83i6JwzH4SRQqOBGX8Az9/NX0336O58DRAYARg/43UI9m2W+bKGRvhjtGAoU6FrRKCr22TeOhAyfdTobJLnZ1kjlOEtwlv3Egys"
        "KlXCFZbbBkxoQRxoEYi+r5X1Pdq9fBGedGJPrfZ8RhSv2syAV5w8w2tU6dBjFY5LbDpqz7u8yC6e9HnvJv+HVJxSqzsVnZr0YE35"
        "ki4b4e629oiwLSm1VlqFh9Qwn08T/jfHKqUDuC8oyeRKaA+Us2IDKwg/bMqHG/xGgT6dzadZ9/F8KhX5EZkxB9WMvy9iOmV/Ktj7"
        "0Zn5GvcLIrfVwvdYKfjRKXmtDFA0uG0X/I77S9SfSAia0XHiF5BifcCpTU30rqEKA2QQ6xVoKAPIJ2WW26CpyuqhWaMeECRUYqtD"
        "5ED10PXxHVGecRPF1ISJNta4BK1Tk6yMv/1MBc5OOHtEbFal0CRRkeej+9f0+d/RKOa1eMBt0qXLxr1aI97FUMTNo0WpjSiuFXEH"
        "OxacCYru4MDmcG8/Zf73yI5s8GB87r1ZpHkhozslSIVbJUNNvOhVOD05O39zOshErnyCqDllJ8cx8Uh29KFObGyFvoYdaPogERrH"
        "qELbX/aEQMfnSgRBpK1TJixt2m9W0xjQTh7GZnMYmb8jNLe9hzU69YgmCH1Jjwa40UDQyxdU+TyRtcP/RbiNosI6DVaeOnVtk+2F"
        "rCAJOFtjCNikY51mNf7gtCjOiyKfvD6bTPKTN5xViOHfqWxYtq0lly24lXokqy/Iw9FEpSXsbemugxGcRYilS9Ul7s1NDWZJHZLs"
        "TlGD6ZWccYsuOKFoftZalHfvjbytVRj2mtGbOFqjkqbpEpv43Pq4COaJoFdWzfjrSK1X8hAp0aroTBq+VpVFEoBJVVWktgkL5fyh"
        "1BBeSvlhB+bwEKGU7RNAwzI607FFbMPDeVyMrsN/1fwPUEsHCEYQJTMSAwAA7wYAAFBLAwQUAAgICAA3n71cAAAAAAAAAAAAAAAA"
        "GAAAAHhsL3dvcmtzaGVldHMvc2hlZXQzLnhtbJ1VTW8TMRC98yss39vdDW1pURKEWgJIhSBSqMTNWc9mrXo9xnaStr+esfcjW8qh"
        "4mbPZN+8eW/Gmb67bzTbgfMKzYwXxzlnYEqUymxm/MfN4uicMx+EkUKjgRl/AM/fzV9N9+jufA0QGAEYP+N1CPZtlvmyhkb4Y7Rg"
        "KFOha0Sgq9tk3joQMn3U6GyS52dZI5ThLcJb9xIMrCpVwhWW2wZMaEEcaBGIvq+V9T3avXwRnnRiT632fEYUr9rMgFecPMNrVOnQ"
        "YxWOS2w6as+7vMgunvR57yb/h1ScUqs7FZ2a9GBN+ZIuG+HutvaIsC0ptVZahYfUMJ9PE/43xyqlA7gvKMnkSmgPlLNiAysIP2zK"
        "hxv8RoE+nc2nWffxfCoV+RGZMQfVjL8vYjplfyrY+9GZ+Rr3CyK31cL3WCn40Sl5rQxQNLhtF/yO+0vUn0gImtFx4heQYn3AqU1N"
        "9K6hCgNkEOsVaCgDyCdlltugqcrqoVmjHhAkVGKrQ+RA9dD18R1RnnETxdSEiTbWuAStU5OsjL/9TAXOTjh7RGxWpdAkUZHno/vX"
        "9Pnf0SjmtXjAbdKly8a9WiPexVDEzaNFqY0orhVxBzsWnAmK7uDA5nBvP2X+98iObPBgfO69WaR5IaM7JUiFWyVDTbzoVTg9OTt/"
        "czrIRK58gqg5ZSfHMfFIdvShTmxshb6GHWj6IBEax6hC21/2hEDH50oEQaStUyYsbdpvVtMY0E4exmZzGJm/IzS3vYc1OvWIJgh9"
        "SY8GuNFA0MsXVPk8kbXD/0W4jaLCOg1Wnjp1bZPthawgCThbYwjYpGOdZjX+4LQozosin7w+m0zykzecVYjh36lsWLatJZctuJV6"
        "JKsvyMPRRKUl7G3proMRnEWIpUvVJe7NTQ1mSR2S7E5Rg+mVnHGLLjihaH7WWpR37428rVUY9prRmzhao5Km6RKb+Nz6uAjmiaBX"
        "Vs3460itV/IQKdGq6EwavlaVRRKASVVVpLYJC+X8odQQXkr5YQfm8BChlO0TQMMyOtOxRWzDw3lcjK7Df9X8D1BLBwhGECUzEgMA"
        "AO8GAABQSwMEFAAICAgAN5+9XAAAAAAAAAAAAAAAABQAAAB4bC9zaGFyZWRTdHJpbmdzLnhtbJ1XTW8bNxC991cMhB5sQJHyVaMI"
        "bAcbWWrdOo5hKwF6pHZHMt1dUiG5Qpxfoxxz6Cm3HKU/1jfc1UcStGBySCztDsnhe2/ejI6fv6tKWrDz2pqTzqPeww6xyW2hzeyk"
        "83o8evBrh3xQplClNXzSuWffeX7607H3gbDU+JPObQjzZ/2+z2+5Ur5n52zwZmpdpQK+ulnfzx2rwt8yh6rsP3748KhfKW06lNva"
        "hJPO06MO1Ua/rXnQPHhy1Dk99vr0OB7yzM9VjrOxi2e34M7pCJvXpXLaUsF0zdoEnjnr5dtA3Ska3OpcHffD6XFftvmfrV5aE2SX"
        "kkbWFJZG+s4mLcxwp6TAkQYSSNLPrfFqUjIlLx3boEosNYXOQRCooeGU86AXaTn+xg5saiW4ZEWljfbBqVyvPxl6QIPs5vzyFQ2G"
        "l+Pr7IJeZtd0Nrygq4tsnP1Qemc2rys2QRWJyHB++6MYfifNN6oEuWqrFeVItZQnrT9jnzs9l2smxQ9sNXc9ulx9Tgq/cnbBXFiX"
        "tvnr83G6uJMiz998B+WJCBR6lnY4wJrUPmjhdTi8uaG/rkb0RufBOp1G7xWrO/ZJodc8dXrG8I60+N+tn3OB7ZOihzBLEYmqNKdi"
        "/3UZXcmb9Cp6BJnVLIUNP417SHlHX9yWi6dzEwUcYJJwEdBNBh/n7CodmBTMIWiHDSor/82dnSgUiqfF+kOpCwlVOMDX5Hi25yLY"
        "C9Z5oSfOxk2j7pWnkcpDLR8yuqdBl8Y6/5vD5vHm6TXnemLbIPwrsSC3zsXEC0EQGVwCnujsZ+uPEw2zvo8279YfC3xbLXWBOD2F"
        "ExRxOe6u4SueSkaavpcE4uMeXSCt0fkVcGngYJqoO0sGrXD92cjGOQM/Kq3/EqKg55Ze0IFE1ia2JC4RdUj3itDU4opK+wp/vKQH"
        "srRRAiosDAzVFRBGKmg+RglZ9kvuhu9ES75HZ7jYV/zgvACgwENzvKI6aDCmCppqn0NYRkvuIbpmJBGEDZTXxqZB86RHQ0PBSr7x"
        "7srLRTSYfwdEGh006mC3lUdM/BuoGqILnrBbf4iYBuTuQDwOQBXEvIsGsUKJWHfsihvEFr9Jv0ssX3PtnuGPsehvrSrlTLCvulTg"
        "aQ48EAwvjsKBeSKLvVKZOhGa9ANR8MF+l9lWzWEaVk8jVshQQJLTNnWw1Xr3Wz3b3aONqhtNZRukIEiZrXDfgMZVaEmqihKSs86r"
        "udS/lRu8wZzmKJuBBryNop6qMsQJYLduYxHNjZsa3uMJNQX8ALn4Q8EuFpTdJTdqhNWqGyQ4fltrL69MHPswn7Svwvqj6H2XL+Qn"
        "E0wzq8mZNa5UWkkCIjjjHGNdm98fAK5QacD/0qObrY2JtFptwolLGUm4C879+lNzkkJy5U7LeCLZopQ8487Wx05kJ402bXAtH23G"
        "GzV38VRcLWq8NuxXywNkNOWop3hqu+9qiY1Na4Jbc6QXh03dgFwrNeNWy5nygg0WR0M4mMfG1m3ObTQCNEVclfR2lEDIe4niPOrR"
        "eFvFta9VW097sxS0KB4M2mFU+CDpOxEuso8Htn0AA2yp30OLTb6r5aakV8uy5AVeeM3IWAAzHnMAiTPJZ/yWaAdSbdqRSrgWQBv7"
        "3dU3HWjZwkvAaslCbSH0uCZwsf5HkUxzznA4hLDkWlNtoimQyh1DrCp6y3/2xV2B752bhma2dRkXc9rf9UYU7qKdm/cqbc74OSnq"
        "1Z80qk3Utfz6yWpxxfeC3g+NGgD5e4f27eKm+WTSFKPbp60ejnZxffyKPP0XUEsHCHwr2Bw8BQAAgw4AAFBLAwQUAAgICAA3n71c"
        "AAAAAAAAAAAAAAAAIwAAAHhsL2RyYXdpbmdzL19yZWxzL2RyYXdpbmcxLnhtbC5yZWxzjY/NCsIwEITvPkXYu9nWg4g07UWEXqU+"
        "QEi3abD5IYmib2/AiwUPHnd25hum6Z52YQ+KyXgnoOYVMHLKj8ZpAdfhvD1A126aCy0yF0uaTUisZFwSMOccjohJzWRl4j6QK5/J"
        "RytzOaPGINVNasJdVe0xfjOgXTFZPwqI/VgDG16B/mH7aTKKTl7dLbn8owKNLd0FKKOmLIBztDQa+dFrHpwGLNtwNa59A1BLBwgV"
        "lSxSqQAAABMBAABQSwMEFAAICAgAN5+9XAAAAAAAAAAAAAAAABgAAAB4bC9kcmF3aW5ncy9kcmF3aW5nMS54bWydU8tu3DAMvPcr"
        "BN0b2W6ch7F2EGSRoEDR7qH9AEWmYwF6GJKydv6+pB9ZLNDDoiePZsghKdG7h8kadoQQtXc1z68yzsAp32r3VvM/v5+/3nEWk3St"
        "NN5BzT8g8ofmy25qQzXGfWCY72KFx5r3KQ2VEFH1YGW88gM4VDsfrEx4DG+iDXJEZ2tEkWU3Ig4BZBt7gLRfFL76yf9ws1K7Lf+i"
        "bnzXaQV7r94tuLSYBDAy4V3EXg+RN/OcafRPYMyjU70PDFqdHmPN8TqIXWO64O2ClDdNthMb3LhfXdfkeV5cnzSiZjn4sckXmuDG"
        "kX57e51ln9KcIc7rJX9B3W/3nzYXFi7vi/LmX5W3eoNWC3DHg1aHsFb8eTwEptua4yY5aXFlUE3vAVjBWQtR4dPw1WoOPuWRi1il"
        "M9NXo4dnbXAoOWMWKrCvgEXC9zYnt4UnPaYASfWbzymVTnEgS1lNXbD0xQ1gE679/C6cfRAscWwuSIUpMUVyVtzlSDKFAWVe5kuA"
        "OPkMIaYX8JYRwK5AJU68PP6IaQndQog2jo10QYSdp/aWGOPWrpc+xdk1K6NxS/cyyW22s71cOfonm79QSwcIvLc517wBAADWAwAA"
        "UEsDBBQACAgIADefvVwAAAAAAAAAAAAAAAAaAAAAeGwvX3JlbHMvd29ya2Jvb2sueG1sLnJlbHO9k0FuwjAQRfecwpp94yS0qKri"
        "sKmQ2AI9gOVM4ojEtuyhhdvXlKoECUVdRKys+fb8/2TNFMtj37FP9KG1RkCWpMDQKFu1phHwsVs9vcKynBUb7CTFJ0G3LrDYY4IA"
        "TeTeOA9KYy9DYh2aeFNb30uKpW+4k2ovG+R5mi64H3pAeePJ1pUAv64yYLuTw/9427puFb5bdejR0J0ITrEXo6H0DZKAn/IiZkk0"
        "A36fIZ+SIdCpw3CFuNRj8fMp47+s3weNSFeCPynCnY/Rv3h+MEw+BvPyYJj5GMxi0inR0mO1JR/XbjgsQ/kXZlbwm2UsvwFQSwcI"
        "KcAJbfAAAADDAwAAUEsDBBQACAgIADefvVwAAAAAAAAAAAAAAAATAAAAeGwvbWVkaWEvaW1hZ2UxLnBuZwHOJzHYiVBORw0KGgoA"
        "AAANSUhEUgAAAM8AAAB1CAQAAABD2X3HAAAACXBIWXMAAA7DAAAOwwHHb6hkAAAgAElEQVR4nO2dd5wdVfn/38/ce7dnN5uyyaZu"
        "KiGhplEDSK8iHYHQFMQGKHwFLCAtoIKg4hf5ASIKVsBCURRRfhJCKAk1hZTNlmR7r7fN8/tjzsyduXt3kyhb8Mezr2z2zp05c875"
        "POc5TzvnyHY+ppFL1nBX4GMaiD6GZ0TTx/CMaPqvgadCGzTZ52pCq7Q+w/WPCv3XwJOgk0a1A9fiWkuC14gNU53+c/pIwtOaYTx0"
        "oXRTrlu1VwGatEqriQNPYaffqzEdgmp+CBQe7gr8O9RIi4JSSCFZ4lwLIygWsJKFmk87CggwhmzzXLt2ESMJrOFkcoal7rtHH8nR"
        "4wgroZ1qtplxkIcDBmxiMwlAEJR6JhkerNVGerERXuYtIsNQ792njyQ803Blk/AECQBGe9easMB8Et5jgrneZeCD3/MJQkNU1/+M"
        "Rrxwi2sPISxCCCFxuClL2rXIfN9LnDCQ5XsmC3ckKS3MMVctc0WoZ7K5llAbJYliM0oYcTTi4UlKgwoCKOgEycUiiw6KcCDIplNz"
        "BUKogcQiG8wnYTvLAEioO6KiTGAKAL1a471nLXvp3BEH0IgXbmFWEkNRBOFFbVOAWShOd0+iFRsIBbo29aGKMQDEzXXhZxxNngA0"
        "eHdtZ4WnQIwk+gjAcyxvAYICLawFYJx0m2vzqKIHsALqszfe6GE0AL1grq3kECwgoQ5kymau50tMHXFj5yMAD5TIkXTigHEQ20gA"
        "YVqJA0IxG+hUsOjN+HSOUaC7AUfk5TADULrMHcJN5HDyiOyKEVinJDHt1lZt0k4FsCiS9wEQQuTQrWCRTxynuzsMMC7zu01yxF+O"
        "ue4q43XMJlsgoSlNrpZFFArY1GuTtmuvxnVk2K0jTjXo1R3giaYanSOQzb7exL+YDSwFZvEuuQgQp47ppJrSAmauAigxhqv7+Ud8"
        "imygnai5/zou4NNkAQ3a7dWjR8dRLMNtHY240aPye8RTBZx5BfaQVcYLEGE9SaBQJuFAmM8mAG9qF8K4c1WUEkKAbcB5kQ0sBqDd"
        "eRvKeyxntkDMB84GTqea4Xeljjh4cjmb5wCn62fwmgKEOIwunO6cQoMCTJFOBGUC2wAY5ZUhWDgAbaGUEBBTRYEHmE+pQLc6bxDO"
        "53JmSATY4T0f57PcwD4y/G6fEQcPTJWD2eSJt2Ia1AYmyzrz/UxWAxChHRAmo0SBQkl4ZTjNEt42PgNXz8vheLKAZjMW21DOJQy0"
        "e7ONcjyXco6MBLk/guBJatL00L4SpcX4zEaxlmoFiyOpMndGzbwxDkWZxjjaFLKwUYJTejklgG1E5FscxhIsbOJGgH6KKykRsGkE"
        "HIb4Eou52uh78WHWEEYIPEpC22khanS1JbyJOxOMZSsAo6XB2DPjaVeAMWbCL/CUagmUCV3kAUl1xtVq5jCWVKf3EGc/LKBX3Sfj"
        "vM2JjBaAhNbT5THNcNCww5OkTeu0XKtopZ0KHGW6VJbwrOn8MYyhUSHCnkY9nsqbAIyTOgBKaALAxlUJMH/VUQz0kACUJziQ0QIN"
        "5p57uZw9BNq0zlxZz5FcyrkSAtq0ihh1VLBNa0wUaahpBMBT4zMZI2w2gms/uYxncMZAAW9gA3PlHaJAiDoSgEUIUErZAmD8Bq2e"
        "OxSyKQC6sYBO9qZMQkAMAZr5FxcSwpmJBOjhcg7kq+QAndqM66VTevkVNcMA0LDDY/Emt3uflCLWGWdLsRzNq6ar57BZIcwi3kGB"
        "/alUgMmAUMBGXwkRIiCOoBtNRKAHEP7BsY7FowLU820+x3SBOnXtrGO4mjsoFujVBqM8CMJ9LOOvfWKuQ0HDDk+Yc+QO7meb8TDD"
        "aN43wep5MoY6FMGiiRgwXQ6kDSjgFRoVJko9oEZ8ZXkRUqe7hcmOdw2AB43v2hkV11HHuVgktNv4Fy7meK5glkBMa1BPTF7B85zD"
        "D5k8DD65YYcHwoyRM/gFeHpXEc1GRdifV8z4mUi9Qoixstm4OuuAsFEKcokDIVzlwIHIphALp5FJML5rB4xN7E+xQIepRStbOIl8"
        "sXD8Dq6AfIX3OIuzGDMsDtMRAA+EWCrf4A4vnql00qY2UCLHGDUA1hMH8ilDgMN4BRsoBIQZNCvGyeOSsoNShCQWUMnBTBToUoD7"
        "OZPPk4NNq5l3zuRKThYLaNJuXFZ5kK+xgutlqQxPdHVY4YnpDq1RG7CYJbfxMPcBDuc2sE5tYIEU8DigzOZtBdhH/gVE2IsWhTKS"
        "wGSa8PsNHNG2gclYdKsCT3AiIRLaCPTwFJ9jL4EdqsAOLuFwLicLm1ZtNyVs4Ks8wy84X7KxiOk2bRhyR+kwwWMT1+26nSg9bNYq"
        "BSiR27iIW43yHCKfDWpjcbQs559mJmhTm2yWYiNM4A2gSKqBUZQDeRI3HgQH4ncZC3QC8E/2A+pJAjfzGeZKhKjGgDhnAzdTLDaV"
        "2mJq+AKX0cNvOFLCJLVTq1E62KbNGh1CjIYFnqRu0yqiuMp0go2aAApkH/k2d3hGZi5bFMJMlwXUIIxlNQ0Ks+VVFKGCKBa5dDOa"
        "dYBFHEh6vutqioFehM0sZbJAFCHOes4njLIDQTiD8/ke00TZru7sdzd38iMeZr5AXCtpMLOZ0soOtg1Z3umwwKPyLPcinnakZLHN"
        "GH7T5B4eN+5JJWQU6MVSRRcwizUkCHMYCeAoKhVmUg8mpG0jRIxvAZoZDSRRXuQoInSpolzG55gqSVpVUb5FGdeyUKBG42Ye+jSr"
        "+CWfkikCbVpt5iFHK/wXy7mCqiEaQcMCjzAd5RYDkCOILKqNZVEkp/Njz+poJAlYHMDbKBaFdCuMl03YCFVALllA2HgGXFIUNfk7"
        "O9jEdKATQdjBfoSIaRsC/IMTGSMh4ho1sL5CFeeylwl4t4AHN2zm65Qzl7yh6CaGCZ4QJ8tdchHX8hePM4UQH+gOBYuFcjt38BgA"
        "xbyrrQplMoNqlFJeB3IZzzsIW4hRILMQZtKqKZeOk+k2hjyBEM9TxTxsuoEfcRyLBBw3zkmczoWESaqzDE35AddzF1dJgUC7VmH7"
        "ID+dz/BlHud7UjJEavYwqQYW2RwmD5HF1WzzREc2UTaqDcyQOzmU7wJQSB09wIHizFeTqVbYX2YRZQm1CmOkmQU04nqtHUpSikWv"
        "wossY6z0KtzG77mcHFpUUW5jGt+iQFq0EgXWs4y/83POliyiuk0bSY2cFSxjMc9wrRwmQ5fTM4yKtUWxXCL38jeu5AUvvpPFB9qr"
        "MFYOly9wKyBkUa5RLM6Qp3mHbD4gQYQF8i6FvAZk0U4RlUCEqCeIlOkI7cQYz5GEaEB5iQvZU5LaCrzCSu6hRDq0FYDfchnf5Lcc"
        "LiHadLuZGZUoX+ZQtvIg98o+Ek7LCRrsPhpyimm5btVqTQAhZsrN8lMSXMkWA1E2NTQqWOwtN3MHtSi5bNIYOVyKRTNlvKMQYiHd"
        "ROlUmEsO67HJR72kjybH6uF5jmBfEprkK3yWi4lQA3yF67ibedKtjSjKCh7ifj4re4pFjTYDjsh9hKMo4hv8ihMlH+jRZt2mlTo0"
        "EA05PDZNKEKcehOFyWKcnMIBPOg5+qHZRH5K5UyepBLIY7tCsSxiJdCADUygkmm0YVOA44rJBkJm/HQyCrD5gBmMIg68wYGUiBKn"
        "m9fZh4VYNAHCZp7jVA4iAnRoKiXrOX7K/lzKKYwTgF5tpBVI0jgkutuQRmyVmMnDUYQoVZrHOAlhMVWu5339EZV8m4lAhB3EdJaE"
        "OVom6gvUswSo1ikyWZbpRuayRWdKgYzSyaziKC2Ut7SBBHnSro2Egf/LL1kBJHiX6yiQ7bqa4zlYsqhT5Wwu5wxKZYcmiHE8Mb7O"
        "xZJPTFvoNuxzP79jIrdzKsUCENM64iaGC11s1gmDnpctQ7lwvkoTqG9ucIAqopCIAPRQpz+hkpvIQhGSTCZXIMafdB0XIOQzVuAZ"
        "nU8jWSySKM9qghKOkDX6M1ZQID3U62QJ06KtlEoOz+ka/kdCWsmJ/Ir9JamV3EKUH1MkDdpNlKM4npM5WSK0Gp+BsoarmM+hXMpU"
        "AcXWOuONUM8cUCCHSYMK0JDCs1L/xFZuYLTXRNdSCTHVrD6Is1bvYQHnGS4tZJyAzWv6EN8gSSf7SIL79FN0MpMCWas3cDg3SII4"
        "uRneGSdBLgnu0QZWiK07eIPv8jgzpV1bqOACPsM1jBKLHeoAEOUY8riKcyiSMNCljdgBthLgSe4BLuEGyR/EHhtSeHpo1zd5krUs"
        "5ggO8rjQ+R1iuumBTv0zDzCB28x3peQIbNTbuRmll/nSrndxPps5QRJUax4Td8rDdRpinJRrklO4nyNkm9r8mRXczPmSS1K3kwTe"
        "4ae8wZl8iVliAT3aSPqIX8UdtDCbM5jLQsbJYE7fQwqPQzGqdSUf8HcmcZVZyuGQokygQMCmTjdyP4s4C1DymSBQp3cgXEmCOVKt"
        "z/MS/0vBbgmXF/VRDuESqdUOHuFp7uVoCbNdowjdnEc7+3I1B0k20Kg9xAMhikd5jB7GcQrHsi8FQxBkGIZkriymSZEuYTJ/4FbO"
        "4Fgfd1rUgRaIRYmM0gt4iFIOBVoo0hwZJ6fqX9jCOGJMkGUaNnPWrtNEjuRA4prgAZ7gQg4gTKs6uQfX0MilHMRisoFm7cBVYhSh"
        "jvv4J4Wcyh4cRplkDYnSO8Sjx/Y1yqZT1/M8z5DD0ZxGvifqbCaRK2DToI/zMks5B6WAErHp1p+RSy7nSbC0XX0/WFTqrdRzIhdK"
        "LjXaSyPPcz+HcTX7SxjLpyIIsIafs5EuPsHJHEyJhL237v77d5eGFJ5a7UHIY7S3nhqSNGkTL/Jn4pzLTKYBjpgrYIJAgk36Dg9z"
        "BfuTZKZYxHlam7n0P5D5G/UJLmWcqG7H5n5+RRlf4ThGSUx7cDN0ElTza56liGOYy1FM9ZSApEbpoAuhaJCD3EMIT712BT4XU0DY"
        "a1y7buRZNvEel7LMLJkSiigWAar1MVZzEzkUMkmcMfDvk6OH9Wg9W7iIxXyVuZRKXBs85XkT97EGiyM5iQMpNSsVkiS0jRjusi1w"
        "NcvBoiGDp1lT+Wep9ihFFCFmkrWJUa5/41k6uJYyRiPAWPIIS4IP9EdMx+ZCpnwIHRLV7VxHNV/gkxSKrQ30ADGiPMwTjOIYTmMy"
        "ZeKsU7WJa7PP8nGtNkgynqJBA2iIVAObNsBpmnhNA2ijmxwdTVgEixzmSqFO5w98nUncyFQsmmhlMmHmyCV6N8186sOpkrRqM8s5"
        "nkKJapsB55c8xw5mcyInMEeysQCbXu019U9FlNzQRYgqRg3aHDREo6dF3yWfYp/FHQTJWcc2zpuTElToDv7I39mbr5MFZDNZoFM7"
        "GPOhOPRtYrRqiSS0jgTKWq4hzmL24BT28cZDm3Z4q/DcnRI0IAXWsYFjmCOZTOL/nIYInkb9MW9QRQKbyezLcYynCL+gc108wiiK"
        "zTrrJPW6iieoppivUcroD30irtY4a7mNBiZxGscxT7IIAV3aShw3hdfPREIHL7OS1+gBsillNuexcJBmoCGCx8YmSZt2s4MKyllP"
        "PdXkkM8CFjKZPQHwO3pyyaVQLGxidOkb/IV1LOSmD3lJ1Fr9PKM5jdkspFBC9GqULi9JxaUO6niJtWyjEyWP6cxnDjMpZDJjyRYL"
        "GSTxNgxeA0gSJ6Hd1LCVcrbSyEZ6mMAUJrEn+1FMatOVAorIEohRq53s8SFb6i1awUwKxKJLO+j1ZhZlHevYwftU0kkOo9iTucxg"
        "JlPIJ58sn/UzmDQs8LgUo1e7qKGVcsrZwno6KGQWc5jPPMZgmRyEbEaTLUmSga1ZPgxKkiREj8boMDFQZRMbeYt1VKPkMIO5zGQ0"
        "s5jGaPKM8BsqGjJ4ElpHmCyyCGN5u+OkKEkvXRqlli1sYhvlNNLBLA5gMeMpxWL8bvrXdo26tI4EnWzkRVbTBIxjFjOZyR6MZgL5"
        "5Es6UyTUJkkcmyjK+EH0vQ0ZPJWaBJ+2poQIkUUO2QiWZ/s4FKNLo7RSwQY200ol3dzCCYMAT5texfvkMZ0ZzGcGhYymgDxJOW5U"
        "bZQEMXqJkkzTPJUWFg2a3TNE8LRpU0D/AfCHtRzQHMCyySYMIiZLxiZJu7YyblDMvwTVGiaXQong+OQU1YSBIoadZgKk6u7W2qaY"
        "0YMUVhgieMq9herBsJam2RGpf04Kk0U22YTI2W3f9K6TTVSTRIkRJZhA4I9HBXW54B1bmE3ZoNRvCLwGca1FEXoH3MahiaTPIncS"
        "OixCZBHBQonovEECqFFbSJIwPza2WeHtglOSARaXlAJgFg1MHJTNL4fEqaOsYAPt/XCf0w1dGTWiENmMIot8TmXuIKmyUX5IDe10"
        "0O2Zon7K8/La/DOOA51SQIgsZnCTThsE9hkCeFSSeiBLCA/IX+EB8paV0KCBA2PkLO3IKLociptdETJTgl4gNEipicNq93xMO6MR"
        "sXjxY+qPPoZnRNPH8IxoGvJMnfRNiT66NBScPaTwdGoH0f8SgATIYcKgJiEOoeaWpFr99gMBCyJF7tXUhpWkeRX8nrvUM3il9W/l"
        "+z1+fu9E6nt/NBdfLdIdUu5TNjmDulvIEMGT1CrcRYquOzSPKHGSWFiEySZqjp/wQyYUeB3S7XNHetUnHyVuAgNhsoEeb4WP+7Rg"
        "0wmM8pxFPbhb87k1yjPbJ1nePiEOFBFyUZLEsIgQppeEqaVLvewxaGNoiOCpUMfZKCjZRHmeCtbRawSdIGQzjf2YwmQKfADZ3Gg2"
        "wsviTvLSHJK5PMc/qfdcMEKEAuZwEAtoZxQ93EozYDGPr2Jzp9kZzuaL3uaxzu8Iz/AUAhRyp0lXySHCev7OBlq98vOYwxSOZDxd"
        "pCBqZe4gJcIPydyT8MCBED38glVe8Avzfw8b2EQxY7ne55vLZxL1KJBklOF4t1Py+AO/N/e6IzNKlCbWs4AxnE4+E8yOBEtJAvuZ"
        "TWHhLQ6ly2fpxziU32KhlBAhiRKhi3U8QQ0uOzh5Bmt4i62cx1SfLyFJhc7/qLpEk7gnFSgR1vID410bz1LmUEQ7nWxgPY1AE+d6"
        "CRgANbxJGAFibGSuB5wQ527ewsLiQEopI592qlhHDa108io/J4oyCsEijwJsQhR72tbLVHAai73MNcjGwkIpQFFyeIFHcU4FCrEn"
        "hYwnyQ7W042yjutZxhXESeBk4m1jmg5GsHAI4GlUl+uzKOdewigHchKz6EJRJiMcRB6tfIETWUoMd4SM4hoiQDHNWHyHB3A33w/x"
        "E95FSHIzM4ib9dh7cSoR6rmKW+k29zr/0nvOYjs/5FA+Y076cdeGO/UM8yd+Z5jof1hIzLhKQ+RSxas8RZhVNPJZioxMmM6bHD4I"
        "fWfYye7nZ1dUYN3Js91e49/nO0SA/bmCEjpNMq0ACTqweJQzvc2/FYvf0EmS83iALCDEd43bVFDyEMDiFl7gA1rpJUqCOF0U8CiT"
        "AoBIwGGZ5PMoYPEKn/MJ0pSmqDxBCMXicWbTQRQbxSZBB0WcwJ0osJHbvE2WhFdNaq9L/35/+smMnorAcyndKIfxO9kwOKq1JsZI"
        "Go/mMl5CnpUjRHibbkLAxWa7yFTalJiIUEpvi6D8AWESJ9DMd/gKylZe4nB6AOViungfULM9hcsCFiGO4FwPeKergprVdB7gCySw"
        "SHAFNzGdhO9b5TWjZlxIu+96KpgwgTIqsGinxwO1kqimQoZJs9lMsEeVCBN3a2f5PhphEN+NdO1kibj2caW7gKynFzfd3Ok4N3U8"
        "mFoRFD1uQ3L4B2BzDN1Akans85Sb0rP5bKC2TmzV2Vjvb/yEXPziKtgqIcxVlJgy7yHk1cipibPPQS4l+MdU6u+k2R1bjZHt5Fr7"
        "g42a9peY37U079Z2SQaeGt43hQkpWXwfX6R+J5GMJB/w7QCvCsKfuIjr6VD/7oQ2+ebvFm/cpDQ3pzIR83eI+3gcYQbHAUKCWwCl"
        "ipuNQEmQx8PczFnsz0xKGEMOgm124HmDHw6Q8KQkmM93OQUb6OQSfkiRr0tLUJQOKnyd65oADntVmuv5uOO9MSDchKcyCLI1LKc8"
        "MFJ3RkZyzeApGr3JzRVua7iB0p34lrJlP21Js7bbuYtDucQsOO8hF0GIcQBrqUH5Fj9DjWBIkdLAX/g8bUAXqwCo4NNe2c5cY/N9"
        "rqQXJUQDU5mKYHlAJ4hxL5sR1rCOeb7uCo40J8HkNPblFixgLZ/34BSWGMvnlxyBGGM4JYhzeJkanHXjlvddV+CwwBCLaGEMQU/G"
        "g1zIHrt1qKCBp1RW8JJuZjb+kO1tzNtpblmYCbJMoz5w4DK+yUlmmYdFL1lEUISpXMcXiWBzMQdwHmPNGTwQooNVPE6cOm4kxhUA"
        "7MlskynjmLO/B+B11lNGNo38D+dyJIUkUZJYCFmIOZcnl1JfLdOdN86/ONN4kGtp9/kKBIhzNd8njHIZp3Mso0weRIgoq3iDNYRI"
        "cixn0O0BX+xbUgZwIDW4JrcL0nXMMyy7q+TN+1kcLmvVNvzgVHMSazhmp0XYpMBRhG4inM5YrxrTeIs5CBAljx9zHd0Iq3iZUZSR"
        "Sy89VHllfMBbbDAS/fo0QVDGXViEuJPHWcWPsPgtvyGXcZRSRBttbCZpcktXUOh72qmM5fvkdqvNA/zAnMrgirAk+/JN7sDG4ime"
        "pIgxjCNJDbUoFoLNeZxowAHhOj6RdrhZbeCT0zdlvMWE3fJ0+9SyLMpoTIv4N5LcadJqtwbTjV5ifwp9XqhCyVYXuiSjuYRH6EGx"
        "6ORdj8Mc0TWRT1LG3Qg2x5JMU1YXEcZJZlzDKkLYKBY9VFGBhW3KsbE4mTF0EzLNs8zU74qVbFNT18d2MSU8DThKA0CMvTiL1VQA"
        "QhutbAEsr/yDONG3Ofr7rOZzad2ugRHrjqAeEruViJzmc3tGF6S9BKYNqFp3aKNv3lHgMJ7kgMAQ7tQ/crCvzEJq2MJqKujAxiLM"
        "BOazjKkkiXETTYDNHlydBk+IK4kTRujhag6gl1d5lUp6zWYq2YynkGUsMUlbbdxGAkhSyHdJcgNdgM1MbqCblGfPIswXcbpUucec"
        "4ihkk+AV3qCSKHGEHKawgBnsR48Ry4oQ40gO5pHANNBg1nUHNTeATubthmqdBk+5Rn3HSoKymgOYOYC83KauJHfA2cDjPNxnmcfb"
        "+i6H+O5yDlCOmJGpJLwdBNRzfEKvVw9MnVLlJswpIhYRnNN6nHJsnz/Z8inM3eAruQd/lwHkeh3Z473N+T/knYOqxqfuzxnt5jgu"
        "4lz28RWnbNNgYCLFCu8xPXDvwJQGT5LndZ6vMAVe5Zx+k7xTR4m5dDiPcFSf19v8VX/Djb5mu6UHYzT4mgTp0ZZgYzPHi/yUOSs1"
        "VRKBdgbXv2WOCKXXYw1Xcia3UhAIKbSYHeJSJftr8B4n7PL4SZNbIaYFJk4B9qFW+ws51aa9vJ75HJDhPotjpVRvYCuz2cvoVMGO"
        "9S8P7O9zJtCC9wUh6wtP+l/9A5R6S6ZgXIJNPE0HRXyT5WnarU2rd7eQYAN7k7InhQVs0L13cfz0iffE+IfOTePONZyWMeAU0+DT"
        "jXyFL3NOv6/u1Hpe4R1q0+aUjyIVMoupHMyUNMli02E263NoJQ/xCEGW2MDRuzh++sz6WWlOQsdhEc94Jq4rpd1736XCZwr2pTyZ"
        "RrEupHW3LOeRSbmUUEhhH7GfVMeCcsfdiywFggJyPG26a2tRM0RLq7TDbL3lvsKmK8N0ppRrUJAcxrHc32ex0v9ftF1jpMZKKxfy"
        "R9Yxn6DQfYdP7RI8GWTWJNloCknJy40Z+L1TXQAdHf8VDueiD3154UeL4urmOTj67O1cRJlMCdyjwPxd3OwyAzwh9kYJTpnzzAod"
        "P7kLqsT83MWFLCQ90pGZlCRxjWlM4xk84jZbtUVj/UahnHXeHVqetg2MU3JC4xrTuMY10W8XDFTyrjzRHzWS2pcbOinnbCzmS7Wv"
        "RwWI8NIuJc1ntDinyzO6r3mJU2Q+a5gVwLJbbfw61LtM40AKJKo7AgpwSZpeo0S1hV5SOpco5FJMlrg32kArrep/Kl2Dc34/pcu9"
        "0hPaQTtJT4gogmouxeSkCZIerUlTrNM7Jcecm5WiCvVrcZm3Okqqe3C6AL18g0uZIpBFhHom4pdIC6nRiTtdlZrRARQhx5z0iWkE"
        "FHpxTADbl6ni/H6DvckTJ+7hXlfajOs9RT1aa1QKvyzuoYZO9XNmMNTgbvXiV3cV5yQrhxLaYM5RcMnpiB5q6UmLsbirXFNKuUvO"
        "pzid1BAc16lnlDhvZ1xK5rp5HHqWzextOngazYE7BajcBf21H//cYspxnfTOGJrNWl9LmrXTa5pz3685xzkMWb7vXX2T5dT7Su3S"
        "7VrndUqKGwXFppEKrdCt5iBzv+UVtEr8z7kM1KZV9HgCRLyOBLCpoVLbfLUPyZsej4t3p9+nAUmq2KypGfdp3xuP5gMyyc0mX52U"
        "RzjAWxRcKvOJ+VoO0MGbO51/+oFnjCz2XuRW2R9w6kiTpc/xCeYIQC73SCp8/T2WeUKgPbCbLQgNpKxrl85ks/nLz9upmqTb+5DQ"
        "Rm0OdAzU0JsGcJMvvJzLvuCDMOh+Sb09zErvmS8JXunXcWkGP2Rv4PClv7CIi3Gz3yymSWXAvFVm00LfuTNI/Xg7Q5TI73WR15Gg"
        "7MF6nS/OAcZ4zXb+eoh7PH9Yto+7czx/d9S3Nrucr9KExVjyaCdCFpdwDLCNWziWeQK1LKfXNC5JqTlZTjiKpPeeMi5Hge0+kfYe"
        "T/J3QpQQIkqYT3IB7ihJsN3zfljeGLycLb5OUELk8TXj+RDyqdFSAcfb7Y7MnIxe/IbATHY3D5vD090eHUe6Q2oBb+khAyrY/Tqj"
        "QywODGAhi7eJ6J7iDuKUm2UjM1gUeNrl41QJqQPDH+VBlrMPBzCGMDEaaOBfPMXpLGcWV5FDkvc4g4PZ0zTDtSSUoznJXHqYO2oA"
        "AAd0SURBVIVuHuRkWn0zxDd4iX24m6WMQYizg3/xNb7rdUoF43zn0js0nttMJgOmzi2sZC8TWAmxhpN83wl+tvRTTBO+8beSs1hI"
        "FjFfF+7BG0yFQBnddA6YHzdArGCKPKd7BzhiMavZg96ADgPCTXw9bT/09IZEvYFfy095hCN8e9KMZR4Hs0av5TiWUyoQ4iJRz58N"
        "bdpsyitkKnt4xX6fENvVeR88wFaeZLZvb6ixzOcEfZjPmLqUslqXSMrkFpQwM0g/7mUpW9VtW8ps76tI+KnOVyYcwiE0+USrQ1M9"
        "9cZl7Vm8zif6LXPARSoW4T6K5zS6tT1wRYAO5qY9644rl7pwQ26vcShLSN/HNsRcxnEse5rr2X0EiFuaX5vKJcubPZTHOI29Jajw"
        "hpgq+5uUeIBNPnXdeTKTe8lWl2uTGayTzMye8GopaXem66DBMtoG3E5gQHgOpRPXJ+AUOolVJs8sxUlPcDyzM7h8/LzW7lX9Ua7N"
        "GG8vkrs4Tcb3O9Azc27cO4q8gSV8kfw+DQrzSdlgagQVvO2V57DLviTp0tRPu9bqdo+9HqPYVwO/rhikNsX3rR+WoEc9KPQFYUFa"
        "jmGQBgx8F0p1nyrN9q44V//JT/h0misnqG8BPg4p6TPSUm8beG/oTB3T4zV/FRf1k7YSYQ6uuZjPpgC3CmfTSz111FFHPXU0eVYZ"
        "VPIMSzK0K53atcX3nZLSB1M95Wdy8V0J884A42cneQlLaA1Uy19BRzG9kYP7uEtTVXIpjmtKTvlQ95Vys02VCLP7vWu0b+zVeWsj"
        "1Pe7b0faXM55XOMdHOBSX4jUzDIuCSkjOmXlpPrDz7wKzPFmur60kxT48fK6hij0ik2PbVaxhIv7bCfR11Vimwop4wZ+YT+UHhbr"
        "++1+/X4Ltpf8UYF/HU56WC6l0FzDapbyTS72uV36Uw16A86nOr6UlqUTJOEcvohf1OXxHjP7SbjZ6QqFQtoYlaaHpSTsH1jEjAxV"
        "CP7vHFjpXJlIvJ9EvISGBxxXmb4Med8UBZxOQUpN7zUsSKvd055fw+IS77569uKz7N2H8TLVocP3jfA3aikbsFur+pQyhi4tzNj2"
        "ncKzH6/3w5dKnCd5oc/wz0RuyodwNDs08xPVRHVsv1umZh47+dKgERQoYG2a7eVS3FgkINRwnJHnbmmPschjl//DZeb6w0QoS4sQ"
        "Z65Y0pwq7IiqKA/xaW4ewNUptOkHTPa1RyllJYdqpqOadgpPgSzU9yj1dI6UkBH+zhnM6qcqwe4cRx35gJJPHZMzvDamNhE2Mipj"
        "XLY/Dsiigtmma/Znm5b1uTHJdlwrvZUyFqRNt2WsIN88VaE7mGRmshqm9FF4MtUidRynIvyC87mQgRcylsgaDcoiZTwrOT7DvbuQ"
        "slgkbd405p8BktzO8gETzVNCeay8iytvx/OB9vjkdVx7tFa3A0Ipr/WzIiI1yQZpvM/HrWwNuD6VdnMInzPxn8aZ7NOn1BBZ5meW"
        "NPAqmJq8Hiirb5sAkr59toQov+RC43sciA5hu689ijCGyYEAiku7lFG6lCaveimd/p8cz14D2Cl+hdxiGf/CdWrmUEu5Vmqt1uo2"
        "raLWyzsTpmS0A/p3p8yXZ6kkpXk1U67VWqu1WqXbvBRJgB+yN8d6OyoGszjdWp4o82gx7ytJCxukhFGKmtVvbD7MBczZyXoogFES"
        "C7xdEQp4OYMJvEvwjJF2UkPYpT9xcT+ha3+gwaUpMo2/0u7T+pP0GLvFvbeD9/gzz9HZByBXZ+rbgCzOZgfvBd4bo8fszZbyYn+P"
        "F1hBagIWwypBr0E2+8obpk5hpvJOoCYaYLkkvdoZAHgt5+3iatADvCVrKZAWUNen3bsEj8VU0h0WyhlMzXCvkjBeMDH5my7txdv8"
        "2tvQzm8XOSV38r9cwe38Ns3NnvJbaFqJDo2Vg/klbV7t/GtKnSe7eYc/coqX7eq3dYoI9kmIJSas5rzZdWq6rQIxqoSTvuxn2AsY"
        "k6FHMlGMEMHeBOjto33u4r4GW9XPJU4l67E5qI+86dUa/ycm+lw4bbqeGzmIC0l3jrzLCqpYymJOJMzcwCkJHdpo3io00c5hGcRH"
        "rd7FW1zJ3qTYyGlyE3ewmnyuZbl3zkGP1vra0cmCtBxP53Alt4wixgppuRYRJsk29b/Hac/bHLcLpyko5ZpZVD/GtwKXdxGem/Sh"
        "DFdv5+I+7+jUi83SKYce5MTAPU36F37H2jShMonDOZWFkpthdLToc3zN+3QQD2fckTfGWv0dL9GUxoFFHMTZzGaGD4JO/TJ/9T6d"
        "zZ0BdqjX81nn+/wQJwjcqA/7rl3JNfKg/ozqtFrsya934TQFm5/rNzJ+sxfP/zvwbNe6PteEqRmqkmSLdvruKevjALWJ0aCdtBHD"
        "2aQyjwkDHJSXoEWrzN8W+czod/JN0qmdNNJllsNHKGQcxX0yMpNs0zbv01jvUE6H4mzRbu+T24JKM4YdmkCpNGoz3QSpgBm7lP/Z"
        "aDaxSadRaXrfx5tVjmj6eLu9EU0fwzOi6WN4RjR9DM+Ipv8HYPRdxqd//uQAAAAASUVORK5CYIJQSwcIQKUaldMnAADOJwAAUEsD"
        "BBQACAgIADefvVwAAAAAAAAAAAAAAAALAAAAX3JlbHMvLnJlbHOtks9qwzAMh+99CqN747SFMUacXsqgtzK6B9BsJTGJ/2BrW/b2"
        "M2OwdZSwwY6Wf/r0IdTsZzeJF0rZBq9gU9UgyOtgrO8VPJ7v17ewb1fNA03IJZIHG7MoPT4rGJjjnZRZD+QwVyGSLz9dSA65PFMv"
        "I+oRe5Lbur6R6TsD2gumOBoF6Wg2IM5vkX7DDl1nNR2Cfnbk+cqIH4lCxtQTK5gn+RrS+BTCWBUoyOsu27+6mAUXR4wGGaUOidYx"
        "FUhiS/nLqnSfSjl/JJa8dv+5I5qZvCGzrIQxfhqtGnlxC+07UEsHCGu/dgTfAAAAQgIAAFBLAwQUAAgICAA3n71cAAAAAAAAAAAA"
        "AAAAEQAAAGRvY1Byb3BzL2NvcmUueG1sfVJNbxshEL33V6y4Y/YjdmO0JlIb5VRLab1Rq9wITBzaXUCA7fjfF9ZekjZRJA4z8948"
        "hje0V89DX+zBeWX0ClWzEhWghZFKb1forrvBl6jwgWvJe6NhhY7g0RX71ApLhXFw64wFFxT4IgppT4VdoacQLCXEiycYuJ9Fho7g"
        "o3EDDzF1W2K5+MO3QOqyXJABApc8cJIEsc2K6CwpRZa0O9ePAlIQ6GEAHTypZhV54QZwg3+3YUReMQcVjhbepU5gZj97lYmHw2F2"
        "aEZqnL8iv9bfNuNTsdLJKgGItedBqHDAA8giCtDTdRPys/l63d0gFjU+43jqi66a0/KSXizuW/JffxI8xcaxH0pwJ00i5VrCJXjh"
        "lA1xlWwE/ynEvOd6u4u+M9D4bjNScilttOc+rOPuHxXIL0e2AbdXQpmiA6GVMMX6+ntL3vKm1lundJq1Lus5rkpcLruqofWCzuv7"
        "3DeRskPDWehDi+oFLue4joJL2ixp1byyaBIY53CwV+kvs3K8Mafp+X738BtEOHmTkxgHFXo4lafwzf9mfwFQSwcIWq1uhZ0BAAAr"
        "AwAAUEsDBBQACAgIADefvVwAAAAAAAAAAAAAAAAQAAAAZG9jUHJvcHMvYXBwLnhtbJ2QwW7CMAyG73uKKuLaJkQdQygN2jTthLQd"
        "OrRblSUuZGqTqHFRefsF0IDzfLJ/W5/tX6ynvssOMETrXUXmBSMZOO2NdbuKfNZv+ZJkEZUzqvMOKnKESNbyQXwMPsCAFmKWCC5W"
        "ZI8YVpRGvYdexSK1Xeq0fugVpnLYUd+2VsOr12MPDilnbEFhQnAGTB6uQHIhrg74X6jx+nRf3NbHkHhS1NCHTiFIQW9p7VF1te1B"
        "siRfC/EcQme1wuSI3NjvAd7PKygvC148FXy2sW6cmq/lolmU2d1Ek374AY205Gz2MtrO5FzQe9yJvb2YLeePBUtxHvjTBL35Kn8B"
        "UEsHCF6WAY/7AAAAnAEAAFBLAwQUAAgICAA3n71cAAAAAAAAAAAAAAAAEwAAAFtDb250ZW50X1R5cGVzXS54bWzNVsluwjAQvfMV"
        "Ua4VNlCpqiqghy7HFqn0XLnxQFziRbbZ/r5jByiigQiBaC+JbM9bZjIap3u/kEUyA+uEVr20TVppAirTXKhxL30fPjdv0/t+oztc"
        "GnAJxirXS3PvzR2lLstBMke0AYUnI20l87i0Y2pYNmFjoJ1W64ZmWnlQvukDR9rvPsKITQufPC1wu9RFeJo8lHFBqpcyYwqRMY/H"
        "NJzSSpyFwh0AzhTfcddcOSOIjDEuF8Zd7VcwarwjIGTILOxXI74MVEPiAWJesdxWcEgGzPoXJjGALgo613byqfWEHC5GRU56NBIZ"
        "cJ1NJUKIMxYYdzmAlwWJbyKZUOss9+h7/JpQPtsne4g0NYLOLwtw5043ktYoh1JHgKMfoYVoXMSsyZlbqt7Bj/YZy7DhP9JH55/4"
        "uP4jHy5nFvibtzj/zt6a29w1Prhl8xC26s/V8pIdunGwrX1SNVZENbplwtvD8EIJS+CC0Tiq26Rm7FdRlMYvYRYrOrDaOLxZLRz/"
        "WdZ6Ad00SATWi8Mzc6OI1Cf3AYS7kgP/rd3o0vij0f8GUEsHCL++TSyiAQAAlwgAAFBLAQIUABQACAgIADefvVzVhNJ7YgIAAJUE"
        "AAAPAAAAAAAAAAAAAAAAAAAAAAB4bC93b3JrYm9vay54bWxQSwECFAAUAAgICAA3n71c9rDxgh4CAADRCAAAEwAAAAAAAAAAAAAA"
        "AACfAgAAeGwvdGhlbWUvdGhlbWUxLnhtbFBLAQIUABQACAgIADefvVwBJe2DlQQAABxBAAANAAAAAAAAAAAAAAAAAP4EAAB4bC9z"
        "dHlsZXMueG1sUEsBAhQAFAAICAgAN5+9XMLVMZeoAAAAGgEAACMAAAAAAAAAAAAAAAAAzgkAAHhsL3dvcmtzaGVldHMvX3JlbHMv"
        "c2hlZXQxLnhtbC5yZWxzUEsBAhQAFAAICAgAN5+9XHEGePYdCgAAxzsAABgAAAAAAAAAAAAAAAAAxwoAAHhsL3dvcmtzaGVldHMv"
        "c2hlZXQxLnhtbFBLAQIUABQACAgIADefvVxGECUzEgMAAO8GAAAYAAAAAAAAAAAAAAAAACoVAAB4bC93b3Jrc2hlZXRzL3NoZWV0"
        "Mi54bWxQSwECFAAUAAgICAA3n71cRhAlMxIDAADvBgAAGAAAAAAAAAAAAAAAAACCGAAAeGwvd29ya3NoZWV0cy9zaGVldDMueG1s"
        "UEsBAhQAFAAICAgAN5+9XHwr2Bw8BQAAgw4AABQAAAAAAAAAAAAAAAAA2hsAAHhsL3NoYXJlZFN0cmluZ3MueG1sUEsBAhQAFAAI"
        "CAgAN5+9XBWVLFKpAAAAEwEAACMAAAAAAAAAAAAAAAAAWCEAAHhsL2RyYXdpbmdzL19yZWxzL2RyYXdpbmcxLnhtbC5yZWxzUEsB"
        "AhQAFAAICAgAN5+9XLy3Ode8AQAA1gMAABgAAAAAAAAAAAAAAAAAUiIAAHhsL2RyYXdpbmdzL2RyYXdpbmcxLnhtbFBLAQIUABQA"
        "CAgIADefvVwpwAlt8AAAAMMDAAAaAAAAAAAAAAAAAAAAAFQkAAB4bC9fcmVscy93b3JrYm9vay54bWwucmVsc1BLAQIUABQACAgI"
        "ADefvVxApRqV0ycAAM4nAAATAAAAAAAAAAAAAAAAAIwlAAB4bC9tZWRpYS9pbWFnZTEucG5nUEsBAhQAFAAICAgAN5+9XGu/dgTf"
        "AAAAQgIAAAsAAAAAAAAAAAAAAAAAoE0AAF9yZWxzLy5yZWxzUEsBAhQAFAAICAgAN5+9XFqtboWdAQAAKwMAABEAAAAAAAAAAAAA"
        "AAAAuE4AAGRvY1Byb3BzL2NvcmUueG1sUEsBAhQAFAAICAgAN5+9XF6WAY/7AAAAnAEAABAAAAAAAAAAAAAAAAAAlFAAAGRvY1By"
        "b3BzL2FwcC54bWxQSwECFAAUAAgICAA3n71cv75NLKIBAACXCAAAEwAAAAAAAAAAAAAAAADNUQAAW0NvbnRlbnRfVHlwZXNdLnht"
        "bFBLBQYAAAAAEAAQADUEAACwUwAAAAA="
    )

    C_AMBER    = "#b87333"
    C_TEAL     = "#0d4f4f"
    C_PURPLE   = "#6366F1"
    C_NAVY     = "#1E2A45"
    C_TEXT     = "#E2E8F0"
    C_MUTED    = "#94A3B8"
    C_STATUS   = "#09090C"
    C_BORDER   = "#27272A"
    C_SUCCESS  = "#10B981"
    C_INFO     = "#3B82F6"

    # ── Spinner de carga ─────────────────────────────────────────────────
    def _spinner(self, mensaje="Procesando..."):
        self._spinner_running = True
        self._spinner_idx = 0
        self._spin_overlay = ctk.CTkFrame(self._content, fg_color="#0F0F12", corner_radius=0)
        self._spin_overlay.place(relx=0, rely=0, relwidth=1, relheight=1)
        f = ctk.CTkFrame(self._spin_overlay, fg_color="transparent")
        f.place(relx=0.5, rely=0.5, anchor="center")
        self._spin_lbl_ico = ctk.CTkLabel(f, text="⟳", font=("Arial", 52), text_color=self.C_PURPLE)
        self._spin_lbl_ico.pack(pady=(0, 14))
        ctk.CTkLabel(f, text=mensaje, font=("Arial", 16, "bold"), text_color=self.C_TEXT).pack()
        ctk.CTkLabel(f, text="Por favor esperá...", font=("Arial", 11), text_color=self.C_MUTED).pack(pady=(4,0))
        pb = ctk.CTkProgressBar(f, width=320, height=4, progress_color=self.C_PURPLE,
                                fg_color=self.C_CARD, mode="indeterminate", indeterminate_speed=1.5)
        pb.pack(pady=(20,0)); pb.start(); self._spin_pb = pb
        self.update(); self._spin_anim()

    def _spin_anim(self):
        if not getattr(self, '_spinner_running', False): return
        self._spin_lbl_ico.configure(text=["⟳","↻","↺","↻"][self._spinner_idx % 4])
        self._spinner_idx += 1
        self._spin_job = self.after(200, self._spin_anim)

    def _stop_spinner(self):
        self._spinner_running = False
        try:
            if hasattr(self, '_spin_job'): self.after_cancel(self._spin_job)
            if hasattr(self, '_spin_pb'): self._spin_pb.stop()
            if hasattr(self, '_spin_overlay') and self._spin_overlay.winfo_exists():
                self._spin_overlay.destroy()
        except Exception: pass
        self.update()

    @staticmethod
    def _modal(tipo, titulo, mensaje, parent=None):
        iconos  = {"info":"ℹ","warn":"⚠","error":"✖","ask":"❓"}
        colores = {"info":"#6366F1","warn":"#F59E0B","error":"#EF4444","ask":"#c9a84c"}
        win = ctk.CTkToplevel(parent)
        win.title(titulo); win.configure(fg_color="#13131A")
        win.resizable(False, False); win.grab_set(); win.attributes("-topmost", True)
        win.bind('<Escape>', lambda e: win.destroy())
        win.update_idletasks()
        sw = win.winfo_screenwidth(); sh = win.winfo_screenheight()
        win.geometry(f"420x200+{(sw-420)//2}+{(sh-200)//2}")
        color = colores.get(tipo, "#6366F1")
        ctk.CTkFrame(win, fg_color=color, height=3, corner_radius=0).pack(fill="x")
        f_body = ctk.CTkFrame(win, fg_color="transparent")
        f_body.pack(fill="both", expand=True, padx=20, pady=16)
        ctk.CTkLabel(f_body, text=iconos.get(tipo,"ℹ"), font=("Arial",28), text_color=color).pack(side="left", anchor="n", padx=(0,14))
        f_txt = ctk.CTkFrame(f_body, fg_color="transparent"); f_txt.pack(side="left", fill="both", expand=True)
        ctk.CTkLabel(f_txt, text=titulo, font=("Arial",13,"bold"), text_color="#E2E8F0", anchor="w").pack(anchor="w")
        ctk.CTkLabel(f_txt, text=mensaje, font=("Arial",11), text_color="#94A3B8", wraplength=300, justify="left", anchor="w").pack(anchor="w", pady=(4,0))
        resultado = [None]
        f_btns = ctk.CTkFrame(win, fg_color="transparent"); f_btns.pack(fill="x", padx=20, pady=(0,16))
        if tipo == "ask":
            ctk.CTkButton(f_btns, text="Cancelar", width=100, fg_color="#27272A", hover_color="#3F3F46",
                          command=lambda: [resultado.__setitem__(0,False), win.destroy()]).pack(side="right", padx=4)
            ctk.CTkButton(f_btns, text="Confirmar", width=110, fg_color=color,
                          command=lambda: [resultado.__setitem__(0,True), win.destroy()]).pack(side="right", padx=4)
        else:
            ctk.CTkButton(f_btns, text="Aceptar", width=100, fg_color=color, command=win.destroy).pack(side="right")
        win.wait_window(); return resultado[0]

    def __init__(self, usuario_actual="admin", rol_actual="admin", ver_estadisticas=False, ver_historial_uid=False):
        super().__init__()
        self.usuario_actual    = usuario_actual
        self.rol_actual        = rol_actual
        # Técnicos solo ven estadísticas si el admin lo habilitó explícitamente.
        # Admin y supervisor siempre las ven.
        self.ver_estadisticas  = (rol_actual in ("admin", "supervisor")) or ver_estadisticas
        self.ver_historial_uid = (rol_actual in ("admin", "supervisor")) or ver_historial_uid
        self.title("La Biblia del Técnico — Casino Victoria MDQ")
        self.geometry("1400x920")
        self.minsize(1100, 720)
        self.configure(fg_color=self.C_BG)

        self.lista_uids_maestro = []
        self.lote_maquinas      = []
        self.lote_pdf           = []
        self.uid_seleccionado_fs = None

        self.df_maestro = None

        self._plano_pdf_path    = None
        self._plano_img_base    = None
        self._plano_zoom_factor = 1.0
        self._plano_rotado_90   = False
        self._plano_markers     = {}

        self.cargar_lista_uids()
        cargar_subtipos_desde_db()

        self._main = ctk.CTkFrame(self, fg_color="transparent")
        self._main.pack(fill="both", expand=True)

        self._build_sidebar()
        self._build_content()
        self._build_statusbar()

        self._panels = {}

        # ── Overlay de carga mientras construye los paneles ──────────────
        overlay = ctk.CTkFrame(self, fg_color="#0d0d0d", corner_radius=0)
        overlay.place(relx=0, rely=0, relwidth=1, relheight=1)

        # Frame interior centrado verticalmente
        f_centro = ctk.CTkFrame(overlay, fg_color="transparent")
        f_centro.place(relx=0.5, rely=0.5, anchor="center")

        # Banner centrado
        banner_path = os.path.join(ruta_app(), "banner_inicio.png")
        _banner_overlay = _cargar_imagen_tk(banner_path, 700, 297)
        if _banner_overlay:
            ctk.CTkLabel(f_centro, image=_banner_overlay, text="",
                         fg_color="transparent").pack(pady=(0, 24))
        else:
            ctk.CTkLabel(f_centro, text="CASINO VICTORIA MDQ",
                         font=("Georgia", 22, "bold"),
                         text_color="#c9a84c").pack(pady=(0, 24))

        # Barra de progreso
        self._load_progress = ctk.CTkProgressBar(
            f_centro, width=500, height=10,
            progress_color="#c9a84c", fg_color="#1a1a1a")
        self._load_progress.pack()
        self._load_progress.set(0)

        self._load_lbl = ctk.CTkLabel(
            f_centro, text="Iniciando...",
            font=("Arial", 10), text_color="#555555")
        self._load_lbl.pack(pady=(8, 0))

        self.update()

        def _avanzar(pct, msg):
            self._load_progress.set(pct)
            self._load_lbl.configure(text=msg)
            self.update()

        # Construir paneles con progreso visible
        pasos = [
            (0.10, "Preparando interfaz..."),
            (0.25, "Cargando panel de informes..."),
            (0.40, "Cargando panel de FS..."),
            (0.55, "Cargando herramientas..."),
            (0.70, "Cargando Oráculo y estadísticas..."),
            (0.85, "Cargando módulos adicionales..."),
            (0.95, "Finalizando..."),
        ]
        self._build_pasos = iter(pasos)

        def _next_paso():
            try:
                pct, msg = next(self._build_pasos)
                _avanzar(pct, msg)
            except StopIteration:
                pass

        _next_paso()
        self._build_all_panels()   # ← la llamada real que tarda

        _avanzar(1.0, "¡Listo!")
        self.update()
        self.after(300, overlay.destroy)

        self._ir_a("dashboard")
        self._actualizar_combos_tecnicos()
        self._status_tick()

        # ═══════════════════════════════════════════════════════════════
        #   ATAJOS DE TECLADO GLOBALES
        # ═══════════════════════════════════════════════════════════════
        # Se registran a nivel ventana, funcionan desde cualquier panel.
        # Si en algún panel se pisan con un Entry/Text, el atajo igual
        # funciona en el resto.
        self._registrar_atajos()

    def _registrar_atajos(self):
        """Atajos de teclado globales. Se pueden cambiar acá fácil."""
        # Navegación rápida entre paneles (Ctrl + número)
        self.bind_all("<Control-Key-1>", lambda e: self._ir_a("dashboard"))
        self.bind_all("<Control-Key-2>", lambda e: self._ir_a("carga"))
        self.bind_all("<Control-Key-3>", lambda e: self._ir_a("historial"))
        self.bind_all("<Control-Key-4>", lambda e: self._ir_a("fs"))
        self.bind_all("<Control-Key-5>", lambda e: self._ir_a("plano"))

        # F5 = refrescar el panel actual
        self.bind_all("<F5>", lambda e: self._refrescar_panel_actual())

        # Ctrl+F = ir al campo de búsqueda según panel activo
        self.bind_all("<Control-f>", lambda e: self._foco_busqueda_panel_activo())

        # Ctrl+L = cerrar sesión (logout)
        self.bind_all("<Control-l>", lambda e: self._cerrar_sesion())

        # F1 = mostrar lista de atajos
        self.bind_all("<F1>", lambda e: self._mostrar_atajos())

    def _refrescar_panel_actual(self):
        """F5 — refresca el panel activo si tiene función de refrescar."""
        pid = getattr(self, "_panel_activo", None)
        # Mapeo: cada panel sabe cómo refrescarse
        try:
            if pid == "historial":
                self.actualizar_historial(reset_pagina=False)
            elif pid == "fs":
                self.actualizar_tabla_fs()
            elif pid == "reparadas":
                self.actualizar_reparadas()
            elif pid == "detalle_fs":
                self.actualizar_lista_detalle()
            elif pid == "auditoria" and hasattr(self, "actualizar_auditoria"):
                self.actualizar_auditoria(reset_pagina=False)
            elif pid == "historial_notas" and hasattr(self, "_cargar_historial_notas"):
                self._cargar_historial_notas()
            elif pid == "estadisticas" and hasattr(self, "actualizar_estadisticas"):
                self.actualizar_estadisticas()
            # Otros paneles no requieren refresh (son estáticos o se refrescan solos)
        except Exception:
            pass

    def _foco_busqueda_panel_activo(self):
        """Ctrl+F — pone el foco en el campo de búsqueda del panel activo."""
        pid = getattr(self, "_panel_activo", None)
        try:
            if pid == "historial" and hasattr(self, "busc_hist"):
                self.busc_hist.focus()
            elif pid == "auditoria" and hasattr(self, "aud_usuario"):
                self.aud_usuario.focus()
            elif pid == "carga" and hasattr(self, "ent_uid"):
                self.ent_uid.focus()
            elif pid == "fs" and hasattr(self, "fs_uid"):
                self.fs_uid.focus()
        except Exception:
            pass

    def _mostrar_atajos(self):
        """F1 — ventana con la lista de atajos disponibles."""
        win = Toplevel(self)
        win.title("Atajos de teclado")
        win.geometry("440x420")
        win.configure(bg="#1e1e1e")
        win.attributes('-topmost', True)
        win.grab_set()
        win.bind('<Escape>', lambda e: win.destroy())

        ctk.CTkLabel(win, text="⌨  Atajos de Teclado",
                     font=("Arial", 16, "bold"),
                     text_color="#c9a84c").pack(pady=(15, 5), padx=20)

        ctk.CTkLabel(win, text="Funcionan desde cualquier panel",
                     font=("Arial", 10), text_color="#aaaaaa").pack(pady=(0, 12))

        atajos = [
            ("Ctrl + 1",  "Ir al Inicio (Dashboard)"),
            ("Ctrl + 2",  "Ir a Cargar Informe"),
            ("Ctrl + 3",  "Ir al Historial"),
            ("Ctrl + 4",  "Ir a Fuera de Servicio"),
            ("Ctrl + 5",  "Ir al Plano"),
            ("Ctrl + F",  "Buscar en el panel actual"),
            ("Ctrl + L",  "Cerrar sesión"),
            ("F5",        "Refrescar panel actual"),
            ("F1",        "Ver esta ayuda"),
        ]

        cont = ctk.CTkFrame(win, fg_color="#2b2b2b")
        cont.pack(fill="both", expand=True, padx=20, pady=10)

        for tecla, accion in atajos:
            row = ctk.CTkFrame(cont, fg_color="transparent")
            row.pack(fill="x", padx=10, pady=4)
            ctk.CTkLabel(row, text=tecla, width=110,
                         font=("Consolas", 12, "bold"),
                         text_color="#c9a84c", anchor="w").pack(side="left", padx=5)
            ctk.CTkLabel(row, text=accion, anchor="w",
                         font=("Arial", 11), text_color="#cccccc"
                         ).pack(side="left", padx=5)

        ctk.CTkButton(win, text="Cerrar", width=120, fg_color="#555555",
                      command=win.destroy).pack(pady=15)

    def _build_sidebar(self):
        sb = ctk.CTkFrame(self._main, width=198, fg_color=self.C_SIDEBAR,
                          corner_radius=0)
        sb.pack(side="left", fill="y"); sb.pack_propagate(False)
        self._sb = sb

        f_top = ctk.CTkFrame(sb, fg_color="#0a0303", corner_radius=0)
        f_top.pack(fill="x")

        ruta = ruta_app()
        self._sb_banner_tk = _cargar_imagen_tk(
            os.path.join(ruta, "banner_victoria.png"), 198, 88)
        if self._sb_banner_tk:
            lbl = ctk.CTkLabel(f_top, image=self._sb_banner_tk,
                               text="", bg_color="#0a0303")
            lbl.pack(fill="x")

        col_rol = {"admin": self.C_RED, "supervisor": self.C_TEAL,
                   "tecnico": self.C_NAVY}
        ctk.CTkLabel(f_top,
                     text=f"  {self.usuario_actual}  [{self.rol_actual.upper()}]  ",
                     font=("Arial", 9, "bold"), text_color=self.C_GOLD,
                     fg_color=col_rol.get(self.rol_actual, "#333"),
                     corner_radius=4).pack(pady=(4, 10), padx=12)

        ctk.CTkButton(f_top, text="🚪 Cerrar Sesión", height=28,
                      fg_color="#8b1a1a", hover_color="#a52020",
                      font=("Arial", 10, "bold"),
                      command=self._cerrar_sesion).pack(pady=(0, 8), padx=12, fill="x")

        # ── SELECTOR DE CASINO (solo admin/supervisor) ─────────────────
        if self.rol_actual in ("admin", "supervisor"):
            ctk.CTkFrame(f_top, height=1, fg_color="#333").pack(fill="x", padx=8, pady=(0,4))
            ctk.CTkLabel(f_top, text="🏢 Casino activo:", font=("Arial", 9),
                         text_color="#888").pack(padx=12, anchor="w")
            # Cargar casinos
            try:
                conn_cas = get_db_connection(); c_cas = conn_cas.cursor()
                c_cas.execute("SELECT id, nombre FROM casinos WHERE activo=1 ORDER BY id")
                self._casinos_db = c_cas.fetchall(); conn_cas.close()
            except:
                self._casinos_db = [(1, "Casino Victoria MDQ")]
            self._casino_nombres_sb = [c[1] for c in self._casinos_db]
            self._casino_ids_sb = [c[0] for c in self._casinos_db]
            self._casino_actual_id = 1  # MDQ por defecto
            self._cmb_casino_sb = ctk.CTkOptionMenu(
                f_top,
                values=self._casino_nombres_sb,
                fg_color="#1a1a1a",
                button_color="#8b1a1a",
                dropdown_fg_color="#1a1a1a",
                text_color="#c9a84c",
                font=("Arial", 10),
                command=self._cambiar_casino_activo
            )
            self._cmb_casino_sb.set(self._casino_nombres_sb[0] if self._casino_nombres_sb else "Casino Victoria Mar del Plata")
            self._cmb_casino_sb.pack(padx=12, pady=(2,8), fill="x")
        else:
            # Para técnicos: cargar su casino automáticamente
            try:
                conn_cas = get_db_connection(); c_cas = conn_cas.cursor()
                if _USAR_POSTGRES:
                    c_cas.execute("SELECT casino_id FROM usuarios WHERE usuario=%s", (self.usuario_actual,))
                else:
                    c_cas.execute("SELECT casino_id FROM usuarios WHERE usuario=?", (self.usuario_actual,))
                row_cas = c_cas.fetchone(); conn_cas.close()
                self._casino_actual_id = row_cas[0] if row_cas and row_cas[0] else 1
            except:
                self._casino_actual_id = 1

        ctk.CTkFrame(sb, height=1, fg_color=self.C_GOLD).pack(fill="x", padx=8)

        self._nav_btns = {}
        nav = [
            ("dashboard",       "🏠", "Inicio"),
            ("carga",           "📋", "Cargar Informe"),
            ("historial",       "📊", "Historial Informes"),
            ("seguimiento",     "🔔", "Seguimiento"),
            ("fs",              "🚨", "FS Activas"),
            ("reparadas",       "📂", "Historial FS"),
            ("tareas_ver",      "📌", "Tareas Programadas"),
        ]
        if self.rol_actual in ("admin", "supervisor"):
            nav += [("tareas_admin", "📋", "Gestión de Tareas")]
        nav += [
            ("taller",          "🔧", "Taller"),
            ("detalle_fs",      "⚙",  "Detalle / Repuesto"),
            ("doc",             "📄", "Clear y Habilitación"),
            ("historial_notas", "📑", "Historial de Notas"),
            ("envio",           "✉",  "Envío de Informes"),
            ("pozos",           "💰", "Pozos Progresivos"),
            ("stock",           "📦", "Stock / Repuestos"),
            ("plano",           "🗺", "Plano"),
            ("oraculo",         "🔮", "Oráculo"),
            ("manuales",        "📚", "Manuales"),
        ]
        if self.ver_estadisticas:
            nav += [("estadisticas", "📈", "Estadísticas")]
        if self.ver_historial_uid:
            nav += [("historial_uid", "🔬", "Historial UID")]
        if self.rol_actual in ("admin", "supervisor"):
            nav += [("auditoria", "🔍", "Auditoría")]
        if self.rol_actual == "admin":
            nav += [("tecnicos","👷","Técnicos"), ("usuarios","👤","Usuarios")]
        if self.rol_actual in ("admin", "supervisor"):
            nav += [("pedidos", "🛒", "Pedidos de Repuestos"), ("caja_chica", "💵", "Caja Chica")]

        scr = ctk.CTkScrollableFrame(sb, fg_color="transparent",
                                      scrollbar_button_color=self.C_RED)
        scr.pack(fill="both", expand=True, padx=4, pady=6)

        # Grupos visuales para separar secciones del sidebar
        _grupos = {
            "dashboard":       None,           # sin separador antes
            "carga":           None,
            "historial":       None,
            "seguimiento":     "— Operaciones —",
            "fs":              None,
            "reparadas":       None,
            "taller":          None,
            "detalle_fs":      None,
            "doc":             "— Documentos —",
            "historial_notas": None,
            "envio":           None,
            "pozos":           "— Recursos —",
            "stock":           None,
            "plano":           "— Consulta —",
            "oraculo":         None,
            "manuales":        None,
            "estadisticas":    "— Gestión —",
            "auditoria":       None,
            "tecnicos":        "— Admin —",
            "usuarios":        None,
            "tareas_ver":      "— Tareas —",
            "tareas_admin":    None,
            "pedidos":         "— Admin —",
            "caja_chica":      None,
        }

        for pid, ic, txt in nav:
            sep_label = _grupos.get(pid)
            if sep_label:
                ctk.CTkLabel(scr, text=sep_label,
                             font=("Arial", 8, "bold"),
                             text_color="#555577",
                             anchor="center").pack(fill="x", padx=6, pady=(6, 1))

            btn = ctk.CTkButton(
                scr,
                text=f"  {ic}   {txt}",
                anchor="w",
                height=40,
                font=("Arial", 12, "bold"),
                fg_color="transparent",
                hover_color=self.C_CARD_H,
                text_color="#C8C8D8",
                corner_radius=6,
                border_width=0,
                command=lambda p=pid: self._ir_a(p))
            btn.pack(fill="x", pady=1)
            self._nav_btns[pid] = btn

        ctk.CTkLabel(sb, text="v2.0 · Casino Victoria MDQ",
                     font=("Arial", 10), text_color=self.C_MUTED
                     ).pack(side="bottom", pady=5)

    def _build_content(self):
        self._content = ctk.CTkFrame(self._main, fg_color=self.C_BG,
                                      corner_radius=0)
        self._content.pack(side="right", fill="both", expand=True)

    def _build_statusbar(self):
        sb = ctk.CTkFrame(self, height=32, fg_color=self.C_STATUS,
                          corner_radius=0)
        sb.pack(fill="x", side="bottom"); sb.pack_propagate(False)

        def sep():
            ctk.CTkFrame(sb, width=1, fg_color=self.C_MUTED
                         ).pack(side="left", fill="y", pady=4)

        self._lbl_turno = ctk.CTkLabel(sb, text="⏱ Turno: —",
            font=("Arial", 11, "bold"), text_color=self.C_GOLD)
        self._lbl_turno.pack(side="left", padx=14)
        sep()
        self._lbl_fs = ctk.CTkLabel(sb, text="🚨 FS: —",
            font=("Arial", 11), text_color="#ff6b6b")
        self._lbl_fs.pack(side="left", padx=14)
        sep()
        self._lbl_taller = ctk.CTkLabel(sb, text="🔧 Taller: —",
            font=("Arial", 11), text_color="#e67e22")
        self._lbl_taller.pack(side="left", padx=14)
        sep()
        self._lbl_inf = ctk.CTkLabel(sb, text="📋 Hoy: —",
            font=("Arial", 11), text_color=self.C_GOLD_L)
        self._lbl_inf.pack(side="left", padx=14)
        sep()
        self._lbl_srv = ctk.CTkLabel(sb, text="🟢 En Servicio: —",
            font=("Arial", 11), text_color="#6bff9e")
        self._lbl_srv.pack(side="left", padx=14)
        sep()
        # Indicador de seguimientos activos — clickeable para ir al panel
        self._lbl_seg = ctk.CTkLabel(sb, text="🔔 Seguimiento: —",
            font=("Arial", 11, "bold"), text_color="#888",
            cursor="hand2")
        self._lbl_seg.pack(side="left", padx=14)
        self._lbl_seg.bind("<Button-1>", lambda _: self._ir_a("seguimiento"))

        # Indicador de pedidos — solo visible para admin y supervisor
        if self.rol_actual in ("admin", "supervisor"):
            sep()
            self._lbl_ped = ctk.CTkLabel(sb, text="🛒 Pedidos: —",
                font=("Arial", 11, "bold"), text_color="#888",
                cursor="hand2")
            self._lbl_ped.pack(side="left", padx=14)
            self._lbl_ped.bind("<Button-1>", lambda _: self._ir_a("pedidos"))
        sep()
        self._lbl_tar = ctk.CTkLabel(sb, text="📌 Tareas: —",
            font=("Arial", 11, "bold"), text_color="#888",
            cursor="hand2")
        self._lbl_tar.pack(side="left", padx=14)
        self._lbl_tar.bind("<Button-1>", lambda _: self._ir_a("tareas_ver"))
        self._lbl_hora = ctk.CTkLabel(sb, text="",
            font=("Arial", 11, "bold"), text_color=self.C_MUTED)
        self._lbl_hora.pack(side="right", padx=14)

    def _status_tick(self):
        def _fetch():
            result = {}
            try:
                conn = get_db_connection(); c = conn.cursor()
                cond_c, params_c = casino_filter(getattr(self, '_casino_actual_id', 0))
                c.execute(f"SELECT COUNT(*) FROM fuera_servicio WHERE estado='Activo'{cond_c}", params_c)
                result['fs'] = c.fetchone()[0]
                try:
                    c.execute(f"SELECT COUNT(*) FROM maquinas_taller WHERE estado='Activo'{cond_c}", params_c)
                    result['taller'] = c.fetchone()[0]
                except Exception:
                    try:
                        c.execute(f"SELECT COUNT(*) FROM taller WHERE estado='En taller'{cond_c}", params_c)
                        result['taller'] = c.fetchone()[0]
                    except Exception:
                        result['taller'] = 0
                hoy = datetime.now().strftime("%d/%m/%Y")
                ph = "%s" if _USAR_POSTGRES else "?"
                c.execute(f"SELECT COUNT(*) FROM informes WHERE fecha={ph}{cond_c}", [hoy] + params_c)
                result['inf'] = c.fetchone()[0]
                c.execute(f"SELECT COUNT(*) FROM seguimientos WHERE estado='activo'{cond_c}", params_c)
                result['seg'] = c.fetchone()[0]
                try:
                    if _USAR_POSTGRES:
                        c.execute(f"""SELECT COUNT(*) FROM seguimientos
                                     WHERE estado='activo'
                                     AND fecha_iso != ''
                                     AND fecha_iso IS NOT NULL
                                     AND (CURRENT_DATE - fecha_iso::DATE) >= 3{cond_c}""", params_c)
                    else:
                        c.execute(f"""SELECT COUNT(*) FROM seguimientos
                                     WHERE estado='activo'
                                     AND julianday('now') - julianday(fecha_iso) >= 3{cond_c}""", params_c)
                    result['seg_urgentes'] = c.fetchone()[0]
                except Exception:
                    result['seg_urgentes'] = 0
                conn.close()

                if self.rol_actual in ("admin", "supervisor"):
                    try:
                        conn2 = get_db_connection(); c2 = conn2.cursor()
                        c2.execute("SELECT COUNT(*) FROM pedidos_repuestos WHERE estado NOT IN ('Instalado','Rechazado')")
                        result['n_ped'] = c2.fetchone()[0]
                        c2.execute("SELECT COUNT(*) FROM pedidos_repuestos WHERE estado='Enviado a Victoria'")
                        result['n_victoria'] = c2.fetchone()[0]
                        conn2.close()
                    except Exception:
                        try:
                            conn2 = get_db_connection(); c2 = conn2.cursor()
                            c2.execute("SELECT COUNT(*) FROM pedidos WHERE estado NOT IN ('Instalado','Rechazado')")
                            result['n_ped'] = c2.fetchone()[0]
                            c2.execute("SELECT COUNT(*) FROM pedidos WHERE estado='Enviado a Victoria'")
                            result['n_victoria'] = c2.fetchone()[0]
                            conn2.close()
                        except Exception:
                            result['n_ped'] = 0; result['n_victoria'] = 0

                try:
                    conn3 = get_db_connection(); c3 = conn3.cursor()
                    c3.execute("SELECT COUNT(*) FROM tareas_programadas WHERE estado='Pendiente'")
                    result['n_pend'] = c3.fetchone()[0]
                    c3.execute("SELECT COUNT(*) FROM tareas_programadas WHERE estado='En curso'")
                    result['n_curso'] = c3.fetchone()[0]
                    conn3.close()
                except Exception:
                    result['n_pend'] = 0; result['n_curso'] = 0
            except Exception as e:
                log_error("_status_tick_fetch", e)
            return result

        def _apply(result):
            try:
                fs = result.get('fs', 0)
                taller = result.get('taller', 0)
                inf = result.get('inf', 0)
                seg = result.get('seg', 0)
                seg_urgentes = result.get('seg_urgentes', 0)
                total = len(self.lista_uids_maestro)
                en_srv = max(0, total - fs - taller)
                t = datetime.now().hour * 60 + datetime.now().minute
                turno, tc = (("Mañana","#f1c40f") if 360<=t<840
                             else ("Tarde","#f97316") if 840<=t<1320
                             else ("Noche","#3b82f6"))

                turno_anterior = getattr(self, "_turno_ultimo", None)
                self._turno_ultimo = turno
                if turno_anterior is not None and turno != turno_anterior and seg > 0:
                    self._notificar_cambio_turno(turno, seg, seg_urgentes)

                self._lbl_turno.configure(text=f"⏱ {turno}", text_color=tc)
                self._lbl_fs.configure(text=f"🚨 FS: {fs}",
                    text_color="#ff4444" if fs>0 else "#6bff9e")
                self._lbl_taller.configure(text=f"🔧 Taller: {taller}",
                    text_color="#e67e22" if taller>0 else "#888888")
                self._lbl_inf.configure(text=f"📋 Hoy: {inf}")
                self._lbl_srv.configure(
                    text=f"🟢 En Servicio: {en_srv}" if total>0 else "🟢 En Servicio: —")
                if seg_urgentes > 0:
                    self._lbl_seg.configure(
                        text=f"🔴 Seguimiento: {seg} ({seg_urgentes} urgentes)",
                        text_color="#e74c3c")
                elif seg > 0:
                    self._lbl_seg.configure(
                        text=f"🔔 Seguimiento: {seg}",
                        text_color="#f39c12")
                else:
                    self._lbl_seg.configure(
                        text="🔔 Seguimiento: —",
                        text_color="#888")

                if self.rol_actual in ("admin", "supervisor") and hasattr(self, "_lbl_ped"):
                    n_ped = result.get('n_ped', 0)
                    n_victoria = result.get('n_victoria', 0)
                    if n_victoria > 0:
                        self._lbl_ped.configure(
                            text=f"🛒 Pedidos: {n_ped} ({n_victoria} en Victoria)",
                            text_color="#f39c12")
                    elif n_ped > 0:
                        self._lbl_ped.configure(
                            text=f"🛒 Pedidos: {n_ped}",
                            text_color=self.C_GOLD)
                    else:
                        self._lbl_ped.configure(text="🛒 Pedidos: —", text_color="#888")

                if hasattr(self, "_lbl_tar"):
                    n_pend = result.get('n_pend', 0)
                    n_curso = result.get('n_curso', 0)
                    if n_pend > 0:
                        self._lbl_tar.configure(text=f"📌 {n_pend} pend. | {n_curso} en curso", text_color="#f1c40f")
                    elif n_curso > 0:
                        self._lbl_tar.configure(text=f"📌 {n_curso} en curso", text_color="#3498db")
                    else:
                        self._lbl_tar.configure(text="📌 Tareas: —", text_color="#888")

                self._lbl_hora.configure(
                    text=datetime.now().strftime("%H:%M  |  %d/%m/%Y"))
            except Exception as e:
                log_error("_status_tick_apply", e)
            self._status_after_id = self.after(30000, self._status_tick)

        def _run():
            result = _fetch()
            try:
                self.after(0, lambda: _apply(result))
            except Exception:
                pass

        threading.Thread(target=_run, daemon=True).start()

    def _notificar_cambio_turno(self, turno_nuevo, n_seg, n_urgentes):
        """Popup de alerta al detectar cambio de turno con seguimientos activos."""
        try:
            popup = ctk.CTkToplevel(self)
            popup.title("🔔 Alerta de Seguimiento — Cambio de Turno")
            popup.geometry("480x300")
            popup.resizable(False, False)
            popup.attributes("-topmost", True)
            popup.configure(fg_color=self.C_BG)
            x = (popup.winfo_screenwidth()  - 480) // 2
            y = (popup.winfo_screenheight() - 300) // 2
            popup.geometry(f"480x300+{x}+{y}")

            color = "#e74c3c" if n_urgentes > 0 else "#f39c12"

            ctk.CTkLabel(popup,
                         text=f"🔔  Cambio de Turno — {turno_nuevo}",
                         font=("Arial", 15, "bold"),
                         text_color=color).pack(pady=(20, 8))

            msg = f"Hay {n_seg} máquina(s) en seguimiento activo."
            if n_urgentes > 0:
                msg += f"\n⚠  {n_urgentes} de ellas llevan más de 3 días sin cerrar."
            ctk.CTkLabel(popup, text=msg,
                         font=("Arial", 12),
                         text_color=self.C_WHITE if hasattr(self,"C_WHITE") else "#FFFFFF",
                         justify="center").pack(pady=8, padx=20)

            ctk.CTkLabel(popup,
                         text="Revisalas antes de arrancar el turno.",
                         font=("Arial", 11),
                         text_color=self.C_MUTED).pack(pady=4)

            f_btns = ctk.CTkFrame(popup, fg_color="transparent")
            f_btns.pack(pady=20, padx=20, fill="x")

            ctk.CTkButton(f_btns,
                          text="📋  Ver Seguimientos",
                          height=40, font=("Arial", 12, "bold"),
                          fg_color=color, hover_color="#c0392b" if n_urgentes else "#d35400",
                          command=lambda: [popup.destroy(), self._ir_a("seguimiento")]
                          ).pack(side="left", fill="x", expand=True, padx=(0, 6))

            ctk.CTkButton(f_btns,
                          text="Cerrar",
                          height=40, font=("Arial", 11),
                          fg_color="#333", hover_color="#444",
                          command=popup.destroy
                          ).pack(side="left", width=90)
        except Exception as e:
            log_error("_notificar_cambio_turno", e)

    def _cambiar_casino_activo(self, nombre_casino):
        """Cambia el casino activo — cambia la BD que usa get_db_connection()."""
        mapa = {
            "Casino Victoria Mar del Plata": "MDQ",
            "Casino Pinamar": "PNM",
            "Casino Monte Hermoso": "MTH",
        }
        codigo = mapa.get(nombre_casino, "MDQ")
        set_casino_activo(codigo)

        if hasattr(self, '_casino_nombres_sb') and nombre_casino in self._casino_nombres_sb:
            idx = self._casino_nombres_sb.index(nombre_casino)
            self._casino_actual_id = self._casino_ids_sb[idx]

        # Actualizar título del header
        nombres_titulo = {
            "MDQ": "Casino Victoria — Mar del Plata",
            "PNM": "Casino Victoria — Pinamar",
            "MTH": "Casino Victoria — Monte Hermoso",
        }
        if hasattr(self, '_lbl_titulo_casino'):
            self._lbl_titulo_casino.configure(
                text=nombres_titulo.get(codigo, "Casino Victoria — Servicio Técnico"))

        # Cancelar tick anterior y lanzar uno nuevo
        if hasattr(self, '_status_after_id'):
            try: self.after_cancel(self._status_after_id)
            except: pass
        self.after(100, self._status_tick)

        # Recargar maestro del casino activo
        self.cargar_lista_uids()

        # Recargar plano del casino activo
        if hasattr(self, '_canvas_plano'):
            ruta = ruta_app()
            carpeta_planos = os.path.join(ruta, "planos")
            os.makedirs(carpeta_planos, exist_ok=True)
            
            sufijo = {"MDQ": "", "PNM": "_PNM", "MTH": "_MTH"}.get(codigo, "")
            plano_cargado = False
            
            # Buscar en carpeta planos/ primero
            for ext in [".pdf", ".png", ".jpg", ".jpeg"]:
                cand = os.path.join(carpeta_planos, f"plano_casino{sufijo}{ext}")
                if os.path.exists(cand):
                    self._mostrar_plano(cand)
                    plano_cargado = True
                    break
            
            # Si no está en planos/, buscar en raíz (fallback)
            if not plano_cargado:
                for ext in [".pdf", ".png", ".jpg", ".jpeg"]:
                    cand = os.path.join(ruta, f"plano_casino{sufijo}{ext}")
                    if os.path.exists(cand):
                        self._mostrar_plano(cand)
                        plano_cargado = True
                        break
            
            # Si aún no hay plano, limpiar canvas
            if not plano_cargado:
                self._plano_img_base    = None
                self._plano_img_tk      = None
                self._plano_markers     = {}
                self._plano_zoom_factor = 1.0
                self._plano_pan_x       = 0
                self._plano_pan_y       = 0
                self._plano_pdf_path    = None
                self._canvas_plano.delete("all")
                if hasattr(self, 'lbl_plano_info'):
                    self.lbl_plano_info.configure(text="Sin plano cargado")

        # Refrescar panel actual
        try:
            self._refrescar_panel_actual()
        except:
            pass

    def _cerrar_sesion(self):
        if messagebox.askyesno("Cerrar Sesión", "¿Seguro que querés cerrar sesión?"):
            cerrar_sesion_db(self.usuario_actual)
            registrar_auditoria(self.usuario_actual, self.rol_actual,
                                "Sesión", "Logout", "Cierre manual de sesión")
            self.destroy()
            usuario, rol, ver_est, ver_hist, timeout_min, casino_codigo = mostrar_login()
            if usuario:
                nueva_app = AppControl(usuario, rol, ver_est, ver_hist)
                nueva_app._timeout_minutos = timeout_min
                nueva_app._ultimo_actividad = datetime.now()
                nueva_app._casino_codigo_actual = casino_codigo
                nueva_app.mainloop()

    def _build_all_panels(self):
        # Paneles diferidos: se inicializan la primera vez que el usuario los abre
        # Esto evita el límite de menús de Windows y acelera el arranque
        self._panels_inicializados = set()

        secs = ["dashboard","carga","fs","taller","reparadas","detalle_fs",
                "doc","historial_notas","historial","plano","manuales","oraculo","envio","pozos",
                "stock","seguimiento","pedidos"]
        if self.ver_estadisticas:
            secs += ["estadisticas"]
        if self.ver_historial_uid:
            secs += ["historial_uid"]
        if self.rol_actual in ("admin", "supervisor"):
            secs += ["auditoria"]
        if self.rol_actual == "admin":
            secs += ["tecnicos","usuarios"]
        secs += ["tareas_ver"]
        if self.rol_actual in ("admin", "supervisor"):
            secs += ["tareas_admin", "caja_chica"]

        for pid in secs:
            f = ctk.CTkFrame(self._content, fg_color=self.C_BG, corner_radius=0)
            self._panels[pid] = f

        # Aliases necesarios para referencias cruzadas
        self.tab_carga           = self._panels["carga"]
        self.tab_fs              = self._panels["fs"]
        self.tab_taller          = self._panels["taller"]
        self.tab_reparadas       = self._panels["reparadas"]
        self.tab_detalle_fs      = self._panels["detalle_fs"]
        self.tab_doc             = self._panels["doc"]
        self.tab_historial_notas = self._panels["historial_notas"]
        self.tab_historial       = self._panels["historial"]
        self.tab_plano           = self._panels["plano"]
        self.tab_manuales        = self._panels["manuales"]
        self.tab_oraculo         = self._panels["oraculo"]
        self.tab_pozos           = self._panels["pozos"]
        if self.ver_estadisticas:
            self.tab_estadisticas = self._panels["estadisticas"]
        if self.rol_actual in ("admin", "supervisor"):
            self.tab_auditoria    = self._panels["auditoria"]
        if self.rol_actual == "admin":
            self.tab_tecnicos = self._panels["tecnicos"]
            self.tab_usuarios = self._panels["usuarios"]
        self.tab_tareas_ver = self._panels["tareas_ver"]
        if self.rol_actual in ("admin", "supervisor"):
            self.tab_tareas_admin = self._panels["tareas_admin"]
            self.tab_caja_chica   = self._panels["caja_chica"]

        # Inicializar SOLO los paneles críticos que se usan al arrancar
        # Los demás se inicializan en _ir_a() la primera vez que se abren
        self._setup_dashboard()
        self.setup_carga()
        self.setup_fs()
        self.setup_taller()
        self.setup_reparadas()
        self.setup_documentacion()
        self._panel_envio = PanelEnvioInformes(self._panels["envio"], self)

        # Marcar como inicializados los que ya están listos
        for pid in ["dashboard","carga","fs","taller","reparadas","doc","envio"]:
            self._panels_inicializados.add(pid)

    def _ir_a(self, pid):
        for f in self._panels.values(): f.pack_forget()
        if pid in self._panels:
            self._panels[pid].pack(fill="both", expand=True)

        # Carga diferida: inicializar el panel la primera vez que se abre
        if pid not in self._panels_inicializados:
            self._panels_inicializados.add(pid)
            setup_fn = {
                "detalle_fs":      self.setup_detalle_fs,
                "historial_notas": self.setup_historial_notas,
                "historial":       self.setup_historial,
                "plano":           self.setup_plano,
                "manuales":        self.setup_manuales,
                "oraculo":         self.setup_oraculo,
                "pozos":           self.setup_pozos,
                "stock":           self.setup_stock,
                "seguimiento":     self.setup_seguimiento,
                "pedidos":         self.setup_pedidos,
                "estadisticas":    self.setup_estadisticas if self.ver_estadisticas else None,
                "historial_uid":   self.setup_historial_uid if self.ver_historial_uid else None,
                "auditoria":       self.setup_auditoria if self.rol_actual in ("admin","supervisor") else None,
                "tecnicos":        self.setup_tecnicos if self.rol_actual == "admin" else None,
                "usuarios":        self.setup_usuarios if self.rol_actual == "admin" else None,
                "tareas_ver":      self.setup_tareas_ver,
                "tareas_admin":    self.setup_tareas_admin if self.rol_actual in ("admin","supervisor") else None,
                "caja_chica":      self.setup_caja_chica  if self.rol_actual in ("admin","supervisor") else None,
            }.get(pid)
            if setup_fn:
                setup_fn()

        # Limpiar stock scroll al salir para evitar cuelgue con 100+ widgets
        if getattr(self, "_panel_activo", None) == "stock" and pid != "stock":
            if hasattr(self, "_stock_scroll"):
                for w in list(self._stock_scroll.winfo_children()):
                    try: w.destroy()
                    except: pass

        for p, btn in self._nav_btns.items():
            if p == pid:
                btn.configure(fg_color=self.C_CARD, text_color=self.C_GOLD,
                              font=("Arial", 12, "bold"))
            else:
                btn.configure(fg_color="transparent", text_color="#C8C8D8",
                              font=("Arial", 12, "bold"))
        self._panel_activo = pid

    class _TabProxy:
        _MAP = {
            "🔧 Detalle / Repuesto": "detalle_fs",
            "🗺 Plano": "plano",
            "Carga Múltiple (Informes)": "carga",
            "Fuera de Servicio (Activos)": "fs",
            "Historial Altas FS": "reparadas",
            "Documentación (Word)": "doc",
            "Historial General": "historial",
            "👷 Técnicos": "tecnicos",
            "📚 Manuales": "manuales",
            "🔮 Oráculo": "oraculo",
            "👤 Usuarios": "usuarios",
        }
        def __init__(self, app): self._app = app
        def set(self, nombre): self._app._ir_a(self._MAP.get(nombre, nombre))

    @property
    def tabview(self):
        if not hasattr(self, '_tab_proxy'):
            self._tab_proxy = AppControl._TabProxy(self)
        return self._tab_proxy

    def _setup_dashboard(self):
        parent = self._panels["dashboard"]
        ruta   = ruta_app()

        # ── Banner / Cabecera ────────────────────────────────────────────
        f_head = ctk.CTkFrame(parent, fg_color=self.C_HEADER, corner_radius=0)
        f_head.pack(fill="x")

        self._dash_tk = _cargar_imagen_tk(
            os.path.join(ruta, "banner_servicio_tecnico.png"), 620, 120)
        if not self._dash_tk:
            self._dash_tk = _cargar_imagen_tk(
                os.path.join(ruta, "banner_victoria.png"), 620, 120)

        if self._dash_tk:
            lbl_h = ctk.CTkLabel(f_head, image=self._dash_tk,
                                 text="", bg_color=self.C_HEADER)
            lbl_h.pack(side="left", padx=0, pady=0)

        f_title = ctk.CTkFrame(f_head, fg_color="transparent")
        f_title.pack(side="left", padx=20, pady=12, fill="x", expand=True)
        nombres_casino = {
            "MDQ": "Casino Victoria — Mar del Plata",
            "PNM": "Casino Victoria — Pinamar",
            "MTH": "Casino Victoria — Monte Hermoso",
        }
        self._lbl_titulo_casino = ctk.CTkLabel(f_title,
                     text=nombres_casino.get(_casino_codigo_activo, "Casino Victoria — Servicio Técnico"),
                     font=("Georgia", 19, "bold"),
                     text_color=self.C_GOLD)
        self._lbl_titulo_casino.pack(anchor="w")
        ctk.CTkLabel(f_title, text="Sistema Integral de Control Técnico",
                     font=("Arial", 11), text_color=self.C_MUTED).pack(anchor="w")

        ctk.CTkLabel(f_head,
                     text=f"👤  {self.usuario_actual.upper()}\n{self.rol_actual.upper()}",
                     font=("Arial", 10, "bold"), text_color=self.C_GOLD,
                     justify="right").pack(side="right", padx=20)

        ctk.CTkFrame(parent, height=2, fg_color=self.C_GOLD).pack(fill="x")

        # ── FILA DE ESTADO EN TIEMPO REAL ────────────────────────────────
        f_estado = ctk.CTkFrame(parent, fg_color="#111111", corner_radius=0)
        f_estado.pack(fill="x", padx=0, pady=0)

        def _stat_card(parent_f, icono, valor_inicial, subtitulo, color, pid=None):
            """Mini tarjeta de estado clicable."""
            f = ctk.CTkFrame(parent_f, fg_color="#1a1a1a", corner_radius=8,
                             border_width=1, border_color=color,
                             cursor="hand2" if pid else "arrow")
            f.pack(side="left", fill="both", expand=True, padx=6, pady=10)
            lbl_ico = ctk.CTkLabel(f, text=icono, font=("Arial", 22),
                                   text_color=color)
            lbl_ico.pack(pady=(10, 2))
            lbl_val = ctk.CTkLabel(f, text=valor_inicial,
                                   font=("Arial", 24, "bold"), text_color=color)
            lbl_val.pack()
            ctk.CTkLabel(f, text=subtitulo, font=("Arial", 9),
                         text_color="#666666").pack(pady=(2, 10))
            if pid:
                for w in [f, lbl_ico, lbl_val]:
                    w.bind("<Button-1>", lambda e, p=pid: self._ir_a(p))
            return lbl_val

        f_row_stat = ctk.CTkFrame(f_estado, fg_color="transparent")
        f_row_stat.pack(fill="x", padx=12, pady=4)

        self._dash_lbl_fs    = _stat_card(f_row_stat, "🚨", "—",
                                           "FS Activas", "#e74c3c", "fs")
        self._dash_lbl_tall  = _stat_card(f_row_stat, "🔧", "—",
                                           "En Taller",  "#e67e22", "taller")
        self._dash_lbl_srv   = _stat_card(f_row_stat, "🟢", "—",
                                           "En Servicio","#27ae60", None)
        self._dash_lbl_hoy   = _stat_card(f_row_stat, "📋", "—",
                                           "Informes hoy","#3498db", "historial")
        self._dash_lbl_bkp   = _stat_card(f_row_stat, "💾", "—",
                                           "Último backup","#888888", None)
        self._dash_lbl_turno = _stat_card(f_row_stat, "⏱", "—",
                                           "Turno actual", "#c9a84c", None)

        # Refrescar el estado inmediatamente y cada 30s
        self._refrescar_dash_estado()

        ctk.CTkFrame(parent, height=1, fg_color="#222222").pack(fill="x")

        # ── ACCESOS RÁPIDOS ──────────────────────────────────────────────
        f_quick = ctk.CTkFrame(parent, fg_color="transparent")
        f_quick.pack(fill="x", padx=18, pady=(10, 4))
        ctk.CTkLabel(f_quick, text="Accesos rápidos:",
                     font=("Arial", 10), text_color="#555555").pack(side="left", padx=4)

        accesos = [
            ("📝 Cargar Informe", "#27ae60",  "carga"),
            ("🚨 Reportar FS",    "#e74c3c",  "fs"),
            ("🔧 Taller",         "#e67e22",  "taller"),
            ("📊 Pozos",          "#c9a84c",  "pozos"),
            ("✉ Envío de Informes","#2980b9", "envio"),
        ]
        for txt, color, pid in accesos:
            ctk.CTkButton(f_quick, text=txt, height=30, width=150,
                          fg_color=color, hover_color="#333333",
                          font=("Arial", 10, "bold"),
                          command=lambda p=pid: self._ir_a(p)).pack(
                              side="left", padx=4)

        ctk.CTkFrame(parent, height=1, fg_color="#222222").pack(fill="x", pady=(4, 0))

        # ── ALERTA MÁQUINAS REPETIDORAS ──────────────────────────────────
        self._dash_frm_rep = ctk.CTkFrame(parent, fg_color="#1a0a0a", corner_radius=0)
        # Se muestra solo si hay repetidoras — se construye en _refrescar_repetidoras
        self._dash_lbl_rep_hdr = None
        self._dash_scroll_rep  = None
        self._refrescar_repetidoras()

        # ── CARDS DE NAVEGACIÓN (existentes, sin cambios) ────────────────
        n_cols = 4 if self.rol_actual == "admin" else 3
        scroll = ctk.CTkScrollableFrame(parent, fg_color="transparent",
                                         scrollbar_button_color=self.C_RED)
        scroll.pack(fill="both", expand=True, padx=18, pady=14)

        cols = []
        for i in range(n_cols):
            col = ctk.CTkFrame(scroll, fg_color="transparent")
            col.grid(row=0, column=i, sticky="n", padx=8, pady=4)
            scroll.grid_columnconfigure(i, weight=1)
            cols.append(col)

        def card(col, icono, titulo, desc, accent, pid):
            f = ctk.CTkFrame(col, fg_color=self.C_CARD, corner_radius=12,
                             border_width=1, border_color=accent)
            f.pack(fill="x", pady=6)
            inn = ctk.CTkFrame(f, fg_color="transparent")
            inn.pack(padx=14, pady=12, fill="x")
            ctk.CTkLabel(inn, text=icono, font=("Arial", 32),
                         text_color=accent).pack(anchor="w")
            ctk.CTkLabel(inn, text=titulo, font=("Arial", 12, "bold"),
                         text_color=self.C_TEXT).pack(anchor="w", pady=(4,0))
            ctk.CTkLabel(inn, text=desc, font=("Arial", 9),
                         text_color=self.C_MUTED, wraplength=175,
                         justify="left").pack(anchor="w", pady=(2,8))
            ctk.CTkButton(inn, text="Abrir →", height=28,
                          font=("Arial", 10, "bold"),
                          fg_color=accent, hover_color=self.C_CARD_H,
                          text_color="white", corner_radius=6,
                          command=lambda p=pid: self._ir_a(p)).pack(fill="x")
            for w in [f, inn]:
                w.bind("<Button-1>", lambda e,p=pid: self._ir_a(p))

        ctk.CTkLabel(cols[0], text="📋  INFORMES",
                     font=("Arial", 11, "bold"),
                     text_color=self.C_GOLD).pack(pady=(0,6))
        card(cols[0],"📝","Cargar Informe",
             "Registrá trabajo en una o varias máquinas",
             self.C_AMBER,"carga")
        card(cols[0],"📊","Historial de Informes",
             "Buscá y filtrá por fecha, técnico o UID",
             self.C_NAVY,"historial")
        card(cols[0],"✉","Envío de Informes",
             "Enviá informes y FS por mail al cierre de jornada",
             "#1a6b3a","envio")

        ctk.CTkLabel(cols[1], text="🚨  FUERA DE SERVICIO",
                     font=("Arial", 11, "bold"),
                     text_color=self.C_GOLD).pack(pady=(0,6))
        card(cols[1],"🚨","FS Activas",
             "Máquinas fuera de servicio ahora",
             self.C_RED,"fs")
        card(cols[1],"📂","Historial FS",
             "Máquinas reparadas y dadas de alta",
             self.C_TEAL,"reparadas")
        card(cols[1],"🔧","Detalle / Repuesto",
             "Estado de repuestos y notas por máquina",
             self.C_PURPLE,"detalle_fs")

        ctk.CTkLabel(cols[2], text="🛠  HERRAMIENTAS",
                     font=("Arial", 11, "bold"),
                     text_color=self.C_GOLD).pack(pady=(0,6))
        card(cols[2],"📄","Clear y Habilitación",
             "Generá notas Word para habilitar o dar de baja",
             self.C_GOLD,"doc")
        card(cols[2],"📑","Historial de Notas",
             "Clears y habilitaciones generadas",
             "#c0392b","historial_notas")
        card(cols[2],"🗺","Plano",
             "Localizá máquinas en el plano del casino",
             "#2a6496","plano")
        card(cols[2],"🔮","Oráculo",
             "Historial de fallas por máquina",
             self.C_PURPLE,"oraculo")
        card(cols[2],"📚","Manuales",
             "Documentos técnicos y plantillas",
             self.C_TEAL,"manuales")

        if self.rol_actual == "admin" and len(cols) > 3:
            ctk.CTkLabel(cols[3], text="⚙  ADMINISTRACIÓN",
                         font=("Arial", 11, "bold"),
                         text_color=self.C_GOLD).pack(pady=(0,6))
            card(cols[3],"👷","Técnicos",
                 "Gestioná el listado de técnicos",
                 self.C_RED,"tecnicos")
            card(cols[3],"👤","Usuarios",
                 "Usuarios y permisos del sistema",
                 self.C_AMBER,"usuarios")

    def _ir_oraculo_uid(self, uid):
        """Navega al Oráculo y selecciona la máquina directamente."""
        self._ir_a("oraculo")
        def _sel():
            if hasattr(self, "ent_filtro_oraculo"):
                self.ent_filtro_oraculo.delete(0, "end")
                self.ent_filtro_oraculo.insert(0, uid)
                self.ent_filtro_oraculo.event_generate("<KeyRelease>")
                self.after(200, lambda: self._mostrar_detalle_oraculo(uid))
        self.after(350, _sel)

    def _refrescar_repetidoras(self):
        """Detecta y muestra máquinas con 3+ FS en los últimos 30 días."""
        def _fetch():
            try:
                conn = get_db_connection(); c = conn.cursor()
                c.execute("""
                    SELECT uid, COUNT(*) as n_fs, MAX(fecha_entrada) as ultima
                    FROM fuera_servicio
                    WHERE fecha_entrada_iso >= (CURRENT_DATE - INTERVAL '30 days')::text
                    GROUP BY uid
                    HAVING COUNT(*) >= 3
                    ORDER BY COUNT(*) DESC
                    LIMIT 10
                """)
                repetidoras = c.fetchall()
                conn.close()
                return repetidoras
            except Exception as e:
                log_error("_refrescar_repetidoras_fetch", e)
                return []

        def _apply(repetidoras):
            try:
                for w in self._dash_frm_rep.winfo_children():
                    w.destroy()

                if not repetidoras:
                    self._dash_frm_rep.pack_forget()
                    try:
                        self._panels["dashboard"].after(300000, self._refrescar_repetidoras)
                    except Exception:
                        pass
                    return

                self._dash_frm_rep.pack(fill="x", pady=(0,0))

                f_hdr = ctk.CTkFrame(self._dash_frm_rep, fg_color="transparent")
                f_hdr.pack(fill="x", padx=14, pady=(8,4))
                ctk.CTkLabel(f_hdr,
                             text=f"⚠  Máquinas repetidoras — últimos 30 días  ({len(repetidoras)} detectadas)",
                             font=("Arial", 11, "bold"), text_color="#e74c3c").pack(side="left")
                ctk.CTkLabel(f_hdr, text="3 o más FS en el período",
                             font=("Arial", 9), text_color="#888").pack(side="left", padx=8)

                f_lista = ctk.CTkFrame(self._dash_frm_rep, fg_color="transparent")
                f_lista.pack(fill="x", padx=14, pady=(0,8))

                for uid, n_fs, ultima in repetidoras:
                    color_badge = "#e74c3c" if n_fs >= 5 else "#e67e22"
                    f_chip = ctk.CTkFrame(f_lista, fg_color="#2e1a1a",
                                          corner_radius=6, cursor="hand2")
                    f_chip.pack(side="left", padx=4, pady=2)
                    ctk.CTkLabel(f_chip, text=f" {uid} ",
                                 font=("Arial", 11, "bold"),
                                 text_color=self.C_GOLD).pack(side="left", padx=(8,2), pady=6)
                    ctk.CTkLabel(f_chip, text=f" {n_fs} FS ",
                                 font=("Arial", 10, "bold"),
                                 fg_color=color_badge, text_color="white",
                                 corner_radius=4).pack(side="left", padx=2, pady=4)
                    ctk.CTkLabel(f_chip,
                                 text=f" {ultima[:10] if ultima else ''} ",
                                 font=("Arial", 9), text_color="#888").pack(
                                     side="left", padx=(2,8), pady=6)
                    for w in f_chip.winfo_children():
                        w.bind("<Button-1>", lambda e, u=uid: self._ir_oraculo_uid(u))
                    f_chip.bind("<Button-1>", lambda e, u=uid: self._ir_oraculo_uid(u))

                ctk.CTkFrame(self._dash_frm_rep, height=1, fg_color="#3a1a1a").pack(fill="x")

            except Exception as e:
                log_error("_refrescar_repetidoras_apply", e)
            try:
                self._panels["dashboard"].after(300000, self._refrescar_repetidoras)
            except Exception:
                pass

        def _run():
            repetidoras = _fetch()
            try:
                self.after(0, lambda: _apply(repetidoras))
            except Exception:
                pass

        threading.Thread(target=_run, daemon=True).start()

    def _refrescar_dash_estado(self):
        """Actualiza las tarjetas de estado del dashboard cada 30 segundos."""
        def _fetch():
            result = {}
            try:
                conn = get_db_connection(); c = conn.cursor()
                c.execute("SELECT COUNT(*) FROM fuera_servicio WHERE estado='Activo'")
                result['fs'] = c.fetchone()[0]
                c.execute("SELECT COUNT(*) FROM maquinas_taller WHERE estado='Activo'")
                result['taller'] = c.fetchone()[0]
                hoy = datetime.now().strftime("%d/%m/%Y")
                ph = "%s" if _USAR_POSTGRES else "?"
                c.execute(f"SELECT COUNT(*) FROM informes WHERE fecha={ph}", (hoy,))
                result['hoy_count'] = c.fetchone()[0]
                conn.close()
            except Exception as e:
                log_error("_refrescar_dash_estado_fetch", e)
            return result

        def _apply(result):
            try:
                fs = result.get('fs', 0)
                taller = result.get('taller', 0)
                hoy_count = result.get('hoy_count', 0)
                total = len(self.lista_uids_maestro) if hasattr(self, 'lista_uids_maestro') else 0
                en_srv = max(0, total - fs - taller)

                self._dash_lbl_fs.configure(
                    text=str(fs),
                    text_color="#e74c3c" if fs > 0 else "#27ae60")
                self._dash_lbl_tall.configure(
                    text=str(taller),
                    text_color="#e67e22" if taller > 0 else "#888888")
                self._dash_lbl_srv.configure(
                    text=str(en_srv) if total > 0 else "—",
                    text_color="#27ae60")
                self._dash_lbl_hoy.configure(
                    text=str(hoy_count),
                    text_color="#3498db" if hoy_count > 0 else "#888888")

                bkp_txt = "—"
                try:
                    backups = sorted([
                        f for f in os.listdir(BACKUP_DIR)
                        if f.startswith("control_slots_") and f.endswith(".db")
                    ], reverse=True)
                    if backups:
                        fecha_bkp = backups[0].replace("control_slots_", "").replace(".db", "")
                        bkp_txt = fecha_bkp
                except Exception:
                    pass
                self._dash_lbl_bkp.configure(text=bkp_txt, text_color="#888888")

                t = datetime.now().hour * 60 + datetime.now().minute
                if 360 <= t < 840:
                    turno, tc = "Mañana", "#f1c40f"
                elif 840 <= t < 1320:
                    turno, tc = "Tarde", "#f97316"
                else:
                    turno, tc = "Noche", "#3b82f6"
                self._dash_lbl_turno.configure(text=turno, text_color=tc)
            except Exception as e:
                log_error("_refrescar_dash_estado_apply", e)
            try:
                self._panels["dashboard"].after(30000, self._refrescar_dash_estado)
            except Exception:
                pass

        def _run():
            result = _fetch()
            try:
                self.after(0, lambda: _apply(result))
            except Exception:
                pass

        threading.Thread(target=_run, daemon=True).start()

    def _on_busqueda_global(self, event=None):
        """Dispara la búsqueda global al escribir en el campo."""
        texto = self._busq_global_ent.get().strip()
        self._cerrar_busq_global()
        if len(texto) < 2:
            return
        resultados = self._buscar_global(texto)
        if not resultados:
            return
        self._mostrar_resultados_global(resultados)

    def _cerrar_busq_global(self):
        if self._busq_global_popup:
            try:
                self._busq_global_popup.place_forget()
                self._busq_global_popup.destroy()
            except Exception:
                pass
            self._busq_global_popup = None

    def _buscar_global(self, texto):
        """Busca en informes, FS activas y Oráculo. Devuelve lista de (origen, uid, descripcion, pid)."""
        resultados = []
        like = f"%{texto}%"
        try:
            conn = get_db_connection(); c = conn.cursor()

            # Informes
            c.execute("""SELECT DISTINCT uid, fabricante, modelo, tipo_tarea
                         FROM informes
                         WHERE uid LIKE ? OR nombre_apellido LIKE ?
                            OR comentarios LIKE ? OR fabricante LIKE ?
                         ORDER BY id DESC LIMIT 6""",
                      (like, like, like, like))
            for uid, fab, mod, tipo in c.fetchall():
                desc = f"{fab or ''} {mod or ''} · {tipo or ''}".strip(" ·")
                resultados.append(("📋 Informe", uid, desc, "historial"))

            # FS Activas
            c.execute("""SELECT uid, fabricante, modelo, motivo
                         FROM fuera_servicio WHERE estado='Activo'
                         AND (uid LIKE ? OR fabricante LIKE ? OR motivo LIKE ?)
                         ORDER BY id DESC LIMIT 4""",
                      (like, like, like))
            for uid, fab, mod, motivo in c.fetchall():
                desc = f"{fab or ''} {mod or ''} · {(motivo or '')[:50]}".strip(" ·")
                resultados.append(("🚨 FS Activa", uid, desc, "fs"))

            # Taller
            c.execute("""SELECT uid, fabricante, que_tiene
                         FROM maquinas_taller WHERE estado='Activo'
                         AND (uid LIKE ? OR fabricante LIKE ? OR que_tiene LIKE ?)
                         LIMIT 3""", (like, like, like))
            for uid, fab, tiene in c.fetchall():
                resultados.append(("🔧 Taller",
                                   uid, f"{fab or ''} · {(tiene or '')[:50]}", "taller"))

            conn.close()
        except Exception as e:
            log_error("_buscar_global", e)
        return resultados

    def _mostrar_resultados_global(self, resultados):
        """Muestra el dropdown de resultados usando Toplevel con coordenadas absolutas."""
        self._cerrar_busq_global()

        ent = self._busq_global_ent
        try:
            abs_x = ent.winfo_rootx()
            abs_y = ent.winfo_rooty() + ent.winfo_height() + 2
            ancho = max(440, self._sb.winfo_width() + 220)
            alto  = min((len(resultados) if resultados else 1) * 52 + 28, 380)
        except Exception:
            return

        popup = ctk.CTkToplevel(self)
        popup.overrideredirect(True)
        popup.attributes("-topmost", True)
        popup.geometry(f"{ancho}x{alto}+{abs_x}+{abs_y}")
        popup.configure(fg_color="#1e1e1e")
        self._busq_global_popup = popup

        # Borde superior dorado
        ctk.CTkFrame(popup, height=2, fg_color=self.C_GOLD,
                     corner_radius=0).pack(fill="x", side="top")

        # Sin resultados
        if not resultados:
            ctk.CTkLabel(popup,
                         text="Sin resultados para esa búsqueda.",
                         font=("Arial", 11), text_color=self.C_MUTED).pack(pady=20)
            self.bind("<Button-1>",
                      lambda e: self.after(150, self._cerrar_busq_global), add="+")
            return

        colores_origen = {
            "📋 Informe":   "#3498db",
            "🚨 FS Activa": "#e74c3c",
            "🔮 Oráculo":   "#9b59b6",
            "🔧 Taller":    "#e67e22",
        }

        for origen, uid, desc, pid in resultados:
            color = colores_origen.get(origen, "#888888")
            row = ctk.CTkFrame(popup, fg_color="#2b2b2b",
                               corner_radius=4, cursor="hand2")
            row.pack(fill="x", padx=4, pady=2)

            f_row = ctk.CTkFrame(row, fg_color="transparent")
            f_row.pack(fill="x", padx=8, pady=7)

            ctk.CTkLabel(f_row, text=origen, width=110, anchor="w",
                         font=("Arial", 9, "bold"),
                         text_color=color).pack(side="left")
            ctk.CTkLabel(f_row, text=uid, width=90, anchor="w",
                         font=("Arial", 10, "bold"),
                         text_color="#f1c40f").pack(side="left", padx=4)
            ctk.CTkLabel(f_row, text=desc[:65], anchor="w",
                         font=("Arial", 9), text_color="#aaaaaa").pack(
                             side="left", fill="x", expand=True)

            def _hacer_click(p=pid, u=uid):
                self._cerrar_busq_global()
                self._busq_global_ent.delete(0, "end")
                self._ir_a(p)
                def _filtrar():
                    if p == "historial" and hasattr(self, "busc_hist"):
                        self.busc_hist.delete(0, "end")
                        self.busc_hist.insert(0, u)
                        self.actualizar_historial(reset_pagina=True)
                    elif p == "fs" and hasattr(self, "busc_fs"):
                        self.busc_fs.delete(0, "end")
                        self.busc_fs.insert(0, u)
                        self.busc_fs.event_generate("<KeyRelease>")
                    elif p == "taller" and hasattr(self, "busc_taller"):
                        self.busc_taller.delete(0, "end")
                        self.busc_taller.insert(0, u)
                        self.busc_taller.event_generate("<KeyRelease>")
                    elif p == "oraculo":
                        self._ir_oraculo_uid(u)
                self.after(350, _filtrar)

            btn = ctk.CTkButton(row, text="", fg_color="transparent",
                                hover_color="#3a3a3a", height=46,
                                command=_hacer_click)
            btn.place(relx=0, rely=0, relwidth=1, relheight=1)

        self._busq_global_ent.bind("<Escape>",
            lambda e: [self._busq_global_ent.delete(0, "end"),
                       self._cerrar_busq_global()])
        self.bind("<Button-1>",
                  lambda e: self.after(150, self._cerrar_busq_global), add="+")

    def cargar_lista_uids(self):
        ruta = ruta_app()
        sufijo = {"MDQ": "", "PNM": "_PNM", "MTH": "_MTH"}.get(_casino_codigo_activo, "")
        nombre_archivo = f"maestro y dapias{sufijo}.xlsx"
        
        # Crear carpeta maestros/ si no existe
        carpeta_maestros = os.path.join(ruta, "maestros")
        os.makedirs(carpeta_maestros, exist_ok=True)
        
        # Buscar primero en carpeta maestros/, luego en raíz (fallback)
        archivo = os.path.join(carpeta_maestros, nombre_archivo)
        if not os.path.exists(archivo):
            archivo = os.path.join(ruta, nombre_archivo)

        if os.path.exists(archivo):
            try:
                self.df_maestro = pd.read_excel(archivo, header=1)
                self.df_maestro['UID LAYOUT'] = (
                    self.df_maestro['UID LAYOUT']
                    .astype(str)
                    .str.split('.')
                    .str[0]
                    .str.strip()
                 )

                self.lista_uids_maestro = sorted(
                    self.df_maestro['UID LAYOUT']
                    .dropna()
                    .unique()
                    .tolist()
                )

                # BACKFILL: rellenar modelos vacíos en informes y fuera_servicio
                # con los datos del maestro. Se ejecuta UNA vez por arranque.
                # Es idempotente: solo toca filas donde modelo está vacío/NULL.
                self._backfill_modelos_desde_maestro()

            except Exception as e:
                log_error("cargar_lista_uids.read_excel", e)

    def _backfill_modelos_desde_maestro(self):
        """
        Rellena la columna 'modelo' en informes y fuera_servicio donde esté vacía
        o NULL, usando el UID para buscar el modelo en el maestro.

        Solo toca filas con modelo vacío — nunca pisa datos existentes.
        Es seguro de ejecutar muchas veces.
        """
        if self.df_maestro is None or self.df_maestro.empty:
            return
        try:
            # Diccionario UID → MODELO para búsqueda rápida
            df = self.df_maestro[['UID LAYOUT', 'MODELO']].dropna(subset=['UID LAYOUT'])
            mapa_modelos = {
                str(row['UID LAYOUT']).strip(): str(row['MODELO']).strip()
                for _, row in df.iterrows()
                if str(row.get('MODELO', '')).strip()
            }
            if not mapa_modelos:
                return

            conn = get_db_connection(); c = conn.cursor()

            # Tabla 1: informes con modelo vacío
            c.execute("""SELECT DISTINCT uid FROM informes
                         WHERE modelo IS NULL OR modelo = '' OR modelo = 'nan'""")
            uids_informes = [r[0] for r in c.fetchall() if r[0]]
            actualizados_inf = 0
            for uid in uids_informes:
                modelo = mapa_modelos.get(str(uid).strip())
                if modelo and modelo.lower() != 'nan':
                    c.execute("""UPDATE informes SET modelo = ?
                                 WHERE uid = ? AND (modelo IS NULL OR modelo = '' OR modelo = 'nan')""",
                              (modelo, uid))
                    actualizados_inf += c.rowcount

            # Tabla 2: fuera_servicio con modelo vacío
            c.execute("""SELECT DISTINCT uid FROM fuera_servicio
                         WHERE modelo IS NULL OR modelo = '' OR modelo = 'nan'""")
            uids_fs = [r[0] for r in c.fetchall() if r[0]]
            actualizados_fs = 0
            for uid in uids_fs:
                modelo = mapa_modelos.get(str(uid).strip())
                if modelo and modelo.lower() != 'nan':
                    c.execute("""UPDATE fuera_servicio SET modelo = ?
                                 WHERE uid = ? AND (modelo IS NULL OR modelo = '' OR modelo = 'nan')""",
                              (modelo, uid))
                    actualizados_fs += c.rowcount

            conn.commit(); conn.close()

            if actualizados_inf or actualizados_fs:
                # Registramos también el éxito en errores.log para que se vea
                # cuántas filas se rellenaron en cada arranque.
                try:
                    fecha = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                    with open(ERROR_LOG_FILE, "a", encoding="utf-8") as f:
                        f.write(f"[{fecha}] [BACKFILL] OK: informes={actualizados_inf}, fs={actualizados_fs}\n")
                except Exception:
                    pass
        except Exception as e:
            # No rompemos la app si el backfill falla — pero ahora SÍ se entera quien lea el log
            log_error("_backfill_modelos_desde_maestro", e)

    def filtrar_uids(self, event, widget_entry, tipo_tab):
        busqueda = widget_entry.get().strip()
        self.cerrar_sugerencias()
        if len(busqueda) >= 2:
            sugerencias = [u for u in self.lista_uids_maestro if busqueda in u][:10]
            if sugerencias:
                self.frame_sug = ctk.CTkFrame(tipo_tab, fg_color="#2b2b2b", border_width=2, border_color="#3498db")
                self.frame_sug.place(x=widget_entry.winfo_x() + 20, y=widget_entry.winfo_y() + 60)
                for sug in sugerencias:
                    btn = ctk.CTkButton(self.frame_sug, text=f"Máquina: {sug}", fg_color="transparent", 
                                        anchor="w", hover_color="#3498db", height=30,
                                        command=lambda s=sug: self.seleccionar_uid_generico(s, widget_entry, tipo_tab))
                    btn.pack(fill="x", padx=2, pady=1)

    def seleccionar_uid_generico(self, valor, widget_entry, tipo_tab):
        widget_entry.delete(0, 'end')
        widget_entry.insert(0, valor)
        self.cerrar_sugerencias()
        if tipo_tab == self.tab_carga: self.agregar_al_lote(valor)
        elif tipo_tab == self.tab_fs: self.completar_datos_fs(valor)

    def cerrar_sugerencias(self):
        if hasattr(self, 'frame_sug'):
            try: self.frame_sug.destroy()
            except: pass

    def elegir_fecha(self, widget_entrada):

        # Si ya existe abierto, cerrarlo
        if hasattr(self, "frame_calendario") and self.frame_calendario.winfo_exists():
            self.frame_calendario.destroy()
            return

        # Frame desplegable
        self.frame_calendario = ctk.CTkFrame(self, corner_radius=10)
    
        # Posición del calendario
        x = widget_entrada.winfo_rootx() - self.winfo_rootx()
        y = widget_entrada.winfo_rooty() - self.winfo_rooty() + 35

        self.frame_calendario.place(x=x, y=y)

        # Calendario
        cal = Calendar(
            self.frame_calendario,
            selectmode='day',
            date_pattern='dd/mm/yyyy',
            locale='es_AR'
        )

        cal.pack(padx=5, pady=5)

        # Seleccionar fecha
        def set_fecha():
            widget_entrada.delete(0, 'end')
            widget_entrada.insert(0, cal.get_date())

            self.frame_calendario.destroy()

        # Botón OK
        ctk.CTkButton(
            self.frame_calendario,
            text="Seleccionar",
            command=set_fecha
        ).pack(pady=5)

    def _turno_automatico(self):
        hora = datetime.now().hour
        minuto = datetime.now().minute
        total = hora * 60 + minuto
        if 6 * 60 <= total < 14 * 60:
            return "Mañana"
        elif 14 * 60 <= total < 22 * 60:
            return "Tarde"
        else:
            return "Noche"

    def setup_carga(self):
        paned = ctk.CTkFrame(self.tab_carga, fg_color="transparent"); paned.pack(fill="both", expand=True)
        frame_izq = ctk.CTkFrame(paned); frame_izq.pack(side="left", fill="both", expand=True, padx=10, pady=10)

        # ── Selector visual: cards ────────────────────────────────────
        self._modo_carga = ctk.StringVar(value="maquina")
        CATS_GENERAL = ["Auditoría","Relevamiento","Mantenimiento Sala","Rack","Isla","Taller","Limpieza","Capacitación","Reunión","Otro"]

        f_selector = ctk.CTkFrame(frame_izq, fg_color="transparent")
        f_selector.pack(fill="x", padx=4, pady=(4,6))
        f_selector.columnconfigure(0, weight=1); f_selector.columnconfigure(1, weight=1)

        self._card_maquina = ctk.CTkFrame(f_selector, fg_color="#0d2137", corner_radius=8,
                                           border_width=2, border_color="#3498db", cursor="hand2")
        self._card_maquina.grid(row=0, column=0, padx=(0,3), sticky="nsew", ipady=4)
        ctk.CTkLabel(self._card_maquina, text="🖥  Máquina (UID)", font=("Arial",11,"bold"), text_color="#3498db").pack(pady=(8,2))
        ctk.CTkLabel(self._card_maquina, text="Buscar por UID", font=("Arial",9), text_color="#4a7fa5").pack(pady=(0,8))
        for w in [self._card_maquina] + list(self._card_maquina.winfo_children()):
            w.bind("<Button-1>", lambda e: self._set_modo_carga("maquina"))

        self._card_general = ctk.CTkFrame(f_selector, fg_color="#1a1a1a", corner_radius=8,
                                           border_width=2, border_color="#333", cursor="hand2")
        self._card_general.grid(row=0, column=1, padx=(3,0), sticky="nsew", ipady=4)
        ctk.CTkLabel(self._card_general, text="📋  Tarea General", font=("Arial",11,"bold"), text_color="#666").pack(pady=(8,2))
        ctk.CTkLabel(self._card_general, text="Sin UID específico", font=("Arial",9), text_color="#444").pack(pady=(0,8))
        for w in [self._card_general] + list(self._card_general.winfo_children()):
            w.bind("<Button-1>", lambda e: self._set_modo_carga("general"))

        # Frame UID
        self._frame_uid_carga = ctk.CTkFrame(frame_izq, fg_color="transparent")
        self._frame_uid_carga.pack(fill="both", expand=True, padx=4)
        ctk.CTkLabel(self._frame_uid_carga, text="1. SELECCIÓN DE MÁQUINAS", font=("Arial",13,"bold")).pack(pady=(4,6))
        self.ent_uid = ctk.CTkEntry(self._frame_uid_carga, placeholder_text="UID...", width=250)
        self.ent_uid.pack(pady=4)
        self.ent_uid.bind("<KeyRelease>", lambda e: self.filtrar_uids(e, self.ent_uid, self.tab_carga))
        ctk.CTkButton(self._frame_uid_carga, text="Vaciar Lote", fg_color="#e67e22", command=self.vaciar_lote).pack(pady=3)
        self.frame_lista_maqs = ctk.CTkScrollableFrame(self._frame_uid_carga, fg_color="#212121")
        self.frame_lista_maqs.pack(fill="both", expand=True, padx=4, pady=4)

        # Frame Tarea General (izquierda) — solo cat/sector
        self._frame_general_carga = ctk.CTkFrame(frame_izq, fg_color="transparent")
        ctk.CTkLabel(self._frame_general_carga, text="📋  Tarea General",
                     font=("Arial",15,"bold"), text_color="#e67e22").pack(pady=(60,8))
        # Campos internos necesarios para _exportar_pdf_general (no visibles)
        _hidden = ctk.CTkFrame(self._frame_general_carga, width=0, height=0, fg_color="transparent")
        _hidden.pack()
        self._cmb_cat_general = ctk.CTkComboBox(_hidden, values=CATS_GENERAL, width=1, height=1)
        self._cmb_cat_general.set("Tarea General")
        self._ent_general_desc = ctk.CTkEntry(_hidden, width=1, height=1)
        # cmb_cat_general y ent_general_desc están en panel derecho

        # ── Panel derecho ─────────────────────────────────────────────
        frame_der = ctk.CTkScrollableFrame(paned, width=320, fg_color=self.C_HEADER)
        frame_der.pack(side="right", fill="y", padx=(0,10), pady=10)

        # Técnico/s — botón que abre dropdown
        ctk.CTkLabel(frame_der, text="Técnico/s:", font=("Arial",10,"bold"),
                     text_color=self.C_GOLD, anchor="w").pack(anchor="w", padx=8, pady=(8,2))
        conn_tc = get_db_connection(); c_tc = conn_tc.cursor()
        c_tc.execute("SELECT nombre, legajo FROM tecnicos ORDER BY nombre")
        _tecs_lista = c_tc.fetchall(); conn_tc.close()

        self._tec_vars_carga = {}
        self._lbl_tecs_sel = ctk.CTkLabel(frame_der, text="— Ninguno seleccionado —",
                                           font=("Arial",10), text_color="#888", anchor="w", wraplength=280)
        self._lbl_tecs_sel.pack(anchor="w", padx=8, pady=(0,2))

        def _actualizar_lbl_tecs():
            sel = [n for n,(v,_) in self._tec_vars_carga.items() if v.get()]
            if sel:
                self._lbl_tecs_sel.configure(text=", ".join(sel), text_color="#27ae60")
            else:
                self._lbl_tecs_sel.configure(text="— Ninguno seleccionado —", text_color="#888")

        # Guardar referencia para poder refrescar desde _actualizar_combos_tecnicos
        self._actualizar_lbl_tecs_carga = _actualizar_lbl_tecs

        def _abrir_selector_tecs():
            pop = ctk.CTkToplevel(self); pop.title("Seleccionar Técnico/s")
            pop.geometry("280x340"); pop.grab_set()
            pop.resizable(False, False)
            x = frame_der.winfo_rootx(); y = frame_der.winfo_rooty()
            pop.geometry(f"280x340+{x}+{y}")
            ctk.CTkLabel(pop, text="Seleccioná uno o más técnicos:", font=("Arial",11,"bold")).pack(pady=(12,6))
            sc = ctk.CTkScrollableFrame(pop, fg_color="#111122", height=220)
            sc.pack(fill="x", padx=12, pady=4)
            for nombre, (var, leg) in self._tec_vars_carga.items():
                ctk.CTkCheckBox(sc, text=nombre, variable=var, font=("Arial",11),
                               command=_actualizar_lbl_tecs).pack(anchor="w", padx=8, pady=3)
            ctk.CTkButton(pop, text="✅ Confirmar", fg_color="#27ae60", height=36,
                          command=pop.destroy).pack(pady=8, padx=12, fill="x")

        if not _tecs_lista:
            self._lbl_tecs_sel.configure(text="Sin técnicos registrados", text_color="#e74c3c")
        else:
            for nombre, legajo in _tecs_lista:
                var = ctk.BooleanVar(value=False)
                self._tec_vars_carga[nombre] = (var, legajo or "")
            # Auto-seleccionar solo el logueado si existe
            for nombre, (var, _) in self._tec_vars_carga.items():
                if nombre.lower() == self.usuario_actual.lower():
                    var.set(True); _actualizar_lbl_tecs(); break

        ctk.CTkButton(frame_der, text="👥 Elegir técnico/s", height=30, font=("Arial",10),
                      fg_color="#1a3a5c", hover_color="#2a4a6c",
                      command=_abrir_selector_tecs).pack(fill="x", padx=8, pady=(0,6))

        self._nom_tec_c = ""; self._leg_tec_c = ""; self.cmb_leg_c = None

        # Turno
        f_turno_c = ctk.CTkFrame(frame_der, fg_color="transparent"); f_turno_c.pack(fill="x", padx=5, pady=4)
        self.cmb_turno_c = ctk.CTkComboBox(f_turno_c, values=["Mañana","Tarde","Noche"], width=200)
        turno_actual = self._turno_automatico(); self.cmb_turno_c.set(turno_actual); self.cmb_turno_c.pack(side="left")
        colores_turno = {"Mañana":"#f1c40f","Tarde":"#e67e22","Noche":"#3498db"}
        self._lbl_turno_c_auto = ctk.CTkLabel(f_turno_c, text=f"⏱ {turno_actual}",
                                               text_color=colores_turno.get(turno_actual,"white"), font=("Arial",11,"bold"))
        self._lbl_turno_c_auto.pack(side="left", padx=6)
        def _on_turno_c_change(v):
            self._lbl_turno_c_auto.configure(text=f"✎ {v}", text_color=colores_turno.get(v,"white"))
        self.cmb_turno_c.configure(command=_on_turno_c_change)

        # Tipo / subtipo
        self.cmb_tipo = ctk.CTkComboBox(frame_der, values=list(SUBTIPOS.keys()), width=300, command=self.actualizar_subtipos)
        self.cmb_tipo.pack(pady=4, padx=8)
        self.cmb_subtipo = ctk.CTkComboBox(frame_der, values=["Seleccione..."], width=300)
        self.cmb_subtipo.pack(pady=4, padx=8)
        if self.rol_actual in ("admin","supervisor"):
            ctk.CTkButton(frame_der, text="⚙ Gestionar categorías", height=26, width=200,
                          fg_color="#555555", command=self._abrir_gestion_categorias).pack(pady=(0,4))

        # Comentarios
        self.txt_coment_c = ctk.CTkTextbox(frame_der, width=300, height=100); self.txt_coment_c.pack(pady=4, padx=8)
        self.txt_coment_c.bind("<KeyRelease>", lambda e: autocorregir_textbox(self.txt_coment_c, e))

        # Seguimiento
        ctk.CTkFrame(frame_der, height=1, fg_color="#333").pack(fill="x", padx=4, pady=(4,4))
        f_seg_hdr = ctk.CTkFrame(frame_der, fg_color="transparent"); f_seg_hdr.pack(fill="x", padx=4)
        self._chk_seg_var = ctk.BooleanVar(value=False)
        ctk.CTkCheckBox(f_seg_hdr, text="🔔 Poner en seguimiento", font=("Arial",10,"bold"),
                        text_color=self.C_GOLD, variable=self._chk_seg_var,
                        command=self._toggle_seg_carga).pack(side="left")
        self._frm_seg_det = ctk.CTkFrame(frame_der, fg_color="transparent")
        ctk.CTkLabel(self._frm_seg_det, text="Motivo:", font=("Arial",10), anchor="w").pack(anchor="w", padx=4)
        self._ent_seg_motivo = ctk.CTkEntry(self._frm_seg_det, placeholder_text="Ej: Verificar arranque mañana...",
                                             width=290, font=("Arial",10))
        self._ent_seg_motivo.pack(fill="x", padx=4, pady=(2,4))
        f_seg_pri = ctk.CTkFrame(self._frm_seg_det, fg_color="transparent"); f_seg_pri.pack(fill="x", padx=4)
        ctk.CTkLabel(f_seg_pri, text="Prioridad:", font=("Arial",10), text_color=self.C_MUTED).pack(side="left", padx=(0,6))
        self._cmb_seg_pri = ctk.CTkComboBox(f_seg_pri, values=["Alta","Media","Baja"], width=120, font=("Arial",10))
        self._cmb_seg_pri.set("Media"); self._cmb_seg_pri.pack(side="left")

        # Repuesto
        ctk.CTkFrame(frame_der, height=1, fg_color="#333").pack(fill="x", padx=4, pady=(6,4))
        f_rep_hdr = ctk.CTkFrame(frame_der, fg_color="transparent"); f_rep_hdr.pack(fill="x", padx=4)
        ctk.CTkLabel(f_rep_hdr, text="📦 Repuesto del stock (opcional)", font=("Arial",10,"bold"),
                     text_color=self.C_GOLD).pack(side="left")
        self._informe_stock_item = [None]
        self._lbl_stock_sel_carga = ctk.CTkLabel(frame_der, text="Sin repuesto vinculado",
            font=("Arial",10), text_color=self.C_MUTED, wraplength=280, anchor="w")
        self._lbl_stock_sel_carga.pack(anchor="w", padx=6, pady=(2,0))
        f_rep_btns = ctk.CTkFrame(frame_der, fg_color="transparent"); f_rep_btns.pack(fill="x", padx=4, pady=(4,6))
        ctk.CTkButton(f_rep_btns, text="🔍 Buscar en stock", width=150, height=28, font=("Arial",10),
                      fg_color="#2980b9", hover_color="#1a6fa8",
                      command=self._stock_buscar_para_informe).pack(side="left", padx=(0,6))
        ctk.CTkButton(f_rep_btns, text="✕ Quitar", width=70, height=28, font=("Arial",10),
                      fg_color="#555", hover_color="#444",
                      command=self._stock_limpiar_sel_informe).pack(side="left")

        # GUARDAR
        def _guardar_segun_modo():
            if self._modo_carga.get() == "general":
                self._exportar_pdf_general()
            else:
                self.guardar_lote_completo()

        ctk.CTkButton(frame_der, text="💾 GUARDAR TRABAJOS", fg_color="#27ae60",
                      height=50, font=("Arial",13,"bold"),
                      command=_guardar_segun_modo).pack(pady=12, padx=8, fill="x")

    def _set_modo_carga(self, modo):
        self._modo_carga.set(modo)
        if modo == "maquina":
            self._card_maquina.configure(fg_color="#0d2137", border_color="#3498db")
            for w in self._card_maquina.winfo_children():
                if isinstance(w, ctk.CTkLabel):
                    w.configure(text_color="#3498db" if "Máquina" in (w.cget("text") or "") else "#4a7fa5")
            self._card_general.configure(fg_color="#1a1a1a", border_color="#333")
            for w in self._card_general.winfo_children():
                if isinstance(w, ctk.CTkLabel):
                    w.configure(text_color="#555" if "Tarea" in (w.cget("text") or "") else "#333")
            self._frame_general_carga.pack_forget()
            self._frame_uid_carga.pack(fill="both", expand=True, padx=4)
        else:
            self._card_general.configure(fg_color="#1a0e00", border_color="#e67e22")
            for w in self._card_general.winfo_children():
                if isinstance(w, ctk.CTkLabel):
                    w.configure(text_color="#e67e22" if "Tarea" in (w.cget("text") or "") else "#aaa")
            self._card_maquina.configure(fg_color="#1a1a1a", border_color="#333")
            for w in self._card_maquina.winfo_children():
                if isinstance(w, ctk.CTkLabel):
                    w.configure(text_color="#555" if "Máquina" in (w.cget("text") or "") else "#333")
            self._frame_uid_carga.pack_forget()
            self._frame_general_carga.pack(fill="both", expand=True, padx=4)

    def _toggle_modo_carga(self):
        self._set_modo_carga(self._modo_carga.get())

    def _toggle_seg_carga(self):
        """Muestra/oculta el detalle del seguimiento en el form de carga."""
        if self._chk_seg_var.get():
            self._frm_seg_det.pack(fill="x", padx=4, pady=(0, 4))
        else:
            self._frm_seg_det.pack_forget()

    def actualizar_subtipos(self, e):
        v = SUBTIPOS.get(e, ["..."])
        self.cmb_subtipo.configure(values=v)
        self.cmb_subtipo.set(v[0])

    def _abrir_gestion_categorias(self):
        """Popup para gestionar tipos y subtipos de tareas (admin/supervisor)."""
        win = ctk.CTkToplevel(self)
        win.title("⚙ Gestionar Categorías de Tareas")
        win.geometry("700x560")
        win.grab_set()
        win.bind('<Escape>', lambda e: win.destroy())
        x = (win.winfo_screenwidth() - 700) // 2
        y = (win.winfo_screenheight() - 560) // 2
        win.geometry(f"700x560+{x}+{y}")

        ctk.CTkLabel(win, text="Categorías y Subcategorías de Tareas",
                     font=("Arial",14,"bold"), text_color="#c9a84c").pack(pady=(14,4))
        ctk.CTkLabel(win, text="Estos son los tipos y subtipos disponibles al cargar informes.",
                     font=("Arial",10), text_color="#888888").pack()

        scroll = ctk.CTkScrollableFrame(win, fg_color="transparent")
        scroll.pack(fill="both", expand=True, padx=12, pady=8)

        def _recargar():
            for w in scroll.winfo_children(): w.destroy()
            conn = get_db_connection(); c = conn.cursor()
            c.execute("SELECT DISTINCT tipo FROM config_subtipos ORDER BY tipo")
            tipos = [r[0] for r in c.fetchall()]
            conn.close()

            for tipo in tipos:
                # Header del tipo
                f_tipo = ctk.CTkFrame(scroll, fg_color="#1e1e1e", corner_radius=6)
                f_tipo.pack(fill="x", pady=4)

                f_tipo_head = ctk.CTkFrame(f_tipo, fg_color="transparent")
                f_tipo_head.pack(fill="x", padx=10, pady=(8,4))
                ctk.CTkLabel(f_tipo_head, text=f"📁 {tipo}",
                             font=("Arial",12,"bold"), text_color="#c9a84c").pack(side="left")
                ctk.CTkButton(f_tipo_head, text="🗑 Eliminar tipo",
                              width=110, height=24, fg_color="#8b1a1a",
                              command=lambda t=tipo: _eliminar_tipo(t)).pack(side="right", padx=4)
                ctk.CTkButton(f_tipo_head, text="✏ Renombrar",
                              width=100, height=24, fg_color="#555555",
                              command=lambda t=tipo: _renombrar_tipo(t)).pack(side="right", padx=4)

                # Subtipos del tipo
                conn2 = get_db_connection(); c2 = conn2.cursor()
                c2.execute("SELECT id, subtipo FROM config_subtipos WHERE tipo=? ORDER BY subtipo", (tipo,))
                subs = c2.fetchall(); conn2.close()

                for sid, sub in subs:
                    f_sub = ctk.CTkFrame(f_tipo, fg_color="transparent")
                    f_sub.pack(fill="x", padx=20, pady=1)
                    ctk.CTkLabel(f_sub, text=f"  • {sub}", anchor="w",
                                 font=("Arial",11)).pack(side="left", fill="x", expand=True)
                    ctk.CTkButton(f_sub, text="✖", width=28, height=22,
                                  fg_color="#c0392b",
                                  command=lambda i=sid: _eliminar_subtipo(i)).pack(side="right", padx=4)

                # Agregar subtipo a este tipo
                f_add_sub = ctk.CTkFrame(f_tipo, fg_color="transparent")
                f_add_sub.pack(fill="x", padx=20, pady=(4,8))
                ent_sub = ctk.CTkEntry(f_add_sub, placeholder_text=f"Nuevo subtipo para '{tipo}'...", width=280)
                ent_sub.pack(side="left", padx=4)
                ctk.CTkButton(f_add_sub, text="➕ Agregar", width=90, height=26,
                              fg_color="#27ae60",
                              command=lambda t=tipo, e=ent_sub: _agregar_subtipo(t, e)).pack(side="left", padx=4)

        def _agregar_subtipo(tipo, entry):
            sub = entry.get().strip()
            if not sub: return
            try:
                conn = get_db_connection(); c = conn.cursor()
                c.execute("INSERT OR IGNORE INTO config_subtipos (tipo, subtipo) VALUES (?,?)", (tipo, sub))
                conn.commit(); conn.close()
                entry.delete(0, 'end')
                cargar_subtipos_desde_db()
                self.cmb_tipo.configure(values=list(SUBTIPOS.keys()))
                _recargar()
            except Exception as e:
                messagebox.showerror("Error", str(e))

        def _eliminar_subtipo(sid):
            if messagebox.askyesno("Confirmar", "¿Eliminar este subtipo?\nLos informes ya cargados no se modifican."):
                conn = get_db_connection(); c = conn.cursor()
                c.execute("DELETE FROM config_subtipos WHERE id=?", (sid,))
                conn.commit(); conn.close()
                cargar_subtipos_desde_db()
                self.cmb_tipo.configure(values=list(SUBTIPOS.keys()))
                _recargar()

        def _eliminar_tipo(tipo):
            if messagebox.askyesno("Confirmar",
                    f"¿Eliminar el tipo '{tipo}' y todos sus subtipos?\n"
                    f"Los informes ya cargados no se modifican."):
                conn = get_db_connection(); c = conn.cursor()
                c.execute("DELETE FROM config_subtipos WHERE tipo=?", (tipo,))
                conn.commit(); conn.close()
                cargar_subtipos_desde_db()
                self.cmb_tipo.configure(values=list(SUBTIPOS.keys()))
                _recargar()

        def _renombrar_tipo(tipo):
            dlg = ctk.CTkToplevel(win); dlg.title("Renombrar tipo")
            dlg.geometry("380x140"); dlg.grab_set()
            dlg.bind('<Escape>', lambda e: dlg.destroy())
            ctk.CTkLabel(dlg, text=f"Renombrar '{tipo}':").pack(pady=(14,4))
            ent = ctk.CTkEntry(dlg, width=300); ent.pack(); ent.insert(0, tipo)
            def _ok():
                nuevo = ent.get().strip()
                if not nuevo or nuevo == tipo: dlg.destroy(); return
                conn = get_db_connection(); c = conn.cursor()
                c.execute("UPDATE config_subtipos SET tipo=? WHERE tipo=?", (nuevo, tipo))
                conn.commit(); conn.close()
                cargar_subtipos_desde_db()
                self.cmb_tipo.configure(values=list(SUBTIPOS.keys()))
                dlg.destroy(); _recargar()
            ctk.CTkButton(dlg, text="💾 Renombrar", fg_color="#27ae60", command=_ok).pack(pady=10)

        _recargar()

        # Agregar tipo nuevo
        f_nuevo_tipo = ctk.CTkFrame(win, fg_color="#1e1e1e")
        f_nuevo_tipo.pack(fill="x", padx=12, pady=(0,12))
        ctk.CTkLabel(f_nuevo_tipo, text="Nuevo tipo:",
                     font=("Arial",11,"bold")).pack(anchor="w", padx=10, pady=(8,2))
        f_nt = ctk.CTkFrame(f_nuevo_tipo, fg_color="transparent")
        f_nt.pack(fill="x", padx=10, pady=(0,8))
        ent_tipo = ctk.CTkEntry(f_nt, placeholder_text="Nombre del tipo...", width=220)
        ent_tipo.pack(side="left", padx=4)
        ent_sub0 = ctk.CTkEntry(f_nt, placeholder_text="Primer subtipo...", width=220)
        ent_sub0.pack(side="left", padx=4)
        def _agregar_tipo():
            t = ent_tipo.get().strip(); s = ent_sub0.get().strip()
            if not t or not s:
                messagebox.showwarning("!", "Ingresá el tipo y al menos un subtipo."); return
            conn = get_db_connection(); c = conn.cursor()
            c.execute("INSERT OR IGNORE INTO config_subtipos (tipo, subtipo) VALUES (?,?)", (t, s))
            conn.commit(); conn.close()
            cargar_subtipos_desde_db()
            self.cmb_tipo.configure(values=list(SUBTIPOS.keys()))
            ent_tipo.delete(0,'end'); ent_sub0.delete(0,'end')
            _recargar()
        ctk.CTkButton(f_nt, text="➕ Crear tipo", fg_color="#2980b9",
                      command=_agregar_tipo).pack(side="left", padx=4)

    def _obtener_tecnicos_dict(self):
        clave = f"tecnicos_{_casino_codigo_activo}"
        cached = cache_get(clave)
        if cached:
            return cached
        conn = get_db_connection(); c = conn.cursor()
        c.execute("SELECT nombre, legajo FROM tecnicos ORDER BY nombre")
        rows = c.fetchall(); conn.close()
        por_legajo = {(leg or nombre): nombre for nombre, leg in rows}
        por_nombre = {nombre: (leg or "") for nombre, leg in rows}
        result = (por_legajo, por_nombre)
        cache_set(clave, result, ttl=300)  # 5 minutos
        return result

    def _actualizar_combos_tecnicos(self):
        por_legajo, por_nombre = self._obtener_tecnicos_dict()
        legajos = list(por_legajo.keys()) if por_legajo else ["Sin técnicos"]
        nombres = list(por_nombre.keys()) if por_nombre else ["Sin técnicos"]

        # Combo carga (legajo) — solo si existe y no es None
        if hasattr(self, 'cmb_leg_c') and self.cmb_leg_c is not None:
            self.cmb_leg_c.configure(values=legajos)
            self.cmb_leg_c.set("Legajo...")
        if hasattr(self, 'lbl_nom_c') and self.lbl_nom_c is not None:
            self.lbl_nom_c.configure(text="— Seleccioná técnico", text_color="#aaaaaa")
        self._nom_tec_c = ""
        self._leg_tec_c = ""

        # Actualizar checkboxes multi-técnico de cargar informe
        if hasattr(self, '_tec_vars_carga'):
            conn_r = get_db_connection(); c_r = conn_r.cursor()
            c_r.execute("SELECT nombre, legajo FROM tecnicos ORDER BY nombre")
            tecs = c_r.fetchall(); conn_r.close()
            # Mantener selección actual si el técnico ya existe
            sel_actual = {n for n,(v,_) in self._tec_vars_carga.items() if v.get()}
            self._tec_vars_carga = {}
            for nombre, legajo in tecs:
                var = ctk.BooleanVar(value=(nombre in sel_actual))
                self._tec_vars_carga[nombre] = (var, legajo or "")
            # Si no había selección, auto-seleccionar logueado
            if not sel_actual:
                for nombre, (var, _) in self._tec_vars_carga.items():
                    if nombre.lower() == self.usuario_actual.lower():
                        var.set(True); break
            if hasattr(self, '_actualizar_lbl_tecs_carga'):
                self._actualizar_lbl_tecs_carga()

        # Combo FS — mostrar nombres en vez de legajos
        if hasattr(self, 'cmb_tec_fs') and self.cmb_tec_fs is not None:
            self.cmb_tec_fs.configure(values=nombres)
            self.cmb_tec_fs.set("Técnico...")
        if hasattr(self, 'lbl_nom_fs') and self.lbl_nom_fs is not None:
            self.lbl_nom_fs.configure(text="— Seleccioná técnico", text_color="#aaaaaa")
            self._nom_tec_fs = ""
            self._leg_tec_fs = ""

        # Combo documentación (FakeCmb no tiene configure real, ignorar)
        if hasattr(self, 'cmb_tec_doc') and self.cmb_tec_doc is not None:
            try:
                self.cmb_tec_doc.configure(values=nombres)
                if nombres: self.cmb_tec_doc.set(nombres[0])
            except Exception:
                pass

    def _autorrellenar_tecnico_carga(self, legajo):
        por_legajo, _ = self._obtener_tecnicos_dict()
        nombre = por_legajo.get(legajo, "")
        self._nom_tec_c = nombre; self._leg_tec_c = legajo
        self.lbl_nom_c.configure(text=nombre if nombre else "?", text_color="#ffffff")

    def _autorrellenar_tecnico_fs(self, nombre):
        _, por_nombre = self._obtener_tecnicos_dict()
        legajo = por_nombre.get(nombre, "")
        self._nom_tec_fs = nombre; self._leg_tec_fs = legajo
        self.lbl_nom_fs.configure(text=f"Leg: {legajo}" if legajo else nombre, text_color="#ffffff")

    def agregar_al_lote(self, uid):
        ruta = ruta_app()
        df = self.df_maestro
        df['UID LAYOUT'] = df['UID LAYOUT'].astype(str).str.split('.').str[0].str.strip()
        res = df[df['UID LAYOUT'] == uid]
        if not res.empty:
            m = {"uid": uid, "fab": str(res.iloc[0].get('FABRICANTE', 'N/A')), "mod": str(res.iloc[0].get('MODELO', 'N/A')), "sec": str(res.iloc[0].get('AREA', 'S/D')), "jue": str(res.iloc[0].get('JUEGO', 'N/A'))}
            if not any(x['uid'] == uid for x in self.lote_maquinas): self.lote_maquinas.append(m); self.actualizar_tabla_lote()
            self.ent_uid.delete(0, 'end')

    def actualizar_tabla_lote(self):
        for w in self.frame_lista_maqs.winfo_children(): w.destroy()
        for m in self.lote_maquinas:
            f = ctk.CTkFrame(self.frame_lista_maqs, fg_color="#2b2b2b"); f.pack(fill="x", pady=2, padx=5)
            ctk.CTkLabel(f, text=f"UID: {m['uid']} | {m['fab']}", anchor="w").pack(side="left", padx=10, fill="x", expand=True)
            ctk.CTkButton(f, text="X", width=30, fg_color="#c0392b", command=lambda u=m['uid']: [self.lote_maquinas.remove(next(x for x in self.lote_maquinas if x['uid']==u)), self.actualizar_tabla_lote()]).pack(side="right", padx=5)

    def vaciar_lote(self): self.lote_maquinas = []; self.actualizar_tabla_lote()

    def guardar_lote_completo(self):
        if not self.lote_maquinas: return
        # Obtener técnicos seleccionados
        if hasattr(self, '_tec_vars_carga') and self._tec_vars_carga:
            tecs_sel = [(n,l) for n,(v,l) in self._tec_vars_carga.items() if v.get()]
            if not tecs_sel:
                messagebox.showwarning("!", "Seleccioná al menos un técnico antes de guardar."); return
            self._nom_tec_c = tecs_sel[0][0]
            self._leg_tec_c = tecs_sel[0][1]
            tecnicos_csv = ",".join(n for n,_ in tecs_sel)
        else:
            if not self._nom_tec_c:
                messagebox.showwarning("!", "Seleccioná un técnico antes de guardar."); return
            tecnicos_csv = self._nom_tec_c

        conn = get_db_connection(); c = conn.cursor()
        fecha = datetime.now().strftime("%d/%m/%Y")
        fecha_iso = datetime.now().strftime("%Y-%m-%d")
        turno = self.cmb_turno_c.get()
        casino_id = getattr(self, '_casino_actual_id', 1) or 1
        uids_guardados = []
        for m in self.lote_maquinas:
            if _USAR_POSTGRES:
                c.execute("""
                    INSERT INTO informes (
                        fecha, fecha_iso, uid, fabricante, modelo, juego,
                        legajo, nombre_apellido, tipo_tarea, subtipo, turno,
                        sector, comentarios, tecnicos_csv, casino_id
                    ) VALUES (%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s)
                """, (fecha, fecha_iso, m['uid'], m['fab'], m['mod'], m['jue'],
                      self._leg_tec_c, self._nom_tec_c, self.cmb_tipo.get(),
                      self.cmb_subtipo.get(), turno, m['sec'],
                      self.txt_coment_c.get("0.0","end").strip(), tecnicos_csv, casino_id))
            else:
                c.execute("""
                    INSERT INTO informes (
                        fecha, fecha_iso, uid, fabricante, modelo, juego,
                        legajo, nombre_apellido, tipo_tarea, subtipo, turno,
                        sector, comentarios, tecnicos_csv, casino_id
                    ) VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)
                """, (fecha, fecha_iso, m['uid'], m['fab'], m['mod'], m['jue'],
                      self._leg_tec_c, self._nom_tec_c, self.cmb_tipo.get(),
                      self.cmb_subtipo.get(), turno, m['sec'],
                      self.txt_coment_c.get("0.0","end").strip(), tecnicos_csv, casino_id))
            uids_guardados.append(m['uid'])
        conn.commit(); conn.close()

        registrar_auditoria(self.usuario_actual, self.rol_actual, "Informe", "Crear",
            f"{len(uids_guardados)} informe(s) — UIDs: {', '.join(uids_guardados)} | "
            f"Técnico/s: {tecnicos_csv} | Tipo: {self.cmb_tipo.get()}/{self.cmb_subtipo.get()} | "
            f"Turno: {turno}"
        )

        # Guardar copia del lote ANTES de vaciarlo (necesaria para crear seguimientos)
        self._lote_seg_backup = list(self.lote_maquinas)

        self.vaciar_lote(); messagebox.showinfo("OK", "Guardado en DB")
        cache_invalidar(f"hist_{_casino_codigo_activo}")
        backup_automatico()

        # Crear seguimientos si el checkbox está activo
        # IMPORTANTE: usar uids_guardados (ya guardados antes de vaciar_lote)
        if getattr(self, "_chk_seg_var", None) and self._chk_seg_var.get():
            try:
                motivo_seg = self._ent_seg_motivo.get().strip() or "Sin motivo especificado"
                prioridad  = self._cmb_seg_pri.get()
                fecha_seg  = datetime.now().strftime("%d/%m/%Y %H:%M")
                fecha_iso  = datetime.now().strftime("%Y-%m-%d")
                conn_seg = get_db_connection(); c_seg = conn_seg.cursor()
                # Usar _lote_seg_backup que se guarda ANTES de vaciar_lote
                for m in getattr(self, "_lote_seg_backup", []):
                    uid_m = m.get("uid", "")
                    if not uid_m: continue
                    c_seg.execute("""INSERT INTO seguimientos
                        (uid, fabricante, modelo, sector, motivo, tipo, prioridad,
                         tecnico_origen, fecha_inicio, fecha_iso, estado)
                        VALUES (?,?,?,?,?,?,?,?,?,?,?)""",
                        (uid_m, m.get("fab",""), m.get("mod",""), m.get("sec",""),
                         motivo_seg, "verificacion", prioridad,
                         self._nom_tec_c, fecha_seg, fecha_iso, "activo"))
                conn_seg.commit(); conn_seg.close()
                backup_automatico()
                self.after(100, self._status_tick)
                if hasattr(self, "_seg_scroll"):
                    self._seg_actualizar()
            except Exception as e:
                log_error("guardar_lote_completo.seguimiento", e)

        # Descontar del stock si hay un repuesto vinculado
        stock_id = self._informe_stock_item[0] if hasattr(self, "_informe_stock_item") else None
        if stock_id and uids_guardados:
            try:
                conn_s = get_db_connection(); c_s = conn_s.cursor()
                c_s.execute("SELECT cantidad, descripcion FROM stock_items WHERE id=?", (stock_id,))
                row_s = c_s.fetchone()
                if row_s and row_s[0] > 0:
                    nuevo_s = row_s[0] - 1
                    c_s.execute("UPDATE stock_items SET cantidad=? WHERE id=?", (nuevo_s, stock_id))
                    fecha_s = datetime.now().strftime("%d/%m/%Y %H:%M")
                    uid_ref = uids_guardados[0] if len(uids_guardados) == 1 else ""
                    motivo_s = f"Usado en informe — UIDs: {', '.join(uids_guardados)}"
                    c_s.execute("""INSERT INTO stock_movimientos
                        (item_id,tipo,cantidad_cambio,cantidad_resultante,
                         motivo,referencia_tipo,uid_maquina,tecnico,fecha)
                        VALUES (?,?,?,?,?,?,?,?,?)""",
                        (stock_id, "EGRESO", -1, nuevo_s,
                         motivo_s, "INFORME", uid_ref,
                         self._nom_tec_c, fecha_s))

                    # Registrar en historial del pedido vinculado
                    c_s.execute("""SELECT id, estado FROM pedidos_repuestos
                                   WHERE stock_item_id=?
                                   AND estado NOT IN ('Instalado','Rechazado')
                                   ORDER BY id DESC LIMIT 1""", (stock_id,))
                    ped_row = c_s.fetchone()
                    if ped_row:
                        ped_id, ped_estado = ped_row
                        if nuevo_s == 0:
                            c_s.execute("""UPDATE pedidos_repuestos
                                           SET estado='Instalado', uids_maquinas=?
                                           WHERE id=?""", (uid_ref or "—", ped_id))
                            notas = (f"Stock agotado — último instalado en UID: "
                                     f"{uid_ref or '—'} vía INFORME")
                            estado_nuevo = "Instalado"
                        else:
                            notas = (f"1 unidad instalada en UID: {uid_ref or '—'} "
                                     f"vía INFORME — quedan {nuevo_s} en stock")
                            estado_nuevo = ped_estado
                        c_s.execute("""INSERT INTO pedidos_historial
                            (pedido_id,estado_anterior,estado_nuevo,usuario,fecha,notas)
                            VALUES (?,?,?,?,?,?)""",
                            (ped_id, ped_estado, estado_nuevo,
                             self.usuario_actual, fecha_s, notas))

                    c_s.commit()
                conn_s.close()
                if hasattr(self, "_stock_scroll"):
                    self._stock_actualizar()
            except Exception as e:
                log_error("guardar_lote_completo.stock_egreso", e)

        # Limpiar formulario para el próximo informe
        self._reset_form_carga()

    def _reset_form_carga(self):
        """Limpia el formulario de carga para empezar de cero."""
        try:
            # Limpiar UID
            self.ent_uid.delete(0, 'end')
            # Limpiar técnico
            self.cmb_leg_c.set("Legajo...")
            self.lbl_nom_c.configure(text="— Seleccioná técnico",
                                     text_color="#aaaaaa")
            self._nom_tec_c = ""
            self._leg_tec_c = ""
            # Limpiar comentarios
            self.txt_coment_c.delete("0.0", "end")
            # Resetear tipo y subtipo al primero disponible
            tipos = list(SUBTIPOS.keys())
            if tipos:
                self.cmb_tipo.set(tipos[0])
                self.actualizar_subtipos(tipos[0])
            # Resetear turno al automático
            turno_actual = self._turno_automatico()
            self.cmb_turno_c.set(turno_actual)
            # Limpiar repuesto vinculado
            self._stock_limpiar_sel_informe()
            # Limpiar seguimiento
            if hasattr(self, "_chk_seg_var"):
                self._chk_seg_var.set(False)
                self._toggle_seg_carga()
                self._ent_seg_motivo.delete(0, "end")
                self._cmb_seg_pri.set("Media")
        except Exception as e:
            log_error("_reset_form_carga", e)

    def setup_fs(self):
        paned = ctk.CTkFrame(self.tab_fs, fg_color="transparent"); paned.pack(fill="both", expand=True)
        f_izq = ctk.CTkFrame(paned, width=350); f_izq.pack(side="left", fill="y", padx=10, pady=10)
        ctk.CTkLabel(f_izq, text="REPORTAR SALIDA", font=("Arial", 16, "bold")).pack(pady=10)
        self.fs_uid = ctk.CTkEntry(f_izq, placeholder_text="Buscar UID...", width=250); self.fs_uid.pack(pady=5)
        self.fs_uid.bind("<KeyRelease>", lambda e: self.filtrar_uids(e, self.fs_uid, self.tab_fs))
        self.fs_fab = ctk.CTkEntry(f_izq, placeholder_text="Fabricante", width=250, state="disabled"); self.fs_fab.pack(pady=5)
        self.fs_area = ctk.CTkEntry(f_izq, placeholder_text="Área/Sector", width=250); self.fs_area.pack(pady=5)

        f_turno_fs = ctk.CTkFrame(f_izq, fg_color="transparent"); f_turno_fs.pack(fill="x", padx=5, pady=4)
        ctk.CTkLabel(f_turno_fs, text="Turno:", anchor="w", width=60).pack(side="left")
        self.cmb_turno_fs_entrada = ctk.CTkComboBox(f_turno_fs, values=["Mañana", "Tarde", "Noche"], width=160)
        turno_fs_actual = self._turno_automatico()
        self.cmb_turno_fs_entrada.set(turno_fs_actual)
        self.cmb_turno_fs_entrada.pack(side="left", padx=6)
        colores_turno = {"Mañana": "#f1c40f", "Tarde": "#e67e22", "Noche": "#3498db"}
        self._lbl_turno_fs_auto = ctk.CTkLabel(f_turno_fs, text=f"⏱ {turno_fs_actual}",
                                                text_color=colores_turno.get(turno_fs_actual, "white"),
                                                font=("Arial", 10, "bold"))
        self._lbl_turno_fs_auto.pack(side="left")
        def _on_turno_fs_change(v):
            self._lbl_turno_fs_auto.configure(text=f"✎ {v}", text_color=colores_turno.get(v, "white"))
        self.cmb_turno_fs_entrada.configure(command=_on_turno_fs_change)

        ctk.CTkLabel(f_izq, text="Técnico:", anchor="w", width=250).pack(pady=(5,0))
        f_tec_fs = ctk.CTkFrame(f_izq, fg_color="transparent"); f_tec_fs.pack(fill="x", padx=5, pady=2)
        self.cmb_tec_fs = ctk.CTkComboBox(f_tec_fs, values=["Legajo..."], width=110, command=self._autorrellenar_tecnico_fs); self.cmb_tec_fs.pack(side="left", padx=(0,8))
        self.lbl_nom_fs = ctk.CTkLabel(f_tec_fs, text="— Seleccioná técnico", anchor="w", text_color="#aaaaaa", font=("Arial", 12)); self.lbl_nom_fs.pack(side="left", fill="x", expand=True)
        self.fs_legajo = ctk.CTkEntry(f_izq, width=1); self.fs_legajo.pack_forget()
        self.fs_nombre = ctk.CTkEntry(f_izq, width=1); self.fs_nombre.pack_forget()
        self._nom_tec_fs = ""
        self._leg_tec_fs = ""
        self.fs_motivo = ctk.CTkTextbox(f_izq, width=250, height=80); self.fs_motivo.pack(pady=5)
        self.fs_motivo.bind("<KeyRelease>", lambda e: autocorregir_textbox(self.fs_motivo, e))
        ctk.CTkButton(f_izq, text="🚩 REGISTRAR FS", command=self.guardar_fs, fg_color="#c0392b", height=40).pack(pady=10)
        
        f_der = ctk.CTkFrame(paned); f_der.pack(side="right", fill="both", expand=True, padx=10, pady=10)
        self.scroll_fs = ctk.CTkScrollableFrame(f_der, label_text="Máquinas Fuera de Servicio Actualmente"); self.scroll_fs.pack(fill="both", expand=True)
        self.actualizar_tabla_fs()

    def completar_datos_fs(self, uid):
        if self.df_maestro is None:
            return

        df = self.df_maestro
        res = df[df['UID LAYOUT'] == uid]

        if not res.empty:
            self.fs_fab.configure(state="normal")
            self.fs_fab.delete(0, 'end')
            self.fs_fab.insert(0, str(res.iloc[0].get('FABRICANTE', '')))
            self.fs_fab.configure(state="disabled")

            # MODELO: también lo traemos del maestro para guardarlo en la DB.
            # Lo guardamos en un atributo interno; no hay campo visible en el form
            # porque el técnico no lo edita, es info del maestro.
            self._fs_modelo_actual = str(res.iloc[0].get('MODELO', ''))

            self.fs_area.delete(0, 'end')
            self.fs_area.insert(0, str(res.iloc[0].get('AREA', '')))
        else:
            self._fs_modelo_actual = ""

    def guardar_fs(self):
        uid = self.fs_uid.get()
        if not uid or not self._nom_tec_fs: messagebox.showwarning("!", "Faltan datos o no seleccionaste técnico"); return
        turno_entrada = self.cmb_turno_fs_entrada.get()
        motivo = self.fs_motivo.get("0.0", "end").strip()
        modelo = getattr(self, "_fs_modelo_actual", "") or ""

        conn = get_db_connection(); c = conn.cursor()

        # VALIDACIÓN: no permitir cargar la misma máquina si ya está en FS activa
        ph = "%s" if _USAR_POSTGRES else "?"
        c.execute(f"SELECT COUNT(*) FROM fuera_servicio WHERE uid={ph} AND estado='Activo'", (uid,))
        ya_en_fs = c.fetchone()[0]
        if ya_en_fs:
            conn.close()
            messagebox.showerror("Máquina ya en FS",
                f"La máquina {uid} ya está registrada como Fuera de Servicio activa.\n\n"
                f"Para registrar una nueva FS primero tenés que darla de alta\n"
                f"desde el panel 'Fuera de Servicio → Poner en Servicio'.")
            return

        casino_id = getattr(self, '_casino_actual_id', 1) or 1
        if _USAR_POSTGRES:
            c.execute("INSERT INTO fuera_servicio (uid, fabricante, modelo, fecha_entrada, area, motivo, legajo, tecnico, turno_entrada, casino_id) VALUES (%s,%s,%s,%s,%s,%s,%s,%s,%s,%s)",
                      (uid, self.fs_fab.get(), modelo, datetime.now().strftime("%d/%m/%Y %H:%M"), self.fs_area.get(), motivo, self._leg_tec_fs, self._nom_tec_fs, turno_entrada, casino_id))
        else:
            c.execute("INSERT INTO fuera_servicio (uid, fabricante, modelo, fecha_entrada, area, motivo, legajo, tecnico, turno_entrada, casino_id) VALUES (?,?,?,?,?,?,?,?,?,?)",
                      (uid, self.fs_fab.get(), modelo, datetime.now().strftime("%d/%m/%Y %H:%M"), self.fs_area.get(), motivo, self._leg_tec_fs, self._nom_tec_fs, turno_entrada, casino_id))
        conn.commit(); conn.close()

        # AUDITORÍA
        registrar_auditoria(
            self.usuario_actual, self.rol_actual,
            "Fuera de Servicio", "Alta FS",
            f"UID: {uid} | Modelo: {modelo} | Técnico: {self._nom_tec_fs} | "
            f"Turno: {turno_entrada} | Motivo: {motivo[:200]}"
        )

        cache_invalidar(f"fs_activas_{_casino_codigo_activo}")
        self.actualizar_tabla_fs()
        self.fs_uid.delete(0, 'end')
        self.fs_fab.configure(state="normal"); self.fs_fab.delete(0, 'end'); self.fs_fab.configure(state="disabled")
        self.fs_area.delete(0, 'end')
        self.fs_motivo.delete("0.0", "end")
        self.cmb_tec_fs.set("Legajo...")
        self.lbl_nom_fs.configure(text="— Seleccioná técnico", text_color="#aaaaaa")
        self._nom_tec_fs = ""; self._leg_tec_fs = ""
        self._fs_modelo_actual = ""
        # Log de cambios de FS: registrar el inicio
        try:
            conn_l = get_db_connection(); c_l = conn_l.cursor()
            c_l.execute("SELECT last_insert_rowid()")  # buscar el id recién insertado
            c_l.execute("SELECT id FROM fuera_servicio WHERE uid=? AND estado='Activo' ORDER BY id DESC LIMIT 1", (uid,))
            row_l = c_l.fetchone()
            if row_l:
                c_l.execute("""INSERT INTO log_cambios_fs (fs_id, uid, fecha, usuario, accion, detalle)
                             VALUES (?,?,?,?,?,?)""",
                          (row_l[0], uid,
                           datetime.now().strftime("%d/%m/%Y %H:%M"),
                           self.usuario_actual, "Registro FS",
                           f"Técnico: {self._nom_tec_fs} | Motivo: {motivo[:100]}"))
            conn_l.commit(); conn_l.close()
        except Exception as e:
            log_error("guardar_fs.log_cambios", e)

        messagebox.showinfo("OK", "Reportada FS")
        backup_automatico()

    def _calcular_dias(self, fecha_str):
        try:
            for fmt in ("%d/%m/%Y %H:%M", "%d/%m/%Y"):
                try:
                    entrada = datetime.strptime(fecha_str.strip(), fmt)
                    delta = (datetime.now() - entrada).days
                    return delta
                except: pass
        except Exception as e:
            log_error("_calcular_dias", e)
        return "?"

    def actualizar_tabla_fs(self):
        clave = f"fs_activas_{_casino_codigo_activo}"
        filas = cache_get(clave)
        if filas is None:
            conn = get_db_connection(); c = conn.cursor()
            cond_c, params_c = casino_filter(getattr(self, '_casino_actual_id', 0))
            c.execute(f"""SELECT id, uid, fabricante, modelo, area, motivo, tecnico, fecha_entrada 
                         FROM fuera_servicio WHERE estado='Activo'{cond_c} ORDER BY id DESC""", params_c)
            filas = c.fetchall(); conn.close()
            cache_set(clave, filas, ttl=20)

        for w in self.scroll_fs.winfo_children(): w.destroy()

        if not filas:
            ctk.CTkLabel(self.scroll_fs, text="✅  No hay máquinas en Fuera de Servicio",
                         text_color="#27ae60", font=("Arial", 13)).pack(pady=30)
            return

        for fila in filas:
            fs_id, uid, fab, modelo, area, motivo, tec, fecha_ent = fila
            dias = self._calcular_dias(fecha_ent)
            color_dias = ("#e74c3c" if isinstance(dias, int) and dias >= 14
                          else "#e67e22" if isinstance(dias, int) and dias >= 7
                          else "#27ae60")

            # Card completa
            card = ctk.CTkFrame(self.scroll_fs, fg_color="#2b2b2b", corner_radius=8)
            card.pack(fill="x", pady=4, padx=4)

            # Fila superior — datos
            f_datos = ctk.CTkFrame(card, fg_color="transparent")
            f_datos.pack(fill="x", padx=10, pady=(8, 2))

            # UID más chico (era 110, ahora 85)
            ctk.CTkLabel(f_datos, text=uid, font=("Arial", 13, "bold"),
                         text_color="#f1c40f", width=85, anchor="w").pack(side="left")
            ctk.CTkFrame(f_datos, width=2, height=22, fg_color="#555").pack(side="left", padx=5)

            # Campos fijos: MARCA, MODELO, SECTOR, TÉCNICO, ENTRADA
            # anchos ajustados para dejar más espacio al MOTIVO
            for etiqueta, valor, ancho in [
                ("MARCA",   fab,       70),
                ("MODELO",  modelo,    85),
                ("SECTOR",  area,      65),
                ("TÉCNICO", tec,       80),
                ("ENTRADA", fecha_ent, 108),
            ]:
                fi = ctk.CTkFrame(f_datos, fg_color="transparent")
                fi.pack(side="left", padx=(0, 6))
                ctk.CTkLabel(fi, text=etiqueta, font=("Arial", 9),
                             text_color="#888").pack(anchor="w")
                ctk.CTkLabel(fi, text=str(valor or ""), font=("Arial", 11),
                             width=ancho, anchor="w").pack(anchor="w")

            # MOTIVO — texto truncado + botón ver si es largo
            fi_mot = ctk.CTkFrame(f_datos, fg_color="transparent")
            fi_mot.pack(side="left", padx=(0, 4), fill="x", expand=True)
            ctk.CTkLabel(fi_mot, text="MOTIVO", font=("Arial", 9),
                         text_color="#888").pack(anchor="w")
            motivo_str = str(motivo or "")
            motivo_corto = motivo_str[:120] + "..." if len(motivo_str) > 120 else motivo_str
            ctk.CTkLabel(fi_mot, text=motivo_corto, font=("Arial", 11),
                         anchor="w", wraplength=280, justify="left").pack(anchor="w")
            if len(motivo_str) > 120:
                def _popup_motivo(txt=motivo_str, u=uid):
                    pw = ctk.CTkToplevel()
                    pw.title(f"Motivo FS — UID {u}")
                    pw.geometry("500x280")
                    pw.transient(self); pw.grab_set()
                    tb = ctk.CTkTextbox(pw, font=("Arial", 11), wrap="word")
                    tb.pack(fill="both", expand=True, padx=16, pady=16)
                    tb.insert("0.0", txt)
                    tb.configure(state="disabled")
                ctk.CTkButton(fi_mot, text="👁 ver completo", width=110, height=20,
                              fg_color="#2e4057", font=("Arial", 9),
                              command=_popup_motivo).pack(anchor="w", pady=(2,0))

            # Separador
            ctk.CTkFrame(card, height=1, fg_color="#444").pack(fill="x", padx=10, pady=(3, 0))

            # Fila inferior — botones + recuadro DÍAS FS al lado del plano
            f_btns = ctk.CTkFrame(card, fg_color="transparent")
            f_btns.pack(fill="x", padx=10, pady=(4, 8))

            ctk.CTkButton(f_btns, text="🔧  Ver Detalle / Repuesto",
                          width=210, height=32, font=("Arial", 11),
                          fg_color="#2980b9", hover_color="#1a6fa8",
                          command=lambda i=fs_id, u=uid: self.abrir_detalle_fs(i, u)
                          ).pack(side="left", padx=(0, 6))

            ctk.CTkButton(f_btns, text="✅  Poner en Servicio",
                          width=185, height=32, font=("Arial", 11),
                          fg_color="#27ae60", hover_color="#1e8449",
                          command=lambda u=uid: self.dar_de_alta_uid(u)
                          ).pack(side="left", padx=(0, 6))

            ctk.CTkButton(f_btns, text="📍  Ver en Plano",
                          width=155, height=32, font=("Arial", 11),
                          fg_color="#7d3c98", hover_color="#6c3483",
                          command=lambda u=uid: self._ir_a_plano_uid(u)
                          ).pack(side="left", padx=(0, 6))

            # Recuadro DÍAS FS al lado del botón plano (no es botón, es visual)
            rec_dias = ctk.CTkFrame(f_btns, fg_color="#1e1e1e",
                                    corner_radius=6, border_width=2,
                                    border_color=color_dias)
            rec_dias.pack(side="left", padx=(0, 4))
            ctk.CTkLabel(rec_dias, text=f"{dias}d",
                         font=("Arial", 13, "bold"),
                         text_color=color_dias,
                         width=52, anchor="center").pack(padx=6, pady=4)

        self._filas_fs = {f[1]: f[0] for f in filas}

    def seleccionar_fila_fs(self, celda):
        if celda["row"] > 0:
            self.uid_seleccionado_fs = self.tabla_fs.get_row(celda["row"])[0]
            self.btn_alta_fs.configure(state="normal", fg_color="#2980b9", text=f"ALTA A {self.uid_seleccionado_fs}")

    def _obtener_tecnicos(self):
        conn = get_db_connection(); c = conn.cursor()
        c.execute("SELECT nombre, legajo FROM tecnicos ORDER BY nombre")
        rows = c.fetchall(); conn.close()
        return rows

    def dar_de_alta_uid(self, uid):
        tecnicos = self._obtener_tecnicos()
        turno = self._turno_automatico()

        if not tecnicos:
            messagebox.showwarning("Sin técnicos", "No hay técnicos cargados.\nAndá a la solapa 👷 Técnicos para agregar.")
            return

        win = Toplevel(self)
        win.title(f"Dar de Alta — {uid}")
        win.geometry("380x320")
        win.attributes('-topmost', True)
        win.configure(bg="#1e1e1e")
        win.grab_set()
        win.bind('<Escape>', lambda e: win.destroy())

        ctk.CTkLabel(win, text=f"Dar de alta: {uid}", font=("Arial",14,"bold")).pack(pady=(15,5), padx=20, anchor="w")

        f_turno = ctk.CTkFrame(win, fg_color="transparent"); f_turno.pack(fill="x", padx=20, pady=5)
        ctk.CTkLabel(f_turno, text="Turno (editable):", font=("Arial",12), width=140, anchor="w").pack(side="left")
        colores = {"Mañana": "#f1c40f", "Tarde": "#e67e22", "Noche": "#3498db"}
        cmb_turno_alta = ctk.CTkComboBox(f_turno, values=["Mañana", "Tarde", "Noche"], width=150)
        cmb_turno_alta.set(turno)
        cmb_turno_alta.pack(side="left", padx=8)
        lbl_turno_col = ctk.CTkLabel(f_turno, text=f"⏱ {turno}",
                                     font=("Arial",11,"bold"), text_color=colores.get(turno, "white"))
        lbl_turno_col.pack(side="left", padx=4)
        def _update_turno_color(v): lbl_turno_col.configure(text=f"✎ {v}", text_color=colores.get(v, "white"))
        cmb_turno_alta.configure(command=_update_turno_color)

        ctk.CTkLabel(win, text="Seleccioná el técnico:", font=("Arial",12,"bold")).pack(padx=20, anchor="w", pady=(10,2))
        nombres = [f"{n}  (Leg. {l})" if l else n for n, l in tecnicos]
        nombres_reales = [n for n, l in tecnicos]

        cmb = ctk.CTkComboBox(win, values=nombres, width=330)
        cmb.set(nombres[0])
        cmb.pack(padx=20, pady=4)

        resultado = {"ok": False}

        def confirmar():
            t = cmb_turno_alta.get()
            idx = nombres.index(cmb.get()) if cmb.get() in nombres else 0
            tec_nombre = nombres_reales[idx]
            conn = get_db_connection(); c = conn.cursor()
            c.execute("""UPDATE fuera_servicio 
                         SET estado='Reparada', fecha_alta=?, tecnico_alta=?, turno_alta=? 
                         WHERE uid=? AND estado='Activo'""",
                      (datetime.now().strftime("%d/%m/%Y %H:%M"), tec_nombre, t, uid))
            conn.commit(); conn.close()

            # AUDITORÍA
            registrar_auditoria(
                self.usuario_actual, self.rol_actual,
                "Fuera de Servicio", "Alta (Reparada)",
                f"UID: {uid} | Técnico alta: {tec_nombre} | Turno: {t}"
            )
            # Log de cambios de FS
            try:
                conn_log = get_db_connection(); c_log = conn_log.cursor()
                c_log.execute("SELECT id FROM fuera_servicio WHERE uid=? AND estado='Reparada' ORDER BY id DESC LIMIT 1", (uid,))
                row_l = c_log.fetchone()
                if row_l:
                    c_log.execute("""INSERT INTO log_cambios_fs (fs_id, uid, fecha, usuario, accion, detalle)
                                 VALUES (?,?,?,?,?,?)""",
                              (row_l[0], uid,
                               datetime.now().strftime("%d/%m/%Y %H:%M"),
                               self.usuario_actual, "Alta / Vuelta a servicio",
                               f"Técnico: {tec_nombre} | Turno: {t}"))
                conn_log.commit(); conn_log.close()
            except Exception as e:
                log_error("dar_de_alta_uid.log", e)

            resultado["ok"] = True
            win.destroy()

        def cancelar(): win.destroy()

        f_btn = ctk.CTkFrame(win, fg_color="transparent"); f_btn.pack(pady=20)
        ctk.CTkButton(f_btn, text="✅ Confirmar Alta", fg_color="#27ae60", width=160, command=confirmar).pack(side="left", padx=8)
        ctk.CTkButton(f_btn, text="Cancelar", fg_color="#555555", width=120, command=cancelar).pack(side="left", padx=8)

        win.wait_window()

        if resultado["ok"]:
            self.actualizar_tabla_fs()
            self.actualizar_reparadas()
            self.actualizar_lista_detalle()
            messagebox.showinfo("✅", f"Máquina {uid} dada de alta.\nTurno: {cmb_turno_alta.get()}")
            backup_automatico()

    def dar_de_alta(self):
        if not self.uid_seleccionado_fs: return
        self.dar_de_alta_uid(self.uid_seleccionado_fs)

    def setup_tecnicos(self):
        paned = ctk.CTkFrame(self.tab_tecnicos, fg_color="transparent")
        paned.pack(fill="both", expand=True)

        f_izq = ctk.CTkFrame(paned, width=340, fg_color="#1a1a1a")
        f_izq.pack(side="left", fill="y", padx=(10,5), pady=10)
        f_izq.pack_propagate(False)

        ctk.CTkLabel(f_izq, text="AGREGAR TÉCNICO",
                     font=("Arial",14,"bold")).pack(pady=(15,10))

        ctk.CTkLabel(f_izq, text="Nombre y Apellido *",
                     font=("Arial",11), anchor="w").pack(anchor="w", padx=20)
        self.ent_tec_nombre = ctk.CTkEntry(
            f_izq, placeholder_text="Ej: Juan Pérez", width=290)
        self.ent_tec_nombre.pack(pady=(2,8), padx=20)

        # Solo letras + capitalización automática
        def _validar_nombre(event):
            widget = event.widget
            texto = widget.get()
            limpio = "".join(c for c in texto if c.isalpha() or c == " ")
            if limpio != texto:
                pos = widget.index("insert")
                widget.delete(0, "end")
                widget.insert(0, limpio)
                widget.icursor(min(pos, len(limpio)))
            capitalizado = limpio.title()
            if capitalizado != limpio and limpio:
                pos = widget.index("insert")
                widget.delete(0, "end")
                widget.insert(0, capitalizado)
                widget.icursor(min(pos, len(capitalizado)))
        self.ent_tec_nombre.bind("<KeyRelease>", _validar_nombre)

        ctk.CTkLabel(f_izq, text="Legajo *  (solo números)",
                     font=("Arial",11), anchor="w").pack(anchor="w", padx=20)
        self.ent_tec_legajo = ctk.CTkEntry(
            f_izq, placeholder_text="Nº de legajo", width=290)
        self.ent_tec_legajo.pack(pady=(2,8), padx=20)

        # Solo números en legajo
        def _validar_legajo(event):
            widget = event.widget
            texto = widget.get()
            solo_nums = "".join(c for c in texto if c.isdigit())
            if solo_nums != texto:
                pos = widget.index("insert")
                widget.delete(0, "end")
                widget.insert(0, solo_nums)
                widget.icursor(min(pos, len(solo_nums)))
        self.ent_tec_legajo.bind("<KeyRelease>", _validar_legajo)

        ctk.CTkLabel(f_izq, text="Fecha de nacimiento (opcional)",
                     font=("Arial",11), anchor="w").pack(anchor="w", padx=20)
        f_fecha = ctk.CTkFrame(f_izq, fg_color="transparent")
        f_fecha.pack(anchor="w", padx=20, pady=(2,8))
        self.ent_tec_fecha_nac = ctk.CTkEntry(
            f_fecha, placeholder_text="dd/mm/aaaa", width=200)
        self.ent_tec_fecha_nac.pack(side="left")
        ctk.CTkButton(f_fecha, text="📅", width=34,
                      command=lambda: self.elegir_fecha(self.ent_tec_fecha_nac)
                      ).pack(side="left", padx=4)

        ctk.CTkLabel(f_izq, text="Email (para notificaciones):",
                     font=("Arial",11), anchor="w").pack(padx=20, anchor="w", pady=(8,2))
        self.ent_tec_mail = ctk.CTkEntry(f_izq, placeholder_text="nombre@casino.com.ar", width=290)
        self.ent_tec_mail.pack(padx=20, pady=(0,4))

        ctk.CTkButton(f_izq, text="➕ Agregar técnico",
                      fg_color="#27ae60", width=290,
                      command=self.agregar_tecnico).pack(pady=15, padx=20)
        ctk.CTkLabel(f_izq,
                     text="Para eliminar un técnico\nhacé click en ✖ en la lista →",
                     font=("Arial",11), text_color="#888888").pack(pady=10)

        f_der = ctk.CTkFrame(paned, fg_color="transparent")
        f_der.pack(side="right", fill="both", expand=True, padx=(5,10), pady=10)
        ctk.CTkLabel(f_der, text="TÉCNICOS REGISTRADOS",
                     font=("Arial",14,"bold")).pack(pady=(10,5))
        self.scroll_tec = ctk.CTkScrollableFrame(f_der)
        self.scroll_tec.pack(fill="both", expand=True)
        self.actualizar_lista_tecnicos()

    def agregar_tecnico(self):
        nombre = self.ent_tec_nombre.get().strip()
        legajo = self.ent_tec_legajo.get().strip()
        fecha_nac = self.ent_tec_fecha_nac.get().strip()

        if not nombre:
            messagebox.showwarning("Campo requerido", "El nombre y apellido es obligatorio."); return
        if not legajo:
            messagebox.showwarning("Campo requerido", "El legajo es obligatorio."); return
        if not legajo.isdigit():
            messagebox.showwarning("Legajo inválido", "El legajo debe contener solo números."); return

        # Validar formato de fecha si se ingresó
        if fecha_nac:
            try:
                datetime.strptime(fecha_nac, "%d/%m/%Y")
            except ValueError:
                messagebox.showwarning("!", "Fecha inválida. Usá el formato dd/mm/aaaa."); return

        # Verificar que el legajo no esté duplicado
        conn = get_db_connection(); c = conn.cursor()
        c.execute("SELECT id FROM tecnicos WHERE legajo=?", (legajo,))
        if c.fetchone():
            conn.close()
            messagebox.showwarning("Legajo duplicado",
                                   f"El legajo {legajo} ya está asignado a otro técnico."); return
        conn.close()

        try:
            conn = get_db_connection(); c = conn.cursor()
            c.execute("INSERT INTO tecnicos (nombre, legajo, fecha_nacimiento, mail) VALUES (?,?,?,?)",
                      (nombre, legajo, fecha_nac, getattr(self, 'ent_tec_mail', None) and self.ent_tec_mail.get().strip() or ""))
            conn.commit(); conn.close()
            self.ent_tec_nombre.delete(0, 'end')
            self.ent_tec_legajo.delete(0, 'end')
            self.ent_tec_fecha_nac.delete(0, 'end')
            if hasattr(self, 'ent_tec_mail'): self.ent_tec_mail.delete(0, 'end')
            self.actualizar_lista_tecnicos()
            self._actualizar_combos_tecnicos()
        except sqlite3.IntegrityError:
            messagebox.showwarning("!", f"'{nombre}' ya está en la lista.")

    def actualizar_lista_tecnicos(self):
        conn = get_db_connection(); c = conn.cursor()
        c.execute("SELECT id, nombre, legajo, fecha_nacimiento FROM tecnicos ORDER BY nombre")
        rows = c.fetchall(); conn.close()

        for w in self.scroll_tec.winfo_children(): w.destroy()

        if not rows:
            ctk.CTkLabel(self.scroll_tec, text="No hay técnicos cargados todavía.",
                         text_color="#888888", font=("Arial",12)).pack(pady=20)
            return

        for tec_id, nombre, legajo, fecha_nac in rows:
            row = ctk.CTkFrame(self.scroll_tec, fg_color="#2b2b2b", corner_radius=6)
            row.pack(fill="x", pady=3, padx=5)

            f_info = ctk.CTkFrame(row, fg_color="transparent")
            f_info.pack(side="left", fill="x", expand=True, padx=12, pady=8)

            ctk.CTkLabel(f_info, text=nombre,
                         font=("Arial",13,"bold"), anchor="w").pack(anchor="w")

            detalles = []
            if legajo:    detalles.append(f"Leg. {legajo}")
            if fecha_nac: detalles.append(f"Nac. {fecha_nac}")
            if detalles:
                ctk.CTkLabel(f_info, text="  ".join(detalles),
                             font=("Arial",10), text_color="#aaaaaa",
                             anchor="w").pack(anchor="w")

            ctk.CTkButton(row, text="✖", width=35, height=28,
                          fg_color="#c0392b",
                          command=lambda i=tec_id, n=nombre: self.eliminar_tecnico(i, n)
                          ).pack(side="right", padx=8, pady=4)

            ctk.CTkButton(row, text="✏", width=35, height=28,
                          fg_color="#2980b9",
                          command=lambda i=tec_id, n=nombre, l=legajo, f=fecha_nac: self.editar_tecnico(i, n, l, f)
                          ).pack(side="right", padx=(0,4), pady=4)

    def eliminar_tecnico(self, tec_id, nombre):
        if not messagebox.askyesno("Confirmar", f"¿Eliminar a {nombre}?\nEsta acción no se puede deshacer."):
            return
        try:
            conn = get_db_connection(); c = conn.cursor()
            c.execute("DELETE FROM tecnicos WHERE id=?", (tec_id,))
            conn.commit(); conn.close()
            self.actualizar_lista_tecnicos()
            self._actualizar_combos_tecnicos()
        except Exception as e:
            messagebox.showerror("Error", f"No se pudo eliminar: {e}")

    def editar_tecnico(self, tec_id, nombre, legajo, fecha_nac):
        # Obtener mail actual
        try:
            conn = get_db_connection(); c = conn.cursor()
            c.execute("SELECT mail FROM tecnicos WHERE id=%s" if _USAR_POSTGRES else "SELECT mail FROM tecnicos WHERE id=?", (tec_id,))
            row = c.fetchone()
            mail_actual = row[0] if row and row[0] else ""
            conn.close()
        except:
            mail_actual = ""

        popup = ctk.CTkToplevel(self)
        popup.title("Editar Técnico")
        popup.geometry("400x420")
        popup.transient(self)
        popup.grab_set()

        ctk.CTkLabel(popup, text="EDITAR TÉCNICO", font=("Arial",14,"bold")).pack(pady=(15,10))

        ctk.CTkLabel(popup, text="Nombre y Apellido *", anchor="w").pack(anchor="w", padx=20)
        ent_nombre = ctk.CTkEntry(popup, width=340)
        ent_nombre.insert(0, nombre or "")
        ent_nombre.pack(pady=(2,8), padx=20)

        ctk.CTkLabel(popup, text="Legajo *", anchor="w").pack(anchor="w", padx=20)
        ent_legajo = ctk.CTkEntry(popup, width=340)
        ent_legajo.insert(0, legajo or "")
        ent_legajo.pack(pady=(2,8), padx=20)

        ctk.CTkLabel(popup, text="Fecha de nacimiento (opcional)", anchor="w").pack(anchor="w", padx=20)
        f_fecha = ctk.CTkFrame(popup, fg_color="transparent")
        f_fecha.pack(anchor="w", padx=20, pady=(2,8))
        ent_fecha = ctk.CTkEntry(f_fecha, placeholder_text="dd/mm/aaaa", width=260)
        ent_fecha.insert(0, fecha_nac or "")
        ent_fecha.pack(side="left")

        def _elegir_fecha_popup():
            cal_win = ctk.CTkToplevel(popup)
            cal_win.title("Seleccionar fecha")
            cal_win.transient(popup)
            cal_win.grab_set()
            cal_win.resizable(False, False)
            from tkcalendar import Calendar as Cal
            cal = Cal(cal_win, selectmode='day', date_pattern='dd/mm/yyyy', locale='es_AR')
            cal.pack(padx=10, pady=10)
            def _ok():
                ent_fecha.delete(0, 'end')
                ent_fecha.insert(0, cal.get_date())
                cal_win.destroy()
            ctk.CTkButton(cal_win, text="Seleccionar", command=_ok).pack(pady=(0,10))

        ctk.CTkButton(f_fecha, text="📅", width=34, command=_elegir_fecha_popup).pack(side="left", padx=4)

        ctk.CTkLabel(popup, text="Email (para notificaciones)", anchor="w").pack(anchor="w", padx=20)
        ent_mail = ctk.CTkEntry(popup, placeholder_text="nombre@casino.com.ar", width=340)
        ent_mail.insert(0, mail_actual)
        ent_mail.pack(pady=(2,8), padx=20)

        def _guardar():
            nuevo_nombre = ent_nombre.get().strip()
            nuevo_legajo = ent_legajo.get().strip()
            nueva_fecha = ent_fecha.get().strip()
            nuevo_mail = ent_mail.get().strip()
            if not nuevo_nombre or not nuevo_legajo:
                messagebox.showwarning("!", "Nombre y legajo son obligatorios."); return
            if nueva_fecha:
                try:
                    datetime.strptime(nueva_fecha, "%d/%m/%Y")
                except ValueError:
                    messagebox.showwarning("!", "Fecha inválida. Usá el formato dd/mm/aaaa."); return
            try:
                conn = get_db_connection(); c = conn.cursor()
                if _USAR_POSTGRES:
                    c.execute("UPDATE tecnicos SET nombre=%s, legajo=%s, fecha_nacimiento=%s, mail=%s WHERE id=%s",
                              (nuevo_nombre, nuevo_legajo, nueva_fecha, nuevo_mail, tec_id))
                else:
                    c.execute("UPDATE tecnicos SET nombre=?, legajo=?, fecha_nacimiento=?, mail=? WHERE id=?",
                              (nuevo_nombre, nuevo_legajo, nueva_fecha, nuevo_mail, tec_id))
                conn.commit(); conn.close()
                popup.destroy()
                cache_invalidar(f"tecnicos_{_casino_codigo_activo}")
                self.actualizar_lista_tecnicos()
                self._actualizar_combos_tecnicos()
            except Exception as e:
                messagebox.showerror("Error", f"No se pudo guardar: {e}")

        ctk.CTkButton(popup, text="💾 Guardar cambios", fg_color="#27ae60",
                      width=340, command=_guardar).pack(pady=15, padx=20)

    def setup_detalle_fs(self):
        self._detalle_fs_id = None
        self._detalle_uid = None

        paned = ctk.CTkFrame(self.tab_detalle_fs, fg_color="transparent")
        paned.pack(fill="both", expand=True)

        f_izq = ctk.CTkFrame(paned, width=360, fg_color="#1a1a1a")
        f_izq.pack(side="left", fill="y", padx=(10,5), pady=10)
        f_izq.pack_propagate(False)

        ctk.CTkLabel(f_izq, text="MÁQUINAS FS ACTIVAS", font=("Arial",13,"bold"), text_color="#e74c3c").pack(pady=(10,4))

        self.busc_det = ctk.CTkEntry(f_izq, placeholder_text="Buscar UID...", width=320)
        self.busc_det.pack(padx=10, pady=(0,6))
        self.busc_det.bind("<KeyRelease>", lambda e: self.actualizar_lista_detalle())

        self.scroll_lista_det = ctk.CTkScrollableFrame(f_izq, fg_color="transparent")
        self.scroll_lista_det.pack(fill="both", expand=True, padx=5, pady=5)

        f_der = ctk.CTkFrame(paned, fg_color="transparent")
        f_der.pack(side="right", fill="both", expand=True, padx=(5,10), pady=10)

        top = ctk.CTkFrame(f_der, fg_color="transparent")
        top.pack(fill="x", pady=(0,5))
        self.lbl_detalle_titulo = ctk.CTkLabel(top, text="← Seleccioná una máquina de la lista",
                                                font=("Arial", 14, "bold"), text_color="#aaaaaa")
        self.lbl_detalle_titulo.pack(side="left")
        self.btn_alta_detalle = ctk.CTkButton(top, text="✅ DAR DE ALTA", fg_color="#27ae60",
                                               state="disabled", command=self.dar_de_alta_desde_detalle)
        self.btn_alta_detalle.pack(side="right", padx=5)
        self.btn_plano_detalle = ctk.CTkButton(top, text="📍 Ver en Plano", fg_color="#7d3c98",
                                                state="disabled", 
                                                command=lambda: self._ir_a_plano_uid(self._detalle_uid or ""))
        self.btn_plano_detalle.pack(side="right", padx=5)

        self.frame_info_det = ctk.CTkFrame(f_der, fg_color="#1e1e1e")
        self.frame_info_det.pack(fill="x", pady=5)
        self.lbl_info_uid    = ctk.CTkLabel(self.frame_info_det, text="UID: —", font=("Arial",13))
        self.lbl_info_uid.grid(row=0, column=0, padx=12, pady=5, sticky="w")
        self.lbl_info_fab    = ctk.CTkLabel(self.frame_info_det, text="Marca: —", font=("Arial",13))
        self.lbl_info_fab.grid(row=0, column=1, padx=12, pady=5, sticky="w")
        self.lbl_info_modelo = ctk.CTkLabel(self.frame_info_det, text="Modelo: —", font=("Arial",13))
        self.lbl_info_modelo.grid(row=0, column=2, padx=12, pady=5, sticky="w")
        self.lbl_info_area   = ctk.CTkLabel(self.frame_info_det, text="Sector: —", font=("Arial",13))
        self.lbl_info_area.grid(row=0, column=3, padx=12, pady=5, sticky="w")
        self.lbl_info_dias   = ctk.CTkLabel(self.frame_info_det, text="Días FS: —", font=("Arial",13,"bold"))
        self.lbl_info_dias.grid(row=0, column=4, padx=12, pady=5, sticky="w")
        self.lbl_info_motivo = ctk.CTkLabel(self.frame_info_det, text="Motivo: —", font=("Arial",12), text_color="#aaaaaa")
        self.lbl_info_motivo.grid(row=1, column=0, columnspan=5, padx=12, pady=(0,8), sticky="w")

        f_estado = ctk.CTkFrame(f_der, fg_color="transparent")
        f_estado.pack(fill="x", pady=5)
        ctk.CTkLabel(f_estado, text="Estado del repuesto:", font=("Arial",13,"bold"), width=180, anchor="w").pack(side="left")
        self.cmb_estado_rep = ctk.CTkComboBox(f_estado, width=300,
            values=["Sin gestión", "Diagnóstico en curso", "Pedido enviado", "En tránsito", "Recibido - pendiente instalar", "Instalado"])
        self.cmb_estado_rep.set("Sin gestión")
        self.cmb_estado_rep.pack(side="left", padx=10)

        ctk.CTkLabel(f_der, text="Notas / Observaciones:", font=("Arial",13,"bold"), anchor="w").pack(fill="x", pady=(10,2))
        self.txt_notas_det = ctk.CTkTextbox(f_der, height=130)
        self.txt_notas_det.pack(fill="x", pady=2)

        # ── Archivo adjunto — colapsable, oculto por defecto ─────────────
        f_arch_toggle = ctk.CTkFrame(f_der, fg_color="transparent")
        f_arch_toggle.pack(fill="x", pady=(4, 0))
        self._btn_arch_toggle = ctk.CTkButton(
            f_arch_toggle, text="📎 Adjuntar archivo  ▼",
            width=200, height=28, font=("Arial", 11),
            fg_color="#444444", hover_color="#555555",
            command=self._toggle_bloque_archivo_fs)
        self._btn_arch_toggle.pack(side="left")
        self.lbl_archivo_det_mini = ctk.CTkLabel(
            f_arch_toggle, text="", font=("Arial", 10),
            text_color="#3498db")
        self.lbl_archivo_det_mini.pack(side="left", padx=10)

        # Bloque completo — oculto hasta que el usuario lo abra
        self._f_arch_det = ctk.CTkFrame(f_der, fg_color="#1a1a22", corner_radius=6)
        # No se packea acá — se muestra/oculta con _toggle_bloque_archivo_fs
        ctk.CTkLabel(self._f_arch_det, text="Archivo adjunto:",
                     font=("Arial", 12, "bold"), anchor="w").pack(anchor="w", padx=10, pady=(8,2))
        f_arch_btns = ctk.CTkFrame(self._f_arch_det, fg_color="transparent")
        f_arch_btns.pack(fill="x", padx=10, pady=(0, 8))
        ctk.CTkButton(f_arch_btns, text="📎 Adjuntar", width=120,
                      command=self.adjuntar_archivo_fs).pack(side="left", padx=(0,6))
        ctk.CTkButton(f_arch_btns, text="📂 Abrir", width=100,
                      fg_color="#555555", command=self.abrir_archivo_fs).pack(side="left", padx=4)
        self.lbl_archivo_det = ctk.CTkLabel(f_arch_btns, text="Sin archivo adjunto",
                                            text_color="#888888", font=("Arial", 11))
        self.lbl_archivo_det.pack(side="left", padx=10)
        self._arch_bloque_visible = False

        ctk.CTkButton(f_der, text="💾 GUARDAR DETALLE", fg_color="#27ae60", height=42,
                      command=self.guardar_detalle_fs).pack(pady=12)

        # ── Repuestos documentados ────────────────────────────────────────
        ctk.CTkFrame(f_der, height=1, fg_color="#c9a84c").pack(fill="x", pady=(4,6))
        f_rep_head = ctk.CTkFrame(f_der, fg_color="transparent")
        f_rep_head.pack(fill="x")
        ctk.CTkLabel(f_rep_head, text="🔩  Repuestos / Partes documentadas",
                     font=("Arial",12,"bold"), text_color="#c9a84c").pack(side="left")
        ctk.CTkButton(f_rep_head, text="➕ Agregar repuesto", height=26,
                      fg_color="#e67e22", width=150,
                      command=lambda: self._agregar_repuesto_fs(None, None)).pack(side="right")
        if self.rol_actual in ("admin","supervisor"):
            ctk.CTkButton(f_rep_head, text="📦 Pedir repuesto", height=26,
                          fg_color="#8e44ad", hover_color="#7d3c98", width=140,
                          command=lambda: self._ped_crear_desde_uid(
                              getattr(self,"_detalle_rep_uid",""), "FS",
                              getattr(self,"_detalle_rep_fs_id",0) or 0)
                          ).pack(side="right", padx=(0,4))

        self._scroll_repuestos_fs = ctk.CTkScrollableFrame(f_der, fg_color="transparent", height=180)
        self._scroll_repuestos_fs.pack(fill="x", pady=4)
        ctk.CTkLabel(self._scroll_repuestos_fs,
                     text="Seleccioná una FS para ver sus repuestos.",
                     text_color="#444444", font=("Arial",10)).pack(pady=6)

        # ── Historial de cambios de esta FS ──────────────────────────
        ctk.CTkFrame(f_der, height=1, fg_color="#333").pack(fill="x", pady=(4,8))
        ctk.CTkLabel(f_der, text="📋  Historial de cambios",
                     font=("Arial",12,"bold"), text_color="#c9a84c").pack(anchor="w")
        self._scroll_log_fs = ctk.CTkScrollableFrame(f_der, fg_color="transparent", height=120)
        self._scroll_log_fs.pack(fill="x", pady=4)
        ctk.CTkLabel(self._scroll_log_fs, text="Seleccioná una máquina para ver su historial.",
                     text_color="#444444", font=("Arial",10)).pack(pady=6)

        self.actualizar_lista_detalle()

    def actualizar_lista_detalle(self):
        busq = self.busc_det.get().strip().lower() if hasattr(self, 'busc_det') else ""
        for w in self.scroll_lista_det.winfo_children(): w.destroy()

        conn = get_db_connection(); c = conn.cursor()
        c.execute("""SELECT fs.id, fs.uid, fs.fabricante, fs.modelo, fs.area, fs.fecha_entrada, 
                            COALESCE(d.estado_repuesto, 'Sin gestión')
                     FROM fuera_servicio fs
                     LEFT JOIN detalle_fs d ON d.fs_id = fs.id
                     WHERE fs.estado='Activo' ORDER BY fs.id DESC""")
        filas = c.fetchall(); conn.close()

        if busq:
            filas = [f for f in filas if busq in f[1].lower()]

        COLORES_ESTADO = {
            "Sin gestión":               "#555555",
            "Diagnóstico en curso":      "#8e44ad",
            "Pedido enviado":            "#2980b9",
            "En tránsito":               "#e67e22",
            "Recibido - pendiente instalar": "#27ae60",
            "Instalado":                 "#1abc9c",
        }

        for fs_id, uid, fab, modelo, area, fecha_ent, est_rep in filas:
            dias = self._calcular_dias(fecha_ent)
            color_dias = "#e74c3c" if isinstance(dias,int) and dias>=14 else ("#e67e22" if isinstance(dias,int) and dias>=7 else "#27ae60")
            color_est  = COLORES_ESTADO.get(est_rep, "#555555")
            es_seleccionada = (fs_id == self._detalle_fs_id)

            card = ctk.CTkFrame(self.scroll_lista_det,
                                fg_color="#2e4a6e" if es_seleccionada else "#2b2b2b",
                                border_width=2 if es_seleccionada else 0,
                                border_color="#3498db" if es_seleccionada else "#2b2b2b",
                                cursor="hand2")
            card.pack(fill="x", pady=3, padx=3)

            f1 = ctk.CTkFrame(card, fg_color="transparent"); f1.pack(fill="x", padx=8, pady=(6,0))
            ctk.CTkLabel(f1, text=uid, font=("Arial",13,"bold")).pack(side="left")
            ctk.CTkLabel(f1, text=f"{dias}d", font=("Arial",12,"bold"), text_color=color_dias).pack(side="right")

            # Línea con marca + modelo + sector
            info_maquina = f"{fab or '—'}"
            if modelo: info_maquina += f"  ·  {modelo}"
            info_maquina += f"  |  {area or '—'}"

            f2 = ctk.CTkFrame(card, fg_color="transparent"); f2.pack(fill="x", padx=8)
            ctk.CTkLabel(f2, text=info_maquina, font=("Arial",11), text_color="#bbbbbb").pack(side="left")

            f3 = ctk.CTkFrame(card, fg_color="transparent"); f3.pack(fill="x", padx=8, pady=(2,6))
            ctk.CTkLabel(f3, text=f"● {est_rep}", font=("Arial",11,"bold"), text_color=color_est).pack(side="left")

            for widget in [card, f1, f2, f3]:
                widget.bind("<Button-1>", lambda e, i=fs_id, u=uid: self.abrir_detalle_fs(i, u))

    def abrir_detalle_fs(self, fs_id, uid):
        self._detalle_fs_id = fs_id
        self._detalle_uid = uid

        conn = get_db_connection(); c = conn.cursor()
        c.execute("SELECT uid, fabricante, modelo, area, motivo, fecha_entrada FROM fuera_servicio WHERE id=?", (fs_id,))
        row = c.fetchone()
        c.execute("SELECT estado_repuesto, notas, archivo_path FROM detalle_fs WHERE fs_id=?", (fs_id,))
        det = c.fetchone()
        conn.close()

        if not row: return
        uid_v, fab, modelo, area, motivo, fecha_ent = row
        dias = self._calcular_dias(fecha_ent)

        self.lbl_detalle_titulo.configure(text=f"Detalle → UID: {uid_v}", text_color="white")
        self.lbl_info_uid.configure(text=f"UID: {uid_v}")
        self.lbl_info_fab.configure(text=f"Marca: {fab or '—'}")
        self.lbl_info_modelo.configure(text=f"Modelo: {modelo or '—'}")
        self.lbl_info_area.configure(text=f"Sector: {area or '—'}")
        color_dias = "#e74c3c" if isinstance(dias,int) and dias>=14 else ("#e67e22" if isinstance(dias,int) and dias>=7 else "#27ae60")
        self.lbl_info_dias.configure(text=f"Días FS: {dias}", text_color=color_dias)
        self.lbl_info_motivo.configure(text=f"Motivo: {motivo or '—'}")
        self.btn_alta_detalle.configure(state="normal")
        self.btn_plano_detalle.configure(state="normal")

        self.txt_notas_det.delete("0.0", "end")
        self._archivo_det_path = None

        # Colapsar el bloque de archivo al cambiar de máquina
        if hasattr(self, '_arch_bloque_visible') and self._arch_bloque_visible:
            self._f_arch_det.pack_forget()
            self._btn_arch_toggle.configure(text="📎 Adjuntar archivo  ▼")
            self._arch_bloque_visible = False

        if det:
            self.cmb_estado_rep.set(det[0] or "Sin gestión")
            self.txt_notas_det.insert("0.0", det[1] or "")
            self._archivo_det_path = det[2]
            nombre_arch = os.path.basename(det[2]) if det[2] else ""
            self.lbl_archivo_det.configure(text=nombre_arch or "Sin archivo adjunto",
                                           text_color="#3498db" if det[2] else "#888888")
            # Mini-label junto al botón toggle
            if hasattr(self, 'lbl_archivo_det_mini'):
                self.lbl_archivo_det_mini.configure(
                    text=f"📎 {nombre_arch}" if nombre_arch else "")
        else:
            self.cmb_estado_rep.set("Sin gestión")
            self.lbl_archivo_det.configure(text="Sin archivo adjunto", text_color="#888888")
            if hasattr(self, 'lbl_archivo_det_mini'):
                self.lbl_archivo_det_mini.configure(text="")

        self.actualizar_lista_detalle()
        self.tabview.set("🔧 Detalle / Repuesto")
        self._mostrar_log_fs(fs_id, uid)
        # Cargar repuestos de esta FS
        self._cargar_repuestos_fs(fs_id, uid)

    def guardar_detalle_fs(self):
        if not self._detalle_fs_id:
            messagebox.showwarning("!", "No hay máquina seleccionada.")
            return
        estado = self.cmb_estado_rep.get()
        notas = self.txt_notas_det.get("0.0", "end").strip()
        archivo = getattr(self, '_archivo_det_path', None)
        conn = get_db_connection(); c = conn.cursor()

        # Leer estado anterior para loguear el cambio
        c.execute("SELECT estado_repuesto, notas FROM detalle_fs WHERE fs_id=?",
                  (self._detalle_fs_id,))
        anterior = c.fetchone()
        estado_ant = anterior[0] if anterior else "—"

        c.execute("INSERT INTO detalle_fs (fs_id, estado_repuesto, notas, archivo_path) VALUES (?,?,?,?) ON CONFLICT(fs_id) DO UPDATE SET estado_repuesto=excluded.estado_repuesto, notas=excluded.notas, archivo_path=excluded.archivo_path",
                  (self._detalle_fs_id, estado, notas, archivo))

        # Registrar en log de cambios
        detalle_log = []
        if estado != estado_ant:
            detalle_log.append(f"Estado repuesto: '{estado_ant}' → '{estado}'")
        if notas:
            detalle_log.append(f"Notas actualizadas")
        if detalle_log:
            c.execute("""INSERT INTO log_cambios_fs (fs_id, uid, fecha, usuario, accion, detalle)
                         VALUES (?,?,?,?,?,?)""",
                      (self._detalle_fs_id, self._detalle_uid,
                       datetime.now().strftime("%d/%m/%Y %H:%M"),
                       self.usuario_actual, "Actualización detalle",
                       " | ".join(detalle_log)))

        conn.commit(); conn.close()
        messagebox.showinfo("✅", "Detalle guardado correctamente.")
        self.actualizar_lista_detalle()
        # Refrescar log si está visible
        if hasattr(self, '_scroll_log_fs'):
            self._mostrar_log_fs(self._detalle_fs_id, self._detalle_uid)

    def _toggle_bloque_archivo_fs(self):
        """Muestra u oculta el bloque de archivo adjunto."""
        if not hasattr(self, '_arch_bloque_visible'):
            self._arch_bloque_visible = False
        if self._arch_bloque_visible:
            self._f_arch_det.pack_forget()
            self._btn_arch_toggle.configure(text="📎 Adjuntar archivo  ▼")
            self._arch_bloque_visible = False
        else:
            self._f_arch_det.pack(fill="x", pady=(2, 6))
            self._btn_arch_toggle.configure(text="📎 Adjuntar archivo  ▲")
            self._arch_bloque_visible = True

    # ═══════════════════════════════════════════════════════════════════════
    # REPUESTOS DOCUMENTADOS — FS y TALLER
    # ═══════════════════════════════════════════════════════════════════════

    def _cargar_repuestos_fs(self, fs_id, uid):
        """Carga y muestra los repuestos asociados a una FS."""
        if not hasattr(self, '_scroll_repuestos_fs'): return
        for w in self._scroll_repuestos_fs.winfo_children(): w.destroy()

        conn = get_db_connection(); c = conn.cursor()
        c.execute("""SELECT id, parte, nro_serie, descripcion, ruta_foto, fecha
                     FROM fs_repuestos WHERE fs_id=? ORDER BY id""", (fs_id,))
        repuestos = c.fetchall(); conn.close()

        # Guardar contexto para el botón "Agregar"
        self._detalle_rep_fs_id  = fs_id
        self._detalle_rep_uid    = uid

        if not repuestos:
            ctk.CTkLabel(self._scroll_repuestos_fs,
                         text="Sin repuestos documentados. Usá ➕ para agregar.",
                         text_color="#555555", font=("Arial",10)).pack(pady=8)
            return

        self._dibujar_lista_repuestos(self._scroll_repuestos_fs, repuestos,
                                       fs_id=fs_id, uid=uid)

    def _dibujar_lista_repuestos(self, parent_scroll, repuestos, fs_id=None,
                                  taller_id=None, uid=None):
        """Dibuja las tarjetas de repuestos en el scroll dado."""
        for rep_id, parte, nro_serie, desc, ruta_foto, fecha in repuestos:
            card = ctk.CTkFrame(parent_scroll, fg_color="#1e1e1e",
                                corner_radius=6, border_width=1,
                                border_color="#333333")
            card.pack(fill="x", pady=3, padx=2)

            f_top = ctk.CTkFrame(card, fg_color="transparent")
            f_top.pack(fill="x", padx=8, pady=(6,2))
            ctk.CTkLabel(f_top, text=f"⚙ {parte}",
                         font=("Arial",11,"bold"),
                         text_color="#e67e22").pack(side="left")
            ctk.CTkLabel(f_top, text=fecha or "",
                         font=("Arial",9), text_color="#555555").pack(side="right")

            f_mid = ctk.CTkFrame(card, fg_color="transparent")
            f_mid.pack(fill="x", padx=8, pady=2)
            if nro_serie:
                ctk.CTkLabel(f_mid, text=f"N° Serie: {nro_serie}",
                             font=("Arial",10,"bold"),
                             text_color="#3498db").pack(anchor="w")
            if desc:
                ctk.CTkLabel(f_mid, text=desc, font=("Arial",10),
                             text_color="#aaaaaa", wraplength=380,
                             anchor="w").pack(anchor="w")

            f_bot = ctk.CTkFrame(card, fg_color="transparent")
            f_bot.pack(fill="x", padx=8, pady=(2,6))

            # Miniatura de foto si existe
            if ruta_foto and os.path.exists(ruta_foto):
                try:
                    foto_tk = _cargar_imagen_tk(ruta_foto, 60, 45)
                    if foto_tk:
                        lbl_foto = ctk.CTkLabel(f_bot, image=foto_tk, text="",
                                                cursor="hand2")
                        lbl_foto._foto_tk = foto_tk
                        lbl_foto.pack(side="left", padx=(0,8))
                        lbl_foto.bind("<Button-1>",
                            lambda e, r=ruta_foto: os.startfile(r))
                except Exception: pass

                ctk.CTkButton(f_bot, text="📷 Ver foto", width=90, height=24,
                              fg_color="#2980b9",
                              command=lambda r=ruta_foto: os.startfile(r)
                              ).pack(side="left", padx=4)
            else:
                ctk.CTkButton(f_bot, text="📷 Agregar foto", width=110, height=24,
                              fg_color="#555555",
                              command=lambda rid=rep_id, fid=fs_id, tid=taller_id,
                                             u=uid: self._adjuntar_foto_repuesto(rid, fid, tid, u)
                              ).pack(side="left", padx=4)

            ctk.CTkButton(f_bot, text="🗑", width=32, height=24,
                          fg_color="#8b1a1a",
                          command=lambda rid=rep_id, fid=fs_id, tid=taller_id,
                                         u=uid: self._eliminar_repuesto(rid, fid, tid, u)
                          ).pack(side="right", padx=4)

    def _agregar_repuesto_fs(self, fs_id, uid):
        """Popup para agregar un repuesto a una FS o Taller, con opción de descontar del stock."""
        # Si no hay FS/Taller seleccionado, usar el contexto guardado
        if fs_id is None:
            fs_id  = getattr(self, '_detalle_rep_fs_id', None)
            uid    = getattr(self, '_detalle_rep_uid', None)
        taller_id = getattr(self, '_detalle_rep_taller_id', None)

        if not fs_id and not taller_id:
            messagebox.showwarning("!", "Seleccioná una máquina primero."); return

        win = ctk.CTkToplevel(self)
        win.title("Agregar repuesto")
        win.geometry("520x540")
        win.grab_set()
        win.bind('<Escape>', lambda e: win.destroy())
        x = (win.winfo_screenwidth()-520)//2
        y = (win.winfo_screenheight()-540)//2
        win.geometry(f"520x540+{x}+{y}")

        ctk.CTkLabel(win, text="📦  Documentar repuesto / parte",
                     font=("Arial",13,"bold"), text_color="#c9a84c").pack(pady=(14,8))

        # Parte
        f1 = ctk.CTkFrame(win, fg_color="transparent"); f1.pack(fill="x", padx=20, pady=4)
        ctk.CTkLabel(f1, text="Parte:", width=100, anchor="w").pack(side="left")
        partes_db = _get_partes_db()
        cmb_parte = ctk.CTkComboBox(f1, values=[p[0] for p in partes_db], width=320)
        cmb_parte.set(partes_db[0][0] if partes_db else "Monitor")
        cmb_parte.pack(side="left", padx=8)

        # N° de serie
        f2 = ctk.CTkFrame(win, fg_color="transparent"); f2.pack(fill="x", padx=20, pady=4)
        ctk.CTkLabel(f2, text="N° de serie:", width=100, anchor="w").pack(side="left")
        ent_serie = ctk.CTkEntry(f2, placeholder_text="Número de serie del repuesto...", width=320)
        ent_serie.pack(side="left", padx=8)

        # Descripción
        f3 = ctk.CTkFrame(win, fg_color="transparent"); f3.pack(fill="x", padx=20, pady=4)
        ctk.CTkLabel(f3, text="Descripción:", width=100, anchor="w").pack(side="left")
        ent_desc = ctk.CTkEntry(f3, placeholder_text="Qué se rompió, qué se reemplazó...", width=320)
        ent_desc.pack(side="left", padx=8)

        # Foto (opcional)
        self._rep_foto_path = ""
        f4 = ctk.CTkFrame(win, fg_color="transparent"); f4.pack(fill="x", padx=20, pady=4)
        ctk.CTkLabel(f4, text="Foto:", width=100, anchor="w").pack(side="left")
        lbl_foto_sel = ctk.CTkLabel(f4, text="Sin foto seleccionada",
                                     text_color="#888888", font=("Arial",10))
        lbl_foto_sel.pack(side="left", padx=8)

        def _seleccionar_foto():
            path = filedialog.askopenfilename(
                title="Seleccionar foto del repuesto",
                filetypes=[("Imágenes", "*.jpg *.jpeg *.png *.bmp *.webp"),
                           ("Todos", "*.*")])
            if path:
                self._rep_foto_path = path
                lbl_foto_sel.configure(text=os.path.basename(path),
                                       text_color="#3498db")

        ctk.CTkButton(f4, text="📷 Seleccionar foto", width=150,
                      fg_color="#2c3e50",
                      command=_seleccionar_foto).pack(side="right", padx=20)

        # ── Sección Vincular con Stock ─────────────────────────────────────
        ctk.CTkFrame(win, height=1, fg_color="#333").pack(fill="x", padx=16, pady=(12, 0))

        f_stock_hdr = ctk.CTkFrame(win, fg_color="transparent")
        f_stock_hdr.pack(fill="x", padx=20, pady=(8, 0))
        ctk.CTkLabel(f_stock_hdr, text="📦  Descontar del stock de repuestos",
                     font=("Arial", 11, "bold"), text_color=self.C_GOLD).pack(side="left")

        # Cargar items de stock disponibles (cantidad > 0)
        conn_s = get_db_connection(); c_s = conn_s.cursor()
        c_s.execute("""SELECT id, descripcion, marca, modelo, ubicacion, estante, posicion,
                              cajon, caja_num, cantidad, estado
                       FROM stock_items WHERE cantidad > 0
                       ORDER BY descripcion""")
        _stock_rows = c_s.fetchall()
        conn_s.close()

        # Mapas para acceso rápido
        _STOCK_LABEL_MAP = {}   # label -> row completa
        _STOCK_OPTS = ["— No descontar del stock —"]
        for r in _stock_rows:
            sid, sdesc, smarca, smod, subi, sest, spos, scaj, scaja, scant, sest_str = r
            if subi == "ESTANTE":
                sloc = f"Est.{sest}{spos}" if spos else f"Est.{sest}"
            elif subi == "CAJON":
                sloc = f"Cajón {scaj}"
            elif subi == "CAJA":
                sloc = f"Caja #{scaja}"
            else:
                sloc = subi
            label = f"{sdesc}  [{sloc}]  ×{scant} disponible"
            _STOCK_LABEL_MAP[label] = r
            _STOCK_OPTS.append(label)

        _sel_stock_id = [None]   # referencia mutable al id seleccionado

        f_stock_sel = ctk.CTkFrame(win, fg_color="transparent")
        f_stock_sel.pack(fill="x", padx=20, pady=4)

        if not _stock_rows:
            ctk.CTkLabel(f_stock_sel, text="Sin items disponibles en stock.",
                         font=("Arial", 10), text_color="#888").pack(anchor="w")
        else:
            cmb_stock = ctk.CTkComboBox(f_stock_sel, values=_STOCK_OPTS,
                                         width=460, font=("Arial", 11))
            cmb_stock.set(_STOCK_OPTS[0])
            cmb_stock.pack(anchor="w")

            lbl_stock_info = ctk.CTkLabel(f_stock_sel, text="",
                                           font=("Arial", 10), text_color=self.C_MUTED)
            lbl_stock_info.pack(anchor="w", pady=(2, 0))

            def _on_stock_select(val):
                if val == _STOCK_OPTS[0]:
                    _sel_stock_id[0] = None
                    lbl_stock_info.configure(text="")
                    return
                row = _STOCK_LABEL_MAP.get(val)
                if not row: return
                sid, sdesc, smarca, smod, *_ , scant, sest_str = row
                _sel_stock_id[0] = sid
                info_parts = []
                if smarca: info_parts.append(smarca)
                if smod:   info_parts.append(smod)
                info_parts.append(f"Estado: {sest_str}")
                info_parts.append(f"Stock actual: {scant}")
                lbl_stock_info.configure(
                    text="   ".join(info_parts),
                    text_color="#27ae60" if scant > 1 else "#e67e22")
                # Autocompletar desc si está vacía
                if not ent_desc.get().strip():
                    ent_desc.insert(0, sdesc)

            cmb_stock.configure(command=_on_stock_select)

        def _guardar():
            parte = cmb_parte.get()
            serie = ent_serie.get().strip()
            desc  = ent_desc.get().strip()

            # Validar stock si hay selección
            stock_item_id = _sel_stock_id[0]
            if stock_item_id:
                conn_v = get_db_connection(); c_v = conn_v.cursor()
                c_v.execute("SELECT cantidad, descripcion FROM stock_items WHERE id=?",
                            (stock_item_id,))
                row_v = c_v.fetchone(); conn_v.close()
                if not row_v or row_v[0] < 1:
                    messagebox.showwarning("Sin stock",
                                           "El item seleccionado ya no tiene stock disponible.",
                                           parent=win)
                    return

            # Copiar foto a carpeta del servidor si existe
            ruta_foto_final = ""
            if self._rep_foto_path and os.path.exists(self._rep_foto_path):
                try:
                    carpeta_fotos = os.path.join(ruta_app(), "fotos_repuestos")
                    os.makedirs(carpeta_fotos, exist_ok=True)
                    ext = os.path.splitext(self._rep_foto_path)[1]
                    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
                    nombre = f"{uid or 'sin_uid'}_{ts}{ext}"
                    destino = os.path.join(carpeta_fotos, nombre)
                    import shutil
                    shutil.copy2(self._rep_foto_path, destino)
                    ruta_foto_final = destino
                except Exception as e:
                    log_error("_agregar_repuesto_fs.copiar_foto", e)
                    ruta_foto_final = self._rep_foto_path

            fecha_now = datetime.now().strftime("%d/%m/%Y %H:%M")
            conn = get_db_connection(); c = conn.cursor()

            # Insertar en fs_repuestos con stock_item_id para trazabilidad
            c.execute("""INSERT INTO fs_repuestos
                         (fs_id, taller_id, uid, parte, nro_serie, descripcion,
                          ruta_foto, fecha, usuario, stock_item_id)
                         VALUES (?,?,?,?,?,?,?,?,?,?)""",
                      (fs_id, taller_id, uid, parte, serie, desc,
                       ruta_foto_final, fecha_now, self.usuario_actual,
                       stock_item_id if stock_item_id else 0))

            # Descontar del stock si corresponde
            if stock_item_id:
                c.execute("SELECT cantidad FROM stock_items WHERE id=?", (stock_item_id,))
                cant_actual = c.fetchone()[0]
                nuevo = max(0, cant_actual - 1)
                c.execute("UPDATE stock_items SET cantidad=? WHERE id=?",
                          (nuevo, stock_item_id))
                ref_id = fs_id or taller_id or 0
                ref_tipo = "FS" if fs_id else "TALLER"
                c.execute("""INSERT INTO stock_movimientos
                    (item_id, tipo, cantidad_cambio, cantidad_resultante,
                     motivo, referencia_tipo, referencia_id,
                     uid_maquina, tecnico, fecha)
                    VALUES (?,?,?,?,?,?,?,?,?,?)""",
                    (stock_item_id, "EGRESO", -1, nuevo,
                     f"Usado en {ref_tipo}: {uid or ''}",
                     ref_tipo, ref_id,
                     uid or "", self.usuario_actual, fecha_now))

                # Buscar pedido vinculado y registrar el uso en su historial
                c.execute("""SELECT id, estado FROM pedidos_repuestos
                             WHERE stock_item_id=?
                             AND estado NOT IN ('Instalado','Rechazado')
                             ORDER BY id DESC LIMIT 1""",
                          (stock_item_id,))
                ped_row = c.fetchone()
                if ped_row:
                    ped_id, ped_estado = ped_row
                    if nuevo == 0:
                        # Se agotó — marcar Instalado
                        c.execute("""UPDATE pedidos_repuestos
                                     SET estado='Instalado', uids_maquinas=?
                                     WHERE id=?""", (uid or "—", ped_id))
                        c.execute("""INSERT INTO pedidos_historial
                            (pedido_id, estado_anterior, estado_nuevo, usuario, fecha, notas)
                            VALUES (?,?,?,?,?,?)""",
                            (ped_id, ped_estado, "Instalado",
                             self.usuario_actual, fecha_now,
                             f"Stock agotado — último instalado en UID: {uid or '—'} "
                             f"vía {ref_tipo}"))
                    else:
                        # Quedan unidades — solo registrar uso, no cambiar estado
                        c.execute("""INSERT INTO pedidos_historial
                            (pedido_id, estado_anterior, estado_nuevo, usuario, fecha, notas)
                            VALUES (?,?,?,?,?,?)""",
                            (ped_id, ped_estado, ped_estado,
                             self.usuario_actual, fecha_now,
                             f"1 unidad instalada en UID: {uid or '—'} vía {ref_tipo} "
                             f"— quedan {nuevo} en stock"))

            registrar_auditoria(self.usuario_actual, self.rol_actual,
                                "Repuesto", "Agregar repuesto",
                                f"UID: {uid} | Parte: {parte} | Serie: {serie}"
                                + (f" | Stock item #{stock_item_id}" if stock_item_id else ""))
            win.destroy()

            # Refrescar el panel de stock si está activo
            if hasattr(self, "_stock_scroll"):
                self._stock_actualizar()

            # Refrescar la vista correspondiente
            if fs_id:
                self._cargar_repuestos_fs(fs_id, uid)
            elif taller_id:
                self._cargar_repuestos_taller(taller_id, uid)

        ctk.CTkButton(win, text="💾 Guardar repuesto", fg_color="#27ae60",
                      height=40, font=("Arial",12,"bold"),
                      command=_guardar).pack(pady=14)

    def _adjuntar_foto_repuesto(self, rep_id, fs_id, taller_id, uid):
        """Adjunta una foto a un repuesto ya guardado."""
        path = filedialog.askopenfilename(
            title="Seleccionar foto",
            filetypes=[("Imágenes", "*.jpg *.jpeg *.png *.bmp *.webp"),
                       ("Todos", "*.*")])
        if not path: return
        try:
            carpeta_fotos = os.path.join(ruta_app(), "fotos_repuestos")
            os.makedirs(carpeta_fotos, exist_ok=True)
            ext = os.path.splitext(path)[1]
            ts = datetime.now().strftime("%Y%m%d_%H%M%S")
            nombre = f"{uid or 'uid'}_{ts}{ext}"
            destino = os.path.join(carpeta_fotos, nombre)
            import shutil
            shutil.copy2(path, destino)

            conn = get_db_connection(); c = conn.cursor()
            c.execute("UPDATE fs_repuestos SET ruta_foto=? WHERE id=?",
                      (destino, rep_id))
            conn.commit(); conn.close()

            if fs_id:
                self._cargar_repuestos_fs(fs_id, uid)
            elif taller_id:
                self._cargar_repuestos_taller(taller_id, uid)
        except Exception as e:
            log_error("_adjuntar_foto_repuesto", e)
            messagebox.showerror("Error", f"No se pudo guardar la foto:\n{e}")

    def _eliminar_repuesto(self, rep_id, fs_id, taller_id, uid):
        if not messagebox.askyesno("Eliminar",
                "¿Eliminar este repuesto?\nSi fue tomado del stock, se devolverá automáticamente.\nLa foto no se borra del disco."):
            return
        conn = get_db_connection(); c = conn.cursor()

        # Antes de borrar, verificar si vino del stock
        c.execute("SELECT stock_item_id, descripcion FROM fs_repuestos WHERE id=?", (rep_id,))
        rep_row = c.fetchone()
        stock_item_id = rep_row[0] if rep_row else 0
        rep_desc = rep_row[1] if rep_row else ""

        c.execute("DELETE FROM fs_repuestos WHERE id=?", (rep_id,))

        # Devolver al stock si corresponde
        if stock_item_id and stock_item_id > 0:
            c.execute("SELECT cantidad FROM stock_items WHERE id=?", (stock_item_id,))
            stock_row = c.fetchone()
            if stock_row:
                nuevo = stock_row[0] + 1
                c.execute("UPDATE stock_items SET cantidad=? WHERE id=?",
                          (nuevo, stock_item_id))
                fecha_now = datetime.now().strftime("%d/%m/%Y %H:%M")
                ref_tipo = "FS" if fs_id else "TALLER"
                ref_id = fs_id or taller_id or 0
                c.execute("""INSERT INTO stock_movimientos
                    (item_id, tipo, cantidad_cambio, cantidad_resultante,
                     motivo, referencia_tipo, referencia_id,
                     uid_maquina, tecnico, fecha)
                    VALUES (?,?,?,?,?,?,?,?,?,?)""",
                    (stock_item_id, "INGRESO", 1, nuevo,
                     f"Repuesto eliminado de {ref_tipo} — devuelto al stock",
                     ref_tipo, ref_id, uid or "",
                     self.usuario_actual, fecha_now))
                # Refrescar stock si el panel está abierto
                if hasattr(self, "_stock_scroll"):
                    self.after(100, self._stock_actualizar)

        conn.commit(); conn.close()

        if fs_id:
            self._cargar_repuestos_fs(fs_id, uid)
        elif taller_id:
            self._cargar_repuestos_taller(taller_id, uid)

    def _cargar_repuestos_taller(self, taller_id, uid):
        """Carga y muestra los repuestos de una máquina en taller."""
        if not hasattr(self, '_scroll_rep_taller'): return
        for w in self._scroll_rep_taller.winfo_children(): w.destroy()

        self._detalle_rep_taller_id = taller_id
        self._detalle_rep_fs_id     = None
        self._detalle_rep_uid       = uid

        conn = get_db_connection(); c = conn.cursor()
        c.execute("""SELECT id, parte, nro_serie, descripcion, ruta_foto, fecha
                     FROM fs_repuestos WHERE taller_id=? ORDER BY id""", (taller_id,))
        repuestos = c.fetchall(); conn.close()

        if not repuestos:
            ctk.CTkLabel(self._scroll_rep_taller,
                         text="Sin repuestos documentados.",
                         text_color="#555555", font=("Arial",10)).pack(pady=6)
            return

        self._dibujar_lista_repuestos(self._scroll_rep_taller, repuestos,
                                       taller_id=taller_id, uid=uid)

    def adjuntar_archivo_fs(self):
        path = filedialog.askopenfilename(title="Seleccionar archivo",
            filetypes=[("Todos los archivos", "*.*"), ("PDF", "*.pdf"), ("Imágenes", "*.png *.jpg *.jpeg")])
        if path:
            self._archivo_det_path = path
            self.lbl_archivo_det.configure(text=os.path.basename(path), text_color="#3498db")

    def _mostrar_log_fs(self, fs_id, uid):
        """Muestra el historial de cambios de una FS en el panel derecho."""
        if not hasattr(self, '_scroll_log_fs'):
            return
        for w in self._scroll_log_fs.winfo_children(): w.destroy()

        conn = get_db_connection(); c = conn.cursor()
        c.execute("""SELECT fecha, usuario, accion, detalle FROM log_cambios_fs
                     WHERE fs_id=? ORDER BY id DESC""", (fs_id,))
        logs = c.fetchall(); conn.close()

        if not logs:
            ctk.CTkLabel(self._scroll_log_fs,
                         text="Sin cambios registrados todavía.",
                         text_color="#555555", font=("Arial",10)).pack(pady=8)
            return

        for fecha, usuario, accion, detalle in logs:
            row = ctk.CTkFrame(self._scroll_log_fs, fg_color="#1a1a1a", corner_radius=4)
            row.pack(fill="x", pady=2, padx=2)
            f_top = ctk.CTkFrame(row, fg_color="transparent")
            f_top.pack(fill="x", padx=8, pady=(5,1))
            ctk.CTkLabel(f_top, text=f"● {accion}", font=("Arial",10,"bold"),
                         text_color="#c9a84c").pack(side="left")
            ctk.CTkLabel(f_top, text=f"{fecha}  |  {usuario}",
                         font=("Arial",9), text_color="#666666").pack(side="right")
            if detalle:
                ctk.CTkLabel(row, text=detalle, font=("Arial",9),
                             text_color="#aaaaaa", anchor="w",
                             wraplength=350).pack(anchor="w", padx=8, pady=(0,5))
        path = filedialog.askopenfilename(title="Seleccionar archivo",
            filetypes=[("Todos los archivos", "*.*"), ("PDF", "*.pdf"), ("Imágenes", "*.png *.jpg *.jpeg")])
        if path:
            self._archivo_det_path = path
            self.lbl_archivo_det.configure(text=os.path.basename(path), text_color="#3498db")

    def abrir_archivo_fs(self):
        path = getattr(self, '_archivo_det_path', None)
        if path and os.path.exists(path):
            os.startfile(path)
        else:
            messagebox.showwarning("!", "No hay archivo adjunto o no se encuentra.")

    def dar_de_alta_desde_detalle(self):
        if not self._detalle_uid: return
        uid = self._detalle_uid
        self.dar_de_alta_uid(uid)
        self.lbl_detalle_titulo.configure(text="← Seleccioná una máquina de la lista", text_color="#aaaaaa")
        self.btn_alta_detalle.configure(state="disabled")
        self.btn_plano_detalle.configure(state="disabled")
        self._detalle_fs_id = None
        self._detalle_uid = None

    # ═══════════════════════════════════════════════════════════════════════
    #  PANEL POZOS PROGRESIVOS
    # ═══════════════════════════════════════════════════════════════════════

    def setup_pozos(self):
        parent = self.tab_pozos

        f_head = ctk.CTkFrame(parent, fg_color="#160a0a", corner_radius=0)
        f_head.pack(fill="x")
        ctk.CTkLabel(f_head, text="📊  Pozos Progresivos",
                     font=("Arial",14,"bold"),
                     text_color="#c9a84c").pack(side="left", padx=16, pady=10)

        # Tabs
        self._pozos_tabs = ctk.CTkTabview(
            parent,
            fg_color="#111111",
            segmented_button_fg_color="#1e1e1e",
            segmented_button_selected_color="#8b1a1a",
            segmented_button_unselected_color="#2c2c2c",
        )
        self._pozos_tabs.pack(fill="both", expand=True, padx=8, pady=6)
        self._pozos_tabs.add("📋 Cargar valores")
        self._pozos_tabs.add("📂 Historial")
        if self.rol_actual in ("admin", "supervisor"):
            self._pozos_tabs.add("⚙ Gestionar pozos")

        # ── TAB 1: Cargar valores ────────────────────────────────────────
        tab1 = self._pozos_tabs.tab("📋 Cargar valores")

        f_ctrl = ctk.CTkFrame(tab1, fg_color="#1e1e1e", corner_radius=8)
        f_ctrl.pack(fill="x", padx=8, pady=8)

        f_c1 = ctk.CTkFrame(f_ctrl, fg_color="transparent")
        f_c1.pack(fill="x", padx=12, pady=(10,4))
        ctk.CTkLabel(f_c1, text="Fecha de toma:", width=110, anchor="w",
                     font=("Arial",12,"bold")).pack(side="left")
        self._pozos_ent_fecha = ctk.CTkEntry(f_c1, placeholder_text="dd/mm/aaaa", width=130)
        self._pozos_ent_fecha.pack(side="left", padx=6)
        self._pozos_ent_fecha.insert(0, datetime.now().strftime("%d/%m/%Y"))
        ctk.CTkButton(f_c1, text="📅", width=30,
                      command=lambda: self.elegir_fecha(self._pozos_ent_fecha)
                      ).pack(side="left", padx=2)
        ctk.CTkLabel(f_c1, text="(lunes y viernes — turno mañana)",
                     font=("Arial",10), text_color="#888888").pack(side="left", padx=12)
        ctk.CTkButton(f_c1, text="💾 GUARDAR", height=34, width=120,
                      fg_color="#27ae60", hover_color="#1e8449",
                      font=("Arial",12,"bold"),
                      command=self._guardar_pozos).pack(side="right", padx=6, pady=4)

        # Fila 2: selector de mes para exportar + botones
        f_c2 = ctk.CTkFrame(f_ctrl, fg_color="transparent")
        f_c2.pack(fill="x", padx=12, pady=(0,10))

        ctk.CTkLabel(f_c2, text="Exportar mes:", width=100, anchor="w",
                     font=("Arial",11)).pack(side="left")

        meses = ["Enero","Febrero","Marzo","Abril","Mayo","Junio",
                 "Julio","Agosto","Septiembre","Octubre","Noviembre","Diciembre"]
        anio_actual = datetime.now().year
        self._pozos_cmb_mes = ctk.CTkComboBox(f_c2, values=meses, width=130)
        self._pozos_cmb_mes.set(meses[datetime.now().month - 1])
        self._pozos_cmb_mes.pack(side="left", padx=6)

        self._pozos_cmb_anio = ctk.CTkComboBox(
            f_c2,
            values=[str(y) for y in range(anio_actual-2, anio_actual+2)],
            width=80)
        self._pozos_cmb_anio.set(str(anio_actual))
        self._pozos_cmb_anio.pack(side="left", padx=4)

        ctk.CTkButton(f_c2, text="📊 Exportar Excel", height=30, width=140,
                      fg_color="#1a6b2f",
                      command=self._exportar_pozos_excel).pack(side="left", padx=10)

        ctk.CTkButton(f_c2, text="📧 Enviar por mail", height=30, width=140,
                      fg_color="#2980b9",
                      command=self._enviar_pozos_mail).pack(side="left", padx=4)

        ctk.CTkButton(f_c2, text="⚙ Configurar mails", height=30, width=140,
                      fg_color="#555555",
                      command=self._configurar_mails_pozos).pack(side="left", padx=4)

        # Info de cuántas fechas hay cargadas
        self._pozos_lbl_info = ctk.CTkLabel(
            f_ctrl, text="", font=("Arial",10), text_color="#888888")
        self._pozos_lbl_info.pack(anchor="w", padx=12, pady=(0,8))

        # Tabla de ingreso por pozo
        f_header = ctk.CTkFrame(tab1, fg_color="#1a5276", corner_radius=0)
        f_header.pack(fill="x", padx=8, pady=(0,2))
        for col, ancho in [("PROGRESIVO",260),("SECTOR",140),("MAQ.",50),("UID",100),
                           ("VALOR MEGA ($)",160)]:
            ctk.CTkLabel(f_header, text=col, width=ancho,
                         font=("Arial",10,"bold"), anchor="center").pack(side="left", padx=2, pady=4)

        self._pozos_scroll = ctk.CTkScrollableFrame(tab1, fg_color="transparent")
        self._pozos_scroll.pack(fill="both", expand=True, padx=8, pady=4)
        self._pozos_entries = {}  # pozo_id → CTkEntry
        self._cargar_tabla_pozos()

        # ── TAB 2: Historial ─────────────────────────────────────────────
        tab2 = self._pozos_tabs.tab("📂 Historial")

        f_hist_ctrl = ctk.CTkFrame(tab2, fg_color="transparent")
        f_hist_ctrl.pack(fill="x", padx=8, pady=8)
        ctk.CTkLabel(f_hist_ctrl, text="Fechas cargadas:",
                     font=("Arial",12,"bold")).pack(side="left", padx=8)
        ctk.CTkButton(f_hist_ctrl, text="🔄 Actualizar", width=110,
                      fg_color="#333",
                      command=self._cargar_historial_pozos).pack(side="left", padx=6)
        ctk.CTkButton(f_hist_ctrl, text="📊 Exportar mes", width=140,
                      fg_color="#1a6b2f",
                      command=self._exportar_pozos_excel).pack(side="right", padx=8)

        self._pozos_hist_scroll = ctk.CTkScrollableFrame(tab2, fg_color="transparent")
        self._pozos_hist_scroll.pack(fill="both", expand=True, padx=8, pady=4)
        self._cargar_historial_pozos()

        # ── TAB 3: Gestionar pozos (admin/supervisor) ────────────────────
        if self.rol_actual in ("admin", "supervisor"):
            tab3 = self._pozos_tabs.tab("⚙ Gestionar pozos")
            self._setup_gestionar_pozos(tab3)

    def _cargar_tabla_pozos(self):
        """Carga la tabla de ingreso de valores con los pozos activos."""
        for w in self._pozos_scroll.winfo_children(): w.destroy()
        self._pozos_entries = {}

        conn = get_db_connection(); c = conn.cursor()
        c.execute("""SELECT id, nombre, sector, maq, uid
                     FROM pozos_config WHERE activo=1 ORDER BY orden""")
        pozos = c.fetchall()

        # Verificar cuántas fechas hay ya cargadas
        c.execute("SELECT COUNT(DISTINCT fecha) FROM pozos_registros")
        n_fechas = c.fetchone()[0]
        conn.close()

        self._pozos_lbl_info.configure(
            text=f"  {n_fechas} fecha(s) cargada(s) en total  |  "
                 f"{len(pozos)} pozos activos")

        ultimo_sector = None
        for pozo_id, nombre, sector, maq, uid in pozos:
            # Separador de sector
            if sector != ultimo_sector:
                sep_f = ctk.CTkFrame(self._pozos_scroll, fg_color="#2c1a00",
                                     corner_radius=4)
                sep_f.pack(fill="x", pady=(8,2), padx=2)
                ctk.CTkLabel(sep_f, text=f"  📍 {sector}",
                             font=("Arial",11,"bold"),
                             text_color="#e67e22").pack(anchor="w", padx=8, pady=3)
                ultimo_sector = sector

            row = ctk.CTkFrame(self._pozos_scroll, fg_color="#2b2b2b")
            row.pack(fill="x", pady=1, padx=2)

            ctk.CTkLabel(row, text=nombre, width=260, anchor="w",
                         font=("Arial",11)).pack(side="left", padx=6, pady=4)
            ctk.CTkLabel(row, text=sector, width=140, anchor="w",
                         font=("Arial",10), text_color="#888888").pack(side="left", padx=2)
            ctk.CTkLabel(row, text=str(maq), width=50, anchor="center",
                         font=("Arial",10)).pack(side="left", padx=2)
            ctk.CTkLabel(row, text=str(uid), width=100, anchor="w",
                         font=("Arial",10), text_color="#666666").pack(side="left", padx=2)

            ent = ctk.CTkEntry(row, width=155, placeholder_text="0.00")
            ent.pack(side="left", padx=6)
            self._pozos_entries[pozo_id] = ent

    def _guardar_pozos(self):
        """Guarda los valores ingresados para la fecha seleccionada."""
        fecha = self._pozos_ent_fecha.get().strip()
        if not fecha:
            messagebox.showwarning("!", "Ingresá la fecha."); return
        try:
            datetime.strptime(fecha, "%d/%m/%Y")
        except ValueError:
            messagebox.showwarning("!", "Fecha inválida. Formato: dd/mm/aaaa"); return

        # Verificar que haya al menos un valor ingresado
        valores = {}
        errores = []
        for pozo_id, ent in self._pozos_entries.items():
            val_txt = ent.get().strip().replace(",", ".")
            if not val_txt:
                continue
            try:
                valores[pozo_id] = float(val_txt)
            except ValueError:
                errores.append(f"Pozo ID {pozo_id}: '{val_txt}' no es un número válido")

        if errores:
            messagebox.showerror("Valores inválidos", "\n".join(errores)); return

        if not valores:
            messagebox.showwarning("!", "Ingresá al menos un valor antes de guardar."); return

        conn = get_db_connection(); c = conn.cursor()
        guardados = 0
        for pozo_id, valor in valores.items():
            if _USAR_POSTGRES:
                # PostgreSQL: usar INSERT ... ON CONFLICT con DO UPDATE
                c.execute("""INSERT INTO pozos_registros (pozo_id, fecha, valor, usuario)
                             VALUES (?,?,?,?)
                             ON CONFLICT (pozo_id, fecha) DO UPDATE SET
                             valor=EXCLUDED.valor, usuario=EXCLUDED.usuario""",
                          (pozo_id, fecha, valor, self.usuario_actual))
            else:
                c.execute("""INSERT INTO pozos_registros (pozo_id, fecha, valor, usuario)
                             VALUES (?,?,?,?)
                             ON CONFLICT(pozo_id, fecha) DO UPDATE SET
                             valor=excluded.valor, usuario=excluded.usuario""",
                          (pozo_id, fecha, valor, self.usuario_actual))
            guardados += 1
        conn.commit(); conn.close()

        registrar_auditoria(
            self.usuario_actual, self.rol_actual,
            "Pozos", "Carga de valores",
            f"Fecha: {fecha} | {guardados} pozos cargados")
        backup_automatico()

        # Limpiar campos
        for ent in self._pozos_entries.values():
            ent.delete(0, 'end')

        messagebox.showinfo("✅", f"Guardados {guardados} valores para el {fecha}.")
        self._cargar_historial_pozos()
        self._cargar_tabla_pozos()

    def _cargar_historial_pozos(self):
        """Muestra las fechas cargadas en el historial."""
        for w in self._pozos_hist_scroll.winfo_children(): w.destroy()

        conn = get_db_connection(); c = conn.cursor()
        c.execute("""SELECT DISTINCT fecha,
                            COUNT(*) as n_pozos,
                            MIN(usuario) as usuario
                     FROM pozos_registros
                     GROUP BY fecha
                     ORDER BY fecha DESC""")
        fechas = c.fetchall(); conn.close()

        if not fechas:
            ctk.CTkLabel(self._pozos_hist_scroll,
                         text="No hay registros cargados todavía.",
                         text_color="#666", font=("Arial",12)).pack(pady=30)
            return

        hdr = ctk.CTkFrame(self._pozos_hist_scroll, fg_color="#1a5276")
        hdr.pack(fill="x", pady=(0,2), padx=2)
        for col, ancho in [("FECHA",130),("POZOS CARGADOS",150),("USUARIO",150),("",120)]:
            ctk.CTkLabel(hdr, text=col, width=ancho,
                         font=("Arial",10,"bold"), anchor="center").pack(side="left", padx=2, pady=4)

        for fecha, n_pozos, usuario in fechas:
            row = ctk.CTkFrame(self._pozos_hist_scroll, fg_color="#2b2b2b")
            row.pack(fill="x", pady=1, padx=2)
            ctk.CTkLabel(row, text=fecha, width=130, anchor="w",
                         font=("Arial",11,"bold"), text_color="#c9a84c").pack(side="left", padx=6, pady=4)
            ctk.CTkLabel(row, text=str(n_pozos), width=150, anchor="center",
                         font=("Arial",11)).pack(side="left", padx=2)
            ctk.CTkLabel(row, text=usuario or "—", width=150, anchor="w",
                         font=("Arial",10), text_color="#888888").pack(side="left", padx=2)
            if self.rol_actual in ("admin", "supervisor"):
                ctk.CTkButton(row, text="🗑 Eliminar", width=110, height=26,
                              fg_color="#8b1a1a",
                              command=lambda f=fecha: self._eliminar_fecha_pozo(f)
                              ).pack(side="right", padx=6)

    def _eliminar_fecha_pozo(self, fecha):
        if not messagebox.askyesno("Eliminar",
                f"¿Eliminar todos los valores del {fecha}?\nNo se puede deshacer."):
            return
        conn = get_db_connection(); c = conn.cursor()
        c.execute("DELETE FROM pozos_registros WHERE fecha=?", (fecha,))
        conn.commit(); conn.close()
        self._cargar_historial_pozos()

    def _exportar_pozos_excel(self, path_destino=None):
        """
        Exporta al formato exacto de la plantilla, filtrado por el mes/año
        seleccionados en los combos. Una columna por cada fecha del mes.
        Devuelve la ruta del archivo generado (para usarla en el envío por mail).
        """
        try:
            import openpyxl
            from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
            from openpyxl.utils import get_column_letter
        except ImportError:
            messagebox.showerror("Falta openpyxl",
                "Instalá openpyxl:\npip install openpyxl"); return None

        # Mes y año seleccionados
        meses = ["Enero","Febrero","Marzo","Abril","Mayo","Junio",
                 "Julio","Agosto","Septiembre","Octubre","Noviembre","Diciembre"]
        mes_txt = self._pozos_cmb_mes.get()
        mes_num = meses.index(mes_txt) + 1
        anio    = int(self._pozos_cmb_anio.get())
        mes_iso = f"{anio}-{mes_num:02d}"  # "2026-05"

        conn = get_db_connection(); c = conn.cursor()
        c.execute("""SELECT id, nombre, maq, uid, sector
                     FROM pozos_config WHERE activo=1 ORDER BY orden""")
        pozos = c.fetchall()

        # Fechas del mes seleccionado (formato dd/mm/aaaa guardado en DB)
        c.execute("""SELECT DISTINCT fecha FROM pozos_registros
                     ORDER BY fecha ASC""")
        todas_fechas = [r[0] for r in c.fetchall()]

        # Filtrar solo las del mes/año seleccionado
        fechas = []
        for f_str in todas_fechas:
            try:
                f_dt = datetime.strptime(f_str, "%d/%m/%Y")
                if f_dt.month == mes_num and f_dt.year == anio:
                    fechas.append(f_str)
            except: pass

        c.execute("SELECT pozo_id, fecha, valor FROM pozos_registros")
        registros = {}
        for pozo_id, fecha, valor in c.fetchall():
            registros[(pozo_id, fecha)] = valor
        conn.close()

        if not pozos:
            messagebox.showwarning("Sin datos", "No hay pozos configurados."); return None
        if not fechas:
            messagebox.showwarning("Sin datos",
                f"No hay registros para {mes_txt} {anio}.\n"
                f"Cargá al menos una toma del mes para poder exportar.")
            return None

        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = f"Pozos {mes_txt} {anio}"

        # Estilos
        header_fill = PatternFill("solid", fgColor="1F4E79")
        header_font = Font(bold=True, color="FFFFFF", size=10)
        date_fill   = PatternFill("solid", fgColor="2E75B6")
        date_font   = Font(bold=True, color="FFFFFF", size=10)
        thin_border = Border(
            left=Side(style='thin'), right=Side(style='thin'),
            top=Side(style='thin'), bottom=Side(style='thin'))
        center = Alignment(horizontal='center', vertical='center')

        # Headers fijos
        headers_fijos = ["PROGRESIVO", "MAQ.", "UID", "Sector"]
        for col_i, h in enumerate(headers_fijos, 1):
            cell = ws.cell(1, col_i, h)
            cell.fill = header_fill; cell.font = header_font
            cell.alignment = center; cell.border = thin_border

        # Headers de fechas del mes
        for fi, fecha_str in enumerate(fechas, len(headers_fijos)+1):
            try:
                fecha_dt = datetime.strptime(fecha_str, "%d/%m/%Y")
            except Exception:
                fecha_dt = fecha_str
            cell = ws.cell(1, fi, fecha_dt)
            cell.fill = date_fill; cell.font = date_font
            cell.alignment = center; cell.border = thin_border
            cell.number_format = "DD/MM/YYYY"

        # Colores por sector
        sector_fills = {}
        colores_sector = ["FFF2CC","DEEBF7","E2EFDA","FCE4D6","EAD1DC"]
        sector_list = []
        for _, _, _, _, sector in pozos:
            if sector not in sector_list:
                sector_list.append(sector)
        for i, sec in enumerate(sector_list):
            sector_fills[sec] = colores_sector[i % len(colores_sector)]

        # Filas de datos
        for row_i, (pozo_id, nombre, maq, uid, sector) in enumerate(pozos, 2):
            fill = PatternFill("solid", fgColor=sector_fills.get(sector, "FFFFFF"))
            for col_i, val in enumerate([nombre, maq, uid, sector], 1):
                cell = ws.cell(row_i, col_i, val)
                cell.fill = fill
                cell.font = Font(size=10, bold=(col_i==1))
                cell.alignment = Alignment(vertical='center')
                cell.border = thin_border

            for fi, fecha_str in enumerate(fechas, len(headers_fijos)+1):
                valor = registros.get((pozo_id, fecha_str))
                cell = ws.cell(row_i, fi, valor if valor is not None else "")
                cell.fill = fill
                cell.font = Font(size=10)
                cell.alignment = Alignment(horizontal='right', vertical='center')
                cell.border = thin_border
                if valor is not None:
                    cell.number_format = '$ #,##0.00'  # Signo pesos

        # Anchos de columna
        for i, ancho in enumerate([35, 6, 12, 20], 1):
            ws.column_dimensions[get_column_letter(i)].width = ancho
        for fi in range(len(fechas)):
            ws.column_dimensions[get_column_letter(len(headers_fijos)+1+fi)].width = 14

        ws.freeze_panes = "E2"

        # Guardar
        if path_destino:
            path_out = path_destino
        else:
            ruta = ruta_app()
            carpeta = os.path.join(ruta, "exportaciones")
            os.makedirs(carpeta, exist_ok=True)
            nombre_archivo = f"pozos_{mes_txt.lower()}_{anio}.xlsx"
            path_out = os.path.join(carpeta, nombre_archivo)

        wb.save(path_out)

        registrar_auditoria(
            self.usuario_actual, self.rol_actual,
            "Pozos", "Exportar Excel",
            f"Mes: {mes_txt} {anio} | {len(fechas)} fechas | {len(pozos)} pozos")

        if not path_destino:
            messagebox.showinfo("✅ Excel generado",
                f"Mes: {mes_txt} {anio}\n"
                f"Fechas incluidas: {', '.join(fechas)}\n\n"
                f"Guardado en:\n{path_out}")
            os.startfile(path_out)

        return path_out

    def _setup_gestionar_pozos(self, parent):
        """Panel de gestión de pozos (solo admin/supervisor)."""
        ctk.CTkLabel(parent, text="Agregar, editar o eliminar pozos. Los cambios aplican inmediatamente.",
                     font=("Arial",10), text_color="#888888").pack(anchor="w", padx=12, pady=(8,4))

        scroll = ctk.CTkScrollableFrame(parent, fg_color="transparent")
        scroll.pack(fill="both", expand=True, padx=8, pady=4)

        def _recargar_gestionar():
            for w in scroll.winfo_children(): w.destroy()
            conn = get_db_connection(); c = conn.cursor()
            c.execute("SELECT id, nombre, maq, uid, sector, activo FROM pozos_config ORDER BY orden")
            pozos = c.fetchall(); conn.close()

            for poz_id, nombre, maq, uid, sector, activo in pozos:
                row = ctk.CTkFrame(scroll, fg_color="#2b2b2b" if activo else "#1a1a1a",
                                   corner_radius=4)
                row.pack(fill="x", pady=2, padx=2)
                ctk.CTkLabel(row, text=nombre, width=220, anchor="w",
                             font=("Arial",10,"bold"),
                             text_color="white" if activo else "#555555").pack(side="left", padx=6, pady=4)
                ctk.CTkLabel(row, text=sector, width=140, anchor="w",
                             font=("Arial",9), text_color="#888888").pack(side="left")
                ctk.CTkLabel(row, text=f"MAQ:{maq}", width=55,
                             font=("Arial",9), text_color="#aaaaaa").pack(side="left")
                ctk.CTkLabel(row, text=str(uid), width=100,
                             font=("Arial",9), text_color="#666666").pack(side="left")

                estado_txt = "✅ Activo" if activo else "⛔ Inactivo"
                ctk.CTkButton(row, text=estado_txt, width=90, height=24,
                              fg_color="#27ae60" if activo else "#555555",
                              command=lambda i=poz_id, a=activo: _toggle_activo(i, a)
                              ).pack(side="right", padx=2)
                ctk.CTkButton(row, text="✏", width=30, height=24,
                              fg_color="#2980b9",
                              command=lambda i=poz_id, n=nombre, m=maq,
                                             u=uid, s=sector: _editar(i,n,m,u,s)
                              ).pack(side="right", padx=2)

        def _toggle_activo(poz_id, activo_actual):
            conn = get_db_connection(); c = conn.cursor()
            c.execute("UPDATE pozos_config SET activo=? WHERE id=?",
                      (0 if activo_actual else 1, poz_id))
            conn.commit(); conn.close()
            _recargar_gestionar()
            self._cargar_tabla_pozos()

        def _editar(poz_id, nombre, maq, uid, sector):
            dlg = ctk.CTkToplevel(self); dlg.title("Editar pozo")
            dlg.geometry("450x280"); dlg.grab_set()
            dlg.bind('<Escape>', lambda e: dlg.destroy())
            x = (dlg.winfo_screenwidth()-450)//2; y = (dlg.winfo_screenheight()-280)//2
            dlg.geometry(f"450x280+{x}+{y}")
            ctk.CTkLabel(dlg, text=f"Editar: {nombre}",
                         font=("Arial",12,"bold"), text_color="#c9a84c").pack(pady=(14,8))
            campos = [("Nombre", nombre), ("Sector", sector),
                      ("MAQ.", str(maq)), ("UID", str(uid))]
            entries = {}
            for lbl, val in campos:
                f = ctk.CTkFrame(dlg, fg_color="transparent"); f.pack(fill="x", padx=20, pady=3)
                ctk.CTkLabel(f, text=lbl, width=70, anchor="w").pack(side="left")
                ent = ctk.CTkEntry(f, width=320); ent.pack(side="left")
                ent.insert(0, val); entries[lbl] = ent
            def _ok():
                conn = get_db_connection(); c = conn.cursor()
                c.execute("""UPDATE pozos_config SET nombre=?, sector=?, maq=?, uid=?
                             WHERE id=?""",
                          (entries["Nombre"].get().strip(),
                           entries["Sector"].get().strip(),
                           entries["MAQ."].get().strip(),
                           entries["UID"].get().strip(), poz_id))
                conn.commit(); conn.close()
                dlg.destroy(); _recargar_gestionar(); self._cargar_tabla_pozos()
            ctk.CTkButton(dlg, text="💾 Guardar", fg_color="#27ae60",
                          command=_ok).pack(pady=12)

        _recargar_gestionar()

        # Agregar nuevo pozo
        f_add = ctk.CTkFrame(parent, fg_color="#1e1e1e")
        f_add.pack(fill="x", padx=8, pady=(0,8))
        ctk.CTkLabel(f_add, text="Agregar nuevo pozo:",
                     font=("Arial",11,"bold")).pack(anchor="w", padx=10, pady=(8,2))
        f_n = ctk.CTkFrame(f_add, fg_color="transparent")
        f_n.pack(fill="x", padx=10, pady=(0,8))
        ent_nom = ctk.CTkEntry(f_n, placeholder_text="Nombre del pozo", width=200)
        ent_nom.pack(side="left", padx=3)
        ent_sec = ctk.CTkEntry(f_n, placeholder_text="Sector", width=140)
        ent_sec.pack(side="left", padx=3)
        ent_maq = ctk.CTkEntry(f_n, placeholder_text="MAQ.", width=50)
        ent_maq.pack(side="left", padx=3)
        ent_uid = ctk.CTkEntry(f_n, placeholder_text="UID", width=100)
        ent_uid.pack(side="left", padx=3)

        def _agregar():
            n=ent_nom.get().strip(); s=ent_sec.get().strip()
            m=ent_maq.get().strip(); u=ent_uid.get().strip()
            if not n or not s:
                messagebox.showwarning("!","Nombre y sector son obligatorios."); return
            conn = get_db_connection(); c = conn.cursor()
            c.execute("SELECT MAX(orden) FROM pozos_config")
            max_ord = (c.fetchone()[0] or 0) + 1
            c.execute("INSERT INTO pozos_config (nombre,maq,uid,sector,orden) VALUES (?,?,?,?,?)",
                      (n, m or 0, u, s, max_ord))
            conn.commit(); conn.close()
            ent_nom.delete(0,'end'); ent_sec.delete(0,'end')
            ent_maq.delete(0,'end'); ent_uid.delete(0,'end')
            _recargar_gestionar(); self._cargar_tabla_pozos()

        ctk.CTkButton(f_n, text="➕ Agregar", fg_color="#2980b9",
                      command=_agregar).pack(side="left", padx=6)

    def _configurar_mails_pozos(self):
        """Popup para configurar los destinatarios del mail de pozos."""
        win = ctk.CTkToplevel(self)
        win.title("⚙ Configurar destinatarios — Pozos")
        win.geometry("520x380")
        win.grab_set()
        win.bind('<Escape>', lambda e: win.destroy())
        x = (win.winfo_screenwidth()-520)//2
        y = (win.winfo_screenheight()-380)//2
        win.geometry(f"520x380+{x}+{y}")

        ctk.CTkLabel(win, text="Destinatarios de Correo — Pozos Progresivos",
                     font=("Arial",13,"bold"), text_color="#c9a84c").pack(pady=(14,4))
        ctk.CTkLabel(win, text="Un mail por línea",
                     font=("Arial",10), text_color="#888888").pack()

        ctk.CTkLabel(win, text="Destinatarios:",
                     font=("Arial",11,"bold"), anchor="w").pack(anchor="w", padx=20, pady=(12,4))
        txt_mails = ctk.CTkTextbox(win, width=460, height=180)
        txt_mails.pack(padx=20)

        # Cargar mails guardados
        conn = get_db_connection(); c = conn.cursor()
        c.execute("SELECT mails FROM config_mails_pozos WHERE tipo='pozos'")
        row = c.fetchone(); conn.close()
        if row and row[0]:
            txt_mails.insert("0.0", row[0])

        def _guardar():
            mails_txt = txt_mails.get("0.0", "end").strip()
            conn = get_db_connection(); c = conn.cursor()
            c.execute("UPDATE config_mails_pozos SET mails=? WHERE tipo='pozos'",
                      (mails_txt,))
            conn.commit(); conn.close()
            messagebox.showinfo("✅", "Destinatarios guardados.")
            win.destroy()

        ctk.CTkButton(win, text="💾  GUARDAR DESTINATARIOS",
                      fg_color="#8b1a1a", hover_color="#a52020",
                      height=48, font=("Arial",13,"bold"),
                      command=_guardar).pack(fill="x", padx=20, pady=16)

    def _enviar_pozos_mail(self):
        """
        Genera el Excel del mes seleccionado y lo abre en Outlook para enviar.
        El técnico revisa y aprieta Enviar en Outlook.
        """
        # Obtener destinatarios
        conn = get_db_connection(); c = conn.cursor()
        c.execute("SELECT mails FROM config_mails_pozos WHERE tipo='pozos'")
        row = c.fetchone(); conn.close()
        mails_raw = row[0] if row and row[0] else ""
        destinatarios = [m.strip() for m in mails_raw.splitlines() if m.strip()]

        if not destinatarios:
            messagebox.showwarning("Sin destinatarios",
                "No hay destinatarios configurados.\n"
                "Usá el botón '⚙ Configurar mails' primero.")
            return

        # Generar el Excel en una carpeta temporal
        import tempfile
        meses = ["Enero","Febrero","Marzo","Abril","Mayo","Junio",
                 "Julio","Agosto","Septiembre","Octubre","Noviembre","Diciembre"]
        mes_txt = self._pozos_cmb_mes.get()
        anio    = self._pozos_cmb_anio.get()
        nombre_archivo = f"Pozos_Progresivos_{mes_txt}_{anio}.xlsx"
        temp_dir = tempfile.gettempdir()
        path_excel = os.path.join(temp_dir, nombre_archivo)

        path_excel = self._exportar_pozos_excel(path_destino=path_excel)
        if not path_excel or not os.path.exists(path_excel):
            return  # exportar ya mostró el error

        # Abrir Outlook con el archivo adjunto
        try:
            import win32com.client
            outlook = win32com.client.Dispatch("Outlook.Application")
            mail = outlook.CreateItem(0)
            mail.To = "; ".join(destinatarios)
            mail.Subject = f"Pozos Progresivos — {mes_txt} {anio}"
            mail.Body = (
                f"Buenos días,\n\n"
                f"Se adjunta el relevamiento de pozos progresivos correspondiente a {mes_txt} {anio}.\n\n"
                f"Saludos,\nServicio Técnico — Casino Victoria MDQ"
            )
            mail.Attachments.Add(path_excel)
            mail.Display()  # Abre el borrador en Outlook para revisar antes de enviar

            registrar_auditoria(
                self.usuario_actual, self.rol_actual,
                "Pozos", "Envío por mail",
                f"Mes: {mes_txt} {anio} | Destinatarios: {', '.join(destinatarios)}")

        except ImportError:
            # Sin pywin32, intentar con mailto (sin adjunto)
            import urllib.parse
            asunto = urllib.parse.quote(f"Pozos Progresivos — {mes_txt} {anio}")
            cuerpo = urllib.parse.quote(
                f"Buenos días,\n\nSe adjunta el relevamiento de pozos de {mes_txt} {anio}.\n\nSaludos")
            to = ";".join(destinatarios)
            os.startfile(f"mailto:{to}?subject={asunto}&body={cuerpo}")
            messagebox.showinfo("Archivo listo",
                f"El mail se abrió en tu cliente de correo.\n\n"
                f"Adjuntá manualmente el archivo:\n{path_excel}")
        except Exception as e:
            log_error("_enviar_pozos_mail", e)
            messagebox.showerror("Error al abrir Outlook",
                f"No se pudo abrir Outlook.\n\n"
                f"El Excel fue generado en:\n{path_excel}\n\n"
                f"Podés adjuntarlo manualmente.\n\nError: {e}")
        """Panel de gestión de pozos (solo admin/supervisor)."""
        ctk.CTkLabel(parent, text="Agregar, editar o eliminar pozos. Los cambios aplican inmediatamente.",
                     font=("Arial",10), text_color="#888888").pack(anchor="w", padx=12, pady=(8,4))

        # Scroll con lista de pozos
        scroll = ctk.CTkScrollableFrame(parent, fg_color="transparent")
        scroll.pack(fill="both", expand=True, padx=8, pady=4)

        def _recargar_gestionar():
            for w in scroll.winfo_children(): w.destroy()
            conn = get_db_connection(); c = conn.cursor()
            c.execute("SELECT id, nombre, maq, uid, sector, activo FROM pozos_config ORDER BY orden")
            pozos = c.fetchall(); conn.close()

            for poz_id, nombre, maq, uid, sector, activo in pozos:
                row = ctk.CTkFrame(scroll, fg_color="#2b2b2b" if activo else "#1a1a1a",
                                   corner_radius=4)
                row.pack(fill="x", pady=2, padx=2)
                ctk.CTkLabel(row, text=nombre, width=220, anchor="w",
                             font=("Arial",10,"bold"),
                             text_color="white" if activo else "#555555").pack(side="left", padx=6, pady=4)
                ctk.CTkLabel(row, text=sector, width=140, anchor="w",
                             font=("Arial",9), text_color="#888888").pack(side="left")
                ctk.CTkLabel(row, text=f"MAQ:{maq}", width=55,
                             font=("Arial",9), text_color="#aaaaaa").pack(side="left")
                ctk.CTkLabel(row, text=str(uid), width=100,
                             font=("Arial",9), text_color="#666666").pack(side="left")

                estado_txt = "✅ Activo" if activo else "⛔ Inactivo"
                ctk.CTkButton(row, text=estado_txt, width=90, height=24,
                              fg_color="#27ae60" if activo else "#555555",
                              command=lambda i=poz_id, a=activo: _toggle_activo(i, a)
                              ).pack(side="right", padx=2)
                ctk.CTkButton(row, text="✏", width=30, height=24,
                              fg_color="#2980b9",
                              command=lambda i=poz_id, n=nombre, m=maq,
                                             u=uid, s=sector: _editar(i,n,m,u,s)
                              ).pack(side="right", padx=2)

        def _toggle_activo(poz_id, activo_actual):
            conn = get_db_connection(); c = conn.cursor()
            c.execute("UPDATE pozos_config SET activo=? WHERE id=?",
                      (0 if activo_actual else 1, poz_id))
            conn.commit(); conn.close()
            _recargar_gestionar()
            self._cargar_tabla_pozos()

        def _editar(poz_id, nombre, maq, uid, sector):
            dlg = ctk.CTkToplevel(self); dlg.title("Editar pozo")
            dlg.geometry("450x280"); dlg.grab_set()
            dlg.bind('<Escape>', lambda e: dlg.destroy())
            x = (dlg.winfo_screenwidth()-450)//2; y = (dlg.winfo_screenheight()-280)//2
            dlg.geometry(f"450x280+{x}+{y}")
            ctk.CTkLabel(dlg, text=f"Editar: {nombre}",
                         font=("Arial",12,"bold"), text_color="#c9a84c").pack(pady=(14,8))
            campos = [("Nombre", nombre), ("Sector", sector),
                      ("MAQ.", str(maq)), ("UID", str(uid))]
            entries = {}
            for lbl, val in campos:
                f = ctk.CTkFrame(dlg, fg_color="transparent"); f.pack(fill="x", padx=20, pady=3)
                ctk.CTkLabel(f, text=lbl, width=70, anchor="w").pack(side="left")
                ent = ctk.CTkEntry(f, width=320); ent.pack(side="left")
                ent.insert(0, val); entries[lbl] = ent

            def _ok():
                conn = get_db_connection(); c = conn.cursor()
                c.execute("""UPDATE pozos_config SET nombre=?, sector=?, maq=?, uid=?
                             WHERE id=?""",
                          (entries["Nombre"].get().strip(),
                           entries["Sector"].get().strip(),
                           entries["MAQ."].get().strip(),
                           entries["UID"].get().strip(), poz_id))
                conn.commit(); conn.close()
                dlg.destroy(); _recargar_gestionar(); self._cargar_tabla_pozos()
            ctk.CTkButton(dlg, text="💾 Guardar", fg_color="#27ae60",
                          command=_ok).pack(pady=12)

        _recargar_gestionar()

        # Agregar nuevo pozo
        f_add = ctk.CTkFrame(parent, fg_color="#1e1e1e")
        f_add.pack(fill="x", padx=8, pady=(0,8))
        ctk.CTkLabel(f_add, text="Agregar nuevo pozo:",
                     font=("Arial",11,"bold")).pack(anchor="w", padx=10, pady=(8,2))
        f_n = ctk.CTkFrame(f_add, fg_color="transparent")
        f_n.pack(fill="x", padx=10, pady=(0,8))
        ent_nom = ctk.CTkEntry(f_n, placeholder_text="Nombre del pozo", width=200)
        ent_nom.pack(side="left", padx=3)
        ent_sec = ctk.CTkEntry(f_n, placeholder_text="Sector", width=140)
        ent_sec.pack(side="left", padx=3)
        ent_maq = ctk.CTkEntry(f_n, placeholder_text="MAQ.", width=50)
        ent_maq.pack(side="left", padx=3)
        ent_uid = ctk.CTkEntry(f_n, placeholder_text="UID", width=100)
        ent_uid.pack(side="left", padx=3)
        def _agregar():
            n=ent_nom.get().strip(); s=ent_sec.get().strip()
            m=ent_maq.get().strip(); u=ent_uid.get().strip()
            if not n or not s:
                messagebox.showwarning("!","Nombre y sector son obligatorios."); return
            conn = get_db_connection(); c = conn.cursor()
            c.execute("SELECT MAX(orden) FROM pozos_config")
            max_ord = (c.fetchone()[0] or 0) + 1
            c.execute("INSERT INTO pozos_config (nombre,maq,uid,sector,orden) VALUES (?,?,?,?,?)",
                      (n, m or 0, u, s, max_ord))
            conn.commit(); conn.close()
            ent_nom.delete(0,'end'); ent_sec.delete(0,'end')
            ent_maq.delete(0,'end'); ent_uid.delete(0,'end')
            _recargar_gestionar(); self._cargar_tabla_pozos()
        ctk.CTkButton(f_n, text="➕ Agregar", fg_color="#2980b9",
                      command=_agregar).pack(side="left", padx=6)

    # ═══════════════════════════════════════════════════════════════════════
    #  PANEL TALLER
    # ═══════════════════════════════════════════════════════════════════════

    def setup_taller(self):
        parent = self.tab_taller

        f_head = ctk.CTkFrame(parent, fg_color="#160a0a", corner_radius=0)
        f_head.pack(fill="x")
        ctk.CTkLabel(f_head, text="🔧  Máquinas en Taller",
                     font=("Arial",14,"bold"),
                     text_color="#e67e22").pack(side="left", padx=16, pady=10)
        ctk.CTkButton(f_head, text="📊 Exportar", height=30, width=110,
                      fg_color="#2c3e50",
                      command=self._exportar_taller).pack(side="right", padx=8, pady=8)
        ctk.CTkButton(f_head, text="🔄 Actualizar", height=30, width=110,
                      fg_color="#333",
                      command=self._actualizar_taller).pack(side="right", padx=4, pady=8)

        # Form de ingreso
        f_form = ctk.CTkFrame(parent, fg_color="#1a1a1a", corner_radius=8)
        f_form.pack(fill="x", padx=10, pady=8)
        ctk.CTkLabel(f_form, text="INGRESAR MÁQUINA AL TALLER",
                     font=("Arial",12,"bold"), text_color="#e67e22").pack(anchor="w", padx=14, pady=(10,6))

        f_r1 = ctk.CTkFrame(f_form, fg_color="transparent")
        f_r1.pack(fill="x", padx=12, pady=(0,4))
        ctk.CTkLabel(f_r1, text="UID:", width=45, anchor="w").pack(side="left")
        self._taller_ent_uid = ctk.CTkEntry(f_r1, placeholder_text="MQ0001", width=140)
        self._taller_ent_uid.pack(side="left", padx=6)
        self._taller_ent_uid.bind("<KeyRelease>",
            lambda e: self.filtrar_uids(e, self._taller_ent_uid, self.tab_taller))

        ctk.CTkLabel(f_r1, text="Fecha baja:", width=80, anchor="w").pack(side="left", padx=(14,0))
        self._taller_ent_fecha = ctk.CTkEntry(f_r1, placeholder_text="dd/mm/aaaa", width=115)
        self._taller_ent_fecha.pack(side="left", padx=4)
        self._taller_ent_fecha.insert(0, datetime.now().strftime("%d/%m/%Y"))
        ctk.CTkButton(f_r1, text="📅", width=30,
                      command=lambda: self.elegir_fecha(self._taller_ent_fecha)).pack(side="left", padx=2)

        ctk.CTkLabel(f_r1, text="Técnico:", width=65, anchor="w").pack(side="left", padx=(14,0))
        self._taller_cmb_tec = ctk.CTkComboBox(f_r1, values=["—"], width=160)
        self._taller_cmb_tec.pack(side="left", padx=4)
        self._cargar_tecnicos_taller()

        f_r2 = ctk.CTkFrame(f_form, fg_color="transparent")
        f_r2.pack(fill="x", padx=12, pady=(0,4))

        f_col1 = ctk.CTkFrame(f_r2, fg_color="transparent"); f_col1.pack(side="left", fill="both", expand=True, padx=(0,6))
        ctk.CTkLabel(f_col1, text="¿Qué tiene?", anchor="w", font=("Arial",11)).pack(anchor="w")
        self._taller_ent_tiene = ctk.CTkTextbox(f_col1, height=60, font=("Arial",11))
        self._taller_ent_tiene.pack(fill="x")

        f_col2 = ctk.CTkFrame(f_r2, fg_color="transparent"); f_col2.pack(side="left", fill="both", expand=True, padx=(0,6))
        ctk.CTkLabel(f_col2, text="¿Qué le falta?", anchor="w", font=("Arial",11)).pack(anchor="w")
        self._taller_ent_falta = ctk.CTkTextbox(f_col2, height=60, font=("Arial",11))
        self._taller_ent_falta.pack(fill="x")

        f_col3 = ctk.CTkFrame(f_r2, fg_color="transparent"); f_col3.pack(side="left", fill="both", expand=True)
        ctk.CTkLabel(f_col3, text="¿Qué se compró?", anchor="w", font=("Arial",11)).pack(anchor="w")
        self._taller_ent_compro = ctk.CTkTextbox(f_col3, height=60, font=("Arial",11))
        self._taller_ent_compro.pack(fill="x")

        f_r3 = ctk.CTkFrame(f_form, fg_color="transparent")
        f_r3.pack(fill="x", padx=12, pady=(4,10))
        ctk.CTkButton(f_r3, text="➕ Ingresar al taller", height=32,
                      fg_color="#e67e22", hover_color="#d35400", width=170,
                      command=self._guardar_taller).pack(side="right", padx=12)

        # Lista de máquinas en taller
        self._scroll_taller = ctk.CTkScrollableFrame(parent, fg_color="transparent")
        self._scroll_taller.pack(fill="both", expand=True, padx=10, pady=(0,8))
        self._actualizar_taller()

    def _cargar_tecnicos_taller(self):
        try:
            conn = get_db_connection(); c = conn.cursor()
            c.execute("SELECT nombre FROM tecnicos ORDER BY nombre")
            tecs = ["—"] + [r[0] for r in c.fetchall()]
            conn.close()
            self._taller_cmb_tec.configure(values=tecs)
        except Exception as e:
            log_error("_cargar_tecnicos_taller", e)

    def _guardar_taller(self):
        uid = self._taller_ent_uid.get().strip()
        fecha = self._taller_ent_fecha.get().strip()
        tecnico = self._taller_cmb_tec.get()
        if tecnico == "—": tecnico = ""
        tiene  = self._taller_ent_tiene.get("0.0", "end").strip()
        falta  = self._taller_ent_falta.get("0.0", "end").strip()
        compro = self._taller_ent_compro.get("0.0", "end").strip()

        if not uid:
            messagebox.showwarning("!", "Ingresá el UID de la máquina."); return

        # Verificar que no esté ya en taller
        conn = get_db_connection(); c = conn.cursor()
        c.execute("SELECT COUNT(*) FROM maquinas_taller WHERE uid=? AND estado='Activo'", (uid,))
        if c.fetchone()[0] > 0:
            conn.close()
            messagebox.showerror("Ya en taller", f"La máquina {uid} ya está en el taller."); return

        # Obtener fabricante y modelo del maestro
        fab = "—"; mod = "—"
        if self.df_maestro is not None:
            res = self.df_maestro[self.df_maestro['UID LAYOUT'] == uid]
            if not res.empty:
                fab = str(res.iloc[0].get('FABRICANTE', '—')).strip()
                mod = str(res.iloc[0].get('MODELO', '—')).strip()

        c.execute("""INSERT INTO maquinas_taller
                     (uid, fabricante, modelo, fecha_baja, que_tiene, que_le_falta, que_se_compro, tecnico_baja)
                     VALUES (?,?,?,?,?,?,?,?)""",
                  (uid, fab, mod, fecha, tiene, falta, compro, tecnico))
        conn.commit(); conn.close()

        # Limpiar form
        self._taller_ent_uid.delete(0, 'end')
        self._taller_ent_tiene.delete("0.0", "end")
        self._taller_ent_falta.delete("0.0", "end")
        self._taller_ent_compro.delete("0.0", "end")

        registrar_auditoria(self.usuario_actual, self.rol_actual,
                            "Taller", "Ingreso a taller", f"UID: {uid} | {tiene}")
        backup_automatico()
        self._actualizar_taller()
        messagebox.showinfo("✅", f"Máquina {uid} ingresada al taller.")

    def _actualizar_taller(self):
        for w in self._scroll_taller.winfo_children(): w.destroy()

        conn = get_db_connection(); c = conn.cursor()
        cond_c, params_c = casino_filter(getattr(self, '_casino_actual_id', 0))
        c.execute(f"""SELECT id, uid, fabricante, modelo, fecha_baja,
                            que_tiene, que_le_falta, que_se_compro, tecnico_baja
                     FROM maquinas_taller WHERE estado='Activo'{cond_c}
                     ORDER BY id DESC""", params_c)
        filas = c.fetchall(); conn.close()

        if not filas:
            ctk.CTkLabel(self._scroll_taller,
                         text="✅  No hay máquinas en el taller actualmente.",
                         text_color="#27ae60", font=("Arial",13)).pack(pady=30)
            return

        for t_id, uid, fab, mod, fecha_b, tiene, falta, compro, tec_b in filas:
            # Calcular días
            dias = "?"
            try:
                for fmt in ("%d/%m/%Y %H:%M", "%d/%m/%Y"):
                    try:
                        d_ent = datetime.strptime(fecha_b.strip(), fmt)
                        dias = (datetime.now() - d_ent).days
                        break
                    except: pass
            except: pass

            card = ctk.CTkFrame(self._scroll_taller, fg_color="#1a1000",
                                corner_radius=8, border_width=1,
                                border_color="#e67e22")
            card.pack(fill="x", pady=5, padx=4)

            # Header
            f_h = ctk.CTkFrame(card, fg_color="transparent")
            f_h.pack(fill="x", padx=12, pady=(8,4))
            ctk.CTkLabel(f_h, text=uid, font=("Arial",14,"bold"),
                         text_color="#f1c40f").pack(side="left")
            ctk.CTkLabel(f_h, text=f"  {fab}  ·  {mod}",
                         font=("Arial",11), text_color="#aaaaaa").pack(side="left")
            # Días en taller
            rec = ctk.CTkFrame(f_h, fg_color="#2c1400", corner_radius=6,
                               border_width=1, border_color="#e67e22")
            rec.pack(side="right", padx=4)
            ctk.CTkLabel(rec, text=f"{dias}d en taller",
                         font=("Arial",11,"bold"), text_color="#e67e22").pack(padx=8, pady=3)

            # Detalles
            f_d = ctk.CTkFrame(card, fg_color="transparent")
            f_d.pack(fill="x", padx=12, pady=(0,4))
            for lbl, val, color in [
                ("Qué tiene:", tiene, "#e74c3c"),
                ("Qué le falta:", falta, "#e67e22"),
                ("Qué se compró:", compro, "#27ae60"),
            ]:
                if val:
                    fi = ctk.CTkFrame(f_d, fg_color="transparent")
                    fi.pack(anchor="w")
                    ctk.CTkLabel(fi, text=lbl, width=110, anchor="w",
                                 font=("Arial",10,"bold"),
                                 text_color=color).pack(side="left")
                    ctk.CTkLabel(fi, text=val, anchor="w",
                                 font=("Arial",10)).pack(side="left")

            # Datos de ingreso + botón editar + botón pasar a FS
            f_b = ctk.CTkFrame(card, fg_color="transparent")
            f_b.pack(fill="x", padx=12, pady=(2,4))
            info_txt = f"Ingreso: {fecha_b}"
            if tec_b: info_txt += f"  |  Técnico: {tec_b}"
            ctk.CTkLabel(f_b, text=info_txt, font=("Arial",10),
                         text_color="#666666").pack(side="left")
            ctk.CTkButton(f_b, text="🔄 Pasar a FS", height=28, width=110,
                          fg_color="#c0392b",
                          command=lambda i=t_id, u=uid: self._pasar_taller_a_fs(i, u)
                          ).pack(side="right", padx=4)
            ctk.CTkButton(f_b, text="✏ Editar", height=28, width=85,
                          fg_color="#2980b9",
                          command=lambda i=t_id, u=uid, ti=tiene, fa=falta, co=compro:
                              self._editar_taller(i, u, ti, fa, co)
                          ).pack(side="right", padx=4)

            # ── Repuestos documentados del taller ───────────────────────
            f_rep_head = ctk.CTkFrame(card, fg_color="transparent")
            f_rep_head.pack(fill="x", padx=12, pady=(4,2))
            ctk.CTkLabel(f_rep_head, text="🔩 Repuestos / N° Serie",
                         font=("Arial",10,"bold"),
                         text_color="#c9a84c").pack(side="left")
            ctk.CTkButton(f_rep_head, text="➕", width=30, height=22,
                          fg_color="#e67e22",
                          command=lambda i=t_id, u=uid: self._abrir_agregar_rep_taller(i, u)
                          ).pack(side="right", padx=4)
            if self.rol_actual in ("admin","supervisor"):
                ctk.CTkButton(f_rep_head, text="📦", width=30, height=22,
                              fg_color="#8e44ad", hover_color="#7d3c98",
                              command=lambda u=uid, i=t_id: self._ped_crear_desde_uid(u, "Taller", i)
                              ).pack(side="right", padx=(0,2))

            scroll_rep = ctk.CTkScrollableFrame(card, fg_color="transparent", height=90)
            scroll_rep.pack(fill="x", padx=12, pady=(0,8))

            # Guardar referencia al scroll para poder actualizarlo
            card._scroll_rep = scroll_rep
            card._t_id = t_id
            card._uid  = uid
            self._cargar_repuestos_taller_en(scroll_rep, t_id, uid)

    def _cargar_repuestos_taller_en(self, scroll, taller_id, uid):
        """Carga repuestos de taller en un scroll específico (una card)."""
        for w in scroll.winfo_children(): w.destroy()
        conn = get_db_connection(); c = conn.cursor()
        c.execute("""SELECT id, parte, nro_serie, descripcion, ruta_foto, fecha
                     FROM fs_repuestos WHERE taller_id=? ORDER BY id""", (taller_id,))
        repuestos = c.fetchall(); conn.close()

        if not repuestos:
            ctk.CTkLabel(scroll, text="Sin repuestos. Usá ➕ para agregar.",
                         text_color="#555555", font=("Arial",9)).pack(pady=4)
            return
        self._dibujar_lista_repuestos(scroll, repuestos, taller_id=taller_id, uid=uid)

    def _abrir_agregar_rep_taller(self, taller_id, uid):
        """Wrapper para agregar repuesto desde el taller."""
        self._detalle_rep_taller_id = taller_id
        self._detalle_rep_fs_id     = None
        self._detalle_rep_uid       = uid
        self._agregar_repuesto_fs(None, uid)

    def _pasar_taller_a_fs(self, taller_id, uid):
        """Mueve la máquina del taller a FS activa para después darla de alta."""
        if not messagebox.askyesno("Pasar a FS",
                f"¿Pasar la máquina {uid} a Fuera de Servicio?\n\n"
                f"Desde FS podrás darla de alta cuando vuelva a la sala."):
            return
        conn = get_db_connection(); c = conn.cursor()
        # Cerrar registro de taller
        c.execute("""UPDATE maquinas_taller SET estado='Devuelta_a_FS',
                     fecha_vuelta=? WHERE id=?""",
                  (datetime.now().strftime("%d/%m/%Y %H:%M"), taller_id))
        # Verificar si ya tiene una FS activa
        c.execute("SELECT COUNT(*) FROM fuera_servicio WHERE uid=? AND estado='Activo'", (uid,))
        ya_en_fs = c.fetchone()[0]
        if not ya_en_fs:
            # Crear FS nueva
            c.execute("""SELECT fabricante, modelo FROM maquinas_taller WHERE id=?""", (taller_id,))
            row = c.fetchone()
            fab = row[0] if row else "—"
            mod = row[1] if row else "—"
            c.execute("""INSERT INTO fuera_servicio
                         (uid, fabricante, modelo, fecha_entrada, motivo, tecnico, estado)
                         VALUES (?,?,?,?,?,?,?)""",
                      (uid, fab, mod,
                       datetime.now().strftime("%d/%m/%Y %H:%M"),
                       "Vuelta del taller — pendiente de alta",
                       self.usuario_actual, "Activo"))
        conn.commit(); conn.close()
        registrar_auditoria(self.usuario_actual, self.rol_actual,
                            "Taller", "Pasada a FS", f"UID: {uid}")
        backup_automatico()
        self._actualizar_taller()
        self.actualizar_tabla_fs()
        messagebox.showinfo("✅", f"Máquina {uid} movida a FS.\nDesdé FS podés darla de alta.")

    def _editar_taller(self, taller_id, uid, tiene_act, falta_act, compro_act):
        """Popup para editar los detalles de una máquina en taller."""
        win = ctk.CTkToplevel(self)
        win.title(f"Editar taller — {uid}")
        win.geometry("520x310")
        win.grab_set()
        win.bind('<Escape>', lambda e: win.destroy())
        x = (win.winfo_screenwidth() - 520) // 2
        y = (win.winfo_screenheight() - 310) // 2
        win.geometry(f"520x310+{x}+{y}")

        ctk.CTkLabel(win, text=f"Editar información de {uid}",
                     font=("Arial",13,"bold"), text_color="#e67e22").pack(pady=(14,8))

        for lbl, val, attr in [
            ("¿Qué tiene?", tiene_act, "_ed_tiene"),
            ("¿Qué le falta?", falta_act, "_ed_falta"),
            ("¿Qué se compró?", compro_act, "_ed_compro"),
        ]:
            f = ctk.CTkFrame(win, fg_color="transparent")
            f.pack(fill="x", padx=20, pady=4)
            ctk.CTkLabel(f, text=lbl, width=110, anchor="w").pack(side="left")
            ent = ctk.CTkEntry(f, width=360)
            ent.pack(side="left", padx=6)
            ent.insert(0, val or "")
            setattr(win, attr, ent)

        def _guardar():
            conn = get_db_connection(); c = conn.cursor()
            c.execute("""UPDATE maquinas_taller SET
                         que_tiene=?, que_le_falta=?, que_se_compro=? WHERE id=?""",
                      (win._ed_tiene.get().strip(),
                       win._ed_falta.get().strip(),
                       win._ed_compro.get().strip(), taller_id))
            conn.commit(); conn.close()
            registrar_auditoria(self.usuario_actual, self.rol_actual,
                                "Taller", "Edición", f"UID: {uid}")
            win.destroy()
            self._actualizar_taller()

        ctk.CTkButton(win, text="💾 Guardar cambios", fg_color="#27ae60",
                      command=_guardar).pack(pady=14)

    def _exportar_taller(self):
        """Exporta las máquinas actualmente en taller a PDF y Excel."""
        conn = get_db_connection(); c = conn.cursor()
        c.execute("""SELECT uid, fabricante, modelo, fecha_baja,
                            que_tiene, que_le_falta, que_se_compro, tecnico_baja
                     FROM maquinas_taller WHERE estado='Activo' ORDER BY id DESC""")
        filas = c.fetchall(); conn.close()

        if not filas:
            messagebox.showinfo("Sin datos", "No hay máquinas en el taller."); return

        ruta = ruta_app()
        carpeta = os.path.join(ruta, "exportaciones")
        os.makedirs(carpeta, exist_ok=True)
        ts = datetime.now().strftime("%Y%m%d_%H%M%S")

        # Excel
        xlsx_ok = False
        try:
            import openpyxl
            from openpyxl.styles import Font, PatternFill, Alignment
            wb = openpyxl.Workbook(); ws = wb.active; ws.title = "Taller"
            headers = ["UID","Fabricante","Modelo","Fecha Baja","Días",
                       "Qué tiene","Qué le falta","Qué se compró","Técnico"]
            ws.append(headers)
            for i, h in enumerate(headers, 1):
                cell = ws.cell(1, i)
                cell.font = Font(bold=True, color="FFFFFF")
                cell.fill = PatternFill("solid", fgColor="E67E22")

            for uid, fab, mod, fecha_b, tiene, falta, compro, tec in filas:
                dias = "?"
                try:
                    for fmt in ("%d/%m/%Y %H:%M", "%d/%m/%Y"):
                        try:
                            d_ent = datetime.strptime(fecha_b.strip(), fmt)
                            dias = (datetime.now() - d_ent).days; break
                        except: pass
                except: pass
                ws.append([uid, fab or "—", mod or "—", fecha_b, dias,
                           tiene or "—", falta or "—", compro or "—", tec or "—"])

            for col in ws.columns:
                ws.column_dimensions[col[0].column_letter].width = min(
                    max(len(str(c.value or "")) for c in col) + 4, 50)

            xlsx_path = os.path.join(carpeta, f"taller_{ts}.xlsx")
            wb.save(xlsx_path)
            xlsx_ok = True
        except Exception as e:
            log_error("_exportar_taller.xlsx", e)

        # PDF
        pdf_ok = False
        try:
            from reportlab.lib.pagesizes import A4, landscape
            from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer
            from reportlab.lib.styles import getSampleStyleSheet
            from reportlab.lib import colors as rc
            from reportlab.lib.units import cm

            pdf_path = os.path.join(carpeta, f"taller_{ts}.pdf")
            doc = SimpleDocTemplate(pdf_path, pagesize=landscape(A4),
                                    topMargin=1.5*cm, bottomMargin=1.5*cm,
                                    leftMargin=1.5*cm, rightMargin=1.5*cm)
            styles = getSampleStyleSheet(); elementos = []
            elementos.append(Paragraph("<b>Máquinas en Taller</b>", styles['Title']))
            elementos.append(Paragraph(
                f"Casino Victoria MDQ  |  Generado: {datetime.now().strftime('%d/%m/%Y %H:%M')}  "
                f"|  Total: {len(filas)}", styles['Normal']))
            elementos.append(Spacer(1, 10))

            datos = [["UID","Fabricante","Modelo","Fecha Baja","Días","Qué tiene","Qué le falta","Qué se compró"]]
            for uid, fab, mod, fecha_b, tiene, falta, compro, tec in filas:
                dias = "?"
                try:
                    for fmt in ("%d/%m/%Y %H:%M", "%d/%m/%Y"):
                        try:
                            d_ent = datetime.strptime(fecha_b.strip(), fmt)
                            dias = str((datetime.now() - d_ent).days); break
                        except: pass
                except: pass
                datos.append([uid, fab or "—", mod or "—", fecha_b, dias,
                              (tiene or "—")[:40], (falta or "—")[:40], (compro or "—")[:40]])

            t = Table(datos, colWidths=[2.5*cm,3*cm,3*cm,3*cm,1.5*cm,5*cm,5*cm,5*cm], repeatRows=1)
            t.setStyle(TableStyle([
                ('BACKGROUND',(0,0),(-1,0), rc.HexColor("#e67e22")),
                ('TEXTCOLOR', (0,0),(-1,0), rc.white),
                ('FONTNAME',  (0,0),(-1,0), 'Helvetica-Bold'),
                ('FONTSIZE',  (0,0),(-1,0), 8),
                ('ROWBACKGROUNDS',(0,1),(-1,-1),[rc.HexColor("#fff8f0"),rc.HexColor("#fde8cc")]),
                ('FONTNAME',  (0,1),(-1,-1),'Helvetica'),
                ('FONTSIZE',  (0,1),(-1,-1), 7.5),
                ('GRID',      (0,0),(-1,-1), 0.3, rc.HexColor("#aaaaaa")),
                ('PADDING',   (0,0),(-1,-1), 3),
                ('ALIGN',     (4,1),(4,-1), 'CENTER'),
                ('FONTNAME',  (4,1),(4,-1), 'Helvetica-Bold'),
            ]))
            elementos.append(t)
            doc.build(elementos)
            pdf_ok = True
        except Exception as e:
            log_error("_exportar_taller.pdf", e)

        if pdf_ok or xlsx_ok:
            msg = f"Exportado en:\n{carpeta}\n\n"
            if pdf_ok: msg += f"📄 taller_{ts}.pdf\n"
            if xlsx_ok: msg += f"📊 taller_{ts}.xlsx"
            messagebox.showinfo("✅", msg)
            if xlsx_ok: os.startfile(xlsx_path)
            elif pdf_ok: os.startfile(pdf_path)

    def setup_reparadas(self):
        f = ctk.CTkFrame(self.tab_reparadas, fg_color="transparent"); f.pack(fill="x", padx=10, pady=10)
        self.busc_rep = ctk.CTkEntry(f, placeholder_text="Buscar...", width=350)
        self.busc_rep.pack(side="right", padx=10)
        self.busc_rep.bind("<KeyRelease>", lambda e: self.actualizar_reparadas())
        self.scroll_rep = ctk.CTkScrollableFrame(self.tab_reparadas)
        self.scroll_rep.pack(fill="both", expand=True, padx=10, pady=10)
        self.actualizar_reparadas()

    def actualizar_reparadas(self):
        filtro = f"%{self.busc_rep.get()}%"
        conn = get_db_connection(); c = conn.cursor()
        ph = "%s" if _USAR_POSTGRES else "?"
        cond_c, params_c = casino_filter(getattr(self, '_casino_actual_id', 0), "fs")
        c.execute(f"""SELECT fs.id, fs.uid, fs.fabricante, fs.modelo, fs.area, fs.fecha_entrada, fs.fecha_alta, fs.tecnico_alta,
                            COALESCE(d.estado_repuesto,''), COALESCE(d.notas,''), COALESCE(d.archivo_path,'')
                     FROM fuera_servicio fs
                     LEFT JOIN detalle_fs d ON d.fs_id = fs.id
                     WHERE fs.estado='Reparada' AND (fs.uid LIKE {ph} OR fs.tecnico_alta LIKE {ph}){cond_c}
                     ORDER BY fs.fecha_alta DESC""", [filtro, filtro] + params_c)
        filas = c.fetchall(); conn.close()

        for w in self.scroll_rep.winfo_children(): w.destroy()

        hdr = ctk.CTkFrame(self.scroll_rep, fg_color="#27ae60")
        hdr.pack(fill="x", pady=(0,2), padx=2)
        for col, ancho in [("UID",80),("MARCA",90),("MODELO",100),("SECTOR",75),
                           ("ENTRADA",115),("ALTA",115),("TÉCNICO",115),("DÍAS FS",60),("",240)]:
            ctk.CTkLabel(hdr, text=col, width=ancho, font=("Arial",12,"bold"), anchor="center").pack(side="left", padx=2)

        for fila in filas:
            fs_id, uid, fab, modelo, area, fecha_ent, fecha_alta, tec_alta, est_rep, notas, archivo = fila

            dias_fs = "?"
            try:
                fe = None; fa = None
                for fmt in ("%d/%m/%Y %H:%M", "%d/%m/%Y"):
                    try: fe = datetime.strptime(fecha_ent.strip(), fmt); break
                    except: pass
                for fmt in ("%d/%m/%Y %H:%M", "%d/%m/%Y"):
                    try: fa = datetime.strptime(fecha_alta.strip(), fmt); break
                    except: pass
                if fe and fa: dias_fs = (fa - fe).days
            except Exception as e:
                log_error("actualizar_reparadas.dias_fs", e)

            row = ctk.CTkFrame(self.scroll_rep, fg_color="#2b2b2b")
            row.pack(fill="x", pady=1, padx=2)

            for val, ancho in [(uid,80),(fab,90),(modelo,100),(area,75),
                               (fecha_ent,115),(fecha_alta,115),(tec_alta,115)]:
                ctk.CTkLabel(row, text=str(val or ""), width=ancho, anchor="w", font=("Arial",11)).pack(side="left", padx=2)

            ctk.CTkLabel(row, text=f"{dias_fs}d", width=60, anchor="center",
                         font=("Arial",12,"bold"), text_color="#3498db").pack(side="left", padx=2)

            tiene_detalle = bool(notas or archivo)
            ctk.CTkButton(row, text="📋 Ver detalle", width=90, height=26,
                          fg_color="#2980b9" if tiene_detalle else "#444444",
                          command=lambda n=notas, a=archivo, u=uid: self.ver_detalle_historial(u, n, a)).pack(side="left", padx=3)
            ctk.CTkButton(row, text="📍 Plano", width=72, height=26, fg_color="#7d3c98",
                          command=lambda u=uid: self._ir_a_plano_uid(u)).pack(side="left", padx=3)
            ctk.CTkButton(row, text="📦 Stock", width=72, height=26, fg_color="#1a5276",
                          command=lambda i=fs_id, u=uid: self._hist_popup_stock_fs(i, u)).pack(side="left", padx=3)

    def ver_detalle_historial(self, uid, notas, archivo):
        win = Toplevel(self)
        win.title(f"Detalle FS — {uid}")
        win.geometry("500x380")
        win.attributes('-topmost', True)
        win.configure(bg="#1e1e1e")

        ctk.CTkLabel(win, text=f"Detalle de reparación — UID: {uid}", font=("Arial",14,"bold")).pack(pady=(15,5), padx=20, anchor="w")
        ctk.CTkLabel(win, text="Notas / Observaciones:", font=("Arial",12,"bold")).pack(padx=20, anchor="w")
        txt = ctk.CTkTextbox(win, height=160, state="normal")
        txt.pack(fill="x", padx=20, pady=5)
        txt.insert("0.0", notas if notas else "Sin notas registradas.")
        txt.configure(state="disabled")

        ctk.CTkLabel(win, text="Archivo adjunto:", font=("Arial",12,"bold")).pack(padx=20, anchor="w", pady=(10,0))
        if archivo and os.path.exists(archivo):
            nombre = os.path.basename(archivo)
            ctk.CTkLabel(win, text=f"📎 {nombre}", text_color="#3498db", font=("Arial",12)).pack(padx=20, anchor="w")
            ctk.CTkButton(win, text="📂 Abrir archivo", fg_color="#2980b9",
                          command=lambda: os.startfile(archivo)).pack(padx=20, pady=8, anchor="w")
        else:
            ctk.CTkLabel(win, text="Sin archivo adjunto.", text_color="#888888", font=("Arial",12)).pack(padx=20, anchor="w")
        ctk.CTkButton(win, text="Cerrar", fg_color="#555555", command=win.destroy).pack(pady=15)

    def setup_documentacion(self):
        parent = self.tab_doc
        f_izq = ctk.CTkFrame(parent, width=380, fg_color="#160a0a")
        f_izq.pack(side="left", fill="y")
        f_izq.pack_propagate(False)

        ctk.CTkLabel(f_izq, text="GENERADOR DE NOTAS",
                     font=("Arial",14,"bold"), text_color="#c9a84c").pack(pady=(14,6))

        self.tipo_doc = ctk.CTkSegmentedButton(
            f_izq, values=["CLEAR","HABILITACIÓN"],
            fg_color="#2a0a0a", selected_color="#8b1a1a",
            command=self._on_tipo_doc_cambio)
        self.tipo_doc.set("HABILITACIÓN")
        self.tipo_doc.pack(pady=8, padx=18, fill="x")

        self.ent_uid_doc = ctk.CTkEntry(f_izq, placeholder_text="Buscar UID...")
        self.ent_uid_doc.pack(pady=4, fill="x", padx=18)
        self.ent_uid_doc.bind("<KeyRelease>",
                               lambda e: self.filtrar_uids(e, self.ent_uid_doc, parent))


        # Técnico(s) que firman — multi-selección
        ctk.CTkLabel(f_izq, text="Técnico/s que firman:", anchor="w",
                     font=("Arial", 11)).pack(padx=18, anchor="w")
        conn_t = get_db_connection(); c_t = conn_t.cursor()
        c_t.execute("SELECT nombre FROM tecnicos ORDER BY nombre")
        _nombres_tec = [r[0] for r in c_t.fetchall()]
        conn_t.close()
        if not _nombres_tec:
            _nombres_tec = ["Sin técnicos — agregá uno en Técnicos"]

        self._tec_vars = {}
        f_tec_scroll = ctk.CTkScrollableFrame(f_izq, fg_color="#111122", height=90)
        f_tec_scroll.pack(fill="x", padx=18, pady=(2,4))
        for nombre in _nombres_tec:
            var = ctk.BooleanVar()
            self._tec_vars[nombre] = var
            ctk.CTkCheckBox(f_tec_scroll, text=nombre, variable=var, font=("Arial",10), height=24).pack(anchor="w", padx=4, pady=1)
        # Auto-seleccionar técnico logueado si existe
        if self.usuario_actual in self._tec_vars:
            self._tec_vars[self.usuario_actual].set(True)
        elif _nombres_tec and _nombres_tec[0] != "Sin técnicos — agregá uno en Técnicos":
            self._tec_vars[_nombres_tec[0]].set(True)

        # Mantener compatibilidad: cmb_tec_doc apunta al primero seleccionado
        class _FakeCmb:
            def __init__(self, vars_dict):
                self._v = vars_dict
            def get(self):
                sel = [n for n,v in self._v.items() if v.get()]
                return sel[0] if sel else ""
            def configure(self, **kw): pass
            def set(self, v): pass
        self.cmb_tec_doc = _FakeCmb(self._tec_vars)


        # Checkbox borra — solo visible en CLEAR
        self._frame_borra = ctk.CTkFrame(f_izq, fg_color="transparent")
        self.check_borra = ctk.CTkCheckBox(self._frame_borra, text="Borra Contadores")
        self.check_borra.pack(side="left")

        ctk.CTkButton(f_izq, text="➕ Cargar Máquina",
                      fg_color="#2980b9", hover_color="#1a6fa8",
                      command=self.agregar_a_lote_pdf).pack(pady=6, padx=18, fill="x")

        ctk.CTkButton(f_izq, text="📄 GENERAR DOCUMENTO",
                      fg_color="#27ae60", hover_color="#1e8449",
                      height=44, font=("Arial",12,"bold"),
                      command=self.exportar_pdf).pack(pady=6, padx=18, fill="x")

        ctk.CTkButton(f_izq, text="📑 Ver Historial de Notas",
                      fg_color="#8b1a1a", hover_color="#a52020", height=32,
                      command=lambda: self._ir_a("historial_notas")
                      ).pack(pady=(0,8), padx=18, fill="x")

        self.f_lista_pdf = ctk.CTkScrollableFrame(parent, label_text="Máquinas a exportar")
        self.f_lista_pdf.pack(side="right", fill="both", expand=True, padx=10, pady=10)

        # Inicializar visibilidad del checkbox
        self._on_tipo_doc_cambio("HABILITACIÓN")

    def _on_tipo_doc_cambio(self, tipo):
        """Muestra el checkbox Borra Contadores solo en CLEAR.
        Si hay máquinas en el lote, avisa y limpia para evitar mezclas."""
        if self.lote_pdf:
            confirmar = messagebox.askyesno(
                "Cambio de tipo",
                f"Estás cambiando a {tipo}.\n\n"
                f"Hay {len(self.lote_pdf)} máquina(s) en el lote del tipo anterior.\n"
                f"¿Querés limpiar el lote y empezar de nuevo?",
                icon="warning"
            )
            if confirmar:
                self.lote_pdf.clear()
                self.actualizar_vista_lote_pdf()
            else:
                # Revertir la selección al tipo anterior
                tipo_anterior = "HABILITACIÓN" if tipo == "CLEAR" else "CLEAR"
                self.tipo_doc.set(tipo_anterior)
                return

        if tipo == "CLEAR":
            self._frame_borra.pack(fill="x", padx=18, pady=(0,4))
        else:
            self._frame_borra.pack_forget()

    def _exportar_pdf_general(self):
        """Genera y guarda un informe de Tarea General (sin UID de máquina)."""
        tecnicos_sel = [n for n,(v,_) in self._tec_vars_carga.items() if v.get()] if hasattr(self, '_tec_vars_carga') else []
        if not tecnicos_sel:
            messagebox.showwarning("Técnico requerido","Seleccioná al menos un técnico."); return
        tecnico_principal = tecnicos_sel[0]
        tecnicos_csv = ",".join(tecnicos_sel)
        cat = self._cmb_cat_general.get()
        desc_extra = self._ent_general_desc.get().strip()
        uid_fake = f"[{cat}]"
        comentario = self.txt_coment_c.get("0.0","end").strip()
        if desc_extra: comentario = f"{desc_extra}\n{comentario}" if comentario else desc_extra
        turno = self.cmb_turno_c.get()
        leg = ""
        for n,(v,l) in self._tec_vars_carga.items():
            if v.get(): leg = l; break
        ahora = datetime.now(); fecha = ahora.strftime("%d/%m/%Y"); fecha_iso = ahora.strftime("%Y-%m-%d")
        conn = get_db_connection(); c = conn.cursor()
        c.execute("""INSERT INTO informes (fecha,fecha_iso,uid,fabricante,modelo,juego,legajo,nombre_apellido,
                     tipo_tarea,subtipo,turno,sector,comentarios,tecnicos_csv)
                     VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?)""",
                  (fecha,fecha_iso,uid_fake,"—","—","Tarea General",
                   leg, tecnicos_csv, cat, cat, turno, cat, comentario, tecnicos_csv))
        conn.commit(); conn.close()
        registrar_auditoria(self.usuario_actual,self.rol_actual,"Informe","Tarea General",
                            f"{uid_fake} | {cat} | {tecnicos_csv}")
        messagebox.showinfo("✅ Guardado",f"Tarea General registrada:\n{cat}\n{desc_extra}\nTécnico/s: {tecnicos_csv}")

    def agregar_a_lote_pdf(self):
        uid = self.ent_uid_doc.get().strip()
        if not uid:
            messagebox.showwarning("Atención", "Ingresá un UID."); return
        ruta = ruta_app()
        try:
            sufijo_m = {"MDQ": "", "PNM": "_PNM", "MTH": "_MTH"}.get(_casino_codigo_activo, "")
            carpeta_maestros = os.path.join(ruta, "maestros")
            os.makedirs(carpeta_maestros, exist_ok=True)
            
            archivo_m = os.path.join(carpeta_maestros, f"maestro y dapias{sufijo_m}.xlsx")
            if not os.path.exists(archivo_m):
                archivo_m = os.path.join(ruta, f"maestro y dapias{sufijo_m}.xlsx")
            
            df = pd.read_excel(archivo_m, header=1)
            df.columns = [str(c).strip().upper() for c in df.columns]
            df['UID LAYOUT'] = df['UID LAYOUT'].astype(str).str.split('.').str[0].str.strip()
            res = df[df['UID LAYOUT'] == uid]
            if not res.empty:
                sv = res.iloc[0].get('SERIAL', res.iloc[0].get('NRO SERIE','S/N'))
                self.lote_pdf.append({
                    "uid":   uid,
                    "serie": str(sv),
                    "juego": str(res.iloc[0].get('JUEGO','S/D')),
                    "fab":   str(res.iloc[0].get('FABRICANTE','S/D')),
                    "borra": self.check_borra.get() == 1,  # bool para {% if m.borra %}
                })
                self.actualizar_vista_lote_pdf()
                self.ent_uid_doc.delete(0, 'end')
            else:
                messagebox.showwarning("Error", f"UID {uid} no encontrado.")
        except Exception as e:
            messagebox.showerror("Error", f"Problema con Excel: {e}")

    def actualizar_vista_lote_pdf(self):
        for w in self.f_lista_pdf.winfo_children(): w.destroy()
        tipo_activo = self.tipo_doc.get() if hasattr(self, 'tipo_doc') else "CLEAR"
        for i, m in enumerate(self.lote_pdf):
            f = ctk.CTkFrame(self.f_lista_pdf, fg_color="#1a0a0a", corner_radius=6)
            f.pack(fill="x", pady=2, padx=5)
            # Solo mostrar [✓ Borra] si el tipo activo es CLEAR (evita confusión visual)
            borra_txt = "  [✓ Borra]" if (m.get("borra") and tipo_activo == "CLEAR") else ""
            ctk.CTkLabel(f, text=f"{m['uid']}  |  {m['fab']}  |  {m['juego']}{borra_txt}",
                         anchor="w").pack(side="left", padx=10, pady=4)
            ctk.CTkButton(f, text="✖", width=30, fg_color="#8b1a1a",
                          command=lambda idx=i: [self.lote_pdf.pop(idx),
                                                  self.actualizar_vista_lote_pdf()]
                          ).pack(side="right", padx=5)

    def exportar_pdf(self):
        # Modo Tarea General — no necesita lote de máquinas
        if hasattr(self, '_modo_carga') and self._modo_carga.get() == "general":
            self._exportar_pdf_general()
            return

        if not self.lote_pdf:
            messagebox.showwarning("Atención", "La lista está vacía.")
            return

        tecnicos_sel = [n for n,v in self._tec_vars.items() if v.get()] if hasattr(self, '_tec_vars') else []
        tecnico = tecnicos_sel[0] if tecnicos_sel else self.cmb_tec_doc.get().strip()
        tecnicos_csv = ",".join(tecnicos_sel) if tecnicos_sel else tecnico
        self._tecnicos_csv_last = tecnicos_csv
        if not tecnico or tecnico == "Sin técnicos" or tecnico == "":
            messagebox.showwarning("Técnico requerido",
                "Seleccioná al menos un técnico antes de generar el documento.")
            return

        try:
            ruta_b   = ruta_app()
            tipo     = self.tipo_doc.get()
            # tecnico ya está validado arriba
            f        = datetime.now()

            ds = ["lunes","martes","miércoles","jueves","viernes","sábado","domingo"]
            ms = ["enero","febrero","marzo","abril","mayo","junio","julio","agosto",
                  "septiembre","octubre","noviembre","diciembre"]
            fecha_txt = f"Mar del Plata, {ds[f.weekday()]}, {f.day} de {ms[f.month-1]} de {f.year}"

            out_folder = os.path.join(ruta_b, "pedidos generados")
            os.makedirs(out_folder, exist_ok=True)

            # Número correlativo por tipo
            conn = get_db_connection(); c = conn.cursor()
            c.execute("SELECT COUNT(*) FROM historial_notas WHERE tipo=?", (tipo,))
            nro = c.fetchone()[0] + 1
            conn.close()
            prefijo = "CLR" if tipo == "CLEAR" else "HAB"
            numero  = f"{prefijo}-{f.strftime('%Y')}-{nro:04d}"

            nombre_docx = f"{tipo}_{f.strftime('%Y%m%d_%H%M%S')}.docx"
            ruta_docx   = os.path.join(out_folder, nombre_docx)
            ruta_pdf    = ruta_docx.replace(".docx", ".pdf")

            # Seleccionar plantilla según tipo y casino activo
            carpeta_plantillas = os.path.join(ruta_b, "plantillas")
            casino = _casino_codigo_activo  # MDQ, PNM, MTH

            if tipo == "CLEAR":
                plantilla = os.path.join(carpeta_plantillas, f"plantilla_clear_{casino}.docx")
                # Fallback a plantilla genérica si no existe la del casino
                if not os.path.exists(plantilla):
                    plantilla = os.path.join(ruta_b, "plantilla_clear.docx")
                maquinas_ctx = [
                    {"uid":   m["uid"], "serie": m["serie"],
                     "juego": m["juego"], "fab": m["fab"],
                     "borra": bool(m.get("borra"))}
                    for m in self.lote_pdf
                ]
            else:
                plantilla = os.path.join(carpeta_plantillas, f"plantilla_habilitacion_{casino}.docx")
                if not os.path.exists(plantilla):
                    plantilla = os.path.join(ruta_b, "plantilla_habilitacion.docx")
                maquinas_ctx = [
                    {"uid":   m["uid"], "serie": m["serie"],
                     "juego": m["juego"], "fab": m["fab"]}
                    for m in self.lote_pdf
                ]

            # Verificar que la plantilla existe
            if not os.path.exists(plantilla):
                messagebox.showerror("Plantilla no encontrada",
                    f"No se encontró:\n{os.path.basename(plantilla)}\n\n"
                    f"Copiá la plantilla a la misma carpeta del programa:\n{ruta_b}")
                return

            # Verificar que la carpeta de salida tiene permisos de escritura
            try:
                test_file = os.path.join(out_folder, "_test_permisos.tmp")
                with open(test_file, 'w') as tf: tf.write("test")
                os.remove(test_file)
            except Exception as e:
                messagebox.showerror("Sin permisos de escritura",
                    f"No se puede escribir en:\n{out_folder}\n\n"
                    f"Verificá que tenés permisos en esa carpeta.\n\nDetalle: {e}")
                return

            # Generar DOCX desde plantilla
            tpl = DocxTemplate(plantilla)
            tpl.render({"fecha": fecha_txt, "tecnico": tecnicos_csv, "maquinas": maquinas_ctx})
            tpl.save(ruta_docx)

            # Verificar que el DOCX se generó antes de convertir
            if not os.path.exists(ruta_docx):
                messagebox.showerror("Error al generar DOCX",
                    "No se pudo crear el archivo Word intermedio.\n"
                    "Verificá que la plantilla es válida y tenés permisos de escritura.")
                return

            # Convertir a PDF — intenta con docx2pdf, fallback a abrir el DOCX
            pdf_generado = False
            error_conversion = ""

            try:
                convert(ruta_docx, ruta_pdf)
                if os.path.exists(ruta_pdf):
                    pdf_generado = True
            except Exception as e:
                error_conversion = str(e)
                log_error("exportar_pdf.convert", e)

            # Si convert() no generó el PDF, intentar con Word COM directamente
            if not pdf_generado:
                try:
                    import win32com.client
                    word = win32com.client.Dispatch("Word.Application")
                    word.Visible = False
                    doc_w = word.Documents.Open(ruta_docx)
                    doc_w.SaveAs(ruta_pdf, FileFormat=17)  # 17 = wdFormatPDF
                    doc_w.Close()
                    word.Quit()
                    if os.path.exists(ruta_pdf):
                        pdf_generado = True
                except Exception as e2:
                    error_conversion += f" | COM: {e2}"
                    log_error("exportar_pdf.word_com", e2)

            if pdf_generado:
                # Borrar DOCX temporal
                try:
                    os.remove(ruta_docx)
                except Exception as e:
                    log_error("exportar_pdf.borrar_docx", e)

                # Abrir PDF
                try:
                    os.startfile(ruta_pdf)
                except Exception as e:
                    log_error("exportar_pdf.abrir_pdf", e)
                    messagebox.showinfo("PDF generado",
                        f"PDF guardado en:\n{ruta_pdf}\n\n"
                        f"No se pudo abrir automáticamente, abrilo desde esa carpeta.")
            else:
                # Fallback: el DOCX está generado, lo abro y explico
                try:
                    os.startfile(ruta_docx)
                except: pass
                messagebox.showwarning("PDF no disponible",
                    f"No se pudo convertir a PDF automáticamente.\n\n"
                    f"Se abrió el archivo Word en:\n{ruta_docx}\n\n"
                    f"Para convertirlo: Archivo → Guardar como → PDF\n\n"
                    f"Detalle del error: {error_conversion}")
                # Guardar en historial apuntando al DOCX
                uids_str = ", ".join(m["uid"] for m in self.lote_pdf)
                conn = get_db_connection(); c = conn.cursor()
                c.execute("""INSERT INTO historial_notas
                             (numero,tipo,fecha_doc,tecnico,maquinas,ruta_archivo,fecha_creacion)
                             VALUES (?,?,?,?,?,?,?)""",
                          (numero, tipo, fecha_txt, tecnico, uids_str,
                           ruta_docx, f.strftime("%d/%m/%Y %H:%M")))
                conn.commit(); conn.close()
                registrar_auditoria(
                    self.usuario_actual, self.rol_actual,
                    "Documento", f"Generar nota {tipo} (solo DOCX)",
                    f"N°: {numero} | Técnico: {tecnico} | UIDs: {uids_str}")
                self.lote_pdf.clear()
                self.actualizar_vista_lote_pdf()
                return

            # Guardar en historial
            uids_str = ", ".join(m["uid"] for m in self.lote_pdf)
            conn = get_db_connection(); c = conn.cursor()
            c.execute("""INSERT INTO historial_notas
                         (numero,tipo,fecha_doc,tecnico,maquinas,ruta_archivo,fecha_creacion)
                         VALUES (?,?,?,?,?,?,?)""",
                      (numero, tipo, fecha_txt, tecnico, uids_str,
                       ruta_pdf, f.strftime("%d/%m/%Y %H:%M")))
            conn.commit(); conn.close()

            # Auditoría
            registrar_auditoria(
                self.usuario_actual, self.rol_actual,
                "Documento", f"Generar nota {tipo}",
                f"N°: {numero} | Técnico: {tecnico} | UIDs: {uids_str}"
            )

            # Mensaje de éxito
            messagebox.showinfo("✅ Generado",
                f"Nota N°: {numero}\n"
                f"Tipo: {tipo}\n"
                f"Máquinas: {uids_str}\n\n"
                f"PDF generado y abierto correctamente.")

            self.lote_pdf.clear()
            self.actualizar_vista_lote_pdf()

        except Exception as e:
            log_error("exportar_pdf", e)
            messagebox.showerror("Error al generar documento",
                f"No se pudo generar el documento.\n\n"
                f"Error: {e}\n\n"
                f"Verificá que:\n"
                f"• Microsoft Word está instalado en esta PC\n"
                f"• Las plantillas están en la carpeta del programa\n"
                f"• Tenés permisos de escritura\n\n"
                f"Detalle guardado en errores.log")

    # ── Historial de Notas generadas ──────────────────────────────────────────
    def setup_historial_notas(self):
        parent = self.tab_historial_notas

        f_head = ctk.CTkFrame(parent, fg_color="#160a0a", corner_radius=0)
        f_head.pack(fill="x")
        ctk.CTkLabel(f_head, text="📑  Historial de Notas Generadas",
                     font=("Arial",14,"bold"), text_color="#c9a84c").pack(side="left", padx=16, pady=10)
        ctk.CTkButton(f_head, text="🔄 Actualizar", height=30, fg_color="#2c2c2c",
                      command=self._cargar_historial_notas).pack(side="right", padx=12)

        # Tabs por tipo
        self._hn_filtro = ctk.CTkSegmentedButton(
            parent, values=["Todos","CLEAR","HABILITACIÓN"],
            fg_color="#2a0a0a", selected_color="#8b1a1a",
            command=lambda v: self._cargar_historial_notas())
        self._hn_filtro.set("Todos")
        self._hn_filtro.pack(fill="x", padx=12, pady=6)

        # Filtros adicionales: máquina y fecha
        f_filtros = ctk.CTkFrame(parent, fg_color="transparent")
        f_filtros.pack(fill="x", padx=12, pady=(0, 4))

        ctk.CTkLabel(f_filtros, text="Máquina:", width=70, anchor="w").pack(side="left", padx=(4,2))
        self._hn_uid = ctk.CTkEntry(f_filtros, placeholder_text="UID...", width=130)
        self._hn_uid.pack(side="left", padx=4)

        ctk.CTkLabel(f_filtros, text="Desde:", width=50, anchor="w").pack(side="left", padx=(10,2))
        self._hn_desde = ctk.CTkEntry(f_filtros, placeholder_text="dd/mm/aaaa", width=110)
        self._hn_desde.pack(side="left", padx=2)
        ctk.CTkButton(f_filtros, text="📅", width=30,
                      command=lambda: self.elegir_fecha(self._hn_desde)).pack(side="left", padx=1)

        ctk.CTkLabel(f_filtros, text="Hasta:", width=50, anchor="w").pack(side="left", padx=(8,2))
        self._hn_hasta = ctk.CTkEntry(f_filtros, placeholder_text="dd/mm/aaaa", width=110)
        self._hn_hasta.pack(side="left", padx=2)
        ctk.CTkButton(f_filtros, text="📅", width=30,
                      command=lambda: self.elegir_fecha(self._hn_hasta)).pack(side="left", padx=1)

        ctk.CTkButton(f_filtros, text="🔍 Buscar", width=90, height=28,
                      fg_color="#34495e",
                      command=self._cargar_historial_notas).pack(side="left", padx=8)
        ctk.CTkButton(f_filtros, text="🗑", width=36, height=28,
                      fg_color="#555555",
                      command=self._limpiar_filtros_notas).pack(side="left", padx=2)

        self.scroll_hnotas = ctk.CTkScrollableFrame(parent, fg_color="transparent")
        self.scroll_hnotas.pack(fill="both", expand=True, padx=12, pady=8)
        self._cargar_historial_notas()

    def _limpiar_filtros_notas(self):
        self._hn_uid.delete(0, 'end')
        self._hn_desde.delete(0, 'end')
        self._hn_hasta.delete(0, 'end')
        self._hn_filtro.set("Todos")
        self._cargar_historial_notas()

    def _cargar_historial_notas(self):
        for w in self.scroll_hnotas.winfo_children(): w.destroy()

        filtro  = self._hn_filtro.get()
        uid_f   = self._hn_uid.get().strip() if hasattr(self, '_hn_uid') else ""
        desde_f = self._hn_desde.get().strip() if hasattr(self, '_hn_desde') else ""
        hasta_f = self._hn_hasta.get().strip() if hasattr(self, '_hn_hasta') else ""

        conn = get_db_connection(); c = conn.cursor()

        query = "SELECT numero,tipo,fecha_creacion,tecnico,maquinas,ruta_archivo FROM historial_notas WHERE 1=1"
        params = []

        if filtro != "Todos":
            query += " AND tipo=?"; params.append(filtro)

        if uid_f:
            query += " AND maquinas LIKE ?"; params.append(f"%{uid_f}%")

        # Filtro de fecha sobre fecha_creacion (formato dd/mm/yyyy hh:mm)
        try:
            if desde_f:
                d_iso = datetime.strptime(desde_f, "%d/%m/%Y").strftime("%Y-%m-%d")
                # La fecha_creacion está en formato dd/mm/yyyy, comparamos con SUBSTR
                query += " AND (SUBSTR(fecha_creacion,7,4)||'-'||SUBSTR(fecha_creacion,4,2)||'-'||SUBSTR(fecha_creacion,1,2)) >= ?"
                params.append(d_iso)
            if hasta_f:
                h_iso = datetime.strptime(hasta_f, "%d/%m/%Y").strftime("%Y-%m-%d")
                query += " AND (SUBSTR(fecha_creacion,7,4)||'-'||SUBSTR(fecha_creacion,4,2)||'-'||SUBSTR(fecha_creacion,1,2)) <= ?"
                params.append(h_iso)
        except Exception as e:
            log_error("_cargar_historial_notas.fechas", e)

        query += " ORDER BY id DESC LIMIT 200"
        c.execute(query, params)
        rows = c.fetchall(); conn.close()

        if not rows:
            ctk.CTkLabel(self.scroll_hnotas,
                         text="Sin resultados con esos filtros.",
                         text_color="#888888", font=("Arial",12)).pack(pady=30)
            return

        # Header
        hdr = ctk.CTkFrame(self.scroll_hnotas, fg_color="#8b1a1a", corner_radius=6)
        hdr.pack(fill="x", pady=(0,3), padx=2)
        for col, ancho in [("N°",115),("TIPO",108),("FECHA",130),
                           ("TÉCNICO",130),("MÁQUINAS",280),("",96)]:
            ctk.CTkLabel(hdr, text=col, width=ancho,
                         font=("Arial",10,"bold"), anchor="w").pack(side="left", padx=4, pady=4)

        for numero, tipo, fecha_c, tecnico, maquinas, ruta_arch in rows:
            color = "#c9a84c" if tipo == "CLEAR" else "#2980b9"
            row = ctk.CTkFrame(self.scroll_hnotas, fg_color="#1a0a0a", corner_radius=5)
            row.pack(fill="x", pady=2, padx=2)

            for txt, ancho in [(numero,115),(tipo,108),(fecha_c or "",130),
                               (tecnico or "",130),(maquinas or "",280)]:
                ctk.CTkLabel(row, text=str(txt), width=ancho, anchor="w",
                             font=("Arial",10),
                             text_color=color if txt == numero else "white"
                             ).pack(side="left", padx=4, pady=4)

            existe = bool(ruta_arch and os.path.exists(ruta_arch))
            ctk.CTkButton(row,
                          text="📂 Abrir" if existe else "❌ N/A",
                          width=88, height=26,
                          fg_color="#27ae60" if existe else "#444",
                          hover_color="#1e8449" if existe else "#444",
                          state="normal" if existe else "disabled",
                          command=lambda p=ruta_arch: os.startfile(p)
                          ).pack(side="left", padx=4, pady=3)

    def setup_historial(self):
        # ─── Estado interno de paginación ───
        self._hist_pagina_actual = 1
        self._hist_total_paginas = 1
        self._hist_total_filas   = 0
        self._hist_por_pagina    = 100

        # ─── Fila 1: UID + Técnico + Turno ───
        f1 = ctk.CTkFrame(self.tab_historial, fg_color="transparent")
        f1.pack(fill="x", padx=10, pady=(10, 2))

        ctk.CTkLabel(f1, text="UID:", width=40, anchor="w").pack(side="left", padx=(5,2))
        self.busc_hist = ctk.CTkEntry(f1, placeholder_text="Buscar por UID...", width=200)
        self.busc_hist.pack(side="left", padx=5)
        # Autocompletado de UID igual que en Carga y FS
        self.busc_hist.bind("<KeyRelease>",
            lambda e: self.filtrar_uids(e, self.busc_hist, self.tab_historial))

        ctk.CTkLabel(f1, text="Técnico:", width=60, anchor="w").pack(side="left", padx=(12,2))
        # Dropdown de técnicos desde la DB
        self._hist_tecnicos_lista = ["Todos"]
        self.cmb_tec_hist = ctk.CTkComboBox(
            f1, values=self._hist_tecnicos_lista, width=190,
            command=lambda _: None)
        self.cmb_tec_hist.set("Todos")
        self.cmb_tec_hist.pack(side="left", padx=5)
        self._actualizar_combo_tecnicos_historial()

        ctk.CTkLabel(f1, text="Turno:", width=50, anchor="w").pack(side="left", padx=(12,2))
        self.cmb_turno_h = ctk.CTkComboBox(
            f1, values=["Todos", "Mañana", "Tarde", "Noche"], width=120)
        self.cmb_turno_h.set("Todos"); self.cmb_turno_h.pack(side="left", padx=5)

        # ─── Fila 2: Fechas (preseleccionadas con la jornada actual) ───
        f2 = ctk.CTkFrame(self.tab_historial, fg_color="transparent")
        f2.pack(fill="x", padx=10, pady=(2, 5))
        ctk.CTkLabel(f2, text="Desde:", width=50, anchor="w").pack(side="left", padx=(5,2))
        self.ent_fecha_desde = ctk.CTkEntry(f2, placeholder_text="dd/mm/aaaa", width=120)
        self.ent_fecha_desde.pack(side="left", padx=2)
        ctk.CTkButton(f2, text="📅", width=35,
                      command=lambda: self.elegir_fecha(self.ent_fecha_desde)).pack(side="left", padx=2)
        ctk.CTkLabel(f2, text="Hasta:", width=50, anchor="w").pack(side="left", padx=(10,2))
        self.ent_fecha_hasta = ctk.CTkEntry(f2, placeholder_text="dd/mm/aaaa", width=120)
        self.ent_fecha_hasta.pack(side="left", padx=2)
        ctk.CTkButton(f2, text="📅", width=35,
                      command=lambda: self.elegir_fecha(self.ent_fecha_hasta)).pack(side="left", padx=2)
        ctk.CTkButton(f2, text="🔍 BUSCAR", width=100,
                      command=lambda: self.actualizar_historial(reset_pagina=True)
                      ).pack(side="left", padx=15)
        ctk.CTkButton(f2, text="🗑 LIMPIAR", width=100, fg_color="#555555",
                      command=self.limpiar_filtros_historial).pack(side="left", padx=5)
        ctk.CTkButton(f2, text="📦 EXPORTAR TODO", width=150, fg_color="#7d6608",
                      command=self.exportar_historial_pdf_todo).pack(side="right", padx=4)
        ctk.CTkButton(f2, text="📄 EXPORTAR PÁGINA", width=160, fg_color="#c0392b",
                      command=self.exportar_historial_pdf).pack(side="right", padx=4)

        self.lbl_resultado = ctk.CTkLabel(
            self.tab_historial,
            text="Mostrando la jornada actual — cambiá las fechas para ver histórico",
            text_color="#aaaaaa", font=("Arial", 12))
        self.lbl_resultado.pack(anchor="w", padx=15)
        self.scroll_hist = ctk.CTkScrollableFrame(self.tab_historial)
        self.scroll_hist.pack(fill="both", expand=True, padx=10, pady=5)

        # ─── Barra de paginación ───
        self.frame_paginacion = ctk.CTkFrame(
            self.tab_historial, fg_color="transparent", height=40)
        self.frame_paginacion.pack(fill="x", padx=10, pady=(2, 8))
        self.btn_pag_anterior = ctk.CTkButton(
            self.frame_paginacion, text="◀ Anterior", width=110, height=30,
            fg_color="#34495e", hover_color="#4a6378",
            command=lambda: self._ir_a_pagina_hist(self._hist_pagina_actual - 1))
        self.btn_pag_anterior.pack(side="left", padx=5)
        self.lbl_pag_info = ctk.CTkLabel(
            self.frame_paginacion, text="—",
            font=("Arial", 12, "bold"), text_color="#c9a84c")
        self.lbl_pag_info.pack(side="left", expand=True)
        self.btn_pag_siguiente = ctk.CTkButton(
            self.frame_paginacion, text="Siguiente ▶", width=110, height=30,
            fg_color="#34495e", hover_color="#4a6378",
            command=lambda: self._ir_a_pagina_hist(self._hist_pagina_actual + 1))
        self.btn_pag_siguiente.pack(side="right", padx=5)
        self.btn_pag_anterior.configure(state="disabled")
        self.btn_pag_siguiente.configure(state="disabled")

        # Precargar con la jornada actual
        self._precargar_jornada_historial()

    def _precargar_jornada_historial(self):
        """Precarga las fechas del historial con la jornada actual y busca."""
        ahora = datetime.now()
        # Jornada: arranca a las 06:00 de hoy (o ayer si es antes de las 06:00)
        if ahora.hour < 6:
            inicio = ahora.replace(hour=6, minute=0, second=0, microsecond=0) - \
                     __import__('datetime').timedelta(days=1)
        else:
            inicio = ahora.replace(hour=6, minute=0, second=0, microsecond=0)
        self.ent_fecha_desde.delete(0, 'end')
        self.ent_fecha_desde.insert(0, inicio.strftime("%d/%m/%Y"))
        self.ent_fecha_hasta.delete(0, 'end')
        self.ent_fecha_hasta.insert(0, ahora.strftime("%d/%m/%Y"))
        self.actualizar_historial(reset_pagina=True)

    def _actualizar_combo_tecnicos_historial(self):
        """Carga la lista de técnicos en el combo del historial."""
        try:
            conn = get_db_connection(); c = conn.cursor()
            c.execute("SELECT nombre FROM tecnicos ORDER BY nombre")
            nombres = ["Todos"] + [r[0] for r in c.fetchall()]
            conn.close()
            self.cmb_tec_hist.configure(values=nombres)
        except Exception as e:
            log_error("_actualizar_combo_tecnicos_historial", e)

    def limpiar_filtros_historial(self):
        self.busc_hist.delete(0, 'end')
        self.cmb_tec_hist.set("Todos")
        self.cmb_turno_h.set("Todos")
        # Al limpiar, mostrar solo el día de hoy
        hoy = datetime.now().strftime("%d/%m/%Y")
        self.ent_fecha_desde.delete(0, 'end')
        self.ent_fecha_desde.insert(0, hoy)
        self.ent_fecha_hasta.delete(0, 'end')
        self.ent_fecha_hasta.insert(0, hoy)
        self.actualizar_historial(reset_pagina=True)

    def _construir_query_historial(self):
        """WHERE compartido entre COUNT, página y EXPORTAR TODO."""
        texto       = self.busc_hist.get().strip()
        tecnico     = self.cmb_tec_hist.get()
        turno       = self.cmb_turno_h.get()
        fecha_desde = self.ent_fecha_desde.get().strip()
        fecha_hasta = self.ent_fecha_hasta.get().strip()

        ph = "%s" if _USAR_POSTGRES else "?"
        where = " WHERE 1=1"
        params = []

        # Filtro casino
        cond_c, params_c = casino_filter(getattr(self, '_casino_actual_id', 0))
        where += cond_c
        params += params_c

        if texto:
            where += f" AND uid LIKE {ph}"
            params.append(f"%{texto}%")
        if tecnico and tecnico != "Todos":
            where += f" AND nombre_apellido LIKE {ph}"
            params.append(f"%{tecnico}%")
        if turno != "Todos":
            where += f" AND turno = {ph}"
            params.append(turno)

        try:
            if fecha_desde:
                f_desde_iso = datetime.strptime(fecha_desde, "%d/%m/%Y").strftime("%Y-%m-%d")
                where += f" AND fecha_iso >= {ph}"
                params.append(f_desde_iso)
            if fecha_hasta:
                f_hasta_iso = datetime.strptime(fecha_hasta, "%d/%m/%Y").strftime("%Y-%m-%d")
                where += f" AND fecha_iso <= {ph}"
                params.append(f_hasta_iso)
        except Exception as e:
            log_error("_construir_query_historial.fechas", e)

        return where, params

    def _ir_a_pagina_hist(self, n):
        if n < 1 or n > self._hist_total_paginas:
            return
        self._hist_pagina_actual = n
        self.actualizar_historial(reset_pagina=False)

    def actualizar_historial(self, reset_pagina=True):
        if reset_pagina:
            self._hist_pagina_actual = 1

        where, params = self._construir_query_historial()
        offset = (self._hist_pagina_actual - 1) * self._hist_por_pagina
        ph = "%s" if _USAR_POSTGRES else "?"

        # Clave de caché incluye filtros y página
        clave = f"hist_{_casino_codigo_activo}_{where}_{params}_{offset}"
        cached = cache_get(clave)

        if cached:
            total, filas = cached
        else:
            conn = get_db_connection(); c = conn.cursor()
            c.execute("SELECT COUNT(*) FROM informes" + where, params)
            total = c.fetchone()[0]
            c.execute(
                "SELECT id, uid, fabricante, modelo, fecha, tipo_tarea, turno, "
                "COALESCE(NULLIF(tecnicos_csv,''), nombre_apellido) as tecnico_display, comentarios "
                f"FROM informes" + where + f" ORDER BY fecha_iso DESC, id DESC LIMIT {ph} OFFSET {ph}",
                params + [self._hist_por_pagina, offset]
            )
            filas = c.fetchall()
            conn.close()
            cache_set(clave, (total, filas), ttl=20)

        self._hist_total_filas = total
        self._hist_total_paginas = max(1, (total + self._hist_por_pagina - 1) // self._hist_por_pagina)
        if self._hist_pagina_actual > self._hist_total_paginas:
            self._hist_pagina_actual = 1

        # Etiqueta resultado
        if self._hist_total_filas == 0:
            self.lbl_resultado.configure(text="  Sin resultados con esos filtros.")
        else:
            desde = offset + 1
            hasta = offset + len(filas)
            self.lbl_resultado.configure(
                text=f"  Mostrando {desde}–{hasta} de {self._hist_total_filas} registro(s)"
            )

        # Paginación
        self.lbl_pag_info.configure(text=f"Página {self._hist_pagina_actual} de {self._hist_total_paginas}")
        self.btn_pag_anterior.configure(state="normal" if self._hist_pagina_actual > 1 else "disabled")
        self.btn_pag_siguiente.configure(state="normal" if self._hist_pagina_actual < self._hist_total_paginas else "disabled")

        for w in self.scroll_hist.winfo_children(): w.destroy()
        self.update_idletasks()

        # ── Anchos de columna (px) ────────────────────────────────────────────
        # col:  0=UID  1=MÁQUINA  2=FECHA  3=TAREA  4=TURNO  5=TÉCNICO  6=OBS  7=BTNS
        _CW = [82, 130, 86, 100, 62, 108, 0, 70]
        # col 6 (OBS) es la única que crece — weight=1 en columngonfigure

        # ── Header ───────────────────────────────────────────────────────────
        hdr = ctk.CTkFrame(self.scroll_hist, fg_color="#1a5276")
        hdr.pack(fill="x", pady=(0,1), padx=2)
        _HDR_COLS = [("UID",0),("MÁQUINA",1),("FECHA",2),("TAREA",3),
                     ("TURNO",4),("TÉCNICO",5),("OBS.",6),("",7)]
        for txt, ci in _HDR_COLS:
            hdr.columnconfigure(ci, weight=(1 if ci==6 else 0),
                                minsize=(_CW[ci] if _CW[ci] else 0))
            ctk.CTkLabel(hdr, text=txt,
                         width=_CW[ci] if _CW[ci] else 0,
                         font=("Arial", 10, "bold"), anchor="center"
                         ).grid(row=0, column=ci, sticky="ew", padx=2, pady=5)

        # ── Filas ─────────────────────────────────────────────────────────────
        for idx, f in enumerate(filas):
            bg = "#2b2b2b" if idx % 2 == 0 else "#222230"
            row = ctk.CTkFrame(self.scroll_hist, fg_color=bg)
            row.pack(fill="x", pady=0, padx=2)

            # columnconfigure idéntico al header
            for ci, cw in enumerate(_CW):
                row.columnconfigure(ci, weight=(1 if ci==6 else 0),
                                    minsize=(cw if cw else 0))

            inf_id, uid_v, fab, modelo, fecha, tipo, t_turno, tec, obs = f
            obs_limpio = " ".join((obs or "").split())
            fab_txt    = (fab    or "").upper()
            model_txt  = (modelo or "")

            # col 0 — UID
            ctk.CTkLabel(row, text=str(uid_v or ""), width=_CW[0],
                         anchor="center", font=("Arial", 10)
                         ).grid(row=0, column=0, rowspan=2, sticky="nsew", padx=2, pady=3)

            # col 1 — MÁQUINA: fab en fila 0, modelo en fila 1
            ctk.CTkLabel(row, text=fab_txt, width=_CW[1],
                         anchor="center", font=("Arial", 9, "bold")
                         ).grid(row=0, column=1, sticky="sew", padx=2, pady=(4,0))
            ctk.CTkLabel(row, text=model_txt, width=_CW[1],
                         anchor="center", font=("Arial", 9), text_color="#aaaaaa"
                         ).grid(row=1, column=1, sticky="new", padx=2, pady=(0,4))

            # col 2–5 — FECHA / TAREA / TURNO / TÉCNICO (centrados verticalmente)
            for ci, val in [(2,fecha),(3,tipo),(4,t_turno),(5,tec)]:
                ctk.CTkLabel(row, text=str(val or ""), width=_CW[ci],
                             anchor="center", font=("Arial", 10)
                             ).grid(row=0, column=ci, rowspan=2,
                                    sticky="nsew", padx=2, pady=3)

            # col 6 — OBS: texto truncado + botón expandir
            obs_corto = obs_limpio[:80] + "..." if len(obs_limpio) > 80 else obs_limpio

            def _popup_obs(texto=obs_limpio, uid=uid_v, fecha_=fecha):
                pw = ctk.CTkToplevel()
                pw.title(f"Observación — UID {uid} ({fecha_})")
                pw.geometry("520x300")
                pw.transient(self)
                pw.grab_set()
                ctk.CTkLabel(pw, text=f"UID: {uid}  |  Fecha: {fecha_}",
                             font=("Arial", 11, "bold")).pack(pady=(12,4), padx=16, anchor="w")
                txt = ctk.CTkTextbox(pw, font=("Arial", 11), wrap="word")
                txt.pack(fill="both", expand=True, padx=16, pady=(0,12))
                txt.insert("0.0", texto)
                txt.configure(state="disabled")

            f_obs = ctk.CTkFrame(row, fg_color="transparent")
            f_obs.grid(row=0, column=6, rowspan=2, sticky="nsew", padx=4, pady=3)
            f_obs.columnconfigure(0, weight=1)

            lbl_obs = ctk.CTkLabel(f_obs, text=obs_corto,
                                   anchor="nw", justify="left",
                                   font=("Arial", 10), text_color="#cccccc",
                                   wraplength=350)
            lbl_obs.grid(row=0, column=0, sticky="nsew", padx=2)

            if len(obs_limpio) > 80:
                ctk.CTkButton(f_obs, text="👁 ver", width=50, height=20,
                              fg_color="#2e4057", hover_color="#3a5068",
                              font=("Arial", 9),
                              command=_popup_obs).grid(row=1, column=0, sticky="w", padx=2, pady=(0,2))

            # col 7 — BOTONES: uno arriba del otro
            f_btns = ctk.CTkFrame(row, fg_color="transparent", width=_CW[7])
            f_btns.grid(row=0, column=7, rowspan=2, sticky="ns", padx=3, pady=3)
            f_btns.grid_propagate(False)
            ctk.CTkButton(f_btns, text="📍 Plano", width=64, height=22,
                          fg_color="#7d3c98", hover_color="#6c3483", font=("Arial", 10),
                          command=lambda u=uid_v: self._ir_a_plano_uid(u)
                          ).pack(pady=(4,2))
            ctk.CTkButton(f_btns, text="📦 Stock", width=64, height=22,
                          fg_color="#1a5276", hover_color="#154360", font=("Arial", 10),
                          command=lambda u=uid_v, f_=fecha: self._hist_popup_stock_informe(u, f_)
                          ).pack(pady=(2,4))

            # Actualizar wraplength de OBS cuando el frame termine de dibujarse
            def _update_wrap(event, lbl=lbl_obs, row_=row):
                try:
                    w_disp = row_.winfo_width() - sum(_CW[:6]) - _CW[7] - 30
                    if w_disp > 100:
                        lbl.configure(wraplength=w_disp)
                except Exception:
                    pass
            row.bind("<Configure>", _update_wrap)

        self._ultima_consulta_hist = filas

    def exportar_historial_pdf(self):
        filas = getattr(self, '_ultima_consulta_hist', [])
        if not filas:
            messagebox.showwarning("Atención", "No hay datos para exportar. Hacé una búsqueda primero.")
            return
        try:
            from reportlab.lib.pagesizes import A4, landscape
            from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer
            from reportlab.lib.styles import getSampleStyleSheet
            from reportlab.lib import colors as rl_colors

            ruta = ruta_app()
            carpeta = os.path.join(ruta, "exportaciones")
            os.makedirs(carpeta, exist_ok=True)
            nombre = f"historial_{datetime.now().strftime('%Y%m%d_%H%M%S')}.pdf"
            path_final = os.path.join(carpeta, nombre)

            doc = SimpleDocTemplate(path_final, pagesize=landscape(A4),
                                    topMargin=20, bottomMargin=20, leftMargin=20, rightMargin=20)
            styles = getSampleStyleSheet()
            elementos = []

            from reportlab.platypus import Paragraph
            elementos.append(Paragraph(
                f"<b>Historial de Informes — La Biblia del Técnico</b>",
                styles['Title']
            ))
            elementos.append(Paragraph(
                f"Generado el {datetime.now().strftime('%d/%m/%Y %H:%M')} | {len(filas)} registros",
                styles['Normal']
            ))
            elementos.append(Spacer(1, 12))

            from reportlab.lib.styles import ParagraphStyle
            from reportlab.lib.enums import TA_LEFT, TA_CENTER
            # Estilos de celda
            estilo_com = ParagraphStyle('com', fontName='Helvetica', fontSize=7,
                                        leading=9, wordWrap='LTR',
                                        textColor=rl_colors.HexColor("#e0e0e0"))
            estilo_cell = ParagraphStyle('cell', fontName='Helvetica', fontSize=7.5,
                                         leading=10, wordWrap='LTR',
                                         textColor=rl_colors.HexColor("#e0e0e0"))
            estilo_hdr = ParagraphStyle('hdr', fontName='Helvetica-Bold', fontSize=9,
                                        textColor=rl_colors.white, alignment=1,
                                        leading=11)

            # A4 landscape: 841.89pt - márgenes (20+20) = 801pt disponibles
            # Columnas: UID=62  FAB=88  MOD=82  FECHA=60  TAREA=78  TURNO=46  TÉC=88  COM=297
            # Total: 62+88+82+60+78+46+88+297 = 801 ✓
            col_widths = [62, 88, 82, 60, 78, 46, 88, 297]

            headers = [Paragraph(h, estilo_hdr) for h in
                       ["UID", "Fabricante", "Modelo", "Fecha",
                        "Tipo Tarea", "Turno", "Técnico", "Comentarios"]]
            datos = [headers]
            for f in filas:
                _, uid_v, fab, mod, fecha_v, tipo_v, turno_v, tec_v, com_v = f
                com_txt = " ".join((str(com_v) if com_v else "—").split())
                datos.append([
                    Paragraph(str(uid_v  or "—"), estilo_cell),
                    Paragraph(str(fab    or "—"), estilo_cell),
                    Paragraph(str(mod    or "—"), estilo_cell),
                    Paragraph(str(fecha_v or "—"), estilo_cell),
                    Paragraph(str(tipo_v or "—"), estilo_cell),
                    Paragraph(str(turno_v or "—"), estilo_cell),
                    Paragraph(str(tec_v  or "—"), estilo_cell),
                    Paragraph(com_txt,             estilo_com),
                ])

            tabla = Table(datos, colWidths=col_widths, repeatRows=1, hAlign='LEFT')
            tabla.setStyle(TableStyle([
                ('BACKGROUND',    (0,0), (-1,0),  rl_colors.HexColor("#1a5276")),
                ('TEXTCOLOR',     (0,0), (-1,0),  rl_colors.white),
                ('ALIGN',         (0,0), (-1,0),  'CENTER'),
                ('VALIGN',        (0,0), (-1,0),  'MIDDLE'),
                ('ROWBACKGROUNDS',(0,1), (-1,-1),
                    [rl_colors.HexColor("#2b2b2b"), rl_colors.HexColor("#1e1e1e")]),
                ('GRID',          (0,0), (-1,-1), 0.3, rl_colors.HexColor("#555555")),
                ('VALIGN',        (0,1), (-1,-1), 'TOP'),
                ('TOPPADDING',    (0,0), (-1,-1), 3),
                ('BOTTOMPADDING', (0,0), (-1,-1), 3),
                ('LEFTPADDING',   (0,0), (-1,-1), 4),
                ('RIGHTPADDING',  (0,0), (-1,-1), 4),
            ]))
            elementos.append(tabla)
            doc.build(elementos)

            messagebox.showinfo("✅ Exportado", f"PDF guardado en:\n{path_final}")
            os.startfile(path_final)

            # AUDITORÍA: registrar exportación
            registrar_auditoria(
                self.usuario_actual, self.rol_actual,
                "Documento", "Exportar PDF Historial",
                f"Archivo: {nombre} | {len(filas)} registros"
            )

        except ImportError:
            messagebox.showerror("Módulo faltante",
                "Para exportar PDF instalá reportlab:\n\npip install reportlab\n\n"
                "También podés exportar en Excel si preferís.")
        except Exception as e:
            messagebox.showerror("Error al generar PDF", str(e))

    def exportar_historial_pdf_todo(self):
        """
        Exporta TODO el resultado filtrado (no solo la página visible).
        Confirma con el usuario primero porque puede tardar si son muchos miles.
        """
        # Necesitamos saber cuántos son. Re-ejecutamos el COUNT con los mismos filtros.
        where, params = self._construir_query_historial()
        conn = get_db_connection(); c = conn.cursor()
        c.execute("SELECT COUNT(*) FROM informes" + where, params)
        total = c.fetchone()[0]
        conn.close()

        if total == 0:
            messagebox.showwarning("Sin datos",
                "No hay registros con esos filtros. Hacé una búsqueda primero.")
            return

        # Aviso de espera si son muchos
        msg = (f"Se van a exportar {total:,} registros.\n\n"
               + ("El archivo puede ser grande y tardar varios segundos.\n"
                  if total > 1000 else
                  "Esto va a ser rápido.\n")
               + "\n¿Continuar?")
        if not messagebox.askyesno("Exportar TODO el filtrado", msg):
            return

        try:
            from reportlab.lib.pagesizes import A4, landscape
            from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer
            from reportlab.lib.styles import getSampleStyleSheet
            from reportlab.lib import colors as rl_colors

            # Traer TODO
            conn = get_db_connection(); c = conn.cursor()
            c.execute(
                "SELECT uid, fabricante, modelo, fecha, tipo_tarea, turno, "
                "COALESCE(NULLIF(tecnicos_csv,''), nombre_apellido) as tecnico_display, comentarios "
                "FROM informes" + where + " ORDER BY id DESC", params)
            filas = c.fetchall()
            conn.close()

            ruta = ruta_app()
            carpeta = os.path.join(ruta, "exportaciones")
            os.makedirs(carpeta, exist_ok=True)
            nombre = f"historial_TODO_{datetime.now().strftime('%Y%m%d_%H%M%S')}.pdf"
            path_final = os.path.join(carpeta, nombre)

            doc = SimpleDocTemplate(path_final, pagesize=landscape(A4),
                                    topMargin=20, bottomMargin=20,
                                    leftMargin=20, rightMargin=20)
            styles = getSampleStyleSheet()
            elementos = []

            # Encabezado con descripción de filtros aplicados
            filtros_desc = []
            if self.busc_hist.get().strip():
                filtros_desc.append(f"Texto: '{self.busc_hist.get().strip()}'")
            if hasattr(self, 'cmb_tec_hist') and self.cmb_tec_hist.get() not in ("Todos", ""):
                filtros_desc.append(f"Técnico: '{self.cmb_tec_hist.get()}'")
            if self.cmb_turno_h.get() != "Todos":
                filtros_desc.append(f"Turno: {self.cmb_turno_h.get()}")
            if self.ent_fecha_desde.get().strip():
                filtros_desc.append(f"Desde: {self.ent_fecha_desde.get().strip()}")
            if self.ent_fecha_hasta.get().strip():
                filtros_desc.append(f"Hasta: {self.ent_fecha_hasta.get().strip()}")
            filtros_txt = " | ".join(filtros_desc) if filtros_desc else "Sin filtros (todos los registros)"

            elementos.append(Paragraph(
                "<b>Historial de Informes — Exportación Completa</b>", styles['Title']))
            elementos.append(Paragraph(
                f"Generado el {datetime.now().strftime('%d/%m/%Y %H:%M')} | "
                f"{len(filas):,} registros | Por: {self.usuario_actual}",
                styles['Normal']))
            elementos.append(Paragraph(
                f"<b>Filtros aplicados:</b> {filtros_txt}", styles['Normal']))
            elementos.append(Spacer(1, 12))

            from reportlab.lib.styles import ParagraphStyle
            estilo_com  = ParagraphStyle('com2', fontName='Helvetica', fontSize=7,
                                         leading=9, wordWrap='LTR',
                                         textColor=rl_colors.HexColor("#111111"))
            estilo_cell = ParagraphStyle('cell2', fontName='Helvetica', fontSize=7.5,
                                          leading=10, wordWrap='LTR',
                                          textColor=rl_colors.HexColor("#111111"))
            estilo_hdr  = ParagraphStyle('hdr2', fontName='Helvetica-Bold', fontSize=9,
                                          textColor=rl_colors.white, alignment=1, leading=11)

            # A4 landscape 801pt: UID=62 FAB=88 MOD=82 FECHA=60 TAREA=78 TURNO=46 TÉC=88 COM=297
            col_widths = [62, 88, 82, 60, 78, 46, 88, 297]

            headers = [Paragraph(h, estilo_hdr) for h in
                       ["UID", "Fabricante", "Modelo", "Fecha",
                        "Tipo Tarea", "Turno", "Técnico", "Comentarios"]]
            datos = [headers]
            for f in filas:
                uid_v, fab, mod, fecha_v, tipo_v, turno_v, tec_v, com_v = f
                com_txt = " ".join((str(com_v) if com_v else "—").split())
                datos.append([
                    Paragraph(str(uid_v   or "—"), estilo_cell),
                    Paragraph(str(fab     or "—"), estilo_cell),
                    Paragraph(str(mod     or "—"), estilo_cell),
                    Paragraph(str(fecha_v or "—"), estilo_cell),
                    Paragraph(str(tipo_v  or "—"), estilo_cell),
                    Paragraph(str(turno_v or "—"), estilo_cell),
                    Paragraph(str(tec_v   or "—"), estilo_cell),
                    Paragraph(com_txt,              estilo_com),
                ])

            tabla = Table(datos, colWidths=col_widths, repeatRows=1, hAlign='LEFT')
            tabla.setStyle(TableStyle([
                ('BACKGROUND',    (0,0), (-1,0),  rl_colors.HexColor("#1a5276")),
                ('TEXTCOLOR',     (0,0), (-1,0),  rl_colors.white),
                ('ALIGN',         (0,0), (-1,0),  'CENTER'),
                ('VALIGN',        (0,0), (-1,0),  'MIDDLE'),
                ('ROWBACKGROUNDS',(0,1), (-1,-1), [rl_colors.HexColor("#f5f5f5"), rl_colors.white]),
                ('GRID',          (0,0), (-1,-1), 0.3, rl_colors.HexColor("#aaaaaa")),
                ('VALIGN',        (0,1), (-1,-1), 'TOP'),
                ('TOPPADDING',    (0,0), (-1,-1), 3),
                ('BOTTOMPADDING', (0,0), (-1,-1), 3),
                ('LEFTPADDING',   (0,0), (-1,-1), 3),
                ('RIGHTPADDING',  (0,0), (-1,-1), 3),
            ]))
            elementos.append(tabla)
            doc.build(elementos)

            messagebox.showinfo("✅ Exportado",
                f"PDF con {len(filas):,} registros guardado en:\n{path_final}")
            os.startfile(path_final)

            # AUDITORÍA
            registrar_auditoria(
                self.usuario_actual, self.rol_actual,
                "Documento", "Exportar TODO Historial",
                f"Archivo: {nombre} | {len(filas)} registros | Filtros: {filtros_txt}"
            )

        except ImportError:
            messagebox.showerror("Módulo faltante",
                "Para exportar PDF instalá reportlab:\n\npip install reportlab")
        except Exception as e:
            messagebox.showerror("Error al generar PDF", str(e))

    def setup_plano(self):
        parent = self.tab_plano

        f_top = ctk.CTkFrame(parent, fg_color="#1a0808", corner_radius=0)
        f_top.pack(fill="x")
        ctk.CTkLabel(f_top, text="🗺  Plano del Casino",
                     font=("Arial",13,"bold"), text_color="#c9a84c").pack(side="left", padx=12, pady=8)
        ctk.CTkButton(f_top, text="📂 Cargar PDF/Imagen", height=32,
                      fg_color="#8b1a1a", hover_color="#a52020",
                      command=self._cargar_plano).pack(side="left", padx=6)
        ctk.CTkButton(f_top, text="🔍 +", width=42, height=32,
                      fg_color="#2c2c2c", hover_color="#555",
                      command=lambda: self._zoom_step(1.3)).pack(side="left", padx=2)
        ctk.CTkButton(f_top, text="🔍 –", width=42, height=32,
                      fg_color="#2c2c2c", hover_color="#555",
                      command=lambda: self._zoom_step(1/1.3)).pack(side="left", padx=2)
        ctk.CTkButton(f_top, text="⟳", width=38, height=32,
                      fg_color="#2c2c2c", hover_color="#555",
                      command=self._zoom_reset).pack(side="left", padx=(2,10))
        self.lbl_plano_info = ctk.CTkLabel(f_top, text="Sin plano cargado",
                                            text_color="#888", font=("Arial",10))
        self.lbl_plano_info.pack(side="left", padx=4)
        self.lbl_plano_buscando = ctk.CTkLabel(f_top, text="",
                                                font=("Arial",11,"bold"), text_color="#f1c40f")
        self.lbl_plano_buscando.pack(side="right", padx=12)

        f_busq = ctk.CTkFrame(parent, fg_color="#110505", corner_radius=0)
        f_busq.pack(fill="x")
        ctk.CTkLabel(f_busq, text="🔎 Buscar UID:",
                     font=("Arial",11), text_color="#c9a84c").pack(side="left", padx=12, pady=6)
        self.ent_buscar_plano = ctk.CTkEntry(f_busq, placeholder_text="ej: 22300123",
                                              width=210, height=32)
        self.ent_buscar_plano.pack(side="left", padx=4)
        self.ent_buscar_plano.bind("<KeyRelease>",
                                   lambda e: self.filtrar_uids(e, self.ent_buscar_plano, parent))
        self.ent_buscar_plano.bind("<Return>", lambda e: self._buscar_uid_desde_plano())
        ctk.CTkButton(f_busq, text="Buscar", width=76, height=32,
                      fg_color="#8b1a1a", hover_color="#a52020",
                      command=self._buscar_uid_desde_plano).pack(side="left", padx=4)
        ctk.CTkButton(f_busq, text="✖", width=34, height=32,
                      fg_color="#333", hover_color="#555",
                      command=lambda: [self.ent_buscar_plano.delete(0,"end"),
                                       self._canvas_plano.delete("highlight_uid"),
                                       self.lbl_plano_buscando.configure(text="")]
                      ).pack(side="left", padx=2)
        ctk.CTkLabel(f_busq, text="  🖱 Rueda=zoom  |  Clic+arrastrar=mover",
                     font=("Arial",9), text_color="#555").pack(side="left", padx=10)

        self._canvas_plano = ctk.CTkCanvas(parent, bg="#080202",
                                            cursor="fleur", highlightthickness=0)
        self._canvas_plano.pack(fill="both", expand=True)

        self._plano_img_tk      = None
        self._plano_img_base    = None   # PIL Image — NUNCA se modifica
        self._plano_rotado_90   = False
        self._plano_zoom_factor = 1.0
        self._plano_pan_x       = 0
        self._plano_pan_y       = 0
        self._plano_markers     = {}
        self._plano_pdf_path    = None
        self._pan_start         = None

        ruta = ruta_app()
        
        # Crear carpeta planos/ si no existe
        carpeta_planos = os.path.join(ruta, "planos")
        os.makedirs(carpeta_planos, exist_ok=True)
        
        sufijo_plano = {"MDQ": "", "PNM": "_PNM", "MTH": "_MTH"}.get(_casino_codigo_activo, "")
        
        # Buscar en carpeta planos/ primero, luego en raíz (fallback)
        plano_encontrado = False
        for ext in [".pdf", ".png", ".jpg", ".jpeg"]:
            cand = os.path.join(carpeta_planos, f"plano_casino{sufijo_plano}{ext}")
            if os.path.exists(cand):
                self._mostrar_plano(cand)
                plano_encontrado = True
                break
        
        if not plano_encontrado:
            for ext in [".pdf", ".png", ".jpg", ".jpeg"]:
                cand = os.path.join(ruta, f"plano_casino{sufijo_plano}{ext}")
                if os.path.exists(cand):
                    self._mostrar_plano(cand)
                    break

        self._canvas_plano.bind("<Configure>",    lambda e: self._redibujar_plano())
        self._canvas_plano.bind("<MouseWheel>",   self._zoom_plano)
        self._canvas_plano.bind("<ButtonPress-1>",   self._pan_start_ev)
        self._canvas_plano.bind("<B1-Motion>",       self._pan_move_ev)
        self._canvas_plano.bind("<ButtonRelease-1>", lambda e: None)

    def _buscar_uid_desde_plano(self):
        uid = self.ent_buscar_plano.get().strip()
        if not uid:
            messagebox.showinfo("", "Escribí un UID para buscar."); return
        if uid not in self.lista_uids_maestro:
            posibles = [u for u in self.lista_uids_maestro if uid.upper() in u.upper()]
            if len(posibles) == 1:
                uid = posibles[0]
            elif len(posibles) > 1:
                win = Toplevel(self); win.title("Seleccioná un UID")
                win.geometry("300x220"); win.attributes('-topmost', True)
                ctk.CTkLabel(win, text="Múltiples coincidencias:").pack(pady=8)
                lb = tk.Listbox(win, bg="#1a1a1a", fg="white", selectbackground="#8b1a1a")
                lb.pack(fill="both", expand=True, padx=10, pady=4)
                for p in posibles: lb.insert("end", p)
                def sel():
                    if lb.curselection():
                        v = lb.get(lb.curselection()[0]); win.destroy()
                        self._ir_a_plano_uid(v)
                    else: win.destroy()
                ctk.CTkButton(win, text="Seleccionar", command=sel).pack(pady=8)
                return
            else:
                messagebox.showwarning("", f"'{uid}' no está en el maestro."); return
        self._ir_a_plano_uid(uid)

    def _cargar_plano(self):
        path = filedialog.askopenfilename(
            title="Seleccioná el plano",
            filetypes=[("PDF e Imágenes","*.pdf *.png *.jpg *.jpeg"),("Todos","*.*")])
        if not path: return
        ext  = os.path.splitext(path)[1].lower()
        sufijo = {"MDQ": "", "PNM": "_PNM", "MTH": "_MTH"}.get(_casino_codigo_activo, "")
        
        # Guardar en carpeta planos/
        ruta = ruta_app()
        carpeta_planos = os.path.join(ruta, "planos")
        os.makedirs(carpeta_planos, exist_ok=True)
        
        dest = os.path.join(carpeta_planos, f"plano_casino{sufijo}{ext}")
        shutil.copy(path, dest)
        self._mostrar_plano(dest)

    def _mostrar_plano(self, path):
        """Carga la imagen BASE una sola vez. No se vuelve a tocar nunca."""
        try:
            from PIL import Image
            ext = os.path.splitext(path)[1].lower()
            self._plano_rotado_90 = False
            if ext == ".pdf":
                try:
                    import fitz
                    doc = fitz.open(path); pag = doc[0]
                    pix = pag.get_pixmap(dpi=250)
                    img = Image.frombytes("RGB",[pix.width,pix.height],pix.samples)
                    doc.close()
                    if img.height > img.width:
                        img = img.rotate(90, expand=True)   # CCW 90°
                        self._plano_rotado_90 = True
                    self._plano_pdf_path = path
                except ImportError:
                    messagebox.showwarning("","Instalá PyMuPDF:\npip install pymupdf"); return
            else:
                img = Image.open(path)
                self._plano_pdf_path = None
            self._plano_img_base    = img
            self._plano_zoom_factor = 1.0
            self._plano_pan_x       = 0
            self._plano_pan_y       = 0
            self._plano_markers     = {}
            self.lbl_plano_info.configure(text=f"📄 {os.path.basename(path)}")
            self._redibujar_plano()
        except ImportError:
            messagebox.showwarning("","Instalá Pillow:\npip install Pillow")
        except Exception as e:
            messagebox.showerror("Error al abrir plano", str(e))

    def _redibujar_plano(self):
        """Siempre desde _plano_img_base. Offset exacto. Pan incluido."""
        if self._plano_img_base is None: return
        try:
            from PIL import Image, ImageTk
            cw = self._canvas_plano.winfo_width()  or 900
            ch = self._canvas_plano.winfo_height() or 650
            bw, bh = self._plano_img_base.size
            fit = min(cw / bw, ch / bh)
            dw  = max(50, int(bw * fit * self._plano_zoom_factor))
            dh  = max(50, int(bh * fit * self._plano_zoom_factor))
            img = self._plano_img_base.resize((dw, dh), Image.LANCZOS)
            self._plano_img_tk = ImageTk.PhotoImage(img)
            cx_img = cw // 2 + self._plano_pan_x
            cy_img = ch // 2 + self._plano_pan_y
            self._canvas_plano.delete("all")
            self._canvas_plano.create_image(cx_img, cy_img, anchor="center",
                                             image=self._plano_img_tk)
            self._img_ox = cx_img - dw // 2
            self._img_oy = cy_img - dh // 2
            self._img_dw = dw
            self._img_dh = dh
            for uid, (fx, fy) in self._plano_markers.items():
                px = self._img_ox + int(fx * dw)
                py = self._img_oy + int(fy * dh)
                self._dibujar_marker(uid, px, py)
        except Exception as e:
            log_error("_redibujar_plano", e)

    def _zoom_step(self, factor):
        self._plano_zoom_factor = max(0.1, min(20.0, self._plano_zoom_factor * factor))
        self._redibujar_plano()

    def _zoom_reset(self):
        self._plano_zoom_factor = 1.0
        self._plano_pan_x = 0
        self._plano_pan_y = 0
        self._redibujar_plano()

    def _zoom_plano(self, event):
        self._zoom_step(1.15 if event.delta > 0 else 1/1.15)

    def _pan_start_ev(self, event):
        self._pan_start = (event.x, event.y)

    def _pan_move_ev(self, event):
        if self._pan_start is None: return
        self._plano_pan_x += event.x - self._pan_start[0]
        self._plano_pan_y += event.y - self._pan_start[1]
        self._pan_start = (event.x, event.y)
        self._redibujar_plano()

    def marcar_maquina_en_plano(self, uid, frac_x, frac_y):
        self._plano_markers[uid] = (frac_x, frac_y)
        self._redibujar_plano()

    def _dibujar_marker(self, uid, px, py):
        r = 8
        self._canvas_plano.create_oval(px-r, py-r, px+r, py+r,
                                        fill="#e74c3c", outline="white", width=2,
                                        tags=f"mk_{uid}")
        self._canvas_plano.create_text(px, py-r-9, text=uid, fill="white",
                                        font=("Arial",8,"bold"), tags=f"mk_{uid}")

    def _ir_a_plano_uid(self, uid_full):
        if not uid_full: return
        uid_str   = str(uid_full).strip()
        uid_short = uid_str[-4:]   # siempre los últimos 4 caracteres

        self.tabview.set("🗺 Plano")
        self.lbl_plano_buscando.configure(text=f"🔍 Buscando: {uid_short}")

        if self._plano_img_base is None:
            messagebox.showinfo("Plano","Primero cargá el plano.\n(Botón: 📂 Cargar PDF/Imagen)")
            return
        if not self._plano_pdf_path or not os.path.exists(self._plano_pdf_path):
            messagebox.showinfo("Plano","La búsqueda requiere un PDF.\nEl plano actual es imagen.")
            return
        try:
            import fitz
            doc  = fitz.open(self._plano_pdf_path)
            page = doc[0]; pr = page.rect
            hits = page.search_for(uid_short)
            if not hits:
                for word in page.get_text("words"):
                    if uid_short in word[4]:
                        hits.append(fitz.Rect(word[0], word[1], word[2], word[3])); break
            doc.close()

            if not hits:
                self.lbl_plano_buscando.configure(text=f"❌ '{uid_short}' no encontrado")
                cw = self._canvas_plano.winfo_width() or 800
                ch = self._canvas_plano.winfo_height() or 600
                self._canvas_plano.delete("highlight_uid")
                self._canvas_plano.create_text(cw//2, ch//2,
                    text=f"⚠  '{uid_short}' no está en el plano",
                    fill="#e74c3c", font=("Arial",14,"bold"), tags="highlight_uid")
                self.after(3000, lambda: self._canvas_plano.delete("highlight_uid"))
                return

            rect   = hits[0]
            pdf_fx = (rect.x0 + rect.x1) / 2.0 / pr.width
            pdf_fy = (rect.y0 + rect.y1) / 2.0 / pr.height

            # Compensar rotación CCW 90°
            if self._plano_rotado_90:
                img_fx = pdf_fy
                img_fy = 1.0 - pdf_fx
            else:
                img_fx = pdf_fx
                img_fy = pdf_fy

            self._canvas_plano.update_idletasks()
            cw = self._canvas_plano.winfo_width()  or 1000
            ch = self._canvas_plano.winfo_height() or 700
            bw, bh = self._plano_img_base.size
            fit  = min(cw / bw, ch / bh)
            dw   = max(50, int(bw * fit * self._plano_zoom_factor))
            dh   = max(50, int(bh * fit * self._plano_zoom_factor))
            ox   = cw // 2 + self._plano_pan_x - dw // 2
            oy   = ch // 2 + self._plano_pan_y - dh // 2

            cx = ox + img_fx * dw
            cy = oy + img_fy * dh
            # =========================================
            # AUTOFOCUS AL UID ENCONTRADO
            # =========================================

            canvas_cx = cw / 2
            canvas_cy = ch / 2

            dx = canvas_cx - cx
            dy = canvas_cy - cy

            self._plano_pan_x += dx
            self._plano_pan_y += dy

            # Redibujar con nuevo foco
            self._redibujar_plano()

            # Recalcular posición ya centrada
            ox = cw // 2 + self._plano_pan_x - dw // 2
            oy = ch // 2 + self._plano_pan_y - dh // 2

            cx = ox + img_fx * dw
            cy = oy + img_fy * dh

            self._canvas_plano.delete("highlight_uid")
            for r,g,col in [(30,3,"#FF0000"),(20,2,"#FF6600"),(10,2,"#FFD700")]:
                self._canvas_plano.create_oval(cx-r,cy-r,cx+r,cy+r,
                    outline=col, width=g, fill="", tags="highlight_uid")
            L = 18
            self._canvas_plano.create_line(cx-L,cy,cx+L,cy,fill="#FF0000",width=2,tags="highlight_uid")
            self._canvas_plano.create_line(cx,cy-L,cx,cy+L,fill="#FF0000",width=2,tags="highlight_uid")
            self._canvas_plano.create_text(cx+1,cy-42,text=f"● {uid_short}",
                fill="#000",font=("Arial",12),tags="highlight_uid")
            self._canvas_plano.create_text(cx,cy-42,text=f"● {uid_short}",
                fill="#FFD700",font=("Arial",12,"bold"),tags="highlight_uid")

            self.lbl_plano_buscando.configure(text=f"📍 Encontrado: {uid_short}  ({uid_str})")
            self._animar_marker(0)

        except ImportError:
            messagebox.showwarning("","Instalá PyMuPDF:\npip install pymupdf")
        except Exception as e:
            messagebox.showerror("Error en plano", str(e))

    def _animar_marker(self, n):
        if n >= 8: return
        self._canvas_plano.itemconfigure("highlight_uid",
            state="normal" if n % 2 == 0 else "hidden")
        self.after(350, lambda: self._animar_marker(n + 1))

    def setup_manuales(self):
        self._carpeta_manuales = os.path.join(ruta_app(), "manuales")
        os.makedirs(self._carpeta_manuales, exist_ok=True)

        f_top = ctk.CTkFrame(self.tab_manuales, fg_color="transparent")
        f_top.pack(fill="x", padx=15, pady=12)
        ctk.CTkLabel(f_top, text="📚 Manuales y Plantillas", font=("Arial", 17, "bold")).pack(side="left")
        ctk.CTkButton(f_top, text="📁 Subir archivo (PDF / Word / Excel)",
                      fg_color="#2980b9", height=38,
                      command=self._subir_manual).pack(side="right", padx=5)
        ctk.CTkButton(f_top, text="🔄 Actualizar", fg_color="#555555", height=38,
                      command=self._actualizar_lista_manuales).pack(side="right", padx=5)

        f_busc = ctk.CTkFrame(self.tab_manuales, fg_color="transparent")
        f_busc.pack(fill="x", padx=15, pady=(0, 8))
        ctk.CTkLabel(f_busc, text="Buscar:", anchor="w", width=55).pack(side="left")
        self.busc_manual = ctk.CTkEntry(f_busc, placeholder_text="Nombre del archivo...", width=350)
        self.busc_manual.pack(side="left", padx=6)
        self.busc_manual.bind("<KeyRelease>", lambda e: self._actualizar_lista_manuales())

        self.scroll_manuales = ctk.CTkScrollableFrame(self.tab_manuales,
                                                       label_text="Documentos disponibles")
        self.scroll_manuales.pack(fill="both", expand=True, padx=15, pady=5)
        self._actualizar_lista_manuales()

    def _subir_manual(self):
        paths = filedialog.askopenfilenames(
            title="Seleccioná uno o más archivos",
            filetypes=[
                ("Documentos", "*.pdf *.docx *.doc *.xlsx *.xls *.pptx *.txt"),
                ("Todos", "*.*")
            ]
        )
        if not paths:
            return
        copiados = 0
        for p in paths:
            dest = os.path.join(self._carpeta_manuales, os.path.basename(p))
            try:
                shutil.copy(p, dest)
                copiados += 1
            except Exception as e:
                messagebox.showerror("Error", f"No se pudo copiar {os.path.basename(p)}:\n{e}")
        if copiados:
            self._actualizar_lista_manuales()
            messagebox.showinfo("✅", f"{copiados} archivo(s) subido(s) correctamente.")

    def _actualizar_lista_manuales(self):
        for w in self.scroll_manuales.winfo_children():
            w.destroy()

        busq = self.busc_manual.get().strip().lower()
        try:
            archivos = sorted(os.listdir(self._carpeta_manuales))
        except Exception:
            archivos = []

        ext_iconos = {
            ".pdf":  "📄", ".docx": "📝", ".doc": "📝",
            ".xlsx": "📊", ".xls": "📊", ".pptx": "📑",
            ".ppt": "📑", ".txt": "📃"
        }

        if not archivos:
            ctk.CTkLabel(self.scroll_manuales,
                         text="No hay archivos cargados todavía.\nUsá '📁 Subir archivo' para agregar.",
                         text_color="#888888", font=("Arial", 13)).pack(pady=30)
            return

        filtrados = [a for a in archivos if busq in a.lower()] if busq else archivos

        if not filtrados:
            ctk.CTkLabel(self.scroll_manuales, text="No se encontraron coincidencias.",
                         text_color="#888888").pack(pady=20)
            return

        for nombre in filtrados:
            ext = os.path.splitext(nombre)[1].lower()
            icono = ext_iconos.get(ext, "📎")
            ruta_arch = os.path.join(self._carpeta_manuales, nombre)

            card = ctk.CTkFrame(self.scroll_manuales, fg_color="#2b2b2b")
            card.pack(fill="x", pady=3, padx=5)

            ctk.CTkLabel(card, text=f"{icono}  {nombre}", font=("Arial", 12),
                         anchor="w").pack(side="left", padx=12, pady=8, fill="x", expand=True)

            try:
                size_kb = os.path.getsize(ruta_arch) // 1024
                ctk.CTkLabel(card, text=f"{size_kb} KB", font=("Arial", 10),
                             text_color="#888888", width=70).pack(side="left", padx=4)
            except Exception:
                pass

            ctk.CTkButton(card, text="📂 Abrir", width=80, height=28, fg_color="#27ae60",
                          command=lambda p=ruta_arch: self._abrir_manual(p)).pack(side="left", padx=4, pady=6)
            ctk.CTkButton(card, text="🗑 Borrar", width=80, height=28, fg_color="#c0392b",
                          command=lambda n=nombre, p=ruta_arch: self._eliminar_manual(n, p)).pack(side="left", padx=4, pady=6)

    def _abrir_manual(self, path):
        try:
            if os.path.exists(path):
                os.startfile(path)
            else:
                messagebox.showwarning("!", "El archivo no se encuentra.")
        except Exception as e:
            messagebox.showerror("Error", f"No se pudo abrir el archivo:\n{e}")

    def _eliminar_manual(self, nombre, path):
        if messagebox.askyesno("Confirmar", f"¿Eliminar '{nombre}'?"):
            try:
                os.remove(path)
                self._actualizar_lista_manuales()
            except Exception as e:
                messagebox.showerror("Error", f"No se pudo eliminar:\n{e}")

    def setup_oraculo(self):
        self._oraculo_uid_actual = None

        # ── Cabecera ─────────────────────────────────────────────────
        f_head = ctk.CTkFrame(self.tab_oraculo, fg_color="#160a0a", corner_radius=0)
        f_head.pack(fill="x")
        ctk.CTkLabel(f_head, text="🔮  Oráculo de Máquinas",
                     font=("Arial", 14, "bold"),
                     text_color="#e67e22").pack(side="left", padx=16, pady=10)

        # ── Tabs principales ──────────────────────────────────────────
        self._oraculo_tabs = ctk.CTkTabview(
            self.tab_oraculo,
            fg_color="#111111",
            segmented_button_fg_color="#1e1e1e",
            segmented_button_selected_color="#8b1a1a",
            segmented_button_unselected_color="#2c2c2c",
        )
        self._oraculo_tabs.pack(fill="both", expand=True, padx=8, pady=6)
        self._oraculo_tabs.add("🔍 Por máquina")
        self._oraculo_tabs.add("📊 Reporte general")

        # ═════════════════════════════════════════════════════════════
        # TAB 1 — Por máquina (funcionalidad existente)
        # ═════════════════════════════════════════════════════════════
        tab1 = self._oraculo_tabs.tab("🔍 Por máquina")

        paned = ctk.CTkFrame(tab1, fg_color="transparent")
        paned.pack(fill="both", expand=True)

        f_izq = ctk.CTkFrame(paned, width=280, fg_color="#111111")
        f_izq.pack(side="left", fill="y", padx=(6,4), pady=8)
        f_izq.pack_propagate(False)

        ctk.CTkLabel(f_izq, text="Seleccioná una máquina:",
                     font=("Arial", 11), text_color="#aaaaaa").pack(pady=(10,2))

        self.ent_oraculo_busq = ctk.CTkEntry(f_izq, placeholder_text="UID...", width=250)
        self.ent_oraculo_busq.pack(pady=6, padx=10)
        self.ent_oraculo_busq.bind("<KeyRelease>", lambda e: self._filtrar_lista_oraculo())

        self.scroll_oraculo_lista = ctk.CTkScrollableFrame(f_izq, fg_color="transparent")
        self.scroll_oraculo_lista.pack(fill="both", expand=True, padx=5, pady=5)

        self.f_oraculo_der = ctk.CTkScrollableFrame(paned, fg_color="transparent")
        self.f_oraculo_der.pack(side="right", fill="both", expand=True, padx=(4,6), pady=8)

        ctk.CTkLabel(self.f_oraculo_der,
                     text="← Seleccioná una máquina de la lista",
                     font=("Arial", 14), text_color="#555555").pack(pady=80)

        self._filtrar_lista_oraculo()

        # ═════════════════════════════════════════════════════════════
        # TAB 2 — Reporte general con filtros
        # ═════════════════════════════════════════════════════════════
        tab2 = self._oraculo_tabs.tab("📊 Reporte general")

        # ── Descripción ───────────────────────────────────────────────
        ctk.CTkLabel(tab2,
                     text="Consultá y exportá fallas activas de todas las máquinas. "
                          "Podés filtrar por marca, modelo y tipo de parte.",
                     font=("Arial", 11), text_color="#aaaaaa").pack(
                         anchor="w", padx=14, pady=(10,4))

        # ── Filtros ───────────────────────────────────────────────────
        f_filtros = ctk.CTkFrame(tab2, fg_color="#1e1e1e", corner_radius=8)
        f_filtros.pack(fill="x", padx=10, pady=4)

        f_f1 = ctk.CTkFrame(f_filtros, fg_color="transparent")
        f_f1.pack(fill="x", padx=10, pady=(10,4))

        ctk.CTkLabel(f_f1, text="Marca:", width=55, anchor="w").pack(side="left")
        self._rep_cmb_marca = ctk.CTkComboBox(
            f_f1, values=["Todas"], width=160,
            command=lambda _: self._actualizar_modelos_reporte())
        self._rep_cmb_marca.set("Todas")
        self._rep_cmb_marca.pack(side="left", padx=8)

        ctk.CTkLabel(f_f1, text="Modelo:", width=55, anchor="w").pack(side="left", padx=(12,0))
        self._rep_cmb_modelo = ctk.CTkComboBox(f_f1, values=["Todos"], width=180)
        self._rep_cmb_modelo.set("Todos")
        self._rep_cmb_modelo.pack(side="left", padx=8)

        ctk.CTkLabel(f_f1, text="Parte:", width=45, anchor="w").pack(side="left", padx=(12,0))
        partes_db = _get_partes_db()
        self._rep_cmb_parte = ctk.CTkComboBox(
            f_f1, values=["Todas"] + [p[0] for p in partes_db], width=170)
        self._rep_cmb_parte.set("Todas")
        self._rep_cmb_parte.pack(side="left", padx=8)

        f_f2 = ctk.CTkFrame(f_filtros, fg_color="transparent")
        f_f2.pack(fill="x", padx=10, pady=(0,10))

        ctk.CTkLabel(f_f2, text="Estado:", width=55, anchor="w").pack(side="left")
        self._rep_cmb_estado = ctk.CTkComboBox(
            f_f2, values=["Solo activas", "Solo resueltas", "Todas"], width=150)
        self._rep_cmb_estado.set("Solo activas")
        self._rep_cmb_estado.pack(side="left", padx=8)

        ctk.CTkButton(f_f2, text="🔍 Consultar", width=110, height=32,
                      fg_color="#34495e", hover_color="#4a6378",
                      command=self._consultar_reporte_oraculo).pack(side="left", padx=12)
        ctk.CTkButton(f_f2, text="🗑 Limpiar", width=90, height=32,
                      fg_color="#555555",
                      command=self._limpiar_filtros_reporte_oraculo).pack(side="left", padx=4)
        ctk.CTkButton(f_f2, text="📄 PDF", width=80, height=32,
                      fg_color="#c0392b",
                      command=lambda: self._exportar_reporte_filtrado("pdf")).pack(
                          side="right", padx=4)
        ctk.CTkButton(f_f2, text="📊 Excel", width=80, height=32,
                      fg_color="#1a6b2f",
                      command=lambda: self._exportar_reporte_filtrado("excel")).pack(
                          side="right", padx=4)

        # Etiqueta de resultado
        self._rep_lbl_resultado = ctk.CTkLabel(
            tab2, text="Aplicá los filtros y presioná 🔍 Consultar",
            text_color="#666666", font=("Arial", 11))
        self._rep_lbl_resultado.pack(anchor="w", padx=14, pady=(6,2))

        # Área de resultados
        self._rep_scroll = ctk.CTkScrollableFrame(tab2, fg_color="transparent")
        self._rep_scroll.pack(fill="both", expand=True, padx=8, pady=4)

        # Inicializar marcas desde el maestro
        self._cargar_marcas_reporte()

    def _cargar_marcas_reporte(self):
        """Carga las marcas disponibles en el ComboBox desde el maestro."""
        marcas = ["Todas"]
        if self.df_maestro is not None and not self.df_maestro.empty:
            fab_col = self.df_maestro.get('FABRICANTE', None)
            if fab_col is not None:
                marcas += sorted(
                    f for f in self.df_maestro['FABRICANTE'].dropna().unique()
                    if str(f).strip() and str(f).lower() != 'nan'
                )
        self._rep_cmb_marca.configure(values=marcas)

    def _actualizar_modelos_reporte(self, *args):
        """Cuando cambia la marca, actualiza el combo de modelos."""
        marca = self._rep_cmb_marca.get()
        modelos = ["Todos"]
        if self.df_maestro is not None and not self.df_maestro.empty:
            df = self.df_maestro
            if marca != "Todas":
                df = df[df['FABRICANTE'].astype(str).str.strip() == marca]
            if 'MODELO' in df.columns:
                modelos += sorted(
                    m for m in df['MODELO'].dropna().unique()
                    if str(m).strip() and str(m).lower() != 'nan'
                )
        self._rep_cmb_modelo.configure(values=modelos)
        self._rep_cmb_modelo.set("Todos")

    def _limpiar_filtros_reporte_oraculo(self):
        self._rep_cmb_marca.set("Todas")
        self._rep_cmb_modelo.set("Todos")
        self._rep_cmb_parte.set("Todas")
        self._rep_cmb_estado.set("Solo activas")
        for w in self._rep_scroll.winfo_children(): w.destroy()
        self._rep_lbl_resultado.configure(
            text="Aplicá los filtros y presioná 🔍 Consultar")

    def _construir_filas_reporte(self):
        """
        Aplica los filtros y devuelve la lista de fallas.
        Retorna lista de (fabricante, modelo, uid, parte, subtipo, descripcion, fecha, resuelto)
        """
        marca   = self._rep_cmb_marca.get()
        modelo  = self._rep_cmb_modelo.get()
        parte   = self._rep_cmb_parte.get()
        estado  = self._rep_cmb_estado.get()

        # Resolver estado → filtro SQL
        if estado == "Solo activas":
            filtro_estado = "WHERE f.resuelto = 0"
        elif estado == "Solo resueltas":
            filtro_estado = "WHERE f.resuelto = 1"
        else:
            filtro_estado = "WHERE 1=1"

        filtro_parte = ""
        params_parte = []
        if parte != "Todas":
            filtro_parte = " AND f.parte = ?"
            params_parte = [parte]

        conn = get_db_connection(); c = conn.cursor()
        c.execute(f"""SELECT f.uid, f.parte, f.subtipo,
                             f.descripcion, f.fecha, f.resuelto
                      FROM oraculo_fallas f
                      {filtro_estado}{filtro_parte}
                      ORDER BY f.uid, f.parte, f.subtipo""",
                  params_parte)
        raw = c.fetchall(); conn.close()

        # Construir mapa UID → (fab, mod) desde el maestro
        mapa = {}
        if self.df_maestro is not None and not self.df_maestro.empty:
            for _, row in self.df_maestro.iterrows():
                uid_m = str(row.get('UID LAYOUT','')).split('.')[0].strip()
                f_val = str(row.get('FABRICANTE','')).strip()
                m_val = str(row.get('MODELO','')).strip()
                if uid_m and f_val and f_val.lower() != 'nan':
                    mapa[uid_m] = (f_val, m_val if m_val and m_val.lower() != 'nan' else '—')

        filas = []
        for uid, parte_f, subtipo, desc, fecha, resuelto in raw:
            fab, mod = mapa.get(uid, ('—', '—'))
            # Aplicar filtros de marca y modelo
            if marca  != "Todas"  and fab != marca:  continue
            if modelo != "Todos"  and mod != modelo: continue
            filas.append((fab, mod, uid, parte_f, subtipo or "", desc, fecha, resuelto))

        return filas

    def _consultar_reporte_oraculo(self):
        """Muestra los resultados del reporte en el scroll."""
        filas = self._construir_filas_reporte()

        for w in self._rep_scroll.winfo_children(): w.destroy()

        if not filas:
            self._rep_lbl_resultado.configure(
                text="Sin resultados con esos filtros.")
            ctk.CTkLabel(self._rep_scroll,
                         text="Sin resultados.", text_color="#666",
                         font=("Arial",12)).pack(pady=30)
            return

        self._rep_lbl_resultado.configure(
            text=f"  {len(filas)} falla(s) encontrada(s)")

        # Cabecera
        hdr = ctk.CTkFrame(self._rep_scroll, fg_color="#1a5276")
        hdr.pack(fill="x", pady=(0,2), padx=2)
        for col, ancho in [("MARCA",100),("MODELO",110),("UID",90),
                           ("PARTE",110),("SUBTIPO",90),("DESCRIPCIÓN",300),
                           ("FECHA",130),("ESTADO",80)]:
            ctk.CTkLabel(hdr, text=col, width=ancho,
                         font=("Arial",10,"bold"), anchor="center").pack(
                             side="left", padx=2, pady=4)

        # Filas con colores alternados y estado visible
        for fab, mod, uid, parte_f, subtipo, desc, fecha, resuelto in filas:
            color_bg = "#1e3d1e" if resuelto else "#2b2b2b"
            row = ctk.CTkFrame(self._rep_scroll, fg_color=color_bg)
            row.pack(fill="x", pady=1, padx=2)

            estado_txt = "✅ Resuelta" if resuelto else "🔴 Activa"
            color_est  = "#27ae60" if resuelto else "#e74c3c"

            for val, ancho in [(fab,100),(mod,110),(uid,90),(parte_f,110),
                               (subtipo,90),(desc,300),(fecha,130)]:
                ctk.CTkLabel(row, text=str(val or "")[:60], width=ancho,
                             anchor="w", font=("Arial",10)).pack(
                                 side="left", padx=2, pady=3)
            ctk.CTkLabel(row, text=estado_txt, width=80, anchor="center",
                         font=("Arial",10,"bold"),
                         text_color=color_est).pack(side="left", padx=2)

        # Guardar para exportar sin re-consultar
        self._rep_ultimas_filas = filas

    def _exportar_reporte_filtrado(self, formato):
        """Exporta el reporte con los filtros actuales a PDF o Excel."""
        # Si ya consultó, usa esos datos. Si no, consulta ahora.
        if not hasattr(self, '_rep_ultimas_filas') or not self._rep_ultimas_filas:
            self._consultar_reporte_oraculo()
        filas = getattr(self, '_rep_ultimas_filas', [])

        if not filas:
            messagebox.showwarning("Sin datos",
                "No hay resultados para exportar.\n"
                "Primero consultá con los filtros deseados.")
            return

        ruta = ruta_app()
        carpeta = os.path.join(ruta, "exportaciones")
        os.makedirs(carpeta, exist_ok=True)
        ts = datetime.now().strftime("%Y%m%d_%H%M%S")

        # Descripción de filtros para el encabezado
        marca  = self._rep_cmb_marca.get()
        modelo = self._rep_cmb_modelo.get()
        parte  = self._rep_cmb_parte.get()
        estado = self._rep_cmb_estado.get()
        filtros_desc = " | ".join(filter(lambda x: x, [
            f"Marca: {marca}"   if marca  != "Todas"       else "",
            f"Modelo: {modelo}" if modelo != "Todos"       else "",
            f"Parte: {parte}"   if parte  != "Todas"       else "",
            f"Estado: {estado}",
        ]))

        if formato == "excel":
            try:
                import openpyxl
                from openpyxl.styles import Font, PatternFill, Alignment
                from collections import Counter

                wb = openpyxl.Workbook()

                # Hoja detalle
                ws = wb.active; ws.title = "Detalle"
                headers = ["Fabricante","Modelo","UID","Parte","Subtipo",
                           "Descripción","Fecha","Estado"]
                ws.append(headers)
                for i, h in enumerate(headers, 1):
                    cell = ws.cell(1, i)
                    cell.font = Font(bold=True, color="FFFFFF")
                    cell.fill = PatternFill("solid", fgColor="1A5276")
                    cell.alignment = Alignment(horizontal="center")

                for fab, mod, uid, parte_f, subtipo, desc, fecha, resuelto in filas:
                    comp = f"{parte_f} {subtipo}".strip() if subtipo else parte_f
                    ws.append([fab, mod, uid, comp, subtipo,
                               desc, fecha,
                               "Resuelta" if resuelto else "Activa"])

                # Hoja resumen por Marca/Modelo/Componente
                ws2 = wb.create_sheet("Resumen")
                ws2.append(["Fabricante","Modelo","Componente","Cantidad"])
                for cell in ws2[1]:
                    cell.font = Font(bold=True, color="FFFFFF")
                    cell.fill = PatternFill("solid", fgColor="1A5276")

                resumen = Counter()
                for fab, mod, uid, parte_f, subtipo, desc, fecha, resuelto in filas:
                    comp = f"{parte_f} {subtipo}".strip() if subtipo else parte_f
                    resumen[(fab, mod, comp)] += 1
                for (fab, mod, comp), cnt in sorted(resumen.items()):
                    ws2.append([fab, mod, comp, cnt])

                for hoja in [ws, ws2]:
                    for col in hoja.columns:
                        w = max(len(str(c.value or "")) for c in col)
                        hoja.column_dimensions[col[0].column_letter].width = min(w+4, 50)

                path_out = os.path.join(carpeta, f"reporte_oraculo_{ts}.xlsx")
                wb.save(path_out)
                messagebox.showinfo("✅ Excel generado", f"Guardado en:\n{path_out}")
                os.startfile(path_out)

            except ImportError:
                messagebox.showerror("Falta openpyxl",
                    "Instalá openpyxl:\npip install openpyxl")
            except Exception as e:
                log_error("_exportar_reporte_filtrado.excel", e)
                messagebox.showerror("Error", str(e))

        elif formato == "pdf":
            try:
                from reportlab.lib.pagesizes import A4, landscape
                from reportlab.platypus import (SimpleDocTemplate, Table,
                                                TableStyle, Paragraph, Spacer)
                from reportlab.lib.styles import getSampleStyleSheet
                from reportlab.lib import colors as rc
                from reportlab.lib.units import cm
                from collections import Counter

                path_out = os.path.join(carpeta, f"reporte_oraculo_{ts}.pdf")
                doc = SimpleDocTemplate(path_out, pagesize=landscape(A4),
                                        topMargin=1.5*cm, bottomMargin=1.5*cm,
                                        leftMargin=1.5*cm, rightMargin=1.5*cm)
                styles = getSampleStyleSheet()
                elementos = []

                elementos.append(Paragraph(
                    "<b>Reporte Oráculo — Fallas de Máquinas</b>", styles['Title']))
                elementos.append(Paragraph(
                    f"Casino Victoria MDQ  |  "
                    f"Generado: {datetime.now().strftime('%d/%m/%Y %H:%M')}  |  "
                    f"Total registros: {len(filas)}", styles['Normal']))
                elementos.append(Paragraph(
                    f"<b>Filtros:</b> {filtros_desc}", styles['Normal']))
                elementos.append(Spacer(1, 10))

                # Resumen
                elementos.append(Paragraph(
                    "<b>Resumen por componente</b>", styles['Heading3']))
                resumen = Counter()
                for fab, mod, uid, parte_f, subtipo, desc, fecha, resuelto in filas:
                    comp = f"{parte_f} {subtipo}".strip() if subtipo else parte_f
                    resumen[(fab, mod, comp)] += 1

                datos_res = [["Fabricante","Modelo","Componente","Cant."]]
                for (fab, mod, comp), cnt in sorted(resumen.items()):
                    datos_res.append([fab, mod, comp, str(cnt)])

                t_res = Table(datos_res,
                              colWidths=[5*cm,5*cm,6*cm,2.5*cm], repeatRows=1)
                t_res.setStyle(TableStyle([
                    ('BACKGROUND',(0,0),(-1,0),  rc.HexColor("#1a5276")),
                    ('TEXTCOLOR', (0,0),(-1,0),  rc.white),
                    ('FONTNAME',  (0,0),(-1,0),  'Helvetica-Bold'),
                    ('FONTSIZE',  (0,0),(-1,0),  9),
                    ('ALIGN',     (3,1),(3,-1),  'CENTER'),
                    ('FONTNAME',  (3,1),(3,-1),  'Helvetica-Bold'),
                    ('TEXTCOLOR', (3,1),(3,-1),  rc.HexColor("#c0392b")),
                    ('ROWBACKGROUNDS',(0,1),(-1,-1),
                        [rc.HexColor("#f4f4f4"), rc.white]),
                    ('FONTNAME',  (0,1),(-1,-1), 'Helvetica'),
                    ('FONTSIZE',  (0,1),(-1,-1), 8.5),
                    ('GRID',      (0,0),(-1,-1), 0.3, rc.HexColor("#aaaaaa")),
                    ('PADDING',   (0,0),(-1,-1), 4),
                ]))
                elementos.append(t_res)
                elementos.append(Spacer(1, 14))

                # Detalle completo
                elementos.append(Paragraph(
                    "<b>Detalle completo</b>", styles['Heading3']))
                datos_det = [["Fabricante","Modelo","UID",
                              "Componente","Descripción","Fecha","Estado"]]
                for fab, mod, uid, parte_f, subtipo, desc, fecha, resuelto in filas:
                    comp = f"{parte_f} {subtipo}".strip() if subtipo else parte_f
                    datos_det.append([
                        fab, mod, uid, comp,
                        str(desc or "")[:75], fecha,
                        "Resuelta" if resuelto else "Activa"
                    ])

                t_det = Table(datos_det,
                              colWidths=[3.5*cm,3.5*cm,2.8*cm,
                                         3.8*cm,7*cm,3*cm,2.5*cm],
                              repeatRows=1)
                t_det.setStyle(TableStyle([
                    ('BACKGROUND',(0,0),(-1,0),  rc.HexColor("#8b1a1a")),
                    ('TEXTCOLOR', (0,0),(-1,0),  rc.white),
                    ('FONTNAME',  (0,0),(-1,0),  'Helvetica-Bold'),
                    ('FONTSIZE',  (0,0),(-1,0),  8),
                    ('ROWBACKGROUNDS',(0,1),(-1,-1),
                        [rc.HexColor("#fff5f5"), rc.HexColor("#fde8e8")]),
                    ('FONTNAME',  (0,1),(-1,-1), 'Helvetica'),
                    ('FONTSIZE',  (0,1),(-1,-1), 7.5),
                    ('GRID',      (0,0),(-1,-1), 0.3, rc.HexColor("#aaaaaa")),
                    ('PADDING',   (0,0),(-1,-1), 3),
                    ('VALIGN',    (0,0),(-1,-1), 'TOP'),
                    # Columna Estado coloreada
                    ('TEXTCOLOR', (6,1),(6,-1),  rc.HexColor("#c0392b")),
                    ('FONTNAME',  (6,1),(6,-1),  'Helvetica-Bold'),
                ]))
                elementos.append(t_det)
                doc.build(elementos)

                messagebox.showinfo("✅ PDF generado", f"Guardado en:\n{path_out}")
                os.startfile(path_out)

            except ImportError:
                messagebox.showerror("Falta reportlab",
                    "Instalá reportlab:\npip install reportlab")
            except Exception as e:
                log_error("_exportar_reporte_filtrado.pdf", e)
                messagebox.showerror("Error", str(e))

    def _filtrar_lista_oraculo(self):
        busq = self.ent_oraculo_busq.get().strip().lower()
        for w in self.scroll_oraculo_lista.winfo_children():
            w.destroy()

        if not self.lista_uids_maestro:
            ctk.CTkLabel(self.scroll_oraculo_lista,
                         text="Sin datos.\nVerificá 'maestro y dapias.xlsx'",
                         text_color="#888888").pack(pady=20)
            return

        uids = [u for u in self.lista_uids_maestro if busq in u.lower()] if busq else self.lista_uids_maestro

        for uid in uids[:200]:
            conn = get_db_connection(); c = conn.cursor()
            c.execute("SELECT id FROM fuera_servicio WHERE uid=? AND estado='Activo'", (uid,))
            es_fs = c.fetchone() is not None
            c.execute("SELECT id FROM maquinas_taller WHERE uid=? AND estado='Activo'", (uid,))
            es_taller = (not es_fs) and (c.fetchone() is not None)
            conn.close()

            if es_fs:
                icono, bg, hover, peso = "🔴 ", "#3b1f1f", "#c0392b", "bold"
            elif es_taller:
                icono, bg, hover, peso = "🔧 ", "#2a1f0a", "#d35400", "bold"
            else:
                icono, bg, hover, peso = "  ", "#1e2a3a", "#2980b9", "normal"

            btn = ctk.CTkButton(
                self.scroll_oraculo_lista,
                text=f"{icono}{uid}",
                fg_color=bg,
                hover_color=hover,
                anchor="w",
                height=30,
                font=("Arial", 11, peso),
                command=lambda u=uid: self._mostrar_detalle_oraculo(u)
            )
            btn.pack(fill="x", pady=1, padx=3)

    def _mostrar_detalle_oraculo(self, uid):
        self._oraculo_uid_actual = uid

        for w in self.f_oraculo_der.winfo_children():
            w.destroy()

        ruta = ruta_app()
        datos_maestro = {}
        try:
            sufijo_m = {"MDQ": "", "PNM": "_PNM", "MTH": "_MTH"}.get(_casino_codigo_activo, "")
            carpeta_maestros = os.path.join(ruta, "maestros")
            os.makedirs(carpeta_maestros, exist_ok=True)
            
            archivo_m = os.path.join(carpeta_maestros, f"maestro y dapias{sufijo_m}.xlsx")
            if not os.path.exists(archivo_m):
                archivo_m = os.path.join(ruta, f"maestro y dapias{sufijo_m}.xlsx")
            
            df = pd.read_excel(archivo_m, header=1)
            df['UID LAYOUT'] = df['UID LAYOUT'].astype(str).str.split('.').str[0].str.strip()
            res = df[df['UID LAYOUT'] == uid]
            if not res.empty:
                datos_maestro = {str(col): str(res.iloc[0][col]) for col in df.columns
                                 if pd.notna(res.iloc[0][col]) and str(res.iloc[0][col]) not in ('nan', '')}
        except Exception:
            pass

        conn = get_db_connection(); c = conn.cursor()
        c.execute("SELECT id, motivo, fecha_entrada, tecnico, area FROM fuera_servicio WHERE uid=? AND estado='Activo'", (uid,))
        fs_row = c.fetchone()
        c.execute("SELECT id, que_tiene, fecha_baja, tecnico_baja FROM maquinas_taller WHERE uid=? AND estado='Activo'", (uid,))
        taller_row = c.fetchone()
        conn.close()

        en_fs     = fs_row is not None
        en_taller = (not en_fs) and (taller_row is not None)

        if en_fs:
            enc_color   = "#3b1f1f"
            estado_texto = "🔴  FUERA DE SERVICIO"
            estado_color = "#e74c3c"
        elif en_taller:
            enc_color   = "#2a1f0a"
            estado_texto = "🔧  EN TALLER"
            estado_color = "#e67e22"
        else:
            enc_color   = "#1a2a3a"
            estado_texto = "🟢  EN SERVICIO"
            estado_color = "#27ae60"

        enc = ctk.CTkFrame(self.f_oraculo_der, fg_color=enc_color, corner_radius=8)
        enc.pack(fill="x", padx=5, pady=(5,8))
        ctk.CTkLabel(enc, text=f"UID: {uid}", font=("Arial", 20, "bold")).pack(side="left", padx=15, pady=10)
        ctk.CTkLabel(enc, text=estado_texto, font=("Arial", 14, "bold"),
                     text_color=estado_color).pack(side="left", padx=20)
        ctk.CTkButton(enc, text="📍 Ver en Plano", fg_color="#7d3c98", height=32,
                      command=lambda: self._ir_a_plano_uid(uid)).pack(side="right", padx=10)
        if self.rol_actual in ("admin","supervisor"):
            origen_ref = (fs_row[0] if en_fs else taller_row[0] if en_taller else 0) or 0
            origen_txt = "FS" if en_fs else "Taller" if en_taller else "Oráculo"
            ctk.CTkButton(enc, text="📦 Pedir repuesto",
                          fg_color="#8e44ad", hover_color="#7d3c98", height=32,
                          command=lambda u=uid, o=origen_txt, r=origen_ref:
                              self._ped_crear_desde_uid(u, o, r)
                          ).pack(side="right", padx=(0,4))

        if en_fs:
            fs_id, motivo, fecha_ent, tec, area = fs_row
            dias = self._calcular_dias(fecha_ent)
            info_fs = ctk.CTkFrame(self.f_oraculo_der, fg_color="#2d1515", corner_radius=6)
            info_fs.pack(fill="x", padx=5, pady=4)
            ctk.CTkLabel(info_fs, text=f"⚠  Motivo: {motivo}  |  Desde: {fecha_ent}  |  Días: {dias}  |  Técnico: {tec}  |  Sector: {area}",
                         font=("Arial", 11), text_color="#e74c3c").pack(padx=12, pady=6)

        if en_taller:
            t_id, t_motivo, t_fecha, t_tec = taller_row
            t_dias = self._calcular_dias(t_fecha)
            info_tal = ctk.CTkFrame(self.f_oraculo_der, fg_color="#2a1f0a", corner_radius=6)
            info_tal.pack(fill="x", padx=5, pady=4)
            ctk.CTkLabel(info_tal,
                         text=f"🔧  Motivo: {t_motivo}  |  Desde: {t_fecha}  |  Días en taller: {t_dias}  |  Técnico: {t_tec}",
                         font=("Arial", 11), text_color="#e67e22").pack(padx=12, pady=6)

        f_maestro = ctk.CTkFrame(self.f_oraculo_der, fg_color="#1a2535", corner_radius=8)
        f_maestro.pack(fill="x", padx=5, pady=6)
        ctk.CTkLabel(f_maestro, text="📋  Datos del Maestro / Dapias",
                     font=("Arial", 13, "bold"), text_color="#3498db").pack(anchor="w", padx=12, pady=(10,4))

        grid = ctk.CTkFrame(f_maestro, fg_color="transparent")
        grid.pack(fill="x", padx=12, pady=(0,10))

        COLS_MOSTRAR = ['FABRICANTE', 'MODELO', 'JUEGO', 'AREA', 'SERIAL', 'NRO SERIE',
                        'PISO', 'SECTOR', 'MESA', 'DENOMINACION', 'JUEGOS PROGRESIVO']

        col_idx = 0
        for clave, valor in datos_maestro.items():
            if clave.upper() in ('UID LAYOUT', 'UNNAMED: 0'): continue
            bg = "#1e2d40" if col_idx % 2 == 0 else "#192334"
            cell = ctk.CTkFrame(grid, fg_color=bg, corner_radius=4)
            cell.grid(row=col_idx // 3, column=col_idx % 3, padx=4, pady=3, sticky="ew")
            grid.grid_columnconfigure(col_idx % 3, weight=1)
            ctk.CTkLabel(cell, text=clave, font=("Arial", 9), text_color="#888888", anchor="w").pack(padx=8, pady=(4,0), anchor="w")
            ctk.CTkLabel(cell, text=str(valor)[:50], font=("Arial", 11, "bold"), anchor="w").pack(padx=8, pady=(0,4), anchor="w")
            col_idx += 1

        if not datos_maestro:
            ctk.CTkLabel(f_maestro, text="Sin datos en el maestro para este UID.",
                         text_color="#888888").pack(padx=12, pady=8)

        f_fallas_header = ctk.CTkFrame(self.f_oraculo_der, fg_color="transparent")
        f_fallas_header.pack(fill="x", padx=5, pady=(10, 2))
        ctk.CTkLabel(f_fallas_header, text="⚙  Historial de Fallas / Notas",
                     font=("Arial", 13, "bold")).pack(side="left")
        # Reporte semanal (todos los roles)
        ctk.CTkButton(f_fallas_header, text="📊 Reporte", height=28,
                      fg_color="#2c3e50", hover_color="#34495e",
                      command=self._exportar_reporte_oraculo).pack(side="right", padx=4)
        # Gestión de partes (admin y supervisor)
        if self.rol_actual in ("admin", "supervisor"):
            ctk.CTkButton(f_fallas_header, text="⚙ Gestionar partes", height=28,
                          fg_color="#555555",
                          command=self._abrir_gestion_partes).pack(side="right", padx=4)

        # Form de nueva falla con subtipos
        f_nueva = ctk.CTkFrame(self.f_oraculo_der, fg_color="#1e1e1e", corner_radius=6)
        f_nueva.pack(fill="x", padx=5, pady=4)

        f_row1 = ctk.CTkFrame(f_nueva, fg_color="transparent")
        f_row1.pack(fill="x", padx=8, pady=6)

        ctk.CTkLabel(f_row1, text="Parte:", width=50, anchor="w").pack(side="left")
        partes_db = _get_partes_db()
        nombres_partes = [p[0] for p in partes_db]
        self._oraculo_partes_db = {p[0]: p[1] for p in partes_db}  # nombre → subtipos csv

        self._oraculo_cmb_parte = ctk.CTkComboBox(
            f_row1, values=nombres_partes, width=190,
            command=self._on_parte_oraculo_cambio)
        self._oraculo_cmb_parte.set(nombres_partes[0] if nombres_partes else "Monitor")
        self._oraculo_cmb_parte.pack(side="left", padx=8)

        # Selector de subtipo (aparece solo si la parte tiene subtipos)
        ctk.CTkLabel(f_row1, text="Subtipo:", width=60, anchor="w").pack(side="left")
        self._oraculo_cmb_subtipo = ctk.CTkComboBox(f_row1, values=["—"], width=150)
        self._oraculo_cmb_subtipo.set("—")
        self._oraculo_cmb_subtipo.pack(side="left", padx=4)
        # Inicializar subtipos para la parte por defecto
        self._on_parte_oraculo_cambio(nombres_partes[0] if nombres_partes else "Monitor")

        f_row2 = ctk.CTkFrame(f_nueva, fg_color="transparent")
        f_row2.pack(fill="x", padx=8, pady=(0,6))
        ctk.CTkLabel(f_row2, text="Descripción:", width=80, anchor="w").pack(side="left")
        self._oraculo_ent_desc = ctk.CTkEntry(
            f_row2, placeholder_text="Describí la falla...", width=320)
        self._oraculo_ent_desc.pack(side="left", padx=8)
        self._oraculo_ent_desc.bind("<KeyRelease>",
            lambda e: autocorregir_textbox(self._oraculo_ent_desc, e))
        ctk.CTkButton(f_row2, text="💾 Guardar", fg_color="#27ae60", height=28,
                      command=lambda: self._agregar_falla_oraculo(uid)).pack(side="left", padx=6)

        self._f_fallas_lista = ctk.CTkFrame(self.f_oraculo_der, fg_color="transparent")
        self._f_fallas_lista.pack(fill="x", padx=5, pady=4)
        self._actualizar_fallas_oraculo(uid)

    def _on_parte_oraculo_cambio(self, parte):
        """Actualiza el selector de subtipo según la parte elegida."""
        partes_db = getattr(self, '_oraculo_partes_db', {})
        subtipos_csv = partes_db.get(parte, "")
        if subtipos_csv:
            subtipos = ["—"] + [s.strip() for s in subtipos_csv.split(",") if s.strip()]
        else:
            subtipos = ["—"]
        self._oraculo_cmb_subtipo.configure(values=subtipos)
        self._oraculo_cmb_subtipo.set(subtipos[1] if len(subtipos) > 1 else "—")
        # Habilitar/deshabilitar según si hay opciones reales
        estado = "normal" if len(subtipos) > 1 else "disabled"
        self._oraculo_cmb_subtipo.configure(state=estado)

    def _agregar_falla_oraculo(self, uid):
        parte = self._oraculo_cmb_parte.get()
        subtipo = self._oraculo_cmb_subtipo.get()
        if subtipo == "—": subtipo = ""
        desc = self._oraculo_ent_desc.get().strip()
        if not desc:
            messagebox.showwarning("!", "Ingresá una descripción de la falla."); return
        conn = get_db_connection(); c = conn.cursor()
        c.execute("INSERT INTO oraculo_fallas (uid, parte, subtipo, descripcion, fecha) VALUES (?,?,?,?,?)",
                  (uid, parte, subtipo, desc, datetime.now().strftime("%d/%m/%Y %H:%M")))
        conn.commit(); conn.close()
        self._oraculo_ent_desc.delete(0, 'end')
        self._actualizar_fallas_oraculo(uid)
        backup_automatico()

    def _resolver_falla_oraculo(self, falla_id, uid):
        conn = get_db_connection(); c = conn.cursor()
        c.execute("UPDATE oraculo_fallas SET resuelto=1 WHERE id=?", (falla_id,))
        conn.commit(); conn.close()
        self._actualizar_fallas_oraculo(uid)
        backup_automatico()

    def _actualizar_fallas_oraculo(self, uid):
        for w in self._f_fallas_lista.winfo_children():
            w.destroy()

        conn = get_db_connection(); c = conn.cursor()
        c.execute("""SELECT id, parte, subtipo, descripcion, fecha, resuelto
                     FROM oraculo_fallas WHERE uid=?
                     ORDER BY resuelto ASC, id DESC""", (uid,))
        fallas = c.fetchall()

        # Conteo por parte+subtipo para la grilla
        c.execute("""SELECT parte, subtipo, COUNT(*) FROM oraculo_fallas
                     WHERE uid=? AND resuelto=0
                     GROUP BY parte, subtipo""", (uid,))
        conteo_partes = {}
        for parte, subtipo, cnt in c.fetchall():
            clave = f"{parte} {subtipo}".strip() if subtipo else parte
            conteo_partes[clave] = conteo_partes.get(clave, 0) + cnt

        # Partes de la DB para la grilla
        partes_db = _get_partes_db()
        conn.close()

        ctk.CTkLabel(self._f_fallas_lista, text="Estado de componentes (fallas activas)",
                     font=("Arial", 12, "bold")).pack(anchor="w", padx=5, pady=(8,4))

        f_grid_partes = ctk.CTkFrame(self._f_fallas_lista, fg_color="#1a1a1a")
        f_grid_partes.pack(fill="x", padx=5, pady=4)

        # Construir grilla expandida (con subtipos)
        items_grilla = []
        for nombre, subtipos_csv in partes_db:
            if subtipos_csv:
                for st in [s.strip() for s in subtipos_csv.split(",") if s.strip()]:
                    clave = f"{nombre} {st}"
                    items_grilla.append((clave, conteo_partes.get(clave, 0)))
            else:
                items_grilla.append((nombre, conteo_partes.get(nombre, 0)))

        COLS = 3
        for i, (clave, count) in enumerate(items_grilla):
            bg_count = "#c0392b" if count > 0 else "#1e3d1e"
            cell = ctk.CTkFrame(f_grid_partes, fg_color="#2b2b2b", corner_radius=4)
            cell.grid(row=i // COLS, column=i % COLS, padx=4, pady=3, sticky="ew")
            f_grid_partes.grid_columnconfigure(i % COLS, weight=1)
            ctk.CTkLabel(cell, text=clave, font=("Arial", 10), anchor="w").pack(
                side="left", padx=8, pady=5)
            badge = ctk.CTkLabel(cell, text=str(count), width=26, height=26,
                                 fg_color=bg_count, corner_radius=13,
                                 font=("Arial", 10, "bold"), text_color="white")
            badge.pack(side="right", padx=6)

        if not fallas:
            ctk.CTkLabel(self._f_fallas_lista,
                         text="✅  Sin fallas registradas para esta máquina.",
                         text_color="#27ae60", font=("Arial", 12)).pack(pady=12)
            return

        ctk.CTkLabel(self._f_fallas_lista, text="Detalle de fallas",
                     font=("Arial", 12, "bold")).pack(anchor="w", padx=5, pady=(12,4))

        for falla_id, parte, subtipo, desc, fecha, resuelto in fallas:
            bg_card = "#1e3d1e" if resuelto else "#2b2b2b"
            card = ctk.CTkFrame(self._f_fallas_lista, fg_color=bg_card, corner_radius=6)
            card.pack(fill="x", pady=2, padx=5)

            f_card_top = ctk.CTkFrame(card, fg_color="transparent")
            f_card_top.pack(fill="x", padx=8, pady=(6,2))

            # Título de la parte con subtipo si corresponde
            parte_txt = f"⚙ {parte}"
            if subtipo: parte_txt += f" — {subtipo}"
            ctk.CTkLabel(f_card_top, text=parte_txt,
                         font=("Arial", 11, "bold"),
                         text_color="#e67e22" if not resuelto else "#27ae60"
                         ).pack(side="left")
            ctk.CTkLabel(f_card_top, text=fecha,
                         font=("Arial", 10), text_color="#888888").pack(side="right")

            ctk.CTkLabel(card, text=desc, font=("Arial", 11), anchor="w",
                         text_color="#cccccc" if not resuelto else "#888888",
                         wraplength=500).pack(anchor="w", padx=8, pady=(0,2))

            if not resuelto:
                f_card_btn = ctk.CTkFrame(card, fg_color="transparent")
                f_card_btn.pack(fill="x", padx=8, pady=(0,6))
                ctk.CTkButton(f_card_btn, text="✅ Marcar como resuelta", height=24,
                              fg_color="#27ae60", width=180,
                              command=lambda fid=falla_id: self._resolver_falla_oraculo(fid, uid)
                              ).pack(side="left")
            else:
                ctk.CTkLabel(card, text="✅ Resuelta", font=("Arial", 10),
                             text_color="#27ae60").pack(anchor="w", padx=8, pady=(0,6))

    def _abrir_gestion_partes(self):
        """Popup para agregar, editar y eliminar partes del Oráculo."""
        win = ctk.CTkToplevel(self)
        win.title("Gestionar partes")
        win.geometry("620x520")
        win.grab_set()
        win.bind('<Escape>', lambda e: win.destroy())

        ctk.CTkLabel(win, text="⚙  Gestión de Partes del Oráculo",
                     font=("Arial", 14, "bold"), text_color="#c9a84c").pack(pady=(14, 6))
        ctk.CTkLabel(win,
                     text="Subtipos: separados por coma. Ej: Principal,Secundario,Tercero\n"
                          "Dejá vacío si la parte no tiene subtipos (CPU, Fuente, etc.)",
                     font=("Arial", 10), text_color="#aaaaaa").pack()

        scroll = ctk.CTkScrollableFrame(win, fg_color="transparent")
        scroll.pack(fill="both", expand=True, padx=12, pady=8)

        def _recargar():
            for w in scroll.winfo_children(): w.destroy()
            conn = get_db_connection(); c = conn.cursor()
            c.execute("SELECT id, nombre, subtipos FROM oraculo_partes ORDER BY id")
            partes = c.fetchall(); conn.close()

            for pid, nombre, subtipos in partes:
                row = ctk.CTkFrame(scroll, fg_color="#2b2b2b", corner_radius=6)
                row.pack(fill="x", pady=3)
                ctk.CTkLabel(row, text=nombre, width=160, anchor="w",
                             font=("Arial", 11, "bold")).pack(side="left", padx=10, pady=6)
                ctk.CTkLabel(row, text=subtipos or "—", anchor="w",
                             font=("Arial", 10), text_color="#aaaaaa").pack(
                                 side="left", padx=4, fill="x", expand=True)
                ctk.CTkButton(row, text="✏", width=34, height=28,
                              fg_color="#2980b9",
                              command=lambda i=pid, n=nombre, s=subtipos:
                                  _editar(i, n, s)).pack(side="right", padx=2)
                ctk.CTkButton(row, text="🗑", width=34, height=28,
                              fg_color="#8b1a1a",
                              command=lambda i=pid, n=nombre: _eliminar(i, n)).pack(
                                  side="right", padx=2)

        def _editar(pid, nombre_actual, subtipos_actual):
            dlg = ctk.CTkToplevel(win); dlg.title("Editar parte")
            dlg.geometry("420x200"); dlg.grab_set()
            dlg.bind('<Escape>', lambda e: dlg.destroy())
            ctk.CTkLabel(dlg, text="Nombre:").pack(pady=(12,2))
            ent_n = ctk.CTkEntry(dlg, width=360); ent_n.pack()
            ent_n.insert(0, nombre_actual)
            ctk.CTkLabel(dlg, text="Subtipos (separados por coma):").pack(pady=(8,2))
            ent_s = ctk.CTkEntry(dlg, width=360); ent_s.pack()
            ent_s.insert(0, subtipos_actual or "")
            def _ok():
                nuevo_n = ent_n.get().strip()
                nuevo_s = ent_s.get().strip()
                if not nuevo_n: return
                conn = get_db_connection(); c = conn.cursor()
                c.execute("UPDATE oraculo_partes SET nombre=?, subtipos=? WHERE id=?",
                          (nuevo_n, nuevo_s, pid))
                conn.commit(); conn.close()
                dlg.destroy(); _recargar()
            ctk.CTkButton(dlg, text="💾 Guardar", fg_color="#27ae60",
                          command=_ok).pack(pady=12)

        def _eliminar(pid, nombre):
            if messagebox.askyesno("Eliminar",
                    f"¿Eliminar la parte '{nombre}'?\n"
                    f"Las fallas ya registradas con esa parte no se borran."):
                conn = get_db_connection(); c = conn.cursor()
                c.execute("DELETE FROM oraculo_partes WHERE id=?", (pid,))
                conn.commit(); conn.close()
                _recargar()

        _recargar()

        # Formulario para agregar nueva parte
        f_add = ctk.CTkFrame(win, fg_color="#1e1e1e")
        f_add.pack(fill="x", padx=12, pady=(0, 12))
        ctk.CTkLabel(f_add, text="Nueva parte:",
                     font=("Arial", 11, "bold")).pack(anchor="w", padx=10, pady=(8,2))
        f_row = ctk.CTkFrame(f_add, fg_color="transparent")
        f_row.pack(fill="x", padx=8, pady=(0,8))
        ent_nombre = ctk.CTkEntry(f_row, placeholder_text="Nombre", width=150)
        ent_nombre.pack(side="left", padx=4)
        ent_subtipos = ctk.CTkEntry(f_row, placeholder_text="Subtipos (opcional)", width=220)
        ent_subtipos.pack(side="left", padx=4)
        def _agregar():
            n = ent_nombre.get().strip(); s = ent_subtipos.get().strip()
            if not n: return
            try:
                conn = get_db_connection(); c = conn.cursor()
                c.execute("INSERT INTO oraculo_partes (nombre, subtipos) VALUES (?,?)", (n, s))
                conn.commit(); conn.close()
                ent_nombre.delete(0,"end"); ent_subtipos.delete(0,"end")
                _recargar()
            except Exception as e:
                messagebox.showerror("Error", f"Ya existe una parte con ese nombre.\n{e}")
        ctk.CTkButton(f_row, text="➕ Agregar", fg_color="#27ae60",
                      command=_agregar).pack(side="left", padx=4)

    def _exportar_reporte_oraculo(self):
        """
        Reporte semanal del jefe: fallas ACTIVAS agrupadas por Fabricante/Modelo/Parte.
        Exporta a PDF y Excel simultáneamente.
        Solo incluye fallas sin resolver (resuelto=0).
        """
        conn = get_db_connection(); c = conn.cursor()
        # Traer solo las fallas activas con UID
        c.execute("""
            SELECT f.uid, f.parte, f.subtipo, f.descripcion, f.fecha
            FROM oraculo_fallas f
            WHERE f.resuelto = 0
            ORDER BY f.uid, f.parte, f.subtipo
        """)
        filas_raw = c.fetchall(); conn.close()

        if not filas_raw:
            messagebox.showinfo("Sin datos",
                "No hay fallas activas registradas en el Oráculo.")
            return

        # ── Construir mapa UID → (fabricante, modelo) desde el maestro ──
        # El maestro es la fuente correcta — tiene la marca y modelo real.
        # Fallback a la DB si el maestro no está disponible.
        mapa_fab_mod = {}
        if self.df_maestro is not None and not self.df_maestro.empty:
            for _, row in self.df_maestro.iterrows():
                uid = str(row.get('UID LAYOUT', '')).split('.')[0].strip()
                fab = str(row.get('FABRICANTE', '')).strip()
                mod = str(row.get('MODELO', '')).strip()
                if uid and fab and fab.lower() != 'nan':
                    mapa_fab_mod[uid] = (
                        fab,
                        mod if mod and mod.lower() != 'nan' else '—'
                    )

        # Si el maestro no tiene el UID, buscar en la DB como fallback
        uids_faltantes = {f[0] for f in filas_raw if f[0] not in mapa_fab_mod}
        if uids_faltantes:
            conn = get_db_connection(); c = conn.cursor()
            for uid in uids_faltantes:
                c.execute("""SELECT fabricante, modelo FROM informes
                             WHERE uid=? AND fabricante IS NOT NULL
                             LIMIT 1""", (uid,))
                row = c.fetchone()
                if not row:
                    c.execute("""SELECT fabricante, modelo FROM fuera_servicio
                                 WHERE uid=? AND fabricante IS NOT NULL
                                 LIMIT 1""", (uid,))
                    row = c.fetchone()
                if row:
                    fab = str(row[0] or '—').strip()
                    mod = str(row[1] or '—').strip()
                    mapa_fab_mod[uid] = (fab, mod)
                else:
                    mapa_fab_mod[uid] = ('—', '—')
            conn.close()

        # Construir filas finales con fab/mod correctos, ordenadas por fab/mod
        filas = []
        for uid, parte, subtipo, desc, fecha in filas_raw:
            fab, mod = mapa_fab_mod.get(uid, ('—', '—'))
            filas.append((fab, mod, uid, parte, subtipo, desc, fecha))
        filas.sort(key=lambda x: (x[0], x[1], x[3], x[4], x[2]))

        ruta = ruta_app()
        carpeta = os.path.join(ruta, "exportaciones")
        os.makedirs(carpeta, exist_ok=True)
        ts = datetime.now().strftime("%Y%m%d_%H%M%S")

        # ── Excel ────────────────────────────────────────────────────
        pdf_ok = False; xlsx_ok = False
        try:
            import openpyxl
            from openpyxl.styles import Font, PatternFill, Alignment

            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "Fallas Activas"

            # Encabezado
            encabezado = ["Fabricante","Modelo","UID","Componente","Subtipo","Descripción","Fecha"]
            ws.append(encabezado)
            for col_num, _ in enumerate(encabezado, 1):
                cell = ws.cell(row=1, column=col_num)
                cell.font = Font(bold=True, color="FFFFFF")
                cell.fill = PatternFill("solid", fgColor="1A5276")
                cell.alignment = Alignment(horizontal="center")

            for fab, mod, uid, parte, subtipo, desc, fecha in filas:
                comp = f"{parte} {subtipo}".strip() if subtipo else parte
                ws.append([fab, mod, uid, comp, subtipo or "", desc, fecha])

            # Hoja resumen por fabricante/modelo/componente
            ws2 = wb.create_sheet("Resumen")
            ws2.append(["Fabricante","Modelo","Componente","Cant. fallas activas"])
            ws2.cell(1,1).font = Font(bold=True); ws2.cell(1,2).font = Font(bold=True)
            ws2.cell(1,3).font = Font(bold=True); ws2.cell(1,4).font = Font(bold=True)

            from collections import Counter
            resumen = Counter()
            for fab, mod, uid, parte, subtipo, desc, fecha in filas:
                comp = f"{parte} {subtipo}".strip() if subtipo else parte
                resumen[(fab, mod, comp)] += 1
            for (fab, mod, comp), cnt in sorted(resumen.items()):
                ws2.append([fab, mod, comp, cnt])

            # Ajustar anchos
            for ws_hoja in [ws, ws2]:
                for col in ws_hoja.columns:
                    max_w = max(len(str(cell.value or "")) for cell in col)
                    ws_hoja.column_dimensions[col[0].column_letter].width = min(max_w + 4, 50)

            xlsx_path = os.path.join(carpeta, f"reporte_fallas_{ts}.xlsx")
            wb.save(xlsx_path)
            xlsx_ok = True
        except ImportError:
            messagebox.showwarning("openpyxl no instalado",
                "Para exportar Excel: pip install openpyxl\n"
                "Se generará solo el PDF.")
        except Exception as e:
            log_error("_exportar_reporte_oraculo.xlsx", e)

        # ── PDF ──────────────────────────────────────────────────────
        try:
            from reportlab.lib.pagesizes import A4, landscape
            from reportlab.platypus import (SimpleDocTemplate, Table, TableStyle,
                                            Paragraph, Spacer)
            from reportlab.lib.styles import getSampleStyleSheet
            from reportlab.lib import colors as rc
            from reportlab.lib.units import cm
            from collections import Counter

            pdf_path = os.path.join(carpeta, f"reporte_fallas_{ts}.pdf")
            doc = SimpleDocTemplate(pdf_path, pagesize=landscape(A4),
                                    topMargin=1.5*cm, bottomMargin=1.5*cm,
                                    leftMargin=1.5*cm, rightMargin=1.5*cm)
            styles = getSampleStyleSheet()
            elementos = []

            elementos.append(Paragraph(
                "<b>Reporte de Fallas Activas — Oráculo</b>", styles['Title']))
            elementos.append(Paragraph(
                f"Casino Victoria MDQ  |  Generado: {datetime.now().strftime('%d/%m/%Y %H:%M')}  "
                f"|  Total fallas activas: {len(filas)}",
                styles['Normal']))
            elementos.append(Spacer(1, 10))

            # Tabla de resumen agrupada por Fabricante/Modelo/Componente
            elementos.append(Paragraph("<b>Resumen por componente</b>", styles['Heading3']))
            resumen = Counter()
            for fab, mod, uid, parte, subtipo, desc, fecha in filas:
                comp = f"{parte} {subtipo}".strip() if subtipo else parte
                resumen[(fab, mod, comp)] += 1

            datos_res = [["Fabricante","Modelo","Componente","Fallas activas"]]
            ultimo_grupo = None
            for (fab, mod, comp), cnt in sorted(resumen.items()):
                grupo = (fab, mod)
                datos_res.append([
                    fab if grupo != ultimo_grupo else "",
                    mod if grupo != ultimo_grupo else "",
                    comp, str(cnt)
                ])
                ultimo_grupo = grupo

            t_res = Table(datos_res, colWidths=[5*cm, 5*cm, 6*cm, 3.5*cm], repeatRows=1)
            t_res.setStyle(TableStyle([
                ('BACKGROUND',(0,0),(-1,0),   rc.HexColor("#1a5276")),
                ('TEXTCOLOR', (0,0),(-1,0),   rc.white),
                ('FONTNAME',  (0,0),(-1,0),   'Helvetica-Bold'),
                ('FONTSIZE',  (0,0),(-1,0),   9),
                ('ALIGN',     (3,1),(3,-1),   'CENTER'),
                ('ROWBACKGROUNDS',(0,1),(-1,-1),[rc.HexColor("#f4f4f4"),rc.white]),
                ('FONTNAME',  (0,1),(-1,-1),  'Helvetica'),
                ('FONTSIZE',  (0,1),(-1,-1),  8.5),
                ('GRID',      (0,0),(-1,-1),  0.3, rc.HexColor("#aaaaaa")),
                ('PADDING',   (0,0),(-1,-1),  4),
                ('FONTNAME',  (3,1),(3,-1),   'Helvetica-Bold'),
                ('TEXTCOLOR', (3,1),(3,-1),   rc.HexColor("#c0392b")),
            ]))
            elementos.append(t_res)
            elementos.append(Spacer(1, 14))

            # Detalle completo
            elementos.append(Paragraph("<b>Detalle completo</b>", styles['Heading3']))
            datos_det = [["Fabricante","Modelo","UID","Componente","Descripción","Fecha"]]
            for fab, mod, uid, parte, subtipo, desc, fecha in filas:
                comp = f"{parte} {subtipo}".strip() if subtipo else parte
                datos_det.append([fab, mod, uid, comp, str(desc)[:80], fecha])

            t_det = Table(datos_det,
                          colWidths=[4.5*cm, 4.5*cm, 3*cm, 4*cm, 7*cm, 3.5*cm],
                          repeatRows=1)
            t_det.setStyle(TableStyle([
                ('BACKGROUND',(0,0),(-1,0),   rc.HexColor("#8b1a1a")),
                ('TEXTCOLOR', (0,0),(-1,0),   rc.white),
                ('FONTNAME',  (0,0),(-1,0),   'Helvetica-Bold'),
                ('FONTSIZE',  (0,0),(-1,0),   8),
                ('ROWBACKGROUNDS',(0,1),(-1,-1),[rc.HexColor("#fff5f5"),rc.HexColor("#fde8e8")]),
                ('FONTNAME',  (0,1),(-1,-1),  'Helvetica'),
                ('FONTSIZE',  (0,1),(-1,-1),  7.5),
                ('GRID',      (0,0),(-1,-1),  0.3, rc.HexColor("#aaaaaa")),
                ('PADDING',   (0,0),(-1,-1),  3),
                ('VALIGN',    (0,0),(-1,-1),  'TOP'),
            ]))
            elementos.append(t_det)
            doc.build(elementos)
            pdf_ok = True
        except ImportError:
            messagebox.showwarning("reportlab no instalado",
                "Para exportar PDF: pip install reportlab")
        except Exception as e:
            log_error("_exportar_reporte_oraculo.pdf", e)
            messagebox.showerror("Error PDF", str(e))

        # Mensaje final y apertura
        if pdf_ok or xlsx_ok:
            msg = f"Reporte generado en:\n{carpeta}\n\n"
            if pdf_ok:   msg += f"📄 PDF: reporte_fallas_{ts}.pdf\n"
            if xlsx_ok:  msg += f"📊 Excel: reporte_fallas_{ts}.xlsx\n"
            messagebox.showinfo("✅ Reporte generado", msg)
            if xlsx_ok: os.startfile(xlsx_path)
            elif pdf_ok: os.startfile(pdf_path)

            registrar_auditoria(
                self.usuario_actual, self.rol_actual,
                "Documento", "Exportar Reporte Fallas Oráculo",
                f"Fallas activas: {len(filas)} | PDF: {pdf_ok} | Excel: {xlsx_ok}"
            )

    def setup_usuarios(self):
        ctk.CTkLabel(self.tab_usuarios, text="Gestión de Usuarios",
                     font=("Arial", 16, "bold")).pack(pady=(15, 5))

        f_form = ctk.CTkFrame(self.tab_usuarios)
        f_form.pack(fill="x", padx=20, pady=10)

        ctk.CTkLabel(f_form, text="Usuario:", width=80, anchor="w").grid(row=0, column=0, padx=8, pady=6)
        self.ent_usr_nombre = ctk.CTkEntry(f_form, width=160, placeholder_text="Nombre de usuario")
        self.ent_usr_nombre.grid(row=0, column=1, padx=8, pady=6)

        ctk.CTkLabel(f_form, text="Contraseña:", width=80, anchor="w").grid(row=0, column=2, padx=8, pady=6)
        self.ent_usr_pass = ctk.CTkEntry(f_form, width=160, placeholder_text="Contraseña", show="*")
        self.ent_usr_pass.grid(row=0, column=3, padx=8, pady=6)

        ctk.CTkLabel(f_form, text="Rol:", width=40, anchor="w").grid(row=0, column=4, padx=8, pady=6)
        self.cmb_usr_rol = ctk.CTkComboBox(f_form, values=["tecnico", "supervisor", "admin"], width=120)
        self.cmb_usr_rol.set("tecnico")
        self.cmb_usr_rol.grid(row=0, column=5, padx=8, pady=6)

        ctk.CTkLabel(f_form, text="Casino:", width=50, anchor="w").grid(row=0, column=6, padx=8, pady=6)
        # Cargar casinos desde BD
        conn_c = get_db_connection(); c_c = conn_c.cursor()
        if _USAR_POSTGRES:
            c_c.execute("SELECT id, nombre FROM casinos WHERE activo=1 ORDER BY id")
        else:
            c_c.execute("SELECT id, nombre FROM casinos WHERE activo=1 ORDER BY id")
        self._casinos_lista = c_c.fetchall(); conn_c.close()
        self._casino_nombres = [c[1] for c in self._casinos_lista]
        self._casino_ids = [c[0] for c in self._casinos_lista]
        self.cmb_usr_casino = ctk.CTkComboBox(f_form, values=self._casino_nombres, width=200)
        self.cmb_usr_casino.set(self._casino_nombres[0] if self._casino_nombres else "MDQ")
        self.cmb_usr_casino.grid(row=0, column=7, padx=8, pady=6)

        ctk.CTkLabel(f_form, text="Email:", width=50, anchor="w").grid(row=1, column=0, padx=8, pady=6)
        self.ent_usr_mail = ctk.CTkEntry(f_form, width=300, placeholder_text="nombre@casino.com.ar")
        self.ent_usr_mail.grid(row=1, column=1, columnspan=3, padx=8, pady=6, sticky="w")

        ctk.CTkButton(f_form, text="➕ Agregar", fg_color="#2980b9",
                      command=self._agregar_usuario).grid(row=1, column=7, padx=12, pady=6)

        # Config mail servicio técnico
        f_mail_st = ctk.CTkFrame(self.tab_usuarios, fg_color="#111122")
        f_mail_st.pack(fill="x", padx=20, pady=(0,8))
        ctk.CTkLabel(f_mail_st, text="📧 Mail Servicio Técnico (destinatario de tareas):",
                     font=("Arial",10,"bold"), text_color="#c9a84c").pack(side="left", padx=12, pady=8)
        conn_cfg = get_db_connection(); c_cfg = conn_cfg.cursor()
        c_cfg.execute("SELECT valor FROM config_app WHERE clave='mail_serviciotecnico'")
        mail_st_actual = (c_cfg.fetchone() or [""])[0]; conn_cfg.close()
        self._ent_mail_st = ctk.CTkEntry(f_mail_st, width=280, placeholder_text="serviciotecnico@casino.com.ar")
        self._ent_mail_st.insert(0, mail_st_actual or "")
        self._ent_mail_st.pack(side="left", padx=4, pady=8)
        ctk.CTkButton(f_mail_st, text="💾 Guardar", width=80, height=28, fg_color="#27ae60",
                      command=self._guardar_mail_st).pack(side="left", padx=4)

        self._scroll_usr = ctk.CTkScrollableFrame(self.tab_usuarios, label_text="Usuarios registrados")
        self._scroll_usr.pack(fill="both", expand=True, padx=20, pady=10)
        self._actualizar_lista_usuarios()

    def _guardar_mail_st(self):
        mail = self._ent_mail_st.get().strip()
        conn = get_db_connection(); c = conn.cursor()
        c.execute("UPDATE config_app SET valor=? WHERE clave='mail_serviciotecnico'", (mail,))
        conn.commit(); conn.close()
        messagebox.showinfo("✅", f"Mail del servicio técnico guardado:\n{mail or '(vacío)'}")

    def _agregar_usuario(self):
        usr = self.ent_usr_nombre.get().strip()
        pwd = self.ent_usr_pass.get().strip()
        rol = self.cmb_usr_rol.get()
        mail = self.ent_usr_mail.get().strip() if hasattr(self, 'ent_usr_mail') else ""
        casino_nombre = self.cmb_usr_casino.get() if hasattr(self, 'cmb_usr_casino') else ""
        casino_id = 1
        if hasattr(self, '_casino_nombres') and casino_nombre in self._casino_nombres:
            casino_id = self._casino_ids[self._casino_nombres.index(casino_nombre)]
        if not usr or not pwd:
            messagebox.showwarning("!", "Completá usuario y contraseña.")
            return
        conn = get_db_connection(); c = conn.cursor()
        try:
            if _USAR_POSTGRES:
                c.execute(
                    "INSERT INTO usuarios (usuario, contrasena, rol, mail, casino_id) VALUES (%s,%s,%s,%s,%s)",
                    (usr, hash_password(pwd), rol, mail, casino_id)
                )
            else:
                c.execute(
                    "INSERT INTO usuarios (usuario, contrasena, rol, mail, casino_id) VALUES (?,?,?,?,?)",
                    (usr, hash_password(pwd), rol, mail, casino_id)
                )
            conn.commit()
            self.ent_usr_nombre.delete(0, 'end')
            self.ent_usr_pass.delete(0, 'end')
            if hasattr(self, 'ent_usr_mail'): self.ent_usr_mail.delete(0, 'end')
            self._actualizar_lista_usuarios()
            messagebox.showinfo("✅", f"Usuario '{usr}' creado como {rol} en {casino_nombre}.")
        except Exception as e:
            messagebox.showerror("Error", f"El usuario '{usr}' ya existe o hubo un error: {e}")
        finally:
            conn.close()

    def _guardar_mail_usuario(self, usr, mail):
        conn = get_db_connection(); c = conn.cursor()
        c.execute("UPDATE usuarios SET mail=? WHERE usuario=?", (mail, usr))
        conn.commit(); conn.close()
        messagebox.showinfo("✅", f"Mail de '{usr}' guardado:\n{mail or '(vacío)'}")

    def _eliminar_usuario(self, usr):
        if usr == "admin":
            messagebox.showwarning("!", "No se puede eliminar el administrador principal.")
            return
        if not messagebox.askyesno("Confirmar", f"¿Eliminar usuario '{usr}'?"):
            return
        conn = get_db_connection(); c = conn.cursor()
        c.execute("DELETE FROM usuarios WHERE usuario=?", (usr,))
        conn.commit(); conn.close()
        self._actualizar_lista_usuarios()

    def _cambiar_rol(self, usr, nuevo_rol):
        conn = get_db_connection(); c = conn.cursor()
        c.execute("UPDATE usuarios SET rol=? WHERE usuario=?", (nuevo_rol, usr))
        conn.commit(); conn.close()
        self._actualizar_lista_usuarios()

    def _actualizar_lista_usuarios(self):
        for w in self._scroll_usr.winfo_children():
            w.destroy()
        conn = get_db_connection(); c = conn.cursor()
        if _USAR_POSTGRES:
            c.execute("""
                SELECT u.usuario, u.rol, u.ver_estadisticas, COALESCE(u.mail,''), 
                       COALESCE(u.ver_historial_uid,0), COALESCE(u.casino_id,1),
                       COALESCE(ca.nombre, 'MDQ')
                FROM usuarios u
                LEFT JOIN casinos ca ON ca.id = u.casino_id
                ORDER BY u.rol, u.usuario
            """)
        else:
            c.execute("""
                SELECT u.usuario, u.rol, u.ver_estadisticas, COALESCE(u.mail,''),
                       COALESCE(u.ver_historial_uid,0), COALESCE(u.casino_id,1),
                       COALESCE(ca.nombre, 'MDQ')
                FROM usuarios u
                LEFT JOIN casinos ca ON ca.id = u.casino_id
                ORDER BY u.rol, u.usuario
            """)
        filas = c.fetchall(); conn.close()

        colores_rol = {"admin": "#8e44ad", "supervisor": "#2980b9", "tecnico": "#27ae60"}

        for usr, rol, ver_est, mail, ver_hist, casino_id, casino_nombre in filas:
            row = ctk.CTkFrame(self._scroll_usr, fg_color="#2b2b2b")
            row.pack(fill="x", pady=2, padx=4)
            ctk.CTkLabel(row, text=usr, width=160, anchor="w",
                         font=("Arial", 13, "bold")).pack(side="left", padx=10)
            ctk.CTkLabel(row, text=rol.upper(), width=90, anchor="center",
                         font=("Arial", 11, "bold"),
                         text_color=colores_rol.get(rol, "white")).pack(side="left", padx=5)

            # Casino badge
            ctk.CTkLabel(row, text=f"🏢 {casino_nombre}", width=220, anchor="w",
                         font=("Arial", 10), text_color="#c9a84c").pack(side="left", padx=5)

            cmb = ctk.CTkComboBox(row, values=["tecnico", "supervisor", "admin"], width=120)
            cmb.set(rol); cmb.pack(side="left", padx=8)
            ctk.CTkButton(row, text="💾 Rol", width=70, height=26, fg_color="#555555",
                          command=lambda u=usr, c=cmb: self._cambiar_rol(u, c.get())).pack(side="left", padx=4)

            # Email editable inline
            ent_mail = ctk.CTkEntry(row, width=180, placeholder_text="email@casino.com.ar",
                                    font=("Arial", 10))
            ent_mail.insert(0, mail or "")
            ent_mail.pack(side="left", padx=4)
            ctk.CTkButton(row, text="📧", width=32, height=26, fg_color="#16a085",
                          command=lambda u=usr, e=ent_mail: self._guardar_mail_usuario(u, e.get().strip())).pack(side="left", padx=2)

            # Toggle ver_estadisticas y ver_historial_uid (solo para técnicos)
            if rol == "tecnico":
                sw_est = ctk.CTkCheckBox(row, text="📈 Stats", font=("Arial", 10), width=80,
                                         checkbox_width=18, checkbox_height=18,
                                         command=lambda u=usr: self._toggle_ver_estadisticas(u))
                sw_est.pack(side="left", padx=4)
                if ver_est: sw_est.select()
                else: sw_est.deselect()

                sw_hist = ctk.CTkCheckBox(row, text="🔬 UID", font=("Arial", 10), width=70,
                                          checkbox_width=18, checkbox_height=18,
                                          command=lambda u=usr: self._toggle_ver_historial_uid(u))
                sw_hist.pack(side="left", padx=4)
                if ver_hist: sw_hist.select()
                else: sw_hist.deselect()
            else:
                ctk.CTkLabel(row, text="📈🔬 siempre", width=100,
                             font=("Arial", 10), text_color="#555555").pack(side="left", padx=4)

            if usr != "admin":
                ctk.CTkButton(row, text="🗑", width=40, height=26, fg_color="#c0392b",
                              command=lambda u=usr: self._eliminar_usuario(u)).pack(side="left", padx=4)

    def _toggle_ver_estadisticas(self, usr):
        conn = get_db_connection(); c = conn.cursor()
        if _USAR_POSTGRES:
            c.execute("SELECT ver_estadisticas FROM usuarios WHERE usuario=%s", (usr,))
        else:
            c.execute("SELECT ver_estadisticas FROM usuarios WHERE usuario=?", (usr,))
        row = c.fetchone()
        if row:
            nuevo = 0 if row[0] else 1
            if _USAR_POSTGRES:
                c.execute("UPDATE usuarios SET ver_estadisticas=%s WHERE usuario=%s", (nuevo, usr))
            else:
                c.execute("UPDATE usuarios SET ver_estadisticas=? WHERE usuario=?", (nuevo, usr))
            conn.commit()
        conn.close()

    def _toggle_ver_historial_uid(self, usr):
        conn = get_db_connection(); c = conn.cursor()
        if _USAR_POSTGRES:
            c.execute("SELECT COALESCE(ver_historial_uid,0) FROM usuarios WHERE usuario=%s", (usr,))
        else:
            c.execute("SELECT COALESCE(ver_historial_uid,0) FROM usuarios WHERE usuario=?", (usr,))
        row = c.fetchone()
        if row:
            nuevo = 0 if row[0] else 1
            if _USAR_POSTGRES:
                c.execute("UPDATE usuarios SET ver_historial_uid=%s WHERE usuario=%s", (nuevo, usr))
            else:
                c.execute("UPDATE usuarios SET ver_historial_uid=? WHERE usuario=?", (nuevo, usr))
            conn.commit()
        conn.close()

    def _guardar_mail_usuario(self, usr, mail):
        conn = get_db_connection(); c = conn.cursor()
        if _USAR_POSTGRES:
            c.execute("UPDATE usuarios SET mail=%s WHERE usuario=%s", (mail, usr))
        else:
            c.execute("UPDATE usuarios SET mail=? WHERE usuario=?", (mail, usr))
        conn.commit(); conn.close()
        messagebox.showinfo("✅", f"Mail de '{usr}' guardado:\n{mail or '(vacío)'}")

    def _eliminar_usuario(self, usr):
        if usr == "admin":
            messagebox.showwarning("!", "No se puede eliminar el administrador principal.")
            return
        if not messagebox.askyesno("Confirmar", f"¿Eliminar usuario '{usr}'?"):
            return
        conn = get_db_connection(); c = conn.cursor()
        if _USAR_POSTGRES:
            c.execute("DELETE FROM usuarios WHERE usuario=%s", (usr,))
        else:
            c.execute("DELETE FROM usuarios WHERE usuario=?", (usr,))
        conn.commit(); conn.close()
        self._actualizar_lista_usuarios()

    def _cambiar_rol(self, usr, nuevo_rol):
        conn = get_db_connection(); c = conn.cursor()
        if _USAR_POSTGRES:
            c.execute("UPDATE usuarios SET rol=%s WHERE usuario=%s", (nuevo_rol, usr))
        else:
            c.execute("UPDATE usuarios SET rol=? WHERE usuario=?", (nuevo_rol, usr))
        conn.commit(); conn.close()
        self._actualizar_lista_usuarios()

    def _guardar_mail_st(self):
        mail = self._ent_mail_st.get().strip()
        conn = get_db_connection(); c = conn.cursor()
        if _USAR_POSTGRES:
            c.execute("UPDATE config_app SET valor=%s WHERE clave='mail_serviciotecnico'", (mail,))
        else:
            c.execute("UPDATE config_app SET valor=? WHERE clave='mail_serviciotecnico'", (mail,))
        conn.commit(); conn.close()
        messagebox.showinfo("✅", f"Mail del servicio técnico guardado:\n{mail or '(vacío)'}")

    # ═══════════════════════════════════════════════════════════════════════
    #   PANEL DE AUDITORÍA  (solo visible para admin y supervisor)
    # ═══════════════════════════════════════════════════════════════════════
    def setup_auditoria(self):
        self._aud_pagina_actual = 1
        self._aud_total_paginas = 1
        self._aud_total_filas   = 0
        self._aud_por_pagina    = 100

        parent = self.tab_auditoria

        f_head = ctk.CTkFrame(parent, fg_color="#160a0a", corner_radius=0)
        f_head.pack(fill="x")
        ctk.CTkLabel(f_head, text="🔍  Auditoría — Registro de Acciones",
                     font=("Arial", 14, "bold"), text_color="#c9a84c").pack(side="left", padx=16, pady=10)
        ctk.CTkButton(f_head, text="📊 Resumen semanal", height=30, width=160,
                      fg_color="#2c3e50",
                      command=self._mostrar_resumen_auditoria).pack(side="right", padx=8, pady=8)

        # ── Resumen semanal (empieza oculto, se muestra al presionar el botón) ──
        self._aud_frame_resumen = ctk.CTkFrame(parent, fg_color="#111111", corner_radius=0)
        self._aud_resumen_visible = False
        # No se hace pack aquí — aparece solo cuando el usuario lo pide

        # ── Filtros ──────────────────────────────────────────────────────
        f1 = ctk.CTkFrame(parent, fg_color="transparent")
        f1.pack(fill="x", padx=10, pady=(10, 2))
        ctk.CTkLabel(f1, text="Técnico:", width=70, anchor="w").pack(side="left", padx=(5,2))
        _tecs_aud = ["Todos"]
        try:
            conn = get_db_connection(); c = conn.cursor()
            c.execute("SELECT nombre FROM tecnicos ORDER BY nombre")
            _tecs_aud += [r[0] for r in c.fetchall()]
            conn.close()
        except: pass
        self.aud_usuario = ctk.CTkComboBox(f1, values=_tecs_aud, width=190)
        self.aud_usuario.set("Todos")
        self.aud_usuario.pack(side="left", padx=5)

        ctk.CTkLabel(f1, text="Categoría:", width=80, anchor="w").pack(side="left", padx=(10,2))
        self.aud_categoria = ctk.CTkComboBox(
            f1, values=["Todas", "Sesión", "Informe", "Fuera de Servicio",
                        "Documento", "Taller", "Pozos"],
            width=170)
        self.aud_categoria.set("Todas"); self.aud_categoria.pack(side="left", padx=5)

        ctk.CTkLabel(f1, text="Acción contiene:", width=120, anchor="w").pack(side="left", padx=(10,2))
        self.aud_accion = ctk.CTkEntry(f1, placeholder_text="Crear, Login, Alta...", width=170)
        self.aud_accion.pack(side="left", padx=5)

        f2 = ctk.CTkFrame(parent, fg_color="transparent")
        f2.pack(fill="x", padx=10, pady=(2, 5))
        ctk.CTkLabel(f2, text="Desde:", width=50, anchor="w").pack(side="left", padx=(5,2))
        self.aud_fecha_desde = ctk.CTkEntry(f2, placeholder_text="dd/mm/aaaa", width=120)
        self.aud_fecha_desde.pack(side="left", padx=2)
        ctk.CTkButton(f2, text="📅", width=35,
                      command=lambda: self.elegir_fecha(self.aud_fecha_desde)).pack(side="left", padx=2)
        ctk.CTkLabel(f2, text="Hasta:", width=50, anchor="w").pack(side="left", padx=(10,2))
        self.aud_fecha_hasta = ctk.CTkEntry(f2, placeholder_text="dd/mm/aaaa", width=120)
        self.aud_fecha_hasta.pack(side="left", padx=2)
        ctk.CTkButton(f2, text="📅", width=35,
                      command=lambda: self.elegir_fecha(self.aud_fecha_hasta)).pack(side="left", padx=2)
        ctk.CTkButton(f2, text="🔍 BUSCAR", width=100,
                      command=lambda: self.actualizar_auditoria(reset_pagina=True)
                      ).pack(side="left", padx=15)
        ctk.CTkButton(f2, text="🗑 LIMPIAR", width=100, fg_color="#555555",
                      command=self.limpiar_filtros_auditoria).pack(side="left", padx=5)
        ctk.CTkButton(f2, text="📄 EXPORTAR PDF", width=150, fg_color="#c0392b",
                      command=self.exportar_auditoria_pdf).pack(side="right", padx=10)

        self.lbl_aud_resultado = ctk.CTkLabel(
            parent, text="Usá los filtros y presioná 🔍 BUSCAR",
            text_color="#aaaaaa", font=("Arial", 12))
        self.lbl_aud_resultado.pack(anchor="w", padx=15)

        self.scroll_aud = ctk.CTkScrollableFrame(parent)
        self.scroll_aud.pack(fill="both", expand=True, padx=10, pady=5)

        self.frame_pag_aud = ctk.CTkFrame(parent, fg_color="transparent", height=40)
        self.frame_pag_aud.pack(fill="x", padx=10, pady=(2, 8))
        self.btn_aud_anterior = ctk.CTkButton(
            self.frame_pag_aud, text="◀ Anterior", width=110, height=30,
            fg_color="#34495e", hover_color="#4a6378",
            command=lambda: self._ir_a_pagina_aud(self._aud_pagina_actual - 1))
        self.btn_aud_anterior.pack(side="left", padx=5)
        self.lbl_pag_aud = ctk.CTkLabel(
            self.frame_pag_aud, text="—",
            font=("Arial", 12, "bold"), text_color="#c9a84c")
        self.lbl_pag_aud.pack(side="left", expand=True)
        self.btn_aud_siguiente = ctk.CTkButton(
            self.frame_pag_aud, text="Siguiente ▶", width=110, height=30,
            fg_color="#34495e", hover_color="#4a6378",
            command=lambda: self._ir_a_pagina_aud(self._aud_pagina_actual + 1))
        self.btn_aud_siguiente.pack(side="right", padx=5)
        self.btn_aud_anterior.configure(state="disabled")
        self.btn_aud_siguiente.configure(state="disabled")

    def _mostrar_resumen_auditoria(self):
        """Muestra u oculta el panel de resumen semanal con gráfico."""
        self._aud_resumen_visible = not self._aud_resumen_visible

        if not self._aud_resumen_visible:
            for w in self._aud_frame_resumen.winfo_children(): w.destroy()
            self._aud_frame_resumen.pack_forget()
            return

        # Mostrar el frame antes de llenarlo
        self._aud_frame_resumen.pack(fill="x", padx=0, pady=0,
                                      before=self.lbl_aud_resultado)
        # El frame ya está en la jerarquía, solo rellenamos su contenido

        # Calcular datos de la semana (últimos 7 días)
        conn = get_db_connection(); c = conn.cursor()
        from datetime import timedelta
        from collections import Counter

        hace_7 = datetime.now() - timedelta(days=7)
        hace_7_str = hace_7.strftime("%Y-%m-%d")

        # ── Informes por técnico esta semana (tabla informes, fecha_iso) ──
        c.execute("""SELECT nombre_apellido, COUNT(*) as cnt
                     FROM informes
                     WHERE fecha_iso >= ?
                     GROUP BY nombre_apellido
                     ORDER BY cnt DESC""", (hace_7_str,))
        ranking_tec = c.fetchall()  # [(nombre, cnt), ...]
        total_informes = sum(r[1] for r in ranking_tec)

        # Informes por día para el gráfico
        c.execute("""SELECT fecha_iso, nombre_apellido, COUNT(*) as cnt
                     FROM informes
                     WHERE fecha_iso >= ?
                     GROUP BY fecha_iso, nombre_apellido
                     ORDER BY fecha_iso""", (hace_7_str,))
        por_dia_raw = c.fetchall()

        # FS abiertas vs cerradas
        c.execute("SELECT COUNT(*) FROM auditoria WHERE accion LIKE '%Registro FS%' AND fecha_hora >= ?",
                  (hace_7.strftime("%d/%m/%Y"),))
        fs_abiertas = c.fetchone()[0]
        c.execute("SELECT COUNT(*) FROM auditoria WHERE accion LIKE '%Alta%' AND categoria='Fuera de Servicio' AND fecha_hora >= ?",
                  (hace_7.strftime("%d/%m/%Y"),))
        fs_cerradas = c.fetchone()[0]
        conn.close()

        # Counter por (dia, tecnico) para el gráfico
        por_dia = Counter()
        for fecha_iso, tec, cnt in por_dia_raw:
            por_dia[(fecha_iso, tec)] += cnt

        # ── Tarjetas de resumen ──────────────────────────────────────────
        f_cards = ctk.CTkFrame(self._aud_frame_resumen, fg_color="transparent")
        f_cards.pack(fill="x", padx=12, pady=(8,4))

        # FS activas REALES desde la tabla (no desde auditoría)
        c2 = conn2 = None
        try:
            conn2 = get_db_connection(); c2 = conn2.cursor()
            c2.execute("SELECT COUNT(*) FROM fuera_servicio WHERE estado='Activo'")
            fs_activas_ahora = c2.fetchone()[0]
            # FS dadas de alta esta semana (cerradas)
            c2.execute("""SELECT COUNT(*) FROM fuera_servicio
                         WHERE estado='Reparada'
                         AND fecha_alta >= ?""",
                      (hace_7.strftime("%d/%m/%Y"),))
            fs_cerradas_real = c2.fetchone()[0]
            conn2.close()
        except Exception:
            fs_activas_ahora = fs_abiertas  # fallback
            fs_cerradas_real = fs_cerradas

        for val, tit, color in [
            (str(total_informes),     "INFORMES ESTA SEMANA", "#3498db"),
            (str(fs_activas_ahora),   "FS ACTIVAS AHORA",     "#e74c3c"),
            (str(fs_cerradas_real),   "FS CERRADAS ESTA SEM.", "#27ae60"),
        ]:
            card = ctk.CTkFrame(f_cards, fg_color="#1e1e1e",
                                corner_radius=8, border_width=1, border_color=color)
            card.pack(side="left", expand=True, fill="both", padx=6)
            ctk.CTkLabel(card, text=val, font=("Arial", 22, "bold"),
                         text_color=color).pack(pady=(10, 2))
            ctk.CTkLabel(card, text=tit, font=("Arial", 10),
                         text_color="#666666").pack(pady=(0, 10))

        # ── Ranking de técnicos ──────────────────────────────────────────
        if ranking_tec:
            ctk.CTkLabel(self._aud_frame_resumen,
                         text="🏆  Informes por técnico esta semana",
                         font=("Arial", 11, "bold"),
                         text_color="#c9a84c").pack(anchor="w", padx=14, pady=(4,2))

            f_rank = ctk.CTkFrame(self._aud_frame_resumen, fg_color="transparent")
            f_rank.pack(fill="x", padx=12, pady=(0,4))

            max_cnt = ranking_tec[0][1] if ranking_tec else 1
            colores_rank = ["#f1c40f","#aaaaaa","#cd7f32"]

            for i, (nombre, cnt) in enumerate(ranking_tec[:8]):
                fila = ctk.CTkFrame(f_rank, fg_color="#1a1a1a", corner_radius=4)
                fila.pack(fill="x", pady=2)
                medalla = colores_rank[i] if i < 3 else "#555555"
                ctk.CTkLabel(fila, text=f"{i+1}", width=28,
                             font=("Arial",10,"bold"),
                             text_color=medalla).pack(side="left", padx=(8,4), pady=4)
                ctk.CTkLabel(fila, text=nombre or "—", width=200, anchor="w",
                             font=("Arial",10)).pack(side="left", padx=4)
                pb = ctk.CTkProgressBar(fila, height=8, progress_color=medalla,
                                        fg_color="#2b2b2b", width=200)
                pb.pack(side="left", padx=6)
                pb.set(cnt / max_cnt)
                ctk.CTkLabel(fila, text=str(cnt), font=("Arial",10,"bold"),
                             text_color=medalla).pack(side="left", padx=6)

        # ── Gráfico: informes por técnico por día ────────────────────────
        if por_dia:
            try:
                import matplotlib
                matplotlib.use("Agg")
                from matplotlib.figure import Figure
                from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
                import matplotlib.pyplot as plt

                plt.rcParams.update({
                    "axes.facecolor": "#1a1a1a", "figure.facecolor": "#111111",
                    "axes.edgecolor": "#444", "axes.labelcolor": "#ccc",
                    "xtick.color": "#aaa", "ytick.color": "#aaa",
                    "axes.titlecolor": "#c9a84c", "font.size": 9,
                })

                # Organizar datos del Counter {(dia, usuario): cnt}
                dias_set = sorted(set(k[0] for k in por_dia.keys()))
                usuarios_set = sorted(set(k[1] for k in por_dia.keys()))
                colores_graf = ["#3498db","#e74c3c","#27ae60","#c9a84c",
                                "#9b59b6","#1abc9c","#e67e22","#e91e63"]

                fig = Figure(figsize=(10, 2.8), dpi=80, facecolor="#111111")
                ax = fig.add_subplot(111)

                n_usr = len(usuarios_set)
                ancho_barra = 0.8 / max(n_usr, 1)
                x = range(len(dias_set))

                for i, usr in enumerate(usuarios_set):
                    valores = [por_dia.get((dia, usr), 0) for dia in dias_set]
                    offset = (i - n_usr / 2 + 0.5) * ancho_barra
                    ax.bar([xi + offset for xi in x], valores,
                           width=ancho_barra * 0.9,
                           color=colores_graf[i % len(colores_graf)],
                           label=usr, alpha=0.85)

                ax.set_xticks(list(x))
                ax.set_xticklabels([
                    datetime.strptime(d, "%Y-%m-%d").strftime("%d/%m")
                    for d in dias_set], fontsize=9)
                ax.set_title("Informes cargados por día — últimos 7 días",
                             fontsize=11, fontweight="bold", pad=8)
                ax.grid(True, alpha=0.15, linestyle="--", axis="y")
                ax.set_ylabel("Acciones", fontsize=8)
                if n_usr <= 6:
                    ax.legend(fontsize=8, loc="upper right",
                              facecolor="#1a1a1a", edgecolor="#444",
                              labelcolor="#cccccc")
                fig.tight_layout()

                canvas = FigureCanvasTkAgg(fig, master=self._aud_frame_resumen)
                canvas.draw()
                canvas.get_tk_widget().pack(fill="x", padx=12, pady=(0, 8))

            except ImportError:
                ctk.CTkLabel(self._aud_frame_resumen,
                             text="Instalá matplotlib para ver el gráfico",
                             text_color="#666", font=("Arial", 10)).pack(pady=6)
            except Exception as e:
                log_error("_mostrar_resumen_auditoria.grafico", e)
        else:
            ctk.CTkLabel(self._aud_frame_resumen,
                         text="Sin actividad en los últimos 7 días.",
                         text_color="#555", font=("Arial", 11)).pack(pady=10)

    def limpiar_filtros_auditoria(self):
        self.aud_usuario.set("Todos")
        self.aud_categoria.set("Todas")
        self.aud_accion.delete(0, 'end')
        self.aud_fecha_desde.delete(0, 'end')
        self.aud_fecha_hasta.delete(0, 'end')
        self.actualizar_auditoria(reset_pagina=True)

    def _construir_query_auditoria(self):
        """Construye WHERE compartido entre COUNT y página."""
        usuario   = self.aud_usuario.get().strip()
        if usuario == "Todos": usuario = ""
        categoria = self.aud_categoria.get()
        accion    = self.aud_accion.get().strip()
        f_desde   = self.aud_fecha_desde.get().strip()
        f_hasta   = self.aud_fecha_hasta.get().strip()

        where = " WHERE 1=1"
        params = []
        if usuario:
            where += " AND usuario LIKE ?"
            params.append(f"%{usuario}%")
        if categoria != "Todas":
            where += " AND categoria = ?"
            params.append(categoria)
        if accion:
            where += " AND accion LIKE ?"
            params.append(f"%{accion}%")
        try:
            if f_desde:
                iso = datetime.strptime(f_desde, "%d/%m/%Y").strftime("%Y-%m-%d")
                where += " AND fecha_iso >= ?"
                params.append(iso)
            if f_hasta:
                iso = datetime.strptime(f_hasta, "%d/%m/%Y").strftime("%Y-%m-%d 23:59:59")
                where += " AND fecha_iso <= ?"
                params.append(iso)
        except Exception as e:
            log_error("_construir_query_auditoria.fechas", e)
        return where, params

    def _ir_a_pagina_aud(self, n):
        if n < 1 or n > self._aud_total_paginas:
            return
        self._aud_pagina_actual = n
        self.actualizar_auditoria(reset_pagina=False)

    def actualizar_auditoria(self, reset_pagina=True):
        if reset_pagina:
            self._aud_pagina_actual = 1

        where, params = self._construir_query_auditoria()
        conn = get_db_connection(); c = conn.cursor()

        # COUNT total
        c.execute("SELECT COUNT(*) FROM auditoria" + where, params)
        self._aud_total_filas = c.fetchone()[0]
        self._aud_total_paginas = max(1, (self._aud_total_filas + self._aud_por_pagina - 1) // self._aud_por_pagina)
        if self._aud_pagina_actual > self._aud_total_paginas:
            self._aud_pagina_actual = 1

        # Página actual (orden: más reciente primero)
        offset = (self._aud_pagina_actual - 1) * self._aud_por_pagina
        c.execute(
            "SELECT fecha_hora, usuario, rol, categoria, accion, detalle "
            "FROM auditoria" + where + " ORDER BY id DESC LIMIT ? OFFSET ?",
            params + [self._aud_por_pagina, offset]
        )
        filas = c.fetchall()
        conn.close()

        # Etiqueta
        if self._aud_total_filas == 0:
            self.lbl_aud_resultado.configure(text="  Sin resultados con esos filtros.")
        else:
            desde = offset + 1
            hasta = offset + len(filas)
            self.lbl_aud_resultado.configure(
                text=f"  Mostrando {desde}–{hasta} de {self._aud_total_filas} registro(s)")

        # Barra paginación
        self.lbl_pag_aud.configure(text=f"Página {self._aud_pagina_actual} de {self._aud_total_paginas}")
        self.btn_aud_anterior.configure(
            state="normal" if self._aud_pagina_actual > 1 else "disabled")
        self.btn_aud_siguiente.configure(
            state="normal" if self._aud_pagina_actual < self._aud_total_paginas else "disabled")

        # Refrescar filas visualmente
        for w in self.scroll_aud.winfo_children(): w.destroy()
        self.update_idletasks()

        # Cabecera — sacar ROL y USUARIO, agregar TÉCNICO más claro
        hdr = ctk.CTkFrame(self.scroll_aud, fg_color="#1a5276")
        hdr.pack(fill="x", pady=(0,2), padx=2)
        columnas = [("FECHA Y HORA",150), ("TÉCNICO",130),
                    ("CATEGORÍA",130), ("ACCIÓN",180), ("DETALLE",440)]
        for col, ancho in columnas:
            ctk.CTkLabel(hdr, text=col, width=ancho, font=("Arial",11,"bold"),
                         anchor="center").pack(side="left", padx=2)

        # Colores por categoría
        color_cat = {
            "Sesión": "#c9a84c",
            "Informe": "#5fa86b",
            "Fuera de Servicio": "#e67e22",
            "Documento": "#3498db",
        }

        for f in filas:
            # Fila con altura dinámica (wraplength en DETALLE permite ver todo)
            row = ctk.CTkFrame(self.scroll_aud, fg_color="#2b2b2b")
            row.pack(fill="x", pady=2, padx=2)
            fecha, usr, rol_u, cat, acc, det = f
            c_cat = color_cat.get(cat, "#aaaaaa")

            ctk.CTkLabel(row, text=fecha or "—", width=150, anchor="w",
                         font=("Arial",10)).pack(side="left", padx=2, pady=4)
            ctk.CTkLabel(row, text=usr or "—", width=130, anchor="w",
                         font=("Arial",10,"bold")).pack(side="left", padx=2)
            ctk.CTkLabel(row, text=cat or "—", width=130, anchor="w",
                         font=("Arial",10,"bold"), text_color=c_cat).pack(side="left", padx=2)
            ctk.CTkLabel(row, text=acc or "—", width=180, anchor="w",
                         font=("Arial",10)).pack(side="left", padx=2)
            # DETALLE con wraplength para que se corte en varias líneas
            ctk.CTkLabel(row, text=det or "", width=440, anchor="w",
                         font=("Arial",10), text_color="#bbbbbb",
                         wraplength=435, justify="left").pack(side="left", padx=2, pady=4)

        self._ultima_consulta_aud = filas

    def exportar_auditoria_pdf(self):
        filas = getattr(self, '_ultima_consulta_aud', [])
        if not filas:
            messagebox.showwarning("Atención",
                "No hay datos para exportar. Hacé una búsqueda primero.")
            return
        try:
            from reportlab.lib.pagesizes import A4, landscape
            from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer
            from reportlab.lib.styles import getSampleStyleSheet
            from reportlab.lib import colors as rl_colors

            ruta = ruta_app()
            carpeta = os.path.join(ruta, "exportaciones")
            os.makedirs(carpeta, exist_ok=True)
            nombre = f"auditoria_{datetime.now().strftime('%Y%m%d_%H%M%S')}.pdf"
            path_final = os.path.join(carpeta, nombre)

            doc = SimpleDocTemplate(path_final, pagesize=landscape(A4),
                                    topMargin=20, bottomMargin=20,
                                    leftMargin=20, rightMargin=20)
            styles = getSampleStyleSheet()
            elementos = []

            elementos.append(Paragraph(
                "<b>Registro de Auditoría — Casino Victoria MDQ</b>",
                styles['Title']))
            elementos.append(Paragraph(
                f"Generado el {datetime.now().strftime('%d/%m/%Y %H:%M')} "
                f"por {self.usuario_actual} ({self.rol_actual}) | "
                f"{len(filas)} registros",
                styles['Normal']))
            elementos.append(Spacer(1, 12))

            headers = ["Fecha y Hora", "Usuario", "Rol", "Categoría", "Acción", "Detalle"]
            datos = [headers]
            for f in filas:
                row = [str(v)[:120] if v else "—" for v in f]
                datos.append(row)

            col_widths = [105, 75, 60, 90, 110, 320]
            tabla = Table(datos, colWidths=col_widths, repeatRows=1)
            tabla.setStyle(TableStyle([
                ('BACKGROUND', (0,0), (-1,0), rl_colors.HexColor("#1a5276")),
                ('TEXTCOLOR',  (0,0), (-1,0), rl_colors.white),
                ('FONTNAME',   (0,0), (-1,0), 'Helvetica-Bold'),
                ('FONTSIZE',   (0,0), (-1,0), 9),
                ('ALIGN',      (0,0), (-1,0), 'CENTER'),
                ('ROWBACKGROUNDS', (0,1), (-1,-1),
                    [rl_colors.HexColor("#f4f4f4"), rl_colors.white]),
                ('FONTNAME',   (0,1), (-1,-1), 'Helvetica'),
                ('FONTSIZE',   (0,1), (-1,-1), 7),
                ('GRID',       (0,0), (-1,-1), 0.3, rl_colors.HexColor("#555555")),
                ('VALIGN',     (0,0), (-1,-1), 'TOP'),
                ('PADDING',    (0,0), (-1,-1), 3),
            ]))
            elementos.append(tabla)
            doc.build(elementos)

            messagebox.showinfo("✅ Exportado", f"PDF guardado en:\n{path_final}")
            os.startfile(path_final)

            # AUDITORÍA de la exportación misma
            registrar_auditoria(
                self.usuario_actual, self.rol_actual,
                "Documento", "Exportar PDF Auditoría",
                f"Archivo: {nombre} | {len(filas)} registros")

        except ImportError:
            messagebox.showerror("Módulo faltante",
                "Para exportar PDF instalá reportlab:\n\npip install reportlab")
        except Exception as e:
            messagebox.showerror("Error", f"No se pudo generar el PDF:\n{e}")

    # ═══════════════════════════════════════════════════════════════════════
    #   PANEL DE ESTADÍSTICAS  (solo admin y supervisor)
    # ═══════════════════════════════════════════════════════════════════════
    #
    # Tarjetas arriba + 4 gráficos en cuadrícula 2×2 + tabla de "más días FS".
    # Período seleccionable con presets o rango personalizado.
    # Exportable a PDF con los mismos gráficos.
    #
    # Nota técnica: matplotlib se importa DENTRO de la función para que la app
    # no se demore al arrancar (matplotlib tarda ~1s en cargar la primera vez).
    # ═══════════════════════════════════════════════════════════════════════

    # ═══════════════════════════════════════════════════════════════════════
    #   HISTORIAL UID  (admin/supervisor/técnicos con permiso)
    # ═══════════════════════════════════════════════════════════════════════

    def setup_historial_uid(self):
        p = self._panels["historial_uid"]
        # Header
        f_head = ctk.CTkFrame(p, fg_color="#1a1a2e", corner_radius=0, height=56)
        f_head.pack(fill="x"); f_head.pack_propagate(False)
        ctk.CTkLabel(f_head, text="🔬 HISTORIAL DE MÁQUINA (UID)",
                     font=("Arial",18,"bold"), text_color="#c9a84c").pack(side="left", padx=20, pady=12)

        # Buscador UID
        f_busq = ctk.CTkFrame(p, fg_color="#111122", height=56)
        f_busq.pack(fill="x"); f_busq.pack_propagate(False)
        ctk.CTkLabel(f_busq, text="UID:", font=("Arial",12,"bold"), text_color="#c9a84c").pack(side="left", padx=(16,6), pady=14)
        self._hist_uid_ent = ctk.CTkEntry(f_busq, placeholder_text="Escribí el UID...", width=220, height=32)
        self._hist_uid_ent.pack(side="left", padx=(0,8), pady=10)
        self._hist_uid_ent.bind("<KeyRelease>", lambda e: self.filtrar_uids(e, self._hist_uid_ent, self._panels["historial_uid"]))
        ctk.CTkButton(f_busq, text="🔍 Buscar", height=32, width=100, fg_color="#2980b9",
                      command=self._hist_uid_buscar).pack(side="left", padx=4)
        ctk.CTkButton(f_busq, text="📄 Exportar PDF", height=32, width=130, fg_color="#8e44ad",
                      command=self._hist_uid_exportar_pdf).pack(side="left", padx=4)
        self._hist_uid_lbl_nombre = ctk.CTkLabel(f_busq, text="", font=("Arial",11), text_color="#27ae60")
        self._hist_uid_lbl_nombre.pack(side="left", padx=12)

        # Scroll de resultados
        self._hist_uid_scroll = ctk.CTkScrollableFrame(p, fg_color="#0d0d1a")
        self._hist_uid_scroll.pack(fill="both", expand=True, padx=8, pady=8)
        self._hist_uid_actual = None

    def _hist_uid_buscar(self):
        uid = self._hist_uid_ent.get().strip()
        if not uid: messagebox.showwarning("!","Ingresá un UID."); return
        for w in self._hist_uid_scroll.winfo_children(): w.destroy()
        self._hist_uid_actual = uid

        conn = get_db_connection(); c = conn.cursor()

        # Buscar con LIKE para tolerar variaciones de formato
        uid_like = f"%{uid}%"

        # Datos del maestro
        fab, mod, area = "—","—","—"
        if hasattr(self, "df_maestro") and self.df_maestro is not None:
            try:
                df = self.df_maestro.copy()
                df.columns = [str(col).strip().upper() for col in df.columns]
                if "UID LAYOUT" in df.columns:
                    df["UID LAYOUT"] = df["UID LAYOUT"].astype(str).str.split(".").str[0].str.strip()
                    fila = df[df["UID LAYOUT"] == uid]
                    if not fila.empty:
                        fab  = str(fila.iloc[0].get("FABRICANTE","—") if "FABRICANTE" in df.columns else "—")
                        mod  = str(fila.iloc[0].get("MODELO","—")     if "MODELO"     in df.columns else "—")
                        area = str(fila.iloc[0].get("AREA","—")       if "AREA"       in df.columns else "—")
            except Exception: pass

        self._hist_uid_lbl_nombre.configure(
            text=f"{uid}  |  {fab}  {mod}  ({area})" if fab != "—" else uid)

        # ── KPIs ──────────────────────────────────────────────────
        c.execute("SELECT COUNT(*) FROM informes WHERE uid=?", (uid,))
        total_inf = c.fetchone()[0]
        # Si no encuentra exacto, probar LIKE
        if total_inf == 0:
            c.execute("SELECT COUNT(*) FROM informes WHERE uid LIKE ?", (uid_like,))
            total_inf = c.fetchone()[0]
            usar_like = True
        else:
            usar_like = False

        uid_cond = "uid LIKE ?" if usar_like else "uid=?"
        uid_param = uid_like if usar_like else uid

        c.execute(f"SELECT MAX(fecha) FROM informes WHERE {uid_cond}", (uid_param,))
        ult_inf = c.fetchone()[0] or "—"
        c.execute(f"SELECT COUNT(*) FROM fuera_servicio WHERE {uid_cond}", (uid_param,))
        total_fs = c.fetchone()[0]
        if _USAR_POSTGRES:
            c.execute(f"""SELECT COALESCE(SUM(
                           CASE WHEN fecha_alta IS NOT NULL AND fecha_alta != '' AND fecha_entrada != ''
                                THEN (to_date(fecha_alta,'DD/MM/YYYY') - to_date(fecha_entrada,'DD/MM/YYYY'))
                                WHEN fecha_entrada != ''
                                THEN (CURRENT_DATE - to_date(fecha_entrada,'DD/MM/YYYY'))
                                ELSE 0
                           END),0) FROM fuera_servicio WHERE {uid_cond}""", (uid_param,))
        else:
            c.execute(f"""SELECT COALESCE(SUM(
                           CASE WHEN fecha_alta IS NOT NULL
                                THEN julianday(substr(fecha_alta,7,4)||'-'||substr(fecha_alta,4,2)||'-'||substr(fecha_alta,1,2))
                                   - julianday(substr(fecha_entrada,7,4)||'-'||substr(fecha_entrada,4,2)||'-'||substr(fecha_entrada,1,2))
                                ELSE julianday('now')
                                   - julianday(substr(fecha_entrada,7,4)||'-'||substr(fecha_entrada,4,2)||'-'||substr(fecha_entrada,1,2))
                           END),0) FROM fuera_servicio WHERE {uid_cond}""", (uid_param,))
        dias_fs = int(c.fetchone()[0] or 0)

        if total_inf == 0 and total_fs == 0:
            ctk.CTkLabel(self._hist_uid_scroll,
                         text=f"⚠  Sin registros para UID: {uid}",
                         font=("Arial",13), text_color="#e67e22").pack(pady=40)
            conn.close(); return

        # KPI cards
        f_kpis = ctk.CTkFrame(self._hist_uid_scroll, fg_color="#1a1a2e", corner_radius=8)
        f_kpis.pack(fill="x", padx=4, pady=(4,8))
        kpis = [
            ("🔧 Intervenciones", str(total_inf)),
            ("📅 Última intervención", ult_inf),
            ("🚨 Veces en FS", str(total_fs)),
            ("⏱ Días total en FS", f"{dias_fs} días"),
            ("🏭 Fabricante", fab),
            ("📍 Sector", area),
        ]
        f_kpi_grid = ctk.CTkFrame(f_kpis, fg_color="transparent")
        f_kpi_grid.pack(fill="x", padx=12, pady=10)
        for i, (k, v) in enumerate(kpis):
            f_kpi_grid.columnconfigure(i%3, weight=1)
            f_k = ctk.CTkFrame(f_kpi_grid, fg_color="#111122", corner_radius=6)
            f_k.grid(row=i//3, column=i%3, padx=4, pady=4, sticky="nsew", ipadx=8, ipady=4)
            ctk.CTkLabel(f_k, text=k, font=("Arial",9), text_color="#888").pack(anchor="w", padx=8, pady=(4,0))
            ctk.CTkLabel(f_k, text=v, font=("Arial",13,"bold"), text_color="#c9a84c").pack(anchor="w", padx=8, pady=(0,4))

        # ── Tareas más frecuentes ──────────────────────────────────
        c.execute(f"SELECT tipo_tarea, COUNT(*) as cnt FROM informes WHERE {uid_cond} GROUP BY tipo_tarea ORDER BY cnt DESC LIMIT 6", (uid_param,))
        frec = c.fetchall()
        if frec:
            ctk.CTkLabel(self._hist_uid_scroll, text="📊 Tareas más frecuentes",
                         font=("Arial",12,"bold"), text_color="#c9a84c", anchor="w").pack(anchor="w", padx=8, pady=(8,4))
            f_frec = ctk.CTkFrame(self._hist_uid_scroll, fg_color="#1a1a2e", corner_radius=8)
            f_frec.pack(fill="x", padx=4, pady=(0,8))
            for tipo, cnt in frec:
                f_r = ctk.CTkFrame(f_frec, fg_color="transparent"); f_r.pack(fill="x", padx=12, pady=3)
                ctk.CTkLabel(f_r, text=f"• {tipo or '—'}", font=("Arial",11), anchor="w").pack(side="left")
                ctk.CTkLabel(f_r, text=f"{cnt} veces", font=("Arial",11,"bold"), text_color="#3498db").pack(side="right")

        # ── Técnico con más intervenciones ────────────────────────
        c.execute(f"""SELECT COALESCE(NULLIF(tecnicos_csv,''),nombre_apellido), COUNT(*) as cnt
                      FROM informes WHERE {uid_cond} GROUP BY 1 ORDER BY cnt DESC LIMIT 1""", (uid_param,))
        top_tec = c.fetchone()
        if top_tec and top_tec[0]:
            ctk.CTkLabel(self._hist_uid_scroll,
                         text=f"👷 Técnico con más intervenciones: {top_tec[0]}  ({top_tec[1]} veces)",
                         font=("Arial",11), text_color="#27ae60", anchor="w").pack(anchor="w", padx=12, pady=(0,8))

        # ── Historial de FS ───────────────────────────────────────
        c.execute(f"""SELECT fs.id, fs.fecha_entrada, fs.fecha_alta, fs.motivo, fs.tecnico_alta,
                             fs.estado, COALESCE(d.notas,'') as notas
                      FROM fuera_servicio fs
                      LEFT JOIN detalle_fs d ON d.fs_id = fs.id
                      WHERE fs.{uid_cond} ORDER BY fs.id DESC""", (uid_param,))
        fss = c.fetchall()
        if fss:
            ctk.CTkLabel(self._hist_uid_scroll, text="🚨 Historial de Fuera de Servicio",
                         font=("Arial",12,"bold"), text_color="#e74c3c", anchor="w").pack(anchor="w", padx=8, pady=(4,4))
            for fs_id, f_ent, f_alt, motivo, tec_alt, estado, notas in fss:
                f_fs = ctk.CTkFrame(self._hist_uid_scroll, fg_color="#1e0a0a", corner_radius=6)
                f_fs.pack(fill="x", padx=4, pady=2)
                estado_icon = "✅" if estado == "Reparada" else "🔴"
                linea1 = f"{estado_icon}  Entrada: {f_ent or '?'}   →   Alta: {f_alt or 'Sin alta'}   |   Motivo: {motivo or '—'}"
                if tec_alt: linea1 += f"   |   Alta por: {tec_alt}"
                ctk.CTkLabel(f_fs, text=linea1, font=("Arial",10), text_color="#ff6b6b", anchor="w", wraplength=900).pack(anchor="w", padx=10, pady=(6,2))
                if notas and notas.strip():
                    ctk.CTkLabel(f_fs, text=f"📝 {notas.strip()}", font=("Arial",9), text_color="#aaa", anchor="w").pack(anchor="w", padx=10, pady=(0,6))

        # ── Repuestos utilizados ───────────────────────────────────
        c.execute("""SELECT m.fecha, i.descripcion, ABS(m.cantidad_cambio), m.tecnico, m.motivo
                     FROM stock_movimientos m
                     JOIN stock_items i ON i.id = m.item_id
                     WHERE (m.uid_maquina=? OR m.uid_maquina LIKE ?)
                       AND m.tipo IN ('egreso','EGRESO','Egreso','uso','USO')
                     ORDER BY m.id DESC LIMIT 50""", (uid, uid_like))
        reps = c.fetchall()
        if reps:
            ctk.CTkLabel(self._hist_uid_scroll, text="🔩 Repuestos utilizados",
                         font=("Arial",12,"bold"), text_color="#e67e22", anchor="w").pack(anchor="w", padx=8, pady=(8,4))
            f_reps = ctk.CTkFrame(self._hist_uid_scroll, fg_color="#1a1000", corner_radius=8)
            f_reps.pack(fill="x", padx=4, pady=(0,8))
            for fecha_m, item, cant, tec_m, motivo_m in reps:
                f_r = ctk.CTkFrame(f_reps, fg_color="transparent"); f_r.pack(fill="x", padx=12, pady=2)
                ctk.CTkLabel(f_r, text=fecha_m or "—", font=("Arial",9), text_color="#888", width=90, anchor="w").pack(side="left")
                ctk.CTkLabel(f_r, text=f"• {item or '—'}", font=("Arial",10), anchor="w").pack(side="left", padx=8)
                ctk.CTkLabel(f_r, text=f"x{cant}", font=("Arial",10,"bold"), text_color="#e67e22").pack(side="left")
                ctk.CTkLabel(f_r, text=f"por {tec_m or '—'}", font=("Arial",9), text_color="#666").pack(side="right")

        # ── Historial de informes ─────────────────────────────────
        c.execute(f"""SELECT fecha, tipo_tarea, subtipo, turno,
                             COALESCE(NULLIF(tecnicos_csv,''),nombre_apellido), comentarios
                      FROM informes WHERE {uid_cond} ORDER BY id DESC LIMIT 100""", (uid_param,))
        infs = c.fetchall()
        conn.close()

        if infs:
            ctk.CTkLabel(self._hist_uid_scroll, text=f"📋 Historial de Informes ({len(infs)} registros)",
                         font=("Arial",12,"bold"), text_color="#c9a84c", anchor="w").pack(anchor="w", padx=8, pady=(8,4))
            for fecha, tipo, subtipo, turno, tec, coment in infs:
                f_inf = ctk.CTkFrame(self._hist_uid_scroll, fg_color="#1a1a2e", corner_radius=6)
                f_inf.pack(fill="x", padx=4, pady=2)
                f_top = ctk.CTkFrame(f_inf, fg_color="transparent"); f_top.pack(fill="x", padx=10, pady=(6,2))
                ctk.CTkLabel(f_top, text=fecha or "—", font=("Arial",10,"bold"), text_color="#c9a84c", width=90, anchor="w").pack(side="left")
                ctk.CTkLabel(f_top, text=f"{tipo or '—'} / {subtipo or '—'}", font=("Arial",10), text_color="#3498db").pack(side="left", padx=8)
                ctk.CTkLabel(f_top, text=turno or "", font=("Arial",9), text_color="#888").pack(side="left")
                ctk.CTkLabel(f_top, text=f"👷 {tec or '—'}", font=("Arial",9), text_color="#27ae60").pack(side="right")
                if coment and coment.strip():
                    ctk.CTkLabel(f_inf, text=coment.strip()[:300], font=("Arial",10),
                                 text_color="#aaa", anchor="w", wraplength=900).pack(anchor="w", padx=10, pady=(0,6))

    def _hist_uid_exportar_pdf(self):
        """Exporta el historial del UID actual a PDF."""
        uid = self._hist_uid_actual
        if not uid: messagebox.showwarning("!","Buscá un UID primero."); return
        try:
            from reportlab.lib.pagesizes import A4
            from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer
            from reportlab.lib.styles import getSampleStyleSheet
            from reportlab.lib import colors as rl
            from reportlab.lib.units import cm

            conn = get_db_connection(); c = conn.cursor()
            c.execute("SELECT fecha, tipo_tarea, subtipo, turno, COALESCE(NULLIF(tecnicos_csv,''),nombre_apellido), comentarios FROM informes WHERE uid=? ORDER BY id DESC", (uid,))
            infs = c.fetchall()
            c.execute("SELECT fecha_entrada, fecha_alta, motivo, tecnico_baja FROM fuera_servicio WHERE uid=? ORDER BY id DESC", (uid,))
            fss = c.fetchall(); conn.close()

            carpeta = os.path.join(ruta_app(), "exportaciones"); os.makedirs(carpeta, exist_ok=True)
            archivo = os.path.join(carpeta, f"Historial_{uid}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.pdf")
            doc = SimpleDocTemplate(archivo, pagesize=A4, topMargin=2*cm, bottomMargin=2*cm, leftMargin=2*cm, rightMargin=2*cm)
            styles = getSampleStyleSheet(); elems = []

            elems.append(Paragraph(f"<b>Historial de Máquina — UID: {uid}</b>", styles["Title"]))
            elems.append(Paragraph(f"Generado: {datetime.now().strftime('%d/%m/%Y %H:%M')} | Casino Victoria MDQ", styles["Normal"]))
            elems.append(Spacer(1, 0.4*cm))

            if fss:
                elems.append(Paragraph("<b>Fuera de Servicio</b>", styles["Heading2"]))
                datos_fs = [["Entrada","Alta","Motivo","Técnico"]] + [[r[0] or "—", r[1] or "Sin alta", (r[2] or "—")[:60], r[3] or "—"] for r in fss]
                t = Table(datos_fs, colWidths=[3.5*cm,3.5*cm,8*cm,3.5*cm], repeatRows=1)
                t.setStyle(TableStyle([('BACKGROUND',(0,0),(-1,0),rl.HexColor("#c0392b")),('TEXTCOLOR',(0,0),(-1,0),rl.white),('FONTNAME',(0,0),(-1,0),'Helvetica-Bold'),('FONTSIZE',(0,0),(-1,-1),8),('GRID',(0,0),(-1,-1),0.3,rl.grey),('ROWBACKGROUNDS',(0,1),(-1,-1),[rl.HexColor("#fff0f0"),rl.white])]))
                elems.append(t); elems.append(Spacer(1,0.4*cm))

            if infs:
                elems.append(Paragraph("<b>Historial de Informes</b>", styles["Heading2"]))
                datos_inf = [["Fecha","Tipo","Turno","Técnico/s","Comentario"]] + [[r[0] or "—", f"{r[1]}/{r[2]}", r[3] or "—", (r[4] or "—")[:30], (r[5] or "—")[:80]] for r in infs]
                t2 = Table(datos_inf, colWidths=[2.5*cm,4*cm,2*cm,3.5*cm,6.5*cm], repeatRows=1)
                t2.setStyle(TableStyle([('BACKGROUND',(0,0),(-1,0),rl.HexColor("#1a3a5c")),('TEXTCOLOR',(0,0),(-1,0),rl.white),('FONTNAME',(0,0),(-1,0),'Helvetica-Bold'),('FONTSIZE',(0,0),(-1,-1),7.5),('GRID',(0,0),(-1,-1),0.3,rl.grey),('ROWBACKGROUNDS',(0,1),(-1,-1),[rl.HexColor("#f0f4ff"),rl.white])]))
                elems.append(t2)

            doc.build(elems)
            messagebox.showinfo("✅ PDF generado",f"Guardado en:\n{archivo}")
            os.startfile(archivo)
        except Exception as e:
            messagebox.showerror("Error", f"No se pudo generar el PDF:\n{str(e)}")

    def setup_estadisticas(self):
        parent = self.tab_estadisticas

        # Estado interno
        self._est_periodo_actual = "30dias"  # 30dias / 3meses / anio / todo / personalizado
        self._est_desde_iso = None  # se calcula según preset
        self._est_hasta_iso = None
        self._est_canvases = []  # para limpiar gráficos al refrescar

        # ─── Cabecera ───────────────────────────────────────────────
        f_head = ctk.CTkFrame(parent, fg_color="#160a0a", corner_radius=0)
        f_head.pack(fill="x")
        ctk.CTkLabel(f_head, text="📈  Estadísticas",
                     font=("Arial", 14, "bold"),
                     text_color="#c9a84c").pack(side="left", padx=16, pady=10)
        ctk.CTkButton(f_head, text="📄 EXPORTAR PDF", width=140, height=30,
                      fg_color="#c0392b",
                      command=self.exportar_estadisticas_pdf
                      ).pack(side="right", padx=10, pady=8)
        ctk.CTkButton(f_head, text="🔄 Actualizar", width=110, height=30,
                      fg_color="#2c2c2c",
                      command=self.actualizar_estadisticas
                      ).pack(side="right", padx=4, pady=8)

        # ─── Selector de período ────────────────────────────────────
        f_periodo = ctk.CTkFrame(parent, fg_color="#1e1e1e")
        f_periodo.pack(fill="x", padx=10, pady=(8, 4))
        ctk.CTkLabel(f_periodo, text="Período:", font=("Arial", 12, "bold"),
                     text_color="#c9a84c").pack(side="left", padx=(15, 10), pady=10)

        self._est_botones_preset = {}
        for clave, texto in [("30dias",   "Últimos 30 días"),
                             ("3meses",   "Últimos 3 meses"),
                             ("anio",     "Este año"),
                             ("todo",     "Todo")]:
            b = ctk.CTkButton(
                f_periodo, text=texto, width=130, height=28,
                fg_color="#34495e", hover_color="#4a6378",
                command=lambda k=clave: self._set_periodo_preset(k))
            b.pack(side="left", padx=3, pady=6)
            self._est_botones_preset[clave] = b

        # Rango personalizado
        ctk.CTkLabel(f_periodo, text="Personalizado:",
                     font=("Arial", 11), text_color="#aaaaaa"
                     ).pack(side="left", padx=(20, 6))
        self.est_fecha_desde = ctk.CTkEntry(f_periodo, placeholder_text="dd/mm/aaaa", width=100)
        self.est_fecha_desde.pack(side="left", padx=2)
        ctk.CTkButton(f_periodo, text="📅", width=30,
                      command=lambda: self.elegir_fecha(self.est_fecha_desde)
                      ).pack(side="left", padx=1)
        ctk.CTkLabel(f_periodo, text="a", text_color="#aaaaaa"
                     ).pack(side="left", padx=4)
        self.est_fecha_hasta = ctk.CTkEntry(f_periodo, placeholder_text="dd/mm/aaaa", width=100)
        self.est_fecha_hasta.pack(side="left", padx=2)
        ctk.CTkButton(f_periodo, text="📅", width=30,
                      command=lambda: self.elegir_fecha(self.est_fecha_hasta)
                      ).pack(side="left", padx=1)
        ctk.CTkButton(f_periodo, text="Aplicar", width=80, height=28,
                      fg_color="#27ae60",
                      command=self._set_periodo_personalizado
                      ).pack(side="left", padx=6)

        # Label período activo (info visual)
        self.lbl_periodo_info = ctk.CTkLabel(
            parent, text="", font=("Arial", 11, "italic"),
            text_color="#888888")
        self.lbl_periodo_info.pack(anchor="w", padx=20, pady=(0, 6))

        # ─── Área principal (scrolleable para que entre todo) ──────
        self._est_scroll = ctk.CTkScrollableFrame(parent, fg_color="transparent")
        self._est_scroll.pack(fill="both", expand=True, padx=8, pady=4)

        # ─── Marco para tarjetas ────────────────────────────────────
        self._est_frame_tarjetas = ctk.CTkFrame(
            self._est_scroll, fg_color="transparent")
        self._est_frame_tarjetas.pack(fill="x", pady=8)

        # ─── Marco para gráficos 2x2 ────────────────────────────────
        self._est_frame_graficos = ctk.CTkFrame(
            self._est_scroll, fg_color="transparent")
        self._est_frame_graficos.pack(fill="both", expand=True, pady=8)

        # ─── Marco para tabla de "más días FS" ──────────────────────
        self._est_frame_tabla = ctk.CTkFrame(
            self._est_scroll, fg_color="#1e1e1e", corner_radius=8)
        self._est_frame_tabla.pack(fill="x", pady=8)

        # ─── Separador visual ────────────────────────────────────────
        sep = ctk.CTkFrame(self._est_scroll, fg_color="#333333", height=2)
        sep.pack(fill="x", pady=12)

        # ─── SECCIÓN: ESTADÍSTICAS POR MÁQUINA ──────────────────────
        ctk.CTkLabel(self._est_scroll,
                     text="🔬  Estadísticas por Máquina",
                     font=("Arial", 14, "bold"),
                     text_color="#c9a84c").pack(anchor="w", padx=10, pady=(4, 8))

        # Buscador de máquina
        f_busq = ctk.CTkFrame(self._est_scroll, fg_color="#1e1e1e", corner_radius=8)
        f_busq.pack(fill="x", pady=4)
        ctk.CTkLabel(f_busq, text="Buscar UID:",
                     font=("Arial", 12), width=90, anchor="w").pack(side="left", padx=(15,4), pady=10)
        self._est_uid_entry = ctk.CTkEntry(f_busq, placeholder_text="Ej: MQ0001", width=160)
        self._est_uid_entry.pack(side="left", padx=4)
        # Autocompletado igual que en Carga e FS
        self._est_uid_entry.bind("<KeyRelease>",
            lambda e: self.filtrar_uids_estadisticas(e, self._est_uid_entry))
        ctk.CTkButton(f_busq, text="🔍 Buscar", width=100, height=30,
                      fg_color="#34495e", hover_color="#4a6378",
                      command=self._buscar_estadisticas_maquina).pack(side="left", padx=8)
        ctk.CTkButton(f_busq, text="🗑 Limpiar", width=90, height=30,
                      fg_color="#555555",
                      command=lambda: [self._est_uid_entry.delete(0,"end"),
                                       self._limpiar_resultado_maquina()]).pack(side="left", padx=4)

        # Área de resultado para una máquina específica
        self._est_frame_maquina = ctk.CTkFrame(
            self._est_scroll, fg_color="#1a1a1a", corner_radius=8)
        self._est_frame_maquina.pack(fill="x", pady=4)
        ctk.CTkLabel(self._est_frame_maquina,
                     text="Ingresá un UID y presioná 🔍 Buscar",
                     text_color="#555555", font=("Arial", 12)).pack(pady=20)

        # Ranking general
        f_rank_head = ctk.CTkFrame(self._est_scroll, fg_color="transparent")
        f_rank_head.pack(fill="x", pady=(12, 4))
        ctk.CTkLabel(f_rank_head, text="🏆  Ranking de máquinas",
                     font=("Arial", 13, "bold"), text_color="#c9a84c").pack(side="left", padx=10)
        # Toggle días / fallas
        self._est_rank_modo = tk.StringVar(value="dias")
        ctk.CTkSegmentedButton(
            f_rank_head,
            values=["Por días FS", "Por fallas"],
            variable=self._est_rank_modo,
            command=lambda _: self._refrescar_ranking(),
            fg_color="#2c2c2c", selected_color="#8b1a1a",
            width=200
        ).pack(side="left", padx=15)
        ctk.CTkButton(f_rank_head, text="📄 Exportar PDF", width=140, height=28,
                      fg_color="#c0392b",
                      command=self._exportar_ranking_pdf).pack(side="right", padx=10)

        # Área del ranking
        self._est_frame_ranking = ctk.CTkFrame(
            self._est_scroll, fg_color="#1e1e1e", corner_radius=8)
        self._est_frame_ranking.pack(fill="x", pady=4)
        ctk.CTkLabel(self._est_frame_ranking,
                     text="El ranking usa el período seleccionado arriba.",
                     text_color="#555555", font=("Arial", 11)).pack(pady=12)

        # Cargar estadísticas iniciales con preset "30 días"
        self._set_periodo_preset("30dias")

    def _set_periodo_preset(self, clave):
        """Activa un preset de período y refresca."""
        from datetime import timedelta
        hoy = datetime.now()
        self._est_periodo_actual = clave

        if clave == "30dias":
            self._est_desde_iso = (hoy - timedelta(days=30)).strftime("%Y-%m-%d")
            self._est_hasta_iso = hoy.strftime("%Y-%m-%d")
        elif clave == "3meses":
            self._est_desde_iso = (hoy - timedelta(days=90)).strftime("%Y-%m-%d")
            self._est_hasta_iso = hoy.strftime("%Y-%m-%d")
        elif clave == "anio":
            self._est_desde_iso = hoy.strftime("%Y-01-01")
            self._est_hasta_iso = hoy.strftime("%Y-%m-%d")
        elif clave == "todo":
            self._est_desde_iso = "0000-01-01"  # captura todo
            self._est_hasta_iso = "9999-12-31"

        # Estilo visual: botón activo destacado
        for k, b in self._est_botones_preset.items():
            if k == clave:
                b.configure(fg_color="#8b1a1a", hover_color="#a52020")
            else:
                b.configure(fg_color="#34495e", hover_color="#4a6378")

        self.actualizar_estadisticas()

    def _set_periodo_personalizado(self):
        """Aplica el rango ingresado a mano."""
        try:
            d = self.est_fecha_desde.get().strip()
            h = self.est_fecha_hasta.get().strip()
            if not d or not h:
                messagebox.showwarning("!", "Completá las dos fechas.")
                return
            self._est_desde_iso = datetime.strptime(d, "%d/%m/%Y").strftime("%Y-%m-%d")
            self._est_hasta_iso = datetime.strptime(h, "%d/%m/%Y").strftime("%Y-%m-%d")
            if self._est_desde_iso > self._est_hasta_iso:
                messagebox.showwarning("!", "La fecha 'desde' no puede ser mayor a 'hasta'.")
                return
            self._est_periodo_actual = "personalizado"
            # Sacar resaltado de presets
            for b in self._est_botones_preset.values():
                b.configure(fg_color="#34495e", hover_color="#4a6378")
            self.actualizar_estadisticas()
        except ValueError:
            messagebox.showerror("Fecha inválida",
                "Formato: dd/mm/aaaa (ejemplo: 01/05/2026)")

    def _calcular_metricas_estadisticas(self):
        """
        Hace todas las queries y devuelve dict con los datos para los gráficos.
        Esta función NO toca la UI — solo trae los datos.
        """
        d, h = self._est_desde_iso, self._est_hasta_iso
        # Para que sea inclusivo al final del día
        h_full = h + " 23:59:59"
        conn = get_db_connection(); c = conn.cursor()

        # 1) Total informes en el período
        c.execute("SELECT COUNT(*) FROM informes WHERE fecha_iso >= ? AND fecha_iso <= ?",
                  (d, h_full))
        total_informes = c.fetchone()[0]

        # 2) Máquinas actualmente fuera de servicio (NO depende del período)
        c.execute("SELECT COUNT(*) FROM fuera_servicio WHERE estado='Activo'")
        fs_activas = c.fetchone()[0]

        # 3) Técnicos distintos que cargaron informes en el período
        c.execute("""SELECT COUNT(DISTINCT nombre_apellido) FROM informes
                     WHERE fecha_iso >= ? AND fecha_iso <= ?
                       AND nombre_apellido IS NOT NULL AND nombre_apellido != ''""",
                  (d, h_full))
        tecnicos_activos = c.fetchone()[0]

        # 4) Tiempo promedio fuera de servicio (días) — SOLO de las que ya fueron resueltas
        #    en el período (fecha_alta dentro del rango). Calculamos en Python para evitar
        #    queries SQL complejas con parsing de fechas.
        c.execute("""SELECT fecha_entrada, fecha_alta FROM fuera_servicio
                     WHERE estado='Reparada' AND fecha_alta IS NOT NULL""")
        dias_fs = []
        for f_ent, f_alt in c.fetchall():
            try:
                for fmt in ("%d/%m/%Y %H:%M", "%d/%m/%Y"):
                    try:
                        d_ent = datetime.strptime(f_ent.strip(), fmt)
                        break
                    except: pass
                else: continue
                for fmt in ("%d/%m/%Y %H:%M", "%d/%m/%Y"):
                    try:
                        d_alt = datetime.strptime(f_alt.strip(), fmt)
                        break
                    except: pass
                else: continue
                # Filtrar por período (usamos fecha_alta para ubicar el evento)
                if not (d <= d_alt.strftime("%Y-%m-%d") <= h):
                    continue
                delta = (d_alt - d_ent).days
                if 0 <= delta < 365:  # filtrar outliers
                    dias_fs.append(delta)
            except: continue
        prom_dias_fs = (sum(dias_fs) / len(dias_fs)) if dias_fs else 0

        # 5) Top 10 máquinas que más se rompen
        c.execute("""SELECT uid, COUNT(*) as cnt FROM informes
                     WHERE fecha_iso >= ? AND fecha_iso <= ?
                     GROUP BY uid ORDER BY cnt DESC LIMIT 10""",
                  (d, h_full))
        top_maquinas = c.fetchall()

        # 6) Tipo de falla más común (por subtipo)
        c.execute("""SELECT subtipo, COUNT(*) as cnt FROM informes
                     WHERE fecha_iso >= ? AND fecha_iso <= ?
                       AND subtipo IS NOT NULL AND subtipo != ''
                     GROUP BY subtipo ORDER BY cnt DESC LIMIT 8""",
                  (d, h_full))
        tipos_falla = c.fetchall()

        # 7) Informes por técnico (top 10)
        c.execute("""SELECT nombre_apellido, COUNT(*) as cnt FROM informes
                     WHERE fecha_iso >= ? AND fecha_iso <= ?
                       AND nombre_apellido IS NOT NULL AND nombre_apellido != ''
                     GROUP BY nombre_apellido ORDER BY cnt DESC LIMIT 10""",
                  (d, h_full))
        por_tecnico = c.fetchall()

        # 8) Informes por mes (tendencia temporal)
        c.execute("""SELECT SUBSTR(fecha_iso,1,7) as mes, COUNT(*) as cnt FROM informes
                     WHERE fecha_iso >= ? AND fecha_iso <= ?
                     GROUP BY mes ORDER BY mes""",
                  (d, h_full))
        por_mes = c.fetchall()

        # 9) Máquinas con más días totales fuera de servicio (todas las FS del período)
        c.execute("""SELECT uid, fecha_entrada, fecha_alta, estado FROM fuera_servicio
                     WHERE fecha_entrada IS NOT NULL""")
        mas_dias_fs_acum = {}
        for uid, f_ent, f_alt, estado in c.fetchall():
            try:
                for fmt in ("%d/%m/%Y %H:%M", "%d/%m/%Y"):
                    try: d_ent = datetime.strptime(f_ent.strip(), fmt); break
                    except: pass
                else: continue
                # Si está activa, contar hasta hoy. Si está reparada, hasta fecha_alta.
                if estado == "Activo":
                    d_fin = datetime.now()
                elif f_alt:
                    for fmt in ("%d/%m/%Y %H:%M", "%d/%m/%Y"):
                        try: d_fin = datetime.strptime(f_alt.strip(), fmt); break
                        except: pass
                    else: continue
                else:
                    continue
                # Verificar que el evento toque el período
                fin_iso = d_fin.strftime("%Y-%m-%d")
                ent_iso = d_ent.strftime("%Y-%m-%d")
                if fin_iso < d or ent_iso > h: continue
                delta = (d_fin - d_ent).days
                if 0 <= delta < 365:
                    mas_dias_fs_acum[uid] = mas_dias_fs_acum.get(uid, 0) + delta
            except: continue
        top_mas_dias = sorted(mas_dias_fs_acum.items(), key=lambda x: -x[1])[:10]

        conn.close()

        # Métricas de tareas programadas
        conn2 = get_db_connection(); c2 = conn2.cursor()
        c2.execute("SELECT COUNT(*) FROM tareas_programadas WHERE estado='Pendiente'")
        tareas_pendientes = c2.fetchone()[0]
        c2.execute("SELECT COUNT(*) FROM tareas_programadas WHERE estado='Completada'")
        tareas_completadas = c2.fetchone()[0]
        c2.execute("SELECT COUNT(*) FROM tareas_programadas WHERE estado='Postergada'")
        tareas_postergadas = c2.fetchone()[0]
        c2.execute("""SELECT creado_por, COUNT(*) as cnt FROM tareas_programadas
                      GROUP BY creado_por ORDER BY cnt DESC LIMIT 5""")
        tareas_por_creador = c2.fetchall()
        conn2.close()

        return {
            "total_informes":    total_informes,
            "fs_activas":        fs_activas,
            "tecnicos_activos":  tecnicos_activos,
            "prom_dias_fs":      prom_dias_fs,
            "top_maquinas":      top_maquinas,
            "tipos_falla":       tipos_falla,
            "por_tecnico":       por_tecnico,
            "por_mes":           por_mes,
            "top_mas_dias":      top_mas_dias,
            "tareas_pendientes": tareas_pendientes,
            "tareas_completadas":tareas_completadas,
            "tareas_postergadas":tareas_postergadas,
            "tareas_por_creador":tareas_por_creador,
        }

    def actualizar_estadisticas(self):
        """Refresca todo el panel con los datos del período actual."""
        # Importar matplotlib SOLO cuando se usa (acelera arranque de app)
        try:
            import matplotlib
            matplotlib.use("Agg")
            import matplotlib.pyplot as plt
            from matplotlib.figure import Figure
            from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
        except ImportError:
            messagebox.showerror("Modulo faltante", "Instala matplotlib: pip install matplotlib")
            return

        # Etiqueta de período
        d_fmt = "—" if self._est_desde_iso == "0000-01-01" else \
                datetime.strptime(self._est_desde_iso, "%Y-%m-%d").strftime("%d/%m/%Y")
        h_fmt = "—" if self._est_hasta_iso == "9999-12-31" else \
                datetime.strptime(self._est_hasta_iso, "%Y-%m-%d").strftime("%d/%m/%Y")
        self.lbl_periodo_info.configure(
            text=f"Período activo: {d_fmt}  →  {h_fmt}")

        # Obtener datos
        m = self._calcular_metricas_estadisticas()

        # ─── Tarjetas ──────────────────────────────────────────────
        for w in self._est_frame_tarjetas.winfo_children(): w.destroy()
        for canvas in self._est_canvases:
            try: canvas.get_tk_widget().destroy()
            except: pass
        self._est_canvases = []

        cards = [
            (f"{m['total_informes']:,}",    "INFORMES",          "#3498db"),
            (f"{m['fs_activas']:,}",         "FS ACTIVAS HOY",    "#e74c3c"),
            (f"{m['tecnicos_activos']:,}",   "TÉCNICOS ACTIVOS",  "#27ae60"),
            (f"{m['prom_dias_fs']:.1f} d",   "FS PROMEDIO",       "#c9a84c"),
            (f"{m['tareas_pendientes']:,}",  "TAREAS PENDIENTES", "#e67e22"),
            (f"{m['tareas_completadas']:,}", "TAREAS COMPLETADAS","#1abc9c"),
            (f"{m['tareas_postergadas']:,}", "POSTERGADAS",       "#8e44ad"),
        ]
        for i, (valor, titulo, color) in enumerate(cards):
            card = ctk.CTkFrame(self._est_frame_tarjetas,
                                fg_color="#1e1e1e", corner_radius=8,
                                border_width=2, border_color=color)
            card.pack(side="left", expand=True, fill="both", padx=8, pady=4)
            ctk.CTkLabel(card, text=valor,
                         font=("Arial", 28, "bold"),
                         text_color=color).pack(pady=(14, 4))
            ctk.CTkLabel(card, text=titulo,
                         font=("Arial", 11, "bold"),
                         text_color="#aaaaaa").pack(pady=(0, 14))

        # ─── Gráficos 2×2 ──────────────────────────────────────────
        for w in self._est_frame_graficos.winfo_children(): w.destroy()

        # Estilo común para todos los gráficos (modo dark Victoria)
        plt.rcParams.update({
            "axes.facecolor":   "#1e1e1e",
            "figure.facecolor": "#1e1e1e",
            "axes.edgecolor":   "#666666",
            "axes.labelcolor":  "#cccccc",
            "xtick.color":      "#cccccc",
            "ytick.color":      "#cccccc",
            "axes.titlecolor":  "#c9a84c",
            "font.size":        9,
        })

        # Cuadrícula 2x2
        for r in range(2):
            fila = ctk.CTkFrame(self._est_frame_graficos, fg_color="transparent")
            fila.pack(fill="x", pady=4)
            for col in range(2):
                wrap = ctk.CTkFrame(fila, fg_color="#1e1e1e", corner_radius=8)
                wrap.pack(side="left", fill="both", expand=True, padx=4)
                wrap.grafico_pos = (r, col)
                # Reservamos lugar; el contenido lo llenamos abajo
                if r == 0 and col == 0:
                    self._est_wrap_g1 = wrap
                elif r == 0 and col == 1:
                    self._est_wrap_g2 = wrap
                elif r == 1 and col == 0:
                    self._est_wrap_g3 = wrap
                else:
                    self._est_wrap_g4 = wrap

        # Gráfico 1: Informes por mes (línea)
        self._dibujar_grafico_linea(self._est_wrap_g1,
            m["por_mes"], "Informes por mes", "Mes", "Cantidad")
        # Gráfico 2: Tipo de falla (torta)
        self._dibujar_grafico_torta(self._est_wrap_g2,
            m["tipos_falla"], "Tipo de falla más común")
        # Gráfico 3: Top 10 máquinas (barras horizontales)
        self._dibujar_grafico_barras_h(self._est_wrap_g3,
            m["top_maquinas"], "Top 10 máquinas problemáticas", "#e74c3c")
        # Gráfico 4: Informes por técnico (barras horizontales)
        self._dibujar_grafico_barras_h(self._est_wrap_g4,
            m["por_tecnico"], "Informes por técnico", "#27ae60")

        # ─── Tabla "más días fuera de servicio" ─────────────────────
        for w in self._est_frame_tabla.winfo_children(): w.destroy()
        ctk.CTkLabel(self._est_frame_tabla,
                     text="🏆  Máquinas con más días acumulados fuera de servicio",
                     font=("Arial", 12, "bold"),
                     text_color="#c9a84c").pack(anchor="w", padx=15, pady=(10, 5))

        if not m["top_mas_dias"]:
            ctk.CTkLabel(self._est_frame_tabla,
                         text="Sin datos para este período",
                         text_color="#888888").pack(pady=10)
        else:
            hdr = ctk.CTkFrame(self._est_frame_tabla, fg_color="#1a5276")
            hdr.pack(fill="x", padx=10, pady=2)
            ctk.CTkLabel(hdr, text="#",   width=40,
                         font=("Arial",11,"bold")).pack(side="left", padx=4)
            ctk.CTkLabel(hdr, text="UID", width=120,
                         font=("Arial",11,"bold"), anchor="w").pack(side="left", padx=4)
            ctk.CTkLabel(hdr, text="Días acumulados FS", width=200,
                         font=("Arial",11,"bold"), anchor="w").pack(side="left", padx=4)
            ctk.CTkLabel(hdr, text="Visualización", anchor="w",
                         font=("Arial",11,"bold")).pack(side="left", padx=4, fill="x", expand=True)

            max_dias = max((d for _, d in m["top_mas_dias"]), default=1)
            for i, (uid, dias) in enumerate(m["top_mas_dias"], 1):
                row = ctk.CTkFrame(self._est_frame_tabla, fg_color="#2b2b2b")
                row.pack(fill="x", padx=10, pady=1)
                ctk.CTkLabel(row, text=f"{i}", width=40,
                             text_color="#c9a84c", font=("Arial",10,"bold")).pack(side="left", padx=4)
                ctk.CTkLabel(row, text=uid, width=120, anchor="w",
                             font=("Arial",10,"bold")).pack(side="left", padx=4)
                ctk.CTkLabel(row, text=f"{dias} día(s)", width=200, anchor="w",
                             text_color="#e67e22").pack(side="left", padx=4)
                pb = ctk.CTkProgressBar(row, height=12,
                                        progress_color="#e67e22")
                pb.pack(side="left", padx=4, fill="x", expand=True)
                pb.set(dias / max_dias if max_dias else 0)

        # Guardamos los datos para exportar a PDF
        self._est_ultimos_datos = m

        # Refrescar el ranking (usa el mismo período activo)
        self._refrescar_ranking()

    def _dibujar_grafico_linea(self, parent, datos, titulo, xlabel, ylabel):
        """Gráfico de línea: informes por mes."""
        import matplotlib.pyplot as plt
        from matplotlib.figure import Figure
        from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg

        fig = Figure(figsize=(6, 3.2), dpi=80, facecolor="#1e1e1e")
        ax = fig.add_subplot(111)
        if datos:
            labels = [d[0] for d in datos]
            valores = [d[1] for d in datos]
            ax.plot(labels, valores, color="#c9a84c", linewidth=2,
                    marker="o", markersize=6, markerfacecolor="#e67e22")
            ax.fill_between(range(len(labels)), valores, color="#c9a84c", alpha=0.15)
            ax.set_xticks(range(len(labels)))
            ax.set_xticklabels(labels, rotation=45, ha='right', fontsize=8)
        else:
            ax.text(0.5, 0.5, "Sin datos en el período",
                    ha='center', va='center', color="#888888",
                    transform=ax.transAxes)
        ax.set_title(titulo, fontsize=11, fontweight="bold", pad=10)
        ax.set_xlabel(xlabel, fontsize=9)
        ax.set_ylabel(ylabel, fontsize=9)
        ax.grid(True, alpha=0.2, linestyle="--")
        fig.tight_layout()

        canvas = FigureCanvasTkAgg(fig, master=parent)
        canvas.draw()
        canvas.get_tk_widget().pack(fill="both", expand=True, padx=4, pady=4)
        self._est_canvases.append(canvas)

    def _dibujar_grafico_torta(self, parent, datos, titulo):
        """Gráfico de torta: tipo de falla."""
        from matplotlib.figure import Figure
        from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg

        fig = Figure(figsize=(6, 3.2), dpi=80, facecolor="#1e1e1e")
        ax = fig.add_subplot(111)
        if datos:
            labels = [d[0] for d in datos]
            valores = [d[1] for d in datos]
            colors_torta = ["#e74c3c","#3498db","#27ae60","#c9a84c","#9b59b6",
                            "#e67e22","#1abc9c","#34495e"]
            wedges, texts, autotexts = ax.pie(
                valores, labels=labels, autopct='%1.1f%%',
                colors=colors_torta[:len(valores)],
                startangle=90, textprops={'color': '#cccccc', 'fontsize': 8})
            for at in autotexts:
                at.set_color("#1e1e1e")
                at.set_fontweight("bold")
        else:
            ax.text(0.5, 0.5, "Sin datos en el período",
                    ha='center', va='center', color="#888888",
                    transform=ax.transAxes)
        ax.set_title(titulo, fontsize=11, fontweight="bold", pad=10)
        fig.tight_layout()

        canvas = FigureCanvasTkAgg(fig, master=parent)
        canvas.draw()
        canvas.get_tk_widget().pack(fill="both", expand=True, padx=4, pady=4)
        self._est_canvases.append(canvas)

    def _dibujar_grafico_barras_h(self, parent, datos, titulo, color):
        """Gráfico de barras horizontales."""
        from matplotlib.figure import Figure
        from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg

        fig = Figure(figsize=(6, 3.2), dpi=80, facecolor="#1e1e1e")
        ax = fig.add_subplot(111)
        if datos:
            labels = [d[0][:25] for d in datos]  # truncamos nombres muy largos
            valores = [d[1] for d in datos]
            # Invertir para que el mayor quede arriba
            labels.reverse(); valores.reverse()
            ax.barh(labels, valores, color=color, alpha=0.8,
                    edgecolor="#1e1e1e", linewidth=1)
            # Etiquetas de valor al final de cada barra
            for i, v in enumerate(valores):
                ax.text(v, i, f"  {v}", color="#cccccc",
                        va='center', fontsize=8)
        else:
            ax.text(0.5, 0.5, "Sin datos en el período",
                    ha='center', va='center', color="#888888",
                    transform=ax.transAxes)
        ax.set_title(titulo, fontsize=11, fontweight="bold", pad=10)
        ax.grid(True, axis='x', alpha=0.2, linestyle="--")
        fig.tight_layout()

        canvas = FigureCanvasTkAgg(fig, master=parent)
        canvas.draw()
        canvas.get_tk_widget().pack(fill="both", expand=True, padx=4, pady=4)
        self._est_canvases.append(canvas)

    # ═══════════════════════════════════════════════════════════════
    # ESTADÍSTICAS POR MÁQUINA
    # ═══════════════════════════════════════════════════════════════

    def filtrar_uids_estadisticas(self, event, widget_entry):
        """Autocompletado de UID para el buscador de estadísticas por máquina."""
        busqueda = widget_entry.get().strip()
        self.cerrar_sugerencias()
        if len(busqueda) < 2:
            return
        # Buscar en el maestro Y en la DB (por si hay UIDs que no están en el maestro)
        sugerencias = [u for u in self.lista_uids_maestro if busqueda.upper() in u.upper()][:10]
        if not sugerencias:
            return
        # El dropdown se pone sobre el frame de búsqueda
        parent = self.tab_estadisticas
        self.frame_sug = ctk.CTkFrame(parent, fg_color="#2b2b2b",
                                       border_width=2, border_color="#3498db")
        self.frame_sug.place(x=widget_entry.winfo_rootx() - parent.winfo_rootx() + 20,
                             y=widget_entry.winfo_rooty() - parent.winfo_rooty() + 35)
        for sug in sugerencias:
            btn = ctk.CTkButton(
                self.frame_sug, text=f"Máquina: {sug}",
                fg_color="transparent", anchor="w",
                hover_color="#3498db", height=30,
                command=lambda s=sug: self._seleccionar_uid_estadisticas(s))
            btn.pack(fill="x", padx=2, pady=1)

    def _seleccionar_uid_estadisticas(self, uid):
        """Selecciona un UID del autocompletado y busca sus estadísticas."""
        self._est_uid_entry.delete(0, 'end')
        self._est_uid_entry.insert(0, uid)
        self.cerrar_sugerencias()
        self._buscar_estadisticas_maquina()

    def _limpiar_resultado_maquina(self):
        for w in self._est_frame_maquina.winfo_children(): w.destroy()
        ctk.CTkLabel(self._est_frame_maquina,
                     text="Ingresá un UID y presioná 🔍 Buscar",
                     text_color="#555555", font=("Arial", 12)).pack(pady=20)

    def _buscar_estadisticas_maquina(self):
        uid = self._est_uid_entry.get().strip()
        if not uid:
            return

        d, h = self._est_desde_iso, self._est_hasta_iso

        conn = get_db_connection(); c = conn.cursor()

        # Datos de la máquina
        c.execute("""SELECT fabricante, modelo FROM informes
                     WHERE uid=? LIMIT 1""", (uid,))
        row = c.fetchone()
        fab = row[0] if row else "—"
        modelo = row[1] if row else "—"

        # Total informes (fallas) en el período
        c.execute("""SELECT COUNT(*) FROM informes
                     WHERE uid=? AND fecha_iso >= ? AND fecha_iso <= ?""",
                  (uid, d, h + " 23:59:59"))
        total_fallas = c.fetchone()[0]

        # Informes por mes (para el gráfico)
        c.execute("""SELECT SUBSTR(fecha_iso,1,7) as mes, COUNT(*) as cnt
                     FROM informes WHERE uid=? AND fecha_iso >= ? AND fecha_iso <= ?
                     GROUP BY mes ORDER BY mes""",
                  (uid, d, h + " 23:59:59"))
        por_mes = c.fetchall()

        # Tipo de tarea más común
        c.execute("""SELECT tipo_tarea, COUNT(*) as cnt FROM informes
                     WHERE uid=? AND fecha_iso >= ? AND fecha_iso <= ?
                     GROUP BY tipo_tarea ORDER BY cnt DESC LIMIT 1""",
                  (uid, d, h + " 23:59:59"))
        row_tipo = c.fetchone()
        tarea_top = f"{row_tipo[0]} ({row_tipo[1]} veces)" if row_tipo else "—"

        # Períodos FS (todos, no filtrados por período para dar historial completo)
        c.execute("""SELECT fecha_entrada, fecha_alta, estado, motivo
                     FROM fuera_servicio WHERE uid=?
                     ORDER BY id DESC""", (uid,))
        periodos_fs = c.fetchall()

        # Calcular días FS acumulados
        total_dias_fs = 0
        for f_ent, f_alt, estado, _ in periodos_fs:
            try:
                for fmt in ("%d/%m/%Y %H:%M", "%d/%m/%Y"):
                    try: d_ent = datetime.strptime(f_ent.strip(), fmt); break
                    except: pass
                else: continue
                if estado == "Activo":
                    d_fin = datetime.now()
                elif f_alt:
                    for fmt in ("%d/%m/%Y %H:%M", "%d/%m/%Y"):
                        try: d_fin = datetime.strptime(f_alt.strip(), fmt); break
                        except: pass
                    else: continue
                else: continue
                delta = (d_fin - d_ent).days
                if 0 <= delta < 365:
                    total_dias_fs += delta
            except: pass

        conn.close()

        if total_fallas == 0 and not periodos_fs:
            for w in self._est_frame_maquina.winfo_children(): w.destroy()
            ctk.CTkLabel(self._est_frame_maquina,
                         text=f"No hay datos para UID: {uid}",
                         text_color="#e74c3c", font=("Arial", 12)).pack(pady=20)
            return

        # ─── Dibujar resultado ───────────────────────────────────────
        for w in self._est_frame_maquina.winfo_children(): w.destroy()

        # Header de la máquina
        f_head = ctk.CTkFrame(self._est_frame_maquina, fg_color="#160a0a")
        f_head.pack(fill="x", padx=0, pady=0)
        ctk.CTkLabel(f_head, text=f"UID: {uid}",
                     font=("Arial", 14, "bold"), text_color="#f1c40f").pack(side="left", padx=15, pady=8)
        ctk.CTkLabel(f_head, text=f"{fab}  ·  {modelo}",
                     font=("Arial", 12), text_color="#aaaaaa").pack(side="left", padx=5)

        # Tarjetas resumen
        f_cards = ctk.CTkFrame(self._est_frame_maquina, fg_color="transparent")
        f_cards.pack(fill="x", padx=10, pady=8)
        for valor, titulo, color in [
            (str(total_fallas),       "INTERVENCIONES",    "#3498db"),
            (str(total_dias_fs) + "d","DÍAS FS ACUMULADOS","#e74c3c"),
            (str(len(periodos_fs)),    "VECES EN FS",       "#e67e22"),
            (tarea_top,                "TAREA MÁS COMÚN",   "#27ae60"),
        ]:
            card = ctk.CTkFrame(f_cards, fg_color="#2b2b2b", corner_radius=6,
                                border_width=1, border_color=color)
            card.pack(side="left", expand=True, fill="both", padx=5)
            ctk.CTkLabel(card, text=valor,
                         font=("Arial", 20, "bold"),
                         text_color=color).pack(pady=(10, 2))
            ctk.CTkLabel(card, text=titulo,
                         font=("Arial", 9), text_color="#888888").pack(pady=(0, 10))

        # Gráfico de fallas por mes
        if por_mes:
            try:
                import matplotlib
                matplotlib.use("Agg")
                from matplotlib.figure import Figure
                from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
                import matplotlib.pyplot as plt

                plt.rcParams.update({
                    "axes.facecolor": "#1a1a1a", "figure.facecolor": "#1a1a1a",
                    "axes.edgecolor": "#555", "axes.labelcolor": "#ccc",
                    "xtick.color": "#ccc", "ytick.color": "#ccc",
                    "axes.titlecolor": "#c9a84c", "font.size": 9,
                })

                fig = Figure(figsize=(9, 2.8), dpi=80, facecolor="#1a1a1a")
                ax = fig.add_subplot(111)
                labels = [p[0] for p in por_mes]
                vals   = [p[1] for p in por_mes]
                ax.bar(labels, vals, color="#3498db", alpha=0.8, edgecolor="#1a1a1a")
                ax.plot(labels, vals, color="#c9a84c", linewidth=2,
                        marker="o", markersize=6)
                ax.set_xticks(range(len(labels)))
                ax.set_xticklabels(labels, rotation=45, ha="right", fontsize=8)
                ax.set_title(f"Intervenciones por mes — {uid}", fontsize=11, fontweight="bold", pad=8)
                ax.grid(True, alpha=0.2, linestyle="--")
                fig.tight_layout()

                canvas = FigureCanvasTkAgg(fig, master=self._est_frame_maquina)
                canvas.draw()
                canvas.get_tk_widget().pack(fill="x", padx=10, pady=4)
            except ImportError:
                ctk.CTkLabel(self._est_frame_maquina,
                             text="Instalá matplotlib para ver el gráfico",
                             text_color="#888").pack(pady=6)
            except Exception as e:
                log_error("_buscar_estadisticas_maquina.grafico", e)

        # Tabla de períodos FS
        if periodos_fs:
            ctk.CTkLabel(self._est_frame_maquina,
                         text="Períodos Fuera de Servicio (historial completo)",
                         font=("Arial", 11, "bold"),
                         text_color="#e67e22").pack(anchor="w", padx=15, pady=(8, 4))
            hdr = ctk.CTkFrame(self._est_frame_maquina, fg_color="#5d2a00")
            hdr.pack(fill="x", padx=10, pady=(0, 2))
            for col, ancho in [("ENTRADA",160),("ALTA / ESTADO",170),("DÍAS",60),("MOTIVO",400)]:
                ctk.CTkLabel(hdr, text=col, width=ancho,
                             font=("Arial",10,"bold"), anchor="center").pack(side="left", padx=2)

            for f_ent, f_alt, estado, motivo in periodos_fs:
                dias_str = "?"
                try:
                    for fmt in ("%d/%m/%Y %H:%M", "%d/%m/%Y"):
                        try: d_e = datetime.strptime(f_ent.strip(), fmt); break
                        except: pass
                    else: raise ValueError()
                    if estado == "Activo":
                        d_f = datetime.now()
                    elif f_alt:
                        for fmt in ("%d/%m/%Y %H:%M", "%d/%m/%Y"):
                            try: d_f = datetime.strptime(f_alt.strip(), fmt); break
                            except: pass
                        else: raise ValueError()
                    else: raise ValueError()
                    dias_str = str((d_f - d_e).days)
                except: pass

                alta_txt = f_alt or f"🔴 {estado}"
                color_fila = "#2b1500" if estado == "Activo" else "#2b2b2b"
                row = ctk.CTkFrame(self._est_frame_maquina, fg_color=color_fila)
                row.pack(fill="x", padx=10, pady=1)
                ctk.CTkLabel(row, text=f_ent or "—", width=160, anchor="w",
                             font=("Arial",10)).pack(side="left", padx=2, pady=3)
                ctk.CTkLabel(row, text=alta_txt, width=170, anchor="w",
                             font=("Arial",10)).pack(side="left", padx=2)
                ctk.CTkLabel(row, text=dias_str, width=60, anchor="center",
                             font=("Arial",10,"bold"),
                             text_color="#e74c3c" if estado=="Activo" else "#3498db").pack(side="left", padx=2)
                ctk.CTkLabel(row, text=(motivo or "")[:100], width=400, anchor="w",
                             font=("Arial",10), text_color="#aaaaaa").pack(side="left", padx=2)
        else:
            ctk.CTkLabel(self._est_frame_maquina,
                         text="Esta máquina nunca estuvo en FS.",
                         text_color="#27ae60", font=("Arial", 11)).pack(pady=8)

    # ─── RANKING ────────────────────────────────────────────────────

    def _refrescar_ranking(self, *args):
        """Dibuja el ranking de máquinas según el modo y período activo."""
        for w in self._est_frame_ranking.winfo_children(): w.destroy()

        d, h = self._est_desde_iso, self._est_hasta_iso
        modo = getattr(self, "_est_rank_modo", None)
        por_dias = (modo is None or modo.get() == "Por días FS")

        conn = get_db_connection(); c = conn.cursor()

        if por_dias:
            # Ranking por días FS acumulados en el período
            c.execute("""SELECT uid, fabricante, modelo,
                                fecha_entrada, fecha_alta, estado
                         FROM fuera_servicio""")
            fs_rows = c.fetchall()
            acum = {}
            for uid, fab, mod, f_ent, f_alt, estado in fs_rows:
                try:
                    for fmt in ("%d/%m/%Y %H:%M", "%d/%m/%Y"):
                        try: d_ent = datetime.strptime(f_ent.strip(), fmt); break
                        except: pass
                    else: continue
                    d_fin = datetime.now() if estado == "Activo" else None
                    if not d_fin and f_alt:
                        for fmt in ("%d/%m/%Y %H:%M", "%d/%m/%Y"):
                            try: d_fin = datetime.strptime(f_alt.strip(), fmt); break
                            except: pass
                    if not d_fin: continue
                    # Filtrar por período
                    fin_iso = d_fin.strftime("%Y-%m-%d")
                    ent_iso = d_ent.strftime("%Y-%m-%d")
                    if fin_iso < d or ent_iso > h: continue
                    delta = (d_fin - d_ent).days
                    if 0 <= delta < 730:
                        if uid not in acum:
                            acum[uid] = {"dias": 0, "fab": fab or "—", "mod": mod or "—"}
                        acum[uid]["dias"] += delta
                except: pass
            ranking = sorted(acum.items(), key=lambda x: -x[1]["dias"])[:20]
            col_val = "DÍAS FS"
            def get_val(info): return f"{info['dias']}d"
            color_val = "#e74c3c"
        else:
            # Ranking por cantidad de fallas (informes) en el período
            c.execute("""SELECT uid, MAX(fabricante) as fabricante, MAX(modelo) as modelo, COUNT(*) as cnt
                         FROM informes WHERE fecha_iso >= ? AND fecha_iso <= ?
                         GROUP BY uid ORDER BY cnt DESC LIMIT 20""",
                      (d, h + " 23:59:59"))
            rows = c.fetchall()
            ranking = [(r[0], {"fab": r[1] or "—", "mod": r[2] or "—", "cnt": r[3]})
                       for r in rows]
            col_val = "FALLAS"
            def get_val(info): return str(info["cnt"])
            color_val = "#3498db"

        conn.close()

        if not ranking:
            ctk.CTkLabel(self._est_frame_ranking,
                         text="Sin datos para este período.",
                         text_color="#555", font=("Arial", 11)).pack(pady=12)
            return

        # Cabecera
        hdr = ctk.CTkFrame(self._est_frame_ranking, fg_color="#1a5276")
        hdr.pack(fill="x", padx=6, pady=(6, 2))
        for col, ancho in [("#",35),("UID",100),("MARCA",100),("MODELO",120),(col_val,80),("▐",14)]:
            ctk.CTkLabel(hdr, text=col, width=ancho,
                         font=("Arial",10,"bold"), anchor="center").pack(side="left", padx=2)

        max_val = (ranking[0][1].get("dias") or ranking[0][1].get("cnt") or 1)

        for i, (uid, info) in enumerate(ranking, 1):
            val_num = info.get("dias") or info.get("cnt") or 0
            row = ctk.CTkFrame(self._est_frame_ranking, fg_color="#2b2b2b" if i%2 else "#252525")
            row.pack(fill="x", padx=6, pady=1)

            ctk.CTkLabel(row, text=str(i), width=35, anchor="center",
                         font=("Arial",10,"bold"),
                         text_color="#c9a84c").pack(side="left", padx=2, pady=3)
            btn_uid = ctk.CTkButton(row, text=uid, width=100, anchor="w",
                                    font=("Arial",10,"bold"),
                                    fg_color="transparent", hover_color="#3a3a3a",
                                    text_color="#f1c40f",
                                    command=lambda u=uid: [
                                        self._est_uid_entry.delete(0,"end"),
                                        self._est_uid_entry.insert(0, u),
                                        self._buscar_estadisticas_maquina()])
            btn_uid.pack(side="left", padx=2)
            ctk.CTkLabel(row, text=info["fab"], width=100, anchor="w",
                         font=("Arial",10)).pack(side="left", padx=2)
            ctk.CTkLabel(row, text=info["mod"], width=120, anchor="w",
                         font=("Arial",10), text_color="#aaaaaa").pack(side="left", padx=2)
            ctk.CTkLabel(row, text=get_val(info), width=80, anchor="center",
                         font=("Arial",11,"bold"),
                         text_color=color_val).pack(side="left", padx=2)
            # Barra de progreso proporcional
            pb = ctk.CTkProgressBar(row, height=10, progress_color=color_val, width=180)
            pb.pack(side="left", padx=6)
            pb.set(val_num / max_val if max_val else 0)

    def _exportar_ranking_pdf(self):
        """Exporta el ranking actual a PDF con todos los datos."""
        try:
            from reportlab.lib.pagesizes import A4, landscape
            from reportlab.platypus import (SimpleDocTemplate, Table, TableStyle,
                                            Paragraph, Spacer)
            from reportlab.lib.styles import getSampleStyleSheet
            from reportlab.lib import colors as rc
            from reportlab.lib.units import cm
        except ImportError:
            messagebox.showerror("Módulo faltante",
                "Instalá reportlab:\npip install reportlab")
            return

        try:
            d, h = self._est_desde_iso, self._est_hasta_iso
            d_fmt = "—" if d == "0000-01-01" else datetime.strptime(d, "%Y-%m-%d").strftime("%d/%m/%Y")
            h_fmt = "—" if h == "9999-12-31" else datetime.strptime(h, "%Y-%m-%d").strftime("%d/%m/%Y")
            modo = getattr(self, "_est_rank_modo", None)
            por_dias = (modo is None or modo.get() == "Por días FS")

            ruta = ruta_app()
            carpeta = os.path.join(ruta, "exportaciones")
            os.makedirs(carpeta, exist_ok=True)
            nombre = f"ranking_maquinas_{datetime.now().strftime('%Y%m%d_%H%M%S')}.pdf"
            path_final = os.path.join(carpeta, nombre)

            doc = SimpleDocTemplate(path_final, pagesize=landscape(A4),
                                    topMargin=1.5*cm, bottomMargin=1.5*cm,
                                    leftMargin=1.5*cm, rightMargin=1.5*cm)
            styles = getSampleStyleSheet()
            elementos = []

            titulo = "Ranking por Días FS" if por_dias else "Ranking por Cantidad de Fallas"
            elementos.append(Paragraph(f"<b>{titulo} — Casino Victoria MDQ</b>", styles['Title']))
            elementos.append(Paragraph(
                f"Período: {d_fmt} → {h_fmt}  |  "
                f"Generado: {datetime.now().strftime('%d/%m/%Y %H:%M')}  |  "
                f"Por: {self.usuario_actual}",
                styles['Normal']))
            elementos.append(Spacer(1, 12))

            # Construir datos del ranking (re-consulta)
            conn = get_db_connection(); c_db = conn.cursor()
            if por_dias:
                c_db.execute("SELECT uid, fabricante, modelo, fecha_entrada, fecha_alta, estado FROM fuera_servicio")
                fs_rows = c_db.fetchall()
                acum = {}
                for uid, fab, mod, f_ent, f_alt, estado in fs_rows:
                    try:
                        for fmt in ("%d/%m/%Y %H:%M", "%d/%m/%Y"):
                            try: d_ent = datetime.strptime(f_ent.strip(), fmt); break
                            except: pass
                        else: continue
                        d_fin = datetime.now() if estado == "Activo" else None
                        if not d_fin and f_alt:
                            for fmt in ("%d/%m/%Y %H:%M", "%d/%m/%Y"):
                                try: d_fin = datetime.strptime(f_alt.strip(), fmt); break
                                except: pass
                        if not d_fin: continue
                        fin_iso = d_fin.strftime("%Y-%m-%d")
                        ent_iso = d_ent.strftime("%Y-%m-%d")
                        if fin_iso < d or ent_iso > h: continue
                        delta = (d_fin - d_ent).days
                        if 0 <= delta < 730:
                            if uid not in acum:
                                acum[uid] = {"dias": 0, "fab": fab or "—", "mod": mod or "—"}
                            acum[uid]["dias"] += delta
                    except: pass
                ranking = sorted(acum.items(), key=lambda x: -x[1]["dias"])
                headers = ["#", "UID", "Fabricante", "Modelo", "Días FS Acumulados"]
                datos = [headers]
                for i, (uid, info) in enumerate(ranking, 1):
                    datos.append([str(i), uid, info["fab"], info["mod"], f"{info['dias']} días"])
            else:
                c_db.execute("""SELECT uid, fabricante, modelo, COUNT(*) as cnt
                                FROM informes WHERE fecha_iso >= ? AND fecha_iso <= ?
                                GROUP BY uid ORDER BY cnt DESC""",
                             (d, h + " 23:59:59"))
                rows = c_db.fetchall()
                headers = ["#", "UID", "Fabricante", "Modelo", "Fallas"]
                datos = [headers]
                for i, (uid, fab, mod, cnt) in enumerate(rows, 1):
                    datos.append([str(i), uid, fab or "—", mod or "—", str(cnt)])
            conn.close()

            col_widths = [2*cm, 4*cm, 5*cm, 5*cm, 4*cm]
            tabla = Table(datos, colWidths=col_widths, repeatRows=1)
            tabla.setStyle(TableStyle([
                ('BACKGROUND',    (0,0), (-1,0),  rc.HexColor("#1a5276")),
                ('TEXTCOLOR',     (0,0), (-1,0),  rc.white),
                ('FONTNAME',      (0,0), (-1,0),  'Helvetica-Bold'),
                ('FONTSIZE',      (0,0), (-1,0),  10),
                ('ALIGN',         (0,0), (-1,0),  'CENTER'),
                ('ROWBACKGROUNDS',(0,1), (-1,-1), [rc.HexColor("#f4f4f4"), rc.white]),
                ('FONTNAME',      (0,1), (-1,-1), 'Helvetica'),
                ('FONTSIZE',      (0,1), (-1,-1), 9),
                ('GRID',          (0,0), (-1,-1), 0.3, rc.HexColor("#aaaaaa")),
                ('PADDING',       (0,0), (-1,-1), 5),
                ('ALIGN',         (0,1), (0,-1),  'CENTER'),
                ('ALIGN',         (4,1), (4,-1),  'CENTER'),
                ('FONTNAME',      (4,1), (4,-1),  'Helvetica-Bold'),
            ]))
            elementos.append(tabla)
            doc.build(elementos)

            registrar_auditoria(
                self.usuario_actual, self.rol_actual,
                "Documento", "Exportar Ranking Máquinas PDF",
                f"Archivo: {nombre} | Período: {d_fmt}→{h_fmt} | Modo: {'Días FS' if por_dias else 'Fallas'}"
            )

            messagebox.showinfo("✅ Exportado", f"PDF guardado en:\n{path_final}")
            os.startfile(path_final)

        except Exception as e:
            log_error("_exportar_ranking_pdf", e)
            messagebox.showerror("Error", f"No se pudo generar el PDF:\n{e}")

    def exportar_estadisticas_pdf(self):
        """Exporta el panel de estadísticas a PDF con todos los gráficos."""
        if not hasattr(self, "_est_ultimos_datos"):
            messagebox.showwarning("!", "Cargá las estadísticas primero.")
            return

        try:
            import matplotlib
            matplotlib.use("Agg")
            from matplotlib.figure import Figure
            from reportlab.lib.pagesizes import A4, landscape
            from reportlab.platypus import (SimpleDocTemplate, Table, TableStyle,
                                            Paragraph, Spacer, Image as RLImage,
                                            PageBreak)
            from reportlab.lib.styles import getSampleStyleSheet
            from reportlab.lib import colors as rl_colors
            from reportlab.lib.units import cm
            import io
        except ImportError:
            return  # matplotlib/reportlab no disponible

        try:
            m = self._est_ultimos_datos
            d_fmt = "—" if self._est_desde_iso == "0000-01-01" else \
                    datetime.strptime(self._est_desde_iso, "%Y-%m-%d").strftime("%d/%m/%Y")
            h_fmt = "—" if self._est_hasta_iso == "9999-12-31" else \
                    datetime.strptime(self._est_hasta_iso, "%Y-%m-%d").strftime("%d/%m/%Y")

            ruta = ruta_app()
            carpeta = os.path.join(ruta, "exportaciones")
            os.makedirs(carpeta, exist_ok=True)
            nombre = f"estadisticas_{datetime.now().strftime('%Y%m%d_%H%M%S')}.pdf"
            path_final = os.path.join(carpeta, nombre)

            doc = SimpleDocTemplate(path_final, pagesize=A4,
                                    topMargin=1.5*cm, bottomMargin=1.5*cm,
                                    leftMargin=1.5*cm, rightMargin=1.5*cm)
            styles = getSampleStyleSheet()
            elementos = []

            # Título y resumen
            elementos.append(Paragraph(
                "<b>Estadísticas — Casino Victoria MDQ</b>", styles['Title']))
            elementos.append(Paragraph(
                f"Período: {d_fmt}  →  {h_fmt}", styles['Normal']))
            elementos.append(Paragraph(
                f"Generado el {datetime.now().strftime('%d/%m/%Y %H:%M')} "
                f"por {self.usuario_actual} ({self.rol_actual})",
                styles['Normal']))
            elementos.append(Spacer(1, 16))

            # Tabla resumen (las 4 tarjetas)
            tabla_resumen = [
                ["Total informes", "FS activas hoy", "Técnicos activos", "FS promedio"],
                [f"{m['total_informes']:,}",
                 f"{m['fs_activas']:,}",
                 f"{m['tecnicos_activos']:,}",
                 f"{m['prom_dias_fs']:.1f} d"]
            ]
            t = Table(tabla_resumen, colWidths=[4.4*cm]*4)
            t.setStyle(TableStyle([
                ('BACKGROUND',(0,0),(-1,0), rl_colors.HexColor("#1a5276")),
                ('TEXTCOLOR', (0,0),(-1,0), rl_colors.white),
                ('FONTNAME',  (0,0),(-1,0), 'Helvetica-Bold'),
                ('FONTSIZE',  (0,0),(-1,0), 10),
                ('ALIGN',     (0,0),(-1,-1),'CENTER'),
                ('FONTSIZE',  (0,1),(-1,1), 18),
                ('FONTNAME',  (0,1),(-1,1), 'Helvetica-Bold'),
                ('TEXTCOLOR', (0,1),(-1,1), rl_colors.HexColor("#1a5276")),
                ('GRID',      (0,0),(-1,-1),0.3, rl_colors.HexColor("#888888")),
                ('PADDING',   (0,0),(-1,-1),8),
            ]))
            elementos.append(t)
            elementos.append(Spacer(1, 18))

            # Helper para generar gráfico y devolverlo como Image para reportlab
            def _grafico_a_imagen(fig_func, figsize=(8, 3.5), img_h=7.5*cm):
                buf = io.BytesIO()
                fig = Figure(figsize=figsize, dpi=100, facecolor="white")
                ax = fig.add_subplot(111)
                fig_func(ax)
                fig.tight_layout()
                fig.savefig(buf, format='png', facecolor=fig.get_facecolor(),
                            bbox_inches='tight')
                buf.seek(0)
                return RLImage(buf, width=17*cm, height=img_h)

            # G1: Informes por mes (línea)
            def _g1(ax):
                if m["por_mes"]:
                    labels = [d[0] for d in m["por_mes"]]
                    val = [d[1] for d in m["por_mes"]]
                    ax.plot(labels, val, color="#c9a84c", linewidth=2,
                            marker="o", markerfacecolor="#e67e22")
                    ax.fill_between(range(len(labels)), val, color="#c9a84c", alpha=0.2)
                    ax.set_xticks(range(len(labels)))
                    ax.set_xticklabels(labels, rotation=45, ha='right', fontsize=8)
                ax.set_title("Informes por mes", fontweight="bold")
                ax.grid(True, alpha=0.3, linestyle="--")

            elementos.append(Paragraph("<b>Tendencia temporal</b>", styles['Heading3']))
            elementos.append(_grafico_a_imagen(_g1))
            elementos.append(Spacer(1, 12))

            # G2: Tipo de falla (torta)
            def _g2(ax):
                if m["tipos_falla"]:
                    labels = [d[0] for d in m["tipos_falla"]]
                    val = [d[1] for d in m["tipos_falla"]]
                    colors_t = ["#e74c3c","#3498db","#27ae60","#c9a84c","#9b59b6",
                                "#e67e22","#1abc9c","#34495e"]
                    ax.pie(val, labels=labels, autopct='%1.1f%%',
                           colors=colors_t[:len(val)], startangle=90,
                           textprops={'fontsize': 9})
                ax.set_title("Tipo de falla más común", fontweight="bold")

            elementos.append(Paragraph("<b>Distribución por tipo de falla</b>", styles['Heading3']))
            elementos.append(_grafico_a_imagen(_g2))
            elementos.append(PageBreak())

            # G3: Top máquinas (barras h)
            def _g3(ax):
                if m["top_maquinas"]:
                    labels = [d[0] for d in m["top_maquinas"]][::-1]
                    val = [d[1] for d in m["top_maquinas"]][::-1]
                    ax.barh(labels, val, color="#e74c3c", alpha=0.8)
                    for i, v in enumerate(val):
                        ax.text(v, i, f"  {v}", va='center', fontsize=8)
                ax.set_title("Top 10 máquinas problemáticas", fontweight="bold")
                ax.grid(True, axis='x', alpha=0.3, linestyle="--")
                ax.tick_params(axis='y', labelsize=8)
                ax.figure.subplots_adjust(left=0.22)

            elementos.append(Paragraph("<b>Máquinas con más intervenciones</b>", styles['Heading3']))
            elementos.append(_grafico_a_imagen(_g3, figsize=(9, 5), img_h=9*cm))
            elementos.append(Spacer(1, 12))

            # G4: Por técnico
            def _g4(ax):
                if m["por_tecnico"]:
                    labels = [d[0][:25] for d in m["por_tecnico"]][::-1]
                    val = [d[1] for d in m["por_tecnico"]][::-1]
                    ax.barh(labels, val, color="#27ae60", alpha=0.8)
                    for i, v in enumerate(val):
                        ax.text(v, i, f"  {v}", va='center', fontsize=8)
                ax.set_title("Informes por técnico", fontweight="bold")
                ax.grid(True, axis='x', alpha=0.3, linestyle="--")
                ax.tick_params(axis='y', labelsize=8)
                ax.figure.subplots_adjust(left=0.25)

            elementos.append(Paragraph("<b>Productividad por técnico</b>", styles['Heading3']))
            elementos.append(_grafico_a_imagen(_g4, figsize=(9, 5), img_h=9*cm))
            elementos.append(Spacer(1, 12))

            # Tabla "más días FS"
            if m["top_mas_dias"]:
                elementos.append(Paragraph(
                    "<b>Máquinas con más días acumulados fuera de servicio</b>",
                    styles['Heading3']))
                data_t = [["#", "UID", "Días acumulados FS"]]
                for i, (uid, dias) in enumerate(m["top_mas_dias"], 1):
                    data_t.append([str(i), uid, f"{dias} día(s)"])
                t2 = Table(data_t, colWidths=[1.5*cm, 4*cm, 5*cm])
                t2.setStyle(TableStyle([
                    ('BACKGROUND',(0,0),(-1,0), rl_colors.HexColor("#1a5276")),
                    ('TEXTCOLOR', (0,0),(-1,0), rl_colors.white),
                    ('FONTNAME',  (0,0),(-1,0), 'Helvetica-Bold'),
                    ('ALIGN',     (0,0),(-1,-1),'LEFT'),
                    ('ROWBACKGROUNDS',(0,1),(-1,-1),
                        [rl_colors.HexColor("#f4f4f4"), rl_colors.white]),
                    ('GRID',      (0,0),(-1,-1),0.3, rl_colors.HexColor("#888888")),
                    ('PADDING',   (0,0),(-1,-1),5),
                    ('FONTSIZE',  (0,0),(-1,-1),9),
                ]))
                elementos.append(t2)

            doc.build(elementos)
            messagebox.showinfo("✅ Exportado", f"PDF guardado en:\n{path_final}")
            os.startfile(path_final)

            # AUDITORÍA
            registrar_auditoria(
                self.usuario_actual, self.rol_actual,
                "Documento", "Exportar PDF Estadísticas",
                f"Archivo: {nombre} | Período: {d_fmt} → {h_fmt}")

        except Exception as e:
            messagebox.showerror("Error al generar PDF", str(e))

    # ══════════════════════════════════════════════════════════════════════
    # MÓDULO STOCK / INVENTARIO DE REPUESTOS
    # ══════════════════════════════════════════════════════════════════════

    STOCK_TIPOS = [
        "Monitor", "Touch / iDeck", "Placa ATX", "Placa CPU", "Placa LED",
        "Placa iDeck", "Placa Botonera", "Fuente", "Backplane", "Carcasa Monitor",
        "Cable ATX", "Cable DVI", "Cable de Video", "Cable Power", "Cable Plano",
        "Cable SATA", "Cable COM", "Cable de Impresora", "Cable Touch",
        "CPU", "Impresora", "Validador", "Stacker", "Cerradura", "Llave",
        "Protector Placa", "Trafo", "Switch Puerta", "Repuesto Varios", "Otro",
    ]

    STOCK_ESTADOS = ["Nuevo", "Funciona", "Probar", "Roto"]
    STOCK_UBICACIONES = ["ESTANTE", "CAJON", "CAJA", "TALLER"]

    def _stock_toggle_agotados(self):
        """Alterna la visibilidad de items con cantidad = 0."""
        self._stock_mostrar_agotados = not getattr(self, "_stock_mostrar_agotados", False)
        if self._stock_mostrar_agotados:
            self._btn_agotados.configure(text="👁 Ocultar agotados", fg_color="#555")
        else:
            self._btn_agotados.configure(text="👁 Ver agotados", fg_color="#333")
        self._stock_actualizar()

    def _stock_get_catalogo(self, categoria):
        """Devuelve la lista de valores del catálogo para una categoría."""
        conn = get_db_connection(); c = conn.cursor()
        c.execute("SELECT valor FROM stock_catalogos WHERE categoria=? ORDER BY orden,valor",
                  (categoria,))
        vals = [r[0] for r in c.fetchall()]
        conn.close()
        return vals or []

    def setup_stock(self):
        """Panel de inventario de repuestos (lazy init)."""
        parent = self._panels["stock"]

        # ── Header ───────────────────────────────────────────────────────
        hdr = ctk.CTkFrame(parent, fg_color=self.C_CARD, corner_radius=0, height=54)
        hdr.pack(fill="x")
        hdr.pack_propagate(False)

        ctk.CTkLabel(hdr, text="📦  Stock de Repuestos",
                     font=("Arial", 16, "bold"),
                     text_color=self.C_GOLD).pack(side="left", padx=18, pady=12)

        ctk.CTkButton(hdr, text="📥  Importar Excel", width=160, height=32,
                      font=("Arial", 11),
                      fg_color="#2980b9", hover_color="#1a6fa8",
                      command=self._stock_importar_excel).pack(side="right", padx=8, pady=10)

        ctk.CTkButton(hdr, text="➕  Agregar Item", width=150, height=32,
                      font=("Arial", 11),
                      fg_color="#27ae60", hover_color="#1e8449",
                      command=lambda: self._stock_popup_item()).pack(side="right", padx=(0, 4), pady=10)

        ctk.CTkButton(hdr, text="📋  Historial", width=130, height=32,
                      font=("Arial", 11),
                      fg_color="#7d3c98", hover_color="#6c3483",
                      command=self._stock_ver_historial_global).pack(side="right", padx=(0, 4), pady=10)

        ctk.CTkButton(hdr, text="⚙  Catálogo", width=120, height=32,
                      font=("Arial", 11),
                      fg_color="#555", hover_color="#444",
                      command=self._stock_popup_catalogo).pack(side="right", padx=(0, 4), pady=10)

        self._stock_mostrar_agotados = False
        self._btn_agotados = ctk.CTkButton(hdr, text="👁 Ver agotados", width=130, height=32,
                      font=("Arial", 11),
                      fg_color="#333", hover_color="#444",
                      command=self._stock_toggle_agotados)
        self._btn_agotados.pack(side="right", padx=(0, 4), pady=10)

        ctk.CTkButton(hdr, text="📊  Exportar", width=120, height=32,
                      font=("Arial", 11),
                      fg_color="#1a5276", hover_color="#154360",
                      command=self._stock_exportar_excel).pack(side="right", padx=(0, 4), pady=10)

        # ── Filtros ───────────────────────────────────────────────────────
        fbar = ctk.CTkFrame(parent, fg_color="#1a1a22", height=50)
        fbar.pack(fill="x")
        fbar.pack_propagate(False)

        _tipos_db = self._stock_get_catalogo("tipo")
        ctk.CTkLabel(fbar, text="Tipo:", font=("Arial", 11),
                     text_color=self.C_MUTED).pack(side="left", padx=(12, 2), pady=12)
        self._stock_f_tipo = ctk.CTkComboBox(fbar, values=["— Seleccioná un tipo —"] + _tipos_db,
                                              width=200, font=("Arial", 11),
                                              command=lambda _: self._stock_actualizar())
        self._stock_f_tipo.set("— Seleccioná un tipo —")
        self._stock_f_tipo.pack(side="left", padx=4, pady=12)

        ctk.CTkLabel(fbar, text="Estado:", font=("Arial", 11),
                     text_color=self.C_MUTED).pack(side="left", padx=(8, 2))
        self._stock_f_estado = ctk.CTkComboBox(fbar, values=["Todos"] + self.STOCK_ESTADOS,
                                                width=120, font=("Arial", 11),
                                                command=lambda _: self._stock_actualizar())
        self._stock_f_estado.set("Todos")
        self._stock_f_estado.pack(side="left", padx=4)

        ctk.CTkLabel(fbar, text="Ubic.:", font=("Arial", 11),
                     text_color=self.C_MUTED).pack(side="left", padx=(8, 2))
        self._stock_f_ubic = ctk.CTkComboBox(fbar,
                                              values=["Todas", "ESTANTE", "CAJON", "CAJA", "TALLER"],
                                              width=110, font=("Arial", 11),
                                              command=lambda _: self._stock_actualizar())
        self._stock_f_ubic.set("Todas")
        self._stock_f_ubic.pack(side="left", padx=4)

        ctk.CTkLabel(fbar, text="🔍", font=("Arial", 13),
                     text_color=self.C_MUTED).pack(side="left", padx=(10, 2))
        self._stock_f_buscar = ctk.CTkEntry(fbar, placeholder_text="Buscar...",
                                             width=200, font=("Arial", 11))
        self._stock_f_buscar.pack(side="left", padx=4)
        self._stock_buscar_after_id = None
        def _stock_buscar_debounce(_event=None):
            if self._stock_buscar_after_id:
                try: self.after_cancel(self._stock_buscar_after_id)
                except Exception: pass
            self._stock_buscar_after_id = self.after(300, self._stock_actualizar)
        self._stock_f_buscar.bind("<KeyRelease>", _stock_buscar_debounce)

        # Badge de stock bajo
        self._stock_lbl_bajo = ctk.CTkLabel(fbar, text="",
                                             font=("Arial", 10, "bold"),
                                             text_color="#e74c3c")
        self._stock_lbl_bajo.pack(side="right", padx=14)

        # ── Lista ─────────────────────────────────────────────────────────
        self._stock_scroll = ctk.CTkScrollableFrame(parent, fg_color="transparent",
                                                     scrollbar_button_color=self.C_RED)
        self._stock_scroll.pack(fill="both", expand=True, padx=8, pady=6)

        # Mostrar resumen por tipo al arrancar (no cargar items hasta que se seleccione)
        self._stock_lbl_loading = ctk.CTkLabel(
            self._stock_scroll,
            text="",
            font=("Arial", 14), text_color=self.C_MUTED)
        self._stock_lbl_loading.pack(pady=60)
        parent.after(80, self._stock_mostrar_resumen)

    def _stock_mostrar_resumen(self):
        """Muestra la pantalla de inicio con resumen por tipo."""
        if not hasattr(self, "_stock_scroll"):
            return
        try:
            if not self._stock_scroll.winfo_exists():
                return
        except Exception:
            return

        for w in self._stock_scroll.winfo_children():
            try: w.destroy()
            except Exception: pass

        conn = get_db_connection(); c = conn.cursor()
        mostrar_agotados = getattr(self, "_stock_mostrar_agotados", False)
        if mostrar_agotados:
            c.execute("""SELECT tipo, COUNT(*), SUM(cantidad)
                         FROM stock_items GROUP BY tipo ORDER BY tipo""")
        else:
            c.execute("""SELECT tipo, COUNT(*), SUM(cantidad)
                         FROM stock_items WHERE cantidad > 0
                         GROUP BY tipo ORDER BY tipo""")
        filas = c.fetchall()

        # Badge bajo stock
        c.execute("SELECT COUNT(*) FROM stock_items WHERE cantidad <= stock_minimo AND stock_minimo > 0")
        n_bajo = c.fetchone()[0]
        conn.close()

        if n_bajo > 0:
            self._stock_lbl_bajo.configure(text=f"⚠ {n_bajo} item(s) con stock bajo")
        else:
            self._stock_lbl_bajo.configure(text="")

        ctk.CTkLabel(self._stock_scroll,
                     text="Seleccioná un tipo para ver los items, o usá el buscador",
                     font=("Arial", 12), text_color=self.C_MUTED).pack(pady=(16, 10))

        if not filas:
            ctk.CTkLabel(self._stock_scroll,
                         text="📭  El stock está vacío.",
                         font=("Arial", 13), text_color=self.C_MUTED).pack(pady=20)
            return

        total_items = 0
        total_unidades = 0

        for tipo_nombre, cant_items, suma_unidades in filas:
            nombre = tipo_nombre or "Sin tipo"
            unidades = suma_unidades or 0
            total_items += cant_items
            total_unidades += unidades

            f = ctk.CTkFrame(self._stock_scroll, fg_color=self.C_CARD, corner_radius=6)
            f.pack(fill="x", pady=3, padx=4)

            ctk.CTkLabel(f, text=nombre,
                         font=("Arial", 12, "bold"),
                         text_color=self.C_GOLD, anchor="w").pack(side="left", padx=14, pady=10)

            ctk.CTkLabel(f,
                         text=f"{cant_items} item{'s' if cant_items != 1 else ''} · {unidades} unidad{'es' if unidades != 1 else ''}",
                         font=("Arial", 11), text_color=self.C_MUTED, anchor="e").pack(side="right", padx=14)

            ctk.CTkButton(f, text="Ver →", width=70, height=26,
                          font=("Arial", 10),
                          fg_color="#2c3e50", hover_color="#3d5166",
                          command=lambda t=nombre: self._stock_ir_tipo(t)).pack(side="right", padx=4)

        # Totalizador
        sep = ctk.CTkFrame(self._stock_scroll, fg_color="#2c3e50", height=2)
        sep.pack(fill="x", padx=4, pady=(8, 4))
        ctk.CTkLabel(self._stock_scroll,
                     text=f"Total: {total_items} items distintos · {total_unidades} unidades en stock",
                     font=("Arial", 11, "bold"), text_color=self.C_MUTED).pack(pady=(4, 16))

    def _stock_ir_tipo(self, tipo_nombre):
        """Selecciona el tipo en el filtro y activa la vista de items."""
        if hasattr(self, "_stock_f_tipo"):
            self._stock_f_tipo.set(tipo_nombre)
            self._stock_actualizar()

    def _stock_volver_resumen(self):
        """Vuelve a la pantalla de resumen por tipo."""
        if hasattr(self, "_stock_f_tipo"):
            self._stock_f_tipo.set("— Seleccioná un tipo —")
        if hasattr(self, "_stock_f_buscar"):
            self._stock_f_buscar.delete(0, "end")
        self._stock_mostrar_resumen()

    def _stock_actualizar(self):
        """Recarga la lista de items aplicando filtros."""
        if not hasattr(self, "_stock_scroll"):
            return
        # Guard: si el widget fue destruido (ej. al cambiar de solapa), no hacer nada
        try:
            if not self._stock_scroll.winfo_exists():
                return
        except Exception:
            return

        tipo    = self._stock_f_tipo.get()
        estado  = self._stock_f_estado.get()
        ubic    = self._stock_f_ubic.get()
        buscar  = self._stock_f_buscar.get().strip().lower()

        # Si no hay tipo seleccionado y no hay búsqueda → mostrar resumen
        if tipo == "— Seleccioná un tipo —" and not buscar:
            self._stock_mostrar_resumen()
            return

        conn = get_db_connection(); c = conn.cursor()

        query = "SELECT * FROM stock_items WHERE 1=1"
        params = []
        # "Todos" ahora solo aparece si el usuario lo escribe o viene de búsqueda
        if tipo not in ("— Seleccioná un tipo —", "Todos"):
            query += " AND tipo=?"; params.append(tipo)
        if estado != "Todos":
            query += " AND estado=?"; params.append(estado)
        if ubic != "Todas":
            query += " AND ubicacion=?"; params.append(ubic)

        # Ocultar agotados a menos que se pida explícitamente
        mostrar_agotados = getattr(self, "_stock_mostrar_agotados", False)
        if not mostrar_agotados:
            query += " AND cantidad > 0"

        # Filtro texto directamente en SQL — mucho más rápido con 100+ items
        if buscar:
            query += """ AND (descripcion LIKE ? OR marca LIKE ? OR modelo LIKE ?
                          OR tipo LIKE ? OR num_parte LIKE ? OR notas LIKE ?)"""
            like = f"%{buscar}%"
            params.extend([like, like, like, like, like, like])

        query += " ORDER BY tipo, descripcion"
        c.execute(query, params)
        items = c.fetchall()

        # Badge de bajo stock
        c.execute("SELECT COUNT(*) FROM stock_items WHERE cantidad <= stock_minimo AND stock_minimo > 0")
        n_bajo = c.fetchone()[0]
        conn.close()

        # Guard nuevamente antes de tocar widgets
        try:
            if not self._stock_scroll.winfo_exists():
                return
        except Exception:
            return

        if n_bajo > 0:
            self._stock_lbl_bajo.configure(text=f"⚠ {n_bajo} item(s) con stock bajo")
        else:
            self._stock_lbl_bajo.configure(text="")

        # Limpiar widgets existentes
        for w in self._stock_scroll.winfo_children():
            try:
                w.destroy()
            except Exception:
                pass

        # Boton volver al resumen
        f_nav = ctk.CTkFrame(self._stock_scroll, fg_color="transparent")
        f_nav.pack(fill="x", padx=4, pady=(4, 0))
        ctk.CTkButton(f_nav, text="<- Volver al resumen", width=160, height=26,
                      font=("Arial", 10),
                      fg_color="#2c3e50", hover_color="#3d5166",
                      command=self._stock_volver_resumen).pack(side="left")

        if not items:
            ctk.CTkLabel(self._stock_scroll,
                         text="Sin items en stock para estos filtros.",
                         font=("Arial", 13), text_color=self.C_MUTED).pack(pady=40)
            return

        # Mostrar cargando si hay muchos items
        if len(items) > 30:
            lbl_prog = ctk.CTkLabel(self._stock_scroll,
                                    text=f"⏳  Cargando {len(items)} items...",
                                    font=("Arial", 13), text_color=self.C_MUTED)
            lbl_prog.pack(pady=20)
            self._stock_scroll.update_idletasks()
            try:
                lbl_prog.destroy()
            except Exception:
                pass

        # Render en batches de 20 para no bloquear la UI en listas grandes
        self._stock_render_batch(items, 0)

    def _stock_render_batch(self, items, offset=0, batch=20,
                             _flat=None, _token=None):
        """
        Dibuja items en batches agrupados por tipo.
        _flat y _token son uso interno para continuaciones — no pasar desde afuera.
        """
        try:
            if not self._stock_scroll.winfo_exists():
                return
        except Exception:
            return

        # ── Primera llamada: construir lista plana y token ────────────────
        if offset == 0:
            from collections import OrderedDict
            self._stock_render_token = getattr(self, "_stock_render_token", 0) + 1
            _token = self._stock_render_token
            agrupado = OrderedDict()
            for row in items:
                tipo_item = row[2] or "Sin tipo"
                agrupado.setdefault(tipo_item, []).append(row)
            _flat = []
            for tipo_nombre, rows in agrupado.items():
                _flat.append(("__HEADER__", tipo_nombre, len(rows)))
                _flat.extend(rows)

        # Verificar que este batch sigue siendo válido
        if getattr(self, "_stock_render_token", 0) != _token:
            return

        lote = _flat[offset:offset + batch]
        for entry in lote:
            # Guard por cambio de solapa o nueva carga
            if getattr(self, "_stock_render_token", 0) != _token:
                return
            try:
                if not self._stock_scroll.winfo_exists():
                    return
            except Exception:
                return
            try:
                if isinstance(entry, tuple) and entry[0] == "__HEADER__":
                    _, tipo_nombre, cant = entry
                    self._stock_dibujar_header_tipo(self._stock_scroll, tipo_nombre, cant)
                else:
                    self._stock_dibujar_card(self._stock_scroll, entry)
            except Exception:
                pass

        siguiente = offset + batch
        if siguiente < len(_flat):
            # Capturar todo por valor en el closure
            self.after(10, lambda f=_flat, o=siguiente, b=batch, t=_token:
                       self._stock_render_batch(None, o, b, f, t))

    def _stock_render_batch_continuar(self, flat, offset, batch, token):
        """Delegado a _stock_render_batch para compatibilidad."""
        self._stock_render_batch(None, offset, batch, flat, token)

    def _stock_dibujar_header_tipo(self, parent, tipo_nombre, cantidad):
        """Dibuja un separador visual de grupo por tipo."""
        f = ctk.CTkFrame(parent, fg_color="#1a2535", corner_radius=6)
        f.pack(fill="x", pady=(10, 2), padx=2)
        ctk.CTkLabel(f, text=f"  📂  {tipo_nombre.upper()}",
                     font=("Arial", 12, "bold"),
                     text_color="#5dade2", anchor="w").pack(side="left", padx=12, pady=6)
        ctk.CTkLabel(f, text=f"{cantidad} item{'s' if cantidad != 1 else ''}  ",
                     font=("Arial", 10), text_color="#888888",
                     anchor="e").pack(side="right", padx=12, pady=6)

    def _stock_dibujar_card(self, parent, row):
        """Dibuja una card de item de stock."""
        (item_id, descripcion, tipo, marca, modelo, num_parte, num_serie,
         ubicacion, estante, posicion, cajon, caja_num, estado, cantidad,
         stock_minimo, notas, fecha_ingreso, usuario_ingreso) = row

        # Color de fondo según estado
        color_card = {"Nuevo": "#1a2e1a", "Funciona": "#1e1e2a",
                      "Roto":  "#2e1a1a", "Probar":  "#2a2510"}.get(estado, "#1e1e2a")
        color_estado = {"Nuevo": "#27ae60", "Funciona": "#3498db",
                        "Roto":  "#e74c3c", "Probar":   "#f39c12"}.get(estado, "#888")

        # Badge de bajo stock
        bajo = (stock_minimo > 0 and cantidad <= stock_minimo)

        card = ctk.CTkFrame(parent, fg_color=color_card, corner_radius=8)
        card.pack(fill="x", pady=3, padx=2)

        # ── Fila superior ─────────────────────────────────────────────────
        f_top = ctk.CTkFrame(card, fg_color="transparent")
        f_top.pack(fill="x", padx=12, pady=(8, 2))

        # Descripción
        ctk.CTkLabel(f_top, text=descripcion, font=("Arial", 13, "bold"),
                     text_color=self.C_GOLD, anchor="w").pack(side="left")

        if bajo:
            ctk.CTkLabel(f_top, text="⚠ STOCK BAJO", font=("Arial", 9, "bold"),
                         text_color="#e74c3c").pack(side="left", padx=8)

        # Badge estado
        ctk.CTkLabel(f_top, text=f"  {estado}  ", font=("Arial", 10, "bold"),
                     fg_color=color_estado, text_color="white",
                     corner_radius=4).pack(side="right")

        # Cantidad
        ctk.CTkLabel(f_top, text=f"✕{cantidad}", font=("Arial", 14, "bold"),
                     text_color=self.C_GOLD_L).pack(side="right", padx=10)

        # ── Fila de datos ─────────────────────────────────────────────────
        f_datos = ctk.CTkFrame(card, fg_color="transparent")
        f_datos.pack(fill="x", padx=12, pady=2)

        campos = []
        if tipo:       campos.append(("TIPO",    tipo))
        if marca:      campos.append(("MARCA",   marca))
        if modelo:     campos.append(("MODELO",  modelo))
        if num_parte:  campos.append(("Nº PARTE", num_parte))
        if num_serie:  campos.append(("Nº SERIE", num_serie))

        # Ubicación
        if ubicacion == "ESTANTE":
            loc = f"Est.{estante} Pos.{posicion}" if posicion else f"Est.{estante}"
        elif ubicacion == "CAJON":
            loc = f"Cajón {cajon}"
        elif ubicacion == "CAJA":
            loc = f"Caja #{caja_num}"
        else:
            loc = ubicacion
        campos.append(("UBICACIÓN", loc))

        if stock_minimo > 0:
            campos.append(("STOCK MÍN.", str(stock_minimo)))
        if fecha_ingreso:
            campos.append(("INGRESO", fecha_ingreso))

        for etiq, val in campos:
            fi = ctk.CTkFrame(f_datos, fg_color="transparent")
            fi.pack(side="left", padx=(0, 14))
            ctk.CTkLabel(fi, text=etiq, font=("Arial", 9),
                         text_color="#666").pack(anchor="w")
            ctk.CTkLabel(fi, text=str(val), font=("Arial", 10),
                         anchor="w").pack(anchor="w")

        # Notas
        if notas:
            ctk.CTkLabel(card, text=f"  📝  {notas}", font=("Arial", 10),
                         text_color=self.C_MUTED, anchor="w").pack(anchor="w", padx=12, pady=(0, 4))

        # ── Separador y botones ───────────────────────────────────────────
        ctk.CTkFrame(card, height=1, fg_color="#333").pack(fill="x", padx=10, pady=(3, 0))

        f_btns = ctk.CTkFrame(card, fg_color="transparent")
        f_btns.pack(fill="x", padx=10, pady=(5, 8))

        ctk.CTkButton(f_btns, text="✏  Editar", width=100, height=28,
                      font=("Arial", 10),
                      fg_color="#2980b9", hover_color="#1a6fa8",
                      command=lambda i=item_id: self._stock_popup_item(i)).pack(side="left", padx=(0, 5))

        if cantidad > 0:
            ctk.CTkButton(f_btns, text="📤  Egreso", width=100, height=28,
                          font=("Arial", 10),
                          fg_color="#e67e22", hover_color="#cf6d17",
                          command=lambda i=item_id, d=descripcion: self._stock_popup_movimiento(i, d, "EGRESO")).pack(side="left", padx=(0, 5))
        else:
            ctk.CTkLabel(f_btns, text="⊘ Sin stock", font=("Arial", 10, "bold"),
                         text_color="#555555", width=100).pack(side="left", padx=(0, 5))

        ctk.CTkButton(f_btns, text="📥  Ingreso", width=100, height=28,
                      font=("Arial", 10),
                      fg_color="#27ae60", hover_color="#1e8449",
                      command=lambda i=item_id, d=descripcion: self._stock_popup_movimiento(i, d, "INGRESO")).pack(side="left", padx=(0, 5))

        ctk.CTkButton(f_btns, text="📜  Historial", width=105, height=28,
                      font=("Arial", 10),
                      fg_color="#7d3c98", hover_color="#6c3483",
                      command=lambda i=item_id, d=descripcion: self._stock_popup_historial_item(i, d)).pack(side="left", padx=(0, 5))

        ctk.CTkButton(f_btns, text="🗑", width=36, height=28,
                      font=("Arial", 10),
                      fg_color="#7b241c", hover_color="#922b21",
                      command=lambda i=item_id, d=descripcion: self._stock_eliminar(i, d)).pack(side="left")

    def _stock_popup_item(self, item_id=None):
        """Popup para agregar o editar un item de stock."""
        popup = ctk.CTkToplevel(self)
        popup.title("Agregar Item" if item_id is None else "Editar Item")
        popup.geometry("620x680")
        popup.grab_set()
        popup.bind('<Escape>', lambda e: popup.destroy())
        popup.configure(fg_color=self.C_BG)

        ctk.CTkLabel(popup,
                     text="➕  Nuevo Repuesto" if item_id is None else "✏  Editar Repuesto",
                     font=("Arial", 15, "bold"), text_color=self.C_GOLD).pack(pady=(14, 8))

        frm = ctk.CTkScrollableFrame(popup, fg_color="transparent")
        frm.pack(fill="both", expand=True, padx=16, pady=4)

        def campo(lbl, widget_fn, **kw):
            ctk.CTkLabel(frm, text=lbl, font=("Arial", 11), anchor="w").pack(anchor="w", pady=(6, 1))
            w = widget_fn(frm, **kw)
            w.pack(fill="x")
            return w

        e_desc  = campo("Descripción *", ctk.CTkEntry, placeholder_text="Ej: Pantalla iDeck IGT")
        _tipos_cat = self._stock_get_catalogo("tipo") or self.STOCK_TIPOS
        _marcas_cat = self._stock_get_catalogo("marca")
        ctk.CTkLabel(frm, text="Tipo *", font=("Arial", 11), anchor="w").pack(anchor="w", pady=(6, 1))
        cb_tipo = ctk.CTkComboBox(frm, values=_tipos_cat, width=400)
        cb_tipo.set("")
        cb_tipo.pack(fill="x")
        e_marca = campo("Marca", ctk.CTkEntry, placeholder_text="Ej: IGT")
        e_mod   = campo("Modelo / Compatibilidad", ctk.CTkEntry, placeholder_text="Ej: Curve / AXXIS")
        e_parte = campo("Nº de Parte", ctk.CTkEntry, placeholder_text="")
        e_serie = campo("Nº de Serie", ctk.CTkEntry, placeholder_text="")

        ctk.CTkLabel(frm, text="Ubicación", font=("Arial", 11), anchor="w").pack(anchor="w", pady=(6, 1))
        f_ubic = ctk.CTkFrame(frm, fg_color="transparent")
        f_ubic.pack(fill="x")
        cb_ubic = ctk.CTkComboBox(f_ubic, values=self.STOCK_UBICACIONES, width=130,
                                   command=lambda v: _toggle_ubic(v))
        cb_ubic.set("ESTANTE"); cb_ubic.pack(side="left")

        f_ubic_det = ctk.CTkFrame(f_ubic, fg_color="transparent")
        f_ubic_det.pack(side="left", padx=10)

        e_estante = ctk.CTkEntry(f_ubic_det, placeholder_text="Estante Nº", width=90)
        e_pos     = ctk.CTkEntry(f_ubic_det, placeholder_text="Posición (A/B...)", width=110)
        e_cajon   = ctk.CTkEntry(f_ubic_det, placeholder_text="Cajón Nº", width=90)
        e_caja    = ctk.CTkEntry(f_ubic_det, placeholder_text="Caja Nº", width=90)

        def _toggle_ubic(val):
            for w in f_ubic_det.winfo_children(): w.pack_forget()
            if val == "ESTANTE":
                e_estante.pack(side="left", padx=2); e_pos.pack(side="left", padx=2)
            elif val == "CAJON":
                e_cajon.pack(side="left", padx=2)
            elif val == "CAJA":
                e_caja.pack(side="left", padx=2)
        _toggle_ubic("ESTANTE")

        cb_estado = campo("Estado", ctk.CTkComboBox, values=self.STOCK_ESTADOS, width=200)
        cb_estado.set("Nuevo")

        e_cant    = campo("Cantidad", ctk.CTkEntry, placeholder_text="1")
        e_minimo  = campo("Stock mínimo (alerta)", ctk.CTkEntry, placeholder_text="0 = sin alerta")
        e_notas   = campo("Notas / Observaciones", ctk.CTkEntry, placeholder_text="")

        # Si es edición, pre-cargar datos
        if item_id:
            conn = get_db_connection(); c2 = conn.cursor()
            c2.execute("SELECT * FROM stock_items WHERE id=?", (item_id,))
            row = c2.fetchone(); conn.close()
            if row:
                (_, desc, tipo_, marca_, mod_, parte_, serie_, ubi_, est_, pos_,
                 caj_, caja_, est_str, cant_, min_, notas_, _, _) = row
                e_desc.insert(0, desc or "")
                cb_tipo.set(tipo_ or (_tipos_cat[0] if _tipos_cat else ""))
                e_marca.insert(0, marca_ or "")
                e_mod.insert(0, mod_ or "")
                e_parte.insert(0, parte_ or "")
                e_serie.insert(0, serie_ or "")
                cb_ubic.set(ubi_ or "ESTANTE"); _toggle_ubic(ubi_ or "ESTANTE")
                e_estante.insert(0, str(est_ or ""))
                e_pos.insert(0, pos_ or "")
                e_cajon.insert(0, str(caj_ or ""))
                e_caja.insert(0, str(caja_ or ""))
                cb_estado.set(est_str or "Nuevo")
                e_cant.insert(0, str(cant_ or 1))
                e_minimo.insert(0, str(min_ or 0))
                e_notas.insert(0, notas_ or "")

        def _guardar():
            desc = e_desc.get().strip()
            if not desc:
                messagebox.showwarning("Campo requerido", "La descripción es obligatoria.", parent=popup)
                return
            tipo_sel = cb_tipo.get().strip()
            if not tipo_sel or tipo_sel not in (_tipos_cat or []):
                messagebox.showwarning("Campo requerido", "El tipo es obligatorio. Seleccioná uno de la lista.", parent=popup)
                return
            try:
                cant = int(e_cant.get().strip() or "1")
                mini = int(e_minimo.get().strip() or "0")
            except ValueError:
                messagebox.showwarning("Error", "Cantidad y stock mínimo deben ser números.", parent=popup)
                return

            ubi = cb_ubic.get()
            est_n = int(e_estante.get().strip() or "0") if ubi == "ESTANTE" else 0
            pos   = e_pos.get().strip().upper() if ubi == "ESTANTE" else ""
            caj_n = int(e_cajon.get().strip() or "0") if ubi == "CAJON" else 0
            cja_n = int(e_caja.get().strip() or "0") if ubi == "CAJA" else 0

            fecha = datetime.now().strftime("%d/%m/%Y")
            conn = get_db_connection(); c2 = conn.cursor()

            if item_id is None:
                c2.execute("""INSERT INTO stock_items
                    (descripcion,tipo,marca,modelo,num_parte,num_serie,
                     ubicacion,estante,posicion,cajon,caja_num,estado,
                     cantidad,stock_minimo,notas,fecha_ingreso,usuario_ingreso)
                    VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)""",
                    (desc, cb_tipo.get(), e_marca.get().strip(), e_mod.get().strip(),
                     e_parte.get().strip(), e_serie.get().strip(),
                     ubi, est_n, pos, caj_n, cja_n,
                     cb_estado.get(), cant, mini,
                     e_notas.get().strip(), fecha, self.usuario_actual))

                new_id = c2.lastrowid
                c2.execute("""INSERT INTO stock_movimientos
                    (item_id,tipo,cantidad_cambio,cantidad_resultante,motivo,tecnico,fecha)
                    VALUES (?,?,?,?,?,?,?)""",
                    (new_id, "INGRESO", cant, cant, "Carga inicial", self.usuario_actual, fecha))
            else:
                c2.execute("""UPDATE stock_items SET
                    descripcion=?,tipo=?,marca=?,modelo=?,num_parte=?,num_serie=?,
                    ubicacion=?,estante=?,posicion=?,cajon=?,caja_num=?,estado=?,
                    cantidad=?,stock_minimo=?,notas=?
                    WHERE id=?""",
                    (desc, cb_tipo.get(), e_marca.get().strip(), e_mod.get().strip(),
                     e_parte.get().strip(), e_serie.get().strip(),
                     ubi, est_n, pos, caj_n, cja_n,
                     cb_estado.get(), cant, mini,
                     e_notas.get().strip(), item_id))

            conn.commit(); conn.close()
            popup.destroy()
            self._stock_actualizar()

        ctk.CTkButton(popup, text="💾  Guardar", height=38,
                      font=("Arial", 12, "bold"),
                      fg_color="#27ae60", hover_color="#1e8449",
                      command=_guardar).pack(pady=12, padx=20, fill="x")

    def _stock_popup_movimiento(self, item_id, descripcion, tipo_mov):
        """Popup para registrar egreso o ingreso de stock."""
        popup = ctk.CTkToplevel(self)
        popup.title(f"{'📤 Egreso' if tipo_mov=='EGRESO' else '📥 Ingreso'}: {descripcion}")
        popup.geometry("500x490")
        popup.resizable(False, False)
        popup.grab_set()
        popup.bind('<Escape>', lambda e: popup.destroy())
        popup.configure(fg_color=self.C_BG)
        x = (popup.winfo_screenwidth()  - 500) // 2
        y = (popup.winfo_screenheight() - 490) // 2
        popup.geometry(f"500x490+{x}+{y}")

        color = "#e67e22" if tipo_mov == "EGRESO" else "#27ae60"
        ctk.CTkLabel(popup,
                     text=f"{'📤  Registrar Egreso' if tipo_mov=='EGRESO' else '📥  Registrar Ingreso'}",
                     font=("Arial", 14, "bold"), text_color=color).pack(pady=(14, 2))
        ctk.CTkLabel(popup, text=descripcion,
                     font=("Arial", 12), text_color=self.C_GOLD).pack()

        # Stock actual
        conn = get_db_connection(); c2 = conn.cursor()
        c2.execute("SELECT cantidad FROM stock_items WHERE id=?", (item_id,))
        cant_actual = c2.fetchone()[0]; conn.close()

        ctk.CTkLabel(popup, text=f"Stock actual: {cant_actual}",
                     font=("Arial", 11), text_color=self.C_MUTED).pack(pady=(2, 8))

        frm = ctk.CTkFrame(popup, fg_color="transparent")
        frm.pack(padx=20, fill="x")

        # ── Cantidad ──────────────────────────────────────────────────────
        ctk.CTkLabel(frm, text="Cantidad *:", font=("Arial", 11), anchor="w").pack(anchor="w")
        e_cant = ctk.CTkEntry(frm, placeholder_text="1", width=100)
        e_cant.insert(0, "1"); e_cant.pack(anchor="w", pady=(2, 8))

        # ── Motivo ────────────────────────────────────────────────────────
        ctk.CTkLabel(frm, text="Motivo *:", font=("Arial", 11), anchor="w").pack(anchor="w")
        e_motivo = ctk.CTkEntry(frm, placeholder_text="Ej: Colocado en maq. 22300393", width=440)
        e_motivo.pack(fill="x", pady=(2, 8))

        # ── UID con autocomplete ──────────────────────────────────────────
        uid_lbl = "UID máquina *:" if tipo_mov == "EGRESO" else "UID máquina (opcional):"
        ctk.CTkLabel(frm, text=uid_lbl, font=("Arial", 11), anchor="w").pack(anchor="w")

        f_uid = ctk.CTkFrame(frm, fg_color="transparent")
        f_uid.pack(fill="x", pady=(2, 0))
        e_uid = ctk.CTkEntry(f_uid, placeholder_text="Ej: 22300393", width=220)
        e_uid.pack(side="left")

        # Dropdown autocomplete dentro del popup
        _sug_ref = [None]

        def _cerrar_sug():
            if _sug_ref[0]:
                try: _sug_ref[0].destroy()
                except: pass
                _sug_ref[0] = None

        def _uid_keyrelease(event):
            _cerrar_sug()
            busq = e_uid.get().strip()
            if len(busq) < 2: return
            sugs = [u for u in self.lista_uids_maestro if busq in u][:8]
            if not sugs: return
            # Posicionar relativo al popup
            rx = e_uid.winfo_rootx() - popup.winfo_rootx()
            ry = e_uid.winfo_rooty() - popup.winfo_rooty() + e_uid.winfo_height() + 2
            frm_s = ctk.CTkFrame(popup, fg_color="#2b2b2b",
                                  border_width=2, border_color="#3498db", corner_radius=4)
            frm_s.place(x=rx, y=ry, width=240)
            for s in sugs:
                ctk.CTkButton(frm_s, text=f"🎰  {s}", anchor="w",
                              fg_color="transparent", hover_color="#3498db",
                              height=28, font=("Arial", 11),
                              command=lambda v=s: _uid_sel(v)).pack(fill="x", padx=2, pady=1)
            _sug_ref[0] = frm_s

        def _uid_sel(val):
            e_uid.delete(0, "end"); e_uid.insert(0, val)
            _cerrar_sug()

        e_uid.bind("<KeyRelease>", _uid_keyrelease)
        e_uid.bind("<FocusOut>", lambda _: popup.after(200, _cerrar_sug))

        # ── Técnico ───────────────────────────────────────────────────────
        ctk.CTkLabel(frm, text="Técnico *:", font=("Arial", 11), anchor="w").pack(anchor="w", pady=(10, 0))
        tecnicos = [t[0] for t in self._obtener_tecnicos()] or [self.usuario_actual]
        cb_tec = ctk.CTkComboBox(frm, values=tecnicos, width=280)
        cb_tec.set(self.usuario_actual if self.usuario_actual in tecnicos else tecnicos[0])
        cb_tec.pack(anchor="w", pady=(2, 8))

        # ── Notas adicionales ─────────────────────────────────────────────
        ctk.CTkLabel(frm, text="Notas (opcional):", font=("Arial", 11), anchor="w").pack(anchor="w")
        e_notas = ctk.CTkEntry(frm, placeholder_text="", width=440)
        e_notas.pack(fill="x", pady=(2, 0))

        # ── Confirmar ─────────────────────────────────────────────────────
        def _confirmar():
            _cerrar_sug()
            # Validar cantidad
            try:
                cant = int(e_cant.get().strip() or "1")
                if cant <= 0: raise ValueError
            except ValueError:
                messagebox.showwarning("Error", "La cantidad debe ser un número positivo.", parent=popup)
                return

            # Validar motivo
            if not e_motivo.get().strip():
                messagebox.showwarning("Campo requerido", "El motivo es obligatorio.", parent=popup)
                return

            # Validar UID en egreso
            uid_val = e_uid.get().strip()
            if tipo_mov == "EGRESO" and not uid_val:
                messagebox.showwarning("Campo requerido",
                                       "El UID de la máquina es obligatorio para registrar un egreso.",
                                       parent=popup)
                return

            conn2 = get_db_connection(); c3 = conn2.cursor()
            c3.execute("SELECT cantidad FROM stock_items WHERE id=?", (item_id,))
            actual = c3.fetchone()[0]

            if tipo_mov == "EGRESO" and cant > actual:
                messagebox.showwarning("Sin stock",
                                       f"Stock insuficiente. Disponible: {actual}.",
                                       parent=popup)
                conn2.close(); return

            nuevo = actual - cant if tipo_mov == "EGRESO" else actual + cant
            c3.execute("UPDATE stock_items SET cantidad=? WHERE id=?", (nuevo, item_id))
            fecha = datetime.now().strftime("%d/%m/%Y %H:%M")
            c3.execute("""INSERT INTO stock_movimientos
                (item_id,tipo,cantidad_cambio,cantidad_resultante,motivo,
                 referencia_tipo,uid_maquina,tecnico,fecha,notas)
                VALUES (?,?,?,?,?,?,?,?,?,?)""",
                (item_id, tipo_mov, cant if tipo_mov=="INGRESO" else -cant,
                 nuevo, e_motivo.get().strip(),
                 "MANUAL", uid_val, cb_tec.get(), fecha,
                 e_notas.get().strip()))

            # Punto 2: si el egreso deja el stock en 0,
            # buscar si hay un pedido vinculado y marcarlo como Instalado
            if tipo_mov == "EGRESO" and nuevo == 0:
                c3.execute("""SELECT id, descripcion FROM pedidos_repuestos
                              WHERE stock_item_id=? AND estado NOT IN ('Instalado','Rechazado')""",
                           (item_id,))
                ped_row = c3.fetchone()
                if ped_row:
                    ped_id, ped_desc = ped_row
                    c3.execute("""UPDATE pedidos_repuestos
                                  SET estado='Instalado', uids_maquinas=?
                                  WHERE id=?""",
                               (uid_val or "—", ped_id))
                    c3.execute("""INSERT INTO pedidos_historial
                        (pedido_id, estado_anterior, estado_nuevo, usuario, fecha, notas)
                        VALUES (?,?,?,?,?,?)""",
                        (ped_id, "Recibido", "Instalado", cb_tec.get(), fecha,
                         f"Stock agotado — marcado Instalado automáticamente. UID: {uid_val or '—'}"))

            conn2.commit(); conn2.close()
            popup.destroy()
            self._stock_actualizar()
            self.after(100, self._status_tick)

        ctk.CTkButton(popup,
                      text=f"{'📤  Confirmar Egreso' if tipo_mov=='EGRESO' else '📥  Confirmar Ingreso'}",
                      height=42, font=("Arial", 12, "bold"),
                      fg_color=color, hover_color="#d35400" if tipo_mov=="EGRESO" else "#1e8449",
                      command=_confirmar).pack(pady=14, padx=20, fill="x", side="bottom")

    def _stock_popup_historial_item(self, item_id, descripcion):
        """Popup con el historial de movimientos de un item."""
        popup = ctk.CTkToplevel(self)
        popup.title(f"Historial: {descripcion}")
        popup.geometry("700x500")
        popup.grab_set()
        popup.bind('<Escape>', lambda e: popup.destroy())
        popup.configure(fg_color=self.C_BG)

        ctk.CTkLabel(popup, text=f"📜  Historial — {descripcion}",
                     font=("Arial", 13, "bold"), text_color=self.C_GOLD).pack(pady=12)

        scr = ctk.CTkScrollableFrame(popup, fg_color="transparent")
        scr.pack(fill="both", expand=True, padx=12, pady=8)

        conn = get_db_connection(); c2 = conn.cursor()
        c2.execute("""SELECT tipo,cantidad_cambio,cantidad_resultante,motivo,
                             referencia_tipo,uid_maquina,tecnico,fecha,notas
                      FROM stock_movimientos WHERE item_id=? ORDER BY id DESC""", (item_id,))
        movs = c2.fetchall(); conn.close()

        if not movs:
            ctk.CTkLabel(scr, text="Sin movimientos registrados.",
                         font=("Arial", 12), text_color=self.C_MUTED).pack(pady=30)
            return

        for tipo, cant, resultado, motivo, ref_tipo, uid_maq, tec, fecha, notas in movs:
            color = "#27ae60" if tipo == "INGRESO" else ("#e74c3c" if tipo == "EGRESO" else "#3498db")
            f = ctk.CTkFrame(scr, fg_color=self.C_CARD, corner_radius=6)
            f.pack(fill="x", pady=2, padx=2)
            f_top = ctk.CTkFrame(f, fg_color="transparent")
            f_top.pack(fill="x", padx=10, pady=(6, 2))
            ctk.CTkLabel(f_top, text=tipo, font=("Arial", 11, "bold"),
                         text_color=color, width=80, anchor="w").pack(side="left")
            signo = "+" if tipo == "INGRESO" else ""
            ctk.CTkLabel(f_top, text=f"{signo}{cant}  →  {resultado} en stock",
                         font=("Arial", 11), text_color=self.C_TEXT).pack(side="left", padx=8)
            ctk.CTkLabel(f_top, text=fecha or "",
                         font=("Arial", 10), text_color=self.C_MUTED).pack(side="right")

            f_det = ctk.CTkFrame(f, fg_color="transparent")
            f_det.pack(fill="x", padx=10, pady=(0, 6))
            info = []
            if motivo:   info.append(f"📌 {motivo}")
            if uid_maq:  info.append(f"🎰 Maq: {uid_maq}")
            if tec:      info.append(f"👷 {tec}")
            if ref_tipo and ref_tipo != "MANUAL": info.append(f"[{ref_tipo}]")
            ctk.CTkLabel(f_det, text="   ".join(info), font=("Arial", 10),
                         text_color=self.C_MUTED, anchor="w").pack(anchor="w")

    def _stock_ver_historial_global(self):
        """Popup con el historial global de movimientos."""
        popup = ctk.CTkToplevel(self)
        popup.title("Historial Global de Movimientos")
        popup.geometry("820x580")
        popup.grab_set()
        popup.bind('<Escape>', lambda e: popup.destroy())
        popup.configure(fg_color=self.C_BG)

        ctk.CTkLabel(popup, text="📋  Historial Global de Movimientos",
                     font=("Arial", 14, "bold"), text_color=self.C_GOLD).pack(pady=12)

        scr = ctk.CTkScrollableFrame(popup, fg_color="transparent")
        scr.pack(fill="both", expand=True, padx=12, pady=8)

        conn = get_db_connection(); c2 = conn.cursor()
        c2.execute("""SELECT m.tipo, m.cantidad_cambio, m.cantidad_resultante,
                             m.motivo, m.uid_maquina, m.tecnico, m.fecha,
                             s.descripcion, s.tipo
                      FROM stock_movimientos m
                      JOIN stock_items s ON s.id = m.item_id
                      ORDER BY m.id DESC LIMIT 200""")
        movs = c2.fetchall(); conn.close()

        if not movs:
            ctk.CTkLabel(scr, text="Sin movimientos registrados.",
                         font=("Arial", 12), text_color=self.C_MUTED).pack(pady=30)
            return

        for tipo, cant, resultado, motivo, uid_maq, tec, fecha, desc, item_tipo in movs:
            color = "#27ae60" if tipo == "INGRESO" else ("#e74c3c" if tipo == "EGRESO" else "#3498db")
            f = ctk.CTkFrame(scr, fg_color=self.C_CARD, corner_radius=6)
            f.pack(fill="x", pady=2)
            f_top = ctk.CTkFrame(f, fg_color="transparent")
            f_top.pack(fill="x", padx=10, pady=(6, 2))
            ctk.CTkLabel(f_top, text=tipo, font=("Arial", 10, "bold"),
                         text_color=color, width=75, anchor="w").pack(side="left")
            signo = "+" if tipo == "INGRESO" else ""
            ctk.CTkLabel(f_top, text=f"{signo}{cant}", font=("Arial", 11, "bold"),
                         text_color=color, width=40, anchor="w").pack(side="left")
            ctk.CTkLabel(f_top, text=desc, font=("Arial", 11),
                         text_color=self.C_GOLD, anchor="w").pack(side="left", padx=4)
            ctk.CTkLabel(f_top, text=fecha or "",
                         font=("Arial", 10), text_color=self.C_MUTED).pack(side="right")

            f_det = ctk.CTkFrame(f, fg_color="transparent")
            f_det.pack(fill="x", padx=10, pady=(0, 5))
            info = []
            if motivo:  info.append(f"📌 {motivo}")
            if uid_maq: info.append(f"🎰 {uid_maq}")
            if tec:     info.append(f"👷 {tec}")
            ctk.CTkLabel(f_det, text="   ".join(info), font=("Arial", 10),
                         text_color=self.C_MUTED, anchor="w").pack(anchor="w")

    def _stock_eliminar(self, item_id, descripcion):
        """Elimina un item de stock con confirmación."""
        if not messagebox.askyesno("Confirmar",
                                   f"¿Eliminar '{descripcion}' del stock?\n"
                                   "Se borrará también su historial de movimientos.",
                                   icon="warning"):
            return
        conn = get_db_connection(); c2 = conn.cursor()
        c2.execute("DELETE FROM stock_movimientos WHERE item_id=?", (item_id,))
        c2.execute("DELETE FROM stock_items WHERE id=?", (item_id,))
        conn.commit(); conn.close()
        self._stock_actualizar()

    def _stock_importar_excel(self):
        """Importa items desde el Excel de inventario original."""
        from tkinter import filedialog
        try:
            import openpyxl
        except ImportError:
            messagebox.showerror("Módulo faltante",
                                 "Se necesita openpyxl:\n\npip install openpyxl",
                                 parent=self)
            return

        ruta = filedialog.askopenfilename(
            title="Seleccionar Excel de Inventario",
            filetypes=[("Excel", "*.xlsx *.xls"), ("Todos", "*.*")])
        if not ruta:
            return

        try:
            wb = openpyxl.load_workbook(ruta, data_only=True)
            ws = wb.active

            conn = get_db_connection(); c2 = conn.cursor()
            importados = 0
            fecha = datetime.now().strftime("%d/%m/%Y")

            for row in ws.iter_rows(min_row=2, values_only=True):
                # Formato del Excel: descripcion, marca, modelo, num_parte,
                #                   estante, posicion, estado, ?, cantidad, notas, fecha
                if not row[0]:
                    continue
                desc    = str(row[0]).strip()
                marca   = str(row[1] or "").strip()
                modelo  = str(row[2] or "").strip()
                parte   = str(row[3] or "").strip()
                estante = int(row[4]) if row[4] and str(row[4]).isdigit() else 0
                pos     = str(row[5] or "").strip()
                estado  = str(row[6] or "Nuevo").strip()
                cant    = int(row[8]) if row[8] and str(row[8]).strip().isdigit() else 1
                notas   = str(row[9] or "").strip()

                estado_mapeado = estado if estado in self.STOCK_ESTADOS else "Nuevo"

                c2.execute("""INSERT INTO stock_items
                    (descripcion,marca,modelo,num_parte,ubicacion,estante,posicion,
                     estado,cantidad,notas,fecha_ingreso,usuario_ingreso)
                    VALUES (?,?,?,?,?,?,?,?,?,?,?,?)""",
                    (desc, marca, modelo, parte, "ESTANTE", estante, pos,
                     estado_mapeado, cant, notas, fecha, self.usuario_actual))
                new_id = c2.lastrowid
                c2.execute("""INSERT INTO stock_movimientos
                    (item_id,tipo,cantidad_cambio,cantidad_resultante,motivo,tecnico,fecha)
                    VALUES (?,?,?,?,?,?,?)""",
                    (new_id, "INGRESO", cant, cant, "Importado desde Excel", self.usuario_actual, fecha))
                importados += 1

            conn.commit(); conn.close()
            messagebox.showinfo("Importación completa",
                                f"✅  Se importaron {importados} items correctamente.")
            self._stock_actualizar()

        except Exception as e:
            messagebox.showerror("Error al importar", str(e))

    # ══════════════════════════════════════════════════════════════════════
    # FIN MÓDULO STOCK
    # ══════════════════════════════════════════════════════════════════════

    def _hist_popup_stock_fs(self, fs_id, uid):
        """Popup que muestra los movimientos de stock vinculados a una FS."""
        conn = get_db_connection(); c = conn.cursor()
        c.execute("""SELECT m.tipo, m.cantidad_cambio, m.cantidad_resultante,
                            m.motivo, m.fecha, m.tecnico,
                            s.descripcion, s.marca, s.modelo
                     FROM stock_movimientos m
                     JOIN stock_items s ON s.id = m.item_id
                     WHERE m.referencia_tipo='FS' AND m.referencia_id=?
                     ORDER BY m.id""", (fs_id,))
        movs = c.fetchall()
        # También buscar egresosdvueltos (INGRESO por eliminación de repuesto)
        conn.close()
        self._hist_popup_stock_mostrar(movs, f"Stock vinculado a FS — {uid}")

    def _hist_popup_stock_informe(self, uid, fecha):
        """Popup que muestra los movimientos de stock vinculados a un informe (por UID y fecha aproximada)."""
        # Buscar movimientos del mismo día para ese UID
        fecha_corta = fecha[:10] if fecha else ""
        conn = get_db_connection(); c = conn.cursor()
        c.execute("""SELECT m.tipo, m.cantidad_cambio, m.cantidad_resultante,
                            m.motivo, m.fecha, m.tecnico,
                            s.descripcion, s.marca, s.modelo
                     FROM stock_movimientos m
                     JOIN stock_items s ON s.id = m.item_id
                     WHERE m.uid_maquina=?
                       AND m.referencia_tipo IN ('INFORME','MANUAL')
                       AND substr(m.fecha,1,10) = substr(?,1,10)
                     ORDER BY m.id""", (uid, fecha_corta))
        movs = c.fetchall()
        conn.close()
        self._hist_popup_stock_mostrar(movs, f"Stock vinculado al informe — {uid} ({fecha_corta})")

    def _hist_popup_stock_mostrar(self, movs, titulo):
        """Muestra el popup con la lista de movimientos de stock."""
        popup = ctk.CTkToplevel(self)
        popup.title("📦 Detalle de Stock")
        popup.geometry("620x480")
        popup.grab_set()
        popup.bind('<Escape>', lambda e: popup.destroy())
        popup.configure(fg_color=self.C_BG)
        x = (popup.winfo_screenwidth()  - 620) // 2
        y = (popup.winfo_screenheight() - 480) // 2
        popup.geometry(f"620x480+{x}+{y}")

        ctk.CTkLabel(popup, text=f"📦  {titulo}",
                     font=("Arial", 12, "bold"), text_color=self.C_GOLD,
                     wraplength=580).pack(pady=(14, 8), padx=16)

        if not movs:
            ctk.CTkLabel(popup,
                         text="Sin movimientos de stock registrados para este registro.\n\n"
                              "Esto puede ocurrir si el repuesto se cargó antes de que\n"
                              "el sistema de stock estuviera activo.",
                         font=("Arial", 11), text_color=self.C_MUTED,
                         justify="center").pack(pady=40)
            ctk.CTkButton(popup, text="Cerrar", command=popup.destroy,
                          width=120).pack()
            return

        scr = ctk.CTkScrollableFrame(popup, fg_color="transparent")
        scr.pack(fill="both", expand=True, padx=12, pady=4)

        for tipo, cant, resultado, motivo, fecha, tec, desc, marca, modelo in movs:
            color = "#27ae60" if tipo == "INGRESO" else "#e74c3c"
            signo = "+" if tipo == "INGRESO" else ""
            f = ctk.CTkFrame(scr, fg_color=self.C_CARD, corner_radius=6)
            f.pack(fill="x", pady=3)

            f_top = ctk.CTkFrame(f, fg_color="transparent")
            f_top.pack(fill="x", padx=10, pady=(6, 2))
            ctk.CTkLabel(f_top, text=tipo, font=("Arial", 10, "bold"),
                         text_color=color, width=80, anchor="w").pack(side="left")
            ctk.CTkLabel(f_top, text=f"{signo}{cant}  →  {resultado} en stock",
                         font=("Arial", 11)).pack(side="left", padx=6)
            ctk.CTkLabel(f_top, text=fecha or "",
                         font=("Arial", 10), text_color=self.C_MUTED).pack(side="right")

            f_det = ctk.CTkFrame(f, fg_color="transparent")
            f_det.pack(fill="x", padx=10, pady=(0, 6))
            info = [f"📦 {desc}"]
            if marca: info.append(marca)
            if modelo: info.append(modelo)
            if motivo: info.append(f"— {motivo}")
            if tec:    info.append(f"👷 {tec}")
            ctk.CTkLabel(f_det, text="   ".join(info), font=("Arial", 10),
                         text_color=self.C_MUTED, anchor="w").pack(anchor="w")

        ctk.CTkButton(popup, text="Cerrar", command=popup.destroy,
                      height=34, width=120).pack(pady=10)

    # ══════════════════════════════════════════════════════════════════════
    # MÓDULO PEDIDOS DE REPUESTOS
    # ══════════════════════════════════════════════════════════════════════

    PEDIDO_ESTADOS = [
        "Presupuesto pedido",
        "Presupuesto recibido",
        "Enviado a Victoria",
        "Aprobado",
        "Comprado",
        "Recibido",
        "Instalado",
    ]

    PEDIDO_ESTADO_COLOR = {
        "Presupuesto pedido":   "#3498db",
        "Presupuesto recibido": "#9b59b6",
        "Enviado a Victoria":   "#f39c12",
        "Aprobado":             "#27ae60",
        "Rechazado":            "#e74c3c",
        "Comprado":             "#1abc9c",
        "Recibido":             "#2ecc71",
        "Instalado":            "#888888",
    }

    def setup_pedidos(self):
        """Panel de pedidos de repuestos — lazy init."""
        parent = self._panels["pedidos"]

        # ── Header ────────────────────────────────────────────────────
        hdr = ctk.CTkFrame(parent, fg_color=self.C_CARD, corner_radius=0, height=54)
        hdr.pack(fill="x"); hdr.pack_propagate(False)
        ctk.CTkLabel(hdr, text="🛒  Pedidos de Repuestos",
                     font=("Arial", 16, "bold"),
                     text_color=self.C_GOLD).pack(side="left", padx=18, pady=12)
        ctk.CTkButton(hdr, text="➕  Nuevo Pedido", width=150, height=32,
                      font=("Arial", 11), fg_color="#27ae60", hover_color="#1e8449",
                      command=lambda: self._ped_popup_nuevo()).pack(side="right", padx=8, pady=10)
        ctk.CTkButton(hdr, text="📊  Exportar Excel", width=150, height=32,
                      font=("Arial", 11), fg_color="#1a5276", hover_color="#154360",
                      command=self._ped_exportar_excel).pack(side="right", padx=(0,4), pady=10)

        # ── Filtros ───────────────────────────────────────────────────
        fbar = ctk.CTkFrame(parent, fg_color="#1a1a22", height=48)
        fbar.pack(fill="x"); fbar.pack_propagate(False)

        ctk.CTkLabel(fbar, text="Estado:", font=("Arial", 11),
                     text_color=self.C_MUTED).pack(side="left", padx=(12,2), pady=12)
        self._ped_f_estado = ctk.CTkComboBox(fbar,
            values=["Todos"] + self.PEDIDO_ESTADOS,
            width=180, font=("Arial", 11),
            command=lambda _: self._ped_actualizar())
        self._ped_f_estado.set("Todos"); self._ped_f_estado.pack(side="left", padx=4)

        ctk.CTkLabel(fbar, text="🔍", font=("Arial", 13),
                     text_color=self.C_MUTED).pack(side="left", padx=(10,2))
        self._ped_f_busq = ctk.CTkEntry(fbar, placeholder_text="Buscar...",
                                         width=220, font=("Arial", 11))
        self._ped_f_busq.pack(side="left", padx=4)
        self._ped_f_busq.bind("<KeyRelease>", lambda _: self._ped_actualizar())

        self._ped_lbl_total = ctk.CTkLabel(fbar, text="",
                                            font=("Arial", 10), text_color=self.C_MUTED)
        self._ped_lbl_total.pack(side="right", padx=14)

        # ── Lista ─────────────────────────────────────────────────────
        self._ped_scroll = ctk.CTkScrollableFrame(parent, fg_color="transparent",
                                                   scrollbar_button_color=self.C_GOLD)
        self._ped_scroll.pack(fill="both", expand=True, padx=8, pady=6)
        self._ped_actualizar()

    def _ped_actualizar(self):
        """Recarga la lista de pedidos con los filtros activos."""
        if not hasattr(self, "_ped_scroll"): return
        estado = self._ped_f_estado.get()
        busq   = self._ped_f_busq.get().strip().lower()

        conn = get_db_connection(); c = conn.cursor()
        ph = "%s" if _USAR_POSTGRES else "?"
        cond_c, params_c = casino_filter(getattr(self, '_casino_actual_id', 0))
        query = f"SELECT * FROM pedidos_repuestos WHERE 1=1{cond_c}"
        params = list(params_c)
        if estado != "Todos":
            query += f" AND estado={ph}"; params.append(estado)
        query += " ORDER BY id DESC"
        c.execute(query, params)
        rows = c.fetchall(); conn.close()

        if busq:
            rows = [r for r in rows if any(busq in str(v).lower() for v in r)]

        for w in self._ped_scroll.winfo_children(): w.destroy()
        self._ped_lbl_total.configure(text=f"{len(rows)} pedido(s)")

        if not rows:
            ctk.CTkLabel(self._ped_scroll,
                         text="📭  Sin pedidos para estos filtros.",
                         font=("Arial", 13), text_color=self.C_MUTED).pack(pady=40)
            return

        for row in rows:
            self._ped_dibujar_card(self._ped_scroll, row)

    def _ped_dibujar_card(self, parent, row):
        """Dibuja una card de pedido."""
        (pid, desc, cant, uids, origen, origen_ref, estado, prioridad,
         prov_eleg, monto_final, num_fac, ruta_fac, obs,
         usr_carga, fecha_carga, fecha_iso, stock_item_id, notas_rec) = row

        color_estado = self.PEDIDO_ESTADO_COLOR.get(estado, "#888")
        bg = "#1e1e2a"
        if estado == "Rechazado":  bg = "#1a0a0a"
        elif estado == "Instalado": bg = "#111111"
        elif estado in ("Recibido","Aprobado","Comprado"): bg = "#0a1a0a"

        card = ctk.CTkFrame(parent, fg_color=bg, corner_radius=8)
        card.pack(fill="x", pady=3, padx=2)

        # ── Fila superior ─────────────────────────────────────────────
        f_top = ctk.CTkFrame(card, fg_color="transparent")
        f_top.pack(fill="x", padx=12, pady=(8,2))

        ctk.CTkLabel(f_top, text=desc, font=("Arial", 13, "bold"),
                     text_color=self.C_GOLD, anchor="w").pack(side="left")
        ctk.CTkLabel(f_top, text=f"  ×{cant}  ", font=("Arial", 12, "bold"),
                     text_color=self.C_GOLD_L).pack(side="left", padx=4)

        ctk.CTkLabel(f_top, text=f"  {estado}  ", font=("Arial", 10, "bold"),
                     fg_color=color_estado, text_color="white",
                     corner_radius=4).pack(side="right")

        # ── Datos ─────────────────────────────────────────────────────
        f_dat = ctk.CTkFrame(card, fg_color="transparent")
        f_dat.pack(fill="x", padx=12, pady=2)

        campos = [("ORIGEN", origen)]
        if uids:    campos.append(("MÁQUINAS", uids[:40]))
        if prov_eleg: campos.append(("PROVEEDOR", prov_eleg))
        if monto_final: campos.append(("MONTO", f"${monto_final:,.2f}"))
        if num_fac: campos.append(("FACTURA", num_fac))
        campos.append(("CARGADO", f"{usr_carga} — {fecha_carga}"))

        for etiq, val in campos:
            fi = ctk.CTkFrame(f_dat, fg_color="transparent")
            fi.pack(side="left", padx=(0,14))
            ctk.CTkLabel(fi, text=etiq, font=("Arial", 9),
                         text_color="#666").pack(anchor="w")
            ctk.CTkLabel(fi, text=str(val), font=("Arial", 10),
                         anchor="w").pack(anchor="w")

        if obs:
            ctk.CTkLabel(card, text=f"  📝  {obs}", font=("Arial", 10),
                         text_color=self.C_MUTED, anchor="w").pack(anchor="w", padx=12, pady=(0,2))
        if notas_rec and estado == "Rechazado":
            ctk.CTkLabel(card, text=f"  ❌  {notas_rec}", font=("Arial", 10),
                         text_color="#e74c3c", anchor="w").pack(anchor="w", padx=12, pady=(0,2))

        # ── Cotizaciones ──────────────────────────────────────────────
        conn = get_db_connection(); c2 = conn.cursor()
        c2.execute("SELECT COUNT(*) FROM pedidos_cotizaciones WHERE pedido_id=?", (pid,))
        n_cot = c2.fetchone()[0]; conn.close()

        # ── Botones ───────────────────────────────────────────────────
        ctk.CTkFrame(card, height=1, fg_color="#333").pack(fill="x", padx=10, pady=(3,0))
        f_btns = ctk.CTkFrame(card, fg_color="transparent")
        f_btns.pack(fill="x", padx=10, pady=(5,8))

        ctk.CTkButton(f_btns, text="✏  Editar", width=90, height=28,
                      font=("Arial", 10), fg_color="#2980b9", hover_color="#1a6fa8",
                      command=lambda i=pid: self._ped_popup_nuevo(i)).pack(side="left", padx=(0,4))

        ctk.CTkButton(f_btns, text=f"💰  Cotizaciones ({n_cot})", width=145, height=28,
                      font=("Arial", 10), fg_color="#8e44ad", hover_color="#7d3c98",
                      command=lambda i=pid, d=desc: self._ped_popup_cotizaciones(i, d)).pack(side="left", padx=(0,4))

        ctk.CTkButton(f_btns, text="📋  Historial", width=100, height=28,
                      font=("Arial", 10), fg_color="#555", hover_color="#444",
                      command=lambda i=pid, d=desc: self._ped_popup_historial(i, d)).pack(side="left", padx=(0,4))

        # Avanzar estado
        estados_idx = self.PEDIDO_ESTADOS
        idx_actual = estados_idx.index(estado) if estado in estados_idx else -1
        if idx_actual >= 0 and idx_actual < len(estados_idx) - 1:
            sig_estado = estados_idx[idx_actual + 1]
            sig_color  = self.PEDIDO_ESTADO_COLOR.get(sig_estado, "#27ae60")
            ctk.CTkButton(f_btns, text=f"▶  {sig_estado}", width=170, height=28,
                          font=("Arial", 10, "bold"), fg_color=sig_color,
                          command=lambda i=pid, d=desc, se=sig_estado, ae=estado:
                              self._ped_avanzar_estado(i, d, ae, se)).pack(side="left", padx=(0,4))

        if ruta_fac and os.path.exists(ruta_fac):
            ctk.CTkButton(f_btns, text="📎  Ver factura", width=110, height=28,
                          font=("Arial", 10), fg_color="#1a5276", hover_color="#154360",
                          command=lambda r=ruta_fac: os.startfile(r)).pack(side="left", padx=(0,4))

        # Botón Rechazar — disponible en cualquier estado activo excepto ya Rechazado o Instalado
        if estado not in ("Rechazado", "Instalado"):
            ctk.CTkButton(f_btns, text="✕  Rechazar", width=95, height=28,
                          font=("Arial", 10), fg_color="#7b241c", hover_color="#922b21",
                          command=lambda i=pid, d=desc, ae=estado:
                              self._ped_popup_rechazar(i, d, ae)).pack(side="right", padx=(0,2))

    def _ped_popup_nuevo(self, pedido_id=None):
        """Popup para crear o editar un pedido de repuesto."""
        popup = ctk.CTkToplevel(self)
        popup.title("Nuevo Pedido" if pedido_id is None else "Editar Pedido")
        popup.geometry("580x620")
        popup.grab_set()
        popup.bind('<Escape>', lambda e: popup.destroy())
        popup.configure(fg_color=self.C_BG)
        x = (popup.winfo_screenwidth()  - 580) // 2
        y = (popup.winfo_screenheight() - 620) // 2
        popup.geometry(f"580x620+{x}+{y}")

        ctk.CTkLabel(popup,
                     text="➕  Nuevo Pedido" if pedido_id is None else "✏  Editar Pedido",
                     font=("Arial", 14, "bold"), text_color=self.C_GOLD).pack(pady=(14,8))

        frm = ctk.CTkScrollableFrame(popup, fg_color="transparent")
        frm.pack(fill="both", expand=True, padx=18, pady=4)

        def fld(lbl, widget_fn, **kw):
            ctk.CTkLabel(frm, text=lbl, font=("Arial", 11), anchor="w").pack(anchor="w", pady=(6,1))
            w = widget_fn(frm, **kw); w.pack(fill="x"); return w

        e_desc  = fld("Descripción del repuesto *", ctk.CTkEntry,
                      placeholder_text="Ej: Display 27\" IGT")
        e_cant  = fld("Cantidad *", ctk.CTkEntry, placeholder_text="1")
        e_uids  = fld("UID/s de máquinas (opcional)", ctk.CTkEntry,
                      placeholder_text="Ej: 22300123, 22300456 o 'Stock general'")

        ctk.CTkLabel(frm, text="Origen", font=("Arial", 11), anchor="w").pack(anchor="w", pady=(6,1))
        cb_orig = ctk.CTkComboBox(frm,
            values=["Manual", "FS", "Taller", "Oráculo", "Preventivo", "Stock mínimo"],
            width=200, font=("Arial", 11))
        cb_orig.set("Manual"); cb_orig.pack(anchor="w")

        ctk.CTkLabel(frm, text="Prioridad", font=("Arial", 11), anchor="w").pack(anchor="w", pady=(6,1))
        cb_pri = ctk.CTkComboBox(frm, values=["Normal", "Urgente", "Crítico"],
                                  width=150, font=("Arial", 11))
        cb_pri.set("Normal"); cb_pri.pack(anchor="w")

        e_obs = fld("Observaciones", ctk.CTkEntry, placeholder_text="")

        # Factura
        ctk.CTkFrame(frm, height=1, fg_color="#333").pack(fill="x", pady=(10,6))
        ctk.CTkLabel(frm, text="Factura (opcional)", font=("Arial", 11, "bold"),
                     text_color=self.C_GOLD).pack(anchor="w")
        e_numfac = fld("Número de factura", ctk.CTkEntry, placeholder_text="Ej: F001-00012345")

        self._ped_ruta_factura = [""]
        f_fac = ctk.CTkFrame(frm, fg_color="transparent"); f_fac.pack(fill="x", pady=(4,0))
        lbl_fac = ctk.CTkLabel(f_fac, text="Sin archivo adjunto",
                               font=("Arial", 10), text_color=self.C_MUTED)
        lbl_fac.pack(side="left", padx=(0,8))
        def _sel_fac():
            from tkinter import filedialog
            path = filedialog.askopenfilename(
                title="Seleccionar factura/presupuesto",
                filetypes=[("Documentos", "*.pdf *.xlsx *.xls *.jpg *.jpeg *.png *.docx"),
                           ("Todos", "*.*")])
            if path:
                self._ped_ruta_factura[0] = path
                lbl_fac.configure(text=os.path.basename(path), text_color="#3498db")
        ctk.CTkButton(f_fac, text="📎 Adjuntar", width=110, height=28,
                      font=("Arial", 10), fg_color="#555",
                      command=_sel_fac).pack(side="left")

        # Pre-cargar si es edición
        if pedido_id:
            conn2 = get_db_connection(); c2 = conn2.cursor()
            c2.execute("SELECT * FROM pedidos_repuestos WHERE id=?", (pedido_id,))
            r = c2.fetchone(); conn2.close()
            if r:
                e_desc.insert(0, r[1] or "")
                e_cant.insert(0, str(r[2] or 1))
                e_uids.insert(0, r[3] or "")
                cb_orig.set(r[4] or "Manual")
                cb_pri.set(r[7] or "Normal")
                e_obs.insert(0, r[12] or "")
                e_numfac.insert(0, r[10] or "")
                if r[11]:
                    self._ped_ruta_factura[0] = r[11]
                    lbl_fac.configure(text=os.path.basename(r[11]), text_color="#3498db")

        def _guardar():
            desc = e_desc.get().strip()
            if not desc:
                messagebox.showwarning("Campo requerido", "La descripción es obligatoria.", parent=popup)
                return
            try: cant = int(e_cant.get().strip() or "1")
            except ValueError:
                messagebox.showwarning("Error", "La cantidad debe ser un número.", parent=popup); return

            # Copiar archivo adjunto a carpeta del programa
            ruta_final = self._ped_ruta_factura[0]
            if ruta_final and os.path.exists(ruta_final) and (pedido_id is None or ruta_final != (lambda: (get_db_connection(), get_db_connection().cursor().execute("SELECT ruta_factura FROM pedidos_repuestos WHERE id=?", (pedido_id,))))()[0]):
                try:
                    carpeta = os.path.join(ruta_app(), "archivos_pedidos")
                    os.makedirs(carpeta, exist_ok=True)
                    import shutil
                    nombre = f"ped_{datetime.now().strftime('%Y%m%d_%H%M%S')}_{os.path.basename(ruta_final)}"
                    destino = os.path.join(carpeta, nombre)
                    shutil.copy2(ruta_final, destino)
                    ruta_final = destino
                except Exception as e:
                    log_error("_ped_popup_nuevo.copiar_archivo", e)

            fecha_now = datetime.now().strftime("%d/%m/%Y %H:%M")
            fecha_iso = datetime.now().strftime("%Y-%m-%d")
            conn2 = get_db_connection(); c2 = conn2.cursor()

            if pedido_id is None:
                c2.execute("""INSERT INTO pedidos_repuestos
                    (descripcion, cantidad, uids_maquinas, origen, estado, prioridad,
                     numero_factura, ruta_factura, observaciones,
                     usuario_carga, fecha_carga, fecha_iso)
                    VALUES (?,?,?,?,?,?,?,?,?,?,?,?)""",
                    (desc, cant, e_uids.get().strip(), cb_orig.get(),
                     "Presupuesto pedido", cb_pri.get(),
                     e_numfac.get().strip(), ruta_final, e_obs.get().strip(),
                     self.usuario_actual, fecha_now, fecha_iso))
                new_id = c2.lastrowid
                c2.execute("""INSERT INTO pedidos_historial
                    (pedido_id, estado_anterior, estado_nuevo, usuario, fecha, notas)
                    VALUES (?,?,?,?,?,?)""",
                    (new_id, "", "Presupuesto pedido", self.usuario_actual, fecha_now, "Pedido creado"))
            else:
                c2.execute("""UPDATE pedidos_repuestos SET
                    descripcion=?, cantidad=?, uids_maquinas=?, origen=?, prioridad=?,
                    numero_factura=?, ruta_factura=?, observaciones=?
                    WHERE id=?""",
                    (desc, cant, e_uids.get().strip(), cb_orig.get(), cb_pri.get(),
                     e_numfac.get().strip(), ruta_final, e_obs.get().strip(), pedido_id))

            conn2.commit(); conn2.close()
            popup.destroy()
            self._ped_actualizar()
            self.after(100, self._status_tick)

        ctk.CTkButton(popup, text="💾  Guardar", height=40,
                      font=("Arial", 12, "bold"), fg_color="#27ae60", hover_color="#1e8449",
                      command=_guardar).pack(pady=12, padx=18, fill="x")

    def _ped_avanzar_estado(self, pedido_id, desc, estado_anterior, estado_nuevo):
        """Avanza el estado de un pedido, con lógica especial para Recibido e Instalado."""
        # Si rechazado, pedir motivo
        if estado_nuevo == "Rechazado":
            self._ped_popup_rechazar(pedido_id, desc, estado_anterior)
            return

        # Si llega a Recibido → sumar al stock automáticamente
        if estado_nuevo == "Recibido":
            self._ped_recibir(pedido_id, desc, estado_anterior)
            return

        # Si va a Instalado → pedir UID donde se instaló
        if estado_nuevo == "Instalado":
            self._ped_popup_instalar(pedido_id, desc)
            return

        # Avance normal
        fecha_now = datetime.now().strftime("%d/%m/%Y %H:%M")
        conn = get_db_connection(); c = conn.cursor()
        c.execute("UPDATE pedidos_repuestos SET estado=? WHERE id=?", (estado_nuevo, pedido_id))
        c.execute("""INSERT INTO pedidos_historial
            (pedido_id, estado_anterior, estado_nuevo, usuario, fecha)
            VALUES (?,?,?,?,?)""",
            (pedido_id, estado_anterior, estado_nuevo, self.usuario_actual, fecha_now))
        conn.commit(); conn.close()
        self._ped_actualizar()
        self.after(100, self._status_tick)

    def _ped_popup_rechazar(self, pedido_id, desc, estado_anterior):
        """Popup para rechazar un pedido con motivo."""
        popup = ctk.CTkToplevel(self)
        popup.title("Rechazar pedido")
        popup.geometry("440x260")
        popup.grab_set()
        popup.bind('<Escape>', lambda e: popup.destroy())
        popup.configure(fg_color=self.C_BG)
        x = (popup.winfo_screenwidth()  - 440) // 2
        y = (popup.winfo_screenheight() - 260) // 2
        popup.geometry(f"440x260+{x}+{y}")

        ctk.CTkLabel(popup, text=f"❌  Rechazar: {desc}",
                     font=("Arial", 13, "bold"), text_color=self.C_red if hasattr(self,'C_red') else "#e74c3c",
                     wraplength=400).pack(pady=(14,8))
        ctk.CTkLabel(popup, text="Motivo del rechazo:", font=("Arial", 11)).pack(anchor="w", padx=20)
        e_motivo = ctk.CTkEntry(popup, placeholder_text="Ej: Sin presupuesto aprobado", width=400)
        e_motivo.pack(padx=20, pady=6)

        def _confirmar():
            fecha_now = datetime.now().strftime("%d/%m/%Y %H:%M")
            conn = get_db_connection(); c = conn.cursor()
            c.execute("UPDATE pedidos_repuestos SET estado='Rechazado', notas_rechazo=? WHERE id=?",
                      (e_motivo.get().strip(), pedido_id))
            c.execute("""INSERT INTO pedidos_historial
                (pedido_id, estado_anterior, estado_nuevo, usuario, fecha, notas)
                VALUES (?,?,?,?,?,?)""",
                (pedido_id, estado_anterior, "Rechazado", self.usuario_actual,
                 fecha_now, e_motivo.get().strip()))
            conn.commit(); conn.close()
            popup.destroy()
            self._ped_actualizar()
            self.after(100, self._status_tick)

        ctk.CTkButton(popup, text="❌  Confirmar Rechazo", height=38,
                      font=("Arial", 12, "bold"), fg_color="#e74c3c", hover_color="#c0392b",
                      command=_confirmar).pack(pady=14, padx=20, fill="x")

    def _ped_recibir(self, pedido_id, desc, estado_anterior):
        """Marca como Recibido y suma al stock automáticamente."""
        popup = ctk.CTkToplevel(self)
        popup.title("Recibir repuesto")
        popup.geometry("500x380")
        popup.grab_set()
        popup.bind('<Escape>', lambda e: popup.destroy())
        popup.configure(fg_color=self.C_BG)
        x = (popup.winfo_screenwidth()  - 500) // 2
        y = (popup.winfo_screenheight() - 380) // 2
        popup.geometry(f"500x380+{x}+{y}")

        conn2 = get_db_connection(); c2 = conn2.cursor()
        c2.execute("SELECT cantidad, uids_maquinas FROM pedidos_repuestos WHERE id=?", (pedido_id,))
        r = c2.fetchone(); conn2.close()
        cant_ped = r[0] if r else 1

        ctk.CTkLabel(popup, text=f"✅  Recibido: {desc}",
                     font=("Arial", 13, "bold"), text_color=self.C_GOLD,
                     wraplength=460).pack(pady=(14,8))
        ctk.CTkLabel(popup,
                     text=f"Se agregarán {cant_ped} unidad(es) al inventario de stock.",
                     font=("Arial", 11), text_color=self.C_MUTED).pack()

        frm = ctk.CTkFrame(popup, fg_color="transparent"); frm.pack(fill="x", padx=20, pady=10)

        ctk.CTkLabel(frm, text="Ubicación en stock:", font=("Arial", 11), anchor="w").pack(anchor="w")
        f_ubic = ctk.CTkFrame(frm, fg_color="transparent"); f_ubic.pack(fill="x", pady=4)
        cb_ubic = ctk.CTkComboBox(f_ubic, values=["ESTANTE","CAJON","CAJA","TALLER"],
                                   width=130); cb_ubic.set("ESTANTE"); cb_ubic.pack(side="left")
        e_ubic_det = ctk.CTkEntry(f_ubic, placeholder_text="Estante/Cajón Nº", width=120)
        e_ubic_det.pack(side="left", padx=8)

        ctk.CTkLabel(frm, text="Estado del repuesto:", font=("Arial", 11), anchor="w").pack(anchor="w", pady=(8,0))
        cb_est = ctk.CTkComboBox(frm, values=["Nuevo","Funciona","Probar"],
                                  width=150); cb_est.set("Nuevo"); cb_est.pack(anchor="w", pady=4)

        ctk.CTkLabel(frm, text="Notas adicionales:", font=("Arial", 11), anchor="w").pack(anchor="w")
        e_notas = ctk.CTkEntry(frm, placeholder_text="", width=440); e_notas.pack(fill="x")

        def _confirmar():
            fecha_now = datetime.now().strftime("%d/%m/%Y %H:%M")
            fecha_iso = datetime.now().strftime("%Y-%m-%d")
            ubi = cb_ubic.get()
            det = e_ubic_det.get().strip()
            est_num = int(det) if ubi == "ESTANTE" and det.isdigit() else 0
            caj_num = int(det) if ubi == "CAJON"   and det.isdigit() else 0
            cja_num = int(det) if ubi == "CAJA"    and det.isdigit() else 0

            conn3 = get_db_connection(); c3 = conn3.cursor()
            # Crear item en stock
            c3.execute("""INSERT INTO stock_items
                (descripcion, tipo, ubicacion, estante, cajon, caja_num,
                 estado, cantidad, notas, fecha_ingreso, usuario_ingreso)
                VALUES (?,?,?,?,?,?,?,?,?,?,?)""",
                (desc, "Repuesto Varios", ubi, est_num, caj_num, cja_num,
                 cb_est.get(), cant_ped, e_notas.get().strip(),
                 fecha_now, self.usuario_actual))
            new_stock_id = c3.lastrowid

            # Movimiento de ingreso
            c3.execute("""INSERT INTO stock_movimientos
                (item_id, tipo, cantidad_cambio, cantidad_resultante,
                 motivo, referencia_tipo, referencia_id, tecnico, fecha)
                VALUES (?,?,?,?,?,?,?,?,?)""",
                (new_stock_id, "INGRESO", cant_ped, cant_ped,
                 f"Ingreso por pedido #{pedido_id}",
                 "PEDIDO", pedido_id, self.usuario_actual, fecha_now))

            # Actualizar pedido
            c3.execute("""UPDATE pedidos_repuestos
                SET estado='Recibido', stock_item_id=? WHERE id=?""",
                (new_stock_id, pedido_id))
            c3.execute("""INSERT INTO pedidos_historial
                (pedido_id, estado_anterior, estado_nuevo, usuario, fecha, notas)
                VALUES (?,?,?,?,?,?)""",
                (pedido_id, estado_anterior, "Recibido", self.usuario_actual,
                 fecha_now, f"Ingresado al stock como item #{new_stock_id}"))
            conn3.commit(); conn3.close()
            popup.destroy()
            self._ped_actualizar()
            if hasattr(self, "_stock_scroll"): self._stock_actualizar()
            self.after(100, self._status_tick)
            messagebox.showinfo("✅ Recibido",
                f"'{desc}' ingresó al stock correctamente.\nPodés encontrarlo en el módulo de Inventario.")

        ctk.CTkButton(popup, text="✅  Confirmar Recepción", height=40,
                      font=("Arial", 12, "bold"), fg_color="#27ae60", hover_color="#1e8449",
                      command=_confirmar).pack(pady=14, padx=20, fill="x")

    def _ped_popup_instalar(self, pedido_id, desc):
        """Popup para marcar un pedido como instalado en una máquina."""
        popup = ctk.CTkToplevel(self)
        popup.title("Instalar repuesto")
        popup.geometry("500x340")
        popup.grab_set()
        popup.bind('<Escape>', lambda e: popup.destroy())
        popup.configure(fg_color=self.C_BG)
        x = (popup.winfo_screenwidth()  - 500) // 2
        y = (popup.winfo_screenheight() - 340) // 2
        popup.geometry(f"500x340+{x}+{y}")

        ctk.CTkLabel(popup, text=f"🔧  Instalar: {desc}",
                     font=("Arial", 13, "bold"), text_color=self.C_GOLD,
                     wraplength=460).pack(pady=(14,8))

        frm = ctk.CTkFrame(popup, fg_color="transparent"); frm.pack(fill="x", padx=20)

        ctk.CTkLabel(frm, text="UID de la máquina donde se instaló:",
                     font=("Arial", 11), anchor="w").pack(anchor="w", pady=(6,1))
        e_uid = ctk.CTkEntry(frm, placeholder_text="Escribí el UID...", width=360)
        e_uid.pack(fill="x")

        # Autocomplete UID
        scr_s = ctk.CTkScrollableFrame(frm, fg_color="#1a1a22", height=120, corner_radius=6)
        def _upd(ev=None):
            for w in scr_s.winfo_children(): w.destroy()
            b = e_uid.get().strip()
            if len(b) < 2: scr_s.pack_forget(); return
            sugs = [u for u in self.lista_uids_maestro if b in u][:8]
            if not sugs: scr_s.pack_forget(); return
            scr_s.pack(fill="x", pady=(2,0))
            for s in sugs:
                ctk.CTkButton(scr_s, text=f"🎰  {s}", anchor="w",
                              fg_color="transparent", hover_color="#2980b9",
                              height=28, font=("Arial",11),
                              command=lambda v=s: [e_uid.delete(0,"end"),
                                                   e_uid.insert(0,v),
                                                   scr_s.pack_forget()]).pack(fill="x")
        e_uid.bind("<KeyRelease>", _upd)

        ctk.CTkLabel(frm, text="Técnico que instaló:", font=("Arial",11), anchor="w").pack(anchor="w", pady=(10,1))
        tecs = [t[0] for t in self._obtener_tecnicos()] or [self.usuario_actual]
        cb_tec = ctk.CTkComboBox(frm, values=tecs, width=260)
        cb_tec.set(self.usuario_actual if self.usuario_actual in tecs else tecs[0])
        cb_tec.pack(anchor="w")

        def _confirmar():
            uid_v = e_uid.get().strip()
            fecha_now = datetime.now().strftime("%d/%m/%Y %H:%M")
            conn2 = get_db_connection(); c2 = conn2.cursor()
            c2.execute("""UPDATE pedidos_repuestos
                SET estado='Instalado', uids_maquinas=? WHERE id=?""",
                (uid_v or "—", pedido_id))
            c2.execute("""INSERT INTO pedidos_historial
                (pedido_id, estado_anterior, estado_nuevo, usuario, fecha, notas)
                VALUES (?,?,?,?,?,?)""",
                (pedido_id, "Recibido", "Instalado", cb_tec.get(),
                 fecha_now, f"Instalado en UID: {uid_v or '—'}"))
            conn2.commit(); conn2.close()
            popup.destroy()
            self._ped_actualizar()
            self.after(100, self._status_tick)

        ctk.CTkButton(popup, text="🔧  Confirmar Instalación", height=40,
                      font=("Arial", 12, "bold"), fg_color="#1abc9c", hover_color="#17a589",
                      command=_confirmar).pack(pady=14, padx=20, fill="x")

    def _ped_popup_cotizaciones(self, pedido_id, desc):
        """Popup para gestionar cotizaciones de un pedido."""
        popup = ctk.CTkToplevel(self)
        popup.title(f"Cotizaciones — {desc}")
        popup.geometry("680x560")
        popup.grab_set()
        popup.bind('<Escape>', lambda e: popup.destroy())
        popup.configure(fg_color=self.C_BG)
        x = (popup.winfo_screenwidth()  - 680) // 2
        y = (popup.winfo_screenheight() - 560) // 2
        popup.geometry(f"680x560+{x}+{y}")

        ctk.CTkLabel(popup, text=f"💰  Cotizaciones — {desc}",
                     font=("Arial", 13, "bold"), text_color=self.C_GOLD,
                     wraplength=640).pack(pady=(14,4))

        # Lista de cotizaciones existentes
        scr = ctk.CTkScrollableFrame(popup, fg_color="transparent", height=230)
        scr.pack(fill="x", padx=12, pady=4)

        def _recargar_cots():
            for w in scr.winfo_children(): w.destroy()
            conn2 = get_db_connection(); c2 = conn2.cursor()
            c2.execute("""SELECT id, proveedor, monto, moneda, fecha,
                                 observaciones, ruta_archivo, elegida
                          FROM pedidos_cotizaciones WHERE pedido_id=? ORDER BY id""",
                       (pedido_id,))
            cots = c2.fetchall(); conn2.close()

            if not cots:
                ctk.CTkLabel(scr, text="Sin cotizaciones cargadas.",
                             font=("Arial", 11), text_color=self.C_MUTED).pack(pady=16)
                return

            montos = [c[2] for c in cots if c[2]]
            prom = sum(montos) / len(montos) if montos else 0
            ctk.CTkLabel(scr,
                         text=f"Promedio de cotización: ${prom:,.2f}  |  {len(cots)} cotizacion(es)",
                         font=("Arial", 11, "bold"), text_color=self.C_GOLD_L).pack(anchor="w", padx=4, pady=(0,6))

            for cid, prov, monto, moneda, fecha, obs, ruta, elegida in cots:
                bg = "#0a1a0a" if elegida else self.C_CARD
                f = ctk.CTkFrame(scr, fg_color=bg, corner_radius=6)
                f.pack(fill="x", pady=2)
                f_top = ctk.CTkFrame(f, fg_color="transparent"); f_top.pack(fill="x", padx=10, pady=(6,2))
                ctk.CTkLabel(f_top, text=prov or "Sin proveedor",
                             font=("Arial", 11, "bold"), text_color=self.C_WHITE if hasattr(self,"C_WHITE") else "#fff",
                             anchor="w").pack(side="left")
                ctk.CTkLabel(f_top, text=f"${monto:,.2f} {moneda}",
                             font=("Arial", 12, "bold"), text_color=self.C_GOLD).pack(side="left", padx=10)
                if elegida:
                    ctk.CTkLabel(f_top, text="✅ Elegida", font=("Arial", 9, "bold"),
                                 text_color="#27ae60").pack(side="left")
                ctk.CTkLabel(f_top, text=fecha or "",
                             font=("Arial", 10), text_color=self.C_MUTED).pack(side="right")

                f_det = ctk.CTkFrame(f, fg_color="transparent"); f_det.pack(fill="x", padx=10, pady=(0,4))
                if obs: ctk.CTkLabel(f_det, text=obs, font=("Arial",10), text_color=self.C_MUTED, anchor="w").pack(side="left")

                # Botones
                if ruta and os.path.exists(ruta):
                    ctk.CTkButton(f_det, text="📎 Ver archivo", width=100, height=24,
                                  font=("Arial",9), fg_color="#1a5276",
                                  command=lambda r=ruta: os.startfile(r)).pack(side="right", padx=2)
                ctk.CTkButton(f_det, text="⭐ Elegir", width=80, height=24,
                              font=("Arial",9), fg_color="#8e44ad" if not elegida else "#555",
                              command=lambda i=cid, p=prov, m=monto: _elegir(i, p, m)).pack(side="right", padx=2)
                ctk.CTkButton(f_det, text="🗑", width=32, height=24,
                              font=("Arial",9), fg_color="#7b241c",
                              command=lambda i=cid: _eliminar_cot(i)).pack(side="right", padx=2)

        def _elegir(cot_id, prov, monto):
            conn2 = get_db_connection(); c2 = conn2.cursor()
            c2.execute("UPDATE pedidos_cotizaciones SET elegida=0 WHERE pedido_id=?", (pedido_id,))
            c2.execute("UPDATE pedidos_cotizaciones SET elegida=1 WHERE id=?", (cot_id,))
            c2.execute("UPDATE pedidos_repuestos SET proveedor_elegido=?, monto_final=? WHERE id=?",
                       (prov, monto, pedido_id))
            conn2.commit(); conn2.close()
            _recargar_cots()
            if hasattr(self, "_ped_scroll"): self._ped_actualizar()

        def _eliminar_cot(cot_id):
            if not messagebox.askyesno("Eliminar", "¿Eliminar esta cotización?", parent=popup): return
            conn2 = get_db_connection(); c2 = conn2.cursor()
            c2.execute("DELETE FROM pedidos_cotizaciones WHERE id=?", (cot_id,))
            conn2.commit(); conn2.close()
            _recargar_cots()

        _recargar_cots()

        # ── Agregar nueva cotización ───────────────────────────────────
        ctk.CTkFrame(popup, height=1, fg_color="#333").pack(fill="x", padx=12, pady=(4,6))
        ctk.CTkLabel(popup, text="➕  Agregar cotización",
                     font=("Arial", 11, "bold"), text_color=self.C_GOLD).pack(anchor="w", padx=14)

        frm_add = ctk.CTkFrame(popup, fg_color="transparent")
        frm_add.pack(fill="x", padx=14, pady=4)

        f1 = ctk.CTkFrame(frm_add, fg_color="transparent"); f1.pack(fill="x", pady=2)
        ctk.CTkLabel(f1, text="Proveedor:", width=90, anchor="w", font=("Arial",10)).pack(side="left")
        e_prov = ctk.CTkEntry(f1, placeholder_text="Nombre del proveedor", width=300)
        e_prov.pack(side="left", padx=4)

        f2 = ctk.CTkFrame(frm_add, fg_color="transparent"); f2.pack(fill="x", pady=2)
        ctk.CTkLabel(f2, text="Monto:", width=90, anchor="w", font=("Arial",10)).pack(side="left")
        e_monto = ctk.CTkEntry(f2, placeholder_text="0.00", width=120); e_monto.pack(side="left", padx=4)
        cb_mon = ctk.CTkComboBox(f2, values=["ARS","USD","EUR"], width=80); cb_mon.set("ARS"); cb_mon.pack(side="left", padx=4)

        f3 = ctk.CTkFrame(frm_add, fg_color="transparent"); f3.pack(fill="x", pady=2)
        ctk.CTkLabel(f3, text="Observaciones:", width=90, anchor="w", font=("Arial",10)).pack(side="left")
        e_obs_c = ctk.CTkEntry(f3, placeholder_text="", width=300); e_obs_c.pack(side="left", padx=4)

        self._cot_ruta = [""]
        f4 = ctk.CTkFrame(frm_add, fg_color="transparent"); f4.pack(fill="x", pady=2)
        lbl_arc = ctk.CTkLabel(f4, text="Sin archivo", font=("Arial",9), text_color=self.C_MUTED)
        lbl_arc.pack(side="left", padx=(94,8))
        def _sel_arc():
            from tkinter import filedialog
            path = filedialog.askopenfilename(
                filetypes=[("Documentos","*.pdf *.xlsx *.jpg *.jpeg *.png *.docx"),("Todos","*.*")])
            if path:
                self._cot_ruta[0] = path
                lbl_arc.configure(text=os.path.basename(path), text_color="#3498db")
        ctk.CTkButton(f4, text="📎 Adjuntar", width=90, height=26,
                      fg_color="#555", font=("Arial",9), command=_sel_arc).pack(side="left")

        def _agregar_cot():
            prov = e_prov.get().strip()
            try: monto = float(e_monto.get().strip().replace(",", ".") or "0")
            except ValueError: monto = 0
            ruta_arc = self._cot_ruta[0]
            if ruta_arc and os.path.exists(ruta_arc):
                try:
                    import shutil
                    carpeta = os.path.join(ruta_app(), "archivos_pedidos")
                    os.makedirs(carpeta, exist_ok=True)
                    nombre = f"cot_{pedido_id}_{datetime.now().strftime('%Y%m%d_%H%M%S')}_{os.path.basename(ruta_arc)}"
                    destino = os.path.join(carpeta, nombre)
                    shutil.copy2(ruta_arc, destino)
                    ruta_arc = destino
                except Exception as e:
                    log_error("_agregar_cot.copiar", e)
            fecha_now = datetime.now().strftime("%d/%m/%Y")
            conn2 = get_db_connection(); c2 = conn2.cursor()
            c2.execute("""INSERT INTO pedidos_cotizaciones
                (pedido_id, proveedor, monto, moneda, fecha, observaciones, ruta_archivo)
                VALUES (?,?,?,?,?,?,?)""",
                (pedido_id, prov, monto, cb_mon.get(), fecha_now, e_obs_c.get().strip(), ruta_arc))
            conn2.commit(); conn2.close()
            e_prov.delete(0,"end"); e_monto.delete(0,"end"); e_obs_c.delete(0,"end")
            self._cot_ruta[0] = ""; lbl_arc.configure(text="Sin archivo", text_color=self.C_MUTED)
            _recargar_cots()
            if hasattr(self, "_ped_scroll"): self._ped_actualizar()

        ctk.CTkButton(frm_add, text="➕  Agregar cotización", height=32,
                      font=("Arial", 11, "bold"), fg_color="#8e44ad", hover_color="#7d3c98",
                      command=_agregar_cot).pack(fill="x", pady=(6,0))

    def _ped_popup_historial(self, pedido_id, desc):
        """Popup con el historial de estados de un pedido."""
        popup = ctk.CTkToplevel(self)
        popup.title(f"Historial — {desc}")
        popup.geometry("620x480")
        popup.grab_set()
        popup.bind('<Escape>', lambda e: popup.destroy())
        popup.configure(fg_color=self.C_BG)
        x = (popup.winfo_screenwidth()  - 620) // 2
        y = (popup.winfo_screenheight() - 480) // 2
        popup.geometry(f"620x480+{x}+{y}")

        ctk.CTkLabel(popup, text=f"📋  Historial — {desc}",
                     font=("Arial", 13, "bold"), text_color=self.C_GOLD,
                     wraplength=580).pack(pady=(14,8))

        scr = ctk.CTkScrollableFrame(popup, fg_color="transparent")
        scr.pack(fill="both", expand=True, padx=12, pady=8)

        conn = get_db_connection(); c = conn.cursor()
        c.execute("""SELECT estado_anterior, estado_nuevo, usuario, fecha, notas
                     FROM pedidos_historial WHERE pedido_id=? ORDER BY id""", (pedido_id,))
        rows = c.fetchall(); conn.close()

        for est_ant, est_nue, usr, fecha, notas in rows:
            color = self.PEDIDO_ESTADO_COLOR.get(est_nue, "#888")
            f = ctk.CTkFrame(scr, fg_color=self.C_CARD, corner_radius=6)
            f.pack(fill="x", pady=2)
            f_top = ctk.CTkFrame(f, fg_color="transparent"); f_top.pack(fill="x", padx=10, pady=(6,2))
            if est_ant:
                ctk.CTkLabel(f_top, text=f"{est_ant} →", font=("Arial",9),
                             text_color=self.C_MUTED).pack(side="left")
            ctk.CTkLabel(f_top, text=f"  {est_nue}", font=("Arial",11,"bold"),
                         text_color=color).pack(side="left", padx=4)
            ctk.CTkLabel(f_top, text=fecha or "", font=("Arial",10),
                         text_color=self.C_MUTED).pack(side="right")
            if usr or notas:
                f_det = ctk.CTkFrame(f, fg_color="transparent"); f_det.pack(fill="x", padx=10, pady=(0,5))
                info = []
                if usr:   info.append(f"👤 {usr}")
                if notas: info.append(f"📝 {notas}")
                ctk.CTkLabel(f_det, text="   ".join(info), font=("Arial",10),
                             text_color=self.C_MUTED, anchor="w").pack(anchor="w")

        ctk.CTkButton(popup, text="Cerrar", command=popup.destroy,
                      height=34, width=120).pack(pady=10)

    def _ped_exportar_excel(self):
        """Exporta todos los pedidos a Excel."""
        try:
            import openpyxl
            from openpyxl.styles import Font, PatternFill, Alignment
        except ImportError:
            messagebox.showerror("Módulo faltante", "Se necesita openpyxl:\n\npip install openpyxl")
            return

        from tkinter import filedialog
        ruta = filedialog.asksaveasfilename(
            title="Guardar pedidos como...",
            defaultextension=".xlsx",
            filetypes=[("Excel","*.xlsx")],
            initialfile=f"Pedidos_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx")
        if not ruta: return

        conn = get_db_connection(); c = conn.cursor()
        estado = self._ped_f_estado.get()
        query = "SELECT * FROM pedidos_repuestos WHERE 1=1"
        params = []
        if estado != "Todos": query += " AND estado=?"; params.append(estado)
        query += " ORDER BY id DESC"
        c.execute(query, params); rows = c.fetchall(); conn.close()

        busq = self._ped_f_busq.get().strip().lower()
        if busq: rows = [r for r in rows if any(busq in str(v).lower() for v in r)]

        wb = openpyxl.Workbook(); ws = wb.active; ws.title = "Pedidos"
        hdr_fill = PatternFill("solid", fgColor="1A1A2E")
        hdr_font = Font(bold=True, color="C9A84C", size=11)
        cols = ["#","Descripción","Cantidad","Máquinas","Origen","Estado","Prioridad",
                "Proveedor Elegido","Monto Final","N° Factura","Observaciones","Cargado por","Fecha"]
        ws.append(cols)
        for cell in ws[1]:
            cell.fill = hdr_fill; cell.font = hdr_font
            cell.alignment = Alignment(horizontal="center")

        for row in rows:
            (pid,desc,cant,uids,origen,orig_ref,estado_,prio,prov,monto,
             num_fac,ruta_fac,obs,usr,fecha_c,fecha_iso,si,nr) = row
            ws.append([pid,desc,cant,uids,origen,estado_,prio,prov,
                       monto,num_fac,obs,usr,fecha_c])

        for i, w in enumerate([5,40,10,20,12,22,10,25,14,16,30,18,18], 1):
            ws.column_dimensions[ws.cell(1,i).column_letter].width = w

        wb.save(ruta)
        messagebox.showinfo("Exportación completa", f"✅  {len(rows)} pedidos exportados.")

    def _ped_crear_desde_uid(self, uid, origen="FS", origen_ref_id=0):
        """Abre el popup de nuevo pedido pre-cargado con UID y origen."""
        popup = ctk.CTkToplevel(self)
        popup.title("📦 Nuevo Pedido de Repuesto")
        popup.geometry("580x600")
        popup.grab_set()
        popup.bind('<Escape>', lambda e: popup.destroy())
        popup.configure(fg_color=self.C_BG)
        x = (popup.winfo_screenwidth()  - 580) // 2
        y = (popup.winfo_screenheight() - 600) // 2
        popup.geometry(f"580x600+{x}+{y}")

        ctk.CTkLabel(popup, text="📦  Nuevo Pedido de Repuesto",
                     font=("Arial", 14, "bold"), text_color=self.C_GOLD).pack(pady=(14,4))
        ctk.CTkLabel(popup, text=f"Máquina: {uid}  |  Origen: {origen}",
                     font=("Arial", 11), text_color=self.C_MUTED).pack()

        frm = ctk.CTkScrollableFrame(popup, fg_color="transparent")
        frm.pack(fill="both", expand=True, padx=18, pady=8)

        def fld(lbl, widget_fn, **kw):
            ctk.CTkLabel(frm, text=lbl, font=("Arial",11), anchor="w").pack(anchor="w", pady=(6,1))
            w = widget_fn(frm, **kw); w.pack(fill="x"); return w

        e_desc  = fld("Descripción del repuesto *", ctk.CTkEntry,
                      placeholder_text="Ej: Display 27\" IGT")
        e_cant  = fld("Cantidad *", ctk.CTkEntry, placeholder_text="1")
        e_cant.insert(0, "1")

        e_uids  = fld("UID/s de máquinas", ctk.CTkEntry, placeholder_text="")
        e_uids.insert(0, uid)

        ctk.CTkLabel(frm, text="Prioridad", font=("Arial",11), anchor="w").pack(anchor="w", pady=(6,1))
        cb_pri = ctk.CTkComboBox(frm, values=["Normal","Urgente","Crítico"], width=150)
        cb_pri.set("Normal"); cb_pri.pack(anchor="w")

        e_obs = fld("Observaciones / descripción del problema", ctk.CTkEntry,
                    placeholder_text="¿Por qué se necesita este repuesto?")

        def _guardar():
            desc = e_desc.get().strip()
            if not desc:
                messagebox.showwarning("Campo requerido", "La descripción es obligatoria.", parent=popup)
                return
            try: cant = int(e_cant.get().strip() or "1")
            except ValueError: cant = 1

            fecha_now = datetime.now().strftime("%d/%m/%Y %H:%M")
            fecha_iso = datetime.now().strftime("%Y-%m-%d")
            conn2 = get_db_connection(); c2 = conn2.cursor()
            c2.execute("""INSERT INTO pedidos_repuestos
                (descripcion, cantidad, uids_maquinas, origen, origen_ref_id,
                 estado, prioridad, observaciones, usuario_carga, fecha_carga, fecha_iso)
                VALUES (?,?,?,?,?,?,?,?,?,?,?)""",
                (desc, cant, e_uids.get().strip(), origen, origen_ref_id,
                 "Presupuesto pedido", cb_pri.get(),
                 e_obs.get().strip(), self.usuario_actual, fecha_now, fecha_iso))
            new_id = c2.lastrowid
            c2.execute("""INSERT INTO pedidos_historial
                (pedido_id, estado_anterior, estado_nuevo, usuario, fecha, notas)
                VALUES (?,?,?,?,?,?)""",
                (new_id, "", "Presupuesto pedido", self.usuario_actual,
                 fecha_now, f"Pedido creado desde {origen} — UID: {uid}"))
            conn2.commit(); conn2.close()
            popup.destroy()
            messagebox.showinfo("✅ Pedido creado",
                f"El pedido de '{desc}' fue creado.\n"
                "Podés verlo en la solapa 'Pedidos de Repuestos'.")
            self.after(100, self._status_tick)

        ctk.CTkButton(popup, text="💾  Crear Pedido", height=40,
                      font=("Arial", 12, "bold"), fg_color="#27ae60", hover_color="#1e8449",
                      command=_guardar).pack(pady=12, padx=18, fill="x")

    # ══════════════════════════════════════════════════════════════════════
    # FIN MÓDULO PEDIDOS
    # ══════════════════════════════════════════════════════════════════════

    def setup_seguimiento(self):
        """Panel de seguimiento de máquinas (lazy init)."""
        parent = self._panels["seguimiento"]

        # ── Header ────────────────────────────────────────────────────────
        hdr = ctk.CTkFrame(parent, fg_color=self.C_CARD, corner_radius=0, height=54)
        hdr.pack(fill="x"); hdr.pack_propagate(False)
        ctk.CTkLabel(hdr, text="🔔  Seguimiento de Máquinas",
                     font=("Arial", 16, "bold"),
                     text_color=self.C_GOLD).pack(side="left", padx=18, pady=12)
        ctk.CTkButton(hdr, text="➕  Nuevo Seguimiento", width=170, height=32,
                      font=("Arial", 11), fg_color="#27ae60", hover_color="#1e8449",
                      command=lambda: self._seg_popup_nuevo()).pack(side="right", padx=8, pady=10)
        ctk.CTkButton(hdr, text="📜  Historial Cerrados", width=170, height=32,
                      font=("Arial", 11), fg_color="#555", hover_color="#444",
                      command=self._seg_popup_historial).pack(side="right", padx=(0,4), pady=10)

        # ── Filtros ───────────────────────────────────────────────────────
        fbar = ctk.CTkFrame(parent, fg_color="#1a1a22", height=48)
        fbar.pack(fill="x"); fbar.pack_propagate(False)
        ctk.CTkLabel(fbar, text="Prioridad:", font=("Arial", 11),
                     text_color=self.C_MUTED).pack(side="left", padx=(12,2), pady=12)
        self._seg_f_pri = ctk.CTkComboBox(fbar, values=["Todas","Alta","Media","Baja"],
                                           width=110, font=("Arial", 11),
                                           command=lambda _: self._seg_actualizar())
        self._seg_f_pri.set("Todas"); self._seg_f_pri.pack(side="left", padx=4)
        ctk.CTkLabel(fbar, text="🔍", font=("Arial", 13),
                     text_color=self.C_MUTED).pack(side="left", padx=(10,2))
        self._seg_f_busq = ctk.CTkEntry(fbar, placeholder_text="UID, motivo...",
                                         width=200, font=("Arial", 11))
        self._seg_f_busq.pack(side="left", padx=4)
        self._seg_f_busq.bind("<KeyRelease>", lambda _: self._seg_actualizar())
        self._seg_lbl_total = ctk.CTkLabel(fbar, text="",
                                            font=("Arial", 10), text_color=self.C_MUTED)
        self._seg_lbl_total.pack(side="right", padx=14)

        # ── Lista ─────────────────────────────────────────────────────────
        self._seg_scroll = ctk.CTkScrollableFrame(parent, fg_color="transparent",
                                                   scrollbar_button_color=self.C_GOLD)
        self._seg_scroll.pack(fill="both", expand=True, padx=8, pady=6)
        self._seg_actualizar()

    def _seg_actualizar(self):
        """Recarga la lista de seguimientos activos."""
        if not hasattr(self, "_seg_scroll"): return
        pri   = self._seg_f_pri.get()  if hasattr(self, "_seg_f_pri")  else "Todas"
        busq  = self._seg_f_busq.get().strip().lower() if hasattr(self, "_seg_f_busq") else ""

        conn = get_db_connection(); c = conn.cursor()
        ph = "%s" if _USAR_POSTGRES else "?"
        cond_c, params_c = casino_filter(getattr(self, '_casino_actual_id', 0))

        clave = f"seguimientos_{_casino_codigo_activo}_{pri}_{busq}"
        rows = cache_get(clave)
        if rows is None:
            query = f"SELECT * FROM seguimientos WHERE estado='activo'{cond_c}"
            params = list(params_c)
            if pri != "Todas":
                query += f" AND prioridad={ph}"; params.append(pri)
            query += " ORDER BY CASE prioridad WHEN 'Alta' THEN 1 WHEN 'Media' THEN 2 ELSE 3 END, fecha_iso"
            c.execute(query, params)
            rows = c.fetchall()
            cache_set(clave, rows, ttl=20)
        conn.close()

        if busq:
            rows = [r for r in rows if any(busq in str(v).lower() for v in r)]

        for w in self._seg_scroll.winfo_children(): w.destroy()
        self._seg_lbl_total.configure(text=f"{len(rows)} activo(s)")

        if not rows:
            ctk.CTkLabel(self._seg_scroll,
                         text="✅  Sin máquinas en seguimiento.",
                         font=("Arial", 13), text_color=self.C_MUTED).pack(pady=40)
            return

        for row in rows:
            self._seg_dibujar_card(self._seg_scroll, row)

    def _seg_dibujar_card(self, parent, row):
        """Dibuja una card de seguimiento."""
        # Tomar solo las primeras 17 columnas (puede haber extras en PostgreSQL)
        row = row[:17]
        (sid, uid, fab, mod, sector, motivo, tipo, prioridad,
         inf_id, tec_orig, fecha_ini, fecha_iso, dias_est,
         estado, tec_cierre, fecha_cierre, notas_cierre) = row

        # Calcular antigüedad
        try:
            from datetime import date
            dias_abierto = (date.today() - date.fromisoformat(fecha_iso)).days if fecha_iso else 0
        except Exception:
            dias_abierto = 0

        urgente = dias_abierto >= 3

        color_pri = {"Alta": "#e74c3c", "Media": "#f39c12", "Baja": "#3498db"}.get(prioridad, "#888")
        color_card = "#2e1a1a" if urgente else "#1e1e2a"

        card = ctk.CTkFrame(parent, fg_color=color_card, corner_radius=8)
        card.pack(fill="x", pady=3, padx=2)

        # ── Fila superior ─────────────────────────────────────────────────
        f_top = ctk.CTkFrame(card, fg_color="transparent")
        f_top.pack(fill="x", padx=12, pady=(8, 2))

        ctk.CTkLabel(f_top, text=f"🎰  {uid}", font=("Arial", 14, "bold"),
                     text_color=self.C_GOLD, anchor="w").pack(side="left")

        if urgente:
            ctk.CTkLabel(f_top, text="⚠ URGENTE", font=("Arial", 9, "bold"),
                         text_color="#e74c3c").pack(side="left", padx=8)

        ctk.CTkLabel(f_top, text=f"  {prioridad}  ", font=("Arial", 10, "bold"),
                     fg_color=color_pri, text_color="white",
                     corner_radius=4).pack(side="right")
        ctk.CTkLabel(f_top, text=f"{dias_abierto}d abierto",
                     font=("Arial", 10), text_color="#888").pack(side="right", padx=8)

        # ── Datos ─────────────────────────────────────────────────────────
        f_dat = ctk.CTkFrame(card, fg_color="transparent")
        f_dat.pack(fill="x", padx=12, pady=2)
        campos = []
        if fab:     campos.append(("FABRICANTE", fab))
        if mod:     campos.append(("MODELO",     mod))
        if sector:  campos.append(("SECTOR",     sector))
        campos.append(("INICIO",  fecha_ini or ""))
        campos.append(("TÉCNICO", tec_orig or ""))

        for etiq, val in campos:
            fi = ctk.CTkFrame(f_dat, fg_color="transparent")
            fi.pack(side="left", padx=(0, 14))
            ctk.CTkLabel(fi, text=etiq, font=("Arial", 9), text_color="#666").pack(anchor="w")
            ctk.CTkLabel(fi, text=str(val), font=("Arial", 10), anchor="w").pack(anchor="w")

        # Motivo
        if motivo:
            ctk.CTkLabel(card, text=f"  📌  {motivo}", font=("Arial", 11),
                         text_color=self.C_MUTED, anchor="w").pack(anchor="w", padx=12, pady=(2,0))

        # ── Botones ───────────────────────────────────────────────────────
        ctk.CTkFrame(card, height=1, fg_color="#333").pack(fill="x", padx=10, pady=(4,0))
        f_btns = ctk.CTkFrame(card, fg_color="transparent")
        f_btns.pack(fill="x", padx=10, pady=(5, 8))

        ctk.CTkButton(f_btns, text="✅  Cerrar seguimiento", width=180, height=30,
                      font=("Arial", 10, "bold"), fg_color="#27ae60", hover_color="#1e8449",
                      command=lambda i=sid, u=uid: self._seg_popup_cerrar(i, u)).pack(side="left", padx=(0,6))

        ctk.CTkButton(f_btns, text="📍  Ver en plano", width=130, height=30,
                      font=("Arial", 10), fg_color="#2980b9", hover_color="#1a6fa8",
                      command=lambda u=uid: self._seg_ir_plano(u)).pack(side="left", padx=(0,6))

        ctk.CTkButton(f_btns, text="📋  Historial UID", width=130, height=30,
                      font=("Arial", 10), fg_color="#7d3c98", hover_color="#6c3483",
                      command=lambda u=uid: self._seg_ir_historial(u)).pack(side="left")

    def _seg_popup_nuevo(self, uid_pre=""):
        """Popup para crear un seguimiento manualmente."""
        popup = ctk.CTkToplevel(self)
        popup.title("🔔  Nuevo Seguimiento")
        popup.geometry("500x580")
        popup.resizable(False, False)
        popup.transient(self)
        popup.configure(fg_color=self.C_BG)
        x = (popup.winfo_screenwidth()  - 500) // 2
        y = (popup.winfo_screenheight() - 580) // 2
        popup.geometry(f"500x580+{x}+{y}")
        popup.after(50, popup.lift)

        ctk.CTkLabel(popup, text="🔔  Nuevo Seguimiento Manual",
                     font=("Arial", 13, "bold"), text_color=self.C_GOLD).pack(pady=(14, 8))

        frm = ctk.CTkFrame(popup, fg_color="transparent")
        frm.pack(fill="x", padx=20)

        # ── UID con lista embebida sin grab_set ────────────────────────
        ctk.CTkLabel(frm, text="UID *:", font=("Arial", 11), anchor="w").pack(anchor="w", pady=(6, 1))
        e_uid = ctk.CTkEntry(frm, placeholder_text="Escribí el número de máquina...", width=440)
        e_uid.pack(fill="x")
        if uid_pre: e_uid.insert(0, uid_pre)

        # Frame simple (no scrollable) para sugerencias — funciona con transient
        scr_sugs = ctk.CTkFrame(frm, fg_color="#1a1a22", corner_radius=6)
        _uid_valido = [False]

        def _actualizar_sugs(event=None):
            for w in scr_sugs.winfo_children():
                w.destroy()
            busq = e_uid.get().strip()
            _uid_valido[0] = busq in self.lista_uids_maestro
            if len(busq) < 2:
                scr_sugs.pack_forget()
                return
            sugs = [u for u in self.lista_uids_maestro if busq in u][:8]
            if not sugs:
                scr_sugs.pack_forget()
                return
            scr_sugs.pack(fill="x", pady=(2, 0))
            for s in sugs:
                def _sel(v=s):
                    e_uid.delete(0, "end")
                    e_uid.insert(0, v)
                    _uid_valido[0] = True
                    scr_sugs.pack_forget()
                    for w in scr_sugs.winfo_children(): w.destroy()
                ctk.CTkButton(scr_sugs, text=f"🎰  {s}", anchor="w",
                              fg_color="transparent", hover_color="#2980b9",
                              height=30, font=("Arial", 11),
                              command=_sel).pack(fill="x", padx=2, pady=1)

        e_uid.bind("<KeyRelease>", _actualizar_sugs)

        # ── Motivo ────────────────────────────────────────────────────
        ctk.CTkLabel(frm, text="Motivo *:", font=("Arial", 11), anchor="w").pack(anchor="w", pady=(10, 1))
        e_motivo = ctk.CTkEntry(frm, placeholder_text="¿Por qué se pone en seguimiento?", width=440)
        e_motivo.pack(fill="x")

        # ── Prioridad ─────────────────────────────────────────────────
        f_pri = ctk.CTkFrame(frm, fg_color="transparent"); f_pri.pack(fill="x", pady=(10, 0))
        ctk.CTkLabel(f_pri, text="Prioridad:", font=("Arial", 11),
                     text_color=self.C_MUTED).pack(side="left", padx=(0, 8))
        cb_pri = ctk.CTkComboBox(f_pri, values=["Alta", "Media", "Baja"], width=130)
        cb_pri.set("Media"); cb_pri.pack(side="left")

        # ── Técnico ───────────────────────────────────────────────────
        ctk.CTkLabel(frm, text="Técnico:", font=("Arial", 11), anchor="w").pack(anchor="w", pady=(10, 1))
        tecnicos_lista = [t[0] for t in self._obtener_tecnicos()]
        if not tecnicos_lista:
            tecnicos_lista = [self.usuario_actual]
        cb_tec = ctk.CTkComboBox(frm, values=tecnicos_lista, width=280, font=("Arial", 11))
        cb_tec.set(self.usuario_actual if self.usuario_actual in tecnicos_lista else tecnicos_lista[0])
        cb_tec.pack(anchor="w")

        # ── Guardar ───────────────────────────────────────────────────
        def _guardar():
            uid_v = e_uid.get().strip()
            mot_v = e_motivo.get().strip()

            if not uid_v:
                messagebox.showwarning("Campo requerido", "El UID es obligatorio.", parent=popup)
                return
            # Validar que el UID existe en la lista maestra
            if uid_v not in self.lista_uids_maestro:
                messagebox.showwarning("UID no válido",
                                       f"'{uid_v}' no existe en el sistema.\n"
                                       "Escribí las primeras cifras y seleccioná de la lista.",
                                       parent=popup)
                return
            if not mot_v:
                messagebox.showwarning("Campo requerido", "El motivo es obligatorio.", parent=popup)
                return

            # Buscar datos desde el Excel maestro
            fab, mod, sec = "", "", ""
            if hasattr(self, "df_maestro") and self.df_maestro is not None:
                try:
                    res = self.df_maestro[self.df_maestro.iloc[:, 0].astype(str).str.strip() == uid_v]
                    if not res.empty:
                        fab = str(res.iloc[0].get("FABRICANTE", ""))
                        mod = str(res.iloc[0].get("MODELO", ""))
                        sec = str(res.iloc[0].get("AREA", ""))
                except Exception:
                    pass

            fecha_now = datetime.now().strftime("%d/%m/%Y %H:%M")
            fecha_iso = datetime.now().strftime("%Y-%m-%d")
            conn2 = get_db_connection(); c2 = conn2.cursor()
            c2.execute("""INSERT INTO seguimientos
                (uid, fabricante, modelo, sector, motivo, tipo, prioridad,
                 tecnico_origen, fecha_inicio, fecha_iso, estado)
                VALUES (?,?,?,?,?,?,?,?,?,?,?)""",
                (uid_v, fab, mod, sec, mot_v, "manual", cb_pri.get(),
                 cb_tec.get(), fecha_now, fecha_iso, "activo"))
            conn2.commit(); conn2.close()
            backup_automatico()
            popup.destroy()
            self._seg_actualizar()
            self.after(100, self._status_tick)

        ctk.CTkButton(popup, text="💾  Guardar Seguimiento", height=42,
                      font=("Arial", 12, "bold"), fg_color="#27ae60", hover_color="#1e8449",
                      command=_guardar).pack(pady=14, padx=20, fill="x")

    def _seg_popup_cerrar(self, seg_id, uid):
        """Popup para cerrar un seguimiento activo."""
        popup = ctk.CTkToplevel(self)
        popup.title(f"Cerrar seguimiento — {uid}")
        popup.geometry("440x300")
        popup.resizable(False, False)
        popup.grab_set()
        popup.bind('<Escape>', lambda e: popup.destroy())
        popup.configure(fg_color=self.C_BG)
        x = (popup.winfo_screenwidth()  - 440) // 2
        y = (popup.winfo_screenheight() - 300) // 2
        popup.geometry(f"440x300+{x}+{y}")

        ctk.CTkLabel(popup, text=f"✅  Cerrar Seguimiento — {uid}",
                     font=("Arial", 13, "bold"), text_color=self.C_GOLD).pack(pady=(14,8))

        frm = ctk.CTkFrame(popup, fg_color="transparent")
        frm.pack(fill="x", padx=20)
        ctk.CTkLabel(frm, text="Técnico que cierra:", font=("Arial",11), anchor="w").pack(anchor="w")
        tecnicos = [t[0] for t in self._obtener_tecnicos()] or [self.usuario_actual]
        cb_tec = ctk.CTkComboBox(frm, values=tecnicos, width=280)
        cb_tec.set(self.usuario_actual if self.usuario_actual in tecnicos else tecnicos[0])
        cb_tec.pack(anchor="w", pady=(2,10))

        ctk.CTkLabel(frm, text="Notas de cierre (opcional):", font=("Arial",11), anchor="w").pack(anchor="w")
        e_notas = ctk.CTkEntry(frm, placeholder_text="Ej: Máquina verificada, funciona OK", width=380)
        e_notas.pack(fill="x", pady=(2,0))

        def _confirmar():
            fecha_c = datetime.now().strftime("%d/%m/%Y %H:%M")
            conn2 = get_db_connection(); c2 = conn2.cursor()
            c2.execute("""UPDATE seguimientos SET
                estado='cerrado', tecnico_cierre=?, fecha_cierre=?, notas_cierre=?
                WHERE id=?""",
                (cb_tec.get(), fecha_c, e_notas.get().strip(), seg_id))
            conn2.commit(); conn2.close()
            popup.destroy()
            self._seg_actualizar()
            self._status_tick()

        ctk.CTkButton(popup, text="✅  Confirmar Cierre", height=40,
                      font=("Arial", 12, "bold"), fg_color="#27ae60", hover_color="#1e8449",
                      command=_confirmar).pack(pady=16, padx=20, fill="x")

    def _seg_popup_historial(self):
        """Popup con seguimientos cerrados."""
        popup = ctk.CTkToplevel(self)
        popup.title("Historial de Seguimientos Cerrados")
        popup.geometry("700x520")
        popup.grab_set()
        popup.bind('<Escape>', lambda e: popup.destroy())
        popup.configure(fg_color=self.C_BG)

        ctk.CTkLabel(popup, text="📜  Seguimientos Cerrados",
                     font=("Arial", 13, "bold"), text_color=self.C_GOLD).pack(pady=12)

        scr = ctk.CTkScrollableFrame(popup, fg_color="transparent")
        scr.pack(fill="both", expand=True, padx=12, pady=8)

        conn = get_db_connection(); c = conn.cursor()
        c.execute("""SELECT uid,fabricante,modelo,motivo,prioridad,tecnico_origen,
                            fecha_inicio,tecnico_cierre,fecha_cierre,notas_cierre
                     FROM seguimientos WHERE estado='cerrado'
                     ORDER BY fecha_cierre DESC LIMIT 100""")
        rows = c.fetchall(); conn.close()

        if not rows:
            ctk.CTkLabel(scr, text="Sin seguimientos cerrados aún.",
                         font=("Arial",12), text_color=self.C_MUTED).pack(pady=30)
            return

        for (uid,fab,mod,motivo,pri,tec_o,f_ini,tec_c,f_cie,notas_c) in rows:
            color_pri = {"Alta":"#e74c3c","Media":"#f39c12","Baja":"#3498db"}.get(pri,"#888")
            f = ctk.CTkFrame(scr, fg_color=self.C_CARD, corner_radius=6)
            f.pack(fill="x", pady=2)
            f_top = ctk.CTkFrame(f, fg_color="transparent")
            f_top.pack(fill="x", padx=10, pady=(6,2))
            ctk.CTkLabel(f_top, text=f"🎰  {uid}", font=("Arial",12,"bold"),
                         text_color=self.C_GOLD, anchor="w").pack(side="left")
            ctk.CTkLabel(f_top, text=f"  {pri}  ", font=("Arial",9,"bold"),
                         fg_color=color_pri, text_color="white",
                         corner_radius=4).pack(side="right")
            f_det = ctk.CTkFrame(f, fg_color="transparent")
            f_det.pack(fill="x", padx=10, pady=(0,6))
            info = []
            if fab:   info.append(fab)
            if mod:   info.append(mod)
            if motivo: info.append(f"📌 {motivo}")
            ctk.CTkLabel(f_det, text="  ".join(info), font=("Arial",10),
                         text_color=self.C_MUTED, anchor="w").pack(anchor="w")
            cierre = f"✅ Cerrado por {tec_c or '?'} el {f_cie or '?'}"
            if notas_c: cierre += f" — {notas_c}"
            ctk.CTkLabel(f_det, text=cierre, font=("Arial",10),
                         text_color="#27ae60", anchor="w").pack(anchor="w")

    def _seg_ir_plano(self, uid):
        """Navega al plano y resalta la máquina por UID."""
        self._ir_a("plano")
        def _buscar():
            if hasattr(self, "ent_buscar_plano"):
                self.ent_buscar_plano.delete(0, "end")
                self.ent_buscar_plano.insert(0, uid)
                self._buscar_uid_desde_plano()
        # Esperar a que el panel termine de renderizarse (lazy init)
        self.after(350, _buscar)

    def _seg_ir_historial(self, uid):
        """Navega al historial filtrando por UID específico."""
        self._ir_a("historial")
        def _filtrar():
            if hasattr(self, "busc_hist"):
                self.busc_hist.delete(0, "end")
                self.busc_hist.insert(0, uid)
                self.actualizar_historial(reset_pagina=True)
        self.after(350, _filtrar)

    # ══════════════════════════════════════════════════════════════════════
    # FIN MÓDULO SEGUIMIENTO
    # ══════════════════════════════════════════════════════════════════════

    def _stock_limpiar_sel_informe(self):
        """Limpia el repuesto seleccionado en el form de carga."""
        if hasattr(self, "_informe_stock_item"):
            self._informe_stock_item[0] = None
        if hasattr(self, "_lbl_stock_sel_carga"):
            self._lbl_stock_sel_carga.configure(
                text="Sin repuesto vinculado", text_color=self.C_MUTED)

    def _stock_buscar_para_informe(self):
        """Popup de búsqueda de stock para vincular al informe en carga."""
        popup = ctk.CTkToplevel(self)
        popup.title("📦  Seleccionar repuesto del stock")
        popup.geometry("660x520")
        popup.grab_set()
        popup.bind('<Escape>', lambda e: popup.destroy())
        popup.configure(fg_color=self.C_BG)
        x = (popup.winfo_screenwidth()  - 660) // 2
        y = (popup.winfo_screenheight() - 520) // 2
        popup.geometry(f"660x520+{x}+{y}")

        ctk.CTkLabel(popup, text="📦  Seleccioná el repuesto que usaste",
                     font=("Arial", 13, "bold"), text_color=self.C_GOLD).pack(pady=(14, 8))

        # Barra de búsqueda
        f_busq = ctk.CTkFrame(popup, fg_color="transparent")
        f_busq.pack(fill="x", padx=16, pady=(0, 4))
        ctk.CTkLabel(f_busq, text="🔍", font=("Arial", 13)).pack(side="left", padx=(0, 6))
        e_busq = ctk.CTkEntry(f_busq, placeholder_text="Buscar por descripción, marca, tipo...",
                               font=("Arial", 11))
        e_busq.pack(side="left", fill="x", expand=True)

        lbl_ayuda = ctk.CTkLabel(popup, text="Escribí al menos 2 letras para buscar",
                                  font=("Arial", 9), text_color=self.C_MUTED)
        lbl_ayuda.pack(anchor="w", padx=18, pady=(0, 4))

        # Lista de resultados
        scr = ctk.CTkScrollableFrame(popup, fg_color="transparent")
        scr.pack(fill="both", expand=True, padx=12, pady=4)

        _timer = [None]

        def _cargar(filtro=""):
            for w in scr.winfo_children(): w.destroy()
            if filtro and len(filtro) < 2:
                ctk.CTkLabel(scr, text="Escribí al menos 2 letras...",
                             font=("Arial", 11), text_color=self.C_MUTED).pack(pady=20)
                return

            conn2 = get_db_connection(); c2 = conn2.cursor()
            if filtro:
                like = f"%{filtro}%"
                c2.execute("""SELECT id,descripcion,tipo,marca,modelo,
                                     ubicacion,estante,posicion,cajon,caja_num,
                                     cantidad,estado
                              FROM stock_items
                              WHERE cantidad>0
                              AND (descripcion LIKE ? OR marca LIKE ? OR tipo LIKE ? OR modelo LIKE ?)
                              ORDER BY descripcion LIMIT 25""",
                           (like, like, like, like))
            else:
                c2.execute("""SELECT id,descripcion,tipo,marca,modelo,
                                     ubicacion,estante,posicion,cajon,caja_num,
                                     cantidad,estado
                              FROM stock_items WHERE cantidad>0
                              ORDER BY descripcion LIMIT 25""")
            rows = c2.fetchall(); conn2.close()

            if not rows:
                ctk.CTkLabel(scr, text="Sin resultados.",
                             font=("Arial", 12), text_color=self.C_MUTED).pack(pady=30)
                return

            for (sid, sdesc, stipo, smarca, smod, subi,
                 sest, spos, scaj, scaja, scant, sest_str) in rows:

                if subi == "ESTANTE":
                    sloc = f"Est.{sest}{spos}" if spos else f"Est.{sest}"
                elif subi == "CAJON": sloc = f"Cajón {scaj}"
                elif subi == "CAJA":  sloc = f"Caja #{scaja}"
                else:                 sloc = subi

                color_est = {"Nuevo":"#27ae60","Funciona":"#3498db",
                             "Roto":"#e74c3c","Probar":"#f39c12"}.get(sest_str,"#888")

                f = ctk.CTkFrame(scr, fg_color=self.C_CARD, corner_radius=6)
                f.pack(fill="x", pady=2, padx=2)
                f_top = ctk.CTkFrame(f, fg_color="transparent")
                f_top.pack(fill="x", padx=10, pady=(6, 2))

                ctk.CTkLabel(f_top, text=sdesc, font=("Arial", 12, "bold"),
                             text_color=self.C_GOLD, anchor="w").pack(side="left")
                ctk.CTkLabel(f_top, text=f"×{scant}", font=("Arial", 12, "bold"),
                             text_color=self.C_GOLD_L).pack(side="right", padx=8)
                ctk.CTkLabel(f_top, text=f"  {sest_str}  ", font=("Arial", 9, "bold"),
                             fg_color=color_est, text_color="white",
                             corner_radius=4).pack(side="right")

                f_det = ctk.CTkFrame(f, fg_color="transparent")
                f_det.pack(fill="x", padx=10, pady=(0, 4))
                det = []
                if stipo:  det.append(stipo)
                if smarca: det.append(smarca)
                if smod:   det.append(smod)
                det.append(sloc)
                ctk.CTkLabel(f_det, text="   ".join(det), font=("Arial", 10),
                             text_color=self.C_MUTED, anchor="w").pack(side="left")

                def _seleccionar(i=sid, d=sdesc, loc=sloc, cant=scant):
                    self._informe_stock_item[0] = i
                    self._lbl_stock_sel_carga.configure(
                        text=f"✅  {d}  [{loc}]  ×{cant} disponible",
                        text_color="#27ae60")
                    popup.destroy()

                ctk.CTkButton(f_det, text="✔ Usar este", width=110, height=26,
                              font=("Arial", 10), fg_color="#27ae60", hover_color="#1e8449",
                              command=_seleccionar).pack(side="right")

        def _on_key(event=None):
            # Debounce: esperar 300ms antes de buscar
            if _timer[0]: popup.after_cancel(_timer[0])
            _timer[0] = popup.after(300, lambda: _cargar(e_busq.get().strip()))

        e_busq.bind("<KeyRelease>", _on_key)
        # NO cargar todo al abrir — esperar que el usuario escriba
        ctk.CTkLabel(scr, text="Escribí para buscar en el inventario...",
                     font=("Arial", 11), text_color=self.C_MUTED).pack(pady=30)

    def _stock_exportar_excel(self):
        """Exporta el stock actual a Excel aplicando los filtros activos del panel."""
        try:
            import openpyxl
            from openpyxl.styles import Font, PatternFill, Alignment
        except ImportError:
            messagebox.showerror("Módulo faltante",
                                 "Se necesita openpyxl:\n\npip install openpyxl")
            return

        from tkinter import filedialog
        ruta = filedialog.asksaveasfilename(
            title="Guardar inventario como...",
            defaultextension=".xlsx",
            filetypes=[("Excel", "*.xlsx")],
            initialfile=f"Stock_Repuestos_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx")
        if not ruta: return

        # Leer filtros actuales del panel
        tipo   = self._stock_f_tipo.get()   if hasattr(self, "_stock_f_tipo")   else "Todos"
        estado = self._stock_f_estado.get() if hasattr(self, "_stock_f_estado") else "Todos"
        ubic   = self._stock_f_ubic.get()   if hasattr(self, "_stock_f_ubic")   else "Todas"
        buscar = self._stock_f_buscar.get().strip().lower() if hasattr(self, "_stock_f_buscar") else ""

        conn = get_db_connection(); c = conn.cursor()
        query = "SELECT * FROM stock_items WHERE 1=1"
        params = []
        if tipo not in ("Todos", "— Seleccioná un tipo —", ""):
            query += " AND tipo=?"; params.append(tipo)
        if estado != "Todos":  query += " AND estado=?";    params.append(estado)
        if ubic   != "Todas":  query += " AND ubicacion=?"; params.append(ubic)
        query += " ORDER BY tipo, descripcion"
        c.execute(query, params); items = c.fetchall(); conn.close()

        if buscar:
            items = [i for i in items if any(buscar in str(v).lower() for v in i)]

        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Stock de Repuestos"

        # Estilo encabezado — fondo oscuro dorado
        hdr_fill = PatternFill("solid", fgColor="1A1A2E")
        hdr_font = Font(bold=True, color="C9A84C", size=11)
        cols = ["Descripción","Tipo","Marca","Modelo","Nº Parte","Nº Serie",
                "Ubicación","Detalle Ubic.","Estado","Cantidad","Stock Mín.","Notas","Ingreso"]
        ws.append(cols)
        for cell in ws[1]:
            cell.fill = hdr_fill; cell.font = hdr_font
            cell.alignment = Alignment(horizontal="center", vertical="center")
        ws.row_dimensions[1].height = 22

        col_widths = [35,20,15,18,15,15,12,14,10,10,10,30,14]
        for i, w in enumerate(col_widths, 1):
            ws.column_dimensions[ws.cell(1, i).column_letter].width = w

        # Colores por estado — fondos claros con texto oscuro legibles en Excel
        estilos_estado = {
            "Nuevo":    {"bg": "D6F0D6", "fg": "1A4D1A"},   # verde claro
            "Funciona": {"bg": "D6E8F7", "fg": "1A3A5C"},   # azul claro
            "Roto":     {"bg": "F7D6D6", "fg": "5C1A1A"},   # rojo claro
            "Probar":   {"bg": "FFF3CD", "fg": "664D00"},   # amarillo claro
        }

        for fila_n, row in enumerate(items, start=2):
            (sid, desc, tipo_, marca, modelo, num_parte, num_serie,
             ubi, est, pos, caj, caja, est_str, cant, mini, notas,
             fecha_ing, _) = row

            if ubi == "ESTANTE":   det = f"Est.{est} Pos.{pos}" if pos else f"Est.{est}"
            elif ubi == "CAJON":   det = f"Cajón {caj}"
            elif ubi == "CAJA":    det = f"Caja #{caja}"
            else:                  det = ""

            ws.append([desc, tipo_, marca, modelo, num_parte, num_serie,
                       ubi, det, est_str, cant, mini, notas, fecha_ing])

            estilo = estilos_estado.get(est_str)
            for cell in ws[ws.max_row]:
                cell.alignment = Alignment(vertical="center")
                if estilo:
                    cell.fill = PatternFill("solid", fgColor=estilo["bg"])
                    cell.font = Font(color=estilo["fg"], size=10)
                else:
                    cell.font = Font(color="222222", size=10)
                # Resaltar cantidad en rojo si está en stock mínimo
                if cell.column == 10 and mini and mini > 0 and cant <= mini:
                    cell.font = Font(color="CC0000", bold=True, size=10)

            # Alternar fila gris muy suave para filas sin color de estado
            if not estilo and fila_n % 2 == 0:
                for cell in ws[ws.max_row]:
                    cell.fill = PatternFill("solid", fgColor="F5F5F5")

        wb.save(ruta)
        messagebox.showinfo("Exportación completa",
                            f"✅  {len(items)} items exportados a:\n{ruta}")

    def _stock_popup_catalogo(self):
        """Popup para editar el catálogo de tipos y marcas de stock."""
        popup = ctk.CTkToplevel(self)
        popup.title("⚙ Catálogo de Stock")
        popup.geometry("560x580")
        popup.resizable(False, False)
        popup.grab_set()
        popup.configure(fg_color=self.C_BG)
        x = (popup.winfo_screenwidth()  - 560) // 2
        y = (popup.winfo_screenheight() - 580) // 2
        popup.geometry(f"560x580+{x}+{y}")

        ctk.CTkLabel(popup, text="⚙  Catálogo de Tipos y Marcas",
                     font=("Arial", 14, "bold"), text_color=self.C_GOLD).pack(pady=(14, 6))
        ctk.CTkLabel(popup,
                     text="Estos valores aparecen en los desplegables al agregar items de stock.",
                     font=("Arial", 10), text_color=self.C_MUTED).pack()

        # Tabs internas con CTkTabview
        tab = ctk.CTkTabview(popup, fg_color=self.C_CARD)
        tab.pack(fill="both", expand=True, padx=14, pady=10)
        tab.add("Tipos de Repuesto"); tab.add("Marcas")

        def _build_cat_tab(parent_tab, categoria):
            """Construye la UI de una categoría del catálogo."""
            scr = ctk.CTkScrollableFrame(parent_tab, fg_color="transparent", height=300)
            scr.pack(fill="both", expand=True, padx=8, pady=4)

            _rows_ref = [{}]  # dict id -> frame

            def _recargar():
                for w in scr.winfo_children(): w.destroy()
                _rows_ref[0] = {}
                conn2 = get_db_connection(); c2 = conn2.cursor()
                c2.execute("SELECT id, valor FROM stock_catalogos WHERE categoria=? ORDER BY orden,valor",
                           (categoria,))
                items = c2.fetchall(); conn2.close()
                for rid, val in items:
                    f = ctk.CTkFrame(scr, fg_color=self.C_CARD_H, corner_radius=4)
                    f.pack(fill="x", pady=2, padx=2)
                    ctk.CTkLabel(f, text=val, font=("Arial", 11),
                                 anchor="w").pack(side="left", padx=10, pady=6)
                    ctk.CTkButton(f, text="🗑", width=30, height=26,
                                  fg_color="#7b241c", hover_color="#922b21",
                                  font=("Arial", 10),
                                  command=lambda i=rid, v=val: _eliminar(i, v)).pack(side="right", padx=6, pady=4)

            def _eliminar(rid, val):
                # Verificar si hay items usando este valor
                conn2 = get_db_connection(); c2 = conn2.cursor()
                campo = "tipo" if categoria == "tipo" else "marca"
                c2.execute(f"SELECT COUNT(*) FROM stock_items WHERE {campo}=?", (val,))
                n = c2.fetchone()[0]; conn2.close()
                if n > 0:
                    messagebox.showwarning("En uso",
                        f"'{val}' está asignado a {n} item(s) del stock.\n"
                        "Cambiá esos items primero antes de eliminar.", parent=popup)
                    return
                if not messagebox.askyesno("Eliminar", f"¿Eliminar '{val}' del catálogo?",
                                           parent=popup): return
                conn2 = get_db_connection(); c2 = conn2.cursor()
                c2.execute("DELETE FROM stock_catalogos WHERE id=?", (rid,))
                conn2.commit(); conn2.close()
                _recargar()

            # Agregar nuevo valor
            f_add = ctk.CTkFrame(parent_tab, fg_color="transparent")
            f_add.pack(fill="x", padx=8, pady=(0, 8))
            e_new = ctk.CTkEntry(f_add, placeholder_text=f"Nuevo {'tipo' if categoria=='tipo' else 'marca'}...",
                                  width=340, font=("Arial", 11))
            e_new.pack(side="left", padx=(0, 8))

            def _agregar():
                val = e_new.get().strip()
                if not val: return
                conn2 = get_db_connection(); c2 = conn2.cursor()
                try:
                    c2.execute("INSERT INTO stock_catalogos (categoria,valor,orden) VALUES (?,?,?)",
                               (categoria, val, 999))
                    conn2.commit()
                except Exception:
                    messagebox.showwarning("Duplicado", f"'{val}' ya existe en el catálogo.", parent=popup)
                finally:
                    conn2.close()
                e_new.delete(0, "end")
                _recargar()

            ctk.CTkButton(f_add, text="➕ Agregar", width=100, height=32,
                          font=("Arial", 11), fg_color="#27ae60", hover_color="#1e8449",
                          command=_agregar).pack(side="left")
            e_new.bind("<Return>", lambda _: _agregar())

            _recargar()

        _build_cat_tab(tab.tab("Tipos de Repuesto"), "tipo")
        _build_cat_tab(tab.tab("Marcas"), "marca")

        def _cerrar_catalogo():
            # Refrescar el ComboBox de tipo en el panel stock con los valores actualizados
            if hasattr(self, "_stock_f_tipo"):
                nuevos_tipos = self._stock_get_catalogo("tipo")
                tipo_actual = self._stock_f_tipo.get()
                self._stock_f_tipo.configure(values=["— Seleccioná un tipo —"] + nuevos_tipos)
                # Si el tipo actual ya no existe, volver al resumen
                if tipo_actual not in nuevos_tipos and tipo_actual != "— Seleccioná un tipo —":
                    self._stock_f_tipo.set("— Seleccioná un tipo —")
                    self._stock_mostrar_resumen()
            popup.destroy()

        ctk.CTkButton(popup, text="✅  Cerrar", height=36,
                      font=("Arial", 11, "bold"),
                      fg_color=self.C_CARD, hover_color=self.C_CARD_H,
                      command=_cerrar_catalogo).pack(pady=(0, 12), padx=20, fill="x")
        popup.bind("<Escape>", lambda e: _cerrar_catalogo())




    # =========================================================================
    # HELPERS: MAESTRO DATA + MULTICHECK + UID MULTISELECT
    # =========================================================================

    def _maestro_sectores(self):
        try:
            if self.df_maestro is not None:
                return sorted(self.df_maestro["AREA"].dropna().unique().tolist())
        except: pass
        return []

    def _maestro_islas(self, sectores=None):
        try:
            if self.df_maestro is not None:
                df = self.df_maestro.copy()
                if sectores: df = df[df["AREA"].isin(sectores)]
                return sorted([str(int(v)) for v in df["ISLA"].dropna().unique()])
        except: pass
        return []

    def _maestro_marcas(self, sectores=None, islas=None):
        try:
            if self.df_maestro is not None:
                df = self.df_maestro.copy()
                if sectores: df = df[df["AREA"].isin(sectores)]
                if islas:
                    df = df[df["ISLA"].isin([float(i) for i in islas if str(i).replace('.','').isdigit()])]
                return sorted(df["FABRICANTE"].dropna().unique().tolist())
        except: pass
        return []

    def _get_cat_opciones(self, categoria):
        try:
            conn = get_db_connection(); c = conn.cursor()
            c.execute("SELECT opcion FROM tareas_cats_opciones WHERE categoria=? AND activa=1 ORDER BY orden", (categoria,))
            rows = c.fetchall(); conn.close()
            return [r[0] for r in rows]
        except: return []

    def _make_multicheck(self, parent, opciones, label="", presel=None, height=110):
        presel = [str(p) for p in (presel or [])]
        frame = ctk.CTkFrame(parent, fg_color="#111122", corner_radius=6)
        if label:
            ctk.CTkLabel(frame, text=label, font=("Arial",10,"bold"),
                         text_color="#c9a84c").pack(anchor="w", padx=6, pady=(4,2))
        scroll = ctk.CTkScrollableFrame(frame, fg_color="transparent", height=height)
        scroll.pack(fill="x", padx=4, pady=(0,2))
        vars_map = {}

        def _build(ops):
            for w in scroll.winfo_children(): w.destroy()
            vars_map.clear()
            for op in ops:
                var = ctk.BooleanVar(value=(str(op) in presel))
                vars_map[str(op)] = var
                ctk.CTkCheckBox(scroll, text=str(op), variable=var, font=("Arial",10)).pack(anchor="w", padx=4, pady=1)

        _build(opciones)
        f_btns = ctk.CTkFrame(frame, fg_color="transparent"); f_btns.pack(fill="x", padx=4, pady=(0,4))
        ctk.CTkButton(f_btns, text="Todos", width=55, height=22, font=("Arial",9), fg_color="#2c3e50",
                      command=lambda: [v.set(True) for v in vars_map.values()]).pack(side="left", padx=2)
        ctk.CTkButton(f_btns, text="Ninguno", width=62, height=22, font=("Arial",9), fg_color="#2c3e50",
                      command=lambda: [v.set(False) for v in vars_map.values()]).pack(side="left", padx=2)

        def get_selected(): return [k for k, v in vars_map.items() if v.get()]
        def rebuild(new_ops, new_presel=None):
            nonlocal presel
            presel = [str(p) for p in (new_presel or [])]
            _build(new_ops)

        return frame, get_selected, rebuild

    def _make_uid_multiselect(self, parent, win, preselected=None, label="UIDs"):
        _uids = list(preselected or [])
        frame = ctk.CTkFrame(parent, fg_color="#111122", corner_radius=6)
        ctk.CTkLabel(frame, text=label, font=("Arial",10,"bold"),
                     text_color="#c9a84c").pack(anchor="w", padx=6, pady=(4,2))
        f_lista = ctk.CTkFrame(frame, fg_color="transparent"); f_lista.pack(fill="x", padx=6, pady=2)

        def _render():
            for w in f_lista.winfo_children(): w.destroy()
            if not _uids:
                ctk.CTkLabel(f_lista, text="Sin UIDs", font=("Arial",9), text_color="#555").pack(anchor="w"); return
            for u in list(_uids):
                fr = ctk.CTkFrame(f_lista, fg_color="transparent"); fr.pack(fill="x", pady=1)
                ctk.CTkLabel(fr, text=f"  {u}", font=("Arial",9), text_color="#aaaaaa", anchor="w").pack(side="left")
                ctk.CTkButton(fr, text="x", width=20, height=16, fg_color="#4a1010",
                              command=lambda uu=u: [_uids.remove(uu), _render()]).pack(side="right")
        _render()

        f_inp = ctk.CTkFrame(frame, fg_color="transparent"); f_inp.pack(fill="x", padx=6, pady=(0,6))
        ent = ctk.CTkEntry(f_inp, placeholder_text="Buscar UID...", width=220); ent.pack(side="left", padx=(0,4))
        ent.bind("<KeyRelease>", lambda e: self.filtrar_uids(e, ent, win))

        def _add():
            u = ent.get().strip()
            if u and u not in _uids: _uids.append(u); ent.delete(0,"end"); _render()

        ent.bind("<Return>", lambda e: _add())
        ctk.CTkButton(f_inp, text="+", width=30, height=28, fg_color="#27ae60", command=_add).pack(side="left")
        return frame, lambda: list(_uids)

    # =========================================================================
    # MODULO: TAREAS PROGRAMADAS - VISTA TECNICOS
    # =========================================================================

    def setup_tareas_ver(self):
        p = self._panels["tareas_ver"]

        # ── Header ────────────────────────────────────────────────
        f_head = ctk.CTkFrame(p, fg_color="#1a1a2e", corner_radius=0, height=56)
        f_head.pack(fill="x"); f_head.pack_propagate(False)
        ctk.CTkLabel(f_head, text="TAREAS PROGRAMADAS",
                     font=("Arial",18,"bold"), text_color="#c9a84c").pack(side="left", padx=20, pady=12)
        ctk.CTkButton(f_head, text="📁 Historial", height=34, width=110,
                      fg_color="#555",
                      command=self._tareas_ver_historial_completo).pack(side="right", padx=4, pady=10)

        # ── Layout principal: calendario izquierda, tareas derecha ─
        f_main = ctk.CTkFrame(p, fg_color="transparent")
        f_main.pack(fill="both", expand=True)

        # Panel calendario
        f_cal = ctk.CTkFrame(f_main, fg_color="#111122", width=280, corner_radius=0)
        f_cal.pack(side="left", fill="y", padx=(8,4), pady=8)
        f_cal.pack_propagate(False)

        # Navegación mes
        from datetime import date as _date, timedelta as _td
        import calendar as _cal
        self._tv_cal_fecha = [_date.today().year, _date.today().month]

        f_nav = ctk.CTkFrame(f_cal, fg_color="transparent"); f_nav.pack(fill="x", padx=4, pady=(8,4))
        self._tv_lbl_mes = ctk.CTkLabel(f_nav, text="", font=("Arial",12,"bold"), text_color="#c9a84c")
        self._tv_lbl_mes.pack(side="left", expand=True)
        ctk.CTkButton(f_nav, text="◀", width=28, height=28, fg_color="#333",
                      command=lambda: self._tv_cal_navegar(-1)).pack(side="left", padx=2)
        ctk.CTkButton(f_nav, text="▶", width=28, height=28, fg_color="#333",
                      command=lambda: self._tv_cal_navegar(1)).pack(side="left", padx=2)

        # Grid días semana
        dias_sem = ["L","M","X","J","V","S","D"]
        f_sem = ctk.CTkFrame(f_cal, fg_color="transparent"); f_sem.pack(fill="x", padx=4)
        for d in dias_sem:
            ctk.CTkLabel(f_sem, text=d, font=("Arial",10,"bold"), text_color="#888",
                         width=32, anchor="center").pack(side="left", padx=1)

        # Frame del calendario (días)
        self._tv_cal_grid = ctk.CTkFrame(f_cal, fg_color="transparent")
        self._tv_cal_grid.pack(fill="x", padx=4, pady=4)

        # Panel derecho: solapas + lista
        f_der = ctk.CTkFrame(f_main, fg_color="transparent")
        f_der.pack(side="left", fill="both", expand=True, padx=(0,8), pady=8)

        # Solapas
        f_tabs = ctk.CTkFrame(f_der, fg_color="#111122", height=40)
        f_tabs.pack(fill="x"); f_tabs.pack_propagate(False)
        self._tv_solapa_actual = ctk.StringVar(value="hoy")

        def _mk_tab(text, key):
            btn = ctk.CTkButton(f_tabs, text=text, width=110, height=36,
                                fg_color="#1a1a2e" if key!="hoy" else "#c9a84c",
                                text_color="#888" if key!="hoy" else "#000",
                                font=("Arial",11,"bold"), corner_radius=0,
                                command=lambda k=key: self._tv_cambiar_solapa(k))
            btn.pack(side="left", padx=1)
            return btn

        self._tv_tab_btns = {
            "hoy":     _mk_tab("🔴 Hoy", "hoy"),
            "semana":  _mk_tab("📅 Esta semana", "semana"),
            "todo":    _mk_tab("📋 Todo", "todo"),
        }

        self._tv_scroll = ctk.CTkScrollableFrame(f_der, fg_color="#0d0d1a")
        self._tv_scroll.pack(fill="both", expand=True, pady=(4,0))

        self._tv_tareas_cache = {}  # fechas con tareas para el calendario
        self._tareas_ver_recargar()

    def _tv_cal_navegar(self, delta):
        y, m = self._tv_cal_fecha
        m += delta
        if m > 12: m = 1;  y += 1
        if m < 1:  m = 12; y -= 1
        self._tv_cal_fecha = [y, m]
        self._tv_cal_render()

    def _tv_cal_render(self):
        """Dibuja el calendario con puntos de color en días con tareas."""
        import calendar as _cal
        from datetime import date as _date
        for w in self._tv_cal_grid.winfo_children(): w.destroy()
        y, m = self._tv_cal_fecha
        meses = ["Enero","Febrero","Marzo","Abril","Mayo","Junio",
                 "Julio","Agosto","Septiembre","Octubre","Noviembre","Diciembre"]
        self._tv_lbl_mes.configure(text=f"{meses[m-1]} {y}")
        hoy = _date.today()

        # Primer día de la semana (0=lunes)
        primer_dia, dias_en_mes = _cal.monthrange(y, m)

        col = primer_dia  # 0=lun
        row = 0
        for dia in range(1, dias_en_mes + 1):
            fecha_str = f"{dia:02d}/{m:02d}/{y}"
            fecha_iso = f"{y}-{m:02d}-{dia:02d}"
            es_hoy = (y == hoy.year and m == hoy.month and dia == hoy.day)

            # Color del punto según tareas
            tareas_dia = self._tv_tareas_cache.get(fecha_iso, [])
            tiene_pendiente = any(t["estado"] in ("Pendiente","En curso") for t in tareas_dia)
            tiene_completada = bool(tareas_dia) and not tiene_pendiente

            if es_hoy and tiene_pendiente:
                bg = "#c0392b"; tc = "#fff"
            elif es_hoy:
                bg = "#8e44ad"; tc = "#fff"
            elif tiene_pendiente:
                bg = "#e67e22"; tc = "#fff"
            elif tiene_completada:
                bg = "#27ae60"; tc = "#fff"
            else:
                bg = "#1a1a2e"; tc = "#aaa"

            btn = ctk.CTkButton(
                self._tv_cal_grid, text=str(dia), width=32, height=32,
                fg_color=bg, text_color=tc, font=("Arial",10,"bold"),
                corner_radius=16 if es_hoy else 6,
                command=lambda fd=fecha_str, fi=fecha_iso: self._tv_cal_click(fd, fi)
            )
            btn.grid(row=row, column=col, padx=1, pady=1)
            col += 1
            if col > 6: col = 0; row += 1

        # Leyenda — destruir la anterior si existe
        if hasattr(self, '_tv_cal_leyenda') and self._tv_cal_leyenda.winfo_exists():
            self._tv_cal_leyenda.destroy()
        self._tv_cal_leyenda = ctk.CTkFrame(self._tv_cal_grid.master, fg_color="transparent")
        self._tv_cal_leyenda.pack(fill="x", padx=4, pady=(8,4))
        for color, txt in [("#c0392b","Hoy+pend"),("#e67e22","Pendiente"),
                           ("#27ae60","Completada"),("#8e44ad","Hoy")]:
            ctk.CTkLabel(self._tv_cal_leyenda, text="●", font=("Arial",12), text_color=color).pack(side="left")
            ctk.CTkLabel(self._tv_cal_leyenda, text=txt+" ", font=("Arial",8), text_color="#666").pack(side="left")

    def _tv_cal_click(self, fecha_str, fecha_iso):
        """Popup con tareas del día clickeado."""
        tareas_dia = self._tv_tareas_cache.get(fecha_iso, [])
        if not tareas_dia:
            messagebox.showinfo("Sin tareas", f"No hay tareas el {fecha_str}")
            return
        from datetime import date as _date
        hoy_iso = _date.today().strftime("%Y-%m-%d")
        es_hoy = fecha_iso == hoy_iso

        pop = ctk.CTkToplevel(self); pop.title(f"Tareas — {fecha_str}")
        pop.geometry("620x520"); pop.grab_set(); pop.bind("<Escape>", lambda e: pop.destroy())
        x=(pop.winfo_screenwidth()-620)//2; y=(pop.winfo_screenheight()-520)//2
        pop.geometry(f"620x520+{x}+{y}")
        ctk.CTkLabel(pop, text=f"📅  Tareas del {fecha_str}",
                     font=("Arial",14,"bold"), text_color="#c9a84c").pack(pady=(12,6))

        sc = ctk.CTkScrollableFrame(pop, fg_color="#0d0d1a")
        sc.pack(fill="both", expand=True, padx=8, pady=4)
        colores_estado = {"Pendiente":"#e67e22","En curso":"#3498db","Completada":"#27ae60","Cancelada":"#7f8c8d","Postergada":"#8e44ad"}
        turno_actual = self._turno_automatico()

        for t in tareas_dia:
            card = ctk.CTkFrame(sc, fg_color="#1a1a2e", corner_radius=8,
                                border_width=2, border_color=colores_estado.get(t["estado"],"#444"))
            card.pack(fill="x", pady=4, padx=4)
            f_t = ctk.CTkFrame(card, fg_color="transparent"); f_t.pack(fill="x", padx=10, pady=(8,4))
            ctk.CTkLabel(f_t, text=t["titulo"], font=("Arial",12,"bold")).pack(side="left")
            ctk.CTkLabel(f_t, text=f"  [{t['estado']}]", font=("Arial",10),
                         text_color=colores_estado.get(t["estado"],"#888")).pack(side="left")
            ctk.CTkLabel(f_t, text=t.get("turnos",""), font=("Arial",9),
                         text_color="#888").pack(side="right")
            if t.get("desc"):
                ctk.CTkLabel(card, text=t["desc"], font=("Arial",10), text_color="#aaa",
                             wraplength=560, anchor="w").pack(anchor="w", padx=10, pady=(0,4))
            f_b = ctk.CTkFrame(card, fg_color="transparent"); f_b.pack(fill="x", padx=10, pady=(4,8))
            puede_completar = es_hoy and t["estado"] in ("Pendiente","En curso")
            if puede_completar:
                ctk.CTkButton(f_b, text="✅ COMPLETAR", width=130, height=34,
                              fg_color="#27ae60", font=("Arial",11,"bold"),
                              command=lambda tid=t["id"]: [pop.destroy(), self._tareas_completar_popup(tid,None)]).pack(side="left", padx=4)
            elif t["estado"] in ("Pendiente","En curso"):
                ctk.CTkLabel(f_b, text="🔒 Solo se puede completar el día de la tarea",
                             font=("Arial",9), text_color="#e67e22").pack(side="left", padx=4)

        ctk.CTkButton(pop, text="Cerrar", height=34, fg_color="#555",
                      command=pop.destroy).pack(pady=8, padx=16, fill="x")

    def _tv_cambiar_solapa(self, key):
        self._tv_solapa_actual.set(key)
        colores = {"hoy":("#c9a84c","#000"), "semana":("#2980b9","#fff"), "todo":("#555","#fff")}
        for k, btn in self._tv_tab_btns.items():
            fg, tc = colores.get(k, ("#1a1a2e","#888"))
            btn.configure(fg_color=fg if k==key else "#1a1a2e",
                          text_color=tc if k==key else "#888")
        self._tareas_ver_recargar()

    def _tareas_ver_historial_completo(self):
        """Muestra todas las tareas completadas."""
        conn = get_db_connection(); c = conn.cursor()
        c.execute("""SELECT t.id, t.titulo, t.categoria, t.fechas,
                            COUNT(tc.id) as veces,
                            MAX(tc.fecha) as ultima
                     FROM tareas_programadas t
                     LEFT JOIN tareas_completadas tc ON tc.tarea_id=t.id
                     WHERE t.estado='Completada'
                     GROUP BY t.id ORDER BY ultima DESC LIMIT 200""")
        rows = c.fetchall(); conn.close()
        pop = ctk.CTkToplevel(self); pop.title("Historial de Tareas Completadas")
        pop.geometry("700x520"); pop.grab_set(); pop.bind("<Escape>", lambda e: pop.destroy())
        x=(pop.winfo_screenwidth()-700)//2; y=(pop.winfo_screenheight()-520)//2
        pop.geometry(f"700x520+{x}+{y}")
        ctk.CTkLabel(pop, text="📁 Historial de Tareas Completadas",
                     font=("Arial",14,"bold"), text_color="#c9a84c").pack(pady=(12,6))
        if not rows:
            ctk.CTkLabel(pop, text="Sin tareas completadas aún.", font=("Arial",11), text_color="#555").pack(pady=20)
        else:
            sc = ctk.CTkScrollableFrame(pop, fg_color="#0d0d1a")
            sc.pack(fill="both", expand=True, padx=8, pady=4)
            for tid, titulo, cat, fechas, veces, ultima in rows:
                f_r = ctk.CTkFrame(sc, fg_color="#1a1a2e", corner_radius=6); f_r.pack(fill="x", pady=3, padx=4)
                f_l = ctk.CTkFrame(f_r, fg_color="transparent"); f_l.pack(side="left", fill="both", expand=True, padx=10, pady=6)
                ctk.CTkLabel(f_l, text=titulo, font=("Arial",11,"bold"), anchor="w").pack(anchor="w")
                ctk.CTkLabel(f_l, text=f"{cat}  |  Completada {veces} vez/veces  |  Última: {ultima or '—'}",
                             font=("Arial",9), text_color="#888", anchor="w").pack(anchor="w")
                ctk.CTkButton(f_r, text="Historial", width=90, height=28, fg_color="#555",
                              command=lambda t=tid, tt=titulo: [pop.destroy(), self._tareas_ver_historial(t, tt)]).pack(side="right", padx=8, pady=8)
        ctk.CTkButton(pop, text="Cerrar", height=34, fg_color="#555", command=pop.destroy).pack(pady=8, padx=16, fill="x")

    def _tareas_ver_recargar(self):
        if not hasattr(self,"_tv_scroll"): return
        from datetime import date as _date, timedelta as _td
        hoy = _date.today()
        hoy_iso = hoy.strftime("%Y-%m-%d")
        solapa = self._tv_solapa_actual.get() if hasattr(self,"_tv_solapa_actual") else "hoy"

        # Cargar TODAS las tareas activas para el calendario
        conn = get_db_connection(); c = conn.cursor()
        c.execute("""SELECT id,titulo,descripcion,categoria,uid_refs,fecha_inicio,fecha_fin,
                            fechas,turno_asignado,estado,creado_por,sector,marca,isla_refs,
                            subtipo,turnos_csv
                     FROM tareas_programadas
                     WHERE estado NOT IN ('Completada','Cancelada')
                     ORDER BY CASE estado WHEN 'Pendiente' THEN 0 WHEN 'En curso' THEN 1 ELSE 2 END, id DESC LIMIT 200""")
        todas = c.fetchall(); conn.close()

        # Construir cache para el calendario {fecha_iso: [tareas]}
        self._tv_tareas_cache = {}
        def _registrar(fecha_iso, info):
            if fecha_iso not in self._tv_tareas_cache:
                self._tv_tareas_cache[fecha_iso] = []
            self._tv_tareas_cache[fecha_iso].append(info)

        tareas_filtradas = []
        turno_actual = self._turno_automatico()

        for tarea in todas:
            tid,titulo,desc,cat,uid_refs,f_ini,f_fin,fechas,turno_asig,estado,creado,sector,marca,isla_refs,subtipo,turnos_csv = tarea
            turnos_list = [t.strip() for t in (turnos_csv or turno_asig or "").split(",") if t.strip()]
            info = {"id":tid,"titulo":titulo,"desc":desc,"estado":estado,
                    "turnos":", ".join(turnos_list) if turnos_list else "Todos",
                    "fechas":fechas,"f_ini":f_ini,"f_fin":f_fin,
                    "cat":cat,"uid_refs":uid_refs,"sector":sector,
                    "marca":marca,"isla_refs":isla_refs,"subtipo":subtipo}

            # Registrar en calendario
            if fechas:
                for fd in [f.strip() for f in fechas.split(",") if f.strip()]:
                    try:
                        from datetime import datetime as _dt
                        dt = _dt.strptime(fd, "%d/%m/%Y")
                        _registrar(dt.strftime("%Y-%m-%d"), info)
                    except: pass
            elif f_ini:
                try:
                    from datetime import datetime as _dt
                    dt = _dt.strptime(f_ini, "%d/%m/%Y")
                    _registrar(dt.strftime("%Y-%m-%d"), info)
                except: pass
            else:
                _registrar(hoy_iso, info)

            # Filtrar para la lista según solapa
            es_hoy_tarea = hoy_iso in self._tv_tareas_cache and any(t["id"]==tid for t in self._tv_tareas_cache.get(hoy_iso,[]))
            if solapa == "hoy" and not es_hoy_tarea and fechas:
                continue
            if solapa == "semana":
                fin_semana = (hoy + _td(days=7)).strftime("%Y-%m-%d")
                en_semana = any(
                    hoy_iso <= k <= fin_semana
                    for k, ts in self._tv_tareas_cache.items()
                    if any(t["id"]==tid for t in ts)
                )
                if not en_semana and fechas: continue
            tareas_filtradas.append((tarea, info))

        # Render calendario
        self._tv_cal_render()

        # Render lista
        for w in self._tv_scroll.winfo_children(): w.destroy()
        colores_estado = {"Pendiente":"#e67e22","En curso":"#3498db","Completada":"#27ae60","Cancelada":"#7f8c8d","Postergada":"#8e44ad"}

        if not tareas_filtradas:
            msg = {"hoy":"No hay tareas para hoy ✅","semana":"No hay tareas esta semana","todo":"No hay tareas cargadas"}
            ctk.CTkLabel(self._tv_scroll, text=msg.get(solapa,"Sin tareas"),
                         font=("Arial",13), text_color="#555").pack(pady=40)
            return

        for tarea, info in tareas_filtradas:
            tid,titulo,desc,cat,uid_refs,f_ini,f_fin,fechas,turno_asig,estado,creado,sector,marca,isla_refs,subtipo,turnos_csv = tarea
            turnos_list = [t.strip() for t in (turnos_csv or turno_asig or "").split(",") if t.strip()]
            es_mi_turno = not turnos_list or turno_actual in turnos_list
            color_borde = colores_estado.get(estado,"#444")
            fg_card = "#1a2a1a" if (es_mi_turno and estado=="Pendiente") else "#1c1c2e"

            card = ctk.CTkFrame(self._tv_scroll, fg_color=fg_card, border_width=2,
                                border_color=color_borde, corner_radius=8)
            card.pack(fill="x", padx=6, pady=4)

            if es_mi_turno and estado=="Pendiente":
                ctk.CTkLabel(card, text=f"⚡ TAREA DE TU TURNO ({turno_actual})",
                             font=("Arial",9,"bold"), text_color="#f1c40f",
                             fg_color="#2d2d00", corner_radius=4).pack(fill="x", padx=10, pady=(6,0))

            f_ch = ctk.CTkFrame(card, fg_color="transparent"); f_ch.pack(fill="x", padx=10, pady=(6,2))
            ctk.CTkLabel(f_ch, text=titulo, font=("Arial",13,"bold"), text_color="#e0e0e0").pack(side="left")
            ctk.CTkLabel(f_ch, text=f"  [{estado}]", font=("Arial",11), text_color=color_borde).pack(side="left", padx=4)
            turnos_txt = ", ".join(turnos_list) if turnos_list else "Todos los turnos"
            ctk.CTkLabel(f_ch, text=turnos_txt, font=("Arial",10), text_color="#888").pack(side="right")

            # Info compacta
            partes = [cat]
            if subtipo:   partes.append(subtipo)
            if sector:    partes.append(f"Sector: {sector}")
            if isla_refs: partes.append(f"Islas: {isla_refs}")
            if uid_refs:  partes.append(f"UIDs: {uid_refs}")
            ctk.CTkLabel(card, text="  |  ".join(partes), font=("Arial",10),
                         text_color="#aaaaaa", wraplength=800, anchor="w").pack(anchor="w", padx=12, pady=(0,2))

            # Fechas
            if fechas:
                fechas_list = [f.strip() for f in fechas.split(",") if f.strip()]
                ctk.CTkLabel(card, text=f"📅  {', '.join(fechas_list)}",
                             font=("Arial",10,"bold"), text_color="#3498db", anchor="w").pack(anchor="w", padx=12, pady=(0,2))
            elif f_ini:
                ctk.CTkLabel(card, text=f"📅  {f_ini}{' → '+f_fin if f_fin else ''}",
                             font=("Arial",10), text_color="#3498db", anchor="w").pack(anchor="w", padx=12, pady=(0,2))

            if desc:
                ctk.CTkLabel(card, text=desc, font=("Arial",10), text_color="#cccccc",
                             wraplength=800, anchor="w").pack(anchor="w", padx=12, pady=(0,4))

            # Observaciones guardadas
            conn_obs = get_db_connection(); c_obs = conn_obs.cursor()
            c_obs.execute("SELECT observacion, motivo_postergacion, postergada_por FROM tareas_programadas WHERE id=?", (tid,))
            obs_row = c_obs.fetchone(); conn_obs.close()
            if obs_row and obs_row[0] and obs_row[0].strip():
                f_obs = ctk.CTkFrame(card, fg_color="#1a001a" if obs_row[1] else "#1a1000", corner_radius=6)
                f_obs.pack(fill="x", padx=10, pady=(0,4))
                icono = "⏸" if obs_row[1] else "📝"
                ctk.CTkLabel(f_obs, text=f"{icono} Observaciones:",
                             font=("Arial",9,"bold"), text_color="#c9a84c" if obs_row[1] else "#e67e22",
                             anchor="w").pack(anchor="w", padx=8, pady=(4,2))
                for linea in obs_row[0].strip().split("\n"):
                    if linea.strip():
                        ctk.CTkLabel(f_obs, text=linea, font=("Arial",9), text_color="#aaa",
                                     anchor="w", wraplength=800).pack(anchor="w", padx=12, pady=1)
                ctk.CTkFrame(f_obs, height=4, fg_color="transparent").pack()

            # Subtareas
            conn2 = get_db_connection(); c2 = conn2.cursor()
            c2.execute("SELECT id,titulo,division_tipo,division_valor,estado,dia,turnos_sub FROM tareas_subtareas WHERE tarea_id=? ORDER BY orden",(tid,))
            subs = c2.fetchall(); conn2.close()
            if subs:
                f_subs = ctk.CTkFrame(card, fg_color="#111122", corner_radius=6)
                f_subs.pack(fill="x", padx=10, pady=(0,6))
                completadas_s = sum(1 for s in subs if s[4]=="Completada")
                ctk.CTkLabel(f_subs, text=f"  Subtareas: {completadas_s}/{len(subs)} completadas",
                             font=("Arial",9,"bold"), text_color="#888").pack(anchor="w", padx=8, pady=(4,2))
                for sub in subs:
                    sid,stitulo,sdiv_t,sdiv_v,sestado,sdia,sturnos = sub
                    icon = "✅" if sestado=="Completada" else "⏳"
                    f_sub = ctk.CTkFrame(f_subs, fg_color="transparent"); f_sub.pack(fill="x", padx=8, pady=1)
                    div = f"[{sdiv_t}: {sdiv_v}] " if sdiv_t else ""
                    dia_txt = f"{sdia} " if sdia else ""
                    ctk.CTkLabel(f_sub, text=f"{icon} {div}{stitulo} {dia_txt}",
                                 font=("Arial",10), text_color="#aaaaaa", anchor="w").pack(side="left", fill="x", expand=True)
                    if sestado=="Pendiente" and estado not in ("Completada","Cancelada"):
                        ctk.CTkButton(f_sub, text="Completar", width=100, height=26,
                                      font=("Arial",9), fg_color="#27ae60",
                                      command=lambda t=tid,s=sid: self._tareas_completar_popup(t,s)).pack(side="right", padx=4)
                    ctk.CTkButton(f_sub, text="📎", width=32, height=26,
                                  font=("Arial",10), fg_color="#16a085",
                                  command=lambda t=tid,s=sid,st=stitulo: self._tareas_archivos_popup(t,s,st)).pack(side="right", padx=2)

            # Indicador de archivos
            conn_a = get_db_connection(); c_a = conn_a.cursor()
            c_a.execute("SELECT COUNT(*) FROM tareas_archivos WHERE tarea_id=?", (tid,))
            cant_arch = c_a.fetchone()[0]; conn_a.close()
            if cant_arch:
                ctk.CTkLabel(card, text=f"📎 {cant_arch} archivo{'s' if cant_arch>1 else ''} adjunto{'s' if cant_arch>1 else ''}",
                             font=("Arial",9,"bold"), text_color="#16a085", anchor="w").pack(anchor="w", padx=12, pady=(0,2))

            # Botones
            f_btn = ctk.CTkFrame(card, fg_color="transparent"); f_btn.pack(fill="x", padx=10, pady=(4,10))
            # Solo puede completar si es hoy o no tiene fechas
            tiene_fechas = bool(fechas or f_ini)
            puede_hoy = not tiene_fechas or hoy_iso in [k for k,ts in self._tv_tareas_cache.items() if any(t["id"]==tid for t in ts)]
            if estado in ("Pendiente","En curso"):
                if puede_hoy:
                    ctk.CTkButton(f_btn, text="✅ COMPLETAR TAREA", width=180, height=36,
                                  font=("Arial",11,"bold"), fg_color="#27ae60",
                                  command=lambda t=tid: self._tareas_completar_popup(t,None)).pack(side="left", padx=4)
                else:
                    ctk.CTkLabel(f_btn, text="🔒 No es el día de esta tarea",
                                 font=("Arial",10), text_color="#e67e22").pack(side="left", padx=4)
            ctk.CTkButton(f_btn, text="Historial", width=100, height=36,
                          font=("Arial",10), fg_color="#555",
                          command=lambda t=tid,tt=titulo: self._tareas_ver_historial(t,tt)).pack(side="left", padx=4)
            ctk.CTkButton(f_btn, text="📝 Observar", width=110, height=36,
                          font=("Arial",10), fg_color="#6c3483",
                          command=lambda t=tid,tt=titulo,est=estado: self._tarea_observar_popup(t,tt,est)).pack(side="left", padx=4)
            ctk.CTkButton(f_btn, text="📎 Archivos", width=100, height=36,
                          font=("Arial",10), fg_color="#16a085",
                          command=lambda t=tid,tt=titulo: self._tareas_archivos_popup(t,None,tt)).pack(side="left", padx=4)


    def _tarea_observar_popup(self, tarea_id, titulo, estado_actual):
        """Popup para que el técnico deje una observación o postergue la tarea."""
        win = ctk.CTkToplevel(self); win.title("Observación de Tarea")
        win.geometry("520x420"); win.grab_set(); win.bind("<Escape>", lambda e: win.destroy())
        x=(win.winfo_screenwidth()-520)//2; y=(win.winfo_screenheight()-420)//2
        win.geometry(f"520x420+{x}+{y}")

        ctk.CTkLabel(win, text="📝 Observación de Tarea", font=("Arial",14,"bold"),
                     text_color="#c9a84c").pack(pady=(16,4))
        ctk.CTkLabel(win, text=titulo, font=("Arial",11), text_color="#888").pack(pady=(0,12))

        ctk.CTkLabel(win, text="Motivo:", font=("Arial",11,"bold"), anchor="w").pack(anchor="w", padx=16, pady=(0,4))
        cmb_motivo = ctk.CTkComboBox(win, width=480, height=34,
            values=["No se pudo realizar hoy","Falta de repuesto","Esperando autorización",
                    "Postergada por prioridad","Máquina en FS","Otro"])
        cmb_motivo.set("No se pudo realizar hoy"); cmb_motivo.pack(padx=16, pady=(0,10))

        ctk.CTkLabel(win, text="Observación:", font=("Arial",11,"bold"), anchor="w").pack(anchor="w", padx=16)
        txt_obs = ctk.CTkTextbox(win, width=480, height=120); txt_obs.pack(padx=16, pady=(4,10))

        var_postergar = ctk.BooleanVar(value=False)
        f_post = ctk.CTkFrame(win, fg_color="#1a0a00", corner_radius=6)
        f_post.pack(fill="x", padx=16, pady=(0,12))
        ctk.CTkCheckBox(f_post, text="⏸  Marcar como POSTERGADA", variable=var_postergar,
                        font=("Arial",11,"bold"), text_color="#e67e22").pack(padx=12, pady=10)
        ctk.CTkLabel(f_post, text="(El estado cambia a Postergada — el jefe puede reactivarla)",
                     font=("Arial",9), text_color="#666").pack(padx=12, pady=(0,8))

        def _guardar():
            obs = txt_obs.get("0.0","end").strip()
            motivo = cmb_motivo.get()
            if not obs:
                messagebox.showwarning("!","Escribí una observación antes de guardar."); return
            ahora = datetime.now().strftime("%d/%m/%Y %H:%M")
            nuevo_estado = "Postergada" if var_postergar.get() else estado_actual

            conn = get_db_connection(); c = conn.cursor()
            # Agregar a la observación acumulada (con fecha y técnico)
            c.execute("SELECT observacion FROM tareas_programadas WHERE id=?", (tarea_id,))
            obs_actual = (c.fetchone() or [""])[0] or ""
            obs_nueva = f"[{ahora} — {self.usuario_actual}] {motivo}: {obs}"
            obs_acumulada = (obs_actual + "\n" + obs_nueva).strip()

            c.execute("""UPDATE tareas_programadas
                         SET observacion=?, motivo_postergacion=?, postergada_por=?,
                             fecha_postergacion=?, estado=?
                         WHERE id=?""",
                      (obs_acumulada, motivo if var_postergar.get() else "",
                       self.usuario_actual if var_postergar.get() else "",
                       ahora if var_postergar.get() else "", nuevo_estado, tarea_id))
            conn.commit(); conn.close()
            registrar_auditoria(self.usuario_actual, self.rol_actual, "Tarea",
                                "Postergada" if var_postergar.get() else "Observación",
                                f"ID {tarea_id} | {motivo} | {obs[:80]}")
            backup_automatico()
            win.destroy()
            self._tareas_ver_recargar()
            if hasattr(self,"_ta_scroll"): self._tareas_admin_recargar()
            self.after(500, self._status_tick)
            messagebox.showinfo("✅","Observación guardada." +
                ("\nTarea marcada como POSTERGADA." if var_postergar.get() else ""))

        ctk.CTkButton(win, text="💾 GUARDAR", fg_color="#27ae60", height=44,
                      font=("Arial",12,"bold"), command=_guardar).pack(pady=4, padx=16, fill="x")
        ctk.CTkButton(win, text="Cancelar", fg_color="#555", height=32,
                      command=win.destroy).pack(pady=(0,12), padx=16, fill="x")

    def _tareas_completar_popup(self, tarea_id, subtarea_id=None):
        conn = get_db_connection(); c = conn.cursor()
        c.execute("SELECT titulo FROM tareas_programadas WHERE id=?", (tarea_id,))
        row = c.fetchone(); titulo_sub = None
        if subtarea_id:
            c.execute("SELECT titulo FROM tareas_subtareas WHERE id=?", (subtarea_id,))
            r2 = c.fetchone(); titulo_sub = r2[0] if r2 else None
        conn.close()
        if not row: return
        win = ctk.CTkToplevel(self); win.title("Completar Tarea")
        win.geometry("520x520"); win.grab_set(); win.bind('<Escape>', lambda e: win.destroy())
        x=(win.winfo_screenwidth()-520)//2; y=(win.winfo_screenheight()-520)//2
        win.geometry(f"520x520+{x}+{y}")
        ctk.CTkLabel(win, text="Completar Tarea", font=("Arial",15,"bold"), text_color="#c9a84c").pack(pady=(16,4))
        ctk.CTkLabel(win, text=row[0], font=("Arial",12), text_color="#aaaaaa", wraplength=460).pack()
        if titulo_sub:
            ctk.CTkLabel(win, text=f"Subtarea: {titulo_sub}", font=("Arial",11), text_color="#c9a84c").pack(pady=(2,6))
        ctk.CTkLabel(win, text="Tecnicos que realizaron la tarea:", font=("Arial",11,"bold"), anchor="w").pack(anchor="w", padx=16, pady=(8,2))
        conn2 = get_db_connection(); c2 = conn2.cursor()
        c2.execute("SELECT nombre, legajo FROM tecnicos ORDER BY nombre")
        tecs = c2.fetchall(); conn2.close()
        legajos_vars = {}
        f_tecs = ctk.CTkScrollableFrame(win, fg_color="#1a1a1a", height=180)
        f_tecs.pack(fill="x", padx=16, pady=(0,8))
        for nombre, legajo in tecs:
            key = legajo or nombre; var = ctk.BooleanVar()
            legajos_vars[key] = (var, nombre)
            ctk.CTkCheckBox(f_tecs, text=f"{key} - {nombre}", variable=var, font=("Arial",11)).pack(anchor="w", padx=8, pady=2)
        ctk.CTkLabel(win, text="Observacion (opcional):", font=("Arial",11), anchor="w").pack(anchor="w", padx=16)
        txt_obs = ctk.CTkTextbox(win, height=80, width=480); txt_obs.pack(padx=16, pady=(4,8))
        def _confirmar():
            sel = [(k,v[1]) for k,v in legajos_vars.items() if v[0].get()]
            if not sel: messagebox.showwarning("!","Selecciona al menos un tecnico."); return
            obs = txt_obs.get("0.0","end").strip()
            legajos_csv = ",".join(k for k,_ in sel); nombres_csv = ",".join(n for _,n in sel)
            ahora = datetime.now(); turno_actual = self._turno_automatico()
            conn3 = get_db_connection(); c3 = conn3.cursor()
            c3.execute("""INSERT INTO tareas_completadas
                (tarea_id,subtarea_id,legajos,nombres,observacion,fecha,fecha_iso,turno,hora)
                VALUES (?,?,?,?,?,?,?,?,?)""",
                (tarea_id,subtarea_id,legajos_csv,nombres_csv,obs,
                 ahora.strftime("%d/%m/%Y"),ahora.strftime("%Y-%m-%d"),turno_actual,ahora.strftime("%H:%M")))
            if subtarea_id:
                c3.execute("UPDATE tareas_subtareas SET estado='Completada' WHERE id=?", (subtarea_id,))
                c3.execute("SELECT COUNT(*) FROM tareas_subtareas WHERE tarea_id=? AND estado!='Completada'",(tarea_id,))
                if c3.fetchone()[0]==0:
                    c3.execute("UPDATE tareas_programadas SET estado='Completada' WHERE id=?",(tarea_id,))
            else:
                c3.execute("UPDATE tareas_programadas SET estado='Completada' WHERE id=?",(tarea_id,))
            conn3.commit(); conn3.close()
            registrar_auditoria(self.usuario_actual,self.rol_actual,"Tarea","Completar",
                                f"ID {tarea_id} | {nombres_csv} | {turno_actual}")
            backup_automatico()
            win.destroy(); self._tareas_ver_recargar()
            if hasattr(self,"_ta_scroll"): self._tareas_admin_recargar()
            self.after(500, self._status_tick)
            messagebox.showinfo("OK", f"Completado por: {nombres_csv}\n{ahora.strftime('%d/%m/%Y %H:%M')} - {turno_actual}")
        ctk.CTkButton(win, text="CONFIRMAR COMPLETADO", fg_color="#27ae60",
                      height=46, font=("Arial",13,"bold"), command=_confirmar).pack(pady=8, padx=16, fill="x")


    def _tareas_carpeta_archivos(self):
        """Retorna la carpeta de archivos de tareas (junto al .exe)."""
        import pathlib
        carpeta = pathlib.Path(ruta_app()) / "archivos_tareas"
        carpeta.mkdir(exist_ok=True)
        return carpeta

    def _tareas_archivos_popup(self, tarea_id, subtarea_id=None, titulo=""):
        """Popup para ver, subir y bajar archivos de una tarea o subtarea."""
        es_sub = subtarea_id is not None
        win = ctk.CTkToplevel(self)
        win.title(f"Archivos — {'Subtarea' if es_sub else 'Tarea'}: {titulo}")
        win.geometry("600x480"); win.grab_set(); win.bind("<Escape>", lambda e: win.destroy())
        x=(win.winfo_screenwidth()-600)//2; y=(win.winfo_screenheight()-480)//2
        win.geometry(f"600x480+{x}+{y}")

        ctk.CTkLabel(win, text=f"📎 Archivos adjuntos", font=("Arial",14,"bold"),
                     text_color="#c9a84c").pack(pady=(12,4))
        ctk.CTkLabel(win, text=titulo, font=("Arial",11), text_color="#888").pack(pady=(0,8))

        # Lista de archivos
        f_lista = ctk.CTkScrollableFrame(win, fg_color="#0d0d1a", height=260)
        f_lista.pack(fill="x", padx=12, pady=(0,8))

        def _recargar_lista():
            for w in f_lista.winfo_children(): w.destroy()
            conn = get_db_connection(); c = conn.cursor()
            if es_sub:
                c.execute("""SELECT id,nombre_original,subido_por,fecha_subida,ruta_relativa,version
                             FROM tareas_archivos WHERE tarea_id=? AND subtarea_id=?
                             ORDER BY version DESC""", (tarea_id, subtarea_id))
            else:
                c.execute("""SELECT id,nombre_original,subido_por,fecha_subida,ruta_relativa,version
                             FROM tareas_archivos WHERE tarea_id=? AND subtarea_id IS NULL
                             ORDER BY version DESC""", (tarea_id,))
            archivos = c.fetchall(); conn.close()

            if not archivos:
                ctk.CTkLabel(f_lista, text="Sin archivos adjuntos aún.",
                             font=("Arial",11), text_color="#555").pack(pady=20)
                return

            for arch_id, nombre, subido, fecha, ruta_rel, version in archivos:
                f_row = ctk.CTkFrame(f_lista, fg_color="#1a1a2e", corner_radius=6)
                f_row.pack(fill="x", pady=3, padx=4)
                f_l = ctk.CTkFrame(f_row, fg_color="transparent")
                f_l.pack(side="left", fill="both", expand=True, padx=10, pady=8)
                ext = nombre.rsplit(".",1)[-1].upper() if "." in nombre else "?"
                iconos = {"PDF":"📄","DOCX":"📝","XLSX":"📊","XLS":"📊","DOC":"📝","PNG":"🖼","JPG":"🖼"}
                icono = iconos.get(ext, "📎")
                ctk.CTkLabel(f_l, text=f"{icono} v{version}  {nombre}",
                             font=("Arial",11,"bold"), anchor="w").pack(anchor="w")
                ctk.CTkLabel(f_l, text=f"Subido por {subido}  —  {fecha}",
                             font=("Arial",9), text_color="#888", anchor="w").pack(anchor="w")
                f_btns_arch = ctk.CTkFrame(f_row, fg_color="transparent")
                f_btns_arch.pack(side="right", padx=8, pady=8)
                # Abrir/Descargar - siempre visible para todos
                ctk.CTkButton(f_btns_arch, text="📂 Abrir", width=80, height=28,
                              fg_color="#2980b9", font=("Arial",9),
                              command=lambda r=ruta_rel, n=nombre: self._tarea_archivo_abrir(r, n)).pack(pady=2)
                # Reemplazar - disponible para todos
                ctk.CTkButton(f_btns_arch, text="🔄 Reemplazar", width=100, height=28,
                              fg_color="#e67e22", font=("Arial",9),
                              command=lambda tid=tarea_id, sid=subtarea_id, nv=version+1, tt=titulo: [
                                  win.destroy(),
                                  self._tarea_archivo_subir(tid, sid, tt, nv)
                              ]).pack(pady=2)

        _recargar_lista()

        # Botón subir nuevo
        def _subir():
            win.destroy()
            # Calcular próxima versión
            conn = get_db_connection(); c = conn.cursor()
            if es_sub:
                c.execute("SELECT MAX(version) FROM tareas_archivos WHERE tarea_id=? AND subtarea_id=?",
                          (tarea_id, subtarea_id))
            else:
                c.execute("SELECT MAX(version) FROM tareas_archivos WHERE tarea_id=? AND subtarea_id IS NULL",
                          (tarea_id,))
            max_v = c.fetchone()[0] or 0; conn.close()
            self._tarea_archivo_subir(tarea_id, subtarea_id, titulo, max_v + 1)

        ctk.CTkButton(win, text="📎 Subir nuevo archivo", height=40, fg_color="#27ae60",
                      font=("Arial",12,"bold"), command=_subir).pack(pady=4, padx=12, fill="x")
        ctk.CTkButton(win, text="Cerrar", height=32, fg_color="#555",
                      command=win.destroy).pack(pady=(0,12), padx=12, fill="x")

    def _tarea_archivo_subir(self, tarea_id, subtarea_id, titulo, version):
        """Seleccionar y guardar un archivo para la tarea."""
        import pathlib, shutil
        path = filedialog.askopenfilename(
            title="Seleccionar archivo",
            filetypes=[("Documentos","*.pdf *.docx *.doc *.xlsx *.xls *.pptx *.txt *.png *.jpg *.jpeg"),
                       ("Todos","*.*")])
        if not path: return

        carpeta = self._tareas_carpeta_archivos()
        nombre_orig = pathlib.Path(path).name
        ext = pathlib.Path(path).suffix
        # Nombre único en carpeta: tarea_ID_sub_SID_vVER_nombre
        prefijo = f"t{tarea_id}"
        if subtarea_id: prefijo += f"_s{subtarea_id}"
        nombre_guardado = f"{prefijo}_v{version}_{nombre_orig}"
        ruta_dest = carpeta / nombre_guardado

        try:
            shutil.copy2(path, str(ruta_dest))
        except Exception as e:
            messagebox.showerror("Error", f"No se pudo copiar el archivo:\n{str(e)}"); return

        ahora = datetime.now().strftime("%d/%m/%Y %H:%M")
        conn = get_db_connection(); c = conn.cursor()
        c.execute("""INSERT INTO tareas_archivos
                     (tarea_id, subtarea_id, nombre_original, ruta_relativa, subido_por, fecha_subida, tipo, version)
                     VALUES (?,?,?,?,?,?,?,?)""",
                  (tarea_id, subtarea_id, nombre_orig,
                   str(ruta_dest), self.usuario_actual, ahora,
                   ext.lstrip(".").upper(), version))
        conn.commit(); conn.close()
        registrar_auditoria(self.usuario_actual, self.rol_actual, "Tarea", "Archivo subido",
                            f"Tarea {tarea_id} | {nombre_orig} | v{version}")
        messagebox.showinfo("✅","Archivo subido correctamente.")
        # Reabrir popup
        self._tareas_archivos_popup(tarea_id, subtarea_id, titulo)

    def _tarea_archivo_abrir(self, ruta, nombre):
        """Abrir/descargar un archivo adjunto."""
        import os as _os, platform, subprocess
        if not _os.path.exists(ruta):
            messagebox.showwarning("!", f"Archivo no encontrado:\n{ruta}"); return
        try:
            if platform.system() == "Windows": _os.startfile(ruta)
            elif platform.system() == "Darwin": subprocess.Popen(["open", ruta])
            else: subprocess.Popen(["xdg-open", ruta])
        except Exception as e:
            messagebox.showerror("Error", f"No se pudo abrir:\n{str(e)}")

    def _tareas_ver_historial(self, tarea_id, titulo):
        conn = get_db_connection(); c = conn.cursor()

        # Datos de la tarea (observaciones, postergación)
        c.execute("""SELECT estado, observacion, motivo_postergacion, postergada_por,
                            fecha_postergacion, descripcion
                     FROM tareas_programadas WHERE id=?""", (tarea_id,))
        tarea_row = c.fetchone()

        # Completaciones
        c.execute("""SELECT tc.fecha, tc.hora, tc.turno, tc.nombres, tc.observacion, ts.titulo
                     FROM tareas_completadas tc
                     LEFT JOIN tareas_subtareas ts ON tc.subtarea_id=ts.id
                     WHERE tc.tarea_id=? ORDER BY tc.id DESC LIMIT 50""", (tarea_id,))
        completaciones = c.fetchall()

        # Archivos
        c.execute("""SELECT nombre_original, subido_por, fecha_subida, ruta_relativa,
                            version, subtarea_id
                     FROM tareas_archivos WHERE tarea_id=? ORDER BY version DESC""", (tarea_id,))
        archivos = c.fetchall()
        conn.close()

        win = ctk.CTkToplevel(self); win.title(f"Historial — {titulo}")
        win.geometry("680x580"); win.grab_set(); win.bind('<Escape>', lambda e: win.destroy())
        x=(win.winfo_screenwidth()-680)//2; y=(win.winfo_screenheight()-580)//2
        win.geometry(f"680x580+{x}+{y}")
        ctk.CTkLabel(win, text=f"📋 Historial: {titulo}",
                     font=("Arial",13,"bold"), text_color="#c9a84c").pack(pady=(14,6))

        scroll = ctk.CTkScrollableFrame(win, fg_color="#0d0d1a")
        scroll.pack(fill="both", expand=True, padx=12, pady=8)

        # ── Estado actual + observaciones ─────────────────────────
        if tarea_row:
            estado, obs, mot_post, post_por, fecha_post, desc = tarea_row
            f_estado = ctk.CTkFrame(scroll, fg_color="#1a1a2e", corner_radius=8)
            f_estado.pack(fill="x", pady=(0,6), padx=4)
            colores = {"Pendiente":"#e67e22","En curso":"#3498db","Completada":"#27ae60",
                       "Cancelada":"#7f8c8d","Postergada":"#8e44ad"}
            ctk.CTkLabel(f_estado, text=f"Estado actual: [{estado}]",
                         font=("Arial",11,"bold"), text_color=colores.get(estado,"#888")).pack(anchor="w", padx=10, pady=(8,2))

            if mot_post:
                ctk.CTkLabel(f_estado, text=f"⏸ Postergada por {post_por or '?'} el {fecha_post or '?'}",
                             font=("Arial",10), text_color="#8e44ad", anchor="w").pack(anchor="w", padx=12, pady=2)
                ctk.CTkLabel(f_estado, text=f"Motivo: {mot_post}",
                             font=("Arial",10), text_color="#aaa", anchor="w").pack(anchor="w", padx=12, pady=(0,4))

            if obs and obs.strip():
                ctk.CTkLabel(f_estado, text="📝 Observaciones registradas:",
                             font=("Arial",10,"bold"), text_color="#e67e22", anchor="w").pack(anchor="w", padx=10, pady=(4,2))
                for linea in obs.strip().split("\n"):
                    if linea.strip():
                        ctk.CTkLabel(f_estado, text=linea, font=("Arial",9), text_color="#aaa",
                                     wraplength=620, anchor="w").pack(anchor="w", padx=14, pady=1)
            ctk.CTkFrame(f_estado, height=4, fg_color="transparent").pack()

        # ── Archivos adjuntos ──────────────────────────────────────
        if archivos:
            ctk.CTkLabel(scroll, text="📎 Archivos adjuntos",
                         font=("Arial",11,"bold"), text_color="#16a085", anchor="w").pack(anchor="w", padx=4, pady=(8,4))
            f_arch = ctk.CTkFrame(scroll, fg_color="#0a1a0a", corner_radius=8)
            f_arch.pack(fill="x", padx=4, pady=(0,8))
            for nombre, subido, fecha, ruta, version, sub_id in archivos:
                ext = nombre.rsplit(".",1)[-1].upper() if "." in nombre else "?"
                iconos = {"PDF":"📄","DOCX":"📝","XLSX":"📊","XLS":"📊","DOC":"📝","PNG":"🖼","JPG":"🖼"}
                icono = iconos.get(ext, "📎")
                destino = f" [Subtarea]" if sub_id else " [Tarea principal]"
                f_a = ctk.CTkFrame(f_arch, fg_color="transparent"); f_a.pack(fill="x", padx=8, pady=3)
                ctk.CTkLabel(f_a, text=f"{icono} v{version}  {nombre}{destino}",
                             font=("Arial",10,"bold"), anchor="w").pack(side="left")
                ctk.CTkLabel(f_a, text=f"  por {subido} — {fecha}",
                             font=("Arial",9), text_color="#888").pack(side="left")
                ctk.CTkButton(f_a, text="📂 Abrir", width=70, height=24, fg_color="#2980b9",
                              font=("Arial",9),
                              command=lambda r=ruta, n=nombre: self._tarea_archivo_abrir(r, n)).pack(side="right", padx=4)

        # ── Completaciones ────────────────────────────────────────
        if completaciones:
            ctk.CTkLabel(scroll, text="✅ Registro de completaciones",
                         font=("Arial",11,"bold"), text_color="#27ae60", anchor="w").pack(anchor="w", padx=4, pady=(8,4))
            for fecha,hora,turno,nombres,obs_c,sub_tit in completaciones:
                f_c = ctk.CTkFrame(scroll, fg_color="#0a1a0a", corner_radius=6); f_c.pack(fill="x", pady=2, padx=4)
                hdr = f"✅ {fecha} {hora or ''} — Turno: {turno or '?'}"
                if sub_tit: hdr += f" — Subtarea: {sub_tit}"
                ctk.CTkLabel(f_c, text=hdr, font=("Arial",10,"bold"), text_color="#27ae60").pack(anchor="w", padx=10, pady=(6,0))
                ctk.CTkLabel(f_c, text=f"👷 {nombres}", font=("Arial",10), text_color="#aaa").pack(anchor="w", padx=12)
                if obs_c:
                    ctk.CTkLabel(f_c, text=f"Obs: {obs_c}", font=("Arial",9), text_color="#888",
                                 wraplength=600, anchor="w").pack(anchor="w", padx=12, pady=(0,6))
        elif not tarea_row:
            ctk.CTkLabel(scroll, text="Sin registros.", text_color="#555").pack(pady=20)

        ctk.CTkButton(win, text="Cerrar", command=win.destroy, height=34,
                      fg_color="#555", width=120).pack(pady=8)

    # =========================================================================
    # MODULO: TAREAS PROGRAMADAS - GESTION ADMIN
    # =========================================================================

    def setup_tareas_admin(self):
        p = self._panels["tareas_admin"]
        # Header
        f_head = ctk.CTkFrame(p, fg_color="#1a1a2e", corner_radius=0, height=56)
        f_head.pack(fill="x"); f_head.pack_propagate(False)
        ctk.CTkLabel(f_head, text="GESTIÓN DE TAREAS",
                     font=("Arial",18,"bold"), text_color="#c9a84c").pack(side="left", padx=20, pady=12)
        f_btns_h = ctk.CTkFrame(f_head, fg_color="transparent"); f_btns_h.pack(side="right", padx=8, pady=8)
        ctk.CTkButton(f_btns_h, text="Opciones", width=100, height=34, fg_color="#555",
                      command=self._gestionar_opciones_popup).pack(side="right", padx=4)
        ctk.CTkButton(f_btns_h, text="📁 Historial", width=110, height=34, fg_color="#6c3483",
                      command=self._tareas_ver_historial_completo).pack(side="right", padx=4)
        ctk.CTkButton(f_btns_h, text="+ Nueva Tarea", width=120, height=34, fg_color="#27ae60",
                      font=("Arial",11,"bold"), command=self._tareas_admin_nueva).pack(side="right", padx=4)

        # Layout: calendario izquierda, lista derecha
        f_main = ctk.CTkFrame(p, fg_color="transparent"); f_main.pack(fill="both", expand=True)

        # Calendario (reutiliza el mismo que tareas_ver si existe, si no crea uno propio)
        f_cal_a = ctk.CTkFrame(f_main, fg_color="#111122", width=270, corner_radius=0)
        f_cal_a.pack(side="left", fill="y", padx=(8,4), pady=8); f_cal_a.pack_propagate(False)

        from datetime import date as _date
        import calendar as _cal
        self._ta_cal_fecha = [_date.today().year, _date.today().month]

        f_nav_a = ctk.CTkFrame(f_cal_a, fg_color="transparent"); f_nav_a.pack(fill="x", padx=4, pady=(8,4))
        self._ta_lbl_mes = ctk.CTkLabel(f_nav_a, text="", font=("Arial",12,"bold"), text_color="#c9a84c")
        self._ta_lbl_mes.pack(side="left", expand=True)
        ctk.CTkButton(f_nav_a, text="◀", width=28, height=28, fg_color="#333",
                      command=lambda: self._ta_cal_navegar(-1)).pack(side="left", padx=2)
        ctk.CTkButton(f_nav_a, text="▶", width=28, height=28, fg_color="#333",
                      command=lambda: self._ta_cal_navegar(1)).pack(side="left", padx=2)

        dias_sem = ["L","M","X","J","V","S","D"]
        f_sem_a = ctk.CTkFrame(f_cal_a, fg_color="transparent"); f_sem_a.pack(fill="x", padx=4)
        for d in dias_sem:
            ctk.CTkLabel(f_sem_a, text=d, font=("Arial",10,"bold"), text_color="#888",
                         width=30, anchor="center").pack(side="left", padx=1)
        self._ta_cal_grid = ctk.CTkFrame(f_cal_a, fg_color="transparent")
        self._ta_cal_grid.pack(fill="x", padx=4, pady=4)

        # Panel derecho
        f_der_a = ctk.CTkFrame(f_main, fg_color="transparent")
        f_der_a.pack(side="left", fill="both", expand=True, padx=(0,8), pady=8)

        # Solapas
        f_tabs_a = ctk.CTkFrame(f_der_a, fg_color="#111122", height=40)
        f_tabs_a.pack(fill="x"); f_tabs_a.pack_propagate(False)
        self._ta_solapa_actual = ctk.StringVar(value="todo")

        def _mk_tab_a(text, key, activo=False):
            btn = ctk.CTkButton(f_tabs_a, text=text, width=110, height=36,
                                fg_color="#c9a84c" if activo else "#1a1a2e",
                                text_color="#000" if activo else "#888",
                                font=("Arial",11,"bold"), corner_radius=0,
                                command=lambda k=key: self._ta_cambiar_solapa(k))
            btn.pack(side="left", padx=1); return btn

        self._ta_tab_btns = {
            "hoy":    _mk_tab_a("🔴 Hoy","hoy"),
            "semana": _mk_tab_a("📅 Semana","semana"),
            "todo":   _mk_tab_a("📋 Todo","todo", True),
        }

        # Filtro estado
        f_filt_a = ctk.CTkFrame(f_der_a, fg_color="#0d0d1a", height=36)
        f_filt_a.pack(fill="x"); f_filt_a.pack_propagate(False)
        ctk.CTkLabel(f_filt_a, text="Estado:", font=("Arial",10), text_color="#888").pack(side="left", padx=(10,4), pady=8)
        self._ta_filtro_estado = ctk.CTkComboBox(f_filt_a,
            values=["Todas","Pendiente","En curso","Postergada","Completada","Cancelada"],
            width=140, height=28, command=lambda _: self._tareas_admin_recargar())
        self._ta_filtro_estado.set("Todas"); self._ta_filtro_estado.pack(side="left", padx=4, pady=4)

        self._ta_scroll = ctk.CTkScrollableFrame(f_der_a, fg_color="#0d0d1a")
        self._ta_scroll.pack(fill="both", expand=True, pady=(4,0))
        self._ta_tareas_cache = {}
        self._tareas_admin_recargar()

    def _ta_cal_navegar(self, delta):
        y, m = self._ta_cal_fecha
        m += delta
        if m > 12: m=1; y+=1
        if m < 1:  m=12; y-=1
        self._ta_cal_fecha = [y, m]
        self._ta_cal_render()

    def _ta_cal_render(self):
        import calendar as _cal
        from datetime import date as _date
        for w in self._ta_cal_grid.winfo_children(): w.destroy()
        y, m = self._ta_cal_fecha
        meses = ["Enero","Febrero","Marzo","Abril","Mayo","Junio",
                 "Julio","Agosto","Septiembre","Octubre","Noviembre","Diciembre"]
        self._ta_lbl_mes.configure(text=f"{meses[m-1]} {y}")
        hoy = _date.today()
        primer_dia, dias_en_mes = _cal.monthrange(y, m)
        col = primer_dia; row = 0
        for dia in range(1, dias_en_mes+1):
            fecha_iso = f"{y}-{m:02d}-{dia:02d}"
            es_hoy = (y==hoy.year and m==hoy.month and dia==hoy.day)
            tareas_dia = self._ta_tareas_cache.get(fecha_iso, [])
            tiene_pend = any(t["estado"] in ("Pendiente","En curso","Postergada") for t in tareas_dia)
            tiene_comp = bool(tareas_dia) and not tiene_pend
            if es_hoy and tiene_pend: bg="#c0392b"; tc="#fff"
            elif es_hoy:              bg="#8e44ad"; tc="#fff"
            elif tiene_pend:          bg="#e67e22"; tc="#fff"
            elif tiene_comp:          bg="#27ae60"; tc="#fff"
            else:                     bg="#1a1a2e"; tc="#aaa"
            fd = f"{dia:02d}/{m:02d}/{y}"
            btn = ctk.CTkButton(self._ta_cal_grid, text=str(dia), width=30, height=30,
                                fg_color=bg, text_color=tc, font=("Arial",10,"bold"),
                                corner_radius=15 if es_hoy else 6,
                                command=lambda fi=fecha_iso,fd2=fd: self._tv_cal_click(fd2,fi))
            btn.grid(row=row, column=col, padx=1, pady=1)
            col += 1
            if col > 6: col=0; row+=1

    def _ta_cambiar_solapa(self, key):
        self._ta_solapa_actual.set(key)
        colores = {"hoy":("#c9a84c","#000"),"semana":("#2980b9","#fff"),"todo":("#555","#fff")}
        for k, btn in self._ta_tab_btns.items():
            fg, tc = colores.get(k,("#1a1a2e","#888"))
            btn.configure(fg_color=fg if k==key else "#1a1a2e",
                          text_color=tc if k==key else "#888")
        self._tareas_admin_recargar()

    def _tareas_admin_recargar(self):
        if not hasattr(self,"_ta_scroll"): return
        for w in self._ta_scroll.winfo_children(): w.destroy()
        from datetime import date as _date, timedelta as _td
        hoy = _date.today(); hoy_iso = hoy.strftime("%Y-%m-%d")
        solapa = self._ta_solapa_actual.get() if hasattr(self,"_ta_solapa_actual") else "todo"
        estado_f = self._ta_filtro_estado.get() if hasattr(self,"_ta_filtro_estado") else "Todas"

        conn = get_db_connection(); c = conn.cursor()
        q = """SELECT id,titulo,descripcion,categoria,uid_refs,fecha_inicio,fecha_fin,
                      fechas,turno_asignado,estado,creado_por,sector,marca,isla_refs,subtipo,turnos_csv,
                      COALESCE(observacion,''), COALESCE(motivo_postergacion,''), COALESCE(postergada_por,'')
               FROM tareas_programadas WHERE 1=1"""
        params = []
        if estado_f != "Todas": q += " AND estado=?"; params.append(estado_f)
        q += " ORDER BY CASE estado WHEN 'Pendiente' THEN 0 WHEN 'En curso' THEN 1 WHEN 'Postergada' THEN 2 ELSE 3 END, id DESC LIMIT 200"
        c.execute(q, params); tareas = c.fetchall(); conn.close()

        # Construir cache calendario
        self._ta_tareas_cache = {}
        def _reg(fi, info):
            if fi not in self._ta_tareas_cache: self._ta_tareas_cache[fi] = []
            self._ta_tareas_cache[fi].append(info)

        tareas_filtradas = []
        for tarea in tareas:
            tid,titulo,desc,cat,uid_refs,f_ini,f_fin,fechas,turno_asig,estado,creado,sector,marca,isla_refs,subtipo,turnos_csv,obs,mot_post,post_por = tarea
            info = {"id":tid,"titulo":titulo,"estado":estado,"desc":desc}
            if fechas:
                for fd in [f.strip() for f in fechas.split(",") if f.strip()]:
                    try:
                        from datetime import datetime as _dt
                        dt = _dt.strptime(fd,"%d/%m/%Y")
                        _reg(dt.strftime("%Y-%m-%d"), info)
                    except: pass
            elif f_ini:
                try:
                    from datetime import datetime as _dt
                    dt = _dt.strptime(f_ini,"%d/%m/%Y")
                    _reg(dt.strftime("%Y-%m-%d"), info)
                except: pass
            else:
                _reg(hoy_iso, info)

            # Filtrar por solapa
            fechas_tarea = [k for k,ts in self._ta_tareas_cache.items() if any(t["id"]==tid for t in ts)]
            if solapa == "hoy" and fechas_tarea and hoy_iso not in fechas_tarea: continue
            if solapa == "semana":
                fin_sem = (hoy + _td(days=7)).strftime("%Y-%m-%d")
                if fechas_tarea and not any(hoy_iso <= f <= fin_sem for f in fechas_tarea): continue
            tareas_filtradas.append(tarea)

        self._ta_cal_render()

        colores_estado = {"Pendiente":"#e67e22","En curso":"#3498db","Completada":"#27ae60","Cancelada":"#7f8c8d","Postergada":"#8e44ad"}
        if not tareas_filtradas:
            ctk.CTkLabel(self._ta_scroll, text="No hay tareas.", font=("Arial",13), text_color="#555").pack(pady=40)
            return

        for tarea in tareas_filtradas:
            tid,titulo,desc,cat,uid_refs,f_ini,f_fin,fechas,turno_asig,estado,creado,sector,marca,isla_refs,subtipo,turnos_csv,obs,mot_post,post_por = tarea
            color_borde = colores_estado.get(estado,"#444")
            turnos_list = [t.strip() for t in (turnos_csv or turno_asig or "").split(",") if t.strip()]
            card = ctk.CTkFrame(self._ta_scroll, fg_color="#1c1c2e", border_width=2,
                                border_color=color_borde, corner_radius=8)
            card.pack(fill="x", padx=6, pady=4)

            f_ch = ctk.CTkFrame(card, fg_color="transparent"); f_ch.pack(fill="x", padx=10, pady=(8,2))
            ctk.CTkLabel(f_ch, text=titulo, font=("Arial",13,"bold")).pack(side="left")
            ctk.CTkLabel(f_ch, text=f"  [{estado}]", font=("Arial",11), text_color=color_borde).pack(side="left", padx=4)
            if turnos_list:
                ctk.CTkLabel(f_ch, text=", ".join(turnos_list), font=("Arial",9), text_color="#888").pack(side="right")

            # Info
            partes = [cat]
            if subtipo:    partes.append(subtipo)
            if sector:     partes.append(f"Sector: {sector}")
            if isla_refs:  partes.append(f"Islas: {isla_refs}")
            if uid_refs:   partes.append(f"UIDs: {uid_refs}")
            if creado:     partes.append(f"por {creado}")
            ctk.CTkLabel(card, text="  |  ".join(partes), font=("Arial",10),
                         text_color="#aaaaaa", wraplength=800, anchor="w").pack(anchor="w", padx=12, pady=(0,2))

            if fechas:
                ctk.CTkLabel(card, text=f"📅  {fechas}", font=("Arial",10,"bold"),
                             text_color="#3498db", anchor="w").pack(anchor="w", padx=12, pady=(0,2))
            elif f_ini:
                ctk.CTkLabel(card, text=f"📅  {f_ini}{' → '+f_fin if f_fin else ''}",
                             font=("Arial",10), text_color="#3498db", anchor="w").pack(anchor="w", padx=12, pady=(0,2))

            if desc:
                ctk.CTkLabel(card, text=desc, font=("Arial",10), text_color="#cccccc",
                             wraplength=800, anchor="w").pack(anchor="w", padx=12, pady=(0,4))

            # Observaciones
            if obs and obs.strip():
                f_obs = ctk.CTkFrame(card, fg_color="#1a001a" if mot_post else "#1a1000", corner_radius=6)
                f_obs.pack(fill="x", padx=10, pady=(0,4))
                icono = "⏸" if mot_post else "📝"
                ctk.CTkLabel(f_obs, text=f"{icono} Observaciones ({post_por or 'técnico'}):",
                             font=("Arial",9,"bold"), text_color="#c9a84c" if mot_post else "#e67e22",
                             anchor="w").pack(anchor="w", padx=8, pady=(4,2))
                for linea in obs.strip().split("\n"):
                    if linea.strip():
                        ctk.CTkLabel(f_obs, text=linea, font=("Arial",9), text_color="#aaa",
                                     anchor="w", wraplength=800).pack(anchor="w", padx=12, pady=1)
                ctk.CTkFrame(f_obs, height=4, fg_color="transparent").pack()

            # Subtareas contador
            conn2 = get_db_connection(); c2 = conn2.cursor()
            c2.execute("SELECT COUNT(*), SUM(CASE WHEN estado='Completada' THEN 1 ELSE 0 END) FROM tareas_subtareas WHERE tarea_id=?",(tid,))
            tot_s, comp_s = c2.fetchone(); conn2.close()
            if tot_s:
                ctk.CTkLabel(card, text=f"📋 Subtareas: {comp_s or 0}/{tot_s} completadas",
                             font=("Arial",9), text_color="#888", anchor="w").pack(anchor="w", padx=12, pady=(0,4))

            # Botones admin
            f_btn = ctk.CTkFrame(card, fg_color="transparent"); f_btn.pack(fill="x", padx=10, pady=(2,8))
            ctk.CTkButton(f_btn, text="✏ Editar", width=85, height=30, fg_color="#2980b9",
                          command=lambda t=tid: self._tareas_admin_form(t)).pack(side="left", padx=3)
            ctk.CTkButton(f_btn, text="🗑 Eliminar", width=90, height=30, fg_color="#8b1a1a",
                          command=lambda t=tid,tt=titulo: self._tareas_admin_eliminar(t,tt)).pack(side="left", padx=3)
            ctk.CTkButton(f_btn, text="Historial", width=85, height=30, fg_color="#555",
                          command=lambda t=tid,tt=titulo: self._tareas_ver_historial(t,tt)).pack(side="left", padx=3)
            ctk.CTkButton(f_btn, text="📎 Archivos", width=90, height=30, fg_color="#16a085",
                          command=lambda t=tid,tt=titulo: self._tareas_archivos_popup(t,None,tt)).pack(side="left", padx=3)
            cmb_est = ctk.CTkComboBox(f_btn, values=["Pendiente","En curso","Postergada","Completada","Cancelada"],
                                      width=140, height=30)
            cmb_est.set(estado); cmb_est.pack(side="right", padx=3)
            ctk.CTkButton(f_btn, text="Cambiar", width=80, height=30, fg_color="#6c3483",
                          command=lambda t=tid,cb=cmb_est: self._tareas_cambiar_estado(t,cb.get())).pack(side="right", padx=3)


    def _tareas_cambiar_estado(self, tarea_id, nuevo_estado):
        conn = get_db_connection(); c = conn.cursor()
        c.execute("UPDATE tareas_programadas SET estado=? WHERE id=?", (nuevo_estado,tarea_id))
        conn.commit(); conn.close()
        self._tareas_admin_recargar()
        if hasattr(self,"_tv_scroll"): self._tareas_ver_recargar()
        self.after(500, self._status_tick)

    def _tareas_admin_eliminar(self, tarea_id, titulo):
        if not messagebox.askyesno("Confirmar",f"Eliminar '{titulo}'?\nSe eliminan subtareas e historial."): return
        conn = get_db_connection(); c = conn.cursor()
        c.execute("DELETE FROM tareas_completadas WHERE tarea_id=?",(tarea_id,))
        c.execute("DELETE FROM tareas_subtareas WHERE tarea_id=?",(tarea_id,))
        c.execute("DELETE FROM tareas_programadas WHERE id=?",(tarea_id,))
        conn.commit(); conn.close()
        self._tareas_admin_recargar()
        if hasattr(self,"_tv_scroll"): self._tareas_ver_recargar()
        self.after(500, self._status_tick)

    def _tareas_admin_nueva(self): self._tareas_admin_form(None)

    def _tareas_admin_form(self, tarea_id=None):
        es_edicion = tarea_id is not None
        datos = None; subs_existentes = []
        if es_edicion:
            conn = get_db_connection(); c = conn.cursor()
            c.execute("""SELECT titulo,descripcion,categoria,uid_refs,fecha_inicio,fecha_fin,
                                turno_asignado,estado,fechas,sector,marca,isla_refs,subtipo,turnos_csv,extras_json
                         FROM tareas_programadas WHERE id=?""", (tarea_id,))
            datos = c.fetchone()
            c.execute("SELECT id,titulo,descripcion,division_tipo,division_valor,orden,dia,turnos_sub FROM tareas_subtareas WHERE tarea_id=? ORDER BY orden",(tarea_id,))
            subs_existentes = c.fetchall(); conn.close()
            if not datos: return

        CATS = ["Isla","UID / Maquina","Sala","Relevamiento","Auditoria","Actualizacion","Taller","Rack","Otros"]

        win = ctk.CTkToplevel(self)
        win.title("Editar Tarea" if es_edicion else "Nueva Tarea Programada")
        win.grab_set(); win.bind('<Escape>', lambda e: win.destroy())
        win.after(100, lambda: win.state('zoomed'))

        f_top = ctk.CTkFrame(win, fg_color="#1a1a2e", height=52, corner_radius=0)
        f_top.pack(fill="x"); f_top.pack_propagate(False)
        ctk.CTkLabel(f_top, text="EDITAR TAREA" if es_edicion else "NUEVA TAREA PROGRAMADA",
                     font=("Arial",16,"bold"), text_color="#c9a84c").pack(side="left", padx=20, pady=12)
        ctk.CTkButton(f_top, text="Cancelar", width=90, height=34, fg_color="#7f8c8d",
                      command=win.destroy).pack(side="right", padx=4, pady=8)
        btn_save = ctk.CTkButton(f_top, text="GUARDAR", width=120, height=34,
                                  fg_color="#27ae60", font=("Arial",12,"bold"))
        btn_save.pack(side="right", padx=4, pady=8)

        f_main = ctk.CTkFrame(win, fg_color="transparent"); f_main.pack(fill="both", expand=True, padx=6, pady=6)
        f_left  = ctk.CTkScrollableFrame(f_main, fg_color="#0d0d1a", width=390)
        f_left.pack(side="left", fill="y", padx=(0,4))
        f_right = ctk.CTkScrollableFrame(f_main, fg_color="#0d0d1a")
        f_right.pack(side="left", fill="both", expand=True)

        def _sec(txt):
            ctk.CTkLabel(f_left, text=txt, font=("Arial",11,"bold"), text_color="#c9a84c").pack(anchor="w", padx=8, pady=(10,4))
        def _div():
            ctk.CTkFrame(f_left, height=1, fg_color="#333").pack(fill="x", padx=8, pady=6)

        _sec("DATOS GENERALES")
        ctk.CTkLabel(f_left, text="Titulo *", font=("Arial",10), anchor="w").pack(anchor="w", padx=8)
        ent_titulo = ctk.CTkEntry(f_left, width=360, placeholder_text="Titulo de la tarea...")
        ent_titulo.pack(padx=8, pady=(2,8))
        if datos: ent_titulo.insert(0, datos[0])

        ctk.CTkLabel(f_left, text="Descripcion", font=("Arial",10), anchor="w").pack(anchor="w", padx=8)
        txt_desc = ctk.CTkTextbox(f_left, width=360, height=70); txt_desc.pack(padx=8, pady=(2,8))
        if datos and datos[1]: txt_desc.insert("0.0", datos[1])

        ctk.CTkLabel(f_left, text="Categoria *", font=("Arial",10), anchor="w").pack(anchor="w", padx=8)
        cmb_cat = ctk.CTkComboBox(f_left, width=360, values=CATS)
        cmb_cat.set(datos[2] if datos else "Isla"); cmb_cat.pack(padx=8, pady=(2,10))

        _div(); _sec("FECHAS")

        def _picker_fecha(ent):
            try:
                from tkcalendar import Calendar
                wc = ctk.CTkToplevel(win); wc.title("Fecha"); wc.grab_set(); wc.geometry("310x290")
                cal = Calendar(wc, selectmode="day", date_pattern="dd/mm/yyyy")
                cal.pack(fill="both", expand=True, padx=8, pady=8)
                def _ok(): ent.delete(0,"end"); ent.insert(0,cal.get_date()); wc.destroy()
                ctk.CTkButton(wc, text="Seleccionar", fg_color="#27ae60", command=_ok).pack(pady=(0,8), padx=8, fill="x")
            except ImportError: messagebox.showinfo("Info","Instala tkcalendar: pip install tkcalendar")

        f_fi = ctk.CTkFrame(f_left, fg_color="transparent"); f_fi.pack(fill="x", padx=8, pady=2)
        ctk.CTkLabel(f_fi, text="Inicio:", font=("Arial",10), width=50).pack(side="left")
        ent_f_ini = ctk.CTkEntry(f_fi, width=100, placeholder_text="dd/mm/yyyy"); ent_f_ini.pack(side="left", padx=(0,2))
        if datos and datos[4]: ent_f_ini.insert(0, datos[4])
        ctk.CTkButton(f_fi, text="Cal", width=28, height=26, fg_color="#333",
                      command=lambda: _picker_fecha(ent_f_ini)).pack(side="left", padx=(0,10))
        ctk.CTkLabel(f_fi, text="Fin:", font=("Arial",10), width=30).pack(side="left")
        ent_f_fin = ctk.CTkEntry(f_fi, width=100, placeholder_text="dd/mm/yyyy"); ent_f_fin.pack(side="left", padx=(0,2))
        if datos and datos[5]: ent_f_fin.insert(0, datos[5])
        ctk.CTkButton(f_fi, text="Cal", width=28, height=26, fg_color="#333",
                      command=lambda: _picker_fecha(ent_f_fin)).pack(side="left")

        ctk.CTkLabel(f_left, text="Fechas especificas (dias salteados):", font=("Arial",9), text_color="#888").pack(anchor="w", padx=8, pady=(6,2))
        _fechas_esp = []
        if datos and datos[8]: _fechas_esp = [f.strip() for f in datos[8].split(",") if f.strip()]
        f_esp_c = ctk.CTkFrame(f_left, fg_color="#111122", corner_radius=6); f_esp_c.pack(fill="x", padx=8, pady=(0,4))
        lbl_esp = ctk.CTkLabel(f_esp_c, text="Sin fechas especificas", font=("Arial",9), text_color="#555")
        lbl_esp.pack(anchor="w", padx=6, pady=4)
        def _render_esp():
            lbl_esp.configure(text=", ".join(_fechas_esp) if _fechas_esp else "Sin fechas especificas",
                              text_color="#aaaaaa" if _fechas_esp else "#555")
        _render_esp()
        f_esp_add = ctk.CTkFrame(f_left, fg_color="transparent"); f_esp_add.pack(fill="x", padx=8, pady=(0,6))
        ent_esp = ctk.CTkEntry(f_esp_add, width=100, placeholder_text="dd/mm/yyyy"); ent_esp.pack(side="left", padx=(0,2))
        ctk.CTkButton(f_esp_add, text="Cal", width=26, height=26, fg_color="#333",
                      command=lambda: _picker_fecha(ent_esp)).pack(side="left", padx=(0,4))
        def _add_esp():
            f = ent_esp.get().strip()
            if f and f not in _fechas_esp: _fechas_esp.append(f); ent_esp.delete(0,"end"); _render_esp()
        ctk.CTkButton(f_esp_add, text="+", width=26, height=26, fg_color="#2980b9", command=_add_esp).pack(side="left", padx=(0,4))
        ctk.CTkButton(f_esp_add, text="Borrar todo", width=80, height=26, fg_color="#7f8c8d",
                      command=lambda: [_fechas_esp.clear(), _render_esp()]).pack(side="left")

        _div(); _sec("TURNOS")
        presel_turnos = []
        if datos and datos[13]: presel_turnos = [t.strip() for t in datos[13].split(",") if t.strip()]
        elif datos and datos[6]: presel_turnos = [datos[6]]
        f_tur = ctk.CTkFrame(f_left, fg_color="#111122", corner_radius=6); f_tur.pack(fill="x", padx=8, pady=(0,8))
        turno_vars = {}
        f_trow = ctk.CTkFrame(f_tur, fg_color="transparent"); f_trow.pack(fill="x", padx=8, pady=8)
        for t in ["Manana","Tarde","Noche"]:
            var = ctk.BooleanVar(value=(t in presel_turnos))
            turno_vars[t] = var
            ctk.CTkCheckBox(f_trow, text=t, variable=var, font=("Arial",11)).pack(side="left", padx=6)
        f_tbtn = ctk.CTkFrame(f_tur, fg_color="transparent"); f_tbtn.pack(fill="x", padx=8, pady=(0,6))
        ctk.CTkButton(f_tbtn, text="Todos", width=70, height=24, fg_color="#2c3e50",
                      command=lambda: [v.set(True) for v in turno_vars.values()]).pack(side="left", padx=2)
        ctk.CTkButton(f_tbtn, text="Ninguno", width=75, height=24, fg_color="#2c3e50",
                      command=lambda: [v.set(False) for v in turno_vars.values()]).pack(side="left", padx=2)

        _div(); _sec("SUBTAREAS (opcional)")
        subs_data = []
        for sub in subs_existentes:
            subs_data.append({"titulo":sub[1],"desc":sub[2] or "","div_tipo":sub[3] or "",
                              "div_val":sub[4] or "","orden":sub[5],
                              "dia":sub[6] if len(sub)>6 else "","turnos_sub":sub[7] if len(sub)>7 else ""})
        f_subs_c = ctk.CTkFrame(f_left, fg_color="#111122", corner_radius=6); f_subs_c.pack(fill="x", padx=8, pady=(0,4))

        def _render_subs():
            for w in f_subs_c.winfo_children(): w.destroy()
            if not subs_data:
                ctk.CTkLabel(f_subs_c, text="Sin subtareas", font=("Arial",9), text_color="#555").pack(pady=6); return
            for i, sub in enumerate(subs_data):
                fs = ctk.CTkFrame(f_subs_c, fg_color="#1c1c2e", corner_radius=4); fs.pack(fill="x", padx=4, pady=2)
                lbl = sub["titulo"]
                if sub.get("div_tipo"): lbl += f"  [{sub['div_tipo']}: {sub['div_val']}]"
                if sub.get("dia"):      lbl += f"  {sub['dia']}"
                if sub.get("turnos_sub"): lbl += f"  {sub['turnos_sub']}"
                ctk.CTkLabel(fs, text=f"* {lbl}", font=("Arial",9), anchor="w", wraplength=310).pack(side="left", padx=6, fill="x", expand=True)
                ctk.CTkButton(fs, text="x", width=22, height=18, fg_color="#8b1a1a",
                              command=lambda i=i: [subs_data.pop(i), _render_subs()]).pack(side="right", padx=2)
        _render_subs()

        def _agregar_subtarea_popup():
            ws = ctk.CTkToplevel(win); ws.title("Agregar Subtarea")
            ws.geometry("500x380"); ws.grab_set(); ws.bind("<Escape>", lambda e: ws.destroy())
            x=(win.winfo_x()+(win.winfo_width()-500)//2); y=(win.winfo_y()+(win.winfo_height()-380)//2)
            ws.geometry(f"500x380+{x}+{y}")
            ctk.CTkLabel(ws, text="Nueva Subtarea", font=("Arial",13,"bold"), text_color="#c9a84c").pack(pady=(12,8))
            ctk.CTkLabel(ws, text="Titulo *", font=("Arial",10), anchor="w").pack(anchor="w", padx=12)
            ent_s_t = ctk.CTkEntry(ws, width=460, placeholder_text="Ej: Maquinas 1-50 Isla 3"); ent_s_t.pack(padx=12, pady=(2,8))
            f_div = ctk.CTkFrame(ws, fg_color="transparent"); f_div.pack(fill="x", padx=12, pady=4)
            ctk.CTkLabel(f_div, text="Division:", font=("Arial",10)).pack(side="left", padx=(0,4))
            div_ops = ["(ninguna)","Dia","Turno","Isla","Maquinas","Marca","Sector"]
            cmb_div = ctk.CTkComboBox(f_div, width=160, values=div_ops); cmb_div.set("(ninguna)"); cmb_div.pack(side="left", padx=(0,6))
            ent_div_v = ctk.CTkEntry(f_div, width=200, placeholder_text="Valor..."); ent_div_v.pack(side="left")
            f_dia = ctk.CTkFrame(ws, fg_color="transparent"); f_dia.pack(fill="x", padx=12, pady=4)
            ctk.CTkLabel(f_dia, text="Dia especifico:", font=("Arial",10)).pack(side="left", padx=(0,4))
            ent_dia = ctk.CTkEntry(f_dia, width=120, placeholder_text="dd/mm/yyyy"); ent_dia.pack(side="left", padx=(0,4))
            ctk.CTkButton(f_dia, text="Cal", width=28, height=26, fg_color="#333", command=lambda: _picker_fecha(ent_dia)).pack(side="left")
            ctk.CTkLabel(ws, text="Turnos de esta subtarea:", font=("Arial",10), anchor="w").pack(anchor="w", padx=12, pady=(6,2))
            f_st = ctk.CTkFrame(ws, fg_color="transparent"); f_st.pack(fill="x", padx=12)
            st_vars = {}
            for t in ["Manana","Tarde","Noche"]:
                var = ctk.BooleanVar(); st_vars[t] = var
                ctk.CTkCheckBox(f_st, text=t, variable=var, font=("Arial",10)).pack(side="left", padx=4)
            def _ok_sub():
                tit = ent_s_t.get().strip()
                if not tit: messagebox.showwarning("!","El titulo es obligatorio."); return
                dt = cmb_div.get() if cmb_div.get() != "(ninguna)" else ""
                dv = ent_div_v.get().strip(); dia = ent_dia.get().strip()
                turnos_sel = ",".join(t for t,v in st_vars.items() if v.get())
                subs_data.append({"titulo":tit,"desc":"","div_tipo":dt,"div_val":dv,
                                  "orden":len(subs_data),"dia":dia,"turnos_sub":turnos_sel})
                _render_subs(); ws.destroy()
            ctk.CTkButton(ws, text="+ Agregar subtarea", fg_color="#27ae60", height=40,
                          font=("Arial",11,"bold"), command=_ok_sub).pack(pady=16, padx=12, fill="x")

        ctk.CTkButton(f_left, text="+ Agregar subtarea", height=32, fg_color="#2980b9",
                      command=_agregar_subtarea_popup).pack(padx=8, pady=4, fill="x")

        _get_cat_data = [None]

        def _rebuild_right(cat=None):
            try:
                cat = cat or cmb_cat.get()
                for w in f_right.winfo_children(): w.destroy()
                ctk.CTkLabel(f_right, text=f"CAMPOS: {cat.upper()}", font=("Arial",11,"bold"),
                             text_color="#c9a84c").pack(anchor="w", padx=8, pady=(8,4))
                _get_cat_data[0] = self._build_cat_fields(f_right, cat, win, datos)
            except Exception as e:
                ctk.CTkLabel(f_right, text=f"Error cargando categoria:\n{str(e)}", 
                             font=("Arial",10), text_color="#e74c3c").pack(anchor="w", padx=8, pady=8)
                _get_cat_data[0] = lambda: {}

        cmb_cat.configure(command=lambda v: _rebuild_right(v))
        _rebuild_right(datos[2] if datos else "Isla")

        def _guardar():
            try:
                titulo = ent_titulo.get().strip()
                if not titulo: messagebox.showwarning("!","El titulo es obligatorio."); return
                desc = txt_desc.get("0.0","end").strip()
                cat = cmb_cat.get()
                f_ini = ent_f_ini.get().strip(); f_fin = ent_f_fin.get().strip()
                fechas_str = ",".join(_fechas_esp)
                turnos_sel = [t for t,v in turno_vars.items() if v.get()]
                if not turnos_sel:
                    if not messagebox.askyesno("Sin turno","No seleccionaste turnos. Aplica para todos?"): return
                    turnos_sel = ["Manana","Tarde","Noche"]
                turnos_csv = ",".join(turnos_sel)
                cat_data = _get_cat_data[0]() if _get_cat_data[0] else {}

                # Asegurar que todos los valores de cat_data sean strings (uid_refs puede ser lista)
                def _to_str(v):
                    if isinstance(v, list): return ",".join(str(x) for x in v)
                    return str(v) if v is not None else ""

                uid_refs_str   = _to_str(cat_data.get("uid_refs",""))
                sector_str     = _to_str(cat_data.get("sector",""))
                marca_str      = _to_str(cat_data.get("marca",""))
                isla_refs_str  = _to_str(cat_data.get("isla_refs",""))
                subtipo_str    = _to_str(cat_data.get("subtipo",""))
                extras_str     = _to_str(cat_data.get("extras",""))

                ahora = datetime.now().strftime("%d/%m/%Y %H:%M")
                conn = get_db_connection(); c = conn.cursor()
                if es_edicion:
                    c.execute("""UPDATE tareas_programadas SET titulo=?,descripcion=?,categoria=?,uid_refs=?,
                                 fecha_inicio=?,fecha_fin=?,turno_asignado=?,fechas=?,sector=?,marca=?,
                                 isla_refs=?,subtipo=?,turnos_csv=?,extras_json=? WHERE id=?""",
                              (titulo,desc,cat,uid_refs_str,f_ini,f_fin,turnos_csv,fechas_str,
                               sector_str,marca_str,isla_refs_str,subtipo_str,turnos_csv,extras_str,tarea_id))
                    c.execute("DELETE FROM tareas_subtareas WHERE tarea_id=?",(tarea_id,))
                    nuevo_id = tarea_id
                else:
                    c.execute("""INSERT INTO tareas_programadas
                        (titulo,descripcion,categoria,uid_refs,fecha_inicio,fecha_fin,turno_asignado,
                         fechas,sector,marca,isla_refs,subtipo,turnos_csv,extras_json,estado,creado_por,fecha_creacion)
                        VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)""",
                        (titulo,desc,cat,uid_refs_str,f_ini,f_fin,turnos_csv,fechas_str,
                         sector_str,marca_str,isla_refs_str,subtipo_str,turnos_csv,extras_str,
                         "Pendiente",self.usuario_actual,ahora))
                    nuevo_id = c.lastrowid
                for i,sub in enumerate(subs_data):
                    c.execute("""INSERT INTO tareas_subtareas
                        (tarea_id,titulo,descripcion,division_tipo,division_valor,estado,orden,dia,turnos_sub)
                        VALUES (?,?,?,?,?,?,?,?,?)""",
                        (nuevo_id,sub["titulo"],sub.get("desc",""),sub.get("div_tipo",""),
                         sub.get("div_val",""),"Pendiente",i,sub.get("dia",""),sub.get("turnos_sub","")))
                conn.commit(); conn.close()
                registrar_auditoria(self.usuario_actual,self.rol_actual,"Tarea",
                                    "Editar" if es_edicion else "Crear",
                                    f"'{titulo}' - {cat} | Turnos: {turnos_csv}")
                backup_automatico()
                self._tareas_admin_recargar()
                self._tareas_ver_recargar()
                self.after(500, self._status_tick)
                if not es_edicion:
                    self.after(300, lambda: self._mail_nueva_tarea(titulo, cat, turnos_csv, desc))
                win.destroy()
                messagebox.showinfo("OK","Tarea guardada correctamente.")
            except Exception as e:
                import traceback, pathlib
                log_path = pathlib.Path.home() / "Documents" / "control_slots_error.log"
                with open(log_path, "a", encoding="utf-8") as lf:
                    lf.write(f"\n--- {datetime.now()} ---\n")
                    lf.write(traceback.format_exc())
                messagebox.showerror("Error al guardar",
                    f"Error: {str(e)}\n\nLog guardado en:\n{log_path}")

        btn_save.configure(command=_guardar)


    def _mail_nueva_tarea(self, titulo, categoria, turnos, descripcion):
        """Envía mail automático por Outlook cuando se crea una tarea nueva.
        Para: mail servicio técnico (configurable)
        CC: mails de admin/supervisores (excepto quien crea)
        """
        try:
            import win32com.client as win32
            conn = get_db_connection(); c = conn.cursor()

            # Mail destino: servicio técnico
            c.execute("SELECT valor FROM config_app WHERE clave='mail_serviciotecnico'")
            row = c.fetchone(); mail_st = (row[0] if row else "").strip()

            # CC: mails de admin/supervisor (excepto el usuario actual)
            c.execute("SELECT mail FROM usuarios WHERE rol IN ('admin','supervisor') AND usuario!=? AND mail!='' AND mail IS NOT NULL",
                      (self.usuario_actual,))
            mails_cc = [r[0].strip() for r in c.fetchall() if r[0]]
            conn.close()

            if not mail_st and not mails_cc:
                return  # Sin destinatarios configurados

            outlook = win32.Dispatch("Outlook.Application")
            mail = outlook.CreateItem(0)

            if mail_st:
                mail.Recipients.Add(mail_st)
            for m in mails_cc:
                rec = mail.Recipients.Add(m)
                rec.Type = 2  # olCC

            mail.Subject = f"📌 Nueva Tarea: {titulo}"
            turnos_display = turnos.replace(",", " / ")
            mail.HTMLBody = f"""
            <html><body style='font-family:Arial;font-size:13px;color:#333;'>
            <div style='background:#1a1a2e;padding:16px;border-radius:8px;max-width:600px;'>
              <h2 style='color:#c9a84c;margin:0 0 12px;'>📌 Nueva Tarea Programada</h2>
              <table style='width:100%;border-collapse:collapse;'>
                <tr><td style='padding:7px 12px;background:#111122;color:#aaa;width:130px;border-radius:4px;'><b>Título</b></td>
                    <td style='padding:7px 12px;background:#16161d;color:#fff;border-radius:4px;'>{titulo}</td></tr>
                <tr><td style='padding:7px 12px;background:#111122;color:#aaa;'><b>Categoría</b></td>
                    <td style='padding:7px 12px;background:#16161d;color:#fff;'>{categoria}</td></tr>
                <tr><td style='padding:7px 12px;background:#111122;color:#aaa;'><b>Turnos</b></td>
                    <td style='padding:7px 12px;background:#16161d;color:#fff;'>{turnos_display}</td></tr>
                <tr><td style='padding:7px 12px;background:#111122;color:#aaa;'><b>Descripción</b></td>
                    <td style='padding:7px 12px;background:#16161d;color:#fff;'>{descripcion or "—"}</td></tr>
                <tr><td style='padding:7px 12px;background:#111122;color:#aaa;'><b>Creada por</b></td>
                    <td style='padding:7px 12px;background:#16161d;color:#c9a84c;'><b>{self.usuario_actual}</b></td></tr>
                <tr><td style='padding:7px 12px;background:#111122;color:#aaa;'><b>Fecha</b></td>
                    <td style='padding:7px 12px;background:#16161d;color:#fff;'>{datetime.now().strftime("%d/%m/%Y %H:%M")}</td></tr>
              </table>
              <p style='color:#555;font-size:11px;margin-top:16px;'>Sistema de Control — Casino Victoria MDQ</p>
            </div>
            </body></html>
            """
            mail.Send()
        except Exception:
            pass  # Falla silenciosamente

    def _build_cat_fields(self, parent, categoria, win, datos=None):
        sectores = self._maestro_sectores()
        marcas_todas = self._maestro_marcas()
        if not sectores and not marcas_todas:
            ctk.CTkLabel(parent, text="⚠ Maestro no cargado.\nSubí el Excel en la sección Maestro/Plano\npara ver sectores, islas y marcas.",
                         font=("Arial",10), text_color="#e67e22", justify="center").pack(pady=20)
        RACK_SECS = ["Nacar","Oval","Terraza","Paris","Rivadavia"]
        pre_sector   = [s.strip() for s in (datos[9]  if datos and len(datos)>9  and datos[9]  else "").split(",") if s.strip()]
        pre_marca    = [m.strip() for m in (datos[10] if datos and len(datos)>10 and datos[10] else "").split(",") if m.strip()]
        pre_isla     = [i.strip() for i in (datos[11] if datos and len(datos)>11 and datos[11] else "").split(",") if i.strip()]
        pre_subtipo  = datos[12] if datos and len(datos)>12 and datos[12] else ""
        pre_uid_refs = [u.strip() for u in (datos[3] if datos and datos[3] else "").split(",") if u.strip()]
        try:
            import json as _json2
            pre_extras = _json2.loads(datos[14]) if datos and len(datos)>14 and datos[14] else {}
        except: pre_extras = {}

        get_fns = {}

        def _filtrar_btn(get_sec_fn, rebuild_isl_fn):
            ctk.CTkButton(parent, text="Filtrar islas segun sector", height=26,
                          fg_color="#2c3e50", font=("Arial",9),
                          command=lambda: rebuild_isl_fn(self._maestro_islas(get_sec_fn()))).pack(padx=8, pady=(0,4), anchor="w")

        if categoria == "Isla":
            f_s,get_s,_ = self._make_multicheck(parent, sectores, "Sector/es:", presel=pre_sector, height=100)
            f_s.pack(fill="x", padx=8, pady=(0,4))
            f_i,get_i,rebuild_i = self._make_multicheck(parent, self._maestro_islas(pre_sector or None), "Isla/s:", presel=pre_isla, height=100)
            _filtrar_btn(get_s, rebuild_i)
            f_i.pack(fill="x", padx=8, pady=(0,4))
            f_m,get_m,_ = self._make_multicheck(parent, ["(Todas)"]+marcas_todas, "Marca (opcional):", presel=pre_marca, height=80)
            f_m.pack(fill="x", padx=8, pady=(0,4))
            f_u,get_u = self._make_uid_multiselect(parent, win, preselected=pre_uid_refs, label="UIDs (opcional)")
            f_u.pack(fill="x", padx=8, pady=(0,4))
            get_fns = {"sector": lambda: ",".join(get_s()),
                       "isla_refs": lambda: ",".join(get_i()),
                       "marca": lambda: ",".join(m for m in get_m() if m != "(Todas)"),
                       "uid_refs": get_u}

        elif categoria == "UID / Maquina":
            f_m,get_m,_ = self._make_multicheck(parent, ["(Todas)"]+marcas_todas, "Marca:", presel=pre_marca or ["(Todas)"], height=80)
            f_m.pack(fill="x", padx=8, pady=(0,4))
            f_s,get_s,_ = self._make_multicheck(parent, ["(Todos)"]+sectores, "Sector (opcional):", presel=pre_sector, height=80)
            f_s.pack(fill="x", padx=8, pady=(0,4))
            f_i,get_i,rebuild_i = self._make_multicheck(parent, self._maestro_islas(), "Isla/s (opcional):", presel=pre_isla, height=80)
            _filtrar_btn(lambda: [s for s in get_s() if s != "(Todos)"], rebuild_i)
            f_i.pack(fill="x", padx=8, pady=(0,4))
            f_u,get_u = self._make_uid_multiselect(parent, win, preselected=pre_uid_refs, label="UIDs *")
            f_u.pack(fill="x", padx=8, pady=(0,4))
            get_fns = {"marca": lambda: ",".join(m for m in get_m() if m != "(Todas)"),
                       "sector": lambda: ",".join(s for s in get_s() if s != "(Todos)"),
                       "isla_refs": lambda: ",".join(get_i()),
                       "uid_refs": get_u}

        elif categoria == "Sala":
            f_s,get_s,_ = self._make_multicheck(parent, ["(Todos)"]+sectores, "Sector/es:", presel=pre_sector, height=100)
            f_s.pack(fill="x", padx=8, pady=(0,4))
            f_i,get_i,rebuild_i = self._make_multicheck(parent, self._maestro_islas(), "Isla/s (opcional):", presel=pre_isla, height=80)
            _filtrar_btn(lambda: [s for s in get_s() if s != "(Todos)"], rebuild_i)
            f_i.pack(fill="x", padx=8, pady=(0,4))
            f_m,get_m,_ = self._make_multicheck(parent, ["(Todas)"]+marcas_todas, "Marca (opcional):", presel=pre_marca, height=80)
            f_m.pack(fill="x", padx=8, pady=(0,4))
            f_u,get_u = self._make_uid_multiselect(parent, win, preselected=pre_uid_refs, label="UIDs (opcional)")
            f_u.pack(fill="x", padx=8, pady=(0,4))
            get_fns = {"sector": lambda: ",".join(s for s in get_s() if s != "(Todos)"),
                       "isla_refs": lambda: ",".join(get_i()),
                       "marca": lambda: ",".join(m for m in get_m() if m != "(Todas)"),
                       "uid_refs": get_u}

        elif categoria == "Relevamiento":
            opciones_rel = self._get_cat_opciones("Relevamiento")
            ctk.CTkLabel(parent, text="Motivo:", font=("Arial",10,"bold"), text_color="#c9a84c", anchor="w").pack(anchor="w", padx=8, pady=(0,2))
            cmb_motivo = ctk.CTkComboBox(parent, width=360, values=opciones_rel if opciones_rel else ["General"])
            cmb_motivo.set(pre_subtipo if pre_subtipo else (opciones_rel[0] if opciones_rel else "General"))
            cmb_motivo.pack(padx=8, pady=(0,8), anchor="w")
            get_fns["subtipo"] = lambda: cmb_motivo.get()
            f_s,get_s,_ = self._make_multicheck(parent, ["(Todos)"]+sectores, "Sector/es:", presel=pre_sector, height=90)
            f_s.pack(fill="x", padx=8, pady=(0,4))
            f_i,get_i,_ = self._make_multicheck(parent, self._maestro_islas(), "Isla/s (opcional):", presel=pre_isla, height=80)
            f_i.pack(fill="x", padx=8, pady=(0,4))
            f_m,get_m,_ = self._make_multicheck(parent, ["(Todas)"]+marcas_todas, "Marca (opcional):", presel=pre_marca, height=80)
            f_m.pack(fill="x", padx=8, pady=(0,4))
            f_u,get_u = self._make_uid_multiselect(parent, win, preselected=pre_uid_refs, label="UIDs (opcional)")
            f_u.pack(fill="x", padx=8, pady=(0,8))
            ctk.CTkLabel(parent, text="Opciones adicionales:", font=("Arial",10,"bold"), text_color="#c9a84c", anchor="w").pack(anchor="w", padx=8, pady=(4,2))
            f_sw = ctk.CTkFrame(parent, fg_color="#111122", corner_radius=6); f_sw.pack(fill="x", padx=8, pady=(0,8))
            sw_vars = {}
            for sw in ["Comunicacion","Progresivo","Rosetea","Termicas"]:
                var = ctk.BooleanVar(value=pre_extras.get(sw,False)); sw_vars[sw] = var
                ctk.CTkCheckBox(f_sw, text=sw, variable=var, font=("Arial",11)).pack(anchor="w", padx=8, pady=3)
            import json as _json3
            get_fns.update({"sector": lambda: ",".join(s for s in get_s() if s != "(Todos)"),
                            "isla_refs": lambda: ",".join(get_i()),
                            "marca": lambda: ",".join(m for m in get_m() if m != "(Todas)"),
                            "uid_refs": get_u,
                            "extras": lambda: _json3.dumps({k: v.get() for k,v in sw_vars.items()})})

        elif categoria == "Auditoria":
            f_s,get_s,_ = self._make_multicheck(parent, ["(Todos)"]+sectores, "Sector/es:", presel=pre_sector, height=90)
            f_s.pack(fill="x", padx=8, pady=(0,4))
            f_m,get_m,_ = self._make_multicheck(parent, ["(Todas)"]+marcas_todas, "Marca/s:", presel=pre_marca, height=80)
            f_m.pack(fill="x", padx=8, pady=(0,4))
            f_i,get_i,rebuild_i = self._make_multicheck(parent, ["(Todas)"]+self._maestro_islas(), "Isla/s:", presel=pre_isla, height=90)
            _filtrar_btn(lambda: [s for s in get_s() if s != "(Todos)"], rebuild_i)
            f_i.pack(fill="x", padx=8, pady=(0,4))
            f_u,get_u = self._make_uid_multiselect(parent, win, preselected=pre_uid_refs, label="UIDs (opcional)")
            f_u.pack(fill="x", padx=8, pady=(0,4))
            get_fns = {"sector": lambda: ",".join(s for s in get_s() if s != "(Todos)"),
                       "marca": lambda: ",".join(m for m in get_m() if m != "(Todas)"),
                       "isla_refs": lambda: ",".join(i for i in get_i() if i != "(Todas)"),
                       "uid_refs": get_u}

        elif categoria == "Actualizacion":
            opciones_act = self._get_cat_opciones("Actualizacion")
            if not opciones_act: opciones_act = self._get_cat_opciones("Actualizacion") or ["Firmware"]
            ctk.CTkLabel(parent, text="Tipo de actualizacion:", font=("Arial",10,"bold"), text_color="#c9a84c", anchor="w").pack(anchor="w", padx=8, pady=(0,2))
            cmb_act = ctk.CTkComboBox(parent, width=360, values=opciones_act)
            cmb_act.set(pre_subtipo if pre_subtipo else opciones_act[0])
            cmb_act.pack(padx=8, pady=(0,8), anchor="w")
            get_fns["subtipo"] = lambda: cmb_act.get()
            f_s,get_s,_ = self._make_multicheck(parent, ["(Todos)"]+sectores, "Sector/es:", presel=pre_sector, height=90)
            f_s.pack(fill="x", padx=8, pady=(0,4))
            f_m,get_m,_ = self._make_multicheck(parent, ["(Todas)"]+marcas_todas, "Marca/s:", presel=pre_marca, height=80)
            f_m.pack(fill="x", padx=8, pady=(0,4))
            f_i,get_i,rebuild_i = self._make_multicheck(parent, ["(Todas)"]+self._maestro_islas(), "Isla/s:", presel=pre_isla, height=90)
            _filtrar_btn(lambda: [s for s in get_s() if s != "(Todos)"], rebuild_i)
            f_i.pack(fill="x", padx=8, pady=(0,4))
            f_u,get_u = self._make_uid_multiselect(parent, win, preselected=pre_uid_refs, label="UIDs (opcional)")
            f_u.pack(fill="x", padx=8, pady=(0,4))
            get_fns.update({"sector": lambda: ",".join(s for s in get_s() if s != "(Todos)"),
                            "marca": lambda: ",".join(m for m in get_m() if m != "(Todas)"),
                            "isla_refs": lambda: ",".join(i for i in get_i() if i != "(Todas)"),
                            "uid_refs": get_u})

        elif categoria == "Taller":
            opciones_tall = self._get_cat_opciones("Taller")
            f_tall,get_tall,_ = self._make_multicheck(parent, opciones_tall, "Tipo de trabajo:", presel=[pre_subtipo] if pre_subtipo else [], height=130)
            f_tall.pack(fill="x", padx=8, pady=(0,8))
            f_u,get_u = self._make_uid_multiselect(parent, win, preselected=pre_uid_refs, label="UIDs (maquinas en taller)")
            f_u.pack(fill="x", padx=8, pady=(0,4))
            get_fns = {"subtipo": lambda: ",".join(get_tall()), "uid_refs": get_u}

        elif categoria == "Rack":
            f_s,get_s,_ = self._make_multicheck(parent, ["(Todos)"]+RACK_SECS, "Sector del rack:", presel=pre_sector, height=120)
            f_s.pack(fill="x", padx=8, pady=(0,8))
            opciones_rack = self._get_cat_opciones("Rack")
            f_r,get_r,_ = self._make_multicheck(parent, opciones_rack, "Tipo de trabajo:", presel=[pre_subtipo] if pre_subtipo else [], height=90)
            f_r.pack(fill="x", padx=8, pady=(0,4))
            get_fns = {"sector": lambda: ",".join(s for s in get_s() if s != "(Todos)"),
                       "subtipo": lambda: ",".join(get_r())}

        elif categoria == "Otros":
            opciones_otros = self._get_cat_opciones("Otros")
            get_o_fn = lambda: []
            if opciones_otros:
                f_o,get_o_fn2,_ = self._make_multicheck(parent, opciones_otros, "Opciones:", presel=[pre_subtipo] if pre_subtipo else [], height=100)
                f_o.pack(fill="x", padx=8, pady=(0,6))
                get_o_fn = get_o_fn2
            ctk.CTkLabel(parent, text="O describilo libremente:", font=("Arial",9), text_color="#888", anchor="w").pack(anchor="w", padx=8, pady=(4,2))
            ent_otros = ctk.CTkEntry(parent, width=400, placeholder_text="Describe la tarea...")
            ent_otros.pack(padx=8, pady=(0,8), anchor="w")
            if pre_subtipo and pre_subtipo not in (opciones_otros or []): ent_otros.insert(0, pre_subtipo)
            get_fns["subtipo"] = lambda: ent_otros.get().strip() or ",".join(get_o_fn())

        def get_data():
            result = {}
            for key, fn in get_fns.items():
                try: result[key] = fn()
                except: result[key] = ""
            return result
        return get_data

    def _gestionar_opciones_popup(self):
        CATS = ["Relevamiento","Taller","Rack","Auditoria","Actualizacion","Otros"]
        win = ctk.CTkToplevel(self); win.title("Gestionar opciones de categorias")
        win.geometry("620x520"); win.grab_set(); win.bind("<Escape>", lambda e: win.destroy())
        x=(win.winfo_screenwidth()-620)//2; y=(win.winfo_screenheight()-520)//2
        win.geometry(f"620x520+{x}+{y}")
        ctk.CTkLabel(win, text="Opciones editables por categoria",
                     font=("Arial",14,"bold"), text_color="#c9a84c").pack(pady=(14,8))
        f_top2 = ctk.CTkFrame(win, fg_color="transparent"); f_top2.pack(fill="x", padx=16)
        ctk.CTkLabel(f_top2, text="Categoria:", font=("Arial",11)).pack(side="left", padx=(0,8))
        cmb_cat2 = ctk.CTkComboBox(f_top2, values=CATS, width=200); cmb_cat2.set(CATS[0]); cmb_cat2.pack(side="left")
        f_list = ctk.CTkScrollableFrame(win, fg_color="#111122", height=300); f_list.pack(fill="x", padx=16, pady=8)
        def _cargar(cat=None):
            cat = cat or cmb_cat2.get()
            for w in f_list.winfo_children(): w.destroy()
            conn = get_db_connection(); c = conn.cursor()
            c.execute("SELECT id,opcion,activa FROM tareas_cats_opciones WHERE categoria=? ORDER BY orden",(cat,))
            rows = c.fetchall(); conn.close()
            if not rows:
                ctk.CTkLabel(f_list, text="Sin opciones. Agrega una abajo.", text_color="#555", font=("Arial",10)).pack(pady=10)
                return
            for rid, opcion, activa in rows:
                fr = ctk.CTkFrame(f_list, fg_color="#1c1c2e", corner_radius=4); fr.pack(fill="x", pady=2)
                ctk.CTkLabel(fr, text=opcion, font=("Arial",11), anchor="w").pack(side="left", padx=8, fill="x", expand=True)
                color_a = "#27ae60" if activa else "#7f8c8d"
                def _toggle(rid=rid, activa=activa):
                    conn2=get_db_connection(); c2=conn2.cursor()
                    c2.execute("UPDATE tareas_cats_opciones SET activa=? WHERE id=?",(0 if activa else 1,rid))
                    conn2.commit(); conn2.close(); _cargar()
                ctk.CTkButton(fr, text="Activa" if activa else "Inactiva", width=80, height=24,
                              fg_color=color_a, command=_toggle).pack(side="right", padx=2)
                def _del(rid=rid):
                    if messagebox.askyesno("Eliminar","Eliminar esta opcion?"):
                        conn2=get_db_connection(); c2=conn2.cursor()
                        c2.execute("DELETE FROM tareas_cats_opciones WHERE id=?",(rid,))
                        conn2.commit(); conn2.close(); _cargar()
                ctk.CTkButton(fr, text="Borrar", width=60, height=24, fg_color="#4a1010", command=_del).pack(side="right", padx=2)
        cmb_cat2.configure(command=_cargar); _cargar()
        f_add = ctk.CTkFrame(win, fg_color="transparent"); f_add.pack(fill="x", padx=16, pady=4)
        ent_new = ctk.CTkEntry(f_add, width=400, placeholder_text="Nueva opcion..."); ent_new.pack(side="left", padx=(0,8))
        def _agregar():
            txt = ent_new.get().strip()
            if not txt: return
            cat = cmb_cat2.get()
            conn=get_db_connection(); c=conn.cursor()
            c.execute("SELECT COALESCE(MAX(orden),0) FROM tareas_cats_opciones WHERE categoria=?",(cat,))
            max_ord = c.fetchone()[0]
            c.execute("INSERT INTO tareas_cats_opciones (categoria,opcion,orden,activa) VALUES (?,?,?,1)",(cat,txt,max_ord+1))
            conn.commit(); conn.close(); ent_new.delete(0,"end"); _cargar()
        ctk.CTkButton(f_add, text="+ Agregar", width=100, height=32, fg_color="#27ae60", command=_agregar).pack(side="left")
        ctk.CTkButton(win, text="Cerrar", width=120, height=36, fg_color="#555", command=win.destroy).pack(pady=12)

    # =========================================================================
    # MODULO: CAJA CHICA
    # =========================================================================

    def _fmt_pesos(self, monto):
        return f"$ {monto:,.0f}".replace(",",".")

    def setup_caja_chica(self):
        p = self._panels["caja_chica"]
        f_head = ctk.CTkFrame(p, fg_color="#1a1a2e", corner_radius=0, height=56)
        f_head.pack(fill="x"); f_head.pack_propagate(False)
        ctk.CTkLabel(f_head, text="CAJA CHICA", font=("Arial",18,"bold"), text_color="#c9a84c").pack(side="left", padx=20, pady=12)
        ctk.CTkButton(f_head, text="+ Nuevo gasto", width=120, height=34, fg_color="#27ae60",
                      command=self._caja_nuevo_gasto).pack(side="right", padx=12, pady=10)
        ctk.CTkButton(f_head, text="Rendir caja", width=120, height=34, fg_color="#8e44ad",
                      command=self._caja_rendir).pack(side="right", padx=4, pady=10)
        ctk.CTkButton(f_head, text="Config. caja", width=120, height=34, fg_color="#2980b9",
                      command=self._caja_configurar).pack(side="right", padx=4, pady=10)
        ctk.CTkButton(f_head, text="📋 Historial", width=120, height=34, fg_color="#16a085",
                      command=self._caja_historial_rendiciones).pack(side="right", padx=4, pady=10)
        ctk.CTkButton(f_head, text="📒 Libro Gastos", width=130, height=34, fg_color="#6c3483",
                      command=self._caja_libro_gastos).pack(side="right", padx=4, pady=10)
        self._caja_f_stats = ctk.CTkFrame(p, fg_color="#111122", height=56)
        self._caja_f_stats.pack(fill="x"); self._caja_f_stats.pack_propagate(False)
        self._caja_lbl_mes     = ctk.CTkLabel(self._caja_f_stats, text="Mes: --", font=("Arial",11), text_color="#c9a84c")
        self._caja_lbl_mes.pack(side="left", padx=16, pady=16)
        self._caja_lbl_inicial = ctk.CTkLabel(self._caja_f_stats, text="Inicial: --", font=("Arial",12), text_color="#aaaaaa")
        self._caja_lbl_inicial.pack(side="left", padx=16)
        self._caja_lbl_gastado = ctk.CTkLabel(self._caja_f_stats, text="Gastado: --", font=("Arial",12), text_color="#e74c3c")
        self._caja_lbl_gastado.pack(side="left", padx=16)
        self._caja_lbl_saldo   = ctk.CTkLabel(self._caja_f_stats, text="Saldo: --", font=("Arial",14,"bold"), text_color="#27ae60")
        self._caja_lbl_saldo.pack(side="left", padx=16)
        self._caja_lbl_rendida = ctk.CTkLabel(self._caja_f_stats, text="", font=("Arial",11,"bold"), text_color="#8e44ad")
        self._caja_lbl_rendida.pack(side="left", padx=8)
        f_filt = ctk.CTkFrame(p, fg_color="#0d0d1a", height=44); f_filt.pack(fill="x"); f_filt.pack_propagate(False)
        ctk.CTkLabel(f_filt, text="Categoria:", font=("Arial",11), text_color="#888").pack(side="left", padx=12, pady=10)
        self._caja_cmb_cat = ctk.CTkComboBox(f_filt, values=["Todas","Insumos","Repuestos","Servicios","Herramientas","Otro"],
                                              width=140, command=lambda _: self._caja_recargar())
        self._caja_cmb_cat.set("Todas"); self._caja_cmb_cat.pack(side="left", padx=4, pady=8)
        self._caja_scroll = ctk.CTkScrollableFrame(p, fg_color="#0d0d1a")
        self._caja_scroll.pack(fill="both", expand=True, padx=8, pady=8)
        self._caja_recargar()



    def _caja_libro_gastos(self):
        """Historial global de todos los gastos de todas las cajas, con filtros."""
        win = ctk.CTkToplevel(self); win.title("Libro de Gastos — Historial Completo")
        win.geometry("900x600"); win.grab_set(); win.bind('<Escape>', lambda e: win.destroy())
        x=(win.winfo_screenwidth()-900)//2; y=(win.winfo_screenheight()-600)//2; win.geometry(f"900x600+{x}+{y}")

        ctk.CTkLabel(win, text="📒 Libro de Gastos", font=("Arial",14,"bold"), text_color="#c9a84c").pack(pady=(10,4))

        # Filtros
        f_filt = ctk.CTkFrame(win, fg_color="#111122", height=48)
        f_filt.pack(fill="x", padx=8, pady=(0,4)); f_filt.pack_propagate(False)

        ctk.CTkLabel(f_filt, text="Buscar:", font=("Arial",10), text_color="#888").pack(side="left", padx=(10,4), pady=12)
        ent_bus = ctk.CTkEntry(f_filt, width=200, placeholder_text="Descripción o proveedor...")
        ent_bus.pack(side="left", padx=4, pady=10)

        ctk.CTkLabel(f_filt, text="Categoría:", font=("Arial",10), text_color="#888").pack(side="left", padx=(12,4))
        cmb_cat = ctk.CTkComboBox(f_filt, values=["Todas","Insumos","Repuestos","Servicios","Herramientas","Otro"], width=130)
        cmb_cat.set("Todas"); cmb_cat.pack(side="left", padx=4, pady=10)

        ctk.CTkLabel(f_filt, text="Tipo:", font=("Arial",10), text_color="#888").pack(side="left", padx=(12,4))
        cmb_tipo = ctk.CTkComboBox(f_filt, values=["Todos","EGRESO","RECARGA"], width=110)
        cmb_tipo.set("Todos"); cmb_tipo.pack(side="left", padx=4, pady=10)

        ctk.CTkLabel(f_filt, text="Mes:", font=("Arial",10), text_color="#888").pack(side="left", padx=(12,4))
        # Obtener meses disponibles
        conn0 = get_db_connection(); c0 = conn0.cursor()
        c0.execute("SELECT DISTINCT cc.mes_anio FROM caja_chica_movimientos m JOIN caja_chica_config cc ON m.config_id=cc.id ORDER BY cc.mes_anio DESC")
        meses_disp = ["Todos"] + [r[0] for r in c0.fetchall() if r[0]]
        conn0.close()
        cmb_mes = ctk.CTkComboBox(f_filt, values=meses_disp, width=130)
        cmb_mes.set("Todos"); cmb_mes.pack(side="left", padx=4, pady=10)

        ctk.CTkButton(f_filt, text="🔍 Filtrar", width=80, height=30, fg_color="#2980b9",
                      command=lambda: _recargar()).pack(side="left", padx=8, pady=10)

        # Totalizador
        lbl_total = ctk.CTkLabel(win, text="Total: $0", font=("Arial",11,"bold"), text_color="#27ae60")
        lbl_total.pack(anchor="e", padx=16, pady=2)

        # Scroll
        f_scroll = ctk.CTkScrollableFrame(win, fg_color="#0d0d1a")
        f_scroll.pack(fill="both", expand=True, padx=8, pady=(0,8))

        def _recargar():
            for w in f_scroll.winfo_children(): w.destroy()
            conn = get_db_connection(); c = conn.cursor()
            q = """SELECT m.id, m.fecha, m.descripcion, m.categoria, m.monto, m.tipo, m.usuario, cc.mes_anio
                   FROM caja_chica_movimientos m
                   LEFT JOIN caja_chica_config cc ON m.config_id = cc.id
                   WHERE 1=1"""
            params = []
            bus = ent_bus.get().strip()
            if bus: q += " AND (m.descripcion LIKE ? OR m.categoria LIKE ?)"; params += [f"%{bus}%", f"%{bus}%"]
            cat = cmb_cat.get()
            if cat != "Todas": q += " AND m.categoria=?"; params.append(cat)
            tipo = cmb_tipo.get()
            if tipo != "Todos": q += " AND m.tipo=?"; params.append(tipo)
            mes = cmb_mes.get()
            if mes != "Todos": q += " AND cc.mes_anio=?"; params.append(mes)
            q += " ORDER BY m.fecha_iso DESC, m.id DESC LIMIT 500"
            c.execute(q, params); rows = c.fetchall(); conn.close()

            total_eg = sum(r[4] for r in rows if r[5]=="EGRESO")
            total_rec = sum(r[4] for r in rows if r[5]=="RECARGA")
            lbl_total.configure(text=f"Registros: {len(rows)}  |  Gastos: {self._fmt_pesos(total_eg)}  |  Recargas: {self._fmt_pesos(total_rec)}")

            if not rows:
                ctk.CTkLabel(f_scroll, text="No hay registros con ese filtro.", font=("Arial",11), text_color="#555").pack(pady=30)
                return

            for mid, fecha, desc, cat, monto, tipo, usuario, mes_anio in rows:
                es_eg = tipo == "EGRESO"
                color = "#e74c3c" if es_eg else "#27ae60"; signo = "-" if es_eg else "+"
                card = ctk.CTkFrame(f_scroll, fg_color="#1c1c2e", corner_radius=4); card.pack(fill="x", padx=4, pady=2)
                f_r = ctk.CTkFrame(card, fg_color="transparent"); f_r.pack(fill="x", padx=8, pady=4)
                ctk.CTkLabel(f_r, text=fecha or "--", font=("Arial",9), text_color="#666", width=95, anchor="w").pack(side="left")
                ctk.CTkLabel(f_r, text=f"[{mes_anio or '?'}]", font=("Arial",9), text_color="#555", width=90, anchor="w").pack(side="left")
                ctk.CTkLabel(f_r, text=f"[{cat}]", font=("Arial",9), text_color="#888", width=100, anchor="w").pack(side="left")
                ctk.CTkLabel(f_r, text=desc, font=("Arial",10), text_color="#ddd", anchor="w").pack(side="left", fill="x", expand=True)
                ctk.CTkLabel(f_r, text=f"{signo} {self._fmt_pesos(monto)}", font=("Arial",10,"bold"), text_color=color, width=120, anchor="e").pack(side="right")
                ctk.CTkLabel(f_r, text=f"por {usuario}", font=("Arial",8), text_color="#444", width=80, anchor="e").pack(side="right")

        _recargar()
        ent_bus.bind("<Return>", lambda e: _recargar())

    def _caja_historial_rendiciones(self):
        """Muestra historial de todas las cajas rendidas."""
        win = ctk.CTkToplevel(self); win.title("Historial de Rendiciones")
        win.geometry("720x520"); win.grab_set(); win.bind('<Escape>', lambda e: win.destroy())
        x = (win.winfo_screenwidth()-720)//2; y = (win.winfo_screenheight()-520)//2; win.geometry(f"720x520+{x}+{y}")
        
        ctk.CTkLabel(win, text="Historial de Rendiciones", font=("Arial",14,"bold"), text_color="#c9a84c").pack(pady=(12,4))
        
        conn = get_db_connection(); c = conn.cursor()
        c.execute("""SELECT id, mes_anio, monto_inicial, fecha_apertura, monto_rendido, obs_rendicion, tipo_rendicion, excel_path
                     FROM caja_chica_config WHERE rendida=1 ORDER BY fecha_apertura DESC LIMIT 50""")
        rows = c.fetchall(); conn.close()
        
        if not rows:
            ctk.CTkLabel(win, text="No hay rendiciones registradas.", font=("Arial",11), text_color="#888").pack(pady=20)
            return
        
        f_scroll = ctk.CTkScrollableFrame(win, fg_color="#0d0d1a")
        f_scroll.pack(fill="both", expand=True, padx=8, pady=8)
        
        for conf_id, mes, monto_ini, fecha_ap, monto_rend, obs, tipo, excel_path in rows:
            f_row = ctk.CTkFrame(f_scroll, fg_color="#1a1a2e", border_width=1, border_color="#333", corner_radius=4)
            f_row.pack(fill="x", pady=4, padx=4)
            
            f_left = ctk.CTkFrame(f_row, fg_color="transparent")
            f_left.pack(side="left", fill="both", expand=True, padx=12, pady=8)
            
            lbl_mes = f"📅 {mes or fecha_ap}  —  ({tipo or 'Total'})"
            ctk.CTkLabel(f_left, text=lbl_mes, font=("Arial",11,"bold"), text_color="#c9a84c", anchor="w").pack(anchor="w")
            ctk.CTkLabel(f_left, text=f"Fondo: {self._fmt_pesos(monto_ini or 0)}  |  Rendido: {self._fmt_pesos(monto_rend or 0)}  |  Dif: {self._fmt_pesos((monto_ini or 0)-(monto_rend or 0))}",
                        font=("Arial",10), text_color="#aaa", anchor="w").pack(anchor="w", pady=2)
            if obs:
                ctk.CTkLabel(f_left, text=f"Obs: {obs}", font=("Arial",9), text_color="#666", anchor="w").pack(anchor="w")
            
            f_right = ctk.CTkFrame(f_row, fg_color="transparent")
            f_right.pack(side="right", padx=8, pady=8)
            
            color_btn = "#2980b9" if (excel_path and excel_path != '') else "#444"
            ctk.CTkButton(f_right, text="📂 Ver Excel", width=100, height=32, fg_color=color_btn, font=("Arial",9),
                         command=lambda ep=excel_path, m=mes: self._caja_abrir_excel(ep, m)).pack()

    def _caja_abrir_excel(self, excel_path, mes):
        """Abre el Excel específico de una rendición."""
        import platform, subprocess, os as _os
        from pathlib import Path

        if excel_path and excel_path.strip():
            ruta = excel_path.strip()
            if _os.path.exists(ruta):
                try:
                    if platform.system() == 'Windows': _os.startfile(ruta)
                    elif platform.system() == 'Darwin': subprocess.Popen(['open', ruta])
                    else: subprocess.Popen(['xdg-open', ruta])
                    return
                except Exception as e:
                    messagebox.showerror("Error", f"No se pudo abrir:\n{str(e)}")
                    return
            else:
                # Intentar buscar en carpeta estándar por nombre similar
                docs_path = Path.home() / "Documents" / "Caja_Chica"
                mes_clean = (mes or "").replace(" ","_")
                coincidencias = list(docs_path.glob(f"Caja_Chica_{mes_clean}*.xlsx")) if docs_path.exists() else []
                if coincidencias:
                    archivo = str(sorted(coincidencias)[-1])  # el más reciente
                    try:
                        if platform.system() == 'Windows': _os.startfile(archivo)
                        elif platform.system() == 'Darwin': subprocess.Popen(['open', archivo])
                        else: subprocess.Popen(['xdg-open', archivo])
                        return
                    except: pass
                # No se encontró
                docs_path_str = str(Path.home() / "Documents" / "Caja_Chica")
                if messagebox.askyesno("Archivo no encontrado",
                    f"No se encontró el Excel para {mes}.\n"
                    f"Ruta guardada:\n{ruta}\n\n"
                    f"¿Abrir la carpeta Caja_Chica para buscarlo?"):
                    try:
                        if platform.system() == 'Windows': _os.startfile(docs_path_str)
                        elif platform.system() == 'Darwin': subprocess.Popen(['open', docs_path_str])
                        else: subprocess.Popen(['xdg-open', docs_path_str])
                    except: pass
        else:
            messagebox.showwarning("Sin Excel", f"No hay Excel guardado para {mes}.\n"
                "Puede que esta caja fue rendida antes de que se implementara la generación de Excel.")

    def _caja_recargar(self):
        if not hasattr(self,"_caja_scroll"): return
        for w in self._caja_scroll.winfo_children(): w.destroy()
        conn = get_db_connection(); c = conn.cursor()
        c.execute("SELECT id,monto_inicial,fecha_apertura,mes_anio,descripcion,rendida,tipo_rendicion FROM caja_chica_config WHERE activa=1 ORDER BY id DESC LIMIT 1")
        conf = c.fetchone()
        if not conf:
            # Buscar la última caja rendida para mostrar info
            c.execute("SELECT mes_anio, monto_rendido, fecha_apertura FROM caja_chica_config ORDER BY id DESC LIMIT 1")
            ultima = c.fetchone(); conn.close()
            f_aviso = ctk.CTkFrame(self._caja_scroll, fg_color="#1a1a2e", corner_radius=8)
            f_aviso.pack(fill="x", padx=20, pady=30)
            if ultima and ultima[1]:
                ctk.CTkLabel(f_aviso, text="✅ Caja Rendida", font=("Arial",14,"bold"), text_color="#27ae60").pack(pady=(20,4))
                ctk.CTkLabel(f_aviso, text=f"Última rendición: {ultima[0] or ultima[2]}", font=("Arial",11), text_color="#aaa").pack(pady=2)
                ctk.CTkLabel(f_aviso, text=f"Monto rendido: {self._fmt_pesos(ultima[1])}", font=("Arial",11), text_color="#aaa").pack(pady=2)
            else:
                ctk.CTkLabel(f_aviso, text="Sin caja activa", font=("Arial",13,"bold"), text_color="#888").pack(pady=(20,4))
            ctk.CTkLabel(f_aviso, text="Para agregar gastos, primero creá una nueva caja.", font=("Arial",11), text_color="#c9a84c").pack(pady=8)
            ctk.CTkButton(f_aviso, text="+ Crear Nueva Caja", height=40, font=("Arial",12,"bold"), fg_color="#27ae60",
                         command=self._caja_configurar).pack(pady=(4,20), padx=40, fill="x")
            if hasattr(self,"_caja_lbl_inicial"):
                self._caja_lbl_mes.configure(text="Mes: --")
                self._caja_lbl_inicial.configure(text="Inicial: --")
                self._caja_lbl_gastado.configure(text="Gastado: --")
                self._caja_lbl_saldo.configure(text="Saldo: --", text_color="#888")
                self._caja_lbl_rendida.configure(text="")
            return
        conf_id,monto_inicial,fecha_ap,mes_anio,desc_conf,rendida,tipo_rend = conf
        cat_f = self._caja_cmb_cat.get() if hasattr(self,"_caja_cmb_cat") else "Todas"
        q = "SELECT id,fecha,descripcion,categoria,monto,tipo,usuario,archivo_path FROM caja_chica_movimientos WHERE config_id=?"
        params = [conf_id]
        if cat_f != "Todas": q += " AND categoria=?"; params.append(cat_f)
        q += " ORDER BY fecha_iso DESC, id DESC LIMIT 200"
        c.execute(q, params); movs = c.fetchall()
        c.execute("SELECT COALESCE(SUM(CASE WHEN tipo='EGRESO' THEN monto ELSE 0 END),0), COALESCE(SUM(CASE WHEN tipo='RECARGA' THEN monto ELSE 0 END),0) FROM caja_chica_movimientos WHERE config_id=?",(conf_id,))
        tot_eg,tot_rec = c.fetchone(); conn.close()
        saldo = monto_inicial + tot_rec - tot_eg
        if hasattr(self,"_caja_lbl_inicial"):
            self._caja_lbl_mes.configure(text=f"Mes: {mes_anio or '--'}")
            self._caja_lbl_inicial.configure(text=f"Inicial: {self._fmt_pesos(monto_inicial)}")
            self._caja_lbl_gastado.configure(text=f"Gastado: {self._fmt_pesos(tot_eg)}")
            color_s = "#27ae60" if saldo >= 0 else "#e74c3c"
            self._caja_lbl_saldo.configure(text=f"Saldo: {self._fmt_pesos(saldo)}", text_color=color_s)
            self._caja_lbl_rendida.configure(text=f"Rendida ({tipo_rend or 'Total'})" if rendida else "")
        if not movs:
            ctk.CTkLabel(self._caja_scroll, text="No hay movimientos aun.", font=("Arial",12), text_color="#555").pack(pady=30)
            return
        for mov in movs:
            mid,fecha,desc,cat,monto,tipo,usuario,arch = mov
            es_egreso = tipo=="EGRESO"
            color_m = "#e74c3c" if es_egreso else "#27ae60"; signo = "-" if es_egreso else "+"
            card = ctk.CTkFrame(self._caja_scroll, fg_color="#1c1c2e", corner_radius=6); card.pack(fill="x", padx=6, pady=3)
            f_row = ctk.CTkFrame(card, fg_color="transparent"); f_row.pack(fill="x", padx=10, pady=(8,2))
            ctk.CTkLabel(f_row, text=fecha, font=("Arial",10), text_color="#777", width=90, anchor="w").pack(side="left")
            ctk.CTkLabel(f_row, text=f"[{cat}]", font=("Arial",10), text_color="#888", width=110, anchor="w").pack(side="left")
            ctk.CTkLabel(f_row, text=desc, font=("Arial",11), text_color="#dddddd", anchor="w").pack(side="left", fill="x", expand=True)
            ctk.CTkLabel(f_row, text=f"{signo} {self._fmt_pesos(monto)}", font=("Arial",12,"bold"),
                         text_color=color_m, width=130, anchor="e").pack(side="right")
            f_row2 = ctk.CTkFrame(card, fg_color="transparent"); f_row2.pack(fill="x", padx=10, pady=(0,6))
            ctk.CTkLabel(f_row2, text=f"por {usuario}", font=("Arial",9), text_color="#555").pack(side="left")
            if arch and os.path.exists(arch):
                ctk.CTkButton(f_row2, text="Ver adjunto", width=90, height=22, font=("Arial",9), fg_color="#333",
                              command=lambda a=arch: os.startfile(a)).pack(side="left", padx=8)
            ctk.CTkButton(f_row2, text="Borrar", width=60, height=22, fg_color="#4a1010",
                          command=lambda i=mid: self._caja_eliminar(i)).pack(side="right")

    def _caja_nuevo_gasto(self):
        conn = get_db_connection(); c = conn.cursor()
        c.execute("SELECT id FROM caja_chica_config WHERE activa=1 ORDER BY id DESC LIMIT 1")
        if not c.fetchone():
            conn.close()
            if messagebox.askyesno("Sin caja activa","No hay caja activa.\nLa caja fue rendida o nunca fue configurada.\n\n¿Querés crear una nueva caja ahora?"):
                self._caja_configurar()
            return
        conn.close()
        self._caja_form("EGRESO")

    def _caja_form(self, tipo_default="EGRESO"):
        conn=get_db_connection(); c=conn.cursor()
        c.execute("SELECT id,rendida FROM caja_chica_config WHERE activa=1 ORDER BY id DESC LIMIT 1")
        conf=c.fetchone(); conn.close()
        if not conf: messagebox.showwarning("!","Primero configura la caja con 'Config. caja'."); return
        conf_id,rendida = conf
        if rendida:
            if not messagebox.askyesno("Caja rendida","Esta caja ya fue rendida. Agregar movimiento igual?"): return

        win=ctk.CTkToplevel(self); win.title("Nuevo Movimiento")
        win.geometry("520x680"); win.grab_set(); win.bind('<Escape>',lambda e: win.destroy())
        x=(win.winfo_screenwidth()-520)//2; y=(win.winfo_screenheight()-680)//2; win.geometry(f"520x680+{x}+{y}")

        ctk.CTkLabel(win, text="Nuevo Movimiento de Caja Chica", font=("Arial",13,"bold"), text_color="#c9a84c").pack(pady=(12,6))

        # Tipo + Categoría
        f_row1=ctk.CTkFrame(win,fg_color="transparent"); f_row1.pack(fill="x",padx=16,pady=4)
        ctk.CTkLabel(f_row1,text="Tipo:",font=("Arial",11)).pack(side="left",padx=(0,4))
        cmb_tipo=ctk.CTkComboBox(f_row1,values=["EGRESO","RECARGA"],width=110); cmb_tipo.set(tipo_default); cmb_tipo.pack(side="left",padx=(0,16))
        ctk.CTkLabel(f_row1,text="Categoría:",font=("Arial",11)).pack(side="left",padx=(0,4))
        cmb_cat=ctk.CTkComboBox(f_row1,width=140,values=["Insumos","Repuestos","Servicios","Herramientas","Combustible","Peajes","Refrigerios","Hospedaje","Estacionamiento","Otro"])
        cmb_cat.set("Insumos"); cmb_cat.pack(side="left")

        # Descripción
        ctk.CTkLabel(win,text="Descripción *",font=("Arial",11,"bold"),anchor="w").pack(anchor="w",padx=16,pady=(6,2))
        ent_desc=ctk.CTkEntry(win,width=480,placeholder_text="Ej: Compra de pasta termica x3"); ent_desc.pack(padx=16)

        # Proveedor + CUIT
        f_row2=ctk.CTkFrame(win,fg_color="transparent"); f_row2.pack(fill="x",padx=16,pady=(8,0))
        ctk.CTkLabel(f_row2,text="Proveedor:",font=("Arial",11)).pack(side="left",padx=(0,4))
        ent_prov=ctk.CTkEntry(f_row2,width=200,placeholder_text="Ej: Tecnolube S.A."); ent_prov.pack(side="left",padx=(0,12))
        ctk.CTkLabel(f_row2,text="CUIT:",font=("Arial",11)).pack(side="left",padx=(0,4))
        ent_cuit=ctk.CTkEntry(f_row2,width=130,placeholder_text="30-71376330-2"); ent_cuit.pack(side="left")

        # Comprobante + Fecha
        f_row3=ctk.CTkFrame(win,fg_color="transparent"); f_row3.pack(fill="x",padx=16,pady=(8,0))
        ctk.CTkLabel(f_row3,text="Comprobante Nº:",font=("Arial",11)).pack(side="left",padx=(0,4))
        ent_comp=ctk.CTkEntry(f_row3,width=150,placeholder_text="8-00000002909"); ent_comp.pack(side="left",padx=(0,16))
        ctk.CTkLabel(f_row3,text="Fecha:",font=("Arial",11)).pack(side="left",padx=(0,4))
        ent_fecha=ctk.CTkEntry(f_row3,width=110,placeholder_text="dd/mm/yyyy")
        ent_fecha.insert(0,datetime.now().strftime("%d/%m/%Y")); ent_fecha.pack(side="left")

        # ── SECCIÓN MONTOS ──
        ctk.CTkFrame(win,height=1,fg_color="#333").pack(fill="x",padx=16,pady=(12,4))
        ctk.CTkLabel(win,text="Montos",font=("Arial",11,"bold"),text_color="#c9a84c",anchor="w").pack(anchor="w",padx=16)

        # Checkbox IVA
        var_iva=ctk.BooleanVar(value=False)
        f_iva_check=ctk.CTkFrame(win,fg_color="transparent"); f_iva_check.pack(fill="x",padx=16,pady=4)
        ctk.CTkCheckBox(f_iva_check,text="Incluye IVA",variable=var_iva,font=("Arial",11),
                        command=lambda: _toggle_iva()).pack(side="left")
        ctk.CTkLabel(f_iva_check,text="(si está discriminado en el comprobante)",font=("Arial",9),text_color="#666").pack(side="left",padx=8)

        # Campos de monto
        f_montos=ctk.CTkFrame(win,fg_color="#111122",corner_radius=6); f_montos.pack(fill="x",padx=16,pady=4)

        # Sin IVA: solo monto total
        f_sin_iva=ctk.CTkFrame(f_montos,fg_color="transparent"); f_sin_iva.pack(fill="x",padx=8,pady=8)
        ctk.CTkLabel(f_sin_iva,text="Monto Total $: *",font=("Arial",11)).pack(side="left",padx=(0,8))
        ent_total=ctk.CTkEntry(f_sin_iva,width=160,placeholder_text="Ej: 16600"); ent_total.pack(side="left")

        # Con IVA: neto + tasa + resultado
        f_con_iva=ctk.CTkFrame(f_montos,fg_color="transparent")
        f_iva_fila1=ctk.CTkFrame(f_con_iva,fg_color="transparent"); f_iva_fila1.pack(fill="x",padx=8,pady=(8,4))
        ctk.CTkLabel(f_iva_fila1,text="Monto Neto $: *",font=("Arial",11)).pack(side="left",padx=(0,8))
        ent_neto=ctk.CTkEntry(f_iva_fila1,width=140,placeholder_text="Ej: 13719.01"); ent_neto.pack(side="left",padx=(0,12))
        ctk.CTkLabel(f_iva_fila1,text="IVA %:",font=("Arial",11)).pack(side="left",padx=(0,4))
        cmb_iva_pct=ctk.CTkComboBox(f_iva_fila1,values=["21","10.5","27"],width=70); cmb_iva_pct.set("21"); cmb_iva_pct.pack(side="left",padx=(0,8))
        btn_calc=ctk.CTkButton(f_iva_fila1,text="Calcular",width=80,height=28,fg_color="#2980b9",
                               command=lambda: _calcular_iva()); btn_calc.pack(side="left")

        f_iva_fila2=ctk.CTkFrame(f_con_iva,fg_color="transparent"); f_iva_fila2.pack(fill="x",padx=8,pady=(0,8))
        ctk.CTkLabel(f_iva_fila2,text="IVA $:",font=("Arial",10),text_color="#888").pack(side="left",padx=(0,8))
        lbl_iva_calc=ctk.CTkLabel(f_iva_fila2,text="$0,00",font=("Arial",11,"bold"),text_color="#e67e22",width=120,anchor="w"); lbl_iva_calc.pack(side="left",padx=(0,16))
        ctk.CTkLabel(f_iva_fila2,text="Total $:",font=("Arial",10),text_color="#888").pack(side="left",padx=(0,4))
        lbl_total_calc=ctk.CTkLabel(f_iva_fila2,text="$0,00",font=("Arial",11,"bold"),text_color="#27ae60",width=120,anchor="w"); lbl_total_calc.pack(side="left")

        def _calcular_iva():
            try:
                neto=float(ent_neto.get().strip().replace(".","").replace(",","."))
                pct=float(cmb_iva_pct.get())/100
                iva_monto=round(neto*pct,2)
                total=round(neto+iva_monto,2)
                lbl_iva_calc.configure(text=self._fmt_pesos(iva_monto))
                lbl_total_calc.configure(text=self._fmt_pesos(total))
            except: pass
        ent_neto.bind("<FocusOut>",lambda e: _calcular_iva())
        cmb_iva_pct.configure(command=lambda v: _calcular_iva())

        def _toggle_iva():
            if var_iva.get():
                f_sin_iva.pack_forget()
                f_con_iva.pack(fill="x")
            else:
                f_con_iva.pack_forget()
                f_sin_iva.pack(fill="x",padx=8,pady=8)

        # Adjunto
        ctk.CTkFrame(win,height=1,fg_color="#333").pack(fill="x",padx=16,pady=(8,4))
        f_arch=ctk.CTkFrame(win,fg_color="transparent"); f_arch.pack(fill="x",padx=16)
        lbl_arch=ctk.CTkLabel(f_arch,text="Sin adjunto",font=("Arial",10),text_color="#666"); lbl_arch.pack(side="left")
        _ap=[None]
        def _adj():
            path=filedialog.askopenfilename(title="Seleccionar ticket",
                filetypes=[("Archivos","*.pdf *.jpg *.jpeg *.png *.xlsx *.docx"),("Todos","*.*")])
            if path: _ap[0]=path; lbl_arch.configure(text=os.path.basename(path),text_color="#27ae60")
        ctk.CTkButton(f_arch,text="📎 Adjuntar",width=100,height=28,fg_color="#555",command=_adj).pack(side="left",padx=8)

        def _guardar():
            desc=ent_desc.get().strip()
            if not desc: messagebox.showwarning("!","Ingresa una descripcion."); return
            try:
                if var_iva.get():
                    neto=float(ent_neto.get().strip().replace(".","").replace(",","."))
                    pct=float(cmb_iva_pct.get())/100
                    iva_monto=round(neto*pct,2)
                    monto_total=round(neto+iva_monto,2)
                else:
                    monto_total=float(ent_total.get().strip().replace(".","").replace(",","."))
                    neto=monto_total; iva_monto=0.0
                assert monto_total>0
            except: messagebox.showwarning("!","Ingresa un monto valido."); return
            fecha_str=ent_fecha.get().strip()
            try: dt=datetime.strptime(fecha_str,"%d/%m/%Y"); fecha_iso=dt.strftime("%Y-%m-%d")
            except: messagebox.showwarning("!","Fecha invalida. Formato: dd/mm/yyyy"); return

            conn2=get_db_connection(); c2=conn2.cursor()
            c2.execute("""INSERT INTO caja_chica_movimientos
                (config_id,fecha,fecha_iso,descripcion,categoria,monto,tipo,usuario,archivo_path,proveedor,cuit,comprobante,iva)
                VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?)""",
                (conf_id,fecha_str,fecha_iso,desc,cmb_cat.get(),monto_total,cmb_tipo.get(),
                 self.usuario_actual,_ap[0] or "",
                 ent_prov.get().strip(),ent_cuit.get().strip(),ent_comp.get().strip(),iva_monto))
            conn2.commit(); conn2.close()
            registrar_auditoria(self.usuario_actual,self.rol_actual,"Caja Chica","Movimiento",
                                f"{cmb_tipo.get()} {self._fmt_pesos(monto_total)} - {desc}")
            backup_automatico()
            win.destroy(); self._caja_recargar()

        ctk.CTkButton(win,text="GUARDAR",fg_color="#27ae60",height=46,font=("Arial",13,"bold"),command=_guardar).pack(pady=12,padx=16,fill="x")

    def _caja_eliminar(self, mov_id):
        if not messagebox.askyesno("Confirmar","Eliminar este movimiento?"): return
        conn=get_db_connection(); c=conn.cursor()
        c.execute("DELETE FROM caja_chica_movimientos WHERE id=?",(mov_id,))
        conn.commit(); conn.close(); self._caja_recargar()

    def _caja_rendir(self):
        conn=get_db_connection(); c=conn.cursor()
        c.execute("SELECT id,monto_inicial,mes_anio,rendida FROM caja_chica_config WHERE activa=1 ORDER BY id DESC LIMIT 1")
        conf=c.fetchone(); conn.close()
        if not conf: messagebox.showwarning("!","No hay caja activa."); return
        conf_id,monto_ini,mes_anio,ya_rendida=conf
        # Calcular saldo actual
        conn2=get_db_connection(); c2=conn2.cursor()
        c2.execute("SELECT COALESCE(SUM(CASE WHEN tipo='EGRESO' THEN monto ELSE 0 END),0), COALESCE(SUM(CASE WHEN tipo='RECARGA' THEN monto ELSE 0 END),0) FROM caja_chica_movimientos WHERE config_id=?",(conf_id,))
        tot_eg,tot_rec = c2.fetchone(); conn2.close()
        saldo_actual = monto_ini + tot_rec - tot_eg
        
        win=ctk.CTkToplevel(self); win.title("Rendir Caja")
        win.geometry("520x500"); win.grab_set(); win.bind('<Escape>',lambda e: win.destroy())
        x=(win.winfo_screenwidth()-520)//2; y=(win.winfo_screenheight()-500)//2; win.geometry(f"520x500+{x}+{y}")
        
        ctk.CTkLabel(win,text="Rendir Caja Chica",font=("Arial",14,"bold"),text_color="#c9a84c").pack(pady=(16,4))
        ctk.CTkLabel(win,text=f"Mes: {mes_anio or '--'}",font=("Arial",11),text_color="#888").pack(pady=(0,8))
        
        # Stats
        f_stats = ctk.CTkFrame(win, fg_color="#1e1e1e", border_width=1, border_color="#333", corner_radius=6)
        f_stats.pack(padx=16, pady=(0,12), fill="x")
        
        ctk.CTkLabel(f_stats, text="RESUMEN", font=("Arial",11,"bold"), text_color="#c9a84c").pack(anchor="w", padx=12, pady=(8,2))
        f_stats_content = ctk.CTkFrame(f_stats, fg_color="transparent")
        f_stats_content.pack(padx=12, pady=(4,8), fill="x")
        
        ctk.CTkLabel(f_stats_content, text=f"Fondo Inicial:", font=("Arial",10), text_color="#aaa", anchor="e", width=140).pack(side="left", padx=(0,8))
        ctk.CTkLabel(f_stats_content, text=self._fmt_pesos(monto_ini), font=("Arial",11,"bold"), text_color="#27ae60").pack(side="left", fill="x")
        
        f_stats_content2 = ctk.CTkFrame(f_stats, fg_color="transparent")
        f_stats_content2.pack(padx=12, pady=4, fill="x")
        ctk.CTkLabel(f_stats_content2, text=f"Total Gastado:", font=("Arial",10), text_color="#aaa", anchor="e", width=140).pack(side="left", padx=(0,8))
        ctk.CTkLabel(f_stats_content2, text=self._fmt_pesos(tot_eg), font=("Arial",11,"bold"), text_color="#e74c3c").pack(side="left", fill="x")
        
        f_stats_content3 = ctk.CTkFrame(f_stats, fg_color="transparent")
        f_stats_content3.pack(padx=12, pady=(4,8), fill="x")
        ctk.CTkLabel(f_stats_content3, text=f"Saldo Actual:", font=("Arial",10,"bold"), text_color="#c9a84c", anchor="e", width=140).pack(side="left", padx=(0,8))
        ctk.CTkLabel(f_stats_content3, text=self._fmt_pesos(saldo_actual), font=("Arial",12,"bold"), text_color="#3498db").pack(side="left", fill="x")
        
        # Tipo de rendición
        ctk.CTkLabel(win,text="¿Qué vas a rendir?",font=("Arial",11,"bold"),text_color="#c9a84c",anchor="w").pack(anchor="w",padx=16,pady=(8,6))
        
        var_tipo = ctk.StringVar(value="total")
        f_tipo = ctk.CTkFrame(win, fg_color="transparent")
        f_tipo.pack(fill="x", padx=16, pady=(0,8))
        ctk.CTkRadioButton(f_tipo, text="✅ TOTAL", variable=var_tipo, value="total", font=("Arial",11,"bold"), text_color="#27ae60").pack(side="left", padx=(0,24))
        ctk.CTkRadioButton(f_tipo, text="⚠️  PARCIAL", variable=var_tipo, value="parcial", font=("Arial",11), text_color="#f39c12").pack(side="left")
        
        # Label dinámico para indicar qué monto poner
        lbl_monto_hint = ctk.CTkLabel(win, text="Monto a rendir (total):", font=("Arial",10,"bold"), anchor="w")
        lbl_monto_hint.pack(anchor="w", padx=16, pady=(4,2))
        
        f_monto_row = ctk.CTkFrame(win, fg_color="transparent"); f_monto_row.pack(fill="x", padx=16)
        ent_monto_total = ctk.CTkEntry(f_monto_row, width=360, placeholder_text="Ingresa el monto...")
        ent_monto_total.pack(side="left", padx=(0,8))
        ctk.CTkButton(f_monto_row, text="📋 Usar saldo", width=110, height=32, fg_color="#27ae60", font=("Arial",9),
                      command=lambda: [ent_monto_total.delete(0,"end"), ent_monto_total.insert(0, str(int(saldo_actual)))]).pack(side="left")
        
        def _on_tipo_change(*_):
            t = var_tipo.get()
            if t == "total":
                lbl_monto_hint.configure(text="Monto a rendir (total):")
            else:
                lbl_monto_hint.configure(text="Monto parcial que rendís:")
        var_tipo.trace_add("write", _on_tipo_change)
        
        # Observación
        ctk.CTkLabel(win,text="Observacion (opcional):",font=("Arial",10,"bold"),anchor="w").pack(anchor="w",padx=16,pady=(12,2))
        ent_obs=ctk.CTkEntry(win,width=480,placeholder_text="Ej: Rendicion mensual mayo 2026"); ent_obs.pack(padx=16,pady=(0,8))
        
        def _confirmar():
            monto_rend_str = ent_monto_total.get().strip()
            if not monto_rend_str: messagebox.showwarning("!","Ingresa el monto a rendir."); return
            try: monto_rendido = float(monto_rend_str.replace(".","").replace(",","."))
            except: messagebox.showwarning("!","Monto invalido."); return
            tipo_rend = var_tipo.get()
            obs = ent_obs.get().strip()
            diferencia = saldo_actual - monto_rendido
            conn3=get_db_connection(); c3=conn3.cursor()
            c3.execute("UPDATE caja_chica_config SET rendida=1, activa=0, monto_rendido=?, obs_rendicion=?, tipo_rendicion=? WHERE id=?",(monto_rendido,obs,"Total" if tipo_rend=="total" else "Parcial",conf_id))
            conn3.commit(); conn3.close()
            excel_path = self._generar_excel_caja_chica(conf_id,mes_anio,monto_ini,tot_eg,monto_rendido,diferencia,obs)
            excel_path_str = str(excel_path) if excel_path else ""
            if excel_path_str:
                conn4=get_db_connection(); c4=conn4.cursor()
                c4.execute("UPDATE caja_chica_config SET excel_path=? WHERE id=?",(excel_path_str,conf_id))
                conn4.commit(); conn4.close()
            registrar_auditoria(self.usuario_actual,self.rol_actual,"Caja Chica","Rendir",
                                f"Mes: {mes_anio} | {tipo_rend.upper()} | Rendido: {self._fmt_pesos(monto_rendido)} | Dif: {self._fmt_pesos(diferencia)}")
            backup_automatico()
            win.destroy()
            self._caja_recargar()
            messagebox.showinfo("✅ Caja Rendida",
                f"Caja de {mes_anio} rendida correctamente.\n\n"
                f"Tipo: {tipo_rend.upper()}\n"
                f"Rendido: {self._fmt_pesos(monto_rendido)}\n"
                f"Diferencia: {self._fmt_pesos(diferencia)}\n\n"
                f"{'Excel guardado en Documents/Caja_Chica/' if excel_path_str else 'No se pudo generar el Excel.'}")
        
        ctk.CTkButton(win,text="CONFIRMAR RENDICION",fg_color="#8e44ad",height=46,font=("Arial",13,"bold"),command=_confirmar).pack(pady=8,padx=16,fill="x")
        ctk.CTkButton(win,text="Cancelar",height=38,fg_color="#555",font=("Arial",11),command=win.destroy).pack(pady=(0,16),padx=16,fill="x")


    def _caja_configurar(self):
        win=ctk.CTkToplevel(self); win.title("Configurar Caja Chica")
        win.geometry("460x380"); win.grab_set(); win.bind('<Escape>',lambda e: win.destroy())
        x=(win.winfo_screenwidth()-460)//2; y=(win.winfo_screenheight()-380)//2; win.geometry(f"460x380+{x}+{y}")
        ctk.CTkLabel(win,text="Configurar Caja Chica",font=("Arial",14,"bold"),text_color="#c9a84c").pack(pady=(16,4))
        conn=get_db_connection(); c=conn.cursor()
        c.execute("SELECT id,monto_inicial,fecha_apertura,mes_anio FROM caja_chica_config WHERE activa=1 ORDER BY id DESC LIMIT 1")
        conf=c.fetchone(); conn.close()
        if conf:
            conf_id=conf[0]
            ctk.CTkLabel(win,text="CAJA ACTIVA",font=("Arial",12,"bold"),text_color="#27ae60").pack(pady=8)
            ctk.CTkLabel(win,text=f"Monto actual: {self._fmt_pesos(conf[1])}",font=("Arial",11),text_color="#aaaaaa").pack()
            ctk.CTkLabel(win,text=f"Mes: {conf[3] or conf[2]}",font=("Arial",11),text_color="#aaaaaa").pack()
            ctk.CTkLabel(win,text="Modificar monto inicial (si el jefe lo autoriza):",font=("Arial",10,"bold"),text_color="#c9a84c",anchor="w").pack(anchor="w",padx=16,pady=(12,2))
            f_mod = ctk.CTkFrame(win,fg_color="transparent"); f_mod.pack(fill="x",padx=16,pady=4)
            ent_nuevo_monto=ctk.CTkEntry(f_mod,width=200,placeholder_text="Nuevo monto..."); ent_nuevo_monto.pack(side="left",padx=(0,8))
            def _modificar_monto():
                try: nuevo_m=float(ent_nuevo_monto.get().strip().replace(".","").replace(",",".")); assert nuevo_m>0
                except: messagebox.showwarning("!","Monto invalido."); return
                conn2=get_db_connection(); c2=conn2.cursor()
                c2.execute("UPDATE caja_chica_config SET monto_inicial=? WHERE id=?",(nuevo_m,conf_id))
                conn2.commit(); conn2.close()
                registrar_auditoria(self.usuario_actual,self.rol_actual,"Caja Chica","Modificar",f"Nuevo monto: {self._fmt_pesos(nuevo_m)}")
                win.destroy(); self._caja_recargar()
                messagebox.showinfo("OK",f"Monto actualizado a {self._fmt_pesos(nuevo_m)}")
            ctk.CTkButton(f_mod,text="Actualizar",width=130,height=28,fg_color="#27ae60",command=_modificar_monto).pack(side="left")
            ctk.CTkFrame(win,height=1,fg_color="#333").pack(fill="x",padx=16,pady=12)
        ctk.CTkLabel(win,text="NUEVA CAJA",font=("Arial",12,"bold"),text_color="#c9a84c").pack(pady=8)
        ctk.CTkLabel(win,text="(Cierra la caja actual e inicia un nuevo mes)",font=("Arial",9),text_color="#666").pack()
        ctk.CTkLabel(win,text="Seleccionar mes/año:",font=("Arial",11,"bold"),anchor="w").pack(anchor="w",padx=16,pady=(12,2))
        
        f_cal = ctk.CTkFrame(win, fg_color="#1e1e1e", border_width=1, border_color="#333")
        f_cal.pack(padx=16, pady=(0,8), fill="x")
        f_cal_inner = ctk.CTkFrame(f_cal, fg_color="transparent"); f_cal_inner.pack(padx=8, pady=10, anchor="w")
        
        MESES = ["Enero","Febrero","Marzo","Abril","Mayo","Junio","Julio","Agosto","Septiembre","Octubre","Noviembre","Diciembre"]
        mes_actual = datetime.now().month
        anio_actual = datetime.now().year
        ANIOS = [str(a) for a in range(anio_actual, anio_actual+3)]
        
        cmb_mes = ctk.CTkComboBox(f_cal_inner, values=MESES, width=140, height=34, font=("Arial",12))
        cmb_mes.set(MESES[mes_actual-1]); cmb_mes.pack(side="left", padx=(0,8))
        cmb_anio = ctk.CTkComboBox(f_cal_inner, values=ANIOS, width=90, height=34, font=("Arial",12))
        cmb_anio.set(str(anio_actual)); cmb_anio.pack(side="left")
        
        def _get_mes_anio(): return f"{cmb_mes.get()} {cmb_anio.get()}"
        ctk.CTkLabel(win,text="Monto inicial (pesos) *",font=("Arial",11),anchor="w").pack(anchor="w",padx=16,pady=(8,2))
        ent_monto=ctk.CTkEntry(win,width=420,placeholder_text="Ej: 50000"); ent_monto.pack(padx=16)
        def _crear():
            try: monto=float(ent_monto.get().strip().replace(".","").replace(",",".")); assert monto>0
            except: messagebox.showwarning("!","Monto invalido. Ej: 50000"); return
            mes_str=_get_mes_anio(); ahora=datetime.now().strftime("%d/%m/%Y %H:%M")
            conn2=get_db_connection(); c2=conn2.cursor()
            c2.execute("UPDATE caja_chica_config SET activa=0")
            c2.execute("""INSERT INTO caja_chica_config (monto_inicial,fecha_apertura,mes_anio,descripcion,activa,rendida)
                          VALUES (?,?,?,?,1,0)""",(monto,ahora,mes_str,""))
            conn2.commit(); conn2.close()
            registrar_auditoria(self.usuario_actual,self.rol_actual,"Caja Chica","Crear nueva",f"Mes: {mes_str} | {self._fmt_pesos(monto)}")
            win.destroy(); self._caja_recargar()
            messagebox.showinfo("OK",f"Nueva caja creada para {mes_str}\nMonto: {self._fmt_pesos(monto)}")
        ctk.CTkButton(win,text="CREAR NUEVA CAJA",fg_color="#27ae60",height=46,font=("Arial",13,"bold"),command=_crear).pack(pady=16,padx=16,fill="x")





    def _generar_excel_caja_chica(self, conf_id, mes_anio, monto_ini, tot_gastado, monto_rendido, diferencia, obs):
        """Genera Excel usando la plantilla real del casino."""
        try:
            import base64, io
            from openpyxl import load_workbook
            from openpyxl.styles import Font
        except ImportError:
            messagebox.showwarning("Error","Necesita openpyxl. pip install openpyxl"); return None

        # Cargar plantilla desde base64 embebida
        wb = load_workbook(io.BytesIO(base64.b64decode(self._PLANTILLA_CAJA_B64)))
        ws = wb.active

        # Obtener movimientos EGRESO de esta caja (con nuevas columnas)
        conn = get_db_connection(); c = conn.cursor()
        c.execute("""SELECT descripcion,fecha,categoria,monto,proveedor,cuit,comprobante,iva 
                     FROM caja_chica_movimientos WHERE config_id=? AND tipo='EGRESO' ORDER BY fecha_iso""", (conf_id,))
        movs = c.fetchall(); conn.close()

        # ── COMPLETAR ENCABEZADO ──
        ws["B3"] = monto_ini          # Monto del Fondo Fijo
        ws["D6"] = datetime.now().strftime("%d/%m/%Y")  # Fecha → D6 (debajo de "Fecha" en D5)

        # ── COMPLETAR GASTOS (filas 9 a 18, máx 10) ──
        for i, (desc, fecha, cat, monto, prov, cuit, comp, iva) in enumerate(movs[:10]):
            r = 9 + i
            neto = round(monto - (iva or 0), 2)
            ws.cell(row=r, column=1, value=desc)          # A: Descripcion
            ws.cell(row=r, column=2, value=fecha)         # B: Fecha
            ws.cell(row=r, column=3, value=comp or "")    # C: Comprobante Nº
            ws.cell(row=r, column=4, value=prov or cat)   # D: Proveedor (o categoría)
            ws.cell(row=r, column=5, value=cuit or "")    # E: CUIT
            ws.cell(row=r, column=6, value=neto)          # F: Monto neto
            ws.cell(row=r, column=7, value=iva or 0)      # G: IVA
            ws.cell(row=r, column=8, value=monto)         # H: Total

        # Si hay más de 10 gastos, insertar filas extra antes de fila 19
        if len(movs) > 10:
            for idx, (desc, fecha, cat, monto, prov, cuit, comp, iva) in enumerate(movs[10:]):
                r = 19 + idx
                ws.insert_rows(r)
                neto = round(monto - (iva or 0), 2)
                ws.cell(row=r, column=1, value=desc)
                ws.cell(row=r, column=2, value=fecha)
                ws.cell(row=r, column=3, value=comp or "")
                ws.cell(row=r, column=4, value=prov or cat)
                ws.cell(row=r, column=5, value=cuit or "")
                ws.cell(row=r, column=6, value=neto)
                ws.cell(row=r, column=7, value=iva or 0)
                ws.cell(row=r, column=8, value=monto)

        # ── GUARDAR ──
        from pathlib import Path
        import platform, subprocess, os as _os
        docs_path = Path.home() / "Documents" / "Caja_Chica"
        docs_path.mkdir(exist_ok=True)
        fecha_file = datetime.now().strftime("%Y%m%d_%H%M%S")
        mes_clean = (mes_anio or "SinMes").replace(" ","_").replace("/","_")
        archivo = docs_path / f"Caja_Chica_{mes_clean}_Rendicion_{fecha_file}.xlsx"
        wb.save(str(archivo))
        registrar_auditoria(self.usuario_actual, self.rol_actual, "Caja Chica", "Generar Excel", f"Archivo: {archivo.name}")

        # Preguntar si abrir el archivo
        msg = f"Excel generado:\n{archivo.name}\n\n¿Abrir el archivo ahora?"
        if messagebox.askyesno("✅ Excel Creado", msg):
            try:
                if platform.system() == 'Windows': _os.startfile(str(archivo))
                elif platform.system() == 'Darwin': subprocess.Popen(['open', str(archivo)])
                else: subprocess.Popen(['xdg-open', str(archivo)])
            except Exception as e:
                messagebox.showerror("Error", f"No se pudo abrir:\n{str(e)}")

        return archivo


if __name__ == "__main__":

    # ── Verificar integridad de la DB antes de arrancar ──────────────────────
    def _verificar_db_al_arrancar():
        """
        Verifica la integridad de la DB solo si ya existe.
        Si no existe → dejar pasar (inicializar_db la crea).
        Si existe pero está corrupta → ofrecer restaurar backup.
        """
        # DB nueva: no existe todavía, dejar que inicializar_db() la cree
        if not os.path.exists(DB_PATH):
            return True

        try:
            conn = sqlite3.connect(DB_PATH, timeout=10)
            conn.execute("PRAGMA integrity_check")
            conn.execute("SELECT COUNT(*) FROM informes")
            conn.close()
            return True  # DB ok
        except Exception as e_db:
            # DB corrupta o inexistente — buscar backups disponibles
            try:
                os.makedirs(BACKUP_DIR, exist_ok=True)
                backups = sorted(
                    [f for f in os.listdir(BACKUP_DIR)
                     if f.startswith("control_slots_") and f.endswith(".db")],
                    reverse=True  # más reciente primero
                )
            except Exception:
                backups = []

            if not backups:
                messagebox.showerror(
                    "Error de base de datos",
                    f"La base de datos tiene un problema y no hay backups disponibles.\n\n"
                    f"Error: {e_db}\n\n"
                    f"Contactá al soporte técnico.")
                return False

            # Mostrar ventana de selección de backup
            import tkinter as tk
            root_rec = tk.Tk()
            root_rec.withdraw()

            from tkinter import simpledialog
            opciones = "\n".join(
                f"{i+1}) {b.replace('control_slots_','').replace('.db','')}"
                for i, b in enumerate(backups)
            )
            respuesta = messagebox.askyesno(
                "⚠️ Problema con la base de datos",
                f"La base de datos tiene un problema.\n\n"
                f"Error: {e_db}\n\n"
                f"Backups disponibles:\n{opciones}\n\n"
                f"¿Querés restaurar el backup más reciente?\n"
                f"({backups[0].replace('control_slots_','').replace('.db','')})"
            )
            root_rec.destroy()

            if not respuesta:
                return False

            # Restaurar el más reciente (el usuario puede elegir otro después)
            backup_elegido = os.path.join(BACKUP_DIR, backups[0])
            try:
                # Renombrar DB corrupta como .corrupta por si acaso
                if os.path.exists(DB_PATH):
                    corrupta = DB_PATH + f".corrupta_{datetime.now().strftime('%Y%m%d_%H%M%S')}"
                    os.rename(DB_PATH, corrupta)

                # Copiar backup como DB principal
                import shutil
                shutil.copy2(backup_elegido, DB_PATH)

                messagebox.showinfo(
                    "✅ Restauración exitosa",
                    f"Se restauró el backup:\n{backups[0]}\n\n"
                    f"La DB corrupta fue renombrada como:\n{os.path.basename(corrupta)}\n\n"
                    f"El programa va a arrancar ahora.")
                return True
            except Exception as e_rest:
                messagebox.showerror(
                    "Error en la restauración",
                    f"No se pudo restaurar el backup.\n\n"
                    f"Error: {e_rest}\n\n"
                    f"Contactá al soporte técnico.")
                return False

    if not _verificar_db_al_arrancar():
        sys.exit(0)

    # ── SPLASH DE CARGA ──────────────────────────────────────────────────
    def _mostrar_splash():
        """
        Muestra una ventana de carga mientras inicializa la DB y el maestro.
        Usa CTk para centrado correcto con multi-monitor y DPI scaling.
        """
        splash = ctk.CTk()
        splash.title("")
        splash.overrideredirect(True)
        splash.configure(fg_color="#0d0d0d")
        splash.attributes("-topmost", True)

        ancho, alto = 680, 400

        # Coordenadas hardcodeadas del monitor principal
        # basadas en EnumDisplayMonitors: left=0 top=0 work_h=728
        try:
            import ctypes, ctypes.wintypes
            monitors = []
            def _cb(hmon, hdc, lprect, lparam):
                class MI(ctypes.Structure):
                    _fields_ = [("cbSize",ctypes.c_ulong),("rcMonitor",ctypes.wintypes.RECT),("rcWork",ctypes.wintypes.RECT),("dwFlags",ctypes.c_ulong)]
                mi = MI()
                mi.cbSize = ctypes.sizeof(MI)
                ctypes.windll.user32.GetMonitorInfoW(hmon, ctypes.byref(mi))
                monitors.append(mi)
                return True
            MonitorEnumProc = ctypes.WINFUNCTYPE(ctypes.c_bool, ctypes.c_ulong, ctypes.c_ulong, ctypes.POINTER(ctypes.wintypes.RECT), ctypes.c_double)
            ctypes.windll.user32.EnumDisplayMonitors(None, None, MonitorEnumProc(_cb), 0)
            primary = next((m for m in monitors if m.dwFlags == 1), monitors[0])
            sw = primary.rcWork.right  - primary.rcWork.left
            sh = primary.rcWork.bottom - primary.rcWork.top
            ox = primary.rcWork.left
            oy = primary.rcWork.top
        except Exception:
            sw, sh, ox, oy = 1366, 728, 0, 0

        x = ox + (sw - ancho) // 2
        y = oy + (sh - alto) // 2

        # Usar tk.call para forzar geometría sin que CTk la escale
        splash.withdraw()
        splash.tk.call("wm", "geometry", splash._w, f"{ancho}x{alto}+{x}+{y}")
        splash.deiconify()
        splash.lift()
        splash.update()
        # Banner
        banner_path = os.path.join(ruta_app(), "banner_inicio.png")
        try:
            from PIL import Image
            img = Image.open(banner_path).resize((660, 280), Image.LANCZOS)
            banner_ctk = ctk.CTkImage(light_image=img, dark_image=img, size=(660, 280))
            ctk.CTkLabel(splash, image=banner_ctk, text="",
                         fg_color="#0d0d0d").pack(pady=(10, 8))
        except Exception:
            ctk.CTkLabel(splash, text="CASINO VICTORIA MDQ",
                         font=("Georgia", 22, "bold"),
                         text_color="#c9a84c",
                         fg_color="#0d0d0d").pack(pady=(50, 12))

        # Barra de progreso
        barra = ctk.CTkProgressBar(splash, width=400, height=12,
                                   progress_color="#c9a84c",
                                   fg_color="#1a1a1a")
        barra.set(0)
        barra.pack(pady=(0, 8))

        lbl_estado = ctk.CTkLabel(splash, text="Iniciando...",
                                  font=("Arial", 10),
                                  text_color="#888888",
                                  fg_color="#0d0d0d")
        lbl_estado.pack()

        ctk.CTkLabel(splash, text="v2.0  |  Servicio Técnico MDQ",
                     font=("Arial", 10),
                     text_color="#333333",
                     fg_color="#0d0d0d").pack(side="bottom", pady=12)

        splash.update()

        def _paso(pct, msg):
            barra.set(pct / 100)
            lbl_estado.configure(text=msg)
            splash.update()

        _paso(10, "Verificando base de datos...")
        inicializar_db()

        _paso(40, "Cargando configuración...")
        cargar_subtipos_desde_db()

        _paso(90, "Preparando interfaz...")

        _paso(100, "¡Listo!")
        splash.after(300, splash.destroy)
        splash.mainloop()

    _mostrar_splash()
    # inicializar_db() ya se llamó dentro del splash

    usuario, rol, ver_est, ver_hist_uid, timeout_min, casino_codigo = mostrar_login()

    if usuario:
        # La BD ya fue cambiada por set_casino_activo() dentro del login
        app = AppControl(usuario, rol, ver_est, ver_hist_uid)
        app._timeout_minutos = timeout_min
        app._ultimo_actividad = datetime.now()
        app._casino_codigo_actual = casino_codigo

        # Ping y control de timeout cada 60 segundos
        def _check_sesion():
            def _ping_en_hilo():
                try:
                    ping_sesion(usuario)
                    if app._timeout_minutos > 0:
                        diff = (datetime.now() - app._ultimo_actividad).total_seconds() / 60
                        if diff >= app._timeout_minutos:
                            cerrar_sesion_db(usuario)
                            def _expirar():
                                try:
                                    messagebox.showwarning("Sesión expirada", f"La sesión cerró por {app._timeout_minutos} minutos de inactividad.")
                                    app.destroy()
                                except Exception:
                                    pass
                            try:
                                app.after(0, _expirar)
                            except Exception:
                                pass
                            return
                except Exception:
                    pass
                try:
                    app.after(60000, _check_sesion)
                except Exception:
                    pass

            threading.Thread(target=_ping_en_hilo, daemon=True).start()

        # Resetear timer de inactividad en cualquier click o tecla
        def _reset_actividad(event=None):
            app._ultimo_actividad = datetime.now()

        app.bind_all("<Motion>", _reset_actividad)
        app.bind_all("<KeyPress>", _reset_actividad)
        app.bind_all("<Button>", _reset_actividad)

        # Al cerrar la app, limpiar sesión
        def _on_close():
            cerrar_sesion_db(usuario)
            app.destroy()
        app.protocol("WM_DELETE_WINDOW", _on_close)

        app.after(60000, _check_sesion)
        app.after(100, lambda: app.state('zoomed'))
        app.mainloop()