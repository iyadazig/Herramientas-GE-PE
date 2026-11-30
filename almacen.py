# -*- coding: utf-8 -*-
"""
ALMACEN COMPARTIDO (SQLite)
===========================
Un unico fichero `revisor_ssaa.db` en la carpeta de datos (config.CARPETA_DATOS) con:

  usuarios              usuario, nombre, contrasena (PBKDF2-SHA256 con sal), admin, supervisor
                        (ve el panel del equipo), activo
  contratos             ficha vigente de cada CUPS y quien/cuando la guardo
  contratos_historial   todas las versiones de cada ficha (quien, cuando, que)
  revisiones            cada revision: usuario, fecha, factura, importes, veredicto e informe
  solicitudes_ofertas   cada solicitud de ofertas guardada: quien, cuando, cliente, CUPS,
                        periodo de recepcion, seguimiento (estado, comercializadoras), Excel,
                        texto del correo y los datos del formulario para volver a cargarla
  estudios_potencia     cada estudio de potencia guardado: quien, cuando, titular, CUPS,
                        ahorro e inversion de la propuesta optima, datos del formulario, los
                        suministros con sus curvas ya leidas (comprimidos) y el PDF
  analisis_ofertas      cada analisis de ofertas guardado: quien, cuando, solicitud de la que
                        parte, cliente, CUPS, ofertas y rondas, mejor oferta, estado, el estudio
                        completo con lo congelado (JSON), las curvas (comprimidas) y los informes
  datos_regulados       peajes, cargos, impuestos y parametros de mercado de cada año guardados
                        desde Administracion (prevalecen sobre regulados/regulados.json), con
                        su historial de cambios
  datos_regulados_gas   lo mismo del gas natural por año de gas (clave «2027»…) y la fila
                        «generales» (IEH, IVA y fuentes); prevalece sobre
                        regulados/regulados_gas.json, con su historial
  apuntamientos_calculados  apuntamientos («Profile») del mercado diario de cada mes por
                        sistema y calendario, calculados por la app con ESIOS u OMIE
  actividad             lo que no se guarda en otra tabla: accesos, paginas abiertas, consultas
                        a Gemweb y descargas (quien, cuando, modulo, accion, detalle breve)
  sgc_*                 Seguimiento y Control: suministros del cuadro (datos en JSON), estados
                        de cada mes, tablas auxiliares (contactos, claves, SMAC, telemedida,
                        contactos de envio), listas de valores, equipo, ajustes, envios,
                        cuentas de Outlook conectadas y cambios automaticos de Gemweb

SQLite en modo WAL admite varios compañeros a la vez desde la misma app (servidor).
La primera vez se importan las fichas de contratos_ssaa.json si existe.
"""

import datetime as dt
import hashlib
import hmac
import json
import os
import re
import secrets
import sqlite3
import threading

from contextlib import contextmanager

import config

ITERACIONES = 240_000
_bloqueo = threading.Lock()
_iniciado = set()

ESQUEMA = """
CREATE TABLE IF NOT EXISTS usuarios (
    usuario TEXT PRIMARY KEY, nombre TEXT NOT NULL, sal TEXT NOT NULL, clave TEXT NOT NULL,
    admin INTEGER NOT NULL DEFAULT 0, activo INTEGER NOT NULL DEFAULT 1,
    cambiar_clave INTEGER NOT NULL DEFAULT 0, creado TEXT NOT NULL, ultimo_acceso TEXT,
    intentos_fallidos INTEGER NOT NULL DEFAULT 0, bloqueado_hasta TEXT);
CREATE TABLE IF NOT EXISTS contratos (
    cups TEXT PRIMARY KEY, datos TEXT NOT NULL, actualizado TEXT NOT NULL, usuario TEXT);
CREATE TABLE IF NOT EXISTS contratos_historial (
    id INTEGER PRIMARY KEY AUTOINCREMENT, cups TEXT NOT NULL, datos TEXT NOT NULL,
    fecha TEXT NOT NULL, usuario TEXT, accion TEXT NOT NULL);
CREATE TABLE IF NOT EXISTS revisiones (
    id INTEGER PRIMARY KEY AUTOINCREMENT, fecha TEXT NOT NULL, usuario TEXT,
    cups TEXT, comercializadora TEXT, factura TEXT, emision TEXT, periodo TEXT,
    clausula TEXT, lineas INTEGER, facturado REAL, recalculado REAL, diferencia REAL,
    veredicto TEXT, detalle TEXT, informe BLOB);
CREATE INDEX IF NOT EXISTS ix_rev_cups ON revisiones(cups);
CREATE TABLE IF NOT EXISTS solicitudes_ofertas (
    id INTEGER PRIMARY KEY AUTOINCREMENT, fecha TEXT NOT NULL, usuario TEXT,
    ref TEXT, cliente TEXT, cups TEXT, suministros INTEGER, consumo REAL,
    recepcion_desde TEXT, recepcion_hasta TEXT, estado TEXT NOT NULL,
    comercializadoras TEXT, actualizado TEXT, actualizado_por TEXT,
    datos TEXT NOT NULL, texto TEXT, excel BLOB);
CREATE TABLE IF NOT EXISTS estudios_potencia (
    id INTEGER PRIMARY KEY AUTOINCREMENT, fecha TEXT NOT NULL, usuario TEXT,
    tipo TEXT NOT NULL, titular TEXT, cups TEXT, suministros INTEGER, tarifa TEXT,
    ahorro REAL, inversion REAL, datos TEXT NOT NULL, curvas BLOB, pdf BLOB);
CREATE INDEX IF NOT EXISTS ix_hist_cups ON contratos_historial(cups);
CREATE TABLE IF NOT EXISTS datos_regulados (
    anio INTEGER PRIMARY KEY, datos TEXT NOT NULL, actualizado TEXT NOT NULL, usuario TEXT);
CREATE TABLE IF NOT EXISTS analisis_ofertas (
    id INTEGER PRIMARY KEY AUTOINCREMENT, fecha TEXT NOT NULL, usuario TEXT,
    id_solicitud INTEGER, ref TEXT, cliente TEXT, cups TEXT, suministros INTEGER,
    consumo REAL, inicio TEXT, ofertas INTEGER, ronda INTEGER, comercializadoras TEXT,
    mejor TEXT, ahorro REAL, estado TEXT NOT NULL, actualizado TEXT, actualizado_por TEXT,
    datos TEXT NOT NULL, curvas BLOB, excel BLOB, pdf BLOB);
CREATE INDEX IF NOT EXISTS ix_ao_solicitud ON analisis_ofertas(id_solicitud);
CREATE TABLE IF NOT EXISTS gestores (
    id INTEGER PRIMARY KEY AUTOINCREMENT, nombre TEXT NOT NULL, email TEXT,
    comercializadora TEXT, telefono TEXT, notas TEXT, actualizado TEXT, usuario TEXT);
CREATE TABLE IF NOT EXISTS preferencias (
    usuario TEXT NOT NULL, clave TEXT NOT NULL, valor TEXT, actualizado TEXT,
    PRIMARY KEY (usuario, clave));
CREATE TABLE IF NOT EXISTS catalogo_ofertas (
    id INTEGER PRIMARY KEY AUTOINCREMENT, fecha TEXT NOT NULL, usuario TEXT,
    comercializadora TEXT NOT NULL, nombre TEXT NOT NULL, modalidad TEXT, duracion INTEGER,
    vigencia_desde TEXT, vigencia_hasta TEXT, inicio_desde TEXT, inicio_hasta TEXT,
    tarifas TEXT, estado TEXT NOT NULL DEFAULT 'Activa', version INTEGER NOT NULL DEFAULT 1,
    actualizado TEXT, actualizado_por TEXT, id_analisis_origen INTEGER, datos TEXT NOT NULL);
CREATE INDEX IF NOT EXISTS ix_cat_com ON catalogo_ofertas(comercializadora);
CREATE INDEX IF NOT EXISTS ix_cat_vig ON catalogo_ofertas(vigencia_hasta);
CREATE TABLE IF NOT EXISTS apuntamientos_calculados (
    anio INTEGER NOT NULL, mes INTEGER NOT NULL, fuente TEXT NOT NULL, factores TEXT NOT NULL,
    calculado TEXT NOT NULL, PRIMARY KEY (anio, mes));
CREATE TABLE IF NOT EXISTS datos_regulados_historial (
    id INTEGER PRIMARY KEY AUTOINCREMENT, anio INTEGER NOT NULL, datos TEXT NOT NULL,
    fecha TEXT NOT NULL, usuario TEXT);
CREATE TABLE IF NOT EXISTS datos_regulados_gas (
    clave TEXT PRIMARY KEY, datos TEXT NOT NULL, actualizado TEXT NOT NULL, usuario TEXT);
CREATE TABLE IF NOT EXISTS datos_regulados_gas_historial (
    id INTEGER PRIMARY KEY AUTOINCREMENT, clave TEXT NOT NULL, datos TEXT NOT NULL,
    fecha TEXT NOT NULL, usuario TEXT);
CREATE TABLE IF NOT EXISTS actividad (
    id INTEGER PRIMARY KEY AUTOINCREMENT, fecha TEXT NOT NULL, usuario TEXT,
    modulo TEXT, accion TEXT NOT NULL, detalle TEXT);
CREATE INDEX IF NOT EXISTS ix_act_fecha ON actividad(fecha);
CREATE TABLE IF NOT EXISTS sgc_suministros (
    id INTEGER PRIMARY KEY AUTOINCREMENT, cups TEXT, baja INTEGER NOT NULL DEFAULT 0,
    datos TEXT NOT NULL, modificado TEXT NOT NULL, usuario TEXT);
CREATE INDEX IF NOT EXISTS ix_sgc_cups ON sgc_suministros(cups);
CREATE TABLE IF NOT EXISTS sgc_estados (
    id_suministro INTEGER NOT NULL, anio INTEGER NOT NULL, mes INTEGER NOT NULL,
    estado TEXT, obs TEXT, origen TEXT, modificado TEXT NOT NULL, usuario TEXT,
    PRIMARY KEY (id_suministro, anio, mes));
CREATE TABLE IF NOT EXISTS sgc_filas (
    id INTEGER PRIMARY KEY AUTOINCREMENT, tabla TEXT NOT NULL, datos TEXT NOT NULL,
    modificado TEXT NOT NULL, usuario TEXT);
CREATE INDEX IF NOT EXISTS ix_sgc_filas ON sgc_filas(tabla);
CREATE TABLE IF NOT EXISTS sgc_listas (
    lista TEXT NOT NULL, orden INTEGER NOT NULL, valor TEXT NOT NULL, descripcion TEXT,
    color TEXT, PRIMARY KEY (lista, valor));
CREATE TABLE IF NOT EXISTS sgc_equipo (
    nombre TEXT PRIMARY KEY, tecnico INTEGER NOT NULL DEFAULT 0,
    auxiliar INTEGER NOT NULL DEFAULT 0, email TEXT, usuario TEXT);
CREATE TABLE IF NOT EXISTS sgc_ajustes (clave TEXT PRIMARY KEY, valor TEXT);
CREATE TABLE IF NOT EXISTS sgc_envios (
    id INTEGER PRIMARY KEY AUTOINCREMENT, fecha TEXT NOT NULL, usuario TEXT,
    cuenta TEXT, tipo TEXT NOT NULL, auxiliar TEXT, cliente TEXT, para TEXT, cc TEXT,
    asunto TEXT, detalle TEXT, prueba INTEGER NOT NULL DEFAULT 0, resultado TEXT);
CREATE TABLE IF NOT EXISTS sgc_outlook (
    usuario TEXT PRIMARY KEY, cuenta TEXT, token TEXT NOT NULL, conectado TEXT NOT NULL);
CREATE TABLE IF NOT EXISTS sgc_cambios_gemweb (
    id INTEGER PRIMARY KEY AUTOINCREMENT, fecha TEXT NOT NULL, id_suministro INTEGER,
    cups TEXT, denominacion TEXT, anio INTEGER, mes INTEGER, antes TEXT, despues TEXT,
    factura TEXT, obs TEXT);
"""


def ruta_bd():
    return config.CARPETA_DATOS / "revisor_ssaa.db"


def _ahora():
    return dt.datetime.now().isoformat(timespec="seconds")


def conectar():
    ruta = ruta_bd()
    ruta.parent.mkdir(parents=True, exist_ok=True)
    # isolation_level=None: las transacciones se abren a mano en _con()
    con = sqlite3.connect(ruta, timeout=30, check_same_thread=False, isolation_level=None)
    con.row_factory = sqlite3.Row
    con.execute("PRAGMA busy_timeout=30000")
    clave = str(ruta)
    if clave not in _iniciado:
        with _bloqueo:
            if clave not in _iniciado:
                con.execute("PRAGMA journal_mode=WAL")     # queda guardado en el fichero
                con.executescript(ESQUEMA)
                _migrar(con)
                _importar_json(con)
                _iniciado.add(clave)
    return con


def _migrar(con):
    """Columnas anadidas despues de crear la base de datos (las bases antiguas no las tienen)."""
    columnas = {r["name"] for r in con.execute("PRAGMA table_info(usuarios)")}
    if "email" not in columnas:
        con.execute("ALTER TABLE usuarios ADD COLUMN email TEXT")
    if "supervisor" not in columnas:
        con.execute("ALTER TABLE usuarios ADD COLUMN supervisor INTEGER NOT NULL DEFAULT 0")
    if "rol" not in columnas:
        con.execute("ALTER TABLE usuarios ADD COLUMN rol TEXT")
    if "nombre_cuadro" not in columnas:          # su nombre en el cuadro de Seguimiento
        con.execute("ALTER TABLE usuarios ADD COLUMN nombre_cuadro TEXT")
    if "obs" not in {r["name"] for r in con.execute("PRAGMA table_info(sgc_cambios_gemweb)")}:
        con.execute("ALTER TABLE sgc_cambios_gemweb ADD COLUMN obs TEXT")
    # análisis y catálogo de gas (lo guardado antes es de electricidad)
    for tabla in ("analisis_ofertas", "catalogo_ofertas"):
        if "producto" not in {r["name"] for r in con.execute(f"PRAGMA table_info({tabla})")}:
            con.execute(f"ALTER TABLE {tabla} ADD COLUMN producto TEXT NOT NULL "
                        "DEFAULT 'electricidad'")


@contextmanager
def _con(escribir=False):
    """Conexion en una transaccion que se confirma al salir (o se deshace si hay error) y
    se cierra siempre. Para escribir se reserva la base de datos al empezar (BEGIN
    IMMEDIATE): si otro compañero esta guardando, se espera en vez de fallar."""
    con = conectar()
    try:
        con.execute("BEGIN IMMEDIATE" if escribir else "BEGIN")
        try:
            yield con
        except BaseException:
            con.execute("ROLLBACK")
            raise
        con.execute("COMMIT")
    finally:
        con.close()


def _importar_json(con):
    """Primera vez: pasa las fichas de contratos_ssaa.json a la base de datos."""
    if con.execute("SELECT COUNT(*) FROM contratos").fetchone()[0]:
        return
    if not config.FICHERO_CONTRATOS.exists():
        return
    with open(config.FICHERO_CONTRATOS, encoding="utf-8") as f:
        fichas = json.load(f)
    ahora = _ahora()
    con.execute("BEGIN IMMEDIATE")
    try:
        for cups, datos in fichas.items():
            txt = json.dumps(datos, ensure_ascii=False, sort_keys=True)
            con.execute("INSERT OR IGNORE INTO contratos VALUES (?,?,?,?)",
                        (cups, txt, ahora, "importado de contratos_ssaa.json"))
            con.execute("INSERT INTO contratos_historial (cups, datos, fecha, usuario, accion) "
                        "VALUES (?,?,?,?,?)", (cups, txt, ahora, None, "importada"))
        con.execute("COMMIT")
    except BaseException:
        con.execute("ROLLBACK")
        raise


# ------------------------------------------------------------------- usuarios
def _hash(clave, sal):
    return hashlib.pbkdf2_hmac("sha256", clave.encode("utf-8"), bytes.fromhex(sal),
                               ITERACIONES).hex()


def hay_usuarios():
    with _con() as con:
        return con.execute("SELECT COUNT(*) FROM usuarios").fetchone()[0] > 0


def validar_clave(clave):
    """Mensaje de error o None. Minimo 10 caracteres con letras y numeros."""
    if len(clave) < 10:
        return "La contraseña debe tener al menos 10 caracteres."
    if not any(c.isdigit() for c in clave) or not any(c.isalpha() for c in clave):
        return "La contraseña debe tener letras y números."
    return None


ROLES = ("Técnico", "Auxiliar", "Técnico y auxiliar")


def _rol(rol):
    """Rol válido (vacío o desconocido = Técnico)."""
    return rol if rol in ROLES else ROLES[0]


def roles_de(rol):
    """{"Técnico", "Auxiliar"} que tiene ese rol."""
    rol = _rol(rol)
    return {r for r in ("Técnico", "Auxiliar") if r.lower() in rol.lower()}


def crear_usuario(usuario, nombre, clave, admin=False, cambiar_clave=True, email=None,
                  supervisor=False, rol=None, nombre_cuadro=None):
    usuario = usuario.strip().lower()
    if not usuario or not nombre.strip():
        raise ValueError("Usuario y nombre son obligatorios.")
    error = validar_clave(clave)
    if error:
        raise ValueError(error)
    sal = secrets.token_hex(16)
    with _con(escribir=True) as con:
        if con.execute("SELECT 1 FROM usuarios WHERE usuario=?", (usuario,)).fetchone():
            raise ValueError("Ya existe el usuario %s." % usuario)
        con.execute("INSERT INTO usuarios (usuario, nombre, sal, clave, admin, activo, "
                    "cambiar_clave, creado, email, supervisor, rol, nombre_cuadro) "
                    "VALUES (?,?,?,?,?,1,?,?,?,?,?,?)",
                    (usuario, nombre.strip(), sal, _hash(clave, sal), int(admin),
                     int(cambiar_clave), _ahora(), _email(email), int(supervisor), _rol(rol),
                     (nombre_cuadro or "").strip() or None))


def comprobar(usuario, clave):
    """dict del usuario si la contrasena es correcta; ValueError con el motivo si no.
    Tras 5 intentos fallidos el usuario queda bloqueado 15 minutos."""
    usuario = usuario.strip().lower()
    error = None
    with _con(escribir=True) as con:
        u = con.execute("SELECT * FROM usuarios WHERE usuario=?", (usuario,)).fetchone()
        if u is None or not u["activo"]:
            error = "Usuario o contraseña incorrectos."
        elif u["bloqueado_hasta"] and u["bloqueado_hasta"] > _ahora():
            error = ("Demasiados intentos fallidos. Prueba de nuevo a las %s."
                     % u["bloqueado_hasta"][11:16])
        elif not hmac.compare_digest(_hash(clave, u["sal"]), u["clave"]):
            fallos = u["intentos_fallidos"] + 1
            bloqueo = (dt.datetime.now() + dt.timedelta(minutes=15)).isoformat(
                timespec="seconds") if fallos >= 5 else None
            con.execute("UPDATE usuarios SET intentos_fallidos=?, bloqueado_hasta=? "
                        "WHERE usuario=?", (0 if bloqueo else fallos, bloqueo, usuario))
            error = "Usuario o contraseña incorrectos."
        else:
            con.execute("UPDATE usuarios SET intentos_fallidos=0, bloqueado_hasta=NULL, "
                        "ultimo_acceso=? WHERE usuario=?", (_ahora(), usuario))
            datos = {k: u[k] for k in ("usuario", "nombre", "admin", "supervisor",
                                       "cambiar_clave", "email")}
            datos["rol"] = _rol(u["rol"])
    if error:                    # fuera del with: el contador de fallos ya esta guardado
        if u is None:            # usuario que no existe: no se anota a su nombre
            registrar_actividad(None, "Acceso", "Acceso fallido",
                                "Usuario «%s» (no existe): %s" % (usuario[:40], error))
        else:
            registrar_actividad(usuario, "Acceso", "Acceso fallido", error)
        raise ValueError(error)
    registrar_actividad(usuario, "Acceso", "Inicio de sesión")
    return datos


def cambiar_clave(usuario, nueva, obligar_cambio=False):
    error = validar_clave(nueva)
    if error:
        raise ValueError(error)
    sal = secrets.token_hex(16)
    with _con(escribir=True) as con:
        con.execute("UPDATE usuarios SET sal=?, clave=?, cambiar_clave=?, intentos_fallidos=0, "
                    "bloqueado_hasta=NULL WHERE usuario=?",
                    (sal, _hash(nueva, sal), int(obligar_cambio), usuario))


def listar_usuarios():
    with _con() as con:
        return [dict(r) for r in con.execute(
            "SELECT usuario, nombre, email, admin, supervisor, rol, activo, creado, "
            "ultimo_acceso, nombre_cuadro FROM usuarios ORDER BY nombre")]


def nombre_cuadro(usuario):
    """Nombre del usuario en el cuadro de Seguimiento (Técnico / Auxiliar), o ''."""
    with _con() as con:
        fila = con.execute("SELECT nombre_cuadro FROM usuarios WHERE usuario=?",
                           ((usuario or "").strip().lower(),)).fetchone()
    return ((fila and fila["nombre_cuadro"]) or "").strip()


def _email(email):
    """Email limpio, None si esta vacio; ValueError si no tiene forma de email."""
    email = (email or "").strip().lower()
    if not email:
        return None
    if not re.fullmatch(r"[^@\s]+@[^@\s]+\.[^@\s]+", email):
        raise ValueError("El email «%s» no es válido." % email)
    return email


def actualizar_usuario(usuario, admin=None, activo=None, nombre=None, email=None,
                       supervisor=None, rol=None, nombre_cuadro=None):
    """Si el cambio dejara sin administradores activos, se deshace y da error. email="" lo
    borra; None lo deja como esta."""
    if nombre is not None and not nombre.strip():
        raise ValueError("El nombre no puede quedar vacío.")
    if email is not None:
        email = _email(email) or ""
    with _con(escribir=True) as con:
        if email is not None:
            con.execute("UPDATE usuarios SET email=? WHERE usuario=?", (email or None, usuario))
        if nombre is not None:
            con.execute("UPDATE usuarios SET nombre=? WHERE usuario=?", (nombre.strip(), usuario))
        if rol is not None:
            con.execute("UPDATE usuarios SET rol=? WHERE usuario=?", (_rol(rol), usuario))
        if nombre_cuadro is not None:
            con.execute("UPDATE usuarios SET nombre_cuadro=? WHERE usuario=?",
                        (nombre_cuadro.strip() or None, usuario))
        if admin is not None:
            con.execute("UPDATE usuarios SET admin=? WHERE usuario=?", (int(admin), usuario))
        if supervisor is not None:
            con.execute("UPDATE usuarios SET supervisor=? WHERE usuario=?",
                        (int(supervisor), usuario))
        if activo is not None:
            con.execute("UPDATE usuarios SET activo=? WHERE usuario=?", (int(activo), usuario))
        if (admin is not None or activo is not None) and not con.execute(
                "SELECT COUNT(*) FROM usuarios WHERE admin=1 AND activo=1").fetchone()[0]:
            raise ValueError("Tiene que quedar al menos un administrador activo.")


def puede_supervisar(u):
    """Los administradores y los supervisores ven el panel del equipo."""
    return bool(u and (u.get("admin") or u.get("supervisor")))


# sin caracteres que se confunden al dictarla o copiarla (l, I, 1, O, 0)
_LETRAS_CLAVE = "abcdefghjkmnpqrstuvwxyz"
_CIFRAS_CLAVE = "23456789"


def clave_temporal():
    """Contrasena provisional para altas y reseteos (se obliga a cambiarla al entrar):
    'Geype-' + dos bloques de 4, p. ej. Geype-k7mp-3xha."""
    while True:
        cuerpo = "".join(secrets.choice(_LETRAS_CLAVE + _CIFRAS_CLAVE) for _ in range(8))
        if any(c in _CIFRAS_CLAVE for c in cuerpo):
            return "Geype-%s-%s" % (cuerpo[:4], cuerpo[4:])


# ------------------------------------------------------------------- contratos
def cargar_contratos():
    with _con() as con:
        return {r["cups"]: json.loads(r["datos"]) for r in con.execute("SELECT * FROM contratos")}


def info_contratos():
    """{cups: (fecha, usuario)} de la ultima modificacion de cada ficha."""
    with _con() as con:
        return {r["cups"]: (r["actualizado"], r["usuario"])
                for r in con.execute("SELECT cups, actualizado, usuario FROM contratos")}


def guardar_contrato(cups, datos, usuario):
    txt = json.dumps(datos, ensure_ascii=False, sort_keys=True)
    ahora = _ahora()
    with _con(escribir=True) as con:
        previa = con.execute("SELECT datos FROM contratos WHERE cups=?", (cups,)).fetchone()
        if previa and previa["datos"] == txt:
            return False                              # sin cambios
        con.execute("INSERT INTO contratos VALUES (?,?,?,?) ON CONFLICT(cups) DO UPDATE SET "
                    "datos=excluded.datos, actualizado=excluded.actualizado, "
                    "usuario=excluded.usuario", (cups, txt, ahora, usuario))
        con.execute("INSERT INTO contratos_historial (cups, datos, fecha, usuario, accion) "
                    "VALUES (?,?,?,?,?)", (cups, txt, ahora, usuario,
                                           "modificada" if previa else "creada"))
    return True


def listar_historial_contratos(desde=None, hasta=None):
    """Altas y cambios de fichas (sin los datos) entre dos fechas AAAA-MM-DD, incluidas."""
    with _con() as con:
        return [dict(r) for r in con.execute(
            "SELECT id, cups, fecha, usuario, accion FROM contratos_historial "
            "WHERE substr(fecha, 1, 10) BETWEEN ? AND ? ORDER BY id DESC",
            (desde or "0000", hasta or "9999"))]


def historial_contrato(cups):
    with _con() as con:
        return [dict(r) for r in con.execute(
            "SELECT fecha, usuario, accion, datos FROM contratos_historial WHERE cups=? "
            "ORDER BY id DESC", (cups,))]


# ------------------------------------------------------------------- revisiones
def guardar_revision(usuario, cabecera, lineas, informe_xlsx):
    """cabecera: dict con cups, comercializadora, factura, emision, periodo, clausula.
    lineas: filas de resumen (dicts). Devuelve el id."""
    fact = sum(l.get("Facturado €") or 0 for l in lineas)
    rec = sum(l.get("Recalculado €") or 0 for l in lineas)
    veredictos = {l.get("Veredicto") for l in lineas}
    veredicto = veredictos.pop() if len(veredictos) == 1 else "VARIOS"
    with _con(escribir=True) as con:
        cur = con.execute(
            "INSERT INTO revisiones (fecha, usuario, cups, comercializadora, factura, emision, "
            "periodo, clausula, lineas, facturado, recalculado, diferencia, veredicto, detalle, "
            "informe) VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)",
            (_ahora(), usuario, cabecera.get("cups"), cabecera.get("comercializadora"),
             cabecera.get("factura"), cabecera.get("emision"), cabecera.get("periodo"),
             cabecera.get("clausula"), len(lineas), round(fact, 2), round(rec, 2),
             round(fact - rec, 2), veredicto,
             json.dumps(lineas, ensure_ascii=False, default=str), informe_xlsx))
        return cur.lastrowid


def listar_revisiones(limite=500):
    with _con() as con:
        return [dict(r) for r in con.execute(
            "SELECT id, fecha, usuario, cups, comercializadora, factura, emision, periodo, "
            "clausula, lineas, facturado, recalculado, diferencia, veredicto FROM revisiones "
            "ORDER BY id DESC LIMIT ?", (limite,))]


def informe_revision(id_revision):
    with _con() as con:
        r = con.execute("SELECT informe, cups, factura FROM revisiones WHERE id=?",
                        (id_revision,)).fetchone()
        return (r["informe"], r["cups"], r["factura"]) if r else (None, None, None)


def _borrar_propio(tabla, id_, usuario):
    """Borra el registro `id_` de `tabla` solo si lo creo `usuario`. True si lo borra."""
    with _con(escribir=True) as con:
        return con.execute("DELETE FROM %s WHERE id=? AND usuario=?" % tabla,
                           (id_, usuario)).rowcount > 0


def borrar_revision(id_revision, usuario):
    return _borrar_propio("revisiones", id_revision, usuario)


# ------------------------------------------------------------------- solicitudes de ofertas
def guardar_solicitud(usuario, resumen, datos, texto, excel, estado="Preparada"):
    """resumen: ref, cliente, cups (lista), consumo, recepcion_desde, recepcion_hasta.
    datos: lo necesario para volver a cargar el formulario (JSON). Devuelve el id."""
    with _con(escribir=True) as con:
        cur = con.execute(
            "INSERT INTO solicitudes_ofertas (fecha, usuario, ref, cliente, cups, suministros, "
            "consumo, recepcion_desde, recepcion_hasta, estado, datos, texto, excel) "
            "VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?)",
            (_ahora(), usuario, resumen.get("ref"), resumen.get("cliente"),
             ", ".join(resumen.get("cups") or []), len(resumen.get("cups") or []),
             resumen.get("consumo"), resumen.get("recepcion_desde"),
             resumen.get("recepcion_hasta"), estado,
             json.dumps(datos, ensure_ascii=False, default=str), texto, excel))
        return cur.lastrowid


def actualizar_solicitud(id_solicitud, usuario, resumen, datos, texto, excel):
    """Sobrescribe una solicitud guardada (queda quién y cuándo)."""
    with _con(escribir=True) as con:
        con.execute(
            "UPDATE solicitudes_ofertas SET ref=?, cliente=?, cups=?, suministros=?, consumo=?, "
            "recepcion_desde=?, recepcion_hasta=?, datos=?, texto=?, excel=?, actualizado=?, "
            "actualizado_por=? WHERE id=?",
            (resumen.get("ref"), resumen.get("cliente"), ", ".join(resumen.get("cups") or []),
             len(resumen.get("cups") or []), resumen.get("consumo"),
             resumen.get("recepcion_desde"), resumen.get("recepcion_hasta"),
             json.dumps(datos, ensure_ascii=False, default=str), texto, excel, _ahora(), usuario,
             id_solicitud))


def listar_solicitudes(limite=1000):
    """Sin datos, Excel ni texto. producto: 'gas' o 'electricidad' (None en las guardadas
    antes de haber solicitudes de gas, que son de electricidad); denominaciones: los alias de
    sus suministros separados por « | »."""
    with _con() as con:
        return [dict(r) for r in con.execute(
            "SELECT id, fecha, usuario, ref, cliente, cups, suministros, consumo, "
            "recepcion_desde, recepcion_hasta, estado, comercializadoras, actualizado, "
            "actualizado_por, json_extract(datos, '$.cabecera.producto_tipo') AS producto, "
            "(SELECT group_concat(json_extract(s.value, '$.alias'), ' | ') FROM "
            "json_each(datos, '$.suministros') AS s) AS denominaciones "
            "FROM solicitudes_ofertas ORDER BY id DESC LIMIT ?", (limite,))]


def solicitud(id_solicitud):
    """Solicitud completa (con datos ya leidos del JSON, Excel y texto) o None."""
    with _con() as con:
        r = con.execute("SELECT * FROM solicitudes_ofertas WHERE id=?",
                        (id_solicitud,)).fetchone()
    if not r:
        return None
    r = dict(r)
    r["datos"] = json.loads(r["datos"])
    return r


def actualizar_seguimiento(id_solicitud, estado, comercializadoras, usuario):
    with _con(escribir=True) as con:
        con.execute("UPDATE solicitudes_ofertas SET estado=?, comercializadoras=?, "
                    "actualizado=?, actualizado_por=? WHERE id=?",
                    (estado, (comercializadoras or "").strip(), _ahora(), usuario,
                     id_solicitud))


def borrar_solicitud(id_solicitud, usuario):
    return _borrar_propio("solicitudes_ofertas", id_solicitud, usuario)


# ------------------------------------------------------------------- estudios de potencia
def guardar_estudio_potencia(usuario, resumen, datos, curvas, pdf):
    """resumen: tipo, titular, cups (lista), tarifa, ahorro, inversion. datos: lo necesario para
    volver a cargar el formulario (JSON); curvas: los suministros empaquetados
    (estudio_potencia.servicio.empaquetar). Devuelve el id."""
    with _con(escribir=True) as con:
        cur = con.execute(
            "INSERT INTO estudios_potencia (fecha, usuario, tipo, titular, cups, suministros, "
            "tarifa, ahorro, inversion, datos, curvas, pdf) VALUES (?,?,?,?,?,?,?,?,?,?,?,?)",
            (_ahora(), usuario, resumen.get("tipo"), resumen.get("titular"),
             ", ".join(resumen.get("cups") or []), len(resumen.get("cups") or []),
             resumen.get("tarifa"), resumen.get("ahorro"), resumen.get("inversion"),
             json.dumps(datos, ensure_ascii=False, default=str), curvas, pdf))
        return cur.lastrowid


def actualizar_estudio_potencia(id_estudio, resumen, datos, curvas, pdf):
    """Sobrescribe un estudio de potencia guardado."""
    with _con(escribir=True) as con:
        con.execute(
            "UPDATE estudios_potencia SET tipo=?, titular=?, cups=?, suministros=?, tarifa=?, "
            "ahorro=?, inversion=?, datos=?, curvas=?, pdf=? WHERE id=?",
            (resumen.get("tipo"), resumen.get("titular"), ", ".join(resumen.get("cups") or []),
             len(resumen.get("cups") or []), resumen.get("tarifa"), resumen.get("ahorro"),
             resumen.get("inversion"), json.dumps(datos, ensure_ascii=False, default=str),
             curvas, pdf, id_estudio))


def listar_estudios_potencia(limite=1000):
    """Sin datos, curvas ni PDF."""
    with _con() as con:
        return [dict(r) for r in con.execute(
            "SELECT id, fecha, usuario, tipo, titular, cups, suministros, tarifa, ahorro, "
            "inversion FROM estudios_potencia ORDER BY id DESC LIMIT ?", (limite,))]


def estudio_potencia(id_estudio):
    """Estudio completo (datos ya leidos del JSON, curvas y PDF) o None."""
    with _con() as con:
        r = con.execute("SELECT * FROM estudios_potencia WHERE id=?", (id_estudio,)).fetchone()
    if not r:
        return None
    r = dict(r)
    r["datos"] = json.loads(r["datos"])
    return r


def borrar_estudio_potencia(id_estudio, usuario):
    return _borrar_propio("estudios_potencia", id_estudio, usuario)


# ------------------------------------------------------------------- analisis de ofertas
# «producto» va el último: actualizar_analisis no lo cambia (corta la lista)
_COLS_ANALISIS = ("id_solicitud", "ref", "cliente", "cups", "suministros", "consumo", "inicio",
                  "ofertas", "ronda", "comercializadoras", "mejor", "ahorro", "estado",
                  "producto")


def _resumen_analisis(resumen):
    r = dict(resumen)
    if isinstance(r.get("cups"), (list, tuple)):
        r["suministros"] = len(r["cups"])
        r["cups"] = ", ".join(r["cups"])
    if isinstance(r.get("comercializadoras"), (list, tuple)):
        r["comercializadoras"] = ", ".join(dict.fromkeys(c for c in r["comercializadoras"] if c))
    r.setdefault("estado", "En curso")
    r["producto"] = r.get("producto") or "electricidad"
    return [r.get(c) for c in _COLS_ANALISIS]


def guardar_analisis(usuario, resumen, datos, curvas=None, excel=None, pdf=None):
    """resumen: id_solicitud, ref, cliente, cups (lista), consumo, inicio, ofertas, ronda,
    comercializadoras (lista), mejor, ahorro, estado y producto («electricidad», por defecto, o
    «gas»). datos: el estudio (JSON). Devuelve el id."""
    columnas = ", ".join(_COLS_ANALISIS)
    marcas = ",".join(["?"] * (len(_COLS_ANALISIS) + 6))
    with _con(escribir=True) as con:
        cur = con.execute(
            "INSERT INTO analisis_ofertas (fecha, usuario, " + columnas + ", datos, curvas, "
            "excel, pdf) VALUES (" + marcas + ")",
            [_ahora(), usuario] + _resumen_analisis(resumen)
            + [json.dumps(datos, ensure_ascii=False, default=str), curvas, excel, pdf])
        return cur.lastrowid


def actualizar_analisis(id_analisis, usuario, resumen, datos, curvas=None, excel=None,
                        pdf=None):
    """Guarda los cambios de un analisis (lo puede actualizar cualquiera del equipo; queda
    quien y cuando). Las curvas, el Excel y el PDF solo se cambian si se pasan."""
    # el producto (electricidad o gas) no cambia al actualizar
    cols = [c for c in _COLS_ANALISIS if c != "producto"]
    sets = ", ".join(c + "=?" for c in cols)
    extra, valores = "", []
    for nombre, v in (("curvas", curvas), ("excel", excel), ("pdf", pdf)):
        if v is not None:
            extra += ", " + nombre + "=?"
            valores.append(v)
    with _con(escribir=True) as con:
        con.execute("UPDATE analisis_ofertas SET " + sets + ", datos=?, actualizado=?, "
                    "actualizado_por=?" + extra + " WHERE id=?",
                    _resumen_analisis(resumen)[:len(cols)]
                    + [json.dumps(datos, ensure_ascii=False, default=str), _ahora(), usuario]
                    + valores + [id_analisis])


def listar_analisis(limite=1000):
    """Sin datos, curvas ni informes."""
    with _con() as con:
        return [dict(r) for r in con.execute(
            "SELECT id, fecha, usuario, " + ", ".join(_COLS_ANALISIS) + ", actualizado, "
            "actualizado_por, excel IS NOT NULL AS hay_excel, pdf IS NOT NULL AS hay_pdf "
            "FROM analisis_ofertas ORDER BY id DESC LIMIT ?", (limite,))]


def analisis(id_analisis):
    """Analisis completo (datos ya leidos del JSON, curvas e informes) o None."""
    with _con() as con:
        r = con.execute("SELECT * FROM analisis_ofertas WHERE id=?", (id_analisis,)).fetchone()
    if not r:
        return None
    r = dict(r)
    r["datos"] = json.loads(r["datos"])
    return r


def borrar_analisis(id_analisis, usuario):
    return _borrar_propio("analisis_ofertas", id_analisis, usuario)


# ------------------------------------------------------------------- gestores comerciales
def _gestores_de_analisis():
    """[(nombre, email, comercializadora)] de los gestores de las ofertas guardadas (el último
    email y comercializadora de cada nombre)."""
    vistos = {}
    for c in [{"gestor": o.get("gestor"), "email": o.get("email_gestor"),
               "comercializadora": o.get("comercializadora")}
              for o in _ofertas_guardadas()]:
        nombre = (c["gestor"] or "").strip()
        if nombre:
            vistos[nombre.lower()] = (nombre, (c["email"] or "").strip(),
                                      (c["comercializadora"] or "").strip())
    return list(vistos.values())


def _ofertas_guardadas():
    with _con() as con:
        filas = con.execute("SELECT datos FROM analisis_ofertas ORDER BY COALESCE(actualizado, "
                            "fecha)").fetchall()
    for f in filas:
        try:
            datos = json.loads(f["datos"])
        except ValueError:
            continue
        estudio = datos.get("estudio", datos)
        for o in (estudio.get("ofertas") or []) + [estudio.get("actual") or {}]:
            yield o


def listar_gestores():
    """Gestores comerciales (dicts id, nombre, email, comercializadora, telefono, notas). La
    primera vez se rellena con los gestores de las ofertas de los análisis guardados."""
    with _con() as con:
        vacia = not con.execute("SELECT 1 FROM gestores LIMIT 1").fetchone()
    if vacia:
        for nombre, email, com in _gestores_de_analisis():
            try:
                guardar_gestor(nombre, email, com, usuario="(análisis guardados)")
            except ValueError:
                guardar_gestor(nombre, None, com, usuario="(análisis guardados)")
    with _con() as con:
        return [dict(r) for r in con.execute(
            "SELECT id, nombre, email, comercializadora, telefono, notas, actualizado, usuario "
            "FROM gestores ORDER BY nombre COLLATE NOCASE")]


def guardar_gestor(nombre, email=None, comercializadora=None, telefono=None, notas=None,
                   id_=None, usuario=None):
    """Alta o cambio de un gestor (sin id, si ya hay uno con ese nombre se actualiza)."""
    nombre = (nombre or "").strip()
    if not nombre:
        raise ValueError("El nombre del gestor no puede quedar vacío.")
    email = _email(email)
    valores = (nombre, email, (comercializadora or "").strip() or None,
               (telefono or "").strip() or None, (notas or "").strip() or None, _ahora(), usuario)
    with _con(escribir=True) as con:
        if id_ is None:
            fila = con.execute("SELECT id FROM gestores WHERE lower(nombre)=lower(?)",
                               (nombre,)).fetchone()
            id_ = fila["id"] if fila else None
        if id_ is None:
            return con.execute("INSERT INTO gestores (nombre, email, comercializadora, telefono, "
                               "notas, actualizado, usuario) VALUES (?,?,?,?,?,?,?)",
                               valores).lastrowid
        con.execute("UPDATE gestores SET nombre=?, email=?, comercializadora=?, telefono=?, "
                    "notas=?, actualizado=?, usuario=? WHERE id=?", valores + (id_,))
        return id_


def registrar_gestor(nombre, email=None, comercializadora=None, usuario=None):
    """El gestor de una oferta guardada: se da de alta si no está; si está, se completan el
    email y la comercializadora que falten o hayan cambiado (no se borra nada)."""
    nombre = (nombre or "").strip()
    if not nombre:
        return
    with _con() as con:
        fila = con.execute("SELECT * FROM gestores WHERE lower(nombre)=lower(?)",
                           (nombre,)).fetchone()
    try:
        email = _email(email)
    except ValueError:
        email = None
    if fila is None:
        guardar_gestor(nombre, email, comercializadora, usuario=usuario)
    elif (email and email != fila["email"]) or (comercializadora and
                                                 comercializadora != fila["comercializadora"]):
        guardar_gestor(fila["nombre"], email or fila["email"],
                       comercializadora or fila["comercializadora"], fila["telefono"],
                       fila["notas"], id_=fila["id"], usuario=usuario)


def borrar_gestor(id_):
    with _con(escribir=True) as con:
        con.execute("DELETE FROM gestores WHERE id=?", (id_,))


def contactos_comercializadoras():
    """{COMERCIALIZADORA: {"comercializadora", "gestor", "email", "fecha"}}: el ultimo gestor y
    email usados con cada comercializadora en los analisis guardados (para proponerlos)."""
    salida = {}
    with _con() as con:
        filas = con.execute("SELECT COALESCE(actualizado, fecha) AS f, datos FROM "
                            "analisis_ofertas ORDER BY f").fetchall()
    for f in filas:
        try:
            datos = json.loads(f["datos"])
        except ValueError:
            continue
        estudio = datos.get("estudio", datos)
        for o in (estudio.get("ofertas") or []) + [estudio.get("actual") or {}]:
            com = (o.get("comercializadora") or "").strip()
            if com and (o.get("gestor") or o.get("email_gestor")):
                salida[com.upper()] = {"comercializadora": com, "gestor": o.get("gestor") or "",
                                       "email": o.get("email_gestor") or "", "fecha": f["f"]}
    return salida


# ------------------------------------------------------------------- catálogo de ofertas
_COLS_CATALOGO = ("comercializadora", "nombre", "modalidad", "duracion", "vigencia_desde",
                  "vigencia_hasta", "inicio_desde", "inicio_hasta", "tarifas",
                  "id_analisis_origen", "producto")


def _ficha_catalogo(ficha):
    f = dict(ficha)
    for c in ("vigencia_desde", "vigencia_hasta", "inicio_desde", "inicio_hasta"):
        if f.get(c) is not None:
            f[c] = str(f[c])[:10]
    if isinstance(f.get("tarifas"), (list, tuple)):
        f["tarifas"] = ", ".join(f["tarifas"])
    f["producto"] = f.get("producto") or "electricidad"
    return [f.get(c) for c in _COLS_CATALOGO]


def _fila_catalogo(r):
    r = dict(r)
    r["tarifas"] = [t.strip() for t in (r.get("tarifas") or "").split(",") if t.strip()]
    if "datos" in r and isinstance(r["datos"], str):
        r["datos"] = json.loads(r["datos"])
    return r


def es_autor_o_admin(tabla, id_, usuario):
    """True si `usuario` creó el registro `id_` de `tabla` o es administrador."""
    with _con() as con:
        r = con.execute("SELECT usuario FROM %s WHERE id=?" % tabla, (id_,)).fetchone()
        if not r:
            return False
        if r["usuario"] == usuario:
            return True
        u = con.execute("SELECT admin FROM usuarios WHERE usuario=?", (usuario,)).fetchone()
    return bool(u and u["admin"])


def guardar_catalogo(usuario, ficha, datos):
    """ficha: comercializadora, nombre, modalidad, duracion, vigencia_desde/hasta,
    inicio_desde/hasta, tarifas (lista), id_analisis_origen. datos: la oferta genérica (JSON).
    Devuelve el id."""
    with _con(escribir=True) as con:
        cur = con.execute(
            "INSERT INTO catalogo_ofertas (fecha, usuario, " + ", ".join(_COLS_CATALOGO)
            + ", estado, version, datos) VALUES (" + ",".join(["?"] * (len(_COLS_CATALOGO) + 5))
            + ")",
            [_ahora(), usuario] + _ficha_catalogo(ficha)
            + ["Activa", 1, json.dumps(datos, ensure_ascii=False, default=str)])
        return cur.lastrowid


def actualizar_catalogo(id_, usuario, ficha, datos=None):
    """Cambia una entrada (solo su autor o un administrador). Con datos (la oferta) es una
    versión nueva; sin datos cambia solo la cabecera (nombre, fechas...) y no sube la versión.
    True si se ha guardado."""
    if not es_autor_o_admin("catalogo_ofertas", id_, usuario):
        return False
    # el producto y el análisis de origen no cambian
    columnas = [c for c in _COLS_CATALOGO if c not in ("id_analisis_origen", "producto")]
    valores = [v for c, v in zip(_COLS_CATALOGO, _ficha_catalogo(ficha))
               if c not in ("id_analisis_origen", "producto")]
    sets = [c + "=?" for c in columnas] + ["actualizado=?", "actualizado_por=?"]
    valores += [_ahora(), usuario]
    if datos is not None:
        sets += ["datos=?", "version=version+1"]
        valores.append(json.dumps(datos, ensure_ascii=False, default=str))
    with _con(escribir=True) as con:
        con.execute("UPDATE catalogo_ofertas SET " + ", ".join(sets) + " WHERE id=?",
                    valores + [id_])
    return True


def estado_catalogo(id_, usuario, estado):
    """«Activa» o «De baja» (solo su autor o un administrador). True si se ha cambiado."""
    if not es_autor_o_admin("catalogo_ofertas", id_, usuario):
        return False
    with _con(escribir=True) as con:
        con.execute("UPDATE catalogo_ofertas SET estado=?, actualizado=?, actualizado_por=? "
                    "WHERE id=?", (estado, _ahora(), usuario, id_))
    return True


def borrar_catalogo(id_, usuario):
    """Borra la entrada (solo su autor o un administrador). True si se ha borrado."""
    if not es_autor_o_admin("catalogo_ofertas", id_, usuario):
        return False
    with _con(escribir=True) as con:
        return con.execute("DELETE FROM catalogo_ofertas WHERE id=?", (id_,)).rowcount > 0


def listar_catalogo(vigentes_en=None, comercializadora=None, incluir_bajas=False, producto=None):
    """Entradas del catálogo sin los datos de la oferta. vigentes_en: fecha en la que se
    pueden contratar. producto: «electricidad» o «gas» (None = todas)."""
    sql, args = ("SELECT id, fecha, usuario, " + ", ".join(_COLS_CATALOGO) + ", estado, "
                 "version, actualizado, actualizado_por FROM catalogo_ofertas WHERE 1=1"), []
    if not incluir_bajas:
        sql += " AND estado<>'De baja'"
    if vigentes_en:
        sql += " AND vigencia_desde<=? AND vigencia_hasta>=?"
        args += [str(vigentes_en)[:10]] * 2
    if producto:
        sql += " AND producto=?"
        args.append(producto)
    sql += " ORDER BY comercializadora, vigencia_hasta DESC, duracion"
    with _con() as con:
        filas = [_fila_catalogo(r) for r in con.execute(sql, args)]
    if comercializadora:
        # en Python: UPPER de SQLite no pasa a mayúsculas las letras con tilde
        filas = [r for r in filas if (r["comercializadora"] or "").casefold()
                 == comercializadora.strip().casefold()]
    return filas


def catalogo(id_):
    """Entrada completa (datos ya leídos del JSON) o None."""
    with _con() as con:
        r = con.execute("SELECT * FROM catalogo_ofertas WHERE id=?", (id_,)).fetchone()
    return _fila_catalogo(r) if r else None


def versiones_catalogo(ids):
    """{id: versión actual} de esas entradas."""
    ids = [i for i in ids if i]
    if not ids:
        return {}
    with _con() as con:
        return {r["id"]: r["version"] for r in con.execute(
            "SELECT id, version FROM catalogo_ofertas WHERE id IN (%s)" % ",".join("?" * len(ids)),
            ids)}


# ------------------------------------------------------------------- datos regulados
def guardar_datos_regulados(anio, datos, usuario):
    """Guarda los datos regulados de un año (y la version en el historial)."""
    texto = json.dumps(datos, ensure_ascii=False)
    ahora = _ahora()
    with _con(escribir=True) as con:
        con.execute("INSERT INTO datos_regulados (anio, datos, actualizado, usuario) "
                    "VALUES (?,?,?,?) ON CONFLICT(anio) DO UPDATE SET datos=excluded.datos, "
                    "actualizado=excluded.actualizado, usuario=excluded.usuario",
                    (int(anio), texto, ahora, usuario))
        con.execute("INSERT INTO datos_regulados_historial (anio, datos, fecha, usuario) "
                    "VALUES (?,?,?,?)", (int(anio), texto, ahora, usuario))


def datos_regulados_guardados():
    """{año: datos} guardados desde Administracion."""
    with _con() as con:
        return {r["anio"]: json.loads(r["datos"])
                for r in con.execute("SELECT anio, datos FROM datos_regulados")}


def info_datos_regulados():
    """{año: (actualizado, usuario)} de lo guardado."""
    with _con() as con:
        return {r["anio"]: (r["actualizado"], r["usuario"]) for r in con.execute(
            "SELECT anio, actualizado, usuario FROM datos_regulados")}


def historial_datos_regulados(anio):
    with _con() as con:
        return [dict(r) for r in con.execute(
            "SELECT id, anio, fecha, usuario FROM datos_regulados_historial WHERE anio=? "
            "ORDER BY id DESC", (int(anio),))]


def borrar_datos_regulados(anio):
    """Vuelve a los de la semilla (el historial se conserva)."""
    with _con(escribir=True) as con:
        con.execute("DELETE FROM datos_regulados WHERE anio=?", (int(anio),))


# ------------------------------------------------------------------- datos regulados de gas
def guardar_datos_regulados_gas(clave, datos, usuario):
    """Guarda los datos regulados de gas de un año de gas («2027») o los «generales» (y la
    version en el historial)."""
    texto = json.dumps(datos, ensure_ascii=False)
    ahora = _ahora()
    with _con(escribir=True) as con:
        con.execute("INSERT INTO datos_regulados_gas (clave, datos, actualizado, usuario) "
                    "VALUES (?,?,?,?) ON CONFLICT(clave) DO UPDATE SET datos=excluded.datos, "
                    "actualizado=excluded.actualizado, usuario=excluded.usuario",
                    (str(clave), texto, ahora, usuario))
        con.execute("INSERT INTO datos_regulados_gas_historial (clave, datos, fecha, usuario) "
                    "VALUES (?,?,?,?)", (str(clave), texto, ahora, usuario))


def datos_regulados_gas_guardados():
    """{clave: datos} guardados desde Administracion (claves «2027»… y «generales»)."""
    with _con() as con:
        return {r["clave"]: json.loads(r["datos"])
                for r in con.execute("SELECT clave, datos FROM datos_regulados_gas")}


def info_datos_regulados_gas():
    """{clave: (actualizado, usuario)} de lo guardado."""
    with _con() as con:
        return {r["clave"]: (r["actualizado"], r["usuario"]) for r in con.execute(
            "SELECT clave, actualizado, usuario FROM datos_regulados_gas")}


def historial_datos_regulados_gas(clave):
    with _con() as con:
        return [dict(r) for r in con.execute(
            "SELECT id, clave, fecha, usuario FROM datos_regulados_gas_historial WHERE clave=? "
            "ORDER BY id DESC", (str(clave),))]


def borrar_datos_regulados_gas(clave):
    """Vuelve a los de la semilla (el historial se conserva)."""
    with _con(escribir=True) as con:
        con.execute("DELETE FROM datos_regulados_gas WHERE clave=?", (str(clave),))


# ------------------------------------------------------------------- apuntamientos
def guardar_apuntamientos(calculo):
    """calculo: {"anio", "mes", "fuente", "factores": {"Península|6P": [6 valores]...}}."""
    with _con(escribir=True) as con:
        con.execute("INSERT OR REPLACE INTO apuntamientos_calculados (anio, mes, fuente, "
                    "factores, calculado) VALUES (?,?,?,?,?)",
                    (int(calculo["anio"]), int(calculo["mes"]), calculo["fuente"],
                     json.dumps(calculo["factores"], ensure_ascii=False), _ahora()))


def listar_apuntamientos():
    with _con() as con:
        return [{"anio": r["anio"], "mes": r["mes"], "fuente": r["fuente"],
                 "factores": json.loads(r["factores"]), "calculado": r["calculado"]}
                for r in con.execute("SELECT * FROM apuntamientos_calculados "
                                     "ORDER BY anio, mes")]


# ------------------------------------------------------------------- seguimiento y control
def _json(datos):
    return json.dumps(datos, ensure_ascii=False, sort_keys=True, default=str)


def listar_sgc_suministros(bajas=None):
    """Filas del cuadro: dicts id, cups, baja, datos (ya leidos), modificado, usuario.
    bajas: None todas, False solo activas, True solo bajas."""
    sql = "SELECT * FROM sgc_suministros"
    if bajas is not None:
        sql += " WHERE baja=%d" % int(bool(bajas))
    with _con() as con:
        filas = [dict(r) for r in con.execute(sql + " ORDER BY id")]
    for f in filas:
        f["datos"] = json.loads(f["datos"])
    return filas


def guardar_sgc_suministros(cambios, usuario):
    """cambios: dicts con id (None si es nueva), datos y opcionalmente baja. Solo se escriben
    las filas que han cambiado. Devuelve los ids en el mismo orden."""
    ahora, ids = _ahora(), []
    with _con(escribir=True) as con:
        for c in cambios:
            datos = c["datos"]
            cups = (datos.get("CUPS") or "").strip().upper() or None
            if c.get("id") is None:
                cur = con.execute("INSERT INTO sgc_suministros (cups, baja, datos, modificado, "
                                  "usuario) VALUES (?,?,?,?,?)",
                                  (cups, int(bool(c.get("baja"))), _json(datos), ahora, usuario))
                ids.append(cur.lastrowid)
                continue
            if "baja" in c:
                con.execute("UPDATE sgc_suministros SET cups=?, baja=?, datos=?, modificado=?, "
                            "usuario=? WHERE id=?", (cups, int(bool(c["baja"])), _json(datos),
                                                     ahora, usuario, c["id"]))
            else:
                con.execute("UPDATE sgc_suministros SET cups=?, datos=?, modificado=?, usuario=? "
                            "WHERE id=?", (cups, _json(datos), ahora, usuario, c["id"]))
            ids.append(c["id"])
    return ids


def listar_sgc_estados(anio=None):
    """{(id_suministro, anio, mes): {estado, obs, origen, modificado, usuario}}."""
    sql, args = "SELECT * FROM sgc_estados", ()
    if anio is not None:
        sql, args = sql + " WHERE anio=?", (int(anio),)
    with _con() as con:
        return {(r["id_suministro"], r["anio"], r["mes"]): dict(r)
                for r in con.execute(sql, args)}


def anios_sgc():
    """Anos con algun estado guardado, de menor a mayor."""
    with _con() as con:
        return [r[0] for r in con.execute("SELECT DISTINCT anio FROM sgc_estados ORDER BY anio")]


def guardar_sgc_estados(cambios, usuario, origen="manual"):
    """cambios: dicts id_suministro, anio, mes, estado, obs (y opcionalmente origen). Un
    estado y una observacion vacios borran la celda."""
    ahora = _ahora()
    with _con(escribir=True) as con:
        for c in cambios:
            clave = (c["id_suministro"], int(c["anio"]), int(c["mes"]))
            if not (c.get("estado") or c.get("obs")):
                con.execute("DELETE FROM sgc_estados WHERE id_suministro=? AND anio=? AND mes=?",
                            clave)
                continue
            con.execute(
                "INSERT INTO sgc_estados VALUES (?,?,?,?,?,?,?,?) "
                "ON CONFLICT(id_suministro, anio, mes) DO UPDATE SET estado=excluded.estado, "
                "obs=excluded.obs, origen=excluded.origen, modificado=excluded.modificado, "
                "usuario=excluded.usuario",
                clave + (c.get("estado") or None, c.get("obs") or None,
                         c.get("origen") or origen, ahora, usuario))


def listar_sgc_filas(tabla):
    """Filas de una tabla auxiliar: dicts id, datos (ya leidos), modificado, usuario."""
    with _con() as con:
        filas = [dict(r) for r in con.execute(
            "SELECT id, datos, modificado, usuario FROM sgc_filas WHERE tabla=? ORDER BY id",
            (tabla,))]
    for f in filas:
        f["datos"] = json.loads(f["datos"])
    return filas


def guardar_sgc_filas(tabla, cambios, borrados, usuario):
    """cambios: dicts id (None si es nueva) y datos; borrados: ids que se eliminan."""
    ahora = _ahora()
    with _con(escribir=True) as con:
        for i in borrados:
            con.execute("DELETE FROM sgc_filas WHERE id=? AND tabla=?", (i, tabla))
        for c in cambios:
            if c.get("id") is None:
                con.execute("INSERT INTO sgc_filas (tabla, datos, modificado, usuario) "
                            "VALUES (?,?,?,?)", (tabla, _json(c["datos"]), ahora, usuario))
            else:
                con.execute("UPDATE sgc_filas SET datos=?, modificado=?, usuario=? "
                            "WHERE id=? AND tabla=?",
                            (_json(c["datos"]), ahora, usuario, c["id"], tabla))


def listar_sgc_listas():
    """{lista: [dicts valor, descripcion, color]} en su orden."""
    listas = {}
    with _con() as con:
        for r in con.execute("SELECT * FROM sgc_listas ORDER BY lista, orden"):
            listas.setdefault(r["lista"], []).append(
                {"valor": r["valor"], "descripcion": r["descripcion"], "color": r["color"]})
    return listas


def guardar_sgc_lista(lista, valores):
    """Sustituye una lista por valores (dicts valor, descripcion, color), en ese orden."""
    with _con(escribir=True) as con:
        con.execute("DELETE FROM sgc_listas WHERE lista=?", (lista,))
        vistos = set()
        for n, v in enumerate(valores):
            if v["valor"] in vistos:
                continue
            vistos.add(v["valor"])
            con.execute("INSERT INTO sgc_listas VALUES (?,?,?,?,?)",
                        (lista, n, v["valor"], v.get("descripcion"), v.get("color")))


def listar_sgc_equipo():
    with _con() as con:
        return [dict(r) for r in con.execute("SELECT * FROM sgc_equipo ORDER BY nombre")]


def guardar_sgc_equipo(filas):
    """Sustituye el equipo: dicts nombre, tecnico, auxiliar, email, usuario."""
    with _con(escribir=True) as con:
        con.execute("DELETE FROM sgc_equipo")
        for f in filas:
            nombre = (f.get("nombre") or "").strip()
            if nombre:
                con.execute("INSERT OR REPLACE INTO sgc_equipo VALUES (?,?,?,?,?)",
                            (nombre, int(bool(f.get("tecnico"))), int(bool(f.get("auxiliar"))),
                             _email(f.get("email")), (f.get("usuario") or "").strip() or None))


def ajuste_sgc(clave, defecto=None):
    with _con() as con:
        r = con.execute("SELECT valor FROM sgc_ajustes WHERE clave=?", (clave,)).fetchone()
    return r["valor"] if r and r["valor"] is not None else defecto


def guardar_ajuste_sgc(clave, valor):
    with _con(escribir=True) as con:
        con.execute("INSERT OR REPLACE INTO sgc_ajustes VALUES (?,?)", (clave, valor))


# ------------------------------------------------------------------- preferencias de usuario
def leer_preferencia(usuario, clave, defecto=None):
    """Valor (JSON) que el usuario guardó para esa clave (panel, favoritos, filtros...)."""
    with _con() as con:
        r = con.execute("SELECT valor FROM preferencias WHERE usuario=? AND clave=?",
                        (usuario, clave)).fetchone()
    if not r or r["valor"] is None:
        return defecto
    try:
        return json.loads(r["valor"])
    except ValueError:
        return defecto


def guardar_preferencia(usuario, clave, valor):
    with _con(escribir=True) as con:
        con.execute("INSERT OR REPLACE INTO preferencias (usuario, clave, valor, actualizado) "
                    "VALUES (?,?,?,?)",
                    (usuario, clave, json.dumps(valor, ensure_ascii=False, default=str), _ahora()))


def borrar_preferencia(usuario, clave):
    with _con(escribir=True) as con:
        con.execute("DELETE FROM preferencias WHERE usuario=? AND clave=?", (usuario, clave))


def reemplazar_sgc(suministros, estados, filas, listas, equipo, usuario):
    """Importacion: sustituye todo el contenido del cuadro en una sola transaccion.
    suministros: dicts datos, baja y clave (la que usan los estados); estados: dicts clave,
    anio, mes, estado, obs; filas: {tabla: [datos]}; listas: {lista: [dicts]}; equipo: dicts
    (se conservan email y usuario de los nombres que ya existian)."""
    ahora = _ahora()
    with _con(escribir=True) as con:
        previos = {r["nombre"]: dict(r) for r in con.execute("SELECT * FROM sgc_equipo")}
        for t in ("sgc_estados", "sgc_suministros", "sgc_filas", "sgc_listas", "sgc_equipo"):
            con.execute("DELETE FROM " + t)
        ids = {}
        for s in suministros:
            cups = (s["datos"].get("CUPS") or "").strip().upper() or None
            cur = con.execute("INSERT INTO sgc_suministros (cups, baja, datos, modificado, "
                              "usuario) VALUES (?,?,?,?,?)",
                              (cups, int(bool(s.get("baja"))), _json(s["datos"]), ahora, usuario))
            ids[s["clave"]] = cur.lastrowid
        for e in estados:
            con.execute("INSERT OR REPLACE INTO sgc_estados VALUES (?,?,?,?,?,?,?,?)",
                        (ids[e["clave"]], e["anio"], e["mes"], e.get("estado"), e.get("obs"),
                         "importado", ahora, usuario))
        for tabla, lista in filas.items():
            for datos in lista:
                con.execute("INSERT INTO sgc_filas (tabla, datos, modificado, usuario) "
                            "VALUES (?,?,?,?)", (tabla, _json(datos), ahora, usuario))
        for lista, valores in listas.items():
            for n, v in enumerate(valores):
                con.execute("INSERT OR IGNORE INTO sgc_listas VALUES (?,?,?,?,?)",
                            (lista, n, v["valor"], v.get("descripcion"), v.get("color")))
        for f in equipo:
            p = previos.get(f["nombre"], {})
            con.execute("INSERT OR REPLACE INTO sgc_equipo VALUES (?,?,?,?,?)",
                        (f["nombre"], int(bool(f.get("tecnico"))), int(bool(f.get("auxiliar"))),
                         f.get("email") or p.get("email"), f.get("usuario") or p.get("usuario")))
    return ids


def guardar_envio_sgc(usuario, cuenta, tipo, auxiliar, cliente, para, cc, asunto, detalle,
                      prueba, resultado):
    with _con(escribir=True) as con:
        con.execute("INSERT INTO sgc_envios (fecha, usuario, cuenta, tipo, auxiliar, cliente, "
                    "para, cc, asunto, detalle, prueba, resultado) VALUES (?,?,?,?,?,?,?,?,?,?,?,?)",
                    (_ahora(), usuario, cuenta, tipo, auxiliar, cliente, para, cc, asunto,
                     detalle, int(bool(prueba)), resultado))


def listar_envios_sgc(desde=None, hasta=None, limite=20000):
    with _con() as con:
        return [dict(r) for r in con.execute(
            "SELECT * FROM sgc_envios WHERE substr(fecha, 1, 10) BETWEEN ? AND ? "
            "ORDER BY id DESC LIMIT ?", (desde or "0000", hasta or "9999", limite))]


def borrar_envio_sgc(id_envio, usuario):
    return _borrar_propio("sgc_envios", id_envio, usuario)


def outlook_sgc(usuario):
    """Cuenta de Outlook conectada del usuario: dict cuenta, token (cifrado), conectado."""
    with _con() as con:
        r = con.execute("SELECT * FROM sgc_outlook WHERE usuario=?", (usuario,)).fetchone()
    return dict(r) if r else None


def guardar_outlook_sgc(usuario, cuenta, token):
    """token: el refresh token ya cifrado; None borra la conexion."""
    with _con(escribir=True) as con:
        if token is None:
            con.execute("DELETE FROM sgc_outlook WHERE usuario=?", (usuario,))
        else:
            con.execute("INSERT OR REPLACE INTO sgc_outlook VALUES (?,?,?,?)",
                        (usuario, cuenta, token, _ahora()))


def guardar_cambios_gemweb(cambios):
    """cambios: dicts id_suministro, cups, denominacion, anio, mes, antes, despues (estado;
    None si no cambia), factura y obs_despues (siglas puestas en la Obs, o None)."""
    ahora = _ahora()
    with _con(escribir=True) as con:
        for c in cambios:
            con.execute("INSERT INTO sgc_cambios_gemweb (fecha, id_suministro, cups, denominacion, "
                        "anio, mes, antes, despues, factura, obs) VALUES (?,?,?,?,?,?,?,?,?,?)",
                        (ahora, c["id_suministro"], c.get("cups"), c.get("denominacion"),
                         c["anio"], c["mes"], c.get("antes"), c.get("despues"),
                         c.get("factura"), c.get("obs_despues")))


def listar_cambios_gemweb(limite=2000):
    with _con() as con:
        return [dict(r) for r in con.execute(
            "SELECT * FROM sgc_cambios_gemweb ORDER BY id DESC LIMIT ?", (limite,))]


# ------------------------------------------------------------------- actividad
def registrar_actividad(usuario, modulo, accion, detalle=None):
    """Anota un evento (acceso, pagina, consulta, descarga). Nunca rompe la pagina: si la base
    de datos falla, el evento se pierde sin mas."""
    try:
        with _con(escribir=True) as con:
            con.execute("INSERT INTO actividad (fecha, usuario, modulo, accion, detalle) "
                        "VALUES (?,?,?,?,?)",
                        (_ahora(), usuario, modulo, accion,
                         None if detalle is None else str(detalle)[:300]))
    except Exception:                                     # noqa: BLE001
        pass


def listar_actividad(desde=None, hasta=None, usuario=None, limite=20000):
    """Eventos entre dos fechas AAAA-MM-DD (incluidas), del mas reciente al mas antiguo."""
    sql = ("SELECT id, fecha, usuario, modulo, accion, detalle FROM actividad "
           "WHERE substr(fecha, 1, 10) BETWEEN ? AND ?")
    args = [desde or "0000", hasta or "9999"]
    if usuario:
        sql += " AND usuario = ?"
        args.append(usuario)
    with _con() as con:
        return [dict(r) for r in con.execute(sql + " ORDER BY id DESC LIMIT ?",
                                             args + [limite])]


# ------------------------------------------------------------------- copias
def copia_seguridad(carpeta_destino, conservar=30):
    """Copia consistente de la base de datos (aunque haya gente usandola) y borra las mas
    antiguas, dejando las `conservar` ultimas. Devuelve la ruta de la copia."""
    from pathlib import Path
    destino = Path(carpeta_destino)
    destino.mkdir(parents=True, exist_ok=True)
    ruta = destino / ("revisor_ssaa_%s.db" % dt.datetime.now().strftime("%Y%m%d_%H%M%S"))
    origen = conectar()
    copia = sqlite3.connect(ruta)
    try:
        origen.backup(copia)
    finally:
        copia.close()
        origen.close()
    for vieja in sorted(destino.glob("revisor_ssaa_*.db"))[:-conservar]:
        vieja.unlink()
    return ruta


if __name__ == "__main__":
    import argparse
    p = argparse.ArgumentParser(description="Utilidades de la base de datos del revisor de SSAA")
    p.add_argument("--copia", metavar="CARPETA", help="hace una copia de seguridad en CARPETA")
    p.add_argument("--conservar", type=int, default=30, help="copias que se conservan (30)")
    a = p.parse_args()
    if a.copia:
        print("Copia guardada en %s" % copia_seguridad(a.copia, a.conservar))
    else:
        p.print_help()
