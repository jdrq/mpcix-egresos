"""
╔══════════════════════════════════════════════════════════════════╗
║  descargar_xls_mef_egresos_chiclayo.py                            ║
║  Dashboard MPCIX Egresos — Municipalidad Provincial de Chiclayo   ║
║  Autor: Juan David Reyes Quintana — ORPMI / GORE Lambayeque      ║
║  Versión: 4.0 — Septiembre 2026 (v3.2 + verificación de           ║
║  duplicados por hash MD5 entre archivos del mismo lote,           ║
║  portada de descargar_xls_mef_egresos_lamb.py)                    ║
╠══════════════════════════════════════════════════════════════════╣
║  QUÉ HACE ESTE SCRIPT                                            ║
║  1. Abre el navegador (Chromium)                                  ║
║  2. Navega a MEF Consulta Amigable de Gastos                     ║
║  3. Descarga los 6 archivos XLS necesarios (pliego 140101,        ║
║     ejecutora 301212 — Municipalidad Provincial de Chiclayo):     ║
║     categoria.xls · fuente.xls · funcion.xls                     ║
║     proyecto.xls · rubro.xls · ranking.xls                       ║
║  4. VALIDA que cada archivo tenga el contenido que dice tener      ║
║     (no solo que exista) antes de aceptarlo                       ║
║  5. Los copia a la carpeta xls/ del repositorio local            ║
║  6. Hace git add + commit + push automáticamente (todo o nada)   ║
║                                                                  ║
║  NOVEDADES v3.1 — motivadas por un incidente real (01/09/2026):   ║
║  el primer día de mes el portal del MEF respondió lento y el      ║
║  script terminó exportando 6 archivos con contenido cruzado       ║
║  (funcion.xls / proyecto.xls / rubro.xls idénticos entre sí y     ║
║  con datos de otro nivel del árbol; categoria.xls y fuente.xls    ║
║  sin pivotar; ranking.xls con el nivel nacional en vez de         ║
║  Lambayeque). Ningún archivo faltaba — el criterio "todo o        ║
║  nada" (6/6 descargados) no detecta esto porque valida            ║
║  EXISTENCIA, no CONTENIDO.                                        ║
║                                                                  ║
║  1. validar_descarga(): tras cada descarga, se relee el XLS y     ║
║     se detecta su TIPO real con la MISMA lógica que usa           ║
║     app.js → detectarTipo() en el dashboard. Si el tipo real no   ║
║     coincide con el tipo esperado (o falta el código MPCIX         ║
║     140101-301212 en los archivos que no son ranking), la         ║
║     descarga se descarta aunque el archivo exista en disco.       ║
║  2. Timeouts ampliados: NETWORKIDLE_TIMEOUT_MS 5000→15000 y        ║
║     ESPERA_VERIFICACION 18→25s — dan más margen en días de        ║
║     carga alta del servidor del MEF (ej. cierre de mes).          ║
║  3. Reintento a NIVEL DE ARCHIVO: si un archivo no pasa la         ║
║     validación de contenido, se repite el flujo COMPLETO para      ║
║     ese archivo (recarga de página desde cero incluida) hasta      ║
║     REINTENTOS_ARCHIVO veces, en vez de descartarlo directo.       ║
║                                                                  ║
║  NOVEDADES v3.2 — portadas de descargar_xls_mef_ingresos_        ║
║  chiclayo.py, que a Juan SÍ le funciona de forma consistente:      ║
║  4. slow_mo=200 al lanzar el navegador: agrega 200ms de pausa      ║
║     ANTES de cada acción de Playwright (clics, navegación, etc.)  ║
║     de forma automática. Esta es probablemente la causa real de    ║
║     por qué ingresos no sufre el problema de contenido cruzado —   ║
║     le da al UpdatePanel de ASP.NET tiempo de sobra entre          ║
║     acciones, en vez de depender solo de esperas puntuales.        ║
║  5. Backup del archivo anterior: antes de sobrescribir cada xls/   ║
║     se copia la versión previa a xls/_respaldo_anterior/, así un   ║
║     incidente de datos nunca deja el repositorio sin un archivo    ║
║     "bueno conocido" al que volver manualmente.                   ║
║  6. Detección de "nothing to commit" más robusta (3 variantes de   ║
║     texto de git en vez de 1) para no confundir "sin cambios"      ║
║     con un error real.                                             ║
║                                                                  ║
║  NOVEDAD v4.0 — motivada por tu reporte de que el script seguía   ║
║  eligiendo mal el cuadro o duplicando archivos incluso con el     ║
║  validador de contenido de v3.1/3.2 activo:                       ║
║  7. hash_archivo() + hashes_vistos: cada archivo se hashea (MD5)  ║
║     apenas se descarga, y se compara contra TODOS los demás       ║
║     archivos ya descargados en el mismo lote (no solo contra sí   ║
║     mismo). Si dos DIMENSIONES DISTINTAS (p.ej. rubro.xls y       ║
║     proyecto.xls) salen con el mismo hash, es matemáticamente     ║
║     imposible que ambas tablas exportadas sean correctas — se     ║
║     descarta y se reintenta el archivo completo, igual que        ║
║     cuando falla validar_descarga(). Este chequeo es MÁS fuerte   ║
║     que comparar tipos: cubre el caso límite donde el portal      ║
║     devuelve una tabla "vieja" que por coincidencia también       ║
║     pasaría la validación de tipo esperado.                       ║
║                                                                  ║
║  Se mantiene el criterio "todo o nada": solo se hace push si los  ║
║  6 archivos se descargaron, VALIDARON por contenido Y no          ║
║  quedaron duplicados entre sí.                                    ║
║                                                                  ║
║  REQUISITOS                                                       ║
║  pip install playwright                                           ║
║  playwright install chromium                                      ║
║                                                                  ║
║  USO                                                             ║
║  python descargar_xls_mef_egresos_chiclayo.py            ← visible║
║  python descargar_xls_mef_egresos_chiclayo.py --headless  ← oculto║
║  python descargar_xls_mef_egresos_chiclayo.py --nogh       ← sin push ║
║  python descargar_xls_mef_egresos_chiclayo.py --push       ← solo push║
║                                                                  ║
║  NUBE (v5.0, 02-dic-2026) — GitHub Actions + cron-job.org:        ║
║  python scripts/descargar_xls_mef_egresos_chiclayo.py            ║
║         --headless --sin-pausa                                    ║
║  · En la nube configura un usuario git "bot", NO crea respaldo    ║
║    local (el historial de Git es el respaldo) y, si el push es    ║
║    rechazado porque el repo avanzó, hace pull --rebase y reintenta.║
║  · Cualquier fallo termina con código 1 → la corrida queda en     ║
║    ROJO y GitHub avisa por correo.                                ║
╚══════════════════════════════════════════════════════════════════╝
"""

import os
import re
import sys
import shutil
import hashlib
import subprocess
import time
from datetime import datetime, timedelta, timezone
from pathlib import Path

# ── Instalación automática de Playwright si no está ──────────────
try:
    from playwright.sync_api import sync_playwright, TimeoutError as PWTimeout
except ImportError:
    print("Instalando Playwright...")
    subprocess.run([sys.executable, "-m", "pip", "install", "playwright"], check=True)
    subprocess.run([sys.executable, "-m", "playwright", "install", "chromium"], check=True)
    from playwright.sync_api import sync_playwright, TimeoutError as PWTimeout

# ══════════════════════════════════════════════════════════════════
# CONFIGURACIÓN — Ajusta solo esta sección
# ══════════════════════════════════════════════════════════════════

REPO_DIR = Path(__file__).resolve().parent.parent
# REPO_DIR = Path(r"C:\Users\TU_USUARIO\Desktop\mpcix-egresos")  # ← fallback manual

XLS_DIR = REPO_DIR / "xls"
TEMP_DIR = Path.home() / "Downloads" / "mpcix_egresos_temp"

PERU = timezone(timedelta(hours=-5))
EN_ACTIONS = os.environ.get("GITHUB_ACTIONS") == "true"   # True dentro de GitHub Actions
ANIO = 2026   # FIJO a proposito: se cambia a mano en enero, junto con el dashboard
COMMIT_MSG_BASE = "data: actualizacion diaria XLS egresos Chiclayo"  # Sin tildes — evita encoding corrupto en Windows

URL_BASE = "https://apps5.mineco.gob.pe/transparencia/Navegador/default.aspx"
FRAME_SELECTOR = "#frame0"

# Municipalidad Provincial de Chiclayo — pliego 140101, ejecutora 301212
# (confirmado con playwright codegen real, 09/2026)
CODIGO_MUNICIPALIDAD = "140101-301212: MUNICIPALIDAD"
CODIGO_MPCIX_CORTO = "140101-301212"

# ID fijo del botón "Departamento". A diferencia de los demás pasos,
# este botón NO expone un rol accesible con name="Departamento" en el
# portal MEF (confirmado con playwright codegen real) — get_by_role
# nunca lo encuentra, por eso se ubica por selector CSS/ID en vez de
# por rol+nombre.
BTN_DEPARTAMENTO_ID = "#ctl00_CPH1_BtnDepartamento"

# ── Parámetros del motor de reintentos (ajustables en un solo lugar) ──
INTENTOS_CLIC          = 3      # reintentos de clic, con escalada a doble clic desde el 2do
ESPERA_VERIFICACION    = 25     # 18s → 25s por intento de polling (más margen en días lentos)
PAUSA_ENTRE_ARCHIVOS   = 2      # segundos de respiro entre una descarga y la siguiente
NETWORKIDLE_TIMEOUT_MS = 15000  # 5000 → 15000 — el servidor del MEF puede tardar en el postback AJAX
REINTENTOS_ARCHIVO     = 2      # si un archivo no pasa la validación de CONTENIDO, se repite
                                 # el flujo completo (con recarga de página) hasta esta cantidad de veces
RONDAS_DESCARGA        = 3      # vueltas completas sobre los archivos que aun faltan (navegador nuevo en cada una)
PAUSA_ENTRE_RONDAS     = 60     # segundos de espera entre rondas
SLOW_MO_MS             = 200    # portado de descargar_xls_mef_ingresos_chiclayo.py — pausa de 200ms
                                 # ANTES de cada acción de Playwright. Es la diferencia principal entre
                                 # el script de ingresos (estable) y este (con incidentes intermitentes).

# Pasos comunes: TOTAL → Nivel de Gobierno → Gob.Loc./Mancom. → Departamento → Municipalidad
# Cada paso: (etiqueta_boton_o_None, texto_fila, selector_id_o_None).
# "Departamento" se ubica por ID fijo (ver BTN_DEPARTAMENTO_ID); el
# resto se ubica por rol de botón + nombre visible, como siempre.
PASOS_MPCIX = [
    ("Nivel de Gobierno", "M: GOBIERNOS LOCALES", None),
    ("Gob.Loc./Mancom.",  "M: MUNICIPALIDADES",   None),
    (None,                ": LAMBAYEQUE",          BTN_DEPARTAMENTO_ID),
    ("Municipalidad",     CODIGO_MUNICIPALIDAD,   None),
]

# ══════════════════════════════════════════════════════════════════
# PARÁMETROS DE CONSULTA MEF — cada archivo = una dimensión distinta
# ══════════════════════════════════════════════════════════════════

ARCHIVOS = [
    {"nombre": "categoria.xls", "dimension_btn": "Categoría Presupuestal", "descripcion": "Ejecución por Categoría Presupuestal"},
    {"nombre": "fuente.xls",    "dimension_btn": "Fuente",                 "descripcion": "Ejecución por Fuente de Financiamiento"},
    {"nombre": "funcion.xls",   "dimension_btn": "Función",                "descripcion": "Ejecución por Función del Gasto"},
    {"nombre": "proyecto.xls",  "dimension_btn": "Producto/Proyecto",      "descripcion": "Detalle de Proyectos de Inversión"},
    {"nombre": "rubro.xls",     "dimension_btn": "Rubro",                  "descripcion": "Ejecución por Rubro de Financiamiento"},
    {"nombre": "ranking.xls",   "descripcion": "Ranking de Municipalidades — Dpto. Lambayeque", "es_ranking": True},
]

# Tipo esperado por archivo — usado por el validador de contenido.
# Debe coincidir 1:1 con lo que app.js → detectarTipo() reconoce en
# el dashboard, para que nunca llegue a producción un archivo que el
# propio dashboard tampoco sabría clasificar.
TIPO_ESPERADO = {
    "categoria.xls": "categoria",
    "fuente.xls":    "fuente",
    "funcion.xls":   "funcion",
    "proyecto.xls":  "proyecto",
    "rubro.xls":     "rubro",
    "ranking.xls":   "ranking",
}

# ══════════════════════════════════════════════════════════════════
# LOGGING
# ══════════════════════════════════════════════════════════════════

def log(msg, tipo="INFO"):
    hora = datetime.now(PERU).strftime("%H:%M:%S")
    print(f"[{hora}] [{tipo}]  {msg}")


def avisar_si_anio_desfasado():
    """El año de consulta es FIJO a proposito (el cambio de año del dashboard se hace a mano).
    Si el calendario ya paso a otro año, lo deja escrito en el log de cada corrida."""
    hoy = datetime.now(PERU).year
    if int(ANIO) != hoy:
        print(f"[AVISO] El script consulta el año {ANIO} pero ya estamos en {hoy}. "
              f"Cuando el dashboard este listo para {hoy}, cambia ANIO en este script.")


# ══════════════════════════════════════════════════════════════════
# VALIDADOR DE CONTENIDO (v3.1)
# Puerto 1:1 de detectarTipo() en data/app.js — misma lógica que usa
# el dashboard para clasificar cada archivo al cargarlo. Si un XLS no
# pasa esta prueba aquí, tampoco la pasaría en el navegador: mejor
# detectarlo en el script que en producción.
# ══════════════════════════════════════════════════════════════════

def detectar_tipo(html: str):
    """Detecta el tipo real de un XLS del MEF a partir de su primera
    columna de la fila de encabezado (Rubro / Fuente / Función /
    Proyecto / Categoría / Municipalidad). Devuelve None si no
    reconoce ninguno."""
    filas = re.findall(r"<tr[^>]*>(.*?)</tr>", html, re.S)
    for fila in filas:
        celdas = re.findall(r"<t[dh][^>]*>(.*?)</t[dh]>", fila, re.S)
        if not celdas:
            continue
        d = re.sub(r"<[^>]+>", "", celdas[0]).replace("&nbsp;", "").strip()
        if re.match(r"^Rubro$", d, re.I):
            return "rubro"
        if re.match(r"^Fuente de Financiamiento", d, re.I):
            return "fuente"
        if re.match(r"^Funci", d, re.I):
            return "funcion"
        if re.match(r"^Proyecto$", d, re.I):
            return "proyecto"
        if re.match(r"^Categor", d, re.I):
            return "categoria"
        if re.match(r"^Municipalidad$", d, re.I):
            return "ranking"
    return None


def validar_descarga(nombre_archivo, ruta_temp):
    """
    Confirma que el archivo recién descargado tiene el contenido que
    su nombre promete — no solo que existe en disco. Este chequeo es
    lo que detiene un incidente como el del 01/09/2026, donde 6
    archivos se descargaron "bien" (sin excepciones) pero 4 de ellos
    tenían el contenido de OTRO nivel del árbol de drill-down por
    lentitud del servidor del MEF.

    Retorna (ok: bool, motivo: str).
    """
    tipo_esperado = TIPO_ESPERADO.get(nombre_archivo)

    try:
        contenido = ruta_temp.read_text(encoding="latin-1", errors="replace")
    except Exception as e:
        return False, f"no se pudo leer el archivo para validar ({e.__class__.__name__})"

    tipo_real = detectar_tipo(contenido)
    if tipo_real != tipo_esperado:
        return False, (f"tipo esperado '{tipo_esperado}' pero el contenido "
                        f"detectado es '{tipo_real}' (pivote no aplicado o "
                        f"nivel de drill-down equivocado)")

    # Los archivos con dimensión (todos menos ranking) deben contener
    # el código de MPCIX en algún punto de la tabla. Si no aparece,
    # lo más probable es que se haya exportado un nivel superior del
    # árbol (departamento o nacional) en vez del nivel Municipalidad.
    if tipo_esperado != "ranking" and CODIGO_MPCIX_CORTO not in contenido:
        return False, (f"no contiene el código MPCIX ({CODIGO_MPCIX_CORTO}) — "
                        f"probablemente se exportó el nivel equivocado del "
                        f"drill-down")

    return True, "OK"


def hash_archivo(ruta: Path) -> str:
    """
    MD5 del archivo recién descargado. Se calcula EN CALIENTE, apenas
    se guarda en TEMP_DIR (con el navegador aún abierto) — es la
    misma técnica que ya usas en descargar_xls_mef_egresos_lamb.py.

    Por qué hace falta ADEMÁS de validar_descarga(): validar_descarga
    solo puede fallar si el tipo detectado en la tabla no coincide con
    el esperado. Pero si el portal devuelve la tabla de una dimensión
    ANTERIOR que por coincidencia también pasa por "tipo esperado"
    (p.ej. el servidor devuelve un archivo de la iteración pasada tal
    cual, cacheado), el validador de tipo no lo detecta porque el tipo
    sí es el correcto — el CONTENIDO es el problema (viene repetido).
    El hash MD5 es la prueba final: si dos dimensiones DISTINTAS de
    ESTA ejecución producen el mismo archivo byte a byte, es
    matemáticamente imposible que ambas tablas sean legítimas.
    """
    h = hashlib.md5()
    with open(ruta, "rb") as fbin:
        for bloque in iter(lambda: fbin.read(8192), b""):
            h.update(bloque)
    return h.hexdigest()


# ══════════════════════════════════════════════════════════════════
# MOTOR DE CLICS ROBUSTO
# (mismo patrón validado en descargar_xls_mef_ingresos.py)
# ══════════════════════════════════════════════════════════════════

def fl(page):
    """Devuelve el frame_locator del iframe principal del portal MEF."""
    return page.frame_locator(FRAME_SELECTOR)


def clic_con_reintento(f, page, rol=None, nombre=None, selector=None, intentos=INTENTOS_CLIC,
                        verificar=None, exacto=True, espera_verificacion=ESPERA_VERIFICACION):
    """
    Hace clic con reintentos automáticos, escalando a DOBLE CLIC desde el
    2do intento. Usa POLLING (revisa cada 1s hasta `espera_verificacion`
    segundos) en vez de un solo chequeo temprano — así no confunde
    "el servidor está tardando" con "el clic no sirvió".

    Acepta DOS formas de ubicar el elemento:
    - rol + nombre: botón con rol accesible (la mayoría de los pasos).
    - selector: ID/CSS fijo, para botones sin rol accesible confiable
      (ej. "Departamento" en el portal MEF no expone name accesible).
    Si se pasa selector, se ignora rol/nombre para el click pero se
    conserva `nombre` solo para los mensajes de log.

    verificar: función sin argumentos que retorna True si el clic surtió
    efecto. Si no se pasa, solo se espera el postback y se asume éxito
    (usar con cuidado — ver nota en descargar_dimension sobre el pivote).
    """
    etiqueta_log = nombre or selector
    locator = f.locator(selector) if selector else f.get_by_role(rol, name=nombre, exact=exacto)
    for intento in range(intentos):
        try:
            if intento == 0:
                locator.click(timeout=10000)
            else:
                locator.click(timeout=10000)
                time.sleep(0.3)
                locator.click(timeout=10000)  # escalada a doble clic
        except Exception as e:
            log(f"'{etiqueta_log}' no fue accionable a tiempo ({e.__class__.__name__}), reintentando...", "WARN")
            time.sleep(2)
            continue

        try:
            page.wait_for_load_state("networkidle", timeout=NETWORKIDLE_TIMEOUT_MS)
        except Exception:
            pass

        if verificar is None:
            time.sleep(0.8)
            return

        for _ in range(espera_verificacion):
            try:
                if verificar():
                    return
            except Exception:
                pass
            time.sleep(1)

        log(f"[REINTENTO clic {intento + 1}/{intentos}] '{etiqueta_log}' no surtió efecto "
            f"tras {espera_verificacion}s, reintentando...", "WARN")

    raise RuntimeError(
        f"El clic en '{etiqueta_log}' no surtió efecto tras {intentos} intentos "
        f"(ni con doble clic, ni con {espera_verificacion}s de espera cada uno). "
        f"Revisar manualmente."
    )


def clic_fila_con_checkpoint(f, page, texto_fila, intentos=INTENTOS_CLIC,
                              espera_verificacion=ESPERA_VERIFICACION):
    """
    Clickea una fila del navegador de dimensiones y confirma que su radio
    (input:checked) quedó REALMENTE marcado antes de avanzar al siguiente
    paso. Hasta `intentos` intentos, escalando a doble clic desde el 2do.
    """
    for intento in range(intentos):
        if intento == 0:
            f.get_by_role("cell", name=texto_fila).click()
        else:
            f.get_by_role("cell", name=texto_fila).click()
            time.sleep(0.3)
            f.get_by_role("cell", name=texto_fila).click()

        try:
            page.wait_for_load_state("networkidle", timeout=NETWORKIDLE_TIMEOUT_MS)
        except Exception:
            pass
        time.sleep(1)

        for _ in range(espera_verificacion):
            try:
                fila = f.locator(f"tr:has-text('{texto_fila}')").first
                if fila.locator("input:checked").count() > 0:
                    return
            except Exception:
                pass
            time.sleep(1)

        log(f"[REINTENTO {intento + 1}/{intentos}] '{texto_fila}' no se marcó, "
            f"volviendo a clickear (doble clic)...", "WARN")

    raise RuntimeError(
        f"El nivel '{texto_fila}' no quedó marcado (radio) tras {intentos} intentos. "
        f"Revisar manualmente."
    )


def exportar_con_reintento(f, page, nombre_archivo, intentos=INTENTOS_CLIC):
    """
    Clic en 'Exportar' con reintentos y escalada a doble clic si el
    primer clic no dispara la descarga.
    """
    log(f"Exportando {nombre_archivo}...")
    for intento in range(intentos):
        try:
            with page.expect_download(timeout=120_000) as descarga_info:
                if intento == 0:
                    f.get_by_role("link", name="Exportar").click()
                else:
                    log(f"[REINTENTO Exportar {intento + 1}/{intentos}] no se disparó "
                        f"la descarga, reintentando con doble clic...", "WARN")
                    f.get_by_role("link", name="Exportar").click()
                    time.sleep(0.3)
                    f.get_by_role("link", name="Exportar").click()
            return descarga_info.value
        except PWTimeout:
            if intento == intentos - 1:
                raise RuntimeError(
                    f"El clic en 'Exportar' no disparó la descarga tras {intentos} intentos. "
                    f"Revisar manualmente."
                )
            time.sleep(2)
    return None


# ══════════════════════════════════════════════════════════════════
# FLUJOS DE NAVEGACIÓN (filtros comunes MPCIX / ranking)
# ══════════════════════════════════════════════════════════════════

def navegar_hasta_mpl(page):
    """
    TOTAL → Nivel de Gobierno → Gob.Loc./Mancom. → Departamento
    → Municipalidad (MPCIX 140101-301212), con reintento + checkpoint
    de fila en cada paso.
    """
    f = fl(page)
    clic_con_reintento(f, page, rol="cell", nombre="TOTAL", exacto=True)

    for etiqueta_boton, texto_fila, selector_id in PASOS_MPCIX:
        log(f"  {etiqueta_boton or selector_id} → {texto_fila}")
        clic_con_reintento(
            f, page, rol="button", nombre=etiqueta_boton, selector=selector_id,
            verificar=lambda tf=texto_fila: f.get_by_role("cell", name=tf).first.is_visible()
        )
        time.sleep(1)  # margen extra: el servidor del MEF a veces es lento
        clic_fila_con_checkpoint(f, page, texto_fila)

    time.sleep(1.5)


def navegar_hasta_departamento(page):
    """
    TOTAL → Nivel de Gobierno → Gob.Loc./Mancom. → Departamento
    (sin seleccionar municipalidad — usado para ranking.xls).
    """
    f = fl(page)
    clic_con_reintento(f, page, rol="cell", nombre="TOTAL", exacto=True)

    for etiqueta_boton, texto_fila, selector_id in PASOS_MPCIX[:3]:
        log(f"  {etiqueta_boton or selector_id} → {texto_fila}")
        clic_con_reintento(
            f, page, rol="button", nombre=etiqueta_boton, selector=selector_id,
            verificar=lambda tf=texto_fila: f.get_by_role("cell", name=tf).first.is_visible()
        )
        time.sleep(1)
        clic_fila_con_checkpoint(f, page, texto_fila)

    time.sleep(1)


def descargar_dimension(page, nombre_archivo, dimension_btn):
    """
    Flujo estándar: navegar hasta MPCIX → pivotar a la dimensión →
    exportar.

    NOTA v3.1: el clic de pivote (dimension_btn) sigue sin un
    `verificar` fuerte porque el texto del encabezado tras pivotar
    varía según el portal y no se ha confirmado aún con
    playwright codegen (pendiente). Mientras tanto, la validación de
    CONTENIDO (validar_descarga, en el orquestador) es la que
    realmente protege esta parte del flujo: si el pivote no surtió
    efecto, el archivo se descarta y se reintenta el archivo completo.
    """
    URL_INICIO = f"{URL_BASE}?y={ANIO}&ap=Proyecto"
    log(f"Cargando {URL_INICIO}")
    page.goto(URL_INICIO, wait_until="networkidle", timeout=120_000)
    time.sleep(4)

    navegar_hasta_mpl(page)

    f = fl(page)
    log(f"  Pivotando a '{dimension_btn}'")
    con_espera_postback(page, lambda: clic_con_reintento(f, page, rol="button", nombre=dimension_btn))
    time.sleep(1.5)
    esperar_fin_cargando(f)

    return exportar_con_reintento(f, page, nombre_archivo)


def esperar_fin_cargando(f, timeout_s=90):
    """
    (16-dic-2026, portado de mpjlo-egresos) El portal muestra "Cargando..." mientras
    arma la tabla. Tras un pivote pesado (p. ej. Producto/Proyecto con muchos proyectos)
    el POST responde rapido, pero la tabla tarda 5-10 s en pintarse; si se exporta en ese
    momento sale la tabla ANTERIOR (el sintoma: proyecto.xls = ranking).
    Aqui se espera a que el texto visible "Cargando..." desaparezca.
    Espera "blanda": si vence el tiempo, sigue y la validacion de contenido decide.
    """
    t0 = time.time()
    while time.time() - t0 < timeout_s:
        try:
            if "Cargando..." not in f.locator("body").inner_text(timeout=10_000):
                time.sleep(1)       # margen de repintado
                return True
        except Exception:
            pass
        time.sleep(1)
    print(f"  [AVISO] la tabla siguio 'Cargando...' {timeout_s}s; se continua igual")
    return False


# --------------------------------------------------------------------
# ESPERA DEL POSTBACK TRAS EL CLIC (v4 - 04-dic-2026)
# El portal del MEF a veces tarda 5-8 s (o mas) en responder al clic de un pivote. Con una espera
# fija (networkidle 5 s + 1.5 s) el script exportaba la tabla ANTERIOR: el sintoma era un archivo
# 'proyecto' identico a 'ranking'. Ahora se espera la RESPUESTA REAL del servidor (el POST del
# postback), tarde lo que tarde (hasta `timeout_ms`), y despues un margen para que se repinte.
# Es una espera "blanda": si no llega ninguna respuesta no falla por si sola; la validacion del
# CONTENIDO del archivo sigue siendo la red de seguridad.
# --------------------------------------------------------------------
def con_espera_postback(page, accion, host="mineco.gob.pe", timeout_ms=20000):
    t0 = time.time()
    try:
        with page.expect_response(
                lambda r: r.request.method == "POST" and host in r.url, timeout=timeout_ms):
            accion()
    except Exception as e:
        if "Timeout" not in e.__class__.__name__:
            raise                       # un fallo real del clic NO se esconde
        print(f"  [AVISO] el portal no respondio al clic en {timeout_ms // 1000}s; "
              f"se continua igual (la validacion del archivo decidira)")
        return False
    espera = time.time() - t0
    try:
        page.wait_for_load_state("networkidle", timeout=15000)
    except Exception:
        pass
    time.sleep(2)                       # margen de repintado de la tabla
    print(f"  -> el portal respondio a los {espera:.1f}s")
    return True


def descargar_ranking(page):
    """
    ranking.xls — baja hasta ': LAMBAYEQUE', clic en 'Municipalidad'
    SIN seleccionar ninguna fila → lista todas las municipalidades → Exportar.
    """
    URL_INICIO = f"{URL_BASE}?y={ANIO}&ap=Proyecto"
    log(f"Cargando {URL_INICIO}")
    page.goto(URL_INICIO, wait_until="networkidle", timeout=120_000)
    time.sleep(4)

    navegar_hasta_departamento(page)

    f = fl(page)
    log("  Botón 'Municipalidad' (sin seleccionar fila — agrupa todo el departamento)")
    con_espera_postback(page, lambda: clic_con_reintento(f, page, rol="button", nombre="Municipalidad"))
    time.sleep(1.5)

    return exportar_con_reintento(f, page, "ranking.xls")


# ══════════════════════════════════════════════════════════════════
# GIT: commit + push
# ══════════════════════════════════════════════════════════════════

def verificar_repo():
    if not REPO_DIR.exists():
        log(f"No se encontró el repositorio en: {REPO_DIR}", "ERROR")
        log("Ajusta la variable REPO_DIR en la configuración del script.", "ERROR")
        sys.exit(1)
    if not (REPO_DIR / ".git").exists():
        log(f"La carpeta {REPO_DIR} no es un repositorio git.", "ERROR")
        sys.exit(1)
    XLS_DIR.mkdir(parents=True, exist_ok=True)
    log(f"Repositorio OK: {REPO_DIR}", "OK")


def limpiar_temp():
    if TEMP_DIR.exists():
        shutil.rmtree(TEMP_DIR)
    TEMP_DIR.mkdir(parents=True, exist_ok=True)
    log(f"Carpeta temporal lista: {TEMP_DIR}")


def copiar_con_backup(ruta_temp, nombre):
    """
    Copia el archivo validado a xls/, respaldando primero la versión
    anterior en xls/_respaldo_anterior/ (portado de
    descargar_xls_mef_ingresos_chiclayo.py). Así, si algún día un
    archivo pasa la validación de contenido pero igual resulta tener
    un problema no previsto, siempre hay una versión "buena conocida"
    a la que volver manualmente sin depender del historial de git.
    """
    destino = XLS_DIR / nombre
    if destino.exists() and not EN_ACTIONS:   # en la nube el respaldo es el historial de Git
        respaldo_dir = XLS_DIR / "_respaldo_anterior"
        respaldo_dir.mkdir(exist_ok=True)
        shutil.copy2(destino, respaldo_dir / nombre)
    shutil.copy2(ruta_temp, destino)
    return destino


def _git(*args):
    return subprocess.run(["git", "-C", str(REPO_DIR), *args], capture_output=True,
                          text=True, encoding="utf-8", errors="replace")


def preparar_git_ci():
    """En GitHub Actions no hay usuario de git: se define uno para poder hacer commit."""
    if EN_ACTIONS:
        _git("config", "user.name", "mpcix-egresos-bot")
        _git("config", "user.email", "mpcix-egresos-bot@users.noreply.github.com")
        # Igual que Git en Windows: CRLF -> LF al commitear (evita archivos 100% modificados)
        _git("config", "core.autocrlf", "input")


def git_push(archivos_copiados):
    fecha_str = datetime.now(PERU).strftime("%d-%m-%Y")
    commit_msg = f"{COMMIT_MSG_BASE} - {fecha_str}"
    preparar_git_ci()

    # Variantes de texto que git usa para decir "no hay nada nuevo que commitear"
    PATRONES_SIN_CAMBIOS = (
        "nothing to commit",
        "nothing added to commit",
        "no changes added to commit",
    )

    for cmd in (["add", "xls/"], ["commit", "-m", commit_msg], ["push", "origin", "main"]):
        log(f"Ejecutando: git {' '.join(cmd[:2])}", "GIT")
        result = _git(*cmd)
        salida = (result.stderr or "") + (result.stdout or "")

        # Alguien (tu PC o la nube) subió algo mientras tanto: se integra y se reintenta UNA vez.
        if result.returncode != 0 and cmd[0] == "push" and any(
                t in salida for t in ("rejected", "fetch first", "non-fast-forward")):
            log("Push rechazado (el repo avanzó). Integro con pull --rebase y reintento...", "WARN")
            result = _git("pull", "--rebase", "origin", "main")
            if result.returncode == 0:
                result = _git("push", "origin", "main")
            salida = (result.stderr or "") + (result.stdout or "")

        if result.returncode != 0:
            if any(p in salida for p in PATRONES_SIN_CAMBIOS):
                log("No hay cambios nuevos que commitear (archivos idénticos).", "WARN")
                return
            log(f"Error git: {salida.strip()[:400]}", "ERROR")
            sys.exit(1)
        if result.stdout.strip():
            print(f"         {result.stdout.strip()}")

    log(f"Push exitoso — {len(archivos_copiados)} archivos actualizados", "OK")


def solo_git_push():
    archivos_xls = list(XLS_DIR.glob("*.xls"))
    if not archivos_xls:
        log("No hay archivos .xls en la carpeta xls/. Colócalos primero.", "ERROR")
        sys.exit(1)
    log(f"Encontrados {len(archivos_xls)} archivos en xls/ — haciendo push...", "GIT")
    git_push(archivos_xls)


# ══════════════════════════════════════════════════════════════════
# ORQUESTACIÓN DE DESCARGA (v3.1 — con validación + reintento por archivo)
# ══════════════════════════════════════════════════════════════════

def intentar_descarga_archivo(page, archivo, hashes_vistos):
    """
    Ejecuta el flujo completo de un archivo (navegación + pivote +
    exportar), lo VALIDA por contenido Y por hash MD5 contra los demás
    archivos ya descargados en ESTE mismo lote, y si falla cualquiera
    de las dos validaciones reintenta el flujo completo desde cero
    (incluye recarga real de la página) hasta REINTENTOS_ARCHIVO veces.

    hashes_vistos: dict {hash_md5: nombre_archivo} compartido entre
    todos los archivos del lote — así "proyecto.xls" puede detectar
    que salió idéntico a "rubro.xls" descargado dos pasos antes, no
    solo comparar contra su propia versión anterior.

    Retorna (ruta_temp, nombre) en éxito, o (None, motivo_error) si
    se agotaron los reintentos.
    """
    nombre      = archivo["nombre"]
    dimension   = archivo.get("dimension_btn")
    descripcion = archivo["descripcion"]
    es_ranking  = archivo.get("es_ranking", False)

    for intento_archivo in range(1, REINTENTOS_ARCHIVO + 1):
        log(f"{nombre} — {descripcion} (intento {intento_archivo}/{REINTENTOS_ARCHIVO})")
        try:
            if es_ranking:
                download = descargar_ranking(page)
            else:
                download = descargar_dimension(page, nombre, dimension)

            if download is None:
                log(f"No se obtuvo descarga para {nombre}", "ERROR")
                page.screenshot(path=str(TEMP_DIR / f"sin_descarga_{nombre}.png"))
                continue

            ruta_temp = TEMP_DIR / nombre
            download.save_as(str(ruta_temp))

            ok, motivo = validar_descarga(nombre, ruta_temp)
            if not ok:
                log(f"VALIDACIÓN FALLIDA para {nombre}: {motivo}", "ERROR")
                # Guarda evidencia del archivo con contenido incorrecto,
                # útil para diagnosticar con playwright codegen después.
                ruta_evidencia = TEMP_DIR / f"INVALIDO_{intento_archivo}_{nombre}"
                shutil.copy2(ruta_temp, ruta_evidencia)
                if intento_archivo < REINTENTOS_ARCHIVO:
                    log(f"Reintentando {nombre} desde cero (recarga de página)...", "WARN")
                    time.sleep(3)
                continue

            # ── Red de seguridad adicional: hash MD5 contra el lote ──
            # (portado de descargar_xls_mef_egresos_lamb.py). Se calcula
            # AQUÍ, con el archivo recién escrito y el navegador aún
            # abierto — es la prueba definitiva de que el pivote SÍ
            # cambió la tabla exportada, más allá de lo que diga el
            # tipo detectado por validar_descarga().
            h = hash_archivo(ruta_temp)
            if h in hashes_vistos:
                log(f"DUPLICADO: {nombre} salió IDÉNTICO (md5 {h[:8]}...) a "
                    f"'{hashes_vistos[h]}'. El pivote no registró aunque el "
                    f"tipo detectado haya parecido correcto.", "ERROR")
                ruta_evidencia = TEMP_DIR / f"DUPLICADO_{intento_archivo}_{nombre}"
                shutil.copy2(ruta_temp, ruta_evidencia)
                if intento_archivo < REINTENTOS_ARCHIVO:
                    log(f"Reintentando {nombre} desde cero (recarga de página)...", "WARN")
                    time.sleep(3)
                continue

            kb = ruta_temp.stat().st_size // 1024
            log(f"{nombre} descargado y VALIDADO OK ({kb} KB, md5 {h[:8]}...)", "OK")
            hashes_vistos[h] = nombre
            return ruta_temp, nombre

        except Exception as e:
            log(f"Error en {nombre}: {e}", "ERROR")
            try:
                page.screenshot(path=str(TEMP_DIR / f"err_{intento_archivo}_{nombre}.png"))
            except Exception:
                pass
            if intento_archivo < REINTENTOS_ARCHIVO:
                time.sleep(3)

    return None, f"agotados {REINTENTOS_ARCHIVO} intentos"


def descargar_archivos(headless=True, archivos=None, hashes_vistos=None):
    """
    Descarga los 6 archivos XLS, validando el CONTENIDO de cada uno
    (no solo su existencia), verificando que ninguno salga DUPLICADO
    respecto a otra dimensión del mismo lote (hash MD5), y reintentando
    a nivel de archivo completo cuando cualquiera de las dos
    validaciones falla. Aplica pausa entre archivos y no detiene el
    lote si uno falla definitivamente (se reporta y se sigue con el
    siguiente — el criterio "todo o nada" se aplica al final, en
    main(), sobre archivos VALIDADOS).

    Retorna lista de tuplas (nombre_archivo, ruta_temporal).
    """
    archivos = ARCHIVOS if archivos is None else archivos
    descargados = []
    if hashes_vistos is None:
        hashes_vistos = {}  # compartido entre TODOS los archivos del lote

    with sync_playwright() as p:
        log("Iniciando navegador Chromium...")
        browser = p.chromium.launch(
            headless=headless, downloads_path=str(TEMP_DIR), slow_mo=SLOW_MO_MS
        )
        context = browser.new_context(accept_downloads=True, viewport={"width": 1366, "height": 768})
        page = context.new_page()
        page.set_default_timeout(120_000)

        for i, archivo in enumerate(archivos, 1):
            log(f"[{i}/{len(archivos)}] Procesando {archivo['nombre']}")
            ruta_temp, resultado = intentar_descarga_archivo(page, archivo, hashes_vistos)

            if ruta_temp is None:
                log(f"{archivo['nombre']} descartado tras varios intentos ({resultado}).", "ERROR")
            else:
                descargados.append((resultado, ruta_temp))

            # Pausa entre archivos — respiro para el servidor del MEF
            time.sleep(PAUSA_ENTRE_ARCHIVOS)

        browser.close()

    return descargados


# ══════════════════════════════════════════════════════════════════
# FALLBACK: INSTRUCCIONES MANUALES SI EL PORTAL CAMBIA
# ══════════════════════════════════════════════════════════════════

def instrucciones_manuales():
    print(f"""
======================================================================
DESCARGA MANUAL - Pasos en Consulta Amigable MEF
======================================================================

URL: https://apps5.mineco.gob.pe/transparencia/Navegador/default.aspx

Para CADA archivo, configura asi:

  Archivo         | Agrupacion a seleccionar
  ----------------|--------------------------------
  categoria.xls   | Categoria Presupuestal
  fuente.xls      | Fuente de Financiamiento
  funcion.xls     | Funcion
  proyecto.xls    | Producto/Proyecto (detalle)
  rubro.xls       | Rubro
  ranking.xls     | Municipalidad (todo el departamento)

Filtros para categoria/fuente/funcion/proyecto/rubro:
  - Anio: {ANIO}
  - Incluye: Solo Proyectos (?ap=Proyecto en la URL)
  - Pliego: 140101 - MPCIX / Ejecutora: 301212

Filtros para ranking.xls:
  - Anio: {ANIO}
  - Incluye: Solo Proyectos
  - Departamento: Lambayeque (14)
  - (sin filtro de pliego/ejecutora)

Luego coloca los archivos en:
  {XLS_DIR}

Y ejecuta:
  python descargar_xls_mef_egresos_chiclayo.py --push
======================================================================
""")


# ══════════════════════════════════════════════════════════════════
# MAIN
# ══════════════════════════════════════════════════════════════════

def main():
    args = sys.argv[1:]
    headless = "--headless" in args     # por defecto ventana VISIBLE
    hacer_push = "--nogh" not in args   # --nogh → no hace git push
    solo_push = "--push" in args        # --push → solo hace push sin descargar

    print()
    print("======================================================")
    print("  MPCIX EGRESOS - Actualizacion diaria de datos")
    print(f"  {datetime.now(PERU).strftime('%Y-%m-%d %H:%M')} (hora Peru) | nube={EN_ACTIONS}")
    print("======================================================")
    print()

    verificar_repo()
    avisar_si_anio_desfasado()

    if solo_push:
        log("Modo --push: solo haciendo commit+push de xls/ existente")
        solo_git_push()
        return

    limpiar_temp()

    log(f"Modo: {'SILENCIOSO' if headless else 'VISIBLE'} | Push GitHub: {'SI' if hacer_push else 'NO'}")
    log(f"Anio consultado: {ANIO} | Solo Proyectos")
    log(f"Motor: reintentos_clic={INTENTOS_CLIC} | reintentos_archivo={REINTENTOS_ARCHIVO} | "
        f"polling={ESPERA_VERIFICACION}s | networkidle_timeout={NETWORKIDLE_TIMEOUT_MS}ms | "
        f"slow_mo={SLOW_MO_MS}ms | pausa entre archivos={PAUSA_ENTRE_ARCHIVOS}s")
    print()

    # Rondas: si faltan archivos tras los reintentos por archivo, se repite SOLO lo que falta con un
    # navegador NUEVO (sesion limpia del portal) despues de una pausa. Es lo que rescata los dias en
    # que el MEF responde mal a primera hora.
    descargados = []
    hashes_vistos = {}
    pendientes = list(ARCHIVOS)
    for ronda in range(1, RONDAS_DESCARGA + 1):
        if ronda > 1:
            log(f"RONDA {ronda}/{RONDAS_DESCARGA}: reintento de {[a['nombre'] for a in pendientes]} "
                f"con navegador NUEVO tras {PAUSA_ENTRE_RONDAS}s de espera", "WARN")
            time.sleep(PAUSA_ENTRE_RONDAS)
        descargados += descargar_archivos(headless=headless, archivos=pendientes, hashes_vistos=hashes_vistos)
        hechos = {d[0] for d in descargados}
        pendientes = [a for a in ARCHIVOS if a["nombre"] not in hechos]
        if not pendientes:
            break

    print()

    total_esperado = len(ARCHIVOS)
    nombres_descargados = [d[0] for d in descargados]
    faltantes = [a["nombre"] for a in ARCHIVOS if a["nombre"] not in nombres_descargados]

    if not descargados or faltantes:
        print()
        print("======================================================")
        log(f"Descargados y validados: {len(descargados)}/{total_esperado}", "WARN")
        if faltantes:
            log(f"Faltantes o invalidos: {', '.join(faltantes)}", "ERROR")
            log("Revisa los archivos INVALIDO_*.xls en la carpeta temporal "
                f"({TEMP_DIR}) para diagnosticar con playwright codegen.", "WARN")
        log("Push cancelado - se necesitan los 6 archivos completos y validos (todo o nada).", "ERROR")
        log("Vuelve a ejecutar el script para reintentar.", "ERROR")
        print("======================================================")
        print()
        instrucciones_manuales()
        sys.exit(1)

    log("6/6 archivos descargados y VALIDADOS correctamente.", "OK")
    print()
    log("Copiando archivos al repositorio (con backup del anterior)...")
    archivos_copiados = []
    for nombre, ruta_temp in descargados:
        destino = copiar_con_backup(ruta_temp, nombre)
        log(f"  {nombre} -> xls/{nombre} (respaldo previo en xls/_respaldo_anterior/)", "OK")
        archivos_copiados.append(destino)

    print()

    if hacer_push:
        log("6/6 archivos OK - subiendo a GitHub...", "GIT")
        git_push(archivos_copiados)
    else:
        log("Push omitido por --nogh. Para subir manualmente:", "WARN")
        log(f"  cd {REPO_DIR} && git add xls/ && git commit -m 'data: update' && git push")

    print()
    print("======================================================")
    log(f"Proceso completado - {len(archivos_copiados)}/6 archivos actualizados", "OK")
    log("Dashboard: https://jdrq.github.io/mpcix-egresos/", "OK")  # TODO: confirmar nombre real del repo
    print("======================================================")
    print()


if __name__ == "__main__":
    main()
