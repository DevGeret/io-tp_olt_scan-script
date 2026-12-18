import argparse
import base64
import os
import re
import threading
import tempfile
import time
import requests
import pymysql
import xlrd

from io import BytesIO
from pathlib import Path
from datetime import datetime, timedelta
from dotenv import load_dotenv, dotenv_values
from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter
from loguru import logger
from concurrent.futures import ThreadPoolExecutor, wait, FIRST_COMPLETED
from collections import defaultdict

WORKERS_DESCARGA = 5
WORKERS_RECUPERACION = 5
TIMEOUT_DESCARGA = 30
TIMEOUT_RECUPERACION = 120
DESTINATARIOS = ("gacevedo@geret.cl", "cpacheco@geret.cl")

if __name__ == "__main__":
    parser = argparse.ArgumentParser(
        description="Busca TPs OLT en una ventana de planificacion."
    )
    parser.add_argument(
        "--dias", type=int, default=0,
        help="Desplazamiento en dias de la ventana respecto de hoy (predeterminado: 0)."
    )
    argumentos = parser.parse_args()

load_dotenv()

PSG_URL = "http://portalpsg.gred.entelpcs.cl"
DOC_URL = "http://172.29.159.32/wo"
PSG_USER = os.environ["PSG_USER"]
PSG_PASSWORD = os.environ["PSG_PASSWORD"]

equipos = {
    linea.strip().upper()
    for linea in Path("equipos_olt.txt").read_text(
        encoding="utf-8-sig"
    ).splitlines()
    if linea.strip()
}

alternativas = "|".join(map(re.escape, sorted(equipos)))
patron_mysql = f"[[:<:]]({alternativas})[[:>:]]"
patron_python = re.compile(
    rf"(?<![A-Z0-9_])({alternativas})(?![A-Z0-9_])",
    re.IGNORECASE
)

QUERY_DIRECTA = """
SELECT DISTINCT
    p.ID,
    p.TITULO,
    p.DESCRIPCION,
    p.FECHA_INICIO,
    p.HORA_INICIO,
    p.RPN,
    i.DESCRIPCION AS Descripcion_Impacto,
    p.ESTADOS_ID,
    ep.NOMBRE AS ESTADO,
    td.TP_SOLIC,
    td.TP_AREA,
    td.ID_REGION,
    td.TP_TIPO,
    td.TP_CLASIF,
    td.TP_SUBELEMENTOS,
    p.FECHA_INICIO AS PLANIFICADO
FROM PLANNED p
INNER JOIN IMPACTO i ON p.IMPACTO_ID = i.ID
INNER JOIN ESTADOS_PLANNED ep ON p.ESTADOS_ID = ep.ID
INNER JOIN TP_DATA td ON p.ID = td.PLANNED_ID
WHERE (
    (p.FECHA_INICIO = %s
        AND p.HORA_INICIO >= '20:00:00')
    OR
    (p.FECHA_INICIO > %s AND p.FECHA_INICIO < %s)
    OR
    (p.FECHA_INICIO = %s
        AND p.HORA_INICIO < '20:00:00')
)
AND p.IMPACTO_ID <> 1
AND (
    COALESCE(p.TITULO, '') REGEXP %s
    OR COALESCE(p.DESCRIPCION, '') REGEXP %s
)
ORDER BY p.FECHA_INICIO, p.HORA_INICIO, p.ID
"""

QUERY = """
SELECT DISTINCT
    p.ID,
    p.TITULO,
    p.DESCRIPCION,
    p.FECHA_INICIO,
    p.HORA_INICIO,
    p.RPN,
    i.DESCRIPCION AS Descripcion_Impacto,
    p.ESTADOS_ID,
    ep.NOMBRE AS ESTADO,
    td.TP_SOLIC,
    td.TP_AREA,
    td.ID_REGION,
    td.TP_TIPO,
    td.TP_CLASIF,
    td.TP_SUBELEMENTOS,
    p.FECHA_INICIO AS PLANIFICADO,
    dp.ID AS ID_DOCUMENTO,
    dp.FILE_NAME,
    dp.STORE,
    dp.TP_TIPO AS TIPO_DOCUMENTO
FROM PLANNED p
INNER JOIN IMPACTO i ON p.IMPACTO_ID = i.ID
INNER JOIN ESTADOS_PLANNED ep ON p.ESTADOS_ID = ep.ID
INNER JOIN TP_DATA td ON p.ID = td.PLANNED_ID
INNER JOIN DOC_PLANNED dp ON p.ID = dp.PLANNED_ID
WHERE (
    (p.FECHA_INICIO = %s
        AND p.HORA_INICIO >= '20:00:00')
    OR
    (p.FECHA_INICIO > %s AND p.FECHA_INICIO < %s)
    OR
    (p.FECHA_INICIO = %s
        AND p.HORA_INICIO < '20:00:00')
)
AND p.IMPACTO_ID <> 1
AND dp.BORRADO IS NULL
AND LOWER(SUBSTRING_INDEX(dp.STORE, '.', -1))
    IN ('txt', 'xls', 'xlsx', 'xlsm')
AND NOT (
    COALESCE(p.TITULO, '') REGEXP %s
    OR COALESCE(p.DESCRIPCION, '') REGEXP %s
)
ORDER BY p.FECHA_INICIO, p.HORA_INICIO, p.ID
"""


def ejecutar_query(query, fecha_inicio, fecha_fin):
    conexion = pymysql.connect(
        host=os.environ["DB_HOST"],
        port=int(os.getenv("DB_PORT", 3306)),
        user=os.environ["DB_USER"],
        password=os.environ["DB_PASSWORD"],
        database=os.environ["DB_NAME"],
        cursorclass=pymysql.cursors.DictCursor,
        charset="utf8mb4"
    )

    try:
        with conexion.cursor() as cursor:
            cursor.execute(
                query,
                (fecha_inicio, fecha_inicio, fecha_fin, fecha_fin,
                 patron_mysql, patron_mysql)
            )
            return cursor.fetchall()
    finally:
        conexion.close()


COLUMNAS = [
    "ID",
    "TITULO",
    "DESCRIPCION",
    "FECHA_INICIO",
    "HORA_INICIO",
    "RPN",
    "Descripcion_Impacto",
    "ESTADOS_ID",
    "ESTADO",
    "TP_SOLIC",
    "TP_AREA",
    "ID_REGION",
    "TP_TIPO",
    "TP_CLASIF",
    "TP_SUBELEMENTOS",
    "PLANIFICADO",
    "DETECTADO_POR_DOCUMENTO"
]


def generar_excel(resultados, archivo):
    libro = Workbook()
    hoja = libro.active
    hoja.title = "TP OLT"

    hoja.append(COLUMNAS)

    registros = sorted(
        resultados,
        key=lambda r: (
            r["FECHA_INICIO"],
            r["HORA_INICIO"],
            r["ID"]
        )
    )

    for registro in registros:
        hoja.append([
            registro.get(columna)
            for columna in COLUMNAS
        ])

        # Evitar interpretar textos de PSG como formulas.
        for celda in hoja[hoja.max_row]:
            if isinstance(celda.value, str):
                celda.data_type = "s"

    for celda in hoja[1]:
        celda.font = Font(
            bold=True,
            color="FFFFFF"
        )
        celda.fill = PatternFill(
            fill_type="solid",
            fgColor="003366"
        )
        celda.alignment = Alignment(
            horizontal="center",
            vertical="center"
        )

    hoja.freeze_panes = "A2"
    hoja.auto_filter.ref = hoja.dimensions

    for indice, columna in enumerate(COLUMNAS, 1):
        ancho = max(
            len(columna),
            max(
                (
                    len(str(registro.get(columna) or ""))
                    for registro in registros
                ),
                default=0
            )
        )

        hoja.column_dimensions[
            get_column_letter(indice)
        ].width = min(ancho + 3, 60)

    for fila in range(2, hoja.max_row + 1):
        hoja.cell(fila, 4).number_format = "dd/mm/yyyy"
        hoja.cell(fila, 5).number_format = "hh:mm:ss"
        hoja.cell(fila, 16).number_format = "dd/mm/yyyy"

        celda = hoja.cell(fila, 17)

        if celda.value == "SI":
            celda.fill = PatternFill(
                fill_type="solid",
                fgColor="C6EFCE"
            )
            celda.font = Font(
                bold=True,
                color="006100"
            )

    temporal = None
    guardado = False
    try:
        with tempfile.NamedTemporaryFile(
            suffix=".xlsx", prefix=f".{archivo.stem}_", dir=archivo.parent,
            delete=False
        ) as fichero:
            temporal = Path(fichero.name)
        libro.save(temporal)
        guardado = True
        os.replace(temporal, archivo)
        logger.success(f"Excel generado: {archivo}")
        return True
    except OSError as error:
        logger.error(f"No se pudo actualizar el Excel {archivo}: {error}")
        if guardado:
            logger.warning(f"Resultados conservados en Excel temporal: {temporal}")
        return False
    finally:
        libro.close()
        if temporal is not None and not guardado:
            try:
                temporal.unlink(missing_ok=True)
            except OSError as error:
                logger.warning(f"No se pudo eliminar el Excel temporal {temporal}: {error}")

def login_psg(session):
    response = session.post(
        f"{PSG_URL}/login.php",
        data={
            "llave": "",
            "md5": "",
            "usuario": PSG_USER,
            "password": PSG_PASSWORD
        },
        timeout=60
    )
    response.raise_for_status()

    if "Supervision" not in session.cookies:
        raise RuntimeError("Error de autenticacion PSG")

    logger.success("Login PSG correcto")


cerrojo_estadisticas = threading.Lock()
estadisticas = defaultdict(int)


def contar(clave):
    with cerrojo_estadisticas:
        estadisticas[clave] += 1


def descargar_documento(session, tp, nombre):
    url = f"{DOC_URL}/{nombre}"
    for intento in range(2):
        response = session.get(url, timeout=TIMEOUT_DESCARGA)
        if response.status_code != 503 or intento == 1:
            break
        logger.warning(f"TP {tp} | {nombre} | HTTP 503; reintentando en 3 segundos")
        time.sleep(3)

    if response.status_code == 404:
        return None
    response.raise_for_status()
    if not response.content:
        raise RuntimeError("Documento vacio")
    if "text/html" in response.headers.get("Content-Type", "").lower():
        raise RuntimeError("Se recibio HTML en lugar del documento")
    return response.content


def recuperar_documento(session, tp, nombre):
    contenido = descargar_documento(session, tp, nombre)
    if contenido is not None:
        return contenido, False

    logger.info(f"TP {tp} | Recuperando {nombre}")
    timeout = False
    try:
        inicio = time.monotonic()
        try:
            recuperacion = session.post(
                f"{PSG_URL}/tp/get_doc/processData2.php",
                data={"doc": nombre, "usr": PSG_USER, "TP": str(tp)},
                timeout=TIMEOUT_RECUPERACION
            )
        finally:
            logger.info(
                f"TP {tp} | {nombre} | Duracion POST: "
                f"{time.monotonic() - inicio:.2f} s"
            )
    except requests.Timeout:
        timeout = True
        logger.warning(f"TP {tp} | {nombre} | Timeout de recuperacion; comprobando descarga")

    if not timeout:
        recuperacion.raise_for_status()
        if "Archivo recuperado exitosamente" not in recuperacion.text:
            raise RuntimeError("Error recuperando documento")

    contenido = descargar_documento(session, tp, nombre)
    if contenido is None:
        raise RuntimeError(
            "Documento no disponible tras " +
            ("timeout de recuperacion" if timeout else "recuperacion")
        )
    return contenido, True


def leer_documento(nombre, contenido):
    extension = Path(nombre).suffix.lower()

    if extension == ".txt":
        if contenido.startswith((b"\xff\xfe", b"\xfe\xff")):
            return contenido.decode("utf-16")

        try:
            return contenido.decode("utf-8-sig")
        except UnicodeDecodeError:
            return contenido.decode("latin-1")

    if extension in (".xlsx", ".xlsm") or (
        extension == ".xls" and contenido.startswith(b"PK\x03\x04")
    ):
        libro = load_workbook(
            BytesIO(contenido),
            read_only=True,
            data_only=True
        )
        try:
            return "\n".join(
                str(celda)
                for hoja in libro.worksheets
                for fila in hoja.iter_rows(values_only=True)
                for celda in fila
                if celda is not None
            )
        finally:
            libro.close()

    if extension == ".xls":
        libro = xlrd.open_workbook(file_contents=contenido)
        try:
            return "\n".join(
                str(celda)
                for hoja in libro.sheets()
                for fila in range(hoja.nrows)
                for celda in hoja.row_values(fila)
            )
        finally:
            libro.release_resources()

    raise ValueError(f"Formato no soportado: {extension}")



def revisar_documento(tp, registro, contenido):
    nombre = registro["STORE"]
    try:
        texto = leer_documento(nombre, contenido)
    except Exception as error:
        contar("no_leidos")
        logger.error(f"TP {tp} | {nombre} | Error de lectura: {error}")
        return None, False

    coincidencias = {match.upper() for match in patron_python.findall(texto)}
    if coincidencias:
        logger.success(f"TP {tp} | OLT: {sorted(coincidencias)}")
        return {
            clave: valor for clave, valor in registro.items()
            if clave not in ("ID_DOCUMENTO", "FILE_NAME", "STORE", "TIPO_DOCUMENTO")
        }, True
    return None, True


def procesar_tp(tp, documentos, cookies):
    pendientes = []
    incompleto = False
    with requests.Session() as session:
        session.cookies.update(cookies)
        for registro in documentos:
            nombre = registro["STORE"]
            try:
                contenido = descargar_documento(session, tp, nombre)
                if contenido is None:
                    pendientes.append(registro)
                    contar("requieren_recuperacion")
                    logger.info(f"TP {tp} | {nombre} | Requiere recuperacion")
                    continue
                contar("descargados_directamente")
                logger.info(f"TP {tp} | {nombre} | Descargado directamente")
                resultado, leido = revisar_documento(tp, registro, contenido)
                incompleto |= not leido
                if resultado:
                    return resultado, [], incompleto
            except Exception as error:
                incompleto = True
                logger.error(f"TP {tp} | {nombre} | Error de descarga: {error}")
    return None, pendientes, incompleto


def procesar_recuperacion(tp, registro, cookies, encontrado):
    if encontrado.is_set():
        return None, False
    nombre = registro["STORE"]
    try:
        with requests.Session() as session:
            session.cookies.update(cookies)
            contenido, recuperado = recuperar_documento(session, tp, nombre)
        if recuperado:
            contar("recuperaciones_exitosas")
            logger.info(f"TP {tp} | {nombre} | Recuperacion exitosa")
        else:
            contar("descargados_directamente")
            logger.info(f"TP {tp} | {nombre} | Disponible en comprobacion previa")
        resultado, leido = revisar_documento(tp, registro, contenido)
        if resultado:
            encontrado.set()
        return resultado, not leido
    except Exception as error:
        contar("recuperaciones_fallidas")
        logger.error(f"TP {tp} | {nombre} | Error de recuperacion: {error}")
        return None, True


def enviar_reporte(archivo):
    # Usa la configuracion compartida si existe; las variables del entorno prevalecen.
    ruta_graph = Path(os.getenv(
        "GRAPH_ENV_FILE", str(Path.home() / "crearTP2" / ".env")
    ))
    configuracion = dotenv_values(ruta_graph) if ruta_graph.is_file() else {}
    nombres = ("GRAPH_TENANT_ID", "GRAPH_CLIENT_ID", "GRAPH_CLIENT_SECRET",
               "GRAPH_USERNAME", "GRAPH_PASSWORD")
    valores = {nombre: os.getenv(nombre) or configuracion.get(nombre) for nombre in nombres}
    faltantes = [nombre for nombre, valor in valores.items() if not valor]
    if faltantes:
        raise RuntimeError("Falta configuracion Graph: " + ", ".join(faltantes))
    if valores["GRAPH_USERNAME"].casefold() != "gacevedo@geret.cl":
        raise RuntimeError("La cuenta Graph configurada no es el remitente esperado")

    try:
        respuesta = requests.post(
            f"https://login.microsoftonline.com/{valores['GRAPH_TENANT_ID']}/oauth2/token",
            data={
                "grant_type": "password", "client_id": valores["GRAPH_CLIENT_ID"],
                "client_secret": valores["GRAPH_CLIENT_SECRET"],
                "resource": "https://graph.microsoft.com", "scope": "https://graph.microsoft.com",
                "username": valores["GRAPH_USERNAME"], "password": valores["GRAPH_PASSWORD"],
            }, timeout=30
        )
        respuesta.raise_for_status()
        token = respuesta.json().get("access_token")
        if not token:
            raise RuntimeError("Graph no devolvio un token de acceso")
        respuesta = requests.post(
            f"https://graph.microsoft.com/v1.0/users/{valores['GRAPH_USERNAME']}/sendMail",
            headers={"Authorization": f"Bearer {token}"},
            json={"message": {
                "subject": f"Reporte TP OLT - {archivo.stem}",
                "body": {"contentType": "Text", "content": "Se adjunta el reporte TP OLT."},
                "toRecipients": [{"emailAddress": {"address": correo}}
                                 for correo in DESTINATARIOS],
                "attachments": [{
                    "@odata.type": "#microsoft.graph.fileAttachment", "name": archivo.name,
                    "contentType": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    "contentBytes": base64.b64encode(archivo.read_bytes()).decode("ascii"),
                }],
            }, "saveToSentItems": True}, timeout=30
        )
        respuesta.raise_for_status()
    except requests.RequestException as error:
        # No registrar respuestas, cabeceras ni contenido de las solicitudes.
        raise RuntimeError(f"Error de conexion o HTTP con Microsoft Graph ({type(error).__name__})") from None
    logger.success(f"Microsoft Graph acepto el correo para {', '.join(DESTINATARIOS)}")


def ejecutar_reporte(dias, directorio_temporal):
    inicio_total = time.monotonic()
    fecha_ejecucion = datetime.now()
    fecha_inicio = fecha_ejecucion.date() + timedelta(days=dias)
    viernes = fecha_inicio.weekday() == 4
    fecha_fin = fecha_inicio + timedelta(days=3 if viernes else 1)
    if viernes:
        logger.info("Ventana extendida de fin de semana (72 horas)")
    logger.info(
        f"Ventana de planificacion: {fecha_inicio} 20:00:00 "
        f"hasta {fecha_fin} 20:00:00 (limite exclusivo)"
    )
    with cerrojo_estadisticas:
        estadisticas.clear()
    if not equipos:
        raise ValueError("equipos_olt.txt esta vacio")

    logger.info(f"Equipos OLT cargados: {len(equipos)}")

    fecha = fecha_ejecucion.strftime("%Y%m%d_%H%M%S")

    archivo = directorio_temporal / (
        f"TP_OLT_{fecha_inicio:%Y%m%d}_{fecha}.xlsx"
    )

    resultados = {}

    # ==========================================
    # ETAPA 1: BUSQUEDA POR TITULO Y DESCRIPCION
    # ==========================================

    logger.info("Buscando TP por titulo y descripcion")

    directos = ejecutar_query(QUERY_DIRECTA, fecha_inicio, fecha_fin)

    for registro in directos:
        registro["DETECTADO_POR_DOCUMENTO"] = "NO"

        resultados.setdefault(
            registro["ID"],
            registro
        )

    cantidad_directos = len(resultados)

    logger.success(
        f"TP detectados por titulo o descripcion: "
        f"{cantidad_directos}"
    )

    # Generar Excel inicial antes de consultar PSG
    generar_excel(resultados.values(), archivo)

    # ==========================================
    # ETAPA 2: BUSQUEDA POR DOCUMENTOS
    # ==========================================

    logger.info("Buscando documentos de TP adicionales")

    documentos = ejecutar_query(QUERY, fecha_inicio, fecha_fin)

    logger.info(
        f"Documentos encontrados: {len(documentos)}"
    )

    grupos = defaultdict(list)
    vistos = set()

    for registro in documentos:

        # No revisar TP ya detectados
        if registro["ID"] in resultados:
            continue

        clave = (
            registro["ID"],
            registro["STORE"]
        )

        if clave not in vistos:
            vistos.add(clave)
            grupos[registro["ID"]].append(registro)

    logger.info(f"Documentos unicos: {len(vistos)}")
    logger.info(f"TP pendientes de revisar: {len(grupos)}")

    cantidad_documentos = 0
    sin_coincidencias = 0
    revisiones_incompletas = 0

    logger.info(
        f"Workers de descarga: {WORKERS_DESCARGA}; "
        f"workers de recuperacion: {WORKERS_RECUPERACION}; "
        f"timeout de recuperacion: {TIMEOUT_RECUPERACION} s"
    )
    if grupos:
        for docs in grupos.values():
            docs.sort(key=lambda r: Path(r["STORE"]).suffix.lower() != ".txt")

        with requests.Session() as session:
            login_psg(session)
            cookies = session.cookies.copy()

        # Solo el hilo principal modifica los resultados y el estado de cada TP.
        estados = {
            tp: {"pendientes": 0, "incompleto": False, "encontrado": threading.Event()}
            for tp in grupos
        }
        progreso_directo = 0
        progreso_final = 0
        with ThreadPoolExecutor(max_workers=WORKERS_DESCARGA) as descargas, \
             ThreadPoolExecutor(max_workers=WORKERS_RECUPERACION) as recuperaciones:
            tareas = {
                descargas.submit(procesar_tp, tp, docs, cookies): ("directa", tp)
                for tp, docs in grupos.items()
            }
            while tareas:
                terminadas, _ = wait(tareas, return_when=FIRST_COMPLETED)
                for tarea in terminadas:
                    etapa, tp = tareas.pop(tarea)
                    estado = estados[tp]
                    resultado = None
                    try:
                        if etapa == "directa":
                            resultado, pendientes, incompleto = tarea.result()
                            progreso_directo += 1
                            estado["incompleto"] |= incompleto
                            if resultado:
                                estado["encontrado"].set()
                            else:
                                estado["pendientes"] = len(pendientes)
                                for registro in pendientes:
                                    futuro = recuperaciones.submit(
                                        procesar_recuperacion, tp, registro, cookies,
                                        estado["encontrado"]
                                    )
                                    tareas[futuro] = ("recuperacion", tp)
                            logger.info(
                                f"Progreso directo: {progreso_directo}/{len(grupos)} TP; "
                                f"TP {tp}: {estado['pendientes']} documentos pendientes de recuperacion"
                            )
                        else:
                            resultado, incompleto = tarea.result()
                            estado["incompleto"] |= incompleto
                    except Exception as error:
                        estado["incompleto"] = True
                        if etapa == "directa":
                            progreso_directo += 1
                        logger.error(f"TP {tp} | Error inesperado en {etapa}: {error}")
                    if etapa == "recuperacion":
                        estado["pendientes"] -= 1

                    if resultado and tp not in resultados:
                        resultado["DETECTADO_POR_DOCUMENTO"] = "SI"
                        resultados[tp] = resultado
                        cantidad_documentos += 1
                        generar_excel(resultados.values(), archivo)

                    # Cada TP finaliza una vez, al concluir su ultima tarea.
                    if estado["pendientes"] == 0:
                        progreso_final += 1
                        if tp not in resultados:
                            if estado["incompleto"]:
                                revisiones_incompletas += 1
                            else:
                                sin_coincidencias += 1
                        logger.info(f"Progreso final: {progreso_final}/{len(grupos)} TP")

    # ==========================================
    # ETAPA 3: GENERAR REPORTE CONSOLIDADO
    # ==========================================

    reporte_actualizado = generar_excel(resultados.values(), archivo)

    logger.success("=" * 50)
    logger.success("RESUMEN FINAL")
    logger.success(
        f"TP detectados por titulo/descripcion: "
        f"{cantidad_directos}"
    )
    logger.success(
        f"TP detectados por documentos: "
        f"{cantidad_documentos}"
    )
    logger.success(
        f"Total TP encontrados: {len(resultados)}"
    )
    logger.info(f"Documentos descargados directamente: {estadisticas['descargados_directamente']}")
    logger.info(f"Documentos que requieren recuperacion: {estadisticas['requieren_recuperacion']}")
    logger.info(f"Recuperaciones exitosas: {estadisticas['recuperaciones_exitosas']}")
    logger.info(f"Recuperaciones fallidas: {estadisticas['recuperaciones_fallidas']}")
    logger.info(f"Documentos que no pudieron leerse: {estadisticas['no_leidos']}")
    logger.info(f"TP revisados completamente sin coincidencias: {sin_coincidencias}")
    logger.info(f"TP sin coincidencias con revision incompleta: {revisiones_incompletas}")
    logger.info(f"Tiempo total de ejecucion: {time.monotonic() - inicio_total:.2f} s")
    if reporte_actualizado:
        logger.success(f"Reporte: {archivo}")
    else:
        raise RuntimeError(f"No se pudo actualizar el reporte definitivo: {archivo}")
    logger.success("=" * 50)
    return archivo, len(resultados)


def main(dias=0):
    directorio = Path(tempfile.mkdtemp(prefix="tp_olt_"))
    try:
        archivo, total_tps = ejecutar_reporte(dias, directorio)
        if total_tps:
            enviar_reporte(archivo)
        else:
            logger.info("No se encontraron TP; no se enviara correo")
    except Exception:
        logger.error(f"No se completo el envio; archivos conservados en: {directorio}")
        raise
    archivo.unlink()
    try:
        directorio.rmdir()
    except OSError:
        logger.warning(f"Se conservan archivos adicionales en: {directorio}")


if __name__ == "__main__":
    logger.add("olt.log", rotation="10 MB", retention="30 days")
    main(argumentos.dias)
