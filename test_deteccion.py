"""Comprueba la deteccion documental con un caso conocido y datos locales."""
from datetime import date, timedelta
from io import BytesIO
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest.mock import patch
import os
import sys

# main.py lee el listado desde el directorio de trabajo.
os.chdir(Path(__file__).resolve().parent)
import main
from openpyxl import Workbook, load_workbook

TP = 2038812
DOCUMENTO = "wo_4442567_.txt"
OLT = "OLT-SIMONBOLIVARPCS-2"


def comprobar_contenido(nombre, contenido, esperado):
    texto = main.leer_documento(nombre, contenido)
    registro = {"ID": TP, "STORE": nombre}
    resultado, leido = main.revisar_documento(TP, registro, contenido)
    if not leido or bool(resultado) != esperado:
        raise AssertionError(f"Resultado inesperado para {nombre}")
    return texto, resultado


def casos_locales():
    def excel(texto):
        libro = Workbook()
        libro.active.append([texto])
        buffer = BytesIO()
        libro.save(buffer)
        libro.close()
        return buffer.getvalue()

    for extension, crear in (("txt", lambda texto: texto.encode("utf-8")),
                              ("xlsx", excel), ("xls", excel)):
        for positivo in (True, False):
            texto = f"Equipo: {OLT}" if positivo else "Sin equipos coincidentes"
            comprobar_contenido(f"prueba.{extension}", crear(texto), positivo)
            print(f"Prueba local {extension} {'positiva' if positivo else 'negativa'}: OK")


def comprobar_procesamiento(contenido):
    registro = {"ID": TP, "STORE": DOCUMENTO, "FECHA_INICIO": date(2026, 1, 1),
                "HORA_INICIO": timedelta(hours=20)}
    # El contenido real ya se obtuvo; esta sustitucion evita otra peticion HTTP.
    with patch.object(main, "descargar_documento", return_value=contenido):
        resultado, pendientes, incompleto = main.procesar_tp(TP, [registro], {})
    if not resultado or pendientes or incompleto:
        raise AssertionError("El procesamiento del TP no devolvio una coincidencia positiva")
    resultado["DETECTADO_POR_DOCUMENTO"] = "SI"
    with TemporaryDirectory() as directorio:
        archivo = Path(directorio) / "prueba.xlsx"
        if not main.generar_excel([resultado], archivo):
            raise AssertionError("No se pudo generar el Excel de prueba")
        libro = load_workbook(archivo, read_only=True, data_only=True)
        try:
            filas = list(libro.active.values)
            if list(filas[0]) != main.COLUMNAS or filas[1][0] != TP or filas[1][-1] != "SI":
                raise AssertionError("El TP no aparece correctamente en el Excel")
        finally:
            libro.close()
    print("Procesamiento del TP y Excel con DETECTADO_POR_DOCUMENTO = SI: OK")


def caso_real():
    print(f"Equipos cargados: {len(main.equipos)}")
    if OLT not in main.equipos:
        raise AssertionError(f"La OLT esperada no figura en equipos_olt.txt: {OLT}")
    print(f"OLT esperada presente: {OLT}")
    with main.requests.Session() as session:
        contenido = main.descargar_documento(session, TP, DOCUMENTO)
        if contenido is None:
            print("Documento no disponible directamente; se iniciara sesion para recuperarlo")
            main.login_psg(session)
            contenido, _ = main.recuperar_documento(session, TP, DOCUMENTO)
    texto = main.leer_documento(DOCUMENTO, contenido)
    resultado, leido = main.revisar_documento(TP, {"ID": TP, "STORE": DOCUMENTO}, contenido)
    coincidencias = sorted({coincidencia.upper() for coincidencia in main.patron_python.findall(texto)})
    print(f"Tamano descargado: {len(contenido)} bytes")
    print(f"Caracteres extraidos: {len(texto)}")
    print(f"OLT encontradas: {coincidencias}")
    if not leido or OLT not in coincidencias or not resultado:
        raise AssertionError("No se detecto la OLT esperada en el documento")
    comprobar_procesamiento(contenido)


def main_prueba():
    casos_locales()
    caso_real()


if __name__ == "__main__":
    try:
        main_prueba()
    except AssertionError as error:
        print(f"La prueba fallo: {error}", file=sys.stderr)
        sys.exit(1)
    except Exception as error:
        # No imprimir cuerpos HTTP ni datos de autenticacion.
        print(f"La prueba no se completo: {type(error).__name__}", file=sys.stderr)
        sys.exit(1)
