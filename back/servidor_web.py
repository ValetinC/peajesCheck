import argparse
import os
import json
from io import BytesIO
from pathlib import Path
from tempfile import TemporaryDirectory
from urllib.parse import quote

from flask import Flask, jsonify, request, send_file, send_from_directory
from openpyxl import load_workbook
from werkzeug.exceptions import RequestEntityTooLarge
from werkzeug.utils import secure_filename

from .configuracion import PLANTILLA_PREDETERMINADA
from .libro_excel import LibroExcel
from .main import Main
from .utilidades import nombre_salida_mes_actual


DIRECTORIO_PROYECTO = Path(__file__).resolve().parent.parent
DIRECTORIO_PUBLICO = DIRECTORIO_PROYECTO / "public"
EN_VERCEL = os.getenv("VERCEL") == "1"
TAMANO_MAXIMO_SOLICITUD = (
    4_500_000 if EN_VERCEL else 200 * 1024 * 1024
)
TIPO_EXCEL = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"


def crear_app() -> Flask:
    app = Flask(__name__, static_folder=None)
    app.config["MAX_CONTENT_LENGTH"] = TAMANO_MAXIMO_SOLICITUD

    @app.errorhandler(RequestEntityTooLarge)
    def solicitud_demasiado_grande(_error):
        limite = "4,5 MB" if EN_VERCEL else "200 MB"
        return (
            jsonify(error=f"Los archivos superan el límite de {limite}."),
            _error.code or 413,
        )

    @app.get("/")
    def inicio():
        return send_from_directory(DIRECTORIO_PUBLICO, "index.html")

    @app.get("/cuentas")
    def cuentas():
        return send_from_directory(DIRECTORIO_PUBLICO, "cuentas.html")

    @app.get("/assets/<path:nombre>")
    def recurso_estatico(nombre: str):
        return send_from_directory(DIRECTORIO_PUBLICO / "assets", nombre)

    @app.get("/api/cuentas")
    def listar_cuentas():
        libro = load_workbook(PLANTILLA_PREDETERMINADA, data_only=True)
        try:
            cuentas = LibroExcel.listar_cuentas(libro)
        finally:
            libro.close()
        return jsonify(cuentas=cuentas)

    @app.post("/api/cuentas")
    def validar_cuentas():
        datos = request.get_json(silent=True)
        cuentas = datos.get("cuentas") if isinstance(datos, dict) else None
        if not isinstance(cuentas, list):
            return jsonify(error="El cuerpo debe incluir una lista de cuentas."), 400
        campos = ("tarjeta", "tag", "dominio", "cuenta", "chofer", "observaciones")
        for indice, cuenta in enumerate(cuentas, start=1):
            if not isinstance(cuenta, dict):
                return jsonify(error=f"La cuenta {indice} no tiene un formato válido."), 400
            if not (cuenta.get("tag") or cuenta.get("tarjeta")):
                return jsonify(error=f"La cuenta {indice} debe tener tarjeta o TAG."), 400
            for campo in campos:
                if campo not in cuenta:
                    cuenta[campo] = None
        return jsonify(cuentas=cuentas)

    @app.post("/api/procesar")
    def procesar():
        pdfs = [
            archivo
            for archivo in request.files.getlist("pdfs")
            if archivo.filename
        ]
        telepeajes = [
            archivo
            for archivo in (
                request.files.getlist("telepeajes")
                + request.files.getlist("telepeaje")
            )
            if archivo.filename
        ]
        if not pdfs and not telepeajes:
            return jsonify(
                error="Selecciona al menos un PDF o un reporte Excel de Telepeaje."
            ), 400

        cuentas_json = request.form.get("cuentas")
        cuentas = None
        if cuentas_json:
            try:
                cuentas = json.loads(cuentas_json)
            except json.JSONDecodeError:
                return jsonify(error="Las cuentas recibidas desde la interfaz no son válidas."), 400
            if not isinstance(cuentas, list):
                return jsonify(error="Las cuentas recibidas desde la interfaz no son válidas."), 400
            for indice, cuenta in enumerate(cuentas, start=1):
                if not isinstance(cuenta, dict):
                    return jsonify(error=f"La cuenta {indice} no tiene un formato válido."), 400
                if not (cuenta.get("tag") or cuenta.get("tarjeta")):
                    return jsonify(error=f"La cuenta {indice} debe tener tarjeta o TAG."), 400

        with TemporaryDirectory(prefix="clasificador-peajes-web-") as temporal:
            carpeta_temporal = Path(temporal)
            carpeta_pdfs = carpeta_temporal / "facturas"
            carpeta_pdfs.mkdir()

            for archivo in pdfs:
                nombre = secure_filename(archivo.filename or "")
                if not nombre or Path(nombre).suffix.casefold() != ".pdf":
                    return jsonify(
                        error="Todos los archivos de facturas deben tener extensión .pdf."
                    ), 400
                encabezado = archivo.stream.read(1024)
                archivo.stream.seek(0)
                if b"%PDF-" not in encabezado:
                    return jsonify(
                        error=f"El archivo '{nombre}' no parece ser un PDF válido."
                    ), 400

                destino = carpeta_pdfs / nombre
                indice_duplicado = 2
                while destino.exists():
                    destino = carpeta_pdfs / (
                        f"{Path(nombre).stem}_{indice_duplicado}{Path(nombre).suffix}"
                    )
                    indice_duplicado += 1
                archivo.save(destino)

            rutas_telepeaje = []
            for telepeaje in telepeajes:
                nombre = secure_filename(telepeaje.filename or "")
                if not nombre or Path(nombre).suffix.casefold() != ".xlsx":
                    return jsonify(
                        error="El reporte de Telepeaje debe ser un archivo .xlsx."
                    ), 400
                encabezado = telepeaje.stream.read(4)
                telepeaje.stream.seek(0)
                if not encabezado.startswith(b"PK"):
                    return jsonify(
                        error=f"El archivo '{nombre}' no parece ser un Excel .xlsx válido."
                    ), 400
                ruta_telepeaje = carpeta_temporal / nombre
                indice_duplicado = 2
                while ruta_telepeaje.exists():
                    ruta_telepeaje = carpeta_temporal / (
                        f"{Path(nombre).stem}_{indice_duplicado}{Path(nombre).suffix}"
                    )
                    indice_duplicado += 1
                telepeaje.save(ruta_telepeaje)
                rutas_telepeaje.append(str(ruta_telepeaje))

            ruta_salida = carpeta_temporal / nombre_salida_mes_actual()
            argumentos = argparse.Namespace(
                pdf_dir=str(carpeta_pdfs),
                plantilla=str(PLANTILLA_PREDETERMINADA),
                salida=str(ruta_salida),
                telepeaje_xlsx=rutas_telepeaje or None,
                cuentas=cuentas,
            )
            try:
                resultado = Main.ejecutar(argumentos)
            except SystemExit as exc:
                mensaje = exc.code if isinstance(exc.code, str) else "No se pudo generar el Excel."
                return jsonify(error=mensaje), 400
            except Exception as exc:
                app.logger.exception("Falló la generación del Excel desde la interfaz web.")
                return (
                    jsonify(
                        error=(
                            "No se pudo procesar la plantilla incluida "
                            f"o las facturas: {exc}"
                        )
                    ),
                    500,
                )

            if resultado.movimientos_cargados == 0:
                detalles = "; ".join(
                    f"{archivo}: {mensaje}"
                    for archivo, mensaje in resultado.errores
                )
                return jsonify(
                    error=(
                        "No se encontraron movimientos válidos en los PDF ni "
                        "en el reporte Telepeaje."
                    ),
                    detalles=detalles,
                ), 422

            contenido = resultado.salida.read_bytes()

        resumen = (
            f"Movimientos cargados: {resultado.movimientos_cargados}; "
            f"sin dominio: {resultado.sin_dominio}; "
            f"PDF con incidencias: {len(resultado.errores)}."
        )
        if resultado.errores:
            primeras_incidencias = resultado.errores[:3]
            resumen += " " + " | ".join(
                f"{archivo}: {mensaje[:250]}"
                for archivo, mensaje in primeras_incidencias
            )
            if len(resultado.errores) > len(primeras_incidencias):
                resumen += f" | y {len(resultado.errores) - len(primeras_incidencias)} más."

        respuesta = send_file(
            BytesIO(contenido),
            mimetype=TIPO_EXCEL,
            as_attachment=True,
            download_name=nombre_salida_mes_actual(),
        )
        respuesta.headers["X-Processing-Info"] = quote(resumen, safe="")
        respuesta.headers["Access-Control-Expose-Headers"] = (
            "Content-Disposition, X-Processing-Info"
        )
        respuesta.cache_control.no_cache = True
        return respuesta

    return app


app = crear_app()
