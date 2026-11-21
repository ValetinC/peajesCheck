import argparse
import os
from io import BytesIO
from pathlib import Path
from tempfile import TemporaryDirectory
from urllib.parse import quote

from flask import Flask, jsonify, request, send_file, send_from_directory
from werkzeug.exceptions import RequestEntityTooLarge
from werkzeug.utils import secure_filename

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

    @app.get("/assets/<path:nombre>")
    def recurso_estatico(nombre: str):
        return send_from_directory(DIRECTORIO_PUBLICO / "assets", nombre)

    @app.post("/api/procesar")
    def procesar():
        plantilla = request.files.get("plantilla")
        pdfs = [
            archivo
            for archivo in request.files.getlist("pdfs")
            if archivo.filename
        ]
        if plantilla is None or not plantilla.filename:
            return jsonify(error="Selecciona el archivo Excel de plantilla."), 400
        if Path(plantilla.filename).suffix.casefold() != ".xlsx":
            return jsonify(error="La plantilla debe ser un archivo .xlsx."), 400
        if not pdfs:
            return jsonify(error="Selecciona al menos un archivo PDF."), 400

        with TemporaryDirectory(prefix="clasificador-peajes-web-") as temporal:
            carpeta_temporal = Path(temporal)
            carpeta_pdfs = carpeta_temporal / "facturas"
            carpeta_pdfs.mkdir()
            ruta_plantilla = carpeta_temporal / "plantilla.xlsx"
            plantilla.save(ruta_plantilla)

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

            ruta_salida = carpeta_temporal / nombre_salida_mes_actual()
            argumentos = argparse.Namespace(
                pdf_dir=str(carpeta_pdfs),
                plantilla=str(ruta_plantilla),
                salida=str(ruta_salida),
            )
            try:
                resultado = Main.ejecutar(argumentos)
            except SystemExit as exc:
                mensaje = exc.code if isinstance(exc.code, str) else "No se pudo generar el Excel."
                return jsonify(error=mensaje), 400
            except Exception as exc:
                app.logger.exception("Falló la generación del Excel desde la interfaz web.")
                return jsonify(error=f"No se pudo procesar la plantilla o las facturas: {exc}"), 500

            if resultado.movimientos_cargados == 0:
                detalles = "; ".join(
                    f"{archivo}: {mensaje}"
                    for archivo, mensaje in resultado.errores
                )
                return jsonify(
                    error="No se encontraron movimientos válidos en los PDF.",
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
