import os
import posixpath
import re
import tempfile
import xml.etree.ElementTree as ET
import zipfile
from decimal import Decimal
from pathlib import Path


_NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
_NS_DOCUMENT_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
_NS_PACKAGE_REL = "http://schemas.openxmlformats.org/package/2006/relationships"


def actualizar_cache_formulas(
    ruta_libro: Path,
    nombre_hoja: str,
    valores: dict[str, Decimal],
    formulas: dict[str, str],
) -> None:
    if not valores:
        return

    archivo_temporal: Path | None = None
    try:
        with zipfile.ZipFile(ruta_libro, "r") as origen:
            ruta_xml = _ruta_xml_hoja(origen, nombre_hoja)
            contenido_xml = origen.read(ruta_xml)
            for coordenada, valor in valores.items():
                contenido_xml = _actualizar_celda(
                    contenido_xml,
                    coordenada,
                    format(valor, "f"),
                    formulas.get(coordenada),
                )

            with tempfile.NamedTemporaryFile(
                prefix=f"{ruta_libro.stem}-",
                suffix=".xlsx",
                dir=ruta_libro.parent,
                delete=False,
            ) as temporal:
                archivo_temporal = Path(temporal.name)

            with zipfile.ZipFile(archivo_temporal, "w") as destino:
                for elemento in origen.infolist():
                    contenido = (
                        contenido_xml
                        if elemento.filename == ruta_xml
                        else origen.read(elemento.filename)
                    )
                    destino.writestr(elemento, contenido)

        os.replace(archivo_temporal, ruta_libro)
    finally:
        if archivo_temporal is not None and archivo_temporal.exists():
            archivo_temporal.unlink()


def _ruta_xml_hoja(archivo: zipfile.ZipFile, nombre_hoja: str) -> str:
    libro = ET.fromstring(archivo.read("xl/workbook.xml"))
    relaciones_libro = ET.fromstring(
        archivo.read("xl/_rels/workbook.xml.rels")
    )
    relacion_por_id = {
        relacion.attrib["Id"]: relacion.attrib["Target"]
        for relacion in relaciones_libro.findall(f"{{{_NS_PACKAGE_REL}}}Relationship")
    }

    for hoja in libro.findall(f".//{{{_NS_MAIN}}}sheet"):
        if hoja.attrib.get("name") != nombre_hoja:
            continue
        relacion_id = hoja.attrib[f"{{{_NS_DOCUMENT_REL}}}id"]
        destino = relacion_por_id[relacion_id]
        if destino.startswith("/"):
            return destino.lstrip("/")
        return posixpath.normpath(posixpath.join("xl", destino))

    raise ValueError(f"No se encontró la hoja '{nombre_hoja}' en el libro Excel.")


def _actualizar_celda(
    contenido_xml: bytes,
    coordenada: str,
    valor: str,
    formula: str | None,
) -> bytes:
    coordenada_xml = coordenada.encode("ascii")
    patron_celda = re.compile(
        rb"<c\b(?=[^>]*\br=\"" + re.escape(coordenada_xml) + rb"\")[^>]*>.*?</c>",
        re.DOTALL,
    )
    coincidencia = patron_celda.search(contenido_xml)
    if coincidencia is None:
        return contenido_xml

    celda = coincidencia.group()
    patron_formula = re.compile(rb"<f(?:\s[^>]*)?>(.*?)</f>", re.DOTALL)
    if formula is not None:
        celda, cantidad = patron_formula.subn(
            lambda match: match.group(0)[: match.start(1) - match.start(0)]
            + formula.encode("ascii")
            + match.group(0)[match.end(1) - match.start(0) :],
            celda,
            count=1,
        )
        if not cantidad:
            return contenido_xml
    elif not re.search(rb"<f(?:\s[^>]*)?>", celda):
        return contenido_xml

    elemento_valor = f"<v>{valor}</v>".encode("ascii")
    patron_valor = re.compile(
        rb"<v(?:\s[^>]*)?\s*/>|<v(?:\s[^>]*)?>.*?</v>",
        re.DOTALL,
    )
    celda, cantidad = patron_valor.subn(elemento_valor, celda, count=1)
    if not cantidad:
        celda = celda.replace(b"</c>", elemento_valor + b"</c>", 1)

    return (
        contenido_xml[: coincidencia.start()]
        + celda
        + contenido_xml[coincidencia.end() :]
    )
