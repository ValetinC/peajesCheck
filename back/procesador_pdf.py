import re
from pathlib import Path

import pdfplumber

from .configuracion import PROVEEDORES
from .modelos import Movimiento
from .utilidades import importe, normalizar, normalizar_tag


class ProcesadorPDF:
    def leer(self, ruta: Path) -> str:
        with pdfplumber.open(ruta) as pdf:
            return "\n".join(page.extract_text(layout=False) or "" for page in pdf.pages)

    def detectar_proveedor(self, texto: str, archivo: str) -> str:
        base = normalizar(texto[:2500] + " " + archivo)
        for clave, configuracion in PROVEEDORES.items():
            if normalizar(clave) in base or normalizar(configuracion[0]) in base:
                return configuracion[0]
        raise ValueError("No se pudo identificar el proveedor de la factura")

    @staticmethod
    def numero_factura(texto: str, archivo: str) -> str:
        patrones = (
            r"FACTURA\s+(?:N[°º]\s*)?([0-9]{3,5}[- ]?[0-9]{6,8})",
            r"\bA[- ]?([0-9]{4,5}[- ]?[0-9]{6,8})\b",
            r"\b([0-9]{4,5}-[0-9]{6,8})\b",
        )
        for patron in patrones:
            coincidencia = re.search(patron, texto, re.I)
            if coincidencia:
                return coincidencia.group(1).replace(" ", "")
        return Path(archivo).stem

    def extraer_movimientos(
        self, texto: str, proveedor: str, archivo: str
    ) -> list[Movimiento]:
        lineas = [
            re.sub(r"\s+", " ", linea).strip()
            for linea in texto.splitlines()
            if linea.strip()
        ]
        movimientos: list[Movimiento] = []
        factura = self.numero_factura(texto, archivo)

        if proveedor in ("CEAMSE", "DEL SOL"):
            tag_actual: str | None = None
            for linea in lineas:
                coincidencia_tag = re.search(r"\bSI\d{8,14}\b", linea, re.I)
                if coincidencia_tag:
                    tag_actual = normalizar_tag(coincidencia_tag.group())
                    continue
                patron_consumo = (
                    "TRANSACCIONES TELEPASE" if proveedor == "CEAMSE" else "PASADAS"
                )
                if tag_actual and re.search(patron_consumo, linea, re.I):
                    montos = re.findall(r"-?\d[\d.,]*[.,]\d{2}", linea)
                    if montos:
                        monto = importe(montos[-1])
                        if monto is not None and monto != 0:
                            movimientos.append(
                                Movimiento(factura, proveedor, tag_actual, monto, linea)
                            )
            return movimientos

        for linea in lineas:
            if not re.search(r"\bSI\d{8,14}", linea, re.I):
                patente = re.search(
                    r"\b(?:[A-Z]{2}\s?\d{3}\s?[A-Z]{2}|[A-Z]{3}\s?\d{3})\b",
                    linea.upper(),
                )
                if patente and re.search(
                    r"PEAJE|PASADAS|TELEPASE|TRANSACCIONES", linea, re.I
                ):
                    montos = re.findall(r"-?\d[\d.,]*[.,]\d{2}", linea)
                    if montos:
                        monto = importe(montos[-1])
                        if monto is not None:
                            dominio = re.sub(r"\s+", "", patente.group()).upper()
                            movimientos.append(
                                Movimiento(
                                    factura,
                                    proveedor,
                                    "PATENTE:" + dominio,
                                    monto,
                                    linea,
                                )
                            )
                continue

            if proveedor == "AUBASA":
                identificadores = list(
                    re.finditer(r"\bSI\d{10,12}\b", linea, re.I)
                )
                importes = list(re.finditer(r"-?\d[\d.,]*[.,]\d{2}", linea))
                for indice, identificador in enumerate(identificadores):
                    fin_columna = (
                        identificadores[indice + 1].start()
                        if indice + 1 < len(identificadores)
                        else len(linea)
                    )
                    importe_columna = next(
                        (
                            coincidencia
                            for coincidencia in importes
                            if identificador.end()
                            <= coincidencia.start()
                            < fin_columna
                        ),
                        None,
                    )
                    if importe_columna is None:
                        continue
                    monto = importe(importe_columna.group())
                    if monto is not None:
                        movimientos.append(
                            Movimiento(
                                factura,
                                proveedor,
                                normalizar_tag(identificador.group()),
                                monto,
                                linea,
                            )
                        )
                continue

            if proveedor == "DEL OESTE":
                identificadores = re.findall(r"SI\d{10}", linea, re.I)
            elif proveedor == "TELEPEAJE":
                identificadores = re.findall(r"SI\d{12}", linea, re.I)
            else:
                identificadores = re.findall(r"SI\d{10,12}", linea, re.I)
            if not identificadores:
                continue
            tag = normalizar_tag(identificadores[0])
            montos = re.findall(r"-?\d[\d.,]*[.,]\d{2}", linea)
            if montos:
                monto = importe(montos[-1])
                if monto is not None:
                    movimientos.append(
                        Movimiento(factura, proveedor, tag, monto, linea)
                    )
        return movimientos
