import re
from decimal import Decimal, ROUND_FLOOR, ROUND_HALF_UP
from pathlib import Path

import pdfplumber

from .configuracion import PROVEEDORES
from .modelos import Movimiento
from .utilidades import importe, normalizar, normalizar_tag


class ProcesadorPDF:
    @staticmethod
    def _conceptos_factura(
        linea: str, proveedor: str
    ) -> list[tuple[Decimal, str, bool]]:
        if proveedor == "AUSA":
            patron_concepto = r"\b(?:AJUSTE|BONIFICACI[ÓO]N)\b"
        elif proveedor == "AUBASA":
            patron_concepto = (
                r"\bGASTOS\s+ADMINISTRATIVOS\b|"
                r"\bBONIFICACI[ÓO]N\s+GS\.?\s+ADMINIST\.?"
            )
        else:
            return []

        conceptos = list(re.finditer(patron_concepto, linea, re.I))
        importes: list[tuple[Decimal, str, bool]] = []
        for indice, concepto in enumerate(conceptos):
            fin_concepto = (
                conceptos[indice + 1].start()
                if indice + 1 < len(conceptos)
                else len(linea)
            )
            texto_importe = re.search(
                r"(?<!\w)-?\d[\d.,]*[.,]\d{2}-?(?!\w)",
                linea[concepto.end() : fin_concepto],
            )
            if texto_importe is None:
                continue

            token = texto_importe.group()
            signo_negativo = token.endswith("-")
            monto = importe(token[:-1] if signo_negativo else token)
            if monto is not None:
                importes.append(
                    (
                        -monto if signo_negativo else monto,
                        linea,
                        "BONIFIC" in normalizar(concepto.group()),
                    )
                )
        return importes

    @staticmethod
    def _prorratear_importe(
        monto: Decimal, pesos: dict[str, Decimal]
    ) -> dict[str, Decimal]:
        peso_total = sum(pesos.values(), Decimal(0))
        if peso_total <= 0:
            raise ValueError(
                "No se pudieron asignar los conceptos de la factura: "
                "no hay consumos con importe positivo."
            )

        centavos = int(
            (abs(monto) * 100).to_integral_value(rounding=ROUND_HALF_UP)
        )
        importes_centavos: dict[str, int] = {}
        restos: list[tuple[Decimal, int, str]] = []
        for orden, (tag, peso) in enumerate(pesos.items()):
            exacto = Decimal(centavos) * peso / peso_total
            asignado = int(exacto.to_integral_value(rounding=ROUND_FLOOR))
            importes_centavos[tag] = asignado
            restos.append((exacto - asignado, orden, tag))

        centavos_restantes = centavos - sum(importes_centavos.values())
        for _, _, tag in sorted(restos, key=lambda resto: (-resto[0], resto[1]))[
            :centavos_restantes
        ]:
            importes_centavos[tag] += 1

        signo = -1 if monto < 0 else 1
        return {
            tag: Decimal(signo * valor) / 100
            for tag, valor in importes_centavos.items()
        }

    @classmethod
    def _asignar_conceptos(
        cls,
        movimientos: list[Movimiento],
        conceptos: list[tuple[Decimal, str, bool]],
        factura: str,
        proveedor: str,
    ) -> list[Movimiento]:
        movimientos_por_tag: dict[str, list[Movimiento]] = {}
        for movimiento in movimientos:
            if movimiento.importe > 0:
                movimientos_por_tag.setdefault(movimiento.tag, []).append(movimiento)

        pesos = {
            tag: sum(
                (movimiento.importe for movimiento in consumos),
                Decimal(0),
            )
            for tag, consumos in movimientos_por_tag.items()
        }
        if not pesos:
            raise ValueError(
                "No se pudieron asignar los conceptos de la factura: "
                "no hay consumos con importe positivo."
            )

        asignados: list[Movimiento] = []
        for monto, descripcion, es_bonificacion in conceptos:
            if proveedor == "AUSA" and es_bonificacion:
                monto = -abs(monto)
                tags_coincidentes = {
                    movimiento.tag
                    for consumos in movimientos_por_tag.values()
                    for movimiento in consumos
                    if movimiento.importe == abs(monto)
                }
            else:
                tags_coincidentes = set()

            if (
                proveedor == "AUSA"
                and es_bonificacion
                and len(tags_coincidentes) == 1
            ):
                tag = next(iter(tags_coincidentes))
                importes_por_tag = {tag: monto}
            else:
                importes_por_tag = cls._prorratear_importe(monto, pesos)

            asignados.extend(
                Movimiento(factura, proveedor, tag, importe_tag, descripcion)
                for tag, importe_tag in importes_por_tag.items()
                if importe_tag != 0
            )
        return asignados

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
        conceptos_factura: list[tuple[Decimal, str, bool]] = []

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
            if proveedor in ("AUSA", "AUBASA"):
                conceptos = self._conceptos_factura(linea, proveedor)
                conceptos_factura.extend(conceptos)
                if conceptos and not re.search(r"\bSI\d{8,14}\b", linea, re.I):
                    continue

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
        if proveedor in ("AUSA", "AUBASA") and conceptos_factura:
            movimientos.extend(
                self._asignar_conceptos(
                    movimientos,
                    conceptos_factura,
                    factura,
                    proveedor,
                )
            )
        return movimientos
