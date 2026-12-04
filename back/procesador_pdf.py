import re
from datetime import date, time
from decimal import Decimal, ROUND_FLOOR, ROUND_HALF_UP
from pathlib import Path

import pdfplumber

from .configuracion import PROVEEDORES
from .modelos import ImpuestosFactura, Movimiento
from .utilidades import importe, normalizar, normalizar_tag


class ProcesadorPDF:
    @staticmethod
    def _importes_resumen(lineas: list[str], inicio: int, fin: int) -> list[Decimal]:
        candidatos: list[list[Decimal]] = []
        for linea in lineas[inicio:fin]:
            tokens = re.findall(r"(?<![\w/])\d[\d.,]*[.,]\d{2}(?!\w)", linea)
            valores = [importe(token) for token in tokens]
            importes_validos = [valor for valor in valores if valor is not None]
            if importes_validos:
                candidatos.append(importes_validos)
        return max(candidatos, key=len, default=[])

    @classmethod
    def extraer_impuestos(
        cls, texto: str, proveedor: str, archivo: str
    ) -> ImpuestosFactura:
        lineas = [
            re.sub(r"\s+", " ", linea).strip()
            for linea in texto.splitlines()
            if linea.strip()
        ]
        lineas_normalizadas = [normalizar(linea) for linea in lineas]
        iva = None
        ingresos_brutos_buenos_aires = None
        ingresos_brutos_caba = None
        ingresos_brutos_sin_jurisdiccion = None

        if proveedor == "AUSA":
            encabezado = next(
                (
                    indice
                    for indice, linea in enumerate(lineas_normalizadas)
                    if linea.startswith("GRAVADONOGRAVADOIVARG212RG3337IIBBCEF")
                ),
                None,
            )
            if encabezado is not None:
                valores = cls._importes_resumen(
                    lineas, encabezado + 1, encabezado + 4
                )
                if len(valores) >= 6:
                    iva = valores[2]
                    ingresos_brutos_sin_jurisdiccion = valores[-2]

        elif proveedor == "AUBASA":
            encabezado = next(
                (
                    indice
                    for indice, linea in enumerate(lineas_normalizadas)
                    if "PERCEPCIONIIBB" in linea and "IVARG3337" in linea
                ),
                None,
            )
            if encabezado is not None:
                valores = cls._importes_resumen(
                    lineas, encabezado + 1, encabezado + 5
                )
                if len(valores) >= 6:
                    iva = valores[1]
                for linea in lineas[max(0, encabezado - 1) : encabezado + 5]:
                    impuesto_bsas = re.search(
                        r"\bBs\.?\s*As\.?\s+(\d[\d.,]*[.,]\d{2})",
                        linea,
                        re.I,
                    )
                    impuesto_caba = re.search(
                        r"\bCABA\s+(\d[\d.,]*[.,]\d{2})", linea, re.I
                    )
                    if impuesto_bsas:
                        ingresos_brutos_buenos_aires = importe(
                            impuesto_bsas.group(1)
                        )
                    if impuesto_caba and "%" not in linea:
                        ingresos_brutos_caba = importe(impuesto_caba.group(1))

        elif proveedor == "DEL OESTE":
            encabezado = next(
                (
                    indice
                    for indice, linea in enumerate(lineas_normalizadas)
                    if "PERCEPCIONIIBBPCIA" in linea
                    and "PERCEPCIONIBCABA" in linea
                ),
                None,
            )
            if encabezado is not None:
                valores = cls._importes_resumen(
                    lineas, encabezado + 1, encabezado + 4
                )
                if len(valores) >= 6:
                    iva = valores[1]
                    ingresos_brutos_buenos_aires = valores[3]
                    ingresos_brutos_caba = valores[4]

        elif proveedor == "DEL SOL":
            encabezado = next(
                (
                    indice
                    for indice, linea in enumerate(lineas_normalizadas)
                    if "PERCIBCABA" in linea and "PERCIBBSAS" in linea
                ),
                None,
            )
            if encabezado is not None:
                valores = cls._importes_resumen(
                    lineas, max(0, encabezado - 2), encabezado
                )
                if len(valores) >= 9:
                    ingresos_brutos_caba = valores[1]
                    iva = valores[3]
                    ingresos_brutos_buenos_aires = valores[6]

        elif proveedor == "CEAMSE":
            encabezado = next(
                (
                    indice
                    for indice, linea in enumerate(lineas_normalizadas)
                    if "SUBTOTALIMPUESTOS" in linea
                    and indice + 1 < len(lineas_normalizadas)
                    and "IBBSAS" in lineas_normalizadas[indice + 1]
                ),
                None,
            )
            if encabezado is not None:
                valores = cls._importes_resumen(
                    lineas, encabezado + 1, encabezado + 4
                )
                if len(valores) >= 8:
                    iva = valores[3]
                    ingresos_brutos_buenos_aires = valores[6]

        return ImpuestosFactura(
            factura=cls.numero_factura(texto, archivo),
            proveedor=proveedor,
            iva=iva,
            ingresos_brutos_buenos_aires=ingresos_brutos_buenos_aires,
            ingresos_brutos_caba=ingresos_brutos_caba,
            ingresos_brutos_sin_jurisdiccion=ingresos_brutos_sin_jurisdiccion,
        )

    @staticmethod
    def _datos_pase(linea: str) -> tuple[date | None, time | None, str | None, int | None]:
        fecha_pase = None
        hora_pase = None
        ubicacion = None
        cantidad_pasadas = None

        fecha_en_linea = re.search(
            r"(?<!\d)(\d{2}[/-]\d{2}[/-]\d{2,4}|\d{4}-\d{2}-\d{2})(?!\d)",
            linea,
        )
        if fecha_en_linea:
            valor_fecha = fecha_en_linea.group(1)
            separador = "-" if "-" in valor_fecha else "/"
            partes = valor_fecha.split(separador)
            if len(partes[0]) == 4:
                anio, mes, dia = map(int, partes)
            else:
                dia, mes, anio = map(int, partes)
                if anio < 100:
                    anio += 2000
            try:
                fecha_pase = date(anio, mes, dia)
            except ValueError:
                pass

        hora_en_linea = re.search(
            r"(?<!\d)([01]?\d|2[0-3]):([0-5]\d)(?::([0-5]\d))?(?!\d)",
            linea,
        )
        if hora_en_linea:
            hora, minuto, segundo = hora_en_linea.groups()
            hora_pase = time(int(hora), int(minuto), int(segundo or 0))

        cantidad = re.search(
            r"(?:^|\s)(\d+)\s+(?:PEAJE|PASADAS?)\b", linea, re.I
        )
        cantidad_al_inicio = re.match(
            r"\s*(\d+)\s+[A-ZÁÉÍÓÚÜÑ]", linea, re.I
        )
        marcador_pasadas = re.search(r"\b(?:PEAJE|PASADAS?)\b", linea, re.I)
        importe_antes_de_pasadas = (
            re.search(
                r"-?\d[\d.,]*[.,]\d{2}",
                linea[: marcador_pasadas.start()],
            )
            if marcador_pasadas
            else None
        )
        if (
            cantidad_al_inicio
            and marcador_pasadas
            and importe_antes_de_pasadas is None
        ):
            cantidad_pasadas = int(cantidad_al_inicio.group(1))
        elif cantidad:
            cantidad_pasadas = int(cantidad.group(1))
        elif cantidad_al_inicio:
            cantidad_pasadas = int(cantidad_al_inicio.group(1))

        ubicacion_en_linea = re.search(
            r"\bPEAJE\s+([A-Z0-9ÁÉÍÓÚÜÑ][A-Z0-9ÁÉÍÓÚÜÑ .'-]*?)"
            r"-\s*CAT(?:EGOR[IÍ]A)?\.?\s*(\d+)",
            linea.upper(),
        )
        if ubicacion_en_linea is None:
            ubicacion_en_linea = re.search(
                r"^\s*\d+\s+([A-Z0-9ÁÉÍÓÚÜÑ][A-Z0-9ÁÉÍÓÚÜÑ .'-]*?)"
                r"-\s*CAT(?:EGOR[IÍ]A)?\.?\s*(\d+)",
                linea.upper(),
            )
        if ubicacion_en_linea:
            candidato = ubicacion_en_linea.group(1).strip(" .-")
            candidato = re.sub(r"^PASADAS?\s+", "", candidato)
            candidato = candidato.strip(" .-")
            if candidato and normalizar(candidato) not in {
                "TELEPASE",
                "TELEPEAJE",
                "TRANSACCIONESTELEPASE",
            }:
                ubicacion = f"{candidato} (CAT.{ubicacion_en_linea.group(2)})"
        if ubicacion is None:
            ubicacion = ProcesadorPDF._extraer_ubicacion(linea)

        return fecha_pase, hora_pase, ubicacion, cantidad_pasadas

    @staticmethod
    def _extraer_ubicacion(linea: str) -> str | None:
        antes_del_tag = re.search(r"\bSI\d{8,14}\b", linea, re.I)
        texto = linea[: antes_del_tag.start()] if antes_del_tag else linea
        cantidad_con_descripcion = re.search(
            r"(?<![\d/])\d+\s+(?:PEAJE|PASADAS?)\b",
            texto,
            re.I,
        )
        if cantidad_con_descripcion:
            candidato = texto[cantidad_con_descripcion.end() :]
        else:
            inicio = re.search(
                r"(?<![\d/])\d+\s+(?=[A-ZÁÉÍÓÚÜÑ])", texto, re.I
            )
            if inicio:
                candidato = texto[inicio.end() :]
            else:
                marcador = re.search(r"\b(?:PEAJE|PASADAS?)\b", texto, re.I)
                if marcador is None:
                    return None
                candidato = texto[marcador.end() :]

        candidato = re.sub(
            r"^(?:(?:PEAJE|PASADAS?|TRANSACCIONES|TELEPASE|TELEPEAJE)"
            r"\b[\s:.-]*)+",
            "",
            candidato,
            flags=re.I,
        )
        importe_en_linea = re.search(r"-?\d[\d.,]*[.,]\d{2}", candidato)
        if importe_en_linea:
            candidato = candidato[: importe_en_linea.start()]
        categoria = re.search(
            r"[-\s]+CAT(?:EGOR[IÍ]A)?\.?\s*(\d+)\b",
            candidato,
            re.I,
        )
        if categoria:
            nombre = candidato[: categoria.start()].strip(" .-")
            if nombre:
                candidato = f"{nombre} (CAT.{categoria.group(1)})"

        candidato = re.sub(r"\s+", " ", candidato).strip(" \t:;,.|-")
        if (
            not candidato
            or normalizar(candidato)
            in {"TELEPASE", "TELEPEAJE", "TRANSACCIONESTELEPASE"}
            or re.fullmatch(
                r"CAT(?:EGORIA)?\s*\d+", normalizar(candidato)
            )
        ):
            return None
        return candidato.upper()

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
                Movimiento(
                    factura,
                    proveedor,
                    tag,
                    importe_tag,
                    descripcion,
                    es_pasada=False,
                )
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
            ubicacion_tag_actual: str | None = None
            for linea in lineas:
                coincidencia_tag = re.search(r"\bSI\d{8,14}\b", linea, re.I)
                if coincidencia_tag:
                    tag_actual = normalizar_tag(coincidencia_tag.group())
                    _, _, ubicacion_tag_actual, _ = self._datos_pase(linea)
                    continue
                patron_consumo = (
                    "TRANSACCIONES TELEPASE" if proveedor == "CEAMSE" else "PASADAS"
                )
                if tag_actual and re.search(patron_consumo, linea, re.I):
                    montos = re.findall(r"-?\d[\d.,]*[.,]\d{2}", linea)
                    if montos:
                        monto = importe(montos[-1])
                        if monto is not None and monto != 0:
                            fecha_pase, hora_pase, ubicacion, cantidad = (
                                self._datos_pase(linea)
                            )
                            ubicacion = ubicacion or ubicacion_tag_actual
                            movimientos.append(
                                Movimiento(
                                    factura,
                                    proveedor,
                                    tag_actual,
                                    monto,
                                    linea,
                                    fecha_pase,
                                    hora_pase,
                                    ubicacion,
                                    cantidad,
                                )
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
                            fecha_pase, hora_pase, ubicacion, cantidad = (
                                self._datos_pase(linea)
                            )
                            movimientos.append(
                                Movimiento(
                                    factura,
                                    proveedor,
                                    "PATENTE:" + dominio,
                                    monto,
                                    linea,
                                    fecha_pase,
                                    hora_pase,
                                    ubicacion,
                                    cantidad,
                                )
                            )
                continue

            if proveedor == "AUBASA":
                identificadores = list(
                    re.finditer(r"\bSI\d{10,12}\b", linea, re.I)
                )
                importes = list(re.finditer(r"-?\d[\d.,]*[.,]\d{2}", linea))
                inicio_segmento = 0
                for indice, identificador in enumerate(identificadores):
                    fin_columna = (
                        identificadores[indice + 1].start()
                        if indice + 1 < len(identificadores)
                        else len(linea)
                    )
                    segmento = linea[inicio_segmento : identificador.start()]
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
                        inicio_segmento = identificador.end()
                        continue
                    monto = importe(importe_columna.group())
                    if monto is not None:
                        fecha_pase, hora_pase, ubicacion, cantidad = (
                            self._datos_pase(segmento)
                        )
                        movimientos.append(
                            Movimiento(
                                factura,
                                proveedor,
                                normalizar_tag(identificador.group()),
                                monto,
                                linea,
                                fecha_pase,
                                hora_pase,
                                ubicacion,
                                cantidad,
                            )
                        )
                    inicio_segmento = identificador.end()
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
                    fecha_pase, hora_pase, ubicacion, cantidad = (
                        self._datos_pase(linea)
                    )
                    movimientos.append(
                        Movimiento(
                            factura,
                            proveedor,
                            tag,
                            monto,
                            linea,
                            fecha_pase,
                            hora_pase,
                            ubicacion,
                            cantidad,
                        )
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
