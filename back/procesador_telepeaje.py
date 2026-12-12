from datetime import date, datetime, time
from pathlib import Path

from openpyxl import load_workbook

from .modelos import Movimiento
from .utilidades import importe, normalizar, normalizar_tag


class ProcesadorTelepeaje:
    @staticmethod
    def extraer_movimientos(ruta: Path) -> list[Movimiento]:
        libro = load_workbook(ruta, data_only=True, read_only=True)
        try:
            for hoja in libro.worksheets:
                fila_encabezado = None
                columnas: dict[str, int] = {}
                for fila in hoja.iter_rows():
                    candidatas = {
                        normalizar(celda.value): celda.column
                        for celda in fila
                        if celda.value is not None
                    }
                    if (
                        {"DOMINIO", "ESTACION", "FECHA"}.issubset(candidatas)
                        and {"TAGN", "TAGNO", "TAGNUMERO", "TAG"}.intersection(
                            candidatas
                        )
                        and "IMPORTEFINAL" in candidatas
                    ):
                        fila_encabezado = fila[0].row
                        columnas = candidatas
                        break
                if fila_encabezado is None:
                    continue
                return ProcesadorTelepeaje._leer_filas(
                    hoja, fila_encabezado, columnas, ruta.stem
                )
            raise ValueError(
                "No se encontró una hoja con las columnas TAG Nº, DOMINIO, "
                "ESTACIÓN, FECHA e IMPORTE FINAL."
            )
        finally:
            libro.close()

    @staticmethod
    def _leer_filas(
        hoja,
        fila_encabezado: int,
        columnas: dict[str, int],
        nombre_archivo: str,
    ) -> list[Movimiento]:
        def columna(*nombres: str) -> int | None:
            return next(
                (columnas[nombre] for nombre in nombres if nombre in columnas),
                None,
            )

        indice_tag = columna("TAGN", "TAGNO", "TAGNUMERO", "TAG")
        indice_dominio = columna("DOMINIO")
        indice_estacion = columna("ESTACION")
        indice_fecha = columna("FECHA")
        indice_importe = columna("IMPORTEFINAL")
        if None in (
            indice_tag,
            indice_dominio,
            indice_estacion,
            indice_fecha,
            indice_importe,
        ):
            raise ValueError("Faltan columnas requeridas en el reporte de Telepeaje.")

        def valor(fila: int, nombre: str) -> object:
            indice = columna(nombre)
            return hoja.cell(fila, indice).value if indice is not None else None

        movimientos = []
        for fila in range(fila_encabezado + 1, hoja.max_row + 1):
            valores_fila = [
                hoja.cell(fila, indice).value
                for indice in range(1, hoja.max_column + 1)
            ]
            if not any(item is not None for item in valores_fila):
                continue

            tag = normalizar_tag(hoja.cell(fila, indice_tag).value)
            monto = importe(hoja.cell(fila, indice_importe).value)
            if not tag or monto is None:
                raise ValueError(
                    f"La fila {fila} tiene un TAG o IMPORTE FINAL inválido."
                )

            fecha_hora = ProcesadorTelepeaje._fecha_hora(
                hoja.cell(fila, indice_fecha).value, fila
            )
            contrato = valor(fila, "CONTRATO")
            dominio = str(hoja.cell(fila, indice_dominio).value or "").strip().upper()
            estacion = str(hoja.cell(fila, indice_estacion).value or "").strip()
            if not dominio or not estacion:
                raise ValueError(
                    f"La fila {fila} no contiene DOMINIO o ESTACIÓN."
                )

            detalles = []
            for encabezado, nombre in (
                ("TIPO", "TIPO"),
                ("TIPOTAG", "TIPO TAG"),
                ("CONCESION", "CONCESIÓN"),
                ("VIA", "VÍA"),
                ("ASCENDENTE", "ASCENDENTE"),
                ("ANTENA", "ANTENA"),
                ("IMPORTEORIGINAL", "IMPORTE ORIGINAL"),
                ("DESCUENTOAPLICADO", "DESCUENTO APLICADO"),
                ("DESCUENTOIMPORTE", "DESCUENTO IMPORTE"),
            ):
                dato = valor(fila, encabezado)
                if dato is not None:
                    detalles.append(f"{nombre}: {dato}")

            movimientos.append(
                Movimiento(
                    factura=str(contrato or nombre_archivo),
                    proveedor="TELEPEAJE",
                    tag=tag,
                    importe=monto,
                    descripcion="; ".join(detalles),
                    fecha_pase=fecha_hora.date(),
                    hora_pase=fecha_hora.time(),
                    ubicacion=estacion,
                    dominio=dominio,
                )
            )
        return movimientos

    @staticmethod
    def _fecha_hora(valor: object, fila: int) -> datetime:
        if isinstance(valor, datetime):
            return valor
        if isinstance(valor, date):
            return datetime.combine(valor, time.min)
        if isinstance(valor, str):
            try:
                return datetime.fromisoformat(valor.strip())
            except ValueError as exc:
                raise ValueError(
                    f"La fecha de la fila {fila} no tiene un formato reconocido."
                ) from exc
        raise ValueError(f"La fila {fila} no contiene una FECHA válida.")
