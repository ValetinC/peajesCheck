import re
from copy import copy
from datetime import date
from decimal import Decimal, InvalidOperation, ROUND_FLOOR, ROUND_HALF_UP
from pathlib import Path

from openpyxl.styles import Font, PatternFill
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.utils.cell import get_column_letter, range_boundaries

from .configuracion import COLUMNAS_PROVEEDOR, FILAS_ENCABEZADO, MESES
from .modelos import CuentaVehiculo, ImpuestosFactura, Movimiento
from .utilidades import normalizar, normalizar_tag


class LibroExcel:
    @staticmethod
    def _clave_factura(proveedor: str, factura: object) -> tuple[str, str]:
        return proveedor, str(factura or "").strip().casefold()

    @staticmethod
    def _distribuir_importe(
        importe: Decimal | None, movimientos: list[Movimiento]
    ) -> list[Decimal | None]:
        if importe is None:
            return [None] * len(movimientos)
        if not movimientos:
            return []

        pesos = [abs(movimiento.importe) for movimiento in movimientos]
        peso_total = sum(pesos, Decimal(0))
        if peso_total == 0:
            pesos = [Decimal(1)] * len(movimientos)
            peso_total = Decimal(len(movimientos))

        centavos = int(
            (abs(importe) * 100).to_integral_value(rounding=ROUND_HALF_UP)
        )
        centavos_por_fila = []
        restos = []
        for indice, peso in enumerate(pesos):
            exacto = Decimal(centavos) * peso / peso_total
            asignado = int(exacto.to_integral_value(rounding=ROUND_FLOOR))
            centavos_por_fila.append(asignado)
            restos.append((exacto - asignado, indice))

        restantes = centavos - sum(centavos_por_fila)
        for _, indice in sorted(restos, key=lambda resto: (-resto[0], resto[1]))[
            :restantes
        ]:
            centavos_por_fila[indice] += 1

        signo = -1 if importe < 0 else 1
        return [
            Decimal(signo * valor) / 100 for valor in centavos_por_fila
        ]

    @staticmethod
    def _calcular_importes_movimientos(
        movimientos: list[Movimiento],
        impuestos: list[ImpuestosFactura],
    ) -> list[tuple[Decimal, Decimal, Decimal | None, Decimal | None, Decimal]]:
        movimientos_por_factura: dict[tuple[str, str], list[int]] = {}
        for indice, movimiento in enumerate(movimientos):
            movimientos_por_factura.setdefault(
                LibroExcel._clave_factura(
                    movimiento.proveedor, movimiento.factura
                ),
                [],
            ).append(indice)

        impuestos_por_factura = {
            LibroExcel._clave_factura(impuesto.proveedor, impuesto.factura): impuesto
            for impuesto in impuestos
        }
        iibb_por_movimiento: list[Decimal | None] = [None] * len(movimientos)
        iva_por_movimiento: list[Decimal | None] = [None] * len(movimientos)
        for clave, indices in movimientos_por_factura.items():
            impuesto = impuestos_por_factura.get(clave)
            if impuesto is None:
                continue
            filas_factura = [movimientos[indice] for indice in indices]
            iibb_distribuido = LibroExcel._distribuir_importe(
                impuesto.ingresos_brutos_total, filas_factura
            )
            iva_distribuido = LibroExcel._distribuir_importe(
                impuesto.iva, filas_factura
            )
            for indice, iibb, iva in zip(
                indices, iibb_distribuido, iva_distribuido
            ):
                iibb_por_movimiento[indice] = iibb
                iva_por_movimiento[indice] = iva

        cef_por_movimiento: list[Decimal] = []
        netos_por_movimiento: list[Decimal] = []
        tasa_cef = Decimal("0.10")
        proveedores_con_cef = {"AUSA", "AUBASA", "DEL OESTE"}
        for movimiento in movimientos:
            cef = (
                (movimiento.importe * tasa_cef).quantize(
                    Decimal("0.01"), rounding=ROUND_HALF_UP
                )
                if movimiento.proveedor in proveedores_con_cef
                else Decimal(0)
            )
            cef_por_movimiento.append(cef)
            netos_por_movimiento.append(movimiento.importe + cef)

        resultado = []
        for indice, movimiento in enumerate(movimientos):
            cef = cef_por_movimiento[indice]
            importe_neto = netos_por_movimiento[indice]
            iibb = iibb_por_movimiento[indice]
            iva = iva_por_movimiento[indice]
            if movimiento.proveedor == "TELEPEAJE" and iva is None:
                iva = (importe_neto * Decimal("0.21")).quantize(
                    Decimal("0.01"), rounding=ROUND_HALF_UP
                )
            total = importe_neto + (iibb or Decimal(0)) + (iva or Decimal(0))
            resultado.append((cef, importe_neto, iibb, iva, total))
        return resultado

    @staticmethod
    def _columnas_encabezado(hoja, fila: int) -> dict[str, int]:
        return {
            normalizar(hoja.cell(fila, columna).value): columna
            for columna in range(1, hoja.max_column + 1)
            if hoja.cell(fila, columna).value is not None
        }

    @staticmethod
    def _columna_vehiculos(columnas: dict[str, int]) -> int | None:
        return columnas.get("VEHICULOS", columnas.get("VEHICULO"))

    @staticmethod
    def _aplicar_formato_monetario(
        hoja,
        fila: int,
        columnas: dict[str, int],
    ) -> None:
        columna_importe = columnas.get("IMPORTE")
        if columna_importe is None:
            return
        formato = hoja.cell(fila, columna_importe).number_format
        if formato in ("", "General", "@"):
            formato = "$#,##0.00"
        nombres_monetarios = (
            "AUSA",
            "AUBASA",
            "DELOESTE",
            "CEAMSE",
            "DELSOL",
            "CORREDORESVIALES",
            "DELASSIERRAS",
            "SANTAFE",
            "TELEPEAJE",
            "IMPORTE",
            "CEF",
            "IMPORTENETO",
            "IIBB",
            "IVA",
            "TOTAL",
        )
        for nombre in nombres_monetarios:
            columna = columnas.get(nombre)
            if columna is not None:
                hoja.cell(fila, columna).number_format = formato

    @staticmethod
    def _colorear_tag(
        hoja,
        fila: int,
        columna: int,
        tag: object,
        dominio: object,
        cuentas: dict[str, CuentaVehiculo],
    ) -> None:
        if normalizar_tag(tag) in cuentas:
            return
        dominios_registrados = {
            normalizar(cuenta.dominio)
            for cuenta in cuentas.values()
            if cuenta.dominio
        }
        registrado = bool(dominio) and normalizar(dominio) in dominios_registrados
        celda = hoja.cell(fila, columna)
        celda.fill = PatternFill(
            fill_type="solid",
            fgColor="FFEB9C" if registrado else "FFC7CE",
        )
        celda.font = Font(
            color="9C6500" if registrado else "9C0006",
            bold=True,
        )

    @staticmethod
    def _actualizar_resumen_planilla(
        hoja,
        movimientos: list[Movimiento],
        cuentas: dict[str, CuentaVehiculo],
        mapa_vehiculos: dict[str, str],
        impuestos: list[ImpuestosFactura],
        fila_encabezado: int,
        columnas: dict[str, int],
    ) -> dict[str, object]:
        columnas_requeridas = {
            "TAGNUMERO",
            "IMPORTE",
            "CEF",
            "IMPORTENETO",
            "IIBB",
            "IVA",
            "TOTAL",
            "DOMINIO",
            "CENTRODECOSTO",
            "OBSERVACIONES",
        }
        if not columnas_requeridas.issubset(columnas):
            raise ValueError(
                "La hoja 'RESUMEN CUENTAS' no contiene todas las columnas "
                "esperadas por la plantilla."
            )

        importes = LibroExcel._calcular_importes_movimientos(movimientos, impuestos)
        por_tag: dict[str, list[int]] = {}
        for indice, movimiento in enumerate(movimientos):
            clave_tag = normalizar_tag(movimiento.tag) or movimiento.tag.strip()
            if clave_tag:
                por_tag.setdefault(clave_tag, []).append(indice)

        primera_fila = fila_encabezado + 1
        for fila in range(primera_fila, hoja.max_row + 1):
            for columna in columnas.values():
                celda = hoja.cell(fila, columna)
                if celda.data_type != "f":
                    celda.value = None

        claves: dict[str, object] = {}
        filas_totales = {
            "IMPORTE": "IMPORTE",
            "CEF": "CEF",
            "IMPORTENETO": "IMPORTENETO",
            "IIBB": "IIBB",
            "IVA": "IVA",
            "TOTAL": "TOTAL",
        }
        for fila in range(3, 9):
            nombre = normalizar(hoja.cell(fila, 1).value)
            nombre_columna = filas_totales.get(nombre)
            columna = columnas.get(nombre_columna) if nombre_columna else None
            if columna is not None:
                letra = get_column_letter(columna)
                hoja.cell(fila, 2).value = (
                    f"=SUBTOTAL(9,${letra}$20:${letra}$1048576)"
                )

        for desplazamiento, (tag, indices) in enumerate(por_tag.items()):
            fila = primera_fila + desplazamiento
            movimientos_tag = [movimientos[indice] for indice in indices]
            cuenta = cuentas.get(normalizar_tag(tag))
            importe_total = sum(
                (movimiento.importe for movimiento in movimientos_tag),
                Decimal(0),
            )
            cef_total = sum((importes[indice][0] for indice in indices), Decimal(0))
            neto_total = sum((importes[indice][1] for indice in indices), Decimal(0))
            iibb_valores = [importes[indice][2] for indice in indices]
            iva_valores = [importes[indice][3] for indice in indices]
            iibb_identificados = [
                valor for valor in iibb_valores if valor is not None
            ]
            iibb_total = (
                sum(iibb_identificados, Decimal(0))
                if iibb_identificados
                else None
            )
            iva_total = (
                sum((valor for valor in iva_valores if valor is not None), Decimal(0))
                if all(valor is not None for valor in iva_valores)
                else None
            )
            total = sum((importes[indice][4] for indice in indices), Decimal(0))
            observaciones = []
            observacion_cuenta = (
                cuenta.observaciones
                if cuenta is not None and cuenta.observaciones
                else None
            )
            if iibb_total is None:
                observaciones.append("IIBB no identificado en la factura.")
            elif len(iibb_identificados) < len(iibb_valores):
                observaciones.append(
                    "IIBB parcial; no identificado en todas las facturas."
                )
            if iva_total is None:
                observaciones.append("IVA no identificado en la factura.")

            valores: dict[str, object] = {
                "TAGNUMERO": tag,
                "IMPORTE": importe_total,
                "CEF": cef_total,
                "IMPORTENETO": neto_total,
                "IIBB": iibb_total,
                "IVA": iva_total,
                "TOTAL": total,
                "DOMINIO": (
                    cuenta.dominio
                    if cuenta is not None and cuenta.dominio
                    else next(
                        (
                            movimiento.dominio
                            for movimiento in movimientos_tag
                            if movimiento.dominio
                        ),
                        None,
                    )
                    or mapa_vehiculos.get(normalizar_tag(tag))
                ),
                "CENTRODECOSTO": cuenta.cuenta if cuenta is not None else None,
                "OBSERVACIONES": "; ".join(observaciones) or None,
            }
            for nombre, valor in valores.items():
                hoja.cell(fila, columnas[nombre]).value = valor
            LibroExcel._colorear_tag(
                hoja,
                fila,
                columnas["TAGNUMERO"],
                valores["TAGNUMERO"],
                valores["DOMINIO"],
                cuentas,
            )
            lugares = (
                "AUSA",
                "AUBASA",
                "DELOESTE",
                "CEAMSE",
                "DELSOL",
                "CORREDORESVIALES",
                "DELASSIERRAS",
                "SANTAFE",
                "TELEPEAJE",
            )
            for lugar in lugares:
                columna_lugar = columnas.get(lugar)
                if columna_lugar is None:
                    continue
                total_lugar = sum(
                    (
                        importes[indice][1]
                        for indice in indices
                        if normalizar(movimientos[indice].proveedor) == lugar
                    ),
                    Decimal(0),
                )
                hoja.cell(fila, columna_lugar).value = total_lugar
            columna_vehiculos = LibroExcel._columna_vehiculos(columnas)
            if columna_vehiculos is not None:
                hoja.cell(fila, columna_vehiculos).value = observacion_cuenta
            LibroExcel._aplicar_formato_monetario(hoja, fila, columnas)
            claves[tag] = (
                cuenta.tarjeta
                if cuenta is not None and cuenta.tarjeta is not None
                else tag
            )
        return claves

    @staticmethod
    def preparar_filas_impuestos(libro) -> None:
        hojas_proveedor = [
            hoja
            for hoja in libro.worksheets
            if not normalizar(hoja.title).startswith(
                ("RESUMENCUENTAS", "AMERICANEXPRESS")
            )
            and normalizar(hoja.cell(14, 2).value) == "TOTAL"
        ]
        hojas_resumen = [
            hoja
            for hoja in libro.worksheets
            if normalizar(hoja.title).startswith(
                ("RESUMENCUENTAS", "AMERICANEXPRESS")
            )
            and normalizar(hoja.cell(14, 2).value) == "TOTAL"
        ]
        for hoja in hojas_proveedor:
            hoja.cell(9, 2).value = "IVA SEGUN FACTURA"
            hoja.cell(10, 2).value = "INGRESOS BRUTOS"

        for hoja in hojas_resumen:
            hoja.cell(9, 2).value = "IVA SEGUN FACTURA"
            hoja.cell(10, 2).value = "INGRESOS BRUTOS"

    @staticmethod
    def cargar_impuestos(libro, impuestos: list[ImpuestosFactura]) -> None:
        columnas_por_hoja: dict[str, dict[str, int]] = {}
        filas_impuesto = {
            "iva": 9,
            "ingresos_brutos_total": 10,
        }
        filas_registros = []

        for impuesto in impuestos:
            if impuesto.proveedor not in libro.sheetnames:
                continue
            hoja = libro[impuesto.proveedor]
            fila_mes = next(
                (
                    fila
                    for fila in range(1, min(10, hoja.max_row) + 1)
                    if normalizar(hoja.cell(fila, 2).value).startswith("MES")
                ),
                None,
            )
            if fila_mes is not None:
                columna = LibroExcel.registrar_factura_mes(
                    hoja,
                    impuesto.factura,
                    columnas_por_hoja.setdefault(impuesto.proveedor, {}),
                )
                for atributo, fila in filas_impuesto.items():
                    hoja.cell(fila, columna).value = getattr(impuesto, atributo)

            campos_no_identificados = list(impuesto.campos_no_identificados)
            if impuesto.ingresos_brutos_sin_jurisdiccion is not None:
                campos_no_identificados.append(
                    "IIBB informado sin jurisdicción identificable"
                )
            filas_registros.append(
                (
                    impuesto.proveedor,
                    impuesto.factura,
                    impuesto.iva,
                    impuesto.ingresos_brutos_total,
                    impuesto.ingresos_brutos_sin_jurisdiccion,
                    "; ".join(campos_no_identificados),
                )
            )

        LibroExcel._escribir_hoja_registros(
            libro,
            "IMPUESTOS POR FACTURA",
            (
                "PROVEEDOR",
                "FACTURA",
                "IVA",
                "IIBB",
                "IIBB SIN JURISDICCION (INCLUIDO EN IIBB)",
                "DATOS NO IDENTIFICADOS",
            ),
            filas_registros,
            "TablaImpuestosPDF",
        )

    @staticmethod
    def cargar_detalle_pasadas(
        libro, movimientos: list[Movimiento], mapa: dict[str, str]
    ) -> None:
        filas = []
        for movimiento in movimientos:
            if not movimiento.es_pasada:
                continue
            observaciones = []
            if movimiento.fecha_pase is None:
                observaciones.append("La factura no informa la fecha del pase.")
            if movimiento.hora_pase is None:
                observaciones.append("La factura no informa la hora del pase.")
            if movimiento.ubicacion is None:
                observaciones.append("La factura no identifica la plaza exacta.")
            filas.append(
                (
                    movimiento.proveedor,
                    movimiento.factura,
                    movimiento.tag,
                    mapa.get(normalizar_tag(movimiento.tag))
                    or movimiento.dominio,
                    movimiento.fecha_pase,
                    movimiento.hora_pase,
                    movimiento.ubicacion,
                    movimiento.cantidad_pasadas,
                    movimiento.importe,
                    movimiento.descripcion,
                    " ".join(observaciones),
                )
            )

        LibroExcel._escribir_hoja_registros(
            libro,
            "DETALLE PASADAS",
            (
                "PROVEEDOR",
                "FACTURA",
                "TAG",
                "DOMINIO",
                "FECHA DEL PASE",
                "HORA DEL PASE",
                "UBICACION / PLAZA",
                "CANTIDAD",
                "IMPORTE",
                "LINEA DEL PDF",
                "OBSERVACIONES",
            ),
            filas,
            "TablaDetallePasadas",
        )

    @staticmethod
    def _escribir_hoja_registros(
        libro,
        nombre: str,
        encabezados: tuple[str, ...],
        filas: list[tuple[object, ...]],
        nombre_tabla: str,
    ) -> None:
        if nombre in libro.sheetnames:
            del libro[nombre]
        hoja = libro.create_sheet(nombre)
        hoja.append(encabezados)
        for fila in filas:
            hoja.append(fila)
        hoja.freeze_panes = "A2"
        hoja.sheet_view.showAutoFilter = True
        for celda in hoja[1]:
            celda.font = Font(bold=True, color="FFFFFF")
            celda.fill = PatternFill("solid", fgColor="1F4E78")
        for columna in hoja.columns:
            ancho = min(
                60,
                max(
                    14,
                    max(
                        len(str(celda.value or ""))
                        for celda in columna[: min(len(columna), 100)]
                    )
                    + 2,
                ),
            )
            hoja.column_dimensions[columna[0].column_letter].width = ancho
        for fila in range(2, hoja.max_row + 1):
            hoja.cell(fila, 9 if nombre == "DETALLE PASADAS" else 3).number_format = (
                "#,##0.00"
            )
            if nombre == "DETALLE PASADAS":
                hoja.cell(fila, 5).number_format = "dd/mm/yyyy"
                hoja.cell(fila, 6).number_format = "hh:mm:ss"
        referencia = f"A1:{hoja.cell(hoja.max_row, len(encabezados)).coordinate}"
        tabla = Table(displayName=nombre_tabla, ref=referencia)
        tabla.tableStyleInfo = TableStyleInfo(
            name="TableStyleMedium2",
            showFirstColumn=False,
            showLastColumn=False,
            showRowStripes=True,
            showColumnStripes=False,
        )
        hoja.add_table(tabla)

    @staticmethod
    def preparar_cache_resumen(
        libro,
        movimientos: list[Movimiento],
        claves_resumen: dict[str, object],
    ) -> tuple[str, dict[str, Decimal], dict[str, str]]:
        hoja = next(
            ws
            for ws in libro.worksheets
            if normalizar(ws.title).startswith("RESUMENCUENTAS")
        )
        fila_encabezado = next(
            fila
            for fila in range(1, min(30, hoja.max_row) + 1)
            if {"TAGOK", "TAG", "DOMINIO"}.issubset(
                {
                    normalizar(hoja.cell(fila, columna).value)
                    for columna in range(1, hoja.max_column + 1)
                }
            )
        )
        encabezados = {
            normalizar(hoja.cell(fila_encabezado, columna).value): columna
            for columna in range(1, hoja.max_column + 1)
        }
        columna_clave = encabezados["TAGOK"]
        columnas_proveedor = {
            nombre: encabezados[nombre]
            for nombre in (
                "AUSA",
                "AUBASA",
                "AUTOPISTASDELOESTE",
                "CEAMSE",
                "AUTOPISTASDELSOL",
                "CORREDORESVIALES",
                "TELEPEAJE",
                "CAMINOSDELASSIERRAS",
                "ROSARIO",
            )
            if nombre in encabezados
        }

        def clave_excel(valor: object) -> tuple[str, object] | None:
            if valor is None or valor == "":
                return None
            try:
                numero = Decimal(str(valor).replace(",", "."))
            except (InvalidOperation, TypeError, ValueError):
                return ("texto", str(valor).strip().casefold())
            if numero.is_finite():
                return ("numero", numero.normalize())
            return ("texto", str(valor).strip().casefold())

        valores_por_tag: dict[tuple[str, object], dict[str, Decimal]] = {}
        factor_con_iva_ausa = Decimal("1.1")
        tasa_iva = Decimal("0.21")
        tasa_cef = Decimal("0.1")
        columnas_por_concesionaria = {
            "AUSA": "AUSA",
            "AUBASA": "AUBASA",
            "DEL OESTE": "AUTOPISTASDELOESTE",
            "CEAMSE": "CEAMSE",
            "DEL SOL": "AUTOPISTASDELSOL",
            "TELEPEAJE": "TELEPEAJE",
        }
        for movimiento in movimientos:
            nombre_columna = columnas_por_concesionaria.get(movimiento.proveedor)
            if nombre_columna not in columnas_proveedor:
                continue
            clave = clave_excel(
                claves_resumen.get(movimiento.tag, movimiento.tag)
            )
            if clave is None:
                continue
            sumas = valores_por_tag.setdefault(clave, {})
            importe = movimiento.importe
            if movimiento.proveedor == "AUSA":
                sumas[nombre_columna] = (
                    sumas.get(nombre_columna, Decimal(0))
                    + importe * factor_con_iva_ausa
                )
                sumas["CEF"] = (
                    sumas.get("CEF", Decimal(0)) + importe * tasa_cef
                )
            else:
                sumas[nombre_columna] = (
                    sumas.get(nombre_columna, Decimal(0)) + importe
                )

        fin_tabla = max(
            (
                range_boundaries(tabla.ref)[3]
                for tabla in hoja.tables.values()
                if range_boundaries(tabla.ref)[1] == fila_encabezado
            ),
            default=hoja.max_row,
        )
        caches: dict[str, Decimal] = {}
        formulas: dict[str, str] = {}
        columna_rosario = columnas_proveedor.get("ROSARIO")

        for fila in range(fila_encabezado + 1, fin_tabla + 1):
            clave = clave_excel(hoja.cell(fila, columna_clave).value)
            if clave is None:
                continue
            sumas = valores_por_tag.get(clave, {})
            importes_por_columna: dict[int, Decimal] = {}
            for nombre, columna in columnas_proveedor.items():
                celda = hoja.cell(fila, columna)
                if celda.data_type != "f":
                    continue
                if nombre == "ROSARIO" and "#REF!" in str(celda.value).upper():
                    formulas[celda.coordinate] = "0"
                    valor = Decimal(0)
                else:
                    valor = sumas.get(nombre, Decimal(0))
                caches[celda.coordinate] = valor
                importes_por_columna[columna] = valor

            if columna_rosario is not None and columna_rosario not in importes_por_columna:
                importes_por_columna[columna_rosario] = Decimal(0)
            subtotal = sum(importes_por_columna.values(), Decimal(0))
            cef = sumas.get("CEF", Decimal(0))
            calculados = {
                "SUBTOTALNETOCONCEF": subtotal,
                "CEF": cef,
                "IVASINCEF": (subtotal - cef) * tasa_iva,
                "TOTALCONIVA": subtotal + (subtotal - cef) * tasa_iva,
            }
            for nombre, valor in calculados.items():
                columna = encabezados.get(nombre)
                if columna is None:
                    continue
                celda = hoja.cell(fila, columna)
                if celda.data_type == "f":
                    caches[celda.coordinate] = valor

        return hoja.title, caches, formulas

    @staticmethod
    def actualizar_periodo(libro, plantilla: Path, fecha: date) -> None:
        referencia = normalizar(plantilla.stem + " " + " ".join(libro.sheetnames))
        mes_origen = next(
            (mes for mes in MESES if normalizar(mes) in referencia),
            None,
        )
        mes_actual = MESES[fecha.month - 1]
        if mes_origen is not None and mes_origen != mes_actual:
            patron = re.compile(re.escape(mes_origen), re.IGNORECASE)
            nombres_actualizados = {
                hoja.title: patron.sub(mes_actual, hoja.title)
                for hoja in libro.worksheets
            }
            nombres_finales = list(nombres_actualizados.values())
            if len(nombres_finales) != len(set(nombres_finales)):
                raise ValueError("El cambio de mes produciría nombres de hojas duplicados.")

            for hoja in libro.worksheets:
                hoja.title = nombres_actualizados[hoja.title]
                for fila in hoja.iter_rows():
                    for celda in fila:
                        if isinstance(celda.value, str):
                            celda.value = patron.sub(mes_actual, celda.value)

        libro.properties.title = f"PEAJES {mes_actual} {fecha.year}"

    @staticmethod
    def cargar_mapa_vehiculos(libro) -> dict[str, str]:
        mapa: dict[str, str] = {}
        for hoja in libro.worksheets:
            filas_encabezado = {2}
            if hoja.title in FILAS_ENCABEZADO:
                filas_encabezado.add(FILAS_ENCABEZADO[hoja.title])
            for fila_encabezado in filas_encabezado:
                encabezados = {
                    normalizar(hoja.cell(fila_encabezado, columna).value): columna
                    for columna in range(1, hoja.max_column + 1)
                }
                columna_tag = next(
                    (
                        columna
                        for nombre, columna in encabezados.items()
                        if nombre.startswith("TAG")
                    ),
                    None,
                )
                columna_patente = next(
                    (
                        columna
                        for nombre, columna in encabezados.items()
                        if nombre in ("DOMINIO", "PATENTE")
                    ),
                    None,
                )
                if columna_tag is None or columna_patente is None:
                    continue
                for fila in range(fila_encabezado + 1, hoja.max_row + 1):
                    valor_tag = hoja.cell(fila, columna_tag).value
                    valor_patente = hoja.cell(fila, columna_patente).value
                    tag = normalizar_tag(valor_tag)
                    patente = str(valor_patente or "").strip().upper()
                    if (
                        tag
                        and patente
                        and not str(valor_tag).startswith("=")
                        and not patente.startswith("=")
                    ):
                        mapa.setdefault(tag, patente)
        return mapa

    @staticmethod
    def cargar_cuentas(libro) -> dict[str, CuentaVehiculo]:
        if "CUENTAS" not in libro.sheetnames:
            return {}
        hoja = libro["CUENTAS"]
        encabezados = {
            normalizar(hoja.cell(2, columna).value): columna
            for columna in range(1, hoja.max_column + 1)
        }
        columna_tag = encabezados.get("TAG")
        if columna_tag is None:
            return {}

        def obtener(fila: int, nombre: str) -> object:
            columna = encabezados.get(nombre)
            return hoja.cell(fila, columna).value if columna is not None else None

        cuentas: dict[str, CuentaVehiculo] = {}
        for fila in range(3, hoja.max_row + 1):
            valor_tag = obtener(fila, "TAG")
            tag = normalizar_tag(valor_tag)
            if not tag:
                tag = normalizar_tag(obtener(fila, "TARJETA"))
            if not tag or str(valor_tag).startswith("="):
                continue
            cuentas.setdefault(
                tag,
                CuentaVehiculo(
                    tarjeta=obtener(fila, "TARJETA"),
                    tag=valor_tag,
                    dominio=obtener(fila, "DOMINIO"),
                    cuenta=obtener(fila, "CTA"),
                    chofer=obtener(fila, "CHOFER"),
                    observaciones=obtener(fila, "OBSERVACIONES"),
                ),
            )
        return cuentas

    @staticmethod
    def listar_cuentas(libro) -> list[dict[str, object]]:
        if "CUENTAS" not in libro.sheetnames:
            return []
        hoja = libro["CUENTAS"]
        encabezados = {
            normalizar(hoja.cell(2, columna).value): columna
            for columna in range(1, hoja.max_column + 1)
        }

        def obtener(fila: int, nombre: str) -> object:
            columna = encabezados.get(nombre)
            return hoja.cell(fila, columna).value if columna is not None else None

        cuentas = []
        for fila in range(3, hoja.max_row + 1):
            tag = normalizar_tag(obtener(fila, "TAG"))
            tarjeta = obtener(fila, "TARJETA")
            if not tag:
                tag = normalizar_tag(tarjeta)
            if not tag:
                continue
            cuentas.append({
                "tarjeta": tarjeta,
                "tag": tag,
                "dominio": obtener(fila, "DOMINIO"),
                "cuenta": obtener(fila, "CTA"),
                "chofer": obtener(fila, "CHOFER"),
                "observaciones": obtener(fila, "OBSERVACIONES"),
            })
        return cuentas

    @staticmethod
    def reemplazar_cuentas(libro, cuentas: list[dict[str, object]]) -> None:
        if "CUENTAS" not in libro.sheetnames:
            hoja = libro.create_sheet("CUENTAS")
        else:
            hoja = libro["CUENTAS"]

        encabezados = {
            normalizar(hoja.cell(2, columna).value): columna
            for columna in range(1, max(hoja.max_column, 6) + 1)
        }
        for columna, nombre in enumerate(
            ("TARJETA", "TAG", "DOMINIO", "CTA", "CHOFER", "OBSERVACIONES"),
            start=1,
        ):
            hoja.cell(2, columna).value = nombre

        fila_plantilla = 3
        estilos = [
            (
                copy(hoja.cell(fila_plantilla, columna)._style),
                copy(hoja.cell(fila_plantilla, columna).number_format),
            )
            for columna in range(1, 7)
        ]
        hoja.delete_rows(3, max(0, hoja.max_row - 2))

        for fila, cuenta in enumerate(cuentas, start=3):
            tarjeta = cuenta.get("tarjeta")
            valor_tag = cuenta.get("tag")
            tag = normalizar_tag(valor_tag)
            if not tag:
                tag = normalizar_tag(tarjeta)
            hoja.cell(fila, 1).value = tarjeta
            hoja.cell(fila, 2).value = valor_tag or tag or tarjeta
            hoja.cell(fila, 3).value = cuenta.get("dominio")
            hoja.cell(fila, 4).value = cuenta.get("cuenta")
            hoja.cell(fila, 5).value = cuenta.get("chofer")
            hoja.cell(fila, 6).value = cuenta.get("observaciones")
            for columna, (estilo, formato) in enumerate(estilos, start=1):
                hoja.cell(fila, columna)._style = copy(estilo)
                hoja.cell(fila, columna).number_format = formato

    @staticmethod
    def actualizar_resumen_cuentas(
        libro,
        movimientos: list[Movimiento],
        cuentas: dict[str, CuentaVehiculo],
        mapa_vehiculos: dict[str, str],
        impuestos: list[ImpuestosFactura] | None = None,
    ) -> dict[str, object]:
        hoja = next(
            (
                ws
                for ws in libro.worksheets
                if normalizar(ws.title).startswith("RESUMENCUENTAS")
            ),
            None,
        )
        if hoja is None:
            raise ValueError("No se encontró la hoja 'RESUMEN CUENTAS' en la plantilla.")

        for fila in range(1, min(30, hoja.max_row) + 1):
            columnas_nuevas = LibroExcel._columnas_encabezado(hoja, fila)
            if "TAGNUMERO" in columnas_nuevas:
                return LibroExcel._actualizar_resumen_planilla(
                    hoja,
                    movimientos,
                    cuentas,
                    mapa_vehiculos,
                    impuestos or [],
                    fila,
                    columnas_nuevas,
                )

        fila_encabezado = None
        columnas: dict[str, int] = {}
        for fila in range(1, min(30, hoja.max_row) + 1):
            posibles = {
                normalizar(hoja.cell(fila, columna).value): columna
                for columna in range(1, hoja.max_column + 1)
            }
            if {"TAGOK", "TAG", "DOMINIO"}.issubset(posibles):
                fila_encabezado = fila
                columnas = posibles
                break
        if fila_encabezado is None:
            raise ValueError("No se encontraron las columnas TAG OK, TAG y DOMINIO en el resumen.")

        columna_clave = columnas["TAGOK"]
        columna_tag = columnas["TAG"]
        columnas_metadata = {
            "TARJETA": columnas.get("TARJETA"),
            "TAG": columna_tag,
            "DOMINIO": columnas["DOMINIO"],
            "VEHICULOS": LibroExcel._columna_vehiculos(columnas),
            "CTA": columnas.get("CTA"),
            "CHOFER": columnas.get("CHOFER"),
            "OBSERVACIONES": columnas.get("OBSERVACIONES"),
        }
        ultima_fila = max(
            (
                range_boundaries(tabla.ref)[3]
                for tabla in hoja.tables.values()
                if range_boundaries(tabla.ref)[1] == fila_encabezado
            ),
            default=hoja.max_row,
        )
        fila_por_tag: dict[str, int] = {}
        for fila in range(fila_encabezado + 1, ultima_fila + 1):
            tag = normalizar_tag(hoja.cell(fila, columna_tag).value)
            if not tag:
                tag = normalizar_tag(hoja.cell(fila, columna_clave).value)
            if tag:
                fila_por_tag.setdefault(tag, fila)

        tags_actuales = dict.fromkeys(
            movimiento.tag
            for movimiento in movimientos
            if not movimiento.tag.startswith("PATENTE:")
        )
        claves: dict[str, object] = {}
        columnas_vacias = [
            columna
            for columna in (columna_clave, *columnas_metadata.values())
            if columna is not None
        ]
        for tag in tags_actuales:
            cuenta = cuentas.get(tag)
            fila = fila_por_tag.get(tag)
            if fila is None:
                fila = next(
                    (
                        candidata
                        for candidata in range(fila_encabezado + 1, ultima_fila + 1)
                        if all(
                            hoja.cell(candidata, columna).value is None
                            for columna in columnas_vacias
                        )
                    ),
                    None,
                )
                if fila is None:
                    raise ValueError("No hay filas libres en 'RESUMEN CUENTAS' para nuevos TAG.")
                fila_por_tag[tag] = fila

            tag_resumen = (
                cuenta.tag
                if cuenta is not None and cuenta.tag is not None
                else tag
            )
            tarjeta = (
                cuenta.tarjeta
                if cuenta is not None and cuenta.tarjeta is not None
                else tag_resumen
            )
            clave = hoja.cell(fila, columna_clave).value
            if clave is None or (
                isinstance(clave, str) and clave.startswith("=")
            ):
                clave = tarjeta
                hoja.cell(fila, columna_clave).value = clave

            valores = {
                "TARJETA": tarjeta,
                "TAG": tag_resumen,
                "DOMINIO": (
                    cuenta.dominio
                    if cuenta is not None and cuenta.dominio
                    else mapa_vehiculos.get(tag)
                ),
                "VEHICULOS": (
                    cuenta.observaciones if cuenta is not None else None
                ),
                "CTA": cuenta.cuenta if cuenta is not None else None,
                "CHOFER": cuenta.chofer if cuenta is not None else None,
            }
            for nombre, valor in valores.items():
                columna = columnas_metadata[nombre]
                if (
                    columna is not None
                    and hoja.cell(fila, columna).value is None
                    and valor is not None
                ):
                    hoja.cell(fila, columna).value = valor
            claves[tag] = clave
        return claves

    @staticmethod
    def limpiar_consumos(libro) -> None:
        for nombre, fila_encabezado in FILAS_ENCABEZADO.items():
            if nombre not in libro.sheetnames:
                continue
            hoja = libro[nombre]
            for fila in hoja.iter_rows(min_row=fila_encabezado + 1):
                for celda in fila:
                    if celda.data_type != "f":
                        celda.value = None

    @staticmethod
    def cargar_movimientos(
        libro,
        movimientos: list[Movimiento],
        mapa: dict[str, str],
        impuestos: list[ImpuestosFactura] | None = None,
        cuentas: dict[str, CuentaVehiculo] | None = None,
    ) -> int:
        importes = LibroExcel._calcular_importes_movimientos(
            movimientos, impuestos or []
        )
        LibroExcel._escribir_detalle_facturas(libro, movimientos, importes)
        duplicados_por_factura: dict[
            tuple[str, str], dict[tuple[str, str], int]
        ] = {}

        def clave_duplicado(movimiento: Movimiento) -> tuple[str, str]:
            etiqueta_tag = normalizar_tag(movimiento.tag) or movimiento.tag.strip()
            etiqueta_ubicacion = normalizar(movimiento.ubicacion)
            if movimiento.proveedor == "TELEPEAJE":
                etiqueta_ubicacion += (
                    movimiento.fecha_pase.isoformat()
                    if movimiento.fecha_pase
                    else ""
                )
                etiqueta_ubicacion += (
                    movimiento.hora_pase.isoformat()
                    if movimiento.hora_pase
                    else ""
                )
            return etiqueta_tag, etiqueta_ubicacion

        for movimiento in movimientos:
            clave_factura = LibroExcel._clave_factura(
                movimiento.proveedor, movimiento.factura
            )
            duplicados = duplicados_por_factura.setdefault(clave_factura, {})
            etiqueta = clave_duplicado(movimiento)
            duplicados[etiqueta] = duplicados.get(etiqueta, 0) + 1

        siguientes_filas: dict[str, int] = {}
        sin_mapeo = 0

        for indice, movimiento in enumerate(movimientos):
            proveedor = movimiento.proveedor
            if proveedor not in COLUMNAS_PROVEEDOR:
                continue
            if proveedor not in libro.sheetnames:
                continue
            hoja = libro[proveedor]
            fila_encabezado = FILAS_ENCABEZADO[proveedor]
            columnas = LibroExcel._columnas_encabezado(hoja, fila_encabezado)
            columnas_requeridas = {
                "NRODEFACTURA",
                "TAGNUMERO",
                "IMPORTE",
                "CEF",
                "IMPORTENETO",
                "IIBB",
                "IVA",
                "TOTAL",
                "DOMINIO",
                "CENTRODECOSTO",
                "OBSERVACIONES",
                "DUPLICADO",
            }
            if not columnas_requeridas.issubset(columnas):
                raise ValueError(
                    f"La hoja '{proveedor}' no contiene todas las columnas "
                    "esperadas por la plantilla."
                )

            fila = siguientes_filas.setdefault(proveedor, fila_encabezado + 1)
            siguientes_filas[proveedor] = fila + 1
            cuenta = (cuentas or {}).get(normalizar_tag(movimiento.tag))
            patente = (
                cuenta.dominio
                if cuenta is not None and cuenta.dominio
                else mapa.get(normalizar_tag(movimiento.tag))
                or movimiento.dominio
            )
            cef, importe_neto, iibb, iva, total = importes[indice]
            valores: dict[str, object] = {
                "NRODEFACTURA": movimiento.factura,
                "TAGNUMERO": movimiento.tag,
                "IMPORTE": movimiento.importe,
                "CEF": cef,
                "IMPORTENETO": importe_neto,
                "IIBB": iibb,
                "IVA": iva,
                "TOTAL": total,
                "DOMINIO": patente,
                "CENTRODECOSTO": cuenta.cuenta if cuenta is not None else None,
                "OBSERVACIONES": (
                    movimiento.descripcion
                    if proveedor == "TELEPEAJE"
                    else None
                ),
            }
            for nombre, valor in valores.items():
                hoja.cell(fila, columnas[nombre]).value = valor
            LibroExcel._colorear_tag(
                hoja,
                fila,
                columnas["TAGNUMERO"],
                movimiento.tag,
                patente,
                cuentas or {},
            )
            columna_ubicacion = columnas.get("UBICACION")
            if columna_ubicacion is not None:
                hoja.cell(fila, columna_ubicacion).value = movimiento.ubicacion
            columna_vehiculos = LibroExcel._columna_vehiculos(columnas)
            if columna_vehiculos is not None:
                hoja.cell(fila, columna_vehiculos).value = (
                    cuenta.observaciones if cuenta is not None else None
                )
            LibroExcel._aplicar_formato_monetario(hoja, fila, columnas)

            clave_factura = LibroExcel._clave_factura(
                movimiento.proveedor, movimiento.factura
            )
            etiqueta = clave_duplicado(movimiento)
            duplicado = (
                duplicados_por_factura[clave_factura][etiqueta] > 1
            )
            celda_duplicado = hoja.cell(fila, columnas["DUPLICADO"])
            celda_duplicado.value = "SI" if duplicado else "NO"
            celda_duplicado.fill = PatternFill(
                fill_type="solid",
                fgColor="FFC7CE" if duplicado else "C6EFCE",
            )
            celda_duplicado.font = Font(
                color="9C0006" if duplicado else "006100",
                bold=True,
            )
            if not patente:
                sin_mapeo += 1
        return sin_mapeo

    @staticmethod
    def _escribir_detalle_facturas(
        libro,
        movimientos: list[Movimiento],
        importes: list[
            tuple[Decimal, Decimal, Decimal | None, Decimal | None, Decimal]
        ],
    ) -> None:
        grupos: dict[tuple[str, str], tuple[str, str, list[int]]] = {}
        for indice, movimiento in enumerate(movimientos):
            clave = LibroExcel._clave_factura(
                movimiento.proveedor, movimiento.factura
            )
            grupo = grupos.get(clave)
            if grupo is None:
                grupo = (movimiento.proveedor, movimiento.factura, [])
                grupos[clave] = grupo
            grupo[2].append(indice)

        hoja_resumen = next(
            (
                hoja
                for hoja in libro.worksheets
                if normalizar(hoja.title).startswith("RESUMENCUENTAS")
            ),
            None,
        )
        if hoja_resumen is not None:
            LibroExcel._limpiar_detalle_facturas(hoja_resumen)

        for proveedor in COLUMNAS_PROVEEDOR:
            if proveedor not in libro.sheetnames:
                continue
            grupos_proveedor = {
                clave: grupo
                for clave, grupo in grupos.items()
                if grupo[0] == proveedor
            }
            LibroExcel._escribir_totales_facturas(
                libro[proveedor], grupos_proveedor, movimientos, importes
            )

    @staticmethod
    def _limpiar_detalle_facturas(hoja) -> None:
        for fila in range(2, 9):
            for columna in range(3, hoja.max_column + 1):
                hoja.cell(fila, columna).value = None

    @staticmethod
    def _escribir_totales_facturas(
        hoja,
        grupos: dict[tuple[str, str], tuple[str, str, list[int]]],
        movimientos: list[Movimiento],
        importes: list[
            tuple[Decimal, Decimal, Decimal | None, Decimal | None, Decimal]
        ],
    ) -> None:
        LibroExcel._limpiar_detalle_facturas(hoja)
        fila_encabezado = FILAS_ENCABEZADO[hoja.title]
        columnas = LibroExcel._columnas_encabezado(hoja, fila_encabezado)
        columna_importe = columnas.get("IMPORTE")
        formato_monetario = (
            hoja.cell(fila_encabezado + 1, columna_importe).number_format
            if columna_importe is not None
            else "General"
        )

        for desplazamiento, grupo in enumerate(grupos.values()):
            columna = 3 + desplazamiento
            indices = grupo[2]
            iibb_valores = [importes[indice][2] for indice in indices]
            iva_valores = [importes[indice][3] for indice in indices]
            iibb = (
                sum(
                    (valor for valor in iibb_valores if valor is not None),
                    Decimal(0),
                )
                if all(valor is not None for valor in iibb_valores)
                else None
            )
            iva = (
                sum(
                    (valor for valor in iva_valores if valor is not None),
                    Decimal(0),
                )
                if all(valor is not None for valor in iva_valores)
                else None
            )
            totales = (
                sum(
                    (movimientos[indice].importe for indice in indices),
                    Decimal(0),
                ),
                sum(
                    (importes[indice][0] for indice in indices),
                    Decimal(0),
                ),
                sum(
                    (importes[indice][1] for indice in indices),
                    Decimal(0),
                ),
                iibb,
                iva,
                sum(
                    (importes[indice][4] for indice in indices),
                    Decimal(0),
                ),
            )
            hoja.cell(2, columna).value = grupo[1]
            for fila, total in zip(range(3, 9), totales):
                celda = hoja.cell(fila, columna)
                celda.value = total
                celda.number_format = formato_monetario

    @staticmethod
    def registrar_factura_mes(
        hoja,
        factura: str,
        columnas_por_factura: dict[str, int],
    ) -> int:
        def coincide_numero_factura(guardada: object, nueva: str) -> bool:
            digitos_guardados = re.sub(r"\D", "", str(guardada or ""))
            digitos_nuevos = re.sub(r"\D", "", nueva)
            if digitos_guardados and digitos_nuevos:
                if digitos_guardados == digitos_nuevos:
                    return True
                if len(digitos_guardados) <= 6:
                    return digitos_nuevos.endswith(digitos_guardados)
                if len(digitos_nuevos) <= 6:
                    return digitos_guardados.endswith(digitos_nuevos)
                return False
            return str(guardada or "").strip().casefold() == nueva.casefold()

        factura = str(factura).strip()
        clave_factura = factura.casefold()
        if clave_factura in columnas_por_factura:
            return columnas_por_factura[clave_factura]

        fila_mes = next(
            (
                fila
                for fila in range(1, 10)
                if normalizar(hoja.cell(fila, 2).value).startswith("MES")
            ),
            None,
        )
        if fila_mes is None:
            raise ValueError(
                f"No se encontró el apartado del mes en la hoja '{hoja.title}'."
            )

        columna_subtotal = next(
            (
                columna
                for columna in range(3, hoja.max_column + 1)
                if normalizar(hoja.cell(fila_mes, columna).value) == "SUBTOTAL"
            ),
            None,
        )
        if columna_subtotal is None:
            raise ValueError(
                f"No se encontró la columna 'SUBTOTAL' en la hoja '{hoja.title}'."
            )

        columnas_factura = range(3, columna_subtotal)
        for columna in columnas_factura:
            valor = hoja.cell(fila_mes, columna).value
            if valor is not None and coincide_numero_factura(valor, factura):
                columnas_por_factura[clave_factura] = columna
                return columna

        columna_libre = next(
            (
                columna
                for columna in columnas_factura
                if hoja.cell(fila_mes, columna).value is None
                or (
                    isinstance(hoja.cell(fila_mes, columna).value, str)
                    and not hoja.cell(fila_mes, columna).value.strip()
                )
            ),
            None,
        )
        if columna_libre is None:
            raise ValueError(
                f"No hay celdas libres para registrar la factura '{factura}' "
                f"en la hoja '{hoja.title}'."
            )

        hoja.cell(fila_mes, columna_libre).value = factura
        columnas_por_factura[clave_factura] = columna_libre
        return columna_libre
