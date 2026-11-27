import re
from datetime import date
from decimal import Decimal, InvalidOperation
from pathlib import Path

from openpyxl.utils.cell import range_boundaries

from .configuracion import COLUMNAS_PROVEEDOR, FILAS_ENCABEZADO, MESES
from .modelos import CuentaVehiculo, Movimiento
from .utilidades import normalizar, normalizar_tag


class LibroExcel:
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
    def actualizar_resumen_cuentas(
        libro,
        movimientos: list[Movimiento],
        cuentas: dict[str, CuentaVehiculo],
        mapa_vehiculos: dict[str, str],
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
                "CTA": cuenta.cuenta if cuenta is not None else None,
                "CHOFER": cuenta.chofer if cuenta is not None else None,
                "OBSERVACIONES": (
                    cuenta.observaciones if cuenta is not None else None
                ),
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
        claves_resumen: dict[str, object],
    ) -> int:
        siguientes_filas = {
            proveedor: FILAS_ENCABEZADO[proveedor] + 1
            for proveedor in COLUMNAS_PROVEEDOR
        }
        facturas_por_hoja: dict[str, dict[str, int]] = {}
        sin_mapeo = 0

        for movimiento in movimientos:
            proveedor = movimiento.proveedor
            if proveedor not in COLUMNAS_PROVEEDOR:
                continue
            hoja = libro[proveedor]
            fila = siguientes_filas[proveedor]
            ultima_fila_tabla = max(
                (
                    range_boundaries(tabla.ref)[3]
                    for tabla in hoja.tables.values()
                    if range_boundaries(tabla.ref)[1] == FILAS_ENCABEZADO[proveedor]
                ),
                default=hoja.max_row,
            )
            if fila > ultima_fila_tabla:
                raise ValueError(
                    f"La hoja '{proveedor}' no tiene filas preformateadas "
                    f"suficientes para cargar todos los consumos."
                )

            (
                columna_factura,
                columna_tarjeta,
                columna_importe,
                columna_tag,
                columna_dominio,
            ) = COLUMNAS_PROVEEDOR[proveedor]
            LibroExcel.registrar_factura_mes(
                hoja,
                movimiento.factura,
                facturas_por_hoja.setdefault(proveedor, {}),
            )
            patente = mapa.get(movimiento.tag)
            hoja.cell(fila, columna_factura).value = movimiento.factura
            hoja.cell(fila, columna_tarjeta).value = claves_resumen.get(
                movimiento.tag, movimiento.tag
            )
            hoja.cell(fila, columna_importe).value = movimiento.importe
            hoja.cell(fila, columna_tag).value = movimiento.tag
            hoja.cell(fila, columna_dominio).value = patente
            if not patente:
                sin_mapeo += 1
            siguientes_filas[proveedor] += 1
        return sin_mapeo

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
