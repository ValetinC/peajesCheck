import argparse
import unittest
from decimal import Decimal
from io import BytesIO
from pathlib import Path
from unittest.mock import patch

from openpyxl import Workbook, load_workbook

from back.configuracion import PLANTILLA_PREDETERMINADA
from back.libro_excel import LibroExcel
from back.main import Main
from back.modelos import (
    CuentaVehiculo,
    ImpuestosFactura,
    Movimiento,
    ResultadoProcesamiento,
)
from back.procesador_pdf import ProcesadorPDF
from back.servidor_web import crear_app


class PlantillaIncluidaTest(unittest.TestCase):
    def test_la_cli_usa_la_plantilla_incluida_por_defecto(self) -> None:
        argumentos = Main.crear_argumentos().parse_args([])

        self.assertEqual(
            Path(argumentos.plantilla),
            PLANTILLA_PREDETERMINADA,
        )
        self.assertTrue(PLANTILLA_PREDETERMINADA.is_file())

    def test_la_plantilla_admite_impuestos_y_detalle_de_pasadas(self) -> None:
        libro = load_workbook(PLANTILLA_PREDETERMINADA)
        try:
            LibroExcel.preparar_filas_impuestos(libro)
            LibroExcel.cargar_impuestos(libro, [])
            LibroExcel.cargar_detalle_pasadas(libro, [], {})

            for proveedor in (
                "AUSA",
                "DEL OESTE",
                "AUBASA",
                "CEAMSE",
                "DEL SOL",
                "CORREDORES VIALES",
                "DE LAS SIERRAS",
                "SANTA FE",
            ):
                self.assertEqual(
                    libro[proveedor].cell(19, 1).value,
                    "NRO DE FACTURA",
                )
                encabezados = [
                    libro[proveedor].cell(19, columna).value
                    for columna in range(1, libro[proveedor].max_column + 1)
                ]
                self.assertEqual(
                    encabezados[encabezados.index("DOMINIO") + 1],
                    "VEHICULOS",
                )
                self.assertEqual(
                    encabezados[encabezados.index("DOMINIO") + 2],
                    "CENTRO DE COSTO",
                )
                columna_centro_costo = encabezados.index("CENTRO DE COSTO")
                self.assertEqual(
                    encabezados[columna_centro_costo + 1],
                    "UBICACION",
                )
                self.assertEqual(
                    encabezados[columna_centro_costo + 2],
                    "OBSERVACIONES",
                )
                self.assertEqual(
                    encabezados[columna_centro_costo + 3],
                    "DUPLICADO",
                )
                self.assertIn("UBICACION", encabezados)
            resumen = libro["RESUMEN CUENTAS"]
            encabezados_resumen = [
                resumen.cell(19, columna).value
                for columna in range(1, resumen.max_column + 1)
            ]
            self.assertEqual(
                encabezados_resumen[encabezados_resumen.index("DOMINIO") + 1],
                "VEHICULOS",
            )
            self.assertEqual(
                encabezados_resumen[encabezados_resumen.index("DOMINIO") + 2],
                "CENTRO DE COSTO",
            )
            self.assertIn("IMPUESTOS POR FACTURA", libro.sheetnames)
            self.assertIn("DETALLE PASADAS", libro.sheetnames)
        finally:
            libro.close()

    def test_carga_todas_las_columnas_y_marca_tags_repetidos_por_factura(self) -> None:
        libro = load_workbook(PLANTILLA_PREDETERMINADA)
        try:
            cuentas = LibroExcel.cargar_cuentas(libro)
            tag = "094232"
            self.assertEqual(cuentas[tag].dominio, "AA110UV")
            movimientos = [
                Movimiento(
                    "FA-1",
                    "AUSA",
                    tag,
                    Decimal("100"),
                    "Pase 1",
                    ubicacion="DOCK SUD (CAT.2)",
                ),
                Movimiento(
                    "FA-1",
                    "AUSA",
                    tag,
                    Decimal("200"),
                    "Pase 2",
                    ubicacion="DOCK SUD (CAT.2)",
                ),
                Movimiento("FA-2", "AUSA", "123456", Decimal("50"), "Pase 3"),
            ]
            impuestos = [
                ImpuestosFactura(
                    "FA-1",
                    "AUSA",
                    Decimal("21"),
                    Decimal("3"),
                    None,
                )
            ]

            LibroExcel.actualizar_resumen_cuentas(
                libro,
                movimientos,
                cuentas,
                {},
                impuestos,
            )
            LibroExcel.limpiar_consumos(libro)
            LibroExcel.cargar_movimientos(
                libro,
                movimientos,
                {},
                impuestos,
                cuentas,
            )

            hoja = libro["AUSA"]
            self.assertEqual(
                [hoja.cell(20, columna).value for columna in range(1, 15)],
                [
                    "FA-1",
                    tag,
                    Decimal("100"),
                    Decimal("10.00"),
                    Decimal("110.00"),
                    Decimal("1.00"),
                    Decimal("7.00"),
                    Decimal("118.00"),
                    "AA110UV",
                    "VOLVO FH460",
                    124,
                    "DOCK SUD (CAT.2)",
                    None,
                    "SI",
                ],
            )
            self.assertEqual(hoja.cell(21, 12).value, "DOCK SUD (CAT.2)")
            self.assertIsNone(hoja.cell(20, 13).value)
            self.assertEqual(hoja.cell(21, 14).value, "SI")
            self.assertEqual(hoja.cell(22, 14).value, "NO")
            self.assertTrue(hoja.cell(20, 14).fill.fgColor.rgb.endswith("FFC7CE"))
            self.assertTrue(hoja.cell(22, 14).fill.fgColor.rgb.endswith("C6EFCE"))
            self.assertEqual(
                [hoja.cell(fila, 3).value for fila in range(2, 9)],
                [
                    "FA-1",
                    Decimal("300"),
                    Decimal("30.00"),
                    Decimal("330.00"),
                    Decimal("3.00"),
                    Decimal("21.00"),
                    Decimal("354.00"),
                ],
            )
            self.assertEqual(
                [hoja.cell(fila, 4).value for fila in range(2, 9)],
                [
                    "FA-2",
                    Decimal("50"),
                    Decimal("5.00"),
                    Decimal("55.00"),
                    None,
                    None,
                    Decimal("55.00"),
                ],
            )

            resumen = libro["RESUMEN CUENTAS"]
            self.assertIsNone(resumen.cell(2, 3).value)
            self.assertEqual(resumen.cell(20, 1).value, tag)
            self.assertEqual(resumen.cell(20, 2).value, Decimal("300"))
            self.assertEqual(resumen.cell(20, 3).value, Decimal("30.00"))
            self.assertEqual(resumen.cell(20, 4).value, Decimal("330.00"))
            self.assertEqual(resumen.cell(20, 5).value, Decimal("3.00"))
            self.assertEqual(resumen.cell(20, 6).value, Decimal("21.00"))
            self.assertEqual(resumen.cell(20, 7).value, Decimal("354.00"))
            self.assertEqual(resumen.cell(3, 2).value, "=SUBTOTAL(9,$B$20:$B$1048576)")
        finally:
            libro.close()

    def test_escribe_en_excel_ubicaciones_de_detalles_del_sol(self) -> None:
        libro = load_workbook(PLANTILLA_PREDETERMINADA)
        texto = "\n".join(
            (
                "SI9093049851",
                "2 PILAR PASADAS HP - CAT 6 7887,52",
                "5 CAMPANA PASADAS - CAT 6 16432,20",
                "6 CAMPANA PASADAS HP - CAT 6 23662,56",
            )
        )
        try:
            movimientos = ProcesadorPDF().extraer_movimientos(
                texto, "DEL SOL", "705052.pdf"
            )

            LibroExcel.cargar_movimientos(libro, movimientos, {})

            hoja = libro["DEL SOL"]
            self.assertEqual(
                [hoja.cell(fila, 12).value for fila in range(20, 23)],
                [
                    "PILAR PASADAS HP (CAT.6)",
                    "CAMPANA PASADAS (CAT.6)",
                    "CAMPANA PASADAS HP (CAT.6)",
                ],
            )
            self.assertTrue(
                all(hoja.cell(fila, 13).value is None for fila in range(20, 23))
            )
        finally:
            libro.close()

    def test_solo_marca_duplicados_con_misma_factura_tag_y_ubicacion(self) -> None:
        libro = load_workbook(PLANTILLA_PREDETERMINADA)
        try:
            movimientos = [
                Movimiento(
                    "FA-1",
                    "AUSA",
                    "111111",
                    Decimal("10"),
                    "Pase",
                    ubicacion="DOCK SUD (CAT.2)",
                ),
                Movimiento(
                    "FA-1",
                    "AUSA",
                    "111111",
                    Decimal("20"),
                    "Pase",
                    ubicacion="DOCK SUD (CAT.2)",
                ),
                Movimiento(
                    "FA-1",
                    "AUSA",
                    "111111",
                    Decimal("30"),
                    "Pase",
                    ubicacion="DOCK SUD (CAT.3)",
                ),
                Movimiento(
                    "FA-2",
                    "AUSA",
                    "111111",
                    Decimal("40"),
                    "Pase",
                    ubicacion="DOCK SUD (CAT.2)",
                ),
                Movimiento(
                    "FA-1",
                    "AUSA",
                    "222222",
                    Decimal("50"),
                    "Pase",
                    ubicacion="DOCK SUD (CAT.2)",
                ),
            ]

            LibroExcel.cargar_movimientos(libro, movimientos, {})

            hoja = libro["AUSA"]
            self.assertEqual(
                [hoja.cell(fila, 14).value for fila in range(20, 25)],
                ["SI", "SI", "NO", "NO", "NO"],
            )
            self.assertTrue(
                all(hoja.cell(fila, 13).value is None for fila in range(20, 25))
            )
        finally:
            libro.close()

    def test_deja_observaciones_vacias_en_la_hoja_de_facturas(self) -> None:
        libro = Workbook()
        hoja = libro.active
        hoja.title = "AUSA"
        encabezados = (
            "NRO DE FACTURA",
            "TAG NUMERO",
            "IMPORTE",
            "CEF",
            "IMPORTE NETO",
            "IIBB",
            "IVA",
            "TOTAL",
            "DOMINIO",
            "VEHICULOS",
            "CENTRO DE COSTO",
            "UBICACION",
            "OBSERVACIONES",
            "DUPLICADO",
        )
        for columna, encabezado in enumerate(encabezados, start=1):
            hoja.cell(19, columna).value = encabezado
        formato_monetario = '$#,##0.00'
        hoja.cell(20, 3).number_format = formato_monetario
        resumen = libro.create_sheet("RESUMEN CUENTAS")
        for columna, encabezado in enumerate(
            (
                "TAG NUMERO",
                "IMPORTE",
                "CEF",
                "IMPORTE NETO",
                "IIBB",
                "IVA",
                "TOTAL",
                "DOMINIO",
                "VEHICULOS",
                "CENTRO DE COSTO",
                "OBSERVACIONES",
            ),
            start=1,
        ):
            resumen.cell(18, columna).value = encabezado
        resumen.cell(19, 2).number_format = formato_monetario

        movimientos = [
            Movimiento("FA-1", "AUSA", "094232", Decimal("100"), "Pase 1")
        ]
        impuestos = []
        cuenta = CuentaVehiculo(
            "96094232",
            "094232",
            "AA110UV",
            124,
            None,
            "VOLVO FH460",
        )
        cuentas = {"094232": cuenta}

        LibroExcel.actualizar_resumen_cuentas(
            libro, movimientos, cuentas, {}, impuestos
        )
        LibroExcel.cargar_movimientos(
            libro, movimientos, {}, impuestos, cuentas
        )

        self.assertEqual(
            [hoja.cell(fila, 3).value for fila in range(2, 9)],
            [
                "FA-1",
                Decimal("100"),
                Decimal("10.00"),
                Decimal("110.00"),
                None,
                None,
                Decimal("110.00"),
            ],
        )
        self.assertEqual(hoja.cell(20, 10).value, "VOLVO FH460")
        self.assertEqual(hoja.cell(20, 12).value, None)
        self.assertIsNone(hoja.cell(20, 13).value)
        self.assertIsNone(resumen.cell(2, 3).value)
        self.assertEqual(resumen.cell(19, 9).value, "VOLVO FH460")
        self.assertEqual(
            resumen.cell(19, 11).value,
            "IIBB no identificado en la factura.; "
            "IVA no identificado en la factura.",
        )
        self.assertEqual(
            {hoja.cell(20, columna).number_format for columna in range(3, 9)},
            {formato_monetario},
        )
        self.assertEqual(
            {hoja.cell(fila, 3).number_format for fila in range(3, 9)},
            {formato_monetario},
        )
        self.assertEqual(
            {
                resumen.cell(19, columna).number_format
                for columna in range(2, 8)
            },
            {formato_monetario},
        )

    def test_la_interfaz_web_procesa_pdf_sin_subir_plantilla(self) -> None:
        app = crear_app()
        app.testing = True

        def simular_procesamiento(
            argumentos: argparse.Namespace,
        ) -> ResultadoProcesamiento:
            salida = Path(argumentos.salida)
            salida.write_bytes(b"excel de prueba")
            return ResultadoProcesamiento(salida, 1, 0, ())

        with patch(
            "back.servidor_web.Main.ejecutar",
            side_effect=simular_procesamiento,
        ) as ejecutar:
            respuesta = app.test_client().post(
                "/api/procesar",
                data={"pdfs": (BytesIO(b"%PDF-1.7\n"), "factura.pdf")},
                content_type="multipart/form-data",
            )

        self.assertEqual(respuesta.status_code, 200)
        argumentos = ejecutar.call_args.args[0]
        self.assertEqual(argumentos.plantilla, str(PLANTILLA_PREDETERMINADA))
