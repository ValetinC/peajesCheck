import argparse
import unittest
from datetime import datetime
from decimal import Decimal
from io import BytesIO
from pathlib import Path
from tempfile import TemporaryDirectory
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
        argumentos_telepeaje = Main.crear_argumentos().parse_args(
            ["--telepeaje-xlsx", "resumen-1.xlsx", "resumen-2.xlsx"]
        )
        self.assertEqual(
            argumentos_telepeaje.telepeaje_xlsx,
            ["resumen-1.xlsx", "resumen-2.xlsx"],
        )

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
            self.assertEqual(resumen.cell(20, 2).value, Decimal("330.00"))
            self.assertEqual(resumen.cell(20, 3).value, Decimal("0"))
            self.assertEqual(resumen.cell(20, 4).value, Decimal("0"))
            self.assertEqual(resumen.cell(20, 5).value, Decimal("0"))
            self.assertEqual(resumen.cell(20, 6).value, Decimal("0"))
            self.assertEqual(resumen.cell(20, 7).value, Decimal("0"))
            self.assertEqual(resumen.cell(20, 8).value, Decimal("0"))
            self.assertEqual(resumen.cell(20, 9).value, Decimal("0"))
            self.assertEqual(resumen.cell(20, 10).value, Decimal("300"))
            self.assertEqual(resumen.cell(20, 11).value, Decimal("30.00"))
            self.assertEqual(resumen.cell(20, 12).value, Decimal("330.00"))
            self.assertEqual(resumen.cell(20, 13).value, Decimal("3.00"))
            self.assertEqual(resumen.cell(20, 14).value, Decimal("21.00"))
            self.assertEqual(resumen.cell(20, 15).value, Decimal("354.00"))
            self.assertEqual(resumen.cell(3, 2).value, "=SUBTOTAL(9,$J$20:$J$1048576)")
            self.assertEqual(
                {resumen.cell(20, columna).number_format for columna in range(2, 16)},
                {"$#,##0.00"},
            )
        finally:
            libro.close()

    def test_resumen_muestra_iibb_identificado_aunque_telepeaje_no_tenga_iibb(
        self,
    ) -> None:
        libro = load_workbook(PLANTILLA_PREDETERMINADA)
        try:
            cuentas = LibroExcel.cargar_cuentas(libro)
            tag = "094232"
            movimientos = [
                Movimiento("FA-1", "AUSA", tag, Decimal("100"), "Pase AUSA"),
                Movimiento(
                    "TELE-1",
                    "TELEPEAJE",
                    tag,
                    Decimal("200"),
                    "Pase Telepeaje",
                ),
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

            resumen = libro["RESUMEN CUENTAS"]
            columnas_resumen = LibroExcel._columnas_encabezado(resumen, 19)
            self.assertEqual(
                resumen.cell(20, columnas_resumen["IIBB"]).value,
                Decimal("3.00"),
            )
            self.assertIn(
                "IIBB parcial",
                resumen.cell(20, columnas_resumen["OBSERVACIONES"]).value,
            )

            telepeaje = libro["TELEPEAJE"]
            columnas_telepeaje = LibroExcel._columnas_encabezado(telepeaje, 19)
            self.assertIsNone(
                telepeaje.cell(20, columnas_telepeaje["IIBB"]).value
            )
        finally:
            libro.close()

    def test_calcula_iva_telepeaje_al_21_por_ciento_sin_estimar_iibb(
        self,
    ) -> None:
        movimientos = [
            Movimiento("MUESTRA-1", "CEAMSE", "111111", Decimal("100"), ""),
            Movimiento("MUESTRA-2", "DEL SOL", "222222", Decimal("300"), ""),
            Movimiento("TELE-1", "TELEPEAJE", "333333", Decimal("200"), ""),
        ]
        impuestos = [
            ImpuestosFactura(
                "MUESTRA-1",
                "CEAMSE",
                Decimal("10.5"),
                Decimal("10"),
                None,
            ),
            ImpuestosFactura(
                "MUESTRA-2",
                "DEL SOL",
                Decimal("31.5"),
                Decimal("15"),
                None,
            ),
        ]

        importes = LibroExcel._calcular_importes_movimientos(movimientos, impuestos)

        self.assertEqual(
            importes[2],
            (
                Decimal("0"),
                Decimal("200"),
                None,
                Decimal("42.00"),
                Decimal("242.00"),
            ),
        )

    def test_calcula_iva_telepeaje_al_21_por_ciento_sin_muestras(self) -> None:
        movimiento = Movimiento(
            "TELE-1",
            "TELEPEAJE",
            "333333",
            Decimal("200"),
            "",
        )

        importes = LibroExcel._calcular_importes_movimientos([movimiento], [])

        self.assertEqual(
            importes[0],
            (Decimal("0"), Decimal("200"), None, Decimal("42.00"), Decimal("242.00")),
        )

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

    def test_importa_reporte_telepeaje_y_colorea_por_patente_registrada(self) -> None:
        with TemporaryDirectory() as directorio:
            carpeta = Path(directorio)
            ruta_plantilla = carpeta / "plantilla.xlsx"
            plantilla = load_workbook(PLANTILLA_PREDETERMINADA)
            try:
                cuentas = plantilla["CUENTAS"]
                fila_cuenta = cuentas.max_row + 1
                for columna, valor in enumerate(
                    ("000001", "000001", "AB781LJ", 1, "Chofer", "Camión"),
                    start=1,
                ):
                    cuentas.cell(fila_cuenta, columna).value = valor
                plantilla.save(ruta_plantilla)
            finally:
                plantilla.close()

            ruta_reporte_1 = carpeta / "consumos-1.xlsx"
            ruta_reporte_2 = carpeta / "consumos-2.xlsx"
            reporte = Workbook()
            hoja_reporte = reporte.active
            hoja_reporte.title = "RESULTADO_1"
            hoja_reporte.append(
                [
                    "index",
                    "Tipo",
                    "Contrato",
                    "Tipo Tag",
                    "Tag Nº",
                    "Dominio",
                    "Concesion",
                    "Estación",
                    "Vía",
                    "Ascendente",
                    "Antena",
                    "Fecha",
                    "Importe Original",
                    "Descuento Aplicado",
                    "Descuento Importe",
                    "Importe Final",
                ]
            )
            hoja_reporte.append(
                [
                    0,
                    "Peaje",
                    2319106,
                    "SI90",
                    99999101,
                    "AB781LJ",
                    "CORREDOR VIAL 5 S.A.U.",
                    "OLIVERA - RUTA 5 KM. 86",
                    "VIA 09",
                    "Si",
                    "Si",
                    datetime(2026, 10, 13, 14, 14, 34),
                    7148.39,
                    None,
                    0,
                    7148.39,
                ]
            )
            reporte.save(ruta_reporte_1)
            hoja_reporte.delete_rows(2, 1)
            hoja_reporte.append(
                [
                    1,
                    "Peaje",
                    2319106,
                    "SI90",
                    99999102,
                    "ZZ999ZZ",
                    "RUTAS SUR ATLANTICO S.A.",
                    "AGÜERO - AU.RICCHIERI KM 15,80",
                    "VIA 38",
                    "Si",
                    "Si",
                    datetime(2026, 10, 14, 1, 10, 18),
                    6195.30,
                    None,
                    0,
                    6195.30,
                ]
            )
            reporte.save(ruta_reporte_2)
            reporte.close()

            ruta_salida = carpeta / "salida.xlsx"
            resultado = Main.ejecutar(
                argparse.Namespace(
                    pdf_dir=str(carpeta / "sin-pdfs"),
                    plantilla=str(ruta_plantilla),
                    salida=str(ruta_salida),
                    telepeaje_xlsx=[str(ruta_reporte_1), str(ruta_reporte_2)],
                )
            )

            self.assertEqual(resultado.movimientos_cargados, 2)
            libro_salida = load_workbook(ruta_salida, data_only=True)
            try:
                resumen = libro_salida["RESUMEN CUENTAS"]
                telepeaje = libro_salida["TELEPEAJE"]
                self.assertEqual(resumen.cell(20, 1).value, "999101")
                self.assertEqual(resumen.cell(20, 9).value, 7148.39)
                self.assertEqual(resumen.cell(20, 16).value, "AB781LJ")
                self.assertTrue(
                    resumen.cell(20, 1).fill.fgColor.rgb.endswith("FFEB9C")
                )
                self.assertTrue(
                    resumen.cell(20, 1).font.color.rgb.endswith("9C6500")
                )
                self.assertEqual(resumen.cell(21, 1).value, "999102")
                self.assertEqual(resumen.cell(21, 9).value, 6195.3)
                self.assertEqual(resumen.cell(21, 16).value, "ZZ999ZZ")
                self.assertTrue(
                    resumen.cell(21, 1).fill.fgColor.rgb.endswith("FFC7CE")
                )
                self.assertEqual(telepeaje.cell(20, 1).value, "2319106")
                self.assertEqual(telepeaje.cell(20, 3).value, 7148.39)
                self.assertEqual(telepeaje.cell(20, 9).value, "AB781LJ")
                self.assertEqual(
                    telepeaje.cell(20, 12).value,
                    "OLIVERA - RUTA 5 KM. 86",
                )
            finally:
                libro_salida.close()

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

    def test_la_interfaz_web_acepta_reporte_telepeaje_sin_pdf(self) -> None:
        app = crear_app()
        app.testing = True

        def simular_procesamiento(
            argumentos: argparse.Namespace,
        ) -> ResultadoProcesamiento:
            rutas_reportes = [Path(ruta) for ruta in argumentos.telepeaje_xlsx]
            self.assertEqual(len(rutas_reportes), 2)
            self.assertTrue(all(ruta.is_file() for ruta in rutas_reportes))
            salida = Path(argumentos.salida)
            salida.write_bytes(b"excel de prueba")
            return ResultadoProcesamiento(salida, 1, 0, ())

        with patch(
            "back.servidor_web.Main.ejecutar",
            side_effect=simular_procesamiento,
        ):
            respuesta = app.test_client().post(
                "/api/procesar",
                data={
                    "telepeajes": [
                        (BytesIO(b"PK\x03\x04"), "consumos-1.xlsx"),
                        (BytesIO(b"PK\x03\x04"), "consumos-2.xlsx"),
                    ]
                },
                content_type="multipart/form-data",
            )

        self.assertEqual(respuesta.status_code, 200)

    def test_cuentas_web_sustituyen_la_plantilla_en_el_excel(self) -> None:
        libro = load_workbook(PLANTILLA_PREDETERMINADA)
        try:
            LibroExcel.reemplazar_cuentas(
                libro,
                [{
                    "tarjeta": "123456",
                    "tag": "094232",
                    "dominio": "ZZ999ZZ",
                    "cuenta": 777,
                    "chofer": "Chofer prueba",
                    "observaciones": "Observación prueba",
                }],
            )
            cuentas = LibroExcel.cargar_cuentas(libro)
            self.assertEqual(set(cuentas), {"094232"})
            self.assertEqual(cuentas["094232"].dominio, "ZZ999ZZ")
            self.assertEqual(cuentas["094232"].cuenta, 777)
            self.assertEqual(cuentas["094232"].chofer, "Chofer prueba")
        finally:
            libro.close()

    def test_la_interfaz_envia_cuentas_al_procesamiento(self) -> None:
        app = crear_app()
        app.testing = True

        def simular_procesamiento(
            argumentos: argparse.Namespace,
        ) -> ResultadoProcesamiento:
            self.assertEqual(argumentos.cuentas[0]["dominio"], "ZZ999ZZ")
            salida = Path(argumentos.salida)
            salida.write_bytes(b"excel de prueba")
            return ResultadoProcesamiento(salida, 1, 0, ())

        with patch(
            "back.servidor_web.Main.ejecutar",
            side_effect=simular_procesamiento,
        ):
            respuesta = app.test_client().post(
                "/api/procesar",
                data={
                    "pdfs": (BytesIO(b"%PDF-1.7\n"), "factura.pdf"),
                    "cuentas": '[{"tarjeta":"123456","tag":"094232","dominio":"ZZ999ZZ","cuenta":777,"chofer":null,"observaciones":null}]',
                },
                content_type="multipart/form-data",
            )

        self.assertEqual(respuesta.status_code, 200)

    def test_la_interfaz_tiene_pagina_separada_de_cuentas(self) -> None:
        app = crear_app()
        app.testing = True

        respuesta = app.test_client().get("/cuentas")

        self.assertEqual(respuesta.status_code, 200)
        html = respuesta.get_data(as_text=True)
        self.assertIn("Relación de vehículos y cuentas", html)
        self.assertIn("accounts-search", html)
        self.assertIn("alphabet-index", html)
