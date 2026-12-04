import unittest
from collections import defaultdict
from datetime import date, time
from decimal import Decimal

from openpyxl import Workbook

from back.libro_excel import LibroExcel
from back.modelos import ImpuestosFactura
from back.procesador_pdf import ProcesadorPDF


class ProcesadorPDFTest(unittest.TestCase):
    def setUp(self) -> None:
        self.procesador = ProcesadorPDF()

    def test_asigna_bonificacion_al_tag_coincidente_y_prorratea_ajuste(self) -> None:
        texto = "\n".join(
            (
                "AUSA",
                "SI900093336799-HN 6.289,03",
                "SI900000000001-HN 3.710,97",
                "1 AJUSTE CONTRIBUCION ESPECIAL FERROVIARIA 0,46",
                "1 Bonificacion x % 6.289,03-",
            )
        )

        movimientos = self.procesador.extraer_movimientos(
            texto, "AUSA", "factura.pdf"
        )
        importes_por_tag: dict[str, Decimal] = defaultdict(Decimal)
        for movimiento in movimientos:
            importes_por_tag[movimiento.tag] += movimiento.importe

        self.assertEqual(importes_por_tag["336799"], Decimal("0.29"))
        self.assertEqual(importes_por_tag["000001"], Decimal("3711.14"))
        self.assertEqual(
            sum(importes_por_tag.values(), Decimal(0)), Decimal("3711.43")
        )

    def test_prorratea_bonificacion_sin_coincidencia_exacta(self) -> None:
        texto = "\n".join(
            (
                "AUSA",
                "SI900000000001-HN 100,00",
                "SI900000000002-HN 300,00",
                "1 Bonificacion x % 40,00-",
            )
        )

        movimientos = self.procesador.extraer_movimientos(
            texto, "AUSA", "factura.pdf"
        )
        importes_por_tag: dict[str, Decimal] = defaultdict(Decimal)
        for movimiento in movimientos:
            importes_por_tag[movimiento.tag] += movimiento.importe

        self.assertEqual(importes_por_tag["000001"], Decimal("90.00"))
        self.assertEqual(importes_por_tag["000002"], Decimal("270.00"))

    def test_detecta_aubasa_y_prorratea_gastos_y_bonificacion(self) -> None:
        texto = "\n".join(
            (
                "AUTOPISTAS de BUENOS AIRES S.A.",
                "1 GASTOS ADMINISTRATIVOS 12.40 "
                "1 PEAJE DOCK SUD-CAT.2 SI900000000001 100.00",
                "2 PEAJE DOCK SUD-CAT.2 SI900000000002 300.00 "
                "BONIFICACION GS. ADMINIST. 0.01",
            )
        )

        proveedor = self.procesador.detectar_proveedor(texto, "factura.pdf")
        movimientos = self.procesador.extraer_movimientos(
            texto, proveedor, "factura.pdf"
        )
        importes_por_tag: dict[str, Decimal] = defaultdict(Decimal)
        for movimiento in movimientos:
            importes_por_tag[movimiento.tag] += movimiento.importe

        self.assertEqual(proveedor, "AUBASA")
        self.assertEqual(importes_por_tag["000001"], Decimal("103.10"))
        self.assertEqual(importes_por_tag["000002"], Decimal("309.31"))
        self.assertEqual(
            sum(importes_por_tag.values(), Decimal(0)), Decimal("412.41")
        )

    def test_extrae_impuestos_separados_de_resumenes_de_factura(self) -> None:
        casos = (
            (
                "AUSA",
                "Gravado No Gravado IVA RG.212 RG 3337 IIBB CEF\n"
                "582.020,03 0,68 122.224,19 17.460,60 5.820,22 58.202,00",
                Decimal("122224.19"),
                None,
                None,
                Decimal("5820.22"),
            ),
            (
                "AUSA",
                "Gravado No Gravado IVA RG.212 RG 3337 IIBB CEF\n"
                "384.175,17 0,27 80.676,75 11.525,26 3.841,74 38.417,51",
                Decimal("80676.75"),
                None,
                None,
                Decimal("3841.74"),
            ),
            (
                "AUBASA",
                "Subtotal IVA IVA Resp.No Inscr. IVA RG.3337 Percepcion II.BB. TOTAL\n"
                "26.536,59\n"
                "1.895.470,78 398.048,87 0,00 56.864,12 Bs.As. "
                "7.581,88 2.376.920,36\nCABA 18.954,71",
                Decimal("398048.87"),
                Decimal("7581.88"),
                Decimal("18954.71"),
                None,
            ),
            (
                "DEL OESTE",
                "Subtotal IVA Resp.Inscripto IVA Resp.No Inscr. "
                "Percepcion IIBB PCIA Percepcion IB CABA TOTAL\n"
                "156.435,16 32.851,39 0,00 625,74 1.564,35 191.476,64",
                Decimal("32851.39"),
                Decimal("625.74"),
                Decimal("1564.35"),
                None,
            ),
            (
                "DEL SOL",
                "168.759,25 1.687,59 170.446,84 35.439,44 0,00 0,00 "
                "675,04 5.062,78 211.624,10\n"
                "Subtotal Perc. IB CABA Res Subtotal IVA Inscripto IVA no Insc. "
                "RAE* Perc. IB BsAs Perc. IVA R.G.\n"
                "939 AGIP 21.00 % 10.50 % D.N.38/95 D.G.I. 3337/91 TOTAL",
                Decimal("35439.44"),
                Decimal("675.04"),
                Decimal("1687.59"),
                None,
            ),
            (
                "CEAMSE",
                "SUBTOTAL IMPUESTOS SUBTOTAL IVA INSCRIPTO IVA NO INSC. "
                "PERCEPCION PERCEPCION TOTAL\n"
                "21.00 % 10.50 % IVA 3.0 % IB.BS.AS.\n"
                "48.191,73 0,00 48.191,73 10.120,27 0,00 1.445,75 "
                "192,77 59.950,52",
                Decimal("10120.27"),
                Decimal("192.77"),
                None,
                None,
            ),
        )
        for proveedor, texto, iva, iibb_bsas, iibb_caba, iibb_sin_jurisdiccion in casos:
            with self.subTest(proveedor=proveedor):
                impuestos = self.procesador.extraer_impuestos(
                    texto, proveedor, "factura.pdf"
                )
                self.assertEqual(impuestos.iva, iva)
                self.assertEqual(
                    impuestos.ingresos_brutos_buenos_aires, iibb_bsas
                )
                self.assertEqual(impuestos.ingresos_brutos_caba, iibb_caba)
                self.assertEqual(
                    impuestos.ingresos_brutos_sin_jurisdiccion,
                    iibb_sin_jurisdiccion,
                )

    def test_extrae_fecha_hora_cantidad_y_ubicacion_del_pase(self) -> None:
        movimientos = self.procesador.extraer_movimientos(
            "15/10/2026 13:47 2 PEAJE DOCK SUD-CAT.2 "
            "SI900000000001 100,00",
            "AUBASA",
            "factura.pdf",
        )

        self.assertEqual(len(movimientos), 1)
        self.assertEqual(movimientos[0].fecha_pase, date(2026, 10, 15))
        self.assertEqual(movimientos[0].hora_pase, time(13, 47))
        self.assertEqual(movimientos[0].ubicacion, "DOCK SUD (CAT.2)")
        self.assertEqual(movimientos[0].cantidad_pasadas, 2)

    def test_asigna_la_cantidad_a_cada_tag_en_lineas_aubasa_agrupadas(self) -> None:
        movimientos = self.procesador.extraer_movimientos(
            "1 PEAJE DOCK SUD-CAT.2 SI900000000001 100,00 "
            "3 PEAJE DOCK SUD-CAT.3 SI900000000002 300,00",
            "AUBASA",
            "factura.pdf",
        )

        self.assertEqual([movimiento.cantidad_pasadas for movimiento in movimientos], [1, 3])
        self.assertEqual(
            [movimiento.ubicacion for movimiento in movimientos],
            ["DOCK SUD (CAT.2)", "DOCK SUD (CAT.3)"],
        )

    def test_extrae_ubicaciones_sin_categoria_en_varios_formatos(self) -> None:
        casos = (
            (
                "DEL OESTE",
                "1 ACCESO OESTE SI9000000001 100,00",
                "ACCESO OESTE",
            ),
            (
                "AUBASA",
                "1 RUTA 2 SI900000000001 100,00",
                "RUTA 2",
            ),
            (
                "AUBASA",
                "1 CARGO 12.40 1 PEAJE DOCK SUD "
                "SI900000000001 100,00",
                "DOCK SUD",
            ),
            (
                "CEAMSE",
                "1 ESTACION RUTA 3 SI900000000001\n"
                "TRANSACCIONES TELEPASE 100,00",
                "ESTACION RUTA 3",
            ),
            (
                "DEL SOL",
                "1 RAMAL PILAR SI900000000001\nPASADAS 100,00",
                "RAMAL PILAR",
            ),
        )
        for proveedor, texto, ubicacion in casos:
            with self.subTest(proveedor=proveedor, texto=texto):
                movimientos = self.procesador.extraer_movimientos(
                    texto, proveedor, "factura.pdf"
                )

                self.assertEqual(len(movimientos), 1)
                self.assertEqual(movimientos[0].ubicacion, ubicacion)

    def test_extrae_ubicaciones_de_detalles_reales_de_autopistas_del_sol(self) -> None:
        texto = "\n".join(
            (
                "SI9093049851",
                "2 PILAR PASADAS HP - CAT 6 7887,52",
                "5 CAMPANA PASADAS - CAT 6 16432,20",
                "6 CAMPANA PASADAS HP - CAT 6 23662,56",
            )
        )

        movimientos = self.procesador.extraer_movimientos(
            texto, "DEL SOL", "705052.pdf"
        )

        self.assertEqual(
            [movimiento.ubicacion for movimiento in movimientos],
            [
                "PILAR PASADAS HP (CAT.6)",
                "CAMPANA PASADAS (CAT.6)",
                "CAMPANA PASADAS HP (CAT.6)",
            ],
        )

    def test_no_confunde_numero_de_ruta_del_sol_con_cantidad_de_pasadas(self) -> None:
        movimientos = self.procesador.extraer_movimientos(
            "SI9093049851\n"
            "1 RUTA 197 PASADAS HP - CAT 6 25,76\n"
            "1 RUTA 202 PASADAS HP - CAT 6 31,00",
            "DEL SOL",
            "factura.pdf",
        )

        self.assertEqual(
            [movimiento.cantidad_pasadas for movimiento in movimientos],
            [1, 1],
        )
        self.assertEqual(
            [movimiento.ubicacion for movimiento in movimientos],
            [
                "RUTA 197 PASADAS HP (CAT.6)",
                "RUTA 202 PASADAS HP (CAT.6)",
            ],
        )

    def test_ceamse_no_infiere_una_plaza_a_partir_de_la_categoria(self) -> None:
        movimientos = self.procesador.extraer_movimientos(
            "SI9093049851\n"
            "2 TRANSACCIONES TELEPASE - CAT 4 13884,30",
            "CEAMSE",
            "factura.pdf",
        )

        self.assertEqual(len(movimientos), 1)
        self.assertIsNone(movimientos[0].ubicacion)
        self.assertEqual(movimientos[0].cantidad_pasadas, 2)

    def test_extrae_ubicaciones_de_detalles_reales_de_aubasa(self) -> None:
        texto = "\n".join(
            (
                "1 GASTOS ADMINISTRATIVOS 12.40 4 "
                "PEAJE DOCK SUD-CAT.6 SI9093049851 39587.28",
                "6 H.PICO DOCK SUD-CAT.6 SI9093049851 74226.24 "
                "2 H.PICO DOCK SUD-CAT.6 SI9093064609 24742.08",
            )
        )

        movimientos = self.procesador.extraer_movimientos(
            texto, "AUBASA", "factura.pdf"
        )
        pasadas = [movimiento for movimiento in movimientos if movimiento.es_pasada]

        self.assertEqual(
            [movimiento.ubicacion for movimiento in pasadas],
            [
                "DOCK SUD (CAT.6)",
                "H.PICO DOCK SUD (CAT.6)",
                "H.PICO DOCK SUD (CAT.6)",
            ],
        )

    def test_no_confunde_fecha_de_factura_con_fecha_del_pase(self) -> None:
        movimientos = self.procesador.extraer_movimientos(
            "2 PEAJE DOCK SUD-CAT.2 SI900000000001 100,00",
            "AUBASA",
            "factura.pdf",
        )

        self.assertEqual(movimientos[0].fecha_pase, None)
        self.assertEqual(movimientos[0].hora_pase, None)


class LibroExcelFacturaTest(unittest.TestCase):
    def test_iibb_total_conserva_el_valor_de_una_sola_jurisdiccion(self) -> None:
        impuesto = ImpuestosFactura(
            "123456",
            "AUSA",
            Decimal("12.34"),
            None,
            Decimal("4.56"),
        )

        self.assertEqual(impuesto.ingresos_brutos_total, Decimal("4.56"))
        self.assertEqual(impuesto.campos_no_identificados, ())

    def test_reutiliza_facturas_con_prefijos_distintos(self) -> None:
        casos = (
            ("123034", "5009-02123034"),
            ("480658", "00050-05480658"),
            ("552751", "0758-00552751"),
        )
        for factura_guardada, factura_pdf in casos:
            with self.subTest(factura_pdf=factura_pdf):
                hoja = Workbook().active
                hoja.cell(5, 2).value = "MES DE OCTUBRE"
                hoja.cell(5, 3).value = factura_guardada
                hoja.cell(5, 5).value = "SUBTOTAL"

                columna = LibroExcel.registrar_factura_mes(
                    hoja, factura_pdf, {}
                )

                self.assertEqual(columna, 3)
                self.assertEqual(hoja.cell(5, 3).value, factura_guardada)

    def test_suma_iibb_buenos_aires_y_caba_en_una_celda(self) -> None:
        libro = Workbook()
        hoja = libro.active
        hoja.title = "AUSA"
        hoja.cell(5, 2).value = "MES DE OCTUBRE"
        hoja.cell(5, 3).value = "123456"
        hoja.cell(5, 4).value = "SUBTOTAL"
        hoja.cell(14, 2).value = "TOTAL"
        hoja.cell(14, 3).value = "=C7+C9+C10+C11+C12+C13"

        resumen = libro.create_sheet("RESUMEN CUENTAS 2025")
        resumen.cell(7, 3).value = "=AUSA!C7"
        resumen.cell(14, 2).value = "TOTAL"
        resumen.cell(14, 3).value = "=C7+C9+C10"
        resumen.cell(14, 4).value = "=SUM(C14:C14)"

        LibroExcel.preparar_filas_impuestos(libro)
        LibroExcel.cargar_impuestos(
            libro,
            [
                ImpuestosFactura(
                    "123456",
                    "AUSA",
                    Decimal("12.34"),
                    Decimal("1.23"),
                    Decimal("4.56"),
                )
            ],
        )

        self.assertEqual(hoja.cell(9, 3).value, Decimal("12.34"))
        self.assertEqual(hoja.cell(10, 3).value, Decimal("5.79"))
        self.assertEqual(hoja.cell(10, 2).value, "INGRESOS BRUTOS")
        self.assertEqual(hoja.cell(14, 2).value, "TOTAL")
        self.assertEqual(hoja.cell(14, 3).value, "=C7+C9+C10+C11+C12+C13")
        self.assertEqual(resumen.cell(10, 2).value, "INGRESOS BRUTOS")
        self.assertEqual(resumen.cell(14, 3).value, "=C7+C9+C10")
        self.assertEqual(resumen.cell(14, 4).value, "=SUM(C14:C14)")

        hoja_impuestos = libro["IMPUESTOS POR FACTURA"]
        self.assertEqual(hoja_impuestos.cell(1, 4).value, "IIBB")
        self.assertEqual(hoja_impuestos.cell(2, 4).value, Decimal("5.79"))

    def test_registra_iibb_ausa_sin_jurisdiccion_en_fila_consolidada(self) -> None:
        texto = (
            "AUTOPISTAS URBANAS S.A.\n"
            "FACTURA 5009-02119830\n"
            "Gravado No Gravado IVA RG.212 RG 3337 IIBB CEF\n"
            "384.175,17 0,27 80.676,75 11.525,26 3.841,74 38.417,51"
        )
        impuesto = ProcesadorPDF.extraer_impuestos(
            texto, "AUSA", "AUSA-20260923-5009A02119830.pdf"
        )
        libro = Workbook()
        hoja = libro.active
        hoja.title = "AUSA"
        hoja.cell(5, 2).value = "MES DE OCTUBRE"
        hoja.cell(5, 4).value = "SUBTOTAL"

        LibroExcel.cargar_impuestos(libro, [impuesto])

        self.assertEqual(impuesto.ingresos_brutos_total, Decimal("3841.74"))
        self.assertEqual(hoja.cell(10, 3).value, Decimal("3841.74"))
        detalle = libro["IMPUESTOS POR FACTURA"]
        self.assertEqual(detalle.cell(2, 4).value, Decimal("3841.74"))


if __name__ == "__main__":
    unittest.main()
