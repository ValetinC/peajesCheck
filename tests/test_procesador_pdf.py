import unittest
from collections import defaultdict
from decimal import Decimal

from openpyxl import Workbook

from back.libro_excel import LibroExcel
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


class LibroExcelFacturaTest(unittest.TestCase):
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


if __name__ == "__main__":
    unittest.main()
