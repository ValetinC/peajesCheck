import argparse
from datetime import date
from pathlib import Path
from typing import Sequence

from openpyxl import load_workbook

from .configuracion import DIRECTORIO_PROYECTO, PLANTILLA_PREDETERMINADA
from .libro_excel import LibroExcel
from .modelos import ImpuestosFactura, Movimiento, ResultadoProcesamiento
from .procesador_pdf import ProcesadorPDF
from .procesador_telepeaje import ProcesadorTelepeaje
from .utilidades import nombre_salida_mes_actual, siguiente_ruta_disponible


class Main:
    @staticmethod
    def crear_argumentos() -> argparse.ArgumentParser:
        parser = argparse.ArgumentParser()
        parser.add_argument(
            "--pdf-dir",
            default=str(DIRECTORIO_PROYECTO / "facturas"),
            help="Carpeta con facturas PDF (por defecto: ./facturas)",
        )
        parser.add_argument(
            "--plantilla",
            default=str(PLANTILLA_PREDETERMINADA),
            help=(
                "Excel base con la relación TAG/patente "
                "(por defecto, la plantilla incluida)"
            ),
        )
        parser.add_argument(
            "--salida",
            default=None,
            help="Excel de salida (por defecto: PEAJES MES AÑO.xlsx)",
        )
        parser.add_argument(
            "--telepeaje-xlsx",
            nargs="+",
            default=None,
            help="Uno o varios reportes Excel de consumos Telepeaje",
        )
        return parser

    @staticmethod
    def ejecutar(args: argparse.Namespace) -> ResultadoProcesamiento:
        fecha = date.today()
        carpeta = Path(args.pdf_dir).expanduser()
        reportes_telepeaje = getattr(args, "telepeaje_xlsx", None)
        if isinstance(reportes_telepeaje, (str, Path)):
            reportes_telepeaje = [reportes_telepeaje]
        rutas_telepeaje = [
            Path(reporte).expanduser() for reporte in (reportes_telepeaje or [])
        ]
        plantilla = Path(args.plantilla).expanduser()
        salida = (
            Path(args.salida).expanduser()
            if args.salida
            else DIRECTORIO_PROYECTO / nombre_salida_mes_actual(fecha)
        )
        if not carpeta.is_absolute():
            carpeta = DIRECTORIO_PROYECTO / carpeta
        if not plantilla.is_absolute():
            plantilla = DIRECTORIO_PROYECTO / plantilla
        if not salida.is_absolute():
            salida = DIRECTORIO_PROYECTO / salida
        if not args.salida:
            if salida.resolve() == plantilla.resolve():
                salida = salida.with_name(
                    f"{salida.stem} - CLASIFICADO{salida.suffix}"
                )
            salida = siguiente_ruta_disponible(salida)

        if not carpeta.is_dir() and not rutas_telepeaje:
            raise SystemExit(f"No existe la carpeta de facturas: {carpeta.resolve()}")
        if not plantilla.is_file():
            raise SystemExit(f"No existe la plantilla Excel: {plantilla.resolve()}")
        rutas_telepeaje = [
            ruta if ruta.is_absolute() else DIRECTORIO_PROYECTO / ruta
            for ruta in rutas_telepeaje
        ]
        for ruta in rutas_telepeaje:
            if not ruta.is_file():
                raise SystemExit(f"No existe el reporte Telepeaje: {ruta.resolve()}")
        if salida.resolve() == plantilla.resolve():
            raise SystemExit("La ruta de salida no puede ser la misma que la plantilla.")

        archivos = sorted(
            archivo
            for archivo in (
                carpeta.iterdir() if carpeta.is_dir() else ()
            )
            if archivo.is_file()
            and archivo.suffix.casefold() == ".pdf"
        )
        if not archivos and not rutas_telepeaje:
            raise SystemExit(f"No hay archivos PDF en {carpeta.resolve()}")

        movimientos_telepeaje: list[Movimiento] = []
        for ruta_telepeaje in rutas_telepeaje:
            try:
                movimientos_telepeaje.extend(
                    ProcesadorTelepeaje.extraer_movimientos(ruta_telepeaje)
                )
            except Exception as exc:
                raise SystemExit(
                    f"No se pudo procesar el reporte Telepeaje "
                    f"'{ruta_telepeaje.name}': {exc}"
                ) from exc

        libro = load_workbook(plantilla)
        libro_valores = load_workbook(plantilla, data_only=True)
        cuentas_web = getattr(args, "cuentas", None)
        if cuentas_web is not None:
            if not isinstance(cuentas_web, list):
                raise SystemExit("Las cuentas enviadas desde la interfaz no son válidas.")
            LibroExcel.reemplazar_cuentas(libro, cuentas_web)
            LibroExcel.reemplazar_cuentas(libro_valores, cuentas_web)
        mapa = LibroExcel.cargar_mapa_vehiculos(libro_valores)
        cuentas = LibroExcel.cargar_cuentas(libro_valores)
        libro_valores.close()
        LibroExcel.actualizar_periodo(libro, plantilla, fecha)
        LibroExcel.preparar_filas_impuestos(libro)
        procesador = ProcesadorPDF()
        movimientos_totales: list[Movimiento] = list(movimientos_telepeaje)
        impuestos_totales: list[ImpuestosFactura] = []
        errores: list[tuple[str, str]] = []

        for pdf in archivos:
            try:
                texto = procesador.leer(pdf)
                proveedor = procesador.detectar_proveedor(texto, pdf.name)
                impuestos_totales.append(
                    procesador.extraer_impuestos(texto, proveedor, pdf.name)
                )
                movimientos = procesador.extraer_movimientos(
                    texto, proveedor, pdf.name
                )
                movimientos_totales.extend(movimientos)
                if not movimientos:
                    errores.append(
                        (pdf.name, "No se encontraron consumos reconocidos con importe.")
                    )
            except Exception as exc:
                errores.append((pdf.name, str(exc)))

        LibroExcel.actualizar_resumen_cuentas(
            libro,
            movimientos_totales,
            cuentas,
            mapa,
            impuestos_totales,
        )
        LibroExcel.limpiar_consumos(libro)
        sin_mapeo = LibroExcel.cargar_movimientos(
            libro,
            movimientos_totales,
            mapa,
            impuestos_totales,
            cuentas,
        )
        LibroExcel.cargar_impuestos(libro, impuestos_totales)
        LibroExcel.cargar_detalle_pasadas(libro, movimientos_totales, mapa)
        libro.calculation.fullCalcOnLoad = True
        libro.calculation.forceFullCalc = True
        libro.calculation.calcMode = "auto"
        try:
            libro.save(salida)
        except PermissionError as exc:
            raise SystemExit(
                f"No se pudo guardar '{salida}'. Si el archivo está abierto en Excel, "
                "ciérralo o selecciona otra ruta con --salida."
            ) from exc
        finally:
            libro.close()
        print(f"Listo: {salida}")
        print(
            f"Movimientos cargados: {len(movimientos_totales)} | "
            f"sin dominio asignado: {sin_mapeo} | incidencias: {len(errores)}"
        )
        for archivo, observacion in errores:
            print(f"ERROR - {archivo}: {observacion}")
        return ResultadoProcesamiento(
            salida=salida,
            movimientos_cargados=len(movimientos_totales),
            sin_dominio=sin_mapeo,
            errores=tuple(errores),
        )

    @classmethod
    def main(cls, argv: Sequence[str] | None = None) -> int:
        argumentos = cls.crear_argumentos().parse_args(argv)
        cls.ejecutar(argumentos)
        return 0


if __name__ == "__main__":
    raise SystemExit(Main.main())
