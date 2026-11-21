#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Punto de entrada compatible del clasificador de peajes."""

from back.configuracion import (
    COLUMNAS_PROVEEDOR,
    DIRECTORIO_PROYECTO,
    FILAS_ENCABEZADO,
    MESES,
    PROVEEDORES,
)
from back.libro_excel import LibroExcel
from back.main import Main
from back.modelos import CuentaVehiculo, Movimiento
from back.procesador_pdf import ProcesadorPDF
from back.utilidades import (
    importe,
    nombre_salida_mes_actual,
    normalizar,
    normalizar_tag,
    siguiente_ruta_disponible,
)

__all__ = [
    "COLUMNAS_PROVEEDOR",
    "CuentaVehiculo",
    "DIRECTORIO_PROYECTO",
    "FILAS_ENCABEZADO",
    "LibroExcel",
    "MESES",
    "Main",
    "Movimiento",
    "PROVEEDORES",
    "ProcesadorPDF",
    "importe",
    "nombre_salida_mes_actual",
    "normalizar",
    "normalizar_tag",
    "siguiente_ruta_disponible",
]


if __name__ == "__main__":
    raise SystemExit(Main.main())
