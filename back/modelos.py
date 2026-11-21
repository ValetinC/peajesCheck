from dataclasses import dataclass
from decimal import Decimal
from pathlib import Path


@dataclass(frozen=True)
class Movimiento:
    factura: str
    proveedor: str
    tag: str
    importe: Decimal
    descripcion: str


@dataclass(frozen=True)
class CuentaVehiculo:
    tarjeta: object
    tag: object
    dominio: object
    cuenta: object
    chofer: object
    observaciones: object


@dataclass(frozen=True)
class ResultadoProcesamiento:
    salida: Path
    movimientos_cargados: int
    sin_dominio: int
    errores: tuple[tuple[str, str], ...]
