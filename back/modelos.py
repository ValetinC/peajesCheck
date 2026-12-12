from dataclasses import dataclass
from datetime import date, time
from decimal import Decimal
from pathlib import Path


@dataclass(frozen=True)
class Movimiento:
    factura: str
    proveedor: str
    tag: str
    importe: Decimal
    descripcion: str
    fecha_pase: date | None = None
    hora_pase: time | None = None
    ubicacion: str | None = None
    cantidad_pasadas: int | None = None
    es_pasada: bool = True
    dominio: str | None = None


@dataclass(frozen=True)
class ImpuestosFactura:
    factura: str
    proveedor: str
    iva: Decimal | None
    ingresos_brutos_buenos_aires: Decimal | None
    ingresos_brutos_caba: Decimal | None
    ingresos_brutos_sin_jurisdiccion: Decimal | None = None

    @property
    def ingresos_brutos_total(self) -> Decimal | None:
        importes = (
            self.ingresos_brutos_buenos_aires,
            self.ingresos_brutos_caba,
            self.ingresos_brutos_sin_jurisdiccion,
        )
        if all(importe is None for importe in importes):
            return None
        return sum(
            (importe for importe in importes if importe is not None),
            Decimal(0),
        )

    @property
    def campos_no_identificados(self) -> tuple[str, ...]:
        campos = []
        if self.iva is None:
            campos.append("IVA")
        if self.ingresos_brutos_total is None:
            campos.append("IIBB")
        return tuple(campos)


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
