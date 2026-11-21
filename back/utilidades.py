import re
import unicodedata
from datetime import date
from decimal import Decimal, InvalidOperation
from pathlib import Path

from .configuracion import MESES


def normalizar(texto: object) -> str:
    texto_normalizado = unicodedata.normalize("NFKD", str(texto or ""))
    texto_ascii = texto_normalizado.encode("ascii", "ignore").decode()
    return re.sub(r"[^A-Z0-9]", "", texto_ascii.upper())


def nombre_salida_mes_actual(fecha: date | None = None) -> str:
    fecha = fecha or date.today()
    return f"PEAJES {MESES[fecha.month - 1]} {fecha.year}.xlsx"


def siguiente_ruta_disponible(ruta: Path) -> Path:
    if not ruta.exists():
        return ruta
    indice = 2
    while True:
        candidata = ruta.with_name(f"{ruta.stem} ({indice}){ruta.suffix}")
        if not candidata.exists():
            return candidata
        indice += 1


def normalizar_tag(valor: object) -> str:
    """Convierte un SI o TAG a sus últimos seis dígitos."""
    if isinstance(valor, (int, float, Decimal)) and not isinstance(valor, bool):
        try:
            numero = Decimal(str(valor))
        except InvalidOperation:
            return ""
        if not numero.is_finite() or numero != numero.to_integral_value():
            return ""
        digitos = str(int(numero))
    else:
        texto = str(valor or "").strip()
        if re.fullmatch(r"[+-]?\d+(?:[.,]\d+)?(?:[eE][+-]?\d+)?", texto):
            try:
                numero = Decimal(texto.replace(",", "."))
            except InvalidOperation:
                numero = Decimal("NaN")
            if numero.is_finite():
                if numero != numero.to_integral_value():
                    return ""
                digitos = str(int(numero))
            else:
                digitos = re.sub(r"\D", "", texto)
        else:
            digitos = re.sub(r"\D", "", texto)
    return digitos[-6:].zfill(6) if digitos else ""


def importe(texto: object) -> Decimal | None:
    """Convierte importes con separadores decimales argentinos o internacionales."""
    valor = str(texto or "").strip().replace("$", "").replace(" ", "").replace("\u00a0", "")
    if not valor:
        return None

    signo = ""
    if valor[0] in "+-":
        signo, valor = valor[0], valor[1:]
    if not re.fullmatch(r"\d[\d.,]*", valor):
        return None

    if "," in valor and "." in valor:
        separador_decimal = "," if valor.rfind(",") > valor.rfind(".") else "."
        separador_miles = "." if separador_decimal == "," else ","
        valor = valor.replace(separador_miles, "").replace(separador_decimal, ".")
    elif "," in valor:
        valor = valor.replace(",", ".")

    try:
        return Decimal(signo + valor)
    except InvalidOperation:
        return None
