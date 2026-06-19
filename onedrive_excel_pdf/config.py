from __future__ import annotations

import json
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any


@dataclass(frozen=True)
class MarginsConfig:
    izquierdo: float = 0.25
    derecho: float = 0.25
    superior: float = 0.75
    inferior: float = 0.75
    encabezado: float = 0.3
    pie: float = 0.3


@dataclass(frozen=True)
class SignatureConfig:
    habilitada: bool = True
    ubicacion: str = "pie_derecha"
    ancho_puntos: float = 120
    alto_puntos: float = 45
    fila_debajo_del_encabezado: int = 1


@dataclass(frozen=True)
class PdfConfig:
    solo_primera_hoja: bool = True
    orientacion: str = "horizontal"
    papel: str = "carta"
    ajustar_a_una_pagina: bool = True
    usar_area_usada: bool = True
    margenes_pulgadas: MarginsConfig = field(default_factory=MarginsConfig)
    firma: SignatureConfig = field(default_factory=SignatureConfig)


@dataclass(frozen=True)
class AppConfig:
    one_drive_origen: Path
    carpeta_salida: Path
    firma_imagen: Path | None = None
    copiar_excel_original: bool = True
    incluir_subcarpetas: bool = False
    salida_en_una_carpeta: bool = False
    nombre_archivo_con_ruta: bool = False
    sobrescribir: bool = True
    formatos_excel: tuple[str, ...] = (".xlsx", ".xlsm", ".xls", ".xlsb")
    pdf: PdfConfig = field(default_factory=PdfConfig)


def load_config(path: Path) -> AppConfig:
    with path.open("r", encoding="utf-8") as config_file:
        raw = json.load(config_file)
    return parse_config(raw)


def parse_config(raw: dict[str, Any]) -> AppConfig:
    pdf_raw = raw.get("pdf", {})
    margins_raw = pdf_raw.get("margenes_pulgadas", {})
    signature_raw = pdf_raw.get("firma", {})

    pdf_config = PdfConfig(
        solo_primera_hoja=bool(pdf_raw.get("solo_primera_hoja", True)),
        orientacion=str(pdf_raw.get("orientacion", "horizontal")).lower(),
        papel=str(pdf_raw.get("papel", "carta")).lower(),
        ajustar_a_una_pagina=bool(pdf_raw.get("ajustar_a_una_pagina", True)),
        usar_area_usada=bool(pdf_raw.get("usar_area_usada", True)),
        margenes_pulgadas=MarginsConfig(
            izquierdo=float(margins_raw.get("izquierdo", 0.25)),
            derecho=float(margins_raw.get("derecho", 0.25)),
            superior=float(margins_raw.get("superior", 0.75)),
            inferior=float(margins_raw.get("inferior", 0.75)),
            encabezado=float(margins_raw.get("encabezado", 0.3)),
            pie=float(margins_raw.get("pie", 0.3)),
        ),
        firma=SignatureConfig(
            habilitada=bool(signature_raw.get("habilitada", True)),
            ubicacion=str(signature_raw.get("ubicacion", "pie_derecha")).lower(),
            ancho_puntos=float(signature_raw.get("ancho_puntos", 120)),
            alto_puntos=float(signature_raw.get("alto_puntos", 45)),
            fila_debajo_del_encabezado=int(signature_raw.get("fila_debajo_del_encabezado", 1)),
        ),
    )

    firma_value = raw.get("firma_imagen")
    firma_path = Path(firma_value).expanduser() if firma_value else None

    formats = raw.get("formatos_excel", [".xlsx", ".xlsm", ".xls", ".xlsb"])
    normalized_formats = tuple(_normalize_extension(item) for item in formats)

    return AppConfig(
        one_drive_origen=Path(raw["one_drive_origen"]).expanduser(),
        carpeta_salida=Path(raw["carpeta_salida"]).expanduser(),
        firma_imagen=firma_path,
        copiar_excel_original=bool(raw.get("copiar_excel_original", True)),
        incluir_subcarpetas=bool(raw.get("incluir_subcarpetas", False)),
        salida_en_una_carpeta=bool(raw.get("salida_en_una_carpeta", False)),
        nombre_archivo_con_ruta=bool(raw.get("nombre_archivo_con_ruta", False)),
        sobrescribir=bool(raw.get("sobrescribir", True)),
        formatos_excel=normalized_formats,
        pdf=pdf_config,
    )


def _normalize_extension(value: str) -> str:
    extension = str(value).strip().lower()
    if not extension.startswith("."):
        extension = f".{extension}"
    return extension
