from __future__ import annotations

import logging
import hashlib
import os
import re
import shutil
import unicodedata
from dataclasses import dataclass
from pathlib import Path
from typing import Iterable

from .config import AppConfig, PdfConfig


LOGGER = logging.getLogger(__name__)

XL_TYPE_PDF = 0
XL_QUALITY_STANDARD = 0
XL_LANDSCAPE = 2
XL_PORTRAIT = 1
XL_PAPER = {
    "carta": 1,
    "letter": 1,
    "a4": 9,
    "oficio": 5,
    "legal": 5,
}
MAX_OUTPUT_FILENAME_LENGTH = 180
MSO_FALSE = 0
MSO_TRUE = -1
XL_MOVE_AND_SIZE = 1


@dataclass(frozen=True)
class ConversionResult:
    excel_origen: Path
    excel_extraido: Path | None
    pdf_generado: Path | None
    estado: str
    mensaje: str = ""


@dataclass(frozen=True)
class BatchResult:
    total: int
    convertidos: int
    omitidos: int
    errores: int
    resultados: list[ConversionResult]


def run_batch(config: AppConfig) -> BatchResult:
    _validate_config(config)
    excel_files = list(_find_excel_files(config))

    extracted_root = config.carpeta_salida / "excel_extraidos"
    pdf_root = config.carpeta_salida / "pdf_convertidos"
    extracted_root.mkdir(parents=True, exist_ok=True)
    pdf_root.mkdir(parents=True, exist_ok=True)

    if not excel_files:
        return BatchResult(total=0, convertidos=0, omitidos=0, errores=0, resultados=[])

    try:
        import pythoncom
        from win32com.client import DispatchEx
    except ImportError as exc:
        raise RuntimeError(
            "Falta pywin32. Instala dependencias con: python -m pip install -r requirements.txt"
        ) from exc

    results: list[ConversionResult] = []
    pythoncom.CoInitialize()
    excel = None
    try:
        excel = DispatchEx("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False
        excel.AskToUpdateLinks = False

        for excel_path in excel_files:
            result = _process_one_file(excel, excel_path, config, extracted_root, pdf_root)
            results.append(result)
            _log_result(result)
    finally:
        if excel is not None:
            excel.Quit()
        pythoncom.CoUninitialize()

    converted = sum(1 for item in results if item.estado == "convertido")
    skipped = sum(1 for item in results if item.estado == "omitido")
    errors = sum(1 for item in results if item.estado == "error")
    return BatchResult(
        total=len(results),
        convertidos=converted,
        omitidos=skipped,
        errores=errors,
        resultados=results,
    )


def _validate_config(config: AppConfig) -> None:
    placeholder_paths = [
        str(config.one_drive_origen),
        str(config.carpeta_salida),
        str(config.firma_imagen or ""),
    ]
    if any("TU_USUARIO" in value for value in placeholder_paths):
        one_drive_hint = (
            os.environ.get("OneDriveCommercial")
            or os.environ.get("OneDrive")
            or os.environ.get("OneDriveConsumer")
            or "C:/Users/cabra/OneDrive"
        )
        raise ValueError(
            "config.json todavia tiene rutas de ejemplo con TU_USUARIO. "
            f"Abre config.json y usa tu ruta real de OneDrive, por ejemplo: {one_drive_hint}"
        )

    if not config.one_drive_origen.exists():
        raise FileNotFoundError(f"No existe la carpeta origen: {config.one_drive_origen}")
    if not config.one_drive_origen.is_dir():
        raise NotADirectoryError(f"La ruta origen no es una carpeta: {config.one_drive_origen}")
    if config.pdf.firma.habilitada:
        if config.firma_imagen is None:
            raise ValueError("La firma esta habilitada, pero firma_imagen no esta configurada.")
        if not config.firma_imagen.exists():
            raise FileNotFoundError(f"No existe la imagen de firma: {config.firma_imagen}")


def _find_excel_files(config: AppConfig) -> Iterable[Path]:
    iterator = config.one_drive_origen.rglob("*") if config.incluir_subcarpetas else config.one_drive_origen.glob("*")
    for path in iterator:
        if not path.is_file():
            continue
        if path.name.startswith("~$"):
            continue
        if path.suffix.lower() in config.formatos_excel:
            yield path


def _process_one_file(excel, excel_path: Path, config: AppConfig, extracted_root: Path, pdf_root: Path) -> ConversionResult:
    relative_path = _relative_output_path(excel_path, config)
    extracted_path = extracted_root / relative_path
    pdf_path = (pdf_root / relative_path).with_suffix(".pdf")

    if not config.sobrescribir and pdf_path.exists():
        return ConversionResult(
            excel_origen=excel_path,
            excel_extraido=extracted_path if extracted_path.exists() else None,
            pdf_generado=pdf_path,
            estado="omitido",
            mensaje="El PDF ya existe y sobrescribir=false.",
        )

    try:
        source_for_conversion = excel_path
        if config.copiar_excel_original:
            extracted_path.parent.mkdir(parents=True, exist_ok=True)
            if config.sobrescribir or not extracted_path.exists():
                shutil.copy2(excel_path, extracted_path)
            source_for_conversion = extracted_path

        pdf_path.parent.mkdir(parents=True, exist_ok=True)
        if config.sobrescribir and pdf_path.exists():
            pdf_path.unlink()
        _export_excel_to_pdf(excel, source_for_conversion, pdf_path, config)

        return ConversionResult(
            excel_origen=excel_path,
            excel_extraido=extracted_path if config.copiar_excel_original else None,
            pdf_generado=pdf_path,
            estado="convertido",
        )
    except Exception as exc:  # noqa: BLE001 - batch conversion must continue with the next file.
        return ConversionResult(
            excel_origen=excel_path,
            excel_extraido=extracted_path if extracted_path.exists() else None,
            pdf_generado=pdf_path if pdf_path.exists() else None,
            estado="error",
            mensaje=str(exc),
        )


def _relative_output_path(excel_path: Path, config: AppConfig) -> Path:
    relative_path = excel_path.relative_to(config.one_drive_origen) if config.incluir_subcarpetas else Path(excel_path.name)
    if config.salida_en_una_carpeta:
        return _flatten_output_path(relative_path, config.nombre_archivo_con_ruta)
    return relative_path


def _flatten_output_path(relative_path: Path, include_source_route: bool) -> Path:
    route_parts = list(relative_path.parent.parts) if include_source_route else []
    name_parts = [*route_parts, relative_path.stem]
    raw_stem = " - ".join(part for part in name_parts if part and part != ".")
    safe_stem = _safe_filename_stem(raw_stem)
    limited_stem = _limit_filename_stem(safe_stem, relative_path.suffix, str(relative_path))
    return Path(f"{limited_stem}{relative_path.suffix}")


def _safe_filename_stem(value: str) -> str:
    cleaned = re.sub(r'[<>:"/\\|?*\x00-\x1f]+', " - ", value)
    cleaned = re.sub(r"\s+", " ", cleaned)
    cleaned = re.sub(r"\s+-\s+", " - ", cleaned)
    return cleaned.strip(" .-") or "archivo"


def _limit_filename_stem(stem: str, suffix: str, source_text: str) -> str:
    max_stem_length = MAX_OUTPUT_FILENAME_LENGTH - len(suffix)
    if len(stem) <= max_stem_length:
        return stem

    digest = hashlib.sha1(source_text.encode("utf-8")).hexdigest()[:8]
    suffix_text = f" - {digest}"
    keep_length = max_stem_length - len(suffix_text)
    return f"{stem[:keep_length].rstrip(' .-')}{suffix_text}"


def _export_excel_to_pdf(excel, workbook_path: Path, pdf_path: Path, config: AppConfig) -> None:
    workbook = None
    try:
        workbook = excel.Workbooks.Open(str(workbook_path), UpdateLinks=0, ReadOnly=True)
        sheet = workbook.Worksheets(1)
        _configure_page_setup(excel, sheet, config.pdf, config.firma_imagen)

        export_target = sheet if config.pdf.solo_primera_hoja else workbook
        export_target.ExportAsFixedFormat(
            Type=XL_TYPE_PDF,
            Filename=str(pdf_path),
            Quality=XL_QUALITY_STANDARD,
            IncludeDocProperties=True,
            IgnorePrintAreas=False,
            OpenAfterPublish=False,
        )
    finally:
        if workbook is not None:
            workbook.Close(SaveChanges=False)


def _configure_page_setup(excel, sheet, pdf_config: PdfConfig, signature_path: Path | None) -> None:
    page_setup = sheet.PageSetup
    page_setup.Orientation = XL_LANDSCAPE if pdf_config.orientacion == "horizontal" else XL_PORTRAIT
    page_setup.PaperSize = XL_PAPER.get(pdf_config.papel, XL_PAPER["carta"])

    if pdf_config.usar_area_usada:
        used_range = sheet.UsedRange
        page_setup.PrintArea = used_range.Address

    margins = pdf_config.margenes_pulgadas
    page_setup.LeftMargin = excel.InchesToPoints(margins.izquierdo)
    page_setup.RightMargin = excel.InchesToPoints(margins.derecho)
    page_setup.TopMargin = excel.InchesToPoints(margins.superior)
    page_setup.BottomMargin = excel.InchesToPoints(margins.inferior)
    page_setup.HeaderMargin = excel.InchesToPoints(margins.encabezado)
    page_setup.FooterMargin = excel.InchesToPoints(margins.pie)

    if pdf_config.ajustar_a_una_pagina:
        page_setup.Zoom = False
        page_setup.FitToPagesWide = 1
        page_setup.FitToPagesTall = 1

    _apply_signature(sheet, page_setup, pdf_config, signature_path)


def _apply_signature(sheet, page_setup, pdf_config: PdfConfig, signature_path: Path | None) -> None:
    signature = pdf_config.firma
    if not signature.habilitada:
        return
    if signature_path is None:
        raise ValueError("La firma esta habilitada, pero no hay ruta de firma.")

    if signature.ubicacion in {"debajo_vb_tecnico_lider", "vb_tecnico_lider", "vb_lider"}:
        _apply_signature_below_vb_leader(sheet, signature_path, signature)
        return

    picture_attr, footer_attr = _signature_target(signature.ubicacion)
    picture = getattr(page_setup, picture_attr)
    picture.Filename = str(signature_path)
    picture.Width = signature.ancho_puntos
    picture.Height = signature.alto_puntos
    setattr(page_setup, footer_attr, "&G")


def _signature_target(location: str) -> tuple[str, str]:
    targets = {
        "pie_izquierda": ("LeftFooterPicture", "LeftFooter"),
        "pie_centro": ("CenterFooterPicture", "CenterFooter"),
        "pie_derecha": ("RightFooterPicture", "RightFooter"),
        "encabezado_izquierda": ("LeftHeaderPicture", "LeftHeader"),
        "encabezado_centro": ("CenterHeaderPicture", "CenterHeader"),
        "encabezado_derecha": ("RightHeaderPicture", "RightHeader"),
    }
    if location not in targets:
        valid_locations = ", ".join(sorted(targets))
        raise ValueError(f"Ubicacion de firma no valida: {location}. Usa una de: {valid_locations}")
    return targets[location]


def _apply_signature_below_vb_leader(sheet, signature_path: Path, signature) -> None:
    header_cell = _find_vb_leader_header_cell(sheet)
    header_area = header_cell.MergeArea
    target_row = header_area.Row + header_area.Rows.Count + max(signature.fila_debajo_del_encabezado - 1, 0)
    first_column = header_area.Column
    last_column = header_area.Column + header_area.Columns.Count - 1
    target_range = sheet.Range(sheet.Cells(target_row, first_column), sheet.Cells(target_row, last_column))

    row = sheet.Rows(target_row)
    row.RowHeight = max(float(row.RowHeight), signature.alto_puntos + 4)

    width = min(signature.ancho_puntos, max(20, float(target_range.Width) - 4))
    height = signature.alto_puntos
    left = float(target_range.Left) + max((float(target_range.Width) - width) / 2, 0)
    top = float(target_range.Top) + max((float(target_range.Height) - height) / 2, 1)

    picture = sheet.Shapes.AddPicture(
        str(signature_path),
        MSO_FALSE,
        MSO_TRUE,
        left,
        top,
        width,
        height,
    )
    picture.Placement = XL_MOVE_AND_SIZE


def _find_vb_leader_header_cell(sheet):
    used_range = sheet.UsedRange
    first_row = used_range.Row
    first_column = used_range.Column
    last_row = first_row + used_range.Rows.Count - 1
    last_column = first_column + used_range.Columns.Count - 1

    for row in range(first_row, last_row + 1):
        for column in range(first_column, last_column + 1):
            cell = sheet.Cells(row, column)
            value = cell.Value
            if _is_vb_leader_label(value):
                return cell

    raise ValueError("No se encontro la celda 'VB Tecnico (Lider)' para ubicar la firma.")


def _is_vb_leader_label(value) -> bool:
    normalized = _normalize_label(value)
    compact = normalized.replace(" ", "")
    return (
        "VB" in compact
        and "TECNICO" in normalized
        and "LIDER" in normalized
    )


def _normalize_label(value) -> str:
    if value is None:
        return ""
    text = unicodedata.normalize("NFKD", str(value))
    text = "".join(char for char in text if not unicodedata.combining(char))
    text = re.sub(r"[^A-Z0-9]+", " ", text.upper())
    return f" {text.strip()} "


def _log_result(result: ConversionResult) -> None:
    if result.estado == "convertido":
        LOGGER.info("Convertido: %s -> %s", result.excel_origen.name, result.pdf_generado)
    elif result.estado == "omitido":
        LOGGER.warning("Omitido: %s. %s", result.excel_origen, result.mensaje)
    else:
        LOGGER.error("Error: %s. %s", result.excel_origen, result.mensaje)
