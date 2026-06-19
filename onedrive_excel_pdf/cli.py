from __future__ import annotations

import argparse
import logging
from dataclasses import replace
from pathlib import Path

from .config import AppConfig, load_config
from .converter import run_batch


def main() -> int:
    args = _parse_args()
    logging.basicConfig(
        level=logging.INFO,
        format="%(asctime)s | %(levelname)s | %(message)s",
        datefmt="%H:%M:%S",
    )

    if not args.config.exists():
        logging.error(
            "No existe %s. En CMD usa: copy config.example.json config.json. Luego ajusta las rutas.",
            args.config,
        )
        return 1

    config = _apply_overrides(load_config(args.config), args)
    try:
        result = run_batch(config)
    except Exception as exc:  # noqa: BLE001 - CLI should show a clean error.
        logging.error("%s", exc)
        return 1

    print()
    print("Resumen")
    print(f"  Archivos encontrados: {result.total}")
    print(f"  Convertidos: {result.convertidos}")
    print(f"  Omitidos: {result.omitidos}")
    print(f"  Errores: {result.errores}")
    print(f"  Carpeta de salida: {config.carpeta_salida}")

    return 1 if result.errores else 0


def _parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Convierte Excel de una carpeta OneDrive a PDF firmado.",
    )
    parser.add_argument(
        "--config",
        type=Path,
        default=Path("config.json"),
        help="Ruta del archivo config.json.",
    )
    parser.add_argument("--origen", type=Path, help="Carpeta origen de OneDrive.")
    parser.add_argument("--salida", type=Path, help="Carpeta donde quedaran Excel y PDF.")
    parser.add_argument("--firma", type=Path, help="Imagen de firma PNG/JPG.")
    parser.add_argument(
        "--sin-subcarpetas",
        action="store_true",
        help="Ignora subcarpetas aunque el config indique incluir_subcarpetas=true.",
    )
    parser.add_argument(
        "--con-subcarpetas",
        action="store_true",
        help="Procesa subcarpetas aunque el config indique incluir_subcarpetas=false.",
    )
    return parser.parse_args()


def _apply_overrides(config: AppConfig, args: argparse.Namespace) -> AppConfig:
    updates = {}
    if args.origen:
        updates["one_drive_origen"] = args.origen.expanduser()
    if args.salida:
        updates["carpeta_salida"] = args.salida.expanduser()
    if args.firma:
        updates["firma_imagen"] = args.firma.expanduser()
    if args.con_subcarpetas:
        updates["incluir_subcarpetas"] = True
    if args.sin_subcarpetas:
        updates["incluir_subcarpetas"] = False
    return replace(config, **updates)
