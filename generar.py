#!/usr/bin/env python3
"""CLI para generar documentos CTI (Calificación Técnica Industrial).

Uso:
    python generar.py ejemplos/fabrica_cajas_carton.json
    python generar.py ejemplos/fabrica_cajas_carton.json -o mi_documento.docx
"""

import argparse
import sys
from pathlib import Path

from cti_generator.config_loader import cargar_proyecto
from cti_generator.generator import CTIGenerator


def main():
    parser = argparse.ArgumentParser(
        description="Generador de Memorias Descriptivas para Calificación Técnica Industrial (CTI)",
    )
    parser.add_argument(
        "config",
        help="Ruta al archivo JSON de configuración del proyecto",
    )
    parser.add_argument(
        "-o", "--output",
        default=None,
        help="Ruta del archivo .docx de salida (por defecto: memoria_<nombre_empresa>.docx)",
    )

    args = parser.parse_args()

    config_path = Path(args.config)
    if not config_path.exists():
        print(f"Error: No se encontró el archivo de configuración: {config_path}")
        sys.exit(1)

    print(f"Cargando configuración desde: {config_path}")
    proyecto = cargar_proyecto(str(config_path))

    if args.output:
        output_path = args.output
    else:
        nombre_limpio = proyecto.empresa.nombre.lower().replace(" ", "_")
        output_path = f"memoria_{nombre_limpio}.docx"

    print(f"Generando documento para: {proyecto.empresa.nombre}")
    print(f"  Actividad: {proyecto.actividad_principal}")
    print(f"  Dirección: {proyecto.empresa.direccion}, {proyecto.empresa.comuna}")

    generator = CTIGenerator(proyecto)
    generator.generar(output_path)

    print(f"\nDocumento generado exitosamente: {output_path}")


if __name__ == "__main__":
    main()
