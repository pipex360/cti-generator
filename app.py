#!/usr/bin/env python3
"""Aplicación web para generar documentos CTI."""

import io
import json
import tempfile
from pathlib import Path

from flask import Flask, render_template, request, send_file, jsonify

from cti_generator.models import (
    ProyectoCTI,
    Empresa,
    Instalacion,
    MateriaPrima,
    Maquinaria,
    FlujoCamion,
    SubActividad,
)
from cti_generator.generator import CTIGenerator

app = Flask(__name__)


@app.route("/")
def index():
    """Página principal con el formulario."""
    return render_template("index.html")


@app.route("/generar", methods=["POST"])
def generar():
    """Recibe los datos del formulario y genera el documento .docx."""
    try:
        data = request.get_json()

        empresa = Empresa(
            nombre=data.get("empresa_nombre", ""),
            rut=data.get("empresa_rut", ""),
            direccion=data.get("empresa_direccion", ""),
            comuna=data.get("empresa_comuna", ""),
            region=data.get("empresa_region", ""),
        )

        instalacion = Instalacion(
            superficie_terreno=data.get("superficie_terreno", ""),
            superficie_construida=data.get("superficie_construida", ""),
            coordenadas_gps=data.get("coordenadas_gps", ""),
            descripcion_ubicacion=data.get("descripcion_ubicacion", ""),
        )

        # Materias primas
        materias_primas = []
        mp_list = data.get("materias_primas", [])
        for i, mp in enumerate(mp_list):
            if mp.get("nombre"):
                materias_primas.append(MateriaPrima(
                    numero=i + 1,
                    tipo=mp.get("tipo", "Materia prima"),
                    nombre=mp["nombre"],
                    cantidad_kg=mp.get("cantidad_kg", ""),
                    tipo_almacenamiento=mp.get("tipo_almacenamiento", ""),
                ))

        # Maquinarias
        maquinarias = []
        maq_list = data.get("maquinarias", [])
        for maq in maq_list:
            if maq.get("nombre"):
                maquinarias.append(Maquinaria(
                    instalacion=maq.get("instalacion", ""),
                    nombre=maq["nombre"],
                    numero=int(maq.get("numero", 1)),
                ))

        # Etapas del proceso
        etapas_proceso = []
        etapas_list = data.get("etapas_proceso", [])
        for etapa in etapas_list:
            if etapa.get("titulo"):
                items = [item.strip() for item in etapa.get("items", "").split("\n") if item.strip()]
                etapas_proceso.append(SubActividad(titulo=etapa["titulo"], items=items))

        # Flujo de camiones
        flujo_camiones = []
        fc_list = data.get("flujo_camiones", [])
        for fc in fc_list:
            if fc.get("horario"):
                flujo_camiones.append(FlujoCamion(
                    horario=fc["horario"],
                    cantidad=fc.get("cantidad", ""),
                    operacion=fc.get("operacion", ""),
                    tiempo_estimado=fc.get("tiempo_estimado", ""),
                    carga_promedio=fc.get("carga_promedio", ""),
                ))

        # Extintores
        extintores_desc = [
            item.strip()
            for item in data.get("extintores_descripcion", "").split("\n")
            if item.strip()
        ]

        proyecto = ProyectoCTI(
            empresa=empresa,
            instalacion=instalacion,
            codigo_documento=data.get("codigo_documento", ""),
            actividad_principal=data.get("actividad_principal", ""),
            personal_total=int(data.get("personal_total", 0) or 0),
            horario_trabajo=data.get("horario_trabajo", ""),
            descripcion_actividad=data.get("descripcion_actividad", ""),
            descripcion_procesos=[p for p in [data.get("descripcion_procesos", "")] if p],
            etapas_proceso=etapas_proceso,
            materias_primas=materias_primas,
            maquinarias=maquinarias,
            flujo_camiones=flujo_camiones,
            almacenamiento_racks=data.get("almacenamiento_racks", ""),
            almacenamiento_piso=data.get("almacenamiento_piso", ""),
            extintores_descripcion=extintores_desc,
            furgonetas_diarias=int(data.get("furgonetas_diarias", 0) or 0),
            carga_total_diaria=data.get("carga_total_diaria", ""),
        )

        # Generar documento en memoria
        generator = CTIGenerator(proyecto)
        with tempfile.NamedTemporaryFile(suffix=".docx", delete=False) as tmp:
            generator.generar(tmp.name)
            tmp.seek(0)

        nombre_archivo = f"Memoria_{empresa.nombre.replace(' ', '_')}.docx"

        return send_file(
            tmp.name,
            as_attachment=True,
            download_name=nombre_archivo,
            mimetype="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        )

    except Exception as e:
        return jsonify({"error": str(e)}), 500


@app.route("/cargar-ejemplo")
def cargar_ejemplo():
    """Devuelve el ejemplo JSON para prellenar el formulario."""
    ejemplo_path = Path(__file__).parent / "ejemplos" / "fabrica_cajas_carton.json"
    with open(ejemplo_path, "r", encoding="utf-8") as f:
        data = json.load(f)
    return jsonify(data)


if __name__ == "__main__":
    import os
    port = int(os.environ.get("PORT", 8080))
    app.run(debug=False, host="0.0.0.0", port=port)
