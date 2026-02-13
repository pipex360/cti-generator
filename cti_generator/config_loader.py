"""Carga configuración JSON y crea objetos del modelo."""

import json
from pathlib import Path

from .models import (
    ProyectoCTI,
    Empresa,
    Instalacion,
    MateriaPrima,
    Maquinaria,
    FlujoCamion,
    RevisionDocumento,
    SubActividad,
)


def cargar_proyecto(config_path: str) -> ProyectoCTI:
    """Carga un proyecto CTI desde un archivo JSON de configuración."""
    path = Path(config_path)
    with open(path, "r", encoding="utf-8") as f:
        data = json.load(f)

    empresa = Empresa(**data["empresa"])
    instalacion = Instalacion(**data["instalacion"])

    materias_primas = [
        MateriaPrima(**mp) for mp in data.get("materias_primas", [])
    ]

    maquinarias = [
        Maquinaria(**maq) for maq in data.get("maquinarias", [])
    ]

    flujo_camiones = [
        FlujoCamion(**fc) for fc in data.get("flujo_camiones", [])
    ]

    revisiones = [
        RevisionDocumento(**rev) for rev in data.get("revisiones", [])
    ]

    etapas_proceso = [
        SubActividad(titulo=e["titulo"], items=e.get("items", []))
        for e in data.get("etapas_proceso", [])
    ]

    flujo_camiones_etapas = [
        SubActividad(titulo=e["titulo"], items=e.get("items", []))
        for e in data.get("flujo_camiones_etapas", [])
    ]

    carga_descarga_etapas = [
        SubActividad(titulo=e["titulo"], items=e.get("items", []))
        for e in data.get("carga_descarga_etapas", [])
    ]

    return ProyectoCTI(
        empresa=empresa,
        instalacion=instalacion,
        codigo_documento=data.get("codigo_documento", ""),
        actividad_principal=data.get("actividad_principal", ""),
        personal_total=data.get("personal_total", 0),
        horario_trabajo=data.get("horario_trabajo", ""),
        descripcion_actividad=data.get("descripcion_actividad", ""),
        descripcion_procesos=data.get("descripcion_procesos", []),
        etapas_proceso=etapas_proceso,
        materias_primas=materias_primas,
        maquinarias=maquinarias,
        flujo_camiones=flujo_camiones,
        revisiones=revisiones,
        tipo_almacenamiento_descripcion=data.get("tipo_almacenamiento_descripcion", ""),
        almacenamiento_racks=data.get("almacenamiento_racks", ""),
        almacenamiento_piso=data.get("almacenamiento_piso", ""),
        extintores_descripcion=data.get("extintores_descripcion", []),
        extintores_mantenimiento=data.get("extintores_mantenimiento", []),
        vectores_preventivas=data.get("vectores_preventivas", []),
        vectores_monitoreo=data.get("vectores_monitoreo", []),
        vectores_correctivas=data.get("vectores_correctivas", []),
        flujo_camiones_descripcion=data.get("flujo_camiones_descripcion", ""),
        flujo_camiones_etapas=flujo_camiones_etapas,
        carga_descarga_etapas=carga_descarga_etapas,
        servicios_agua=data.get("servicios_agua", ""),
        servicios_alcantarillado=data.get("servicios_alcantarillado", ""),
        servicios_electricidad=data.get("servicios_electricidad", ""),
        furgonetas_diarias=data.get("furgonetas_diarias", 0),
        carga_total_diaria=data.get("carga_total_diaria", ""),
    )
