"""Modelos de datos para la generación de documentos CTI."""

from dataclasses import dataclass, field
from typing import Optional


@dataclass
class Empresa:
    nombre: str
    rut: str
    direccion: str
    comuna: str
    region: str


@dataclass
class Instalacion:
    superficie_terreno: str
    superficie_construida: str
    coordenadas_gps: str
    descripcion_ubicacion: str


@dataclass
class MateriaPrima:
    numero: int
    tipo: str
    nombre: str
    cantidad_kg: str
    tipo_almacenamiento: str


@dataclass
class Maquinaria:
    instalacion: str
    nombre: str
    numero: int


@dataclass
class FlujoCamion:
    horario: str
    cantidad: str
    operacion: str
    tiempo_estimado: str
    carga_promedio: str


@dataclass
class RevisionDocumento:
    revision: str
    fecha: str
    emitido_para: str


@dataclass
class ActividadDescripcion:
    titulo: str
    parrafos: list[str] = field(default_factory=list)
    sub_actividades: list["SubActividad"] = field(default_factory=list)


@dataclass
class SubActividad:
    titulo: str
    items: list[str] = field(default_factory=list)


@dataclass
class ProyectoCTI:
    empresa: Empresa
    instalacion: Instalacion
    codigo_documento: str
    actividad_principal: str
    personal_total: int
    horario_trabajo: str = ""
    descripcion_actividad: str = ""
    descripcion_procesos: list[str] = field(default_factory=list)
    etapas_proceso: list[SubActividad] = field(default_factory=list)
    materias_primas: list[MateriaPrima] = field(default_factory=list)
    maquinarias: list[Maquinaria] = field(default_factory=list)
    flujo_camiones: list[FlujoCamion] = field(default_factory=list)
    revisiones: list[RevisionDocumento] = field(default_factory=list)
    tipo_almacenamiento_descripcion: str = ""
    almacenamiento_racks: str = ""
    almacenamiento_piso: str = ""
    extintores_descripcion: list[str] = field(default_factory=list)
    extintores_mantenimiento: list[str] = field(default_factory=list)
    vectores_preventivas: list[str] = field(default_factory=list)
    vectores_monitoreo: list[str] = field(default_factory=list)
    vectores_correctivas: list[str] = field(default_factory=list)
    flujo_camiones_descripcion: str = ""
    flujo_camiones_etapas: list[SubActividad] = field(default_factory=list)
    carga_descarga_etapas: list[SubActividad] = field(default_factory=list)
    servicios_agua: str = ""
    servicios_alcantarillado: str = ""
    servicios_electricidad: str = ""
    furgonetas_diarias: int = 0
    carga_total_diaria: str = ""
