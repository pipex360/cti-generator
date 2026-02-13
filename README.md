# CTI Generator

Generador automático de **Memorias Descriptivas** para solicitudes de **Calificación Técnica Industrial (CTI)** en Chile.

Genera documentos `.docx` profesionales conforme a la normativa del D.S. N°47 (OGUC) y Circular N°32-04/2020 del MINVU.

## Instalación

```bash
pip install -r requirements.txt
```

## Uso

### 1. Crear archivo de configuración JSON

Copia y modifica el ejemplo incluido con los datos de tu proyecto:

```bash
cp ejemplos/fabrica_cajas_carton.json mi_proyecto.json
# Editar mi_proyecto.json con los datos reales
```

### 2. Generar el documento

```bash
python generar.py mi_proyecto.json
```

Con nombre de salida personalizado:

```bash
python generar.py mi_proyecto.json -o memoria_descriptiva.docx
```

## Estructura del JSON de configuración

```json
{
  "empresa": {
    "nombre": "Nombre de la empresa",
    "rut": "12.345.678-9",
    "direccion": "Dirección completa",
    "comuna": "Comuna",
    "region": "Región"
  },
  "instalacion": {
    "superficie_terreno": "10.000 m²",
    "superficie_construida": "3.000 m²",
    "coordenadas_gps": "-33.45, -70.65",
    "descripcion_ubicacion": "Descripción del sector..."
  },
  "actividad_principal": "Nombre de la actividad",
  "personal_total": 40,
  "etapas_proceso": [...],
  "materias_primas": [...],
  "maquinarias": [...]
}
```

Ver `ejemplos/fabrica_cajas_carton.json` para un ejemplo completo.

## Secciones generadas

El documento incluye automáticamente las siguientes secciones:

1. Portada con datos de la empresa
2. Introducción (con referencia normativa)
3. Personal y Horarios
4. Dirección y Superficies
5. Plano de Ubicación y Vista Satelital
6. Descripción de Procesos y Actividades
7. Materias Primas
8. Tipo de Almacenamiento
9. Maquinarias y Equipos
10. Sistema de Control de Incendios
11. Control de Vectores Sanitarios
12. Flujo de Camiones
13. Carga y Descarga de Materiales
14. Servicios Básicos

## Estructura del proyecto

```
cti-generator/
├── generar.py                          # CLI principal
├── requirements.txt                    # Dependencias
├── cti_generator/
│   ├── __init__.py
│   ├── models.py                       # Modelos de datos
│   ├── generator.py                    # Motor de generación
│   ├── styles.py                       # Estilos del documento
│   └── config_loader.py               # Carga de configuración JSON
├── ejemplos/
│   └── fabrica_cajas_carton.json       # Ejemplo completo
└── Memoria.docx                        # Documento de referencia
```
