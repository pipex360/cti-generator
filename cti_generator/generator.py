"""Motor principal de generación de documentos CTI."""

from docx import Document
from docx.shared import Pt, Cm, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH

from .models import ProyectoCTI
from .styles import (
    configurar_margenes,
    formato_parrafo_cuerpo,
    formato_heading1,
    formato_heading2,
    formato_heading3,
    formato_titulo_documento,
    formato_lista,
    formato_tabla,
    formato_celda_header,
    formato_celda_normal,
    FUENTE_PRINCIPAL,
    TAMANO_CUERPO,
    COLOR_GRIS_TEXTO,
)


class CTIGenerator:
    """Generador de Memorias Descriptivas para Calificación Técnica Industrial."""

    def __init__(self, proyecto: ProyectoCTI):
        self.proyecto = proyecto
        self.doc = Document()
        self._contador_seccion = 0
        self._contador_tabla = 0
        self._contador_figura = 0

    def generar(self, output_path: str):
        """Genera el documento completo y lo guarda en output_path."""
        self._configurar_documento()
        self._agregar_portada()
        self._agregar_introduccion()
        self._agregar_personal_horarios()
        self._agregar_direccion_superficies()
        self._agregar_plano_ubicacion()
        self._agregar_descripcion_procesos()
        self._agregar_materias_primas()
        self._agregar_tipo_almacenamiento()
        self._agregar_maquinarias()
        self._agregar_control_incendios()
        self._agregar_control_vectores()
        self._agregar_flujo_camiones()
        self._agregar_carga_descarga()
        self._agregar_servicios_basicos()
        self.doc.save(output_path)
        return output_path

    def _configurar_documento(self):
        """Configura márgenes, estilos base del documento."""
        for section in self.doc.sections:
            configurar_margenes(section)

    def _nueva_seccion(self, titulo: str):
        """Agrega un Heading 1 numerado."""
        self._contador_seccion += 1
        p = self.doc.add_heading(f"{self._contador_seccion}. {titulo}", level=1)
        formato_heading1(p)
        return p

    def _nueva_subseccion(self, titulo: str):
        """Agrega un Heading 2."""
        p = self.doc.add_heading(titulo, level=2)
        formato_heading2(p)
        return p

    def _nueva_sub_subseccion(self, titulo: str):
        """Agrega un Heading 3."""
        p = self.doc.add_heading(titulo, level=3)
        formato_heading3(p)
        return p

    def _agregar_parrafo(self, texto: str):
        """Agrega un párrafo con formato de cuerpo de texto."""
        p = self.doc.add_paragraph(texto)
        formato_parrafo_cuerpo(p)
        return p

    def _agregar_lista_items(self, items: list[str]):
        """Agrega una lista de items con viñetas."""
        for item in items:
            p = self.doc.add_paragraph(item, style="List Bullet")
            formato_lista(p)

    def _nueva_tabla(self, titulo: str):
        """Incrementa contador de tablas y agrega título."""
        self._contador_tabla += 1
        p = self.doc.add_paragraph(f"Tabla {self._contador_tabla}. {titulo}")
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        for run in p.runs:
            run.font.size = Pt(9)
            run.font.italic = True
        return p

    def _agregar_tabla(self, headers: list[str], rows: list[list[str]], titulo: str = ""):
        """Agrega una tabla formateada al documento."""
        if titulo:
            self._nueva_tabla(titulo)

        table = self.doc.add_table(rows=1 + len(rows), cols=len(headers))
        formato_tabla(table)

        # Header row
        for i, header_text in enumerate(headers):
            cell = table.rows[0].cells[i]
            cell.text = ""
            p = cell.paragraphs[0]
            run = p.add_run(header_text)
            formato_celda_header(cell)

        # Data rows
        for row_idx, row_data in enumerate(rows):
            for col_idx, cell_text in enumerate(row_data):
                cell = table.rows[row_idx + 1].cells[col_idx]
                cell.text = ""
                p = cell.paragraphs[0]
                run = p.add_run(str(cell_text))
                formato_celda_normal(cell)

        return table

    # ── Secciones del documento ──

    def _agregar_portada(self):
        """Genera la portada del documento."""
        p = self.doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = p.add_run("MEMORIA DESCRIPTIVA DE PROCESOS Y ACTIVIDADES")
        run.font.size = Pt(13)
        run.font.bold = True
        formato_titulo_documento(p)

        p = self.doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = p.add_run(f"SOLICITUD DE CALIFICACIÓN TÉCNICA INDUSTRIAL EN PROYECTO")
        run.font.size = Pt(14)
        run.font.bold = True
        formato_titulo_documento(p)

        p = self.doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = p.add_run(self.proyecto.actividad_principal.upper())
        run.font.size = Pt(14)
        run.font.bold = True
        formato_titulo_documento(p)

        p = self.doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = p.add_run(self.proyecto.empresa.nombre.upper())
        run.font.size = Pt(14)
        run.font.bold = True
        formato_titulo_documento(p)

        # Tabla de datos empresa
        self._agregar_tabla(
            headers=["Campo", "Detalle"],
            rows=[
                ["EMPRESA", self.proyecto.empresa.nombre],
                ["RUT", self.proyecto.empresa.rut],
                ["DIRECCIÓN", self.proyecto.empresa.direccion],
            ],
        )

        self.doc.add_page_break()

    def _agregar_introduccion(self):
        """Genera la sección de Introducción."""
        self._nueva_seccion("INTRODUCCIÓN")

        self._agregar_parrafo(
            f"{self.proyecto.empresa.nombre}, requiere solicitar el Certificado de "
            f"Calificación Técnica Industrial para sus instalación que estará ubicada en "
            f"la comuna de {self.proyecto.empresa.comuna}, según lo establecido en el "
            f"artículo 4.14.2 del D.S. N°47 Ordenanza General de Urbanismo y Construcciones "
            f"del Ministerio de Vivienda y Urbanismo y en consideración a los requisitos "
            f"establecidos en la Circular N°32-04/2020 del MINVU, \"Instruye a las Seremis "
            f"de Salud del país, Criterios Técnicos para la Calificación de Actividades "
            f"Productivas e Infraestructura\", que tiene como propósito establecer un "
            f"procedimiento que permita, a través de la descripción detallada de una actividad "
            f"industrial, que incorpore el factor riesgo, calificarla en el marco de su "
            f"emplazamiento y el Instrumento de Planificación Territorial (IPT) correspondiente, "
            f"pudiendo discriminar la peligrosidad de la actividad evaluada y determinar aquellas "
            f"medidas de mitigación que favorezcan el control de los riesgos identificados."
        )

        self._agregar_parrafo(
            f"En virtud de lo anterior, la presente memoria descriptiva tiene por objetivo "
            f"presentar la descripción de procesos y actividades para solicitar el Certificado "
            f"de Calificación Técnica Industrial para la {self.proyecto.actividad_principal}, "
            f"para el desarrollo de sus operaciones, cumpliendo con la normativa aplicable."
        )

    def _agregar_personal_horarios(self):
        """Genera la sección de Personal y Horarios."""
        self._nueva_seccion("PERSONAL Y HORARIOS")

        self._agregar_parrafo(
            f"En la bodega trabajan un total de {self.proyecto.personal_total} personas "
            f"aproximadamente."
        )

        if self.proyecto.horario_trabajo:
            self._agregar_parrafo(self.proyecto.horario_trabajo)

    def _agregar_direccion_superficies(self):
        """Genera la sección de Dirección y Superficies."""
        self._nueva_seccion("DIRECCIÓN Y SUPERFICIES DE LA ACTIVIDAD")

        self._agregar_parrafo(
            f"La actividad se desarrolla en el inmueble ubicado en "
            f"{self.proyecto.empresa.direccion}, {self.proyecto.empresa.comuna}, "
            f"{self.proyecto.empresa.region}. "
            f"{self.proyecto.instalacion.descripcion_ubicacion}"
        )

        self._agregar_parrafo(
            f"El terreno donde se emplazará la actividad cuenta con una superficie total "
            f"de terreno {self.proyecto.instalacion.superficie_terreno}, en la cual se "
            f"distribuirán distintas áreas operativas, incluyendo almacenamiento, espacios "
            f"administrativos y sectores destinados a la circulación y maniobra de vehículos "
            f"y personal."
        )

        self._agregar_parrafo(
            f"Dentro de este terreno, la superficie construida será de "
            f"{self.proyecto.instalacion.superficie_construida}, los cuales albergarán las "
            f"instalaciones necesarias para el desarrollo de las operaciones de la empresa. "
            f"Dichas instalaciones han sido diseñadas y equipadas conforme a los requerimientos "
            f"técnicos y normativos aplicables, asegurando condiciones óptimas para el "
            f"desempeño seguro y eficiente de la actividad."
        )

        self._agregar_parrafo(
            "La disposición y distribución de los espacios han sido planificadas con criterios "
            "de funcionalidad y seguridad, permitiendo la adecuada segregación de áreas según "
            "su uso, optimizando los flujos de trabajo y garantizando el cumplimiento de las "
            "normativas vigentes en materia de seguridad, salud ocupacional y medioambiente."
        )

    def _agregar_plano_ubicacion(self):
        """Genera la sección de Plano de Ubicación."""
        self._nueva_seccion("PLANO DE UBICACIÓN Y VISTA SATELITAL")

        self._agregar_parrafo(
            "En esta sección, se presenta el plano de ubicación del sitio, complementado "
            "con una vista satelital que permite identificar su emplazamiento en relación "
            "con su entorno inmediato. Estas representaciones gráficas proporcionan información "
            "clave sobre la accesibilidad, la infraestructura circundante y la distribución "
            "espacial del terreno en el que se desarrolla la actividad."
        )

        self._agregar_parrafo(
            "El plano de ubicación es un elemento fundamental para la evaluación del "
            "emplazamiento, ya que permite visualizar los límites del predio, las conexiones "
            "con la vialidad existente y la proximidad a puntos estratégicos, tales como "
            "rutas principales, áreas industriales y zonas de equipamiento urbano. La "
            "inclusión de una vista satelital complementa esta información al ofrecer una "
            "perspectiva real del sitio, facilitando la interpretación de sus características "
            "físicas y su inserción en el contexto territorial."
        )

        self._agregar_parrafo(
            "Además, la representación gráfica permite identificar aspectos relevantes en "
            "términos de logística y operación, tales como los accesos al recinto, las "
            "condiciones de conectividad y las áreas disponibles para maniobras, almacenamiento "
            "o circulación. Estos elementos resultan esenciales para evaluar la funcionalidad "
            "del emplazamiento y su compatibilidad con los requerimientos normativos aplicables."
        )

        p = self.doc.add_paragraph("[Insertar Imagen: Plano de ubicación de la actividad]")
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        for run in p.runs:
            run.font.italic = True
            run.font.size = Pt(9)

        self._agregar_parrafo(
            f"Coordenadas de GPS de la latitud y la longitud: "
            f"{self.proyecto.instalacion.coordenadas_gps}"
        )

        p = self.doc.add_paragraph("[Insertar Imagen: Vista satelital de la actividad]")
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        for run in p.runs:
            run.font.italic = True
            run.font.size = Pt(9)

    def _agregar_descripcion_procesos(self):
        """Genera la sección de Descripción de Procesos y Actividades."""
        self._nueva_seccion("DESCRIPCIÓN DE PROCESOS Y ACTIVIDADES")

        self._agregar_parrafo(
            f"La actividad desarrollada por {self.proyecto.empresa.nombre} comprende una "
            f"serie de procesos organizados y estructurados que permiten la ejecución "
            f"eficiente de las operaciones, asegurando el cumplimiento de los estándares "
            f"técnicos y normativos aplicables."
        )

        self._agregar_parrafo(
            "El proceso se llevará a cabo mediante diversas etapas, las cuales están diseñadas "
            "para optimizar el flujo de trabajo, garantizar la seguridad operativa y minimizar "
            "impactos ambientales. Estas etapas incluyen la recepción de insumos y materiales, "
            "la ejecución de las actividades específicas del giro, el control de calidad y la "
            "gestión de productos terminados o servicios prestados."
        )

        # Descripción de la actividad principal
        if self.proyecto.descripcion_actividad:
            self._nueva_sub_subseccion(self.proyecto.actividad_principal)
            self._agregar_parrafo(self.proyecto.descripcion_actividad)

        for parrafo in self.proyecto.descripcion_procesos:
            self._agregar_parrafo(parrafo)

        # Etapas del proceso
        for etapa in self.proyecto.etapas_proceso:
            self._nueva_sub_subseccion(etapa.titulo)
            self._agregar_lista_items(etapa.items)

        p = self.doc.add_paragraph("[Insertar Figura: Diagrama de Flujo del proceso]")
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        for run in p.runs:
            run.font.italic = True
            run.font.size = Pt(9)

    def _agregar_materias_primas(self):
        """Genera la sección de Materias Primas."""
        self._nueva_seccion("MATERIAS PRIMAS")

        self._agregar_parrafo(
            "Para el desarrollo de las actividades en el establecimiento, se emplean diversas "
            "materias primas y materiales que son fundamentales en los procesos operativos. "
            "Estas materias primas son seleccionadas en función de los estándares de calidad "
            "requeridos, asegurando su compatibilidad con la operación y el cumplimiento de "
            "la normativa vigente."
        )

        self._agregar_parrafo(
            "El almacenamiento y manipulación de las materias primas se realiza bajo condiciones "
            "controladas, considerando aspectos de seguridad industrial, salud ocupacional y "
            "gestión ambiental. Se implementan procedimientos específicos para la recepción, "
            "verificación de calidad y correcta disposición dentro de las áreas designadas, "
            "minimizando riesgos de contaminación, deterioro o incidentes operacionales."
        )

        self._agregar_parrafo(
            "A continuación, se detalla en la siguiente tabla la lista de materias primas "
            "proyectadas en la actividad, junto con sus características principales y las "
            "medidas de almacenamiento y seguridad aplicadas:"
        )

        if self.proyecto.materias_primas:
            rows = [
                [
                    str(mp.numero),
                    mp.tipo,
                    mp.nombre,
                    mp.cantidad_kg,
                    mp.tipo_almacenamiento,
                ]
                for mp in self.proyecto.materias_primas
            ]
            self._agregar_tabla(
                headers=["N°", "Ítem", "Nombre", "Cantidad Almacenada (kg)", "Tipo de Almacenamiento"],
                rows=rows,
                titulo="Principales Materias Primas",
            )

    def _agregar_tipo_almacenamiento(self):
        """Genera la sección de Tipo de Almacenamiento."""
        self._nueva_seccion("TIPO DEL ALMACENAMIENTO")

        self._agregar_parrafo(
            "El almacenamiento en racks sobre pallets y a piso es una técnica utilizada para "
            "organizar y optimizar el espacio en bodegas e instalaciones industriales, "
            "asegurando la seguridad de los trabajadores y el cumplimiento normativo. Según "
            "el Decreto Supremo 594/00 del MINSAL, se deben cumplir ciertos requisitos para "
            "garantizar condiciones seguras de almacenamiento."
        )

        if self.proyecto.almacenamiento_racks:
            self._nueva_subseccion("Almacenamiento en Racks:")
            self._agregar_parrafo(self.proyecto.almacenamiento_racks)

        if self.proyecto.almacenamiento_piso:
            self._nueva_subseccion("Almacenamiento a Piso:")
            self._agregar_parrafo(self.proyecto.almacenamiento_piso)

    def _agregar_maquinarias(self):
        """Genera la sección de Maquinarias y Equipos."""
        self._nueva_seccion("MAQUINARIAS Y EQUIPOS")

        self._agregar_parrafo(
            "Para el desarrollo de las actividades, el establecimiento contará con diversas "
            "maquinarias y equipos que permiten la ejecución eficiente de los procesos. Estos "
            "equipos han sido seleccionados en función de los requerimientos técnicos de la "
            "actividad, asegurando un desempeño óptimo y el cumplimiento de las normativas "
            "vigentes en materia de seguridad y operatividad."
        )

        self._agregar_parrafo(
            "El uso de la maquinaria está sujeto a protocolos de mantenimiento preventivo y "
            "correctivo, con el objetivo de garantizar su funcionamiento adecuado, prolongar "
            "su vida útil y minimizar posibles fallas operativas. Además, el personal encargado "
            "de su operación cuenta con capacitación especializada, asegurando su correcta "
            "manipulación y reduciendo riesgos asociados a su uso."
        )

        self._agregar_parrafo(
            "Los equipos implementados en la actividad contribuyen a la optimización de los "
            "procesos, mejorando la productividad y la eficiencia operativa. A continuación, "
            "se presenta una tabla con el detalle de la maquinaria y equipos utilizados, "
            "especificando sus principales características y funciones dentro del proceso:"
        )

        if self.proyecto.maquinarias:
            rows = [
                [maq.instalacion, maq.nombre, str(maq.numero)]
                for maq in self.proyecto.maquinarias
            ]
            self._agregar_tabla(
                headers=["Instalación", "Nombre", "Número"],
                rows=rows,
                titulo="Maquinarias y Equipos",
            )

    def _agregar_control_incendios(self):
        """Genera la sección de Sistema de Control de Incendios."""
        self._nueva_seccion("SISTEMA DE CONTROL DE INCENDIOS")

        self._agregar_parrafo(
            "El establecimiento cuenta con un sistema de protección contra incendios diseñado "
            "conforme a la normativa vigente, garantizando la seguridad de las instalaciones, "
            "el personal y los bienes. Este sistema incorpora medidas activas y pasivas de "
            "control de incendios, asegurando una respuesta efectiva ante eventuales emergencias."
        )

        self._nueva_subseccion("Extintores Portátiles")

        self._agregar_parrafo(
            "Como complemento a la red húmeda, la instalación cuenta con un sistema de "
            "extintores portátiles de polvo químico seco (PQS), adecuados para la extinción "
            "de incendios de clases A, B y C. La cantidad de extintores se ha determinado "
            "conforme a la Norma Chilena NCh 1432 y a los criterios de cobertura recomendados "
            "para edificaciones industriales y comerciales."
        )

        self._agregar_parrafo(
            "Para la superficie construida del proyecto, se han distribuido estratégicamente "
            "los siguientes extintores:"
        )

        if self.proyecto.extintores_descripcion:
            self._agregar_lista_items(self.proyecto.extintores_descripcion)

        self._nueva_subseccion("Mantenimiento y Revisión del Sistema")

        self._agregar_parrafo(
            "Para garantizar la operatividad de los sistemas de control de incendios, se "
            "implementará un programa de mantenimiento periódico, que incluye:"
        )

        if self.proyecto.extintores_mantenimiento:
            self._agregar_lista_items(self.proyecto.extintores_mantenimiento)
        else:
            self._agregar_lista_items([
                "Inspección mensual de extintores para verificar la carga, estado de los sellos y accesibilidad.",
                "Pruebas funcionales de la red húmeda para asegurar la presión y el correcto funcionamiento de las mangueras y válvulas.",
                "Capacitación periódica al personal en el uso adecuado de los extintores y procedimientos de respuesta ante emergencias.",
            ])

        self._agregar_parrafo(
            "Este sistema integral de protección contra incendios permite minimizar riesgos "
            "y garantizar la seguridad de las personas y las instalaciones, cumpliendo con la "
            "normativa de seguridad vigente."
        )

    def _agregar_control_vectores(self):
        """Genera la sección de Control de Vectores Sanitarios."""
        self._nueva_seccion("CONTROL DE VECTORES SANITARIOS")

        self._agregar_parrafo(
            "Conforme lo establecido en el Decreto Supremo N°594/00 sobre \"Condiciones "
            "Sanitarias y Ambientales Básicas en los Lugares de Trabajo\" del Ministerio de "
            "Salud, se tomará todas las medidas necesarias para evitar la aparición de vectores "
            "sanitarios."
        )

        self._agregar_parrafo(
            "Para el control de vectores sanitarios, el establecimiento implementará un Plan "
            "Integral de Control de Vectores Sanitarios, con el objetivo de prevenir y minimizar "
            "la presencia de plagas que puedan afectar la higiene, la salud del personal y la "
            "integridad de los productos y materiales almacenados."
        )

        self._agregar_parrafo(
            "Este plan considera medidas preventivas, correctivas y de monitoreo continuo, "
            "alineadas con las disposiciones establecidas en la Normativa Sanitaria vigente, "
            "asegurando condiciones óptimas de salubridad dentro de las instalaciones."
        )

        # Preventivas
        self._nueva_subseccion("Medidas Preventivas")
        self._agregar_parrafo(
            "Para evitar la proliferación de vectores sanitarios, se han implementado "
            "estrategias de prevención enfocadas en el orden, la limpieza y el control de "
            "accesos al recinto. Estas medidas incluyen:"
        )
        if self.proyecto.vectores_preventivas:
            self._agregar_lista_items(self.proyecto.vectores_preventivas)
        else:
            self._agregar_lista_items([
                "Gestión adecuada de residuos: Los residuos generados en la operación son clasificados y almacenados en contenedores cerrados, evitando la acumulación de materia orgánica que pueda atraer plagas.",
                "Sellado de accesos y puntos críticos: Se han reforzado puertas, ventanas y aberturas en la estructura del recinto, impidiendo el ingreso de roedores e insectos.",
                "Limpieza y desinfección programada: Se mantiene un programa regular de sanitización de todas las áreas de trabajo, almacenamiento y circulación, reduciendo condiciones propicias para el desarrollo de vectores.",
                "Control de humedad y ventilación: Se han implementado medidas para evitar acumulación de agua o condensación, reduciendo la posibilidad de proliferación de insectos.",
            ])

        # Monitoreo
        self._nueva_subseccion("Medidas de Monitoreo y Control")
        self._agregar_parrafo(
            "Además de las acciones preventivas, el establecimiento contará con un programa "
            "de monitoreo para la detección temprana de vectores sanitarios y la aplicación de "
            "medidas correctivas en caso de ser necesario. Este programa incluye:"
        )
        if self.proyecto.vectores_monitoreo:
            self._agregar_lista_items(self.proyecto.vectores_monitoreo)
        else:
            self._agregar_lista_items([
                "Instalación de trampas y cebaderos en puntos estratégicos, los cuales son inspeccionados periódicamente para verificar la presencia de plagas.",
                "Registros de inspección y seguimiento, asegurando un control documentado sobre la presencia o ausencia de vectores sanitarios en la instalación.",
                "Evaluación periódica de condiciones sanitarias, con auditorías internas para verificar el cumplimiento de las medidas preventivas y detectar posibles factores de riesgo.",
            ])

        # Correctivas
        self._nueva_subseccion("Medidas Correctivas")
        self._agregar_parrafo(
            "En caso de detección de vectores sanitarios, se activan procedimientos específicos "
            "de control, garantizando una intervención rápida y efectiva:"
        )
        if self.proyecto.vectores_correctivas:
            self._agregar_lista_items(self.proyecto.vectores_correctivas)
        else:
            self._agregar_lista_items([
                "Aplicación de medidas de erradicación, como desratización o fumigación, realizadas por empresas autorizadas y utilizando productos aprobados por la autoridad sanitaria.",
                "Refuerzo de barreras físicas y medidas estructurales, corrigiendo cualquier punto vulnerable que facilite la proliferación de plagas.",
                "Capacitación al personal, promoviendo buenas prácticas en higiene y manejo de residuos para evitar la recurrencia del problema.",
            ])

        self._agregar_parrafo(
            "El Plan de Control de Vectores Sanitarios se revisará periódicamente para "
            "asegurar su eficacia, realizando ajustes conforme a las necesidades operativas "
            "y a los requerimientos normativos vigentes."
        )

    def _agregar_flujo_camiones(self):
        """Genera la sección de Flujo de Camiones."""
        self._nueva_seccion("FLUJO DE CAMIONES")

        desc = self.proyecto.flujo_camiones_descripcion
        if not desc:
            desc = (
                f"El establecimiento manejará un flujo logístico eficiente para la recepción "
                f"y despacho de mercancías, asegurando un tránsito ordenado y seguro de los "
                f"camiones que ingresan y salen de las instalaciones. La operación contempla "
                f"la movilización de {self.proyecto.furgonetas_diarias} furgonetas diarias, "
                f"con una capacidad de carga total de {self.proyecto.carga_total_diaria} diarias, "
                f"distribuidas en distintos horarios para optimizar los tiempos de carga y "
                f"descarga, evitando congestión y asegurando la eficiencia operativa."
            )
        self._agregar_parrafo(desc)

        self._nueva_subseccion("Procedimiento del Flujo de Camiones")
        self._agregar_parrafo(
            "El flujo de camiones en el recinto se estructura en las siguientes etapas:"
        )

        if self.proyecto.flujo_camiones_etapas:
            for etapa in self.proyecto.flujo_camiones_etapas:
                self._agregar_lista_items([f"{etapa.titulo}: " + " ".join(etapa.items)] if etapa.items else [etapa.titulo])
        else:
            self._agregar_lista_items([
                "Ingreso y Registro: Los camiones acceden al recinto a través de un punto de control, donde se realiza la verificación de documentación y el registro de ingreso. Se asigna un área de estacionamiento temporal en caso de espera.",
                "Carga y Descarga: Dependiendo del tipo de operación, los camiones se dirigen a las zonas de carga o descarga, donde operarios especializados ejecutan las maniobras. El tiempo estimado de carga/descarga por camión es de 45 a 60 minutos.",
                "Control de Peso y Seguridad: Se realiza un control de peso para garantizar que la carga cumpla con los límites establecidos. Se inspecciona el aseguramiento de la carga para prevenir incidentes durante el transporte.",
                "Salida del Recinto: Una vez finalizado el proceso de carga/descarga, los camiones son autorizados para salir, asegurando un flujo continuo sin obstrucciones en las vías internas del establecimiento.",
            ])

        if self.proyecto.flujo_camiones:
            rows = [
                [fc.horario, fc.cantidad, fc.operacion, fc.tiempo_estimado, fc.carga_promedio]
                for fc in self.proyecto.flujo_camiones
            ]
            self._agregar_tabla(
                headers=["Horario", "Cantidad", "Operación", "Tiempo Estimado", "Carga promedio"],
                rows=rows,
                titulo="Flujo de Camiones",
            )

    def _agregar_carga_descarga(self):
        """Genera la sección de Carga y Descarga de Materiales."""
        self._nueva_seccion("CARGA Y DESCARGA DE MATERIALES")

        self._agregar_parrafo(
            "El proceso de carga y descarga de materiales e insumos en el establecimiento "
            "se lleva a cabo siguiendo protocolos estrictos que garantizan la seguridad de "
            "los trabajadores y la integridad de la mercancía."
        )

        self._agregar_parrafo(
            "Las operaciones se realizarán de forma manual para cargas de hasta 25 kg, "
            "asegurando el cumplimiento de las normativas de seguridad y ergonomía. Para "
            "materiales que superen este peso, se utilizarán equipos auxiliares como "
            "transpaletas, carros de carga y otros dispositivos diseñados para minimizar "
            "riesgos y mejorar la eficiencia operativa."
        )

        self._agregar_parrafo("A continuación, se detallan las etapas clave del proceso:")

        # Sub-secciones estándar de carga y descarga
        secciones_carga = [
            ("Preparación", [
                "Identificación de las mercancías a manipular, considerando peso, volumen, fragilidad y requerimientos específicos de manejo.",
                "Definición de las áreas de carga y descarga designadas, asegurando que estén despejadas y debidamente señalizadas.",
                "Verificación de que el personal cuente con equipo de protección personal (EPP) adecuado, incluyendo guantes de seguridad, calzado con puntera de acero y fajas lumbares cuando sea necesario.",
            ]),
            ("Técnicas de Levantamiento Seguro", [
                "Flexionar las rodillas y mantener la espalda recta al levantar objetos pesados.",
                "Usar la fuerza de las piernas, en lugar de la espalda, para levantar cargas.",
                "Sujetar firmemente la carga y mantenerla cerca del cuerpo para mayor estabilidad.",
                "Evitar giros bruscos o inclinaciones que puedan generar sobreesfuerzo o pérdida del equilibrio.",
            ]),
            ("Uso de Herramientas y Equipos Auxiliares", [
                "Transpaletas manuales y eléctricas, para facilitar el movimiento de pallets y grandes volúmenes de carga.",
                "Carros de carga (diablitos), adecuados para el transporte de cajas y bultos en distancias cortas.",
                "Correas de sujeción y elementos de izaje, para mejorar el manejo de cargas voluminosas o inestables.",
            ]),
            ("Distribución Adecuada de la Carga", [
                "Ubicación uniforme de la carga, distribuyendo el peso de manera equilibrada dentro del área de almacenamiento o transporte.",
                "Protección de mercancías frágiles, utilizando separadores o amortiguadores cuando sea necesario.",
                "Aseguramiento de la carga en vehículos de transporte, empleando correas de fijación o sistemas de retención según las características de los materiales.",
            ]),
            ("Comunicación y Trabajo en Equipo", [
                "Uso de señales manuales o verbales para indicar acciones durante la maniobra.",
                "Coordinación en levantamiento de cargas pesadas, asegurando que todos los trabajadores involucrados operen de manera sincronizada.",
                "Supervisión del proceso, garantizando que las prácticas seguras sean aplicadas en todo momento.",
            ]),
            ("Descansos y Límites de Peso", [
                "Se establecen pausas programadas, especialmente en actividades de carga y descarga prolongadas.",
                "Se respetan los límites de peso recomendados por la normativa laboral, evitando sobreesfuerzos que puedan derivar en accidentes o problemas de salud.",
            ]),
            ("Capacitación y Seguimiento", [
                "Técnicas de manejo seguro de cargas y ergonomía laboral.",
                "Identificación de riesgos asociados a la manipulación de materiales y medidas de prevención.",
                "Uso correcto de equipos auxiliares de carga y transporte.",
            ]),
        ]

        if self.proyecto.carga_descarga_etapas:
            secciones_carga = [
                (etapa.titulo, etapa.items)
                for etapa in self.proyecto.carga_descarga_etapas
            ]

        for titulo, items in secciones_carga:
            self._nueva_subseccion(titulo)
            if titulo == "Uso de Herramientas y Equipos Auxiliares":
                self._agregar_parrafo(
                    "Cuando el peso de los materiales exceda los 25 kg, se utilizarán "
                    "herramientas auxiliares para reducir la carga física sobre los "
                    "trabajadores. Entre los equipos disponibles se incluyen:"
                )
            elif titulo == "Capacitación y Seguimiento":
                self._agregar_parrafo(
                    "Todo el personal involucrado en la carga y descarga de materiales "
                    "recibe capacitaciones periódicas sobre:"
                )
            self._agregar_lista_items(items)

    def _agregar_servicios_basicos(self):
        """Genera la sección de Servicios Básicos."""
        self._nueva_seccion("SERVICIOS BÁSICOS")

        self._agregar_parrafo(
            "El establecimiento dispone de los servicios básicos necesarios para el desarrollo "
            "de sus actividades, garantizando el suministro continuo y seguro de agua potable, "
            "alcantarillado y electricidad. Estos servicios son proporcionados por las empresas "
            "concesionarias del sector, cumpliendo con los estándares de calidad y normativas "
            "vigentes."
        )

        self._nueva_subseccion("Abastecimiento de Agua Potable y Alcantarillado")
        self._agregar_parrafo(
            "El suministro de agua potable es proporcionado por la empresa sanitaria "
            "correspondiente al sector, asegurando una dotación adecuada para las operaciones "
            "del establecimiento y el consumo del personal. El sistema de distribución interna "
            "cumple con los requerimientos técnicos establecidos, garantizando la calidad y "
            "disponibilidad del recurso hídrico."
        )
        self._agregar_parrafo(
            "El recinto también cuenta con conexión a la red pública de alcantarillado, "
            "permitiendo la evacuación segura y controlada de las aguas servidas. Se implementan "
            "medidas de mantenimiento y monitoreo periódico para asegurar el correcto "
            "funcionamiento del sistema, evitando filtraciones o impactos ambientales."
        )

        self._nueva_subseccion("Suministro de Energía Eléctrica")
        self._agregar_parrafo(
            "El suministro eléctrico es provisto por la empresa distribuidora del sector, "
            "garantizando un abastecimiento estable y continuo de energía para el funcionamiento "
            "de los equipos, iluminación y demás sistemas operativos del establecimiento. La "
            "instalación eléctrica interna ha sido diseñada conforme a la normativa vigente, "
            "asegurando la eficiencia y seguridad en su uso."
        )
        self._agregar_parrafo(
            "Además, se cuenta con dispositivos de protección eléctrica para prevenir "
            "sobrecargas y garantizar la operatividad de los equipos en todo momento."
        )
        self._agregar_parrafo(
            "El establecimiento implementa buenas prácticas de eficiencia energética y un "
            "plan de mantenimiento preventivo para optimizar el consumo y minimizar riesgos "
            "asociados al uso de la red eléctrica."
        )
