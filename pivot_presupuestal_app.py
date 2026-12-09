
from __future__ import annotations

import io
import re
from datetime import date, datetime
from pathlib import Path

import pandas as pd
import streamlit as st
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

# ---------------------------------------------------------------------------
# Paleta y estilos — tomados directamente de formato_estado_del_ejercicio.xlsx
# ---------------------------------------------------------------------------
BURDEOS = "621333"     # encabezados de columnas
VERDE = "1E5B4F"       # encabezados de grupo ("Anual" / "Al periodo")
GRIS_TOTAL = "D9D9D9"  # fila de Total general
GRIS_SUBTOTAL = "1E5B4F"   # fila de Subtotal por unidad
DORADO_CAPITULO = "E6D7B8"  # fila de Subtotal por capítulo (dorado claro)
PREFIJO_SUBTOTAL_CAP = "Subtotal Capítulo"  # marca de la fila de subtotal por capítulo
FORMATO_MONEDA = '_-"$"* #,##0.00_-;\\-"$"* #,##0.00_-;_-"$"* "-"??_-;_-@_-'

THIN_GRIS = Side(style="thin", color="808080")
BORDE = Border(left=THIN_GRIS, right=THIN_GRIS, top=THIN_GRIS, bottom=THIN_GRIS)
THIN_BLANCO = Side(style="thin", color="FFFFFF")
BORDE_ENCABEZADO = Border(left=THIN_BLANCO, right=THIN_BLANCO, top=THIN_BLANCO, bottom=THIN_BLANCO)

MESES = ["ENE", "FEB", "MAR", "ABR", "MAY", "JUN", "JUL", "AGO", "SEP", "OCT", "NOV", "DIC"]
NOMBRES_MES = ["enero", "febrero", "marzo", "abril", "mayo", "junio", "julio",
               "agosto", "septiembre", "octubre", "noviembre", "diciembre"]

# ---------------------------------------------------------------------------
# Catálogos embebidos (código -> nombre),
# ---------------------------------------------------------------------------
CATALOGO_UNIDADES = {
    '100': 'Secretaría',
    '106': 'Coordinación de Legislación y Consulta',
    '107': 'Coordinación de lo Contencioso',
    '110': 'Unidad de Asuntos Jurídicos',
    '111': 'Coordinación de Comunicación Social',
    '112': 'Coordinación de Atención Legislativa',
    '117': 'Coordinación de Asuntos Internacionales',
    '119': 'Dirección General de Planeación y Evaluación de Políticas y Programas',
    '120': 'Dirección General del Servicio de Información Agroalimentaria y Pesquera',
    '200': 'Subsecretaría de Agricultura y Desarrollo Rural',
    '220': 'Unidad de Bienestar para el Campo',
    '221': 'Dirección General de Fertilizantes para el Bienestar',
    '222': 'Dirección General de Producción para el Bienestar',
    '225': 'Coordinación General de Producción Agrícola y Ganadera',
    '226': 'Dirección General de Producción Agrícola',
    '227': 'Dirección General de Producción Ganadera',
    '228': 'Dirección General de Implementación de Acuerdos Sectoriales',
    '230': 'Coordinación General de Comercialización y Financiamiento',
    '231': 'Dirección General de Precios y Ordenamiento Comercial',
    '232': 'Dirección General de Financiamiento y Gestión de Riesgos',
    '233': 'Dirección General de Agregación de Valor y Comercialización',
    '235': 'Coordinación General de Eficiencia Hídrica Agroalimentaria',
    '236': 'Dirección General de Eficiencia Hídrica en el Riego',
    '237': 'Dirección General de Eficiencia Hídrica en el Temporal',
    '240': 'Coordinación General de Innovación y Transición Agroecológica',
    '241': 'Dirección General de Innovación',
    '242': 'Dirección General de Transición Agroecológica',
    '245': 'Coordinación General de Sustentabilidad y Resiliencia Climática',
    '246': 'Dirección General de Sustentabilidad',
    '247': 'Dirección General de Financiamiento Verde',
    '250': 'Unidad de Operación Territorial y Eficiencia Hídrica Agroalimentaria',
    '251': 'Dirección General de Integración Territorial de Programas',
    '252': 'Dirección General de Intervención Territorial Estratégica',
    '253': 'Dirección General de Eficiencia Hídrica en Riego y Temporal',
    '260': 'Oficina de Representación en Aguascalientes',
    '261': 'Oficina de Representación en Baja California',
    '262': 'Oficina de Representación en Baja California Sur',
    '263': 'Oficina de Representación en Campeche',
    '264': 'Oficina de Representación en Coahuila',
    '265': 'Oficina de Representación en Colima',
    '266': 'Oficina de Representación en Chiapas',
    '267': 'Oficina de Representación en Chihuahua',
    '268': 'Oficina de Representación en la Ciudad de México',
    '269': 'Oficina de Representación en Durango',
    '270': 'Oficina de Representación en Guanajuato',
    '271': 'Oficina de Representación en Guerrero',
    '272': 'Oficina de Representación en Hidalgo',
    '273': 'Oficina de Representación en Jalisco',
    '274': 'Oficina de Representación en el Estado de México',
    '275': 'Oficina de Representación en Michoacán',
    '276': 'Oficina de Representación en Morelos',
    '277': 'Oficina de Representación en Nayarit',
    '278': 'Oficina de Representación en Nuevo León',
    '279': 'Oficina de Representación en Oaxaca',
    '280': 'Oficina de Representación en Puebla',
    '281': 'Oficina de Representación en Querétaro',
    '282': 'Oficina de Representación en Quintana Roo',
    '283': 'Oficina de Representación en San Luis Potosí',
    '284': 'Oficina de Representación en Sinaloa',
    '285': 'Oficina de Representación en Sonora',
    '286': 'Oficina de Representación en Tabasco',
    '287': 'Oficina de Representación en Tamaulipas',
    '288': 'Oficina de Representación en Tlaxcala',
    '289': 'Oficina de Representación en Veracruz',
    '290': 'Oficina de Representación en Yucatán',
    '291': 'Oficina de Representación en Zacatecas',
    '292': 'Oficina de Representación en la Región Lagunera',
    '500': 'Unidad de Administración y Finanzas',
    '510': 'Dirección General de Programación, Presupuesto y Finanzas',
    '511': 'Dirección General de Capital Humano y Desarrollo Organizacional',
    '512': 'Dirección General de Recursos Materiales, Inmuebles y Servicios',
    '513': 'Dirección General de Tecnologías de la Información y Comunicaciones',
    '800': 'Coordinación General de Información, Inteligencia y Evaluación',
    '810': 'Dirección General de Evaluación, Políticas y Programas',
    '811': 'Dirección General del Servicio de Información Agroalimentaria y Pesquera',
    '812': 'Dirección General de Planeación',
    '900': 'Coordinación General de Producción, Comercialización, Sustentabilidad e Innovación',
    '910': 'Unidad de Innovación, Sustentabilidad y Resiliencia Climática',
    '911': 'Dirección General de Desarrollo e Innovación',
    '912': 'Dirección General de Sustentabilidad y Resiliencia Climática',
    '920': 'Unidad de Producción, Comercialización y Financiamiento',
    '921': 'Dirección General de Producción Agrícola',
    '922': 'Dirección General de Producción Ganadera, Pesquera y Acuícola',
    '923': 'Dirección General de Precios, Ordenamiento Comercial y Valor Agregado',
    '924': 'Dirección General de Financiamiento y Gestión de Riesgos',
    'A1I': 'Universidad Autónoma Chapingo',
    'AFU': 'Comité Nacional para el Desarrollo Sustentable de la Caña de Azúcar',
    'B00': 'Servicio Nacional de Sanidad, Inocuidad y Calidad Agroalimentaria',
    'C00': 'Servicio Nacional de Inspección y Certificación de Semillas',
    'D00': 'Colegio Superior Agropecuario del Estado de Guerrero',
    'I00': 'Comisión Nacional de Acuacultura y Pesca',
    'I6L': 'Fideicomiso de Riesgo Compartido',
    'I9H': 'Instituto Nacional para el Desarrollo de Capacidades del Sector Rural, A.C.',
    'IZC': 'Colegio de Postgraduados',
    'IZI': 'Comisión Nacional de las Zonas Áridas',
    'JAG': 'Instituto Nacional de Investigaciones Forestales, Agrícolas y Pecuarias',
    'JAL': 'Productora de Semillas para el Bienestar',
    'JBK': 'Productora Nacional de Biológicos Veterinarios',
    'RJL': 'Instituto Mexicano de Investigación en Pesca y Acuacultura Sustentables',
    'VSS': 'Alimentación para el Bienestar, S.A. de C.V.',
    'VST': 'Leche para el Bienestar, S.A. de C.V.',
}

CATALOGO_GRUPO_UR = {
    '100': 'Sector Central',
    '106': 'Sector Central',
    '107': 'Sector Central',
    '110': 'Sector Central',
    '111': 'Sector Central',
    '112': 'Sector Central',
    '117': 'Sector Central',
    '119': 'Sector Central',
    '120': 'Sector Central',
    '200': 'Sector Central',
    '220': 'Sector Central',
    '221': 'Sector Central',
    '222': 'Sector Central',
    '225': 'Sector Central',
    '226': 'Sector Central',
    '227': 'Sector Central',
    '228': 'Sector Central',
    '230': 'Sector Central',
    '231': 'Sector Central',
    '232': 'Sector Central',
    '233': 'Sector Central',
    '235': 'Sector Central',
    '236': 'Sector Central',
    '237': 'Sector Central',
    '240': 'Sector Central',
    '241': 'Sector Central',
    '242': 'Sector Central',
    '245': 'Sector Central',
    '246': 'Sector Central',
    '247': 'Sector Central',
    '250': 'Sector Central',
    '251': 'Sector Central',
    '252': 'Sector Central',
    '253': 'Sector Central',
    '260': 'OREF',
    '261': 'OREF',
    '262': 'OREF',
    '263': 'OREF',
    '264': 'OREF',
    '265': 'OREF',
    '266': 'OREF',
    '267': 'OREF',
    '268': 'OREF',
    '269': 'OREF',
    '270': 'OREF',
    '271': 'OREF',
    '272': 'OREF',
    '273': 'OREF',
    '274': 'OREF',
    '275': 'OREF',
    '276': 'OREF',
    '277': 'OREF',
    '278': 'OREF',
    '279': 'OREF',
    '280': 'OREF',
    '281': 'OREF',
    '282': 'OREF',
    '283': 'OREF',
    '284': 'OREF',
    '285': 'OREF',
    '286': 'OREF',
    '287': 'OREF',
    '288': 'OREF',
    '289': 'OREF',
    '290': 'OREF',
    '291': 'OREF',
    '292': 'OREF',
    '500': 'Sector Central',
    '510': 'Sector Central',
    '511': 'Sector Central',
    '512': 'Sector Central',
    '513': 'Sector Central',
    '800': 'Sector Central',
    '810': 'Sector Central',
    '811': 'Sector Central',
    '812': 'Sector Central',
    '900': 'Sector Central',
    '910': 'Sector Central',
    '911': 'Sector Central',
    '912': 'Sector Central',
    '920': 'Sector Central',
    '921': 'Sector Central',
    '922': 'Sector Central',
    '923': 'Sector Central',
    '924': 'Sector Central',
    'A1I': 'Entidad Paraestatal',
    'AFU': 'Entidad Paraestatal',
    'B00': 'Órgano Desconcentrado',
    'C00': 'Órgano Desconcentrado',
    'D00': 'Órgano Desconcentrado',
    'I00': 'Órgano Desconcentrado',
    'I6L': 'Entidad Paraestatal',
    'I9H': 'Entidad Paraestatal',
    'IZC': 'Entidad Paraestatal',
    'IZI': 'Entidad Paraestatal',
    'JAG': 'Entidad Paraestatal',
    'JAL': 'Entidad Paraestatal',
    'JBK': 'Entidad Paraestatal',
    'RJL': 'Entidad Paraestatal',
    'VSS': 'Entidad Paraestatal',
    'VST': 'Entidad Paraestatal',
}


CATALOGO_PARTIDAS = {
    '11101': 'Dietas (Ramos Autónomos)',
    '11201': 'Haberes',
    '11301': 'Sueldos base',
    '11401': 'Retribuciones por adscripción en el extranjero',
    '12101': 'Honorarios',
    '12201': 'Remuneraciones al personal eventual',
    '12202': 'Compensaciones a sustitutos de profesores',
    '12301': 'Retribuciones por servicios en período de formación profesional',
    '12401': 'Retribución a los representantes de los trabajadores y de los patrones en la Junta Federal de Conciliación y Arbitraje',
    '13101': 'Prima quinquenal por años de servicios efectivos prestados',
    '13102': 'Acreditación por años de servicio en la docencia y al personal administrativo de las instituciones de educación superior',
    '13103': 'Prima de perseverancia por años de servicio activo en el Ejército, Fuerza Aérea y Armada Mexicanos',
    '13104': 'Antigüedad',
    '13201': 'Primas de vacaciones y dominical',
    '13202': 'Aguinaldo o gratificación de fin de año',
    '13204': 'Primas de vacaciones y dominical de áreas administrativas (Ramos Autónomos)',
    '13301': 'Remuneraciones por horas extraordinarias',
    '13401': 'Acreditación por titulación en la docencia',
    '13402': 'Acreditación al personal docente por años de estudio de licenciatura',
    '13403': 'Compensaciones por servicios especiales',
    '13404': 'Compensaciones por servicios eventuales',
    '13405': 'Compensaciones de retiro',
    '13406': 'Compensaciones de servicios',
    '13407': 'Compensaciones adicionales por servicios especiales',
    '13408': 'Asignaciones docentes, pedagógicas genéricas y específicas',
    '13409': 'Compensación por adquisición de material didáctico',
    '13410': 'Compensación por actualización y formación académica',
    '13411': 'Compensaciones a médicos residentes',
    '13412': 'Gastos contingentes para el personal radicado en el extranjero',
    '13413': 'Asignaciones para la conclusión de servicios en la Administración Pública Federal',
    '13414': 'Asignaciones conforme al régimen laboral',
    '13501': 'Sobrehaberes',
    '13601': 'Asignaciones de técnico',
    '13602': 'Asignaciones de mando',
    '13603': 'Asignaciones por comisión',
    '13604': 'Asignaciones de vuelo',
    '13605': 'Asignaciones de técnico especial',
    '13701': 'Honorarios especiales',
    '13801': 'Participaciones por vigilancia en el cumplimiento de las leyes y custodia de valores',
    '14101': 'Aportaciones al ISSSTE',
    '14102': 'Aportaciones al ISSFAM',
    '14103': 'Aportaciones al IMSS',
    '14104': 'Aportaciones de seguridad social contractuales',
    '14105': 'Aportaciones al seguro de cesantía en edad avanzada y vejez',
    '14201': 'Aportaciones al FOVISSSTE',
    '14202': 'Aportaciones al INFONAVIT',
    '14301': 'Aportaciones al Sistema de Ahorro para el Retiro',
    '14302': 'Depósitos para el ahorro solidario',
    '14401': 'Cuotas para el seguro de vida del personal civil',
    '14402': 'Cuotas para el seguro de vida del personal militar',
    '14403': 'Cuotas para el seguro de gastos médicos del personal civil',
    '14404': 'Cuotas para el seguro de separación individualizado',
    '14405': 'Cuotas para el seguro colectivo de retiro',
    '14406': 'Seguro de responsabilidad civil, asistencia legal y otros seguros',
    '15101': 'Cuotas para el fondo de ahorro del personal civil',
    '15102': 'Cuotas para el fondo de ahorro de generales, almirantes, jefes y oficiales',
    '15103': 'Cuotas para el fondo de trabajo del personal del Ejército, Fuerza Aérea y Armada Mexicanos',
    '15201': 'Indemnizaciones por accidentes en el trabajo',
    '15202': 'Pago de liquidaciones',
    '15203': 'Fondo para indemnizaciones (Ramos Autónomos)',
    '15301': 'Prestaciones de retiro',
    '15302': 'Prestaciones y previsiones de retiro (Ramos Autónomos)',
    '15401': 'Prestaciones establecidas por condiciones generales de trabajo o contratos colectivos de trabajo',
    '15402': 'Compensación garantizada',
    '15403': 'Asignaciones adicionales al sueldo',
    '15405': 'Compensación de Apoyo (Ramos Autónomos)',
    '15501': 'Apoyos a la capacitación de los servidores públicos',
    '15901': 'Otras prestaciones',
    '15902': 'Pago extraordinario por riesgo',
    '16101': 'Incrementos a las percepciones',
    '16102': 'Creación de plazas',
    '16103': 'Otras medidas de carácter laboral y económico',
    '16104': 'Previsiones para aportaciones al ISSSTE',
    '16105': 'Previsiones para aportaciones al FOVISSSTE',
    '16106': 'Previsiones para aportaciones al Sistema de Ahorro para el Retiro',
    '16107': 'Previsiones para aportaciones al seguro de cesantía en edad avanzada y vejez',
    '16108': 'Previsiones para los depósitos al ahorro solidario',
    '16109': 'Previsiones por adecuaciones a las estructuras ocupacionales',
    '17101': 'Estímulos por productividad y eficiencia',
    '17102': 'Estímulos al personal operativo',
    '21101': 'Materiales y útiles de oficina',
    '21102': 'Material electoral (Ramos Autónomos)',
    '21199': 'Materiales de administración, emisión de documentos y artículos oficiales (Solo Ramo 35)',
    '21201': 'Materiales y útiles de impresión y reproducción',
    '21301': 'Material estadístico y geográfico',
    '21401': 'Materiales y útiles consumibles para el procesamiento en equipos y bienes informáticos',
    '21501': 'Material de apoyo informativo',
    '21502': 'Material para información en actividades de investigación científica y tecnológica',
    '21601': 'Material de limpieza',
    '21701': 'Materiales y suministros para planteles educativos',
    '21801': 'Materiales para el registro e identificación de bienes y personas (Ramos Autónomos)',
    '22101': 'Productos alimenticios para el Ejército, Fuerza Aérea y Armada Mexicanos, y para los efectivos que participen en programas de seguridad pública',
    '22102': 'Productos alimenticios para personas derivado de la prestación de servicios públicos en unidades de salud, educativas, de readaptación social y otras',
    '22103': 'Productos alimenticios para el personal que realiza labores en campo o de supervisión',
    '22104': 'Productos alimenticios para el personal en las instalaciones de las dependencias y entidades',
    '22105': 'Productos alimenticios para la población en caso de desastres naturales',
    '22106': 'Productos alimenticios para el personal derivado de actividades extraordinarias',
    '22199': 'Alimentos y utensilios (Solo Ramo 35)',
    '22201': 'Productos alimenticios para animales',
    '22301': 'Utensilios para el servicio de alimentación',
    '23101': 'Productos alimenticios, agropecuarios y forestales adquiridos como materia prima',
    '23199': 'Materias primas y materiales de producción y comercialización (Solo Ramo 35)',
    '23201': 'Insumos textiles adquiridos como materia prima',
    '23301': 'Productos de papel, cartón e impresos adquiridos como materia prima',
    '23401': 'Combustibles, lubricantes, aditivos, carbón y sus derivados adquiridos como materia prima',
    '23501': 'Productos químicos, farmacéuticos y de laboratorio adquiridos como materia prima',
    '23601': 'Productos metálicos y a base de minerales no metálicos adquiridos como materia prima',
    '23701': 'Productos de cuero, piel, plástico y hule adquiridos como materia prima',
    '23801': 'Mercancías para su comercialización en tiendas del sector público',
    '23901': 'Otros productos adquiridos como materia prima',
    '23902': 'Petróleo, gas y sus derivados adquiridos como materia prima',
    '24101': 'Productos minerales no metálicos',
    '24199': 'Materiales y artículos de construcción y de reparación (Solo Ramo 35)',
    '24201': 'Cemento y productos de concreto',
    '24301': 'Cal, yeso y productos de yeso',
    '24401': 'Madera y productos de madera',
    '24501': 'Vidrio y productos de vidrio',
    '24601': 'Material eléctrico y electrónico',
    '24701': 'Artículos metálicos para la construcción',
    '24801': 'Materiales complementarios',
    '24901': 'Otros materiales y artículos de construcción y reparación',
    '25101': 'Productos químicos básicos',
    '25199': 'Productos químicos, farmacéuticos y de laboratorio (Solo Ramo 35)',
    '25201': 'Plaguicidas, abonos y fertilizantes',
    '25301': 'Medicinas y productos farmacéuticos',
    '25401': 'Materiales, accesorios y suministros médicos',
    '25501': 'Materiales, accesorios y suministros de laboratorio',
    '25601': 'Fibras sintéticas, hules, plásticos y derivados',
    '25901': 'Otros productos químicos',
    '26101': 'Combustibles, lubricantes y aditivos para vehículos terrestres, aéreos, marítimos, lacustres y fluviales destinados a la ejecución de programas de seguridad pública y nacional',
    '26102': 'Combustibles, lubricantes y aditivos para vehículos terrestres, aéreos, marítimos, lacustres y fluviales destinados a servicios públicos y la operación de programas públicos',
    '26103': 'Combustibles, lubricantes y aditivos para vehículos terrestres, aéreos, marítimos, lacustres y fluviales destinados a servicios administrativos',
    '26104': 'Combustibles, lubricantes y aditivos para vehículos terrestres, aéreos, marítimos, lacustres y fluviales asignados a servidores públicos',
    '26105': 'Combustibles, lubricantes y aditivos para maquinaria, equipo de producción y servicios administrativos',
    '26106': 'PIDIREGAS cargos variables',
    '26107': 'Combustibles nacionales para plantas productivas',
    '26108': 'Combustibles de importación para plantas productivas',
    '26199': 'Combustibles, lubricantes y aditivos (Solo Ramo 35)',
    '27101': 'Vestuario y uniformes',
    '27199': 'Vestuario, blancos, prendas de protección y artículos deportivos (Solo Ramo 35)',
    '27201': 'Prendas de protección personal',
    '27301': 'Artículos deportivos',
    '27401': 'Productos textiles',
    '27501': 'Blancos y otros productos textiles, excepto prendas de vestir',
    '28101': 'Sustancias y materiales explosivos',
    '28199': 'Materiales y suministros para seguridad (Solo Ramo 35)',
    '28201': 'Materiales de seguridad pública',
    '28301': 'Prendas de protección para seguridad pública y nacional',
    '29101': 'Herramientas menores',
    '29199': 'Herramientas, refacciones y accesorios menores (Solo Ramo 35)',
    '29201': 'Refacciones y accesorios menores de edificios',
    '29301': 'Refacciones y accesorios menores de mobiliario y equipo de administración, educacional y recreativo',
    '29401': 'Refacciones y accesorios para equipo de cómputo y telecomunicaciones',
    '29501': 'Refacciones y accesorios menores de equipo e instrumental médico y de laboratorio',
    '29601': 'Refacciones y accesorios menores de equipo de transporte',
    '29701': 'Refacciones y accesorios menores de equipo de defensa y seguridad',
    '29801': 'Refacciones y accesorios menores de maquinaria y otros equipos',
    '29901': 'Refacciones y accesorios menores otros bienes muebles',
    '31101': 'Servicio de energía eléctrica',
    '31199': 'Servicios básicos (Solo Ramo 35)',
    '31201': 'Servicio de gas',
    '31301': 'Servicio de agua',
    '31401': 'Servicio telefónico convencional',
    '31501': 'Servicio de telefonía celular',
    '31601': 'Servicio de radiolocalización',
    '31602': 'Servicios de telecomunicaciones',
    '31603': 'Servicios de Internet',
    '31701': 'Servicios de conducción de señales analógicas y digitales',
    '31702': 'Servicios de Procesamiento de Información',
    '31801': 'Servicio postal',
    '31802': 'Servicio telegráfico',
    '31901': 'Servicios integrales de telecomunicación',
    '31902': 'Contratación de otros servicios',
    '31903': 'Servicios generales para planteles educativos',
    '31904': 'Servicios integrales de infraestructura de cómputo',
    '32101': 'Arrendamiento de terrenos',
    '32199': 'Servicios de arrendamiento (Solo Ramo 35)',
    '32201': 'Arrendamiento de edificios y locales',
    '32301': 'Arrendamiento de equipo y bienes informáticos',
    '32302': 'Arrendamiento de mobiliario',
    '32303': 'Arrendamiento de equipo de telecomunicaciones',
    '32401': 'Arrendamiento de equipo e instrumental médico y de laboratorio',
    '32501': 'Arrendamiento de vehículos terrestres, aéreos, marítimos, lacustres y fluviales para la ejecución de programas de seguridad pública y nacional',
    '32502': 'Arrendamiento de vehículos terrestres, aéreos, marítimos, lacustres y fluviales para servicios públicos y la operación de programas públicos',
    '32503': 'Arrendamiento de vehículos terrestres, aéreos, marítimos, lacustres y fluviales para servicios administrativos',
    '32504': 'Arrendamiento de vehículos terrestres, aéreos, marítimos, lacustres y fluviales para desastres naturales',
    '32505': 'Arrendamiento de vehículos terrestres, aéreos, marítimos, lacustres y fluviales para servidores públicos',
    '32601': 'Arrendamiento de maquinaria y equipo',
    '32701': 'Patentes, derechos de autor, regalías y otros',
    '32901': 'Arrendamiento de sustancias y productos químicos',
    '32902': 'PIDIREGAS cargos fijos',
    '32903': 'Otros arrendamientos',
    '33101': 'Asesorías asociadas a convenios, tratados o acuerdos',
    '33102': 'Asesorías por controversias en el marco de los tratados internacionales',
    '33103': 'Consultorías para programas o proyectos financiados por organismos internacionales',
    '33104': 'Otras asesorías para la operación de programas',
    '33105': 'Servicios relacionados con procedimientos jurisdiccionales',
    '33106': 'Servicios legales, de contabilidad, auditoría y relacionados (Ramos Autónomos)',
    '33199': 'Servicios profesionales, científicos, técnicos y otros servicios (Solo Ramo 35)',
    '33201': 'Servicios de diseño, arquitectura, ingeniería y actividades relacionadas',
    '33301': 'Servicios de desarrollo de aplicaciones informáticas',
    '33302': 'Servicios estadísticos y geográficos',
    '33303': 'Servicios relacionados con certificación de procesos',
    '33304': 'Servicios de mantenimiento de aplicaciones informáticas',
    '33401': 'Servicios para capacitación a servidores públicos',
    '33501': 'Estudios e investigaciones',
    '33601': 'Servicios relacionados con traducciones',
    '33602': 'Otros servicios comerciales',
    '33603': 'Impresiones de documentos oficiales para la prestación de servicios públicos, identificación, formatos administrativos y fiscales, formas valoradas, certificados y títulos',
    '33604': 'Impresión y elaboración de material informativo derivado de la operación y administración de las dependencias y entidades',
    '33605': 'Información en medios masivos derivada de la operación y administración de las dependencias y entidades',
    '33606': 'Servicios de digitalización',
    '33701': 'Gastos de seguridad pública y nacional',
    '33702': 'Gastos en actividades de seguridad y logística del Estado Mayor Presidencial',
    '33801': 'Servicios de vigilancia',
    '33901': 'Subcontratación de servicios con terceros',
    '33902': 'Proyectos para prestación de servicios',
    '33903': 'Servicios integrales',
    '33904': 'Asignaciones derivadas de proyectos de asociación público privada',
    '33905': 'Servicios integrales en materia de seguridad pública y nacional',
    '33906': 'Asignaciones para cubrir el pago de obligaciones derivadas de títulos de concesión o de asignación',
    '34101': 'Servicios bancarios y financieros',
    '34199': 'Servicios financieros, bancarios y comerciales (Solo Ramo 35)',
    '34301': 'Gastos inherentes a la recaudación',
    '34401': 'Seguro de responsabilidad patrimonial del Estado',
    '34501': 'Seguros de bienes patrimoniales',
    '34601': 'Almacenaje, embalaje y envase',
    '34701': 'Fletes y maniobras',
    '34801': 'Comisiones por ventas',
    '34901': 'Otros servicios financieros, bancarios y comerciales (Ramos Autónomos)',
    '35101': 'Mantenimiento y conservación de inmuebles para la prestación de servicios administrativos',
    '35102': 'Mantenimiento y conservación de inmuebles para la prestación de servicios públicos',
    '35199': 'Servicios de instalación, reparación, mantenimiento y conservación (Solo Ramo 35)',
    '35201': 'Mantenimiento y conservación de mobiliario y equipo de administración',
    '35301': 'Mantenimiento y conservación de bienes informáticos',
    '35401': 'Instalación, reparación y mantenimiento de equipo e instrumental médico y de laboratorio',
    '35501': 'Mantenimiento y conservación de vehículos terrestres, aéreos, marítimos, lacustres y fluviales',
    '35601': 'Reparación y mantenimiento de equipo de defensa y seguridad',
    '35701': 'Mantenimiento y conservación de maquinaria y equipo',
    '35702': 'Mantenimiento y conservación de plantas e instalaciones productivas',
    '35801': 'Servicios de lavandería, limpieza e higiene',
    '35901': 'Servicios de jardinería y fumigación',
    '36101': 'Difusión de mensajes sobre programas y actividades gubernamentales',
    '36199': 'Servicios de comunicación social y publicidad (Solo Ramo 35)',
    '36201': 'Difusión de mensajes comerciales para promover la venta de productos o servicios',
    '36301': 'Servicios de creatividad, preproducción y producción de publicidad, excepto internet (Ramos Autónomos)',
    '36401': 'Servicios de revelado de fotografías (Ramos Autónomos)',
    '36601': 'Servicio de creación y difusión de contenido exclusivamente a través de Internet (Ramos Autónomos)',
    '36901': 'Servicios relacionados con monitoreo de información en medios masivos',
    '37101': 'Pasajes aéreos nacionales para labores en campo y de supervisión',
    '37102': 'Pasajes aéreos nacionales asociados a los programas de seguridad pública y nacional',
    '37103': 'Pasajes aéreos nacionales asociados a desastres naturales',
    '37104': 'Pasajes aéreos nacionales para servidores públicos de mando en el desempeño de comisiones y funciones oficiales',
    '37105': 'Pasajes aéreos internacionales asociados a los programas de seguridad pública y nacional',
    '37106': 'Pasajes aéreos internacionales para servidores públicos en el desempeño de comisiones y funciones oficiales',
    '37199': 'Servicios de traslado y viáticos (Solo Ramo 35)',
    '37201': 'Pasajes terrestres nacionales para labores en campo y de supervisión',
    '37202': 'Pasajes terrestres nacionales asociados a los programas de seguridad pública y nacional',
    '37203': 'Pasajes terrestres nacionales asociados a desastres naturales',
    '37204': 'Pasajes terrestres nacionales para servidores públicos de mando en el desempeño de comisiones y funciones oficiales',
    '37205': 'Pasajes terrestres internacionales asociados a los programas de seguridad pública y nacional',
    '37206': 'Pasajes terrestres internacionales para servidores públicos en el desempeño de comisiones y funciones oficiales',
    '37207': 'Pasajes terrestres nacionales por medio electrónico',
    '37301': 'Pasajes marítimos, lacustres y fluviales para labores en campo y de supervisión',
    '37302': 'Pasajes marítimos, lacustres y fluviales asociados a los programas de seguridad pública y nacional',
    '37303': 'Pasajes marítimos, lacustres y fluviales asociados a desastres naturales',
    '37304': 'Pasajes marítimos, lacustres y fluviales para servidores públicos de mando en el desempeño de comisiones y funciones oficiales',
    '37501': 'Viáticos nacionales para labores en campo y de supervisión',
    '37502': 'Viáticos nacionales asociados a los programas de seguridad pública y nacional',
    '37503': 'Viáticos nacionales asociados a desastres naturales',
    '37504': 'Viáticos nacionales para servidores públicos en el desempeño de funciones oficiales',
    '37601': 'Viáticos en el extranjero asociados a los programas de seguridad pública y nacional',
    '37602': 'Viáticos en el extranjero para servidores públicos en el desempeño de comisiones y funciones oficiales',
    '37701': 'Instalación del personal federal',
    '37801': 'Servicios integrales nacionales para servidores públicos en el desempeño de comisiones y funciones oficiales',
    '37802': 'Servicios integrales en el extranjero para servidores públicos en el desempeño de comisiones y funciones oficiales',
    '37901': 'Gastos para operativos y trabajos de campo en áreas rurales',
    '38101': 'Gastos de ceremonial del titular del Ejecutivo Federal',
    '38102': 'Gastos de ceremonial de los titulares de las dependencias y entidades',
    '38103': 'Gastos inherentes a la investidura presidencial',
    '38199': 'Servicios oficiales (Solo Ramo 35)',
    '38201': 'Gastos de orden social',
    '38301': 'Congresos y convenciones',
    '38401': 'Exposiciones',
    '38501': 'Gastos para alimentación de servidores públicos de mando',
    '39101': 'Funerales y pagas de defunción',
    '39199': 'Otros servicios generales (Solo Ramo 35)',
    '39201': 'Impuestos y derechos de exportación',
    '39202': 'Otros impuestos y derechos',
    '39301': 'Impuestos y derechos de importación',
    '39401': 'Erogaciones por resoluciones por autoridad competente',
    '39402': 'Indemnizaciones por expropiación de predios',
    '39403': 'Otras asignaciones derivadas de resoluciones de ley',
    '39501': 'Penas, multas, accesorios y actualizaciones',
    '39601': 'Pérdidas del erario federal',
    '39602': 'Otros gastos por responsabilidades',
    '39701': 'Erogaciones por pago de utilidades',
    '39801': 'Impuesto sobre nóminas',
    '39810': 'Otros impuestos sobre nóminas',
    '39901': 'Gastos de las Comisiones Internacionales de Límites y Aguas',
    '39902': 'Gastos de las oficinas del Servicio Exterior Mexicano',
    '39903': 'Asignaciones a los grupos parlamentarios (Ramos Autónomos)',
    '39904': 'Participaciones en órganos de gobierno',
    '39905': 'Actividades de coordinación con el Presidente Electo',
    '39906': 'Servicios Corporativos prestados por las Entidades Paraestatales a sus Organismos',
    '39907': 'Servicios prestados entre Organismos de una Entidad Paraestatal',
    '39908': 'Erogaciones por cuenta de terceros',
    '39909': 'Erogaciones recuperables',
    '39910': 'Apertura de Fondo Rotatorio',
    '41501': 'Transferencias para cubrir el déficit de operación y los gastos de administración asociados al otorgamiento de subsidios',
    '41601': 'Transferencias a entidades empresariales no financieras derivadas de la obtención de derechos',
    '43101': 'Subsidios a la producción',
    '43201': 'Subsidios a la distribución',
    '43301': 'Subsidios para inversión',
    '43401': 'Subsidios a la prestación de servicios públicos',
    '43501': 'Subsidios para cubrir diferenciales de tasas de interés',
    '43601': 'Subsidios para la adquisición de vivienda de interés social',
    '43701': 'Subsidios al consumo',
    '43801': 'Subsidios a Entidades Federativas y Municipios',
    '43901': 'Subsidios para capacitación y becas',
    '43902': 'Subsidios a fideicomisos privados y estatales',
    '44101': 'Gastos relacionados con actividades culturales, deportivas y de ayuda extraordinaria',
    '44102': 'Gastos por servicios de traslado de personas',
    '44103': 'Premios, recompensas, pensiones de gracia y pensión recreativa estudiantil',
    '44104': 'Premios, estímulos, recompensas, becas y seguros a deportistas',
    '44105': 'Apoyo a voluntarios que participan en diversos programas federales',
    '44106': 'Compensaciones por servicios de carácter social',
    '44107': 'Apoyo a representantes del Poder Legislativo y partidos políticos ante el Consejo General del IFE (Ramos Autónomos)',
    '44108': 'Dietas a consejeros electorales locales y distritales en el año electoral federal (Ramos Autónomos)',
    '44109': 'Apoyo para alimentos a funcionarios de casilla el día de la jornada electoral federal (Ramos Autónomos)',
    '44110': 'Apoyo financiero a consejeros electorales locales y distritales en año electoral federal (Ramos Autónomos)',
    '44199': 'Ayudas sociales (Solo Ramo 35)',
    '44201': 'Otras ayudas para programas de capacitación (Ramos Autónomos)',
    '44401': 'Apoyos a la investigación científica y tecnológica de instituciones académicas y sector público',
    '44402': 'Apoyos a la investigación científica y tecnológica en instituciones sin fines de lucro',
    '44501': 'Apoyo financiero al Comité Nacional de Supervisión y Evaluación y a la Comisión Nacional de Vigilancia locales y distritales del Registro Federal de Electores (Ramos Autónomos)',
    '44502': 'Financiamiento público a partidos políticos y agrupaciones políticas con registro autorizado (Ramos Autónomos)',
    '44801': 'Mercancías para su distribución a la población',
    '45201': 'Pago de pensiones y jubilaciones',
    '45202': 'Pago de pensiones y jubilaciones contractuales',
    '45203': 'Transferencias para el pago de pensiones y jubilaciones',
    '45901': 'Pago de sumas aseguradas',
    '45902': 'Prestaciones económicas distintas de pensiones y jubilaciones',
    '46101': 'Aportaciones a fideicomisos públicos',
    '46102': 'Aportaciones a mandatos públicos',
    '46199': 'Transferencias a fideicomisos, mandatos y otros análogos (Solo Ramo 35)',
    '46201': 'Aportaciones a Fideicomisos Públicos del Poder Legislativo (Ramos Autónomos)',
    '46301': 'Aportaciones a fideicomisos públicos del Poder Judicial (Ramos Autónomos)',
    '47101': 'Trasferencias para cuotas y aportaciones de seguridad social para el IMSS, ISSSTE e ISSFAM por obligación del Estado',
    '47102': 'Transferencias para cuotas y aportaciones a los seguros de retiro, cesantía en edad avanzada y vejez',
    '48101': 'Donativos a instituciones sin fines de lucro',
    '48199': 'Donativos (Solo Ramo 35)',
    '48201': 'Donativos a entidades federativas o municipios',
    '48301': 'Donativos a fideicomisos privados',
    '48401': 'Donativos a fideicomisos estatales',
    '48501': 'Donativos internacionales',
    '49199': 'Transferencias al exterior (Solo Ramo 35)',
    '49201': 'Cuotas y aportaciones a organismos internacionales',
    '49202': 'Otras aportaciones internacionales',
    '51101': 'Mobiliario',
    '51199': 'Mobiliario y equipo de administración (Solo Ramo 35)',
    '51201': 'Muebles, excepto de oficina y estantería',
    '51301': 'Bienes artísticos y culturales',
    '51501': 'Bienes informáticos',
    '51901': 'Equipo de administración',
    '51902': 'Adjudicaciones, expropiaciones e indemnizaciones de bienes muebles',
    '52101': 'Equipos y aparatos audiovisuales',
    '52199': 'Mobiliario y equipo educacional y recreativo (Solo Ramo 35)',
    '52201': 'Aparatos deportivos',
    '52301': 'Cámaras fotográficas y de video',
    '52901': 'Otro mobiliario y equipo educacional y recreativo',
    '53101': 'Equipo médico y de laboratorio',
    '53199': 'Equipo e instrumental médico y de laboratorio (Solo Ramo 35)',
    '53201': 'Instrumental médico y de laboratorio',
    '54101': 'Vehículos y equipo terrestres, para la ejecución de programas de seguridad pública y nacional',
    '54102': 'Vehículos y equipo terrestres, destinados exclusivamente para desastres naturales',
    '54103': 'Vehículos y equipo terrestres, destinados a servicios públicos y la operación de programas públicos',
    '54104': 'Vehículos y equipo terrestres, destinados a servicios administrativos',
    '54105': 'Vehículos y equipo terrestres, destinados a servidores públicos',
    '54199': 'Vehículos y equipo de transporte (Solo Ramo 35)',
    '54201': 'Carrocerías y remolques',
    '54301': 'Vehículos y equipo aéreos, para la ejecución de programas de seguridad pública y nacional',
    '54302': 'Vehículos y equipo aéreos, destinados exclusivamente para desastres naturales',
    '54303': 'Vehículos y equipo aéreos, destinados a servicios públicos y la operación de programas públicos',
    '54401': 'Equipo ferroviario',
    '54501': 'Vehículos y equipo marítimo, para la ejecución de programas de seguridad pública y nacional',
    '54502': 'Vehículos y equipo marítimo, destinados a servicios públicos y la operación de programas públicos',
    '54503': 'Construcción de embarcaciones',
    '54901': 'Otros equipos de transporte',
    '55101': 'Maquinaria y equipo de defensa y seguridad pública',
    '55102': 'Equipo de seguridad pública y nacional',
    '55199': 'Equipo de defensa y seguridad (Solo Ramo 35)',
    '56101': 'Maquinaria y equipo agropecuario',
    '56199': 'Maquinaria, otros equipos y herramientas (Solo Ramo 35)',
    '56201': 'Maquinaria y equipo industrial',
    '56301': 'Maquinaria y equipo de construcción',
    '56401': 'Sistemas de aire acondicionado, calefacción y de refrigeración industrial y comercial',
    '56501': 'Equipos y aparatos de comunicaciones y telecomunicaciones',
    '56601': 'Maquinaria y equipo eléctrico y electrónico',
    '56701': 'Herramientas y máquinas herramienta',
    '56901': 'Bienes muebles por arrendamiento financiero',
    '56902': 'Otros bienes muebles',
    '57101': 'Animales de reproducción',
    '57199': 'Activos biológicos (Solo Ramo 35)',
    '57201': 'Porcinos',
    '57301': 'Aves',
    '57401': 'Ovinos y caprinos',
    '57501': 'Peces y acuicultura',
    '57601': 'Animales de trabajo',
    '57701': 'Animales de custodia y vigilancia',
    '57801': 'Árboles y plantas',
    '57901': 'Otros activos biológicos',
    '58101': 'Terrenos',
    '58199': 'Bienes inmuebles (Solo Ramo 35)',
    '58301': 'Edificios y locales',
    '58901': 'Adjudicaciones, expropiaciones e indemnizaciones de inmuebles',
    '58902': 'Bienes inmuebles en la modalidad de proyectos de infraestructura productiva de largo plazo',
    '58903': 'Bienes inmuebles por arrendamiento financiero',
    '58904': 'Otros bienes inmuebles',
    '59101': 'Software',
    '59199': 'Activos intangibles (Solo Ramo 35)',
    '59401': 'Derechos (Ramos Autónomos)',
    '59701': 'Licencias informáticas e intelectuales (Ramos Autónomos)',
    '59901': 'Otros activos intangibles (Ramos Autónomos)',
    '61201': 'Edificación no habitacional (Ramos Autónomos)',
    '61701': 'Instalaciones y equipamiento en construcciones (Ramos Autónomos)',
    '62101': 'Obras de construcción para edificios habitacionales',
    '62102': 'Mantenimiento y rehabilitación de edificaciones habitacionales',
    '62199': 'Obra pública en bienes propios (Solo Ramo 35)',
    '62201': 'Obras de construcción para edificios no habitacionales',
    '62202': 'Mantenimiento y rehabilitación de edificaciones no habitacionales',
    '62301': 'Construcción de obras para el abastecimiento de agua, petróleo, gas, electricidad y telecomunicaciones',
    '62302': 'Mantenimiento y rehabilitación de obras para el abastecimiento de agua, petróleo, gas, electricidad y telecomunicaciones',
    '62401': 'Obras de preedificación en terrenos de construcción',
    '62402': 'Construcción de obras de urbanización',
    '62403': 'Mantenimiento y rehabilitación de obras de urbanización',
    '62501': 'Construcción de vías de comunicación',
    '62502': 'Mantenimiento y rehabilitación de las vías de comunicación',
    '62601': 'Otras construcciones de ingeniería civil u obra pesada',
    '62602': 'Mantenimiento y rehabilitación de otras obras de ingeniería civil u obras pesadas',
    '62701': 'Instalaciones y obras de construcción especializada',
    '62901': 'Ensamble y edificación de construcciones prefabricadas',
    '62902': 'Obras de terminación y acabado de edificios',
    '62903': 'Servicios de supervisión de obras',
    '62904': 'Servicios para la liberación de derechos de vía',
    '62905': 'Otros servicios relacionados con obras públicas',
    '72401': 'Adquisición de acciones o aumento en la participación estatal de capital en el sector privado con fines de política económica',
    '72501': 'Adquisición de acciones de organismos internacionales',
    '73101': 'Adquisición de bonos',
    '73501': 'Adquisición de obligaciones',
    '73901': 'Fideicomisos para adquisición de títulos de crédito',
    '73902': 'Adquisición de acciones',
    '73903': 'Adquisición de otros valores',
    '74201': 'Créditos directos para actividades productivas otorgados a entidades paraestatales empresariales y no financieras con fines de política económica',
    '74401': 'Créditos directos para actividades productivas otorgados a entidades federativas y municipios con fines de política económica',
    '74501': 'Créditos directos para actividades productivas otorgados al sector privado con fines de política económica',
    '74502': 'Fideicomisos para financiamiento de obras',
    '74503': 'Fideicomisos para financiamientos agropecuarios',
    '74504': 'Fideicomisos para financiamientos industriales',
    '74505': 'Fideicomisos para financiamientos al comercio y otros servicios',
    '74506': 'Fideicomisos para financiamientos de vivienda',
    '75501': 'Inversiones en fideicomisos públicos empresariales y no financieros considerados entidades paraestatales',
    '75601': 'Inversiones en fideicomisos públicos considerados entidades paraestatales',
    '75602': 'Inversiones en mandatos y otros análogos',
    '75901': 'Aportaciones a fideicomisos, mandatos y otros análogos del sector privado',
    '79901': 'Erogaciones contingentes',
    '79902': 'Provisiones para erogaciones especiales',
    '81101': 'Fondo General de Participaciones',
    '81201': 'Fondo de Fomento Municipal',
    '81401': 'Otros conceptos participables de la Federación a entidades federativas',
    '83101': 'Aportaciones federales a las entidades federativas y municipios para servicios personales',
    '83102': 'Aportaciones federales a las entidades federativas y municipios para aportaciones al ISSSTE',
    '83103': 'Aportaciones federales a las entidades federativas y municipios para gastos de operación',
    '83104': 'Aportaciones federales a las entidades federativas y municipios para gastos de inversión',
    '83105': 'Aportaciones federales a las entidades federativas y municipios',
    '83106': 'Aportaciones federales a las entidades federativas y municipios para incrementos a las percepciones',
    '83107': 'Aportaciones federales a las entidades federativas y municipios para creación de plazas',
    '83108': 'Aportaciones federales a las entidades federativas y municipios para otras medidas de carácter laboral y económicas',
    '83109': 'Aportaciones federales a las entidades federativas y municipios para aportaciones al FOVISSSTE',
    '83110': 'Aportaciones federales a las entidades federativas y municipios por previsiones para aportaciones al ISSSTE',
    '83111': 'Aportaciones federales a las entidades federativas y municipios por previsiones para aportaciones al FOVISSSTE',
    '83112': 'Aportaciones federales a las entidades federativas y municipios para aportaciones al sistema de ahorro para el retiro',
    '83113': 'Aportaciones federales a las entidades federativas y municipios para aportaciones al seguro de cesantía en edad avanzada y vejez',
    '83114': 'Aportaciones federales a las entidades federativas y municipios para los depósitos al ahorro solidario',
    '83115': 'Aportaciones federales a las entidades federativas y municipios por previsiones para aportaciones al sistema de ahorro para el retiro',
    '83116': 'Aportaciones federales a las entidades federativas y municipios por previsiones para aportaciones al seguro de cesantía en edad avanzada y vejez',
    '83117': 'Aportaciones federales a las entidades federativas y municipios por previsiones para los depósitos al ahorro solidario',
    '83118': 'Aportaciones de la Federación a los organismos del Sistema Nacional de Coordinación Fiscal',
    '83401': 'Aportaciones de la federación al sistema de protección social',
    '83501': 'Asignaciones compensatorias a entidades federativas',
    '85101': 'Convenios de reasignación',
    '91101': 'Amortización de la deuda interna con instituciones de crédito',
    '91102': 'Amortización de la deuda interna derivada de proyectos de infraestructura productiva de largo plazo',
    '91201': 'Amortización de la deuda por emisión de valores gubernamentales',
    '91301': 'Amortización de arrendamientos financieros nacionales',
    '91302': 'Amortización de arrendamientos financieros especiales',
    '91401': 'Amortización de la deuda externa con instituciones de crédito',
    '91402': 'Amortización de la deuda externa derivada de proyectos de infraestructura productiva de largo plazo',
    '91501': 'Amortización de la deuda con organismos financieros internacionales',
    '91601': 'Amortización de la deuda bilateral',
    '91701': 'Amortización de la deuda externa por bonos',
    '91801': 'Amortización de arrendamientos financieros internacionales',
    '92101': 'Intereses de la deuda interna con instituciones de crédito',
    '92102': 'Intereses de la deuda interna derivada de proyectos de infraestructura productiva de largo plazo',
    '92201': 'Intereses derivados de la colocación de valores gubernamentales',
    '92301': 'Intereses por arrendamientos financieros nacionales',
    '92302': 'Intereses por arrendamientos financieros especiales',
    '92401': 'Intereses de la deuda externa con instituciones de crédito',
    '92402': 'Intereses de la deuda externa derivada de proyectos de infraestructura productiva de largo plazo',
    '92501': 'Intereses de la deuda con organismos financieros internacionales',
    '92601': 'Intereses de la deuda bilateral',
    '92701': 'Intereses derivados de la colocación externa de bonos',
    '92801': 'Intereses por arrendamientos financieros internacionales',
    '93101': 'Comisiones de la deuda interna',
    '93201': 'Comisiones de la deuda externa',
    '94101': 'Gastos de la deuda interna',
    '94201': 'Gastos de la deuda externa',
    '95101': 'Costo por coberturas',
    '96101': 'Apoyos a intermediarios financieros',
    '96201': 'Apoyos a ahorradores y deudores de la banca',
    '99101': 'Adeudos de ejercicios fiscales anteriores',
}

CATALOGO_PROGRAMAS = {
    'B004': 'Adquisición de leche nacional',
    'B005': 'Producción y comercialización de Biológicos Veterinarios',
    'B006': 'Adquisición, industrialización y comercialización de productos agroalimentarios',
    'E001': 'Desarrollo, aplicación de programas educativos e investigación en materia agroalimentaria',
    'E006': 'Generación de Proyectos de Investigación',
    'G001': 'Regulación, supervisión y aplicación de las políticas públicas',
    'K017': 'Infraestructura para el desarrollo rural sustentable',
    'M001': 'Actividades de apoyo administrativo',
    'O001': 'Actividades de apoyo a la función pública y buen gobierno',
    'P001': 'Diseño y Aplicación de la Política Agropecuaria',
    'P021': 'Aplicación de la Política Agropecuaria',
    'Q004': 'Desarrollo y aplicación de programas y proyectos educativos y de investigación en el sector agroalimentario',
    'S052': 'Programa de Abasto Social y Precios de Garantía a cargo de Leche para el Bienestar, S.A. de C.V.',
    'S053': 'Programa de Abasto Rural',
    'S263': 'Sanidad e Inocuidad Agroalimentaria',
    'S290': 'Acopio para el Bienestar',
    'S292': 'Fertilizantes para el Bienestar',
    'S293': 'Producción para el Bienestar',
    'S304': 'Pesca y Acuacultura Sustentables',
    'S318': 'Comercio Justo',
    'U027': 'Soberanía Alimentaria',
    'W001': 'Operaciones ajenas',
}

CATALOGO_CAPITULOS = {
    '1000': 'Servicios Personales',
    '2000': 'Materiales y Suministros',
    '3000': 'Servicios Generales',
    '4000': 'Transferencias, Asignaciones, Subsidios y Otras Ayudas',
    '5000': 'Bienes Muebles, Inmuebles e Intangibles',
    '6000': 'Inversión Pública',
    '7000': 'Inversiones Financieras y Otras Provisiones',
    '8000': 'Participaciones y Aportaciones',
    '9000': 'Deuda Pública',
}

# ---------------------------------------------------------------------------
# Definición de familias de importes por fuente
# (columna total ya existente en el original, o None si hay que sumarla)
# ---------------------------------------------------------------------------
def _cols_sicop(prefijo_2letras: list[str]) -> list[str]:
    return prefijo_2letras


FAMILIAS_SICOP = {
    "ORIGINAL": (["OREN", "ORFE", "ORMR", "ORAB", "ORMY", "ORJN", "ORJL", "ORAG", "ORSE", "OROC", "ORNO", "ORDI"], "ORIGINAL"),
    "AMPLIACION": (["AMEN", "AMFE", "AMMR", "AMAB", "AMMY", "AMJN", "AMJL", "AMAG", "AMSE", "AMOC", "AMNO", "AMDI"], "AMPLIACION"),
    "REDUCCION": (["REEN", "REFE", "REMR", "REAB", "REMY", "REJN", "REJL", "REAG", "RESE", "REOC", "RENO", "REDI"], "REDUCCION"),
    "RESERVAS": (["RESERVA_ENE", "RESERVA_FEB", "RESERVA_MZO", "RESERVA_ABR", "RESERVA_MAY", "RESERVA_JUN",
                  "RESERVA_JUL", "RESERVA_AGO", "RESERVA_SEP", "RESERVA_OCT", "RESERVA_NOV", "RESERVA_DIC"], "RESERVAS"),
    "MODIFICADO_AUTORIZADO": (["MOEN", "MOFE", "MOMR", "MOAB", "MOMY", "MOJN", "MOJL", "MOAG", "MOSE", "MOOC", "MONO", "MODI"], "MODIFICADO_AUTORIZADO"),
    "COMPROMETIDO": (["COEN", "COFE", "COMR", "COAB", "COMY", "COJN", "COJL", "COAG", "COSE", "COOC", "CONO", "CODI"], "COMPROMETIDO"),
    "EJERCIDO": (["EJEN", "EJFE", "EJMR", "EJAB", "EJMY", "EJJN", "EJJL", "EJAG", "EJSE", "EJOC", "EJNO", "EJDI"], "EJERCIDO"),
    "DEVENGADO": (["DVEN", "DVFE", "DVMR", "DVAB", "DVMY", "DVJN", "DVJL", "DVAG", "DVSE", "DVOC", "DVNO", "DVDI"], "DEVENGADO"),
    "EJERCIDO_TRAMITE": (["EJTREN", "EJTRFE", "EJTRMR", "EJTRAB", "EJTRMY", "EJTRJN", "EJTRJL", "EJTRAG",
                          "EJTRSE", "EJTROC", "EJTRNO", "EJTRDI"], "EJERCIDO_TRAMITE"),
}
CLAVES_SICOP = {"modificado": "MODIFICADO_AUTORIZADO", "ejercido": "EJERCIDO", "comprometido": "COMPROMETIDO"}

FAMILIAS_MAP = {
    f"{pref}": ([f"{pref}_{m}" for m in MESES], None)
    for pref in ["ORI", "AMP", "RED", "MOD", "CONG", "DESCONG", "EJE"]
}
CLAVES_MAP = {"modificado": "MOD", "ejercido": "EJE", "comprometido": None}

NOMBRES_FAMILIA = {
    "ORIGINAL": "Original", "ORI": "Original",
    "AMPLIACION": "Ampliación", "AMP": "Ampliación",
    "REDUCCION": "Reducción", "RED": "Reducción",
    "RESERVAS": "Reservas",
    "MODIFICADO_AUTORIZADO": "Modificado", "MOD": "Modificado",
    "COMPROMETIDO": "Comprometido",
    "EJERCIDO": "Ejercido", "EJE": "Ejercido",
    "DEVENGADO": "Devengado",
    "EJERCIDO_TRAMITE": "Ejercido en trámite",
    "CONG": "Congelado", "DESCONG": "Descongelado",
}

FUENTES = {
    "MAP": "Módulo de Adecuaciones Presupuestarias (MAP)",
    "SICOP": "Sistema de Contabilidad y Presupuesto (SICOP)",
}

# Normalización de Unidad Responsable — para que claves legadas o alternas
# se agrupen bajo el código vigente antes de buscar el nombre.
MAPEO_UR_BASE = {
    "G00": "811", "108": "810", "113": "250", "121": "260", "122": "261", "123": "262",
    "124": "263", "125": "264", "126": "265", "127": "266", "128": "267", "129": "268",
    "130": "269", "131": "270", "132": "271", "133": "272", "134": "273", "135": "274",
    "136": "275", "137": "276", "138": "277", "139": "278", "140": "279", "141": "280",
    "142": "281", "143": "282", "144": "283", "145": "284", "146": "285", "147": "286",
    "148": "287", "149": "288", "150": "289", "151": "290", "152": "291", "153": "292",
    "215": "220", "300": "225", "310": "226", "700": "227", "600": "230", "612": "231",
    "312": "232", "315": "233", "400": "235", "311": "237", "314": "245",
}
FUSION_URS = {
    "810": "119", "812": "119", "811": "120", "235": "250", "236": "253",
    "237": "253", "225": "900", "245": "910", "241": "911", "246": "912", "247": "912",
    "230": "920", "226": "921", "227": "922", "231": "923", "232": "924",
}


def normalizar_ur(codigo) -> str:
    """Aplica el mismo encadenamiento MAPEO_UR_2026_BASE -> FUSION_URS_2026 que
    usa tu Dashboard de Austeridad, para que un código legado o alterno caiga
    bajo el mismo código vigente que usa el catálogo de nombres."""
    clave = str(codigo).strip()
    clave = MAPEO_UR_BASE.get(clave, clave)
    clave = FUSION_URS.get(clave, clave)
    return clave


# ---------------------------------------------------------------------------
# Catálogos (código -> nombre) — usan los diccionarios embebidos de arriba.
# Si algún día quieres editar un catálogo sin tocar el código, puedes seguir
# poniendo un catalogs/<nombre_archivo> junto al script: si existe, sus
# filas se agregan encima del catálogo embebido (y lo pisan si el código se
# repite).
# ---------------------------------------------------------------------------
CATALOGS_DIR = Path(__file__).parent / "catalogs"
_CATALOGOS_EMBEBIDOS = {
    "unidades.csv": CATALOGO_UNIDADES,
    "partidas.csv": CATALOGO_PARTIDAS,
    "programas.csv": CATALOGO_PROGRAMAS,
    "capitulos.csv": CATALOGO_CAPITULOS,
}


@st.cache_data(show_spinner=False)
def cargar_catalogo(nombre_archivo: str, col_codigo: str, col_nombre: str) -> dict[str, str]:
    cat = dict(_CATALOGOS_EMBEBIDOS.get(nombre_archivo, {}))
    ruta = CATALOGS_DIR / nombre_archivo
    if ruta.exists():
        try:
            extra = pd.read_csv(ruta, dtype=str)
            extra[col_codigo] = extra[col_codigo].str.strip()
            cat.update(dict(zip(extra[col_codigo], extra[col_nombre])))
        except Exception:
            pass
    return cat


def etiqueta_con_nombre(codigo, catalogo: dict[str, str]) -> str:
    if pd.isna(codigo):
        return "(sin dato)"
    clave = str(codigo).strip()
    clave_num = clave.split(".")[0] if clave.replace(".", "", 1).isdigit() else clave
    nombre = catalogo.get(clave) or catalogo.get(clave_num)
    return f"{clave} — {nombre}" if nombre else clave


# ---------------------------------------------------------------------------
# Carga y preparación de datos crudos
# ---------------------------------------------------------------------------
@st.cache_data(show_spinner="Leyendo archivo...")
def cargar_crudo(archivo_bytes: bytes, nombre_archivo: str, fuente: str) -> pd.DataFrame:
    buffer = io.BytesIO(archivo_bytes)
    if nombre_archivo.lower().endswith((".xlsx", ".xls")):
        df = pd.read_excel(buffer)
    else:
        encodings = ["utf-8", "latin-1", "cp1252"]
        df = None
        for enc in encodings:
            try:
                buffer.seek(0)
                df = pd.read_csv(buffer, encoding=enc, low_memory=False)
                break
            except UnicodeDecodeError:
                continue
        if df is None:
            raise ValueError("No se pudo leer el archivo con ninguna codificación común (utf-8/latin-1/cp1252).")
    df.columns = [str(c).strip() for c in df.columns]

    if fuente == "SICOP":
        for c in ["CAPITULO", "CONCEPTO", "PARTIDA_GENERICA", "PARTIDA_ESPECIFICA"]:
            if c in df.columns:
                df[c] = pd.to_numeric(df[c], errors="coerce").fillna(0).astype(int)
        if {"CAPITULO", "CONCEPTO", "PARTIDA_GENERICA", "PARTIDA_ESPECIFICA"}.issubset(df.columns):
            df["Partida"] = (df["CAPITULO"] * 10000 + df["CONCEPTO"] * 1000
                              + df["PARTIDA_GENERICA"] * 100 + df["PARTIDA_ESPECIFICA"])
        if "ID_UNIDAD" in df.columns:
            df["Unidad Responsable (código en la base)"] = df["ID_UNIDAD"].astype(str).str.strip()
            df["Unidad Responsable"] = df["Unidad Responsable (código en la base)"].apply(normalizar_ur)
        if "PROGRAMA_PRESUPUESTARIO" in df.columns:
            df["Programa"] = df["PROGRAMA_PRESUPUESTARIO"].astype(str).str.strip()
    elif fuente == "MAP":
        if "PARTIDA" in df.columns:
            df["Partida"] = pd.to_numeric(df["PARTIDA"], errors="coerce")
        if "UNIDAD" in df.columns:
            df["Unidad Responsable (código en la base)"] = df["UNIDAD"].astype(str).str.strip()
            df["Unidad Responsable"] = df["Unidad Responsable (código en la base)"].apply(normalizar_ur)
        if "PROGRAMA" in df.columns:
            df["Programa"] = df["PROGRAMA"].astype(str).str.strip()

    if "Partida" in df.columns:
        df["Capitulo"] = (pd.to_numeric(df["Partida"], errors="coerce") // 10000).astype("Int64")

    return df


def solo_nombre(codigo, catalogo: dict[str, str]) -> str:
    if pd.isna(codigo):
        return ""
    clave = str(codigo).strip()
    clave_num = clave.split(".")[0] if clave.replace(".", "", 1).isdigit() else clave
    return catalogo.get(clave) or catalogo.get(clave_num) or ""


def enriquecer_con_catalogos(df: pd.DataFrame) -> pd.DataFrame:
    cat_ur = cargar_catalogo("unidades.csv", "codigo_ur", "nombre_ur")
    cat_partidas = cargar_catalogo("partidas.csv", "partida", "nombre_partida")
    cat_programas = cargar_catalogo("programas.csv", "programa", "nombre_programa")
    cat_capitulos = cargar_catalogo("capitulos.csv", "capitulo", "nombre_capitulo")

    nuevas = {}
    if "Unidad Responsable" in df.columns:
        nuevas["Nombre de la Unidad Responsable"] = df["Unidad Responsable"].apply(lambda x: solo_nombre(x, cat_ur))
        nuevas["Unidad Responsable (nombre)"] = df["Unidad Responsable"].apply(lambda x: etiqueta_con_nombre(x, cat_ur))
    if "Partida" in df.columns:
        nuevas["Nombre Partida"] = df["Partida"].apply(lambda x: solo_nombre(x, cat_partidas))
        nuevas["Partida (nombre)"] = df["Partida"].apply(lambda x: etiqueta_con_nombre(x, cat_partidas))
    if "Programa" in df.columns:
        nuevas["Nombre Programa"] = df["Programa"].apply(lambda x: solo_nombre(x, cat_programas))
        nuevas["Programa (nombre)"] = df["Programa"].apply(lambda x: etiqueta_con_nombre(x, cat_programas))
    if "Capitulo" in df.columns:
        nuevas["Nombre Capítulo"] = df["Capitulo"].apply(lambda x: solo_nombre(x, cat_capitulos))
        nuevas["Capítulo (nombre)"] = df["Capitulo"].apply(lambda x: etiqueta_con_nombre(x, cat_capitulos))
    return pd.concat([df, pd.DataFrame(nuevas, index=df.index)], axis=1)


def agregar_periodos_y_disponible(df: pd.DataFrame, fuente: str, mes_corte_idx: int) -> tuple[pd.DataFrame, list[str]]:
    """Agrega columnas '<Familia> (Anual)' y '<Familia> (Al <mes>)' por cada
    familia de importes disponible, más 'Disponible (Anual)'/'Disponible (Al <mes>)'.
    Regresa el df enriquecido y la lista de columnas de valor calculadas (en orden lógico)."""
    familias = FAMILIAS_SICOP if fuente == "SICOP" else FAMILIAS_MAP
    claves = CLAVES_SICOP if fuente == "SICOP" else CLAVES_MAP
    mes_label = NOMBRES_MES[mes_corte_idx].capitalize()

    df = df.copy()
    columnas_valor = []
    for fam, (cols_mensuales, col_total_existente) in familias.items():
        presentes = [c for c in cols_mensuales if c in df.columns]
        if not presentes:
            continue
        nombre_bonito = NOMBRES_FAMILIA.get(fam, fam)
        col_anual = f"{nombre_bonito} (Anual)"
        if col_total_existente and col_total_existente in df.columns:
            df[col_anual] = pd.to_numeric(df[col_total_existente], errors="coerce").fillna(0)
        else:
            df[col_anual] = df[presentes].apply(pd.to_numeric, errors="coerce").fillna(0).sum(axis=1)

        cols_al_periodo = [c for c in cols_mensuales[: mes_corte_idx + 1] if c in df.columns]
        col_periodo = f"{nombre_bonito} (Al {mes_label})"
        df[col_periodo] = df[cols_al_periodo].apply(pd.to_numeric, errors="coerce").fillna(0).sum(axis=1) if cols_al_periodo else 0.0

        columnas_valor += [col_anual, col_periodo]

    # Disponible = Modificado - Ejercido - Comprometido 
    nombre_mod = NOMBRES_FAMILIA.get(claves["modificado"])
    nombre_eje = NOMBRES_FAMILIA.get(claves["ejercido"])
    nombre_com = NOMBRES_FAMILIA.get(claves["comprometido"]) if claves["comprometido"] else None

    col_mod_anual, col_mod_periodo = f"{nombre_mod} (Anual)", f"{nombre_mod} (Al {mes_label})"
    col_eje_anual = f"{nombre_eje} (Anual)"
    if col_mod_anual in df.columns and col_eje_anual in df.columns:
        com_anual = df[f"{nombre_com} (Anual)"] if nombre_com and f"{nombre_com} (Anual)" in df.columns else 0
        com_periodo = df[f"{nombre_com} (Al {mes_label})"] if nombre_com and f"{nombre_com} (Al {mes_label})" in df.columns else 0
        # Reservado también se resta, igual que la fórmula de la plantilla
        # (=+G-F-H-M: Modificado - Reservado - Comprometido - Ejercido) que
        # escribe el Excel. MAP no trae Reservas, así que ahí vale 0.
        res_anual = df["Reservas (Anual)"] if "Reservas (Anual)" in df.columns else 0
        res_periodo = df[f"Reservas (Al {mes_label})"] if f"Reservas (Al {mes_label})" in df.columns else 0
        df["Disponible (Anual)"] = df[col_mod_anual] - res_anual - df[col_eje_anual] - com_anual
        df["Disponible (Al " + mes_label + ")"] = df[col_mod_periodo] - res_periodo - df[col_eje_anual] - com_periodo
        columnas_valor += ["Disponible (Anual)", f"Disponible (Al {mes_label})"]

    # "Ejercido real" (solo SICOP) = Ejercido + Devengado + Ejercido en trámite,
    # sin tocar "Ejercido", porque el formato estándar de Estado del Ejercicio OREF usa Ejercido solo.
    if fuente == "SICOP" and all(f"{n} (Anual)" in df.columns for n in ["Ejercido", "Devengado", "Ejercido en trámite"]):
        df["Ejercido real (Anual)"] = df["Ejercido (Anual)"] + df["Devengado (Anual)"] + df["Ejercido en trámite (Anual)"]
        df[f"Ejercido real (Al {mes_label})"] = (df["Ejercido (Anual)"] + df[f"Devengado (Al {mes_label})"]
                                                  + df[f"Ejercido en trámite (Al {mes_label})"])
        columnas_valor += ["Ejercido real (Anual)", f"Ejercido real (Al {mes_label})"]

    return df, columnas_valor


def construir_reporte_plantilla(df: pd.DataFrame, fuente: str, mes_corte_idx: int,
                                por_capitulo: bool = False):
    """Reproduce exactamente el formato de formato_estado_del_ejercicio.xlsx:
    Unidad Responsable, Nombre UR, Partida, Nombre Partida + Autorizado/
    Reservado/Modificado/Comprometido (Anual y Al periodo) + Ejercido +
    Disponible (Anual y Al periodo). Si la base no trae alguno de estos
    conceptos (ej. MAP no tiene Reservado ni Comprometido), esa columna
    simplemente se omite. Regresa (tabla, encabezados, grupos, filas, roles)."""
    mes_label = NOMBRES_MES[mes_corte_idx].capitalize()
    filas = [c for c in ["Unidad Responsable", "Nombre de la Unidad Responsable", "Partida", "Nombre Partida"] if c in df.columns]

    pares = [("Original", "Importe Autorizado", "autorizado"), ("Reservas", "Importe Reservado", "reservado"),
             ("Modificado", "Importe Modificado", "modificado"), ("Comprometido", "Importe Comprometido", "comprometido")]

    especificacion = []  # (columna_interna, encabezado, grupo, rol)
    for base, etiqueta, rol in pares:
        col = f"{base} (Anual)"
        if col in df.columns:
            especificacion.append((col, etiqueta, "Anual", rol))
    for base, etiqueta, rol in pares:
        col = f"{base} (Al {mes_label})"
        if col in df.columns:
            especificacion.append((col, etiqueta, "Al periodo", rol))
    if "Ejercido (Anual)" in df.columns:
        especificacion.append(("Ejercido (Anual)", "Importe Ejercido", None, "ejercido"))
    if "Disponible (Anual)" in df.columns:
        especificacion.append(("Disponible (Anual)", "Importe Disponible", "Anual", "disponible"))
    if f"Disponible (Al {mes_label})" in df.columns:
        especificacion.append((f"Disponible (Al {mes_label})", "Importe Disponible", "Al periodo", "disponible"))

    cols_internas = [c for c, _, _, _ in especificacion]
    if not filas or not cols_internas:
        return pd.DataFrame(), [], [], filas, []

    agregado = df.groupby(filas, as_index=False)[cols_internas].sum()
    # Total general sobre las filas de detalle (antes de meter subtotales).
    totales = {c: agregado[c].sum() for c in cols_internas}

    # Subtotal por capítulo solo si la tabla trae Partida y Nombre Partida.
    por_capitulo = por_capitulo and "Partida" in filas and filas[-1] != "Partida"
    cat_capitulos = cargar_catalogo("capitulos.csv", "capitulo", "nombre_capitulo") if por_capitulo else {}

    n_unidades = agregado[filas[0]].nunique()
    if n_unidades > 1 or por_capitulo:
        # Dentro de cada unidad: partidas de un capítulo + fila "Subtotal
        # Capítulo X" (si está activado); al final del bloque de la unidad,
        # su Subtotal (si hay más de una unidad). El Total general va arriba.
        bloques = []
        for _, grupo_ur in agregado.groupby(filas[0], sort=True):
            if por_capitulo:
                cap_serie = pd.to_numeric(grupo_ur["Partida"], errors="coerce") // 10000
                for cap_val, grupo_cap in grupo_ur.groupby(cap_serie, sort=True, dropna=False):
                    bloques.append(grupo_cap)
                    sub_cap = {c: "" for c in agregado.columns}
                    sub_cap[filas[0]] = grupo_cap.iloc[0][filas[0]]
                    if pd.isna(cap_val):
                        sub_cap[filas[-1]] = f"{PREFIJO_SUBTOTAL_CAP} sin dato"
                    else:
                        cap_codigo = int(cap_val) * 1000
                        nombre_cap = cat_capitulos.get(str(cap_codigo), "")
                        sub_cap["Partida"] = cap_codigo
                        sub_cap[filas[-1]] = (f"{PREFIJO_SUBTOTAL_CAP} {cap_codigo}"
                                              + (f" — {nombre_cap}" if nombre_cap else ""))
                    for c in cols_internas:
                        sub_cap[c] = grupo_cap[c].sum()
                    bloques.append(pd.DataFrame([sub_cap]))
            else:
                bloques.append(grupo_ur)
            if n_unidades > 1:
                subtotal = {c: "" for c in agregado.columns}
                subtotal[filas[0]] = grupo_ur.iloc[0][filas[0]]
                if len(filas) > 1:
                    subtotal[filas[1]] = "Subtotal"
                for c in cols_internas:
                    subtotal[c] = grupo_ur[c].sum()
                bloques.append(pd.DataFrame([subtotal]))
        agregado = pd.concat(bloques, ignore_index=True)

    fila_total = {c: "" for c in agregado.columns}
    fila_total[filas[0]] = "Total general"
    for c in cols_internas:
        fila_total[c] = totales[c]
    agregado = pd.concat([pd.DataFrame([fila_total]), agregado], ignore_index=True)
    agregado = agregado[filas + cols_internas]

    encabezados = filas + [etiqueta for _, etiqueta, _, _ in especificacion]

    grupos = []
    n_filas = len(filas)
    i = 0
    while i < len(especificacion):
        grupo = especificacion[i][2]
        if grupo in ("Anual", "Al periodo"):
            j = i
            while j < len(especificacion) and especificacion[j][2] == grupo:
                j += 1
            texto = "Anual" if grupo == "Anual" else "Al periodo"
            grupos.append((n_filas + i + 1, n_filas + j, texto))
            i = j
        else:
            i += 1

    # roles: lista paralela a las columnas de valor -> (rol, periodo) para
    # que el exportador pueda escribir fórmulas de Excel reales (Disponible
    # = Modificado - Ejercido - Comprometido) en vez de valores fijos.
    roles = [(rol, "anual" if grupo == "Anual" else ("periodo" if grupo == "Al periodo" else None))
             for _, _, grupo, rol in especificacion]

    return agregado, encabezados, grupos, filas, roles


def aplicar_depuracion_sicop(df: pd.DataFrame) -> pd.DataFrame:
    """Reglas confirmadas en sicop_processor.py (nrbeca/nuevo) para el
    Estado del Ejercicio: excluir capítulo 1000 (servicios personales),
    la partida 39801, y CONTROL_OPERATIVO entre 60 y 69. Revisa que
    correspondan al reporte que quieres armar antes de activarlas."""
    dff = df.copy()
    col_cap = "Capitulo" if "Capitulo" in dff.columns else ("CAPITULO" if "CAPITULO" in dff.columns else None)
    if col_cap:
        dff = dff[dff[col_cap] != 1]
    if "Partida" in dff.columns:
        dff = dff[dff["Partida"] != 39801]
    if "CONTROL_OPERATIVO" in dff.columns:
        co = pd.to_numeric(dff["CONTROL_OPERATIVO"], errors="coerce")
        dff = dff[~co.between(60, 69)]
    return dff


def columnas_categoricas(df: pd.DataFrame, columnas_valor: list[str]) -> list[str]:
    return [c for c in df.columns if c not in columnas_valor and not pd.api.types.is_float_dtype(df[c])] or \
        [c for c in df.columns if c not in columnas_valor]


# ---------------------------------------------------------------------------
# Construcción de la tabla dinámica
# ---------------------------------------------------------------------------
def construir_pivote(df, filas, columnas, valores, filtros) -> pd.DataFrame:
    dff = df.copy()
    for col, seleccion in filtros.items():
        if seleccion:
            dff = dff[dff[col].isin(seleccion)]

    if not filas or not valores:
        return pd.DataFrame()

    if columnas:
        pivote = pd.pivot_table(dff, index=filas, columns=columnas, values=valores, aggfunc="sum", fill_value=0)
        pivote.columns = [" | ".join(str(x) for x in c) if isinstance(c, tuple) else str(c) for c in pivote.columns]
        pivote = pivote.reset_index()
    else:
        pivote = dff.groupby(filas, as_index=False)[valores].sum()

    fila_total = {c: "" for c in pivote.columns}
    if filas:
        fila_total[filas[0]] = "Total general"
    for c in pivote.columns:
        if c not in filas and pd.api.types.is_numeric_dtype(pivote[c]):
            fila_total[c] = pivote[c].sum()
    pivote = pd.concat([pd.DataFrame([fila_total]), pivote], ignore_index=True)
    return pivote


# ---------------------------------------------------------------------------
# Exportación a Excel — replica exacta de formato_estado_del_ejercicio.xlsx
# ---------------------------------------------------------------------------
ANCHOS_COLUMNA = {
    ("Unidad Responsable", None): 15.140625,
    ("Nombre de la Unidad Responsable", None): 53.28515625,
    ("Partida", None): 8.43,
    ("Nombre Partida", None): 65.0,
    ("Importe Autorizado", "Anual"): 19.7109375,
    ("Importe Reservado", "Anual"): 13.42578125,
    ("Importe Modificado", "Anual"): 19.7109375,
    ("Importe Comprometido", "Anual"): 17.7109375,
    ("Importe Autorizado", "Al periodo"): 19.7109375,
    ("Importe Reservado", "Al periodo"): 14.28515625,
    ("Importe Modificado", "Al periodo"): 19.7109375,
    ("Importe Comprometido", "Al periodo"): 16.85546875,
    ("Importe Ejercido", None): 19.7109375,
    ("Importe Disponible", "Anual"): 8.43,
}


def exportar_excel_oref(pivote: pd.DataFrame, fuente: str, titulo: str, subtitulo: str,
                         filas: list[str], encabezados: list[str] | None = None,
                         grupos: list[tuple[int, int, str]] | None = None,
                         roles: list[tuple[str, str | None]] | None = None) -> bytes:
    wb = Workbook()
    ws = wb.active
    ws.title = "Reporte"
    ws.sheet_view.showGridLines = False

    n_cols = max(len(pivote.columns), 1)
    ultima_col = get_column_letter(n_cols)
    encabezados = encabezados or [str(c) for c in pivote.columns]

    ws.merge_cells(f"A5:{ultima_col}5")
    c = ws["A5"]; c.value = titulo
    c.font = Font(name="Calibri", size=14, bold=True)
    c.alignment = Alignment(horizontal="center")
    ws.row_dimensions[5].height = 18.75

    ws.merge_cells(f"A6:{ultima_col}6")
    c = ws["A6"]; c.value = subtitulo
    c.font = Font(name="Calibri", size=12, italic=True)
    c.alignment = Alignment(horizontal="center")
    ws.row_dimensions[6].height = 15.75

    fila_grupo = 8
    fila_encabezado = 9


    for j in range(1, n_cols + 1):
        celda = ws.cell(row=fila_grupo, column=j)
        celda.fill = PatternFill("solid", fgColor=VERDE)
        celda.border = Border(left=THIN_BLANCO, right=THIN_BLANCO, top=THIN_GRIS, bottom=THIN_GRIS)

    # grupo por columna (1-based), para poder buscar el ancho exacto y para
    # saber, más abajo, si una columna de valor pertenece al bloque "Anual".
    grupo_por_col: dict[int, str] = {}
    for col_ini, col_fin, texto in (grupos or []):
        if col_fin > col_ini:
            ws.merge_cells(start_row=fila_grupo, start_column=col_ini, end_row=fila_grupo, end_column=col_fin)
        celda = ws.cell(row=fila_grupo, column=col_ini, value=texto)
        celda.font = Font(name="Arial", size=11, bold=True, color="FFFFFF")
        celda.alignment = Alignment(horizontal="center", vertical="top")
        for j in range(col_ini, col_fin + 1):
            grupo_por_col[j] = texto

    ws.row_dimensions[fila_encabezado].height = 30
    for j, texto in enumerate(encabezados, start=1):
        celda = ws.cell(row=fila_encabezado, column=j, value=texto)
        celda.font = Font(name="Arial", size=11, bold=True, color="FFFFFF")
        celda.fill = PatternFill("solid", fgColor=BURDEOS)
        celda.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        celda.border = BORDE_ENCABEZADO
        ancho = ANCHOS_COLUMNA.get((texto, grupo_por_col.get(j)), 13)
        ws.column_dimensions[get_column_letter(j)].width = ancho

    n_filas_agrupadoras = max(len(filas), 1)

    # Mapa (rol, periodo) -> letra de columna, para poder escribir fórmulas
    # reales (Disponible = Modificado - Reservado - Comprometido - Ejercido,
    # igual que en formato_estado_del_ejercicio.xlsx: "=+G-F-H-M") en vez de
    # valores fijos.
    col_por_rol = {}
    if roles:
        for idx, (rol, periodo) in enumerate(roles):
            col_por_rol[(rol, periodo)] = get_column_letter(n_filas_agrupadoras + 1 + idx)

    total_row_num = fila_encabezado + 1
    first_data_row = total_row_num + 1
    last_row_num = fila_encabezado + len(pivote)
    col_marca_subtotal = filas[1] if len(filas) > 1 else (filas[0] if filas else None)

    col_marca_capitulo = filas[-1] if filas else None
    bloque_inicio = None
    cap_inicio = None
    for i, (_, fila) in enumerate(pivote.iterrows()):
        r = fila_encabezado + 1 + i
        es_total = str(fila.iloc[0]) == "Total general"
        es_subtotal = (not es_total) and col_marca_subtotal is not None and str(fila.get(col_marca_subtotal, "")) == "Subtotal"
        es_sub_cap = ((not es_total) and (not es_subtotal) and col_marca_capitulo is not None
                      and str(fila.get(col_marca_capitulo, "")).startswith(PREFIJO_SUBTOTAL_CAP))
        if not es_total and not es_subtotal and not es_sub_cap:
            if bloque_inicio is None:
                bloque_inicio = r
            if cap_inicio is None:
                cap_inicio = r

        for j, col in enumerate(pivote.columns, start=1):
            valor = fila[col]
            es_columna_valor = col not in (filas or [])
            idx_rol = j - n_filas_agrupadoras - 1
            rol, periodo = roles[idx_rol] if (roles and es_columna_valor and 0 <= idx_rol < len(roles)) else (None, None)

            celda = ws.cell(row=r, column=j)
            if es_total and es_columna_valor and last_row_num >= first_data_row:
                # La fila de Total general siempre usa SUBTOTAL sobre todo
                # el rango de datos — SUBTOTAL ignora automáticamente las
                # filas de Subtotal que haya en medio, así que no hay doble
                # conteo — igual en Disponible que en cualquier otra columna
                col_letra = get_column_letter(j)
                celda.value = f"=SUBTOTAL(9,{col_letra}{first_data_row}:{col_letra}{last_row_num})"
            elif es_subtotal and es_columna_valor and bloque_inicio is not None and r - 1 >= bloque_inicio:
                # Si hay subtotales por capítulo en medio, SUBTOTAL los
                # ignora, así que el subtotal de la unidad no los duplica.
                col_letra = get_column_letter(j)
                celda.value = f"=SUBTOTAL(9,{col_letra}{bloque_inicio}:{col_letra}{r - 1})"
            elif es_sub_cap and es_columna_valor and cap_inicio is not None and r - 1 >= cap_inicio:
                col_letra = get_column_letter(j)
                celda.value = f"=SUBTOTAL(9,{col_letra}{cap_inicio}:{col_letra}{r - 1})"
            elif rol == "disponible":
                col_mod = col_por_rol.get(("modificado", periodo))
                col_res = col_por_rol.get(("reservado", periodo))
                col_com = col_por_rol.get(("comprometido", periodo))
                col_eje = col_por_rol.get(("ejercido", None))
                if col_mod and col_eje:
                    formula = f"=+{col_mod}{r}"
                    if col_res:
                        formula += f"-{col_res}{r}"
                    if col_com:
                        formula += f"-{col_com}{r}"
                    formula += f"-{col_eje}{r}"
                    celda.value = formula
                else:
                    celda.value = valor
            else:
                celda.value = valor

            celda.border = BORDE
            celda.alignment = Alignment(vertical="center", horizontal="center" if col in (filas or []) else None)
            if es_columna_valor and (isinstance(valor, (int, float)) or rol):
                celda.number_format = FORMATO_MONEDA
            if es_total:
                celda.font = Font(name="Arial", size=11, bold=True)
                celda.fill = PatternFill("solid", fgColor=GRIS_TOTAL)
            elif es_subtotal:
                celda.font = Font(name="Arial", size=11, bold=True, color="FFFFFF")
                celda.fill = PatternFill("solid", fgColor=GRIS_SUBTOTAL)
            elif es_sub_cap:
                celda.font = Font(name="Arial", size=11, bold=True)
                celda.fill = PatternFill("solid", fgColor=DORADO_CAPITULO)
            else:
                celda.font = Font(name="Calibri", size=11)

        if es_subtotal:
            bloque_inicio = None
            cap_inicio = None
        if es_sub_cap:
            cap_inicio = None

    ws.print_title_rows = f"1:{fila_encabezado}"

    buffer = io.BytesIO()
    wb.save(buffer)
    return buffer.getvalue()


def fecha_desde_nombre_archivo(nombre: str) -> str | None:
    m = re.search(r"(\d{1,2})[-_]([A-ZÁÉÍÓÚa-záéíóú]+)[-_](\d{4})", nombre)
    if not m:
        return None
    dia, mes_txt, anio = m.groups()
    mes_txt = mes_txt.lower()
    meses_largos = ["enero", "febrero", "marzo", "abril", "mayo", "junio", "julio",
                    "agosto", "septiembre", "octubre", "noviembre", "diciembre"]
    mes_encontrado = next((m for m in meses_largos if m.startswith(mes_txt[:3])), None)
    if not mes_encontrado:
        return None
    return f"{int(dia)} de {mes_encontrado} de {anio}"


def mes_desde_nombre_archivo(nombre: str) -> int | None:
    """Índice 0-11 del mes que trae el nombre del archivo
    (ej. 03-SEPTIEMBRE-2026_MAP.csv -> 8), o None si no lo trae."""
    fecha = fecha_desde_nombre_archivo(nombre)
    if not fecha:
        return None
    mes = fecha.split(" de ")[1]
    return NOMBRES_MES.index(mes) if mes in NOMBRES_MES else None


# ---------------------------------------------------------------------------
# Interfaz Streamlit
# ---------------------------------------------------------------------------
def main():
    st.set_page_config(page_title="Estado del Ejercicio — MAP / SICOP", layout="wide")
    st.title("Estado del Ejercicio — MAP / SICOP")
    st.caption(
        "Sube el MAP o SICOP y descarga el Estado del Ejercicio. "
    )

    with st.sidebar:
        st.header("1. Fuente de datos")
        fuente = st.radio("¿Qué vas a cargar?", ["MAP", "SICOP"], horizontal=True)
        archivo = st.file_uploader(f"Archivo de {fuente} (.csv o .xlsx)", type=["csv", "xlsx", "xls"])

    hoy = date.today()

    if not archivo:
        st.info("Sube un archivo en la barra lateral para generar el reporte.")
        return

    # Mes de corte del "Al periodo": por default el mes del nombre del
    # archivo (03-SEPTIEMBRE-2026_MAP.csv -> enero a septiembre); si el
    # nombre no trae fecha, el mes actual. Se puede cambiar a mano.
    mes_archivo = mes_desde_nombre_archivo(archivo.name)
    mes_default = mes_archivo if mes_archivo is not None else min(hoy.month - 1, 11)
    with st.sidebar:
        mes_corte_idx = st.selectbox(
            "Mes de corte (Al periodo)",
            options=list(range(12)),
            index=mes_default,
            format_func=lambda i: f"Enero a {NOMBRES_MES[i]}",
            help="Los importes 'Al periodo' suman de enero al mes elegido. "
                 "Por default se toma el mes del nombre del archivo.",
        )

    try:
        df = cargar_crudo(archivo.getvalue(), archivo.name, fuente)
    except Exception as e:
        st.error(f"No se pudo leer el archivo: {e}")
        return

    df = enriquecer_con_catalogos(df)
    df, _ = agregar_periodos_y_disponible(df, fuente, mes_corte_idx)

    st.success(f"Archivo cargado: {archivo.name} — {len(df):,} filas")

    fecha_archivo = fecha_desde_nombre_archivo(archivo.name)
    titulo_default = (f"Estado del Ejercicio al {fecha_archivo}" if fecha_archivo
                       else f"Estado del Ejercicio al {hoy.day} de {NOMBRES_MES[hoy.month-1]} de {hoy.year}")

    # -----------------------------------------------------------------
    # Unidades a incluir en el cuadro. Por default salen TODAS las
    # unidades presentes en el archivo cargado 
    cat_ur_nombres = cargar_catalogo("unidades.csv", "codigo_ur", "nombre_ur")
    codigos_disponibles = (
        sorted(df["Unidad Responsable"].dropna().astype(str).unique(), key=lambda c: (len(c), c))
        if "Unidad Responsable" in df.columns else []
    )

    st.subheader("Unidades a incluir en el cuadro")
    todas_las_unidades = st.checkbox(
        "Todas las unidades",
        value=True,
    )
    unidades_seleccionadas = codigos_disponibles
    if not todas_las_unidades:
        unidades_seleccionadas = st.multiselect(
            "Elige una o varias unidades",
            options=codigos_disponibles,
            default=[],
            format_func=lambda c: etiqueta_con_nombre(c, cat_ur_nombres),
        )
        if not unidades_seleccionadas:
            st.info("Elige al menos una unidad, o activa 'Todas las unidades'.")
            return
        df = df[df["Unidad Responsable"].astype(str).isin(unidades_seleccionadas)]

    st.subheader("Presentación")
    por_capitulo = st.toggle(
        "Subtotales por capítulo",
        value=True,
        help="Activado: dentro de cada unidad se suman las partidas por capítulo "
             "(1000, 2000, 3000…) con su subtotal. Desactivado: sale sin capítulo, "
             "solo con el subtotal por unidad y el Total general.",
    )

    pivote, encabezados, grupos, filas, roles = construir_reporte_plantilla(
        df, fuente, mes_corte_idx, por_capitulo=por_capitulo)
    if pivote.empty:
        st.warning("La base cargada no trae las columnas necesarias (Unidad Responsable / Partida) para armar el reporte.")
        return

    st.dataframe(pivote, use_container_width=True, height=420)

    # Título y subtítulo (fila 5 y 6 de la plantilla oficial) se arman
    # solos, ya no se capturan a mano.
    titulo = titulo_default
    if not todas_las_unidades and len(unidades_seleccionadas) == 1:
        nombre_sel = solo_nombre(unidades_seleccionadas[0], cat_ur_nombres)
        subtitulo = nombre_sel or f"Unidad Responsable {unidades_seleccionadas[0]}"
    else:
        subtitulo = f"Reporte {fuente}"

    excel_bytes = exportar_excel_oref(pivote, fuente, titulo, subtitulo, filas, encabezados, grupos, roles)
    st.download_button(
        " Descargar Excel — Estado del Ejercicio",
        data=excel_bytes,
        file_name=f"Estado_del_Ejercicio_{fuente}_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


if __name__ == "__main__":
    main()
