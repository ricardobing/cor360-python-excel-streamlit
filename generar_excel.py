# -*- coding: utf-8 -*-
"""
COR360 - Generador de Excel Piloto
Genera el libro de Excel completo con datos ficticios realistas,
fórmulas vivas, validaciones y formato condicional.
"""
import os
import openpyxl
from openpyxl.styles import (Font, PatternFill, Alignment, Border, Side,
                              numbers)
from openpyxl.utils import get_column_letter
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.chart import RadarChart, Reference, BarChart, PieChart
from copy import copy
import random

random.seed(42)

# ─── COLORES CORPORATIVOS ───
VERDE = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
ROJO = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
GRIS = PatternFill(start_color="D9D9D9", end_color="D9D9D9", fill_type="solid")
AMARILLO = PatternFill(start_color="FFEB9C", end_color="FFEB9C", fill_type="solid")
AZUL_HEADER = PatternFill(start_color="1F4E79", end_color="1F4E79", fill_type="solid")
WHITE_BOLD = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
HEADER_FONT = Font(name="Calibri", size=10, bold=True, color="1F4E79")
BODY_FONT = Font(name="Calibri", size=10)
THIN_BORDER = Border(
    left=Side(style="thin"), right=Side(style="thin"),
    top=Side(style="thin"), bottom=Side(style="thin"))
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)

# ─── BLOQUES ───
BLOQUES = [
    (1, "Constitucion Legal y Fiscal"),
    (2, "Cumplimiento Tributario y Laboral"),
    (3, "Solidez Financiera y Viabilidad"),
    (4, "Capacidad Tecnica y Certificaciones"),
    (5, "Gestion de Calidad"),
    (6, "Infraestructura, Activos y Equipamiento"),
    (7, "Ciberseguridad y Proteccion de Datos"),
    (8, "Metricas de Desempeno OTIF/NPS"),
    (9, "Derechos Humanos y Dignidad Laboral"),
    (10, "Medio Ambiente y Sostenibilidad"),
    (11, "Continuidad de Negocio y Resiliencia"),
    (12, "Gobierno Corporativo y Etica"),
]

# ─── ETIQUETAS NIM POR REACTIVO (60) ───
NIM_LABELS = [
    "I","I","N","N","N",  # Bloque 1
    "I","I","I","N","N",  # Bloque 2
    "N","N","N","N","N",  # Bloque 3
    "N","N","N","N","N",  # Bloque 4
    "N","N","N","N","N",  # Bloque 5
    "I","N","N","N","M",  # Bloque 6
    "I","I","N","I","N",  # Bloque 7
    "N","N","N","N","M",  # Bloque 8
    "I","I","N","N","N",  # Bloque 9
    "N","N","N","N","N",  # Bloque 10
    "N","N","N","N","M",  # Bloque 11
    "N","N","N","N","M",  # Bloque 12
]

# ─── CATALOGO DE REACTIVOS (60) ───
REACTIVOS = [
    # Bloque 1: Constitucion Legal y Fiscal
    ("1.1", "Acta constitutiva y reformas notariadas", "Documento legal que acredita la existencia y modificaciones de la sociedad",
     "Acta constitutiva notariada", "Inscripcion en Registro Publico de Comercio",
     "Reformas estatutarias protocolizadas", "Poderes notariales del representante legal"),
    ("1.2", "Poderes notariales vigentes del representante", "Acredita facultades del firmante para actos de administracion y dominio",
     "Poder general para actos de administracion", "Poder para actos de dominio",
     "Poder para pleitos y cobranzas", "Poder para suscribir titulos de credito"),
    ("1.3", "RFC activo y constancia de situacion fiscal", "Comprobante de registro ante el SAT con obligaciones fiscales al corriente",
     "Cedula de identificacion fiscal (CIF)", "Constancia de situacion fiscal actualizada",
     "Opinion de cumplimiento de obligaciones", "Comprobante de domicilio fiscal"),
    ("1.4", "Aviso de funcionamiento y licencia municipal", "Permisos operativos del municipio donde se ubica el establecimiento",
     "Aviso de funcionamiento municipal", "Licencia de uso de suelo",
     "Permiso de proteccion civil", "Visto bueno de bomberos"),
    ("1.5", "Registro REPSE vigente", "Registro de Prestadoras de Servicios Especializados ante la STPS, obligatorio para subcontratacion",
     "Comprobante de registro REPSE", "Acuse de pre-registro REPSE",
     "Contrato de prestacion de servicios especializados", "Reporte cuatrimestral REPSE (ICSOE)"),

    # Bloque 2: Cumplimiento Tributario y Laboral
    ("2.1", "Opinion de cumplimiento SAT 32-D positiva", "Opinion favorable del SAT sobre obligaciones fiscales, requisito critico legal",
     "Opinion 32-D positiva (SAT)", "Sello digital vigente (CSD)",
     "E.firma del representante legal", "Acuse de presentacion de DIOT"),
    ("2.2", "Altas IMSS/INFONAVIT y SUA al corriente", "Comprobante de inscripcion patronal y pago de cuotas obrero-patronales",
     "Alta patronal IMSS", "Alta patronal INFONAVIT",
     "SUA (Sistema Unico de Autodeterminacion)", "Comprobante de pago de cuotas bimestrales"),
    ("2.3", "Declaraciones fiscales del ultimo ejercicio", "Declaraciones anuales y provisionales presentadas en tiempo y forma",
     "Declaracion anual ISR personas morales", "Declaraciones provisionales mensuales",
     "Declaracion anual IVA", "Contabilidad electronica (poliza y balanza)"),
    ("2.4", "Comprobante de nomina timbrada (CFDI 4.0)", "Recibos de nomina con complemento de nomina 1.2 vigente",
     "CFDI de nomina con timbre fiscal", "Acuse de envio al SAT de nomina",
     "Lista de trabajadores activos", "Calculo de ISR e IMSS por trabajador"),
    ("2.5", "Pago de cuotas obrero-patronales al corriente", "Certificado de no adeudo de IMSS e INFONAVIT",
     "Opinion de cumplimiento IMSS", "Opinion de cumplimiento INFONAVIT",
     "Certificado de no adeudo SAR", "Pago bimestral de RCV"),

    # Bloque 3: Solidez Financiera
    ("3.1", "Estados financieros auditados ultimos 2 ejercicios", "Balance general y estado de resultados dictaminados por contador publico",
     "Balance general auditado", "Estado de resultados auditado",
     "Dictamen de contador publico", "Notas a los estados financieros"),
    ("3.2", "Razon de liquidez >= 1.0", "Indice financiero que mide capacidad de pago a corto plazo (activo circulante / pasivo circulante)",
     "Calculo de razon de liquidez", "Detalle de activo circulante",
     "Detalle de pasivo circulante", "Interpretacion financiera firmada"),
    ("3.3", "Endeudamiento controlado < 60%", "Nivel de apalancamiento saludable (pasivo total / activo total)",
     "Calculo de razon de endeudamiento", "Cronograma de deuda vigente",
     "Contratos de credito activos", "Buro de credito institucional"),
    ("3.4", "Capital contable positivo y solvente", "Patrimonio neto de la empresa que acredita solvencia estructural",
     "Estado de variaciones de capital", "Acta de asamblea de aumento de capital",
     "Titulos de acciones o partes sociales", "Registro de accionistas o socios"),
    ("3.5", "Fondos cubren >= 45 dias de nomina operativa", "Liquidez inmediata suficiente para sostener operacion ante contingencia",
     "Calculo de reserva operativa (nomina 45 dias)", "Estado de cuenta bancario de reserva",
     "Linea de credito revolvente disponible", "Proyeccion de flujo de efectivo a 90 dias"),

    # Bloque 4: Capacidad Tecnica
    ("4.1", "Certificaciones ISO o equivalentes vigentes", "Certificaciones de calidad, ambiente o seguridad emitidas por organismos acreditados",
     "Certificado ISO 9001", "Certificado ISO 14001",
     "Certificado ISO 45001", "Certificado ISO 27001"),
    ("4.2", "Experiencia comprobable en el giro >= 3 anios", "Evidencia documental de proyectos similares ejecutados exitosamente",
     "Contratos ejecutados en los ultimos 3 anios", "Cartas de recomendacion de clientes",
     "Curriculum empresarial documentado", "Casos de exito conmetricas cuantitativas"),
    ("4.3", "Personal tecnico calificado con certificaciones", "Plantilla que acredite competencias tecnicas mediante titulos o certificaciones",
     "Cedulas profesionales del personal clave", "Certificaciones tecnicas del personal",
     "Organigrama con perfiles de puesto", "Plan de desarrollo profesional"),
    ("4.4", "Contratos con clientes de referencia verificables", "Evidencia de relacion comercial con empresas reconocidas del sector",
     "Contratos vigentes con clientes corporativos", "Ordenes de compra recurrentes",
     "Convenios marco con empresas ancla", "Referencias comerciales verificables"),
    ("4.5", "Plan de capacitacion anual documentado", "Programa de formacion continua para mantener y mejorar competencias del personal",
     "Plan anual de capacitacion (DC-3)", "Constancias de habilidades laborales (DC-3)",
     "Evaluaciones de competencias", "Presupuesto asignado a capacitacion"),

    # Bloque 5: Gestion de Calidad
    ("5.1", "Manual de calidad documentado y vigente", "Documento rector del sistema de gestion de calidad con politicas y objetivos",
     "Manual de calidad firmado por direccion", "Politica de calidad publicada",
     "Objetivos de calidad con indicadores", "Mapa de procesos documentado"),
    ("5.2", "Procedimientos operativos estandar (POEs)", "Instrucciones detalladas de operacion para cada proceso critico",
     "POE de proceso principal", "POE de atencion a clientes",
     "POE de compras y almacen", "POE de despacho y logistica"),
    ("5.3", "Sistema de control de no conformidades", "Mecanismo para detectar, registrar, corregir y prevenir desviaciones de calidad",
     "Procedimiento de no conformidades", "Registro historico de incidencias",
     "Plan de acciones correctivas", "Plan de acciones preventivas"),
    ("5.4", "Encuestas de satisfaccion y retroalimentacion", "Instrumento formal de medicion de la voz del cliente con datos procesables",
     "Formato de encuesta de satisfaccion", "Resultados del ultimo trimestre",
     "Quejas y sugerencias documentadas", "Acciones derivadas de retroalimentacion"),
    ("5.5", "Ciclo de mejora continua documentado (PDCA)", "Evidencia de revision periodica del sistema y mejora de indicadores",
     "Minutas de revision por la direccion", "Proyectos de mejora Kaizen/Lean",
     "Indicadores de mejora (antes vs despues)", "Auditorias internas del SGC"),

    # Bloque 6: Infraestructura, Activos y Equipamiento
    ("6.1", "Plantilla laboral registrada en nomina / SUA", "Registro formal de trabajadores ante IMSS con SUA actualizado",
     "Plantilla nominal completa con RFC", "SUA (archivo de movimientos)",
     "Relacion de trabajadores eventuales", "Reporte de rotacion de personal"),
    ("6.2", "Inventario de maquinaria y equipo operativo", "Relacion de activos productivos con facturas y resguardos",
     "Inventario fisico actualizado", "Facturas de maquinaria y equipo",
     "Bitacora de mantenimiento preventivo", "Certificados de calibracion de equipo"),
    ("6.3", "Instalaciones fisicas propias o contrato de arrendamiento", "Espacio fisico adecuado para la operacion contratada",
     "Titulo de propiedad o contrato de arrendamiento", "Croquis y planos de instalaciones",
     "Dictamen de proteccion civil", "Poliza de seguro de inmueble"),
    ("6.4", "Flotilla vehicular registrada y asegurada", "Vehiculos propios o arrendados con documentacion en regla",
     "Facturas o contratos de arrendamiento vehicular", "Tarjetas de circulacion vigentes",
     "Poliza de seguro de flotilla", "Bitacora de mantenimiento vehicular"),
    ("6.5", "Seguros de bienes y activos con cobertura amplia", "Proteccion patrimonial ante siniestros, robo o danios",
     "Poliza de seguro de responsabilidad civil", "Poliza de seguro de bienes patrimoniales",
     "Certificado de cobertura vigente", "Endoso de la corporacion como beneficiario"),

    # Bloque 7: Ciberseguridad
    ("7.1", "Politica de proteccion de datos personales", "Documento de privacidad conforme a LFPDPPP con aviso publicado",
     "Aviso de privacidad integral publicado", "Aviso de privacidad simplificado",
     "Politica de tratamiento de datos personales", "Registro de consentimientos ARCO"),
    ("7.2", "Doble factor de autenticacion (2FA/MFA) activo", "Mecanismo de autenticacion reforzada en todos los accesos criticos",
     "Configuracion de 2FA en correo corporativo", "Configuracion de MFA en sistemas bancarios",
     "Token fisico o app autenticadora", "Politica de contrasenias robustas"),
    ("7.3", "Firewall y antivirus corporativo actualizado", "Defensa perimetral y endpoint protection en todos los equipos",
     "Licencia de firewall corporativo activa", "Licencia de antivirus/EDR al corriente",
     "Reporte de ultimo escaneo sin incidentes", "Configuracion de reglas de firewall"),
    ("7.4", "Respaldos inmutables contra ransomware", "Backups con politica 3-2-1 y proteccion contra escritura/cifrado",
     "Configuracion de backup inmutable (WORM)", "Registro de pruebas de restauracion exitosa",
     "Almacenamiento off-site o en nube", "Politica de retencion de respaldos"),
    ("7.5", "Plan de respuesta a incidentes ciberneticos", "Procedimiento documentado ante brechas de seguridad o ataques informaticos",
     "Plan de respuesta a incidentes (CSIRP)", "Directorio del equipo de respuesta",
     "Simulacro de incidente documentado", "Procedimiento de notificacion a afectados"),

    # Bloque 8: Metricas de Desempeno
    ("8.1", "OTIF (On Time In Full) >= 95%", "Indicador de entregas completas y a tiempo en el periodo evaluado",
     "Reporte OTIF ultimo trimestre", "Registro de entregas a tiempo",
     "Registro de entregas completas", "Analisis de causa raiz de desviaciones"),
    ("8.2", "NPS (Net Promoter Score) >= 50", "Medicion de lealtad y satisfaccion del cliente con metodologia estandar",
     "Encuesta NPS aplicada a clientes", "Calculo de NPS (Promotores - Detractores)",
     "Segmentacion de resultados NPS", "Plan de accion basado en NPS"),
    ("8.3", "SLA contractual documentado y monitoreado", "Acuerdo de nivel de servicio formalizado con metricas y penalizaciones",
     "SLA firmado con cliente(s)", "Dashboard de monitoreo de SLA",
     "Reporte de cumplimiento de SLA", "Registro de penalizaciones aplicadas"),
    ("8.4", "Reportes de desempeno trimestrales (QBR)", "Informes periodicos de resultados operativos presentados al cliente",
     "Ultimo reporte QBR presentado", "Minuta de revision trimestral con cliente",
     "Plan de accion derivado de QBR", "Indicadores de tendencia (run chart)"),
    ("8.5", "Plan de mejora de indicadores de desempeno", "Programa estructurado para elevar metricas deficientes",
     "Plan de mejora de indicadores 2025", "Proyectos de mejora Lean/Six Sigma",
     "Resultados de proyectos de mejora", "Inversion en tecnologia y capacitacion"),

    # Bloque 9: Derechos Humanos
    ("9.1", "Politica contra trabajo infantil y forzado", "Declaracion formal de tolerancia cero alineada a convenios OIT",
     "Declaracion de principios DDHH", "Politica contra trabajo infantil",
     "Politica contra trabajo forzoso", "Checklist OIT de cumplimiento"),
    ("9.2", "Cumplimiento NOM-035 (Factores de riesgo psicosocial)", "Evaluacion y atencion de riesgos psicosociales en el entorno laboral",
     "Cuestionario NOM-035 aplicado", "Resultados de evaluacion psicosocial",
     "Plan de atencion a riesgos psicosociales", "Evidencia de acciones implementadas"),
    ("9.3", "Contratos laborales formales con prestaciones de ley", "Relacion laboral documentada con todas las prestaciones obligatorias",
     "Contrato individual de trabajo registrado", "Comprobante de prestaciones (aguinaldo, vacaciones, PTU)",
     "Registro de jornada y horas extra", "Poliza de seguro de vida y gastos medicos"),
    ("9.4", "Programa de igualdad laboral y no discriminacion", "Politica activa de inclusion, equidad de genero y no discriminacion",
     "Politica de igualdad laboral", "Certificacion NMX-R-025-SCFI-2015",
     "Comite de igualdad y no discriminacion", "Estadisticas de diversidad e inclusion"),
    ("9.5", "Canal de denuncia anonimo y mecanismo de quejas", "Sistema confidencial para reportar violaciones eticas o laborales",
     "Canal de denuncia implementado", "Procedimiento de atencion a denuncias",
     "Registro de denuncias y resolucion", "Certificado de operacion del canal"),

    # Bloque 10: Medio Ambiente
    ("10.1", "Registro SEMARNAT vigente como generador de residuos", "Registro ambiental obligatorio ante la autoridad federal",
     "Registro SEMARNAT de generador", "Cedula de operacion anual (COA)",
     "Licencia ambiental unica (LAU)", "Manifiesto de entrega-transporte de residuos"),
    ("10.2", "Plan de manejo de residuos solidos y peligrosos", "Estrategia documentada de reduccion, separacion y disposicion final",
     "Plan de manejo de residuos autorizado", "Bitacora de generacion de residuos",
     "Contrato con empresa recolectora autorizada", "Evidencia de reciclaje y disposicion final"),
    ("10.3", "Programa de eficiencia energetica y reduccion de huella", "Iniciativas para reducir consumo energetico y emisiones GEI",
     "Medicion de huella de carbono (Alcance 1 y 2)", "Proyectos de eficiencia energetica",
     "Facturas de consumo electrico (reduccion)", "Certificados de energia renovable"),
    ("10.4", "Programa de reciclaje y economia circular", "Estrategia de reaprovechamiento de materiales y reduccion de desperdicio",
     "Programa de reciclaje interno", "Alianzas de economia circular",
     "Metricas de material reciclado vs desechado", "Certificacion de cadena de suministro circular"),
    ("10.5", "Reporte de metricas ambientales y ESG", "Informe periodico de desempeno ambiental para inversionistas y stakeholders",
     "Reporte anual de sostenibilidad", "Cuestionario CDP o EcoVadis",
     "Indicadores GRI (Global Reporting Initiative)", "Verificacion externa de datos ambientales"),

    # Bloque 11: Continuidad de Negocio
    ("11.1", "Plan de continuidad de negocio (BCP) documentado", "Estrategia integral para mantener operaciones criticas ante disrupciones",
     "Documento BCP firmado por direccion", "Analisis de procesos criticos (MTPD/RTO)",
     "Estrategias de continuidad por escenario", "Inventario de recursos criticos"),
    ("11.2", "Analisis de impacto al negocio (BIA)", "Evaluacion cuantitativa de consecuencias de interrupcion de procesos",
     "Documento BIA (Business Impact Analysis)", "Matriz de criticidad de procesos",
     "Calculo de perdidas por interrupcion", "Dependencias criticas mapeadas"),
    ("11.3", "Pruebas periodicas de BCP (al menos anual)", "Simulacros y ejercicios de escritorio para validar el plan",
     "Bitacora de pruebas de BCP", "Resultados de ultima prueba (lecciones aprendidas)",
     "Plan de remediacion post-prueba", "Evidencia fotografica de simulacro"),
    ("11.4", "Plan de recuperacion ante desastres (DRP) TI", "Estrategia de restauracion de sistemas criticos ante falla mayor",
     "Documento DRP de TI", "Configuracion de sitio alterno (DR site)",
     "Procedimiento de failover y failback", "Prueba de recuperacion de sistemas"),
    ("11.5", "Cobertura de seguros empresariales integral", "Proteccion financiera ante perdidas por interrupcion o siniestros",
     "Poliza de seguro de interrupcion de negocio", "Poliza de seguro de responsabilidad civil",
     "Poliza de seguro de danios materiales", "Certificado de vigencia de coberturas"),

    # Bloque 12: Gobierno Corporativo
    ("12.1", "Codigo de etica y conducta documentado", "Marco de principios y valores que rigen el comportamiento empresarial",
     "Codigo de etica firmado por direccion", "Constancias de difusion al personal",
     "Carta compromiso de cumplimiento etico", "Registro de dilemas eticos resueltos"),
    ("12.2", "Politica anticorrupcion y antisoborno", "Mecanismos para prevenir, detectar y sancionar actos de corrupcion",
     "Politica anticorrupcion documentada", "Declaracion de conflicto de intereses",
     "Capacitacion anticorrupcion al personal", "Registro de obsequios y cortesias"),
    ("12.3", "Estructura de gobierno corporativo definida", "Organos de direccion, administracion y vigilancia formalmente constituidos",
     "Organigrama de gobierno corporativo", "Actas de consejo de administracion",
     "Reglamento del consejo o comite", "Evaluacion anual de desempeno del gobierno"),
    ("12.4", "Comite de auditoria o equivalente operando", "Organo de vigilancia independiente que supervisa controles y riesgos",
     "Acta constitutiva de comite de auditoria", "Programa anual de trabajo del comite",
     "Minutas de sesiones del comite", "Informe anual de actividades del comite"),
    ("12.5", "Reportes de transparencia y rendicion de cuentas", "Informacion publica o semipublica sobre desempeno etico y financiero",
     "Informe anual de transparencia", "Publicacion de estados financieros",
     "Reporte de cumplimiento regulatorio", "Certificacion ESR o equivalente"),
]

# ─── PROVEEDORES ───
PROVEEDORES = [
    {"id": "001", "razon": "Construcciones del Norte S.A. de C.V.", "rfc": "CNO180305AB1",
     "tipo": "MORAL", "nivel": "ORO", "perfil": "perfecto", "pct": 0.98},
    {"id": "002", "razon": "Servicios Electricos Garcia", "rfc": "SEG920415CD2",
     "tipo": "PFAE", "nivel": "PLATA", "perfil": "brechas_menores", "pct": 0.78},
    {"id": "003", "razon": "Grupo Logistica Total S.A.", "rfc": "GLT150610EF3",
     "tipo": "MORAL", "nivel": "ORO", "perfil": "riesgo_financiero", "pct": 0.72},
    {"id": "004", "razon": "Limpieza Industrial Martinez", "rfc": "LIM830920GH4",
     "tipo": "PFAE", "nivel": "BRONCE", "perfil": "cumplidor_basico", "pct": 0.65},
    {"id": "005", "razon": "Tecnologias AvanzaTech S.A.", "rfc": "TAS100103IJ5",
     "tipo": "MORAL", "nivel": "ORO", "perfil": "brecha_cyber", "pct": 0.85},
    {"id": "006", "razon": "Transportes Rapidos del Sur S.A. de C.V.", "rfc": "TRS071215KL6",
     "tipo": "MORAL", "nivel": "PLATA", "perfil": "riesgo_repse", "pct": 0.45},
    {"id": "007", "razon": "Soluciones Ambientales Verde S.A.", "rfc": "SAV120620MN7",
     "tipo": "MORAL", "nivel": "ORO", "perfil": "esg_perfecto", "pct": 0.95},
    {"id": "008", "razon": "Mantenimiento Express Lopez", "rfc": "MEL860530OP8",
     "tipo": "PFAE", "nivel": "BRONCE", "perfil": "multiples_brechas", "pct": 0.38},
    {"id": "009", "razon": "Consultoria Estrategica MX S.A.", "rfc": "CEM990825QR9",
     "tipo": "MORAL", "nivel": "PLATA", "perfil": "riesgo_laboral", "pct": 0.68},
    {"id": "010", "razon": "Suministros Industriales Rey S.A. de C.V.", "rfc": "SIR050130ST0",
     "tipo": "MORAL", "nivel": "ORO", "perfil": "casi_perfecto", "pct": 0.92},
]


def generar_evidencias_proveedor(perfil, pct_objetivo):
    """Genera 240 evidencias (60 reactivos x 4) con patron estrategico basado en
    tasas de cumplimiento por bloque para alcanzar el porcentaje objetivo."""
    # Tasas de cumplimiento por bloque (probabilidad de que una evidencia sea 1)
    # Bloques: 1=Legal, 2=Tributario, 3=Financiero, 4=Tecnico, 5=Calidad,
    #          6=Infra, 7=Cyber, 8=OTIF, 9=DDHH, 10=Ambiente, 11=BCP, 12=Gobierno
    perfiles_bloques = {
        "perfecto":        [0.98, 0.98, 0.98, 0.98, 0.98, 0.95, 0.95, 0.98, 0.98, 0.95, 0.98, 0.90],
        "brechas_menores": [0.90, 0.90, 0.60, 0.85, 0.85, 0.85, 0.80, 0.55, 0.85, 0.85, 0.60, 0.85],
        "riesgo_financiero":[0.90, 0.85, 0.10, 0.85, 0.60, 0.85, 0.80, 0.55, 0.85, 0.85, 0.80, 0.85],
        "cumplidor_basico": [0.85, 0.85, 0.65, 0.60, 0.55, 0.65, 0.50, 0.50, 0.70, 0.60, 0.50, 0.55],
        "brecha_cyber":     [0.95, 0.95, 0.95, 0.95, 0.95, 0.95, 0.10, 0.95, 0.95, 0.90, 0.50, 0.90],
        "riesgo_repse":     [0.15, 0.15, 0.35, 0.40, 0.40, 0.35, 0.50, 0.40, 0.55, 0.55, 0.45, 0.55],
        "esg_perfecto":     [0.95, 0.95, 0.95, 0.95, 0.95, 0.90, 0.80, 0.95, 1.00, 1.00, 0.80, 0.90],
        "multiples_brechas":[0.40, 0.35, 0.30, 0.30, 0.30, 0.30, 0.25, 0.30, 0.35, 0.35, 0.25, 0.30],
        "riesgo_laboral":   [0.80, 0.55, 0.80, 0.80, 0.80, 0.80, 0.75, 0.80, 0.10, 0.80, 0.75, 0.80],
        "casi_perfecto":    [0.98, 0.95, 0.95, 0.95, 0.95, 0.95, 0.75, 0.95, 0.95, 0.90, 0.95, 0.85],
    }

    tasas = perfiles_bloques.get(perfil, [0.80] * 12)
    evidencias = []

    for idx_r in range(60):
        bloq = idx_r // 5
        tasa_base = tasas[bloq]
        nim = NIM_LABELS[idx_r]

        # Ajustar tasa segun NIM: I mas exigente, M mas permisivo
        if nim == "I":
            if perfil == "riesgo_repse" and idx_r in [4, 5, 6]:  # 1.5, 2.1, 2.2 siempre 0
                tasa_efectiva = 0.0
            else:
                tasa_efectiva = tasa_base
        elif nim == "M":
            tasa_efectiva = tasa_base * 0.7
        else:
            tasa_efectiva = tasa_base

        # Forzar reactivos criticos a 0 en riesgo_repse
        if perfil == "riesgo_repse":
            rid_idx = idx_r  # 1.5 = idx 4, 2.1 = idx 5, 2.2 = idx 6
            if rid_idx in [4, 5, 6]:
                tasa_efectiva = 0.0
        # Forzar siempre cumplimiento en ciertos I para perfectos
        if perfil == "perfecto" and nim == "I":
            tasa_efectiva = 1.0
        # ESG perfecto: DDHH y Ambiente siempre 1
        if perfil == "esg_perfecto" and bloq in [8, 9]:  # Bloques 9 y 10
            tasa_efectiva = 1.0

        ev = []
        for _ in range(4):
            r_val = random.random()
            if r_val < tasa_efectiva * 0.85:
                ev.append(1)
            elif r_val < tasa_efectiva:
                ev.append(1)
            else:
                ev.append(0)

        # Meter N/A estrategicos (~1%)
        if random.random() < 0.01 and perfil not in ["perfecto", "esg_perfecto"]:
            ev[random.randint(0, 3)] = "N/A"

        evidencias.extend(ev)
    return evidencias


def crear_excel():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "BASE_DATOS"

    # ─── PESTAÑA 1: BASE_DATOS ───
    # Encabezados
    headers = ["ID_PROVEEDOR", "RAZON_SOCIAL", "RFC", "TIPO_PERSONA", "NIVEL_SOLICITADO"]
    for idx_r, (rid, *_ ) in enumerate(REACTIVOS):
        for e in range(1, 5):
            headers.append(f"R{rid}_E{e}")

    for c, h in enumerate(headers, 1):
        cell = ws.cell(row=1, column=c, value=h)
        cell.font = WHITE_BOLD
        cell.fill = AZUL_HEADER
        cell.alignment = CENTER
        cell.border = THIN_BORDER

    # Datos de proveedores
    todos_datos = {}
    for i, prov in enumerate(PROVEEDORES):
        row = i + 2
        ws.cell(row=row, column=1, value=prov["id"]).font = BODY_FONT
        ws.cell(row=row, column=2, value=prov["razon"]).font = BODY_FONT
        ws.cell(row=row, column=3, value=prov["rfc"]).font = BODY_FONT
        ws.cell(row=row, column=4, value=prov["tipo"]).font = BODY_FONT
        ws.cell(row=row, column=5, value=prov["nivel"]).font = BODY_FONT

        evidencias = generar_evidencias_proveedor(prov["perfil"], prov["pct"])
        todos_datos[prov["id"]] = evidencias
        for c, val in enumerate(evidencias, 6):
            cell = ws.cell(row=row, column=c, value=val)
            cell.font = BODY_FONT
            cell.alignment = CENTER

        for c in range(1, len(headers) + 1):
            ws.cell(row=row, column=c).border = THIN_BORDER

    # Validacion de datos para TIPO_PERSONA y NIVEL_SOLICITADO
    dv_tipo = DataValidation(type="list", formula1='"MORAL,PFAE"', allow_blank=True)
    dv_tipo.error = "Solo MORAL o PFAE"
    dv_nivel = DataValidation(type="list", formula1='"BRONCE,PLATA,ORO"', allow_blank=True)
    dv_nivel.error = "Solo BRONCE, PLATA u ORO"
    ws.add_data_validation(dv_tipo)
    ws.add_data_validation(dv_nivel)
    dv_tipo.add(f"D2:D{len(PROVEEDORES)+1}")
    dv_nivel.add(f"E2:E{len(PROVEEDORES)+1}")

    # Validacion para celdas de evidencia (1, 0, N/A)
    last_col_letter = get_column_letter(len(headers))
    dv_ev = DataValidation(type="list", formula1='"1,0,N/A"', allow_blank=True)
    ws.add_data_validation(dv_ev)
    dv_ev.add(f"F2:{last_col_letter}{len(PROVEEDORES)+1}")

    # Formato condicional: verde=1, rojo=0, gris=N/A
    ws.conditional_formatting.add(
        f"F2:{last_col_letter}{len(PROVEEDORES)+1}",
        CellIsRule(operator="equal", formula=['1'], fill=VERDE))
    ws.conditional_formatting.add(
        f"F2:{last_col_letter}{len(PROVEEDORES)+1}",
        CellIsRule(operator="equal", formula=['0'], fill=ROJO))
    ws.conditional_formatting.add(
        f"F2:{last_col_letter}{len(PROVEEDORES)+1}",
        CellIsRule(operator="equal", formula=['"N/A"'], fill=GRIS))

    # Ancho de columnas
    ws.column_dimensions['A'].width = 14
    ws.column_dimensions['B'].width = 38
    ws.column_dimensions['C'].width = 16
    ws.column_dimensions['D'].width = 14
    ws.column_dimensions['E'].width = 18
    for c in range(6, len(headers) + 1):
        ws.column_dimensions[get_column_letter(c)].width = 9

    # Congelar paneles
    ws.freeze_panes = "F2"

    # ─── PESTAÑA 2: MOTOR_CALCULO (oculta) ───
    ws2 = wb.create_sheet("MOTOR_CALCULO")
    ws2.sheet_state = "hidden"

    # Estructura: col A = concepto, cols B-K = proveedores
    mot_headers = ["CONCEPTO"] + [p["razon"][:30] for p in PROVEEDORES]
    for c, h in enumerate(mot_headers, 1):
        cell = ws2.cell(row=1, column=c, value=h)
        cell.font = WHITE_BOLD
        cell.fill = AZUL_HEADER
        cell.alignment = CENTER

    current_row = 2

    # ── Seccion 1: Puntuacion de Reactivos (filas 2-61) ──
    ws2.cell(row=current_row, column=1, value="── PUNTUACION POR REACTIVO (Regla del 25%) ──").font = Font(bold=True, size=11, color="1F4E79")
    current_row += 1
    reactivo_score_rows = []
    for idx_r, (rid, *_ ) in enumerate(REACTIVOS):
        ws2.cell(row=current_row, column=1, value=f"REACTIVO {rid}").font = BODY_FONT
        reactivo_score_rows.append(current_row)
        for pi in range(10):
            col_letra_ev = get_column_letter(6 + idx_r * 4)  # primera col de evidencia de este reactivo
            # Formula: =IF(COUNTIF(col1:col4,"N/A")=4,"N/A", SUM(col1:col4)/(4-COUNTIF(col1:col4,"N/A")))
            range_ev = f"BASE_DATOS!{col_letra_ev}{pi+2}:{get_column_letter(6 + idx_r * 4 + 3)}{pi+2}"
            formula = f'=IF(COUNTIF({range_ev},"N/A")=4,"N/A",SUM({range_ev})/(4-COUNTIF({range_ev},"N/A")))'
            ws2.cell(row=current_row, column=pi + 2, value=formula).font = BODY_FONT
        current_row += 1

    # ── Seccion 2: Promedios por Bloque ──
    current_row += 1
    ws2.cell(row=current_row, column=1, value="── PROMEDIO POR BLOQUE (Radar 360°) ──").font = Font(bold=True, size=11, color="1F4E79")
    current_row += 1
    bloque_avg_rows = []
    for b in range(12):
        blq_id, blq_nombre = BLOQUES[b]
        ws2.cell(row=current_row, column=1, value=f"BLOQUE {blq_id}: {blq_nombre[:40]}").font = BODY_FONT
        bloque_avg_rows.append(current_row)
        for pi in range(10):
            start_row = reactivo_score_rows[b * 5]
            end_row = reactivo_score_rows[b * 5 + 4]
            col_letra = get_column_letter(pi + 2)
            formula = f'=AVERAGE({col_letra}{start_row}:{col_letra}{end_row})'
            ws2.cell(row=current_row, column=pi + 2, value=formula).font = BODY_FONT
        current_row += 1

    # ── Seccion 3: Promedio Global Ponderado ──
    current_row += 1
    ws2.cell(row=current_row, column=1, value="── PROMEDIO GLOBAL PONDERADO ──").font = Font(bold=True, size=11, color="1F4E79")
    current_row += 1
    global_avg_row = current_row
    ws2.cell(row=current_row, column=1, value="CUMPLIMIENTO GLOBAL (%)").font = Font(bold=True)
    for pi in range(10):
        col_letra = get_column_letter(pi + 2)
        formula = f'=AVERAGE({col_letra}{bloque_avg_rows[0]}:{col_letra}{bloque_avg_rows[11]})*100'
        cell = ws2.cell(row=current_row, column=pi + 2, value=formula)
        cell.font = Font(bold=True, size=12)
        cell.number_format = '0.0"%"'
    current_row += 1

    # ── Seccion 4: Mapa de Calor de Severidad ──
    current_row += 1
    ws2.cell(row=current_row, column=1, value="── MAPA DE CALOR: SEVERIDAD POR REACTIVO ──").font = Font(bold=True, size=11, color="1F4E79")
    current_row += 1
    heatmap_rows = []
    for idx_r, (rid, *_ ) in enumerate(REACTIVOS):
        nim = NIM_LABELS[idx_r]
        ws2.cell(row=current_row, column=1, value=f"{rid} ({nim})").font = BODY_FONT
        heatmap_rows.append(current_row)
        for pi in range(10):
            col_letra = get_column_letter(pi + 2)
            score_row = reactivo_score_rows[idx_r]
            # Formula: =IF(score>=1,"SIN RIESGO", IF(nim="I","CATASTROFICO", IF(nim="N","ALTO","MEDIO")))
            formula = f'=IF({col_letra}{score_row}=1,"SIN RIESGO",IF("{nim}"="I","CATASTROFICO",IF("{nim}"="N","ALTO","MEDIO")))'
            cell = ws2.cell(row=current_row, column=pi + 2, value=formula)
            cell.font = BODY_FONT
        current_row += 1

    # Formato condicional para heatmap
    heatmap_range = f"B{heatmap_rows[0]}:K{heatmap_rows[-1]}"
    ws2.conditional_formatting.add(heatmap_range, CellIsRule(operator="equal", formula=['"SIN RIESGO"'], fill=VERDE))
    ws2.conditional_formatting.add(heatmap_range, CellIsRule(operator="equal", formula=['"MEDIO"'], fill=AMARILLO))
    ws2.conditional_formatting.add(heatmap_range, CellIsRule(operator="equal", formula=['"ALTO"'], fill=PatternFill(start_color="FFA500", end_color="FFA500", fill_type="solid")))
    ws2.conditional_formatting.add(heatmap_range, CellIsRule(operator="equal", formula=['"CATASTROFICO"'], fill=ROJO))

    ws2.column_dimensions['A'].width = 45
    for c in range(2, 12):
        ws2.column_dimensions[get_column_letter(c)].width = 18
    ws2.freeze_panes = "B2"

    # ─── PESTAÑA 3: CATALOGO_NORMAS ───
    ws3 = wb.create_sheet("CATALOGO_NORMAS")
    cat_headers = ["ID_REACTIVO", "BLOQUE", "ETIQUETA_NIM", "PREGUNTA_UNIFICADA",
                   "DEFINICION_INSTITUCIONAL", "TEXTO_EVIDENCIA_1", "TEXTO_EVIDENCIA_2",
                   "TEXTO_EVIDENCIA_3", "TEXTO_EVIDENCIA_4"]
    for c, h in enumerate(cat_headers, 1):
        cell = ws3.cell(row=1, column=c, value=h)
        cell.font = WHITE_BOLD
        cell.fill = AZUL_HEADER
        cell.alignment = CENTER

    for idx_r, (rid, pregunta, definicion, e1, e2, e3, e4) in enumerate(REACTIVOS):
        row = idx_r + 2
        bloq_id = idx_r // 5 + 1
        ws3.cell(row=row, column=1, value=rid).font = BODY_FONT
        ws3.cell(row=row, column=2, value=f"BLOQUE {bloq_id}").font = BODY_FONT
        ws3.cell(row=row, column=3, value=NIM_LABELS[idx_r]).font = Font(bold=True, name="Calibri", size=10)
        ws3.cell(row=row, column=4, value=pregunta).font = BODY_FONT
        ws3.cell(row=row, column=5, value=definicion).font = BODY_FONT
        ws3.cell(row=row, column=6, value=e1).font = BODY_FONT
        ws3.cell(row=row, column=7, value=e2).font = BODY_FONT
        ws3.cell(row=row, column=8, value=e3).font = BODY_FONT
        ws3.cell(row=row, column=9, value=e4).font = BODY_FONT
        for c in range(1, 10):
            ws3.cell(row=row, column=c).border = THIN_BORDER

    # Formato condicional NIM
    ws3.conditional_formatting.add("C2:C61", CellIsRule(operator="equal", formula=['"I"'], fill=ROJO))
    ws3.conditional_formatting.add("C2:C61", CellIsRule(operator="equal", formula=['"N"'], fill=AMARILLO))
    ws3.conditional_formatting.add("C2:C61", CellIsRule(operator="equal", formula=['"M"'], fill=GRIS))

    ws3.column_dimensions['A'].width = 14
    ws3.column_dimensions['B'].width = 14
    ws3.column_dimensions['C'].width = 15
    ws3.column_dimensions['D'].width = 45
    ws3.column_dimensions['E'].width = 55
    for c in range(6, 10):
        ws3.column_dimensions[get_column_letter(c)].width = 45
    ws3.freeze_panes = "A2"

    # ─── PESTAÑAS 4-11: INFORMES ───
    nombres_informes = [
        "DASHBOARD_MASTER", "BRECHAS_Y_REGULARIZACION", "JURIDICO_REPSE",
        "SOLIDEZ_FINANCIERA", "OPERATIVO_CAPACIDAD", "SOSTENIBILIDAD_ESG",
        "CIBERSEGURIDAD_TI", "MAPA_CALOR_RIESGO"
    ]

    for nombre in nombres_informes:
        ws_inf = wb.create_sheet(nombre)

        # Celda B2 con dropdown de proveedores
        ws_inf.cell(row=2, column=1, value="Proveedor seleccionado:").font = Font(bold=True, name="Calibri", size=11)
        ws_inf.cell(row=2, column=2, value=PROVEEDORES[0]["razon"]).font = Font(bold=True, size=12, color="1F4E79")
        ws_inf.merge_cells("B2:C2")

        dv_prov = DataValidation(type="list", formula1="=BASE_DATOS!$B$2:$B$11", allow_blank=True)
        ws_inf.add_data_validation(dv_prov)
        dv_prov.add("B2")

        ws_inf.column_dimensions['A'].width = 22
        ws_inf.column_dimensions['B'].width = 40
        ws_inf.column_dimensions['C'].width = 40
        ws_inf.freeze_panes = "A3"

    # ─── Poblar cada informe con contenido especifico ───

    # Informe 1: DASHBOARD MASTER
    ws1i = wb["DASHBOARD_MASTER"]
    ws1i.cell(row=4, column=1, value="DASHBOARD MASTER - COR360").font = Font(bold=True, size=16, color="1F4E79")
    ws1i.merge_cells("A4:G4")
    ws1i.cell(row=6, column=1, value="NIVEL DE CERTIFICACION:").font = HEADER_FONT
    ws1i.cell(row=6, column=2).value = '=INDEX(BASE_DATOS!E:E,MATCH(B2,BASE_DATOS!B:B,0))'
    ws1i.cell(row=6, column=2).font = Font(bold=True, size=14, color="1F4E79")
    ws1i.cell(row=8, column=1, value="CUMPLIMIENTO GLOBAL:").font = HEADER_FONT
    # Formula para promedio global desde MOTOR_CALCULO
    ws1i.cell(row=8, column=2).value = '=INDEX(MOTOR_CALCULO!B:K,MATCH("CUMPLIMIENTO GLOBAL (%)",MOTOR_CALCULO!A:A,0),MATCH(B2,BASE_DATOS!B:B,0))'
    ws1i.cell(row=8, column=2).font = Font(bold=True, size=20, color="006100")
    ws1i.cell(row=8, column=2).number_format = '0.0"%"'

    # Tabla de bloques
    ws1i.cell(row=10, column=1, value="Bloque").font = WHITE_BOLD
    ws1i.cell(row=10, column=1).fill = AZUL_HEADER
    ws1i.cell(row=10, column=2, value="% Cumplimiento").font = WHITE_BOLD
    ws1i.cell(row=10, column=2).fill = AZUL_HEADER
    for b in range(12):
        r = 11 + b
        blq_id, blq_nombre = BLOQUES[b]
        ws1i.cell(row=r, column=1, value=f"Bloque {blq_id}: {blq_nombre[:35]}").font = BODY_FONT
        # Index match para el bloque
        col_idx = f'MATCH(B2,BASE_DATOS!B:B,0)'
        ws1i.cell(row=r, column=2).value = f'=INDEX(MOTOR_CALCULO!B:K,MATCH("BLOQUE {blq_id}:"&LEFT(MOTOR_CALCULO!A:A,15),MOTOR_CALCULO!A:A,0),{col_idx})'
        ws1i.cell(row=r, column=2).number_format = '0%'
        ws1i.cell(row=r, column=2).font = BODY_FONT
        ws1i.cell(row=r, column=2).alignment = CENTER

    # Informe 2: BRECHAS Y REGULARIZACION
    ws2i = wb["BRECHAS_Y_REGULARIZACION"]
    ws2i.cell(row=4, column=1, value="REPORTE DE BRECHAS Y REGULARIZACION").font = Font(bold=True, size=14, color="1F4E79")
    ws2i.merge_cells("A4:G4")
    ws2i.cell(row=6, column=1, value="Evidencias Faltantes (Calificacion = 0)").font = HEADER_FONT
    headers_br = ["ID_REACTIVO", "BLOQUE", "NIM", "PREGUNTA", "EVIDENCIA FALTANTE"]
    for c, h in enumerate(headers_br, 1):
        ws2i.cell(row=8, column=c, value=h).font = WHITE_BOLD
        ws2i.cell(row=8, column=c).fill = AZUL_HEADER
    ws2i.column_dimensions['A'].width = 14
    ws2i.column_dimensions['B'].width = 10
    ws2i.column_dimensions['C'].width = 6
    ws2i.column_dimensions['D'].width = 45
    ws2i.column_dimensions['E'].width = 50

    # Informe 3: JURIDICO REPSE
    ws3i = wb["JURIDICO_REPSE"]
    ws3i.cell(row=4, column=1, value="REPORTE JURIDICO, COMPLIANCE Y ESCUDO REPSE").font = Font(bold=True, size=14, color="1F4E79")
    ws3i.merge_cells("A4:G4")
    reactivos_juridicos = ["1.5", "2.1", "2.2", "6.1"]
    ws3i.cell(row=6, column=1, value="REACTIVOS CRITICOS LEGALES").font = HEADER_FONT
    ws3i.merge_cells("A6:E6")
    j_headers = ["REACTIVO", "DESCRIPCION", "NIM", "CALIFICACION", "ESTADO"]
    for c, h in enumerate(j_headers, 1):
        ws3i.cell(row=7, column=c, value=h).font = WHITE_BOLD
        ws3i.cell(row=7, column=c).fill = AZUL_HEADER
    for i, rid in enumerate(reactivos_juridicos):
        r = 8 + i
        ws3i.cell(row=r, column=1, value=rid).font = BODY_FONT
        # Buscar descripcion del catalogo
        ws3i.cell(row=r, column=2).value = f'=VLOOKUP("{rid}",CATALOGO_NORMAS!A:D,4,FALSE)'
        ws3i.cell(row=r, column=3).value = f'=VLOOKUP("{rid}",CATALOGO_NORMAS!A:C,3,FALSE)'
    # Alerta condicional
    ws3i.conditional_formatting.add("E8:E11", FormulaRule(
        formula=['D8<1'],
        fill=PatternFill(start_color="FF0000", end_color="FF0000", fill_type="solid"),
        font=Font(bold=True, color="FFFFFF", size=12)))
    ws3i.cell(row=14, column=1, value="ALERTA LEGAL:").font = Font(bold=True, size=14, color="FF0000")
    ws3i.merge_cells("A14:E14")
    ws3i.cell(row=15, column=1, value='=IF(OR(D8<1,D9<1,D10<1,D11<1),"RESPONSABILIDAD SOLIDARIA ACTIVA / RIESGO LEGAL DETECTADO","SIN ALERTAS CRITICAS")')
    ws3i.cell(row=15, column=1).font = Font(bold=True, size=13, color="FF0000")
    ws3i.merge_cells("A15:E15")

    # Informe 4: SOLIDEZ FINANCIERA
    ws4i = wb["SOLIDEZ_FINANCIERA"]
    ws4i.cell(row=4, column=1, value="REPORTE DE SOLIDEZ FINANCIERA Y VIABILIDAD").font = Font(bold=True, size=14, color="1F4E79")
    ws4i.merge_cells("A4:F4")
    ws4i.cell(row=6, column=1, value="CUADRO EJECUTIVO FINANCIERO - BLOQUE 3").font = HEADER_FONT
    fin_headers = ["REACTIVO", "DESCRIPCION", "CALIFICACION", "ESTADO", "OBSERVACION"]
    for c, h in enumerate(fin_headers, 1):
        ws4i.cell(row=7, column=c, value=h).font = WHITE_BOLD
        ws4i.cell(row=7, column=c).fill = AZUL_HEADER

    # Informe 5: OPERATIVO CAPACIDAD
    ws5i = wb["OPERATIVO_CAPACIDAD"]
    ws5i.cell(row=4, column=1, value="REPORTE OPERATIVO, CAPACIDAD Y CALIDAD").font = Font(bold=True, size=14, color="1F4E79")
    ws5i.merge_cells("A4:F4")
    ws5i.cell(row=6, column=1, value="INFRAESTRUCTURA (Bloque 6) vs DESEMPENO (Bloque 8)").font = HEADER_FONT

    # Informe 6: SOSTENIBILIDAD ESG
    ws6i = wb["SOSTENIBILIDAD_ESG"]
    ws6i.cell(row=4, column=1, value="REPORTE DE SOSTENIBILIDAD ESG").font = Font(bold=True, size=14, color="1F4E79")
    ws6i.merge_cells("A4:F4")
    ws6i.cell(row=6, column=1, value="INDICE DE MADUREZ ESG - Bloques 9 y 10").font = HEADER_FONT

    # Informe 7: CIBERSEGURIDAD TI
    ws7i = wb["CIBERSEGURIDAD_TI"]
    ws7i.cell(row=4, column=1, value="REPORTE DE RIESGO TECNOLOGICO Y CIBERSEGURIDAD").font = Font(bold=True, size=14, color="1F4E79")
    ws7i.merge_cells("A4:F4")
    ws7i.cell(row=6, column=1, value="SEMAFORO TI - Bloques 7 y 11").font = HEADER_FONT

    # Informe 8: MAPA CALOR RIESGO
    ws8i = wb["MAPA_CALOR_RIESGO"]
    ws8i.cell(row=4, column=1, value="MAPA DE CALOR DE RIESGO RESIDUAL 3x3").font = Font(bold=True, size=14, color="1F4E79")
    ws8i.merge_cells("A4:F4")
    ws8i.cell(row=6, column=1, value="Cuadricula Probabilidad x Impacto").font = HEADER_FONT

    # ─── Guardar ───
    output_path = os.path.join(os.path.dirname(__file__), "COR360_Piloto.xlsx")
    wb.save(output_path)
    print(f"Excel generado: {output_path}")
    return output_path, todos_datos, PROVEEDORES, REACTIVOS, BLOQUES, NIM_LABELS


if __name__ == "__main__":
    crear_excel()
