# COR360 - Demo Streamlit

Sistema de evaluacion de proveedores COR360 con arquitectura hibrida Python + Excel + Streamlit.

## Estructura

```
demo-streamlit/
├── generar_excel.py      # Script que genera el Excel piloto completo
├── COR360_Piloto.xlsx    # Excel generado (3 pestañas operativas + 8 informes)
├── app.py                # App Streamlit con 8 dashboards interactivos
├── requirements.txt      # Dependencias Python
└── README.md
```

## Instalacion

```bash
pip install -r requirements.txt
```

## Uso

### 1. Generar el Excel (primera vez o al modificar datos)
```bash
python generar_excel.py
```

### 2. Lanzar la app Streamlit
```bash
streamlit run app.py
```

La app se abre en `http://localhost:8501`

## Arquitectura

```
┌─────────────────────────────────────────────────────┐
│              PYTHON ORQUESTADOR                      │
│      (Lee/escribe Excel ↔ Renderiza dashboards)      │
├──────────────────────┬──────────────────────────────┤
│    EXCEL ENGINE       │    STREAMLIT COCKPIT         │
│  (Datos + Calculos)   │  (Visualizacion Ejecutiva)   │
│                       │                              │
│  - BASE_DATOS          │  - Dashboard CEO (Radar)     │
│  - MOTOR_CALCULO       │  - Velocimetro interactivo   │
│  - CATALOGO_NORMAS     │  - Mapa de calor dinamico    │
│  - 8 pestañas informe  │  - Filtros en tiempo real    │
└──────────────────────┴──────────────────────────────┘
```

## Informes disponibles en Streamlit

| # | Informe | Objetivo |
|---|---------|----------|
| 1 | Dashboard Master | Radar 360° + Velocimetro + KPIs |
| 2 | Brechas y Regularizacion | Checklist de evidencias faltantes + cotizacion |
| 3 | Juridico / REPSE | Escudo fiscal y laboral (SAT 32-D, IMSS, REPSE) |
| 4 | Solidez Financiera | Liquidez, endeudamiento, fondos |
| 5 | Operativo / Capacidad | Infraestructura vs Desempeno OTIF/NPS |
| 6 | Sostenibilidad ESG | Indice de madurez + Badge socio sustentable |
| 7 | Ciberseguridad TI | Semaforo 2FA, backups, firewall |
| 8 | Mapa de Calor Riesgo | Heatmap 3x3 Probabilidad x Impacto |

## Datos de prueba

10 proveedores ficticios con RFCs realistas y perfiles variados:

| # | Proveedor | Nivel | Perfil |
|---|-----------|-------|--------|
| 1 | Construcciones del Norte | ORO | Cumplidor perfecto (98%) |
| 2 | Servicios Electricos Garcia | PLATA | Brechas menores (78%) |
| 3 | Grupo Logistica Total | ORO | Riesgo financiero (72%) |
| 4 | Limpieza Industrial Martinez | BRONCE | Cumplidor basico (65%) |
| 5 | Tecnologias AvanzaTech | ORO | Brecha ciberseguridad (85%) |
| 6 | Transportes Rapidos del Sur | PLATA | Riesgo REPSE (45%) |
| 7 | Soluciones Ambientales Verde | ORO | ESG perfecto (95%) |
| 8 | Mantenimiento Express Lopez | BRONCE | Multiples brechas (38%) |
| 9 | Consultoria Estrategica MX | PLATA | Riesgo laboral (68%) |
| 10 | Suministros Industriales Rey | ORO | Casi perfecto (92%) |
