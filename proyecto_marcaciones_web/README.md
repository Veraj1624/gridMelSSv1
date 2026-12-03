# MARCA-GRID — Sistema Web de Extracción y Análisis de Marcaciones Biométricas

Aplicación web desarrollada en **Python + Streamlit** para procesar reportes PDF de marcaciones biométricas, consolidar los cuatro eventos diarios en un grid depurado, gestionar marcaciones duplicadas y mal etiquetadas, y calcular automáticamente las horas suplementarias.

## Características principales

- **Extracción automática de PDF (`src/parser.py`):** Lee archivos multipágina usando análisis por coordenadas (`pdfminer.six`), identificando metadatos del funcionario, registros de marcación y líneas de encabezado/pie ignoradas.
- **Grid de 4 eventos diarios (`src/processor.py`):** Consolida por fecha *Ingreso*, *Salida almuerzo*, *Entrada almuerzo* y *Salida jornada*.
- **Control de duplicados configurable:** Cuando existen dos o más marcaciones válidas para un mismo evento en un día, permite seleccionar individualmente si se conserva la primera o la última marcación; las descartadas permanecen auditables.
- **Reclasificación inteligente de errores del reloj biométrico:** Detecta y corrige automáticamente marcas pulsadas con botón equivocado (por ejemplo, un `BREAK-OUT` registrado a las `07:29` sin `INGRESO`, o una `SALIDA` en horario de almuerzo).
- **Cálculo de horas suplementarias y atrasos:** Parámetros editables desde la interfaz (por defecto entrada `08:00` y salida `16:30`), diferenciando jornadas definitivas (completas) y referenciales (incompletas).
- **Exportación a Excel (`.xlsx`) (`src/exporter.py`):** Genera un libro estilizado de 6 hojas (`GRID GENERAL`, `MARCACIONES ORIGINALES`, `DUPLICADOS`, `MARCACIONES FALLIDAS`, `HORAS SUPLEMENTARIAS` con gráfico mensual y `OBSERVACIONES`) con fórmulas dinámicas.

## Paleta de colores

| Rol | Código HEX |
| :--- | :---: |
| Azul oscuro principal (banner, encabezados, botones) | `#005187` |
| Azul acero medio (elementos activos, gráficos) | `#4d82bc` |
| Azul cielo (bordes y acentos) | `#84b6f4` |
| Azul claro suave (barra lateral, resaltados) | `#c4dafa` |
| Blanco azulado (fondo principal) | `#fcffff` |

## Estructura del proyecto

```text
proyecto_marcaciones_web/
├── app.py                   # Interfaz web Streamlit (7 módulos)
├── src/
│   ├── __init__.py
│   ├── parser.py            # Extracción de marcaciones desde PDF
│   ├── processor.py         # Depuración, validación y horas suplementarias
│   └── exporter.py          # Generación del reporte Excel de 6 hojas
├── .streamlit/
│   └── config.toml          # Tema visual personalizado
├── requirements.txt         # Dependencias de Python
├── ejecutar.bat             # Lanzador rápido para Windows
└── README.md                # Documentación del repositorio
```

## Instalación y ejecución

1. Asegúrate de tener **Python 3.10 o superior** instalado.
2. Abre una terminal en la carpeta del proyecto e instala las dependencias:

```bash
pip install -r requirements.txt
```

3. Ejecuta la aplicación web:

```bash
streamlit run app.py
```

*(En Windows también puedes hacer doble clic en `ejecutar.bat`.)*

4. Se abrirá automáticamente en tu navegador en `http://localhost:8501`.

## Autor

**Jose Ronaldo Vera Jimbo** — Proyecto de Desarrollo de Software (2026).
