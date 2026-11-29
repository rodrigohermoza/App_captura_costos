# Captura de costos de producción

Caso práctico de costos para una planta de acero: de un Excel desordenado a una app que registra cada orden de
producción y la compara al instante con su costo estándar.

## Qué hace
1. **Limpia y une** 6 hojas de Excel (órdenes, productos, consumo de materia prima, mano de obra, CIF y costo
   estándar) con pandas: normaliza los IDs y cruza por `OrdenID` y `ProductoID`.
2. **Registra** órdenes nuevas en un formulario de Streamlit (se guardan en CSV).
3. **Calcula** el costo real (MP + MOD + CIF), la varianza unitaria frente al estándar y el margen bruto, y marca cada
   orden como *eficiente*, *alerta* o *crítica*.
4. **Exporta** una tabla lista para Power BI (`costos_para_bi.csv`).

## Archivos
| Archivo | Qué es |
|---|---|
| `Datos_aceros_sucios.py` | Limpieza y unión del Excel original. |
| `Application.py` | App de captura y cálculo. |
| `DatasetExcel_Caso Costos.xlsx` | Datos del caso práctico. |
| `costos_para_bi.csv` | Salida para Power BI. |

## Ejecutar
```bash
pip install -r requirements.txt
streamlit run Application.py
```

## Tecnologías
Python · pandas · Streamlit · openpyxl

Más contexto en el [portafolio](https://rodrigohermoza.pages.dev/proyectos/personal-captura-costos/).
