# HYSYS Universal Connector v1.0

Aplicación Windows para cargar un HSC existente y un Excel de mapeo. No requiere editar Python al cambiar de modelo. Requiere Aspen HYSYS instalado, licenciado y registrado para COM; Python 3.10+ con Tkinter.

## Instalación (PowerShell)

```powershell
python -m venv .venv
.venv\Scripts\python.exe -m pip install -r requirements.txt
.venv\Scripts\python.exe main.py
```

Seleccione ambos archivos, cierre Excel y pulse Ejecutar. Use exclusivamente libros y simulaciones de confianza. No edite el libro durante la ejecución. El HSC original se conserva; cada escenario se ejecuta sobre una copia en `hysys_runs` junto al Excel. HYSYS puede dejar casos abiertos; ciérrelos manualmente. Los modelos con dependencias externas o rutas relativas pueden requerir ajustes al copiarse.

## Excel

`examples/Flash.xlsx` es una plantilla editable, no contiene resultados reales. `python generar_excel.py Variables.xlsx` genera otra copia. Entradas y Salidas definen mapeos, no fórmulas. Consulte docs/contrato_excel.md. Resultados, Resumen, Registro e Inventario se reemplazan durante cada ejecución. Los resultados indefinidos quedan vacíos. No usar libros con objetos Excel avanzados sin respaldo: openpyxl puede no conservarlos. Un escenario fallido se registra y los demás continúan; no se certifica convergencia.

## Documentación y pruebas

```powershell
python -m pydoc hysys_universal.connector
python -m pydoc hysys_universal.engine
python -m pydoc hysys_universal.excel
python -m unittest discover -s tests -v
```

Las pruebas usan un adaptador ficticio, no HYSYS. El soporte COM real, las unidades, el orden de componentes, los nombres de propiedades, el método Save y el índice de colecciones deben comprobarse localmente. No se incluyen archivos HSC ni licencias. El tiempo máximo de sondeo no cancela llamadas COM bloqueadas. No se implementa validación física genérica ni descubrimiento exhaustivo de propiedades. Los subflowsheets que requieren Item(), métodos o índices necesitan adaptadores adicionales. No se pretende soportar simulaciones dinámicas transitorias.
