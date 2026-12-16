"""Contrato tabular y persistencia de resultados en Excel."""
import json
import math
import os
import tempfile
from pathlib import Path
import openpyxl
from openpyxl.styles import Font, PatternFill

COMMON = ['Coleccion','Objeto','Propiedad','Unidad','Modo','RutaFlujo']
INPUT = ['Escenario', *COMMON, 'Valor']
OUTPUT = ['ID', *COMMON]

def load(path: Path) -> tuple[list[dict], list[dict]]:
    """Lee Entradas y Salidas, valida esquema y retorna dos listas de filas.

    Parameters
    ----------
    path : Path
        Libro XLSX con valores literales (no fórmulas en el mapeo).
    Raises
    ------
    ValueError
        Si faltan columnas, hay duplicados o valores inválidos.
    """
    wb = openpyxl.load_workbook(path, read_only=True)
    try:
        def table(name, required):
            it = wb[name].values
            headers = list(next(it))
            if not set(required) <= set(headers):
                raise ValueError(f'Columnas faltantes en {name}')
            rows = []
            for values in it:
                if all(v is None for v in values):
                    continue
                r = dict(zip(headers, values))
                if any(isinstance(v,str) and v.startswith('=') for v in r.values()):
                    raise ValueError('Use valores literales, no fórmulas')
                for k in COMMON:
                    r[k] = str(r.get(k) or '').strip()
                for k in ('Coleccion','Objeto','Propiedad','Modo'):
                    if not r[k]: raise ValueError(f'{name}: {k} vacío')
                if r['Modo'] not in ('scalar','value','direct','array'):
                    raise ValueError('Modo inválido')
                if r['Modo']=='scalar' and not r['Unidad']:
                    raise ValueError('Unidad requerida en modo scalar')
                rows.append(r)
            return rows
        a,b = table('Entradas',INPUT),table('Salidas',OUTPUT)
        if not a or not b: raise ValueError('Tablas vacías')
        seen=set()
        for r in a:
            if not r['Escenario'] or r['Valor'] is None: raise ValueError('Entrada incompleta')
            r['Escenario']=str(r['Escenario'])
            key=tuple(r[k] for k in ['Escenario','RutaFlujo','Coleccion','Objeto','Propiedad'])
            if key in seen: raise ValueError(f'Entrada duplicada: {key}')
            seen.add(key)
            if r['Modo'] in ('scalar','value') and not math.isfinite(float(r['Valor'])): raise ValueError('Valor no finito')
            if r['Modo']=='array':
                v=json.loads(r['Valor'])
                if not isinstance(v,list) or not v or not all(math.isfinite(float(x)) for x in v): raise ValueError('Vector inválido')
        ids=[str(r['ID'] or '').strip() for r in b]
        if '' in ids or len(set(ids))!=len(ids) or 'Escenario' in ids: raise ValueError('ID de salida inválido o duplicado')
        for r,i in zip(b,ids): r['ID']=i
        return a,b
    finally:
        wb.close()

def publish(path: Path, tables: dict[str,list[dict]]) -> None:
    """Reemplaza solo hojas indicadas; guarda atómicamente el XLSX.

    path: libro existente y cerrado. tables: hojas y registros. Retorna None.
    """
    wb=openpyxl.load_workbook(path)
    fd,tmp=tempfile.mkstemp(suffix='.xlsx',dir=path.parent); os.close(fd)
    try:
        for name,rows in tables.items():
            if name in wb: del wb[name]
            ws=wb.create_sheet(name)
            keys=list(dict.fromkeys(k for r in rows for k in r)) or ['Estado']
            ws.append(keys)
            for r in rows:
                ws.append([r.get(k) for k in keys])
                for c in ws[ws.max_row]:
                    if isinstance(c.value,str): c.data_type='s'
            for c in ws[1]:
                c.font=Font(bold=True,color='FFFFFF'); c.fill=PatternFill('solid',fgColor='204B65')
                ws.column_dimensions[c.column_letter].width=max(18,min(42,len(c.value)+4))
            ws.freeze_panes='A2'; ws.auto_filter.ref=ws.dimensions
        wb.save(tmp); os.replace(tmp,path)
    finally:
        wb.close()
        if os.path.exists(tmp): os.unlink(tmp)
