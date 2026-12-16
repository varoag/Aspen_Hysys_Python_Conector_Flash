"""Orquestación independiente de la interfaz gráfica."""
from pathlib import Path
from datetime import datetime, timezone
from uuid import uuid4
import shutil
from .excel import load,publish
from .connector import Connector

def run(hsc: Path, excel: Path, notify=print, connector=Connector) -> list[dict]:
    """Ejecuta escenarios independientes y publica resultados en el Excel.

    Parameters
    ----------
    hsc : Path
        Caso original, no se modifica.
    excel : Path
        Libro de configuración y destino de resultados.
    notify : callable
        Función receptora de mensajes de progreso.
    connector : callable
        Fábrica de adaptador COM; permite pruebas simuladas.
    Returns
    -------
    list of dict
        Resultados de escenarios completados.
    Notes
    -----
    Cada escenario abre una copia distinta del HSC original. Se conservan
    las copias de trabajo, no se garantiza que HYSYS las guarde al cerrar.
    Los errores se registran y no se publican lecturas parciales del escenario.
    """
    hsc,excel=Path(hsc).resolve(),Path(excel).resolve()
    if hsc.suffix.lower()!='.hsc' or not hsc.is_file(): raise ValueError('HSC inválido')
    if excel.suffix.lower()!='.xlsx': raise ValueError('Se requiere XLSX')
    inputs,outputs=load(excel)
    runid=datetime.now(timezone.utc).strftime('%Y%m%dT%H%M%S')+'_'+uuid4().hex[:8]
    folder=excel.parent/'hysys_runs'/runid; folder.mkdir(parents=True)
    results=[]; records=[]; inventory=[]; summary=[]
    publish(excel,{'Resultados':[], 'Resumen':[], 'Registro':[{'Ejecucion':runid,'Estado':'En curso'}], 'Inventario':[]})
    for i,scenario in enumerate(dict.fromkeys(r['Escenario'] for r in inputs),1):
        notify(f'Escenario {scenario}')
        copy=folder/f'case_{i:04}.hsc'
        try:
            shutil.copy2(hsc,copy)
            with connector(copy) as c:
                if not inventory: inventory=c.inventory()
                c.solver.CanSolve=False
                try:
                    for r in inputs:
                        if r['Escenario']==scenario: c.write(r)
                except Exception:
                    c.solver.CanSolve=True
                    raise
                status=c.solve()
                local=[]
                for r in outputs:
                    v=c.read(r)
                    local.append(dict(Ejecucion=runid,Escenario=scenario,**r,Valor=v,Estado='Indefinido' if v is None else 'Leído'))
                c.case.Save()
            results.extend(local)
            summary.append({'Escenario':scenario,**{r['ID']:r['Valor'] for r in local}})
            records.append(dict(Ejecucion=runid,Escenario=scenario,Estado='Lectura completada',Mensaje=status,Caso=str(copy)))
        except Exception as e:
            records.append(dict(Ejecucion=runid,Escenario=scenario,Estado='Error',Mensaje=str(e),Caso=str(copy)))
            notify(f'Error: {e}')
        publish(excel,{'Resultados':results,'Resumen':summary,'Registro':records,'Inventario':inventory})
    if any(r['Estado']=='Error' for r in records): raise RuntimeError('Uno o más escenarios fallaron; consulte Registro')
    return results
