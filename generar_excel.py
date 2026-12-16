"""Genera una plantilla de ejemplo sin sobrescribir archivos existentes."""
from pathlib import Path
from openpyxl import Workbook
from hysys_universal.excel import INPUT,OUTPUT,publish

def generate(path: Path)->None:
    """Crea XLSX con ejemplo flash; path es destino nuevo; retorna None."""
    if path.exists():raise FileExistsError(path)
    wb=Workbook();wb.active.title='Entradas';wb.create_sheet('Salidas');wb.save(path);wb.close()
    a=[];b=[]
    for scenario,t in [('Base',25),('Modificado',90)]:
        for prop,val,unit in [('Temperature',t,'C'),('Pressure',101.325,'kPa'),('MolarFlow',100,'kgmole/h')]:
            a.append(dict(zip(INPUT,[scenario,'MaterialStreams','BF',prop,unit,'scalar','',val])))
        a.append(dict(zip(INPUT,[scenario,'MaterialStreams','BF','ComponentMolarFractionValue','','array','','[0.5, 0.5]'])))
        a.append(dict(zip(INPUT,[scenario,'Operations','V-100','DeltaP','kPa','scalar','',0])))
    for stream in ['BF','L','V']:
        for prop,unit in [('Temperature','C'),('Pressure','kPa'),('MolarFlow','kgmole/h'),('MassFlow','kg/h')]:
            b.append(dict(zip(OUTPUT,[f'{stream}_{prop}','MaterialStreams',stream,prop,unit,'scalar',''])))
        b.append(dict(zip(OUTPUT,[f'{stream}_z','MaterialStreams',stream,'ComponentMolarFractionValue','','array',''])))
    publish(path,{'Entradas':a,'Salidas':b,'Resultados':[],'Resumen':[],'Registro':[],'Inventario':[]})
if __name__=='__main__':
    import sys
    generate(Path(sys.argv[1]) if len(sys.argv)>1 else Path('Variables.xlsx'))
