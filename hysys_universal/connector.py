"""Adaptador COM para casos HYSYS existentes; no contiene nombres de equipos fijos."""
import json
import math
import time
from pathlib import Path
from typing import Any

COLLECTIONS = ('MaterialStreams', 'EnergyStreams', 'Operations')

class Connector:
    """Administra una sesión COM en el hilo que la crea.

    Parameters
    ----------
    path : Path
        Copia de trabajo del caso HSC.
    """
    def __init__(self, path: Path):
        self.path = path
        self.app = self.case = self.solver = None

    def __enter__(self):
        """Returns: Connector conectado; propaga errores de apertura."""
        import pythoncom
        import win32com.client
        self.com = pythoncom
        self.com.CoInitialize()
        try:
            self.app = win32com.client.Dispatch('HYSYS.Application')
            self.app.Visible = True
            self.case = self.app.SimulationCases.Open(str(self.path.resolve()))
            self.solver = self.case.Solver
            return self
        except Exception:
            self.__exit__(None, None, None)
            raise

    def __exit__(self, *exc):
        """Libera referencias y apartamento COM; no termina HYSYS."""
        self.solver = self.case = self.app = None
        self.com.CoUninitialize()

    def resolve(self, row: dict) -> tuple[Any, str]:
        """Recibe una fila de mapeo; retorna propietario COM y propiedad final.

        RutaFlujo admite rutas relativas de atributos COM, sin llamadas ni índices.
        Raises: ValueError para rutas o colecciones inválidas; errores COM.
        """
        def parts(path):
            p = path.split('.')
            if any(not x.isidentifier() or x.startswith('_') for x in p):
                raise ValueError(f'Ruta inválida: {path}')
            return p
        flow = self.case.Flowsheet
        if row.get('RutaFlujo'):
            for p in parts(row['RutaFlujo']):
                flow = getattr(flow, p)
        if row['Coleccion'] not in COLLECTIONS:
            raise ValueError('Colección no admitida')
        obj = getattr(flow, row['Coleccion']).Item(row['Objeto'])
        p = parts(row['Propiedad'])
        for name in p[:-1]:
            obj = getattr(obj, name)
        return obj, p[-1]

    def write(self, row: dict) -> None:
        """Escribe Valor según Modo y Unidad; no retorna datos.

        scalar usa SetValue, value usa Value, direct asigna el atributo,
        array asigna un vector JSON en el orden de componentes de HYSYS.
        """
        obj, prop = self.resolve(row)
        mode, val = row['Modo'], row['Valor']
        if mode == 'scalar':
            getattr(obj, prop).SetValue(float(val), row['Unidad'])
        elif mode == 'value':
            getattr(obj, prop).Value = float(val)
        elif mode == 'direct':
            setattr(obj, prop, val)
        elif mode == 'array':
            setattr(obj, prop, tuple(float(x) for x in json.loads(val)))
        else:
            raise ValueError(f'Modo desconocido: {mode}')

    def read(self, row: dict) -> Any:
        """Recibe mapeo de salida; retorna escalar, JSON o None si indefinido."""
        obj, prop = self.resolve(row)
        var = getattr(obj, prop)
        mode = row['Modo']
        def clean(v):
            if isinstance(v, (int, float)) and not isinstance(v, bool):
                if not math.isfinite(v) or v == -32767 or abs(v) >= 1e20:
                    return None
            if not isinstance(v, (int, float, bool, str, type(None))):
                raise TypeError('Resultado COM no escalar')
            return v
        if mode == 'scalar':
            return clean(var.GetValue(row['Unidad']))
        if mode == 'value':
            return clean(var.Value)
        if mode == 'direct':
            return clean(var)
        if mode == 'array':
            return json.dumps([clean(v) for v in var], allow_nan=False)
        raise ValueError(mode)

    def solve(self, timeout: float = 120) -> str:
        """Activa solver y retorna estado de sondeo, no certificado de convergencia.

        timeout limita el sondeo, no las llamadas COM bloqueantes.
        """
        self.solver.CanSolve = True
        start = time.monotonic()
        while True:
            self.com.PumpWaitingMessages()
            try:
                busy = bool(self.solver.IsSolving)
            except (AttributeError, self.com.com_error):
                return 'IsSolving no disponible'
            if not busy:
                return 'Solver sin actividad; convergencia no certificada'
            if time.monotonic() - start > timeout:
                raise TimeoutError('Solver excedió tiempo de sondeo')
            time.sleep(.2)

    def inventory(self) -> list[dict]:
        """Retorna nombres y colecciones del flowsheet principal."""
        rows = []
        for name in COLLECTIONS:
            try:
                col = getattr(self.case.Flowsheet, name)
                for i in range(col.Count):
                    rows.append(dict(Coleccion=name, Objeto=str(col.Item(i).Name), Estado='Leído'))
            except Exception as e:
                rows.append(dict(Coleccion=name, Objeto='', Estado=str(e)))
        return rows
