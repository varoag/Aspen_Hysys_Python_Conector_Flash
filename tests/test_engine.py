"""Pruebas de orquestación con adaptador ficticio; no prueban termodinámica."""
import unittest
from pathlib import Path
from tempfile import TemporaryDirectory
from types import SimpleNamespace
from generar_excel import generate
from hysys_universal.engine import run
from hysys_universal.excel import load
import openpyxl

class Fake:
    def __init__(self,path):
        self.solver=SimpleNamespace(CanSolve=True); self.case=SimpleNamespace(Save=lambda:None); self.values={}
    def __enter__(self):return self
    def __exit__(self,*args):pass
    def inventory(self):return [{'Objeto':'BF'}]
    def write(self,row):self.values[row['Propiedad']]=row['Valor']
    def solve(self):return 'Simulado'
    def read(self,row):return self.values.get(row['Propiedad'],0)

class TestEngine(unittest.TestCase):
    def test_roundtrip(self):
        with TemporaryDirectory() as d:
            p=Path(d); x=p/'test.xlsx'; h=p/'case.hsc'; h.write_bytes(b'fake'); generate(x)
            self.assertEqual(len(load(x)[0]),10)
            rows=run(h,x,notify=lambda _:None,connector=Fake)
            self.assertEqual(len(rows),30)
            wb=openpyxl.load_workbook(x)
            self.assertEqual(wb['Resumen'].max_row,3)
            self.assertEqual(wb['Entradas'].max_row,11)
            wb.close(); self.assertEqual(h.read_bytes(),b'fake')
if __name__=='__main__':unittest.main()
