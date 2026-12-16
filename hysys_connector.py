
from pathlib import Path

import time
import math
import pythoncom
import win32com.client


class HysysConnector:

    def __init__(self, simulation_path):

        self.simulation_path = Path(
            simulation_path
        ).resolve()

        self.app = None
        self.case = None
        self.flowsheet = None
        self.solver = None
        self.componentes = []

    # ==========================================
    # CONEXIÓN CON HYSYS
    # ==========================================

    def conectar(self):

        if not self.simulation_path.is_file():
            raise FileNotFoundError(self.simulation_path)

        pythoncom.CoInitialize()

        try:

            self.app = win32com.client.Dispatch(
                "HYSYS.Application"
            )

            self.app.Visible = True

            self.case = self.app.SimulationCases.Open(
                str(self.simulation_path)
            )

            self.flowsheet = self.case.Flowsheet
            self.solver = self.case.Solver

            self.componentes = self.obtener_componentes()

            print("Conexión establecida con HYSYS")
            print("Componentes:", self.componentes)

        except Exception:
            pythoncom.CoUninitialize()
            raise

    # ==========================================
    # ACCESO A OBJETOS
    # ==========================================

    def obtener_corriente(self, nombre):

        return self.flowsheet.MaterialStreams.Item(
            nombre
        )

    def obtener_equipo(self, nombre):

        return self.flowsheet.Operations.Item(
            nombre
        )

    def obtener_componentes(self):

        componentes = (
            self.flowsheet
            .FluidPackage
            .Components
        )

        return [
            str(componentes.Item(i).Name)
            for i in range(componentes.Count)
        ]

    # ==========================================
    # CONTROL DEL SOLVER
    # ==========================================

    def detener_solver(self):

        self.solver.CanSolve = False

    def activar_solver(self):

        self.solver.CanSolve = True

    def esperar_solver(self, timeout=120):

        inicio = time.monotonic()

        while self.solver.IsSolving:

            if time.monotonic() - inicio > timeout:

                raise TimeoutError(
                    "HYSYS excedió el tiempo de cálculo"
                )

            pythoncom.PumpWaitingMessages()
            time.sleep(0.25)

    # ==========================================
    # ESCRITURA DE CORRIENTES
    # ==========================================

    def modificar_corriente(
        self,
        nombre,
        temperatura,
        presion,
        flujo,
        composicion
    ):

        corriente = self.obtener_corriente(nombre)

        # Temperatura en grados Celsius
        corriente.Temperature.SetValue(
            float(temperatura), "C"
        )

        # Conversión de atm a kPa absolutos
        corriente.Pressure.SetValue(
            float(presion) * 101.325,
            "kPa"
        )

        # Flujo molar
        corriente.MolarFlow.SetValue(
            float(flujo), "kgmole/h"
        )

        # Ordenar la composición según HYSYS
        composicion_normalizada = {
            k.strip().casefold(): float(v)
            for k, v in composicion.items()
        }

        nombres_hysys = {
            c.strip().casefold()
            for c in self.componentes
        }

        if nombres_hysys != set(composicion_normalizada):
            raise ValueError(
                "Los componentes de Excel y HYSYS "
                "no coinciden"
            )

        fracciones = tuple(
            composicion_normalizada[
                componente.strip().casefold()
            ]
            for componente in self.componentes
        )

        corriente.ComponentMolarFractionValue = fracciones

        print(
            f"Corriente {nombre}: "
            f"T={temperatura} C, "
            f"P={presion} atm, "
            f"F={flujo} kmol/h"
        )

    # ==========================================
    # ESCRITURA DE EQUIPOS
    # ==========================================

    def modificar_equipo(
        self,
        nombre,
        variable,
        valor,
        unidad
    ):

        equipo = self.obtener_equipo(nombre)

        # Lista controlada de variables permitidas
        variables_permitidas = {
            "DeltaP"
        }

        if variable not in variables_permitidas:
            raise ValueError(
                f"Variable no soportada: {variable}"
            )

        propiedad = getattr(equipo, variable)

        propiedad.SetValue(
            float(valor),
            str(unidad)
        )

        print(
            f"Equipo {nombre}: "
            f"{variable} = {valor} {unidad}"
        )

    # ==========================================
    # LECTURA DE VARIABLES
    # ==========================================

    @staticmethod
    def leer_variable(variable, unidad=None):

        if unidad is None:
            valor = float(variable.Value)
        else:
            valor = float(variable.GetValue(unidad))

        # HYSYS puede devolver valores especiales
        # cuando una propiedad no está definida.
        if not math.isfinite(valor) or abs(valor) >= 1e20:
            return None

        if valor == -32767:
            return None

        return valor

    def leer_corriente(self, nombre):

        corriente = self.obtener_corriente(nombre)

        flujo = self.leer_variable(
            corriente.MolarFlow,
            "kgmole/h"
        )

        resultado = {

            "Corriente": nombre,

            "Temperatura_C": self.leer_variable(
                corriente.Temperature, "C"
            ),

            "Presion_kPa": self.leer_variable(
                corriente.Pressure, "kPa"
            ),

            "Flujo_kmol_h": flujo,

            "Flujo_kg_h": self.leer_variable(
                corriente.MassFlow, "kg/h"
            ),

            "Fraccion_vapor": self.leer_variable(
                corriente.VapourFraction
            )
        }

        # La composición de una corriente sin flujo
        # no representa una producción material.
        if flujo is not None and flujo > 1e-8:

            fracciones = (
                corriente.ComponentMolarFractionValue
            )

            for componente, fraccion in zip(
                self.componentes,
                fracciones
            ):

                valor = float(fraccion)

                if not 0 <= valor <= 1:
                    raise ValueError(
                        f"Composición inválida: {nombre}"
                    )

                resultado[f"z_{componente}"] = valor

        else:

            for componente in self.componentes:

                resultado[f"z_{componente}"] = None

        return resultado

    # ==========================================
    # GUARDADO DE SIMULACIONES
    # ==========================================

    def guardar_como(self, ruta):

        ruta = Path(ruta).resolve()

        ruta.parent.mkdir(
            parents=True,
            exist_ok=True
        )

        self.case.SaveAs(str(ruta))

    # ==========================================
    # LIBERACIÓN DE OBJETOS COM
    # ==========================================

    def desconectar(self):

        self.solver = None
        self.flowsheet = None
        self.case = None
        self.app = None

        pythoncom.CoUninitialize()
