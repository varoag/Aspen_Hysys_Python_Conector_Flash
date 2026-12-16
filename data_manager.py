
from pathlib import Path

import numpy as np
import pandas as pd


class DataManager:

    def __init__(self, excel_path):

        self.excel_path = Path(excel_path)

        self.corrientes = None
        self.composiciones = None
        self.equipos = None

    def cargar_datos(self):

        tablas = pd.read_excel(
            self.excel_path,
            sheet_name=[
                "Corrientes",
                "Composiciones",
                "Equipos"
            ]
        )

        self.corrientes = tablas["Corrientes"]
        self.composiciones = tablas["Composiciones"]
        self.equipos = tablas["Equipos"]

        self.validar_datos()

    def validar_datos(self):

        columnas_requeridas = {
            "Corrientes": [
                "Escenario", "Corriente",
                "T_C", "P_atm", "F_kmol_h"
            ],
            "Composiciones": [
                "Escenario", "Corriente",
                "Ethanol", "Water"
            ],
            "Equipos": [
                "Escenario", "Equipo",
                "Variable", "Valor", "Unidad"
            ]
        }

        tablas = {
            "Corrientes": self.corrientes,
            "Composiciones": self.composiciones,
            "Equipos": self.equipos
        }

        for nombre, df in tablas.items():

            faltantes = set(
                columnas_requeridas[nombre]
            ) - set(df.columns)

            if faltantes:
                raise ValueError(
                    f"Hoja {nombre}: faltan {faltantes}"
                )

        for df, columnas in [
            (self.corrientes, ["T_C", "P_atm", "F_kmol_h"]),
            (self.composiciones, ["Ethanol", "Water"]),
            (self.equipos, ["Valor"])
        ]:
            for columna in columnas:
                df[columna] = pd.to_numeric(
                    df[columna], errors="raise"
                )

            if not np.isfinite(df[columnas].to_numpy()).all():
                raise ValueError("Existen valores no finitos")

        for df in [self.corrientes, self.composiciones]:
            if df.duplicated(
                ["Escenario", "Corriente"]
            ).any():
                raise ValueError("Corrientes duplicadas")

        z = self.composiciones[["Ethanol", "Water"]]

        if ((z < 0) | (z > 1)).any().any():
            raise ValueError("Fracciones molares inválidas")

        if not np.allclose(
            z.sum(axis=1), 1.0, atol=1e-8, rtol=0
        ):
            raise ValueError(
                "Las composiciones deben sumar uno"
            )

        if (self.corrientes["P_atm"] <= 0).any():
            raise ValueError("Presión inválida")

        if (self.corrientes["F_kmol_h"] <= 0).any():
            raise ValueError("Flujo inválido")

        if (self.corrientes["T_C"] <= -273.15).any():
            raise ValueError("Temperatura inválida")

    def obtener_escenarios(self):

        return self.corrientes["Escenario"].unique().tolist()

    def obtener_corrientes(self, escenario):

        return self.corrientes[
            self.corrientes["Escenario"] == escenario
        ].copy()

    def obtener_composicion(self, escenario, corriente):

        filtro = self.composiciones[
            (self.composiciones["Escenario"] == escenario)
            & (self.composiciones["Corriente"] == corriente)
        ]

        if len(filtro) != 1:
            raise ValueError(
                f"Composición no definida: {corriente}"
            )

        return {
            "Ethanol": float(filtro.iloc[0]["Ethanol"]),
            "Water": float(filtro.iloc[0]["Water"])
        }

    def obtener_equipos(self, escenario):

        return self.equipos[
            self.equipos["Escenario"] == escenario
        ].copy()

    @staticmethod
    def exportar_resultados(resultados, balances, ruta):

        ruta = Path(ruta)
        ruta.parent.mkdir(parents=True, exist_ok=True)

        with pd.ExcelWriter(
            ruta, engine="openpyxl"
        ) as writer:

            pd.DataFrame(resultados).to_excel(
                writer,
                sheet_name="Resultados",
                index=False
            )

            pd.DataFrame(balances).to_excel(
                writer,
                sheet_name="Balances",
                index=False
            )

        print(f"Resultados exportados: {ruta}")
