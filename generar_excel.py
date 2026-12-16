
from pathlib import Path

import pandas as pd


BASE_DIR = Path(__file__).resolve().parent

ruta = BASE_DIR / "input" / "condiciones.xlsx"

ruta.parent.mkdir(parents=True, exist_ok=True)


corrientes = pd.DataFrame({

    "Escenario": ["Base", "Modificado"],
    "Corriente": ["BF", "BF"],
    "T_C": [25.0, 90.0],
    "P_atm": [1.0, 1.0],
    "F_kmol_h": [100.0, 100.0]

})


composiciones = pd.DataFrame({

    "Escenario": ["Base", "Modificado"],
    "Corriente": ["BF", "BF"],
    "Ethanol": [0.5, 0.5],
    "Water": [0.5, 0.5]

})


equipos = pd.DataFrame({

    "Escenario": ["Base", "Modificado"],
    "Equipo": ["V-100", "V-100"],
    "Variable": ["DeltaP", "DeltaP"],
    "Valor": [0.0, 0.0],
    "Unidad": ["kPa", "kPa"]

})


with pd.ExcelWriter(
    ruta,
    engine="openpyxl"
) as writer:

    corrientes.to_excel(
        writer,
        sheet_name="Corrientes",
        index=False
    )

    composiciones.to_excel(
        writer,
        sheet_name="Composiciones",
        index=False
    )

    equipos.to_excel(
        writer,
        sheet_name="Equipos",
        index=False
    )


print(f"Excel generado correctamente: {ruta}")
