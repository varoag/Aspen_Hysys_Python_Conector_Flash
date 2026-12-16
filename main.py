
from pathlib import Path

from data_manager import DataManager
from hysys_connector import HysysConnector


BASE_DIR = Path(__file__).resolve().parent

EXCEL_PATH = BASE_DIR / "input" / "condiciones.xlsx"

HYSYS_PATH = (
    BASE_DIR / "simulation" / "Flash_Etanol_Agua.hsc"
)

OUTPUT_PATH = (
    BASE_DIR / "output" / "resultados.xlsx"
)

TOLERANCIA = 1e-5


def verificar_balances(escenario, resultados, componentes):

    corrientes = {
        fila["Corriente"]: fila
        for fila in resultados
    }

    bf = corrientes["BF"]
    liq = corrientes["L"]
    vap = corrientes["V"]

    f_bf = bf["Flujo_kmol_h"]
    f_l = liq["Flujo_kmol_h"]
    f_v = vap["Flujo_kmol_h"]

    if any(f is None for f in [f_bf, f_l, f_v]):
        raise RuntimeError(
            "HYSYS no devolvió todos los flujos"
        )

    if min(f_bf, f_l, f_v) < -1e-8:
        raise RuntimeError("Flujos negativos")

    error = f_bf - f_l - f_v

    error_relativo = abs(error) / max(abs(f_bf), 1e-12)

    balance = {
        "Escenario": escenario,
        "Alimento_kmol_h": f_bf,
        "Liquido_kmol_h": f_l,
        "Vapor_kmol_h": f_v,
        "Error_kmol_h": error,
        "Error_relativo": error_relativo,
        "Fraccion_vaporizada": f_v / f_bf
    }

    valido = error_relativo <= TOLERANCIA

    # Balance individual de cada componente
    for componente in componentes:

        clave = f"z_{componente}"

        def flujo_componente(corriente):

            flujo = corriente["Flujo_kmol_h"]

            if abs(flujo) <= 1e-8:
                return 0.0

            z = corriente[clave]

            if z is None:
                raise RuntimeError(
                    f"Composición no disponible: {clave}"
                )

            return flujo * z

        entrada = flujo_componente(bf)

        salida = (
            flujo_componente(liq)
            + flujo_componente(vap)
        )

        error_i = entrada - salida

        balance[f"Error_{componente}_kmol_h"] = error_i

        valido = (
            valido
            and abs(error_i) / max(abs(f_bf), 1e-12)
            <= TOLERANCIA
        )

    balance["Balance_OK"] = valido

    return balance


def main():

    # 1. Lectura y validación de Excel

    datos = DataManager(EXCEL_PATH)

    datos.cargar_datos()

    escenarios = datos.obtener_escenarios()

    print("Escenarios disponibles:", escenarios)

    # 2. Conexión con HYSYS

    hysys = HysysConnector(HYSYS_PATH)

    hysys.conectar()

    resultados_totales = []
    balances_totales = []

    try:

        for escenario in escenarios:

            print("\n" + "=" * 50)
            print(f"Ejecutando escenario: {escenario}")
            print("=" * 50)

            # 3. Suspender el solver

            hysys.detener_solver()

            try:

                # 4. Modificar corrientes

                corrientes = datos.obtener_corrientes(
                    escenario
                )

                for _, fila in corrientes.iterrows():

                    composicion = datos.obtener_composicion(
                        escenario,
                        fila["Corriente"]
                    )

                    hysys.modificar_corriente(
                        nombre=fila["Corriente"],
                        temperatura=fila["T_C"],
                        presion=fila["P_atm"],
                        flujo=fila["F_kmol_h"],
                        composicion=composicion
                    )

                # 5. Modificar equipos

                equipos = datos.obtener_equipos(
                    escenario
                )

                for _, fila in equipos.iterrows():

                    hysys.modificar_equipo(
                        nombre=fila["Equipo"],
                        variable=fila["Variable"],
                        valor=fila["Valor"],
                        unidad=fila["Unidad"]
                    )

            finally:

                # 6. Reactivar el solver

                hysys.activar_solver()

            hysys.esperar_solver()

            # 7. Recuperar resultados

            resultados_escenario = []

            for nombre in ["BF", "L", "V"]:

                resultado = hysys.leer_corriente(
                    nombre
                )

                resultado["Escenario"] = escenario

                resultados_escenario.append(resultado)

                print(resultado)

            # 8. Verificar balances

            balance = verificar_balances(
                escenario,
                resultados_escenario,
                hysys.componentes
            )

            print("Balance:", balance)

            if not balance["Balance_OK"]:
                raise RuntimeError(
                    f"Balance inválido: {escenario}"
                )

            resultados_totales.extend(
                resultados_escenario
            )

            balances_totales.append(balance)

            # 9. Exportar resultados acumulados

            datos.exportar_resultados(
                resultados_totales,
                balances_totales,
                OUTPUT_PATH
            )

        # 10. Guardar el último caso simulado

        hysys.guardar_como(
            BASE_DIR
            / "output"
            / "Flash_Resultado.hsc"
        )

        print("\nSimulación finalizada correctamente")

    finally:

        hysys.desconectar()


if __name__ == "__main__":

    main()
