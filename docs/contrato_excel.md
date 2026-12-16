# Contrato de datos

Entradas: Escenario, Coleccion, Objeto, Propiedad, Unidad, Modo, RutaFlujo, Valor.
Salidas: ID, Coleccion, Objeto, Propiedad, Unidad, Modo, RutaFlujo.

- Escenario: identificador; cada uno comienza desde el HSC original.
- Coleccion: MaterialStreams, EnergyStreams u Operations.
- Objeto: nombre exacto en HYSYS.
- Propiedad: nombre COM o ruta de atributos separada por puntos.
- RutaFlujo: vacía para flowsheet principal; ruta relativa de atributos si COM la admite.
- Unidad: cadena exacta de HYSYS, obligatoria para scalar.
- Modo: scalar (SetValue/GetValue), value (.Value), direct (atributo), array (JSON).
- Valor: número, booleano, texto o vector JSON según modo. Los vectores siguen el orden del paquete de componentes; no se valida su significado físico.
- ID: identificador único de salida, usado como columna en Resumen.

Ejemplo: MaterialStreams / BF / Temperature / C / scalar / 90. Para composición: ComponentMolarFractionValue / array / [0.5,0.5].

Resultados: una fila por escenario y variable; Resumen: una fila por escenario; Registro: estado y mensaje del solver; Inventario: objetos del flowsheet principal. El estado Leído no equivale a convergencia.
