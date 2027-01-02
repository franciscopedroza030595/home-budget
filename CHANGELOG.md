# Cambios

La versión instalada aparece en el encabezado de la app (en computador).

## hb46 · aviso del mes anterior
- Si el mes anterior cerró con el Disponible real en negativo, Presupuesto lo avisa y muestra cuánto queda de verdad para asignar. Si ya lo cubrieron con ahorro, lo descuenta.
- El Disponible real de un mes cerrado ya no cambia con el tiempo: cuenta las cuotas y los gastos con ahorros como estaban al cerrar ese mes.

## hb45 · tarjeta mes a mes
- Cada tarjeta muestra por separado lo que falta de los meses anteriores y lo que va del mes, según el periodo de cada compra. Sirve sobre todo para las que cortan a mitad de mes y juntan dos meses en un corte.
- Los pagos descuentan primero lo más viejo. Las cuotas de meses siguientes no se suman.
- Botones para pagar solo el mes anterior o todo: abren el pago con la tarjeta y el monto puestos.
- Una tarjeta cuyo corte no ha llegado dice "Aún no corta" en vez de "Saldado".

## hb44 · sobrante real
- "Qué hago con lo que sobró" descuenta primero lo que se pasó en otras categorías y los gastos sin plan. Solo deja mover el neto, y nunca más que el Disponible real de hoy.
- Si no queda nada, lo dice y no ofrece registrar.
- Cierre muestra todas las categorías, sin filtros.

## hb43 · cuentas en desuso
- Una cuenta en desuso ya no aparece en Ahorro ni se puede escoger al registrar un movimiento. Para usarla, primero se pone en uso desde Cuentas.
- Al corregir un movimiento viejo se conserva su cuenta, aunque esté en desuso.
- Si una cuenta de ahorro en desuso todavía tiene saldo, Ahorro lo avisa y su meta la sigue contando.

## hb42 · cierre por persona
- Cierre muestra cada categoría en una tarjeta: si se cumplió, y cuánto puso cada persona frente a lo que le tocaba, con su color y su barra. Filtros para ver solo las disparejas o las que se pasaron.
- Arriba queda el cuadre entre los dos y quién le debe a quién. Si el hogar tiene una sola persona, esa parte no aparece.
- El neto del hogar y lo libre al cierre están juntos en "El mes en una mirada".
- Se quitó "Plata realmente libre" de Cierre: ya está en Inicio.

## hb41 · más cuentas y tasa real
- Caben 48 cuentas y bolsillos (antes 24). La hoja se amplía sola al crear la cuenta 25, sin cambiar ningún saldo.
- Ahorrar entre cuentas de distinta moneda: escribes cuánto llegó de verdad o la tasa, al crear y al corregir. Antes la entrada quedaba en la moneda de origen y no se veía en el saldo del destino.
- Traslados: la moneda la pone la cuenta escogida.
- Cambiar el nombre de una cuenta o tarjeta ya no daña el historial: se corrigen también las notas, y los pagos de tarjeta se siguen por su código interno.
- Antes de quitar la marca de ahorro, la app avisa si hay pagos de tarjeta hechos desde esa cuenta y ofrece archivarla.
- Al intentar borrar una cuenta con movimientos aparece el botón "Archivar".
- Cuentas avisa si hay movimientos de una cuenta que ya no existe o en una moneda distinta a la de su cuenta.

## hb40 · cortes con cuotas
- Tarjetas: una tarjeta con compras a cuotas ya queda "Saldado" al pagar el corte. Antes seguía pidiendo las cuotas de meses siguientes.
- Cada tarjeta muestra qué cuota trae el próximo corte y cuánto queda para los siguientes.
- La etiqueta "extracto" solo aparece cuando la cifra es la del extracto de ese corte; si no, dice "estimado".

## hb39 · inicio más corto
- Se quitó "A dónde se fue" de Inicio: repetía lo que ya muestran el presupuesto total, "El mes" y "El año".
- "Flujo del mes" ahora se llama "Quedó disponible", igual que en "El año".

## hb38 · presupuesto total
- La primera tarjeta de Inicio compara todo el presupuesto con lo que ya salió, y desglosa gastos esenciales, variables, deudas, ahorro e inversión.

## hb37 · ahorro e inversión
- El resumen del año muestra el ahorro y la inversión por separado, cada uno con su porcentaje, su color y su línea acumulada. También muestra cuánto quedó disponible.

## hb36 · porcentajes
- El resumen del año muestra qué parte de lo que entró se fue en gastos y en deuda, en el total y en cada mes.

## hb35 · el año
- Inicio termina con el resumen del año: ingresos, gastos, deuda y ahorro por mes, con cifras exactas al tocar cada mes.
- Guía: sección opcional para actualizar con clasp.

## hb34 · publicación
- Primera versión en GitHub, con plantilla y guía de instalación.
- "Actualizar hoja" ya no repite la sección de reembolsos en Notes.

## hb33 · ingresos USD
- Al corregir un ingreso en dólares se conserva su tasa original, y se puede escribir su valor en pesos.

## hb32 · tasas
- La tasa de cambio aparece en los movimientos y traslados con dólares.
- Se puede corregir la parte que sale de un traslado.
- Totales alineados en Cuentas.

## hb31 · metas
- Cada cuenta de ahorro se puede asignar a una meta.
