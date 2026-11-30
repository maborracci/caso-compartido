# Power BI: cómo sacar los datos del corte

Reporte "Farmapay" en el workspace de Farmapay. Usá Claude in Chrome (el Chrome de la usuaria, con su sesión): primero `tabs_context_mcp` y después una pestaña nueva.

- Analisis Pareto: https://app.powerbi.com/groups/dad96be1-3685-42a9-ac60-c6365b097f01/reports/8c7ef3c0-fa6f-4c49-b740-4b1905130e19/68e391da39746791614a?experience=power-bi&clientSideAuth=0
- Detalle Pareto: no figura en el panel de páginas. Se entra con el botón "Ir al detalle" de Analisis Pareto. No pegues su URL, porque Power BI vuelve a la vista predeterminada y se pierden los filtros.
- Transacciones - Detalle: desde el panel de páginas.
- Los filtros de la columna izquierda (Fecha de Alta, Estado lead) están sincronizados entre Analisis Pareto y Detalle Pareto.

Cosas que rompen la corrida:
- Si aparece "Selección de la cuenta" de Microsoft, elegí aborracci@farmapay.com.ar, que figura como "Conectado". Nunca escribas contraseñas ni códigos: si los pide, pará y avisá.
- Hacer clic en puntos o barras de un gráfico filtra toda la página. Cerrá los desplegables con Escape o con su flecha, no haciendo clic en zonas vacías.
- Chrome puede pedir confirmación para descargar. Si en Descargas queda un .tmp, el archivo suele estar completo: copialo a la carpeta de trabajo con el nombre que corresponda (detalle.xlsx o bruto.xlsx) y abrilo con los scripts. validar_datos.ps1 confirma que esté entero, porque compara la suma con la fila Total y revisa los filtros. Si no se puede abrir o no aparece nada, pedile a la usuaria que confirme la descarga; en una corrida sin nadie, andá al paso de error.

## 1. Fecha de los datos
Leé "Datos actualizados el D/M/AA" en la barra superior. El corte (C) es esa fecha menos un día.

## 2. Analisis Pareto: criterio y serie de Sin trx
- "Estado lead": marcá Activa, Aprobado Datos Complementarios, Aprobado Datos Rendimiento, Cliente aprobado, Cuenta Aprobada y Envío Datos Rendimiento. Dejá afuera "En onboarding", "Pre leads y MQL" y "(En blanco)".
- "Fecha de Alta", cuadro "Fecha de inicio": triple clic, escribí 15/10/2024, Tab y Escape.
- Anotá la tarjeta "# cuentas con trx". Va al chequeo de inconsistencias.
- En "Grupo Pareto" (debajo de los gráficos) elegí solo "Sin trx".
- En "Evolutivo transacciones" usá "Más opciones" (…), después "Mostrar como tabla". Leé las transacciones por mes del año de C, bajando con la rueda dentro de la tabla. El mes de C queda como parcial.
- Volvé con "Volver al informe" y sacá el filtro de Grupo Pareto.

## 3. Detalle Pareto: exportación por farmacia
- Entrá con "Ir al detalle". El total de "Cant. farmacias" tiene que ser parecido a la tarjeta del paso 2.
- En "atributos tabla" marcá además "numero cuenta", "Cuenta" y "cuit" (quedan provincia y Grupo Pareto).
- En "metricas tabla" marcá además "Q Total", "$ Total" y "Ticket promedio".
- Pasá el mouse sobre la tabla. Usá "Más opciones" (…), después "Exportar datos", "Datos con diseño actual" y "Exportar".
- Copiá el data*.xlsx nuevo de %USERPROFILE%\Downloads a la carpeta de trabajo como detalle.xlsx.

## 4. Transacciones - Detalle: importe bruto para el ticket
El "$ Total" del Pareto es importe neto (cobros menos pagos a droguerías), así que no sirve para el ticket. Esta exportación trae el importe bruto.
- "Fecha de transacción": desde el 30/11 es una lista de fechas, no un rango, y por defecto muestra solo 2026. Marcá "Seleccionar todo" y después sacá "(En blanco)" con Ctrl+clic, así quedan todas las fechas con dato, como en el Pareto. Si vuelve a ser un rango: fin = C (triple clic, escribir, Enter, Escape) e inicio = 16/03/2023 (triple clic, escribir, Tab, Escape).
- "Medio de pago": usá el desplegable, no los botones grandes. Marcá Crédito, Débito y QR, sin Transferencia.
- "Impacto de pago": viene en "positivo (+)". Marcá también "negativo (-)".
- "Estado lead": los seis estados aprobados.
- "Atributos filas": desmarcá Año y Mes y marcá Cuenta y cuit, con Ctrl+clic.
- "Seleccionar métricas": dejá solo Q Total y $ Total.
- Clic derecho sobre una celda de la matriz, después "Expandir al siguiente nivel", para que aparezca el cuit.
- Para exportar, hacé clic derecho en una celda y elegí "Mostrar como tabla". Arriba a la derecha, el último ícono "…" (no "Cambiar al diseño horizontal") lleva a "Exportar datos", "Datos con diseño actual" y "Exportar".
- Copiá el archivo como bruto.xlsx y volvé con "Volver al informe".

## 5. Dejar Power BI como estaba
Hacé clic en "Restablecer valores predeterminados" y después en "Restablecer". Cerrá la pestaña. Hacelo siempre, también si la corrida falló a mitad de camino.
