# Actualización del dashboard de Facturación semanal

Pipeline probado el 25-nov-2026 contra el Excel del corte 20-nov: reprodujo
exactamente los 11 meses del dashboard hecho a mano.

```bash
mkdir -p /tmp/ventas && cp "Informe de Ventas.xlsx" /tmp/ventas/
python3 -I herramientas/generar_datos.py /tmp/ventas/Informe\ de\ Ventas.xlsx /tmp/salida
python3 -I herramientas/aplicar_datos.py "FACTURACION SEMANAL/index.html" /tmp/nuevo.html /tmp/salida
node herramientas/validar.js /tmp/nuevo.html     # debe terminar en "Todas las validaciones pasaron"
cp /tmp/nuevo.html "FACTURACION SEMANAL/index.html"
```

Después hay que actualizar a mano, en el `index.html` de la raíz:
el chip `Corte: <día> de <mes>`, la línea del `<footer class="note">` del dashboard,
y en `window.PORTAL.informes` el objeto `id: 'facturacion'` con
`actualizado` (momento de la publicación) y `periodo` (`'Corte al <día> de <mes>'`).

## Trampas del Excel, ya resueltas en el generador

- Algunas hojas traen una **columna vacía al inicio** (las de enero) y otras una
  **columna extra `Sucursal`** (Octubre Incomelec). Por eso las columnas se mapean
  **por nombre de cabecera**, nunca por posición. Si se rompe algo, mirar primero aquí.
- Los nombres de hoja son inconsistentes: `Febrero Incomlec`, `Marzo Suplec ` (con
  espacio final), `Mayo Incomelec `. El mes en curso va en `Incomelc` / `Suplec`, sin mes.
- **El mes recien abierto puede no traer columna `Total <Mes>`** y escribir la cabecera
  de semana como texto (`Semana 1`) en vez del numero `1`. Pasa en diciembre-2026. El
  generador acepta ambas formas y, si no hay columna `Total <Mes>`, suma las semanas
  del mes (imprime un AVISO). No es un error: el total cuadra igual contra `Total 2026`.
- **El nombre de Incomelec esta escrito de tres formas** segun la hoja: `Incomelec`,
  `Incomlec` e `Incomelc`. Cuando el mes en curso pasa a nombrarse (`Incomelc noviembre`)
  la variante llega a la busqueda por mes, no solo al respaldo del mes en curso. Por eso
  se detecta con `INCOM` sin `SUPLEC`, no con la lista de variantes.
- `monthlyData` y `weeklyData` salen de la hoja `ACUMULADO`; los clientes y las
  facturas, de las hojas por mes. No se mezclan.
- Las semanas finales en cero se recortan (el mes en curso trae semanas futuras vacías).
- `clientData` lleva además la clave `Acumulado` con la suma de todos los meses.

## Criterio de Intercompany (decidido, no cambiar)

Intercompany **siempre suma**: el total de cada mes es Suplec + Incomelec + Intercompany,
en los doce meses. Es el criterio de la columna *Total 2026* de la hoja `ACUMULADO` y da
un total anual de $30.269.270.998.

Ojo: la fila *Total Facturado* de esa misma hoja **no** suma Intercompany de enero a junio
(sí de julio en adelante), así que no cuadra con el dashboard en esos meses. La diferencia
es $922.681.132 en el año. Es una inconsistencia del Excel, no del dashboard: no "corregir"
el dashboard para que coincida con esa fila.
