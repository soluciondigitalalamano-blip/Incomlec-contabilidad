# Actualización del dashboard de Cartera

Pipeline probado el 29-nov-2026: a partir de los dos Excel del corte 20-nov
reprodujo **exactamente** las 188 facturas y los 25 recibos del dashboard que
estaba publicado (hecho a mano), campo por campo. Las únicas diferencias eran
`nit` y `ciu`, que no vienen en el Excel (ver más abajo).

```bash
mkdir -p /tmp/cartera
cp "Cartera 23 a 27 Noviembre Incomelec.xlsx" /tmp/cartera/incomelec.xlsx
cp "Cartera 23 a 27 Noviembre Suplec.xlsx"    /tmp/cartera/suplec.xlsx

python3 -I herramientas/cartera_generar.py \
    /tmp/cartera/incomelec.xlsx /tmp/cartera/suplec.xlsx /tmp/cartera_salida

python3 -I herramientas/cartera_aplicar.py \
    "CARTERA/index.html" /tmp/cartera_nuevo.html /tmp/cartera_salida \
    --corte 2026-11-27 --semana "semana del 23 al 27 de noviembre"

node herramientas/cartera_validar.js /tmp/cartera_nuevo.html 2026-11-27
#   debe terminar en "Todas las validaciones pasaron"

cp /tmp/cartera_nuevo.html "CARTERA/index.html"
```

El aplicador escribe además `CARTERA/corte.txt` con la fecha del corte. Ese
archivo existe para una sola cosa: **verificar el despliegue**. El `DATA` vive
dentro de un `<script>` y las herramientas que leen la web publicada no ven los
scripts, así que la única manera de comprobar que Cloudflare Pages ya sirve el
corte nuevo es pedir
`https://portal-informes-contabilidad.lidato.site/CARTERA/corte.txt`
con WebFetch y ver la fecha. `curl` no llega a ese dominio desde este entorno.

Desde el 11-dic-2026 hay además un marcador para todo el portal:
`herramientas/marcar_version.sh "<qué se publica>"` reescribe `version.txt` con
un token nuevo. Se ejecuta antes del commit y, tras el push, se pide
`https://portal-informes-contabilidad.lidato.site/version.txt` y se comprueba
que trae ese token. `corte.txt` verifica la fecha del corte; `version.txt`
verifica que Cloudflare ya sirva ESTA publicación, que es lo que no se podía
comprobar en el tablero de Facturación.

Ese es el **único** dominio que se usa para verificar y el único que puede
aparecer en un correo o enlace al cliente. La URL `*.pages.dev` del proyecto
sigue existiendo por dentro, pero no se usa ni se comparte: enlazarla arruina la
entregabilidad del correo, porque los filtros de Microsoft 365 la puntúan como
phishing.

**El dashboard de Cartera no se edita a mano en ninguna parte.** El chip
`Corte … · Semana …` y todo lo demás salen de `DATA.corte` y `DATA.semana`.
Lo único que queda por fuera es el `index.html` de la RAÍZ: en
`window.PORTAL.informes`, el objeto `id: 'cartera'`, con
`actualizado` (fecha y hora REALES de la publicación, `'AAAA-MM-DDTHH:MM-05:00'`)
y `periodo` (el corte como texto, p. ej. `'Corte al 27 de noviembre'`).

## Los dos insumos

El correo llega los viernes desde `paula.duarte@incomelec.com` (a veces desde
`deisy.porras@incomelec.com`), con asunto `Cartera del <rango>` y **dos** adjuntos:

| Adjunto | Empresa que se le asigna |
|---|---|
| `Cartera <rango> Incomelec.xlsx` | `INCOMELEC SAS` |
| `Cartera <rango> Suplec.xlsx` | `INCOMELEC SERVICE GROUP SAS` |

El nombre del archivo cambia de semana a semana (`16 a 20 de Noviembre INCOMELEC`,
`23 a 27 Noviembre Incomelec`): **identifica cuál es cuál por la palabra
Incomelec / Suplec, no por el resto del nombre.** El orden de los adjuntos en el
correo tampoco es fiable. Si los dos archivos se cambian de lugar, el total no
cambia pero la partición por empresa queda al revés: el validador no lo detecta,
así que revísalo antes de correr el generador.

### Las hojas de cada libro (cambiaron en diciembre de 2026)

Hasta el corte 27-nov cada libro traía dos hojas: `Cartera` y `Recibos`. Desde
el corte 4-dic la cartera viene **partida en dos**:

| Hoja | Moneda | A dónde va |
|---|---|---|
| `Cartera Nacional` (antes `Cartera`) | pesos | `DATA.facturas` |
| `Cartera Exterior` (antes `Cartera Inter`) | **dólares** | `DATA.inter`, pestaña Internacional |
| `Recibos` | pesos | `DATA.recibos` |

Las cabeceras de columna son las mismas en las dos hojas de cartera. Los
nombres de las hojas han cambiado de semana a semana y uno viene con espacio al
final (`'Cartera Exterior '` en Suplec), así que el generador busca varios alias
con el nombre normalizado. Si algún viernes aparece otro nombre, se agrega a
`HOJAS_NACIONAL` / `HOJAS_EXTERIOR` en `cartera_generar.py`; no hace falta nada
más. La hoja del exterior es opcional: un libro sin clientes del exterior es
válido y el generador solo lo avisa.

En `Recibos`, los recibos de clientes del exterior se reconocen por la **cuenta
contable `13051001`** (los nacionales van en `13050501`). Vienen en pesos, no en
dólares, y sí suman al recaudo semanal; el generador les pone `ext: true` para
que el dashboard los saque del puente de la cartera nacional y los muestre en
Internacional.

## Trampas del Excel, ya resueltas en el generador

- La hoja `Cartera` trae **filas de subtotal** (`Total <cliente>`) y **filas en
  blanco** entre clientes. Se descartan: una fila cuenta solo si `Nombres` no
  está vacío y no empieza por «total». Si no se descartaran, la cartera saldría
  al doble.
- Las columnas se mapean **por nombre de cabecera**, nunca por posición, y
  normalizando tildes y espacios. Si el día que cambie el formato el generador
  imprime `AVISO: ... faltan columnas`, es acá donde hay que mirar.
- Los seis tramos de vencimiento del Excel van uno a uno al dashboard:
  `1 A 30`→`d1`, `31 A 60`→`d2`, `61 A 90`→`d3`, `91 A 180`→`d91`,
  `181 A 360`→`d181`, `Más De 360`→`d361`. Más `Por Vencer`→`pv`.
  Ojo: el `anterior` de cortes viejos (hechos a mano) usa el esquema antiguo
  `d1..d4`; el generador ya no lo produce, pero `cartera_aplicar.py` lo entiende
  para calcular el histórico.
- **No se colapsan los espacios internos** de nombres de cliente ni de vendedor:
  el dashboard conserva los dobles espacios de la fuente
  (`MARK DE SUTTER  GOMEZ`, `REGENCY SERVICES DE COLOMBIA  S.A.S`). Colapsarlos
  rompe el cruce contra el corte anterior.
- En `Recibos`, el consecutivo (`IdCuentaContableDocumento`) sí se colapsa:
  el Excel trae `RC  - 3918` y el dashboard usa `RC - 3918`.
- En `Recibos`, `Movimiento` viene en **negativo** (es un crédito). El dashboard
  lo quiere positivo: se guarda el valor absoluto.
- `nit` y `ciu` **no vienen en estos archivos**. `cartera_aplicar.py` los hereda
  por nombre de cliente de los cortes anteriores ya publicados, y deja `''` /
  `'Sin dato'` cuando el cliente es nuevo. Es lo que ya decía `DATA.notasCarga`;
  no es un error del pipeline.

## El dashboard es su propia memoria

`cartera_aplicar.py` no necesita el Excel de la semana pasada. Lo que está
publicado hoy pasa a ser el pasado:

- `anterior` ← el `corte` y las `facturas` que estaban publicados.
- `historico` ← se le agrega el agregado del corte que estaba publicado
  (total, corriente, vencida, +90, nº de clientes, nº de facturas vencidas).
- `recaudoAnterior` ← los `recibos` que estaban publicados.

Por eso **el orden importa y una corrida no se repite**: aplicar dos veces el
mismo corte metería el corte actual como su propio anterior. El aplicador se
niega si el corte que le pasas ya es el publicado, o si es anterior a él.

## Qué revisa el validador

Lo que detiene la publicación (`ERROR`, código 1): que el `DATA` siga siendo
JavaScript válido, que el corte sea el esperado, que no falte ningún campo de
las 17 claves de cada factura, que los siete tramos sumen el `Valor Total` de
cada documento, que las empresas estén declaradas en `DATA.empresas`, que los
recibos tengan valor positivo y fecha, que `anterior.corte` sea realmente
anterior, que el histórico no tenga cortes repetidos ni desordenados e incluya
el corte anterior, y que `DATA.semana` no traiga el año (el dashboard ya le
agrega « de 2026»).

Lo que solo avisa (`AVISO`, no detiene): clientes sin NIT o sin ciudad, semanas
sin recibos, tramos negativos, y **cualquier variación de la cartera total
mayor al 50 %** frente al corte anterior.

Ese último aviso ya salta con los datos históricos: entre el corte 6-nov
($1.648 MM) y el 20-nov ($4.889 MM) la cartera total casi se cuadruplica, por un
salto en *Por Vencer* (de $651 MM a $3.866 MM) que viene del propio insumo y que
quedó publicado así en el tablero hecho a mano. No lo "corrijas" en el
dashboard; si el aviso vuelve a aparecer, lo que hay que confirmar es que los
dos Excel traigan el mismo alcance que la semana anterior.
