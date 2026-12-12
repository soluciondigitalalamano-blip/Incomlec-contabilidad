#!/usr/bin/env bash
# Escribe version.txt con un token nuevo, para poder verificar el despliegue
# desde fuera. Se ejecuta ANTES del commit, en cada publicación.
#
#   bash herramientas/marcar_version.sh "Cartera corte 2026-12-18"
#
# Imprime el token. Después del push, pide
#   https://portal-informes-contabilidad.lidato.site/version.txt
# con WebFetch y comprueba que trae ESE token: es la prueba de que Cloudflare
# ya sirve la versión nueva. El contenido de los tableros vive dentro de
# <script>, que WebFetch no lee, así que es la única verificación posible.
set -euo pipefail
cd "$(dirname "$0")/.."
QUE="${1:-publicación}"
TOKEN="$(date -u +%Y%m%dT%H%M%SZ)-$(head -c4 /dev/urandom | od -An -tx1 | tr -d ' \n')"
cat > version.txt <<EOF
marcador de despliegue del portal de informes
token: $TOKEN
publicado: $(TZ=America/Bogota date '+%Y-%m-%d %H:%M') (hora de Bogota)
cambio: $QUE

Para que sirve: el contenido de los tableros vive dentro de etiquetas <script>,
que las herramientas que leen la web publicada no ven. Este archivo es texto
plano, asi que pedir
https://portal-informes-contabilidad.lidato.site/version.txt
y comparar el token con el de este archivo en el repositorio es la unica forma
de comprobar desde fuera que Cloudflare Pages ya esta sirviendo la version
actual. Lo escribe herramientas/marcar_version.sh en cada publicacion.
CARTERA/corte.txt sigue existiendo y verifica, ademas, la fecha del corte.
EOF
echo "$TOKEN"
