#!/bin/sh
# Sobe a API sem privilégio de administrador. O contêiner começa como root só para acertar
# o dono da pasta de arquivos: nas instalações antigas ela foi criada por root.
set -e
PASTA="${LOCAL_STORAGE_PATH:-storage}"

if [ "$(id -u)" != "0" ]; then
    exec "$@"
fi

mkdir -p "$PASTA"
if [ "$(stat -c %U "$PASTA")" != "app" ]; then
    chown -R app:app "$PASTA" 2>/dev/null || true
fi

COMO_APP="setpriv --reuid=app --regid=app --init-groups --no-new-privs"
if $COMO_APP test -w "$PASTA"; then
    export HOME=/home/app
    exec $COMO_APP "$@"
fi

# Pasta montada de um jeito que não deixa trocar o dono: é melhor continuar no ar.
echo "AVISO: sem permissão para trocar o dono de $PASTA; a API vai rodar como root." >&2
exec "$@"
