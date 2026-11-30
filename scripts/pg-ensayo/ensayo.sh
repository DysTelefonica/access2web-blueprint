#!/usr/bin/env bash
# Local PostgreSQL rehearsal of the legacy-shaped backends (#1854). Run it from WSL.
#
#   ensayo.sh up       start the container (creates the password file on first use)
#   ensayo.sh status   container state and health
#   ensayo.sh psql     interactive psql inside the container
#   ensayo.sh down     stop the container and keep the data volume
#   ensayo.sh reset    stop it and delete the data volume (rebuilt from the reference copy)
#
# The password lives outside the repository, in the Windows profile of the user, so that the
# Access side (ODBC) and WSL read the same file: %USERPROFILE%\.a2w\pgensayo.env. It is never
# printed. Only resources with the a2w-pgensayo- prefix are touched.
set -euo pipefail

HERE="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
COMPOSE=(docker compose -f "$HERE/compose.yml")

win_profile() {
  local p
  p="$(cmd.exe /c 'echo %USERPROFILE%' 2>/dev/null | tr -d '\r')"
  wslpath -u "$p"
}

SECRET_DIR="${PGENSAYO_SECRET_DIR:-$(win_profile)/.a2w}"
SECRET_FILE="$SECRET_DIR/pgensayo.env"

load_secret() {
  if [[ ! -f "$SECRET_FILE" ]]; then
    mkdir -p "$SECRET_DIR"
    umask 077
    printf 'PGENSAYO_PASSWORD=%s\n' "$(head -c 32 /dev/urandom | base64 | tr -dc 'A-Za-z0-9' | head -c 24)" >"$SECRET_FILE"
    echo "Created the password file $SECRET_FILE (not shown)."
  fi
  # shellcheck disable=SC1090
  set -a; . "$SECRET_FILE"; set +a
}

case "${1:-}" in
  up)
    load_secret
    "${COMPOSE[@]}" up -d --wait
    "${COMPOSE[@]}" ps
    ;;
  status)
    "${COMPOSE[@]}" ps
    ;;
  psql)
    docker exec -it a2w-pgensayo-postgres psql -h 127.0.0.1 -p "${PGENSAYO_PORT:-25432}" -U a2w_ensayo -d a2w_ensayo
    ;;
  down)
    load_secret
    "${COMPOSE[@]}" down
    ;;
  reset)
    load_secret
    "${COMPOSE[@]}" down
    docker volume rm a2w-pgensayo-data
    ;;
  *)
    sed -n '2,12p' "$0"
    exit 2
    ;;
esac
