#!/bin/sh
# Entrypoint for the published web image. Compose sets EDF_DATABASE_URL to
# point at its own PostgreSQL service, so that path is left untouched here.
# A bare `docker run` with no EDF_DATABASE_URL instead gets its own bundled
# PostgreSQL, started below, so the image is usable standalone with no
# external services. The server listens only on a Unix socket under /data
# (no TCP, trust auth) -- unreachable from outside the container either way,
# so this isn't a weaker security story than the SQLite fallback it replaces.
set -eu

if [ -z "${EDF_DATABASE_URL:-}" ]; then
  PATH="$PATH:$(ls -d /usr/lib/postgresql/*/bin 2>/dev/null | head -1)"
  export PATH
  export PGDATA=/data/postgres
  SOCKET_DIR=/data/postgres-run
  mkdir -p "$SOCKET_DIR"
  [ -s "$PGDATA/PG_VERSION" ] || initdb --username=edf --auth=trust --pgdata="$PGDATA" >/dev/null
  pg_ctl --pgdata="$PGDATA" --log=/data/postgres.log \
    --options="-c listen_addresses='' -c unix_socket_directories=$SOCKET_DIR" start
  until pg_isready --host="$SOCKET_DIR" --username=edf >/dev/null 2>&1; do sleep 0.2; done
  createdb --host="$SOCKET_DIR" --username=edf edf 2>/dev/null || true
  export EDF_DATABASE_URL="postgresql+psycopg://edf@/edf?host=$SOCKET_DIR"
fi

# Every step below is deliberately `|| true`-guarded: under `set -e`, letting
# any of them fail (wait included -- it reliably returns non-zero here,
# since the PID was already reaped by the outer `wait` this trap interrupts)
# would abort the script before pg_ctl stop runs, leaving a stale
# postmaster.pid for the next start to warn about even though nothing is
# actually wrong.
cleanup() {
  [ -n "${PGDATA:-}" ] && pg_ctl --pgdata="$PGDATA" stop -m fast >/dev/null 2>&1 || true
}
edf-web --data /data "$@" &
EDF_PID=$!
trap 'kill -TERM "$EDF_PID" 2>/dev/null || true; wait "$EDF_PID" 2>/dev/null || true; cleanup; exit 0' TERM INT
wait "$EDF_PID" || true
cleanup
