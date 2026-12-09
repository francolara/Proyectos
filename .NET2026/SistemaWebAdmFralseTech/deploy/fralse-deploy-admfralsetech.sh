#!/usr/bin/env bash
# Firma: FRANCO LARA - 05/12/2026 | Despliegue de AdmFralsetech invocado por el comando restringido de FRALSE: imagen versionada, chequeo de salud y reversión automática.
set -Eeuo pipefail
umask 077

tag="${1:-}"
[[ $# -eq 1 && ( "$tag" == main || "$tag" =~ ^[0-9a-f]{40}$ ) ]] || exit 64
readonly image="ghcr.io/francolara/admfralsetech:$tag"
readonly parameters="/srv/fralse/compose/admfralsetech.compose.env"
readonly service="admfralsetech-web"
readonly domain="adm.fralsetech.com"
readonly -a compose=(docker compose --env-file "$parameters" -f /srv/fralse/compose/compose.admfralsetech.yml)

exec 9>/var/lock/fralse-deploy.lock
flock -n 9 || { echo "Ya hay un despliegue en curso." >&2; exit 1; }

[[ "$(grep -c '^ADM_IMAGE=' "$parameters")" == 1 ]]
container="$("${compose[@]}" ps -q "$service")"
previous=""
if [[ -n "$container" ]]; then
    previous="$(docker inspect --format '{{.Image}}' "$container")"
    [[ "$previous" =~ ^sha256:[0-9a-f]{64}$ ]]
fi

health_check() {
    local attempt
    for ((attempt = 1; attempt <= 30; attempt++)); do
        if [[ "$(curl -fsS --max-time 5 -H "Host: $domain" http://127.0.0.1:5260/health/live 2>/dev/null)" == ok ]]; then
            return 0
        fi
        sleep 2
    done
    return 1
}

ADM_IMAGE="$image" "${compose[@]}" config -q
ADM_IMAGE="$image" "${compose[@]}" pull "$service"

next="$(mktemp /srv/fralse/compose/.admfralsetech.compose.XXXXXXXX)"
trap 'rm -f -- "$next"' EXIT
sed "s|^ADM_IMAGE=.*|ADM_IMAGE=$image|" "$parameters" > "$next"
chmod --reference="$parameters" "$next"
chown --reference="$parameters" "$next"

if ADM_IMAGE="$image" "${compose[@]}" up -d --no-deps --pull never "$service" && health_check && mv -T -- "$next" "$parameters"; then
    printf 'Despliegue AdmFralsetech completado con etiqueta %s.\n' "$tag"
    exit 0
fi

echo "Falló el despliegue de AdmFralsetech." >&2
if [[ -z "$previous" ]]; then
    echo "Era el primer despliegue: no hay imagen anterior a la cual volver. Revisa los registros del contenedor." >&2
elif ADM_IMAGE="$previous" "${compose[@]}" up -d --no-deps --pull never "$service" && health_check; then
    echo "AdmFralsetech volvió a la imagen anterior." >&2
else
    echo "La reversión de AdmFralsetech requiere revisión en Contabo." >&2
fi
exit 1
