#!/bin/sh
# Runs at container start (nginx image /docker-entrypoint.d): HTTPS when a certificate is mounted, otherwise HTTP.
set -eu
cert=/etc/nginx/certs/server.crt
key=/etc/nginx/certs/server.key
if [ -s "$cert" ] && [ -s "$key" ]; then
  cp /etc/nginx/cj-wms/https.conf /etc/nginx/conf.d/default.conf
  echo "cj-wms: HTTPS on (certificate $cert)"
elif [ "${HTTPS_REQUIRED:-false}" = "true" ]; then
  echo "cj-wms: HTTPS_REQUIRED=true but $cert or $key is missing" >&2
  exit 1
else
  cp /etc/nginx/cj-wms/http.conf /etc/nginx/conf.d/default.conf
  echo "cj-wms: no certificate in /etc/nginx/certs, serving plain HTTP"
fi
