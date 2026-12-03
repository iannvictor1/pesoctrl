#!/bin/sh
# Gera um certificado autoassinado na primeira inicializacao. O celular so
# libera a camera do navegador em HTTPS. O volume preserva o certificado
# entre reconstrucoes, para o aviso ser aceito uma unica vez por aparelho.
set -eu
dir=/etc/nginx/certs
if [ -s "$dir/pesoctrl.crt" ] && [ -s "$dir/pesoctrl.key" ]; then
    exit 0
fi
mkdir -p "$dir"
san="DNS:localhost,IP:127.0.0.1"
for ip in $(echo "${HTTPS_IPS:-}" | tr ',' ' '); do
    san="$san,IP:$ip"
done
openssl req -x509 -newkey rsa:2048 -nodes -days 3650 -subj "/CN=PesoCtrl" \
    -addext "subjectAltName=$san" \
    -keyout "$dir/pesoctrl.key" -out "$dir/pesoctrl.crt"
echo "Certificado HTTPS gerado ($san)."
