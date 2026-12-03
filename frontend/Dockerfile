FROM node:22-bookworm-slim AS build
WORKDIR /app
COPY frontend/package.json frontend/package-lock.json ./
RUN npm ci
COPY frontend/ ./
ENV VITE_API_BASE=""
RUN npm run build

FROM nginx:1.28-alpine
RUN apk add --no-cache openssl
COPY frontend/gerar_certificado.sh /docker-entrypoint.d/15-gerar-certificado.sh
# Remove CRLF caso o checkout no Windows tenha convertido as quebras de linha.
RUN sed -i 's/\r$//' /docker-entrypoint.d/15-gerar-certificado.sh && chmod +x /docker-entrypoint.d/15-gerar-certificado.sh
COPY frontend/nginx.conf /etc/nginx/conf.d/default.conf
COPY --from=build /app/dist /usr/share/nginx/html
EXPOSE 80 443
