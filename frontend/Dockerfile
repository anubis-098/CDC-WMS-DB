FROM node:22-alpine AS build

WORKDIR /app

COPY package*.json ./
RUN npm install

COPY . .
RUN npm run build

FROM nginx:1.27-alpine

COPY nginx/common.conf nginx/http.conf nginx/https.conf /etc/nginx/cj-wms/
COPY nginx/40-choose-tls.sh /docker-entrypoint.d/40-choose-tls.sh
# Strip Windows line endings in case the repo was checked out with CRLF.
RUN sed -i 's/\r$//' /docker-entrypoint.d/40-choose-tls.sh /etc/nginx/cj-wms/*.conf \
 && chmod +x /docker-entrypoint.d/40-choose-tls.sh \
 && cp /etc/nginx/cj-wms/http.conf /etc/nginx/conf.d/default.conf
COPY --from=build /app/dist /usr/share/nginx/html

EXPOSE 80
