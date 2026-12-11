# HTTPS certificate for nginx

Put two files here (they are never committed):

| File | Content |
|---|---|
| `server.crt` | The server certificate in PEM (`-----BEGIN CERTIFICATE-----`). If it was issued by an intermediate CA, append the intermediate after it. |
| `server.key` | Its private key in PEM, without a password. |

Then run `docker compose up -d frontend`. `docker compose logs frontend` shows `cj-wms: HTTPS on` when they are used.
Without them nginx serves plain HTTP. See "HTTPS" in the main README for converting a `.pfx` and for checks.
