FROM caddy:2-alpine

COPY caddyfile /etc/caddy/Caddyfile

EXPOSE 80 443

# Linux: map host.docker.internal (needed if reverse_proxy targets the host on :5000):
# docker run -d --name caddy -p 80:80 -p 443:443 \
#   --add-host=host.docker.internal:host-gateway \
#   <your-image>
# Or: docker compose up -d (see docker-compose.yml)


# docker run -d --name caddy -p 80:80 -p 443:443 --network host sharpandtannan/oe:caddy