FROM node:22-alpine
LABEL org.opencontainers.image.source="https://github.com/joshuawowk/xeneon-graph-proxy" \
      org.opencontainers.image.description="Microsoft Graph companion proxy for Xeneon Edge iCUE widgets" \
      org.opencontainers.image.licenses="MIT"
WORKDIR /app
COPY server.mjs .
ENV DATA_DIR=/data PORT=8585
VOLUME /data
EXPOSE 8585
HEALTHCHECK --interval=60s --timeout=5s CMD wget -qO- http://127.0.0.1:8585/healthz || exit 1
CMD ["node", "server.mjs"]
