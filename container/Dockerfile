ARG NODE_IMAGE
FROM ${NODE_IMAGE}

WORKDIR /app
ENV NODE_ENV=production \
    POC_HOST=0.0.0.0 \
    POC_PORT=18084 \
    POC_DATA_DIR=/data
RUN mkdir -p /data && chown 1026:100 /data
COPY --chown=1026:100 bundle/ /app/
USER 1026:100
EXPOSE 18084
HEALTHCHECK --interval=30s --timeout=5s --start-period=30s --retries=3 CMD ["node", "-e", "fetch('http://127.0.0.1:18084/poc/health').then(r=>{if(!r.ok)process.exit(1)}).catch(()=>process.exit(1))"]
CMD ["node", "dist/server/main.js"]
