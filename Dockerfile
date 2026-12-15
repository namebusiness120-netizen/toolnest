# ---------- stage 1: install node modules (has compilers, in case a native module must be built) ----------
FROM node:22-bookworm AS deps
WORKDIR /app/server
COPY server/package.json ./
RUN npm install --omit=dev --no-audit --no-fund

# ---------- stage 2: runtime with LibreOffice, qpdf, ghostscript, ffmpeg ----------
FROM node:22-bookworm-slim
ENV DEBIAN_FRONTEND=noninteractive
RUN apt-get update && apt-get install -y --no-install-recommends \
      libreoffice-writer libreoffice-calc libreoffice-impress \
      qpdf ghostscript ffmpeg poppler-utils imagemagick tesseract-ocr tesseract-ocr-eng tesseract-ocr-hin \
      fonts-liberation fonts-dejavu-core fonts-noto-core \
      fonts-crosextra-carlito fonts-crosextra-caladea \
      python3 python3-pip \
      ca-certificates \
    && rm -rf /var/lib/apt/lists/*

WORKDIR /app
COPY --from=deps /app/server/node_modules ./server/node_modules
COPY server/ ./server/
RUN pip3 install --no-cache-dir --break-system-packages -r server/requirements.txt
COPY index.html ./index.html

# SQLite file for the URL shortener lives here. Mount a volume on /data to keep links across deploys.
ENV NODE_ENV=production PORT=3000 DATA_DIR=/data
RUN mkdir -p /data && chown -R node:node /data /app
USER node

EXPOSE 3000
CMD ["node", "server/server.js"]
