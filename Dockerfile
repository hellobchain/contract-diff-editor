# syntax=docker/dockerfile:1

FROM node:22-bookworm-slim AS build
WORKDIR /app

COPY package.json package-lock.json ./
RUN npm ci --no-audit --no-fund

COPY . .
RUN npm run build

FROM node:22-bookworm-slim AS runtime
WORKDIR /app

ENV NODE_ENV=production
ENV APP_HOST=0.0.0.0
ENV APP_PORT=80
ENV TASKS_DIR=/app/tasks
ENV DOCS_DIR=/app/docs

# Set WITH_CONVERT=false to skip the local .doc→.docx toolchain (LibreOffice + CJK fonts).
# Do this when a third-party service handles /api/convert, so the image stays small.
ARG WITH_CONVERT=true

COPY package.json package-lock.json ./
RUN npm ci --omit=dev --no-audit --no-fund && npm cache clean --force \
    # The app is pure ESM; @docx-editor.dev/core ships .cjs + .d.ts that are never
    # imported at runtime (its exports map points at .js). Drop them to slim the image.
    && find node_modules/@docx-editor.dev/core/dist -name '*.cjs' -delete \
    && find node_modules/@docx-editor.dev/core/dist -name '*.d.ts' -delete

# LibreOffice headless converts legacy .doc uploads to .docx. fonts-noto-cjk keeps
# Chinese text from turning into tofu during conversion. default-jre-headless provides
# the Java runtime that LibreOffice's javaldx needs for the MS Word 97 filter. soffice's
# first-run profile is redirected to a writable temp dir via -env:UserInstallation
# (set in convert.js), so it never touches a read-only filesystem.
RUN if [ "$WITH_CONVERT" = "true" ]; then \
      sed -i 's@deb.debian.org@mirrors.aliyun.com@g' /etc/apt/sources.list.d/debian.sources 2>/dev/null || \
      sed -i 's@deb.debian.org@mirrors.aliyun.com@g' /etc/apt/sources.list && \
      apt-get update \
      && apt-get install -y --no-install-recommends \
          libreoffice-writer \
          fonts-noto-cjk \
          default-jre-headless \
      && rm -rf /var/lib/apt/lists/* \
      && soffice --version >/dev/null 2>&1; \
    fi

# The API runs the plain-JS sources directly, so both trees ship next to dist/.
COPY src ./src
COPY server ./server
COPY --from=build /app/dist ./dist

RUN mkdir -p /app/tasks /app/docs

EXPOSE 80
HEALTHCHECK --interval=30s --timeout=3s --start-period=10s --retries=3 \
  CMD node -e "fetch('http://127.0.0.1:'+(process.env.APP_PORT||80)+'/healthz').then((r)=>process.exit(r.ok?0:1)).catch(()=>process.exit(1))"

CMD ["node", "server/main.js"]
