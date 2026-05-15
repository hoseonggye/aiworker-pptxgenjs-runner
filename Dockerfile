# Stage 1: Install dependencies
FROM node:20-alpine AS deps

WORKDIR /app
RUN npm config set strict-ssl false
COPY package.json package-lock.json ./
RUN npm ci --omit=dev

# Stage 2: Runtime
FROM node:20-alpine AS runner

WORKDIR /app

COPY --from=deps /app/node_modules ./node_modules
COPY index.js .

# Create temp directory for PPTX generation
RUN mkdir -p /tmp/pptxgen

# Runtime env vars
ENV PORT=8002
# Required for /render endpoint — URL of aiworker-pptx-converter
# ENV CONVERTER_URL=http://pptx-converter:8001

EXPOSE 8002

CMD ["node", "index.js"]
