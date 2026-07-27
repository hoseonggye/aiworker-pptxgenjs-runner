# Stage 1: Install dependencies
FROM node:20-alpine AS deps

WORKDIR /app
RUN npm config set strict-ssl false
COPY package.json package-lock.json ./
COPY patches/ ./patches/
RUN npm ci --omit=dev

# Stage 2: Runtime
FROM node:20-alpine AS runner

WORKDIR /app

COPY --from=deps /app/node_modules ./node_modules
COPY index.js .

# Create temp directory for PPTX generation
RUN mkdir -p /tmp/pptxgen

EXPOSE 8002

CMD ["node", "index.js"]
