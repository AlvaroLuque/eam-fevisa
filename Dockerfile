FROM node:20-alpine

# Install build tools for better-sqlite3
RUN apk add --no-cache python3 make g++

WORKDIR /app

COPY package.json package-lock.json* ./
RUN npm install --production && npm cache clean --force

COPY server.js ./
COPY public ./public/

RUN mkdir -p /app/db /app/uploads

EXPOSE 3000

ENV NODE_ENV=production
ENV DB_PATH=/app/db/eam.db

HEALTHCHECK --interval=30s --timeout=3s \
  CMD wget --no-verbose --tries=1 --spider http://localhost:3000/api/dashboard || exit 1

CMD ["node", "server.js"]
