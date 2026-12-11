FROM node:20-slim

RUN apt-get update && apt-get install -y --no-install-recommends \
    python3 \
    make \
    g++ \
    && rm -rf /var/lib/apt/lists/*

WORKDIR /app

COPY package.json ./
RUN npm install --production

COPY server.js ./
COPY public ./public
RUN mkdir -p data

EXPOSE 3000
ENV PORT=3000
ENV DATABASE_URL=/data/crm.sqlite

CMD ["node", "server.js"]
