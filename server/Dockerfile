FROM node:20-alpine

WORKDIR /app

COPY js/formula-engine.js js/parser.js js/xlsx.full.min.js /app/js/
COPY server/server.js /app/server/server.js
COPY server/migrations.js /app/server/migrations.js
COPY server/stats.js /app/server/stats.js
COPY server/migrations /app/server/migrations/
COPY ruleset.json /app/ruleset.json

RUN mkdir -p /app/data

EXPOSE 3000

CMD ["node", "server/server.js"]
