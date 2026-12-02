FROM node:20-alpine

WORKDIR /app

COPY js/formula-engine.js /app/js/formula-engine.js
COPY server/server.js /app/server/server.js
COPY ruleset.json /app/ruleset.json

RUN mkdir -p /app/data

EXPOSE 3000

CMD ["node", "server/server.js"]
