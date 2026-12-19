FROM node:22-alpine
WORKDIR /app
COPY package.json ./
COPY bin ./bin
RUN chmod +x bin/python-excel-automation-mcp.js
ENTRYPOINT ["node", "/app/bin/python-excel-automation-mcp.js"]
