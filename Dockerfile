FROM node:20-slim
WORKDIR /workspace
COPY package*.json ./
RUN npm install --production
COPY . .
EXPOSE 3000
CMD ["node", "server.js"]