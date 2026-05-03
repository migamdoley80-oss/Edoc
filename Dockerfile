FROM node:20-alpine

WORKDIR /app

# Copy package files
COPY package*.json ./

# Install dependencies
RUN npm ci

# Copy the rest of the application
COPY . .

# Build the application (frontend and backend)
RUN npm run build

# Expose the correct port
ENV PORT=3000
EXPOSE 3000

# Start the application
CMD ["npm", "start"]
