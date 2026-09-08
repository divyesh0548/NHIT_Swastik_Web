# Use Python 3.11 slim image as base
FROM python:3.11-slim

# Set working directory
WORKDIR /app

# Install system dependencies required for psycopg2 and other packages
RUN apt-get update && apt-get install -y \
    gcc \
    postgresql-client \
    libpq-dev \
    && rm -rf /var/lib/apt/lists/*

# Copy requirements file
COPY requirements.txt .

# Install Python dependencies
RUN pip install --no-cache-dir -r requirements.txt

# Copy application files (entire project so all modules are available)
COPY . .

# Create uploads directory
RUN mkdir -p uploads

# Set environment variables
ENV PYTHONUNBUFFERED=1
ENV FLASK_APP=app.py

# Expose port 5000
EXPOSE 5000

# Run the application
CMD ["python", "app.py"]


# docker build -t sharpandtannan/swastik:4 .
# docker push sharpandtannan/swastik:4
# .env is excluded from the image (.dockerignore) — pass it at runtime:
# docker run --name swastik_4 -d -p 5000:5000 --env-file .env sharpandtannan/swastik:4

