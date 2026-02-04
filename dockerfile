# Use an official Python runtime as a parent image
FROM python:3.10-slim

# Set environment variables to prevent Python from writing pyc files to disc
ENV PYTHONDONTWRITEBYTECODE=1
ENV PYTHONUNBUFFERED=1

# Install system dependencies
# 1. libreoffice: Essential for converting .doc to .docx
# 2. openjdk-17-jre-headless: Java is required for LibreOffice to run
# 3. fonts-liberation: Basic fonts to prevent rendering errors
RUN apt-get update && apt-get install -y \
    libreoffice \
    openjdk-17-jre-headless \
    fonts-liberation \
    && rm -rf /var/lib/apt/lists/*

# Set the working directory in the container
WORKDIR /app

# Copy the dependencies file to the working directory
COPY requirements.txt .

# Install Python dependencies
RUN pip install --no-cache-dir -r requirements.txt

# Copy the rest of the application code
COPY . .

# Expose the port that the app runs on (Render defaults to 10000)
EXPOSE 10000

# Command to run the application
CMD ["uvicorn", "main:app", "--host", "0.0.0.0", "--port", "10000"]