# Use a standard Python image (avoiding slim for better compatibility with LibreOffice)
FROM python:3.10

# Prevent Python from writing pyc files and enable unbuffered logging
ENV PYTHONDONTWRITEBYTECODE=1
ENV PYTHONUNBUFFERED=1

# Install system dependencies
# We use default-jre which is more stable across different Debian versions
RUN apt-get update && apt-get install -y \
    libreoffice-writer \
    libreoffice-java-common \
    default-jre \
    fonts-liberation \
    && rm -rf /var/lib/apt/lists/*

WORKDIR /app

# Install Python dependencies
COPY requirements.txt .
RUN pip install --no-cache-dir -r requirements.txt

# Copy project files
COPY . .

# Expose port
EXPOSE 10000

# Start command
CMD ["uvicorn", "main:app", "--host", "0.0.0.0", "--port", "10000"]