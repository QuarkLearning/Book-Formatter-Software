# Use standard Python 3.10
FROM python:3.10

# Set environment variables
ENV PYTHONDONTWRITEBYTECODE=1
ENV PYTHONUNBUFFERED=1
# Force LibreOffice to use a temporary user profile to prevent lock-file errors
ENV HOME=/tmp 

# Install system dependencies
RUN apt-get update && apt-get install -y \
    libreoffice-writer \
    libreoffice-java-common \
    default-jre \
    fonts-liberation \
    # Adding common fonts ensures the .doc export maintains layout integrity
    ttf-mscorefonts-installer \ 
    && rm -rf /var/lib/apt/lists/*

# Set work directory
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