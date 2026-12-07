FROM python:3.13-slim-bookworm
ENV PYTHONUNBUFFERED=1 PYTHONDONTWRITEBYTECODE=1
WORKDIR /app
COPY requirements.txt .
RUN pip install --no-cache-dir -r requirements.txt
COPY export_plugin_images.py .
COPY tests/test_export.py /app/tests/test_export.py
ENTRYPOINT ["python", "-u", "/app/export_plugin_images.py"]
