FROM python:3.10-slim

WORKDIR /app

# Отключаем буферизацию логов Python для корректного вывода в docker logs
ENV PYTHONUNBUFFERED=1

RUN pip install --no-cache-dir fastapi uvicorn python-multipart


COPY main.py .

EXPOSE 8000

# Правильный запуск FastAPI через Uvicorn с привязкой к адресу 0.0.0.0
CMD ["uvicorn", "main:app", "--host", "0.0.0.0", "--port", "8000"]
