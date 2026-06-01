FROM python:3.12-slim

WORKDIR /app

COPY requirements.txt .
RUN pip install --no-cache-dir -r requirements.txt

COPY app.py migrate.py ./

RUN mkdir -p /app/data

ENV PYTHONUNBUFFERED=1

EXPOSE 8000

CMD ["sh", "-c", "python migrate.py && python -c 'from app import init_db, seed_demo; init_db(); seed_demo()' && gunicorn --bind 0.0.0.0:8000 --workers 1 --threads 4 --timeout 60 app:app"]
