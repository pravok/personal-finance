FROM python:3.11-slim

WORKDIR /app

COPY requirements.txt .
RUN pip install --no-cache-dir -r requirements.txt

COPY app.py .
COPY templates/ templates/
COPY static/ static/

# Data files are mounted at runtime — copy defaults so the container
# starts cleanly even without a volume attached.
COPY data.json loans.json paid_status.json ./

EXPOSE 5050

ENV FLASK_ENV=production

CMD ["python", "app.py"]
