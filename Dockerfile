FROM python:3.12-slim
ENV PYTHONDONTWRITEBYTECODE=1 PYTHONUNBUFFERED=1 OMP_THREAD_LIMIT=1
WORKDIR /app
COPY requirements*.txt setup_ocr.py ./
RUN pip install --no-cache-dir -r requirements-deploy.txt && python setup_ocr.py
COPY invoices/ invoices/
COPY portal/ portal/
COPY manage.py ./
ENV DJANGO_SETTINGS_MODULE=portal.deployment
RUN DJANGO_SECRET_KEY=build-only DJANGO_ALLOWED_HOSTS=localhost python manage.py collectstatic --noinput \
    && useradd --system --uid 10001 folio && mkdir /data && chown folio /data
USER folio
VOLUME /data
EXPOSE 8000
CMD ["sh", "-c", "python manage.py migrate --noinput && exec gunicorn portal.wsgi:application --bind 0.0.0.0:${PORT:-8000} --workers 1 --threads 3 --timeout 240"]
