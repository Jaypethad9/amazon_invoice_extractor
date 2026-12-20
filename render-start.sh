set -eu

# Keep Django's tables outside the schemas exposed by Supabase's Data API.
python manage.py shell -c 'from django.db import connection; connection.cursor().execute("CREATE SCHEMA IF NOT EXISTS folio")'
python manage.py migrate --noinput
exec gunicorn portal.wsgi:application --bind "0.0.0.0:${PORT:-10000}" --workers 1 --threads 2 --timeout 240
