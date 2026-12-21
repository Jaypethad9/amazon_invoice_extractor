set -eu

# Bind before Django initializes so incoming connections can queue during wake-up.
exec gunicorn portal.render_wsgi:application --bind "0.0.0.0:${PORT:-10000}" --workers 1 --threads 2 --timeout 240
