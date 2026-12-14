#!/bin/bash
# Fast Startup script for Azure App Service
export PORT="${PORT:-8000}"
echo "Starting DMB Performance Dashboard on port $PORT..."
exec gunicorn app:server \
    --workers 1 \
    --threads 8 \
    --worker-class gthread \
    --timeout 180 \
    --graceful-timeout 30 \
    --keep-alive 5 \
    --access-logfile - \
    --error-logfile - \
    --bind "0.0.0.0:${PORT}"
