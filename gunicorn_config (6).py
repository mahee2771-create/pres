# Gunicorn configuration
import os

# Timeout for worker (must be longer than generation time)
timeout = int(os.getenv("GUNICORN_TIMEOUT", "120"))

# Number of worker processes
workers = int(os.getenv("WEB_CONCURRENCY", "1"))

# Bind address
bind = f"0.0.0.0:{os.getenv('PORT', '10000')}"

# Logging
accesslog = "-"
errorlog = "-"
loglevel = "info"

# Graceful timeout
graceful_timeout = 30

# Keep alive
keepalive = 5
