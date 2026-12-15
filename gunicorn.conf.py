"""Shared Gunicorn configuration for container and buildpack deployments."""

import os


def _positive_integer(name, default):
    try:
        value = int(os.environ.get(name, str(default)))
    except ValueError as error:
        raise RuntimeError(f"{name} must be a positive integer.") from error
    if value < 1:
        raise RuntimeError(f"{name} must be a positive integer.")
    return value


bind = f"0.0.0.0:{os.environ.get('PORT', '10000')}"
worker_class = "gthread"
workers = 1
threads = _positive_integer("SLIDEJOIN_GUNICORN_THREADS", 4)
timeout = _positive_integer("SLIDEJOIN_GUNICORN_TIMEOUT", 300)
graceful_timeout = _positive_integer("SLIDEJOIN_GUNICORN_GRACEFUL_TIMEOUT", 30)
