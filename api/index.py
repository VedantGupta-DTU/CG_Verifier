"""Vercel entrypoint: re-exports the Flask app for @vercel/python's WSGI detection."""
from app import app  # noqa: F401
