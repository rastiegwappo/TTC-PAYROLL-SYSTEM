"""
WSGI entrypoint for production (e.g., PythonAnywhere).

PythonAnywhere expects a module-level variable named `application`.
"""

from app import app as application

