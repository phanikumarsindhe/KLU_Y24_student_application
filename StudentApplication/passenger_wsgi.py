import os
import sys
from pathlib import Path


APP_DIRECTORY = Path(__file__).resolve().parent

if not os.environ.get("SECRET_KEY"):
    raise RuntimeError("Set SECRET_KEY in the PythonAnywhere WSGI configuration.")
if os.environ.get("COOKIE_SECURE", "").lower() != "true":
    raise RuntimeError("Set COOKIE_SECURE=true to require secure session cookies.")

sys.path.insert(0, str(APP_DIRECTORY))

from app import app as application
