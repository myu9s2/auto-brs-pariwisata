"""
Main runner for BPS Automated Statistical Report System.
Starts the FastAPI server with web dashboard and API endpoints.
"""

import uvicorn
import os
import sys

import sys

# Ensure UTF-8 output on Windows consoles
if sys.stdout and hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")
if sys.stderr and hasattr(sys.stderr, "reconfigure"):
    sys.stderr.reconfigure(encoding="utf-8")

# Ensure project root is in sys.path
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

if __name__ == "__main__":
    port = int(os.environ.get("PORT", 8000))
    host = os.environ.get("HOST", "127.0.0.1")
    print("===========================================================")
    print(" BPS Automated Statistical Report System is starting...")
    print(f" Web Dashboard URL : http://{host}:{port}")
    print(f" API Documentation : http://{host}:{port}/docs")
    print("===========================================================")
    uvicorn.run("app.api.server:app", host=host, port=port, reload=False)
