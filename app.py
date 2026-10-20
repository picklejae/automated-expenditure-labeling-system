"""Entry point for hosting (Vercel looks for a Flask instance named `app` here).

On Vercel the app runs in hosted mode: nothing is stored on the server, and
each visitor's label memory stays in their own browser. To run the full local
version with its SQLite memory, use `python -m aels` instead.
"""

from aels.app import create_app

app = create_app()
