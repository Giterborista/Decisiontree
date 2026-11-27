"""Loopback-only preview. Public deployments must use deployment.wsgi over HTTPS."""
import argparse
import os
from pathlib import Path
import secrets
import sys

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--port', type=int, default=5000)
    args = parser.parse_args()
    os.environ.setdefault('FLASK_SECRET_KEY', secrets.token_hex(32))
    from deployment.wsgi import application
    application.config['SESSION_COOKIE_SECURE'] = False
    print('Local preview only: http://127.0.0.1:' + str(args.port))
    application.run(host='127.0.0.1', port=args.port, debug=False)

if __name__ == '__main__':
    main()
