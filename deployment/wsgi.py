"""Production WSGI entry point; requires a private persistent secret and HTTPS."""
import os
from pathlib import Path
import sys

release_root = Path(__file__).resolve().parents[1]
secret = os.environ.get('FLASK_SECRET_KEY', '')
if len(secret) < 32 or secret == 'dev-unsafe-key-change-this':
    raise RuntimeError('Set a private FLASK_SECRET_KEY of at least 32 characters before importing the WSGI application.')
sys.path.insert(0, str(release_root / 'WebPage_Codes_and_Docs'))
import app as questionnaire

output_setting = os.environ.get('ELSC_OUTPUT_DIR')
output_directory = Path(output_setting).expanduser() if output_setting else release_root / 'user_outputs'
if not output_directory.is_absolute():
    raise RuntimeError('ELSC_OUTPUT_DIR must be an absolute path when supplied.')
output_directory.mkdir(parents=True, exist_ok=True, mode=0o700)
questionnaire.USER_OUTPUTS_DIR = output_directory
application = questionnaire.app
application.config.update(SECRET_KEY=secret, DEBUG=False, SESSION_COOKIE_SECURE=True)
