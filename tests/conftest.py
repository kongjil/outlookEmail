import atexit
import os
import shutil
import sys
import tempfile


ROOT_DIR = os.path.dirname(os.path.dirname(__file__))
if ROOT_DIR not in sys.path:
    sys.path.insert(0, ROOT_DIR)

os.environ.setdefault('SECRET_KEY', 'test-secret-key')
os.environ.setdefault('WERKZEUG_RUN_MAIN', 'false')

if 'DATABASE_PATH' not in os.environ:
    _pytest_db_dir = tempfile.mkdtemp(prefix='outlookEmail-pytest-session-')
    os.environ['DATABASE_PATH'] = os.path.join(_pytest_db_dir, 'test.db')
    atexit.register(lambda: shutil.rmtree(_pytest_db_dir, ignore_errors=True))
