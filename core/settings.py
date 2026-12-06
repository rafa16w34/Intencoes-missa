"""
Django settings for core project.
Compatível com Django 4.2 LTS e Python 3.8+ (Windows 7 e Linux).
"""

import os
import secrets
from pathlib import Path

# Build paths inside the project like this: BASE_DIR / 'subdir'.
BASE_DIR = Path(__file__).resolve().parent.parent


def _carregar_ou_gerar_secret_key(base_dir):
    """
    Carrega a SECRET_KEY da variável de ambiente DJANGO_SECRET_KEY ou de um
    arquivo local '.secret_key'. Caso não exista, gera uma chave forte nova.
    """
    env_key = os.environ.get('DJANGO_SECRET_KEY', '').strip()
    if env_key:
        return env_key

    secret_file = Path(base_dir) / '.secret_key'
    if secret_file.exists():
        conteudo = secret_file.read_text(encoding='utf-8').strip()
        if conteudo:
            return conteudo

    nova_chave = secrets.token_urlsafe(50)
    secret_file.write_text(nova_chave, encoding='utf-8')
    try:
        os.chmod(secret_file, 0o600)
    except OSError:
        pass
    return nova_chave


SECRET_KEY = _carregar_ou_gerar_secret_key(BASE_DIR)

# Padrão seguro: DEBUG=False; para desenvolvimento local, defina DJANGO_DEBUG=1
DEBUG = os.environ.get('DJANGO_DEBUG', '0').strip().lower() in ('1', 'true', 'yes', 'on')

# Padrão restrito ao computador local (127.0.0.1 / localhost)
_hosts_env = os.environ.get('DJANGO_ALLOWED_HOSTS', '').strip()
if _hosts_env:
    ALLOWED_HOSTS = [h.strip() for h in _hosts_env.split(',') if h.strip()]
else:
    ALLOWED_HOSTS = ['127.0.0.1', 'localhost']


# Application definition

INSTALLED_APPS = [
    'django.contrib.admin',
    'django.contrib.auth',
    'django.contrib.contenttypes',
    'django.contrib.sessions',
    'django.contrib.messages',
    'django.contrib.staticfiles',

    'intencoes',
]

MIDDLEWARE = [
    'django.middleware.security.SecurityMiddleware',
    'whitenoise.middleware.WhiteNoiseMiddleware',
    'django.contrib.sessions.middleware.SessionMiddleware',
    'django.middleware.common.CommonMiddleware',
    'django.middleware.csrf.CsrfViewMiddleware',
    'django.contrib.auth.middleware.AuthenticationMiddleware',
    'intencoes.middleware.LoginObrigatorioMiddleware',
    'django.contrib.messages.middleware.MessageMiddleware',
    'django.middleware.clickjacking.XFrameOptionsMiddleware',
]

ROOT_URLCONF = 'core.urls'

TEMPLATES = [
    {
        'BACKEND': 'django.template.backends.django.DjangoTemplates',
        'DIRS': [BASE_DIR / 'templates'],
        'APP_DIRS': True,
        'OPTIONS': {
            'context_processors': [
                'django.template.context_processors.request',
                'django.contrib.auth.context_processors.auth',
                'django.contrib.messages.context_processors.messages',
                'intencoes.context_processors.database_context',
            ],
        },
    },
]

WSGI_APPLICATION = 'core.wsgi.application'


# Database
# Seleção dinâmica do banco via variável de ambiente DJANGO_DB (padrão: db.sqlite3)

DB_FILENAME = os.environ.get('DJANGO_DB', 'db.sqlite3')

DATABASES = {
    'default': {
        'ENGINE': 'django.db.backends.sqlite3',
        'NAME': BASE_DIR / DB_FILENAME,
        'OPTIONS': {
            'timeout': 15,
        },
    }
}

DEFAULT_AUTO_FIELD = 'django.db.models.BigAutoField'


# Backups locais do SQLite

BACKUP_DIR = Path(os.environ.get('DJANGO_BACKUP_DIR', str(BASE_DIR / 'backups')))
BACKUP_RETENTION_COUNT = int(os.environ.get('DJANGO_BACKUP_RETENTION', '30'))


# Password validation

AUTH_PASSWORD_VALIDATORS = [
    {
        'NAME': 'django.contrib.auth.password_validation.UserAttributeSimilarityValidator',
    },
    {
        'NAME': 'django.contrib.auth.password_validation.MinimumLengthValidator',
    },
    {
        'NAME': 'django.contrib.auth.password_validation.CommonPasswordValidator',
    },
    {
        'NAME': 'django.contrib.auth.password_validation.NumericPasswordValidator',
    },
]


# Segurança de sessão e cabeçalhos HTTP locais

SESSION_EXPIRE_AT_BROWSER_CLOSE = True
SESSION_COOKIE_AGE = 1800  # 30 minutos de inatividade
SESSION_SAVE_EVERY_REQUEST = True
SESSION_COOKIE_HTTPONLY = True
SESSION_COOKIE_SAMESITE = 'Lax'
CSRF_COOKIE_SAMESITE = 'Lax'
X_FRAME_OPTIONS = 'DENY'
SECURE_CONTENT_TYPE_NOSNIFF = True


# Internationalization

LANGUAGE_CODE = 'pt-br'

TIME_ZONE = 'America/Sao_Paulo'

USE_I18N = True

USE_TZ = True


# Static files (CSS, JavaScript, Images) - servidos localmente via WhiteNoise

STATIC_URL = '/static/'
STATICFILES_DIRS = [
    BASE_DIR / 'static',
]
STATIC_ROOT = BASE_DIR / 'staticfiles'
STATIC_ROOT.mkdir(parents=True, exist_ok=True)
WHITENOISE_USE_FINDERS = True

# Rotas de Autenticação Local
LOGIN_URL = '/entrar/'
LOGIN_REDIRECT_URL = '/'
LOGOUT_REDIRECT_URL = '/entrar/'
