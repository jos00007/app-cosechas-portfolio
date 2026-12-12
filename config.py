import os

# Clave secreta para sesiones
SECRET_KEY = os.environ.get("SECRET_KEY")

# Configuración de base de datos
DB_CONFIG = {
    'host': os.environ.get("DB_HOST"),
    'user': os.environ.get("DB_USER"),
    'password': os.environ.get("DB_PASS"),
    'database': os.environ.get("DB_NAME"),
    'port': int(os.environ.get("DB_PORT", 3306))
}
