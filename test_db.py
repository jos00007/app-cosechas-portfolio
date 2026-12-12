from db import get_connection

try:
    conn = get_connection()
    print("Conexión exitosa con Railway MySQL")
    conn.close()
except Exception as e:
    print("Error de conexión:", e)
