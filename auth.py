from werkzeug.security import check_password_hash
from db import get_connection

def autenticar(usuario, password):
    conn = get_connection()
    cur = conn.cursor()

    sql = """
    SELECT nId, cUsuario, cPassword, cRol
    FROM cat_usuarios
    WHERE cUsuario = %s AND lActivo = 'Y'
    """
    cur.execute(sql, (usuario,))
    user = cur.fetchone()

    cur.close()
    conn.close()

    if user and check_password_hash(user['cPassword'], password):
        return user

    return None
