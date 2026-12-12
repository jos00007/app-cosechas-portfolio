from flask import Flask, render_template, request, redirect, session, url_for, jsonify, flash, abort, send_file
from db import get_connection
from auth import autenticar
from datetime import date, datetime, timedelta
import requests
from pymysql.err import IntegrityError
import time
import re
from decimal import Decimal
import pandas as pd
from io import BytesIO
from werkzeug.security import generate_password_hash
import os

app = Flask(__name__)
app.secret_key = os.environ["SECRET_KEY"]
app.config['SESSION_PERMANENT'] = False

BACK_BY_ENDPOINT = {
    "cortes": "inicio",
    "cortes_diario": "cortes",
    "nuevo_corte": "cortes",
    "editar_corte": "cortes_diario",
    "editar_cliente": "clientes",
    "nuevo_cliente": "clientes",
    "editar_huerta": "huertas",
    "nueva_huerta": "huertas",
    "editar_cuadrillas": "cuadrillas",
    "nueva_cuadrillas": "cuadrillas",
    "editar_productos": "productos",
    "nuevo_productos": "productos",
    "nueva_venta": "ventas",
    "editar_venta": "ventas",
    "facturar": "ventas",
    "nueva_merma": "mermas",
    "editar_merma": "mermas",
    "huerta_detalle": "reportes",
    "barras": "reportes",
}

def num(v):
    return float(v) if v not in (None, "", " ") else 0

def get_back_url():
    endpoint = request.endpoint

    # Caso especial: editar_corte necesita fecha
    if endpoint == "editar_corte":
        fecha = request.args.get("fecha")
        if fecha:
            return url_for("cortes_diario", fecha=fecha)
        # fallback seguro
        return url_for("cortes")

    if endpoint in BACK_BY_ENDPOINT:
        return url_for(BACK_BY_ENDPOINT[endpoint])

    return url_for("inicio")

#---------------------FUNCIONES AUXILIARES, API'S---------------------#
@app.route("/api/reportes/exportar-excel", methods=["POST"])
def exportar_excel():
    payload = request.json

    datos = payload.get("datos", [])
    titulo = payload.get("titulo", "reporte")
    imagen_base64 = payload.get("imagen")

    df = pd.DataFrame(datos)

    ordenes_por_reporte = {
        "Raya por Cuadrilla": ["cuadrilla", "campo", "rendimiento", "basura"],
        "Rejas por Campo": ["huerta", "campo", "basura", "rendimiento"],
        "Rejas por Huerta": ["huerta", "primera", "segunda", "tercera", "deforme", "maduro"],
        "Kilos por Huerta": ["huerta", "primera", "segunda", "tercera", "deforme", "maduro"],
        "Importes por Huerta": ["huerta", "MXN", "USD"],
        "Ventas por Huerta": ["huerta", "venta", "merma"],
        "Rejas por Cuadrilla": ["cuadrilla", "primera", "segunda", "tercera", "deforme", "maduro"],
        "Kilos por Empacadora": ["empacadora", "primera", "segunda", "tercera", "deforme", "maduro"],
        "Ventas por Empacadora": ["cliente", "MXN", "USD"],
        "Kilos por Cliente": ["cliente", "primera", "segunda", "tercera", "deforme", "maduro"],
        "Ventas por Cliente": ["cliente", "MXN", "USD"],
    }

    orden_deseado = ordenes_por_reporte.get(titulo)

    if orden_deseado:
        columnas_presentes = [col for col in orden_deseado if col in df.columns]
        df = df[columnas_presentes]

    # agregar fila de totales
    if not df.empty:
        totales = ["TOTAL"]  # primera columna como texto
        for col in df.columns[1:]:
            totales.append(df[col].sum())
        df.loc[len(df)] = totales

    output = BytesIO()
    with pd.ExcelWriter(output, engine="xlsxwriter") as writer:
        df.to_excel(writer, index=False, sheet_name="Datos")

        workbook  = writer.book
        worksheet = writer.sheets["Datos"]

        # 👉 insertar imagen si viene
        if imagen_base64:
            import base64

            image_data = imagen_base64.split(",")[1]
            image_bytes = base64.b64decode(image_data)

            image_stream = BytesIO(image_bytes)

            worksheet.insert_image(
                "H2",                  # posición
                "grafica.png",
                {"image_data": image_stream, "x_scale": 0.7, "y_scale": 0.7}
            )

    output.seek(0)

    return send_file(
        output,
        as_attachment=True,
        download_name=f"{titulo}.xlsx",
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )

def actualizar_dolar_historico():
    API_URL = "https://api.frankfurter.app/"
    conn = get_connection()
    cur = conn.cursor()

    # Última fecha registrada
    cur.execute("SELECT MAX(dFecha) AS ultima FROM cat_dolar")
    row = cur.fetchone()
    ultima = row["ultima"]

    if not ultima:
        ultima = date(2026, 1, 1)  # o tu fecha inicial real

    hoy = date.today()

    d = ultima + timedelta(days=1)
    while d <= hoy:
        try:
            url = f"{API_URL}{d}?from=USD&to=MXN"
            r = requests.get(url, timeout=5)
            data = r.json()

            if "rates" in data and "MXN" in data["rates"]:
                valor = data["rates"]["MXN"]

                cur.execute("""
                    INSERT INTO cat_dolar (dFecha, nValor)
                    VALUES (%s, %s)
                """, (d, valor))

        except requests.exceptions.RequestException as e:
            time.sleep(2)   # pausa antes de continuar

        d += timedelta(days=1)

    conn.commit()
    cur.close()
    conn.close()

@app.route('/api/categorias') # Obtener categorías según producto y cliente
def api_categorias():
    producto = request.args.get('producto')
    cliente  = request.args.get('cliente')

    try:
        conn = get_connection()
        cur = conn.cursor()

        cur.execute("""
            SELECT nId, cDescripcion, nPeso_reja
            FROM cat_productos
            WHERE cTipo_producto = %s
              AND nClienteid = %s
        """, (producto, cliente))

        rows = cur.fetchall()
        return jsonify(rows)

    except Exception as e:
        return jsonify({"error": str(e)}), 500

    finally:
        try:
            cur.close()
            conn.close()
        except:
            pass

@app.route('/api/categorias/merma') # Obtener categorías de mermas
def api_categorias_merma():
    producto = request.args.get('producto')

    try:
        conn = get_connection()
        cur = conn.cursor()

        cur.execute("""
            SELECT nId, cDescripcion, nPeso_reja
            FROM cat_productos
            WHERE cTipo_producto = %s
              AND cClasificacion = 'Mermas'
        """, (producto, ))

        rows = cur.fetchall()
        return jsonify(rows)

    except Exception as e:
        return jsonify({"error": str(e)}), 500

    finally:
        try:
            cur.close()
            conn.close()
        except:
            pass

@app.route('/api/cortes') # Obtener cortes según producto, huerta y fecha
def api_cortes():
    producto = request.args.get('producto')      # mango | rambutan
    huerta   = request.args.get('huerta')        # cHuerta
    fecha    = request.args.get('fecha')         # fecha_venta (YYYY-MM-DD)

    year = fecha[:4]   # Tomamos el año de la fecha de venta

    # Tabla dinámica según producto
    tabla = f"rep_kilos_{producto.lower()}"

    try:
        conn = get_connection()
        cur = conn.cursor()

        sql = f"""
            SELECT dFecha, rm.cHuerta, kilos_restantes
            FROM {tabla} as rm
            LEFT JOIN cat_huertas AS ch ON ch.cHuerta=rm.cHuerta
            WHERE kilos_restantes > 0
              AND dFecha >= %s AND dFecha <=%s
              AND ch.nId = %s
            ORDER BY dFecha ASC
        """

        cur.execute(sql, (f"{year}-01-01", f"{year}-12-31", huerta))
        rows = cur.fetchall()

        result = []
        for r in rows:
            result.append({
                "dFecha": str(r["dFecha"]),
                "cHuerta": r["cHuerta"],
                "kilos_restantes": float(r["kilos_restantes"])
            })
        
        return jsonify(result)

    except Exception as e:
        return jsonify({"error": str(e)}), 500

    finally:
        try:
            cur.close()
            conn.close()
        except:
            pass

@app.route('/api/cortes/edicion')
def api_cortes_edicion():
    clientes = session.get("cliente")
    if not clientes:
        return jsonify({"error": "Tipo de cliente no definido"}), 400

    producto = request.args.get('producto')
    huerta   = request.args.get('huerta')
    fecha    = request.args.get('fecha')
    venta_id = int(request.args.get('venta'))  # 👈 ID DE LA VENTA

    year = fecha[:4]
    tabla_rep = f"rep_kilos_{producto.lower()}"
    tabla_mov = f"mov_{clientes.lower()}_det"

    conn = get_connection()
    cur = conn.cursor()

    sql = f"""
        SELECT
            dFecha,
            SUM(kilos) AS kilos_base
        FROM (
            -- Inventario real
            SELECT
                dFecha,
                kilos_restantes AS kilos
            FROM rep_kilos_{producto.lower()} rk
            LEFT JOIN cat_huertas ch ON rk.cHuerta = ch.cHuerta
            WHERE ch.nId = %s
            AND dFecha >= %s AND dFecha <=%s

            UNION ALL

            -- Kilos usados en esta venta
            SELECT
                dFechacorte AS dFecha,
                nkilos AS kilos
            FROM mov_{clientes.lower()}_det
            WHERE nventa_Id = %s
            AND nHuerta = %s
        ) t
        GROUP BY dFecha
        ORDER BY dFecha;
    """

    cur.execute(sql, (
        huerta,
        f"{year}-01-01",
        f"{year}-12-31",
        venta_id,
        huerta
    ))

    rows = cur.fetchall()

    cur.close()
    conn.close()

    return jsonify(rows)

@app.route('/api/mermas/edicion')
def api_mermas_edicion():
    clientes = session.get("cliente")
    if not clientes:
        return jsonify({"error": "Tipo de cliente no definido"}), 400

    producto = request.args.get('producto')
    huerta   = request.args.get('huerta')
    fecha    = request.args.get('fecha')
    merma_id = int(request.args.get('merma'))  # 👈 ID DE LA VENTA

    year = fecha[:4]

    conn = get_connection()
    cur = conn.cursor()

    sql = f"""
        SELECT
            dFecha,
            SUM(kilos) AS kilos_base
        FROM (
            -- Inventario real
            SELECT
                dFecha,
                kilos_restantes AS kilos
            FROM rep_kilos_{producto.lower()} rk
            LEFT JOIN cat_huertas ch ON rk.cHuerta = ch.cHuerta
            WHERE ch.nId = %s
            AND dFecha >= %s AND dFecha <=%s

            UNION ALL

            -- Kilos usados en esta venta
            SELECT
                dFechacorte AS dFecha,
                nkilos AS kilos
            FROM mov_{clientes.lower()}_det
            WHERE nMerma_Id = %s
            AND nHuerta = %s
        ) t
        GROUP BY dFecha
        ORDER BY dFecha;
    """

    cur.execute(sql, (
        huerta,
        f"{year}-01-01",
        f"{year}-12-31",
        merma_id,
        huerta
    ))

    rows = cur.fetchall()

    cur.close()
    conn.close()

    return jsonify(rows)

def serialize(row):
    return {
        k: (
            float(v) if isinstance(v, Decimal)
            else v.isoformat() if isinstance(v, date)
            else v
        )
        for k, v in row.items()
    }
#---------------------FUNCIONES DE SELECCION---------------------#
@app.route('/login', methods=['GET', 'POST'])
def login():
    if request.method == 'POST':
        usuario = request.form['usuario']
        password = request.form['password']

        user = autenticar(usuario, password)
        if user:
            session['user_id'] = user['nId']
            session['rol'] = user['cRol']
            session['usuario'] = user['cUsuario']
            actualizar_dolar_historico()
            return redirect('/')

        return render_template('login.html', error='Credenciales incorrectas')

    return render_template('login.html')

@app.route('/logout')
def logout():
    session.clear()
    return redirect('/login')

@app.context_processor
def inject_back():
    return dict(back_url=get_back_url())

@app.route("/producto/<nombre>")
def seleccionar_producto(nombre):
    session["producto"] = nombre
    return redirect(url_for("inicio"))

@app.route("/reporte/<nombre>")
def seleccionar_reporte(nombre):    
    session["reporte"] = nombre
    return redirect(url_for("reportes"))

@app.route("/cliente/<nombre>")
def seleccionar_cliente(nombre):
    session["cliente"] = nombre
    return redirect(url_for("ventas"))

@app.route("/merma/<nombre>")
def seleccionar_merma(nombre):
    session["cliente"] = nombre
    return redirect(url_for("mermas"))

@app.route("/seleccionar_huerta/<nombre>")
def seleccionar_huerta(nombre):
    session["huerta"] = nombre
    return redirect(url_for("cortes"))

@app.route("/corte/editar/<string:fecha>")
def editar_dia(fecha):
    session["fecha_corte"] = fecha
    return redirect(url_for("cortes_diario", fecha=fecha))

@app.route("/corte/borrar/<int:id>/<fecha>")
def borrar_corte(id, fecha):
    if 'user_id' not in session:
        return redirect(url_for('login'))

    huerta = session.get("huerta")
    producto = session.get("producto")

    conn = get_connection()
    cur = conn.cursor()

    try:
        cur.execute("DELETE FROM mov_campo WHERE nId = %s", (id,))
        conn.commit()

    except IntegrityError:
        conn.rollback()
        cur.close()
        conn.close()

        flash(
            "No se puede borrar el corte porque ya tiene ventas asociadas.",
            "error"
        )
        return redirect(url_for("cortes_diario", fecha=fecha))

    # verificar si quedan cortes ese día
    cur.execute("""
        SELECT COUNT(*) AS total
        FROM mov_campo mc
        JOIN cat_huertas h ON mc.nHuerta = h.nId
        WHERE mc.dFecha = %s
          AND h.cHuerta = %s
          AND mc.cProducto = %s
    """, (fecha, huerta, producto))

    restantes = cur.fetchone()["total"]

    cur.close()
    conn.close()

    if restantes > 0:
        return redirect(url_for("cortes_diario", fecha=fecha))
    else:
        return redirect(url_for("cortes"))

@app.route("/cliente/borrar/<int:id>")
def borrar_cliente(id):
    if 'user_id' not in session:
        return redirect(url_for('login'))

    conn = get_connection()
    cur = conn.cursor()

    try:
        cur.execute("DELETE FROM cat_clientes WHERE nId = %s", (id,))
        conn.commit()

    except IntegrityError:
        conn.rollback()
        cur.close()
        conn.close()

        flash(
            "No se puede borrar el cliente porque ya tiene ventas asociadas.",
            "error"
        )
        return redirect(url_for("clientes"))

    cur.close()
    conn.close()

    return redirect(url_for("clientes"))

@app.route("/huerta/borrar/<int:id>")
def borrar_huerta(id):
    if 'user_id' not in session:
        return redirect(url_for('login'))

    conn = get_connection()
    cur = conn.cursor()

    try:
        cur.execute("DELETE FROM cat_huertas WHERE nId = %s", (id,))
        conn.commit()

    except IntegrityError:
        conn.rollback()
        cur.close()
        conn.close()

        flash(
            "No se puede borrar la huerta porque ya tiene ventas asociadas.",
            "error"
        )
        return redirect(url_for("huertas"))

    cur.close()
    conn.close()

    return redirect(url_for("huertas"))

@app.route("/cuadrilla/borrar/<int:id>")
def borrar_cuadrilla(id):
    if 'user_id' not in session:
        return redirect(url_for('login'))

    conn = get_connection()
    cur = conn.cursor()

    try:
        cur.execute("DELETE FROM cat_cuadrillas WHERE nId = %s", (id,))
        conn.commit()

    except IntegrityError:
        conn.rollback()
        cur.close()
        conn.close()

        flash(
            "No se puede borrar la cuadrilla porque ya tiene cortes asociados.",
            "error"
        )
        return redirect(url_for("cuadrillas"))

    cur.close()
    conn.close()

    return redirect(url_for("cuadrillas"))

@app.route("/producto/borrar/<int:id>")
def borrar_producto(id):
    if 'user_id' not in session:
        return redirect(url_for('login'))

    conn = get_connection()
    cur = conn.cursor()

    try:
        cur.execute("DELETE FROM cat_productos WHERE nId = %s", (id,))
        conn.commit()

    except IntegrityError:
        conn.rollback()
        cur.close()
        conn.close()

        flash(
            "No se puede borrar el producto porque ya tiene cortes asociados.",
            "error"
        )
        return redirect(url_for("productos"))

    cur.close()
    conn.close()

    return redirect(url_for("productos"))

@app.route("/venta/borrar/<int:id>/<clientes>")
def borrar_venta(id,clientes):
    if 'user_id' not in session:
        return redirect(url_for('login'))

    conn = get_connection()
    cur = conn.cursor()

    try:
        cur.execute(f"""DELETE FROM mov_{clientes.lower()}_det WHERE nVenta_Id = %s""", (id,))
        conn.commit()
        cur.execute(f"""DELETE FROM mov_{clientes.lower()} WHERE nId = %s""", (id,))
        conn.commit()

    except IntegrityError:
        conn.rollback()
        cur.close()
        conn.close()

        flash(
            "No se pudo borrar la venta.",
            "error"
        )
        return redirect(url_for("ventas"))

    cur.close()
    conn.close()

    return redirect(url_for("ventas"))

@app.route("/merma/borrar/<int:id>/<clientes>")
def borrar_merma(id):
    if 'user_id' not in session:
        return redirect(url_for('login'))

    conn = get_connection()
    cur = conn.cursor()

    try:
        cur.execute(f"""DELETE FROM mov_mermas_det WHERE nMerma_Id = %s""", (id,))
        conn.commit()
        cur.execute(f"""DELETE FROM mov_mermas WHERE nId = %s""", (id,))
        conn.commit()

    except IntegrityError:
        conn.rollback()
        cur.close()
        conn.close()

        flash(
            "No se pudo borrar la merma.",
            "error"
        )
        return redirect(url_for("mermas"))

    cur.close()
    conn.close()

    return redirect(url_for("mermas"))

#---------------------PAGINAS PRINCIPALES---------------------#
@app.route('/')
def inicio():
    if 'user_id' not in session:
        return redirect(url_for('login'))
    producto = session.get("producto", "mango")   # default mango

    rol = session.get('rol')

    fecha_hoy=date.today().strftime("%d/%m/%Y")
    year=date.today().strftime("%Y")

    user=session['usuario']

    conn = get_connection()
    cur = conn.cursor()

    # CORTES
    cur.execute(f"""
    SELECT 
        ch.cHuerta AS HUERTA,
        COUNT(mc.nId) AS CORTES,
        SUM(mc.nTotal_rejas) AS REJAS,
        SUM(mc.nKilos_Total) AS PESO,
        MAX(rk.DISPONIBLE) AS DISPONIBLE,
        SUM(mc.nKilos_Merma) AS BASURA
    FROM mov_campo mc
    LEFT JOIN cat_huertas ch 
        ON mc.nHuerta = ch.nId
    LEFT JOIN (
        SELECT 
            cHuerta,
            SUM(kilos_restantes) AS DISPONIBLE
        FROM rep_kilos_{producto.lower()}
        WHERE dFecha >= '{year}-01-01' AND dFecha<= '{year}-12-31'
        GROUP BY cHuerta
    ) rk
        ON ch.cHuerta = rk.cHuerta
    WHERE mc.dFecha >= '{year}-01-01' AND dFecha<= '{year}-12-31'
    AND mc.cProducto = '{producto.lower()}'
    GROUP BY ch.cHuerta;
    """)

    cortes = cur.fetchall()

    cur.execute(f"""
    SELECT
        'TOTAL' AS HUERTA,

        /* métricas de campo */
        (SELECT COUNT(*)
        FROM mov_campo
        WHERE cProducto = '{producto.lower()}'
        AND dFecha >= '{year}-01-01' AND dFecha<= '{year}-12-31') AS CORTES,

        (SELECT SUM(nTotal_rejas)
        FROM mov_campo
        WHERE cProducto = '{producto.lower()}'
        AND dFecha >= '{year}-01-01' AND dFecha<= '{year}-12-31') AS REJAS,

        (SELECT SUM(nKilos_Total)
        FROM mov_campo
        WHERE cProducto = '{producto.lower()}'
        AND dFecha >= '{year}-01-01' AND dFecha<= '{year}-12-31') AS PESO,

        /* disponible REAL */
        (SELECT SUM(kilos_restantes)
        FROM rep_kilos_{producto.lower()}
        WHERE dFecha >= '{year}-01-01' AND dFecha<= '{year}-12-31') AS DISPONIBLE,

        (SELECT SUM(nKilos_merma)
        FROM mov_campo
        WHERE cProducto = '{producto.lower()}'
        AND dFecha >= '{year}-01-01' AND dFecha<= '{year}-12-31') AS BASURA;

        """)

    cortes_total = cur.fetchall()

    # VENTAS POR HUERTA
    cur.execute(f"""
        SELECT 
            cHuerta AS Huerta, 
            SUM(kilos_cosechados) AS Peso, 
            SUM(kilos_merma) AS Merma, 
            SUM(kilos_vendidos) AS Venta, 
            SUM(MXN) AS Importe_MXN,
            SUM(USD) AS Importe_USD
        FROM rep_kilos_{producto.lower()}
        WHERE dFecha >= '{year}-01-01' AND dFecha<= '{year}-12-31'
        GROUP BY cHuerta
    """)

    ventas = cur.fetchall()

    cur.execute(f"""
        SELECT 
            'TOTAL' AS Huerta, 
            SUM(kilos_cosechados) AS Peso, 
            SUM(kilos_merma) AS Merma, 
            SUM(kilos_vendidos) AS Venta, 
            SUM(MXN) AS Importe_MXN,
            SUM(USD) AS Importe_USD
        FROM rep_kilos_{producto.lower()}
        WHERE dFecha >= '{year}-01-01' AND dFecha<= '{year}-12-31'
    """)

    ventas_total = cur.fetchall()

    # VENTAS POR CLIENTE
    cur.execute(f"""
    SELECT Cliente, SUM(REJAS) AS Rejas,sum(nKilos) AS Peso, SUM(mxn) AS 'MXN', SUM(dolar) AS 'USD'
    FROM (
    SELECT ccc.cNombre AS Cliente,c.nRejas AS rejas, nKilos, 
    CASE WHEN ccc.lDolar='1' then c.nImporte ELSE 0 end AS dolar,
    CASE WHEN ccc.lDolar='0' then c.nImporte ELSE 0 end AS mxn
    FROM mov_clientes_det AS c
    LEFT JOIN cat_productos AS p ON c.nProducto_Id=p.nId
    LEFT JOIN mov_clientes AS cc ON c.nVenta_Id=cc.nId
    LEFT JOIN cat_clientes AS ccc ON cc.nClientes_Id=ccc.nid
    LEFT JOIN cat_dolar AS md ON cc.dfecha_venta =md.dFecha
    WHERE p.cTipo_Producto ='{producto.lower()}' AND cc.dFecha_venta >= '{year}-01-01' AND dFecha_venta <='{year}-12-31'
    UNION ALL
    
    SELECT ccc.cNombre AS Cliente, e.nRejas AS rejas, nKilos, 
    CASE WHEN ccc.lDolar='1' THEN (e.nImporte) ELSE 0 end AS dolar,
    CASE WHEN ccc.lDolar='0' THEN (e.nImporte) ELSE 0 end AS mxn
    FROM mov_empacadoras_det AS e
    LEFT JOIN cat_productos AS p ON e.nProducto_Id=p.nId
    LEFT JOIN mov_empacadoras AS ee ON e.nVenta_Id=ee.nId
    LEFT JOIN cat_clientes AS ccc ON ee.nEmpacadoras_Id=ccc.nid
    LEFT JOIN cat_dolar AS md ON ee.dfecha_venta=md.dFecha
    WHERE p.cTipo_Producto='{producto.lower()}' AND ee.dFecha_venta >= '{year}-01-01' AND dFecha_venta <='{year}-12-31'
    ) AS t
    GROUP BY CLIENTE
    """)

    cliente = cur.fetchall()

    cur.execute(f"""
    SELECT 'TOTAL' AS Cliente, SUM(REJAS) AS Rejas,sum(nKilos) AS Peso, SUM(mxn) AS 'MXN', SUM(dolar) AS 'USD'
    FROM (
    SELECT ccc.cNombre AS Cliente,c.nRejas AS rejas, nKilos, 
    CASE WHEN ccc.lDolar='1' then (c.nImporte) ELSE 0 end AS dolar,
    CASE WHEN ccc.lDolar='0' then (c.nImporte) ELSE 0 end AS mxn
    FROM mov_clientes_det AS c
    LEFT JOIN cat_productos AS p ON c.nProducto_Id=p.nId
    LEFT JOIN mov_clientes AS cc ON c.nVenta_Id=cc.nId
    LEFT JOIN cat_clientes AS ccc ON cc.nClientes_Id=ccc.nid
    LEFT JOIN cat_dolar AS md ON cc.dfecha_venta =md.dFecha
    WHERE p.cTipo_Producto ='{producto.lower()}' AND cc.dFecha_venta >= '{year}-01-01' AND dFecha_venta <='{year}-12-31'
    UNION ALL
    
    SELECT ccc.cNombre AS Cliente, e.nRejas AS rejas, nKilos, 
    CASE WHEN ccc.lDolar='1' then (e.nImporte) ELSE 0 end AS dolar,
    CASE WHEN ccc.lDolar='0' then (e.nImporte) ELSE 0 end AS mxn
    FROM mov_empacadoras_det AS e
    LEFT JOIN cat_productos AS p ON e.nProducto_Id=p.nId
    LEFT JOIN mov_empacadoras AS ee ON e.nVenta_Id=ee.nId
    LEFT JOIN cat_clientes AS ccc ON ee.nEmpacadoras_Id=ccc.nid
    LEFT JOIN cat_dolar AS md ON ee.dfecha_venta=md.dFecha
    WHERE p.cTipo_Producto='{producto.lower()}' AND ee.dFecha_venta >= '{year}-01-01' AND dFecha_venta <='{year}-12-31'
    ) AS t
    """)

    cliente_total = cur.fetchall()

    cur.close()
    conn.close()

    return render_template('inicio.html', cortes=cortes, ventas=ventas, rol=rol,
                           cliente=cliente, cortes_total=cortes_total, 
                           ventas_total=ventas_total, cliente_total=cliente_total,
                           user=user, fecha=fecha_hoy, year=year, menu="main", producto=producto)

@app.route('/rastreo')
def rastreo():
    if 'user_id' not in session:
        return redirect(url_for('login'))
    rol = session.get('rol')
    huerta_id = request.args.get("huerta_id")
    fecha = request.args.get("fecha")

    producto = session.get("producto", "mango")   # default mango
    fecha_hoy = date.today().strftime("%d/%m/%Y")
    year = date.today().strftime("%Y")

    user = session['usuario']

    conn = get_connection()
    cur = conn.cursor()

    # Obtener lista de huertas
    cur.execute(f"""
        SELECT DISTINCT (ch.cHuerta), ch.nid as nId
        FROM mov_campo AS mc
        LEFT JOIN cat_huertas AS ch ON mc.nHuerta = ch.nId
        WHERE mc.dFecha >= '{year}-01-01' AND dFecha<= '{year}-12-31'
    """)
    huertas = cur.fetchall()

    if not huerta_id or not fecha:
        rastreo = []
        rastreo_total = None
    else:
        # ---------- ASIGNAR VARIABLES DE USUARIO (una por una) ----------
        cur.execute("SET @fecha_corte = %s", (fecha,))
        cur.execute("SET @huerta = %s", (huerta_id,))
        cur.execute("SET @producto = %s COLLATE utf8mb4_unicode_ci", (producto,))

        # ---------- CONSULTA PRINCIPAL (DETALLE) ----------
        cur.execute("""
            SELECT 
                cp.cProducto_Campo AS clasificacion,
                CASE cp.cProducto_Campo
                    WHEN 'PRIMERA' THEN cam.nKilos_primera/28
                    WHEN 'SEGUNDA' THEN cam.nKilos_segunda/28
                    WHEN 'TERCERA' THEN cam.nKilos_tercera/28
                    WHEN 'LACRADO' THEN cam.nKilos_lacrado/28
                    WHEN 'MADURO'  THEN cam.nKilos_maduro/28
                END AS kilos_campo,
                med.nKilos/28 AS kilos_salida,
                me.nRejas_Rezaga AS Rezaga,
                me.cRecibo,
                me.cLote,
                me.dFecha_venta AS dFecha,
                cc.cNombre,
                'EMPACADORA' AS tipo
            FROM mov_empacadoras_det med
            LEFT JOIN mov_empacadoras me ON med.nVenta_Id = me.nId
            LEFT JOIN cat_clientes cc ON me.nEmpacadoras_Id = cc.nid
            LEFT JOIN cat_productos cp ON med.nProducto_Id = cp.nId
            LEFT JOIN mov_campo_dia cam 
                ON med.dFechaCorte = cam.dFecha 
                AND med.cProducto = cam.cProducto 
                AND med.nHuerta = cam.nHuerta
            WHERE med.cProducto = @producto
              AND med.dFechaCorte = @fecha_corte
              AND med.nHuerta = @huerta

            UNION ALL

            SELECT 
                cp.cProducto_Campo,
                CASE cp.cProducto_Campo
                    WHEN 'PRIMERA' THEN cam.nKilos_primera/28
                    WHEN 'SEGUNDA' THEN cam.nKilos_segunda/28
                    WHEN 'TERCERA' THEN cam.nKilos_tercera/28
                    WHEN 'LACRADO' THEN cam.nKilos_lacrado/28
                    WHEN 'MADURO'  THEN cam.nKilos_maduro/28
                END,
                mcd.nKilos/28,
                NULL,
                mc.cRecibo,
                mc.cFolio,
                mc.dFecha_venta,
                cc.cNombre,
                'CLIENTE'
            FROM mov_clientes_det mcd
            LEFT JOIN mov_clientes mc ON mcd.nVenta_Id = mc.nId
            LEFT JOIN cat_clientes cc ON mc.nClientes_Id = cc.nid
            LEFT JOIN cat_productos cp ON mcd.nProducto_Id = cp.nId
            LEFT JOIN mov_campo_dia cam 
                ON mcd.dFechaCorte = cam.dFecha 
                AND mcd.cProducto = cam.cProducto 
                AND mcd.nHuerta = cam.nHuerta
            WHERE mcd.cProducto = @producto
              AND mcd.dFechaCorte = @fecha_corte
              AND mcd.nHuerta = @huerta

            UNION ALL

            SELECT 
                'MERMA' AS clasificacion,
                NULL AS kilos_campo,
                mm.nKilos/28,
                NULL,
                NULL,
                NULL,
                mme.dFecha_deshecho,
                NULL,
                'MERMA'
            FROM mov_mermas_det mm
            LEFT JOIN mov_mermas mme ON mm.nMerma_Id=mme.nId
            LEFT JOIN cat_productos cp ON mm.nProducto_Id = cp.nId
            WHERE mm.cProducto = @producto
              AND mm.dFechaCorte = @fecha_corte
              AND mm.nHuerta = @huerta
              AND cp.cProducto_Campo = 'MERMA'

            UNION ALL

            SELECT 
                'PRIMERA',
                IFNULL(cam.nKilos_primera/28, 0),
                NULL, NULL, NULL, NULL, NULL, NULL, NULL
            FROM mov_campo_dia cam
            WHERE cam.cProducto = @producto
              AND cam.dFecha = @fecha_corte
              AND cam.nHuerta = @huerta
              AND NOT EXISTS (
                  SELECT 1
                  FROM mov_empacadoras_det med
                  LEFT JOIN cat_productos cp ON med.nProducto_Id = cp.nId
                  WHERE med.cProducto = @producto
                    AND med.dFechaCorte = @fecha_corte
                    AND med.nHuerta = @huerta
                    AND cp.cProducto_Campo = 'PRIMERA'
              )
              AND NOT EXISTS (
                  SELECT 1
                  FROM mov_clientes_det mcd
                  LEFT JOIN cat_productos cp ON mcd.nProducto_Id = cp.nId
                  WHERE mcd.cProducto = @producto
                    AND mcd.dFechaCorte = @fecha_corte
                    AND mcd.nHuerta = @huerta
                    AND cp.cProducto_Campo = 'PRIMERA'
              )

            UNION ALL

            SELECT 
                'SEGUNDA',
                IFNULL(cam.nKilos_segunda/28, 0),
                NULL, NULL, NULL, NULL, NULL, NULL, NULL
            FROM mov_campo_dia cam
            WHERE cam.cProducto = @producto
              AND cam.dFecha = @fecha_corte
              AND cam.nHuerta = @huerta
              AND NOT EXISTS (
                  SELECT 1
                  FROM mov_empacadoras_det med
                  LEFT JOIN cat_productos cp ON med.nProducto_Id = cp.nId
                  WHERE med.cProducto = @producto
                    AND med.dFechaCorte = @fecha_corte
                    AND med.nHuerta = @huerta
                    AND cp.cProducto_Campo = 'SEGUNDA'
              )
              AND NOT EXISTS (
                  SELECT 1
                  FROM mov_clientes_det mcd
                  LEFT JOIN cat_productos cp ON mcd.nProducto_Id = cp.nId
                  WHERE mcd.cProducto = @producto
                    AND mcd.dFechaCorte = @fecha_corte
                    AND mcd.nHuerta = @huerta
                    AND cp.cProducto_Campo = 'SEGUNDA'
              )

            UNION ALL

            SELECT 
                'TERCERA',
                IFNULL(cam.nKilos_tercera/28, 0),
                NULL, NULL, NULL, NULL, NULL, NULL, NULL
            FROM mov_campo_dia cam
            WHERE cam.cProducto = @producto
              AND cam.dFecha = @fecha_corte
              AND cam.nHuerta = @huerta
              AND NOT EXISTS (
                  SELECT 1
                  FROM mov_empacadoras_det med
                  LEFT JOIN cat_productos cp ON med.nProducto_Id = cp.nId
                  WHERE med.cProducto = @producto
                    AND med.dFechaCorte = @fecha_corte
                    AND med.nHuerta = @huerta
                    AND cp.cProducto_Campo = 'TERCERA'
              )
              AND NOT EXISTS (
                  SELECT 1
                  FROM mov_clientes_det mcd
                  LEFT JOIN cat_productos cp ON mcd.nProducto_Id = cp.nId
                  WHERE mcd.cProducto = @producto
                    AND mcd.dFechaCorte = @fecha_corte
                    AND mcd.nHuerta = @huerta
                    AND cp.cProducto_Campo = 'TERCERA'
              )

            UNION ALL

            SELECT 
                'LACRADO',
                IFNULL(cam.nKilos_lacrado/28, 0),
                NULL, NULL, NULL, NULL, NULL, NULL, NULL
            FROM mov_campo_dia cam
            WHERE cam.cProducto = @producto
              AND cam.dFecha = @fecha_corte
              AND cam.nHuerta = @huerta
              AND NOT EXISTS (
                  SELECT 1
                  FROM mov_empacadoras_det med
                  LEFT JOIN cat_productos cp ON med.nProducto_Id = cp.nId
                  WHERE med.cProducto = @producto
                    AND med.dFechaCorte = @fecha_corte
                    AND med.nHuerta = @huerta
                    AND cp.cProducto_Campo = 'LACRADO'
              )
              AND NOT EXISTS (
                  SELECT 1
                  FROM mov_clientes_det mcd
                  LEFT JOIN cat_productos cp ON mcd.nProducto_Id = cp.nId
                  WHERE mcd.cProducto = @producto
                    AND mcd.dFechaCorte = @fecha_corte
                    AND mcd.nHuerta = @huerta
                    AND cp.cProducto_Campo = 'LACRADO'
              )

            UNION ALL

            SELECT 
                'MADURO',
                IFNULL(cam.nKilos_maduro/28, 0),
                NULL, NULL, NULL, NULL, NULL, NULL, NULL
            FROM mov_campo_dia cam
            WHERE cam.cProducto = @producto
              AND cam.dFecha = @fecha_corte
              AND cam.nHuerta = @huerta
              AND NOT EXISTS (
                  SELECT 1
                  FROM mov_empacadoras_det med
                  LEFT JOIN cat_productos cp ON med.nProducto_Id = cp.nId
                  WHERE med.cProducto = @producto
                    AND med.dFechaCorte = @fecha_corte
                    AND med.nHuerta = @huerta
                    AND cp.cProducto_Campo = 'MADURO'
              )
              AND NOT EXISTS (
                  SELECT 1
                  FROM mov_clientes_det mcd
                  LEFT JOIN cat_productos cp ON mcd.nProducto_Id = cp.nId
                  WHERE mcd.cProducto = @producto
                    AND mcd.dFechaCorte = @fecha_corte
                    AND mcd.nHuerta = @huerta
                    AND cp.cProducto_Campo = 'MADURO'
              )

            ORDER BY FIELD(clasificacion,
                'PRIMERA', 'SEGUNDA', 'TERCERA', 'LACRADO', 'MADURO', 'MERMA'
            );
        """)
        rastreo = cur.fetchall()

        # ---------- CONSULTA DE TOTALES ----------
        cur.execute("""
            SELECT 
                SUM(CAMPO) AS CAMPO,
                SUM(SALIDA) AS SALIDA
            FROM (
                SELECT 
                    nTotal_rejas AS CAMPO,
                    0 AS SALIDA,
                    0 AS REZAGA
                FROM mov_campo_dia
                WHERE cProducto = @producto
                AND dFecha = @fecha_corte
                AND nHuerta = @huerta

                UNION ALL

                SELECT 
                    0 AS CAMPO,
                    med.nKilos / 28 AS SALIDA,
                    me.nRejas_Rezaga AS REZAGA
                FROM mov_empacadoras_det med
                LEFT JOIN mov_empacadoras me ON med.nVenta_Id = me.nId
                WHERE med.cProducto = @producto
                AND med.dFechaCorte = @fecha_corte
                AND med.nHuerta = @huerta

                UNION ALL

                SELECT 
                    0 AS CAMPO,
                    mcd.nKilos / 28 AS SALIDA,
                    0 AS REZAGA
                FROM mov_clientes_det mcd
                WHERE mcd.cProducto = @producto
                AND mcd.dFechaCorte = @fecha_corte
                AND mcd.nHuerta = @huerta

                UNION ALL

                SELECT 
                    0 AS CAMPO,
                    mm.nKilos / 28 AS SALIDA,
                    0 AS REZAGA
                FROM mov_mermas_det mm
                LEFT JOIN cat_productos cp ON mm.nProducto_Id = cp.nId
                WHERE mm.cProducto = @producto
                AND mm.dFechaCorte = @fecha_corte
                AND mm.nHuerta = @huerta
                AND cp.cProducto_Campo = 'MERMA'
            ) AS T
        """)
        rastreo_total = cur.fetchone()

    cur.close()
    conn.close()

    return render_template('rastreo.html', 
                           user=user,
                           fecha=fecha_hoy, 
                           year=year, 
                           menu="main",
                           producto=producto, 
                           rol=rol, 
                           rastreo_total=rastreo_total,
                           huertas=huertas, 
                           rastreo=rastreo)

@app.route('/ventas')
def ventas():
    if 'user_id' not in session:
        return redirect(url_for('login'))
    rol = session.get('rol')
    
    producto = session.get("producto", "mango")   # default mango
    clientes = session.get("cliente", "empacadoras")   # default empacadoras
    cliente_id = request.args.get("cliente_id")

    if clientes == "mermas":
        clientes = "empacadoras"

    filtro_cliente = ""
    if cliente_id:
        filtro_cliente = f" AND me.n{clientes.lower()}_Id = {cliente_id} "

    fecha_hoy=date.today().strftime("%d/%m/%Y")
    year=date.today().strftime("%Y")

    user=session['usuario']

    conn = get_connection()
    cur = conn.cursor()

    if clientes == "empacadoras":
        a="""me.cLote AS Lote,"""
    else: 
        a="me.cFolio AS Folio,"

    b=""" me.cRecibo"""

    # VENTAS
    cur.execute(f"""
    SELECT
        me.nId AS nId, 
        me.dFecha_Venta AS Fecha,
        CC.cNombre AS Clientes,
        me.cRecibo AS Recibo,
        {a}        
        me.nKilos_Totales AS Kilos,
        case when CC.lDolar='1' then me.nImporte_USD else 0 end AS USD,
        case when CC.lDolar='0' then me.nImporte_MXN else 0 end AS MXN,
        me.lPagado AS Pagado,
        me.lFacturado AS Facturado,
        1 as ventas_count
    FROM mov_{clientes.lower()} me
    LEFT JOIN cat_clientes CC 
        ON me.n{clientes.lower()}_Id = CC.nId
    WHERE EXISTS (
        SELECT 1
        FROM mov_{clientes.lower()}_det med
        JOIN cat_productos CP 
            ON med.nProducto_Id = CP.nId
        WHERE med.nVenta_Id = me.nId
        AND CP.cTipo_Producto = '{producto.lower()}'
    )
    AND dFecha_venta >= '{year}-01-01' AND dFecha_venta <='{year}-12-31' {filtro_cliente}
    ORDER BY me.dFecha_Venta DESC, {b} DESC;
    """)

    ventas = cur.fetchall()

    cur.execute(f"""
    SELECT
        COUNT(*) AS total_ventas,
        SUM(me.nKilos_Totales) AS total_kilos,
        SUM(CASE WHEN CC.lDolar='1' THEN me.nImporte_USD ELSE 0 END) AS total_usd,
        SUM(CASE WHEN CC.lDolar='0' THEN me.nImporte_MXN ELSE 0 END) AS total_mxn
    FROM mov_{clientes.lower()} me
    LEFT JOIN cat_clientes CC 
        ON me.n{clientes.lower()}_Id = CC.nId
    WHERE EXISTS (
        SELECT 1
        FROM mov_{clientes.lower()}_det med
        JOIN cat_productos CP 
            ON med.nProducto_Id = CP.nId
        WHERE med.nVenta_Id = me.nId
        AND CP.cTipo_Producto = '{producto.lower()}'
    )
    AND me.dFecha_venta >= '{year}-01-01' AND dFecha_venta <='{year}-12-31'
    {filtro_cliente}
    """)

    ventas_total = cur.fetchone()

    cur.execute(f"""
    SELECT DISTINCT (cc.cNombre) as cNombre, cc.nid as nId
    FROM mov_{clientes.lower()} AS me
    LEFT JOIN cat_clientes AS cc ON me.n{clientes.lower()}_Id=cc.nid
    WHERE me.dFecha_venta >= '{year}-01-01' AND dFecha_venta <='{year}-12-31'
    """)

    clientela = cur.fetchall()

    cur.close()
    conn.close()

    return render_template('ventas.html', ventas=ventas, user=user,
                           fecha=fecha_hoy, year=year, menu="ventas",
                           producto=producto, clientes=clientes, rol=rol,
                           clientela=clientela, ventas_total=ventas_total)

@app.route("/ventas/nuevo", methods=["GET", "POST"])
def nueva_venta():
    if 'user_id' not in session:
        return redirect(url_for('login'))
    rol = session.get('rol')

    producto = session.get("producto", "mango")
    clientes = session.get("cliente", "empacadoras")   # default empacadoras
    if clientes == "mermas":
        clientes = "empacadoras"
    huerta = session.get("huerta", "AEROPUERTO")
    user=session['usuario']
    year=date.today().strftime("%Y")


    if request.method == "POST":
        data = request.get_json()
        if not data:
            return jsonify({"ok": False, "error": "JSON inválido"}), 400

        try:
            conn = get_connection()
            cur = conn.cursor()

            # ========================
            # IMPORTES
            # =======================
            total_rejas = sum(p["rejas"] for p in data["partidas"])
            total_kilos = sum(float(p.get("peso", 0)) for p in data["partidas"])
            total_importe = sum(float(p.get("importe", 0)) for p in data["partidas"])

            importe_mxn = total_importe if not data["ldolar"] else 0
            importe_usd = total_importe if data["ldolar"] else 0

            # ========================
            # Insertar venta
            # =======================
            if clientes=="empacadoras":
                sql = f"""
                    INSERT INTO mov_{clientes.lower()}
                    (dFecha_venta, n{clientes.lower()}_Id, nimporte_MXN, nImporte_USD,
                    nkilos_Totales, cObservaciones, cLote, cRecibo, nRejas_Rezaga)
                    VALUES (%s,%s,%s,%s,%s,%s,%s,%s,%s)
                """
                params = (
                    data["fecha"],
                    data["cliente"],
                    importe_mxn,
                    importe_usd,
                    total_kilos,
                    data["observaciones"],
                    data["lote"],
                    data["recibo"],
                    data["rezaga"]
                )
            else:
                sql = f"""
                    INSERT INTO mov_{clientes.lower()}
                    (dFecha_venta, n{clientes.lower()}_Id, nimporte_MXN, nImporte_USD,
                    nkilos_Totales, cObservaciones, cFolio, cRecibo)
                    VALUES (%s,%s,%s,%s,%s,%s,%s,%s)
                """
                params = (
                    data["fecha"],
                    data["cliente"],
                    importe_mxn,
                    importe_usd,
                    total_kilos,
                    data["observaciones"],
                    data["lote"],
                    data["recibo"],
                )

            cur.execute(sql, params)
            venta_id = cur.lastrowid

            # ========================
            # Insertar partidas
            # =======================
            for p in data["partidas"]:
                cur.execute(f"""
                    INSERT INTO mov_{clientes.lower()}_det
                    (cProducto, nventa_Id, nproducto_Id, nHuerta,
                    dFechacorte, nrejas, nkilos, nprecio)
                    VALUES (%s,%s,%s,%s,%s,%s,%s,%s)
                """, (
                    data["producto"],
                    venta_id,
                    p["producto_id"],
                    p["huerta_id"],
                    p["corte"],
                    p["rejas"],
                    p["peso"],
                    p["precio"]
                ))

            conn.commit()
            return jsonify({"ok": True, "venta_id": venta_id})

        except Exception as e:
            conn.rollback()
            return jsonify({"ok": False, "error": str(e)}), 500

        finally:
            cur.close()
            conn.close()

    # GET
    conn = get_connection()
    cur = conn.cursor()

    cur.execute("SELECT nId, cHuerta FROM cat_huertas ORDER BY cHuerta")
    huertas = cur.fetchall()

    cur.execute(f"""SELECT nId, cNombre, lDolar FROM cat_clientes where cTipo='{clientes.lower()}' ORDER BY cNombre""")
    cliente = cur.fetchall()

    cur.close()
    conn.close()

    return render_template(
        "venta_nueva.html", huertas=huertas, huerta=huerta,
        producto=producto, menu="ventas", user=user,
        cliente=cliente, clientes=clientes, rol=rol, year=year
    )

@app.route("/ventas/editar/<int:id>", methods=["GET", "POST"])
def editar_venta(id):
    if 'user_id' not in session:
        return redirect(url_for('login'))

    rol = session.get('rol')
    user=session['usuario']
    producto = session.get("producto", "mango")
    clientes = session.get("cliente", "empacadoras")   # default empacadoras
    year=date.today().strftime("%Y")

    if clientes == "mermas":
        clientes = "empacadoras"

    if clientes == "empacadoras":
        clientesa = "Empacadoras"
    else:
        clientesa= "Clientes"

    # ======================
    # POST → actualizar
    # ======================
    if request.method == "POST":
        data = request.get_json()

        conn = get_connection()
        cur = conn.cursor()

        try:

            # 🔒 Cargar estado actual
            cur.execute(f"SELECT lPagado, lFacturado FROM mov_{clientes.lower()} WHERE nId = %s", (id,))
            venta = cur.fetchone()

            if venta["lFacturado"] == "Y" or venta["lPagado"] == "Y":
                abort(403)

            total_kilos = sum(p["peso"] for p in data["partidas"])
            total_importe = sum(p["importe"] for p in data["partidas"])

            importe_mxn = total_importe if not data["ldolar"] else 0
            importe_usd = total_importe if data["ldolar"] else 0

            if clientes == "empacadoras":
                sql=f"""
                        UPDATE mov_{clientes.lower()}
                        SET
                            dFecha_venta   = %s,
                            n{clientes.lower()}_Id = %s,
                            nimporte_MXN   = %s,
                            nImporte_USD   = %s,
                            nkilos_Totales = %s,
                            cObservaciones = %s,
                            cLote          = %s,
                            cRecibo        = %s,
                            nRejas_Rezaga  = %s
                        WHERE nId = %s
                    """
                params= (
                    data["fecha"], 
                    data["cliente"], 
                    importe_mxn, importe_usd, 
                    total_kilos, 
                    data["observaciones"], 
                    data["lote"], 
                    data["recibo"], 
                    data["rezaga"],
                    id
                    )
            else:
                sql=f"""
                        UPDATE mov_{clientes.lower()}
                        SET
                            dFecha_venta   = %s,
                            n{clientes.lower()}_Id = %s,
                            nimporte_MXN   = %s,
                            nImporte_USD   = %s,
                            nkilos_Totales = %s,
                            cObservaciones = %s,
                            cFolio         = %s,
                            cRecibo        = %s
                        WHERE nId = %s
                    """
                params=(
                    data["fecha"], 
                    data["cliente"], 
                    importe_mxn, 
                    importe_usd, 
                    total_kilos, 
                    data["observaciones"], 
                    data["lote"],
                    data["recibo"],
                    id
                )

            # Reemplazar partidas
            cur.execute(f"""
                DELETE FROM mov_{clientes.lower()}_det
                WHERE nventa_Id = %s
            """, (id,))
            cur.execute(sql,params)

            for p in data["partidas"]:
                cur.execute(f"""
                    INSERT INTO mov_{clientes.lower()}_det
                    (cProducto, nventa_Id, nproducto_Id, nHuerta,
                     dFechacorte, nrejas, nkilos, nprecio)
                    VALUES (%s,%s,%s,%s,%s,%s,%s,%s)
                """, (
                    data["producto"],
                    id,
                    p["producto_id"],
                    p["huerta_id"],
                    p["corte"],
                    p["rejas"],
                    p["peso"],
                    p["precio"]
                ))

            conn.commit()
            return jsonify({"ok": True})

        except Exception as e:
            conn.rollback()
            return jsonify({"ok": False, "error": str(e)}), 500

        finally:
            cur.close()
            conn.close()

    # ======================
    # GET → cargar datos
    # ======================
    conn = get_connection()
    cur = conn.cursor()

    cur.execute(f"SELECT * FROM mov_{clientes.lower()} WHERE nId = %s", (id,))
    venta = cur.fetchone()
    venta = serialize(venta)
    
    cliente_venta_id = int(venta[f"n{clientesa}_Id"])
        
    cur.execute(f"""
        SELECT
            d.nproducto_Id   AS producto_id,
            cp.cDescripcion  AS categoria,
            d.nrejas         AS rejas,
            d.nkilos         AS peso,
            d.nprecio        AS precio,
            (d.nrejas * d.nprecio) AS importe,
            d.nHuerta        AS huerta_id,
            ch.cHuerta       AS huerta,
            d.dFechacorte    AS corte
        FROM mov_{clientes.lower()}_det d
        JOIN cat_productos cp ON d.nproducto_Id = cp.nId
        JOIN cat_huertas ch   ON d.nHuerta = ch.nId
        WHERE d.nventa_Id = %s
    """, (id,))
    partidas = cur.fetchall()
    partidas = [serialize(p) for p in partidas]
    
    cur.execute("SELECT nId, cHuerta FROM cat_huertas ORDER BY cHuerta")
    huertas = cur.fetchall()

    cur.execute(f"""SELECT nId, cNombre, lDolar FROM cat_clientes where cTipo='{clientes.lower()}' ORDER BY cNombre""")
    cliente = cur.fetchall()

    cur.close()
    conn.close()

    return render_template(
        "venta_edicion.html",
        venta=venta,
        partidas=partidas,
        cliente=cliente,
        huertas=huertas,
        today=venta["dFecha_venta"],
        editar=True,
        producto=producto,
        user=user,
        clientes=clientes,
        menu="ventas",
        cliente_venta_id=cliente_venta_id,
        rol=rol, year=year
    )

@app.route("/facturacion/<int:id>", methods=["GET", "POST"])
def facturar(id):
    if 'user_id' not in session:
        return redirect(url_for('login'))

    user=session['usuario']
    producto = session.get("producto", "mango")
    clientes = session.get("cliente", "empacadoras")   # default empacadoras
    if clientes.lower()=="mermas":
        clientes="empacadoras"
    if clientes=="empacadoras":
        a="clote as Lote, cRecibo as Recibo,"
    else:
        a="cFolio as Lote, cRecibo as Recibo,"

    conn = get_connection()
    cur = conn.cursor()

    # =========================
    # POST → actualizar factura
    # =========================
    if request.method == "POST":
        Pagado = 'Y' if request.form.get("lPagado") == "on" else 'N'
        Facturado = 'Y' if request.form.get("lFacturado") == "on" else 'N'
        raw_uuid = request.form.get("cUUID", "").strip()
        if not raw_uuid and Facturado == 'Y':
            return jsonify({
                "ok": False, 
                "error": "No se puede agregar una venta facturada sin UUID"
                }), 400
        elif not raw_uuid and Facturado == 'N':
            uuid = None
        elif raw_uuid and Facturado == 'N':
            return jsonify({
                "ok": False, 
                "error": "No se puede agregar un UUID si la venta no ha sido facturada"
                }), 400
        else:
            uuid = raw_uuid.upper().replace("-", "")

        Forma_pago = request.form.get("Forma_pago")

        if uuid and not re.fullmatch(r'[0-9A-F]{32}|[0-9A-F]{8}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{12}', uuid):
            return jsonify({"ok": False, "error": "UUID inválido"}), 400
        
        try:
            cur.execute(f"""
                UPDATE mov_{clientes.lower()}
                SET
                    lPagado = %s,
                    lFacturado = %s,
                    cUUID_Factura = %s,
                    cForma_pago = %s
                WHERE nId = %s
            """, (
                Pagado,
                Facturado,
                uuid,
                Forma_pago,
                id
            ))
            conn.commit()
            return jsonify({"ok": True})

        except Exception as e:
            conn.rollback()
            return jsonify({"ok": False, "error": str(e)}), 500

        finally:
            cur.close()
            conn.close()

    # =========================
    # GET → cargar datos
    # =========================

    cur.execute(f"""
        SELECT lPagado as Pagado, lFacturado as Facturado, cUUID_Factura,
                {a} nimporte_mxn as MXN, nImporte_USD as USD,
                cc.cNombre as Cliente, cForma_pago as Forma_pago
        FROM mov_{clientes.lower()} as mc
        LEFT JOIN cat_clientes as cc on mc.n{clientes.lower()}_Id=cc.nId
        WHERE mc.nId = %s
    """, (id,))
	
    factura = cur.fetchone()

    mxn = factura["MXN"]
    usd = factura["USD"]

    if mxn and mxn > 0:
        importe_valor = mxn
        importe_moneda = "MXN"
    else:
        importe_valor = usd
        importe_moneda = "USD"

    if not factura:
        abort(404)

    cur.close()
    conn.close()

    return render_template(
        "facturacion.html", menu="ventas", user=user, factura=factura,
        producto=producto, clientes=clientes, venta_id=id, importe_valor=importe_valor,
        importe_moneda=importe_moneda
    )

@app.route('/mermas')
def mermas():
    if 'user_id' not in session:
        return redirect(url_for('login'))
    producto = session.get("producto", "mango")   # default mango
    clientes = session.get("cliente", "mermas")   # default mermas
    rol = session.get('rol')

    fecha_hoy=date.today().strftime("%d/%m/%Y")
    year=date.today().strftime("%Y")

    user=session['usuario']

    conn = get_connection()
    cur = conn.cursor()

    # MERMAS
    cur.execute(f"""
    SELECT
        me.nId AS nId, 
        me.dFecha_deshecho AS Fecha,
        me.nKilos_Totales AS Kilos
    FROM mov_mermas me
    WHERE EXISTS (
        SELECT 1
        FROM mov_mermas_det AS med
        JOIN cat_productos AS CP ON med.nProducto_Id = CP.nId
        WHERE med.nMerma_Id = me.nId
        AND CP.cTipo_Producto = '{producto.lower()}'
    )
    AND dFecha_deshecho >= '{year}-01-01' AND dFecha_deshecho <= '{year}-12-31'
    ORDER BY me.dFecha_deshecho DESC;
    """)

    mermas = cur.fetchall()

    cur.close()
    conn.close()

    return render_template('mermas.html', mermas=mermas, user=user,
                           fecha=fecha_hoy, year=year, menu="ventas",
                           producto=producto, clientes=clientes, rol=rol)

@app.route("/mermas/nuevo", methods=["GET", "POST"])
def nueva_merma():
    if 'user_id' not in session:
        return redirect(url_for('login'))

    producto = session.get("producto", "mango")
    clientes = "mermas"
    huerta = session.get("huerta", "AEROPUERTO")
    user=session['usuario']
    year=date.today().strftime("%Y")


    if request.method == "POST":
        data = request.get_json()
        if not data:
            return jsonify({"ok": False, "error": "JSON inválido"}), 400

        try:
            conn = get_connection()
            cur = conn.cursor()

            # ========================
            # IMPORTES
            # =======================
            total_rejas = sum(p["rejas"] for p in data["partidas"])
            total_kilos = sum(float(p.get("peso", 0)) for p in data["partidas"])

            # ========================
            # Insertar merma
            # =======================
            sql = f"""
                INSERT INTO mov_mermas
                (dFecha_deshecho, nkilos_Totales, cObservaciones)
                VALUES (%s,%s,%s)
            """
            params = (
                data["fecha"],
                total_kilos,
                data["observaciones"]
            )

            cur.execute(sql, params)
            merma_id = cur.lastrowid

            # ========================
            # Insertar partidas
            # =======================
            for p in data["partidas"]:
                cur.execute(f"""
                    INSERT INTO mov_mermas_det
                    (cProducto, nmerma_Id, nproducto_Id, nHuerta,
                    dFechacorte, nrejas, nkilos)
                    VALUES (%s,%s,%s,%s,%s,%s,%s)
                """, (
                    data["producto"],
                    merma_id,
                    p["producto_id"],
                    p["huerta_id"],
                    p["corte"],
                    p["rejas"],
                    p["peso"]
                ))

            conn.commit()
            return jsonify({"ok": True, "venta_id": merma_id})

        except Exception as e:
            conn.rollback()
            return jsonify({"ok": False, "error": str(e)}), 500

        finally:
            cur.close()
            conn.close()

    # GET
    conn = get_connection()
    cur = conn.cursor()

    cur.execute("SELECT nId, cHuerta FROM cat_huertas ORDER BY cHuerta")
    huertas = cur.fetchall()

    cur.close()
    conn.close()

    return render_template(
        "merma_nueva.html", huertas=huertas, huerta=huerta,
        producto=producto, menu="ventas", user=user, clientes=clientes,
    )

@app.route("/mermas/editar/<int:id>", methods=["GET", "POST"])
def editar_merma(id):
    if 'user_id' not in session:
        return redirect(url_for('login'))

    user=session['usuario']
    producto = session.get("producto", "mango")
    clientes = session.get("cliente", "mermas")   # default mermas

    # ======================
    # POST → actualizar
    # ======================
    if request.method == "POST":
        data = request.get_json()

        conn = get_connection()
        cur = conn.cursor()

        try:
            total_kilos = sum(p["peso"] for p in data["partidas"])

            sql=f"""
                    UPDATE mov_mermas
                    SET
                        dFecha_deshecho   = %s,
                        nkilos_Totales = %s,
                        cObservaciones = %s
                    WHERE nId = %s
                """
            params=(
                data["fecha"], 
                total_kilos, 
                data["observaciones"], 
                id
            )

            # Reemplazar partidas
            cur.execute(f"""
                DELETE FROM mov_mermas_det
                WHERE nmerma_Id = %s
            """, (id,))
            cur.execute(sql,params)

            for p in data["partidas"]:
                cur.execute(f"""
                    INSERT INTO mov_mermas_det
                    (nMerma_Id, cProducto, nproducto_Id, nHuerta,
                     dFechacorte, nrejas, nkilos)
                    VALUES (%s,%s,%s,%s,%s,%s,%s)
                """, (
                    id,
                    data["producto"],
                    p["producto_id"],
                    p["huerta_id"],
                    p["corte"],
                    p["rejas"],
                    p["peso"],
                ))

            conn.commit()
            return jsonify({"ok": True})

        except Exception as e:
            conn.rollback()
            return jsonify({"ok": False, "error": str(e)}), 500

        finally:
            cur.close()
            conn.close()

    # ======================
    # GET → cargar datos
    # ======================
    conn = get_connection()
    cur = conn.cursor()

    cur.execute(f"SELECT * FROM mov_mermas WHERE nId = %s", (id,))
    merma = cur.fetchone()
    merma = serialize(merma)
    
    cur.execute(f"""
        SELECT
            d.nproducto_Id   AS producto_id,
            cp.cDescripcion  AS categoria,
            d.nrejas         AS rejas,
            d.nkilos         AS peso,
            d.nHuerta        AS huerta_id,
            ch.cHuerta       AS huerta,
            d.dFechacorte    AS corte
        FROM mov_mermas_det d
        JOIN cat_productos cp ON d.nproducto_Id = cp.nId
        JOIN cat_huertas ch   ON d.nHuerta = ch.nId
        WHERE d.nMerma_Id = %s
    """, (id,))
    partidas = cur.fetchall()
    partidas = [serialize(p) for p in partidas]
    
    cur.execute("SELECT nId, cHuerta FROM cat_huertas ORDER BY cHuerta")
    huertas = cur.fetchall()

    cur.execute(f"""
                SELECT nId, cDescripcion, nPeso_reja
                FROM cat_productos 
                WHERE cClasificacion = 'Mermas' and cTipo_Producto = '{producto.lower()}'
                ORDER BY cDescripcion""")
    productos = cur.fetchall()

    cur.close()
    conn.close()

    return render_template(
        "merma_edicion.html",
        merma=merma,
        partidas=partidas,
        huertas=huertas,
        today=merma["dFecha_deshecho"],
        editar=True,
        producto=producto,
        user=user,
        productos=productos,
        clientes=clientes,
        menu="ventas"
    )

@app.route('/cortes')
def cortes():
    if 'user_id' not in session:
        return redirect(url_for('login'))
    producto = session.get("producto", "mango")   # default mango
    huerta = session.get("huerta", "AEROPUERTO")   # default aeropuerto
    rol = session.get('rol')

    fecha_hoy=date.today().strftime("%d/%m/%Y")
    year=date.today().strftime("%Y")

    user=session['usuario']

    conn = get_connection()
    cur = conn.cursor()

    # CORTES
    cur.execute(f"""
    SELECT dfecha AS Fecha, 
		campo AS Rejas_campo, 
		Rendimiento as Rendimiento, 
		Rejas,
		kilos_cosechados AS Peso,
		kilos_restantes AS Disponible 
	FROM rep_kilos_{producto.lower()}
    WHERE dFecha >= '{year}-01-01' AND dFecha<= '{year}-12-31' AND cHuerta='{huerta}'
    Order BY dFecha DESC
    """)

    cortes = cur.fetchall()

    # CORTES TOTALES
    cur.execute(f"""
    SELECT 'TOTAL' AS Fecha, 
		SUM(campo) AS Rejas_campo, 
		SUM(Rendimiento) AS Rendimiento, 
		SUM(Rejas) AS Rejas,
		SUM(kilos_cosechados) AS Peso,
		SUM(kilos_restantes) AS Disponible 
	FROM rep_kilos_{producto.lower()}
    WHERE dFecha >= '{year}-01-01' AND dFecha<= '{year}-12-31' AND cHuerta='{huerta}'
    """)

    cortes_total = cur.fetchall()

    # HUERTAS
    cur.execute(f"""
    SELECT cHuerta FROM cat_huertas
    """)

    huertas = cur.fetchall()

    cur.close()
    conn.close()

    return render_template('cortes.html', cortes=cortes, user=user, huertas=huertas,
                           fecha=fecha_hoy, year=year, menu="cortes", producto=producto,
                           huerta=huerta, cortes_total=cortes_total, rol=rol)

@app.route('/corte/<fecha>')
def cortes_diario(fecha):
    if 'user_id' not in session:
        return redirect(url_for('login'))
    producto = session.get("producto", "mango")   # default mango
    huerta = session.get("huerta", "AEROPUERTO")   # default aeropuerto

    fecha_hoy=date.today().strftime("%d/%m/%Y")
    fecha_texto=datetime.strptime(fecha, "%Y-%m-%d").date().strftime("%d/%m/%Y")
    year=date.today().strftime("%Y")
    rol = session.get('rol')

    user=session['usuario']

    conn = get_connection()
    cur = conn.cursor()

    # CORTES
    cur.execute(f"""
    SELECT
        mc.nId,
        mc.dFecha as Fecha,
        cc.cCuadrilla as Cuadrilla,
        mc.nRejas_Cosechadas AS Rejas_campo,
        mc.nRejas_Rendimiento AS Rendimiento,
        mc.nTotal_rejas AS Rejas,
        mc.nKilos_Total AS Peso,

        COUNT(DISTINCT me.nVenta_Id)
        + COUNT(DISTINCT mcd.nVenta_Id) AS ventas_count,

        GROUP_CONCAT(
            DISTINCT CONCAT(
                COALESCE(cec.cNombre, ccc.cNombre),
                ' (',
                DATE_FORMAT(
                    COALESCE(mev.dFecha_venta, mcv.dFecha_venta),
                    '%d/%m/%Y'
                ),
                ')'
            )
            SEPARATOR '\n'
        ) AS ventas_detalle

    FROM mov_campo mc

    LEFT JOIN cat_cuadrillas cc
        ON mc.nCuadrilla = cc.nId

    -- Ventas empacadoras
    LEFT JOIN mov_empacadoras_det me
        ON mc.dFecha = me.dFechaCorte
    AND mc.nHuerta = me.nHuerta
    AND mc.cProducto = me.cProducto

    LEFT JOIN mov_empacadoras mev
        ON me.nVenta_Id = mev.nId

    LEFT JOIN cat_clientes cec
        ON mev.nEmpacadoras_Id = cec.nId

    -- Ventas clientes
    LEFT JOIN mov_clientes_det mcd
        ON mc.dFecha = mcd.dFechaCorte
    AND mc.nHuerta = mcd.nHuerta
    AND mc.cProducto = mcd.cProducto

    LEFT JOIN mov_clientes mcv
        ON mcd.nVenta_Id = mcv.nId

    LEFT JOIN cat_clientes ccc
        ON mcv.nClientes_Id = ccc.nId
    
    LEFT JOIN cat_huertas chu
        ON mc.nhuerta=chu.nid

    WHERE mc.dFecha = '{fecha}' AND chu.cHuerta='{huerta}' AND mc.cProducto='{producto.lower()}'
    GROUP BY mc.nId
    ORDER BY cc.cCuadrilla;
    """)

    cortes = cur.fetchall()

    # CORTES
    cur.execute(f"""
    SELECT 'TOTAL' AS Fecha, SUM(mc.nRejas_Cosechadas) AS Rejas_campo,
    SUM(mc.nRejas_Rendimiento) as Rendimiento, SUM(mc.nTotal_rejas) AS Rejas, SUM(mc.nKilos_Total) AS Peso
    FROM mov_campo AS mc
    LEFT JOIN cat_huertas AS ch ON mc.nHuerta=ch.nid
    WHERE dFecha = '{fecha}' AND cHuerta='{huerta}' AND cProducto='{producto.lower()}'
    GROUP BY dFecha
    """)

    cortes_total = cur.fetchall()

    # HUERTAS
    cur.execute(f"""
    SELECT cHuerta FROM cat_huertas
    """)

    huertas = cur.fetchall()

    cur.close()
    conn.close()

    return render_template('corte_diario.html', cortes=cortes, user=user, huertas=huertas,
                           fecha=fecha_hoy, year=year, menu="cortes", producto=producto,
                           huerta=huerta, dia_corte=fecha_texto, cortes_total=cortes_total,
                           fecha_raw=fecha, rol=rol)

@app.route("/corte/nuevo", methods=["GET", "POST"])
def nuevo_corte():
    if 'user_id' not in session:
        return redirect(url_for('login'))

    user=session['usuario']
    producto = session.get("producto", "mango")
    huerta = session.get("huerta", "AEROPUERTO")
    rol = session.get('rol')

    if request.method == "POST":
        data = request.get_json()

        rendimiento = round(num(data.get("rendimiento")),2)
        peso_reja   = num(data.get("peso_reja"))
        primera     = round(num(data.get("primera")),4)
        segunda     = round(num(data.get("segunda")),4)
        tercera     = round(num(data.get("tercera")),4)
        deforme     = round(num(data.get("lacrado")),4)
        maduro      = round(num(data.get("maduro")),4)
        merma      = round(num(data.get("merma")),4)

        if not data:
            return jsonify({"ok": False, "error": "JSON inválido"}), 400

        try:
            conn = get_connection()
            cur = conn.cursor()

            cur.execute("""
                INSERT INTO mov_campo (
                    dFecha, cProducto, nHuerta, nCuadrilla,
                    nrejas_rendimiento, npeso_rejas,
                    nrejas_primera, nrejas_segunda, nrejas_tercera,
                    nrejas_deforme, nrejas_maduro, nrejas_merma,
                    cObservaciones
                ) VALUES (%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s)
            """, (
                data["fecha"],
                data["producto"],
                data["huerta"],
                data["cuadrilla"],
                rendimiento,
                peso_reja,
                primera,
                segunda,
                tercera,
                deforme,
                maduro,
                merma,
                data["observaciones"]
            ))

            conn.commit()
            return jsonify({"ok": True})

        except Exception as e:
            conn.rollback()
            return jsonify({"ok": False, "error": str(e)}), 500

        finally:
            cur.close()
            conn.close()

    # GET
    conn = get_connection()
    cur = conn.cursor()

    cur.execute("SELECT nId, cHuerta FROM cat_huertas ORDER BY cHuerta")
    huertas = cur.fetchall()

    cur.execute("SELECT nId, cCuadrilla FROM cat_cuadrillas ORDER BY cCuadrilla")
    cuadrillas = cur.fetchall()

    cur.close()
    conn.close()

    return render_template(
        "corte_nuevo.html", huertas=huertas, huerta=huerta,
        producto=producto, menu="cortes", user=user,
        cuadrillas=cuadrillas, rol=rol
    )

@app.route("/corte/editar/<int:id>", methods=["GET", "POST"])
def editar_corte(id):
    if 'user_id' not in session:
        return redirect(url_for('login'))

    producto = session.get("producto", "mango")
    huerta = session.get("huerta", "AEROPUERTO")
    user=session['usuario']
    rol = session.get('rol')

    conn = get_connection()
    cur = conn.cursor()

    # =========================
    # POST → actualizar corte
    # =========================
    if request.method == "POST":
        data = request.get_json()

        cur.execute("""
            UPDATE mov_campo
            SET
                dFecha = %s,
                cProducto = %s,
                nHuerta = %s,
                nCuadrilla = %s,
                nRejas_Rendimiento = %s,
                nPeso_Rejas = %s,
                nRejas_Primera = %s,
                nRejas_Segunda = %s,
                nRejas_Tercera = %s,
                nRejas_Deforme = %s,
                nRejas_Maduro = %s,
                nRejas_Merma = %s,
                cObservaciones = %s
            WHERE nId = %s
        """, (
            data["fecha"],
            data["producto"],
            data["huerta"],
            data["cuadrilla"],
            data.get("rendimiento", 0),
            data.get("peso_reja", 0),
            data.get("primera", 0),
            data.get("segunda", 0),
            data.get("tercera", 0),
            data.get("deforme", 0),
            data.get("maduro", 0),
            data.get("merma", 0),
            data.get("observaciones", ""),
            id
        ))

        conn.commit()
        cur.close()
        conn.close()

        return jsonify({"ok": True})

    # =========================
    # GET → cargar corte
    # =========================
    cur.execute("""
        SELECT
            nId, dFecha, cProducto, nHuerta, nCuadrilla,
            nRejas_Rendimiento, nPeso_Rejas,
            nRejas_Primera, nRejas_Segunda, nRejas_Tercera,
            nRejas_Deforme, nRejas_Maduro, nRejas_Merma, nRejas_Cosechadas,
            nTotal_rejas, cObservaciones
        FROM mov_campo
        WHERE nId = %s
    """, (id,))

    corte = cur.fetchone()

    if not corte:
        cur.close()
        conn.close()
        abort(404)

    # Catálogos
    cur.execute("SELECT nId, cHuerta FROM cat_huertas ORDER BY cHuerta")
    huertas = cur.fetchall()

    cur.execute("SELECT nId, cCuadrilla FROM cat_cuadrillas ORDER BY cCuadrilla")
    cuadrillas = cur.fetchall()

    cur.close()
    conn.close()

    return render_template(
        "corte_edicion.html", corte=corte, huertas=huertas,
        cuadrillas=cuadrillas, menu="cortes", producto=producto,
        huerta=huerta, user=user, rol=rol
    )

#------------------REPORTES BARRAS------------------#
@app.route("/reportes")
def reportes():
    if 'user_id' not in session:
        return redirect(url_for('login'))
    rol=session['rol']
    producto = session.get("producto", "mango")   # default mango
    reporte = session.get("reporte")

    fecha_hoy=date.today().strftime("%d/%m/%Y")
    year=date.today().strftime("%Y")

    user=session['usuario']

    # GET
    conn = get_connection()
    cur = conn.cursor()

    cur.execute("SELECT nId, cHuerta FROM cat_huertas ORDER BY cHuerta")
    huertas = cur.fetchall()

    cur.execute("SELECT nId, cCuadrilla FROM cat_cuadrillas ORDER BY cCuadrilla")
    cuadrillas = cur.fetchall()

    cur.close()
    conn.close()
    return render_template("reportes.html", user=user, producto=producto, year=year,
                            fecha=fecha_hoy, menu="reportes", huertas=huertas, 
                            cuadrillas=cuadrillas, reporte=reporte, rol=rol)

#-------------------APIS REPORTES-------------------#
@app.route("/api/reportes/rejas-campo")
def api_rejas_campo():

    producto = session.get("producto", "mango")
    year=date.today().strftime("%Y")

    fecha_inicio = request.args.get("fecha_inicio")
    fecha_fin    = request.args.get("fecha_fin")

    filtros = []
    params = []

    if fecha_inicio:
        filtros.append("mc.dFecha >= %s")
        params.append(fecha_inicio)
    else:
        filtros.append("mc.dFecha >= %s")
        params.append(f'{year}-01-01')

    if fecha_fin:
        filtros.append("mc.dFecha <= %s")
        params.append(fecha_fin)
    else:
        filtros.append("mc.dFecha <= %s")
        params.append(f'{year}-12-31')

    where_sql = ""
    if filtros:
        where_sql = "AND " + " AND ".join(filtros)

    conn = get_connection()
    cur = conn.cursor()

    try:
        cur.execute(f"""
            SELECT
                ch.cHuerta AS huerta,
                COALESCE(SUM(mc.nrejas_rendimiento), 0) AS rendimiento,
                COALESCE(SUM(mc.nrejas_cosechadas), 0) AS campo,
                COALESCE(SUM(mc.nrejas_merma), 0) AS basura
            FROM mov_campo mc
            LEFT JOIN cat_huertas ch ON mc.nHuerta = ch.nId
            WHERE mc.cProducto = '{producto.lower()}' {where_sql}
            GROUP BY ch.cHuerta
            ORDER BY COALESCE(SUM(mc.nTotal_rejas),0) DESC
        """, params)

        rows = cur.fetchall()

        data = []
        for r in rows:
            data.append({
                "huerta": r["huerta"],
                "rendimiento": float(r["rendimiento"]),
                "campo": float(r["campo"]),
                "basura": float(r["basura"]),
            })

        return jsonify(data)

    finally:
        cur.close()
        conn.close()

@app.route("/api/reportes/rejas-huerta")
def api_rejas_huerta():

    producto = session.get("producto", "mango")
    year=date.today().strftime("%Y")

    fecha_inicio = request.args.get("fecha_inicio")
    fecha_fin    = request.args.get("fecha_fin")

    filtros = []
    params = []

    if fecha_inicio:
        filtros.append("mc.dFecha >= %s")
        params.append(fecha_inicio)
    else:
        filtros.append("mc.dFecha >= %s")
        params.append(f'{year}-01-01')

    if fecha_fin:
        filtros.append("mc.dFecha <= %s")
        params.append(fecha_fin)
    else:
        filtros.append("mc.dFecha <= %s")
        params.append(f'{year}-12-31')

    where_sql = ""
    if filtros:
        where_sql = "AND " + " AND ".join(filtros)

    conn = get_connection()
    cur = conn.cursor()

    try:
        cur.execute(f"""
            SELECT 
                ch.cHuerta AS huerta,
                COALESCE(SUM(mc.nRejas_Primera), 0) AS primera,
                COALESCE(SUM(mc.nRejas_Segunda), 0) AS segunda,
                COALESCE(SUM(mc.nRejas_Tercera), 0) AS tercera,
                COALESCE(SUM(mc.nRejas_Deforme), 0) AS deforme,
                COALESCE(SUM(mc.nRejas_Maduro), 0) AS maduro
            FROM mov_campo mc
            LEFT JOIN cat_huertas ch ON mc.nHuerta = ch.nId
            WHERE mc.cProducto = '{producto.lower()}' {where_sql}
            GROUP BY ch.cHuerta
            ORDER BY COALESCE(SUM(mc.nTotal_rejas),0) DESC
        """, params)

        rows = cur.fetchall()
        data = []
        for r in rows:
            data.append({
                "huerta": r["huerta"],
                "primera": float(r["primera"]),
                "segunda": float(r["segunda"]),
                "tercera": float(r["tercera"]),
                "deforme": float(r["deforme"]),
                "maduro": float(r["maduro"]),
            })

        return jsonify(data)

    finally:
        cur.close()
        conn.close()

@app.route("/api/reportes/kilos-huerta")
def api_kilos_huerta():

    producto = session.get("producto", "mango")
    year=date.today().strftime("%Y")

    fecha_inicio = request.args.get("fecha_inicio")
    fecha_fin    = request.args.get("fecha_fin")

    filtros = []
    params = []

    if fecha_inicio:
        filtros.append("mc.dFecha >= %s")
        params.append(fecha_inicio)
    else:
        filtros.append("mc.dFecha >= %s")
        params.append(f'{year}-01-01')

    if fecha_fin:
        filtros.append("mc.dFecha <= %s")
        params.append(fecha_fin)
    else:
        filtros.append("mc.dFecha <= %s")
        params.append(f'{year}-12-31')

    where_sql = ""
    if filtros:
        where_sql = "AND " + " AND ".join(filtros)

    conn = get_connection()
    cur = conn.cursor()

    try:
        cur.execute(f"""
            SELECT 
                ch.cHuerta AS huerta,
                COALESCE(SUM(mc.nkilos_Primera), 0) AS primera,
                COALESCE(SUM(mc.nkilos_Segunda), 0) AS segunda,
                COALESCE(SUM(mc.nkilos_Tercera), 0) AS tercera,
                COALESCE(SUM(mc.nkilos_Deforme), 0) AS deforme,
                COALESCE(SUM(mc.nkilos_Maduro), 0) AS maduro
            FROM mov_campo mc
            LEFT JOIN cat_huertas ch ON mc.nHuerta = ch.nId
            WHERE mc.cProducto = '{producto.lower()}' {where_sql}
            GROUP BY ch.cHuerta
            ORDER BY COALESCE(SUM(mc.nkilos_total),0) DESC
        """, params)

        rows = cur.fetchall()

        data = []
        for r in rows:
            data.append({
                "huerta": r["huerta"],
                "primera": float(r["primera"]),
                "segunda": float(r["segunda"]),
                "tercera": float(r["tercera"]),
                "deforme": float(r["deforme"]),
                "maduro": float(r["maduro"]),
            })

        return jsonify(data)

    finally:
        cur.close()
        conn.close()

@app.route("/api/reportes/importes-huerta")
def api_importes_huerta():

    producto = session.get("producto", "mango")
    year=date.today().strftime("%Y")

    fecha_inicio = request.args.get("fecha_inicio")
    fecha_fin    = request.args.get("fecha_fin")

    filtros = []
    params = []

    if fecha_inicio:
        filtros.append("dFecha >= %s")
        params.append(fecha_inicio)
    else:
        filtros.append("dFecha >= %s")
        params.append(f'{year}-01-01')

    if fecha_fin:
        filtros.append("dFecha <= %s")
        params.append(fecha_fin)
    else:
        filtros.append("dFecha <= %s")
        params.append(f'{year}-12-31')

    where_sql = ""
    if filtros:
        where_sql = "WHERE " + " AND ".join(filtros)

    conn = get_connection()
    cur = conn.cursor()

    try:
        cur.execute(f"""
            SELECT 
                cHuerta AS huerta,
                SUM(MXN) AS MXN, 
                SUM(USD) AS USD 
            FROM rep_kilos_{producto.lower()}
            {where_sql}
            GROUP BY cHuerta
            ORDER BY (SUM(MXN) + SUM(USD)) DESC
        """,params)

        rows = cur.fetchall()

        data = []
        for r in rows:
            data.append({
                "huerta": r["huerta"],
                "MXN": float(r["MXN"]),
                "USD": float(r["USD"]),
            })

        return jsonify(data)

    finally:
        cur.close()
        conn.close()

@app.route("/api/reportes/ventas-huerta")
def api_ventas_huerta():

    producto = session.get("producto", "mango")
    year=date.today().strftime("%Y")

    fecha_inicio = request.args.get("fecha_inicio")
    fecha_fin    = request.args.get("fecha_fin")

    filtros = []
    params = []

    if fecha_inicio:
        filtros.append("dFecha >= %s")
        params.append(fecha_inicio)
    else:
        filtros.append("dFecha >= %s")
        params.append(f'{year}-01-01')

    if fecha_fin:
        filtros.append("dFecha <= %s")
        params.append(fecha_fin)
    else:
        filtros.append("dFecha <= %s")
        params.append(f'{year}-12-31')

    where_sql = ""
    if filtros:
        where_sql = "WHERE " + " AND ".join(filtros)

    conn = get_connection()
    cur = conn.cursor()

    try:
        cur.execute(f"""
            SELECT 
                cHuerta AS huerta,
                SUM(kilos_merma) AS Merma, 
                SUM(kilos_vendidos) AS Venta 
            FROM rep_kilos_{producto.lower()}
            {where_sql}
            GROUP BY cHuerta
            ORDER BY SUM(kilos_vendidos) DESC
        """,params)

        rows = cur.fetchall()

        data = []
        for r in rows:
            data.append({
                "huerta": r["huerta"],
                "merma": float(r["Merma"]),
                "venta": float(r["Venta"]),
            })

        return jsonify(data)

    finally:
        cur.close()
        conn.close()

@app.route("/api/reportes/rejas-cuadrilla")
def api_rejas_cuadrilla():

    producto = session.get("producto", "mango")
    year=date.today().strftime("%Y")

    fecha_inicio = request.args.get("fecha_inicio")
    fecha_fin    = request.args.get("fecha_fin")

    filtros = []
    params = []

    if fecha_inicio:
        filtros.append("mc.dFecha >= %s")
        params.append(fecha_inicio)
    else:
        filtros.append("mc.dFecha >= %s")
        params.append(f'{year}-01-01')

    if fecha_fin:
        filtros.append("mc.dFecha <= %s")
        params.append(fecha_fin)
    else:
        filtros.append("mc.dFecha <= %s")
        params.append(f'{year}-12-31')

    where_sql = ""
    if filtros:
        where_sql = "AND " + " AND ".join(filtros)

    conn = get_connection()
    cur = conn.cursor()

    try:
        cur.execute(f"""
            SELECT
                mc.nCuadrilla AS ncuadrilla, 
                ch.cCuadrilla AS cuadrilla,
                COALESCE(SUM(mc.nRejas_Primera), 0) AS primera,
                COALESCE(SUM(mc.nRejas_Segunda), 0) AS segunda,
                COALESCE(SUM(mc.nRejas_Tercera), 0) AS tercera,
                COALESCE(SUM(mc.nRejas_Deforme), 0) AS deforme,
                COALESCE(SUM(mc.nRejas_Maduro), 0) AS maduro
            FROM mov_campo mc
            LEFT JOIN cat_cuadrillas ch ON mc.nCuadrilla = ch.nId
            WHERE mc.cProducto = '{producto.lower()}' {where_sql}
            GROUP BY ch.cCuadrilla, mc.nCuadrilla
            ORDER BY COALESCE(SUM(mc.nTotal_rejas),0) DESC
        """, params)

        rows = cur.fetchall()

        data = []
        for r in rows:
            data.append({
                "cuadrilla": r["cuadrilla"],
                "ncuadrilla": int(r["ncuadrilla"]),
                "primera": float(r["primera"]),
                "segunda": float(r["segunda"]),
                "tercera": float(r["tercera"]),
                "deforme": float(r["deforme"]),
                "maduro": float(r["maduro"]),
            })

        return jsonify(data)

    finally:
        cur.close()
        conn.close()

@app.route("/api/reportes/raya-cuadrilla")
def api_raya_cuadrilla():

    producto = session.get("producto", "mango")
    year=date.today().strftime("%Y")

    fecha_inicio = request.args.get("fecha_inicio")
    fecha_fin    = request.args.get("fecha_fin")

    filtros = []
    params = []

    if fecha_inicio:
        filtros.append("mc.dFecha >= %s")
        params.append(fecha_inicio)
    else:
        filtros.append("mc.dFecha >= %s")
        params.append(f'{year}-01-01')

    if fecha_fin:
        filtros.append("mc.dFecha <= %s")
        params.append(fecha_fin)
    else:
        filtros.append("mc.dFecha <= %s")
        params.append(f'{year}-12-31')

    where_sql = ""
    if filtros:
        where_sql = "AND " + " AND ".join(filtros)

    conn = get_connection()
    cur = conn.cursor()

    try:
        cur.execute(f"""
            SELECT
                mc.nCuadrilla AS ncuadrilla, 
                ch.cCuadrilla AS cuadrilla,
                COALESCE(SUM(mc.nRejas_cosechadas)-SUM(mc.nRejas_Merma), 0) AS campo,
                COALESCE(SUM(mc.nRejas_Rendimiento), 0) AS rendimiento,
                COALESCE(SUM(mc.nRejas_Merma), 0) AS basura
            FROM mov_campo mc
            LEFT JOIN cat_cuadrillas ch ON mc.nCuadrilla = ch.nId
            WHERE mc.cProducto = '{producto.lower()}' {where_sql}
            GROUP BY ch.cCuadrilla, mc.nCuadrilla
            ORDER BY COALESCE(SUM(mc.nTotal_rejas),0) DESC
        """, params)

        rows = cur.fetchall()

        data = []
        for r in rows:
            data.append({
                "cuadrilla": r["cuadrilla"],
                "ncuadrilla": int(r["ncuadrilla"]),
                "campo": float(r["campo"]),
                "rendimiento": float(r["rendimiento"]),
                "basura": float(r["basura"]),
            })

        return jsonify(data)

    finally:
        cur.close()
        conn.close()

@app.route("/api/reportes/kilos-empacadora")
def api_kilos_empacadora():

    producto = session.get("producto", "mango")
    year=date.today().strftime("%Y")

    fecha_inicio = request.args.get("fecha_inicio")
    fecha_fin    = request.args.get("fecha_fin")

    filtros = []
    params = []

    if fecha_inicio:
        filtros.append("me.dFecha_venta >= %s")
        params.append(fecha_inicio)
    else:
        filtros.append("me.dFecha_venta >= %s")
        params.append(f'{year}-01-01')

    if fecha_fin:
        filtros.append("me.dFecha_venta <= %s")
        params.append(fecha_fin)
    else:
        filtros.append("me.dFecha_venta <= %s")
        params.append(f'{year}-12-31')

    where_sql = ""
    if filtros:
        where_sql = "AND " + " AND ".join(filtros)

    conn = get_connection()
    cur = conn.cursor()

    try:
        cur.execute(f"""
            SELECT 
                cc.cNombre AS empacadora,
                SUM(CASE WHEN cp.cProducto_Campo = 'PRIMERA' THEN
                mec.nKilos ELSE 0 END) AS primera,
                SUM(CASE WHEN cp.cProducto_Campo = 'SEGUNDA' THEN
                mec.nKilos ELSE 0 END) AS segunda,
                SUM(CASE WHEN cp.cProducto_Campo = 'TERCERA' THEN
                mec.nKilos ELSE 0 END) AS tercera,
                SUM(CASE WHEN cp.cProducto_Campo = 'MADURO' THEN
                mec.nKilos ELSE 0 END) AS maduro,
                SUM(CASE WHEN cp.cProducto_Campo = 'LACRADO' THEN
                mec.nKilos ELSE 0 END) AS deforme
            FROM mov_empacadoras_det mec
            LEFT JOIN cat_productos cp ON mec.nProducto_Id=cp.nId
            LEFT JOIN mov_empacadoras me ON mec.nVenta_Id=me.nId
            LEFT JOIN cat_clientes cc ON me.nEmpacadoras_Id = cc.nid
            WHERE mec.cProducto = '{producto.lower()}' {where_sql}
            GROUP BY cc.cnombre
            ORDER BY COALESCE(SUM(mec.nkilos),0) DESC
        """, params)

        rows = cur.fetchall()
        data = []
        for r in rows:
            data.append({
                "empacadora": r["empacadora"],
                "primera": float(r["primera"]),
                "segunda": float(r["segunda"]),
                "tercera": float(r["tercera"]),
                "deforme": float(r["deforme"]),
                "maduro": float(r["maduro"]),
            })

        return jsonify(data)

    finally:
        cur.close()
        conn.close()

@app.route("/api/reportes/ventas-empacadora")
def api_ventas_empacadora():

    producto = session.get("producto", "mango")
    year=date.today().strftime("%Y")

    fecha_inicio = request.args.get("fecha_inicio")
    fecha_fin    = request.args.get("fecha_fin")

    filtros = []
    params = []

    if fecha_inicio:
        filtros.append("ee.dFecha_venta >= %s")
        params.append(fecha_inicio)
    else:
        filtros.append("ee.dFecha_venta >= %s")
        params.append(f'{year}-01-01')

    if fecha_fin:
        filtros.append("ee.dFecha_venta <= %s")
        params.append(fecha_fin)
    else:
        filtros.append("ee.dFecha_venta <= %s")
        params.append(f'{year}-12-31')

    where_sql = ""
    if filtros:
        where_sql = "AND " + " AND ".join(filtros)

    conn = get_connection()
    cur = conn.cursor()

    try:
        cur.execute(f"""
        SELECT Cliente AS cliente, SUM(mxn) AS 'MXN', SUM(dolar) AS 'USD'
        FROM (
            SELECT ccc.cNombre AS Cliente, e.nRejas AS rejas, nKilos, 
            CASE WHEN ccc.lDolar='1' THEN (e.nImporte) ELSE 0 end AS dolar,
            CASE WHEN ccc.lDolar='0' THEN (e.nImporte) ELSE 0 end AS mxn
            FROM mov_empacadoras_det AS e
            LEFT JOIN cat_productos AS p ON e.nProducto_Id=p.nId
            LEFT JOIN mov_empacadoras AS ee ON e.nVenta_Id=ee.nId
            LEFT JOIN cat_clientes AS ccc ON ee.nEmpacadoras_Id=ccc.nid
            LEFT JOIN cat_dolar AS md ON ee.dfecha_venta=md.dFecha
            WHERE p.cTipo_Producto='{producto.lower()}' {where_sql}
            ) AS t
        GROUP BY CLIENTE
        ORDER BY SUM(MXN+ DOLAR) DESC
        """, params)

        rows = cur.fetchall()

        data = []
        for r in rows:
            data.append({
                "cliente": r["cliente"],
                "MXN": float(r["MXN"]),
                "USD": float(r["USD"]),
            })

        return jsonify(data)

    finally:
        cur.close()
        conn.close()

@app.route("/api/reportes/kilos-cliente")
def api_kilos_cliente():
    producto = session.get("producto", "mango")
    year = date.today().strftime("%Y")

    fecha_inicio = request.args.get("fecha_inicio")
    fecha_fin    = request.args.get("fecha_fin")

    filtros = []
    params = [producto.lower()]  # primer parámetro para producto

    if fecha_inicio:
        filtros.append("me.dFecha_venta >= %s")
        params.append(fecha_inicio)
    else:
        filtros.append("me.dFecha_venta >= %s")
        params.append(f'{year}-01-01')

    if fecha_fin:
        filtros.append("me.dFecha_venta <= %s")
        params.append(fecha_fin)
    else:
        filtros.append("me.dFecha_venta <= %s")
        params.append(f'{year}-12-31')

    where_sql = ""
    if filtros:
        where_sql = "AND " + " AND ".join(filtros)

    conn = get_connection()
    cur = conn.cursor()

    try:
        query = f"""
            SELECT 
                cc.cNombre AS cliente,
                SUM(CASE WHEN cp.cProducto_Campo = 'PRIMERA' THEN mec.nKilos ELSE 0 END) AS primera,
                SUM(CASE WHEN cp.cProducto_Campo = 'SEGUNDA' THEN mec.nKilos ELSE 0 END) AS segunda,
                SUM(CASE WHEN cp.cProducto_Campo = 'TERCERA' THEN mec.nKilos ELSE 0 END) AS tercera,
                SUM(CASE WHEN cp.cProducto_Campo = 'MADURO' THEN mec.nKilos ELSE 0 END) AS maduro,
                SUM(CASE WHEN cp.cProducto_Campo = 'LACRADO' THEN mec.nKilos ELSE 0 END) AS deforme
            FROM mov_clientes_det mec
            LEFT JOIN cat_productos cp ON mec.nProducto_Id = cp.nId
            LEFT JOIN mov_clientes me ON mec.nVenta_Id = me.nId
            LEFT JOIN cat_clientes cc ON me.nClientes_Id = cc.nid
            WHERE mec.cProducto = %s {where_sql}
            GROUP BY cc.cNombre
            ORDER BY SUM(mec.nKilos) DESC
        """
        cur.execute(query, params)
        rows = cur.fetchall()

        data = []
        for r in rows:
            data.append({
                "cliente": r["cliente"],
                "primera": float(r["primera"]),
                "segunda": float(r["segunda"]),
                "tercera": float(r["tercera"]),
                "deforme": float(r["deforme"]),
                "maduro": float(r["maduro"]),
            })

        return jsonify(data)

    finally:
        cur.close()
        conn.close()

@app.route("/api/reportes/ventas-cliente")
def api_ventas_cliente():

    producto = session.get("producto", "mango")
    year=date.today().strftime("%Y")

    fecha_inicio = request.args.get("fecha_inicio")
    fecha_fin    = request.args.get("fecha_fin")

    filtros = []
    params = []

    if fecha_inicio:
        filtros.append("cc.dFecha_venta >= %s")
        params.append(fecha_inicio)
    else:
        filtros.append("cc.dFecha_venta >= %s")
        params.append(f'{year}-01-01')

    if fecha_fin:
        filtros.append("cc.dFecha_venta <= %s")
        params.append(fecha_fin)
    else:
        filtros.append("cc.dFecha_venta <= %s")
        params.append(f'{year}-12-31')

    where_sql = ""
    if filtros:
        where_sql = "AND " + " AND ".join(filtros)

    conn = get_connection()
    cur = conn.cursor()

    try:

        cur.execute(f"""
        SELECT Cliente AS cliente, SUM(mxn) AS 'MXN', SUM(dolar) AS 'USD'
        FROM (
        SELECT ccc.cNombre AS Cliente,c.nRejas AS rejas, nKilos, 
        CASE WHEN ccc.lDolar='1' then c.nImporte ELSE 0 end AS dolar,
        CASE WHEN ccc.lDolar='0' then c.nImporte ELSE 0 end AS mxn
        FROM mov_clientes_det AS c
        LEFT JOIN cat_productos AS p ON c.nProducto_Id=p.nId
        LEFT JOIN mov_clientes AS cc ON c.nVenta_Id=cc.nId
        LEFT JOIN cat_clientes AS ccc ON cc.nClientes_Id=ccc.nid
        LEFT JOIN cat_dolar AS md ON cc.dfecha_venta =md.dFecha
        WHERE p.cTipo_Producto ='{producto.lower()}' {where_sql}
        ) AS T
        GROUP BY Cliente
        ORDER BY SUM(mxn + dolar) DESC
        """, params)

        rows = cur.fetchall()

        data = []
        for r in rows:
            data.append({
                "cliente": r["cliente"],
                "MXN": float(r["MXN"]),
                "USD": float(r["USD"]),
            })

        return jsonify(data)

    finally:
        cur.close()
        conn.close()

@app.route("/api/reportes/huertas-clientes")
def api_huertas_clientes():

    producto = session.get("producto", "mango")
    year=date.today().strftime("%Y")

    fecha_inicio = request.args.get("fecha_inicio")
    fecha_fin    = request.args.get("fecha_fin")

    filtros = []
    params = []

    if fecha_inicio:
        filtros.append("me.dFecha_venta >= %s")
        params.append(fecha_inicio)
    else:
        filtros.append("me.dFecha_venta >= %s")
        params.append(f'{year}-01-01')

    if fecha_fin:
        filtros.append("me.dFecha_venta <= %s")
        params.append(fecha_fin)
    else:
        filtros.append("me.dFecha_venta <= %s")
        params.append(f'{year}-12-31')

    where_sql = ""
    if filtros:
        where_sql = "AND " + " AND ".join(filtros)

    conn = get_connection()
    cur = conn.cursor()

    try:
        cur.execute(f"""
            SELECT 
                cc.cNombre AS empacadora,
                SUM(CASE WHEN cp.cProducto_Campo = 'PRIMERA' THEN
                mec.nKilos ELSE 0 END) AS primera,
                SUM(CASE WHEN cp.cProducto_Campo = 'SEGUNDA' THEN
                mec.nKilos ELSE 0 END) AS segunda,
                SUM(CASE WHEN cp.cProducto_Campo = 'TERCERA' THEN
                mec.nKilos ELSE 0 END) AS tercera,
                SUM(CASE WHEN cp.cProducto_Campo = 'MADURO' THEN
                mec.nKilos ELSE 0 END) AS maduro,
                SUM(CASE WHEN cp.cProducto_Campo = 'LACRADO' THEN
                mec.nKilos ELSE 0 END) AS deforme
            FROM mov_empacadoras_det mec
            LEFT JOIN cat_productos cp ON mec.nProducto_Id=cp.nId
            LEFT JOIN mov_empacadoras me ON mec.nVenta_Id=me.nId
            LEFT JOIN cat_clientes cc ON me.nEmpacadoras_Id = cc.nid
            WHERE mec.cProducto = '{producto.lower()}' {where_sql}
            GROUP BY cc.cnombre
            ORDER BY COALESCE(SUM(mec.nkilos),0) DESC
        """, params)

        rows = cur.fetchall()
        data = []
        for r in rows:
            data.append({
                "empacadora": r["empacadora"],
                "primera": float(r["primera"]),
                "segunda": float(r["segunda"]),
                "tercera": float(r["tercera"]),
                "deforme": float(r["deforme"]),
                "maduro": float(r["maduro"]),
            })

        return jsonify(data)

    finally:
        cur.close()
        conn.close()

@app.route("/api/reportes/pagos")
def api_pagos():

    producto = session.get("producto", "mango")
    year=date.today().strftime("%Y")

    fecha_inicio = request.args.get("fecha_inicio")
    fecha_fin    = request.args.get("fecha_fin")

    filtros = []
    params = []

    if fecha_inicio:
        filtros.append("ee.dFecha_venta >= %s")
        params.append(fecha_inicio)
    else:
        filtros.append("ee.dFecha_venta >= %s")
        params.append(f'{year}-01-01')

    if fecha_fin:
        filtros.append("ee.dFecha_venta <= %s")
        params.append(fecha_fin)
    else:
        filtros.append("ee.dFecha_venta <= %s")
        params.append(f'{year}-12-31')

    where_sql = ""
    if filtros:
        where_sql = "AND " + " AND ".join(filtros)

    conn = get_connection()
    cur = conn.cursor()

    try:
        cur.execute(f"""
        SELECT Cliente AS cliente, SUM(mxn) AS 'MXN', SUM(dolar) AS 'USD'
        FROM (
            SELECT ccc.cNombre AS Cliente, e.nRejas AS rejas, nKilos, 
            CASE WHEN ccc.lDolar='1' THEN (e.nImporte) ELSE 0 end AS dolar,
            CASE WHEN ccc.lDolar='0' THEN (e.nImporte) ELSE 0 end AS mxn
            FROM mov_empacadoras_det AS e
            LEFT JOIN cat_productos AS p ON e.nProducto_Id=p.nId
            LEFT JOIN mov_empacadoras AS ee ON e.nVenta_Id=ee.nId
            LEFT JOIN cat_clientes AS ccc ON ee.nEmpacadoras_Id=ccc.nid
            LEFT JOIN cat_dolar AS md ON ee.dfecha_venta=md.dFecha
            WHERE p.cTipo_Producto='{producto.lower()}' {where_sql}
            ) AS t
        GROUP BY CLIENTE
        ORDER BY SUM(MXN+ DOLAR) DESC
        """, params)

        rows = cur.fetchall()

        data = []
        for r in rows:
            data.append({
                "cliente": r["cliente"],
                "MXN": float(r["MXN"]),
                "USD": float(r["USD"]),
            })

        return jsonify(data)

    finally:
        cur.close()
        conn.close()

#------------------REPORTES PASTEL------------------#
@app.route("/reportes/huerta-detalle")
def huerta_detalle():

    if 'user_id' not in session:
        return redirect(url_for('login'))
    rol = session['rol']
    reporte = session.get("reporte")

    huerta = request.args.get("huerta")
    kilos  = request.args.get("kilos")  # flag si vienes de kilos
    cuadrillas = request.args.get("cuadrilla")  # flag si vienes de cuadrillas
    campo = request.args.get("campo")  # flag si vienes de campo

    return render_template(
        "reporte_huerta_pastel.html",
        huerta=huerta,
        kilos=kilos,
        cuadrillas=cuadrillas,
        campo=campo,
        menu="reportes",
        rol=rol,
        reporte=reporte,
        user=session['usuario']
    )

#--------------------APIS PASTEL--------------------#
@app.route("/api/reportes/kilos-huerta-pie")
def api_kilos_huerta_pie():

    huerta = request.args.get("huerta")
    producto = session.get("producto", "mango")
    year=date.today().strftime("%Y")


    conn = get_connection()
    cur = conn.cursor()

    cur.execute(f"""
        SELECT
            SUM(mc.nkilos_Primera) AS primera,
            SUM(mc.nkilos_Segunda) AS segunda,
            SUM(mc.nkilos_Tercera) AS tercera,
            SUM(mc.nkilos_Deforme) AS deforme,
            SUM(mc.nkilos_Maduro)  AS maduro
        FROM mov_campo mc
        JOIN cat_huertas ch ON mc.nHuerta = ch.nId
        WHERE ch.cHuerta = %s and mc.cProducto = '{producto.lower()}'
        AND mc.dFecha >= '{year}-01-01' AND dFecha<= '{year}-12-31'
    """, (huerta,))

    r = cur.fetchone()
    cur.close()
    conn.close()

    return jsonify({
        "primera": float(r["primera"] or 0),
        "segunda": float(r["segunda"] or 0),
        "tercera": float(r["tercera"] or 0),
        "deforme": float(r["deforme"] or 0),
        "maduro":  float(r["maduro"] or 0),
    })

@app.route("/api/reportes/rejas-campo-pie")
def api_rejas_campo_pie():

    campo = request.args.get("campo")
    producto = session.get("producto", "mango")
    year=date.today().strftime("%Y")


    conn = get_connection()
    cur = conn.cursor()

    cur.execute(f"""
        SELECT 
            COALESCE(SUM(mc.nrejas_rendimiento), 0) AS rendimiento,
            COALESCE(SUM(mc.nrejas_cosechadas), 0) AS campo,
            COALESCE(SUM(mc.nrejas_merma), 0) AS basura
        FROM mov_campo mc
        LEFT JOIN cat_huertas ch ON mc.nHuerta = ch.nId
        WHERE ch.cHuerta = %s and mc.cProducto = '{producto.lower()}'
        AND mc.dFecha >= '{year}-01-01' AND dFecha<= '{year}-12-31'
    """, (campo,))

    r = cur.fetchone()
    cur.close()
    conn.close()

    return jsonify({
        "rendimiento": float(r["rendimiento"] or 0),
        "campo": float(r["campo"] or 0),
        "basura": float(r["basura"] or 0),
    })

@app.route("/api/reportes/rejas-cuadrilla-pie")
def api_rejas_cuadrilla_pie():

    cuadrillas = request.args.get("cuadrilla")
    producto = session.get("producto", "mango")
    year=date.today().strftime("%Y")


    conn = get_connection()
    cur = conn.cursor()

    cur.execute(f"""
        SELECT 
            ch.cCuadrilla AS cuadrilla,
            COALESCE(SUM(mc.nRejas_Primera), 0) AS primera,
            COALESCE(SUM(mc.nRejas_Segunda), 0) AS segunda,
            COALESCE(SUM(mc.nRejas_Tercera), 0) AS tercera,
            COALESCE(SUM(mc.nRejas_Deforme), 0) AS deforme,
            COALESCE(SUM(mc.nRejas_Maduro), 0) AS maduro
        FROM mov_campo mc
        LEFT JOIN cat_cuadrillas ch ON mc.nCuadrilla = ch.nId
        WHERE mc.cProducto = '{producto.lower()}' AND ch.cCuadrilla = %s 
        AND mc.dFecha >= '{year}-01-01' AND dFecha<= '{year}-12-31'
    """, (cuadrillas,))

    r = cur.fetchone()

    cur.close()
    conn.close()

    return jsonify({
        "primera": float(r["primera"] or 0),
        "segunda": float(r["segunda"] or 0),
        "tercera": float(r["tercera"] or 0),
        "deforme": float(r["deforme"] or 0),
        "maduro":  float(r["maduro"] or 0),
    })

#-----------------REPORTES BARRAS---------------------#
@app.route("/reportes/barras")
def barras():

    if 'user_id' not in session:
        return redirect(url_for('login'))
    rol=session['rol']
    tipo = request.args.get("tipo")
    reporte = session.get("reporte")

    return render_template(
        "reporte_huerta_barra.html",
        tipo=tipo,
        menu="reportes",
        rol=rol,
        user=session['usuario'],
        reporte=reporte
    )

#---------------------APIS COLUMNAS---------------------#
@app.route("/api/reportes/kilos-campo-pie")
def api_kilos_campo_pie():
    producto = session.get("producto", "mango")
    year=date.today().strftime("%Y")

    fecha_inicio = request.args.get("fecha_inicio")
    fecha_fin    = request.args.get("fecha_fin")

    filtros = []
    params = []

    if fecha_inicio:
        filtros.append("mc.dFecha >= %s")
        params.append(fecha_inicio)
    else:
        filtros.append("mc.dFecha >= %s")
        params.append(f'{year}-01-01')

    if fecha_fin:
        filtros.append("mc.dFecha <= %s")
        params.append(fecha_fin)
    else:
        filtros.append("mc.dFecha <= %s")
        params.append(f'{year}-12-31')

    where_sql = ""
    if filtros:
        where_sql = "AND " + " AND ".join(filtros)

    conn = get_connection()
    cur = conn.cursor()

    try:
        cur.execute(f"""
            SELECT 
                ch.cHuerta AS huerta,
                COALESCE(SUM(mc.nrejas_rendimiento), 0) AS rendimiento,
                COALESCE(SUM(mc.nrejas_cosechadas), 0) AS campo
            FROM mov_campo mc
            LEFT JOIN cat_huertas ch ON mc.nHuerta = ch.nId
            WHERE mc.cProducto = '{producto.lower()}' {where_sql}
            GROUP BY ch.cHuerta
            ORDER BY COALESCE(SUM(mc.nTotal_rejas),0) DESC
        """, params)

        rows = cur.fetchall()

        data = []
        for r in rows:
            data.append({
                "huerta": r["huerta"],
                "rendimiento": float(r["rendimiento"]),
                "campo": float(r["campo"]),
            })

        return jsonify(data)

    finally:
        cur.close()
        conn.close()

#---------------------CATALOGOS---------------------#
@app.route('/huertas')
def huertas():
    if 'user_id' not in session:
        return redirect(url_for('login'))
    rol = session.get('rol')

    fecha_hoy=date.today().strftime("%d/%m/%Y")
    year=date.today().strftime("%Y")

    user=session['usuario']

    conn = get_connection()
    cur = conn.cursor()

    # HUERTAS
    cur.execute(f"""
    SELECT *
    FROM cat_huertas
    """)

    huertas = cur.fetchall()

    cur.close()
    conn.close()

    return render_template('huertas.html', huertas=huertas, user=user,
                           fecha=fecha_hoy, year=year, menu="catalogos", rol=rol)

@app.route("/huerta/editar/<int:id>", methods=["GET", "POST"])
def editar_huerta(id):
    if 'user_id' not in session:
        return redirect(url_for('login'))
    rol = session.get('rol')

    user=session['usuario']

    conn = get_connection()
    cur = conn.cursor()

    # =========================
    # POST → actualizar huerta
    # =========================
    if request.method == "POST":
        cNombre = request.form.get("cNombre")

        if not cNombre or len(cNombre) > 100:
            return jsonify({"ok": False, "error": "Nombre inválido"}), 400

        try:
            cur.execute("""
                UPDATE cat_huertas
                SET
                    cHuerta = %s
                WHERE nId = %s
            """, (
                cNombre,
                id
            ))
            conn.commit()
            return jsonify({"ok": True})

        except Exception as e:
            # Si es duplicado UNIQUE, MySQL devuelve el código 1062
            if hasattr(e, 'args') and e.args[0] == 1062:
                return jsonify({"ok": False, "error": f"La huerta '{cNombre}' ya existe"}), 400
            return jsonify({"ok": False, "error": str(e)}), 500

        finally:
            cur.close()
            conn.close()

    # =========================
    # GET → cargar cliente
    # =========================
    cur.execute("""
        SELECT *
        FROM cat_huertas
        WHERE nId = %s
    """, (id,))

    huerta = cur.fetchone()

    if not huerta:
        cur.close()
        conn.close()
        abort(404)

    cur.close()
    conn.close()

    return render_template(
        "huerta_edicion.html", huerta=huerta, menu="catalogos", user=user, rol=rol
    )

@app.route("/huerta/nuevo", methods=["GET", "POST"])
def nueva_huerta():
    if 'user_id' not in session:
        return redirect(url_for('login'))

    user=session['usuario']
    rol = session.get('rol')
    year=date.today().strftime("%Y")


    if request.method == "POST":

        cHuerta = request.form.get("cNombre")

        if not cHuerta or len(cHuerta) > 100:
            return jsonify({"ok": False, "error": "Nombre inválido"}), 400

        try:
            conn = get_connection()
            cur = conn.cursor()

            cur.execute("""
                INSERT INTO cat_huertas (
                    cHuerta
                ) VALUES (%s)
            """, (
                cHuerta
            ))

            conn.commit()
            return jsonify({"ok": True})

        except Exception as e:
            # Si es duplicado UNIQUE, MySQL devuelve el código 1062
            if hasattr(e, 'args') and e.args[0] == 1062:
                return jsonify({"ok": False, "error": f"La huerta '{cHuerta}' ya existe"}), 400
            return jsonify({"ok": False, "error": str(e)}), 500

        finally:
            cur.close()
            conn.close()

    return render_template(
        "huerta_nuevo.html", menu="catalogos", user=user, rol=rol
    )

@app.route('/cuadrillas')
def cuadrillas():
    if 'user_id' not in session:
        return redirect(url_for('login'))
    rol = session.get('rol')

    fecha_hoy=date.today().strftime("%d/%m/%Y")
    year=date.today().strftime("%Y")

    user=session['usuario']

    conn = get_connection()
    cur = conn.cursor()

    # CUADRILLAS
    cur.execute(f"""
    SELECT *
    FROM cat_cuadrillas
    """)

    cuadrillas = cur.fetchall()

    cur.close()
    conn.close()

    return render_template('cuadrilla.html', cuadrillas=cuadrillas, user=user,
                           fecha=fecha_hoy, year=year, menu="catalogos", rol=rol)

@app.route("/cuadrillas/editar/<int:id>", methods=["GET", "POST"])
def editar_cuadrillas(id):
    if 'user_id' not in session:
        return redirect(url_for('login'))
    rol = session.get('rol')

    user=session['usuario']

    conn = get_connection()
    cur = conn.cursor()

    # =========================
    # POST → actualizar cuadrilla
    # =========================
    if request.method == "POST":
        cCuadrilla = request.form.get("cCuadrilla")

        if not cCuadrilla or len(cCuadrilla) > 100:
            return jsonify({"ok": False, "error": "Nombre inválido"}), 400

        try:
            cur.execute("""
                UPDATE cat_cuadrillas
                SET
                    cCuadrilla = %s
                WHERE nId = %s
            """, (
                cCuadrilla,
                id
            ))
            conn.commit()
            return jsonify({"ok": True})

        except Exception as e:
            # Si es duplicado UNIQUE, MySQL devuelve el código 1062
            if hasattr(e, 'args') and e.args[0] == 1062:
                return jsonify({"ok": False, "error": f"La cuadrilla '{cCuadrilla}' ya existe"}), 400
            return jsonify({"ok": False, "error": str(e)}), 500

        finally:
            cur.close()
            conn.close()

    # =========================
    # GET → cargar cuadrilla
    # =========================
    cur.execute("""
        SELECT *
        FROM cat_cuadrillas
        WHERE nId = %s
    """, (id,))

    cuadrilla = cur.fetchone()

    if not cuadrilla:
        cur.close()
        conn.close()
        abort(404)

    cur.close()
    conn.close()

    return render_template(
        "cuadrilla_edicion.html", cuadrilla=cuadrilla, menu="catalogos", user=user, rol=rol
    )

@app.route("/cuadrillas/nuevo", methods=["GET", "POST"])
def nueva_cuadrillas():
    if 'user_id' not in session:
        return redirect(url_for('login'))

    user=session['usuario']
    year=date.today().strftime("%Y")
    rol = session.get('rol')


    if request.method == "POST":

        cCuadrilla = request.form.get("cNombre")

        if not cCuadrilla or len(cCuadrilla) > 100:
            return jsonify({"ok": False, "error": "Nombre inválido"}), 400

        try:
            conn = get_connection()
            cur = conn.cursor()

            cur.execute("""
                INSERT INTO cat_cuadrillas (
                    cCuadrilla
                ) VALUES (%s)
            """, (
                cCuadrilla
            ))

            conn.commit()
            return jsonify({"ok": True})

        except Exception as e:
            # Si es duplicado UNIQUE, MySQL devuelve el código 1062
            if hasattr(e, 'args') and e.args[0] == 1062:
                return jsonify({"ok": False, "error": f"La cuadrilla '{cCuadrilla}' ya existe"}), 400
            return jsonify({"ok": False, "error": str(e)}), 500

        finally:
            cur.close()
            conn.close()

    return render_template(
        "cuadrilla_nuevo.html", menu="catalogos", user=user, rol=rol, year=year
    )

@app.route('/productos')
def productos():
    if 'user_id' not in session:
        return redirect(url_for('login'))

    fecha_hoy=date.today().strftime("%d/%m/%Y")
    year=date.today().strftime("%Y")
    rol = session.get('rol')

    user=session['usuario']

    conn = get_connection()
    cur = conn.cursor()

    # PRODUCTOS
    cur.execute(f"""
    SELECT cp.nId AS nId, cDescripcion, cTipo_Producto, cClasificacion, nPeso_Reja, cNombre
    FROM cat_productos AS cp
    LEFT JOIN cat_clientes AS cc ON cp.nClienteId=cc.nid
    ORDER BY cNombre, nId
    """)

    productos = cur.fetchall()

    cur.close()
    conn.close()

    return render_template('producto.html', productos=productos, user=user,
                           fecha=fecha_hoy, year=year, menu="catalogos", rol=rol)

@app.route("/productos/editar/<int:id>", methods=["GET", "POST"])
def editar_productos(id):
    if 'user_id' not in session:
        return redirect(url_for('login'))

    user=session['usuario']
    rol = session.get('rol')

    conn = get_connection()
    cur = conn.cursor()

    # =========================
    # POST → actualizar producto
    # =========================
    if request.method == "POST":
        cProducto = request.form.get("cProducto")
        cCliente= request.form.get("cCliente")
        nPeso_Reja= request.form.get("peso")
        cTipo_Producto= request.form.get("cTipo")
        cCampo= request.form.get("cCampo")
        cClasificacion= request.form.get("cClasificacion")

        if not cProducto or len(cProducto) > 100:
            return jsonify({"ok": False, "error": "Nombre inválido"}), 400

        try:
            cur.execute("""
                UPDATE cat_productos
                SET
                cDescripcion = %s
                , nClienteId = %s
                , nPeso_Reja = %s
                , cTipo_Producto = %s
                , cProducto_Campo = %s
                , cClasificacion = %s
                WHERE nId = %s
            """, (
                cProducto,
                cCliente,
                nPeso_Reja,
                cTipo_Producto,
                cCampo,
                cClasificacion,
                id
            ))
            conn.commit()
            return jsonify({"ok": True})

        except Exception as e:
            # Si es duplicado UNIQUE, MySQL devuelve el código 1062
            if hasattr(e, 'args') and e.args[0] == 1062:
                return jsonify({"ok": False, "error": f"El producto '{cProducto}' ya existe"}), 400
            return jsonify({"ok": False, "error": str(e)}), 500

        finally:
            cur.close()
            conn.close()

    # =========================
    # GET → cargar cuadrilla
    # =========================
    cur.execute("""
        SELECT
            nId,
            cDescripcion,
            nClienteId,
            nPeso_Reja,
            cTipo_Producto,
            cClasificacion,
            cProducto_Campo as Campo
        FROM cat_productos
        WHERE nId = %s
    """, (id,))

    producto = cur.fetchone()

    if not producto:
        cur.close()
        conn.close()
        abort(404)

    cur.execute("SELECT nId, cTipo, cNombre, lDolar FROM cat_clientes ORDER BY cNombre")
    clientes = cur.fetchall()

    cur.close()
    conn.close()

    return render_template(
        "producto_edicion.html", producto=producto, menu="catalogos", user=user, clientes=clientes, rol=rol
    )

@app.route("/productos/nuevo", methods=["GET", "POST"])
def nuevo_productos():
    if 'user_id' not in session:
        return redirect(url_for('login'))

    user=session['usuario']
    year=date.today().strftime("%Y")
    rol = session.get('rol')


    if request.method == "POST":

        cDescripcion = request.form.get("cNombre")
        cCliente= request.form.get("cCliente")
        nPeso_Reja= request.form.get("peso")
        cTipo_Producto= request.form.get("cTipo")
        cClasificacion= request.form.get("cClasificacion")
        cProducto_Campo= request.form.get("cCampo")

        if not cDescripcion or len(cDescripcion) > 100:
            return jsonify({"ok": False, "error": "Nombre inválido"}), 400
        
        if not nPeso_Reja or not nPeso_Reja.isdigit() or int(nPeso_Reja)<=0:
            return jsonify({"ok": False, "error": "Peso inválido"}), 400

        try:
            conn = get_connection()
            cur = conn.cursor()

            #2 Insertar producto
            cur.execute("""
                INSERT INTO cat_productos (
                    cDescripcion,
                    nClienteId,
                    nPeso_Reja,
                    cTipo_Producto,
                    cClasificacion,
                    cProducto_Campo
                ) VALUES (%s, %s, %s, %s, %s, %s)
            """, (
                cDescripcion,
                cCliente,
                nPeso_Reja,
                cTipo_Producto,
                cClasificacion,
                cProducto_Campo
            ))

            conn.commit()
            return jsonify({"ok": True})

        except Exception as e:
            # Si es duplicado UNIQUE, MySQL devuelve el código 1062
            if hasattr(e, 'args') and e.args[0] == 1062:
                return jsonify({"ok": False, "error": f"Ya existe un {cDescripcion} asociado al cliente"}), 400
            return jsonify({"ok": False, "error": str(e)}), 500

        finally:
            cur.close()
            conn.close()

    # GET
    conn = get_connection()
    cur = conn.cursor()

    cur.execute("SELECT nId, cTipo, cNombre, lDolar FROM cat_clientes ORDER BY cNombre")
    clientes = cur.fetchall()

    return render_template(
        "producto_nuevo.html", menu="catalogos", user=user, clientes=clientes, rol=rol, year=year
    )

@app.route('/clientes')
def clientes():
    if 'user_id' not in session:
        return redirect(url_for('login'))

    fecha_hoy=date.today().strftime("%d/%m/%Y")
    year=date.today().strftime("%Y")
    rol = session.get('rol')

    user=session['usuario']

    conn = get_connection()
    cur = conn.cursor()

    # CLIENTES
    cur.execute(f"""
    SELECT
        nId AS nId, 
        cNombre AS Clientes,
        cTipo AS Tipo,
        lDolar AS Dolar
    FROM cat_clientes
    ORDER BY cNombre
    """)

    clientes = cur.fetchall()

    cur.close()
    conn.close()

    return render_template('clientes.html', clientes=clientes, user=user,
                           fecha=fecha_hoy, year=year, menu="catalogos", rol=rol)

@app.route("/cliente/editar/<int:id>", methods=["GET", "POST"])
def editar_cliente(id):
    if 'user_id' not in session:
        return redirect(url_for('login'))

    user=session['usuario']
    rol = session.get('rol')
    year=date.today().strftime("%Y")

    conn = get_connection()
    cur = conn.cursor()

    # =========================
    # POST → actualizar corte
    # =========================
    if request.method == "POST":
        cNombre = request.form.get("cNombre")
        cTipo   = request.form.get("cTipo")
        lDolar  = request.form.get("lDolar")

        if not cNombre or len(cNombre) > 100:
            return jsonify({"ok": False, "error": "Nombre inválido"}), 400

        if cTipo not in ("Clientes", "Empacadoras"):
            return jsonify({"ok": False, "error": "Tipo inválido"}), 400

        try:
            cur.execute("""
                UPDATE cat_clientes
                SET
                    cNombre = %s,
                    cTipo = %s,
                    lDolar = %s
                WHERE nId = %s
            """, (
                cNombre,
                cTipo,
                lDolar,
                id
            ))
            conn.commit()
            return jsonify({"ok": True})

        except Exception as e:
            # Si es duplicado UNIQUE, MySQL devuelve el código 1062
            if hasattr(e, 'args') and e.args[0] == 1062:
                return jsonify({"ok": False, "error": f"El cliente '{cNombre}' ya existe como '{cTipo}'"}), 400
            return jsonify({"ok": False, "error": str(e)}), 500

        finally:
            cur.close()
            conn.close()

    # =========================
    # GET → cargar cliente
    # =========================
    cur.execute("""
        SELECT *
        FROM cat_clientes
        WHERE nId = %s
    """, (id,))

    cliente = cur.fetchone()

    if not cliente:
        cur.close()
        conn.close()
        abort(404)

    cur.close()
    conn.close()

    return render_template(
        "cliente_edicion.html", cliente=cliente, menu="catalogos", user=user, rol=rol, year=year
    )

@app.route("/cliente/nuevo", methods=["GET", "POST"])
def nuevo_cliente():
    if 'user_id' not in session:
        return redirect(url_for('login'))

    user=session['usuario']
    year=date.today().strftime("%Y")
    rol = session.get('rol')


    if request.method == "POST":

        cNombre = request.form.get("cNombre")
        cTipo   = request.form.get("cTipo")
        lDolar  = request.form.get("lDolar")

        if not cNombre or len(cNombre) > 100:
            return jsonify({"ok": False, "error": "Nombre inválido"}), 400

        if cTipo not in ("Clientes", "Empacadoras"):
            return jsonify({"ok": False, "error": "Tipo inválido"}), 400

        try:
            conn = get_connection()
            cur = conn.cursor()

            cur.execute("""
                INSERT INTO cat_clientes (
                    cNombre, cTipo, lDolar
                ) VALUES (%s,%s,%s)
            """, (
                cNombre,
                cTipo,
                lDolar
            ))

            conn.commit()
            return jsonify({"ok": True})

        except Exception as e:
            # Si es duplicado UNIQUE, MySQL devuelve el código 1062
            if hasattr(e, 'args') and e.args[0] == 1062:
                return jsonify({"ok": False, "error": f"El cliente '{cNombre}' ya existe como '{cTipo}'"}), 400
            return jsonify({"ok": False, "error": str(e)}), 500

        finally:
            cur.close()
            conn.close()

    return render_template(
        "cliente_nuevo.html", menu="catalogos", user=user, rol=rol, year=year
    )

@app.route("/usuario/nuevo", methods=["GET", "POST"])
def nuevo_usuario():
    if 'user_id' not in session:
        return redirect(url_for('login'))

    user=session['usuario']
    rol = session.get('rol')
    year=date.today().strftime("%Y")

    if request.method == "POST":

        cNombre = request.form.get("cNombre")
        cPassword   = request.form.get("cPassword")
        cRol  = request.form.get("cRol")

        if not cNombre or len(cNombre) > 100:
            return jsonify({"ok": False, "error": "Nombre inválido"}), 400

        hashed_password = generate_password_hash(cPassword)
        try:
            conn = get_connection()
            cur = conn.cursor()

            cur.execute("""
                INSERT INTO cat_usuarios (
                    cUsuario, cPassword, cRol
                ) VALUES (%s,%s,%s)
            """, (
                cNombre,
                hashed_password,
                cRol
            ))

            conn.commit()
            return jsonify({"ok": True})

        except Exception as e:
            # Si es duplicado UNIQUE, MySQL devuelve el código 1062
            if hasattr(e, 'args') and e.args[0] == 1062:
                return jsonify({"ok": False, "error": f"El usuario '{cNombre}' ya existe"}), 400
            return jsonify({"ok": False, "error": str(e)}), 500

        finally:
            cur.close()
            conn.close()

    return render_template(
        "usuario_nuevo.html", menu="catalogos", user=user, rol=rol, year=year
    )

@app.route("/health")
def health():
    return {"status": "ok"}, 200

if __name__ == '__main__':
#    app.run(debug=True)
    # Ensure the app binds to 0.0.0.0 and the PORT env var
    port = int(os.environ.get("PORT", 10000))
    app.run(host='0.0.0.0', port=port)
