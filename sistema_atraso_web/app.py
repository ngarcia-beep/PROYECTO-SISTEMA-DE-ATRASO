from flask import Flask, render_template, request, redirect, session
import sqlite3
from datetime import datetime
from openpyxl import Workbook, load_workbook
from flask import send_file
import os
#import psycopg2


app = Flask(__name__)
app.secret_key = "clave_secreta"

#def get_db():
    #return psycopg2.connect(os.environ.get("DATABASE_URL"))
def formatear_rut(rut, dv):
    try:
        rut = str(int(rut)) 

        rut_con_puntos = ""
        for i, c in enumerate(reversed(rut)):
            if i and i % 3 == 0:
                rut_con_puntos = "." + rut_con_puntos
            rut_con_puntos = c + rut_con_puntos
        return f"{rut_con_puntos}-{str(dv)}"
    except:
        return None
        
def guardar_en_excel(nombre, rut, curso, fecha, hora):
    archivo = "atrasos.xlsx"

    if not os.path.exists(archivo):
        wb = Workbook()
        ws = wb.active
        ws.append(["Nombre", "RUT", "Curso", "Fecha", "Hora"])
    else:
        wb = load_workbook(archivo)
        ws = wb.active

    ws.append([nombre, rut, curso, fecha, hora])
    wb.save(archivo)

def crear_tablas():
    conn = sqlite3.connect("colegio.db")
    cursor = conn.cursor()

    cursor.execute("""
    CREATE TABLE IF NOT EXISTS estudiantes (
        rut TEXT PRIMARY KEY,
        nombre TEXT,
        curso TEXT
    )
    """)

    cursor.execute("""
    CREATE TABLE IF NOT EXISTS atrasos (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        rut TEXT,
        nombre TEXT,
        curso TEXT,
        fecha TEXT,
        hora TEXT
    )
    """)

    cursor.execute("""
    CREATE TABLE IF NOT EXISTS usuarios (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        usuario TEXT UNIQUE,
        password TEXT,
        rol TEXT
    )
    """)

    conn.commit()
    conn.close()

def cargar_excel():
    archivo = "01.0.- Estadística y Datos Estudiantes 2026 - Colegio Bicentenario España.xlsx"

    conn = sqlite3.connect("colegio.db")
    cursor = conn.cursor()

    wb = load_workbook(archivo)

    for nombre_hoja in wb.sheetnames:

        if nombre_hoja == "Estadistica" or "2025" in nombre_hoja:
            continue

        hoja = wb[nombre_hoja]

        for fila in hoja.iter_rows(min_row=3, values_only=True):
            try:
                nombre = fila[2]   # columna C
                rut = fila[3]      # columna D
                dv = fila[4]       # columna E
                curso = nombre_hoja

                if nombre and rut and dv:
                    rut_completo = formatear_rut(rut, dv)

                    cursor.execute("""
                        INSERT OR IGNORE INTO estudiantes (rut, nombre, curso)
                        VALUES (?, ?, ?)
                    """, (rut_completo, nombre.strip(), curso))

            except:
                continue

    conn.commit()
    conn.close()

    print("✅ Excel cargado")

def get_db():
    return sqlite3.connect("colegio.db")

# ---------------- LOGIN ----------------
@app.route("/", methods=["GET", "POST"])
def login():
    if request.method == "POST":
        user = request.form["user"].strip()
        password = request.form["password"].strip()

        conn = get_db()
        cursor = conn.cursor()

        cursor.execute("""
            SELECT * FROM usuarios 
            WHERE usuario = ? AND password = ?
        """, (user, password))
        resultado = cursor.fetchone()
        conn.close()

        if resultado:
            session["login"] = True
            session["usuario"] = resultado[1]
            session["rol"] = resultado[3] #columna rol
            return redirect("/dashboard")
        

    return render_template("login.html")

# ---------------- CREAR USUARIO ------------
@app.route("/crear_usuario", methods=["GET", "POST"])
def crear_usuario():
    if request.method == "POST":
        user = request.form["user"].strip()
        password = request.form["password"].strip()
        rol = request.form.get("rol", "inspector")

        conn = get_db()
        cursor = conn.cursor()

        try:
            cursor.execute("""
                INSERT INTO usuarios (usuario, password, rol)
                VALUES (?, ?, ?)
            """, (user, password, rol))

            conn.commit()
        except:
            return "Usuario ya existe"
        conn.close()

        return redirect("/")

    return render_template("crear_usuario.html")
# ---------------- DASHBOARD ----------------
@app.route("/dashboard", methods=["GET", "POST"])
def dashboard():
    if "login" not in session:
        return redirect("/")

    resultados = []

    if request.method == "POST":
        busqueda = request.form["busqueda"]

        conn = get_db()
        cursor = conn.cursor()

        cursor.execute("""
            SELECT nombre, rut, curso FROM estudiantes
            WHERE rut LIKE ? OR nombre LIKE ? OR curso LIKE ?
        """, (f"%{busqueda}%", f"%{busqueda}%", f"%{busqueda}%"))

        resultados = cursor.fetchall()
        conn.close()

    return render_template("dashboard.html", resultados=resultados)
# ---------------- HISTORIAL ----------------------
@app.route("/historial")
def historial():
    if "login" not in session:
        return redirect("/")

    conn = get_db()
    cursor = conn.cursor()

    cursor.execute("""
        SELECT nombre, rut, curso, COUNT(*) as total
        FROM atrasos
        GROUP BY nombre, rut, curso
        ORDER BY total DESC
    """)

    datos = cursor.fetchall()
    conn.close()

    return render_template("historial.html", hitorial=datos)

# ---------------- REGISTRAR ATRASO ----------------
@app.route("/registrar", methods=["POST"])
def registrar():
    rut = request.form["rut"]

    conn = get_db()
    cursor = conn.cursor()

    cursor.execute("SELECT nombre, curso FROM estudiantes WHERE rut = ?", (rut,))
    resultado = cursor.fetchone()

    if resultado:
        nombre, curso = resultado

        partes = nombre.split()
        apellidos = " ".join(partes[:2])
        nombre = " ".join(partes[2:])
        
        

        fecha = datetime.now().strftime("%d-%m-%Y")
        hora = datetime.now().strftime("%H:%M:%S")

        cursor.execute("""
            INSERT INTO atrasos (rut, nombre, curso, fecha, hora)
            VALUES (?, ?, ?, ?, ?)
        """, (rut, nombre, curso, fecha, hora))

        conn.commit()
        guardar_en_excel(nombre, rut, curso, fecha, hora)
        conn.close()

        return render_template("comprobante.html",
                               nombre=nombre,
                               apellidos=apellidos,
                               rut=rut,
                               curso=curso,
                               fecha=fecha,
                               hora=hora)

    return "RUT no encontrado"

# ---------------- EXPORTAR --------------
@app.route("/exportar")
def exportar():
    conn = get_db()
    cursor = conn.cursor()

    cursor.execute("SELECT nombre, rut, curso, fecha, hora FROM atrasos")
    datos = cursor.fetchall()
    conn.close()

    wb = Workbook()
    ws = wb.active
    ws.title = "Atrasos"

    ws.append(["Nombre", "RUT", "Curso", "Fecha", "Hora"])

    for fila in datos:
        ws.append(fila)

    archivo = "atrasos.xlsx"
    wb.save(archivo)

    conn.close()

    return send_file(archivo, as_attachment=True)
# ---------------- ELIMINAR --------------
@app.route("/eliminar_usuario/<int:id>")
def eliminar_usuario(id):
    if "login" not in session:
        return redirect("/")

    # 🔐 opcional: solo admin puede eliminar
    if session.get("rol") != "admin":
        return "No autorizado"

    conn = get_db()
    cursor = conn.cursor()

    cursor.execute("SELECT usuario FROM usuarios WHERE id = ?", (id,))
    usuario = cursor.fetchone()

    if usuario and usuario[0] == "admin":
        conn.close()
        return "No puedes eliminar al admin"
    if usuario and usuario[0] == session.get("usuario"):
        conn.close()
        return "No puedes eliminarte a ti mismo"

    cursor.execute("DELETE FROM usuarios WHERE id = ?", (id,))
    conn.commit()
    conn.close()

    return redirect("/ver_usuarios")
# ---------------- VER USUARIO -----------
@app.route("/ver_usuarios")
def ver_usuarios():
    if "login" not in session:
        return redirect("/")

    conn = get_db()
    cursor = conn.cursor()

    cursor.execute("SELECT id, usuario, rol FROM usuarios")
    usuarios = cursor.fetchall()

    conn.close()

    return render_template("usuarios.html", usuarios=usuarios)
# ---------------- LOGOUT ----------------
@app.route("/logout")
def logout():
    session.clear()
    return redirect("/")
crear_tablas()
cargar_excel()

#webbrowser.open("http://127.0.0.1:5000")
#app.run(debug=True)
#app.run(host="0.0.0.0", port=5000)
if __name__ == "__main__":
    port = int(os.environ.get("PORT", 5000))
    app.run(host="0.0.0.0", port=port)
