from flask import Flask, request, jsonify, send_from_directory, render_template
import openpyxl, os, sqlite3, threading, datetime

app = Flask(__name__, static_folder="static", template_folder="templates")

BASE_DIR = os.path.dirname(__file__)
EXCEL_FILE = os.path.join(BASE_DIR, "Inventario_Unificado.xlsx")
DB_FILE = os.path.join(BASE_DIR, "inventario.db")
LOCK = threading.Lock()

def ensure_movements_sheet():
    wb = openpyxl.load_workbook(EXCEL_FILE)
    if "Movimientos" not in wb.sheetnames:
        ws = wb.create_sheet("Movimientos")
        ws.append(["Fecha","Código","Nombre","Cantidad_salida","Stock_anterior","Stock_nuevo","Usuario"])
        wb.save(EXCEL_FILE)
    wb.close()

def read_inventory_from_excel():
    wb = openpyxl.load_workbook(EXCEL_FILE)
    ws = wb.active
    rows = list(ws.iter_rows(values_only=True))
    wb.close()
    if len(rows) < 2:
        return []
    data = []
    for r in rows[1:]:
        codigo = str(r[0]).strip() if r[0] is not None else ""
        nombre = str(r[1]).strip() if r[1] is not None else ""
        try:
            stock = int(r[2]) if r[2] is not None else 0
        except:
            try:
                stock = int(float(r[2]))
            except:
                stock = 0
        if codigo:
            data.append((codigo,nombre,stock))
    return data

def write_stock_to_excel(codigo, new_stock):
    wb = openpyxl.load_workbook(EXCEL_FILE)
    ws = wb.active
    for row in ws.iter_rows(min_row=2):
        cell_codigo = row[0].value
        if cell_codigo is None:
            continue
        if str(cell_codigo).strip() == codigo:
            row[2].value = new_stock
            break
    wb.save(EXCEL_FILE)
    wb.close()

def append_movement_excel(fecha, codigo, nombre, cantidad, stock_prev, stock_new, usuario="default"):
    wb = openpyxl.load_workbook(EXCEL_FILE)
    if "Movimientos" not in wb.sheetnames:
        ws = wb.create_sheet("Movimientos")
        ws.append(["Fecha","Código","Nombre","Cantidad_salida","Stock_anterior","Stock_nuevo","Usuario"])
    ws = wb["Movimientos"]
    ws.append([fecha, codigo, nombre, cantidad, stock_prev, stock_new, usuario])
    wb.save(EXCEL_FILE)
    wb.close()

def init_db_from_excel():
    if os.path.exists(DB_FILE):
        return
    data = read_inventory_from_excel()
    conn = sqlite3.connect(DB_FILE, timeout=30)
    c = conn.cursor()
    c.execute("CREATE TABLE inventory (codigo TEXT PRIMARY KEY, nombre TEXT, stock INTEGER)")
    c.execute("CREATE TABLE movements (id INTEGER PRIMARY KEY AUTOINCREMENT, fecha TEXT, codigo TEXT, nombre TEXT, cantidad_salida INTEGER, stock_anterior INTEGER, stock_nuevo INTEGER, usuario TEXT)")
    for codigo,nombre,stock in data:
        c.execute("INSERT INTO inventory (codigo,nombre,stock) VALUES (?,?,?)", (codigo,nombre,stock))
    conn.commit()
    conn.close()

def get_item_db(codigo):
    conn = sqlite3.connect(DB_FILE, timeout=30)
    c = conn.cursor()
    c.execute("SELECT codigo,nombre,stock FROM inventory WHERE codigo = ?", (codigo,))
    row = c.fetchone()
    conn.close()
    return row

def update_stock_db_and_excel(codigo, cantidad, usuario="default"):
    codigo = str(codigo).strip()
    with LOCK:
        conn = sqlite3.connect(DB_FILE, timeout=30)
        c = conn.cursor()
        c.execute("BEGIN")
        c.execute("SELECT nombre,stock FROM inventory WHERE codigo = ?", (codigo,))
        row = c.fetchone()
        if not row:
            conn.rollback()
            conn.close()
            return False, "Producto no encontrado"
        nombre, stock_prev = row[0], row[1]
        if stock_prev < cantidad:
            conn.rollback()
            conn.close()
            return False, f"Stock insuficiente ({stock_prev})"
        stock_new = stock_prev - cantidad
        c.execute("UPDATE inventory SET stock = ? WHERE codigo = ?", (stock_new, codigo))
        fecha = datetime.datetime.utcnow().isoformat()
        c.execute("INSERT INTO movements (fecha,codigo,nombre,cantidad_salida,stock_anterior,stock_nuevo,usuario) VALUES (?,?,?,?,?,?,?)",
                  (fecha,codigo,nombre,cantidad,stock_prev,stock_new,usuario))
        conn.commit()
        conn.close()
        try:
            write_stock_to_excel(codigo, stock_new)
            append_movement_excel(fecha, codigo, nombre, cantidad, stock_prev, stock_new, usuario)
        except Exception as e:
            return True, f"Actualizado en DB pero fallo al escribir Excel: {str(e)}"
    return True, stock_new

ensure_movements_sheet()
init_db_from_excel()

app = Flask(__name__)

@app.route("/")
def index():
    from flask import render_template
    return render_template("index.html")

@app.route("/buscar", methods=["GET"])
def buscar():
    from flask import request
    codigo = request.args.get("codigo", "").strip()
    if not codigo:
        return jsonify({"error":"Falta el código"}), 400
    row = get_item_db(codigo)
    if not row:
        return jsonify({"error":"Producto no encontrado"}), 404
    return jsonify({"codigo":row[0],"nombre":row[1],"stock":row[2]})

@app.route("/sacar", methods=["POST"])
def sacar():
    data = request.get_json(force=True)
    codigo = data.get("codigo","" ).strip()
    cantidad = data.get("cantidad")
    usuario = data.get("usuario","web_user")
    if not codigo or cantidad is None:
        return jsonify({"error":"Faltan parámetros"}), 400
    try:
        cantidad = int(cantidad)
    except:
        return jsonify({"error":"Cantidad inválida"}), 400
    if cantidad <= 0:
        return jsonify({"error":"Cantidad debe ser mayor que 0"}), 400
    ok, result = update_stock_db_and_excel(codigo, cantidad, usuario)
    if not ok:
        return jsonify({"error": result}), 400
    return jsonify({"mensaje":"Stock actualizado","nuevo_stock": result})

@app.route("/movimientos", methods=["GET"])
def movimientos():
    conn = sqlite3.connect(DB_FILE, timeout=30)
    c = conn.cursor()
    c.execute("SELECT fecha,codigo,nombre,cantidad_salida,stock_anterior,stock_nuevo,usuario FROM movements ORDER BY id DESC LIMIT 200")
    rows = c.fetchall()
    conn.close()
    data = [{"fecha":r[0],"codigo":r[1],"nombre":r[2],"cantidad":r[3],"stock_anterior":r[4],"stock_nuevo":r[5],"usuario":r[6]} for r in rows]
    return jsonify(data)

@app.route("/download_excel")
def download_excel():
    return send_from_directory(os.path.dirname(EXCEL_FILE), os.path.basename(EXCEL_FILE), as_attachment=True)

@app.route("/download_db")
def download_db():
    return send_from_directory(os.path.dirname(DB_FILE), os.path.basename(DB_FILE), as_attachment=True)

if __name__ == "__main__":
    app.run(debug=True)
