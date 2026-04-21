from flask import Flask, render_template, request, redirect, url_for, session
from openpyxl import load_workbook
import mysql.connector
import re
import hashlib
from persona import Persona
from google.oauth2.service_account import Credentials
from datetime import datetime
from googleapiclient.discovery import build
from openpyxl.styles import Font
import gspread
import gspread.utils
import logging
import os
import sys
from openpyxl import load_workbook
from math import isnan
from datetime import timedelta

logging.basicConfig(level=logging.INFO)

app = Flask(__name__)
app.secret_key = "clave_secreta_123"

DB_CONFIG = {
    "host": "localhost",
    "user": "root",
    "password": "administrar",
    "database": "driveCartera"
}

if getattr(sys, 'frozen', False):
    BASE_DIR = sys._MEIPASS
else:
    BASE_DIR = os.path.dirname(os.path.abspath(__file__))
CREDENTIALS_FILE = os.path.join(BASE_DIR, "credenciales.json")


if getattr(sys, 'frozen', False):
    BASE_DIR = os.path.dirname(sys.executable) 
else:
    BASE_DIR = os.path.dirname(os.path.abspath(__file__))

EXCEL_FILE = os.path.join(BASE_DIR, "Prueba cartera.xlsm")

SCOPES = ["https://www.googleapis.com/auth/spreadsheets"]


def es_nombre_vendedor(valor):
    if not valor:
        return False
    texto = str(valor).strip()
    if texto.isdigit() or len(texto) < 3:
        return False
    return bool(re.match(r'^[A-ZÁÉÍÓÚÑ ][A-ZÁÉÍÓÚÑ 0-9A-Z]*$', texto))  

# ====================== OBTENER sheetId (ID de la pestaña) ============================

def obtener_sheet_id(service, spreadsheet_id, sheet_name):
    metadata = service.spreadsheets().get(spreadsheetId=spreadsheet_id).execute()
    for hoja in metadata.get("sheets", []):
        if hoja["properties"]["title"] == sheet_name:
            return hoja["properties"]["sheetId"]
    return None





#  ==================== APLICAR FORMATO ==============================

def aplicar_formato_google(service, spreadsheet_id, sheet_name):
    """
    Aplica formato automático al Google Sheet:
    - Encabezado azul.
    - Ajuste de ancho.
    - Colorea filas con texto en columna A (no números) en azul claro y negrita.
    - Aplica formato de moneda (pesos) a columnas I y L.
    """
    sheet_id = obtener_sheet_id(service, spreadsheet_id, sheet_name)
    if sheet_id is None:
        logging.warning(f"No se encontró la hoja '{sheet_name}' para aplicar formato.")
        return

    requests = [
    {
        "repeatCell": {
            "range": {
                "sheetId": sheet_id,
                "startRowIndex": 0,
                "endRowIndex": 1,
                "startColumnIndex": 0,
                "endColumnIndex": 13  
            },
            "cell": {
                "userEnteredFormat": {
                    "backgroundColor": {"red": 0.61, "green": 0.78, "blue": 0.93},
                    "horizontalAlignment": "CENTER",
                    "textFormat": {
                        "bold": True,
                        "foregroundColor": {"red": 1, "green": 1, "blue": 1}
                    }
                }
            },
            "fields": "userEnteredFormat(backgroundColor,textFormat,horizontalAlignment)"
        }
        },
        {
            "autoResizeDimensions": {
                "dimensions": {
                    "sheetId": sheet_id,
                    "dimension": "COLUMNS",
                    "startIndex": 0,
                    "endIndex": 13
                }
            }
        },
        {
            "addConditionalFormatRule": {
                "rule": {
                    "ranges": [
                        {
                            "sheetId": sheet_id,
                            "startRowIndex": 1,
                            "startColumnIndex": 0,
                            "endColumnIndex": 13
                        }
                    ],
                    "booleanRule": {
                        "condition": {
                            "type": "CUSTOM_FORMULA",
                            "values": [
                                {"userEnteredValue": '=ISTEXT($A2)'}
                            ]
                        },
                        "format": {
                            "backgroundColor": {"red": 0.61, "green": 0.78, "blue": 0.93},
                            "textFormat": {"bold": True}
                        }
                    }
                },
                "index": 0
            }
        },
        {
            "repeatCell": {
                "range": {
                    "sheetId": sheet_id,
                    "startRowIndex": 1,
                    "startColumnIndex": 8,  
                    "endColumnIndex": 9
                },
                "cell": {
                    "userEnteredFormat": {
                        "numberFormat": {
                            "type": "CURRENCY",
                            "pattern": '"$"#,##0.00'
                        }
                    }
                },
                "fields": "userEnteredFormat.numberFormat"
            }
        },
        {
            "repeatCell": {
                "range": {
                    "sheetId": sheet_id,
                    "startRowIndex": 1,
                    "startColumnIndex": 11,  
                    "endColumnIndex": 12
                },
                "cell": {
                    "userEnteredFormat": {
                        "numberFormat": {
                            "type": "CURRENCY",
                            "pattern": '"$"#,##0.00'
                        }
                    }
                },
                "fields": "userEnteredFormat.numberFormat"
            }
        }
    ]

    service.spreadsheets().batchUpdate(
        spreadsheetId=spreadsheet_id,
        body={"requests": requests}
    ).execute()

    logging.info(f"✅ Formato aplicado correctamente a '{sheet_name}' (sin bordes, filas azules en negrita y formato moneda en I y L).")





# ===================== FUNCION RENOMBRAR Y CREAR HOJA======================

def renombrar_y_crear_hoja(service, spreadsheet_id):
    """
    Renombra la hoja 'Hoja 1' con un nombre tipo:
    'SEMANA 40 OCTUBRE 13 AL 17'
    y crea una nueva hoja vacía llamada 'Hoja 1'.
    Si ya existe una hoja con ese nombre, le agrega (2), (3), etc.
    """
    from datetime import date, timedelta
    import locale

    try:
        locale.setlocale(locale.LC_TIME, 'es_ES.utf8')
    except:
        locale.setlocale(locale.LC_TIME, 'es_CO.utf8')

    hoy = date.today()
    numero_semana = hoy.isocalendar()[1]

    lunes = hoy - timedelta(days=hoy.weekday())
    viernes = lunes + timedelta(days=4)
    
    nombre_mes = lunes.strftime("%B").upper()

    lunes_siguiente = lunes + timedelta(days=7)
    viernes_siguiente = viernes + timedelta(days=7)

    base_nombre = f"SEMANA {numero_semana} {nombre_mes} {lunes_siguiente.day} AL {viernes_siguiente.day}"


    metadata = service.spreadsheets().get(spreadsheetId=spreadsheet_id).execute()
    hojas_existentes = [h["properties"]["title"] for h in metadata.get("sheets", [])]

  
    hoja1_id = None
    for hoja in metadata.get("sheets", []):
        if hoja["properties"]["title"] == "Hoja 1":
            hoja1_id = hoja["properties"]["sheetId"]
            break

    if hoja1_id is None:
        logging.warning("⚠️ No se encontró una hoja llamada 'Hoja 1'.")
        return
    
    nombre_hoja = base_nombre
    contador = 2
    while nombre_hoja in hojas_existentes:
        nombre_hoja = f"{base_nombre} ({contador})"
        contador += 1

    requests = [
        {
            "updateSheetProperties": {
                "properties": {
                    "sheetId": hoja1_id,
                    "title": nombre_hoja
                },
                "fields": "title"
            }
        },
        {
            "addSheet": {
                "properties": {"title": "Hoja 1"}
            }
        }
    ]

    service.spreadsheets().batchUpdate(
        spreadsheetId=spreadsheet_id,
        body={"requests": requests}
    ).execute()

    logging.info(f"✅ 'Hoja 1' renombrada a '{nombre_hoja}' y se creó una nueva hoja vacía llamada 'Hoja 1'.")
    return nombre_hoja


#================================== OBTENER EL NOMBRE DEL VENDEDOR ===================

def get_sheet_id_by_name(service, spreadsheet_id, sheet_name):
    spreadsheet = service.spreadsheets().get(spreadsheetId=spreadsheet_id).execute()
    for sheet in spreadsheet["sheets"]:
        if sheet["properties"]["title"] == sheet_name:
            return sheet["properties"]["sheetId"]
    raise Exception(f"No se encontró la hoja '{sheet_name}' en el archivo.")





# ================================FUNCION DE CONBINAR Y RESALTAR EL NOMBRE DEL VENDEDOR ====================

def combinar_y_titular_vendedor(service, sheet_id, sheet_name, vendedor):
    requests = [
        {
            "mergeCells": {
                "range": {
                    "sheetId": get_sheet_id_by_name(service, sheet_id, sheet_name),
                    "startRowIndex": 0,
                    "endRowIndex": 1,
                    "startColumnIndex": 0,
                    "endColumnIndex": 13
                },
                "mergeType": "MERGE_ALL"
            }
        },
        {
            "updateCells": {
                "range": {
                    "sheetId": get_sheet_id_by_name(service, sheet_id, sheet_name),
                    "startRowIndex": 0,
                    "endRowIndex": 1,
                    "startColumnIndex": 0,
                    "endColumnIndex": 13
                },
                "rows": [
                    {
                        "values": [
                            {
                                "userEnteredValue": {"stringValue": vendedor},
                                "userEnteredFormat": {
                                    "horizontalAlignment": "CENTER",
                                    "textFormat": {
                                        "bold": True,
                                        "fontSize": 14
                                    },
                                    "backgroundColor": {"red": 0.0, "green": 0.7, "blue": 0.9}
                                }
                            }
                        ]
                    }
                ],
                "fields": "userEnteredValue,userEnteredFormat"
            }
        }
    ]

    body = {"requests": requests}
    service.spreadsheets().batchUpdate(spreadsheetId=sheet_id, body=body).execute()

    


# ================ RESALTAR VALORES ==========================

import re

def _parse_number_from_str(value):
    """
    Convierte texto a número (maneja comas, puntos, paréntesis, etc.)
    """
    if value is None:
        return None
    if isinstance(value, (int, float)):
        return float(value)
    s = str(value).strip()
    s = s.replace("−", "-").replace("–", "-").replace("—", "-")
    if re.match(r'^\(.*\)$', s):
        s = '-' + s.strip('()')
    s = re.sub(r'[^\d\-\.,]', '', s)
    if '.' in s and ',' in s:
        s = s.replace('.', '').replace(',', '.')
    elif ',' in s and '.' not in s:
        s = s.replace(',', '.')
    try:
        return float(s)
    except:
        return None


def resaltar_valores(service, sheet_id, sheet_name, debug=False):
    """
    Aplica color rojo al texto de la columna H según:
      - K = 'EFE' o 'P00'  y H < -14
      - K empieza con 'F' seguido de números y H < -1
    """
    sheet_api = service.spreadsheets()

    result = sheet_api.values().get(
        spreadsheetId=sheet_id,
        range=f"{sheet_name}!H5:K"
    ).execute()
    values = result.get("values", [])

    if not values:
        print("⚠️ No hay datos en el rango H5:K.")
        return

    total_rows = len(values)
    if debug:
        print(f"✅ Se detectaron {total_rows} filas con datos desde H5 hasta K")

    meta = sheet_api.get(spreadsheetId=sheet_id).execute()
    sheet_info = next((s for s in meta["sheets"] if s["properties"]["title"] == sheet_name), None)
    if not sheet_info:
        print(f"❌ No se encontró la hoja '{sheet_name}'.")
        return
    sheet_gid = sheet_info["properties"]["sheetId"]

    clear_req = {
        "requests": [
            {
                "repeatCell": {
                    "range": {
                        "sheetId": sheet_gid,
                        "startRowIndex": 4, 
                        "endRowIndex": 4 + total_rows,
                        "startColumnIndex": 7,  
                        "endColumnIndex": 8
                    },
                    "cell": {
                        "userEnteredFormat": {
                            "textFormat": {"foregroundColor": {"red": 0, "green": 0, "blue": 0}}
                        }
                    },
                    "fields": "userEnteredFormat.textFormat.foregroundColor"
                }
            }
        ]
    }

    try:
        sheet_api.batchUpdate(spreadsheetId=sheet_id, body=clear_req).execute()
        if debug:
            print(f"🧹 Limpieza completada en H5:H{4 + total_rows}")
    except Exception as e:
        print("⚠️ Error al limpiar colores:", e)

    requests = []
    filas_afectadas = []

    for idx, fila in enumerate(values, start=5):  
        raw_h = fila[0] if len(fila) >= 1 else ""
        raw_k = fila[3] if len(fila) >= 4 else ""

        k_up = str(raw_k).strip().upper() if raw_k else ""
        h_num = _parse_number_from_str(raw_h)

        if debug:
            print(f"Fila {idx}: H={raw_h} → {h_num}, K={k_up}")

        if h_num is None:
            continue

        if k_up in ("EFE", "P00") and h_num < -14:
            requests.append({
                "repeatCell": {
                    "range": {
                        "sheetId": sheet_gid,
                        "startRowIndex": idx - 1,
                        "endRowIndex": idx,
                        "startColumnIndex": 7,  
                        "endColumnIndex": 8
                    },
                    "cell": {
                        "userEnteredFormat": {
                            "textFormat": {"foregroundColor": {"red": 1, "green": 0, "blue": 0}}
                        }
                    },
                    "fields": "userEnteredFormat.textFormat.foregroundColor"
                }
            })
            filas_afectadas.append((idx, h_num, k_up, "EFE/P00 & H<-14"))

        elif re.match(r'^F\d+$', k_up) and h_num < -0:
            requests.append({
                "repeatCell": {
                    "range": {
                        "sheetId": sheet_gid,
                        "startRowIndex": idx - 1,
                        "endRowIndex": idx,
                        "startColumnIndex": 7,
                        "endColumnIndex": 8
                    },
                    "cell": {
                        "userEnteredFormat": {
                            "textFormat": {"foregroundColor": {"red": 1, "green": 0, "blue": 0}}
                        }
                    },
                    "fields": "userEnteredFormat.textFormat.foregroundColor"
                }
            })
            filas_afectadas.append((idx, h_num, k_up, "Fxx & H<-1"))

    if requests:
        sheet_api.batchUpdate(spreadsheetId=sheet_id, body={"requests": requests}).execute()
        print(f"✅ Se pintaron {len(requests)} filas en rojo.")
        if debug:
            for f in filas_afectadas:
                print(f)
    else:
        print("ℹ️ No se encontraron filas que cumplan las condiciones.")



@app.route('/login')
def login():
    return render_template('login.html')


@app.route('/validar', methods=['POST'])
def validar():
    identificacion = request.form['identificacion']
    clave = request.form['clave']
    clave_md5 = hashlib.md5(clave.encode()).hexdigest()
    usuario = Persona.login(identificacion, clave_md5)
    if usuario:
        session['usuario'] = usuario[1]
        return redirect(url_for('index'))
    else:
        return render_template('login.html', error="❌ Usuario o clave incorrectos")

@app.route('/')
def index():
    if 'usuario' not in session:
        return redirect(url_for('login'))
    try:
        conn = mysql.connector.connect(**DB_CONFIG)
        cursor = conn.cursor()
        cursor.execute("SELECT id, hoja_excel, sheet_id, sheet_name, name_vend FROM destinos")
        destinos = cursor.fetchall()
    finally:
        conn.close()
    return render_template('index.html', destinos=destinos, nombre=session['usuario'])

#======================= METODO AGREGAR ==========================

@app.route('/agregar', methods=['GET', 'POST'])
def agregar():
    if 'usuario' not in session:
        return redirect(url_for('login'))
    if request.method == 'POST':
        hoja_excel = request.form['hoja_excel']
        sheet_id = request.form['sheet_id']
        sheet_name = request.form['sheet_name']
        name_vend = request.form['name_vend']

        conn = mysql.connector.connect(**DB_CONFIG)
        cursor = conn.cursor()
        cursor.execute("""
            INSERT INTO destinos (hoja_excel, sheet_id, sheet_name, name_vend)
            VALUES (%s, %s, %s, %s)
        """, (hoja_excel, sheet_id, sheet_name, name_vend))
        conn.commit()
        conn.close()
        return redirect(url_for('index'))

    return render_template('agregar.html')

# ====================== MODIFICAR VENDEDORES =========================

@app.route('/editar/<int:id>', methods=['GET', 'POST'])
def editar(id):
    if 'usuario' not in session:
        return redirect(url_for('login'))
    conn = mysql.connector.connect(**DB_CONFIG)
    cursor = conn.cursor()

    if request.method == 'POST':
        hoja_excel = request.form['hoja_excel']
        sheet_id = request.form['sheet_id']
        sheet_name = request.form['sheet_name']
        name_vend = request.form['name_vend']

        cursor.execute("""
            UPDATE destinos
            SET hoja_excel=%s, sheet_id=%s, sheet_name=%s, name_vend=%s
            WHERE id=%s
        """, (hoja_excel, sheet_id, sheet_name, name_vend, id))
        conn.commit()
        conn.close()
        return redirect(url_for('index'))

    cursor.execute("SELECT id, hoja_excel, sheet_id, sheet_name, name_vend FROM destinos WHERE id=%s", (id,))
    destino = cursor.fetchone()
    conn.close()
    return render_template('editar.html', destino=destino)



# ================= ELIMINAR VENDEDORES ======================
@app.route('/eliminar/<int:id>')
def eliminar(id):
    if 'usuario' not in session:
        return redirect(url_for('login'))
    conn = mysql.connector.connect(**DB_CONFIG)
    cursor = conn.cursor()
    cursor.execute("DELETE FROM destinos WHERE id=%s", (id,))
    conn.commit()
    conn.close()
    return redirect(url_for('index'))


# ===================================BOTON QUE VA A ENVIAR LA ACTUALIZACION A TODAS SOS VENDEDORES=================================



@app.route('/enviar_todos')
def enviar_todos():
    # Conexión a la base de datos
    conn = mysql.connector.connect(**DB_CONFIG)
    cursor = conn.cursor()
    cursor.execute("SELECT id FROM destinos")
    registros = cursor.fetchall()
    conn.close()

    if not registros:
        return "No hay registros para enviar."

    for reg in registros:
        id = reg[0]
        try:
            enviar(id)
        except Exception as e:
            print(f"Error al enviar ID {id}: {e}")

    # Cuando termine, redirige al índice
    return redirect(url_for('index'))




# ============================= DAR FORMATOS DE GESTION DEL VENDEDOR ================================ #

def aplicar_formato_gestion_vendedor(service, spreadsheet_id, nuevo_nombre):
    """
    Aplica formato visual profesional al encabezado de 'GESTIÓN DEL VENDEDOR' (N1:R2).
    Incluye fusión, color, bordes, altura y ajuste de columnas.
    """
    width_A = 100
    width_N = 130
    width_O = 120
    width_P = 120
    width_Q = 120
    width_R = 120

    meta = service.spreadsheets().get(spreadsheetId=spreadsheet_id).execute()
    hoja = next((s for s in meta['sheets'] if s['properties']['title'] == nuevo_nombre), None)
    if not hoja:
        raise Exception(f"No se encontró la hoja '{nuevo_nombre}'")
    sheet_id = hoja['properties']['sheetId']

    valores = [
        ["GESTIÓN DEL VENDEDOR", "", "", "", ""],
        ["FECHA COBRO", "Vlr. COBRO", "No. DE RECIBO", "Hora de recaudo", "Forma de pg"]
    ]
    service.spreadsheets().values().update(
        spreadsheetId=spreadsheet_id,
        range=f"{nuevo_nombre}!N1:R2",
        valueInputOption="USER_ENTERED",
        body={"values": valores}
    ).execute()

    requests = [
        {
            "mergeCells": {
                "range": {
                    "sheetId": sheet_id,
                    "startRowIndex": 0,
                    "endRowIndex": 1,
                    "startColumnIndex": 13,  
                    "endColumnIndex": 18     
                },
                "mergeType": "MERGE_ALL"
            }
        },
        {
            "repeatCell": {
                "range": {
                    "sheetId": sheet_id,
                    "startRowIndex": 0,
                    "endRowIndex": 2,
                    "startColumnIndex": 13,
                    "endColumnIndex": 18
                },
                "cell": {
                    "userEnteredFormat": {
                        "backgroundColor": {"red": 1, "green": 0.6, "blue": 0},
                        "horizontalAlignment": "CENTER",
                        "verticalAlignment": "MIDDLE",
                        "textFormat": {
                            "bold": True,
                            "fontSize": 9,
                            "foregroundColor": {"red": 0, "green": 0, "blue": 0}
                        },
                        "wrapStrategy": "OVERFLOW_CELL"
                    }
                },
                "fields": "userEnteredFormat(backgroundColor,textFormat,horizontalAlignment,verticalAlignment,wrapStrategy)"
            }
        },
        {
            "updateBorders": {
                "range": {
                    "sheetId": sheet_id,
                    "startRowIndex": 0,
                    "endRowIndex": 2,
                    "startColumnIndex": 13,
                    "endColumnIndex": 18
                },
                "top": {"style": "SOLID", "width": 0, "color": {"red": 0, "green": 0, "blue": 0}},
                "bottom": {"style": "SOLID", "width": 0, "color": {"red": 0, "green": 0, "blue": 0}},
                "left": {"style": "SOLID", "width": 0, "color": {"red": 0, "green": 0, "blue": 0}},
                "right": {"style": "SOLID", "width": 0, "color": {"red": 0, "green": 0, "blue": 0}},
                "innerHorizontal": {"style": "SOLID", "width": 0, "color": {"red": 0, "green": 0, "blue": 0}},
                "innerVertical": {"style": "SOLID", "width": 0, "color": {"red": 0, "green": 0, "blue": 0}}
            }
        },
        {
            "updateDimensionProperties": {
                "range": {
                    "sheetId": sheet_id,
                    "dimension": "ROWS",
                    "startIndex": 0,
                    "endIndex": 2
                },
                "properties": {"pixelSize": 30},
                "fields": "pixelSize"
            }
        },
        {
            "autoResizeDimensions": {
                "dimensions": {
                    "sheetId": sheet_id,
                    "dimension": "COLUMNS",
                    "startIndex": 0,
                    "endIndex": 26
                }
            }
        },
        {
            "updateDimensionProperties": {
                "range": {"sheetId": sheet_id, "dimension": "COLUMNS", "startIndex": 0, "endIndex": 1},
                "properties": {"pixelSize": width_A},
                "fields": "pixelSize"
            }
        },
        {
            "updateDimensionProperties": {
                "range": {"sheetId": sheet_id, "dimension": "COLUMNS", "startIndex": 13, "endIndex": 14},
                "properties": {"pixelSize": width_N},
                "fields": "pixelSize"
            }
        },
        {
            "updateDimensionProperties": {
                "range": {"sheetId": sheet_id, "dimension": "COLUMNS", "startIndex": 14, "endIndex": 15},
                "properties": {"pixelSize": width_O},
                "fields": "pixelSize"
            }
        },
        {
            "updateDimensionProperties": {
                "range": {"sheetId": sheet_id, "dimension": "COLUMNS", "startIndex": 15, "endIndex": 16},
                "properties": {"pixelSize": width_P},
                "fields": "pixelSize"
            }
        },
        {
            "updateDimensionProperties": {
                "range": {"sheetId": sheet_id, "dimension": "COLUMNS", "startIndex": 16, "endIndex": 17},
                "properties": {"pixelSize": width_Q},
                "fields": "pixelSize"
            }
        },
        {
            "updateDimensionProperties": {
                "range": {"sheetId": sheet_id, "dimension": "COLUMNS", "startIndex": 17, "endIndex": 18},
                "properties": {"pixelSize": width_R},
                "fields": "pixelSize"
            }
        }
    
    ]

    service.spreadsheets().batchUpdate(
        spreadsheetId=spreadsheet_id,
        body={"requests": requests}
    ).execute()

    print(f"✅ Encabezado 'GESTIÓN DEL VENDEDOR' formateado correctamente en la hoja '{nuevo_nombre}'")





@app.route('/enviar/<int:id>')
def enviar(id):

    conn = mysql.connector.connect(**DB_CONFIG)
    cursor = conn.cursor()

    cursor.execute(
        "SELECT hoja_excel, sheet_id, sheet_name, name_vend FROM destinos WHERE id=%s",
        (id,)
    )
    destino = cursor.fetchone()

    if not destino:
        conn.close()
        return "Destino no encontrado."

    hoja_excel, spreadsheet_id, sheet_name_db, name_vend = destino

    
    cursor.execute("SELECT name_vend FROM destinos")
    vendedores_db = cursor.fetchall()

    conn.close()

    def norm(x):
        return re.sub(r"\s+", " ", str(x).strip().upper()) if x else ""

    vendedores_set = {norm(v[0]) for v in vendedores_db if v and v[0]}
    vend_actual = norm(name_vend)

    wb = load_workbook(EXCEL_FILE, keep_vba=True)
    ws = wb[hoja_excel]

    fila_inicio = None
    for fila in range(1, ws.max_row + 1):
        if norm(ws[f"A{fila}"].value) == vend_actual:
            fila_inicio = fila
            break

    if not fila_inicio:
        return f"No se encontró el vendedor {name_vend}."

    fila_fin = ws.max_row
    for fila in range(fila_inicio + 1, ws.max_row + 1):
        v = norm(ws[f"A{fila}"].value)
        if v and v in vendedores_set and v != vend_actual:
            fila_fin = fila - 1
            break

    logging.info(f"📌 Vendedor={vend_actual} | fila_inicio={fila_inicio} | fila_fin={fila_fin}")

    encabezado = [
        celda.strftime("%Y-%m-%d") if isinstance(celda, datetime) else celda
        for celda in next(ws.iter_rows(min_row=1, max_row=1, min_col=1, max_col=13, values_only=True))
    ]

    filas_vendedor = []
    for row in ws.iter_rows(min_row=fila_inicio, max_row=fila_fin, min_col=1, max_col=13, values_only=True):
        if any(row):
            fila_convertida = [
                celda.strftime("%Y-%m-%d") if isinstance(celda, datetime) else celda
                for celda in row
            ]
            filas_vendedor.append(fila_convertida)

    if not filas_vendedor:
        return f"No hay datos para actualizar la cartera {name_vend}."


    creds = Credentials.from_service_account_file(CREDENTIALS_FILE, scopes=SCOPES)
    service = build("sheets", "v4", credentials=creds)

    nuevo_nombre = renombrar_y_crear_hoja(service, spreadsheet_id)
    if not nuevo_nombre:
        return "No se pudo crear/renombrar la hoja semanal."

    client = gspread.authorize(creds)
    ws_g = client.open_by_key(spreadsheet_id).worksheet(nuevo_nombre)

    combinar_y_titular_vendedor(service, spreadsheet_id, nuevo_nombre, name_vend)

    ws_g.update(values=[encabezado], range_name="A2:M2", value_input_option="USER_ENTERED")


    start_row = 3
    end_row = start_row + len(filas_vendedor) - 1
    cell_range = f"A{start_row}:{gspread.utils.rowcol_to_a1(end_row, 13)}"
    ws_g.update(values=filas_vendedor, range_name=cell_range, value_input_option="USER_ENTERED")


    aplicar_formato_google(service, spreadsheet_id, nuevo_nombre)

    resaltar_valores(service, spreadsheet_id, nuevo_nombre, debug=True)

    aplicar_formato_gestion_vendedor(service, spreadsheet_id, nuevo_nombre)

    return redirect(url_for('index'))


@app.route('/logout')
def logout():
    
    session.clear()

    return redirect(url_for('login'))


if __name__ == "__main__":
    app.run(debug=True)
