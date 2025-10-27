from flask import Flask, request, jsonify, send_from_directory
from flask_cors import CORS
import pandas as pd
from filelock import FileLock
from datetime import datetime
import os

app = Flask(__name__, static_folder="static")
CORS(app)

EXCEL_PATH = "CONTROL_STOCK_MCHUGS101025_chatp.xlsx"
LOCK_PATH = "excel.lock"

# --- Helpers de columnas y normalización ---
def norm_col(name):
    if pd.isna(name):
        return ""
    return str(name).strip().lower().replace(".", "").replace(" ", "_")

# Mapeo esperado
COLUMN_MAP = {
    "ean": "EAN",
    "codigo_de_barras": "Codigo de barras",
    "codigo_de_barra": "Codigo de barras",
    "sku": "SKU",
    "nombre_de_producto": "Nombre de producto",
    "nombre": "Nombre de producto",
    "numero_de_cajas": "Numero de cajas",
    "cantidad": "Cantidad",
    "ubicacion_1": "Ubicación 1",
    "ubicacion1": "Ubicación 1",
    "cantidad1": "Cantidad.1",
    "cantidad_1": "Cantidad.1",
    "ubicacion_2": "Ubicación 2",
    "ubicacion2": "Ubicación 2",
    "numero_de_cajas_1": "Numero de cajas.1",
    "ubicacion": "Ubicación 1",
    "cajas": "Numero de cajas",
    "id_movimiento": "ID_Movimiento"
}

EXPECTED_COLS = [
    "EAN", "SKU", "Codigo de barras", "Nombre de producto",
    "Numero de cajas", "Cantidad", "Ubicación 1", "Numero de cajas.1", 
    "Cantidad.1", "Ubicación 2", "TOTAL"
]

def read_stock():
    # Si el fichero no existe, crear estructura básica
    if not os.path.exists(EXCEL_PATH):
        df = pd.DataFrame(columns=EXPECTED_COLS)
        # Inicializar columnas numéricas
        df["Cantidad"] = 0
        df["Cantidad.1"] = 0
        df["TOTAL"] = 0
        save_stock(df)
        return df
    
    try:
        df = pd.read_excel(EXCEL_PATH, sheet_name="Stock_Real", engine="openpyxl")
    except Exception as e:
        print(f"Error leyendo archivo, creando nuevo: {e}")
        df = pd.DataFrame(columns=EXPECTED_COLS)
        df["Cantidad"] = 0
        df["Cantidad.1"] = 0
        df["TOTAL"] = 0
    
    # Asegurar que todas las columnas esperadas existan
    for col in EXPECTED_COLS:
        if col not in df.columns:
            df[col] = "" if col != "TOTAL" else 0
    
    # Normalizar y asegurar tipos numéricos
    for col in ["Cantidad", "Cantidad.1", "TOTAL"]:
        df[col] = pd.to_numeric(df[col], errors="coerce").fillna(0).astype(int)
    
    return df

def save_stock(df):
    try:
        # Asegurar que todas las columnas esperadas existan
        for col in EXPECTED_COLS:
            if col not in df.columns:
                df[col] = "" if col != "TOTAL" else 0
        
        # Calcular TOTAL antes de guardar
        df["TOTAL"] = df["Cantidad"] + df["Cantidad.1"]
        
        # Guardar el DataFrame - método más robusto
        if os.path.exists(EXCEL_PATH):
            # Leer el archivo existente para preservar otras hojas
            try:
                with pd.ExcelWriter(EXCEL_PATH, engine='openpyxl', mode='a', if_sheet_exists='replace') as writer:
                    df.to_excel(writer, sheet_name='Stock_Real', index=False)
            except Exception as e:
                print(f"Error modo append, intentando overwrite: {e}")
                with pd.ExcelWriter(EXCEL_PATH, engine='openpyxl', mode='w') as writer:
                    df.to_excel(writer, sheet_name='Stock_Real', index=False)
        else:
            with pd.ExcelWriter(EXCEL_PATH, engine='openpyxl', mode='w') as writer:
                df.to_excel(writer, sheet_name='Stock_Real', index=False)
                
    except Exception as e:
        print(f"Error crítico guardando stock: {e}")
        # Último intento
        try:
            df.to_excel(EXCEL_PATH, sheet_name='Stock_Real', index=False, engine='openpyxl')
        except Exception as final_error:
            print(f"Error final guardando: {final_error}")
            raise

def append_to_registro(tipo, data):
    try:
        # Leer registro existente o crear nuevo
        try:
            registro = pd.read_excel(EXCEL_PATH, sheet_name="Registro", engine="openpyxl")
        except:
            registro = pd.DataFrame(columns=["ID_Movimiento", "Tipo", "Fecha", "SKU", "EAN", "Descripción", "Ubicación", "Cantidad"])
        
        nueva_fila = {
            "ID_Movimiento": data.get("id_movimiento", ""),
            "Tipo": tipo.upper(),
            "Fecha": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "SKU": data.get("sku", ""),
            "EAN": data.get("ean", ""),
            "Descripción": data.get("nombre", ""),
            "Ubicación": data.get("ubicacion", ""),
            "Cantidad": data.get("cantidad", "")
        }
        
        registro = pd.concat([registro, pd.DataFrame([nueva_fila])], ignore_index=True)
        
        # Guardar registro
        if os.path.exists(EXCEL_PATH):
            try:
                with pd.ExcelWriter(EXCEL_PATH, engine='openpyxl', mode='a', if_sheet_exists='replace') as writer:
                    registro.to_excel(writer, sheet_name='Registro', index=False)
            except:
                with pd.ExcelWriter(EXCEL_PATH, engine='openpyxl', mode='w') as writer:
                    registro.to_excel(writer, sheet_name='Registro', index=False)
        else:
            with pd.ExcelWriter(EXCEL_PATH, engine='openpyxl', mode='w') as writer:
                registro.to_excel(writer, sheet_name='Registro', index=False)
                
    except Exception as e:
        print(f"Error guardando registro: {e}")

def process_entrada_row(df, row):
    sku = str(row.get("SKU", "")).strip()
    ean = str(row.get("EAN", "")).strip()
    cantidad = int(row.get("Cantidad", 0)) if str(row.get("Cantidad", 0)).strip() else 0
    ubicacion = row.get("Ubicación 1", "") or row.get("Ubicación", "")
    
    if not sku and not ean:
        return df, "SKU o EAN vacío"
    
    if cantidad <= 0:
        return df, "Cantidad debe ser mayor a 0"
    
    # Buscar producto existente
    mask = pd.Series([False] * len(df))
    if sku:
        mask = mask | (df["SKU"].astype(str).str.strip() == sku)
    if ean:
        mask = mask | (df["EAN"].astype(str).str.strip() == ean)
    
    if mask.any():
        idx = df[mask].index[0]
        # Actualizar cantidades según ubicación
        if ubicacion == df.loc[idx, "Ubicación 1"]:
            df.loc[idx, "Cantidad"] += cantidad
        elif ubicacion == df.loc[idx, "Ubicación 2"]:
            df.loc[idx, "Cantidad.1"] += cantidad
        elif not df.loc[idx, "Ubicación 1"]:
            df.loc[idx, "Ubicación 1"] = ubicacion
            df.loc[idx, "Cantidad"] = cantidad
        elif not df.loc[idx, "Ubicación 2"]:
            df.loc[idx, "Ubicación 2"] = ubicacion
            df.loc[idx, "Cantidad.1"] = cantidad
        else:
            # Por defecto, sumar a ubicación 1
            df.loc[idx, "Cantidad"] += cantidad
        
        # Actualizar otros campos si están vacíos
        if not df.loc[idx, "Nombre de producto"] and row.get("Nombre de producto"):
            df.loc[idx, "Nombre de producto"] = row.get("Nombre de producto")
        if not df.loc[idx, "EAN"] and ean:
            df.loc[idx, "EAN"] = ean
        if not df.loc[idx, "SKU"] and sku:
            df.loc[idx, "SKU"] = sku
            
    else:
        # Crear nuevo producto
        nueva_fila = {
            "EAN": ean,
            "SKU": sku,
            "Codigo de barras": ean,
            "Nombre de producto": row.get("Nombre de producto", ""),
            "Numero de cajas": row.get("Numero de cajas", ""),
            "Cantidad": cantidad,
            "Ubicación 1": ubicacion,
            "Numero de cajas.1": row.get("Numero de cajas.1", ""),
            "Cantidad.1": 0,
            "Ubicación 2": "",
            "TOTAL": cantidad
        }
        df = pd.concat([df, pd.DataFrame([nueva_fila])], ignore_index=True)
    
    # Recalcular TOTAL
    df["TOTAL"] = df["Cantidad"] + df["Cantidad.1"]
    return df, None

def process_salida_row(df, row):
    sku = str(row.get("SKU", "")).strip()
    ean = str(row.get("EAN", "")).strip()
    cantidad = int(row.get("Cantidad", 0)) if str(row.get("Cantidad", 0)).strip() else 0
    cantidad1 = int(row.get("Cantidad.1", 0)) if str(row.get("Cantidad.1", 0)).strip() else 0
    ubicacion = row.get("Ubicación 1", "") or row.get("Ubicación", "")
    ubicacion2 = row.get("Ubicación 2", "")
    
    if not sku and not ean:
        return df, "SKU o EAN vacío"
    
    if cantidad <= 0 and cantidad1 <= 0:
        return df, "Debe especificar al menos una cantidad"
    
    # Buscar producto
    mask = pd.Series([False] * len(df))
    if sku:
        mask = mask | (df["SKU"].astype(str).str.strip() == sku)
    if ean:
        mask = mask | (df["EAN"].astype(str).str.strip() == ean)
    
    if not mask.any():
        return df, f"Producto no encontrado"
    
    idx = df[mask].index[0]
    errors = []
    
    # Procesar salida de ubicación 1
    if cantidad > 0:
        if ubicacion:
            if df.loc[idx, "Ubicación 1"] == ubicacion:
                disponible = int(df.loc[idx, "Cantidad"])
                if disponible >= cantidad:
                    df.loc[idx, "Cantidad"] = disponible - cantidad
                else:
                    errors.append(f"Stock insuficiente en {ubicacion} (disponible: {disponible}, solicitado: {cantidad})")
            else:
                errors.append(f"Ubicación {ubicacion} no encontrada para el producto")
        else:
            # Sin ubicación específica
            disponible = int(df.loc[idx, "Cantidad"])
            if disponible >= cantidad:
                df.loc[idx, "Cantidad"] = disponible - cantidad
            else:
                errors.append(f"Stock insuficiente en Ubicación 1 (disponible: {disponible}, solicitado: {cantidad})")
    
    # Procesar salida de ubicación 2
    if cantidad1 > 0:
        if ubicacion2:
            if df.loc[idx, "Ubicación 2"] == ubicacion2:
                disponible = int(df.loc[idx, "Cantidad.1"])
                if disponible >= cantidad1:
                    df.loc[idx, "Cantidad.1"] = disponible - cantidad1
                else:
                    errors.append(f"Stock insuficiente en {ubicacion2} (disponible: {disponible}, solicitado: {cantidad1})")
            else:
                errors.append(f"Ubicación {ubicacion2} no encontrada para el producto")
        else:
            # Sin ubicación específica
            disponible = int(df.loc[idx, "Cantidad.1"])
            if disponible >= cantidad1:
                df.loc[idx, "Cantidad.1"] = disponible - cantidad1
            else:
                errors.append(f"Stock insuficiente en Ubicación 2 (disponible: {disponible}, solicitado: {cantidad1})")
    
    if errors:
        return df, "; ".join(errors)
    
    # Recalcular TOTAL
    df["TOTAL"] = df["Cantidad"] + df["Cantidad.1"]
    return df, None

# --- Rutas API ---
@app.route("/api/search")
def search():
    try:
        query = request.args.get("query", "").strip().lower()
        df = read_stock()
        
        if query == "":
            return jsonify(df.fillna("").to_dict(orient="records"))
        
        mask = pd.Series([False] * len(df))
        for col in df.columns:
            try:
                col_mask = df[col].fillna("").astype(str).str.lower().str.contains(query, na=False)
                mask = mask | col_mask
            except Exception:
                continue
        
        results = df[mask].fillna("").to_dict(orient="records")
        return jsonify(results)
    except Exception as e:
        return jsonify({"error": str(e)}), 500

@app.route("/api/inventario")
def inventario_completo():
    try:
        df = read_stock()
        return jsonify(df.fillna("").to_dict(orient="records"))
    except Exception as e:
        return jsonify({"error": str(e)}), 500

@app.route("/api/entrada", methods=["POST"])
def entrada():
    try:
        data = request.get_json()
        if not data:
            return jsonify({"message": "Datos vacíos"}), 400
        
        with FileLock(LOCK_PATH):
            df = read_stock()
            payload = {}
            for k, v in data.items():
                nk = norm_col(k)
                mapped = COLUMN_MAP.get(nk, k)
                payload[mapped] = v
            
            df, err = process_entrada_row(df, payload)
            if err:
                return jsonify({"message": "Error", "error": err}), 400
            
            save_stock(df)
            # Pasar todos los datos directamente sin mapeo adicional
            append_to_registro("entrada", data)
        
        return jsonify({"message": "Entrada registrada correctamente."})
    except Exception as e:
        return jsonify({"message": "Error interno", "error": str(e)}), 500

@app.route("/api/salida", methods=["POST"])
def salida():
    try:
        data = request.get_json()
        if not data:
            return jsonify({"message": "Datos vacíos"}), 400
        
        with FileLock(LOCK_PATH):
            df = read_stock()
            payload = {}
            for k, v in data.items():
                nk = norm_col(k)
                mapped = COLUMN_MAP.get(nk, k)
                payload[mapped] = v
            
            df, err = process_salida_row(df, payload)
            if err:
                return jsonify({"message": "Error procesando salida", "error": err}), 400
            
            save_stock(df)
            # Pasar todos los datos directamente sin mapeo adicional
            append_to_registro("salida", data)
        
        return jsonify({"message": "Salida registrada correctamente."})
    except Exception as e:
        return jsonify({"message": "Error interno", "error": str(e)}), 500

@app.route("/api/upload-entrada", methods=["POST"])
def upload_entrada():
    temp_path = None
    try:
        file = request.files.get("file")
        if not file:
            return jsonify({"message": "No se envió archivo"}), 400
        
        # Crear nombre único para el archivo temporal
        import uuid
        temp_path = f"entrada_temp_{uuid.uuid4().hex}.xlsx"
        file.save(temp_path)
        
        # Leer el archivo y cerrarlo inmediatamente
        try:
            df_new = pd.read_excel(temp_path, engine="openpyxl")
        except Exception as e:
            return jsonify({"message": f"Error leyendo archivo Excel: {str(e)}"}), 400
        
        # Normalizar columnas
        col_map_actual = {}
        for c in df_new.columns:
            nc = norm_col(c)
            target = COLUMN_MAP.get(nc, c)
            col_map_actual[c] = target
        
        df_new = df_new.rename(columns=col_map_actual)
        
        # Procesar filas
        with FileLock(LOCK_PATH):
            df = read_stock()
            errors = []
            processed = 0
            
            for i, row in df_new.iterrows():
                row_dict = {k: row.get(k, "") for k in df_new.columns}
                df, err = process_entrada_row(df, row_dict)
                if err:
                    errors.append(f"Fila {i+1}: {err}")
                else:
                    processed += 1
                    # Registrar cada movimiento individualmente
                    registro_data = {
                        "id_movimiento": row_dict.get("ID_Movimiento", f"ENT_{i+1}"),
                        "sku": row_dict.get("SKU", ""), 
                        "ean": row_dict.get("EAN", ""), 
                        "nombre": row_dict.get("Nombre de producto", ""), 
                        "cantidad": row_dict.get("Cantidad", 0),
                        "ubicacion": row_dict.get("Ubicación 1", "")
                    }
                    append_to_registro("entrada", registro_data)
            
            save_stock(df)
        
        if errors:
            return jsonify({
                "message": f"Procesadas {processed} filas con {len(errors)} errores",
                "errors": errors
            }), 207
        
        return jsonify({"message": f"Entradas masivas registradas correctamente. {processed} filas procesadas."})
    
    except Exception as e:
        return jsonify({"message": f"Error interno: {str(e)}"}), 500
    finally:
        # Asegurarse de eliminar el archivo temporal
        if temp_path and os.path.exists(temp_path):
            try:
                os.remove(temp_path)
            except Exception as e:
                print(f"Error eliminando archivo temporal {temp_path}: {e}")
                # Intentar nuevamente después de un breve delay
                import time
                time.sleep(0.1)
                try:
                    os.remove(temp_path)
                except:
                    pass

@app.route("/api/upload-salida", methods=["POST"])
def upload_salida():
    temp_path = None
    try:
        file = request.files.get("file")
        if not file:
            return jsonify({"message": "No se envió archivo"}), 400
        
        # Crear nombre único para el archivo temporal
        import uuid
        temp_path = f"salida_temp_{uuid.uuid4().hex}.xlsx"
        file.save(temp_path)
        
        # Leer el archivo y cerrarlo inmediatamente
        try:
            df_new = pd.read_excel(temp_path, engine="openpyxl")
        except Exception as e:
            return jsonify({"message": f"Error leyendo archivo Excel: {str(e)}"}), 400
        
        # Normalizar columnas
        col_map_actual = {}
        for c in df_new.columns:
            nc = norm_col(c)
            target = COLUMN_MAP.get(nc, c)
            col_map_actual[c] = target
        
        df_new = df_new.rename(columns=col_map_actual)
        
        # Verificar columnas mínimas
        if "SKU" not in df_new.columns and "EAN" not in df_new.columns:
            return jsonify({"message": "Falta columna obligatoria: SKU o EAN"}), 400
        
        if "Cantidad" not in df_new.columns and "Cantidad.1" not in df_new.columns:
            return jsonify({"message": "Falta columna obligatoria: Cantidad o Cantidad.1"}), 400
        
        # Procesar filas
        with FileLock(LOCK_PATH):
            df = read_stock()
            errors = []
            processed = 0
            
            for i, row in df_new.iterrows():
                row_dict = {k: row.get(k, "") for k in df_new.columns}
                df, err = process_salida_row(df, row_dict)
                if err:
                    errors.append(f"Fila {i+1}: {err}")
                else:
                    processed += 1
                    # Registrar cada movimiento individualmente
                    registro_data = {
                        "id_movimiento": row_dict.get("ID_Movimiento", f"SAL_{i+1}"),
                        "sku": row_dict.get("SKU", ""), 
                        "ean": row_dict.get("EAN", ""), 
                        "nombre": row_dict.get("Nombre de producto", ""), 
                        "cantidad": row_dict.get("Cantidad", 0),
                        "ubicacion": row_dict.get("Ubicación 1", "")
                    }
                    append_to_registro("salida", registro_data)
            
            save_stock(df)
        
        if errors:
            return jsonify({
                "message": f"Procesadas {processed} filas con {len(errors)} errores",
                "errors": errors
            }), 207
        
        return jsonify({"message": f"Salidas masivas registradas correctamente. {processed} filas procesadas."})
    
    except Exception as e:
        return jsonify({"message": f"Error interno: {str(e)}"}), 500
    finally:
        # Asegurarse de eliminar el archivo temporal
        if temp_path and os.path.exists(temp_path):
            try:
                os.remove(temp_path)
            except Exception as e:
                print(f"Error eliminando archivo temporal {temp_path}: {e}")
                # Intentar nuevamente después de un breve delay
                import time
                time.sleep(0.1)
                try:
                    os.remove(temp_path)
                except:
                    pass

@app.route("/")
def index():
    return send_from_directory(app.static_folder, "index.html")

@app.errorhandler(500)
def internal_error(error):
    return jsonify({"message": "Error interno del servidor", "error": str(error)}), 500

@app.errorhandler(404)
def not_found(error):
    return jsonify({"message": "Endpoint no encontrado"}), 404

if __name__ == "__main__":
    # Crear directorio static si no existe
    if not os.path.exists("static"):
        os.makedirs("static")
    
    app.run(debug=True, host='0.0.0.0', port=5000)
    #Para iniciar programa:
    #abrir nueva terminal(arriba izquierda -> Terminal -> New Terminal)
    #Una vezabirta la terminal debajo del código pegar esta instruccion:
    # python app.py
    #Una vez ejecutada ya puedes abrir la pagina en otro ordenador 
    #con la siguiente dirección:
    # http://192.168.1.45:5000
