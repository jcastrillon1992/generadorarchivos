import pandas as pd #manejo de tablas tipo Excel/DataFrames
import random #aleatoriedad controlada
from faker import Faker #genera datos falsos realistas
import os # interacción con carpetas/rutas del sistema operativo

fake = Faker("es_ES") # configuramos faker en español para realizar datos latinos

BASE_DIR = os.path.dirname(os.path.abspath(__file__))# dirname func carpeta pth.abspat ruta dentro de carpeta
DATA_PATH = os.path.join(BASE_DIR, "data_raw") #“Toma la ruta BASE_DIR y agrégale una carpeta llamada data_raw”.
os.makedirs(DATA_PATH, exist_ok=True)

NUM_REG = 30 # definimos los registros maxmios para venta sy cobranzas

# -------------------------
# INVENTARIO GLOBAL (FUENTE DE VERDAD) vamos a crear una lista ([]) con varios diccionarios {}
# -------------------------
productos_master = [
    {"producto_id": "P01", "producto_nombre": "Producto A", "stock": 60, "precio": 50000},
    {"producto_id": "P02", "producto_nombre": "Producto B", "stock": 50, "precio": 80000},
    {"producto_id": "P03", "producto_nombre": "Producto C", "stock": 40, "precio": 120000},
    {"producto_id": "P04", "producto_nombre": "Producto D", "stock": 30, "precio": 60000},
    {"producto_id": "P05", "producto_nombre": "Producto E", "stock": 20, "precio": 90000},
]

# -------------------------
# CLIENTES creo lista vacia que guarda los clientes []
# -------------------------
clientes = []
for i in range(1000, 1100):  #primera vuelta → i = 1000 segunda → i = 1001
    clientes.append({ # append inserta un diccionario para cliente id y para nombre
        "cliente_id": i,
        "nombre": fake.name()
    })

# -------------------------
# VENTAS (AFECTAN INVENTARIO)
# -------------------------
ventas_archivos = []

for a in range(1, 6):

    data = []

    for _ in range(NUM_REG):

        # filtrar productos con stock disponible
        disponibles = [p for p in productos_master if p["stock"] > 0]

        if not disponibles:
            break  # sin stock, no hay más ventas

        p = random.choice(disponibles)
        c = random.choice(clientes)

        cantidad = random.randint(1, min(3, p["stock"])) # randin funcion que genera numer ra aleato
        p["stock"] -= cantidad  # 🔥 descuento real

        tipo = random.choice(["contado", "credito"])

        data.append({
            "cliente_id": c["cliente_id"],
            "nombre_cliente": c["nombre"],
            "asesor": f"Asesor_{a}",
            "fecha_venta": fake.date_this_month(),
            "producto_id": p["producto_id"],
            "producto_nombre": p["producto_nombre"],
            "cantidad": cantidad,
            "precio_unitario": p["precio"],
            "valor_total": cantidad * p["precio"],
            "tipo_venta": tipo
        })

    df = pd.DataFrame(data) # funcion para convertir los datos tipo tabla en excel
    df.to_excel(os.path.join(DATA_PATH, f"ventas_asesor_{a}.xlsx"), index=False)
    ventas_archivos.append(df)

# -------------------------
# INVENTARIO FINAL (DESPUÉS DE VENTAS)
# -------------------------
inventario_df = pd.DataFrame([
    {
        "producto_id": p["producto_id"],
        "producto_nombre": p["producto_nombre"],
        "categoria": "General",
        "almacenista": f"Almacen_{i+1}",
        "stock_actual": p["stock"],
        "stock_minimo": 5,
        "costo_unitario": int(p["precio"] * 0.6)
    }
    for i, p in enumerate(productos_master)
])

# repartir en 5 archivos
inventario_split = [inventario_df.iloc[i::5] for i in range(5)]

for i, df in enumerate(inventario_split, 1):
    df.to_excel(os.path.join(DATA_PATH, f"inventario_{i}.xlsx"), index=False)

# -------------------------
# COBRANZA (SOLO VENTAS A CRÉDITO)
# -------------------------
ventas_total = pd.concat(ventas_archivos)

ventas_credito = ventas_total[ventas_total["tipo_venta"] == "credito"]

for cbr in range(1, 11):

    data = []

    sample = ventas_credito.sample(min(NUM_REG, len(ventas_credito)))

    for _, v in sample.iterrows():

        deuda = v["valor_total"]
        saldo = int(deuda * random.uniform(0.3, 1))

        data.append({
            "cliente_id": v["cliente_id"],
            "asesor": f"Cobrador_{cbr}",
            "estado_deuda": random.choice(["vencido", "al_dia", "en_gestion", "promesa_pago"]),
            "valor_deuda": deuda,
            "saldo_pendiente": saldo,
            "fecha_vencimiento": fake.date_this_month(),
            "ultimo_contacto": fake.date_this_month(),
            "resultado": random.choice(["pago", "no_responde", "promesa_pago"])
        })

    pd.DataFrame(data).to_excel(os.path.join(DATA_PATH, f"cobranza_{cbr}.xlsx"), index=False)

print("✅ Datos generados coherentes (ventas + inventario + cartera)")