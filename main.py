
import pandas as pd
import re

# =========================
# CONFIGURACION
# =========================

ARCHIVO_ENTRADA = "inventario.xlsx"
ARCHIVO_SALIDA = "PRODUCTOS_PARA_PEDIR.xlsx"

# =========================
# FUNCIONES
# =========================


def detectar_categoria(descripcion):
    descripcion = str(descripcion).upper()

    if "ADAPTADOR" in descripcion:
        return "ADAPTADOR"

    elif "CONEXIÓN" in descripcion or "CONEXION" in descripcion:
        return "CONEXION"

    elif "MANGUERA" in descripcion:
        return "MANGUERA"

    elif "ABRAZADERA" in descripcion:
        return "ABRAZADERA"

    elif "ORING" in descripcion:
        return "ORING"

    elif "VALVULA" in descripcion or "VÁLVULA" in descripcion:
        return "VALVULA"

    elif "FERRULA" in descripcion:
        return "FERRULA"

    elif "ACOPLE" in descripcion:
        return "ACOPLE"

    elif "RESORTE" in descripcion:
        return "RESORTE"

    return "OTROS"


# =========================================
# DETECTAR MEDIDAS IMPORTANTES
# =========================================


def detectar_medida(descripcion):
    descripcion = str(descripcion)

    patrones = [
        r'1 1/4',
        r'1 1/2',
        r'2',
        r'3/4',
        r'5/8',
        r'1/2',
        r'3/8',
        r'1/4',
        r'04',
        r'06',
        r'08',
        r'10',
        r'12',
        r'16',
        r'20',
        r'24',
        r'32'
    ]

    for patron in patrones:
        if re.search(patron, descripcion):
            return patron

    return "NO IDENTIFICADO"


# =========================================
# PRODUCTOS CRITICOS
# =========================================


def evaluar_prioridad(categoria, stock, salida, cantidad, descripcion):

    descripcion = str(descripcion).upper()

    try:
        stock = float(stock)
    except:
        stock = 0

    try:
        salida = float(salida)
    except:
        salida = 0

    try:
        cantidad = float(cantidad)
    except:
        cantidad = 0

    motivo = ""
    prioridad = "BAJA"

    # =====================================
    # PRODUCTOS MUERTOS
    # =====================================

    if cantidad == 0 and salida == 0:
        prioridad = "BAJA"
        motivo = "POSIBLE PRODUCTO MUERTO"

    # =====================================
    # ADAPTADORES
    # =====================================

    elif categoria == "ADAPTADOR":

        if stock <= 3:
            prioridad = "CRITICO"
            motivo = "ADAPTADOR CRITICO"

        elif stock <= 5:
            prioridad = "ALTA"
            motivo = "STOCK BAJO"

        elif stock <= 20:
            prioridad = "MEDIA"
            motivo = "REVISAR STOCK"

    # =====================================
    # CONEXIONES
    # =====================================

    elif categoria == "CONEXION":

        medidas_criticas = ["04", "06", "08", "10", "12"]

        medida_detectada = detectar_medida(descripcion)

        if medida_detectada in medidas_criticas and stock <= 5:
            prioridad = "CRITICO"
            motivo = "CONEXION CRITICA"

        elif salida >= 20 and stock <= 10:
            prioridad = "ALTA"
            motivo = "ALTA ROTACION"

        elif stock <= 5:
            prioridad = "MEDIA"
            motivo = "STOCK BAJO"

    # =====================================
    # MANGUERAS
    # =====================================

    elif categoria == "MANGUERA":

        if "1/4" in descripcion or "3/8" in descripcion or "1/2" in descripcion or '3/4' in descripcion or '1"' in descripcion:

            if stock < 50:
                prioridad = "CRITICO"
                motivo = "MANGUERA CRITICA MENOR A 50M"

        elif "1 1/4" in descripcion or "1 1/2" in descripcion or '2"' in descripcion:

            if stock < 15:
                prioridad = "ALTA"
                motivo = "MANGUERA MAYOR BAJO STOCK"

        if "R14" in descripcion:
            prioridad = "CRITICO"
            motivo = "MANGUERA R14 CRITICA"

        if "OXICORTE" in descripcion:
            prioridad = "CRITICO"
            motivo = "MANGUERA OXICORTE CRITICA"

    # =====================================
    # ORINGS
    # =====================================

    elif categoria == "ORING":

        if stock <= 20:
            prioridad = "MEDIA"
            motivo = "REVISAR ORING"

    # =====================================
    # VALVULAS
    # =====================================

    elif categoria == "VALVULA":

        if stock <= 5:
            prioridad = "ALTA"
            motivo = "VALVULA BAJO STOCK"

    return prioridad, motivo


# =========================================
# LEER EXCEL
# =========================================

print("Leyendo archivo...")


df = pd.read_excel(ARCHIVO_ENTRADA, header=9)

# =========================================
# LIMPIEZA COLUMNAS
# =========================================

df.columns = (
    df.columns
    .str.strip()
    .str.upper()
)
print("COLUMNAS DETECTADAS:")
print(df.columns)
# =========================================
# DETECTAR COLUMNAS AUTOMATICAMENTE
# =========================================

col_stock = next(
    (c for c in df.columns if "STOCK" in c),
    None
)

col_salida = next(
    (c for c in df.columns if "SALIDA" in c),
    None
)

col_descripcion = next(
    (c for c in df.columns if "DESCRIP" in c),
    None
)

col_cantidad = next(
    (c for c in df.columns if "CANTIDAD" in c),
    None
)

print("COLUMNA STOCK:", col_stock)
print("COLUMNA SALIDA:", col_salida)
print("COLUMNA DESCRIPCION:", col_descripcion)
print("COLUMNA CANTIDAD:", col_cantidad)
# =========================================
# NUEVAS COLUMNAS
# =========================================

categorias = []
prioridades = []
motivos = []
medidas = []
cantidades_sugeridas = []

for _, fila in df.iterrows():

    descripcion = fila.get(col_descripcion, "")
    stock = fila.get(col_stock, 0)
    salida = fila.get(col_salida, 0)
    cantidad = fila.get(col_cantidad, 0)

    categoria = detectar_categoria(descripcion)
    medida = detectar_medida(descripcion)

    prioridad, motivo = evaluar_prioridad(
        categoria,
        stock,
        salida,
        cantidad,
        descripcion
    )
    cantidad_sugerida = 0

    try:
        salida = float(salida)
    except:
        salida = 0

    try:
        stock = float(stock)
    except:
        stock = 0

    # =========================================
    # LOGICA CANTIDAD SUGERIDA
    # =========================================

    if categoria == "MANGUERA":

        if stock < 50:
            cantidad_sugerida = max(50 - stock, salida / 2)

    elif categoria == "ADAPTADOR":

        if stock <= 3:
            cantidad_sugerida = 10

        elif stock <= 5:
            cantidad_sugerida = 5

    elif categoria == "CONEXION":

        cantidad_sugerida = salida / 2

    else:

        cantidad_sugerida = salida / 2

    categorias.append(categoria)
    prioridades.append(prioridad)
    motivos.append(motivo)
    medidas.append(medida)
    if pd.isna(cantidad_sugerida):
        cantidad_sugerida = 0

    cantidades_sugeridas.append(round(float(cantidad_sugerida)))

# =========================================
# AGREGAR COLUMNAS
# =========================================


df["CATEGORIA"] = categorias
df["MEDIDA DETECTADA"] = medidas
df["PRIORIDAD"] = prioridades
df["MOTIVO"] = motivos
df["CANTIDAD SUGERIDA"] = cantidades_sugeridas

# =========================================
# ORDENAR
# =========================================

orden_prioridad = {
    "CRITICO": 1,
    "ALTA": 2,
    "MEDIA": 3,
    "BAJA": 4
}


df["ORDEN"] = df["PRIORIDAD"].map(orden_prioridad)


df = df.sort_values(by=["ORDEN", "CATEGORIA", "STOCK"])

# =========================================
# EXPORTAR EXCEL
# =========================================

with pd.ExcelWriter(ARCHIVO_SALIDA, engine='xlsxwriter') as writer:

    df.to_excel(writer, index=False, sheet_name='REQUERIMIENTO')
    workbook = writer.book
    worksheet = writer.sheets['REQUERIMIENTO']
    # =========================================
    #   OCULTAR COLUMNAS
    # =========================================

    columnas_ocultar = [
    "MEDIDA DETECTADA",
    "CATEGORIA",
    "PROVEEDOR SUGERIDO",
    "CÓDIGO DEL PROVEEDOR O ALTERNATIVO",
    "ALTERNATIVO",
    "UNNAMED: 9",
    "ITEM"
]

for idx, col in enumerate(df.columns):

    if col in columnas_ocultar:
        worksheet.set_column(idx, idx, None, None, {'hidden': True})
    workbook = writer.book
    worksheet = writer.sheets['REQUERIMIENTO']

    formato_critico = workbook.add_format({
        'bg_color': '#FF4D4D',
        'font_color': 'white',
        'bold': True
    })

    formato_alta = workbook.add_format({
        'bg_color': '#FFA500',
        'bold': True
    })

    formato_media = workbook.add_format({
        'bg_color': '#FFF176'
    })

    worksheet.conditional_format('A2:Z5000', {
        'type': 'formula',
        'criteria': '=$P2="CRITICO"',
        'format': formato_critico
    })

    worksheet.conditional_format('A2:Z5000', {
        'type': 'formula',
        'criteria': '=$P2="ALTA"',
        'format': formato_alta
    })

    worksheet.conditional_format('A2:Z5000', {
        'type': 'formula',
        'criteria': '=$P2="MEDIA"',
        'format': formato_media
    })

    worksheet.set_column('A:Z', 25)

print("Archivo generado correctamente")
print(f"Archivo creado: {ARCHIVO_SALIDA}")
