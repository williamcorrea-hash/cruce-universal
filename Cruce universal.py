import pandas as pd
import re
import os
from thefuzz import process, fuzz
import xlwings as xw

# ==========================================
# 1. CONFIGURACIÓN DEL ARCHIVO MAESTRO
# ==========================================
# Define aquí la ruta de tu archivo de cruce universal.
ruta_excel = r"C:\Users\crrodriguez\Desktop\MX POS\Cruce_Universal.xlsx"

# ==========================================
# 2. GENERADOR DE PLANTILLA (Si no existe el archivo)
# ==========================================
def crear_plantilla(ruta):
    print(f"No se encontró el archivo en {ruta}. Creando plantilla maestra...")
    with pd.ExcelWriter(ruta, engine='openpyxl') as writer:
        
        # 0. Hoja Instrucciones (Guía de uso para el usuario)
        pd.DataFrame({
            'Pestaña / Tema': [
                '1. Origen',
                '2. Catalogo',
                '3. Reglas',
                '4. Mandatorios',
                '5. Lista_negra',
                '6. Config',
                '💡 Tip Regex (4 números)',
                '💡 Tip Regex (Letras + Números)'
            ],
            '¿Para qué sirve y cómo se usa?': [
                'Pega aquí los textos sucios que quieres cruzar. El script llenará las columnas de resultados automáticamente.',
                'Pega aquí tu lista maestra de opciones correctas y limpias (tu catálogo oficial).',
                'Escribe palabras que estorban y quieres borrar antes de cruzar (ej. SUCURSAL, FARMACIA, DE CV).',
                'Cruces directos. Si dice "X", crúzalo siempre con "Y" al 100% de seguridad.',
                'Cruces prohibidos. Evita que "X" se cruce por error con "Y".',
                'Ajusta el umbral de acierto (ej. 40) y la fórmula (Regex) para extraer códigos de las sucursales.',
                'Si el código de tienda tiene 4 números, ve a Config y usa el Regex: (\\d{4})',
                'Si el código empieza con MX y tiene 3 números, ve a Config y usa el Regex: (MX\\d{3})'
            ]
        }).to_excel(writer, sheet_name='Instrucciones', index=False)

        # 1. Hoja Origen (Lo que quieres cruzar)
        pd.DataFrame({
            'Texto_Origen': ['FARMACIA BENAVIDES HOMERO', 'EJEMPLO NO CRUZABLE', 'BENAVIDES BARRAGAN 2'],
            'Match_Catalogo': ['', '', ''],
            'Similitud_%': ['', '', ''],
            'Tipo_de_Cruce': ['', '', '']
        }).to_excel(writer, sheet_name='Origen', index=False)
        
        # 2. Hoja Catalogo (Universo de opciones)
        pd.DataFrame({
            'Texto_Catalogo': ['SUCURSAL HOMERO N001', 'SUCURSAL BARRAGAN OFICIAL']
        }).to_excel(writer, sheet_name='Catalogo', index=False)
        
        # 3. Hoja Reglas (Limpieza)
        pd.DataFrame({
            'Palabra_o_Frase': ['FARMACIAS', 'FARMACIA', 'BENAVIDES', 'SUC.', 'SUCURSAL', 'S A B DE C V'],
            'Reemplazar_Por': ['', '', '', '', '', '']
        }).to_excel(writer, sheet_name='Reglas', index=False)
        
        # 4. Hoja Mandatorios (Forzados)
        pd.DataFrame({
            'From': ['BENAVIDES BARRAGAN 2'],
            'To': ['SUCURSAL BARRAGAN OFICIAL']
        }).to_excel(writer, sheet_name='Mandatorios', index=False)
        
        # 5. Hoja Lista Negra (Prohibidos)
        pd.DataFrame({
            'From': ['EJEMPLO NO CRUZABLE'],
            'To': ['SUCURSAL HOMERO N001']
        }).to_excel(writer, sheet_name='Lista_negra', index=False)
        
        # 6. Hoja Configuración (Parámetros)
        pd.DataFrame({
            'Parametro': ['Umbral_Fuzzy', 'Regex_Extraer_Codigo'],
            'Valor': [40, r'([A-Za-z]\d{3})'] 
        }).to_excel(writer, sheet_name='Config', index=False)
        
    print("¡Plantilla creada exitosamente! Por favor, llénala con tus datos y vuelve a ejecutar el script.")
    exit()

if not os.path.exists(ruta_excel):
    crear_plantilla(ruta_excel)

# ==========================================
# 3. CARGAR DATOS DESDE EL EXCEL UNIVERSAL
# ==========================================
print("Cargando archivo maestro...")
xls = pd.ExcelFile(ruta_excel)

df_origen = pd.read_excel(xls, sheet_name='Origen')
df_catalogo = pd.read_excel(xls, sheet_name='Catalogo')
df_reglas = pd.read_excel(xls, sheet_name='Reglas')
df_mandatorios = pd.read_excel(xls, sheet_name='Mandatorios')
df_lista_negra = pd.read_excel(xls, sheet_name='Lista_negra')
df_config = pd.read_excel(xls, sheet_name='Config')

# --- Procesar Configuración ---
config_dict = dict(zip(df_config['Parametro'], df_config['Valor']))
UMBRAL = int(config_dict.get('Umbral_Fuzzy', 40))
REGEX_CODIGO_STR = str(config_dict.get('Regex_Extraer_Codigo', ''))
REGEX_CODIGO = re.compile(REGEX_CODIGO_STR) if REGEX_CODIGO_STR and REGEX_CODIGO_STR != 'nan' else None

# --- Procesar Listas y Diccionarios ---
mandatorios_dict = {}
for _, row in df_mandatorios.iterrows():
    if pd.notna(row['From']) and pd.notna(row['To']):
        mandatorios_dict[str(row['From']).strip().upper()] = str(row['To']).strip()

lista_negra_set = set()
for _, row in df_lista_negra.iterrows():
    if pd.notna(row['From']) and pd.notna(row['To']):
        lista_negra_set.add((str(row['From']).strip().upper(), str(row['To']).strip().upper()))

reglas_limpieza = []
for _, row in df_reglas.iterrows():
    if 'Palabra_o_Frase' in df_reglas.columns and pd.notna(row['Palabra_o_Frase']):
        palabra_normal = str(row['Palabra_o_Frase']).strip()
        reemplazo = str(row['Reemplazar_Por']) if pd.notna(row['Reemplazar_Por']) else ""
        patron_seguro = r'(?<!\w)' + re.escape(palabra_normal) + r'(?!\w)'
        reglas_limpieza.append((patron_seguro, reemplazo))
    elif 'Buscar_Regex' in df_reglas.columns and pd.notna(row['Buscar_Regex']):
        patron = str(row['Buscar_Regex'])
        reemplazo = str(row['Reemplazar_Por']) if pd.notna(row['Reemplazar_Por']) else ""
        reglas_limpieza.append((patron, reemplazo))

# ==========================================
# 4. FUNCIONES UNIVERSALES
# ==========================================
def extraer_codigo(texto):
    if not REGEX_CODIGO or pd.isna(texto): return None
    match = REGEX_CODIGO.search(str(texto))
    return match.group(1).upper() if match else None

def limpiar_texto(texto):
    if pd.isna(texto): return ""
    texto = str(texto).upper()
    if REGEX_CODIGO:
        texto = REGEX_CODIGO.sub('', texto)
    for patron, reemplazo in reglas_limpieza:
        texto = re.sub(patron, reemplazo, texto, flags=re.IGNORECASE)
    texto = re.sub(r'[^A-Z0-9\sÁÉÍÓÚÑ]', ' ', texto)
    texto = re.sub(r'\s+', ' ', texto).strip()
    return texto

# ==========================================
# 5. PREPARACIÓN DEL CATÁLOGO
# ==========================================
print("Procesando catálogo...")
df_catalogo['Codigo_Extracted'] = df_catalogo['Texto_Catalogo'].apply(extraer_codigo)
df_catalogo['Nombre_Limpio'] = df_catalogo['Texto_Catalogo'].apply(limpiar_texto)

dict_codigos_cat = dict(zip(df_catalogo['Codigo_Extracted'], df_catalogo['Texto_Catalogo']))
dict_codigos_cat.pop(None, None) 

# ==========================================
# 6. MOTOR DE CRUCE
# ==========================================
print(f"Iniciando cruce (Umbral: {UMBRAL}%)...")
resultados = []
scores = []
tipos = []

for index, row in df_origen.iterrows():
    texto_origen = row['Texto_Origen']
    
    # Si la fila de origen está vacía, dejamos todo en blanco
    if pd.isna(texto_origen):
        resultados.append(""); scores.append(""); tipos.append("")
        continue
        
    f_check = str(texto_origen).strip().upper()
    match_final = None
    score_final = ""
    tipo_cruce = ""
    
    # Nivel 1: Mandatorio
    if f_check in mandatorios_dict:
        match_final = mandatorios_dict[f_check]
        score_final = 100
        tipo_cruce = "MANDATORIO"
    else:
        codigo_origen = extraer_codigo(texto_origen)
        texto_limpio_origen = limpiar_texto(texto_origen)
        
        # Nivel 2: Código Regex
        if codigo_origen and codigo_origen in dict_codigos_cat:
            candidato_codigo = dict_codigos_cat[codigo_origen]
            if (f_check, str(candidato_codigo).strip().upper()) not in lista_negra_set:
                match_final = candidato_codigo
                score_final = 100
                tipo_cruce = "POR CÓDIGO"

        # Nivel 3: Fuzzy Matching
        if not match_final and texto_limpio_origen:
            mejores_matches = process.extract(
                query=texto_limpio_origen, 
                choices=df_catalogo['Nombre_Limpio'].tolist(), 
                scorer=fuzz.token_set_ratio,
                limit=5
            )
            
            for match in mejores_matches:
                texto_candidato = match[0]
                score_candidato = match[1]
                
                if score_candidato >= UMBRAL:
                    fila_match = df_catalogo[df_catalogo['Nombre_Limpio'] == texto_candidato].iloc[0]
                    sucursal_candidata = fila_match['Texto_Catalogo']
                    t_check_fuzzy = str(sucursal_candidata).strip().upper()
                    
                    if (f_check, t_check_fuzzy) not in lista_negra_set:
                        match_final = sucursal_candidata
                        score_final = score_candidato
                        tipo_cruce = "FUZZY MATCH"
                        break 
                else:
                    break

    # Si no hay coincidencia, dejamos todo en blanco
    if not match_final:
        match_final = ""
        score_final = ""
        tipo_cruce = ""

    resultados.append(match_final)
    scores.append(score_final)
    tipos.append(tipo_cruce)

# Asignar resultados al DataFrame original
df_origen['Match_Catalogo'] = resultados
df_origen['Similitud_%'] = scores
df_origen['Tipo_de_Cruce'] = tipos

# ==========================================
# 7. GUARDAR EN EXCEL ABIERTO (xlwings)
# ==========================================
print("Actualizando Excel...")

try:
    wb = xw.Book(ruta_excel)
    
    # Actualizar Hoja Origen con los nuevos resultados
    hoja_origen = wb.sheets['Origen']
    hoja_origen.range('A1').options(index=False).value = df_origen
    hoja_origen.autofit(axis="columns")
    
    print("¡Proceso completado con éxito! Revisa tu Excel.")
    
except Exception as e:
    print(f"Error: Asegúrate de tener el Excel abierto. Detalle: {e}")