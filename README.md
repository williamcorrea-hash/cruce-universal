# Cruce Universal

Proyecto en Python para cruzar textos de origen contra un catálogo maestro usando tres niveles:

1. **Mandatorios**: cruces forzados al 100%.
2. **Código Regex**: extracción de códigos mediante expresión regular.
3. **Fuzzy Matching**: coincidencia aproximada con `thefuzz`.

El script original se conserva como `Cruce universal.py`. La versión recomendada para GitHub y ejecución por consola está en `src/cruce_universal/main.py`.

---

## Estructura del proyecto

```text
cruce-universal/
├── README.md
├── requirements.txt
├── pyproject.toml
├── .gitignore
├── Cruce universal.py
├── src/
│   └── cruce_universal/
│       ├── __init__.py
│       └── main.py
├── examples/
└── docs/
```

---

## Requisitos

- Python 3.10 o superior.
- Excel instalado si usas la versión original con `xlwings`.
- Para la versión recomendada por consola no necesitas tener Excel abierto; genera un archivo nuevo de resultado.

---

## Instalación local

```bash
git clone https://github.com/TU_USUARIO/cruce-universal.git
cd cruce-universal
python -m venv .venv
```

Activar entorno virtual:

### Windows PowerShell

```powershell
.venv\Scripts\Activate.ps1
```

### Windows CMD

```cmd
.venv\Scripts\activate.bat
```

### macOS / Linux

```bash
source .venv/bin/activate
```

Instalar dependencias:

```bash
pip install -r requirements.txt
```

---

## Uso recomendado

### 1. Crear plantilla Excel

Si no existe el archivo `Cruce_Universal.xlsx`, el comando lo crea automáticamente:

```bash
python -m src.cruce_universal.main --excel Cruce_Universal.xlsx
```

Luego abre el Excel y llena estas hojas:

- `Origen`: textos sucios a cruzar.
- `Catalogo`: catálogo maestro correcto.
- `Reglas`: palabras o frases para limpiar.
- `Mandatorios`: cruces forzados.
- `Lista_negra`: cruces prohibidos.
- `Config`: umbral fuzzy y regex de código.

### 2. Ejecutar cruce

```bash
python -m src.cruce_universal.main --excel Cruce_Universal.xlsx
```

Esto genera:

```text
Cruce_Universal_resultado.xlsx
```

También puedes definir una salida personalizada:

```bash
python -m src.cruce_universal.main --excel Cruce_Universal.xlsx --salida resultados.xlsx
```

---

## Uso del script original

El archivo `Cruce universal.py` usa una ruta fija:

```python
ruta_excel = r"C:\Users\crrodriguez\Desktop\MX POS\Cruce_Universal.xlsx"
```

Antes de ejecutarlo, cambia esa ruta por la ubicación real de tu Excel. Además, la versión original usa `xlwings`, por lo que normalmente debes tener el Excel abierto.

Ejecutar:

```bash
python "Cruce universal.py"
```

---

## Subir a GitHub

### 1. Crear repositorio local

```bash
git init
git add .
git commit -m "Primer commit: estructura inicial del proyecto"
```

### 2. Crear repositorio en GitHub

En GitHub, crea un repositorio nuevo llamado por ejemplo:

```text
cruce-universal
```

No agregues README, `.gitignore` ni licencia desde GitHub si ya existen localmente.

### 3. Conectar y subir

Reemplaza `TU_USUARIO` por tu usuario de GitHub:

```bash
git branch -M main
git remote add origin https://github.com/TU_USUARIO/cruce-universal.git
git push -u origin main
```

---

## Compartir el proyecto

Puedes compartirlo de tres formas:

1. **Repositorio GitHub público o privado**: comparte el enlace del repositorio.
2. **ZIP del proyecto**: descarga el proyecto como ZIP desde GitHub o comprime la carpeta local.
3. **Invitación a colaboradores**: en GitHub ve a `Settings > Collaborators` y agrega el usuario o correo.

---

## Notas importantes

- No subas archivos Excel reales con información sensible.
- El `.gitignore` excluye `.xlsx` para evitar subir bases de datos o resultados por accidente.
- Si quieres subir una plantilla de ejemplo, guárdala en `examples/` y ajusta el `.gitignore` si hace falta.
