# 📄🔄 Conversor Office a PDF y herramientas PDF

Este proyecto está pensado para Windows con Microsoft Office instalado.  
Permite:

- 📝 Convertir **Word (.doc, .docx)** a PDF
- 📊 Convertir **Excel (.xls, .xlsx)** a PDF
- 🎯 Convertir **PowerPoint (.ppt, .pptx)** a PDF
- 🔗 **Unir** varios PDFs en uno solo
- ✂️ **Cortar** un PDF:
  - Todas las páginas (un archivo por página)
  - Rango específico de páginas (un solo PDF)
- 🖥️ Usar todo lo anterior con **interfaz gráfica moderna** (`PyQt6`)

## 📋 1. Requisitos

- 🪟 Windows
- 🐍 Python 3.10+ (recomendado)
- 📦 Microsoft Office instalado (Word, Excel, PowerPoint)

## 🛠️ 2. Instalación

Abre una terminal en la carpeta del proyecto (`F:\pdf-converter-main`) y ejecuta:

```bash
pip install -r requirements.txt
```

> 💡 Si tienes varias versiones de Python, puede que necesites usar `py -m pip install -r requirements.txt`.

### Dependencias principales:
- `pywin32` - Para automatización COM de Microsoft Office
- `PyPDF2` - Para manipulación de archivos PDF
- `PyQt6` - Para la interfaz gráfica

## 🎨 3. Uso con interfaz gráfica (recomendado)

Desde la carpeta del proyecto:

```bash
python gui.py
```

Se abrirá una ventana con tres pestañas:

- 📄 **Convertir a PDF**: seleccionas un archivo de Word/Excel/PPT y genera un PDF automáticamente (detecta el tipo de archivo).
- 🔗 **Unir PDFs**: agrega varios PDFs a una lista, reordénalos si es necesario y únelos en uno solo.
- ✂️ **Cortar PDF**: dos modos disponibles:
  - **Todas las páginas**: crea un archivo PDF por página en una carpeta específica.
  - **Rango de páginas**: extrae un rango específico de páginas en un solo PDF.

## 💻 4. Uso programático (Python)

Puedes importar las funciones directamente en tus scripts de Python:

### 📝 4.1. Word a PDF

```python
from converter import word_to_pdf

# Con nombre de salida específico
pdf_path = word_to_pdf("ruta/al/documento.docx", "ruta/salida.pdf")

# Usa el mismo nombre que el archivo de entrada
pdf_path = word_to_pdf("ruta/al/documento.docx")
```

### 📊 4.2. Excel a PDF

```python
from converter import excel_to_pdf

pdf_path = excel_to_pdf("ruta/al/libro.xlsx", "ruta/salida.pdf")
```

### 🎯 4.3. PowerPoint a PDF

```python
from converter import ppt_to_pdf

pdf_path = ppt_to_pdf("ruta/al/presentacion.pptx", "ruta/salida.pdf")
```

### 🔗 4.4. Unir PDFs

```python
from pdf_tools import merge_pdfs

pdf_list = ["archivo1.pdf", "archivo2.pdf", "archivo3.pdf"]
result_path = merge_pdfs(pdf_list, "salida/unido.pdf")
```

### ✂️ 4.5. Cortar PDFs

```python
from pdf_tools import split_pdf, split_pdf_range

# Todas las páginas (un archivo por página)
generated_files = split_pdf("original.pdf", "salida/pagina_{num}.pdf")

# Rango específico de páginas (un solo archivo)
range_pdf = split_pdf_range("original.pdf", 3, 7, "salida/rango_3-7.pdf")
```

## 📝 5. Notas importantes

- ✅ Para que la conversión funcione, Word/Excel/PowerPoint deben poder abrir los archivos sin mostrar cuadros de diálogo bloqueantes.
- 👀 Si ves ventanas de Office abriéndose brevemente, es normal: se usan para hacer la conversión mediante automatización COM.
- 📁 Las carpetas de salida se crean automáticamente si no existen.
- 🔄 PowerPoint requiere que la aplicación sea visible durante la conversión (es un requisito de la API de COM).

## 📂 6. Estructura del proyecto

```
pdf-converter-main/
├── 📄 README.md           # Este archivo
├── 📄 requirements.txt    # Dependencias Python (pywin32, PyPDF2, PyQt6)
├── 🖥️ gui.py             # Interfaz gráfica principal con PyQt6
├── 🔄 converter.py       # Funciones de conversión Office→PDF
├── 🔧 pdf_tools.py       # Funciones para manipular PDFs
└── 📂 __pycache__/       # Archivos compilados Python (autogenerado)
```

## 🚀 7. Características técnicas

- **Automatización COM**: Usa `pywin32` para interactuar con Microsoft Office mediante interfaces COM nativas de Windows
- **Manipulación PDF**: Usa `PyPDF2` para unir, cortar y extraer páginas de PDFs
- **Interfaz moderna**: Construida con `PyQt6` para una experiencia de usuario fluida y responsiva
- **Detección automática**: La GUI detecta automáticamente el tipo de archivo Office según la extensión
- **Manejo de errores**: Captura de excepciones con mensajes de error amigables en la interfaz
- **Validación**: Validación de rangos de páginas y existencia de archivos antes de procesar
- **Flexibilidad**: API modular permite usar las funciones individualmente en otros proyectos