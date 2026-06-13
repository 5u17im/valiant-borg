# SenseConvert — Documentación Técnica

**Desarrollado por Nothing Sense**  
**Versión:** 3.1  
**Plataforma:** Windows 10 / 11  

---

## 1. Descripción General

SenseConvert es una aplicación de escritorio portable para Windows que permite convertir archivos entre los formatos PDF, Word (.docx), PowerPoint (.pptx), JPG y PNG, además de proporcionar una suite completa de utilidades de manipulación de PDF estilo ILovePDF. La aplicación se destaca por no requerir instalaciones externas complejas, utilizando el motor OCR nativo de Windows 10/11 para el reconocimiento de texto y PyMuPDF junto con `pdf2docx` para manipulaciones y conversiones avanzadas de diseño.

### 1.1 Características principales

- **Conversión universal** entre 5 formatos de archivo.
- **Herramientas de PDF integradas (estilo ILovePDF):** Fusionar, Dividir, Comprimir, Rotar, Encriptar/Proteger, Desencriptar/Desproteger, aplicar Marcas de Agua y Numeración de páginas.
- **Conservación de diseño (PDF → Word):** Utiliza `pdf2docx` para reconstruir tablas, imágenes, fuentes y estructuras de párrafos en el documento de salida.
- **Diseño Inteligente (Beta - PDF → Word):** Separa y extrae de forma inteligente bloques de texto nativo (preservándolo de forma 100% limpia) y bloques de imagen (analizados con OCR para decidir si convertirlos a texto o insertarlos como imágenes proporcionales, tales como fotos o firmas).
- **Fidelidad gráfica (PDF → PPT):** Convierte documentos PDF a diapositivas PowerPoint renderizando cada página como una imagen a pantalla completa (300 DPI), garantizando una fidelidad del 100%.
- **OCR nativo** — Usa `Windows.Media.Ocr` (API integrada en Windows 10/11) a través de PowerShell sin dependencias externas pesadas.
- **Portable** — Se distribuye como un ejecutable único (.exe), que no requiere instalación ni bibliotecas externas.
- **Interfaz moderna** — Diseño oscuro premium utilizando customtkinter, con estructura organizada por pestañas.

---

## 2. Arquitectura

### 2.1 Estructura del proyecto

```
valiant-borg/
├── app.py              # Código fuente principal (GUI + motor de conversión + herramientas PDF)
├── build.py            # Script de compilación (genera .exe portable con hidden imports)
├── icon.ico            # Ícono de la aplicación
├── requirements.txt    # Dependencias de Python
├── README.md           # Guía rápida de uso
├── docs/
│   └── TECHNICAL.md    # Este documento
└── dist/
    └── SenseConvert.exe  # Ejecutable portable auto-contenido (generado)
```

### 2.2 Diagrama de componentes

```
┌────────────────────────────────────────────────────────────────────────┐
│                              SenseConvert                              │
│                                                                        │
│       ┌───────────────────────┐         ┌──────────────────────┐       │
│       │       GUI Layer       │────────▶│      Converter       │       │
│       │    (customtkinter)    │         │       Engine         │       │
│       └───────────────────────┘         └──────────┬───────────┘       │
│                                                    │                   │
│         ┌───────────────┬──────────────────────────┼──────────────┐    │
│         │               │                          │              │    │
│  ┌──────▼──────┐ ┌──────▼──────┐            ┌──────▼──────┐ ┌─────▼──┐ │
│  │   PyMuPDF   │ │  pdf2docx   │            │ python-docx │ │ python-│ │
│  │  (PDF ops & │ │  (Word layout          │ (Word ops)  │ │ pptx   │ │
│  │  utilities) │ │  converter)            └─────────────┘ └──────────┘ │
│  └─────────────┘ └─────────────┘                                       │
│         │                                                              │
│  ┌──────▼────────────────────────────────────────────────────────────┐ │
│  │                 Windows OCR Engine (PowerShell)                   │ │
│  │                 → Windows.Media.Ocr (WinRT API)                   │ │
│  └───────────────────────────────────────────────────────────────────┘ │
└────────────────────────────────────────────────────────────────────────┘
```

### 2.3 Flujo de trabajo en pestañas

La interfaz está dividida en dos módulos principales controlados por un selector de pestañas (`ctk.CTkTabview`):
1. **Conversor:** Permite al usuario cargar cualquier archivo y elegir un formato de salida correspondiente. En conversiones de PDF a Word, el usuario puede seleccionar entre "Conservar Diseño (Layout)" (para reconstrucción visual avanzada con pdf2docx), "Sólo Texto (con OCR)" (para extraer únicamente texto plano) y "Diseño Inteligente (Beta)" (para un enfoque híbrido inteligente que conserva el texto nativo como texto y las imágenes como imágenes, analizando bloques de imagen con OCR de manera adaptativa).
2. **Herramientas PDF:** Permite seleccionar utilidades específicas. Si se elige `Combinar PDFs`, la interfaz cambia dinámicamente para permitir la selección de múltiples archivos y su ordenación en una lista scrollable; para las demás herramientas, opera bajo un esquema de selección de archivo único con paneles de configuración dedicados que se muestran y ocultan según la selección.

---

## 3. Motor de OCR y Sanitización

### 3.1 Implementación

El motor de OCR nativo de Windows se invoca dinámicamente mediante un script temporal de PowerShell que utiliza la API `Windows.Media.Ocr`. Esto garantiza cero instalaciones de binarios pesados (como Tesseract) y funciona de forma inmediata en cualquier máquina con Windows 10 o 11 actualizado.

La comunicación se realiza a través de un canal codificado en UTF-8 y se sanitiza con la siguiente expresión regular para remover caracteres de control incompatibles con XML (`python-docx` y `python-pptx`):

```python
_CTRL_RE = re.compile(r'[\x00-\x08\x0b\x0c\x0e-\x1f\x7f]')
```

---

## 4. Matriz de Conversiones e Implementación de Herramientas

### 4.1 Matriz de Conversión (Pestaña "Conversor")

| Entrada ↓ \ Salida → | PDF | Word (.docx) | PPT (.pptx) | JPG / PNG |
|----------------------|-----|-------------|-------------|-----------|
| **PDF**              | —   | ✅ pdf2docx / OCR / Híbrido | ✅ Gráfico (Fidelidad) | ✅ Renderizado (DPI) |
| **Word (.docx)**     | ✅ Texto→PDF | — | ✅ Texto→Slides | ✅ vía PDF |
| **PPT (.pptx)**      | ✅ Texto→PDF | ✅ Texto | — | ✅ vía PDF |
| **JPG / PNG**        | ✅ Embed | ✅ OCR a texto | ✅ OCR a diapositiva | ✅ Pillow (Conversión) |

### 4.2 Utilidades de PDF (Pestaña "Herramientas PDF")

1. **Combinar PDFs:** Lee múltiples PDFs con `fitz.open()` y usa `out_pdf.insert_pdf(src_pdf)` para unirlos en un único flujo de páginas, respetando el orden establecido por el usuario en la lista de la GUI.
2. **Dividir PDF:**
   - *Separar páginas:* Divide el PDF en archivos individuales `pagina_X.pdf` y los guarda en una carpeta seleccionada.
   - *Extraer rango:* Permite ingresar cadenas formateadas (ej. `1-3, 5, 8-10`) para generar un único PDF con la combinación específica de las páginas seleccionadas.
3. **Comprimir PDF:** Abre el archivo de origen y utiliza las rutinas de optimización de PyMuPDF: `doc.save(dst, garbage=4, deflate=True, clean=True)`, reduciendo sustancialmente el peso del archivo mediante la eliminación de elementos redundantes y la compresión de flujos de datos.
4. **Rotar PDF:** Aplica una rotación física a las páginas seleccionadas mediante `page.set_rotation((page.rotation + angulo) % 360)`.
5. **Proteger PDF:** Cifra el documento PDF con una contraseña de apertura (`user_password`) y de edición (`owner_password`) utilizando el estándar de cifrado seguro AES de 256 bits (`fitz.PDF_ENCRYPT_AES_256`).
6. **Desproteger PDF:** Carga un PDF cifrado, lo desbloquea con la contraseña ingresada mediante `doc.authenticate(password)` y lo guarda descifrado en la ruta de destino.
7. **Marca de Agua:** Inserta un bloque de texto translúcido y centrado en cada página del PDF utilizando shapes vectoriales mediante `shape.insert_textbox` con control de opacidad y tamaño de fuente.
8. **Numerar Páginas:** Recorre las páginas de un PDF e inyecta dinámicamente números formateados (ej. `Pág. 3 de 15`) en una posición definida (arriba/abajo, izquierda/centro/derecha) usando `page.insert_text()`.
9. **Firmar PDF:** Coloca una imagen de firma digital (PNG/JPG, preferiblemente con fondo transparente) en las páginas indicadas, ajustando proporcionalmente las dimensiones de la firma en la posición seleccionada (ej. Abajo Derecha, Centro).

---

## 5. Dependencias

### 5.1 Dependencias Python (requirements.txt)

- `customtkinter>=5.2.0` - Interfaz gráfica oscura premium.
- `PyMuPDF>=1.24.0` - Manipulación rápida de documentos PDF y herramientas.
- `python-docx>=1.1.0` - Manipulación y creación de archivos de Microsoft Word.
- `python-pptx>=1.0.0` - Manipulación y creación de archivos de Microsoft PowerPoint.
- `Pillow>=10.0.0` - Manipulación y guardado de formatos de imágenes.
- `pdf2docx>=0.5.8` - Reconstrucción avanzada de maquetación PDF a Word.

---

## 6. Compilación y Portabilidad

### 6.1 Proceso de compilación

El script `build.py` utiliza PyInstaller para empaquetar la aplicación en un ejecutable único:

```bash
python build.py
```

La directiva incluye las siguientes configuraciones críticas:
- `--onefile` y `--windowed` para generar un ejecutable único sin ventana de consola.
- `--add-data` para copiar los recursos visuales y tipográficos de `customtkinter`.
- `--version-file` para asociar el recurso `version_info.txt` que especifica metadatos de archivo de Windows (Nombre, Versión, Copyright, Compañía).
- `--hidden-import` para empaquetar módulos dinámicos como `docx`, `pptx`, `fitz`, `PIL` y `pdf2docx`.

Tras la compilación, `build.py` invoca PowerShell nativo para generar un certificado digital auto-firmado a nombre de `"Nothing Sense"` y firmar digitalmente el ejecutable `dist/SenseConvert.exe` vía `Set-AuthenticodeSignature`. Esto habilita la pestaña de "Firmas digitales" en las propiedades del archivo en Windows.

El archivo de salida `dist/SenseConvert.exe` es 100% portable y está optimizado para ejecutarse en cualquier sistema Windows 10/11 sin necesidad de tener Python instalado.

---

© 2026 Nothing Sense — Todos los derechos reservados
