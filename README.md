# SenseConvert  ·  Nothing Sense

**v3.1** — Conversor universal y suite de herramientas PDF. Portable, rápido y sin instalaciones extra.

---

## ✨ Características

- 🔄 **Conversor universal:** Conversión inteligente entre PDF, Word, PowerPoint, JPG y PNG.
  - **Diseño Inteligente (Beta - PDF → Word):** Separa y convierte de forma adaptativa el texto nativo y las imágenes mediante OCR o inserción proporcional directa.
  - **Conservación de diseño (PDF → Word):** Reconstrucción de tablas, imágenes y párrafos con `pdf2docx`.
  - **Fidelidad gráfica (PDF → PPT):** Diapositivas exactas de alta resolución.
- 🛠️ **Herramientas PDF (Estilo ILovePDF):**
  - **Combinar PDFs:** Fusión secuencial de múltiples archivos.
  - **Dividir PDF:** Separación completa o extracción por rangos personalizados (ej. `1-3, 5`).
  - **Comprimir PDF:** Reducción de peso sin pérdida de texto.
  - **Rotar PDF:** Rotación física de páginas (90°, 180°, 270°).
  - **Proteger/Desproteger PDF:** Encriptación y desencriptación AES de 256 bits mediante contraseña.
  - **Marca de agua:** Inyección de texto personalizado con control de opacidad y tamaño.
  - **Numeración de páginas:** Paginación automática en la posición deseada.
- 🔤 **OCR nativo de Windows:** Reconocimiento de texto en imágenes/scans integrado sin dependencias externas pesadas como Tesseract.
- 📦 **Ejecutable portable:** Un solo archivo `.exe`, listo para copiar y ejecutar en cualquier PC con Windows 10/11.

## 📦 Descargar

El archivo compilado se encuentra en: `dist/SenseConvert.exe`.  
Es portable y auto-contenido; simplemente cópialo a cualquier PC con Windows 10 u 11 y ejecútalo.

## 🔄 Conversiones y Herramientas Soportadas

### Conversor
- **PDF** ➔ Word, PowerPoint, JPG, PNG
- **Word** ➔ PDF, PowerPoint, JPG, PNG
- **PowerPoint** ➔ PDF, Word, JPG, PNG
- **Imagen (JPG/PNG)** ➔ PDF, Word (con OCR), PowerPoint (con OCR), Otra imagen

### Herramientas PDF
- Combinar, Dividir, Comprimir, Rotar, Proteger, Desproteger, Marca de agua, Numeración de páginas.

## 🛠️ Desarrollo

### Requisitos
- Windows 10 / 11
- Python 3.10+

### Instalar dependencias
```bash
pip install -r requirements.txt
```

### Ejecutar desde el código fuente
```bash
python app.py
```

### Compilar de nuevo el ejecutable portable
```bash
pip install pyinstaller
python build.py
```
El archivo resultante se generará en la carpeta `dist/SenseConvert.exe`.

## 📖 Documentación técnica

Para más detalles sobre algoritmos, llamadas a la API de Windows Runtime, sanitización y la matriz de conversión detallada, consulta [`docs/TECHNICAL.md`](docs/TECHNICAL.md).

---

© 2026 Nothing Sense — Todos los derechos reservados
