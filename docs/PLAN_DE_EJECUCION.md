# Plan de Ejecución Técnico: Transición a SenseConvert v5.0
## De Aplicación Portable Windows a Suite Local Multiplataforma y Móvil

Este documento define el **Plan de Ejecución Técnico** detallado para mitigar las brechas funcionales identificadas en la versión 4.0 y lograr el lanzamiento exitoso de **SenseConvert v5.0**. El plan abarca la reorganización de la arquitectura, cronogramas de desarrollo, estrategias de pruebas e hitos de entrega.

---

## 1. Re-Arquitectura del Sistema (Modularización)

Actualmente, el archivo [app.py](file:///c:/Users/calve/Documents/antigravity/valiant-borg/app.py) contiene tanto la lógica de la interfaz gráfica (customtkinter) como el motor de conversión y herramientas. Para permitir la portabilidad a Android (móvil) y cerrar las brechas de rendimiento, es mandatorio separar el sistema en una arquitectura limpia y modularizada:

```
valiant-borg/
├── src/
│   ├── core/
│   │   ├── __init__.py
│   │   ├── ocr_engine.py    # Abstracción de OCR (Local/Multiplataforma)
│   │   └── converter.py     # Lógica matemática y algoritmos de conversión
│   ├── pdf_tools/
│   │   ├── __init__.py
│   │   ├── modifiers.py     # Fusión, división, compresión, rotación, marcas
│   │   └── signatures.py    # Motor de firmas y estampados por coordenadas
│   └── gui/
│       ├── __init__.py
│       ├── desktop/         # GUI de CustomTkinter (Mantenimiento Windows)
│       └── flet_app/        # Nueva GUI unificada en Flet (Móvil + Desktop v5.0)
├── docs/
│   └── PLAN_DE_EJECUCION.md # Este documento
└── build_v5.py              # Script de compilación automatizado (EXE y APK)
```

---

## 2. Desglose de Trabajo (WBS) y Cronograma

El plan se ejecutará en **4 fases secuenciales** a lo largo de un periodo estimado de **16 semanas** (4 meses).

```
┌────────────────────────────────────────────────────────┐
│ FASE 1: OCR Multiplataforma y Desacoplamiento (S1-S4) │
└───────────────────────────┬────────────────────────────┘
                            ▼
┌────────────────────────────────────────────────────────┐
│ FASE 2: Conversión Vectorial y Maquetación (S5-S8)     │
└───────────────────────────┬────────────────────────────┘
                            ▼
┌────────────────────────────────────────────────────────┐
│ FASE 3: Optimizaciones de Memoria e Impresión (S9-S12) │
└───────────────────────────┬────────────────────────────┘
                            ▼
┌────────────────────────────────────────────────────────┐
│ FASE 4: Interfaz Unificada Flet y Portabilidad (S13-16)│
└────────────────────────────────────────────────────────┘
```

### Fase 1: OCR Multiplataforma y Desacoplamiento de Lógica (Semanas 1 a 4)
* **Objetivo:** Eliminar la dependencia de PowerShell/WinRT OCR y modularizar el código.
* **Tareas Específicas:**
  * **T1.1:** Migrar el motor OCR a `easyocr` o encapsular `tesseract-ocr` mediante un wrapper C++ precompilado estáticamente.
  * **T1.2:** Extraer todas las funciones de `class Converter` de `app.py` hacia módulos independientes en `/src/core/` y `/src/pdf_tools/`.
  * **T1.3:** Crear pruebas de integración unitarias de conversión que corran en consola (`pytest`), aislando la GUI.
* **Hito 1:** Código base modularizado y OCR corriendo de forma nativa en macOS, Linux y Windows sin dependencias de PowerShell.

### Fase 2: Conversión Vectorial y Maquetación Inteligente (Semanas 5 a 8)
* **Objetivo:** Solventar las brechas de PowerPoint no editable y maquetación de múltiples columnas en Word.
* **Tareas Específicas:**
  * **T2.1:** Implementar el parser vectorial para PDF -> PPTX. Extraer fuentes, tamaños de letra y coordenadas de cajas de texto del PDF para inyectarlas directamente en `python-pptx` (evitar renderizar la diapositiva como imagen si el PDF tiene texto nativo).
  * **T2.2:** Integrar un algoritmo de detección de columnas basado en el algoritmo de agrupamiento XY-Cut o RAST para mejorar la precisión del flujo en el modo "Híbrido/Diseño Inteligente".
  * **T2.3:** Integrar `Reveal.js` o compilar a diapositivas dinámicas SVG para mejorar la fidelidad de exportación de PPTX a Web (HTML/CSS/JS).
* **Hito 2:** Conversor PDF a PowerPoint 100% editable y reconstrucción de textos nativos con estructura de columnas perfecta en Word.

### Fase 3: Optimizaciones de Memoria e Impresión Local (Semanas 9 a 12)
* **Objetivo:** Reducir fugas de memoria del visor en PDFs largos y dotar al visor de interactividad (anotaciones e impresión).
* **Tareas Específicas:**
  * **T3.1:** Reemplazar el almacenamiento de páginas renderizadas en el visor por un buffer circular de tamaño 3 (página anterior, actual y siguiente). Las páginas lejanas se liberan de RAM (`PIL.Image.close()`).
  * **T3.2:** Diseñar la API de dibujo y anotaciones sobre el Canvas del visor (subrayador amarillo vectorial y firmas autógrafas dinámicas a mano alzada con el mouse/lápiz táctil).
  * **T3.3:** Conectar el visor con la API de impresión local usando la librería `pywin32` en Windows y controladores CUPS en Linux/macOS.
* **Hito 3:** Visor de PDF optimizado capaz de abrir archivos de más de 500 páginas sin superar los 150 MB de consumo de RAM, con capacidad de anotación e impresión directa.

### Fase 4: Interfaz Unificada (Flet) y Compilación APK (Semanas 13 a 16)
* **Objetivo:** Lograr la portabilidad móvil de SenseConvert.
* **Tareas Específicas:**
  * **T4.1:** Programar la interfaz de usuario utilizando el framework **Flet** (Flutter para Python), replicando el diseño oscuro premium y las animaciones actuales.
  * **T4.2:** Integrar el visor de firmas e interactividad adaptativa para pantallas táctiles de dispositivos móviles Android.
  * **T4.3:** Configurar el pipeline de compilación para Android usando `flet build apk` (requiere SDK de Android y Gradle).
  * **T4.4:** Producir el APK ejecutable firmado digitalmente y realizar pruebas físicas en dispositivos Android 10, 11, 12, 13 y 14.
* **Hito 4:** Lanzamiento oficial de SenseConvert v5.0 (instalador portátil de Windows `.exe` y APK móvil de Android `.apk`).

---

## 3. Estrategia de Pruebas (Quality Assurance)

Para asegurar que los cambios de re-arquitectura no generen regresiones en las conversiones, se implementará el siguiente plan de testing:

### 3.1 Pruebas Unitarias Automatizadas
* **Herramienta:** `pytest`.
* **Archivos de Prueba:** `tests/test_converter.py`, `tests/test_pdf_tools.py`.
* **Casos de Uso:**
  * Validar que la fusión de 3 PDFs mantenga la integridad y número total de páginas.
  * Validar que la encriptación AES-256 impida la lectura del documento sin contraseña mediante PyMuPDF.
  * Validar que el OCR devuelva cadenas de texto esperadas sobre un conjunto de 10 imágenes de prueba con texto conocido.

### 3.2 Pruebas de Consumo de Recursos
* **Herramienta:** Script de monitoreo basado en `psutil` para medir uso de CPU y RAM.
* **Umbral de Aceptación:**
  * Uso máximo de RAM durante conversión pesada: 350 MB.
  * Uso de RAM en reposo del visor (PDF de 200 páginas): < 100 MB.

---

## 4. Pipeline de Despliegue y Distribución (CI/CD)

El script `build_v5.py` se encargará de automatizar las compilaciones y firma digital en las plataformas objetivo:

### Compilación para Windows
```bash
python build_v5.py --target windows
```
* Compila la GUI de Flet/Desktop en un único ejecutable standalone mediante PyInstaller.
* Genera la firma digital válida e importa el certificado raíz localmente.

### Compilación para Android
```bash
python build_v5.py --target android
```
* Empaqueta el motor de Python y las librerías compatibles (Pillow, PyMuPDF, python-docx, etc.) dentro del contenedor APK.
* Compila los assets de Flutter y genera el paquete optimizado `SenseConvert.apk` listo para sideloading o distribución.
