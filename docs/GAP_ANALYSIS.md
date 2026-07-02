# Análisis de Brechas Funcionales (Gap Analysis)
## Proyecto: SenseConvert v4.0

Este documento analiza la brecha entre el estado actual de las funcionalidades de **SenseConvert v4.0** y el comportamiento ideal esperado en soluciones comerciales o en la planeación futura (como la migración a Android). El objetivo es identificar limitaciones técnicas, áreas de mejora y estructurar la hoja de ruta (Roadmap) para la versión 5.0.

---

## 1. Matriz de Estado Actual y Brechas (Gaps)

A continuación se detalla el estado actual de cada funcionalidad clave, su limitación técnica (gap) y la solución recomendada.

| Funcionalidad | Estado Actual (v4.0) | Brecha Funcional (Gap) | Severidad | Solución Propuesta (v5.0) |
|---|---|---|---|---|
| **Conversor PDF a Word (Diseño Inteligente)** | **Beta.** Separa texto nativo de imágenes. Las imágenes pasan por OCR para decidir si se extrae texto o se insertan. | En páginas con múltiples columnas, el flujo de lectura puede desordenarse. Las tablas dentro de imágenes no se reconstruyen como tablas DOCX editables. | **Media** | Implementar detección de columnas mediante agrupamiento geométrico de coordenadas de bloques (`bounding boxes`). |
| **Conversor PDF a PowerPoint** | **Estable (Fidelidad).** Renderiza cada página del PDF como una imagen completa a 300 DPI y la coloca a pantalla completa en la diapositiva. | El texto en el PowerPoint resultante **no es editable**. El peso del archivo `.pptx` crece sustancialmente por la inclusión de imágenes de alta resolución. | **Alta** | Desarrollar un parser vectorial que extraiga textos y formas nativas del PDF e inyecte cajas de texto (`shapes.add_textbox`) con coordenadas reales en las diapositivas de PPTX. |
| **Exportación PPTX a Web** | **Estable.** Genera una carpeta autogestionada `[nombre]_web/` con visor responsivo oscuro. Extrae textos e imágenes de forma secuencial. | Se pierden todas las transiciones, animaciones de entrada, SmartArts y videos/audios incrustados de la presentación original. El orden visual puede variar en diseños de diapositiva muy complejos. | **Media** | Utilizar librerías JS como `Reveal.js` o transformar la lógica para compilar los elementos nativos a formatos vectoriales SVG interactivos, soportando transiciones básicas de desvanecimiento. |
| **Eliminador de Fondo de Imagen** | **Estable.** Analiza el color predominante de las esquinas del lienzo de la imagen y lo transparenta usando Pillow bajo un umbral de tolerancia. | Es ineficaz en imágenes con fondos degradados, sombras pronunciadas o escenas complejas (por ejemplo, retratos de personas con cabello suelto). | **Baja** | Ofrecer un selector para alternar entre el filtro local rápido de Pillow y un modelo de IA liviano integrado de segmentación (ej. ONNX Rembg embebido de forma local). |
| **Motor de OCR** | **Estable.** Invoca la API `Windows.Media.Ocr` de Windows Runtime a través de scripts de PowerShell de forma dinámica. | **1.** Exclusivo de sistemas operativos Windows (bloquea la portabilidad a Linux/macOS o Android).<br>**2.** Latencia de arranque (1.5s - 3s) debido a la inicialización de PowerShell.<br>**3.** Depende de los idiomas de OCR instalados por el usuario en Windows. | **Alta** | Integrar un motor OCR portable multiplataforma nativo de Python en demanda (como `EasyOCR` o un wrapper C++ ultraligero de Tesseract) para entornos no-Windows. |
| **Visor de Documentos** | **Estable.** Muestra PDFs y permite navegar, hacer zoom y realizar búsquedas de texto con resaltado amarillo interactivo. | **1.** No permite la interacción con formularios PDF interactivos (AcroForms).<br>**2.** Falta soporte para anotaciones (subrayado, comentarios, dibujo libre).<br>**3.** No dispone de opción para mandar a imprimir directamente. | **Media** | Implementar un sistema de capas vectoriales sobre el lienzo del visor para permitir dibujar firmas, añadir texto de comentarios y usar la API de impresión de Windows (`win32print`). |
| **Estrategia Android (APK)** | **Conceptual.** La lógica de negocio está desacoplada de la interfaz gráfica tkinter. | La interfaz actual basada en `customtkinter` **no es compatible** con dispositivos móviles. No existe un flujo de compilación para generar archivos `.apk`. | **Alta** | Migrar la GUI a **Flet (Python + Flutter)**, lo que permitirá generar tanto el ejecutable de Windows como el APK de Android compartiendo el 95% del código del motor de conversión. |

---

## 2. Brechas de Infraestructura y Compilación

* **Falsos Positivos de Seguridad (Antivirus):**
  * *Estado Actual:* PyInstaller empaqueta el intérprete de Python y todas las DLLs en un ejecutable monolítico, lo que provoca alertas heurísticas en antivirus estrictos.
  * *Gap:* Desconfianza por parte del usuario final a pesar de que el código fuente sea libre y seguro.
  * *Mitigación:* Aunque el script `build.py` firma digitalmente el ejecutable importando el certificado al almacén de confianza del usuario, se debe enviar el ejecutable portable a los portales de verificación (como Microsoft Defender Security Intelligence) previo al lanzamiento público para su inclusión en listas blancas oficiales.

* **Administración de Recursos de Memoria:**
  * *Estado Actual:* El visor carga las páginas renderizadas en memoria RAM como imágenes PIL en tiempo real.
  * *Gap:* En documentos PDF de más de 100 páginas, la memoria RAM utilizada por la aplicación puede escalar a valores elevados si no se reciclan los mapas de bits.
  * *Mitigación:* Implementar un buffer circular de caché de páginas en el visor (ej. mantener solo la página actual, la anterior y la siguiente en memoria, y liberar las demás).

---

## 3. Hoja de Ruta para Cerrar Brechas (Roadmap v5.0)

A partir de los hallazgos de este análisis de brechas, se propone el siguiente cronograma de desarrollo estructurado para la siguiente versión mayor:

```mermaid
gantt
    title Roadmap para SenseConvert v5.0
    dateFormat  YYYY-MM-DD
    section Core Multiplataforma
    OCR Portable (Reemplazo PowerShell)   :active, 2026-07-01, 20d
    section Motores de Conversión
    PDF a PPTX Editable (Parser Vectorial)  : 2026-07-15, 25d
    Optimización del Modo Híbrido (Tablas) : 2026-08-05, 15d
    section Visor e Interactividad
    Anotaciones e Impresión Local          : 2026-08-15, 20d
    Caché Circular de Memoria              : 2026-08-25, 10d
    section Portabilidad Móvil
    Migración de GUI a Flet (Flutter)      : 2026-09-01, 35d
    Compilación y Testeo APK (Android)      : 2026-10-05, 20d
```

### 3.1 Prioridades de Corto Plazo (Q3 - 2026)
1. **OCR Portable:** Eliminar la dependencia de PowerShell para acelerar el procesamiento y habilitar futuros ports a otros sistemas operativos.
2. **Parser Vectorial de PDF a PPTX:** Reemplazar las imágenes fijas por cajas de texto editables en las diapositivas.
3. **Caché Circular:** Optimizar el consumo de RAM en archivos PDF extensos.

### 3.2 Prioridades de Mediano Plazo (Q4 - 2026)
1. **Migración a Flet:** Reescribir la GUI en Flet para unificar el código entre la versión de Windows y la versión móvil.
2. **Despliegue APK:** Configurar el entorno de compilación de Android para lanzar el primer instalador móvil oficial de SenseConvert.
