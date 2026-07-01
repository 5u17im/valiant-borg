# Especificación de Requisitos de Software (ERS)
## Proyecto: SenseConvert v4.0

**Autor:** Nothing Sense  
**Fecha:** 1 de julio de 2026  
**Estado:** Aprobado  

---

## 1. Introducción

### 1.1 Propósito
Este documento define las especificaciones de requisitos de software (ERS) para la aplicación **SenseConvert v4.0**. Detalla las funcionalidades, el comportamiento del sistema, las restricciones operativas y los requisitos no funcionales, sirviendo de base técnica para desarrolladores, testers y partes interesadas.

### 1.2 Alcance del Sistema
SenseConvert es una herramienta de escritorio portable orientada a la productividad en la gestión de documentos. Su objetivo principal es permitir la conversión bidireccional entre formatos populares (PDF, Word, PowerPoint, imágenes) y proveer herramientas avanzadas de edición y protección PDF (fusión, división, compresión, firmas visuales, marcas de agua, etc.). El sistema está diseñado para ejecutarse 100% de manera local en sistemas Windows 10/11 sin dependencias externas pesadas ni conexión a servidores remotos para la conversión de datos.

### 1.3 Glosario de Términos
* **OCR (Optical Character Recognition):** Reconocimiento óptico de caracteres; tecnología utilizada para convertir imágenes o PDFs escaneados en texto editable.
* **WinRT (Windows Runtime):** API moderna de Windows utilizada en este sistema para invocar el motor de OCR nativo a través de PowerShell.
* **DPI (Dots Per Inch):** Puntos por pulgada; medida de resolución para la conversión de páginas de documentos en archivos gráficos.
* **Firma Digital Visual:** Colocación de una firma gráfica o textual en un PDF mediante la selección manual de coordenadas en un visor interactivo.
* **AES-256:** Estándar de encriptación simétrica avanzado con llaves de 256 bits, utilizado para proteger documentos PDF con contraseña.
* **Autocrop:** Proceso que detecta y remueve los márgenes transparentes sobrantes de una imagen tras eliminar su fondo.

### 1.4 Referencias
* Estándar IEEE 830-1998 para la Especificación de Requisitos de Software.
* Documentación técnica del proyecto: [TECHNICAL.md](file:///c:/Users/calve/Documents/antigravity/valiant-borg/docs/TECHNICAL.md).

---

## 2. Descripción General

### 2.1 Perspectiva del Producto
SenseConvert v4.0 es una aplicación de escritorio auto-contenida (portable). No requiere un instalador `.msi` o `.exe` invasivo, y no almacena información de usuario ni de documentos en servidores externos (nube). Su ejecución se realiza dentro del entorno local del usuario actual de Windows.

### 2.2 Funciones del Sistema
El sistema proporciona tres grandes módulos accesibles desde una interfaz de pestañas:
1. **Conversor Universal:** Permite la carga de un archivo origen para transformarlo en diversos formatos de salida con opciones avanzadas de reconocimiento y fidelidad.
2. **Herramientas de PDF:** Suite completa de manipulación que abarca combinar, dividir, comprimir, rotar, proteger/desproteger, inyectar marcas de agua, paginar, eliminar páginas y firmar visualmente.
3. **Visor de Documentos Integrado:** Herramienta interactiva para previsualizar PDFs, imágenes y archivos de texto directamente dentro de la aplicación con soporte para zoom y búsqueda en tiempo real.

### 2.3 Características de los Usuarios
* **Usuario de Oficina / Común:** Requiere una interfaz intuitiva con flujos sencillos ("cargar archivo -> elegir conversión -> descargar resultado") para procesar documentos cotidianos sin preocuparse por configuraciones técnicas.
* **Usuario Técnico / Administrador:** Requiere conocer las capacidades de automatización del ejecutable portable y el comportamiento de las APIs locales para su despliegue en entornos corporativos.

### 2.4 Restricciones de Diseño e Implementación
* **Sistema Operativo:** Restringido exclusivamente a Windows 10 y Windows 11 debido al uso del motor de OCR nativo (`Windows.Media.Ocr`).
* **Lenguaje y Framework:** Python 3.10+ utilizando `customtkinter` para la interfaz gráfica.
* **Portabilidad:** La compilación debe agrupar todas las dependencias en un ejecutable único (`dist/SenseConvert.exe`) firmado digitalmente con un certificado de confianza del usuario para evitar bloqueos por Windows SmartScreen.
* **Dependencias de Terceros:** Sin dependencias externas nativas pesadas de OCR (como Tesseract).

---

## 3. Requisitos Específicos

### 3.1 Requisitos Funcionales

#### Módulo 1: Conversión Universal
* **RF-01: Selección Inteligente de Formato de Entrada**
  * *Descripción:* El sistema debe detectar automáticamente el formato de entrada del archivo cargado (`.pdf`, `.docx`, `.pptx`, `.jpg`, `.png`, `.webp`, `.bmp`, `.tiff`) y habilitar dinámicamente las opciones de conversión correspondientes en la interfaz de usuario.
* **RF-02: Conversión PDF a Word (Modos de Extracción)**
  * *Descripción:* El usuario debe poder seleccionar entre tres métodos de conversión:
    1. *Layout (Conservar Diseño):* Reconstrucción estructural mediante análisis de posición de tablas y texto usando `pdf2docx`.
    2. *Sólo Texto (OCR):* Extracción directa de texto mediante el motor OCR.
    3. *Diseño Inteligente (Híbrido):* Separación adaptativa que preserva texto vectorial nativo de manera limpia y pasa bloques de imagen por el motor de OCR para decidir si incorporarlos como texto o imágenes proporcionales.
* **RF-03: Conversión PDF a PowerPoint (Fidelidad Gráfica)**
  * *Descripción:* El sistema debe convertir un PDF a PowerPoint renderizando cada página como una diapositiva de alta resolución (configurable en DPI), asegurando el 100% de coincidencia visual.
* **RF-04: Conversión de Documentos Office a PDF**
  * *Descripción:* El sistema debe permitir convertir archivos Word (`.docx`) y PowerPoint (`.pptx`) a formato PDF, manteniendo las fuentes y el texto legible (vectorial).
* **RF-05: Conversión e Integración de Imágenes**
  * *Descripción:* El sistema debe permitir convertir archivos de imagen individuales o múltiples a documentos PDF, Word o PowerPoint aplicando OCR nativo para digitalizar el texto contenido en la imagen.

#### Módulo 2: Herramientas de PDF (Suite ILovePDF)
* **RF-06: Combinación de Documentos (Merge)**
  * *Descripción:* El sistema debe permitir cargar múltiples archivos PDF, reordenarlos en una lista visual y unirlos en un único archivo PDF final manteniendo el orden establecido.
* **RF-07: División de Documentos (Split)**
  * *Descripción:* El sistema debe permitir dos modalidades de división:
    1. *Dividir en páginas individuales:* Generar un archivo PDF por cada página del archivo origen.
    2. *Extraer por rangos:* Permitir al usuario introducir un formato de texto (ej. `1-3, 5, 8-10`) para generar un único archivo con las páginas indicadas.
* **RF-08: Compresión de PDFs**
  * *Descripción:* El sistema debe optimizar el espacio de un archivo PDF eliminando elementos redundantes en el flujo y aplicando compresión de deflación.
* **RF-09: Rotación de Páginas**
  * *Descripción:* El sistema debe permitir rotar las páginas de un archivo PDF seleccionado en ángulos físicos de 90, 180 o 270 grados.
* **RF-10: Cifrado y Descifrado (Seguridad)**
  * *Descripción:* El sistema debe permitir aplicar contraseñas de apertura y edición bajo cifrado AES-256 a un PDF, así como desencriptar un archivo protegido si se provee la contraseña correcta.
* **RF-11: Marca de Agua y Paginación**
  * *Descripción:* El sistema debe permitir insertar un texto como marca de agua semitransparente centrada en cada página del PDF, y enumerar dinámicamente las páginas del documento con un formato configurable en posiciones clave (superior/inferior, izquierda/centro/derecha).
* **RF-12: Colocador Visual de Firmas Autógrafas**
  * *Descripción:* El sistema debe desplegar una ventana secundaria interactiva con el visor del PDF para que el usuario pueda:
    1. Arrastrar y soltar la firma en coordenadas exactas.
    2. Ajustar la escala de la firma mediante un control deslizante.
    3. Cargar la firma desde un archivo de imagen o escribir el nombre para generar una firma textual con caligrafía simulada (en tinta azul clásica).
* **RF-13: PowerPoint a Web interactivo**
  * *Descripción:* El sistema debe transformar diapositivas `.pptx` en una estructura de página web (`HTML/CSS/JS`) responsiva que simule un reproductor de diapositivas interactivo con paleta oscura, compatible con pantallas táctiles, teclado y controles de navegación.
* **RF-14: Eliminación de Fondo de Imágenes**
  * *Descripción:* El sistema debe detectar automáticamente el color predominante del fondo de una imagen, transparentarlo basándose en un umbral de tolerancia y recortar los márgenes sobrantes (autocrop) para producir un archivo PNG transparente.

#### Módulo 3: Visor de Documentos Integrado
* **RF-15: Visor de PDF con Búsqueda en Tiempo Real**
  * *Descripción:* El visor integrado debe renderizar las páginas del PDF interactivamente, permitir hacer Zoom (acercar/alejar) y buscar palabras clave dentro del texto de la página, resaltando las coincidencias de color amarillo en tiempo real.

---

### 3.2 Requisitos No Funcionales

* **RNF-01: Portabilidad (Ejecutable Portable)**
  * *El ejecutable final compilado debe constar de un único archivo (`SenseConvert.exe`) que no requiere instalación previa ni dependencias externas de tiempo de ejecución (runtime).*
* **RNF-02: Confidencialidad y Seguridad Local**
  * *Ningún archivo o fragmento de datos procesado por la aplicación debe ser transmitido por red. Todo el procesamiento de datos, OCR y conversiones se realiza localmente en la máquina del usuario.*
* **RNF-03: Firma Digital Válida**
  * *El ejecutable debe estar firmado digitalmente con un certificado de Nothing Sense que sea importado automáticamente al almacén de entidades de raíz de confianza del usuario para evitar advertencias de Windows Defender / SmartScreen.*
* **RNF-04: Rendimiento y Eficiencia**
  * *La aplicación debe abrir en menos de 3 segundos en hardware estándar (8GB RAM, procesador i5 de 8va generación o superior). La carga y renderizado de páginas PDF individuales en el visor debe tomar menos de 500 ms.*
* **RNF-05: Estética y Diseño de Interfaz**
  * *La interfaz gráfica debe utilizar una paleta de colores oscura, coherente con la identidad de Nothing Sense (fondo oscuro `#0a0a18`, detalles verde menta `#00d4aa`, etc.), manteniendo esquinas redondeadas y controles interactivos premium.*
* **RNF-06: Robustez y Tolerancia a Fallos**
  * *El sistema debe sanitizar las entradas de texto antes de procesarlas (evitando caracteres de control incompatibles con esquemas XML). Si un proceso de conversión falla, debe capturar la excepción y mostrar un cuadro de diálogo informativo y amigable al usuario en lugar de colapsar la aplicación.*
* **RNF-07: Soporte de Idioma del OCR**
  * *El motor de OCR nativo debe admitir múltiples idiomas (español, inglés, francés, alemán, portugués, italiano) basándose en los paquetes de idioma instalados en el sistema Windows del usuario.*
* **RNF-08: Gestión de Memoria**
  * *Los recursos gráficos pesados (como imágenes PIL generadas para el visor de páginas PDF o firmas) deben liberarse de la memoria tan pronto como se cierre el visor o se complete la operación, evitando fugas de memoria durante ejecuciones prolongadas.*

---

## 4. Interfaces del Sistema

### 4.1 Interfaz de Usuario (GUI)
* Construida con la biblioteca CustomTkinter. Estructura organizada en pestañas ("Conversor" y "Herramientas PDF") con paneles desplegables reactivos.
* Visor de PDF basado en un Lienzo de Tkinter (`tk.Canvas`) para el trazado de imágenes de páginas y la interactividad en la colocación de firmas.

### 4.2 Interfaz de Software (OS & WinRT APIs)
* **Windows Runtime (WinRT):** Invocado a través de subprocesos de PowerShell (`powershell.exe -ExecutionPolicy Bypass`) para interactuar de forma segura con la API `Windows.Media.Ocr.OcrEngine` del sistema operativo Windows 10/11.
* **Bibliotecas Embebidas:** `PyMuPDF` (manipulación de PDF), `pdf2docx` (maquetación y conversión de PDF a Word), `python-docx` y `python-pptx` (generación estructurada de archivos Office), y `Pillow` (procesamiento gráfico).

### 4.3 Interfaz de Comunicaciones
* La aplicación no posee interfaz de comunicaciones de red ni requiere conexión a Internet para ninguna de sus funciones (arquitectura Offline-First).
