# Modelo Conceptual y Diagrama Entidad-Relación (EDR)
## Proyecto: SenseConvert v4.0

Dado que **SenseConvert v4.0** es una herramienta de escritorio portable que opera directamente sobre el sistema de archivos local (arquitectura sin servidor y sin base de datos relacional persistente), este documento define el **modelo conceptual de datos e información** que la aplicación gestiona en memoria y a nivel lógico durante el procesamiento de conversiones, firmas y manipulación de archivos.

---

## 1. Diagrama Entidad-Relación (Mermaid)

El siguiente diagrama detalla cómo interactúan las entidades lógicas dentro del motor de conversión, firma y visor de la aplicación:

```mermaid
erDiagram
    USUARIO ||--o{ TAREA_DE_PROCESAMIENTO : "ejecuta"
    TAREA_DE_PROCESAMIENTO }|--|| DOCUMENTO : "lee_origen"
    TAREA_DE_PROCESAMIENTO ||--o{ DOCUMENTO : "genera_destino"
    DOCUMENTO ||--o{ PAGINA : "contiene"
    PAGINA ||--o{ PAGINA_FIRMADA : "es_firmada"
    FIRMA ||--o{ PAGINA_FIRMADA : "se_aplica"
    TAREA_DE_PROCESAMIENTO ||--o{ FIRMA : "utiliza"

    USUARIO {
        string id_usuario PK "Nombre del usuario del sistema local"
        string directorio_trabajo "Directorio de trabajo activo"
        string idioma_sistema "Idioma configurado en Windows (es, en, etc)"
    }

    DOCUMENTO {
        string id_documento PK "Hash único basado en la ruta absoluta"
        string ruta_completa "Ruta absoluta en el disco local"
        string extension "Extensión del archivo (.pdf, .docx, .pptx, etc)"
        int tamano_bytes "Tamaño en bytes del archivo"
        datetime fecha_modificacion "Fecha y hora de la última modificación"
    }

    PAGINA {
        string id_pagina PK "Clave compuesta (id_documento + numero_pagina)"
        string id_documento FK "ID del documento propietario"
        int numero_pagina "Índice secuencial de página (1-based)"
        float ancho "Ancho de la página en puntos/píxeles"
        float alto "Alto de la página en puntos/píxeles"
        string texto_extraido "Texto recuperado de forma vectorial o por OCR"
    }

    FIRMA {
        string id_firma PK "UUID identificador de la firma"
        string tipo "Tipo de firma (imagen | texto)"
        string contenido "Ruta de la imagen de firma o texto manuscrito"
        string color "Código hex del color de firma escrita"
        string tipografia "Fuente tipográfica utilizada para simular firma"
    }

    PAGINA_FIRMADA {
        string id_pagina_firmada PK "UUID de la instancia de colocación"
        string id_pagina FK "Página del PDF destino"
        string id_firma FK "Firma aplicada"
        float coord_x "Posición horizontal relativa en el lienzo"
        float coord_y "Posición vertical relativa en el lienzo"
        float escala "Factor de escala/ancho de la firma"
    }

    TAREA_DE_PROCESAMIENTO {
        string id_tarea PK "UUID identificador de la tarea"
        string id_usuario FK "Usuario que ejecuta la tarea"
        string tipo_operacion "Tipo de acción (conversión, fusión, cifrado, etc)"
        string parametros "Diccionario JSON con los parámetros de la operación"
        string estado "Estado de la ejecución (pendiente | procesando | completada | error)"
        datetime fecha_inicio "Estampa de tiempo de inicio"
        datetime fecha_fin "Estampa de tiempo de finalización"
    }
```

---

## 2. Diccionario de Datos Conceptual

A continuación se detallan las entidades lógicas con sus tipos de datos, propósitos y validaciones del negocio:

### 2.1 Entidad: `USUARIO`
Representa al usuario local de Windows que ejecuta la aplicación.
* **id_usuario (PK):** Cadena de texto (ej. `calve`). Nombre de usuario en Windows recuperado dinámicamente mediante variables de entorno del sistema (`os.getlogin()`).
* **directorio_trabajo:** Cadena de texto. Ruta del directorio actual donde el usuario selecciona o guarda los archivos (gestionado mediante `filedialog`).
* **idioma_sistema:** Cadena de texto de longitud 2 (ej. `es`, `en`). Determina el idioma por defecto para la interfaz y para el motor de OCR.

### 2.2 Entidad: `DOCUMENTO`
Representa cualquier archivo cargado o generado por la aplicación.
* **id_documento (PK):** Cadena de texto. Hash SHA-256 o ruta absoluta del archivo que garantiza una identificación única de los recursos abiertos en la sesión de la GUI.
* **ruta_completa:** Cadena de texto. Ruta del archivo en el sistema operativo local.
* **extension:** Cadena de texto (ej. `.pdf`, `.docx`, `.pptx`). Extensión utilizada para clasificar el tipo de archivo e instanciar el motor de procesamiento correspondiente.
* **tamano_bytes:** Entero. Peso físico del archivo para validaciones y reportes en la GUI.
* **fecha_modificacion:** Marca de tiempo (datetime). Fecha de la última edición del documento.

### 2.3 Entidad: `PAGINA`
Unidad fundamental de representación para los documentos paginados (PDF, PPTX) o archivos individuales de imagen interpretados como páginas.
* **id_pagina (PK):** Cadena de texto. Clave única generada a partir de `id_documento` y `numero_pagina`.
* **id_documento (FK):** Cadena de texto. Identificador del documento al que pertenece la página.
* **numero_pagina:** Entero. Posición secuencial física de la página comenzando en 1.
* **ancho:** Flotante. Medida física utilizada por PyMuPDF o Pillow para el redimensionado proporcional en la pantalla de la GUI.
* **alto:** Flotante. Medida de altura física para cálculos de maquetación.
* **texto_extraido:** Cadena de texto largo (clob/text). Contenido textual recuperado para búsqueda interactiva o generación de archivos Word/PowerPoint.

### 2.4 Entidad: `FIRMA`
Modelo que almacena los parámetros de firma del usuario antes de ser estampados en el PDF.
* **id_firma (PK):** Cadena de texto (UUID). Identificador único de la firma en la sesión de firma.
* **tipo:** Cadena de texto (`imagen` o `texto`). Identifica si se utiliza un archivo PNG con canal alfa o una firma autógrafa simulada a partir de texto.
* **contenido:** Cadena de texto. Si el tipo es `imagen`, contiene la ruta local del archivo gráfico. Si es `texto`, contiene el texto que se renderizará como firma.
* **color:** Cadena de texto (ej. `#0c2461`). Color RGB/Hexagonal en tinta azul tradicional para renderizar firmas de texto.
* **tipografia:** Cadena de texto. Tipografía instalada en Windows (ej. `Segoe Script`, `Lucida Handwriting`) empleada para dar el efecto manuscrito.

### 2.5 Entidad: `PAGINA_FIRMADA`
Clase asociativa que guarda las coordenadas y transformaciones físicas de una firma aplicada a una página de un documento PDF.
* **id_pagina_firmada (PK):** Cadena de texto (UUID).
* **id_pagina (FK):** Cadena de texto. Identificador de la página del PDF sobre la cual se estampará la firma.
* **id_firma (FK):** Cadena de texto. Identificador de la firma cargada o creada.
* **coord_x:** Flotante. Coordenada horizontal (medida relativa del canvas de 0 a 100%) para la colocación proporcional exacta de la esquina superior izquierda de la firma.
* **coord_y:** Flotante. Coordenada vertical relativa en el lienzo.
* **escala:** Flotante. Ancho proporcional de la firma en puntos (ej. `120.0` puntos) ajustado en la interfaz.

### 2.6 Entidad: `TAREA_DE_PROCESAMIENTO`
Registra la ejecución asíncrona de las tareas pesadas (conversión, cifrado, unión, etc.) en hilos paralelos (`threading.Thread`) para no bloquear la interfaz gráfica.
* **id_tarea (PK):** Cadena de texto (UUID). Identificador único de la tarea.
* **id_usuario (FK):** Cadena de texto. Usuario que la ejecuta.
* **tipo_operacion:** Cadena de texto (ej. `pdf_to_docx`, `merge_pdfs`, `remove_background`).
* **parametros:** Cadena de texto formateada en JSON. Parámetros de la ejecución (idioma, rango de páginas, contraseñas, etc.).
* **estado:** Cadena de texto (`pendiente`, `procesando`, `completada`, `error`).
* **fecha_inicio:** Marca de tiempo. Hora de envío de la tarea.
* **fecha_fin:** Marca de tiempo. Hora de finalización o fallo de la tarea.

---

## 3. Reglas de Negocio y Relaciones Conceptualizadas

1. **Gestión de Entradas y Salidas:**
   * Una `TAREA_DE_PROCESAMIENTO` lee exactamente un `DOCUMENTO` de entrada para la mayoría de operaciones de conversión, pero lee de 1 a N documentos para el caso de `merge_pdfs` (fusión).
   * Genera de 1 a N documentos de salida (1 archivo convertido típicamente, o N imágenes separadas/páginas individuales en caso de conversión PDF a Imagen o división de PDF).

2. **Propiedad y Cardinalidad de Páginas:**
   * Un `DOCUMENTO` tiene al menos 1 `PAGINA`. Un documento de imagen posee exactamente 1 página, mientras que archivos PDF, PPTX y DOCX pueden poseer múltiples páginas.
   * La eliminación de páginas de un documento actualiza secuencialmente los índices (`numero_pagina`) de las páginas restantes en la interfaz de la tarea.

3. **Colocación y Ciclo de Firma:**
   * Una `FIRMA` puede aplicarse a una o más páginas de un documento de destino a través de `PAGINA_FIRMADA`.
   * Los valores de `coord_x` y `coord_y` calculados en el Canvas Tkinter se normalizan respecto al tamaño de visualización en la ventana (`SignatureWindow`) y se transforman de vuelta a puntos del PDF físico (`fitz.Rect`) usando la proporción real de la página para la inyección física del PNG.
