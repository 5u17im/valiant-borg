# Manual de Usuario: SenseConvert v4.0
## Tu Suite de Productividad y Conversión de Archivos

¡Bienvenido a **SenseConvert v4.0**! Una aplicación de escritorio portable para Windows diseñada por **Nothing Sense** que te permite convertir documentos entre múltiples formatos y manipular archivos PDF de forma rápida, segura y completamente local (sin enviar tus archivos a internet).

---

## 1. Introducción y Características
SenseConvert se ejecuta sin necesidad de un instalador. Simplemente copia el archivo `SenseConvert.exe` a tu computadora y ejecútalo con un doble clic. 

### ¿Qué puedes hacer con SenseConvert?
1. **Conversiones Universales:** Convierte entre PDF, Word (.docx), PowerPoint (.pptx) e imágenes (JPG, PNG, WEBP, etc.) en segundos.
2. **Suite PDF Completa:** Junta, divide, comprime, rota, protege con contraseña, numera páginas o agrega marcas de agua a tus PDFs.
3. **Visor de Documentos Integrado:** Abre archivos PDF, imágenes y texto plano directamente en la aplicación. Incluye zoom de alta definición y un buscador de texto en tiempo real con resaltado amarillo.
4. **Colocador de Firmas Visual (Estilo Acrobat):** Agrega tu firma en la página que elijas arrastrándola con el mouse y ajustando su tamaño mediante una barra deslizante interactiva. Puedes cargar una imagen de tu firma o escribir tu nombre para simular una firma escrita a mano (en tinta azul clásica).
5. **PowerPoint a Web:** Convierte tus presentaciones en una página web responsiva interactiva (HTML/CSS/JS) con un diseño oscuro premium.
6. **Eliminador de Fondos de Imágenes:** Quita el fondo de cualquier foto de forma automatizada y recorta los bordes transparentes sobrantes (autocrop) para crear una firma o logotipo PNG transparente.

---

## 2. Requisitos y Ejecución

* **Requisitos del Sistema:** Windows 10 o Windows 11.
* **Ubicación del Ejecutable:** El archivo final compilado se encuentra en la carpeta `dist/SenseConvert.exe` del proyecto.
* **Instalación:** No requiere instalación ni permisos de administrador especiales.
* **Privacidad Total:** Trabaja 100% sin conexión a Internet. Ninguno de tus archivos saldrá de tu computadora.

---

## 3. Guía Paso a Paso de Uso

La interfaz está dividida en dos pestañas principales en la parte superior: **Conversor** y **Herramientas PDF**.

---

### 3.1 Pestaña "Conversor"
Utilízala para cambiar el formato de un documento.

1. **Cargar el Archivo:** Haz clic en el botón de búsqueda superior para seleccionar tu archivo de entrada (PDF, Word, PowerPoint o Imagen).
2. **Formato de Salida:** En la parte derecha, selecciona el formato al que deseas convertir (las opciones se habilitan según tu archivo de entrada).
3. **Opciones Adicionales (para PDF a Word):**
   * *Conservar Diseño (Layout):* Reconstruye tablas, imágenes y la estructura visual original.
   * *Sólo Texto (OCR):* Extrae únicamente el texto plano del documento.
   * *Diseño Inteligente (Híbrido - Beta):* Conserva el texto nativo original y analiza las imágenes con OCR de manera inteligente para convertirlas a texto o dejarlas como imágenes proporcionales.
4. **Configurar el Idioma (OCR):** Si conviertes imágenes o PDFs escaneados a Word/PowerPoint, selecciona el idioma del documento en el menú desplegable para activar el motor de reconocimiento de texto de Windows.
5. **Convertir:** Haz clic en **"Convertir Archivo"**, selecciona el nombre del archivo resultante y espera a que la barra de progreso llegue al final.

---

### 3.2 Pestaña "Herramientas PDF"
Esta pestaña agrupa utilidades avanzadas de edición rápida.

#### 📂 Visor y Firma Digital (Visual)
1. Carga un archivo PDF.
2. Selecciona la herramienta **"Firmar PDF"**.
3. Haz clic en **"Abrir Visor de Firma"**. Se abrirá una ventana secundaria interactiva.
4. **Cargar o Crear Firma:**
   * *Cargar Imagen:* Selecciona un archivo de imagen (PNG o JPG) de tu firma.
   * *Firma de Texto:* Escribe tu nombre. El sistema generará una firma manuscrita simulada usando fuentes elegantes en tinta azul clásico.
5. **Ubicar la Firma:** Ve a la página deseada utilizando las flechas del visor. Haz clic en cualquier lugar de la página para colocar la firma. Puedes arrastrarla con el mouse para reubicarla.
6. **Ajustar Tamaño:** Utiliza el control deslizante (Slider) en la parte inferior para hacer la firma más grande o más pequeña en tiempo real.
7. **Aplicar:** Haz clic en **"Confirmar y Estampar"** para guardar la firma permanentemente en el PDF final.

#### 🔀 Combinar PDFs
1. Selecciona **"Combinar PDFs"** en el panel de herramientas.
2. Haz clic en **"Agregar PDFs"** para cargar múltiples archivos.
3. Utiliza la lista en pantalla para ver los archivos cargados. Puedes cambiar el orden en el que se fusionarán o remover archivos de la lista con los botones adyacentes.
4. Haz clic en **"Combinar y Guardar"** para generar el PDF unificado.

#### ✂️ Dividir PDF
1. Carga tu PDF.
2. Selecciona **"Dividir PDF"** en el panel.
3. Elige una modalidad:
   * *Dividir todas las páginas:* Creará archivos individuales por cada página.
   * *Extraer Rango:* Escribe las páginas deseadas (por ejemplo: `1-3, 5, 8-10` para extraer las páginas 1, 2, 3, 5, 8, 9 y 10 en un solo archivo).
4. Haz clic en el botón de acción para guardar el resultado.

#### 🤐 Comprimir PDF
1. Carga tu PDF pesado.
2. Selecciona **"Comprimir PDF"**.
3. Haz clic en **"Comprimir y Guardar"**. El motor reducirá el tamaño del archivo eliminando elementos duplicados y optimizando las imágenes internas.

#### 🔒 Proteger / Desproteger PDF
* **Proteger:** Carga tu PDF, selecciona la herramienta de protección, introduce una contraseña segura y haz clic en guardar. El archivo se guardará cifrado con tecnología militar AES-256. Nadie podrá abrirlo ni editarlo sin la contraseña.
* **Desproteger:** Carga un PDF que tenga contraseña, selecciona la herramienta de desprotección, introduce la contraseña correspondiente y haz clic en procesar para generar una copia libre de protección.

#### 🏷️ Marca de Agua e Inyección de Páginas
* **Marca de Agua:** Escribe el texto que deseas inyectar en diagonal en tus documentos. El sistema inyectará la marca de agua con la opacidad seleccionada en todas las páginas del PDF.
* **Numerar Páginas:** Selecciona la posición de la numeración (ej. Abajo Derecha, Arriba Centro) y personaliza el formato del texto (ej. `Pág. {n} de {total}`). Se estampará automáticamente la numeración progresiva.

---

### 3.3 Utilidades Especiales (Pestaña "Herramientas PDF")

#### 🌐 PowerPoint a Web (HTML/CSS/JS)
Permite empaquetar una presentación de PowerPoint (`.pptx`) en un formato web auto-contenido interactivo.
1. Carga tu presentación de PowerPoint.
2. Selecciona la herramienta **"PPTX a Web"** y haz clic en **"Exportar a Web"**.
3. El sistema creará una carpeta llamada `[nombre-archivo]_web/` con los archivos `index.html`, `style.css` y `script.js`.
4. Abre el archivo `index.html` en cualquier navegador web. Podrás navegar por las diapositivas de forma responsiva, usar pantalla completa y moverte mediante el teclado, botones visuales o gestos táctiles.

#### 🖼️ Remover Fondo de Imagen
Ideal para recortar logotipos o firmas escaneadas sobre papel blanco.
1. Carga una imagen (JPG o PNG) en la herramienta.
2. Selecciona **"Remover Fondo"**.
3. Ajusta la tolerancia de detección de fondo si es necesario. El sistema analiza automáticamente el color predominante de las esquinas y lo hace transparente.
4. El sistema recortará los bordes transparentes innecesarios (Autocrop) y guardará el resultado final en formato PNG de alta calidad.

---

## 4. Solución de Problemas Frecuentes (FAQ)

### ⚠️ Windows muestra una pantalla azul que dice: "Windows protegió su PC (SmartScreen)" al abrir la aplicación
* **Razón:** Windows protege el sistema contra archivos `.exe` nuevos o desconocidos descargados de internet.
* **Solución:** SenseConvert está firmado digitalmente con un certificado de Nothing Sense. Para ejecutarlo, haz clic en el enlace **"Más información"** en la advertencia de SmartScreen y luego presiona el botón **"Ejecutar de todas formas"**. Esto importará la firma a tu almacén personal y el aviso no volverá a aparecer.

### ⚠️ El texto no se reconoce correctamente en mis PDFs escaneados o imágenes
* **Razón:** El motor de OCR nativo de Windows requiere que el idioma correcto esté seleccionado y que el paquete de idioma correspondiente esté instalado en tu sistema Windows.
* **Solución:** Asegúrate de seleccionar el idioma correcto (Español, Inglés, etc.) en el selector de la interfaz. Si persiste, ve a la configuración de idioma de Windows e instala el paquete del idioma correspondiente.

### ⚠️ Mi antivirus detecta el archivo `.exe` como una amenaza (falso positivo)
* **Razón:** Las herramientas como PyInstaller (que empaquetan scripts de Python en archivos ejecutables independientes) a veces son catalogadas erróneamente como virus heurísticos por algunos antivirus estrictos debido a su empaquetado interno.
* **Solución:** SenseConvert es 100% de código abierto, local y seguro. Puedes agregar el archivo a la lista de exclusiones de tu antivirus con total tranquilidad.
