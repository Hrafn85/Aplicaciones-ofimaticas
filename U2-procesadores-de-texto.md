# Unidad 2 — Documentos y plantillas con procesadores de texto (Word)

[← Volver al índice](README.md)

**Procesador de textos**: aplicación para crear y modificar documentos (informes, memorias…) de forma intuitiva, sin grandes conocimientos de informática. Se usa casi como una máquina de escribir.

## Esquema

```mermaid
mindmap
  root((U2 Word))
    Formatos
      DOCX DOC
      DOTX DOT
      DOCM
      XML
    Entorno
      Interfaz
      Modos de vista
    Formato
      Carácter
      Párrafo
      Página
      Bordes fondos marcas de agua
      Secciones
    Inserción
      Listas
      Símbolos
      Tablas
      Encabezado y pie
      Tabulaciones
      Imágenes
      Ecuaciones
      Estilos
    Herramientas
      Autocorrección
      Ortografía y gramática
    Trabajo en equipo
      Control de cambios
      Protección
      Exportación
    Productividad
      Plantillas
      Macros
```

---

## 2.1 Tipos de documentos en Word

| Extensión | Qué es | Notas |
|---|---|---|
| **.docx** | Documento por defecto | Basado en XML |
| **.doc** | Documento antiguo | Word 97–2003 (Win) / 98–2004 (Mac) |
| **.dotx** | **Plantilla** | XML, para iniciar documentos nuevos |
| **.dot** | Plantilla antigua | Word 97–2003 |
| **.docm** | Documento **con macros** | XML + macros VBA |

**Regla para recordarlo:** `x` = XML moderno · `t` = plan**t**illa · `m` = **m**acros.

### 2.1.1 Formato XML

Office genera archivos XML. XML facilita **definir, transmitir, validar e interpretar** datos entre aplicaciones y bases de datos.

## 2.2 Elementos del entorno

1. **Barra de acceso rápido** — Abrir, Deshacer…
2. **Barra de título** — nombre del documento y versión/compatibilidad.
3. **Fichas** — pestañas de herramientas.
4. **Grupos** — secciones dentro de cada ficha.
5. **Botones de ventana** — minimizar, maximizar, cerrar.
6. **Barras de desplazamiento** — vertical y horizontal.
7. **Zoom** — por defecto 100 %.
8. **Vista** — por defecto *Diseño de impresión*.
9. **Barra de estado** — páginas, palabras, idioma.

### 2.2.1 Modos de visualización (pestaña Vista o barra de estado)

| Vista | Para qué |
|---|---|
| **Diseño de impresión** | La mejor para trabajar: se ve como saldrá impreso |
| **Lectura (pantalla completa)** | Leer con todo el espacio de pantalla |
| **Diseño web** | Como página web, sin saltos ni encabezados. Útil para exportar a HTML/XHTML |
| **Esquema** | Ver la estructura de títulos; mover bloques arrastrando |
| **Borrador** | Solo texto, sin márgenes, encabezados ni gráficos |

## 2.3 Formato del documento

```mermaid
flowchart TB
  F[Formato] --> C[Carácter<br/>fuente, tamaño, estilo,<br/>color, resaltado]
  F --> P[Párrafo<br/>alineación, interlineado,<br/>sangría, espaciado]
  F --> G[Página<br/>tamaño, orientación,<br/>márgenes, columnas]
```

### 2.3.1 Formato de carácter

Dos formas de aplicarlo: **seleccionar texto ya escrito** y aplicar, o **activar el formato y escribir**.

- **Fuente** (tipo de letra instalado en el sistema).
- **Tamaño**.
- **Estilo**: normal, negrita, cursiva…
- **Color de fuente** y **color de resaltado** (como un subrayador).

### 2.3.2 Formato de párrafo

- **Alineación**: izquierda, centrada, derecha, **justificada** (alineada a ambos lados).
- **Interlineado**: espacio vertical entre líneas (sencillo, 1,5, doble).
- **Sangría**: distancia entre el margen y el párrafo.
- **Espaciado entre párrafos**: separa párrafos para leer mejor.

### 2.3.3 Formato de página

- **Tamaño**: DIN A4, A5 o personalizado.
- **Orientación**: vertical u horizontal.
- **Márgenes**: superior, inferior, izquierdo, derecho → definen el área imprimible.
- **Columnas**: líneas más cortas, más legibles.

### 2.3.4 Bordes, fondos y marcas de agua

Pestaña **Diseño → Fondo de página**.

### 2.3.5 Secciones

Dividen el documento para aplicar configuraciones de página distintas. Se crean con **saltos** (Insertar → Páginas / Disposición → Saltos); el salto puede ser **continuo** o de página.

### 2.3.6 Elementos básicos de un documento

| Elemento | Definición |
|---|---|
| **Carácter** | Unidad mínima: letra, número, símbolo o espacio |
| **Línea** | Caracteres de un extremo a otro de la página |
| **Párrafo** | Conjunto de líneas que termina al pulsar **Intro** |
| **Encabezado** | Parte superior, se repite (todas, pares, impares…) |
| **Pie de página** | Parte inferior, se repite |
| **Nota al pie** | Aclaración o cita con referencia en el texto |
| **Márgenes** | Espacio entre el borde del papel y el texto |

## 2.4 Elementos de inserción

| Elemento | Dónde | Lo esencial |
|---|---|---|
| **Listas** | Inicio → Párrafo | Numeradas (número automático) o con viñetas |
| **Símbolos especiales** | Insertar → Símbolo | Guion (sílabas, intervalos), raya (como paréntesis), **espacio de no separación** (no parte la línea), **salto de línea** (nueva línea sin nuevo párrafo) |
| **Tablas** | Insertar → Tabla | Filas × columnas; la intersección es la **celda** (unidad mínima). Pestañas contextuales *Diseño de tabla* y *Disposición* |
| **Encabezado y pie** | Insertar → Encabezado y pie | Ver grupos abajo |
| **Tabulaciones** | Inicio → Párrafo / regla | Alinear texto en columnas |
| **Imágenes** | Insertar → Imágenes | Copiar/pegar o desde archivo |
| **Ecuaciones** | Insertar → Ecuación | Fracciones, fórmulas… |
| **Estilos** | Inicio → Estilos | Ver abajo |

### Encabezado y pie de página — grupos de la pestaña

- **Encabezado y pie de página**: elegir diseño y **número de página**.
- **Insertar**: fecha y hora, información del documento (autor, nombre), *Elementos rápidos* (autotexto, campos), imágenes.
- **Navegación**: moverse entre encabezados y pies.
- **Opciones**: **primera página diferente**, **pares e impares diferentes**, mostrar texto del documento.
- **Posición**: márgenes del encabezado/pie respecto a la página.

### Tabulaciones

- Tipos: **izquierda** (por defecto), **centrada**, **derecha**, **decimal**, **barra**.
- Se elige el tipo en el selector a la izquierda de la regla y se hace clic en la regla.
- Mover: arrastrar. Quitar: arrastrar **fuera de la regla**.
- Son **por párrafo**: el siguiente párrafo hereda las del anterior.

### Estilos — ventajas

1. Identificar capítulos y secciones → **índices automáticos**.
2. Facilitar la exportación a HTML/XML.
3. Dar **homogeneidad** al documento.

### 2.4.9 Desplazamiento y selección con teclado

| Tecla | Desplaza | Con **Mayús** delante → selecciona |
|---|---|---|
| ← → | Un carácter | Un carácter |
| ↑ ↓ | Una línea | Una línea |
| Ctrl + ← → | Una palabra | Una palabra |
| Ctrl + ↑ ↓ | Un párrafo | Un párrafo |
| Inicio / Fin | Principio / final de línea | Hasta principio / final de línea |
| Ctrl + Inicio / Fin | Principio / final del documento | Hasta principio / final del documento |
| RePág / AvPág | Pantalla arriba / abajo | Pantalla arriba / abajo |
| Ctrl + RePág / AvPág | Página arriba / abajo | Página arriba / abajo |
| **Mayús + F5** | Último punto de edición (también al reabrir) | — |
| **F5** | Abre **Ir a** | — |

**Con ratón:** doble clic = palabra · clic en el margen izquierdo = línea · **triple clic = párrafo**.
**Panel de navegación:** ver títulos o miniaturas de páginas.

## 2.5 Herramientas de corrección

- **Autocorrección**: sustituye automáticamente errores según reglas. Se configura en **Archivo → Opciones → Revisión**.
- **Ortografía y gramática**: compara con un diccionario. Dos modos: **mientras escribes** (subraya) o **al terminar** (revisión completa).

## 2.6 Trabajo en equipo

### Control de cambios
**Revisar → Control de cambios**: registra cualquier cambio (texto, formato…). Se desactiva igual.

### Protección del documento

| Opción | Ruta |
|---|---|
| **Recomendado solo lectura** | Archivo → Guardar como → Herramientas → Opciones generales |
| **Contraseña** | Misma ruta |
| **Restringir edición** | Revisar → Proteger documento → *Restringir formato y edición* |

### Exportación
**Archivo → Guardar como** y elegir formato. Los más usados: **PDF** y **HTML**.

## 2.7 Productividad

- **Plantillas**: para documentos repetitivos (facturas, albaranes). **Archivo → Nuevo** → elegir plantilla.
- **Macros**: conjunto de operaciones grabadas que se ejecutan con una sola acción (botón en la barra de acceso rápido o combinación de teclas). Permiten hacer cosas que no están en las pestañas. **Vista → Macros**: grabar, ver, detener grabación.
