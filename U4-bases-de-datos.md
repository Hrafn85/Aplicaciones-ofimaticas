# Unidad 4 — Bases de datos ofimáticas (Access)

[← Volver al índice](README.md)

**Base de datos**: conjunto de datos almacenados y clasificados con un orden para encontrarlos fácilmente mediante **consultas**. Sirve para almacenar, catalogar y consultar información, y es **independiente** del programa que la maneja.

## Esquema

```mermaid
mindmap
  root((U4 Access))
    Conceptos
      Tabla
      Registro fila
      Campo columna
      BD relacional
    SGBD
      Nivel externo
      Nivel conceptual
      Nivel interno
    Objetos
      Tablas
      Consultas
      Formularios
      Informes
      Macros y código
    Campos
      Tipos de datos
      Propiedades
      Máscara de entrada
    Claves
      Principal
      Foránea
    Relaciones
      1 a 1
      1 a varios
      Varios a varios
```

---

## 4.1 Bases de datos relacionales

Formadas por **tablas** relacionadas entre sí mediante **campos compartidos** (desde los años 70).

```mermaid
flowchart LR
  BD[Base de datos] --> T[Tablas] --> R[Registros<br/>= filas<br/>= cada objeto] --> C[Campos<br/>= columnas<br/>= atributos]
```

| Elemento | Definición |
|---|---|
| **Tabla** | Grupo de datos con características comunes. Una BD tiene una o más |
| **Registro** | Unidad elemental de la tabla (una fila). Tiene uno o más campos |
| **Campo** | Unidad elemental del registro (una columna) |

### Sistema Gestor de Bases de Datos (SGBD)

Software que administra los datos de una BD. Permite:

1. **Diseñar** la BD (crear estructuras).
2. **Manipular** datos: insertar, modificar, borrar.
3. **Administrar** el acceso: usuarios, seguridad, importar/exportar.

| Nivel | Quién / qué |
|---|---|
| **Externo (usuario)** | Cómo se muestra la información (ej. resultado de una consulta) |
| **Conceptual (diseño)** | Manipular las estructuras de la BD |
| **Interno (físico)** | Administrador: ficheros físicos y configuración del sistema |

## 4.1.1–4.1.2 Entorno y objetos de Access

### Objetos (pestaña **Crear**)

| Objeto | Para qué |
|---|---|
| **Tablas** | Contienen los datos estructurados (lo básico de la BD) |
| **Consultas** | Extraer, ordenar, filtrar, modificar y calcular datos de tablas relacionadas |
| **Formularios** | Introducir, modificar o ver registros de forma más cómoda |
| **Informes** | Mostrar datos para **imprimir** (no se editan registros) |
| **Macros y código** | Automatizar tareas; el código son módulos en **VBA** |

### Interfaz

- **Barra de título**: nombre de la BD, acceso rápido (izq.), minimizar/restaurar/cerrar (dcha.).
- **Cinta de opciones** — pestañas:
  - **Archivo**: configuración.
  - **Inicio**: edición, filtros, registros, formato de texto.
  - **Crear**: tablas, consultas, formularios, informes…
  - **Datos externos**: importar y exportar.
  - **Herramientas de base de datos**: macros, análisis, **relaciones**.
  - **Ayuda**.
  - **Fichas contextuales**: aparecen según lo que estés haciendo (ej. *Campos de tabla*).
- **Zona de trabajo**: panel de navegación + objetos abiertos.
- **Barra de estado y vistas**: *Vista Diseño*, *Vista Hoja de datos*…

### Nombres de campo

- Hasta **64 caracteres** (letras, números, espacios, especiales).
- **Prohibido**: punto `.`, exclamación `!`, corchetes `[ ]` y **empezar por espacio**.

## 4.1.3 Tipos de datos

| Tipo | Uso |
|---|---|
| **Texto corto** (predeterminado) | Texto y números sin cálculo. Máx. **255** caracteres |
| **Texto largo** | Comentarios y observaciones |
| **Número** | Datos para operar. Tamaño por defecto: *Entero largo* |
| **Fecha/Hora** | Fechas y horas |
| **Moneda** | Valores monetarios |
| **Autonumeración** | Número automático secuencial o aleatorio por registro |
| **Sí/No** | Sí/No, Verdadero/Falso, Activado/Desactivado |
| **Objeto OLE** | Objetos incrustados o vinculados (ej. un gráfico) |
| **Hipervínculo** | Enlace a web, archivo o email |
| **Datos adjuntos** | Archivos en su formato original (más flexible que OLE) |
| **Calculado** | Resultado de operar con otros campos |
| **Asistente para búsquedas** | Elegir valores de otra tabla o de una lista |

## 4.1.4 Claves

| Clave | Características |
|---|---|
| **Principal (primaria)** | Identifica cada registro de forma **única**. **No se repite** y **no puede estar vacía** |
| **Foránea (externa)** | Referencia a la clave principal **de otra tabla**. Sirve para relacionar. **Puede repetirse** |

Asignar clave principal (Vista Diseño): **clic derecho** sobre el campo → Clave principal, o pestaña **Diseño → Clave principal**.

## 4.1.5 Máscara de entrada

Obliga a que los datos se escriban con un **formato concreto**. Se usa en campos Texto, Número, Moneda y Fecha/Hora.

| Carácter | Significado |
|---|---|
| `0` | Dígito **obligatorio** (0-9) |
| `9` | Dígito **opcional** |
| `#` | Dígito, espacio, + o − (opcional) |
| `L` | Letra **obligatoria** |
| `?` | Letra **opcional** |
| `A` | Letra o dígito **obligatorio** |
| `a` | Letra o dígito **opcional** |
| `&` | Cualquier carácter o espacio **obligatorio** |
| `C` | Cualquier carácter o espacio **opcional** |
| `. , : ; - /` | Separadores (decimales, miles, fecha, hora) |
| `>` | Lo que sigue en **mayúsculas** |
| `<` | Lo que sigue en **minúsculas** |
| `!` | Rellena de izquierda a derecha |
| `\` | El siguiente carácter se muestra literal |
| `""` | El texto entre comillas se muestra literal |

**Truco:** mayúscula = **obligatorio**, minúscula/otro = **opcional** (0/9, L/?, A/a, &/C).

Ejemplo DNI: `00000000>L` → 8 dígitos obligatorios + letra en mayúscula.

**Asistente:** Vista Diseño → campo → *Propiedades del campo* → *Máscara de entrada* → botón **Generador (…)** → elegir → **Probar** → Siguiente → cómo guardar → Finalizar.

## 4.2 Creación y manejo

### Crear una base de datos

```mermaid
flowchart LR
  A[Archivo → Nuevo] --> B[Base de datos en blanco<br/>o plantilla] --> C[Nombre y ubicación] --> D[Crear] --> E[Habilitar contenido<br/>si aparece la barra amarilla]
```

Se crea con una tabla vacía **Tabla1** abierta en Vista Hoja de datos.

### Importar desde Excel
Columnas con **encabezado** y tipo de datos coherente → **Datos externos → Excel** → marcar *«La primera fila contiene encabezados»* → Siguiente → Finalizar.

### Dos formas de crear tablas (Crear → Tablas)

| | **Vista Hoja de datos** (botón *Tabla*) | **Vista Diseño** (botón *Diseño de tabla*) |
|---|---|---|
| Cómo | Escribes datos y Access crea la estructura | Defines primero los campos |
| Nombres de campo | Automáticos (*Campo1, Campo2…*); doble clic en la cabecera para renombrar | Los escribes en *Nombre del campo* |
| Tipo de datos | Access lo deduce | Lo eliges en *Tipo de datos* |
| Extra | Campos desde *Agregar y eliminar* / *Más campos*; mover columnas arrastrando | Columna *Descripción* (sale en la barra de estado) |

### Propiedades de campo más usadas (solo todas en Vista Diseño)

| Propiedad | Qué hace |
|---|---|
| **Tamaño del campo** | Texto: máx. caracteres (hasta 255). Número: tipo (entero largo, doble…). Usar el mínimo necesario |
| **Formato** | Cómo se **muestra** (no cambia el dato guardado) |
| **Máscara de entrada** | Patrón obligatorio de escritura |
| **Valor predeterminado** | Valor automático en cada registro nuevo (ej. `Fecha()`) |
| **Requerido** | «Sí» → no deja guardar el registro sin ese dato |

## 4.2.5 Relaciones entre tablas

Se crean en **Herramientas de base de datos → Relaciones**.

| Tipo | Ejemplo | Cómo se implementa |
|---|---|---|
| **Uno a varios** (la más común) | Un cliente → muchos pedidos | La clave principal del lado «uno» se añade como **clave foránea** en el lado «varios» (Pedidos.IdCliente) |
| **Varios a varios** | Pedidos ↔ Productos | **Tabla de unión** (Detalles de pedido) con las claves de ambas → se divide en **dos relaciones uno a varios** |
| **Uno a uno** (poco común) | Dividir una tabla grande o aislar datos por seguridad | Ambas tablas comparten un campo común |

```mermaid
erDiagram
  CLIENTES ||--o{ PEDIDOS : realiza
  PEDIDOS ||--|{ DETALLES_PEDIDO : contiene
  PRODUCTOS ||--o{ DETALLES_PEDIDO : aparece_en
```

## 4.3 Inserción de datos

Se hace en **Vista Hoja de datos**. Antes hay que dar de alta los registros relacionados (para un alquiler, primero el coche y el cliente).

**Problemas típicos:**
- *«Se necesita un registro en la tabla relacionada»* → falta dar de alta el registro en la otra tabla.
- **Autonumeración** que no empieza en 1 o salta números → se han borrado registros. No afecta al funcionamiento. Para arreglarlo: si tiene relación, quitar relación → quitar clave → borrar campo → crearlo de nuevo → poner clave → rehacer relación. Si no tiene relación, basta con borrar y recrear el campo.

## 4.4 Consultas

**Consulta**: selección de datos de una o varias tablas.

**Tres partes:** 1) **campos** a consultar · 2) **tablas** donde están · 3) **condiciones** (criterios).

**Formas de crearla (Crear → Consultas):** *Asistente para consultas* o *Diseño de consulta*.

| Acción | Qué hace |
|---|---|
| **Seleccionar** | La más común; muestra los datos que cumplen requisitos (se recalcula cada vez) |
| **Crear tabla** | Crea una tabla nueva con el resultado |
| **Anexar** | Añade el resultado a una tabla existente |
| **Actualizar** / **Eliminar** | Modifica / borra los registros resultantes |
| **General** | Referencias cruzadas |

| Tipo (asistente) | Qué hace |
|---|---|
| **Sencilla** | Extrae datos, filtra, totaliza o crea campos calculados |
| **Referencias cruzadas** | Sumas, promedios… agrupados en tabla de **doble entrada** |
| **Buscar duplicados** | Registros con valores repetidos |
| **Buscar no coincidentes** | Registros de una tabla **sin** correspondencia en otra |

## 4.5 Formularios

Ver y modificar registros de forma más **cómoda y estética** que la hoja de datos. **Crear → Formularios**:

- **Formulario** (automático, en columnas) · **Diseño de formulario** (manual) · **Formulario en blanco** · **Asistente** · **Navegación** · **Más formularios**.

**Asistente:** elegir campos → formato → nombre. Con campos de varias tablas permite agrupar o crear un **subformulario**.

## 4.6 Informes y etiquetas

Muestran datos **para imprimir**; **no** permiten modificar registros. **Crear → Informes**:

- **Informe** (automático) · **Diseño de informe** · **Informe en blanco** · **Asistente para informes** · **Etiquetas** (postales).
- Formato: en columnas, tabular o justificado; orientación de página.
- En Vista Diseño se pueden cambiar fuentes, colores y posición de controles. Los nombres se cambian en las **etiquetas**, **nunca en los campos** (deben coincidir con la tabla).

## 4.7 Macros

Automatizan tareas y añaden funciones a formularios, informes y controles (ej. evento **OnClick** de un botón). Son un lenguaje de programación simplificado: se eligen **acciones** de una lista. **Crear → Macros y código → Macro** → *Generador de macros*.

## Formularios vs. informes vs. consultas

| | Consulta | Formulario | Informe |
|---|---|---|---|
| Objetivo | Extraer/filtrar datos | Introducir/editar datos | Presentar/imprimir |
| ¿Modifica datos? | Algunas (acción) | Sí | No |
