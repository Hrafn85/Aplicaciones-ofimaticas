# Unidad 3 — Documentos y plantillas con hojas de cálculo (Excel)

[← Volver al índice](README.md)

Una hoja de cálculo representa cualquier información numérica o de texto **estructurada**. Cuando los datos son complejos y tienen muchas relaciones entre sí, se queda corta → mejor una **base de datos** (U4).

## Esquema

```mermaid
mindmap
  root((U3 Excel))
    Formatos
      XLSX XLSM
      XLTX XLTM
      XLAM XLSB
      Open XML
    Entorno
      Libro hojas filas columnas celdas
      Vistas
    Formato
      Carácter
      Alineación
      Temas y estilos
      Bordes
      Formato de datos
    Inserción
      Filas y columnas
      Imágenes
      Gráficos
    Datos
      Ordenar
      Filtrar
      Esquemas y subtotales
    Funciones
      Matemáticas
      Estadísticas
      Fecha y hora
      Texto
      Lógicas SI
    Análisis
      Gráficos
      Tablas dinámicas
    Productividad
      Plantillas
      Macros
    Seguridad
    Impresión y exportación
    Facturas
```

---

## 3.1 Tipos de documentos en Excel

Antes de Excel 2007 el formato era **.xls**. Desde 2007:

| Extensión | Qué es | ¿Macros? |
|---|---|---|
| **.xlsx** | Libro | ❌ |
| **.xlsm** | Libro | ✅ |
| **.xltx** | Plantilla | ❌ |
| **.xltm** | Plantilla | ✅ |
| **.xlam** | Complemento | ✅ |
| **.xlsb** | Libro **binario** | — |

Todos son **Open XML** salvo **.xlsb** (binario).

### 3.1.1 Formato XML — características

- Separa los datos del HTML.
- Simplifica el intercambio de datos y entre plataformas.
- Aumenta la disponibilidad de los datos.
- Permite crear nuevos lenguajes de Internet.
- En Excel convierte un XML en **tablas** fáciles de interpretar.

## 3.2 Elementos del entorno

| Nº | Elemento | Función |
|---|---|---|
| 1 | Barra de acceso rápido | Guardar, Deshacer, Rehacer (personalizable) |
| 2 | Cinta de opciones | Todos los comandos, agrupados en pestañas |
| 3 | Cuadro de ayuda (¿Qué desea hacer?) | Buscar herramientas |
| 4 | Cuenta Microsoft | Iniciar sesión / perfil |
| 5 | **Cuadro de nombres** | Nombre de la celda seleccionada (ej. B5) |
| 6 | **Barra de fórmulas** | Escribir y editar fórmulas |
| 7 | Columnas | Verticales, se identifican con **letras** |
| 8 | Filas | Horizontales, se identifican con **números** |
| 9 | Celda | Intersección columna + fila (ej. **C3**) |
| 10 | Hojas | Un archivo es un **libro**; un libro tiene varias **hojas** |
| 11 | Vistas | **Normal**, **Diseño de página**, **Vista previa de salto de página** |
| 12 | Zoom | Acercar / alejar |

Opciones del programa: **Archivo → Opciones**.

## 3.3 Formato de la hoja

- **Carácter**: fuente, tamaño, negrita/cursiva/subrayado, color de fuente y de relleno. Se aplica a la celda activa o a las seleccionadas.
- **Alineación**: horizontal y vertical. Números → **derecha**; texto → **izquierda**.
- **Tema**: combinación de fuentes (una para encabezados y otra para datos) y colores para **todo** el libro.
- **Estilo**: combinación de **relleno y bordes** para una celda o rango.
- **Bordes**: grosor y color.

### Formato de los datos

| Formato | Para qué |
|---|---|
| **Número** | Cualquier número, negativos, decimales, redondeo |
| **Moneda** | Añade el símbolo automáticamente |
| **Fecha** | Fecha corta o larga |
| **Porcentaje** | Muestra el % automáticamente (no escribirlo a mano) |
| **Científica** | Notación exponencial para números muy grandes o pequeños |

## 3.4 Elementos de inserción

- **Filas/columnas/celdas**: Inicio → Celdas → Insertar/Eliminar, o clic derecho → Insertar. Se insertan tantas como tengas seleccionadas.
- **Imágenes**: propias o de la galería de Office.
- **Gráficos**: seleccionar datos → elegir tipo.

## 3.5 Manejo de los datos

Todo en la pestaña **Datos**.

| Herramienta | Qué hace | Detalles |
|---|---|---|
| **Ordenar** | Ordena (lo más usado: alfabéticamente) | Orden personalizado con **niveles** (Agregar/Eliminar nivel). Por valores, color de celda o icono |
| **Filtrar** | Muestra solo los datos que cumplen criterios | Activa desplegables en las cabeceras. Existe **filtro avanzado** |
| **Esquemas y subtotales** | Agrupar filas para entender hojas grandes | Datos → Esquema → Agrupar |

## 3.6 Funciones de Excel

**Sintaxis:** `=NOMBRE(argumentos)` — empieza por **=**, sin espacios, argumentos entre paréntesis separados por **;**. Rango: `A1:A10`.

**Categorías:** recientes, financieras, lógicas, texto, fecha y hora, búsqueda y referencia, matemáticas y trigonométricas, más funciones (ingeniería, información, compatibilidad…). Botón **Insertar función (fx)**.

Al escribir el nombre, Excel sugiere funciones; se completa con **Tab**.

### Errores típicos

| Error | Causa |
|---|---|
| `#¡VALOR!` | Los datos entre paréntesis son incorrectos |
| `#¿NOMBRE?` | Nombre de función mal escrito |

### Funciones que hay que saber

| Categoría | Función | Qué devuelve |
|---|---|---|
| Matemáticas | `SUMA(x;y)` | Suma |
| | `RESTA(x;y)` *(según apuntes)* | Resta |
| | `PRODUCTO(rango)` | Multiplicación |
| | `POTENCIA(x;y)` | x elevado a y |
| | `COCIENTE(x;y)` | División entera x / y |
| Estadísticas | `MAX(rango)` | Mayor valor |
| | `MIN(rango)` | Menor valor |
| | `PROMEDIO(rango)` | Media aritmética |
| | `CONTAR(rango)` | Nº de celdas con **números** |
| | `CONTAR.BLANCO(rango)` | Nº de celdas **vacías** |
| Fecha y hora | `FECHA(año;mes;día)` | Una fecha |
| | `HOY()` | Fecha actual |
| | `MES(fecha)` | Mes de una fecha |
| | `HORA(n)` / `MINUTO(n)` | Hora / minuto |
| Texto | `TEXTO(número;formato)` | Número → texto con formato |
| | `VALOR(texto)` | Texto → número |
| | `LARGO(texto)` | Nº de caracteres |
| | `MAYUSC(texto)` | Pasa a mayúsculas |
| | `REPETIR(texto;n)` | Repite el texto n veces |
| Lógica | `SI(condición;verdadero;falso)` | Un resultado u otro según la condición |

> ⚠️ En Excel real **no existe** `RESTA`; se resta con `=A1-B1`. Los apuntes la incluyen: tenlo en cuenta en el examen.

### Función SI y operadores

| Operador | Significado |
|---|---|
| `=` | igual |
| `<>` | distinto |
| `<` / `>` | menor / mayor |
| `<=` / `>=` | menor o igual / mayor o igual |

```
=SI(B5<0;"El valor es negativo";"El valor es positivo")
```

```mermaid
flowchart LR
  A{¿B5 < 0?} -- Sí --> B["El valor es negativo"]
  A -- No --> C["El valor es positivo"]
```

## 3.7 Gráficos y tablas dinámicas

- **Gráfico**: Insertar → categoría → tipo. Se personaliza en *Herramientas de gráfico* (cambiar tipo, datos, **intercambiar filas/columnas**) y *Formato*. Lo más rápido: **clic derecho** sobre el elemento.
- **Tabla dinámica**: Insertar → Tabla dinámica. Se construye **arrastrando campos** de la lista a las áreas de diseño. Sirve para **cambiar el análisis** de los datos y filtrarlos con los desplegables.

## 3.8 Plantillas

Más útiles que en Word: pueden llevar las **fórmulas ya puestas** y solo hay que meter los datos. **Archivo → Nuevo** (del equipo o de Internet).

## 3.9 Macros

Conjunto de acciones que se repiten. Se programan en **Visual Basic (VBA)**, pero se pueden **grabar**. Menú **Vista → Macros**:

- **Ver macros** · **Grabar macro** · **Usar referencias relativas** (la macro actúa desde la celda donde estés, no desde la original).

### Grabar una macro

```mermaid
flowchart LR
  A[Grabar macro] --> B[Nombre] --> C[Método abreviado<br/>Ctrl + letra] --> D[Guardar en] --> E[Descripción] --> F[Aceptar y<br/>hacer las acciones] --> G[Detener grabación]
```

**Guardar macro en:** *Libro de macros personal* (archivo solo de macros, disponible siempre) · *Libro nuevo* · *Este libro*.

> Si te equivocas durante la grabación, el error queda grabado.

### Administrar macros (Ver macros)

| Botón | Acción |
|---|---|
| Ejecutar | Lanza la macro |
| **Paso a paso** | La ejecuta poco a poco para encontrar errores |
| Modificar | Editar el código VBA |
| Crear | Abre el editor de VBA |
| Eliminar | Borra la macro |
| Opciones | Cambia atajo y descripción |

## 3.10 Seguridad del documento

1. Marcar celdas como **Bloqueadas**: `Ctrl+1` → ficha *Proteger*.
2. Después, **proteger la hoja**: Revisar → Proteger.

| Opción | Qué hace |
|---|---|
| **Proteger hoja** | Contraseña para desproteger + lista de acciones permitidas a los usuarios |
| **Proteger libro** | **Estructura** (no mover/eliminar hojas) y **ventanas** (no cambiar su tamaño) |
| **Permitir editar rangos** | Define rangos que cualquiera puede modificar |

> El bloqueo de celdas **no hace nada** hasta que proteges la hoja.

## 3.11 Impresión y exportación

- **Imprimir**: Archivo → Imprimir o `Ctrl+P`. Más complicado que en Word porque la hoja puede ser más grande que el papel.
- **Área de impresión**: Vista → **Diseño de página** (ver por páginas, encabezado, pie, márgenes).
- **PDF**: según los apuntes, con impresora virtual (*Adobe PDF*, *PDF Creator*). *(Las versiones actuales también lo permiten con Guardar como → PDF.)*
- **Otros formatos**: Archivo → **Guardar como** → elegir tipo.

## 3.12 Facturas

1. Archivo → **Nuevo** → buscar «Facturas».
2. Elegir la plantilla.
3. **Crear**.
4. Rellenar los datos.
