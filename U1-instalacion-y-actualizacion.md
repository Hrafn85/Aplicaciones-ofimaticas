# Unidad 1 — Instalación y actualización de aplicaciones

[← Volver al índice](README.md)

**Implantación de una aplicación**: conjunto de tareas desde que se instala el software hasta su mantenimiento y soporte (incluye configuración y pruebas en el equipo).

## Esquema

```mermaid
mindmap
  root((U1))
    Derechos de autor
      Copyright
      Copyleft
      Creative Commons
    Tipos de aplicaciones
      Multiplataforma
      Multiusuario
      Ofimáticas
      Profesionales
    Instalación
      Requisitos previos
      Completa Mínima Estándar Personalizada
      Atendida Desatendida
    Actualización
      Offline
      Online
    Mecanografía
      Postura
      Teclado
      Colocación de dedos
```

---

## 1.1 Derechos de autor: copyright, copyleft y Creative Commons

| Tipo | Qué permite | Claves |
|---|---|---|
| **Copyright** | Nada sin permiso: todos los derechos son del autor | La más restrictiva. No hace falta registrar la obra (los derechos nacen al crearla). Sin aviso legal → se considera con copyright. Con el tiempo puede pasar a dominio público |
| **Copyleft** | Usar, modificar y redistribuir | Hay que **mantener las mismas condiciones** de uso y difusión. Vale para software o para arte |
| **Creative Commons** | El autor cede **algunos** derechos y se reserva otros | Licencias gratuitas. Registro no obligatorio |

> Ojo: compartir un vídeo de YouTube en tu blog ya puede infringir el copyright.

## 1.2 Tipos de aplicaciones informáticas

El sistema operativo solo no da herramientas para tareas concretas; para eso están las **aplicaciones**. Cuando se venden en paquete se llaman **suites** (ej.: Microsoft Office).

- **Multiplataforma (multientorno)**: funcionan en dos o más sistemas operativos.
- **Multiusuario**: varios usuarios con permisos (crear, modificar, borrar) gestionados por un **administrador**.

### 1.2.1 Aplicaciones ofimáticas

| Tipo | Para qué sirve | Ejemplo |
|---|---|---|
| Procesador de texto | Crear y dar formato a documentos (lo que ves es lo que obtienes) | Word |
| Hoja de cálculo | Cálculos que se **recalculan solos** al cambiar los datos | Excel |
| Base de datos | Almacenar, ordenar y consultar información | MySQL, Access |
| Gráficos e imágenes | Retocar imágenes | Photoshop |
| Presentaciones | Gráficos + texto para exponer un tema | Canva, PowerPoint |
| Cliente de correo | Redactar, enviar, recibir y guardar correos | Outlook |
| Agenda electrónica | Citas, reuniones y tareas (suele ir en el correo o el SO) | — |
| Otras | Calculadora, reconocimiento de voz… | — |

**Aplicaciones profesionales específicas**: contabilidad y facturación, gestión de almacén, médicas, desarrollo de software, dibujo técnico, ingeniería.

### 1.2.2 Requisitos previos a la instalación

Cada fabricante indica los **requisitos mínimos**. Antes de instalar, comprobar:

1. **Compatibilidad** con el sistema operativo.
2. **Memoria** y **espacio en disco** suficientes.
3. Capacidad de la **tarjeta gráfica**.
4. Configuraciones mínimas de hardware/software necesarias.

## 1.3 Proceso de instalación

Seguir el manual del fabricante y leer los avisos (puede haber incompatibilidades o faltar hardware/software).

### 1.3.1 Tipos de instalación

**Según qué se instala:**

| Tipo | Qué instala |
|---|---|
| Completa | Todas las utilidades y componentes |
| Mínima | Lo mínimo para que funcione |
| Estándar | Lo que necesita un usuario normal |
| Personalizada | Lo que elige el usuario |

**Según la intervención del usuario:**

- **Atendida**: el usuario elige parámetros durante la instalación.
- **Desatendida**: se lanza y termina sola.

### 1.3.2 Ejemplo: instalar Microsoft Office 2016

```mermaid
flowchart LR
  A[Ver versión del SO<br/>Este equipo → Propiedades<br/>32 o 64 bits] --> B[Iniciar sesión en<br/>cuenta Microsoft]
  B --> C[Descargar y ejecutar<br/>'Instalar ahora']
  C --> D[«Office está<br/>ahora instalado»]
  D --> E[Activar con<br/>clave de producto]
```

Office **no es software libre** → necesita **clave de activación**.

## 1.4 Actualización de aplicaciones

Las actualizaciones corrigen fallos o aplicaciones obsoletas cambiando el código.

- **Offline**: no necesitan Internet durante el proceso (pero hay que conseguir el archivo por otro medio).
- **Online**: necesitan conexión activa porque descargan contenido.

## 1.5 Postura corporal

- Espalda **recta**.
- Brazos casi paralelos al cuerpo, codos en **ángulo recto**.
- Dedos relajados, ligeramente doblados; **no teclear con fuerza**.
- Cabeza alta; mirar la **pantalla**, no el teclado (escritura al tacto).
- Ojos a **40–70 cm** del monitor; ángulo visual de **10° a 25°** hacia abajo.

## 1.6 El teclado

**Tipos según forma:** multimedia (botones extra), inalámbricos (wireless/Bluetooth, con pilas), flexibles (resistentes al agua).

| Teclado | Características |
|---|---|
| **QWERTY / alfanumérico** | El de las máquinas de escribir. Letras, números 0-9, puntuación, espacio, mayúsculas. Nombre por las 6 primeras letras de la fila superior |
| **Estándar** | Primeros ordenadores. **81–86 teclas**. Bloques: función, alfanumérico, numérico |
| **Extendido (ampliado)** | El actual. **101–104 teclas**. Bloques: función, alfanumérico, cursores/edición y control |
| **Numérico** | ~**17 teclas**. Doble función según **Bloq Num** |

### Teclas importantes

| Tecla | Función |
|---|---|
| Esc | Cancelar / salir de una ventana emergente |
| Tab | Insertar varios espacios; en Excel salta de celda |
| Bloq Mayús | Mayúsculas fijas |
| Mayús (Shift) | Mayúscula / símbolo superior. Shift+F10 = menú contextual |
| Ctrl | Combinaciones (ver abajo) |
| Windows | Equivale al botón Inicio |
| Alt | Caracteres/funciones alternativos. Alt+Espacio = menú de la ventana |
| Alt Gr | Carácter de abajo a la derecha de la tecla (@, #, €…) |
| Menú contextual | Equivale al botón derecho del ratón |
| Intro (Enter) | Confirmar, ejecutar, nueva línea |
| Retroceso | Borra el carácter **anterior** al cursor |
| Supr | Borra el carácter **a la derecha** del cursor |
| Impr Pant | Captura de pantalla |
| Insert | Alterna inserción / sobrescritura |
| Inicio / Fin | Principio / final de línea |
| Re Pág / Av Pág | Retroceder / avanzar página |
| Bloq Num | Activa/desactiva el teclado numérico |

**Combinaciones con Ctrl** (según los apuntes):

- `Ctrl+E` → seleccionar todo (en Office en español)
- `Ctrl+X` → cortar
- `Ctrl+F4` / `Ctrl+W` → cerrar
- `Ctrl+S` → guardar
- `Ctrl+Alt+Supr` → bloquear, cerrar sesión, administrador de tareas…

> ⚠️ Matiz: en Office en **español** guardar es `Ctrl+G` y `Ctrl+S` es *subrayado*; `Ctrl+S` = guardar es la versión inglesa. En el examen, responde lo que dicen los apuntes.

## 1.7 Colocación de los dedos

| Dedo | Mano izquierda | Mano derecha |
|---|---|---|
| Meñique | A | Ñ |
| Anular | S | L |
| Corazón | D | K |
| Índice | **F** | **J** |
| Pulgar | Barra espaciadora | Barra espaciadora |

- **F y J** son las teclas guía (tienen relieve).
- El espacio se pulsa con el pulgar de la mano **contraria** a la que acaba de escribir.
- Los índices cubren el doble de teclas que anular y corazón.
- El teclado numérico se usa con la **mano derecha**.

## 1.8 Destreza mecanográfica

- Practicar con **MecaNet-Zero** (menú *Lecciones*).
- Primero precisión, después velocidad.
- Respetar la zona de cada dedo, desaprender malos hábitos y **no mirar el teclado**.
