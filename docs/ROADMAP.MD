# ViBa7-x86 IDE — Hoja de Ruta de Implementación Histórica (ROADMAP)

> **Proyecto**: ViBa7-x86 IDE (Entorno de Desarrollo Visual Basic 7 / x86 con Arquitectura Dual Satélite)  
> **Autor**: David Rojas [Axio.UK] (Axiomedes)  
> **Licencia**: GNU General Public License v3.0 (GPL-3.0)  
> **Repositorio Oficial**: [https://github.com/Axiomedes/ViBa7-x86-NEW-IDE](https://github.com/Axiomedes/ViBa7-x86-NEW-IDE)  
> **Estado de la Suite de Pruebas**: **359 pruebas automatizadas pasando en verde (100% éxito)**

---

## 1. Resumen de Versiones y Hitos Principales

| Versión / Tag | Fecha | Hito Clave / Descripción General | Commits Destacados |
| :--- | :---: | :--- | :--- |
| **v0.1.0-alpha** | 2026-10-06 | Exploración inicial del compilador CLI x64 en Rust (`VB6 Open Compiler x64`) | Transición conceptual |
| **v0.2.0-alpha** | 2026-10-09 | Creación del IDE en C# / WPF sobre .NET 10 LTS. Shell clásica, AvalonEdit, preservación de archivos y Funciones Avanzadas Fases 1 a 3 | `f39ffd5` ... `fbca95f` |
| **v0.5.0-alpha** | 2026-10-10 | Diseñador Visual de Formularios (Sub-fases 1 a 5), Editor de Menús (Ctrl+E), IntelliSense completo y Funciones Avanzadas Fases 4 a 6 | `bb0681e` ... `4eb4d0b` |
| **v0.8.0-preview** | 2026-10-11 | Ejecución en Caliente (Hot-Run / F5), Intérprete AST, Ventana Inmediata, Compilación Nativa x32 (msvbvm60) y UserControls (.ctl) | `7f5359f` ... `b77b6b7` |
| **v00.001.0561** | 2026-10-11 | Adopción de versión formal `00.000.0000`, licencia GPL-3.0 y branding oficial | `74504f1`, `3dada28` |
| **v00.001.0562** | 2026-10-12 | Matrices de Controles (`Control Arrays`), doble clic en Form (`Form_Load`), Timer interactivo y sincronización de código | `e223b4e` |
| **v00.001.0563** | 2026-10-12 | Timer continuo con variables estáticas, opciones de `MsgBox` y corrección de scroll/marcadores | `a23be7d` |
| **v00.001.0564** | 2026-10-12 | Auto-corrector canónico VB6, sintaxis dual `MsgBox` e IntelliSense de enums | `315b883` |
| **v00.001.0566** | 2026-10-12 | Cuentagotas de color en pantalla (*EyeDropper*), foco interactivo y plegado de bloques (*Code Folding*) | `b988925`, `6287bed` |
| **v00.001.0576** | 2026-10-16 | **La Gran Bifurcación**: Migración a ViBa7-x86 nativo, anfitrión ActiveX in-process, Toolchain Satélite dual (`vbc32`/`vbc64`) y base `LIBRARY VB6` | `535350d` |
| **v00.001.0577** | 2026-10-17 | Actualización técnica masiva de documentación, diagramas de arquitectura de memoria y especificación de toolchain | `8cac421` ... `f1e4180` |
| **v00.001.0600** | 2026-10-18 | Implementación de las 6 Fases ActiveX/OCX: Persistencia FRX/CTX, HwndHost real, Event Sink COM (`IConnectionPoint`), UserControl runtime y pruebas de estrés | Conversación 00e348bf |
| **v00.001.0636** | 2026-10-21 | Referencias COM (`Project References`), Examinador de Objetos (F2), UserControls en Toolbox e ícono oficial ViBa7-x86 | `3507a8d` |
| **v00.001.0637** | 2026-10-28 | Sincronización dinámica de Breakpoints al editar código, despacho de eventos OCX en runtime y suite de 359 tests en verde | En curso / Working Tree |

---

## 2. Registro Cronológico Detallado de Implementaciones

### 📅 2026-10-06 a 2026-10-08 | Versión 0.1.0-alpha (Fase Pre-IDE / Exploración)
* **Objetivo Inicial**: Diseño de un compilador de 64 bits para Visual Basic 6 (`VB6 Open Compiler x64`) escrito en Rust (`VB6C.exe`).
* **Alcance Implementado**:
  * Ejecución de Milestones 0 a 8 del analizador sintáctico y AST mediante `cargo test`.
  * Evaluación de viabilidad de emitir código de 64 bits directamente.
* **Descubrimiento y Giro Estratégico**:
  * Se identificó que un compilador de consola aislado no resolvía el problema del ecosistema; los desarrolladores requerían un IDE moderno que pudiera abrir, editar y navegar proyectos clásicos sin romper sus archivos ni su flujo de trabajo visual.
  * Se aprobó el [ADR-001](adr/ADR-001-Architecture-and-Scope.md) para iniciar el desarrollo del IDE en C# y WPF sobre .NET 10 LTS.

---

### 📅 2026-10-09 | Versión 0.2.0-alpha (Fundación del IDE y Funciones Avanzadas)

#### Revisión 0.2.0.1 (Milestones 0 al 9 del IDE Base)
* **Implementación en el Proyecto**:
  * Creación de la solución `VB7x64.slnx` con proyectos `.NET 10 LTS` x64: `VB7x64.IDE`, `VB7x64.ProjectModel`, `VB7x64.Tests`.
  * Shell gráfica en WPF con distribución clásica de tres paneles: barra de menú, barra de herramientas, Explorador de Proyectos, contenedor de documentos con pestañas y barra de estado.
  * Motor `SafeFileStorage` y `EditorDocument`: preservación quirúrgica de codificación ANSI (Windows-1252), saltos de línea CRLF/LF, detección de BOM y creación de copias de respaldo atómicas antes de guardar.
  * Integración de **AvalonEdit** con definición sintáctica personalizada de VB6 (`VB6.xshd`) que incluye palabras clave, tipos, operadores, literales de fecha `#mm/dd/yyyy#` y comentarios (`'` y `Rem`).
  * Diálogos de Buscar y Reemplazar (`FindReplaceDialog`) e Ir a la Línea (`GoToLineDialog`).
  * Analizador de proyectos `VbpParser` para archivos `.vbp` clásicos, poblando el árbol del Explorador de Proyectos y permitiendo la apertura con doble clic.
  * Separador quirúrgico `FrmDocumentHandler`: separa de forma invisible la cabecera visual técnica de un `.frm` del código fuente del usuario, garantizando que al guardar el usuario no dañe la estructura de controles.
  * Analizador de procedimientos `ProcedureParser` con selector desplegable superior para navegar entre rutinas `Sub`, `Function` y `Property`.
  * Soporte completo para Grupos de Proyectos de Visual Basic (`.vbg`).
  * Ocultamiento sistemático de cabeceras técnicas en todos los tipos de archivo de código (`.bas`, `.cls`, `.ctl`, `.frm`, `.pag`) con preservación íntegra al guardar.
  * Panel de configuración (`AppSettings`), visor de registros (`Output log panel`), lista de archivos/proyectos recientes y diálogo "Buscar en Proyecto" (*Find in Project*).
  * Suite inicial con 14 pruebas automatizadas en verde.
* **Commits**:
  * `f39ffd5` - `feat(core): Initial implementation of VB7-x64 IDE (Milestones 0 to 8)`
  * `1832782` - `feat(ux): Milestone 9 - Settings, recent files/projects, Output log panel, and Find in Project`
  * `9f3de51` - `fix(editor): Fix crash on opening code files and add full support for VB Project Groups (.vbg)`
  * `2ffe878` - `feat: ocultar cabeceras tecnicas de VB6 en todos los archivos de codigo (.bas, .cls, .ctl, .frm, etc.) preservandolas al guardar`
  * `840db77` - `feat(ui): mejorar estilo y títulos de pestañas sin extensión, corregir botón Cerrar en Buscar y Reemplazar, y añadir personalización completa de colores del editor con vista previa`
  * `f6a0804` - `fix(ui): asignar cabecera visual directamente a EditorTabItem.Header para asegurar visualizacion inmediata del titulo e icono`

#### Revisión 0.2.0.2 (Funciones Avanzadas Fases 1 a 3)
* **Implementación en el Proyecto**:
  * **Fase 1**: Barra de herramientas dedicada a Funciones Avanzadas. Resaltado de línea activa (*Line Highlight*), inversión interactiva de asignaciones (`A = B` ⇄ `B = A`), comentar/descomentar líneas seleccionadas en bloque.
  * **Guías de Estructura de Control (*Branch Lines*)**: Dibujado visual de conectores en ángulo recto (`┌`, `└`, `├`) con sangría sincronizada de apertura y cierre de bloques (`If...End If`, `Select Case`, `For...Next`, `Do...Loop`, `With...End With`), margen dedicado y sincronización de desplazamiento horizontal y vertical.
  * **Inlay Hints (*Ghost Text*)**: Anotaciones automáticas de fin de bloque al final de rutinas extensas (ej. `End If  ' [If total > 0]`).
  * **Fase 2 (Navegación)**: Marcadores visuales en el margen (`🔖`), historial de navegación atrás/adelante (<kbd>Alt+←</kbd> / <kbd>Alt+→</kbd>), diálogo de Búsqueda de Referencias (<kbd>Shift+F12</kbd>) y Explorador de Tareas pendientes (*Task List*) reconociendo `' TODO:`, `' BUG:`, `' FIXME:`, `' NOTE:`, `' HACK:`.
  * **Fase 3 (Asistentes y Portapapeles)**: Asistente interactivo de Propiedades (*Property Builder*), Asistente de Procedimientos (*Procedure Builder*), Biblioteca de Snippets AutoText expandibles con <kbd>Tab</kbd> (`if`, `ife`, `sel`, `for`, `dow`, `dou`, `whi`, `with`, `prop`, `sub`, `fn`, `err`), y Portapapeles múltiple (*Clipboard Ring* - <kbd>Ctrl+Shift+V</kbd>).
* **Commits**:
  * `bdaef78` - `feat(advanced): implementar Fase 1 de Funciones Avanzadas VB7 (line highlight, branch lines, comment/uncomment, switch assignments y toolbar dedicada)`
  * `8727452` - `feat(advanced): estilizar Branch Lines con esquinas en ángulo recto (┌ y └), desplazamiento de 1 espacio previo y empalmes en T (├)`
  * `93b951d` - `feat(editor): mejorar guías de estructura de bloques con margen dedicado y jerarquía estricta`
  * `d519ecd` - `fix(editor): unificar renderizado de guías de bloques con sincronización total de scroll horizontal y vertical`
  * `a0c54d9` - `fix(editor,ui): eliminar separador superpuesto, corregir cálculo de indentación con tabs y convertir barras de herramientas a solo iconos con tooltips`
  * `ebf48c6` - `feat(editor,project-explorer): implementar detalles de fin de bloque (inlay hints) y explorador de proyectos dual (estandar/avanzado) con busqueda en tiempo real`
  * `32e4457` - `feat(code-builders,snippets): implementar Fase 3 - asistentes de propiedades y procedimientos, expansion de snippets (autotext) y portapapeles multiple (clipboard ring)`
  * `682acc3` - `feat(navigation): implementar tareas pendientes de Fase 2 (Buscar Referencias, Historial y Marcadores, Lista de Tareas)`
  * `fbca95f` - `fix(ide): corregir TargetInvocationException por disparo temprano de SelectionChanged en CmbTaskFilter durante carga de XAML`

---

### 📅 2026-10-10 | Versión 0.5.0-alpha (Diseñador Visual WYSIWYG, IntelliSense y Menús)

#### Revisión 0.5.0.1 (Funciones Avanzadas Fases 4, 5 y 6)
* **Implementación en el Proyecto**:
  * **Fase 4 (Calidad)**: Formateador de código (*Code Formatter*) con ajuste de sangrías multinivel, alineación estética de cláusulas `As` en declaraciones `Dim`, e inspector de estadísticas de proyecto (*Project Statistics*) con conteo SLOC, líneas de comentarios y densidad.
  * **Fase 5 (Mantenimiento)**: Comparador de archivos (*Diff Viewer*) con vista previa lado a lado frente a disco. Inyector masivo de rutinas de manejo de errores y sentencias de trazabilidad con marcadores únicos (`' [VIBA7_TRACE]`).
  * **Fase 6 (Productividad)**: Diseñador visual de orden de tabulación (*Tab Order Designer*) con reordenamiento interactivo y verificación de teclas de aceleración rápida (*Hotkey Designer*) para prevenir colisiones de aceleradores `&`.
* **Commits**:
  * `bcf1ea7` - `Initial commit`
  * `f7355cb` - `feat(advanced-features): implementar Fases 4, 5 y 6 de Funciones Avanzadas (formateo, diff, estadisticas, manejo de errores, trazabilidad, tab order, hotkeys y analizador de calidad)`
  * `7114612` - `chore: merge initial repository license from origin/main`

#### Revisión 0.5.0.2 (Diseñador Visual de Formularios - Sub-fases 1 a 5)
* **Implementación en el Proyecto**:
  * **Sub-fase 1**: Modelado semántico del formulario (`FormDesignModel`), parser léxico bidireccional (`FormDesignParser`) para leer las cabeceras `Begin VB.Form...End` preservando anidación, y serializador estricto (`FormDesignSerializer`) con pruebas automatizadas de round-trip.
  * **Sub-fase 2**: Superficie gráfica interactiva (`FormDesignSurface`), lienzo de cuadrícula con puntos guía (`DesignGridCanvas`), renderizador visual de controles estándar (`ControlVisualRenderer`) para `CommandButton`, `TextBox`, `Label`, `CheckBox`, `OptionButton`, `ListBox`, `ComboBox`, `Frame`, `PictureBox`, `Timer`, `Shape`, `Line`, y cálculo cromático VB6 (`VbColorHelper`).
  * **Sub-fase 3**: Manipulación directa sobre el lienzo con 8 tiradores de redimensión (*sizing handles*), arrastre interactivo (*drag-move*), alineación magnética a la cuadrícula (*GridSnapHelper*) y selección múltiple por rectángulo elástico (*marquee selection*).
  * **Sub-fase 4**: Caja de Herramientas (`ToolboxPanel`) con herramientas categorizadas y puntero de selección.
  * **Sub-fase 5**: Ventana de Propiedades (`PropertyGridPanel`) con edición bidireccional de propiedades numéricas, cadenas, booleanas, alineación y listas desplegables. Alternancia fluida con atajos estándar: <kbd>F7</kbd> (Ver Código) y <kbd>Shift+F7</kbd> (Ver Diseñador).
* **Commits**:
  * `bb0681e` - `feat(designer): implementar Sub-fase 1 del Diseñador Visual de Formularios (FormDesignModel, FormDesignParser, FormDesignSerializer y pruebas de round-trip)`
  * `7abb8f2` - `feat(designer): implementar Sub-fase 2 del Diseñador Visual de Formularios (FormDesignSurface, DesignGridCanvas, ControlVisualRenderer, VbColorHelper y GridSnapHelper)`
  * `4bf71fc` - `feat(designer): Sub-fase 3 - Manipulacion interactiva, sizing handles, drag-move y marquee selection`
  * `41da2e7` - `feat(designer): Completar Sub-fases 4 y 5 - Toolbox, Property Grid, flujo dual F7/Shift+F7 y atajos`
  * `4c81649` - `fix(designer): prevenir NullReferenceException durante InitializeComponent en PropertyGridPanel`
  * `8668c07` - `fix(designer): reubicar UserControl.Resources antes del Grid en ToolboxPanel para resolver StaticResource ToolboxButtonStyle`
  * `0267fc2` - `fix(designer): corregir inicialización de FormDesignSurface, vista por defecto de formularios y habilitar creación de proyectos y formularios`
  * `9c8120d` - `fix(designer): corregir compensación de selección en contenedores, mejorar Cerrar Documento y agregar Cerrar Todo`
  * `d103013` - `fix(designer): soporte de controles en contenedores, portapapeles, controles no resizables, UserControl y optimización vertical del editor`

#### Revisión 0.5.0.3 (Motor de IntelliSense, Editor de Menús e Iconografía)
* **Implementación en el Proyecto**:
  * **IntelliSense Completo**: Auto List Members (<kbd>Ctrl+J</kbd> o al escribir `.`), Auto Parameter Info (<kbd>Ctrl+I</kbd>) con firma interactiva y parámetro activo en negrita, y Auto Complete Word (<kbd>Ctrl+Espacio</kbd>). Catálogo de funciones intrínsecas del runtime de VB6 (`Mid`, `InStr`, `MsgBox`, `Format`, etc.).
  * **Iconografía Profesional**: Sustitución de glifos básicos por iconos vectoriales profesionales de Visual Studio Image Library en Toolbar, Toolbox, Diseñador y pestañas de documentos.
  * **Editor de Menús Clásico (<kbd>Ctrl+E</kbd>)**: Diálogo de edición jerárquica con sangrías visuales mediante puntos guía (`....Menú`), configuración de `Caption`, `Name`, `Shortcut`, `Checked`, `Enabled`, `Visible`, y renderizado automático de la barra de menús en el diseñador visual.
* **Commits**:
  * `f6c53de` - `feat(intellisense): implementar motor completo de IntelliSense, Auto List Members y Parameter Info (Sub-fases 1 a 5)`
  * `7923ff3` - `feat(ui): implementar iconografia vectorial profesional de Visual Studio Image Library en Toolbar, Toolbox, Diseñador y pestañas`
  * `a3162f4` - `fix(ui): eliminar superficie blanca parasita y asegurar estiramiento vertical inmediato del disenador y editor`
  * `62cfebe` - `Implement Menu Editor (Ctrl+E) and visual form menu bar rendering`
  * `4eb4d0b` - `Fix NullReferenceException on MenuEditorWindow initialization and add try-catch logging`

---

### 📅 2026-10-11 | Versión 0.8.0-preview (Ejecución en Caliente, Compilación x32 y UserControls)

#### Revisión 0.8.0.1 (Milestones 6, 7 y 8)
* **Implementación en el Proyecto**:
  * **Milestone 6 (Ejecución en Caliente / Hot-Run - <kbd>F5</kbd>)**: Lanzamiento inmediato del formulario en memoria sobre `LiveFormWindow` sin compilar a disco. Proxies bidireccionales `LiveControlProxy` y `LiveFormProxy`. Ventana Inmediata (*Immediate Window* - <kbd>Ctrl+G</kbd>) con soporte de evaluación de expresiones (`? expr`), asignación de variables en tiempo real y captura de llamadas `Debug.Print`.
  * **Montaje Jerárquico de Controles**: Contención y cálculo de coordenadas relativas de controles alojados dentro de `Frame` y `PictureBox` tanto en el diseñador como en tiempo de ejecución.
  * **Milestone 7 (Compilador Nativo x32 con enlace a `msvbvm60.dll`)**: Generador de ejecutables Win32 PE32 (i386) nativos enlazados a `msvbvm60.dll!ThunRTMain`, emisión de estructuras canónicas `VB5!` (`VBHeader`, `ProjInfo`, `ObjectTable`) y diálogo "Make EXE".
  * **Milestone 8 (UserControls `.ctl` / `.ctx`)**: Carga de controles de usuario en el diseñador, composición visual recursiva de sus controles internos, extracción de propiedades `Property Get/Let/Set` e integración en la Caja de Herramientas.
  * **Persistencia Binaria FRX**: Manejo de imágenes de botones y formularios sin desfasar los offsets del archivo `.frx`.
* **Commits**:
  * `dcdf77b` - `Fix Menu Editor list item reactivity with ItemTemplate and two-way display properties`
  * `46a784c` - `feat(activex): soporte completo para carga de TypeLib OCX COM en tiempo de diseño, dialogo Componentes e IntelliSense`
  * `10d43ce` - `docs: actualizar README.md con Form Designer, Menu Editor, IntelliSense, carga de OCX x64 y nuevo roadmap`
  * `92dd2d2` - `docs: actualizar roadmap con M6 Ejecución en Caliente y M7 Compilación x32 nativa MSVBVM60.DLL`
  * `7f5359f` - `feat(execution): implement Milestone 6 - Live Execution (Hot-Run / F5) and Immediate Window`
  * `e0b5b32` - `fix(execution): render nested controls inside container inner canvas (Frame/PictureBox)`
  * `cc9b6cf` - `fix(designer,execution): asegurar montaje y jerarquia estricta de controles dentro de contenedores en tiempo de diseno y ejecucion`
  * `587972e` - `Update README.md`
  * `854256e` - `Update README.md`
  * `fb65e90` - `docs: actualizar badge a 154 pruebas pasando y sincronizar con README de GitHub`
  * `645ad2c` - `docs: actualizar roadmap con Milestone 8 UserControls y Milestone 9 Compilacion x64`
  * `4384be7` - `Completar Milestone 7: Compilacion Nativa x32 con enlace canónico a MSVBVM60.DLL, dialogo Make EXE y pruebas unitarias`
  * `0b84b9e` - `feat: Milestone 8 - Soporte completo de UserControls (.ctl) en Diseñador y Ejecución en Caliente`
  * `d36c3b9` - `Update README.md`
  * `dff1fcc` - `fix: persistencia de imágenes FRX, renderizado 1:1 en CommandButton y tirantes de redimensión del formulario`
  * `b77b6b7` - `build: permitir compilación en Release sin restricciones de licencia y actualizar .gitignore`
* **Release Oficial Generado**:  
  🏷️ **`v0.8.0-preview`** — *Release v0.8.0-preview: IDE VB6 x64 con Hot-Run, Compilación Nativa x32 y Diseñador Visual.*

---

### 📅 2026-10-11 | Versión 00.001.0561 (Esquema de Versiones Formal y Licencia GPL-3.0)

#### Revisión 00.001.0561
* **Implementación en el Proyecto**:
  * Formalización del sistema de versionado de tres segmentos numéricos `[Major].[Minor].[Revision]` en `AppVersion.cs`.
  * Adopción formal de la licencia **GNU General Public License v3.0 (GPL-3.0)** con inclusión del archivo `LICENSE` y descarga de responsabilidad respecto de Microsoft Corporation.
  * Diálogo "Acerca De" actualizado con autoría oficial: `David Rojas [Axio.UK]`.
* **Commits**:
  * `74504f1` - `feat: implementar control de versiones (00.001.0561) y actualizar diálogo Acerca De con autoría y título oficial`
  * `d0e6b5e` - `docs: actualizar licencia del proyecto a GNU General Public License v3.0 (GPL-3.0)`
  * `3dada28` - `feat(ui): incorporar información de licencia GPL-3.0 en el cuadro Acerca De`
* **Release Oficial Generado**:  
  🏷️ **`v00.001.0561`** — *Release v00.001.0561: Visual Basic x64 IDE (GPL-3.0).*

---

### 📅 2026-10-12 | Versiones 00.001.0562 a 00.001.0566 (Productividad y Estabilidad de Controles)

#### Revisión 00.001.0562
* **Implementación**:
  * Soporte formal de **Matrices de Controles (`Control Arrays`)**: lectura/escritura de la propiedad `Index`, duplicación de controles con nombres idénticos y enrutamiento del parámetro `Index As Integer`.
  * Doble clic en el fondo del formulario genera y navega al evento `Form_Load`.
  * Control intrínseco `Timer` funcional: respeto de la propiedad `Interval` y despacho continuo de ticks en tiempo de ejecución.
  * Sincronización automática de identificadores de controles: al renombrar un control en la Ventana de Propiedades, se actualizan sus procedimientos de eventos en el editor de código.
* **Commit**: `e223b4e`

#### Revisión 00.001.0563
* **Implementación**:
  * Persistencia de estado en ejecución: las variables de nivel de módulo y variables estáticas (`Static`) conservan su valor entre ticks consecutivos del `Timer`.
  * Soporte integral para la función y sentencia `MsgBox`: constantes canónicas (`vbInformation`, `vbCritical`, `vbQuestion`, `vbYesNoCancel`, etc.) y retorno de valores en el diálogo nativo.
  * Corrección del desplazamiento vertical y alineación del margen de marcadores (`BookmarkMargin`) al editar texto.
* **Commit**: `a23be7d`

#### Revisión 00.001.0564
* **Implementación**:
  * Auto-corrector canónico de mayúsculas/minúsculas de VB6 al salir de la línea editada.
  * Sintaxis dual para `MsgBox` (reconocida como sentencia sin paréntesis y como función con paréntesis asignada a variable).
  * IntelliSense predictivo contextual para miembros de enumeraciones del lenguaje.
* **Commit**: `315b883`

#### Revisión 00.001.0565 / 00.001.0566
* **Implementación**:
  * Corrección de indexación de controles y despacho del argumento `Index` en eventos `_Click`.
  * Soporte de bifurcaciones complejas en el intérprete de ejecución: `Select Case`, `Case Else`, `ElseIf`.
  * **Herramienta Gotero de Color (*EyeDropper*)**: Captura de color interactiva de cualquier punto de la pantalla para propiedades cromáticas (`BackColor`, `ForeColor`).
  * Foco interactivo directo: edición inmediata al seleccionar propiedades en el PropertyGrid o líneas en el editor.
  * **Plegado y Desplegado de Código (*Code Folding*)**: Colapso visual de bloques `Sub`, `Function`, `Property`, `Type` y `Enum`.
* **Commits**:
  * `b988925` - `fix(control-arrays): corrección del paso de Index en eventos _Click, soporte de Select Case, ElseIf e indexación de controles`
  * `6287bed` - `feat: herramienta gotero de color, foco directo en propiedades y editor, y plegado/desplegado de código (v00.001.0566)`
* **Release Oficial Generado**:  
  🏷️ **`v00.001.0566`** — *Release v00.001.0566: Cuentagotas de color en pantalla, foco directo en propiedades y código, y plegado de bloques.*

---

### 📅 2026-10-15 a 2026-10-17 | Versión 00.001.0576 (La Gran Bifurcación: Transición a ViBa7-x86)

#### Revisión 00.001.0576
* **Contexto de la Decisión ([ADR-002](adr/ADR-002-ViBa7-x86-Architecture-and-Dual-Compiler.md))**:
  * El 90% de las aplicaciones comerciales reales de VB6 dependen de controles de terceros (`.ocx`) compilados exclusivamente en 32 bits (PE32) sin código fuente disponible.
  * Un proceso x64 puro no puede cargar DLLs/OCX de 32 bits en su memoria. Los puentes IPC fuera de proceso son inestables, no capturan eventos OLE nativos y generan desincronizaciones visuales.
* **Implementación en el Proyecto**:
  * **Migración Arquitectónica a Win-x86 Nativo**: El IDE se recompila como proceso nativo de 32 bits con `LARGEADDRESSAWARE` habilitado (otorgando 4 GB de memoria virtual en sistemas de 64 bits).
  * **Alojamiento OLE In-Process**: Creación de la biblioteca `ViBa7.ActiveXHost` para instanciación directa de controles COM clásicos mediante `IOleObject`, `IOleClientSite` e `IOleInPlaceSite`.
  * **Toolchain Satélite Desacoplado**: Se formaliza el contrato CLI/JSON en [TOOLCHAIN_SPEC.md](TOOLCHAIN_SPEC.md), permitiendo que el IDE invoque tanto a `vbc32.exe` (PE32 / msvbvm60) como a `vbc64.exe` (PE64 / vbrunt64).
  * **Renombramiento Integral**: El proyecto se denomina oficialmente **ViBa7-x86** (`ViBa7-x86.slnx`).
  * **Base de Conocimiento `LIBRARY VB6`**: Organización e indexación de especificaciones de Win32, COM, msvbvm60 y 418 módulos de código con la herramienta de consulta `query_library.py`.
  * **Diagnóstico y Hoja de Ruta**: Creación de [PLAN_IMPLEMENTACION_ACTIVEX_VB6.md](PLAN_IMPLEMENTACION_ACTIVEX_VB6.md) para alcanzar el 100% de paridad ActiveX.
* **Commit**:
  * `535350d` - `feat(viba7-x86): migración arquitectónica a ViBa7-x86, anfitrión ActiveX/OCX in-process, documentación condensada LIBRARY VB6 y plan ActiveX 100% (v00.001.0576)`
* **Release Oficial Generado**:  
  🏷️ **`v00.001.0576`** — *feat(viba7-x86): migración arquitectónica a ViBa7-x86, anfitrión ActiveX/OCX in-process, documentación condensada LIBRARY VB6 y plan ActiveX 100%.*

#### Revisión 00.001.0577 (Documentación Técnica y Sincronización de Repositorio)
* **Implementación**:
  * Actualización técnica de `README.md` incorporando diagramas comparativos de espacio de memoria x86 vs x64, fundamentación de compatibilidad con `msvbvm60.dll` y especificación de compiladores satélites.
  * Actualización de insignias: suite elevada a 262 pruebas automatizadas.
* **Commits**:
  * `8cac421`, `bf8e9fd`, `a150327`, `f1e4180` - `Update README.md`

---

### 📅 2026-10-18 a 2026-10-20 | Versión 00.001.0600 (Implementación de Fases 1 a 6 de Paridad ActiveX)

* **Implementación en el Proyecto**:
  * **Fase 1 (Persistencia y Licencias)**:
    * Emisión de directivas `Object = "{GUID}#major.minor#lcid"; "archivo.ocx"` en el encabezado de archivos `.frm`.
    * Soporte para streams binarios en `.frx` y `.ctx` (`Object.zyx = "Form1.frx":0000`) preservando offsets.
    * Adaptador de persistencia COM: `CreateStreamOnHGlobal`, `IPersistStreamInit`, `IPersistPropertyBag`, `IPersistStorage`.
    * Soporte para licencias de componentes mediante `IClassFactory2` (`RequestLicKey`, `CreateInstanceLic`).
  * **Fase 2 (Contenedor OLE Extendido y Tipos)**:
    * `VBControlExtender`: conversión matemática exacta entre `HIMETRIC` (2540 dpi) y `Twips` (1440 dpi).
    * Sumidero de notificaciones `IPropertyNotifySink` e `IAdviseSink` para sincronizar cambios visuales y refrescar el PropertyGrid.
    * Tipos COM complejos: `StdFont` / `IFontDisp`, `StdPicture` / `IPictureDisp`, `OLE_COLOR`, y propiedades indexadas (ej. `TextMatrix(r, c)`).
  * **Fase 3 (Ejecución Interactiva en Runtime - `ActiveXRuntimeHost`)**:
    * Anfitrión `HwndHost` interactivo en `LiveFormWindow` con `Ambient.UserMode = True`.
    * Transferencia del estado persistido de diseño a ejecución.
    * Delegación de teclas aceleradoras y foco a través de `IOleInPlaceActiveObject::TranslateAccelerator`.
  * **Fase 4 (Eventos COM en Vivo - `ActiveXEventSink`)**:
    * Conexión dinámica a la interfaz de eventos `IMPLTYPEFLAG_FSOURCE` mediante `IConnectionPointContainer` y `Advise`.
    * Inversión de argumentos según la ABI COM (`rgvarg[cArgs - 1 - i]`).
    * Mutación de argumentos `ByRef` (`KeyAscii`, `Cancel`, `Button`) propagando los cambios de vuelta a la memoria nativa COM.
    * Inyección del argumento `Index As Integer` en matrices de controles OCX.
    * Generación automática de firmas de eventos predeterminados al hacer doble clic sobre el control en diseño.
  * **Fase 5 (Compilación y UserControl Runtime)**:
    * Generador de manifiestos Reg-Free COM SxS (`Vb6ManifestGenerator`) para ejecución portable sin registrar componentes en el sistema.
    * Motor de ciclo de vida de `UserControl`: `Initialize`, `InitProperties`, `ReadProperties`, `WriteProperties`, `Resize`, `Paint`, `Terminate`, objetos `Ambient` y `Extender`, e instrucción `RaiseEvent`.
  * **Fase 6 (Telemetría de Estabilidad y Batería de Aceptación)**:
    * Registro de telemetría de bajo nivel `ActiveXDiagnosticsLogger` (etapa, CLSID, HRESULT, descripción `IErrorInfo`, apartamento STA).
    * Monitor de recursos nativos `ActiveXResourceMonitor` para vigilar fugas de objetos GDI/USER y balance estricto de referencias COM.
    * Suite de pruebas de estrés de 100 ciclos continuos de creación y liberación de instancias.
    * Suite elevada a **349 pruebas en verde**.

---

### 📅 2026-10-21 | Versión 00.001.0636 (Referencias COM, Examinador de Objetos y Branding Oficial)

#### Revisión 00.001.0636
* **Implementación en el Proyecto**:
  * **Diálogo de Referencias COM (`Project References`)**: Exploración y vinculación de librerías TypeLib del sistema y externas en el archivo `.vbp`.
  * **Examinador de Objetos (*Object Browser* - <kbd>F2</kbd>)**: Navegación jerárquica por librerías, clases, módulos, interfaces, propiedades, métodos y constantes con panel de documentación inferior y visualización de firmas tipadas.
  * **UserControls en Caja de Herramientas**: Registro automático con identificador unívoco y glifo `🎛️` de los UserControls creados dentro del proyecto.
  * **Branding e Iconografía**: Integración del nuevo icono vectorial oficial `ViBa7-x86.ico` en todos los ejecutables y ventanas, e imagen oficial `ViBa7.png` en el diálogo Acerca De.
  * Control de versiones actualizado a `00.001.0636`.
* **Commit**:
  * `3507a8d` - `feat(viba7-x86): referencias COM, examinador de objetos F2, usercontrols en toolbox, nuevo icono y branding v00.001.0636`
* **Release Oficial Generado**:  
  🏷️ **`v00.001.0636`** — *Release v00.001.0636: Referencias COM, Examinador de Objetos (F2), UserControls en Toolbox y Diseñador Visual.*

---

### 📅 2026-10-21 a 2026-10-28 | Versión 00.001.0637 (Depurador Interactivo, Breakpoints Dinámicos e Ingeniería Inversa)

#### Revisión 00.001.0637 (En Curso / Working Tree Activo)
* **Implementación en el Proyecto**:
  * **Sincronización Dinámica de Puntos de Interrupción (*Breakpoint Line Adjustment*)**:
    * Al insertar o borrar líneas de código antes de un punto de interrupción, el marcador se desplaza automáticamente manteniendo la asociación con la instrucción original (`BreakpointManager`, `BookmarkMargin`, `EditorTabItem`).
    * Sincronización idéntica implementada para Marcadores visuales (`BookmarkManager`).
  * **Despacho de Eventos ActiveX en Tiempo de Ejecución**:
    * Ajustes en `ActiveXRuntimeHost` y `ActiveXEventSink` para garantizar el disparo correcto de eventos en controles de terceros (botones, cuadrículas, combos).
  * **Ingeniería Inversa con Ghidra sobre Binarios Originales de VB6**:
    * Análisis de `VB6.EXE` y `MSVBVM60.DLL` documentado en `GHIDRA_VB6.txt` identificando rutinas clave (`ThunderRT6Main`, `ReadProperties`, `WriteProperties`, `InitProperties`, `IClassFactory2`).
  * **Suite de Pruebas de Depuración Interactiva**:
    * Creación de `InteractiveDebuggerTests.cs`, verificando puntos de interrupción, desplazamiento de líneas y captura de excepciones.
    * **Suite total elevada a 359 pruebas automatizadas pasando al 100%**.
