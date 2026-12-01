# ViBa7-x86 — Registro Histórico de Decisiones Arquitectónicas y de Proyecto (DECISIONS)

> **Propósito del Documento**:  
> Este documento constituye el **Registro Histórico de Decisiones Arquitectónicas (Architectural Decision Records - ADR & Project Pivot Log)** de ViBa7-x86.  
> Registra de forma cronológica por fecha y versión todos los cambios que modificaron la "ruta de viaje", las premisas técnicas iniciales, la pila tecnológica, la nomenclatura, el modelo de licenciamiento y la arquitectura del sistema.

---

## 🗺️ Mapa Visual de Decisiones y Pivotes Clave

```mermaid
flowchart TD
    D1["2026-10-06 (v0.1.0-alpha)<br><b>DEC-001: Pivot Inicial</b><br>De Compilador CLI Rust a IDE Gráfico Moderno"] --> D2["2026-10-09 (v0.2.0-alpha)<br><b>DEC-002 / DEC-003</b><br>C#, WPF, .NET 10 LTS, AvalonEdit<br>Política 'Cero Corrupción' de archivos"]
    D2 --> D3["2026-10-09 (v0.2.0-alpha)<br><b>DEC-004: Nomenclatura</b><br>De 'CodeSMART' a 'Funciones Avanzadas'"]
    D3 --> D4["2026-10-10 (v0.5.0-alpha)<br><b>DEC-005 / DEC-006</b><br>IntelliSense local sin LSP<br>Hot-Run (F5) con Intérprete AST"]
    D4 --> D5["2026-10-11 (v0.8.0 / v00.001.0561)<br><b>DEC-007 / DEC-008</b><br>Compilación PE32 + msvbvm60<br>Versionado formal 00.000.0000 + GPL-3.0"]
    D5 --> D6["2026-10-15 (v00.001.0576)<br><b>DEC-009: LA GRAN BIFURCACIÓN ARQUITECTÓNICA</b><br>Migración a ViBa7-x86 Nativo (4 GB LAA)<br>Anfitrión OLE In-Process + Toolchain Dual Satélite"]
    D6 --> D7["2026-10-17 (v00.001.0576)<br><b>DEC-010: Plan ActiveX 100%</b><br>Implementación de las 6 Fases OLE/COM"]
    D7 --> D8["2026-10-21 (v00.001.0636)<br><b>DEC-011: Referencias y F2</b><br>Object Browser nativo + Branding oficial"]
    D8 --> D9["2026-10-28 (v00.001.0637)<br><b>DEC-012: Depurador e Ingeniería Inversa</b><br>Análisis Ghidra + Breakpoints dinámicos"]
```

---

## 1. Registro Cronológico de Decisiones

---

### 🏛️ DEC-001: Pivot de Compilador CLI en Rust a IDE Gráfico Moderno en C# / WPF
* **Fecha**: 2026-10-06  
* **Versión del Proyecto**: `v0.1.0-alpha`  
* **Estado**: Superado / Aprobado  
* **Contexto**:
  * El proyecto comenzó como un intento de reimplementar un compilador x64 de Visual Basic 6 en lenguaje Rust (`VB6 Open Compiler x64` / `VB6C.exe`), pasando con éxito los Milestones 0 al 8 de análisis léxico y sintáctico con `cargo test`.
* **Problema Identificado**:
  * Un compilador de consola aislado no resolvía la problemática real de la comunidad: el entorno de desarrollo clásico de 1998 (`VB6.EXE`) presenta fallos gráficos severos, incompatibilidad con monitores modernos de alta resolución (High-DPI), carece de soporte de ratón con rueda (*mouse wheel*), y es inestable en Windows 10 y Windows 11 de 64 bits. Los desarrolladores requerían con urgencia un **IDE visual moderno**.
* **Decisión Adoptada**:
  * Se detuvo el desarrollo del compilador monolítico en Rust y se pivotó hacia la construcción de un IDE gráfico moderno en Windows.
* **Consecuencias**:
  * El foco se trasladó a la experiencia visual, la navegación, la preservación de proyectos legados y la ergonomía del desarrollador.

---

### 🏛️ DEC-002: Elección de Pila Tecnológica: C#, WPF y .NET 10 LTS con AvalonEdit
* **Fecha**: 2026-10-09  
* **Versión del Proyecto**: `v0.2.0-alpha`  
* **Estado**: Aprobado ([ADR-001](adr/ADR-001-Architecture-and-Scope.md))  
* **Contexto**:
  * Para desarrollar el nuevo IDE se evaluaron diversas plataformas: WinForms, Avalonia, C++/Win32 puro y C#/WPF.
* **Decisión Adoptada**:
  1. Se seleccionó **C# sobre .NET 10 LTS** para garantizar soporte de largo plazo, alto rendimiento del recolector de basura moderno y acceso directo a APIs nativas de Windows vía P/Invoke.
  2. Se adoptó **Windows Presentation Foundation (WPF)** por su madurez absoluta, soporte de aceleración gráfica por hardware (DirectX), soporte para alojamiento de ventanas nativas (`HwndHost`), renderizado de fuentes subpíxel y capacidades avanzadas de maquetación (*docking*, paneles divididos).
  3. Se integró el componente de edición de código abierto **AvalonEdit** bajo licencia MIT, dotándolo de reglas sintácticas personalizadas para Visual Basic (`VB6.xshd`).
* **Consecuencias**:
  * Desarrollo acelerado y robusto de la interfaz de usuario con fidelidad visual moderna en Windows.

---

### 🏛️ DEC-003: Política Estricta de "Cero Corrupción" y Preservación Quirúrgica de Archivos Legados
* **Fecha**: 2026-10-09  
* **Versión del Proyecto**: `v0.2.0-alpha`  
* **Estado**: Aprobado ([ADR-001](adr/ADR-001-Architecture-and-Scope.md))  
* **Contexto**:
  * Visual Basic 6.0 depende de convenciones de archivo frágiles: páginas de códigos ANSI del sistema (generalmente Windows-1252), saltos de línea CRLF estrictos, cabeceras técnicas `Begin VB.Form...End` no delimitadas claramente del código fuente, y archivos binarios complementarios `.frx` cuyos offsets se referencian por número de byte exacto en el `.frm`.
* **Decisión Adoptada**:
  1. **Separación Quirúrgica (`FrmDocumentHandler`)**: El editor de código nunca expone la cabecera visual al usuario para evitar alteraciones involuntarias; al guardar, recombina atómicamente la cabecera original con el código editado.
  2. **Preservación ANSI (`SafeFileStorage`, `EncodingDetector`)**: No se fuerza silenciosamente la conversión a UTF-8. Se respeta la codificación y los finales de línea preexistentes de cada archivo.
  3. **Preservación Binaria FRX (`FrxResourceFile`)**: Los archivos `.frx` nunca se leen como texto plano. Los offsets y blobs binarios se conservan intactos.
  4. **Guardado Atómico con Backup**: Todo guardado escribe primero a un archivo temporal (`.tmp`) y realiza un intercambio atómico con respaldo para proteger contra cortes de energía o fallos de disco.
* **Consecuencias**:
  * Garantía absoluta de que abrir y guardar un proyecto clásico en ViBa7 no impedirá abrirlo nuevamente en el VB6 original de 1998.

---

### 🏛️ DEC-004: Cambio de Nomenclatura: De "CodeSMART" a "Funciones Avanzadas"
* **Fecha**: 2026-10-09  
* **Versión del Proyecto**: `v0.2.0-alpha` (Commit `bdaef78`)  
* **Estado**: Aprobado  
* **Contexto**:
  * Se diseñaron herramientas de productividad inspiradas en los complementos más reconocidos de VB6 (como CodeSMART de Axialis/Axtive Software).
* **Decisión Adoptada**:
  * Para evitar conflictos de marcas comerciales de terceros, se prohibió el uso del término "CodeSMART" en todo el código fuente, menús, documentación y artefactos, adoptando formalmente la denominación **Funciones Avanzadas** (*Advanced Features*).
* **Consecuencias**:
  * Integridad legal de marca y coherencia en la arquitectura de menús del IDE.

---

### 🏛️ DEC-005: Motor de IntelliSense en Memoria sin Servidor de Lenguaje Externo (LSP)
* **Fecha**: 2026-10-10  
* **Versión del Proyecto**: `v0.5.0-alpha` (Commit `f6c53de`)  
* **Estado**: Aprobado  
* **Contexto**:
  * Se evaluó la creación de un servidor de lenguaje externo (LSP vía JSON-RPC sobre sockets o named pipes) para el autocompletado y análisis semántico.
* **Decisión Adoptada**:
  * Se descartó el servidor externo por la sobrecarga de serialización JSON y latencia al tipear. Se construyó un motor en memoria de alto rendimiento (`VbIntelliSenseService`, `VbControlMemberCatalog`, `VbProcedureCatalog`) integrado directamente en el ciclo de mensajes de AvalonEdit.
* **Consecuencias**:
  * Despliegue instantáneo (< 5 ms) de las ventanas de miembros (<kbd>Ctrl+J</kbd>) e información de parámetros (<kbd>Ctrl+I</kbd>) sin consumo extra de procesos ni retardos en pulsaciones de teclado.

---

### 🏛️ DEC-006: Intérprete AST Directo para Ejecución en Caliente (Hot-Run / F5)
* **Fecha**: 2026-10-11  
* **Versión del Proyecto**: `v0.8.0-preview` (Commit `7f5359f`)  
* **Estado**: Aprobado  
* **Contexto**:
  * En Visual Basic 6 clásico, pulsar <kbd>F5</kbd> lanza la aplicación casi instantáneamente porque el IDE original interpreta P-Code en memoria. Forzar una compilación a binario PE en disco en cada ejecución arruinaba la agilidad característica de VB6.
* **Decisión Adoptada**:
  * Se implementó un motor de ejecución en caliente (`LiveExecutionEngine`) basado en un intérprete directo de árbol sintáctico (AST) (`VbStatementInterpreter`), montando los controles visuales en `LiveFormWindow` y exponiendo proxies interactivos (`LiveControlProxy`).
* **Consecuencias**:
  * Inicio instantáneo de formularios en ejecución con interacción en tiempo real y soporte de la Ventana Inmediata (<kbd>Ctrl+G</kbd>) para evaluar sentencias sin salir de la sesión de depuración.

---

### 🏛️ DEC-007: Compilación Nativa x32 con Enlace Canónico a MSVBVM60.DLL
* **Fecha**: 2026-10-11  
* **Versión del Proyecto**: `v0.8.0-preview` (Commit `4384be7`)  
* **Estado**: Aprobado  
* **Contexto**:
  * Las empresas y desarrolladores con sistemas legados requieren compilar ejecutables binarios autónomos capaces de correr en cualquier instalación de Windows (desde Windows 98 hasta Windows 11) sin exigir la presencia del runtime moderno de .NET.
* **Decisión Adoptada**:
  * Se implementó el generador PE32 nativo enlazando directamente al punto de entrada canónico del runtime del sistema operativo: `msvbvm60.dll!ThunRTMain`, reproduciendo la estructura binaria oficial `VB5!` (`VBHeader`, `ProjInfo`, `ObjectTable`).
* **Consecuencias**:
  * Capacidad de producir ejecutables clásicos 100% idénticos a los generados por el compilador original de Visual Basic 6.0 SP6.

---

### 🏛️ DEC-008: Adopción del Esquema de Versionado Formal `[Major].[Minor].[Revision]` y Licencia GPL-3.0
* **Fecha**: 2026-10-11  
* **Versión del Proyecto**: `v00.001.0561` (Commits `74504f1`, `d0e6b5e`, `3dada28`)  
* **Estado**: Aprobado  
* **Contexto**:
  * Tras alcanzar la versión `v0.8.0-preview`, el proyecto requería formalizar su control de versiones, su propiedad intelectual y su marco de distribución abierta.
* **Decisión Adoptada**:
  1. Se formalizó el esquema de tres grupos numéricos en `AppVersion.cs`:  
     `[Major (2 dígitos)].[Minor / Hitos (3 dígitos)].[Revision / Compilaciones (4 dígitos)]` -> Inició en `00.001.0561`.
  2. Se adoptó oficialmente la licencia **GNU General Public License v3.0 (GPL-3.0)**.
  3. Se establecieron los créditos oficiales de autoría: **David Rojas [Axio.UK]** y la cláusula formal de descargo respecto de Microsoft Corporation.
* **Consecuencias**:
  * Identificación inequívoca de cada compilación y protección de código abierto bajo términos de software libre.

---

### 🏛️ DEC-009: LA GRAN BIFURCACIÓN ARQUITECTÓNICA: Transición a ViBa7-x86 Nativo y Toolchain Satélite Desacoplado
* **Fecha**: 2026-10-15  
* **Versión del Proyecto**: `v00.001.0576` (Commit `535350d`, [ADR-002](adr/ADR-002-ViBa7-x86-Architecture-and-Dual-Compiler.md))  
* **Estado**: Aprobado (Supera la premisa de proceso x64 único de ADR-001)  
* **Contexto Crítico**:
  * Durante el análisis de compatibilidad real con el ecosistema de Visual Basic 6, se evidenció una realidad insoslayable: **el 90% de las aplicaciones comerciales reales dependen de controles ActiveX (`.ocx`) de terceros** (FarPoint Spread, TrueDBGrid, MSComCtl, Sheridan Data Widgets, ActiveReports, etc.) compilados exclusivamente en binarios PE32 de 32 bits, cuyos códigos fuentes fueron destruidos o están perdidos hace décadas.
  * En la arquitectura de Windows, **un proceso de 64 bits NO PUEDE cargar binarios de 32 bits en su espacio de memoria**. Mantener el IDE como un proceso x64 exigía arquitecturas complejas y frágiles basadas en procesos intermedios fuera de proceso (IPC Surrogates), las cuales pierden eventos COM, sufren parpadeos masivos de ventana y no permiten integración OLE In-Place real.
* **Decisiones Adoptadas**:
  1. **Migración a Win-x86 Nativo (.NET 10 LTS x86)**:  
     El proceso del IDE se compila y ejecuta como un binario nativo de 32 bits con la bandera `LARGEADDRESSAWARE` habilitada. En sistemas operativos Windows de 64 bits (el estándar hoy en día), este proceso dispone de **4 GB completos de memoria virtual privada**, eliminando la barrera histórica de los 2 GB de VB6.
  2. **Alojamiento OLE/COM In-Process (`ViBa7.ActiveXHost`)**:  
     Al estar en 32 bits, el IDE carga, dibuja e interactúa directamente en su propio espacio de memoria con cualquier `.ocx` de 32 bits mediante las interfaces canónicas `IOleObject`, `IOleClientSite`, `IOleInPlaceSite` y `IConnectionPoint`.
  3. **Desacoplamiento Estricto del Toolchain (Compiladores Satélites)**:  
     El IDE se desprende de la emisión interna de binarios y adopta el estándar CLI/JSON [TOOLCHAIN_SPEC.md](TOOLCHAIN_SPEC.md):
     * **Compilador x32 (`vbc32.exe`)**: Proyecto independiente para generar binarios PE32 enlazados a `msvbvm60.dll`.
     * **Compilador x64 (`vbc64.exe`)**: Proyecto independiente para compilar proyectos modernos a PE64 con soporte de tipos VBA7 (`LongPtr`, `LongLong`, `PtrSafe`) enlazados a `vbrunt64.dll`.
     * *Nota técnica*: Un proceso de 32 bits en Windows puede iniciar, comunicarse y depurar sin ninguna restricción procesos de 64 bits como `vbc64.exe`.
  4. **Cambio Oficial de Denominación**:  
     El proyecto se renombra oficialmente a **ViBa7-x86** (`ViBa7-x86.slnx`), actualizando todas las referencias en el código fuente de "Visual Basic" a "ViBa7".
  5. **Creación de la Biblioteca `LIBRARY VB6`**:  
     Condensación de bases de datos, especificaciones de la API de Win32, símbolos de `msvbvm60.dll` y 418 módulos de código de muestra con un motor de consulta CLI (`query_library.py`).
* **Consecuencias**:
  * **El salto técnico más importante del proyecto**: desbloqueó el soporte 100% real de controles ActiveX legados en el diseñador visual sin sacrificar la capacidad de emitir ejecutables modernos de 64 bits en el futuro.

---

### 🏛️ DEC-010: Plan de Acción de Paridad ActiveX al 100% (6 Fases Técnicas)
* **Fecha**: 2026-10-17  
* **Versión del Proyecto**: `v00.001.0576` a `v00.001.0600` ([PLAN_IMPLEMENTACION_ACTIVEX_VB6.md](PLAN_IMPLEMENTACION_ACTIVEX_VB6.md))  
* **Estado**: Aprobado y Completado  
* **Contexto**:
  * Con base en la auditoría técnica de `Manual_Tecnico_ActiveX_OCX_IDE_x86.txt`, la compatibilidad ActiveX inicial era de apenas el 42%. Faltaban eventos, persistencia binaria y ejecución interactiva.
* **Decisión Adoptada**:
  * Se aprobó y ejecutó un plan sistemático dividido en 6 fases técnicas:
    1. *Fase 1*: Persistencia de cabeceras `Object =` en `.frm`, streams en `.frx`, `IPersistStreamInit` y licencias `IClassFactory2`.
    2. *Fase 2*: Contenedor OLE extendido (`VBControlExtender`), conversiones HiMetric/Twips y tipos COM (`StdFont`, `StdPicture`, `OLE_COLOR`).
    3. *Fase 3*: Anfitrión de ejecución interactivo `ActiveXRuntimeHost` (`HwndHost`), paso a `Ambient.UserMode = True` y delegación de teclado acelerador.
    4. *Fase 4*: Sumidero dinámico de eventos COM (`ActiveXEventSink`, `IConnectionPointContainer`), mutación `ByRef` e inyección de `Index As Integer`.
    5. *Fase 5*: Manifiestos SxS para Reg-Free COM y motor interactivo de ciclo de vida de `UserControl` (`.ctl`/`.ctx`).
    6. *Fase 6*: Telemetría de bajo nivel (`ActiveXDiagnosticsLogger`), monitor de recursos GDI/USER y balance COM (`ActiveXResourceMonitor`), y batería de estrés de 100 ciclos.
* **Consecuencias**:
  * Elevó la compatibilidad con controles ActiveX de terceros del 42% a un nivel de paridad cercano al 100%, con 349 pruebas automatizadas respaldando la estabilidad del sistema.

---

### 🏛️ DEC-011: Integración Nativa de Referencias COM y Examinador de Objetos (F2)
* **Fecha**: 2026-10-21  
* **Versión del Proyecto**: `v00.001.0636` (Commit `3507a8d`)  
* **Estado**: Aprobado  
* **Contexto**:
  * La inspección de librerías TypeLib y dependencias del proyecto requería herramientas externas como OLE/COM Object Viewer (`oleview.exe`).
* **Decisión Adoptada**:
  * Se incorporaron de forma nativa en la barra de menús del IDE el diálogo de **Referencias COM** (<kbd>Proyecto -> Referencias...</kbd>) y el **Examinador de Objetos** (<kbd>F2</kbd>), con visor estructurado de librerías, clases, métodos, eventos y documentación de parámetros.
* **Consecuencias**:
  * Autonomía total del desarrollador dentro del IDE para consultar e integrar componentes COM registrados en el sistema.

---

### 🏛️ DEC-012: Enfoque de Ingeniería Inversa con Ghidra sobre Binarios Originales de VB6
* **Fecha**: 2026-10-22 a 2026-10-28  
* **Versión del Proyecto**: `v00.001.0637` (`GHIDRA_VB6.txt`)  
* **Estado**: Aprobado  
* **Contexto**:
  * Existen aspectos indocumentados sobre cómo `VB6.EXE` y `MSVBVM60.DLL` gestionan internamente las tablas de eventos, las interfaces de serialización (`InitProperties`, `ReadProperties`, `WriteProperties`), y el despacho de aceleradores de teclado en modo de depuración interactiva.
* **Decisión Adoptada**:
  * Se acordó analizar los binarios históricos de VB6 mediante el descompilador Ghidra para extraer direcciones, constantes y estructuras no documentadas (registradas en `GHIDRA_VB6.txt`), orientadas a alimentar de especificaciones canónicas al depurador interactivo de ViBa7 y a los compiladores satélites.
* **Consecuencias**:
  * Reducción a cero de conjeturas en el desarrollo de la compatibilidad binaria profunda con el runtime clásico.
