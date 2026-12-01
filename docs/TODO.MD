# ViBa7-x86 — Registro Maestro de Tareas Pendientes (TODO)

> **Regla de Gestión de este Documento**:  
> 1. Toda tarea completada **debe ser retirada de este archivo** e incorporada a [ROADMAP.MD](ROADMAP.MD) bajo la fecha y versión correspondiente.  
> 2. Si alguna implementación previa requiere correcciones, ampliaciones o adaptaciones adicionales, **debe registrarse en este documento** en su área respectiva.  
> 3. Las tareas están priorizadas en: `[Alta]` (bloqueante / siguiente hito inmediato), `[Media]` (valor funcional relevante) y `[Baja]` (evolución a largo plazo).

---

## 🎯 Resumen de Prioridades Inmediatas (Sprint Activo)

| Prioridad | Área | Tarea Principal |
| :---: | :--- | :--- |
| **`[Alta]`** | **Depuración Interactiva** | Completar ejecución paso a paso (<kbd>F8</kbd>/<kbd>Shift+F8</kbd>), resaltador de línea en pausa y Ventana de Locales/Inspecciones |
| **`[Alta]`** | **Toolchain Satélite** | Desarrollar el compilador x32 (`vbc32.exe`) CLI con emisión canónica PE32 y enlace a `msvbvm60.dll` |
| **`[Alta]`** | **Consolidación Working Tree** | Empaquetar y confirmar los cambios locales del depurador y elevar versión a `v00.001.0637` |
| **`[Media]`** | **Toolchain Satélite x64** | Implementar compilador x64 (`vbc64.exe`) con tipos VBA7 (`LongPtr`, `PtrSafe`) y runtime `vbrunt64.dll` |
| **`[Media]`** | **Diseñador Visual** | Añadir barra de herramientas de alineación y distribución de controles (Alinear, Centrar, Igualar tamaño) |
| **`[Media]`** | **ActiveX / UserControls** | Compilación de proyectos de tipo UserControl (`Type=Control`) a librerías `.ocx` registradas |
| **`[Baja]`** | **Evolución del Lenguaje** | Extensiones sintácticas opcionales (`Try/Catch`, `Async/Await`, operadores compuestos) sin romper VB6 |

---

## 1. Área: Depuración Interactiva y Experiencia de Debugger en el IDE `[Prioridad Alta]`

- [ ] **Consolidar Working Tree Actual (Versión 00.001.0637)**:
  - [ ] Confirmar los cambios pendientes en `BreakpointManager`, `BookmarkMargin`, `EditorTabItem`, `LiveFormWindow` y `InteractiveDebuggerTests`.
  - [ ] Registrar nuevo tag / release `v00.001.0637` en el repositorio Git.
  - [ ] Resolver advertencias de fin de línea LF/CRLF en el árbol de trabajo.

- [ ] **Control de Flujo de Ejecución Paso a Paso**:
  - [ ] Implementar comando <kbd>F8</kbd> (*Paso a paso por instrucciones / Step Into*): avanza una sentencia e ingresa al cuerpo de subrutinas y funciones llamadas.
  - [ ] Implementar comando <kbd>Shift+F8</kbd> (*Paso a paso por procedimientos / Step Over*): ejecuta la rutina llamada como un único paso sin ingresar a su interior.
  - [ ] Implementar comando <kbd>Ctrl+Shift+F8</kbd> (*Paso a paso para salir / Step Out*): completa la ejecución del procedimiento actual y se detiene en la instrucción siguiente a la llamada.
  - [ ] Implementar comando <kbd>Ctrl+F9</kbd> (*Establecer siguiente instrucción / Set Next Statement*): altera el puntero de ejecución del intérprete a la línea seleccionada por el cursor.
  - [ ] Implementar "Mostrar siguiente instrucción" (*Show Next Statement*): desplaza el editor y sitúa el cursor en la línea en pausa.

- [ ] **Indicador Visual de Pausa en el Editor**:
  - [ ] Flecha indicadora amarilla en el margen izquierdo de AvalonEdit en la línea detenida.
  - [ ] Resaltado de fondo amarillo tenue en la línea completa donde se encuentra el puntero de ejecución.

- [ ] **Ventana de Variables Locales (*Locales Window*)**:
  - [ ] Panel en la zona inferior acoplable que liste automáticamente en tiempo de pausa:
    - Variables del procedimiento activo (nombre, valor actual, tipo de dato).
    - Parámetros formales recibidos.
    - Objeto implícito `Me` y sus propiedades.
  - [ ] Capacidad de editar el valor de una variable directamente desde la celda de la cuadrícula durante la pausa.

- [ ] **Ventana de Inspecciones Rápidas (*Watch Window* / *Quick Watch*)**:
  - [ ] Diálogo de Inspección Rápida (<kbd>Shift+F9</kbd>) para evaluar la expresión bajo el cursor.
  - [ ] Panel persistente de expresiones vigiladas (*Watches*) con contexto de módulo/procedimiento y tipo de vigilancia (Vigilar expresión, Detener cuando sea verdadero, Detener cuando cambie el valor).

- [ ] **Ventana de Pila de Llamadas (*Call Stack* - <kbd>Ctrl+L</kbd>)**:
  - [ ] Diálogo interactivo que liste la secuencia de procedimientos invocados hasta llegar al punto de interrupción actual.
  - [ ] Doble clic en cualquier marco de la pila para posicionar el editor de código en la línea correspondiente preservando el estado de pausa.

---

## 2. Área: Toolchain Satélite Desacoplado: Compiladores x32 y x64 `[Prioridad Alta]`

Conforme a la especificación técnica formal de [TOOLCHAIN_SPEC.md](TOOLCHAIN_SPEC.md):

- [ ] **Compilador x32 Satélite (`vbc32.exe`)**:
  - [ ] Implementación de la herramienta CLI independiente en C++/Rust/C# con contrato JSON de diagnósticos.
  - [ ] Emisión de cabeceras binarias PE32 nativas (i386) con tabla de importaciones enlazando canónicamente a `msvbvm60.dll!ThunRTMain`.
  - [ ] Generación de las estructuras nativas oficiales `VB5!` (`VBHeader`, `ProjInfo`, `ObjectTable`, `CodeBlock`).
  - [ ] Soporte para emisión en P-Code canónico de VB6 y en código máquina nativo (Native Code).
  - [ ] Inclusión automática de manifiestos Reg-Free COM generados por `Vb6ManifestGenerator`.
  - [ ] Validación de compilación ejecutando en Windows XP, Windows 7, Windows 10 y Windows 11 sin frameworks adicionales.

- [ ] **Compilador x64 Satélite (`vbc64.exe`)**:
  - [ ] Implementación de la herramienta CLI independiente para generar ejecutables PE64 nativos (AMD64 / x86-64).
  - [ ] Soporte para la sintaxis extendida de VBA7 / 64-bit:
    - Tipos de datos `LongPtr` (32 bits en x86, 64 bits en x64) y `LongLong` (entero de 64 bits con sufijo `^`).
    - Cláusula `Declare PtrSafe Sub/Function` para invocaciones Win64 API.
    - Directivas condicionales de compilador `#If Win64 Then` y `#If VBA7 Then`.
  - [ ] Enlace al runtime moderno de 64 bits `vbrunt64.dll`.

- [ ] **Integración en el IDE (Diálogo Make EXE)**:
  - [ ] Diálogo unificado "Crear Ejecutable..." (*Make EXE*) con selector de destino:
    - Destino 1: *Ejecutable Clásico VB6 x32 (msvbvm60.dll)* -> invoca `vbc32.exe`.
    - Destino 2: *Ejecutable Moderno x64 (vbrunt64.dll)* -> invoca `vbc64.exe`.
  - [ ] Panel de progreso en tiempo real que interprete los eventos y diagnósticos JSON emitidos en stdout/stderr por el compilador satélite.

---

## 3. Área: Diseñador Visual y Herramientas de Maquetación `[Prioridad Media]`

- [ ] **Barra de Herramientas de Alineación y Distribución**:
  - [ ] Botones de alineación: Alinear a la izquierda, Alinear a la derecha, Alinear arriba, Alinear abajo, Centrar horizontalmente, Centrar verticalmente.
  - [ ] Botones de dimensionamiento uniforme: Igualar ancho, Igualar alto, Igualar ambos.
  - [ ] Botones de distribución: Distribuir horizontalmente (espaciado idéntico), Distribuir verticalmente.
  - [ ] Botones de centrado en formulario: Centrar en formulario horizontalmente, Centrar en formulario verticalmente.

- [ ] **Bloqueo y Seguridad de Controles en Diseño**:
  - [ ] Opción "Bloquear Controles" (*Lock Controls*) en el menú Formato para impedir desplazamientos o redimensionamientos accidentales al hacer clic en formularios densos.
  - [ ] Visualización diferenciada de tiradores de selección cuando los controles están bloqueados (tiradores huecos o atenuados).

- [ ] **Soporte de Controles de Acceso a Datos**:
  - [ ] Renderizado y propiedades para el control clásico `Data Control` (`VB.Data`).
  - [ ] Soporte de vinculación de datos en tiempo de diseño (`DataSource`, `DataField`).

---

## 4. Área: Componentes ActiveX, UserControls y Persistencia Avanzada `[Prioridad Media]`

- [ ] **Compilación de UserControls a `.ocx`**:
  - [ ] Permitir que proyectos con `Type=Control` en el `.vbp` compilen directamente a un archivo binario `.ocx` de 32 bits.
  - [ ] Emisión de la TypeLib interna embebida en el recurso del `.ocx` con interfaces `_UserControl` e interfaces de eventos fuente (`__UserControl`).

- [ ] **Soporte UI-Active en Diseño para Controles Complejos**:
  - [ ] Permitir que controles compuestos como `SSTab` (Microsoft Tabbed Dialog Control) admitan cambiar de pestaña activa directamente en el diseñador visual haciendo clic sobre la pestaña, alojando controles específicos en cada pestaña.
  - [ ] Edición in-place de celdas o encabezados en controles de cuadrícula (`MSFlexGrid`, `DataGrid`).

- [ ] **Fuentes de Iconos Personalizadas en UserControls**:
  - [ ] Soporte robusto en tiempo de ejecución para UserControls que utilicen fuentes tipográficas vectoriales no estándar (`Icofont`, `FontAwesome`) mediante GDI+ sin parpadeos (*anti-flicker double buffering*).

---

## 5. Área: Evolución del Lenguaje ViBa (Retrocompatible) `[Prioridad Baja / Futuro]`

Conforme a la Sección 3 de [INFORME_COMPARATIVO_Y_PLAN_VB6_VS_VIBA7.md](INFORME_COMPARATIVO_Y_PLAN_VB6_VS_VIBA7.md):

- [ ] **Manejo Estructurado de Excepciones (`Try / Catch / Finally`)**:
  - [ ] Soporte opcional de bloques `Try...Catch ex As Exception...Finally...End Try` conviviendo pacíficamente en el mismo módulo con `On Error GoTo`.

- [ ] **Concurrencia Asincrónica (`Async` / `Await`)**:
  - [ ] Soporte de rutinas marcadas con `Async Sub` / `Async Function` para llamadas de red, disco o bases de datos sin bloquear el hilo principal STA del formulario.

- [ ] **Azúcar Sintáctica de Productividad**:
  - [ ] Inicialización en línea de variables (`Dim count As Long = 0`).
  - [ ] Operadores aritméticos compuestos (`+=`, `-=`, `*=`, `/=`).
  - [ ] Parámetros nombrados opcionales simplificados.

---

## 6. Área: Empaquetado, Distribución y Asistentes `[Prioridad Baja]`

- [ ] **Asistente de Empaquetado e Instalación (*Package & Deployment Wizard*)**:
  - [ ] Escaneo automático de todas las dependencias DLL y OCX del proyecto `.vbp`.
  - [ ] Generación automática de empaquetados portables con manifiesto Reg-Free COM (sin requerir permisos de administrador para instalar).
  - [ ] Exportación de scripts de instalador para Inno Setup o WiX Toolset (MSI).
