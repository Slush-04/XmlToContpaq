# Bitácora de Cambios - XmlToContpaqi

## En desarrollo
- **Control de contabilización por UUID (nueva pestaña)**:
  - Cruza los CFDI listados del ADD con los **asientos guardados** y las **exportaciones a TXT**
    registradas por esta aplicación para el cliente activo.
  - Marca cada comprobante como **Pendiente**, **Exportado** o **Contabilizado**, señala UUID
    repetidos en el ADD o exportados varias veces y avisa cuando faltan Referencia/Observación.
  - Incluye filtros por estado y texto, resumen de conteos, exportación a CSV, copia de UUIDs y
    detalle con doble clic.
  - No requiere credenciales de SQL ni lee pólizas directamente de CONTPAQi: «Contabilizado»
    significa que existe un asiento guardado en esta app (aún debe cargarse el TXT en CONTPAQi).
- **Importador de empresas: ocultar carpetas huérfanas**:
  - El listado de empresas de CONTPAQi permite **Ocultar carpeta** cuando una carpeta sigue en
    `C:\Compac\Empresas` pero CONTPAQi ya no la muestra (por ejemplo, una carpeta vacía).
  - No se borra nada: la ruta se guarda en
    `%LOCALAPPDATA%\XmlToContpaqi\contpaq_empresas_ocultas.txt` y deja de aparecer también en
    los selectores de empresa.
  - El botón **Ver ocultas (N)** muestra cuántas hay y permite restaurarlas todas.
- **Menú Dashboard & CFDIs retirado**:
  - La aplicación abre en Generador de Pólizas; el selector de carpeta queda en Configuración y el listado de comprobantes en el Visor XML.
  - Se eliminó la tabla y los contadores exclusivos del Dashboard, manteniendo el escaneo de XML para las demás funciones.
  - Los índices históricos de `--tab` siguen abriendo la misma sección útil.
- **Metadatos ADD integrados al exportar desde el Contabilizador**:
  - Se retiraron la pestaña y los botones independientes de Metadatos ADD.
  - Al final de Exportar TXT se pregunta si se desean añadir referencia y observaciones;
    No exporta sin cambios y Sí abre la captura.
  - Los asientos generados desde XML guardan sus UUID para ofrecer la captura de la
    referencia y observaciones del visor ADD, separadas de la referencia del movimiento TXT.
- **Conciliación bancaria contra auxiliar CONTPAQi**:
  - Se compara el estado de cuenta con el reporte auxiliar de CONTPAQi en Excel, CSV o TXT.
  - Señala movimientos conciliados, diferencias por revisar y registros que aparecen solo en una fuente.
  - Las facturas CFDI quedan como sugerencia opcional por importe y fecha.
  - Permite elegir la cuenta contable del auxiliar, inspeccionar el texto del PDF, clasificar importes y exportar la conciliación a CSV.
  - Los PDF escaneados requieren OCR y no se procesan en esta primera versión.

## Versión 3.7.2 (4 de Diciembre de 2026)
- **Panel de asientos guardados ahora es desplegable**:
  - La lista de asientos del periodo dejó de ocupar la columna derecha de forma permanente.
  - Se abre y cierra con el nuevo botón **Asientos** de la barra superior (o con la **✕** del
    panel); mientras está cerrado, la tabla de movimientos usa todo el ancho.
  - Conserva el filtro por periodo, el resumen de cargos/abonos y el doble clic para cargar un
    asiento; al cargarlo, el panel se cierra para dejar limpia el área de trabajo.

## Versión 3.7.1 (4 de Diciembre de 2026)
- **El origen del Visor ya muestra las empresas del ADD aunque no haya favoritas**:
  - Si `add_empresas_favoritas` está vacío, **FUENTE DE XML** y **Configuración → Origen de los
    XML del Visor** listan todas las empresas con documentos que reporta el ADD, en lugar de
    dejar solo «Carpeta del proyecto».
  - La lista se consulta en segundo plano (no bloquea la ventana), se ordena por nombre y se
    reutiliza durante la sesión; **Recargar ADD** en el editor de favoritas la vuelve a pedir.
  - En cuanto se marcan favoritas, los combos vuelven a mostrar solo esas empresas.
  - Si la empresa guardada ya no existe en el ADD, se regresa a la carpeta del proyecto.

## Versión 3.7.0 (3 de Diciembre de 2026)
- **El Visor XML concentra la búsqueda de facturas y el origen de los comprobantes**:
  - El Visor ahora tiene la barra **BUSCAR FACTURA** (RFC, razón social, monto, tolerancia,
    dirección «Me pagaron / Yo pagué» y tipo de CFDI) con el mismo scoring de la pestaña
    retirada: RFC 50, nombre 30 e importe 20. El grid se ordena por **Score** y muestra el
    motivo de la coincidencia.
  - **FUENTE DE XML** en el Visor: **Carpeta del proyecto** o una **empresa favorita del ADD**.
    La lista de documentos del ADD se lee con `SearchDocumentMultipleValues` (orden Fecha
    descendente, paginado y filtrado por periodo en cliente), sin descargar todos los XML.
  - Al contabilizar desde el ADD se descargan solo los XML marcados para leer subtotal, IVA y
    conceptos reales.
  - Filtro por columna **Total** con `=`, `>`, `<` y rangos (`100-500`).
- **Empresas favoritas del ADD**:
  - Nuevo editor **Favoritos…** (Visor y Configuración) para marcar empresas; al abrir el
    Visor solo aparecen las favoritas, no las 163 empresas del ADD.
  - Configuración guarda `xml_origen` y `add_empresas_favoritas` en SQLite.
- **Visor XML · detalle y generación**:
  - **Ver detalle** y **Abrir XML** descargan el XML del ADD cuando el comprobante no está en
    disco, así se muestran conceptos, subtotal e IVA reales.
  - **Generar movimientos** toma solo las filas visibles y marcadas con el filtro o la búsqueda
    activa; una búsqueda ya no arrastra comprobantes ocultos.
  - Con una búsqueda activa no se marcan automáticamente todas las coincidencias; si solo hay
    una, se marca para agilizar.
- **Referencia y Observaciones al final, al exportar**:
  - Tras confirmar la vista previa de pólizas, si hay XML con UUID se abre el diálogo para
    capturar **Referencia/Observación**, elegir empresa del ADD y **Guardar y exportar**, u
    **Omitir y exportar** sin modificar el ADD.
  - `AddTrabajo.Observacion` ahora se respeta al escribir (`ProcesarAsync`), en lugar de
    sobrescribirse siempre con PROVISION/TRANSFERENCIA.
- **Script SACI**:
  - `tools/ActualizarMetadatosADD.ps1` agrega `-ListarDocumentos` (con `-Desde`, `-Hasta`,
    `-MaxRows`, `-MaxPaginas` y `-TiempoMaxSeg`) y `-ObtenerXmls` (por `-GuidDocuments`).
  - En empresas con cientos de miles de documentos el listado por periodo estima el índice por
    fecha y se detiene al agotar el tiempo máximo, reportando `incompleto` con un aviso para
    elegir un periodo más reciente en lugar de recorrer todo el historial.
- Se retira la pestaña **Buscar Factura** de la barra lateral: su función vive en el Visor.

## Versión 3.6.0 (30 de Noviembre de 2026)
- **Contabilizador con barra de herramientas de iconos compactos**:
  - La referencia de CONTPAQi se usó solo para ordenar y dimensionar las herramientas:
    una barra superior de **iconos con etiqueta**, agrupada por tipo de acción.
  - Acciones de la barra: **Guardar · Borrar · Copiar · Imprimir | Guardar plantilla ·
    Plantillas | ADD · Facturas XML · Exportar TXT**. **Guardar** queda resaltado como
    acción principal y cada botón muestra su descripción emergente.
  - Se conserva el resto del panel como estaba: **encabezado claro** con Fecha, Tipo,
    Número y Concepto, fila de **parámetros** (plantilla, modo de generación y cuenta de
    cuadre), **tabla de movimientos** con buscador de cuentas y **columna derecha** con el
    filtro de periodo y los asientos guardados.
  - El pie vuelve a mostrar el resumen **C / A / CUADRA** y las sumas de **CARGOS,
    ABONOS y DIFERENCIA** alineadas con la tabla.
  - **Imprimir** abre la vista previa del asiento y **Plantillas** reúne nueva, editar,
    cargar y capturar montos sin factura.
  - El diseño se mantiene monocromático y funciona en modo claro y oscuro.

## Versión 3.5.0 (27 de Noviembre de 2026)
- **Contabilizador reorganizado como flujo guiado**:
  - Barra superior con el flujo completo: elegir **plantilla**, **Nueva… / Editar…**, elegir el
    **modo al generar**, la **cuenta de cuadre** y el botón **Cargar facturas (Visor de XML)…**.
  - **Plantillas de cualquier tipo** con el nuevo editor unificado: **Manual** (líneas libres con
    cuenta, cargo/abono, concepto y referencia) o **Provisión desde facturas (XML)** (cargo gasto
    + IVA + abono al proveedor con detección por nombre).
  - **Tres modos de generación** (selector en la barra): un asiento por factura, un solo asiento
    con todos los movimientos, o una póliza por proveedor.
  - **Cuenta de cuadre** configurable: los movimientos sin cuenta de proveedor se abonan a la
    cuenta de cuadre en lugar de omitirse, y quedan marcados con **⚠ cuadre** en la lista de
    asientos. La cuenta se recuerda por cliente.
  - **Sin factura**: «Sin factura: capturar montos…» carga los movimientos de la plantilla, pide
    el importe de cada uno y genera la póliza lista para exportar.
- **Visor de XML dentro del Contabilizador** (ya no está en la barra lateral):
  - Se abre como ventana desde el Contabilizador. Concentra los XML de varias carpetas y los ya
    cargados en el ADD, con **buscador por columna** (cajas de filtro directamente bajo los
    títulos), filtros de periodo/origen y búsqueda general.
  - **Detalle en ventana emergente**: con **doble clic** sobre un XML (o con **Ver detalle**) se
    abre una ventana con pestañas **Resumen / Conceptos / XML**, en lugar del panel lateral.
  - La plantilla, el modo y la cuenta de cuadre se toman del Contabilizador y solo se muestran
    como referencia en el visor; ya no se duplican como opciones aquí.
  - Genera los movimientos con esos valores y los deja en el Contabilizador.
- Se retira la pestaña «Visor de XML» de la barra lateral (ya integrada al Contabilizador) y la
  antigua «Copiadora XML», reemplazada por este flujo.

## Versión 3.4.0 (27 de Noviembre de 2026)
- **Contabilizador · trabajo por periodos**:
  - Nuevo selector **PERIODO** que filtra los asientos guardados por mes (por ejemplo
    «Septiembre 2026»), con el resumen de cargos/abonos y el conteo de asientos sin cuadrar
    de cada mes. Al abrir se muestra el mes más reciente con movimientos.
  - Cada asiento guarda su **periodo** (`yyyy-MM`), derivado de la fecha. La exportación TXT
    exporta **lo que está a la vista**: el periodo elegido o todos si se selecciona
    «Todos los periodos». El nombre sugerido del TXT incluye el periodo
    (`asientos_2026-09.txt`).
  - La **copiadora** también filtra por periodo y, al recibir XML del visor, respeta el mes
    elegido; al generar, el Contabilizador salta al periodo de los asientos creados.
  - Migración automática de SQLite: columna `periodo` en `asientos` (los asientos anteriores
    se rellenan solos a partir de su fecha).
- **Nuevo visor de XML (pestaña «Visor de XML»)**:
  - Concentra en un solo lugar los CFDI de **varias carpetas** (se agregan y quitan con
    «Agregar carpeta…»; la lista se guarda por cliente) y los **XML ya cargados** en el
    sistema/ADD (casilla «XMLs ya cargados (índice del sistema / ADD)»).
  - Filtros por **periodo**, **tipo** (Ingreso/Egreso/Pago/Nómina/Traslado), **origen** y
    búsqueda por serie-folio, emisor, RFC o receptor. Sin duplicados (se deduplica por UUID).
  - **Detalle del XML** al seleccionar: emisor/receptor con RFC, fecha, moneda, método y
    forma de pago, subtotal/IVA/total, la tabla de **conceptos** y el **contenido completo
    del XML** en un panel monoespaciado.
  - Acciones: **Enviar a Copiadora…** (abre la copiadora con los XML seleccionados y
    preseleccionados), **Enviar UUID a Metadatos ADD**, **Abrir XML** y **Copiar UUID**.
- La búsqueda de XML del sistema y el escaneo de carpetas ya recorren subcarpetas.

## Versión 3.3.0 (27 de Noviembre de 2026)
- **Copiadora de XML · provisiones de proveedores**:
  - Nuevo botón **«Copiadora XML (provisiones)…»** en el Contabilizador. Carga los XML de
    la carpeta del cliente (incluye subcarpetas como `2026-09/EMITIDAS` y `RECIBIDAS`),
    permite filtrar recibidas/facturas y genera **un asiento por CFDI**.
  - Las **plantillas XML** guardan tipo de póliza, cuenta de cargo (gasto), cuenta de IVA
    acreditable y cuenta de abono. La cuenta de abono puede ser fija o **detectarse por
    similitud con el nombre del emisor** del XML (tolerante a acentos, orden de palabras y
    errores de captura; umbral 60 %). Se incluye la plantilla de ejemplo
    **PROVISION TODO PARA EL CONTROL DE PLAGAS**.
  - Estructura del asiento: cargo al gasto por el subtotal, cargo al IVA acreditable y
    abono al proveedor por el total. Si un proveedor no tiene cuenta, el XML **no genera
    asiento** (evita abonar a una cuenta ajena) y se avisa en pantalla.
  - En la tabla de XML se puede corregir la cuenta de abono por renglón, crear la subcuenta
    del proveedor en el catálogo interno y abrir el XML de origen.
  - Migración automática de SQLite: columnas nuevas en `plantillas` (`tipo`, `cuenta_cargo`,
    `cuenta_iva`, `cuenta_abono`, `detectar_proveedor`, `tipo_pol`) y `observacion` en
    `asientos`, sin perder datos.
- **Referencia y observaciones antes de exportar**:
  - Al exportar el TXT del Contabilizador se abre un diálogo para capturar **Referencia**
    (máx. 10) y **Observaciones** (máx. 100), aplicables a **todos los asientos** o
    **uno por uno**. La referencia se escribe en el campo Referencia del movimiento y la
    observación se agrega al concepto del encabezado y de cada movimiento.
- La búsqueda de XML del sistema (`EscanearXmls`) ahora puede recorrer subcarpetas.

## Versión 3.2.0 (25 de Noviembre de 2026)
- **Contabilizador · captura manual de pólizas más rápida**:
  - Nuevo **buscador de cuentas** sobre la tabla de movimientos: al escribir código o
    nombre se despliega la lista de coincidencias del catálogo; con **Enter**, doble clic o
    clic se inserta la cuenta en la línea actual (o se agrega una nueva si ya tenía cuenta).
    Admite navegación con flechas ↑/↓ y cierre con Esc.
  - La tabla de movimientos ahora muestra las columnas **No.** (consecutivo automático),
    **Nombre** (nombre de la cuenta, se completa solo al capturar el código) y
    **Referencia** (editable, por línea).
  - La **fecha** del asiento ahora es un selector con **calendario desplegable** (formato
    `dd/MM/aaaa`), con estilo acorde al tema claro/oscuro.
  - Se agregó la fila **SUMAS IGUALES** al pie de la tabla, alineada con las columnas de
    Cargo y Abono, además del indicador **DIFERENCIA** y el aviso CUADRA / NO CUADRA.
  - Las líneas nuevas siempre se **insertan debajo de la línea actual** (buscador, botón
    Agregar o Enter en la última fila).
  - **Doble clic** (o clic derecho) sobre un movimiento abre su menú de opciones:
    Editar movimiento, Insertar línea abajo, Duplicar línea y Eliminar línea. La edición
    abre la ventana **Movimiento** estilo CONTPAQi con cuenta, nombre, cargo/abono,
    referencia, concepto y sumas iguales.
  - **Supr** o **Retroceso** sobre una línea piden confirmación antes de eliminarla.
  - La **Referencia** de cada línea se guarda en asientos y plantillas y, si está capturada,
    se usa en el TXT de CONTPAQi (si no, se conserva el folio como antes).
  - Migración automática de la base SQLite: agrega la columna `referencia` a
    `asiento_lineas` y `plantilla_lineas` sin perder los asientos existentes.

## Versión 3.1.0 (23 de Noviembre de 2026)
- **Limpieza profunda y reestructuración del proyecto**:
  - Código fuente organizado modularmente en carpetas claras: `Models/`, `Services/` y `UI/`.
  - Eliminación de archivos temporales de pruebas antiguas en la raíz (`prueba_solcom.*`, `uuids.*`).
  - Depuración de compilaciones viejas y ejecutables antiguos (`publish/`, `bin/Release`, `obj/Release`).
  - Reubicación de ejemplos de catálogo CONTPAQi a `tools/` y retiro de carpetas de prueba (`empresas/`).
  - Depuración de documentación técnica obsoleta en texto plano (`DOCUMENTACION_TECNICA.txt`) que ya fue reemplazada por la documentación Markdown actual.
  - Actualización integral de `.gitignore` para prevenir ruido de archivos generados en tiempo de ejecución.
- **Correcciones de estabilidad y lógica**:
  - Corrección de cálculo de IVA real mediante el nodo `<cfdi:Impuestos>` para soportar CFDIs con descuentos o retenciones.
  - Corrección en asignación de plantillas en el Contabilizador para distinguir Cargo y Abono.
  - Corrección en pólizas de Diario para respetar la clasificación automática y manual por reglas.
  - Prevención de fuga de objetos GDI (`Font`) en eventos `CellFormatting` de cuadrículas mediante fuentes cacheadas.
  - Optimización a $O(1)$ en la verificación de folios unificados en cuadrícula.
  - Protección y sanitización de consultas en `DbService.ObtenerConteo`.

## Versión 3.0.1 (17 de Noviembre de 2026)
- **Decisión de plataforma documentada** (solo documentación, sin cambios de código):
  - Se evaluó a fondo si cambiar de lenguaje o de framework de interfaz. Veredicto:
    **seguimos en C# + WinForms** y el paso inmediato es **migrar a .NET 10 LTS**.
  - Motivo urgente: **.NET 8 dejó de tener soporte el 10-nov-2026** (la semana pasada) y el
    proyecto compila contra `net8.0-windows`. Hoy ya no hay parches de seguridad para el runtime
    que ejecutan los clientes.
  - Nuevo documento **`DECISION_TECNOLOGIA.md`** con: métricas reales del código, 8 opciones
    evaluadas (WinForms, WPF, WinUI 3, Avalonia, MAUI, Python/Qt, híbrido Blazor, web), matriz
    ponderada, riesgos y plan por etapas.
  - Matriz (1-5): **WinForms + .NET 10 = 4.85** · híbrido Blazor en WinForms = 4.05 (no adoptado)
    · WPF = 3.70 · Avalonia 12 = 3.18 · web = 2.85 · WinUI 3 = 2.70 · Python + Qt = 2.20 ·
    MAUI = 2.18.
  - Se corrigió la medición anterior: son **21 archivos `.cs` y 10 521 líneas** (6 853 de interfaz
    y 3 573 de lógica), no 30 archivos/9 500 líneas; **1** dependencia NuGet y **0** pruebas.
  - Riesgo del retarget medido contra el código: **no usamos** `Clipboard`, `OnClosing`,
    `ContextMenu`/`MainMenu`/`DataGrid`/`StatusBar`/`ToolBar` ni `BinaryFormatter`, que son las
    APIs que .NET 10 marca obsoletas. Solo hay que revisar visualmente el `StatusStrip`.
  - `README.md`: aviso de fin de soporte, requisito del SDK, enlace al documento y estructura
    del proyecto actualizada.

## Versión 3.0.0 (17 de Noviembre de 2026)
- **Tipografía replanteada (legibilidad en 1366×768)**:
  - La escala global `Tema.Escala` vuelve a **1.0**. Estaba en `0.81`, lo que dejaba textos por
    debajo de 8 pt (ilegibles) a cambio de "que todo cupiera".
  - Tablas: texto de celda **9 pt**, alto de fila **31 px**, cabecera **8.5 pt** y **38 px**.
  - Listas: **9.5 pt** con renglones de **30 px**. Árbol del catálogo: **9.5 pt**, **26 px**.
  - Botones y navegación: **9.5 pt** (activo en negritas). Etiquetas de sección en 8–8.5 pt.
  - La fuente sigue siendo Segoe UI; el espacio se recupera con la barra auto-ocultable, no
    encogiendo el texto.
- **Barra lateral auto-ocultable (patrón de riel con hover)**:
  - En reposo la barra es un **riel de iconos de 56 px**; al pasar el cursor se expande a
    **224 px** con animación de ancho (~15 ms por paso) y se contrae sola **550 ms** después
    de que el cursor sale. El patrón se tomó de VS Code, Photoshop, Obsidian y Aecos.
  - La detección se hace **muestreando la posición del cursor** cada 120 ms, no con
    `MouseLeave`: al pasar sobre los controles hijos el panel dispara `MouseLeave` y la barra
    se cerraría a media interacción.
  - En modo riel se ocultan logotipo, cliente y etiquetas; aparece un **monograma "X"** y cada
    icono muestra su nombre en un **tooltip**. Al expandir, los tooltips se ocultan para no
    dejar recuadros vacíos sobre el contenido.
  - **Chincheta** junto al logotipo (rellena = barra fija, contorno = auto) y atajo **Ctrl+B**.
    La preferencia se guarda en `%LOCALAPPDATA%\XmlToContpaqi\barra_lateral.txt` (`fija`/`auto`);
    por omisión la barra queda fija como antes.
  - Al elegir una sección con la barra automática, la barra se retira y no se reabre hasta que
    el cursor salga del área y vuelva al riel.
- **Navegación con iconos**:
  - `NavButton` ahora admite **icono + etiqueta** (Segoe MDL2 Assets) y un modo compacto
    centrado; la etiqueta completa se conserva para el tooltip y la accesibilidad.
  - Iconos por sección: casa, documento, contacto, embudo (reglas), engrane (configuración),
    lista de verificación (contabilizador), biblioteca (catálogo), etiqueta (ADD), lupa (buscar).
  - Se corrigió el botón de fijar, que quedaba fuera del recorte por el `Padding` del panel:
    ahora se recoloca contra el borde derecho real en cada cambio de ancho.
- **Modo oscuro en la barra de estado**:
  - El conmutador **◐ Modo oscuro / ☀ Modo claro** se movió del encabezado al extremo derecho
    de la barra de estado, como enlace, para liberar espacio horizontal en el encabezado.
- **Catálogo de cuentas**:
  - Columna del árbol **280 → 320 px** y botón **Importar CONTPAQi** 160 → 176 px.
  - El árbol dibujaba el texto dentro de `e.Bounds` (ancho de la etiqueta calculada), así que
    los nombres se cortaban a media tarjeta; ahora se pinta la **fila completa** y el texto usa
    el ancho real del árbol, con selección de fila completa.
- **Contabilizador**:
  - Se separaron las etiquetas de captura (`FECHA`, `FOLIO`, `TIPO`, `CONCEPTO`): con la escala
    1.0 se encimaban sobre el campo siguiente.
- **Nota de plataforma (revisión de lenguaje)**:
  - El proyecto **no usa Python**: son 21 archivos C# sobre **.NET 8 + WinForms** (10 521 líneas).
    La decisión pendiente no es "Python vs otro lenguaje" sino "WinForms vs WPF/WinUI/Avalonia".
    El análisis completo está en `DECISION_TECNOLOGIA.md` (ver 3.0.1).
  - Se mantiene WinForms: la app ya funciona, no hay dependencias exóticas y una reescritura de
    interfaz no aportaría valor contable. La vía para leer el catálogo sin archivo sería el
    **SDK de Contabilidad** (x86, requiere CONTPAQi instalado y licenciado), por lo que se
    conserva la importación por archivo, incluido el exporte nativo `cuentas.txt`.

## Versión 2.9.2 (13 de Noviembre de 2026)
- **Catálogo de cuentas jerárquico y expandible**:
  - La lista plana de cuentas mayor se reemplazó por un **árbol** (`TreeView`) que despliega
    subcuentas y **subcuentas de las subcuentas**, hasta el último nivel del exporte.
  - Al seleccionar una cuenta, la tabla de la derecha muestra **toda su rama** (la cuenta y todas
    sus descendientes), no solo los hijos directos.
  - El buscador recorre todos los niveles y la tabla conserva el orden por código.
  - La expansión de cualquier nivel y la selección se **conservan** al recargar el catálogo
    (agregar, editar, guardar o importar).
  - La columna **Código** es de solo lectura; al guardar se conservan el padre y el nivel
    originales, de modo que editar una subcuenta no la convierte en mayor.
  - **Agregar subcuenta** usa la cuenta seleccionada en el árbol y crea el hijo en nivel + 1.
  - **Eliminar** borra la cuenta y **toda su descendencia** (consulta recursiva en SQLite), sin
    dejar cuentas huérfanas.
  - Validado con el catálogo de SOLCOM: 57 raíces, 753 nodos, rama de CUENTES con 400 cuentas
    (incluye `11050100006`), borrado recursivo de 35 cuentas de una rama.

## Versión 2.9.1 (13 de Noviembre de 2026)
- **Soporte al exporte nativo de cuentas de CONTPAQi (ancho fijo)**:
  - El catálogo exportado desde CONTPAQi Contabilidad (`cuentas.txt`, registros `C` con código
    de 11 dígitos) ahora se reconoce automáticamente, sin convertirlo a CSV.
  - Se leen código, nombre y **cuenta padre** de sus posiciones fijas, por lo que la jerarquía
    queda exacta (cuenta mayor → subcuenta → subcuenta).
  - Se omiten las líneas auxiliares `F`/`RF` (cuenta y referencias de flujo de efectivo) sin
    afectar el catálogo contable.
  - Validado con el archivo de SOLCOM: **753 cuentas**, 57 mayores, 696 subcuentas, 0 padres
    faltantes y acentos/ñ correctos (archivo Windows-1252).
  - El diálogo de importación indica que también acepta el exporte nativo de CONTPAQi.

## Versión 2.9.0 (13 de Noviembre de 2026)
- **Clientes vinculados a las empresas de CONTPAQi**:
  - Nuevo botón **Empresas CONTPAQi** en el selector de clientes: detecta las carpetas de empresa
    que usa CONTPAQi Contabilidad (`C:\Compac\Empresas`, `directorio.base` de `Contpaq.properties`
    o la carpeta que elijas), permitiendo importarlas como clientes en lote.
  - Cada fila permite **editar el nombre y el RFC** antes de importar; las empresas ya vinculadas
    se muestran como tales y no se duplican.
  - El RFC se **sugiere automáticamente** cruzando el nombre de la carpeta con el catálogo del ADD,
    tolerando acentos, truncamiento y sufijos societarios. Es opcional y siempre editable.
  - Nuevo campo `ClienteInfo.CarpetaContpaq` en `clientes.json`: guarda solo la ruta de la empresa.
    **La carpeta de CONTPAQi nunca se copia, modifica ni elimina**; al borrar un cliente solo se
    eliminan sus datos internos.
  - Alta manual de clientes (`EditarClienteForm`) con selector de empresas detectadas, botón
    **Examinar…** y validación de carpetas inexistentes o ya vinculadas a otro cliente.
  - El selector de clientes muestra el RFC y la ruta de CONTPAQi del cliente seleccionado y permite
    buscar por carpeta.
  - La barra lateral muestra la empresa vinculada (clic para abrirla) y **Configuración & Datos**
    incluye una tarjeta para vincular/cambiar la empresa, abrir su carpeta o detectar más empresas.
- **Guardado del TXT con diálogo cada vez**:
  - `Generar TXT` (F9) y la exportación del **Contabilizador** ahora abren un `SaveFileDialog`
    en cada ejecución, iniciando en la carpeta de la empresa CONTPAQi vinculada.
  - El nombre sugerido se conserva (`polizas_importar.txt`, `asientos_importar.txt`) y se mantiene
    la vista previa de pólizas antes de escribir el archivo final.

## Versión 2.8.0 (12 de Noviembre de 2026)
- **Modo oscuro / nocturno con conmutador en vivo**:
  - Nuevo botón **◐ Modo oscuro / ☀ Modo claro** en la barra superior del `MainForm` y en el selector de clientes.
  - Atajo de teclado **Ctrl+T** para alternar el tema sin buscar el botón.
  - El cambio se aplica **al instante** a todas las ventanas abiertas: sidebar, encabezado, tablas, tarjetas, botones, listas, barra de estado y diálogos.
  - La preferencia se **guarda** en `%LOCALAPPDATA%\XmlToContpaqi\tema.txt` y se restaura al abrir la app.
  - Si el usuario nunca ha elegido un tema, la app **respeta el modo de Windows** (`AppsUseLightTheme`).
- **Paleta oscura monocromática** (carbón profundo + tinta clara):
  - `Papel` / tarjetas `#101010`, `Superficie` `#181818`, `Superficie2` `#1F1F1F`, `Borde` `#3A3A3A`.
  - Texto principal `#EDEDED`, texto secundario `#D4D4D4`, atenuado `#929292`.
  - Los bordes fuertes y acentos pasan de negro a blanco para conservar el alto contraste editorial.
- **Arquitectura del tema**:
  - `Theme.cs` ahora resuelve los roles de color contra dos paletas (clara/oscura) en lugar de constantes fijas.
  - `Tema.CambiarModo()` / `Tema.AlternarModo()` reaplican el tema a `Application.OpenForms`.
  - Traducción por **rol de color** (no por luminancia): un fondo `Papel` sigue siendo `Papel` al cambiar de modo, evitando inversiones accidentales.
  - Estilos por fila/columna/celda de los `DataGridView` también se traducen al cambiar el tema.
  - Las líneas decorativas (`Tema.LineaInferior`) resuelven su color en cada repintado.

## Versión 2.7.0 (12 de Noviembre de 2026)
- **Nueva pestaña "🔎 Buscar Factura" (conciliación con el estado de cuenta)**:
  - Ya no es necesario anotar el folio junto al movimiento bancario: se captura el RFC, el monto y la razón social que trae el estado de cuenta y la app busca la factura entre los XML indexados.
  - **No interpreta el PDF del banco**; evita lecturas erróneas y funciona con cualquier banco.
  - Monto con **tolerancia configurable** (por defecto ±$1.00) y aceptación de formatos `1,160.00`, `1.160,00`, `$1,160` y `1160`.
  - **Dirección del movimiento**: `Me pagaron → cliente (receptor)` o `Yo pagué → proveedor (emisor)`; también puede buscar en ambos.
  - Filtros opcionales por **tipo de CFDI** (Ingreso, Egreso, Pago, Traslado) y **rango de fechas**.
  - Resultados ordenados por **Score** (RFC 50, nombre 30, monto 20) con explicación de la coincidencia; a igual puntaje gana la factura de ingreso, luego el importe exacto y luego la más reciente.
  - Selección múltiple y **doble clic** para enviar; botón **Enviar a Metadatos ADD** que precarga los UUID en la pestaña del ADD.
  - Botones **Abrir XML** y **Re-escanear XMLs**.
  - Tabla de resultados ajustada para caber sin desplazamiento horizontal: UUID completo en tipografía monoespaciada, columnas Score, Coincidencia, Serie/Folio, Fecha, Tipo, Contraparte, Total y Concepto; el texto recortado se ve completo en el *tooltip*.
  - El contador de **XML indexados** se actualiza al entrar a la pestaña y después de cada escaneo, y muestra la carpeta vigilada en el *tooltip*.
  - La columna **Coincidencia** indica de qué lado del CFDI salió la contraparte (emisor o receptor) y solo lista los criterios que realmente explicaron el hallazgo (si el RFC coincide, no repite el nombre).
- **Índice de XML enriquecido**:
  - `CfdiInfo` ahora guarda `RfcReceptor`, `NombreEmisor`, `NombreReceptor`, `TipoComprobante`, `Moneda`, `MetodoPago`, `FormaPago` y `Fecha`.
  - Comparación de nombres tolerante a acentos, puntuación y sufijos societarios (`S.A. de C.V.`, `S. de R.L.`, etc.).
  - Deduplicación por UUID y desambiguación de serie/folio repetidos para no perder comprobantes en la búsqueda.

## Versión 2.6.0 (11 de Noviembre de 2026)
- **Importación del catálogo de cuentas desde CONTPAQi**:
  - Nuevo botón **Importar CONTPAQi** en la pestaña **Catálogo de Cuentas** y en **Mapeo RFC**.
  - El diálogo acepta archivos CSV/TXT/TSV exportados de CONTPAQi o cuentas pegadas directamente desde Excel (`Ctrl+V`), e incluso permite arrastrar el archivo.
  - Detección automática de columnas (`Cuenta`, `Código`, `Nombre`, `Descripción`, `Naturaleza`, `Nivel`, `Padre`) y de separadores (tabulador, `;`, `,`, `|`).
  - Reconstrucción automática de la jerarquía cuenta mayor/subcuenta por prefijo del código (`1101` → `1101-0001`) y cálculo de nivel.
  - Naturaleza inferida por el primer dígito cuando el archivo no la trae, heredada del padre en subcuentas.
  - Vista previa con casilla **Incluir** por cuenta, resumen de mayores/subcuentas y advertencias de lectura.
  - Opción **Reemplazar todo el catálogo actual** (predeterminada) o fusión con el catálogo existente.
- **Cuentas disponibles en toda la app**:
  - Autocompletado `código · nombre` en las columnas de cuenta de pólizas, mapeo por RFC, reglas de clasificación y contabilizador.
  - Al confirmar una celda se guarda solo el código, para que el TXT de CONTPAQi conserve el formato correcto.
  - El catálogo en memoria se refresca al importar, al guardar cambios del catálogo y al cambiar de cliente.

## Versión 2.5.2 (3 de Noviembre de 2026)
- **Reducción de Tipografía en un 10% adicional**:
  - Escala tipográfica global ajustada a `0.81F` con piso de legibilidad mínima en 7.0pt para garantizar máxima nitidez y confort visual en pantallas estándar.
  - Altura de filas en tablas (`DataGridView`) reducida de 32px a 28px y cabecera de 40px a 34px, permitiendo ver más renglones simultáneamente sin scroll excesivo.
  - Botones y navegación lateral ajustados a proporciones compactas elegantes.
- **Eliminación Total de Fondos Negros en Cuadros y Botones ("Sin Fondo, Solo Bordes Negros")**:
  - Todos los botones principales y secundarios ("GENERAR TXT CONTPAQi", "Guardar Reglas", "Entrar", "Guardar asiento", "Confirmar y Exportar", etc.) ahora tienen fondo blanco limpio (`Papel`), texto negro nítido (`Tinta`) y bordes negros sólidos (2px en botones principales, 1px en secundarios).
  - Eliminado el fondo negro de la barra lateral (`_sidebar`); ahora utiliza fondo blanco con línea divisoria vertical negra de 1px a la derecha.
  - En la ventana de previsualización (`PreviewPolizasForm`), se eliminó el fondo negro del visor de texto TXT (`txtCrudo`), de las cabeceras de tabla y del resaltado de comprobantes duplicados.
  - Selector de clientes, catálogo, contabilizador y tarjetas KPI configurados con fondo blanco y bordes negros definidos.
- **Pulido y Optimización de Interfaz**:
  - Eliminación de artefactos y recortes redondeados en bordes de botones.
  - Corrección de advertencias del compilador C# (`0 Advertencias, 0 Errores`).
  - Actualización sincronizada de los binarios ejecutables en la carpeta `publish/`.

## Versión 2.5.1 (3 de Septiembre de 2026)
- **Corrección de Excepción al Capturar Serie-Folio**: Se integró la columna oculta `ConceptoMov` en el `DataGridView` de pólizas para que el acceso directo por nombre de columna `row.Cells["ConceptoMov"]` no arroje la excepción `ArgumentException: No se pudo encontrar la columna denominada ConceptoMov`.
- **Esquema de Botón 'Agregar Póliza'**: Se alineó el número de parámetros de inserción de fila en `btnAdd` con el esquema de 15 columnas del `DataTable`.

## Versión 2.5.0 (3 de Septiembre de 2026)
- **Auto-activación inmediata de la Segunda Fila (y subsecuentes) al escribir Serie-Folio**:
  - Al ingresar o editar un Serie-Folio en cualquier fila del Grid, si el CFDI tiene 2 o más conceptos, el sistema genera de forma instantánea la segunda fila (y las demás si tiene más movimientos).
  - La fila 2 muestra automáticamente los mismos datos: `Serie-Folio`, `Fecha`, `Folio Póliza`, `Total CFDI`, `Receptor` y `Cta Banco`.
  - La columna `SubTotal` y `Concepto Movimiento` muestran con precisión el importe y descripción del Movimiento 1 en la primera fila, y del Movimiento 2 en la segunda fila para distinguir claramente de qué movimiento se trata cada uno.
- **Selección Múltiple de Celdas y Filas (Estilo Excel)**:
  - `MultiSelect = true` activado en el Grid de Pólizas.
  - Ahora puedes arrastrar el cursor para seleccionar múltiples celdas y filas a la vez.
  - **Borrado Masivo con tecla Supr / Delete**: Presionar la tecla `Supr` o `Delete` borra instantáneamente el contenido de todas las celdas seleccionadas sin tener que hacerlo 1 por 1.
  - Se agregó también la opción *"🗑️ Borrar contenido de celdas seleccionadas (Supr / Delete)"* en el menú contextual de clic derecho.
- **Corrección Definitiva del Menú Desplegable de Reglas**:
  - Se aumentó el ancho visual de la columna de Regla a 210px y el ancho del desplegable a 420px.
  - Se enlazó el evento `EditingControlShowing` para forzar que el control nativo `ComboBox` siempre despliegue a 420px de ancho y hasta 15 filas visibles sin truncar ningún texto.

## Versión 2.4.0 (3 de Septiembre de 2026)
- **Apartado de Configuración para Registro Multi-Concepto**:
  - Se agregó en la pestaña **Configuración** el módulo: *Registro de Facturas con Varios Conceptos / Movimientos*.
  - **Opción 1**: Cargo global a Cta. Banco por el total del CFDI y desglose de abonos por cada concepto individual (`Cta. Ingreso Mov 1`, `Cta. Ingreso Mov 2`, ...).
  - **Opción 2**: Parejas por movimiento contable: `Cargo Banco Mov 1` - `Abono Ingreso Mov 1`, seguido de `Cargo Banco Mov 2` - `Abono Ingreso Mov 2`, etc.
  - La preferencia se almacena en SQLite y se aplica de inmediato al generar el archivo TXT para CONTPAQi®.
- **Menú Contextual Rápido tipo Excel (Click Derecho)**:
  - **Rellenar celda hacia abajo (Ctrl+D estilo Excel)**: Copia el valor de la celda actual hacia abajo o sobre las celdas seleccionadas.
  - **Asignar fecha de HOY a todas las filas**: Permite capturar las fechas de todo el lote con un solo clic.
  - **Copiar esta Fecha a toda la columna**: Replica la fecha de la celda activa a todas las demás filas.
  - **Renumerar Folios consecutivamente**: Asigna números 1, 2, 3... correlativos manteniendo unificados los movimientos del mismo CFDI.
  - **Aplicar Regla a filas seleccionadas**: Replica la regla elegida a múltiples filas a la vez.
  - **Re-expandir conceptos de XMLs**: Botón para forzar la expansión de conceptos en caso de añadir nuevos XMLs.
- **Cambio de Regla Instantáneo**: Al cambiar de regla en el menú desplegable del Grid, se ejecuta inmediatamente `CommitEdit` aplicando el cambio de cuenta contable y diario al instante.
- **Desglose de Movimiento Limpio**: El campo de concepto superior muestra únicamente el texto del concepto normal correspondiente a la fila activa sin prefijos ni concatenaciones forzadas.

## Versión 2.3.0 (3 de Septiembre de 2026)
- **Multi-filas automáticas para XMLs con varios conceptos**: Cuando un XML contiene 2 o más conceptos (ej. Cuota + Curso/Aportación), el sistema ahora genera **filas individuales e independientes en el Grid** para cada concepto (compartiendo Serie-Folio y Folio de Póliza).
- **SubTotal e Importe por Concepto en Grid**: Se agregó la columna visible `SubTotal` para mostrar con exactitud el importe que corresponde a cada movimiento/concepto individual.
- **Clasificación y Regla por Concepto**: Cada fila individual evalúa su propia regla y cuenta contable en base a su descripción específica (`ConceptoMov`), permitiendo asociar cuentas de ingreso distintas a cada concepto de un mismo XML.
- **Corrección del Desplegable de Regla**: Se amplió el ancho del menú desplegable (`DropDownWidth = 320px`, ancho de columna `190px`) para que el número, nombre y detalles de las reglas ya no aparezcan cortados.
- **Generación de TXT Unificada**: El archivo de exportación para Contpaqi genera un único cargo a bancos por el total del CFDI y desglose individual de abonos por cada concepto/cuenta en la misma póliza.
- **Migración de Base de Datos**: Actualización transparente de la tabla `polizas` a clave primaria compuesta `(serie_folio, concepto_idx)`.

## Versión 2.2.0 (2 de Septiembre de 2026)
- **Carpeta de respaldo:** `backup_20260827_131436/`
- **Archivos respaldados:** `AppService.cs`, `MainForm.cs`, `DbService.cs`, `Models.cs`, `Program.cs`

---

## Historial de Versiones y Modificaciones

### [2026-09-02 13:30] - Soporte Multi-Conceptos por XML, Unificación por Folio de Póliza, Columna Regla, Selector Global de Tipo e Importador Masivo de Series

**Requerimientos Atendidos:**
1. **Detección y desglose de múltiples conceptos en un mismo XML:** Anteriormente solo se leía el primer concepto de la factura. Ahora se detectan todos los conceptos del CFDI (ej. Cuota y Curso), generando asientos independientes con sus respectivos importes y cuentas resueltas dentro de la misma póliza.
2. **Unificación de múltiples XML bajo el mismo Folio de Póliza:** Si dos o más facturas comparten el mismo número de póliza, se agrupan en CONTPAQi bajo un solo encabezado `P`, unificando fecha y concepto de póliza, pero manteniendo los movimientos individuales y la asociación de los UUIDs de cada factura.
3. **Reemplazo de la columna "Tipo" por "Regla":** Se eliminó la columna "Tipo" de la tabla y se incorporó la columna "Regla" (desplegable). Al seleccionar una regla manualmente, se actualizan de inmediato Cta. Ingreso, Diario y Concepto de Póliza.
4. **Tipo de Póliza Global:** Se incorporó un selector global en la barra de herramientas superior (`1 · Ingreso`, `2 · Egreso`, `3 · Diario`) persistido en SQLite para definir el tipo de todo el lote a exportar.
5. **Importador Masivo de Series-Folio:** Botón "📁 Importar Series" que permite cargar un archivo `.txt`/`.csv` o pegar una lista copiada de Excel para importar y numerar automáticamente las pólizas.

**Archivos Modificados:**
- `Models.cs`: Nueva clase `CfdiConcepto`, propiedad `Conceptos` en `CfdiInfo` y `ReglaId` en `PolizaRow`.
- `AppService.cs`: Extracción de todos los `<cfdi:Concepto>` en `EscanearXmls`, agrupación por `FolioPol` y emisión de movimientos multi-concepto en `GenerarTxt`.
- `DbService.cs`: Migración para columna `regla_id` y persistencia de `tipo_pol_global`.
- `MainForm.cs`: Columna `Regla` en DataGridView con auto-relleno reactivo, selector global de tipo, diálogo de importación de series, banner inferior con desglose de conceptos múltiples y resaltado de pólizas unificadas.
- `PreviewPolizasForm.cs`: Reflejo del tipo global y detalle de cantidad de conceptos por factura.

---

### [2026-08-28 12:15] - Edición Manual de "Cta. Ingreso" y Almacenamiento Persistente

**Requerimiento:**
Poder modificar la cuenta de ingreso directamente en la celda de la tabla principal para casos especiales que requieran ajuste manual, y que este cambio persista (no se sobrescriba) y se exporte al TXT final.

**Solución Implementada:**
1. **Modificación de Base de Datos (`DbService`):**
   - Agregada columna `cta_ingreso` a la tabla `polizas` de SQLite.
   - Modificado `ObtenerPolizas()` y `GuardarPolizaInternal()` para cargar y guardar este valor.
2. **Propiedad en Modelo (`Models.PolizaRow`):**
   - Agregada propiedad `CuentaIngreso` para enlazar los datos.
3. **Comportamiento en la UI (`MainForm`):**
   - La columna **Cta. Ingreso** ahora es **editable** (deja de ser de sólo lectura).
   - En `RefrescarCalculadosYMetricas()`, si la celda ya tiene una cuenta manual asignada, se conserva y no se sobrescribe con la regla dinámica. Para volver a forzar la regla, basta con borrar el contenido de la celda.
4. **Generador del CONTPAQi TXT (`AppService`):**
   - `GenerarTxt` prioriza `poliza.CuentaIngreso` sobre la cuenta resuelta dinámicamente por la regla.

---


**Cambio:**
- Se modificó el valor visual que se carga en la columna **Cta. Ingreso** de la tabla de pólizas principal en `MainForm.cs`.
- Anteriormente mostraba la cuenta con su nombre descriptivo en paréntesis (ej. `41-15-00-000-000 (SEMINARIOS)`).
- Ahora muestra **únicamente el número de cuenta** (ej. `41-15-00-000-000`), mejorando la legibilidad, compactando la tabla y asemejándolo a la columna **Cta. Banco**.

---


**Requerimiento y Caso de Uso:**
En conceptos de CFDI mixtos como:
`"CURSO SEMINARIO - TALLER PREVENCION EN LAVADO DE DINERO 2026, CUOTA NORMAL, ASOCIADA DE OTRA FEDERADA..."`
La regla de *CURSOS IMPARTIDOS DE OTRAS FEDERADAS* ganaba por tener 3 coincidencias (`CURSO`, `OTRA`, `FEDERADA`) contra 2 de *SEMINARIOS* (`SEMINARIO`, `CURSO`), aunque conceptualmente toda factura que contenga la palabra *"SEMINARIO"* debe ir a la cuenta de *SEMINARIOS*.

**Solución Implementada:**
1. **Sintaxis de Exclusión con `!` (`Models.ReglaConfig`):**
   - Cualquier palabra clave que inicie con `!` (ej. `!SEMINARIO`, `!TALLER`) es tratada como una **regla de exclusión**.
   - Si la descripción del XML contiene dicha palabra (con límites de palabra `\b` y sin acentos), la regla es **descartada automáticamente**, permitiendo que gane la regla correspondiente.
2. **Filtrado en el Motor de Scoring (`AppService.EvaluarTodasLasReglasDetallado`):**
   - Evalúa las exclusiones antes de sumar puntaje.
3. **Visibilidad en el Simulador de Reglas (`MainForm`):**
   - El simulador ahora muestra claramente si una regla fue descartada y por qué: `🚫 CURSOS IMPARTIDOS ASOCIADOS DE OTRAS FEDERADAS (Excluida por !SEMINARIO)`.

---


**Requerimiento:**
Anteriormente, el botón "⚡ Auto-completar Conceptos" solo llenaba los campos que estuvieran completamente vacíos (`Length == 0`). Si el usuario modificaba o agregaba nuevas reglas de clasificación, presionar el botón no aplicaba los cambios sobre las pólizas existentes, obligando a borrar las filas y reimportar desde cero.

**Cambios implementados:**
- `MainForm.cs` (`AutoCompletarConceptos`):
  - Ahora re-evalúa siempre todas las pólizas contra las reglas vigentes en memoria/base de datos.
  - Actualiza automáticamente el **Diario**, el **Concepto de Póliza** y el **Concepto del Movimiento** según la regla ganadora actual.
  - Guarda de inmediato los cambios en SQLite y refresca la tabla visual sin necesidad de borrar filas ni reiniciar el escaneo.

---

### [2026-08-28 10:30] - Corrección Crítica: Coincidencia por Límites de Palabra (Word Boundaries) y Desempate Inteligente

**Problema reportado:**
Un concepto con *"CUOTA NORMAL, ASOCIADO"* era clasificado erróneamente en *"NO ASOCIADOS"* porque la palabra `"NORMAL"` contiene la subcadena `"NO"` (`NO` + `RMAL`). Al evaluar como subcadena simple (`Contains`), `"NO"` hacía match falso sumando un punto indebido. Además, palabras repetidas en la configuración de la regla (ej: `CURSO,CURSO`) inflaban el puntaje.

**Solución técnica implementada:**
1. **Límites de Palabra (`\b`) en `AppService.ContienePalabraClave()`:**
   - La búsqueda de palabras clave ahora utiliza expresiones regulares con límites de palabra (`\bPALABRA\b`).
   - `"NO"` solo coincide si es una palabra independiente (rodeada de espacios, puntuación o signos como comas, dos puntos, guiones), **nunca** dentro de palabras como `"NORMAL"`, `"INNOVACIÓN"`, `"NOCHE"`, etc.
   - Soporta tanto palabras individuales como frases compuestas (ej: `"NO ASOCIADO"`, `"NO ASOCIADOS"`).
2. **Deduplicación de Palabras Clave (`Models.ReglaConfig.Palabras`):**
   - Se aplicó `.Distinct(StringComparer.OrdinalIgnoreCase)` para evitar que palabras repetidas en una regla sumen puntos duplicados.
3. **Desempate Jerárquico Inteligente (`EvaluarTodasLasReglas`):**
   - 1º **Puntaje DESC:** Mayor número de palabras clave coincidentes.
   - 2º **Porcentaje de Cobertura DESC:** Proporción de la regla satisfecha (ej. 2 de 3 palabras [66%] le gana a 2 de 4 palabras [50%]).
   - 3º **Caracteres Coincidentes DESC:** Prioriza palabras o frases más largas/específicas.
   - 4º **Orden ASC:** Prioridad manual configurada.

---

### [2026-08-28 10:10] - Detector de UUIDs Duplicados y Probador Interactivo de Reglas en Tiempo Real

#### 1. 🛡️ Detector de UUIDs Duplicados e Historial de Exportaciones (Punto 1)
**Objetivo:** Evitar que un usuario exporte facturas/CFDIs que ya fueron previamente enviados a CONTPAQi®, previniendo duplicación de pólizas contables.
- **Base de Datos (`DbService.cs`):**
  - Nueva tabla `historial_exportaciones` que guarda UUID fiscal, Serie-Folio, Receptor, Total, Fecha/Hora de exportación y archivo TXT generado.
  - Métodos `RegistrarExportacion()`, `ObtenerHistorialExportaciones()`, `ObtenerMapaUuidsExportados()` y `LimpiarHistorialExportaciones()`.
- **Vista Previa (`PreviewPolizasForm.cs`):**
  - Columna dedicada **"Historial"** que marca con `⚠️ Ya exportada (fecha)` en fondo ámbar o `✨ Nueva`.
  - Banner de advertencia superior en color ámbar cuando se detectan facturas duplicadas en el lote.
  - Botón interactivo `"✔ Confirmar y Re-exportar TXT"` / `"✔ Confirmar y Exportar TXT"`.
- **Configuración (`MainForm.cs`):**
  - Card de administración del historial con conteo en vivo de UUIDs registrados y botón para limpiar historial si se desea empezar de cero.

#### 2. 🧪 Probador & Simulador de Reglas en Tiempo Real (Punto 3)
**Objetivo:** Permitir probar cualquier concepto de factura y ver en vivo qué regla gana por scoring de palabras clave antes de procesar XMLs reales.
- **Lógica Central (`AppService.cs`):**
  - Nuevo método `EvaluarTodasLasReglas(descripcion, reglas)` que calcula el puntaje para todas las reglas y las ordena por coincidencia descendente y prioridad.
- **Interfaz Gráfica (`MainForm.cs`):**
  - Panel superior en la pestaña **⚡ Reglas Clasificación** con entrada de texto multiline y tarjeta de resultados en vivo (`TextChanged`).
  - Muestra: Regla ganadora 🏆, cuenta de ingreso asociada, diario, concepto de póliza sugerido, chips/badges verdes con cada palabra clave coincidente (`✓ PALABRA`), y desglose de reglas competidoras secundarias.
  - Alerta en color ámbar cuando un texto no coincide con ninguna regla (indicando que usará la cuenta por defecto).

---

### [2026-08-28 09:45] - Algoritmo de Scoring para Clasificación por Palabras Clave
**Problema reportado:**
El algoritmo anterior usaba "primera coincidencia gana": si una descripción contenía la palabra "CURSO", se asignaba la primera regla que tuviera "CURSO" entre sus palabras clave, sin considerar que otra regla con más palabras coincidentes fuera más específica.

**Ejemplo del problema:**
- Descripción XML: *"CURSO INTEGRACION DEL SBC: CASOS PRACTICOS ESPECIALES, CUOTA NORMAL, ASOCIADA DE OTRA FEDERADA..."*
- Regla A (4 palabras): `CURSO,ASOCIADO,ASOCIADOS` → "CURSOS IMPARTIDOS ASOCIADOS"
- Regla B (8 palabras): `CURSO,ASOCIADO,ASOCIADOS,OTRA,FEDERADAS,OTRAS,FEDERADA` → "CURSOS IMPARTIDOS ASOCIADOS DE OTRAS FEDERADAS"
- **Antes:** Se asignaba Regla A (primera coincidencia)
- **Después:** Se asigna Regla B (tiene más palabras coincidentes = mayor puntaje)

**Algoritmo de scoring implementado (`ResolverReglaPorScoring`):**
1. Para cada regla, se cuentan cuántas de sus palabras clave aparecen en la descripción del XML.
2. Gana la regla con **más coincidencias** (mayor puntaje).
3. En caso de empate, gana la de **menor Orden** (mayor prioridad).
4. Si ninguna regla tiene al menos 1 coincidencia, devuelve `null`.
5. La búsqueda es **insensible a mayúsculas y acentos/diacríticos** (ej: "INTEGRACIÓN" coincide con "INTEGRACION").

**Cambios implementados:**
- `Models.cs`: Nuevo record `ResultadoRegla` con la regla ganadora, palabras coincidentes y puntaje.
- `AppService.cs`:
  - Nuevo método central `ResolverReglaPorScoring()` con algoritmo de scoring.
  - Nuevo método `NormalizarTexto()` para búsqueda insensible a acentos.
  - `ResolverCuentaIngreso()`, `ResolverRegla()` y `ResolverDiario()` ahora delegan al scoring.
  - `GenerarTxt()` refactorizado: eliminada lógica duplicada de búsqueda de cuenta (líneas 343-351), ahora usa `ResolverRegla()`.
- `MainForm.cs`:
  - Columna **Estado** ahora muestra la regla aplicada: `✓ NOMBRE_REGLA (N palabras)` en verde, `Regla: NOMBRE` en azul, `Sin regla` en naranja.
  - `AutoCompletarConceptos()` muestra un resumen detallado: cuántas pólizas clasificó cada regla.
  - `RefrescarCalculadosYMetricas()` usa el nuevo scoring para retroalimentación visual precisa.

---

### [2026-08-27 13:15] - Corrección de Error de Diario en CONTPAQi y Soporte de Esquema
**Problema reportado:**
Al importar el archivo `polizas_importar.txt` en CONTPAQi ("Cargar Pólizas"), la bitácora arrojaba el error:
> *"El diario debe ser de tipo de póliza (Líneas 6, 12, 18...)"*

**Causa raíz técnica:**
1. En CONTPAQi Contabilidad, los Diarios Especiales tienen dos clasificaciones:
   - **De póliza:** Solo se puede asignar al encabezado de la póliza (Línea `P`).
   - **De movimiento:** Solo se puede asignar a los movimientos de la póliza (Línea `M`).
2. El generador anterior enviaba el código del diario (ej. 208) tanto en el encabezado `P` como en cada renglón `M`. Al ser un diario "De póliza", CONTPAQi rechazaba los movimientos por tener un diario incompatible.
3. Se verificó el esquema oficial directo en `C:\Compac\Empresas\Esquemas\Contpaq\CT_EST_Poliza_NG.xls`:
   - El encabezado `P` lleva el `IdDiario` (ej. 208) con longitud 10.
   - Los movimientos `M` deben llevar `0` en su campo `IdDiario` para no causar conflicto de tipo de diario.

### [2026-08-27 14:15] - Panel Superior del Concepto del XML / Movimiento
- Se incorporó un **panel superior ancho** en el Generador de Pólizas (justo arriba de la tabla) que muestra en texto completo el **Concepto del XML / Movimiento** de la póliza seleccionada.
- Este panel permite leer el texto completo sin que se recorte en las celdas y editarlo directamente con sincronización en vivo a la base de datos y al archivo TXT de CONTPAQi.
- La tabla de pólizas se reordenó siguiendo la disposición solicitada: `Serie-Folio`, `Fecha`, `Folio`, `Diario`, `Tipo`, `Receptor`, `Total`, `IVA`, `Cta. Ingreso`, `Concepto Póliza`, `Cta. Banco`, `Estado`.

---

### [2026-08-27 14:00] - Soporte Diferenciado: Concepto de Póliza vs Concepto de Movimiento
**Requerimiento:**
1. **Concepto de Póliza (Encabezado `P`):** Se toma de las Reglas de Clasificación (`ConceptoPoliza`, ej: *INGRESO POR CURSOS IMPARTIDOS-ASOCIADOS*).
2. **Concepto de Movimiento (Línea `M`):** Se toma del Concepto del XML / Receptor, visible y editable en la tabla del Generador de Pólizas.

**Cambios implementados:**
- `Models.cs`: Se agregó `ConceptoMov` a `PolizaRow`.
- `DbService.cs`: Migración `ALTER TABLE polizas ADD COLUMN concepto_mov TEXT NOT NULL DEFAULT ''` y actualización de queries CRUD.
- `AppService.cs`: `GenerarTxt` ahora escribe en la línea `P` el Concepto de Póliza (o el de la regla) y en la línea `M` el Concepto de Movimiento personalizado.
- `MainForm.cs`: Grid de Pólizas reorganizado mostrando "Concepto Movimiento (XML)" y "Concepto Póliza" de forma editable y clara.
- `PreviewPolizasForm.cs`: Vista previa actualizada con ambas columnas.

---

### [2026-08-27 13:25] - Solución Definitiva de Asignación de Diario en CONTPAQi
**Análisis de Capturas de CONTPAQi (Póliza de ejemplo):**
Al revisar las capturas reales de una póliza en CONTPAQi:
1. **Encabezado de la Póliza (`P`):** El campo `Diario de pólizas` está en **blanco / 0**.
2. **Movimiento 1 (Banco Santander / Gasto):** El campo `Diario` tiene el código del diario (ej. `238` o `208`), que es un diario clasificado como `De movimiento`.
3. **Movimientos 2 y 3 (Ingreso / IVA):** El campo `Diario` va en **blanco / 0**.

**Ajuste en `AppService.cs`:**
- Línea `P` (Encabezado): Siempre envía `0` en `IdDiario` (`PadRight(10)`).
- Línea `M` (Movimiento 1 - Banco o Gasto): Lleva el `IdDiario` configurado por regla (ej. `208` o `238`).
- Líneas `M` subsiguientes (Ingreso, IVA, Proveedor): Llevan `0`.

---

### [2026-08-27 12:40] - Autocompletado de Conceptos y Datos por Reglas de Clasificación
- Se agregó el campo `ConceptoPoliza` a la entidad `ReglaConfig` y tabla `reglas`.
- Se agregó la columna visual "Concepto Póliza" en la pestaña de Reglas de Clasificación.
- Se implementó `ResolverRegla` para que el botón "⚡ Auto-completar Conceptos" asigne automáticamente el Diario, la Cuenta de Ingreso y el Concepto de póliza según las palabras clave del CFDI XML.
