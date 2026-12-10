# XmlToContpaqi — Generador de Pólizas TXT para CONTPAQi® Contabilidad

## Interfaz gráfica

El programa es una aplicación de Windows Forms. Solo ejecuta `XmlToContpaqi.exe` (no requiere abrir consola).

**Atajos principales:**

| Tecla | Acción |
|---|---|
| F5 | Escanear XMLs y recargar datos |
| F9 | Generar TXT para CONTPAQi |
| Ctrl+S | Guardar todos los cambios en base de datos |
| Ctrl+T | Alternar modo claro / modo oscuro |
| Ctrl+B | Fijar la barra lateral o volverla auto-ocultable |
| Ctrl+F | Enfocar la búsqueda de la tabla en las primeras cuatro secciones |
| Esc | Limpiar la búsqueda cuando el campo tiene el foco |

### Detalles de la interfaz

La navegación resalta la sección activa con un acento azul en ambos temas. Las tablas
distinguen sus encabezados y los controles muestran el foco al navegar con el teclado.
Las tarjetas del resumen y el selector de carpeta se ajustan al ancho de la ventana;
si un importe no cabe, pasa el cursor sobre él para consultar el valor completo.

El selector de clientes separa las acciones de administración de «Abrir cliente»,
muestra el número de coincidencias y explica cuándo no hay resultados. Puedes buscar,
pasar a la lista con la flecha abajo y abrir la selección con Enter.

**Pestañas (barra lateral izquierda, con iconos monocromos):**

- **Generador de Pólizas** — Tabla editable de pólizas con auto-completado por reglas
- **Mapeo RFC** — Mapeo de cuentas contables por RFC del emisor
- **Reglas de Clasificación** — Reglas de palabras clave con **simulador en tiempo real**
- **Configuración & Datos** — Carpeta XML, BD SQLite, historial de exportaciones, guía CONTPAQi
- **Contabilizador** — Barra de iconos (Guardar, Borrar, Copiar, Imprimir, plantillas, Facturas XML, Asientos y Exportar TXT), encabezado del asiento, tabla de movimientos, panel desplegable de asientos guardados por periodo y exportación del TXT
- **Catálogo de Cuentas** — Catálogo jerárquico importado de CONTPAQi (mayores y subcuentas)
- **Conciliación bancaria** — compara movimientos de un estado PDF contra el auxiliar de CONTPAQi, señala diferencias y sugiere CFDI de forma opcional
- **Control de contabilización** — cruza los CFDI de una empresa del ADD con los asientos y exportaciones TXT de esta app para marcar pendientes, exportados y contabilizados
- **Visor XML** (dentro del Contabilizador → **Facturas XML**) — busca facturas por RFC, monto y razón social, elige entre la carpeta del proyecto o una empresa favorita del ADD y contabiliza los XML

La aplicación abre en **Generador de Pólizas**. La carpeta XML se cambia desde **Configuración & Datos** y los comprobantes se revisan desde **Contabilizador → Facturas XML**.

Al generar, el programa valida cada fila (fecha, folio, tipo, que exista el XML) y muestra la lista exacta de errores antes de crear el TXT.

### Conciliación bancaria: estado PDF contra auxiliar de CONTPAQi

Abre **Conciliación bancaria** en la barra lateral. Carga el estado bancario PDF y el reporte **Movimientos, auxiliares del catálogo** de CONTPAQi exportado a Excel `.xlsx`, CSV o TXT. La app extrae movimientos del PDF e importa el auxiliar; compara fecha, importe y sentido (depósitos contra cargos a la cuenta bancaria, retiros contra abonos), y muestra **Conciliado**, **Revisar**, **Sólo estado de cuenta** o **Sólo CONTPAQi**. Las diferencias de hasta cinco días se proponen como coincidencias por revisar. Puedes corregir los retiros y depósitos extraídos y exportar la conciliación completa a CSV.

Activa **Sugerir CFDI** para buscar posibles facturas por importe y fecha entre los XML ya cargados. Es una referencia opcional: puede haber pagos parciales, agrupados o facturas fuera del periodo. La comparación principal sigue siendo banco contra auxiliar.

La extracción del estado funciona con PDF que contienen texto seleccionable; los estados escaneados como imagen necesitan OCR. Los formatos bancarios varían; si no se encuentran movimientos, **Ver texto extraído** ayuda a revisar el contenido y ajustar el formato. El auxiliar Excel debe incluir encabezados reconocibles como Fecha, Concepto, Cargo y Abono.

### Control de contabilización por UUID

Abre **Control de contabilización** en la barra lateral, elige una empresa del ADD y un periodo, y pulsa **Analizar ahora**. La app lista los CFDI del ADD y los cruza contra la base local del cliente activo:

- **Pendiente** — no tiene asiento guardado ni TXT exportado en esta app.
- **Exportado** — ya se generó un TXT, pero no hay un asiento guardado.
- **Contabilizado** — existe al menos un asiento guardado en esta app que incluye el UUID.

El reporte señala UUID repetidos en el ADD, comprobantes exportados varias veces, asientos duplicados y facturas a las que les falta Referencia u Observación en el ADD. Puedes filtrar por estado o texto, exportar a CSV, copiar los UUID y ver el detalle con doble clic.

**Importante:** esta comparación usa los asientos y el historial de esta aplicación, no lee las pólizas directamente de CONTPAQi. Que un CFDI aparezca como **Contabilizado** significa que ya se guardó el asiento aquí; todavía hay que cargar el TXT en CONTPAQi. Para leer pólizas reales se necesitaría un usuario SQL de solo lectura o el SDK de CONTPAQi.

### Barra lateral auto-ocultable

La barra lateral funciona como un **riel de iconos** de 56 px. Al pasar el cursor sobre
ella se despliega (224 px) sobre el contenido con una animación de 180 ms y se contrae
tras 220 ms fuera de la barra. Las tablas conservan su tamaño durante la transición,
evitando saltos y repintados costosos. En modo riel cada
icono muestra su nombre en un tooltip.

- La **chincheta** junto al logotipo (o **Ctrl+B**) fija la barra para que no se oculte.
  Chincheta rellena = fija; contorno = auto-ocultable.
- La preferencia se guarda en `%LOCALAPPDATA%\XmlToContpaqi\barra_lateral.txt` (`fija`/`auto`).
- Al elegir una sección con la barra automática, la barra se retira para devolver el espacio
  y no vuelve a abrirse hasta que el cursor salga y regrese al riel.
- Con la barra fija, el diseño y la navegación se comportan como antes.
- El foco por teclado mantiene el menú abierto; hacer clic con el ratón no lo deja
  retenido. Al volver a entrar durante el cierre, se abre desde su posición actual.

### Tipografía legible a 1366×768

La escala tipográfica global (`Tema.Escala`) quedó en **1.0**, sin reducciones. Las tablas
usan 9 pt de texto y 31 px de alto de fila, las listas 9.5 pt y las etiquetas de sección
8–8.5 pt en versalitas. La ganancia de espacio se obtiene con la barra auto-ocultable, no
encogiendo el texto.

### Clientes y empresas de CONTPAQi

XmlToContpaqi puede trabajar con las mismas empresas que CONTPAQi Contabilidad.
En el selector de clientes:

- **Empresas CONTPAQi**: detecta las carpetas de empresa de CONTPAQi (por omisión
  `C:\Compac\Empresas`, o la ruta `directorio.base` de `Contpaq.properties`) y permite
  importarlas como clientes. Puedes marcar todas o solo algunas, editar el nombre y el RFC
  antes de importar. Si el catálogo del ADD está disponible, el RFC se propone automáticamente.
- **Editar**: vincula un cliente con su empresa mediante un selector de carpetas detectadas
  o el botón **Examinar…** para elegirla manualmente.
- **Detectar empresas…** (en Configuración & Datos): vuelve a escanear la carpeta base y
  permite importar empresas nuevas.

El enlace guarda únicamente la ruta de la empresa en `clientes.json` (`CarpetaContpaq`).
XmlToContpaqi **no copia, modifica ni borra** la carpeta de CONTPAQi; al eliminar un cliente
solo se borran sus datos internos. La empresa vinculada aparece en la barra lateral y en
**Configuración & Datos**, con acceso directo para abrir su carpeta.

Al generar el TXT de pólizas (o los asientos del Contabilizador) **siempre se pregunta
dónde guardarlo**, iniciando en la carpeta de la empresa CONTPAQi vinculada. El nombre
sugerido sigue siendo `polizas_importar.txt` / `asientos_importar.txt`.

### Modo oscuro (nocturno)

El enlace **◐ Modo oscuro / ☀ Modo claro** de la barra de estado —y el atajo **Ctrl+T**—
cambia toda la interfaz al instante, sin reiniciar. El tema se aplica a las ventanas abiertas,
tablas, tarjetas, diálogos y barra de estado.

La preferencia se guarda en `%LOCALAPPDATA%\XmlToContpaqi\tema.txt`. Si nunca has elegido
un tema, la app toma el modo configurado en Windows. La paleta oscura conserva el mismo
diseño monocromático editorial: fondos carbón (`#101010`–`#1F1F1F`), texto claro y bordes
luminosos para mantener el contraste.

### Referencia y observaciones al exportar

En el último paso de **Exportar TXT** del Contabilizador se pregunta si deseas añadir
referencia y observaciones. **No** exporta sin cambiar los campos; **Sí** permite
capturar primero la referencia de los movimientos y la observación del TXT. Si los
asientos provienen de XML con UUID, después puedes elegir la empresa del ADD y capturar
la **referencia del visor** y sus observaciones. Esta referencia pertenece al documento
del ADD y es independiente de la referencia de 10 caracteres del movimiento en el TXT.
Si no hay XML asociados, solo aparece la captura para el TXT.

La app invoca `tools/ActualizarMetadatosADD.ps1` con Windows PowerShell 5.1 porque
las DLL del SACI son binarios .NET Framework. El script se copia junto al ejecutable
y requiere que el ADD esté instalado en el equipo.

### Visor XML: origen de los comprobantes y búsqueda de factura

El **Visor XML** (Contabilizador → **Facturas XML**) concentra la revisión y contabilización de
comprobantes y ahora también la búsqueda que antes estaba en la pestaña *Buscar Factura*.

**Origen de los XML.** En la parte superior del Visor elige **FUENTE DE XML**:

- **Carpeta del proyecto** — lee los XML de las carpetas configuradas (las mismas que escanea la app).
- **ADD · empresa** — lee los documentos que ya están cargados en una empresa del ADD, sin descargarlos
  todos localmente. La lista se ordena del más reciente al más antiguo y se filtra por periodo.
  En empresas con cientos de miles de documentos el ADD solo ordena por fecha, así que consultar un
  periodo muy antiguo puede tardar; la app estima la posición por fecha y, si no alcanza en el tiempo
  máximo, muestra un aviso para elegir un periodo más reciente.

Las empresas que aparecen como fuente son las **favoritas**. Para elegirlas usa **Favoritos…** en el
Visor o **Configuración & Datos → Origen de los XML del Visor**. La app guarda la selección en la
configuración local, así que al abrir no consulta ni despliega las 163 empresas del ADD.

Si todavía no hay favoritas, ambos selectores muestran **todas las empresas con documentos del ADD**
(la consulta se hace en segundo plano y se reutiliza durante la sesión), para que la opción siempre
esté disponible desde el primer uso. En cuanto marcas favoritas, la lista se reduce a las marcadas.

Al contabilizar desde el ADD, el Visor descarga únicamente los XML marcados para leer subtotal, IVA y
conceptos reales; después aplica la plantilla de provisión como con cualquier XML local.

**Buscar factura.** Arriba de la tabla está la barra **BUSCAR FACTURA**: RFC, razón social, monto y
tolerancia, con la dirección `Me pagaron → cliente (receptor)` o `Yo pagué → proveedor (emisor)`.
El grid se ordena por **Score** (RFC 50, nombre 30, importe 20) y explica cada coincidencia
(`RFC ✓`, `Monto ✓`, `Nombre 92%`). **Limpiar** quita la búsqueda y vuelve a mostrar todos los XML.

**Filtro por Total.** La columna **Total** tiene su propia caja de filtro: acepta `=1000`, `>500`,
`<250` y rangos como `100-500`. Los demás filtros por columna funcionan como siempre.

**Referencia y Observaciones al exportar.** Al confirmar la vista previa de pólizas, si hay XML con
UUID la app pregunta si quieres capturar **Referencia** y **Observación** y escribirlas en una empresa
del ADD. Puedes elegir la empresa, capturar los valores y **Guardar y exportar**, u **Omitir y exportar**
para generar el TXT sin tocar el ADD.

### Publicar un ejecutable distribuible

```powershell
# Requiere el Desktop Runtime de .NET instalado en la máquina destino (marco dependiente)
dotnet publish XmlToContpaqi.csproj -c Release -r win-x64 --self-contained false -p:PublishSingleFile=true -o publish

# Versión independiente (no requiere nada instalado, ~150 MB)
dotnet publish XmlToContpaqi.csproj -c Release -r win-x64 --self-contained true -p:PublishSingleFile=true -o publish
```

Después copia la carpeta `XMLs\`, `reglas.csv` y la carpeta `tools\` junto al `.exe`.
`dotnet publish` ya copia `tools\ActualizarMetadatosADD.ps1`; si distribuyes solo el
`.exe`, la captura del ADD durante la exportación no podrá funcionar (las demás sí).

---

## Requisitos

- Windows con CONTPAQi Contabilidad instalado
- **SDK de .NET** para compilar: hoy `8.0`; el destino recomendado es **.NET 10**
  ([descargar](https://dotnet.microsoft.com/download/dotnet/10.0))
- Carpeta con CFDI XML (versión 4.0)

> **Aviso de plataforma:** el proyecto sigue apuntando a `net8.0-windows`, pero **.NET 8 dejó de
> tener soporte el 10 de noviembre de 2026**: ya no recibe parches de seguridad. La versión
> objetivo es **.NET 10 LTS** (soporte hasta noviembre de 2028). El análisis completo, la matriz
> de decisión y el plan de migración están en
> **[DECISION_TECNOLOGIA.md](DECISION_TECNOLOGIA.md)**.

## Estructura del proyecto (fuente)

```
XmlToContpaqi/
├── Program.cs                # Punto de entrada (entry point)
├── XmlToContpaqi.csproj      # Proyecto .NET (net8.0-windows)
├── Models/                   # Entidades de datos
│   └── Models.cs             # CfdiInfo, CuentaConfig, ReglaConfig, PolizaRow, etc.
├── Services/                 # Lógica de negocio, base de datos y procesamiento
│   ├── AppService.cs         # Clasificación de CFDIs, validación y generación TXT
│   ├── DbService.cs          # Capa de persistencia SQLite
│   ├── ClienteService.cs     # Sesión y gestión multi-cliente
│   ├── ContpaqEmpresaService.cs # Detección e inspección de empresas CONTPAQi
│   ├── BusquedaFacturaService.cs# Algoritmo de conciliación y scoring de facturas
│   ├── AddMetadataService.cs # Integración con el ADD de CONTPAQi
│   ├── VisorOrigenConfig.cs  # Origen del Visor y empresas favoritas del ADD
│   ├── CatalogoImportService.cs # Parser de catálogos contables (CSV, TSV, formato fijo)
│   ├── CsvUtil.cs            # Utilidades de lectura/escritura CSV
│   ├── CuentasDisponibles.cs # Caché de cuentas para autocompletado
│   └── TemaPreferencia.cs    # Preferencias de tema visual
├── UI/                       # Formularios, pestañas y componentes visuales
│   ├── MainForm.cs           # Formulario principal con navegación por riel
│   ├── ContabilizadorUI.cs   # Pestaña del Contabilizador y asientos
│   ├── BuscarFacturaUI.cs    # UI heredada de conciliación (hoy la búsqueda vive en VisorXmlForm)
│   ├── VisorXmlForm.cs       # Visor XML: búsqueda, origen carpeta/ADD y generación de movimientos
│   ├── AddMetadataUI.cs      # Captura heredada de metadatos del ADD
│   ├── ReferenciaExportForm.cs # Referencia/Observaciones al exportar el TXT
│   ├── EmpresasFavoritasForm.cs # Selección de empresas favoritas del ADD
│   ├── PreviewPolizasForm.cs # Diálogo modal de vista previa antes de generar TXT
│   ├── SelectorClientesForm.cs # Selector y creador de clientes
│   ├── EmpresasContpaqForm.cs  # Asistente de importación de empresas CONTPAQi
│   ├── ImportarCatalogoForm.cs # Asistente de importación de catálogo contable
│   └── Theme.cs              # Sistema central de temas (claro/oscuro) y estilos
├── tools/                    # Scripts auxiliares y formatos de ejemplo
│   ├── ActualizarMetadatosADD.ps1
│   ├── ejemplo_catalogo_cuentas.csv
│   ├── ejemplo_metadatos.csv
│   ├── ejemplo_cuentas_contpaq_fijo.txt
│   └── LEEME_ADD.txt
├── Clientes/                 # Carpetas de datos de cada cliente (SQLite, XMLs)
├── reglas.csv                # Plantilla inicial de reglas de clasificación
├── README.md                 # Documentación de uso
├── BITACORA_CAMBIOS.md       # Registro histórico de versiones
├── DECISION_TECNOLOGIA.md    # Análisis de arquitectura y plataforma
└── .gitignore                # Reglas de exclusión para Git
```

> **Nota:** Los archivos `cuentas.csv`, `polizas.csv`, `polizas_importar.txt`, `XmlToContpaqi.db` y la carpeta `XMLs/` se crean/usan en tiempo de ejecución y **no se suben al repositorio** (ver `.gitignore`).

---

## Flujo de trabajo paso a paso

### 1. Agregar los XMLs

Copia todos los CFDI (archivos `.xml`) en la carpeta `XMLs/`. El nombre del archivo no importa, el programa lee los datos de adentro (UUID, Serie, Folio, importes, receptor, etc.).

### 2. Configurar cuentas contables

Abre `cuentas.csv` y registra las cuentas por RFC del emisor:

```
RFC;Banco;Ingreso;IVATrasladado;Gasto;IVAAcreditable;Proveedor
CCP770514RQ6;10-02-01-003-000;41-04-04-000-000;20-04-01-000-000;500-0001;115-0001;200-0001
```

- **Banco** → Cuenta de cargo para Ingresos (TipoPol 1)
- **Ingreso** → Cuenta de abono para Ingresos
- **IVATrasladado** → Cuenta de abono del IVA en Ingresos
- **Gasto** → Cuenta de cargo para Egresos/Diario (TipoPol 2 o 3)
- **IVAAcreditable** → Cuenta de cargo del IVA en Egresos
- **Proveedor** → Cuenta de abono para Egresos

Si un RFC no está en el CSV, se usan cuentas genéricas de ejemplo.

### 2.1 Importar el catálogo de cuentas desde CONTPAQi

La pestaña **Catálogo de Cuentas** y el botón **Importar catálogo CONTPAQi** de **Mapeo RFC**
cargan el catálogo real de la empresa para que todas las cuentas queden disponibles en el
autocompletado de pólizas, reglas, mapeo por RFC y contabilizador.

1. En CONTPAQi Contabilidad abre **Catálogo de cuentas** y usa **Exportar** (genera el archivo
   nativo `cuentas.txt`), o expórtalo a CSV/TXT, o selecciona las columnas en Excel y cópialas.
2. En la app entra a **Catálogo de Cuentas → Importar CONTPAQi**.
3. Pega con `Ctrl+V` o abre el archivo (también puedes arrastrarlo sobre el cuadro de texto).
4. Revisa la vista previa: código, nombre, naturaleza, nivel y cuenta mayor.
5. Deja marcado **Reemplazar todo el catálogo actual** y confirma.

El **exporte nativo de CONTPAQi** (`cuentas.txt`, registros de ancho fijo) se reconoce
automáticamente y conserva la cuenta padre exacta que trae el archivo; las líneas auxiliares
`F`/`RF` de flujo de efectivo se omiten. También se aceptan archivos delimitados: la app detecta
las columnas aunque cambien de nombre (`Cuenta`, `Código`, `Nombre`, `Descripción`, `Naturaleza`,
`Nivel`, `Padre`), acepta separadores tabulador, punto y coma, coma o pipe, y reconstruye la
jerarquía por prefijo del código (`1101` → `1101-0001`). Si el archivo no trae naturaleza, se
infiere por el primer dígito (1/5/6/7/8 = Deudora, 2/3/4/9 = Acreedora) y se hereda del padre.

Después de importar, al escribir en una columna de cuenta aparece el autocompletado con
`código · nombre`; al confirmar se guarda únicamente el código para el TXT de CONTPAQi.

La pestaña **Catálogo de Cuentas** muestra el catálogo como un **árbol jerárquico**: cada cuenta
se puede desplegar (`+`) para ver sus subcuentas y las subcuentas de éstas, hasta el último nivel
del exporte. Al seleccionar una cuenta, la tabla de la derecha muestra **toda su rama** (la cuenta
y todas sus descendientes), no solo los hijos directos; el buscador localiza cuentas en cualquier
nivel. **Agregar subcuenta** crea la cuenta como hija de la seleccionada (nivel + 1) y **Eliminar**
borra la cuenta junto con toda su descendencia.

Hay un archivo de referencia con el formato esperado en
`tools/ejemplo_catalogo_cuentas.csv`.

### 2.2 Contabilizador: flujo para generar pólizas

El Contabilizador conserva su panel de captura y suma una **barra de herramientas de iconos
compactos**, inspirada en el orden y tamaño de CONTPAQi pero con las acciones propias del
sistema:

- **Barra de herramientas**: **Guardar · Borrar · Copiar · Imprimir | Guardar plantilla ·
  Plantillas | Facturas XML · Asientos · Exportar TXT**, agrupadas por tipo de acción.
- **Encabezado** con Fecha, Tipo, Número y Concepto.
- **Parámetros** de plantilla, modo de generación y cuenta de cuadre.
- **Tabla de movimientos** con buscador de cuentas y pie de **CARGOS, ABONOS y
  DIFERENCIA** alineado con las columnas.
- **Panel de asientos guardados**: se abre con el botón **Asientos** de la barra superior y se
  cierra con la **✕** o el mismo botón. Mientras está cerrado, la tabla usa todo el ancho; al
  abrirlo muestra el **periodo** y la lista de asientos (doble clic para cargar uno).

Flujo recomendado:

1. **Elige la plantilla** de asiento (o créala con **Nueva…**). El editor de plantillas permite
   cualquier tipo:
   - **Manual**: líneas libres con cuenta, cargo o abono, concepto y referencia.
   - **Provisión desde facturas (XML)**: cuenta de cargo (gasto), IVA acreditable y cuenta de
     abono (fija o detectada por el nombre del emisor).
   - En ambos casos se define la **Cuenta de cuadre** (ver más abajo).
2. **Elige el modo al generar**: un asiento por factura, un solo asiento con todos los
   movimientos, o una póliza por proveedor.
3. Genera los movimientos de una de dos formas:
   - **Con facturas**: **Facturas XML** abre el visor, marcas los XML y presionas
     **Generar movimientos**.
   - **Sin factura**: en **Plantillas → Sin factura: capturar montos…** se cargan los
     movimientos de la plantilla y se captura el importe de cada uno.
4. Los movimientos quedan en el Contabilizador (filtrados por **PERIODO**), listos para
   **Guardar** o **Exportar TXT**. Al final puedes elegir si capturas **Referencia** y
   **Observaciones** o exportas sin cambios.

#### Cuenta de cuadre

Igual que CONTPAQi asigna una cuenta de control a los movimientos que lo requieren, aquí una
factura **sin cuenta de proveedor** se abona a la **cuenta de cuadre** en lugar de omitirse, de
modo que la póliza cuadre y cargue bien. Esa cuenta se captura en la barra superior (se recuerda
por cliente) y los asientos afectados aparecen marcados con **⚠ cuadre** para su revisión.

> Pon en «Cuenta de cuadre» el número de la cuenta que uses en CONTPAQi (o créala allá y aquí
> solo escribe su número). Así el TXT carga sin errores de cuadre.

### 2.3 Visor de XML (dentro del Contabilizador)

El visor ya no está en la barra lateral: se abre desde el Contabilizador con **Facturas XML**
y reúne los CFDI de varias carpetas y los ya cargados en el ADD:

1. **Carpetas**: agrega varias con **Agregar carpeta…** (se guardan por cliente). La carpeta de
   XML del cliente se incluye sola. Marca **Incluir subcarpetas** para bajar a `EMITIDAS`/`RECIBIDAS`.
2. **XML ya cargados**: activa **XMLs ya cargados (índice del sistema / ADD)**. Los duplicados
   (mismo UUID) se descartan.
3. **Buscador por columna**: bajo los títulos de cada columna hay una caja de filtro, además de
   los filtros de **PERIODO** y **ORIGEN** y la búsqueda general.
4. **Detalle en ventana aparte**: con **doble clic** sobre un XML (o con **Ver detalle**) se abre
   una ventana con pestañas **Resumen** (UUID, emisor/receptor con RFC, fecha, moneda, método y
   forma de pago, subtotal/IVA/total, archivo), **Conceptos** (tabla de conceptos) y **XML**
   (contenido completo del archivo).
5. La columna **Cuenta abono** muestra la cuenta detectada y se puede corregir por renglón
   (autocompletado del catálogo). **Generar movimientos** arma las pólizas con la plantilla, el
   modo y la cuenta de cuadre **elegidos en el Contabilizador** (el visor solo los muestra como
   referencia) y las deja en el Contabilizador.

### 2.4 Trabajar por periodos

El selector **PERIODO** organiza lo generado por mes:

- Al elegir un mes (por ejemplo «Septiembre 2026») solo se listan los asientos de ese mes, con
  el resumen de cargos/abonos y los asientos sin cuadrar. «Todos los periodos» muestra todo.
- Cada asiento guarda su periodo (`yyyy-MM`) a partir de la fecha, y el visor asigna el periodo
  del XML automáticamente.
- **Exportar TXT CONTPAQi** exporta el periodo que está a la vista (o todo) y nombra el archivo
  con el periodo (`asientos_2026-09.txt`).

### 3. Generar plantilla de pólizas

Ejecuta `XmlToContpaqi.exe`. Si `polizas.csv` no existe, el programa:

- Escanea todos los XMLs
- Muestra en pantalla los Serie-Folio disponibles
- Crea `polizas.csv` con esos datos como plantilla

Edita `polizas.csv` con Excel. El formato es:

```
SerieFolio,FechaOperacion,FolioPol,Diario,TipoPol,ConceptoPol
D-649,10/06/2026,1,1,1,Curso junio
```

**Columnas:**

| Columna | Descripción | Ejemplo |
|---|---|---|
| SerieFolio | Serie y Folio del CFDI (como aparece en tu estado de cuenta) | D-649 |
| FechaOperacion | Fecha de la póliza (dd/MM/yyyy) | 10/06/2026 |
| FolioPol | Número de póliza consecutivo | 1 |
| Diario | Número de diario según tu catálogo | 1 |
| TipoPol | 1=Ingreso, 2=Egreso, 3=Diario | 1 |
| ConceptoPol | Concepto del encabezado de la póliza | Curso junio |

### 4. Ejecutar el programa

Al ejecutar `XmlToContpaqi.exe` (con `polizas.csv` ya editado):

- Lee cada Serie-Folio y busca el XML correspondiente
- Extrae: total, subtotal, IVA, nombre del receptor, descripción del concepto
- Genera `polizas_importar.txt` (pregunta dónde guardarlo, por defecto en la carpeta de la empresa CONTPAQi vinculada) con el formato estándar de CONTPAQi

**Estructura de cada póliza generada:**

**Tipo Ingreso (1):**
| Movimiento | Cuenta | Cargo/Abono | Importe | Referencia | Concepto |
|---|---|---|---|---|---|
| Mov 1 | Banco | Cargo | Total | Serie-Folio | Nombre del receptor |
| Mov 2 | Ingreso | Abono | Subtotal | Serie-Folio | "(Receptor), (Descripción)" |
| Mov 3 | IVA Trasladado | Abono | IVA | Serie-Folio | Nombre del receptor |

**Tipo Egreso/Diario (2/3):**
| Movimiento | Cuenta | Cargo/Abono | Importe | Referencia | Concepto |
|---|---|---|---|---|---|
| Mov 1 | Gasto | Cargo | Subtotal | Serie-Folio | Nombre del receptor |
| Mov 2 | IVA Acreditable | Cargo | IVA | Serie-Folio | Nombre del receptor |
| Mov 3 | Proveedor | Abono | Total | Serie-Folio | Nombre del receptor |

### 5. Importar en CONTPAQi Contabilidad

1. Abre CONTPAQi Contabilidad
2. Ve a **Pólizas → Cargar Pólizas**
3. En **Datos de entrada**: selecciona `polizas_importar.txt`
4. En **Configuración de datos**: elige `CT_EST_Poliza_NG.xls`
5. En **Archivo de bitácora**: elige dónde guardar el log
6. Haz clic en **Cargar**

---

## Personalización

### Cambiar cuentas contables

Edita `cuentas.csv`. Puedes tener tantos RFCs como necesites, uno por línea. Si manejas distintas cuentas de ingreso por tipo de servicio, puedes modificar el código para que use la descripción del concepto para elegir la cuenta.

### Cambiar estructura de movimientos

En `Program.cs` busca la sección `if (poliza.TipoPol == 1)` para Ingresos y el `else` para Egresos/Diario. Ahí puedes:

- Agregar más movimientos
- Cambiar el concepto de cada movimiento
- Usar la descripción, receptor, importes, UUID, etc. disponibles en la variable `info`
- Agregar lógica por rango de importes, tipo de receptor, etc.

### Datos disponibles por CFDI

Cada XML proporciona estos datos que puedes usar en los movimientos:

- Serie, Folio, SerieFolio (combinado)
- Total, SubTotal, IVA (calculado)
- Nombre del receptor, RFC del receptor
- Descripción del concepto (producto/servicio)
- UUID, Fecha del CFDI
- RFC del emisor

### Ejemplo: cuenta de ingreso según la descripción

```csharp
string desc = info.Descripcion.ToUpper();
string ctaIngreso = desc.Contains("CURSO") ? "41-04-04-000-000"
                  : desc.Contains("VENTA") ? "41-01-01-000-000"
                  : "41-99-99-000-000";
```

---

## Recomendaciones

- **XMLs**: Conserva siempre los XMLs originales (con UUID). El programa no los modifica.
- **Respaldos**: Antes de importar, respalda tu empresa en CONTPAQi (Utilidades → Respaldar información).
- **Prueba**: Importa primero 1 o 2 pólizas para validar que las cuentas y el formato sean correctos.
- **Bitácora**: Revisa siempre la bitácora después de importar para confirmar que no hubo errores.
- **polizas.csv**: Puedes reutilizar el mismo archivo cada mes, solo cambia fechas, folios y SerieFolio según el período.
- **Diario**: Si manejas un solo diario, pon siempre el mismo número. Si no aplica, usa 0.

---

## Solución de problemas

| Problema | Causa | Solución |
|---|---|---|
| "No se encontró XML: X-123" | El Serie-Folio no existe en ningún XML | Verifica que el archivo XML esté en la carpeta `XMLs/` y que coincida Serie y Folio |
| Cuentas incorrectas | RFC no está en `cuentas.csv` | Agrega el RFC con sus cuentas |
| Error al importar en CONTPAQi | Formato del TXT no coincide con el esquema | Verifica que no haya caracteres especiales en conceptos |
| No se genera el TXT | `polizas.csv` mal formateado | Revisa que los delimitadores sean coma (,) o punto y coma (;) |
