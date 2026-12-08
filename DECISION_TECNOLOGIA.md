# Decisión de plataforma y lenguaje — XmlToContpaqi

**Fecha:** 17 de noviembre de 2026
**Alcance:** lenguaje, framework de interfaz y arquitectura de la aplicación.
**Estado:** decisión vigente. Se revisa solo si se cumple alguno de los disparadores del final.

---

## 1. Veredicto

**Seguimos en C# sobre .NET, con WinForms como interfaz, y pasamos el proyecto a .NET 10 LTS.**

No hay motivo técnico ni económico para cambiar de lenguaje, y reescribir la interfaz hoy costaría
entre 4 y 12 semanas de trabajo sin aportar nada al resultado contable. Lo urgente no es el
lenguaje: es que **.NET 8 dejó de tener soporte el 10 de noviembre de 2026** (hace una semana) y
la app está compilada contra `net8.0-windows`.

El trabajo real de mejora no es "migrar de tecnología", sino **separar la lógica de la interfaz**
para poder probarla y automatizarla. Eso se hace en C#, sin cambiar de herramienta.

---

## 2. Punto de partida medido (no estimado)

Métricas del código fuente real, excluyendo `bin/` y `obj/`:

| Dato | Valor |
|---|---|
| Archivos `.cs` | 21 |
| Líneas de código | 10 521 |
| Interfaz (9 archivos, incluye tema) | 6 853 líneas |
| Lógica y servicios (11 archivos) | 3 573 líneas |
| Formularios y páginas (`Form` / `TabPage`) | 10 |
| Controles de usuario reutilizables (`UserControl`) | 0 |
| Rejillas `DataGridView` | 17 |
| Métodos declarados | ≈ 440 |
| Dependencias NuGet | 1 (`Microsoft.Data.Sqlite 8.0.8`) |
| Llamadas a `DllImport` | 1 |
| Pruebas automatizadas | 0 |
| Proyectos en la solución | 1 |

Concentración y acoplamiento:

| Archivo | Líneas | `DbService` | `AppService` | Suscripciones a eventos |
|---|---:|---:|---:|---:|
| `MainForm.cs` | 2 962 | 32 | 16 | 70 |
| `AddMetadataUI.cs` | 707 | 2 | 1 | 12 |
| `ContabilizadorUI.cs` | 619 | 14 | 1 | 18 |
| `BuscarFacturaUI.cs` | 572 | 0 | 0 | 10 |
| resto de formularios | 2 006 | 2 | 2 | 35 |

**Lectura:** la lógica de negocio ya está razonablemente separada (3 573 líneas en servicios), pero
la capa de presentación es grande, está escrita a mano y no tiene pruebas. Ese es el riesgo real
del proyecto: cada cambio de pantalla se valida a mano.

---

## 3. Hallazgo urgente: versión de .NET

| Versión | Tipo | Fin de soporte | Situación |
|---|---|---|---|
| .NET 8 | LTS | **10-nov-2026** | **Sin soporte (la que usa hoy el proyecto)** |
| .NET 9 | STS | 10-nov-2026 | Sin soporte |
| .NET 10 | LTS | 14-nov-2028 | Recomendada |
| .NET 11 | STS | 14-nov-2028 | No necesaria (STS, recién salida) |

Consecuencia práctica: hoy no llegan parches de seguridad para el runtime que ejecutan los
clientes. En el equipo solo está instalado el SDK 8.0.426, así que el primer paso es instalar el
**SDK de .NET 10** y cambiar el destino del proyecto.

Riesgo de ese cambio, medido contra nuestro código y contra las rupturas documentadas de .NET 10
para WinForms:

| Ruptura de .NET 10 | ¿Nos afecta? |
|---|---|
| `Clipboard.GetData` obsoleto | No (0 usos de `Clipboard`) |
| `Form.OnClosing` / `OnClosed` obsoletos | No (0 overrides; usamos `FormClosing`) |
| `ContextMenu`, `MainMenu`, `Menu`, `DataGrid`, `StatusBar`, `ToolBar` obsoletos | No (0 usos) |
| `BinaryFormatter` eliminado | No (0 usos) |
| `StatusStrip` con `System` RenderMode por defecto | Revisar visualmente (1 uso, ya tematizado a mano) |
| Recorte de imágenes en `TreeView` con casillas | No usamos casillas |
| `System.Drawing`: `OutOfMemoryException` → `ExternalException` | Solo afecta a dibujo propio con recursos agotados |

**Estimación: medio día a dos días**, incluyendo instalar SDK/runtime, retarget, actualizar
`Microsoft.Data.Sqlite` a la línea 10.x, compilar, revisar DPI y volver a probar las pantallas.

---

## 4. Cómo se evaluó

Criterios y peso (juicio estructurado, no una fórmula exacta):

| Criterio | Peso | Por qué |
|---|---:|---|
| Coste y riesgo de migración | 25 % | No hay pruebas automatizadas que amortigüen una reescritura |
| Encaje con el dominio (Windows + CONTPAQi) | 20 % | La app depende de carpetas, COM x86 y formatos de CONTPAQi |
| Capacidad para pantallas con muchas tablas | 15 % | 17 rejillas y 9 pantallas de captura |
| Soporte y futuro (2026-2030) | 15 % | Evitar quedarse en una tecnología abandonada |
| Ecosistema, documentación y contratación | 10 % | Mantenimiento por terceros |
| Despliegue en equipos de clientes | 10 % | Instalación sin fricción en oficinas contables |
| Interoperabilidad con SDK/COM de 32 bits | 5 % | Solo si algún día se contabiliza directo |

---

## 5. Opciones consideradas

### A. C# + WinForms sobre .NET 10 (elegida)
- Microsoft mantiene WinForms y le sigue añadiendo cosas: modo oscuro integrado y formularios
  asíncronos en .NET 10; en .NET 11 (RC) un renderizado moderno opcional
  (`VisualStylesMode.Net11`) para botones, casillas, radios, grupos y cajas de texto.
- La guía oficial de migración de Microsoft lo dice explícitamente: *no es obligatorio pasar a
  WinUI 3; WPF y WinForms están totalmente soportados y siguen recibiendo mejoras*.
- Conserva el 100 % del código: 6 853 líneas de interfaz ya probadas en producción.
- `DataGridView` sigue siendo el mejor control gratuito para captura masiva con teclado.

### B. C# + WPF
- Primera alternativa seria si algún día se quiere una interfaz "premium" en Windows.
- Mismo lenguaje y mismo runtime: la lógica se reutiliza tal cual.
- Coste: reescribir las 10 vistas en XAML (4-8 semanas) y revalidar todos los flujos.
- No resuelve ningún problema actual: ya tenemos tema claro/oscuro propio y tipografía legible.

### C. C# + WinUI 3 (Windows App SDK)
- Es lo que Microsoft recomienda para apps *nuevas* de Windows 11, y en 2026 el proyecto se
  reactivó (Windows App SDK 2.x, código abierto).
- En contra, para nuestro caso: **no tiene `DataGrid` de primera parte** (habría que comprar o
  adoptar uno de la comunidad), **no tiene diseñador XAML visual**, exige empaquetado MSIX o
  despliegue del App SDK y tiene más casos sin resolver.
- Con 17 rejillas, es la peor relación beneficio/riesgo de la lista.

### D. C# + Avalonia 12
- El framework .NET multiplataforma más maduro; XAML, enlaces compilados por defecto y
  accesibilidad nativa en Linux.
- Su ventaja principal es ejecutarse en macOS/Linux, algo que **aquí no aporta nada**: CONTPAQi
  Contabilidad es Windows y las carpetas de empresa también.
- La migración no es automática desde WinForms (Avalonia XPF sirve para WPF, no para WinForms).
- Licencia: el framework es MIT, pero desde la versión 12 las herramientas y componentes premium
  para uso comercial son de pago.

### E. C# + .NET MAUI
- Diseñado para móvil; en escritorio Windows no compite con WinForms/WPF para captura con teclado.
- Descartada.

### F. Python (Qt/Tkinter) u otro lenguaje
- **No hay ninguna ventaja funcional.** Lo que hace el programa (leer CFDI, SQLite, generar TXT de
  ancho fijo, exportar/importar catálogos, indexar clientes) está resuelto en C# en 3 573 líneas.
- **Interoperabilidad:** el SDK de CONTPAQi instalado es de 32 bits y expone objetos COM
  (`SDKCONTPAQNG.*`, `Compac.*`) sobre una capa Java/JNI (`compac`, `contpaqi_rt.dll`,
  `librerias.dll`). En C# se consume con COM/interop nativo; en Python habría que fijar un
  intérprete de 32 bits, `comtypes`/`pywin32` y un empaquetado aparte.
- **Despliegue:** pasaría de un `.exe` autocontenido a un ejecutable de PyInstaller de mayor
  tamaño, con antivirus más suspicaces y arranque más lento.
- **Equipo:** hoy hay un solo proyecto y un solo toolchain; añadir Python duplica la superficie de
  fallos sin quitar trabajo.
- Python sí es razonable **fuera del producto** (análisis puntual de datos), no dentro.

### G. Híbrido: WinForms + Blazor (`BlazorWebView`)
- Es la única "combinación" con sentido si algún día se necesita una pantalla con estética web o
  reutilizarla en una versión web.
- `Microsoft.AspNetCore.Components.WebView.WindowsForms` (10.0.110, targeting .NET 10) permite
  incrustar componentes Razor dentro de un formulario existente, compartiendo la misma lógica C#.
- Se puede adoptar **pantalla por pantalla**, sin apagar la aplicación, y después llevar los mismos
  componentes a una web ASP.NET Core.
- Requiere WebView2 (viene con Windows 10/11 actualizado) y añadir el SDK `Microsoft.NET.Sdk.Razor`.
- No es necesario hoy; queda como camino natural si aparece el requisito web/multiusuario.

### H. Reescritura web (ASP.NET Core + Blazor)
- Solo tendría sentido con acceso remoto, varios usuarios o instalación centralizada.
- Cambia el modelo de negocio y la operación (servidor, respaldos, sesiones, licencias), no solo la
  tecnología. Es un proyecto distinto, no una migración.

---

## 6. Matriz de decisión

Puntaje 1-5 (5 = mejor). "Coste" está invertido: 5 = cambio más barato.

| Opción | Coste 25 % | Dominio 20 % | Tablas 15 % | Soporte 15 % | Ecosistema 10 % | Despliegue 10 % | COM 5 % | **Total** |
|---|---:|---:|---:|---:|---:|---:|---:|---:|
| **A. WinForms + .NET 10** | 5.0 | 5.0 | 5.0 | 4.5 | 5.0 | 5.0 | 5.0 | **4.85** |
| B. WPF + .NET 10 | 2.0 | 5.0 | 5.0 | 5.0 | 5.0 | 4.5 | 5.0 | 3.70 |
| D. Avalonia 12 | 2.0 | 3.5 | 4.0 | 4.0 | 3.5 | 4.0 | 4.0 | 3.18 |
| C. WinUI 3 | 1.5 | 5.0 | 2.0 | 4.0 | 3.5 | 2.5 | 4.0 | 2.70 |
| H. Web (ASP.NET + Blazor) | 1.0 | 2.5 | 4.0 | 4.5 | 4.5 | 3.0 | 3.0 | 2.85 |
| G. Híbrido Blazor en WinForms | 3.5 | 5.0 | 4.0 | 4.5 | 4.5 | 3.0 | 5.0 | **4.05** |
| F. Python + Qt | 1.5 | 2.0 | 3.0 | 4.0 | 3.0 | 2.0 | 2.0 | 2.20 |
| E. .NET MAUI | 1.5 | 2.0 | 2.0 | 3.0 | 3.0 | 2.5 | 3.0 | 2.18 |

La opción G queda segunda: no se adopta ahora, pero es la salida ordenada si aparece el requisito
de interfaz nueva o web, porque reutiliza la misma lógica y no obliga a apagar la aplicación.

---

## 7. Por qué no cambiar de lenguaje (resumen de evidencia)

1. **El dominio es Windows.** CONTPAQi, sus carpetas de empresa, su SDK x86 y los formatos de
   importación son Windows. Un lenguaje multiplataforma no aporta nada aquí.
2. **La lógica ya está escrita y funciona.** 3 573 líneas resueltas (CFDI, SQLite, TXT de ancho
   fijo, catálogos, reglas). Reescribirlas en otro lenguaje no mejora ningún resultado.
3. **Una sola dependencia externa** (`Microsoft.Data.Sqlite`): no hay ecosistema del que dependamos.
4. **Interoperabilidad COM de 32 bits**: C# la consume de forma nativa; cualquier otro lenguaje
   añade puentes, bitness y empaquetado.
5. **Despliegue**: un `.exe` con `dotnet publish` (marco dependiente o autocontenido) frente a un
   paquete de Python con intérprete embebido.
6. **Conocimiento**: el equipo ya mantiene C#; cambiar de lenguaje es coste puro.

Cambiar de lenguaje tendría sentido si el producto dejara de ser una herramienta de escritorio
Windows o si el equipo fuera de otro perfil. Ninguna de las dos cosas es cierta.

---

## 8. Riesgos de quedarse en WinForms y cómo se mitigan

| Riesgo | Realidad en 2026 | Mitigación |
|---|---|---|
| "WinForms está muerto" | Falso: .NET 10 añadió modo oscuro y formularios asíncronos; .NET 11 RC añade estilos visuales modernos | Mantenerse en LTS y revisar notas de cada versión |
| Sin parches de seguridad (.NET 8) | Cierto desde el 10-nov-2026 | Migrar a .NET 10 LTS (acción inmediata) |
| Interfaz con código acoplado | `MainForm` con 2 962 líneas y 70 eventos | Extraer páginas a `UserControl`, mover lógica a servicios |
| Sin pruebas automatizadas | 0 pruebas | Proyecto de pruebas sobre el núcleo (importación, TXT, borrado recursivo) |
| Dibujo propio sin aceleración | 17 rejillas pequeñas (753 cuentas como máximo) | Si crece a decenas de miles de filas: `VirtualMode` |
| Alto DPI / pantallas pequeñas | Ya se usa `PerMonitorV2`; se corrigió la escala tipográfica | Revisar en 125 %/150 % al cambiar de versión |
| Dependencia del diseñador de Visual Studio | Todo el UI es código (sin `.Designer.cs`) | Ninguna; a favor para migrar algún día |

---

## 9. Plan recomendado

**Etapa 0 — esta semana (obligatoria)**
1. Instalar SDK y runtime de .NET 10.
2. Cambiar `TargetFramework` a `net10.0-windows`.
3. Actualizar `Microsoft.Data.Sqlite` a 10.x.
4. Compilar, revisar las rupturas de WinForms de la tabla del punto 3 y probar las 9 pantallas,
   el modo oscuro, DPI y el cierre (guardado).
5. Publicar de nuevo (marco dependiente o autocontenido) y actualizar el requisito del README.

**Etapa 1 — próximas 2-3 semanas (la que de verdad reduce riesgo)**
6. Crear `XmlToContpaqi.Core` (biblioteca) con `AppService`, `DbService`, `CatalogoImportService`,
   `ClienteService`, `ContpaqEmpresaService`, `Models`, `CsvUtil`.
7. Añadir un proyecto de pruebas (xUnit) con los casos que hoy se validan a mano:
   - importación del exporte nativo `cuentas.txt` (753 cuentas de SOLCOM, CP1252, jerarquía),
   - generación y validación del TXT de pólizas,
   - borrado recursivo de cuentas,
   - emparejamiento de RFC y detección de empresas.
8. Añadir un pequeño CLI (`XmlToContpaqi.Cli`) para generar TXT o importar catálogos sin abrir la
   interfaz. Sirve para automatizar y para probar el núcleo.

**Etapa 2 — opcional, solo con necesidad demostrada**
9. Extraer las páginas de `MainForm` a `UserControl` (una por pestaña), empezando por Catálogo y
   Contabilizador, que son las más grandes.
10. Si aparece el requisito web o de interfaz nueva: incrustar Blazor (`BlazorWebView`) en una
    pantalla piloto y decidir después.

**Etapa 3 — solo si se cumple un disparador**
11. WPF (Windows, interfaz premium) o Avalonia (si algún día hay macOS/Linux).
12. WinUI 3 únicamente si se necesita publicar en Store o integración profunda con Windows 11, y
    asumiendo un `DataGrid` comercial.

---

## 10. Disparadores para revisar esta decisión

Se reconsidera la tecnología **solo** si ocurre algo de esto:

- Hay que operar desde macOS o Linux → **Avalonia**.
- Varios usuarios a la vez o acceso remoto → **ASP.NET Core + Blazor** reutilizando `Core`.
- Se necesita una pantalla con estética web o reutilizable en web → **BlazorWebView**.
- Se publica en Microsoft Store o se requiere integración profunda con Windows 11 → **WinUI 3**
  (con control de rejilla comercial).
- El equipo de desarrollo pasa a 2+ personas con perfil XAML → **WPF/Avalonia** deja de ser caro.
- Se integra el SDK de Contabilidad para contabilizar pólizas directo → **seguir en C#** (COM x86);
  refuerza la decisión, no la cambia.
- WinForms deja de recibir soporte o aparece un reemplazo oficial → reevaluar de inmediato.

---

## 11. Fuentes consultadas (noviembre de 2026)

- Política de soporte de .NET y fechas de fin de soporte:
  <https://dotnet.microsoft.com/en-us/platform/support/policy/dotnet-core>
- Anuncio del fin de soporte de .NET 8 y .NET 9 (10-nov-2026):
  <https://devblogs.microsoft.com/dotnet/dotnet-8-9-end-of-support/>
- Novedades de WinForms en .NET 10 (modo oscuro, formularios asíncronos):
  <https://learn.microsoft.com/en-us/dotnet/desktop/winforms/whats-new/net100>
- Novedades de WinForms en .NET 11 RC (estilos visuales modernos):
  <https://learn.microsoft.com/en-us/dotnet/desktop/winforms/whats-new/net110>
- Guía de Microsoft para decidir entre actualizar, modernizar o pasar a WinUI 3:
  <https://learn.microsoft.com/en-us/windows/apps/windows-app-sdk/migrate-to-windows-app-sdk/migration-decision-guide>
- Rupturas de .NET 10 en WinForms (obsolescencias WFDEV004/005/006):
  <https://learn.microsoft.com/en-us/dotnet/core/compatibility/windows-forms/10.0/obsolete-apis>
- Comparativa de frameworks de escritorio .NET en 2026 (WinUI 3 sin `DataGrid`, Avalonia 12,
  licencias, rutas de modernización):
  <https://ludoprogramming.com/en/blog/ui-desktop-dotnet-wpf-winforms-winui-avalonia-uno>
- Guía de Blazor dentro de WinForms y paquete NuGet:
  <https://learn.microsoft.com/en-us/aspnet/core/blazor/hybrid/tutorials/windows-forms>
  · <https://www.nuget.org/packages/Microsoft.AspNetCore.Components.WebView.WindowsForms/>
- Estado del SDK instalado de CONTPAQi (32 bits, COM + capa Java/JNI):
  inspección local de `C:\Program Files (x86)\Compac\SDK` y del registro
  (`SDKCONTPAQNG.*`, `Compac.*`).
