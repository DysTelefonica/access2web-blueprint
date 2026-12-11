# UAT de infraestructura del servidor de aplicaciones: parte 1 (máquina de ensayo)

## Propósito

Este documento recoge la primera parte de la UAT de infraestructura del futuro servidor de aplicaciones Citrix ([D96](../../decisions/2026-12-10-d96-servidor-de-aplicaciones-citrix.md), issue #2048). Son comprobaciones de PowerShell versionadas, repetibles e idempotentes, que pasarán a formar parte del documento de despliegue de producción. Se ejecutan hoy en la máquina de ensayo (Windows Server 2019 es-ES, Microsoft 365 Access Runtime de 64 bits, sin Office) y responden, sobre todo, a una pregunta: **¿abre y ejecuta el Runtime del servidor un `.accde` compilado con el Access de desarrollo?**

Regla del propietario que gobierna las pruebas: «tiene que igualar en las pruebas lo que se hace en realidad». Por eso, antes de lanzar nada se investigó cómo arranca una aplicación en producción (sección siguiente), y las pruebas reproducen esa cadena y señalan en cada caso lo que aún difiere.

## Cómo se hace en producción

Las rutas `00_LANZADERA/…` son relativas a `C:\00repos\codigo` (commit `544a323`). La cadena de `ParaLanzadera` está descrita con evidencia en el [inventario](inventario-ensayo-servidor-aplicaciones.md#11-paralanzadera).

| Paso | Qué ocurre | Evidencia |
|---|---|---|
| 1 | El usuario abre `ParaLanzadera` desde un acceso directo del escritorio. | [Inventario §1.1](inventario-ensayo-servidor-aplicaciones.md#11-paralanzadera) |
| 2 | `ParaLanzadera` copia la Lanzadera a `%APPDATA%\Aplicaciones DYSN\Lanzadera` y la abre con `ShellExecute "open"`. | `ParaLanzadera › Variables Globales:190-199`, `:243` |
| 3 | La Lanzadera carga cada aplicación de `TbAplicaciones` (`Lanzadera_Datos.accdb`) por nombre de campo; entre ellos, **`Pass`**. | `00_LANZADERA/src/classes/Aplicacion.cls:1699-1712` (campos), `:1832`, `:1859-1860` (`Pass`) |
| 4 | Copia el `.accde` del servidor (`<carpeta>\recursos\`) a `%APPDATA%\Aplicaciones DYSN\<NombreCarpetaTemporal>\` si la versión del `.ini` difiere o si la copia no existe. | `Aplicacion.cls:1040-1044`, `:1063-1066` |
| 5 | **Contraseña del front.** Abre la copia local con DAO y la clave de `TbAplicaciones.Pass` (`OpenDatabase(…, "MS Access;PWD=" & Me.Pass)`), le fija la propiedad `AppIcon` y **le quita la contraseña** (`NewPassword Me.Pass, ""`). La copia que se ejecuta **no lleva contraseña** y la clave no viaja por la línea de comandos. | `Aplicacion.cls:1045-1059` (versión distinta), `:1064-1080` (copia nueva) |
| 6 | Construye la orden `"<MSACCESS.EXE>" "<copia local>"  /cmd <correo del usuario>`. Solo para CONDOR y `No Conformidades Prueba` antepone `/runtime` si `TbConfiguracion.Runtime=1`. | `Aplicacion.cls:1095-1106` |
| 7 | La ruta de `MSACCESS.EXE` se busca solo en `%ProgramFiles%\Microsoft Office\OFFICE11..20\` y `…\root\Office16\`. | `00_LANZADERA/src/modules/Variables Globales.bas:713-745` |
| 8 | Lanza con la sentencia VBA `Shell(orden, vbMaximizedFocus)`; la Lanzadera sigue abierta o se cierra según el usuario. | `00_LANZADERA/src/modules/Funciones Genreales.bas:368-411` (`:398`); `Aplicacion.cls:1106-1114` |
| 9 | El front arranca por el formulario de inicio `frmSplash` (opción de la base de datos «Mostrar formulario», propiedad `StartUpForm`). Se comprobó en `NoConformidades.accdb` de la versión `2026-011`: `StartUpForm=frmSplash`, `StartUpShowDBWindow=False`. No hay macro `AutoExec`: no se usa y no hay coincidencias en `00_NO_CONFORMIDADES/src`. | DAO sobre la copia temporal del tag `2026-011`; `00_NO_CONFORMIDADES/src/forms/Form_frmSplash.cls:14-40` |
| 10 | `frmSplash` lee `Command()` (rama `/dev`) y, desde `Form_Timer`, ejecuta `EVE`, que lee `TbConfiguracionBackends` (`BackendActivo`, rutas, `IDAplicacion`, `PasswordBackend`). | `Form_frmSplash.cls:14-40`, `:50-75`; `00_NO_CONFORMIDADES/src/modules/VariablesGlobales.bas:686-720` |

**Dónde está la contraseña.** La clave de cada front está en la columna `Pass` de `TbAplicaciones` del backend de la Lanzadera (`Lanzadera_Datos.accdb`). En la copia del propietario, la Lanzadera (ID 12) y No Conformidades (ID 8 y 81) tienen una clave de 6 caracteres; esta documentación no recoge los valores. El inventario y el encargo suponían que la Lanzadera no tenía clave; **la tiene**.

**Consecuencia para las pruebas.** El Runtime nunca recibe la clave: la quita antes la Lanzadera con DAO. Para igualarlo, la prueba deja en el servidor un `.accde` protegido, copia la clave por una entrada estándar efímera (nunca en la línea de comandos ni en disco más allá del segundo que tarda el ayudante en leerla), hace con DAO (Windows PowerShell de 64 bits, como el usuario de servicio) lo mismo que la Lanzadera y lanza la copia sin clave.

## Cómo se ejecuta

Desde un equipo de desarrollo con Access completo, con el alias `ssh citrix-ensayo` y el repositorio de No Conformidades en `C:\00repos\codigo\00_NO_CONFORMIDADES`:

```powershell
powershell -NoProfile -File scripts\citrix\uat\Invoke-UatRemoto.ps1 -AplicarConfianza
```

El lanzador compila la sonda y No Conformidades `2026-011` a `.accde` en la máquina de desarrollo, los copia con `scp` a `D:\uat\`, ejecuta `scripts/citrix/uat/Test-ServidorAplicaciones.ps1` en el servidor por `ssh`, imprime una línea `PASS`, `FAIL`, `INFO` o `MANUAL` por comprobación y sale con código 1 si hay algún `FAIL`. Al terminar borra `D:\uat\`. Sin `-AplicarConfianza` no toca el registro del servidor (la comprobación 7 solo lee). Es idempotente: una segunda ejecución da lo mismo.

| Fichero | Dónde corre | Qué hace |
|---|---|---|
| `scripts/citrix/uat/Invoke-UatRemoto.ps1` | Desarrollo | Orquesta; la clave del front real se lee de `TbAplicaciones.Pass` (copia temporal de solo lectura) y viaja solo por la entrada estándar de `ssh`. |
| `scripts/citrix/uat/New-AccdePrueba.ps1` | Desarrollo | Construye la sonda y llama a `New-Accde.ps1`. |
| `scripts/citrix/uat/New-Accde.ps1` | Desarrollo | «Crear ACCDE»: la instancia A compila y se cierra; la instancia B, sin base abierta, llama a `SysCmd 603`. Solo se cierran los PID lanzados. |
| `scripts/citrix/uat/Test-ServidorAplicaciones.ps1` | Servidor | Las comprobaciones. Solo escribe en `D:\uat\`. |
| `scripts/citrix/Set-UbicacionesConfianza.ps1` | Servidor | Paso idempotente de despliegue: ubicaciones de confianza (`-Simulacro` solo informa). |

## Comprobaciones y resultado esperado

| Id | Comprobación | Resultado esperado |
|---|---|---|
| 1a-1c | Sistema operativo, espacio libre en `D:` (≥ 10 GB) y zona horaria | Windows Server 2019 es-ES de 64 bits; `Romance Standard Time` |
| 2a-2b | Access Runtime (producto, versión, canal, plataforma) y ausencia de Word y Excel | `AccessRuntimeRetail` x64, Current Channel, mismo build en el registro y en `MSACCESS.EXE`; sin Office |
| 3 | `DAO.DBEngine.120` desde PowerShell de 64 bits, fuera de Access: crear y abrir un `.accdb` | Crea, inserta y lee |
| 4 | **Clave.** El `.accde` de la sonda compilado en 20625 abre y ejecuta su formulario de inicio en el Runtime del servidor, con el usuario de servicio y la cadena de la Lanzadera | Marcador con versión, build y `Command()` |
| 4-control | Control: un `.accdb` vacío creado con DAO y `MSACCESS.EXE` sin fichero, lanzados igual | Sin diálogo bloqueante |
| 5 | Front real No Conformidades `2026-011`, mismo lanzamiento | Sigue vivo; no alcanza sus backends (se registra, no se corrige) |
| 6 | Cuentas `aroman`, `jfelix`, `svc_automatizacion`, tipo de perfil y `%APPDATA%` | Existen, perfil local |
| 7 | Ubicaciones de confianza por perfil (`Set-UbicacionesConfianza.ps1 -Simulacro`) | Todas `OK` |

## Resultados de esta ejecución

Fecha: 2026-12-10/11. Máquina de ensayo `WS2019-ACCESS`: Windows Server 2019 Standard Evaluation 10.0.17763 es-ES; Access Runtime `AccessRuntimeRetail` x64, Current Channel, **16.0.20326.20440**. Desarrollo: Access **16.0.20625** (compilación de la sonda y de NC `2026-011`).

| Id | Resultado | Evidencia |
|---|---|---|
| 1a, 1b, 1c | PASS | Windows Server 2019 Standard Evaluation, 10.0.17763, es-ES, 64 bits; D: 199,9 GB libres de 200; `Romance Standard Time` |
| 2a | PASS | `AccessRuntimeRetail`; 16.0.20326.20440; Current Channel; x64; `MSACCESS.EXE` 16.0.20326.20440, en `C:\Program Files\Microsoft Office\root\Office16\`, la ruta que busca la Lanzadera |
| 2b | PASS | `WINWORD.EXE` y `EXCEL.EXE` ausentes |
| 3 | PASS | PowerShell de 64 bits: `DAO.DBEngine.120` v16.0 crea, inserta y abre un `.accdb` fuera de Access |
| 7 | PASS | 6 entradas correctas: `aroman`, `svc_automatizacion` y `Default`, cada una con `D:\Aplicaciones_dys\` y `%APPDATA%\Aplicaciones DYSN\`; `jfelix` aún no tiene perfil (lo hereda de `Default`) |
| 4-control | INFO | Un `.accdb` vacío creado con DAO, lanzado como la Lanzadera por `svc_automatizacion`: queda abierto (`.ldb` creado) y un diálogo modal `NUIDialog` «Microsoft Access» deshabilita la ventana principal |
| 4-control-vacío | INFO | `MSACCESS.EXE` sin fichero: aparece el mismo `NUIDialog` |
| 4 | **MANUAL** | El `.accde` de la sonda (compilado en 20625) se copia, se le quita la clave con DAO como la Lanzadera, se abre (`.laccdb` creado) y queda tras el mismo diálogo: no escribe el marcador. Como el diálogo aparece con cualquier fichero y sin fichero, no se puede atribuir al `.accde` |
| 5 | **MANUAL** | NC `2026-011` compilado en 20625: copia con clave retirada, proceso vivo a los 40 s, mismo `NUIDialog`. Sin ver el diálogo no se sabe qué hace el front |
| 6 | PASS / INFO | `aroman` y `svc_automatizacion`: perfil local `C:\Users\<cuenta>`, no itinerante, `%APPDATA%` = `…\AppData\Roaming`. `jfelix`: existe, sin perfil aún. Ninguna está en Remote Desktop Users |

## Respuesta llana a la comprobación 4

**Aún no se sabe.** Lo comprobado: un `.accde` compilado con 20625 se copia, se le quita la clave y el Runtime 20326.20440 lo **abre** sin error de versión (queda su `.laccdb`). Lo que no se pudo comprobar es si ejecuta su formulario de inicio: en una sesión no interactiva de `svc_automatizacion`, el Runtime muestra un diálogo modal que no se puede ver ni leer (UI Automation y `PrintWindow` no ven el escritorio no interactivo) y que aparece también con un `.accdb` vacío creado por DAO y con `MSACCESS.EXE` sin fichero. Es, con toda probabilidad, un diálogo de primer arranque del perfil de `svc_automatizacion`. Hay que abrir Access una vez como esa cuenta por RDP, ver el diálogo y repetir. Con el Access de desarrollo (20625) la sonda sí escribe su marcador, así que la sonda es válida.

## Igual y distinto frente a producción

| Prueba | Igual que en producción | Distinto, y por qué |
|---|---|---|
| Lanzamiento (4, 5) | Cuenta no administradora; `"MSACCESS.EXE" "<copia en %APPDATA%\Aplicaciones DYSN\<app>>" /cmd <correo>`; ruta de `MSACCESS.EXE` buscada como `DameURLEjecutableAccess`; copia previa del servidor al perfil; clave retirada con DAO (`OpenDatabase … "MS Access;PWD="` y `NewPassword clave, ""`); sin `/runtime` ni `AutoExec`; `frmSplash` como formulario de inicio | Lo lanza una tarea programada «con o sin sesión» (sesión 0) en lugar de `Shell` desde la Lanzadera en la sesión del usuario: es lo que exige no mostrar nada en pantalla. No se fija la propiedad `AppIcon`. El correo es un valor de prueba. La clave se entrega por un fichero con permisos solo para el usuario de servicio que el ayudante lee y borra al empezar |
| Sonda (4) | `frmSplash` con `Form_Open` que lee `Command()` y `TbConfiguracionBackends` con las columnas del front real; `StartUpForm`; compilada con `SysCmd 603` | No es el `frmSplash` real, que depende de casi todos los módulos de NC (`EVE`, `GestionarRibbon`, `Avance`…); la sonda tiene un `Form_Open` mínimo. Los datos de `TbConfiguracionBackends` son moqueados. La clave de la sonda es efímera |
| NC `2026-011` (5) | Es el `.accdb` de la etiqueta (`git show`), con su clave y su configuración de producción (`BackendActivo=PROD`, `\\datoste`) | Compilado a `.accde` en desarrollo y no el publicado (no existe en el espejo) |
| Confianza (7) | Rutas de producción para todos los perfiles | Falta comprobar que `%APPDATA%` se expande (bloqueado por el diálogo) |

## Hallazgos y requisitos para el despliegue

1. **Contraseña del front.** Está en `TbAplicaciones.Pass` de `Lanzadera_Datos.accdb` y la Lanzadera la quita de la copia local antes de abrirla (§Cómo se hace en producción, pasos 3 y 5). El Runtime nunca la recibe. El servidor necesita DAO de 64 bits fuera de Access (comprobación 3, PASS) y que los fronts del servidor lleven clave. La Lanzadera (ID 12) también la tiene.
2. **Ubicaciones de confianza por perfil, no por máquina.** La directiva `HKLM\SOFTWARE\Policies\Microsoft\Office\16.0\Access\Security\Trusted Locations` pedida no es efectiva: con ella (y con `HKLM\SOFTWARE\Microsoft\Office\16.0\Access\Security\Trusted Locations`) un `.accdb` vacío en `%APPDATA%` mostraba «Aviso de seguridad de Microsoft Access». Office solo lee las ubicaciones de HKCU. `Set-UbicacionesConfianza.ps1` escribe `HKCU\Software\Policies\…\Trusted Locations\Location<N>` (`Path`, `AllowSubfolders=1`) en el perfil de cada usuario existente y en el perfil `Default`, que heredan los usuarios nuevos; `%APPDATA%` se escribe como `REG_EXPAND_SZ`. Si no se expandiera, `-Literal` escribe la ruta real de cada perfil. No se pudo verificar la expansión (diálogo bloqueante). No quedan claves de prueba por usuario.
3. **Carpeta de trabajo fuera de `%TEMP%`.** Office no concede confianza a ubicaciones bajo `%TEMP%`: los `.accdb` allí no ejecutan VBA, y `SysCmd 603` no generaba el `.accde` (devolvía 0 sin error). Con la carpeta en `%ProgramData%\a2w-uat`, «Crear ACCDE» por COM funciona y el `.accde` se genera. Al compilar por COM, un formulario de inicio con VBA se ejecuta y cierra Access: la sonda no hace nada si `Command()` está vacío.
4. **Runtime.** 16.0.20326.20440 (Microsoft limita M365 en Windows Server 2019 a la versión 2608). Los fronts se compilan con 20625, posterior: es el riesgo que cierra la comprobación 4.
5. **Primer arranque de cada perfil.** Un diálogo modal bloquea a Access en una sesión no interactiva. Hay que identificarlo y suprimirlo por directiva antes del despliegue. Se probaron `AcceptAllEulas`, `BootedRTM`, `DisableMovie` y `ShownFirstRunOptin` en HKLM Policies, sin efecto; se retiraron.
6. **Cuentas.** Las tres existen con perfil local y no itinerante.

## Comprobaciones MANUAL pendientes (propietario)

1. Abrir Access una vez como `svc_automatizacion` por RDP, ver el diálogo modal, aceptarlo y repetir `Invoke-UatRemoto.ps1`. Con eso se responden las comprobaciones 4 y 5 y se verifica la expansión de `%APPDATA%` en la directiva de confianza.
2. Dos sesiones RDP simultáneas con `%APPDATA%` propio.
3. Persistencia del inicio de sesión de Office entre sesiones (cuando haya Office).
4. `jfelix`: tras su primer inicio de sesión, repetir la comprobación 7.
