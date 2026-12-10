# Inventario para el ensayo en el servidor de aplicaciones: cadena de arranque, rutas y conjunto de ficheros

Este documento recoge lo que hace falta para reproducir el sistema Access de producción en un servidor de aplicaciones nuevo, con Windows Server 2019, Access Runtime de 64 bits y sin Office, donde los fronts y los backends residen en el disco local del servidor y no en la unidad de red `\\datoste`. Desarrolla la decisión 32 de la [épica de coexistencia](../epica-coexistencia-postgresql.md) y la hipótesis H-3. Es un inventario de solo lectura: no se ha modificado ninguna fuente. El resto del inventario (Office, dependencias externas y preguntas abiertas) está en el [documento complementario](inventario-ensayo-servidor-office-externas-y-abiertas.md).

## Alcance y método

| Fuente | Cómo se leyó |
|---|---|
| Espejo sincronizado de la unidad `\\datoste` (`C:\Users\adm1\Telefonica\Aplicaciones_dys.TMETF - Aplicaciones PpD`, en adelante «el espejo») | Listado de un nivel por carpeta y lectura de los `.ini`. Ningún fichero es un marcador de posición en la nube: los 162 ficheros listados tienen atributos locales (ninguno con `RecallOnDataAccess` ni `Offline`). |
| Backends del propietario (`C:\00repos\datos\*.accdb`) | DAO de solo lectura (`DAO.DBEngine.120`, contraseña de `DYSFLOW_BACKEND_PASSWORD`, nunca impresa). Los fronts del espejo que se abrieron se copiaron antes a un directorio temporal. |
| Fuente de la Lanzadera (`00_LANZADERA`, commit `544a323`) y de las demás aplicaciones (`00_*/src`) | Lectura y búsqueda de texto. Las rutas `00_X/…` de este documento son relativas a `C:\00repos\codigo`. |
| Fuente de `ParaLanzadera` | No existe exportada. Se recuperó el VBA de `ParaLanzadera.accdb` (copia temporal) descomprimiendo el flujo VBA de `MSysAccessStorage` (algoritmo MS-OVBA). Las líneas citadas como `ParaLanzadera › Módulo:N` son las del texto recuperado, sin cabeceras `Attribute` adicionales. |

Convención de rutas del servidor: este inventario propone conservar el árbol relativo de la unidad y sustituir solo la raíz. Se denomina **`R`** a `D:\Aplicaciones_dys\Aplicaciones PpD\` (la equivalente de `\\datoste\aplicaciones_dys\Aplicaciones PpD\`). El nombre es una propuesta, no una decisión.

## 1. Cadena de arranque

### 1.1. `ParaLanzadera`

`ParaLanzadera` es un `.accdb` sin tablas ni referencias propias salvo `Scripting` (`ParaLanzadera.accdb › MSysAccessStorage`). Tiene un formulario de arranque (`Form0BDInicio`) y dos módulos (`Entorno`, `Variables Globales`). Hoy en el espejo está como `.accdb` (`0Lanzadera/ParaLanzadera.accdb`, 626 688 bytes, 2024-06-03); la decisión 32 exige distribuirlo como `.accde`.

| Paso | Qué hace | Evidencia |
|---|---|---|
| 1 | Al cargar el formulario oculta la cinta y llama a `AbrirLanzadera`. Si hay error muestra un `MsgBox` y cierra Access. | `ParaLanzadera › Form_Form0BDInicio:13-52` |
| 2 | `EVE` fija `TempVars("EnLocal")="No"`, crea `Entorno` y **fuerza la evaluación de las 18 propiedades** de `ColItems`. Si una sola falla (ruta inalcanzable, fichero ausente), aborta con la lista de propiedades fallidas. | `ParaLanzadera › Variables Globales:54-130`, `Entorno:756-780` |
| 3 | Ruta de producción: fija en el código, `\\datoste\aplicaciones_dys\Aplicaciones PpD\`; exige que exista. De ella cuelgan `0Lanzadera\`, `00recursos\` y `0Lanzadera\recursos\`. | `ParaLanzadera › Entorno:108-115`, `:189`, `:351` |
| 4 | Exige que exista `0Lanzadera\recursos\ACTUALIZACIÓN DE OFFICE DE 32 A 64 BITS.docx` (propiedad `URLInstrucciones64bits`, dentro de `EVE`). | `ParaLanzadera › Entorno:81-87` |
| 5 | Versión de producción: lee `VersionAplicacion` del `.ini` `0Lanzadera\recursos\Lanzadera.ini` (sección `[Lanzadera]`, `GetPrivateProfileString`). | `ParaLanzadera › Entorno:432`, `:704`; `Variables Globales:132-159` |
| 6 | Versión del usuario: lee el mismo valor de `%APPDATA%\Aplicaciones DYSN\Lanzadera\Lanzadera.ini`. | `ParaLanzadera › Entorno:312`, `:391`, `:474`, `:741` |
| 7 | **No compara**: la comparación `VerLocal <> VerServidor` está comentada. Copia siempre, `0Lanzadera\recursos\Lanzadera.accde`, `.ini`, `.bmp` e `IconoAplicacion.ico` a `%APPDATA%\Aplicaciones DYSN\Lanzadera\`. | `ParaLanzadera › Variables Globales:190-199`, `:223-228` |
| 8 | Defecto en la copia del `.ini`: el origen y el destino son la misma ruta del servidor (`URLIniServidor` dos veces), de modo que el `.ini` local solo se crea por el bloque posterior, si no existe. | `ParaLanzadera › Variables Globales:196`, `:233-235` |
| 9 | Si no es Access de 64 bits (`#If Win64`), abre el `.docx` de instrucciones y se detiene. | `ParaLanzadera › Variables Globales:74-78`, `:217-221` |
| 10 | Abre la copia del usuario con `ShellExecute "open"` sobre `Lanzadera.accde` (la asociación de archivo decide qué ejecutable la abre) y cierra `ParaLanzadera`. | `ParaLanzadera › Variables Globales:243`; `Form_Form0BDInicio:39` |

Consecuencias para el servidor: la raíz de `ParaLanzadera` está compilada en su VBA (paso 3), de modo que cambiarla exige editar `Entorno:108` y recompilar el `.accde`. El `.accde` abre la copia propia del usuario en `%APPDATA%`, nunca una común. Al copiar siempre, la comparación de versión de `ParaLanzadera` no interviene.

### 1.2. La Lanzadera

| Paso | Qué hace | Evidencia |
|---|---|---|
| 1 | Lee su configuración de la tabla local `TbConfiguracionBackends` del propio front: `BackendActivo` (`PROD` o `LOCAL`), `BackendProduccion`, `BackendSandbox`, `RutaDirectorioAplicacion_PROD` y `_LOCAL`, `IDAplicacion`, `EnPruebas`. | `00_LANZADERA/src/modules/Variables Globales.bas:340-407` |
| 2 | La raíz de aplicaciones es el padre de `RutaDirectorioAplicacion_PROD` (o de `_LOCAL` si el backend activo es `LOCAL`); se exige que exista. | `00_LANZADERA/src/classes/Entorno.cls:225-247`, `:106-123`; `Variables Globales.bas:406-407`, `:480-495` |
| 3 | El front no tiene tablas vinculadas: abre `Lanzadera_Datos.accdb` por DAO con la ruta activa. `TbConfiguracion` del backend trae `Runtime=1`. | `Lanzadera.accdb` (0 vínculos); `Lanzadera_Datos.accdb › TbConfiguracion` |
| 4 | Comprueba si el usuario está en la oficina: su dirección IP debe contener `10.14.7`. Las aplicaciones con `EjecucionEnOficina=Sí` se rechazan si no. | `Variables Globales.bas:106`; `Funciones Genreales.bas:907-916`, `:1672-1676` |

### 1.3. Cada aplicación lanzada desde la Lanzadera

El método común es `Aplicacion.Lanzar` (`00_LANZADERA/src/classes/Aplicacion.cls:919-1114`). Los datos por aplicación salen de `TbAplicaciones` (`NombreCarpeta`, `NombreEjecutable`, `NombreCarpetaTemporal`, `NombreDirectorioRecursos`).

| Paso | Qué hace | Evidencia |
|---|---|---|
| 1 | Carpeta del servidor: `<raíz>\<NombreCarpeta>\` y `…\recursos\`; deben existir. | `Aplicacion.cls:215`, `:263-266` |
| 2 | Carpeta del usuario: `%APPDATA%\Aplicaciones DYSN\<NombreCarpetaTemporal>\`, que se crea si falta. | `Aplicacion.cls:468-471`, `:240-243` |
| 3 | Versión de producción: `VersionAplicacion` del `.ini` de `<carpeta>\recursos\<NombreBase>.ini` (`NombreBase` es el nombre del ejecutable sin extensión). | `Aplicacion.cls:498`, `:819`, `:1313-1335` |
| 4 | Versión del usuario: el mismo valor del `.ini` en `%APPDATA%\…\<NombreCarpetaTemporal>\`. | `Aplicacion.cls:840` |
| 5 | Si difieren (`<>`, cadena), copia `recursos\<NombreBase>.accde`, el icono, el `.bmp` y el `.ini` a `%APPDATA%`, y reescribe la propiedad `AppIcon` del `.accde` copiado. Si coinciden, solo copia lo que no exista localmente. **Se exige `.accde`**: `.accdb` no se busca. | `Aplicacion.cls:750`, `:776`, `:905`, `:1040-1092` |
| 6 | Abre con `"<MSACCESS.EXE>" "<copia local>" /cmd <correo del usuario>`. Para `CONDOR` y `No Conformidades Prueba` añade `/runtime` si `TbConfiguracion.Runtime=1`. | `Aplicacion.cls:1095-1106` |
| 7 | La búsqueda de `MSACCESS.EXE` solo conoce `…\Microsoft Office\OFFICE11..20\` y `…\Microsoft Office\root\Office16\` bajo `Program Files`. | `00_LANZADERA/src/modules/Variables Globales.bas:713-745` |
| 8 | Tres aplicaciones de prueba tienen lanzador propio con la carpeta fija: `GESTION RIESGOS PRUEBA`, `No Conformidades PRUEBA`, `Concesiones PRUEBA` (la tercera se invoca como `LanzarCondorPrueba`). | `Funciones Genreales.bas:1743-1771`, `:1890-1918`, `:2039-2067` |

Cada front, ya abierto, vuelve a resolver sus propios datos con su mecanismo (§2): configuración de backend en tabla local, `m_URLRutaAplicacionesRemotas` fijo en su `Variables Globales`, o vínculos de tabla con ruta grabada.

**Corrección a la hipótesis H-3.** Las líneas que cita la épica (`Aplicacion.cls:305` y `:668`) ya no corresponden al código: en el commit `544a323` la carpeta `%APPDATA%\Aplicaciones DYSN\` se construye en `:468` y la copia del front está en `:1042`.

### 1.4. Aplicaciones del catálogo (`Lanzadera_Datos.accdb › TbAplicaciones`)

| ID | Aplicación | Front | Carpeta en `R` | `%APPDATA%\Aplicaciones DYSN\…` | Oficina | Pruebas |
|---|---|---|---|---|---|---|
| 1 | Sirdee | `GestionPS` | `Sirdee` (carpeta vacía en el catálogo) | `Gestion PS` | No | No |
| 2 | AGEDYS ECO | `Gestion Proyectos Eco 30` | `Proyectos` | `Agedys Eco` | No | No |
| 3 | AGEDYS TEC | `GestionTecnicaProyectos` | `Proyectos` | `Agedys` | No | No |
| 4 | AGEDO | `Agedo20` | `AGEDO` | `AGEDO20` | Sí | No |
| 5 | Gestión de riesgos | `Gestion_Riesgos` | `Gestion Riesgos` | `Gestion Riesgos` | No | No |
| 6 | BRASS | `Gestion_Brass_Gestion` | `Brass` | `Brass` | No | No |
| 8 | No conformidades | `NoConformidades` | `No Conformidades` | `No Conformidades` | No | No |
| 10 | Registro | `Registro_Ent_Salida` | `Registros` | `Registro` | No | No |
| 12 | Lanzadera | `Lanzadera` | `0Lanzadera` | `Lanzadera` | No | No |
| 16 | Seguridad | `Seguridad` | `Seguridad` | `Seguridad` | Sí | No |
| 17 | HPS | `HPS` | `HPS` | `HPS` | Sí | No |
| 18 | Gestión contratos | `GestionContratos` | `GESTION CONTRATOS` | `GESTION CONTRATOS` | Sí | No |
| 19 | Expedientes | `Expedientes` | `EXPEDIENTES` | `EXPEDIENTES` | No | No |
| 20 | SICA | `SICA` | `SICA` | `SICA` | Sí | No |
| 21 | AGEDYS | `AGEDYS` | `AGEDYS` | `Agedys` | No | No |
| 22 | Solicitudes HPS | `Solicitudes_HPS` | `SOLICITUDES HPS` | `SOLICITUDES HPS` | No | No |
| 23 | CONDOR | `Condor` | `CONDOR` | `Condor` | No | Sí |
| 51, 61, 81 | Gestión de riesgos, BRASS y No conformidades **prueba** | los de producción | `Gestion Riesgos Prueba`, `BRASS PRUEBA`, `No Conformidades Prueba` | `… Prueba` / `BRASS PRUEBA` | No | 51 No; 61 y 81 Sí |
| 101 | RegistroAntiguo | `Registro` | `Registros` | (sin valor) | — | — |
| 171, 191, 221 | HPS, Expedientes y Solicitudes HPS **prueba** | los de producción | `HPS PRUEBA`, `EXPEDIENTES PRUEBA`, `SOLICITUDES HPS PRUEBA` | `HPS PRUEBA`, `Expediente Prueba`, `SOLICITUDES HPS PRUEBA` | 171 Sí; 191 y 221 No | 171 Sí; 191 y 221 No |
| 231, 300, 301 | CONDOR, AGEDYS ECO y AGEDYS TEC **prueba** | los de producción | `CONDOR PRUEBA`, `Proyectos Prueba` (×2) | `Condor Prueba` (×2), `Agedys Prueba` | No | Sí |

Dos aplicaciones comparten la carpeta `%APPDATA%` `Agedys` (3 y 21) y dos la `Condor Prueba` (231 y 300): un `.accde` de una pisa al de la otra.

## 2. Dónde se guarda una ruta de producción

Resumen de ocurrencias de `\\datoste` (y de las demás rutas de producción) por tipo. Entre paréntesis, el mecanismo del que depende el cambio.

| Tipo | Ocurrencias | Cambio en el servidor |
|---|---|---|
| Ficheros `.ini` del espejo (excluidas `Versiones`) | 18 ficheros, 52 líneas con `DATOSTE`, `192.168.1.37`, `10.73.54.85` o `\\` | Datos: editar o recopiar con la raíz nueva |
| Tablas de `Lanzadera_Datos.accdb` | 31 valores `\\datoste`, 2 `\\10.14.7.52`, 2 `\\192.168.1.37`, 1 `\\nasdatos1`, 3 unidades locales | Datos: `UPDATE` sobre las tablas de §2.2 |
| `TbConfiguracionBackends` de los fronts | 6 fronts × 2 columnas de producción = 12 valores | Datos: configuración local de cada front |
| Tablas vinculadas (`Connect`) en fronts | 221 en 5 fronts de desarrollo; 82 + 76 + 75 + 20 + 13 en 5 `.accde` del espejo | Re-vincular, o reconstruir el front |
| Tablas vinculadas en backends del propietario | 35 a `\\datoste` (HPST, `Tareas_datos`, `Tareas_datos1`); 102 a `C:\00repos\datos` | Re-vincular los 137 |
| Literales en el VBA (sin pruebas) | 21 líneas `\\datoste`, 13 `\\10.14.7.52`, 16 rutas OneDrive local | **Recompilar** el front, o aliasar la ruta |
| Filas de datos de negocio con rutas | ≈ 58 000 valores con unidad, UNC o URL en 6 backends | No se reescriben; ver §2.5 |
| Automatización (`env-config.json`, `Environment.ps1`, scripts de despliegue) | 11 rutas de producción + raíz `\\datoste\aplicaciones_dys\Administrador` | Se parametriza con `.env` |

### 2.1. Ficheros `.ini` del espejo

| Fichero (espejo) | Valor (patrón) | Qué debe cambiar |
|---|---|---|
| `0Lanzadera/recursos/lanzadera.ini` | `NombreServidor=DATOSTE`, `NombreServidor1=192.168.1.37`, `URLDirectorioAplicacionEnProduccion_Rel=\aplicaciones_dys\Aplicaciones PpD\0Lanzadera\`, `UsuariosAdministradores=…` | Comprobar si se usan (no hay lectura en `00_LANZADERA/src`); ajustar a `R` |
| `AGEDO/Agedo20.ini` (y `recursos/`, y copia `_Conflict`) | `NombreServidor=DATOSTE`, `NombreServidor1=192.168.1.37`, `IPServidorCorreo=10.73.54.85` | Servidor de correo (véase el complementario, §6) |
| `HPS/HPS.ini` (y `recursos/`) | `NombreServidor=DATOSTE`, `NombreServidor1=192.168.1.37` | Ídem |
| `Seguridad/Seguridad.ini` (y `recursos/`) | `NombreServidor=DATOSTE`, `NombreServidor1=192.168.1.37`, `CorreoDiferido` | Ídem |
| `Sirdee/GestionPS.ini` (y `recursos/`) | `URLDirectorioAplicacionEnProduccion=\\DATOSTE\spica2011\Canal Ofertas Pedidos Facturas SPICA\`, `IPServidorCorreo=10.73.54.85` | Otra raíz (`spica2011`), fuera de `Aplicaciones PpD` |
| `BRASS/recursos/Gestion_Brass_Gestion.ini` (y copia `_Conflict`), `REGISTROS/recursos/Registro_Ent_Salida.ini` | `NombreServidor=DATOSTE`, `NombreServidor1=192.168.1.37` o `RPCABA`, `URLDirectorioAplicacionEnProduccion_Rel=\aplicaciones_dys\Aplicaciones PpD\<carpeta>\`; carpetas relativas a `recursos\` (`..\Anexos\`, `..\Facturas\`, `..\ENTRADAS\`, …); Registro, además, `IPServidorCorreo=10.73.54.85` | Las carpetas relativas obligan a copiar el árbol completo de cada aplicación |
| `00Recursos/Tareas/Tareas.ini` (y `recursos/`) | `URLDirectorioAplicacionEnProduccion=\\DATOSTE\aplicaciones_dys\Aplicaciones PpD\TAREAS\`, `IPServidorCorreo=10.73.54.85` | La carpeta `TAREAS` no existe en el espejo |
| `00Recursos/Config.ini` | `Servidor=RPCABA`, `ServidorOficina=NASDATOS1`, `CarpetaALanzadera=aplicaciones_dys\Aplicaciones PpD\0Lanzadera\`, `PassLanzadera` (secreto en claro, no se reproduce) | Retirar el secreto; no hay lectura en `00_LANZADERA/src` |
| `SOLICITUDES HPS/config/config_produccion.ini` (y `… PRUEBA/`) | `db_path`, `ruta_plantillas`, `ruta_imagenes`, `ruta_excel`, `ruta_logs` bajo `\\datoste\…\SOLICITUDES HPS\`; `SMTP_SERVER=10.73.54.85` | Las 4 rutas a `R`; el SMTP, véase el complementario |

El `.ini` de versión (`VersionAplicacion=…`) no contiene rutas propias, pero su valor gobierna la copia (§1.3). La versión publicada en `0Lanzadera/lanzadera.ini` (2026-014) y la de `recursos/lanzadera.ini` (2026-004) no coinciden con la última carpeta de `Versiones` (2026-021).

### 2.2. Tablas de `Lanzadera_Datos.accdb`

`TbAplicaciones` **no guarda rutas**: solo nombres de carpeta y de fichero (§1.4); las rutas se componen en el código. Las tablas con rutas son:

| Tabla.campo | Patrón del valor | Filas | Qué debe cambiar |
|---|---|---|---|
| `TbUbicaciones.Ubicacion` | 8 raíces: `\\DATOSTE\aplicaciones_dys\Aplicaciones PpD\`, `\\192.168.1.37\…`, `\\10.14.7.52\…`, `C:\Utilidades\…` | 8 | Añadir una fila `R` o reapuntar la de `TdE`; no se ha hallado su lectura en `00_LANZADERA/src` |
| `TbAplicacionesParametros.Valor` | `\\nasdatos1\Archivo_Oficial\Sistema_Calidad\…`, `D:\Mis Facturas`; otros 13 valores con `[URLDirectorioDocumentacion]` / `[URLDirectorioAplicaciones]` | 2 (+13 con marcador) | Los marcadores se resuelven solos al cambiar la raíz; los dos absolutos, no |
| `TbUsuariosCorreosEnvio.URLAdjunto` | `\\DATOSTE\aplicaciones_dys\Aplicaciones PpD\0Lanzadera\AYUDA\Informacion.docx`, `…\recursos\Lanzadera.lnk` | 29 de 1 042 | Datos históricos de correos: no se reescriben; cuidado con los pendientes |
| `TbUsuariosCorreosEnvio.Cuerpo` | Texto de errores con `\\DATOSTE\…\BRASS` | 2 | Ninguno (texto) |
| `TbAplicacionesEdicionesCambios.Cambio` | Texto que menciona DATOSTE | 6 | Ninguno (texto) |
| `TbCorreosEnviados` (vinculada) | `DATABASE=C:\00repos\datos\Correos_datos.accdb` | 1 vínculo | Re-vincular a `R\00Recursos\Correos_datos.accdb` |

### 2.3. Configuración de backend en los fronts (`TbConfiguracionBackends`)

| Front (origen) | `BackendActivo` | `BackendProduccion` / `RutaDirectorioAplicacion_PROD` | Cambio |
|---|---|---|---|
| Lanzadera 2026-021 (espejo) | `PROD` | `\\datoste\aplicaciones_dys\Aplicaciones PpD\0Lanzadera\Lanzadera_Datos.accdb` y la carpeta | Cambiar las dos columnas a `R\0Lanzadera\` |
| Expedientes 2026-009 (espejo) | `PROD` | `…\EXPEDIENTES\Expedientes_datos.accdb` y carpeta | Ídem, `R\EXPEDIENTES\` |
| Solicitudes HPS 2026-002 (espejo) | `PROD` | `…\SOLICITUDES HPS\Solicitudes_HPS_datos.accdb` y carpeta | Ídem |
| No conformidades 2026-011 (espejo) | `PROD` | `…\No Conformidades\NoConformidades_Datos.accdb` y carpeta | Ídem |
| No conformidades prueba PRUEBA-004 (espejo) | `PROD` | `…\No Conformidades Prueba\NoConformidades_Datos.accdb`, `EnDesarrollo=Sí` | Ídem; confirmar el valor de `EnDesarrollo` |
| AGEDYS ECO (desarrollo) | `PROD` | `…\Proyectos\AGEDYS_DATOS.accdb` y carpeta | Ídem, `R\Proyectos\` |

Las columnas `_LOCAL`, `BackendSandbox` y `BackendTest` apuntan a `C:\00repos\datos\…` o a la carpeta OneDrive del desarrollador y no se usan con `BackendActivo=PROD`. La contraseña del backend va en `PasswordBackend` (no se reproduce). La publicación 2026-009 de Expedientes conserva **4 vínculos a `C:\00repos\datos\Expedientes_datos.accdb`** en el `.accdb` de `Versiones`.

### 2.4. Tablas vinculadas

| Front | Vínculos (destino, patrón `\\datoste\…\Aplicaciones PpD\`) | Cambio |
|---|---|---|
| `GestionTecnicaProyectos.accdb` (desarrollo) | 127: `Proyectos\AGEDYS_DATOS` 101, `EXPEDIENTES\Expedientes_datos` 11, `AGEDO\AGEDO20_Datos` 4, `0Lanzadera\Lanzadera_Datos` 4, `REGISTROS\Registro_Ent_Salida_Datos` 4, `00Recursos\Correos_datos` 1, `GESTION RIESGOS\…` 1, `REGISTROS\Registro_Datos` 1 | Re-vincular a `R` |
| `Gestion_Brass_Gestion.accdb` (desarrollo; `Versiones\2026-003` igual) | 57 a `BRASS\Gestion_Brass_Gestion_Datos` | Ídem |
| `GestionContratos.accdb` y `.accde` 2025-001 | 20 a `GESTION CONTRATOS\GestionContratos_datos` | Ídem; el catálogo declara `ConClaTab.accdb` como datos (§5 del complementario) |
| `HPS.accdb` 2026-005 | 5: `HPS\HPST` 3, `EXPEDIENTES\Expedientes_datos` 2 | Ídem |
| `Registro_Ent_Salida.accdb` y `.accde` 2025-001 | 13 (`REGISTROS` y `Registros`, `Proyectos`, `0Lanzadera`, `00Recursos`) | Ídem; la ruta mezcla `REGISTROS` y `Registros` |
| `Agedo20.accde` 2026-001 (espejo) | 82: `AGEDO20_Datos` 63, `AGEDYS_DATOS` 15, `Registro_Ent_Salida_Datos` 2, `Lanzadera_Datos` 1, `Correos_datos` 1 | Ídem |
| `Agedo20.accde` de `recursos` (2022) | 76 a `\\10.14.7.52\Utilidades\Aplicaciones PpD\…` (servidor antiguo) | Obsoleto: sustituir por 2026-001 |
| `Gestion_Brass_Gestion.accde` de `recursos` (2022) | 75 a `\\DATOSTE\…\BRASS` y `\Brass` | Obsoleto: reconstruir |
| Backends del propietario | HPST 9, `Tareas_datos` 13, `Tareas_datos1` 13 a `\\datoste`; otros 12 backends: 102 a `C:\00repos\datos` | Re-vincular (35 + 102) |

Los fronts sin vínculos (Lanzadera, CONDOR, Gestión de riesgos, Seguridad, SICA, Expedientes, HPS en `recursos`) abren el backend por DAO desde `m_URLRutaAplicacionesRemotas` o desde `TbConfiguracionBackends` (§2.3 y §2.5).

### 2.5. Literales en el VBA (sin pruebas) y datos con rutas

| Aplicación | `path:line` | Valor (patrón) | Cambio |
|---|---|---|---|
| AGEDYS | `00_AGEDYS/src/modules/Variables Globales.bas:686` | `m_URLRutaAplicacionesRemotas = "\\datoste\aplicaciones_dys\Aplicaciones PpD\"` | Recompilar con `R` |
| AGEDYS | `00_AGEDYS/src/modules/Módulo1.bas:332` | Sustituye `O:\` por `\\10.14.7.52\Archivo_Oficial\` | Fuera de `R`: unidad del archivo oficial |
| BRASS | `00_BRASS/src/modules/Variables Globales.bas:299` | Ídem raíz | Recompilar |
| BRASS | `00_BRASS/src/modules/Funciones Generales.bas:1329` | `\\10.14.7.52\utilidades\Aplicaciones PpD\AGEDO\recursos\Agedo20.accde` | Apunta al servidor antiguo |
| CONDOR | `00_CONDOR/src/modules/Variables Globales.bas:87`, `:89` | Raíz remota y local (`C:\Users\adm1\Telefonica\…`) | Recompilar |
| CONDOR | `00_CONDOR/src/modules/Módulo1.bas:15` | `\\datoste\…\CONDOR\condor_datos.accdb` con contraseña en el literal (no se reproduce) | Depuración; retirar o parametrizar |
| Contratos | `00_CONTRATOS/src/modules/Variables Entorno.bas:122` | Ídem raíz | Recompilar |
| Contratos | `00_CONTRATOS/src/classes/Entorno.cls:99`, `:101` | Anexos en `C:\OneDrive\…` o `\\10.14.7.52\logistica\Gerencia_Logistica\SEGURIDAD ACTUAL\12 GESTION CONTRATOS\Anexos\` | Servidor antiguo |
| Expedientes | `00_EXPEDIENTES/src/modules/modOrigenDatos.bas:18`, `:20` | Producción `\\datoste\Aplicaciones_dys\Aplicaciones PpD\EXPEDIENTES` y pruebas `C:\00repos\datos\|…\00_datos_prueba` | Recompilar |
| Gestión de riesgos | `00_GESTION_RIESGOS/src/modules/Variables Globales.bas:279` | Ídem raíz | Recompilar |
| HPS | `00_HPS/src/modules/VariablesEntorno.bas:345`, `:357` | Comprueba la raíz (`m_AccesoADatosTE`) y la fija | Recompilar; sin raíz, el modo es «sin acceso» |
| HPS | `00_HPS/src/classes/Entorno.cls:1108` y `Form_FormInicial01Lateral.form.txt:1806` | `…\HPS\Recursos\` y `Picture` del semáforo | Recompilar; el `Picture` está en el formulario |
| HPS | `00_HPS/src/classes/Entorno.cls:1040`, `:1074`, `:1140`; `UsuarioServicio.cls:656`, `:660`; `UsuarioLifecycleTransactionCoordinator.cls:378-379`, `:831`, `:881` | `\\10.14.7.52\hps_anexos\HPS\`, `…\HISTORICO\`, `…\SICA\` | Carpeta de anexos de otro servidor |
| Lanzadera | `00_LANZADERA/src/modules/Config_BackendHelper.bas:6-7`; `MigracionesBackend.bas:29-30` | Valores por defecto y rutas de migración/pruebas (`…\00_datos_prueba`) | No intervienen en producción con `PROD` |
| No conformidades | `00_NO_CONFORMIDADES/src/classes/Entorno.cls:671`, `:702`, `:734`; `Informe.cls:183` | Tres vídeos `.mp4` de `…\No Conformidades\Anexos\Doc Ayuda\` y el logo de `EXPEDIENTES\recursos\iconos\` | Recompilar o copiar los ficheros |
| Registros | `00_REGISTROS/src/modules/Variables de Entorno.bas:214` | Ídem raíz | Recompilar |
| Seguridad | `00_SEGURIDAD/src/modules/Variables de Entorno.bas:290`; `classes/Entorno.cls:123` | Raíz y `\\10.14.7.52\utilidades\Aplicaciones PpD\Seguridad\ANEXOS\` | Recompilar; anexos de otro servidor |
| Todas (8) | `Funciones Generales.bas` de AGEDYS (:8688), BRASS (:7850), Contratos (:660), Riesgos (:8383), Registros (:3064), Seguridad (:1548), HPS (:4240), Lanzadera (`Funciones Genreales.bas:2659`) | `…\Telefonica\Aplicaciones_dys.TMETF - Aplicaciones PpD\` bajo la carpeta `*OneDrive*` de `C:\` | En Seguridad solo se usa con `DatosEnLocal=Sí` (`Variables de Entorno.bas:278-285`); las demás siguen el mismo patrón, sin verificar |

**Datos con rutas de negocio** (valores que empiezan por unidad, UNC o URL, sin tablas de registro): `AGEDO20_Datos` ≈ 23 100 (`O:` 11 018, `Q:` 4 933, `U:` 3 067, `\\datoste` 1 189, `I:` 755, `C:` 617…), `AGEDYS_DATOS` ≈ 34 800 (`\\datoste` 11 011, `U:` 10 932, `C:` 7 056, `D:` 2 072, `\\10.14.7.52` 1 454…), `Gestion_Brass_Gestion_Datos` 42 (`U:`), `Expedientes_datos` 192 (`O:` 118, SharePoint 52), `Solicitudes_HPS_datos` 7 (`\\datoste`), `Registro_Datos` 2 (`Q:`). La unidad `U:` apunta a `\\datoste\…\Aplicaciones PpD` (`U:\Aplicaciones PpD\AGEDO\ALMACEN\…`), `O:` y `Q:` al archivo oficial y a `Comun-importante`. Estos valores son datos: las aplicaciones abren los documentos tal cual, de modo que en el servidor solo funcionan si existe la unidad. La decisión de montarlas, ignorarlas o aliasarlas queda abierta (§5 del complementario).

## 3. Conjunto de ficheros que copiar

**Origen de los backends.** Los backends del ensayo salen de las copias del propietario en `C:\00repos\datos\*.accdb` (fuente de solo lectura): el despliegue las **copia**, nunca las mueve ni las modifica. Los fronts y los recursos salen del espejo (la fuente de las versiones publicadas), con la salvedad de §3.1.

### 3.1. Fronts, versión y variantes de prueba

| Aplicación | Front de producción (`R\<carpeta>\recursos\`) | Versión (`.ini`) | Estado en el espejo | Variante de prueba |
|---|---|---|---|---|
| Lanzadera | `Lanzadera.accde` | `recursos\lanzadera.ini` = 2026-004; `0Lanzadera\lanzadera.ini` = 2026-014; `Versiones` hasta 2026-021 | `Lanzadera.accde` de 2022-07-13 (5,4 MB, **sin tablas ni vínculos**); `Versiones\*\Lanzadera.accdb` | — |
| ParaLanzadera | `0Lanzadera\ParaLanzadera.accdb` (debe pasar a `.accde`) | `Versiones Paralanzadera\` (1.00.00 … 2024-03) | `.accdb` de 2024-06-03 | — |
| AGEDO | `Agedo20.accde` | 2024-003 (`recursos`), 2026-001 (`Versiones`) | `recursos\`: 2022-08-27 (vínculos al servidor antiguo); `Versiones\2026-001\Agedo20.accde` de 2026-02-27 | — |
| BRASS | `Gestion_Brass_Gestion.accde` | — | `recursos\`: 2022-08-27; `Versiones\2026-003` solo `.accdb` | `BRASS PRUEBA` (ID 61): sin carpeta |
| CONDOR | `Condor.accde` | 2026-005.1 (`.ini` raíz); `Versiones\2026-006` | Solo `.accdb` en `Versiones` | `CONDOR Prueba`: solo `Versiones\2025-000\condor.accdb` |
| Expedientes | `Expedientes.accde` | 2026-005 (`recursos`), `Versiones\2026-009` | `recursos\Expedientes.accde` de 2026-04-30 | `EXPEDIENTES PRUEBA` (ID 191): sin carpeta |
| Gestión contratos | `GestionContratos.accde` | 2024-004, `Versiones\2025-001` | `.accde` solo en `Versiones\2025-001` | — |
| Gestión de riesgos | `Gestion_Riesgos.accde` | 2026-007.4 (`recursos`), `Versiones\2026-007.5` | `.accde` en la raíz de la carpeta (2026-04-15), no en `recursos` | `GESTION RIESGOS PRUEBA` (ID 51): sin carpeta |
| HPS | `HPS.accde` | 2024-021 (raíz), `Versiones\2026-005` | `recursos\HPS.accde` de 2023-10-19 | `HPS PRUEBA` (ID 171): sin carpeta |
| No conformidades | `NoConformidades.accde` | `Versiones\2026-011` | **Ningún `.accde`**; solo `.accdb` | `No Conformidades Prueba`: `Versiones\PRUEBA-004\NoConformidades.accde` (9,7 MB) |
| Registro | `Registro_Ent_Salida.accde` | 2024-009, `Versiones\2025-001` | `.accde` solo en `Versiones\2025-001` | — |
| Seguridad | `Seguridad.accde` | 2024-008, `Versiones\2025-001` | `.accde` solo en `Versiones\2025-001` | — |
| SICA | `SICA.accde` | 2024-004 | Solo `.accdb` | — |
| Solicitudes HPS | `Solicitudes_HPS.accde` | `Versiones\2026-002` | Solo `.accdb` | `SOLICITUDES HPS PRUEBA`: sin front |
| Sirdee | `GestionPS.accde` | 2024-003 | Solo `.accdb` (`Sirdee\GestionPS.accdb`, `Lanzador.accdb`) | — |
| AGEDYS ECO / TEC | `Gestion Proyectos Eco 30.accde`, `GestionTecnicaProyectos.accde` | `Proyectos\*.ini` | Sin `.accde` | `Proyectos Prueba` (IDs 300, 301): sin carpeta |

En `recursos\`, que es donde los lee la Lanzadera, el espejo tiene `.accde` de solo 5 aplicaciones (Lanzadera, AGEDO, BRASS, Expedientes y HPS) y únicamente el de Expedientes es de 2026. Otros 6 `.accde` están en `Versiones` o en la raíz de la carpeta. Para el resto no hay `.accde`: debe compilarse (`compile_binary`) a partir de la última versión de `Versiones` o aportarlo el propietario. Las carpetas de prueba que faltan en el espejo (`BRASS PRUEBA`, `EXPEDIENTES PRUEBA`, `HPS PRUEBA`, `GESTION RIESGOS PRUEBA`, `Proyectos Prueba`, `00_datos_prueba`) las crea el despliegue.

### 3.2. Backends (`C:\00repos\datos\*.accdb`, copiar a `R`)

| Fichero | Tamaño (bytes) | Fecha | Destino en `R` | Aplicación |
|---|---|---|---|---|
| `Lanzadera_Datos.accdb` | 5 902 336 | 2026-12-10 | `0Lanzadera\` | Lanzadera, identidad común |
| `AGEDYS_DATOS.accdb` | 71 897 088 | 2026-12-09 | `Proyectos\` | AGEDYS ECO, TEC, AGEDYS |
| `AGEDO20_Datos.accdb` | 27 815 936 | 2026-12-02 | `AGEDO\` | AGEDO |
| `Expedientes_datos.accdb` | 20 545 536 | 2026-12-10 | `EXPEDIENTES\` | Expedientes (**pendiente de recopiar de producción**, §5 del complementario) |
| `Gestion_Riesgos_Datos.accdb` | 24 449 024 | 2026-12-08 | `GESTION RIESGOS\` | Gestión de riesgos |
| `Gestion_Brass_Gestion_Datos.accdb` | 66 097 152 | 2026-11-20 | `BRASS\` | BRASS |
| `NoConformidades_Datos.accdb` | 13 983 744 | 2026-12-07 | `No Conformidades\` | No conformidades |
| `Registro_Ent_Salida_Datos.accdb` | 11 239 424 | 2026-12-04 | `REGISTROS\` y `Registros\` | Registro |
| `Registro_Datos.accdb` | 5 193 728 | 2026-12-04 | `REGISTROS\` | Registro (vinculada) |
| `Seguridad_datos.accdb` | 2 752 512 | 2026-12-10 | `Seguridad\` | Seguridad |
| `HPST.accdb` | 7 938 048 | 2026-12-09 | `HPS\` | HPS |
| `Solicitudes_HPS_datos.accdb` | 13 631 488 | 2026-11-30 | `SOLICITUDES HPS\` | Solicitudes HPS |
| `GestionContratos_datos.accdb` | 1 904 640 | 2026-12-09 | `GESTION CONTRATOS\` | Gestión contratos |
| `condor_datos.accdb` | 2 236 416 | 2026-12-04 | `CONDOR\` | CONDOR |
| `Control_Cambios_datos.accdb` | 704 512 | 2025-02-03 | `CONTROL CAMBIOS\` | Control de cambios |
| `Correos_datos.accdb` | 418 058 240 | 2026-12-07 | `00Recursos\` | Cola de correo, común |
| `Tareas_datos1.accdb` | 72 118 272 | 2026-12-04 | `00Recursos\` | Automatización (`AUTOMATIZACION_TASK_DATABASE`) |
| `Tareas_datos.accdb` | 34 852 864 | 2026-11-23 | `00Recursos\` | Copia de seguridad antigua (`CopiaDatosTE.vbs`) |

Total: 18 ficheros, 801 320 960 bytes (764 MiB). Sin copia del propietario: `SICA_Datos.accdb`, `GestionPS_Datos.accdb` y `ConClaTab.accdb` (declarado por el catálogo para Contratos); el espejo tiene las dos primeras de 2022-2023. Las carpetas `C:\00repos\datos\*-local`, `*-pg` y `*-ref` son copias de trabajo y **no** forman parte del conjunto.

Backends de las variantes de prueba: cada carpeta «Prueba» declara el suyo con el mismo nombre (por ejemplo `No Conformidades Prueba\NoConformidades_Datos.accdb`, §2.3); el ensayo los obtiene copiando el backend de producción correspondiente. Las rutas de pruebas `00_datos_prueba\` (Lanzadera, Expedientes, Automatización UAT) tampoco existen en el espejo.

### 3.3. Recursos compartidos y Automatización

| Elemento | Contenido (espejo) | Lo lee |
|---|---|---|
| `00Recursos\` | `iconos\` (12 ficheros, 3,4 MB), `Tareas\`, `00APIS\`, `Config.ini`, `Festivos.txt` (116 KB), `CSS.txt`, `Encriptar.exe` | Aplicaciones, `ParaLanzadera` (`URLAplicacionesRecursosServidor`, `Entorno:189`), Automatización |
| `0Lanzadera\recursos\` | 108 ficheros, 9,5 MB: `Lanzadera.accde`, `lanzadera.ini`, `.bmp`, `.ico`, `ico\`, `iconos\`, `iconosArbol\`, `InstalarFrx.pdf`, PDF y DOCX de Media Player | `ParaLanzadera`, Lanzadera |
| `0Lanzadera\` (raíz) | `ParaLanzadera.accdb`, `Lanzadera.accdb`, `ACTUALIZACIÓN DE OFFICE DE 32 A 64 BITS.docx`, `ANEXOS\AYUDA\`, `Versiones\`, `Versiones Paralanzadera\` | `ParaLanzadera` exige el `.docx` en **`recursos\`**, y el espejo lo tiene en la raíz |
| `<app>\recursos\` | Iconos, `.bmp`, `.ini`, plantillas `.docx`/`.xlsx` y logos de cada aplicación | `Aplicacion.Lanzar` copia solo `.accde`, icono, `.bmp` e `.ini`; el resto lo lee la aplicación del servidor |
| `<app>\ANEXOS`, `Anexos\`, `Doc Ayuda\`, `iconos\` | Anexos y ayuda (p. ej. vídeos `.mp4` de No conformidades) | Cada aplicación |
| `CSS.txt` (raíz de `R`) | Estilos de los correos HTML | Automatización (`AUTOMATIZACION_CSS_FILE`, `00_Automatizacion/config/env-config.json:124`) |
| `SOLICITUDES HPS\recursos\Plantillas\SOLICITUDES_HPS\HTML` | Plantillas del correo de HPS | Automatización (`:96`) |
| `Administrador\` en `\\datoste\APLICACIONES_DYS\` | Raíz de la instalación de Automatización (`bats`, `Log`, `UAT`) | `00_Automatizacion/config/Environment.ps1:432` |

Automatización ya se parametriza por `.env` (`AUTOMATIZACION_*_DATABASE`, véase el complementario, §6); su perfil de producción apunta a 9 backends y 2 ficheros en `\\datoste` (`env-config.json:54-124`, `:354-364`).
