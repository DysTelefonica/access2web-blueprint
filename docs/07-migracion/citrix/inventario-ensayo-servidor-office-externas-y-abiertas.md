# Inventario para el ensayo en el servidor de aplicaciones: Office, dependencias externas y preguntas abiertas

Complemento del [inventario principal](inventario-ensayo-servidor-aplicaciones.md), que contiene las secciones 1 a 3 (cadena de arranque, rutas de producción y conjunto de ficheros). Aquí se recogen la sección 4 (dependencias de Office), la sección 5 (preguntas abiertas) y la sección 6 (dependencias externas, con su sustituto en el servidor). Es un inventario de solo lectura. Las rutas `00_X/…` son relativas a `C:\00repos\codigo`. Se llama **`R`** a `D:\Aplicaciones_dys\Aplicaciones PpD\` y **`X`** a `D:\Aplicaciones_dys\externo-simulado\`; ambos nombres son propuestas.

## 4. Dependencias de Office

La comprobación de la decisión 32 no bloquea por sí sola: lista lo que necesita un Office instalado. Hay dos fuentes. La primera es el VBA, con instanciaciones de `Excel.Application`, `Word.Application` u `Outlook.Application` (ocurrencias de código ejecutable, sin pruebas ni bancos de ensayo). La segunda son las referencias del proyecto VBA de cada front, leídas del flujo `dir` de `MSysAccessStorage` en los `.accdb` de desarrollo.

### 4.1. Automatización de Word, Excel y Outlook (por aplicación)

| Aplicación | Excel | Word | Outlook | Otros usos de exportación | Primera ocurrencia (`path:line`) |
|---|---|---|---|---|---|
| AGEDYS | 4 | 6 | 0 (solo `MsgBox` de depuración que consulta la ruta de las aplicaciones de Office, `Módulo1.bas:413-418`) | `OutputTo` XLS 2, PDF de Access 2 | `00_AGEDYS/src/classes/Consultas.cls:180`; Word `Form_FormCondicionamientoMotivos.cls:323` |
| AGEDYS ECO | 6 | 4 | 0 | `OutputTo` XLS 1, PDF de Access 1 | `00_AGEDYS_ECO/src/classes/ConsultaOperaciones.cls:970`; Word `AdjudicacionCartaOperaciones.cls:546` |
| BRASS | 9 | 2 | 0 | — | `00_BRASS/src/classes/Factura.cls:3539`; Word `:5076` |
| CONDOR | 0 | 8 | 0 | PDF de Access 3 | `00_CONDOR/src/classes/DocumentoServicio.cls:44` |
| Contratos | 0 | 0 | 0 | `OutputTo` XLS 2 (`Módulo1.bas:17`, `:38`) | `00_CONTRATOS/src/modules/Módulo1.bas:17` |
| Expedientes | 1 | 0 | 0 | — | `00_EXPEDIENTES/src/modules/FUNCIONES UTILES.bas:1821` |
| Gestión de riesgos | 3 | 0 | 0 | PDF de Access 1 (`ExcelInforme.bas:191`) | `00_GESTION_RIESGOS/src/classes/Proyecto.cls:3039` |
| HPS | 3 | 0 | 0 | `OutputTo` XLSX 1 | `00_HPS/src/modules/Funciones Generales.bas:299` |
| Solicitudes HPS | 1 | 0 | 0 | — | `00_HPS_SOLICITUDES/src/modules/FUNCIONES UTILES.bas:2056` |
| Lanzadera | 1 | 0 | 0 | — | `00_LANZADERA/src/modules/Funciones Genreales.bas:2267` |
| No conformidades | 2 | 1 | 0 | — | `00_NO_CONFORMIDADES/src/modules/FuncionesGenerales.bas:3955`; Word `classes/Informe.cls:58` |
| Registro | 1 | 0 | 0 | — | `00_REGISTROS/src/modules/Funciones Generales.bas:1652` |
| Seguridad | 2 | 0 | 0 | `OutputTo` XLSX 1 | `00_SEGURIDAD/src/modules/Funciones Generales.bas:463` |
| SICA, Sirdee, `ParaLanzadera` | — | — | — | Sin fuente exportada (SICA y Sirdee) o sin Office (`ParaLanzadera`) | No evaluable |

Totales: 33 instanciaciones de Excel en 11 aplicaciones, 21 de Word en 5 y ninguna de Outlook. `OutputTo` a XLS/XLSX y la exportación a PDF de Access usan el motor de Access y no necesitan Office: se incluyen para que la comprobación no las cuente como dependencia.

### 4.2. Referencias del proyecto VBA (front de desarrollo)

| Aplicación | Referencias de Office o de componentes que Office instala | Otras referencias no estándar |
|---|---|---|
| Lanzadera | — | `MSCOMCTL.OCX` (Common Controls 6.0), `msxml6.dll`, ADO 6.1 |
| AGEDYS TEC | Word 16.0 (`MSWORD.OLB`), Excel 16.0 (`EXCEL.EXE`) | `MSCOMCTL.OCX`, Windows Media Player (`wmp.dll`) |
| AGEDYS ECO | Word 16.0, Excel 16.0 | `MSCOMCTL.OCX` |
| BRASS | Word 16.0, Excel 16.0 | `wmp.dll` |
| CONDOR | Word 16.0, Office 16.0 Object Library (`MSO.DLL`) | `MSCOMCTL.OCX` |
| Contratos | — | Microsoft Forms 2.0 (`FM20.DLL`) |
| Expedientes | Excel 16.0 | `MSCOMCTL.OCX`, `mshtml.tlb`, ADO 6.1 |
| Gestión de riesgos | Word 16.0, Excel 16.0 | `MSCOMCTL.OCX`, ADO 6.1 |
| HPS | — | ADO 6.1 |
| Solicitudes HPS | Excel 16.0 | ADO 6.1 |
| No conformidades | Word 16.0, Excel 16.0 | ADO 6.1 |
| Registro | — | — |
| Seguridad | — | `wmp.dll` |
| `ParaLanzadera` | — | — |

Todas incluyen además `Scripting` (`scrrun.dll`), `stdole2.tlb` y el motor DAO (`ACEDAO.DLL`), que el Runtime aporta. Consecuencias que debe verificar el ensayo, con un `.accde` compilado y en el servidor sin Office:

1. Sin Word ni Excel instalados, las referencias a `MSWORD.OLB` y `EXCEL.EXE` quedan **rotas**: las 8 aplicaciones con esas referencias (AGEDYS TEC, AGEDYS ECO, BRASS, CONDOR, Expedientes, Gestión de riesgos, Solicitudes HPS y No conformidades) deben abrir y navegar, y solo fallan las funciones que instancian Word o Excel.
2. `MSCOMCTL.OCX` (6 aplicaciones) y `FM20.DLL` (Contratos) no son del Runtime en sentido estricto: hay que comprobar que están registrados en el servidor. `wmp.dll` exige el componente Windows Media Player, que la propia Lanzadera documenta como requisito (`0Lanzadera/INSTALAR WINDOWS MEDIA PLAYER.pdf`).
3. La Lanzadera lanza con `/runtime` solo CONDOR y No conformidades prueba (`00_LANZADERA/src/classes/Aplicacion.cls:1095-1098`); el resto se lanza sin esa opción y la edición Runtime se impone sola.
4. Automatización no usa Office, pero sí los componentes del motor de Access: `Microsoft.ACE.OLEDB.12.0` en `BRASS.vbs:147`, `EnviarCorreoTareas.vbs:50`, `HPS_SOLICITUDES.vbs:91`, `NoConformidades_bat.vbs:853` y `TareaExpedientes.vbs:150`, y `DAO.DBEngine.120` en `bats/core/Automatizacion.Core.psm1:426`. `cscript.exe` de 64 bits exige el proveedor ACE de 64 bits que trae el Runtime de 64 bits.

## 5. Preguntas abiertas

| N.º | Pregunta | Evidencia | Quién |
|---|---|---|---|
| 1 | ¿Dónde están los `.accde` vigentes de producción? En `recursos\` del espejo solo hay `.accde` de 5 aplicaciones y los presentes son de 2022 (Lanzadera, AGEDO, BRASS) o 2023 (HPS). El de Lanzadera no tiene tablas. | Inventario principal, §3.1 | Propietario |
| 2 | ¿Se recompila cada front con `R`, o se mantiene `\\datoste` mediante un alias en el servidor? Nueve aplicaciones llevan la raíz fija en su VBA (inventario principal, §2.5), y `ParaLanzadera` también (`Entorno:108`). La decisión 32 pide el mismo mecanismo con otra ruta, lo que para estas exige recompilar. | `ParaLanzadera › Entorno:108` | Propietario |
| 3 | `ParaLanzadera` exige `recursos\ACTUALIZACIÓN DE OFFICE DE 32 A 64 BITS.docx` (`Entorno:81-87`), que en el espejo solo está en la raíz de `0Lanzadera`. ¿Es un fallo del espejo o de producción? Sin ese fichero, `EVE` aborta. | Inventario principal, §1.1 | Propietario |
| 4 | `Expedientes_datos.accdb` (20 545 536 bytes, 2026-12-10) está pendiente de recopiarse de producción: lleva 8 filas de residuo de pruebas (`901422` y `FIX-EXT-994015201…214`). Hasta entonces no sirve para el ensayo. | Indicación del propietario | Propietario |
| 5 | Las aplicaciones con `EjecucionEnOficina=Sí` (AGEDO, Seguridad, HPS, Contratos, SICA, HPS prueba) se rechazan si ninguna dirección del usuario contiene `10.14.7`. ¿Tendrá el servidor de Citrix una dirección en esa subred, o se cambia la comprobación? | `00_LANZADERA/src/modules/Variables Globales.bas:106`; `Funciones Genreales.bas:907-916` | Infraestructura |
| 6 | ¿Qué hacer con las unidades `U:`, `O:`, `Q:`, `I:`, `L:`, `Y:` que figuran en ≈ 58 000 valores de datos? Sin ellas, la apertura de documentos falla (inventario principal, §2.5). | `cnt` de unidades en `AGEDO20_Datos` y `AGEDYS_DATOS` | Propietario |
| 7 | Backends sin copia del propietario: `SICA_Datos.accdb`, `GestionPS_Datos.accdb` y `ConClaTab.accdb` (el catálogo lo declara como datos de Contratos, pero los vínculos del front apuntan a `GestionContratos_datos.accdb`). | `Lanzadera_Datos.accdb › TbAplicaciones` (IDs 1, 18, 20) | Propietario |
| 8 | Las variantes de prueba que no existen en el espejo (`BRASS PRUEBA`, `EXPEDIENTES PRUEBA`, `HPS PRUEBA`, `GESTION RIESGOS PRUEBA`, `Proyectos Prueba`) y `00_datos_prueba`: ¿se crean copiando producción? `LanzarCondorPrueba` apunta a `Concesiones PRUEBA\Concesiones.accde`, una carpeta que no existe. | `Funciones Genreales.bas:2039-2067` | Propietario |
| 9 | La publicación 2026-009 de Expedientes lleva 4 vínculos a `C:\00repos\datos\Expedientes_datos.accdb`; ¿llega así al `.accde` de producción? | `EXPEDIENTES/Versiones/2026-009/Expedientes.accdb` | Propietario |
| 10 | `00Recursos/Config.ini` (`PassLanzadera`), `SOLICITUDES HPS/config/config_produccion.ini` (`DB_PASS`, `SMTP_PASS`) y un literal de CONDOR (`Módulo1.bas:15`) guardan contraseñas en claro. Rotarlas antes de copiar nada al servidor. | `00Recursos/Config.ini`; `00_CONDOR/src/modules/Módulo1.bas:15` | Propietario |
| 11 | ¿Se conserva `%APPDATA%` entre sesiones de Citrix (H-3)? El inventario solo confirma que la ruta se construye con `Environ("APPDATA")` en `Aplicacion.cls:468`. | Épica, H-3 | Sistemas |
| 12 | `Lanzar` compara versiones como cadena distinta (`<>`): un `.ini` ausente o ilegible aborta el lanzamiento (`LeerIni` devuelve error). Conviene que el despliegue copie el `.ini` junto al `.accde`. | `Aplicacion.cls:905`, `:1313-1335` | Despliegue |
| 13 | `Proyectos\recursos` solo tiene `.ini`, `.bmp` y `.ico` de AGEDYS ECO y TEC, y el catálogo declara además una carpeta `AGEDYS` (ID 21) que no existe en el espejo. Falta confirmar el front de cada uno. | Inventario principal, §3.1 | Propietario |
| 14 | La versión de `0Lanzadera/lanzadera.ini` (2026-014) difiere de `recursos/lanzadera.ini` (2026-004) y de `Versiones` (2026-021); `ParaLanzadera` lee la de `recursos`. ¿Cuál es la correcta para el ensayo? | Inventario principal, §2.1 | Propietario |

## 6. Dependencias externas y sustituto en el servidor

El servidor del ensayo no alcanza estos recursos. Cada uno se sustituye por una carpeta local desconectada bajo el disco de datos (`X`), y las pruebas deben poder distinguir que se usó el sustituto y no un recurso real. El nombre de cada carpeta es una propuesta.

| N.º | Dependencia (valor de producción) | Evidencia | Sustituto en el servidor | Cómo comprobar en las pruebas que se usó |
|---|---|---|---|---|
| E1 | Carpetas de la cola E2E, sincronizadas con SharePoint: `C:/Users/adm/Telefonica/DyS350 - cargaJSON_entrada`, `…_procesados`, `…_fallidos` | `00_Automatizacion/config/env-config.json:229`, `:236`, `:243`, `:250`, `:377-380` | `X\DyS350-cargaJSON\entrada`, `\procesados`, `\fallidos`, fijadas en `E2E_CARGAJSON_*_PATH` | Aparecen JSON nuevos en `entrada\`; `Logs\e2e.log` cita esas rutas; `TbE2ECola.EstadoImportacion` solo cambia si una prueba mueve a mano el fichero a `procesados\` o `fallidos\` |
| E2 | Servidor SMTP `10.73.54.85:25` (Automatización, `AUTOMATIZACION_SMTP_SERVER/PORT`) | `env-config.json:131`, `:138`; `EnviarCorreoTareas.vbs:127-136`; `Core.psm1:653-654` | Modo `AUTOMATIZACION_MAIL_MODE=CAPTURE` con `AUTOMATIZACION_MAIL_CAPTURE_DIR=X\correo-capturado`; el modo CAPTURE se rechaza con el perfil `production`, por lo que el ensayo usa otro perfil | Se generan `.eml` en `X\correo-capturado`; las filas de `Correos_datos` pasan a enviadas y no sale ningún paquete al puerto 25 |
| E3 | Servidor SMTP `10.73.54.85` leído directamente por los fronts: `IPServidorCorreo` y `CorreoDiferido` de los `.ini`, y `CDO.Message` de Solicitudes HPS | `00_HPS_SOLICITUDES/src/modules/FUNCIONES UTILES.bas:1131`, `:1137`; `AGEDO/Agedo20.ini`; `Sirdee/GestionPS.ini` | Dejar `CorreoDiferido=Sí` para que el front solo encole en `Correos_datos`; el envío real pasa por E2 | El envío directo falla de forma visible (`CDO`); las filas quedan en la cola y se vacían solo con Automatización |
| E4 | Servidor `\\10.14.7.52` (`hps_anexos\HPS`, `HISTORICO`, `SICA`; `logistica\…\12 GESTION CONTRATOS\Anexos`; `utilidades\…\Seguridad\ANEXOS`; `Archivo_Oficial`) | `00_HPS/src/classes/Entorno.cls:1040`, `:1074`, `:1140`; `00_CONTRATOS/src/classes/Entorno.cls:101`; `00_SEGURIDAD/src/classes/Entorno.cls:123`; `00_AGEDYS/src/modules/Módulo1.bas:332` | `X\10.14.7.52\hps_anexos\HPS`, `\HISTORICO`, `\SICA`, `\logistica`, `\utilidades`, `\Archivo_Oficial`. Las rutas están en el VBA, así que exigen recompilar o un alias | Tras una prueba de alta con anexo, el fichero aparece en la carpeta sustituta y no en `R` |
| E5 | Unidades de red `U:` (equivale a `\\datoste\aplicaciones_dys`), `O:` (archivo oficial), `Q:` (`Comun-importante`), `I:`, `L:`, `Y:`, `N:`, `W:` | Datos: `AGEDO20_Datos.TbDocExpProceso`, `AGEDYS_DATOS.TbDpDDocAnexada` (≈ 58 000 valores) y `Registro_Datos.TbConfiguracion` | `subst U: D:\Aplicaciones_dys` y carpetas `X\unidades\O`, `\Q`, `\I`, `\L`, `\Y` mapeadas con `subst` a esas letras | Abrir un documento histórico de AGEDO o AGEDYS resuelve a `X\unidades`; un documento que no está produce el error de «no alcanzable», no un bloqueo |
| E6 | Raíz de Automatización `\\datoste\aplicaciones_dys\Administrador` y `C:\Automatizacion-Prod`; copias a `\\nasdatos1\DATOSTE\Dys` y `\\nasdatos1\datoste\Sirdee` | `config/Environment.ps1:432`; `deploy/esquema-automatizacion/Deploy-EsquemaAutomatizacion.ps1:27`, `:147`; `bats/_legacy/CopiaDatosTE.vbs:201-202`; `CopiarCarpeta.bat:1` | `D:\Automatizacion-Ensayo` (instalación), con perfil distinto de `production`; las copias de seguridad quedan **fuera** del ensayo | `Doctor-Automatizacion.ps1` y `Comprobar-UAT.ps1` informan del perfil y de que ninguna ruta es UNC |
| E7 | Raíz de Sirdee `\\DATOSTE\spica2011\Canal Ofertas Pedidos Facturas SPICA\` | `Sirdee/GestionPS.ini` (`URLDirectorioAplicacionEnProduccion`); `TbUbicaciones` | `D:\spica2011\Canal Ofertas Pedidos Facturas SPICA` | La aplicación Sirdee abre desde esa carpeta (solo si se incluye Sirdee en el ensayo) |
| E8 | Revisión de normativa `\\nasdatos1\Archivo_Oficial\Sistema_Calidad\Revisiones Normativa\` y `D:\Mis Facturas` | `Lanzadera_Datos.accdb › TbAplicacionesParametros.Valor` (IDs 2 y 4) | `X\nasdatos1\Archivo_Oficial\Sistema_Calidad\Revisiones Normativa` | Las pantallas que lo usan listan la carpeta sustituta |
| E9 | Hora de Madrid: `http://worldtimeapi.org/api/timezone/Europe/Madrid` (8 aplicaciones) | `00_AGEDYS_ECO/src/modules/FuncionesUtiles.bas:887-890`; `00_SEGURIDAD/src/modules/Funciones Generales.bas:1455`; Registros `:2852`; NC `FuncionesGenerales.bas:1984` | Ninguno: si falla, se usa `Now()` | Con la red cortada, la hora mostrada es la del servidor (compárese con la de una prueba con red) |
| E10 | Enlaces web: `telefonicacorp.sharepoint.com` (52 valores de Expedientes, 2 de NC), `forms.office.com` (3 de AGEDYS), `cadete.es.telefonica` (1) | `Expedientes_datos.TbExpedientes.AccesoSharepoint`; `AGEDYS_DATOS.TbOrdinariasTipoAnexos.URLRecurso` | Ninguno: son hipervínculos que abre el navegador; no se prueban en el ensayo | Se anota como «no verificable» |
| E11 | Microsoft Edge (`msedge.exe`) para el PDF del informe de riesgos | `00_GESTION_RIESGOS/src/classes/InformeRiesgoPDFServicio.cls:361-362`, `:314` | Instalar Edge en el servidor o excluir esa función del ensayo | El informe falla con «No se encontró Microsoft Edge» |
| E12 | Vídeos y anexos de ayuda en `R\No Conformidades\Anexos\Doc Ayuda\*.mp4`, y logo en `R\EXPEDIENTES\recursos\iconos\` | `00_NO_CONFORMIDADES/src/classes/Entorno.cls:671`, `:702`, `:734`; `Informe.cls:183` | Se copian a `R` (inventario principal, §3); no necesitan sustituto | Las rutas resuelven bajo `R` |
| E13 | Servidores antiguos `192.168.1.37` y `RPCABA` (nombres de servidor de `.ini` y `Config.ini`) | `0Lanzadera/recursos/lanzadera.ini`; `00Recursos/Config.ini` | Ninguno si no se leen; confirmar que el código no los usa | Un `Test-NetConnection` al nombre antiguo no debe aparecer en `Logs\` |

La comprobación E5 es la de mayor alcance: las rutas de negocio se guardan como datos y el sustituto debe crearse antes de cualquier prueba funcional de AGEDO, AGEDYS, BRASS y Expedientes. E1 y E2 se verifican con los guardas que Automatización ya implementa (`Comprobar-UAT.ps1`, `Doctor-Automatizacion.ps1`).
