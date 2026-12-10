# D96 — Servidor de aplicaciones Citrix: ensayo con backends `.accdb` y traslado de todo el legacy

- estado: adoptada
- fecha: 2026-12-10
- decide: usuario (dueño del producto)
- motivo: Separar el cambio de ubicación del cambio de motor deja el entorno legacy y la web de desarrollo en la misma red, con un PostgreSQL común, y permite ensayar el montaje con el sistema funcionando como hoy.
- origen: Issue #2044; decisión 32 de la épica de coexistencia (`docs/07-migracion/epica-coexistencia-postgresql.md`); ardelperal/infra#515

## Contexto

Hoy los fronts y los backends de producción viven en la unidad de red `\\datoste`. Las decisiones 2, 19 y 20 de la épica de coexistencia (#1545) establecen que los usuarios entran a todo por Citrix, que el traslado de los datos a PostgreSQL es único e irreversible y que la web y PostgreSQL están en una máquina de la misma red que el servidor de aplicaciones. Faltaba decidir cómo se monta ese servidor y cómo se ensaya antes de cambiar de motor.

La decisión 32 (propietario, 2026-12-10) lo resuelve. Esta decisión la registra con sus consecuencias. La numeración es la del registro: D95 queda reservada para los backends-cascarón (`docs/07-migracion/hallazgos-saneamiento.md`).

## Decisión

### Secuencia de fases

1. **Ensayo con los backends `.accdb`.** Fronts y backends, sobre **copias** de producción, en los discos de un único servidor. Producción sigue en `\\datoste` y lo que se escriba en el ensayo se descarta. Lo prueban el propietario y Juan Félix, que comprueban que todo funciona como hoy.
2. **PostgreSQL en pruebas.** Todo pasa a PostgreSQL, aplicación por aplicación, hasta superar la UAT de cada una. Es la [fase 3 de la épica](../07-migracion/epica-coexistencia-postgresql.md#fase-3-ensayo-en-citrix-con-todos-los-backends).
3. **Acceso por Citrix y fecha.** Con el escenario de PostgreSQL funcionando, se prueba por Citrix el acceso a la aplicación inicial (`ParaLanzadera`). Si va bien, se fija una fecha para que todos pasen al nuevo sitio, con el traslado único de la fase 4. El sistema entra en producción ya sobre PostgreSQL.

### Destino

Al final de la secuencia, el legacy Access está en la misma ubicación y red que el servidor de desarrollo de la web, y las aplicaciones legacy y las futuras aplicaciones web comparten un único backend PostgreSQL. Las decisiones 19 y 20 no cambian.

### Servidor

- Un único Windows Server 2019, sin granja ni clúster.
- **Office.** El servidor de producción tendrá instalado Microsoft 365 Apps de 64 bits, en Current Channel, una sola vez y con activación por equipo compartido (Shared Computer Activation). Cada usuario inicia sesión en Citrix con su propia licencia. El propietario confirma que su plan admite esa activación e incluye Access. Office 2016 queda descartado. El inventario por aplicación de lo que necesita Office (automatización de Word, Excel u Outlook, referencias a bibliotecas de Office) se conserva como información del ensayo, no como bloqueo.
- **Runtime.** Para el ensayo y para comparar, el blueprint recomienda Microsoft 365 Access Runtime de 64 bits, Click-to-Run, en Current Channel: el canal de las máquinas de desarrollo y nunca una compilación anterior a la que compiló los `.accde`. La máquina de ensayo conserva una instantánea «limpia», solo con Access Runtime, y otra con Office.

### Cadena de arranque y rutas

- Igual que hoy: `ParaLanzadera.accde` compara la versión del front con la copia del usuario en `%APPDATA%\Aplicaciones DYSN\<aplicación>`, copia lo necesario y abre la copia propia del usuario, nunca una común. Cada aplicación hace lo mismo con su front.
- Los fronts se distribuyen en `.accde`; el `.accdb` queda solo para desarrollo.
- Las rutas siguen el mismo mecanismo (configuración de backend de cada front, vínculos entre backends, rutas de aplicación de la Lanzadera e `.ini`), con una ruta del servidor en lugar de `\\datoste`.

### Resto del montaje

- **Automatización** pasa al servidor y se retira CUEVA. El correo sale por SMTP.
- Las versiones de **Prueba** (por ejemplo AGEDYS PRUEBA y Condor Prueba) van también al servidor, con sus backends.
- **Todas las aplicaciones se trasladan a la vez**, porque sus backends están vinculados entre sí.
- Los recursos externos aún inalcanzables, por ejemplo la carpeta de SharePoint de las colas de E2E, se simulan en el ensayo con una carpeta local desconectada.

### Máquina de ensayo

Una máquina virtual con las características del servidor, en el Proxmox del propietario y accesible por Tailscale (ardelperal/infra#515). Los agentes despliegan y prueban por SSH a PowerShell.

### Entregable final

Un documento de despliegue del servidor de producción, con:

- (a) una lista de comprobación de UAT de infraestructura;
- (b) un despliegue casi automático, reproducible e idempotente: scripts de PowerShell versionados, un manifiesto de lo que se copia, simulacro por defecto, copia de seguridad antes de cambiar, una comprobación tras cada paso y una segunda ejecución que no cambia nada.

## Alternativas descartadas

- **Pasar a PostgreSQL y a Citrix en un solo paso.** Mezcla el cambio de ubicación con el de motor y no deja distinguir el origen de un fallo.
- **Trasladar las aplicaciones por tandas.** Sus backends están vinculados entre sí.
- **Una granja de servidores.** No hace falta para el volumen actual.

## Consecuencias

- Las copias de seguridad de los backends en el servidor quedan abiertas («ya pensaremos», propietario).
- Hay que confirmar con el equipo de sistemas si el perfil de Citrix conserva `%APPDATA%` entre sesiones: con perfil itinerante los fronts se copiarían al servidor de perfiles en cada inicio y cierre de sesión (H-3).
- Licencias abiertas: Windows Server en evaluación o con licencia, y periodo de gracia de RDS.
- **Office y el usuario de servicio.** Queda abierto si algún proceso de Automatización, que ejecuta el usuario de servicio de E2E, necesita Office. Si lo necesita, ese usuario requiere su propia licencia.
- Compilación exacta del runtime del servidor de destino por fijar.
- Cuando todos los productores estén en producción, el backend deja `IDCorreo` autonumérico ([#1741](https://github.com/DysTelefonica/access2web-blueprint/issues/1741)).
- El documento de despliegue y sus scripts se tratan en issues propias.

## Referencias

- Decisión 32 y fase 3 de la [épica de coexistencia](../07-migracion/epica-coexistencia-postgresql.md).
- Despliegue de la coexistencia en el [documento 09](../09-arquitectura-objetivo-y-principios.md#despliegue-de-la-coexistencia).
- Máquina de ensayo: [ardelperal/infra#515](https://github.com/ardelperal/infra/issues/515).
