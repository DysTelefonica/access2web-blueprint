# Certificación y relevo por aplicación

One certification record and one handoff per legacy application, kept up to date by the blueprint (saneamiento) session, so that any application session or the owner can know at a glance what is certified, what is pending, which script runs where and in what order, and what must NOT be done yet.

## Specs

- S1 User: "Tendrías que tener toda la certificación de todos los aplicativos bien documentados con sus hadofffs de cada uno" / "lo deberías llevar al día".
- S2 One file per application in `docs/07-migracion/certificacion/<app>.md`, following `docs/07-migracion/certificacion/plantilla.md`, plus an index `docs/07-migracion/certificacion/README.md` with one row per application (state, version in production, D1, blockers, next step, date of the cut-off).
- S3 Every statement cites its source (issue or comment URL, commit, or file:line). Something nobody could verify is written as "sin verificar" with what is missing; never inferred.
- S4 The blueprint repository is public: no UNC paths, server names, IPs or real personal data. Backends are named by their logical file name (for example `Solicitudes_HPS_datos.accdb`), never by their network path.
- S5 Kept up to date: each certification, deployment, script run or answer to an application session updates its file (the "Registro" section) and the index on the same day.
- S6 Applications (13, from `docs/07-migracion/seguimiento/saneamiento-por-aplicacion.json`): AGEDYS ECO, AGEDYS Técnico, Gestión de Riesgos, Brass, No Conformidades, Registro, Lanzadera, Seguridad, HPS, Expedientes, Solicitudes HPS, Condor, Automatización (servidor).

## Tasks

| ID | Specs | Task | Route | Commit |
|---|---|---|---|---|
| T1 | S2, S4 | Template and index skeleton | inline | this branch |
| T2 | S2-S4 | Files: Lanzadera, Expedientes, Solicitudes HPS, HPS, Seguridad | worker A | |
| T3 | S2-S4 | Files: Condor, No Conformidades, Gestión de Riesgos, Registro | worker B | |
| T4 | S2-S4 | Files: AGEDYS ECO, AGEDYS Técnico, Brass, Automatización | worker C | |
| T5 | S2, S5 | Fill the index, link it from `avance.md` and the per-app JSON, and describe the upkeep rule in AGENTS.md | inline | this branch (rule in DOCS.md: AGENTS.md and avance.md are generated) |

## Log

- L1 (2026-12-14) User: "Tendrías que tener toda la certificación de todos los aplicativos bien documentados con sus hadofffs de cada uno" / "lo deberías llevar al día". Trigger: questions from the Expedientes session (D1 #341, Lanzadera#66) and the HPS_SOLICITUDES session (production backend before deploying 2026-003).
- L2 (2026-12-14) 13 files written by 3 workers, plus the index and the Lanzadera#66 coordination file. AGENTS.md is a propagated slice and avance.md is generated, so the upkeep rule lives in DOCS.md instead.
