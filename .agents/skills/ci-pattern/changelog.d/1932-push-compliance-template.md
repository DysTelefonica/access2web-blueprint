type: minor

Nueva plantilla `runner-controls/push-compliance.template.yml` (#1932, eslabón 3): un push a `main` dispara el detective post-push sobre su evento, con `runs-on: vars.CI_DETECTIVE_RUNNER` configurable. Sin cron: un cron sin estado solo auditaría el último commit; el hueco de un runner caído más de 24 h queda documentado y su respaldo es el auditor de #1940.
