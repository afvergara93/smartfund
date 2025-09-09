# SmartFund (Maestro + Portal)

Monorepo con dos proyectos de Google Apps Script conectados vía clasp.

## Estructura
- /maestro: motor de riesgo, workflow, sincronización con Portal.
- /portal: HR_verified, triggers de verificación, encolado de contratos.

## Flujo (resumen)
Form -> HR_verified (Portal) -> Motor (Maestro) -> Calendario de cuotas -> Firma (ZapSign/DocuSign) -> Estado SIGNED.

## Cómo trabajar
1. npm i -g @google/clasp
2. clasp login
3. cd maestro (o portal)
4. clasp pull / clasp push

## Secrets
Usar Script Properties. Ver properties.example.json y SETUP.md.
