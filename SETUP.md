# SETUP

## 1) Script Properties (en cada proyecto)
- ZAPSIGN_URL
- ZAPSIGN_API_KEY
- CONTRACT_TEMPLATE_ID
- SIGN_PROVIDER
- UMBRAL_SCORE_VERDE, UMBRAL_SCORE_AMBAR
- PESO_ANTIGÜEDAD, PESO_INGRESO
- TASA_BASE, DURACION_CONTRATO, CUOTAS_NUM

Cárgalas en: Project Settings -> Script Properties.

## 2) Triggers
Crea manualmente en Editor -> Triggers, o ejecuta bootstrapTriggers() si está en el código.

## 3) Deploy
- clasp push para subir cambios.
- Si es WebApp, re-deploy al cambiar endpoints.
