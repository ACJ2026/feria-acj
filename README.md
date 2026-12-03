# Feria ACJ

Guardias de feria de la Agencia de Comunicación Judicial (Poder Judicial del Chubut).

- Página: https://acj2026.github.io/feria-acj/
- Datos: planilla "Prioridades de feria" (pestañas Enero, Julio, Integrantes, Solicitudes, Sorteos).
- `apps-script/`: código de Apps Script (cuenta poderjudicialchubut@gmail.com) que lee y escribe la planilla.
  `index.html` se genera con `python3 apps-script/armar_pagina.py index.html` desde `apps-script/`.
