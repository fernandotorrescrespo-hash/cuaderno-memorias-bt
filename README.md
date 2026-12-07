# Cuaderno de memorias BT (EDAR / EBAR / Industria)

Herramienta local en Python para redactar memorias técnicas de instalaciones eléctricas de baja tensión conforme al Reglamento Electrotécnico para Baja Tensión (REBT, RD 842/2002) y sus instrucciones técnicas complementarias ITC-BT. Está orientada a estaciones de bombeo de aguas residuales (EBAR), estaciones depuradoras (EDAR) e instalaciones industriales, con bloques opcionales de media tensión con centro de transformación, recarga de vehículo eléctrico (ITC-BT-52), fotovoltaica de autoconsumo, alumbrado exterior (ITC-BT-09) y compensación de reactiva.

El técnico responde un cuestionario en el navegador y la aplicación rellena una memoria tipo en Word, resolviendo los bloques condicionales y los cálculos justificativos (red de tierras y tensión de contacto, potencias de alumbrado y fotovoltaica). Al final audita el documento y avisa de los marcadores que hayan quedado sin rellenar.

## Uso

```
pip install -r requirements.txt
python app.py
```

En Windows basta con abrir `iniciar.bat`. Después se entra en http://127.0.0.1:8766, se rellenan las preguntas y se pulsa `GENERAR WORD`.

## Plantilla

`plantillas/memoria_ejemplo.docx` es una plantilla mínima de demostración, creada con `crear_plantilla_ejemplo.py`. Cada ingeniería debe sustituirla por su propia memoria tipo, usando los marcadores `{{...}}` definidos en `preguntas.json` y los bloques condicionales `{%p if ... %}`. Las plantillas propias, los datos de expedientes y las memorias generadas quedan fuera del repositorio (`.gitignore`).

## Estructura

- `app.py`: servidor local, motor de sustitución sobre el XML del .docx y cálculos.
- `preguntas.json`: cuestionario, bloques y marcadores. Se edita sin tocar código.
- `equipos.json`: fichas reutilizables de equipos (cargadores VE, módulos FV, inversores).
- `static/`: interfaz del cuestionario.
- `tests/`: pruebas de los cálculos (`pytest`).

## Cálculo de la red de tierras

Resistencia de conductor enterrado horizontal R = 2·ρ/L y de pica vertical R = ρ/L (ITC-BT-18, tabla 5), con picas de 2 m en paralelo con el conductor y ρ = 150 Ω·m por defecto. La tensión de contacto U = IΔn·Rt se compara con 24 V (locales húmedos y alumbrado exterior, ITC-BT-24 e ITC-BT-09).

Los resultados deben ser revisados y firmados por técnico competente. La herramienta no sustituye el criterio profesional.

---

## English

Local Python tool that drafts low-voltage electrical design reports under Spanish regulations (REBT and ITC-BT instructions) for wastewater pumping stations, treatment plants and industrial sites. The engineer fills in a browser questionnaire and the app fills a Word template, resolves conditional blocks, computes the earthing resistance and touch voltage, and audits the output for unfilled fields. The bundled template is a generic demo, so each firm can plug in its own report template.

## Licencia

MIT
