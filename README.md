# Generador de anexos de estabilidad (Slide2)

Web en Streamlit (sin login) + agente local.

1. En el PC con Slide2: `Ejecutar_agente.bat` (o `python agente.py`), elegir los .slmd → crea `Paquete_Slide2_*.zip`.
2. En la web: subir el paquete, revisar el tipo de falla, generar el .docx.

Despliegue: Streamlit Community Cloud, archivo principal `streamlit_app.py` (`packages.txt` instala LibreOffice para medir páginas).
Incrustar en WordPress: `<iframe src="https://TU-APP.streamlit.app/?embed=true" style="width:100%;height:1400px;border:0"></iframe>`
