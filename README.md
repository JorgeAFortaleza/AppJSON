# Generador JSON + Base64 desde Excel (Streamlit)

App web para cargar un Excel (.xlsx), procesarlo según reglas de limpieza/serialización y descargar:
- `salida.json` (estructura `cantidadRegistros` + `data.listaRegistros`)
- `salida_base64.json` (cadena Base64 del JSON)

## Ejecutar localmente
```bash
pip install -r requirements.txt
streamlit run app.py
