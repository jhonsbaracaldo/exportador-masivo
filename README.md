# Exportador masivo Word a PDF

Aplicacion de escritorio en Python para convertir de forma masiva archivos Word (`.doc`, `.docx`, `.docm`) a PDF usando Microsoft Word en Windows.

## Requisitos

- Windows
- Microsoft Word instalado
- Python 3.11 o superior recomendado

## Instalacion

```powershell
python -m venv .venv
.venv\Scripts\Activate.ps1
pip install -r requirements.txt
```

## Ejecucion

```powershell
python app.py
```

## Como funciona

- Selecciona la carpeta que contiene los documentos Word.
- La aplicacion buscara archivos de forma recursiva.
- Los PDFs se generaran dentro de una subcarpeta llamada `pdf_exportados`.
- La estructura de carpetas original se conserva dentro de la carpeta de salida.

## Notas

- Si hay dos documentos con el mismo nombre base en una misma carpeta, la app evita colisiones en el nombre del PDF.
- Si `pywin32` no esta instalado, la interfaz mostrara un mensaje con la instruccion necesaria.
- Si Word no puede abrir un documento, el error quedara registrado en el panel de resultados.
