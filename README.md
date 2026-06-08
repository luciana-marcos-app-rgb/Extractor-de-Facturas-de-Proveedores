# Extractor de facturas de proveedores

Programa simple para cargar comprobantes PDF o imagen y descargar un Excel consolidado.

## Instalacion en cualquier PC

1. Instalar Python desde https://www.python.org/downloads/ y marcar la opcion "Add Python to PATH".
2. Abrir una terminal en esta carpeta.
3. Instalar dependencias:

```powershell
python -m pip install -r requirements.txt
```

4. Ejecutar:

```powershell
streamlit run app.py
```

Se abre en el navegador. Subi uno o varios comprobantes y descarga el Excel.

## OCR para imagenes o PDFs escaneados

Los PDFs electronicos normalmente tienen texto embebido y no necesitan OCR.
Para imagenes o PDFs escaneados, instalar Tesseract OCR y el idioma espanol.
En Windows se puede instalar con:

```powershell
winget install UB-Mannheim.TesseractOCR
```

Luego cerrar y abrir nuevamente la terminal.

## Campos importantes

Los campos `Codigo`, `Punto de venta`, `Numero`, `Comprobante completo`, `CUIT` y `CAE` se guardan como texto para preservar ceros iniciales.
