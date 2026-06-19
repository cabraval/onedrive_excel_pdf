# OneDrive Excel a PDF

Proyecto para tomar archivos de Excel desde una carpeta sincronizada de OneDrive,
copiar los originales a una carpeta de salida y convertir la primera hoja de cada
archivo a PDF con formato de impresion controlado:

- Primera hoja del libro.
- Orientacion horizontal.
- Ajuste a una sola pagina.
- Margenes estrechos.
- Firma como imagen en el pie del PDF.

> Requisito importante: este proyecto usa Microsoft Excel instalado en Windows
> para exportar a PDF. Esto conserva mejor el formato real de impresion que una
> conversion hecha con librerias que interpretan el archivo.

## Estructura de salida

Si `carpeta_salida` es `C:/ReportesConvertidos`, se crean:

```text
C:/ReportesConvertidos/
  excel_extraidos/
    archivo.xlsx
  pdf_convertidos/
    archivo.pdf
```

## Instalacion

Desde esta carpeta:

```powershell
python -m venv .venv
.\.venv\Scripts\Activate.ps1
python -m pip install -r requirements.txt
```

## Configuracion

1. Copia `config.example.json` como `config.json`.
2. Edita las rutas:
   - `one_drive_origen`: carpeta de OneDrive donde estan los Excel.
   - `carpeta_salida`: carpeta donde quedaran los Excel copiados y los PDF.
   - `firma_imagen`: imagen PNG/JPG de la firma.

Si estas en CMD, usa:

```bat
copy config.example.json config.json
notepad config.json
```

Si estas en PowerShell, usa:

```powershell
Copy-Item config.example.json config.json
notepad config.json
```

Tambien puedes ejecutar `crear_config.bat` para crear y abrir el archivo de
configuracion automaticamente.

Ejemplo de rutas en OneDrive:

```json
{
  "one_drive_origen": "C:/Users/TU_USUARIO/OneDrive/Excel para convertir",
  "carpeta_salida": "C:/Users/TU_USUARIO/OneDrive/PDF convertidos",
  "firma_imagen": "C:/Users/TU_USUARIO/OneDrive/Firmas/firma.png"
}
```

## Uso

```powershell
python main.py --config config.json
```

Tambien puedes sobrescribir rutas desde la terminal:

```powershell
python main.py --config config.json --origen "C:/Users/TU_USUARIO/OneDrive/Entrada" --salida "C:/Users/TU_USUARIO/OneDrive/Salida" --firma "C:/Firmas/firma.png"
```

## Notas

- Los archivos temporales de Excel que empiezan por `~$` se ignoran.
- Si `incluir_subcarpetas` es `true`, se conserva la estructura relativa dentro
  de `excel_extraidos` y `pdf_convertidos`, salvo que tambien actives
  `salida_en_una_carpeta`.
- Si `salida_en_una_carpeta` es `true`, todos los archivos quedan en una sola
  carpeta por tipo de salida. Si ademas `nombre_archivo_con_ruta` es `true`, el
  nombre se construye con la ruta donde se encontro el Excel, por ejemplo:
  `REVISIONES - Instructor - Junio - Archivo.pdf`.
- Si `sobrescribir` es `false`, no reemplaza PDF ni Excel que ya existan.
- Para papel, usa `carta`, `a4` u `oficio`.
- Para ubicar la firma debajo de `VB Tecnico (Lider)`, usa
  `"ubicacion": "debajo_vb_tecnico_lider"` en la seccion `pdf.firma`.
