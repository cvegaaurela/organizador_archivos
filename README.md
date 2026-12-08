# Organizador de facturas electrónicas

Toma los ZIP, XML y PDF que llegan al correo, los ordena por mes y fecha con nombres claros y genera un índice en Excel.

## Uso

1. Instala Python 3.10 o superior (marca "Add Python to PATH").
2. `python -m pip install -r requirements.txt`
3. Copia los archivos en `data/`, tal como llegan.
4. Doble clic en `ejecutar.bat`, o `python src/organizar.py`.

## Resultado

```
salida/
├── indice.xlsx
├── 2026-09/
│   ├── 2026-09-15_Papeleria_Ejemplo_SAS_PE1001.pdf
│   └── 2026-09-15_Papeleria_Ejemplo_SAS_PE1001.xml
└── sin_clasificar/
```

El índice tiene fecha, tipo, número, proveedor, NIT, subtotal, IVA, total, CUFE y enlaces a cada archivo.

## Cómo se comporta

- El nombre empieza por la fecha (`AAAA-MM-DD`), así el explorador los muestra en orden cronológico.
- Si prefieres una carpeta por proveedor dentro del mes, cambia `AGRUPAR_POR_PROVEEDOR = True` en `src/organizar.py`.

- No mueve ni borra los originales: copia.
- Se puede ejecutar las veces que quieras. No duplica facturas (compara el CUFE).
- Reconoce facturas, notas crédito y notas débito. Las notas aparecen con valor positivo: no sumes la columna total sin filtrar por tipo.
- El PDF se asocia al XML si vienen en el mismo ZIP o, sueltos, si tienen el mismo nombre.
- Un PDF sin XML queda en `sin_clasificar/`.
- No abre ZIP con contraseña ni RAR, y no valida la factura ante la DIAN.

Los datos de `data/ejemplo_*` son ficticios. No publiques facturas reales.
