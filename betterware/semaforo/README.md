# Semáforo (Betterware)

Scripts para generar el reporte "semáforo" por líder/madre (clasificación por antigüedad de deuda) a partir del archivo `Semáforo Madres Linaje.xlsx`.

- `Código_Semáforo.ipynb` — notebook de desarrollo/exploración.
- `generar_semaforo_lideres.py` — script que genera el PDF final por líder.

Uso:

```
pip install pandas openpyxl reportlab
python generar_semaforo_lideres.py "Semáforo Madres Linaje.xlsx" -o "Reporte_Semaforo.pdf"
```

Los archivos de datos (xlsx, PDFs generados, reportes por persona) viven en la carpeta de negocio original (OneDrive) y no se versionan aquí.
