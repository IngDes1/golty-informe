# Informe de capacidad de planta · Golty

Página web que muestra el cumplimiento del plan de producción a partir del Excel
**"Capacidad planta Golty"**. Cada vez que se sube el Excel del mes a la carpeta `datos/`,
GitHub lee el archivo, genera los datos y actualiza la página automáticamente.

```
Excel (datos/*.xlsx) ──► GitHub Actions (scripts/generar_datos.py) ──► data.json ──► index.html en GitHub Pages
```

## Contenido del repositorio

| Archivo / carpeta | Para qué sirve |
|---|---|
| `index.html` | El informe. Lee `data.json` y dibuja indicadores, gráficas y tablas. |
| `logo-golty.png` | Logo de la barra superior. |
| `datos/` | **Aquí se sube el Excel de cada mes.** Cada archivo es un mes del histórico. |
| `scripts/generar_datos.py` | Lee los Excel y crea `data.json`. |
| `scripts/requirements.txt` | Librería de Python que usa el script (`openpyxl`). |
| `.github/workflows/publicar.yml` | Automatización: al subir un Excel, genera los datos y publica la página. |
| `publicar.bat` | (Opcional, Windows con Git) sube los cambios con doble clic. |
| `vista_previa.bat` | (Opcional, Windows con Python) crea `vista_previa.html` para revisar antes de subir. |

## Qué lee del Excel

| Hoja | Datos |
|---|---|
| `PRO- <MES>` (Tabla13) | Código, descripción, familia, construcción, **PROGRAMA PRODUCCION - SUGERIDO POR COMERCIAL** (plan), pares **IFA n / CANTIDAD n** (entregas), observación y fecha de entrega. La fila de arriba de cada columna IFA puede llevar la **fecha** de esa entrega. |
| `PORTADA` | Título (de ahí sale el mes y el año), fecha de corte (`D2`), resumen por construcción y bloque **VELEZ**. |
| `SEGUNDAS`, `IFAS ADELANTADOS` | Registros complementarios, si tienen filas. |

El script busca las columnas **por su nombre**, no por su letra: se pueden insertar o mover
columnas mientras los encabezados conserven el nombre.

## Indicadores

* **Cumplimiento del plan** = unidades entregadas (suma de todas las CANTIDAD de IFA) ÷ plan.
  Coincide con `PORTADA!D13`; si no coincide, el informe muestra un aviso.
* **Ritmo esperado** = días hábiles transcurridos hasta la fecha de corte ÷ días hábiles del mes
  (lunes a viernes sin festivos de Colombia; se cambia en `DIAS_LABORALES` y `FESTIVOS` del script).
* **Necesario por día** = unidades que faltan ÷ días hábiles restantes.
* **Faltan** se calcula por referencia; los excesos de una referencia no compensan a otra.
* La meta de cierre (95 %) se cambia en `CONFIG.metaCumplimiento` al inicio de `index.html`.

## Actualizar el informe (cada vez)

1. Guarde el Excel **desde Excel** (así quedan guardados los valores calculados).
2. En GitHub, entre a la carpeta `datos` → **Add file → Upload files** → arrastre el Excel → **Commit changes**.
   Si el archivo ya existe con el mismo nombre, se reemplaza.
3. Espere 1–2 minutos (pestaña **Actions**: el proceso "Publicar informe" debe terminar en verde ✓).
4. Abra la página y pulse **Actualizar**.

Ver la guía completa paso a paso para la configuración inicial y la solución de problemas.
