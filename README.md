# Informe de capacidad de planta · Golty

Página web con el cumplimiento del plan de producción. El Excel **se queda en SharePoint**:
una macro del propio Excel publica sus datos en este repositorio con el usuario y el token de
GitHub, y GitHub Pages muestra el informe actualizado en 1 o 2 minutos.

```
Excel en SharePoint ──(macro "Publicar informe": botón o al guardar, usuario + token)──► datos/AAAA-MM.json
      └─► GitHub Actions (scripts/generar_datos.py) ──► data.json ──► index.html en GitHub Pages
```

## Contenido

| Archivo / carpeta | Para qué sirve |
|---|---|
| `index.html` | El informe. Lee `data.json` y dibuja indicadores, gráficas y tablas. |
| `logo-golty.png` | Logo de la barra superior. |
| `datos/` | Aquí escribe la macro: un archivo `AAAA-MM.json` por mes (el histórico). |
| `scripts/generar_datos.py` | Une los meses de `datos/` y calcula los indicadores en `data.json`. |
| `.github/workflows/publicar.yml` | Automatización: cada publicación de la macro regenera y publica la página. |
| `excel/modInformeGitHub.bas` | Macro para importar en el Excel (botón, publicar al guardar, token). |
| `excel/ThisWorkbook.txt` | Código para el módulo ThisWorkbook del Excel (publicar al guardar). |

## Seguridad

* El token **no** se guarda en el Excel ni en el repositorio: cada usuario lo guarda en su
  computador con la macro `ConfigurarToken` (registro de Windows).
* Use un token *fine-grained* con acceso solo a este repositorio y permiso **Contents: Read and write**.
* Si el repositorio es público, `data.json` y `datos/*.json` son públicos.

## Uso diario

Abra el Excel desde SharePoint en Excel de escritorio y trabaje normalmente. Al guardar
(o con el autoguardado) la macro publica como máximo cada 5 minutos; el botón
**Publicar informe** publica de inmediato.

La guía completa (configuración inicial, token, instalación de la macro y solución de problemas)
está en el documento "Guía: informe HTML de capacidad de planta Golty".
