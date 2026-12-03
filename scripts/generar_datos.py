#!/usr/bin/env python3
"""
Genera data.json para el informe de capacidad de planta Golty.

Fuente normal: los archivos datos/AAAA-MM.json que publica la macro "Publicar informe" desde el
Excel en SharePoint (un volcado de los valores de todas las hojas). También acepta archivos
.xlsx/.xlsm puestos en datos/ (útil para cargar meses antiguos).

Uso:
    python scripts/generar_datos.py                      -> lee datos/ y escribe data.json
    python scripts/generar_datos.py --salida sitio       -> escribe sitio/data.json (lo usa GitHub Actions)
    python scripts/generar_datos.py --vista-previa       -> además crea vista_previa.html con los datos incrustados

Qué lee de cada mes:
    * Hoja "PRO- <MES>"  -> tabla de referencias: plan (PROGRAMA PRODUCCION - SUGERIDO POR
                            COMERCIAL), entregas por IFA (IFA1/CANTIDAD ... IFA23/CANTIDAD23),
                            observación y fecha de entrega. La fila encima de cada IFA puede
                            llevar la fecha de esa entrega.
    * Hoja "PORTADA"     -> título (mes y año), fecha de corte y resumen por construcción y Vélez.
    * Hojas "SEGUNDAS" e "IFAS ADELANTADOS" -> registros complementarios (si existen).
"""
from __future__ import annotations

import argparse
import datetime as dt
import json
import re
import sys
import unicodedata
import warnings
from pathlib import Path

try:
    import openpyxl
except ImportError:  # pragma: no cover
    sys.exit("Falta la librería openpyxl. Instálela con:  pip install openpyxl")

warnings.filterwarnings("ignore", category=UserWarning, module="openpyxl")

RAIZ = Path(__file__).resolve().parent.parent

# ----------------------------------------------------------------------------------------
# CONFIGURACIÓN
# ----------------------------------------------------------------------------------------
# Días de la semana en que trabaja la planta (0 = lunes ... 5 = sábado, 6 = domingo).
# Se usan para calcular el "avance esperado" del mes. Agregue el 5 si se trabaja el sábado.
DIAS_LABORALES = {0, 1, 2, 3, 4}

# Festivos de Colombia (no se cuentan como días hábiles). Agregue los de cada año nuevo.
FESTIVOS = {
    # 2026
    "2026-01-01", "2026-01-12", "2026-03-23", "2026-04-02", "2026-04-03", "2026-05-01",
    "2026-05-18", "2026-06-08", "2026-06-15", "2026-06-29", "2026-07-20", "2026-08-07",
    "2026-08-17", "2026-10-12", "2026-11-02", "2026-11-16", "2026-12-08", "2026-12-25",
    # 2027 (verificar con el calendario oficial)
    "2027-01-01", "2027-01-11", "2027-03-22", "2027-03-25", "2027-03-26", "2027-05-01",
    "2027-05-10", "2027-05-31", "2027-06-07", "2027-07-05", "2027-07-20", "2027-08-07",
    "2027-08-16", "2027-10-18", "2027-11-01", "2027-11-15", "2027-12-08", "2027-12-25",
}

MESES = ["ENERO", "FEBRERO", "MARZO", "ABRIL", "MAYO", "JUNIO", "JULIO", "AGOSTO",
         "SEPTIEMBRE", "OCTUBRE", "NOVIEMBRE", "DICIEMBRE"]


# ----------------------------------------------------------------------------------------
# utilidades
# ----------------------------------------------------------------------------------------
def norm(v) -> str:
    """Texto en mayúsculas, sin tildes ni espacios repetidos (para comparar encabezados)."""
    s = "" if v is None else str(v)
    s = s.replace("\xa0", " ")
    s = unicodedata.normalize("NFD", s)
    s = "".join(c for c in s if unicodedata.category(c) != "Mn")
    return re.sub(r"\s+", " ", s).strip().upper()


def limpio(v):
    """Texto limpio para mostrar (sin caracteres raros de copiar/pegar)."""
    if v is None:
        return None
    s = str(v).replace("\xa0", " ").replace("Â", "").replace("?", " ")
    s = re.sub(r"\s+", " ", s).strip().strip("'").strip()
    return s or None


def numero(v):
    if isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    if isinstance(v, str):
        s = v.strip().replace("$", "").replace(" ", "")
        if not s or s.startswith("#"):
            return None
        s = s.replace(".", "").replace(",", ".") if re.fullmatch(r"[\d.]+,\d+", s) else s.replace(",", "")
        try:
            return float(s)
        except ValueError:
            return None
    return None


def fecha(v):
    if isinstance(v, dt.datetime):
        return v.date()
    if isinstance(v, dt.date):
        return v
    if isinstance(v, (int, float)) and 20000 < v < 80000:  # número de serie de Excel
        return dt.date(1899, 12, 30) + dt.timedelta(days=int(v))
    if isinstance(v, str):
        for f in ("%d/%m/%Y", "%Y-%m-%d", "%m/%d/%Y", "%d-%m-%Y"):
            try:
                return dt.datetime.strptime(v.strip(), f).date()
            except ValueError:
                pass
    return None


def iso(d):
    return d.isoformat() if d else None


def entero(x):
    """Devuelve int si el número no tiene decimales (para un JSON más limpio)."""
    if x is None:
        return None
    return int(x) if float(x).is_integer() else round(x, 4)


def es_habil(d: dt.date) -> bool:
    return d.weekday() in DIAS_LABORALES and d.isoformat() not in FESTIVOS


def dias_habiles(anio: int, mes: int, corte: dt.date | None):
    ini = dt.date(anio, mes, 1)
    fin = (dt.date(anio + (mes == 12), mes % 12 + 1, 1) - dt.timedelta(days=1))
    dias = [ini + dt.timedelta(days=i) for i in range((fin - ini).days + 1)]
    habiles = [d for d in dias if es_habil(d)]
    if corte is None or corte > fin:
        transcurridos = len(habiles)
    elif corte < ini:
        transcurridos = 0
    else:
        transcurridos = sum(1 for d in habiles if d <= corte)
    return {
        "total": len(habiles),
        "transcurridos": transcurridos,
        "restantes": len(habiles) - transcurridos,
        "lista": [iso(d) for d in habiles],
    }


# ----------------------------------------------------------------------------------------
# volcado JSON de la macro -> objetos con la misma forma que openpyxl
# ----------------------------------------------------------------------------------------
_ISO = re.compile(r"^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}$")


class _Celda:
    __slots__ = ("value", "row", "column")

    def __init__(self, value, row, column):
        self.value, self.row, self.column = value, row, column


class _Hoja:
    """Hoja reconstruida del volcado: conserva las filas y columnas originales del Excel."""

    def __init__(self, h):
        self.title = h["nombre"]
        self.sheet_state = "visible" if h.get("visible", True) else "hidden"
        self._f0, self._c0 = int(h.get("fila", 1)), int(h.get("columna", 1))
        self._v = [[self._convertir(x) for x in fila] for fila in h.get("valores", [])]
        self.max_row = self._f0 + len(self._v) - 1 if self._v else 1
        self.max_column = self._c0 + max((len(f) for f in self._v), default=1) - 1

    @staticmethod
    def _convertir(x):
        if isinstance(x, str) and _ISO.match(x):
            return dt.datetime.fromisoformat(x)
        return x

    def _valor(self, r, c):
        i, j = r - self._f0, c - self._c0
        if 0 <= i < len(self._v) and 0 <= j < len(self._v[i]):
            return self._v[i][j]
        return None

    def cell(self, row, column):
        return _Celda(self._valor(row, column), row, column)

    def _fila(self, r):
        return tuple(self.cell(r, c) for c in range(1, self.max_column + 1))

    def __getitem__(self, clave):
        if isinstance(clave, int):
            return self._fila(clave)
        m = re.fullmatch(r"([A-Z]+)(\d+)", str(clave).upper())
        if not m:
            raise KeyError(clave)
        col = 0
        for ch in m.group(1):
            col = col * 26 + ord(ch) - 64
        return self.cell(int(m.group(2)), col)

    def iter_rows(self, min_row=1, max_row=None):
        for r in range(min_row, (max_row or self.max_row) + 1):
            yield self._fila(r)


class _Libro:
    def __init__(self, d):
        self.worksheets = [_Hoja(h) for h in d.get("hojas", [])]
        self.archivo = d.get("archivo")
        self.publicado_por = d.get("publicadoPor")


def abrir_libro(ruta: Path):
    if ruta.suffix.lower() == ".json":
        d = json.loads(ruta.read_text(encoding="utf-8"))
        if d.get("formato") != "golty-volcado-1":
            raise ValueError("no es un volcado de la macro 'Publicar informe' (falta formato golty-volcado-1)")
        return _Libro(d)
    wb = openpyxl.load_workbook(ruta, data_only=True, read_only=False)
    wb.archivo, wb.publicado_por = ruta.name, None
    return wb


# ----------------------------------------------------------------------------------------
# lectura de hojas
# ----------------------------------------------------------------------------------------
def hoja_programa(wb):
    """Encuentra la hoja de programa: la que empieza por 'PRO' y tiene el encabezado CÓDIGO."""
    candidatas = [ws for ws in wb.worksheets if norm(ws.title).startswith("PRO")] + list(wb.worksheets)
    for ws in candidatas:
        for fila in ws.iter_rows(min_row=1, max_row=40):
            for c in fila:
                if norm(c.value) == "CODIGO":
                    return ws, c.row
    raise ValueError("No se encontró la hoja del programa (una hoja con la columna 'CÓDIGO').")


def leer_programa(ws, fila_enc):
    enc = {}
    for c in ws[fila_enc]:
        if c.value is not None and norm(c.value) not in enc:
            enc[norm(c.value)] = c.column

    def col(*nombres, requerido=True):
        for n in nombres:
            for k, v in enc.items():
                if k == n or k.startswith(n):
                    return v
        if requerido:
            raise ValueError(f"No se encontró la columna {nombres[0]!r} en la hoja {ws.title!r}.")
        return None

    c_cod = col("CODIGO")
    c_desc = col("DESCRIPCION")
    c_fam = col("FAMILIA", requerido=False)
    c_cons = col("CONSTRUCCION")
    c_plan = col("PROGRAMA PRODUCCION - SUGERIDO POR COMERCIAL", "PROGRAMA PRODUCCION")
    c_obs = col("OBSERVACION", requerido=False)
    c_fent = col("FECHA DE ENTREGA", requerido=False)
    c_peso = col("PESO UNID", requerido=False)

    # pares IFA / CANTIDAD (IFA1-CANTIDAD, IFA2-CANTIDAD2, ...)
    pares = []
    for k, c in sorted(enc.items(), key=lambda kv: kv[1]):
        m = re.fullmatch(r"IFA ?(\d+)", k)
        if m:
            n = int(m.group(1))
            c_cant = enc.get("CANTIDAD" if n == 1 else f"CANTIDAD{n}") or enc.get(f"CANTIDAD {n}")
            if c_cant is None and norm(ws.cell(fila_enc, c + 1).value).startswith("CANTIDAD"):
                c_cant = c + 1
            if c_cant:
                # la fecha de la entrega suele ir en la fila de arriba del encabezado
                f = fecha(ws.cell(fila_enc - 1, c).value) or fecha(ws.cell(fila_enc - 1, c_cant).value)
                pares.append({"n": n, "col_ifa": c, "col_cant": c_cant, "fecha": f})

    refs = []
    for r in range(fila_enc + 1, ws.max_row + 1):
        cod = limpio(ws.cell(r, c_cod).value)
        if not cod:
            continue
        if norm(cod) in ("TOTAL", "TOTALES"):
            break
        entregas = []
        for p in pares:
            cant = numero(ws.cell(r, p["col_cant"]).value)
            if cant:
                ifa = ws.cell(r, p["col_ifa"]).value
                ifa = entero(numero(ifa)) if numero(ifa) is not None else limpio(ifa)
                entregas.append({"n": p["n"], "ifa": ifa, "cantidad": entero(cant), "fecha": iso(p["fecha"])})
        plan = numero(ws.cell(r, c_plan).value) or 0
        entregadas = sum(e["cantidad"] for e in entregas)
        cons = limpio(ws.cell(r, c_cons).value) or "SIN CONSTRUCCIÓN"
        refs.append({
            "codigo": cod,
            "descripcion": limpio(ws.cell(r, c_desc).value),
            "familia": limpio(ws.cell(r, c_fam).value) if c_fam else None,
            "construccion": cons,
            "plan": entero(plan),
            "entregadas": entero(entregadas),
            "falta": entero(max(plan - entregadas, 0)),
            "excesos": entero(max(entregadas - plan, 0)),
            "cumplimiento": (entregadas / plan) if plan else None,
            "pesoUnid": numero(ws.cell(r, c_peso).value) if c_peso else None,
            "observacion": limpio(ws.cell(r, c_obs).value) if c_obs else None,
            "fechaEntrega": iso(fecha(ws.cell(r, c_fent).value)) if c_fent else None,
            "entregas": entregas,
        })
    columnas_ifa = [{"n": p["n"], "fecha": iso(p["fecha"])} for p in pares]
    return refs, columnas_ifa


def leer_encabezado_programa(ws, fila_enc):
    """Elaboró / Revisó / Aprobó / Versión de la parte superior de la hoja."""
    datos = {}
    claves = {"ELABORO": "elaboro", "REVISO": "reviso", "APROBO": "aprobo",
              "VERSION": "version", "FECHA ULTIMA VERSION": "fechaVersion"}
    for r in range(1, fila_enc):
        for c in range(1, 6):
            k = norm(ws.cell(r, c).value).rstrip(":").strip()
            if k in claves:
                for c2 in range(c + 1, c + 5):
                    v = ws.cell(r, c2).value
                    if v is not None:
                        datos[claves[k]] = iso(fecha(v)) if claves[k] == "fechaVersion" else limpio(v)
                        break
    return datos


def leer_portada(wb):
    """Título, fecha de corte y bloques de resumen (principal y Vélez) de la hoja PORTADA."""
    ws = next((w for w in wb.worksheets if norm(w.title) == "PORTADA"), None)
    out = {"titulo": None, "subtitulo": None, "corte": None, "bloques": []}
    if ws is None:
        return out
    out["titulo"] = limpio(ws["A1"].value)
    out["subtitulo"] = limpio(ws["A2"].value)
    for fila in ws.iter_rows(min_row=1, max_row=6):
        for c in fila:
            if fecha(c.value) and not isinstance(c.value, (int, float)):
                out["corte"] = iso(fecha(c.value))
    bloque = None
    nombre_bloque = "PRODUCCIÓN NACIONAL"
    for r in range(1, ws.max_row + 1):
        a = norm(ws.cell(r, 1).value)
        if not a:
            continue
        if a == "CATEGORIA":
            bloque = {"nombre": nombre_bloque if out["bloques"] else "PRODUCCIÓN NACIONAL", "filas": [], "totales": []}
            out["bloques"].append(bloque)
            continue
        vals = [ws.cell(r, c).value for c in range(2, 7)]
        if bloque is None or all(v is None for v in vals):
            nombre_bloque = limpio(ws.cell(r, 1).value)  # p. ej. "VELEZ"
            if bloque is not None:
                bloque = None
            continue
        fila = {
            "categoria": limpio(ws.cell(r, 1).value),
            "plan": entero(numero(vals[0]) or 0),
            "entregada": entero(numero(vals[1]) or 0),
            "excesos": entero(numero(vals[3]) or 0),
        }
        fila["cumplimiento"] = fila["entregada"] / fila["plan"] if fila["plan"] else None
        (bloque["totales"] if a.startswith("TOTAL") else bloque["filas"]).append(fila)
    return out


def leer_tabla_simple(wb, nombre_hoja):
    """Lee una hoja sencilla (encabezados en la fila 1) y devuelve las filas con datos."""
    ws = next((w for w in wb.worksheets if norm(w.title) == norm(nombre_hoja)), None)
    if ws is None:
        return {"columnas": [], "filas": []}
    enc = [limpio(c.value) for c in ws[1]]
    while enc and enc[-1] is None:
        enc.pop()
    filas = []
    for r in range(2, ws.max_row + 1):
        vals = [ws.cell(r, c + 1).value for c in range(len(enc))]
        if all(v is None for v in vals):
            continue
        if any(norm(v) == norm(enc[i]) for i, v in enumerate(vals) if v is not None and enc[i]):
            break  # empieza otra tabla dentro de la hoja
        filas.append([iso(fecha(v)) if isinstance(v, (dt.date, dt.datetime)) else
                      (entero(v) if isinstance(v, (int, float)) else limpio(v)) for v in vals])
    return {"columnas": [c or "" for c in enc], "filas": filas}


# ----------------------------------------------------------------------------------------
# un mes
# ----------------------------------------------------------------------------------------
def detectar_mes(texto: str):
    t = norm(texto)
    mes = next((i + 1 for i, m in enumerate(MESES) if m in t), None)
    anio = re.search(r"(20\d\d)", t)
    return mes, int(anio.group(1)) if anio else None


def procesar_excel(ruta: Path):
    wb = abrir_libro(ruta)
    ws, fila_enc = hoja_programa(wb)
    refs, columnas_ifa = leer_programa(ws, fila_enc)
    portada = leer_portada(wb)

    corte = fecha(portada["corte"]) if portada["corte"] else None
    mes, anio = detectar_mes(portada["titulo"] or "")
    if not mes:
        mes, _ = detectar_mes(ws.title + " " + (wb.archivo or ruta.name))
    if not anio:
        anio = corte.year if corte else dt.date.today().year
    if not mes:
        raise ValueError("no se pudo identificar el mes (revise el título de PORTADA, celda A1).")
    if corte is None:  # sin fecha en PORTADA: se usa la última entrega registrada
        fechas = [fecha(c["fecha"]) for c in columnas_ifa if c["fecha"]]
        corte = max(fechas) if fechas else None

    # --- resúmenes ---
    con_plan = [r for r in refs if r["plan"] > 0]
    plan = sum(r["plan"] for r in refs)
    entregadas = sum(r["entregadas"] for r in refs)

    def agrupar(clave):
        g = {}
        for r in refs:
            k = r[clave] or "SIN DATO"
            x = g.setdefault(k, {"nombre": k, "plan": 0, "entregadas": 0, "excesos": 0, "refs": 0, "refsConPlan": 0,
                                 "completas": 0, "iniciadas": 0})
            x["plan"] += r["plan"]
            x["entregadas"] += r["entregadas"]
            x["excesos"] += r["excesos"]
            x["refs"] += 1
            if r["plan"] > 0:
                x["refsConPlan"] += 1
                x["completas"] += r["entregadas"] >= r["plan"]
                x["iniciadas"] += 0 < r["entregadas"] < r["plan"]
        for x in g.values():
            x["falta"] = max(x["plan"] - x["entregadas"], 0)
            x["cumplimiento"] = x["entregadas"] / x["plan"] if x["plan"] else None
        return sorted(g.values(), key=lambda x: -x["plan"])

    # entregas por IFA y por día
    ifas = {}
    por_dia = {}
    for r in refs:
        for e in r["entregas"]:
            k = str(e["ifa"]) if e["ifa"] is not None else f"Columna IFA{e['n']}"
            x = ifas.setdefault(k, {"ifa": e["ifa"], "columna": e["n"], "fecha": e["fecha"], "unidades": 0, "detalle": []})
            x["unidades"] += e["cantidad"]
            x["detalle"].append({"codigo": r["codigo"], "descripcion": r["descripcion"],
                                 "construccion": r["construccion"], "cantidad": e["cantidad"]})
            if e["fecha"] and (not x["fecha"] or e["fecha"] < x["fecha"]):
                x["fecha"] = e["fecha"]
            d = e["fecha"] or iso(corte)
            if d:
                por_dia[d] = por_dia.get(d, 0) + e["cantidad"]

    # control: comparar con el resumen oficial de PORTADA
    avisos = []
    if portada["bloques"]:
        tot = next((t for t in portada["bloques"][0]["totales"] if "PLAN" in norm(t["categoria"])), None)
        tot = tot or (portada["bloques"][0]["totales"][-1] if portada["bloques"][0]["totales"] else None)
        if tot:
            ref_plan = sum(r["plan"] for r in refs if any(norm(f["categoria"]) == norm(r["construccion"])
                                                          for f in portada["bloques"][0]["filas"]))
            ref_ent = sum(r["entregadas"] for r in refs if any(norm(f["categoria"]) == norm(r["construccion"])
                                                               for f in portada["bloques"][0]["filas"]))
            if round(ref_plan) != round(tot["plan"]) or round(ref_ent) != round(tot["entregada"]):
                avisos.append(f"Los totales de la tabla ({ref_plan:,.0f} plan / {ref_ent:,.0f} entregadas) no "
                              f"coinciden con PORTADA ({tot['plan']:,.0f} / {tot['entregada']:,.0f}).")
    sin_valor = [r["codigo"] for r in refs if r["plan"] == 0 and r["entregadas"] > 0]
    if sin_valor:
        avisos.append(f"{len(sin_valor)} referencia(s) con entregas pero sin plan: {', '.join(sin_valor[:5])}.")

    # cada construcción queda en el bloque de PORTADA donde aparece primero (p. ej. "VELEZ")
    construcciones = agrupar("construccion")
    for x in construcciones:
        x["bloque"] = next((b["nombre"] for b in portada["bloques"]
                            if any(norm(f["categoria"]) == norm(x["nombre"]) for f in b["filas"])), None)
        x["etiqueta"] = limpio(x["nombre"]).rstrip(",. ").strip()

    return {
        "clave": f"{anio}-{mes:02d}",
        "anio": anio,
        "mes": mes,
        "archivo": wb.archivo or ruta.name,
        "fuente": ruta.name,
        "publicadoPor": wb.publicado_por,
        "hoja": ws.title,
        "titulo": portada["titulo"],
        "subtitulo": portada["subtitulo"],
        "corte": iso(corte),
        "responsables": leer_encabezado_programa(ws, fila_enc),
        "diasHabiles": dias_habiles(anio, mes, corte),
        "totales": {
            "plan": entero(plan), "entregadas": entero(entregadas),
            "falta": entero(sum(r["falta"] for r in refs)), "excesos": entero(sum(r["excesos"] for r in refs)),
            "cumplimiento": entregadas / plan if plan else None,
            "refs": len(refs), "refsConPlan": len(con_plan),
            "completas": sum(1 for r in con_plan if r["entregadas"] >= r["plan"]),
            "iniciadas": sum(1 for r in con_plan if 0 < r["entregadas"] < r["plan"]),
            "sinIniciar": sum(1 for r in con_plan if r["entregadas"] == 0),
        },
        "construcciones": construcciones,
        "familias": agrupar("familia"),
        "portada": portada["bloques"],
        "ifas": sorted(ifas.values(), key=lambda x: (x["fecha"] or "9999", x["columna"])),
        "columnasIfa": columnas_ifa,
        "entregasPorDia": [{"fecha": k, "unidades": entero(v)} for k, v in sorted(por_dia.items())],
        "referencias": refs,
        "segundas": leer_tabla_simple(wb, "SEGUNDAS"),
        "ifasAdelantados": leer_tabla_simple(wb, "IFAS ADELANTADOS"),
        "avisos": avisos,
    }


# ----------------------------------------------------------------------------------------
def main():
    ap = argparse.ArgumentParser(description="Genera data.json para el informe de capacidad de planta Golty.")
    ap.add_argument("--datos", default=str(RAIZ / "datos"), help="carpeta con los Excel (por defecto datos/)")
    ap.add_argument("--salida", default=str(RAIZ), help="carpeta donde se escribe data.json")
    ap.add_argument("--vista-previa", action="store_true", help="crear también vista_previa.html con los datos incrustados")
    a = ap.parse_args()

    carpeta = Path(a.datos)
    archivos = sorted(p for p in list(carpeta.glob("*.json")) + list(carpeta.glob("*.xls[xm]"))
                      if not p.name.startswith("~$"))
    if not archivos:
        sys.exit(f"No hay datos en {carpeta}. Abra el Excel en SharePoint y pulse 'Publicar informe'.")

    meses, errores = {}, []
    for p in archivos:
        try:
            m = procesar_excel(p)
            if m["clave"] in meses:
                print(f"  ! {p.name}: el mes {m['clave']} también está en {meses[m['clave']]['fuente']}; se usa el volcado de la macro.")
                if p.suffix.lower() != ".json" and meses[m["clave"]]["fuente"].endswith(".json"):
                    continue  # el volcado de la macro manda sobre un Excel subido a mano
            meses[m["clave"]] = m
            t = m["totales"]
            print(f"  ✓ {p.name}: {m['clave']} · plan {t['plan']:,} · entregadas {t['entregadas']:,} "
                  f"· {len(m['referencias'])} referencias")
            for av in m["avisos"]:
                print(f"    aviso: {av}")
        except Exception as e:  # noqa: BLE001
            errores.append(f"{p.name}: {e}")
            print(f"  ✗ {p.name}: {e}")

    if not meses:
        sys.exit("Ningún Excel se pudo leer:\n" + "\n".join(errores))

    salida = {
        "generado": dt.datetime.now(dt.timezone.utc).isoformat(timespec="seconds"),
        "meses": [meses[k] for k in sorted(meses)],
        "errores": errores,
    }
    dest = Path(a.salida)
    dest.mkdir(parents=True, exist_ok=True)
    texto = json.dumps(salida, ensure_ascii=False, separators=(",", ":"))
    (dest / "data.json").write_text(texto, encoding="utf-8")
    print(f"data.json escrito en {dest} ({len(texto) / 1024:.0f} KB, {len(meses)} mes(es)).")

    if a.vista_previa:
        html = (RAIZ / "index.html").read_text(encoding="utf-8")
        marca = "const DATOS_INCRUSTADOS = null;"
        if marca not in html:
            sys.exit("index.html no tiene la marca de datos incrustados; no se creó la vista previa.")
        html = html.replace(marca, "const DATOS_INCRUSTADOS = " + texto.replace("</", "<\\/") + ";")
        logo = RAIZ / "logo-golty.png"
        if logo.exists():  # el logo también va incrustado para que la vista previa funcione sola
            import base64
            uri = "data:image/png;base64," + base64.b64encode(logo.read_bytes()).decode()
            html = html.replace("logo: 'logo-golty.png'", f"logo: '{uri}'")
        (dest / "vista_previa.html").write_text(html, encoding="utf-8")
        print(f"vista_previa.html escrita en {dest}.")

    if errores:
        sys.exit(1)


if __name__ == "__main__":
    main()
