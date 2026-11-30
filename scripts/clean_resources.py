"""Corrige data/db/recursos.csv y data/db/servicios.csv.

Origen: scripts/fix_esra.py del proyecto del equipo RE:Map (Hack the Map 2026). La entrada son las
tablas que genera el conversor del Excel de Jotform (obra de una compañera, no incluido aquí); en este
repo se usan datos de ejemplo inventados con el mismo formato (scripts/make_sample_data.py).

Reglas: no se renombra ni se borra ninguna columna (la app depende de ellas); solo se añaden.
Se puede volver a ejecutar: sobre los CSV ya corregidos no cambia nada.

Pasos:
  1. Duplicados: con data/mapeo_duplicados.csv se deja solo el envío más reciente de cada recurso
     (sin fusionar datos entre años) y se usa nombre_canonico como nombre. n_versiones = envíos
     de cada recurso según el mapeo.
  2. es_servicio_social = True solo para SIS, SAIER y CUESB. Los servicios "servicios_sociales"
     de otras entidades (que solo trabajan con uno municipal) pasan a "otros".
  3. Descansar y Altres: acceso "directo" -> "desconocido" cuando el formulario no lo preguntó
     (Descansar nunca lo pregunta; Altres sí, en "Es obligatòria la derivació...?": solo se cambia
     si esa respuesta está vacía, lo que requiere --excel; sin él no se toca Altres).
     3b. Correcciones manuales de acceso validadas por Arrels: data/correcciones_acceso.csv
     (recurso_clave, categoria, acceso, fecha, fuente, motivo). Se aplican después del paso 3, así que
     también sirven para marcar como directo o derivación lo que quedó en desconocido.
     Se recalcula solo_derivacion.
     3c. Reclasificación de servicios "otros" que encajan en una categoría existente:
     data/correcciones_categoria.csv (recurso_clave, detalle_contiene, categoria, fecha, fuente, motivo).
     El servicio se identifica por recurso y por un fragmento de su `detalle` (servicio_id cambia al
     regenerar). Se recalcula recursos.categorias.
  4. activo = False en los sitios cerrados de INACTIVOS (en el proyecto real, dos entidades sin actividad).
  5. estado_propuesto: pendiente_revision (envío 2022-2024, sin coordenadas o inactivo) o revisado_2026.
     Lo pendiente también pasa a estado = pendiente_revision (estado es lo que lee la app).
  6. *_texto con la respuesta original cuando un Sí/No convertido a True/False no era exactamente "Sí"/"No".
  7. coords_verificar = True si las coordenadas se completaron geocodificando (OpenStreetMap).
  8. Correos personales (Gmail, Hotmail... y los de --retirar-correo) se sustituyen por
     "[correo retirado]" en recursos, servicios y servicios_historial, y se guardan en
     data/interno/correos_retirados.csv (gitignored).

Uso:
  python scripts/clean_resources.py                       # simulación: muestra cambios, no escribe nada
  python scripts/clean_resources.py --aplicar             # escribe los CSV
  python scripts/clean_resources.py --excel RUTA.xlsx     # opcional, para decidir el acceso de Altres

El Excel solo se lee (columnas de fecha, nombre, derivación de Altres y Submission ID); no se copia
nada de él al repo.
"""
import argparse
import csv
import re
import sys
import zipfile
import xml.etree.ElementTree as ET
from collections import defaultdict
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
DB = ROOT / "data" / "db"
RECURSOS = DB / "recursos.csv"
SERVICIOS = DB / "servicios.csv"
HISTORIAL = DB / "servicios_historial.csv"  # solo se le quitan los correos personales (paso 8)
MAPEO = ROOT / "data" / "mapeo_duplicados.csv"
CORRECCIONES_ACCESO = ROOT / "data" / "correcciones_acceso.csv"
ACCESOS = {"directo", "derivacion", "desconocido"}
CORRECCIONES_CATEGORIA = ROOT / "data" / "correcciones_categoria.csv"
CATEGORIA_NOMBRE = {  # = CATEGORY_LABEL de excel_to_db.py
    "servicios_sociales": "Servicios sociales", "dormir": "Dormir", "descansar": "Descansar",
    "alimentacion": "Alimentación", "higiene": "Higiene (duchas, ropero, lavandería)",
    "trabajo": "Inserción laboral", "consigna": "Consigna", "asesoramiento": "Asesoramiento",
    "drogas": "Drogodependencias", "salud": "Atención sanitaria", "otros": "Otros"}

SERVICIOS_SOCIALES = {"sis", "saier", "cuesb"}          # recurso_id del mapeo
INACTIVOS = {"peluqueria_solidaria"}   # datos de ejemplo: un sitio que ha cerrado
SIN_PREGUNTA_ACCESO = {"descansar", "otros"}
SI_NO = {"mujeres": "mujeres_texto", "animales": "animales_texto", "cita_previa": "cita_texto"}
XLSX_COL_SUBMISSION, XLSX_COL_DERIVACION_ALTRES = 170, 92
INTERNO = ROOT / "data" / "interno" / "correos_retirados.csv"   # gitignored
EMAIL = re.compile(r"[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}")
CORREO_GRATUITO = {"gmail.com", "hotmail.com", "hotmail.es", "yahoo.com", "yahoo.es", "outlook.com",
                   "outlook.es", "live.com", "icloud.com", "msn.com"}
CORREO_RETIRADO = "[correo retirado]"


# ---------- E/S ----------
def read_csv(path):
    with open(path, encoding="utf-8-sig", newline="") as f:
        reader = csv.DictReader(f)
        return list(reader.fieldnames), list(reader)


def write_csv(path, cols, rows):
    with open(path, "w", encoding="utf-8", newline="") as f:
        w = csv.DictWriter(f, fieldnames=cols, lineterminator="\n")
        w.writeheader()
        w.writerows(rows)


def add_col(cols, name, after=None):
    if name not in cols:
        cols.append(name)


def read_xlsx_columns(path, wanted):
    """Lee solo las columnas `wanted` de la primera hoja (sin dependencias externas)."""
    ns = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
    z = zipfile.ZipFile(path)
    shared = []
    if "xl/sharedStrings.xml" in z.namelist():
        for si in ET.fromstring(z.read("xl/sharedStrings.xml")).iter(ns + "si"):
            shared.append("".join(t.text or "" for t in si.iter(ns + "t")))
    rows = []
    for row in ET.fromstring(z.read("xl/worksheets/sheet1.xml")).iter(ns + "row"):
        d = {}
        for c in row.iter(ns + "c"):
            letters = re.match(r"[A-Z]+", c.get("r")).group()
            idx = 0
            for ch in letters:
                idx = idx * 26 + ord(ch) - 64
            idx -= 1
            if idx not in wanted:
                continue
            v = c.find(ns + "v")
            if c.get("t") == "inlineStr":
                d[idx] = "".join(t.text or "" for t in c.iter(ns + "t"))
            elif v is not None:
                d[idx] = shared[int(v.text)] if c.get("t") == "s" else v.text
        rows.append(d)
    return rows[1:]


# ---------- pasos ----------
def match_mapeo(recursos, mapeo):
    """Devuelve {recurso_id de Esra: fila del mapeo}. Cruza por submission_id o, si falta,
    por nombre original + fecha de envío."""
    by_sid = {m["submission_id"]: m for m in mapeo}
    by_name = {(m["nombre_original"].strip(), m["fecha_envio"]): m for m in mapeo}
    out, sin_match = {}, []
    for r in recursos:
        m = by_sid.get(r.get("submission_id", ""))
        if m is None:
            m = by_name.get((r.get("nombre_formulario", "").strip(), r["fecha_ultima_revision"]))
        if m is None:
            sin_match.append(r)
        else:
            out[r["recurso_id"]] = m
    return out, sin_match


def paso_duplicados(recursos, servicios, mapa, rcols):
    grupos = defaultdict(list)
    for r in recursos:
        if r["recurso_id"] in mapa:
            grupos[mapa[r["recurso_id"]]["recurso_id"]].append(r)
    borrar, avisos = [], []
    for clave, filas in grupos.items():
        if len(filas) == 1 and mapa[filas[0]["recurso_id"]]["descartar"] != "True":
            continue
        recientes = [r for r in filas if mapa[r["recurso_id"]]["es_mas_reciente"] == "True"]
        if recientes:
            keep = recientes[0]
        else:  # el envío más reciente no está en el CSV: nos quedamos con el último que sí está
            keep = max(filas, key=lambda r: mapa[r["recurso_id"]]["fecha_envio"])
            avisos.append(f"{clave}: el envío más reciente no está en recursos.csv; se conserva {keep['recurso_id']}")
        for r in filas:
            if mapa[r["recurso_id"]]["descartar"] == "True" or r is not keep:
                borrar.append((r, keep, clave))
    ids_borrar = {r["recurso_id"] for r, _, _ in borrar}
    serv_borrar = [s for s in servicios if s["recurso_id"] in ids_borrar]

    add_col(rcols, "recurso_clave")
    nombres_cambiados = 0
    for r in recursos:
        m = mapa.get(r["recurso_id"])
        if m:
            r["recurso_clave"] = m["recurso_id"]
            if r["nombre"] != m["nombre_canonico"]:
                if r["recurso_id"] not in ids_borrar:
                    nombres_cambiados += 1
                r["nombre"] = m["nombre_canonico"]
    return borrar, serv_borrar, avisos, nombres_cambiados


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--aplicar", action="store_true", help="escribir los CSV (por defecto solo simula)")
    ap.add_argument("--excel", type=Path, help="Excel original de Jotform (solo lectura, opcional)")
    ap.add_argument("--retirar-correo", action="append", default=[], metavar="CORREO",
                    help="correo personal a quitar de los CSV (repetible). Los de Gmail, Hotmail, etc. "
                         "se quitan siempre")
    args = ap.parse_args()

    rcols, recursos = read_csv(RECURSOS)
    scols, servicios = read_csv(SERVICIOS)
    _, mapeo = read_csv(MAPEO)
    antes_r, antes_s = len(recursos), len(servicios)
    resumen = {}

    # 1. duplicados + nombre canónico
    mapa, sin_match = match_mapeo(recursos, mapeo)
    borrar, serv_borrar, avisos, n_nombres = paso_duplicados(recursos, servicios, mapa, rcols)
    for r in sin_match:
        avisos.append(f"recurso {r['recurso_id']} ({r['nombre']}) no está en el mapeo: se deja igual")
    print(f"== 1. Duplicados: se eliminan {len(borrar)} recursos y sus {len(serv_borrar)} servicios ==")
    for r, keep, clave in sorted(borrar, key=lambda x: (x[2], x[0]["fecha_ultima_revision"])):
        print(f"  - [{clave}] id {r['recurso_id']:>3} {r['fecha_ultima_revision']}  "
              f"{r['nombre_formulario'][:55]!r:58} -> se queda id {keep['recurso_id']} ({keep['fecha_ultima_revision']})")
    for a in avisos:
        print("  AVISO:", a)
    ids_borrar = {r["recurso_id"] for r, _, _ in borrar}
    recursos = [r for r in recursos if r["recurso_id"] not in ids_borrar]
    servicios = [s for s in servicios if s["recurso_id"] not in ids_borrar]
    by_id = {r["recurso_id"]: r for r in recursos}
    n_serv_nombre = 0
    for s in servicios:
        r = by_id.get(s["recurso_id"])
        if r and s["nombre"] != r["nombre"]:
            s["nombre"] = r["nombre"]
            n_serv_nombre += 1
    # n_versiones = envíos de ese recurso según el mapeo (sin los de prueba)
    n_envios = defaultdict(int)
    for m in mapeo:
        if m["descartar"] != "True":
            n_envios[m["recurso_id"]] += 1
    n_ver = 0
    for r in recursos:
        if r.get("recurso_clave") and r["n_versiones"] != str(n_envios[r["recurso_clave"]]):
            r["n_versiones"] = str(n_envios[r["recurso_clave"]])
            n_ver += 1
    resumen["1. duplicados"] = (f"{len(borrar)} recursos y {len(serv_borrar)} servicios eliminados; "
                                f"{n_nombres} nombres de recurso y {n_serv_nombre} de servicio pasados a nombre_canonico; "
                                f"n_versiones corregido en {n_ver}")

    # 2. es_servicio_social
    add_col(rcols, "es_servicio_social")
    for r in recursos:
        r["es_servicio_social"] = str(r.get("recurso_clave") in SERVICIOS_SOCIALES)
    ss = [r["nombre"] for r in recursos if r["es_servicio_social"] == "True"]
    # excel_to_db.py creaba un servicio "servicios_sociales" en las entidades que solo trabajan con
    # un servicio municipal: el front lo mostraría siempre. Pasa a "otros".
    movidos = []
    for s in servicios:
        r = by_id.get(s["recurso_id"])
        if s["categoria"] == "servicios_sociales" and r and r["es_servicio_social"] != "True":
            s["categoria"], s["categoria_nombre"] = "otros", "Otros"
            movidos.append(r["nombre"])
    for r in recursos:  # categorias = categorías de sus servicios (misma regla que excel_to_db.py)
        r["categorias"] = ", ".join(sorted({s["categoria"] for s in servicios if s["recurso_id"] == r["recurso_id"]}))
    resumen["2. es_servicio_social"] = (f"{len(ss)} en True: {', '.join(ss)}; "
                                        f"{len(movidos)} servicios servicios_sociales -> otros: {', '.join(movidos)}")

    # 3. acceso desconocido en Descansar / Altres
    altres_sin_respuesta = None
    if args.excel:
        filas = read_xlsx_columns(args.excel, {XLSX_COL_SUBMISSION, XLSX_COL_DERIVACION_ALTRES})
        altres_sin_respuesta = {f[XLSX_COL_SUBMISSION] for f in filas
                                if f.get(XLSX_COL_SUBMISSION) and not f.get(XLSX_COL_DERIVACION_ALTRES, "").strip()}
    cambios = defaultdict(int)
    for s in servicios:
        if s["categoria"] not in SIN_PREGUNTA_ACCESO or s["acceso"] != "directo":
            continue
        if s["categoria"] == "otros" and s["tipo"]:  # viene de servicios_sociales (paso 2), no de Altres
            continue
        if s["categoria"] == "otros" and (altres_sin_respuesta is None or s["submission_id"] not in altres_sin_respuesta):
            continue
        s["acceso"] = "desconocido"
        cambios[s["categoria"]] += 1
    nota = "" if args.excel else " (Altres no revisado: falta --excel)"
    resumen["3. acceso desconocido"] = f"descansar {cambios['descansar']}, otros {cambios['otros']}{nota}"

    # 3b. correcciones manuales de acceso (validadas por Arrels)
    correcciones = read_csv(CORRECCIONES_ACCESO)[1] if CORRECCIONES_ACCESO.exists() else []
    clave_de = {r["recurso_id"]: r.get("recurso_clave") for r in recursos}
    n_corr, avisos_corr = 0, []
    for c in correcciones:
        if c["acceso"] not in ACCESOS:
            sys.exit(f"{CORRECCIONES_ACCESO.name}: acceso '{c['acceso']}' no válido en "
                     f"{c['recurso_clave']}/{c['categoria']} (usa {', '.join(sorted(ACCESOS))})")
        filas = [s for s in servicios
                 if clave_de.get(s["recurso_id"]) == c["recurso_clave"] and s["categoria"] == c["categoria"]]
        if not filas:
            avisos_corr.append(f"{c['recurso_clave']}/{c['categoria']}: no hay ningún servicio así")
        for s in filas:
            if s["acceso"] != c["acceso"]:
                print(f"  3b. {c['recurso_clave']}/{c['categoria']}: acceso {s['acceso']} -> {c['acceso']} ({c['fuente']})")
                s["acceso"] = c["acceso"]
                n_corr += 1
    for a in avisos_corr:
        print("  AVISO 3b:", a)
    n_solo = 0
    for r in recursos:  # misma regla que excel_to_db.py: todos sus servicios son de derivación
        accesos = [s["acceso"] for s in servicios if s["recurso_id"] == r["recurso_id"]]
        valor = str(bool(accesos) and all(a == "derivacion" for a in accesos))
        if "solo_derivacion" in r and r["solo_derivacion"] != valor:
            r["solo_derivacion"] = valor
            n_solo += 1
    resumen["3b. correcciones de acceso"] = (f"{len(correcciones)} en {CORRECCIONES_ACCESO.name}, "
                                             f"{n_corr} servicios cambiados; solo_derivacion recalculado en {n_solo}")

    # 3c. servicios "otros" que encajan en una categoría existente
    reclas = read_csv(CORRECCIONES_CATEGORIA)[1] if CORRECCIONES_CATEGORIA.exists() else []
    n_cat = 0
    for c in reclas:
        if c["categoria"] not in CATEGORIA_NOMBRE:
            sys.exit(f"{CORRECCIONES_CATEGORIA.name}: categoría '{c['categoria']}' no válida en {c['recurso_clave']}")
        # "otros" pendiente de cambiar, o ya cambiado en una ejecución anterior (idempotente)
        filas = [s for s in servicios if clave_de.get(s["recurso_id"]) == c["recurso_clave"]
                 and s["categoria"] in ("otros", c["categoria"])
                 and c["detalle_contiene"].lower() in (s.get("detalle") or "").lower()]
        if len(filas) != 1:
            print(f"  AVISO 3c: {c['recurso_clave']} '{c['detalle_contiene']}': {len(filas)} servicios coinciden "
                  f"(se esperaba 1); no se cambia")
            continue
        s = filas[0]
        if s["categoria"] != c["categoria"]:
            print(f"  3c. {c['recurso_clave']}: otros -> {c['categoria']}")
            s["categoria"], s["categoria_nombre"] = c["categoria"], CATEGORIA_NOMBRE[c["categoria"]]
            n_cat += 1
    for r in recursos:  # categorias = categorías de sus servicios (misma regla que excel_to_db.py)
        r["categorias"] = ", ".join(sorted({s["categoria"] for s in servicios if s["recurso_id"] == r["recurso_id"]}))
    resumen["3c. otros reclasificados"] = f"{len(reclas)} en {CORRECCIONES_CATEGORIA.name}, {n_cat} servicios cambiados"

    # 4. inactivos
    n_act = 0
    for r in recursos:
        if r.get("recurso_clave") in INACTIVOS and r["activo"] != "False":
            r["activo"] = "False"
            n_act += 1
    n_act_s = 0
    for s in servicios:
        r = by_id.get(s["recurso_id"])
        if r and s["activo"] != r["activo"]:
            s["activo"] = r["activo"]
            n_act_s += 1
    inact = [r["nombre"] for r in recursos if r["activo"] == "False"]
    resumen["4. activo=False"] = f"{n_act} recursos cambiados ({n_act_s} servicios); inactivos ahora: {', '.join(inact)}"

    # 5. estado_propuesto
    add_col(rcols, "estado_propuesto")
    add_col(scols, "estado_propuesto")
    for r in recursos:
        pendiente = (r["fecha_ultima_revision"][:4] in {"2022", "2023", "2024"}
                     or not r["lat"] or not r["lon"] or r["activo"] != "True")
        r["estado_propuesto"] = "pendiente_revision" if pendiente else "revisado_2026"
    for s in servicios:
        s["estado_propuesto"] = by_id[s["recurso_id"]]["estado_propuesto"] if s["recurso_id"] in by_id else ""
    n_pend = sum(r["estado_propuesto"] == "pendiente_revision" for r in recursos)
    # una sola fuente de verdad para la app: estado (lo que necesita revisión no se publica)
    n_estado = 0
    for row in recursos + servicios:
        if row["estado_propuesto"] == "pendiente_revision" and row["estado"] != "pendiente_revision":
            row["estado"] = "pendiente_revision"
            n_estado += row in recursos
    resumen["5. estado_propuesto"] = (f"pendiente_revision {n_pend}, revisado_2026 {len(recursos) - n_pend}; "
                                      f"estado pasado a pendiente_revision en {n_estado} recursos")

    # 6. *_texto para Sí/No no exactos
    n_txt = defaultdict(int)
    for col, fuente in SI_NO.items():
        destino = col + "_texto"
        if destino == fuente:  # mujeres_texto / animales_texto ya existen y guardan el original siempre
            continue
        add_col(scols, destino)
        for s in servicios:
            original = s[fuente].strip()
            s[destino] = original if original and original not in ("Sí", "No") else ""
            n_txt[destino] += bool(s[destino])
    resumen["6. *_texto"] = ", ".join(f"{k}: {v} filas" for k, v in n_txt.items())

    # 7. coords_verificar
    add_col(rcols, "coords_verificar")
    for r in recursos:
        r["coords_verificar"] = str(r["origen_coordenadas"] == "openstreetmap" and bool(r["lat"]))
    resumen["7. coords_verificar"] = f"{sum(r['coords_verificar'] == 'True' for r in recursos)} recursos"

    # 8. correos personales fuera de los CSV del repo (se guardan en data/interno/, gitignored)
    personales = {c.lower() for c in args.retirar_correo}
    if INTERNO.exists():  # los retirados en ejecuciones anteriores se siguen retirando
        personales |= {row["correo"].lower() for row in read_csv(INTERNO)[1]}
    # servicios_historial.csv también va al repo: mismos correos fuera (solo se toca este paso)
    hcols, historial = read_csv(HISTORIAL) if HISTORIAL.exists() else ([], [])
    for row in historial:  # sin columna de id propia: se identifica por envío y categoría
        row["_id"] = f"{row['submission_id']}:{row['categoria']}"
    retirados = []
    for tabla, filas, id_col in (("recursos", recursos, "recurso_id"), ("servicios", servicios, "servicio_id"),
                                 ("servicios_historial", historial, "_id")):
        for row in filas:
            for col, v in row.items():
                if col == "_id":
                    continue
                for correo in EMAIL.findall(v or ""):
                    if correo.lower() in personales or correo.split("@")[1].lower() in CORREO_GRATUITO:
                        row[col] = row[col].replace(correo, CORREO_RETIRADO)
                        retirados.append({"tabla": tabla, "id": row[id_col], "columna": col, "correo": correo})
    for row in historial:
        del row["_id"]
    resumen["8. correos personales"] = f"{len(retirados)} retirados de los CSV"
    if retirados:
        print(f"\n  {len(retirados)} correos personales retirados (detalle en {INTERNO.relative_to(ROOT)})")

    print("\n== Resumen ==")
    print(f"recursos: {antes_r} -> {len(recursos)} filas "
          f"({len({r.get('recurso_clave') or r['recurso_id'] for r in recursos})} recursos únicos)")
    print(f"servicios: {antes_s} -> {len(servicios)} filas")
    for k, v in resumen.items():
        print(f"{k}: {v}")

    if args.aplicar:
        if retirados:  # se añade a lo ya retirado en ejecuciones anteriores
            INTERNO.parent.mkdir(parents=True, exist_ok=True)
            nuevo = not INTERNO.exists()
            with open(INTERNO, "a", encoding="utf-8", newline="") as f:
                w = csv.DictWriter(f, fieldnames=["tabla", "id", "columna", "correo"], lineterminator="\n")
                if nuevo:
                    w.writeheader()
                w.writerows(retirados)
        write_csv(RECURSOS, rcols, recursos)
        write_csv(SERVICIOS, scols, servicios)
        if historial:
            write_csv(HISTORIAL, hcols, historial)
        print(f"\nEscritos {RECURSOS.relative_to(ROOT)}, {SERVICIOS.relative_to(ROOT)} y {HISTORIAL.relative_to(ROOT)}")
    else:
        print("\nSimulación: no se ha escrito nada. Ejecuta con --aplicar para guardar.")


if __name__ == "__main__":
    sys.exit(main())
