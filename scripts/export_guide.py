"""Exporta data/db/ al JSON que lee la guía de calle (web diseñada por Carolina Morales, equipo RE:Map).

Origen: scripts/export_guia.py del proyecto del equipo RE:Map (Hack the Map 2026).

Sigue el formato de guia-de-calle/TRASPASO.md con tres cambios, porque nuestros datos son más ricos:
  - `id` es `recurso_clave` (texto estable), no un entero: `recurso_id` cambia al regenerar el Excel.
    El entero estable que pide TRASPASO.md va en `num` (lo usan los códigos de «Mis lugares»):
    sale de data/guia_ids.csv, al que solo se añaden filas, así que un número no se reutiliza nunca.
  - Cada recurso lleva la lista `servicios`, cada uno con su horario: muchos recursos tienen horarios
    distintos por servicio (comedor, duchas...) y un único horario por recurso perdería información.
  - Los horarios son texto libre: `horario` (formato `lv 09:00-13:30`) va vacío hasta estructurarlos,
    y el texto original está en `servicios[].horario_texto`.

Reglas de negocio (CLAUDE.md / README):
  - Solo recursos con estado = publicado, activo y con coordenadas.
  - Solo servicios de acceso directo. Un recurso sin ningún servicio directo no sale,
    salvo los Servicios Sociales (SIS, SAIER, CUESB), que salen siempre con `servicio_social = true`.
    Con --incluir-desconocido también salen los de acceso desconocido (casi todo Descansar),
    con `acceso = desconocido` en cada servicio.

Uso:
  python scripts/export_guide.py                    # escribe output/guia.json
  python scripts/export_guide.py --incluir-desconocido
  python scripts/export_guide.py --salida RUTA.json
Ejecutar después de scripts/clean_resources.py --aplicar. Mismo resultado si se repite.
"""
import argparse
import csv
import json
import sys
from collections import Counter, defaultdict
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
DB = ROOT / "data" / "db"
SALIDA = ROOT / "output" / "guia.json"
IDS = ROOT / "data" / "guia_ids.csv"
OCULTOS = ROOT / "data" / "servicios_ocultos_guia.csv"   # notas en «Altres» que no son servicios
MAX_NUM = 1023   # el código de lista de la web guarda cada número en 2 caracteres de base 32

# categoría de data/db -> clave de la web (TRASPASO.md). `other` es la 12.ª categoría, «Otros servicios»
# (decisión de Carolina en la PR #5). Sin equivalente: servicios_sociales (van en su bloque fijo).
CATEGORIA = {"alimentacion": "food", "dormir": "rest", "descansar": "rest", "higiene": "hygiene",
             "salud": "health", "consigna": "storage", "drogas": "drugs", "trabajo": "work",
             "asesoramiento": "rights", "otros": "other"}
DISTRITO = {"Ciutat Vella": "cv", "Eixample": "ei", "Sants-Montjuïc": "sm", "Les Corts": "lc",
            "Sarrià-Sant Gervasi": "sg", "Gràcia": "gr", "Horta-Guinardó": "hg", "Nou Barris": "nb",
            "Sant Andreu": "sa", "Sant Martí": "mt"}
TEXTO_SERVICIO = ["tipo", "detalle", "requisitos", "como_cita", "observaciones", "mujeres_detalle"]


def read_csv(path):
    with open(path, encoding="utf-8-sig", newline="") as f:
        return list(csv.DictReader(f))


def numeros(claves):
    """recurso_clave -> entero estable. Las claves nuevas reciben el siguiente número libre y se
    añaden a data/guia_ids.csv; las que ya estaban conservan el suyo aunque el recurso deje de salir."""
    ids = {f["recurso_clave"]: int(f["num"]) for f in read_csv(IDS)} if IDS.exists() else {}
    nuevas = sorted(set(claves) - set(ids))
    siguiente = max(ids.values(), default=0) + 1
    for clave in nuevas:
        ids[clave] = siguiente
        siguiente += 1
    if max(ids.values(), default=0) > MAX_NUM:
        sys.exit(f"data/guia_ids.csv pasa de {MAX_NUM}: hay que ampliar el código de lista de la web")
    if nuevas:
        with open(IDS, "w", encoding="utf-8", newline="") as f:
            w = csv.writer(f)
            w.writerow(["recurso_clave", "num"])
            w.writerows(sorted(ids.items(), key=lambda kv: kv[1]))
        print(f"{len(nuevas)} recursos nuevos en {IDS.relative_to(ROOT)}")
    return ids


def es_servicio_real(s, clave, ocultos):
    """False para lo que en «Altres» no es un servicio que ofrecer:
      - los "otros" que clean_resources.py creó a partir de servicios_sociales de otras entidades: solo dicen con
        qué servicio municipal trabajan (`tipo`), sin detalle ni horario;
      - las notas listadas en data/servicios_ocultos_guia.csv (recurso_clave + fragmento del detalle).
    Siguen en data/db/ y en el backoffice; solo no salen en la guía."""
    if s["categoria"] == "otros" and s["tipo"] and not s["detalle"].strip() and not s["horario"].strip():
        return False
    return not any(k == clave and frag.lower() in s["detalle"].lower() for k, frag in ocultos)


def vacio(v):
    return v if v and v.strip() else None


def etiquetas(s):
    """Etiquetas de TRASPASO.md que podemos deducir. `free` no se sabe; `w` (solo mujeres) tampoco:
    `mujeres` indica que hay un servicio específico para mujeres, no que sea exclusivo."""
    t = []
    if s["cita_previa"] == "False":
        t.append("walk")
    if s["animales"] == "True":
        t.append("pet")
    return t


def servicio(s):
    return {
        "categoria": CATEGORIA.get(s["categoria"]),        # None si no tiene equivalente en la web
        "categoria_db": s["categoria"],
        "nombre": s["categoria_nombre"],
        "acceso": s["acceso"],
        "horario_texto": vacio(s["horario"]),
        "etiquetas": etiquetas(s),
        "mujeres": s["mujeres"] == "True",
        **{k: vacio(s.get(k, "")) for k in TEXTO_SERVICIO},
    }


def recurso(r, servicios, num):
    cats = {s["categoria"] for s in servicios if s["categoria"]}
    if any(s["mujeres"] for s in servicios):
        cats.add("women")          # "Conoce los recursos para mujeres"
    if any("pet" in s["etiquetas"] for s in servicios):
        cats.add("pets")           # "Animales de compañía"
    return {
        "id": r["recurso_clave"],
        "num": num,
        "nombre": r["nombre"],     # un solo nombre (sin traducir); nombre_es/ca/en pendientes
        "descripcion": None,       # pendiente: 1-2 frases en lectura fácil, máx. 140 caracteres
        "categorias": sorted(cats),
        "servicio_social": r.get("es_servicio_social") == "True",
        "distrito": DISTRITO.get(r["distrito"]),
        "direccion": vacio(r["direccion"]),
        "lat": round(float(r["lat"]), 5),
        "lng": round(float(r["lon"]), 5),
        "coords_verificar": r.get("coords_verificar") == "True",
        "horario": None,           # pendiente: formato `lv 09:00-13:30; ...` (ver servicios[].horario_texto)
        "telefono": vacio(r.get("telefono", "")),
        "etiquetas": sorted(set.intersection(*(set(s["etiquetas"]) for s in servicios))) if servicios else [],
        "como_llegar": vacio(r["como_llegar"]),
        "fuente": "Formulario de Arrels (Jotform)",
        "verificado": r["fecha_ultima_revision"],
        "servicios": servicios,
    }


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--salida", type=Path, default=SALIDA)
    ap.add_argument("--incluir-desconocido", action="store_true",
                    help="incluir también servicios con acceso desconocido (sobre todo Descansar), "
                         "marcados con acceso = desconocido para que la web avise")
    args = ap.parse_args()
    accesos = {"directo", "desconocido"} if args.incluir_desconocido else {"directo"}

    recursos = read_csv(DB / "recursos.csv")
    num = numeros(r["recurso_clave"] for r in recursos)
    ocultos = [(f["recurso_clave"], f["detalle_contiene"]) for f in read_csv(OCULTOS)] if OCULTOS.exists() else []
    por_recurso = defaultdict(list)
    for s in read_csv(DB / "servicios.csv"):
        por_recurso[s["recurso_id"]].append(s)

    fuera = Counter()
    salida = []
    for r in sorted(recursos, key=lambda r: r["recurso_clave"]):
        if r["estado"] != "publicado":
            fuera["no publicado"] += 1
            continue
        if r["activo"] != "True":
            fuera["inactivo"] += 1
            continue
        if not r["lat"] or not r["lon"]:
            fuera["sin coordenadas"] += 1
            continue
        directos = [servicio(s) for s in por_recurso[r["recurso_id"]] if s["acceso"] in accesos and es_servicio_real(s, r["recurso_clave"], ocultos)]
        if not directos and r.get("es_servicio_social") != "True":
            fuera["sin servicios de acceso directo"] += 1
            continue
        salida.append(recurso(r, directos, num[r["recurso_clave"]]))

    fecha = max((r["verificado"] for r in salida), default=None)
    doc = {"fecha_datos": fecha, "accesos": sorted(accesos), "recursos": salida}
    args.salida.parent.mkdir(parents=True, exist_ok=True)
    args.salida.write_text(json.dumps(doc, ensure_ascii=False, indent=1) + "\n", encoding="utf-8")

    n_serv = sum(len(r["servicios"]) for r in salida)
    print(f"{len(salida)} recursos y {n_serv} servicios (acceso {' + '.join(sorted(accesos))}) "
          f"-> {args.salida.relative_to(ROOT)}")
    print("fuera:", ", ".join(f"{k} {v}" for k, v in fuera.items()) or "ninguno")
    print("categorías:", dict(Counter(c for r in salida for c in r["categorias"]).most_common()))
    sin_cat = Counter(s["categoria_db"] for r in salida for s in r["servicios"] if s["categoria"] is None)
    print("servicios sin categoría en la web:", dict(sin_cat))
    print("recursos sin ninguna categoría (solo salen sin filtros):",
          [r["nombre"] for r in salida if not r["categorias"]])
    print(f"pendiente: horario estructurado 0/{len(salida)}, descripción 0/{len(salida)}, "
          f"teléfono {sum(bool(r['telefono']) for r in salida)}/{len(salida)}, "
          f"coordenadas a verificar {sum(r['coords_verificar'] for r in salida)}")


if __name__ == "__main__":
    sys.exit(main())
