"""Generate fictional sample data with the same format and the same problems as the real Jotform export.

Every entity, address, phone and email here is invented. Each one reproduces a problem found in the real
data, so every cleaning step in clean_resources.py has something to do:

  - the same place submitted several times across 2022-2026, with its name spelt differently
  - a test submission ("Prova") left in the export
  - "Descansar" services marked as direct access although the form never asks
  - an access type that the organisation corrected by phone
  - an "otros" service that is really a shower service
  - an organisation that only *works with* a municipal social service, exported as if it offered one
  - a place that has closed
  - Sí/No answers written as free text ("No, però...")
  - coordinates filled in by geocoding, and a resource with no coordinates
  - a personal email address in a free-text field, also in the submission history

Running it again resets data/ and output/ to the same starting point.
Usage: python scripts/make_sample_data.py
"""
import csv
import shutil
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
DATA = ROOT / "data"
DB = DATA / "db"

DISTRICT_POINT = {  # one plausible point inside each district used here
    "Ciutat Vella": (41.38021, 2.17012), "Eixample": (41.39204, 2.16311), "Sant Martí": (41.40318, 2.19975),
    "Sants-Montjuïc": (41.37402, 2.14036), "Gràcia": (41.40297, 2.15681), "Nou Barris": (41.44104, 2.17712),
}
CATEGORY_NAME = {
    "servicios_sociales": "Servicios sociales", "dormir": "Dormir", "descansar": "Descansar",
    "alimentacion": "Alimentación", "higiene": "Higiene (duchas, ropero, lavandería)",
    "trabajo": "Inserción laboral", "consigna": "Consigna", "asesoramiento": "Asesoramiento",
    "drogas": "Drogodependencias", "salud": "Atención sanitaria", "otros": "Otros"}

# (key, canonical name) -> list of submissions: (date, name as typed in the form, district or None, geocoded?, services)
# a service: (category, access, hours, detail, how to book, Sí/No-ish answers {cita, mujeres, animales}, tipo)
S = lambda cat, acc, hours="", detail="", cita="No", mujeres="", animales="", como="", tipo="": dict(
    categoria=cat, acceso=acc, horario=hours, detalle=detail, cita=cita, mujeres=mujeres, animales=animales,
    como_cita=como, tipo=tipo)

ENTITIES = [
    ("comedor_norte", "Comedor Solidario Norte", [
        ("2022-07-14", "Comedor Solidario Norte", "Nou Barris", False,
         [S("alimentacion", "directo", "Dilluns a divendres de 13 a 15h", "Plat calent · Es pot menjar dins")]),
        ("2023-06-29", "COMEDOR SOLIDARIO NORTE", "Nou Barris", False,
         [S("alimentacion", "directo", "De dilluns a divendres de 13 a 15 h", "Plat calent · Es pot menjar dins")]),
        ("2026-03-11", "Comedor Solidari Nord", "Nou Barris", False,
         [S("alimentacion", "directo", "De dilluns a dissabte de 13 a 15 h", "Plat calent · Es pot menjar dins")]),
    ]),
    ("duchas_centro", "Espacio de Higiene del Centro", [
        ("2023-08-07", "Espai Higiene Centre", "Ciutat Vella", False,
         [S("higiene", "directo", "Dimarts i dijous de 9 a 12h", "Dutxes")]),
        ("2026-04-02", "Espacio de Higiene del Centro", "Ciutat Vella", False,
         [S("higiene", "directo", "Dimarts i dijous de 9 a 12 h", "Rober i bugaderia"),
          S("otros", "directo", "Divendres de 10 a 13 h", "Servei de dutxes amb cita prèvia els divendres",
            cita="Sí, cal trucar abans")]),
    ]),
    ("albergue_mar", "Albergue del Mar", [
        ("2026-03-20", "Albergue del Mar", "Sant Martí", False,
         [S("dormir", "directo", "Cada dia de 20 a 8 h", "Places limitades"),
          S("descansar", "directo", "Cada dia de 10 a 18 h", "Sala de descans")]),
    ]),
    ("peluqueria_solidaria", "Peluquería Solidaria", [
        ("2022-07-27", "Peluqueria Solidaria", "Eixample", False,
         [S("higiene", "directo", "Dilluns de 10 a 13h", "Tall de cabell")]),
        ("2023-07-13", "Peluquería solidaria (sin actividad)", "Eixample", False,
         [S("higiene", "directo", "", "Tall de cabell")]),
    ]),
    ("centro_dia_sur", "Centro de Día Sur", [
        ("2024-05-06", "Centre de Dia Sud", "Sants-Montjuïc", False,
         [S("alimentacion", "directo", "Esmorzar de 8 a 10 h", "Esmorzar"),
          S("servicios_sociales", "directo", tipo="Servei d'Inserció Social (SIS)")]),
    ]),
    ("asesoria_juridica", "Asesoría Jurídica de Ejemplo", [
        ("2026-04-24", "Assessoria Jurídica Exemple", None, False,
         [S("asesoramiento", "derivacion", "Dimecres de 16 a 19 h", "Assessorament legal")]),
    ]),
    ("espacio_mujeres", "Espacio Mujeres de Ejemplo", [
        ("2023-09-16", "Espai Dones Exemple", "Gràcia", True,
         [S("asesoramiento", "directo", "Dilluns a dijous de 10 a 14 h", "Acompanyament i orientació",
            mujeres="Si, és una entitat d'atenció a les dones",
            como="Escriure a ejemplo.voluntaria@gmail.com")]),
        ("2026-05-14", "Espacio Mujeres de Ejemplo", "Gràcia", True,
         [S("asesoramiento", "directo", "Dilluns a dijous de 10 a 14 h", "Acompanyament i orientació",
            mujeres="Si, és una entitat d'atenció a les dones",
            como="Escriure a info@ejemplo-mujeres.org o a ejemplo.voluntaria@gmail.com")]),
    ]),
    ("consigna_raval", "Consigna del Raval", [
        ("2026-03-27", "CONSIGNA DEL RAVAL", "Ciutat Vella", True,
         [S("consigna", "directo", "Cada dia de 9 a 20 h", "Guardar motxilles i documents",
            cita="No, però caldrà parlar prèviament amb un educador/a",
            animales="No, però l'animal es pot quedar a la porta")]),
    ]),
    # Barcelona's municipal social services: always shown in the guide (business rule)
    ("sis", "SIS - Servei d'Inserció Social", [
        ("2026-04-08", "SIS", "Sant Martí", False, [S("servicios_sociales", "directo", tipo="Servei d'Inserció Social (SIS)")]),
    ]),
    ("saier", "SAIER - Servei d'Atenció a Immigrants, Emigrants i Refugiats", [
        ("2026-05-19", "SAIER", "Sants-Montjuïc", False,
         [S("servicios_sociales", "directo", tipo="Servei d'Atenció a Immigrants Emigrants i Refugiats (SAIER)")]),
    ]),
    ("cuesb", "CUESB - Centre d'Urgències i Emergències Socials de Barcelona", [
        ("2026-05-19", "CUESB", "Sant Martí", False,
         [S("servicios_sociales", "directo", tipo="Centre d'Urgències i Emergències Socials (CUESB)")]),
    ]),
]
TEST_SUBMISSION = ("2023-07-10", "Prova")  # a test row the volunteers left in the form export

RECURSO_COLS = ["recurso_id", "nombre", "direccion", "codigo_postal", "lat", "lon", "distrito", "como_llegar",
                "gmaps_url", "categorias", "n_servicios", "solo_derivacion", "estado", "activo", "visibilidad",
                "fecha_ultima_revision", "meses_sin_revisar", "necesita_revision", "revisar_motivo", "n_versiones",
                "submission_id", "nombre_formulario", "coordenadas_fuera_de_bcn", "otras_direcciones",
                "servicio_social_municipal", "version", "origen_coordenadas"]
SERVICIO_COLS = ["servicio_id", "recurso_id", "submission_id", "categoria", "categoria_nombre", "acceso", "tipo",
                 "horario", "detalle", "como_cita", "animales", "observaciones", "mujeres_texto", "mujeres",
                 "animales_texto", "cita_texto", "cita_previa", "fecha_ultima_revision", "mujeres_detalle",
                 "lista_espera", "requisitos", "tarjeta_sanitaria", "nombre", "distrito", "lat", "lon", "activo",
                 "estado"]
HISTORIAL_COLS = ["submission_id", "categoria", "categoria_nombre", "acceso", "tipo", "horario", "detalle",
                  "como_cita", "animales", "observaciones", "mujeres_texto", "mujeres", "animales_texto",
                  "cita_texto", "cita_previa", "fecha_ultima_revision", "mujeres_detalle", "lista_espera",
                  "requisitos", "tarjeta_sanitaria", "nombre", "version", "entidad_key"]


def yes_no(text):
    """Same conversion as the real converter: 'Sí...' -> True, 'No...' -> False, anything else -> empty."""
    t = text.strip().lower()
    if not t:
        return ""
    if t.startswith(("sí", "si")):
        return "True"
    if t.startswith("no"):
        return "False"
    return ""


def write(path, cols, rows):
    with open(path, "w", encoding="utf-8", newline="") as f:
        w = csv.DictWriter(f, fieldnames=cols, lineterminator="\n")
        w.writeheader()
        w.writerows(rows)


def main():
    for generated in (DATA / "guia_ids.csv", DATA / "interno", ROOT / "output"):  # reset previous runs
        if generated.is_dir():
            shutil.rmtree(generated)
        elif generated.exists():
            generated.unlink()
    DB.mkdir(parents=True, exist_ok=True)

    submissions = []  # (date, key, canonical, typed name, district, geocoded, services)
    for key, canonical, subs in ENTITIES:
        for date, typed, district, geocoded, services in subs:
            submissions.append((date, key, canonical, typed, district, geocoded, services))
    submissions.sort(key=lambda s: (s[0], s[1]))

    latest = {}
    for date, key, *_ in submissions:
        latest[key] = max(latest.get(key, ""), date)

    recursos, servicios, historial, mapeo = [], [], [], []
    versions = {}
    for n, (date, key, canonical, typed, district, geocoded, services) in enumerate(submissions, start=1):
        sid = f"S{n:04d}"
        versions[key] = versions.get(key, 0) + 1
        lat, lon = DISTRICT_POINT[district] if district else ("", "")
        published = date >= "2025-11-28"
        rid = str(n)
        recursos.append({
            "recurso_id": rid, "nombre": typed, "direccion": f"Carrer d'Exemple, {n}", "codigo_postal": "",
            "lat": lat, "lon": lon, "distrito": district or "", "como_llegar": "", "gmaps_url": "",
            "categorias": ", ".join(sorted({s["categoria"] for s in services})), "n_servicios": str(len(services)),
            "solo_derivacion": str(all(s["acceso"] == "derivacion" for s in services)),
            "estado": "publicado" if published else "pendiente_revision", "activo": "True", "visibilidad": "publica",
            "fecha_ultima_revision": date, "meses_sin_revisar": "", "necesita_revision": str(not published),
            "revisar_motivo": "" if published else "sin revisar hace más de 12 meses", "n_versiones": "1",
            "submission_id": sid, "nombre_formulario": typed, "coordenadas_fuera_de_bcn": "False",
            "otras_direcciones": "",
            "servicio_social_municipal": next((s["tipo"] for s in services if s["categoria"] == "servicios_sociales"), ""),
            "version": str(versions[key]),
            "origen_coordenadas": ("openstreetmap" if geocoded else "formulario") if district else "",
        })
        mapeo.append({"submission_id": sid, "fecha_envio": date, "nombre_original": typed, "recurso_id": key,
                      "nombre_canonico": canonical, "es_mas_reciente": str(date == latest[key]), "descartar": "False"})
        for s in services:
            row = {
                "submission_id": sid, "categoria": s["categoria"], "categoria_nombre": CATEGORY_NAME[s["categoria"]],
                "acceso": s["acceso"], "tipo": s["tipo"], "horario": s["horario"], "detalle": s["detalle"],
                "como_cita": s["como_cita"], "animales": yes_no(s["animales"]), "observaciones": "",
                "mujeres_texto": s["mujeres"], "mujeres": yes_no(s["mujeres"]), "animales_texto": s["animales"],
                "cita_texto": s["cita"], "cita_previa": yes_no(s["cita"]), "fecha_ultima_revision": date,
                "mujeres_detalle": "", "lista_espera": "", "requisitos": "", "tarjeta_sanitaria": "",
            }
            historial.append({**row, "nombre": typed, "version": str(versions[key]), "entidad_key": typed.lower()})
            servicios.append({**row, "servicio_id": str(len(servicios) + 1), "recurso_id": rid, "nombre": typed,
                              "distrito": district or "", "lat": lat, "lon": lon, "activo": "True",
                              "estado": "publicado" if published else "pendiente_revision"})

    # the test submission: in the export and in the mapping, marked to discard
    n = len(submissions) + 1
    date, typed = TEST_SUBMISSION
    recursos.append({**{c: "" for c in RECURSO_COLS}, "recurso_id": str(n), "nombre": typed,
                     "fecha_ultima_revision": date, "submission_id": f"S{n:04d}", "nombre_formulario": typed,
                     "estado": "pendiente_revision", "activo": "True", "n_versiones": "1", "n_servicios": "0"})
    mapeo.append({"submission_id": f"S{n:04d}", "fecha_envio": date, "nombre_original": typed, "recurso_id": "test",
                  "nombre_canonico": "Prova", "es_mas_reciente": "True", "descartar": "True"})

    write(DB / "recursos.csv", RECURSO_COLS, recursos)
    write(DB / "servicios.csv", SERVICIO_COLS, servicios)
    write(DB / "servicios_historial.csv", HISTORIAL_COLS, historial)
    write(DATA / "mapeo_duplicados.csv",
          ["submission_id", "fecha_envio", "nombre_original", "recurso_id", "nombre_canonico", "es_mas_reciente",
           "descartar"], mapeo)
    write(DATA / "correcciones_acceso.csv", ["recurso_clave", "categoria", "acceso", "fecha", "fuente", "motivo"], [
        {"recurso_clave": "albergue_mar", "categoria": "dormir", "acceso": "derivacion", "fecha": "2026-11-28",
         "fuente": "llamada a la entidad (ejemplo)", "motivo": "se entra por entrevista previa y hay lista de espera"}])
    write(DATA / "correcciones_categoria.csv",
          ["recurso_clave", "detalle_contiene", "categoria", "fecha", "fuente", "motivo"], [
        {"recurso_clave": "duchas_centro", "detalle_contiene": "dutxes", "categoria": "higiene", "fecha": "2026-11-28",
         "fuente": "revisión del detalle", "motivo": "es un servicio de duchas marcado como «otros»"}])
    write(DATA / "servicios_ocultos_guia.csv", ["recurso_clave", "detalle_contiene", "motivo"], [])

    print(f"{len(recursos)} resource rows ({len(ENTITIES)} fictional places + 1 test submission), "
          f"{len(servicios)} service rows -> {DB.relative_to(ROOT)}/")


if __name__ == "__main__":
    main()
