# -*- coding: utf-8 -*-
"""Genera tools/kmz61-payload.json a partir de DocExt/KmlRutas6.1.kmz.

Alcance EXACTO del KMZ 6.1 (el oficial):
  - La Puente: reemplazo completo, 2 lineas x 3 niveles.
  - EWP: actualizacion parcial, 16 tramos con la geometria corregida.
  - Todo lo demas (ANNEX, corredores troncales, Tabaco, CRS, E140,
    Laguna de Retencion, Tajo 100) NO se toca.

Los nombres del KML traen erratas de digitacion. Se normalizan a los ids
que ya usan `BomLineas` y `config.js`, para no crear filas duplicadas:

    L1 - LA PUENTE (- 90)   -> L1 - LA PUENTE (-90)
    L1 - LA PUENTE (-+20)   -> L1 - LA PUENTE (+20)

Uso:  python tools/kmz61-a-payload.py
"""
import json
import os
import re
import xml.etree.ElementTree as ET
import zipfile

NS = {"k": "http://www.opengis.net/kml/2.2"}
RAIZ = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
KMZ = os.path.join(RAIZ, "DocExt", "KmlRutas6.1.kmz")
SALIDA = os.path.join(RAIZ, "tools", "kmz61-payload.json")

# Tramos oficiales del KMZ 6.1 que entran al sistema.
TRAMOS_LA_PUENTE = [
    "L1 - LA PUENTE - SUMIDERO",
    "L1 - LA PUENTE (-90)",
    "L1 - LA PUENTE (+20)",
    "L2 - LA PUENTE - SUMIDERO",
    "L2 - LA PUENTE (-90)",
    "L2 - LA PUENTE (+20)",
]
TRAMOS_EWP = [
    "270-169", "169-183", "183-CRS",
    "113-110", "110-193", "193-CRS",
    "216-214", "214-269", "269-CRS",
    "235-284", "284-283", "283-RETENCION",
    "221-231", "247-231", "231-294", "294-RETENCION",
]

# Niveles oficiales confirmados por operacion (foto del 2026-12-10).
# El KMZ rotula el primer nivel como "SUMIDERO"; el nivel real es -180 N.
NIVELES_LA_PUENTE = {
    "SUMIDERO": "-180 N",
    "(-90)": "-90 N",
    "(+20)": "+20 N",
}

# Bombas oficiales de La Puente. ASIGNACION CORREGIDA POR OPERACION
# (2026-12-10): el KMZ 6.1 rotula los puntos con la linea equivocada. Los
# tramos conservan su nombre; lo que cambia es que equipo va en cada uno.
#
#   L1: 5000266 (-180 N) -> 5000139 (-90 N) -> 5000119 (+20 N)
#   L2: 5000154 (-180 N) -> 5000117 (-90 N) -> 5000109 (+20 N)
#
# El KMZ trae el punto "129 - L2 (-90)"; el equipo correcto es 5000139.
BOMBAS_LA_PUENTE = {
    "5000266": ("L1 - LA PUENTE - SUMIDERO", "-180 N"),
    "5000139": ("L1 - LA PUENTE (-90)", "-90 N"),
    "5000119": ("L1 - LA PUENTE (+20)", "+20 N"),
    "5000154": ("L2 - LA PUENTE - SUMIDERO", "-180 N"),
    "5000117": ("L2 - LA PUENTE (-90)", "-90 N"),
    "5000109": ("L2 - LA PUENTE (+20)", "+20 N"),
}

# Coordenada de cada equipo: la del punto que el KMZ registra para ese codigo.
# La posicion fisica NO se toca (es la que levanto topografia); lo unico que
# estaba mal era a que linea pertenece cada bomba.
PUNTOS_LA_PUENTE = {
    "5000154": (-72.5395058, 11.1473654),   # "154- L1 - SUMIDERO"
    "5000266": (-72.5395004, 11.1472053),   # "266 - L2 - SUMIDERO"
    "5000117": (-72.5520887, 11.1483165),   # "117 - L1 (-90)"
    "5000139": (-72.5520857, 11.1480971),   # "129 - L2 (-90)"
    "5000119": (-72.5587004, 11.1521200),   # "119 - L1 (+20)"
    "5000109": (-72.5586925, 11.1518909),   # "109 - L2 (+20)"
}


def normalizar_nombre(nombre):
    """Lleva el nombre del KML al id que ya existe en BomLineas."""
    n = nombre.strip()
    n = re.sub(r"\(\s*-\s*90\s*\)", "(-90)", n)
    n = re.sub(r"\(\s*-\+\s*20\s*\)", "(+20)", n)
    n = re.sub(r"\(\s*\+\s*20\s*\)", "(+20)", n)
    n = re.sub(r"\s+", " ", n)
    return n


def leer_kml():
    with zipfile.ZipFile(KMZ) as z:
        with z.open("doc.kml") as f:
            return ET.parse(f).getroot()


def coordenadas(elemento):
    c = elemento.find("k:coordinates", NS)
    if c is None:
        c = elemento.find(".//k:coordinates", NS)
    if c is None or not c.text:
        return []
    return [[round(float(x), 9) for x in t.split(",")[:2]] for t in c.text.split()]


def main():
    raiz = leer_kml()
    lineas = {}
    puntos = {}

    for pm in raiz.findall(".//k:Placemark", NS):
        nombre_el = pm.find("k:name", NS)
        nombre = (nombre_el.text or "").strip() if nombre_el is not None else ""
        if not nombre:
            continue
        ls = pm.find(".//k:LineString", NS)
        if ls is not None:
            c = coordenadas(ls)
            if c:
                lineas[normalizar_nombre(nombre)] = c
            continue
        pt = pm.find(".//k:Point", NS)
        if pt is not None:
            c = coordenadas(pt)
            if c:
                puntos[nombre] = c[0]

    salida_lineas = []
    for titulo in TRAMOS_LA_PUENTE + TRAMOS_EWP:
        c = lineas.get(titulo)
        if not c:
            raise SystemExit("FALTA en el KMZ: " + titulo)
        es_puente = titulo in TRAMOS_LA_PUENTE
        salida_lineas.append({
            "accion": "reemplazar",
            "motivo": "La Puente oficial KMZ 6.1" if es_puente
                      else "EWP geometria corregida KMZ 6.1",
            "Title": titulo,
            "Tajo": "LA-PUENTE" if es_puente else "EWP",
            "Estado": "disponible",
            "Geometria": json.dumps(
                {"type": "LineString", "coordinates": c},
                ensure_ascii=False),
            "vertices": len(c),
        })

    # Bombas: el codigo ya existe en BomEstaciones; aqui solo se publica su
    # LineaId y su Nivel para que el mapa y el diagrama las ubiquen.
    salida_bombas = []
    for codigo, (linea_id, nivel) in BOMBAS_LA_PUENTE.items():
        lon, lat = PUNTOS_LA_PUENTE[codigo]
        salida_bombas.append({
            "accion": "reemplazar",
            "motivo": "La Puente: asignacion corregida por operacion",
            "codigo": codigo,
            "Title": codigo,
            "Tajo": "LA-PUENTE",
            "LineaId": linea_id,
            "Nivel": nivel,
            "Latitud": lat,
            "Longitud": lon,
        })

    payload = {
        "generado": "2026-12-10",
        "fuente": "KmlRutas6.1.kmz",
        "alcance": "La Puente (reemplazo completo) y EWP (16 tramos corregidos)",
        "nivelesLaPuente": NIVELES_LA_PUENTE,
        "lineas": salida_lineas,
        "bombas": salida_bombas,
    }
    with open(SALIDA, "w", encoding="utf-8") as f:
        json.dump(payload, f, ensure_ascii=False, indent=2)

    print("OK ->", SALIDA)
    print("  lineas:", len(salida_lineas),
          "(La Puente", len(TRAMOS_LA_PUENTE), "/ EWP", len(TRAMOS_EWP), ")")
    print("  bombas:", len(salida_bombas))
    for b in salida_bombas:
        print("   ", b["codigo"], b["LineaId"], b["Nivel"], b["Latitud"], b["Longitud"])


if __name__ == "__main__":
    main()
