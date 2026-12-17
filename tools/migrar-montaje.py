"""Migracion de BomEstaciones a posiciones con clave estable + asignaciones.

REGLAS (no negociables)
  - La clave de posicion NO depende del codigo de bomba ni de Title:
    `POS-<Id>` (Id de la fila). Reemplazar la bomba no cambia la clave.
  - Solo se migran relaciones INEQUIVOCAS:
      * codigo de bomba de 7 digitos (con sufijo -n opcional),
      * una unica fila en BomActivos,
      * relacion ESTAxxx valida,
      * ubicacion del maestro coherente con el tajo local.
  - Las dos filas de 5000228 NO se resuelven (quedan bloqueadas).
  - EWP L5/L6 (5000231 / 5000294) se conservan como asignacion fisica unica.
  - No se inventa ninguna relacion ESTAxxx.
  - Idempotente: volver a ejecutar no duplica ni cambia nada.
  - Nunca toca horas, estados operativos, bitacoras ni el maestro oficial.

USO
  python migrar-montaje.py --archivo data/backup.json            # dry-run
  python migrar-montaje.py --archivo data/backup.json --aplicar   # escribe

La escritura usa la sesion autenticada del navegador: el navegador postea
las peticiones a este script (servidor local) o el script genera el
paquete JSON para que lo ejecute el navegador.
"""
from __future__ import annotations

import argparse
import json
import os
import re
import sys
import unicodedata
from datetime import datetime, timezone

CODIGO = re.compile(r"^(\d{7}(?:-\d)?)$")
ESTA = re.compile(r"^ESTA\d{3}$")
CODIGO_EN = re.compile(r"(\d{7}(?:-\d)?)")


def texto(v) -> str:
    return "" if v is None else str(v).strip()


def codigo_bomba(v) -> str:
    m = CODIGO_EN.search(texto(v))
    return m.group(1) if m else ""


def comparable(v) -> str:
    base = unicodedata.normalize("NFD", texto(v))
    base = base.encode("ascii", "ignore").decode().upper()
    return re.sub(r"[^A-Z0-9]+", " ", base).strip()


def analizar(estaciones, activos, compartidas=()) -> dict:
    """Dry-run: clasifica cada fila de BomEstaciones. NO escribe nada."""
    por_codigo: dict[str, list] = {}
    for a in activos:
        c = texto(a.get("Bomba") or "")
        if c:
            por_codigo.setdefault(c, []).append(a)

    conteo: dict[str, int] = {}
    for f in estaciones:
        c = codigo_bomba(f.get("Title"))
        if c:
            conteo[c] = conteo.get(c, 0) + 1

    migrar, bloqueadas = [], []
    for f in estaciones:
        id_ = f.get("Id")
        titulo = texto(f.get("Title"))
        cod = codigo_bomba(titulo)

        def bloquear(tipo: str, detalle: str) -> None:
            bloqueadas.append({
                "Id": id_, "Title": titulo, "tipo": tipo, "detalle": detalle,
            })

        if not CODIGO.match(cod):
            bloquear("SIN_CODIGO", "La fila no tiene un codigo de bomba valido.")
            continue
        if conteo[cod] > 1:
            bloquear("BOMBA_DUPLICADA",
                     f"La bomba {cod} aparece en {conteo[cod]} filas de BomEstaciones.")
            continue
        filas = por_codigo.get(cod, [])
        if len(filas) != 1:
            bloquear("SIN_MAESTRO", f"El codigo {cod} no tiene una unica fila en BomActivos.")
            continue
        m = filas[0]
        esta = texto(m.get("Estacion"))
        if not ESTA.match(esta):
            bloquear("ESTA_INVALIDO", f"BomActivos no tiene una estacion ESTAxxx valida para {cod}.")
            continue
        if comparable(m.get("Ubicacion")) != comparable(f.get("Tajo")):
            bloquear("UBICACION_DISCREPANTE",
                     f"Maestro ubica {cod} en '{texto(m.get('Ubicacion'))}' y BomEstaciones en "
                     f"'{texto(f.get('Tajo'))}'.")
            continue
        migrar.append({
            "Id": id_,
            "Title": titulo,
            "Bomba": cod,
            "ClavePosicion": f"POS-{id_}",
            "EstacionBombeo": esta,
            "Tajo": texto(f.get("Tajo")),
            "LineaId": texto(f.get("LineaId")),
            "Nivel": f.get("Nivel"),
            "Estado": texto(f.get("Estado")),
            "Compartida": cod in {codigo_bomba(c) for c in compartidas},
        })
    return {"migrar": migrar, "bloqueadas": bloqueadas}


def main() -> int:
    ap = argparse.ArgumentParser(description="Migracion de posiciones de bombeo")
    ap.add_argument("--archivo", required=True, help="Respaldo JSON con las listas")
    ap.add_argument("--aplicar", action="store_true", help="Escribe en SharePoint")
    ap.add_argument("--salida", default="", help="Archivo JSON con el plan")
    ap.add_argument("--compartidas", default="5000231,5000294",
                    help="Bombas compartidas entre lineas (EWP L5/L6)")
    args = ap.parse_args()

    with open(args.archivo, encoding="utf-8") as fh:
        datos = json.load(fh)
    listas = datos.get("listas", datos)
    compartidas = [c.strip() for c in args.compartidas.split(",") if c.strip()]
    plan = analizar(listas.get("BomEstaciones", []), listas.get("BomActivos", []), compartidas)

    print("=" * 68)
    print("MIGRACION DE POSICIONES (montaje / desmontaje)")
    print("=" * 68)
    print(f"  Generado:        {datetime.now(timezone.utc).isoformat()}")
    print(f"  Archivo:         {args.archivo}")
    print(f"  Modo:            {'APLICAR' if args.aplicar else 'DRY-RUN (no escribe)'}")
    print(f"  Filas leidas:    {len(listas.get('BomEstaciones', []))}")
    print(f"  A migrar:       {len(plan['migrar'])}")
    print(f"  Bloqueadas:      {len(plan['bloqueadas'])}")
    print("-" * 68)
    por_tipo: dict[str, int] = {}
    for b in plan["bloqueadas"]:
        por_tipo[b["tipo"]] = por_tipo.get(b["tipo"], 0) + 1
    for tipo, n in sorted(por_tipo.items()):
        print(f"  {tipo}: {n}")
    print("-" * 68)
    print("  Detalle de bloqueadas:")
    for b in plan["bloqueadas"]:
        print(f"    Id {b['Id']:>3}  {b['Title']:<12} {b['tipo']}: {b['detalle']}")
    print("=" * 68)

    if args.salida:
        with open(args.salida, "w", encoding="utf-8") as fh:
            json.dump(plan, fh, ensure_ascii=False, indent=1)
        print(f"  Plan escrito en: {args.salida}")

    if args.aplicar:
        print("  MODO APLICAR: el plan debe ejecutarse con la sesion autenticada")
        print("  (script de navegador). Ver tools/migrar-montaje-navegador.js.")
        return 2
    return 0


if __name__ == "__main__":
    sys.exit(main())
