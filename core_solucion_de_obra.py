import re
from typing import List, Dict, Any

# ---------- PARSEO DE TEXTO A PIEZAS ----------

def parsear_piezas(texto: str) -> List[Dict[str, Any]]:
    """
    Convierte el texto pegado en una lista de piezas:
    [{"cantidad": 6, "perfil": "PEX 101", "largo": 1083}, ...]
    Soporta cualquier tipo de nombre: PEX, PIN, SLAB, TECHO, etc.
    Formato:
      6 PEX 101 de 1083
      1 SLAB 1 de 2000
      2 techo 200 de 3500
    """
    piezas = []
    patron = r'(\d+)\s+([A-Za-z]+)\s*([0-9]*)\s*(VT)?\s*de\s*(\d+)'

    for linea in texto.splitlines():
        linea = linea.strip()
        if not linea:
            continue

        m = re.match(patron, linea, re.IGNORECASE)
        if m:
            cantidad = int(m.group(1))
            tipo = m.group(2).upper()
            codigo = m.group(3)
            vt_flag = m.group(4)
            largo = int(m.group(5))

            perfil = tipo
            if codigo:
                perfil += f" {codigo}"
            if vt_flag:
                perfil += " VT"

            piezas.append({
                "cantidad": cantidad,
                "perfil": perfil,
                "largo": largo
            })

    return piezas


# ---------- OPTIMIZACIÓN DE CORTES ----------

def optimizar_cortes(piezas: List[Dict[str, Any]], bar_length: int, kerf: int):
    items = []
    for p in piezas:
        for _ in range(p["cantidad"]):
            items.append({"perfil": p["perfil"], "largo": p["largo"]})

    # ordenar de mayor a menor
    items.sort(key=lambda x: x["largo"], reverse=True)

    barras = []
    for item in items:
        largo = item["largo"]
        colocado = False

        for barra in barras:
            extra = largo + (kerf if len(barra["items"]) >= 1 else 0)
            if barra["usado"] + extra <= bar_length:
                barra["items"].append(item)
                barra["usado"] += extra
                colocado = True
                break

        if not colocado:
            barras.append({
                "items": [item],
                "usado": largo
            })

    return barras


# ---------- FUNCIÓN ALTO NIVEL PARA LA API ----------

def optimizar_desde_texto(bar_length: int, kerf: int, texto: str) -> Dict[str, Any]:
    """
    Función principal que usará la API:
    recibe largo de barra, kerf y texto de piezas,
    devuelve resumen y detalle en formato JSON-friendly.
    """
    piezas = parsear_piezas(texto)

    if not piezas:
        return {
            "ok": False,
            "error": "No se detectaron piezas. Revisar el formato del listado."
        }

    barras = optimizar_cortes(piezas, bar_length, kerf)

    total_barras = len(barras)
    total_piezas = sum(p["cantidad"] for p in piezas)
    total_largo_cortes = sum(p["cantidad"] * p["largo"] for p in piezas)
    total_material_usado = total_barras * bar_length
    desperdicio_total = total_material_usado - total_largo_cortes
    porcentaje_desperdicio = (desperdicio_total / total_material_usado) * 100 if total_material_usado else 0

    # Resumen GENÉRICO por tipo de perfil (primera palabra del nombre)
    tipos: Dict[str, Dict[str, float]] = {}
    for p in piezas:
        tipo = p["perfil"].split()[0]  # PEX / PIN / SLAB / TECHO / ...
        info = tipos.setdefault(tipo, {"piezas": 0, "mm": 0.0})
        info["piezas"] += p["cantidad"]
        info["mm"] += p["cantidad"] * p["largo"]

    por_tipo = []
    for tipo, info in sorted(tipos.items()):
        por_tipo.append({
            "tipo": tipo,
            "piezas": int(info["piezas"]),
            "metros": info["mm"] / 1000.0
        })

    # Convertimos barras a algo fácil de mostrar
    barras_serializables = []
    for i, barra in enumerate(barras, start=1):
        sobrante = bar_length - barra["usado"]

        resumen_items = {}
        for it in barra["items"]:
            clave = (it["perfil"], it["largo"])
            resumen_items[clave] = resumen_items.get(clave, 0) + 1

        items_barra = []
        for (perfil, largo), cant in sorted(resumen_items.items(), key=lambda kv: kv[0][1], reverse=True):
            items_barra.append({
                "perfil": perfil,
                "largo": largo,
                "cantidad": cant
            })

        barras_serializables.append({
            "numero": i,
            "sobrante": sobrante,
            "items": items_barra
        })

    return {
        "ok": True,
        "resumen": {
            "total_barras": total_barras,
            "total_piezas": total_piezas,
            "metros_usados": total_largo_cortes / 1000,
            "desperdicio_mm": desperdicio_total,
            "desperdicio_porcentaje": porcentaje_desperdicio,
            "por_tipo": por_tipo,  # <-- genérico: PEX, PIN, SLAB, etc.
        },
        "barras": barras_serializables
    }
