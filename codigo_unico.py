"""
╔══════════════════════════════════════════════════════════════════╗
║  codigo_unico.py — Generador de Códigos Únicos de 6 Dígitos      ║
║  Coopidrogas v2.1 | Mayo 2026                                     ║
║                                                                   ║
║  Genera códigos numéricos de 6 dígitos únicos para cada          ║
║  producto/sellada en el sistema. Compatible con escáneres         ║
║  USB tipo pistola (input de teclado).                             ║
╚══════════════════════════════════════════════════════════════════╝
"""

import random
import re


# ──────────────────────────────────────────────────────────────────
#  GENERADOR
# ──────────────────────────────────────────────────────────────────

def generar_codigo_unico(codigos_existentes: set) -> str:
    """
    Genera un código numérico único de exactamente 6 dígitos.
    Garantiza que no exista en el conjunto codigos_existentes.

    Args:
        codigos_existentes: set de strings con códigos ya asignados.

    Returns:
        String de 6 dígitos, ej: '483921'

    Raises:
        RuntimeError si no puede generar un código único tras 1000 intentos
        (prácticamente imposible con 900 000 combinaciones posibles).
    """
    for _ in range(1000):
        codigo = str(random.randint(100_000, 999_999))
        if codigo not in codigos_existentes:
            return codigo
    raise RuntimeError("No se pudo generar un código único de 6 dígitos. "
                       "El espacio de códigos puede estar agotado.")


def validar_formato_codigo(codigo: str) -> bool:
    """
    Valida que el código tenga exactamente 6 dígitos numéricos.

    Args:
        codigo: string a validar

    Returns:
        True si es válido, False en caso contrario.
    """
    return bool(codigo) and bool(re.match(r"^\d{6}$", str(codigo).strip()))


# ──────────────────────────────────────────────────────────────────
#  RECOLECTOR — extrae todos los códigos únicos existentes en data
# ──────────────────────────────────────────────────────────────────

def recolectar_codigos_existentes(rutas: dict) -> set:
    """
    Recorre todas las rutas y puestos y recolecta el conjunto
    completo de códigos únicos ya asignados.

    Args:
        rutas: dict completo de rutas desde data.json

    Returns:
        set de strings con todos los código_unico existentes.
    """
    codigos = set()
    for r in rutas.values():
        # Productos de ruta clásica
        for p in r.get("productos", []):
            cu = p.get("codigo_unico")
            if cu:
                codigos.add(str(cu))
        # Productos dentro de puestos
        for puesto in r.get("puestos", []):
            for p in puesto.get("productos", []):
                cu = p.get("codigo_unico")
                if cu:
                    codigos.add(str(cu))
    return codigos


def asignar_codigos_a_productos(productos: list, codigos_existentes: set) -> list:
    """
    Asigna un codigo_unico a cada producto de la lista que no lo tenga.
    Modifica la lista in-place Y retorna la misma lista.

    Args:
        productos: lista de dicts de productos
        codigos_existentes: set actualizable (se actualiza durante el proceso)

    Returns:
        La misma lista de productos con codigo_unico asignado.
    """
    for prod in productos:
        if not prod.get("codigo_unico"):
            nuevo = generar_codigo_unico(codigos_existentes)
            prod["codigo_unico"] = nuevo
            codigos_existentes.add(nuevo)
    return productos


# ──────────────────────────────────────────────────────────────────
#  BÚSQUEDA GLOBAL por código único
# ──────────────────────────────────────────────────────────────────

def buscar_por_codigo_unico(rutas: dict, codigo: str):
    """
    Busca un producto en todas las rutas y puestos por su codigo_unico.

    Args:
        rutas: dict completo de rutas
        codigo: string de 6 dígitos a buscar

    Returns:
        dict con los datos del hallazgo, o None si no se encuentra:
        {
            "ruta_id":    str,
            "puesto_id":  str | None,
            "drogeria":   str,
            "producto":   dict  (el objeto producto completo),
            "ruta_data":  dict  (el objeto ruta completo),
            "puesto_data":dict | None
        }
    """
    codigo = str(codigo).strip()
    for ruta_id, ruta_data in rutas.items():
        # ── Buscar en ruta clásica (sin puestos) ─────────────────
        for prod in ruta_data.get("productos", []):
            if str(prod.get("codigo_unico", "")) == codigo:
                return {
                    "ruta_id":    ruta_id,
                    "puesto_id":  None,
                    "drogeria":   ruta_data.get("drogeria", ""),
                    "producto":   prod,
                    "ruta_data":  ruta_data,
                    "puesto_data": None,
                }
        # ── Buscar en puestos ─────────────────────────────────────
        for puesto in ruta_data.get("puestos", []):
            for prod in puesto.get("productos", []):
                if str(prod.get("codigo_unico", "")) == codigo:
                    return {
                        "ruta_id":    ruta_id,
                        "puesto_id":  puesto.get("puesto_id"),
                        "drogeria":   puesto.get("drogeria", ruta_data.get("drogeria", "")),
                        "producto":   prod,
                        "ruta_data":  ruta_data,
                        "puesto_data": puesto,
                    }
    return None


# ──────────────────────────────────────────────────────────────────
#  MIGRACIÓN — añade código único a datos existentes
# ──────────────────────────────────────────────────────────────────

def migrar_codigos_existentes(rutas: dict) -> tuple:
    """
    Migración de datos: recorre todas las rutas y asigna
    codigo_unico a los productos que aún no lo tienen.

    Args:
        rutas: dict completo de rutas (se modifica in-place)

    Returns:
        (rutas_modificadas, cantidad_asignados)
    """
    codigos_existentes = recolectar_codigos_existentes(rutas)
    asignados = 0

    for ruta_data in rutas.values():
        # Ruta clásica
        for prod in ruta_data.get("productos", []):
            if not prod.get("codigo_unico"):
                nuevo = generar_codigo_unico(codigos_existentes)
                prod["codigo_unico"] = nuevo
                codigos_existentes.add(nuevo)
                asignados += 1
        # Puestos
        for puesto in ruta_data.get("puestos", []):
            for prod in puesto.get("productos", []):
                if not prod.get("codigo_unico"):
                    nuevo = generar_codigo_unico(codigos_existentes)
                    prod["codigo_unico"] = nuevo
                    codigos_existentes.add(nuevo)
                    asignados += 1

    return rutas, asignados