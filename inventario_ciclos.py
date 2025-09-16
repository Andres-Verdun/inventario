# -*- coding: utf-8 -*-
"""
Inventario escolar (ciclos por grado) + Editorial + Buscar/Ver/Editar/Borrar
----------------------------------------------------------------------------
- Campos: Título, Editorial, Materia, Grado -> clasifica Ciclo automáticamente
- Guarda en Excel: inventario_ciclos.xlsx
- Menú:
    1) Agregar
    2) Listar
    3) Buscar (por palabra o ID) -> ver detalles / editar / borrar
    4) Exportar CSV
    5) Salir

Requisitos: pip install openpyxl
"""
import re
import csv
import unicodedata
import datetime as dt
from pathlib import Path
from typing import Optional, List, Dict, Any

from openpyxl import Workbook, load_workbook

EXCEL_FILE = Path("inventario_ciclos.xlsx")
COLS = [
    "ID",
    "Título",
    "Editorial",
    "Materia",
    "Grado (ingresado)",
    "Grado (normalizado)",
    "Ciclo",
    "Fecha de alta",
]

# ---------- Utilidades de texto (normalización para búsquedas) ----------


def _strip_accents(s: str) -> str:
    """Elimina tildes/diacríticos: á->a, é->e, ñ se mantiene como ñ (también normalizada)."""
    nf = unicodedata.normalize("NFD", s)
    return "".join(ch for ch in nf if unicodedata.category(ch) != "Mn")


def normalize_token(s: str) -> str:
    """
    Normaliza texto para comparar:
    - minúsculas
    - sin acentos
    - recorte de espacios
    - si termina en 's', también matchea sin la 's' (plural simple)
    """
    if not s:
        return ""
    s = _strip_accents(s.strip().lower())
    return s


def token_variants(s: str) -> List[str]:
    """Devuelve variantes simples para cubrir plural 's' al final."""
    base = normalize_token(s)
    out = [base]
    if base.endswith("s") and len(base) > 1:
        out.append(base[:-1])
    return list(dict.fromkeys(out))  # sin duplicados


def text_matches(haystack: str, needle: str) -> bool:
    """
    Coincidencia flexible: needle contra haystack (ambos normalizados).
    - sin acentos, sin mayúsculas, tolera plural 's'.
    - substring match (contains).
    """
    if not needle:
        return False
    hay = normalize_token(haystack or "")
    for n in token_variants(needle):
        if n and n in hay:
            return True
    return False

# ---------- Excel ----------


def ensure_book(path: Path) -> None:
    if path.exists():
        try:
            wb = load_workbook(path)
            ws = wb.active
            headers = [c.value for c in next(
                ws.iter_rows(min_row=1, max_row=1))]
            wb.close()
            if headers != COLS:
                backup = path.with_suffix(".backup.xlsx")
                path.rename(backup)
                _create_new(path)
        except Exception:
            _create_new(path)
    else:
        _create_new(path)


def _create_new(path: Path) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "Inventario"
    ws.append(COLS)
    wb.save(path)
    wb.close()


def next_id(path: Path) -> int:
    wb = load_workbook(path)
    ws = wb.active
    last = ws.max_row
    if last <= 1:
        wb.close()
        return 1
    # Buscar el último ID válido desde abajo
    for r in range(last, 1, -1):
        val = ws.cell(row=r, column=1).value
        try:
            n = int(val)
            wb.close()
            return n + 1
        except Exception:
            continue
    wb.close()
    return 1


def append_row(path: Path, row: List[Any]) -> None:
    wb = load_workbook(path)
    ws = wb.active
    ws.append(row)
    wb.save(path)
    wb.close()


def read_all(path: Path) -> List[Dict[str, Any]]:
    wb = load_workbook(path, data_only=True)
    ws = wb.active
    out = []
    for r in ws.iter_rows(min_row=2, values_only=True):
        if not any(r):
            continue
        out.append({k: v for k, v in zip(COLS, r)})
    wb.close()
    return out


def find_row_by_id(path: Path, id_int: int) -> Optional[int]:
    """Devuelve el número de fila (1-based) donde está el ID, o None."""
    wb = load_workbook(path)
    ws = wb.active
    for r in range(2, ws.max_row + 1):
        val = ws.cell(row=r, column=1).value
        try:
            if int(val) == id_int:
                wb.close()
                return r
        except Exception:
            continue
    wb.close()
    return None


def get_item_by_row(path: Path, row_index: int) -> Dict[str, Any]:
    wb = load_workbook(path, data_only=True)
    ws = wb.active
    values = [ws.cell(row=row_index, column=c).value for c in range(
        1, len(COLS) + 1)]
    wb.close()
    return {k: v for k, v in zip(COLS, values)}


def update_row(path: Path, row_index: int, new_values: Dict[str, Any]) -> None:
    wb = load_workbook(path)
    ws = wb.active
    for c, colname in enumerate(COLS, start=1):
        if colname in new_values:
            ws.cell(row=row_index, column=c, value=new_values[colname])
    wb.save(path)
    wb.close()


def delete_row(path: Path, row_index: int) -> None:
    wb = load_workbook(path)
    ws = wb.active
    ws.delete_rows(row_index, 1)
    wb.save(path)
    wb.close()

# ---------- Lógica de grados ----------


def parse_grado(raw: str) -> Optional[int]:
    """Devuelve el número de grado (1..7) a partir de cadenas como:
    '1', '1°', '1er', '2do', '3ro', '4to', '5to', '6to', '7mo'
    """
    if not raw:
        return None
    s = raw.strip().lower().replace('º', '°')

    m = re.search(r'([1-7])', s)
    if m:
        return int(m.group(1))

    palabras = {
        'primer': 1, 'primero': 1,
        'segundo': 2,
        'tercero': 3, 'tercer': 3,
        'cuarto': 4,
        'quinto': 5,
        'sexto': 6,
        'séptimo': 7, 'septimo': 7,
    }
    for k, v in palabras.items():
        if k in s:
            return v
    return None


def normaliza_grado(n: int) -> str:
    return f"{n}°"


def ciclo_por_grado(n: int) -> str:
    if 1 <= n <= 3:
        return "Primer Ciclo"
    if 4 <= n <= 5:
        return "Segundo Ciclo"
    if 6 <= n <= 7:
        return "Tercer Ciclo"
    return "Sin ciclo"

# ---------- Helpers de input ----------


def input_nonempty(msg: str) -> str:
    v = input(msg).strip()
    while not v:
        v = input(msg).strip()
    return v


def input_optional(msg: str) -> str:
    return input(msg).strip()

# ---------- Operaciones ----------


def agregar():
    print("\n— Agregar libro/manual —")
    titulo = input_nonempty("Título: ")
    editorial = input_optional("Editorial (opcional): ")
    materia = input_nonempty("Materia: ")

    grado_raw = input_nonempty(
        "Grado (ej: 1°, 1er, 2do, 3ro, 4to, 5to, 6to, 7mo): ")
    grado_num = parse_grado(grado_raw)
    while grado_num is None:
        print("⚠️ No entendí el grado. Probá con 1°, 1er, 2do, 3ro, 4to, 5to, 6to o 7mo.")
        grado_raw = input_nonempty("Grado: ")
        grado_num = parse_grado(grado_raw)

    grado_norm = normaliza_grado(grado_num)
    ciclo = ciclo_por_grado(grado_num)

    ensure_book(EXCEL_FILE)
    _id = next_id(EXCEL_FILE)
    fecha = dt.date.today().isoformat()
    row = [_id, titulo, editorial, materia,
           grado_raw, grado_norm, ciclo, fecha]
    append_row(EXCEL_FILE, row)
    print(
        f"✅ Agregado #{_id} | {titulo} | {editorial or '-'} | {materia} | {grado_norm} → {ciclo}\n")


def listar():
    ensure_book(EXCEL_FILE)
    items = read_all(EXCEL_FILE)
    if not items:
        print("No hay registros aún.\n")
        return
    print(f"Total: {len(items)} registro(s)\n" + "-"*90)
    for it in items:
        print(f"#{it['ID']} | {it['Título']} | {it['Editorial'] or '-'} | {it['Materia']} | {it['Grado (normalizado)']} | {it['Ciclo']}")
    print("-"*90 + "\n")


def exportar_csv():
    ensure_book(EXCEL_FILE)
    data = read_all(EXCEL_FILE)
    if not data:
        print("No hay datos para exportar.\n")
        return
    out = Path("inventario_ciclos.csv")
    with out.open("w", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        w.writerow(COLS)
        for it in data:
            w.writerow([it.get(k, "") for k in COLS])
    print(f"📄 Exportado: {out.resolve()}\n")


def _mostrar_detalle(detalle: Dict[str, Any]) -> None:
    print("\n— Detalles —")
    for k in COLS:
        print(f"{k}: {detalle.get(k) or '-'}")


def _flujo_detalle_editar_borrar(id_sel: int, row_index: int) -> None:
    detalle = get_item_by_row(EXCEL_FILE, row_index)
    _mostrar_detalle(detalle)

    print("\nAcciones: 1) Editar  2) Borrar  3) Volver")
    op = input_optional("Elegí una opción (1-3): ").strip()
    if op == "1":
        editar(id_sel, row_index, detalle)
    elif op == "2":
        borrar(id_sel, row_index, detalle)
    else:
        return


def buscar():
    """Buscar por ID o por palabra en Título/Editorial/Materia (flexible sin acentos/plurales)."""
    ensure_book(EXCEL_FILE)
    data = read_all(EXCEL_FILE)
    if not data:
        print("No hay registros aún.\n")
        return

    term = input_nonempty(
        "Buscar (ID o palabra en Título/Editorial/Materia): ").strip()

    # Si es un número, buscamos por ID directamente
    if term.isdigit():
        id_sel = int(term)
        row_index = find_row_by_id(EXCEL_FILE, id_sel)
        if row_index is None:
            print("ID no encontrado.\n")
            return
        _flujo_detalle_editar_borrar(id_sel, row_index)
        return

    # Si es texto, búsqueda flexible en Título/Editorial/Materia/Ciclo
    hits: List[Dict[str, Any]] = []
    for it in data:
        if (
            text_matches(str(it.get("Título", "")), term) or
            text_matches(str(it.get("Editorial", "")), term) or
            text_matches(str(it.get("Materia", "")), term) or
            text_matches(str(it.get("Ciclo", "")), term)
        ):
            hits.append(it)

    if not hits:
        print("Sin coincidencias.\n")
        return

    print(f"\nCoincidencias: {len(hits)}\n" + "-"*90)
    for it in hits:
        print(f"#{it['ID']} | {it['Título']} | {it['Editorial'] or '-'} | {it['Materia']} | {it['Grado (normalizado)']} | {it['Ciclo']}")
    print("-"*90)

    sel = input_optional(
        "Ingresá el ID para ver detalles (o Enter para volver): ").strip()
    if not sel:
        return
    if not sel.isdigit():
        print("ID inválido.\n")
        return
    id_sel = int(sel)
    row_index = find_row_by_id(EXCEL_FILE, id_sel)
    if row_index is None:
        print("ID no encontrado.\n")
        return
    _flujo_detalle_editar_borrar(id_sel, row_index)


def editar(id_sel: int, row_index: int, actual: Dict[str, Any]) -> None:
    """Editar campos. Enter = mantener. Recalcula ciclo si cambia el grado."""
    print("\n— Editar — (Enter = mantener)")
    t_nuevo = input_optional(
        f"Título [{actual['Título']}]: ") or actual['Título']
    e_nuevo = input_optional(f"Editorial [{actual['Editorial'] or ''}]: ") or (
        actual['Editorial'] or '')
    m_nuevo = input_optional(
        f"Materia [{actual['Materia']}]: ") or actual['Materia']

    g_raw_actual = actual["Grado (ingresado)"] or ""
    g_nuevo_raw = input_optional(f"Grado [{g_raw_actual}]: ") or g_raw_actual

    g_num = parse_grado(g_nuevo_raw)
    while g_num is None:
        print("⚠️ No entendí el grado. Probá con 1°, 1er, 2do, 3ro, 4to, 5to, 6to o 7mo.")
        g_nuevo_raw = input_nonempty("Grado: ")
        g_num = parse_grado(g_nuevo_raw)

    g_norm = normaliza_grado(g_num)
    ciclo = ciclo_por_grado(g_num)

    update_row(EXCEL_FILE, row_index, {
        "Título": t_nuevo,
        "Editorial": e_nuevo,
        "Materia": m_nuevo,
        "Grado (ingresado)": g_nuevo_raw,
        "Grado (normalizado)": g_norm,
        "Ciclo": ciclo,
    })
    print(f"✅ Editado #{id_sel}\n")


def borrar(id_sel: int, row_index: int, actual: Dict[str, Any]) -> None:
    print("\n— Borrar —")
    print(f"Vas a borrar #{id_sel} | {actual['Título']} | {actual['Materia']}")
    conf = input_optional("Confirmar (S/N): ").strip().lower()
    if conf == "s":
        delete_row(EXCEL_FILE, row_index)
        print("🗑 Registro borrado.\n")
    else:
        print("Cancelado.\n")

# ---------- Menú ----------


def menu():
    ensure_book(EXCEL_FILE)
    while True:
        print("===== Inventario (Título / Editorial / Materia / Grado) =====")
        print("1) Agregar")
        print("2) Listar")
        print("3) Buscar (por palabra o ID)")
        print("4) Exportar CSV")
        print("5) Salir")
        op = input("Opción (1-5): ").strip()
        if op == "1":
            agregar()
        elif op == "2":
            listar()
        elif op == "3":
            buscar()
        elif op == "4":
            exportar_csv()
        elif op == "5":
            print("¡Listo!")
            break
        else:
            print("Opción inválida.\n")


if __name__ == "__main__":
    try:
        menu()
    except KeyboardInterrupt:
        print("\nInterrumpido por el usuario.")
