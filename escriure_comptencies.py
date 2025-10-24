from copy import deepcopy
from docx import Document
import csv
from typing import List, Tuple
import sys

# ───────── CONFIGURA ─────────
DOCX_PATH = "exemple.docx"      # el teu .docx
TABLE_INDEX = 0                 # taula a usar (0 = la primera)
TEMPLATE_ROW_INDEX = -1         # fila plantilla (p.ex. l’última, amb ___)
CSV_PATH = "competencies.csv"   # csv amb id,text (separador coma)
HAS_HEADER = True               # True si la primera línia és capçalera
# ─────────────────────────────

def read_csv_pairs(path: str, has_header=True) -> List[Tuple[str, str]]:
    rows = []
    with open(path, newline="", encoding="utf-8") as f:
        reader = csv.reader(f)
        if has_header:
            next(reader, None)
        for r in reader:
            if not r: 
                continue
            # admet dos formats: [id, text] o [id, es, ca] i agafa l'última columna com a text
            if len(r) >= 2:
                id_ = r[0].strip()
                text = r[-1].strip()   # si portes també castellà i valencià, usa l’última (p.ex. valencià)
                if id_ or text:
                    rows.append((id_, text))
    return rows

def clone_row(table, template_row_idx: int):
    tr = table.rows[template_row_idx]._tr
    new_tr = deepcopy(tr)
    table._tbl.append(new_tr)
    return table.rows[-1]

def clear_row_text(row):
    for c in row.cells:
        c.text = ""

def ensure_row_count_for_data(table, template_row_idx: int, desired: int, first_data_row_idx: int):
    """
    Ajusta el número de files de dades:
    - Si n’hi ha de més, elimina des del final fins quadrar.
    - Si n’hi ha de menys, clona la fila plantilla fins quadrar.
    """
    current_total = len(table.rows)
    current_data = current_total - first_data_row_idx
    diff = desired - current_data
    if diff > 0:
        # Afegir
        for _ in range(diff):
            clone_row(table, template_row_idx)
    elif diff < 0:
        # Llevar (des del final)
        for _ in range(-diff):
            table._tbl.remove(table._tbl.tr_lst[-1])

def fill_rows(table, data: List[Tuple[str, str]], first_data_row_idx: int):
    """
    Ompli cada fila de dades:
     - col 0 -> id
     - col 1 -> text (columna central visible; recorda: 0-based)
     - col 2 i 3 -> buides
    """
    for i, (cid, ctext) in enumerate(data):
        row = table.rows[first_data_row_idx + i]
        # buida primer
        clear_row_text(row)
        # escriu
        row.cells[0].text = cid or ""
        row.cells[1].text = ctext or ""   # cel·la central visible
        # la 3 i 4 les deixem buides per defecte (ja netejades)

def main(docx_path: str = None, csv_path: str = None):
    # --- valors per defecte ---
    docx_path = docx_path or DOCX_PATH
    csv_path = csv_path or CSV_PATH

    data = read_csv_pairs(csv_path, has_header=HAS_HEADER)
    doc = Document(docx_path)
    tbl = doc.tables[TABLE_INDEX]

    FIRST_DATA_ROW = 3  # ajusta segons la teua taula

    ensure_row_count_for_data(tbl, TEMPLATE_ROW_INDEX, desired=len(data), first_data_row_idx=FIRST_DATA_ROW)
    fill_rows(tbl, data, first_data_row_idx=FIRST_DATA_ROW)

    doc.save(docx_path)
    print(f"✅ Actualitzat: {docx_path} amb {len(data)} registres (origen: {csv_path}).")

if __name__ == "__main__":
    # Exemple d'ús:
    # python script.py document.docx dades.csv
    # Si no passes res, usarà els valors per defecte.
    args = sys.argv[1:]
    docx_arg = args[0] if len(args) >= 1 else None
    csv_arg = args[1] if len(args) >= 2 else None
    main(docx_arg, csv_arg)