from docx import Document
from bs4 import BeautifulSoup
import pyperclip

def debug_row(row):
    tr = row._tr
    print(f"Fila: {len(tr.tc_lst)} cel·les físiques (potser amb merges)\n")

    for i, tc in enumerate(tr.tc_lst, start=1):
        tcPr = tc.tcPr
        gridspan = tcPr.gridSpan.val if (tcPr is not None and tcPr.gridSpan is not None) else "1"
        vmerge = tcPr.vMerge.val if (tcPr is not None and tcPr.vMerge is not None) else "-"
        text = "\n".join(p.text for p in tc.p_lst).strip()
        print(f"  Cel·la {i}: gridSpan={gridspan}, vMerge={vmerge}, text='{text[:80]}'")

def html_fragment_to_lines(html_fragment: str) -> list[str]:
    # Parse HTML i traure text amb salts
    soup = BeautifulSoup(html_fragment, "lxml")
    text = soup.get_text(separator="\n")
    # Neteja línies buides
    lines = [ln.strip() for ln in text.splitlines() if ln.strip()]
    return lines

def insert_lines_in_middle_column(docx_path: str, table_index: int = 0, col_index: int = 1, html: str | None = None):
    """
    col_index=1 -> columna central (les columnes van 0,1,2)
    """
    if html is None:
        # Intenta llegir del porta-retalls
        html = pyperclip.paste()
        if not html or not html.strip():
            raise ValueError("No s'ha trobat HTML al porta-retalls. Passa 'html=' o copia el fragment i torna a provar.")

    lines = html_fragment_to_lines(html)

    doc = Document(docx_path)
    if len(doc.tables) == 0:
        raise RuntimeError("El document no té taules. Crea una taula de 3 columnes abans.")

    tbl = doc.tables[table_index]

    for row in tbl.rows:
        print ("--------------")
        debug_row(row)
        
        
        
        print ("--------------")




if __name__ == "__main__":
    # Exemple d'ús: obri un DOCX existent amb una taula de 3 columnes
    # 1) Copia el fragment d'HTML al porta-retalls i executa:
    #insert_lines_in_middle_column(docx_path="2.C.1 - 01 - T. Cures Auxiliars d'Infermeria (LOGSE).docx", table_index=0, col_index=1)
    # o 2) Passa l’HTML directament:
    insert_lines_in_middle_column("2.C.1 - 01 - T. Cures Auxiliars d'Infermeria (LOGSE).docx", html="<ul><li>Línia 1</li><li>Línia 2</li></ul>")
