from docx import Document
from bs4 import BeautifulSoup
import pyperclip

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
    if len(tbl.columns) < col_index + 1:
        raise RuntimeError(f"La taula no té suficients columnes. Es necessita almenys {col_index+1} columnes.")

    # Per cada línia: afegim fila i escrivim a la columna central
    for ln in lines:
        row = tbl.add_row()
        row.cells[col_index].text = ln

    doc.save(docx_path)
    print(f"Fet! S'han afegit {len(lines)} files a '{docx_path}'.")

if __name__ == "__main__":
    # Exemple d'ús: obri un DOCX existent amb una taula de 3 columnes
    # 1) Copia el fragment d'HTML al porta-retalls i executa:
    insert_lines_in_middle_column(docx_path="exemple.docx", table_index=0, col_index=1)
    # o 2) Passa l’HTML directament:
    # insert_lines_in_middle_column("exemple.docx", html="<ul><li>Línia 1</li><li>Línia 2</li></ul>")
