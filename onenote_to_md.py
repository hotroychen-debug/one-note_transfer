"""
onenote_to_md.py
----------------
Export OneNote notebooks / sections / pages to Markdown files.

Usage:
    python onenote_to_md.py <notebook|section|page name> <output path>
    python onenote_to_md.py "My Notebook" ./output
    python onenote_to_md.py "My Notebook" ./output --section "Section Name"

NOTE: Requires Windows with Microsoft OneNote installed (uses COM automation).
      Install dependencies first:
          pip install pywin32 beautifulsoup4 lxml markdownify
"""

import sys
import re
import html
from pathlib import Path

import win32com.client  # pywin32
from bs4 import BeautifulSoup
from markdownify import markdownify as md


def normalize_whitespace(text: str) -> str:
    """Collapse multiple whitespace characters and trim."""
    return re.sub(r"\s+", " ", text).strip()


def onenote_html_to_md(html_str: str) -> str:
    """
    Convert OneNote-exported HTML to Markdown.
    OneNote HTML often contains:
        - <div> wrappers with style attributes
        - <span> tags for font formatting
        - non-breaking spaces (&nbsp;)
    We clean it up before handing it to markdownify.
    """
    soup = BeautifulSoup(html_str, "lxml")

    # Remove OneNote-specific cruft that does not affect meaning
    for tag in soup(["script", "style", "meta", "link"]):
        tag.decompose()

    # Replace &nbsp; with normal space
    for text_node in soup.find_all(string=True):
        if isinstance(text_node, str):
            text_node.replace_with(text_node.replace("\u00a0", " "))

    # Optional: flatten unnecessary <div>/<span> wrappers while keeping text
    for wrapper in soup.find_all(["div", "span"]):
        if not wrapper.attrs:
            wrapper.unwrap()  # remove the tag, keep its children
        else:
            if wrapper.name == "span" and not wrapper.find():
                wrapper.replace_with(wrapper.get_text())  # fixed: was get _text()

    cleaned_html = str(soup)

    # Convert to Markdown (ATX headings, fenced code blocks, etc.)
    markdown = md(
        cleaned_html,
        heading_style="ATX",
        bullets="-",
        code_lang="",
        strip=["script", "style"],
    )

    # Tidy up extra blank lines that markdownify sometimes leaves
    markdown = re.sub(r"\n{3,}", "\n\n", markdown).strip()
    return markdown


def export_onenote_object(obj, export_format=1) -> str:
    """
    Export a OneNote object (Page, Section, or Notebook) to HTML.
    export_format: 1 = HTML, 2 = MHT, 3 = OneNote 2007 XML, 4 = PDF
    """
    return obj.Export("", export_format)


def process_page(page, out_file: Path):
    """Export a single OneNote page to Markdown and write it."""
    html_content = export_onenote_object(page, export_format=1)
    markdown = onenote_html_to_md(html_content)
    out_file.write_text(markdown, encoding="utf-8")
    print(f"✅  Page '{page.Name}' → {out_file}")


def process_section(section, base_dir: Path):
    """Export all pages in a OneNote section."""
    section_dir = base_dir / section.Name
    section_dir.mkdir(parents=True, exist_ok=True)
    for page in section.Pages:
        safe_name = re.sub(r'[\\/*?:"<>|]', "_", page.Name)
        out_path = section_dir / f"{safe_name}.md"
        process_page(page, out_path)


def process_notebook(notebook, base_dir: Path):
    """Export all sections/pages in a OneNote notebook."""
    notebook_dir = base_dir / notebook.Name
    notebook_dir.mkdir(parents=True, exist_ok=True)
    for section in notebook.Sections:
        process_section(section, notebook_dir)


def get_onenote_hierarchy():
    """Return the OneNote Application COM object."""
    try:
        onenote = win32com.client.Dispatch("OneNote.Application")
    except Exception as e:
        sys.exit(
            "❌  Failed to start OneNote COM automation. "
            "Ensure OneNote is installed and you are running this script on Windows."
        )
    return onenote


def main():
    if len(sys.argv) < 3:
        print(__doc__)
        sys.exit(1)

    target_name = sys.argv[1]
    output_arg  = sys.argv[2]

    onenote = get_onenote_hierarchy()

    notebook_obj = None
    section_obj  = None
    page_obj     = None

    for nb in onenote.Notebooks:
        if nb.Name == target_name:
            notebook_obj = nb
            break

    if notebook_obj:
        if len(sys.argv) == 4 and sys.argv[3] == "--section":
            section_name = sys.argv[2]
            for sec in notebook_obj.Sections:
                if sec.Name == section_name:
                    section_obj = sec
                    break
            if not section_obj:
                sys.exit(f"❌  Section '{section_name}' not found in notebook '{target_name}'.")
            process_section(section_obj, Path(output_arg))
        else:
            process_notebook(notebook_obj, Path(output_arg))
        return

    for nb in onenote.Notebooks:
        for sec in nb.Sections:
            if sec.Name == target_name:
                section_obj = sec
                break
        if section_obj:
            break

    if section_obj:
        process_section(section_obj, Path(output_arg))
        return

    for nb in onenote.Notebooks:
        for sec in nb.Sections:
            for pg in sec.Pages:
                if pg.Name == target_name:
                    page_obj = pg
                    break
            if page_obj:
                break
        if page_obj:
            break

    if page_obj:
        out_path = Path(output_arg)
        out_path.parent.mkdir(parents=True, exist_ok=True)  # fixed: was Tr ue
        process_page(page_obj, out_path)
        return

    sys.exit(
        f"❌  Could not find a OneNote notebook, section, or page named '{target_name}'. "
        "Check the exact name spelling and case."
    )


if __name__ == "__main__":
    main()
