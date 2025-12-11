import requests
import pandas as pd
import re
from docx import Document
from docx.shared import Pt, RGBColor


def fetch_dois_from_orcid(orcid_id):
    """Fetch unique DOIs from ORCID API"""
    url = f"https://pub.orcid.org/v3.0/{orcid_id}/works"
    headers = {"Accept": "application/json"}
    response = requests.get(url, headers=headers)
    dois = set()
    if response.status_code == 200:
        data = response.json()
        for work in data.get("group", []):
            for work_summary in work.get("work-summary", []):
                doi = work_summary.get("external-ids", {}).get("external-id", [])
                for ext_id in doi:
                    if ext_id.get("external-id-type") == "doi":
                        dois.add(ext_id.get("external-id-value"))
    return list(dois)


def fetch_metadata_from_crossref(doi):
    """Fetch metadata using CrossRef API"""
    url = f"https://api.crossref.org/works/{doi}"
    response = requests.get(url)

    metadata = {
        "DOI": doi, "Title": "N/A", "Main Author": "N/A", "Co-Authors": "N/A",
        "Month of Publication": "N/A", "Year of Publication": "N/A",
        "Volume No.": "N/A", "Page No.": "N/A", "Name of Journal": "N/A",
        "Journal Title": "N/A", "Publisher": "N/A", "Citation Count": "N/A"
    }

    if response.status_code == 200:
        data = response.json().get("message", {})

        # Clean title from HTML tags
        raw_title = data.get("title", ["N/A"])
        clean_title = re.sub(r'<[^>]+>', '', raw_title[0]) if raw_title else "N/A"
        metadata["Title"] = clean_title

        authors = data.get("author", [])
        if authors:
            metadata["Main Author"] = f"{authors[0].get('given', '')} {authors[0].get('family', '')}".strip()
            metadata["Co-Authors"] = ", ".join(
                [f"{a.get('given', '')} {a.get('family', '')}".strip() for a in authors[1:]]
            ) if len(authors) > 1 else "N/A"

        pub_date = (data.get("published-print") or data.get("published-online") or data.get("issued", {})).get("date-parts", [[]])
        if pub_date and pub_date[0]:
            metadata["Year of Publication"] = str(pub_date[0][0])
            if len(pub_date[0]) > 1:
                metadata["Month of Publication"] = str(pub_date[0][1])

        journal_title = data.get("container-title", ["N/A"])
        clean_journal_title = re.sub(r'<[^>]+>', '', journal_title[0]) if journal_title else "N/A"
        metadata["Journal Title"] = clean_journal_title

        short_journal_title = data.get("short-container-title", ["N/A"])
        metadata["Name of Journal"] = short_journal_title[0] if short_journal_title else "N/A"

        metadata["Publisher"] = data.get("publisher", "N/A")
        metadata["Volume No."] = data.get("volume", "N/A")
        metadata["Page No."] = data.get("page", "N/A")

        citation_count = fetch_citation_count_from_openalex(doi)
        metadata["Citation Count"] = citation_count

    return metadata


def fetch_citation_count_from_openalex(doi):
    """Fetch citation count using OpenAlex API"""
    url = f"https://api.openalex.org/works/https://doi.org/{doi}"
    params = {"mailto": "your_email@example.com"}
    response = requests.get(url, params=params)
    if response.status_code == 200:
        data = response.json()
        return data.get("cited_by_count", "N/A")
    return "N/A"


def highlight_name(paragraph, full_text, name_to_highlight):
    """Highlight specified name in paragraph as bold and blue"""
    if name_to_highlight.lower() not in full_text.lower():
        paragraph.add_run(full_text)  # no highlight needed
        return

    words = full_text.split(", ")
    for i, word in enumerate(words):
        run = paragraph.add_run()
        if name_to_highlight.lower() in word.lower():
            run.text = word
            run.font.bold = True
            run.font.color.rgb = RGBColor(0, 102, 204)  # Blue
        else:
            run.text = word
        if i < len(words) - 1:
            run.add_text(", ")


from docx import Document
from docx.shared import Pt, Inches
from docx.enum.table import WD_ALIGN_VERTICAL
from docx.enum.text import WD_ALIGN_PARAGRAPH

def save_to_word(data, highlight_name_str, filename="doi_metadata.docx"):
    """Save publication metadata to Word with precise formatting"""
    document = Document()
    document.add_heading("Publication List", level=1)

    table = document.add_table(rows=1, cols=2)
    table.style = 'Table Grid'

    # Set exact column widths
    #table.columns[0].width = Inches(1.681102)  # Sr. No.
    table.columns[1].width = Inches(5.484252)  # Remaining space for publication info

    # Header row setup
    hdr_cells = table.rows[0].cells
    hdr_cells[0].text = "Sr. No."
    hdr_cells[1].text = "Publication"

    for cell in hdr_cells:
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        for paragraph in cell.paragraphs:
            paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
            for run in paragraph.runs:
                run.font.bold = True
                run.font.size = Pt(11)

    for idx, entry in enumerate(data, start=1):
        if entry["Title"] == "N/A":
            continue

        authors = entry["Main Author"]
        if entry["Co-Authors"] != "N/A":
            authors += ", " + entry["Co-Authors"]

        volume_year_page = ""
        if entry["Volume No."] != "N/A":
            volume_year_page += f"{entry['Volume No.']} "
        if entry["Year of Publication"] != "N/A":
            volume_year_page += f"({entry['Year of Publication']}) "
        if entry["Page No."] != "N/A":
            volume_year_page += f"{entry['Page No.']}"

        row_cells = table.add_row().cells

        # Sr. No. cell formatting
        row_cells[0].text = f"{idx}"
        row_cells[0].vertical_alignment = WD_ALIGN_VERTICAL.TOP
        for p in row_cells[0].paragraphs:
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            for run in p.runs:
                run.font.size = Pt(10.5)

        # Publication cell
        para = row_cells[1].paragraphs[0]
        para.add_run(f"{entry['Title']}.\n")

        highlight_name(para, authors, highlight_name_str)

        para.add_run(f".\n{entry['Journal Title']} {volume_year_page.strip()}.")

        para.add_run(f"\n{entry['Publisher']}.\nhttps://doi.org/{entry['DOI']}")
        for run in para.runs:
            run.font.size = Pt(10.5)

        row_cells[1].vertical_alignment = WD_ALIGN_VERTICAL.TOP

    document.save(filename)
    print(f"Formatted Word document saved to {filename}")


def main():
    is_author = input("Are you the author of this script? (yes/no): ").strip().lower()

    if is_author == "yes":
        orcid_id = "XXXX-XXXX-XXXX-XXXX"
        name_to_highlight = "YOUR NAME"
    else:
        orcid_id = input("Enter ORCID ID: ").strip()
        name_to_highlight = input("Enter your full name to highlight in the Word file: ").strip()

    dois = fetch_dois_from_orcid(orcid_id)
    print(f"Fetched {len(dois)} unique DOIs")

    data = []
    total_dois = len(dois)

    for i, doi in enumerate(dois, start=1):
        progress = (i / total_dois) * 100
        print(f"Processing DOI {i} of {total_dois} ({progress:.2f}%)...")
        metadata = fetch_metadata_from_crossref(doi)
        data.append(metadata)

    data.sort(key=lambda x: (
        int(x["Year of Publication"]) if x["Year of Publication"] != "N/A" else 0,
        int(x["Month of Publication"]) if x["Month of Publication"] != "N/A" else 0
    ), reverse=True)

    df = pd.DataFrame(data)
    df.index += 1
    df.insert(0, "Sr.No", df.index)

    total_publications = len(df)
    total_citations = df["Citation Count"].replace("N/A", 0).astype(int).sum()
    total_row = [""] * len(df.columns)
    total_row[0] = "Total"
    total_row[-1] = total_citations
    total_row[-2] = total_publications
    df.loc["Total"] = total_row

    df.to_excel("doi_metadata.xlsx", index=False)
    print("Metadata saved to doi_metadata.xlsx")

    save_to_word(data, name_to_highlight)


if __name__ == "__main__":
    main()
