import fitz  # PyMuPDF
import os

input_folder = r"C:\Users\Danny\Desktop\Books\!!Book Library"
output_folder = r"C:\Users\Danny\Desktop\Books\!!Book Library\No Links"

os.makedirs(output_folder, exist_ok=True)

targets = ["OceanofPDF.com", "ReadRobe.com"]

pdf_files = [f for f in os.listdir(input_folder) if f.lower().endswith(".pdf")]

total = len(pdf_files)
processed = 0

for file in pdf_files:
    path = os.path.join(input_folder, file)
    doc = fitz.open(path)

    for page in doc:
        # 1. remove clickable links
        links = page.get_links()
        for link in links:
            page.delete_link(link)

        # 2. remove visible text (redaction)
        for text in targets:
            areas = page.search_for(text)
            for area in areas:
                page.add_redact_annot(area, fill=(1, 1, 1))

        page.apply_redactions()

    out_path = os.path.join(output_folder, file)
    doc.save(out_path)
    doc.close()

    processed += 1

    # print every 5 books
    if processed % 5 == 0 or processed == total:
        print(f"Processed {processed} of {total} books")

print("Done")