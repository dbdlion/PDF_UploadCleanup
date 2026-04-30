import fitz  # PyMuPDF
import os

input_folder = r"C:\Users\Danny\Desktop\Books\!!Book Library\Test"
output_folder = r"C:\Users\Danny\Desktop\Books\!!Book Library\No Links"

os.makedirs(output_folder, exist_ok=True)

removeLinks = ["oceanofpdf.com", "readrobe.com"]

pdf_files = [f for f in os.listdir(input_folder) if f.lower().endswith(".pdf")]

total = len(pdf_files)
processed = 0

for file in pdf_files:
    path = os.path.join(input_folder, file)
    doc = fitz.open(path)

    pages_to_delete = []

    for i, page in enumerate(doc):
        # 1. remove ONLY unwanted hyperlinks
        links = page.get_links()
        for link in links:
            uri = link.get("uri", "")
            if any(bad in uri.lower() for bad in removeLinks):
                page.delete_link(link)

        # 2. remove visible watermark text
        for bad in removeLinks:
            areas = page.search_for(bad)
            for area in areas:
                page.add_redact_annot(area, fill=(1, 1, 1))

        page.apply_redactions()

        # 3. check if page is blank AFTER cleanup
        text = page.get_text().strip()
        images = page.get_images()

        if not text and not images:
            pages_to_delete.append(i)

    # delete pages (reverse order so indexes don’t shift)
    for i in reversed(pages_to_delete):
        doc.delete_page(i)

    out_path = os.path.join(output_folder, file)
    doc.save(out_path)
    doc.close()

    processed += 1

    if processed % 5 == 0 or processed == total:
        print(f"Processed {processed} of {total} books")

print("Done")
