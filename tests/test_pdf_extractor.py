
from pathlib import Path
from services.pdf_extractor import extract_pdf

SAMPLE_DIR = Path("data/samples")

pdf_files = list(SAMPLE_DIR.glob("*.pdf"))

if not pdf_files:
    print("No PDF files found in data/samples/")
else:
    for pdf_path in pdf_files:
        print("\n" + "=" * 50)
        print(f"TESTING: {pdf_path.name}")
        print("=" * 50)

        try:
            result = extract_pdf(str(pdf_path))

            print("Filename:", result["filename"])
            print("Total pages:", result["total_pages"])

            for page in result["pages"]:
                print(f"\n--- PAGE {page['page_number']} ---")
                print(page["text"][:500])

            print("\nExtraction successful!")

        except Exception as error:
            print("Extraction failed:", error)
