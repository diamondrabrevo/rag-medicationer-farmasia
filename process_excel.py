#!/usr/bin/env python3
"""Process an Excel file of medications through the NER pipeline API."""

import json
import sys
import time
import urllib.request
import urllib.error

import openpyxl


API_URL = "http://localhost:8040/api/v1/extract"
BATCH_SIZE = 5  # Send 5 texts per request to avoid timeouts with LLM


def read_excel(filepath: str) -> list[dict]:
    """Read medication names from the Excel file."""
    wb = openpyxl.load_workbook(filepath)
    ws = wb.active

    rows = []
    for row in ws.iter_rows(min_row=2, values_only=True):  # skip header
        code = row[0]
        libelle = row[1]
        if libelle and str(libelle).strip():
            rows.append({
                "code": code,
                "libelle": str(libelle).strip(),
            })
    return rows


def extract_entities(texts: list[str]) -> dict:
    """Call the NER extract API with a list of texts."""
    payload = json.dumps({"texts": texts}).encode("utf-8")
    req = urllib.request.Request(
        API_URL,
        data=payload,
        headers={"Content-Type": "application/json"},
        method="POST",
    )
    with urllib.request.urlopen(req, timeout=120) as resp:
        return json.loads(resp.read().decode("utf-8"))


def main():
    if len(sys.argv) < 2:
        print("Usage: python3 process_excel.py <excel_file> [output_file]")
        sys.exit(1)

    excel_path = sys.argv[1]
    output_path = sys.argv[2] if len(sys.argv) > 2 else "ner_results.json"

    print(f"Reading Excel file: {excel_path}")
    medications = read_excel(excel_path)
    print(f"Found {len(medications)} medications")

    all_results = []
    total = len(medications)
    start_time = time.time()

    for i in range(0, total, BATCH_SIZE):
        batch = medications[i : i + BATCH_SIZE]
        texts = [m["libelle"] for m in batch]
        batch_num = i // BATCH_SIZE + 1
        total_batches = (total + BATCH_SIZE - 1) // BATCH_SIZE
        print(f"Processing batch {batch_num}/{total_batches} ({len(texts)} items)...")

        try:
            response = extract_entities(texts)
            for med, result in zip(batch, response["results"]):
                result["code"] = med["code"]
                all_results.append(result)
            print(f"  -> Done (API time: {response['processing_time']:.2f}s)")
        except Exception as e:
            print(f"  -> ERROR: {e}")
            for med in batch:
                all_results.append({
                    "code": med["code"],
                    "original_text": med["libelle"],
                    "error": str(e),
                })

    elapsed = time.time() - start_time
    print(f"\nCompleted in {elapsed:.1f}s")
    print(f"Processed: {len(all_results)}/{total}")

    with open(output_path, "w", encoding="utf-8") as f:
        json.dump(all_results, f, ensure_ascii=False, indent=2)
    print(f"Results saved to: {output_path}")


if __name__ == "__main__":
    main()
