"""
Simple script to locate:
1. RPs in the Word document → Which page in the Word document
2. Paragraphs in the PDF → Which page in the PDF

NO MAPPING between them - just separate location tracking.
"""

import json
import re
from pathlib import Path
import pandas as pd
from docx import Document
from docx.table import Table
from docx.text.paragraph import Paragraph
from docx.oxml.text.paragraph import CT_P
from docx.oxml.table import CT_Tbl


def load_mineru_content(json_path: Path):
    """Load MinerU content list."""
    with open(json_path, "r", encoding="utf-8") as f:
        data = json.load(f)
    
    if isinstance(data, dict):
        for key in ["content_list", "contents", "items", "blocks"]:
            if key in data and isinstance(data[key], list):
                return data[key]
    elif isinstance(data, list):
        return data
    
    raise ValueError("Could not find content list in JSON")


def extract_pdf_paragraphs(json_path: Path):
    """
    Extract all paragraphs from PDF with their exact locations.
    Returns: DataFrame with page, paragraph_number_on_page, text, bbox
    """
    content_list = load_mineru_content(json_path)
    
    paragraphs = []
    page_counters = {}  # Track paragraph count per page
    
    for block_idx, block in enumerate(content_list):
        # Get page number (MinerU uses page_idx, 0-based)
        page = block.get('page_idx')
        if page is not None:
            page = int(page) + 1  # Convert to 1-based
        else:
            continue
        
        # Get text
        text = block.get('text', '').strip()
        if not text or len(text) < 20:  # Skip very short text
            continue
        
        # Get block type
        block_type = block.get('type', 'unknown')
        
        # Only process text blocks (skip images, tables, etc.)
        if block_type not in ['text', 'title', 'plain_text']:
            continue
        
        # Track paragraph number on this page
        if page not in page_counters:
            page_counters[page] = 0
        page_counters[page] += 1
        
        # Get bounding box for position info
        bbox = block.get('bbox', None)
        
        paragraphs.append({
            'pdf_page': page,
            'paragraph_on_page': page_counters[page],
            'block_index': block_idx,
            'text_preview': text[:150] + '...' if len(text) > 150 else text,
            'full_text': text,
            'text_length': len(text),
            'bbox': str(bbox) if bbox else None,
            'block_type': block_type
        })
    
    return pd.DataFrame(paragraphs)


def find_page_for_element(doc, element_index):
    """
    Estimate page number for a document element.
    Note: Word doesn't expose page numbers directly via python-docx,
    so this is an approximation based on element position.
    """
    # Rough estimate: assume ~40 elements per page
    estimated_page = (element_index // 40) + 1
    return estimated_page


def extract_rp_from_docx(docx_path: Path):
    """
    Extract RP references from Word document with their locations.
    Tracks which page in the Word document each RP appears on.
    """
    doc = Document(docx_path)
    
    rp_entries = []
    element_counter = 0
    
    for element in doc.element.body:
        element_counter += 1
        
        # Process tables
        if element.tag.endswith('tbl'):
            table = Table(element, doc)
            
            for row_idx, row in enumerate(table.rows):
                for col_idx, cell in enumerate(row.cells):
                    text = cell.text.strip()
                    
                    if not text or 'RP' not in text.upper():
                        continue
                    
                    # Find all RP references in this cell
                    rp_pattern = r'\*?RP[-\s]?(\d+):'
                    
                    matches = list(re.finditer(rp_pattern, text, re.IGNORECASE))
                    
                    for match in matches:
                        rp_num = match.group(1)
                        rp_id = f"RP{rp_num}"
                        
                        # Estimate page number
                        estimated_page = find_page_for_element(doc, element_counter)
                        
                        # Extract a preview of the RP text
                        start = match.end()
                        preview_end = min(start + 200, len(text))
                        rp_text_preview = text[start:preview_end].strip()
                        
                        rp_entries.append({
                            'rp_id': rp_id,
                            'rp_number': int(rp_num),
                            'document_page_estimate': estimated_page,
                            'table_row': row_idx,
                            'table_col': col_idx,
                            'location_description': f"Table Row {row_idx}, Col {col_idx}",
                            'text_preview': rp_text_preview,
                            'element_index': element_counter
                        })
        
        # Process paragraphs (in case RPs are outside tables)
        elif element.tag.endswith('p'):
            para = Paragraph(element, doc)
            text = para.text.strip()
            
            if text and 'RP' in text.upper():
                rp_pattern = r'\*?RP[-\s]?(\d+):'
                matches = list(re.finditer(rp_pattern, text, re.IGNORECASE))
                
                for match in matches:
                    rp_num = match.group(1)
                    rp_id = f"RP{rp_num}"
                    
                    estimated_page = find_page_for_element(doc, element_counter)
                    
                    start = match.end()
                    preview_end = min(start + 200, len(text))
                    rp_text_preview = text[start:preview_end].strip()
                    
                    rp_entries.append({
                        'rp_id': rp_id,
                        'rp_number': int(rp_num),
                        'document_page_estimate': estimated_page,
                        'table_row': None,
                        'table_col': None,
                        'location_description': f"Paragraph (element {element_counter})",
                        'text_preview': rp_text_preview,
                        'element_index': element_counter
                    })
    
    # Create DataFrame and remove duplicates
    df = pd.DataFrame(rp_entries)
    if len(df) > 0:
        # Keep first occurrence of each RP
        df = df.drop_duplicates(subset=['rp_id'], keep='first')
        df = df.sort_values('rp_number').reset_index(drop=True)
    
    return df


def main():
    print("=" * 80)
    print("RP LOCATIONS IN DOCUMENT & PARAGRAPH LOCATIONS IN PDF")
    print("=" * 80)
    
    # File paths
    pdf_json = Path("mineru_out/US-6977060-B1-20051220/auto/US-6977060-B1-20051220_content_list.json")
    docx_file = Path("US-6977060-B1_Image_report_2_4_5.docx")
    
    # Check files exist
    if not pdf_json.exists():
        print(f"\n❌ ERROR: Cannot find PDF JSON at {pdf_json}")
        return
    if not docx_file.exists():
        print(f"\n❌ ERROR: Cannot find Word document at {docx_file}")
        return
    
    # ========================================================================
    # PART 1: LOCATE PARAGRAPHS IN PDF
    # ========================================================================
    print("\n" + "=" * 80)
    print("PART 1: PARAGRAPH LOCATIONS IN PDF")
    print("=" * 80)
    
    print("\nExtracting paragraphs from PDF (using MinerU output)...")
    pdf_df = extract_pdf_paragraphs(pdf_json)
    
    print(f"\n✓ Found {len(pdf_df)} paragraphs in PDF")
    
    print(f"\n📄 Paragraph Distribution by PDF Page:")
    print("-" * 80)
    page_counts = pdf_df['pdf_page'].value_counts().sort_index()
    for page, count in page_counts.items():
        print(f"   PDF Page {page:2d}: {count:3d} paragraphs")
    
    print(f"\n📝 Sample paragraphs from PDF:")
    print("-" * 80)
    for idx, row in pdf_df.head(5).iterrows():
        print(f"   Page {row['pdf_page']}, Para {row['paragraph_on_page']}: {row['text_preview']}")
    
    # ========================================================================
    # PART 2: LOCATE RPs IN WORD DOCUMENT
    # ========================================================================
    print("\n" + "=" * 80)
    print("PART 2: RP LOCATIONS IN WORD DOCUMENT")
    print("=" * 80)
    
    print("\nExtracting RP references from Word document...")
    rp_df = extract_rp_from_docx(docx_file)
    
    print(f"\n✓ Found {len(rp_df)} unique RP references in Word document")
    
    if len(rp_df) > 0:
        print(f"\n📋 RP Reference Locations in Document:")
        print("-" * 80)
        for _, row in rp_df.sort_values('rp_number').iterrows():
            print(f"   {row['rp_id']:6s} → Document Page ~{row['document_page_estimate']:2d}, "
                  f"{row['location_description']}")
            print(f"            Preview: {row['text_preview'][:80]}...")
    
    # ========================================================================
    # SAVE OUTPUTS
    # ========================================================================
    print("\n" + "=" * 80)
    print("SAVING RESULTS")
    print("=" * 80)
    
    output_excel = Path("locations_output.xlsx")
    
    with pd.ExcelWriter(output_excel, engine='openpyxl') as writer:
        # Sheet 1: PDF Paragraphs with locations
        pdf_output = pdf_df[['pdf_page', 'paragraph_on_page', 'text_preview', 'text_length', 'bbox', 'block_type']].copy()
        pdf_output.to_excel(writer, sheet_name='PDF_Paragraphs', index=False)
        
        # Sheet 2: RP references with document locations
        if len(rp_df) > 0:
            rp_output = rp_df[['rp_id', 'document_page_estimate', 'location_description', 'text_preview']].copy()
            rp_output.columns = ['RP Reference', 'Document Page (est)', 'Location', 'Text Preview']
            rp_output.to_excel(writer, sheet_name='RP_Locations', index=False)
        
        # Sheet 3: Summary statistics
        summary_data = {
            'Category': [
                'PDF Total Paragraphs',
                'PDF Pages with Content',
                'PDF Min Page',
                'PDF Max Page',
                '',
                'Document Total RPs',
                'Document Pages with RPs'
            ],
            'Count': [
                len(pdf_df),
                pdf_df['pdf_page'].nunique(),
                pdf_df['pdf_page'].min() if len(pdf_df) > 0 else 0,
                pdf_df['pdf_page'].max() if len(pdf_df) > 0 else 0,
                '',
                len(rp_df),
                rp_df['document_page_estimate'].nunique() if len(rp_df) > 0 else 0
            ]
        }
        pd.DataFrame(summary_data).to_excel(writer, sheet_name='Summary', index=False)
        
        # Sheet 4: Full PDF text (for reference)
        pdf_full = pdf_df[['pdf_page', 'paragraph_on_page', 'full_text', 'bbox']].copy()
        pdf_full.to_excel(writer, sheet_name='PDF_Full_Text', index=False)
    
    print(f"\n✓ Saved complete results to: {output_excel.resolve()}")
    
    # Save separate CSVs
    pdf_csv = Path("pdf_paragraph_locations.csv")
    pdf_df[['pdf_page', 'paragraph_on_page', 'text_preview', 'text_length', 'bbox']].to_csv(pdf_csv, index=False)
    print(f"✓ Saved PDF paragraphs to: {pdf_csv.resolve()}")
    
    if len(rp_df) > 0:
        rp_csv = Path("rp_document_locations.csv")
        rp_df[['rp_id', 'document_page_estimate', 'location_description', 'text_preview']].to_csv(rp_csv, index=False)
        print(f"✓ Saved RP locations to: {rp_csv.resolve()}")
    
    print("\n" + "=" * 80)
    print("✓ COMPLETE!")
    print("=" * 80)
    print("\nOutput files contain:")
    print("  📄 PDF_Paragraphs: All paragraphs in PDF with page numbers")
    print("  📋 RP_Locations: All RP references in Word doc with page numbers")
    print("  📊 Summary: Statistics for both files")
    print("  📝 PDF_Full_Text: Complete text of all PDF paragraphs")
    print("\nNote: Document page numbers are estimates (Word doesn't expose exact pages)")


if __name__ == "__main__":
    main()