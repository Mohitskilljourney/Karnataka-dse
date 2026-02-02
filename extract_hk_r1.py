"""
Extraction script for kh+dse_hk+r1.pdf (Round 1 - HK/Hyderabad-Karnataka categories)
"""

import pdfplumber
from extract_base import parse_header_intelligent, save_to_excel

# Category list for HK (Hyderabad-Karnataka) PDFs - uses "H" suffix
CATEGORIES = [
    "1H", "1KH", "1RH", "2AH", "2AKH", "2ARH", "2BH", "2BKH", "2BRH",
    "3AH", "3AKH", "3ARH", "3BH", "3BKH", "3BRH", "GMH", "GMKH", "GMRH",
    "SCH", "SCKH", "SCRH", "STH", "STKH", "STRH"
]

PDF_FILE = "kh+dse_hk+r1.pdf"
OUTPUT_FILE = "kh+dse_hk+r1.xlsx"


def extract_data():
    """Extract data from kh+dse_hk+r1.pdf"""
    print(f"Processing: {PDF_FILE}")
    
    sr_no = 1
    current_code, current_name, current_addr, current_city = "NULL", "NULL", "NULL", "NULL"
    all_data = []
    
    with pdfplumber.open(PDF_FILE) as pdf:
        total_pages = len(pdf.pages)
        print(f"Total pages: {total_pages}")
        
        for p_idx in range(total_pages):
            page = pdf.pages[p_idx]
            page_no = p_idx + 1
            
            # Extract text for headers
            text = page.extract_text()
            if not text:
                continue
            
            text_lines = text.split('\n')
            college_headers = [line for line in text_lines if line.strip().startswith("College:")]
            
            # Extract tables
            tables = page.extract_tables()
            
            if not tables:
                # Update context if header found but no table
                if college_headers:
                    current_code, current_name, current_addr, current_city = parse_header_intelligent(college_headers[-1])
                continue
            
            for i, table in enumerate(tables):
                # Update context if a new header precedes this table
                if i < len(college_headers):
                    current_code, current_name, current_addr, current_city = parse_header_intelligent(college_headers[i])
                
                for row in table:
                    # Skip empty rows or header rows
                    if not row or row[0] == "Course Name" or not row[0]:
                        continue
                    
                    course_name = row[0].replace('\n', ' ').strip()
                    
                    # Skip if this looks like a header continuation
                    if "Course Name" in course_name or len(course_name) < 3:
                        continue
                    
                    # Safety check for column count
                    if len(row) < len(CATEGORIES) + 1:
                        print(f"Warning: Row on page {page_no} has only {len(row)} columns, expected {len(CATEGORIES) + 1}")
                        continue
                    
                    # Extract ranks for each category
                    for j, cat_name in enumerate(CATEGORIES):
                        rank_val = row[j + 1]  # +1 because first column is course name
                        
                        if rank_val == "--" or not rank_val or rank_val is None:
                            rank_val = "NULL"
                        else:
                            rank_val = str(rank_val).replace('\n', '').strip()
                        
                        all_data.append({
                            "Sr.No": sr_no,
                            "Page No": page_no,
                            "College Code": current_code,
                            "College_Name": current_name,
                            "Course Name": course_name,
                            "Category": cat_name,
                            "Rank": rank_val,
                            "College_Address": current_addr
                        })
                        sr_no += 1
            
            # Update context if there's a header at the bottom for next page
            if len(college_headers) > len(tables):
                current_code, current_name, current_addr, current_city = parse_header_intelligent(college_headers[-1])
            
            # Progress indicator
            if page_no % 10 == 0:
                print(f"  Progress: Page {page_no}/{total_pages}")
    
    print(f"Total records extracted: {len(all_data)}")
    
    # Save to Excel
    columns = ["Sr.No", "Page No", "College Code", "College_Name", "Course Name", "Category", "Rank", "College_Address"]
    save_to_excel(all_data, OUTPUT_FILE, columns)


if __name__ == "__main__":
    extract_data()
