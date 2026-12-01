#!/usr/bin/env python3
"""
Word counter for exam submission.
Counts words excluding tables, diagrams, references, and declaration sections.
Usage: python3 count_words.py project_deliverables/Exam_Submission.docx
"""

import sys
import re
from docx import Document

# Section headings that mark excluded content
EXCLUDED_SECTIONS = {
    'references',
    'reference',
    'bibliography',
    'declaration',
    'integrity declaration',
    'version history',
}

# Patterns that indicate table/diagram content to exclude
TABLE_PATTERNS = [
    r'^\|.*\|$',  # Markdown table rows
    r'^\s*[\+\-]\s',  # List items that are table-like
]

def is_table_row(text):
    """Check if text appears to be a table row."""
    # Count pipe separators
    if text.count('|') >= 2:
        return True
    # Check for markdown table header separator
    if re.match(r'^\s*\|?\s*[-:]+\s*\|', text):
        return True
    return False

def count_words_in_docx(path):
    doc = Document(path)
    
    total_words = 0
    excluded_words = 0
    in_excluded_section = False
    current_section = ""
    
    for para in doc.paragraphs:
        text = para.text.strip()
        if not text:
            continue
        
        # Check for section headings
        text_lower = text.lower()
        if any(text_lower.startswith(excl) for excl in EXCLUDED_SECTIONS):
            in_excluded_section = True
            current_section = text
        elif text_lower.startswith(('task ', 'a.', 'b.', 'c.', 'd.', 'e.', 'f.', 'g.')):
            # Main task sections are included
            in_excluded_section = False
            current_section = ""
        
        # Skip table-like content
        if is_table_row(text):
            in_excluded_section = True
        
        # Count words
        words = len(text.split())
        if in_excluded_section:
            excluded_words += words
        else:
            total_words += words
    
    # Also check tables explicitly
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                cell_text = cell.text.strip()
                if cell_text:
                    words = len(cell_text.split())
                    excluded_words += words
    
    return total_words, excluded_words, total_words + excluded_words

if __name__ == '__main__':
    if len(sys.argv) != 2:
        print("Usage: python3 count_words.py <docx_file>")
        sys.exit(1)
    
    included, excluded, total = count_words_in_docx(sys.argv[1])
    print(f"Included words (body text): {included}")
    print(f"Excluded words (tables, refs, declaration): {excluded}")
    print(f"Total words: {total}")
    print(f"Within 3000 limit: {'YES' if included <= 3000 else 'NO'}")