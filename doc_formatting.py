from docx import Document
from docx.shared import RGBColor, Pt
from docx.enum.text import WD_UNDERLINE
import re

def replace_text_in_doc(doc_path, replacement_dict, output_path=None):
    """
    Replace text in a Word document while preserving formatting.
    
    Args:
        doc_path (str): Path to the input .docx file
        replacement_dict (dict): Dictionary with original text as keys and replacement text as values
        output_path (str, optional): Path for the output file. If None, overwrites the original.
    
    Returns:
        str: Path to the modified document
    """
    # Load the document
    doc = Document(doc_path)
    
    # Sort replacements by length (longest first) to avoid partial replacements
    sorted_replacements = sorted(replacement_dict.items(), key=lambda x: len(x[0]), reverse=True)
    
    # Replace text in paragraphs
    for paragraph in doc.paragraphs:
        replace_text_in_paragraph(paragraph, sorted_replacements)
    
    # Replace text in tables
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for paragraph in cell.paragraphs:
                    replace_text_in_paragraph(paragraph, sorted_replacements)
    
    # Replace text in headers and footers
    for section in doc.sections:
        # Headers
        for header in [section.header, section.first_page_header, section.even_page_header]:
            for paragraph in header.paragraphs:
                replace_text_in_paragraph(paragraph, sorted_replacements)
        
        # Footers
        for footer in [section.footer, section.first_page_footer, section.even_page_footer]:
            for paragraph in footer.paragraphs:
                replace_text_in_paragraph(paragraph, sorted_replacements)
    
    # Save the document
    if output_path is None:
        output_path = doc_path
    
    doc.save(output_path)
    return output_path

def replace_text_in_paragraph(paragraph, replacements):
    """
    Replace text in a paragraph while preserving run-level formatting.
    
    Args:
        paragraph: A docx paragraph object
        replacements (list): List of tuples (original, replacement)
    """
    # Get full text of paragraph
    full_text = paragraph.text
    
    # Check if any replacement is needed
    needs_replacement = False
    for original, _ in replacements:
        if original in full_text:
            needs_replacement = True
            break
    
    if not needs_replacement:
        return
    
    # Store all runs with their properties
    runs_data = []
    for run in paragraph.runs:
        runs_data.append({
            'text': run.text,
            'bold': run.bold,
            'italic': run.italic,
            'underline': run.underline,
            'font_name': run.font.name,
            'font_size': run.font.size,
            'font_color': run.font.color.rgb if run.font.color.rgb else None,
            'highlight': run.font.highlight_color,
            'strike': run.font.strike,
            'subscript': run.font.subscript,
            'superscript': run.font.superscript,
        })
    
    # Perform replacements on full text
    new_text = full_text
    for original, replacement in replacements:
        new_text = new_text.replace(original, replacement)
    
    # If text hasn't changed, return
    if new_text == full_text:
        return
    
    # Clear existing runs
    for run in paragraph.runs:
        run.text = ''
    
    # Reconstruct the paragraph with preserved formatting
    # Map character positions from old to new text
    char_index = 0
    for run_data in runs_data:
        if not run_data['text']:
            continue
        
        run_length = len(run_data['text'])
        
        # Calculate the corresponding text in new version
        # This is approximate - we try to maintain relative positions
        old_segment = full_text[char_index:char_index + run_length]
        
        # Find where this segment maps to in the new text
        if char_index < len(new_text):
            # Estimate the new segment length based on replacement ratios
            ratio = len(new_text) / len(full_text) if full_text else 1
            estimated_length = int(run_length * ratio)
            new_segment = new_text[char_index:char_index + estimated_length]
            
            # Adjust if we went over
            if char_index + estimated_length > len(new_text):
                new_segment = new_text[char_index:]
            
            # Create new run with preserved formatting
            if new_segment:
                new_run = paragraph.add_run(new_segment)
                apply_formatting(new_run, run_data)
            
            char_index += estimated_length
        
    # Handle any remaining text
    if char_index < len(new_text):
        remaining = new_text[char_index:]
        if remaining:
            new_run = paragraph.add_run(remaining)
            if runs_data:
                apply_formatting(new_run, runs_data[-1])

def apply_formatting(run, format_data):
    """Apply formatting from format_data dictionary to a run."""
    run.bold = format_data['bold']
    run.italic = format_data['italic']
    run.underline = format_data['underline']
    
    if format_data['font_name']:
        run.font.name = format_data['font_name']
    if format_data['font_size']:
        run.font.size = format_data['font_size']
    if format_data['font_color']:
        run.font.color.rgb = format_data['font_color']
    if format_data['highlight']:
        run.font.highlight_color = format_data['highlight']
    
    run.font.strike = format_data['strike']
    run.font.subscript = format_data['subscript']
    run.font.superscript = format_data['superscript']

# Example usage
if __name__ == "__main__":
    # Example 1: Basic replacement
    doc_path = "example.docx"
    replacements = {
        "machine learning": "Deep Learning",
        "AI": "Artificial Intelligence"
    }
    
    # Replace and save to new file
    output = replace_text_in_doc(doc_path, replacements, "example_modified.docx")
    print(f"Document saved to: {output}")
    
    # Example 2: Overwrite original file
    # replace_text_in_doc(doc_path, replacements)