from docx import Document
from docx.shared import RGBColor, Pt
from docx.enum.text import WD_UNDERLINE
import json
import os
from openai import OpenAI

def docx_to_markdown(doc_path):
    """
    Convert a Word document to Markdown format.
    
    Args:
        doc_path (str): Path to the input .docx file
    
    Returns:
        str: Markdown representation of the document
    """
    doc = Document(doc_path)
    markdown_content = []
    
    for paragraph in doc.paragraphs:
        text = paragraph.text.strip()
        if not text:
            markdown_content.append("")
            continue
        
        # Check paragraph style for headings
        style = paragraph.style.name.lower()
        if 'heading 1' in style:
            markdown_content.append(f"# {text}")
        elif 'heading 2' in style:
            markdown_content.append(f"## {text}")
        elif 'heading 3' in style:
            markdown_content.append(f"### {text}")
        elif 'heading 4' in style:
            markdown_content.append(f"#### {text}")
        else:
            markdown_content.append(text)
    
    # Add tables
    for table in doc.tables:
        markdown_content.append("")
        for i, row in enumerate(table.rows):
            cells = [cell.text.strip() for cell in row.cells]
            markdown_content.append("| " + " | ".join(cells) + " |")
            if i == 0:  # Add separator after header row
                markdown_content.append("| " + " | ".join(["---"] * len(cells)) + " |")
        markdown_content.append("")
    
    return "\n".join(markdown_content)

def get_replacements_from_gpt(job_description, resume_markdown, api_key):
    """
    Call OpenAI API to get text replacements based on job description.
    
    Args:
        job_description (str): The job description text
        resume_markdown (str): The resume in markdown format
        api_key (str): OpenAI API key
    
    Returns:
        dict: Dictionary of replacements {original: replacement}
    """
    client = OpenAI(api_key=api_key)
    
    prompt = f"""You are a professional resume optimizer. Given a job description and a resume, suggest specific text replacements to better align the resume with the job requirements.

Job Description:
{job_description}

Resume Content:
{resume_markdown}

Analyze the resume and suggest replacements that:
1. Align terminology with the job description
2. Emphasize relevant skills mentioned in the job posting
3. Use keywords from the job description
4. Maintain professional tone and accuracy

Return ONLY a valid JSON object with replacements in this exact format:
{{
  "original phrase 1": "replacement phrase 1",
  "original phrase 2": "replacement phrase 2"
}}

Important: 
- Only suggest replacements for phrases that actually exist in the resume
- Keep replacements concise and professional
- Return valid JSON only, no additional text or explanation"""

    response = client.chat.completions.create(
        model="gpt-4",
        messages=[
            {"role": "system", "content": "You are a helpful assistant that returns only valid JSON."},
            {"role": "user", "content": prompt}
        ],
        temperature=0.7,
    )
    
    # Parse the JSON response
    response_text = response.choices[0].message.content.strip()
    
    # Remove markdown code blocks if present
    if response_text.startswith("```json"):
        response_text = response_text[7:]
    if response_text.startswith("```"):
        response_text = response_text[3:]
    if response_text.endswith("```"):
        response_text = response_text[:-3]
    
    response_text = response_text.strip()
    
    try:
        replacements = json.loads(response_text)
        return replacements
    except json.JSONDecodeError as e:
        print(f"Error parsing GPT response: {e}")
        print(f"Response was: {response_text}")
        return {}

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
    char_index = 0
    for run_data in runs_data:
        if not run_data['text']:
            continue
        
        run_length = len(run_data['text'])
        
        # Calculate the corresponding text in new version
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

def optimize_resume_with_gpt(input_docx, job_description, output_docx, api_key):
    """
    Main function that orchestrates the resume optimization process.
    
    Args:
        input_docx (str): Path to input resume .docx file
        job_description (str): The job description text
        output_docx (str): Path to output optimized resume .docx file
        api_key (str): OpenAI API key
    
    Returns:
        dict: The replacements that were made
    """
    print("Step 1: Reading input.docx...")
    
    print("Step 2: Converting to markdown...")
    resume_markdown = docx_to_markdown(input_docx)
    print(f"Markdown preview (first 500 chars):\n{resume_markdown[:500]}...\n")
    
    print("Step 3: Calling GPT API for replacements...")
    replacements = get_replacements_from_gpt(job_description, resume_markdown, api_key)
    print(f"GPT suggested {len(replacements)} replacements:")
    for orig, repl in replacements.items():
        print(f"  '{orig}' -> '{repl}'")
    print()
    
    if not replacements:
        print("No replacements suggested. Copying original file to output.")
        doc = Document(input_docx)
        doc.save(output_docx)
        return replacements
    
    print("Step 4: Applying replacements to document...")
    replace_text_in_doc(input_docx, replacements, output_docx)
    print(f"Optimized resume saved to: {output_docx}")
    
    return replacements

# Example usage
if __name__ == "__main__":
    # Set your OpenAI API key
    api_key = os.environ.get("OPENAI_API_KEY", "your-api-key-here")
    
    # Define inputs
    input_docx = "input.docx"
    output_docx = "output.docx"
    
    job_description = """
    Senior Machine Learning Engineer
    
    We are seeking an experienced ML engineer with expertise in:
    - Deep learning and neural networks
    - Python and TensorFlow/PyTorch
    - Cloud platforms (AWS, GCP)
    - MLOps and model deployment
    - Large-scale data processing
    
    The ideal candidate will have 5+ years of experience building and deploying
    production ML systems.
    """
    
    # Run the optimization
    replacements = optimize_resume_with_gpt(
        input_docx=input_docx,
        job_description=job_description,
        output_docx=output_docx,
        api_key=api_key
    )
    
    print("\n=== Process Complete ===")
    print(f"Total replacements made: {len(replacements)}")