from doc_formatting import replace_text_in_doc

# Define your replacements
replacements = {
    "machine learning": "Deep Learning",
    "Python": "Snake",
    "neural network": "deep neural network"
}

# Replace and save to new file
replace_text_in_doc("test.docx", replacements, "output.docx")