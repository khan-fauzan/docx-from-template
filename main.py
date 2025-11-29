from docxtpl import DocxTemplate
from datetime import datetime

def generate_document(template_path, output_path, data):
    """
    Loads a Word template, renders it with the provided context data,
    and saves the generated file.
    """
    try:
        # 1. Load the template file
        doc = DocxTemplate(template_path)

        # 2. Render the document with the dynamic data (context)
        # The keys in this dictionary must match the {{ tags }} in your Word doc
        doc.render(data)

        # 3. Save the generated document
        doc.save(output_path)
        print(f"Success! Document saved to: {output_path}")

    except Exception as e:
        print(f"An error occurred: {e}")

# --- Main Execution ---
if __name__ == "__main__":
    
    # Define file paths
    template_file = "template.docx"
    output_file = "generated_invoice.docx"

    # Define the data to insert (Context)
    # You can get this from a database, user input, or API
    # context_data = {
    #     'client_name': 'Wayne Enterprises',
    #     'today_date': datetime.now().strftime("%B %d, %Y"),
    #     'amount': '15,000.00',
    #     'invoice_number': 'INV-2024-001'
    # }

    context_data = {
        'client_name': 'Wayne Enterprises',
        'today_date': datetime.now().strftime("%B %d, %Y"),
        'amount': '15,000.00',
        'invoice_number': 'INV-2024-001',
        'items': [
            {'name': 'Consulting Services', 'price': '5,000.00'},
            {'name': 'Server Maintenance', 'price': '2,000.00'},
            {'name': 'Software License', 'price': '8,000.00'}
        ]
    }
    generate_document(template_file, output_file, context_data)