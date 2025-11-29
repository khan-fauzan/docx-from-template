# Document Generator from DOCX Template

Generate dynamic Word documents from templates using Python. This tool uses `docxtpl` to merge data with Word template files, making it easy to create invoices, reports, letters, and other documents programmatically.

## Features

- Generate Word documents from template files
- Use Jinja2 syntax for dynamic content
- Support for variables, loops, and conditionals
- Create dynamic table rows from lists
- Easy to integrate with databases, APIs, or user input

## Prerequisites

- Python 3.7 or higher
- pip (Python package installer)

## Installation

### 1. Clone or Download This Project

```bash
cd /path/to/your/projects
# Clone if using git, or download and extract the files
```

### 2. Create a Virtual Environment

```bash
# Navigate to the project directory
cd docx-from-template

# Create virtual environment
python3 -m venv .docx

# Activate the virtual environment
# On macOS/Linux:
source .docx/bin/activate

# On Windows:
# .docx\Scripts\activate
```

### 3. Install Required Packages

```bash
pip install docxtpl python-docx
```

## Project Structure

```
docx-from-template/
├── .docx/                  # Virtual environment (created during setup)
├── main.py                 # Main script to generate documents
├── template.docx           # Your Word template file
├── generated_invoice.docx  # Generated output (created when you run the script)
└── README.md              # This file
```

## Usage

### Basic Usage

1. **Activate the virtual environment** (if not already activated):
   ```bash
   source .docx/bin/activate
   ```

2. **Run the script**:
   ```bash
   python main.py
   ```

3. **Check the output**: Open `generated_invoice.docx` to see your generated document.

### Customizing Your Template

#### Simple Variables

In your Word template, use double curly braces for variables:

```
Client Name: {{ client_name }}
Date: {{ today_date }}
Amount: ${{ amount }}
```

Update the `context_data` dictionary in `main.py`:

```python
context_data = {
    'client_name': 'Wayne Enterprises',
    'today_date': datetime.now().strftime("%B %d, %Y"),
    'amount': '15,000.00'
}
```

#### Dynamic Table Rows

To create repeating table rows, use the special `{%tr ... %}` syntax:

**In your Word template, create a table with 4 rows:**

| Row | Content |
|-----|---------|
| 0 (Header) | `Item Description` \| `Price` |
| 1 (Loop Start) | `{%tr for item in items %}` \| (leave empty) |
| 2 (Content) | `{{ item.name }}` \| `${{ item.price }}` |
| 3 (Loop End) | `{%tr endfor %}` \| (leave empty) |

**In your Python code:**

```python
context_data = {
    'items': [
        {'name': 'Consulting Services', 'price': '5,000.00'},
        {'name': 'Server Maintenance', 'price': '2,000.00'},
        {'name': 'Software License', 'price': '8,000.00'}
    ]
}
```

**Output will be:**

| Item Description | Price |
|-----------------|-------|
| Consulting Services | $5,000.00 |
| Server Maintenance | $2,000.00 |
| Software License | $8,000.00 |

The rows containing `{%tr for ... %}` and `{%tr endfor %}` are automatically removed from the output.

#### Conditionals

Use standard Jinja2 conditional syntax:

```
{% if total_amount > 10000 %}
Thank you for your large order!
{% endif %}
```

## Template Syntax Reference

### Variables
- `{{ variable_name }}` - Insert a variable value

### Loops (for table rows)
- `{%tr for item in items %}` - Start a table row loop (on its own row)
- `{{ item.property }}` - Access loop item properties (on the content row)
- `{%tr endfor %}` - End the table row loop (on its own row)

### Conditionals
- `{% if condition %}` ... `{% endif %}`
- `{% if condition %}` ... `{% else %}` ... `{% endif %}`

### Comments
- `{# This is a comment #}`

## Example: Creating a Custom Template

### Step 1: Create Your Template

1. Open Microsoft Word
2. Create your document structure
3. Add placeholders where you want dynamic content:
   - Type `{{ client_name }}` where you want the client name
   - Type `{{ invoice_date }}` where you want the date
   - For tables, follow the 3-row structure explained above

### Step 2: Save the Template

Save as `template.docx` in the project directory.

### Step 3: Update main.py

```python
from docxtpl import DocxTemplate
from datetime import datetime

def generate_document(template_path, output_path, data):
    doc = DocxTemplate(template_path)
    doc.render(data)
    doc.save(output_path)
    print(f"Success! Document saved to: {output_path}")

if __name__ == "__main__":
    context_data = {
        'client_name': 'Your Client Name',
        'invoice_date': datetime.now().strftime("%B %d, %Y"),
        # Add more fields as needed
    }

    generate_document("template.docx", "output.docx", context_data)
```

### Step 4: Run the Script

```bash
python main.py
```

## Troubleshooting

### Issue: "ModuleNotFoundError: No module named 'docxtpl'"

**Solution**: Make sure you've activated the virtual environment and installed the packages:
```bash
source .docx/bin/activate
pip install docxtpl python-docx
```

### Issue: All list items appear in a single table row

**Problem**: Your template has the loop tags in the wrong structure.

**Solution**: Ensure your table has the correct 3-row structure:
- Row 1: `{%tr for item in items %}` (this entire row gets removed)
- Row 2: `{{ item.name }}` (this row gets repeated)
- Row 3: `{%tr endfor %}` (this entire row gets removed)

### Issue: Template tags appear as literal text in output

**Problem**: The template tags might be split across multiple runs in the Word XML.

**Solution**:
1. Delete the problematic tag from your template
2. Type the entire tag in one go without pausing or formatting changes
3. Or, type a placeholder (like `CLIENTNAME`), then find/replace it with `{{ client_name }}`

### Issue: "command not found: python"

**Solution**: Use `python3` instead:
```bash
python3 main.py
```

## Integrating with Other Data Sources

### From a Database

```python
import sqlite3
from docxtpl import DocxTemplate

def get_client_data(client_id):
    conn = sqlite3.connect('database.db')
    cursor = conn.cursor()
    cursor.execute("SELECT * FROM clients WHERE id=?", (client_id,))
    return cursor.fetchone()

# Use the data in your template
client = get_client_data(123)
context_data = {'client_name': client[1], 'email': client[2]}
```

### From a CSV File

```python
import csv
from docxtpl import DocxTemplate

with open('clients.csv', 'r') as file:
    reader = csv.DictReader(file)
    for row in reader:
        context_data = {
            'client_name': row['name'],
            'email': row['email']
        }
        generate_document("template.docx", f"invoice_{row['id']}.docx", context_data)
```

### From User Input

```python
from docxtpl import DocxTemplate

client_name = input("Enter client name: ")
amount = input("Enter amount: ")

context_data = {
    'client_name': client_name,
    'amount': amount
}

generate_document("template.docx", "output.docx", context_data)
```

## Advanced Features

### Formatting Text

You can preserve Word formatting in your template:
- Make `{{ variable }}` bold by selecting it and clicking Bold
- Change font size, color, etc. and it will be preserved in the output

### Images

To insert images dynamically:

```python
from docxtpl import DocxTemplate, InlineImage
from docx.shared import Inches

doc = DocxTemplate('template.docx')

context = {
    'company_logo': InlineImage(doc, 'logo.png', width=Inches(2))
}

doc.render(context)
doc.save('output.docx')
```

In your template: `{{ company_logo }}`

## Resources

- [docxtpl Documentation](https://docxtpl.readthedocs.io/)
- [Jinja2 Template Documentation](https://jinja.palletsprojects.com/)
- [python-docx Documentation](https://python-docx.readthedocs.io/)

## License

This is a sample project for educational purposes. Feel free to modify and use as needed.

## Support

For issues with:
- **docxtpl library**: Visit [python-docx-template GitHub](https://github.com/elapouya/python-docx-template)
- **This implementation**: Review the troubleshooting section above or check the template syntax

## Contributing

Feel free to fork this project and submit improvements!
