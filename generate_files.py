import os
import openpyxl
from docx import Document
from reportlab.pdfgen import canvas
from reportlab.lib.pagesizes import letter

def write_in_chunks(f, total_padding, chunk_size=180, pad_char=b'\x00'):
    """Ensures data is written in exact pages/chunks <= 180 bytes."""
    written = 0
    dummy_chunk = pad_char * chunk_size
    while written < total_padding:
        rem = total_padding - written
        current_chunk = min(chunk_size, rem)
        if current_chunk == chunk_size:
            f.write(dummy_chunk)
        else:
            f.write(pad_char * current_chunk)
        written += current_chunk

def generate_valid_txt(filename, size_mb):
    target_bytes = size_mb * 1024 * 1024
    content = "Valid Text Document for System Testing.\n"
    encoded = content.encode('utf-8')
    with open(filename, 'wb') as f:
        f.write(encoded)
        write_in_chunks(f, target_bytes - len(encoded), pad_char=b' ')

def generate_valid_md(filename, size_mb):
    target_bytes = size_mb * 1024 * 1024
    content = "# Valid Markdown Document\n\nThis is real readable text for validation testing.\n\n"
    encoded = content.encode('utf-8')
    with open(filename, 'wb') as f:
        f.write(encoded)
        write_in_chunks(f, target_bytes - len(encoded), pad_char=b' ')

def generate_valid_html(filename, size_mb):
    target_bytes = size_mb * 1024 * 1024
    header = "<html><head><title>Test HTML</title></head><body><!-- "
    footer = " --><h1>Valid Openable HTML Document</h1></body></html>"
    header_bytes = header.encode('utf-8')
    footer_bytes = footer.encode('utf-8')
    
    padding_needed = target_bytes - len(header_bytes) - len(footer_bytes)
    with open(filename, 'wb') as f:
        f.write(header_bytes)
        write_in_chunks(f, padding_needed, pad_char=b'A') # Pad safely inside an HTML comment block
        f.write(footer_bytes)

def generate_valid_xlsx(filename, size_mb):
    target_bytes = size_mb * 1024 * 1024
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "TestDataGrid"
    ws['A1'] = "Valid Excel Sheet"
    ws['B1'] = "Generated Data"
    
    # Generate actual readable rows
    for i in range(2, 20):
        ws[f'A{i}'] = f"Data Row Sequence {i}"
        ws[f'B{i}'] = i * 15
    wb.save(filename)
    
    # Pad Excel safely: Excel (ZIP) ignores trailing null data after the archive footprint
    current_size = os.path.getsize(filename)
    with open(filename, 'ab') as f:
        write_in_chunks(f, target_bytes - current_size, pad_char=b'\x00')

def generate_valid_docx(filename, size_mb):
    target_bytes = size_mb * 1024 * 1024
    doc = Document()
    doc.add_heading('Valid Word Document', 0)
    doc.add_paragraph('This is fully readable document text for automation validation boundaries.')
    doc.save(filename)
    
    # Pad Word safely: DOCX ignores trailing null bytes appended to the main archive structure
    current_size = os.path.getsize(filename)
    with open(filename, 'ab') as f:
        write_in_chunks(f, target_bytes - current_size, pad_char=b'\x00')

def generate_valid_pdf(filename, size_mb):
    target_bytes = size_mb * 1024 * 1024
    c = canvas.Canvas(filename, pagesize=letter)
    c.drawString(100, 750, "Valid Openable PDF Document")
    c.drawString(100, 730, "This file satisfies exact testing metrics.")
    c.save()
    
    # Pad PDF safely: The PDF specification ignores data appended after the %%EOF marker
    current_size = os.path.getsize(filename)
    with open(filename, 'ab') as f:
        write_in_chunks(f, target_bytes - current_size, pad_char=b'\x00')

# Target configurations
sizes = {'49mb': 49, '50mb': 50, '51mb': 51}

print("Generating valid openable documents in exact byte increments...")
for label, size in sizes.items():
    print(f"Creating files for {size} MB...")
    generate_valid_txt(f"test_{label}.txt", size)
    generate_valid_md(f"test_{label}.md", size)
    generate_valid_html(f"test_{label}.html", size)
    generate_valid_xlsx(f"test_{label}.xlsx", size)
    generate_valid_docx(f"test_{label}.docx", size)
    generate_valid_pdf(f"test_{label}.pdf", size)

print("\nSuccess! All files are openable and structured under 180 byte write-pages.")