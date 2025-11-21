import fitz

pdf_path = r"input.pdf"
output_path = r"output.png"
desired_dpi = 600

try:
    doc = fitz.open(pdf_path)
    page = doc.load_page(0)
    
    # Set zoom to 4x (roughly 300 DPI). 
    # Default PDF is 72 DPI, so 72 * 4 = ~288 DPI.
    zoom = 6
    mat = fitz.Matrix(zoom, zoom)
    
    # Render the image
    pix = page.get_pixmap(matrix=mat)
    
    # Save it
    pix.save(output_path)
    print(f"Success! Saved high-res image to {output_path}")

except Exception as e:
    print(f"Error: {e}")