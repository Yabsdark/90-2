import os
import sys

# --- FIX 1: Set the .NET Environment Variables explicitly ---
# Based on your error log, .NET was installed here:
dotnet_path = r"C:\Users\Conalep2\AppData\Local\Microsoft\dotnet"

# We set these variables so pythonnet knows where to look
os.environ["DOTNET_ROOT"] = dotnet_path
os.environ["PATH"] = dotnet_path + ";" + os.environ["PATH"]

# Now we can import IronPDF
from ironpdf import * # (Optional) Apply license key
# License.LicenseKey = "YOUR-LICENSE-KEY"

# Define the file path
pdf_path = r'C:\Users\Conalep2\Documents\Python programas\Aud\ISSTE\ISSSTE\04 1A ABRIL 2025.pdf'

try:
    # --- FIX 2: Load the PDF object correctly ---
    # You cannot extract text from the path string directly. 
    # You must use PdfDocument.FromFile()
    print(f"Loading PDF from: {pdf_path}")
    pdf_document = PdfDocument.FromFile(pdf_path)

    # Extract all text from the document
    all_text = pdf_document.ExtractAllText()

    # Print the extracted text
    print("-" * 30)
    print(all_text)
    print("-" * 30)

except Exception as e:
    print(f"An error occurred: {e}")

