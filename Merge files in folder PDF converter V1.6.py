import os
from glob import glob
from docx2pdf import convert as docx2pdf_convert
from PyPDF2 import PdfReader, PdfWriter
from PIL import Image
import win32com.client as win32
from reportlab.lib.pagesizes import LETTER
from reportlab.pdfgen import canvas
import math

# ---------------------------------------------------------
# CONFIGURATION
# ---------------------------------------------------------

SOURCE_FOLDER = r"C:\Users\David\Desktop\Merg"

client_name = input("Client name: ")
OUTPUT_PDF = rf"C:\Users\David\Desktop\Python Code\OCR\{client_name} TY25 Tax Docs.pdf"

TOC_ENTRIES_PER_PAGE = 45  # max entries per TOC page

# ---------------------------------------------------------
# Converter functions
# ---------------------------------------------------------


def excel_to_pdf(excel_path, pdf_path):
    excel_app = win32.DispatchEx("Excel.Application")
    excel_app.Visible = False

    wb = excel_app.Workbooks.Open(excel_path)
    try:
        for sheet in wb.Worksheets:
            sheet.PageSetup.Zoom = False
            sheet.PageSetup.FitToPagesWide = 1
            sheet.PageSetup.FitToPagesTall = False
        wb.ExportAsFixedFormat(0, pdf_path)
    finally:
        wb.Close(False)
        excel_app.Quit()


def image_to_pdf(image_path, pdf_path):
    margin = 72

    img = Image.open(image_path)
    img_width, img_height = img.size

    # decide orientation
    if img_width >= img_height:
        # landscape letter
        page_width, page_height = LETTER[1], LETTER[0]
    else:
        # portrait letter
        page_width, page_height = LETTER

    max_width = page_width - 2 * margin
    max_height = page_height - 2 * margin

    scale = min(max_width / img_width, max_height / img_height)
    draw_w = img_width * scale
    draw_h = img_height * scale

    x = (page_width - draw_w) / 2
    y = (page_height - draw_h) / 2

    c = canvas.Canvas(pdf_path, pagesize=(page_width, page_height))
    c.drawImage(image_path, x, y, draw_w, draw_h, preserveAspectRatio=True, anchor='c')
    c.save()
    img.close()


def text_to_pdf(txt_path, pdf_path):
    c = canvas.Canvas(pdf_path, pagesize=LETTER)
    width, height = LETTER
    margin = 72
    y = height - margin

    with open(txt_path, "r", encoding="utf-8", errors="ignore") as f:
        for line in f:
            line = line.rstrip("\n")
            if y < margin:
                c.showPage()
                y = height - margin
            c.drawString(margin, y, line)
            y -= 14

    c.save()


def create_toc_pdf(toc_entries, pdf_path, client_name, toc_page_count, entries_per_page=45):
    c = canvas.Canvas(pdf_path, pagesize=LETTER)
    width, height = LETTER
    margin = 72

    title = f"Table of Contents - {client_name}"
    font_name = "Helvetica"
    font_size = 10
    right_x = width - margin

    # first page header
    c.setFont("Helvetica-Bold", 14)
    y = height - margin
    c.drawString(margin, y, title)
    y -= 24
    c.setFont(font_name, font_size)

    for idx, (name, start_page) in enumerate(toc_entries):
        # new page when limit reached
        if idx > 0 and idx % entries_per_page == 0:
            c.showPage()
            y = height - margin
            c.setFont("Helvetica-Bold", 14)
            c.drawString(margin, y, title)
            y -= 24
            c.setFont(font_name, font_size)

        if y < margin:
            c.showPage()
            y = height - margin
            c.setFont("Helvetica-Bold", 14)
            c.drawString(margin, y, title)
            y -= 24
            c.setFont(font_name, font_size)

        display_page = start_page + toc_page_count
        page_str = str(display_page)

        name_w = c.stringWidth(name, font_name, font_size)
        page_w = c.stringWidth(page_str, font_name, font_size)

        name_x = margin
        page_x = right_x - page_w

        dot_start_x = name_x + name_w + 5
        available_width = page_x - dot_start_x

        dots = ""
        if available_width > 0:
            dot_w = c.stringWidth(".", font_name, font_size)
            if dot_w > 0:
                dot_count = int(available_width // dot_w)
                if dot_count > 0:
                    dots = "." * dot_count

        c.drawString(name_x, y, name)
        if dots:
            c.drawString(dot_start_x, y, dots)
        c.drawString(page_x, y, page_str)

        y -= 14

    c.save()


def word_to_pdf(word_path, pdf_path):
    word_app = None
    doc = None
    try:
        word_app = win32.DispatchEx("Word.Application")
        word_app.Visible = False
        word_app.DisplayAlerts = 0

        doc = word_app.Documents.Open(word_path)
        doc.ExportAsFixedFormat(
            OutputFileName=pdf_path,
            ExportFormat=17,
            OpenAfterExport=False,
            OptimizeFor=0,
            Item=0,
            IncludeDocProps=True,
            KeepIRM=True,
            CreateBookmarks=1,
            DocStructureTags=True,
            BitmapMissingFonts=True,
            UseISO19005_1=False,
        )
    finally:
        if doc is not None:
            try:
                doc.Close(False)
            except Exception:
                pass
        if word_app is not None:
            try:
                word_app.Quit()
            except Exception:
                pass


# ---------------------------------------------------------
# Converter loop
# ---------------------------------------------------------

print("Checking for non PDF files to convert...")

pdf_files = []
generated_pdfs = []

all_files = glob(os.path.join(SOURCE_FOLDER, "*"))

for f in all_files:
    ext = os.path.splitext(f)[1].lower()
    file_name = os.path.splitext(os.path.basename(f))[0]

    if ext == ".pdf":
        pdf_files.append(f)

    elif ext in [".doc", ".docx"]:
        out_pdf = os.path.splitext(f)[0] + ".pdf"

        used_fallback = False
        if ext == ".docx":
            try:
                docx2pdf_convert(f, out_pdf)
            except Exception as e:
                print(f"docx2pdf failed, using Word COM for: {f} ({e})")
                word_to_pdf(f, out_pdf)
                used_fallback = True
        else:
            word_to_pdf(f, out_pdf)
            used_fallback = True

        if not used_fallback or os.path.exists(out_pdf):
            pdf_files.append(out_pdf)
            generated_pdfs.append(out_pdf)

    elif ext in [".xls", ".xlsx", ".csv", ".xlsm", ".xlsb"]:
        out_pdf = os.path.splitext(f)[0] + ".pdf"
        excel_to_pdf(f, out_pdf)
        pdf_files.append(out_pdf)
        generated_pdfs.append(out_pdf)

    elif ext in [".png", ".jpg", ".jpeg"]:
        out_pdf = os.path.splitext(f)[0] + ".pdf"
        image_to_pdf(f, out_pdf)
        pdf_files.append(out_pdf)
        generated_pdfs.append(out_pdf)

    elif ext == ".txt":
        out_pdf = os.path.splitext(f)[0] + ".pdf"
        text_to_pdf(f, out_pdf)
        pdf_files.append(out_pdf)
        generated_pdfs.append(out_pdf)

    else:
        print(f"Skipping unsupported file type: {file_name}")

print(f"Total files converted to PDF: {len(generated_pdfs)}")

# ---------------------------------------------------------
# MERGE PDFs
# ---------------------------------------------------------

print("Merging PDFs...")

pdf_files = sorted(pdf_files)

writer = PdfWriter()
skipped_files = []
toc_entries = []
current_page = 1

for p in pdf_files:
    try:
        reader = PdfReader(p)
        file_name = os.path.splitext(os.path.basename(p))[0]

        if getattr(reader, "is_encrypted", False):
            print(f"{file_name} is encrypted")

        has_forms = False
        try:
            fields = reader.get_fields()
            if fields:
                has_forms = True
        except Exception as fe:
            print(f"NOTE: could not inspect form fields for {file_name}: {fe}")

        if has_forms:
            print(f"{file_name} has AcroForm fields")

        toc_entries.append((file_name, current_page))

        for page in reader.pages:
            writer.add_page(page)
            current_page += 1

    except Exception as e:
        print(f"FAILED to merge: {file_name}")
        print(f"Error: {e}")
        skipped_files.append(os.path.abspath(p))

print("Writing combined ......")

BODY_PDF = os.path.join(SOURCE_FOLDER, f"{client_name}_BODY.pdf")
TOC_PDF = os.path.join(SOURCE_FOLDER, f"{client_name}_TOC.pdf")

with open(BODY_PDF, "wb") as out_f:
    writer.write(out_f)

# precompute TOC page count from number of entries
if toc_entries:
    toc_page_count = math.ceil(len(toc_entries) / TOC_ENTRIES_PER_PAGE)
else:
    toc_page_count = 1

create_toc_pdf(toc_entries, TOC_PDF, client_name, toc_page_count, TOC_ENTRIES_PER_PAGE)

final_writer = PdfWriter()

toc_reader = PdfReader(TOC_PDF)
for page in toc_reader.pages:
    final_writer.add_page(page)

body_reader = PdfReader(BODY_PDF)
for page in body_reader.pages:
    final_writer.add_page(page)

# use same bookmark logic, toc_page_count already computed
for name, start_page in toc_entries:
    page_index = (start_page - 1) + toc_page_count
    try:
        final_writer.add_outline_item(name, page_index)
    except AttributeError:
        final_writer.addBookmark(name, page_index)

with open(OUTPUT_PDF, "wb") as out_f:
    final_writer.write(out_f)

generated_pdfs.append(BODY_PDF)
generated_pdfs.append(TOC_PDF)

# ---------------------------------------------------------
# DELETE GENERATED PDF FILES
# ---------------------------------------------------------

for gen_pdf in generated_pdfs:
    try:
        os.remove(gen_pdf)
    except Exception as e:
        print(f"Could not delete {gen_pdf}: {e}")

# ---------------------------------------------------------
# Delete original files (optional)
# ---------------------------------------------------------

choice = input("Delete files? Y or N: ").strip().lower()

if choice == "y":
    for name in os.listdir(SOURCE_FOLDER):
        file_path = os.path.abspath(os.path.join(SOURCE_FOLDER, name))
        if os.path.isfile(file_path):
            if file_path in skipped_files:
                print(f"Keeping failed file: {file_path}")
            else:
                try:
                    os.remove(file_path)
                except Exception as e:
                    print(f"Could not delete {file_path}: {e}")
else:
    print("No files deleted.")

print("Done.")


# ---------------------------------------------------------
# Future updates & issues:
# ---------------------------------------------------------
# i want to be able to choose the name of the output file and where it goes can combine this with other gui so the moan gui can have mutiple things in it 
# file eneded in .png but was atucally a PDF file maybe there is another way if decided what file is what? 
# In furture Gui i want there to be a section with parameters.
# param, do i want to delete all files deleet files that are not mereged or delet files that are converted 
# if failed to merge file was a converted file keep the orginal file in the non delet file when deleting 
# detect existing Word instance and only quit ours to avoid closing user docs.
# if unsupported file is skipped or error is given add it to a list of file that will not get deleted when user chooses to delete files or ask user if they would like to keep those files. maybe something like "error detected Keep files error files? Y or N: " or something like that.
# Idetify what forms are what and orgininze them in the order that they go in lacerete eg, wages, int, dive, misc, P&ls


