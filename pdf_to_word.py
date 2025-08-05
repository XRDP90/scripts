import os
import io
import tkinter as tk
from tkinter import filedialog as fd
from tkinter import messagebox as mb
from tkinter import Label, Entry, Button, FALSE, END, Tk

# Import libraries for PDF and Word processing
import fitz  # PyMuPDF
from docx import Document
from docx.shared import Inches, Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from PIL import Image
import tempfile

def PDFToWordConv():
    gpath = ""

    def openfile():
        tb.delete(0, END)
        global gpath
        filterex = [('PDF File', '*.pdf'), ('All Files', '*.*')]
        userfile = fd.askopenfile(title="Open PDF", filetypes=filterex)
        if userfile:
            tb.insert(0, userfile.name)
            gpath = userfile.name

    def extract_and_sort_content(page):
        """Extrage conținutul (text și imagini) dintr-o pagină și le sortează după poziție"""
        # Lista pentru toate elementele de conținut
        content_elements = []
        
        # Extragem blocurile de text
        blocks = page.get_text("dict")["blocks"]
        for block in blocks:
            # Verificare dacă este bloc de text
            if block["type"] == 0:  # 0 = text
                # Extragem poziția blocului
                y_position = block["bbox"][1]  # Coordonata y de sus
                content_elements.append({
                    "type": "text",
                    "y_position": y_position,
                    "content": block
                })
        
        # Extragem referințele imaginilor
        image_list = page.get_images(full=True)
        for img_index, img in enumerate(image_list):
            xref = img[0]
            # Obținem poziția imaginii
            for block in blocks:
                if block["type"] == 1:  # 1 = imagine
                    if "image" in str(block):
                        y_position = block["bbox"][1]
                        content_elements.append({
                            "type": "image",
                            "y_position": y_position,
                            "xref": xref,
                            "bbox": block["bbox"]
                        })
        
        # Sortăm elementele după poziția verticală (de sus în jos)
        return sorted(content_elements, key=lambda x: x["y_position"])

    def convert_to_word():
        global gpath
        if gpath:
            try:
                # Creare document Word nou
                doc = Document()
                
                # Setare marginii documentului
                sections = doc.sections
                for section in sections:
                    section.top_margin = Cm(1.27)
                    section.bottom_margin = Cm(1.27)
                    section.left_margin = Cm(1.27)
                    section.right_margin = Cm(1.27)
                
                # Deschidere PDF cu PyMuPDF
                pdf_document = fitz.open(gpath)
                
                # Variabile pentru verificare conținut
                has_content = False
                
                # Parcurgere pagini PDF
                for page_num in range(len(pdf_document)):
                    page = pdf_document[page_num]
                    
                    # Extragere text
                    text = page.get_text()
                    if text.strip():
                        has_content = True
                    
                    # Adăugare text în docx
                    for line in text.split('\n'):
                        if line.strip():
                            p = doc.add_paragraph(line)
                    
                    # Adăugare separator de pagină dacă nu e ultima pagină
                    if page_num < len(pdf_document) - 1:
                        doc.add_page_break()
                
                # Închidere fișier PDF
                pdf_document.close()
                
                # Salvare document Word
                doc.save("pdf.docx")
                
                if has_content:
                    mb.showinfo("Succes", "The file has been converted to Word.")
                else:
                    mb.showwarning("Warning", "The PDF might be scanned or protected. Document may have limited content.")
            except Exception as e:
                mb.showerror("Error", f"Conversion failed: {str(e)}")
        else:
            mb.showerror("Error", "No PDF file has been selected.")

    def convert_to_word_and_extract_images():
        global gpath
        if gpath:
            try:
                # Creare document Word nou
                doc = Document()
                
                # Setare marginii documentului pentru a se potrivi mai bine cu PDF-ul
                sections = doc.sections
                for section in sections:
                    section.top_margin = Cm(1.27)
                    section.bottom_margin = Cm(1.27)
                    section.left_margin = Cm(1.27)
                    section.right_margin = Cm(1.27)
                
                # Deschidere PDF cu PyMuPDF
                pdf_document = fitz.open(gpath)
                
                # Folder pentru imagini
                folder_path = "images_from_docx/"
                if not os.path.exists(folder_path):
                    os.makedirs(folder_path)
                
                # Variabile pentru verificare conținut și index imagine
                has_content = False
                image_index = 0
                
                # Parcurgere pagini PDF
                for page_num in range(len(pdf_document)):
                    page = pdf_document[page_num]
                    
                    # Extragere și sortare conținut pagină (text și imagini)
                    content_elements = extract_and_sort_content(page)
                    
                    # Dacă nu există elemente de conținut, rasterizăm pagina ca imagine
                    if not content_elements:
                        # Randare pagină ca imagine
                        pix = page.get_pixmap(matrix=fitz.Matrix(300/72, 300/72))
                        
                        # Salvare imagine pagină
                        page_image_filename = f"{folder_path}Page.{page_num}.png"
                        pix.save(page_image_filename)
                        has_content = True
                        
                        # Adăugare imagine pagină în documentul Word
                        doc.add_picture(page_image_filename, width=Inches(6))
                        doc.paragraphs[-1].alignment = WD_ALIGN_PARAGRAPH.CENTER
                    else:
                        # Procesare elemente conținut în ordinea sortată
                        for element in content_elements:
                            if element["type"] == "text":
                                block = element["content"]
                                for line in block["lines"]:
                                    line_text = ""
                                    
                                    # Colectăm textul din toate span-urile
                                    for span in line["spans"]:
                                        line_text += span["text"]
                                    
                                    # Adăugare text în document
                                    if line_text.strip():
                                        has_content = True
                                        p = doc.add_paragraph(line_text)
                                        
                                        # Încercăm să preluăm formatarea de bază
                                        if line["spans"]:
                                            first_span = line["spans"][0]
                                            font_size = first_span.get("size", 11)
                                            font_flags = first_span.get("flags", 0)
                                            
                                            # Aplicăm formatarea la run-ul de text
                                            run = p.runs[0]
                                            run.font.size = Pt(min(max(round(font_size * 0.75), 8), 36))
                                            run.font.bold = bool(font_flags & 4)  # Bit 2 (mask 0x4) is bold
                                            run.font.italic = bool(font_flags & 1)  # Bit 0 (mask 0x1) is italic
                            
                            elif element["type"] == "image":
                                try:
                                    xref = element["xref"]
                                    # Extragere imagine
                                    base_image = pdf_document.extract_image(xref)
                                    image_bytes = base_image["image"]
                                    
                                    # Determinare extensie fișier
                                    ext = base_image.get("ext", "png").lower()
                                    if ext.upper() == "JPEG":
                                        ext = "jpg"
                                    
                                    # Salvare imagine
                                    image_filename = f"{folder_path}Image.ExportImages.{image_index}.{ext}"
                                    with open(image_filename, "wb") as image_file:
                                        image_file.write(image_bytes)
                                    
                                    # Adăugare imagine în documentul Word
                                    # Calculăm lățimea relativă a imaginii
                                    bbox = element["bbox"]
                                    img_width = bbox[2] - bbox[0]
                                    page_width = page.rect.width
                                    relative_width = img_width / page_width
                                    
                                    # Adăugăm imaginea cu lățimea proporțională
                                    section_width = doc.sections[0].page_width - doc.sections[0].left_margin - doc.sections[0].right_margin
                                    target_width = Inches(relative_width * 6)  # Scalare proporțională
                                    
                                    doc.add_picture(image_filename, width=target_width)
                                    
                                    # Centrare imagine
                                    doc.paragraphs[-1].alignment = WD_ALIGN_PARAGRAPH.CENTER
                                    
                                    has_content = True
                                    image_index += 1
                                except Exception as img_error:
                                    print(f"Error extracting image {xref}: {img_error}")
                    
                    # Adăugare separator de pagină dacă nu e ultima pagină
                    if page_num < len(pdf_document) - 1:
                        doc.add_page_break()
                
                # Închidere fișier PDF
                pdf_document.close()
                
                # Salvare document Word
                doc.save("pdf.docx")
                
                if has_content:
                    mb.showinfo("Succes", "The file was converted to Word and the images were extracted.")
                else:
                    mb.showwarning("Warning", "The PDF might be protected. Limited or no content was extracted.")
            except Exception as e:
                mb.showerror("Error", f"Conversion failed: {str(e)}")
        else:
            mb.showerror("Error", "No PDF file has been selected.")

    # Versiune simplificată pentru PDF-uri scanate sau complexe
    def convert_with_render():
        global gpath
        if gpath:
            try:
                # Creare document Word nou
                doc = Document()
                
                # Deschidere PDF cu PyMuPDF
                pdf_document = fitz.open(gpath)
                
                # Folder pentru imagini
                folder_path = "imagini/"
                if not os.path.exists(folder_path):
                    os.makedirs(folder_path)
                
                # Procesare pagini
                for page_num in range(len(pdf_document)):
                    page = pdf_document[page_num]
                    
                    # Randare pagină ca imagine la rezoluție înaltă
                    pix = page.get_pixmap(matrix=fitz.Matrix(300/72, 300/72))
                    
                    # Salvare imagine pagină
                    page_image_filename = f"{folder_path}Page.{page_num}.png"
                    pix.save(page_image_filename)
                    
                    # Adăugare imagine pagină în documentul Word
                    doc.add_picture(page_image_filename, width=Inches(6))
                    
                    # Adăugare separator de pagină dacă nu e ultima pagină
                    if page_num < len(pdf_document) - 1:
                        doc.add_page_break()
                
                # Închidere fișier PDF
                pdf_document.close()
                
                # Salvare document Word
                doc.save("pdf.docx")
                
                mb.showinfo("Succes", "The file has been converted to Word with rendered pages.")
                
            except Exception as e:
                mb.showerror("Error", f"Conversion failed: {str(e)}")
        else:
            mb.showerror("Error", "No PDF file has been selected.")

    W = Tk()
    W.title("PDF in Word Converter")
    W.geometry("640x460")
    W.config(bg="gray20")
    W.resizable(FALSE, FALSE)
    lb = Label(W, text="Select PDF file", bg="gray40", fg="cyan", bd=1)
    lb.grid(row=1, column=0)
    tb = Entry(W, width=80)
    tb.grid(row=2, column=0)
    tb.focus()

    bt_browse = Button(W, text="Browse", bg="gray40", fg="cyan", width=15, bd=1, command=openfile)
    bt_browse.grid(row=2, column=1, ipady=3)

    bt_convert_to_word = Button(W, text="Convert to Word (text only)", width=30, bg="gray40", fg="cyan", bd=1, command=convert_to_word)
    bt_convert_to_word.grid(row=3, column=0, columnspan=2, pady=5)

    bt_convert_with_images = Button(W, text="Convert with text and images", width=30, bg="gray40", fg="cyan", bd=1, command=convert_to_word_and_extract_images)
    bt_convert_with_images.grid(row=4, column=0, columnspan=2, pady=5)
    
    bt_convert_render = Button(W, text="Convert as images (exact layout)", width=30, bg="gray40", fg="cyan", bd=1, command=convert_with_render)
    bt_convert_render.grid(row=5, column=0, columnspan=2, pady=5)
    
    W.mainloop()

# Example usage in a main application
if __name__ == "__main__":
    root = tk.Tk()
    root.title("PDF Tools")
    root.geometry("300x200")
    root.config(bg="gray20")
    
    main_frame = tk.Frame(root, bg="gray20")
    main_frame.pack(pady=20)
    
    WP = tk.Button(main_frame, text="PDF to Word", command=PDFToWordConv, bg="gray40", fg="white", bd=1)
    WP.pack(pady=5)
    
    root.mainloop()