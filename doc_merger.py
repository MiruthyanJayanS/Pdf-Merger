import os
import zipfile
import tempfile
from docx import Document
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer
from reportlab.lib.styles import getSampleStyleSheet
import html
from docx.shared import Pt


# --- CONFIG ---
input_path = r"E:\Wipro Java Docs"  # Can be a folder OR a zip file
output_format = "docx"  # choose "docx" or "pdf"

# Supported extensions (expand if needed)
supported_ext = [".txt", ".java", ".py", ".csv", ".md", ".log", ".docx"]


def read_docx(file_path):
    """Read text from a .docx file"""
    doc = Document(file_path)
    return "\n".join([p.text for p in doc.paragraphs])


def collect_files(root):
    """Traverse all subfolders and collect supported files"""
    files = []
    for dirpath, _, filenames in os.walk(root):
        for f in filenames:
            ext = os.path.splitext(f)[1].lower()
            if ext in supported_ext:
                files.append(os.path.join(dirpath, f))
    return files


def merge_to_docx(files, output_file="merged_output.docx"):
    doc = Document()
    doc.add_heading("Merged Document", level=0)

    for f in files:
        ext = os.path.splitext(f)[1].lower()
        file_name = os.path.basename(f)  # ✅ only file name

        doc.add_heading(f"File: {file_name}", level=1)

        try:
            if ext == ".docx":
                text = read_docx(f)
            else:
                with open(f, "r", encoding="utf-8", errors="ignore") as file:
                    text = file.read()
        except Exception as e:
            text = f"[Could not read file due to error: {e}]"

        para = doc.add_paragraph(text)
        para.style.font.size = Pt(10)
        doc.add_page_break()

    doc.save(output_file)
    print(f"✅ Merged DOCX saved at: {output_file}")


def merge_to_pdf(files, output_file="merged_output.pdf"):
    doc = SimpleDocTemplate(output_file)
    styles = getSampleStyleSheet()
    story = []

    for file in files:
        # Show only the filename, not full path
        filename = os.path.basename(file)
        story.append(Paragraph(f"<b>{filename}</b>", styles['Heading2']))
        story.append(Spacer(1, 12))

        # Read file content
        with open(file, "r", encoding="utf-8", errors="ignore") as f:
            text = f.read()

        # Escape HTML so it's treated as text
        safe_text = html.escape(text)

        # Convert newlines to <br/>
        safe_text = safe_text.replace("\n", "<br/>")

        story.append(Paragraph(safe_text, styles['Normal']))
        story.append(Spacer(1, 24))

    doc.build(story)
    print(f"✅ Merged PDF saved at: {output_file}")

def process_input(input_path):
    """If input is a ZIP file, extract to temp folder; else return folder as-is"""
    if input_path.lower().endswith(".zip"):
        temp_dir = tempfile.mkdtemp()
        with zipfile.ZipFile(input_path, "r") as zip_ref:
            zip_ref.extractall(temp_dir)
        print(f"📦 Extracted ZIP to: {temp_dir}")
        return temp_dir, os.path.dirname(input_path)  # return temp + original zip folder
    else:
        return input_path, input_path  # both root and base folder are same


if __name__ == "__main__":
    root, base_folder = process_input(input_path)
    files = collect_files(root)

    if not files:
        print("⚠ No supported files found.")
    else:
        print(f"🔍 Found {len(files)} files to merge.")
        # Define output file path (same folder as input zip/folder)
        output_file = os.path.join(
            base_folder,
            "merged_output.docx" if output_format == "docx" else "merged_output.pdf"
        )

        if output_format == "docx":
            merge_to_docx(files, output_file)
        else:
            merge_to_pdf(files, output_file)
