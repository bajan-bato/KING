#!/usr/bin/env python3
"""
PDF Rotator Gallery – manually select files to rotate, then export.
Recursively finds PDFs in all subfolders of FOLDER.
When exporting, ALL files are copied to OUTPUT_FOLDER, but only selected ones are rotated.
Usage: python pdf_rotator_gallery.py
"""

import os
import base64
import webbrowser
import threading
from pathlib import Path
from io import BytesIO
from flask import Flask, render_template_string, request, jsonify
from pdf2image import convert_from_path
from PIL import Image
from PyPDF2 import PdfReader, PdfWriter

# ========== CONFIGURATION ==========
FOLDER = r"out/ELU/4. G2 Multifunkcionalni sustav za udaljeno spajanje 16. 9"                 # folder containing original PDFs (can contain subfolders)
OUTPUT_FOLDER = "rotated"       # folder for output copies (same subfolder structure)
PORT = 5000
# ===================================

app = Flask(__name__)

def get_thumbnail_base64(pdf_path, size=(200, 200)):
    """Return base64 JPEG thumbnail of first page."""
    try:
        images = convert_from_path(pdf_path, dpi=72, first_page=1, last_page=1)
        if not images:
            return None
        img = images[0]
        img.thumbnail(size, Image.LANCZOS)
        buffered = BytesIO()
        img.save(buffered, format="JPEG")
        return base64.b64encode(buffered.getvalue()).decode()
    except Exception as e:
        print(f"Error making thumbnail for {pdf_path}: {e}")
        return None

def rotate_pdf_file(src, dst):
    """Rotate all pages of a PDF by 180° and save to dst."""
    reader = PdfReader(src)
    writer = PdfWriter()
    for page in reader.pages:
        page.rotate(180)
        writer.add_page(page)
    with open(dst, "wb") as f:
        writer.write(f)

@app.route('/')
def gallery():
    """Serve the HTML gallery."""
    folder = Path(FOLDER)
    if not folder.is_dir():
        return f"Error: Folder '{FOLDER}' does not exist.", 500

    # Rekurzivno prikupljanje svih PDF-ova
    pdf_files = sorted(folder.rglob("*.pdf"))
    if not pdf_files:
        return f"No PDF files found in '{FOLDER}' (including subfolders).", 500

    cards = []
    for pdf in pdf_files:
        rel = pdf.relative_to(folder)
        rel_str = rel.as_posix()
        thumb = get_thumbnail_base64(pdf)
        cards.append({
            'name': rel_str,
            'thumb': thumb
        })

    html_template = """
    <!DOCTYPE html>
    <html>
    <head>
        <title>PDF Rotator Gallery (recursive)</title>
        <style>
            body { font-family: Arial, sans-serif; margin: 20px; background: #f5f5f5; }
            h1 { color: #333; }
            .toolbar { margin-bottom: 20px; }
            button { padding: 8px 16px; margin-right: 10px; font-size: 14px; cursor: pointer; background: #e0e0e0; border: 1px solid #aaa; border-radius: 4px; }
            button.primary { background: #4CAF50; color: white; border: none; }
            button.danger { background: #f44336; color: white; border: none; }
            .gallery { display: flex; flex-wrap: wrap; gap: 20px; }
            .card { width: 220px; background: white; border-radius: 8px; box-shadow: 0 2px 5px rgba(0,0,0,0.1); padding: 10px; text-align: center; cursor: pointer; transition: transform 0.1s; }
            .card.selected { background: #ffebee; border: 2px solid #f44336; }
            .card img { max-width: 200px; max-height: 200px; border: 1px solid #ddd; border-radius: 4px; }
            .filename { font-size: 12px; margin-top: 8px; word-break: break-all; color: #555; }
            .status { margin-top: 20px; font-style: italic; }
        </style>
    </head>
    <body>
        <h1>PDF Rotator Gallery (recursive)</h1>
        <p>Click on a PDF to mark it for rotation (red border). Use the buttons below to select all or clear. Export will copy ALL files, rotating only selected ones.</p>
        <div class="toolbar">
            <button id="rotateAllBtn" class="primary">Rotate all</button>
            <button id="clearAllBtn">Clear all</button>
            <button id="exportBtn" class="danger">Export all (selected rotated)</button>
        </div>
        <div class="gallery" id="gallery">
            {% for card in cards %}
            <div class="card" data-filename="{{ card.name }}">
                {% if card.thumb %}
                <img src="data:image/jpeg;base64,{{ card.thumb }}" alt="{{ card.name }}">
                {% else %}
                <div style="width:200px; height:200px; background:#eee; display:flex; align-items:center; justify-content:center;">No preview</div>
                {% endif %}
                <div class="filename">{{ card.name }}</div>
            </div>
            {% endfor %}
        </div>
        <div class="status" id="status"></div>
        <script>
            let selected = new Set();
            const cards = document.querySelectorAll('.card');
            const statusDiv = document.getElementById('status');

            function updateUI() {
                cards.forEach(card => {
                    const fname = card.getAttribute('data-filename');
                    if (selected.has(fname)) {
                        card.classList.add('selected');
                    } else {
                        card.classList.remove('selected');
                    }
                });
                statusDiv.innerText = `Selected: ${selected.size} file(s)`;
            }

            cards.forEach(card => {
                card.addEventListener('click', (e) => {
                    const fname = card.getAttribute('data-filename');
                    if (selected.has(fname)) {
                        selected.delete(fname);
                    } else {
                        selected.add(fname);
                    }
                    updateUI();
                });
            });

            document.getElementById('rotateAllBtn').addEventListener('click', () => {
                cards.forEach(card => {
                    const fname = card.getAttribute('data-filename');
                    selected.add(fname);
                });
                updateUI();
            });

            document.getElementById('clearAllBtn').addEventListener('click', () => {
                selected.clear();
                updateUI();
            });

            document.getElementById('exportBtn').addEventListener('click', async () => {
                const fileList = Array.from(selected);
                statusDiv.innerText = 'Exporting all files... please wait.';
                try {
                    const response = await fetch('/export', {
                        method: 'POST',
                        headers: { 'Content-Type': 'application/json' },
                        body: JSON.stringify({ files: fileList })
                    });
                    const result = await response.json();
                    if (result.success) {
                        statusDiv.innerText = `Exported ${result.total} files (${result.rotated} rotated) to '{{ output_folder }}'.`;
                        alert(`Success! Exported ${result.total} files to '{{ output_folder }}'.\nRotated: ${result.rotated}\nCopied unchanged: ${result.copied}`);
                    } else {
                        statusDiv.innerText = 'Export failed: ' + result.error;
                        alert('Export failed: ' + result.error);
                    }
                } catch (err) {
                    statusDiv.innerText = 'Network error.';
                    alert('Network error: ' + err);
                }
            });
        </script>
    </body>
    </html>
    """
    return render_template_string(html_template, cards=cards, output_folder=OUTPUT_FOLDER)

@app.route('/export', methods=['POST'])
def export():
    """Copy ALL PDFs to OUTPUT_FOLDER preserving structure. Rotate selected ones; copy others unchanged."""
    data = request.get_json()
    files_to_rotate = set(data.get('files', []))  # relative paths of selected files

    input_dir = Path(FOLDER)
    output_dir = Path(OUTPUT_FOLDER)
    output_dir.mkdir(parents=True, exist_ok=True)

    # Pronađi sve PDF-ove (rekurzivno)
    all_pdfs = list(input_dir.rglob("*.pdf"))
    if not all_pdfs:
        return jsonify({'success': False, 'error': 'No PDF files found'}), 400

    rotated_count = 0
    copied_count = 0
    errors = []

    for src in all_pdfs:
        rel_path = src.relative_to(input_dir)
        rel_str = rel_path.as_posix()
        dst = output_dir / rel_path
        dst.parent.mkdir(parents=True, exist_ok=True)

        if rel_str in files_to_rotate:
            # Rotiraj
            try:
                rotate_pdf_file(src, dst)
                rotated_count += 1
            except Exception as e:
                errors.append(f"Rotation failed for {rel_str}: {str(e)}")
                # ako rotacija ne uspije, ipak kopiraj nepromijenjeno (fallback)
                try:
                    shutil.copy2(src, dst)
                    copied_count += 1
                except Exception as e2:
                    errors.append(f"Copy fallback failed for {rel_str}: {str(e2)}")
        else:
            # Samo kopiraj
            try:
                import shutil
                shutil.copy2(src, dst)
                copied_count += 1
            except Exception as e:
                errors.append(f"Copy failed for {rel_str}: {str(e)}")

    if errors:
        return jsonify({
            'success': False,
            'error': '; '.join(errors[:5]) + ('...' if len(errors) > 5 else ''),
            'total': len(all_pdfs),
            'rotated': rotated_count,
            'copied': copied_count
        }), 500

    return jsonify({
        'success': True,
        'total': len(all_pdfs),
        'rotated': rotated_count,
        'copied': copied_count
    })

def open_browser():
    webbrowser.open(f'http://localhost:{PORT}')

if __name__ == '__main__':
    if not os.path.isdir(FOLDER):
        print(f"Error: Folder '{FOLDER}' does not exist. Create it and put PDFs inside.")
        exit(1)
    threading.Timer(1.5, open_browser).start()
    app.run(host='127.0.0.1', port=PORT, debug=False)