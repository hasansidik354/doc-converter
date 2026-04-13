"""
doc_converter_server/app.py
Server konversi .doc ke teks menggunakan python-docx2txt dan python-docx.
Deploy ke Render.com sebagai Web Service.
"""

from flask import Flask, request, jsonify
from flask_cors import CORS
import docx2txt
import docx
import tempfile
import os
import traceback

app = Flask(__name__)
# Izinkan request dari extension Chrome (semua origin)
CORS(app, origins="*")

@app.route('/', methods=['GET'])
def index():
    return jsonify({"status": "ok", "message": "Doc Converter Server aktif"})

@app.route('/convert', methods=['POST'])
def convert():
    """
    Terima file .doc atau .docx, kembalikan teks mentah.
    Request: multipart/form-data dengan field 'file'
    Response: JSON {"text": "...", "format": "doc/docx"}
    """
    if 'file' not in request.files:
        return jsonify({"error": "Tidak ada file"}), 400

    f = request.files['file']
    filename = f.filename or 'document'
    
    # Simpan ke file sementara
    suffix = '.doc' if filename.lower().endswith('.doc') else '.docx'
    with tempfile.NamedTemporaryFile(delete=False, suffix=suffix) as tmp:
        f.save(tmp.name)
        tmp_path = tmp.name

    try:
        text = ''
        fmt = 'unknown'

        # Coba baca header untuk deteksi format
        with open(tmp_path, 'rb') as fh:
            header = fh.read(4)
        
        is_docx = header[:2] == b'PK'   # ZIP = docx
        is_doc  = header[:2] == b'\xd0\xcf'  # OLE = doc

        if is_docx:
            fmt = 'docx'
            try:
                # Coba python-docx dulu (lebih akurat)
                doc = docx.Document(tmp_path)
                paragraphs = [p.text for p in doc.paragraphs if p.text.strip()]
                text = '\n'.join(paragraphs)
            except Exception:
                # Fallback ke docx2txt
                text = docx2txt.process(tmp_path)

        elif is_doc:
            fmt = 'doc'
            # docx2txt bisa baca .doc juga
            text = docx2txt.process(tmp_path)

        else:
            # Coba keduanya
            try:
                text = docx2txt.process(tmp_path)
                fmt = 'docx2txt'
            except Exception:
                return jsonify({"error": "Format file tidak dikenali"}), 400

        if not text or len(text.strip()) < 10:
            return jsonify({"error": "Teks terlalu pendek atau kosong", "format": fmt}), 422

        return jsonify({
            "text": text,
            "format": fmt,
            "length": len(text)
        })

    except Exception as e:
        traceback.print_exc()
        return jsonify({"error": str(e)}), 500

    finally:
        # Hapus file sementara
        try:
            os.unlink(tmp_path)
        except Exception:
            pass


if __name__ == '__main__':
    port = int(os.environ.get('PORT', 5000))
    app.run(host='0.0.0.0', port=port)
