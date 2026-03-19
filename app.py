from flask import Flask, request, send_file, jsonify
from flask_cors import CORS
import anthropic
import base64
import os
import re
import tempfile
import shutil
import zipfile
import subprocess

app = Flask(__name__)
CORS(app)

API_KEY = os.environ.get('ANTHROPIC_API_KEY', '')

@app.route('/')
def home():
    return 'FormAI Server running!'

@app.route('/process', methods=['POST'])
def process():
    try:
        data = request.get_json()
        profile = data.get('profile', {})
        file_base64 = data.get('file', '')
        file_type = data.get('fileType', '')
        file_name = data.get('fileName', '')

        client = anthropic.Anthropic(api_key=API_KEY)

        # Build profile context
        profile_text = f"""
Nume: {profile.get('nume','')}
CNP: {profile.get('cnp','')}
Data nasterii: {profile.get('nastere','')}
Adresa: {profile.get('adresa','')}
Localitate: {profile.get('oras','')}
Judet: {profile.get('judet','')}
Telefon: {profile.get('tel','')}
Email: {profile.get('email','')}
Cetatenie: {profile.get('cet','Romana')}
Serie permis: {profile.get('permSerie','')}
Categorii permis: {profile.get('permCat','')}
Permis valabil pana: {profile.get('permVal','')}
Masina 1: {profile.get('m1','')}
Masina 2: {profile.get('m2','')}
"""

        # If DOCX - extract text and process
        if 'docx' in file_type or file_name.endswith('.docx'):
            return process_docx(file_base64, file_name, profile, profile_text, client)
        
        # If image or PDF page - use vision
        msg = client.messages.create(
            model="claude-opus-4-5",
            max_tokens=3000,
            messages=[{
                "role": "user",
                "content": [
                    {
                        "type": "image",
                        "source": {
                            "type": "base64",
                            "media_type": "image/jpeg",
                            "data": file_base64
                        }
                    },
                    {
                        "type": "text",
                        "text": f"""Esti expert in formulare romanesti.

DATE UTILIZATOR:
{profile_text}

Citeste formularul din imagine si identifica TOATE campurile de completat.
Returneaza DOAR JSON:
{{"titlu":"titlul formularului","campuri":[{{"eticheta":"exact din formular","valoare":"completat cu datele de mai sus sau gol","auto":true/false}}]}}"""
                    }
                ]
            }]
        )
        
        txt = msg.content[0].text
        m = re.search(r'\{[\s\S]*\}', txt)
        if not m:
            return jsonify({'error': 'Invalid AI response'}), 500
        
        import json
        result = json.loads(m.group(0))
        return jsonify({'type': 'fields', 'data': result})

    except Exception as e:
        return jsonify({'error': str(e)}), 500


def process_docx(file_base64, file_name, profile, profile_text, client):
    import json
    
    # Save DOCX to temp
    tmp = tempfile.mkdtemp()
    docx_path = os.path.join(tmp, 'form.docx')
    
    with open(docx_path, 'wb') as f:
        f.write(base64.b64decode(file_base64))
    
    # Extract text from DOCX
    try:
        result = subprocess.run(
            ['python3', '-c', f"""
import zipfile, re
with zipfile.ZipFile('{docx_path}', 'r') as z:
    with z.open('word/document.xml') as f:
        content = f.read().decode('utf-8')
plain = re.sub(r'<[^>]+>', '', content)
plain = re.sub(r'\\s+', ' ', plain)
print(plain[:3000])
"""],
            capture_output=True, text=True, timeout=30
        )
        doc_text = result.stdout
    except:
        doc_text = "Formular neidentificat"

    # Ask Claude what fields to fill
    msg = client.messages.create(
        model="claude-opus-4-5",
        max_tokens=3000,
        messages=[{
            "role": "user",
            "content": f"""Esti expert in formulare romanesti.

DATE UTILIZATOR:
{profile_text}

CONTINUT FORMULAR:
{doc_text}

Identifica TOATE campurile de completat (linii de puncte, spatii goale).
Returneaza DOAR JSON:
{{"titlu":"titlul","campuri":[{{"eticheta":"exact din formular","valoare":"completat sau gol","auto":true/false}}]}}"""
        }]
    )
    
    txt = msg.content[0].text
    m = re.search(r'\{[\s\S]*\}', txt)
    if not m:
        return jsonify({'error': 'Invalid response'}), 500
    
    parsed = json.loads(m.group(0))
    
    # Now fill the DOCX
    filled_path = fill_docx(docx_path, parsed['campuri'], profile)
    
    # Convert to PDF
    pdf_path = os.path.join(tmp, 'filled.pdf')
    subprocess.run(
        ['libreoffice', '--headless', '--convert-to', 'pdf', '--outdir', tmp, filled_path],
        capture_output=True, timeout=60
    )
    
    pdf_files = [f for f in os.listdir(tmp) if f.endswith('.pdf')]
    if pdf_files:
        pdf_path = os.path.join(tmp, pdf_files[0])
        return send_file(
            pdf_path,
            mimetype='application/pdf',
            as_attachment=True,
            download_name=file_name.replace('.docx', '_completat.pdf')
        )
    
    # Return fields if PDF conversion failed
    return jsonify({'type': 'fields', 'data': parsed})


def fill_docx(docx_path, campuri, profile):
    tmp = tempfile.mkdtemp()
    
    # Unzip docx
    with zipfile.ZipFile(docx_path, 'r') as z:
        z.extractall(tmp)
    
    doc_xml = os.path.join(tmp, 'word', 'document.xml')
    with open(doc_xml, 'r', encoding='utf-8') as f:
        content = f.read()
    
    # Replace dot patterns with values
    replacements = {
        'Subsemnatul/Subsemnata': profile.get('nume', ''),
        'județul (sectorul)': profile.get('judet', ''),
        'localitatea': profile.get('oras', ''),
        'CNP': profile.get('cnp', ''),
        'telefon': profile.get('tel', ''),
        'e-mail': profile.get('email', ''),
    }
    
    for camp in campuri:
        if camp.get('valoare') and camp.get('auto'):
            label = camp['eticheta'].lower()
            val = camp['valoare']
            # Replace dots after the label
            pattern = f"({re.escape(camp['eticheta'])})(\\.{{3,}}|…{{2,}})"
            content = re.sub(pattern, lambda m, v=val: m.group(1) + ' ' + v, content, count=1, flags=re.IGNORECASE)
    
    with open(doc_xml, 'w', encoding='utf-8') as f:
        f.write(content)
    
    # Repack
    out_path = docx_path.replace('.docx', '_filled.docx')
    with zipfile.ZipFile(out_path, 'w', zipfile.ZIP_DEFLATED) as z:
        for root, dirs, files in os.walk(tmp):
            for file in files:
                fp = os.path.join(root, file)
                z.write(fp, os.path.relpath(fp, tmp))
    
    return out_path


if __name__ == '__main__':
    port = int(os.environ.get('PORT', 5000))
    app.run(host='0.0.0.0', port=port)
