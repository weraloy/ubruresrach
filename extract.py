import zipfile
import xml.etree.ElementTree as ET
import os
import glob

source_dir = r"d:\Dashboard AI\02 ข้อมูลวิจัย\เครื่องผ่าไม้ไผ่"
output_dir = r"d:\Dashboard AI\02 ข้อมูลวิจัย\LandingPage"
assets_dir = os.path.join(output_dir, "assets")

os.makedirs(assets_dir, exist_ok=True)

WORD_NAMESPACE = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
PARA = WORD_NAMESPACE + 'p'
TEXT = WORD_NAMESPACE + 't'

for docx_path in glob.glob(os.path.join(source_dir, "*.docx")):
    print(f"Processing {os.path.basename(docx_path)}")
    try:
        with zipfile.ZipFile(docx_path, 'r') as docx:
            filelist = docx.namelist()
            for file in filelist:
                if file.startswith('word/media/'):
                    filename = os.path.basename(file)
                    prefix = os.path.basename(docx_path).split(' ')[0] 
                    new_filename = f"{prefix}_{filename}"
                    dest_path = os.path.join(assets_dir, new_filename)
                    with open(dest_path, 'wb') as f:
                        f.write(docx.read(file))
            
            if 'word/document.xml' in filelist:
                xml_content = docx.read('word/document.xml')
                tree = ET.fromstring(xml_content)
                text_content = []
                for paragraph in tree.iter(PARA):
                    texts = [node.text for node in paragraph.iter(TEXT) if node.text]
                    if texts:
                        text_content.append(''.join(texts))
                
                txt_filename = os.path.basename(docx_path).replace('.docx', '.txt')
                txt_path = os.path.join(output_dir, txt_filename)
                with open(txt_path, 'w', encoding='utf-8') as f:
                    f.write('\n'.join(text_content))
    except Exception as e:
        print(f"Error processing {docx_path}: {e}")

print("Extraction complete.")
