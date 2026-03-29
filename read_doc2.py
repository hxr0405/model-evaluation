# -*- coding: utf-8 -*-
# Try to extract text from old .doc format using OLE
import struct

filepath = r'C:\Users\29716\Desktop\SOP\评价规则.doc'
output_file = r'C:\Users\29716\Desktop\SOP\doc_content.txt'

with open(filepath, 'rb') as f:
    content = f.read()

# Try to decode as UTF-16LE (common for .doc files)
# Find the Word Document stream and extract text
text_parts = []

# Search for Chinese text in various encodings
# .doc files store text in UTF-16LE
i = 0
current_text = []
while i < len(content) - 1:
    # Try to read as UTF-16LE character
    char_code = struct.unpack('<H', content[i:i+2])[0]
    
    # Check if it's a printable character
    if (0x4e00 <= char_code <= 0x9fff or  # CJK
        0x3000 <= char_code <= 0x303f or  # CJK Punctuation
        0xff00 <= char_code <= 0xffef or  # Fullwidth
        0x0020 <= char_code <= 0x007e or  # ASCII
        char_code == 0x000a or char_code == 0x000d):  # Newline
        try:
            ch = chr(char_code)
            current_text.append(ch)
        except:
            pass
        i += 2
    else:
        if current_text:
            t = ''.join(current_text).strip()
            if len(t) > 5:
                text_parts.append(t)
            current_text = []
        i += 1

if current_text:
    t = ''.join(current_text).strip()
    if len(t) > 5:
        text_parts.append(t)

with open(output_file, 'w', encoding='utf-8') as f:
    for part in text_parts:
        f.write(part + '\n')

print(f"Done! Extracted {len(text_parts)} text segments")
