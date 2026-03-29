# -*- coding: utf-8 -*-
import zipfile

filepath = r'C:\Users\29716\Desktop\SOP\参数推荐标注.zip'
output_file = r'C:\Users\29716\Desktop\SOP\zip_contents.txt'

with zipfile.ZipFile(filepath, 'r') as z:
    names = z.namelist()
    
with open(output_file, 'w', encoding='utf-8') as f:
    f.write(f"Total files: {len(names)}\n\n")
    for name in names[:100]:  # First 100 files
        f.write(f"{name}\n")
    if len(names) > 100:
        f.write(f"\n... and {len(names) - 100} more files\n")

print(f"Done! Found {len(names)} files in zip")
