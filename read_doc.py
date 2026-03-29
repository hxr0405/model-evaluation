import re

with open(r'C:\Users\29716\Desktop\SOP\评价规则.doc', 'rb') as f:
    content = f.read()

text = content.decode('utf-8', errors='ignore')

lines = []
current = []
for char in text:
    if (ord(char) >= 0x4e00 and ord(char) <= 0x9fff) or char in '0123456789.abcdefghijklmnopqrstuvwxyzABCDEFGHIJKLMNOPQRSTUVWXYZ /+-=(),:;!? ':
        current.append(char)
    else:
        if current:
            s = ''.join(current).strip()
            if len(s) > 3:
                lines.append(s)
            current = []
if current:
    s = ''.join(current).strip()
    if len(s) > 3:
        lines.append(s)

for line in lines:
    print(line)
