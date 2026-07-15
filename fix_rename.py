import re
with open('app.py', 'r', encoding='utf-8') as f:
    content = f.read()

content = content.replace(\"'备注': hardware.remark\", \"'类型': hardware.remark\")
content = content.replace(\"existing.remark = row.get('备注', '')\", \"existing.remark = row.get('类型', '')\")
content = content.replace(\"remark=row.get('备注', '')\", \"remark=row.get('类型', '')\")

with open('app.py', 'w', encoding='utf-8') as f:
    f.write(content)

print('app.py done')
