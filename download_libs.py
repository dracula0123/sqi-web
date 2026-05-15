import urllib.request
import os

libs_dir = 'web-version/libs'
os.makedirs(libs_dir, exist_ok=True)

files = [
    ('https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js', 'xlsx.full.min.js'),
    ('https://cdn.jsdelivr.net/npm/jszip@3.10.1/dist/jszip.min.js', 'jszip.min.js'),
    ('https://cdn.jsdelivr.net/npm/file-saver@2.0.5/dist/FileSaver.min.js', 'FileSaver.min.js'),
    ('https://unpkg.com/docx@8.5.0/build/index.umd.js', 'docx.min.js'),
]

for url, filename in files:
    print(f'下载: {filename}')
    filepath = os.path.join(libs_dir, filename)
    urllib.request.urlretrieve(url, filepath)
    size = os.path.getsize(filepath)
    print(f'  完成: {size} 字节')

print('所有库下载完成!')
