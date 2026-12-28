import argparse, json, sys
from pathlib import Path
from reader import Docx
from render import render, CSS

def convert(source, out):
    pages = Docx(source).pages()
    body = ''.join(map(render, pages))
    out.mkdir(parents=True, exist_ok=True)
    name = source.stem
    (out / f'{name}.html').write_text(body, encoding='utf-8')
    (out / f'{name}.json').write_text(json.dumps(pages, ensure_ascii=False, indent=1), encoding='utf-8')
    (out / f'{name}.preview.html').write_text(
        f'<!doctype html><meta charset="utf-8"><style>{CSS}</style>\n{body}', encoding='utf-8')
    return len(pages)

def main():
    parser = argparse.ArgumentParser(description='DOCX -> HTML (базовый шаблон)')
    parser.add_argument('files', nargs='*', help='DOCX-файлы; без них берётся папка input')
    parser.add_argument('-o', '--output', default='output')
    args = parser.parse_args()
    files = [Path(f) for f in args.files] or [p for p in Path('input').glob('*.docx') if not p.name.startswith('~$')]
    if not files:
        sys.exit('Положите DOCX в папку input')
    for file in files:
        print(f'{file.name}: страниц {convert(file, Path(args.output))}')

if __name__ == '__main__':
    main()