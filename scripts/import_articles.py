"""Import numbered DOCX articles. Requires python-docx and Pillow.

Usage: python scripts/import_articles.py SOURCE [--overwrite] [--slug N=NAME]
"""
import argparse
import hashlib
import html
import re
import shutil
import tempfile
from collections import defaultdict
from io import BytesIO
from pathlib import Path

from docx import Document
from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph
from docx.text.run import Run
from docx.table import Table
from PIL import Image, ImageChops, ImageStat
from lxml import etree

CASES = {
    1: ('tyler', 'Tyler v. Hennepin County', '2023'),
    2: ('lozman-vessel', 'Lozman v. City of Riviera Beach', '2013'),
    3: ('lozman-retaliation', 'Lozman v. City of Riviera Beach', '2018'),
    4: ('horne', 'Horne v. Department of Agriculture', '2015'),
    5: ('impression-products', 'Impression Products, Inc. v. Lexmark International, Inc.', '2017'),
    6: ('ncaa-alston', 'NCAA v. Alston', '2021'),
    7: ('kirtsaeng', 'Kirtsaeng v. John Wiley & Sons, Inc.', '2013、2016'),
}
DOC = re.compile(r'那些需要最高法院来判决的常识-(\d+)\.docx$', re.I)
PIC = re.compile(r'最高法院(\d+)-(\d+)\.(\w+)$', re.I)


def digest(data):
    return hashlib.sha256(data).hexdigest()


def fingerprint(data):
    with Image.open(BytesIO(data)) as img:
        return img.size, img.convert('RGB').resize((64, 64), Image.Resampling.LANCZOS)


def distance(first, second):
    (w1, h1), a = first
    (w2, h2), b = second
    if abs(w1 / h1 - w2 / h2) > 0.025:
        return float('inf')
    return sum(ImageStat.Stat(ImageChops.difference(a, b)).mean) / 3


class Images:
    def __init__(self, folder, files):
        self.folder = folder
        self.folder.mkdir()
        self.files = []
        self.used = set()
        self.notes = []
        self.sequence = max([n for n, _ in files], default=0)
        for n, source in sorted(files):
            data = source.read_bytes()
            match = self.match(data)
            if match:
                self.notes.append(f'{source.name}: duplicate of {match}')
                continue
            self.add(f'{n:02d}{source.suffix.lower()}', data)

    def add(self, name, data):
        (self.folder / name).write_bytes(data)
        self.files.append((name, digest(data), fingerprint(data)))
        return name

    def match(self, data):
        exact = [name for name, sha, _ in self.files if sha == digest(data)]
        if exact:
            return exact[0]
        if not self.files:
            return None
        fp = fingerprint(data)
        scores = sorted((distance(fp, old), name) for name, _, old in self.files)
        if scores[0][0] <= 3.0:
            if len(scores) > 1 and scores[1][0] <= 3.0:
                raise ValueError(f'ambiguous image match: {scores[:2]}')
            return scores[0][1]
        return None

    def embedded(self, data, suffix):
        name = self.match(data)
        if name is None:
            self.sequence += 1
            name = self.add(f'{self.sequence:02d}{suffix}', data)
            self.notes.append(f'extracted embedded image {name}')
        if name in self.used:
            self.notes.append(f'repeated embedded image {name}; displayed once')
            return ''
        self.used.add(name)
        return f'![{name}](images/{name})'

    def remaining(self):
        return [f'![{name}](images/{name})' for name, _, _ in self.files if name not in self.used]


def escape(text):
    # Entities prevent Markdown punctuation from changing source wording.
    text = html.escape(text, quote=False)
    return re.sub(r'[\\`*_\[\]~|]', lambda m: f'&#{ord(m[0])};', text)


def attr(text):
    return html.escape(text, quote=True)


def plain(markdown):
    text = re.sub(r'!\[[^\]]*\]\(images/[^)]+\)', '', markdown)
    text = re.sub(r'<br\s*/?>', '\n', text)
    text = re.sub(r'<[^>]+>', '', text)
    return html.unescape(text)


def render_run(run, images):
    out = []
    for child in run._r:
        tag = child.tag
        if tag == qn('w:t'):
            text = escape(child.text or '')
            if run.bold:
                text = f'<strong>{text}</strong>'
            if run.italic:
                text = f'<em>{text}</em>'
            if run.underline and not run._r.xpath('ancestor::w:hyperlink'):
                text = f'<u>{text}</u>'
            out.append(text)
        elif tag == qn('w:br') or tag == qn('w:cr'):
            out.append('<br>')
        elif tag == qn('w:tab'):
            out.append('&#9;')
        elif tag in (qn('w:drawing'), qn('w:pict')):
            for blip in child.xpath('.//*[local-name()="blip"]'):
                rid = blip.get(qn('r:embed'))
                if not rid:
                    raise ValueError('linked image requires review')
                part = run.part.related_parts[rid]
                suffix = Path(str(part.partname)).suffix.lower()
                out.append(images.embedded(part.blob, suffix))
        elif tag not in {qn('w:rPr'), qn('w:lastRenderedPageBreak'), qn('w:fldChar'), qn('w:instrText')}:
            raise ValueError(f'unsupported run element: {tag}')
    return ''.join(out)


def render_paragraph(p, images):
    pieces = []
    field_instruction = ''
    field_link = None
    field_active = False
    for item in p._p:
        if item.tag == qn('w:hyperlink'):
            rid = item.get(qn('r:id'))
            href = p.part.rels[rid].target_ref if rid else '#' + (item.get(qn('w:anchor')) or '')
            label = ''.join(render_run(Run(r, p), images) for r in item.xpath('./w:r'))
            pieces.append(f'<a href="{attr(href)}">{label}</a>')
        elif item.tag == qn('w:r'):
            run = Run(item, p)
            for fld in item.xpath('./w:fldChar'):
                kind = fld.get(qn('w:fldCharType'))
                if kind == 'begin':
                    field_instruction = ''
                    field_active = True
                elif kind == 'separate':
                    link = re.match(r'\s*HYPERLINK\s+"([^"]+)"', field_instruction)
                    if not link:
                        raise ValueError(f'unsupported field: {field_instruction}')
                    field_link = link[1]
                    pieces.append(f'<a href="{attr(field_link)}">')
                elif kind == 'end':
                    if field_link:
                        pieces.append('</a>')
                    field_active = False
                    field_link = None
            if field_active:
                field_instruction += ''.join(t.text or '' for t in item.xpath('./w:instrText'))
            pieces.append(render_run(run, images))
        elif item.tag not in {qn('w:pPr'), qn('w:bookmarkStart'), qn('w:bookmarkEnd'), qn('w:proofErr')}:
            raise ValueError(f'unsupported paragraph element: {item.tag}')
    rendered = ''.join(pieces)
    # Verify all visible source text, including hyperlink labels and line breaks.
    expected = ''.join(node.text or '' if node.tag == qn('w:t') else '\t' if node.tag == qn('w:tab') else '\n' for node in p._p.xpath('.//w:t | .//w:tab | .//w:br | .//w:cr'))
    if plain(rendered) != expected:
        raise ValueError('paragraph text comparison failed')
    return rendered, expected


def list_prefix(p, counts):
    props = p._p.pPr
    if props is None or props.numPr is None:
        return ''
    num = str(props.numPr.numId.val)
    level = str(props.numPr.ilvl.val if props.numPr.ilvl is not None else 0)
    root = etree.fromstring(etree.tostring(p.part.numbering_part.element))
    ns = {'w': root.nsmap['w']}
    aid = root.xpath(f'./w:num[@w:numId="{num}"]/w:abstractNumId/@w:val', namespaces=ns)[0]
    lvl = root.xpath(f'./w:abstractNum[@w:abstractNumId="{aid}"]/w:lvl[@w:ilvl="{level}"]', namespaces=ns)[0]
    fmt = lvl.xpath('./w:numFmt/@w:val', namespaces=ns)[0]
    indent = '    ' * int(level)
    if fmt == 'bullet':
        return indent + '- '
    if fmt != 'decimal':
        raise ValueError(f'unsupported numbering format: {fmt}')
    key = (num, level)
    if key not in counts:
        starts = lvl.xpath('./w:start/@w:val', namespaces=ns)
        counts[key] = int(starts[0]) if starts else 1
    value = counts[key]
    counts[key] += 1
    return indent + f'{value}. '


def heading_level(p, text, first):
    style = p.style.name
    if first or style == 'Title':
        return 1
    match = re.fullmatch(r'Heading (\d+)', style)
    if match:
        return min(6, int(match[1]) + 1)
    # The original series uses bold Normal paragraphs as section headings.
    if re.match(r'^(?:[一二三四五六七八九十]+、|前言$|参考(?:资料|文献)[：:]?$)', text.strip()) and any(r.bold for r in p.runs):
        return 2
    return 0


def convert(source, folder, files):
    document = Document(source)
    images = Images(folder / 'images', files)
    blocks = []
    counts = {}
    title = None
    paragraphs = 0
    characters = 0
    for node in document.element.body:
        if node.tag == qn('w:p'):
            p = Paragraph(node, document)
            value, expected = render_paragraph(p, images)
            paragraphs += 1
            characters += len(expected)
            if not value:
                continue
            first = title is None and bool(expected.strip())
            if first:
                title = expected.strip()
            level = heading_level(p, expected, first)
            prefix = '#' * level + ' ' if level else list_prefix(p, counts)
            # Escape block markers while keeping the visible characters.
            if not level and not prefix and re.match(r'^\s*(?:[#>+-]|\d+[.)])', value):
                value = re.sub(r'^(\s*)(.)', lambda m: m[1] + f'&#{ord(m[2])};', value, count=1)
            blocks.append(prefix + value)
        elif node.tag == qn('w:tbl'):
            table = Table(node, document)
            rows = []
            for row in table.rows:
                cells = []
                for cell in row.cells:
                    entries = []
                    for p in cell.paragraphs:
                        value, expected = render_paragraph(p, images)
                        paragraphs += 1
                        characters += len(expected)
                        entries.append(value)
                    cells.append('<td>' + '<br>'.join(entries) + '</td>')
                rows.append('<tr>' + ''.join(cells) + '</tr>')
            blocks.append('<table>\n' + '\n'.join(rows) + '\n</table>')
        elif node.tag != qn('w:sectPr'):
            raise ValueError(f'unsupported document element: {node.tag}')
    blocks.extend(images.remaining())
    if not images.files:
        (images.folder / '.gitkeep').touch()
    output = '\n\n'.join(blocks) + '\n'
    # Encode trailing source spaces so they survive Markdown parsing and Git checks.
    output = re.sub(r' +$', lambda match: '&#32;' * len(match[0]), output, flags=re.M)
    for path in re.findall(r'\]\((images/[^)]+)\)', output):
        if not (folder / path).is_file():
            raise ValueError(f'broken image link: {path}')
    if not title:
        raise ValueError('missing title')
    (folder / 'article.md').write_text(output, encoding='utf-8', newline='\n')
    return title, paragraphs, characters, len(images.files), images.notes


def readme(root):
    entries = []
    for article in sorted((root / 'articles').glob('*/article.md')):
        n = int(article.parent.name.split('-', 1)[0])
        line = next((v for v in article.read_text(encoding='utf-8').splitlines() if v.startswith('# ')), '')
        title = plain(line[2:]).strip()
        case, year = CASES.get(n, ('', '', ''))[1:]
        detail = f' — {case}（{year}）' if case and year else ''
        entries.append(f'{n:02d}. [{title}]({article.relative_to(root).as_posix()}){detail}')
    (root / 'README.md').write_text('# 那些需要最高法院来判决的常识\n\n本系列文章围绕美国最高法院判例，介绍案件背景、争议焦点、判决及相关后续。\n\n## 文章目录\n\n' + '\n'.join(entries) + '\n', encoding='utf-8', newline='\n')


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('source', type=Path)
    parser.add_argument('--overwrite', action='store_true')
    parser.add_argument('--slug', action='append', default=[], metavar='N=NAME')
    args = parser.parse_args()
    root = Path(__file__).resolve().parents[1]
    slugs = {n: info[0] for n, info in CASES.items()}
    for entry in args.slug:
        n, name = entry.split('=', 1)
        if not re.fullmatch(r'[a-z0-9]+(?:-[a-z0-9]+)*', name):
            parser.error(f'invalid slug: {name}')
        slugs[int(n)] = name
    docs = {}
    pics = defaultdict(list)
    originals = {}
    for file in sorted(args.source.iterdir()):
        doc, pic = DOC.fullmatch(file.name), PIC.fullmatch(file.name)
        if doc or pic:
            originals[file] = digest(file.read_bytes())
        if doc:
            n = int(doc[1])
            if n in docs:
                parser.error(f'duplicate article number {n}')
            docs[n] = file
        elif pic:
            n, index = int(pic[1]), int(pic[2])
            if any(i == index for i, _ in pics[n]):
                parser.error(f'duplicate image number {n}-{index}')
            pics[n].append((index, file))
    if not docs:
        parser.error('no numbered DOCX files found')
    errors = []
    for n in sorted(set(pics) - set(docs)):
        errors.append(f'unmatched images for article {n}: {[p.name for _, p in pics[n]]}')
    articles = root / 'articles'
    articles.mkdir(exist_ok=True)
    for n, source in sorted(docs.items()):
        if n not in slugs:
            errors.append(f'article {n}: supply --slug {n}=CASE-NAME')
            continue
        dest = articles / f'{n:02d}-{slugs[n]}'
        if dest.exists() and not args.overwrite:
            print(f'SKIP {source.name}: already exists')
            continue
        try:
            with tempfile.TemporaryDirectory(dir=articles) as tmp:
                stage = Path(tmp) / 'article'
                stage.mkdir()
                title, paras, chars, count, notes = convert(source, stage, pics[n])
                if dest.exists():
                    # Preserve references and other manually maintained files.
                    for old in dest.iterdir():
                        if old.name in {'article.md', 'images'}:
                            continue
                        if old.is_dir():
                            shutil.copytree(old, stage / old.name)
                        else:
                            shutil.copy2(old, stage / old.name)
                    backup = Path(tmp) / 'previous'
                    dest.rename(backup)
                    try:
                        stage.rename(dest)
                    except OSError:
                        backup.rename(dest)
                        raise
                else:
                    stage.rename(dest)
                print(f'OK {source.name} -> {dest.name}/article.md | {paras} paragraphs, {chars} characters, {count} images | {notes or "no anomalies"}')
        except Exception as exc:
            errors.append(f'{source.name}: {exc}')
    for path, sha in originals.items():
        if digest(path.read_bytes()) != sha:
            errors.append(f'source changed during import: {path.name}')
    readme(root)
    print(f'Checked {len(originals)} original file SHA-256 hashes')
    for error in errors:
        print('ERROR', error)
    return bool(errors)


if __name__ == '__main__':
    raise SystemExit(main())
