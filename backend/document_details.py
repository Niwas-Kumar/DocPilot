import os
import re
from docx import Document
from docx.oxml.ns import qn
LABELS = {'testname': 'test\\s*(?:name|title)|परीक्षा\\s*का\\s*नाम', 'testno': 'test\\s*(?:no\\.?|number)|टेस्ट\\s*संख्या', 'subject': 'subject(?:\\s*name)?|विषय', 'code': '(?:paper|test)\\s*code|पेपर\\s*कोड', 'series': '(?:test\\s*)?series(?:\\s*name)?', 'year': 'target\\s*year', 'marks': '(?:total|maximum|max\\.?)\\s*marks', 'time': 'time(?:\\s*allowed)?(?:\\s*\\(minutes\\))?', 'permark': 'marks\\s*per\\s*question', 'type': '(?:test\\s*)?series\\s*type|test\\s*type'}
CODE = re.compile('(?<![A-Za-z0-9])([A-Z]{2,5})\\s*[- ]?\\s*(\\d{3,5})(?!\\d)')
TEST = re.compile('(?<![A-Za-z0-9])(?:daily\\s+)?test\\s*[-–—:]?\\s*(\\d{1,3})(?!\\d)', re.I)
QUESTION = re.compile('^\\s*(?:Q\\s*\\d+[.):]|प्रश्न\\s*\\d+|\\d+[.)]\\s*\\S)', re.I)

def extract_details(path, fields, source_name=None):
    doc = Document(path)
    lines = []
    for block in doc.element.body:
        paras = [block] if block.tag == qn('w:p') else list(block.iter(qn('w:p')))
        stop = False
        for para in paras:
            text = ' '.join(''.join((t.text or '' for t in para.iter(qn('w:t')))).split())
            if QUESTION.match(text) or re.match('^(?:syllabus|पाठ्यक्रम|answer\\s*key)\\b', text, re.I):
                stop = True
                break
            if text:
                lines.append(text)
            if len(lines) >= 30:
                stop = True
                break
        if stop:
            break
    found, sources, warnings, conflicts = ({}, {}, [], {})

    def put(key, value, source):
        value = ' '.join(value.split()).strip('(): ')
        if key not in fields or not value:
            return
        if key == 'testno':
            if not re.fullmatch('\\d{1,3}', value):
                return
            value = value.zfill(2)
        if key == 'year' and (not re.fullmatch('20\\d\\d', value)):
            return
        if key in ('marks', 'time'):
            hours = re.fullmatch('(\\d+(?:\\.\\d+)?)\\s*(?:hours?|hrs?)', value, re.I) if key == 'time' else None
            if hours:
                minutes = float(hours[1]) * 60
                if not minutes.is_integer():
                    return
                value = str(int(minutes))
            match = re.fullmatch('(\\d+)\\s*(?:minutes?|mins?|marks?)?', value, re.I)
            if not match or int(match[1]) == 0:
                return
            value = str(int(match[1]))
        if key == 'permark' and (not re.fullmatch('\\d{1,2}(?:\\.\\d)?', value) or float(value) == 0):
            return
        if key == 'type':
            types = {'sectional': 'Sectional', 'full length': 'Full Length', 'full-length': 'Full Length'}
            value = types.get(value.casefold())
            if value is None:
                return
        if key == 'code':
            value = value.upper()
        if key in conflicts:
            if value not in conflicts[key]:
                conflicts[key].append(value)
            return
        if key in found and found[key].casefold() != value.casefold():
            if sources[key] == source:
                conflicts[key] = [found.pop(key), value]
                sources.pop(key)
            else:
                label = {'testno': 'Test number', 'testname': 'Test title', 'code': 'Paper code'}.get(key, key.capitalize())
                warnings.append(f'{label}: document and filename differ; document value kept.')
            return
        if key in found:
            return
        found[key], sources[key] = (value, source)
    for line in lines:
        for key, label in LABELS.items():
            match = re.fullmatch(f'(?:{label})\\s*[:：]\\s*(.+)', line, re.I)
            if match:
                put(key, match[1], 'document')
        match = CODE.fullmatch(line.strip('() '))
        if match:
            put('code', f'{match[1]} {match[2]}', 'document')
        match = TEST.match(line)
        if match and (not re.match('^test\\s*(?:name|title|number|no)', line, re.I)):
            put('testno', match[1], 'document')
            put('testname', line, 'document')
            suffix = line[match.end():].strip(' :–—-')
            if suffix:
                put('subject', suffix, 'document')
            else:
                index = lines.index(line)
                if index + 1 < len(lines):
                    candidate = lines[index + 1]
                    if not CODE.fullmatch(candidate.strip('() ')) and ':' not in candidate and (not TEST.search(candidate)):
                        put('subject', candidate, 'document')
        if re.search('\\b(?:SRIJAN|Prelims\\s+Test\\s+Series|Mains\\s+Test\\s+Series)\\b', line, re.I) and (not re.match('^(?:test\\s*)?series\\s*(?:name)?\\s*:', line, re.I)):
            put('series', line, 'document')
            year = re.search('\\b(20\\d\\d)\\s*$', line)
            if year:
                put('year', year[1], 'document')
    stem = os.path.splitext(os.path.basename(source_name or path))[0]
    match = TEST.search(stem)
    if match:
        put('testno', match[1], 'filename')
    match = CODE.search(stem.upper())
    if match:
        put('code', f'{match[1]} {match[2]}', 'filename')
    parts = [part.strip() for part in re.split('[_|]', stem) if part.strip()]
    for index, part in enumerate(parts):
        if CODE.fullmatch(part.upper()) and index + 1 < len(parts):
            candidate = parts[index + 1]
            if not re.fullmatch('(?:FLT|Q|A|English|Hindi|Bilingual)', candidate, re.I):
                put('subject', candidate, 'filename')
            break
    return {'details': found, 'sources': sources, 'conflicts': conflicts, 'warnings': warnings, 'missing': [key for key in fields if key not in found]}
