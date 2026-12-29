import copy
import hashlib
import re
import unicodedata
from dataclasses import dataclass, field
from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from .pipeline import docx_tools as dt
HINDI_Q = 'प्रश्न(?=[\\s.\\d:)])|प्र\\s*\\.(?=\\s*\\d)'
Q_PREFIX = re.compile('^\\s*(?:(?:Q(?:uestion)?(?=[\\s.\\d:)])|' + HINDI_Q + ')\\s*[.:]?\\s*(?:\\d+\\s*[.):]?)?\\s*:?|\\d+\\s*[.)])\\s*', re.I)
MARKS_WORD, WORDS_WORD = ('(?:Marks?|अंक)', '(?:Words?|शब्द)')
META = re.compile('[(\\[]\\s*(?:(\\d+)\\s*' + MARKS_WORD + '\\s*[,;/]?\\s*(\\d+)\\s*' + WORDS_WORD + '|(\\d+)\\s*' + WORDS_WORD + '\\s*[,;/]?\\s*(\\d+)\\s*' + MARKS_WORD + ')\\s*[)\\]]', re.I)
SHORT_META = re.compile('(?<=[\\s?.)])(\\d{2})\\s*M(?:arks?)?\\s*$', re.I)
WORDS_FOR_MARKS = {10: 150, 15: 250}
ANSWER_LABEL = re.compile('\\s*(?:ans(?:wer)?|उत्तर)\\s*:?\\s*', re.I)
SHORT_STEM = re.compile('^\\s*Q(?:uestion)?\\s*(?:[.:]?\\s*\\d|[.:]\\s*\\S)', re.I)
BARE_Q = re.compile('^\\s*(?:Q(?:uestion)?|प्रश्न|प्र\\s*\\.)\\s*[.:]?\\s*\\d+\\s*[.):]?\\s*$', re.I)
LABEL_ONLY = re.compile('\\s*[(\\[]?\\s*(\\d{2})\\s*M(?:arks?)?\\s*[)\\]]?\\s*\\.?\\s*', re.I)
ANSWER_OPEN = re.compile('\\s*(?:(?:model\\s+)?ans(?:wer)?|उत्तर)\\s*(?::|$)', re.I)

def opens_answer(block):
    t = text(block)
    return bool(APPROACH.match(t)) or (block.tag == qn('w:p') and bool(ANSWER_OPEN.match(t)))

def _next_filled(blocks, i):
    return next((b for b in blocks[i + 1:] if b.tag == qn('w:tbl') or text(b)), None)

def label_at(blocks, i):
    block = blocks[i]
    if block.tag != qn('w:p'):
        return None
    t = text(block)
    found = meta(t)
    if found:
        return found
    m = SHORT_META.search(t) or LABEL_ONLY.fullmatch(t)
    if not m or int(m[1]) not in WORDS_FOR_MARKS:
        return None
    if not LABEL_ONLY.fullmatch(t) and len(t) < 25:
        return None
    nxt = _next_filled(blocks, i)
    if nxt is not None and opens_answer(nxt):
        return (int(m[1]), WORDS_FOR_MARKS[int(m[1])])
    return None
PLAIN_SUBJECT = re.compile('^\\s*(?:S\\s*&\\s*T|Sci(?:ence)?\\s*(?:&|and)\\s*Tech(?:nology)?|Eco(?:nomy)?|Env(?:ironment)?(?:\\s*(?:&|and)\\s*Ecology)?|CA|Current\\s+Affairs)\\s*[:\\-–]?\\s*$', re.I)
APPROACH = re.compile('^(?:how\\s+to\\s+approach|approach\\s*:|core\\s+demand|दृष्टिकोण|(?:प्रश्न\\s*की\\s*)?मुख्य\\s*मा[ँं]ग)', re.I)
TEACHER = re.compile("\\s*(?:\\(([^()]*(?:sir|ma[’\\']?am|teacher|faculty)[^()]*)\\)|[-–—|]\\s*((?:teacher|faculty)\\s*:?\\s*.+|.+\\b(?:sir|ma[’\\']?am)(?:\\s+20\\d\\d)?))\\s*$", re.I)
DATE = re.compile('(?<!\\d)(\\d{1,2}[-/.]\\d{1,2}[-/.]20\\d{2}|\\d{1,2}[-/]\\d{1,2}[-/]\\d{2})(?!\\d)')

def full_date(value):
    d, m, y = re.split('[-/.]', value)
    return value if len(y) == 4 else f'{d}-{m}-20{y}'

def meta(t):
    m = META.search(t)
    if m:
        return (int(m[1]), int(m[2])) if m[1] else (int(m[4]), int(m[3]))
    m = SHORT_META.search(t) if SHORT_STEM.match(t) else None
    if m and int(m[1]) in WORDS_FOR_MARKS:
        return (int(m[1]), WORDS_FOR_MARKS[int(m[1])])
    return None
MC_FALLBACK = '{http://schemas.openxmlformats.org/markup-compatibility/2006}Fallback'
BLIP = '{http://schemas.openxmlformats.org/drawingml/2006/main}blip'
VML_IMAGE = '{urn:schemas-microsoft-com:vml}imagedata'

def in_fallback(node):
    return any((a.tag == MC_FALLBACK for a in node.iterancestors()))

def textbox_line(r):
    if not any((a.tag == qn('w:txbxContent') for a in r.iterancestors())):
        return False
    p = next(r.iterancestors(qn('w:p')), None)
    return p is not None and next((x for x in p.iter(qn('w:r')) if any(((t.text or '').strip() for t in x.iter(qn('w:t'))))), None) is r

def run_pictures(r):
    own = lambda n: next(n.iterancestors(qn('w:r')), None) is r and (not in_fallback(n))
    return [b for b in r.iter(BLIP) if own(b)] or [b for b in r.iter(VML_IMAGE) if own(b)]
BREAKS = (qn('w:tab'), qn('w:br'), qn('w:cr'))

def run_text(p):
    return ''.join((n.text or '' if n.tag == qn('w:t') else ' ' if n.getparent() is not None and n.getparent().tag == qn('w:r') else '' for n in p.iter(qn('w:t'), *BREAKS)))

def text(el):
    return dt.clean(' '.join((run_text(p) for p in ([el] if el.tag == qn('w:p') else el.iter(qn('w:p'))))))
TEACHER_FIELD = re.compile("^[A-Za-z][A-Za-z.]*(?:\\s+[A-Za-z][A-Za-z.]*){0,4}\\s+(?:sir|ma[’']?am)$", re.I)

def heading_label(el):
    t = text(el)
    if el.tag != qn('w:p') or not any((n.getparent().tag == qn('w:r') for n in el.iter(qn('w:tab')))):
        return t
    fields, current = ([], [])
    for n in el.iter(qn('w:t'), qn('w:tab')):
        if n.tag == qn('w:t'):
            current.append(n.text or '')
        elif n.getparent().tag == qn('w:r'):
            fields.append(''.join(current))
            current = []
    fields = [f for f in (dt.clean(x) for x in fields + [''.join(current)]) if f]
    teacher = next((f for f in fields if TEACHER_FIELD.match(f)), None)
    rest = [f for f in fields if f is not teacher]
    if teacher and rest and (len(rest[-1]) <= 60) and (not rest[-1].endswith('.')) and (not Q_PREFIX.match(rest[-1])) and (not meta(rest[-1])):
        return f'{rest[-1]} ({teacher})'
    return t

def orange(value):
    value = (value or '').lower().lstrip('#')
    if value == 'darkyellow':
        return True
    if not re.fullmatch('[0-9a-f]{6}', value):
        return False
    r, g, b = (int(value[i:i + 2], 16) for i in (0, 2, 4))
    return r >= 220 and 70 <= g <= 225 and (b < g - 25) and (r > g + 15)

def pale_warm(value):
    value = (value or '').lower().lstrip('#')
    if not re.fullmatch('[0-9a-f]{6}', value):
        return False
    r, g, b = (int(value[i:i + 2], 16) for i in (0, 2, 4))
    return r >= 240 and g >= 200 and (120 <= b < g - 20)

def is_heading(el):
    t = heading_label(el)
    if not t or len(t) > 160 or Q_PREFIX.match(t) or meta(t):
        return False
    colour = orange
    if el.tag == qn('w:p') and len(t) <= 80 and (not t.endswith('.')):
        colour = lambda v: orange(v) or pale_warm(v)
    for props in el.iter():
        if props.tag in (qn('w:pPr'), qn('w:tcPr')):
            shd = props.find(qn('w:shd'))
            if shd is not None and colour(shd.get(qn('w:fill'))):
                return True
    total = coloured = 0
    for r in el.iter(qn('w:r')):
        n = len(''.join(r.itertext()).strip())
        total += n
        rp = r.find(qn('w:rPr'))
        if rp is not None and any((colour(x.get(qn('w:fill')) or x.get(qn('w:val'))) for x in rp)):
            coloured += n
    return total > 0 and coloured / total >= 0.8
SUBJECT_WORD = re.compile("\\b(?:economy|eco|geography|environment|ecology|science|tech(?:nology)?|s\\s*&\\s*t|current\\s+aff?airs?|ca|ir|international\\s+relations|polity|governance|society|history|culture|ethics|security|agriculture|disaster)\\b|\\b(?:sir|ma[’\\']?am)\\b|अर्थव्यवस्था|भूगोल|राजव्यवस्था|इतिहास|पर्यावरण|पारिस्थितिकी|विज्ञान|प्रौद्योगिकी|समसामयिकी|कर[ें]ट\\s*अफेयर्स|नीतिशास्त्र|शासन|समाज|सुरक्षा|अंतरराष्ट्रीय\\s*संबंध|अंतर्राष्ट्रीय\\s*संबंध|कृषि|आपदा|संस्कृति", re.I)
QUESTION_START = re.compile('^\\s*Q(?:uestion)?\\s*[.:]?\\s*\\d*\\s*[.):]?(?:\\s|$)|^\\s*Q\\.(?=[A-Za-z])|^\\s*(?:' + HINDI_Q + ')\\s*[.:]?\\s*\\d*\\s*[.):]?', re.I)

def _opens_subject(blocks, i):
    b = blocks[i]
    t = heading_label(b)
    if b.tag != qn('w:p') or not t or len(t) > 80 or t.endswith('.') or Q_PREFIX.match(t) or meta(t) or (not SUBJECT_WORD.search(t)):
        return False
    first = next((j for j in range(i + 1, min(i + 6, len(blocks))) if text(blocks[j])), None)
    if first is None:
        return False
    nxt = [text(blocks[first])] + [text(x) for x in blocks[first + 1:first + 4] if text(x)][:1] + ['']
    if QUESTION_START.match(nxt[0]) or meta(nxt[0]):
        return True
    return bool(META.search(nxt[1]) and (not META.sub('', nxt[1]).strip()))

def subject_key(subject):
    key = re.sub('[^a-z0-9ऀ-ॿ]+', ' ', subject.lower()).strip()
    return {'environment and ecology': 'environment', 'environment ecology': 'environment', 'science and technology': 'science tech', 'science technology': 'science tech', 'current': 'current affairs', 'ca': 'current affairs', 'current afairs': 'current affairs', 'current affair': 'current affairs', 's t': 'science tech', 'sci tech': 'science tech', 'science tech': 'science tech', 'eco': 'economy', 'env': 'environment', 'समसामयिकी': 'current affairs', 'करंट अफेयर्स': 'current affairs', 'करेंट अफेयर्स': 'current affairs', 'समसामयिक मुद्दे': 'current affairs'}.get(key, key)

@dataclass
class Question:
    stem: str
    marks: int
    words: int
    blocks: list = field(default_factory=list)

@dataclass
class Section:
    id: str
    subject: str
    teacher: str
    label: str
    questions: list
    error: str = ''
    equations: list = field(default_factory=list)

@dataclass
class Source:
    doc: object
    sections: list
    date: str
    series: str
    questions_only: bool = False

    def preview(self):
        return {'date': self.date, 'series': self.series, 'sections': [{'id': s.id, 'subject': s.subject, 'teacher': s.teacher, 'label': s.label, 'group': subject_key(s.subject), 'question_count': len(s.questions), 'marks': sum((q.marks for q in s.questions)), 'error': s.error} for s in ordered_sections(self.sections)]}

def ordered_sections(sections):
    from .pipeline.weekly_rules import subject_priority
    return sorted(sections, key=lambda s: subject_priority(s.subject))

def _questions(blocks, label, answers=True):
    labels = {i: found for i in range(len(blocks)) if (found := label_at(blocks, i))}
    meta_indexes = sorted(labels)
    questions, previous_meta = ([], -1)
    for mi in meta_indexes:
        start = mi
        boundary = max([previous_meta] + [j for j in range(previous_meta + 1, mi) if APPROACH.match(text(blocks[j])) or ANSWER_LABEL.fullmatch(text(blocks[j]))])
        explicit = [j for j in range(boundary + 1, mi + 1) if blocks[j].tag == qn('w:p') and re.match('^\\s*(?:Q(?:uestion)?[\\s.\\d:)]|' + HINDI_Q + ')', text(blocks[j]), re.I)]
        if explicit:
            start = explicit[-1]
            before = next((j for j in range(start - 1, boundary, -1) if text(blocks[j])), None)
            if before is not None and BARE_Q.match(text(blocks[before])) and (not BARE_Q.match(text(blocks[start]))):
                start = before
        else:
            start = mi
            if META.sub('', text(blocks[mi])).strip() == '' or LABEL_ONLY.fullmatch(text(blocks[mi])):
                start = next((j for j in range(mi - 1, previous_meta, -1) if text(blocks[j])), mi)
        stem = dt.clean(' '.join((_stem_text(b) for b in blocks[start:mi + 1] if not (b is not blocks[mi] and BARE_Q.match(text(b))))))
        stem = Q_PREFIX.sub('', stem, count=1)
        stem = re.sub('^Q\\s*\\.\\s+', '', stem)
        m = META.search(stem)
        if m:
            marks, words = (int(m[1]), int(m[2])) if m[1] else (int(m[4]), int(m[3]))
            stem = META.sub('', stem).strip()
        else:
            marks, words = labels[mi]
            stem = SHORT_META.sub('', stem).strip()
            stem = re.sub('\\s*[(\\[]\\s*\\d{2}\\s*M(?:arks?)?\\s*[)\\]]\\s*\\.?$', '', stem, flags=re.I).strip()
        if not stem or marks <= 0 or words <= 0:
            raise ValueError(f'{label}: a question is missing its stem or marks.')
        from .pipeline.weekly_rules import LIMITS
        if len(stem) > LIMITS['max_stem_chars']:
            raise ValueError(f'{label}: question text is too large; check its question and marks boundaries.')
        if questions:
            questions[-1].blocks = blocks[previous_meta + 1:start]
        else:
            first_start = start
        questions.append(Question(stem, marks, words))
        previous_meta = mi
    if questions:
        questions[-1].blocks = blocks[previous_meta + 1:]
        if any((b.tag == qn('w:p') and QUESTION_START.match(text(b)) and (len(text(b)) > 25) or opens_answer(b) for b in blocks[:first_start])):
            raise ValueError(f'{label}: a question before question 1 has no marks label that can be read. Type it as (10 Marks, 150 Words).')
    if not questions:
        raise ValueError(f'{label}: no questions with a words/marks label were found.')
    from .pipeline.weekly_rules import PAGES_FOR_MARKS
    for i, q in enumerate(questions, 1):
        if q.marks not in PAGES_FOR_MARKS:
            raise ValueError(f'{label}, question {i}: {q.marks} marks is not supported – the weekly format has only 10- and 15-mark questions. Fix the label in the doc.')
    for i, q in enumerate(questions, 1):
        if not answers:
            if any((opens_answer(b) for b in q.blocks)):
                continue
            for b in q.blocks:
                numbered = b.tag == qn('w:p') and b.find('./' + qn('w:pPr') + '/' + qn('w:numPr')) is not None
                if (numbered or QUESTION_START.match(text(b))) and len(text(b)) > 25 and (not label_at([b], 0)):
                    raise ValueError(f'{label}, after question {i}: a question was not recognised – "{dt.clean(text(b))[:90]}". Give it a marks label: (10 Marks, 150 Words).')
            continue
        if not any((text(b) and (not APPROACH.match(text(b))) and (not ANSWER_LABEL.fullmatch(text(b))) for b in q.blocks)):
            raise ValueError(f'{label}, question {i}: no model answer was found.')
    for i, q in enumerate(questions, 1):
        started = False
        for k, b in enumerate(q.blocks):
            point = started and b.tag == qn('w:p') and (not ANSWER_OPEN.match(text(b)))
            if opens_answer(b) and (not point):
                if started:
                    before = next((text(x) for x in reversed(q.blocks[:k]) if x.tag == qn('w:p') and text(x)), '')
                    raise ValueError(f'{label}, after question {i}: a question was not recognised – "{dt.clean(before)[:90]}". Give it a marks label: (10 Marks, 150 Words).')
                if ANSWER_OPEN.match(text(b)) and (not ANSWER_LABEL.fullmatch(text(b))):
                    started = True
            elif b.tag == qn('w:p') and text(b):
                started = True
    for q in questions:
        for b in q.blocks:
            if b.tag == qn('w:p') and re.match('^\\s*(?:Q|प्रश्न|प्र)\\s*\\.?\\s*\\d+\\s*[.):]', text(b), re.I):
                raise ValueError(f'{label}: a later question is missing its words/marks label.')
    return questions
APPROACH_HEADING = re.compile('^(?:how\\s+to\\s+approach(?:\\s+the\\s+question)?|approach|core\\s+demand(?:\\s+of\\s+the\\s+question)?|दृष्टिकोण|(?:प्रश्न\\s*की\\s*)?मुख्य\\s*मा[ँं]ग)\\s*:?\\s*$', re.I)
TYPED_BULLET = re.compile('^[\\s●•▪◦■□➢❖✓\\-–]+')

def _box_approach_paragraphs(blocks):
    from docx.oxml import OxmlElement
    out, i = ([], 0)
    while i < len(blocks):
        b = blocks[i]
        if b.tag == qn('w:p') and APPROACH_HEADING.match(text(b)):
            points, j = ([], i + 1)
            while j < len(blocks) and len(points) <= 12 and (blocks[j].tag == qn('w:p')) and (not ANSWER_OPEN.match(text(blocks[j]))) and (not label_at(blocks, j)):
                points.append(blocks[j])
                j += 1
            if points and any((text(x) for x in points)) and (j < len(blocks)) and (blocks[j].tag == qn('w:p')) and ANSWER_OPEN.match(text(blocks[j])):
                tbl, tr, tc = (OxmlElement('w:tbl'), OxmlElement('w:tr'), OxmlElement('w:tc'))
                tbl.append(OxmlElement('w:tblPr'))
                tbl.append(tr)
                tr.append(tc)
                tc.append(copy.deepcopy(b))
                for x in points:
                    if not text(x):
                        continue
                    x = copy.deepcopy(x)
                    for t in x.iter(qn('w:t')):
                        stripped = TYPED_BULLET.sub('', t.text or '')
                        if stripped:
                            t.text = stripped
                            break
                        t.text = ''
                    tc.append(x)
                out.append(tbl)
                i = j
                continue
        out.append(b)
        i += 1
    return out

def _m(node, path):
    el = node.find('/'.join((qn(x) for x in path.split('/'))))
    return None if el is None else el.get(qn('m:val'), '')
ACCENTS = {'̄': 'bar', '̅': 'bar', '¯': 'bar', '‾': 'bar', '̂': 'hat', '^': 'hat', '̃': 'tilde', '~': 'tilde', '̇': 'dot', '̈': 'double-dot', '⃗': 'vector', '→': 'vector'}
ATOM = re.compile('\\d*(?:[.,]\\d+)*%?|(?:[^\\W\\d_]|[ऀ-ॣॱ-ॿ])(?:[^\\W_]|[ऀ-ॣॱ-ॿ])*')
EQUATION_SCRIPT = 'docpilot-script'
SUPERSCRIPTS = str.maketrans('0123456789+-−()n', '⁰¹²³⁴⁵⁶⁷⁸⁹⁺⁻⁻⁽⁾ⁿ')

def _stem_text(block):
    if not any((r.get(EQUATION_SCRIPT) for r in block.iter(qn('w:r')))):
        return text(block)
    block = copy.deepcopy(block)
    runs = [r for r in block.iter(qn('w:r')) if r.get(EQUATION_SCRIPT)]
    while runs:
        vert, same = (runs[0].get(EQUATION_SCRIPT), [runs.pop(0)])
        while runs and runs[0] is same[-1].getnext() and (runs[0].get(EQUATION_SCRIPT) == vert):
            same.append(runs.pop(0))
        value = ''.join((t.text or '' for r in same for t in r.iter(qn('w:t'))))
        if vert == 'superscript' and re.fullmatch('[0-9+\\-−()n]+', value):
            value = value.translate(SUPERSCRIPTS)
        elif vert == 'superscript' or not re.fullmatch('\\w+', value):
            value = ('^' if vert == 'superscript' else '_') + (value if ATOM.fullmatch(value) else f'({value})')
        for r in same:
            for t in r.iter(qn('w:t')):
                t.text, value = (value, '')
    return text(block)

class _Equation:

    def __init__(self, eq):
        self.linear = False
        self.runs = [self._run(*piece) for piece in self._children(eq, None)]

    @staticmethod
    def _run(value, vert, rp):
        r = OxmlElement('w:r')
        rp = copy.deepcopy(rp) if rp is not None else OxmlElement('w:rPr')
        for old in rp.findall(qn('w:vertAlign')):
            rp.remove(old)
        if vert:
            align = OxmlElement('w:vertAlign')
            align.set(qn('w:val'), vert)
            rp.append(align)
            r.set(EQUATION_SCRIPT, vert)
        r.append(rp)
        if value is None:
            r.append(OxmlElement('w:br'))
            return r
        t = OxmlElement('w:t')
        t.text = value
        t.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
        r.append(t)
        return r

    @staticmethod
    def _plain(pieces):
        return ''.join((p[0] or ' ' for p in pieces))

    def _group(self, pieces):
        value = self._plain(pieces).strip()
        scripts = any((p[1] != pieces[0][1] for p in pieces))
        base = self._plain([p for p in pieces if p[1] == pieces[0][1]]).strip() if scripts else value
        if ATOM.fullmatch(base) or self._bracketed(value):
            return pieces
        vert, rp = pieces[0][1:]
        return [('(', vert, rp), *pieces, (')', vert, rp)]

    @staticmethod
    def _bracketed(value):
        if len(value) < 2 or value[0] + value[-1] not in ('()', '[]', '{}'):
            return False
        depth = 0
        for i, c in enumerate(value):
            depth += (c in '([{') - (c in ')]}')
            if depth == 0:
                return i == len(value) - 1
        return False

    def _part(self, node, name, vert):
        el = node.find(qn('m:' + name))
        return self._children(el, vert) if el is not None else []

    def _script(self, node, name, vert, align):
        pieces = self._part(node, name, vert or align)
        if not self._plain(pieces).strip():
            return []
        if vert is None:
            from .pipeline.weekly_rules import LIMITS
            if len(self._plain(pieces)) <= LIMITS['max_script_chars']:
                return pieces
            pieces = self._part(node, name, None)
        self.linear = True
        return [('_' if align == 'subscript' else '^', vert, pieces[0][2]), *self._group(pieces)]

    def _children(self, node, vert):
        out, wrap_next = ([], False)
        for child in node:
            got = self._piece(child, vert)
            if not self._plain(got).strip() and child.tag != qn('m:r'):
                continue
            fraction = child.tag == qn('m:f')
            before, value = (self._plain(out), self._plain(got))
            if fraction and re.search('[\\wऀ-ॿ)\\]}/\\u00f7%]$', before):
                got = self._wrapped(got)
            elif wrap_next and re.match('[\\wऀ-ॿ(\\[{\\u221a\\u2211\\u222b]', value):
                out[last:] = self._wrapped(out[last:])
            if value:
                wrap_next = fraction and (not self._bracketed(self._plain(got)))
                last = len(out)
            out += got
        return out

    @staticmethod
    def _wrapped(pieces):
        vert, rp = pieces[0][1:]
        return [('(', vert, rp), *pieces, (')', vert, rp)]

    def _piece(self, el, vert):
        kind = el.tag.rpartition('}')[2] if isinstance(el.tag, str) else 'Pr'
        if kind.endswith('Pr'):
            return []
        if kind == 'r':
            return self._text(el, vert)
        if kind in ('sSub', 'sSup', 'sSubSup', 'sPre'):
            base = self._part(el, 'e', vert)
            inside = {} if not base else {c.tag for c in el.find(qn('m:e'))}
            if inside & {qn('m:f'), qn('m:rad'), qn('m:nary'), qn('m:func')}:
                grouped = self._wrapped(base) if qn('m:rad') in inside else self._group(base)
                self.linear |= grouped is not base
                base = grouped
            scripts = self._script(el, 'sub', vert, 'subscript') + self._script(el, 'sup', vert, 'superscript')
            return scripts + base if kind == 'sPre' else base + scripts
        if kind in ('oMath', 'e', 'box', 'borderBox', 'ins', 'smartTag', 'sdt', 'sdtContent', 'hyperlink'):
            return self._children(el if el.find(qn('m:e')) is None else el.find(qn('m:e')), vert)
        if kind == 'groupChr':
            body, arrow = (self._part(el, 'e', vert), _m(el, 'm:groupChrPr/m:chr') or '')
            if not re.fullmatch('[←-⇿⟵-⟿]', arrow):
                return body
            self.linear = True
            return [(f' {arrow}', vert, None), *(self._wrapped(body) if self._plain(body).strip() else []), (' ', vert, None)]
        self.linear = True
        rp = next(el.iter(qn('w:rPr')), None)
        mark = lambda value: (value, vert, rp)
        if kind == 'f':
            num, den = (self._part(el, 'num', vert), self._part(el, 'den', vert))
            if not num or not den:
                return num or den
            if _m(el, 'm:fPr/m:type') == 'noBar':
                return [mark('C('), *num, mark(', '), *den, mark(')')]
            return [*self._group(num), mark('/'), *self._group(den)]
        if kind == 'rad':
            inner = self._part(el, 'e', vert)
            degree = self._part(el, 'deg', vert or 'superscript')
            shown = _m(el, 'm:radPr/m:degHide') in (None, '0', 'off', 'false')
            if shown and vert and self._plain(degree).strip():
                return [mark('('), *(self._group(inner) if inner else []), mark(')^(1/'), *degree, mark(')')]
            return [*(degree if shown else []), mark('√'), *(self._group(inner) if inner else [])]
        if kind == 'nary':
            sign = _m(el, 'm:naryPr/m:chr') or '∫'
            body = self._part(el, 'e', vert)
            if re.search('[+\\-\\u2212=]', self._plain(body)):
                body = self._group(body)
            return [mark(sign), *self._script(el, 'sub', vert, 'subscript'), *self._script(el, 'sup', vert, 'superscript'), mark(' '), *body]
        if kind == 'd':
            open_, close, sep = (_m(el, 'm:dPr/m:' + n) for n in ('begChr', 'endChr', 'sepChr'))
            out = [mark('(' if open_ is None else open_)]
            for i, e in enumerate(el.findall(qn('m:e'))):
                out += ([mark(sep or '|')] if i else []) + self._children(e, vert)
            return [p for p in out + [mark(')' if close is None else close)] if p[0] != '']
        if kind == 'func':
            body = self._part(el, 'e', vert)
            return [*self._part(el, 'fName', vert), mark(' '), *(self._group(body) if body else [])]
        if kind in ('limLow', 'limUpp'):
            return self._part(el, 'e', vert) + self._script(el, 'lim', vert, 'subscript' if kind == 'limLow' else 'superscript')
        if kind in ('acc', 'bar'):
            body = self._part(el, 'e', vert)
            name = 'bar' if kind == 'bar' else ACCENTS.get(_m(el, 'm:accPr/m:chr') or '̂', '')
            return [*self._group(body), mark('-' + name)] if body and name else body
        if kind == 'm':
            rows = [[self._children(e, vert) for e in row.findall(qn('m:e'))] for row in el.findall(qn('m:mr'))]
            out = [mark('[')]
            for i, row in enumerate(rows):
                for j, cell in enumerate(row):
                    out += ([mark(', ')] if j else [mark('; ')] if i else []) + cell
            return out + [mark(']')]
        if kind == 'eqArr':
            out = []
            for i, e in enumerate(el.findall(qn('m:e'))):
                line = [(v and v.replace('&', ''), a, p) for v, a, p in self._children(e, vert)]
                out += ([mark(None if el.getparent().tag == qn('m:oMath') else '; ')] if i else []) + line
            return out
        return self._children(el, vert)

    def _text(self, el, vert):
        value = ''.join((x.text or '' if x.tag in (qn('m:t'), qn('w:t')) else ' ' for x in el.iter(qn('m:t'), qn('w:t'), qn('w:br'), qn('w:tab'))))
        value = re.sub('[𝐀-𝟿ℎ\u2061-\u2064]', lambda c: '' if '\u2061' <= c[0] <= '\u2064' else unicodedata.normalize('NFKC', c[0]), value)
        if not value:
            return []
        rp = el.find(qn('w:rPr'))
        style = el.find(qn('m:rPr') + '/' + qn('m:sty'))
        if style is not None and style.get(qn('m:val')) in ('b', 'bi') and (rp is None or rp.find(qn('w:b')) is None):
            rp = copy.deepcopy(rp) if rp is not None else OxmlElement('w:rPr')
            rp.append(OxmlElement('w:b'))
        return [(value, vert, rp)]

def _plain_equations(block):
    changed = []
    for eq in [e for e in block.iter(qn('m:oMath')) if next(e.iterancestors(qn('m:oMath')), None) is None]:
        done = _Equation(eq)
        runs = done.runs
        if runs and eq.getparent().tag == qn('m:oMathPara') and (eq.getprevious() is not None) and (eq.getprevious().tag == qn('w:r')):
            runs.insert(0, _Equation._run(None, None, None))
        if runs and done.linear:
            for near, at, side in ((eq.getprevious(), 0, '\\w$'), (eq.getnext(), len(runs) + 1, '^\\w')):
                if near is not None and near.tag == qn('w:r') and re.search(side, run_text(near)):
                    runs.insert(at, _Equation._run(' ', None, None))
        for r in runs:
            eq.addprevious(r)
        eq.getparent().remove(eq)
        if runs and done.linear:
            line = OxmlElement('w:p')
            line.extend((copy.deepcopy(r) for r in runs))
            changed.append((runs[0], _stem_text(line)))
    for para in list(block.iter(qn('m:oMathPara'))):
        for r in para.findall(qn('w:r')):
            para.addprevious(r)
        para.getparent().remove(para)
    return changed

def read_source(path, answers=True):
    doc = Document(path)
    blocks = [copy.deepcopy(b) for b in dt.block_elements(doc)]
    equations = []
    for block in blocks:
        for node in list(block.iter()):
            if node.getparent() is None:
                continue
            red = node.tag == qn('w:r') and any((x.get(qn('w:val')) == 'red' for x in node.findall('./' + qn('w:rPr') + '/' + qn('w:highlight'))))
            if node.tag in (qn('w:del'), qn('w:moveFrom')) or red:
                node.getparent().remove(node)
        equations += _plain_equations(block)
        for t in block.iter(qn('w:t')):
            if t.text and '\xad' in t.text:
                t.text = t.text.replace('\xad', '')
    blocks = _box_approach_paragraphs(blocks)
    headings = [i for i, b in enumerate(blocks) if is_heading(b) or _opens_subject(blocks, i)]
    if not headings:
        headings = [i for i, b in enumerate(blocks) if b.tag == qn('w:p') and PLAIN_SUBJECT.match(text(b))]
    if not headings:
        raise ValueError('This test has no subject line. Type the subject (for example Modern History) on its own line above Q1, filled orange, then click Read again.')
    stray = next((text(blocks[k]) for k in range(headings[0]) if label_at(blocks, k)), None)
    if stray:
        raise ValueError(f'A question above the first subject line has no subject - "{dt.clean(stray)[:70]}". Type its subject (for example Ethics) on its own line above it, filled orange.')
    front = ' '.join((text(b) for b in blocks[:headings[0]]))
    date = DATE.search(front)
    series = next((text(b) for b in blocks[:headings[0]] if b.tag == qn('w:p') and re.search('\\bsankalp\\b|संकल्प', text(b), re.I)), '')
    sections = []
    teachers = {}
    for b in blocks[:headings[0]]:
        if b.tag != qn('w:tbl'):
            continue
        for row in b.findall(qn('w:tr')):
            cells = row.findall(qn('w:tc'))
            if len(cells) >= 2 and re.search("\\b(?:Sir|Ma[’\\']?am)\\b", text(cells[0]), re.I):
                teachers.setdefault(subject_key(text(cells[1])), set()).add(text(cells[0]))
    for n, start in enumerate(headings):
        label = heading_label(blocks[start]).rstrip(' :')
        teacher = TEACHER.search(label)
        if teacher is None:
            name = re.search('\\s*\\(([^()]+)\\)\\s*$', label)
            if name and subject_key(label[:name.start()]) in ('environment', 'science tech', 'economy', 'current affairs') and re.search('[A-Za-z]', name[1]) and (not re.match('(?i)^(part|unit|paper|chapter|section|prelims|mains|modern|ancient|medieval|world|indian)\\b', name[1])):
                teacher = name
        subject = label[:teacher.start()].strip() if teacher else label
        named = ''
        nested = None if teacher else re.match("^(.*?)\\(\\s*([^()]*\\b(?:sir|ma[’']?am)\\b[^()]*?)\\s*\\([^()]*\\)\\s*\\)\\s*$", label, re.I)
        if nested and nested[1].strip():
            subject, named = (nested[1].strip(), nested[2].strip())
        elif teacher is None:
            m = re.search("(?:\\bby\\s+)?\\b([A-Z][a-z]+)\\s+(?i:sir|ma[’']?am)\\b", label)
            if m:
                at = m.start()
                first = re.search('\\b([A-Z][a-z]+)\\s+$', label[:at])
                if first and (not m[0].startswith('by')) and (not SUBJECT_WORD.search(first[1])):
                    at = first.start(1)
                name = label[at:m.end()].removeprefix('by ').strip()
                rest = label[:at] + ' ' + label[m.end():]
                year = re.search('20\\d\\d', rest)
                batch = re.split('(?i)\\b(?:sankalp|pinnacle|titan|prarambh|srijan)\\b|\\s\\d+\\.\\d+\\b|,', rest)[0]
                if SUBJECT_WORD.search(batch):
                    rest = batch
                rest = dt.clean(re.sub('\\(.*?\\)|\\b20\\d\\d\\b|\\bsankalp\\b', ' ', rest, flags=re.I)).strip(' -–:()_')
                if rest and len(rest) <= 60:
                    subject = rest
                    named = name + (f' {year[0]}' if year else '')
        if teacher is None and (not named):
            dash = re.fullmatch('(.{2,60}?)\\s*[-–—]\\s*([A-Za-z][A-Za-z.]*(?:\\s+[A-Za-z][A-Za-z.]*){0,3})', label)
            if dash and (not SUBJECT_WORD.search(dash[2])) and (not re.match('(?i)(part|unit|paper|chapter|section|prelims|mains|set|test)\\b', dash[2])):
                subject, named = (dash[1].strip(), dash[2].strip())
        if subject_key(subject) == 'current affairs':
            subject = 'Current Affairs'
        elif subject_key(subject) == 'science tech':
            subject = 'Science & Technology'
        elif re.sub('[^a-z]', '', subject.lower()) in ('eco', 'env'):
            subject = {'eco': 'Economy', 'env': 'Environment'}[re.sub('[^a-z]', '', subject.lower())]
        end = headings[n + 1] if n + 1 < len(headings) else len(blocks)
        content = blocks[start + 1:end]
        trail = len(content)
        while trail and content[trail - 1].tag == qn('w:p') and (not text(content[trail - 1]) or BARE_Q.match(text(content[trail - 1]))):
            trail -= 1
        if any((BARE_Q.match(text(b)) for b in content[trail:])):
            content = content[:trail]
        first = next((b for b in content if text(b)), None)
        standalone = text(first) if first is not None else ''
        teacher_name = teacher[1] or (teacher[2] if teacher.lastindex > 1 else '') if teacher else ''
        teacher_name = re.sub('^(Teacher|Faculty)\\s*:\\s*', '', teacher_name, flags=re.I)
        teacher_name = (teacher_name or named).strip()
        names = teachers.get(subject_key(subject), set())
        if not teacher_name and len(names) == 1:
            teacher_name = next(iter(names))
        if not teacher_name and len(standalone) < 100 and re.fullmatch("(?:Teacher\\s*:\\s*)?.+\\b(?:Sir|Ma[’\\']?am)", standalone, re.I):
            teacher_name = re.sub('^Teacher\\s*:\\s*', '', standalone, flags=re.I)
            content = content[content.index(first) + 1:]
        signature = '\n'.join((text(b) for b in blocks[start:end]))
        from lxml import etree
        media_digest = hashlib.sha256(b''.join((rel.target_part.blob for rel in doc.part.rels.values() if not rel.is_external and 'image' in rel.reltype))).hexdigest()
        signature += ''.join((etree.tostring(b, encoding='unicode') for b in blocks[start:end])) + media_digest
        sid = hashlib.sha256(f'{n}\n{signature}'.encode()).hexdigest()[:24]
        try:
            sections.append(Section(sid, subject, teacher_name, label, _questions(content, label, answers)))
            inside = {r for b in content for r in b.iter(qn('w:r'))}
            sections[-1].equations = [shown for r, shown in equations if r in inside]
        except ValueError as exc:
            sections.append(Section(sid, subject, teacher_name, label, [], str(exc)))
    if all((s.error for s in sections)):
        if answers and all(('no model answer was found' in s.error for s in sections)):
            raise ValueError('This tab has questions only, with no model answers. Click "Questions Only" at the top of the form, then read it again.')
        raise ValueError(sections[0].error)
    return Source(doc, sections, full_date(date[1]) if date else '', series, not answers)

def select_sections(source, ids):
    if not isinstance(ids, list) or not ids or any((not isinstance(i, str) for i in ids)):
        raise ValueError('Select at least one subject and its teacher.')
    if len(set(ids)) != len(ids):
        raise ValueError('A subject section was selected twice.')
    found = {s.id: s for s in source.sections}
    if any((i not in found for i in ids)):
        raise ValueError('The source changed. Read its subjects again before queuing.')
    chosen = ordered_sections([found[i] for i in ids])
    for s in chosen:
        if s.error:
            raise ValueError(s.error)
    seen = set()
    for s in chosen:
        key = subject_key(s.subject)
        if key in seen:
            raise ValueError(f'Choose one teacher/version for {s.subject}.')
        seen.add(key)
    from .pipeline.weekly_rules import PAGES_FOR_MARKS, LIMITS
    questions = [q for s in chosen for q in s.questions]
    if len(questions) > LIMITS['max_questions']:
        raise ValueError('This weekly test exceeds 200 questions. Split it into separate tests.')
    if any((q.marks not in PAGES_FOR_MARKS for q in questions)):
        raise ValueError('The weekly reference supports 10- and 15-mark questions only.')
    return chosen
WEEKLY_TITLE = re.compile('(?:weekly\\s+test|\\bWT)\\s*[-:–]?\\s*\\(?\\s*\\d{1,2}[-/.]\\d{1,2}[-/.](?:20\\d{2}|\\d{2})(?!\\d)\\s*\\)?', re.I)
TITLE_LINE = re.compile('^\\s*(?:weekly\\s+test|WT)\\s*[-:]?\\s*\\(?\\s*\\d{1,2}[-/.]\\d{1,2}[-/.](?:20\\d{2}|\\d{2})(?!\\d)', re.I)
NUMBERED_TITLE = re.compile('^\\s*(?:weekly\\s+test|WT)\\s*[-:–]?\\s*(?:no\\.?\\s*)?\\d{1,3}\\s*[:.]?\\s*$', re.I)
NUMBERED_HEAD = re.compile('^\\s*(?:weekly\\s+test|WT)\\s*[-:–]?\\s*(?:no\\.?\\s*)?(\\d{1,3})(?!\\d)(?:\\s*[-:–—(|,]\\s*[^\\d].{0,60})?\\s*$', re.I)
NUMBERED_DATED_TITLE = re.compile('^\\s*(?:weekly\\s+test|WT)\\s*[-:–]?\\s*(?:no\\.?\\s*)?\\d{1,3}\\s*[-:–]?\\s*\\(?\\s*\\d{1,2}[-/.]\\d{1,2}[-/.](?:20\\d{2}|\\d{2})\\s*\\)?\\s*[:.]?\\s*$', re.I)

def _title_of(chunk):
    filled = [b for b in chunk if text(b)][:12]
    for b in filled:
        m = WEEKLY_TITLE.search(text(b))
        if m:
            return (b, m[0])
    for b in filled:
        if b.tag == qn('w:p') and (NUMBERED_TITLE.match(text(b)) or NUMBERED_DATED_TITLE.match(text(b))):
            return (b, text(b).strip().rstrip(':.').strip())
    for b in filled:
        m = b.tag == qn('w:p') and len(text(b)) <= 100 and NUMBERED_HEAD.match(text(b))
        if m:
            return (b, f'Weekly Test {m[1]}')
    return (None, '')

def _section_break(el):
    return el.tag == qn('w:p') and el.find('./' + qn('w:pPr') + '/' + qn('w:sectPr')) is not None

def _page_break(el):
    return _section_break(el) or (el.tag == qn('w:p') and any((br.get(qn('w:type')) == 'page' for br in el.iter(qn('w:br')))))

def _test_title(el):
    return el.tag == qn('w:p') and len(text(el)) <= 100 and bool(TITLE_LINE.match(text(el)))

def _numbered_title(el):
    return el.tag == qn('w:p') and len(text(el)) <= 100 and bool(NUMBERED_HEAD.match(text(el)))

def _split_numbered(blocks, ranges):
    out = []
    for start, end in ranges:
        at = [i for i in range(start, end) if _numbered_title(blocks[i])]
        if len(at) < 2:
            out.append((start, end))
            continue
        cuts = [start] + at[1:] + [end]
        out.extend(zip(cuts, cuts[1:]))
    return out

def doc_parts(path):
    blocks = dt.block_elements(Document(path))
    titled = any((_test_title(b) for b in blocks))
    ranges, start, has_title = ([], 0, False)
    for i, b in enumerate(blocks):
        if titled and _test_title(b):
            if has_title and any((text(x) for x in blocks[start:i])):
                ranges.append((start, i))
                start = i
            has_title = True
        if _section_break(b) if titled else _page_break(b):
            ranges.append((start, i + 1))
            start, has_title = (i + 1, False)
    ranges.append((start, len(blocks)))
    ranges = _split_numbered(blocks, ranges)
    parts = []
    for start, end in ranges:
        chunk = blocks[start:end]
        if not any((text(b) for b in chunk)):
            continue
        at = [j for j, b in enumerate(chunk) if is_heading(b) or _opens_subject(chunk, j)] or [j for j, b in enumerate(chunk) if b.tag == qn('w:p') and PLAIN_SUBJECT.match(text(b))]
        headings = [heading_label(chunk[j]).rstrip(' :') for j in at]
        _, title = _title_of(chunk)
        loose = any((label_at(chunk, k) for k in range(at[0] if at else len(chunk))))
        parts.append({'part': len(parts), 'start': start, 'end': end, 'label': f'Tab {len(parts) + 1}' + (f': {title}' if title else ''), 'subjects': headings, 'loose': loose, 'titled': bool(title)})

    def one_subject(qna_is_ca):
        named = {}
        for p in parts:
            for h in p['subjects']:
                key = _subject_only(h, qna_is_ca)
                if key != 'current affairs':
                    named.setdefault(key, (h, p['part']))
        return next(iter(named.values())) if len(named) == 1 else None
    shared, titled_only = (one_subject(False), False)
    if shared is None:
        shared, titled_only = (one_subject(True), True)
    if shared:
        heading, source = shared
        for p in parts:
            if (not p['subjects'] or p['loose']) and (p['titled'] or not titled_only):
                p['shared_subject'] = heading
                p['subjects'] = [f'{heading} (as in Tab {source + 1})'] + p['subjects']
    for p in parts:
        del p['loose'], p['titled']
    return parts

def _subject_only(heading, qna_is_ca=False):
    bare = TEACHER.sub('', heading).strip(' -–:')
    key = subject_key(re.split('\\s*[-–—|]\\s*', bare)[0] or bare)
    if not qna_is_ca:
        return key
    tail = re.sub('\\s+(?:mains\\s+)?(?:qna|qa|q\\s*&\\s*a)$', '', key)
    return 'current affairs' if subject_key(tail) == 'current affairs' else key

def write_part(path, part, dest):
    doc = Document(path)
    blocks = dt.block_elements(doc)
    for i, b in enumerate(blocks):
        if not part['start'] <= i < part['end'] and b.getparent() is not None:
            b.getparent().remove(b)
    for br in list(blocks[part['end'] - 1].iter(qn('w:br'))):
        if br.get(qn('w:type')) == 'page':
            br.getparent().remove(br)
    if part.get('shared_subject'):
        _add_subject_line(blocks[part['start']:part['end']], part['shared_subject'])
    doc.save(dest)

def _add_subject_line(chunk, heading):
    from docx.oxml import OxmlElement
    head = OxmlElement('w:p')
    ppr = OxmlElement('w:pPr')
    shd = OxmlElement('w:shd')
    shd.set(qn('w:val'), 'clear')
    shd.set(qn('w:color'), 'auto')
    shd.set(qn('w:fill'), 'FF9900')
    ppr.append(shd)
    head.append(ppr)
    run = OxmlElement('w:r')
    t = OxmlElement('w:t')
    t.text = heading
    run.append(t)
    head.append(run)
    title, _ = _title_of(chunk)
    if title is not None and title.tag == qn('w:p'):
        title.addnext(head)
    else:
        chunk[0].addprevious(head)
