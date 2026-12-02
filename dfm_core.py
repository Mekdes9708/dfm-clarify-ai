"""DFM -> reviewed XLSForm -> XForm XML. Never silently discard unclear instructions.

This module does NOT call an LLM. The optional, local Ollama interpretation step
lives in local_ai.py; all model suggestions are checked against these rules.
"""
from __future__ import annotations

from dataclasses import dataclass, asdict
from io import BytesIO
from collections import defaultdict
import re
import unicodedata

from openpyxl import Workbook, load_workbook


HEADERS = {
    'sid': ('id',),
    'label': ('question', 'question libelle', 'question label'),
    'qid': ('question id', 'id question'),
    'qtype': ('question type', 'type de question'),
    'choices': ('choice options values for multiple choice or checkbox questions', 'choice values choix multiple checkbox'),
    'display': ('display condition', 'condition daffichage'),
    'constraint': ('validation condition', 'condition de validation'),
    'calculation': ('calculation', 'calcul'),
    'required': ('required', 'requis'),
    'hint': ('hint message', 'infobulle'),
    'comment': ('comment', 'comments', 'reviewer note', 'notes for programmer'),
}
VALID_TYPES = {'text', 'integer', 'decimal', 'date', 'time', 'select_one',
               'select_multiple', 'note', 'calculate', 'geopoint', 'image',
               'begin_group', 'begin_repeat'}

def norm(s):
    return re.sub(r'[^a-z0-9]+', ' ', unicodedata.normalize('NFKD', str(s or '')).encode('ascii','ignore').decode().lower()).strip()


def safe_name(s):
    s = re.sub('[^a-zA-Z0-9_]+', '_', str(s or '').strip()).strip('_').lower()
    if not s or not s[0].isalpha():
        s = 'q_' + s
    return s[:80]


def field_header(name):
    key = norm(name)
    if not key:
        return None
    for field, patterns in HEADERS.items():
        if key in [norm(p) for p in patterns]:
            return field
    if key.startswith('choice options') or key.startswith('choice values'):
        return 'choices'
    return None


@dataclass
class Question:
    row: int
    sid: str
    qid: str
    label: str
    qtype: str
    choices: str = ''
    display: str = ''
    constraint: str = ''
    calculation: str = ''
    required: str = ''
    hint: str = ''
    comment: str = ''


@dataclass
class Issue:
    key: str
    row: int
    field: str
    source: str
    reason: str
    suggested: dict | None = None
    candidates: list | None = None


def sheet_options(data: bytes):
    wb = load_workbook(BytesIO(data), read_only=True, data_only=True)
    return [n for n in wb.sheetnames if 'dfm' in n.lower() or 'dmf' in n.lower() or 'form' in n.lower()]


def load_questions(data: bytes, sheet: str):
    wb = load_workbook(BytesIO(data), read_only=True, data_only=True)
    ws = wb[sheet]
    ws.reset_dimensions()
    iterator = ws.iter_rows(values_only=True)
    header = next(iterator)
    indices = {}
    for i, raw in enumerate(header):
        field = field_header(raw)
        if field and field not in indices:
            indices[field] = i
    missing = set(['sid','label','qid','qtype']) - set(indices)
    if missing:
        raise ValueError(f"Cannot locate required header columns: {', '.join(sorted(missing))}. Select the real DFM sheet.")
    questions=[]
    for n, values in enumerate(iterator, 2):
        def v(field):
            ix = indices.get(field)
            if ix is None or ix >= len(values) or values[ix] is None:
                return ''
            return str(values[ix]).strip()
        q = Question(row=n, **{k:v(k) for k in Question.__dataclass_fields__ if k != 'row'})
        if any([q.sid,q.qid,q.label,q.qtype,q.display,q.constraint,q.calculation]):
            questions.append(q)
    if not questions:
        raise ValueError('The selected sheet has no question rows.')
    return questions


def map_type(s):
    x = norm(s)
    if x.startswith('group lv') or x.startswith('group level'):
        return 'begin_group'
    return {
        'text':'text','integer':'integer','decimal':'decimal',
        'date':'date','time':'time','multiple choice':'select_one',
        'single choice':'select_one','checkbox':'select_multiple',
        'hidden value':'calculate','calculation':'calculate',
        'label':'note','note':'note', 'gps':'geopoint', 'geopoint':'geopoint',
        'photo':'image','image':'image', 'repeat group':'begin_repeat',
        'yes no':'select_one','yes or no':'select_one',
        'select one':'select_one','single select':'select_one','single selection':'select_one',
        'select multiple':'select_multiple','multi select':'select_multiple',
        'multiple selection':'select_multiple','multiple selections':'select_multiple',
        'whole number':'integer','number whole':'integer','numeric integer':'integer',
        'decimal number':'decimal',
    }.get(x)


def parse_choice_labels(raw):
    txt = str(raw or '').strip()
    if not txt:
        return []
    # Only split clearly delimited choices. Never guess broad phrases.
    if txt.lower() in ('yes no','yes / no'):
        return ['Yes','No']
    if '\n' in txt:
        parts = txt.splitlines()
    elif ';' in txt:
        parts = txt.split(';')
    else:
        parts = [txt]
    labels=[]
    for p in parts:
        p = re.sub(r'^\s*(?:[-•*]|\d+[.)])\s*','',p).strip()
        if p and p not in ('-', '—'):
            labels.append(p)
    return labels


def get_refs(questions):
    by_id=defaultdict(list);by_qid=defaultdict(list);by_row={}
    for q in questions:
        if q.sid:
            by_id[norm(q.sid)].append(q)
        if q.qid:
            by_qid[norm(q.qid)].append(q)
        by_row[q.row]=q
    return by_id,by_qid,by_row


def find_ref(token, questions):
    """Never resolve duplicated IDs or notes/groups as numeric/choice references."""
    by_id, by_qid, by_row = get_refs(questions)
    t = str(token or '').strip().strip(' .,()')
    is_row = re.fullmatch(r'(?:excel\s*)?(?:row\s*#?\s*|if\s*)(\d+)',t,re.I)
    if is_row:
        matches = [by_row[int(is_row.group(1))]] if int(is_row.group(1)) in by_row else []
    else:
        matches = by_id.get(norm(t)) or by_qid.get(norm(t)) or []
    if len(matches) != 1:
        return None, ('Reference missing' if not matches else 'Reference matches multiple rows'), matches
    q = matches[0]
    if map_type(q.qtype) in ('begin_group','note','begin_repeat') or not map_type(q.qtype):
        return None, 'Reference points to a header, label, or unsupported type', [q]
    return q, '', matches


def display_match(txt):
    """Conservative extraction of simple human-written equality instructions."""
    s = ' '.join(str(txt).strip().replace('“','"').replace('”','"').replace('’',"'").split())
    s = re.sub(r'^(?:only\s+)?(?:displayed|display|shown|show|visible|ask)\s+(?:(?:this|the)\s+question\s+)?(?:only\s+)?(?:if|when)\s+','',s,flags=re.I)
    s = re.sub(r'^(?:only\s+)?(?:if|when)\s+','',s,flags=re.I)
    s = re.sub(r'^(?:the\s+)?(?:response|answer)\s+(?:(?:to|for)\s+)?','',s,flags=re.I)
    # Plain refs with = or is; accept trailing punctuation.
    m = re.fullmatch(r'([A-Za-z][A-Za-z0-9_\-]*|(?:row\s*\d+))\s*(?:=|==|is|equals|was)\s*["\']?(.+?)["\']?\s*\.?',s,re.I)
    if not m:
        # 'response f21 yes' phrasing
        m = re.fullmatch(r'(?:the\s+)?(?:response|answer)\s+(?:to\s+|for\s+)?([A-Za-z][\w-]*)\s+["\']?(.+?)["\']?',s,re.I)
    if not m:
        return None
    ref = m.group(1).strip()
    val = m.group(2).strip().strip(' ."\'')
    if not val or any(op in val.lower() for op in (' and ', ' or ', ' not ', 'if ')):
        return None
    return {'op':'equals','ref':ref,'value':val}


def allowed_choice_code(label):
    text = norm(label)
    return safe_name(text)


def codes_for_question(q):
    labels = parse_choice_labels(q.choices)
    seen = set()
    result=[]
    for label in labels:
        base = allowed_choice_code(label)
        code = base
        n=2
        while code in seen:
            code=f'{base}_{n}';n+=1
        seen.add(code)
        result.append((label,code))
    return result


def validate_display(spec, qs, target_row=None):
    if spec.get('op') != 'equals':
        return None, 'Only equality conditions are supported in automatic mode.'
    ref = spec.get('ref','')
    q,why,refs=find_ref(ref,qs)
    if q is None:
        return None, why
    if target_row is not None and q.row >= target_row:
        return None, (f'Display logic must reference an earlier question: source row {q.row} '
                      f'is not before target row {target_row}.')
    t=map_type(q.qtype)
    value = str(spec.get('value','')).strip()
    if t in ('select_one','select_multiple'):
        choices=codes_for_question(q)
        matches=[code for label,code in choices if norm(label)==norm(value) or norm(code)==norm(value)]
        # Deliberate singular/plural is not assumed because it may change meaning.
        if len(matches)!=1:
            return None, f"'{value}' does not exactly match one of the referenced question's answer choices."
        op='selected' if t == 'select_multiple' else 'equals'
        return {'op':op,'ref_qid':q.qid,'ref_row':q.row,'value':matches[0]},''
    if t in ('text','integer','decimal','date','time','calculate'):
        if not value:
            return None, 'Missing comparison value'
        if t in ('integer','decimal') and not re.fullmatch(r'-?\d+(?:\.\d+)?', value):
            return None, 'Numeric reference requires a numeric comparison'
        return {'op':'equals','ref_qid':q.qid,'ref_row':q.row,'value':value,'numeric':t in ('integer','decimal')},''
    return None, f'Unsupported reference type {t}'


def _number_literal(raw):
    """Read an unambiguous small number written as digits or English words.

    Intentionally limited to numbers below 10,000. Unsupported prose returns
    None, so the form designer is asked rather than receiving a guessed rule.
    """
    value = str(raw or '').strip().lower().strip(' .,:;')
    if re.fullmatch(r'-?\d+(?:\.\d+)?', value):
        return value
    value = value.replace('-', ' ')
    value = re.sub(r'\s+', ' ', value).strip()
    ones = {'zero':0,'one':1,'two':2,'three':3,'four':4,'five':5,
            'six':6,'seven':7,'eight':8,'nine':9,'ten':10,'eleven':11,
            'twelve':12,'thirteen':13,'fourteen':14,'fifteen':15,
            'sixteen':16,'seventeen':17,'eighteen':18,'nineteen':19}
    tens = {'twenty':20,'thirty':30,'forty':40,'fifty':50,'sixty':60,
            'seventy':70,'eighty':80,'ninety':90}
    def under_100(tokens):
        if len(tokens)==1:
            if tokens[0] in ones:return ones[tokens[0]]
            if tokens[0] in tens:return tens[tokens[0]]
        if len(tokens)==2 and tokens[0] in tens and tokens[1] in ones and 1<=ones[tokens[1]]<=9:
            return tens[tokens[0]] + ones[tokens[1]]
        return None
    parts=value.split()
    if not parts:return None
    if parts[0]=='minus':
        v=_number_literal(' '.join(parts[1:]))
        return str(-int(v)) if v is not None and re.fullmatch(r'\d+',v) else None
    if 'hundred' in parts:
        ix=parts.index('hundred')
        if ix!=1 or parts[0] not in ones or not 1<=ones[parts[0]]<=9:return None
        rest=parts[ix+1:]
        if rest and rest[0]=='and':rest=rest[1:]
        rem=under_100(rest) if rest else 0
        return str(ones[parts[0]]*100+rem) if rem is not None else None
    total=under_100(parts)
    return str(total) if total is not None else None


def parse_constraint(text, question_type):
    """Interpret common English numeric limits regardless of case or spacing."""
    original=str(text or '').strip()
    s=' '.join(original.replace('\u2265','>=').replace('\u2264','<=').split()).casefold().rstrip('.;')
    if not s:return None
    if re.fullmatch(r'\.?\s*<=\s*today\(\)',s):
        return {'op':'on_or_before_today'} if question_type == 'date' else None
    if question_type not in ('integer','decimal'):
        return None

    # "Only numbers from zero to one hundred", "BETWEEN 0 AND 100",
    # "The value must be between twenty and thirty five", etc.
    lead = r'(?:only\s+)?(?:(?:the\s+)?(?:number|numbers|value|values|age|count|amount)\s+)?(?:(?:must|should|can)\s+be\s+)?'
    bounds = re.fullmatch(lead+r'(?:from|between)\s+(.+?)\s+(?:to|and|through)\s+(.+?)(?:\s+inclusive)?',s,re.I)
    if bounds:
        lo,hi=_number_literal(bounds.group(1)),_number_literal(bounds.group(2))
        if lo is not None and hi is not None and float(lo)<=float(hi):
            return {'op':'between','lower':lo,'upper':hi}
        return None
    # Existing explicit XPath syntax, numeric comparisons and short English.
    pair = re.fullmatch(r'\.?\s*>=\s*(-?\d+(?:\.\d+)?)\s+and\s+\.?\s*<=\s*(-?\d+(?:\.\d+)?)',s)
    if pair:
        lo,hi=pair.group(1),pair.group(2)
        return {'op':'between','lower':lo,'upper':hi} if float(lo)<=float(hi) else None
    one=re.fullmatch(r'\.?\s*(>=|<=|>|<)\s*(-?\d+(?:\.\d+)?)',s)
    if one:return {'op':'compare','sign':one.group(1),'value':one.group(2)}
    short=re.fullmatch(lead+r'(non\s*negative|not\s+negative|zero\s+or\s+(?:more|greater)|no\s+less\s+than\s+zero|at\s+least\s+zero)',s)
    if short:return {'op':'compare','sign':'>=','value':'0'}
    comp=re.fullmatch(lead+r'(at\s+least|not\s+less\s+than|minimum\s+of|at\s+most|not\s+more\s+than|maximum\s+of|greater\s+than|less\s+than)\s+(.+)',s)
    if comp:
        v=_number_literal(comp.group(2))
        signs={'at least':'>=','not less than':'>=','minimum of':'>=',
               'at most':'<=','not more than':'<=','maximum of':'<=',
               'greater than':'>','less than':'<'}
        if v is not None:
            return {'op':'compare','sign':signs[comp.group(1)],'value':v}
    return None


def calculation_suggestion(q, qs):
    """Draft a REVIEW-REQUIRED sum from nearby numeric question labels.

    Understand common natural language ("add male members across all age
    groups") without relying on the calculation ID prefix. Never silently
    compile a guessed formula. Unknown/ambiguous categories stay unresolved.
    """
    source = norm(q.calculation)
    if not source or not any(x in source.split() for x in ('sum', 'add', 'adds', 'adding', 'total')):
        return None
    # Limit interpretation to the current DFM section. Do not reach into an
    # unrelated earlier section just because it has a "male" field.
    group_starts = [x.row for x in qs if x.row < q.row and map_type(x.qtype) in ('begin_group', 'begin_repeat')]
    start = max(group_starts) if group_starts else 0
    numeric = [x for x in qs if start < x.row < q.row and x.qid
               and map_type(x.qtype) in ('integer', 'decimal')]
    calcs = [x for x in qs if start < x.row < q.row and x.qid
             and map_type(x.qtype) == 'calculate']
    is_subtotal = ('subtotal' in source or 'male and female' in source or
                   ('total household' in source and 'male' not in source and 'female' not in source))
    if is_subtotal:
        males = [x for x in calcs if 'male' in norm(x.label).split() and 'female' not in norm(x.label).split()]
        females = [x for x in calcs if 'female' in norm(x.label).split()]
        candidates = [males[-1], females[-1]] if len(males) == 1 and len(females) == 1 else []
        # Also cover "Add up male and female participants": exactly one
        # numeric input for each sex with the matching subject in its label.
        if not candidates and 'male and female' in source:
            subject_words=set(source.split()) & {'participants','members','children','students','people'}
            if subject_words:
                matching=[x for x in numeric if subject_words & set(norm(x.label).split())]
                male=[x for x in matching if 'male' in norm(x.label).split() and 'female' not in norm(x.label).split()]
                female=[x for x in matching if 'female' in norm(x.label).split()]
                if len(male)==1 and len(female)==1:
                    candidates=[male[0],female[0]]
    elif 'female' in source.split():
        candidates = [x for x in numeric if 'female' in norm(x.label).split()
                      and not ('total' in norm(x.label).split() or 'subtotal' in norm(x.label).split())]
    elif 'male' in source.split():
        candidates = [x for x in numeric if 'male' in norm(x.label).split()
                      and 'female' not in norm(x.label).split()
                      and not ('total' in norm(x.label).split() or 'subtotal' in norm(x.label).split())]
    else:
        return None
    if not 2 <= len(candidates) <= 20:
        return None
    # A duplicate question ID is not a resolvable field reference. The
    # underlying validate_calculation step will also verify every candidate.
    if len({norm(x.qid) for x in candidates}) != len(candidates):
        return None
    return {'op':'sum', 'refs':[x.qid for x in candidates], 'review_required':True}


def calculation_preview(spec, qs):
    """Return the exact source fields behind a proposed sum for the UI."""
    if not spec or spec.get('op') != 'sum':
        return []
    rows=[]
    for token in spec.get('refs',[]):
        q, reason, _ = find_ref(token, qs)
        if q is None:
            return []
        rows.append({'Excel row':q.row,'Source ID':q.sid,'Question':q.label,
                     'Variable':q.qid})
    return rows


def validate_calculation(spec,qs,target):
    if spec.get('op') not in ('sum',):
        return None,'Calculation type is not supported by the deterministic compiler'
    refs=spec.get('refs',[])
    if not refs or not isinstance(refs,list):return None,'Calculation needs at least one source question'
    found=[]
    for token in refs:
        src,why,_=find_ref(token,qs)
        if src is None:return None, f'{token}: {why}'
        if src.row>=target.row:return None,'Calculation references the same or a later row (possible circular/forward dependency)'
        if map_type(src.qtype) not in ('integer','decimal','calculate'):
            return None, f'{token} is not a numeric or calculated field'
        if src.qid not in found: found.append(src.qid)
    if target.qid in found:return None,'Calculation is self-referential'
    return {'op':'sum','refs':found,'ref_rows':[find_ref(x,qs)[0].row for x in refs]},''


def row_candidates(qs, problem_row, limit=12):
    """Near source row first and share explicit IDs in context."""
    near=sorted([q for q in qs if q.qid and q.row != problem_row and map_type(q.qtype) not in ('note','begin_group')],key=lambda q: abs(q.row-problem_row))[:limit]
    return [{'row':x.row, 'id':x.sid, 'qid':x.qid, 'question':x.label[:110], 'type':x.qtype} for x in near]


def display_source_candidates(qs, target_row, instruction, limit=15):
    """Eligible *earlier* questions with compatible literal response choices.

    Unlike a nearest-row selector, this rejects notes, groups, future rows and
    numeric questions for a Yes/No condition. It orders candidates by label
    context, but never silently applies the first match.
    """
    target=next((q for q in qs if q.row==target_row),None)
    if target is None:return []
    draft=display_match(instruction)
    expected=str((draft or {}).get('value','')).strip()
    if not expected:return []
    context=norm(target.label).split()
    # If a designer referenced a label row, its text can give clues, but it
    # cannot itself become a referenced question.
    ref=str((draft or {}).get('ref',''))
    raw_row=re.fullmatch(r'(?:excel\s*)?row\s*(\d+)',ref,re.I)
    if raw_row:
        note=next((q for q in qs if q.row==int(raw_row.group(1))),None)
        if note and map_type(note.qtype)=='note': context+=norm(note.label).split()
    stop={'the','a','an','about','for','to','was','is','with','and','at','which','what',
          'your','this','these','are','it','do','did','you','question','before','asking',
          'read','note','most','please'}
    context=set(context)-stop
    # A commented correction is only a hint and must be actively confirmed.
    comment_hint=re.search(r'\bclarify\s+([a-z][a-z0-9_\-]*)\s*=\s*([a-z][a-z0-9_\-]*)',
                            target.comment,re.I)
    candidates=[]
    for q in qs:
        if q.row>=target_row or not q.qid:continue
        t=map_type(q.qtype)
        matching=[]
        if t in ('select_one','select_multiple'):
            matching=[(label,code) for label,code in codes_for_question(q)
                      if norm(label)==norm(expected) or norm(code)==norm(expected)]
            if not matching:continue
        elif t in ('integer','decimal'):
            if not re.fullmatch(r'-?\d+(?:\.\d+)?',expected):continue
        elif t in ('text','date','time'):
            # A Yes/No comparison belongs to a question with enumerated Yes/No
            # answers. Free text permits arbitrary input, but is not a safe
            # suggested replacement for a broken Yes/No choice reference.
            if norm(expected) in ('yes','no','true','false'):continue
        else:continue
        common=context & (set(norm(q.label).split())-stop)
        score=10*len(common)+ 1/(1+abs(target_row-q.row))
        if comment_hint and norm(comment_hint.group(1)) in (norm(q.sid),norm(q.qid)) \
                and norm(comment_hint.group(2))==norm(expected):
            score+=30
        candidates.append({'row':q.row,'sid':q.sid,'qid':q.qid,'label':q.label,
                           'type':t,'expected':expected,'matching_choices':matching,
                           'reason':('Shared terms: '+', '.join(sorted(common))) if common else 'Compatible earlier question',
                           'score':score})
    # Prefer the question type that explicitly contains the requested choice.
    # Do not offer arbitrary text questions as equally plausible alternatives.
    if any(x['type'] in ('select_one','select_multiple') for x in candidates):
        candidates=[x for x in candidates if x['type'] in ('select_one','select_multiple')]
    candidates.sort(key=lambda x:(-x['score'],x['row']))
    return candidates[:limit]


def _comment_proposal(q, field):
    """Extract explicitly documented repair hints, NEVER silently apply them."""
    note=str(q.comment or '').strip()
    if not note:return None
    if field == 'qid':
        m=re.search(r'(?:blank\s+question\s+id|duplicate\s+(?:normalized\s+)?question\s+id)\s*:\s*(?:clarify\s+)?([A-Za-z][A-Za-z0-9_]*)',note,re.I)
        if m:return {'op':'set','value':safe_name(m.group(1))}
    if field == 'choices':
        m=re.search(r'(?:choices|options)\s+missing\s*:\s*(.+)',note,re.I)
        if m:
            raw=m.group(1).strip().rstrip('.')
            values=parse_choice_labels(raw)
            if len(values)>=2:return {'op':'set','value':'\n'.join(values)}
    return None


def _choice_disambiguation(draft, qs, target_row=None):
    """For a repeated source ID, propose a uniquely matching answer-bearing row.

    This is only a reviewable proposal, not an automatically accepted rule.
    """
    token=draft.get('ref','')
    q,why,candidates=find_ref(token,qs)
    if q is not None or 'multiple' not in why:return None
    possibilities=[]
    for cand in candidates:
        t=map_type(cand.qtype)
        if t not in ('select_one','select_multiple'):continue
        vals=codes_for_question(cand)
        if any(norm(x)==norm(draft.get('value','')) or norm(code)==norm(draft.get('value','')) for x,code in vals):
            proposed={'op':'equals','ref':f'row {cand.row}','value':draft['value']}
            validated,err=validate_display(proposed,qs,target_row=target_row)
            if validated and not err:possibilities.append(proposed)
    return possibilities[0] if len(possibilities)==1 else None


def scan_questions(qs):
    """Return provisional safe interpretations + interactive clarification queue."""
    issues=[];auto={}
    groups=defaultdict(list)
    for q in qs:
        if q.qid:groups[safe_name(q.qid)].append(q)
    for q in qs:
        t = map_type(q.qtype)
        if not q.qid:
            issues.append(Issue(f'{q.row}:qid',q.row,'qid',q.label[:150],
                                'Question ID is blank. Supply a unique stable identifier or explicitly omit this row.',
                                suggested=_comment_proposal(q,'qid'),
                                candidates=row_candidates(qs,q.row)))
        elif len(groups[safe_name(q.qid)])>1 and q.row != groups[safe_name(q.qid)][0].row:
            issues.append(Issue(f'{q.row}:qid',q.row,'qid',q.qid,
                                'Duplicate normalized Question ID. Keep the first field or explicitly rename it; this later row needs its own unique identifier.',
                                suggested=_comment_proposal(q,'qid'),
                                candidates=[{'row':x.row,'qid':x.qid,'question':x.label[:80]} for x in groups[safe_name(q.qid)]]))
        if t == 'note' and q.calculation:
            issues.append(Issue(f'{q.row}:qtype',q.row,'qtype',q.qtype,
                                'This source row is a Label, but it contains a calculation. Should it become a hidden calculated value (calculate), or remain a note without a calculation?'))
        if t is None:
            issues.append(Issue(f'{q.row}:qtype',q.row,'qtype',q.qtype,
                                'Question type is missing or unsupported. Supply a supported type or omit the row.'))
        elif t in ('select_one','select_multiple') and not parse_choice_labels(q.choices):
            issues.append(Issue(f'{q.row}:choices',q.row,'choices',q.choices,
                                'Answer choices are missing. Confirm a complete choice list.',
                                suggested=_comment_proposal(q,'choices')))
        elif t is None and q.choices and len(parse_choice_labels(q.choices)) < 2:
            issues.append(Issue(f'{q.row}:choices',q.row,'choices',q.choices,
                                'If this will be a choice question, its option list is incomplete. Confirm or supply the full list.'))
        elif t in ('select_one','select_multiple') and len(parse_choice_labels(q.choices)) == 1:
            issues.append(Issue(f'{q.row}:choices',q.row,'choices',q.choices,
                                'Only one choice detected. Confirm the list or provide all options.',
                                suggested=_comment_proposal(q,'choices')))
        if q.display:
            draft=display_match(q.display)
            if draft:
                val,why=validate_display(draft,qs,target_row=q.row)
                if val:
                    auto[f'{q.row}:display']=val
                else:
                    issues.append(Issue(f'{q.row}:display',q.row,'display',q.display,
                                        f'Cannot compile display condition: {why}',
                                        _choice_disambiguation(draft,qs,target_row=q.row),row_candidates(qs,q.row)))
            else:
                issues.append(Issue(f'{q.row}:display',q.row,'display',q.display,
                                    'Ambiguous or complex skip logic. Please identify the referenced question and exact answer, or use local AI to propose a structured rule.',
                                    candidates=row_candidates(qs,q.row)))
        if q.constraint:
            val=parse_constraint(q.constraint,t)
            if val:
                auto[f'{q.row}:constraint']=val
            else:
                issues.append(Issue(f'{q.row}:constraint',q.row,'constraint',q.constraint,
                                    'Constraint cannot be compiled safely. Clarify its exact test and allowed values.'))
        if q.calculation:
            # Prose needs explicit confirmation of fields even if guess seems plausible.
            draft=calculation_suggestion(q,qs)
            issues.append(Issue(f'{q.row}:calculation',q.row,'calculation',q.calculation,
                                'Verify the complete calculation expression and referenced fields before conversion.',
                                draft,row_candidates(qs,q.row)))
        if t == 'calculate' and not q.calculation:
            issues.append(Issue(f'{q.row}:calculation',q.row,'calculation','',
                                'Calculated/hidden field has no formula. Provide a formula or change the question type.'))
    return auto,issues


def validate_answer(issue: Issue, answer: str, qs, existing):
    """Answer a clarification in chat, without accepting arbitrary unchecked XPath."""
    kind=issue.field; s=str(answer or '').strip()
    q=next(x for x in qs if x.row==issue.row)
    if norm(s) in ('confirm','accept','yes','looks correct','use proposed answer','use suggestion') and issue.suggested:
        if kind in ('qid','qtype','choices'):
            return validate_answer(issue,str(issue.suggested.get('value','')),qs,existing)
        if kind=='display':return validate_display(issue.suggested,qs,target_row=issue.row)
        if kind=='constraint':
            return validate_ai_proposal(issue,issue.suggested,qs)
        if kind=='calculation':return validate_calculation(issue.suggested,qs,q)
    if norm(s) in ('omit','omit instruction','skip instruction','leave blank'):
        if kind in ('qid','qtype','choices') or (kind=='calculation' and map_type(q.qtype)=='calculate'):
            return None,'This is required for the source row. Provide a valid value or type `omit row` to explicitly exclude the entire question.'
        return {'op':'omit'},''
    if norm(s) in ('omit row','exclude row'):
        return {'op':'omit_row'},''
    if kind=='qid':
        proposed=safe_name(s)
        taken={safe_name(x.qid) for x in qs if x.row!=q.row and x.qid}
        taken|={safe_name(v.get('value','')) for k,v in existing.items() if k.endswith(':qid') and v.get('op')=='set'}
        if proposed in taken:return None,'This Question ID already exists. Choose a unique one.'
        return {'op':'set','value':proposed},''
    if kind=='qtype':
        mp={'single choice':'select_one','multiple choice':'select_one','checkbox':'select_multiple', 'hidden value':'calculate','label':'note'}
        t=mp.get(norm(s),map_type(s))
        if t in VALID_TYPES:return {'op':'set','value':t},''
        return None,f'Unsupported type. Choose from: {", ".join(sorted(VALID_TYPES))}'
    if kind=='choices':
        items=parse_choice_labels(s)
        if len(items)<2:return None,'Provide at least two options separated by semicolons (e.g. Yes;No;Other).'
        return {'op':'set','value':'\n'.join(items)},''
    if kind=='display':
        # Example: A3a = Yes  OR  row 7 = Beneficiary households
        candidate=display_match(s)
        if not candidate and issue.suggested and norm(s) in ('confirm','accept','yes'):
            candidate=issue.suggested
        if not candidate:
            candidate=display_match('if '+s)
        if not candidate:
            return None,'Reply with e.g. A3a = Yes, or row 7 = Beneficiary households.'
        compiled,why=validate_display(candidate,qs,target_row=issue.row)
        if compiled:return compiled,''
        return None,why
    if kind=='constraint':
        val=parse_constraint(s,map_type(q.qtype))
        if val:return val,''
        return None,'For now use e.g. between 18 and 120, >= 0, or <= today() on date questions.'
    if kind=='calculation':
        if norm(s) in ('confirm','accept','yes','yes those fields','use proposed fields','looks correct') and issue.suggested:
            return validate_calculation(issue.suggested,qs,q)
        # Explicit technical references remain supported for power users.
        # A plain sentence starting "Add up the male..." is NOT a field list.
        full = re.fullmatch(r'(?:sum|add)(?:\s+up)?\s+(?:of\s+)?(.+)',s,re.I)
        if full:
            tokens = [x for x in re.split(r'[,;+\s]+',full.group(1))
                      if x and x.lower() not in ('and',)]
            if tokens and all(re.fullmatch(r'(?:[a-z]+\d+[a-z0-9_]*|row_\d+)',t,re.I) for t in tokens):
                return validate_calculation({'op':'sum','refs':tokens},qs,q)
        if issue.suggested:
            return None, ('I understand that you want to add fields. A proposed list is shown above. '
                          'Please review the source questions and click Confirm proposed fields, '
                          'or reply "confirm". To change the list, enter e.g. "sum B1 B3 B5".')
        return None, ('I understand the calculation request, but cannot uniquely identify every '
                      'input field. Please specify the source questions or use the local AI proposal. '
                      'For example: "sum B1 B3 B5".')
    return None,'This clarification category is not yet supported.'


def lookup_name(q, answers):
    override=answers.get(f'{q.row}:qid')
    return safe_name(override['value']) if override and override.get('op')=='set' else safe_name(q.qid)


def construct_workbook(qs, auto, answers, title='WHH DFM Form'):
    _,issues=scan_questions(qs)
    unresolved=[i for i in issues if i.key not in answers]
    if unresolved:
        raise ValueError(f'Cannot convert: {len(unresolved)} clarification(s) remain unanswered.')
    skipped={int(k.split(':')[0]) for k,v in answers.items() if v.get('op')=='omit_row'}
    active=[q for q in qs if q.row not in skipped]
    seen=set()
    for q in active:
        n=lookup_name(q,answers)
        if n in seen:raise ValueError(f'Duplicate output field name: {n}')
        seen.add(n)
    # Incoming refs use canonical question names even if user resolved an original duplicate.
    replacements={q.qid:lookup_name(q,answers) for q in active if q.qid}
    names_by_row={q.row:lookup_name(q,answers) for q in active}
    def xref(qid,ref_row=None):
        if ref_row is not None:
            if ref_row not in names_by_row:raise ValueError(f'Referenced Excel row {ref_row} was excluded')
            return '${'+names_by_row[ref_row]+'}'
        if qid not in replacements:raise ValueError(f'Calculation references missing field {qid}')
        return '${'+replacements[qid]+'}'
    def interpret(q,kind):
        key=f'{q.row}:{kind}'
        return answers.get(key, auto.get(key))
    def to_xpath(spec):
        if not spec or spec.get('op') in ('omit','omit_row'):return ''
        op=spec.get('op')
        if op in ('equals','selected'):
            ref=xref(spec['ref_qid'],spec.get('ref_row'))
            value=spec['value']
            if op=='selected':
                return 'selected('+ref+", '"+value.replace("'", "''")+"')"
            if spec.get('numeric'):
                return f'{ref} = {value}'
            return ref+" = '"+value.replace("'", "''")+"'"
        if op=='on_or_before_today': return '. <= today()'
        if op=='between':return f"(. >= {spec['lower']} and . <= {spec['upper']})"
        if op=='compare':return f". {spec['sign']} {spec['value']}"
        if op=='sum':
            return ' + '.join('coalesce('+xref(ref,spec.get('ref_rows',[None]*len(spec['refs']))[n])+', 0)' for n,ref in enumerate(spec['refs']))
        raise ValueError(f'Unsupported compiled rule: {spec}')

    wb=Workbook();ws=wb.active;ws.title='survey'
    cols=['type','name','label','hint','required','relevant','constraint','calculation']
    ws.append(cols)
    choices=wb.create_sheet('choices');choices.append(['list_name','name','label'])
    settings=wb.create_sheet('settings');settings.append(['form_title','form_id','version','default_language'])
    settings.append([title, safe_name(title)[:55], '20261127', 'English'])
    stack=[]
    for q in active:
        ty=map_type(q.qtype)
        overtype=interpret(q,'qtype')
        if overtype and overtype.get('op')=='set':ty=overtype['value']
        if ty not in VALID_TYPES:raise ValueError(f'Row {q.row}: type missing or unsupported: {q.qtype}')
        level=1
        if ty in ('begin_group','begin_repeat'):
            level_m=re.search(r'(?:lv|level)\s*(\d+)',q.qtype,re.I)
            level=int(level_m.group(1)) if level_m else (stack[-1][0]+1 if stack and ty=='begin_repeat' else 1)
            while stack and stack[-1][0]>=level:
                last=stack.pop()
                ws.append(['end_repeat' if last[1]=='begin_repeat' else 'end_group','','','','','','',''])
        raw_choices=q.choices
        override_choice=interpret(q,'choices')
        if override_choice and override_choice.get('op')=='set':raw_choices=override_choice['value']
        if overtype and overtype.get('op')=='omit':continue
        output_type=ty
        if ty in ('select_one','select_multiple'):
            labels=parse_choice_labels(raw_choices)
            if len(labels)<2:raise ValueError(f'Row {q.row}: fewer than two choices')
            lname='choices_'+lookup_name(q,answers)
            output_type=f'{ty} {lname}'
            used=set()
            for label in labels:
                base=safe_name(label)
                name=base;i=2
                while name in used:name=f'{base}_{i}';i+=1
                used.add(name)
                choices.append([lname,name,label])
        skip=to_xpath(interpret(q,'display'))
        const=to_xpath(interpret(q,'constraint'))
        calc=to_xpath(interpret(q,'calculation'))
        if ty=='calculate' and not calc:
            raise ValueError(f'Row {q.row}: calculated field has no accepted calculation')
        required=norm(q.required) in ('yes','true','1','required') and ty not in ('begin_group','note','calculate','begin_repeat')
        ws.append([output_type,lookup_name(q,answers),q.label,q.hint,'yes' if required else '',skip,const,calc])
        if ty in ('begin_group','begin_repeat'):stack.append((level,ty))
    while stack:
        last=stack.pop()
        ws.append(['end_repeat' if last[1]=='begin_repeat' else 'end_group','','','','','','',''])
    output=BytesIO();wb.save(output)
    return output.getvalue()


def compile_xform(xlsform_bytes):
    """Compile with pyxform, then emit ordinary fixed choices for CommCare HQ.

    We intentionally reject unsupported dynamic lookups instead of producing
    a silently broken form on a free/practice CommCare project.
    """
    from pyxform.xls2xform import convert
    from xml_choice_compat import normalize_static_choices
    from xml_language_compat import ensure_form_localizer
    result = convert(xlsform_bytes, validate=False)
    return ensure_form_localizer(normalize_static_choices(result.xform))


def validate_ai_proposal(issue, proposal,qs):
    """Reject any LLM output outside strict, recognized and verified operators."""
    if proposal.get('op')=='unclear':
        return None, proposal.get('question','This instruction is unclear.')
    if issue.field=='display':
        return validate_display(proposal,qs,target_row=issue.row)
    if issue.field=='calculation':
        target=next(q for q in qs if q.row==issue.row)
        return validate_calculation(proposal,qs,target)
    if issue.field=='constraint':
        target=next(q for q in qs if q.row==issue.row)
        t=map_type(target.qtype)
        if t=='date' and proposal.get('op')=='on_or_before_today':return proposal,''
        if t not in ('integer','decimal'):
            return None,'This constraint is not supported for this question type.'
        if proposal.get('op')=='between':
            lo=str(proposal.get('lower',''));hi=str(proposal.get('upper',''))
            if re.fullmatch(r'-?\d+(?:\.\d+)?',lo) and re.fullmatch(r'-?\d+(?:\.\d+)?',hi) and float(lo)<=float(hi):
                return {'op':'between','lower':lo,'upper':hi},''
        if proposal.get('op')=='compare':
            value=str(proposal.get('value',''));sign=proposal.get('sign')
            if sign in ('<','<=','>','>=') and re.fullmatch(r'-?\d+(?:\.\d+)?',value):
                return {'op':'compare','sign':sign,'value':value},''
        return None,'AI suggested an unrecognized or invalid constraint.'
    return None,'Local AI supports display, constraint and calculation instructions only.'
