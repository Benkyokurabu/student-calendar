"""Align classes by annual session, rather than their position within a month."""
import re
from datetime import date,timedelta

def _counter_rows(sheet):
    from export_by_grade_subject import _chain_formula
    from openpyxl.utils import get_column_letter
    def read(row,column):
        cell=sheet._cells.get((row,column))
        return cell.value if cell is not None else None
    headers=sorted(c for (r,c),cell in sheet._cells.items() if r==6 and cell.value=='クラス')
    columns=headers or list(range(2,min(max(sheet.max_column,2),211)+1,10))
    base='HD2' if len(headers)>=17 or read(2,212) is not None else 'FG2'
    counters=[];addresses=[];result=[]
    for left in columns:
        address=get_column_letter(left+4)+'2';value=read(2,left+4)
        if isinstance(value,str) and value.startswith('='):
            expected=_chain_formula(addresses,'$'+base.replace('2','$2'))
            if value!=expected:
                raise ValueError(f'{sheet.title}!{address}: unknown annual counter formula')
            previous=counters[-1] if counters else None
            if previous in (None,''):value=''
            elif previous=='特':
                numeric=next((x for x in reversed(counters) if isinstance(x,(int,float))),None)
                value=numeric+1 if numeric is not None else read(2,212 if base=='HD2' else 163)
            elif isinstance(previous,(int,float)):value=previous+1
            else:raise ValueError('Cannot read previous class annual session')
        if isinstance(value,str) and value.strip().isdigit():value=int(value.strip())
        if isinstance(value,(int,float)) and (not float(value).is_integer() or value<1 or value>10000):
            raise ValueError(f'{sheet.title}!{address}: annual session must be a positive integer')
        counters.append(value);addresses.append(address)
        result.append((left,value))
    return result

def class_session_entries(sheet):
    def read(row,column):
        cell=sheet._cells.get((row,column))
        return cell.value if cell is not None else None
    result={k:[] for k in ('S','A','B')}
    for left,value in _counter_rows(sheet):
        for klass,top in [('S',6),('A',26),('B',46)]:
            day=read(top+5,left)
            label=read(top+1,left)
            if day in (None,'') or label=='特' or value=='特':continue
            if not isinstance(value,(int,float)):raise ValueError('A populated normal lesson has no valid annual session')
            result[klass].append({'counter':int(value),'day':day,'column':left})
    return result

def previous_class_sessions(sheet):
    return {k:entries[-1]['counter'] for k,entries in class_session_entries(sheet).items() if entries}


def existing_month_slots(sheet, previous, classes):
    """Plan a date update against the workbook's existing annual numbering."""
    from collections import defaultdict
    from export_by_grade_subject import _build_merged_slots, _GRAY_PLACEHOLDER

    counters = _counter_rows(sheet)
    order = ('S', 'A', 'B')
    existing = class_session_entries(sheet)
    prior = previous_class_sessions(previous) if previous is not None else {}
    first = next((value for _, value in counters if isinstance(value, (int, float))), None)
    starts = {}
    for klass in order:
        if not any(not event.special for event in classes[klass]):
            continue
        recorded = existing[klass][0]['counter'] if existing[klass] else None
        expected = prior[klass] + 1 if klass in prior else (recorded or first)
        if first is None or expected < first or (recorded is not None and recorded != expected):
            raise ValueError(f'{klass}: existing first session {recorded}, expected {expected}')
        starts[klass] = expected
    offsets = {klass: int(start - first) for klass, start in starts.items()}
    slots = _build_merged_slots(classes, list(order), offsets)
    if len(slots) > len(counters):
        raise ValueError('Schedule requires more lesson slots than the sheet contains')

    existing_days = {klass: defaultdict(list) for klass in order}
    planned_days = {klass: defaultdict(list) for klass in order}
    next_session = dict(starts)
    planned = []
    for index, (left, counter) in enumerate(counters):
        slot = slots[index] if index < len(slots) else {}
        special = slot.get('_special', False)
        if (counter == '特') != special:
            raise ValueError(f'Column {left}: special lesson would change the existing layout')
        events = {}
        for klass, top in zip(order, (6, 26, 46)):
            stored = sheet.cell(top + 5, left).value
            if stored not in (None, ''):
                existing_days[klass][(counter == '特', int(stored))].append(left)
            event = slot.get(klass)
            if event is _GRAY_PLACEHOLDER or event is None:
                continue
            if not special:
                if counter != next_session[klass]:
                    raise ValueError(f'{klass}: planned session {next_session[klass]} does not match column {left}')
                next_session[klass] += 1
            planned_days[klass][(special, int(event.day))].append(left)
            events[klass] = event
        planned.append((left, special, events))

    for klass in order:
        for lesson in existing_days[klass].keys() & planned_days[klass].keys():
            if existing_days[klass][lesson] != planned_days[klass][lesson]:
                raise ValueError(f'{klass}: existing lesson on day {lesson[1]} would move to a different column')
    return planned


def align_new_month(sheet,month,classes,explicit=None):
    from export_by_grade_subject import patch_counter_formulas
    from journal_slots import counter_address
    explicit=dict(explicit or {})
    match=re.fullmatch(r'(\d{4})-(\d{2})',sheet.title)
    if not match:return explicit
    year,number=map(int,match.groups())
    if number!=month:raise ValueError('Sheet and selected month differ')
    previous=(date(year,month,1)-timedelta(days=1)).strftime('%Y-%m')
    if previous not in sheet.parent.sheetnames:return explicit
    active=[k for k in ('S','A','B') if any(not getattr(e,'special',False) for e in classes.get(k,[]))]
    if len(active)<2:return explicit
    prior=previous_class_sessions(sheet.parent[previous])
    if not all(k in prior for k in active):
        raise ValueError('Cannot infer every active class session from the previous month')
    starts={k:prior[k]+1 for k in active}
    start=min(starts.values());offsets={k:n-start for k,n in starts.items()}
    if explicit and any(explicit.get(k,0)!=offsets.get(k,0) for k in active):
        raise ValueError('Carryover markers disagree with the actual previous class sessions')
    sheet['F2']=start;sheet[counter_address(sheet,2)]=start
    patch_counter_formulas(sheet)
    return offsets
