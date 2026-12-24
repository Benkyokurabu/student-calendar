"""Projection used by student calendar publishers, never by the staff reader."""
import json
import re
from pathlib import Path
from urllib.parse import urlsplit

PRIVATE = re.compile(r'https?://|www\.|@|電話|欠席|遅刻|保護者|非公開|個人情報|氏名|担当者|LINE|パスワード|さん|くん|君|(?<!同)(?<!多)様(?!々)|0[0-9]{1,3}[-ー][0-9]{2,4}[-ー][0-9]{4}',re.I)
def approved(s):
    return isinstance(s,str) and len(s)<=180 and not PRIVATE.search(s)

def project(payload, baseline):
    month=payload['month']
    if not re.fullmatch(r'20\d\d-(?:0[1-9]|1[0-2])',month):
        raise ValueError('unexpected month')
    previous=baseline.get('entries',{}) if baseline.get('month')==month else {}
    entries={}
    for k,v in payload['entries'].items():
        if not k.startswith(month+'-') or len(k.split('|'))!=5:
            raise ValueError('unexpected lesson key')
        old=previous.get(k,{})
        # Keep the empty teacher key for existing schema validators. No workbook names.
        row={'teacher':''}
        for field in ('sessionNumber','monthNum','weekNum'):
            value=str(v.get(field,'') or '')
            if not re.fullmatch(r'[0-9０-９特]{0,4}',value):
                raise ValueError('unexpected counter')
            row[field]=value
        for field in ('content','page','homework'):
            value=v.get(field,[] if field=='homework' else '')
            def safe(x):
                return (isinstance(x,list) and all(approved(s) for s in x)) if field=='homework' else approved(x)
            if not safe(value):
                value=old.get(field)
                if not safe(value):value=[] if field=='homework' else ''
            row[field]=value
        # The recording publisher alone grants a recording. Never accept a new
        # workbook link. Preserve its existing restrictions and fallback state.
        url=(old.get('recordingUrl') or '').split(chr(10),1)[0].strip()
        try:dest=urlsplit(url)
        except ValueError:dest=None
        row['recordingUrl']=''
        if (dest and dest.scheme=='https' and not dest.username and not dest.password and
            (dest.hostname=='zoom.us' or (dest.hostname or '').endswith('.zoom.us'))
            and not old.get('hidden') and not re.search(r'\s',url)):
            row['recordingUrl']=url
        for name in ('hidden','recordingPublicationKey','recordingCorrected'):
            if name in old and isinstance(old[name],(str,bool)):row[name]=old[name]
        entries[k]=row
    return dict(month=month,generatedAt=payload['generatedAt'],entries=entries)

def clean(root):
    for p in sorted(Path(root).glob('journal_*.json')):
        if p.name.startswith('journal_map_'):continue
        doc=json.loads(p.read_bytes())
        result=project(doc,doc)
        if result!=doc:p.write_bytes((json.dumps(result,ensure_ascii=False,indent=2)+'\n').encode())
