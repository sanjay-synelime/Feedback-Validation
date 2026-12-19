import re
from collections import defaultdict
from openpyxl import load_workbook

def norm(v):
    if v is None: return ''
    if isinstance(v,float) and v.is_integer(): v=int(v)
    return str(v).strip().upper()

def char(v):
    return re.sub(r'\s*\[-?\d+\]\s*$', '', re.sub(r'^IN:\s*','',norm(v))).strip()

def read(file,sheet,required):
    w=load_workbook(file,read_only=True,data_only=True)
    try:
        if sheet not in w.sheetnames: raise ValueError(f'Missing sheet: {sheet}')
        s=w[sheet]; s.reset_dimensions(); it=iter(s.values)
        h=[norm(x) for x in next(it)]; missing=set(required)-set(h)
        if missing: raise ValueError(f'{sheet}: missing columns {missing}')
        return [(i,dict(zip(h,r))) for i,r in enumerate(it,2) if any(x is not None for x in r)]
    finally: w.close()

def validate(feedback,changes):
    src=read(changes,'ImportData',['NANKEY','CHARACTERISTIC','CURR_VALUE'])
    changed=read(feedback,'CHANGED_ITEMS',['NIELSENIQ COMMENTS','NAN KEY','CHAR DESCRIPTION','PREVIOUS_VALUE'])
    additional=read(feedback,'ADDITIONAL CHANGES',['NIELSENIQ COMMENTS','NAN_KEY'])
    index=defaultdict(list); keys=set(); names=set()
    for i,r in src:
        k=norm(r['NANKEY']); c=char(r['CHARACTERISTIC']); keys.add(k); names.add(c); index[k,c].append((i,r['CURR_VALUE']))
    results=[]
    def check(sheet,row,k,c,expected,comment,skip=None):
        hits=index[norm(k),char(c)] if not skip else []; values={norm(v) for _,v in hits}
        status=skip or ('REVIEW - missing key/characteristic' if not norm(k) or not char(c) else 'NAN KEY NOT FOUND' if norm(k) not in keys else 'CHARACTERISTIC NOT FOUND' if not hits else 'REVIEW - conflicting values' if len(values)>1 else 'MATCH' if norm(expected) in values else 'MISMATCH')
        results.append({'Sheet':sheet,'Feedback row':row,'NAN Key':norm(k),'Characteristic':char(c),'Expected value':expected,'Actual value':' | '.join(sorted(values)),'Changes rows':', '.join(str(i) for i,_ in hits),'Status':status,'Comment':comment})
    for i,r in changed:
        if norm(r['NIELSENIQ COMMENTS'])=='RETAIN': check('CHANGED_ITEMS',i,r['NAN KEY'],r['CHAR DESCRIPTION'],r['PREVIOUS_VALUE'],r['NIELSENIQ COMMENTS'])
    for i,r in additional:
        comment=r['NIELSENIQ COMMENTS']; k=r['NAN_KEY']
        if norm(comment)=='OKAY AS PLACED': check('ADDITIONAL CHANGES',i,k,'',None,comment,'SKIPPED'); continue
        for part in re.split(r'\n|,',str(comment or '')):
            part=part.strip()
            if not part: continue
            m=re.match(r'^(.+?)\s*-\s*(.+)$',part)
            # Prefer known characteristic names, including names with internal hyphens.
            found=None
            for n in sorted(names,key=len,reverse=True):
                match=re.match(r'^'+re.escape(n)+r'\s*-\s*(.+)$',part,re.I)
                if match: found=(n,match.group(1)); break
            if not found and m: found=m.groups()
            if found: check('ADDITIONAL CHANGES',i,k,*found,comment)
            else: check('ADDITIONAL CHANGES',i,k,'',None,comment,'REVIEW - unparsed comment')
        if not norm(comment): check('ADDITIONAL CHANGES',i,k,'',None,comment,'REVIEW - empty comment')
    return results
