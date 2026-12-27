"""XoulTech CBT core rules (shared by the Teacher Checker and the Builder). Keep this file next to both."""
import sys,os,re,io,json,base64,copy,html as H
try:
    from docx import Document
    from docx.shared import RGBColor,Pt,Inches
    from docx.text.run import Run
    from docx.text.paragraph import Paragraph
    from docx.table import Table
except ImportError as e:
    print('Missing library:',e,'\n\nOpen Command Prompt and run this once:\n    python -m pip install python-docx cryptography pillow openpyxl\n'); input('Press Enter to close...'); sys.exit()
b64=lambda b:base64.b64encode(b).decode()
PL=lambda s:H.unescape(re.sub(r'<[^>]+>','',s))
NRM=lambda s:re.sub(r'\s+',' ',str(s).replace('\u2013','-').replace('\u2014','-').strip()).upper()
PURPLE,RED='7030A0','FF0000'
SCHOOL_FIXED='THE CAVENDISH COLLEGE KADUNA'
PURPLE_EXPECT=[SCHOOL_FIXED,'XOULTECH CBT TEMPLATE v3 - DO NOT EDIT PURPLE TEXT'.upper(),'DURATION:','OPTIONS:','CALCULATOR:','OBJECTIVES','SECTION B - THEORY']
OMML={}

def pic(blob,mw=720):
    try:
        from PIL import Image
        im=Image.open(io.BytesIO(blob)); im.thumbnail((mw,mw))
        if im.mode!='RGB':
            im=im.convert('RGBA'); bg=Image.new('RGB',im.size,'white'); bg.paste(im,mask=im.split()[3]); im=bg
        o=io.BytesIO(); im.save(o,'JPEG',quality=82); return 'data:image/jpeg;base64,'+b64(o.getvalue())
    except Exception: return 'data:image/png;base64,'+b64(blob)
def imgw(blob):
    try:
        from PIL import Image; return Image.open(io.BytesIO(blob)).size[0]
    except Exception: return 0

# ---------- Word equation (OMML) -> MathML (shown by Chrome/Edge/Firefox, offline) ----------
_t=lambda e:e.tag.split('}')[-1]
_ch=lambda e,n:next((c for c in e if _t(c)==n),None) if e is not None else None
MV='{http://schemas.openxmlformats.org/officeDocument/2006/math}val'
def _attr(e,n,d=None):
    c=_ch(e,n); return c.get(MV,d) if c is not None else d
ex_=lambda s:H.escape(s,quote=False)
def mtext(s,normal=False):
    o=[]
    for m in re.finditer(r'\d+(?:\.\d+)?|[^\W\d_]+|\s+|.',s,re.S):
        t=m.group(0)
        if t.isspace(): continue
        if re.fullmatch(r'\d+(?:\.\d+)?',t): o.append('<mn>%s</mn>'%t)
        elif re.fullmatch(r'[^\W\d_]+',t):
            o+=['<mi mathvariant="normal">%s</mi>'%ex_(t)] if normal else ['<mi>%s</mi>'%ex_(c) for c in t]
        else: o.append('<mo>%s</mo>'%ex_(t))
    return ''.join(o)
def row(e,nm=False): return '<mrow>%s</mrow>'%''.join(mm(c,nm) for c in e) if e is not None else '<mrow></mrow>'
def mm(e,nm=False):
    t=_t(e); k=lambda n:row(_ch(e,n))
    if t=='r':
        rp=_ch(e,'rPr'); n=nm or (rp is not None and (_attr(rp,'sty')=='p' or _ch(rp,'nor') is not None))
        return ''.join(mtext(x.text or '',n) for x in e if _t(x)=='t')
    if t=='f': return '<mfrac%s>%s%s</mfrac>'%(' linethickness="0"' if _attr(_ch(e,'fPr'),'type')=='noBar' else '',k('num'),k('den'))
    if t=='sSup': return '<msup>%s%s</msup>'%(k('e'),k('sup'))
    if t=='sSub': return '<msub>%s%s</msub>'%(k('e'),k('sub'))
    if t=='sSubSup': return '<msubsup>%s%s%s</msubsup>'%(k('e'),k('sub'),k('sup'))
    if t=='sPre': return '<mmultiscripts>%s<mprescripts/>%s%s</mmultiscripts>'%(k('e'),k('sub'),k('sup'))
    if t=='rad':
        dg=_ch(e,'deg'); has=dg is not None and re.sub(r'<[^>]+>','',''.join(mm(c) for c in dg)).strip()
        return ('<mroot>%s%s</mroot>'%(k('e'),k('deg'))) if has else '<msqrt>%s</msqrt>'%k('e')
    if t=='d':
        pr=_ch(e,'dPr'); b=_attr(pr,'begChr','('); en=_attr(pr,'endChr',')'); sp=_attr(pr,'sepChr','|')
        cells=[row(c) for c in e if _t(c)=='e']
        return '<mrow>%s%s%s</mrow>'%(('<mo>%s</mo>'%ex_(b)) if b else '',('<mo>%s</mo>'%ex_(sp) if sp else '').join(cells),('<mo>%s</mo>'%ex_(en)) if en else '')
    if t=='nary':
        pr=_ch(e,'naryPr'); c_=_attr(pr,'chr','\u222b'); loc=_attr(pr,'limLoc','subSup' if c_ in '\u222b\u222c\u222d\u222e' else 'undOvr'); un=loc=='undOvr'
        full=lambda n:bool(_ch(e,n) is not None and re.sub(r'<[^>]+>','',''.join(mm(c) for c in _ch(e,n))).strip())
        hs,hp=full('sub'),full('sup'); op='<mo largeop="true">%s</mo>'%ex_(c_)
        if hs and hp: g='munderover' if un else 'msubsup'; base='<%s>%s%s%s</%s>'%(g,op,k('sub'),k('sup'),g)
        elif hs: g='munder' if un else 'msub'; base='<%s>%s%s</%s>'%(g,op,k('sub'),g)
        elif hp: g='mover' if un else 'msup'; base='<%s>%s%s</%s>'%(g,op,k('sup'),g)
        else: base=op
        return '<mrow>%s%s</mrow>'%(base,k('e'))
    if t=='func': return '<mrow>%s<mo>\u2061</mo>%s</mrow>'%(row(_ch(e,'fName'),True),k('e'))
    if t=='limLow': return '<munder>%s%s</munder>'%(k('e'),k('lim'))
    if t=='limUpp': return '<mover>%s%s</mover>'%(k('e'),k('lim'))
    if t=='acc': return '<mover accent="true">%s<mo>%s</mo></mover>'%(k('e'),ex_(_attr(_ch(e,'accPr'),'chr','\u0302')))
    if t=='bar': return ('<mover>%s<mo>\u00af</mo></mover>' if _attr(_ch(e,'barPr'),'pos','top')=='top' else '<munder>%s<mo>_</mo></munder>')%k('e')
    if t=='m': return '<mtable>%s</mtable>'%''.join('<mtr>%s</mtr>'%''.join('<mtd>%s</mtd>'%row(c) for c in r if _t(c)=='e') for r in e if _t(r)=='mr')
    if t=='eqArr': return '<mtable>%s</mtable>'%''.join('<mtr><mtd>%s</mtd></mtr>'%row(c) for c in e if _t(c)=='e')
    if t.endswith('Pr'): return ''
    return ''.join(mm(c,nm) for c in e)

W_='{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'; M_='{http://schemas.openxmlformats.org/officeDocument/2006/math}'
WCOL,WV,MR,MT=W_+'color',W_+'val',M_+'r',M_+'t'
def isred(c):
    """any clearly-red colour counts (FF0000, EE0000, FF1111, C00000...), not only the exact FF0000"""
    try: r,g,b=int(c[0:2],16),int(c[2:4],16),int(c[4:6],16)
    except Exception: return False
    return r>=170 and g<=90 and b<=90
def picp(blob,mw=420):
    """small PNG for maths option pictures (keeps formulas sharp)"""
    try:
        from PIL import Image
        im=Image.open(io.BytesIO(blob)); im.thumbnail((mw,mw))
        if im.mode not in('RGB','RGBA'): im=im.convert('RGBA')
        o=io.BytesIO(); im.save(o,'PNG',optimize=True); return 'data:image/png;base64,'+b64(o.getvalue())
    except Exception: return 'data:image/png;base64,'+b64(blob)
def col(r):
    try: c=r.font.color; return str(c.rgb) if c is not None and c.type is not None and c.rgb is not None else None
    except Exception: return None
def rich(p):
    """paragraph -> text keeping <sub><sup><b><i><u> and equations as <math>. returns (markup, has_equation)"""
    rs=[Run(c,p) for c in p._p.iterchildren() if c.tag.endswith('}r')]
    tx=[r for r in rs if r.text.strip()]
    ab=bool(tx) and all(r.font.bold for r in tx); ai=bool(tx) and all(r.font.italic for r in tx)
    def run(r):
        t=H.escape(r.text,quote=False)
        if not t: return ''
        f=r.font
        if f.subscript: t='<sub>'+t+'</sub>'
        if f.superscript: t='<sup>'+t+'</sup>'
        if f.bold and not ab: t='<b>'+t+'</b>'
        if f.italic and not ai: t='<i>'+t+'</i>'
        if f.underline: t='<u>'+t+'</u>'
        return t
    out=[];eq=0
    for c in p._p.iterchildren():
        n=_t(c)
        if n=='r': out.append(run(Run(c,p)))
        elif n=='hyperlink': out+=[run(Run(r,p)) for r in c.iterchildren() if r.tag.endswith('}r')]
        elif n in('oMath','oMathPara'):
            i=len(OMML)+1; OMML[i]=copy.deepcopy(c); out.append('<math data-o="%d">%s</math>'%(i,''.join(mm(x) for x in c))); eq=1
    return ''.join(out).strip(),eq
def dur(t):
    m=re.match(r'^DURATION\s*[:\-]?\s*(.*)$',t.strip(),re.I)
    if not m: return 0
    s=m.group(1); h=re.search(r'(\d+)\s*(?:HOURS?|HRS?|H)\b',s,re.I); mi=re.search(r'(\d+)\s*(?:MINUTES?|MINS?|M)\b',s,re.I)
    v=(int(h.group(1))*60 if h else 0)+(int(mi.group(1)) if mi else 0)
    if not v:
        n=re.search(r'(\d+)',s); v=int(n.group(1)) if n else 0
    return v
def roman(n):
    r=''
    for v,s in((10,'x'),(9,'ix'),(5,'v'),(4,'iv'),(1,'i')):
        while n>=v: r+=s; n-=v
    return r
def label_theory(raw):
    """1.  1a  1b  i.  ii.  2. ... read from Word's own list levels (option B)"""
    main=next((r['num'][0] for r in raw if r.get('num') and r['num'][1]==0),None); out=[]; q=pa=ro=0
    for r in raw:
        o={'l':'','t':r.get('t',''),'v':-1}
        for k in('img','tb','cells'):
            if r.get(k): o[k]=r[k]
        n=r.get('num')
        if n and r.get('t'):
            lv=n[1]+(0 if n[0]==main else 1)
            if lv==0: q+=1; pa=ro=0; o['l']=f'{q}.'; o['v']=0
            elif lv==1: pa+=1; ro=0; o['l']=f'{q or 1}{chr(96+((pa-1)%26)+1)}'; o['v']=1
            else: ro+=1; o['l']=roman(ro)+'.'; o['v']=2
        out.append(o)
    return out

FLOAT=re.compile(r'<wp:anchor'); SHAPE=re.compile(r'<v:shape |wps:wsp|w:txbxContent|<dgm:|<c:chart|wpg:wgp|<v:group'); SYM=re.compile(r'<w:sym |w:rFonts[^>]*(Wingdings|Symbol|Webdings)'); EQCX=re.compile(r'<m:(m|eqArr|groupChr|borderBox|box)[ >/]')
def tbl(t):
    rows=[[ '<br>'.join(x for x in (rich(p)[0] for p in c.paragraphs) if x) for c in r.cells] for r in t.rows]
    h='<table class="tb">'+''.join('<tr>'+''.join('<td>%s</td>'%c for c in r)+'</tr>' for r in rows)+'</table>'
    return h,rows,('gridSpan' in t._tbl.xml or 'vMerge' in t._tbl.xml)

def parse(path):
    d=Document(path); X=d.element.xml
    items=[(('p',Paragraph(c,d)) if _t(c)=='p' else ('t',Table(c,d))) for c in d.element.body.iterchildren() if _t(c) in('p','tbl')]
    def imgs(p):
        out=[]; fl=bool(FLOAT.search(p._p.xml))
        for r in dict.fromkeys(re.findall(r'r:(?:embed|id)="(rId\d+)"',p._p.xml)):
            pt=d.part.related_parts.get(r)
            if pt is not None and 'image' in pt.content_type: out.append((pt.blob,fl))
        return out[:1]
    def numof(p):
        n=p._p.pPr.numPr if p._p.pPr is not None else None
        return (n.numId.val,n.ilvl.val if n.ilvl is not None else 0) if n is not None and n.numId is not None else None
    def red(p):
        if any(isred(col(r)) and r.text.strip() for r in p.runs): return True
        for mr in p._p.iter(MR):   # red letters/numbers INSIDE a Word equation
            c=next((x.get(WV) for x in mr.iter(WCOL)),None)
            if isred(c) and ''.join(t.text or '' for t in mr.iter(MT)).strip(): return True
        return False
    head,logo,instr,mins,calc,opts,ver=[],None,'',0,0,0,0
    purples=[]; sec='H'; hd={'obj':0,'secb':0}; qs,meta,raw=[],[],[]; tfl=0
    NEW=lambda:{'q':None,'o':[],'r':[],'qred':0,'i':None,'pi':None,'sh':0,'eq':0,'eqcx':0,'fl':0,'sym':0,'mid':0,'oimg':0,'tb':[],'tbc':[],'tbm':0,'ptb':None,'qn':0}
    cur=NEW()
    def flush():
        nonlocal cur
        if cur['q'] is not None:
            c=[cur['o'][i] for i in cur['r']]
            meta.append({'q':cur['q'],'qred':cur['qred'],'o':cur['o'],'r':cur['r'],'img':bool(cur['i']),'shp':cur['sh'] and not cur['i'],'eq':cur['eq'],'eqcx':cur['eqcx'],'fl':cur['fl'],'sym':cur['sym'],'mid':cur['mid'],'oimg':cur['oimg'],'tbm':cur['tbm'],'big':imgw(cur['i'][0])>2000 if cur['i'] else False})
            qs.append({'q':cur['q'],'img':pic(cur['i'][0]) if cur['i'] else None,'o':cur['o'],'c':c[0] if len(c)==1 else '','tb':''.join(cur['tb']),'cells':cur['tbc']})
        cur=NEW()
    for kind,p in items:
        if kind=='t':
            h_,rows,mg=tbl(p)
            if sec=='Q':
                tgt=cur if cur['q'] is not None and not cur['o'] else cur
                cur['tb'].append(h_); cur['tbc']+=rows; cur['tbm']|=mg
            elif sec=='T': raw.append({'tb':h_,'cells':rows}); 
            continue
        t=p.text.strip(); im=imgs(p); rt,eq=rich(p)
        if not t and eq: t=PL(rt)
        pp=''.join(r.text for r in p.runs if col(r)==PURPLE).strip()
        if pp: purples.append(NRM(pp))
        if sec=='H':
            if im and not logo: logo=pic(im[0][0],300)
            u=t.upper()
            if dur(t): mins=dur(t)
            m=re.match(r'^OPTIONS\s*[:\-]?\s*(\d+)',u)
            if m: opts=int(m.group(1)) if 2<=int(m.group(1))<=6 else 0
            if re.match(r'^CALCULATOR\b.*\b(YES|ALLOWED|ON)\b',u): calc=1
            m=re.search(r'XOULTECH CBT TEMPLATE\s*V(\d+)',u)
            if m: ver=int(m.group(1))
            if u.startswith('INSTRUCTION'): instr=t
            elif t and not re.match(r'^(\[A\]|SECTION|PAPER|OBJECTIVES|DURATION|OPTIONS|CALCULATOR|XOULTECH)',u) and len(head)<3 and not instr: head.append(t)
            if re.match(r'^(OBJECTIVES|SECTION\s*A)\b',u): sec='Q'; hd['obj']=1
            continue
        if re.match(r'^SECTION\s*B',t.upper()): flush(); sec='T'; hd['secb']=1; continue
        if sec=='Q':
            xml=p._p.xml
            nm_=numof(p); full_=opts>0 and len(cur['o'])>=opts
            lab_=bool(re.fullmatch(r'\(?[A-Fa-f][\.\):]?',t)) if t and not eq else False
            if im and cur['q'] is not None and not full_ and (lab_ or (not t and not eq and (cur['o'] or (nm_ and nm_[1]>=1)))):
                # OPTION IS A PICTURE: the letter (A. B. C. ...) or the picture itself is red when it is the correct answer
                if im[0][1]: cur['fl']=1
                if red(p): cur['r'].append(len(cur['o']))
                cur['o'].append('<img class="oi" src="%s">'%picp(im[0][0])); continue
            if not im and SHAPE.search(xml): cur['sh']=1
            if im and im[0][1]: cur['fl']=1
            if SYM.search(xml): cur['sym']=1
            if EQCX.search(xml): cur['eqcx']=1
            if t and im: cur['mid']=1
            if im:
                if cur['q'] is None: cur['pi']=im[0]
                elif not cur['o']: cur['i']=im[0]
                else: cur['oimg']=1
            if t:
                isnum=bool(re.match(r'^\s*\(?\d+[\.\)]\s',PL(rt)))
                full=opts>0 and len(cur['o'])>=opts
                if cur['q'] is None:
                    cur['q']=re.sub(r'^\s*\(?\d+[\.\)]\s*','',rt); cur['qn']=int(isnum); cur['qred']=int(red(p)); cur['eq']|=eq
                    if cur['pi'] and not cur['i']: cur['i']=cur['pi']
                elif not full and not (isnum and (len(cur['o'])>=1 or not cur['qn'])):
                    if red(p): cur['r'].append(len(cur['o']))
                    cur['o'].append(re.sub(r'^\s*\(?[A-Fa-f][\.\):]\s+','',rt)); cur['eq']|=eq
                else:
                    flush(); cur['q']=re.sub(r'^\s*\(?\d+[\.\)]\s*','',rt); cur['qn']=int(isnum); cur['qred']=int(red(p)); cur['eq']|=eq
            elif not im and cur['q'] is not None and cur['o']: flush()
        elif sec=='T':
            if im and im[0][1]: tfl+=1
            if t or im: raw.append({'t':rt or t,'num':numof(p) if t else None,'img':pic(im[0][0]) if im else None})
    flush()
    lc=X.lower()
    doc={'track':('<w:ins ' in X or '<w:del ' in X),'comments':('commentReference' in X or 'commentRangeStart' in X),'hidden':('<w:vanish' in X)}
    return dict(logo=logo,school=head[0] if head else 'SCHOOL',title=head[1] if len(head)>1 else 'EXAMINATION',subject=head[2] if len(head)>2 else '',instr=instr,qs=qs,theory=label_theory(raw),meta=meta,
        hdr=dict(hd,logo=bool(logo),head=len(head),instr=bool(instr)),unnum=sum(1 for r in raw if r.get('t') and not r.get('num')),minutes=mins,calc=calc,opts=opts,ver=ver,purples=purples,doc=doc,tfl=tfl,
        neq=sum(m['eq'] for m in meta)),[]

FIX={
 'float':'FIX: click the picture > Layout Options (or Picture Format > Wrap Text) > choose "In Line with Text". Put the picture on its own line under the question text. Never use Behind Text, In Front of Text, Square, Tight or Through: those pictures float and can land on the wrong question.',
 'shape':'FIX: select the shape / text box / chart / SmartArt, press Copy, then Home > Paste > Paste Special > Picture (PNG). Delete the original, and set the new picture to "In Line with Text".',
 'mid':'FIX: press Enter before and after the picture so it sits on its own line.',
 'eqcx':'FIX: select the equation, Copy, then Paste Special > Picture (PNG), set to "In Line with Text".',
 'sym':'FIX: delete the symbol and insert it again with Insert > Symbol using the font "(normal text)" or "Cambria Math".',
 'merged':'FIX: avoid merged cells, or copy the table and Paste Special > Picture (PNG).',
 'big':'FIX: re-save the picture smaller than about 1200 pixels wide (PNG for diagrams, JPG for photos).',
 'track':'FIX: Review > Accept All Changes; Review > Delete All Comments; Home > Show/Hide to find and delete hidden text.',
 'purple':'FIX: never edit purple text. Copy the purple line again from a fresh template.',
 'stamp':'FIX: open the approved XoulTech template v3 and paste your questions into it.',
 'opts':'FIX: type a number from 2 to 6 in green next to the purple "OPTIONS:" label, e.g. OPTIONS: 4.',
 'dur':'FIX: type the objective test time in green next to "DURATION:", e.g. DURATION: 40 MINUTES.',
 'count':'FIX: every question needs exactly the OPTIONS number of option lines. Look for a missing or extra line, or a question text typed on two lines.',
 'red':'FIX: colour exactly ONE option red (Home > Font Color > Red) and remove red from every other line.',
 'obj':'FIX: keep the purple OBJECTIVES heading above the first question.',
}
def check(ex,expect=None):
    """returns (errors, warnings): lists of (code,message)"""
    E,W,h,M,N=[],[],ex['hdr'],ex['meta'],ex['opts']
    e=lambda c,m:E.append((c,m)); w=lambda c,m:W.append((c,m))
    if ex['ver']<3: e('stamp','Not made from the official XoulTech template v3 (stamp line missing).')
    else:
        miss=[x for x in PURPLE_EXPECT if x not in ex['purples']]
        if miss: e('purple','Do-not-touch (purple) text was changed or deleted: '+'; '.join(miss))
        extra=sorted({x for x in ex['purples'] if x not in PURPLE_EXPECT})
        if extra: w('purple','Purple text found that is not part of the template (use green or black for your own text): '+'; '.join(x[:40] for x in extra[:5]))
    if not N: e('opts','OPTIONS is missing or not between 2 and 6.')
    if not ex['minutes']: e('dur','No objective test duration found.')
    if h['head']<3: e('stamp',f'Header needs 3 lines (school, exam title, subject); found {h["head"]}.')
    if not h['obj']: e('obj','No heading "OBJECTIVES": no questions can be read.')
    if not h['secb']: w('obj','No heading "SECTION B": the exam will have no theory section.')
    if not h['instr']: w('obj','No line starting with "Instruction".')
    if not h['logo']: w('obj','No school logo picture found.')
    if expect and len(M)!=expect: e('count',f'Expected {expect} objective questions but found {len(M)}.')
    d=ex['doc']
    if d['track']: e('track','The file has tracked changes (accept or reject them all).')
    if d['comments']: e('track','The file has comments (delete them all).')
    if d['hidden']: e('track','The file has hidden text.')
    if ex['tfl']: e('float',f'Section B has {ex["tfl"]} floating picture(s).')
    seen={}
    for n,m in enumerate(M,1):
        L=f'Q{n} "{PL(m["q"])[:45]}"'
        if N and len(m['o'])!=N: e('count',f'{L}: has {len(m["o"])} options but OPTIONS is {N}.')
        if not m['r']: e('red',f'{L}: no correct answer marked in RED.')
        elif len(m['r'])>1: e('red',f'{L}: {len(m["r"])} options are red (only one allowed).')
        if m['qred']: e('red',f'{L}: the question text itself is RED.')
        if m['fl']: e('float',f'{L}: picture is floating (not "In Line with Text").')
        if m['shp']: e('shape',f'{L}: has a shape, text box, chart or SmartArt instead of a picture.')
        if m['oimg']: e('float',f'{L}: a picture sits among the options. Put it under the question text and describe the choices in words (A, B, C...).')
        low=[x if '<img' in x else PL(x).strip().lower() for x in m['o']]
        if len(set(low))<len(low): e('count',f'{L}: two options are identical.')
        k=re.sub(r'\W+','',PL(m['q']).lower())
        if k in seen: e('count',f'{L}: repeats Q{seen[k]}.')
        seen.setdefault(k,n)
        if m['eqcx']: w('eqcx',f'{L}: complex equation layout (matrix/array/box). It may not display well.')
        if m['mid']: w('mid',f'{L}: picture is inside a line of text.')
        if m['sym']: w('sym',f'{L}: uses Symbol/Wingdings characters, which may not display.')
        if m['tbm']: w('merged',f'{L}: table has merged cells.')
        if m['big']: w('big',f'{L}: picture is very large.')
        if len(PL(m['q']))<12: w('count',f'{L}: very short question text.')
    if ex['unnum']: w('obj',f'Theory: {ex["unnum"]} line(s) are not Word-numbered and will show without numbers.')
    return E,W

def report(name,ex,expect=None):
    E,W=check(ex,expect); M=ex['meta']
    L=[f'XOULTECH QUESTION CHECK: {name}',f'Objective test time: {ex["minutes"] or "NOT SET"} min   Options per question: {ex["opts"] or "NOT SET"}   Calculator: {"allowed" if ex["calc"] else "not allowed"}',
       f'Questions: {len(M)}   With pictures: {sum(1 for m in M if m["img"])}   Picture options: {sum(1 for m in M if any("<img" in x for x in m["o"]))}   Equations: {ex["neq"]}   Theory items: {len(ex["theory"])}','',f'ERRORS - must fix before submission ({len(E)})']
    L+=['  '+m for c,m in E] or ['  none']; L+=['',f'WARNINGS - please review ({len(W)})']; L+=['  '+m for c,m in W] or ['  none']
    codes=[]; [codes.append(c) for c,_ in E+W if c in FIX and c not in codes]
    if codes: L+=['','HOW TO FIX']+['  '+FIX[c] for c in codes]
    L+=['','RESULT: READY FOR SUBMISSION' if not E else f'RESULT: NOT READY - fix {len(E)} error(s), then run the checker again']
    return '\n'.join(L),not E

def md_runs(par,s,bold=False):
    st={'sub':0,'sup':0,'b':0,'i':0,'u':0}
    for tok in re.split(r'(<math[^>]*>.*?</math>|<img[^>]*>|</?(?:sub|sup|b|i|u)>)',s):
        if tok.startswith('<img'):
            m=re.search(r'base64,([^"]+)"',tok)
            if m: par.add_run().add_picture(io.BytesIO(base64.b64decode(m.group(1))),width=Inches(1.6))
            continue
        if tok.startswith('<math'):
            m=re.search(r'data-o="(\d+)"',tok)
            if m and int(m.group(1)) in OMML: par._p.append(copy.deepcopy(OMML[int(m.group(1))]))
            continue
        m=re.fullmatch(r'<(/?)(sub|sup|b|i|u)>',tok)
        if m: st[m.group(2)]=0 if m.group(1) else 1; continue
        if tok:
            r=par.add_run(H.unescape(tok)); r.font.subscript=bool(st['sub']); r.font.superscript=bool(st['sup']); r.bold=bool(st['b']) or bold; r.italic=bool(st['i']); r.underline=bool(st['u'])

def make_paper(ex,base,mins,outdir):
    """Emergency printable question paper + confidential answer key (.docx)"""
    from docx.enum.text import WD_ALIGN_PARAGRAPH as AL_
    os.makedirs(outdir,exist_ok=True); LT='ABCDEF'
    pic_=lambda d,par,w:par.add_run().add_picture(io.BytesIO(base64.b64decode(d.split(',',1)[1])),width=Inches(w))
    def grid(d,rows):
        t=d.add_table(rows=len(rows),cols=max(len(r) for r in rows)); t.style='Table Grid'
        for i,r in enumerate(rows):
            for j,c in enumerate(r): md_runs(t.rows[i].cells[j].paragraphs[0],c)
    def head(d,sub):
        c=d.add_paragraph(); c.alignment=AL_.CENTER
        if ex['logo']: pic_(ex['logo'],c,0.9)
        for t,z in((ex['school'],16),(ex['title'],12),(ex['subject'],12),(sub,11)):
            if t: p=d.add_paragraph(); p.alignment=AL_.CENTER; r=p.add_run(t); r.bold=True; r.font.size=Pt(z)
    d=Document(); d.styles['Normal'].font.name='Calibri'; d.styles['Normal'].font.size=Pt(11)
    head(d,'EMERGENCY PRINTED PAPER')
    d.add_paragraph(f'Name: ______________________________    Class: ____________    Time allowed: {mins} minutes')
    if ex['instr']: d.add_paragraph(ex['instr']).runs[0].italic=True
    d.add_paragraph().add_run('OBJECTIVES').bold=True
    for n,q in enumerate(ex['qs'],1):
        p=d.add_paragraph(); p.paragraph_format.space_before=Pt(8); p.paragraph_format.keep_with_next=True; md_runs(p,f'{n}. '+q['q'])
        if q['img']: ip=d.add_paragraph(); ip.paragraph_format.left_indent=Inches(.3); ip.paragraph_format.keep_with_next=True; pic_(q['img'],ip,3.2)
        if q.get('cells'): grid(d,q['cells'])
        for i,o in enumerate(q['o']):
            p=d.add_paragraph(); p.paragraph_format.left_indent=Inches(.4); p.paragraph_format.space_after=Pt(0); md_runs(p,LT[i%6]+'. '+o)
    if ex['theory']:
        d.add_page_break(); d.add_paragraph().add_run('SECTION B - THEORY').bold=True
        for t in ex['theory']:
            if t.get('cells'): grid(d,t['cells']); continue
            p=d.add_paragraph(); p.paragraph_format.left_indent=Inches(max(t['v'],0)*.4); md_runs(p,(t['l']+' ' if t['l'] else '')+t['t'])
            if t.get('img'): pic_(t['img'],d.add_paragraph(),3.2)
    d.save(os.path.join(outdir,base+'_PRINTABLE_PAPER.docx'))
    k=Document(); head(k,'ANSWER KEY - CONFIDENTIAL')
    tb=k.add_table(rows=1,cols=3); tb.style='Table Grid'
    for i,x in enumerate(('Q','Answer','Option text')): tb.rows[0].cells[i].text=x
    for n,q in enumerate(ex['qs'],1):
        r=tb.add_row().cells; r[0].text=str(n); j=q['o'].index(q['c']) if q['c'] in q['o'] else -1
        r[1].text=LT[j] if j>=0 else '?'; md_runs(r[2].paragraphs[0],q['c'])
    k.add_paragraph('Letters follow the order in the question file. The on-screen exam shuffles options, so use this key for the printed paper only.')
    k.save(os.path.join(outdir,base+'_ANSWER_KEY.docx'))
