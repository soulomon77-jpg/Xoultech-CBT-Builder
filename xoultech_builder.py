#!/usr/bin/env python3
"""XoulTech CBT Builder 2027 - turns APPROVED exam .docx files (template v3) into encrypted, standalone HTML exams.
Needs xoultech_core.py in the same folder.   Setup once: python -m pip install python-docx cryptography pillow openpyxl
Double-click for the menu:  1 Build exams | 2 Verify a score image | 3 Check question files | 4 Collect score images into Excel
Any file with template ERRORS is NOT built (use --force only for testing). Passwords are not case-sensitive."""
import sys,os,re,io,csv,json,glob,hmac,base64,hashlib,secrets,argparse,html as H
sys.path.insert(0,os.path.dirname(os.path.abspath(__file__)))
from xoultech_core import *
try:
    from cryptography.hazmat.primitives.ciphers.aead import AESGCM
except ImportError as e:
    print('Missing library:',e,'\n\nRun once:  python -m pip install python-docx cryptography pillow openpyxl\n'); input('Press Enter to close...'); sys.exit()
AL='ABCDEFGHJKLMNPQRSTUVWXYZ23456789'
rnd=lambda n:''.join(secrets.choice(AL) for _ in range(n))
NORM=lambda s:re.sub(r'\s+',' ',str(s).strip()).upper()
REG='XOULTECH_VERIFY_REGISTRY.json'

def wrap(K,pw):
    s,iv=os.urandom(16),os.urandom(12)
    k=hashlib.pbkdf2_hmac('sha256',pw.strip().upper().encode(),s,150000,32)
    return b64(s+iv+AESGCM(k).encrypt(iv,K,None))

def build(ex,pw_s,pw_i,minutes):
    K,salt,fid,vk=os.urandom(32),rnd(8),rnd(10),os.urandom(16).hex()
    qs=[{'id':i,'q':q['q'],'img':q['img'],'tb':q.get('tb',''),'o':q['o'],'h':hashlib.sha256((salt+str(i)+q['c']).encode()).hexdigest()} for i,q in enumerate(ex['qs'])]
    pl=json.dumps({'s':salt,'q':qs,'t':ex['theory'],'vk':vk},ensure_ascii=False).encode()
    iv=os.urandom(12)
    S=dict(id=fid,logo=ex['logo'],school=ex['school'],title=ex['title'],subject=ex['subject'],instr=ex['instr'],min=minutes,calc=1 if ex.get('calc') else 0,n=len(qs),ws=wrap(K,pw_s),wi=wrap(K,pw_i),d=b64(iv+AESGCM(K).encrypt(iv,pl,None)))
    return TPL.replace('__S__',json.dumps(S,ensure_ascii=False)).replace('__TITLE__',ex['school']+' CBT'),fid,vk

def png_meta(path):
    b=open(path,'rb').read()
    if b[:8]!=b'\x89PNG\r\n\x1a\n': return None
    i=8
    while i<len(b)-12:
        n=int.from_bytes(b[i:i+4],'big'); t=b[i+4:i+8]
        if t==b'tEXt':
            k,_,v=b[i+8:i+8+n].partition(b'\0')
            if k==b'xoultech':
                try: return json.loads(base64.b64decode(v))
                except Exception: return None
        i+=12+n
    return None

def collect(folder,out):
    """Read hidden signed data from score images -> Excel class sheet + item analysis"""
    rp=os.path.join(out,REG)
    if not os.path.exists(rp): print('Registry not found:',rp); return
    R=json.load(open(rp)); QT=R.get('_q',{}); ex={}; bad=[]
    for root,_,fs in os.walk(folder):
        for f in sorted(fs):
            if not (f.lower().endswith('.png') and f.upper().startswith('SCORE_')): continue
            d=png_meta(os.path.join(root,f))
            if not d: bad.append((f,'No hidden data (screenshot or edited image). Check the printed Verify code manually.')); continue
            fid=str(d.get('id'))
            if fid not in R or fid.startswith('_'): bad.append((f,'Unknown File ID')); continue
            msg='|'.join(str(d.get(k,'')) for k in ('id','nm','cl','sc','tot','dt','tm','al','bits'))
            if not hmac.compare_digest(hmac.new(bytes.fromhex(R[fid]['vk']),msg.encode(),hashlib.sha256).hexdigest()[:32],str(d.get('sig',''))): bad.append((f,'TAMPERED: signature does not match')); continue
            ex.setdefault(R[fid]['exam'],[]).append(dict(d,file=f))
    rd=os.path.join(os.path.dirname(os.path.abspath(out)),'XOULTECH_RESULTS'); os.makedirs(rd,exist_ok=True)
    try: import openpyxl
    except ImportError: openpyxl=None; print('(openpyxl not installed: writing CSV files. For Excel run: python -m pip install openpyxl)')
    for exam,L in ex.items():
        cnt={}
        for d in L: cnt[(d['nm'],d['cl'])]=cnt.get((d['nm'],d['cl']),0)+1
        H1=['Name','Class','Score','Out of','Percent','Date','Time','Alerts','Status','Image']
        rows=[[d['nm'],d['cl'],d['sc'],d['tot'],round(d['sc']/d['tot']*100,1) if d['tot'] else 0,d['dt'],d['tm'],d['al'],'VERIFIED'+(' - DUPLICATE (retake?)' if cnt[(d['nm'],d['cl'])]>1 else ''),d['file']] for d in sorted(L,key=lambda d:(d['cl'],d['nm']))]
        H2=['Q no.','Question','Correct','Wrong','Skipped','% correct','Flag']; items=[]
        for i,q in enumerate(QT.get(exam,[])):
            c=sum(1 for d in L if d['bits'][i:i+1]=='1'); w=sum(1 for d in L if d['bits'][i:i+1]=='0'); sk=len(L)-c-w; p=round(c/len(L)*100,1)
            items.append([i+1,q[:80],c,w,sk,p,'Very hard - check the answer key' if p<30 else ('Very easy' if p>95 else '')])
        av=round(sum(r[4] for r in rows)/len(rows),1) if rows else 0
        base=os.path.join(rd,re.sub(r'\W+','_',exam)+'_RESULTS')
        if openpyxl:
            wb=openpyxl.Workbook(); ws=wb.active; ws.title='Scores'; ws.append(H1)
            for r in rows: ws.append(r)
            ws.append([]); ws.append(['','','','AVERAGE %',av]); w2=wb.create_sheet('Item analysis'); w2.append(H2)
            for r in items: w2.append(r)
            for w_ in (ws,w2):
                for col in w_.columns: w_.column_dimensions[col[0].column_letter].width=min(60,max(len(str(c.value or '')) for c in col)+2)
            wb.save(base+'.xlsx')
        else:
            for nm_,hh,rr in (('_scores',H1,rows),('_items',H2,items)):
                with open(base+nm_+'.csv','w',newline='',encoding='utf-8') as f: w=csv.writer(f); w.writerow(hh); w.writerows(rr)
        print(f'{exam}: {len(rows)} verified score(s), class average {av}%')
    if bad:
        open(os.path.join(rd,'PROBLEMS.txt'),'w',encoding='utf-8').write('\n'.join(f'{a}: {b}' for a,b in bad))
        print(f'\n{len(bad)} image(s) need attention:'); [print('  ',a,'-',b) for a,b in bad]
    print('\nResults are in:',rd)

def verify(folder):
    p=os.path.join(folder,REG)
    if not os.path.exists(p): print('Registry not found:',p); return
    R=json.load(open(p))
    print('\nVERIFY A SCORE IMAGE - type what is printed on the image (leave File ID empty to stop)')
    while True:
        fid=input('\nFile ID: ').strip().upper()
        if not fid: return
        if fid not in R or fid.startswith('_'): print('  NOT VALID: unknown File ID.'); continue
        nm,cl,sc,dt,tm,al,code=[input(x).strip() for x in ('Student name: ','Class: ','Score (e.g. 28 / 40): ','Date (e.g. 03/12/2026): ','Time (e.g. 14:05:09): ','Alerts (number): ','Verify code: ')]
        msg='|'.join([fid,NORM(nm),NORM(cl),re.sub(r'\s','',sc),dt,tm,al])
        h=hmac.new(bytes.fromhex(R[fid]['vk']),msg.encode(),hashlib.sha256).hexdigest()[:10].upper()
        ok=code.strip().upper().replace('-','')==h
        print('  VALID - this score is genuine.' if ok else '  NOT VALID - details or score were changed. Check the paper score sheet.')

def main():
    a=argparse.ArgumentParser(); a.add_argument('src',nargs='*',default=['.']); a.add_argument('--students',type=int,default=1)
    a.add_argument('--minutes',type=int,default=None,help='only used when the document has no DURATION line'); a.add_argument('--out',default='XOULTECH_EXAMS')
    a.add_argument('--student-pw'); a.add_argument('--invig-key'); a.add_argument('--passwords',help='CSV: exam file name, student password, invigilator key')
    a.add_argument('--verify',action='store_true'); a.add_argument('--force',action='store_true'); a.add_argument('--check',action='store_true'); a.add_argument('--collect',help='folder holding student score images'); a.add_argument('--expect',type=int); g=a.parse_args()
    if g.verify: return verify(g.out)
    if g.collect: return collect(g.collect,g.out)
    table={}
    if g.passwords:
        for r in csv.reader(open(g.passwords,encoding='utf-8-sig')):
            if len(r)>=3: table[os.path.splitext(r[0].strip())[0].lower()]=(r[1].strip(),r[2].strip())
    files=[]
    for s in g.src: files+=sorted(glob.glob(os.path.join(s,'*.docx'))) if os.path.isdir(s) else [s]
    files=[f for f in files if not os.path.basename(f).startswith('~$')]
    if not files: print('\nNO .docx FILES FOUND. Copy your exam .docx file(s) into the same folder as this script and run again.'); return
    if g.check:
        cd=os.path.join(os.path.dirname(os.path.abspath(g.out)),'XOULTECH_CHECKS'); os.makedirs(cd,exist_ok=True)
        for f in files:
            ex,_=parse(f); nm=os.path.splitext(os.path.basename(f))[0]; txt,ok=report(os.path.basename(f),ex,g.expect)
            print('\n'+txt); open(os.path.join(cd,re.sub(r'\W+','_',nm)+'_CHECK_REPORT.txt'),'w',encoding='utf-8').write(txt)
        print('\nReports saved in:',cd); return
    os.makedirs(g.out,exist_ok=True); rows=[]; rp=os.path.join(g.out,REG)
    R=json.load(open(rp)) if os.path.exists(rp) else {}
    for f in files:
        ex,warn=parse(f); base=re.sub(r'\W+','_',os.path.splitext(os.path.basename(f))[0])
        print(f'\n{os.path.basename(f)}: {len(ex["qs"])} objective questions, {sum(1 for q in ex["qs"] if q["img"])} with images, {len(ex["theory"])} theory lines')
        E_,W_=check(ex,g.expect)
        if E_:
            print(f'  !! {len(E_)} template error(s):'); [print('     -',m) for c,m in E_]
            if not g.force: print('  NOT BUILT. Send the checker report back to the teacher to fix, then run again.'); continue
        ps,pi=table.get(base.lower()) or (g.student_pw,g.invig_key)
        while True:
            ps=ps or input(f'  Student password for "{base}" (same for all students): ').strip()
            pi=pi or input(f'  Invigilator key for "{base}": ').strip()
            if len(ps)>=4 and len(pi)>=4 and ps.upper()!=pi.upper(): break
            print('  Both must be at least 4 characters and different from each other.'); ps=pi=None
        mins=ex['minutes'] or g.minutes or 30
        print(f'  Duration: {mins} minutes'+(' (from the document)' if ex['minutes'] else ' (DEFAULT: add a DURATION line to the document)')+('   Calculator: allowed' if ex['calc'] else ''))
        for n in range(1,g.students+1):
            fn=f'{base}_S{n:03d}.html'; html,fid,vk=build(ex,ps,pi,mins)
            open(os.path.join(g.out,fn),'w',encoding='utf-8').write(html); R[fid]={'vk':vk,'file':fn,'exam':base}
        R.setdefault('_q',{})[base]=[PL(q['q']) for q in ex['qs']]
        make_paper(ex,base,mins,os.path.join(os.path.dirname(os.path.abspath(g.out)),'XOULTECH_EMERGENCY_PRINT'))
        rows.append([base,f'{g.students} file(s)',ps,pi])
    json.dump(R,open(rp,'w'))
    kp=os.path.join(g.out,'XOULTECH_KEYS_CONFIDENTIAL.csv'); new=not os.path.exists(kp)
    with open(kp,'a',newline='') as c:
        w=csv.writer(c)
        if new: w.writerow(['Exam','Files','Student password','Invigilator key'])
        w.writerows(rows)
    print(f'\nDone: exam files are in "{g.out}". Keep XOULTECH_KEYS_CONFIDENTIAL.csv, {REG} and the XOULTECH_EMERGENCY_PRINT folder private!')

TPL=r'''<!DOCTYPE html><html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>__TITLE__</title>
<style>
*{box-sizing:border-box;margin:0}body{font-family:'Segoe UI',system-ui,sans-serif;min-height:100vh;color:#14213d;background:linear-gradient(135deg,#0b1f3a,#14507a 55%,#0f8b8d);user-select:none;-webkit-user-select:none}
.scr{display:none;min-height:100vh;padding:20px 16px 70px;align-items:center;justify-content:center;flex-direction:column}.on{display:flex}
.card{background:#fff;border-radius:22px;padding:32px;width:100%;max-width:760px;box-shadow:0 25px 60px #0006;animation:up .5s}@keyframes up{from{opacity:0;transform:translateY(24px)}}
.logo{height:84px;display:block;margin:0 auto 10px}h1{font-size:1.35rem;text-align:center;color:#0b1f3a}h2{font-size:1rem;text-align:center;color:#14507a;margin:4px 0}.sub{text-align:center;color:#667;font-size:.9rem}
input[type=text],input[type=password]{width:100%;padding:14px 16px;font-size:1.1rem;border:2px solid #cfd8e3;border-radius:12px;margin:10px 0 6px;outline:0;user-select:text;-webkit-user-select:text}input:focus{border-color:#0f8b8d}input:disabled{background:#eef2f6}
button{cursor:pointer;border:0;border-radius:12px;padding:13px 26px;font-size:1rem;font-weight:700;color:#fff;background:linear-gradient(135deg,#14507a,#0f8b8d);transition:.2s}button:hover{transform:translateY(-2px);box-shadow:0 8px 18px #0f8b8d66}button:disabled{opacity:.4}button.g{background:#e6ebf1;color:#234}
.err{color:#c0182b;font-weight:600;min-height:22px;text-align:center}.note{background:#eef6fb;border-left:5px solid #0f8b8d;padding:12px 14px;border-radius:8px;font-size:.9rem;margin:14px 0}
#top{position:fixed;top:0;left:0;right:0;z-index:5;background:#0b1f3aee;color:#fff;display:none;align-items:center;justify-content:space-between;padding:10px 22px;gap:10px;backdrop-filter:blur(6px)}#top.on{display:flex}
.L{display:flex;align-items:center;gap:14px;flex-wrap:wrap}#nm{font-size:1.7rem;font-weight:800;letter-spacing:1px;text-transform:uppercase;color:#ffd166}#cl{color:#cfe;font-size:1rem;text-transform:uppercase}
#sb{display:none;font:900 2.3rem/1 system-ui;background:#ffd166;color:#0b1f3a;padding:6px 20px;border-radius:14px;animation:pl 1.6s infinite}@keyframes pl{50%{transform:scale(1.06)}}
#tm{font:800 1.8rem monospace;background:#0f8b8d;padding:4px 14px;border-radius:10px}#tm.low{background:#d62839;animation:bl 1s infinite}@keyframes bl{50%{opacity:.5}}
.bar{height:8px;background:#e6ebf1;border-radius:9px;overflow:hidden;margin:6px 0 18px}.bar i{display:block;height:100%;background:linear-gradient(90deg,#0f8b8d,#ffd166);transition:.4s}
.q{font-size:1.25rem;font-weight:600;line-height:1.5;margin-bottom:14px}.qi{display:block;max-width:100%;max-height:300px;margin:0 auto 6px;border-radius:12px;border:1px solid #dde;cursor:zoom-in}.zh{text-align:center;font-size:.75rem;color:#889;margin-bottom:12px}
.op{display:flex;align-items:center;gap:14px;width:100%;text-align:left;background:#f4f7fb;color:#14213d;border:2px solid #dde5ef;margin:9px 0;font-weight:500}.op b{background:#14507a;color:#fff;border-radius:50%;min-width:34px;height:34px;display:grid;place-items:center}.op:hover{border-color:#0f8b8d;background:#eafafa}.op.sel{background:#0f8b8d;color:#fff;border-color:#0b6567}.op.sel b{background:#fff;color:#0b6567}
.nav{display:flex;justify-content:space-between;margin-top:18px;gap:8px}.pal{display:flex;flex-wrap:wrap;gap:5px;margin-top:16px}.pal span{width:28px;height:28px;border-radius:7px;background:#e6ebf1;font-size:.75rem;display:grid;place-items:center;cursor:pointer}.pal .d{background:#0f8b8d;color:#fff}.pal .c{outline:3px solid #ffd166}
.sc{background:#fff4d6;border:3px solid #ffd166;border-radius:16px;text-align:center;padding:12px;margin-bottom:18px;font-size:1.05rem}.big{font:900 5rem/1 system-ui;text-align:center;color:#0f8b8d;margin:10px 0}
.ti{margin:12px 0;line-height:1.5;font-size:1.05rem}.ti b{color:#14507a;display:inline-block;min-width:34px}.l0{font-weight:600}.l1{margin-left:34px}.l2{margin-left:68px}
#lock{position:fixed;inset:0;z-index:99;background:#7a0010f2;color:#fff;display:none;align-items:center;justify-content:center;flex-direction:column;text-align:center;padding:30px}#lock h1{color:#fff;font-size:2rem}#lock input{max-width:340px;text-align:center}#lock p{max-width:560px;margin:10px}
#wm{position:fixed;inset:0;z-index:50;pointer-events:none;display:none}#zoom{position:fixed;inset:0;z-index:70;background:#000d;display:none;align-items:center;justify-content:center;cursor:zoom-out}#zoom img{max-width:95vw;max-height:92vh;background:#fff;border-radius:8px}
#toast{position:fixed;top:84px;left:50%;transform:translateX(-50%);z-index:60;background:#d62839;color:#fff;font:800 1.4rem system-ui;padding:14px 30px;border-radius:14px;display:none;box-shadow:0 10px 30px #0008}
#ft{position:fixed;bottom:0;left:0;right:0;text-align:center;font-size:.75rem;color:#fff;background:#0007;padding:6px;z-index:4}
#acc{position:fixed;right:10px;bottom:34px;z-index:8;display:flex;gap:6px}#acc button{padding:8px 12px;font-size:.95rem;border-radius:10px}
#top #cb{padding:8px 16px;font-size:1rem;background:#ffd166;color:#0b1f3a}#calc{position:fixed;right:10px;top:74px;z-index:9;width:min(330px,96vw);background:#0b1226;border:1px solid #1d2f5a;border-radius:16px;padding:10px;display:none;box-shadow:0 14px 40px #000b;color:#f8fafc}#ch{display:flex;justify-content:space-between;align-items:center;cursor:move;touch-action:none;padding:0 2px 8px;font:800 .72rem system-ui;letter-spacing:1.5px;color:#00e5ff}#ch .hb{display:flex;gap:5px}#calc button:hover{transform:none;box-shadow:none;filter:brightness(1.3)}#calc .mini{padding:4px 9px;font-size:.72rem;border-radius:7px;background:#101a33;border:1px solid #24376a}#cw{background:#101a33;border:1px solid #00a8ff55;border-radius:10px;padding:8px 10px}#cs{color:#94a3b8;font:.95rem monospace;text-align:right;min-height:1.3em;white-space:nowrap;overflow-x:auto;scrollbar-width:none}#cs::-webkit-scrollbar{display:none}#cd{color:#f8fafc;font:800 1.9rem monospace;text-align:right;min-height:1.3em;overflow:hidden;white-space:nowrap}#chs{display:none;max-height:118px;overflow-y:auto;margin-top:8px;background:#080f21;border-radius:8px;padding:6px 8px;font:.8rem monospace;color:#94a3b8}#chs div{display:flex;justify-content:space-between;gap:8px;padding:4px 0;border-bottom:1px solid #18274a;cursor:pointer}#chs b{color:#39ff88;white-space:nowrap}#chs i{font-style:normal;overflow:hidden;text-overflow:ellipsis}#chs em{display:block;text-align:center;color:#53627d}#ck{display:grid;grid-template-columns:repeat(5,1fr);gap:5px;margin-top:8px}#ck button{padding:10px 0;font-size:.95rem;border-radius:9px;border:1px solid #1b2b4d;background:#0d172c;color:#f8fafc}#ck .f{background:#102b55;font-size:.85rem}#ck .o{background:#24154f}#ck .cl{background:#42142a}#ck .eq{background:#ff8a00}#ck .a2{background:#00a8ff}
body.hc{background:#000}body.hc .card{background:#000;color:#fff;border:2px solid #fff}body.hc h1,body.hc h2{color:#fff}body.hc .op{background:#111;color:#fff;border-color:#aaa}body.hc .op.sel{background:#ffd166;color:#000}body.hc .op b{background:#fff;color:#000}body.hc .sub,body.hc .zh{color:#ddd}body.hc .note{background:#222;color:#fff}body.hc .sc{background:#000;color:#ffd166}body.hc .big{color:#ffd166}body.hc input{background:#111;color:#fff;border-color:#fff}body.hc .pal span{background:#333;color:#fff}body.hc .ti b{color:#ffd166}
.q sub,.q sup,.op sub,.op sup,.ti sub,.ti sup{font-size:.75em}
table.tb{border-collapse:collapse;margin:10px 0;max-width:100%}table.tb td{border:1px solid #889;padding:6px 14px;text-align:center}.ti-i{max-width:100%;max-height:320px;display:block;margin:8px 0 8px 34px;border:1px solid #dde;border-radius:8px;cursor:zoom-in}math{font-size:1.15em}body.hc table.tb td{border-color:#fff}
#cf{position:fixed;inset:0;z-index:80;background:#000b;display:none;align-items:center;justify-content:center;padding:20px}
</style></head><body>
<div id="top"><div class="L"><div id="nm"></div><div id="cl"></div><div id="sb"></div></div><div>Q <b id="qn"></b> &nbsp;|&nbsp; Alerts: <b id="vi">0</b></div><div style="display:flex;gap:12px;align-items:center"><button id="cb" title="Calculator" style="display:none">&#128425; Calc</button><div id="tm"></div></div></div>
<div class="scr on" id="s0"><div class="card"><img class="logo" id="lg"><h1 id="sc"></h1><h2 id="ti"></h2><p class="sub" id="su"></p>
<div class="note">&#128274; Enter the <b>student password</b> given to you by the invigilator. It works <b>only once</b>. <b>Switch OFF internet / Wi-Fi first.</b></div>
<input type="password" id="pw" placeholder="Student password" autocomplete="off"><div class="err" id="e0"></div><button id="go" style="width:100%">Unlock Examination</button></div></div>
<div class="scr" id="s1"><div class="card"><img class="logo" id="lg1"><h1 id="ti1"></h1><p class="sub" id="in"></p>
<div class="note"><b>Rules:</b> Full-screen is compulsory. Leaving the screen, switching apps/tabs or turning internet ON locks the exam until the invigilator enters his key. You have <b id="mn"></b> minutes for <b id="nq"></b> questions.</div>
<input type="text" id="nmi" placeholder="Type your FULL NAME" autocomplete="off"><input type="text" id="cli" placeholder="Your CLASS (e.g. JSS1 A)" autocomplete="off"><div class="err" id="e1"></div><button id="st" style="width:100%">Start Examination</button></div></div>
<div class="scr" id="s2"><div class="card" style="margin-top:60px"><div class="bar"><i id="pb"></i></div><div id="qb"></div><div class="nav"><button class="g" id="pv">&larr; Previous</button><button id="nx">Next &rarr;</button></div><div class="pal" id="pal"></div></div></div>
<div class="scr" id="s4"><div class="card" style="margin-top:60px"><div id="bn" class="sc"><div>OBJECTIVE SCORE &mdash; <b id="sn"></b></div><div class="big" id="sv"></div><div id="sd"></div><b>&#9758; Call the invigilator to write down your score.</b></div><h1>SECTION B &mdash; THEORY</h1><p class="sub">Write your answers on the answer booklet provided. No time limit on screen.</p><div id="th"></div><button id="fin" style="width:100%;margin-top:10px">&#11015; Download Score &amp; Finish Examination</button><p class="sub" style="margin-top:8px">Click this only when you have finished your theory.</p></div></div>
<div class="scr" id="s5"><div class="card" style="text-align:center"><h1>&#9989; Examination Completed</h1><p class="sub">Make sure the invigilator has recorded your score above, then leave quietly.</p><p class="sub">Your score image has been saved to this computer's Downloads folder.</p><button class="g" id="dl" style="margin:10px auto;display:block">Save score image again</button></div></div>
<div id="lock"><h1>&#9940; EXAMINATION LOCKED</h1><p id="lm"></p><input type="password" id="lkp" placeholder="Invigilator key"><div id="le" style="font-weight:700"></div><button id="lk">Unlock</button></div>
<div id="acc"><button id="fm" title="Smaller text">A&minus;</button><button id="fp" title="Larger text">A+</button><button id="hc" title="High contrast">&#9680;</button></div><div id="calc"><div id="ch"><span>XOULTECH CALC</span><span class="hb"><button type="button" class="mini" id="cdg" title="Degrees / Radians">DEG</button><button type="button" class="mini" id="chb" title="History">&#9776;</button><button type="button" class="mini" id="cx" title="Close">&#10005;</button></span></div><div id="cw"><div id="cs"></div><div id="cd">0</div></div><div id="chs"></div><div id="ck"></div></div>
<div id="cf"><div class="card" style="max-width:440px;text-align:center"><h1 id="cfm"></h1><br><button id="cy">Yes, submit</button> <button class="g" id="cn">Go back</button></div></div>
<div id="wm"></div><div id="zoom"><img></div><div id="toast"></div>
<div id="ft">Powered by XoulTech CBT 2027 &bull; xoulmail@gmail.com &bull; 08062190451 &bull; Kaduna</div>
<script>
const S=__S__;
const $=s=>document.querySelector(s),E=new TextEncoder(),D=new TextDecoder(),u8=b=>Uint8Array.from(atob(b),c=>c.charCodeAt(0)),SUB=crypto.subtle;
const esc=t=>String(t).replace(/[&<>]/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;'}[c]));
const hex=b=>[...new Uint8Array(b)].map(x=>x.toString(16).padStart(2,'0')).join('');
const sha=async t=>hex(await SUB.digest('SHA-256',E.encode(t)));
async function unwrap(w,pw){const b=u8(w),k=await SUB.deriveKey({name:'PBKDF2',salt:b.slice(0,16),iterations:150000,hash:'SHA-256'},await SUB.importKey('raw',E.encode(pw.trim().toUpperCase()),'PBKDF2',false,['deriveKey']),{name:'AES-GCM',length:256},false,['decrypt']);return new Uint8Array(await SUB.decrypt({name:'AES-GCM',iv:b.slice(16,28)},k,b.slice(28)))}
async function openData(K){const b=u8(S.d);return JSON.parse(D.decode(await SUB.decrypt({name:'AES-GCM',iv:b.slice(0,12)},await SUB.importKey('raw',K,'AES-GCM',false,['decrypt']),b.slice(12))))}
let probe=!1;const net=()=>navigator.onLine||probe;const ping=()=>fetch('https://www.gstatic.com/generate_204',{mode:'no-cors',cache:'no-store'}).then(()=>probe=!0,()=>probe=!1);ping();setInterval(ping,4000);
const show=n=>{document.querySelectorAll('.scr').forEach(x=>x.classList.remove('on'));$('#s'+n).classList.add('on')};
$('#lg').src=$('#lg1').src=S.logo||'';$('#sc').textContent=S.school;$('#ti').textContent=$('#ti1').textContent=S.title;$('#su').textContent=S.subject;$('#in').textContent=S.instr;$('#mn').textContent=S.min;$('#nq').textContent=S.n;
const KEY='xt_'+S.id,SK='xts_'+S.id;let data,qs=[],ans=[],idx=0,rem=0,last=0,locked=0,guard=0,viol=0,name='',cls='',tmr,saved=null,info={},w5=0,w1=0,tk=0;
const sh=a=>{a=[...a];for(let i=a.length-1;i>0;i--){const j=crypto.getRandomValues(new Uint32Array(1))[0]%(i+1);[a[i],a[j]]=[a[j],a[i]]}return a};
const pin=t=>/^(all|none|both)\b.*\b(above|these)\b/i.test(t.replace(/<[^>]+>/g,''));
function persist(){if(!guard)return;try{localStorage.setItem(SK,JSON.stringify({st:guard==1?'exam':'theory',name,cls,o:qs.map(q=>({id:q.id,o:q.o})),ans,idx,rem,viol,info}))}catch(x){}}
$('#go').onclick=async()=>{const e=$('#e0');e.textContent='';if(net())return e.textContent='Internet is ON. Switch off Wi-Fi/Ethernet, then try again.';
 let pw=$('#pw').value,fresh=0;const m=pw.trim().match(/^(.*\S)\s+RETAKE$/i);if(m){pw=m[1];fresh=1}
 const used=localStorage.getItem(KEY);let K,inv=0;
 try{if(used)throw 0;K=await unwrap(S.ws,pw);try{localStorage.setItem(KEY,Date.now());localStorage.removeItem(SK)}catch(x){}}catch(x){try{K=await unwrap(S.wi,pw);inv=1}catch(y){return e.textContent=used?'This exam file was already opened. Invigilator key required.':'Wrong password.'}}
 data=await openData(K);$('#pw').value='';saved=null;
 if(inv&&!fresh){try{saved=JSON.parse(localStorage.getItem(SK))}catch(x){}if(saved&&saved.st=='done')saved=null}
 if(saved){$('#nmi').value=saved.name;$('#cli').value=saved.cls;$('#nmi').disabled=$('#cli').disabled=true;$('#st').textContent='Resume Examination'}
 show(1)};
function wm(){const c=document.createElement('canvas');c.width=420;c.height=220;const x=c.getContext('2d');x.translate(210,110);x.rotate(-.45);x.textAlign='center';x.fillStyle='rgba(110,110,110,.14)';x.font='bold 26px Arial';x.fillText(name.toUpperCase(),0,0);x.font='14px Arial';x.fillText(cls.toUpperCase()+'  \u2022  XOULTECH CBT',0,24);$('#wm').style.background='url('+c.toDataURL()+')';$('#wm').style.display='block'}
function begin(){$('#nm').textContent=name;$('#cl').textContent=cls;$('#sb').style.display='none';$('#tm').style.display='';$('#top').classList.add('on');wm();clearInterval(tmr);tmr=setInterval(tick,500)}
$('#st').onclick=async()=>{const e=$('#e1');name=$('#nmi').value.trim();cls=$('#cli').value.trim();if(name.length<3||!cls)return e.textContent='Enter your full name and your class.';
 try{await document.documentElement.requestFullscreen()}catch(x){return e.textContent='Full-screen is required. Allow it and retry.'}
 viol=0;
 if(saved&&saved.st=='theory'){info=saved.info;viol=saved.viol||0;$('#vi').textContent=viol;guard=2;begin();return showTheory()}
 if(saved){qs=saved.o.map(s=>({...data.q.find(z=>z.id==s.id),o:s.o}));ans=saved.ans;idx=saved.idx;rem=saved.rem;viol=saved.viol||0}
 else{qs=sh(data.q).map(q=>{const o=q.o.filter(x=>!pin(x)),p=q.o.filter(pin);return{...q,o:[...sh(o),...p]}});ans=Array(qs.length).fill(null);idx=0;rem=S.min*60000;try{localStorage.removeItem(SK)}catch(x){}}
 $('#vi').textContent=viol;w5=rem<=300000;w1=rem<=60000;last=Date.now();guard=1;begin();show(2);draw();persist()};
function draw(){const q=qs[idx];$('#qn').textContent=(idx+1)+' / '+qs.length;$('#pb').style.width=(idx+1)/qs.length*100+'%';
 $('#qb').innerHTML=(q.img?'<img class="qi" src="'+q.img+'"><div class="zh">Click the picture to enlarge</div>':'')+'<div class="q">'+(idx+1)+'. '+q.q+'</div>'+(q.tb||'')+q.o.map((o,i)=>'<button class="op'+(ans[idx]===o?' sel':'')+'" data-i="'+i+'"><b>'+'ABCDEF'[i]+'</b>'+o+'</button>').join('');
 const im=$('#qb .qi');if(im)im.onclick=()=>{$('#zoom img').src=im.src;$('#zoom').style.display='flex'};
 $('#qb').querySelectorAll('.op').forEach(b=>b.onclick=()=>{ans[idx]=q.o[+b.dataset.i];draw();persist()});
 $('#pal').innerHTML=qs.map((_,i)=>'<span class="'+(ans[i]?'d ':'')+(i==idx?'c':'')+'" data-i="'+i+'">'+(i+1)+'</span>').join('');$('#pal').querySelectorAll('span').forEach(s=>s.onclick=()=>{idx=+s.dataset.i;draw();persist()});
 $('#pv').disabled=!idx;$('#nx').textContent=idx==qs.length-1?'Submit \u2714':'Next \u2192'}
$('#zoom').onclick=()=>$('#zoom').style.display='none';
$('#pv').onclick=()=>{idx--;draw();persist()};
$('#nx').onclick=()=>{if(idx<qs.length-1){idx++;draw();persist()}else{const m=ans.filter(x=>!x).length;ask(m?m+' question(s) unanswered. Submit anyway?':'Submit your objective answers now?')}};
function ask(t){$('#cfm').textContent=t;$('#cf').style.display='flex';$('#cy').onclick=()=>{$('#cf').style.display='none';submit()};$('#cn').onclick=()=>$('#cf').style.display='none'}
function warn(t){const e=$('#toast');e.textContent='\u23F0 '+t;e.style.display='block';setTimeout(()=>e.style.display='none',7000);try{const a=new(window.AudioContext||window.webkitAudioContext)(),o=a.createOscillator();o.connect(a.destination);o.frequency.value=880;o.start();setTimeout(()=>{o.stop();a.close()},600)}catch(x){}}
function tick(){const n=Date.now();if(guard==1){if(!locked){rem-=n-last;if(rem<=0){rem=0;submit()}
 if(!w5&&rem<=300000){w5=1;warn('5 MINUTES LEFT')}if(!w1&&rem<=60000){w1=1;warn('1 MINUTE LEFT!')}if(++tk%10==0)persist()}
 const s=Math.ceil(rem/1000);$('#tm').textContent=String(s/60|0).padStart(2,'0')+':'+String(s%60).padStart(2,'0');$('#tm').classList.toggle('low',s<300)}
 last=n;if(net())lock('net')}
const NM=s=>s.replace(/\s+/g,' ').trim().toUpperCase();
const hk=()=>SUB.importKey('raw',Uint8Array.from(data.vk.match(/../g).map(h=>parseInt(h,16))),{name:'HMAC',hash:'SHA-256'},false,['sign']);
const mac=async m=>hex(await SUB.sign('HMAC',await hk(),E.encode(m)));
async function vcode(){const h=(await mac([S.id,NM(name),NM(cls),info.sc.replace(/\s/g,''),info.date,info.time,viol].join('|'))).slice(0,10).toUpperCase();return h.slice(0,5)+'-'+h.slice(5)}
const crcT=(()=>{const t=[];for(let n=0;n<256;n++){let c=n;for(let k=0;k<8;k++)c=c&1?0xEDB88320^(c>>>1):c>>>1;t[n]=c>>>0}return t})();
const crc=b=>{let c=0xFFFFFFFF;for(const x of b)c=crcT[(c^x)&255]^(c>>>8);return(c^0xFFFFFFFF)>>>0};
async function tag(blob,txt){const u=new Uint8Array(await blob.arrayBuffer()),k=E.encode('xoultech\0'+txt),t=new Uint8Array(4+k.length);t.set(E.encode('tEXt'));t.set(k,4);const l=new Uint8Array(4),c=new Uint8Array(4);new DataView(l.buffer).setUint32(0,k.length);new DataView(c.buffer).setUint32(0,crc(t));const e=u.length-12;return new Blob([u.slice(0,e),l,t,c,u.slice(e)],{type:'image/png'})}
async function submit(){if(guard!=1)return;guard=2;let sc=0,bits=Array(qs.length).fill('-');for(let i=0;i<qs.length;i++)if(ans[i]){const ok=await sha(data.s+qs[i].id+ans[i])==qs[i].h;bits[qs[i].id]=ok?'1':'0';if(ok)sc++}
 const N=new Date();info={sc:sc+' / '+qs.length,n:sc,tot:qs.length,pc:Math.round(sc/qs.length*100)+'%',date:N.toLocaleDateString('en-GB'),time:N.toLocaleTimeString('en-GB'),bits:bits.join('')};persist();showTheory()}
function showTheory(){$('#sn').textContent=name.toUpperCase();$('#sv').textContent=info.sc;$('#sd').textContent=info.pc+'  \u2022  '+info.date+'  '+info.time;$('#sb').textContent=info.sc;$('#sb').style.display='block';$('#tm').style.display='none';
 $('#th').innerHTML=data.t.length?data.t.map(i=>'<div class="ti l'+i.v+'">'+(i.l?'<b>'+esc(i.l)+'</b> ':'')+i.t+'</div>'+(i.img?'<img class="ti-i" src="'+i.img+'">':'')+(i.tb||'')).join(''):'<div class="ti">No theory questions on screen.</div>';show(4)}
async function save(){info.al=viol;info.code=await vcode();const c=document.createElement('canvas');c.width=900;c.height=700;const x=c.getContext('2d'),sj=S.subject.replace(/^subject:\s*/i,'');
 const T=(t,y,z,col,al)=>{z=z||26;x.font='bold '+z+'px Segoe UI,Arial';while(x.measureText(t).width>830&&z>12)x.font='bold '+(--z)+'px Segoe UI,Arial';x.fillStyle=col||'#14213d';x.textAlign=al||'center';x.fillText(t,al=='left'?40:450,y)};
 const go=i=>{x.fillStyle='#fff';x.fillRect(0,0,900,700);x.fillStyle='#0b1f3a';x.fillRect(0,0,900,150);if(i)x.drawImage(i,25,25,i.width/i.height*100,100);
  T(S.school,62,30,'#fff');T(S.title,97,20,'#ffd166');T(sj,130,20,'#fff');
  T('STUDENT: '+name.toUpperCase(),205,32);T('CLASS: '+cls.toUpperCase(),240,24,'#14507a');T('OBJECTIVE SCORE',285,22,'#667');T(info.sc,400,110,'#0f8b8d');T(info.pc,446,28,'#667');
  x.strokeStyle='#cfd8e3';x.strokeRect(30,470,840,150);T('Exam: '+S.title,505,19,0,'left');T('Subject: '+sj,535,19,0,'left');T('Date: '+info.date+'        Time: '+info.time+'        Alerts: '+viol,565,19,0,'left');T('File ID: '+S.id+'        Verify code: '+info.code,600,17,'#14507a','left');
  T('Powered by XoulTech CBT 2027  |  xoulmail@gmail.com  |  08062190451  |  Kaduna',665,14,'#667');
  c.toBlob(async b=>{const o={id:S.id,nm:NM(name),cl:NM(cls),sc:info.n,tot:info.tot,dt:info.date,tm:info.time,al:viol,bits:info.bits};o.sig=(await mac([o.id,o.nm,o.cl,o.sc,o.tot,o.dt,o.tm,o.al,o.bits].join('|'))).slice(0,32);
   const nb=await tag(b,btoa(String.fromCharCode(...E.encode(JSON.stringify(o)))));const a=document.createElement('a');a.href=URL.createObjectURL(nb);a.download='SCORE_'+name.replace(/\W+/g,'_')+'_'+Date.now()+'.png';document.body.appendChild(a);a.click();a.remove()})};
 if(S.logo){const i=new Image();i.onload=()=>go(i);i.onerror=()=>go();i.src=S.logo}else go()}
$('#th').onclick=e=>{if(e.target.tagName=='IMG'){$('#zoom img').src=e.target.src;$('#zoom').style.display='flex'}};
$('#dl').onclick=save;
$('#fin').onclick=()=>{$('#s5 .card').prepend($('#bn').cloneNode(true));guard=0;try{localStorage.setItem(SK,JSON.stringify({st:'done'}))}catch(x){}$('#wm').style.display='none';if(document.fullscreenElement)document.exitFullscreen();save();show(5)};
const MSG={net:'INTERNET DETECTED. Turn OFF Wi-Fi / Ethernet / mobile data. The invigilator must investigate and enter his key.',tab:'Student left the exam screen (tab/window switch).',app:'Exam window lost focus (another application was used).',fs:'Full-screen was exited.'};
function lock(w){if(!guard||locked)return;locked=1;viol++;$('#vi').textContent=viol;persist();$('#lm').textContent=MSG[w]+' Invigilator key is required to continue.';$('#le').textContent='';$('#lock').style.display='flex'}
$('#lk').onclick=async()=>{const e=$('#le');if(net())return e.textContent='Internet is still ON. Switch it off first.';try{await unwrap(S.wi,$('#lkp').value)}catch(x){return e.textContent='Wrong invigilator key.'}
 $('#lkp').value='';try{if(!document.fullscreenElement)await document.documentElement.requestFullscreen()}catch(x){}$('#lock').style.display='none';locked=0;last=Date.now()};
document.addEventListener('visibilitychange',()=>document.hidden&&lock('tab'));addEventListener('blur',()=>lock('app'));addEventListener('online',()=>lock('net'));
document.addEventListener('fullscreenchange',()=>!document.fullscreenElement&&lock('fs'));
addEventListener('beforeunload',e=>{if(guard){persist();e.preventDefault();e.returnValue=''}});
document.addEventListener('contextmenu',e=>e.preventDefault());['copy','cut','paste','dragstart'].forEach(v=>document.addEventListener(v,e=>{if(!/INPUT/.test(e.target.tagName))e.preventDefault()}));
document.addEventListener('keydown',e=>{const k=e.key.toLowerCase();if(k=='f12'||k=='printscreen'||(e.ctrlKey&&['u','s','p','a','c'].includes(k)&&!/INPUT/.test(e.target.tagName))||(e.ctrlKey&&e.shiftKey&&['i','j','c'].includes(k)))e.preventDefault();
 if(guard==1&&!locked&&$('#cf').style.display!='flex'&&$('#s2').classList.contains('on')&&!e.ctrlKey&&!/INPUT/.test(e.target.tagName)){const i='abcdef'.indexOf(k);if(i>=0&&k.length==1&&qs[idx]&&qs[idx].o[i]!==undefined){ans[idx]=qs[idx].o[i];draw();persist()}else if(k=='arrowright'&&idx<qs.length-1){idx++;draw();persist()}else if(k=='arrowleft'&&idx>0){idx--;draw();persist()}}});
let fs=100;try{fs=+(localStorage.getItem('xtfs')||100)}catch(x){}const setfs=v=>{fs=Math.max(80,Math.min(170,v));document.documentElement.style.fontSize=fs+'%';try{localStorage.setItem('xtfs',fs)}catch(x){}};setfs(fs);
$('#fm').onclick=()=>setfs(fs-10);$('#fp').onclick=()=>setfs(fs+10);$('#hc').onclick=()=>document.body.classList.toggle('hc');
/*CE*/const XCALC=(function(){
const NM=/^(asin|acos|atan|sqrt|cbrt|sin|cos|tan|abs|log|ln|ans|pi|e)/i,SY={'\u00d7':'*','*':'*','\u00f7':'/','/':'/','\u2212':'-','-':'-','+':'+','^':'^','!':'!','%':'%','(':'(',')':')'};
const T=s=>{const t=[];let i=0,m;while(i<s.length){const c=s[i],r=s.slice(i);if(/\s/.test(c)){i++;continue}
if(m=/^(\d+\.?\d*|\.\d+)/.exec(r)){t.push({n:parseFloat(m[0])});i+=m[0].length;continue}
if(m=NM.exec(r)){t.push({d:m[0].toLowerCase()});i+=m[0].length;continue}
if(c=='\u03c0')t.push({d:'pi'});else if(c=='\u221a')t.push({d:'sqrt'});else if(SY[c])t.push({o:SY[c]});else throw new Error('x');i++}return t};
const bad=()=>new Error('x');
function ev(s,deg,ans){const t=T(s);let p=0;const isO=o=>t[p]&&t[p].o===o;
const A=x=>deg?x*Math.PI/180:x,B=x=>deg?x*180/Math.PI:x,Q=x=>{if(Math.abs(x)<1e15)x=Math.round(x*1e12)/1e12;return x===0?0:x};
const F={sin:x=>Q(Math.sin(A(x))),cos:x=>Q(Math.cos(A(x))),tan:x=>{if(deg&&Math.abs(x%180)==90)throw bad();return Q(Math.tan(A(x)))},
asin:x=>{if(x<-1||x>1)throw bad();return Q(B(Math.asin(x)))},acos:x=>{if(x<-1||x>1)throw bad();return Q(B(Math.acos(x)))},atan:x=>Q(B(Math.atan(x))),
ln:x=>{if(x<=0)throw bad();return Math.log(x)},log:x=>{if(x<=0)throw bad();return Math.log10(x)},sqrt:x=>{if(x<0)throw bad();return Math.sqrt(x)},cbrt:Math.cbrt,abs:Math.abs};
const starts=()=>{const k=t[p];return k&&(k.n!==undefined||k.d||k.o=='(')};
const expr=()=>{let v=term();while(isO('+')||isO('-')){const o=t[p++].o,r=term();v=o=='+'?v+r:v-r}return v};
const term=()=>{let v=un();for(;;){if(isO('*')){p++;v*=un()}else if(isO('/')){p++;const r=un();if(r===0)throw new Error('div0');v/=r}else if(starts())v*=pw();else break}return v};
const un=()=>{if(isO('-')){p++;return -un()}if(isO('+')){p++;return un()}return pw()};
const pw=()=>{const b=po();if(isO('^')){p++;return Math.pow(b,un())}return b};
const po=()=>{let v=pr();while(isO('!')||isO('%')){if(t[p++].o=='!'){if(v<0||v>170||v!==Math.floor(v))throw bad();let f=1;for(let i=2;i<=v;i++)f*=i;v=f}else v/=100}return v};
const close=()=>{if(isO(')'))p++;else if(p<t.length)throw bad()};
const pr=()=>{const k=t[p++];if(!k)throw bad();if(k.n!==undefined)return k.n;
if(k.o=='('){const v=expr();close();return v}
if(k.d=='pi')return Math.PI;if(k.d=='e')return Math.E;if(k.d=='ans')return ans;
if(!F[k.d])throw bad();let a;if(isO('(')){p++;a=expr();close()}else a=pw();return F[k.d](a)};
const v=expr();if(p<t.length||!isFinite(v))throw bad();return v}
const fmt=v=>{if(v===0)return'0';const a=Math.abs(v);if(a>=1e12||a<1e-9)return v.toExponential(6).replace(/\.?0+e/,'e').replace('e+','e');return String(+v.toPrecision(10))};
return{ev,fmt}})();/*CEEND*/
if(S.calc){const cb=$('#cb'),box=$('#calc'),cs=$('#cs'),cd=$('#cd'),ck=$('#ck'),hs=$('#chs');cb.style.display='';
let ex='',deg=true,sec=false,done=false,ans=0,hist=[],tmr=0;
const k=(l,t,al,at,c)=>[l,t,al||l,at||t,c||'n'];
const K=[k('sin','sin(','sin\u207b\u00b9','asin(','f'),k('cos','cos(','cos\u207b\u00b9','acos(','f'),k('tan','tan(','tan\u207b\u00b9','atan(','f'),k('ln','ln(','e\u02e3','e^(','f'),k('log','log(','10\u02e3','10^(','f'),
k('\u221a','\u221a(','\u221b','cbrt(','f'),k('x\u00b2','^2','x\u00b3','^3','f'),k('x\u02b8','^','','','f'),k('1/x','^(\u22121)','','','f'),k('n!','!','','','f'),
k('2nd','@2','','','f'),k('(','(','','','f'),k(')',')','','','f'),k('\u03c0','\u03c0','','','f'),k('e','e','','','f'),
k('7','7'),k('8','8'),k('9','9'),k('\u232b','@B','','','cl'),k('C','@C','','','cl'),
k('4','4'),k('5','5'),k('6','6'),k('\u00d7','\u00d7','','','o'),k('\u00f7','\u00f7','','','o'),
k('1','1'),k('2','2'),k('3','3'),k('+','+','','','o'),k('\u2212','\u2212','','','o'),
k('0','0'),k('.','.'),k('%','%','','','f'),k('Ans','Ans','','','f'),k('=','@=','','','eq')];
const render=()=>{ck.innerHTML=K.map((x,i)=>'<button type="button" data-i="'+i+'" class="'+x[4]+(x[1]=='@2'&&sec?' a2':'')+'">'+(sec?x[2]:x[0])+'</button>').join('')};
const upd=()=>{if(done)return;cs.textContent=ex;cs.scrollLeft=cs.scrollWidth;cd.style.color='';if(!ex){cd.textContent='0';return}try{cd.textContent=XCALC.fmt(XCALC.ev(ex,deg,ans))}catch(x){cd.textContent='\u2026'}};
const err=m=>{cd.textContent=m;cd.style.color='#ff3b6b';clearTimeout(tmr);tmr=setTimeout(()=>{cd.style.color='';upd()},1100)};
const drawH=()=>{hs.innerHTML=hist.length?hist.map((h,i)=>'<div data-h="'+i+'"><i>'+h.e+'</i><b>= '+h.r+'</b></div>').join(''):'<em>Your calculations appear here</em>'};
const eq=()=>{if(!ex||done)return;try{const v=XCALC.ev(ex,deg,ans),r=XCALC.fmt(v);ans=v;hist.unshift({e:ex,r:r});if(hist.length>20)hist.pop();cs.textContent=ex+' =';cd.textContent=r;cd.style.color='';done=true;drawH()}catch(x){err(x.message=='div0'?'Cannot divide by 0':'Error')}};
const press=t=>{if(t=='@2'){sec=!sec;render();return}if(t=='@C'){ex='';done=false;upd();return}
if(t=='@B'){if(done){ex='';done=false}else ex=ex.replace(/(?:(?:a?(?:sin|cos|tan)|ln|log|cbrt)\(|Ans|[\s\S])$/,'');upd();return}
if(t=='@='){eq();return}if(ex.length>150)return;
if(done){done=false;ex=/^[+\u2212\u00d7\u00f7^%!]/.test(t)?'Ans'+t:t}else ex+=t;upd()};
ck.onmousedown=e=>e.preventDefault();
ck.onclick=e=>{const b=e.target.closest('button');if(!b)return;const x=K[+b.dataset.i];press(sec?x[3]:x[1]);if(sec&&x[1]!='@2'&&x[4]=='f'){sec=false;render()}};
hs.onclick=e=>{const r=e.target.closest('[data-h]');if(r){ex=hist[+r.dataset.h].e;done=false;upd()}};
$('#cdg').onclick=()=>{deg=!deg;$('#cdg').textContent=deg?'DEG':'RAD';upd()};
$('#chb').onclick=()=>{hs.style.display=hs.style.display=='block'?'none':'block'};
$('#cx').onclick=()=>{box.style.display='none'};
cb.onclick=()=>{box.style.display=box.style.display=='block'?'none':'block'};
document.addEventListener('keydown',e=>{if(box.style.display!='block'||/INPUT/.test(e.target.tagName)||e.ctrlKey||e.altKey||e.metaKey)return;const q=e.key,M={'+':'+','-':'\u2212','*':'\u00d7','/':'\u00f7','^':'^','(':'(',')':')','%':'%','!':'!','Enter':'@=','=':'@=','Backspace':'@B','Delete':'@C','Escape':'@C'};
const t=/^[0-9.]$/.test(q)?q:M[q];if(t){e.preventDefault();press(t)}});
const ch=$('#ch');let dr=null;
ch.onpointerdown=e=>{if(e.target.closest('button'))return;const r=box.getBoundingClientRect();dr={x:e.clientX-r.left,y:e.clientY-r.top};ch.setPointerCapture(e.pointerId)};
ch.onpointermove=e=>{if(!dr)return;box.style.left=Math.max(0,Math.min(innerWidth-box.offsetWidth,e.clientX-dr.x))+'px';box.style.top=Math.max(0,Math.min(innerHeight-box.offsetHeight,e.clientY-dr.y))+'px';box.style.right='auto';box.style.bottom='auto'};
ch.onpointerup=ch.onpointercancel=()=>{dr=null};
render();drawH();upd()}
</script></body></html>'''
if __name__=='__main__':
    import traceback
    if len(sys.argv)==1:
        here=os.path.dirname(os.path.abspath(__file__)); out=os.path.join(here,'XOULTECH_EXAMS')
        print('XOULTECH CBT BUILDER 2027\n  1) Build exam files from the .docx files in:',here,'\n  2) Verify a student score image\n  3) CHECK question files against the template (no exam is built)\n  4) COLLECT student score images into an Excel class sheet\n')
        c=input('Choose 1, 2, 3 or 4 [1]: ').strip() or '1'
        if c=='2': sys.argv+=['--verify','--out',out]
        elif c=='3':
            e=input('How many objective questions do you expect? (press Enter to skip): ').strip()
            sys.argv+=['--check',here,'--out',out]+(['--expect',e] if e.isdigit() else [])
        elif c=='4':
            p=input('Folder holding the score images (Enter = your Downloads folder): ').strip().strip('"') or os.path.join(os.path.expanduser('~'),'Downloads')
            sys.argv+=['--collect',p,'--out',out]
        else:
            n=input('How many student files per exam? [1]: ').strip() or '1'
            sys.argv+=[here,'--students',n,'--out',out]
    try: main()
    except Exception: traceback.print_exc()
    input('\nPress Enter to close...')
