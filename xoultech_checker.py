#!/usr/bin/env python3
"""XoulTech TEACHER CHECKER 2027 - checks your question file against the approved template v3. Works offline.
It cannot build an exam and holds no passwords. Keep xoultech_core.py in the same folder.
Use: double-click (checks every .docx in this folder)  or  drag a .docx onto this file."""
import sys,os,glob,re
sys.path.insert(0,os.path.dirname(os.path.abspath(__file__)))
from xoultech_core import parse,report
def main(paths):
    here=os.path.dirname(os.path.abspath(__file__)); out=os.path.join(here,'XOULTECH_CHECKS'); os.makedirs(out,exist_ok=True)
    files=paths or sorted(f for f in glob.glob(os.path.join(here,'*.docx')) if not os.path.basename(f).startswith('~$') and 'TEMPLATE' not in os.path.basename(f).upper())
    if not files: print('No .docx question files found. Put your file in the same folder as this checker.'); return
    res=[]
    for f in files:
        try: ex,_=parse(f); txt,ok=report(os.path.basename(f),ex)
        except Exception as e: txt,ok=f'Could not read {os.path.basename(f)}: {e}\nIs the file open in Word, or is it a real .docx?',False
        print('\n'+txt); open(os.path.join(out,re.sub(r'\W+','_',os.path.splitext(os.path.basename(f))[0])+'_CHECK_REPORT.txt'),'w',encoding='utf-8').write(txt); res.append((os.path.basename(f),ok))
    print('\n==== SUMMARY ===='); [print(('READY      ' if ok else 'NOT READY  ')+n) for n,ok in res]
    print('\nSend the question file AND its report (in the XOULTECH_CHECKS folder) when the result is READY.')
if __name__=='__main__':
    import traceback
    try: main([a for a in sys.argv[1:] if a.lower().endswith('.docx')])
    except Exception: traceback.print_exc()
    input('\nPress Enter to close...')
