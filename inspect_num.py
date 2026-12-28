import zipfile, sys
from lxml import etree
W='http://schemas.openxmlformats.org/wordprocessingml/2006/main'
NS={'w':W}; q=lambda t:f'{{{W}}}{t}'
def inspect(fname, ids):
    z=zipfile.ZipFile(fname)
    num=etree.fromstring(z.read('word/numbering.xml'))
    print('\n===',fname)
    nums={n.get(q('numId')):n for n in num.findall('w:num',NS)}
    absts={n.get(q('abstractNumId')):n for n in num.findall('w:abstractNum',NS)}
    print('num count',len(nums),'abstract count',len(absts))
    for nid in ids:
        n=nums.get(str(nid))
        if n is None: print(' num',nid,'MISSING'); continue
        aid=n.find('w:abstractNumId',NS).get(q('val'))
        print(f' numId={nid} -> abstractNumId={aid}')
        ov=n.findall('w:lvlOverride',NS)
        for o in ov: print('   override:',etree.tostring(o,encoding='unicode')[:500])
        a=absts.get(aid)
        if a is None: print('   abstract MISSING'); continue
        for lvl in a.findall('w:lvl',NS):
            ilvl=lvl.get(q('ilvl'))
            nf=lvl.find('w:numFmt',NS); lt=lvl.find('w:lvlText',NS); st=lvl.find('w:start',NS); rf=lvl.find('w:lvlRestart',NS)
            print(f'   lvl {ilvl}: fmt={nf.get(q("val")) if nf is not None else ""} text={lt.get(q("val")) if lt is not None else ""!r} start={st.get(q("val")) if st is not None else ""} restart={rf.get(q("val")) if rf is not None else ""}')
if __name__=='__main__':
    fname=sys.argv[1]; ids=[int(x) for x in sys.argv[2:]]
    inspect(fname, ids)
