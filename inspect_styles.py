import zipfile, sys
from lxml import etree
W='http://schemas.openxmlformats.org/wordprocessingml/2006/main'
NS={'w':W}
def q(t): return f'{{{W}}}{t}'
def load(f): return etree.fromstring(zipfile.ZipFile(f).read('word/styles.xml'))

def summary(f):
    st=load(f)
    print('\n=== STYLES',f)
    for s in st.findall('w:style',NS):
        sid=s.get(q('styleId')); typ=s.get(q('type'))
        name=s.find('w:name',NS); nm=name.get(q('val')) if name is not None else ''
        based=s.find('w:basedOn',NS); bo=based.get(q('val')) if based is not None else ''
        num=s.find('w:pPr/w:numPr',NS)
        ni=num.find('w:numId',NS).get(q('val')) if num is not None and num.find('w:numId',NS) is not None else ''
        il=num.find('w:ilvl',NS).get(q('val')) if num is not None and num.find('w:ilvl',NS) is not None else ''
        if typ=='paragraph':
            print(f'  {sid:10s} name={nm:45s} based={bo:10s} num=({ni},{il})')

for f in sys.argv[1:]: summary(f)
