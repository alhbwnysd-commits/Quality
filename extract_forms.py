import docx,json,re
from docx.table import Table
from docx.text.paragraph import Paragraph
U='/mnt/user-data/uploads/'
D=[ # file-key, id, name, category, title
('العناية_المركزة_لحديثي','nicu','وحدة العناية المركزة لحديثي الولادة (NICU)','العناية المركزة','قائمة فحص وتحقق الجودة وسلامة المرضى'),
('الباطنة','med','قسم الباطنة (10 أسرّة)','الأقسام السريرية','قائمة الفحص والتحقق الدوري لجودة وسلامة الرعاية الصحية'),
('عناية_الجراحة','sicu','عناية الجراحة المركزة','العناية المركزة','قائمة تحقق وفحص الخاصة بالعنايات'),
('غرف_العمليات','or','غرف العمليات','الأقسام السريرية','قائمة فحص وتحقق غرف العمليات'),
('المطبخ','kit','قسم التغذية والمطبخ','الخدمات المساندة','نموذج فحص وتقييم جودة وسلامة الغذاء / مطبخ إعداد الوجبات'),
('العيادات_الخارجية','opd','قسم العيادات الخارجية','الأقسام السريرية','نموذج فحص وتقييم الجودة وسلامة المرضى / قسم العيادات الخارجية'),
('مخازن_الادوية','pha','مخازن الأدوية والمستلزمات الطبية','الخدمات المساندة','قائمة فحص وتحقق جودة وسلامة تخزين الأدوية والمستلزمات الطبية'),
('المختبر','lab','المختبر الطبي','الخدمات التشخيصية','قائمة الفحص والتدقيق الميداني للمختبر الطبي'),
('المغسلة','lnd','مغسلة المستشفى','الخدمات المساندة','نموذج فحص وتقييم الجودة ومكافحة العدوى / مغسلة المستشفى'),
('الأشعة','rad','قسم الأشعة التشخيصية','الخدمات التشخيصية','قائمة مرور قسم الأشعة')]
import glob,os
def uc(r):
    o=[];p=None
    for c in r.cells:
        if c._tc is p: continue
        p=c._tc;o.append(c.text.strip())
    return o
def body(d):
    for ch in d.element.body.iterchildren():
        if ch.tag.endswith('}p'): yield Paragraph(ch,d)
        elif ch.tag.endswith('}tbl'): yield Table(ch,d)
HDR={'ت','م','الرمز','العنصر','بند التحقق','البند'}
out=[]
for k,i,n,c,t in D:
    f=[x for x in glob.glob(U+'*.docx') if k in x][0]
    d=docx.Document(f);secs=[];last='';cur=None;meta={}
    for b in body(d):
        if isinstance(b,Paragraph):
            tx=b.text.strip()
            if tx and len(tx)<90: last=tx
            continue
        rows=[uc(r) for r in b.rows]
        if not rows or rows[0][0].strip() not in HDR: continue
        h=rows[0]; hasid=h[0] in {'ت','م','الرمز','العنصر'}
        mi=next((j for j,x in enumerate(h) if 'طريقة التحقق' in x),None)
        ci=next((j for j,x in enumerate(h) if x=='التصنيف'),None)
        wi=next((j for j,x in enumerate(h) if x=='الوزن'),None)
        if not hasid: cur=None
        if not hasid and (not secs or secs[-1]['title']!=last):
            cur={'title':re.sub(r'^\d+\.\s*','',last),'items':[]};secs.append(cur)
        for r in rows[1:]:
            if len(r)==1:
                cur={'title':r[0],'items':[]};secs.append(cur);continue
            if cur is None: cur={'title':'','items':[]};secs.append(cur)
            if hasid: iid,tx=r[0],r[1]
            else: iid,tx='',r[0]
            it={'n':iid,'t':tx}
            if mi: it['m']=r[mi]
            ex=[]
            if ci: ex.append(r[ci])
            if wi: ex.append('الوزن '+r[wi])
            if ex: it['x']=' · '.join(ex)
            cur['items'].append(it)
    secs=[s for s in secs if s['items']]
    # header text lines (info fields)
    hf=[]
    for b in body(d):
        if isinstance(b,Table) and b.rows and uc(b.rows[0])[0] in HDR: break
        if isinstance(b,Table):
            for r in b.rows:
                for x in uc(r):
                    for l in x.split('\n'):
                        l=l.strip()
                        if ':' in l or '/' in l[:0]: hf.append(l[:80])
    out.append({'id':i,'name':n,'cat':c,'title':t,'secs':secs,'hdr':hf[:14],'cnt':sum(len(s['items']) for s in secs)})
    print(i,len(secs),out[-1]['cnt'],[s['title'][:25] for s in secs][:9])
json.dump(out,open('forms.json','w'),ensure_ascii=False)
print(open('forms.json').read().__len__())
