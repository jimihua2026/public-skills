"""Build one or more local binder documents from a reviewed Japanese card inventory."""
import argparse, io, json, math, os, re, sys, shutil, subprocess, tempfile
from pathlib import Path
from collections import Counter
from datetime import date
from urllib.parse import urlsplit
from zipfile import ZipFile, ZIP_DEFLATED
from base64 import b64encode

HERE = Path(__file__).resolve().parent
STATUSES = ('待收', '在途', '已收')

def check(ok, why):
    if not ok:
        raise ValueError(why)

def datekey(d):
    check(re.fullmatch(r'\d{8}', d), f'日期应为 YYYYMMDD，收到 {d}')
    y, m, day = int(d[:4]), int(d[4:6]), int(d[6:])
    check(y >= 1996 and (m or not day), f'日期不合理 {d}')
    date(y, m or 1, day or 1)
    return y, m or 13, day or 32

def load(args):
    rows = json.loads(args.cards.read_text('utf-8-sig'))
    check(isinstance(rows, list) and rows, '清单须为非空数组')
    groups = [g.strip() for g in args.groups.split(',')]
    check(len(groups) == len(set(groups)) and all(groups) and not {'客串','另列'}.intersection(groups), '请指定不重复的主角分类')
    groups += ['客串', '另列']
    primary, ids, products, order = set(), set(), {}, {}
    result = []
    for pos, r in enumerate(rows, 1):
        check(isinstance(r, dict), f'第 {pos} 条必须为对象')
        c = {k: str(r.get(k) or '').strip() for k in
             'id group target code no name zh finish title note url more date img status half variant aliases print_title print_note'.split()}
        key = c['id']
        check(re.fullmatch('[A-Z]{1,4}[0-9]{2,}',key) and key not in ids, f'编号缺失、重复或格式有误 {pos} / {key}')
        ids.add(key)
        for k in 'group target code no name zh finish title note url date'.split():
            check(c[k] and not re.search(r'[\x00-\x1f]',c[k]), f'{key} 字段 {k} 为空或含控制符')
        for u in (c['url'],c['more']):
            if u:
                p = urlsplit(u)
                check(p.scheme in ('https','http') and p.hostname and not p.username and not re.search(r'[\s<>"]',u), f'{key} 非公开资料链接')
        g = c['group']
        check(g in groups, f'{key} 未声明分类 {g}')
        if g == '客串':
            check(c['note'].startswith('【'+c['zh']+'】') and c['note'].split('】',1)[1].strip(), f'{key} 缺少原卡中文名或客串位置')
        c['status'] = c['status'] or STATUSES[0]
        check(c['status'] in STATUSES, f'{key} 未识别收藏状态，保留原表并先核对映射')
        c['extra'] = int(bool(r.get('extra',0)))
        c['product'] = str(r.get('product') or c['code']+' / '+c['title'])
        identity = tuple(c[k] for k in ('product','no','name','finish','variant'))
        check(identity not in primary, f'{key} 疑似重复，同号异图应补 variant')
        primary.add(identity)
        dk = datekey(c['date'])
        check(c['date'] <= args.as_of.replace('-',''), f'{key} 晚于核对日期，请先检查发售时间')
        c['year'] = dk[0]
        check(int(r.get('year',c['year'])) == c['year'], f'{key} 日期与年份冲突')
        product = (g == '另列', c['date'], c['product'])
        products.setdefault(product, pos)
        # Within a same-day batch preserve the initial product order.
        n = re.search(r'\d+', c['no'])
        number = int(r.get('sort_no', int(n[0]) if n else 10**9))
        rank = int(r.get('sort_finish', c['extra']))
        order[key] = (g == '另列',dk,products[product],groups.index(g),number,rank)
        check(c['half'] in ('','left','right'), f'{key} 拼图方向有误')
        result.append(c)
    result.sort(key=lambda c:order[c['id']])
    check(result[0]['group']!='另列','主清单为空')
    return result,[g for g in groups if any(c['group']==g for c in result)]

def pictures(cards,root):
    from PIL import Image
    images = {}
    for c in cards:
        k = c['img']
        check(k and re.fullmatch(r'[\w.-]+',k) and k not in ('.','..'), f"{c['id']} 请提供本地图片文件名")
        f = root/k
        if not f.is_file():
            f = root/(k+'.jpg')
        check(f.is_file() and root.resolve() in f.resolve().parents, f'缺少本地图片 {k}')
        if k not in images:
            with Image.open(f) as im:
                mime = Image.MIME.get(im.format, 'image/'+im.format.lower())
                check(mime.split('/')[-1] in ('jpeg','png','gif','webp','avif'), f'{k} 图片格式需转换')
                wh = im.size
                im.load()
            images[k] = (str(f.resolve()),mime,wh)
        x,y=images[k][2]
        check(.62 < x/y/(2 if c['half'] else 1) < .82, f"{c['id']} 卡图比例异常，请复核分图")
    return images

def gallery(file, spec, images):
    spec = dict(spec, cards=[{k:v for k,v in c.items() if k not in ('status','print_title','print_note','variant','product')} for c in spec['cards']])
    data = {k:'data:'+mime+';base64,'+b64encode(Path(f).read_bytes()).decode('ascii') for k,(f,mime,_) in images.items()}
    template = (HERE/'gallery.html').read_text('utf8')
    payload=json.dumps(spec,ensure_ascii=False).replace('<',r'\u003c')
    html = template.replace('@@IMAGES@@',json.dumps(data)).replace('@@DATA@@',payload)
    file.write_text(html,'utf8')
    saved=file.read_text('utf8')
    check(json.loads(saved.split('id="data">',1)[1].split('</script>',1)[0])==spec, '图鉴数据与清单不符')
    check(all(c['img'] in data for c in spec['cards']), '图鉴缺图')

def workbook(file,spec,tmp):
    from lxml import etree as et
    from openpyxl import load_workbook
    node=os.environ.get('PTCG_NODE') or 'node'
    subprocess.run([node,str(HERE/'book.mjs')],cwd=tmp,check=True)
    with ZipFile(tmp/'book.xlsx') as z:
        files={p:z.read(p) for p in z.namelist()}
    x='{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
    rel='http://schemas.openxmlformats.org/officeDocument/2006/relationships'
    ns='{http://schemas.openxmlformats.org/package/2006/relationships}'
    sets=[[c for c in spec['cards'] if (c['group']=='另列')==optional] for optional in (False,True)]
    for i,items in enumerate(sets,1):
        if not items: continue
        a=f'xl/worksheets/sheet{i}.xml'
        b=f'xl/worksheets/_rels/sheet{i}.xml.rels'
        tree=et.fromstring(files[a])
        rels=et.fromstring(files[b])
        links=et.Element(x+'hyperlinks',nsmap={'r':rel})
        tree.insert(tree.index(tree.find(x+'pageMargins')),links)
        for row,c in enumerate(items,7):
            for col,src in [('M',c['url']),('N',c['more'])]:
                if not src: continue
                key=col+str(row)
                et.SubElement(links,x+'hyperlink',{'ref':key,'{'+rel+'}id':'link'+key})
                et.SubElement(rels,ns+'Relationship',Id='link'+key,Target=src,TargetMode='External',Type=rel+'/hyperlink')
        for part,t in [(a,tree),(b,rels)]:files[part]=et.tostring(t,encoding='utf-8',xml_declaration=True)
    with ZipFile(file,'x',compression=ZIP_DEFLATED) as z:
        for name,val in files.items():z.writestr(name,val)
    book=load_workbook(file,data_only=True)
    for i,items in enumerate(sets):
        if not items: continue
        sheet=book.worksheets[i]
        check(sheet.freeze_panes=='D7' and len(sheet.data_validations.dataValidation)==1 and len(sheet.tables)==1,'冻结窗格、筛选或状态验证异常')
        check(sheet['C5'].value==len(items) and sheet['E5'].value==sum(c['status']=='已收' for c in items),'统计不符')
        for row,c in enumerate(items,7):
            fields='id status group year code no name finish target note title'.split()
            check([sheet.cell(row,k).value for k in range(2,13)]==[c[k] for k in fields],f"表格内容不符 {c['id']}")
            for col,k in [(13,'url'),(14,'more')]:
                if c[k]:check(sheet.cell(row,col).hyperlink.target==c[k],f"链接不符 {c['id']}")
    for row,g in enumerate([g for g in spec['groups'] if g!='另列'],7):
        members=[c for c in sets[0] if c['group']==g]
        nums=[len(members)]+[sum(c['status']==s for c in members) for s in STATUSES]
        check([book['收藏进度'].cell(row,j).value for j in range(3,7)]==nums,'分类统计不符 '+g)
    book.close()

def pdf(file,spec,tmp,images):
    from pypdf import PdfReader
    from pypdf.generic import ContentStream
    from reportlab.lib.units import mm
    from reportlab.pdfgen.canvas import Canvas
    from reportlab.lib.utils import ImageReader
    cards=spec['cards']
    src=tmp/'sources.pdf'
    w,h=56.7*mm*868/1212,56.7*mm
    p=Canvas(str(src),pagesize=(w,h))
    for c in cards:
        im=ImageReader(images[c['img']][0])
        p.drawImage(im,-w if c['half']=='right' else 0,0,w*(2 if c['half'] else 1),h,preserveAspectRatio=True,mask='auto')
        p.showPage()
    p.save()
    subprocess.run(['pdftoppm','-gray','-r','360',str(src),str(tmp/'page')],check=True)
    subprocess.run([sys.executable,str(HERE/'print_a.py'),str(file)],cwd=tmp,check=True)
    doc=PdfReader(file)
    check(len(doc.pages)==math.ceil(len(cards)/9),'打印页数不符')
    for i,page in enumerate(doc.pages):
        expected=cards[i*9:i*9+9]
        check(abs(float(page.mediabox.width)/mm-210)<.005 and abs(float(page.mediabox.height)/mm-297)<.005,'纸张不为 A4')
        s=page.extract_text()
        check(not re.search(r'卡册位置|第\s*\d+\s*格',s),'出现册位')
        check(re.findall(r'^[A-Z]{1,4}\d{2,}$',s,re.M)==[c['id'] for c in expected],f'第 {i+1} 页编号或顺序异常')
        for c in expected:
            for k in ['no','name','zh','finish','title','note']:
                value=c.get('print_'+k) or (c[k].split('】',1)[-1] if k=='note' else c[k])
                check(value in s,f"{c['id']} 缺少 {value}")
        ops=ContentStream(page.get_contents(),doc).operations
        check(not any(op in (b'rg',b'RG',b'k',b'K') for a,op in ops),'存在非灰度绘制')
        ims=[page['/Resources']['/XObject'][a[0]] for a,op in ops if op==b'Do']
        check(len(ims)==len(expected) and all(im['/ColorSpace']=='/DeviceGray' for im in ims),'灰度图异常')
        pos=[tuple(round(float(n)/mm,3) for n in a[4:]) for a,op in ops if op==b'cm' and a[0]==a[3]==1]
        check(all((10.5+(j%3)*63,-16.5-(j//3)*88) in pos for j in range(len(expected))),'裁切尺寸异常')
    doc.close()

def main():
    ap=argparse.ArgumentParser(description=__doc__)
    ap.add_argument('title')
    ap.add_argument('--groups',required=True)
    ap.add_argument('--cards',type=Path,default=Path('cards.json'))
    ap.add_argument('--media',type=Path,default=Path('media'))
    ap.add_argument('--out',type=Path,default=Path('outputs'))
    ap.add_argument('--as-of',default=date.today().isoformat())
    ap.add_argument('--emit',nargs='+',choices=['html','xlsx','pdf'],default=[])
    a=ap.parse_args()
    date.fromisoformat(a.as_of)
    check(a.title.strip() and not re.search(r'[\\/:*?"<>|\x00-\x1f]',a.title),'标题不能包含路径或特殊符号')
    cards,groups=load(a)
    spec=dict(title=a.title,groups=groups,asof=a.as_of,cards=cards)
    print('分类',dict(Counter(c['group'] for c in cards)),'总计',len(cards),'预计页数',math.ceil(len(cards)/9))
    if not a.emit: return
    targets={'html':'日文卡图鉴.html','xlsx':'日文卡收藏清单_发行顺序.xlsx','pdf':'占位卡_A款灰度版.pdf'}
    files={k:a.out/(a.title+targets[k]) for k in a.emit}
    for f in files.values():check(not f.exists(),f'已有文件，请改用新目录 {f}')
    images=pictures(cards,a.media) if 'html' in files or 'pdf' in files else {}
    a.out.mkdir(parents=True,exist_ok=True)
    with tempfile.TemporaryDirectory(dir=a.out) as td:
        tmp=Path(td).resolve()
        (tmp/'spec.json').write_text(json.dumps(spec,ensure_ascii=False),'utf8')
        if 'html' in files:gallery(tmp/'gallery.html',spec,images)
        if 'xlsx' in files:workbook(tmp/'binder.xlsx',spec,tmp)
        if 'pdf' in files:pdf(tmp/'binder.pdf',spec,tmp,images)
        for k,f in files.items():
            with (tmp/('gallery.html' if k=='html' else 'binder.'+k)).open('rb') as src,f.open('xb') as dst:
                shutil.copyfileobj(src,dst)
            print(f.resolve())

if __name__=='__main__':
    main()
